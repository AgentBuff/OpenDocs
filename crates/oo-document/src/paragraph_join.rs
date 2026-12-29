//! Plan a structural replacement as one undoable batch of existing typed commands.
//! The first paragraph owns the layout. Text outside the selection retains its runs.
use crate::{push_inline_run, DocumentCommand, DocumentNoteKind};
use oo_schema::{
    BlockData, DocumentBlockKind, DocumentModel, DocumentTextAnchor, InlineStyle, RichText,
};
use std::collections::{HashMap, HashSet};

pub fn join_paragraphs(
    model: &DocumentModel,
    ranges: &[DocumentTextAnchor],
    replacement: &str,
) -> Result<Vec<DocumentCommand>, &'static str> {
    let [first, .., last] = ranges else {
        return Err("请至少选择两个段落");
    };
    if replacement.contains(['\n', '\r', '\u{2028}', '\u{2029}']) {
        return Err("合并段落的替换文字不能包含换行");
    }
    let pos = model
        .root
        .iter()
        .position(|id| id == &first.block_id)
        .ok_or("仅可合并顶层段落")?;
    let blocks: HashMap<_, _> = model.blocks.iter().map(|b| (&b.id, b)).collect();
    let mut sources = Vec::with_capacity(ranges.len());
    for (i, range) in ranges.iter().enumerate() {
        let block = blocks.get(&range.block_id).ok_or("未找到段落")?;
        if model.root.get(pos + i) != Some(&block.id)
            || range.cell_id.is_some()
            || range.row_id.is_some()
            || block.kind != DocumentBlockKind::Paragraph
            || !matches!(block.data, BlockData::None)
            || !block.children.is_empty()
            || block.presentation.list.is_some()
            || block.effective_outline_level().is_some()
            || (i > 0 && block.presentation.page_break_before)
        {
            return Err("请选择连续的普通正文段落，不能跨越分页符");
        }
        let source = block.content.as_ref().ok_or("段落缺少正文")?;
        let length = source.text.chars().count();
        if range.start > range.end
            || range.end > length
            || (i > 0 && range.start != 0)
            || (i + 1 < ranges.len() && range.end != length)
        {
            return Err("请完整选择段落之间的文字");
        }
        sources.push(source);
    }
    let removed: HashSet<_> = ranges[1..].iter().map(|r| &r.block_id).collect();
    let refs = &model.references;
    if model
        .page_semantics
        .sections
        .iter()
        .any(|s| removed.contains(&s.start_block_id))
        || refs.bookmarks.iter().any(|r| removed.contains(&r.block_id))
        || refs
            .captions
            .iter()
            .any(|r| removed.contains(&r.block_id) || removed.contains(&r.target_block_id))
        || refs
            .cross_references
            .iter()
            .any(|r| removed.contains(&r.block_id))
    {
        return Err("合并会移除分节或引用目标，请先调整选区");
    }

    let left = sources[0];
    let right = sources[sources.len() - 1];
    let suffix = first.start + replacement.chars().count();
    let mut text: String = left.text.chars().take(first.start).collect();
    text.push_str(replacement);
    text.extend(right.text.chars().skip(last.end));
    let mut runs = Vec::new();
    if !left.runs.is_empty() || !right.runs.is_empty() {
        if left.runs.is_empty() {
            push_inline_run(&mut runs, 0, first.start, InlineStyle::default());
        }
        for run in &left.runs {
            push_inline_run(
                &mut runs,
                run.start,
                run.end.min(first.start),
                run.style.clone(),
            );
        }
        let style = left
            .runs
            .iter()
            .find(|r| r.end > first.start)
            .or_else(|| left.runs.last());
        push_inline_run(
            &mut runs,
            first.start,
            suffix,
            style.map(|r| r.style.clone()).unwrap_or_default(),
        );
        if right.runs.is_empty() {
            push_inline_run(
                &mut runs,
                suffix,
                text.chars().count(),
                InlineStyle::default(),
            );
        }
        for run in &right.runs {
            if run.end > last.end {
                push_inline_run(
                    &mut runs,
                    suffix + run.start.saturating_sub(last.end),
                    suffix + (run.end - last.end),
                    run.style.clone(),
                );
            }
        }
    }
    let mut commands = vec![DocumentCommand::ReplaceBlockText {
        block_id: first.block_id.clone(),
        content: RichText { text, runs },
    }];
    // Move notes before deleting their previous blocks. Notes wholly inside
    // the deletion stay at the join instead of being silently cascaded away.
    for (note_kind, notes) in [
        (DocumentNoteKind::Footnote, &model.page_semantics.footnotes),
        (DocumentNoteKind::Endnote, &model.page_semantics.endnotes),
    ] {
        for original in notes {
            let a = &original.anchor;
            if a.block_id != first.block_id && !removed.contains(&a.block_id) {
                continue;
            }
            let (start, end) = if a.block_id == first.block_id {
                (
                    a.start.min(first.start),
                    if a.end <= first.start { a.end } else { suffix },
                )
            } else if a.block_id == last.block_id {
                (
                    if a.start < last.end {
                        first.start
                    } else {
                        suffix + (a.start - last.end)
                    },
                    suffix + a.end.saturating_sub(last.end),
                )
            } else {
                (first.start, suffix)
            };
            let mut note = original.clone();
            note.anchor.block_id.clone_from(&first.block_id);
            note.anchor.start = start;
            note.anchor.end = end;
            if &note != original {
                commands.push(DocumentCommand::UpsertNote { note_kind, note });
            }
        }
    }
    commands.extend(
        ranges[1..]
            .iter()
            .rev()
            .map(|r| DocumentCommand::DeleteBlock {
                block_id: r.block_id.clone(),
            }),
    );
    Ok(commands)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{DocumentCommandBatch, DocumentEngine};
    use oo_schema::{DocumentBookmark, DocumentNote, InlineRun};
    fn sample() -> (DocumentModel, Vec<DocumentTextAnchor>) {
        let mut model = DocumentModel::empty();
        let base = model.blocks[0].clone();
        model.root.clear();
        model.blocks.clear();
        let mut ranges = Vec::new();
        for (i, text) in ["春🙂", "夏", "秋冬"].into_iter().enumerate() {
            let id = format!("p{i}");
            let mut b = base.clone();
            b.id = id.clone();
            b.content = Some(RichText {
                text: text.into(),
                runs: if i == 2 {
                    vec![InlineRun {
                        start: 0,
                        end: 2,
                        style: InlineStyle {
                            bold: true,
                            ..Default::default()
                        },
                    }]
                } else {
                    vec![]
                },
            });
            model.root.push(id.clone());
            model.blocks.push(b);
            ranges.push(DocumentTextAnchor {
                block_id: id,
                row_id: None,
                cell_id: None,
                start: usize::from(i == 0),
                end: if i == 0 { 2 } else { 1 },
            });
        }
        (model, ranges)
    }
    #[test]
    fn joins_in_one_revision_preserving_notes_styles_and_undo() {
        let (mut model, ranges) = sample();
        model.page_semantics.footnotes.push(DocumentNote {
            id: "f".into(),
            anchor: DocumentTextAnchor {
                start: 1,
                end: 2,
                ..ranges[2].clone()
            },
            content: vec![RichText {
                text: "冬至".into(),
                runs: vec![],
            }],
        });
        let commands = join_paragraphs(&model, &ranges, "🌷花").unwrap();
        let mut engine = DocumentEngine::new(model.clone(), 5).unwrap();
        engine
            .execute(DocumentCommandBatch {
                base_revision: 5,
                commands,
            })
            .unwrap();
        assert_eq!(engine.revision(), 6);
        assert_eq!(engine.model().root, ["p0"]);
        let result = engine.model().blocks[0].content.as_ref().unwrap();
        assert_eq!(result.text, "春🌷花冬");
        assert_eq!(result.runs[1].start, 3);
        assert!(result.runs[1].style.bold);
        let a = &engine.model().page_semantics.footnotes[0].anchor;
        assert_eq!((a.block_id.as_str(), a.start, a.end), ("p0", 3, 4));
        engine.undo().unwrap();
        assert_eq!(engine.model(), &model);
        engine.redo().unwrap();
        assert_eq!(engine.model().root, ["p0"]);
    }
    #[test]
    fn cannot_skip_structure_or_delete_a_referenced_block() {
        let (mut model, ranges) = sample();
        assert!(join_paragraphs(&model, &[ranges[0].clone(), ranges[2].clone()], "").is_err());
        assert!(join_paragraphs(&model, &ranges, "a\nb").is_err());
        model.references.bookmarks.push(DocumentBookmark {
            id: "b".into(),
            name: "冬".into(),
            block_id: "p2".into(),
        });
        assert!(join_paragraphs(&model, &ranges, "").is_err());
    }
}
