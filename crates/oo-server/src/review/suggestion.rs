//! Translate an accepted review into one canonical transaction. Each selected
//! target retains its block/cell identity, formatting and associated notes.
use super::{range_text, AppError, DocumentReviewAnchor, DocumentSuggestion};
use oo_document::search::{replace_rich_text_matches, DocumentSearchMatch, DocumentTextTarget};
use oo_document::{DocumentCommand, DocumentNoteKind};
use oo_schema::DocumentModel;

pub(super) fn replacement_parts(value: &str, count: usize) -> Result<Vec<&str>, AppError> {
    if count == 1 {
        return Ok(vec![value]);
    }
    let parts: Vec<_> = value.split('\n').collect();
    if parts.len() != count {
        return Err(AppError::BadRequest(
            "每个选中段落或单元格需要一行替换文字".into(),
        ));
    }
    Ok(parts)
}

pub(super) fn commands(
    model: &DocumentModel,
    anchor: &DocumentReviewAnchor,
    suggestion: &DocumentSuggestion,
) -> Result<Vec<DocumentCommand>, AppError> {
    let replacements = replacement_parts(&suggestion.replacement, anchor.ranges.len())?;
    let mut commands = Vec::new();
    for (range, replacement) in anchor.ranges.iter().zip(replacements) {
        let source = range_text(model, range)?;
        let target = match (&range.row_id, &range.cell_id) {
            (Some(row), Some(cell)) => DocumentTextTarget::TableCell {
                block_id: range.block_id.clone(),
                row_id: row.clone(),
                cell_id: cell.clone(),
            },
            (None, None) => DocumentTextTarget::Block {
                block_id: range.block_id.clone(),
            },
            _ => return Err(AppError::BadRequest("批注表格位置不完整".into())),
        };
        let matched = DocumentSearchMatch {
            target: target.clone(),
            start: range.start,
            end: range.end,
        };
        let mut content = replace_rich_text_matches(source, &[matched], replacement);
        if content.text == source.text {
            continue;
        }
        if source.text.is_empty() {
            content.runs.clear();
        } // Inherit the cell's default style on first input.
        commands.push(match target {
            DocumentTextTarget::Block { block_id } => {
                DocumentCommand::ReplaceBlockText { block_id, content }
            }
            DocumentTextTarget::TableCell {
                block_id,
                row_id,
                cell_id,
            } => DocumentCommand::ReplaceTableCellText {
                block_id,
                row_id,
                cell_id,
                content,
            },
        });
        let new_end = range.start + replacement.chars().count();
        for (kind, notes) in [
            (DocumentNoteKind::Footnote, &model.page_semantics.footnotes),
            (DocumentNoteKind::Endnote, &model.page_semantics.endnotes),
        ] {
            for note in notes {
                let target = &note.anchor;
                if target.block_id != range.block_id
                    || target.row_id != range.row_id
                    || target.cell_id != range.cell_id
                    || target.end <= range.start
                {
                    continue;
                }
                let mut shifted = note.clone();
                shifted.anchor.start = if target.start >= range.end {
                    new_end + (target.start - range.end)
                } else {
                    target.start.min(range.start)
                };
                shifted.anchor.end = if target.end >= range.end {
                    new_end + (target.end - range.end)
                } else {
                    new_end
                };
                if shifted.anchor != *target {
                    commands.push(DocumentCommand::UpsertNote {
                        note_kind: kind,
                        note: shifted,
                    });
                }
            }
        }
    }
    if commands.is_empty() {
        return Err(AppError::BadRequest("建议没有更改选中文字".into()));
    }
    Ok(commands)
}
