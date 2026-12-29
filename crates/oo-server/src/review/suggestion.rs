//! Translate an accepted review into one canonical transaction. Each selected
//! target keeps its identity unless the reviewer explicitly joins paragraphs.
use super::{range_text, AppError, DocumentReviewAnchor, DocumentSuggestion};
use oo_document::search::{replace_rich_text_matches, DocumentSearchMatch, DocumentTextTarget};
use oo_document::{DocumentCommand, DocumentNoteKind};
use oo_document::{InlineStylePatch, TextRange};
use oo_schema::{DocumentModel, InlineStyle};
use serde::{Deserialize, Serialize};
mod alignment;
mod layout;
mod values;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(untagged)]
pub enum FormatChange {
    Toggle(ToggleChange),
    Value(values::ValueChange),
    Clear(ClearChange),
    Alignment(alignment::AlignmentChange),
    Layout(layout::LayoutChange),
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ToggleChange {
    attribute: Attribute,
    enabled: bool,
    // One bit per selected scalar in anchor order, excluding range separators.
    // Run boundaries can change when a different attribute is accepted.
    original: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Attribute {
    Bold,
    Italic,
    Underline,
    Strikethrough,
}

impl ToggleChange {
    pub(super) fn changes_anything(&self) -> bool {
        self.original.contains(if self.enabled { '0' } else { '1' })
    }

    pub(super) fn matches(
        &self,
        model: &DocumentModel,
        anchor: &DocumentReviewAnchor,
    ) -> Result<bool, AppError> {
        let mut bits = self.original.as_bytes();
        for r in &anchor.ranges {
            let len = r.end - r.start;
            if bits.len() < len {
                return Ok(false);
            }
            let (selected, rest) = bits.split_at(len);
            bits = rest;
            let source = range_text(model, r)?;
            if source.runs.is_empty() && selected.iter().any(|&b| b != b'0') {
                return Ok(false);
            }
            for run in &source.runs {
                let start = run.start.max(r.start);
                let end = run.end.min(r.end);
                if start >= end {
                    continue;
                }
                let on = match self.attribute {
                    Attribute::Bold => run.style.bold,
                    Attribute::Italic => run.style.italic,
                    Attribute::Underline => run.style.underline,
                    Attribute::Strikethrough => run.style.strikethrough,
                };
                let expected = if on { b'1' } else { b'0' };
                if selected[start - r.start..end - r.start]
                    .iter()
                    .any(|&b| b != expected)
                {
                    return Ok(false);
                }
            }
        }
        Ok(bits.is_empty())
    }

    fn patch(&self) -> InlineStylePatch {
        let mut patch = InlineStylePatch::default();
        let value = Some(Some(self.enabled));
        match self.attribute {
            Attribute::Bold => patch.bold = value,
            Attribute::Italic => patch.italic = value,
            Attribute::Underline => patch.underline = value,
            Attribute::Strikethrough => patch.strikethrough = value,
        }
        patch
    }
}

// Coalesce adjacent runs across range boundaries. Links have no bearing on
// presentation and may legitimately change while a suggestion is pending.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ClearChange {
    attribute: ClearAttribute,
    original: Vec<StyleSpan>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum ClearAttribute {
    ClearFormat,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct StyleSpan {
    count: usize,
    style: InlineStyle,
}

fn selected_styles(
    model: &DocumentModel,
    anchor: &DocumentReviewAnchor,
    mut visit: impl FnMut(usize, &InlineStyle),
) -> Result<(), AppError> {
    for range in &anchor.ranges {
        let source = range_text(model, range)?;
        if source.runs.is_empty() && range.end > range.start {
            visit(range.end - range.start, &InlineStyle::default());
        }
        for run in &source.runs {
            let start = range.start.max(run.start);
            let end = range.end.min(run.end);
            if end > start {
                visit(end - start, &run.style);
            }
        }
    }
    Ok(())
}

impl ClearChange {
    fn matches(
        &self,
        model: &DocumentModel,
        anchor: &DocumentReviewAnchor,
    ) -> Result<bool, AppError> {
        let mut actual: Vec<StyleSpan> = Vec::new();
        selected_styles(model, anchor, |count, source| {
            let style = InlineStyle {
                link: None,
                ..source.clone()
            };
            if let Some(last) = actual.last_mut().filter(|span| span.style == style) {
                last.count += count;
            } else {
                actual.push(StyleSpan { count, style });
            }
        })?;
        Ok(actual == self.original)
    }
}

impl FormatChange {
    pub(super) fn changes_anything(&self) -> Result<bool, AppError> {
        match self {
            Self::Toggle(change) => Ok(change.changes_anything()),
            Self::Value(change) => change.changes_anything(),
            Self::Layout(change) => Ok(change.changes_anything()),
            Self::Alignment(change) => Ok(change.changes_anything()),
            Self::Clear(change) => Ok(change
                .original
                .iter()
                .any(|span| span.style != InlineStyle::default())),
        }
    }
    pub(super) fn matches(
        &self,
        model: &DocumentModel,
        anchor: &DocumentReviewAnchor,
    ) -> Result<bool, AppError> {
        match self {
            Self::Toggle(change) => change.matches(model, anchor),
            Self::Value(change) => change.matches(model, anchor),
            Self::Clear(change) => change.matches(model, anchor),
            Self::Layout(change) => change.matches(model, anchor),
            Self::Alignment(change) => change.matches(model, anchor),
        }
    }
    fn commands(
        &self,
        model: &DocumentModel,
        anchor: &DocumentReviewAnchor,
    ) -> Result<Vec<DocumentCommand>, AppError> {
        if !self.matches(model, anchor)? || !self.changes_anything()? {
            return Err(AppError::VersionConflict);
        }
        let patch = match self {
            Self::Toggle(change) => change.patch(),
            Self::Value(change) => change.patch()?,
            Self::Clear(_) => InlineStylePatch::clear_format(),
            Self::Layout(change) => return Ok(change.commands(anchor)),
            Self::Alignment(change) => return Ok(change.commands(anchor)),
        };
        Ok(anchor
            .ranges
            .iter()
            .filter(|r| r.start < r.end)
            .map(|r| {
                let range = TextRange {
                    start: r.start,
                    end: r.end,
                };
                let block_id = r.block_id.clone();
                match (&r.row_id, &r.cell_id) {
                    (Some(row), Some(cell)) => DocumentCommand::PatchTableCellInlineRange {
                        block_id,
                        row_id: row.clone(),
                        cell_id: cell.clone(),
                        range,
                        patch: patch.clone(),
                    },
                    _ => DocumentCommand::PatchInlineRange {
                        block_id,
                        range,
                        patch: patch.clone(),
                    },
                }
            })
            .collect())
    }
}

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
    if let Some(super::StructureChange::JoinParagraphs) = suggestion.structure {
        if suggestion.format.is_some() {
            return Err(AppError::BadRequest(
                "不能同时提交合并段落和格式建议".into(),
            ));
        }
        let ranges = anchor
            .ranges
            .iter()
            .map(|range| oo_schema::DocumentTextAnchor {
                block_id: range.block_id.clone(),
                row_id: range.row_id.clone(),
                cell_id: range.cell_id.clone(),
                start: range.start,
                end: range.end,
            })
            .collect::<Vec<_>>();
        return oo_document::join_paragraphs(model, &ranges, &suggestion.replacement)
            .map_err(|reason| AppError::BadRequest(reason.into()));
    }
    if let Some(format) = &suggestion.format {
        return format.commands(model, anchor);
    }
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
                images: None,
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
