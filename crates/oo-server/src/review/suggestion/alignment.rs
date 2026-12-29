//! Alignment is scoped to each paragraph, even if only a few characters
//! were selected. A table cell is never a request to align its parent block.
use super::{AppError, DocumentCommand, DocumentModel, DocumentReviewAnchor};
use oo_document::BlockPresentationPatch;
use oo_schema::BlockAlignment;
use serde::{Deserialize, Serialize};
use std::collections::HashMap;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct AlignmentChange {
    attribute: Attribute,
    original: Vec<Alignment>,
    value: Alignment,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Attribute {
    ParagraphAlignment,
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Alignment {
    align: BlockAlignment,
    word_break: bool,
}

impl AlignmentChange {
    pub(super) fn changes_anything(&self) -> bool {
        (!self.value.word_break || self.value.align == BlockAlignment::Justify)
            && self.original.iter().any(|original| original != &self.value)
    }

    pub(super) fn matches(
        &self,
        model: &DocumentModel,
        anchor: &DocumentReviewAnchor,
    ) -> Result<bool, AppError> {
        if self.original.len() != anchor.ranges.len()
            || anchor
                .ranges
                .iter()
                .any(|r| r.cell_id.is_some() || r.row_id.is_some())
        {
            return Err(AppError::BadRequest(
                "段落对齐修订需要逐段提供原始对齐方式，不能包含单元格".into(),
            ));
        }
        let paragraphs: HashMap<_, _> = model
            .blocks
            .iter()
            .filter(|b| b.content.is_some())
            .map(|b| (b.id.as_str(), &b.presentation))
            .collect();
        Ok(anchor
            .ranges
            .iter()
            .zip(&self.original)
            .all(|(range, original)| {
                paragraphs
                    .get(range.block_id.as_str())
                    .is_some_and(|style| {
                        style.align == original.align && style.word_break == original.word_break
                    })
            }))
    }

    pub(super) fn commands(&self, anchor: &DocumentReviewAnchor) -> Vec<DocumentCommand> {
        anchor
            .ranges
            .iter()
            .zip(&self.original)
            .filter(|(_, original)| **original != self.value)
            .map(|(range, _)| DocumentCommand::SetBlockPresentation {
                block_id: range.block_id.clone(),
                patch: BlockPresentationPatch {
                    align: Some(Some(self.value.align)),
                    word_break: Some(Some(self.value.word_break)),
                    ..Default::default()
                },
            })
            .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn alignment_only_patches_changed_paragraphs_and_preserves_other_properties() {
        let mut change: AlignmentChange = serde_json::from_value(json!({
            "attribute":"paragraphAlignment",
            "original":[{"align":"justify","wordBreak":false},{"align":"justify","wordBreak":true}],
            "value":{"align":"justify","wordBreak":true}
        }))
        .unwrap();
        let anchor: DocumentReviewAnchor = serde_json::from_value(json!({
            "version":2,"revision":1,"ranges":[{"blockId":"a","start":1,"end":3},{"blockId":"b","start":0,"end":2}]
        })).unwrap();
        assert!(change.changes_anything());
        assert_eq!(
            serde_json::to_value(change.commands(&anchor)).unwrap(),
            json!([{
                "type":"setBlockPresentation","blockId":"a","patch":{"align":"justify","wordBreak":true}
            }])
        );
        change.value.align = BlockAlignment::Center;
        assert!(!change.changes_anything());
    }
}
