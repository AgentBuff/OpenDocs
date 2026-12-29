//! Paragraph layout stays in review metadata until acceptance. Only the requested
//! field may be changed, even when the client supplies a full reference layout.
use super::{AppError, DocumentCommand, DocumentModel, DocumentReviewAnchor};
use oo_document::BlockPresentationPatch;
use oo_schema::{LineHeight, ListPresentation, ParagraphSpacing};
use serde::{Deserialize, Serialize};
use std::collections::HashMap;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct LayoutChange {
    attribute: Attribute,
    field: Field,
    original: Vec<Layout>,
    value: Vec<f32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    list_step: Option<i8>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Attribute {
    ParagraphLayout,
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Field {
    LineHeight,
    IndentStart,
    SpacingBefore,
    SpacingAfter,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Layout {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    list: Option<ListPresentation>,
    line_height: LineHeight,
    indent_start: f32,
    spacing_before: ParagraphSpacing,
    spacing_after: ParagraphSpacing,
}

impl LayoutChange {
    // Do not accept a replacement list definition from review metadata. Only
    // move a single level on the exact list that was selected by the reviewer.
    fn level_delta(&self, list: &ListPresentation) -> i8 {
        let maximum = if list.levels.is_some() { 8 } else { 9 };
        match self.list_step {
            Some(1) if list.level < maximum => 1,
            Some(-1) if list.level > 0 => -1,
            _ => 0,
        }
    }
    fn changed(&self, old: &Layout, next: f32) -> bool {
        match self.field {
            Field::LineHeight => old.line_height != LineHeight::Multiple(next),
            Field::IndentStart => old
                .list
                .as_ref()
                .map_or(old.indent_start != next, |list| self.level_delta(list) != 0),
            Field::SpacingBefore => old.spacing_before != ParagraphSpacing::Pixels(next),
            Field::SpacingAfter => old.spacing_after != ParagraphSpacing::Pixels(next),
        }
    }
    pub(super) fn changes_anything(&self) -> bool {
        let has_list = self.original.iter().any(|old| old.list.is_some());
        if has_list != self.list_step.is_some()
            || (has_list
                && (self.field != Field::IndentStart || !matches!(self.list_step, Some(-1 | 1))))
        {
            return false;
        }
        self.value.len() == self.original.len()
            && self.original.iter().zip(&self.value).all(|(old, &next)| {
                old.list.as_ref().is_none_or(|list| {
                    let expected =
                        (old.indent_start + f32::from(self.level_delta(list))).clamp(-20., 20.);
                    (expected - next).abs() <= 0.00001
                })
            })
            && self.value.iter().all(|&v| match self.field {
                Field::LineHeight => LineHeight::Multiple(v).valid(),
                Field::IndentStart => (-20.0..=20.0).contains(&v),
                _ => ParagraphSpacing::Pixels(v).valid(),
            })
            && self
                .original
                .iter()
                .zip(&self.value)
                .any(|(old, &next)| self.changed(old, next))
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
                "段落排版修订需要逐段提供原始值，不能包含单元格".into(),
            ));
        }
        let blocks: HashMap<_, _> = model
            .blocks
            .iter()
            .filter(|b| b.content.is_some())
            .map(|b| (&b.id, &b.presentation))
            .collect();
        Ok(anchor
            .ranges
            .iter()
            .zip(&self.original)
            .all(|(range, old)| {
                blocks.get(&range.block_id).is_some_and(|p| {
                    let current = Layout {
                        list: if self.field == Field::IndentStart {
                            p.list.clone()
                        } else {
                            None
                        },
                        line_height: p.line_height,
                        indent_start: p.indent_start,
                        spacing_before: p.spacing_before,
                        spacing_after: p.spacing_after,
                    };
                    current == *old
                })
            }))
    }
    pub(super) fn commands(&self, anchor: &DocumentReviewAnchor) -> Vec<DocumentCommand> {
        anchor
            .ranges
            .iter()
            .zip(&self.original)
            .zip(&self.value)
            .filter_map(|((r, old), &value)| {
                if !self.changed(old, value) {
                    return None;
                }
                let mut patch = BlockPresentationPatch::default();
                match self.field {
                    Field::LineHeight => {
                        patch.line_height = Some(Some(LineHeight::Multiple(value)))
                    }
                    Field::IndentStart => {
                        if let Some(list) = &old.list {
                            let delta = self.level_delta(list);
                            let mut next = list.clone();
                            next.level = list.level.saturating_add_signed(delta);
                            patch.list = Some(Some(next));
                            patch.indent_start =
                                Some(Some((old.indent_start + f32::from(delta)).clamp(-20., 20.)));
                        } else {
                            patch.indent_start = Some(Some(value));
                        }
                    }
                    Field::SpacingBefore => {
                        patch.spacing_before = Some(Some(ParagraphSpacing::Pixels(value)))
                    }
                    Field::SpacingAfter => {
                        patch.spacing_after = Some(Some(ParagraphSpacing::Pixels(value)))
                    }
                }
                Some(DocumentCommand::SetBlockPresentation {
                    block_id: r.block_id.clone(),
                    patch,
                })
            })
            .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn list_steps_preserve_numbering_and_reject_forged_layouts() {
        let mut change: LayoutChange = serde_json::from_value(json!({
            "attribute":"paragraphLayout","field":"indentStart","listStep":1,
            "original":[{"lineHeight":1,"indentStart":0,"spacingBefore":0,"spacingAfter":0,
                "list":{"kind":"ordered","level":2,"continuePrevious":true}}],"value":[1]
        }))
        .unwrap();
        let anchor: DocumentReviewAnchor = serde_json::from_value(json!({
            "version":2,"revision":1,"ranges":[{"blockId":"p","start":0,"end":1}]
        }))
        .unwrap();
        assert!(change.changes_anything());
        let DocumentCommand::SetBlockPresentation { patch, .. } = &change.commands(&anchor)[0]
        else {
            panic!()
        };
        let list = patch.list.as_ref().unwrap().as_ref().unwrap();
        assert!(list.continue_previous);
        assert_eq!(list.level, 3);
        assert_eq!(patch.indent_start, Some(Some(1.)));
        change.value[0] = 2.;
        assert!(!change.changes_anything());
        change.value[0] = 1.;
        for step in [None, Some(0), Some(2), Some(-1)] {
            change.list_step = step;
            assert!(!change.changes_anything());
        }
    }

    #[test]
    fn accepts_only_valid_distinct_per_paragraph_values() {
        let mut change:LayoutChange=serde_json::from_value(json!({
            "attribute":"paragraphLayout","field":"lineHeight",
            "original":[{"lineHeight":1,"indentStart":0,"spacingBefore":0,"spacingAfter":0}],"value":[1.5]
        })).unwrap();
        let anchor: DocumentReviewAnchor = serde_json::from_value(json!({
            "version":2,"revision":1,"ranges":[{"blockId":"p","start":0,"end":1}]
        }))
        .unwrap();
        assert!(change.changes_anything());
        assert!(
            matches!(&change.commands(&anchor)[0],DocumentCommand::SetBlockPresentation{patch,..}
            if patch.line_height==Some(Some(LineHeight::Multiple(1.5))) && patch.indent_start.is_none())
        );
        for v in [vec![1.], vec![], vec![1.5, 2.], vec![0.], vec![11.]] {
            change.value = v;
            assert!(!change.changes_anything());
        }
        change.field = Field::IndentStart;
        change.value = vec![21.];
        assert!(!change.changes_anything());
    }
}
