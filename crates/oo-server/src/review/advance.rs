//! Carry unrelated, open review ranges through a known accepted replacement.
//! Never infer a shift from similar text after an arbitrary edit.
use super::{
    anchor_context, quoted_text, suggestion, DocumentModel, DocumentReviewAnchor,
    DocumentReviewRange, DocumentSuggestion, MAX_ANCHOR_CONTEXT_BYTES,
};
use sqlx::{Row, SqliteConnection};
use std::collections::HashMap;

pub(crate) struct Acceptance<'a> {
    pub thread_id: &'a str,
    pub before: &'a DocumentModel,
    pub anchor: &'a DocumentReviewAnchor,
    pub suggestion: &'a DocumentSuggestion,
}

type Target<'a> = (&'a str, Option<&'a str>, Option<&'a str>);

fn target(range: &DocumentReviewRange) -> Target<'_> {
    (
        &range.block_id,
        range.row_id.as_deref(),
        range.cell_id.as_deref(),
    )
}

#[derive(Clone, Copy)]
struct Edit<'a> {
    destination: Option<&'a str>,
    start: usize,
    end: usize,
    inserted: usize,
}

impl Edit<'_> {
    fn shift(self, range: &mut DocumentReviewRange) -> Option<()> {
        // The preview treats equal starts (including two point insertions)
        // as ambiguous. Adjacent half-open spans are safe.
        if (range.start == self.start && !(self.destination.is_some() && self.end == 0))
            || (range.start < self.end && self.start < range.end)
        {
            return None;
        }
        if range.start >= self.end {
            let new_end = self.start.checked_add(self.inserted)?;
            range.start = new_end.checked_add(range.start - self.end)?;
            range.end = new_end.checked_add(range.end - self.end)?;
            if let Some(block_id) = self.destination {
                range.block_id = block_id.to_owned();
            }
        }
        Some(())
    }
}

fn advance(
    before: &DocumentModel,
    after: &DocumentModel,
    edits: &HashMap<Target<'_>, Edit<'_>>,
    mut anchor: DocumentReviewAnchor,
    context: &[String],
    revision: u64,
) -> Option<(DocumentReviewAnchor, Vec<String>)> {
    if !anchor.ranges.iter().any(|r| edits.contains_key(&target(r)))
        || anchor_context(before, &anchor).ok()? != context
    {
        return None;
    }
    let original = quoted_text(&anchor, context);
    for range in &mut anchor.ranges {
        if let Some(edit) = edits.get(&target(range)) {
            edit.shift(range)?;
        }
    }
    anchor.revision = revision;
    let next = anchor_context(after, &anchor).ok()?;
    if next.iter().map(String::len).sum::<usize>() > MAX_ANCHOR_CONTEXT_BYTES
        || quoted_text(&anchor, &next) != original
    {
        return None;
    }
    Some((anchor, next))
}

fn invalid(error: impl std::fmt::Display) -> sqlx::Error {
    sqlx::Error::Protocol(format!("修订引用更新失败：{error}"))
}

impl Acceptance<'_> {
    /// Runs after the accepted state and snapshot pointer CAS, on the same
    /// connection. Failures therefore roll back the decision and all shifts.
    pub(crate) async fn advance_open_reviews(
        &self,
        db: &mut SqliteConnection,
        artifact_id: &str,
        after: &DocumentModel,
        revision: u64,
    ) -> Result<(), sqlx::Error> {
        if self.suggestion.format.is_some() {
            return Ok(());
        }
        let mut edits = HashMap::new();
        if self.suggestion.structure.is_some() {
            let [first, .., last] = self.anchor.ranges.as_slice() else {
                return Err(invalid("合并段落缺少首尾引用"));
            };
            let inserted = self.suggestion.replacement.chars().count();
            // The suffix of the last paragraph now lives in the first one.
            // Interior and overlapping targets cannot be relocated safely.
            edits.insert(
                target(first),
                Edit {
                    start: first.start,
                    end: first.end,
                    inserted,
                    destination: None,
                },
            );
            edits.insert(
                target(last),
                Edit {
                    start: 0,
                    end: last.end,
                    inserted: first.start + inserted,
                    destination: Some(&first.block_id),
                },
            );
        } else {
            let replacements = suggestion::replacement_parts(
                &self.suggestion.replacement,
                self.anchor.ranges.len(),
            )
            .map_err(|_| invalid("替换行数错误"))?;
            for (range, replacement) in self.anchor.ranges.iter().zip(replacements) {
                let original = super::range_text(self.before, range)
                    .map_err(|_| invalid("无法定位替换范围"))?;
                if !original
                    .text
                    .chars()
                    .skip(range.start)
                    .take(range.end - range.start)
                    .eq(replacement.chars())
                {
                    edits.insert(
                        target(range),
                        Edit {
                            start: range.start,
                            end: range.end,
                            inserted: replacement.chars().count(),
                            destination: None,
                        },
                    );
                }
            }
        }
        if edits.is_empty() {
            return Ok(());
        }
        let rows = sqlx::query(
            "SELECT thread_id, anchor_json, anchor_context_json, suggestion_json FROM artifact_review_threads
             WHERE artifact_id = ? AND state = 'open' AND anchor_context_json IS NOT NULL",
        )
        .bind(artifact_id)
        .fetch_all(&mut *db)
        .await?;
        for row in rows {
            let anchor: DocumentReviewAnchor =
                serde_json::from_str(row.try_get("anchor_json")?).map_err(invalid)?;
            // Whole-paragraph formatting belongs to the removed block, not to
            // the surviving paragraph that happens to contain the quoted text.
            if self.suggestion.structure.is_some()
                && anchor.ranges.iter().any(|r| {
                    edits
                        .get(&target(r))
                        .is_some_and(|e| e.destination.is_some())
                })
            {
                if let Some(raw) = row.try_get::<Option<String>, _>("suggestion_json")? {
                    let pending: DocumentSuggestion =
                        serde_json::from_str(&raw).map_err(invalid)?;
                    if matches!(
                        pending.format,
                        Some(
                            suggestion::FormatChange::Alignment(_)
                                | suggestion::FormatChange::Layout(_)
                        )
                    ) {
                        continue;
                    }
                }
            }
            let context: Option<Vec<String>> =
                serde_json::from_str(row.try_get("anchor_context_json")?).map_err(invalid)?;
            let Some(context) = context else { continue };
            let Some((updated, next)) =
                advance(self.before, after, &edits, anchor, &context, revision)
            else {
                continue;
            };
            // Preserve the original creation payload for idempotent retries.
            // The decision version is independent of these view coordinates.
            sqlx::query(
                "UPDATE artifact_review_threads SET anchor_json = ?, anchor_context_json = ?
                 WHERE artifact_id = ? AND thread_id = ? AND state = 'open'",
            )
            .bind(serde_json::to_string(&updated).map_err(invalid)?)
            .bind(serde_json::to_string(&next).map_err(invalid)?)
            .bind(artifact_id)
            .bind(row.try_get::<&str, _>("thread_id")?)
            .execute(&mut *db)
            .await?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn range(start: usize, end: usize) -> DocumentReviewRange {
        DocumentReviewRange {
            block_id: "block-1".to_owned(),
            row_id: None,
            cell_id: None,
            start,
            end,
        }
    }

    #[test]
    fn join_keeps_a_tail_starting_at_the_untouched_boundary() {
        let mut tail = range(0, 2);
        Edit {
            start: 0,
            end: 0,
            inserted: 3,
            destination: Some("first"),
        }
        .shift(&mut tail)
        .unwrap();
        assert_eq!(tail.block_id, "first");
        assert_eq!((tail.start, tail.end), (3, 5));
    }

    #[test]
    fn insertion_deletion_and_half_open_boundaries() {
        let insert = Edit {
            start: 1,
            end: 1,
            inserted: 2,
            destination: None,
        };
        let delete = Edit {
            start: 1,
            end: 4,
            inserted: 0,
            destination: None,
        };
        for (edit, from, to) in [
            (insert, range(1, 1), None),
            (insert, range(1, 3), None),
            (insert, range(0, 3), None),
            (insert, range(0, 1), Some(range(0, 1))),
            (insert, range(3, 4), Some(range(5, 6))),
            (delete, range(0, 1), Some(range(0, 1))),
            (delete, range(2, 2), None),
            (delete, range(2, 5), None),
            (delete, range(4, 4), Some(range(1, 1))),
            (delete, range(4, 6), Some(range(1, 3))),
        ] {
            let mut shifted = from.clone();
            assert_eq!(edit.shift(&mut shifted).map(|_| shifted), to, "{from:?}");
        }
    }

    #[test]
    fn repeated_unicode_text_moves_by_the_known_edit_only() {
        let mut before = DocumentModel::empty();
        let original = "甲🙂春🙂春";
        before.blocks[0].content.as_mut().unwrap().text = original.into();
        let mut after = before.clone();
        after.blocks[0].content.as_mut().unwrap().text = "四季如🙂春🙂春".into();
        let edits = HashMap::from([(
            ("block-1", None, None),
            Edit {
                start: 0,
                end: 1,
                inserted: 3,
                destination: None,
            },
        )]);
        let anchor = DocumentReviewAnchor {
            version: 2,
            revision: 2,
            ranges: vec![range(3, 5)],
        };
        let (updated, context) = advance(
            &before,
            &after,
            &edits,
            anchor.clone(),
            &[original.into()],
            3,
        )
        .unwrap();
        assert_eq!(updated.ranges, vec![range(5, 7)]);
        assert_eq!(updated.revision, 3);
        assert_eq!(quoted_text(&updated, &context), "🙂春");
        assert!(advance(
            &before,
            &after,
            &edits,
            anchor.clone(),
            &["乙🙂春🙂春".into()],
            3
        )
        .is_none());
        after.blocks[0].content.as_mut().unwrap().text = "四季如🙂春🙂冬".into();
        assert!(advance(&before, &after, &edits, anchor, &[original.into()], 3).is_none());
    }

    #[test]
    fn independent_cells_never_share_offsets() {
        let mut other = range(1, 2);
        other.row_id = Some("row".into());
        other.cell_id = Some("left".into());
        let mut changed = other.clone();
        changed.cell_id = Some("right".into());
        let edits = HashMap::from([(
            target(&changed),
            Edit {
                start: 1,
                end: 2,
                inserted: 4,
                destination: None,
            },
        )]);
        assert!(!edits.contains_key(&target(&other)));
        assert!(!edits.contains_key(&target(&range(1, 2))));
    }
}
