//! A clipboard token is correlation only. Authorization, source coordinates
//! and the set of affected threads all come from server state.
use super::*;
use crate::auth::CurrentUser;
use oo_protocol::ArtifactCommandEnvelope;
use oo_spreadsheet::{ClearRangeMode, SpreadsheetPasteMode};
use std::collections::BTreeSet;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub(super) struct Transfer {
    id: String,
    pending: bool,
    from: GridRange,
    to: GridRange,
    destination: String,
    threads: BTreeSet<String>,
}

fn invalid() -> AppError {
    AppError::BadRequest("剪切记录已变化，请撤销剪切后重试，或仅粘贴值".into())
}

impl Transfer {
    pub(super) fn inverse(&mut self, sheet: &mut String) {
        if !self.pending {
            std::mem::swap(&mut self.from, &mut self.to);
            std::mem::swap(sheet, &mut self.destination);
        }
    }

    pub(super) fn relocate(
        &self,
        thread: &str,
        sheet: &mut String,
        point: &mut GridRange,
    ) -> Result<(), AppError> {
        if self.pending || !self.threads.contains(thread) {
            return Ok(());
        }
        if !super::super::overlaps(self.from, *point) {
            return Err(invalid());
        }
        let offset_row = point.start_row - self.from.start_row;
        let offset_col = point.start_column - self.from.start_column;
        *point = super::point(
            self.to.start_row + offset_row,
            self.to.start_column + offset_col,
        );
        sheet.clone_from(&self.destination);
        Ok(())
    }
}

fn cut_id(cmd: &SpreadsheetCommand) -> Option<&str> {
    match cmd {
        SpreadsheetCommand::ClearRange { cut_id, .. }
        | SpreadsheetCommand::PasteRange { cut_id, .. } => cut_id.as_deref(),
        _ => None,
    }
}

pub(super) async fn correlation(
    state: &AppState,
    user: &CurrentUser,
    envelope: &ArtifactCommandEnvelope,
    commands: &[SpreadsheetCommand],
    model: &oo_schema::SpreadsheetModel,
) -> Result<Option<CoordinateEdits>, AppError> {
    use SpreadsheetCommand::*;
    let Some(token) = commands.iter().find_map(cut_id) else {
        return Ok(None);
    };
    if uuid::Uuid::parse_str(token).is_err()
        || commands.iter().any(|c| cut_id(c) != Some(token))
        || commands.len() > 256
        || envelope.origin != oo_protocol::TransactionOrigin::Local
    {
        return Err(invalid());
    }
    let id = &envelope.artifact_id;
    // Never carry discussions across a protection boundary. Ordinary
    // copy/paste keeps its own grid authorization and does not move threads.
    if read(state, id).await?.protected() {
        return Err(AppError::Forbidden);
    }
    let mut edits = Vec::<Edit>::new();
    let overlaps = super::super::overlaps;
    if matches!(commands[0], ClearRange { .. }) {
        for cmd in commands {
            let ClearRange {
                sheet_id,
                range,
                mode: ClearRangeMode::Contents,
                ..
            } = cmd
            else {
                return Err(invalid());
            };
            if edits.iter().any(|e| {
                e.sheet_id == *sheet_id
                    && e.transfer
                        .as_ref()
                        .is_some_and(|t| overlaps(t.from, *range))
            }) {
                return Err(invalid());
            }
            edits.push(Edit {
                sheet_id: sheet_id.clone(),
                rows: true,
                insert: false,
                at: 0,
                count: 0,
                band: None,
                sorted: None,
                splits: vec![],
                joins: vec![],
                transfer: Some(Transfer {
                    id: token.to_owned(),
                    pending: true,
                    from: *range,
                    to: *range,
                    destination: sheet_id.clone(),
                    threads: BTreeSet::new(),
                }),
            });
        }
        let rows: Vec<(String, String)> = sqlx::query_as(
            "SELECT thread_id,anchor_json FROM artifact_review_threads WHERE artifact_id=?",
        )
        .bind(id)
        .fetch_all(&state.pool)
        .await?;
        for (thread, raw) in rows {
            let a: SpreadsheetReviewAnchor = serde_json::from_str(&raw).map_err(|_| invalid())?;
            for edit in &mut edits {
                let t = edit.transfer.as_mut().ok_or_else(invalid)?;
                if a.sheet_id == edit.sheet_id && overlaps(t.from, point(a.row, a.column)) {
                    t.threads.insert(thread);
                    break;
                }
            }
        }
    } else {
        let prior:Option<String>=sqlx::query_scalar("SELECT c.edits_json FROM spreadsheet_axis_changes c
            JOIN artifact_transactions t USING (artifact_id,version)
            WHERE c.artifact_id=? AND c.version=? AND t.author_id=? AND t.client_actor_id=? AND t.origin='local'")
            .bind(id).bind(envelope.base_revision as i64).bind(&user.id).bind(&envelope.actor_id)
            .fetch_optional(&state.pool).await?;
        let source: Vec<Edit> =
            serde_json::from_str(&prior.ok_or_else(invalid)?).map_err(|_| invalid())?;
        if source.len() != commands.len() {
            return Err(invalid());
        }
        for (mut edit, cmd) in source.into_iter().zip(commands) {
            let PasteRange {
                sheet_id,
                start_row,
                start_column,
                row_count,
                column_count,
                mode: SpreadsheetPasteMode::All,
                source_origin: Some(origin),
                ..
            } = cmd
            else {
                return Err(invalid());
            };
            let t = edit.transfer.as_mut().ok_or_else(invalid)?;
            if !t.pending
                || t.id != token
                || t.from.start_row != origin.row
                || t.from.start_column != origin.column
                || t.from.end_row.checked_sub(origin.row) != row_count.checked_sub(1)
                || t.from.end_column.checked_sub(origin.column) != column_count.checked_sub(1)
            {
                return Err(invalid());
            }
            let to = GridRange {
                start_row: *start_row,
                start_column: *start_column,
                end_row: start_row
                    .checked_add(row_count.checked_sub(1).ok_or_else(invalid)?)
                    .ok_or_else(invalid)?,
                end_column: start_column
                    .checked_add(column_count.checked_sub(1).ok_or_else(invalid)?)
                    .ok_or_else(invalid)?,
            };
            let target = model
                .sheets
                .iter()
                .find(|s| s.id == *sheet_id)
                .ok_or_else(invalid)?;
            if to.end_row >= 1_048_576
                || to.end_column >= 16_384
                || (!t.threads.is_empty()
                    && target
                        .metadata
                        .merged_ranges
                        .iter()
                        .any(|r| overlaps(to, *r)))
                || edits.iter().any(|e| {
                    e.transfer.as_ref().is_some_and(|other| {
                        other.destination == *sheet_id && overlaps(other.to, to)
                    })
                })
            {
                return Err(invalid());
            }
            t.to = to;
            t.pending = false;
            t.destination.clone_from(sheet_id);
            edits.push(edit);
        }
    }
    Ok(Some(CoordinateEdits(edits)))
}
