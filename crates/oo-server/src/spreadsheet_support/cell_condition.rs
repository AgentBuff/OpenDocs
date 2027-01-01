//! Conditional single-cell writes. The normal numeric If-Match remains strict.
//! Only the canonical transaction journal proves that the addressed cell
//! survived every revision. An equal current value alone cannot prove that.
use axum::http::{header::IF_MATCH, HeaderMap};
use oo_protocol::{ArtifactCommandEnvelope, CommandRecord, TransactionOrigin};
use oo_spreadsheet::SpreadsheetCommand;

use super::spreadsheet_command_from_record;
use crate::error::AppError;

type Target = (String, u32, u32);

pub(crate) struct Condition {
    protection: i64,
    target: Target,
}

// Extract the spreadsheet-specific validator, passing its revision through
// the same body/header/idempotency checks as an ordinary transaction.
pub(super) fn extract(headers: &mut HeaderMap) -> Result<Option<i64>, AppError> {
    let mut matches = headers.get_all(IF_MATCH).iter();
    let Some(raw) = matches.next() else {
        return Ok(None);
    };
    if matches.next().is_some() {
        return Err(invalid());
    }
    let raw = raw.to_str().map_err(|_| invalid())?.trim();
    let Some(tag) = raw.strip_prefix("\"ss-cell-v1:") else {
        return Ok(None);
    };
    let (policy, base) = tag
        .strip_suffix('"')
        .and_then(|s| s.split_once(':'))
        .ok_or_else(invalid)?;
    let number = |s: &str| {
        let n = s.parse::<i64>().map_err(|_| invalid())?;
        if n < 0 || n.to_string() != s {
            return Err(invalid());
        }
        Ok(n)
    };
    let protection = number(policy)?;
    if number(base)? == 0 {
        return Err(invalid());
    }
    let revision = base.parse().map_err(|_| invalid())?;
    headers.insert(IF_MATCH, revision);
    Ok(Some(protection))
}

fn invalid() -> AppError {
    AppError::BadRequest("单格提交条件无效，请重新打开表格".into())
}

fn target(commands: &[CommandRecord]) -> Option<Target> {
    let [record] = commands else { return None };
    let SpreadsheetCommand::SetCell {
        sheet_id,
        row,
        column,
        value: Some(value),
        formula: None,
        ..
    } = spreadsheet_command_from_record(record.clone()).ok()?
    else {
        return None;
    };
    (value.is_string() || value.is_number() || value.is_boolean())
        .then_some((sheet_id, row, column))
}

fn cell_key((sheet, row, column): &Target) -> String {
    format!("spreadsheet.cell\u{1f}{sheet}:{row}:{column}")
}

impl Condition {
    pub(super) fn new(protection: i64, tx: &ArtifactCommandEnvelope) -> Result<Self, AppError> {
        if tx.origin != TransactionOrigin::Local {
            return Err(invalid());
        }
        Ok(Self {
            protection,
            target: target(&tx.commands).ok_or_else(invalid)?,
        })
    }

    // Caller holds the write lock, has authenticated the editor and handled
    // any replay. Only the base revision changes, never the command or IDs.
    pub(super) async fn check(
        self,
        state: &crate::AppState,
        current: i64,
        version: i64,
        tx: &mut ArtifactCommandEnvelope,
    ) -> Result<(), AppError> {
        let base = i64::try_from(tx.base_revision).map_err(|_| invalid())?;
        if self.protection != version || base < 1 || current < base || current - base > 64 {
            return Err(AppError::VersionConflict);
        }
        if current == base {
            return Ok(());
        }
        // Bounded indexed range, with gaps for non-local, structural or
        // oversized entries. A gap always requires a fresh review.
        let batches: Vec<(i64, String, String)> = sqlx::query_as(
            "SELECT version, commands_json, changed_entities_json FROM artifact_transactions
             WHERE artifact_id = ? AND version > ? AND version <= ?
               AND base_version = version - 1 AND origin = 'local' AND structure_changed = 0
               AND length(CAST(commands_json AS BLOB)) <= 65536
               AND length(CAST(changed_entities_json AS BLOB)) <= 65536
             ORDER BY version",
        )
        .bind(&tx.artifact_id)
        .bind(base)
        .bind(current)
        .fetch_all(&state.pool)
        .await?;
        if batches.len() as i64 != current - base {
            return Err(AppError::VersionConflict);
        }
        let requested = cell_key(&self.target);
        for (i, (revision, json, entities)) in batches.iter().enumerate() {
            let other = serde_json::from_str::<Vec<CommandRecord>>(json)
                .ok()
                .and_then(|commands| target(&commands))
                .ok_or(AppError::VersionConflict)?;
            // A distinct source can still change the target through a formula.
            // Require a complete invalidation record matching the original edit.
            let changed = serde_json::from_str::<Vec<String>>(entities)
                .map_err(|_| AppError::VersionConflict)?;
            if *revision != base + i as i64 + 1
                || other == self.target
                || !changed.contains(&cell_key(&other))
                || changed.contains(&requested)
            {
                return Err(AppError::VersionConflict);
            }
        }
        tx.base_revision = current as u64;
        Ok(())
    }
}
