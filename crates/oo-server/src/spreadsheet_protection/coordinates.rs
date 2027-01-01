//! Rebase collaboration addresses in the same transaction as a grid commit.
//! The journal stores only row/column geometry. Restoring an old grid must
//! never resurrect grants, deleted comments, or former collaborators.
mod cut;
mod regions;
use super::{point, read, AppError, AppState, GridRange, SpreadsheetCommand};
use crate::review::SpreadsheetReviewAnchor;
use oo_spreadsheet::RowPermutation;
use serde::{Deserialize, Serialize};
use sqlx::{Sqlite, Transaction};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
struct Edit {
    sheet_id: String,
    rows: bool,
    insert: bool,
    at: u32,
    count: u32,
    band: Option<(u32, u32)>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    sorted: Option<RowPermutation>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    transfer: Option<cut::Transfer>,
    // Geometry only. An inverse operation must never restore past grants.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    splits: Vec<GridRange>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    joins: Vec<GridRange>,
}

impl Edit {
    fn command(command: &SpreadsheetCommand) -> Option<Self> {
        use SpreadsheetCommand::*;
        let (sheet_id, rows, insert, at, count) = match command {
            InsertRows {
                sheet_id,
                at,
                count,
            } => (sheet_id, true, true, at, count),
            DeleteRows {
                sheet_id,
                at,
                count,
            } => (sheet_id, true, false, at, count),
            InsertColumns {
                sheet_id,
                at,
                count,
            } => (sheet_id, false, true, at, count),
            DeleteColumns {
                sheet_id,
                at,
                count,
            } => (sheet_id, false, false, at, count),
            SortRange {
                sheet_id, range, ..
            } => {
                return Some(Self {
                    sheet_id: sheet_id.clone(),
                    rows: true,
                    insert: false,
                    at: range.start_row,
                    count: 0,
                    band: Some((range.start_column, range.end_column)),
                    sorted: Some(RowPermutation::new()),
                    transfer: None,
                    splits: vec![],
                    joins: vec![],
                })
            }
            ShiftCells {
                sheet_id,
                range,
                direction,
            } => {
                use oo_spreadsheet::CellShift::*;
                let (rows, at, end, band) = match direction {
                    Up | Down => (
                        true,
                        range.start_row,
                        range.end_row,
                        (range.start_column, range.end_column),
                    ),
                    Left | Right => (
                        false,
                        range.start_column,
                        range.end_column,
                        (range.start_row, range.end_row),
                    ),
                };
                return Some(Self {
                    sheet_id: sheet_id.clone(),
                    rows,
                    insert: matches!(direction, Down | Right),
                    at,
                    count: end.checked_sub(at)?.checked_add(1)?,
                    band: Some(band),
                    sorted: None,
                    transfer: None,
                    splits: vec![],
                    joins: vec![],
                });
            }
            _ => return None,
        };
        Some(Self {
            sheet_id: sheet_id.clone(),
            rows,
            insert,
            at: *at,
            count: *count,
            band: None,
            sorted: None,
            transfer: None,
            splits: vec![],
            joins: vec![],
        })
    }

    fn inverse(mut self) -> Self {
        std::mem::swap(&mut self.splits, &mut self.joins);
        if let Some(transfer) = &mut self.transfer {
            transfer.inverse(&mut self.sheet_id);
        } else if let Some(rows) = self.sorted.take() {
            self.sorted = Some(rows.into_iter().map(|(from, to)| (to, from)).collect());
        } else {
            self.insert = !self.insert;
        }
        self
    }

    fn apply_anchor(&self, point: &mut GridRange) -> Result<(), AppError> {
        if let (Some(rows), Some((lo, hi))) = (&self.sorted, self.band) {
            if (lo..=hi).contains(&point.start_column) {
                if let Some(&row) = rows.get(&point.start_row) {
                    point.start_row = row;
                    point.end_row = row;
                }
            }
            return Ok(());
        }
        self.apply(point)
    }

    // Inclusive endpoints must round-trip exactly through undo. Never drop
    // a rule or move a discussion onto the next unrelated cell on deletion.
    fn apply(&self, range: &mut GridRange) -> Result<(), AppError> {
        // A whole-row rule protects *all* columns, including newly inserted
        // ones at A. Likewise an entire column starts at row 1 forever.
        // Sorting still checks whether data crosses the other axis.
        let (first, last, limit) = if self.rows {
            (range.start_row, range.end_row, 1_048_576)
        } else {
            (range.start_column, range.end_column, 16_384)
        };
        if self.sorted.is_none() && first == 0 && last == limit - 1 {
            return Ok(());
        }
        if let Some((lo, hi)) = self.band {
            let (start, end, last) = if self.rows {
                (range.start_column, range.end_column, range.end_row)
            } else {
                (range.start_row, range.end_row, range.end_column)
            };
            if end < lo || start > hi || last < self.at {
                return Ok(());
            }
            if let Some(rows) = &self.sorted {
                // Every permutation is bijective. If no protected row leaves
                // the rectangle, no unprotected row can enter it either.
                let protected = range.start_row..=range.end_row;
                if rows
                    .range(protected.clone())
                    .any(|(_, to)| !protected.contains(to))
                {
                    return Err(AppError::BadRequest(
                        "排序会使数据跨越保护区域边界，请调整排序范围".into(),
                    ));
                }
                return Ok(());
            }
            if start < lo || end > hi {
                return Err(AppError::BadRequest(
                    "局部移动会拆分保护区域，请扩大选区".into(),
                ));
            }
        }
        let (first, last) = if self.rows {
            (&mut range.start_row, &mut range.end_row)
        } else {
            (&mut range.start_column, &mut range.end_column)
        };
        for address in [&mut *first, &mut *last] {
            if *address < self.at {
                continue;
            }
            if self.insert {
                *address = address
                    .checked_add(self.count)
                    .ok_or_else(|| AppError::BadRequest("保护区域或批注超出工作表范围".into()))?;
            } else if *address - self.at < self.count {
                return Err(AppError::BadRequest(
                    "此操作会删除保护区域边界或批注所在单元格，请先调整范围或保留该行列".into(),
                ));
            } else {
                *address -= self.count;
            }
        }
        // Avoid silently converting a bounded range into an entire axis:
        // its inverse would then lose the original boundary on undo.
        if *last >= limit || (*first == 0 && *last == limit - 1) {
            return Err(AppError::BadRequest(
                "移动后保护范围超出边界或变为整行整列，请先调整保护范围".into(),
            ));
        }
        Ok(())
    }
}

pub(crate) struct CoordinatePlan {
    edits: String,
    protection: Option<(i64, String, Option<String>)>,
    anchors: Vec<(String, String, String)>,
}

pub(crate) struct CoordinateEdits(Vec<Edit>);

impl CoordinateEdits {
    pub(crate) async fn resolve(
        mut self,
        state: &AppState,
        id: &str,
        sorts: Vec<RowPermutation>,
    ) -> Result<Option<CoordinatePlan>, AppError> {
        let mismatch = || AppError::Internal("排序结果与命令数量不一致".into());
        let mut sorts = sorts.into_iter();
        for edit in &mut self.0 {
            if edit.sorted.is_some() {
                edit.sorted = Some(sorts.next().ok_or_else(mismatch)?);
            }
        }
        if sorts.next().is_some() {
            return Err(mismatch());
        }
        CoordinatePlan::prepare(state, id, self.0).await
    }
}

impl CoordinatePlan {
    // Translate saved predicates lazily using the same edits as protection/undo.
    // A view is never allowed to veto another user's structural edit.
    pub(crate) fn map_filters<'a>(
        sheet: &str,
        changes: Vec<(i64, String)>,
        views: impl Iterator<
            Item = (
                i64,
                &'a mut Option<crate::spreadsheet_filter_views::PersonalSpec>,
            ),
        >,
    ) -> Result<(), AppError> {
        let mut history = Vec::new();
        for (version, raw) in changes {
            let edits: Vec<Edit> = serde_json::from_str(&raw)
                .map_err(|_| AppError::Internal("行列变更记录无效".into()))?;
            for mut edit in edits {
                if edit.sheet_id == sheet && edit.sorted.is_none() && edit.transfer.is_none() {
                    // Filter geometry is independent of the current protection rules.
                    edit.splits.clear();
                    edit.joins.clear();
                    history.push((version, edit));
                }
            }
        }
        for (start, view) in views {
            let mut path: Vec<&Edit> = vec![];
            for (version, edit) in &history {
                if *version <= start {
                    continue;
                }
                if path
                    .last()
                    .is_some_and(|last| **last == edit.clone().inverse())
                {
                    path.pop();
                } else {
                    path.push(edit);
                }
            }
            for edit in path {
                let Some(spec) = view else { break };
                let header = spec.range.start_row;
                if edit.apply(&mut spec.range).is_err()
                    || (!edit.rows
                        && spec
                            .columns
                            .iter_mut()
                            .map(|c| &mut c.column)
                            .chain(spec.sort.iter_mut().flat_map(|sort| sort.columns_mut()))
                            .any(|column| {
                                let mut anchor = point(header, *column);
                                if edit.apply(&mut anchor).is_err() {
                                    return true;
                                }
                                *column = anchor.start_column;
                                false
                            }))
                {
                    *view = None;
                    break;
                }
            }
        }
        Ok(())
    }

    pub(crate) async fn commands(
        state: &AppState,
        user: &crate::auth::CurrentUser,
        transaction: &oo_protocol::ArtifactCommandEnvelope,
        commands: &[SpreadsheetCommand],
        model: &oo_schema::SpreadsheetModel,
    ) -> Result<CoordinateEdits, AppError> {
        if let Some(edits) = cut::correlation(state, user, transaction, commands, model).await? {
            return Ok(edits);
        }
        Ok(CoordinateEdits(
            commands.iter().filter_map(Edit::command).collect(),
        ))
    }

    // For undo/redo select just the original commit. For a version restore
    // compose all transitions from that revision to the head, in reverse.
    pub(crate) async fn history(
        state: &AppState,
        id: &str,
        after: i64,
        through: i64,
        reverse: bool,
    ) -> Result<Option<Self>, AppError> {
        // Pre-journal structural operations have no reliable inverse. Never
        // guess addresses from cell values (duplicates and empty rows exist).
        // A missing entry for an undo/restore must remain unknown on replay.
        let unknown: bool = sqlx::query_scalar(
            r#"SELECT EXISTS(
                SELECT 1 FROM artifact_transactions t
                WHERE t.artifact_id=? AND t.version>? AND t.version<=?
                AND NOT EXISTS (SELECT 1 FROM spreadsheet_axis_changes c
                    WHERE c.artifact_id=t.artifact_id AND c.version=t.version)
                AND (t.origin='import' OR (t.structure_changed=1 AND (
                    t.origin IN ('undo','redo') OR EXISTS (
                        SELECT 1 FROM json_each(t.commands_json) cmd
                        WHERE json_extract(cmd.value,'$.typeId') IN (
                          'spreadsheet.insertRows','spreadsheet.deleteRows','spreadsheet.insertColumns',
                          'spreadsheet.deleteColumns','spreadsheet.shiftCells','spreadsheet.sortRange'
                        )
                    )
                )))
            )"#,
        ).bind(id).bind(after).bind(through).fetch_one(&state.pool).await?;
        if unknown {
            let has_threads: bool = sqlx::query_scalar(
                "SELECT EXISTS(SELECT 1 FROM artifact_review_threads WHERE artifact_id=?)",
            )
            .bind(id)
            .fetch_one(&state.pool)
            .await?;
            if has_threads
                || read(state, id)
                    .await?
                    .rules
                    .iter()
                    .any(|rule| rule.range.is_some())
            {
                return Err(AppError::BadRequest(
                    "旧版本缺少坐标记录，无法安全恢复保护区域或批注。请另存历史副本。".into(),
                ));
            }
            return Ok(None);
        }
        let rows:Vec<String> = sqlx::query_scalar("SELECT edits_json FROM spreadsheet_axis_changes WHERE artifact_id=? AND version>? AND version<=? ORDER BY version")
            .bind(id).bind(after).bind(through).fetch_all(&state.pool).await?;
        let mut path: Vec<Edit> = Vec::new();
        for raw in rows {
            let edits: Vec<Edit> = serde_json::from_str(&raw)
                .map_err(|_| AppError::Internal("行列变更记录无效".into()))?;
            for edit in edits {
                if path
                    .last()
                    .is_some_and(|last| last == &edit.clone().inverse())
                {
                    path.pop();
                } else {
                    path.push(edit);
                }
            }
        }
        if reverse {
            path = path.into_iter().rev().map(Edit::inverse).collect();
        }
        // An explicit identity distinguishes a known empty transform from
        // old history for which no geometry was ever recorded.
        if path.is_empty() {
            return Ok(Some(Self {
                edits: "[]".into(),
                protection: None,
                anchors: vec![],
            }));
        }
        Self::prepare(state, id, path).await
    }

    async fn prepare(
        state: &AppState,
        id: &str,
        mut edits: Vec<Edit>,
    ) -> Result<Option<Self>, AppError> {
        if edits.is_empty() {
            return Ok(None);
        }
        let mut policy = read(state, id).await?;
        let mut privacy_moved = false;
        if policy.has_private() {
            let collection = crate::collection::result_sheet(state, id).await?;
            for edit in &edits {
                if collection.as_ref() == Some(&edit.sheet_id) {
                    return Err(AppError::BadRequest(
                        "收集结果工作表的行列由收集表管理".into(),
                    ));
                }
                if edit.band.is_some() || edit.transfer.is_some() {
                    return Err(AppError::BadRequest(
                        "隐私填写期间仅支持整行或整列调整".into(),
                    ));
                }
                privacy_moved |= policy.rebase_private_axis(
                    &edit.sheet_id,
                    edit.rows,
                    edit.insert,
                    edit.at,
                    edit.count,
                )?;
            }
        }
        let mut changed = false;
        for edit in &mut edits {
            changed |= edit.apply_rules(&mut policy.rules)?;
        }
        let encode_error = |e: serde_json::Error| AppError::Internal(e.to_string());
        let protection = if changed || privacy_moved {
            Some((
                policy.version,
                serde_json::to_string(&policy.rules).map_err(encode_error)?,
                privacy_moved
                    .then(|| super::privacy::encode(&policy.private_columns))
                    .transpose()?,
            ))
        } else {
            None
        };
        let rows: Vec<(String, String)> = sqlx::query_as(
            "SELECT thread_id,anchor_json FROM artifact_review_threads WHERE artifact_id=?",
        )
        .bind(id)
        .fetch_all(&state.pool)
        .await?;
        let mut anchors = Vec::new();
        for (thread, raw) in rows {
            let mut cell: SpreadsheetReviewAnchor =
                serde_json::from_str(&raw).map_err(encode_error)?;
            let mut range = point(cell.row, cell.column);
            let original_sheet = cell.sheet_id.clone();
            for edit in &edits {
                if edit.sheet_id != cell.sheet_id {
                    continue;
                }
                if let Some(transfer) = &edit.transfer {
                    transfer.relocate(&thread, &mut cell.sheet_id, &mut range)?;
                } else {
                    edit.apply_anchor(&mut range)?;
                }
            }
            if range.start_row >= 1_048_576 || range.start_column >= 16_384 {
                return Err(AppError::BadRequest("批注超出工作表范围".into()));
            }
            if original_sheet != cell.sheet_id
                || (cell.row, cell.column) != (range.start_row, range.start_column)
            {
                cell.row = range.start_row;
                cell.column = range.start_column;
                anchors.push((
                    thread,
                    raw,
                    serde_json::to_string(&cell).map_err(encode_error)?,
                ));
            }
        }
        Ok(Some(Self {
            edits: serde_json::to_string(&edits).map_err(encode_error)?,
            protection,
            anchors,
        }))
    }

    pub(crate) async fn commit(
        self,
        tx: &mut Transaction<'_, Sqlite>,
        id: &str,
        version: i64,
    ) -> Result<bool, sqlx::Error> {
        if let Some((expected, rules, privacy)) = self.protection {
            let result=sqlx::query("UPDATE spreadsheet_protections SET version=version+1,rules_json=?,privacy_json=COALESCE(?,privacy_json) WHERE artifact_id=? AND version=?")
                .bind(rules).bind(privacy).bind(id).bind(expected).execute(&mut **tx).await?;
            if result.rows_affected() != 1 {
                return Ok(false);
            }
        }
        for (thread, before, after) in self.anchors {
            let result=sqlx::query("UPDATE artifact_review_threads SET anchor_json=? WHERE artifact_id=? AND thread_id=? AND anchor_json=?")
                .bind(after).bind(id).bind(thread).bind(before).execute(&mut **tx).await?;
            if result.rows_affected() != 1 {
                return Ok(false);
            }
        }
        sqlx::query(
            "INSERT INTO spreadsheet_axis_changes(artifact_id,version,edits_json) VALUES(?,?,?)",
        )
        .bind(id)
        .bind(version)
        .bind(self.edits)
        .execute(&mut **tx)
        .await?;
        Ok(true)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn allowed_moves_always_restore_both_inclusive_endpoints() {
        for rows in [true, false] {
            for insert in [true, false] {
                for at in 0..9 {
                    for count in 1..5 {
                        let edit = Edit {
                            sheet_id: "s".into(),
                            rows,
                            insert,
                            at,
                            count,
                            band: None,
                            sorted: None,
                            transfer: None,
                            splits: vec![],
                            joins: vec![],
                        };
                        for first in 0..8 {
                            for last in first..8 {
                                let original = GridRange {
                                    start_row: first,
                                    end_row: last,
                                    start_column: first,
                                    end_column: last,
                                };
                                let mut shifted = original;
                                let cut = at..at + count;
                                if !insert && (cut.contains(&first) || cut.contains(&last)) {
                                    assert!(edit.apply(&mut shifted).is_err());
                                    continue;
                                }
                                edit.apply(&mut shifted).unwrap();
                                edit.clone().inverse().apply(&mut shifted).unwrap();
                                assert_eq!(shifted, original);
                            }
                        }
                    }
                }
            }
        }
    }
}
