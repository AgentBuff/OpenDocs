//! Writer identities live only in SQLite. Readers learn occupied coordinates,
//! never the principal behind another person's entry.
use super::*;
use oo_schema::CellModel;
use oo_spreadsheet::SpreadsheetMutation;
use std::collections::BTreeSet;

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct PrivateColumn {
    sheet_id: String,
    column: u32,
    writers: BTreeMap<u32, String>,
    #[serde(skip)]
    hidden: BTreeSet<u32>,
}

pub(super) fn public_columns<S: serde::Serializer>(
    cols: &[PrivateColumn],
    serializer: S,
) -> Result<S::Ok, S::Error> {
    #[derive(Serialize)]
    #[serde(rename_all = "camelCase")]
    struct Visible<'a> {
        sheet_id: &'a str,
        column: u32,
        hidden_rows: &'a BTreeSet<u32>,
    }
    serializer.collect_seq(cols.iter().map(|c| Visible {
        sheet_id: &c.sheet_id,
        column: c.column,
        hidden_rows: &c.hidden,
    }))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Toggle {
    expected_version: i64,
    expected_revision: u64,
    sheet_id: String,
    column: u32,
    enabled: bool,
}

fn occupied(c: &CellModel) -> bool {
    c.value.is_some() || c.formula.is_some() || !c.attrs.is_empty()
}

fn encode(cols: &[PrivateColumn]) -> Result<String, AppError> {
    serde_json::to_string(cols).map_err(|_| AppError::Internal("隐私填写配置无效".into()))
}

pub async fn toggle(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(input): Json<Toggle>,
) -> Result<Json<Policy>, AppError> {
    let _guard = state.write_lock.lock().await;
    authorize(&state, &user, &id, Role::Owner).await?;
    let (_, snapshot) = load_artifact(&state, &user, &id).await?;
    let ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
        return Err(AppError::BadRequest("仅表格支持隐私填写".into()));
    };
    let mut policy = read(&state, &id).await?;
    if input.expected_revision != snapshot.revision || input.expected_version != policy.version {
        return Err(AppError::VersionConflict);
    }
    let sheet = model
        .sheets
        .iter()
        .find(|s| s.id == input.sheet_id && input.column < 16384)
        .ok_or_else(|| AppError::BadRequest("工作表或列号无效".into()))?;
    if input.enabled && crate::collection::managed(&state, &id, &sheet.id).await? {
        return Err(AppError::BadRequest(
            "收集结果表不支持单独设置隐私列".into(),
        ));
    }
    let cols = &mut policy.private_columns;
    let index = cols
        .iter()
        .position(|c| c.sheet_id == sheet.id && c.column == input.column);
    match (index, input.enabled) {
        (Some(i), false) => {
            cols.remove(i);
        }
        (None, true) => {
            let column = input.column;
            if cols.len() >= 256 {
                return Err(AppError::BadRequest(
                    "每个工作簿最多设置 256 列隐私填写".into(),
                ));
            }
            if sheet
                .metadata
                .merged_ranges
                .iter()
                .any(|r| (r.start_column..=r.end_column).contains(&column))
                || sheet
                    .metadata
                    .pivots
                    .iter()
                    .any(|p| (p.output.start_column..=p.output.end_column).contains(&column))
                || sheet
                    .cells
                    .iter()
                    .any(|c| c.column == column && c.formula.is_some())
            {
                return Err(AppError::BadRequest(
                    "请先移除本列的合并单元格、公式或透视表结果".into(),
                ));
            }
            let writers = sheet
                .cells
                .iter()
                .filter(|c| c.column == column && occupied(c))
                .map(|c| (c.row, user.id.clone()))
                .collect();
            cols.push(PrivateColumn {
                sheet_id: sheet.id.clone(),
                column,
                writers,
                hidden: BTreeSet::new(),
            });
        }
        _ => return Ok(Json(policy)),
    }
    let result = sqlx::query(
        "INSERT INTO spreadsheet_protections(artifact_id,version,rules_json,privacy_json)
        VALUES (?,1,'[]',?) ON CONFLICT(artifact_id) DO UPDATE SET version=version+1,privacy_json=excluded.privacy_json WHERE version=?",
    )
    .bind(&id)
    .bind(encode(cols)?)
    .bind(policy.version)
    .execute(&state.pool)
    .await?;
    if result.rows_affected() != 1 {
        return Err(AppError::VersionConflict);
    }
    policy.version += 1;
    Ok(Json(policy))
}

pub(crate) struct WriterUpdate {
    pub version: i64,
    pub json: String,
}

impl Policy {
    pub(crate) fn has_private(&self) -> bool {
        !self.private_columns.is_empty()
    }
    pub(super) fn resolve_privacy(&mut self, user: &str) {
        self.restricted = self.has_private();
        for col in &mut self.private_columns {
            col.hidden = col
                .writers
                .iter()
                .filter_map(|(&r, writer)| (writer != user).then_some(r))
                .collect();
        }
    }
    pub(crate) fn private_range(&self, sheet: &str, r: GridRange) -> bool {
        self.private_columns
            .iter()
            .any(|c| c.sheet_id == sheet && (r.start_column..=r.end_column).contains(&c.column))
    }
    // An occupied cell without an attribution must never become public.
    pub(super) fn attributed(&self, sheet: &str, cell: &CellModel) -> bool {
        !self.restricted
            || !occupied(cell)
            || self
                .private_columns
                .iter()
                .filter(|col| col.sheet_id == sheet && col.column == cell.column)
                .all(|col| col.writers.contains_key(&cell.row))
    }
    pub(super) fn privacy_allows(&self, sheet: &str, r: Option<GridRange>) -> bool {
        !self.restricted
            || !self.private_columns.iter().any(|c| {
                c.sheet_id == sheet
                    && r.is_none_or(|r| {
                        (r.start_column..=r.end_column).contains(&c.column)
                            && (r.start_row > r.end_row
                                || c.hidden.range(r.start_row..=r.end_row).next().is_some())
                    })
            })
    }

    // Coordinates must stay stable, including for the owner. A calculated or
    // copied result must never silently become another contributor's literal.
    pub(super) fn check_private(&self, cmd: &SpreadsheetCommand) -> Result<(), AppError> {
        use SpreadsheetCommand::*;
        let safe = match cmd {
            SetCell {
                sheet_id,
                row,
                column,
                formula,
                ..
            } => formula.is_none() || !self.private_range(sheet_id, point(*row, *column)),
            PasteRange {
                sheet_id,
                start_column,
                column_count,
                cells,
                ..
            } => {
                !self.private_columns.iter().any(|c| {
                    &c.sheet_id == sheet_id
                        && c.column >= *start_column
                        && c.column - *start_column < *column_count
                }) || cells.iter().all(|c| c.formula.is_none())
            }
            SetCellLink {
                sheet_id,
                row,
                column,
                ..
            }
            | SetCellInternalLink {
                sheet_id,
                row,
                column,
                ..
            } => !self.private_range(sheet_id, point(*row, *column)),
            MergeCells { sheet_id, range }
            | ReplaceRange {
                sheet_id, range, ..
            } => !self.private_range(sheet_id, *range),
            FillRange {
                source_sheet_id,
                source_range,
                destination_sheet_id,
                destination_range,
                ..
            } => {
                !self.private_range(source_sheet_id, *source_range)
                    && !self.private_range(destination_sheet_id, *destination_range)
            }
            SortRange { .. } => false,
            _ => true,
        };
        if safe {
            Ok(())
        } else {
            Err(AppError::BadRequest(
                "隐私填写期间不能移动行、复制隐私列或在该列使用公式、链接、合并和替换".into(),
            ))
        }
    }

    pub(crate) fn writer_update(
        &mut self,
        mutations: &[SpreadsheetMutation],
        user: &str,
    ) -> Result<Option<WriterUpdate>, AppError> {
        if !self.has_private() {
            return Ok(None);
        }
        let mut changed = false;
        for m in mutations {
            let (sheet, range, before, after) = match m {
                SpreadsheetMutation::CellChanged {
                    address,
                    before,
                    after,
                } => (
                    &address.sheet_id,
                    point(address.row, address.column),
                    before.as_slice(),
                    after.as_slice(),
                ),
                SpreadsheetMutation::RangeChanged {
                    sheet_id,
                    range,
                    before,
                    after,
                } => (sheet_id, *range, before.as_slice(), after.as_slice()),
                _ => continue,
            };
            if !self.private_range(sheet, range) {
                continue;
            }
            let prior: BTreeMap<_, _> = before.iter().map(|c| ((c.column, c.row), c)).collect();
            let next: BTreeMap<_, _> = after.iter().map(|c| ((c.column, c.row), c)).collect();
            for col in self.private_columns.iter_mut().filter(|c| {
                &c.sheet_id == sheet && (range.start_column..=range.end_column).contains(&c.column)
            }) {
                let rows: BTreeSet<_> = before
                    .iter()
                    .chain(after)
                    .filter(|c| c.column == col.column)
                    .map(|c| c.row)
                    .collect();
                for row in rows {
                    let key = (col.column, row);
                    let old = prior.get(&key).copied().filter(|c| occupied(c));
                    let new = next.get(&key).copied().filter(|c| occupied(c));
                    if old.map(|c| (&c.value, &c.attrs)) == new.map(|c| (&c.value, &c.attrs)) {
                        continue;
                    }
                    if col.hidden.contains(&row) || new.is_some_and(|c| c.formula.is_some()) {
                        return Err(AppError::Forbidden);
                    }
                    if new.is_some() {
                        col.writers.insert(row, user.to_owned());
                    } else {
                        col.writers.remove(&row);
                    }
                    changed = true;
                }
            }
        }
        if changed {
            Ok(Some(WriterUpdate {
                version: self.version,
                json: encode(&self.private_columns)?,
            }))
        } else {
            Ok(None)
        }
    }
}
