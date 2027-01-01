//! Writer identities live only in SQLite. Readers learn occupied coordinates,
//! never the principal behind another person's entry.
use super::*;
mod inputs;
use inputs::InputPolicy;
mod masks;
pub use masks::preview;
use masks::MaskRule;
use oo_schema::CellModel;
use oo_spreadsheet::SpreadsheetMutation;
use std::collections::BTreeSet;

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ColumnMove {
    at: u32,
    count: u32,
    insert: bool,
}

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct PrivateColumn {
    sheet_id: String,
    column: u32,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    whole_row: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    public_header: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    assigned_only: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    axis_revision: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    column_moves: Option<Vec<ColumnMove>>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    mask_rules: Vec<MaskRule>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    input_policy: Option<InputPolicy>,
    writers: BTreeMap<u32, String>,
    #[serde(skip)]
    assigned_rows: Option<BTreeSet<u32>>,
    #[serde(skip)]
    show_roster: bool,
    #[serde(skip)]
    hidden: BTreeSet<u32>,
}

impl PrivateColumn {
    fn blocks(&self, first: u32, last: u32) -> bool {
        if first > last {
            return true;
        }
        if let Some(allowed) = &self.assigned_rows {
            // Only count the caller's grants, never enumerate the complement.
            let visible = allowed.range(first..=last).count() + usize::from(self.header(first));
            return visible as u64 != u64::from(last - first) + 1;
        }
        self.hidden.range(first..=last).next().is_some()
    }
    fn covers(&self, start: u32, end: u32) -> bool {
        self.whole_row || (start..=end).contains(&self.column)
    }
    fn header(&self, row: u32) -> bool {
        self.public_header && row == 0
    }
}

// Form answers are committed by the collection service, not a grid editor.
// Use its authenticated receipts for both earlier answers and new submissions.
pub(super) async fn resolve_receipts(
    state: &AppState,
    id: &str,
    cols: &mut [PrivateColumn],
) -> Result<(), AppError> {
    if !cols.iter().any(|c| c.whole_row) {
        return Ok(());
    }
    let rows: Vec<(String, u32, String)> = sqlx::query_as(
        "SELECT c.sheet_id, r.row_no, r.user_id FROM spreadsheet_collections c JOIN collection_receipts r ON r.form_id=c.id WHERE c.artifact_id=?"
    ).bind(id).fetch_all(&state.pool).await?;
    for (sheet, row, user) in rows {
        if let Some(col) = cols
            .iter_mut()
            .find(|c| c.whole_row && !c.assigned_only && c.sheet_id == sheet)
        {
            col.writers.insert(row, user);
        }
    }
    Ok(())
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
        #[serde(skip_serializing_if = "std::ops::Not::not")]
        whole_row: bool,
        #[serde(skip_serializing_if = "std::ops::Not::not")]
        public_header: bool,
        #[serde(skip_serializing_if = "Option::is_none")]
        axis_revision: Option<i64>,
        #[serde(skip_serializing_if = "Option::is_none")]
        column_moves: Option<&'a [ColumnMove]>,
        #[serde(skip_serializing_if = "<[MaskRule]>::is_empty")]
        mask_rules: &'a [MaskRule],
        #[serde(skip_serializing_if = "Option::is_none")]
        input_policy: Option<&'a InputPolicy>,
        hidden_rows: &'a BTreeSet<u32>,
        #[serde(skip_serializing_if = "Option::is_none")]
        assigned_rows: Option<&'a BTreeSet<u32>>,
        #[serde(skip_serializing_if = "Option::is_none")]
        assignments: Option<Vec<Assignment>>,
    }
    serializer.collect_seq(cols.iter().map(|c| Visible {
        sheet_id: &c.sheet_id,
        column: c.column,
        whole_row: c.whole_row,
        public_header: c.public_header,
        axis_revision: c.axis_revision,
        column_moves: c.column_moves.as_deref().filter(|_| {
            c.assigned_rows
                .as_ref()
                .is_some_and(|rows| !rows.is_empty())
        }),
        mask_rules: &c.mask_rules,
        input_policy: c.input_policy.as_ref(),
        hidden_rows: &c.hidden,
        assigned_rows: c.assigned_rows.as_ref(),
        assignments: (c.show_roster && c.assigned_only).then(|| {
            c.writers
                .iter()
                .map(|(&row, user_id)| Assignment {
                    row,
                    user_id: user_id.clone(),
                })
                .collect()
        }),
    }))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Toggle {
    input_policy: Option<InputPolicy>,
    mask_rules: Option<Vec<MaskRule>>,
    assignments: Option<Vec<Assignment>>,
    expected_version: i64,
    expected_revision: u64,
    sheet_id: String,
    column: u32,
    enabled: bool,
    #[serde(default)]
    whole_row: bool,
    #[serde(default)]
    public_header: bool,
}

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Assignment {
    row: u32,
    user_id: String,
}

async fn roster(
    state: &AppState,
    id: &str,
    sheet: &oo_schema::SheetModel,
    public_header: bool,
    entries: Vec<Assignment>,
) -> Result<BTreeMap<u32, String>, AppError> {
    let editors: BTreeSet<String> = db::list_collaborators(&state.pool, id)
        .await?
        .into_iter()
        .filter(|person| person.role == "editor")
        .map(|person| person.user_id)
        .collect();
    let rows = sheet
        .cells
        .iter()
        .map(|cell| cell.row.saturating_add(1))
        .max()
        .unwrap_or(0)
        .max(sheet.metadata.row_count.unwrap_or(0))
        .clamp(1000, 1_048_576);
    let mut writers = BTreeMap::new();
    for Assignment { row, user_id } in entries {
        if row >= rows
            || (public_header && row == 0)
            || !editors.contains(&user_id)
            || writers.insert(row, user_id).is_some()
        {
            return Err(AppError::BadRequest(
                "请检查分配行号、公开表头及编辑者账号，每行仅可分配一次".into(),
            ));
        }
    }
    Ok(writers)
}

fn row_formula_error() -> AppError {
    AppError::BadRequest("整行隐私中的公式只支持本工作表同一行的可见单元格，不能引用自身、其他行、其他工作表或文件。请检查引用和函数。".into())
}

fn occupied(c: &CellModel) -> bool {
    c.value.is_some() || c.formula.is_some() || !c.attrs.is_empty()
}

pub(super) fn encode(cols: &[PrivateColumn]) -> Result<String, AppError> {
    serde_json::to_string(cols).map_err(|_| AppError::Internal("隐私填写配置无效".into()))
}

pub async fn toggle(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(input): Json<Toggle>,
) -> Result<Json<Policy>, AppError> {
    let _guard = state.write_lock.lock().await?;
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
    policy.collection_sheet_id = crate::collection::result_sheet(&state, &id).await?;
    let managed = policy.collection_sheet_id.as_deref() == Some(sheet.id.as_str());
    if input.enabled && managed && !input.whole_row {
        return Err(AppError::BadRequest(
            "收集结果表不支持单独设置隐私列".into(),
        ));
    }
    if input.input_policy.as_ref().is_some_and(|p| {
        !input.enabled || !input.whole_row || managed || input.mask_rules.is_some() || !p.valid()
    }) {
        return Err(AppError::BadRequest(
            "请单独设置普通工作表整行隐私的可填写列，列号应有效、升序且不重复".into(),
        ));
    }
    let assignments = match input.assignments {
        Some(entries) if input.enabled && input.whole_row && !managed => {
            Some(roster(&state, &id, sheet, input.public_header, entries).await?)
        }
        Some(_) => {
            return Err(AppError::BadRequest(
                "仅普通工作表的整行隐私可按名单分配".into(),
            ))
        }
        None => None,
    };
    policy.expose_rosters();
    let cols = &mut policy.private_columns;
    if input.enabled
        && cols
            .iter()
            .any(|c| c.sheet_id == sheet.id && c.whole_row != input.whole_row)
    {
        return Err(AppError::BadRequest(
            "整行隐私与单列隐私不能同时开启，请先确认现有设置".into(),
        ));
    }
    let index = cols.iter().position(|c| {
        c.sheet_id == sheet.id
            && c.whole_row == input.whole_row
            && (c.whole_row || c.column == input.column)
    });
    // A separate edit on an existing policy. Stale clients changing assignments
    // must neither opt in to disclosure nor discard an existing mask rule.
    match (index, input.enabled) {
        (Some(i), true) if input.input_policy.is_some() => {
            if assignments.is_some() || cols[i].public_header != input.public_header {
                return Err(AppError::BadRequest(
                    "调整填写范围时不能同时变更名单或公开表头".into(),
                ));
            }
            cols[i].input_policy = input.input_policy.filter(InputPolicy::restricted);
        }
        (Some(i), true) if input.mask_rules.is_some() && assignments.is_none() => {
            let rules = input.mask_rules.unwrap();
            if managed
                && rules.iter().any(|rule| {
                    rule.column < 2
                        || !sheet
                            .cells
                            .iter()
                            .any(|cell| cell.row == 0 && cell.column == rule.column)
                })
            {
                return Err(AppError::BadRequest(
                    "收集结果表只能为已有问题列设置脱敏显示".into(),
                ));
            }
            cols[i].set_masks(rules)?;
        }
        _ if input.mask_rules.is_some() => {
            return Err(AppError::BadRequest(
                "请先开启隐私填写，再单独设置脱敏显示".into(),
            ));
        }
        (Some(i), false) => {
            cols.remove(i);
        }
        (Some(i), true) if assignments.is_some() => {
            if !cols[i].assigned_only || cols[i].public_header != input.public_header {
                return Err(AppError::BadRequest(
                    "不能在更新名单时更改保护模式或公开表头".into(),
                ));
            }
            cols[i].writers = assignments.unwrap();
        }
        (None, true) => {
            let column = if input.whole_row { 0 } else { input.column };
            let public_header = input.whole_row && (managed || input.public_header);
            if input.whole_row && sheet.metadata.smart_table.is_some() {
                return Err(AppError::BadRequest(
                    "请在普通工作表或收集结果表开启整行隐私".into(),
                ));
            }
            if cols.len() >= 256 {
                return Err(AppError::BadRequest(
                    "每个工作簿最多设置 256 列隐私填写".into(),
                ));
            }
            if sheet
                .metadata
                .merged_ranges
                .iter()
                .any(|r| input.whole_row || (r.start_column..=r.end_column).contains(&column))
                || sheet.metadata.pivots.iter().any(|p| {
                    input.whole_row
                        || (p.output.start_column..=p.output.end_column).contains(&column)
                })
            {
                return Err(AppError::BadRequest(
                    "请先移除隐私范围内的合并单元格或透视表结果".into(),
                ));
            }
            for cell in &sheet.cells {
                let Some(formula) = cell.formula.as_deref() else {
                    continue;
                };
                if input.whole_row {
                    if !oo_spreadsheet::private_row_formula(cell.row, cell.column, formula, |_| {
                        true
                    }) {
                        return Err(row_formula_error());
                    }
                } else if cell.column == column {
                    return Err(AppError::BadRequest("请先移除隐私列中的公式".into()));
                }
            }
            let assigned_only = assignments.is_some();
            let writers = assignments.unwrap_or_else(|| {
                sheet
                    .cells
                    .iter()
                    .filter(|c| {
                        (input.whole_row || c.column == column)
                            && !(public_header && c.row == 0)
                            && occupied(c)
                    })
                    .map(|c| (c.row, user.id.clone()))
                    .collect()
            });
            cols.push(PrivateColumn {
                sheet_id: sheet.id.clone(),
                column,
                whole_row: input.whole_row,
                public_header,
                assigned_only,
                mask_rules: Vec::new(),
                input_policy: input.input_policy.filter(InputPolicy::restricted),
                axis_revision: None,
                column_moves: None,
                assigned_rows: None,
                show_roster: true,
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
    // Split only at private columns and assigned/occupied rows, never at
    // every coordinate of a whole-sheet validation range.
    pub(super) fn split_private_inputs(
        &self,
        sheet: &str,
        r: GridRange,
        out: &mut Vec<GridRange>,
        limit: usize,
    ) {
        if r.start_row > r.end_row || r.start_column > r.end_column {
            return;
        }
        let mut cols: Vec<_> = self
            .private_columns
            .iter()
            .filter(|c| c.sheet_id == sheet && c.covers(r.start_column, r.end_column))
            .collect();
        cols.sort_unstable_by_key(|c| c.column);
        let mut left = r.start_column;
        for c in cols {
            if out.len() >= limit {
                return;
            }
            let mut block = r;
            if !c.whole_row {
                if left < c.column {
                    out.push(GridRange {
                        start_column: left,
                        end_column: c.column - 1,
                        ..r
                    });
                }
                block.start_column = c.column;
                block.end_column = c.column;
                left = c.column.saturating_add(1);
            }
            if c.header(block.start_row) {
                block.start_row += 1;
            }
            if block.start_row <= block.end_row {
                if let Some(assigned) = &c.assigned_rows {
                    let mut rows = assigned
                        .range(block.start_row..=block.end_row)
                        .copied()
                        .peekable();
                    while let Some(start_row) = rows.next() {
                        if out.len() >= limit {
                            return;
                        }
                        let mut end_row = start_row;
                        while let Some(&n) = rows.peek() {
                            if end_row.checked_add(1) != Some(n) {
                                break;
                            }
                            end_row = n;
                            rows.next();
                        }
                        c.append_input(
                            GridRange {
                                start_row,
                                end_row,
                                ..block
                            },
                            out,
                            limit,
                        );
                    }
                } else {
                    for &row in c.hidden.range(block.start_row..=block.end_row) {
                        if out.len() >= limit {
                            return;
                        }
                        if block.start_row < row {
                            c.append_input(
                                GridRange {
                                    end_row: row - 1,
                                    ..block
                                },
                                out,
                                limit,
                            );
                        }
                        block.start_row = row.saturating_add(1);
                    }
                    if block.start_row <= block.end_row {
                        c.append_input(block, out, limit);
                    }
                }
            }
            if c.whole_row {
                return;
            }
        }
        if left <= r.end_column {
            out.push(GridRange {
                start_column: left,
                ..r
            });
        }
    }
    pub(super) fn assigned_extent(&self, sheet: &str) -> Option<u32> {
        self.private_columns
            .iter()
            .find(|c| c.sheet_id == sheet)?
            .assigned_rows
            .as_ref()?
            .last()?
            .checked_add(1)
            .filter(|n| *n > 1000)
    }
    pub(crate) fn has_preview_rules(&self, sheet: &str) -> bool {
        self.private_columns
            .iter()
            .any(|c| c.sheet_id == sheet && !c.mask_rules.is_empty())
    }
    pub(super) fn expose_rosters(&mut self) {
        for col in &mut self.private_columns {
            col.show_roster = true;
        }
    }

    pub(super) fn revoke_assignments(&mut self, member: &str) -> bool {
        let mut changed = false;
        for col in self.private_columns.iter_mut().filter(|c| c.assigned_only) {
            col.writers.retain(|_, writer| {
                changed |= writer == member;
                writer != member
            });
        }
        changed
    }

    pub(super) fn resolve_privacy(&mut self, user: &str, role: Role) {
        self.restricted = self.has_private();
        for col in &mut self.private_columns {
            col.show_roster = false;
            if role != Role::Editor {
                col.mask_rules.clear();
            }
            if col.assigned_only {
                col.assigned_rows = Some(
                    col.writers
                        .iter()
                        .filter_map(|(&r, writer)| {
                            (role == Role::Editor && writer == user).then_some(r)
                        })
                        .collect(),
                );
                continue;
            }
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
            .any(|c| c.sheet_id == sheet && c.covers(r.start_column, r.end_column))
    }
    // An occupied cell without an attribution must never become public.
    pub(super) fn attributed(&self, sheet: &str, cell: &CellModel) -> bool {
        !self.restricted
            || !occupied(cell)
            || self
                .private_columns
                .iter()
                .filter(|col| {
                    col.sheet_id == sheet
                        && col.covers(cell.column, cell.column)
                        && !col.header(cell.row)
                })
                .all(|col| col.writers.contains_key(&cell.row))
    }
    pub(super) fn privacy_allows(&self, sheet: &str, r: Option<GridRange>, write: bool) -> bool {
        !self.restricted
            || !self.private_columns.iter().any(|c| {
                c.sheet_id == sheet
                    && r.is_none_or(|r| {
                        c.covers(r.start_column, r.end_column)
                            && ((write
                                && (c.header(r.start_row)
                                    || c.input_policy
                                        .as_ref()
                                        .is_some_and(|p| !p.allows(r.start_column, r.end_column))))
                                || c.blocks(r.start_row, r.end_row))
                    })
            })
    }

    // Called only on the complete, unresolved policy under the write lock.
    // Rebase empty assignments too. Cleared first-writer rows retain ownership.
    pub(super) fn rebase_private_axis(
        &mut self,
        sheet: &str,
        rows: bool,
        insert: bool,
        at: u32,
        count: u32,
    ) -> Result<bool, AppError> {
        let move_index = |index: u32, limit: u32| -> Result<u32, AppError> {
            if index < at {
                return Ok(index);
            }
            if insert {
                return index
                    .checked_add(count)
                    .filter(|&n| n < limit)
                    .ok_or_else(|| AppError::BadRequest("移动后的隐私范围超出工作表上限".into()));
            }
            if index - at < count {
                return Err(AppError::BadRequest(
                    "不能删除已分配或已认领的行、隐私列，请先调整隐私设置".into(),
                ));
            }
            Ok(index - count)
        };
        let mut touched = false;
        for col in self
            .private_columns
            .iter_mut()
            .filter(|c| c.sheet_id == sheet)
        {
            if rows {
                if at == 0 && col.public_header {
                    return Err(AppError::BadRequest(
                        "不能移动或删除隐私填写的公开表头，请从第二行开始调整".into(),
                    ));
                }
                col.writers = std::mem::take(&mut col.writers)
                    .into_iter()
                    .map(|(row, owner)| Ok((move_index(row, 1_048_576)?, owner)))
                    .collect::<Result<_, AppError>>()?;
            } else {
                if !col.whole_row {
                    col.column = move_index(col.column, 16_384)?;
                }
                if let Some(inputs) = &mut col.input_policy {
                    inputs.rebase(move_index)?;
                }
                for rule in &mut col.mask_rules {
                    rule.column = move_index(rule.column, 16_384).map_err(|_| {
                        AppError::BadRequest("请先移除该列的脱敏显示规则，再调整列".into())
                    })?;
                }
            }
            // Even when the same user owns adjacent rows, refresh outstanding
            // editors before accepting their old coordinates in the new grid.
            // A member's sorted assignments retain their order. Only column
            // geometry is needed to recover a draft, never another user's rows.
            let next = self.revision + 1;
            if col.assigned_only {
                if col.axis_revision != Some(next) {
                    col.column_moves = Some(Vec::new());
                }
                if !rows {
                    if let Some(moves) = &mut col.column_moves {
                        if moves.len() < 32 {
                            moves.push(ColumnMove { at, count, insert });
                        } else {
                            col.column_moves = None;
                        }
                    }
                }
            }
            col.axis_revision = Some(next);
            touched = true;
        }
        Ok(touched)
    }

    // Copied or calculated results must never become another contributor's literal.
    fn whole_row_private(&self, sheet: &str) -> bool {
        self.private_columns
            .iter()
            .any(|c| c.sheet_id == sheet && c.whole_row)
    }

    fn check_row_formula(
        &self,
        sheet: &str,
        row: u32,
        column: u32,
        formula: &str,
    ) -> Result<(), AppError> {
        if oo_spreadsheet::private_row_formula(row, column, formula, |range| {
            self.can_view_range(sheet, range)
        }) {
            Ok(())
        } else {
            Err(row_formula_error())
        }
    }

    pub(super) fn check_private(&self, cmd: &SpreadsheetCommand) -> Result<(), AppError> {
        use SpreadsheetCommand::*;
        let safe = match cmd {
            SetCell {
                sheet_id,
                row,
                column,
                formula,
                ..
            } => {
                if self.whole_row_private(sheet_id) {
                    if let Some(text) = formula {
                        self.check_row_formula(sheet_id, *row, *column, text)?;
                    }
                    true
                } else {
                    formula.is_none() || !self.private_range(sheet_id, point(*row, *column))
                }
            }
            PasteRange {
                sheet_id,
                start_column,
                column_count,
                cells,
                options,
                ..
            } => {
                // A rectangle may contain private identifiers and public
                // calculations. Apply the same column rule as SetCell to each
                // formula destination. Whole rows check translated cells below.
                let private: BTreeSet<_> = self
                    .private_columns
                    .iter()
                    .filter(|c| &c.sheet_id == sheet_id && !c.whole_row)
                    .map(|c| c.column)
                    .collect();
                // Arithmetic reads existing values and may create a formula
                // even at sparse offsets (for example division by zero).
                let end = start_column.saturating_add(column_count.saturating_sub(1));
                (options.operation.is_none() || private.range(*start_column..=end).next().is_none())
                    && cells.iter().all(|cell| {
                        cell.formula.is_none()
                            || start_column
                                .checked_add(cell.column_offset)
                                .is_some_and(|column| !private.contains(&column))
                    })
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
            if let SpreadsheetMutation::SheetChanged {
                sheet_id,
                before: Some(before),
                after: Some(after),
                ..
            } = m
            {
                if self.whole_row_private(sheet_id) {
                    if before.cells.iter().filter(|c| occupied(c)).count()
                        > after.cells.iter().filter(|c| occupied(c)).count()
                    {
                        return Err(AppError::BadRequest(
                            "删除会移除整行隐私中的数据，请先核对并清空目标内容".into(),
                        ));
                    }
                    // Structural edits rewrite references. Validate the new
                    // addresses before persisting either the sheet or its roster.
                    for cell in &after.cells {
                        if let Some(text) = &cell.formula {
                            self.check_row_formula(sheet_id, cell.row, cell.column, text)?;
                        }
                    }
                }
            }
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
            if self.whole_row_private(sheet) {
                for cell in after {
                    if let Some(text) = &cell.formula {
                        if prior
                            .get(&(cell.column, cell.row))
                            .and_then(|old| old.formula.as_ref())
                            != Some(text)
                        {
                            self.check_row_formula(sheet, cell.row, cell.column, text)?;
                        }
                    }
                }
            }
            let next: BTreeMap<_, _> = after.iter().map(|c| ((c.column, c.row), c)).collect();
            for col in self
                .private_columns
                .iter_mut()
                .filter(|c| &c.sheet_id == sheet && c.covers(range.start_column, range.end_column))
            {
                if col.assigned_only {
                    // Only an owner policy edit can transfer an assigned row.
                    if col.blocks(range.start_row, range.end_row) {
                        return Err(AppError::Forbidden);
                    }
                    continue;
                }
                if col.whole_row {
                    // The first nonblank write claims the entire row, including
                    // future columns. Clearing cells or owner corrections never
                    // silently transfer the other cells to a different writer.
                    for cell in after.iter().filter(|cell| occupied(cell)) {
                        if col.header(cell.row) {
                            continue;
                        }
                        if col.hidden.contains(&cell.row) {
                            return Err(AppError::Forbidden);
                        }
                        if let std::collections::btree_map::Entry::Vacant(slot) =
                            col.writers.entry(cell.row)
                        {
                            slot.insert(user.to_owned());
                            changed = true;
                        }
                    }
                    continue;
                }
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
