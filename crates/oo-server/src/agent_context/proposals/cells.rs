//! A sheet proposal reserves one selection and one transaction, even for sparse edits.
mod formulas;
mod sources;
use super::*;
pub(crate) use sources::prepare_sources;
use std::collections::HashSet;

type Point = (u32, u32);

fn point(address: &str) -> Option<Point> {
    let n = address.bytes().take_while(u8::is_ascii_uppercase).count();
    if !(1..=3).contains(&n) {
        return None;
    }
    let (letters, digits) = address.split_at(n);
    if digits.starts_with('0') || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let col = letters
        .bytes()
        .fold(0_u32, |v, c| v * 26 + u32::from(c - b'A' + 1));
    let row = digits.parse::<u32>().ok()?;
    (col <= 16384 && row <= 1048576).then_some((row - 1, col - 1))
}

#[derive(Clone, Serialize, Deserialize, PartialEq)]
#[serde(untagged, deny_unknown_fields)]
pub(crate) enum CellEdit {
    Literal { cell: String, value: Value },
    Formula { cell: String, formula: String },
}

impl CellEdit {
    fn address(&self) -> &str {
        match self {
            Self::Literal { cell, .. } | Self::Formula { cell, .. } => cell,
        }
    }

    fn target(&self, (r, c): Point, (last_r, last_c): Point) -> Result<Point, AppError> {
        if let Self::Literal { value, .. } = self {
            let valid = match value {
                Value::Number(n) => n
                    .as_f64()
                    .is_some_and(|x| x.abs() <= 9_007_199_254_740_991.),
                Value::Bool(_) => true,
                Value::String(s) => {
                    !s.trim().is_empty() && s.len() <= 4096 && !s.trim_start().starts_with('=')
                }
                _ => false,
            };
            if !valid {
                return Err(AppError::BadRequest(
                    "值仅支持数值、布尔值或非空纯文本，公式需单独指定".into(),
                ));
            }
        }
        point(self.address())
            .filter(|(row, col)| (r..=last_r).contains(row) && (c..=last_c).contains(col))
            .ok_or_else(|| AppError::BadRequest("目标不在原选区内".into()))
    }
}

const MAX_CHANGES: usize = 32;
const MAX_REVIEW_BYTES: usize = 64 * 1024;

#[derive(Clone, Serialize, Deserialize, PartialEq)]
#[serde(untagged, deny_unknown_fields)]
pub(crate) enum Changes {
    Single(CellEdit),
    Batch { cells: Vec<CellEdit> },
}

#[derive(Clone, Serialize, Deserialize)]
pub(super) struct Selection {
    sheet: String,
    first: Point,
    last: Point,
    // A personal filter or a clipped context can omit coordinates within the rectangle.
    presented: Option<HashSet<Point>>,
    sources: Vec<sources::Source>,
}

fn unavailable(m: &oo_schema::SheetMetadata, filtered: &[[u32; 2]], (row, column): Point) -> bool {
    let contains = |r: &oo_schema::GridRange| {
        (r.start_row..=r.end_row).contains(&row)
            && (r.start_column..=r.end_column).contains(&column)
    };
    m.row_layout.iter().any(|r| r.row == row && r.hidden)
        || m.column_layout
            .iter()
            .any(|c| c.column == column && c.hidden)
        || m.row_groups
            .iter()
            .any(|g| g.collapsed && (g.start..=g.end).contains(&row))
        || m.column_groups
            .iter()
            .any(|g| g.collapsed && (g.start..=g.end).contains(&column))
        || filtered
            .iter()
            .any(|[start, end]| (*start..*end).contains(&row))
        || m.merged_ranges.iter().any(contains)
        || m.pivots.iter().any(|p| contains(&p.output))
}

fn filtered_rows(
    model: &oo_schema::SpreadsheetModel,
    sheet: &oo_schema::SheetModel,
) -> Result<Vec<[u32; 2]>, AppError> {
    let m = &sheet.metadata;
    let filtered = if m
        .auto_filter
        .as_ref()
        .is_some_and(|f| !f.columns.is_empty())
    {
        oo_spreadsheet::export::filtered_rows(model)
            .remove(&sheet.id)
            .ok_or_else(|| AppError::BadRequest("无法核对筛选结果，请先清除筛选".into()))?
    } else {
        vec![]
    };
    Ok(filtered)
}

impl Selection {
    pub(super) fn capture(meta: &Map<String, Value>, anchor: &str) -> Option<Self> {
        let (start, end) = anchor.split_once(':').unwrap_or((anchor, anchor));
        let first = point(start)?;
        let last = point(end)?;
        if first.0 > last.0 || first.1 > last.1 {
            return None;
        }
        let presented = if let Some(addresses) = meta.get("reviewCells") {
            let list = addresses.as_array()?;
            if list.is_empty() || list.len() > 16 * 11 {
                return None;
            }
            Some(
                list.iter()
                    .map(|a| point(a.as_str()?))
                    .collect::<Option<HashSet<_>>>()?,
            )
        } else {
            None
        };
        Some(Self {
            sheet: meta.get("sheetId")?.as_str()?.into(),
            first,
            last,
            presented,
            sources: match meta.get("sourceRanges") {
                Some(list) => serde_json::from_value(list.clone()).ok()?,
                None => vec![],
            },
        })
    }

    fn targets<'a>(&self, changes: &'a Changes) -> Result<Vec<(Point, &'a CellEdit)>, AppError> {
        let items = match changes {
            Changes::Single(item) => std::slice::from_ref(item),
            Changes::Batch { cells } if (2..=MAX_CHANGES).contains(&cells.len()) => {
                cells.as_slice()
            }
            _ => {
                return Err(AppError::BadRequest(
                    "批量修改请提交 2 至 32 个单元格".into(),
                ))
            }
        };
        let mut seen = HashSet::new();
        items
            .iter()
            .map(|item| {
                let pos = item.target(self.first, self.last)?;
                if self
                    .presented
                    .as_ref()
                    .is_some_and(|set| !set.contains(&pos))
                {
                    return Err(AppError::BadRequest(
                        "只能修改本次发送给 Studio 的单元格".into(),
                    ));
                }
                if !seen.insert(pos) {
                    return Err(AppError::BadRequest("同一提案中单元格不能重复".into()));
                }
                Ok((pos, item))
            })
            .collect()
    }

    fn prepare(
        &self,
        model: &oo_schema::SpreadsheetModel,
        changes: &Changes,
        policy: &spreadsheet_protection::Policy,
    ) -> Result<(Value, Vec<SpreadsheetCommand>), AppError> {
        let targets = self.targets(changes)?;
        let sheet = model
            .sheets
            .iter()
            .find(|s| s.id == self.sheet && s.metadata.visibility == SheetVisibility::Visible)
            .ok_or(AppError::Forbidden)?;
        let m = &sheet.metadata;
        let filtered = filtered_rows(model, sheet)?;
        let wanted: HashSet<_> = targets.iter().map(|(pos, _)| *pos).collect();
        let old_cells: HashMap<_, _> = sheet
            .cells
            .iter()
            .filter(|c| wanted.contains(&(c.row, c.column)))
            .map(|c| ((c.row, c.column), c))
            .collect();
        let mut diffs = Vec::with_capacity(targets.len());
        let mut commands = Vec::with_capacity(targets.len());
        let mut remaining = MAX_REVIEW_BYTES;
        for ((row, column), edit) in targets {
            if unavailable(m, &filtered, (row, column)) {
                return Err(AppError::BadRequest(
                    "不能修改隐藏、合并或透视表结果单元格".into(),
                ));
            }
            let old = old_cells.get(&(row, column));
            let before = old
                .and_then(|c| {
                    c.formula
                        .clone()
                        .map(Value::String)
                        .or_else(|| c.value.clone())
                })
                .unwrap_or(Value::Null);
            let (after, value, formula) = match edit {
                CellEdit::Literal { value, .. } => (value.clone(), Some(value.clone()), None),
                CellEdit::Formula { formula, .. } => (json!(formula), None, Some(formula.clone())),
            };
            if before == after {
                return Err(AppError::BadRequest("请移除内容没有变化的单元格".into()));
            }
            let diff = json!({"cell": edit.address(), "before": before, "after": after});
            remaining = remaining
                .checked_sub(diff.to_string().len())
                .ok_or_else(|| AppError::BadRequest("修改预览过长，请分批提交".into()))?;
            diffs.push(diff);
            let attrs = old
                .map(|c| {
                    c.attrs
                        .iter()
                        .filter(|(k, _)| {
                            matches!(k.as_str(), "hyperlink" | "internalLink" | "linkTooltip")
                        })
                        .map(|(k, v)| (k.clone(), v.clone()))
                        .collect()
                })
                .unwrap_or_default();
            commands.push(SpreadsheetCommand::SetCell {
                sheet_id: sheet.id.clone(),
                row,
                column,
                value,
                formula,
                attrs,
            });
        }
        // Merged targets are rejected above. Recheck the complete command
        // set before any formula is evaluated, including on confirmation.
        policy.check(&commands)?;
        let mut preview = match changes {
            Changes::Single(_) => diffs.remove(0),
            Changes::Batch { .. } => json!({"cells":diffs}),
        };
        preview["sheetId"] = json!(sheet.id);
        preview["sheetName"] = json!(sheet.name);
        // Literal changes can resize an existing array as well.
        self.attach_results(model, sheet, &filtered, &commands, policy, &mut preview)?;
        if preview.to_string().len() > MAX_REVIEW_BYTES {
            return Err(AppError::BadRequest("修改预览过长，请分批提交".into()));
        }
        Ok((preview, commands))
    }

    pub(super) async fn preview(
        &self,
        state: &AppState,
        user: &CurrentUser,
        e: &Entry,
        changes: &Changes,
    ) -> Result<Value, AppError> {
        let (meta, snap) =
            transaction_kernel::load_target(state, user, &e.artifact, ArtifactKind::Spreadsheet)
                .await?;
        let ArtifactPayload::Spreadsheet(model) = snap.payload else {
            return Err(AppError::Forbidden);
        };
        let policy = spreadsheet_protection::restrictions(state, user, &meta)
            .await?
            .include_merges(&model);
        let (preview, _) = self.prepare(&model, changes, &policy)?;
        Ok(preview)
    }

    pub(super) async fn commit(
        &self,
        state: &AppState,
        user: &CurrentUser,
        e: &Entry,
        changes: &Changes,
        reviewed: &Value,
    ) -> Result<Json<crate::document_support::TransactionCommit>, AppError> {
        let (meta, snapshot) =
            transaction_kernel::load_target(state, user, &e.artifact, ArtifactKind::Spreadsheet)
                .await?;
        let ArtifactPayload::Spreadsheet(model) = &snapshot.payload else {
            return Err(AppError::Forbidden);
        };
        let policy = spreadsheet_protection::restrictions(state, user, &meta).await?;
        let (preview, commands) = self.prepare(model, changes, &policy)?;
        if &preview != reviewed {
            return Err(AppError::VersionConflict);
        }
        let batch = envelope(
            e,
            commands.into_iter().map(|cmd| (cmd.type_id(), json!(cmd))),
        )?;
        spreadsheet_support::execute(
            state,
            user,
            snapshot,
            batch,
            policy,
            spreadsheet_support::CommitMode::Strict,
        )
        .await
    }
}
#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn bounded_a1_and_literal_only() {
        for s in [
            "A0", "A01", "a1", "XFE1", "A1048577", "$A1", "A1:C2", "1", "A-1", "A+1", "表1",
        ] {
            assert_eq!(point(s), None);
        }
        assert_eq!(point("XFD1048576"), Some((1048575, 16383)));
        for value in [
            json!("  =A1"),
            json!({}),
            json!([]),
            Value::Null,
            json!(9007199254740992_u64),
        ] {
            assert!(CellEdit::Literal {
                cell: "B2".into(),
                value
            }
            .target((1, 1), (2, 2))
            .is_err());
        }
        let edit = CellEdit::Literal {
            cell: "B2".into(),
            value: json!(120),
        };
        assert_eq!(edit.target((1, 1), (2, 2)).unwrap(), (1, 1));
        assert!(edit.target((2, 1), (3, 2)).is_err());
    }

    #[test]
    fn batch_cannot_expand_the_visible_selection_or_hide_nested_fields() {
        let meta = json!({"sheetId":"s", "reviewCells":["B2","C4","F2"]});
        let selection = Selection::capture(meta.as_object().unwrap(), "B2:D4").unwrap();
        let changes = |cell: &str| {
            serde_json::from_value::<Changes>(json!({"cells":[
                {"cell":"B2","value":true},{"cell":cell,"value":"002"}
            ]}))
            .unwrap()
        };
        assert!(selection.targets(&changes("C4")).is_ok());
        for cell in ["B2", "C3", "F2"] {
            assert!(selection.targets(&changes(cell)).is_err());
        }
        for extra in [
            json!({"cells":[{"cell":"B2","value":1},{"cell":"C4","value":2,"formula":"=A2"}]}),
            json!({"cells":[{"cell":"B2","value":1},{"cell":"C4","value":2}],"sheetId":"other"}),
        ] {
            assert!(serde_json::from_value::<Edit>(extra).is_err());
        }
        assert!(Selection::capture(
            json!({"sheetId":"s","reviewCells":[]}).as_object().unwrap(),
            "B2:D4"
        )
        .is_none());
    }

    #[test]
    fn preview_rejects_whole_batch_for_hidden_merged_or_unchanged_second_cell() {
        let selection =
            Selection::capture(json!({"sheetId":"s"}).as_object().unwrap(), "B2:D4").unwrap();
        let changes: Changes = serde_json::from_value(json!({"cells":[
            {"cell":"B2","value":true},{"cell":"C4","value":"002"}
        ]}))
        .unwrap();
        let model = |metadata: Value, old: Value| {
            serde_json::from_value::<oo_schema::SpreadsheetModel>(
            json!({"sheets":[{"id":"s","name":"填报","metadata":metadata,"cells":[{"row":3,"column":2,"value":old}]}]})
        ).unwrap()
        };
        for m in [
            json!({"rowLayout":[{"row":3,"hidden":true}]}),
            json!({"columnGroups":[{"start":2,"end":3,"collapsed":true}]}),
            json!({"mergedRanges":[{"startRow":3,"endRow":3,"startColumn":2,"endColumn":3}]}),
        ] {
            assert!(selection
                .prepare(&model(m, json!("001")), &changes, &Default::default())
                .is_err());
        }
        assert!(selection
            .prepare(
                &model(json!({}), json!("002")),
                &changes,
                &Default::default()
            )
            .is_err());
        let (review, commands) = selection
            .prepare(
                &model(json!({}), json!("001")),
                &changes,
                &Default::default(),
            )
            .unwrap();
        assert_eq!(commands.len(), 2);
        assert_eq!(
            review["cells"][1],
            json!({"cell":"C4","before":"001","after":"002"})
        );
    }
}
