//! Opt-in, display-only disclosure. Never put masked text in a snapshot or
//! return a cell, its style, its attributes or the identity of its author.
use super::*;
use serde_json::Value;

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct MaskRule {
    pub(super) column: u32,
    kind: Kind,
}

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Kind {
    Mobile,
    Identity,
}

impl PrivateColumn {
    pub(super) fn set_masks(&mut self, mut rules: Vec<MaskRule>) -> Result<(), AppError> {
        rules.sort_by_key(|r| r.column);
        if rules.len() > 16
            || rules
                .iter()
                .any(|r| r.column >= 16_384 || !self.covers(r.column, r.column))
            || rules
                .windows(2)
                .any(|pair| pair[0].column == pair[1].column)
        {
            return Err(AppError::BadRequest(
                "每个隐私范围最多指定 16 列，列号不能重复或超出范围".into(),
            ));
        }
        self.mask_rules = rules;
        Ok(())
    }
}

impl Kind {
    fn suffix(&self, value: &Value) -> Option<String> {
        let raw = match value {
            Value::String(s) if s.len() <= 32 => s.trim().to_owned(),
            Value::Number(n) if matches!(self, Self::Mobile) => {
                let f = n.as_f64()?;
                if f.fract() != 0. || !(13_000_000_000.0..20_000_000_000.0).contains(&f) {
                    return None;
                }
                (f as u64).to_string()
            }
            _ => return None,
        };
        let digits = |s: &[u8]| s.iter().all(u8::is_ascii_digit);
        match self {
            Self::Mobile => {
                let s = raw.strip_prefix("+86").unwrap_or(&raw).trim_start();
                let phone = s.as_bytes();
                let tail = match phone {
                    [b'1', b'3'..=b'9', ..] if phone.len() == 11 && digits(phone) => &phone[7..],
                    [b'1', b'3'..=b'9', b'0'..=b'9', b'-' | b' ', ..]
                        if phone.len() == 13
                            && phone[3] == phone[8]
                            && digits(&phone[4..8])
                            && digits(&phone[9..]) =>
                    {
                        &phone[9..]
                    }
                    _ => return None,
                };
                Some(std::str::from_utf8(tail).ok()?.to_owned())
            }
            Self::Identity => {
                // Text only. Numeric spreadsheet cells may have lost precision.
                let s = raw.as_bytes();
                if s.len() != 18 || !digits(&s[..17]) || !matches!(s[17], b'0'..=b'9' | b'X' | b'x')
                {
                    return None;
                }
                Some(raw[14..].to_ascii_uppercase())
            }
        }
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Preview {
    sheet_id: String,
    expected_revision: u64,
    expected_version: i64,
    rows: BTreeSet<u32>,
}

#[derive(Serialize)]
pub struct Hint {
    row: u32,
    column: u32,
    suffix: String,
}

pub async fn preview(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(input): Json<Preview>,
) -> Result<Json<Vec<Hint>>, AppError> {
    if input.rows.is_empty()
        || input.rows.len() > 512
        || input.rows.last().is_some_and(|r| *r >= 1_048_576)
    {
        return Err(AppError::BadRequest(
            "每次可查看 1 至 512 行脱敏提示".into(),
        ));
    }
    let _guard = state.write_lock.lock().await?;
    let (meta, snapshot) = load_canonical_artifact(&state, &user, &id).await?;
    let ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
        return Err(AppError::BadRequest("仅表格支持脱敏显示".into()));
    };
    let policy = restrictions(&state, &user, &meta)
        .await?
        .include_merges(&model);
    if policy.resolved_role != Some(Role::Editor)
        || !db::list_collaborators(&state.pool, &id)
            .await?
            .iter()
            .any(|member| member.user_id == user.id && member.role == "editor")
    {
        return Err(AppError::Forbidden);
    }
    if policy.version != input.expected_version || snapshot.revision != input.expected_revision {
        return Err(AppError::VersionConflict);
    }
    let sheet = model
        .sheets
        .iter()
        .find(|s| {
            s.id == input.sheet_id && s.metadata.visibility == oo_schema::SheetVisibility::Visible
        })
        .ok_or(AppError::Forbidden)?;
    // Participation is per privacy scope. An assignment in column B grants
    // nothing in a separate private column A or another sheet.
    let mut columns = BTreeMap::new();
    for col in policy
        .private_columns
        .iter()
        .filter(|c| c.sheet_id == sheet.id && !c.mask_rules.is_empty())
    {
        if !col.writers.values().any(|author| author == &user.id) {
            continue;
        }
        for rule in &col.mask_rules {
            columns.insert(rule.column, (col, &rule.kind));
        }
    }
    // Submission timestamps and account IDs are never answer fields.
    let managed = crate::collection::result_sheet(&state, &id)
        .await?
        .as_deref()
        == Some(&sheet.id);
    let mut hints = Vec::new();
    for cell in &sheet.cells {
        let Some(&(col, kind)) = columns.get(&cell.column) else {
            continue;
        };
        if (managed && cell.column < 2)
            || !input.rows.contains(&cell.row)
            || cell.formula.is_some()
            || col.header(cell.row)
            || !col.blocks(cell.row, cell.row)
            || !col
                .writers
                .get(&cell.row)
                .is_some_and(|writer| writer != &meta.owner_id && writer != &user.id)
            || policy.rules.iter().any(|r| {
                r.sheet_id == sheet.id
                    && r.default_access == Access::Hidden
                    && r.range
                        .is_none_or(|area| overlaps(area, point(cell.row, cell.column)))
            })
        {
            continue;
        }
        if let Some(suffix) = cell.value.as_ref().and_then(|v| kind.suffix(v)) {
            hints.push(Hint {
                row: cell.row,
                column: cell.column,
                suffix,
            });
        }
    }
    Ok(Json(hints))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn only_recognized_formats_produce_four_characters() {
        for phone in [
            json!("+86 138-0000-0021"),
            json!("138 0000 0021"),
            json!(13800000021u64),
            json!(13800000021.0),
        ] {
            assert_eq!(Kind::Mobile.suffix(&phone).as_deref(), Some("0021"));
        }
        for v in [
            json!("0021"),
            json!("1380000002X"),
            json!("138-0000 0021"),
            json!("abc13800000021"),
            json!(13800000021.5),
            json!("13800000021备注"),
            json!(null),
            json!(["13800000021"]),
        ] {
            assert!(Kind::Mobile.suffix(&v).is_none());
        }
        assert_eq!(
            Kind::Identity
                .suffix(&json!("00000000000000012x"))
                .as_deref(),
            Some("012X")
        );
        for v in [
            json!("00000000000000012"),
            json!(123456789012345678u64),
            json!("00000000000000012a"),
            json!("000000000000000中"),
        ] {
            assert!(Kind::Identity.suffix(&v).is_none());
        }
    }
}
