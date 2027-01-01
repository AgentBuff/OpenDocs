//! Rules live only on the Grid head. Queue and inbox changes share its SQL transaction.
use crate::{error::AppError, AppState};
use chrono::{NaiveDate, Utc};
use oo_schema::{SheetModel, SmartRule, SmartTrigger, SpreadsheetModel};
use serde_json::Value;
use std::collections::{BTreeMap, HashMap};

#[derive(Default)]
pub(crate) struct Plan(Vec<Delivery>);
struct Delivery {
    sheet: String,
    rule: SmartRule,
    count: usize,
    dates: BTreeMap<i64, usize>,
}

fn rules(sheet: &SheetModel) -> &[SmartRule] {
    sheet
        .metadata
        .smart_table
        .as_ref()
        .map_or(&[], |t| &t.automations)
}
pub(crate) fn capture(model: &SpreadsheetModel) -> Vec<SheetModel> {
    model
        .sheets
        .iter()
        .filter(|s| !rules(s).is_empty())
        .cloned()
        .collect()
}

type Row<'a> = BTreeMap<usize, &'a Value>;
fn rows(sheet: &SheetModel) -> HashMap<u32, Row<'_>> {
    let mut map = HashMap::new();
    for cell in &sheet.cells {
        if cell.row == 0 {
            continue;
        }
        if let Some(v) = cell.value.as_ref().filter(|v| !v.is_null() && **v != "") {
            map.entry(cell.row)
                .or_insert_with(BTreeMap::new)
                .insert(cell.column as usize, v);
        }
    }
    map
}
fn matches_filter(rule: &SmartRule, row: &Row<'_>) -> bool {
    rule.filter.is_none_or(|i| {
        row.get(&i).is_some_and(|v| match v {
            Value::String(s) => s == &rule.equals,
            Value::Number(n) => n.as_f64() == rule.equals.parse::<f64>().ok(),
            _ => v.to_string() == rule.equals,
        })
    })
}
// 09:00 China Standard Time = 01:00 UTC, including after a restart.
fn slot(day: &str) -> Option<i64> {
    Some(
        day.parse::<NaiveDate>()
            .ok()?
            .and_hms_opt(1, 0, 0)?
            .and_utc()
            .timestamp(),
    )
}
impl Plan {
    pub(crate) async fn prepare(
        state: &AppState,
        id: &str,
        actor: &str,
        before: &[SheetModel],
        after: &SpreadsheetModel,
        notify: bool,
    ) -> Result<Option<Self>, AppError> {
        let monitored: Vec<_> = after
            .sheets
            .iter()
            .filter(|s| !rules(s).is_empty())
            .collect();
        if before.is_empty() && monitored.is_empty() {
            return Ok(None);
        }
        let changed = before.len() != monitored.len()
            || monitored
                .iter()
                .any(|s| !before.iter().any(|b| b.id == s.id && rules(s) == rules(b)));
        if changed {
            let owner: String = sqlx::query_scalar("SELECT owner_id FROM artifacts WHERE id=?")
                .bind(id)
                .fetch_one(&state.pool)
                .await?;
            if actor != owner {
                return Err(AppError::Forbidden);
            }
            for sheet in &monitored {
                for rule in rules(sheet) {
                    if !rule.enabled
                        || rule.recipient.is_empty()
                        || before
                            .iter()
                            .any(|s| s.id == sheet.id && rules(s).contains(rule))
                    {
                        continue;
                    }
                    let valid:bool=sqlx::query_scalar("SELECT EXISTS(SELECT 1 FROM artifact_effective_collaborators WHERE artifact_id=? AND user_id=?)").bind(id).bind(&rule.recipient).fetch_one(&state.pool).await?;
                    if !valid {
                        return Err(AppError::BadRequest("请指定有权限的协作者".into()));
                    }
                }
            }
        }
        let mut plan = Self::default();
        let today = (Utc::now() + chrono::Duration::hours(8))
            .date_naive()
            .and_time(chrono::NaiveTime::MIN)
            .and_utc()
            .timestamp();
        for sheet in monitored {
            let old = before.iter().find(|s| s.id == sheet.id);
            let current = rows(sheet);
            let previous = old.filter(|_| notify).map(rows).unwrap_or_default();
            for rule in rules(sheet).iter().filter(|r| r.enabled) {
                if rule.trigger != SmartTrigger::Due
                    && (!notify || !old.is_some_and(|s| rules(s).contains(rule)))
                {
                    continue;
                }
                let mut delivery = Delivery {
                    sheet: sheet.id.clone(),
                    rule: rule.clone(),
                    count: 0,
                    dates: BTreeMap::new(),
                };
                for (index, row) in &current {
                    if !matches_filter(rule, row) {
                        continue;
                    }
                    match rule.trigger {
                        SmartTrigger::Created => {
                            delivery.count += usize::from(!previous.contains_key(index))
                        }
                        SmartTrigger::Updated => {
                            delivery.count += usize::from(previous.get(index).is_some_and(|b| {
                                rule.column
                                    .map_or_else(|| b != row, |i| b.get(&i) != row.get(&i))
                            }))
                        }
                        SmartTrigger::Due => {
                            if let Some(at) = rule
                                .column
                                .and_then(|c| row.get(&c))
                                .and_then(|v| v.as_str())
                                .and_then(slot)
                                .filter(|at| *at >= today)
                            {
                                *delivery.dates.entry(at).or_default() += 1;
                            }
                        }
                    }
                }
                if delivery.count > 0 || !delivery.dates.is_empty() {
                    plan.0.push(delivery);
                }
            }
        }
        Ok(Some(plan))
    }

    pub(crate) async fn apply(
        &self,
        conn: &mut sqlx::SqliteConnection,
        id: &str,
        actor: &str,
    ) -> Result<(), sqlx::Error> {
        sqlx::query("DELETE FROM smart_due WHERE artifact_id=?")
            .bind(id)
            .execute(&mut *conn)
            .await?;
        for d in &self.0 {
            if d.rule.trigger == SmartTrigger::Due {
                let dates = serde_json::to_string(&d.dates)
                    .map_err(|e| sqlx::Error::Protocol(e.to_string()))?;
                sqlx::query("INSERT INTO smart_due(artifact_id,sheet,rule,recipient,preview,due)
                 SELECT ?,?,?,?,? || ' · ' || date(key,'unixepoch') || ' · ' || value || ' 条记录',CAST(key AS INTEGER) FROM json_each(?)")
                 .bind(id).bind(&d.sheet).bind(&d.rule.id).bind(&d.rule.recipient).bind(&d.rule.name).bind(dates).execute(&mut *conn).await?;
                continue;
            }
            let event = if d.rule.trigger == SmartTrigger::Created {
                "smartCreated"
            } else {
                "smartUpdated"
            };
            sqlx::query("INSERT INTO artifact_notifications(artifact_id,recipient,event,grant_actor,smart_sheet,smart_preview,created_at)
             SELECT a.id,COALESCE(NULLIF(?1,''),a.owner_id),?2,?3,?4,?5,?6 FROM artifacts a WHERE a.id=?7 AND
             (?1='' OR ?1=a.owner_id OR (EXISTS(SELECT 1 FROM artifact_effective_collaborators WHERE artifact_id=a.id AND user_id=?1)
             AND NOT EXISTS(SELECT 1 FROM spreadsheet_protections WHERE artifact_id=a.id AND (rules_json!='[]' OR privacy_json!='[]'))))")
             .bind(&d.rule.recipient).bind(event).bind(actor).bind(&d.sheet).bind(format!("{} · {} 条记录",d.rule.name,d.count)).bind(Utc::now()).bind(id).execute(&mut *conn).await?;
        }
        Ok(())
    }
}
pub(crate) async fn flush_due(state: &AppState) -> Result<(), AppError> {
    let now = Utc::now();
    let pending: bool = sqlx::query_scalar("SELECT EXISTS(SELECT 1 FROM smart_due WHERE due<=?)")
        .bind(now.timestamp())
        .fetch_one(&state.pool)
        .await?;
    if !pending {
        return Ok(());
    }
    let _guard = state.write_lock.lock().await?;
    let mut tx = state.pool.begin().await?;
    sqlx::query("INSERT INTO artifact_notifications(artifact_id,recipient,event,smart_sheet,smart_preview,smart_rule,smart_day,created_at)
      SELECT a.id,COALESCE(NULLIF(d.recipient,''),a.owner_id),'smartDue',d.sheet,d.preview,d.rule,d.due,?
      FROM smart_due d JOIN artifacts a ON a.id=d.artifact_id WHERE d.due<=? AND
      (d.recipient='' OR d.recipient=a.owner_id OR (EXISTS(SELECT 1 FROM artifact_effective_collaborators c WHERE c.artifact_id=a.id AND c.user_id=d.recipient)
      AND NOT EXISTS(SELECT 1 FROM spreadsheet_protections WHERE artifact_id=a.id AND (rules_json!='[]' OR privacy_json!='[]'))))
      ON CONFLICT DO NOTHING").bind(now).bind(now.timestamp()).execute(&mut *tx).await?;
    sqlx::query("DELETE FROM smart_due WHERE due<=?")
        .bind(now.timestamp())
        .execute(&mut *tx)
        .await?;
    tx.commit().await?;
    Ok(())
}
