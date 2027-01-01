//! Durable reminders delivered to the existing in-app inbox, not a document grant.
use super::{Access, AppError, AppState, DateTime, Utc};
use serde::{Deserialize, Serialize};

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct Reminder {
    at: DateTime<Utc>,
    period: Period,
}
#[derive(Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Period {
    Once,
    Daily,
    Weekly,
}

impl Reminder {
    // A delayed worker sends only the latest eligible slot. The next day/week
    // stays anchored to the configured time even if delivery was delayed.
    fn slot(&self, now: i64, last: Option<i64>) -> Option<i64> {
        let start = self.at.timestamp();
        let step = match self.period {
            Period::Once => return last.is_none_or(|v| v < start).then_some(start),
            Period::Daily => 86400,
            Period::Weekly => 604800,
        };
        let latest = start + (now - start).max(0) / step * step;
        Some(
            last.filter(|v| *v >= latest)
                .map_or(latest, |v| start + ((v - start) / step + 1) * step),
        )
    }
}
impl Access {
    pub(super) fn check_reminder(&self) -> Result<(), AppError> {
        if let Some(r) = &self.reminder {
            if self.allowed.is_empty() {
                return Err(AppError::BadRequest("请先指定接收提醒的填写人员".into()));
            }
            if self.deadline.is_some_and(|end| r.at >= end) {
                return Err(AppError::BadRequest("提醒时间必须早于截止时间".into()));
            }
        }
        Ok(())
    }
    fn due(&self, now: i64, last: Option<i64>) -> Option<i64> {
        if !self.published
            || self.allowed.is_empty()
            || self.deadline.is_some_and(|d| d.timestamp() <= now)
        {
            return None;
        }
        self.reminder
            .as_ref()?
            .slot(now, last)
            .filter(|t| self.deadline.is_none_or(|d| *t < d.timestamp()))
    }
}

pub(super) async fn configure(
    tx: &mut sqlx::SqliteConnection,
    id: &str,
    artifact: &str,
) -> Result<(), sqlx::Error> {
    let (raw, last): (String, Option<i64>) =
        sqlx::query_as("SELECT access_json,last_slot FROM spreadsheet_collections WHERE id=?")
            .bind(id)
            .fetch_one(&mut *tx)
            .await?;
    let policy: Access =
        serde_json::from_str(&raw).map_err(|e| sqlx::Error::Decode(Box::new(e)))?;
    let next = policy.due(Utc::now().timestamp(), last);
    sqlx::query("UPDATE spreadsheet_collections SET next_due=? WHERE id=?")
        .bind(next)
        .bind(id)
        .execute(&mut *tx)
        .await?;
    sqlx::query(
        "UPDATE artifact_notifications SET artifact_id=? WHERE form_id=? AND artifact_id<>?",
    )
    .bind(artifact)
    .bind(id)
    .bind(artifact)
    .execute(&mut *tx)
    .await?;
    sqlx::query(
        "DELETE FROM artifact_notifications WHERE form_id=? AND event='collectionReminder'
        AND (?=0 OR recipient NOT IN (SELECT value FROM json_each(?,'$.allowed')))",
    )
    .bind(id)
    .bind(super::open(&policy) && policy.reminder.is_some())
    .bind(&raw)
    .execute(&mut *tx)
    .await?;
    Ok(())
}

pub(crate) async fn flush_due(state: &AppState) -> Result<(), AppError> {
    let now = Utc::now().timestamp();
    let due: bool = sqlx::query_scalar(
        "SELECT EXISTS(SELECT 1 FROM spreadsheet_collections WHERE next_due<=?)",
    )
    .bind(now)
    .fetch_one(&state.pool)
    .await?;
    if !due {
        return Ok(());
    }
    let _guard = state.write_lock.lock().await?;
    deliver(&state.pool, now).await
}
async fn deliver(pool: &sqlx::SqlitePool, now: i64) -> Result<(), AppError> {
    let mut tx = pool.begin().await?;
    let rows:Vec<(String,String,Option<i64>)>=sqlx::query_as(
        "SELECT id, access_json,last_slot FROM spreadsheet_collections WHERE next_due<=? ORDER BY next_due,id LIMIT 64")
        .bind(now).fetch_all(&mut *tx).await?;
    for (id, raw, last) in rows {
        let policy: Access =
            serde_json::from_str(&raw).map_err(|_| AppError::Internal("提醒配置损坏".into()))?;
        let slot = policy.due(now, last).filter(|v| *v <= now);
        if slot.is_some() {
            sqlx::query("INSERT INTO artifact_notifications(recipient,artifact_id,event,created_at,form_id)
                 SELECT DISTINCT person.value,l.artifact_id,'collectionReminder',?,l.id
                 FROM spreadsheet_collections l,json_each(l.access_json,'$.allowed') person
                 WHERE l.id=? AND NOT EXISTS (SELECT 1 FROM collection_receipts r WHERE r.form_id=l.id AND r.user_id=person.value)")
                .bind(DateTime::<Utc>::from_timestamp(now,0)).bind(&id).execute(&mut *tx).await?;
        }
        let last = slot.or(last);
        sqlx::query("UPDATE spreadsheet_collections SET next_due=?,last_slot=? WHERE id=?")
            .bind(policy.due(now, last))
            .bind(last)
            .bind(&id)
            .execute(&mut *tx)
            .await?;
    }
    tx.commit().await?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[tokio::test]
    async fn recurring_delivery_skips_answered_users_and_rolls_back_its_cursor() {
        let pool = crate::db::connect("sqlite::memory:").await.unwrap();
        sqlx::query("INSERT INTO artifacts(id,kind,title,owner_id,size,source_key,snapshot_key,created_at,updated_at)
            VALUES('s','spreadsheet','secret','a',1,'b','b','t','t')").execute(&pool).await.unwrap();
        let data = serde_json::json!({"published":true,"once":true,"allowed":["b","c","b"],
            "deadline":"1970-01-06T00:00:00Z","reminder":{"at":"1970-01-01T00:00:00Z","period":"daily"}});
        sqlx::query("INSERT INTO spreadsheet_collections(id,artifact_id,sheet_id,version,access_json,next_due)
             VALUES('form','s','r',1,?,0)").bind(data.to_string()).execute(&pool).await.unwrap();
        let day = 86400;
        deliver(&pool, 0).await.unwrap();
        deliver(&pool, 1).await.unwrap();
        sqlx::query("INSERT INTO collection_receipts(form_id,transaction_id,user_id,row_no) VALUES('form','tx','b',1)")
            .execute(&pool).await.unwrap();
        sqlx::query("CREATE TRIGGER stop_delivery BEFORE INSERT ON artifact_notifications BEGIN SELECT RAISE(ABORT,'stop'); END")
            .execute(&pool).await.unwrap();
        assert!(deliver(&pool, day * 3).await.is_err());
        sqlx::query("DROP TRIGGER stop_delivery")
            .execute(&pool)
            .await
            .unwrap();
        deliver(&pool, day * 3 + 1).await.unwrap();
        deliver(&pool, day * 3 + 2).await.unwrap();
        deliver(&pool, day * 5).await.unwrap();
        let recipients: Vec<String> =
            sqlx::query_scalar("SELECT recipient FROM artifact_notifications ORDER BY recipient")
                .fetch_all(&pool)
                .await
                .unwrap();
        assert_eq!(recipients, ["b", "c", "c"]);
        let status: (i64, Option<i64>) =
            sqlx::query_as("SELECT last_slot,next_due FROM spreadsheet_collections")
                .fetch_one(&pool)
                .await
                .unwrap();
        assert_eq!(status, (day * 3, None));
    }

    #[test]
    fn recurring_slots_skip_missed_periods_and_do_not_repeat_on_republish() {
        let at = DateTime::from_timestamp(1000, 0).unwrap();
        for (period, interval) in [(Period::Daily, 86400), (Period::Weekly, 604800)] {
            let r = Reminder { at, period };
            let now = 1000 + 3 * interval + 3;
            assert_eq!(r.slot(700, None), Some(1000));
            assert_eq!(r.slot(now, Some(1000)), Some(now - 3));
            assert_eq!(r.slot(now, Some(now - 3)), Some(now - 3 + interval));
        }
        assert_eq!(
            Reminder {
                at,
                period: Period::Once
            }
            .slot(1100, Some(1000)),
            None
        );
    }
}
