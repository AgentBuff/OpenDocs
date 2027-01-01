//! The inbox only exposes currently accessible artifacts and discussions.
use crate::{auth::CurrentUser, error::AppError, review, AppState};
use axum::{
    extract::{Path, Query, State},
    http::{header, StatusCode},
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sqlx::FromRow;
use std::collections::{HashMap, HashSet};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Filter {
    before: Option<i64>,
    #[serde(default)]
    unread_only: bool,
    limit: Option<usize>,
}

#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct Notification {
    id: i64,
    #[serde(skip_serializing_if = "String::is_empty")]
    artifact_id: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    form_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    smart_sheet: Option<String>,
    title: String,
    kind: String,
    role: String,
    actor: String,
    event: String,
    thread_id: Option<String>,
    preview: Option<String>,
    created_at: String,
    seen: bool,
}

// A file can disappear or be unshared between the inbox query and the
// discussion check. Drop its entire group, including any earlier share notice.
fn visible_threads(
    result: Result<Json<review::ReviewPage>, AppError>,
) -> Result<Option<HashSet<String>>, AppError> {
    match result {
        Ok(Json(page)) => Ok(Some(
            page.threads.into_iter().map(|t| t.thread_id).collect(),
        )),
        Err(AppError::NotFound(_) | AppError::Forbidden) => Ok(None),
        Err(error) => Err(error),
    }
}

pub async fn list(
    State(state): State<AppState>,
    user: CurrentUser,
    Query(filter): Query<Filter>,
) -> Result<Response, AppError> {
    let limit = filter.limit.unwrap_or(30);
    let mut before = filter.before.unwrap_or(i64::MAX);
    if !(1..=50).contains(&limit) || before <= 0 {
        return Err(AppError::BadRequest("通知分页参数无效".into()));
    }
    crate::collection::flush_due(&state).await?;
    crate::smart_automation::flush_due(&state).await?;
    let mut items: Vec<Notification> = Vec::new();
    let mut inaccessible = HashSet::new();
    let mut visible: HashMap<String, HashSet<String>> = HashMap::new();
    // Scan beyond hidden messages so page lengths and cursors cannot reveal
    // which protected ranges have discussion threads.
    'page: loop {
        let rows=sqlx::query_as::<_,Notification>(
        "SELECT n.id,n.artifact_id,a.title,a.kind,
          CASE WHEN n.event='collectionReminder' THEN n.form_id END AS form_id,
          CASE WHEN n.event='collectionReminder' THEN 'respondent' WHEN a.owner_id=?1 THEN 'owner' ELSE c.role END AS role,
          COALESCE(m.author_id,n.grant_actor,a.owner_id) AS actor,
          CASE WHEN n.event='share' AND a.owner_id=n.recipient THEN 'ownership' ELSE n.event END AS event,m.thread_id,
          n.smart_sheet, COALESCE(n.smart_preview, substr(m.body,1,180)) AS preview,n.created_at,n.seen
          FROM artifact_notifications n JOIN artifacts a ON a.id=n.artifact_id
          LEFT JOIN artifact_effective_collaborators c ON c.artifact_id=n.artifact_id AND c.user_id=?1
          LEFT JOIN artifact_review_messages m ON m.message_id=n.message_id
          WHERE n.recipient=?1 AND a.tenant_id=?4 AND n.id<?2 AND (?3=0 OR n.seen=0)
          AND (n.smart_sheet IS NULL OR a.owner_id=?1 OR NOT EXISTS (
            SELECT 1 FROM spreadsheet_protections p WHERE p.artifact_id=a.id AND (p.rules_json!='[]' OR p.privacy_json!='[]')))
          AND (a.owner_id=?1 OR n.event='collectionReminder' OR (n.form_id IS NULL AND c.role IS NOT NULL)) ORDER BY n.id DESC LIMIT 64")
        .bind(&user.id).bind(before).bind(filter.unread_only).bind(&user.tenant_id).fetch_all(&state.pool).await?;
        let count = rows.len();
        for mut row in rows {
            before = row.id;
            if inaccessible.contains(&row.artifact_id) {
                continue;
            }
            if let Some(id) = &row.form_id {
                let Some(title) = crate::collection::reminder_title(&state, &user, id).await?
                else {
                    continue;
                };
                // A reminder grants no file access. Expose only the public form title and route.
                row.artifact_id.clear();
                row.title = title;
            }
            if (row.kind == "spreadsheet" && row.role != "owner")
                || matches!(row.kind.as_str(), "presentation" | "mindmap")
            {
                if let Some(thread) = &row.thread_id {
                    if !visible.contains_key(&row.artifact_id) {
                        // Use the same range and scene visibility rules as GET /reviews.
                        let result = review::list(
                            State(state.clone()),
                            user.clone(),
                            Path(row.artifact_id.clone()),
                        )
                        .await;
                        let Some(threads) = visible_threads(result)? else {
                            // A directory-wide revocation still fails the whole request.
                            user.require_membership(&state).await?;
                            items.retain(|item| item.artifact_id != row.artifact_id);
                            inaccessible.insert(row.artifact_id);
                            continue;
                        };
                        visible.insert(row.artifact_id.clone(), threads);
                    }
                    if !visible[&row.artifact_id].contains(thread) {
                        continue;
                    }
                }
            }
            items.push(row);
            if items.len() > limit {
                break 'page;
            }
        }
        if count < 64 {
            break;
        }
    }
    let next = if items.len() > limit {
        items.pop();
        items.last().map(|i| i.id)
    } else {
        None
    };
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(serde_json::json!({"items":items,"nextBefore":next})),
    )
        .into_response())
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Read {
    ids: Vec<i64>,
}
pub async fn mark_seen(
    State(state): State<AppState>,
    user: CurrentUser,
    Json(input): Json<Read>,
) -> Result<StatusCode, AppError> {
    if input.ids.is_empty() || input.ids.len() > 50 || input.ids.iter().any(|&id| id <= 0) {
        return Err(AppError::BadRequest("请指定 1 到 50 条通知".into()));
    }
    let mut tx = state.pool.begin().await?;
    for id in input.ids {
        sqlx::query(
            "UPDATE artifact_notifications SET seen=1 WHERE recipient=? AND id=? AND seen=0
             AND artifact_id IN (SELECT id FROM artifacts WHERE tenant_id=?)",
        )
        .bind(&user.id)
        .bind(id)
        .bind(&user.tenant_id)
        .execute(&mut *tx)
        .await?;
    }
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn stale_discussions_are_hidden_without_masking_session_or_service_errors() {
        for error in [AppError::NotFound("deleted".into()), AppError::Forbidden] {
            assert!(visible_threads(Err(error)).unwrap().is_none());
        }
        for error in [
            AppError::CoreAccessRevoked,
            AppError::DirectoryExpired,
            AppError::Unauthorized,
            AppError::Database(sqlx::Error::RowNotFound),
        ] {
            assert!(visible_threads(Err(error)).is_err());
        }
        let page = review::ReviewPage {
            viewer: None,
            artifact_id: "active".into(),
            revision: 1,
            threads: vec![],
        };
        assert_eq!(
            visible_threads(Ok(Json(page))).unwrap(),
            Some(HashSet::new())
        );
    }
}
