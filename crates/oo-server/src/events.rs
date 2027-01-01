//! Read-only durable Artifact event feed.
//!
//! The feed exposes committed facts only. Outbox lease/claim fields remain an
//! internal delivery concern; consumers use eventId for at-least-once
//! idempotency and cursor replay.

use axum::extract::{Path, Query, State};
use axum::response::sse::{Event, KeepAlive, Sse};
use axum::Json;
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::convert::Infallible;
use std::time::Duration;

use crate::artifact_routes::{authorized_head, load_artifact, LiveHeads, Role};
use crate::auth::CurrentUser;
use crate::error::AppError;
use crate::{db, AppState};

/// Stamp the acting principal onto every event payload.
///
/// The event feed is the only cross-client change stream: agents, SDKs and
/// audit consumers must be able to attribute a change from the delivery
/// itself instead of joining `artifact_transactions.author_id`. Adding the
/// field to the JSON payload is additive and therefore protocol-compatible.
pub(crate) fn stamp_actor(events: &mut [oo_protocol::DomainEventRecord], actor_id: &str) {
    for event in events {
        if let Some(object) = event.payload.as_object_mut() {
            object.insert(
                "actorId".to_string(),
                serde_json::Value::String(actor_id.to_string()),
            );
        }
    }
}

/// Stable event identity shares the transaction's Artifact scope. Length
/// prefixes prevent delimiter-containing ids from aliasing another tuple.
pub(crate) fn transaction_event_id(
    artifact_id: &str,
    transaction_id: &str,
    revision: u64,
    suffix: &str,
) -> String {
    format!("artifact:{}:{artifact_id}:transaction:{}:{transaction_id}:revision:{revision}:event:{suffix}", artifact_id.len(), transaction_id.len())
}

const DEFAULT_LIMIT: u32 = 100;
const MAX_LIMIT: u32 = 1_000;

#[derive(Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EventQuery {
    pub since_revision: Option<u64>,
    pub cursor: Option<String>,
    pub limit: Option<u32>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactEventPage {
    pub artifact_id: String,
    pub revision: u64,
    pub events: Vec<PublicArtifactEvent>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub next_cursor: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PublicArtifactEvent {
    pub event_id: String,
    pub artifact_id: String,
    pub transaction_id: String,
    pub revision: u64,
    pub type_id: String,
    pub payload: Value,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct RevisionNotice {
    kind: &'static str,
    artifact_id: String,
    revision: u64,
    changed_entities: Vec<String>,
    structure_changed: bool,
}

#[derive(Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EventStreamQuery {
    since_revision: Option<u64>,
}

/// Server-sent stream for durable revisions and ephemeral presence. The
/// durable cursor is a revision and can always be replayed through `/events`;
/// presence snapshots are intentionally transient and never enter history.
pub async fn stream(
    State(state): State<AppState>,
    axum::Extension(heads): axum::Extension<LiveHeads>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(query): Query<EventStreamQuery>,
    closing: Option<axum::Extension<tokio::sync::watch::Receiver<bool>>>,
    headers: axum::http::HeaderMap,
) -> Result<Sse<impl futures_core::Stream<Item = Result<Event, Infallible>>>, AppError> {
    let (meta, blobs) = authorized_head(&state, &user, &id, Role::Viewer).await?;
    let updates = (meta.kind == db::ArtifactKind::Spreadsheet).then(|| heads.sheet_updates(&meta));
    let mut head = heads.read(&state, &meta, &blobs).await?;
    let mut revision = query.since_revision.unwrap_or(head.artifact().revision);
    let token = crate::auth::extract_bearer(&headers)
        .ok_or(AppError::Unauthorized)?
        .to_owned();
    let output = async_stream::stream! {
        let mut last_presence = String::new();
        let mut deferred_since = None;
        let mut last_access = None;
        loop {
            if closing.as_ref().is_some_and(|signal| *signal.borrow()) { break; }
            if state.oidc.require_active(&token, &user.id, &user.tenant_id).await.is_err() {
                break;
            }
            let Ok((meta, blobs)) = authorized_head(&state, &user, &id, Role::Viewer).await else { break; };
            if meta.version as u64 != head.artifact().revision {
                let Ok(next) = heads.read(&state,&meta,&blobs).await else { break; };
                head = next;
            }
            let current_revision = head.artifact().revision;
            let presence = match crate::presence::current_page(&state, &user, &meta, head.artifact()).await {
                Ok(page) => page,
                // Another editor committed between the head and policy reads.
                // Publish nothing from the mismatched pair. Recheck membership,
                // permissions and the new head without dropping the SSE cursor.
                Err(AppError::VersionConflict) => {
                    tokio::time::sleep(Duration::from_millis(40)).await;
                    continue;
                }
                Err(_) => break,
            };
            // Permissions can change without a workbook revision. Send just the
            // caller's version stamps, including on reconnect, before other data.
            if let Some(scope @ (version, security, role)) = presence.spreadsheet_access {
                if Some(scope) != last_access {
                    last_access = Some(scope);
                    let notice = serde_json::json!({
                        "artifactId": &id, "protectionVersion": version,
                        "securityVersion": security, "role": role
                    });
                    if let Ok(event) = Event::default().event("spreadsheet-access").json_data(notice) {
                        yield Ok(event);
                    }
                }
            }
            // Delay only revision hints. Keep access, presence and identity
            // checks running even if a busy spreadsheet never goes idle.
            let defer = if presence.restricted && current_revision > revision {
                updates.as_ref().and_then(|u| u.pending_publication(current_revision))
            } else {
                None
            };
            let defer = defer.filter(|_| {
                deferred_since.get_or_insert_with(tokio::time::Instant::now).elapsed()
                    < Duration::from_millis(800)
            });
            if defer.is_none() {
                deferred_since = None;
            }
            if current_revision > revision && defer.is_none() {
                let notice = if presence.restricted {
                    // Restricted users may refresh the filtered snapshot, but must
                    // never receive entity IDs or coordinates of private changes.
                    RevisionNotice { kind: "revision", artifact_id: id.clone(), revision: current_revision, changed_entities: vec![], structure_changed: true }
                } else {
                    let Ok(summary) = db::artifact_change_summary_since(&state.pool, &id, revision, current_revision).await else { break; };
                    RevisionNotice { kind: "revision", artifact_id: id.clone(), revision: summary.revision, changed_entities: summary.changed_entities, structure_changed: summary.structure_changed }
                };
                revision = notice.revision;
                if let Ok(event) = Event::default().event("revision").id(revision.to_string()).json_data(notice) {
                    yield Ok(event);
                }
            }
            if let Ok(encoded) = serde_json::to_string(&presence) {
                if encoded != last_presence {
                    last_presence = encoded.clone();
                    yield Ok(Event::default().event("presence").data(encoded));
                }
            }
            // Keep the periodic recheck for access changes, external commits,
            // long-running write bursts and transient presence. A local batch
            // finishing during the interval can wake this stream sooner.
            let interval = Duration::from_millis(500);
            let interval = deferred_since.map_or(interval, |at| {
                interval.min(Duration::from_millis(800).saturating_sub(at.elapsed()))
            });
            if let Some(updates) = &updates {
                let _ = tokio::time::timeout(interval, updates.newer_than(defer.unwrap_or(current_revision))).await;
            } else {
                tokio::time::sleep(interval).await;
            }
        }
    };
    Ok(Sse::new(output).keep_alive(
        KeepAlive::new()
            .interval(Duration::from_secs(10))
            .text("keep-alive"),
    ))
}

/// `GET /api/artifacts/{id}/events?sinceRevision=&cursor=&limit=`.
pub async fn list(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(query): Query<EventQuery>,
) -> Result<Json<ArtifactEventPage>, AppError> {
    let (_meta, artifact) = load_artifact(&state, &user, &id).await?;
    crate::spreadsheet_protection::require_full_view(&state, &user, &_meta).await?;
    let revision = artifact.revision;
    let limit = query.limit.unwrap_or(DEFAULT_LIMIT);
    if !(1..=MAX_LIMIT).contains(&limit) {
        return Err(AppError::BadRequest(format!(
            "events limit 必须在 1 到 {MAX_LIMIT} 之间"
        )));
    }
    if query.cursor.is_some() && query.since_revision.is_some() {
        return Err(AppError::BadRequest(
            "events cursor 不能与 sinceRevision 同时使用".into(),
        ));
    }
    let cursor = query.cursor.as_deref().map(parse_cursor).transpose()?;
    let since_revision = query.since_revision.unwrap_or(0);
    // `sinceRevision` is exclusive. A cursor advances within a revision by
    // event id, so use a high sentinel when starting without an explicit cursor.
    let cursor = match cursor {
        Some(cursor) => Some(cursor),
        None => Some((
            i64::try_from(since_revision)
                .map_err(|_| AppError::BadRequest("sinceRevision 超出范围".into()))?,
            "\u{10ffff}",
        )),
    };
    let mut records = db::list_artifact_events(
        &state.pool,
        &id,
        i64::try_from(since_revision)
            .map_err(|_| AppError::BadRequest("sinceRevision 超出范围".into()))?,
        cursor,
        limit.saturating_add(1),
    )
    .await?;
    let has_more = records.len() > limit as usize;
    if has_more {
        records.truncate(limit as usize);
    }
    let next_cursor = has_more
        .then(|| {
            records
                .last()
                .map(|record| format!("{}:{}", record.revision, record.event_id))
        })
        .flatten();
    let events = records
        .into_iter()
        .map(|record| PublicArtifactEvent {
            event_id: record.event_id,
            artifact_id: record.artifact_id,
            transaction_id: record.transaction_id,
            revision: u64::try_from(record.revision).unwrap_or_default(),
            type_id: record.event.type_id,
            payload: record.event.payload,
        })
        .collect();
    Ok(Json(ArtifactEventPage {
        artifact_id: id,
        revision,
        events,
        next_cursor,
    }))
}

fn parse_cursor(value: &str) -> Result<(i64, &str), AppError> {
    let (revision, event_id) = value
        .split_once(':')
        .ok_or_else(|| AppError::BadRequest("events cursor 无效".into()))?;
    if event_id.is_empty() {
        return Err(AppError::BadRequest("events cursor 无效".into()));
    }
    let revision = revision
        .parse::<i64>()
        .ok()
        .filter(|revision| *revision >= 0)
        .ok_or_else(|| AppError::BadRequest("events cursor 无效".into()))?;
    Ok((revision, event_id))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cursor_keeps_event_id_after_revision() {
        assert_eq!(parse_cursor("4:tx-1:4:0").unwrap(), (4, "tx-1:4:0"));
        assert!(parse_cursor("bad").is_err());
        assert!(parse_cursor("-1:event").is_err());
    }

    #[test]
    fn transaction_event_identity_is_stable_and_artifact_scoped() {
        let first = transaction_event_id("artifact-a", "same-tx", 2, "0");
        assert_eq!(first, transaction_event_id("artifact-a", "same-tx", 2, "0"));
        assert_ne!(first, transaction_event_id("artifact-b", "same-tx", 2, "0"));
        assert_ne!(
            transaction_event_id("a:b", "c", 2, "0"),
            transaction_event_id("a", "b:c", 2, "0")
        );
        assert_ne!(
            first,
            transaction_event_id("artifact-a", "same-tx", 2, "history")
        );
    }
}
