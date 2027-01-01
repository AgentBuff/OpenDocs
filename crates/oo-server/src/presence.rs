//! Ephemeral collaboration presence for Artifact editors.
//!
//! Presence deliberately lives outside the Artifact transaction/snapshot path:
//! it is a short-lived view projection, not Deck state, a domain event, or an
//! audit record.  A process restart therefore clears it by design.

use std::collections::{HashMap, HashSet};
use std::time::{Duration, Instant};

use axum::extract::{Path, State};
use axum::http::StatusCode;
use axum::Json;
use serde::{Deserialize, Serialize};

use oo_schema::{ArtifactPayload, BlockData, DocumentModel, RichText};

use crate::artifact_routes::{
    authorize, authorized_head, effective_role, LiveHead, LiveHeads, Role,
};
use crate::auth::CurrentUser;
use crate::db::ArtifactKind;
use crate::error::AppError;
use crate::spreadsheet_protection::restrictions;
use crate::AppState;

const PRESENCE_TTL: Duration = Duration::from_secs(30);
const MAX_SELECTED_NODES: usize = 100;
const MAX_IDENTIFIER_BYTES: usize = 128;

#[derive(Debug, Clone, Default)]
pub struct PresenceStore {
    pub(crate) slide_locks: crate::presentation_locks::SlideLocks,
    entries: HashMap<String, HashMap<String, PresenceEntry>>,
    last_sweep: Option<Instant>,
}

#[derive(Debug, Clone)]
struct PresenceEntry {
    participant: ArtifactPresenceParticipant,
    updated_at: Instant,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ArtifactPresenceUpdate {
    /// Required for Document presence so a delayed cursor update cannot be
    /// attached to a different revision accidentally.
    pub revision: Option<u64>,
    pub slide_id: Option<String>,
    #[serde(default)]
    pub selected_node_ids: Vec<String>,
    pub cursor: Option<PresentationPresenceCursor>,
    pub block_id: Option<String>,
    pub selection: Option<DocumentPresenceSelection>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grid: Option<SpreadsheetPresenceSelection>,
}

#[derive(Debug, Clone, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SpreadsheetPresenceSelection {
    pub sheet_id: String,
    pub start_row: u32,
    pub start_column: u32,
    pub end_row: u32,
    pub end_column: u32,
    pub editing: bool,
}

impl SpreadsheetPresenceSelection {
    fn range(&self) -> oo_schema::GridRange {
        oo_schema::GridRange {
            start_row: self.start_row,
            start_column: self.start_column,
            end_row: self.end_row,
            end_column: self.end_column,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentPresencePoint {
    pub block_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub row_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_id: Option<String>,
    pub offset: usize,
}

#[derive(Debug, Clone, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentPresenceSelection {
    pub anchor: DocumentPresencePoint,
    pub focus: DocumentPresencePoint,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PresentationPresenceCursor {
    /// Coordinates in the canonical slide coordinate space, not screen pixels.
    pub x: f64,
    pub y: f64,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactPresenceParticipant {
    pub session_id: String,
    #[serde(skip)]
    scope: Option<(i64, Role)>,
    pub actor_id: String,
    pub display_name: String,
    pub slide_id: Option<String>,
    pub selected_node_ids: Vec<String>,
    pub cursor: Option<PresentationPresenceCursor>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub revision: Option<u64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub block_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub selection: Option<DocumentPresenceSelection>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grid: Option<SpreadsheetPresenceSelection>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactPresencePage {
    pub artifact_id: String,
    pub participants: Vec<ArtifactPresenceParticipant>,
    #[serde(skip)]
    pub(crate) restricted: bool,
    #[serde(skip)]
    pub(crate) spreadsheet_access: Option<(i64, i64, Role)>,
    pub ttl_ms: u64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub slide_locks: Option<Vec<crate::presentation_locks::LockView>>,
}

/// `PUT /api/artifacts/{id}/presence/{sessionId}` updates one in-memory
/// participant projection. Revisions guard coordinates and never advance here.
pub async fn put(
    State(state): State<AppState>,
    axum::Extension(heads): axum::Extension<LiveHeads>,
    user: CurrentUser,
    Path((id, session_id)): Path<(String, String)>,
    Json(update): Json<ArtifactPresenceUpdate>,
) -> Result<StatusCode, AppError> {
    validate_session_id(&session_id)?;
    let (meta, head) = load_presence_artifact(&state, &user, &id, &heads, Some(&update)).await?;
    let artifact = head.artifact();
    validate_update(artifact, &update)?;
    let scope = if let ArtifactPayload::Spreadsheet(model) = &artifact.payload {
        let policy = restrictions(&state, &user, &meta)
            .await?
            .include_merges(model);
        let role = effective_role(&state, &user, &meta).await?;
        if let Some(grid) = &update.grid {
            if !policy.can_view_range(&grid.sheet_id, grid.range())
                || grid.editing
                    && (role == Role::Viewer
                        || !policy.can_edit_range(&grid.sheet_id, grid.range()))
            {
                return Err(AppError::Forbidden);
            }
        }
        Some((policy.version(), role))
    } else {
        None
    };

    let participant = ArtifactPresenceParticipant {
        session_id: session_id.clone(),
        scope,
        grid: update.grid,
        actor_id: user.id,
        display_name: user.display_name,
        slide_id: update.slide_id,
        selected_node_ids: update.selected_node_ids,
        cursor: update.cursor,
        revision: update.revision,
        block_id: update.block_id,
        selection: update.selection,
    };
    let mut store = state.presence.lock().await;
    purge_artifact(&mut store, &id);
    let sessions = store.entries.entry(id).or_default();
    if sessions
        .get(&session_id)
        .is_some_and(|old| old.participant.actor_id != participant.actor_id)
    {
        return Err(AppError::Forbidden);
    }
    sessions.insert(
        session_id,
        PresenceEntry {
            participant,
            updated_at: Instant::now(),
        },
    );
    Ok(StatusCode::NO_CONTENT)
}

/// Explicit departure. An interrupted tab still expires by TTL.
pub async fn leave(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, session_id)): Path<(String, String)>,
) -> Result<StatusCode, AppError> {
    validate_session_id(&session_id)?;
    authorize(&state, &user, &id, Role::Viewer).await?;
    let mut store = state.presence.lock().await;
    if let Some(sessions) = store.entries.get_mut(&id) {
        if sessions
            .get(&session_id)
            .is_some_and(|entry| entry.participant.actor_id != user.id)
        {
            return Err(AppError::Forbidden);
        }
        sessions.remove(&session_id);
    }
    purge_artifact(&mut store, &id);
    Ok(StatusCode::NO_CONTENT)
}

/// `GET /api/artifacts/{id}/presence` returns only live in-memory projections.
pub async fn list(
    State(state): State<AppState>,
    axum::Extension(heads): axum::Extension<LiveHeads>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<impl axum::response::IntoResponse, AppError> {
    Ok((
        [(axum::http::header::CACHE_CONTROL, "private, no-store")],
        Json(page(&state, &user, &id, &heads).await?),
    ))
}

pub(crate) async fn page(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    heads: &LiveHeads,
) -> Result<ArtifactPresencePage, AppError> {
    let (meta, head) = load_presence_artifact(state, user, id, heads, None).await?;
    current_page(state, user, &meta, head.artifact()).await
}

pub(crate) async fn current_page(
    state: &AppState,
    user: &CurrentUser,
    meta: &crate::db::ArtifactMeta,
    artifact: &oo_schema::ArtifactEnvelope,
) -> Result<ArtifactPresencePage, AppError> {
    let id = meta.id.as_str();
    let slide_locks = if let ArtifactPayload::Presentation(deck) = &artifact.payload {
        Some(crate::presentation_locks::views(state, meta, user, deck).await?)
    } else {
        None
    };
    let mut store = state.presence.lock().await;
    purge_artifact(&mut store, id);
    if let Some(entries) = store.entries.get_mut(id) {
        entries.retain(|_, entry| {
            entry
                .participant
                .revision
                .is_some_and(|r| r > artifact.revision)
                || participant_is_live(artifact, &entry.participant)
        });
    }
    let mut participants = store
        .entries
        .get(id)
        .map(|entries| {
            entries
                .values()
                .filter(|entry| {
                    entry
                        .participant
                        .revision
                        .is_none_or(|r| r <= artifact.revision)
                })
                .map(|entry| entry.participant.clone())
                .collect::<Vec<_>>()
        })
        .unwrap_or_default();
    drop(store);
    let mut restricted = false;
    let mut spreadsheet_access = None;
    if let ArtifactPayload::Spreadsheet(model) = &artifact.payload {
        // SSE can outlive a grant, a protection change or a transfer. Resolve
        // authorization on every delivery, even at the same workbook revision.
        let policy = restrictions(state, user, meta).await?.include_merges(model);
        restricted = policy.hidden();
        spreadsheet_access = policy.access_scope();
        participants.retain(|p| {
            // A private workbook must not advertise the identities of other respondents.
            (user.id == meta.owner_id || !policy.has_private() || p.actor_id == user.id)
                && p.scope
                    .is_some_and(|(version, _)| version == policy.version())
                && p.grid
                    .as_ref()
                    .is_none_or(|g| policy.can_view_range(&g.sheet_id, g.range()))
        });
        let peers: HashSet<_> = participants
            .iter()
            .map(|p| &p.actor_id)
            .filter(|actor| **actor != meta.owner_id)
            .collect();
        let roles: HashMap<String, String> = if peers.is_empty() {
            HashMap::new()
        } else {
            sqlx::query_as::<_, (String, String)>(
                "SELECT user_id,role FROM artifact_effective_collaborators WHERE artifact_id=? AND user_id IN (SELECT value FROM json_each(?))"
            ).bind(id).bind(serde_json::json!(peers).to_string()).fetch_all(&state.pool).await?
             .into_iter().collect()
        };
        participants.retain(|p| {
            let role = if p.actor_id == meta.owner_id {
                Role::Owner
            } else {
                match roles.get(&p.actor_id).map(String::as_str) {
                    Some("editor") => Role::Editor,
                    Some("viewer") => Role::Viewer,
                    _ => return false,
                }
            };
            p.scope == Some((policy.version(), role))
        });
    }
    participants.sort_by(|left, right| left.session_id.cmp(&right.session_id));
    Ok(ArtifactPresencePage {
        restricted,
        spreadsheet_access,
        slide_locks,
        artifact_id: id.to_string(),
        participants,
        ttl_ms: PRESENCE_TTL.as_millis() as u64,
    })
}

fn purge_artifact(store: &mut PresenceStore, artifact_id: &str) {
    // Abandoned documents may never be polled again. Sweep those as well,
    // amortized across all requests, without a separate background task.
    if store
        .last_sweep
        .is_none_or(|last| last.elapsed() >= PRESENCE_TTL)
    {
        store.last_sweep = Some(Instant::now());
        store.entries.retain(|_, entries| {
            entries.retain(|_, entry| entry.updated_at.elapsed() < PRESENCE_TTL);
            !entries.is_empty()
        });
        return;
    }
    let Some(entries) = store.entries.get_mut(artifact_id) else {
        return;
    };
    entries.retain(|_, entry| entry.updated_at.elapsed() < PRESENCE_TTL);
    if entries.is_empty() {
        store.entries.remove(artifact_id);
    }
}

async fn load_presence_artifact(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    heads: &LiveHeads,
    update: Option<&ArtifactPresenceUpdate>,
) -> Result<(crate::db::ArtifactMeta, LiveHead), AppError> {
    let (meta, blobs) = authorized_head(state, user, id, Role::Viewer).await?;
    // Selection updates are revision-bound. Discard obsolete coordinates
    // before decoding a large grid. Accepted updates still check all geometry.
    if meta.kind == ArtifactKind::Spreadsheet
        && update.is_some_and(|u| u.revision != u64::try_from(meta.version).ok())
    {
        return Err(AppError::VersionConflict);
    }
    if !matches!(
        meta.kind,
        ArtifactKind::Document
            | ArtifactKind::Presentation
            | ArtifactKind::Mindmap
            | ArtifactKind::Spreadsheet
    ) {
        return Err(AppError::UnsupportedArtifact(meta.kind));
    }
    let head = heads.read(state, &meta, &blobs).await?;
    Ok((meta, head))
}

pub(crate) fn validate_session_id(value: &str) -> Result<(), AppError> {
    if value.is_empty()
        || value.len() > MAX_IDENTIFIER_BYTES
        || !value
            .bytes()
            .all(|byte| byte.is_ascii_alphanumeric() || byte == b'-' || byte == b'_')
    {
        return Err(AppError::BadRequest("presence sessionId 非法".into()));
    }
    Ok(())
}

fn validate_update(
    artifact: &oo_schema::ArtifactEnvelope,
    update: &ArtifactPresenceUpdate,
) -> Result<(), AppError> {
    if update
        .slide_id
        .as_deref()
        .is_some_and(|value| value.is_empty() || value.len() > MAX_IDENTIFIER_BYTES)
    {
        return Err(AppError::BadRequest("presence slideId 非法".into()));
    }
    if update.selected_node_ids.len() > MAX_SELECTED_NODES
        || update
            .selected_node_ids
            .iter()
            .any(|value| value.is_empty() || value.len() > MAX_IDENTIFIER_BYTES)
    {
        return Err(AppError::BadRequest("presence selectedNodeIds 非法".into()));
    }
    if update
        .selected_node_ids
        .iter()
        .collect::<HashSet<_>>()
        .len()
        != update.selected_node_ids.len()
    {
        return Err(AppError::BadRequest(
            "presence selectedNodeIds 不能重复".into(),
        ));
    }
    if let Some(cursor) = &update.cursor {
        if !cursor.x.is_finite() || !cursor.y.is_finite() {
            return Err(AppError::BadRequest(
                "presence cursor 必须是有限数值".into(),
            ));
        }
    }
    if update.grid.is_some() && !matches!(artifact.payload, ArtifactPayload::Spreadsheet(_)) {
        return Err(AppError::BadRequest("仅电子表格支持网格选区".into()));
    }
    match &artifact.payload {
        ArtifactPayload::Spreadsheet(model) => {
            if update.revision != Some(artifact.revision) {
                return Err(AppError::VersionConflict);
            }
            if update.slide_id.is_some()
                || !update.selected_node_ids.is_empty()
                || update.cursor.is_some()
                || update.block_id.is_some()
                || update.selection.is_some()
            {
                return Err(AppError::BadRequest("电子表格仅支持网格选区".into()));
            }
            if let Some(g) = &update.grid {
                if g.start_row > g.end_row
                    || g.start_column > g.end_column
                    || g.end_row >= 1_048_576
                    || g.end_column >= 16_384
                    || !model.sheets.iter().any(|sheet| sheet.id == g.sheet_id)
                {
                    return Err(AppError::BadRequest("工作表或选区无效".into()));
                }
            }
        }
        ArtifactPayload::Document(document) => {
            if update.slide_id.is_some()
                || !update.selected_node_ids.is_empty()
                || update.cursor.is_some()
            {
                return Err(AppError::BadRequest(
                    "Document presence 不能包含 scene 字段".into(),
                ));
            }
            if update.revision != Some(artifact.revision) {
                return Err(AppError::VersionConflict);
            }
            if let Some(block_id) = &update.block_id {
                validate_identifier(block_id, "blockId")?;
                if !document.blocks.iter().any(|block| block.id == *block_id) {
                    return Err(AppError::BadRequest(
                        "Document presence blockId 已失效".into(),
                    ));
                }
            }
            if let Some(selection) = &update.selection {
                validate_document_point(document, &selection.anchor)?;
                validate_document_point(document, &selection.focus)?;
            }
        }
        _ => {
            if update.revision.is_some() || update.block_id.is_some() || update.selection.is_some()
            {
                return Err(AppError::BadRequest(
                    "Scene presence 不能包含 Document 字段".into(),
                ));
            }
        }
    }
    Ok(())
}

fn participant_is_live(
    artifact: &oo_schema::ArtifactEnvelope,
    participant: &ArtifactPresenceParticipant,
) -> bool {
    match &artifact.payload {
        ArtifactPayload::Document(document) => {
            participant.revision == Some(artifact.revision)
                && participant.block_id.as_ref().is_none_or(|block_id| {
                    document.blocks.iter().any(|block| block.id == *block_id)
                })
                && participant.selection.as_ref().is_none_or(|selection| {
                    validate_document_point(document, &selection.anchor).is_ok()
                        && validate_document_point(document, &selection.focus).is_ok()
                })
        }
        ArtifactPayload::Spreadsheet(_) => participant.revision == Some(artifact.revision),
        _ => true,
    }
}

fn validate_document_point(
    document: &DocumentModel,
    point: &DocumentPresencePoint,
) -> Result<(), AppError> {
    validate_identifier(&point.block_id, "selection.blockId")?;
    let block = document
        .blocks
        .iter()
        .find(|block| block.id == point.block_id)
        .ok_or_else(|| AppError::BadRequest("Document presence selection 已失效".into()))?;
    let rich_text: &RichText = match (&point.row_id, &point.cell_id) {
        (None, None) => block
            .content
            .as_ref()
            .ok_or_else(|| AppError::BadRequest("Document presence 目标没有文本".into()))?,
        (Some(row_id), Some(cell_id)) => match &block.data {
            BlockData::Table(table) => table
                .rows
                .iter()
                .find(|row| row.id == *row_id)
                .and_then(|row| row.cells.iter().find(|cell| cell.id == *cell_id))
                .map(|cell| &cell.content)
                .ok_or_else(|| AppError::BadRequest("Document presence cell 已失效".into()))?,
            _ => {
                return Err(AppError::BadRequest(
                    "Document presence 目标不是表格".into(),
                ))
            }
        },
        _ => {
            return Err(AppError::BadRequest(
                "Document presence rowId 与 cellId 必须同时提供".into(),
            ))
        }
    };
    if point.offset > rich_text.text.chars().count() {
        return Err(AppError::BadRequest(
            "Document presence selection 越界".into(),
        ));
    }
    Ok(())
}

fn validate_identifier(value: &str, field: &str) -> Result<(), AppError> {
    if value.is_empty() || value.len() > MAX_IDENTIFIER_BYTES {
        return Err(AppError::BadRequest(format!("presence {field} 非法")));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn presence_expires_even_when_the_original_document_is_abandoned() {
        let mut store = PresenceStore::default();
        let mut entry = PresenceEntry {
            participant: ArtifactPresenceParticipant {
                session_id: "tab".into(),
                scope: None,
                actor_id: "alice".into(),
                display_name: "Alice".into(),
                slide_id: None,
                selected_node_ids: vec![],
                cursor: None,
                revision: Some(1),
                block_id: None,
                selection: None,
                grid: None,
            },
            updated_at: Instant::now(),
        };
        store
            .entries
            .entry("active".into())
            .or_default()
            .insert("tab".into(), entry.clone());
        entry.updated_at -= PRESENCE_TTL;
        store
            .entries
            .entry("closed".into())
            .or_default()
            .insert("tab".into(), entry);
        purge_artifact(&mut store, "active");
        assert!(store.entries.contains_key("active"));
        assert!(!store.entries.contains_key("closed"));
    }

    #[test]
    fn rejects_duplicate_selection() {
        let update = ArtifactPresenceUpdate {
            grid: None,
            revision: None,
            slide_id: Some("slide-1".into()),
            selected_node_ids: vec!["node-1".into(), "node-1".into()],
            cursor: None,
            block_id: None,
            selection: None,
        };
        let artifact = oo_schema::ArtifactEnvelope::new(
            "deck",
            ArtifactPayload::Presentation(Default::default()),
        );
        assert!(validate_update(&artifact, &update).is_err());
    }

    #[test]
    fn document_presence_requires_current_revision_and_valid_scalar_point() {
        let artifact = oo_schema::ArtifactEnvelope::new(
            "doc",
            ArtifactPayload::Document(DocumentModel::empty()),
        );
        let update = ArtifactPresenceUpdate {
            grid: None,
            revision: Some(0),
            slide_id: None,
            selected_node_ids: Vec::new(),
            cursor: None,
            block_id: Some("block-1".into()),
            selection: Some(DocumentPresenceSelection {
                anchor: DocumentPresencePoint {
                    block_id: "block-1".into(),
                    row_id: None,
                    cell_id: None,
                    offset: 0,
                },
                focus: DocumentPresencePoint {
                    block_id: "block-1".into(),
                    row_id: None,
                    cell_id: None,
                    offset: 0,
                },
            }),
        };
        assert!(validate_update(&artifact, &update).is_ok());
    }
}
