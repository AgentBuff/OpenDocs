//! Presentation editing leases are transient presence, never deck content.
//! Acquisitions and candidate checks run under the same write lock as commits.
use axum::{
    extract::{Path, State},
    http::StatusCode,
    Json,
};
use oo_schema::{presentation_v5::Deck, ArtifactPayload};
use serde::{Deserialize, Serialize};
use std::{
    collections::{HashMap, HashSet},
    time::{Duration, Instant},
};

use crate::{
    artifact_routes::{authorize, effective_role, load_canonical_artifact, Role},
    auth::CurrentUser,
    db::{ArtifactKind, ArtifactMeta},
    error::AppError,
    AppState,
};

const TTL: Duration = Duration::from_secs(15);

#[derive(Clone, Debug)]
struct Lease {
    holder: CurrentUser,
    slide_id: String,
    renewed: Instant,
}

#[derive(Default, Debug, Clone)]
pub(crate) struct SlideLocks(HashMap<String, HashMap<String, Lease>>);

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EditSlide {
    slide_id: String,
}

#[derive(Clone, Serialize, Debug)]
#[serde(rename_all = "camelCase")]
pub struct LockView {
    slide_id: String,
    actor_id: String,
    display_name: String,
    mine: bool,
}

impl SlideLocks {
    fn purge(&mut self) {
        self.0.retain(|_, sessions| {
            sessions.retain(|_, lease| lease.renewed.elapsed() < TTL);
            !sessions.is_empty()
        });
    }

    fn claim(
        &mut self,
        id: String,
        session: String,
        holder: CurrentUser,
        slide_id: String,
    ) -> Result<(), AppError> {
        self.purge();
        let sessions = self.0.entry(id).or_default();
        if sessions.iter().any(|(key, lease)| {
            lease.holder.id != holder.id && (key == &session || lease.slide_id == slide_id)
        }) {
            return Err(AppError::SlideLocked);
        }
        sessions.insert(
            session,
            Lease {
                holder,
                slide_id,
                renewed: Instant::now(),
            },
        );
        Ok(())
    }
}

// A revoked editor must not keep another account from editing until timeout.
// Never wait for database I/O while holding the presence mutex.
async fn active(state: &AppState, meta: &ArtifactMeta) -> Result<Vec<Lease>, AppError> {
    let leases = {
        let mut store = state.presence.lock().await;
        store.slide_locks.purge();
        store
            .slide_locks
            .0
            .get(&meta.id)
            .cloned()
            .unwrap_or_default()
    };
    let mut live = Vec::new();
    for (session, lease) in leases {
        match effective_role(state, &lease.holder, meta).await {
            Ok(Role::Editor | Role::Owner) => live.push(lease),
            Ok(Role::Viewer) | Err(AppError::Forbidden) => {
                let mut store = state.presence.lock().await;
                if let Some(entries) = store.slide_locks.0.get_mut(&meta.id) {
                    if entries
                        .get(&session)
                        .is_some_and(|v| v.renewed == lease.renewed)
                    {
                        entries.remove(&session);
                    }
                }
            }
            Err(error) => return Err(error),
        }
    }
    Ok(live)
}

pub(crate) async fn views(
    state: &AppState,
    meta: &ArtifactMeta,
    user: &CurrentUser,
    deck: &Deck,
) -> Result<Vec<LockView>, AppError> {
    let mut views = Vec::new();
    for lease in active(state, meta).await? {
        if deck.slides.iter().any(|s| s.id == lease.slide_id) {
            views.push(LockView {
                mine: lease.holder.id == user.id,
                slide_id: lease.slide_id,
                actor_id: lease.holder.id,
                display_name: lease.holder.display_name,
            });
        }
    }
    views.sort_by(|a, b| a.slide_id.cmp(&b.slide_id));
    views.dedup_by(|a, b| a.slide_id == b.slide_id);
    Ok(views)
}

pub async fn acquire(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, session)): Path<(String, String)>,
    Json(EditSlide { slide_id }): Json<EditSlide>,
) -> Result<StatusCode, AppError> {
    crate::presence::validate_session_id(&session)?;
    let _guard = state.write_lock.lock().await?;
    let meta = authorize(&state, &user, &id, Role::Editor).await?;
    if meta.kind != ArtifactKind::Presentation {
        return Err(AppError::BadRequest("仅演示文稿支持页面锁定".into()));
    }
    let (_, artifact) = load_canonical_artifact(&state, &user, &id).await?;
    if !matches!(artifact.payload, ArtifactPayload::Presentation(deck) if deck.slides.iter().any(|s| s.id == slide_id))
    {
        return Err(AppError::BadRequest("幻灯片不存在".into()));
    }
    active(&state, &meta).await?;
    state
        .presence
        .lock()
        .await
        .slide_locks
        .claim(id, session, user, slide_id)?;
    Ok(StatusCode::NO_CONTENT)
}

pub async fn release(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, session)): Path<(String, String)>,
) -> Result<StatusCode, AppError> {
    crate::presence::validate_session_id(&session)?;
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Editor).await?;
    let mut store = state.presence.lock().await;
    store.slide_locks.purge();
    if let Some(sessions) = store.slide_locks.0.get_mut(&id) {
        if sessions
            .get(&session)
            .is_some_and(|l| l.holder.id != user.id)
        {
            return Err(AppError::Forbidden);
        }
        sessions.remove(&session);
    }
    Ok(StatusCode::NO_CONTENT)
}

/// Check the actual canonical engine output, including indirect changes made by
/// batch actions, history replay, or restoration. A new asset alone is harmless.
pub(crate) async fn check_candidate(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
    next: &Deck,
) -> Result<(), AppError> {
    let protected: HashSet<_> = active(state, meta)
        .await?
        .into_iter()
        .filter(|lease| lease.holder.id != user.id)
        .map(|lease| lease.slide_id)
        .collect();
    if protected.is_empty() {
        return Ok(());
    }
    let (_, current) = load_canonical_artifact(state, user, &meta.id).await?;
    let ArtifactPayload::Presentation(deck) = current.payload else {
        return Err(AppError::Internal("演示文稿类型错误".into()));
    };
    let global_change = deck.page_spec != next.page_spec
        || deck.theme != next.theme
        || deck.layouts != next.layouts
        || deck.masters != next.masters
        || deck.assets.iter().any(|asset| !next.assets.contains(asset));
    for slide in deck.slides.iter().filter(|s| protected.contains(&s.id)) {
        if global_change || !next.slides.iter().any(|s| s == slide) {
            return Err(AppError::SlideLocked);
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn disconnected_editors_expire_without_presence_traffic() {
        let mut store = SlideLocks::default();
        let claim = |s: &mut SlideLocks, id: &str| {
            s.claim(
                "deck".into(),
                id.into(),
                CurrentUser {
                    id: id.into(),
                    username: id.into(),
                    display_name: id.into(),
                    email: None,
                    tenant_id: "tenant-1".into(),
                    tenant_code: None,
                    tenant_type: None,
                    org_id: None,
                    roles: vec![],
                },
                "p".into(),
            )
        };
        claim(&mut store, "alice").unwrap();
        assert!(matches!(
            claim(&mut store, "bob"),
            Err(AppError::SlideLocked)
        ));
        store
            .0
            .get_mut("deck")
            .unwrap()
            .get_mut("alice")
            .unwrap()
            .renewed -= TTL;
        claim(&mut store, "bob").unwrap();
        assert_eq!(store.0["deck"].len(), 1);
    }
}
