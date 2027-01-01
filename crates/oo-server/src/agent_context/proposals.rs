//! One immutable, user-confirmed edit per redeemed selection.
//! Identity, selection and base revision come
//! from the server's reservation, never from a chat message or a window event.
mod cells;
pub(super) use cells::prepare_sources;
mod text;
mod topic;
use super::*;
use crate::{db, spreadsheet_support, transaction_kernel};
use oo_protocol::{
    ArtifactCommandEnvelope, CommandRecord, TransactionOrigin, CURRENT_PROTOCOL_VERSION,
};
use oo_schema::{ArtifactPayload, SheetVisibility};
use oo_spreadsheet::SpreadsheetCommand;
use serde_json::json;

const REVIEW_TTL: Duration = Duration::from_secs(15 * 60);
#[derive(Clone, Serialize, Deserialize, PartialEq)]
#[serde(untagged)]
pub(crate) enum Edit {
    Cells(cells::Changes),
    Topic(topic::Change),
    Text(text::Change),
}

#[derive(Clone, Serialize, Deserialize)]
enum Target {
    Closed,
    Cells(cells::Selection),
    Topic(String),
    Text(text::Selection),
}

impl Target {
    fn from_selection(p: &Pending) -> Option<Self> {
        let meta = &p.selection.metadata;
        let anchor = meta.get("anchor")?.as_str()?;
        match p.scope.kind.as_str() {
            "sheet" if meta.get("range")?.as_str()? == anchor => {
                cells::Selection::capture(meta, anchor).map(Self::Cells)
            }
            "mindmap" if meta.get("selectedCount")?.as_u64()? == 1 => {
                let node = meta.get("nodeId")?.as_str()?;
                (!node.is_empty() && anchor.strip_prefix("node-") == Some(node))
                    .then(|| Self::Topic(node.into()))
            }
            _ => text::Selection::capture(p, anchor).map(Self::Text),
        }
    }
}

#[derive(Clone, Serialize, Deserialize)]
enum Stage {
    Waiting,
    Pending { edit: Edit, preview: Value },
    Accepted(i64),
    Rejected,
}

#[derive(Clone, Serialize, Deserialize)]
struct Entry {
    tenant: String,
    user: String,
    artifact: String,
    target: Target,
    scope: Scope,
    expires: Deadline,
    tx: String,
    stage: Stage,
}

impl Entry {
    fn mine(&self, user: &CurrentUser) -> bool {
        self.tenant == user.tenant_id && self.user == user.id && self.expires.live()
    }
    fn receipt(&self) -> Json<Value> {
        Json(match self.stage {
            Stage::Waiting => json!({"status":"waiting"}),
            Stage::Pending { .. } => json!({"status":"pending"}),
            Stage::Accepted(revision) => json!({"status":"accepted","revision":revision}),
            Stage::Rejected => json!({"status":"rejected"}),
        })
    }
    async fn check(&self, state: &AppState, user: &CurrentUser) -> Result<(), AppError> {
        let current = scope(state, user, &self.artifact).await?;
        if current.role < Role::Editor {
            return Err(AppError::Forbidden);
        }
        if current != self.scope {
            return Err(AppError::VersionConflict);
        }
        Ok(())
    }
}

// Mutations are serialized by AppState::write_lock, including permission
// checks and the commit. The short map lock is never held across DB I/O.
#[derive(Clone, Default)]
pub(crate) struct Offers(Arc<Mutex<HashMap<String, Entry>>>, Option<Shared>);

impl shared::Slot for Entry {
    fn identity(&self) -> (&str, &str, &str, &str, i64) {
        (
            "review",
            &self.tenant,
            &self.user,
            &self.artifact,
            self.expires.until,
        )
    }
}
impl Offers {
    pub(crate) fn new(shared: Option<Shared>) -> Self {
        Self(Default::default(), shared)
    }
    pub(super) async fn forget(&self, artifact: &str) {
        self.0
            .lock()
            .await
            .retain(|_, entry| entry.artifact != artifact);
    }

    pub(super) async fn reserve(&self, p: &Pending) -> Result<Option<String>, AppError> {
        if p.scope.role < Role::Editor {
            return Ok(None);
        }
        let Some(target) = Target::from_selection(p) else {
            return Ok(None);
        };
        let id = Uuid::new_v4().to_string();
        let entry = Entry {
            tenant: p.tenant.clone(),
            user: p.user.clone(),
            artifact: p.artifact.clone(),
            target,
            scope: p.scope.clone(),
            expires: Deadline::new(REVIEW_TTL),
            tx: format!("studio-{}", Uuid::new_v4()),
            stage: Stage::Waiting,
        };
        if let Some(db) = &self.1 {
            return Ok(db.insert(&id, &entry).await?.then_some(id));
        }
        let mut entries = self.0.lock().await;
        entries.retain(|_, v| v.expires.live());
        if entries.len() >= MAX_PENDING
            || entries
                .values()
                .filter(|v| {
                    v.user == p.user
                        && v.tenant == p.tenant
                        && matches!(v.stage, Stage::Pending { .. } | Stage::Waiting)
                })
                .count()
                >= MAX_PER_USER
        {
            return Ok(None);
        }
        entries.insert(id.clone(), entry);
        let weak = Arc::downgrade(&self.0);
        let key = id.clone();
        tokio::spawn(async move {
            tokio::time::sleep(REVIEW_TTL).await;
            if let Some(map) = weak.upgrade() {
                map.lock().await.remove(&key);
            }
        });
        Ok(Some(id))
    }
    async fn get(&self, id: &str, user: &CurrentUser) -> Result<Entry, AppError> {
        if let Some(db) = &self.1 {
            let entry: Entry = shared::decode(&db.get(id, user).await?)?;
            return entry.mine(user).then_some(entry).ok_or(AppError::Forbidden);
        }
        self.0
            .lock()
            .await
            .get(id)
            .filter(|e| e.mine(user))
            .cloned()
            .ok_or(AppError::Forbidden)
    }
    async fn set(&self, id: &str, e: &mut Entry, stage: Stage) -> Result<Json<Value>, AppError> {
        let closed = matches!(stage, Stage::Accepted(_) | Stage::Rejected);
        if closed {
            e.target = Target::Closed;
        }
        e.stage = stage;
        if let Some(db) = &self.1 {
            db.set(id, e, if closed { "done" } else { "pending" })
                .await?;
        } else if let Some(item) = self.0.lock().await.get_mut(id) {
            *item = e.clone();
        }
        Ok(e.receipt())
    }
    async fn has_pending(&self, id: &str, user: &CurrentUser) -> Result<bool, AppError> {
        if let Some(db) = &self.1 {
            return db.has_pending(id, user).await;
        }
        Ok(self
            .0
            .lock()
            .await
            .values()
            .any(|e| e.mine(user) && e.artifact == id && matches!(e.stage, Stage::Pending { .. })))
    }
    async fn pending(
        &self,
        id: &str,
        user: &CurrentUser,
    ) -> Result<Vec<(String, Entry)>, AppError> {
        if let Some(db) = &self.1 {
            let mut records = Vec::new();
            for (key, bytes) in db.pending(id, user).await? {
                let e: Entry = shared::decode(&bytes)?;
                if e.mine(user) && e.artifact == id {
                    records.push((key, e));
                }
            }
            return Ok(records);
        }
        Ok(self
            .0
            .lock()
            .await
            .iter()
            .filter(|(_, e)| {
                e.mine(user) && e.artifact == id && matches!(e.stage, Stage::Pending { .. })
            })
            .map(|(k, e)| (k.clone(), e.clone()))
            .collect())
    }

    // The Office transaction and the disposable cache are separate commits.
    // Recover an interrupted confirmation from the authoritative receipt.
    async fn reconcile(&self, state: &AppState, key: &str, e: &mut Entry) -> Result<(), AppError> {
        if !matches!(e.stage, Stage::Pending { .. }) {
            return Ok(());
        }
        if let Some(saved) = db::get_artifact_transaction(&state.pool, &e.artifact, &e.tx).await? {
            if saved.author_id != e.user || saved.base_version != e.scope.revision {
                return Err(AppError::VersionConflict);
            }
            let _ = self.set(key, e, Stage::Accepted(saved.version)).await?;
        }
        Ok(())
    }
}

pub(crate) async fn offer(
    State(state): State<AppState>,
    Extension(store): Extension<Offers>,
    Extension(actor): Extension<AuthenticatedActor>,
    Path(key): Path<String>,
    Json(edit): Json<Edit>,
) -> Result<Json<Value>, AppError> {
    let user = principal(&actor)?;
    let _guard = state.write_lock.lock().await?;
    let mut e = store.get(&key, &user).await?;
    e.check(&state, &user).await?;
    match &e.stage {
        Stage::Pending { edit: prev, .. } if prev == &edit => return Ok(e.receipt()),
        Stage::Waiting => (),
        _ => return Err(AppError::VersionConflict),
    }
    let preview = match (&e.target, &edit) {
        (Target::Cells(selection), Edit::Cells(changes)) => {
            selection.preview(&state, &user, &e, changes).await?
        }
        (Target::Topic(node), Edit::Topic(change)) => {
            let (_, snapshot) =
                transaction_kernel::load_target(&state, &user, &e.artifact, ArtifactKind::Mindmap)
                    .await?;
            topic::prepare(&snapshot.payload, node, change)?.0
        }
        (Target::Text(target), Edit::Text(change)) => {
            target.prepare(&state, &user, &e, change).await?.0
        }
        _ => return Err(AppError::BadRequest("修改类型与原选区不符".into())),
    };
    store
        .set(&key, &mut e, Stage::Pending { edit, preview })
        .await
}

pub(crate) async fn status(
    State(state): State<AppState>,
    Extension(store): Extension<Offers>,
    Extension(actor): Extension<AuthenticatedActor>,
    Path(key): Path<String>,
) -> Result<Json<Value>, AppError> {
    let user = principal(&actor)?;
    let _guard = state.write_lock.lock().await?;
    let mut e = store.get(&key, &user).await?;
    authorize(&state, &user, &e.artifact, Role::Viewer).await?;
    store.reconcile(&state, &key, &mut e).await?;
    Ok(e.receipt())
}

pub(crate) async fn list(
    State(state): State<AppState>,
    Extension(store): Extension<Offers>,
    Extension(actor): Extension<AuthenticatedActor>,
    Path(id): Path<String>,
) -> Result<Json<Value>, AppError> {
    let user = principal(&actor)?;
    // Do not queue idle clients behind unrelated artifact writes.
    if !store.has_pending(&id, &user).await? {
        return Ok(Json(json!([])));
    }
    let _guard = state.write_lock.lock().await?;
    let entries = store.pending(&id, &user).await?;
    let mut items = vec![];
    if !entries.is_empty() {
        let current = scope(&state, &user, &id).await?;
        if current.role < Role::Editor {
            return Err(AppError::Forbidden);
        }
        for (key, mut e) in entries {
            if current.revision != e.scope.revision {
                store.reconcile(&state, &key, &mut e).await?;
            }
            if let Stage::Pending { mut preview, .. } = e.stage {
                if e.scope != current {
                    items.push(json!({"id":key,"stale":true}));
                } else {
                    preview["id"] = json!(key);
                    preview["revision"] = json!(current.revision);
                    items.push(preview);
                }
            }
        }
    }
    Ok(Json(json!(items)))
}

pub(crate) async fn decide(
    State(state): State<AppState>,
    Extension(store): Extension<Offers>,
    Extension(actor): Extension<AuthenticatedActor>,
    Path((id, key, action)): Path<(String, String, String)>,
) -> Result<Json<Value>, AppError> {
    let user = principal(&actor)?;
    let _guard = state.write_lock.lock().await?;
    let mut e = store.get(&key, &user).await?;
    if e.artifact != id {
        return Err(AppError::Forbidden);
    }
    authorize(&state, &user, &id, Role::Editor).await?;
    store.reconcile(&state, &key, &mut e).await?;
    let Stage::Pending { edit, preview } = &e.stage else {
        return match (&e.stage, action.as_str()) {
            (Stage::Accepted(_), "accept") | (Stage::Rejected, "reject") => Ok(e.receipt()),
            _ => Err(AppError::VersionConflict),
        };
    };
    if action == "reject" {
        return store.set(&key, &mut e, Stage::Rejected).await;
    }
    if action != "accept" {
        return Err(AppError::BadRequest("未知操作".into()));
    }
    e.check(&state, &user).await?;
    let saved = match (&e.target, edit) {
        (Target::Cells(selection), Edit::Cells(changes)) => {
            selection
                .commit(&state, &user, &e, changes, preview)
                .await?
        }
        (Target::Topic(node), Edit::Topic(change)) => {
            let (_, snapshot) =
                transaction_kernel::load_target(&state, &user, &id, ArtifactKind::Mindmap).await?;
            let (_, commands) = topic::prepare(&snapshot.payload, node, change)?;
            let envelope = envelope(
                &e,
                commands.into_iter().map(|cmd| (cmd.type_id(), json!(cmd))),
            )?;
            crate::mindmap_support::execute(&state, &user, snapshot, envelope).await?
        }
        (Target::Text(target), Edit::Text(change)) => {
            target.commit(&state, &user, &e, change).await?
        }
        _ => return Err(AppError::Forbidden),
    };
    store
        .set(&key, &mut e, Stage::Accepted(saved.result.revision as i64))
        .await
}

fn envelope(
    e: &Entry,
    commands: impl IntoIterator<Item = (&'static str, Value)>,
) -> Result<ArtifactCommandEnvelope, AppError> {
    let envelope = ArtifactCommandEnvelope {
        protocol_version: CURRENT_PROTOCOL_VERSION,
        transaction_id: e.tx.clone(),
        intent_id: e.tx.clone(),
        actor_id: "studio-review".into(),
        artifact_id: e.artifact.clone(),
        base_revision: e.scope.revision as u64,
        origin: TransactionOrigin::Local,
        commands: commands
            .into_iter()
            .enumerate()
            .map(|(index, (kind, payload))| CommandRecord {
                command_id: format!("{}-{index}", e.tx),
                type_id: kind.into(),
                payload,
            })
            .collect(),
    };
    envelope
        .validate()
        .map_err(|err| AppError::BadRequest(err.to_string()))?;
    Ok(envelope)
}
