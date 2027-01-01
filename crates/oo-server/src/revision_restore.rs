//! A restore is a system import of an existing immutable revision. Only this
//! operation has no engine commands to replay, so undo/redo of a restore reads
//! its registered before/after revisions. Ordinary edits stay in each engine.
use axum::http::HeaderMap;
use oo_protocol::{
    ArtifactCommandEnvelope, CommitResult, DomainEventRecord, Invalidation,
    CURRENT_PROTOCOL_VERSION,
};

use crate::artifact_routes::{artifact_for, authorize, Role};
use crate::auth::CurrentUser;
use crate::db::{self, ArtifactMeta};
use crate::document_support::{artifact_snapshot_key, load_snapshot, TransactionCommit};
use crate::error::AppError;
use crate::{request_context, transaction_kernel, AppState};

pub async fn restore(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    version: i64,
    headers: &HeaderMap,
) -> Result<TransactionCommit, AppError> {
    let transaction_id = request_context::transaction_id(headers)?;
    let expected = request_context::if_match(headers)?;
    let _guard = state.write_lock.lock().await?;
    let current = authorize(state, user, id, Role::Owner).await?;
    if let Some(replay) = transaction_kernel::replay_if_committed(
        state,
        user,
        &current,
        transaction_kernel::Replay::Restore(&transaction_id),
        |_, structure_changed| Invalidation {
            structure_changed,
            ..Default::default()
        },
    )
    .await?
    {
        return Ok(replay);
    }
    transaction_kernel::require_current_revision(state, &current, id, expected).await?;
    if version <= 0 {
        return Err(AppError::BadRequest("版本号必须为正数".into()));
    }
    if version == current.version {
        return response(state, current, &transaction_id, vec![]).await;
    }
    if crate::spreadsheet_protection::restrictions(state, user, &current)
        .await?
        .has_private()
    {
        return Err(AppError::Forbidden);
    }
    if current.kind == db::ArtifactKind::Document {
        crate::document_protection::read(state, id)
            .await?
            .require_unprotected()?;
    }
    commit(state, user, current, version, &transaction_id, None).await
}

/// The calling engine has validated its history command and holds the write lock.
pub async fn apply_history(
    state: &AppState,
    user: &CurrentUser,
    transaction: &ArtifactCommandEnvelope,
    entry: &db::ArtifactHistoryRecord,
    source: &db::ArtifactTransactionRecord,
    redo: bool,
) -> Result<TransactionCommit, AppError> {
    let current = authorize(state, user, &transaction.artifact_id, Role::Editor).await?;
    let target = if redo {
        source.version
    } else {
        source.base_version
    };
    commit(
        state,
        user,
        current,
        target,
        &transaction.transaction_id,
        Some((transaction, entry, redo)),
    )
    .await
}

async fn commit(
    state: &AppState,
    user: &CurrentUser,
    current: ArtifactMeta,
    target: i64,
    tx_id: &str,
    history: Option<(&ArtifactCommandEnvelope, &db::ArtifactHistoryRecord, bool)>,
) -> Result<TransactionCommit, AppError> {
    let id = &current.id;
    let payload = load_snapshot(state, user, id, target)
        .await?
        .artifact
        .payload;
    if payload.kind() != current.kind {
        return Err(AppError::Internal("历史版本类型与当前文件不一致".into()));
    }
    let schedule = if let oo_schema::ArtifactPayload::Spreadsheet(model) = &payload {
        let coordinates = crate::spreadsheet_protection::CoordinatePlan::history(
            state,
            id,
            target,
            current.version,
            true,
        )
        .await?;
        crate::collection::check_candidate(state, id, model).await?;
        let oo_schema::ArtifactPayload::Spreadsheet(head) =
            load_snapshot(state, user, id, current.version)
                .await?
                .artifact
                .payload
        else {
            return Err(AppError::VersionConflict);
        };
        crate::smart_reference::capture(&head)
            .check(state, user, id, model)
            .await?;
        let smart = crate::smart_automation::Plan::prepare(
            state,
            id,
            &user.id,
            &crate::smart_automation::capture(&head),
            model,
            false,
        )
        .await?;
        Some(db::SheetSchedule { smart, coordinates })
    } else {
        None
    };
    if let oo_schema::ArtifactPayload::Presentation(deck) = &payload {
        crate::presentation_locks::check_candidate(state, user, &current, deck).await?;
    }
    let next = current
        .version
        .checked_add(1)
        .ok_or_else(|| AppError::Internal("版本溢出".into()))?;
    let artifact = artifact_for(id, next as u64, payload)?;
    let refs = artifact.payload.asset_references();
    let key = artifact_snapshot_key(id, next);
    let bytes = serde_json::to_vec(&artifact).map_err(|e| AppError::Internal(e.to_string()))?;
    let namespace = db::artifact_kind_str(current.kind);
    let (event, mut payload) = match history {
        Some((_, entry, redo)) => (
            "historyApplied",
            serde_json::json!({
                "action": if redo { "redo" } else { "undo" }, "historyId": entry.history_id
            }),
        ),
        None => (
            "artifactRestored",
            serde_json::json!({"sourceRevision": target}),
        ),
    };
    payload["artifactId"] = id.clone().into();
    if current.kind == db::ArtifactKind::Document {
        payload["documentId"] = id.clone().into();
    }
    payload["revision"] = next.into();
    payload["actorId"] = user.id.clone().into();
    let events = vec![DomainEventRecord {
        event_id: crate::events::transaction_event_id(id, tx_id, next as u64, "0"),
        type_id: format!("{namespace}.{event}"),
        payload,
    }];
    let meta = if let Some((transaction, entry, redo)) = history {
        let commands = serde_json::to_string(&transaction.commands)
            .map_err(|e| AppError::Internal(e.to_string()))?;
        let digest = crate::store::put_verified(state.store.as_ref(), &key, &bytes).await?;
        transaction_kernel::commit_history_with_schedule(
            state,
            digest,
            db::ArtifactHistoryCommit {
                id,
                expected_version: current.version,
                snapshot_key: &key,
                transaction_id: tx_id,
                author_id: &user.id,
                client_actor_id: &transaction.actor_id,
                changed_entities: &[],
                structure_changed: true,
                origin: if redo { "redo" } else { "undo" },
                commands_json: &commands,
                history_id: entry.history_id,
                expected_undone: redo,
                next_undone: !redo,
                events: &events,
            },
            &refs,
            schedule,
        )
        .await?
    } else {
        let blobs = db::get_artifact_blob_keys(&state.pool, id)
            .await?
            .ok_or_else(|| AppError::NotFound("当前文件不存在".into()))?;
        let digest = crate::store::put_verified(state.store.as_ref(), &key, &bytes).await?;
        transaction_kernel::commit_with_metadata(
            state,
            digest,
            db::ArtifactTransactionCommit {
                id,
                expected_version: current.version,
                snapshot_key: &key,
                transaction_id: tx_id,
                author_id: &user.id,
                client_actor_id: &user.id,
                changed_entities: &[],
                structure_changed: true,
                origin: "import",
                commands_json: "[]",
                before_snapshot_key: &blobs.snapshot_key,
                events: &events,
            },
            &refs,
            schedule.map(|schedule| db::SheetUpdate {
                notice: None,
                metadata: None,
                schedule,
            }),
            None,
        )
        .await?
    };
    response(state, meta, tx_id, events).await
}

async fn response(
    state: &AppState,
    document: ArtifactMeta,
    tx_id: &str,
    events: Vec<DomainEventRecord>,
) -> Result<TransactionCommit, AppError> {
    let (can_undo, can_redo) = db::artifact_history_state(&state.pool, &document.id).await?;
    Ok(TransactionCommit {
        result: CommitResult {
            protocol_version: CURRENT_PROTOCOL_VERSION,
            artifact_id: document.id.clone(),
            transaction_id: tx_id.into(),
            revision: document.version as u64,
            invalidation: Invalidation {
                structure_changed: !events.is_empty(),
                ..Default::default()
            },
            mutations: vec![],
            events,
        },
        document,
        can_undo,
        can_redo,
    })
}
