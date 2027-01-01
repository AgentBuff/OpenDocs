//! Whiteboard transaction adapter.
//!
//! Same narrow-adapter contract as [`crate::mindmap_support`]: typed semantic
//! commands only, immutable snapshots, shared revision/idempotency/outbox
//! guarantees, actor-attributed events. No renderer gestures and no JSON
//! patches; camera state is engine-owned per the Whiteboard model.

use axum::extract::{Path, State};
use axum::http::HeaderMap;
use axum::Json;
use oo_protocol::{
    ArtifactCommandEnvelope, CommandRecord, CommitResult, DomainEventRecord, EntityRef,
    HistoryAction, Invalidation, MutationRecord, TransactionOrigin, WhiteboardHistoryOperation,
    CURRENT_PROTOCOL_VERSION, WHITEBOARD_HISTORY_TYPE_ID,
};
use oo_schema::{ArtifactEnvelope, ArtifactPayload, AssetReferenceSource, WhiteboardModel};
use oo_whiteboard::{
    WhiteboardCommand, WhiteboardCommandBatch, WhiteboardEngine, WhiteboardEngineError,
};

use crate::artifact_routes::{artifact_for, load_artifact};
use crate::auth::CurrentUser;
use crate::db::{self, ArtifactKind};
use crate::document_support::TransactionCommit;
use crate::error::AppError;
use crate::transaction_kernel;
use crate::AppState;

pub async fn submit_transaction(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    body: String,
) -> Result<Json<TransactionCommit>, AppError> {
    let prepared = transaction_kernel::prepare(&headers, &id, &body)?;
    let _write_guard = state.write_lock.lock().await?;
    commit_locked(state.clone(), user, id, prepared).await
}

/// Caller holds the Office write lock across authorization and persistence.
pub(crate) async fn commit_locked(
    state: AppState,
    user: CurrentUser,
    id: String,
    prepared: transaction_kernel::PreparedTransaction,
) -> Result<Json<TransactionCommit>, AppError> {
    let history = whiteboard_history_operation(&prepared.envelope)?;

    let (meta, snapshot) =
        transaction_kernel::load_target(&state, &user, &id, ArtifactKind::Whiteboard).await?;
    if matches!(&snapshot.payload,ArtifactPayload::Whiteboard(board) if board.pdf_pages().is_some())
    {
        return Err(AppError::BadRequest(
            "PDF 原件不可改写，请通过批注接口标注".into(),
        ));
    }
    if let Some(replay) = transaction_kernel::replay_if_committed(
        &state,
        &user,
        &meta,
        transaction_kernel::Replay::Commands(&prepared.envelope),
        invalidation_from_keys,
    )
    .await?
    {
        return Ok(Json(replay));
    }
    transaction_kernel::require_current_revision(&state, &meta, &id, prepared.expected_revision)
        .await?;
    let transaction = prepared.envelope;
    let transaction_id = prepared.transaction_id;
    let expected_version = prepared.expected_version;

    if let Some(history) = history {
        return submit_history_transaction(
            &state,
            &user,
            &id,
            &transaction,
            expected_version,
            &transaction_id,
            history,
        )
        .await;
    }

    let ArtifactPayload::Whiteboard(model) = snapshot.payload else {
        return Err(AppError::Internal(
            "Whiteboard 记录包含非 Whiteboard Artifact".into(),
        ));
    };
    let commands_json = serde_json::to_string(&transaction.commands)
        .map_err(|error| AppError::Internal(format!("事务记录序列化失败：{error}")))?;
    let commands = transaction
        .commands
        .iter()
        .cloned()
        .map(whiteboard_command_from_record)
        .collect::<Result<Vec<_>, _>>()?;
    let mut engine =
        WhiteboardEngine::new(model, transaction.base_revision).map_err(whiteboard_engine_error)?;
    let change_set = engine
        .execute(WhiteboardCommandBatch {
            base_revision: transaction.base_revision,
            commands,
        })
        .map_err(whiteboard_engine_error)?;
    if engine.model().pdf_pages().is_some() {
        return Err(AppError::BadRequest("PDF 只能通过文件导入创建".into()));
    }
    let revision = change_set.revision;

    let artifact = artifact_for(
        &id,
        revision,
        ArtifactPayload::Whiteboard(engine.model().clone()),
    )?;
    let bytes = serde_json::to_vec(&artifact)
        .map_err(|error| AppError::Internal(format!("序列化 Whiteboard Artifact 失败：{error}")))?;
    let version = i64::try_from(revision)
        .map_err(|_| AppError::Internal("Whiteboard revision 超出服务端范围".into()))?;
    let snapshot_key = crate::document_support::artifact_snapshot_key(&id, version);
    let digest = crate::store::put_verified(state.store.as_ref(), &snapshot_key, &bytes).await?;
    let referenced_assets = engine.model().asset_references();

    let blobs = db::get_artifact_blob_keys(&state.pool, &id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("Artifact {id} 不存在")))?;
    let changed_entities = entity_keys(&change_set.invalidation);
    let mut events = change_set
        .mutations
        .iter()
        .enumerate()
        .map(|(index, mutation)| {
            let MutationRecord { type_id, payload } = mutation
                .to_record()
                .map_err(|error| AppError::Internal(format!("Mutation 序列化失败：{error}")))?;
            Ok(DomainEventRecord {
                event_id: crate::events::transaction_event_id(
                    &id,
                    &transaction_id,
                    revision,
                    &index.to_string(),
                ),
                type_id,
                payload,
            })
        })
        .collect::<Result<Vec<_>, AppError>>()?;
    transaction_kernel::stamp_events(&mut events, &user.id);

    let committed = transaction_kernel::commit_candidate(
        &state,
        digest,
        db::ArtifactTransactionCommit {
            id: &id,
            expected_version,
            snapshot_key: &snapshot_key,
            transaction_id: &transaction_id,
            author_id: &user.id,
            client_actor_id: &transaction.actor_id,
            changed_entities: &changed_entities,
            structure_changed: change_set.invalidation.structure_changed,
            origin: transaction_origin_name(transaction.origin),
            commands_json: &commands_json,
            before_snapshot_key: &blobs.snapshot_key,
            events: &events,
        },
        &referenced_assets,
    )
    .await?;
    let (can_undo, can_redo) = db::artifact_history_state(&state.pool, &id).await?;
    Ok(Json(TransactionCommit {
        result: CommitResult {
            protocol_version: CURRENT_PROTOCOL_VERSION,
            artifact_id: id,
            transaction_id,
            revision,
            invalidation: change_set.invalidation,
            mutations: change_set
                .mutations
                .iter()
                .map(|mutation| {
                    mutation.to_record().map_err(|error| {
                        AppError::Internal(format!("Mutation 序列化失败：{error}"))
                    })
                })
                .collect::<Result<Vec<_>, AppError>>()?,
            events,
        },
        document: committed,
        can_undo,
        can_redo,
    }))
}

fn whiteboard_history_operation(
    transaction: &ArtifactCommandEnvelope,
) -> Result<Option<WhiteboardHistoryOperation>, AppError> {
    let has_history = transaction
        .commands
        .iter()
        .any(|record| record.type_id == WHITEBOARD_HISTORY_TYPE_ID);
    if !has_history {
        if matches!(
            transaction.origin,
            TransactionOrigin::Undo | TransactionOrigin::Redo
        ) {
            return Err(AppError::BadRequest(
                "Undo/Redo transaction 必须使用 whiteboard.history command".into(),
            ));
        }
        return Ok(None);
    }
    if transaction.commands.len() != 1 {
        return Err(AppError::BadRequest(
            "whiteboard.history transaction 只能包含一个 command".into(),
        ));
    }
    let operation =
        WhiteboardHistoryOperation::from_record(&transaction.commands[0]).map_err(|error| {
            AppError::BadRequest(format!("Whiteboard history operation 无效：{error}"))
        })?;
    let expected_origin = match operation.action {
        HistoryAction::Undo => TransactionOrigin::Undo,
        HistoryAction::Redo => TransactionOrigin::Redo,
    };
    if transaction.origin != expected_origin {
        return Err(AppError::BadRequest(
            "history action 与 transaction origin 不一致".into(),
        ));
    }
    Ok(Some(operation))
}

async fn submit_history_transaction(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    transaction: &ArtifactCommandEnvelope,
    expected_version: i64,
    transaction_id: &str,
    history: WhiteboardHistoryOperation,
) -> Result<Json<TransactionCommit>, AppError> {
    let expected_undone = matches!(history.action, HistoryAction::Redo);
    let entry = db::get_artifact_history(&state.pool, id, expected_undone)
        .await?
        .ok_or_else(|| {
            AppError::BadRequest(match history.action {
                HistoryAction::Undo => "没有可撤销的 Whiteboard 事务".into(),
                HistoryAction::Redo => "没有可重做的 Whiteboard 事务".into(),
            })
        })?;
    let source = db::get_artifact_transaction(&state.pool, id, &entry.transaction_id)
        .await?
        .ok_or_else(|| AppError::Internal("Whiteboard history 缺少原始事务记录".into()))?;
    if source.origin == "import" && source.commands_json == "[]" {
        return crate::revision_restore::apply_history(
            state,
            user,
            transaction,
            &entry,
            &source,
            expected_undone,
        )
        .await
        .map(Json);
    }
    let source_base_revision = u64::try_from(source.base_version)
        .map_err(|_| AppError::Internal("Whiteboard history base revision 超出范围".into()))?;
    let command_records: Vec<CommandRecord> =
        serde_json::from_str(&source.commands_json).map_err(|error| {
            AppError::Internal(format!("Whiteboard history commands JSON 无效：{error}"))
        })?;
    let commands = command_records
        .into_iter()
        .map(whiteboard_command_from_record)
        .collect::<Result<Vec<_>, _>>()?;
    if commands.is_empty() {
        return Err(AppError::BadRequest(
            "该 Whiteboard 历史条目不包含可重放的语义 command".into(),
        ));
    }
    let before =
        load_whiteboard_from_snapshot_key(state, user, id, &entry.before_snapshot_key).await?;
    let mut engine =
        WhiteboardEngine::new(before, source_base_revision).map_err(whiteboard_engine_error)?;
    engine
        .execute(WhiteboardCommandBatch {
            base_revision: source_base_revision,
            commands,
        })
        .map_err(whiteboard_engine_error)?;
    let change_set = match history.action {
        HistoryAction::Undo => engine
            .undo(source_base_revision + 1)
            .map_err(whiteboard_engine_error)?,
        HistoryAction::Redo => {
            engine
                .undo(source_base_revision + 1)
                .map_err(whiteboard_engine_error)?;
            engine
                .redo(source_base_revision + 2)
                .map_err(whiteboard_engine_error)?
        }
    };
    let revision = u64::try_from(
        expected_version
            .checked_add(1)
            .ok_or_else(|| AppError::Internal("Whiteboard revision 溢出".into()))?,
    )
    .map_err(|_| AppError::Internal("Whiteboard revision 超出协议范围".into()))?;
    let artifact = artifact_for(
        id,
        revision,
        ArtifactPayload::Whiteboard(engine.model().clone()),
    )?;
    let bytes = serde_json::to_vec(&artifact)
        .map_err(|error| AppError::Internal(format!("序列化 Whiteboard Artifact 失败：{error}")))?;
    let snapshot_key = crate::document_support::artifact_snapshot_key(id, revision as i64);
    let digest = crate::store::put_verified(state.store.as_ref(), &snapshot_key, &bytes).await?;

    let changed_entities = entity_keys(&change_set.invalidation);
    let mut events = change_set
        .mutations
        .iter()
        .enumerate()
        .map(|(index, mutation)| {
            let MutationRecord { type_id, payload } = mutation
                .to_record()
                .map_err(|error| AppError::Internal(format!("Mutation 序列化失败：{error}")))?;
            Ok(DomainEventRecord {
                event_id: crate::events::transaction_event_id(
                    id,
                    transaction_id,
                    revision,
                    &index.to_string(),
                ),
                type_id,
                payload,
            })
        })
        .collect::<Result<Vec<_>, AppError>>()?;
    transaction_kernel::stamp_events(&mut events, &user.id);
    events.push(DomainEventRecord {
        event_id: crate::events::transaction_event_id(id, transaction_id, revision, "history"),
        type_id: "whiteboard.historyApplied".into(),
        payload: serde_json::json!({
            "action": match history.action {
                HistoryAction::Undo => "undo",
                HistoryAction::Redo => "redo",
            },
            "historyId": entry.history_id,
            "sourceTransactionId": entry.transaction_id,
            "actorId": user.id,
        }),
    });
    let commands_json = serde_json::to_string(&transaction.commands)
        .map_err(|error| AppError::Internal(format!("事务记录序列化失败：{error}")))?;
    let referenced_assets = engine.model().asset_references();
    let committed = transaction_kernel::commit_history_candidate(
        state,
        digest,
        db::ArtifactHistoryCommit {
            id,
            expected_version,
            snapshot_key: &snapshot_key,
            transaction_id,
            author_id: &user.id,
            client_actor_id: &transaction.actor_id,
            changed_entities: &changed_entities,
            structure_changed: change_set.invalidation.structure_changed,
            origin: transaction_origin_name(transaction.origin),
            commands_json: &commands_json,
            history_id: entry.history_id,
            expected_undone,
            next_undone: !expected_undone,
            events: &events,
        },
        &referenced_assets,
    )
    .await?;
    let (can_undo, can_redo) = db::artifact_history_state(&state.pool, id).await?;
    Ok(Json(TransactionCommit {
        result: CommitResult {
            protocol_version: CURRENT_PROTOCOL_VERSION,
            artifact_id: id.into(),
            transaction_id: transaction_id.into(),
            revision,
            invalidation: change_set.invalidation,
            mutations: change_set
                .mutations
                .iter()
                .map(|mutation| {
                    mutation.to_record().map_err(|error| {
                        AppError::Internal(format!("Mutation 序列化失败：{error}"))
                    })
                })
                .collect::<Result<Vec<_>, AppError>>()?,
            events,
        },
        document: committed,
        can_undo,
        can_redo,
    }))
}

async fn load_whiteboard_from_snapshot_key(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    snapshot_key: &str,
) -> Result<WhiteboardModel, AppError> {
    let (meta, _) = load_artifact(state, user, id).await?;
    if meta.kind != ArtifactKind::Whiteboard {
        return Err(AppError::UnsupportedArtifact(meta.kind));
    }
    let bytes =
        crate::artifact_routes::registered_bytes(state, id, snapshot_key, "snapshot").await?;
    let artifact: ArtifactEnvelope = serde_json::from_slice(&bytes).map_err(|error| {
        AppError::Internal(format!("历史 Whiteboard Artifact JSON 无效：{error}"))
    })?;
    artifact
        .validate()
        .map_err(|error| AppError::Internal(format!("历史 Whiteboard Artifact 无效：{error}")))?;
    if artifact.artifact_id != id {
        return Err(AppError::Internal(
            "历史 Whiteboard Artifact id 不一致".into(),
        ));
    }
    match artifact.payload {
        ArtifactPayload::Whiteboard(model) => Ok(model),
        _ => Err(AppError::Internal(
            "历史 snapshot 不是 Whiteboard Artifact".into(),
        )),
    }
}

fn whiteboard_command_from_record(record: CommandRecord) -> Result<WhiteboardCommand, AppError> {
    let command: WhiteboardCommand = serde_json::from_value(record.payload)
        .map_err(|error| AppError::BadRequest(format!("Whiteboard command 无效：{error}")))?;
    let expected_type_id = match &command {
        WhiteboardCommand::InsertTopic { .. } => "whiteboard.insertTopic",
        WhiteboardCommand::AddElement { .. } => "whiteboard.addElement",
        WhiteboardCommand::UpdateElement { .. } => "whiteboard.updateElement",
        WhiteboardCommand::DeleteElement { .. } => "whiteboard.deleteElement",
        WhiteboardCommand::ReorderElement { .. } => "whiteboard.reorderElement",
        WhiteboardCommand::SetCamera { .. } => "whiteboard.setCamera",
        WhiteboardCommand::PanCamera { .. } => "whiteboard.panCamera",
        WhiteboardCommand::ZoomCamera { .. } => "whiteboard.zoomCamera",
    };
    if record.type_id != expected_type_id {
        return Err(AppError::BadRequest(format!(
            "命令 typeId {} 与 payload 不符，应为 {expected_type_id}",
            record.type_id
        )));
    }
    Ok(command)
}

fn whiteboard_engine_error(error: WhiteboardEngineError) -> AppError {
    match error {
        WhiteboardEngineError::RevisionConflict { .. } => AppError::VersionConflict,
        other => AppError::BadRequest(format!("Whiteboard 事务无法应用：{other}")),
    }
}

fn entity_keys(invalidation: &Invalidation) -> Vec<String> {
    invalidation
        .changed_entities
        .iter()
        .map(|entity| format!("{}\u{1f}{}", entity.entity_type, entity.entity_id))
        .collect()
}

fn invalidation_from_keys(keys: &[String], structure_changed: bool) -> Invalidation {
    let changed_entities = keys
        .iter()
        .filter_map(|key| {
            let (entity_type, entity_id) = key.split_once('\u{1f}')?;
            Some(EntityRef {
                entity_type: entity_type.into(),
                entity_id: entity_id.into(),
            })
        })
        .collect();
    Invalidation {
        changed_entities,
        changed_containers: vec![EntityRef {
            entity_type: "whiteboard.scene".into(),
            entity_id: "scene".into(),
        }],
        structure_changed,
    }
}

fn transaction_origin_name(origin: TransactionOrigin) -> &'static str {
    match origin {
        TransactionOrigin::Local => "local",
        TransactionOrigin::Remote => "remote",
        TransactionOrigin::Undo => "undo",
        TransactionOrigin::Redo => "redo",
        TransactionOrigin::Import => "import",
        TransactionOrigin::System => "system",
    }
}
