//! Presentation v5 transaction adapter.
//!
//! This module is deliberately a narrow HTTP adapter around
//! [`PresentationEngine`].  It accepts only typed semantic commands, persists
//! immutable Artifact snapshots, and shares the canonical revision,
//! idempotency and event-outbox guarantees with Document.  It does not expose
//! renderer gestures, JSON patches, or a second editable deck model.

use axum::extract::{Path, State};
use axum::http::HeaderMap;
use axum::Json;
use oo_presentation::{
    PresentationCommand, PresentationCommandBatch, PresentationEngine, PresentationEngineError,
    PresentationMutation,
};
use oo_protocol::{
    ArtifactCommandEnvelope, CommandRecord, CommitResult, DomainEventRecord, EntityRef,
    HistoryAction, Invalidation, MutationRecord, PresentationHistoryOperation, TransactionOrigin,
    CURRENT_PROTOCOL_VERSION, PRESENTATION_HISTORY_TYPE_ID,
};
use oo_schema::{ArtifactEnvelope, ArtifactPayload, AssetReferenceSource};

use crate::artifact_routes::{artifact_for, load_artifact};
use crate::auth::CurrentUser;
use crate::db::{self, ArtifactKind};
use crate::document_support::TransactionCommit;
use crate::error::AppError;
use crate::transaction_kernel;
use crate::AppState;

/// Applies a real v5 Presentation command batch. Undo/redo reconstruct the
/// P2 typed journal from the original durable semantic command record, then
/// persist the resulting immutable snapshot as a normal history transition.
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
    let history = presentation_history_operation(&prepared.envelope)?;

    let (meta, snapshot) =
        transaction_kernel::load_target(&state, &user, &id, ArtifactKind::Presentation).await?;
    if let Some(replay) = transaction_kernel::replay_if_committed(
        &state,
        &user,
        &meta,
        transaction_kernel::Replay::Commands(&prepared.envelope),
        presentation_invalidation_from_keys,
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
            &meta,
            &transaction,
            expected_version,
            &transaction_id,
            history,
        )
        .await;
    }
    let ArtifactPayload::Presentation(deck) = snapshot.payload else {
        return Err(AppError::Internal(
            "Presentation 记录包含非 Presentation Artifact".into(),
        ));
    };
    let commands_json = serde_json::to_string(&transaction.commands)
        .map_err(|error| AppError::Internal(format!("事务记录序列化失败：{error}")))?;
    let commands = transaction
        .commands
        .iter()
        .cloned()
        .map(presentation_command_from_record)
        .collect::<Result<Vec<_>, _>>()?;
    // A Deck asset reference must be anchored to the verified binary metadata
    // stored for this artifact. The engine owns Deck consistency; the server
    // owns blob identity and must reject a client-supplied digest/MIME claim.
    validate_registered_assets(&state, &id, &commands).await?;
    let mut engine = PresentationEngine::new(deck, transaction.base_revision)
        .map_err(presentation_engine_error)?;
    let change_set = engine
        .execute(PresentationCommandBatch {
            base_revision: transaction.base_revision,
            commands,
        })
        .map_err(presentation_engine_error)?;
    crate::presentation_locks::check_candidate(&state, &user, &meta, engine.deck()).await?;
    let revision = change_set.revision;
    let (snapshot_key, digest) =
        persist_candidate_snapshot(&state, &id, revision, engine.deck().clone()).await?;
    let blobs = db::get_artifact_blob_keys(&state.pool, &id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("Artifact {id} 不存在")))?;
    let referenced_assets = engine.deck().asset_references();
    let changed_entities = presentation_entity_keys(&change_set.invalidation);
    let events = presentation_events(
        &id,
        &transaction_id,
        revision,
        &change_set.mutations,
        &change_set.dirty_thumbnail_ids,
        &user.id,
    )?;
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
            mutations: mutation_records(&change_set.mutations)?,
            events,
        },
        document: committed,
        can_undo,
        can_redo,
    }))
}

async fn persist_candidate_snapshot(
    state: &AppState,
    artifact_id: &str,
    revision: u64,
    deck: oo_schema::presentation_v5::Deck,
) -> Result<(String, crate::store::BlobDigest), AppError> {
    let artifact = artifact_for(artifact_id, revision, ArtifactPayload::Presentation(deck))?;
    let bytes = serde_json::to_vec(&artifact).map_err(|error| {
        AppError::Internal(format!("序列化 Presentation Artifact 失败：{error}"))
    })?;
    let version = i64::try_from(revision)
        .map_err(|_| AppError::Internal("Presentation revision 超出服务端范围".into()))?;
    let snapshot_key = crate::document_support::artifact_snapshot_key(artifact_id, version);
    let digest = crate::store::put_verified(state.store.as_ref(), &snapshot_key, &bytes).await?;
    Ok((snapshot_key, digest))
}

/// Validate the Presentation-scoped history intent before any command reaches
/// the normal v5 command decoder. History remains an intent-only command: its
/// inverses are recovered from the server-owned semantic transaction record.
fn presentation_history_operation(
    transaction: &ArtifactCommandEnvelope,
) -> Result<Option<PresentationHistoryOperation>, AppError> {
    let has_history = transaction
        .commands
        .iter()
        .any(|record| record.type_id == PRESENTATION_HISTORY_TYPE_ID);
    if !has_history {
        if matches!(
            transaction.origin,
            TransactionOrigin::Undo | TransactionOrigin::Redo
        ) {
            return Err(AppError::BadRequest(
                "Undo/Redo transaction 必须使用 presentation.history command".into(),
            ));
        }
        return Ok(None);
    }
    if transaction.commands.len() != 1 {
        return Err(AppError::BadRequest(
            "presentation.history transaction 只能包含一个 command".into(),
        ));
    }
    let record = &transaction.commands[0];
    if record.type_id != PRESENTATION_HISTORY_TYPE_ID {
        return Err(AppError::BadRequest(
            "presentation.history transaction 不能混入普通 command".into(),
        ));
    }
    let operation = PresentationHistoryOperation::from_record(record).map_err(|error| {
        AppError::BadRequest(format!("Presentation history operation 无效：{error}"))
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

/// Reconstructs the P2 typed journal from the recorded semantic command batch
/// and applies its undo/redo transition. This avoids client supplied inverse
/// mutations while still retaining durable, restart-safe history selection in
/// the Artifact database.
async fn submit_history_transaction(
    state: &AppState,
    user: &CurrentUser,
    meta: &db::ArtifactMeta,
    transaction: &ArtifactCommandEnvelope,
    expected_version: i64,
    transaction_id: &str,
    history: PresentationHistoryOperation,
) -> Result<Json<TransactionCommit>, AppError> {
    let id = meta.id.as_str();
    let expected_undone = matches!(history.action, HistoryAction::Redo);
    let entry = db::get_artifact_history(&state.pool, id, expected_undone)
        .await?
        .ok_or_else(|| {
            AppError::BadRequest(match history.action {
                HistoryAction::Undo => "没有可撤销的 Presentation 事务".into(),
                HistoryAction::Redo => "没有可重做的 Presentation 事务".into(),
            })
        })?;
    let source = db::get_artifact_transaction(&state.pool, id, &entry.transaction_id)
        .await?
        .ok_or_else(|| AppError::Internal("Presentation history 缺少原始事务记录".into()))?;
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
        .map_err(|_| AppError::Internal("Presentation history base revision 超出范围".into()))?;
    let command_records: Vec<CommandRecord> =
        serde_json::from_str(&source.commands_json).map_err(|error| {
            AppError::Internal(format!("Presentation history commands JSON 无效：{error}"))
        })?;
    let commands = command_records
        .into_iter()
        .map(presentation_command_from_record)
        .collect::<Result<Vec<_>, _>>()?;
    if commands.is_empty() {
        return Err(AppError::BadRequest(
            "该 Presentation 历史条目不包含可重放的语义 command".into(),
        ));
    }
    let before =
        load_presentation_from_snapshot_key(state, user, id, &entry.before_snapshot_key).await?;
    let mut engine =
        PresentationEngine::new(before, source_base_revision).map_err(presentation_engine_error)?;
    engine
        .execute(PresentationCommandBatch {
            base_revision: source_base_revision,
            commands,
        })
        .map_err(presentation_engine_error)?;
    let change_set = match history.action {
        HistoryAction::Undo => engine
            .undo(source_base_revision + 1)
            .map_err(presentation_engine_error)?,
        HistoryAction::Redo => {
            engine
                .undo(source_base_revision + 1)
                .map_err(presentation_engine_error)?;
            engine
                .redo(source_base_revision + 2)
                .map_err(presentation_engine_error)?
        }
    };
    crate::presentation_locks::check_candidate(state, user, meta, engine.deck()).await?;
    let revision = u64::try_from(
        expected_version
            .checked_add(1)
            .ok_or_else(|| AppError::Internal("Presentation revision 溢出".into()))?,
    )
    .map_err(|_| AppError::Internal("Presentation revision 超出协议范围".into()))?;
    let (snapshot_key, digest) =
        persist_candidate_snapshot(state, id, revision, engine.deck().clone()).await?;
    let referenced_assets = engine.deck().asset_references();
    let changed_entities = presentation_entity_keys(&change_set.invalidation);
    let mut events = presentation_events(
        id,
        transaction_id,
        revision,
        &change_set.mutations,
        &change_set.dirty_thumbnail_ids,
        &user.id,
    )?;
    events.push(DomainEventRecord {
        event_id: crate::events::transaction_event_id(id, transaction_id, revision, "history"),
        type_id: "presentation.historyApplied".into(),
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
            mutations: mutation_records(&change_set.mutations)?,
            events,
        },
        document: committed,
        can_undo,
        can_redo,
    }))
}

async fn load_presentation_from_snapshot_key(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    snapshot_key: &str,
) -> Result<oo_schema::presentation_v5::Deck, AppError> {
    // Re-check ownership before reading an immutable object key supplied by
    // the server history row.
    let (meta, _) = load_artifact(state, user, id).await?;
    if meta.kind != ArtifactKind::Presentation {
        return Err(AppError::UnsupportedArtifact(meta.kind));
    }
    let bytes =
        crate::artifact_routes::registered_bytes(state, id, snapshot_key, "snapshot").await?;
    let artifact: ArtifactEnvelope = serde_json::from_slice(&bytes).map_err(|error| {
        AppError::Internal(format!("历史 Presentation Artifact JSON 无效：{error}"))
    })?;
    artifact
        .validate()
        .map_err(|error| AppError::Internal(format!("历史 Presentation Artifact 无效：{error}")))?;
    if artifact.artifact_id != id {
        return Err(AppError::Internal(
            "历史 Presentation Artifact id 不一致".into(),
        ));
    }
    match artifact.payload {
        ArtifactPayload::Presentation(deck) => Ok(deck),
        _ => Err(AppError::Internal(
            "历史 snapshot 不是 Presentation Artifact".into(),
        )),
    }
}

async fn validate_registered_assets(
    state: &AppState,
    artifact_id: &str,
    commands: &[PresentationCommand],
) -> Result<(), AppError> {
    for command in commands {
        let PresentationCommand::RegisterAsset { asset } = command else {
            continue;
        };
        let stored = db::get_artifact_asset(&state.pool, artifact_id, &asset.asset_id)
            .await?
            .ok_or_else(|| {
                AppError::BadRequest(format!("Presentation asset {} 尚未上传", asset.asset_id))
            })?;
        if stored.checksum != asset.digest || stored.content_type != asset.mime_type {
            return Err(AppError::BadRequest(format!(
                "Presentation asset {} 的 digest 或 MIME 与已验证二进制不一致",
                asset.asset_id
            )));
        }
    }
    Ok(())
}

fn presentation_command_from_record(
    record: CommandRecord,
) -> Result<PresentationCommand, AppError> {
    let command: PresentationCommand = serde_json::from_value(record.payload)
        .map_err(|error| AppError::BadRequest(format!("Presentation command 无效：{error}")))?;
    let expected = match &command {
        PresentationCommand::RegisterAsset { .. } => "presentation.registerAsset",
        PresentationCommand::SetPageSpec { .. } => "presentation.setPageSpec",
        PresentationCommand::CreateMaster { .. } => "presentation.createMaster",
        PresentationCommand::UpdateMaster { .. } => "presentation.updateMaster",
        PresentationCommand::DeleteMaster { .. } => "presentation.deleteMaster",
        PresentationCommand::CreateLayout { .. } => "presentation.createLayout",
        PresentationCommand::UpdateLayout { .. } => "presentation.updateLayout",
        PresentationCommand::DeleteLayout { .. } => "presentation.deleteLayout",
        PresentationCommand::CreateSlide { .. } => "presentation.createSlide",
        PresentationCommand::DeleteSlide { .. } => "presentation.deleteSlide",
        PresentationCommand::MoveSlide { .. } => "presentation.moveSlide",
        PresentationCommand::DuplicateSlide { .. } => "presentation.duplicateSlide",
        PresentationCommand::InsertNode { .. } => "presentation.insertNode",
        PresentationCommand::DeleteNode { .. } => "presentation.deleteNode",
        PresentationCommand::MoveNode { .. } => "presentation.moveNode",
        PresentationCommand::ReorderNode { .. } => "presentation.reorderNode",
        PresentationCommand::GroupNodes { .. } => "presentation.groupNodes",
        PresentationCommand::UngroupNodes { .. } => "presentation.ungroupNodes",
        PresentationCommand::SetNodeTransform { .. } => "presentation.setNodeTransform",
        PresentationCommand::SetNodeLocked { .. } => "presentation.setNodeLocked",
        PresentationCommand::AlignNodes { .. } => "presentation.alignNodes",
        PresentationCommand::DistributeNodes { .. } => "presentation.distributeNodes",
        PresentationCommand::SetShapeStyle { .. } => "presentation.setShapeStyle",
        PresentationCommand::SetShapeGeometry { .. } => "presentation.setShapeGeometry",
        PresentationCommand::SetChartSpec { .. } => "presentation.setChartSpec",
        PresentationCommand::SetConnectorEndpoints { .. } => "presentation.setConnectorEndpoints",
        PresentationCommand::SetTableCellContent { .. } => "presentation.setTableCellContent",
        PresentationCommand::SetTableCellStyle { .. } => "presentation.setTableCellStyle",
        PresentationCommand::InsertTableRows { .. } => "presentation.insertTableRows",
        PresentationCommand::InsertTableColumns { .. } => "presentation.insertTableColumns",
        PresentationCommand::DeleteTableRow { .. } => "presentation.deleteTableRow",
        PresentationCommand::DeleteTableColumn { .. } => "presentation.deleteTableColumn",
        PresentationCommand::MergeTableCells { .. } => "presentation.mergeTableCells",
        PresentationCommand::SplitTableCell { .. } => "presentation.splitTableCell",
        PresentationCommand::SetTextContent { .. } => "presentation.setTextContent",
        PresentationCommand::SetTextFrame { .. } => "presentation.setTextFrame",
        PresentationCommand::SetImageConfig { .. } => "presentation.setImageConfig",
        PresentationCommand::SetMediaConfig { .. } => "presentation.setMediaConfig",
        PresentationCommand::SetSlideNotes { .. } => "presentation.setSlideNotes",
        PresentationCommand::SetSlideBackground { .. } => "presentation.setSlideBackground",
        PresentationCommand::SetSlideLayout { .. } => "presentation.setSlideLayout",
        PresentationCommand::SetTheme { .. } => "presentation.setTheme",
        PresentationCommand::SetSlideTransition { .. } => "presentation.setSlideTransition",
        PresentationCommand::UpsertAnimation { .. } => "presentation.upsertAnimation",
        PresentationCommand::DeleteAnimation { .. } => "presentation.deleteAnimation",
        PresentationCommand::MoveAnimation { .. } => "presentation.moveAnimation",
    };
    if record.type_id != expected {
        return Err(AppError::BadRequest(format!(
            "Presentation 不支持 command typeId：{}",
            record.type_id
        )));
    }
    Ok(command)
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

fn mutation_records(mutations: &[PresentationMutation]) -> Result<Vec<MutationRecord>, AppError> {
    mutations
        .iter()
        .map(|mutation| {
            mutation.to_record().map_err(|error| {
                AppError::Internal(format!("Presentation mutation 序列化失败：{error}"))
            })
        })
        .collect()
}

fn presentation_events(
    id: &str,
    transaction_id: &str,
    revision: u64,
    mutations: &[PresentationMutation],
    dirty_thumbnail_ids: &[String],
    actor_id: &str,
) -> Result<Vec<DomainEventRecord>, AppError> {
    let mut events = mutations
        .iter()
        .enumerate()
        .map(|(index, mutation)| {
            let record = mutation.to_record().map_err(|error| {
                AppError::Internal(format!("Presentation event 序列化失败：{error}"))
            })?;
            let MutationRecord { type_id, payload } = record;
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
    // Thumbnail workers consume this explicit, read-only consequence instead
    // of reverse-engineering write commands. The IDs originate in
    // DeckProjection::invalidate and never grant a rendering cache write-back.
    events.extend(
        dirty_thumbnail_ids
            .iter()
            .enumerate()
            .map(|(index, slide_id)| DomainEventRecord {
                event_id: crate::events::transaction_event_id(
                    id,
                    transaction_id,
                    revision,
                    &format!("thumbnail:{index}"),
                ),
                type_id: "presentation.thumbnailInvalidated".into(),
                payload: serde_json::json!({ "slideId": slide_id }),
            }),
    );
    transaction_kernel::stamp_events(&mut events, actor_id);
    Ok(events)
}

// SQLite's generic transaction summary predates polymorphic entity refs and
// stores strings. Keep that legacy storage detail inside this adapter; public
// commit invalidations remain typed `EntityRef` values.
fn presentation_entity_keys(invalidation: &Invalidation) -> Vec<String> {
    invalidation
        .changed_entities
        .iter()
        .map(|entity| format!("{}\u{1f}{}", entity.entity_type, entity.entity_id))
        .collect()
}

fn presentation_invalidation_from_keys(keys: &[String], structure_changed: bool) -> Invalidation {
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
            entity_type: "presentation.deck".into(),
            entity_id: "deck".into(),
        }],
        structure_changed,
    }
}

fn presentation_engine_error(error: PresentationEngineError) -> AppError {
    match error {
        PresentationEngineError::RevisionConflict { .. } => AppError::VersionConflict,
        other => AppError::BadRequest(format!("Presentation 事务无法应用：{other}")),
    }
}
