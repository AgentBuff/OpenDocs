//! Spreadsheet transaction adapter.
//!
//! Same narrow-adapter contract as [`crate::mindmap_support`]: typed semantic
//! commands only, immutable snapshots, shared revision/idempotency/outbox
//! guarantees, actor-attributed events. Spreadsheet mutations do not carry
//! their own wire type ids, so this adapter defines the stable event/mutation
//! projection for the grid domain.

mod cell_condition;
mod timing;
use timing::WriteTiming;

use axum::extract::{Path, State};
use axum::http::HeaderMap;
use axum::Json;
use oo_protocol::{
    ArtifactCommandEnvelope, CommandRecord, CommitResult, DomainEventRecord, EntityRef,
    HistoryAction, Invalidation, MutationRecord, SpreadsheetHistoryOperation, TransactionOrigin,
    CURRENT_PROTOCOL_VERSION, SPREADSHEET_HISTORY_TYPE_ID,
};
use oo_schema::{ArtifactEnvelope, ArtifactPayload};
use oo_spreadsheet::{
    SpreadsheetCommand, SpreadsheetCommandBatch, SpreadsheetEngine, SpreadsheetEngineError,
    SpreadsheetMutation,
};

use crate::artifact_routes::{artifact_for, load_artifact, SheetWrite};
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
    submit_queued(state, user, id, headers, body, None).await
}

pub(crate) async fn submit_queued(
    state: AppState,
    user: CurrentUser,
    id: String,
    mut headers: HeaderMap,
    body: String,
    queued: Option<&SheetWrite>,
) -> Result<Json<TransactionCommit>, AppError> {
    let protection = cell_condition::extract(&mut headers)?;
    let prepared = transaction_kernel::prepare(&headers, &id, &body)?;
    let condition = protection
        .map(|version| cell_condition::Condition::new(version, &prepared.envelope))
        .transpose()?;
    submit_prepared(
        state,
        user,
        id,
        prepared,
        None,
        condition.map(|guard| (guard, queued)),
    )
    .await
}

#[derive(serde::Deserialize)]
#[serde(deny_unknown_fields)]
pub struct MentionRequest {
    transaction: ArtifactCommandEnvelope,
    mentions: Vec<String>,
}

pub async fn mention_transaction(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    Json(input): Json<MentionRequest>,
) -> Result<Json<TransactionCommit>, AppError> {
    use crate::artifact_routes::{authorize, Role};
    authorize(&state, &user, &id, Role::Editor).await?;
    let body = serde_json::to_string(&input.transaction)
        .map_err(|e| AppError::BadRequest(e.to_string()))?;
    let prepared = transaction_kernel::prepare(&headers, &id, &body)?;
    if prepared.envelope.origin != TransactionOrigin::Local
        || prepared.envelope.commands.len() != 1
        || prepared.envelope.commands[0].type_id != "spreadsheet.setCell"
    {
        return Err(AppError::BadRequest(
            "仅支持在单格输入文本时提及成员".into(),
        ));
    }
    let members = state.oidc.active_members(&headers, &user).await?;
    let selected = crate::review::spreadsheet_mentions::Selection {
        recipients: input.mentions,
        members,
    };
    submit_prepared(state, user, id, prepared, Some(selected), None).await
}

async fn submit_prepared(
    state: AppState,
    user: CurrentUser,
    id: String,
    prepared: transaction_kernel::PreparedTransaction,
    selected: Option<crate::review::spreadsheet_mentions::Selection>,
    condition: Option<(cell_condition::Condition, Option<&SheetWrite>)>,
) -> Result<Json<TransactionCommit>, AppError> {
    let history = spreadsheet_history_operation(&prepared.envelope)?;

    let mut timing = WriteTiming::start(condition.is_some());
    // Only validated local scalar edits can take the workbook path. History,
    // formulas, mentions and every structural mutation stay store-exclusive.
    let mut independent = condition.is_some();
    let (_write_guard, meta, policy, snapshot) = loop {
        let workbook = if independent {
            state.write_lock.workbook(&id).await?
        } else {
            None
        };
        let exclusive = if workbook.is_none() {
            Some(state.write_lock.lock().await?)
        } else {
            None
        };
        timing.mark("queue");
        // Replays and stale strict writes can return before decoding the workbook.
        // Conditional writes need its current permissions and merge geometry.
        let (meta, blobs) =
            transaction_kernel::target_head(&state, &user, &id, ArtifactKind::Spreadsheet).await?;
        let policy = crate::spreadsheet_protection::restrictions(&state, &user, &meta).await?;
        if let Some(mut replay) = transaction_kernel::replay_if_committed(
            &state,
            &user,
            &meta,
            transaction_kernel::Replay::Commands(&prepared.envelope),
            invalidation_from_keys,
        )
        .await?
        {
            if policy.hidden() {
                replay.result.invalidation = refresh_filtered_snapshot();
            }
            if policy.protected() {
                replay.can_undo = false;
                replay.can_redo = false;
            }
            return Ok(Json(replay));
        }
        if condition.is_none() {
            // A filtered client must not learn other writers' coordinates.
            if policy.hidden() && meta.version != prepared.expected_version {
                return Err(AppError::VersionConflict);
            }
            transaction_kernel::require_current_revision(
                &state,
                &meta,
                &id,
                prepared.expected_revision,
            )
            .await?;
        }
        timing.mark("authorize");
        let snapshot = if let Some((_, Some(write))) = &condition {
            let (snapshot, reused) = write.read(&state, &meta, &blobs).await?;
            timing.record_reuse(reused);
            snapshot
        } else {
            crate::artifact_routes::read_head(&state, meta.clone(), blobs)
                .await?
                .1
        };
        timing.mark("load");
        // Smart tables can validate a relation against another workbook. Do not
        // upgrade in place: release the permit and repeat *all* checks, including
        // authorization, idempotency and content integrity, under exclusive access.
        let smart_table = match &snapshot.payload {
            ArtifactPayload::Spreadsheet(model) => model
                .sheets
                .iter()
                .any(|s| s.metadata.smart_table.is_some()),
            _ => false,
        };
        if workbook.is_some() && smart_table {
            independent = false;
            timing.restart_admission();
            continue;
        }
        break ((workbook, exclusive), meta, policy, snapshot);
    };
    if let Some(history) = history {
        if policy.protected() {
            return Err(AppError::Forbidden);
        }
        return submit_history_transaction(
            &state,
            &user,
            &id,
            &prepared,
            history,
            &snapshot.payload,
        )
        .await;
    }

    let notice = if let Some(selection) = selected {
        let ArtifactPayload::Spreadsheet(model) = &snapshot.payload else {
            return Err(AppError::Forbidden);
        };
        let command = spreadsheet_command_from_record(prepared.envelope.commands[0].clone())?;
        Some(
            selection
                .prepare(&state, &user, &meta, model, &policy, command)
                .await?,
        )
    } else {
        None
    };
    execute(
        &state,
        &user,
        snapshot,
        prepared.envelope,
        policy,
        match (condition, notice) {
            (Some((guard, queued)), None) => CommitMode::Independent(guard, timing, queued),
            (None, Some(notice)) => CommitMode::Mention(notice),
            (None, None) => CommitMode::Strict,
            _ => return Err(AppError::BadRequest("提及操作必须使用工作簿版本".into())),
        },
    )
    .await
}

pub(crate) enum CommitMode<'a> {
    Strict,
    Independent(
        cell_condition::Condition,
        WriteTiming,
        Option<&'a SheetWrite>,
    ),
    Collection(crate::collection::Update),
    Mention(crate::review::spreadsheet_mentions::Notice),
}

/// Public submissions can only pass server-built commands. Callers hold the
/// artifact write lock and verify access plus the expected head first.
pub(crate) async fn execute(
    state: &AppState,
    user: &CurrentUser,
    snapshot: ArtifactEnvelope,
    mut transaction: ArtifactCommandEnvelope,
    policy: crate::spreadsheet_protection::Policy,
    mode: CommitMode<'_>,
) -> Result<Json<TransactionCommit>, AppError> {
    let id = transaction.artifact_id.clone();
    let transaction_id = transaction.transaction_id.clone();
    if snapshot.artifact_id != id {
        return Err(AppError::VersionConflict);
    }
    let ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
        return Err(AppError::Internal(
            "Spreadsheet 记录包含非 Spreadsheet Artifact".into(),
        ));
    };
    let commands_json = serde_json::to_string(&transaction.commands)
        .map_err(|error| AppError::Internal(format!("事务记录序列化失败：{error}")))?;
    let commands = transaction
        .commands
        .iter()
        .cloned()
        .map(spreadsheet_command_from_record)
        .collect::<Result<Vec<_>, _>>()?;
    let mut policy = policy.include_merges(&model);
    policy.check(&commands)?;
    // Authorize the exact input (including merged regions) before comparing
    // it with the journal. A non-writer must not learn which cells changed.
    let mut timing = WriteTiming::default();
    let mut queue = None;
    let (collection, notice) = match mode {
        CommitMode::Strict => (None, None),
        CommitMode::Collection(update) => (Some(update), None),
        CommitMode::Mention(notice) => (None, Some(notice)),
        CommitMode::Independent(guard, profile, queued) => {
            queue = queued;
            timing = profile;
            guard
                .check(
                    state,
                    snapshot.revision as i64,
                    policy.version(),
                    &mut transaction,
                )
                .await?;
            (None, None)
        }
    };
    if transaction.base_revision != snapshot.revision {
        return Err(AppError::VersionConflict);
    }
    let expected_version = transaction.base_revision as i64;
    let coordinates = crate::spreadsheet_protection::CoordinatePlan::commands(
        state,
        user,
        &transaction,
        &commands,
        &model,
    )
    .await?;
    let references = crate::smart_reference::capture(&model);
    let monitored = crate::smart_automation::capture(&model);
    timing.mark("preconditions");
    let mut engine = SpreadsheetEngine::new(model, transaction.base_revision)
        .map_err(spreadsheet_engine_error)?;
    timing.mark("engineInit");
    let (change_set, sorts) = engine
        .execute_with_validation_view(
            SpreadsheetCommandBatch {
                base_revision: transaction.base_revision,
                commands,
            },
            |model, changes| policy.validation_view(model, changes),
        )
        .map_err(|e| match e {
            SpreadsheetEngineError::DataValidationRejected { .. } if policy.hidden() => {
                AppError::BadRequest("输入未通过表格的数据验证，请核对允许值或联系所有者。".into())
            }
            other => spreadsheet_engine_error(other),
        })?;
    timing.mark("execute");
    references.check(state, user, &id, engine.model()).await?;
    let coordinates = coordinates.resolve(state, &id, sorts).await?;
    let writers = if let Some(update) = collection {
        Some(db::SheetMetadataUpdate::Collection(update))
    } else {
        crate::collection::check_candidate(state, &id, engine.model()).await?;
        policy
            .writer_update(&change_set.mutations, &user.id)?
            .map(db::SheetMetadataUpdate::Writers)
    };
    let smart = crate::smart_automation::Plan::prepare(
        state,
        &id,
        &user.id,
        &monitored,
        engine.model(),
        true,
    )
    .await?;
    let revision = change_set.revision;

    timing.mark("metadata");
    let artifact = artifact_for(
        &id,
        revision,
        ArtifactPayload::Spreadsheet(engine.into_model()),
    )?;
    timing.mark("envelope");
    let bytes = serde_json::to_vec(&artifact).map_err(|error| {
        AppError::Internal(format!("序列化 Spreadsheet Artifact 失败：{error}"))
    })?;
    timing.mark("encode");
    let version = i64::try_from(revision)
        .map_err(|_| AppError::Internal("Spreadsheet revision 超出服务端范围".into()))?;
    let snapshot_key = crate::document_support::artifact_snapshot_key(&id, version);
    let referenced_assets = artifact.payload.asset_references();
    drop(artifact);
    let bytes = std::sync::Arc::new(bytes);
    let next = queue.and_then(|write| write.prepare(&bytes));
    let put = crate::store::put_verified(state.store.as_ref(), &snapshot_key, &bytes);
    let digest = timing.measure_put(put).await?;
    drop(bytes);
    let next = next.map(|job| (job, digest.checksum.clone()));
    timing.mark("store");

    let blobs = db::get_artifact_blob_keys(&state.pool, &id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("Artifact {id} 不存在")))?;
    let changed_entities = entity_keys(&change_set.invalidation);
    let mutation_records = change_set
        .mutations
        .iter()
        .map(mutation_record)
        .collect::<Result<Vec<_>, AppError>>()?;
    let mut events = change_set
        .mutations
        .iter()
        .enumerate()
        .map(|(index, mutation)| {
            Ok(DomainEventRecord {
                event_id: crate::events::transaction_event_id(
                    &id,
                    &transaction_id,
                    revision,
                    &index.to_string(),
                ),
                type_id: event_type_id(mutation).into(),
                payload: event_payload(mutation),
            })
        })
        .collect::<Result<Vec<_>, AppError>>()?;
    transaction_kernel::stamp_events(&mut events, &user.id);

    timing.mark("events");
    let committed = transaction_kernel::commit_with_metadata(
        state,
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
        Some(db::SheetUpdate {
            notice,
            metadata: writers,
            schedule: db::SheetSchedule { smart, coordinates },
        }),
        None,
    )
    .await?;
    if let (Some(write), Some((job, checksum))) = (queue, next) {
        write.publish(&committed, snapshot_key, checksum, job);
    }
    timing.mark("commit");
    // Protected editors cannot use workbook history. Avoid two reads under
    // the write lock after the server has already committed their change.
    let (can_undo, can_redo) = if policy.protected() {
        (false, false)
    } else {
        db::artifact_history_state(&state.pool, &id).await?
    };
    timing.finish();
    Ok(Json(TransactionCommit {
        result: CommitResult {
            protocol_version: CURRENT_PROTOCOL_VERSION,
            artifact_id: id,
            transaction_id,
            revision,
            invalidation: if policy.hidden() {
                refresh_filtered_snapshot()
            } else {
                change_set.invalidation
            },
            mutations: if policy.hidden() {
                vec![]
            } else {
                mutation_records
            },
            events: if policy.hidden() { vec![] } else { events },
        },
        document: committed,
        can_undo,
        can_redo,
    }))
}

/// Validates the Spreadsheet-scoped history intent before any command reaches
/// the normal grid command decoder. History remains an intent-only command:
/// its inverse mutations are recovered from the server-owned semantic
/// transaction record, never from a client payload.
fn spreadsheet_history_operation(
    transaction: &ArtifactCommandEnvelope,
) -> Result<Option<SpreadsheetHistoryOperation>, AppError> {
    let has_history = transaction
        .commands
        .iter()
        .any(|record| record.type_id == SPREADSHEET_HISTORY_TYPE_ID);
    if !has_history {
        if matches!(
            transaction.origin,
            TransactionOrigin::Undo | TransactionOrigin::Redo
        ) {
            return Err(AppError::BadRequest(
                "Undo/Redo transaction 必须使用 spreadsheet.history command".into(),
            ));
        }
        return Ok(None);
    }
    if transaction.commands.len() != 1 {
        return Err(AppError::BadRequest(
            "spreadsheet.history transaction 只能包含一个 command".into(),
        ));
    }
    let record = &transaction.commands[0];
    if record.type_id != SPREADSHEET_HISTORY_TYPE_ID {
        return Err(AppError::BadRequest(
            "spreadsheet.history transaction 不能混入普通 command".into(),
        ));
    }
    let operation = SpreadsheetHistoryOperation::from_record(record).map_err(|error| {
        AppError::BadRequest(format!("Spreadsheet history operation 无效：{error}"))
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

/// Reconstructs the grid engine from the pre-transaction snapshot and the
/// durable semantic command record, then applies the undo/redo transition.
/// The resulting immutable snapshot is persisted as a normal history
/// transition, so restarts never lose the undo position.
async fn submit_history_transaction(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    prepared: &transaction_kernel::PreparedTransaction,
    history: SpreadsheetHistoryOperation,
    head: &ArtifactPayload,
) -> Result<Json<TransactionCommit>, AppError> {
    let transaction = &prepared.envelope;
    let transaction_id = prepared.transaction_id.as_str();
    let expected_version = prepared.expected_version;
    let expected_undone = matches!(history.action, HistoryAction::Redo);
    let entry = db::get_artifact_history(&state.pool, id, expected_undone)
        .await?
        .ok_or_else(|| {
            AppError::BadRequest(match history.action {
                HistoryAction::Undo => "没有可撤销的 Spreadsheet 事务".into(),
                HistoryAction::Redo => "没有可重做的 Spreadsheet 事务".into(),
            })
        })?;
    let source = db::get_artifact_transaction(&state.pool, id, &entry.transaction_id)
        .await?
        .ok_or_else(|| AppError::Internal("Spreadsheet history 缺少原始事务记录".into()))?;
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
    let coordinates = crate::spreadsheet_protection::CoordinatePlan::history(
        state,
        id,
        source.base_version,
        source.version,
        !expected_undone,
    )
    .await?;
    let source_base_revision = u64::try_from(source.base_version)
        .map_err(|_| AppError::Internal("Spreadsheet history base revision 超出范围".into()))?;
    let command_records: Vec<CommandRecord> =
        serde_json::from_str(&source.commands_json).map_err(|error| {
            AppError::Internal(format!("Spreadsheet history commands JSON 无效：{error}"))
        })?;
    let commands = command_records
        .into_iter()
        .map(spreadsheet_command_from_record)
        .collect::<Result<Vec<_>, _>>()?;
    if commands.is_empty() {
        return Err(AppError::BadRequest(
            "该 Spreadsheet 历史条目不包含可重放的语义 command".into(),
        ));
    }
    let before =
        load_spreadsheet_from_snapshot_key(state, user, id, &entry.before_snapshot_key).await?;
    let mut engine =
        SpreadsheetEngine::new(before, source_base_revision).map_err(spreadsheet_engine_error)?;
    engine
        .execute(SpreadsheetCommandBatch {
            base_revision: source_base_revision,
            commands,
        })
        .map_err(spreadsheet_engine_error)?;
    let change_set = match history.action {
        HistoryAction::Undo => engine.undo().map_err(spreadsheet_engine_error)?,
        HistoryAction::Redo => {
            engine.undo().map_err(spreadsheet_engine_error)?;
            engine.redo().map_err(spreadsheet_engine_error)?
        }
    };
    crate::collection::check_candidate(state, id, engine.model()).await?;
    let ArtifactPayload::Spreadsheet(current) = head else {
        return Err(AppError::VersionConflict);
    };
    crate::smart_reference::capture(current)
        .check(state, user, id, engine.model())
        .await?;
    let smart = crate::smart_automation::Plan::prepare(
        state,
        id,
        &user.id,
        &crate::smart_automation::capture(current),
        engine.model(),
        false,
    )
    .await?;
    let revision = u64::try_from(
        expected_version
            .checked_add(1)
            .ok_or_else(|| AppError::Internal("Spreadsheet revision 溢出".into()))?,
    )
    .map_err(|_| AppError::Internal("Spreadsheet revision 超出协议范围".into()))?;
    let artifact = artifact_for(
        id,
        revision,
        ArtifactPayload::Spreadsheet(engine.into_model()),
    )?;
    let bytes = serde_json::to_vec(&artifact).map_err(|error| {
        AppError::Internal(format!("序列化 Spreadsheet Artifact 失败：{error}"))
    })?;
    let version = i64::try_from(revision)
        .map_err(|_| AppError::Internal("Spreadsheet revision 超出服务端范围".into()))?;
    let snapshot_key = crate::document_support::artifact_snapshot_key(id, version);
    let digest = crate::store::put_verified(state.store.as_ref(), &snapshot_key, &bytes).await?;
    let referenced_assets = artifact.payload.asset_references();

    let changed_entities = entity_keys(&change_set.invalidation);
    let mutation_records = change_set
        .mutations
        .iter()
        .map(mutation_record)
        .collect::<Result<Vec<_>, AppError>>()?;
    let mut events = change_set
        .mutations
        .iter()
        .enumerate()
        .map(|(index, mutation)| {
            Ok(DomainEventRecord {
                event_id: crate::events::transaction_event_id(
                    id,
                    transaction_id,
                    revision,
                    &index.to_string(),
                ),
                type_id: event_type_id(mutation).into(),
                payload: event_payload(mutation),
            })
        })
        .collect::<Result<Vec<_>, AppError>>()?;
    events.push(DomainEventRecord {
        event_id: crate::events::transaction_event_id(id, transaction_id, revision, "history"),
        type_id: "spreadsheet.historyApplied".into(),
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
    transaction_kernel::stamp_events(&mut events, &user.id);
    let commands_json = serde_json::to_string(&transaction.commands)
        .map_err(|error| AppError::Internal(format!("事务记录序列化失败：{error}")))?;
    let committed = transaction_kernel::commit_history_with_schedule(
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
        Some(db::SheetSchedule { smart, coordinates }),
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
            mutations: mutation_records,
            events,
        },
        document: committed,
        can_undo,
        can_redo,
    }))
}

async fn load_spreadsheet_from_snapshot_key(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    snapshot_key: &str,
) -> Result<oo_schema::SpreadsheetModel, AppError> {
    // Re-check ownership before reading an immutable object key supplied by
    // the server history row.
    let (meta, _) = load_artifact(state, user, id).await?;
    if meta.kind != ArtifactKind::Spreadsheet {
        return Err(AppError::UnsupportedArtifact(meta.kind));
    }
    let bytes =
        crate::artifact_routes::registered_bytes(state, id, snapshot_key, "snapshot").await?;
    let artifact: ArtifactEnvelope = serde_json::from_slice(&bytes).map_err(|error| {
        AppError::Internal(format!("历史 Spreadsheet Artifact JSON 无效：{error}"))
    })?;
    artifact
        .validate()
        .map_err(|error| AppError::Internal(format!("历史 Spreadsheet Artifact 无效：{error}")))?;
    if artifact.artifact_id != id {
        return Err(AppError::Internal(
            "历史 Spreadsheet Artifact id 不一致".into(),
        ));
    }
    match artifact.payload {
        ArtifactPayload::Spreadsheet(model) => Ok(model),
        _ => Err(AppError::Internal(
            "历史 snapshot 不是 Spreadsheet Artifact".into(),
        )),
    }
}

fn spreadsheet_command_from_record(record: CommandRecord) -> Result<SpreadsheetCommand, AppError> {
    if record.type_id == SPREADSHEET_HISTORY_TYPE_ID {
        // The typeId exists so clients can discover the history affordance;
        // it is an intent that `submit_history_transaction` resolves from the
        // durable transaction log, never a grid command payload.
        return Err(AppError::BadRequest(
            "spreadsheet.history 只能作为事务中的唯一 intent command 提交".into(),
        ));
    }
    let command: SpreadsheetCommand = serde_json::from_value(record.payload)
        .map_err(|error| AppError::BadRequest(format!("Spreadsheet command 无效：{error}")))?;
    let expected_type_id = command.type_id();
    if record.type_id != expected_type_id {
        return Err(AppError::BadRequest(format!(
            "命令 typeId {} 与 payload 不符，应为 {expected_type_id}",
            record.type_id
        )));
    }
    Ok(command)
}

/// Stable wire identity for a grid mutation. The engine keeps mutations as
/// inverse-capable structs; the public protocol surface names them here.
fn event_type_id(mutation: &SpreadsheetMutation) -> &'static str {
    match mutation {
        SpreadsheetMutation::MediaChanged { .. } => "spreadsheet.mediaChanged",
        SpreadsheetMutation::ChartChanged { .. } => "spreadsheet.chartChanged",
        SpreadsheetMutation::SheetChanged { .. } => "spreadsheet.sheetChanged",
        SpreadsheetMutation::CellChanged { .. } => "spreadsheet.cellChanged",
        SpreadsheetMutation::RangeChanged { .. } => "spreadsheet.rangeChanged",
        SpreadsheetMutation::PaneChanged { .. } => "spreadsheet.paneChanged",
        SpreadsheetMutation::FilterChanged { .. } => "spreadsheet.filterChanged",
        SpreadsheetMutation::FilterColumnsChanged { .. } => "spreadsheet.filterColumnsChanged",
        SpreadsheetMutation::CalculationModeChanged { .. } => "spreadsheet.calculationModeChanged",
        SpreadsheetMutation::NamedRangesChanged { .. } => "spreadsheet.namedRangesChanged",
        SpreadsheetMutation::ActiveSheetChanged { .. } => "spreadsheet.activeSheetChanged",
        SpreadsheetMutation::RowDimensionsChanged { .. } => "spreadsheet.rowDimensionsChanged",
        SpreadsheetMutation::ColumnDimensionsChanged { .. } => {
            "spreadsheet.columnDimensionsChanged"
        }
        SpreadsheetMutation::ConditionalFormatUpserted { .. } => {
            "spreadsheet.conditionalFormatUpserted"
        }
        SpreadsheetMutation::ConditionalFormatRemoved { .. } => {
            "spreadsheet.conditionalFormatRemoved"
        }
        SpreadsheetMutation::DataValidationUpserted { .. } => "spreadsheet.dataValidationUpserted",
        SpreadsheetMutation::DataValidationRemoved { .. } => "spreadsheet.dataValidationRemoved",
        SpreadsheetMutation::OutlineGroupsChanged { .. } => "spreadsheet.outlineGroupsChanged",
    }
}

fn event_payload(mutation: &SpreadsheetMutation) -> serde_json::Value {
    match mutation {
        SpreadsheetMutation::MediaChanged {
            sheet_id,
            before,
            after,
            ..
        } => serde_json::json!({
            "sheetId": sheet_id, "mediaId": after.as_ref().or(before.as_ref()).map(|item| &item.id), "deleted": after.is_none(),
        }),
        SpreadsheetMutation::ChartChanged {
            sheet_id,
            before,
            after,
            ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "chartId": after.as_ref().or(before.as_ref()).map(|chart| &chart.id),
            "deleted": after.is_none(),
        }),
        SpreadsheetMutation::SheetChanged { sheet_id, .. } => serde_json::json!({
            "sheetId": sheet_id,
        }),
        SpreadsheetMutation::CellChanged { address, after, .. } => serde_json::json!({
            "sheetId": address.sheet_id,
            "row": address.row,
            "column": address.column,
            "after": after,
        }),
        SpreadsheetMutation::RangeChanged {
            sheet_id, range, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "range": range,
        }),
        SpreadsheetMutation::PaneChanged {
            sheet_id, after, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "after": after,
        }),
        SpreadsheetMutation::FilterChanged {
            sheet_id, after, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "after": after,
        }),
        SpreadsheetMutation::FilterColumnsChanged {
            sheet_id, after, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "after": after,
        }),
        SpreadsheetMutation::CalculationModeChanged { after, .. } => serde_json::json!({
            "after": after,
        }),
        SpreadsheetMutation::NamedRangesChanged { after, .. } => serde_json::json!({
            "after": after,
        }),
        SpreadsheetMutation::ActiveSheetChanged { after, .. } => serde_json::json!({
            "after": after,
        }),
        SpreadsheetMutation::RowDimensionsChanged {
            sheet_id, after, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "after": after,
        }),
        SpreadsheetMutation::ColumnDimensionsChanged {
            sheet_id, after, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "after": after,
        }),
        SpreadsheetMutation::ConditionalFormatUpserted { sheet_id, rule, .. } => {
            serde_json::json!({
                "sheetId": sheet_id,
                "ruleId": rule.id,
            })
        }
        SpreadsheetMutation::ConditionalFormatRemoved {
            sheet_id, rule_id, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "ruleId": rule_id,
        }),
        SpreadsheetMutation::DataValidationUpserted { sheet_id, rule, .. } => serde_json::json!({
            "sheetId": sheet_id,
            "ruleId": rule.id,
        }),
        SpreadsheetMutation::DataValidationRemoved {
            sheet_id, rule_id, ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "ruleId": rule_id,
        }),
        SpreadsheetMutation::OutlineGroupsChanged {
            sheet_id,
            axis,
            after,
            ..
        } => serde_json::json!({
            "sheetId": sheet_id,
            "axis": axis,
            "after": after,
        }),
    }
}

fn mutation_record(mutation: &SpreadsheetMutation) -> Result<MutationRecord, AppError> {
    Ok(MutationRecord {
        type_id: event_type_id(mutation).into(),
        payload: serde_json::to_value(mutation)
            .map_err(|error| AppError::Internal(format!("Mutation 序列化失败：{error}")))?,
    })
}

fn spreadsheet_engine_error(error: SpreadsheetEngineError) -> AppError {
    match error {
        SpreadsheetEngineError::RevisionConflict { .. } => AppError::VersionConflict,
        other => AppError::BadRequest(format!("Spreadsheet 事务无法应用：{other}")),
    }
}

fn refresh_filtered_snapshot() -> Invalidation {
    Invalidation {
        structure_changed: true,
        ..Default::default()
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
            entity_type: "spreadsheet.workbook".into(),
            entity_id: "workbook".into(),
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
