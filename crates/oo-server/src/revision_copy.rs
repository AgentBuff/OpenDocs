//! Copy a retained payload, without importing a stale upload or inheriting
//! collaborators, comments, history, or unreferenced media from its source.
use crate::artifact_routes::{artifact_for, created_event, owned_meta, source_extension};
use crate::auth::CurrentUser;
use crate::db::{self, ArtifactMeta};
use crate::document_support::{artifact_snapshot_key, load_snapshot};
use crate::error::AppError;
use crate::{store, AppState};
use oo_schema::ArtifactPayload;
use std::collections::HashSet;

pub async fn copy(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    version: i64,
    tx_id: &str,
) -> Result<ArtifactMeta, AppError> {
    let source = owned_meta(state, user, id).await?;
    if let Some(meta) = replay(state, &source, version, tx_id).await? {
        return Ok(meta);
    }
    let payload = load_snapshot(state, user, id, version)
        .await?
        .artifact
        .payload;
    if source.kind != payload.kind() {
        return Err(AppError::Internal("历史版本与文件类型不一致".into()));
    }
    let copy_id = uuid::Uuid::new_v4().to_string();
    let mut keys = Vec::new();
    let result = publish(state, &source, version, tx_id, &copy_id, payload, &mut keys).await;
    if result.is_err() {
        // The commit outcome may be unknown. Only remove staged objects if
        // the database confirms that this particular file was never published.
        if matches!(db::get_artifact(&state.pool, &copy_id).await, Ok(None)) {
            for key in keys {
                if let Err(error) = state.store.delete(&key).await {
                    tracing::warn!(%error, "无法清理副本临时文件");
                }
            }
        }
        if let Some(meta) = replay(state, &source, version, tx_id).await? {
            return Ok(meta);
        }
    }
    result
}

async fn publish(
    state: &AppState,
    source: &ArtifactMeta,
    version: i64,
    tx_id: &str,
    copy_id: &str,
    mut payload: ArtifactPayload,
    keys: &mut Vec<String>,
) -> Result<ArtifactMeta, AppError> {
    // Copied workbook charts have independent identities. Preserve worksheet
    // ids, ranges and formulas so intra-workbook references remain valid.
    if let ArtifactPayload::Spreadsheet(book) = &mut payload {
        for sheet in &mut book.sheets {
            // A new file does not inherit the source's delivery targets.
            if let Some(table) = &mut sheet.metadata.smart_table {
                table.automations.clear();
                table.deleted_records.clear();
            }
            for item in &mut sheet.metadata.media {
                item.id = uuid::Uuid::new_v4().to_string();
            }
            for chart in &mut sheet.metadata.charts {
                chart.id = uuid::Uuid::new_v4().to_string();
            }
        }
    }
    let artifact = artifact_for(copy_id, 1, payload)?;
    let references = artifact.payload.asset_references();
    let snapshot = serde_json::to_vec(&artifact).map_err(|e| AppError::Internal(e.to_string()))?;
    let snapshot_key = artifact_snapshot_key(copy_id, 1);
    // The paginated PDF snapshot points to immutable source bytes. Preserve only
    // these bytes, never the annotation threads or their participants.
    let pdf = if matches!(&artifact.payload,ArtifactPayload::Whiteboard(board) if board.pdf_pages().is_some())
    {
        let keys = db::get_artifact_blob_keys(&state.pool, &source.id)
            .await?
            .ok_or_else(|| AppError::NotFound("PDF 原件不存在".into()))?;
        Some(crate::artifact_routes::pdf_bytes(state, &source.id, &keys.source_key).await?)
    } else {
        None
    };
    let source_key = format!(
        "{copy_id}/source.{}",
        if pdf.is_some() {
            "pdf"
        } else {
            source_extension(source.kind)
        }
    );
    keys.extend([source_key.clone(), snapshot_key.clone()]);
    // As for a new blank file there is no original upload. Allocate fresh
    // storage keys and stream one verified asset at a time before publishing.
    let mut assets = Vec::new();
    let mut seen = HashSet::new();
    for reference in &references {
        if !seen.insert(&reference.asset_id) {
            continue;
        }
        let mut asset = db::get_artifact_asset(&state.pool, &source.id, &reference.asset_id)
            .await?
            .ok_or_else(|| AppError::BadRequest("历史版本缺少所需资源，无法生成副本".into()))?;
        let bytes =
            store::get_verified(state.store.as_ref(), &asset.object_key, &asset.checksum).await?;
        if bytes.len() as i64 != asset.size {
            return Err(AppError::Internal("历史版本资源大小不一致".into()));
        }
        asset.artifact_id = copy_id.to_owned();
        asset.object_key = format!("{copy_id}/assets/{}", uuid::Uuid::new_v4());
        asset.ref_count = 0;
        asset.created_at = chrono::Utc::now();
        asset.updated_at = asset.created_at;
        keys.push(asset.object_key.clone());
        asset.checksum = store::put_verified(state.store.as_ref(), &asset.object_key, &bytes)
            .await?
            .checksum;
        assets.push(asset);
    }
    state
        .store
        .put(&source_key, pdf.as_deref().unwrap_or_default())
        .await?;
    state.store.put(&snapshot_key, &snapshot).await?;

    let title = if source.version == version {
        format!("{}（副本）", source.title)
    } else {
        format!("{}（版本 {version} 副本）", source.title)
    };
    let events = [created_event(copy_id, source.kind, &source.owner_id)];
    let mut tx = state.pool.begin().await?;
    let meta = db::insert_native_artifact(
        &mut tx,
        db::NewArtifact {
            id: copy_id,
            kind: source.kind,
            title: &title,
            owner_id: &source.owner_id,
            tenant_id: &source.tenant_id,
            size: pdf.as_ref().map_or(snapshot.len(), Vec::len) as i64,
            source_key: &source_key,
            snapshot_key: &snapshot_key,
            events: &events,
        },
        &snapshot,
    )
    .await?;
    if let Some(bytes) = pdf {
        db::register_blob_integrity(
            &mut *tx,
            copy_id,
            &source_key,
            "source",
            &store::checksum(&bytes),
            bytes.len() as i64,
        )
        .await?;
    }
    sqlx::query("INSERT INTO artifact_revision_copies (source_id,version,actor_id,transaction_id,copy_id) VALUES (?,?,?,?,?)")
            .bind(&source.id).bind(version).bind(&source.owner_id).bind(tx_id).bind(copy_id).execute(&mut *tx).await?;
    for asset in assets {
        db::register_asset(&mut tx, &asset).await?;
    }
    db::set_asset_references_in_transaction(&mut tx, copy_id, &snapshot_key, &references).await?;
    tx.commit().await?;
    Ok(meta)
}

async fn replay(
    state: &AppState,
    source: &ArtifactMeta,
    version: i64,
    tx_id: &str,
) -> Result<Option<ArtifactMeta>, AppError> {
    let prior: Option<(i64,String)> = sqlx::query_as("SELECT version,copy_id FROM artifact_revision_copies WHERE source_id=? AND actor_id=? AND transaction_id=?")
        .bind(&source.id).bind(&source.owner_id).bind(tx_id).fetch_optional(&state.pool).await?;
    let Some((previous, id)) = prior else {
        return Ok(None);
    };
    if previous != version {
        return Err(AppError::VersionConflict);
    }
    let meta = db::get_artifact(&state.pool, &id)
        .await?
        .ok_or_else(|| AppError::NotFound("副本不存在".into()))?;
    if meta.owner_id != source.owner_id {
        return Err(AppError::Forbidden);
    }
    Ok(Some(meta))
}
