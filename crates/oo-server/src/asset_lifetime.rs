//! Offline backfill of retained snapshot asset references after migration 0014.
//! Never run while writers or garbage collectors are active.

use oo_schema::ArtifactEnvelope;
use sqlx::SqlitePool;

use crate::db;
use crate::error::AppError;
use crate::store::{get_verified, BlobStore};

pub async fn rebuild_snapshot_asset_references(
    pool: &SqlitePool,
    store: &dyn BlobStore,
) -> Result<usize, AppError> {
    let candidates = db::unindexed_artifact_snapshot_keys(pool).await?;
    let mut indexed = 0;
    for (artifact_id, snapshot_key) in candidates {
        let integrity = db::get_blob_integrity(pool, &snapshot_key).await?;
        let bytes = match integrity {
            Some(integrity) => get_verified(store, &snapshot_key, &integrity.checksum).await?,
            None => store.get(&snapshot_key).await?,
        };
        let artifact: ArtifactEnvelope = serde_json::from_slice(&bytes).map_err(|error| {
            AppError::Internal(format!("snapshot {snapshot_key} JSON 无效：{error}"))
        })?;
        artifact.validate().map_err(|error| {
            AppError::Internal(format!(
                "snapshot {snapshot_key} schema 无效：{error}；请先离线迁移 schema"
            ))
        })?;
        let meta = db::get_artifact(pool, &artifact_id)
            .await?
            .ok_or_else(|| AppError::NotFound(artifact_id.clone()))?;
        if artifact.artifact_id != artifact_id || artifact.kind != meta.kind {
            return Err(AppError::Internal(format!(
                "snapshot {snapshot_key} 与 Artifact 元数据不匹配"
            )));
        }
        let references = artifact.payload.asset_references();
        for reference in &references {
            let asset = db::get_artifact_asset(pool, &artifact_id, &reference.asset_id)
                .await?
                .ok_or_else(|| {
                    AppError::Internal(format!(
                        "snapshot {snapshot_key} 所需资产 {} 已丢失，请从备份恢复",
                        reference.asset_id
                    ))
                })?;
            let bytes = get_verified(store, &asset.object_key, &asset.checksum).await?;
            if i64::try_from(bytes.len()).ok() != Some(asset.size) {
                return Err(AppError::Internal(format!(
                    "资产 {} 大小与登记信息不匹配",
                    asset.asset_id
                )));
            }
        }
        let revision = i64::try_from(artifact.revision)
            .map_err(|_| AppError::Internal("snapshot revision 超出范围".into()))?;
        // Older history logs may retain a snapshot omitted by an earlier SQL
        // registry migration. Register its validated canonical revision first.
        db::register_artifact_snapshot(
            pool,
            &artifact_id,
            revision,
            &snapshot_key,
            meta.created_at,
        )
        .await?;
        let registered = db::get_artifact_snapshot(pool, &artifact_id, revision)
            .await?
            .ok_or_else(|| {
                AppError::Internal(format!(
                    "snapshot {snapshot_key} revision 与已登记版本不一致"
                ))
            })?;
        if registered.snapshot_key != snapshot_key {
            return Err(AppError::Internal(format!(
                "snapshot {snapshot_key} revision 已指向另一个不可变 snapshot"
            )));
        }
        db::index_snapshot_asset_references(pool, &artifact_id, &snapshot_key, &references).await?;
        indexed += 1;
    }
    Ok(indexed)
}
