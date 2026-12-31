//! Offline migration of canonical `<artifact-id>/artifacts/<revision>.json` snapshots.
//!
//! Usage: `cargo run -p oo-server --bin migrate-artifact-schema -- <data-dir> --apply`
//! Without `--apply` the command only reports candidates. Before every write it copies the
//! original JSON outside BlobStore to `<data-dir>/schema-backup/`, then atomically replaces
//! the snapshot through LocalFsStore. The running API must be stopped while this tool executes.

use std::path::{Path, PathBuf};
use std::sync::Arc;

use oo_schema::{
    migrate_artifact_v10_to_v11, migrate_artifact_v11_to_v12, migrate_artifact_v12_to_v13,
    migrate_artifact_v13_to_v14, migrate_artifact_v14_to_v15, migrate_artifact_v15_to_v16,
    migrate_artifact_v16_to_v17, migrate_artifact_v17_to_v18, migrate_artifact_v18_to_v19,
    migrate_artifact_v19_to_v20, migrate_artifact_v1_to_v3, migrate_artifact_v20_to_v21,
    migrate_artifact_v21_to_v22, migrate_artifact_v22_to_v23, migrate_artifact_v23_to_v24,
    migrate_artifact_v24_to_v25, migrate_artifact_v25_to_v26, migrate_artifact_v26_to_v27,
    migrate_artifact_v27_to_v28, migrate_artifact_v28_to_v29, migrate_artifact_v29_to_v30,
    migrate_artifact_v2_to_v3, migrate_artifact_v30_to_v31, migrate_artifact_v31_to_v32,
    migrate_artifact_v32_to_v33, migrate_artifact_v33_to_v34, migrate_artifact_v34_to_v35,
    migrate_artifact_v35_to_v36, migrate_artifact_v3_to_v4, migrate_artifact_v4_to_v5,
    migrate_artifact_v5_to_v6, migrate_artifact_v6_to_v7, migrate_artifact_v7_to_v8,
    migrate_artifact_v8_to_v9, migrate_artifact_v9_to_v10, ArtifactEnvelope,
    CURRENT_SCHEMA_VERSION,
};
use oo_server::db;
use oo_server::store::{checksum, BlobStore, LocalFsStore};
use serde_json::Value;
use sqlx::SqlitePool;

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut data_dir = std::env::var("OO_DATA_DIR").unwrap_or_else(|_| "./data".into());
    let mut apply = false;
    let mut artifact_id = None;
    let mut arguments = std::env::args().skip(1);
    while let Some(argument) = arguments.next() {
        if argument == "--apply" {
            apply = true;
        } else if argument == "--artifact-id" {
            artifact_id = Some(
                arguments
                    .next()
                    .ok_or("--artifact-id 需要提供 artifact id")?,
            );
        } else if argument == "--help" || argument == "-h" {
            println!("用法：migrate-artifact-schema [data-dir] [--artifact-id <id>] --apply");
            return Ok(());
        } else {
            data_dir = argument;
        }
    }

    let store = Arc::new(LocalFsStore::new(format!("{data_dir}/blobs")).await?);
    // Standalone file migrations remain supported. A running installation
    // must keep its existing integrity metadata in sync with the new bytes.
    let database_path = PathBuf::from(&data_dir).join("open-office.db");
    let pool = if apply && database_path.is_file() {
        Some(db::connect(&format!("sqlite://{}", database_path.display())).await?)
    } else {
        None
    };
    let backup_root = PathBuf::from(&data_dir).join("schema-backup");
    let mut migrated = 0usize;
    let mut skipped = 0usize;
    let mut failed = 0usize;

    for key in store.list("").await? {
        let Some((snapshot_artifact_id, _)) = canonical_snapshot_identity(&key) else {
            skipped += 1;
            continue;
        };
        if let Some(artifact_id) = artifact_id.as_deref() {
            if snapshot_artifact_id != artifact_id {
                skipped += 1;
                continue;
            }
        }
        let bytes = store.get(&key).await?;
        let raw: Value = match serde_json::from_slice(&bytes) {
            Ok(raw) => raw,
            Err(error) => {
                eprintln!("跳过 {key}：不是 JSON Artifact（{error}）");
                skipped += 1;
                continue;
            }
        };
        let version = raw.get("schemaVersion").and_then(Value::as_u64);
        if !version.is_some_and(|version| (1..u64::from(CURRENT_SCHEMA_VERSION)).contains(&version))
        {
            skipped += 1;
            continue;
        }
        let migrated_result = match version {
            Some(1) => migrate_artifact_v1_to_v3(raw),
            Some(2) => migrate_artifact_v2_to_v3(raw),
            Some(3) => migrate_artifact_v3_to_v4(raw),
            Some(4) => migrate_artifact_v4_to_v5(raw),
            Some(5) => migrate_artifact_v5_to_v6(raw),
            Some(6) => migrate_artifact_v6_to_v7(raw),
            Some(7) => migrate_artifact_v7_to_v8(raw),
            Some(8) => migrate_artifact_v8_to_v9(raw),
            Some(9) => migrate_artifact_v9_to_v10(raw),
            Some(10) => migrate_artifact_v10_to_v11(raw),
            Some(11) => migrate_artifact_v11_to_v12(raw),
            Some(12) => migrate_artifact_v12_to_v13(raw),
            Some(13) => migrate_artifact_v13_to_v14(raw),
            Some(14) => migrate_artifact_v14_to_v15(raw),
            Some(15) => migrate_artifact_v15_to_v16(raw),
            Some(16) => migrate_artifact_v16_to_v17(raw),
            Some(17) => migrate_artifact_v17_to_v18(raw),
            Some(18) => migrate_artifact_v18_to_v19(raw),
            Some(19) => migrate_artifact_v19_to_v20(raw),
            Some(20) => migrate_artifact_v20_to_v21(raw),
            Some(21) => migrate_artifact_v21_to_v22(raw),
            Some(22) => migrate_artifact_v22_to_v23(raw),
            Some(23) => migrate_artifact_v23_to_v24(raw),
            Some(24) => migrate_artifact_v24_to_v25(raw),
            Some(25) => migrate_artifact_v25_to_v26(raw),
            Some(35) => migrate_artifact_v35_to_v36(raw),
            Some(34) => migrate_artifact_v34_to_v35(raw),
            Some(33) => migrate_artifact_v33_to_v34(raw),
            Some(32) => migrate_artifact_v32_to_v33(raw),
            Some(31) => migrate_artifact_v31_to_v32(raw),
            Some(30) => migrate_artifact_v30_to_v31(raw),
            Some(29) => migrate_artifact_v29_to_v30(raw),
            Some(28) => migrate_artifact_v28_to_v29(raw),
            Some(27) => migrate_artifact_v27_to_v28(raw),
            Some(26) => migrate_artifact_v26_to_v27(raw),
            _ => unreachable!(),
        };
        let migrated_artifact = match migrated_result {
            Ok(artifact) => artifact,
            Err(error) => {
                eprintln!("迁移失败 {key}：{error}");
                failed += 1;
                continue;
            }
        };
        if apply {
            if let Err(error) = apply_snapshot_migration(
                pool.as_ref(),
                store.as_ref(),
                &backup_root,
                &key,
                &bytes,
                &migrated_artifact,
            )
            .await
            {
                eprintln!("迁移失败 {key}：{error}");
                failed += 1;
                continue;
            }
        }
        migrated += 1;
    }

    if !apply {
        println!("检查完成：可迁移 {migrated} 个、跳过 {skipped} 个、失败 {failed} 个；传入 --apply 才会写入。");
    } else {
        println!("迁移完成：已迁移 {migrated} 个、跳过 {skipped} 个、失败 {failed} 个；原始文件位于 {}/schema-backup。", data_dir);
    }
    if failed > 0 {
        return Err("存在迁移失败的 snapshot，未完成切换".into());
    }
    Ok(())
}

/// Match exactly the key produced by document_support::artifact_snapshot_key.
/// Imported source JSON, exchange files, asset JSON and nested backup paths are not snapshots.
fn canonical_snapshot_identity(key: &str) -> Option<(&str, u64)> {
    let mut parts = key.split('/');
    let artifact_id = parts.next()?;
    if artifact_id.is_empty() || matches!(artifact_id, "." | "..") || parts.next()? != "artifacts" {
        return None;
    }
    let stem = parts.next()?.strip_suffix(".json")?;
    if parts.next().is_some() {
        return None;
    }
    let revision: i64 = stem.parse().ok()?;
    (revision > 0 && revision.to_string() == stem).then_some((artifact_id, revision as u64))
}

async fn apply_snapshot_migration(
    pool: Option<&SqlitePool>,
    store: &dyn BlobStore,
    backup_root: &Path,
    snapshot_key: &str,
    original: &[u8],
    artifact: &ArtifactEnvelope,
) -> Result<(), Box<dyn std::error::Error>> {
    let (artifact_id, revision) = canonical_snapshot_identity(snapshot_key)
        .ok_or("迁移只允许 canonical artifacts/<revision>.json snapshot，禁止写入来源文件")?;
    if artifact_id != artifact.artifact_id || revision != artifact.revision {
        return Err("snapshot 路径与 Artifact id/revision 不匹配".into());
    }
    let mut tracked_artifact = false;
    if let Some(pool) = pool {
        if let Some(integrity) = db::get_blob_integrity(pool, snapshot_key).await? {
            if integrity.artifact_id != artifact.artifact_id || integrity.object_kind != "snapshot"
            {
                return Err("snapshot integrity 与 Artifact 不匹配".into());
            }
            if checksum(original) != integrity.checksum
                || i64::try_from(original.len()).ok() != Some(integrity.size)
            {
                return Err(
                    "原 snapshot checksum/size 不匹配；先从备份恢复，禁止重新认证损坏对象".into(),
                );
            }
            tracked_artifact = true;
        }
        if let Some(meta) = db::get_artifact(pool, &artifact.artifact_id).await? {
            let revision = i64::try_from(artifact.revision)?;
            if meta.kind != artifact.kind || revision <= 0 || revision > meta.version {
                return Err("snapshot kind/revision 与 Artifact 元数据边界不匹配".into());
            }
            if let Some(registered) =
                db::get_artifact_snapshot(pool, &artifact.artifact_id, revision).await?
            {
                if registered.snapshot_key != snapshot_key {
                    return Err("snapshot revision 已登记为其他对象".into());
                }
                if !tracked_artifact
                    && serde_json::from_slice::<serde_json::Value>(original)?["schemaVersion"]
                        .as_u64()
                        .is_some_and(|version| version >= 34)
                {
                    return Err("原 snapshot 缺少校验记录；先从独立可信备份恢复".into());
                }
                tracked_artifact = true;
            }
        }
    }
    let bytes = serde_json::to_vec_pretty(artifact)?;
    // Use the same authenticated storage as live blobs, including temporary writes.
    // Preserve the oldest backup, and keep later originals separately by digest.
    let backups = LocalFsStore::new(backup_root).await?;
    let key = match backups.get(snapshot_key).await {
        Ok(previous) if previous != original => {
            format!(
                "{}.{}.json",
                snapshot_key.trim_end_matches(".json"),
                checksum(original)
            )
        }
        Ok(_) | Err(oo_server::store::StoreError::NotFound(_)) => snapshot_key.to_owned(),
        Err(error) => return Err(error.into()),
    };
    backups.put(&key, original).await?;
    if backups.get(&key).await? != original {
        return Err("迁移备份回读不一致".into());
    }
    store.put(snapshot_key, &bytes).await?;
    if let Some(pool) = pool.filter(|_| tracked_artifact) {
        if let Err(error) = db::register_blob_integrity(
            pool,
            &artifact.artifact_id,
            snapshot_key,
            "snapshot",
            &checksum(&bytes),
            i64::try_from(bytes.len())?,
        )
        .await
        {
            // SQLite and the filesystem have no shared transaction. Keep the
            // original checksum authoritative if its metadata update fails.
            store.put(snapshot_key, original).await?;
            return Err(error.into());
        }
    }
    // This offline format rewrite never advances the Artifact revision or
    // changes snapshot registry/history keys. Asset backfill is a separate step.
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{ArtifactPayload, DocumentModel};
    use oo_server::asset_lifetime::rebuild_snapshot_asset_references;

    #[test]
    fn selects_only_exact_canonical_snapshot_paths() {
        assert_eq!(
            canonical_snapshot_identity("doc/artifacts/1.json"),
            Some(("doc", 1))
        );
        for key in [
            "doc/source.json",
            "doc/source.mindmap.json",
            "doc/assets/1.json",
            "doc/artifacts/source.json",
            "doc/artifacts/0.json",
            "doc/artifacts/-1.json",
            "doc/artifacts/+1.json",
            "doc/artifacts/01.json",
            "doc/artifacts/1.json/extra",
            "backup/doc/artifacts/1.json",
            "/artifacts/1.json",
            "../artifacts/1.json",
        ] {
            assert_eq!(canonical_snapshot_identity(key), None, "{key}");
        }
    }

    #[tokio::test]
    async fn rejects_writing_source_json_even_if_it_contains_a_valid_artifact() {
        let fixture = fixture().await;
        for key in [
            "old-doc/source.json",
            "old-doc/source.mindmap.json",
            "old-doc/assets/source.json",
        ] {
            fixture.store.put(key, &fixture.original).await.unwrap();
            let result = apply_snapshot_migration(
                None,
                &fixture.store,
                &fixture.root.join("schema-backup"),
                key,
                &fixture.original,
                &fixture.artifact,
            )
            .await;
            assert!(result.unwrap_err().to_string().contains("禁止写入来源文件"));
            assert_eq!(fixture.store.get(key).await.unwrap(), fixture.original);
            assert!(!fixture.root.join("schema-backup").join(key).exists());
        }
    }

    struct Fixture {
        pool: SqlitePool,
        store: LocalFsStore,
        root: PathBuf,
        artifact: ArtifactEnvelope,
        original: Vec<u8>,
    }

    impl Drop for Fixture {
        fn drop(&mut self) {
            std::fs::remove_dir_all(&self.root).ok();
        }
    }

    async fn fixture() -> Fixture {
        let root =
            std::env::temp_dir().join(format!("oo-schema-integrity-{}", uuid::Uuid::new_v4()));
        let store = LocalFsStore::new(root.join("blobs")).await.unwrap();
        let pool = db::connect("sqlite::memory:").await.unwrap();
        let mut model = DocumentModel::empty();
        let block: oo_schema::DocumentBlock = serde_json::from_value(serde_json::json!({
            "id": "image", "kind": {"type": "image"},
            "data": {"type": "image", "data": {"assetId": "image-asset"}}
        }))
        .unwrap();
        model.root.push(block.id.clone());
        model.blocks.push(block);
        let mut artifact = ArtifactEnvelope::new("old-doc", ArtifactPayload::Document(model));
        artifact.revision = 1;
        let mut old = serde_json::to_value(&artifact).unwrap();
        old["schemaVersion"] = Value::from(7);
        let original = serde_json::to_vec(&old).unwrap();
        db::insert_artifact(
            &pool,
            db::NewArtifact {
                id: "old-doc",
                kind: db::ArtifactKind::Document,
                title: "Old",
                owner_id: "user-1",
                tenant_id: "tenant-1",
                size: 0,
                source_key: "old-doc/source.docx",
                snapshot_key: "old-doc/artifacts/1.json",
                events: &[],
            },
        )
        .await
        .unwrap();
        store
            .put("old-doc/artifacts/1.json", &original)
            .await
            .unwrap();
        db::register_blob_integrity(
            &pool,
            "old-doc",
            "old-doc/artifacts/1.json",
            "snapshot",
            &checksum(&original),
            original.len() as i64,
        )
        .await
        .unwrap();
        let image = b"image bytes";
        store.put("old-doc/assets/image", image).await.unwrap();
        let now = chrono::Utc::now();
        db::insert_artifact_asset(
            &pool,
            &db::ArtifactAsset {
                artifact_id: "old-doc".into(),
                asset_id: "image-asset".into(),
                object_key: "old-doc/assets/image".into(),
                content_type: "image/png".into(),
                file_name: "image.png".into(),
                checksum: checksum(image),
                size: image.len() as i64,
                ref_count: 0,
                created_at: now,
                updated_at: now,
            },
        )
        .await
        .unwrap();
        Fixture {
            pool,
            store,
            root,
            artifact,
            original,
        }
    }

    #[tokio::test]
    async fn schema_migration_refreshes_verified_integrity_then_backfills_history_assets() {
        let fixture = fixture().await;
        let mut current =
            ArtifactEnvelope::new("old-doc", ArtifactPayload::Document(DocumentModel::empty()));
        current.revision = 2;
        let mut old = serde_json::to_value(&current).unwrap();
        old["schemaVersion"] = Value::from(7);
        let original_current = serde_json::to_vec(&old).unwrap();
        fixture
            .store
            .put("old-doc/artifacts/2.json", &original_current)
            .await
            .unwrap();
        db::commit_artifact_transaction(
            &fixture.pool,
            db::ArtifactTransactionCommit {
                id: "old-doc",
                expected_version: 1,
                snapshot_key: "old-doc/artifacts/2.json",
                transaction_id: "remove-image",
                author_id: "dev-user",
                client_actor_id: "client",
                changed_entities: &["image".into()],
                structure_changed: true,
                origin: "local",
                commands_json: "[]",
                before_snapshot_key: "old-doc/artifacts/1.json",
                events: &[],
            },
        )
        .await
        .unwrap()
        .unwrap();
        db::register_blob_integrity(
            &fixture.pool,
            "old-doc",
            "old-doc/artifacts/2.json",
            "snapshot",
            &checksum(&original_current),
            original_current.len() as i64,
        )
        .await
        .unwrap();
        let meta = db::get_artifact(&fixture.pool, "old-doc").await.unwrap();
        let snapshots = db::list_artifact_snapshots(&fixture.pool, "old-doc")
            .await
            .unwrap();
        let history = db::get_artifact_history(&fixture.pool, "old-doc", false)
            .await
            .unwrap();
        let backup = fixture.root.join("schema-backup");
        let migrated_initial =
            migrate_artifact_v7_to_v8(serde_json::from_slice(&fixture.original).unwrap()).unwrap();
        let migrated_current =
            migrate_artifact_v7_to_v8(serde_json::from_slice(&original_current).unwrap()).unwrap();
        for (key, original, migrated) in [
            (
                "old-doc/artifacts/1.json",
                &fixture.original,
                &migrated_initial,
            ),
            (
                "old-doc/artifacts/2.json",
                &original_current,
                &migrated_current,
            ),
        ] {
            apply_snapshot_migration(
                Some(&fixture.pool),
                &fixture.store,
                &backup,
                key,
                original,
                migrated,
            )
            .await
            .unwrap();
            assert_eq!(tokio::fs::read(backup.join(key)).await.unwrap(), *original);
            let bytes = fixture.store.get(key).await.unwrap();
            let integrity = db::get_blob_integrity(&fixture.pool, key)
                .await
                .unwrap()
                .unwrap();
            assert_eq!(integrity.checksum, checksum(&bytes));
            assert_eq!(integrity.size, bytes.len() as i64);
            assert_eq!(
                serde_json::from_slice::<ArtifactEnvelope>(&bytes)
                    .unwrap()
                    .schema_version,
                CURRENT_SCHEMA_VERSION
            );
        }
        assert_eq!(
            db::get_artifact(&fixture.pool, "old-doc").await.unwrap(),
            meta
        );
        assert_eq!(
            db::list_artifact_snapshots(&fixture.pool, "old-doc")
                .await
                .unwrap(),
            snapshots
        );
        assert_eq!(
            db::get_artifact_history(&fixture.pool, "old-doc", false)
                .await
                .unwrap(),
            history
        );
        assert_eq!(
            rebuild_snapshot_asset_references(&fixture.pool, &fixture.store)
                .await
                .unwrap(),
            2
        );
        assert_eq!(
            db::get_artifact_asset(&fixture.pool, "old-doc", "image-asset")
                .await
                .unwrap()
                .unwrap()
                .ref_count,
            1
        );
        assert!(
            !db::delete_artifact_asset(&fixture.pool, "old-doc", "image-asset")
                .await
                .unwrap()
        );
    }

    #[tokio::test]
    async fn refuses_unsigned_v34_history_before_any_writes() {
        let fix = fixture().await;
        let key = "old-doc/artifacts/1.json";
        let mut old: Value = serde_json::from_slice(&fix.original).unwrap();
        old["schemaVersion"] = Value::from(34);
        let original = serde_json::to_vec(&old).unwrap();
        fix.store.put(key, &original).await.unwrap();
        sqlx::query("DELETE FROM artifact_blob_integrity WHERE object_key = ?")
            .bind(key)
            .execute(&fix.pool)
            .await
            .unwrap();
        let backup = fix.root.join("schema-backup");
        let err = apply_snapshot_migration(
            Some(&fix.pool),
            &fix.store,
            &backup,
            key,
            &original,
            &fix.artifact,
        )
        .await
        .unwrap_err();
        assert!(err.to_string().contains("缺少校验记录"));
        assert_eq!(fix.store.get(key).await.unwrap(), original);
        assert!(!backup.exists());
        assert!(db::get_blob_integrity(&fix.pool, key)
            .await
            .unwrap()
            .is_none());
    }

    #[tokio::test]
    async fn schema_migration_never_recertifies_corrupted_original_bytes() {
        let fixture = fixture().await;
        let mut corrupt: Value = serde_json::from_slice(&fixture.original).unwrap();
        corrupt["payload"]["data"]["blocks"][0]["data"]["data"]["alt"] =
            Value::String("tampered".into());
        let corrupt = serde_json::to_vec(&corrupt).unwrap();
        fixture
            .store
            .put("old-doc/artifacts/1.json", &corrupt)
            .await
            .unwrap();
        let before = db::get_blob_integrity(&fixture.pool, "old-doc/artifacts/1.json")
            .await
            .unwrap();
        let result = apply_snapshot_migration(
            Some(&fixture.pool),
            &fixture.store,
            &fixture.root.join("schema-backup"),
            "old-doc/artifacts/1.json",
            &corrupt,
            &fixture.artifact,
        )
        .await;
        assert!(result.unwrap_err().to_string().contains("checksum/size"));
        assert_eq!(
            fixture.store.get("old-doc/artifacts/1.json").await.unwrap(),
            corrupt
        );
        assert_eq!(
            db::get_blob_integrity(&fixture.pool, "old-doc/artifacts/1.json")
                .await
                .unwrap(),
            before
        );
        assert!(!fixture
            .root
            .join("schema-backup/old-doc/artifacts/1.json")
            .exists());
    }

    #[tokio::test]
    async fn schema_migration_checks_the_old_size_and_preserves_revision_boundaries() {
        let fixture = fixture().await;
        sqlx::query("UPDATE artifact_blob_integrity SET size = size + 1 WHERE object_key = ?")
            .bind("old-doc/artifacts/1.json")
            .execute(&fixture.pool)
            .await
            .unwrap();
        assert!(apply_snapshot_migration(
            Some(&fixture.pool),
            &fixture.store,
            &fixture.root.join("schema-backup"),
            "old-doc/artifacts/1.json",
            &fixture.original,
            &fixture.artifact
        )
        .await
        .unwrap_err()
        .to_string()
        .contains("checksum/size"));
        db::register_blob_integrity(
            &fixture.pool,
            "old-doc",
            "old-doc/artifacts/1.json",
            "snapshot",
            &checksum(&fixture.original),
            fixture.original.len() as i64,
        )
        .await
        .unwrap();
        let mut future = fixture.artifact.clone();
        future.revision = 2;
        assert!(apply_snapshot_migration(
            Some(&fixture.pool),
            &fixture.store,
            &fixture.root.join("schema-backup"),
            "old-doc/artifacts/1.json",
            &fixture.original,
            &future
        )
        .await
        .unwrap_err()
        .to_string()
        .contains("revision"));
        assert_eq!(
            db::get_artifact(&fixture.pool, "old-doc")
                .await
                .unwrap()
                .unwrap()
                .version,
            1
        );
        assert_eq!(
            fixture.store.get("old-doc/artifacts/1.json").await.unwrap(),
            fixture.original
        );
    }
    #[tokio::test]
    async fn schema_migration_restores_original_blob_if_integrity_update_fails() {
        let fixture = fixture().await;
        sqlx::query("CREATE TRIGGER reject_integrity_update BEFORE UPDATE OF checksum ON artifact_blob_integrity BEGIN SELECT RAISE(ABORT, 'simulated metadata failure'); END")
            .execute(&fixture.pool).await.unwrap();
        let before = db::get_blob_integrity(&fixture.pool, "old-doc/artifacts/1.json")
            .await
            .unwrap();
        let result = apply_snapshot_migration(
            Some(&fixture.pool),
            &fixture.store,
            &fixture.root.join("schema-backup"),
            "old-doc/artifacts/1.json",
            &fixture.original,
            &fixture.artifact,
        )
        .await;
        assert!(result
            .unwrap_err()
            .to_string()
            .contains("simulated metadata failure"));
        assert_eq!(
            fixture.store.get("old-doc/artifacts/1.json").await.unwrap(),
            fixture.original
        );
        assert_eq!(
            db::get_blob_integrity(&fixture.pool, "old-doc/artifacts/1.json")
                .await
                .unwrap(),
            before
        );
        assert_eq!(
            tokio::fs::read(fixture.root.join("schema-backup/old-doc/artifacts/1.json"))
                .await
                .unwrap(),
            fixture.original
        );
    }
}
