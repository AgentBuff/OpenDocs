use oo_schema::{ArtifactEnvelope, ArtifactPayload, DocumentModel, CURRENT_SCHEMA_VERSION};
use std::{path::PathBuf, process::Command};

struct Fixture(PathBuf);
impl Drop for Fixture {
    fn drop(&mut self) {
        std::fs::remove_dir_all(&self.0).ok();
    }
}

#[test]
fn cli_migrates_only_revision_snapshots_and_never_interprets_imported_source_json() {
    let root =
        Fixture(std::env::temp_dir().join(format!("oo-migration-scope-{}", uuid::Uuid::new_v4())));
    let mut artifact =
        ArtifactEnvelope::new("doc", ArtifactPayload::Document(DocumentModel::empty()));
    artifact.revision = 1;
    let mut old = serde_json::to_value(&artifact).unwrap();
    old["schemaVersion"] = 11.into();
    let old = serde_json::to_vec(&old).unwrap();
    let source = br#"{"schemaVersion":10,"root":"topic","nodes":[]}"#;
    let files: Vec<(&str, &[u8])> = vec![
        ("doc/artifacts/1.json", &old),
        ("doc/source.json", &old),
        ("doc/source.mindmap.json", source),
        ("doc/assets/payload.json", &old),
        ("doc/artifacts/01.json", &old),
    ];
    for (key, bytes) in &files {
        let path = root.0.join("blobs").join(key);
        std::fs::create_dir_all(path.parent().unwrap()).unwrap();
        std::fs::write(path, bytes).unwrap();
    }
    let backup = root.0.join("schema-backup/doc/artifacts/1.json");
    std::fs::create_dir_all(backup.parent().unwrap()).unwrap();
    let earlier_backup = br#"{"schemaVersion":7}"#;
    std::fs::write(&backup, earlier_backup).unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_migrate-artifact-schema"))
        .arg(&root.0)
        .arg("--apply")
        .output()
        .unwrap();
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(String::from_utf8_lossy(&output.stdout).contains("已迁移 1 个、跳过 4 个、失败 0 个"));
    let migrated: ArtifactEnvelope =
        serde_json::from_slice(&std::fs::read(root.0.join("blobs/doc/artifacts/1.json")).unwrap())
            .unwrap();
    assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
    assert_eq!(std::fs::read(&backup).unwrap(), earlier_backup);
    assert_eq!(
        std::fs::read(backup.with_extension(format!("{}.json", oo_server::store::checksum(&old))))
            .unwrap(),
        old
    );
    for (key, bytes) in files.iter().skip(1) {
        assert_eq!(
            std::fs::read(root.0.join("blobs").join(key)).unwrap(),
            *bytes,
            "{key}"
        );
        assert!(!root.0.join("schema-backup").join(key).exists(), "{key}");
    }
    let again = Command::new(env!("CARGO_BIN_EXE_migrate-artifact-schema"))
        .arg(&root.0)
        .arg("--apply")
        .output()
        .unwrap();
    assert!(again.status.success());
    assert!(String::from_utf8_lossy(&again.stdout).contains("已迁移 0 个"));
}
