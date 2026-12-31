#![cfg(feature = "encrypted-storage")]

use oo_server::{
    db,
    store::{BlobStore, LocalFsStore},
};
use std::{env, fs, path::Path, process::Command};

const SECRET: &str = "private-entry-check-4769918";

#[test]
fn encrypted_storage_reopens_only_with_correct_keys() {
    let root = env::temp_dir().join(format!("oo-encrypted-{}", uuid::Uuid::new_v4()));
    fs::create_dir(&root).unwrap();
    for (name, pair) in [("good", [1, 2]), ("wrong", [3, 4])] {
        fs::write(root.join(name), [[pair[0]; 32], [pair[1]; 32]].concat()).unwrap();
    }
    for (phase, key) in [
        ("create", "good"),
        ("reject", "wrong"),
        ("reject", ""),
        ("read", "good"),
    ] {
        let mut cmd = Command::new(env::current_exe().unwrap());
        cmd.args(["--ignored", "--exact", "storage_process"])
            .env("OO_TEST_ROOT", &root)
            .env("OO_TEST_PHASE", phase)
            .env_remove("OO_STORAGE_KEY_FILE");
        if !key.is_empty() {
            cmd.env("OO_STORAGE_KEY_FILE", root.join(key));
        }
        assert!(cmd.status().unwrap().success(), "{phase} {key}");
    }
    fs::remove_dir_all(root).unwrap();
}

fn verify_disk(path: &Path) {
    let bytes = fs::read(path).unwrap();
    assert!(!bytes.starts_with(b"SQLite format 3"));
    assert!(!bytes.windows(SECRET.len()).any(|w| w == SECRET.as_bytes()));
}

// One process per startup so the application never has to reload live keys.
#[tokio::test]
#[ignore]
async fn storage_process() {
    let Ok(root) = env::var("OO_TEST_ROOT") else {
        return;
    };
    let phase = env::var("OO_TEST_PHASE").unwrap();
    let dir = Path::new(&root);
    let db = db::connect_online(&format!("sqlite://{root}/office.db"), "wal").await;
    let store = LocalFsStore::new(dir.join("blobs")).await;
    if phase == "reject" {
        assert!(db.is_err());
        assert!(store.is_err());
        return;
    }
    let db = db.unwrap();
    let store = store.unwrap();
    if phase == "create" {
        sqlx::query("CREATE TABLE answers(answer TEXT NOT NULL)")
            .execute(&db)
            .await
            .unwrap();
        sqlx::query("INSERT INTO answers VALUES (?)")
            .bind(SECRET)
            .execute(&db)
            .await
            .unwrap();
        store.put("sheet.json", SECRET.as_bytes()).await.unwrap();
        verify_disk(&dir.join("office.db-wal"));
        let artifact = oo_schema::ArtifactEnvelope::new(
            "sample",
            oo_schema::ArtifactPayload::Spreadsheet(oo_schema::SpreadsheetModel {
                sheets: vec![oo_schema::SheetModel {
                    id: "s".into(),
                    name: SECRET.into(),
                    ..Default::default()
                }],
                ..Default::default()
            }),
        );
        let mut old = serde_json::to_value(artifact).unwrap();
        old["schemaVersion"] = 35.into();
        old["revision"] = 1.into();
        let original = serde_json::to_vec(&old).unwrap();
        let key = "sample/artifacts/1.json";
        store.put(key, &original).await.unwrap();
        assert!(Command::new(env!("CARGO_BIN_EXE_migrate-artifact-schema"))
            .arg(dir)
            .arg("--apply")
            .status()
            .unwrap()
            .success());
        let backups = LocalFsStore::new(dir.join("schema-backup")).await.unwrap();
        assert_eq!(backups.get(key).await.unwrap(), original);
        let restored: serde_json::Value =
            serde_json::from_slice(&store.get(key).await.unwrap()).unwrap();
        assert_eq!(restored["schemaVersion"], oo_schema::CURRENT_SCHEMA_VERSION);
        verify_disk(&dir.join("schema-backup").join(key));
        verify_disk(&dir.join("blobs").join(key));
    }
    let value: String = sqlx::query_scalar("SELECT answer FROM answers")
        .fetch_one(&db)
        .await
        .unwrap();
    assert_eq!(value, SECRET);
    assert_eq!(store.get("sheet.json").await.unwrap(), SECRET.as_bytes());
    db.close().await;
    verify_disk(&dir.join("office.db"));
    verify_disk(&dir.join("blobs/sheet.json"));
}
