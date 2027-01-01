#![cfg(feature = "encrypted-storage")]

use oo_server::{
    db,
    store::{self, BlobStore, LocalFsStore},
};
use std::{
    env, fs,
    path::{Path, PathBuf},
    process::{Command, Output},
};

const SECRET: &str = "private-fill-001234567890123456";
const SNAPSHOT: &str = "sample/artifacts/1.json";
const POLICY: &str = r#"[{"sheetId":"sheet-1","column":0,"wholeRow":true,"assignedOnly":true,"writers":{"1":"private-fill-001234567890123456"}}]"#;
struct Fixture(PathBuf);
impl Drop for Fixture {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}
impl Fixture {
    async fn new() -> Self {
        let dir = env::temp_dir().join(format!("office copy-{}", uuid::Uuid::new_v4()));
        let this = Self(dir);
        let source = this.0.join("source");
        fs::create_dir_all(source.join("blobs/sample/artifacts")).unwrap();
        fs::create_dir_all(source.join("blobs/sample/assets")).unwrap();
        fs::create_dir_all(source.join("schema-backup/sample/artifacts")).unwrap();
        fs::write(this.0.join("key"), [[3; 32], [7; 32]].concat()).unwrap();
        fs::write(this.0.join("wrong"), [[9; 32], [8; 32]].concat()).unwrap();
        let db = db::connect_online(
            &format!("sqlite://{}/open-office.db", source.display()),
            "wal",
        )
        .await
        .unwrap();
        let snapshot = oo_schema::ArtifactEnvelope::new(
            "sample",
            oo_schema::ArtifactPayload::Spreadsheet(oo_schema::SpreadsheetModel {
                sheets: vec![oo_schema::SheetModel {
                    id: "sheet-1".into(),
                    name: SECRET.into(),
                    ..Default::default()
                }],
                ..Default::default()
            }),
        );
        let bytes = serde_json::to_vec(&snapshot).unwrap();
        let src = "sample/source.xlsx";
        let asset = "sample/assets/photo";
        let files = [
            (src, "source", b"".as_slice()),
            (SNAPSHOT, "snapshot", &bytes),
            (asset, "asset", SECRET.as_bytes()),
        ];
        db::insert_artifact(
            &db,
            db::NewArtifact {
                id: "sample",
                kind: oo_schema::ArtifactKind::Spreadsheet,
                title: SECRET,
                owner_id: "owner",
                tenant_id: "test",
                size: 0,
                source_key: src,
                snapshot_key: SNAPSHOT,
                events: &[],
            },
        )
        .await
        .unwrap();
        for (path, kind, data) in files {
            fs::write(source.join("blobs").join(path), data).unwrap();
            db::register_blob_integrity(
                &db,
                "sample",
                path,
                kind,
                &store::checksum(data),
                data.len() as i64,
            )
            .await
            .unwrap();
        }
        fs::write(source.join("schema-backup").join(SNAPSHOT), SECRET).unwrap();
        fs::write(source.join("blobs/unregistered"), SECRET).unwrap();
        sqlx::query("INSERT INTO spreadsheet_protections(artifact_id,version,rules_json,privacy_json) VALUES('sample', 2, '[]', ?)")
            .bind(POLICY).execute(&db).await.unwrap();
        sqlx::query("PRAGMA user_version=314")
            .execute(&db)
            .await
            .unwrap();
        db.close().await;
        this
    }
    fn run(&self, dest: &str, key: &str) -> Output {
        let mut cmd = Command::new(env!("CARGO_BIN_EXE_encrypt-office-copy"));
        cmd.current_dir(&self.0)
            .arg("source")
            .arg(dest)
            .env_remove("OO_DATABASE_URL")
            .env_remove("OO_STORAGE_KEY_FILE");
        if !key.is_empty() {
            cmd.env("OO_STORAGE_KEY_FILE", self.0.join(key));
        }
        let output = cmd.output().unwrap();
        assert!(!String::from_utf8_lossy(&output.stderr).contains(SECRET));
        assert!(!String::from_utf8_lossy(&output.stdout).contains(SECRET));
        assert!(!fs::read_dir(&self.0).unwrap().any(|f| f
            .unwrap()
            .file_name()
            .to_string_lossy()
            .starts_with(".office-copy-")));
        output
    }
}
fn contents(path: &Path) -> std::collections::BTreeMap<PathBuf, Vec<u8>> {
    let mut result = std::collections::BTreeMap::new();
    for f in fs::read_dir(path).unwrap() {
        let p = f.unwrap().path();
        if p.is_dir() {
            result.extend(contents(&p));
        } else {
            result.insert(p.clone(), fs::read(p).unwrap());
        }
    }
    result
}

#[tokio::test]
async fn copy_reopens_with_original_rows_and_encrypted_objects() {
    let f = Fixture::new().await;
    fs::write(f.0.join("source/.oo-write.lock"), []).unwrap();
    let before = contents(&f.0.join("source"));
    let output = f.run("encrypted", "key");
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert_eq!(before, contents(&f.0.join("source")));
    let encrypted = f.0.join("encrypted");
    for bytes in contents(&encrypted).values() {
        assert!(!bytes.starts_with(b"SQLite format 3"));
        assert!(!bytes.windows(SECRET.len()).any(|w| w == SECRET.as_bytes()));
    }
    assert!(!encrypted.join(".oo-write.lock").exists());
    let saved = contents(&encrypted);
    assert!(!f.run("encrypted", "wrong").status.success());
    assert_eq!(saved, contents(&encrypted));
    for key in ["key", "wrong"] {
        assert!(Command::new(env::current_exe().unwrap())
            .args(["--ignored", "--exact", "reopen_copy"])
            .env("OO_TEST_COPY_ROOT", &encrypted)
            .env("OO_TEST_COPY_PHASE", key)
            .env("OO_STORAGE_KEY_FILE", f.0.join(key))
            .status()
            .unwrap()
            .success());
    }
}

#[tokio::test]
#[ignore]
async fn reopen_copy() {
    let Some(root) = env::var_os("OO_TEST_COPY_ROOT") else {
        return;
    };
    let root = PathBuf::from(root);
    let pool = db::connect(&format!("sqlite://{}/open-office.db", root.display())).await;
    let blobs = LocalFsStore::new(root.join("blobs")).await;
    if env::var("OO_TEST_COPY_PHASE").unwrap() == "wrong" {
        assert!(pool.is_err() && blobs.is_err());
        return;
    }
    let pool = pool.unwrap();
    let blobs = blobs.unwrap();
    let policy: String = sqlx::query_scalar(
        "SELECT privacy_json FROM spreadsheet_protections WHERE artifact_id='sample'",
    )
    .fetch_one(&pool)
    .await
    .unwrap();
    assert_eq!(policy, POLICY);
    let version: i64 = sqlx::query_scalar("PRAGMA user_version")
        .fetch_one(&pool)
        .await
        .unwrap();
    assert_eq!(version, 314);
    assert!(String::from_utf8(blobs.get(SNAPSHOT).await.unwrap())
        .unwrap()
        .contains(SECRET));
    assert_eq!(
        blobs.get("sample/assets/photo").await.unwrap(),
        SECRET.as_bytes()
    );
    assert_eq!(blobs.get("sample/source.xlsx").await.unwrap(), b"");
    assert_eq!(blobs.get("unregistered").await.unwrap(), SECRET.as_bytes());
    let backups = LocalFsStore::new(root.join("schema-backup")).await.unwrap();
    assert_eq!(backups.get(SNAPSHOT).await.unwrap(), SECRET.as_bytes());
    pool.close().await;
}

#[tokio::test]
async fn invalid_sources_never_publish_or_change_originals() {
    let f = Fixture::new().await;
    let root = f.0.join("source");
    let fail = |dest: &str, key: &str| {
        let prior = contents(&root);
        assert!(!f.run(dest, key).status.success());
        assert!(!f.0.join(dest).exists());
        assert_eq!(contents(&root), prior);
    };
    fail("dest", "");
    fs::write(root.join(".oo-write.lock"), SECRET).unwrap();
    fail("dest", "key");
    fs::remove_file(root.join(".oo-write.lock")).unwrap();
    fail("source/nested", "key");
    fs::copy(f.0.join("key"), root.join("blobs/key")).unwrap();
    fail("dest", "source/blobs/key");
    let wal = root.join("open-office.db-wal");
    fs::write(&wal, b"unfinished").unwrap();
    fail("dest", "key");
    fs::remove_file(wal).unwrap();
    let snapshot = root.join("blobs").join(SNAPSHOT);
    fs::write(&snapshot, b"corrupted").unwrap();
    fail("dest", "key");
    fs::remove_file(&snapshot).unwrap();
    fail("dest", "key");
}
