use super::ownership::{call, create, get as read};
use super::spreadsheet_privacy::submit;
use super::*;

fn value(row: u32, text: &str) -> Value {
    json!({"type":"setCell","sheetId":"sheet-1","row":row,"column":0,"value":text})
}

fn edit(
    file: &str,
    who: &str,
    key: &str,
    base: u64,
    condition: &str,
    payload: Value,
) -> Request<Body> {
    let id = file.rsplit('/').next().unwrap();
    let mut req = transaction_request(
        id,
        json!({
            "protocolVersion":1,"artifactId":id,"transactionId":key,"actorId":"grid","intentId":key,
            "baseRevision":base,"origin":"local","commands":[
                {"commandId":"one","typeId":"spreadsheet.setCell","payload":payload}
            ]
        }),
    );
    req.headers_mut()
        .insert("if-match", condition.parse().unwrap());
    req.headers_mut()
        .insert("authorization", bearer(who).parse().unwrap());
    req
}

#[tokio::test]
async fn conditional_cell_commit_rechecks_roster_and_preserves_receipts() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let policy = format!("{file}/spreadsheet-protections");
    for who in ["bob", "chris"] {
        call(
            &app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/{who}"),
            json!({"role":"editor"}),
            204,
        )
        .await;
    }
    let assign = |version, revision, bob, chris| {
        json!({
            "expectedVersion":version,"expectedRevision":revision,"sheetId":"sheet-1","column":0,
            "enabled":true,"wholeRow":true,"assignments":[{"row":bob,"userId":"bob"},{"row":chris,"userId":"chris"}]
        })
    };
    call(&app, "alice", "PATCH", &policy, assign(0, 1, 0, 1), 200).await;
    assert_eq!(
        read(&app, "bob", &policy).await["cellWriteMode"],
        "ss-cell-v1"
    );
    let tag = "\"ss-cell-v1:1:1\"";
    let first = || edit(&file, "bob", "first", 1, tag, value(0, "private-a"));
    let second = || edit(&file, "chris", "second", 1, tag, value(1, "private-b"));
    let (status, a) = app.json(first()).await;
    assert_eq!(status, StatusCode::OK, "{a}");
    let (status, b) = app.json(second()).await;
    assert_eq!(status, StatusCode::OK, "{b}");
    assert_eq!(b["revision"], 3);
    assert_eq!(b["transactionId"], "second");
    assert_eq!(b["invalidation"]["changedEntities"], json!([]));
    assert!(!b.to_string().contains("private-a"));
    let id = file.rsplit('/').next().unwrap();
    let log = db::get_artifact_transaction(&app.pool, id, "second")
        .await
        .unwrap()
        .unwrap();
    assert_eq!((log.base_version, log.version), (2, 3));
    let (status, repeated) = app.json(first()).await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(repeated["revision"], 2);
    for receipt in [&a, &b, &repeated] {
        assert_eq!(receipt["canUndo"], false);
        assert_eq!(receipt["canRedo"], false);
    }
    // Disabling the controls does not remove the durable history.
    assert_eq!(
        db::artifact_history_state(&app.pool, id).await.unwrap(),
        (true, false)
    );
    let (status, _) = app
        .json(edit(
            &file,
            "bob",
            "other-row",
            2,
            "\"ss-cell-v1:1:2\"",
            value(1, "x"),
        ))
        .await;
    assert_eq!(status, StatusCode::FORBIDDEN);
    let (status, _) = app
        .json(edit(
            &file,
            "bob",
            "not-mine",
            3,
            "\"ss-cell-v1:1:3\"",
            value(1, "x"),
        ))
        .await;
    assert_eq!(status, StatusCode::FORBIDDEN);
    call(&app, "alice", "PATCH", &policy, assign(1, 3, 1, 0), 200).await;
    // Even a cell newly assigned to this editor cannot be written using an old policy.
    let (status, _) = app
        .json(edit(
            &file,
            "bob",
            "old-grant",
            3,
            "\"ss-cell-v1:1:3\"",
            value(1, "wrong"),
        ))
        .await;
    assert_eq!(status, StatusCode::CONFLICT);
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{file}/collaborators/bob"),
        Value::Null,
        204,
    )
    .await;
    assert_eq!(app.json(first()).await.0, StatusCode::FORBIDDEN);
    let head = read(&app, "alice", &format!("{file}/snapshot")).await;
    assert_eq!(head["artifact"]["revision"], 3);
    assert!(head.to_string().contains("private-b"));
    assert!(!head.to_string().contains("wrong"));
}

#[tokio::test]
async fn unrestricted_cell_commit_still_reports_undo_history() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let (status, receipt) = app
        .json(edit(
            &file,
            "alice",
            "first",
            1,
            "\"ss-cell-v1:0:1\"",
            value(0, "original"),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{receipt}");
    assert_eq!(receipt["canUndo"], true);
    assert_eq!(receipt["canRedo"], false);
}

#[tokio::test]
async fn conditional_cell_never_rebases_over_same_cell_reverts_or_structure() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    submit(
        &app,
        &file,
        "alice",
        1,
        "first",
        vec![value(2, "original")],
        200,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "second",
        vec![value(2, "changed")],
        200,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        3,
        "third",
        vec![value(2, "original")],
        200,
    )
    .await;
    // A normal If-Match must stay strict even for a disjoint cell.
    submit(
        &app,
        &file,
        "alice",
        2,
        "strict",
        vec![value(4, "strict")],
        409,
    )
    .await;
    let (status, _) = app
        .json(edit(
            &file,
            "alice",
            "stale",
            2,
            "\"ss-cell-v1:0:2\"",
            value(2, "stale"),
        ))
        .await;
    assert_eq!(status, StatusCode::CONFLICT);
    let (status, reply) = app
        .json(edit(
            &file,
            "alice",
            "separate",
            2,
            "\"ss-cell-v1:0:2\"",
            value(3, "safe"),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{reply}");
    assert_eq!(reply["revision"], 5);
    submit(
        &app,
        &file,
        "alice",
        5,
        "rename",
        vec![json!({"type":"renameSheet","sheetId":"sheet-1","name":"新表"})],
        200,
    )
    .await;
    let (status, _) = app
        .json(edit(
            &file,
            "alice",
            "past-rename",
            5,
            "\"ss-cell-v1:0:5\"",
            value(4, "blocked"),
        ))
        .await;
    assert_eq!(status, StatusCode::CONFLICT);
    submit(
        &app,
        &file,
        "alice",
        6,
        "multi",
        vec![value(5, "one"), value(6, "two")],
        200,
    )
    .await;
    let (status, _) = app
        .json(edit(
            &file,
            "alice",
            "past-multi",
            6,
            "\"ss-cell-v1:0:6\"",
            value(4, "blocked"),
        ))
        .await;
    assert_eq!(status, StatusCode::CONFLICT);
    for invalid in [
        "\"ss-cell-v1:0:6\"",
        "\"ss-cell-v1:-1:7\"",
        "\"ss-cell-v1:0:07\"",
        "\"ss-cell-v1:0:7:8\"",
        "*",
    ] {
        assert_eq!(
            app.json(edit(
                &file,
                "alice",
                "invalid",
                7,
                invalid,
                value(4, "invalid")
            ))
            .await
            .0,
            StatusCode::BAD_REQUEST
        );
    }
    let formula = json!({"type":"setCell","sheetId":"sheet-1","row":5,"column":0,"formula":"=A1"});
    assert_eq!(
        app.json(edit(
            &file,
            "alice",
            "formula",
            7,
            "\"ss-cell-v1:0:7\"",
            formula
        ))
        .await
        .0,
        StatusCode::BAD_REQUEST
    );
    let head = read(&app, "alice", &format!("{file}/snapshot")).await;
    assert_eq!(head["artifact"]["revision"], 7);
}

#[tokio::test]
async fn conditional_cell_checks_indirect_changes_and_the_journal_window() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let formula = json!({"type":"setCell","sheetId":"sheet-1","row":1,"column":0,"formula":"=A1"});
    submit(
        &app,
        &file,
        "alice",
        1,
        "seed",
        vec![value(0, "initial"), formula],
        200,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "source",
        vec![value(0, "next")],
        200,
    )
    .await;
    let write = |base, row, id| {
        edit(
            &file,
            "alice",
            id,
            base,
            &format!("\"ss-cell-v1:0:{base}\""),
            value(row, "changed"),
        )
    };
    assert_eq!(
        app.json(write(2, 1, "dependent")).await.0,
        StatusCode::CONFLICT
    );
    for revision in 3..67 {
        submit(
            &app,
            &file,
            "alice",
            revision,
            &format!("edit-{revision}"),
            vec![value(2, &revision.to_string())],
            200,
        )
        .await;
    }
    assert_eq!(
        app.json(write(2, 3, "too-old")).await.0,
        StatusCode::CONFLICT
    );
    let (status, reply) = app.json(write(3, 3, "at-limit")).await;
    assert_eq!(status, StatusCode::OK, "{reply}");
    assert_eq!(reply["revision"], 68);
}

#[tokio::test]
async fn queued_writes_reverify_storage_even_when_the_previous_commit_is_warm() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let id = file.rsplit('/').next().unwrap();
    let seed = (10..210).map(|r| value(r, &"a".repeat(800))).collect();
    submit(&app, &file, "alice", 1, "seed", seed, 200).await;
    // Simulate an inconsistent blob registry on the first successful commit.
    // Bytes and checksum still match, so a digest-only lookup would accept it.
    sqlx::query(
        "CREATE TRIGGER wrong_size AFTER INSERT ON artifact_blob_integrity
        WHEN NEW.object_kind='snapshot' BEGIN
        UPDATE artifact_blob_integrity SET size=size+1 WHERE object_key=NEW.object_key; END",
    )
    .execute(&app.pool)
    .await
    .unwrap();
    let request = |row, tx| edit(&file, "alice", tx, 2, "\"ss-cell-v1:0:2\"", value(row, tx));
    let (a, b) = tokio::join!(app.json(request(0, "left")), app.json(request(1, "right")));
    let (ok, failed, retry) = if a.0.is_success() {
        (a, b, request(1, "right"))
    } else {
        (b, a, request(0, "left"))
    };
    assert_eq!(ok.0, StatusCode::OK, "{ok:?}");
    assert_eq!(ok.1["revision"], 3);
    assert_eq!(failed.0, StatusCode::INTERNAL_SERVER_ERROR, "{failed:?}");
    let (meta, keys) = db::get_artifact_head(&app.pool, id).await.unwrap().unwrap();
    assert_eq!(meta.version, 3);
    sqlx::query("DROP TRIGGER wrong_size")
        .execute(&app.pool)
        .await
        .unwrap();
    sqlx::query("UPDATE artifact_blob_integrity SET size=size-1 WHERE object_key=?")
        .bind(keys.snapshot_key)
        .execute(&app.pool)
        .await
        .unwrap();
    let (status, result) = app.json(retry).await;
    assert_eq!(status, StatusCode::OK, "{result}");
    assert_eq!(result["revision"], 4);
    let head = read(&app, "alice", &format!("{file}/snapshot")).await;
    let cells = head["artifact"]["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .unwrap();
    assert_eq!(cells.len(), 202);
    assert_eq!(cells[0]["value"], "left");
    assert_eq!(cells[1]["value"], "right");
}

#[tokio::test]
async fn a_rolled_back_candidate_never_enters_another_writers_snapshot() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let id = file.rsplit('/').next().unwrap();
    let seed = (10..210).map(|r| value(r, &"z".repeat(800))).collect();
    submit(&app, &file, "alice", 1, "seed", seed, 200).await;
    sqlx::query(
        "CREATE TRIGGER reject_candidate BEFORE INSERT ON artifact_transactions
        WHEN NEW.transaction_id='rollback' BEGIN SELECT RAISE(ABORT,'simulated failure'); END",
    )
    .execute(&app.pool)
    .await
    .unwrap();
    let request = |row, tx| edit(&file, "alice", tx, 2, "\"ss-cell-v1:0:2\"", value(row, tx));
    let (failed, a, b, independent) = tokio::join!(
        app.json(request(0, "rollback")),
        app.json(request(1, "one")),
        app.json(request(1, "two")),
        app.json(request(2, "other")),
    );
    assert_eq!(failed.0, StatusCode::INTERNAL_SERVER_ERROR, "{failed:?}");
    assert!(db::get_artifact_transaction(&app.pool, id, "rollback")
        .await
        .unwrap()
        .is_none());
    let (winner, conflict) = if a.0.is_success() { (a, b) } else { (b, a) };
    assert_eq!(winner.0, StatusCode::OK, "{winner:?}");
    assert_eq!(conflict.0, StatusCode::CONFLICT, "{conflict:?}");
    assert_eq!(independent.0, StatusCode::OK, "{independent:?}");
    let head = read(&app, "alice", &format!("{file}/snapshot")).await;
    assert_eq!(head["artifact"]["revision"], 4);
    let cells = head["artifact"]["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .unwrap();
    assert_eq!(cells.len(), 202);
    assert_eq!(cells[0]["row"], 1);
    assert_eq!(cells[0]["value"], winner.1["transactionId"]);
    assert_eq!(cells[1]["value"], "other");
    assert!(!head.to_string().contains("rollback"));
}

#[tokio::test]
async fn failed_snapshot_publication_keeps_the_revision_and_can_retry_exactly_once() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let id = file.rsplit('/').next().unwrap();
    let snapshot = format!("{file}/snapshot");
    let before = read(&app, "alice", &snapshot).await;
    let staged = app.dir.join(id).join("artifacts");
    // Force rename to fail after the temporary file has been written and
    // synced. The original file stays available to other readers.
    let blocked = staged.join("2.json");
    std::fs::create_dir(&blocked).unwrap();
    let commit = || {
        edit(
            &file,
            "alice",
            "retry-put",
            1,
            "\"ss-cell-v1:0:1\"",
            value(0, "first"),
        )
    };
    let (status, error) = app.json(commit()).await;
    assert_eq!(status, StatusCode::INTERNAL_SERVER_ERROR, "{error}");
    assert!(db::get_artifact_transaction(&app.pool, id, "retry-put")
        .await
        .unwrap()
        .is_none());
    assert_eq!(read(&app, "alice", &snapshot).await, before);
    assert!(std::fs::read_dir(&staged).unwrap().all(|e| !e
        .unwrap()
        .file_name()
        .to_string_lossy()
        .contains(".tmp-")));
    std::fs::remove_dir(blocked).unwrap();

    let (status, saved) = app.json(commit()).await;
    assert_eq!(status, StatusCode::OK, "{saved}");
    assert_eq!(saved["revision"], 2);
    let other = edit(
        &file,
        "alice",
        "other-row",
        1,
        "\"ss-cell-v1:0:1\"",
        value(1, "second"),
    );
    let (status, second) = app.json(other).await;
    assert_eq!(status, StatusCode::OK, "{second}");
    assert_eq!(second["revision"], 3);
    let (status, replay) = app.json(commit()).await;
    assert_eq!(status, StatusCode::OK, "{replay}");
    assert_eq!(replay["revision"], 2);
    let head = read(&app, "alice", &snapshot).await;
    assert_eq!(head["artifact"]["revision"], 3);
    let cells = &head["artifact"]["payload"]["data"]["sheets"][0]["cells"];
    assert_eq!(cells.as_array().unwrap().len(), 2);
    assert_eq!(cells[0]["value"], "first");
    assert_eq!(cells[1]["value"], "second");
}

#[cfg(any(target_os = "macos", target_os = "linux"))]
mod separate_workbooks {
    use super::*;
    use oo_server::store::{BlobStore, StoreError};
    use oo_server::write_lock::WriteLock;
    use tokio::sync::Notify;
    use tokio::time::{timeout, Duration};

    struct PausedStore {
        store: LocalFsStore,
        pause: std::sync::OnceLock<String>,
        pause_read: std::sync::atomic::AtomicBool,
        entered: Notify,
        resume: Notify,
    }

    #[async_trait::async_trait]
    impl BlobStore for PausedStore {
        async fn put(&self, key: &str, bytes: &[u8]) -> Result<(), StoreError> {
            if self.pause.get().is_some_and(|v| v == key) {
                self.entered.notify_one();
                self.resume.notified().await;
            }
            self.store.put(key, bytes).await
        }
        async fn get(&self, key: &str) -> Result<Vec<u8>, StoreError> {
            let bytes = self.store.get(key).await?;
            if self
                .pause_read
                .swap(false, std::sync::atomic::Ordering::SeqCst)
            {
                self.entered.notify_one();
                self.resume.notified().await;
            }
            Ok(bytes)
        }
        async fn delete(&self, key: &str) -> Result<(), StoreError> {
            self.store.delete(key).await
        }
        async fn list(&self, prefix: &str) -> Result<Vec<String>, StoreError> {
            self.store.list(prefix).await
        }
    }

    async fn fixture() -> (TestApp, Arc<PausedStore>) {
        let mut app = TestApp::with_database(true).await;
        let disk = Arc::new(PausedStore {
            store: LocalFsStore::new(app.dir.join("blobs")).await.unwrap(),
            pause: Default::default(),
            pause_read: Default::default(),
            entered: Notify::new(),
            resume: Notify::new(),
        });
        app.router = build_router(AppState {
            pool: app.pool.clone(),
            store: disk.clone(),
            write_lock: Arc::new(WriteLock::for_directory(&app.dir).unwrap()),
            presence: Default::default(),
            oidc: TestOidcAuthority::global().verifier(),
            enforce_watermark: false,
            require_directory_member: false,
            directory_age: None,
        });
        (app, disk)
    }

    #[tokio::test]
    async fn smart_table_reauthorizes_after_exchanging_workbook_for_global_lock() {
        let (app, disk) = fixture().await;
        let file = create(&app, "spreadsheet").await;
        let id = file.rsplit('/').next().unwrap();
        let member = format!("{file}/collaborators/bob");
        call(&app, "alice", "PUT", &member, json!({"role":"editor"}), 204).await;
        let table = json!({"version":1,"fields":[{"name":"日期","kind":"date","options":[]}],
            "views":[{"name":"汇总","kind":"grid","descending":false,"query":""}],
            "announcement":"","automations":[],"dashboard":[]});
        let metadata =
            json!({"type":"setSheetMetadata","sheetId":"sheet-1","metadata":{"smartTable":table}});
        submit(
            &app,
            &file,
            "alice",
            1,
            "table",
            vec![value(0, "日期"), value(1, "2099-01-01"), metadata],
            200,
        )
        .await;
        let before = read(&app, "alice", &format!("{file}/snapshot")).await;
        disk.pause_read
            .store(true, std::sync::atomic::Ordering::SeqCst);
        let edit = app.json(edit(
            &file,
            "bob",
            "revoked",
            2,
            "\"ss-cell-v1:0:2\"",
            value(1, "2099-01-02"),
        ));
        let revoke = async {
            timeout(Duration::from_secs(3), disk.entered.notified())
                .await
                .unwrap();
            // The first read is authorized. Queue revocation before allowing
            // this write to discover that it needs exclusive access.
            let revoke = call(&app, "alice", "DELETE", &member, Value::Null, 204);
            tokio::pin!(revoke);
            assert!(timeout(Duration::from_millis(100), &mut revoke)
                .await
                .is_err());
            disk.resume.notify_one();
            revoke.await;
        };
        let ((status, error), ()) = tokio::join!(edit, revoke);
        assert_eq!(status, StatusCode::FORBIDDEN, "{error}");
        assert!(db::get_artifact_transaction(&app.pool, id, "revoked")
            .await
            .unwrap()
            .is_none());
        assert_eq!(
            read(&app, "alice", &format!("{file}/snapshot")).await,
            before
        );
    }

    #[tokio::test]
    async fn slow_snapshot_does_not_block_another_workbook() {
        let (app, disk) = fixture().await;
        let a = create(&app, "spreadsheet").await;
        let b = create(&app, "spreadsheet").await;
        call(
            &app,
            "alice",
            "PUT",
            &format!("{b}/collaborators/bob"),
            json!({"role":"editor"}),
            204,
        )
        .await;
        let id = a.rsplit('/').next().unwrap();
        disk.pause.set(format!("{id}/artifacts/2.json")).unwrap();
        let tag = "\"ss-cell-v1:0:1\"";
        let slow = app.json(edit(&a, "alice", "slow", 1, tag, value(0, "A")));
        let independent = async {
            timeout(Duration::from_secs(3), disk.entered.notified())
                .await
                .unwrap();
            let fast = app.json(edit(&b, "bob", "fast", 1, tag, value(0, "B")));
            let (status, receipt) = timeout(Duration::from_secs(2), fast)
                .await
                .expect("workbook B could not save while A waited on storage");
            assert_eq!(status, StatusCode::OK, "{receipt}");
            assert_eq!(receipt["revision"], 2);
            let same = app.json(edit(&a, "alice", "stale", 1, tag, value(0, "overwrite")));
            tokio::pin!(same);
            assert!(timeout(Duration::from_millis(40), &mut same).await.is_err());
            disk.resume.notify_one();
            assert_eq!(same.await.0, StatusCode::CONFLICT);
        };
        let ((status, saved), ()) = tokio::join!(slow, independent);
        assert_eq!(status, StatusCode::OK, "{saved}");
        for (file, expected) in [(a, "A"), (b, "B")] {
            let head = read(&app, "alice", &format!("{file}/snapshot")).await;
            assert_eq!(head["artifact"]["revision"], 2);
            assert_eq!(
                head["artifact"]["payload"]["data"]["sheets"][0]["cells"][0]["value"],
                expected
            );
        }
    }
}
