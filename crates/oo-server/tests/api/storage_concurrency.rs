use super::*;
use oo_server::store::BlobStore;

fn delete(url: &str) -> Request<Body> {
    Request::delete(url).body(Body::empty()).unwrap()
}

fn attachment(id: &str) -> Request<Body> {
    Request::post(format!("/api/artifacts/{id}/assets"))
        .header("content-type","multipart/form-data; boundary=sample")
        .body(Body::from("--sample\r\nContent-Disposition: form-data; name=\"file\"; filename=\"note.txt\"\r\nContent-Type: text/plain\r\n\r\nretained bytes\r\n--sample--\r\n")).unwrap()
}

#[tokio::test]
async fn readers_see_committed_snapshots_during_exclusive_delete() {
    let app = TestApp::with_database(true).await;
    let (status, one) = app.upload_fixture("minimal.docx").await;
    assert_eq!(status, StatusCode::CREATED);
    let (_, two) = app.upload_fixture("sample.docx").await;
    let id = one["id"].as_str().unwrap();
    let other = two["id"].as_str().unwrap();
    let snapshot = format!("/api/artifacts/{id}/snapshot");
    let second = format!("/api/artifacts/{other}/snapshot");
    let (status, original) = app.json(get(&snapshot)).await;
    assert_eq!(status, StatusCode::OK);
    let mut tx = app.pool.begin_with("BEGIN EXCLUSIVE").await.unwrap();
    sqlx::query("DELETE FROM artifacts WHERE id=?")
        .bind(id)
        .execute(&mut *tx)
        .await
        .unwrap();
    let (same, unrelated, list) = tokio::join!(
        app.json(get(&snapshot)),
        app.json(get(&second)),
        app.json(get("/api/artifacts"))
    );
    assert_eq!(same, (StatusCode::OK, original.clone()));
    assert_eq!(unrelated.0, StatusCode::OK);
    assert_eq!(list.1["artifacts"].as_array().unwrap().len(), 2);
    tx.rollback().await.unwrap();
    assert_eq!(app.json(get(&snapshot)).await.1, original);
}

#[tokio::test]
async fn busy_delete_keeps_history_source_and_assets_until_successful_retry() {
    let app = TestApp::with_database(true).await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    let url = format!("/api/artifacts/{id}");
    let (_, snapshot) = app.json(get(&format!("{url}/snapshot"))).await;
    let block = &snapshot["artifact"]["payload"]["data"]["blocks"][0]["id"];
    let command = json!({
        "protocolVersion":1,"transactionId":"tx-before-delete","intentId":"intent-delete","artifactId":id,
        "actorId":"dev-user","baseRevision":1,"origin":"local",
        "commands":[{"commandId":"edit","typeId":"document.replaceBlockText",
        "payload":{"type":"replaceBlockText","blockId":block,"content":{"text":"已提交","runs":[]}}}]
    });
    assert_eq!(
        app.send(transaction_request(id, command)).await.0,
        StatusCode::OK
    );
    let (status, asset) = app.json(attachment(id)).await;
    assert_eq!(status, StatusCode::CREATED);
    let asset_url = format!("/assets/{}", asset["assetId"].as_str().unwrap());
    let routes = [
        "",
        "/source",
        "/snapshot",
        "/revisions/1",
        "/revisions/2",
        "/export/html",
        &asset_url,
    ];
    let mut original = Vec::new();
    for route in routes {
        let (status, bytes) = app.send(get(&format!("{url}{route}"))).await;
        assert_eq!(status, StatusCode::OK, "{route}");
        original.push(bytes);
    }
    let keys = db::referenced_blob_keys(&app.pool).await.unwrap();
    assert!(keys.len() >= 4);
    // Use SQLite's actual writer contention instead of a mocked response.
    let writer = app.pool.begin_with("BEGIN IMMEDIATE").await.unwrap();
    let (status, error) = app.json(delete(&url)).await;
    writer.rollback().await.unwrap();
    assert_eq!(status, StatusCode::SERVICE_UNAVAILABLE);
    assert_eq!(error["code"], "database_busy");
    assert_eq!(error["retryable"], true);
    assert_eq!(keys, db::referenced_blob_keys(&app.pool).await.unwrap());
    for (route, expected) in routes.into_iter().zip(original) {
        let (status, actual) = app.send(get(&format!("{url}{route}"))).await;
        assert_eq!(status, StatusCode::OK, "{route}");
        assert_eq!(actual, expected, "{route}");
    }
    assert_eq!(app.send(delete(&url)).await.0, StatusCode::NO_CONTENT);
    assert_eq!(app.send(get(&url)).await.0, StatusCode::NOT_FOUND);
    assert!(db::referenced_blob_keys(&app.pool)
        .await
        .unwrap()
        .is_empty());
    for key in keys {
        assert!(!app.dir.join(key).exists());
    }
}

#[tokio::test]
async fn failed_import_and_failed_attachment_do_not_publish_partial_rows() {
    let app = TestApp::with_database(true).await;
    let store = LocalFsStore::new(&app.dir).await.unwrap();
    // Stop the import only when its snapshot, source and creation event have
    // already been registered. All of these must roll back together.
    sqlx::query("CREATE TRIGGER reject_index BEFORE INSERT ON artifact_snapshot_asset_indexes BEGIN SELECT RAISE(ABORT,'reject index'); END")
        .execute(&app.pool).await.unwrap();
    let (status, body) = app.upload_fixture("minimal.docx").await;
    assert_eq!(status, StatusCode::INTERNAL_SERVER_ERROR);
    assert_eq!(body["code"], "internal");
    assert!(db::referenced_blob_keys(&app.pool)
        .await
        .unwrap()
        .is_empty());
    assert!(db::list_pending_domain_events(&app.pool, 10)
        .await
        .unwrap()
        .is_empty());
    assert!(store
        .list("")
        .await
        .unwrap()
        .iter()
        .all(|key| !key.contains('/')));
    sqlx::query("DROP TRIGGER reject_index")
        .execute(&app.pool)
        .await
        .unwrap();

    let (status, meta) = app.upload_fixture("minimal.docx").await;
    assert_eq!(status, StatusCode::CREATED);
    let id = meta["id"].as_str().unwrap();
    let keys = db::referenced_blob_keys(&app.pool).await.unwrap();
    sqlx::query("CREATE TRIGGER reject_upload BEFORE INSERT ON artifact_blob_integrity WHEN NEW.object_kind='asset' BEGIN SELECT RAISE(ABORT,'reject upload'); END")
        .execute(&app.pool).await.unwrap();
    assert_eq!(
        app.send(attachment(id)).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    assert!(db::list_artifact_assets(&app.pool, id)
        .await
        .unwrap()
        .is_empty());
    assert_eq!(keys, db::referenced_blob_keys(&app.pool).await.unwrap());
    assert!(store
        .list(&format!("{id}/assets"))
        .await
        .unwrap()
        .is_empty());
    assert_eq!(
        app.send(get(&format!("/api/artifacts/{id}/snapshot")))
            .await
            .0,
        StatusCode::OK
    );
}

#[tokio::test]
async fn journal_mode_survives_reopen_and_maintenance_preserves_it() {
    let app = TestApp::with_database(true).await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    let url = format!("sqlite://{}/api.db", app.dir.display());
    app.pool.close().await;
    async fn journal(pool: &SqlitePool) -> String {
        sqlx::query_scalar("PRAGMA journal_mode")
            .fetch_one(pool)
            .await
            .unwrap()
    }
    let offline = db::connect(&url).await.unwrap();
    assert_eq!(journal(&offline).await, "wal");
    assert_eq!(
        db::get_artifact(&offline, id)
            .await
            .unwrap()
            .unwrap()
            .version,
        1
    );
    offline.close().await;
    assert!(db::connect_online(&url, "off").await.is_err());
    let rollback = db::connect_online(&url, "delete").await.unwrap();
    assert_eq!(journal(&rollback).await, "delete");
    rollback.close().await;
    let restored = db::connect_online(&url, "WAL").await.unwrap();
    assert_eq!(journal(&restored).await, "wal");
    assert_eq!(
        db::get_artifact(&restored, id)
            .await
            .unwrap()
            .unwrap()
            .version,
        1
    );
    restored.close().await;
    let memory = db::connect_online("sqlite::memory:", "wal").await.unwrap();
    assert_eq!(journal(&memory).await, "memory");
}

#[tokio::test]
async fn deletion_rollback_after_cascades_does_not_remove_committed_bytes() {
    let app = TestApp::with_database(true).await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    let url = format!("/api/artifacts/{id}");
    let keys = db::referenced_blob_keys(&app.pool).await.unwrap();
    sqlx::query("CREATE TRIGGER reject_delete AFTER DELETE ON artifacts BEGIN SELECT RAISE(ABORT,'rollback delete'); END")
        .execute(&app.pool).await.unwrap();
    assert_eq!(
        app.send(delete(&url)).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    assert_eq!(keys, db::referenced_blob_keys(&app.pool).await.unwrap());
    assert_eq!(
        app.send(get(&format!("{url}/snapshot"))).await.0,
        StatusCode::OK
    );
    assert_eq!(
        app.send(get(&format!("{url}/source"))).await.1,
        include_bytes!("../../../../fixtures/minimal.docx").to_vec()
    );
}
