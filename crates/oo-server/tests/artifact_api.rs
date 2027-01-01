//! Contract tests for the canonical `/api/artifacts` resource.
//!
//! These tests intentionally do not exercise `/api/docs`: the latter is a
//! Document adapter and is not the public polymorphic resource boundary.

mod common;

use std::io::{Cursor, Write};
use std::sync::Arc;

use axum::body::Body;
use axum::http::{HeaderMap, Request, StatusCode};
use common::{bearer, TestOidcAuthority, DEFAULT_TEST_USER};
use http_body_util::BodyExt;
use oo_mindmap::parse_mindmap_exchange;
use oo_schema::presentation_v5::{
    AnimationEntry, AnimationPreset, AnimationTrigger, AssetRef, DeckTheme, ImageNode,
    SceneNodeKind, SlideTransition, TransitionKind,
};
use oo_schema::{
    ArtifactEnvelope, ArtifactPayload, CellModel, SheetMetadata, SheetModel, SpreadsheetMetadata,
    SpreadsheetModel, CURRENT_SCHEMA_VERSION,
};
use oo_server::store::{BlobStore, LocalFsStore};
use oo_server::{build_router, db, AppState};
use serde_json::{json, Value};
use tower::ServiceExt;
use zip::write::SimpleFileOptions;

struct TestApp {
    router: axum::Router,
    dir: std::path::PathBuf,
    pool: sqlx::SqlitePool,
    store: Arc<LocalFsStore>,
}

impl TestApp {
    async fn new() -> Self {
        let dir = std::env::temp_dir().join(format!("oo-artifact-api-{}", uuid::Uuid::new_v4()));
        let pool = db::connect("sqlite::memory:").await.unwrap();
        Self::with_pool(dir, pool).await
    }

    async fn with_pool(dir: std::path::PathBuf, pool: sqlx::SqlitePool) -> Self {
        let store = Arc::new(LocalFsStore::new(&dir).await.unwrap());
        Self {
            router: build_router(AppState {
                pool: pool.clone(),
                store: store.clone(),
                write_lock: Default::default(),
                presence: Arc::new(tokio::sync::Mutex::new(
                    oo_server::presence::PresenceStore::default(),
                )),
                oidc: TestOidcAuthority::global().verifier(),
                enforce_watermark: false,
                require_directory_member: false,
                directory_age: None,
            }),
            dir,
            pool,
            store,
        }
    }

    async fn json(&self, request: Request<Body>) -> (StatusCode, Value) {
        let (status, bytes) = self.send(request).await;
        let value = serde_json::from_slice(&bytes).unwrap_or_else(|error| {
            panic!(
                "响应不是 JSON：{error}；内容：{}",
                String::from_utf8_lossy(&bytes)
            )
        });
        (status, value)
    }

    async fn send(&self, request: Request<Body>) -> (StatusCode, Vec<u8>) {
        let (status, _, bytes) = self.send_with_headers(request).await;
        (status, bytes)
    }

    async fn send_with_headers(
        &self,
        mut request: Request<Body>,
    ) -> (StatusCode, HeaderMap, Vec<u8>) {
        if !request.headers().contains_key("authorization") {
            request
                .headers_mut()
                .insert("authorization", bearer(DEFAULT_TEST_USER).parse().unwrap());
        }
        let response = self.router.clone().oneshot(request).await.unwrap();
        let status = response.status();
        let headers = response.headers().clone();
        let bytes = response.into_body().collect().await.unwrap().to_bytes();
        (status, headers, bytes.to_vec())
    }

    async fn upload_bytes(&self, file_name: &str, bytes: &[u8]) -> (StatusCode, Value) {
        self.upload_bytes_with_mode(file_name, bytes, "audit").await
    }

    async fn upload_bytes_with_mode(
        &self,
        file_name: &str,
        bytes: &[u8],
        mode: &str,
    ) -> (StatusCode, Value) {
        const BOUNDARY: &str = "----oo-docx-media";
        let mut body = Vec::new();
        body.extend_from_slice(
            format!(
                "--{BOUNDARY}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"{file_name}\"\r\nContent-Type: application/octet-stream\r\n\r\n"
            )
            .as_bytes(),
        );
        body.extend_from_slice(bytes);
        body.extend_from_slice(
            format!(
                "\r\n--{BOUNDARY}\r\nContent-Disposition: form-data; name=\"mode\"\r\n\r\n{mode}\r\n--{BOUNDARY}--\r\n"
            )
            .as_bytes(),
        );
        self.json(
            Request::post("/api/artifacts/import")
                .header(
                    "content-type",
                    format!("multipart/form-data; boundary={BOUNDARY}"),
                )
                .body(Body::from(body))
                .unwrap(),
        )
        .await
    }

    /// Upload one artifact-scoped binary using the same multipart boundary as
    /// the browser SDK. Presentation transactions may only register assets
    /// returned by this route; tests should never seed an unverified asset row
    /// to bypass that contract.
    async fn upload_artifact_asset(
        &self,
        artifact_id: &str,
        file_name: &str,
        content_type: &str,
        bytes: &[u8],
    ) -> (StatusCode, Value) {
        const BOUNDARY: &str = "----oo-presentation-asset";
        let mut body = Vec::new();
        body.extend_from_slice(
            format!(
                "--{BOUNDARY}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"{file_name}\"\r\nContent-Type: {content_type}\r\n\r\n"
            )
            .as_bytes(),
        );
        body.extend_from_slice(bytes);
        body.extend_from_slice(format!("\r\n--{BOUNDARY}--\r\n").as_bytes());
        self.json(
            Request::post(format!("/api/artifacts/{artifact_id}/assets"))
                .header(
                    "content-type",
                    format!("multipart/form-data; boundary={BOUNDARY}"),
                )
                .body(Body::from(body))
                .unwrap(),
        )
        .await
    }
}

// Test-only fixtures replace stored JSON outside the transaction kernel.
// Keep the matching registry row so each test exercises the intended invariant.
async fn seed_snapshot(app: &TestApp, key: &str, artifact: &ArtifactEnvelope) {
    let bytes = serde_json::to_vec(artifact).unwrap();
    let digest = oo_server::store::put_verified(app.store.as_ref(), key, &bytes)
        .await
        .unwrap();
    db::register_blob_integrity(
        &app.pool,
        &artifact.artifact_id,
        key,
        "snapshot",
        &digest.checksum,
        digest.size as i64,
    )
    .await
    .unwrap();
}

async fn seed_presentation_fixture(app: &TestApp, id: &str) {
    let deck = serde_json::from_str(include_str!(
        "../../../fixtures/presentation/v5/minimal-deck.json"
    ))
    .expect("presentation fixture must parse");
    let mut artifact = ArtifactEnvelope::new(id, ArtifactPayload::Presentation(deck));
    artifact.revision = 1;
    artifact.validate().expect("fixture envelope must validate");
    let keys = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .expect("created artifact has keys");
    seed_snapshot(app, &keys.snapshot_key, &artifact).await;
}

impl Drop for TestApp {
    fn drop(&mut self) {
        std::fs::remove_dir_all(&self.dir).ok();
    }
}

#[tokio::test(flavor = "multi_thread", worker_threads = 4)]
async fn snapshot_reads_stay_consistent_during_edits_undo_and_redo() {
    use std::sync::atomic::{AtomicBool, Ordering};

    let app = Arc::new(TestApp::new().await);
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({ "kind": "document", "title": "Concurrent snapshots" }).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap().to_owned();
    let (_, initial) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let block_id = initial["artifact"]["payload"]["data"]["root"][0]
        .as_str()
        .unwrap()
        .to_owned();
    let finished = Arc::new(AtomicBool::new(false));
    let start = Arc::new(tokio::sync::Barrier::new(7));
    let mut readers = tokio::task::JoinSet::new();
    for _ in 0..6 {
        let app = app.clone();
        let id = id.clone();
        let block_id = block_id.clone();
        let finished = finished.clone();
        let start = start.clone();
        readers.spawn(async move {
            start.wait().await;
            let mut count = 0;
            while !finished.load(Ordering::Acquire) || count < 80 {
                let (status, snapshot) = app
                    .json(
                        Request::get(format!("/api/artifacts/{id}/snapshot"))
                            .body(Body::empty())
                            .unwrap(),
                    )
                    .await;
                assert_eq!(status, StatusCode::OK, "concurrent snapshot: {snapshot}");
                let artifact = &snapshot["artifact"];
                let revision = artifact["revision"].as_u64().unwrap();
                let expected = if revision == 1 || revision == 3 {
                    String::new()
                } else {
                    let cycle = (revision - 2) / 3;
                    let index = if (revision - 2) % 3 == 1 {
                        cycle - 1
                    } else {
                        cycle
                    };
                    format!("edit-{index}")
                };
                let block = artifact["payload"]["data"]["blocks"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .find(|block| block["id"] == block_id)
                    .unwrap();
                assert_eq!(block["content"]["text"], expected, "revision {revision}");
                count += 1;
            }
            count
        });
    }
    start.wait().await;
    let mut revision = 1_u64;
    for cycle in 0..24 {
        for action in ["edit", "undo", "redo"] {
            let transaction_id = format!("concurrent-{cycle}-{action}");
            let command = if action == "edit" {
                json!({ "commandId": transaction_id, "typeId": "document.replaceBlockText", "payload": { "type": "replaceBlockText", "blockId": block_id, "content": { "text": format!("edit-{cycle}"), "runs": [] } } })
            } else {
                json!({ "commandId": transaction_id, "typeId": "document.history", "payload": { "action": action } })
            };
            let (status, commit) = app.json(
                Request::post(format!("/api/artifacts/{id}/transactions"))
                    .header("content-type", "application/json")
                    .header("if-match", format!("\"{revision}\""))
                    .header("x-transaction-id", &transaction_id)
                    .body(Body::from(json!({ "protocolVersion": 1, "transactionId": transaction_id, "intentId": transaction_id, "artifactId": id, "actorId": "concurrent-test", "baseRevision": revision, "origin": if action == "edit" { "local" } else { action }, "commands": [command] }).to_string()))
                    .unwrap(),
            ).await;
            assert_eq!(status, StatusCode::OK, "concurrent write: {commit}");
            revision += 1;
            assert_eq!(commit["revision"], revision);
        }
    }
    finished.store(true, Ordering::Release);
    while let Some(result) = readers.join_next().await {
        assert!(result.unwrap() >= 80);
    }
}

#[tokio::test]
async fn live_sheet_snapshot_does_not_skip_integrity_or_version_checks() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind":"spreadsheet"}).to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let stream = app
        .router
        .clone()
        .oneshot(
            Request::get(format!("/api/artifacts/{id}/event-stream?sinceRevision=1"))
                .header("authorization", bearer(DEFAULT_TEST_USER))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap();
    assert_eq!(stream.status(), StatusCode::OK);
    let snapshot = || {
        Request::get(format!("/api/artifacts/{id}/snapshot"))
            .body(Body::empty())
            .unwrap()
    };
    assert_eq!(app.json(snapshot()).await.0, StatusCode::OK);
    let key = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .unwrap()
        .snapshot_key;
    let bytes = app.store.get(&key).await.unwrap();
    let mut artifact: ArtifactEnvelope = serde_json::from_slice(&bytes).unwrap();
    // Retain the open stream and its validated head throughout. Replacing
    // bytes without the registry and changing a registered revision both fail.
    app.store.put(&key, b"invalid").await.unwrap();
    assert_eq!(
        app.json(snapshot()).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    artifact.revision += 1;
    seed_snapshot(&app, &key, &artifact).await;
    assert_eq!(
        app.json(snapshot()).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    drop(stream);
}

#[tokio::test]
async fn snapshot_load_still_rejects_a_corrupt_revision_pointer() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({ "kind": "document", "title": "Corrupt snapshot" }).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let keys = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .unwrap();
    let bytes = app.store.get(&keys.snapshot_key).await.unwrap();
    let mut artifact: ArtifactEnvelope = serde_json::from_slice(&bytes).unwrap();
    artifact.revision += 1;
    seed_snapshot(&app, &keys.snapshot_key, &artifact).await;

    // This is actual persisted corruption, unlike a reader crossing a valid
    // commit. Both the snapshot endpoint and projection loader must reject it.
    for path in ["snapshot", "outline"] {
        let (status, body) = app
            .json(
                Request::get(format!("/api/artifacts/{id}/{path}"))
                    .body(Body::empty())
                    .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::INTERNAL_SERVER_ERROR, "{path}: {body}");
        assert_eq!(body["code"], "internal");
    }
}

/// Build an application against durable local storage rather than the normal
/// in-memory test database.  Keeping this outside `TestApp` is intentional:
/// a restart must drop the complete router and its connection pool before the
/// second server instance is constructed.
async fn persistent_router(data_dir: &std::path::Path) -> axum::Router {
    std::fs::create_dir_all(data_dir).unwrap();
    let database_url = format!("sqlite://{}", data_dir.join("open-office.db").display());
    let pool = db::connect(&database_url).await.unwrap();
    let store = Arc::new(LocalFsStore::new(data_dir.join("blobs")).await.unwrap());
    build_router(AppState {
        pool,
        store,
        write_lock: Default::default(),
        presence: Arc::new(tokio::sync::Mutex::new(
            oo_server::presence::PresenceStore::default(),
        )),
        oidc: TestOidcAuthority::global().verifier(),
        enforce_watermark: false,
        require_directory_member: false,
        directory_age: None,
    })
}

async fn router_json(router: &axum::Router, mut request: Request<Body>) -> (StatusCode, Value) {
    if !request.headers().contains_key("authorization") {
        request
            .headers_mut()
            .insert("authorization", bearer(DEFAULT_TEST_USER).parse().unwrap());
    }
    let response = router.clone().oneshot(request).await.unwrap();
    let status = response.status();
    let bytes = response.into_body().collect().await.unwrap().to_bytes();
    let value = serde_json::from_slice(&bytes).unwrap_or_else(|error| {
        panic!(
            "响应不是 JSON：{error}；内容：{}",
            String::from_utf8_lossy(&bytes)
        )
    });
    (status, value)
}

fn docx_with_image() -> Vec<u8> {
    let document = br#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rId5"/></w:drawing></w:r></w:p></w:body></w:document>"#;
    let relationships = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#;
    let image = b"png-bytes";
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        ("word/document.xml", document.as_slice()),
        ("word/_rels/document.xml.rels", relationships.as_slice()),
        ("word/media/image1.png", image.as_slice()),
    ] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(content).unwrap();
    }
    archive.finish().unwrap().into_inner()
}

fn xmind_with_image() -> Vec<u8> {
    let content = include_bytes!("../../../fixtures/mindmap/xmind/content.json");
    let image = b"xmind-image-bytes";
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in [
        ("content.json", content.as_slice()),
        ("resources/topic.png", image.as_slice()),
    ] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(bytes).unwrap();
    }
    archive.finish().unwrap().into_inner()
}

fn pptx_with_image() -> Vec<u8> {
    let mut deck: oo_schema::presentation_v5::Deck = serde_json::from_str(include_str!(
        "../../../fixtures/presentation/v5/minimal-deck.json"
    ))
    .unwrap();
    deck.masters.clear();
    deck.layouts.clear();
    deck.theme = DeckTheme {
        id: "strict-pptx-test".into(),
        ..DeckTheme::default()
    };
    deck.slides[0].name.clear();
    deck.slides[0].layout_id = None;
    deck.slides[0].notes = Some("server roundtrip note".into());
    deck.slides[0].transition = Some(SlideTransition {
        kind: TransitionKind::Fade,
        duration_ms: 650,
    });
    deck.assets.push(AssetRef {
        asset_id: "image-asset".into(),
        digest: "fixture-digest".into(),
        mime_type: "image/png".into(),
        width: None,
        height: None,
        original_asset_id: None,
    });
    let image = &mut deck.slides[0].nodes[0];
    image.id = "image-1".into();
    image.layout_placeholder_id = None;
    image.kind = SceneNodeKind::Image(ImageNode {
        asset_id: "image-asset".into(),
        original_asset_id: None,
        crop: Default::default(),
        flip_h: false,
        flip_v: false,
        caption: None,
    });
    let image_id = image.id.clone();
    deck.slides[0].timeline.entries = vec![AnimationEntry {
        id: "image-fade".into(),
        target_node_id: image_id,
        trigger: AnimationTrigger::OnClick,
        preset: AnimationPreset::Fade,
        duration_ms: 500,
        delay_ms: 75,
        order_key: "00000000".into(),
    }];
    let mut assets = oo_pptx::PptxAssetSource::new();
    // The PPTX writer only emits media relationships for recognized image bytes. A minimal
    // PNG signature is enough here: this test verifies artifact asset ownership, not decoding.
    assets.insert(
        "image-asset".into(),
        b"\x89PNG\r\n\x1a\npptx-image-bytes".to_vec(),
    );
    let exported = oo_pptx::write_pptx_with_assets(&deck, &assets).unwrap();
    assert!(exported.loss_report.unsupported.is_empty());
    exported.bytes
}

#[tokio::test]
async fn presentation_transactions_and_read_projections_are_revision_safe() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "presentation", "title": "Deck API"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap().to_owned();
    seed_presentation_fixture(&app, &id).await;

    let (status, capabilities) = app
        .json(
            Request::get("/api/capabilities")
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    let presentation = capabilities["artifacts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|item| item["kind"] == "presentation")
        .unwrap();
    assert_eq!(presentation["features"]["edit"], "stable");
    assert_eq!(presentation["features"]["presence"], "preview");
    assert!(presentation["commands"]
        .as_array()
        .unwrap()
        .iter()
        .any(|command| command["typeId"] == "presentation.setSlideNotes"));
    assert!(presentation["commands"]
        .as_array()
        .unwrap()
        .iter()
        .any(|command| command["typeId"] == "presentation.duplicateSlide"));
    assert!(presentation["commands"]
        .as_array()
        .unwrap()
        .iter()
        .any(|command| command["typeId"] == "presentation.setConnectorEndpoints"));
    assert!(presentation["commands"]
        .as_array()
        .unwrap()
        .iter()
        .any(|command| command["typeId"] == "presentation.setChartSpec"));
    for command_type in [
        "presentation.createMaster",
        "presentation.updateMaster",
        "presentation.deleteMaster",
        "presentation.createLayout",
        "presentation.updateLayout",
        "presentation.deleteLayout",
    ] {
        assert!(presentation["commands"]
            .as_array()
            .unwrap()
            .iter()
            .any(|command| command["typeId"] == command_type));
    }
    assert!(presentation["commands"]
        .as_array()
        .unwrap()
        .iter()
        .any(|command| command["typeId"] == "presentation.history"));

    let (status, headers, bytes) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{id}/projection/presentation"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(headers.get("etag").unwrap(), "\"1\"");
    assert_eq!(headers.get("x-artifact-revision").unwrap(), "1");
    let deck = serde_json::from_slice::<Value>(&bytes).unwrap();
    assert_eq!(deck["projection"], "presentation");
    assert_eq!(deck["data"]["slideCount"], 1);
    assert_eq!(deck["data"]["layouts"][0]["id"], "layout-title");
    assert_eq!(deck["data"]["layouts"][0]["masterId"], "master-default");

    let (status, _, _) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{id}/projection/presentation"))
                .header("if-none-match", "\"1\"")
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::NOT_MODIFIED);

    let (status, outline) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/presentation/outline?limit=1"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(outline["projection"], "presentationOutline");
    assert_eq!(outline["data"]["items"][0]["slideId"], "slide-1");

    let (status, slide) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-1?include=nodes,notes,timeline"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(slide["projection"], "presentationSlide");
    assert_eq!(slide["data"]["nodes"][0]["id"], "title-1");
    assert!(slide["data"].get("transition").is_some());

    let (status, node) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-1/nodes/title-1"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(node["projection"], "presentationNode");
    assert_eq!(node["data"]["node"]["id"], "title-1");

    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": "presentation-notes-1",
        "intentId": "presentation-notes-intent-1",
        "artifactId": id.clone(),
        "actorId": "local-user",
        "baseRevision": 1,
        "origin": "local",
        "commands": [{
            "commandId": "presentation-notes-command-1",
            "typeId": "presentation.setSlideNotes",
            "payload": {"type": "setSlideNotes", "slideId": "slide-1", "notes": "Agent-ready notes"}
        }]
    });
    let (status, committed) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "presentation-notes-1")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {committed}");
    assert_eq!(committed["revision"], 2);
    assert_eq!(committed["canUndo"], true);
    assert_eq!(committed["canRedo"], false);
    assert_eq!(
        committed["mutations"][0]["typeId"],
        "presentation.slideNotesSet"
    );

    // Lost-response retries use the transaction id before checking a stale
    // If-Match and never append a second event or advance revision.
    let (status, replay) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "presentation-notes-1")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(replay["revision"], 2);
    assert!(replay["mutations"].as_array().unwrap().is_empty());

    let (status, slide_after_write) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-1?include=notes"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(slide_after_write["revision"], 2);
    assert_eq!(slide_after_write["data"]["notes"], "Agent-ready notes");

    let undo = json!({
        "protocolVersion": 1,
        "transactionId": "presentation-notes-undo-1",
        "intentId": "presentation-notes-undo-intent-1",
        "artifactId": id.clone(),
        "actorId": "local-user",
        "baseRevision": 2,
        "origin": "undo",
        "commands": [{
            "commandId": "presentation-notes-undo-command-1",
            "typeId": "presentation.history",
            "payload": {"action": "undo"}
        }]
    });
    let (status, undone) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"2\"")
                .header("x-transaction-id", "presentation-notes-undo-1")
                .body(Body::from(undo.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {undone}");
    assert_eq!(undone["revision"], 3);
    assert_eq!(undone["canUndo"], false);
    assert_eq!(undone["canRedo"], true);
    assert_eq!(
        undone["mutations"][0]["typeId"],
        "presentation.slideNotesSet"
    );
    assert!(undone["events"]
        .as_array()
        .unwrap()
        .iter()
        .any(|event| event["typeId"] == "presentation.historyApplied"));

    let (status, slide_after_undo) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-1?include=notes"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(slide_after_undo["revision"], 3);
    assert!(slide_after_undo["data"]["notes"].is_null());

    // The same undo transaction must replay as an idempotent response rather
    // than consuming another history entry.
    let (status, undo_retry) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"2\"")
                .header("x-transaction-id", "presentation-notes-undo-1")
                .body(Body::from(undo.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(undo_retry["revision"], 3);
    assert!(undo_retry["events"].as_array().unwrap().is_empty());

    let redo = json!({
        "protocolVersion": 1,
        "transactionId": "presentation-notes-redo-1",
        "intentId": "presentation-notes-redo-intent-1",
        "artifactId": id.clone(),
        "actorId": "local-user",
        "baseRevision": 3,
        "origin": "redo",
        "commands": [{
            "commandId": "presentation-notes-redo-command-1",
            "typeId": "presentation.history",
            "payload": {"action": "redo"}
        }]
    });
    let (status, redone) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"3\"")
                .header("x-transaction-id", "presentation-notes-redo-1")
                .body(Body::from(redo.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {redone}");
    assert_eq!(redone["revision"], 4);
    assert_eq!(redone["canUndo"], true);
    assert_eq!(redone["canRedo"], false);
    assert!(redone["events"]
        .as_array()
        .unwrap()
        .iter()
        .any(|event| event["typeId"] == "presentation.historyApplied"));

    let (status, slide_after_redo) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-1?include=notes"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(slide_after_redo["revision"], 4);
    assert_eq!(slide_after_redo["data"]["notes"], "Agent-ready notes");

    let (status, history_events) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/events?sinceRevision=2"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert!(history_events["events"]
        .as_array()
        .unwrap()
        .iter()
        .any(|event| event["revision"] == 3 && event["typeId"] == "presentation.historyApplied"));
    assert!(history_events["events"]
        .as_array()
        .unwrap()
        .iter()
        .any(|event| event["revision"] == 4 && event["typeId"] == "presentation.historyApplied"));

    let (status, error) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-1?include=bogus"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
    assert_eq!(error["code"], "bad_request");
}

#[tokio::test]
async fn presentation_master_and_layout_commands_are_capability_gated_and_typed() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "presentation", "title": "Master commands"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap().to_owned();
    seed_presentation_fixture(&app, &id).await;
    let master = json!({
        "id": "master-default", "name": "Updated default", "background": {"type": "none"},
        "placeholders": [{
            "id": "master-title", "kind": "title",
            "transform": {"x": 720000, "y": 480000, "width": 7200000, "height": 900000, "rotation": 0},
            "defaultText": null
        }]
    });
    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": "presentation-master-update-1",
        "intentId": "presentation-master-update-intent-1",
        "artifactId": id.clone(),
        "actorId": "local-user",
        "baseRevision": 1,
        "origin": "local",
        "commands": [{
            "commandId": "presentation-master-update-command-1",
            "typeId": "presentation.updateMaster",
            "payload": {"type": "updateMaster", "master": master}
        }]
    });
    let (status, committed) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "presentation-master-update-1")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {committed}");
    assert_eq!(committed["revision"], 2);
    assert_eq!(
        committed["mutations"][0]["typeId"],
        "presentation.masterUpdated"
    );
}

#[tokio::test]
async fn presentation_duplicate_slide_rewrites_id_references_server_side() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "presentation", "title": "Duplicate"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap().to_owned();
    seed_presentation_fixture(&app, &id).await;

    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": "presentation-duplicate-1",
        "intentId": "presentation-duplicate-intent-1",
        "artifactId": id.clone(),
        "actorId": "local-user",
        "baseRevision": 1,
        "origin": "local",
        "commands": [{
            "commandId": "presentation-duplicate-command-1",
            "typeId": "presentation.duplicateSlide",
            "payload": {
                "type": "duplicateSlide",
                "sourceSlideId": "slide-1",
                "slideId": "slide-2",
                "orderKey": "00000001",
                "name": "Introduction 副本",
                "nodeIdMap": [
                    {"sourceId": "title-1", "targetId": "title-2"},
                    {"sourceId": "shape-1", "targetId": "shape-2"}
                ],
                "animationIdMap": [],
                "index": 1
            }
        }]
    });
    let (status, committed) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "presentation-duplicate-1")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {committed}");
    assert_eq!(committed["revision"], 2);
    assert_eq!(
        committed["mutations"][0]["typeId"],
        "presentation.slideDuplicated"
    );
    assert!(committed["events"]
        .as_array()
        .unwrap()
        .iter()
        .any(
            |event| event["typeId"] == "presentation.thumbnailInvalidated"
                && event["payload"]["slideId"] == "slide-2"
        ));

    let (status, slide) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/presentation/slides/slide-2?include=nodes,timeline"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {slide}");
    assert_eq!(slide["data"]["name"], "Introduction 副本");
    assert_eq!(slide["data"]["nodes"][0]["id"], "title-2");
    assert_eq!(slide["data"]["nodes"][1]["id"], "shape-2");
}

#[tokio::test]
async fn presentation_image_asset_registration_requires_verified_binary_metadata_and_commits_atomically(
) {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "presentation", "title": "Verified image asset"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap().to_owned();
    seed_presentation_fixture(&app, &id).await;

    let (status, uploaded) = app
        .upload_artifact_asset(&id, "diagram.png", "image/png", b"verified-image-bytes")
        .await;
    assert_eq!(status, StatusCode::CREATED, "response: {uploaded}");
    let asset_id = uploaded["assetId"].as_str().unwrap().to_owned();
    let digest = uploaded["checksum"].as_str().unwrap().to_owned();
    assert_eq!(
        db::get_artifact_asset(&app.pool, &id, &asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        0
    );

    let node = |asset_id: &str| {
        json!({
            "id": "verified-image-1",
            "parentId": null,
            "orderKey": "00000002",
            "name": "Verified image",
            "altText": null,
            "layoutPlaceholderId": null,
            "transform": {"x": 1000000.0, "y": 1000000.0, "width": 4000000.0, "height": 3000000.0, "rotation": 0.0},
            "visible": true,
            "locked": false,
            "opacity": 1.0,
            "kind": {
                "type": "image",
                "data": {
                    "assetId": asset_id,
                    "originalAssetId": null,
                    "crop": {"top": 0.0, "right": 0.0, "bottom": 0.0, "left": 0.0},
                    "flipH": false,
                    "flipV": false,
                    "caption": null
                }
            }
        })
    };
    let transaction = |transaction_id: &str,
                       requested_asset_id: &str,
                       asset_digest: &str,
                       asset_mime_type: &str| {
        json!({
            "protocolVersion": 1,
            "transactionId": transaction_id,
            "intentId": format!("{transaction_id}-intent"),
            "artifactId": id,
            "actorId": "local-user",
            "baseRevision": 1,
            "origin": "local",
            "commands": [
                {
                    "commandId": format!("{transaction_id}-asset"),
                    "typeId": "presentation.registerAsset",
                    "payload": {
                        "type": "registerAsset",
                        "asset": {
                            "assetId": requested_asset_id,
                            "digest": asset_digest,
                            "mimeType": asset_mime_type,
                            "width": null,
                            "height": null,
                            "originalAssetId": null
                        }
                    }
                },
                {
                    "commandId": format!("{transaction_id}-node"),
                    "typeId": "presentation.insertNode",
                    "payload": {"type": "insertNode", "slideId": "slide-1", "node": node(requested_asset_id), "index": 2}
                }
            ]
        })
    };

    // Neither a forged digest nor a forged MIME may advance the revision,
    // persist a Deck asset declaration, or claim the stored binary.
    for (transaction_id, requested_asset_id, forged_digest, forged_mime) in [
        (
            "presentation-image-missing-asset",
            "missing-image-asset",
            "missing-digest",
            "image/png",
        ),
        (
            "presentation-image-wrong-digest",
            asset_id.as_str(),
            "forged-digest",
            "image/png",
        ),
        (
            "presentation-image-wrong-mime",
            asset_id.as_str(),
            digest.as_str(),
            "image/jpeg",
        ),
    ] {
        let (status, error) = app
            .json(
                Request::post(format!("/api/artifacts/{id}/transactions"))
                    .header("content-type", "application/json")
                    .header("if-match", "\"1\"")
                    .header("x-transaction-id", transaction_id)
                    .body(Body::from(
                        transaction(
                            transaction_id,
                            requested_asset_id,
                            forged_digest,
                            forged_mime,
                        )
                        .to_string(),
                    ))
                    .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::BAD_REQUEST, "response: {error}");
        assert_eq!(error["code"], "bad_request");
        assert_eq!(
            db::get_artifact(&app.pool, &id)
                .await
                .unwrap()
                .unwrap()
                .version,
            1
        );
        assert_eq!(
            db::get_artifact_asset(&app.pool, &id, &asset_id)
                .await
                .unwrap()
                .unwrap()
                .ref_count,
            0
        );
    }

    let (status, committed) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "presentation-image-success")
                .body(Body::from(
                    transaction(
                        "presentation-image-success",
                        &asset_id,
                        &digest,
                        "image/png",
                    )
                    .to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {committed}");
    assert_eq!(committed["revision"], 2);
    assert_eq!(
        db::get_artifact_asset(&app.pool, &id, &asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        1
    );

    let (status, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    let deck = &snapshot["artifact"]["payload"]["data"];
    assert_eq!(deck["assets"][0]["assetId"], asset_id);
    assert_eq!(deck["assets"][0]["digest"], digest);
    assert_eq!(
        deck["slides"][0]["nodes"][2]["kind"]["data"]["assetId"],
        asset_id
    );

    let history_transaction = |action: &str, base_revision: u64| {
        let transaction_id = format!("presentation-image-{action}");
        json!({
            "protocolVersion": 1,
            "transactionId": transaction_id,
            "intentId": format!("presentation-image-{action}-intent"),
            "artifactId": id,
            "actorId": "local-user",
            "baseRevision": base_revision,
            "origin": action,
            "commands": [{
                "commandId": format!("presentation-image-{action}-command"),
                "typeId": "presentation.history",
                "payload": {"action": action}
            }]
        })
    };
    for (action, base_revision, expected_ref_count) in
        [("undo", 2_u64, 1_i64), ("redo", 3_u64, 2_i64)]
    {
        let transaction_id = format!("presentation-image-{action}");
        let (status, history_result) = app
            .json(
                Request::post(format!("/api/artifacts/{id}/transactions"))
                    .header("content-type", "application/json")
                    .header("if-match", format!("\"{base_revision}\""))
                    .header("x-transaction-id", &transaction_id)
                    .body(Body::from(
                        history_transaction(action, base_revision).to_string(),
                    ))
                    .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::OK, "response: {history_result}");
        assert_eq!(
            db::get_artifact_asset(&app.pool, &id, &asset_id)
                .await
                .unwrap()
                .unwrap()
                .ref_count,
            expected_ref_count
        );
    }

    let (status, protected) = app
        .json(
            Request::delete(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "response: {protected}");
    assert!(protected["error"]
        .as_str()
        .unwrap()
        .contains("仍被 snapshot 引用"));
}

#[tokio::test]
async fn presentation_created_before_restart_retains_v5_deck_and_read_routes() {
    let data_dir =
        std::env::temp_dir().join(format!("oo-presentation-restart-{}", uuid::Uuid::new_v4()));

    let first_server = persistent_router(&data_dir).await;
    let (status, created) = router_json(
        &first_server,
        Request::post("/api/artifacts")
            .header("content-type", "application/json")
            .body(Body::from(
                json!({"kind": "presentation", "title": "Restart-safe deck"}).to_string(),
            ))
            .unwrap(),
    )
    .await;
    assert_eq!(status, StatusCode::CREATED, "response: {created}");
    let id = created["id"]
        .as_str()
        .expect("presentation artifact id")
        .to_owned();

    // A process restart must recreate both the SQLite pool and blob store. Do
    // not reuse an AppState here: this is the failure mode that previously
    // produced the legacy unsupported-engine fallback in the editor.
    drop(first_server);
    let restarted_server = persistent_router(&data_dir).await;

    let (status, snapshot) = router_json(
        &restarted_server,
        Request::get(format!("/api/artifacts/{id}/snapshot"))
            .body(Body::empty())
            .unwrap(),
    )
    .await;
    assert_eq!(status, StatusCode::OK, "response: {snapshot}");
    assert_eq!(
        snapshot["artifact"]["schemaVersion"],
        CURRENT_SCHEMA_VERSION
    );
    assert_eq!(snapshot["artifact"]["kind"], "presentation");
    assert_eq!(snapshot["artifact"]["payload"]["kind"], "presentation");
    assert_eq!(
        snapshot["artifact"]["payload"]["data"]["theme"]["id"],
        "default"
    );

    let (status, projection) = router_json(
        &restarted_server,
        Request::get(format!("/api/artifacts/{id}/projection/presentation"))
            .body(Body::empty())
            .unwrap(),
    )
    .await;
    assert_eq!(status, StatusCode::OK, "response: {projection}");
    assert_eq!(projection["projection"], "presentation");
    assert_eq!(projection["data"]["slideCount"], 0);

    let (status, outline) = router_json(
        &restarted_server,
        Request::get(format!("/api/artifacts/{id}/presentation/outline"))
            .body(Body::empty())
            .unwrap(),
    )
    .await;
    assert_eq!(status, StatusCode::OK, "response: {outline}");
    assert_eq!(outline["projection"], "presentationOutline");
    assert_eq!(outline["data"]["items"], json!([]));

    // History state is artifact-level metadata. Presentation must not be
    // rejected by the old Document-only history guard after a cold restart.
    let (status, history) = router_json(
        &restarted_server,
        Request::get(format!("/api/artifacts/{id}/history"))
            .body(Body::empty())
            .unwrap(),
    )
    .await;
    assert_eq!(status, StatusCode::OK, "response: {history}");
    assert_eq!(history, json!({"canUndo": false, "canRedo": false}));

    drop(restarted_server);
    std::fs::remove_dir_all(data_dir).ok();
}

#[tokio::test]
async fn artifact_events_feed_is_revision_ordered_and_replayable() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "document", "title": "Events"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();

    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let block_id = snapshot["artifact"]["payload"]["data"]["blocks"][0]["id"]
        .as_str()
        .unwrap();
    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": "events-transaction",
        "intentId": "events-intent",
        "artifactId": id,
        "actorId": "dev-user",
        "baseRevision": 1,
        "origin": "local",
        "commands": [{
            "commandId": "events-command",
            "typeId": "document.replaceBlockText",
            "payload": {
                "type": "replaceBlockText",
                "blockId": block_id,
                "content": {"text": "event revision", "runs": []}
            }
        }]
    });
    let (status, _) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "events-transaction")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);

    let (status, page) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/events?sinceRevision=0&limit=1"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{page}");
    assert_eq!(page["artifactId"], id);
    assert_eq!(page["revision"], 2);
    assert_eq!(page["events"][0]["typeId"], "artifact.created");
    assert!(page["events"][0].get("status").is_none());
    assert!(page["events"][0].get("claimedBy").is_none());
    let next_cursor = page["nextCursor"].as_str().expect("next event cursor");

    let (status, next_page) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/events?cursor={next_cursor}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(next_page["events"][0]["typeId"], "document.blockUpdated");

    let (status, empty) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/events?sinceRevision=2"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert!(empty["events"].as_array().unwrap().is_empty());

    let (status, invalid) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/events?cursor=bad"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
    assert_eq!(invalid["code"], "bad_request");
}

#[tokio::test]
async fn canonical_collection_and_document_creation_use_artifact_shape() {
    let app = TestApp::new().await;

    let (status, body) = app
        .json(Request::get("/api/artifacts").body(Body::empty()).unwrap())
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(body["artifacts"], json!([]));

    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "document", "title": "Canonical"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED, "响应：{created}");
    assert_eq!(created["kind"], "document");
    assert_eq!(created["title"], "Canonical");

    let id = created["id"].as_str().expect("created artifact id");
    let (status, meta) = app
        .json(
            Request::get(format!("/api/artifacts/{id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(meta["kind"], "document");

    let (status, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(snapshot["artifact"]["artifactId"], id);
    assert_eq!(snapshot["artifact"]["payload"]["kind"], "document");

    let (status, source) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/source"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert!(source.is_empty(), "blank document has no source bytes");

    let (status, exported) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/export/docx"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(
        status,
        StatusCode::OK,
        "导出响应：{}",
        String::from_utf8_lossy(&exported)
    );
    assert!(
        !exported.is_empty(),
        "exported blank document is a valid docx"
    );

    let (status, _) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/export/pdf"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
}

#[tokio::test]
async fn asset_routes_verify_bytes_and_delete_unreferenced() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind": "document"}).to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();

    const BOUNDARY: &str = "----oo-asset-contract";
    let bytes = b"asset-bytes";
    let mut body = Vec::new();
    body.extend_from_slice(
        format!(
            "--{BOUNDARY}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"hello.txt\"\r\nContent-Type: text/plain\r\n\r\n"
        )
        .as_bytes(),
    );
    body.extend_from_slice(bytes);
    body.extend_from_slice(format!("\r\n--{BOUNDARY}--\r\n").as_bytes());
    let (status, asset) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/assets"))
                .header(
                    "content-type",
                    format!("multipart/form-data; boundary={BOUNDARY}"),
                )
                .body(Body::from(body))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED, "响应：{asset}");
    assert_eq!(asset["fileName"], "hello.txt");
    assert_eq!(asset["contentType"], "text/plain");
    assert_eq!(asset["size"], bytes.len());
    assert_eq!(asset["refCount"], 0);
    let asset_id = asset["assetId"].as_str().unwrap();

    let (status, listed) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/assets"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(listed["assets"].as_array().unwrap().len(), 1);

    let (status, downloaded) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(downloaded, bytes);

    let (status, _) = app
        .send(
            Request::delete(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::NO_CONTENT);
    let (status, _) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::NOT_FOUND);

    let (status, corruptible) = app
        .upload_artifact_asset(id, "corrupt.bin", "application/octet-stream", b"verified")
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let corruptible_id = corruptible["assetId"].as_str().unwrap();
    tokio::fs::write(
        app.dir.join(format!("{id}/assets/{corruptible_id}")),
        b"tampered",
    )
    .await
    .unwrap();
    let (status, _) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{corruptible_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::INTERNAL_SERVER_ERROR);
}

#[tokio::test]
async fn docx_import_registers_media_as_referenced_assets() {
    let app = TestApp::new().await;
    let (status, imported) = app
        .upload_bytes("with-image.docx", &docx_with_image())
        .await;
    assert_eq!(status, StatusCode::CREATED, "响应：{imported}");
    let id = imported["id"].as_str().unwrap();
    let (status, listed) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/assets"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{listed}");
    let assets = listed["assets"].as_array().unwrap();
    assert_eq!(assets.len(), 1);
    assert_eq!(assets[0]["fileName"], "image1.png");
    assert_eq!(assets[0]["contentType"], "image/png");
    assert_eq!(assets[0]["refCount"], 1);
    let asset_id = assets[0]["assetId"].as_str().unwrap();
    let (status, bytes) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(bytes, b"png-bytes");
    let (status, exported) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/export/docx"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    let roundtrip = oo_docx::parse_docx_with_assets(&exported, "exported-image")
        .expect("图片资产应随 DOCX 导出并可重新导入");
    assert_eq!(roundtrip.assets.len(), 1);
    assert_eq!(roundtrip.assets[0].bytes, b"png-bytes");
    let (status, _) = app
        .send(
            Request::delete(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
}

#[tokio::test]
async fn pptx_import_persists_media_assets_and_export_resolves_them() {
    let app = TestApp::new().await;
    let source_bytes = pptx_with_image();
    let source = oo_pptx::parse_pptx_with_report(&source_bytes).unwrap();
    assert!(source.loss_report.unsupported.is_empty());
    let (status, imported) = app.upload_bytes("with-image.pptx", &source_bytes).await;
    assert_eq!(status, StatusCode::CREATED, "响应：{imported}");
    let id = imported["id"].as_str().unwrap();
    let (status, listed) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/assets"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{listed}");
    let assets = listed["assets"].as_array().unwrap();
    assert_eq!(assets.len(), 1);
    assert_eq!(assets[0]["contentType"], "image/png");
    assert_eq!(assets[0]["refCount"], 1);
    let asset_id = assets[0]["assetId"].as_str().unwrap();
    let (status, bytes) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(bytes, b"\x89PNG\r\n\x1a\npptx-image-bytes");

    let (status, exported) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/export/pptx"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(
        status,
        StatusCode::OK,
        "导出响应：{}",
        String::from_utf8_lossy(&exported)
    );
    let roundtrip = oo_pptx::parse_pptx_with_report(&exported).unwrap();
    assert!(roundtrip.loss_report.unsupported.is_empty());
    assert!(oo_pptx::semantic_diff(&source.deck, &roundtrip.deck).is_equivalent());
    assert_eq!(
        roundtrip.deck.slides[0].notes.as_deref(),
        Some("server roundtrip note")
    );
    assert_eq!(
        roundtrip.deck.slides[0]
            .transition
            .as_ref()
            .unwrap()
            .duration_ms,
        650
    );
    assert_eq!(roundtrip.deck.slides[0].timeline.entries.len(), 1);
    assert_eq!(roundtrip.assets.len(), 1);
    assert_eq!(
        roundtrip.assets[0].bytes,
        b"\x89PNG\r\n\x1a\npptx-image-bytes"
    );
}

#[tokio::test]
async fn document_projections_are_bounded_and_keep_canonical_block_refs() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind": "document"}).to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();

    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": "toc-heading-transaction",
        "intentId": "toc-heading-intent",
        "artifactId": id,
        "actorId": "browser-client",
        "baseRevision": 1,
        "origin": "local",
        "commands": [
            {
                "commandId": "toc-heading-kind",
                "typeId": "document.convertBlock",
                "payload": {"type": "convertBlock", "blockId": "block-1", "kind": {"type": "heading", "level": 2}}
            },
            {
                "commandId": "toc-heading-text",
                "typeId": "document.replaceBlockText",
                "payload": {"type": "replaceBlockText", "blockId": "block-1", "content": {"text": "路线图 😀", "runs": []}}
            }
        ]
    });
    let (status, commit) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "toc-heading-transaction")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{commit}");

    let (status, toc) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/toc?limit=1"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{toc}");
    assert_eq!(toc["projection"], "tableOfContents");
    assert_eq!(toc["revision"], 2);
    assert_eq!(toc["data"]["items"][0]["blockId"], "block-1");
    assert_eq!(toc["data"]["items"][0]["level"], 2);
    assert_eq!(toc["data"]["items"][0]["text"], "路线图 😀");

    let (status, outline) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/outline?include=headingPath"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{outline}");
    assert_eq!(outline["projection"], "outline");
    assert_eq!(outline["data"]["items"][0]["blockId"], "block-1");
    assert_eq!(outline["data"]["items"][0]["kind"], "heading");
    assert!(outline["data"]["items"][0]["parentId"].is_null());

    let (status, block_refs) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/blocks?include=content,headingPath,refs&limit=1"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{block_refs}");
    assert_eq!(block_refs["projection"], "block");
    assert_eq!(block_refs["data"]["items"][0]["blockId"], "block-1");
    assert!(block_refs["data"]["items"][0]["headingPath"].is_array());

    let (status, invalid_limit) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/blocks?limit=0"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
    assert_eq!(invalid_limit["code"], "bad_request");

    let (status, block) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/blocks/block-1?include=content,refs"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "响应：{block}");
    assert_eq!(block["projection"], "block");
    assert_eq!(block["data"]["blockId"], "block-1");
    assert!(block["data"]["content"].is_object());
    assert_eq!(block["data"]["refs"][0]["artifactId"], id);
    assert_eq!(block["data"]["refs"][0]["blockId"], "block-1");
    assert_eq!(
        block["data"]["refs"],
        block_refs["data"]["items"][0]["refs"]
    );

    let (status, invalid_include) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/outline?include=payload"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
    assert_eq!(invalid_include["code"], "bad_request");

    let (status, invalid_budget) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/outline?maxBytes=1"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST);
    assert_eq!(invalid_budget["code"], "bad_request");

    let (status, exceeded) = app
        .json(
            Request::get(format!(
                "/api/artifacts/{id}/blocks/block-1?include=content,refs&maxBytes=256"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::PAYLOAD_TOO_LARGE);
    assert_eq!(exceeded["code"], "projection_budget_exceeded");
    assert_eq!(exceeded["maxBytes"], 256);
}

#[tokio::test]
async fn canonical_create_persists_each_artifact_kind_without_downgrade() {
    let app = TestApp::new().await;
    for (kind, title) in [
        ("spreadsheet", "Sheet"),
        ("presentation", "Deck"),
        ("mindmap", "Map"),
        ("whiteboard", "Board"),
    ] {
        let (status, body) = app
            .json(
                Request::post("/api/artifacts")
                    .header("content-type", "application/json")
                    .body(Body::from(
                        json!({"kind": kind, "title": title}).to_string(),
                    ))
                    .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::CREATED, "响应：{body}");
        assert_eq!(body["kind"], kind);
        let id = body["id"].as_str().expect("artifact id");
        let (status, snapshot) = app
            .json(
                Request::get(format!("/api/artifacts/{id}/snapshot"))
                    .body(Body::empty())
                    .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::OK);
        assert_eq!(snapshot["artifact"]["kind"], kind);
        assert_eq!(snapshot["artifact"]["payload"]["kind"], kind);
    }
}

#[tokio::test]
async fn canonical_import_and_export_dispatch_by_artifact_kind() {
    let app = TestApp::new().await;
    let model = SpreadsheetModel {
        metadata: SpreadsheetMetadata::default(),
        sheets: vec![SheetModel {
            id: "sheet-1".into(),
            name: "Sheet 1".into(),
            cells: vec![CellModel {
                row: 1,
                column: 1,
                value: Some(Value::String("hello".into())),
                formula: None,
                attrs: Default::default(),
                style: None,
            }],
            metadata: SheetMetadata::default(),
        }],
    };
    let bytes = oo_xlsx::write_xlsx(&model).unwrap();
    let boundary = "----ooartifact";
    let mut body = Vec::new();
    body.extend_from_slice(
        format!(
            "--{boundary}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"table.xlsx\"\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
        )
        .as_bytes(),
    );
    body.extend_from_slice(&bytes);
    body.extend_from_slice(format!("\r\n--{boundary}--\r\n").as_bytes());
    let (status, imported) = app
        .json(
            Request::post("/api/artifacts/import")
                .header(
                    "content-type",
                    format!("multipart/form-data; boundary={boundary}"),
                )
                .body(Body::from(body))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED, "响应：{imported}");
    assert_eq!(imported["kind"], "spreadsheet");
    let id = imported["id"].as_str().expect("spreadsheet id");

    let (status, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(snapshot["artifact"]["payload"]["kind"], "spreadsheet");

    let (status, exported) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/export/xlsx"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert!(exported.starts_with(b"PK"));
}

#[tokio::test]
async fn presentation_presence_is_ephemeral_and_never_creates_a_transaction() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"id": "presence-deck", "kind": "presentation", "title": "Presence"})
                        .to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    seed_presentation_fixture(&app, id).await;
    let payload = json!({
        "slideId": "slide-1",
        "selectedNodeIds": ["node-1"],
        "cursor": { "x": 42.5, "y": 21.0 }
    });
    let (status, body) = app
        .send(
            Request::put(format!("/api/artifacts/{id}/presence/browser-1"))
                .header("content-type", "application/json")
                .body(Body::from(payload.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(
        status,
        StatusCode::NO_CONTENT,
        "{}",
        String::from_utf8_lossy(&body)
    );

    let (status, page) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/presence"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(page["participants"][0]["slideId"], "slide-1");
    assert_eq!(page["participants"][0]["cursor"]["x"], 42.5);
    assert!(db::get_artifact_history(&app.pool, id, false)
        .await
        .unwrap()
        .is_none());
    assert!(db::get_artifact_history(&app.pool, id, true)
        .await
        .unwrap()
        .is_none());
}

#[tokio::test]
async fn mindmap_markdown_json_and_verified_assets_round_trip() {
    let app = TestApp::new().await;
    let markdown = b"# Product roadmap\n\n> Shared note\n\n## Milestone one\n\n## Milestone two\n";
    let (status, imported) = app.upload_bytes("roadmap.md", markdown).await;
    assert_eq!(status, StatusCode::CREATED, "response: {imported}");
    assert_eq!(imported["kind"], "mindmap");
    let id = imported["id"].as_str().unwrap();

    let (status, exported_markdown) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/export/md"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    let exported_markdown = String::from_utf8(exported_markdown).unwrap();
    assert!(exported_markdown.contains("# Product roadmap"));
    assert!(exported_markdown.contains("> Shared note"));

    let (status, json_headers, exported_json) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{id}/export/json"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(
        json_headers["content-type"],
        "application/vnd.open-office.mindmap+json"
    );
    assert!(json_headers["content-disposition"]
        .to_str()
        .unwrap()
        .contains(".mindmap.json"));
    let package = parse_mindmap_exchange(&exported_json).unwrap();
    assert_eq!(package.format, "open-office-mindmap");
    assert!(package.assets.is_empty());
    let (status, json_copy) = app
        .upload_bytes("roadmap.mindmap.json", &exported_json)
        .await;
    assert_eq!(status, StatusCode::CREATED, "response: {json_copy}");
    assert_eq!(json_copy["kind"], "mindmap");

    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "mindmap", "title": "Images"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let image_map_id = created["id"].as_str().unwrap();
    let (status, asset) = app
        .upload_artifact_asset(image_map_id, "topic.png", "image/png", b"verified-image")
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let asset_id = asset["assetId"].as_str().unwrap();
    let transaction_id = "mindmap-image-1";
    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": transaction_id,
        "intentId": "mindmap-image-intent",
        "artifactId": image_map_id,
        "actorId": "dev-user",
        "baseRevision": 1,
        "origin": "local",
        "commands": [
            {"commandId": "add-root", "typeId": "mindmap.addNode", "payload": {
                "type": "addNode", "nodeId": "root", "parentId": null,
                "content": {"text": "Image topic", "runs": []}, "attrs": {}, "index": 0
            }},
            {"commandId": "set-image", "typeId": "mindmap.setNodeSupplement", "payload": {
                "type": "setNodeSupplement", "nodeId": "root", "supplement": {
                    "note": null, "hyperlink": null, "markers": [],
                    "image": {"assetId": asset_id, "alt": "topic", "width": null, "height": null}
                }
            }},
            {"commandId": "add-boundary", "typeId": "mindmap.addBoundary", "payload": {
                "type": "addBoundary", "boundary": {
                    "id": "boundary", "rootNodeId": "root", "label": {"text": "Scope", "runs": []}
                }
            }},
            {"commandId": "add-formula", "typeId": "mindmap.addFormula", "payload": {
                "type": "addFormula", "formula": {
                    "id": "formula", "nodeId": "root", "source": "x^2", "display": "block"
                }
            }}
        ]
    });
    let (status, committed) = app
        .json(
            Request::post(format!("/api/artifacts/{image_map_id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", transaction_id)
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {committed}");
    assert_eq!(
        db::get_artifact_asset(&app.pool, image_map_id, asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        1
    );

    let (status, markdown_headers, _) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{image_map_id}/export/md"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(
        markdown_headers["x-mindmap-losses"],
        "boundary:1,formula:1,nodeImage:1"
    );

    let (status, svg_headers, exported_svg) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{image_map_id}/export/svg"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(svg_headers["content-type"], "image/svg+xml; charset=utf-8");
    assert!(svg_headers["content-disposition"]
        .to_str()
        .unwrap()
        .contains(".svg"));
    let exported_svg = String::from_utf8(exported_svg).unwrap();
    assert!(exported_svg.starts_with("<svg xmlns="));
    assert!(exported_svg.contains("data-kind=\"node-image\""));
    assert!(exported_svg.contains("data-kind=\"boundary\""));
    assert!(exported_svg.contains("data-kind=\"formula\""));
    assert!(exported_svg.contains("data:image/png;base64,"));
    assert!(!exported_svg.contains("selection"));
    assert!(!exported_svg.contains("presence"));

    let (status, pdf_headers, exported_pdf) = app
        .send_with_headers(
            Request::get(format!(
                "/api/artifacts/{id}/export/pdf?paper=a4&orientation=landscape&mode=fit"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(pdf_headers["content-type"], "application/pdf");
    assert_eq!(pdf_headers["x-mindmap-losses"], "fontSubstitution:1");
    assert!(pdf_headers["content-disposition"]
        .to_str()
        .unwrap()
        .contains(".pdf"));
    assert!(exported_pdf.starts_with(b"%PDF-"));

    let (status, exported_with_asset) = app
        .send(
            Request::get(format!("/api/artifacts/{image_map_id}/export/json"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    let package = parse_mindmap_exchange(&exported_with_asset).unwrap();
    assert_eq!(package.assets.len(), 1);
    assert_eq!(package.assets[0].asset_id, asset_id);
    let (status, imported_copy) = app
        .upload_bytes("portable-asset.mindmap.json", &exported_with_asset)
        .await;
    assert_eq!(status, StatusCode::CREATED, "response: {imported_copy}");
    let copy_id = imported_copy["id"].as_str().unwrap();
    let (_, copy_snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{copy_id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let remapped_asset_id = copy_snapshot["artifact"]["payload"]["data"]["nodes"][0]["supplement"]
        ["image"]["assetId"]
        .as_str()
        .unwrap();
    assert_ne!(remapped_asset_id, asset_id);
    assert_eq!(
        copy_snapshot["artifact"]["payload"]["data"]["boundaries"][0]["id"],
        "boundary"
    );
    assert_eq!(
        copy_snapshot["artifact"]["payload"]["data"]["formulas"][0]["source"],
        "x^2"
    );
    let copy_artifact: ArtifactEnvelope =
        serde_json::from_value(copy_snapshot["artifact"].clone()).unwrap();
    let ArtifactPayload::Mindmap(mut copied_model) = copy_artifact.payload else {
        panic!("copy must remain a Mindmap");
    };
    let mut exported_model = package.model.clone();
    exported_model.nodes[0]
        .supplement
        .image
        .as_mut()
        .unwrap()
        .asset_id = "normalized-asset".into();
    copied_model.nodes[0]
        .supplement
        .image
        .as_mut()
        .unwrap()
        .asset_id = "normalized-asset".into();
    assert_eq!(copied_model, exported_model);
    let (status, copied_asset) = app
        .send(
            Request::get(format!(
                "/api/artifacts/{copy_id}/assets/{remapped_asset_id}"
            ))
            .body(Body::empty())
            .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(copied_asset, b"verified-image");
    assert_eq!(
        db::get_artifact_asset(&app.pool, copy_id, remapped_asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        1
    );

    let mut tampered: Value = serde_json::from_slice(&exported_with_asset).unwrap();
    tampered["assets"][0]["checksum"] = Value::String("0".repeat(64));
    let (status, rejected) = app
        .upload_bytes(
            "tampered.mindmap.json",
            &serde_json::to_vec(&tampered).unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "response: {rejected}");
    assert!(rejected["error"]
        .as_str()
        .unwrap()
        .contains("checksum 不匹配"));
}

#[tokio::test]
async fn freemind_import_is_streamed_validated_and_preserves_original_source_type() {
    let app = TestApp::new().await;
    let fixture = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../fixtures/mindmap/freemind/basic.mm"
    ))
    .unwrap();
    let (status, imported) = app.upload_bytes("basic.mm", &fixture).await;
    assert_eq!(status, StatusCode::CREATED, "response: {imported}");
    assert_eq!(imported["kind"], "mindmap");
    assert!(imported["warnings"][0]
        .as_str()
        .unwrap()
        .contains("unsupportedFeature:1"));
    let id = imported["id"].as_str().unwrap();
    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let data = &snapshot["artifact"]["payload"]["data"];
    assert_eq!(data["nodes"].as_array().unwrap().len(), 3);
    assert_eq!(data["nodes"][0]["content"]["text"], "产品路线图");
    assert_eq!(
        data["nodes"][0]["supplement"]["note"]["text"],
        "共享说明\n第二行"
    );
    assert_eq!(data["edges"][0]["sourceId"], "node-2");
    assert_eq!(data["edges"][0]["targetId"], "node-3");

    let (status, headers, source) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{id}/source"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(
        headers["content-type"],
        "application/x-freemind; charset=utf-8"
    );
    assert!(headers["content-disposition"]
        .to_str()
        .unwrap()
        .contains(".mm"));
    assert!(String::from_utf8(source).unwrap().contains("<map version="));

    let (status, rejected) = app
        .upload_bytes(
            "malicious.mm",
            br#"<!DOCTYPE map [<!ENTITY x "boom">]><map><node TEXT="&x;"/></map>"#,
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "response: {rejected}");
    assert!(rejected["error"].as_str().unwrap().contains("禁止 DTD"));

    let (status, strict_rejected) = app
        .upload_bytes_with_mode("basic.mm", &fixture, "strict")
        .await;
    assert_eq!(status, StatusCode::NOT_IMPLEMENTED);
    assert!(strict_rejected["error"]
        .as_str()
        .unwrap()
        .contains("strict 导入拒绝有损内容"));
}

#[tokio::test]
async fn xmind_import_validates_package_remaps_assets_and_preserves_source_type() {
    let app = TestApp::new().await;
    let fixture = xmind_with_image();
    let (status, imported) = app.upload_bytes("roadmap.xmind", &fixture).await;
    assert_eq!(status, StatusCode::CREATED, "response: {imported}");
    assert_eq!(imported["kind"], "mindmap");
    assert_eq!(imported["warnings"], json!([]));
    let id = imported["id"].as_str().unwrap();

    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let data = &snapshot["artifact"]["payload"]["data"];
    assert_eq!(data["nodes"].as_array().unwrap().len(), 3);
    assert_eq!(data["nodes"][0]["content"]["text"], "产品路线图");
    assert_eq!(data["nodes"][0]["supplement"]["note"]["text"], "共享说明");
    assert_eq!(data["nodes"][0]["supplement"]["markers"][0], "priority-1");
    assert_eq!(data["edges"][0]["sourceId"], "node-2");
    assert_eq!(data["edges"][0]["targetId"], "node-3");
    assert_eq!(data["edges"][0]["label"]["text"], "依赖");
    let asset_id = data["nodes"][0]["supplement"]["image"]["assetId"]
        .as_str()
        .unwrap();
    assert_ne!(asset_id, "asset-1");

    let (status, listed) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/assets"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK, "response: {listed}");
    assert_eq!(listed["assets"][0]["assetId"], asset_id);
    assert_eq!(listed["assets"][0]["fileName"], "topic.png");
    assert_eq!(listed["assets"][0]["contentType"], "image/png");
    assert_eq!(listed["assets"][0]["refCount"], 1);
    let (status, bytes) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(bytes, b"xmind-image-bytes");

    let (status, headers, source) = app
        .send_with_headers(
            Request::get(format!("/api/artifacts/{id}/source"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(headers["content-type"], "application/vnd.xmind.workbook");
    assert!(headers["content-disposition"]
        .to_str()
        .unwrap()
        .contains(".xmind"));
    assert_eq!(source, fixture);

    let empty_package = {
        let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
        archive
            .start_file("manifest.json", SimpleFileOptions::default())
            .unwrap();
        archive.write_all(b"{}").unwrap();
        archive.finish().unwrap().into_inner()
    };
    let (status, rejected) = app
        .upload_bytes("missing-content.xmind", &empty_package)
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "response: {rejected}");
    assert!(rejected["error"]
        .as_str()
        .unwrap()
        .contains("缺少 content.json"));
}

#[tokio::test]
async fn mindmap_presence_is_ephemeral_graph_state() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "mindmap", "title": "Presence map"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let (status, _) = app
        .send(
            Request::put(format!("/api/artifacts/{id}/presence/map-browser"))
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"selectedNodeIds": ["root"], "cursor": {"x": 10, "y": 20}}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::NO_CONTENT);
    let (status, page) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/presence"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(page["participants"][0]["selectedNodeIds"][0], "root");
    assert_eq!(page["participants"][0]["cursor"]["y"], 20.0);
    assert!(db::get_artifact_history(&app.pool, id, false)
        .await
        .unwrap()
        .is_none());
}

#[tokio::test]
async fn mindmap_event_stream_pushes_durable_revision_and_ephemeral_presence() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind": "mindmap", "title": "Stream map"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let response = app
        .router
        .clone()
        .oneshot(
            Request::get(format!("/api/artifacts/{id}/event-stream?sinceRevision=1"))
                .header("authorization", bearer(DEFAULT_TEST_USER))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap();
    assert_eq!(response.status(), StatusCode::OK);
    assert_eq!(response.headers()["content-type"], "text/event-stream");

    let transaction = json!({
        "protocolVersion": 1,
        "transactionId": "stream-add-root",
        "intentId": "stream-add-root-intent",
        "artifactId": id,
        "actorId": "dev-user",
        "baseRevision": 1,
        "origin": "local",
        "commands": [{
            "commandId": "add-root",
            "typeId": "mindmap.addNode",
            "payload": {"type": "addNode", "nodeId": "root", "parentId": null, "content": {"text": "Root", "runs": []}, "attrs": {}, "index": 0}
        }]
    });
    let (status, _) = app
        .json(
            Request::post(format!("/api/artifacts/{id}/transactions"))
                .header("content-type", "application/json")
                .header("if-match", "\"1\"")
                .header("x-transaction-id", "stream-add-root")
                .body(Body::from(transaction.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);

    let mut body = response.into_body();
    let streamed = tokio::time::timeout(std::time::Duration::from_secs(3), async {
        let mut output = String::new();
        while let Some(frame) = body.frame().await {
            let frame = frame.unwrap();
            if let Some(data) = frame.data_ref() {
                output.push_str(&String::from_utf8_lossy(data));
            }
            if output.contains("event: revision") && output.contains("event: presence") {
                return output;
            }
        }
        output
    })
    .await
    .expect("event stream did not deliver within budget");
    assert!(streamed.contains("\"revision\":2"), "stream: {streamed}");
    assert!(streamed.contains("mindmap.node"), "stream: {streamed}");
    assert!(
        streamed.contains("\"structureChanged\":true"),
        "stream: {streamed}"
    );
}

#[tokio::test]
async fn transaction_ids_are_scoped_to_each_artifact_across_all_five_engines() {
    let app = TestApp::new().await;
    let cases = [
        (
            "document",
            "document.insertBlock",
            json!({"type": "insertBlock", "index": 0, "block": {"id": "scope-added-paragraph", "kind": {"type": "paragraph"}, "content": {"text": "Saved", "runs": []}}}),
        ),
        (
            "spreadsheet",
            "spreadsheet.createSheet",
            json!({"type": "createSheet", "id": "extra-sheet", "name": "Extra"}),
        ),
        (
            "presentation",
            "presentation.createSlide",
            json!({"type": "createSlide", "index": 0, "slide": {"id": "slide-1", "orderKey": "0", "name": "Slide 1", "nodes": [], "timeline": {"entries": []}}}),
        ),
        (
            "mindmap",
            "mindmap.addNode",
            json!({"type": "addNode", "nodeId": "root", "index": 0}),
        ),
        (
            "whiteboard",
            "whiteboard.addElement",
            json!({"type": "addElement", "index": 0, "element": {"id": "element-1", "typeId": "rect"}}),
        ),
    ];
    let mut event_ids = std::collections::HashSet::new();
    for (kind, type_id, payload) in cases {
        // Repeating each kind covers both same-engine and cross-engine collisions.
        for _ in 0..2 {
            let (status, created) = app
                .json(
                    Request::post("/api/artifacts")
                        .header("content-type", "application/json")
                        .body(Body::from(json!({"kind": kind}).to_string()))
                        .unwrap(),
                )
                .await;
            assert_eq!(status, StatusCode::CREATED, "{kind}: {created}");
            let id = created["id"].as_str().unwrap();
            let transaction = json!({
                "protocolVersion": 1, "transactionId": "shared:transaction", "intentId": "intent", "artifactId": id,
                "actorId": "test", "baseRevision": 1, "origin": "local",
                "commands": [{"commandId": "command", "typeId": type_id, "payload": payload}]
            });
            let request = || {
                Request::post(format!("/api/artifacts/{id}/transactions"))
                    .header("content-type", "application/json")
                    .header("if-match", "\"1\"")
                    .header("x-transaction-id", "shared:transaction")
                    .body(Body::from(transaction.to_string()))
                    .unwrap()
            };
            let (status, committed) = app.json(request()).await;
            assert_eq!(status, StatusCode::OK, "{kind}: {committed}");
            assert_eq!(committed["revision"], 2);
            assert!(!committed["events"].as_array().unwrap().is_empty());
            for event in committed["events"].as_array().unwrap() {
                assert!(
                    event_ids.insert(event["eventId"].as_str().unwrap().to_owned()),
                    "duplicate event: {event}"
                );
            }
            let (status, retry) = app.json(request()).await;
            assert_eq!(status, StatusCode::OK, "{kind} retry: {retry}");
            assert!(retry["events"].as_array().unwrap().is_empty());
            assert_eq!(
                db::get_artifact(&app.pool, id)
                    .await
                    .unwrap()
                    .unwrap()
                    .version,
                2
            );
        }
    }
}

fn document_transaction(
    id: &str,
    tx: &str,
    revision: u64,
    type_id: &str,
    payload: Value,
) -> Request<Body> {
    let origin = if type_id == "document.history" {
        payload["action"].as_str().unwrap().to_owned()
    } else {
        "local".to_owned()
    };
    Request::post(format!("/api/artifacts/{id}/transactions"))
        .header("content-type", "application/json")
        .header("if-match", format!("\"{revision}\""))
        .header("x-transaction-id", tx)
        .body(Body::from(
            json!({
                "protocolVersion": 1, "transactionId": tx, "intentId": tx, "artifactId": id,
                "actorId": "test", "baseRevision": revision, "origin": origin,
                "commands": [{"commandId": tx, "typeId": type_id, "payload": payload}]
            })
            .to_string(),
        ))
        .unwrap()
}

#[tokio::test]
async fn document_attachment_upload_commit_reopen_download_undo_and_redo() {
    let app = TestApp::new().await;
    let create = || {
        Request::post("/api/artifacts")
            .header("content-type", "application/json")
            .body(Body::from(r#"{"kind":"document"}"#))
            .unwrap()
    };
    let (status, created) = app.json(create()).await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let bytes = b"\0document attachment\xff\r\nend";
    let name = "附件.dat";
    let (status, asset) = app
        .upload_artifact_asset(id, name, "application/octet-stream", bytes)
        .await;
    assert_eq!(status, StatusCode::CREATED, "{asset}");
    assert_eq!(asset["fileName"], name);
    assert_eq!(asset["size"], bytes.len());
    let asset_id = asset["assetId"].as_str().unwrap();
    let attachment = json!({"assetId": asset_id, "fileName": name, "size": bytes.len()});
    let insert = |doc: &str, tx: &str, metadata: Value| {
        document_transaction(
            doc,
            tx,
            1,
            "document.insertAttachment",
            json!({"type":"insertAttachment", "blockId":"file-block",
            "index":1, "attachment": metadata}),
        )
    };
    let snapshot = |doc: &str| {
        Request::get(format!("/api/artifacts/{doc}/snapshot"))
            .body(Body::empty())
            .unwrap()
    };

    let (status, second) = app.json(create()).await;
    assert_eq!(status, StatusCode::CREATED);
    let other = second["id"].as_str().unwrap();
    let (status, failure) = app
        .json(insert(other, "foreign-asset", attachment.clone()))
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "{failure}");
    let (status, second_snapshot) = app.json(snapshot(other)).await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(second_snapshot["artifact"]["revision"], 1);
    for (field, wrong) in [("size", json!(1)), ("fileName", json!("other.png"))] {
        let mut forged = attachment.clone();
        forged[field] = wrong;
        let (status, failure) = app.json(insert(id, field, forged)).await;
        assert_eq!(status, StatusCode::BAD_REQUEST, "{failure}");
    }

    // Retry the same committed request after a lost response. Only one file block may appear.
    for _ in 0..2 {
        let (status, commit) = app
            .json(insert(id, "insert-file", attachment.clone()))
            .await;
        assert_eq!(status, StatusCode::OK, "{commit}");
        assert_eq!(commit["revision"], 2);
    }
    let asset_path = format!("/api/artifacts/{id}/assets/{asset_id}");
    for (revision, present) in [(2, true), (3, false), (4, true)] {
        if revision > 2 {
            let action = if present { "redo" } else { "undo" };
            let (status, commit) = app
                .json(document_transaction(
                    id,
                    action,
                    revision - 1,
                    "document.history",
                    json!({"action": action}),
                ))
                .await;
            assert_eq!(status, StatusCode::OK, "{commit}");
            assert_eq!(commit["revision"], revision);
        }
        let (status, reopened) = app.json(snapshot(id)).await;
        assert_eq!(status, StatusCode::OK);
        assert_eq!(reopened["artifact"]["revision"], revision);
        let model = &reopened["artifact"]["payload"]["data"];
        let roots = model["root"].as_array().unwrap();
        assert_eq!(roots.len(), if present { 2 } else { 1 });
        let file = model["blocks"]
            .as_array()
            .unwrap()
            .iter()
            .find(|block| block["id"] == "file-block");
        if present {
            assert_eq!(roots[1], "file-block");
            let file = file.expect("saved file block");
            assert_eq!(file["kind"]["type"], "attachment");
            assert_eq!(
                file["data"],
                json!({"type": "attachment", "data": attachment})
            );
            assert!(file["content"].is_null());
        } else {
            assert!(file.is_none());
        }

        // Undo removes the current reference, while revision 2 remains downloadable.
        let (status, refused) = app
            .json(Request::delete(&asset_path).body(Body::empty()).unwrap())
            .await;
        assert_eq!(status, StatusCode::BAD_REQUEST, "{refused}");
        let (status, headers, download) = app
            .send_with_headers(Request::get(&asset_path).body(Body::empty()).unwrap())
            .await;
        assert_eq!(status, StatusCode::OK);
        assert_eq!(headers["content-type"], "application/octet-stream");
        assert!(headers["content-disposition"]
            .to_str()
            .unwrap()
            .ends_with("filename*=UTF-8''%E9%99%84%E4%BB%B6.dat"));
        assert_eq!(download, bytes);
    }
}

#[tokio::test]
async fn deleting_an_image_from_current_snapshot_preserves_asset_for_undo_and_gc() {
    let app = TestApp::new().await;
    let (status, imported) = app.upload_bytes("image.docx", &docx_with_image()).await;
    assert_eq!(status, StatusCode::CREATED, "{imported}");
    let id = imported["id"].as_str().unwrap();
    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let block = snapshot["artifact"]["payload"]["data"]["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .find(|block| block["data"]["type"] == "image")
        .unwrap();
    let block_id = block["id"].as_str().unwrap();
    let asset_id = block["data"]["data"]["assetId"].as_str().unwrap();
    let (status, deleted) = app
        .json(document_transaction(
            id,
            "remove-image",
            1,
            "document.deleteBlock",
            json!({"type": "deleteBlock", "blockId": block_id}),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{deleted}");
    assert_eq!(
        db::get_artifact_asset(&app.pool, id, asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        1
    );
    // Export must resolve the selected version's asset set even when the
    // image is no longer reachable from the head revision.
    for (revision, count) in [(1, 1), (2, 0)] {
        let (status, bytes) = app
            .send(
                Request::get(format!(
                    "/api/artifacts/{id}/export/docx?version={revision}"
                ))
                .body(Body::empty())
                .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::OK);
        let exported = oo_docx::parse_docx_with_assets(&bytes, "exported-version").unwrap();
        assert_eq!(exported.assets.len(), count);
        if count == 1 {
            assert_eq!(exported.assets[0].bytes, b"png-bytes");
        }
    }
    // Simulate the upgrade's unindexed historical state, then exercise the
    // offline backfill against both retained canonical snapshots.
    sqlx::query("DELETE FROM artifact_snapshot_asset_indexes WHERE artifact_id = ?")
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    assert_eq!(
        db::get_artifact_asset(&app.pool, id, asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        0
    );
    assert!(!db::delete_artifact_asset(&app.pool, id, asset_id)
        .await
        .unwrap());
    assert_eq!(
        oo_server::asset_lifetime::rebuild_snapshot_asset_references(&app.pool, app.store.as_ref())
            .await
            .unwrap(),
        2
    );
    assert_eq!(
        oo_server::asset_lifetime::rebuild_snapshot_asset_references(&app.pool, app.store.as_ref())
            .await
            .unwrap(),
        0
    );
    assert_eq!(
        db::get_artifact_asset(&app.pool, id, asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        1
    );
    let (status, rejected) = app
        .json(
            Request::delete(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "{rejected}");
    sqlx::query("UPDATE artifact_assets SET updated_at = ? WHERE artifact_id = ?")
        .bind(chrono::Utc::now() - chrono::Duration::hours(48))
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    assert!(
        db::list_unreferenced_artifact_assets_before(&app.pool, chrono::Utc::now(), 100)
            .await
            .unwrap()
            .is_empty()
    );
    let (status, restored) = app
        .json(document_transaction(
            id,
            "undo-remove-image",
            2,
            "document.history",
            json!({"action": "undo"}),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{restored}");
    let (status, bytes) = app
        .send(
            Request::get(format!("/api/artifacts/{id}/assets/{asset_id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(bytes, b"png-bytes");
    assert_eq!(
        db::get_artifact_asset(&app.pool, id, asset_id)
            .await
            .unwrap()
            .unwrap()
            .ref_count,
        2
    );
}

#[tokio::test]
async fn event_stream_replays_every_revision_batch_instead_of_skipping_the_tail() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind": "mindmap"}).to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let initial_key = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .unwrap()
        .snapshot_key;
    for index in 0..101 {
        let entities = [format!("mindmap.edge\u{1f}edge-{index}")];
        let transaction_id = format!("summary-{index}");
        let key = format!("{id}/artifacts/{}.json", index + 2);
        let before = if index == 0 {
            initial_key.clone()
        } else {
            format!("{id}/artifacts/{}.json", index + 1)
        };
        db::commit_artifact_transaction(
            &app.pool,
            db::ArtifactTransactionCommit {
                id,
                expected_version: index + 1,
                snapshot_key: &key,
                transaction_id: &transaction_id,
                author_id: "dev-user",
                client_actor_id: "test",
                changed_entities: &entities,
                structure_changed: index == 100,
                origin: "local",
                commands_json: "[]",
                before_snapshot_key: &before,
                events: &[],
            },
        )
        .await
        .unwrap()
        .unwrap();
    }
    let mut artifact = ArtifactEnvelope::new(id, ArtifactPayload::Mindmap(Default::default()));
    artifact.revision = 102;
    seed_snapshot(&app, &format!("{id}/artifacts/102.json"), &artifact).await;
    let response = app
        .router
        .clone()
        .oneshot(
            Request::get(format!("/api/artifacts/{id}/event-stream?sinceRevision=1"))
                .header("authorization", bearer(DEFAULT_TEST_USER))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap();
    assert_eq!(response.status(), StatusCode::OK);
    let mut body = response.into_body();
    let notices = tokio::time::timeout(std::time::Duration::from_secs(3), async {
        let mut notices = Vec::<Value>::new();
        while let Some(frame) = body.frame().await {
            if let Some(data) = frame.unwrap().data_ref() {
                for line in String::from_utf8_lossy(data).lines() {
                    if let Some(json) = line.strip_prefix("data: ") {
                        let notice: Value = serde_json::from_str(json).unwrap();
                        if notice["kind"] == "revision" {
                            notices.push(notice);
                        }
                    }
                }
            }
            if notices
                .last()
                .is_some_and(|notice| notice["revision"] == 102)
            {
                break;
            }
        }
        notices
    })
    .await
    .expect("revision batches timed out");
    assert_eq!(notices.len(), 2);
    assert_eq!(notices[0]["revision"], 101);
    assert_eq!(notices[0]["changedEntities"].as_array().unwrap().len(), 100);
    assert_eq!(notices[1]["revision"], 102);
    assert_eq!(
        notices[1]["changedEntities"],
        json!(["mindmap.edge\u{1f}edge-100"])
    );
    assert_eq!(notices[1]["structureChanged"], true);
}

#[tokio::test]
async fn asset_backfill_rejects_missing_history_bytes_and_keeps_gc_disabled() {
    let app = TestApp::new().await;
    let (status, imported) = app.upload_bytes("image.docx", &docx_with_image()).await;
    assert_eq!(status, StatusCode::CREATED, "{imported}");
    let id = imported["id"].as_str().unwrap();
    let asset = db::list_artifact_assets(&app.pool, id)
        .await
        .unwrap()
        .remove(0);
    sqlx::query("DELETE FROM artifact_snapshot_asset_indexes WHERE artifact_id = ?")
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    app.store.delete(&asset.object_key).await.unwrap();
    assert!(
        oo_server::asset_lifetime::rebuild_snapshot_asset_references(&app.pool, app.store.as_ref())
            .await
            .is_err()
    );
    assert_eq!(
        db::unindexed_artifact_snapshot_keys(&app.pool)
            .await
            .unwrap()
            .len(),
        1
    );
    assert!(!db::delete_artifact_asset(&app.pool, id, &asset.asset_id)
        .await
        .unwrap());
    assert!(db::list_unreferenced_artifact_assets_before(
        &app.pool,
        chrono::Utc::now() + chrono::Duration::hours(48),
        100
    )
    .await
    .unwrap()
    .is_empty());
}

#[tokio::test]
async fn asset_backfill_rejects_a_snapshot_with_a_mismatched_registered_revision() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind": "document"}).to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let key = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .unwrap()
        .snapshot_key;
    let mut artifact = ArtifactEnvelope::new(
        id,
        ArtifactPayload::Document(oo_schema::DocumentModel::empty()),
    );
    artifact.revision = 2;
    let bytes = serde_json::to_vec(&artifact).unwrap();
    app.store.put(&key, &bytes).await.unwrap();
    // Valid bytes and integrity metadata do not grant permission to relabel
    // the immutable revision-1 registry entry as revision 2.
    db::register_blob_integrity(
        &app.pool,
        id,
        &key,
        "snapshot",
        &oo_server::store::checksum(&bytes),
        bytes.len() as i64,
    )
    .await
    .unwrap();
    sqlx::query("DELETE FROM artifact_snapshot_asset_indexes WHERE artifact_id = ?")
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    let result =
        oo_server::asset_lifetime::rebuild_snapshot_asset_references(&app.pool, app.store.as_ref())
            .await;
    assert!(result.is_err());
    assert!(result.unwrap_err().to_string().contains("revision"));
    assert_eq!(
        db::unindexed_artifact_snapshot_keys(&app.pool)
            .await
            .unwrap()
            .len(),
        1
    );
    assert!(db::get_artifact_snapshot(&app.pool, id, 2)
        .await
        .unwrap()
        .is_none());
}

#[tokio::test]
async fn whiteboard_history_is_durable_idempotent_and_rejects_forged_origin() {
    let app = TestApp::new().await;
    let (_, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind":"whiteboard"}).to_string()))
                .unwrap(),
        )
        .await;
    let id = created["id"].as_str().unwrap();
    let submit = |tx: &str, revision: u64, origin: &str, type_id: &str, payload: Value| {
        Request::post(format!("/api/artifacts/{id}/transactions"))
            .header("content-type", "application/json")
            .header("if-match", format!("\"{revision}\""))
            .header("x-transaction-id", tx)
            .body(Body::from(json!({"protocolVersion":1,"transactionId":tx,"intentId":tx,"artifactId":id,"actorId":"dev-user","baseRevision":revision,"origin":origin,"commands":[{"commandId":tx,"typeId":type_id,"payload":payload}]}).to_string())).unwrap()
    };
    let (status, added) = app
        .json(submit(
            "add",
            1,
            "local",
            "whiteboard.addElement",
            json!({"type":"addElement","index":0,"element":{"id":"rect","typeId":"rect"}}),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{added}");
    assert_eq!(added["canUndo"], true);
    let (status, invalid) = app
        .json(submit(
            "forged",
            2,
            "undo",
            "whiteboard.panCamera",
            json!({"type":"panCamera","dx":10,"dy":0}),
        ))
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "{invalid}");
    let (status, undone) = app
        .json(submit(
            "undo",
            2,
            "undo",
            "whiteboard.history",
            json!({"action":"undo"}),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{undone}");
    assert_eq!(undone["revision"], 3);
    assert_eq!(undone["canRedo"], true);
    let (_, retry) = app
        .json(submit(
            "undo",
            2,
            "undo",
            "whiteboard.history",
            json!({"action":"undo"}),
        ))
        .await;
    assert_eq!(retry["revision"], 3);
    assert!(retry["events"].as_array().unwrap().is_empty());
    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert!(snapshot["artifact"]["payload"]["data"]["elements"]
        .as_array()
        .unwrap()
        .is_empty());
    // No live engine survives an HTTP request: redo reconstructs its journal from durable records.
    let (status, redone) = app
        .json(submit(
            "redo",
            3,
            "redo",
            "whiteboard.history",
            json!({"action":"redo"}),
        ))
        .await;
    assert_eq!(status, StatusCode::OK, "{redone}");
    assert_eq!(redone["revision"], 4);
    assert_eq!(redone["canRedo"], false);
    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(
        snapshot["artifact"]["payload"]["data"]["elements"][0]["id"],
        "rect"
    );
    let (_, catalog) = app
        .json(
            Request::get("/api/capabilities")
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let board = catalog["artifacts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|item| item["kind"] == "whiteboard")
        .unwrap();
    assert_eq!(board["features"]["history"], "stable");
    assert!(board["commands"]
        .as_array()
        .unwrap()
        .iter()
        .any(|item| item["typeId"] == "whiteboard.history"));
}

#[tokio::test]
async fn artifact_title_compare_and_set_preserves_concurrent_rename() {
    let app = TestApp::new().await;
    let (_, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind":"document","title":"Original"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    let id = created["id"].as_str().unwrap();
    let rename = |title: &str| {
        Request::patch(format!("/api/artifacts/{id}"))
            .header("content-type", "application/json")
            .body(Body::from(
                json!({"title":title,"expectedTitle":"Original"}).to_string(),
            ))
            .unwrap()
    };
    let (status, first) = app.json(rename("Remote title")).await;
    assert_eq!(status, StatusCode::OK, "{first}");
    let (status, second) = app.json(rename("Local draft")).await;
    assert_eq!(status, StatusCode::CONFLICT, "{second}");
    let (status, retried) = app.json(rename("Remote title")).await;
    assert_eq!(status, StatusCode::OK, "{retried}");
    let (_, meta) = app
        .json(
            Request::get(format!("/api/artifacts/{id}"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(meta["title"], "Remote title");
}

#[tokio::test]
async fn revision_copy_preserves_only_selected_media_and_is_independent_after_deletion() {
    let app = TestApp::new().await;
    let (_, imported) = app.upload_bytes("image.docx", &docx_with_image()).await;
    let id = imported["id"].as_str().unwrap();
    let base = format!("/api/artifacts/{id}");
    let get = |uri: String| Request::get(uri).body(Body::empty()).unwrap();
    let copy = |version: i64, key: &str| {
        Request::post(format!("{base}/revisions/{version}/copy"))
            .header("x-transaction-id", key)
            .body(Body::empty())
            .unwrap()
    };
    let (_, original) = app.json(get(format!("{base}/snapshot"))).await;
    let block = original["artifact"]["payload"]["data"]["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .find(|b| b["data"]["type"] == "image")
        .unwrap();
    let asset_id = block["data"]["data"]["assetId"].as_str().unwrap();
    let original_asset = db::get_artifact_asset(&app.pool, id, asset_id)
        .await
        .unwrap()
        .unwrap();
    let (status, _) = app
        .json(document_transaction(
            id,
            "remove-media",
            1,
            "document.deleteBlock",
            json!({"type":"deleteBlock","blockId":block["id"]}),
        ))
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(app.send(copy(77, "missing")).await.0, StatusCode::NOT_FOUND);
    let ((status, created), (retry_status, retry)) =
        tokio::join!(app.json(copy(1, "copy-1")), app.json(copy(1, "copy-1")));
    assert_eq!(status, StatusCode::CREATED, "{created}");
    assert_eq!(retry_status, StatusCode::CREATED, "{retry}");
    assert_eq!(created, retry);
    assert_eq!(created["version"], 1);
    assert_eq!(app.send(copy(2, "copy-1")).await.0, StatusCode::CONFLICT);
    let copy_id = created["id"].as_str().unwrap();
    assert_ne!(id, copy_id);
    assert_eq!(
        sqlx::query_scalar::<_, i64>("SELECT COUNT(*) FROM artifacts")
            .fetch_one(&app.pool)
            .await
            .unwrap(),
        2
    );
    assert_eq!(
        db::artifact_history_state(&app.pool, copy_id)
            .await
            .unwrap(),
        (false, false)
    );
    let copied_asset = db::get_artifact_asset(&app.pool, copy_id, asset_id)
        .await
        .unwrap()
        .unwrap();
    assert_ne!(original_asset.object_key, copied_asset.object_key);
    assert_eq!(copied_asset.ref_count, 1);
    let (_, without) = app.json(copy(2, "copy-2")).await;
    assert!(
        db::list_artifact_assets(&app.pool, without["id"].as_str().unwrap())
            .await
            .unwrap()
            .is_empty()
    );
    assert_eq!(
        app.send(Request::delete(&base).body(Body::empty()).unwrap())
            .await
            .0,
        StatusCode::NO_CONTENT
    );
    app.store.delete(&original_asset.object_key).await.unwrap();
    let (_, snapshot) = app
        .json(get(format!("/api/artifacts/{copy_id}/snapshot")))
        .await;
    assert_eq!(
        snapshot["artifact"]["payload"],
        original["artifact"]["payload"]
    );
    assert_eq!(snapshot["artifact"]["artifactId"], copy_id);
    let (status, image) = app
        .send(get(format!("/api/artifacts/{copy_id}/assets/{asset_id}")))
        .await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(image, b"png-bytes");
    assert!(app
        .send(get(format!("/api/artifacts/{copy_id}/source")))
        .await
        .1
        .is_empty());
}

#[tokio::test]
async fn revision_copy_failure_never_publishes_a_partial_deck() {
    let app = TestApp::new().await;
    let (status, imported) = app.upload_bytes("deck.pptx", &pptx_with_image()).await;
    assert_eq!(status, StatusCode::CREATED);
    let id = imported["id"].as_str().unwrap();
    let assets = db::list_artifact_assets(&app.pool, id).await.unwrap();
    let uri = format!("/api/artifacts/{id}/revisions/1/copy");
    let copy = || {
        Request::post(&uri)
            .header("x-transaction-id", "copy-deck")
            .body(Body::empty())
            .unwrap()
    };
    let (status, deck) = app.json(copy()).await;
    assert_eq!(status, StatusCode::CREATED, "{deck}");
    let copy_id = deck["id"].as_str().unwrap();
    app.store
        .put(&assets[0].object_key, b"corrupted")
        .await
        .unwrap();
    let failed = Request::post(&uri)
        .header("x-transaction-id", "bad-copy")
        .body(Body::empty())
        .unwrap();
    assert!(app.send(failed).await.0.is_server_error());
    assert_eq!(
        sqlx::query_scalar::<_, i64>("SELECT COUNT(*) FROM artifacts")
            .fetch_one(&app.pool)
            .await
            .unwrap(),
        2
    );
    let (status, bytes) = app
        .send(
            Request::get(format!("/api/artifacts/{copy_id}/export/pptx"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::OK);
    let deck = oo_pptx::parse_pptx_with_report(&bytes).unwrap();
    assert_eq!(
        deck.deck.slides[0].notes.as_deref(),
        Some("server roundtrip note")
    );
    assert_eq!(deck.deck.assets.len(), 1);
}

#[tokio::test]
async fn new_artifact_does_not_publish_if_initial_index_fails() {
    let app = TestApp::new().await;
    sqlx::query("CREATE TRIGGER fail_index BEFORE INSERT ON artifact_snapshot_asset_indexes BEGIN SELECT RAISE(ABORT, 'index failure'); END")
        .execute(&app.pool).await.unwrap();
    let (status, _) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(r#"{"kind":"spreadsheet"}"#))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::INTERNAL_SERVER_ERROR);
    for table in [
        "artifacts",
        "artifact_snapshots",
        "artifact_snapshot_asset_indexes",
    ] {
        let count: i64 =
            sqlx::query_scalar(sqlx::AssertSqlSafe(format!("SELECT COUNT(*) FROM {table}")))
                .fetch_one(&app.pool)
                .await
                .unwrap();
        assert_eq!(count, 0, "unexpected row in {table}");
    }
    assert!(app.store.list("").await.unwrap().is_empty());
}

#[tokio::test]
async fn concurrent_native_file_creation_indexes_each_first_snapshot_once() {
    // SQLite in-memory shared cache uses different locking from the real file.
    let dir = std::env::temp_dir().join(format!("oo-create-{}", uuid::Uuid::new_v4()));
    std::fs::create_dir_all(&dir).unwrap();
    let pool = db::connect(&format!("sqlite://{}/test.db", dir.display()))
        .await
        .unwrap();
    let app = Arc::new(TestApp::with_pool(dir, pool).await);
    let mut jobs = tokio::task::JoinSet::new();
    for kind in [
        "document",
        "spreadsheet",
        "presentation",
        "mindmap",
        "whiteboard",
    ]
    .into_iter()
    .cycle()
    .take(20)
    {
        let app = app.clone();
        jobs.spawn(async move {
            let (status, meta) = app
                .json(
                    Request::post("/api/artifacts")
                        .header("content-type", "application/json")
                        .body(Body::from(json!({"kind":kind}).to_string()))
                        .unwrap(),
                )
                .await;
            assert_eq!(status, StatusCode::CREATED, "{meta}");
            let id = meta["id"].as_str().unwrap();
            let counts: (i64, i64, i64) = sqlx::query_as(
                "SELECT (SELECT COUNT(*) FROM artifact_snapshots WHERE artifact_id=?1),
                        (SELECT COUNT(*) FROM artifact_snapshot_asset_indexes WHERE artifact_id=?1),
                        (SELECT COUNT(*) FROM artifact_blob_integrity WHERE artifact_id=?1)",
            )
            .bind(id)
            .fetch_one(&app.pool)
            .await
            .unwrap();
            assert_eq!(counts, (1, 1, 2));
            id.to_owned()
        });
    }
    let mut ids = std::collections::HashSet::new();
    while let Some(result) = jobs.join_next().await {
        assert!(ids.insert(result.unwrap()));
    }
    assert_eq!(ids.len(), 20);
    app.pool.close().await;
}

#[tokio::test]
async fn whiteboard_export_embeds_only_verified_images_from_the_selected_version() {
    let app = TestApp::new().await;
    let (_, file) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(r#"{"kind":"whiteboard"}"#))
                .unwrap(),
        )
        .await;
    let id = file["id"].as_str().unwrap();
    let (_, media) = app
        .upload_artifact_asset(
            id,
            "shape.svg",
            "image/svg+xml",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="25" height="25"/>"#,
        )
        .await;
    let asset_id = media["assetId"].as_str().unwrap();
    let (_, unrelated) = app
        .upload_artifact_asset(id, "other.png", "image/png", b"not on the canvas")
        .await;
    let add = |n: usize| {
        document_transaction(
            id,
            &format!("image-{n}"),
            n as u64 + 1,
            "whiteboard.addElement",
            json!({"type":"addElement","index":n,"element":{"id":format!("img-{n}"),"typeId":"whiteboard.image",
        "transform":{"x":5,"y":10,"width":72,"height":45,"rotation":15},"attrs":{"assetId":asset_id,"alt":"A & <B>","src":"https://example.com/spoof"}}}),
        )
    };
    for n in 0..2 {
        let (status, body) = app.json(add(n)).await;
        assert_eq!(status, StatusCode::OK, "{body}");
    }
    let get = |fmt: &str, version: usize| {
        Request::get(format!(
            "/api/artifacts/{id}/export/{fmt}?version={version}"
        ))
        .body(Body::empty())
        .unwrap()
    };
    for fmt in ["svg", "html"] {
        for version in 1..=3 {
            let (status, bytes) = app.send(get(fmt, version)).await;
            assert_eq!(status, StatusCode::OK);
            let text = String::from_utf8(bytes).unwrap();
            assert_eq!(
                text.matches("data:image/svg+xml;base64,PHN2Zy").count(),
                version - 1
            );
            assert_eq!(text.matches("A &amp; &lt;B&gt;").count(), version - 1);
            assert!(
                !text.contains("https://example.com")
                    && !text.contains("data:image/png")
                    && !text.contains("[图片]")
            );
        }
    }
    assert_ne!(unrelated["assetId"], media["assetId"]);
    let asset = db::get_artifact_asset(&app.pool, id, asset_id)
        .await
        .unwrap()
        .unwrap();
    app.store.put(&asset.object_key, b"corrupt").await.unwrap();
    assert_eq!(
        app.send(get("svg", 2)).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    assert_eq!(app.send(get("html", 1)).await.0, StatusCode::OK);
}

#[tokio::test]
async fn pdf_import_bounds_page_tree_and_verifies_the_immutable_source() {
    use lopdf::{dictionary, Document, Object};

    fn pdf(count: i64) -> Vec<u8> {
        let mut doc = Document::with_version("1.5");
        let pages = doc.new_object_id();
        let kids: Vec<Object> = (0..count)
            .map(|_| {
                doc.add_object(dictionary! {
                    "Type" => "Page", "Parent" => pages,
                    "MediaBox" => vec![0.into(), 0.into(), 400.into(), 500.into()],
                })
                .into()
            })
            .collect();
        doc.objects.insert(
            pages,
            dictionary! {
                "Type" => "Pages", "Count" => count, "Kids" => kids,
            }
            .into(),
        );
        let root = doc.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
        doc.trailer.set("Root", root);
        let mut bytes = Vec::new();
        doc.save_to(&mut bytes).unwrap();
        bytes
    }

    let app = TestApp::new().await;
    for bytes in [pdf(0), pdf(2001), b"plain text".to_vec()] {
        assert_eq!(
            app.upload_bytes("invalid.pdf", &bytes).await.0,
            StatusCode::BAD_REQUEST
        );
    }
    let mut bytes = pdf(2000);
    let (status, meta) = app.upload_bytes("pages.PDF", &bytes).await;
    assert_eq!(status, StatusCode::CREATED, "{meta}");
    let id = meta["id"].as_str().unwrap();
    let get = |path: &str| {
        Request::get(format!("/api/artifacts/{id}/{path}"))
            .body(Body::empty())
            .unwrap()
    };
    let paths = ["source", "export/pdf", "export/originalOrSvg"];
    for path in paths {
        let (status, headers, body) = app.send_with_headers(get(path)).await;
        assert_eq!(status, StatusCode::OK, "{path}");
        assert_eq!(headers["content-type"], "application/pdf");
        assert!(body == bytes);
    }
    for path in [
        "export/svg",
        "export/html",
        "export/json",
        "export/pdf?pageId=pdf-source",
    ] {
        assert_eq!(
            app.send(get(path)).await.0,
            StatusCode::BAD_REQUEST,
            "{path}"
        );
    }
    let key = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .unwrap()
        .source_key;
    // Preserve the length and header, so only a digest check detects the change.
    bytes[20] ^= 1;
    app.store.put(&key, &bytes).await.unwrap();
    for path in paths {
        assert_eq!(
            app.send(get(path)).await.0,
            StatusCode::INTERNAL_SERVER_ERROR,
            "{path}"
        );
    }
}

#[tokio::test]
async fn persisted_integrity_covers_edits_undo_redo_and_history_reads() {
    let app = TestApp::new().await;
    let (status, created) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(r#"{"kind":"document"}"#))
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::CREATED);
    let id = created["id"].as_str().unwrap();
    let get = |suffix: &str| {
        Request::get(format!("/api/artifacts/{id}/{suffix}"))
            .body(Body::empty())
            .unwrap()
    };
    let (_, snapshot) = app.json(get("snapshot")).await;
    let block = &snapshot["artifact"]["payload"]["data"]["blocks"][0]["id"];
    let edit = |tx: &str, base| {
        document_transaction(
            id,
            tx,
            base,
            "document.replaceBlockText",
            json!({"type":"replaceBlockText","blockId":block,"content":{"text":"blue","runs":[]}}),
        )
    };
    let history = |tx: &str, base, action: &str| {
        document_transaction(id, tx, base, "document.history", json!({"action":action}))
    };
    for command in [
        edit("edit", 1),
        history("undo", 2, "undo"),
        history("redo", 3, "redo"),
    ] {
        let (status, result) = app.json(command).await;
        assert_eq!(status, StatusCode::OK, "{result}");
    }
    for version in 1..=4 {
        let key = format!("{id}/artifacts/{version}.json");
        let bytes = app.store.get(&key).await.unwrap();
        let metadata = db::get_blob_integrity(&app.pool, &key)
            .await
            .unwrap()
            .expect("committed snapshot has no digest");
        assert_eq!(metadata.artifact_id, id);
        assert_eq!(metadata.object_kind, "snapshot");
        assert_eq!(metadata.size, bytes.len() as i64);
        assert_eq!(metadata.checksum, oo_server::store::checksum(&bytes));
    }
    // Same length, valid JSON and matching id/revision. Only the digest differs.
    for (version, paths) in [
        (2, vec!["revisions/2"]),
        (4, vec!["snapshot", "revisions/4", "outline", "export/docx"]),
    ] {
        let key = format!("{id}/artifacts/{version}.json");
        let bytes = app.store.get(&key).await.unwrap();
        let bad = String::from_utf8(bytes.clone())
            .unwrap()
            .replace("blue", "pink");
        assert_ne!(bad.as_bytes(), bytes);
        app.store.put(&key, bad.as_bytes()).await.unwrap();
        for path in paths {
            assert_eq!(
                app.send(get(path)).await.0,
                StatusCode::INTERNAL_SERVER_ERROR,
                "{path}"
            );
        }
        if version == 4 {
            assert_eq!(
                app.send(edit("on-corrupt-head", 4)).await.0,
                StatusCode::INTERNAL_SERVER_ERROR
            );
        }
        app.store.put(&key, &bytes).await.unwrap();
    }
    sqlx::query("CREATE TRIGGER fail_snapshot BEFORE INSERT ON artifact_blob_integrity WHEN NEW.object_kind='snapshot' BEGIN SELECT RAISE(ABORT,'blocked'); END").execute(&app.pool).await.unwrap();
    assert_eq!(
        app.send(edit("rollback", 4)).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    assert!(db::get_artifact_snapshot(&app.pool, id, 5)
        .await
        .unwrap()
        .is_none());
    assert!(app
        .store
        .get(&format!("{id}/artifacts/5.json"))
        .await
        .is_err());
    assert_eq!(app.json(get("snapshot")).await.1["artifact"]["revision"], 4);
    sqlx::query("DROP TRIGGER fail_snapshot")
        .execute(&app.pool)
        .await
        .unwrap();
    assert_eq!(app.send(edit("rollback", 4)).await.0, StatusCode::OK);
}

#[tokio::test]
async fn persisted_integrity_does_not_serve_another_artifacts_original() {
    let app = TestApp::new().await;
    let sample = include_bytes!("../../../fixtures/sample.docx");
    let (_, a) = app.upload_bytes("a.docx", sample).await;
    let (_, b) = app.upload_bytes("b.docx", sample).await;
    let id = a["id"].as_str().unwrap();
    let other = b["id"].as_str().unwrap();
    let source = || {
        Request::get(format!("/api/artifacts/{id}/source"))
            .body(Body::empty())
            .unwrap()
    };
    let key = db::get_artifact_blob_keys(&app.pool, id)
        .await
        .unwrap()
        .unwrap()
        .source_key;
    assert_eq!(app.send(source()).await.1, sample);
    sqlx::query(
        "UPDATE artifacts SET source_key=(SELECT source_key FROM artifacts WHERE id=?) WHERE id=?",
    )
    .bind(other)
    .bind(id)
    .execute(&app.pool)
    .await
    .unwrap();
    assert_eq!(
        app.send(source()).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
    let delete = Request::delete(format!("/api/artifacts/{id}"))
        .body(Body::empty())
        .unwrap();
    assert_eq!(app.send(delete).await.0, StatusCode::INTERNAL_SERVER_ERROR);
    assert!(db::get_artifact(&app.pool, id).await.unwrap().is_some());
    let other_key = db::get_artifact_blob_keys(&app.pool, other)
        .await
        .unwrap()
        .unwrap()
        .source_key;
    assert_eq!(app.store.get(&other_key).await.unwrap(), sample);
    assert!(
        db::register_blob_integrity(&app.pool, id, &other_key, "source", &"0".repeat(64), 0)
            .await
            .is_err()
    );
    assert!(
        db::register_blob_integrity(&app.pool, other, &other_key, "asset", &"0".repeat(64), 0)
            .await
            .is_err()
    );
    let (status, attachment) = app
        .upload_artifact_asset(id, "note.txt", "text/plain", sample)
        .await;
    assert_eq!(status, StatusCode::CREATED, "{attachment}");
    let asset = attachment["assetId"].as_str().unwrap();
    sqlx::query("UPDATE artifact_assets SET object_key=? WHERE artifact_id=? AND asset_id=?")
        .bind(&other_key)
        .bind(id)
        .bind(asset)
        .execute(&app.pool)
        .await
        .unwrap();
    let url = format!("/api/artifacts/{id}/assets/{asset}");
    for req in [Request::get(&url), Request::delete(&url)] {
        assert_eq!(
            app.send(req.body(Body::empty()).unwrap()).await.0,
            StatusCode::INTERNAL_SERVER_ERROR
        );
    }
    assert_eq!(app.store.get(&other_key).await.unwrap(), sample);
    sqlx::query("UPDATE artifacts SET source_key=? WHERE id=?")
        .bind(&key)
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    let mut corrupt = sample.to_vec();
    corrupt[32] ^= 1;
    app.store.put(&key, &corrupt).await.unwrap();
    assert_eq!(
        app.send(source()).await.0,
        StatusCode::INTERNAL_SERVER_ERROR
    );
}

#[tokio::test]
async fn nested_docx_audits_flattening_but_strict_leaves_no_file_or_asset() {
    let app = TestApp::new().await;
    let bytes = include_bytes!("../../../fixtures/import-export/nested-cell-pictures.docx");
    let (status, rejected) = app
        .upload_bytes_with_mode("nested.docx", bytes, "strict")
        .await;
    assert_eq!(status, StatusCode::NOT_IMPLEMENTED, "{rejected}");
    assert!(rejected["error"]
        .as_str()
        .unwrap()
        .contains("tableStructure:1"));
    assert_eq!(
        sqlx::query_scalar::<_, i64>(
            "SELECT (SELECT COUNT(*) FROM artifacts) + (SELECT COUNT(*) FROM artifact_assets) + (SELECT COUNT(*) FROM artifact_blob_integrity)"
        )
        .fetch_one(&app.pool).await.unwrap(), 0
    );
    assert!(std::fs::read_dir(&app.dir).unwrap().next().is_none());

    let (status, created) = app.upload_bytes("nested.docx", bytes).await;
    assert_eq!(status, StatusCode::CREATED, "{created}");
    let warnings = created["warnings"].as_array().unwrap();
    assert_eq!(warnings.len(), 1);
    assert!(warnings[0].as_str().unwrap().contains("嵌套表格"));
    let id = created["id"].as_str().unwrap();
    let get = |part: &str| {
        Request::get(format!("/api/artifacts/{id}/{part}"))
            .body(Body::empty())
            .unwrap()
    };
    let (status, source) = app.send(get("source")).await;
    assert_eq!(status, StatusCode::OK);
    assert_eq!(source, bytes);
    let (status, listed) = app.json(get("assets")).await;
    assert_eq!(status, StatusCode::OK);
    let assets = listed["assets"].as_array().unwrap();
    // The two drawings have different descriptions but share identical PNG bytes.
    assert_eq!(assets.len(), 1);
    let asset = &assets[0];
    assert_eq!(asset["refCount"], 2);
    let (status, image) = app
        .send(get(&format!(
            "assets/{}",
            asset["assetId"].as_str().unwrap()
        )))
        .await;
    assert_eq!(status, StatusCode::OK);
    let mut package = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    for name in ["word/media/asset-1.png", "word/media/asset-2.png"] {
        let mut expected = Vec::new();
        std::io::Read::read_to_end(&mut package.by_name(name).unwrap(), &mut expected).unwrap();
        assert_eq!(image, expected);
    }
    let (status, exported) = app.send(get("export/docx")).await;
    assert_eq!(status, StatusCode::OK);
    let (status, reimport) = app
        .upload_bytes_with_mode("expanded.docx", &exported, "strict")
        .await;
    assert_eq!(status, StatusCode::CREATED, "{reimport}");
    assert_eq!(reimport["warnings"], json!([]));
}
