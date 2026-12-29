use super::ownership::{call, create, get};
use super::*;

#[tokio::test]
async fn cloud_staging_exports_current_files_without_publishing_assets_or_mutating_history() {
    let app = TestApp::new().await;
    let dest = create(&app, "document").await;
    let before = get(&app, "alice", &format!("{dest}/snapshot")).await;
    let url = format!("{dest}/assets/from-cloud");
    for (kind, ext) in [
        ("document", "docx"),
        ("spreadsheet", "xlsx"),
        ("presentation", "pptx"),
        ("mindmap", "mindmap.json"),
        ("whiteboard", "whiteboard.json"),
    ] {
        let src = create(&app, kind).await;
        let list = format!("{src}/cloud-files");
        if kind == "presentation" {
            assert_eq!(get(&app, "alice", &list).await["files"], json!([]));
            let id = src.rsplit('/').next().unwrap();
            let mut request = transaction_request(
                id,
                json!({
                    "artifactId":id, "baseRevision":1,"actorId":"alice","protocolVersion":1,
                    "transactionId":"add-page","intentId":"add-page","origin":"local",
                    "commands":[{"commandId":"slide","typeId":"presentation.createSlide",
                    "payload":{"type":"createSlide","index":0,"slide":{"id":"a","orderKey":"a","name":"封面"}}}]
                }),
            );
            request
                .headers_mut()
                .insert("authorization", bearer("alice").parse().unwrap());
            assert_eq!(app.json(request).await.0, StatusCode::OK);
        }
        let menu = get(&app, "alice", &list).await;
        let name = format!("设计提案.{ext}");
        assert_eq!(
            menu["files"],
            json!([{"key":"current","fileName":name,"size":null}])
        );
        let choice = json!({"sourceId":menu["artifactId"],"version":menu["version"],"key":"current","fileName":name});
        let staged = call(&app, "alice", "POST", &url, choice.clone(), 201).await;
        assert_eq!(staged["fileName"], name);
        assert!(staged["size"].as_i64().unwrap() > 0);
        assert_eq!(staged["refCount"], 0);
        assert_eq!(staged["contentType"], "application/octet-stream");
        assert_eq!(
            get(&app, "alice", &format!("{dest}/cloud-files")).await["files"]
                .as_array()
                .unwrap()
                .len(),
            1
        );
        let stale =
            json!({"sourceId":menu["artifactId"],"version":99,"key":"current","fileName":name});
        call(&app, "alice", "POST", &url, stale, 409).await;
        let mut forged = choice.clone();
        forged["fileName"] = json!("../other.txt");
        call(&app, "alice", "POST", &url, forged, 409).await;
        call(
            &app,
            "alice",
            "POST",
            &format!("{src}/assets/from-cloud"),
            choice,
            400,
        )
        .await;
    }
    assert_eq!(
        get(&app, "alice", &format!("{dest}/snapshot")).await,
        before
    );
}

#[tokio::test]
async fn source_copy_and_destination_edit_rights_are_rechecked_when_staging() {
    let app = TestApp::new().await;
    let src = create(&app, "document").await;
    let dest = create(&app, "document").await;
    let url = format!("{dest}/assets/from-cloud");
    let list = format!("{src}/cloud-files");
    let menu = get(&app, "bob", &list).await;
    let choice = json!({"sourceId":menu["artifactId"],"version":menu["version"],"key":"current","fileName":menu["files"][0]["fileName"]});
    call(&app, "bob", "POST", &url, choice.clone(), 403).await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{dest}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    let policy_url = format!("{src}/security");
    let mut security = get(&app, "alice", &policy_url).await;
    security["allowCopy"] = json!(false);
    call(&app, "alice", "PUT", &policy_url, security, 200).await;
    call(&app, "bob", "GET", &list, Value::Null, 403).await;
    call(&app, "bob", "POST", &url, choice.clone(), 403).await;
    assert_eq!(
        get(&app, "alice", &format!("{dest}/assets")).await["assets"],
        json!([])
    );
    call(
        &app,
        "alice",
        "PUT",
        &format!("{src}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    call(&app, "bob", "POST", &url, choice, 201).await;
}
