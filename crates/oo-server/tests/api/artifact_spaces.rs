use super::*;
const ROOT: &str = "/api/artifacts/spaces";
async fn call(
    app: &TestApp,
    user: &str,
    method: &str,
    url: &str,
    data: Value,
    expected: u16,
) -> Value {
    let (status, body) = app
        .send(
            Request::builder()
                .method(method)
                .uri(url)
                .header("authorization", bearer(user))
                .header("content-type", "application/json")
                .body(Body::from(data.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(
        status.as_u16(),
        expected,
        "{method} {url} {data}: {}",
        String::from_utf8_lossy(&body)
    );
    serde_json::from_slice(&body).unwrap_or_default()
}
async fn list(app: &TestApp, user: &str) -> Value {
    call(app, user, "GET", ROOT, Value::Null, 200).await
}
async fn change(app: &TestApp, user: &str, id: &str, version: u64, action: Value, expected: u16) {
    call(
        app,
        user,
        "PATCH",
        &format!("{ROOT}/{id}"),
        json!({"version":version,"action":action}),
        expected,
    )
    .await;
}
async fn write(app: &TestApp, id: &str, revision: u64, expected: u16) {
    let mut request = transaction_request(
        id,
        json!({"protocolVersion":1,"transactionId":format!("space-{revision}"),"intentId":"intent",
        "artifactId":id,"actorId":"bob","baseRevision":revision,"origin":"local",
        "commands":[{"commandId":"edit","typeId":"document.replaceBlockText","payload":{"type":"replaceBlockText","blockId":"block-1","content":{"text":"inherited","runs":[]}}}]}),
    );
    request
        .headers_mut()
        .insert("authorization", bearer("bob").parse().unwrap());
    let (status, body) = app.send(request).await;
    assert_eq!(
        status.as_u16(),
        expected,
        "{}",
        String::from_utf8_lossy(&body)
    );
}
#[tokio::test]
async fn inherited_grants_cover_search_transactions_and_nested_folders() {
    let app = TestApp::new().await;
    let space = call(&app, "alice", "POST", ROOT, json!({"name":"项目"}), 201).await;
    let id = space["id"].as_str().unwrap();
    change(
        &app,
        "alice",
        id,
        1,
        json!({"op":"setMember","userId":"bob","role":"editor"}),
        204,
    )
    .await;
    change(&app, "alice", id, 1, json!({"op":"dissolve"}), 409).await;
    change(
        &app,
        "bob",
        id,
        2,
        json!({"op":"setWatermark","enabled":true}),
        403,
    )
    .await;
    change(
        &app,
        "alice",
        id,
        2,
        json!({"op":"setWatermark","enabled":true}),
        204,
    )
    .await;
    change(
        &app,
        "bob",
        id,
        3,
        json!({"op":"createFolder","name":"a"}),
        204,
    )
    .await;
    let parent = list(&app, "alice").await["folders"][0]["id"].clone();
    change(
        &app,
        "bob",
        id,
        4,
        json!({"op":"createFolder","parentId":parent,"name":"b"}),
        204,
    )
    .await;
    let child = list(&app, "bob").await["folders"][1]["id"].clone();
    let create = json!({"kind":"document","title":"private","spaceId":id,"spaceFolderId":child});
    let file = call(&app, "alice", "POST", "/api/artifacts", create.clone(), 201).await;
    let doc = file["id"].as_str().unwrap();
    let path = format!("/api/artifacts/{doc}");
    let access = format!("{path}/access");
    assert_eq!(
        call(&app, "bob", "GET", &access, Value::Null, 200).await["watermark"],
        "bob"
    );
    assert_eq!(list(&app, "bob").await["members"], json!([]));
    write(&app, doc, 1, 200).await;
    change(
        &app,
        "alice",
        id,
        6,
        json!({"op":"setReadOnly","folderId":parent,"readOnly":true}),
        204,
    )
    .await;
    assert_eq!(list(&app, "bob").await["folders"][1]["locked"], true);
    write(&app, doc, 2, 403).await;
    call(&app, "bob", "POST", "/api/artifacts", create, 403).await;
    assert_eq!(
        call(&app, "bob", "GET", "/api/artifacts", Value::Null, 200).await["artifacts"],
        json!([])
    );
    let search = "/api/artifacts?scope=search&access=shared&q=inherited";
    assert_eq!(
        call(&app, "bob", "GET", search, Value::Null, 200).await["matches"][0]["role"],
        "viewer"
    );
    let grant = format!("{path}/collaborators/bob");
    call(&app, "alice", "PUT", &grant, json!({"role":"editor"}), 204).await;
    assert_eq!(
        call(&app, "bob", "GET", &access, Value::Null, 200).await["role"],
        "editor"
    );
    call(&app, "alice", "DELETE", &grant, Value::Null, 204).await;
    change(
        &app,
        "alice",
        id,
        7,
        json!({"op":"removeMember","userId":"bob"}),
        204,
    )
    .await;
    assert_eq!(
        call(&app, "bob", "GET", search, Value::Null, 200).await["matches"],
        json!([])
    );
    call(
        &app,
        "bob",
        "GET",
        &format!("{path}/snapshot"),
        Value::Null,
        403,
    )
    .await;
    assert_eq!(list(&app, "bob").await["spaces"], json!([]));
}
#[tokio::test]
async fn transfer_keeps_contributions_but_departure_unlinks_owned_files() {
    let app = TestApp::new().await;
    let space = call(&app, "alice", "POST", ROOT, json!({"name":"项目"}), 201).await;
    let id = space["id"].as_str().unwrap();
    change(&app, "alice", id, 1, json!({"op":"leave"}), 400).await;
    change(
        &app,
        "alice",
        id,
        1,
        json!({"op":"setMember","userId":"bob","role":"viewer"}),
        204,
    )
    .await;
    let file = call(
        &app,
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"mindmap","title":"board","spaceId":id}),
        201,
    )
    .await;
    let path = format!("/api/artifacts/{}/access", file["id"].as_str().unwrap());
    change(
        &app,
        "bob",
        id,
        3,
        json!({"op":"removeFile","artifactId":file["id"]}),
        403,
    )
    .await;
    change(
        &app,
        "alice",
        id,
        3,
        json!({"op":"transfer","userId":"bob"}),
        204,
    )
    .await;
    assert_eq!(list(&app, "bob").await["files"][0]["role"], "editor");
    assert_eq!(list(&app, "alice").await["files"][0]["role"], "owner");
    change(&app, "alice", id, 4, json!({"op":"leave"}), 204).await;
    change(
        &app,
        "bob",
        id,
        5,
        json!({"op":"addFile","artifactId":file["id"]}),
        403,
    )
    .await;
    assert_eq!(list(&app, "bob").await["files"], json!([]));
    change(&app, "bob", id, 5, json!({"op":"dissolve"}), 204).await;
    assert_eq!(
        call(&app, "alice", "GET", &path, Value::Null, 200).await["role"],
        "owner"
    );
}
