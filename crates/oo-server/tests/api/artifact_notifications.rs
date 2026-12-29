use super::*;
const INBOX: &str = "/api/artifacts/notifications";
async fn call(
    app: &TestApp,
    user: &str,
    method: &str,
    path: &str,
    data: Value,
    expected: u16,
) -> Value {
    let response = app
        .router
        .clone()
        .oneshot(
            Request::builder()
                .method(method)
                .uri(path)
                .header("authorization", bearer(user))
                .header("content-type", "application/json")
                .body(Body::from(data.to_string()))
                .unwrap(),
        )
        .await
        .unwrap();
    if method == "GET" && expected == 200 {
        assert_eq!(response.headers()["cache-control"], "private, no-store");
    }
    let status = response.status().as_u16();
    let body = response.into_body().collect().await.unwrap().to_bytes();
    assert_eq!(
        status,
        expected,
        "{method} {path}: {}",
        String::from_utf8_lossy(&body)
    );
    serde_json::from_slice(&body).unwrap_or_default()
}
async fn list(app: &TestApp, user: &str) -> Value {
    call(app, user, "GET", INBOX, Value::Null, 200).await["items"].clone()
}
#[tokio::test]
async fn notifications_are_private_paginated_and_fully_revocable() {
    let app = TestApp::new().await;
    let meta = call(
        &app,
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"spreadsheet","title":"研发计划"}),
        201,
    )
    .await;
    let url = format!("/api/artifacts/{}", meta["id"].as_str().unwrap());
    let acl = format!("{url}/collaborators/bob");
    for _ in 0..2 {
        call(&app, "alice", "PUT", &acl, json!({"role":"editor"}), 204).await;
    }
    let share = list(&app, "bob").await;
    assert_eq!(share.as_array().unwrap().len(), 1);
    assert_eq!(share[0]["event"], "share");
    let read = json!({"ids":[share[0]["id"]]});
    call(&app, "mallory", "PATCH", INBOX, read.clone(), 204).await;
    assert_eq!(list(&app, "bob").await[0]["seen"], false);
    call(&app, "bob", "PATCH", INBOX, read, 204).await;
    assert_eq!(list(&app, "bob").await[0]["seen"], true);
    let msg = json!({"threadId":"t1","messageId":"m1","body":"仅授权成员可见","mentions":["bob","mallory"],
        "anchor":{"version":1,"revision":1,"sheetId":"sheet-1","row":0,"column":0}});
    for _ in 0..2 {
        call(
            &app,
            "alice",
            "POST",
            &format!("{url}/reviews"),
            msg.clone(),
            201,
        )
        .await;
    }
    let page = call(
        &app,
        "bob",
        "GET",
        &format!("{INBOX}?limit=1"),
        Value::Null,
        200,
    )
    .await;
    assert_eq!(page["items"][0]["event"], "mention");
    assert_eq!(page["items"][0]["actor"], "alice");
    assert_eq!(page["items"][0]["preview"], "仅授权成员可见");
    assert_eq!(page["nextBefore"], page["items"][0]["id"]);
    assert_eq!(
        call(
            &app,
            "bob",
            "GET",
            &format!("{INBOX}?before={}", page["nextBefore"]),
            Value::Null,
            200
        )
        .await["items"][0]["id"],
        share[0]["id"]
    );
    assert_eq!(list(&app, "mallory").await, json!([]));
    assert_eq!(list(&app, "alice").await, json!([]));
    for _ in 0..2 {
        call(
            &app,
            "bob",
            "POST",
            &format!("{url}/reviews/t1/messages"),
            json!({"body":"收到","messageId":"m2","mentions":[]}),
            201,
        )
        .await;
    }
    let replies = list(&app, "alice").await;
    assert_eq!(replies.as_array().unwrap().len(), 1);
    assert_eq!(replies[0]["event"], "reply");
    call(&app,"alice","PUT",&format!("{url}/spreadsheet-protections"),json!({"expectedVersion":0,"expectedRevision":1,
        "rules":[{"sheetId":"sheet-1","range":{"startRow":0,"endRow":0,"startColumn":0,"endColumn":0},"defaultAccess":"hidden","members":{}}]}),200).await;
    assert_eq!(list(&app, "bob").await[0]["event"], "share");
    assert_eq!(
        call(
            &app,
            "bob",
            "GET",
            &format!("{INBOX}?unreadOnly=true"),
            Value::Null,
            200
        )
        .await["items"],
        json!([])
    );
    call(&app, "alice", "PUT", &acl, json!({"role":"viewer"}), 204).await;
    let changed = list(&app, "bob").await;
    assert_eq!(changed.as_array().unwrap().len(), 1);
    assert_eq!(changed[0]["seen"], false);
    assert_eq!(changed[0]["role"], "viewer");
    call(&app, "alice", "DELETE", &acl, Value::Null, 204).await;
    assert_eq!(list(&app, "bob").await, json!([]));
    call(&app, "bob", "PATCH", INBOX, json!({"ids":[]}), 400).await;
    call(
        &app,
        "bob",
        "GET",
        &format!("{INBOX}?limit=0"),
        Value::Null,
        400,
    )
    .await;
    call(&app, "alice", "DELETE", &url, Value::Null, 204).await;
    assert_eq!(list(&app, "alice").await, json!([]));
}
