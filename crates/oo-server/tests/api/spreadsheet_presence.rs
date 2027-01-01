use super::ownership::{call, create, get as read};
use super::*;

fn position(editing: bool) -> Value {
    json!({"revision":1,"grid":{"sheetId":"sheet-1","startRow":1,"endRow":5,
        "startColumn":1,"endColumn":2,"editing":editing}})
}

#[tokio::test]
async fn authenticated_grid_sessions_are_transient_revision_checked_and_cannot_be_replaced() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let list = format!("{file}/presence");
    let path = format!("{list}/session-alice");
    let before = read(&app, "alice", &format!("{file}/snapshot")).await;
    call(&app, "alice", "PUT", &path, position(true), 204).await;
    let page = read(&app, "bob", &list).await;
    assert_eq!(page["participants"][0]["actorId"], "alice");
    assert_eq!(page["participants"][0]["grid"], position(true)["grid"]);
    assert_eq!(page["ttlMs"], 30_000);
    call(&app, "bob", "PUT", &path, position(false), 403).await;
    call(&app, "bob", "DELETE", &path, Value::Null, 403).await;
    let other = format!("{list}/bob-tab");
    call(&app, "bob", "PUT", &other, position(true), 403).await;
    call(&app, "bob", "PUT", &other, position(false), 204).await;
    call(&app, "alice", "PUT", &path, json!({"revision":0}), 409).await;
    for (key, value) in [
        ("sheetId", json!("gone")),
        ("endRow", json!(1048576)),
        ("startRow", json!(8)),
        ("endColumn", json!(16384)),
    ] {
        let mut data = position(false);
        data["grid"][key] = value;
        call(&app, "alice", "PUT", &path, data, 400).await;
    }
    let mut injected = position(true);
    injected["grid"]["draft"] = json!("sensitive");
    call(&app, "alice", "PUT", &path, injected, 422).await;
    call(
        &app,
        "alice",
        "PUT",
        &path,
        json!({"revision":1,"slideId":"slide"}),
        400,
    )
    .await;
    call(&app, "alice", "DELETE", &path, Value::Null, 204).await;
    assert_eq!(
        read(&app, "alice", &list).await["participants"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{file}/collaborators/bob"),
        Value::Null,
        204,
    )
    .await;
    assert_eq!(read(&app, "alice", &list).await["participants"], json!([]));
    call(&app, "bob", "GET", &list, Value::Null, 403).await;
    assert_eq!(
        before,
        read(&app, "alice", &format!("{file}/snapshot")).await
    );
}

#[tokio::test]
async fn protected_cells_and_private_respondents_are_filtered_at_delivery() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let list = format!("{file}/presence");
    let path = format!("{list}/owner-tab");
    let policy = format!("{file}/spreadsheet-protections");
    call(&app, "alice", "PUT", &path, position(true), 204).await;
    assert!(read(&app, "bob", &list)
        .await
        .to_string()
        .contains("owner-tab"));
    call(&app, "alice", "PUT", &policy, json!({
        "expectedRevision":1,"expectedVersion":0,"rules":[{"sheetId":"sheet-1","range":{
            "startRow":3,"endRow":3,"startColumn":2,"endColumn":2},"defaultAccess":"hidden","members":{"chris":"view"}}]
    }),200).await;
    assert_eq!(read(&app, "bob", &list).await["participants"], json!([]));
    call(&app, "alice", "PUT", &path, position(true), 204).await;
    assert_eq!(read(&app, "bob", &list).await["participants"], json!([]));
    assert!(read(&app, "chris", &list)
        .await
        .to_string()
        .contains("owner-tab"));
    call(
        &app,
        "bob",
        "PUT",
        &format!("{list}/bob-tab"),
        position(false),
        403,
    )
    .await;
    call(
        &app,
        "alice",
        "PATCH",
        &policy,
        json!({"sheetId":"sheet-1","column":0,"wholeRow":true,
        "enabled":true,"expectedRevision":1,"expectedVersion":1}),
        200,
    )
    .await;
    call(
        &app,
        "chris",
        "PUT",
        &format!("{list}/chris-tab"),
        position(false),
        204,
    )
    .await;
    assert!(read(&app, "alice", &list)
        .await
        .to_string()
        .contains("chris-tab"));
    assert_eq!(read(&app, "bob", &list).await["participants"], json!([]));
    call(&app, "alice", "PUT", &path, position(true), 204).await;
    assert!(!read(&app, "chris", &list)
        .await
        .to_string()
        .contains("owner-tab"));
}

async fn next_access(body: &mut Body) -> Value {
    tokio::time::timeout(std::time::Duration::from_secs(4), async {
        while let Some(frame) = body.frame().await {
            let frame = frame.unwrap();
            let Some(data) = frame.data_ref() else {
                continue;
            };
            let text = String::from_utf8_lossy(data);
            if text.contains("event: spreadsheet-access") {
                let raw = text.lines().find_map(|l| l.strip_prefix("data: ")).unwrap();
                return serde_json::from_str(raw).unwrap();
            }
        }
        panic!("stream ended before access notice")
    })
    .await
    .unwrap()
}

#[tokio::test]
async fn access_notices_do_not_require_edits_or_publish_private_coordinates() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let id = file.rsplit('/').next().unwrap();
    let mut body = app
        .router
        .clone()
        .oneshot(
            Request::get(format!("{file}/event-stream?sinceRevision=1"))
                .header("authorization", bearer("bob"))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap()
        .into_body();
    let expected = |protection, security, role: &str| {
        json!({"artifactId":id,"role":role,
        "protectionVersion":protection,"securityVersion":security})
    };
    assert_eq!(next_access(&mut body).await, expected(0, 0, "viewer"));
    let security = format!("{file}/security");
    let mut config = read(&app, "alice", &security).await;
    config["allowCopy"] = json!(false);
    call(&app, "alice", "PUT", &security, config, 200).await;
    assert_eq!(next_access(&mut body).await, expected(0, 1, "viewer"));
    call(
        &app,
        "alice",
        "PUT",
        &format!("{file}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    assert_eq!(next_access(&mut body).await, expected(0, 1, "editor"));
    let path = format!("{file}/spreadsheet-protections");
    for (version, entries) in [(0, json!([{"row":45,"userId":"bob"}])), (1, json!([]))] {
        call(
            &app,
            "alice",
            "PATCH",
            &path,
            json!({"expectedVersion":version,"expectedRevision":1,"wholeRow":true,
            "sheetId":"sheet-1","column":0,"enabled":true,"assignments":entries}),
            200,
        )
        .await;
        assert_eq!(
            next_access(&mut body).await,
            expected(version + 1, 1, "editor")
        );
    }
    assert_eq!(read(&app, "alice", &file).await["version"], 1);
}

#[tokio::test]
async fn local_commit_wakeup_rechecks_privacy_and_revocation_before_delivery() {
    use super::spreadsheet_privacy::submit;
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let id = file.rsplit('/').next().unwrap();
    let mut body = app
        .router
        .clone()
        .oneshot(
            Request::get(format!("{file}/event-stream?sinceRevision=1"))
                .header("authorization", bearer("bob"))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap()
        .into_body();
    assert_eq!(next_access(&mut body).await["protectionVersion"], 0);
    let private =
        || json!({"type":"setCell","sheetId":"sheet-1","row":71,"column":0,"value":"hidden-text"});
    submit(&app, &file, "alice", 1, "first", vec![private()], 200).await;
    // The receiver has not polled again yet. Change the policy after commit.
    call(
        &app,
        "alice",
        "PATCH",
        &format!("{file}/spreadsheet-protections"),
        json!({
            "expectedVersion":0,"expectedRevision":2,"wholeRow":true,
            "sheetId":"sheet-1","column":0,"enabled":true
        }),
        200,
    )
    .await;
    assert_eq!(next_access(&mut body).await["protectionVersion"], 1);
    let frame = tokio::time::timeout(std::time::Duration::from_secs(3), body.frame())
        .await
        .unwrap()
        .unwrap()
        .unwrap();
    let text = std::str::from_utf8(frame.data_ref().unwrap()).unwrap();
    assert!(text.contains("event: revision"));
    let data = text.lines().find_map(|l| l.strip_prefix("data: ")).unwrap();
    assert_eq!(
        serde_json::from_str::<Value>(data).unwrap(),
        json!({
            "artifactId":id,"revision":2,"kind":"revision","changedEntities":[],"structureChanged":true
        })
    );
    submit(
        &app,
        &file,
        "alice",
        2,
        "second",
        vec![json!({
            "type":"setCell","sheetId":"sheet-1","row":72,"column":0,"value":"after-revoke"
        })],
        200,
    )
    .await;
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{file}/collaborators/bob"),
        Value::Null,
        204,
    )
    .await;
    tokio::time::timeout(std::time::Duration::from_secs(3), async {
        while let Some(frame) = body.frame().await {
            let frame = frame.unwrap();
            let text = String::from_utf8_lossy(frame.data_ref().unwrap());
            assert!(!text.contains("event: revision"));
            assert!(!text.contains("after-revoke"));
        }
    })
    .await
    .unwrap();
}
