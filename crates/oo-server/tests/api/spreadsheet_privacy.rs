use super::ownership::{call, create, get as read};
use super::*;

async fn submit(
    app: &TestApp,
    file: &str,
    who: &str,
    revision: u64,
    tx: &str,
    cmds: Vec<Value>,
    expected: u16,
) -> Value {
    let id = file.rsplit('/').next().unwrap();
    let cmds:Vec<_>=cmds.into_iter().enumerate().map(|(i,p)|json!({"commandId":format!("c{i}"),"typeId":format!("spreadsheet.{}",p["type"].as_str().unwrap()),"payload":p})).collect();
    let mut request = transaction_request(
        id,
        json!({"protocolVersion":1,"artifactId":id,"transactionId":tx,"actorId":"alice","intentId":tx,"baseRevision":revision,"origin":"local","commands":cmds}),
    );
    request
        .headers_mut()
        .insert("authorization", bearer(who).parse().unwrap());
    let (status, result) = app.json(request).await;
    assert_eq!(status.as_u16(), expected, "{tx} {result}");
    result
}
fn set(row: u32, value: &str) -> Value {
    json!({"type":"setCell","sheetId":"sheet-1","row":row,"column":0,"value":value})
}
fn toggle(version: i32, rev: i32, on: bool) -> Value {
    json!({"expectedVersion":version,"expectedRevision":rev,"sheetId":"sheet-1","column":0,"enabled":on})
}
async fn setup(app: &TestApp) -> String {
    let file = create(app, "spreadsheet").await;
    for user in ["bob", "chris"] {
        call(
            app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/{user}"),
            json!({"role":"editor"}),
            204,
        )
        .await;
    }
    file
}

#[tokio::test]
async fn writer_is_the_authenticated_principal_and_private_results_do_not_escape() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let policy = format!("{f}/spreadsheet-protections");
    let snapshot = format!("{f}/snapshot");
    submit(
        &app,
        &f,
        "alice",
        1,
        "seed",
        vec![
            set(0, "old-private"),
            json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":1,"formula":"=A2"}),
        ],
        200,
    )
    .await;
    call(&app, "bob", "PATCH", &policy, toggle(0, 2, true), 403).await;
    call(&app, "alice", "PATCH", &policy, toggle(0, 1, true), 409).await;
    call(&app, "alice", "PATCH", &policy, toggle(0, 2, true), 200).await;
    let data = submit(
        &app,
        &f,
        "bob",
        2,
        "write",
        vec![set(1, "bob-private")],
        200,
    )
    .await;
    assert_eq!(data["mutations"], json!([]));
    submit(
        &app,
        &f,
        "chris",
        2,
        "write",
        vec![set(1, "bob-private")],
        200,
    )
    .await;
    let b = read(&app, "bob", &snapshot).await.to_string();
    assert!(b.contains("bob-private") && !b.contains("old-private"));
    let a = read(&app, "alice", &snapshot).await.to_string();
    assert!(a.contains("old-private") && a.contains("bob-private"));
    let c = read(&app, "chris", &snapshot).await.to_string();
    assert!(!c.contains("-private"), "{c}");
    let masked = read(&app, "chris", &policy).await;
    assert_eq!(masked["privateColumns"][0]["hiddenRows"], json!([0, 1]));
    assert!(!masked.to_string().contains("bob"));
    assert_eq!(
        read(&app, "bob", &policy).await["privateColumns"][0]["hiddenRows"],
        json!([0])
    );
    for url in [
        "events",
        "source",
        "revisions",
        "revisions/3",
        "export/xlsx?version=3",
    ] {
        call(
            &app,
            "chris",
            "GET",
            &format!("{f}/{url}"),
            Value::Null,
            403,
        )
        .await;
    }
    submit(
        &app,
        &f,
        "chris",
        3,
        "batch",
        vec![set(2, "rollback"), set(1, "overwrite")],
        403,
    )
    .await;
    assert!(!read(&app, "alice", &snapshot)
        .await
        .to_string()
        .contains("rollback"));
    submit(
        &app,
        &f,
        "bob",
        3,
        "revise",
        vec![set(1, "updated-private")],
        200,
    )
    .await;
    submit(&app,&f,"bob",4,"release",vec![json!({"type":"clearRange","sheetId":"sheet-1","range":{"startRow":1,"endRow":1,"startColumn":0,"endColumn":0},"mode":"contents"})],200).await;
    submit(
        &app,
        &f,
        "chris",
        5,
        "new",
        vec![set(1, "chris-private")],
        200,
    )
    .await;
    assert!(!read(&app, "bob", &snapshot)
        .await
        .to_string()
        .contains("chris-private"));
    call(&app, "alice", "PATCH", &policy, toggle(0, 6, false), 409).await;
    call(&app, "alice", "PATCH", &policy, toggle(1, 6, false), 200).await;
    assert!(read(&app, "bob", &snapshot)
        .await
        .to_string()
        .contains("chris-private"));
}

#[tokio::test]
async fn privacy_composes_with_range_protection_and_blocks_displacement() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let path = format!("{f}/spreadsheet-protections");
    call(&app, "alice", "PATCH", &path, toggle(0, 1, true), 200).await;
    let updated=call(&app,"alice","PUT",&path,json!({"expectedVersion":1,"expectedRevision":1,"rules":[{"sheetId":"sheet-1","range":null,"defaultAccess":"view","members":{"bob":"edit"}}]}),200).await;
    assert_eq!(updated["privateColumns"][0]["column"], 0);
    submit(&app, &f, "chris", 1, "denied", vec![set(0, "blocked")], 403).await;
    submit(&app,&f,"alice",1,"merge",vec![json!({"type":"mergeCells","sheetId":"sheet-1","range":{"startRow":0,"endRow":0,"startColumn":0,"endColumn":1}})],400).await;
    submit(
        &app,
        &f,
        "bob",
        1,
        "fx",
        vec![json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":0,"formula":"=B2"})],
        400,
    )
    .await;
    call(
        &app,
        "alice",
        "GET",
        &format!("{f}/ownership?userId=bob"),
        Value::Null,
        400,
    )
    .await;
    submit(&app, &f, "bob", 1, "ok", vec![set(0, "typed-private")], 200).await;
    let result = read(&app, "chris", &format!("{f}/snapshot")).await;
    assert!(!result.to_string().contains("typed-private"));
}

#[tokio::test]
async fn writer_failure_rolls_back_the_snapshot_and_allows_retry() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let path = format!("{f}/spreadsheet-protections");
    call(&app, "alice", "PATCH", &path, toggle(0, 1, true), 200).await;
    sqlx::query("CREATE TRIGGER fail_writer BEFORE UPDATE OF privacy_json ON spreadsheet_protections BEGIN SELECT RAISE(ABORT,'writer error'); END")
        .execute(&app.pool).await.unwrap();
    let cmd = json!({"type":"pasteRange","sheetId":"sheet-1","startRow":1,"startColumn":0,"rowCount":2,"columnCount":1,"mode":"values",
        "cells":[{"rowOffset":0,"columnOffset":0,"value":"one-private"},{"rowOffset":1,"columnOffset":0,"value":"two-private"}]});
    submit(&app, &f, "bob", 1, "paste", vec![cmd.clone()], 500).await;
    let old = read(&app, "alice", &format!("{f}/snapshot")).await;
    assert_eq!(old["artifact"]["revision"], 1);
    assert!(!old.to_string().contains("-private"));
    sqlx::query("DROP TRIGGER fail_writer")
        .execute(&app.pool)
        .await
        .unwrap();
    submit(&app, &f, "bob", 1, "paste", vec![cmd], 200).await;
    assert_eq!(
        read(&app, "chris", &path).await["privateColumns"][0]["hiddenRows"],
        json!([1, 2])
    );
    assert!(!read(&app, "chris", &format!("{f}/snapshot"))
        .await
        .to_string()
        .contains("-private"));
    assert!(read(&app, "bob", &format!("{f}/snapshot"))
        .await
        .to_string()
        .contains("two-private"));
    assert_eq!(
        read(&app, "alice", &format!("{f}/revisions")).await[0]["canRestore"],
        false
    );
}

#[tokio::test]
async fn missing_geometry_cannot_reassign_a_protected_range_on_restore() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    submit(&app, &f, "alice", 1, "seed", vec![set(0, "private")], 200).await;
    submit(
        &app,
        &f,
        "alice",
        2,
        "move",
        vec![json!({"type":"insertRows","sheetId":"sheet-1","at":0,"count":1})],
        200,
    )
    .await;
    let path = format!("{f}/spreadsheet-protections");
    let rules = json!([{"sheetId":"sheet-1","range":{"startRow":1,"endRow":1,"startColumn":0,"endColumn":0},"defaultAccess":"hidden","members":{}}]);
    call(
        &app,
        "alice",
        "PUT",
        &path,
        json!({"expectedVersion":0,"expectedRevision":3,"rules":rules}),
        200,
    )
    .await;
    let deleted =
        sqlx::query("DELETE FROM spreadsheet_axis_changes WHERE artifact_id=? AND version=3")
            .bind(f.rsplit('/').next().unwrap())
            .execute(&app.pool)
            .await
            .unwrap();
    assert_eq!(deleted.rows_affected(), 1);
    let (status, reply) = app
        .json(
            Request::post(format!("{f}/revisions/2/restore"))
                .header("If-Match", "\"3\"")
                .header("authorization", bearer("alice"))
                .header("x-transaction-id", "legacy-restore")
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::BAD_REQUEST, "{reply}");
    assert!(reply.to_string().contains("坐标记录"), "{reply}");
    assert_eq!(read(&app, "alice", &path).await["rules"], rules);
    assert_eq!(read(&app, "alice", &f).await["version"], 3);
    assert!(!read(&app, "bob", &format!("{f}/snapshot"))
        .await
        .to_string()
        .contains("private"));
}
