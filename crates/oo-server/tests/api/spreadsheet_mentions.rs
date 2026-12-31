use super::ownership::{call, create, get as read};
use super::*;

async fn save(
    app: &TestApp,
    file: &str,
    who: &str,
    tx: &str,
    body: Value,
    people: Value,
    status: u16,
) {
    let id = file.rsplit('/').next().unwrap();
    let transaction = json!({"protocolVersion":1,"artifactId":id,"transactionId":tx,"intentId":tx,
        "actorId":"not-the-user","baseRevision":1,"origin":"local","commands":[{"typeId":"spreadsheet.setCell",
        "commandId":"m","payload":body}]});
    let request = Request::post(format!("{file}/spreadsheet-mentions"))
        .header("content-type", "application/json")
        .header("authorization", bearer(who))
        .header("if-match", "\"1\"")
        .header("x-transaction-id", tx)
        .body(Body::from(
            json!({"transaction":transaction,"mentions":people}).to_string(),
        ))
        .unwrap();
    let (actual, out) = app.json(request).await;
    assert_eq!(actual.as_u16(), status, "{tx} {out}");
}

fn cell(text: &str) -> Value {
    json!({"type":"setCell","sheetId":"sheet-1","row":2,"column":1,"value":text})
}

#[tokio::test]
async fn mention_is_an_explicit_replay_safe_grid_commit_with_visible_recipients_only() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    for (who, role) in [("bob", "editor"), ("chris", "viewer"), ("dan", "editor")] {
        call(
            &app,
            "alice",
            "PUT",
            &format!("{f}/collaborators/{who}"),
            json!({"role":role}),
            204,
        )
        .await;
    }
    let protections = format!("{f}/spreadsheet-protections");
    let range = json!({"startRow":2,"endRow":2,"startColumn":1,"endColumn":1});
    let rule = json!({"sheetId":"sheet-1","range":range,"defaultAccess":"hidden","members":{"bob":"edit","chris":"view"}});
    call(
        &app,
        "alice",
        "PUT",
        &protections,
        json!({"expectedRevision":1,"expectedVersion":0,"rules":[rule]}),
        200,
    )
    .await;
    let candidates = format!("{f}/spreadsheet-mention-candidates");
    let query = json!({"sheetId":"sheet-1","row":2,"column":1});
    let allowed = call(&app, "bob", "POST", &candidates, query.clone(), 200).await;
    assert_eq!(allowed.as_array().unwrap().len(), 2, "{allowed}");
    assert_eq!(allowed[0]["id"], "alice");
    assert_eq!(allowed[1]["id"], "chris");
    call(&app, "dan", "POST", &candidates, query.clone(), 403).await;
    call(&app, "nobody", "POST", &candidates, query, 403).await;
    for (i, (text, ids)) in [
        ("普通文字", json!(["chris"])),
        ("mail@chris", json!(["chris"])),
        ("@chris2", json!(["chris"])),
        ("@@chris", json!(["chris"])),
        ("@chris", json!(["chris", "chris"])),
        ("@chris", json!([])),
        ("@dan", json!(["dan"])),
        ("@nobody", json!(["nobody"])),
        ("@bob", json!(["bob"])),
        ("@chris @dan", json!(["chris", "dan"])),
    ]
    .into_iter()
    .enumerate()
    {
        save(&app, &f, "bob", &format!("bad-{i}"), cell(text), ids, 400).await;
    }
    save(
        &app,
        &f,
        "chris",
        "read-only",
        cell("@bob"),
        json!(["bob"]),
        403,
    )
    .await;
    assert_eq!(read(&app, "alice", &f).await["version"], 1);
    assert_eq!(
        read(&app, "alice", &format!("{f}/reviews")).await["threads"],
        json!([])
    );
    for _ in 0..2 {
        save(
            &app,
            &f,
            "bob",
            "one",
            cell("预算2500，@chris 请确认 @alice"),
            json!(["chris"]),
            200,
        )
        .await;
    }
    assert_eq!(read(&app, "alice", &f).await["version"], 2);
    let page = read(&app, "chris", &format!("{f}/reviews")).await;
    assert_eq!(page["threads"].as_array().unwrap().len(), 1);
    let item = &page["threads"][0];
    assert_eq!(item["anchor"]["revision"], 2);
    assert_eq!(item["authorId"], "bob");
    assert_eq!(item["messages"][0]["mentions"], json!(["chris"]));
    let inbox = read(&app, "chris", "/api/artifacts/notifications").await;
    assert_eq!(inbox["items"][0]["event"], "mention");
    assert_eq!(inbox["items"][0]["threadId"], item["threadId"]);
    assert!(!inbox.to_string().contains("2500"));
    assert_eq!(inbox["items"].as_array().unwrap().len(), 2);
    assert_eq!(
        read(&app, "dan", &format!("{f}/reviews")).await["threads"],
        json!([])
    );
    call(&app,"alice","PUT",&protections,json!({"expectedRevision":2,"expectedVersion":1,"rules":[{"sheetId":"sheet-1","range":range,"defaultAccess":"hidden","members":{}}]}),200).await;
    assert!(!read(&app, "chris", "/api/artifacts/notifications")
        .await
        .to_string()
        .contains("mention"));
}

#[tokio::test]
async fn no_mention_candidates_or_notifications_for_private_cells_or_rolled_back_edits() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    sqlx::query("CREATE TRIGGER fail_notice BEFORE INSERT ON artifact_review_messages BEGIN SELECT RAISE(ABORT,'forced'); END")
        .execute(&app.pool).await.unwrap();
    save(
        &app,
        &f,
        "alice",
        "rollback",
        cell("@bob"),
        json!(["bob"]),
        500,
    )
    .await;
    assert_eq!(read(&app, "alice", &f).await["version"], 1);
    assert_eq!(
        read(&app, "alice", &format!("{f}/reviews")).await["threads"],
        json!([])
    );
    sqlx::query("DROP TRIGGER fail_notice")
        .execute(&app.pool)
        .await
        .unwrap();
    call(&app,"alice","PATCH",&format!("{f}/spreadsheet-protections"),json!({"expectedRevision":1,"expectedVersion":0,
        "enabled":true,"wholeRow":true,"sheetId":"sheet-1","column":0,"assignments":[{"userId":"bob","row":2}]}),200).await;
    for who in ["alice", "bob"] {
        call(
            &app,
            who,
            "POST",
            &format!("{f}/spreadsheet-mention-candidates"),
            json!({"sheetId":"sheet-1","row":2,"column":1}),
            403,
        )
        .await;
        save(&app, &f, who, "private", cell("@bob"), json!(["bob"]), 403).await;
    }
    assert_eq!(read(&app, "alice", &f).await["version"], 1);
}
