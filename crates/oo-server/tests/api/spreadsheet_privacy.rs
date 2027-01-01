use super::ownership::{call, create, get as read};
use super::*;

pub(super) async fn submit(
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
    assert_eq!(
        read(&app, "alice", &policy).await["storageEncrypted"],
        std::env::var_os("OO_STORAGE_KEY_FILE").is_some()
    );
    assert!(read(&app, "bob", &policy)
        .await
        .get("storageEncrypted")
        .is_none());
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
    assert_eq!(data["invalidation"]["changedEntities"], json!([]));
    let replay = submit(
        &app,
        &f,
        "bob",
        2,
        "write",
        vec![set(1, "bob-private")],
        200,
    )
    .await;
    assert_eq!(replay["revision"], data["revision"]);
    assert_eq!(replay["invalidation"], data["invalidation"]);
    // Both sessions send the same client actor ID. Only the authenticated
    // author can recover this receipt, and only for the same commands.
    let denied = submit(
        &app,
        &f,
        "chris",
        2,
        "write",
        vec![set(1, "bob-private")],
        403,
    )
    .await;
    assert!(denied.get("invalidation").is_none());
    submit(&app, &f, "bob", 2, "write", vec![set(1, "different")], 400).await;
    let conflict = submit(
        &app,
        &f,
        "chris",
        2,
        "stale-edit",
        vec![set(2, "another")],
        409,
    )
    .await;
    assert_eq!(conflict["code"], "version_conflict");
    assert!(conflict["details"]["changedEntities"].is_null());
    assert_eq!(
        read(&app, "alice", &snapshot).await["artifact"]["revision"],
        3
    );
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

#[tokio::test]
async fn row_privacy_claims_empty_columns_and_keeps_the_first_writer() {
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
        vec![set(0, "姓名"), set(1, "既有记录")],
        200,
    )
    .await;
    let enable = json!({"expectedVersion":0,"expectedRevision":2,"sheetId":"sheet-1","column":2,"enabled":true,"wholeRow":true,"publicHeader":true});
    call(&app, "alice", "PATCH", &policy, enable, 200).await;
    let put = |row, column, value: &str| json!({"type":"setCell","sheetId":"sheet-1","row":row,"column":column,"value":value});
    submit(
        &app,
        &f,
        "bob",
        2,
        "header",
        vec![put(0, 5, "不能篡改表头")],
        403,
    )
    .await;
    submit(
        &app,
        &f,
        "bob",
        2,
        "old",
        vec![put(1, 5, "不能占用旧行")],
        403,
    )
    .await;
    submit(
        &app,
        &f,
        "bob",
        2,
        "first",
        vec![put(2, 2, "财务"), put(2, 3, "0012345")],
        200,
    )
    .await;
    submit(
        &app,
        &f,
        "chris",
        3,
        "mixed",
        vec![set(3, "不可部分保存"), put(2, 100, "不能填空列")],
        403,
    )
    .await;
    submit(&app,&f,"chris",3,"paste",vec![json!({"type":"pasteRange","sheetId":"sheet-1","startRow":2,"startColumn":6,"rowCount":1,"columnCount":1,"mode":"all","cells":[]})],403).await;
    submit(
        &app,
        &f,
        "alice",
        3,
        "correct",
        vec![put(2, 3, "0012346")],
        200,
    )
    .await;
    submit(&app, &f, "bob", 4, "more", vec![put(2, 4, "补录")], 200).await;
    submit(
        &app,
        &f,
        "chris",
        5,
        "other",
        vec![put(3, 1, "第二份")],
        200,
    )
    .await;
    let meta = read(&app, "chris", &policy).await;
    assert_eq!(meta["privateColumns"][0]["hiddenRows"], json!([1, 2]));
    assert_eq!(meta["privateColumns"][0]["wholeRow"], true);
    assert!(!meta.to_string().contains("bob"));
    for path in [snapshot,format!("{f}/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=4&startColumn=0&endColumn=5")] {
        let b = read(&app,"bob",&path).await.to_string();
        assert!(b.contains("姓名") && b.contains("0012346") && b.contains("补录") && !b.contains("第二份") && !b.contains("既有记录"),"{b}");
        let c = read(&app,"chris",&path).await.to_string();
        assert!(c.contains("第二份") && !c.contains("财务") && !c.contains("0012346") && !c.contains("补录"),"{c}");
        let a = read(&app,"alice",&path).await.to_string();
        assert!(a.contains("第二份") && a.contains("0012346") && !a.contains("不可部分保存"));
    }
}

#[tokio::test]
async fn whole_column_aggregates_read_only_the_callers_visible_values() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let policy = format!("{f}/spreadsheet-protections");
    submit(&app,&f,"alice",1,"seed-axis",vec![
        set(0, "owner-only"),
        json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":1,"formula":"=COUNTA(A:A)"}),
        json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":2,"formula":"=TEXTJOIN(\",\",TRUE,A:A)"}),
    ],200).await;
    call(&app, "alice", "PATCH", &policy, toggle(0, 2, true), 200).await;
    submit(
        &app,
        &f,
        "bob",
        2,
        "bob-axis",
        vec![set(4, "bob-only")],
        200,
    )
    .await;
    submit(
        &app,
        &f,
        "chris",
        3,
        "chris-axis",
        vec![set(200, "chris-only")],
        200,
    )
    .await;
    let path = format!(
        "{f}/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=4&startColumn=0&endColumn=3"
    );
    for (who, count, text) in [
        ("alice", 3.0, "owner-only,bob-only,chris-only"),
        ("bob", 1.0, "bob-only"),
        ("chris", 1.0, "chris-only"),
    ] {
        let projection = read(&app, who, &path).await;
        let values = &projection["data"]["values"];
        assert_eq!(values["0:1"]["value"], count, "{projection}");
        assert_eq!(values["0:2"]["value"], text, "{projection}");
    }
}

#[tokio::test]
async fn roster_locks_unassigned_rows_and_reassigns_without_opening_the_sheet() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let path = format!("{f}/spreadsheet-protections");
    let patch = |version, revision, assignments: Value| {
        json!({
            "expectedVersion":version, "expectedRevision":revision, "sheetId":"sheet-1",
            "column":0,"enabled":true,"wholeRow":true,"publicHeader":true,"assignments":assignments
        })
    };
    submit(
        &app,
        &f,
        "alice",
        1,
        "seed",
        vec![
            set(0, "姓名"),
            set(1, "甲员工"),
            set(2, "乙员工"),
            set(3, "未分配"),
        ],
        200,
    )
    .await;
    let list =
        json!([{"row":1,"userId":"bob"},{"row":2,"userId":"chris"},{"row":5,"userId":"bob"}]);
    call(&app, "bob", "PATCH", &path, patch(0, 2, list.clone()), 403).await;
    for bad in [
        json!([{"row":1,"userId":"alice"}]),
        json!([{"row":1,"userId":"nobody"}]),
        json!([{"row":1000,"userId":"bob"}]),
        json!([{"row":0,"userId":"bob"}]),
        json!([{"row":1,"userId":"bob"},{"row":1,"userId":"chris"}]),
    ] {
        call(&app, "alice", "PATCH", &path, patch(0, 2, bad), 400).await;
    }
    call(
        &app,
        "alice",
        "PATCH",
        &path,
        patch(0, 2, list.clone()),
        200,
    )
    .await;
    assert_eq!(
        read(&app, "alice", &path).await["privateColumns"][0]["assignments"],
        list
    );
    let meta = read(&app, "bob", &path).await;
    assert_eq!(meta["privateColumns"][0]["assignedRows"], json!([1, 5]));
    assert!(meta["privateColumns"][0].get("assignments").is_none());
    assert!(!meta.to_string().contains("chris"));
    submit(&app, &f, "bob", 2, "outside", vec![set(4, "抢填")], 403).await;
    submit(&app, &f, "bob", 2, "header", vec![set(0, "改表头")], 403).await;
    submit(
        &app,
        &f,
        "bob",
        2,
        "far",
        vec![json!({"type":"setCell","sheetId":"sheet-1","row":2,"column":600,"value":"越权"})],
        403,
    )
    .await;
    submit(&app,&f,"bob",2,"paste",vec![json!({"type":"pasteRange","sheetId":"sheet-1","startRow":1,"startColumn":0,"rowCount":2,"columnCount":1,"mode":"all","cells":[]})],403).await;
    submit(
        &app,
        &f,
        "alice",
        2,
        "correct",
        vec![set(1, "甲更正"), set(4, "仅所有者")],
        200,
    )
    .await;
    submit(&app, &f, "bob", 3, "mine", vec![set(5, "补录")], 200).await;
    for url in [format!("{f}/snapshot"),format!("{f}/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=8&startColumn=0&endColumn=4")] {
        let b=read(&app,"bob",&url).await.to_string();
        assert!(b.contains("姓名") && b.contains("甲更正") && b.contains("补录") && !b.contains("乙员工") && !b.contains("仅所有者") && !b.contains("未分配"),"{b}");
        let c=read(&app,"chris",&url).await.to_string();
        assert!(c.contains("乙员工") && !c.contains("甲更正") && !c.contains("补录"),"{c}");
    }
    let transfer = json!([{"row":1,"userId":"chris"}]);
    call(
        &app,
        "alice",
        "PATCH",
        &path,
        patch(0, 4, transfer.clone()),
        409,
    )
    .await;
    call(
        &app,
        "alice",
        "PATCH",
        &path,
        patch(1, 3, transfer.clone()),
        409,
    )
    .await;
    call(
        &app,
        "alice",
        "PATCH",
        &path,
        patch(1, 4, transfer.clone()),
        200,
    )
    .await;
    submit(&app, &f, "bob", 4, "stale", vec![set(1, "旧权限")], 403).await;
    assert_eq!(
        read(&app, "bob", &path).await["privateColumns"][0]["assignedRows"],
        json!([])
    );
    let snapshot = format!("{f}/snapshot");
    assert!(read(&app, "chris", &snapshot)
        .await
        .to_string()
        .contains("甲更正"));
    let grant = format!("{f}/collaborators/chris");
    call(&app, "alice", "PUT", &grant, json!({"role":"viewer"}), 204).await;
    assert!(!read(&app, "chris", &snapshot)
        .await
        .to_string()
        .contains("甲更正"));
    call(
        &app,
        "alice",
        "PATCH",
        &path,
        patch(3, 4, transfer.clone()),
        400,
    )
    .await;
    call(&app, "alice", "PUT", &grant, json!({"role":"editor"}), 204).await;
    assert_eq!(
        read(&app, "chris", &path).await["privateColumns"][0]["assignedRows"],
        json!([])
    );
    call(&app, "alice", "PATCH", &path, patch(3, 4, transfer), 200).await;
    call(&app, "alice", "DELETE", &grant, json!(null), 204).await;
    assert_eq!(
        read(&app, "alice", &path).await["privateColumns"][0]["assignments"],
        json!([])
    );
}

fn axis(kind: &str, at: u32, count: u32) -> Value {
    json!({"type":kind,"sheetId":"sheet-1","at":at,"count":count})
}

#[tokio::test]
async fn private_axis_rebases_empty_and_populated_grants_with_rules_atomically() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let path = format!("{f}/spreadsheet-protections");
    let snapshot = format!("{f}/snapshot");
    submit(
        &app,
        &f,
        "alice",
        1,
        "seed",
        vec![
            set(0, "姓名"),
            set(1, "甲工资"),
            set(2, "乙工资"),
            set(3, "未分配"),
        ],
        200,
    )
    .await;
    let roster =
        json!([{"row":1,"userId":"bob"},{"row":2,"userId":"chris"},{"row":999,"userId":"bob"}]);
    call(
        &app,
        "alice",
        "PATCH",
        &path,
        json!({"sheetId":"sheet-1","column":0,"expectedVersion":0,"expectedRevision":2,
        "wholeRow":true,"publicHeader":true,"enabled":true,"assignments":roster}),
        200,
    )
    .await;
    call(&app,"alice","PUT",&path,json!({"expectedVersion":1,"expectedRevision":2,"rules":[{"sheetId":"sheet-1",
        "range":{"startRow":1,"endRow":1,"startColumn":0,"endColumn":16383},"defaultAccess":"view","members":{"bob":"edit"}}]}),200).await;
    let edits = vec![axis("insertRows", 1, 2), axis("insertColumns", 0, 1)];
    submit(&app, &f, "bob", 2, "member", edits.clone(), 403).await;
    for (i, commands) in [
        vec![axis("insertRows", 0, 1)],
        vec![axis("deleteRows", 0, 1)],
        vec![axis("deleteRows", 1, 1)],
        vec![axis("deleteRows", 999, 1)],
        vec![axis("deleteRows", 3, 1)],
        vec![axis("deleteColumns", 0, 1)],
        vec![axis("insertRows", 1, 1), set(2, "不允许混合写入")],
        vec![axis("insertRows", 1, 2), axis("deleteRows", 4, 1)],
    ]
    .into_iter()
    .enumerate()
    {
        submit(&app, &f, "alice", 2, &format!("reject{i}"), commands, 400).await;
    }
    assert_eq!(read(&app, "alice", &path).await["version"], 2);
    assert_eq!(
        read(&app, "alice", &path).await["privateColumns"][0]["assignments"],
        roster
    );
    submit(&app, &f, "alice", 2, "move", edits.clone(), 200).await;
    submit(&app, &f, "alice", 2, "move", edits, 200).await;
    let owner = read(&app, "alice", &path).await;
    assert_eq!(owner["version"], 3);
    assert_eq!(
        owner["rules"][0]["range"],
        json!({"startRow":3,"endRow":3,"startColumn":0,"endColumn":16383})
    );
    let current = read(&app, "bob", &path).await;
    assert_eq!(
        current["privateColumns"][0]["assignedRows"],
        json!([3, 1001])
    );
    assert_eq!(current["privateColumns"][0]["axisRevision"], 3);
    assert!(!current.to_string().contains("chris"));
    let old = Request::builder()
        .uri(&snapshot)
        .header("authorization", bearer("bob"))
        .header("x-spreadsheet-protection-version", "2")
        .body(Body::empty())
        .unwrap();
    assert_eq!(app.json(old).await.0.as_u16(), 409);
    let visible = read(&app, "bob", &snapshot).await;
    assert_eq!(
        visible["artifact"]["payload"]["data"]["sheets"][0]["metadata"]["rowCount"],
        1002
    );
    assert!(visible.to_string().contains("甲工资"));
    assert!(!visible.to_string().contains("乙工资"));
    assert!(!visible.to_string().contains("未分配"));
    submit(&app, &f, "bob", 3, "old", vec![set(1, "旧位置")], 403).await;
    submit(&app, &f, "bob", 3, "other", vec![set(4, "其他人")], 403).await;
    submit(&app, &f, "bob", 3, "new", vec![set(3, "新位置")], 200).await;
    submit(
        &app,
        &f,
        "alice",
        4,
        "remove",
        vec![axis("deleteRows", 1, 2)],
        200,
    )
    .await;
    assert_eq!(
        read(&app, "alice", &path).await["privateColumns"][0]["assignments"],
        roster
    );
    assert!(read(&app, "bob", &snapshot)
        .await
        .to_string()
        .contains("新位置"));
    assert!(!read(&app, "chris", &snapshot)
        .await
        .to_string()
        .contains("新位置"));
}

#[tokio::test]
async fn private_axis_preserves_claims_and_single_column_masks() {
    let app = TestApp::new().await;
    for whole in [true, false] {
        let f = setup(&app).await;
        let path = format!("{f}/spreadsheet-protections");
        let snapshot = format!("{f}/snapshot");
        let mut data = toggle(0, 1, true);
        data["wholeRow"] = json!(whole);
        call(&app, "alice", "PATCH", &path, data, 200).await;
        submit(&app, &f, "bob", 1, "claim", vec![set(2, "财务保密")], 200).await;
        submit(
            &app,
            &f,
            "alice",
            2,
            "move",
            vec![axis("insertColumns", 0, 2), axis("insertRows", 1, 2)],
            200,
        )
        .await;
        let policy = read(&app, "chris", &path).await;
        assert_eq!(
            policy["privateColumns"][0]["column"],
            if whole { 0 } else { 2 }
        );
        assert_eq!(policy["privateColumns"][0]["hiddenRows"], json!([4]));
        assert!(!read(&app, "chris", &snapshot)
            .await
            .to_string()
            .contains("财务保密"));
        assert!(read(&app, "bob", &snapshot)
            .await
            .to_string()
            .contains("财务保密"));
        submit(
            &app,
            &f,
            "alice",
            3,
            "erase",
            vec![axis("deleteColumns", 2, 1)],
            400,
        )
        .await;
        submit(
            &app,
            &f,
            "alice",
            3,
            "reverse",
            vec![axis("deleteColumns", 0, 2), axis("deleteRows", 1, 2)],
            200,
        )
        .await;
        submit(&app, &f, "chris", 4, "other", vec![set(2, "不可覆盖")], 403).await;
        submit(&app, &f, "bob", 4, "mine", vec![set(2, "本人更新")], 200).await;
        assert!(!read(&app, "chris", &snapshot)
            .await
            .to_string()
            .contains("本人更新"));
    }
}

#[tokio::test]
async fn validation_uses_the_writers_projection_for_references_and_pending_input() {
    let app = TestApp::new().await;
    let file = setup(&app).await;
    let path = format!("{file}/spreadsheet-protections");
    let validation = |id: &str, row: u32, col: u32, kind: Value| {
        json!({
        "type":"upsertDataValidation","sheetId":"sheet-1","rule":{
        "id":id,"range":{"startRow":row,"endRow":row,"startColumn":col,"endColumn":col},
        "kind":kind,"allowBlank":false,"errorMessage":"owner-only-message"}})
    };
    submit(
        &app,
        &file,
        "alice",
        1,
        "init-validation",
        vec![
            set(0, "private-value"),
            validation(
                "owner-only-formula",
                1,
                0,
                json!({"type":"customFormula","value":"=AND(A2=7,COUNTA(A1)=0)"}),
            ),
            validation(
                "owner-only-count",
                0,
                1,
                json!({"type":"wholeNumber","value":{"min":0,"max":0}}),
            ),
        ],
        200,
    )
    .await;
    call(&app, "alice", "PATCH", &path, toggle(0, 2, true), 200).await;
    let rejected = submit(
        &app,
        &file,
        "bob",
        2,
        "wrong-input",
        vec![json!({"type":"setCell","sheetId":"sheet-1","row":1,"column":0,"value":8})],
        400,
    )
    .await;
    assert!(!rejected.to_string().contains("owner-only"));
    assert!(rejected.to_string().contains("数据验证"));
    submit(&app,&file,"bob",2,"current-input",vec![
        json!({"type":"setCell","sheetId":"sheet-1","row":1,"column":0,"value":7}),
        json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":1,"formula":"=COUNTA(A1)"})
    ],200).await;
    let snapshot = format!("{file}/snapshot");
    let own = read(&app, "alice", &snapshot).await;
    assert!(own.to_string().contains("private-value"));
    assert!(own.to_string().contains("owner-only-formula"));
    let member = read(&app, "bob", &snapshot).await;
    assert!(!member.to_string().contains("private-value"));
    assert!(!member.to_string().contains("owner-only"));
    assert_eq!(member["artifact"]["revision"], 3);
}

#[tokio::test]
async fn masked_roster_is_opt_in_scoped_versioned_and_moves_with_data() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let p = format!("{f}/spreadsheet-protections");
    let preview = format!("{f}/spreadsheet-privacy-preview");
    let ask = |v, rev| json!({"sheetId":"sheet-1","expectedRevision":rev,"expectedVersion":v,"rows":[0,1,2,3,4,5]});
    let mut policy = toggle(0, 2, true);
    policy["wholeRow"] = json!(true);
    policy["publicHeader"] = json!(true);
    policy["assignments"] =
        json!([{"row":1,"userId":"bob"},{"row":2,"userId":"chris"},{"row":3,"userId":"chris"}]);
    submit(&app,&f,"alice",1,"synthetic",vec![set(0,"手机号"),set(1,"13800000001"),set(2,"13800000002"),set(3,"只有0003"),set(4,"13800000004"),json!({"type":"setCell","sheetId":"sheet-1","row":2,"column":1,"value":"00000000000000009X"})],200).await;
    call(&app, "alice", "PATCH", &p, policy.clone(), 200).await;
    assert_eq!(
        call(&app, "bob", "POST", &preview, ask(1, 2), 200).await,
        json!([])
    );
    let mut mask = toggle(1, 2, true);
    mask["wholeRow"] = json!(true);
    mask["maskRules"] = json!([{"column":0,"kind":"mobile"},{"column":1,"kind":"identity"}]);
    call(&app, "bob", "PATCH", &p, mask.clone(), 403).await;
    let mut invalid = mask.clone();
    invalid["maskRules"][1]["column"] = json!(0);
    call(&app, "alice", "PATCH", &p, invalid, 400).await;
    let mut invalid = mask.clone();
    invalid["maskRules"][0]["column"] = json!(16384);
    call(&app, "alice", "PATCH", &p, invalid, 400).await;
    let data = call(&app, "alice", "PATCH", &p, mask.clone(), 200).await;
    assert_eq!(data["privateColumns"][0]["maskRules"], mask["maskRules"]);
    call(&app, "alice", "PATCH", &p, mask.clone(), 409).await;
    call(&app, "bob", "POST", &preview, ask(1, 2), 409).await;
    call(&app, "bob", "POST", &preview, ask(2, 1), 409).await;
    let data = call(&app, "bob", "POST", &preview, ask(2, 2), 200).await;
    assert_eq!(
        data,
        json!([{"row":2,"column":0,"suffix":"0002"},{"row":2,"column":1,"suffix":"009X"}])
    );
    let snap = read(&app, "bob", &format!("{f}/snapshot"))
        .await
        .to_string();
    assert!(!snap.contains("13800000002") && !snap.contains("009X"));
    submit(
        &app,
        &f,
        "bob",
        2,
        "cannot-edit-tail",
        vec![set(2, "13800000006")],
        403,
    )
    .await;
    call(&app,"alice","PUT",&p,json!({"expectedVersion":2,"expectedRevision":2,"rules":[{"sheetId":"sheet-1","defaultAccess":"hidden","members":{},"range":{"startRow":2,"endRow":2,"startColumn":0,"endColumn":0}}]}),200).await;
    assert_eq!(
        call(&app, "bob", "POST", &preview, ask(3, 2), 200).await,
        json!([{"row":2,"column":1,"suffix":"009X"}])
    );
    submit(
        &app,
        &f,
        "alice",
        2,
        "shift",
        vec![axis("insertRows", 1, 1), axis("insertColumns", 0, 2)],
        200,
    )
    .await;
    assert_eq!(
        call(&app, "bob", "POST", &preview, ask(4, 3), 200).await,
        json!([{"row":3,"column":3,"suffix":"009X"}])
    );
    assert_eq!(
        read(&app, "alice", &p).await["privateColumns"][0]["maskRules"][0]["column"],
        2
    );
    policy["expectedVersion"] = json!(4);
    policy["expectedRevision"] = json!(3);
    policy["assignments"] = json!([{"row":3,"userId":"chris"}]);
    let policy = call(&app, "alice", "PATCH", &p, policy, 200).await;
    assert_eq!(policy["privateColumns"][0]["maskRules"][1]["column"], 3);
    assert_eq!(
        call(&app, "bob", "POST", &preview, ask(5, 3), 200).await,
        json!([])
    );
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/collaborators/bob"),
        json!({"role":"viewer"}),
        204,
    )
    .await;
    call(&app, "bob", "POST", &preview, ask(5, 3), 403).await;
}

#[tokio::test]
async fn private_column_previews_exclude_owner_values_and_require_own_participation() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let p = format!("{f}/spreadsheet-protections");
    let preview = format!("{f}/spreadsheet-privacy-preview");
    submit(
        &app,
        &f,
        "alice",
        1,
        "existing",
        vec![set(0, "13800000000")],
        200,
    )
    .await;
    call(&app, "alice", "PATCH", &p, toggle(0, 2, true), 200).await;
    let mut mask = toggle(1, 2, true);
    mask["maskRules"] = json!([{"column":1,"kind":"mobile"}]);
    call(&app, "alice", "PATCH", &p, mask.clone(), 400).await;
    mask["maskRules"][0]["column"] = json!(0);
    call(&app, "alice", "PATCH", &p, mask, 200).await;
    submit(&app, &f, "bob", 2, "one", vec![set(1, "13800000001")], 200).await;
    let ask = |rev| json!({"sheetId":"sheet-1","expectedVersion":2,"expectedRevision":rev,"rows":[0,1,2]});
    assert_eq!(
        call(&app, "chris", "POST", &preview, ask(3), 200).await,
        json!([])
    );
    submit(
        &app,
        &f,
        "chris",
        3,
        "two",
        vec![set(2, "13800000002")],
        200,
    )
    .await;
    assert_eq!(
        call(&app, "chris", "POST", &preview, ask(4), 200).await,
        json!([{"row":1,"column":0,"suffix":"0001"}])
    );
    let mut disable = toggle(2, 4, true);
    disable["maskRules"] = json!([]);
    call(&app, "alice", "PATCH", &p, disable, 200).await;
    call(&app, "chris", "POST", &preview, ask(4), 409).await;
    let mut now = ask(4);
    now["expectedVersion"] = json!(3);
    assert_eq!(
        call(&app, "chris", "POST", &preview, now, 200).await,
        json!([])
    );
}

#[tokio::test]
async fn roster_formulas_stay_in_the_assigned_row_and_recheck_translated_pastes() {
    let app = TestApp::new().await;
    let file = setup(&app).await;
    let policy = format!("{file}/spreadsheet-protections");
    let snapshot = format!("{file}/snapshot");
    let projected=format!("{file}/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=5&startColumn=0&endColumn=7");
    let grant = |version, revision, rows: Value| json!({"expectedVersion":version,"expectedRevision":revision,"sheetId":"sheet-1","column":0,"enabled":true,"wholeRow":true,"publicHeader":true,"assignments":rows});
    let assignments =
        json!([{"row":1,"userId":"bob"},{"row":2,"userId":"chris"},{"row":3,"userId":"bob"}]);
    let fx = |row, column, formula: &str| json!({"type":"setCell","row":row,"column":column,"formula":formula,"sheetId":"sheet-1"});
    let num = |row, column, value| json!({"type":"setCell","row":row,"column":column,"value":value,"sheetId":"sheet-1"});
    submit(
        &app,
        &file,
        "alice",
        1,
        "prepare",
        vec![
            set(0, "姓名"),
            set(1, "甲方"),
            set(2, "乙方"),
            num(1, 1, 20),
            num(1, 2, 4),
            num(2, 1, 7000),
            num(2, 2, 659),
            fx(1, 3, "=SUM(B2:C2)"),
            fx(2, 3, "=B3+C3"),
            fx(1, 4, "=B3"),
        ],
        200,
    )
    .await;
    call(
        &app,
        "alice",
        "PATCH",
        &policy,
        grant(0, 2, assignments.clone()),
        400,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "local",
        vec![fx(1, 4, "=$B2*C2")],
        200,
    )
    .await;
    call(
        &app,
        "alice",
        "PATCH",
        &policy,
        grant(0, 3, assignments),
        200,
    )
    .await;
    let before = read(&app, "bob", &projected).await;
    assert_eq!(before["data"]["values"]["1:3"]["value"], 24.0);
    assert_eq!(before["data"]["values"]["1:4"]["value"], 80.0);
    assert!(!before.to_string().contains("7659"));
    assert_eq!(
        read(&app, "chris", &projected).await["data"]["values"]["2:3"]["value"],
        7659.0
    );
    for (i, bad) in [
        "=SUM(B2:B3)",
        "=B4",
        "=A1",
        "=SUM(B:B)",
        "=IF(FALSE,C3,1)",
        "=Sheet1!B2",
        "=INDIRECT(A2)",
        "=IMPORTRANGE(\"file\",\"A1\")",
    ]
    .iter()
    .enumerate()
    {
        submit(
            &app,
            &file,
            "bob",
            3,
            &format!("invalid-{i}"),
            vec![num(1, 1, 99), fx(1, 5, bad)],
            400,
        )
        .await;
    }
    let paste = |text: &str| {
        json!({"type":"pasteRange","sheetId":"sheet-1","startRow":3,"startColumn":3,"rowCount":1,"columnCount":1,"mode":"all",
        "sourceOrigin":{"row":1,"column":3},"cells":[{"rowOffset":0,"columnOffset":0,"formula":text}]})
    };
    submit(
        &app,
        &file,
        "bob",
        3,
        "absolute",
        vec![num(3, 1, 1000), paste("=B$2")],
        400,
    )
    .await;
    // D2:D3 becomes D4:E4. E4 must be checked against D3's
    // coordinates, so =B2 would reference somebody else's C3.
    let transposed = |text: &str| {
        json!({"type":"pasteRange","sheetId":"sheet-1",
        "startRow":3,"startColumn":3,"rowCount":1,"columnCount":2,"mode":"all",
        "options":{"sourceTransposed":true,"skipBlanks":true},
        "sourceOrigin":{"row":1,"column":3},
        "cells":[{"rowOffset":0,"columnOffset":1,"formula":text}]})
    };
    submit(
        &app,
        &file,
        "bob",
        3,
        "transposed-other-row",
        vec![num(3, 1, 900), transposed("=B2")],
        400,
    )
    .await;
    submit(
        &app,
        &file,
        "bob",
        3,
        "relative",
        vec![
            num(3, 1, 7),
            num(3, 2, 8),
            paste("=SUM(B2:C2)"),
            transposed("=B3"),
        ],
        200,
    )
    .await;
    let bob = read(&app, "bob", &projected).await;
    assert_eq!(bob["data"]["values"]["3:3"]["value"], 15.0);
    assert_eq!(bob["data"]["values"]["3:4"]["value"], 8.0);
    assert_eq!(bob["data"]["values"]["1:3"]["value"], 24.0);
    assert!(bob.to_string().contains("SUM(B4:C4)"));
    assert!(!read(&app, "chris", &snapshot)
        .await
        .to_string()
        .contains("SUM(B4:C4)"));
    call(
        &app,
        "alice",
        "PATCH",
        &policy,
        grant(1, 4, json!([{"row":3,"userId":"chris"}])),
        200,
    )
    .await;
    for url in [&snapshot, &projected] {
        let b = read(&app, "bob", url).await.to_string();
        assert!(!b.contains("SUM(") && !b.contains("甲方") && !b.contains("乙方"));
    }
    assert_eq!(
        read(&app, "chris", &projected).await["data"]["values"]["3:3"]["value"],
        15.0
    );
    for path in ["revisions", "revisions/4", "export/xlsx?version=4"] {
        call(
            &app,
            "bob",
            "GET",
            &format!("{file}/{path}"),
            Value::Null,
            403,
        )
        .await;
    }
}

#[tokio::test]
async fn first_formula_claims_row_and_region_visibility_is_checked_before_save() {
    let app = TestApp::new().await;
    let file = setup(&app).await;
    let policy = format!("{file}/spreadsheet-protections");
    let mut enable = toggle(0, 1, true);
    enable["wholeRow"] = json!(true);
    call(&app, "alice", "PATCH", &policy, enable, 200).await;
    call(&app,"alice","PUT",&policy,json!({"expectedVersion":1,"expectedRevision":1,"rules":[
       {"sheetId":"sheet-1","range":{"startRow":1,"endRow":1,"startColumn":1,"endColumn":1},"defaultAccess":"hidden","members":{}}
    ]}),200).await;
    let fx = |formula: &str| json!({"type":"setCell","sheetId":"sheet-1","row":1,"column":3,"formula":formula});
    submit(
        &app,
        &file,
        "bob",
        1,
        "hidden-interior",
        vec![fx("=SUM(C2:A2)")],
        400,
    )
    .await;
    submit(&app, &file, "chris", 1, "claim", vec![fx("=A2*2")], 200).await;
    submit(
        &app,
        &file,
        "bob",
        2,
        "cannot-write",
        vec![set(1, "无权填写")],
        403,
    )
    .await;
    let view = format!("{file}/snapshot");
    assert!(read(&app, "chris", &view)
        .await
        .to_string()
        .contains("=A2*2"));
    assert!(!read(&app, "bob", &view).await.to_string().contains("=A2*2"));
}

#[tokio::test]
async fn mixed_column_paste_checks_each_formula_destination_and_rejects_the_whole_invalid_batch() {
    let app = TestApp::new().await;
    let file = setup(&app).await;
    let policy = format!("{file}/spreadsheet-protections");
    let mut settings = toggle(0, 1, true);
    settings["column"] = json!(2);
    call(&app, "alice", "PATCH", &policy, settings, 200).await;
    let paste = |private, public| {
        json!({"type":"pasteRange","sheetId":"sheet-1","startRow":1,"startColumn":1,
            "rowCount":1,"columnCount":3,"mode":"all","cells":[
                {"rowOffset":0,"columnOffset":0,"value":21},private,public]})
    };
    let secret = json!({"rowOffset":0,"columnOffset":1,"value":"001234567890123456"});
    let on_private = json!({"rowOffset":0,"columnOffset":1,"formula":"=B2*2"});
    let on_public = json!({"rowOffset":0,"columnOffset":2,"formula":"=B2*2"});
    let snapshot = format!("{file}/snapshot");
    submit(
        &app,
        &file,
        "bob",
        1,
        "rejected",
        vec![paste(on_private, on_public.clone())],
        400,
    )
    .await;
    let mut arithmetic = paste(secret.clone(), on_public.clone());
    arithmetic["options"] = json!({"operation":"multiply","skipBlanks":true});
    submit(
        &app,
        &file,
        "bob",
        1,
        "private-arithmetic",
        vec![arithmetic],
        400,
    )
    .await;
    let empty = read(&app, "alice", &snapshot).await;
    assert_eq!(empty["artifact"]["revision"], 1);
    assert_eq!(
        read(&app, "chris", &policy).await["privateColumns"][0]["hiddenRows"],
        json!([])
    );
    submit(
        &app,
        &file,
        "bob",
        1,
        "mixed",
        vec![paste(secret, on_public)],
        200,
    )
    .await;
    for who in ["alice", "bob", "chris"] {
        let saved = read(&app, who, &snapshot).await;
        let cells = &saved["artifact"]["payload"]["data"]["sheets"][0]["cells"];
        assert_eq!(
            cells.as_array().unwrap().len(),
            if who == "chris" { 2 } else { 3 }
        );
        assert_eq!(cells[0]["value"], 21);
        assert_eq!(
            cells.as_array().unwrap().last().unwrap()["formula"],
            "=B2*2"
        );
        assert_eq!(
            saved.to_string().contains("001234567890123456"),
            who != "chris"
        );
    }
}

#[tokio::test]
async fn roster_limits_inputs_without_hiding_ids_or_calculated_totals() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let p = format!("{f}/spreadsheet-protections");
    let projected = format!(
        "{f}/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=5&startColumn=0&endColumn=7"
    );
    let change = |version, rev, paused| json!({"sheetId":"sheet-1","column":0,"enabled":true,"wholeRow":true,"publicHeader":true,"expectedVersion":version,"expectedRevision":rev,"inputPolicy":{"allColumns":false,"columns":[1,2],"paused":paused}});
    let num = |row, column| json!({"type":"setCell","sheetId":"sheet-1","row":row,"column":column,"value":13});
    submit(&app,&f,"alice",1,"template",vec![set(1,"工号17"),set(2,"工号19"),json!({"type":"setCell","sheetId":"sheet-1","row":1,"column":3,"formula":"=SUM(B2:C2)"})],200).await;
    let mut grant = change(0, 2, false);
    grant["assignments"] = json!([{"row":1,"userId":"bob"},{"row":2,"userId":"chris"}]);
    for columns in [json!([]), json!([1, 1]), json!([2, 1]), json!([16384])] {
        let mut bad = grant.clone();
        bad["inputPolicy"]["columns"] = columns;
        call(&app, "alice", "PATCH", &p, bad, 400).await;
    }
    call(&app, "alice", "PATCH", &p, grant.clone(), 200).await;
    grant["expectedVersion"] = json!(1);
    call(&app, "alice", "PATCH", &p, grant, 400).await;
    let bob = read(&app, "bob", &projected).await;
    assert!(bob.to_string().contains("工号17"));
    assert!(!bob.to_string().contains("工号19"));
    for (i,cmd) in [num(1,0),num(1,3),num(1,4),num(2,1),num(0,1),
        json!({"type":"pasteRange","sheetId":"sheet-1","startRow":1,"startColumn":1,"rowCount":2,"columnCount":1,
        "mode":"values","options":{"operation":"add","sourcePeriod":{"rows":1,"columns":1},"skipBlanks":true},
        "cells":[{"rowOffset":0,"columnOffset":0,"value":1},{"rowOffset":1,"columnOffset":0,"value":1}]}),
        json!({"type":"pasteRange","sheetId":"sheet-1","startRow":1,"startColumn":1,"rowCount":1,"columnCount":3,
        "mode":"all","cells":[{"rowOffset":0,"columnOffset":0,"value":555}]}),
        json!({"type":"clearRange","sheetId":"sheet-1","mode":"contents","range":{"startRow":1,"endRow":1,"startColumn":1,"endColumn":3}})].into_iter().enumerate(){
        submit(&app,&f,"bob",2,&format!("locked-{i}"),vec![num(1,1),cmd],403).await;
    }
    submit(&app, &f, "bob", 2, "enter", vec![num(1, 1), num(1, 2)], 200).await;
    assert_eq!(
        read(&app, "bob", &projected).await["data"]["values"]["1:3"]["value"],
        26.0
    );
    call(&app, "bob", "PATCH", &p, change(1, 3, true), 403).await;
    call(&app, "alice", "PATCH", &p, change(1, 2, true), 409).await;
    call(&app, "alice", "PATCH", &p, change(1, 3, true), 200).await;
    submit(&app, &f, "bob", 3, "late", vec![num(1, 1)], 403).await;
    assert_eq!(
        read(&app, "bob", &projected).await["data"]["values"]["1:3"]["value"],
        26.0
    );
    submit(&app, &f, "alice", 3, "adjust", vec![set(1, "工号18")], 200).await;
    call(&app, "alice", "PATCH", &p, change(2, 4, false), 200).await;
    submit(
        &app,
        &f,
        "alice",
        4,
        "blocked-delete",
        vec![axis("deleteColumns", 1, 1)],
        400,
    )
    .await;
    submit(
        &app,
        &f,
        "alice",
        4,
        "split",
        vec![axis("insertColumns", 2, 1)],
        200,
    )
    .await;
    let after = read(&app, "bob", &p).await;
    assert_eq!(after["privateColumns"][0]["assignedRows"], json!([1]));
    assert_eq!(
        after["privateColumns"][0]["inputPolicy"]["columns"],
        json!([1, 3])
    );
    submit(&app, &f, "bob", 5, "new-col", vec![num(1, 2)], 403).await;
    let mut update = num(1, 3);
    update["value"] = json!(42);
    submit(&app, &f, "bob", 5, "resumed", vec![update], 200).await;
    assert_eq!(
        read(&app, "bob", &projected).await["data"]["values"]["1:4"]["value"],
        55.0
    );
}

#[tokio::test]
async fn first_writer_can_only_claim_from_open_inputs_and_receives_scoped_validation() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let p = format!("{f}/spreadsheet-protections");
    let snap = format!("{f}/snapshot");
    let validation = json!({"type":"upsertDataValidation","sheetId":"sheet-1","rule":{
        "id":"choice","range":{"startRow":0,"endRow":9,"startColumn":0,"endColumn":4},
        "kind":{"type":"list","value":["测试选项"]},"allowBlank":true}});
    submit(&app, &f, "alice", 1, "validate", vec![validation], 200).await;
    let mut grant = toggle(0, 2, true);
    grant["inputPolicy"] = json!({"allColumns":false,"columns":[1,2,4],"paused":false});
    call(&app, "alice", "PATCH", &p, grant.clone(), 400).await;
    grant["wholeRow"] = json!(true);
    call(&app, "alice", "PATCH", &p, grant, 200).await;
    let hints = read(&app, "bob", &snap).await.to_string();
    assert_eq!(hints.matches("测试选项").count(), 2, "{hints}");
    submit(
        &app,
        &f,
        "bob",
        2,
        "no-claim",
        vec![set(1, "测试选项")],
        403,
    )
    .await;
    let mut cell = set(1, "测试选项");
    cell["column"] = json!(1);
    submit(&app, &f, "chris", 2, "claim", vec![cell], 200).await;
    let mut pause = toggle(1, 3, true);
    pause["wholeRow"] = json!(true);
    pause["inputPolicy"] = json!({"allColumns":true,"columns":[],"paused":true});
    call(&app, "alice", "PATCH", &p, pause.clone(), 200).await;
    assert!(!read(&app, "bob", &snap)
        .await
        .to_string()
        .contains("测试选项"));
    submit(&app, &f, "bob", 3, "paused", vec![set(2, "测试选项")], 403).await;
    pause["expectedVersion"] = json!(2);
    pause["inputPolicy"]["paused"] = json!(false);
    call(&app, "alice", "PATCH", &p, pause, 200).await;
    submit(
        &app,
        &f,
        "bob",
        3,
        "still-private",
        vec![set(1, "测试选项")],
        403,
    )
    .await;
    submit(&app, &f, "bob", 3, "open", vec![set(2, "测试选项")], 200).await;
}

#[tokio::test]
async fn named_ranges_are_workbook_edits_and_do_not_leak_into_private_views() {
    let app = TestApp::new().await;
    let f = setup(&app).await;
    let define = json!({"type":"editNamedRange","before":null,"after":{
        "name":"PrivateTarget","sheetId":"sheet-1","scopeSheetId":null,
        "range":{"startRow":0,"endRow":2,"startColumn":0,"endColumn":0}}});
    submit(
        &app,
        &f,
        "bob",
        1,
        "name-created",
        vec![define.clone()],
        200,
    )
    .await;
    let path = format!("{f}/snapshot");
    assert!(read(&app, "alice", &path)
        .await
        .to_string()
        .contains("PrivateTarget"));
    call(
        &app,
        "alice",
        "PATCH",
        &format!("{f}/spreadsheet-protections"),
        toggle(0, 2, true),
        200,
    )
    .await;
    assert!(!read(&app, "bob", &path)
        .await
        .to_string()
        .contains("PrivateTarget"));
    let delete = json!({"type":"editNamedRange","before":define["after"],"after":null});
    submit(&app, &f, "bob", 2, "name-blocked", vec![delete], 403).await;
    assert!(read(&app, "alice", &path)
        .await
        .to_string()
        .contains("PrivateTarget"));
}

#[tokio::test]
async fn private_workbook_scopes_directory_reads_and_prevents_response_reuse() {
    let app = TestApp::new().await;
    let file = setup(&app).await;
    let roster = format!("{file}/collaborators");
    let directory = format!("{file}/spreadsheet-mention-candidates");
    let public_cell = json!({"sheetId":"sheet-1","row":0,"column":1});
    let policy = format!("{file}/spreadsheet-protections");
    for (version, private) in [(0, true), (1, false)] {
        call(
            &app,
            "alice",
            "PATCH",
            &policy,
            toggle(version, 1, private),
            200,
        )
        .await;
        let expected = if private { 1 } else { 2 };
        let direct = read(&app, "bob", &roster).await;
        let people = call(&app, "bob", "POST", &directory, public_cell.clone(), 200).await;
        let grants = direct["collaborators"].as_array().unwrap();
        assert_eq!(grants.len(), expected);
        assert!(grants.iter().any(|row| row["userId"] == "bob"));
        let candidates = people.as_array().unwrap();
        assert_eq!(candidates.len(), expected);
        assert!(candidates.iter().any(|row| row["id"] == "alice"));
        assert_eq!(
            read(&app, "alice", &roster).await["collaborators"]
                .as_array()
                .unwrap()
                .len(),
            2
        );
        for (user, status) in [(Some("bob"), 200), (Some("outsider"), 403), (None, 401)] {
            let mut request = Request::get(format!("{file}/snapshot"));
            if let Some(user) = user {
                request = request.header("authorization", bearer(user));
            }
            let response = app
                .router
                .clone()
                .oneshot(request.body(Body::empty()).unwrap())
                .await
                .unwrap();
            assert_eq!(response.status().as_u16(), status);
            let mut values = response.headers().get_all("cache-control").iter();
            assert_eq!(values.next().unwrap(), "private, no-store");
            assert!(values.next().is_none());
        }
    }
}
