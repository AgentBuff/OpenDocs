use super::ownership::{call, create};
use super::*;

fn spec() -> Value {
    json!({"range":{"startRow":0,"endRow":9,"startColumn":0,"endColumn":2},"columns":[{"column":1,"predicate":{"type":"values","value":["私有条件",true,1,null]}}]})
}

#[tokio::test]
async fn saving_a_view_waits_for_an_unrelated_writer_before_reading_names() {
    let app = TestApp::with_database(true).await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/spreadsheet-filter-views?sheetId=sheet-1");
    let new =
        json!({"expectedRevision":1,"action":{"type":"create","name":"当前条件","spec":spec()}});
    let other = app.pool.begin_with("BEGIN IMMEDIATE").await.unwrap();
    let release = async {
        tokio::time::sleep(std::time::Duration::from_millis(200)).await;
        other.commit().await.unwrap();
    };
    let (page, ()) = tokio::join!(call(&app, "bob", "POST", &url, new, 200), release);
    assert_eq!(page["views"][0]["spec"], spec());
    assert_eq!(page["revision"], 1);
}

#[tokio::test]
async fn saved_views_are_account_local_and_cannot_be_replaced_after_delete_or_revoke() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/spreadsheet-filter-views?sheetId=sheet-1");
    let new = json!({"expectedRevision":1,"action":{"type":"create","name":"本周","spec":spec()}});
    let first = call(&app, "bob", "POST", &url, new.clone(), 200).await;
    assert_eq!(first["views"][0]["spec"], spec());
    let token = first["views"][0]["version"].clone();
    assert!(token.is_string());
    for other in ["alice", "chris"] {
        assert_eq!(
            call(&app, other, "GET", &url, Value::Null, 200).await,
            json!({"revision":1,"views":[]})
        );
        let remove =
            json!({"expectedRevision":1,"action":{"type":"remove","name":"本周","version":token}});
        call(&app, other, "POST", &url, remove, 409).await;
    }
    call(&app, "chris", "POST", &url, new.clone(), 200).await;
    call(&app, "bob", "POST", &url, new.clone(), 409).await;
    let remove =
        json!({"expectedRevision":1,"action":{"type":"remove","name":"本周","version":token}});
    call(&app, "bob", "POST", &url, remove.clone(), 200).await;
    call(&app, "bob", "POST", &url, new.clone(), 200).await;
    call(&app, "bob", "POST", &url, remove, 409).await;
    let snapshot = call(
        &app,
        "alice",
        "GET",
        &format!("{file}/snapshot"),
        Value::Null,
        200,
    )
    .await;
    assert!(!snapshot.to_string().contains("私有条件"));
    assert_eq!(snapshot["artifact"]["revision"], 1);
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{file}/collaborators/bob"),
        Value::Null,
        204,
    )
    .await;
    call(&app, "bob", "GET", &url, Value::Null, 403).await;
    call(&app, "bob", "POST", &url, new, 403).await;
    call(&app, "alice", "DELETE", &file, Value::Null, 204).await;
    let count: i64 = sqlx::query_scalar("SELECT COUNT(*) FROM spreadsheet_filter_views")
        .fetch_one(&app.pool)
        .await
        .unwrap();
    assert_eq!(count, 0);
}

#[tokio::test]
async fn personal_filter_validation_and_access_are_rechecked() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/spreadsheet-filter-views?sheetId=sheet-1");
    let new =
        json!({"expectedRevision":1,"action":{"type":"create","name":"只读筛选","spec":spec()}});
    for (key, value) in [
        ("column", json!(3)),
        ("predicate", json!({"type":"values","value":[{}]})),
    ] {
        let mut invalid = new.clone();
        invalid["action"]["spec"]["columns"][0][key] = value;
        call(&app, "bob", "POST", &url, invalid, 400).await;
    }
    let mut stale = new.clone();
    stale["expectedRevision"] = 2.into();
    call(&app, "bob", "POST", &url, stale, 409).await;
    call(&app, "bob", "POST", &url, new.clone(), 200).await;
    call(&app,"alice","PATCH",&format!("{file}/spreadsheet-protections"),
        json!({"expectedVersion":0,"expectedRevision":1,"sheetId":"sheet-1","column":0,"enabled":true}),200).await;
    for who in ["alice", "bob"] {
        call(&app, who, "GET", &url, Value::Null, 403).await;
        call(&app, who, "POST", &url, new.clone(), 403).await;
    }
}

#[tokio::test]
async fn private_sort_can_stand_alone_and_cannot_target_an_unrelated_column() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/spreadsheet-filter-views?sheetId=sheet-1");
    let mut definition = spec();
    definition["columns"] = json!([]);
    let save = |value: &Value| json!({"expectedRevision":1,"action":{"type":"create","name":"个人排序","spec":value}});
    call(&app, "bob", "POST", &url, save(&definition), 400).await;
    definition["sort"] = json!({"column":3,"direction":"ascending"});
    call(&app, "bob", "POST", &url, save(&definition), 400).await;
    definition["sort"]["column"] = json!(2);
    let result = call(&app, "bob", "POST", &url, save(&definition), 200).await;
    assert_eq!(result["views"][0]["spec"], definition);
    assert_eq!(result["revision"], 1);
    assert_eq!(
        call(&app, "alice", "GET", &url, Value::Null, 200).await,
        json!({"revision":1,"views":[]})
    );
    let stored = call(&app, "bob", "GET", &url, Value::Null, 200).await;
    assert_eq!(stored, result);
}

#[tokio::test]
async fn personal_levels_validate_the_entire_order_and_persist_privately() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/spreadsheet-filter-views?sheetId=sheet-1");
    let mut view = spec();
    view["sort"] = json!({"column":2,"direction":"ascending","thenBy":[{"column":0,"direction":"descending"}],
        "criteria":[{"type":"custom","values":["高","中","低"]},{"type":"pinyin"}]});
    let save = |v: &Value| json!({"expectedRevision":1,"action":{"type":"create","name":"个人多级","spec":v}});
    for invalid in [2, 3] {
        let mut bad = view.clone();
        bad["sort"]["thenBy"][0]["column"] = json!(invalid);
        call(&app, "bob", "POST", &url, save(&bad), 400).await;
    }
    for invalid in [
        json!([{"type":"values"}]),
        json!([{"type":"custom","values":["高"," 高 "]},{"type":"values"}]),
    ] {
        let mut bad = view.clone();
        bad["sort"]["criteria"] = invalid;
        call(&app, "bob", "POST", &url, save(&bad), 400).await;
    }
    let result = call(&app, "bob", "POST", &url, save(&view), 200).await;
    assert_eq!(result["views"][0]["spec"], view);
    assert_eq!(
        call(&app, "bob", "GET", &url, Value::Null, 200).await,
        result
    );
    assert_eq!(
        call(&app, "alice", "GET", &url, Value::Null, 200).await,
        json!({"revision":1,"views":[]})
    );
}

#[tokio::test]
async fn saved_filter_views_support_condition_and_color_predicates_and_outline_commands_commit() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/spreadsheet-filter-views?sheetId=sheet-1");

    // Invalid between (min > max) is rejected with 400.
    let bad = json!({
        "expectedRevision": 1,
        "action": {
            "type": "create",
            "name": "非法区间",
            "spec": {
                "range": { "startRow": 0, "endRow": 9, "startColumn": 0, "endColumn": 4 },
                "columns": [{ "column": 0, "predicate": { "type": "between", "value": { "min": 50, "max": 10 } } }]
            }
        }
    });
    call(&app, "bob", "POST", &url, bad, 400).await;

    for icon in [
        json!({"icons":"3Arrows","index":3}),
        json!({"icons":"unknown","index":0}),
    ] {
        let action = json!({"type":"create","name":"非法图标","spec":{
            "range":{"startRow":0,"endRow":9,"startColumn":0,"endColumn":0},
            "columns":[{"column":0,"predicate":{"type":"icon","value":icon}}]
        }});
        let input = json!({"expectedRevision":1,"action":action});
        call(&app, "bob", "POST", &url, input, 400).await;
    }

    // Condition, color and icon filters share a single saved view.
    let good_spec = json!({
        "range": { "startRow": 0, "endRow": 9, "startColumn": 0, "endColumn": 6 },
        "columns": [
            { "column": 0, "predicate": { "type": "notContains", "value": "草稿" } },
            { "column": 1, "predicate": { "type": "between", "value": { "min": 10.0, "max": 50.0 } } },
            { "column": 2, "predicate": { "type": "isNotBlank" } },
            { "column": 3, "predicate": { "type": "fillColor", "value": "#ffee00" } },
            { "column": 4, "predicate": { "type": "fontColor", "value": null } },
            { "column": 5, "predicate": { "type": "icon", "value": { "icons":"5Rating", "index":4 } } },
            { "column": 6, "predicate": { "type": "icon", "value": null } }
        ]
    });
    let saved = call(
        &app,
        "bob",
        "POST",
        &url,
        json!({"expectedRevision": 1, "action": {"type": "create", "name": "条件与颜色", "spec": good_spec}}),
        200,
    )
    .await;
    assert_eq!(saved["views"][0]["spec"], good_spec);

    // Outline commands commit atomically through the server transaction route.
    let id = file.trim_start_matches("/api/artifacts/");
    let tx = json!({
        "protocolVersion": 1,
        "transactionId": "outline-tx-1",
        "intentId": "outline-intent-1",
        "artifactId": id,
        "actorId": "alice",
        "baseRevision": 1,
        "origin": "local",
        "commands": [
            {
                "commandId": "g-row",
                "typeId": "spreadsheet.groupAxis",
                "payload": { "type": "groupAxis", "sheetId": "sheet-1", "axis": "row", "start": 1, "end": 5 }
            },
            {
                "commandId": "g-col",
                "typeId": "spreadsheet.groupAxis",
                "payload": { "type": "groupAxis", "sheetId": "sheet-1", "axis": "column", "start": 1, "end": 3 }
            },
            {
                "commandId": "g-lvl",
                "typeId": "spreadsheet.setOutlineLevel",
                "payload": { "type": "setOutlineLevel", "sheetId": "sheet-1", "axis": "both", "maxExpandedLevel": 0 }
            }
        ]
    });
    let mut req = transaction_request(id, tx);
    req.headers_mut()
        .insert("authorization", bearer("alice").parse().unwrap());
    let (status, committed) = app.json(req).await;
    assert_eq!(status, StatusCode::OK, "响应：{committed}");
    assert_eq!(committed["revision"], 2);
    let snap = call(
        &app,
        "alice",
        "GET",
        &format!("{file}/snapshot"),
        Value::Null,
        200,
    )
    .await;
    let meta = &snap["artifact"]["payload"]["data"]["sheets"][0]["metadata"];
    assert_eq!(
        meta["rowGroups"],
        json!([{"start": 1, "end": 5, "collapsed": true}])
    );
    assert_eq!(
        meta["columnGroups"],
        json!([{"start": 1, "end": 3, "collapsed": true}])
    );
}
