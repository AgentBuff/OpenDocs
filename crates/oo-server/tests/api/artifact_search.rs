use super::*;

async fn create(app: &TestApp, kind: &str, title: &str) -> String {
    let (status, file) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(json!({"kind":kind,"title":title}).to_string()))
                .unwrap(),
        )
        .await;
    assert!(status.is_success(), "{file}");
    file["id"].as_str().unwrap().to_owned()
}

async fn write(app: &TestApp, id: &str, kind: &str, version: u64, command: Value) {
    let (status,result)=app.json(transaction_request(id,json!({
        "protocolVersion":1, "transactionId":format!("search-{version}"), "intentId":"intent",
        "artifactId":id, "actorId":"dev-user","baseRevision":version,"origin":"local",
        "commands":[{"commandId":"edit","typeId":format!("{kind}.{}",command["type"].as_str().unwrap()),"payload":command}]
    }))).await;
    assert!(status.is_success(), "{result}");
}

async fn search(app: &TestApp, query: &str, user: &str) -> Value {
    let response = app
        .router
        .clone()
        .oneshot(
            Request::get(format!("/api/artifacts?scope=search&{query}"))
                .header("authorization", bearer(user))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap();
    assert_eq!(response.status(), StatusCode::OK);
    assert_eq!(response.headers()["cache-control"], "private, no-store");
    serde_json::from_slice(&response.into_body().collect().await.unwrap().to_bytes()).unwrap()
}

#[tokio::test]
async fn searches_each_artifact_body_with_paging_and_current_ownership() {
    let app = TestApp::new().await;
    let text = "中文🙂İ Unicode+? ANCHOR";
    for (kind, command) in [
        (
            "document",
            json!({"type":"replaceBlockText","blockId":"block-1","content":{"text":text,"runs":[]}}),
        ),
        (
            "spreadsheet",
            json!({"type":"setCell","sheetId":"sheet-1","row":3,"column":1,"value":text}),
        ),
        (
            "presentation",
            json!({"type":"createSlide","index":0,"slide":{"id":"s1","orderKey":"a","name":"首张","notes":text}}),
        ),
        (
            "mindmap",
            json!({"type":"addNode","nodeId":"n","parentId":null,"index":0,"attrs":{},"content":{"text":text,"runs":[]}}),
        ),
        (
            "whiteboard",
            json!({"type":"addElement","index":0,"element":{"id":"n","typeId":"whiteboard.text","attrs":{"text":text},"transform":{"x":0,"y":0,"width":200,"height":50,"rotation":0}}}),
        ),
    ] {
        let id = create(&app, kind, "Annual Report").await;
        write(&app, &id, kind, 1, command).await;
        let query =
            format!("q=annual+anchor+unicode%2B%3F&kind={kind}&origin=native&ownerId=dev-user");
        let page = search(&app, &query, "dev-user").await;
        assert_eq!(page["matches"][0]["id"], id, "{kind} {page}");
        assert_eq!(page["matches"][0]["snippet"], text);
        assert_eq!(page["matches"][0]["role"], "owner");
        assert_eq!(
            db::get_artifact(&app.pool, &id)
                .await
                .unwrap()
                .unwrap()
                .version,
            2
        );
    }
    for query in [
        "q=anchor&field=title",
        "q=Annual&field=body",
        "origin=imported",
        "ownerId=another",
        "modifiedBefore=1",
        "access=shared",
    ] {
        assert_eq!(
            search(&app, query, "dev-user").await["matches"],
            json!([]),
            "{query}"
        );
    }
    assert_eq!(
        search(&app, "q=anchor&access=all", "stranger").await["matches"],
        json!([])
    );
    let mut ids = std::collections::HashSet::new();
    for offset in [0, 2, 4] {
        let page = search(
            &app,
            &format!("q=anchor&limit=2&offset={offset}"),
            "dev-user",
        )
        .await;
        for row in page["matches"].as_array().unwrap() {
            assert!(ids.insert(row["id"].as_str().unwrap().to_owned()));
        }
        assert_eq!(
            page["nextOffset"],
            if offset < 4 {
                json!(offset + 2)
            } else {
                Value::Null
            }
        );
    }
    assert_eq!(ids.len(), 5);
}

#[tokio::test]
async fn imported_content_search_tracks_edits_rename_revocation_and_deletion() {
    let app = TestApp::new().await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    let path = format!("/api/artifacts/{id}");
    let (_, snapshot) = app.json(get(&format!("{path}/snapshot"))).await;
    let block = &snapshot["artifact"]["payload"]["data"]["blocks"][0]["id"];
    let replace = |text: &str| json!({"type":"replaceBlockText","blockId":block,"content":{"text":text,"runs":[]}});
    write(&app, id, "document", 1, replace("before-edit")).await;
    let original = "field=body&q=before-edit&origin=imported";
    assert_eq!(
        search(&app, original, "dev-user").await["matches"][0]["id"],
        id
    );
    write(&app, id, "document", 2, replace("after-edit")).await;
    assert_eq!(
        search(&app, original, "dev-user").await["matches"],
        json!([])
    );
    let (status, _) = app
        .send(
            Request::patch(&path)
                .header("content-type", "application/json")
                .body(Body::from(r#"{"title":"Renamed"}"#))
                .unwrap(),
        )
        .await;
    assert!(status.is_success());
    let q = "q=renamed+after-edit";
    assert_eq!(
        search(&app, q, "dev-user").await["matches"][0]["title"],
        "Renamed"
    );
    let acl = format!("{path}/collaborators/guest");
    let (status, _) = app
        .send(
            Request::put(&acl)
                .header("content-type", "application/json")
                .body(Body::from(r#"{"role":"viewer"}"#))
                .unwrap(),
        )
        .await;
    assert!(status.is_success());
    let shared = "access=shared&q=after-edit";
    assert_eq!(
        search(&app, shared, "guest").await["matches"][0]["role"],
        "viewer"
    );
    assert_eq!(search(&app, q, "guest").await["matches"], json!([]));
    assert!(app
        .send(Request::delete(acl).body(Body::empty()).unwrap())
        .await
        .0
        .is_success());
    assert_eq!(search(&app, shared, "guest").await["matches"], json!([]));
    assert!(app
        .send(Request::delete(path).body(Body::empty()).unwrap())
        .await
        .0
        .is_success());
    assert_eq!(search(&app, q, "dev-user").await["matches"], json!([]));
}

#[tokio::test]
async fn invalid_search_filters_never_fall_back_to_owner_list() {
    let app = TestApp::new().await;
    for query in [
        "limit=0",
        "limit=101",
        "kind=other",
        "field=other",
        "access=bad",
        "origin=bad",
        "modifiedFrom=2&modifiedBefore=2",
        &format!("q={}", "a".repeat(257)),
    ] {
        let (status, _) = app
            .send(get(&format!("/api/artifacts?scope=search&{query}")))
            .await;
        assert_eq!(status, StatusCode::BAD_REQUEST, "{query}");
    }
}

#[tokio::test]
async fn spreadsheet_search_uses_calculated_result_instead_of_stale_formula_cache() {
    let app = TestApp::new().await;
    let id = create(&app, "spreadsheet", "Budget").await;
    write(
        &app,
        &id,
        "spreadsheet",
        1,
        json!({
            "type":"setCell","sheetId":"sheet-1","row":0,"column":0,"value":123
        }),
    )
    .await;
    write(
        &app,
        &id,
        "spreadsheet",
        2,
        json!({
            "type":"setCell","sheetId":"sheet-1","row":0,"column":1,"formula":"=A1*7"
        }),
    )
    .await;
    let query = "field=body&q=861";
    assert_eq!(
        search(&app, query, "dev-user").await["matches"][0]["snippet"],
        "861"
    );
    write(
        &app,
        &id,
        "spreadsheet",
        3,
        json!({
            "type":"setCell","sheetId":"sheet-1","row":0,"column":0,"value":5
        }),
    )
    .await;
    assert_eq!(search(&app, query, "dev-user").await["matches"], json!([]));
    assert_eq!(
        search(&app, "field=body&q=35", "dev-user").await["matches"][0]["id"],
        id
    );
}

#[tokio::test]
async fn template_filter_requires_successful_first_transaction_not_title_or_later_edits() {
    let app = TestApp::new().await;
    create(&app, "document", "会议纪要").await;
    for transaction in ["search-2", "search-1"] {
        let (status, file) = app
            .json(
                Request::post("/api/artifacts")
                    .header("content-type", "application/json")
                    .body(Body::from(
                        json!({"kind":"document","title":"新的名称",
                "template":{"templateId":"tpl-meeting","transactionId":transaction}})
                        .to_string(),
                    ))
                    .unwrap(),
            )
            .await;
        assert!(status.is_success(), "{file}");
        let id = file["id"].as_str().unwrap();
        let query = "templateId=tpl-meeting";
        assert_eq!(search(&app, query, "dev-user").await["matches"], json!([]));
        for revision in [1, 2] {
            write(&app,id,"document",revision,json!({"type":"replaceBlockText","blockId":"block-1","content":{"text":format!("内容{revision}"),"runs":[]}})).await;
            let page = search(&app, query, "dev-user").await;
            if transaction == "search-1" {
                assert_eq!(page["matches"].as_array().unwrap().len(), 1);
                assert_eq!(page["matches"][0]["id"], id);
            } else {
                assert_eq!(page["matches"], json!([]));
            }
        }
    }
}
