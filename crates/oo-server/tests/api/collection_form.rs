use super::ownership::{call, create, get as read};
use super::*;

fn save(version: i64, published: bool) -> Value {
    json!({"type":"save","version":version,"access":{"published":published,"allowed":["lin","sam"],"once":true,"deadline":null},
    "form":{"title":"在线报名","description":"春季","closing":"收到","questions":[
        {"title":"姓名","kind":"text","required":true,"options":[],"min":0,"max":1},
        {"title":"出席","kind":"single","required":true,"options":["是","否"],"min":1,"max":1},
        {"title":"人数","kind":"number","required":true,"options":[],"min":0,"max":1,"condition":{"index":1,"value":"是"}}
    ]}})
}
async fn write(
    app: &TestApp,
    user: &str,
    url: &str,
    rev: u64,
    tx: &str,
    data: Value,
    expected: u16,
) -> Value {
    let req = Request::builder()
        .method(if url.contains("/responses/") {
            "PATCH"
        } else if url.ends_with("/collection") {
            "PUT"
        } else {
            "POST"
        })
        .uri(url)
        .header("authorization", bearer(user))
        .header("x-transaction-id", tx)
        .header("if-match", rev.to_string())
        .header("content-type", "application/json")
        .body(Body::from(data.to_string()))
        .unwrap();
    let (status, bytes) = app.send(req).await;
    assert_eq!(
        status.as_u16(),
        expected,
        "{user} {tx} {}",
        String::from_utf8_lossy(&bytes)
    );
    serde_json::from_slice(&bytes).unwrap_or_default()
}
fn url(m: &Value) -> String {
    format!(
        "/api/artifacts/collections/{}",
        m["current"]["id"].as_str().unwrap()
    )
}

#[tokio::test]
async fn collection_form_restricts_links_and_appends_only_valid_rows_once() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    let owner = format!("{f}/collection");
    let snap = format!("{f}/snapshot");
    write(&app, "bob", &owner, 1, "forged", save(0, true), 403).await;
    let draft = write(&app, "alice", &owner, 1, "draft", save(0, false), 200).await;
    let link = url(&draft);
    let data = json!({"answers":[["=A1"],["是"],["3"]]});
    assert_eq!(read(&app, "lin", &link).await, json!({"status":"closed"}));
    write(&app, "lin", &link, 1, "early", data.clone(), 403).await;
    write(&app, "alice", &owner, 2, "publish", save(1, true), 200).await;
    call(&app, "chris", "GET", &link, Value::Null, 403).await;
    call(&app, "lin", "GET", &snap, Value::Null, 403).await;
    call(&app, "lin", "GET", &owner, Value::Null, 403).await;
    write(&app, "lin", &link, 1, "stale", data.clone(), 409).await;
    write(
        &app,
        "lin",
        &link,
        2,
        "hidden",
        json!({"answers":[["a"],["否"],["4"]]}),
        400,
    )
    .await;
    write(
        &app,
        "lin",
        &link,
        2,
        "missing",
        json!({"answers":[[],["是"],["3"]]}),
        400,
    )
    .await;
    let (a, b) = tokio::join!(
        write(&app, "lin", &link, 2, "lin-entry", data.clone(), 204),
        write(
            &app,
            "sam",
            &link,
            2,
            "sam-entry",
            json!({"answers":[["Sam"],["否"],[]]}),
            204
        )
    );
    assert_eq!((a, b), (Value::Null, Value::Null));
    write(&app, "lin", &link, 2, "lin-entry", data.clone(), 204).await;
    write(&app, "lin", &link, 2, "again", data.clone(), 409).await;
    assert_eq!(
        read(&app, "lin", &link).await,
        json!({"status":"submitted","closing":"收到"})
    );
    let page = read(&app, "alice", &owner).await;
    assert_eq!(page["revision"], 5);
    assert_eq!(page["current"]["count"], 2);
    assert_eq!(
        page["current"]["statistics"][1],
        json!({"answered":2,"counts":[1,1]})
    );
    let mut changed = save(2, true);
    changed["form"]["questions"][0]["title"] = json!("别名");
    write(&app, "alice", &owner, 5, "alter", changed, 400).await;
    let file = read(&app, "alice", &snap).await;
    let cells = file["artifact"]["payload"]["data"]["sheets"][1]["cells"]
        .as_array()
        .unwrap();
    assert!(cells
        .iter()
        .any(|c| c["value"] == "=A1" && c["formula"].is_null()));
    assert!(cells.iter().any(|c| c["value"] == 3.0));
    let id = f.rsplit('/').next().unwrap();
    let mut r = transaction_request(
        id,
        json!({"protocolVersion":1,"transactionId":"edit","intentId":"edit","artifactId":id,
        "actorId":"collection","origin":"system","baseRevision":5,"commands":[{"commandId":"one","typeId":"spreadsheet.setCell",
        "payload":{"type":"setCell","sheetId":page["current"]["sheetId"],"row":1,"column":2,"value":"fake"}}]}),
    );
    r.headers_mut()
        .insert("authorization", bearer("alice").parse().unwrap());
    assert_eq!(app.send(r).await.0, StatusCode::BAD_REQUEST);
    write(&app, "alice", &owner, 5, "stop", save(2, false), 200).await;
    assert_eq!(read(&app, "lin", &link).await, json!({"status":"closed"}));
}

#[tokio::test]
async fn collection_form_moves_link_and_results_without_granting_workbook_access() {
    let app = TestApp::new().await;
    let src = create(&app, "spreadsheet").await;
    let dst = create(&app, "spreadsheet").await;
    let manage = format!("{dst}/collection");
    let page = write(
        &app,
        "alice",
        &format!("{src}/collection"),
        1,
        "create",
        save(0, true),
        200,
    )
    .await;
    let link = url(&page);
    let data = json!({"answers":[["one"],["否"],[]]});
    sqlx::query("CREATE TRIGGER fail_receipt BEFORE INSERT ON collection_receipts BEGIN SELECT RAISE(ABORT,'failed'); END").execute(&app.pool).await.unwrap();
    write(&app, "lin", &link, 1, "submit", data.clone(), 500).await;
    sqlx::query("DROP TRIGGER fail_receipt")
        .execute(&app.pool)
        .await
        .unwrap();
    assert_eq!(
        read(&app, "alice", &format!("{src}/snapshot")).await["artifact"]["revision"],
        2
    );
    write(&app, "lin", &link, 1, "submit", data.clone(), 204).await;
    let mut attach = json!({"type":"attach","id":page["current"]["id"],"version":1,"count":0});
    write(&app, "alice", &manage, 1, "moved", attach.clone(), 409).await;
    attach["count"] = json!(1);
    let result = write(&app, "alice", &manage, 1, "moved", attach.clone(), 200).await;
    assert_eq!(result["current"]["count"], 1);
    assert_eq!(url(&result), link);
    assert_eq!(
        read(&app, "alice", &format!("{src}/collection")).await["current"],
        Value::Null
    );
    write(&app, "lin", &link, 1, "submit", data.clone(), 204).await;
    write(
        &app,
        "sam",
        &link,
        2,
        "next",
        json!({"answers":[["second-private"],["否"],[]]}),
        204,
    )
    .await;
    assert!(!read(&app, "alice", &format!("{src}/snapshot"))
        .await
        .to_string()
        .contains("second-private"));
    assert!(read(&app, "alice", &format!("{dst}/snapshot"))
        .await
        .to_string()
        .contains("second-private"));
    let mut past = save(2, true);
    past["access"]["deadline"] = json!("2000-01-01T00:00:00Z");
    write(&app, "alice", &manage, 3, "expire", past, 200).await;
    assert_eq!(read(&app, "lin", &link).await, json!({"status":"closed"}));
}

#[tokio::test]
async fn collection_resources_roundtrip_and_only_the_ending_survives_a_receipt() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    let owner = format!("{f}/collection");
    let mut config = save(0, true);
    let external = json!({"href":"https://example.org/next","label":"查看日程"});
    config["form"]["closingLink"] = external.clone();
    config["form"]["questions"][0]["link"] = external.clone();
    config["form"]["questions"][0]["document"] =
        json!({"href":"?doc=ref-2&shared=1","label":"参考资料"});
    for (i, (pointer, value)) in [
        ("/form/closingLink/href", "javascript:alert(0)"),
        (
            "/form/questions/0/link/href",
            "https://user:pass@example.org/",
        ),
        ("/form/questions/0/document/href", "?doc=ref&fill=other"),
        ("/form/questions/0/document/href", "https://example.org"),
        ("/form/questions/0/link/label", "  "),
    ]
    .iter()
    .enumerate()
    {
        let mut bad = config.clone();
        *bad.pointer_mut(pointer).unwrap() = json!(value);
        write(&app, "alice", &owner, 1, &format!("link-{i}"), bad, 400).await;
    }
    for (i, src) in [
        "https://example.org/pixel",
        "data:image/svg+xml;base64,PHN2Zy8+",
        "data:image/jpeg;base64,/9j/1234",
    ]
    .iter()
    .enumerate()
    {
        let mut bad = config.clone();
        bad["form"]["cover"] = json!({"src":src,"alt":"测试"});
        write(&app, "alice", &owner, 1, &format!("image-{i}"), bad, 400).await;
    }
    let page = write(&app, "alice", &owner, 1, "publish-links", config, 200).await;
    let link = url(&page);
    let view = read(&app, "lin", &link).await;
    assert_eq!(view["form"], page["current"]["form"]);
    assert_eq!(
        view["form"]["questions"][0]["document"]["href"],
        "?doc=ref-2&shared=1"
    );
    write(
        &app,
        "lin",
        &link,
        1,
        "answer-links",
        json!({"answers":[["Lin"],["否"],[]]}),
        204,
    )
    .await;
    assert_eq!(
        read(&app, "lin", &link).await,
        json!({"status":"submitted","closing":"收到","closingLink":external})
    );
}

#[tokio::test]
async fn document_picker_scopes_visits_and_favorites_to_the_authenticated_caller() {
    let app = TestApp::new().await;
    let f = create(&app, "document").await;
    let url = "/api/artifacts?scope=linkable";
    let columns: Vec<String> = sqlx::query_scalar(
        "SELECT name FROM pragma_index_info('idx_artifact_views_recent') ORDER BY seqno",
    )
    .fetch_all(&app.pool)
    .await
    .unwrap();
    assert_eq!(columns, ["viewer_id", "artifact_id", "viewed_at"]);
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/collaborators/lin"),
        json!({"role":"viewer"}),
        204,
    )
    .await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/views"),
        json!({"enabled":true,"expectedVersion":0}),
        204,
    )
    .await;
    call(
        &app,
        "lin",
        "POST",
        &format!("{f}/views"),
        json!({"visitId":uuid::Uuid::new_v4().to_string()}),
        204,
    )
    .await;
    call(&app, "alice", "PATCH", &f, json!({"starred":true}), 200).await;
    let own = read(&app, "alice", url).await;
    assert_eq!(own["targets"][0]["starred"], true);
    assert!(own["targets"][0].get("lastViewedAt").is_none());
    let guest = read(&app, "lin", url).await;
    assert!(guest["targets"][0].get("starred").is_none());
    assert!(guest["targets"][0]["lastViewedAt"].is_string());
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/views"),
        json!({"enabled":false,"expectedVersion":1}),
        204,
    )
    .await;
    assert!(read(&app, "lin", url).await["targets"][0]
        .get("lastViewedAt")
        .is_none());
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/views"),
        json!({"enabled":true,"expectedVersion":2}),
        204,
    )
    .await;
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{f}/views"),
        Value::Null,
        204,
    )
    .await;
    assert!(read(&app, "lin", url).await["targets"][0]
        .get("lastViewedAt")
        .is_none());
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{f}/collaborators/lin"),
        Value::Null,
        204,
    )
    .await;
    assert_eq!(read(&app, "lin", url).await, json!({"targets":[]}));
}

const INBOX: &str = "/api/artifacts/notifications";

#[tokio::test]
async fn edit_is_owned_versioned_idempotent_and_preserved_on_relink() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    let owner = format!("{f}/collection");
    let mut config = save(0, true);
    config["access"]["notifyOwner"] = json!(true);
    config["access"]["allowEdit"] = json!(true);
    config["access"]["once"] = json!(false);
    let page = write(&app, "alice", &owner, 1, "new", config.clone(), 200).await;
    let link = url(&page);
    for (tx, name, who) in [
        ("a", "姓名甲", "lin"),
        ("b", "姓名乙", "lin"),
        ("c", "姓名丙", "sam"),
    ] {
        write(
            &app,
            who,
            &link,
            1,
            tx,
            json!({"answers":[[name],["是"],["3"]]}),
            204,
        )
        .await;
    }
    let receipts = read(&app, "lin", &link).await;
    let list = receipts["mine"].as_array().unwrap();
    assert_eq!(list.len(), 2);
    assert!(!receipts.to_string().contains("姓名丙"));
    let path = format!("{link}/responses/{}", list[1]["id"].as_str().unwrap());
    let second = format!("{link}/responses/{}", list[0]["id"].as_str().unwrap());
    call(&app, "sam", "GET", &path, Value::Null, 403).await;
    let draft = read(&app, "lin", &path).await;
    assert_eq!(draft["answers"][0], json!(["姓名甲"]));
    assert_eq!(draft["revision"], 1);
    assert!(!draft.to_string().contains("姓名乙"));
    let change = json!({"answers":[["更正"],["否"],[]],"revision":1});
    write(&app, "sam", &path, 1, "bad", change.clone(), 403).await;
    write(&app, "lin", &path, 1, "a", change.clone(), 409).await;
    write(
        &app,
        "lin",
        &path,
        1,
        "hidden",
        json!({"answers":[["更正"],["否"],["1"]],"revision":1}),
        400,
    )
    .await;
    sqlx::query("CREATE TRIGGER fail_edit BEFORE INSERT ON artifact_notifications WHEN NEW.event='collectionEdit'
        BEGIN SELECT RAISE(ABORT,'stop'); END").execute(&app.pool).await.unwrap();
    write(&app, "lin", &path, 1, "edit", change.clone(), 500).await;
    assert_eq!(read(&app, "lin", &path).await, draft);
    sqlx::query("DROP TRIGGER fail_edit")
        .execute(&app.pool)
        .await
        .unwrap();
    write(&app, "lin", &path, 1, "edit", change.clone(), 204).await;
    write(&app, "lin", &path, 1, "edit", change.clone(), 204).await;
    write(&app, "lin", &path, 1, "stale", change.clone(), 409).await;
    write(&app, "lin", &second, 1, "edit", change.clone(), 409).await;
    assert_eq!(read(&app, "lin", &path).await["answers"], change["answers"]);
    assert_eq!(
        read(&app, "lin", &second).await["answers"][0],
        json!(["姓名乙"])
    );
    let result = read(&app, "alice", &owner).await;
    assert_eq!(result["revision"], 6);
    assert_eq!(result["current"]["count"], 3);
    assert_eq!(result["current"]["statistics"][2]["answered"], 2);
    assert_eq!(result["current"]["statistics"][1]["counts"], json!([2, 1]));
    let notices = read(&app, "alice", INBOX).await;
    assert_eq!(notices["items"].as_array().unwrap().len(), 4);
    assert_eq!(notices["items"][0]["event"], "collectionEdit");
    assert!(!notices.to_string().contains("更正"));
    let dst = create(&app, "spreadsheet").await;
    let target = format!("{dst}/collection");
    write(
        &app,
        "alice",
        &target,
        1,
        "attach",
        json!({"type":"attach","id":page["current"]["id"],"version":1,"count":3}),
        200,
    )
    .await;
    assert_eq!(read(&app, "lin", &path).await["revision"], 2);
    write(&app, "lin", &path, 2, "edit", change, 204).await;
    let next = json!({"answers":[["调整"],["否"],[]],"revision":2});
    write(&app, "lin", &path, 1, "moved", next.clone(), 409).await;
    write(&app, "lin", &path, 2, "moved", next.clone(), 204).await;
    assert_eq!(read(&app, "lin", &path).await["answers"], next["answers"]);
    config["version"] = json!(2);
    config["access"]["allowEdit"] = json!(false);
    write(&app, "alice", &target, 3, "disable", config, 200).await;
    call(&app, "lin", "GET", &path, Value::Null, 403).await;
    write(&app, "lin", &path, 3, "after", next, 403).await;
    assert!(read(&app, "lin", &link).await.get("mine").is_none());
}

#[tokio::test]
async fn reminder_is_not_a_file_grant_and_stops_after_submission_revocation_or_pause() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    let owner = format!("{f}/collection");
    let mut config = save(0, true);
    config["access"]["reminder"] = json!({"at":"2020-01-01T01:00:00Z","period":"daily"});
    config["access"]["allowed"] = json!([]);
    write(&app, "alice", &owner, 1, "everyone", config.clone(), 400).await;
    config["access"]["allowed"] = json!(["lin", "lin", "sam", "bob"]);
    config["access"]["deadline"] = json!("2019-01-01T01:00:00Z");
    write(&app, "alice", &owner, 1, "late", config.clone(), 400).await;
    config["access"]["deadline"] = Value::Null;
    let page = write(&app, "alice", &owner, 1, "setup", config.clone(), 200).await;
    let link = url(&page);
    let (lin, duplicate) = tokio::join!(read(&app, "lin", INBOX), read(&app, "lin", INBOX));
    assert_eq!(lin, duplicate);
    assert_eq!(lin["items"].as_array().unwrap().len(), 1);
    let notice = &lin["items"][0];
    assert_eq!(notice["event"], "collectionReminder");
    assert_eq!(notice["formId"], page["current"]["id"]);
    assert_eq!(notice["title"], "在线报名");
    assert_eq!(notice["role"], "respondent");
    assert!(notice.get("artifactId").is_none());
    assert_eq!(read(&app, "other", INBOX).await["items"], json!([]));
    call(
        &app,
        "lin",
        "GET",
        &format!("{f}/snapshot"),
        Value::Null,
        403,
    )
    .await;
    call(
        &app,
        "lin",
        "PATCH",
        INBOX,
        json!({"ids":[notice["id"]]}),
        204,
    )
    .await;
    assert_eq!(
        read(&app, "lin", &format!("{INBOX}?unreadOnly=true")).await["items"],
        json!([])
    );
    write(
        &app,
        "lin",
        &link,
        1,
        "submit",
        json!({"answers":[["甲"],["否"],[]]}),
        204,
    )
    .await;
    assert_eq!(read(&app, "lin", INBOX).await["items"], json!([]));
    assert_eq!(read(&app, "alice", INBOX).await["items"], json!([]));
    let before = read(&app, "bob", INBOX).await;
    assert_eq!(before["items"].as_array().unwrap().len(), 2);
    assert_eq!(before["items"][0]["event"], "collectionReminder");
    config["version"] = json!(1);
    config["access"]["allowed"] = json!(["lin", "sam"]);
    write(&app, "alice", &owner, 3, "restrict", config.clone(), 200).await;
    let remaining = read(&app, "bob", INBOX).await;
    assert_eq!(remaining["items"].as_array().unwrap().len(), 1);
    assert_eq!(remaining["items"][0]["event"], "share");
    assert_eq!(
        read(&app, "sam", INBOX).await["items"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    config["version"] = json!(2);
    config["access"]["published"] = json!(false);
    write(&app, "alice", &owner, 4, "pause", config, 200).await;
    assert_eq!(read(&app, "sam", INBOX).await["items"], json!([]));
    let due: Option<i64> = sqlx::query_scalar("SELECT next_due FROM spreadsheet_collections")
        .fetch_one(&app.pool)
        .await
        .unwrap();
    assert_eq!(due, None);
}

#[tokio::test]
async fn result_row_privacy_uses_receipts_before_and_after_enabling() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    for user in ["lin", "sam"] {
        call(
            &app,
            "alice",
            "PUT",
            &format!("{f}/collaborators/{user}"),
            json!({"role":"editor"}),
            204,
        )
        .await;
    }
    let page = write(
        &app,
        "alice",
        &format!("{f}/collection"),
        1,
        "publish",
        save(0, true),
        200,
    )
    .await;
    let form = url(&page);
    let answers = |name: &str| json!({"answers":[[name],["否"],[]]});
    write(&app, "lin", &form, 1, "first", answers("lin-secret"), 204).await;
    let policy = format!("{f}/spreadsheet-protections");
    let sheet = &page["current"]["sheetId"];
    let settings = call(&app,"alice","PATCH",&policy,json!({"expectedVersion":0,"expectedRevision":3,"sheetId":sheet,"column":0,"enabled":true,"wholeRow":true}),200).await;
    assert_eq!(&settings["collectionSheetId"], sheet);
    write(&app, "sam", &form, 1, "second", answers("sam-secret"), 204).await;
    for (user, other) in [("lin", "sam"), ("sam", "lin")] {
        let snapshot = read(&app, user, &format!("{f}/snapshot")).await.to_string();
        assert!(
            snapshot.contains("姓名")
                && snapshot.contains(&format!("{user}-secret"))
                && !snapshot.contains(&format!("{other}-secret")),
            "{snapshot}"
        );
        let policy = read(&app, user, &policy).await;
        assert_eq!(
            policy["privateColumns"][0]["hiddenRows"],
            if user == "lin" {
                json!([2])
            } else {
                json!([1])
            }
        );
    }
    let dest = create(&app, "spreadsheet").await;
    write(
        &app,
        "alice",
        &format!("{dest}/collection"),
        1,
        "move",
        json!({"type":"attach","id":page["current"]["id"],"version":1,"count":2}),
        400,
    )
    .await;
}

#[tokio::test]
async fn masked_receipts_only_preview_answer_columns_for_participating_editors() {
    let app = TestApp::new().await;
    let f = create(&app, "spreadsheet").await;
    let path = format!("{f}/collection");
    let policy = format!("{f}/spreadsheet-protections");
    let hints = format!("{f}/spreadsheet-privacy-preview");
    let mut settings = save(0, true);
    settings["form"]["questions"][0]["title"] = json!("联系号码");
    let page = write(&app, "alice", &path, 1, "mask-publish", settings, 200).await;
    let form = url(&page);
    let sheet = &page["current"]["sheetId"];
    let mut config = json!({"expectedVersion":0,"expectedRevision":2,"sheetId":sheet,
        "column":0,"enabled":true,"wholeRow":true});
    call(&app, "alice", "PATCH", &policy, config.clone(), 200).await;
    config["expectedVersion"] = json!(1);
    for column in [0, 1, 5, 2] {
        config["maskRules"] = json!([{"column":column,"kind":"mobile"}]);
        call(
            &app,
            "alice",
            "PATCH",
            &policy,
            config.clone(),
            if column == 2 { 200 } else { 400 },
        )
        .await;
    }
    write(
        &app,
        "alice",
        &path,
        2,
        "change-question",
        save(1, true),
        400,
    )
    .await;
    let answers = |phone: &str| json!({"answers":[[phone],["否"],[]]});
    write(
        &app,
        "lin",
        &form,
        1,
        "lin-entry",
        answers("13800000001"),
        204,
    )
    .await;
    let mut body = json!({"sheetId":sheet,"rows":[0,1,2],"expectedVersion":2,"expectedRevision":3});
    call(&app, "lin", "POST", &hints, body.clone(), 403).await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{f}/collaborators/sam"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    assert_eq!(
        call(&app, "sam", "POST", &hints, body.clone(), 200).await,
        json!([])
    );
    write(
        &app,
        "sam",
        &form,
        1,
        "sam-entry",
        answers("13800000002"),
        204,
    )
    .await;
    body["expectedRevision"] = json!(4);
    assert_eq!(
        call(&app, "sam", "POST", &hints, body, 200).await,
        json!([{"row":1,"column":2,"suffix":"0001"}])
    );
    let snapshot = read(&app, "sam", &format!("{f}/snapshot"))
        .await
        .to_string();
    assert!(!snapshot.contains("13800000001"));
    assert!(snapshot.contains("13800000002"));
}
