use super::ownership::{call, create, get};
use super::spreadsheet_privacy::submit;
use super::*;

fn cell(row: u32, value: Value) -> Value {
    json!({"type":"setCell","sheetId":"sheet-1","row":row,"column":0,"value":value})
}
fn history(file: &str, revision: u64) -> String {
    format!("{file}/spreadsheet-cell-history?sheetId=sheet-1&row=0&column=0&expectedRevision={revision}")
}
#[tokio::test]
async fn cell_history_checks_access_and_compares_inputs_not_cached_formula_results() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let empty = get(&app, "alice", &history(&file, 1)).await;
    assert_eq!(empty, json!({"revision":1,"nextThrough":null,"changes":[]}));
    call(
        &app,
        "alice",
        "PUT",
        &format!("{file}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    submit(
        &app,
        &file,
        "bob",
        1,
        "first",
        vec![cell(0, json!("00007")), cell(2, json!("other-data"))],
        200,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "calc",
        vec![json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":0,"formula":"=A2+1"})],
        200,
    )
    .await;
    submit(
        &app,
        &file,
        "bob",
        3,
        "unrelated",
        vec![cell(1, json!(12346789))],
        200,
    )
    .await;
    let url = history(&file, 4);
    let response = app
        .router
        .clone()
        .oneshot(
            Request::builder()
                .uri(&url)
                .header("authorization", bearer("bob"))
                .body(Body::empty())
                .unwrap(),
        )
        .await
        .unwrap();
    assert_eq!(response.status(), 200);
    assert!(response.headers()["cache-control"]
        .to_str()
        .unwrap()
        .contains("no-store"));
    let page = get(&app, "bob", &url).await;
    let log = &page["changes"];
    assert_eq!(log.as_array().unwrap().len(), 2);
    assert_eq!(log[0]["authorId"], "alice");
    assert_eq!(log[0]["after"], json!({"type":"formula","value":"=A2+1"}));
    assert_eq!(log[0]["before"], json!({"type":"literal","value":"00007"}));
    assert_eq!(log[1]["authorId"], "bob");
    assert_eq!(log[1]["before"], json!({"type":"blank"}));
    assert!(!page.to_string().contains("other-data"));
    assert!(!page.to_string().contains("12346789"));
    call(&app, "chris", "GET", &url, Value::Null, 403).await;
    call(&app, "alice", "GET", &history(&file, 3), Value::Null, 409).await;
    call(
        &app,
        "alice",
        "GET",
        &format!("{url}&through=5"),
        Value::Null,
        400,
    )
    .await;
    call(
        &app,
        "alice",
        "GET",
        &url.replace("sheet-1", "missing"),
        Value::Null,
        404,
    )
    .await;
    call(&app,"alice","PATCH",&format!("{file}/spreadsheet-protections"),
        json!({"expectedRevision":4,"expectedVersion":0,"enabled":true,"sheetId":"sheet-1","column":1}),200).await;
    for suffix in ["", "&through=2"] {
        call(
            &app,
            "bob",
            "GET",
            &format!("{url}{suffix}"),
            Value::Null,
            403,
        )
        .await;
    }
    assert_eq!(page, get(&app, "alice", &url).await);
}
#[tokio::test]
async fn cell_history_paginates_with_one_overlapping_snapshot_and_rechecks_grants() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{file}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    for version in 1..=23 {
        submit(
            &app,
            &file,
            "alice",
            version,
            &format!("update-{version}"),
            vec![cell(0, json!(version))],
            200,
        )
        .await;
    }
    let url = history(&file, 24);
    let page = get(&app, "bob", &url).await;
    assert_eq!(page["nextThrough"], 4);
    assert_eq!(page["changes"].as_array().unwrap().len(), 20);
    assert_eq!(page["changes"][19]["before"]["value"], 3);
    let next = format!("{url}&through=4");
    let rest = get(&app, "bob", &next).await;
    assert_eq!(rest["nextThrough"], Value::Null);
    assert_eq!(rest["changes"].as_array().unwrap().len(), 3);
    assert_eq!(rest["changes"][0]["after"]["value"], 3);
    assert_eq!(rest["changes"][2]["version"], 2);
    call(
        &app,
        "alice",
        "DELETE",
        &format!("{file}/collaborators/bob"),
        Value::Null,
        204,
    )
    .await;
    call(&app, "bob", "GET", &next, Value::Null, 403).await;
}
