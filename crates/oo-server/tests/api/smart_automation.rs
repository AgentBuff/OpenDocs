use super::*;

#[tokio::test]
async fn smart_due_follows_grid_history_and_delivers_each_day_once() {
    let app = TestApp::new().await;
    let (_, meta) = app
        .json(
            Request::post("/api/artifacts")
                .header("content-type", "application/json")
                .body(Body::from(
                    json!({"kind":"spreadsheet","title":"日程"}).to_string(),
                ))
                .unwrap(),
        )
        .await;
    let id = meta["id"].as_str().unwrap();
    let submit = |base: u64, origin: &str, commands: Value| {
        transaction_request(
            id,
            json!({
               "protocolVersion":1,"transactionId":format!("tx-{base}"),"intentId":format!("op-{base}"),
               "artifactId":id,"actorId":"dev-user","baseRevision":base,"origin":origin,"commands":commands
            }),
        )
    };
    let field = |row: u32, value: &str| {
        json!({"commandId":format!("row-{row}"),"typeId":"spreadsheet.setCell",
      "payload":{"type":"setCell","sheetId":"dates","row":row,"column":0,"value":value}})
    };
    let mut table = json!({"version":1,"fields":[{"name":"日期","kind":"date","options":[]}],
        "views":[{"name":"日期汇总","kind":"grid","descending":false,"query":""}],"announcement":"",
        "automations":[{"id":"r1","name":"到期","enabled":true,"trigger":"due","column":0,"recipient":"","equals":""}],
        "dashboard":[{"title":"活动","kind":"bar","aggregation":"count","group":0,"wide":false}]});
    let definition = |t: &Value| {
        json!({"commandId":"meta","typeId":"spreadsheet.setSheetMetadata",
        "payload":{"type":"setSheetMetadata","sheetId":"dates","metadata":{"smartTable":t}}})
    };
    let (status,res)=app.json(submit(1,"local",json!([
      {"commandId":"new","typeId":"spreadsheet.createSheet","payload":{"type":"createSheet","id":"dates","name":"活动"}},
      field(0,"日期"),field(1,"2099-01-02"),field(2,"2099-01-02"),definition(&table)
    ]))).await;
    assert_eq!(status, StatusCode::OK, "{res}");
    let copy = Request::post(format!("/api/artifacts/{id}/revisions/2/copy"))
        .header("x-transaction-id", "copy-dates")
        .body(Body::empty())
        .unwrap();
    let (status, copied) = app.json(copy).await;
    assert_eq!(status, StatusCode::CREATED, "{copied}");
    let copy_id = copied["id"].as_str().unwrap();
    let (_, snapshot) = app
        .json(
            Request::get(format!("/api/artifacts/{copy_id}/snapshot"))
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    let sheet = snapshot["artifact"]["payload"]["data"]["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .find(|s| s["id"] == "dates")
        .unwrap();
    let metadata = &sheet["metadata"]["smartTable"];
    assert_eq!(metadata["dashboard"], table["dashboard"]);
    assert!(metadata.get("automations").is_none());
    let queue =
        || sqlx::query_scalar::<_, i64>("SELECT count(*) FROM smart_due").fetch_one(&app.pool);
    assert_eq!(queue().await.unwrap(), 1);
    for (key, invalid) in [
        (
            "dashboard",
            json!([{"title":"活动","kind":"bar","aggregation":"sum","group":0,"value":0,"wide":false}]),
        ),
        (
            "automations",
            json!([{"id":"r1","name":"到期","enabled":true,"trigger":"due","column":99,"recipient":"","equals":""}]),
        ),
    ] {
        let mut broken = table.clone();
        broken[key] = invalid;
        assert!(app
            .send(submit(2, "local", json!([definition(&broken)])))
            .await
            .0
            .is_client_error());
        assert_eq!(queue().await.unwrap(), 1);
    }
    table["automations"][0]["enabled"] = false.into();
    assert_eq!(
        app.send(submit(2, "local", json!([definition(&table)])))
            .await
            .0,
        StatusCode::OK
    );
    assert_eq!(queue().await.unwrap(), 0);
    let history = |base, action: &str| {
        submit(
            base,
            action,
            json!([{"commandId":"undo-redo","typeId":"spreadsheet.history","payload":{"action":action}}]),
        )
    };
    for (base, action, expected) in [(3, "undo", 1), (4, "redo", 0)] {
        let (status, res) = app.json(history(base, action)).await;
        assert_eq!(status, StatusCode::OK, "{res}");
        assert_eq!(queue().await.unwrap(), expected);
    }
    let request = Request::post(format!("/api/artifacts/{id}/revisions/2/restore"))
        .header("if-match", "5")
        .header("x-transaction-id", "restore-dates")
        .body(Body::empty())
        .unwrap();
    let (status, res) = app.json(request).await;
    assert_eq!(status, StatusCode::OK, "{res}");
    assert_eq!(queue().await.unwrap(), 1);
    let (preview, timestamp): (String, i64) = sqlx::query_as("SELECT preview,due FROM smart_due")
        .fetch_one(&app.pool)
        .await
        .unwrap();
    assert_eq!(preview, "到期 · 2099-01-02 · 2 条记录");
    assert_eq!(
        chrono::DateTime::from_timestamp(timestamp, 0)
            .unwrap()
            .to_rfc3339(),
        "2099-01-02T01:00:00+00:00"
    );
    // Simulate a missed tick, then recreate the same queue entry after an unrelated save.
    for base in [6, 7] {
        sqlx::query("UPDATE smart_due SET due=123")
            .execute(&app.pool)
            .await
            .unwrap();
        let (status, res) = app
            .json(
                Request::get("/api/artifacts/notifications")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await;
        assert_eq!(status, StatusCode::OK, "{res}");
        assert_eq!(res["items"].as_array().unwrap().len(), 1);
        assert_eq!(res["items"][0]["event"], "smartDue");
        assert_eq!(queue().await.unwrap(), 0);
        if base == 6 {
            assert_eq!(
                app.send(submit(base, "local", json!([field(3, "2099-01-02")])))
                    .await
                    .0,
                StatusCode::OK
            );
            assert_eq!(queue().await.unwrap(), 1);
        }
    }
}
