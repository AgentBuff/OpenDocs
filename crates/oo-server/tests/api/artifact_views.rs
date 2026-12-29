use super::*;

#[tokio::test]
async fn view_history_requires_owner_opt_in_and_deduplicates_authenticated_visits() {
    let app = TestApp::new().await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    let url = format!("/api/artifacts/{id}");
    let views = format!("{url}/views");
    let snapshot = app.json(get(&format!("{url}/snapshot"))).await.1;
    let request = |method: &str, user: &str, body: Value| {
        Request::builder()
            .method(method)
            .uri(&views)
            .header("authorization", bearer(user))
            .header("content-type", "application/json")
            .body(Body::from(body.to_string()))
            .unwrap()
    };
    let enabled = json!({"enabled":true,"expectedVersion":0});
    let visit = |index: u128| json!({"visitId":uuid::Uuid::from_u128(index).to_string()});
    let owner = "dev-user";
    for role in ["viewer", "editor"] {
        let grant = Request::put(format!("{url}/collaborators/{role}"))
            .header("content-type", "application/json")
            .body(Body::from(json!({"role":role}).to_string()))
            .unwrap();
        assert_eq!(app.send(grant).await.0, StatusCode::NO_CONTENT);
        for method in ["PUT", "GET", "DELETE"] {
            assert_eq!(
                app.send(request(method, role, enabled.clone())).await.0,
                StatusCode::FORBIDDEN
            );
        }
    }
    assert_eq!(
        app.send(request("POST", "viewer", visit(1))).await.0,
        StatusCode::NO_CONTENT
    );
    let initial = app.json(get(&views)).await.1;
    assert_eq!(initial["enabled"], false);
    assert_eq!(initial["total"], 0);
    assert_eq!(
        app.send(request("PUT", owner, enabled.clone())).await.0,
        StatusCode::NO_CONTENT
    );
    assert_eq!(
        app.send(request("PUT", owner, enabled)).await.0,
        StatusCode::CONFLICT
    );
    assert_eq!(
        app.send(request("POST", "outsider", visit(1))).await.0,
        StatusCode::FORBIDDEN
    );
    let mut fake = visit(1);
    fake["viewerId"] = json!(owner);
    assert!(!app
        .send(request("POST", "editor", fake))
        .await
        .0
        .is_success());
    for index in 1..=21 {
        assert_eq!(
            app.send(request("POST", "viewer", visit(index))).await.0,
            StatusCode::NO_CONTENT
        );
    }
    for actor in ["viewer", "editor", "editor"] {
        assert_eq!(
            app.send(request("POST", actor, visit(1))).await.0,
            StatusCode::NO_CONTENT
        );
    }
    let first = app.json(get(&views)).await.1;
    assert_eq!(first["total"], 22);
    assert_eq!(first["viewers"], 2);
    assert_eq!(first["entries"].as_array().unwrap().len(), 20);
    assert_eq!(first["entries"][0]["viewerId"], "editor");
    assert!(first["entries"][0]["viewedAt"].is_string());
    assert!(!first.to_string().contains("visitId"));
    let next = app
        .json(get(&format!("{views}?before={}", first["nextCursor"])))
        .await
        .1;
    assert_eq!(next["entries"].as_array().unwrap().len(), 2);
    assert!(next["nextCursor"].is_null());
    assert_eq!(
        app.send(request(
            "PUT",
            owner,
            json!({"enabled":false,"expectedVersion":1})
        ))
        .await
        .0,
        StatusCode::NO_CONTENT
    );
    app.send(request("POST", "viewer", visit(22))).await;
    assert_eq!(app.json(get(&views)).await.1["total"], 22);
    assert_eq!(
        app.send(request("DELETE", owner, Value::Null)).await.0,
        StatusCode::NO_CONTENT
    );
    assert_eq!(app.json(get(&views)).await.1["total"], 0);
    assert_eq!(app.json(get(&format!("{url}/snapshot"))).await.1, snapshot);
}
