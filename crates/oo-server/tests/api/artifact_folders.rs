use super::*;

const ROOT: &str = "/api/artifacts/folders";
async fn call(
    app: &TestApp,
    user: &str,
    method: &str,
    path: &str,
    data: Value,
    expected: u16,
) -> Value {
    let (status, bytes) = app
        .send(
            Request::builder()
                .method(method)
                .uri(path)
                .header("authorization", bearer(user))
                .header("content-type", "application/json")
                .body(Body::from(data.to_string()))
                .unwrap(),
        )
        .await;
    assert_eq!(
        status.as_u16(),
        expected,
        "{method} {path} {}",
        String::from_utf8_lossy(&bytes)
    );
    serde_json::from_slice(&bytes).unwrap_or(Value::Null)
}
async fn folder(app: &TestApp, name: &str, parent: Option<&str>) -> String {
    call(
        app,
        "dev-user",
        "POST",
        ROOT,
        json!({"name":name,"parentId":parent}),
        201,
    )
    .await["id"]
        .as_str()
        .unwrap()
        .into()
}
async fn directory(app: &TestApp) -> Value {
    call(app, "dev-user", "GET", ROOT, Value::Null, 200).await
}
async fn file(app: &TestApp, parent: &str) -> String {
    call(
        app,
        "dev-user",
        "POST",
        "/api/artifacts",
        json!({"kind":"document","folderId":parent}),
        201,
    )
    .await["id"]
        .as_str()
        .unwrap()
        .into()
}
#[tokio::test]
async fn owner_only_folder_changes_leave_revision_and_content_intact() {
    let app = TestApp::new().await;
    let a = folder(&app, "项目", None).await;
    let id = file(&app, &a).await;
    let f = format!("/api/artifacts/{id}");
    let snapshot = app.json(get(&format!("{f}/snapshot"))).await;
    let original = directory(&app).await;
    assert_eq!(
        original["placements"],
        json!([{"artifactId":id,"folderId":a}])
    );
    call(
        &app,
        "dev-user",
        "PUT",
        &format!("{f}/collaborators/other"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    assert_eq!(
        call(&app, "other", "GET", ROOT, Value::Null, 200).await,
        json!({"artifacts":[],"folders":[],"placements":[]})
    );
    call(
        &app,
        "other",
        "POST",
        ROOT,
        json!({"name":"子","parentId":a}),
        404,
    )
    .await;
    call(
        &app,
        "other",
        "POST",
        "/api/artifacts",
        json!({"kind":"whiteboard","folderId":a}),
        404,
    )
    .await;
    call(
        &app,
        "other",
        "PATCH",
        &format!("{ROOT}/{a}"),
        json!({"version":1,"op":"rename","name":"修改"}),
        404,
    )
    .await;
    call(
        &app,
        "other",
        "DELETE",
        &format!("{ROOT}/{a}?version=1"),
        Value::Null,
        404,
    )
    .await;
    let path = format!("{f}/folder");
    let out = json!({"from":a,"to":null});
    call(&app, "other", "PUT", &path, out.clone(), 404).await;
    call(
        &app,
        "dev-user",
        "PUT",
        &path,
        json!({"from":a,"to":"missing"}),
        404,
    )
    .await;
    call(&app, "dev-user", "PUT", &path, json!({"from":a}), 422).await;
    assert_eq!(directory(&app).await, original);
    call(&app, "dev-user", "PUT", &path, out.clone(), 204).await;
    call(&app, "dev-user", "PUT", &path, out, 409).await;
    assert_eq!(directory(&app).await["placements"], json!([]));
    call(
        &app,
        "dev-user",
        "PUT",
        &path,
        json!({"from":null,"to":a}),
        204,
    )
    .await;
    assert_eq!(app.json(get(&format!("{f}/snapshot"))).await, snapshot);
    call(&app, "dev-user", "DELETE", &f, Value::Null, 204).await;
    assert_eq!(directory(&app).await["placements"], json!([]));
}
#[tokio::test]
async fn cycles_stale_writes_duplicate_siblings_and_invalid_names_are_rejected() {
    let app = TestApp::new().await;
    let a = folder(&app, " Project ", None).await;
    let b = folder(&app, "子", Some(&a)).await;
    let c = folder(&app, "子", Some(&b)).await;
    for name in [" ", ".", "..", "a/b", "a\\b", "project", "a\nb"] {
        call(&app, "dev-user", "POST", ROOT, json!({"name":name}), 400).await;
    }
    let path = format!("{ROOT}/{a}");
    for target in [&a, &b, &c] {
        call(
            &app,
            "dev-user",
            "PATCH",
            &path,
            json!({"version":1,"op":"move","parentId":target}),
            400,
        )
        .await;
    }
    call(
        &app,
        "dev-user",
        "PATCH",
        &path,
        json!({"version":1,"op":"rename","name":"改名"}),
        204,
    )
    .await;
    call(
        &app,
        "dev-user",
        "PATCH",
        &path,
        json!({"version":1,"op":"rename","name":"过期"}),
        409,
    )
    .await;
    call(
        &app,
        "dev-user",
        "DELETE",
        &format!("{path}?version=1"),
        Value::Null,
        409,
    )
    .await;
    call(
        &app,
        "dev-user",
        "PATCH",
        &format!("{ROOT}/{b}"),
        json!({"version":1,"op":"move","parentId":null}),
        204,
    )
    .await;
    call(
        &app,
        "dev-user",
        "PATCH",
        &path,
        json!({"version":2,"op":"move","parentId":c}),
        204,
    )
    .await;
    let data = directory(&app).await;
    assert!(data["folders"]
        .as_array()
        .unwrap()
        .contains(&json!({"name":"改名","version":3,"parentId":c,"id":a})));
}
#[tokio::test]
async fn deleting_nonempty_folder_promotes_children_or_rolls_back_on_conflict() {
    let app = TestApp::new().await;
    let a = folder(&app, "项目", None).await;
    let b = folder(&app, "任务", Some(&a)).await;
    let c = folder(&app, "日志", Some(&b)).await;
    let sibling = folder(&app, "日志", Some(&a)).await;
    let id = file(&app, &b).await;
    let before = directory(&app).await;
    let del = |id: &str| format!("{ROOT}/{id}?version=1");
    call(&app, "dev-user", "DELETE", &del(&b), Value::Null, 400).await;
    assert_eq!(before, directory(&app).await);
    for name in [&sibling, &b] {
        call(&app, "dev-user", "DELETE", &del(name), Value::Null, 204).await;
    }
    assert_eq!(directory(&app).await["placements"][0]["folderId"], a);
    call(&app, "dev-user", "DELETE", &del(&a), Value::Null, 204).await;
    let result = directory(&app).await;
    assert_eq!(
        result["folders"],
        json!([{"id":c,"name":"日志","version":3,"parentId":null}])
    );
    assert_eq!(result["placements"], json!([]));
    assert_eq!(result["artifacts"][0]["id"], id);
    assert_eq!(result["artifacts"][0]["version"], 1);
    assert_eq!(
        app.json(get(&format!("/api/artifacts/{id}"))).await.1["version"],
        1
    );
}

#[tokio::test]
async fn opposite_moves_cannot_commit_a_cycle() {
    let app = TestApp::new().await;
    let a = folder(&app, "设计", None).await;
    let b = folder(&app, "研发", None).await;
    let move_into = |child: &str, parent: &str| {
        Request::patch(format!("{ROOT}/{child}"))
            .header("content-type", "application/json")
            .body(Body::from(
                json!({"op":"move","version":1,"parentId":parent}).to_string(),
            ))
            .unwrap()
    };
    let (left, right) = tokio::join!(app.send(move_into(&a, &b)), app.send(move_into(&b, &a)));
    let mut codes = [left.0.as_u16(), right.0.as_u16()];
    codes.sort();
    assert_eq!(codes, [204, 400]);
    assert_eq!(
        directory(&app).await["folders"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|f| f["parentId"].is_null())
            .count(),
        1
    );
}

#[tokio::test]
async fn import_with_missing_folder_does_not_leave_a_root_file() {
    let app = TestApp::new().await;
    let mut bytes=b"--dir\r\nContent-Disposition: form-data; name=\"folderId\"\r\n\r\nmissing\r\n--dir\r\nContent-Disposition: form-data; name=\"file\"; filename=\"source.docx\"\r\nContent-Type: application/octet-stream\r\n\r\n".to_vec();
    bytes.extend_from_slice(include_bytes!("../../../../fixtures/minimal.docx"));
    bytes.extend_from_slice(b"\r\n--dir--\r\n");
    let response = app
        .send(
            Request::post("/api/artifacts/import")
                .header("content-type", "multipart/form-data; boundary=dir")
                .body(Body::from(bytes))
                .unwrap(),
        )
        .await;
    assert_eq!(response.0, StatusCode::NOT_FOUND);
    assert_eq!(
        app.json(get("/api/artifacts")).await.1["artifacts"],
        json!([])
    );
}
