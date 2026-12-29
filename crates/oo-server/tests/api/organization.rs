use super::*;
use oo_server::organization::configure;

async fn call(
    app: &TestApp,
    user: &str,
    method: &str,
    url: &str,
    data: Value,
    status: u16,
) -> Value {
    let response = app
        .router
        .clone()
        .oneshot(
            Request::builder()
                .uri(url)
                .method(method)
                .header("content-type", "application/json")
                .header("authorization", bearer(user))
                .body(Body::from(data.to_string()))
                .unwrap(),
        )
        .await
        .unwrap();
    if url.ends_with("/organization") && method == "GET" && status == 200 {
        assert_eq!(response.headers()["cache-control"], "private, no-store");
    }
    let actual = response.status().as_u16();
    let body = response.into_body().collect().await.unwrap().to_bytes();
    assert_eq!(
        actual,
        status,
        "{method} {url} {}",
        String::from_utf8_lossy(&body)
    );
    serde_json::from_slice(&body).unwrap_or_default()
}
fn entry(id: &str, org: &str, department: &str) -> Value {
    json!({"userId":id,"displayName":format!("姓名-{id}"),"organizationId":org,"organizationName":org,
        "departmentId":department,"departmentName":department})
}
async fn sync(app: &TestApp, rows: &[Value]) -> Result<(), oo_server::error::AppError> {
    configure(&app.pool, Some(&serde_json::to_vec(rows).unwrap())).await
}
fn grant(dept: &str, expected: &str, role: &str) -> Value {
    json!({"organizationId":"org","departmentId":dept,"expectedRole":expected,"role":role})
}
async fn create(app: &TestApp, kind: &str) -> String {
    let meta = call(
        app,
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":kind,"title":"团队文件"}),
        201,
    )
    .await;
    format!("/api/artifacts/{}", meta["id"].as_str().unwrap())
}
async fn access(app: &TestApp, url: &str, user: &str, role: &str) {
    let result = call(
        app,
        user,
        "GET",
        &format!("{url}/access"),
        Value::Null,
        if role == "none" { 403 } else { 200 },
    )
    .await;
    if role != "none" {
        assert_eq!(result["role"], role)
    }
}

#[tokio::test]
async fn organization_grants_are_scoped_and_merge_without_changing_revisions() {
    let app = TestApp::new().await;
    let rows = [
        entry("alice", "org", "hr"),
        entry("bob", "org", "design"),
        entry("carol", "org", "hr"),
        entry("eve", "other", "design"),
    ];
    sync(&app, &rows).await.unwrap();
    for kind in [
        "document",
        "spreadsheet",
        "mindmap",
        "presentation",
        "whiteboard",
    ] {
        let file = create(&app, kind).await;
        let url = format!("{file}/organization");
        let roster = call(&app, "alice", "GET", &url, Value::Null, 200).await;
        assert_eq!(roster["members"].as_array().unwrap().len(), 2);
        assert!(!roster.to_string().contains("eve"));
        let change = grant("design", "none", "editor");
        call(&app, "alice", "PUT", &url, change.clone(), 204).await;
        call(&app, "alice", "PUT", &url, change.clone(), 409).await;
        call(
            &app,
            "alice",
            "PUT",
            &url,
            grant("missing", "none", "viewer"),
            403,
        )
        .await;
        let mut foreign = change.clone();
        foreign["organizationId"] = json!("other");
        call(&app, "alice", "PUT", &url, foreign, 403).await;
        call(&app, "alice", "PUT", &url, grant("", "none", "owner"), 400).await;
        access(&app, &file, "carol", "none").await;
        call(&app, "alice", "PUT", &url, grant("", "none", "viewer"), 204).await;
        for user in ["bob", "carol", "eve"] {
            call(&app, user, "GET", &url, Value::Null, 403).await;
            call(&app, user, "PUT", &url, grant("", "viewer", "editor"), 403).await;
        }
        access(&app, &file, "alice", "owner").await;
        access(&app, &file, "bob", "editor").await;
        access(&app, &file, "carol", "viewer").await;
        access(&app, &file, "eve", "none").await;
        call(
            &app,
            "alice",
            "PUT",
            &url,
            grant("design", "editor", "none"),
            204,
        )
        .await;
        access(&app, &file, "bob", "viewer").await;
        call(
            &app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/bob"),
            json!({"role":"editor"}),
            204,
        )
        .await;
        call(&app, "alice", "PUT", &url, grant("", "viewer", "none"), 204).await;
        access(&app, &file, "bob", "editor").await;
        access(&app, &file, "carol", "none").await;
        assert_eq!(
            call(&app, "alice", "GET", &file, Value::Null, 200).await["version"],
            1
        );
    }
}
#[tokio::test]
async fn roster_replacement_is_atomic_and_retires_deleted_scopes() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let url = format!("{file}/organization");
    let alice = entry("alice", "org", "hr");
    let bob = entry("bob", "org", "design");
    sync(&app, &[alice.clone(), bob.clone()]).await.unwrap();
    call(
        &app,
        "alice",
        "PUT",
        &url,
        grant("design", "none", "editor"),
        204,
    )
    .await;
    assert!(sync(&app, &[alice.clone(), alice.clone()]).await.is_err());
    assert!(configure(&app.pool, None).await.is_err());
    access(&app, &file, "bob", "editor").await;
    sync(
        &app,
        &[
            alice.clone(),
            entry("bob", "org", "hr"),
            entry("carol", "org", "design"),
        ],
    )
    .await
    .unwrap();
    access(&app, &file, "bob", "none").await;
    access(&app, &file, "carol", "editor").await;
    sync(&app, std::slice::from_ref(&alice)).await.unwrap();
    sync(&app, &[alice, bob]).await.unwrap();
    access(&app, &file, "bob", "none").await;
    call(&app, "alice", "PUT", &url, grant("", "none", "viewer"), 204).await;
    sync(
        &app,
        &[entry("alice", "other", "hr"), entry("bob", "org", "design")],
    )
    .await
    .unwrap();
    access(&app, &file, "bob", "none").await;
    configure(&app.pool, None).await.unwrap();
}
#[tokio::test]
async fn without_a_directory_only_the_owners_explicit_contacts_are_listed() {
    let app = TestApp::new().await;
    configure(&app.pool, None).await.unwrap();
    let file = create(&app, "document").await;
    let second = create(&app, "document").await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{file}/collaborators/bob"),
        json!({"role":"viewer"}),
        204,
    )
    .await;
    let url = format!("{second}/organization");
    let result = call(&app, "alice", "GET", &url, Value::Null, 200).await;
    assert_eq!(
        result,
        json!({"organization":null,"departments":[],"members":[{"userId":"bob","displayName":"bob","departmentId":null}]})
    );
    call(&app, "alice", "PUT", &url, grant("", "none", "editor"), 403).await;
    access(&app, &second, "bob", "none").await;
}

#[tokio::test]
async fn organization_grant_waits_for_an_independent_database_writer() {
    // In-memory SQLite shared-cache locking differs from the file-backed service.
    let app = TestApp::with_database(true).await;
    sync(
        &app,
        &[entry("alice", "org", "hr"), entry("bob", "org", "design")],
    )
    .await
    .unwrap();
    let file = create(&app, "document").await;
    let url = format!("{file}/organization");
    let writer = app.pool.begin_with("BEGIN IMMEDIATE").await.unwrap();
    let release = async {
        tokio::time::sleep(std::time::Duration::from_millis(150)).await;
        writer.commit().await.unwrap();
    };
    tokio::join!(
        release,
        call(
            &app,
            "alice",
            "PUT",
            &url,
            grant("design", "none", "editor"),
            204
        )
    );
    access(&app, &file, "bob", "editor").await;
    app.pool.close().await;
}

#[tokio::test]
async fn parent_grants_follow_moves_and_reject_ambiguous_rosters() {
    let app = TestApp::new().await;
    let mut rows = [
        entry("alice", "org", "hr"),
        entry("bob", "org", "design"),
        entry("eve", "other", "design"),
        entry("chris", "org", "qa"),
    ];
    for row in &mut rows[1..] {
        row["ancestors"] = json!([{"id":"division","name":"研发中心"},{"id":"team","name":"一部"}]);
    }
    sync(&app, &rows).await.unwrap();
    let file = create(&app, "document").await;
    let url = format!("{file}/organization");
    let listing = call(&app, "alice", "GET", &url, Value::Null, 200).await;
    assert!(listing["departments"]
        .as_array()
        .unwrap()
        .iter()
        .any(|d| d["id"] == "team" && d["parentId"] == "division"));
    call(
        &app,
        "alice",
        "PUT",
        &url,
        grant("division", "none", "viewer"),
        204,
    )
    .await;
    access(&app, &file, "bob", "viewer").await;
    access(&app, &file, "eve", "none").await;
    let mut invalid = rows.clone();
    invalid[1]["ancestors"] = json!([{"id":"team","name":"一部"}]);
    assert!(sync(&app, &invalid).await.is_err());
    invalid[1]["ancestors"] = json!([{"id":"design","name":"design"}]);
    assert!(sync(&app, &invalid).await.is_err());
    access(&app, &file, "bob", "viewer").await;
    rows[1] = entry("bob", "org", "hr");
    sync(&app, &rows).await.unwrap();
    access(&app, &file, "bob", "none").await;
    access(&app, &file, "chris", "viewer").await;
}
