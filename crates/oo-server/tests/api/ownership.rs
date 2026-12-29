use super::*;
pub(super) async fn call(
    app: &TestApp,
    user: &str,
    method: &str,
    url: &str,
    body: Value,
    status: u16,
) -> Value {
    let mut req = Request::builder()
        .method(method)
        .uri(url)
        .header("authorization", bearer(user))
        .header("content-type", "application/json");
    if method == "PUT" && url.ends_with("/ownership") {
        req = req
            .header(
                "x-transaction-id",
                format!("transfer-{}", body["generation"]),
            )
            .header("if-match", body["revision"].to_string());
    }
    let resp = app
        .router
        .clone()
        .oneshot(req.body(Body::from(body.to_string())).unwrap())
        .await
        .unwrap();
    if url.contains("ownership?") && status == 200 {
        assert_eq!(resp.headers()["cache-control"], "private, no-store")
    }
    let actual = resp.status().as_u16();
    let bytes = resp.into_body().collect().await.unwrap().to_bytes();
    assert_eq!(
        actual,
        status,
        "{user} {method} {url}: {}",
        String::from_utf8_lossy(&bytes)
    );
    serde_json::from_slice(&bytes).unwrap_or_default()
}
pub(super) async fn create(app: &TestApp, kind: &str) -> String {
    let meta = call(
        app,
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":kind,"title":"设计提案"}),
        201,
    )
    .await;
    let file = format!("/api/artifacts/{}", meta["id"].as_str().unwrap());
    for peer in ["bob", "chris"] {
        call(
            app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/{peer}"),
            json!({"role":"viewer"}),
            204,
        )
        .await;
    }
    file
}
pub(super) async fn get(app: &TestApp, who: &str, path: &str) -> Value {
    call(app, who, "GET", path, Value::Null, 200).await
}
async fn plan(app: &TestApp, file: &str, owner: &str, peer: &str) -> Value {
    get(app, owner, &format!("{file}/ownership?userId={peer}")).await
}
#[tokio::test]
async fn all_kinds_transfer_only_metadata_and_replay_without_duplicate_notices() {
    for kind in [
        "document",
        "spreadsheet",
        "mindmap",
        "presentation",
        "whiteboard",
    ] {
        let app = TestApp::new().await;
        let file = create(&app, kind).await;
        let url = format!("{file}/ownership");
        let snapshot = format!("{file}/snapshot");
        let before = get(&app, "alice", &snapshot).await;
        let first = plan(&app, &file, "alice", "bob").await;
        assert_eq!(first["generation"], 0);
        let other = plan(&app, &file, "alice", "chris").await;
        call(
            &app,
            "chris",
            "GET",
            &format!("{url}?userId=bob"),
            Value::Null,
            403,
        )
        .await;
        call(
            &app,
            "alice",
            "GET",
            &format!("{url}?userId=unknown"),
            Value::Null,
            400,
        )
        .await;
        call(
            &app,
            "alice",
            "GET",
            &format!("{url}?userId=alice"),
            Value::Null,
            400,
        )
        .await;
        call(&app, "bob", "PUT", &url, first.clone(), 403).await;
        for _ in 0..2 {
            call(&app, "alice", "PUT", &url, first.clone(), 204).await;
        }
        call(&app, "alice", "PUT", &url, other, 409).await;
        assert_eq!(get(&app, "bob", &snapshot).await, before);
        assert_eq!(get(&app, "bob", &file).await["ownerId"], "bob");
        call(&app, "alice", "PATCH", &file, json!({"title":"改名"}), 403).await;
        call(&app, "alice", "DELETE", &file, Value::Null, 403).await;
        call(
            &app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/guest"),
            json!({"role":"editor"}),
            403,
        )
        .await;
        assert_eq!(
            get(&app, "alice", &format!("{file}/access")).await["role"],
            "editor"
        );
        assert_eq!(
            get(&app, "chris", &format!("{file}/access")).await["role"],
            "viewer"
        );
        let revisions = get(&app, "bob", &format!("{file}/revisions")).await;
        assert_eq!(revisions[0]["authorId"], "alice");
        assert_eq!(revisions[0]["canRestore"], true);
        let inbox = get(&app, "bob", "/api/artifacts/notifications").await;
        assert_eq!(inbox["items"].as_array().unwrap().len(), 1);
        assert_eq!(inbox["items"][0]["event"], "ownership");
        assert_eq!(inbox["items"][0]["actor"], "alice");
        assert_eq!(
            get(&app, "chris", "/api/artifacts/notifications").await["items"][0]["actor"],
            "alice"
        );
        let back = plan(&app, &file, "bob", "alice").await;
        call(&app, "bob", "PUT", &url, back, 204).await;
        call(&app, "alice", "PUT", &url, first, 204).await;
        assert_eq!(get(&app, "alice", &file).await["version"], 1);
        assert_eq!(plan(&app, &file, "alice", "bob").await["generation"], 2);
        assert_eq!(get(&app, "alice", &snapshot).await, before);
    }
}

#[tokio::test]
async fn spaces_and_private_placement_are_atomic_with_an_ownership_change() {
    let app = TestApp::new().await;
    let file = create(&app, "document").await;
    let id = file.rsplit('/').next().unwrap();
    let url = format!("{file}/ownership");
    let stale = plan(&app, &file, "alice", "bob").await;
    sqlx::query(
        "INSERT INTO artifact_folders(id,name,owner_id,tenant_id) VALUES('f','个人','alice',?)",
    )
    .bind(common::DEFAULT_TEST_TENANT)
    .execute(&app.pool)
    .await
    .unwrap();
    sqlx::query("INSERT INTO artifact_spaces(id,name,owner_id,tenant_id) VALUES('s1','共用','alice',?1),('s2','本人','alice',?1)")
        .bind(common::DEFAULT_TEST_TENANT)
        .execute(&app.pool).await.unwrap();
    sqlx::query("INSERT INTO artifact_space_members VALUES('s1','bob','viewer')")
        .execute(&app.pool)
        .await
        .unwrap();
    sqlx::query("INSERT INTO artifact_locations VALUES(?,'f')")
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    sqlx::query("UPDATE artifacts SET starred=1 WHERE id=?")
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    sqlx::query("INSERT INTO artifact_space_files SELECT id,?,NULL FROM artifact_spaces")
        .bind(id)
        .execute(&app.pool)
        .await
        .unwrap();
    call(&app, "alice", "PUT", &url, stale, 409).await;
    let now = plan(&app, &file, "alice", "bob").await;
    assert_eq!(now["spaces"][0]["retained"], true);
    assert_eq!(now["spaces"][1]["retained"], false);
    // Abort the last operation to test rollback of every earlier change.
    sqlx::query("CREATE TRIGGER fail_notice BEFORE INSERT ON artifact_notifications WHEN NEW.recipient='bob'
        BEGIN SELECT RAISE(ABORT,'test'); END").execute(&app.pool).await.unwrap();
    call(&app, "alice", "PUT", &url, now.clone(), 500).await;
    assert_eq!(get(&app, "alice", &file).await["starred"], true);
    assert_eq!(
        get(&app, "alice", "/api/artifacts/folders").await["placements"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    assert_eq!(plan(&app, &file, "alice", "bob").await, now);
    sqlx::query("DROP TRIGGER fail_notice")
        .execute(&app.pool)
        .await
        .unwrap();
    call(&app, "alice", "PUT", &url, now, 204).await;
    let listing = get(&app, "bob", "/api/artifacts/folders").await;
    assert_eq!(listing["artifacts"][0]["starred"], false);
    assert_eq!(listing["placements"], json!([]));
    let old = get(&app, "alice", "/api/artifacts/folders").await;
    assert_eq!(old["artifacts"], json!([]));
    assert_eq!(old["folders"][0]["name"], "个人");
    let spaces = get(&app, "alice", "/api/artifacts/spaces").await;
    assert_eq!(spaces["files"].as_array().unwrap().len(), 1);
    assert_eq!(spaces["files"][0]["spaceId"], "s1");
    assert_eq!(spaces["files"][0]["ownerId"], "bob");
    assert!(spaces["spaces"]
        .as_array()
        .unwrap()
        .iter()
        .all(|s| s["version"] == 2));
}

#[tokio::test]
async fn protected_sheet_drops_only_new_owners_exceptions_and_respects_organizations() {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let entry = |id: &str, org: &str| {
        json!({"userId":id,"displayName":id,"organizationId":org,
        "organizationName":org,"departmentId":"d","departmentName":"部门"})
    };
    let rows = json!([
        entry("alice", "aa"),
        entry("bob", "aa"),
        entry("chris", "bb")
    ]);
    oo_server::organization::configure(&app.pool, Some(rows.to_string().as_bytes()))
        .await
        .unwrap();
    call(
        &app,
        "alice",
        "GET",
        &format!("{file}/ownership?userId=chris"),
        Value::Null,
        400,
    )
    .await;
    let url = format!("{file}/ownership");
    let policy = format!("{file}/spreadsheet-protections");
    let first = plan(&app, &file, "alice", "bob").await;
    call(&app,"alice","PUT",&policy,json!({"expectedRevision":1,"expectedVersion":0,"rules":[{
        "sheetId":"sheet-1","range":null,"defaultAccess":"hidden","members":{"bob":"view","chris":"view"}}]}),200).await;
    call(&app, "alice", "PUT", &url, first, 409).await;
    let second = plan(&app, &file, "alice", "bob").await;
    assert_eq!(second["spreadsheetProtected"], true);
    call(&app, "alice", "PUT", &url, second, 204).await;
    let rules = get(&app, "bob", &policy).await;
    assert_eq!(rules["version"], 2);
    assert_eq!(rules["rules"][0]["members"], json!({"chris":"view"}));
    assert_eq!(rules["rules"][0]["defaultAccess"], "hidden");
    assert_eq!(
        get(&app, "alice", &policy).await["rules"][0]["members"],
        json!({})
    );
}

#[tokio::test]
async fn external_transfer_needs_current_independent_approval_and_retires_scope_grants() {
    let app = TestApp::new().await;
    let file = create(&app, "document").await;
    let rows = |approver: bool| {
        ["alice", "bob", "chris", "dora"]
            .into_iter()
            .map(|id| {
                let org = if id == "chris" { "other" } else { "source" };
                json!({"userId":id,"displayName":id,"organizationId":org,"organizationName":org,
        "departmentId":"design","departmentName":"设计","transferApprover":id=="bob" && approver})
            })
            .collect::<Vec<_>>()
    };
    let sync = |approve| serde_json::to_vec(&rows(approve)).unwrap();
    oo_server::organization::configure(&app.pool, Some(&sync(true)))
        .await
        .unwrap();
    call(
        &app,
        "alice",
        "PUT",
        &format!("{file}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    call(
        &app,
        "alice",
        "PUT",
        &format!("{file}/organization"),
        json!({"organizationId":"source","departmentId":"","expectedRole":"none","role":"editor"}),
        204,
    )
    .await;
    let transfer = format!("{file}/ownership");
    let approval = format!("{transfer}/approval");
    let draft = plan(&app, &file, "alice", "chris").await;
    call(&app, "alice", "PUT", &transfer, draft.clone(), 403).await;
    let mut forged = draft.clone();
    forged["external"]["approved"] = json!(true);
    call(&app, "alice", "PUT", &transfer, forged, 409).await;
    call(&app, "alice", "POST", &approval, draft.clone(), 204).await;
    let pending = get(&app, "bob", &approval).await;
    let mut decision = json!({"requestId":pending["requestId"],"approve":false});
    for who in ["alice", "chris", "dora"] {
        assert!(get(&app, who, &approval).await.is_null());
        call(&app, who, "PUT", &approval, decision.clone(), 403).await;
    }
    call(&app, "bob", "PUT", &approval, decision.clone(), 204).await;
    call(&app, "alice", "POST", &approval, draft.clone(), 204).await;
    decision["approve"] = json!(true);
    call(&app, "bob", "PUT", &approval, decision.clone(), 409).await;
    decision["requestId"] = get(&app, "bob", &approval).await["requestId"].clone();
    call(&app, "bob", "PUT", &approval, decision, 204).await;
    let approved = plan(&app, &file, "alice", "chris").await;
    assert_eq!(approved["external"]["approved"], true);
    oo_server::organization::configure(&app.pool, Some(&sync(false)))
        .await
        .unwrap();
    call(&app, "alice", "PUT", &transfer, approved, 400).await;
    oo_server::organization::configure(&app.pool, Some(&sync(true)))
        .await
        .unwrap();
    assert!(get(&app, "bob", &approval).await.is_null());
    assert_eq!(
        plan(&app, &file, "alice", "chris").await["external"]["approved"],
        false
    );
    call(&app, "alice", "POST", &approval, draft, 204).await;
    let pending = get(&app, "bob", &approval).await;
    call(
        &app,
        "bob",
        "PUT",
        &approval,
        json!({"requestId":pending["requestId"],"approve":true}),
        204,
    )
    .await;
    let approved = plan(&app, &file, "alice", "chris").await;
    call(&app, "alice", "PUT", &transfer, approved, 204).await;
    assert_eq!(
        get(&app, "chris", &format!("{file}/access")).await["role"],
        "owner"
    );
    call(
        &app,
        "dora",
        "GET",
        &format!("{file}/snapshot"),
        Value::Null,
        403,
    )
    .await;
    call(
        &app,
        "alice",
        "GET",
        &format!("{file}/organization"),
        Value::Null,
        403,
    )
    .await;
    assert_eq!(
        get(&app, "alice", &format!("{file}/access")).await["role"],
        "editor"
    );
}
