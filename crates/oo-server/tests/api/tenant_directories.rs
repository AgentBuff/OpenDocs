//! Distinct Core tenants can issue the same subject ID.
use super::*;

const FOLDERS: &str = "/api/artifacts/folders";
const SPACES: &str = "/api/artifacts/spaces";
const INBOX: &str = "/api/artifacts/notifications";

async fn call(
    app: &TestApp,
    tenant: &str,
    user: &str,
    method: &str,
    path: &str,
    body: Value,
    expected: u16,
) -> Value {
    let (status, bytes) = app
        .send_raw(
            Request::builder()
                .method(method)
                .uri(path)
                .header(
                    "authorization",
                    TestOidcAuthority::global().bearer_in_tenant(user, tenant),
                )
                .header("content-type", "application/json")
                .body(Body::from(body.to_string()))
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

#[tokio::test]
async fn private_directories_are_scoped_on_read_write_and_placement() {
    let app = TestApp::new().await;
    let name = json!({"name":"项目"});
    let first = call(&app, "a", "alice", "POST", FOLDERS, name.clone(), 201).await;
    let id = first["id"].as_str().unwrap();
    let path = format!("{FOLDERS}/{id}");
    let other = call(&app, "b", "alice", "GET", FOLDERS, Value::Null, 200).await;
    assert_eq!(other["folders"], json!([]));
    let second = call(&app, "b", "alice", "POST", FOLDERS, name.clone(), 201).await;
    call(&app, "b", "alice", "POST", FOLDERS, name, 400).await;
    call(
        &app,
        "b",
        "alice",
        "POST",
        FOLDERS,
        json!({"parentId":id,"name":"子目录"}),
        404,
    )
    .await;
    call(
        &app,
        "b",
        "alice",
        "PATCH",
        &path,
        json!({"op":"rename","version":1,"name":"改名"}),
        404,
    )
    .await;
    call(
        &app,
        "b",
        "alice",
        "DELETE",
        &format!("{path}?version=1"),
        Value::Null,
        404,
    )
    .await;
    call(
        &app,
        "b",
        "alice",
        "PATCH",
        &format!("{FOLDERS}/{}", second["id"].as_str().unwrap()),
        json!({"op":"move","version":1,"parentId":id}),
        404,
    )
    .await;
    call(
        &app,
        "b",
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"document","folderId":id}),
        404,
    )
    .await;
    let doc = call(
        &app,
        "b",
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"document"}),
        201,
    )
    .await;
    call(
        &app,
        "b",
        "alice",
        "PUT",
        &format!("/api/artifacts/{}/folder", doc["id"].as_str().unwrap()),
        json!({"from":null,"to":id}),
        404,
    )
    .await;
    let after = call(&app, "b", "alice", "GET", FOLDERS, Value::Null, 200).await;
    assert_eq!(after["artifacts"].as_array().unwrap().len(), 1);
    assert_eq!(after["placements"], json!([]));
    assert_eq!(
        call(&app, "a", "alice", "GET", FOLDERS, Value::Null, 200).await["folders"],
        json!([first])
    );
}

#[tokio::test]
async fn spaces_scope_members_folders_placement_and_inherited_access() {
    let app = TestApp::new().await;
    let space = call(
        &app,
        "a",
        "alice",
        "POST",
        SPACES,
        json!({"name":"团队"}),
        201,
    )
    .await;
    let id = space["id"].as_str().unwrap();
    let path = format!("{SPACES}/{id}");
    for (i, action) in [
        json!({"op":"setMember","userId":"bob","role":"editor"}),
        json!({"op":"createFolder","name":"材料"}),
    ]
    .into_iter()
    .enumerate()
    {
        call(
            &app,
            "a",
            "alice",
            "PATCH",
            &path,
            json!({"version":i+1,"action":action}),
            204,
        )
        .await;
    }
    let doc = call(
        &app,
        "a",
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"document","spaceId":id}),
        201,
    )
    .await;
    let access = format!("/api/artifacts/{}/access", doc["id"].as_str().unwrap());
    assert_eq!(
        call(&app, "a", "bob", "GET", &access, Value::Null, 200).await["role"],
        "editor"
    );
    for user in ["alice", "bob"] {
        let listing = call(&app, "b", user, "GET", SPACES, Value::Null, 200).await;
        for key in ["spaces", "members", "files", "folders"] {
            assert_eq!(listing[key], json!([]));
        }
        call(&app, "b", user, "GET", &access, Value::Null, 403).await;
        call(
            &app,
            "b",
            user,
            "PATCH",
            &path,
            json!({"version":4,"action":{"op":"rename","name":"改名"}}),
            404,
        )
        .await;
        call(
            &app,
            "b",
            user,
            "POST",
            "/api/artifacts",
            json!({"kind":"document","spaceId":id}),
            404,
        )
        .await;
    }
    let second = call(
        &app,
        "b",
        "alice",
        "POST",
        SPACES,
        json!({"name":"团队"}),
        201,
    )
    .await;
    let second_id = second["id"].as_str().unwrap();
    call(
        &app,
        "b",
        "alice",
        "PATCH",
        &format!("{SPACES}/{second_id}"),
        json!({"version":1,"action":{"op":"addFile","artifactId":doc["id"]}}),
        403,
    )
    .await;
    // A stale placement already stored by a pre-isolation build cannot create an inherited grant.
    sqlx::query("INSERT INTO artifact_space_files(space_id,artifact_id) VALUES(?,?)")
        .bind(second_id)
        .bind(doc["id"].as_str().unwrap())
        .execute(&app.pool)
        .await
        .unwrap();
    call(
        &app,
        "b",
        "alice",
        "PATCH",
        &format!("{SPACES}/{second_id}"),
        json!({"version":1,"action":{"op":"setMember","userId":"eve","role":"editor"}}),
        204,
    )
    .await;
    call(&app, "a", "eve", "GET", &access, Value::Null, 403).await;
}

#[tokio::test]
async fn ownership_and_notifications_cannot_cross_tenants_or_use_an_empty_tenant() {
    let app = TestApp::new().await;
    call(&app, " ", "alice", "GET", FOLDERS, Value::Null, 403).await;
    let doc = call(
        &app,
        "a",
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"document"}),
        201,
    )
    .await;
    let base = format!("/api/artifacts/{}", doc["id"].as_str().unwrap());
    call(
        &app,
        "a",
        "alice",
        "PUT",
        &format!("{base}/collaborators/bob"),
        json!({"role":"editor"}),
        204,
    )
    .await;
    call(
        &app,
        "b",
        "alice",
        "GET",
        &format!("{base}/ownership?userId=bob"),
        Value::Null,
        403,
    )
    .await;
    let inbox = call(&app, "a", "bob", "GET", INBOX, Value::Null, 200).await;
    let seen = json!({"ids":[inbox["items"][0]["id"]]});
    call(&app, "b", "bob", "PATCH", INBOX, seen.clone(), 204).await;
    assert_eq!(
        call(&app, "a", "bob", "GET", INBOX, Value::Null, 200).await["items"][0]["seen"],
        false
    );
    call(&app, "a", "bob", "PATCH", INBOX, seen, 204).await;
    assert_eq!(
        call(&app, "a", "bob", "GET", INBOX, Value::Null, 200).await["items"][0]["seen"],
        true
    );
}

#[tokio::test]
async fn upgrading_old_directories_retains_rows_without_guessing_tenants() {
    use sqlx::migrate::Migrator;
    let migrations = sqlx::migrate!("./migrations");
    let through = |version| {
        Migrator::with_migrations(
            migrations
                .iter()
                .filter(|m| m.version <= version)
                .cloned()
                .collect(),
        )
    };
    for version in [37, 38] {
        let pool = sqlx::sqlite::SqlitePoolOptions::new()
            .max_connections(1)
            .connect("sqlite::memory:")
            .await
            .unwrap();
        through(version).run(&pool).await.unwrap();
        sqlx::raw_sql("INSERT INTO artifacts (id,kind,title,owner_id,size,source_key,snapshot_key,created_at,updated_at)
             VALUES ('d','document','测试','alice',0,'src','snap','2026-01-01','2026-01-01');
             INSERT INTO artifact_folders (id,name,owner_id) VALUES ('f','旧目录','alice');
             INSERT INTO artifact_locations VALUES ('d','f');
             INSERT INTO artifact_spaces (id,name,owner_id) VALUES ('s','旧空间','alice');
             INSERT INTO artifact_space_members VALUES ('s','bob','editor');
             INSERT INTO artifact_space_files VALUES ('s','d',NULL);")
            .execute(&pool).await.unwrap();
        if version == 38 {
            sqlx::query("UPDATE artifacts SET tenant_id='a'")
                .execute(&pool)
                .await
                .unwrap();
        }
        through(39).run(&pool).await.unwrap();
        let row: (String,String,String) = sqlx::query_as(
            "SELECT a.tenant_id,f.tenant_id,s.tenant_id FROM artifacts a
             JOIN artifact_locations l ON l.artifact_id=a.id JOIN artifact_folders f ON f.id=l.folder_id
             JOIN artifact_space_files p ON p.artifact_id=a.id JOIN artifact_spaces s ON s.id=p.space_id"
        ).fetch_one(&pool).await.unwrap();
        assert_eq!(row.0, if version == 38 { "a" } else { "" });
        assert!(row.1.is_empty() && row.2.is_empty());
        let inherited: i64 = sqlx::query_scalar(
            "SELECT count(*) FROM artifact_effective_collaborators WHERE user_id='bob'",
        )
        .fetch_one(&pool)
        .await
        .unwrap();
        assert_eq!(inherited, 0);
        let errors: i64 = sqlx::query_scalar("SELECT count(*) FROM pragma_foreign_key_check")
            .fetch_one(&pool)
            .await
            .unwrap();
        assert_eq!(errors, 0);
    }
}

#[tokio::test]
async fn sharing_contacts_are_private_to_the_current_tenant() {
    let app = TestApp::new().await;
    for (tenant, contact) in [("a", "bob"), ("b", "carol")] {
        let doc = call(
            &app,
            tenant,
            "alice",
            "POST",
            "/api/artifacts",
            json!({"kind":"document"}),
            201,
        )
        .await;
        let path = format!("/api/artifacts/{}", doc["id"].as_str().unwrap());
        call(
            &app,
            tenant,
            "alice",
            "PUT",
            &format!("{path}/collaborators/{contact}"),
            json!({"role":"viewer"}),
            204,
        )
        .await;
        let members = call(
            &app,
            tenant,
            "alice",
            "GET",
            &format!("{path}/organization"),
            Value::Null,
            200,
        )
        .await;
        assert_eq!(members["members"].as_array().unwrap().len(), 1);
        assert_eq!(members["members"][0]["userId"], contact);
    }
}

#[tokio::test]
async fn collection_transfer_candidates_filter_the_same_owner_by_tenant() {
    let app = TestApp::new().await;
    for (tenant, form) in [("a", "internal"), ("b", "other")] {
        let book = call(
            &app,
            tenant,
            "alice",
            "POST",
            "/api/artifacts",
            json!({"kind":"spreadsheet","title":form}),
            201,
        )
        .await;
        sqlx::query("INSERT INTO spreadsheet_collections(id,artifact_id,sheet_id,version,access_json) VALUES (?,?,'sheet1',1,'{}')")
            .bind(form).bind(book["id"].as_str().unwrap()).execute(&app.pool).await.unwrap();
    }
    let target = call(
        &app,
        "a",
        "alice",
        "POST",
        "/api/artifacts",
        json!({"kind":"spreadsheet"}),
        201,
    )
    .await;
    let path = format!(
        "/api/artifacts/{}/collection",
        target["id"].as_str().unwrap()
    );
    let results = call(&app, "a", "alice", "GET", &path, Value::Null, 200).await;
    let sources = results["sources"].as_array().unwrap();
    assert_eq!(sources.len(), 1);
    assert_eq!(sources[0]["id"], "internal");
}
