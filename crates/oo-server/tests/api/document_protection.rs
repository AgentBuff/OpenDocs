use super::*;

const OWNER: &str = "dev-user";
const PASSWORD: &str = "测试密码-2026";

fn policy(id: &str, user: &str, rev: i64, ver: i64, mode: &str, password: &str) -> Request<Body> {
    Request::put(format!("/api/artifacts/{id}/document-protection"))
        .header("authorization", bearer(user))
        .header("content-type", "application/json")
        .body(Body::from(
            json!({"mode":mode,"expectedVersion":ver,"expectedRevision":rev,"password":password})
                .to_string(),
        ))
        .unwrap()
}

fn commit(id: &str, user: &str, rev: i64, tx: &str, commands: Vec<Value>) -> Request<Body> {
    let mut request = transaction_request(
        id,
        json!({
            "protocolVersion":1,"artifactId":id,"actorId":user,"baseRevision":rev,
            "transactionId":tx,"intentId":tx,"origin":"local","commands":commands,
        }),
    );
    request
        .headers_mut()
        .insert("authorization", bearer(user).parse().unwrap());
    request
}

fn control(raw: Value) -> Value {
    json!({"commandId":"field","typeId":"document.setExtensionData","payload":{
        "type":"setExtensionData","blockId":"prompt","data":{"typeId":"oo.control","raw":raw}
    }})
}

async fn grant(app: &TestApp, id: &str, user: &str, role: &str) {
    let req = Request::put(format!("/api/artifacts/{id}/collaborators/{user}"))
        .header("content-type", "application/json")
        .body(Body::from(json!({"role":role}).to_string()))
        .unwrap();
    assert_eq!(app.send(req).await.0, StatusCode::NO_CONTENT);
}

#[tokio::test]
async fn only_owner_can_change_policy_with_matching_version_revision_and_password() {
    let app = TestApp::new().await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    let base = format!("/api/artifacts/{id}");
    let path = format!("{base}/document-protection");
    grant(&app, id, "editor", "editor").await;
    let snapshot = app.json(get(&format!("{base}/snapshot"))).await.1;
    assert_eq!(
        app.json(get(&path)).await.1,
        json!({"version":0,"mode":"off"})
    );
    let locked =
        |user, revision, version| policy(id, user, revision, version, "readOnly", PASSWORD);
    assert_eq!(
        app.send(locked("editor", 1, 0)).await.0,
        StatusCode::FORBIDDEN
    );
    assert_eq!(app.send(locked(OWNER, 9, 0)).await.0, StatusCode::CONFLICT);
    assert_eq!(
        app.send(policy(id, OWNER, 1, 0, "readOnly", "  ")).await.0,
        StatusCode::BAD_REQUEST
    );
    assert_eq!(
        app.send(policy(id, OWNER, 1, 0, "controlsOnly", PASSWORD))
            .await
            .0,
        StatusCode::BAD_REQUEST
    );
    let (one, two) = tokio::join!(app.json(locked(OWNER, 1, 0)), app.json(locked(OWNER, 1, 0)));
    let (ok, stale) = if one.0 == StatusCode::OK {
        (one, two)
    } else {
        (two, one)
    };
    assert_eq!(ok.0, StatusCode::OK, "{}", ok.1);
    assert_eq!(ok.1, json!({"version":1,"mode":"readOnly"}));
    assert_eq!(stale.0, StatusCode::CONFLICT);
    let hash: String =
        sqlx::query_scalar("SELECT password_hash FROM document_protection WHERE artifact_id=?")
            .bind(id)
            .fetch_one(&app.pool)
            .await
            .unwrap();
    assert!(hash.starts_with("$argon2id$") && !hash.contains(PASSWORD));
    let command = json!({"commandId":"cmd","typeId":"document.replaceBlockText","payload":{
        "type":"replaceBlockText","blockId":snapshot["artifact"]["payload"]["data"]["root"][0],
        "content":{"text":"changed","runs":[]}}});
    for principal in [OWNER, "editor"] {
        let (status, result) = app
            .json(commit(id, principal, 1, "blocked", vec![command.clone()]))
            .await;
        assert_eq!(status, StatusCode::FORBIDDEN, "{result}");
        assert_eq!(result["code"], "document_protected");
    }
    assert_eq!(
        app.send(policy(id, "editor", 1, 1, "off", PASSWORD))
            .await
            .0,
        StatusCode::FORBIDDEN
    );
    assert_eq!(
        app.send(policy(id, OWNER, 1, 1, "off", "bad")).await.0,
        StatusCode::BAD_REQUEST
    );
    assert_eq!(
        app.send(locked(OWNER, 1, 1)).await.0,
        StatusCode::BAD_REQUEST
    );
    assert_eq!(app.json(get(&path)).await.1, ok.1);
    assert_eq!(app.json(get(&format!("{base}/snapshot"))).await.1, snapshot);
    assert_eq!(
        app.json(policy(id, OWNER, 1, 1, "off", PASSWORD)).await.1,
        json!({"mode":"off","version":2})
    );
    assert_eq!(app.send(locked(OWNER, 1, 0)).await.0, StatusCode::CONFLICT);
    assert_eq!(
        app.send(commit(id, "editor", 1, "blocked", vec![command]))
            .await
            .0,
        StatusCode::OK
    );
}

#[tokio::test]
async fn form_mode_only_allows_existing_prompt_values_and_preserves_atomicity() {
    let app = TestApp::new().await;
    let (_, meta) = app.upload_fixture("minimal.docx").await;
    let id = meta["id"].as_str().unwrap();
    grant(&app, id, "writer", "editor").await;
    grant(&app, id, "reader", "viewer").await;
    let raw =
        json!({"controlKind":"prompt","label":"名称","value":"","options":[],"source":{"x":4}});
    let insert = |name: &str, kind: &str| {
        let mut config = raw.clone();
        config["controlKind"] = json!(kind);
        json!({"commandId":name,"typeId":"document.insertBlock","payload":{
            "type":"insertBlock","parentId":null,"index":1,"block":{
                "id":name,"kind":{"type":"extension","typeId":"oo.control"},
                "presentation":{"align":"left"},"children":[],"content":null,
                "data":{"type":"extension","data":{"typeId":"oo.control","raw":config}}
            }
        }})
    };
    let setup = || {
        commit(
            id,
            OWNER,
            1,
            "setup",
            vec![insert("prompt", "prompt"), insert("choice", "status")],
        )
    };
    let (status, result) = app.json(setup()).await;
    assert_eq!(status, StatusCode::OK, "{result}");
    let (status, result) = app
        .json(policy(id, OWNER, 2, 0, "controlsOnly", PASSWORD))
        .await;
    assert_eq!(status, StatusCode::OK, "{result}");
    assert_eq!(app.send(setup()).await.0, StatusCode::OK);
    let mut content = raw.clone();
    content["value"] = json!("保存 🙂");
    content["promptRunsV1"] = json!([
        {"start":0,"end":2,"style":{"bold":true,"fontFamily":"宋体"}},
        {"start":2,"end":4,"style":{"italic":true,"fontFamily":"Arial"}}
    ]);
    let valid = control(content.clone());
    let mut invalid_run = content.clone();
    invalid_run["promptRunsV1"][1]["end"] = json!(5);
    let mut injected = content.clone();
    injected["promptRunsV1"][0]["style"]["link"] = json!({"url":"https://example.org"});
    let mut extra = content.clone();
    extra["unknownKey"] = json!(true);
    let mut wrong_field = valid.clone();
    wrong_field["payload"]["blockId"] = json!("choice");
    let mut forged = content.clone();
    forged["label"] = json!("新标签");
    let mut missing = content.clone();
    missing.as_object_mut().unwrap().remove("source");
    let mut invalid_value = content.clone();
    invalid_value["value"] = json!({"text":"nested"});
    let before = app
        .json(get(&format!("/api/artifacts/{id}/snapshot")))
        .await
        .1;
    for cmds in [
        vec![wrong_field],
        vec![control(forged)],
        vec![control(missing)],
        vec![control(invalid_value)],
        vec![control(invalid_run)],
        vec![control(injected)],
        vec![control(extra)],
        vec![valid.clone(), insert("new", "prompt")],
    ] {
        let (code, error) = app.json(commit(id, "writer", 2, "invalid", cmds)).await;
        assert_eq!(code, StatusCode::FORBIDDEN, "{error}");
        assert_eq!(error["code"], "document_protected");
    }
    assert_eq!(
        app.send(commit(id, "reader", 2, "view", vec![valid.clone()]))
            .await
            .0,
        StatusCode::FORBIDDEN
    );
    assert_eq!(
        app.json(get(&format!("/api/artifacts/{id}/snapshot")))
            .await
            .1,
        before
    );
    let (code, updated) = app.json(commit(id, "writer", 2, "fill", vec![valid])).await;
    assert_eq!(code, StatusCode::OK, "{updated}");
    assert_eq!(updated["revision"], 3);
    for action in ["undo", "redo"] {
        let body = json!({"protocolVersion":1,"artifactId":id,"baseRevision":3,"origin":action,
            "transactionId":action,"intentId":action,"actorId":OWNER,
            "commands":[{"commandId":"history","typeId":"document.history","payload":{"action":action}}]});
        assert_eq!(
            app.send(transaction_request(id, body)).await.0,
            StatusCode::FORBIDDEN
        );
    }
    let restore = Request::post(format!("/api/artifacts/{id}/revisions/1/restore"))
        .header("if-match", "3")
        .header("x-transaction-id", "restore-form")
        .body(Body::empty())
        .unwrap();
    let (code, error) = app.json(restore).await;
    assert_eq!(code, StatusCode::FORBIDDEN, "{error}");
    let after = app
        .json(get(&format!("/api/artifacts/{id}/snapshot")))
        .await
        .1;
    assert_eq!(after["artifact"]["revision"], 3);
    let prompt = after["artifact"]["payload"]["data"]["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .find(|b| b["id"] == "prompt")
        .unwrap();
    assert_eq!(prompt["data"]["data"]["raw"], content);
    assert_eq!(
        app.send(policy(id, OWNER, 2, 1, "off", PASSWORD)).await.0,
        StatusCode::CONFLICT
    );
    assert_eq!(
        app.send(policy(id, OWNER, 3, 1, "off", PASSWORD)).await.0,
        StatusCode::OK
    );
}
