use super::ownership::{call, create, get};
use super::*;

async fn submit(
    app: &TestApp,
    file: &str,
    actor: &str,
    revision: u64,
    name: &str,
    payloads: Vec<Value>,
    expected: u16,
) {
    let id = file.rsplit('/').next().unwrap();
    let history = payloads[0]["action"].as_str().unwrap_or("local").to_owned();
    let commands: Vec<_> = payloads
        .into_iter()
        .enumerate()
        .map(|(i, payload)| {
            json!({
                "typeId": format!("presentation.{}", payload["type"].as_str().unwrap_or("history")),
                "commandId":format!("cmd-{i}"), "payload": payload
            })
        })
        .collect();
    // Deliberately spoof the holder as client actor. The principal must win.
    let mut request = transaction_request(
        id,
        json!({
            "protocolVersion":1,"artifactId":id,"baseRevision":revision,"transactionId":name,
            "intentId":name,"actorId":"bob","origin":history,"commands":commands
        }),
    );
    request
        .headers_mut()
        .insert("authorization", bearer(actor).parse().unwrap());
    let (status, body) = app.json(request).await;
    assert_eq!(status.as_u16(), expected, "{name}: {body}");
    if expected == 423 {
        assert_eq!(body["code"], "slide_locked");
    }
}

#[tokio::test]
async fn slide_locks_cover_commands_history_restore_and_expire_on_revocation() {
    let app = TestApp::new().await;
    let file = create(&app, "presentation").await;
    let presence = format!("{file}/presence");
    let edit = format!("{presence}/bob-tab/slide-lock");
    let other = format!("{presence}/alice-tab/slide-lock");
    let access = format!("{file}/collaborators/bob");
    let p = json!({"slideId":"a"});
    let note = |id: &str| json!({"type":"setSlideNotes","slideId":id,"notes":"新备注"});
    let pages = || {
        vec![
            json!({"type":"createSlide","index":0,"slide":{"id":"a","orderKey":"a","name":"封面"}}),
            json!({"type":"createSlide","index":1,"slide":{"id":"b","orderKey":"b","name":"正文"}}),
        ]
    };
    submit(&app, &file, "alice", 1, "seed", pages(), 200).await;
    call(&app, "bob", "PUT", &edit, p.clone(), 403).await;
    call(&app, "alice", "PUT", &access, json!({"role":"editor"}), 204).await;
    call(&app, "bob", "PUT", &edit, json!({"slideId":"unknown"}), 400).await;
    let snapshot = format!("{file}/snapshot");
    let initial = get(&app, "alice", &snapshot).await;
    for _ in 0..2 {
        call(&app, "bob", "PUT", &edit, p.clone(), 204).await;
    }
    let page = get(&app, "alice", &presence).await;
    assert_eq!(page["slideLocks"][0]["actorId"], "bob");
    assert_eq!(page["slideLocks"][0]["mine"], false);
    assert_eq!(
        get(&app, "bob", &presence).await["slideLocks"][0]["mine"],
        true
    );
    call(&app, "alice", "DELETE", &edit, Value::Null, 403).await;
    call(&app, "alice", "PUT", &other, p.clone(), 423).await;
    submit(&app, &file, "alice", 1, "seed", pages(), 200).await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "batch",
        vec![note("b"), note("a")],
        423,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "delete",
        vec![json!({"type":"deleteSlide","slideId":"a"})],
        423,
    )
    .await;
    submit(
        &app,
        &file,
        "alice",
        2,
        "undo",
        vec![json!({"action":"undo"})],
        423,
    )
    .await;
    let (status, _) = app
        .json(
            Request::post(format!("{file}/revisions/1/restore"))
                .header("authorization", bearer("alice"))
                .header("if-match", "2")
                .header("x-transaction-id", "restore-locked")
                .body(Body::empty())
                .unwrap(),
        )
        .await;
    assert_eq!(status, StatusCode::LOCKED);
    assert_eq!(get(&app, "alice", &snapshot).await, initial);
    call(&app, "alice", "PUT", &other, json!({"slideId":"b"}), 204).await;
    submit(&app, &file, "alice", 2, "other", vec![note("b")], 200).await;
    submit(&app, &file, "bob", 3, "holder", vec![note("a")], 200).await;
    submit(
        &app,
        &file,
        "alice",
        4,
        "undo2",
        vec![json!({"action":"undo"})],
        423,
    )
    .await;
    call(&app, "bob", "DELETE", &edit, Value::Null, 204).await;
    submit(
        &app,
        &file,
        "alice",
        4,
        "undo2",
        vec![json!({"action":"undo"})],
        200,
    )
    .await;
    call(&app, "bob", "PUT", &edit, p.clone(), 204).await;
    submit(
        &app,
        &file,
        "alice",
        5,
        "redo",
        vec![json!({"action":"redo"})],
        423,
    )
    .await;
    call(&app, "alice", "PUT", &access, json!({"role":"viewer"}), 204).await;
    submit(
        &app,
        &file,
        "alice",
        5,
        "redo",
        vec![json!({"action":"redo"})],
        200,
    )
    .await;
    call(&app, "alice", "PUT", &other, p, 204).await;
    let locks = get(&app, "alice", &presence).await;
    assert_eq!(locks["slideLocks"].as_array().unwrap().len(), 1);
    assert_eq!(locks["slideLocks"][0]["slideId"], "a");
}
