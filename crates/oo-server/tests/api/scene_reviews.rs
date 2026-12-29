use super::ownership::{call, create, get};
use super::*;

async fn transact(app: &TestApp, file: &str, kind: &str, revision: u64, commands: Vec<Value>) {
    let id = file.rsplit('/').next().unwrap();
    let undo = commands[0]["action"] == "undo";
    let commands:Vec<_>=commands.into_iter().enumerate().map(|(i,cmd)|json!({
        "commandId":format!("cmd-{i}"),"typeId":format!("{kind}.{}",cmd["type"].as_str().unwrap_or("history")),"payload":cmd
    })).collect();
    let mut request = transaction_request(
        id,
        json!({"protocolVersion":1,"artifactId":id,"actorId":"alice","transactionId":format!("scene-{revision}"),"intentId":format!("intent-{revision}"),
    "baseRevision":revision,"origin":if undo {"undo"} else {"local"},"commands":commands}),
    );
    request
        .headers_mut()
        .insert("authorization", bearer("alice").parse().unwrap());
    let (status, body) = app.json(request).await;
    assert_eq!(status, StatusCode::OK, "{body}");
}

#[tokio::test]
async fn discussions_follow_object_identity_and_do_not_change_the_snapshot() {
    let title_node = json!({
        "id": "title-1",
        "parentId": null,
        "orderKey": "a",
        "name": "主标题",
        "altText": null,
        "layoutPlaceholderId": null,
        "transform": { "x": 900000, "y": 1800000, "width": 10000000, "height": 1200000, "rotation": 0 },
        "visible": true,
        "locked": false,
        "opacity": 1,
        "kind": {
            "type": "text",
            "data": {
                "frame": {
                    "body": {
                        "text": "2026 产品发布路演",
                        "runs": [],
                        "paragraphs": [{ "start": 0, "end": 11, "alignment": "center", "list": null, "indentLevel": 0 }]
                    },
                    "verticalAlign": "middle",
                    "padding": { "top": 48000, "right": 48000, "bottom": 48000, "left": 48000 },
                    "autoFit": "shrinkText"
                }
            }
        }
    });

    for kind in ["presentation", "mindmap"] {
        let app = TestApp::new().await;
        let file = create(&app, kind).await;
        let ppt = kind == "presentation";
        let (commands, anchor, invalid, remove) = if ppt {
            (
                vec![
                    json!({"type":"createSlide","index":0,"slide":{"id":"slide-1","orderKey":"a","name":"标题"}}),
                    json!({"type":"insertNode","slideId":"slide-1","index":0,"node":title_node}),
                    json!({"type":"createSlide","index":1,"slide":{"id":"slide-2","orderKey":"b","name":"标题"}}),
                ],
                json!({"version":1,"revision":2,"slideId":"slide-1","objectId":"title-1"}),
                json!({"version":1,"revision":2,"slideId":"slide-2","objectId":"title-1"}),
                json!({"type":"deleteNode","slideId":"slide-1","nodeId":"title-1"}),
            )
        } else {
            (
                vec![
                    json!({"type":"addNode","nodeId":"root","parentId":null,"index":0,"attrs":{},"content":{"text":"计划","runs":[]}}),
                    json!({"type":"addNode","nodeId":"child","parentId":"root","index":0,"attrs":{},"content":{"text":"预算","runs":[]}}),
                ],
                json!({"version":1,"revision":2,"topicId":"child"}),
                json!({"version":1,"revision":2,"topicId":"missing"}),
                json!({"type":"deleteNode","nodeId":"child"}),
            )
        };
        transact(&app, &file, kind, 1, commands).await;
        let snap = format!("{file}/snapshot");
        let before = get(&app, "alice", &snap).await;
        let sec = format!("{file}/security");
        let comments = format!("{file}/reviews");
        let thread = format!("{comments}/thread");
        let replies = format!("{thread}/messages");
        let make = |anchor: Value| json!({"anchor":anchor,"threadId":"thread","messageId":"msg","body":"请核对 @chris","mentions":["chris"]});
        call(&app, "bob", "POST", &comments, make(anchor.clone()), 403).await;
        let mut policy = get(&app, "alice", &sec).await;
        policy["allowComments"] = json!(true);
        call(&app, "alice", "PUT", &sec, policy, 200).await;
        call(&app, "bob", "POST", &comments, make(invalid), 400).await;
        let mut wrong = anchor.clone();
        wrong["version"] = json!(2);
        call(&app, "bob", "POST", &comments, make(wrong), 400).await;
        let mut old = anchor.clone();
        old["revision"] = json!(1);
        call(&app, "bob", "POST", &comments, make(old), 409).await;
        call(
            &app,
            "bob",
            "POST",
            &comments,
            make(json!({"version":1,"revision":2,"x":0,"y":0})),
            400,
        )
        .await;
        for _ in 0..2 {
            call(&app, "bob", "POST", &comments, make(anchor.clone()), 201).await;
        }
        let page = get(&app, "chris", &comments).await;
        assert_eq!(page["threads"][0]["anchor"], anchor);
        assert_eq!(page["threads"].as_array().unwrap().len(), 1);
        let inbox = "/api/artifacts/notifications";
        assert_eq!(
            get(&app, "chris", inbox).await["items"][0]["threadId"],
            "thread"
        );
        let resolve = json!({"state":"resolved","expectedStateVersion":0});
        call(&app, "bob", "PATCH", &thread, resolve.clone(), 403).await;
        let reply = json!({"messageId":"m2","body":"确认"});
        call(&app, "chris", "POST", &replies, reply.clone(), 201).await;
        call(&app, "alice", "PATCH", &thread, resolve.clone(), 204).await;
        call(&app, "chris", "POST", &replies, reply, 201).await;
        let blocked = json!({"messageId":"m3","body":"新回复"});
        call(&app, "chris", "POST", &replies, blocked.clone(), 409).await;
        call(
            &app,
            "alice",
            "PATCH",
            &thread,
            json!({"state":"open","expectedStateVersion":1}),
            204,
        )
        .await;
        assert_eq!(get(&app, "alice", &snap).await, before);
        transact(&app, &file, kind, 2, vec![remove]).await;
        assert_eq!(get(&app, "alice", &comments).await["threads"], json!([]));
        assert!(get(&app, "chris", inbox).await["items"]
            .as_array()
            .unwrap()
            .iter()
            .all(|n| n["threadId"].is_null()));
        call(&app, "chris", "POST", &replies, blocked, 409).await;
        call(
            &app,
            "alice",
            "PATCH",
            &thread,
            json!({"state":"resolved","expectedStateVersion":2}),
            409,
        )
        .await;
        transact(&app, &file, kind, 3, vec![json!({"action":"undo"})]).await;
        let restored = get(&app, "alice", &comments).await;
        assert_eq!(restored["threads"][0]["anchor"]["revision"], 4);
        assert_eq!(restored["threads"][0]["baseRevision"], 2);
        assert_eq!(
            restored["threads"][0]["messages"].as_array().unwrap().len(),
            2
        );
        assert_eq!(
            get(&app, "chris", inbox).await["items"][0]["threadId"],
            "thread"
        );
    }
}
