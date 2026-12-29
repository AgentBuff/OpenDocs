use super::ownership::{call, create, get};
use super::*;

#[tokio::test]
async fn all_kinds_enforce_file_policy_without_snapshot_or_owner_changes() {
    let app = TestApp::new().await;
    for (kind, format) in [
        ("document", "docx"),
        ("spreadsheet", "xlsx"),
        ("presentation", "pptx"),
        ("mindmap", "svg"),
        ("whiteboard", "svg"),
    ] {
        let file = create(&app, kind).await;
        let url = format!("{file}/security");
        let before = get(&app, "alice", &format!("{file}/snapshot")).await;
        let mut plan = get(&app, "alice", &url).await;
        assert_eq!(plan["version"], 0);
        assert_eq!(plan["allowCopy"], true);
        assert_eq!(plan["allowComments"], false);
        plan["allowCopy"] = json!(false);
        plan["caption"] = json!("内部评审");
        plan["watermark"] = json!(true);
        call(&app, "bob", "GET", &url, Value::Null, 403).await;
        call(&app, "bob", "PUT", &url, plan.clone(), 403).await;
        for (field, value) in [
            ("caption", json!("a".repeat(33))),
            ("angle", json!(2)),
            ("opacity", json!(36)),
            ("fontSize", json!(0)),
            ("color", json!("unknown")),
        ] {
            let mut bad = plan.clone();
            bad[field] = value;
            call(&app, "alice", "PUT", &url, bad, 400).await;
        }
        plan["allowComments"] = json!(true);
        let saved = call(&app, "alice", "PUT", &url, plan.clone(), 200).await;
        assert_eq!(saved["version"], 1);
        call(&app, "alice", "PUT", &url, plan, 409).await;
        let access = get(&app, "bob", &format!("{file}/access")).await;
        assert_eq!(access["security"], saved);
        assert_eq!(access["watermark"], "bob");
        let download = format!("{file}/export/{format}");
        call(&app, "bob", "GET", &download, Value::Null, 403).await;
        call(
            &app,
            "bob",
            "GET",
            &format!("{file}/source"),
            Value::Null,
            403,
        )
        .await;
        if kind == "document" {
            call(
                &app,
                "bob",
                "GET",
                &format!("{file}/projection/documentPrint"),
                Value::Null,
                403,
            )
            .await;
        }
        if kind == "mindmap" {
            get(&app, "bob", &format!("{file}/projection/mindmapPreview")).await;
        }
        call(
            &app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/bob"),
            json!({"role":"editor"}),
            204,
        )
        .await;
        call(&app, "bob", "PUT", &url, saved.clone(), 403).await;
        assert_eq!(
            get(&app, "bob", &format!("{file}/access")).await["role"],
            "editor"
        );
        if kind == "document" {
            get(&app, "bob", &download).await;
        }
        let mut off = saved;
        off["watermark"] = json!(false);
        call(&app, "alice", "PUT", &url, off, 200).await;
        let after = get(&app, "chris", &format!("{file}/access")).await;
        assert_eq!(after["security"]["caption"], "");
        assert!(after.get("watermark").is_none());
        assert_eq!(
            before,
            get(&app, "alice", &format!("{file}/snapshot")).await
        );
    }
}

#[tokio::test]
async fn viewer_comments_cannot_resolve_or_override_protected_cells() {
    for (kind, anchor) in [
        (
            "spreadsheet",
            json!({"version":1,"revision":1,"sheetId":"sheet-1","row":0,"column":0}),
        ),
        ("whiteboard", json!({"version":1,"revision":1,"x":7,"y":5})),
    ] {
        let app = TestApp::new().await;
        let file = create(&app, kind).await;
        let url = format!("{file}/security");
        let comments = format!("{file}/reviews");
        let mut settings = get(&app, "alice", &url).await;
        let request =
            json!({"threadId":"thread1","messageId":"message1","anchor":anchor,"body":"请核对"});
        call(&app, "bob", "POST", &comments, request.clone(), 403).await;
        settings["allowComments"] = json!(true);
        settings = call(&app, "alice", "PUT", &url, settings, 200).await;
        let page = call(&app, "bob", "POST", &comments, request, 201).await;
        assert_eq!(page["viewer"]["canComment"], true);
        let thread = format!("{comments}/thread1");
        let replies = format!("{thread}/messages");
        call(
            &app,
            "bob",
            "POST",
            &replies,
            json!({"messageId":"message2","body":"确认"}),
            201,
        )
        .await;
        call(
            &app,
            "bob",
            "PATCH",
            &thread,
            json!({"state":"resolved","expectedStateVersion":1}),
            403,
        )
        .await;
        if kind == "spreadsheet" {
            call(&app,"alice","PUT",&format!("{file}/spreadsheet-protections"),
                json!({"expectedVersion":0,"expectedRevision":1,"rules":[{"sheetId":"sheet-1","range":null,"defaultAccess":"view","members":{}}]}),200).await;
            call(
                &app,
                "bob",
                "POST",
                &replies,
                json!({"messageId":"message3","body":"只读区域"}),
                403,
            )
            .await;
        }
        settings["allowComments"] = json!(false);
        call(&app, "alice", "PUT", &url, settings, 200).await;
        call(
            &app,
            "bob",
            "POST",
            &replies,
            json!({"messageId":"message4","body":"撤回权限后"}),
            403,
        )
        .await;
        let after = get(&app, "bob", &comments).await;
        assert_eq!(after["viewer"]["canComment"], false);
        assert_eq!(after["threads"][0]["messages"].as_array().unwrap().len(), 2);
    }
}
