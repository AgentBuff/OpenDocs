// Pause a real blob read on one router. Change policy through a second router
// while the first one is constructing an export or linked grid.
use super::ownership::{call, create, get};
use super::spreadsheet_privacy::submit;
use super::*;
use oo_server::store::{BlobStore, StoreError};
use std::time::Duration;
use tokio::sync::{mpsc, oneshot};

struct Pause {
    store: LocalFsStore,
    file: String,
    ready: mpsc::UnboundedSender<oneshot::Sender<()>>,
}

#[async_trait::async_trait]
impl BlobStore for Pause {
    async fn get(&self, key: &str) -> Result<Vec<u8>, StoreError> {
        let bytes = self.store.get(key).await?;
        if key.split('/').next() == Some(self.file.as_str()) {
            let (resume, wait) = oneshot::channel();
            self.ready.send(resume).unwrap();
            wait.await.unwrap();
        }
        Ok(bytes)
    }
    async fn put(&self, _: &str, _: &[u8]) -> Result<(), StoreError> {
        panic!("unexpected write")
    }
    async fn delete(&self, _: &str) -> Result<(), StoreError> {
        panic!("unexpected delete")
    }
    async fn list(&self, prefix: &str) -> Result<Vec<String>, StoreError> {
        self.store.list(prefix).await
    }
}

async fn pause(
    app: &TestApp,
    path: &str,
    file: &str,
) -> (
    oneshot::Sender<()>,
    tokio::task::JoinHandle<axum::response::Response>,
) {
    let (ready, mut receiver) = mpsc::unbounded_channel();
    let router = build_router(AppState {
        pool: app.pool.clone(),
        store: Arc::new(Pause {
            store: LocalFsStore::new(&app.dir).await.unwrap(),
            file: file.rsplit('/').next().unwrap().into(),
            ready,
        }),
        write_lock: Default::default(),
        presence: Default::default(),
        oidc: TestOidcAuthority::global().verifier(),
        enforce_watermark: false,
        require_directory_member: false,
        directory_age: None,
    });
    let req = Request::get(path)
        .header("authorization", bearer("bob"))
        .body(Body::empty())
        .unwrap();
    let task = tokio::spawn(async move { router.oneshot(req).await.unwrap() });
    let resume = tokio::time::timeout(Duration::from_secs(4), receiver.recv())
        .await
        .unwrap()
        .expect("expected snapshot read");
    (resume, task)
}

async fn denied(
    resume: oneshot::Sender<()>,
    task: tokio::task::JoinHandle<axum::response::Response>,
    status: u16,
) {
    resume.send(()).unwrap();
    let response = tokio::time::timeout(Duration::from_secs(4), task)
        .await
        .unwrap()
        .unwrap();
    assert_eq!(response.status().as_u16(), status);
    assert!(response.headers().get("content-disposition").is_none());
    assert_eq!(response.headers()["cache-control"], "private, no-store");
    let bytes = response.into_body().collect().await.unwrap().to_bytes();
    let body: Value = serde_json::from_slice(&bytes).unwrap();
    assert!(!body.to_string().contains("private-result"));
    assert!(body.get("details").is_none());
    assert!(body.get("artifact").is_none());
}

async fn sheet(app: &TestApp, source: Option<&str>) -> String {
    let file = create(app, "spreadsheet").await;
    let mut cell =
        json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":0,"value":"private-result"});
    if let Some(source) = source {
        let id = source.rsplit('/').next().unwrap();
        cell["value"] = Value::Null;
        cell["formula"] = json!(format!(r#"=IMPORTRANGE("{id}","A1")"#));
    }
    submit(app, &file, "alice", 1, "seed", vec![cell], 200).await;
    file
}

async fn hide(app: &TestApp, file: &str) {
    call(app,"alice","PUT",&format!("{file}/spreadsheet-protections"),
        json!({"expectedRevision":2,"expectedVersion":0,"rules":[{"sheetId":"sheet-1","range":null,"defaultAccess":"hidden","members":{}}]}),200).await;
}

#[tokio::test]
async fn restrict_historical_snapshot_and_export_while_loading() {
    for suffix in [
        "/revisions/2",
        "/export/xlsx?version=2",
        "/export/csv?version=2",
    ] {
        let app = TestApp::new().await;
        let file = sheet(&app, None).await;
        call(
            &app,
            "alice",
            "PUT",
            &format!("{file}/collaborators/bob"),
            json!({"role":"editor"}),
            204,
        )
        .await;
        let (resume, result) = pause(&app, &format!("{file}{suffix}"), &file).await;
        hide(&app, &file).await;
        denied(resume, result, 403).await;
    }
}

const WINDOW: &str =
    "/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=2&startColumn=0&endColumn=2";

#[tokio::test]
async fn linked_output_checks_already_read_intermediate_access_before_delivery() {
    for suffix in [
        WINDOW,
        "/export/csv",
        "/export/tsv",
        "/export/html",
        "/export/xlsx?valuesOnly=true",
    ] {
        let app = TestApp::new().await;
        let source = sheet(&app, None).await;
        let middle = sheet(&app, Some(&source)).await;
        let dest = sheet(&app, Some(&middle)).await;
        let path = format!("{dest}{suffix}");
        let before = get(&app, "bob", &format!("{dest}{WINDOW}")).await;
        assert!(before.to_string().contains("private-result"));
        let (resume, result) = pause(&app, &path, &source).await;
        call(
            &app,
            "alice",
            "DELETE",
            &format!("{middle}/collaborators/bob"),
            Value::Null,
            204,
        )
        .await;
        denied(resume, result, 409).await;
        let after = get(&app, "bob", &format!("{dest}{WINDOW}")).await;
        assert!(!after.to_string().contains("private-result"));
        assert!(after.to_string().contains("#REF!"));
    }
}

#[tokio::test]
async fn linked_output_rechecks_destination_and_source_copy_permission() {
    for change in ["hide", "revoke", "copy"] {
        let app = TestApp::new().await;
        let source = sheet(&app, None).await;
        let middle = sheet(&app, Some(&source)).await;
        let dest = sheet(&app, Some(&middle)).await;
        let (resume, result) = pause(
            &app,
            &format!("{dest}/export/xlsx?valuesOnly=true"),
            &source,
        )
        .await;
        match change {
            "hide" => hide(&app, &dest).await,
            "revoke" => {
                call(
                    &app,
                    "alice",
                    "DELETE",
                    &format!("{dest}/collaborators/bob"),
                    Value::Null,
                    204,
                )
                .await;
            }
            _ => {
                let url = format!("{middle}/security");
                let mut security = get(&app, "alice", &url).await;
                security["allowCopy"] = json!(false);
                call(&app, "alice", "PUT", &url, security, 200).await;
            }
        }
        denied(resume, result, if change == "revoke" { 403 } else { 409 }).await;
    }
}

#[tokio::test]
async fn linked_output_drops_prior_row_after_reassignment_or_content_change() {
    for change in ["reassign", "update"] {
        let app = TestApp::new().await;
        // ImportPlan resolves its BTreeSet of sources in ID order. Pause
        // the second read after the first row is already in the result.
        let mut files = [
            create(&app, "spreadsheet").await,
            create(&app, "spreadsheet").await,
        ];
        files.sort();
        let [first, second] = files;
        let write = |value: &str| json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":0,"value":value});
        submit(
            &app,
            &first,
            "alice",
            1,
            "seed",
            vec![write("private-result")],
            200,
        )
        .await;
        let roster = |version: i64, owner: &str| {
            json!({
                "expectedVersion":version,"expectedRevision":2,"sheetId":"sheet-1","column":0,
                "enabled":true,"wholeRow":true,"assignments":[{"row":0,"userId":owner}]
            })
        };
        let rules = format!("{first}/spreadsheet-protections");
        if change == "reassign" {
            for peer in ["bob", "chris"] {
                call(
                    &app,
                    "alice",
                    "PUT",
                    &format!("{first}/collaborators/{peer}"),
                    json!({"role":"editor"}),
                    204,
                )
                .await;
            }
            call(&app, "alice", "PATCH", &rules, roster(0, "bob"), 200).await;
        }
        let dest = create(&app, "spreadsheet").await;
        let link = |column: u32, file: &str| {
            let id = file.rsplit('/').next().unwrap();
            json!({"type":"setCell","sheetId":"sheet-1","row":0,"column":column,"value":null,
                "formula":format!(r#"=IMPORTRANGE("{id}","A1")"#)})
        };
        submit(
            &app,
            &dest,
            "alice",
            1,
            "links",
            vec![link(0, &first), link(1, &second)],
            200,
        )
        .await;
        let path = format!("{dest}{WINDOW}");
        assert!(get(&app, "bob", &path)
            .await
            .to_string()
            .contains("private-result"));
        let (resume, result) = pause(&app, &path, &second).await;
        if change == "reassign" {
            call(&app, "alice", "PATCH", &rules, roster(1, "chris"), 200).await;
        } else {
            submit(
                &app,
                &first,
                "alice",
                2,
                "replace",
                vec![write("fresh-result")],
                200,
            )
            .await;
        }
        denied(resume, result, 409).await;
        let after = get(&app, "bob", &path).await.to_string();
        assert!(!after.contains("private-result"));
        if change == "reassign" {
            assert!(get(&app, "chris", &path)
                .await
                .to_string()
                .contains("private-result"));
        } else {
            assert!(after.contains("fresh-result"));
        }
    }
}
