//! Force a commit between the real blob read and the projection policy query.
//! No sleeps or guesses about the relative speed of the two HTTP requests.
use super::ownership::{call, create};
use super::spreadsheet_privacy::submit;
use super::*;
use oo_server::store::{BlobStore, StoreError};
use std::time::Duration;
use tokio::sync::{mpsc, oneshot};

struct PausedRead(LocalFsStore, mpsc::UnboundedSender<oneshot::Sender<()>>);

#[async_trait::async_trait]
impl BlobStore for PausedRead {
    async fn get(&self, key: &str) -> Result<Vec<u8>, StoreError> {
        let bytes = self.0.get(key).await?;
        let (resume, wait) = oneshot::channel();
        self.1.send(resume).unwrap();
        wait.await.unwrap();
        Ok(bytes)
    }
    async fn put(&self, _: &str, _: &[u8]) -> Result<(), StoreError> {
        panic!("GET must never write")
    }
    async fn delete(&self, _: &str) -> Result<(), StoreError> {
        panic!("GET must never delete")
    }
    async fn list(&self, prefix: &str) -> Result<Vec<String>, StoreError> {
        self.0.list(prefix).await
    }
}

fn set(row: u32, value: &str) -> Value {
    json!({"type":"setCell","sheetId":"sheet-1","row":row,"column":0,"value":value})
}

async fn assign(app: &TestApp, file: &str, version: u64, revision: u64, row: u32) {
    call(
        app,
        "alice",
        "PATCH",
        &format!("{file}/spreadsheet-protections"),
        json!({
            "sheetId":"sheet-1","column":0,"enabled":true,"wholeRow":true,
            "expectedVersion":version,"expectedRevision":revision,
            "assignments":[{"row":row,"userId":"bob"}]
        }),
        200,
    )
    .await;
}

#[derive(Clone, Copy, PartialEq)]
enum DuringRead {
    Stable,
    ChangeAgain,
    Reassign,
    Revoke,
    Unpinned,
    ReassignImmediately,
}

async fn race(change: DuringRead) {
    let app = TestApp::new().await;
    let file = create(&app, "spreadsheet").await;
    let grant = format!("{file}/collaborators/bob");
    call(&app, "alice", "PUT", &grant, json!({"role":"editor"}), 204).await;
    submit(
        &app,
        &file,
        "alice",
        1,
        "seed",
        vec![set(0, "previous"), set(1, "other-row")],
        200,
    )
    .await;
    assign(&app, &file, 0, 2, 0).await;
    let (gates, mut reads) = mpsc::unbounded_channel();
    let router = build_router(AppState {
        pool: app.pool.clone(),
        store: Arc::new(PausedRead(
            LocalFsStore::new(&app.dir).await.unwrap(),
            gates,
        )),
        write_lock: Default::default(),
        presence: Arc::new(tokio::sync::Mutex::new(
            oo_server::presence::PresenceStore::default(),
        )),
        oidc: TestOidcAuthority::global().verifier(),
        enforce_watermark: false,
        require_directory_member: false,
        directory_age: None,
    });
    let mut request =
        Request::get(format!("{file}/snapshot")).header("authorization", bearer("bob"));
    if change != DuringRead::Unpinned {
        request = request.header("x-spreadsheet-protection-version", "1");
    }
    let result = tokio::spawn(router.oneshot(request.body(Body::empty()).unwrap()));
    let first = reads.recv().await.unwrap();
    submit(
        &app,
        &file,
        "bob",
        2,
        "update",
        vec![set(0, "updated")],
        200,
    )
    .await;
    if change == DuringRead::ReassignImmediately {
        assign(&app, &file, 1, 3, 1).await;
    }
    first.send(()).unwrap();
    if !matches!(
        change,
        DuringRead::Unpinned | DuringRead::ReassignImmediately
    ) {
        let second = reads.recv().await.unwrap();
        match change {
            DuringRead::ChangeAgain => {
                submit(
                    &app,
                    &file,
                    "bob",
                    3,
                    "again",
                    vec![set(0, "second-change")],
                    200,
                )
                .await;
            }
            DuringRead::Reassign => assign(&app, &file, 1, 3, 1).await,
            DuringRead::Revoke => {
                call(&app, "alice", "DELETE", &grant, Value::Null, 204).await;
            }
            _ => {}
        }
        second.send(()).unwrap();
    }
    let res = tokio::time::timeout(Duration::from_secs(3), result)
        .await
        .expect("unexpected extra snapshot read")
        .unwrap()
        .unwrap();
    assert!(reads.try_recv().is_err());
    let status = res.status();
    let value: Value =
        serde_json::from_slice(&res.into_body().collect().await.unwrap().to_bytes()).unwrap();
    assert!(!value.to_string().contains("other-row"));
    assert!(!value.to_string().contains("previous"));
    if change == DuringRead::Stable {
        assert_eq!(status, StatusCode::OK, "{value}");
        assert_eq!(value["artifact"]["revision"], 3);
        let cells = value["artifact"]["payload"]["data"]["sheets"][0]["cells"]
            .as_array()
            .unwrap();
        assert_eq!(cells.len(), 1);
        assert_eq!(cells[0]["value"], "updated");
    } else {
        assert_eq!(
            status,
            if change == DuringRead::Revoke {
                StatusCode::FORBIDDEN
            } else {
                StatusCode::CONFLICT
            },
            "{value}"
        );
        assert!(!value.to_string().contains("updated"));
        assert!(value.get("artifact").is_none());
    }
}

#[tokio::test]
async fn pinned_reader_follows_the_latest_authorized_row_once() {
    race(DuringRead::Stable).await;
    race(DuringRead::ChangeAgain).await;
    race(DuringRead::Unpinned).await;
}

#[tokio::test]
async fn protection_changes_and_revocation_during_either_read_never_return_the_old_row() {
    race(DuringRead::ReassignImmediately).await;
    race(DuringRead::Reassign).await;
    race(DuringRead::Revoke).await;
}
