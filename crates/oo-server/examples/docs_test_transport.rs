// Local acceptance transport; all requests go through the real application router.
use axum::{body::Body, http::Request};
use http_body_util::BodyExt;
use oo_server::{build_router, db, presence::PresenceStore, store::LocalFsStore, AppState};
use serde::Deserialize;
use serde_json::json;
use std::{
    collections::BTreeMap,
    io::{BufRead, Write},
    sync::Arc,
};
use tower::ServiceExt;

#[derive(Deserialize)]
struct Input {
    seq: u64,
    method: String,
    uri: String,
    headers: BTreeMap<String, String>,
    body: Vec<u8>,
}

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let dir = std::env::args().nth(1).expect("scratch data directory");
    let pool = db::connect(&format!("sqlite://{dir}/data.sqlite?mode=rwc")).await?;
    let router = build_router(AppState {
        pool,
        store: Arc::new(LocalFsStore::new(&dir).await?),
        write_lock: Default::default(),
        presence: Arc::new(tokio::sync::Mutex::new(PresenceStore::default())),
        trust_user_header: false,
    });
    for line in std::io::stdin().lock().lines() {
        let input: Input = serde_json::from_str(&line?)?;
        let mut request = Request::builder()
            .method(input.method.as_str())
            .uri(input.uri);
        for (name, value) in &input.headers {
            request = request.header(name, value);
        }
        let response = router
            .clone()
            .oneshot(request.body(Body::from(input.body))?)
            .await?;
        let (parts, body) = response.into_parts();
        let headers: BTreeMap<_, _> = parts
            .headers
            .iter()
            .map(|(k, v)| (k.as_str(), v.to_str().unwrap_or_default()))
            .collect();
        let bytes = body.collect().await?.to_bytes();
        println!(
            "{}",
            json!({"seq":input.seq,"status":parts.status.as_u16(),"headers":headers,"body":bytes.as_ref()})
        );
        std::io::stdout().flush()?;
    }
    Ok(())
}
