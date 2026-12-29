// Local acceptance transport; all requests go through the real application router
// with a real ephemeral RS256 OIDC keypair and full JWKS verification.
use axum::{body::Body, http::Request};
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use base64::Engine as _;
use http_body_util::BodyExt;
use oo_server::auth::{
    CoreOidcVerifier, JwkKey, JwksDocument, OidcPublicConfig, DEFAULT_CORE_CLIENT_ID,
    DEFAULT_CORE_CONSOLE_URL, DEFAULT_CORE_ISSUER, DEFAULT_CORE_SCOPE,
};
use oo_server::{build_router, db, presence::PresenceStore, store::LocalFsStore, AppState};
#[path = "../tests/common/signing.rs"]
mod signing;
use serde::Deserialize;
use serde_json::json;
use signing::TestSigningKey;
use std::{
    collections::BTreeMap,
    io::{BufRead, Write},
    sync::Arc,
    time::{SystemTime, UNIX_EPOCH},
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

    let private_key = TestSigningKey::generate();
    let pub_key = private_key.public_components();
    let jwks = JwksDocument {
        keys: vec![JwkKey {
            kty: "RSA".into(),
            kid: Some("docs-test-transport".into()),
            alg: Some("RS256".into()),
            key_use: Some("sig".into()),
            n: Some(URL_SAFE_NO_PAD.encode(pub_key.n)),
            e: Some(URL_SAFE_NO_PAD.encode(pub_key.e)),
        }],
    };
    let config = OidcPublicConfig {
        issuer: DEFAULT_CORE_ISSUER.into(),
        client_id: DEFAULT_CORE_CLIENT_ID.into(),
        scope: DEFAULT_CORE_SCOPE.into(),
        core_console_url: DEFAULT_CORE_CONSOLE_URL.into(),
    };
    let oidc = Arc::new(CoreOidcVerifier::new_with_static_jwks(config, &jwks)?);

    let now = SystemTime::now().duration_since(UNIX_EPOCH)?.as_secs() as i64;
    let header_b64 = URL_SAFE_NO_PAD.encode(serde_json::to_vec(&json!({
        "alg": "RS256",
        "typ": "JWT",
        "kid": "docs-test-transport",
    }))?);
    let payload_b64 = URL_SAFE_NO_PAD.encode(serde_json::to_vec(&json!({
        "iss": DEFAULT_CORE_ISSUER,
        "sub": "test-user",
        "preferred_username": "test-user",
        "name": "Test User",
        "tid": "tenant-test",
        "tcode": "agentbuff",
        "ttype": "enterprise",
        "apps": ["office"],
        "roles": ["member"],
        "exp": now + 86_400,
    }))?);
    let input_str = format!("{header_b64}.{payload_b64}");
    let sig = private_key.sign(input_str.as_bytes());
    let bearer = format!("Bearer {input_str}.{}", URL_SAFE_NO_PAD.encode(sig));

    let router = build_router(AppState {
        pool,
        store: Arc::new(LocalFsStore::new(&dir).await?),
        write_lock: Default::default(),
        presence: Arc::new(tokio::sync::Mutex::new(PresenceStore::default())),
        oidc,
        enforce_watermark: false,
        require_directory_member: false,
        directory_age: None,
    });
    for line in std::io::stdin().lock().lines() {
        let input: Input = serde_json::from_str(&line?)?;
        let mut request = Request::builder()
            .method(input.method.as_str())
            .uri(input.uri);
        let mut has_auth = false;
        for (name, value) in &input.headers {
            if name.eq_ignore_ascii_case("authorization") {
                has_auth = true;
            }
            request = request.header(name, value);
        }
        if !has_auth {
            request = request.header("authorization", &bearer);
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
