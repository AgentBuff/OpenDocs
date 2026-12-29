//! Ephemeral in-process RS256 OIDC authority for offline integration tests.
//!
//! Generates a fresh 2048-bit RSA keypair once per test binary (via `OnceLock`)
//! and constructs a real `CoreOidcVerifier::new_with_static_jwks` so every test
//! exercises full cryptographic RS256 JWT signature & claim verification with
//! zero network calls and zero runtime auth bypass flags.

use std::sync::{Arc, OnceLock};
use std::time::{SystemTime, UNIX_EPOCH};

use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use base64::Engine as _;
use oo_server::auth::{
    CoreOidcVerifier, JwkKey, JwksDocument, OidcPublicConfig, DEFAULT_CORE_CLIENT_ID,
    DEFAULT_CORE_CONSOLE_URL, DEFAULT_CORE_ISSUER, DEFAULT_CORE_SCOPE,
};
mod signing;
use serde_json::{json, Value};
use signing::TestSigningKey;

pub const DEFAULT_TEST_TENANT: &str = "tenant-test";
pub const DEFAULT_TEST_USER: &str = "dev-user";
const TEST_KID: &str = "test-oidc-rs256-key-1";

pub struct TestOidcAuthority {
    private_key: TestSigningKey,
    jwks: JwksDocument,
    config: OidcPublicConfig,
}

impl TestOidcAuthority {
    pub fn global() -> &'static Self {
        static INSTANCE: OnceLock<TestOidcAuthority> = OnceLock::new();
        INSTANCE.get_or_init(|| {
            let private_key = TestSigningKey::generate();
            let public_key = private_key.public_components();
            let jwks = JwksDocument {
                keys: vec![JwkKey {
                    kty: "RSA".into(),
                    kid: Some(TEST_KID.into()),
                    alg: Some("RS256".into()),
                    key_use: Some("sig".into()),
                    n: Some(URL_SAFE_NO_PAD.encode(public_key.n)),
                    e: Some(URL_SAFE_NO_PAD.encode(public_key.e)),
                }],
            };
            let config = OidcPublicConfig {
                issuer: DEFAULT_CORE_ISSUER.into(),
                client_id: DEFAULT_CORE_CLIENT_ID.into(),
                scope: DEFAULT_CORE_SCOPE.into(),
                core_console_url: DEFAULT_CORE_CONSOLE_URL.into(),
            };
            Self {
                private_key,
                jwks,
                config,
            }
        })
    }

    pub fn verifier(&self) -> Arc<CoreOidcVerifier> {
        Arc::new(
            CoreOidcVerifier::new_with_static_jwks(self.config.clone(), &self.jwks)
                .expect("build static test JWKS verifier"),
        )
    }

    #[allow(dead_code)]
    pub fn bearer(&self, user_id: &str) -> String {
        self.bearer_in_tenant(user_id, DEFAULT_TEST_TENANT)
    }

    #[allow(dead_code)]
    pub fn bearer_in_tenant(&self, user_id: &str, tenant_id: &str) -> String {
        let now = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .expect("system clock")
            .as_secs() as i64;
        self.bearer_with_claims(&json!({
            "iss": self.config.issuer,
            "sub": user_id,
            "preferred_username": user_id,
            "name": user_id,
            "email": format!("{user_id}@agentbuff.dev"),
            "tid": tenant_id,
            "tcode": "agentbuff",
            "ttype": "enterprise",
            "oid": "10",
            "apps": ["office", "studio"],
            "roles": ["member"],
            "exp": now + 3600,
        }))
    }

    #[allow(dead_code)]
    pub fn bearer_with_claims(&self, claims: &Value) -> String {
        let header = json!({
            "alg": "RS256",
            "typ": "JWT",
            "kid": TEST_KID,
        });
        let header_b64 = URL_SAFE_NO_PAD.encode(serde_json::to_vec(&header).unwrap());
        let payload_b64 = URL_SAFE_NO_PAD.encode(serde_json::to_vec(claims).unwrap());
        let signing_input = format!("{header_b64}.{payload_b64}");
        let sig = self.private_key.sign(signing_input.as_bytes());
        let sig_b64 = URL_SAFE_NO_PAD.encode(sig);
        format!("Bearer {signing_input}.{sig_b64}")
    }
}

#[allow(dead_code)]
pub fn bearer(user_id: &str) -> String {
    TestOidcAuthority::global().bearer(user_id)
}
