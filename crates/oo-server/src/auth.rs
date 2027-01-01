//! Stateless AgentBuff Core OIDC RS256 JWKS authentication & actor extraction.
//!
//! All protected HTTP routes MUST carry a valid `Authorization: Bearer <RS256 JWT>`
//! minted by AgentBuff Core (`CORE_ISSUER`) whose `apps` claim includes `"office"`.
//! Client-supplied actor/user headers are never trusted.

use std::collections::HashMap;
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

use aws_lc_rs::signature::{ParsedPublicKey, RsaPublicKeyComponents, RSA_PKCS1_2048_8192_SHA256};
use axum::extract::{FromRef, FromRequestParts, RawPathParams, Request, State};
use axum::http::request::Parts;
use axum::http::{header, HeaderMap};
use axum::middleware::Next;
use axum::response::{IntoResponse, Response};
use axum::Json;
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use base64::Engine as _;
use serde::{Deserialize, Serialize};
use tokio::sync::{Mutex, RwLock};

use crate::error::AppError;
use crate::AppState;

pub const DEFAULT_CORE_ISSUER: &str = "http://127.0.0.1:18000";
pub const DEFAULT_CORE_CLIENT_ID: &str = "agentbuff-office";
pub const DEFAULT_CORE_SCOPE: &str = "openid profile email directory.read";
pub const DEFAULT_CORE_CONSOLE_URL: &str = "http://127.0.0.1:5170";
pub const DEFAULT_JWKS_TTL_SECONDS: u64 = 300;
const REQUIRED_APP_ENTITLEMENT: &str = "office";
const CLOCK_SKEW_SECONDS: i64 = 30;
const UNKNOWN_KID_REFRESH_MIN_INTERVAL: Duration = Duration::from_secs(2);

/// Public OIDC configuration returned by `GET /api/auth/config` for the SPA.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct OidcPublicConfig {
    pub issuer: String,
    pub client_id: String,
    pub scope: String,
    pub core_console_url: String,
}

impl OidcPublicConfig {
    pub fn from_env() -> Result<Self, String> {
        let issuer = read_url_env("CORE_ISSUER", DEFAULT_CORE_ISSUER)?;
        let core_console_url = read_url_env("CORE_CONSOLE_URL", DEFAULT_CORE_CONSOLE_URL)?;
        let client_id = std::env::var("CORE_CLIENT_ID")
            .ok()
            .map(|v| v.trim().to_string())
            .filter(|v| !v.is_empty())
            .unwrap_or_else(|| DEFAULT_CORE_CLIENT_ID.to_string());
        let scope = std::env::var("CORE_SCOPE")
            .ok()
            .map(|v| v.trim().to_string())
            .filter(|v| !v.is_empty())
            .unwrap_or_else(|| DEFAULT_CORE_SCOPE.to_string());
        Ok(Self {
            issuer,
            client_id,
            scope,
            core_console_url,
        })
    }
}

fn read_url_env(name: &str, default: &str) -> Result<String, String> {
    let raw = std::env::var(name)
        .ok()
        .map(|v| v.trim().to_string())
        .filter(|v| !v.is_empty())
        .unwrap_or_else(|| default.to_string());
    let parsed = url::Url::parse(&raw).map_err(|e| format!("{name} URL 无效：{e}"))?;
    if !matches!(parsed.scheme(), "http" | "https") || parsed.host_str().is_none() {
        return Err(format!("{name} 必须为 http 或 https 地址"));
    }
    Ok(raw.trim_end_matches('/').to_string())
}

pub fn jwks_ttl_from_env() -> Result<Duration, String> {
    match std::env::var("CORE_JWKS_TTL_SECONDS") {
        Err(std::env::VarError::NotPresent) => Ok(Duration::from_secs(DEFAULT_JWKS_TTL_SECONDS)),
        Ok(raw) => raw
            .trim()
            .parse::<u64>()
            .ok()
            .filter(|s| *s >= 5 && *s <= 86_400)
            .map(Duration::from_secs)
            .ok_or_else(|| "CORE_JWKS_TTL_SECONDS 须为 5 到 86400 之间的整数".into()),
        Err(_) => Err("CORE_JWKS_TTL_SECONDS 编码无效".into()),
    }
}

/// Cryptographically verified identity & multi-tenant claims attached to every
/// authenticated request by [`require_oidc_auth`].
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthenticatedActor {
    pub user_id: String,
    pub username: String,
    pub display_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub email: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tenant_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tenant_code: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tenant_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub org_id: Option<String>,
    pub apps: Vec<String>,
    pub roles: Vec<String>,
}

/// Canonical authenticated principal extracted by `/api/artifacts/**` handlers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CurrentUser {
    pub id: String,
    pub username: String,
    pub display_name: String,
    pub email: Option<String>,
    pub tenant_id: String,
    pub tenant_code: Option<String>,
    pub tenant_type: Option<String>,
    pub org_id: Option<String>,
    pub roles: Vec<String>,
}

impl From<&AuthenticatedActor> for CurrentUser {
    fn from(actor: &AuthenticatedActor) -> Self {
        Self {
            id: actor.user_id.clone(),
            username: actor.username.clone(),
            display_name: actor.display_name.clone(),
            email: actor.email.clone(),
            tenant_id: actor.tenant_id.clone().unwrap_or_default(),
            tenant_code: actor.tenant_code.clone(),
            tenant_type: actor.tenant_type.clone(),
            org_id: actor.org_id.clone(),
            roles: actor.roles.clone(),
        }
    }
}

impl CurrentUser {
    /// Called again for long-lived streams and after expensive rendering.
    pub(crate) async fn require_membership(&self, state: &AppState) -> Result<(), AppError> {
        if let Some(age) = &state.directory_age {
            age.require_fresh()?;
        }
        if state.require_directory_member
            && !sqlx::query_scalar::<_, bool>(
                "SELECT EXISTS(SELECT 1 FROM organization_directory WHERE user_id=?)",
            )
            .bind(&self.id)
            .fetch_one(&state.pool)
            .await?
        {
            return Err(AppError::Forbidden);
        }
        Ok(())
    }
}

impl<S> FromRequestParts<S> for AuthenticatedActor
where
    S: Send + Sync,
{
    type Rejection = AppError;

    async fn from_request_parts(parts: &mut Parts, _state: &S) -> Result<Self, Self::Rejection> {
        parts
            .extensions
            .get::<AuthenticatedActor>()
            .cloned()
            .ok_or(AppError::Unauthorized)
    }
}

impl<S> FromRequestParts<S> for CurrentUser
where
    S: Send + Sync,
    AppState: FromRef<S>,
{
    type Rejection = AppError;

    async fn from_request_parts(parts: &mut Parts, state: &S) -> Result<Self, Self::Rejection> {
        let state = AppState::from_ref(state);
        let actor = parts
            .extensions
            .get::<AuthenticatedActor>()
            .ok_or(AppError::Unauthorized)?;
        let user = CurrentUser::from(actor);
        user.require_membership(&state).await?;
        Ok(user)
    }
}

#[derive(Debug, Clone, Deserialize, Serialize)]
pub struct JwksDocument {
    pub keys: Vec<JwkKey>,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
pub struct JwkKey {
    pub kty: String,
    #[serde(default)]
    pub kid: Option<String>,
    #[serde(default)]
    pub alg: Option<String>,
    #[serde(default, rename = "use")]
    pub key_use: Option<String>,
    #[serde(default)]
    pub n: Option<String>,
    #[serde(default)]
    pub e: Option<String>,
}

#[derive(Debug, Deserialize)]
struct JwtHeader {
    alg: String,
    #[serde(default)]
    kid: Option<String>,
}

#[derive(Debug, Deserialize)]
struct CoreJwtClaims {
    #[serde(default)]
    iss: Option<String>,
    #[serde(default)]
    sub: Option<String>,
    #[serde(default)]
    exp: Option<i64>,
    #[serde(default)]
    nbf: Option<i64>,
    #[serde(default)]
    preferred_username: Option<String>,
    #[serde(default)]
    username: Option<String>,
    #[serde(default)]
    name: Option<String>,
    #[serde(default)]
    email: Option<String>,
    #[serde(default)]
    tid: Option<String>,
    #[serde(default)]
    tcode: Option<String>,
    #[serde(default)]
    ttype: Option<String>,
    #[serde(default)]
    oid: Option<String>,
    #[serde(default)]
    apps: Vec<String>,
    #[serde(default)]
    roles: Vec<String>,
}

#[derive(Debug, Clone)]
struct CachedJwks {
    by_kid: HashMap<String, ParsedPublicKey>,
    all: Vec<ParsedPublicKey>,
    fetched_at: Instant,
}

enum JwksSource {
    Remote {
        client: reqwest::Client,
        jwks_url: String,
    },
    Static(CachedJwks),
}

/// Stateless RS256 OIDC JWT verifier backed by a TTL-cached JWKS key set,
/// optionally accepting dual-mode Studio gateway requests via `OO_STUDIO_SECRET`.
pub struct CoreOidcVerifier {
    config: OidcPublicConfig,
    ttl: Duration,
    source: JwksSource,
    cache: RwLock<Option<CachedJwks>>,
    refresh_lock: Mutex<Option<Instant>>,
    studio_secret: Option<String>,
}

/// Minimal projection of Core's TenantMemberVO. No phone numbers or email
/// addresses are exposed in Office's sharing dialog.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct ActiveMember {
    tenant_id: String,
    pub(crate) user_id: String,
    username: String,
    nickname: Option<String>,
    status: i32,
}

impl ActiveMember {
    pub(crate) fn display_name(&self) -> String {
        self.nickname
            .as_deref()
            .filter(|v| !v.trim().is_empty())
            .unwrap_or(&self.username)
            .to_owned()
    }
}

impl CoreOidcVerifier {
    pub fn new_remote(config: OidcPublicConfig, ttl: Duration) -> Result<Self, String> {
        let jwks_url = std::env::var("CORE_JWKS_URI")
            .ok()
            .map(|v| v.trim().to_string())
            .filter(|v| !v.is_empty())
            .unwrap_or_else(|| format!("{}/.well-known/jwks.json", config.issuer));
        let client = reqwest::Client::builder()
            .redirect(reqwest::redirect::Policy::none())
            .timeout(Duration::from_secs(5))
            .connect_timeout(Duration::from_secs(3))
            .build()
            .map_err(|e| format!("初始化 JWKS HTTP 客户端失败：{e}"))?;
        Ok(Self {
            config,
            ttl,
            source: JwksSource::Remote { client, jwks_url },
            cache: RwLock::new(None),
            refresh_lock: Mutex::new(None),
            studio_secret: None,
        })
    }

    pub fn new_remote_with_jwks_url(
        config: OidcPublicConfig,
        jwks_url: String,
        ttl: Duration,
    ) -> Result<Self, String> {
        let client = reqwest::Client::builder()
            .redirect(reqwest::redirect::Policy::none())
            .timeout(Duration::from_secs(5))
            .connect_timeout(Duration::from_secs(3))
            .build()
            .map_err(|e| format!("初始化 JWKS HTTP 客户端失败：{e}"))?;
        Ok(Self {
            config,
            ttl,
            source: JwksSource::Remote { client, jwks_url },
            cache: RwLock::new(None),
            refresh_lock: Mutex::new(None),
            studio_secret: None,
        })
    }

    /// Construct a verifier pinned to a static JWKS document (used for
    /// deterministic offline RS256 cryptographic verification in tests).
    pub fn new_with_static_jwks(
        config: OidcPublicConfig,
        jwks: &JwksDocument,
    ) -> Result<Self, String> {
        let parsed = parse_jwks(jwks)?;
        Ok(Self {
            config,
            ttl: Duration::from_secs(DEFAULT_JWKS_TTL_SECONDS),
            source: JwksSource::Static(parsed.clone()),
            cache: RwLock::new(Some(parsed)),
            refresh_lock: Mutex::new(None),
            studio_secret: None,
        })
    }

    /// Enable dual-mode Studio gateway authentication alongside Core OIDC.
    pub fn with_studio_secret(mut self, secret: Option<String>) -> Result<Self, String> {
        if let Some(ref value) = secret {
            if !crate::studio::valid_secret(value) {
                return Err(
                    "OO_STUDIO_SECRET must be at least 32 printable non-space ASCII characters"
                        .into(),
                );
            }
        }
        self.studio_secret = secret;
        Ok(self)
    }

    pub fn studio_gateway_enabled(&self) -> bool {
        self.studio_secret.is_some()
    }

    pub fn is_studio_secret(&self, token: &str) -> bool {
        self.studio_secret.as_deref().is_some_and(|expected| {
            crate::studio::constant_time_eq(token.as_bytes(), expected.as_bytes())
        })
    }

    pub fn verify_studio_gateway(
        &self,
        headers: &HeaderMap,
    ) -> Result<Option<AuthenticatedActor>, AppError> {
        let Some(expected) = self.studio_secret.as_deref() else {
            return Ok(None);
        };
        crate::studio::verify_studio_headers(expected, headers)
    }

    pub fn public_config(&self) -> &OidcPublicConfig {
        &self.config
    }

    /// A valid token can predate removal, disablement or an active tenant change.
    /// Never cache a positive membership decision or forward credentials to a JWKS override.
    pub(crate) async fn require_active(
        &self,
        token: &str,
        user_id: &str,
        tenant_id: &str,
    ) -> Result<Option<Vec<String>>, AppError> {
        if self.is_studio_secret(token) && user_id.starts_with("studio-") {
            return Ok(None);
        }
        let JwksSource::Remote { client, .. } = &self.source else {
            // Static keys are only supplied by the in-process test harness.
            return Ok(None);
        };
        #[derive(Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct Identity {
            user_id: String,
            active_tenant_id: Option<String>,
            enabled_apps: Vec<String>,
        }

        let identity: Identity = Self::directory_get(
            client,
            token,
            format!("{}/api/v1/directory/me", self.config.issuer),
        )
        .await?;
        if identity.user_id != user_id
            || identity.active_tenant_id.as_deref() != Some(tenant_id)
            || !identity
                .enabled_apps
                .iter()
                .any(|app| app == REQUIRED_APP_ENTITLEMENT)
        {
            return Err(AppError::CoreAccessRevoked);
        }
        Ok(Some(identity.enabled_apps))
    }

    async fn directory_get<T: serde::de::DeserializeOwned>(
        client: &reqwest::Client,
        token: &str,
        url: String,
    ) -> Result<T, AppError> {
        #[derive(Deserialize)]
        struct DirectoryResult<T> {
            code: i32,
            data: Option<T>,
        }
        let response = client
            .get(url)
            .bearer_auth(token)
            .header("cache-control", "no-store")
            .timeout(Duration::from_secs(3))
            .send()
            .await
            .map_err(|_| AppError::DirectoryExpired)?;
        // The JWT has already passed local signature and expiry checks. A live
        // rejection from Core must close the editor, not replay SSO as another tenant.
        match response.status().as_u16() {
            401 | 403 => return Err(AppError::CoreAccessRevoked),
            200 => (),
            _ => return Err(AppError::DirectoryExpired),
        }
        let result = response
            .json::<DirectoryResult<T>>()
            .await
            .map_err(|_| AppError::DirectoryExpired)?;
        match result.code {
            401 | 403 => return Err(AppError::CoreAccessRevoked),
            0 => (),
            _ => return Err(AppError::DirectoryExpired),
        }
        result.data.ok_or(AppError::DirectoryExpired)
    }

    /// Resolve recipients from the same Core tenant as the verified caller.
    /// Only the pinned, offline integration harness has no Core directory.
    pub(crate) async fn active_members(
        &self,
        headers: &HeaderMap,
        user: &CurrentUser,
    ) -> Result<Option<Vec<ActiveMember>>, AppError> {
        let JwksSource::Remote { client, .. } = &self.source else {
            return Ok(None);
        };
        let token = extract_bearer(headers).ok_or(AppError::Unauthorized)?;
        if self.is_studio_secret(token) {
            return Ok(None);
        }
        let mut url =
            url::Url::parse(&self.config.issuer).map_err(|_| AppError::DirectoryExpired)?;
        url.path_segments_mut()
            .map_err(|_| AppError::DirectoryExpired)?
            .pop_if_empty()
            .extend(["api", "v1", "tenants", &user.tenant_id, "members"]);
        let mut members: Vec<ActiveMember> = Self::directory_get(client, token, url.into()).await?;
        members.retain(|m| {
            m.tenant_id == user.tenant_id && m.status == 1 && !m.user_id.trim().is_empty()
        });
        if !members.iter().any(|m| m.user_id == user.id) {
            return Err(AppError::CoreAccessRevoked);
        }
        Ok(Some(members))
    }

    pub(crate) async fn require_recipient(
        &self,
        headers: &HeaderMap,
        user: &CurrentUser,
        target: &str,
    ) -> Result<(), AppError> {
        if let Some(members) = self.active_members(headers, user).await? {
            if !members.iter().any(|member| member.user_id == target) {
                return Err(AppError::Forbidden);
            }
        }
        Ok(())
    }

    pub async fn verify_bearer(&self, token: &str) -> Result<AuthenticatedActor, AppError> {
        let mut parts = token.split('.');
        let (Some(header_b64), Some(payload_b64), Some(sig_b64), None) =
            (parts.next(), parts.next(), parts.next(), parts.next())
        else {
            return Err(AppError::Unauthorized);
        };
        if header_b64.is_empty() || payload_b64.is_empty() || sig_b64.is_empty() {
            return Err(AppError::Unauthorized);
        }

        let header_bytes = URL_SAFE_NO_PAD
            .decode(header_b64)
            .map_err(|_| AppError::Unauthorized)?;
        let header: JwtHeader =
            serde_json::from_slice(&header_bytes).map_err(|_| AppError::Unauthorized)?;
        if header.alg != "RS256" {
            return Err(AppError::Unauthorized);
        }

        let sig_bytes = URL_SAFE_NO_PAD
            .decode(sig_b64)
            .map_err(|_| AppError::Unauthorized)?;

        let signing_input = format!("{header_b64}.{payload_b64}");
        let keys = self.resolve_keys(header.kid.as_deref()).await?;
        let verified = keys.iter().any(|pub_key| {
            pub_key
                .verify_sig(signing_input.as_bytes(), &sig_bytes)
                .is_ok()
        });
        if !verified {
            return Err(AppError::Unauthorized);
        }

        let payload_bytes = URL_SAFE_NO_PAD
            .decode(payload_b64)
            .map_err(|_| AppError::Unauthorized)?;
        let claims: CoreJwtClaims =
            serde_json::from_slice(&payload_bytes).map_err(|_| AppError::Unauthorized)?;

        let issuer = claims
            .iss
            .as_deref()
            .map(|s| s.trim_end_matches('/'))
            .unwrap_or("");
        if issuer != self.config.issuer {
            return Err(AppError::Unauthorized);
        }

        let now = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map_err(|_| AppError::Internal("系统时钟无效".into()))?
            .as_secs() as i64;
        let exp = claims.exp.ok_or(AppError::Unauthorized)?;
        if now > exp.saturating_add(CLOCK_SKEW_SECONDS) {
            return Err(AppError::Unauthorized);
        }
        if let Some(nbf) = claims.nbf {
            if now.saturating_add(CLOCK_SKEW_SECONDS) < nbf {
                return Err(AppError::Unauthorized);
            }
        }

        let user_id = claims
            .sub
            .as_deref()
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .ok_or(AppError::Unauthorized)?
            .to_string();

        if !claims
            .apps
            .iter()
            .any(|app| app == REQUIRED_APP_ENTITLEMENT)
        {
            return Err(AppError::Forbidden);
        }

        let username = non_empty(claims.preferred_username)
            .or_else(|| non_empty(claims.username))
            .unwrap_or_else(|| user_id.clone());
        let display_name = non_empty(claims.name).unwrap_or_else(|| username.clone());

        Ok(AuthenticatedActor {
            user_id,
            username,
            display_name,
            email: non_empty(claims.email),
            tenant_id: non_empty(claims.tid),
            tenant_code: non_empty(claims.tcode),
            tenant_type: non_empty(claims.ttype),
            org_id: non_empty(claims.oid),
            apps: claims.apps,
            roles: claims.roles,
        })
    }

    async fn resolve_keys(&self, kid: Option<&str>) -> Result<Vec<ParsedPublicKey>, AppError> {
        if let JwksSource::Static(cached) = &self.source {
            return select_keys(cached, kid).ok_or(AppError::Unauthorized);
        }

        // Fast path: read lock cache hit within TTL.
        {
            let guard = self.cache.read().await;
            if let Some(cached) = guard.as_ref() {
                if cached.fetched_at.elapsed() < self.ttl {
                    if let Some(found) = select_keys(cached, kid) {
                        return Ok(found);
                    }
                }
            }
        }

        // Slow path: refresh JWKS under lock (handles cold start, TTL expiry, and unknown kid rotation).
        self.refresh_remote(kid).await?;

        let guard = self.cache.read().await;
        let cached = guard.as_ref().ok_or(AppError::Unauthorized)?;
        select_keys(cached, kid).ok_or(AppError::Unauthorized)
    }

    async fn refresh_remote(&self, missing_kid: Option<&str>) -> Result<(), AppError> {
        let JwksSource::Remote { client, jwks_url } = &self.source else {
            return Ok(());
        };
        let mut last_unknown_refresh = self.refresh_lock.lock().await;

        // Re-check cache after acquiring the refresh lock in case another task just refreshed.
        let mut was_fresh_unknown_kid = false;
        {
            let guard = self.cache.read().await;
            if let Some(cached) = guard.as_ref() {
                let fresh = cached.fetched_at.elapsed() < self.ttl;
                if fresh && select_keys(cached, missing_kid).is_some() {
                    return Ok(());
                }
                if fresh && missing_kid.is_some() {
                    if last_unknown_refresh
                        .is_some_and(|at| at.elapsed() < UNKNOWN_KID_REFRESH_MIN_INTERVAL)
                    {
                        return Err(AppError::Unauthorized);
                    }
                    was_fresh_unknown_kid = true;
                }
            }
        }

        let response = client
            .get(jwks_url)
            .header(header::ACCEPT, "application/json")
            .send()
            .await
            .map_err(|error| {
                tracing::warn!(%error, %jwks_url, "无法拉取 AgentBuff Core JWKS");
                AppError::Unauthorized
            })?;
        if !response.status().is_success() {
            tracing::warn!(status = %response.status(), %jwks_url, "JWKS 端点返回非成功状态");
            return Err(AppError::Unauthorized);
        }
        let doc: JwksDocument = response.json().await.map_err(|error| {
            tracing::warn!(%error, %jwks_url, "解析 AgentBuff Core JWKS 失败");
            AppError::Unauthorized
        })?;
        let parsed = parse_jwks(&doc).map_err(|error| {
            tracing::warn!(%error, %jwks_url, "JWKS 不含有效的 RSA 验签公钥");
            AppError::Unauthorized
        })?;

        *self.cache.write().await = Some(parsed);
        if was_fresh_unknown_kid {
            *last_unknown_refresh = Some(Instant::now());
        }
        Ok(())
    }
}

fn select_keys(cached: &CachedJwks, kid: Option<&str>) -> Option<Vec<ParsedPublicKey>> {
    match kid {
        Some(kid) => cached.by_kid.get(kid).cloned().map(|key| vec![key]),
        None => (!cached.all.is_empty()).then(|| cached.all.clone()),
    }
}

fn parse_jwks(doc: &JwksDocument) -> Result<CachedJwks, String> {
    let mut by_kid = HashMap::new();
    let mut all = Vec::new();
    for key in &doc.keys {
        if key.kty != "RSA" {
            continue;
        }
        if let Some(key_use) = key.key_use.as_deref() {
            if key_use != "sig" {
                continue;
            }
        }
        if let Some(alg) = key.alg.as_deref() {
            if alg != "RS256" {
                continue;
            }
        }
        let (Some(n_b64), Some(e_b64)) = (key.n.as_deref(), key.e.as_deref()) else {
            continue;
        };
        let n_bytes = URL_SAFE_NO_PAD
            .decode(n_b64)
            .map_err(|_| "JWK n Base64URL 解码失败".to_string())?;
        let e_bytes = URL_SAFE_NO_PAD
            .decode(e_b64)
            .map_err(|_| "JWK e Base64URL 解码失败".to_string())?;
        let public_key = RsaPublicKeyComponents {
            n: n_bytes,
            e: e_bytes,
        }
        .to_parsed_public_key(&RSA_PKCS1_2048_8192_SHA256)
        .map_err(|e| format!("构造 RSA 公钥失败：{e}"))?;
        if let Some(kid) = key.kid.as_deref().filter(|s| !s.is_empty()) {
            by_kid.insert(kid.to_string(), public_key.clone());
        }
        all.push(public_key);
    }
    if all.is_empty() {
        return Err("JWKS 未包含任何可用的 RS256 RSA 公钥".into());
    }
    Ok(CachedJwks {
        by_kid,
        all,
        fetched_at: Instant::now(),
    })
}

fn non_empty(value: Option<String>) -> Option<String> {
    value
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty())
}

pub(crate) fn extract_bearer(headers: &axum::http::HeaderMap) -> Option<&str> {
    let raw = headers.get(header::AUTHORIZATION)?.to_str().ok()?.trim();
    let (scheme, token) = raw.split_once(' ')?;
    if !scheme.eq_ignore_ascii_case("bearer") {
        return None;
    }
    let token = token.trim();
    (!token.is_empty()).then_some(token)
}

/// Axum middleware enforcing stateless Core OIDC RS256 JWT authentication,
/// with dual-mode support for Studio gateway requests when `OO_STUDIO_SECRET` is configured.
pub async fn require_oidc_auth(
    State(state): State<AppState>,
    params: RawPathParams,
    mut request: Request,
    next: Next,
) -> Result<Response, AppError> {
    let (actor, is_studio_gateway) =
        if let Some(studio_actor) = state.oidc.verify_studio_gateway(request.headers())? {
            (studio_actor, true)
        } else {
            let token = extract_bearer(request.headers()).ok_or(AppError::Unauthorized)?;
            let mut actor = state.oidc.verify_bearer(token).await?;
            // Empty tenant IDs are reserved for unassigned rows from legacy databases.
            let tenant = actor.tenant_id.as_deref().ok_or(AppError::Forbidden)?;
            if let Some(enabled) = state
                .oidc
                .require_active(token, &actor.user_id, tenant)
                .await?
            {
                // A still-valid JWT can predate revocation of a second application.
                // Never grant an entitlement that the signed token did not carry.
                actor.apps.retain(|app| enabled.contains(app));
            }
            (actor, false)
        };
    let tenant = actor.tenant_id.as_deref().ok_or(AppError::Forbidden)?;
    // Ownership approvals and forms have their own ACLs. Enforce the tenant
    // boundary even on routes that do not require a normal editor/viewer role.
    for (key, id) in &params {
        let query = match key {
            "id" => "SELECT tenant_id FROM artifacts WHERE id=?",
            "form_id" => {
                "SELECT a.tenant_id FROM spreadsheet_collections c
                          JOIN artifacts a ON a.id=c.artifact_id WHERE c.id=?"
            }
            _ => continue,
        };
        let bound: Option<String> = sqlx::query_scalar(query)
            .bind(id)
            .fetch_optional(&state.pool)
            .await?;
        if bound.is_some_and(|tid| tid != tenant) {
            return Err(AppError::Forbidden);
        }
    }
    request.extensions_mut().insert(actor);
    let mut response = next.run(request).await;
    if is_studio_gateway {
        crate::studio::stamp_studio_response_headers(response.headers_mut());
    }
    Ok(response)
}

/// Stamps `x-oo-gateway: studio-v1` on public routes (such as `/api/capabilities`)
/// when invoked by Studio's server-to-server `DocsHttpClient`.
pub async fn stamp_public_studio_gateway(
    State(state): State<AppState>,
    request: Request,
    next: Next,
) -> Response {
    let is_studio = matches!(
        state.oidc.verify_studio_gateway(request.headers()),
        Ok(Some(_))
    );
    let mut response = next.run(request).await;
    if is_studio {
        crate::studio::stamp_studio_response_headers(response.headers_mut());
    }
    response
}

/// `GET /api/auth/config` — Public OIDC SPA metadata.
pub async fn config(State(state): State<AppState>) -> impl IntoResponse {
    (
        [(header::CACHE_CONTROL, "no-store")],
        Json(state.oidc.public_config().clone()),
    )
}

/// `GET /api/auth/me` — Returns the cryptographically verified actor & tenant claims.
pub async fn me(actor: AuthenticatedActor) -> impl IntoResponse {
    ([(header::CACHE_CONTROL, "private, no-store")], Json(actor))
}

#[cfg(test)]
#[path = "../tests/common/signing.rs"]
mod signing;

#[cfg(test)]
mod tests {
    use super::*;
    use axum::routing::get;
    use axum::Router;
    use serde_json::json;
    use signing::TestSigningKey;
    use std::sync::Arc;

    struct EphemeralKey {
        kid: String,
        private_key: TestSigningKey,
    }

    impl EphemeralKey {
        fn generate(kid: &str) -> Self {
            let private_key = TestSigningKey::generate();
            Self {
                kid: kid.to_string(),
                private_key,
            }
        }

        fn jwk(&self) -> JwkKey {
            let pub_key = self.private_key.public_components();
            JwkKey {
                kty: "RSA".into(),
                kid: Some(self.kid.clone()),
                alg: Some("RS256".into()),
                key_use: Some("sig".into()),
                n: Some(URL_SAFE_NO_PAD.encode(pub_key.n)),
                e: Some(URL_SAFE_NO_PAD.encode(pub_key.e)),
            }
        }

        fn sign(&self, alg: &str, claims: &serde_json::Value) -> String {
            let header = json!({ "alg": alg, "typ": "JWT", "kid": self.kid });
            let header_b64 = URL_SAFE_NO_PAD.encode(serde_json::to_vec(&header).unwrap());
            let payload_b64 = URL_SAFE_NO_PAD.encode(serde_json::to_vec(claims).unwrap());
            let input = format!("{header_b64}.{payload_b64}");
            let sig = self.private_key.sign(input.as_bytes());
            let sig_b64 = URL_SAFE_NO_PAD.encode(sig);
            format!("{input}.{sig_b64}")
        }
    }

    fn test_config() -> OidcPublicConfig {
        OidcPublicConfig {
            issuer: DEFAULT_CORE_ISSUER.into(),
            client_id: DEFAULT_CORE_CLIENT_ID.into(),
            scope: DEFAULT_CORE_SCOPE.into(),
            core_console_url: DEFAULT_CORE_CONSOLE_URL.into(),
        }
    }

    fn now_secs() -> i64 {
        SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .unwrap()
            .as_secs() as i64
    }

    #[tokio::test]
    async fn verifies_valid_rs256_claims_and_rejects_bad_tokens() {
        let key = EphemeralKey::generate("kid-1");
        let other = EphemeralKey::generate("kid-1");
        let verifier = CoreOidcVerifier::new_with_static_jwks(
            test_config(),
            &JwksDocument {
                keys: vec![key.jwk()],
            },
        )
        .unwrap();

        let valid = key.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "1001",
                "preferred_username": "admin",
                "name": "系统管理员",
                "email": "admin@agentbuff.dev",
                "tid": "2",
                "tcode": "agentbuff",
                "ttype": "enterprise",
                "oid": "10",
                "apps": ["studio", "office"],
                "roles": ["tenant_admin", "super_admin"],
                "exp": now_secs() + 300,
            }),
        );
        let actor = verifier.verify_bearer(&valid).await.unwrap();
        assert_eq!(actor.user_id, "1001");
        assert_eq!(actor.username, "admin");
        assert_eq!(actor.display_name, "系统管理员");
        assert_eq!(actor.email.as_deref(), Some("admin@agentbuff.dev"));
        assert_eq!(actor.tenant_id.as_deref(), Some("2"));
        assert_eq!(actor.tenant_code.as_deref(), Some("agentbuff"));
        assert_eq!(actor.tenant_type.as_deref(), Some("enterprise"));
        assert_eq!(actor.org_id.as_deref(), Some("10"));
        assert_eq!(actor.roles, vec!["tenant_admin", "super_admin"]);

        // Missing "office" entitlement -> 403 Forbidden
        let no_office = key.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "1001",
                "apps": ["studio", "kiln"],
                "exp": now_secs() + 300,
            }),
        );
        assert!(matches!(
            verifier.verify_bearer(&no_office).await,
            Err(AppError::Forbidden)
        ));

        // Expired token -> 401 Unauthorized
        let expired = key.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "1001",
                "apps": ["office"],
                "exp": now_secs() - 120,
            }),
        );
        assert!(matches!(
            verifier.verify_bearer(&expired).await,
            Err(AppError::Unauthorized)
        ));

        // Wrong issuer -> 401 Unauthorized
        let wrong_iss = key.sign(
            "RS256",
            &json!({
                "iss": "https://evil.example",
                "sub": "1001",
                "apps": ["office"],
                "exp": now_secs() + 300,
            }),
        );
        assert!(matches!(
            verifier.verify_bearer(&wrong_iss).await,
            Err(AppError::Unauthorized)
        ));

        // Wrong signature -> 401 Unauthorized
        let wrong_sig = other.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "1001",
                "apps": ["office"],
                "exp": now_secs() + 300,
            }),
        );
        assert!(matches!(
            verifier.verify_bearer(&wrong_sig).await,
            Err(AppError::Unauthorized)
        ));

        // Algorithm confusion (HS256 / none) -> 401 Unauthorized
        let hs256 = key.sign(
            "HS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "1001",
                "apps": ["office"],
                "exp": now_secs() + 300,
            }),
        );
        assert!(matches!(
            verifier.verify_bearer(&hs256).await,
            Err(AppError::Unauthorized)
        ));
    }

    #[tokio::test]
    async fn sharing_rechecks_the_current_core_roster_and_fails_closed() {
        let roster = Arc::new(RwLock::new(json!({"code":0,"data":[
            {"tenantId":"a","userId":"1","username":"alice","status":1},
            {"tenantId":"a","userId":"2","username":"bob","nickname":"Bob","status":1},
            {"tenantId":"b","userId":"3","username":"other","status":1},
            {"tenantId":"a","userId":"4","username":"disabled","status":0}
        ]})));
        let response = roster.clone();
        let app = Router::new().route(
            "/api/v1/tenants/a/members",
            get(move |headers: HeaderMap| {
                let response = response.clone();
                async move {
                    assert_eq!(extract_bearer(&headers), Some("caller"));
                    Json(response.read().await.clone())
                }
            }),
        );
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let issuer = format!("http://{}", listener.local_addr().unwrap());
        let server = tokio::spawn(async move { axum::serve(listener, app).await.unwrap() });
        let verifier = CoreOidcVerifier::new_remote_with_jwks_url(
            OidcPublicConfig {
                issuer,
                ..test_config()
            },
            "http://127.0.0.1:1/unused".into(),
            Duration::from_secs(300),
        )
        .unwrap();
        let user = CurrentUser {
            id: "1".into(),
            username: "alice".into(),
            display_name: "Alice".into(),
            email: None,
            tenant_id: "a".into(),
            tenant_code: None,
            tenant_type: None,
            org_id: None,
            roles: vec![],
        };
        let mut headers = HeaderMap::new();
        headers.insert(header::AUTHORIZATION, "Bearer caller".parse().unwrap());
        let active = verifier
            .active_members(&headers, &user)
            .await
            .unwrap()
            .unwrap();
        assert_eq!(active.len(), 2);
        assert_eq!(active[1].display_name(), "Bob");
        verifier
            .require_recipient(&headers, &user, "2")
            .await
            .unwrap();
        for id in ["3", "4", "missing"] {
            assert!(matches!(
                verifier.require_recipient(&headers, &user, id).await,
                Err(AppError::Forbidden)
            ));
        }
        roster.write().await["data"][1]["status"] = json!(0);
        assert!(matches!(
            verifier.require_recipient(&headers, &user, "2").await,
            Err(AppError::Forbidden)
        ));
        roster.write().await["data"][0]["status"] = json!(0);
        assert!(matches!(
            verifier.active_members(&headers, &user).await,
            Err(AppError::CoreAccessRevoked)
        ));
        *roster.write().await = json!({"code":401});
        assert!(matches!(
            verifier.active_members(&headers, &user).await,
            Err(AppError::CoreAccessRevoked)
        ));
        *roster.write().await = json!({"code":0});
        assert!(matches!(
            verifier.active_members(&headers, &user).await,
            Err(AppError::DirectoryExpired)
        ));
        server.abort();
    }

    #[tokio::test]
    async fn refreshes_remote_jwks_on_unknown_kid() {
        let key1 = EphemeralKey::generate("kid-v1");
        let key2 = EphemeralKey::generate("kid-v2");
        let active_jwks = Arc::new(RwLock::new(JwksDocument {
            keys: vec![key1.jwk()],
        }));

        let state_jwks = active_jwks.clone();
        let app = Router::new().route(
            "/.well-known/jwks.json",
            get(move || {
                let state_jwks = state_jwks.clone();
                async move { Json(state_jwks.read().await.clone()) }
            }),
        );
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        let server = tokio::spawn(async move {
            axum::serve(listener, app).await.unwrap();
        });

        let verifier = CoreOidcVerifier::new_remote_with_jwks_url(
            test_config(),
            format!("http://{addr}/.well-known/jwks.json"),
            Duration::from_secs(300),
        )
        .unwrap();

        let token1 = key1.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "42",
                "apps": ["office"],
                "exp": now_secs() + 300,
            }),
        );
        assert_eq!(verifier.verify_bearer(&token1).await.unwrap().user_id, "42");

        // Rotate JWKS to key2; verifier must auto-refresh on unknown kid-v2.
        *active_jwks.write().await = JwksDocument {
            keys: vec![key2.jwk()],
        };
        let token2 = key2.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "99",
                "apps": ["office"],
                "exp": now_secs() + 300,
            }),
        );
        assert_eq!(verifier.verify_bearer(&token2).await.unwrap().user_id, "99");

        server.abort();
    }

    #[tokio::test]
    async fn dual_mode_router_accepts_core_oidc_and_studio_gateway() {
        use axum::body::Body;
        use tower::ServiceExt;

        let key = EphemeralKey::generate("kid-dual");
        let secret = "z".repeat(32);
        let verifier = CoreOidcVerifier::new_with_static_jwks(
            test_config(),
            &JwksDocument {
                keys: vec![key.jwk()],
            },
        )
        .unwrap()
        .with_studio_secret(Some(secret.clone()))
        .unwrap();

        let pool = crate::db::connect("sqlite::memory:").await.unwrap();
        let temp_dir = std::env::temp_dir().join(format!("oo-dual-test-{}", uuid::Uuid::new_v4()));
        let store = Arc::new(
            crate::store::LocalFsStore::new(temp_dir.to_string_lossy().to_string())
                .await
                .unwrap(),
        );
        let router = crate::build_router(AppState {
            pool,
            store,
            write_lock: Default::default(),
            presence: Arc::new(tokio::sync::Mutex::new(
                crate::presence::PresenceStore::default(),
            )),
            oidc: Arc::new(verifier),
            enforce_watermark: false,
            require_directory_member: false,
            directory_age: None,
        });

        // 1. Core OIDC RS256 Bearer JWT succeeds on /api/auth/me
        let jwt = key.sign(
            "RS256",
            &json!({
                "iss": DEFAULT_CORE_ISSUER,
                "sub": "101",
                "tid": "t1",
                "apps": ["office"],
                "exp": now_secs() + 300,
            }),
        );
        let oidc_res = router
            .clone()
            .oneshot(
                axum::http::Request::builder()
                    .uri("/api/auth/me")
                    .header(header::AUTHORIZATION, format!("Bearer {jwt}"))
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(oidc_res.status(), 200);
        assert!(oidc_res.headers().get("x-oo-gateway").is_none());

        // 2. Studio Gateway Bearer secret + X-Studio-User succeeds on /api/auth/me & /api/capabilities
        let studio_res = router
            .clone()
            .oneshot(
                axum::http::Request::builder()
                    .uri("/api/auth/me")
                    .header(header::AUTHORIZATION, format!("Bearer {secret}"))
                    .header("x-studio-user", "42")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(studio_res.status(), 200);
        assert_eq!(
            studio_res
                .headers()
                .get("x-oo-gateway")
                .and_then(|v| v.to_str().ok()),
            Some("studio-v1")
        );

        let cap_res = router
            .clone()
            .oneshot(
                axum::http::Request::builder()
                    .uri("/api/capabilities")
                    .header(header::AUTHORIZATION, format!("Bearer {secret}"))
                    .header("x-studio-user", "42")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(cap_res.status(), 200);
        assert_eq!(
            cap_res
                .headers()
                .get("x-oo-gateway")
                .and_then(|v| v.to_str().ok()),
            Some("studio-v1")
        );

        // 3. Studio secret without X-Studio-User is rejected
        let missing_user = router
            .oneshot(
                axum::http::Request::builder()
                    .uri("/api/auth/me")
                    .header(header::AUTHORIZATION, format!("Bearer {secret}"))
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(missing_user.status(), 401);

        let _ = std::fs::remove_dir_all(temp_dir);
    }
}
