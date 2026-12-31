//! Dual-mode Studio embedded gateway authentication for mainline `oo-server`.
//!
//! When `OO_STUDIO_SECRET` is configured alongside Core OIDC, `oo-server` accepts
//! BOTH standalone Core OIDC RS256 Bearer JWTs AND server-to-server Studio gateway
//! requests (`Authorization: Bearer <OO_STUDIO_SECRET>` + `X-Studio-User: <u64>`),
//! eliminating the need for a separate frozen Package 49 deployment.

use axum::http::{header, HeaderMap, HeaderValue};

use crate::auth::{extract_bearer, AuthenticatedActor};
use crate::error::AppError;

pub const STUDIO_GATEWAY_HEADER: &str = "x-oo-gateway";
pub const STUDIO_GATEWAY_VERSION: &str = "studio-v1";
pub const DEFAULT_STUDIO_TENANT: &str = "studio";

pub fn valid_secret(secret: &str) -> bool {
    secret.len() >= 32 && secret.bytes().all(|b| b.is_ascii_graphic())
}

/// Constant-time byte slice comparison without adding external Cargo dependencies
/// so `cargo build --locked` continues to succeed cleanly.
pub fn constant_time_eq(a: &[u8], b: &[u8]) -> bool {
    if a.len() != b.len() {
        return false;
    }
    let mut diff = 0u8;
    for (&x, &y) in a.iter().zip(b.iter()) {
        diff |= x ^ y;
    }
    std::hint::black_box(diff) == 0
}

pub fn secret_from_env() -> Result<Option<String>, String> {
    match std::env::var_os("OO_STUDIO_SECRET") {
        None => Ok(None),
        Some(raw) => {
            let value = raw
                .into_string()
                .map_err(|_| "OO_STUDIO_SECRET 编码无效".to_string())?;
            let trimmed = value.trim();
            if trimmed.is_empty() {
                return Ok(None);
            }
            if !valid_secret(trimmed) {
                return Err(
                    "OO_STUDIO_SECRET must be at least 32 printable non-space ASCII characters"
                        .into(),
                );
            }
            Ok(Some(trimmed.to_string()))
        }
    }
}

pub fn parse_studio_tenant(headers: &HeaderMap) -> Result<String, AppError> {
    let Some(raw) = headers.get("x-studio-tenant") else {
        return Ok(DEFAULT_STUDIO_TENANT.to_string());
    };
    let text = raw.to_str().map_err(|_| AppError::Unauthorized)?.trim();
    if text.is_empty() {
        return Ok(DEFAULT_STUDIO_TENANT.to_string());
    }
    if text.len() > 64
        || !text
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b == b'-' || b == b'_')
    {
        return Err(AppError::Unauthorized);
    }
    Ok(text.to_string())
}

pub fn verify_studio_headers(
    expected_secret: &str,
    headers: &HeaderMap,
) -> Result<Option<AuthenticatedActor>, AppError> {
    let Some(token) = extract_bearer(headers) else {
        return Ok(None);
    };
    if !constant_time_eq(token.as_bytes(), expected_secret.as_bytes()) {
        return Ok(None);
    }
    if headers.contains_key("x-oo-user") {
        return Err(AppError::Unauthorized);
    }
    let user_header = headers
        .get("x-studio-user")
        .ok_or(AppError::Unauthorized)?;
    let user_num = user_header
        .to_str()
        .ok()
        .and_then(|s| s.trim().parse::<u64>().ok())
        .filter(|id| *id > 0)
        .ok_or(AppError::Unauthorized)?;
    let tenant_id = parse_studio_tenant(headers)?;
    let actor_id = format!("studio-{user_num}");
    Ok(Some(AuthenticatedActor {
        user_id: actor_id.clone(),
        username: actor_id,
        display_name: format!("Studio 用户 {user_num}"),
        email: None,
        tenant_id: Some(tenant_id.clone()),
        tenant_code: Some(tenant_id),
        tenant_type: Some("studio".to_string()),
        org_id: None,
        apps: vec!["office".to_string()],
        roles: vec!["editor".to_string()],
    }))
}

pub fn stamp_studio_response_headers(headers: &mut HeaderMap) {
    headers.insert(
        STUDIO_GATEWAY_HEADER,
        HeaderValue::from_static(STUDIO_GATEWAY_VERSION),
    );
    headers.insert(
        header::CACHE_CONTROL,
        HeaderValue::from_static("private, no-store"),
    );
}

#[cfg(test)]
mod tests {
    use super::*;
    use axum::http::HeaderValue;

    #[test]
    fn validates_secret_format() {
        assert!(!valid_secret("short"));
        assert!(!valid_secret(&" ".repeat(32)));
        assert!(valid_secret(&"s".repeat(32)));
    }

    #[test]
    fn verifies_studio_gateway_headers_and_rejects_spoofing() {
        let secret = "a".repeat(32);
        let mut headers = HeaderMap::new();
        headers.insert(
            header::AUTHORIZATION,
            HeaderValue::from_str(&format!("Bearer {secret}")).unwrap(),
        );
        headers.insert("x-studio-user", HeaderValue::from_static("42"));

        let actor = verify_studio_headers(&secret, &headers)
            .unwrap()
            .expect("should authenticate studio principal");
        assert_eq!(actor.user_id, "studio-42");
        assert_eq!(actor.tenant_id.as_deref(), Some("studio"));

        // Spoofed x-oo-user must be rejected
        headers.insert("x-oo-user", HeaderValue::from_static("evil"));
        assert!(verify_studio_headers(&secret, &headers).is_err());

        // Non-matching bearer token falls through (Ok(None)) for Core OIDC JWT check
        let mut jwt_headers = HeaderMap::new();
        jwt_headers.insert(
            header::AUTHORIZATION,
            HeaderValue::from_static("Bearer eyJhbGciOiJSUzI1NiJ9.payload.sig"),
        );
        assert!(verify_studio_headers(&secret, &jwt_headers)
            .unwrap()
            .is_none());
    }
}
