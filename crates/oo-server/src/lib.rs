//! open-office 的 API 服务。
//!
//! 当前提供统一 Artifact 的导入、列表、snapshot/revision、事务与导出边界。
//! 各 Artifact engine 通过同一资源层接入，尚未实现的命令能力会返回稳定的能力错误。

mod agent_context;
mod artifact_folders;
mod artifact_notifications;
pub mod artifact_routes;
mod artifact_search;
mod artifact_security;
mod artifact_spaces;
mod artifact_views;
pub mod asset_lifetime;
pub mod auth;
mod collection;
pub use collection::reminders_worker;
pub mod db;
pub mod directory_age;
pub mod doc_import;
mod document_protection;
#[path = "routes.rs"]
pub mod document_support;
#[cfg(feature = "encrypted-storage")]
pub mod encrypted_copy;
pub mod error;
pub mod events;
pub mod mindmap_support;
pub mod organization;
mod ownership;
mod pdf_preview;
pub mod presence;
pub mod presentation_locks;
pub mod presentation_migration;
pub mod presentation_support;
pub mod projection;
pub mod request_context;
pub mod review;
mod revision_copy;
mod revision_restore;
mod smart_automation;
mod smart_reference;
mod spreadsheet_cell_history;
mod spreadsheet_filter_views;
mod spreadsheet_imports;
mod spreadsheet_protection;
pub mod spreadsheet_support;
mod storage_cipher;
pub mod store;
pub mod studio;
pub mod transaction_kernel;
pub mod translate;
mod watermarked_export;
pub mod whiteboard_support;
pub mod write_lock;

use std::sync::Arc;

use axum::extract::DefaultBodyLimit;
use axum::http::{header, HeaderName, HeaderValue, Method};
use axum::routing::{get, post, put};
use axum::Router;
use sqlx::SqlitePool;
use tower_http::cors::CorsLayer;

use crate::store::BlobStore;
use oo_protocol::CAPABILITIES_PATH;

/// 处理器共享的应用状态。
#[derive(Clone)]
pub struct AppState {
    pub pool: SqlitePool,
    pub store: Arc<dyn BlobStore>,
    /// 本地 BlobStore 与 SQLite 之间没有分布式事务。单机阶段先串行化可冲突的写入，
    /// 让「检查版本 → 写内容 → 推进版本」成为一个一致的临界区。
    pub write_lock: Arc<write_lock::WriteLock>,
    /// Ephemeral collaboration state. Never write this into SQLite/blob storage.
    pub presence: Arc<tokio::sync::Mutex<presence::PresenceStore>>,
    /// Stateless AgentBuff Core OIDC RS256 JWKS verifier & public client metadata.
    pub oidc: Arc<auth::CoreOidcVerifier>,
    /// Deployment policy, never writable through an artifact's sharing dialog.
    pub enforce_watermark: bool,
    /// Restrict authenticated routes to the currently published roster.
    pub require_directory_member: bool,
    pub directory_age: Option<Arc<directory_age::DirectoryAge>>,
}

const MAX_UPLOAD_BODY_BYTES: usize = 32 * 1024 * 1024;
const MAX_JSON_BODY_BYTES: usize = 8 * 1024 * 1024;

// A URL may return a different projection after a tenant, ACL or roster change.
// Apply outside authentication so rejected requests cannot be reused either.
async fn private_response(mut response: axum::response::Response) -> axum::response::Response {
    response.headers_mut().insert(
        axum::http::header::CACHE_CONTROL,
        axum::http::HeaderValue::from_static("private, no-store"),
    );
    response
}

/// 组装路由。
///
/// 独立成函数是为了让集成测试能直接拿到 `Router` 用 `tower::ServiceExt::oneshot`
/// 发请求，不必真的监听端口。
pub fn build_router(state: AppState) -> Router {
    router_with_cache(state, None)
}

/// Opt-in only. Run during serialized startup with the same encrypted data
/// directory, issuer and cache directory on each local Office instance.
/// Drain and close the returned cache pool alongside the main pool on exit.
pub async fn build_shared_review_router(
    state: AppState,
    data: &std::path::Path,
    cache: &std::path::Path,
) -> Result<(Router, SqlitePool), Box<dyn std::error::Error>> {
    let shared =
        agent_context::shared::Shared::open(data, cache, state.oidc.public_config()).await?;
    let pool = shared.pool();
    Ok((router_with_cache(state, Some(shared)), pool))
}

fn router_with_cache(state: AppState, shared: Option<agent_context::shared::Shared>) -> Router {
    // 前端开发服务器固定使用 5174。不要用 Any：它会把本地 API 暴露给任意网页，
    // 也会让后续接入真实认证时很难发现跨源边界已经失守。
    let cors = CorsLayer::new()
        .allow_origin([
            HeaderValue::from_static("http://127.0.0.1:5174"),
            HeaderValue::from_static("http://localhost:5174"),
            HeaderValue::from_static("http://127.0.0.1:8000"),
            HeaderValue::from_static("http://localhost:8000"),
        ])
        .allow_methods([
            Method::GET,
            Method::POST,
            Method::PATCH,
            Method::PUT,
            Method::DELETE,
        ])
        .allow_headers([
            header::AUTHORIZATION,
            header::ACCEPT,
            header::CONTENT_TYPE,
            header::IF_MATCH,
            header::IF_NONE_MATCH,
            HeaderName::from_static("x-transaction-id"),
            HeaderName::from_static("idempotency-key"),
            HeaderName::from_static("x-request-id"),
        ])
        // Revision-safe projection polling is useful to browser SDKs and
        // agent adapters alike.  The body still carries `revision`, while
        // these headers enable standard conditional GET without inventing a
        // second transport protocol.
        .expose_headers([
            header::ETAG,
            header::CONTENT_DISPOSITION,
            HeaderName::from_static("x-artifact-revision"),
            HeaderName::from_static("x-request-id"),
        ]);

    let public_routes = Router::new()
        .route("/api/health", get(document_support::health))
        .route(CAPABILITIES_PATH, get(artifact_routes::capabilities))
        .route("/api/auth/config", get(auth::config))
        .route_layer(axum::middleware::from_fn_with_state(
            state.clone(),
            auth::stamp_public_studio_gateway,
        ));

    let agent_routes = Router::new()
        .route(
            "/api/artifacts/{id}/agent-context",
            post(agent_context::issue).layer(DefaultBodyLimit::max(32 * 1024)),
        )
        .route(
            "/api/office-context/consume",
            post(agent_context::consume).layer(DefaultBodyLimit::max(128)),
        )
        .route(
            "/api/office-context/proposals/{request}",
            get(agent_context::proposals::status)
                .post(agent_context::proposals::offer)
                .layer(DefaultBodyLimit::max(8192)),
        )
        .route(
            "/api/artifacts/{id}/agent-proposals",
            get(agent_context::proposals::list),
        )
        .route(
            "/api/artifacts/{id}/agent-proposals/{request}/{decision}",
            post(agent_context::proposals::decide),
        )
        .route(
            artifact_routes::ARTIFACT_META_PATH,
            get(artifact_routes::meta)
                .patch(artifact_routes::patch)
                .delete(agent_context::delete_artifact),
        )
        .layer(axum::Extension(agent_context::proposals::Offers::new(
            shared.clone(),
        )))
        .layer(axum::Extension(agent_context::Inbox::new(shared)));

    let protected_routes = Router::new()
        .merge(agent_routes)
        .route("/api/auth/me", get(auth::me))
        .route("/api/translate", post(translate::translate))
        .route(
            "/api/artifacts/{id}/views",
            get(artifact_views::list)
                .put(artifact_views::set_enabled)
                .post(artifact_views::record)
                .delete(artifact_views::clear)
                .layer(DefaultBodyLimit::max(1024)),
        )
        .route("/api/artifacts/{id}/events", get(events::list))
        .route("/api/artifacts/{id}/event-stream", get(events::stream))
        .route("/api/artifacts/{id}/presence", get(presence::list))
        .route(
            "/api/artifacts/{id}/presence/{session_id}/slide-lock",
            axum::routing::put(presentation_locks::acquire)
                .delete(presentation_locks::release)
                .layer(DefaultBodyLimit::max(1024)),
        )
        .route(
            "/api/artifacts/{id}/presence/{session_id}",
            axum::routing::put(presence::put).delete(presence::leave),
        )
        .route(
            "/api/artifacts/{id}/reviews",
            get(review::list).post(review::create_comment),
        )
        .route(
            "/api/artifacts/{id}/suggestions",
            post(review::create_suggestion),
        )
        .route(
            "/api/artifacts/{id}/reviews/{thread_id}",
            axum::routing::patch(review::update).delete(review::delete_pdf_review),
        )
        .route(
            "/api/artifacts/{id}/reviews/{thread_id}/messages",
            post(review::reply),
        )
        .route("/api/artifacts/{id}/outline", get(projection::outline))
        .route(
            "/api/artifacts/{id}/toc",
            get(projection::table_of_contents),
        )
        .route("/api/artifacts/{id}/blocks", get(projection::blocks))
        .route(
            "/api/artifacts/{id}/presentation/outline",
            get(projection::presentation_outline),
        )
        .route(
            "/api/artifacts/{id}/presentation/slides/{slide_id}",
            get(projection::presentation_slide),
        )
        .route(
            "/api/artifacts/{id}/presentation/slides/{slide_id}/nodes/{node_id}",
            get(projection::presentation_node),
        )
        .route(
            "/api/artifacts/{id}/projection/{kind}",
            get(projection::artifact_projection),
        )
        .route(
            "/api/artifacts/{id}/blocks/{block_id}",
            get(projection::block),
        )
        .route(
            "/api/artifacts/notifications",
            get(artifact_notifications::list).patch(artifact_notifications::mark_seen),
        )
        .route(
            "/api/artifacts/spaces",
            get(artifact_spaces::list).post(artifact_spaces::create),
        )
        .route(
            "/api/artifacts/spaces/{space_id}",
            axum::routing::patch(artifact_spaces::change),
        )
        // Canonical Artifact resource. There is intentionally no `/api/docs`
        // alias: clients choose the artifact resource and the persisted kind
        // selects the engine boundary.
        .route(
            artifact_routes::ARTIFACTS_PATH,
            get(artifact_routes::list)
                .layer(axum::Extension(artifact_search::SearchIndex::default()))
                .post(artifact_routes::create),
        )
        .route(
            "/api/artifacts/folders",
            get(artifact_folders::list).post(artifact_folders::create),
        )
        .route(
            "/api/artifacts/folders/{folder_id}",
            axum::routing::patch(artifact_folders::edit).delete(artifact_folders::remove),
        )
        .route(
            "/api/artifacts/{id}/folder",
            put(artifact_folders::move_file),
        )
        .route(
            artifact_routes::ARTIFACT_IMPORT_PATH,
            post(artifact_routes::import).layer(DefaultBodyLimit::max(MAX_UPLOAD_BODY_BYTES)),
        )
        .route(
            "/api/artifacts/{id}/cloud-files",
            get(artifact_routes::cloud_files::list),
        )
        .route(
            "/api/artifacts/{id}/assets/from-cloud",
            post(artifact_routes::cloud_files::stage).layer(DefaultBodyLimit::max(8192)),
        )
        .route(
            artifact_routes::ARTIFACT_ASSETS_PATH,
            get(artifact_routes::list_assets)
                .post(artifact_routes::upload_asset)
                // The per-file limit excludes multipart boundaries and field headers.
                .layer(DefaultBodyLimit::max(MAX_UPLOAD_BODY_BYTES + 64 * 1024)),
        )
        .route(
            "/api/artifacts/{id}/document-protection",
            get(document_protection::get)
                .put(document_protection::put)
                .layer(DefaultBodyLimit::max(4096)),
        )
        .route(
            "/api/artifacts/{id}/collection",
            get(collection::manage)
                .put(collection::configure)
                .layer(DefaultBodyLimit::max(MAX_JSON_BODY_BYTES)),
        )
        .route(
            "/api/artifacts/collections/{form_id}/responses/{response_id}",
            get(collection::read_response).patch(collection::revise),
        )
        .route(
            "/api/artifacts/collections/{form_id}",
            get(collection::view).post(collection::answer),
        )
        .route(
            "/api/artifacts/{id}/spreadsheet-cell-history",
            get(spreadsheet_cell_history::get),
        )
        .route(
            "/api/artifacts/{id}/spreadsheet-filter-views",
            get(spreadsheet_filter_views::get).post(spreadsheet_filter_views::change),
        )
        .route(
            "/api/artifacts/{id}/spreadsheet-mention-candidates",
            post(review::spreadsheet_mentions::candidates),
        )
        .route(
            "/api/artifacts/{id}/spreadsheet-mentions",
            post(spreadsheet_support::mention_transaction),
        )
        .route(
            "/api/artifacts/{id}/spreadsheet-privacy-preview",
            post(spreadsheet_protection::preview),
        )
        .route(
            "/api/artifacts/{id}/spreadsheet-protections",
            get(spreadsheet_protection::get)
                .put(spreadsheet_protection::put)
                .patch(spreadsheet_protection::toggle),
        )
        .route(
            artifact_routes::ARTIFACT_ACCESS_PATH,
            get(artifact_routes::access),
        )
        .route(
            "/api/artifacts/{id}/security",
            get(artifact_security::get).put(artifact_security::put),
        )
        .route(
            "/api/artifacts/{id}/projection/mindmapPreview",
            get(artifact_routes::mindmap_preview),
        )
        .route(
            "/api/artifacts/{id}/ownership/approval",
            get(ownership::pending)
                .post(ownership::request)
                .put(ownership::decide),
        )
        .route(
            "/api/artifacts/{id}/ownership",
            get(ownership::get).put(ownership::put),
        )
        .route(
            "/api/artifacts/{id}/organization",
            get(organization::get).put(organization::put),
        )
        .route(
            artifact_routes::ARTIFACT_COLLABORATORS_PATH,
            get(artifact_routes::list_collaborators),
        )
        .route(
            artifact_routes::ARTIFACT_COLLABORATOR_PATH,
            put(artifact_routes::upsert_collaborator).delete(artifact_routes::delete_collaborator),
        )
        .route(
            artifact_routes::ARTIFACT_ASSET_PATH,
            get(artifact_routes::get_asset).delete(artifact_routes::delete_asset),
        )
        .route(
            artifact_routes::ARTIFACT_SNAPSHOT_PATH,
            get(artifact_routes::snapshot),
        )
        .route(
            artifact_routes::ARTIFACT_REVISIONS_PATH,
            get(artifact_routes::revisions),
        )
        .route(
            artifact_routes::ARTIFACT_REVISION_PATH,
            get(artifact_routes::revision),
        )
        .route(
            artifact_routes::ARTIFACT_REVISION_LABEL_PATH,
            put(artifact_routes::set_revision_label),
        )
        .route(
            artifact_routes::ARTIFACT_REVISION_COPY_PATH,
            post(artifact_routes::copy_revision),
        )
        .route(
            artifact_routes::ARTIFACT_REVISION_RESTORE_PATH,
            post(artifact_routes::restore_revision),
        )
        .route(
            artifact_routes::ARTIFACT_HISTORY_PATH,
            get(artifact_routes::history),
        )
        .route(
            artifact_routes::ARTIFACT_TRANSACTIONS_PATH,
            post(artifact_routes::transactions).layer(DefaultBodyLimit::max(MAX_JSON_BODY_BYTES)),
        )
        .route(
            "/api/artifacts/{id}/projection/pdf/{page}",
            get(pdf_preview::page),
        )
        .route(
            artifact_routes::ARTIFACT_SOURCE_PATH,
            get(artifact_routes::source),
        )
        .route(
            artifact_routes::ARTIFACT_EXPORT_PATH,
            get(artifact_routes::export),
        )
        .route_layer(axum::middleware::from_fn_with_state(
            state.clone(),
            auth::require_oidc_auth,
        ))
        .route_layer(axum::middleware::map_response(private_response));

    public_routes
        .merge(protected_routes)
        .layer(cors)
        .layer(axum::Extension(artifact_routes::LiveHeads::default()))
        .with_state(state)
}
