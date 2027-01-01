//! Canonical, polymorphic Artifact REST boundary.
//!
//! Resource names live here instead of being duplicated per editor product:
//! metadata, snapshots, revisions, transactions, source and exports all use
//! the same `/api/artifacts/{id}` hierarchy.  A route selects an engine from
//! the persisted `ArtifactKind`; it never infers a kind from a legacy path or
//! silently downgrades a spreadsheet/presentation to a document.

pub(crate) mod cloud_files;
mod live_heads;
mod output_access;
pub(crate) use output_access::{OutputAccess, SourceAccess};
mod sheet_snapshot;
mod sheet_updates;
pub(crate) use live_heads::Head as LiveHead;
pub use live_heads::LiveHeads;
pub(crate) use sheet_updates::Write as SheetWrite;
mod media;
mod whiteboard_exchange;

use axum::extract::{Multipart, Path, Query, State};
use axum::http::{header, HeaderMap, HeaderValue, StatusCode};
use axum::response::{IntoResponse, Response};
use axum::Json;
use base64::Engine as _;
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

use crate::auth::CurrentUser;
use crate::db::{self, ArtifactKind, ArtifactMeta, NewArtifact};
use crate::document_support;
use crate::error::AppError;
use crate::AppState;
use oo_document::document_command_registry;
use oo_mindmap::{
    export_html as export_mindmap_html, export_pdf, export_svg, mindmap_command_registry,
    parse_mindmap_exchange, write_mindmap_exchange, MindmapExchangeAsset, MindmapExchangeEnvelope,
    MindmapPdfMode, MindmapPdfOptions, MindmapPdfOrientation, MindmapPdfPaper,
};
use oo_presentation::presentation_command_registry;
use oo_protocol::{
    ArtifactCapability, ArtifactCapabilityStatus, ArtifactCommandCapability,
    ArtifactFeatureCapabilities, ArtifactTransportCapability, CapabilityCatalog, DomainEventRecord,
    SnapshotEnvelope, CAPABILITY_CONTRACT_VERSION, CURRENT_PROTOCOL_VERSION,
};
use oo_schema::{
    ArtifactEnvelope, ArtifactPayload, AssetReferenceSource, BlockData, DocumentModel,
    SheetMetadata, SheetModel, SpreadsheetMetadata, SpreadsheetModel,
};
use oo_spreadsheet::spreadsheet_command_registry;
use oo_whiteboard::whiteboard_command_registry;

const MAX_UPLOAD_BYTES: usize = 32 * 1024 * 1024;

/// Adapter-neutral imported media.  Importers return bytes outside their
/// canonical Artifact payload; this is the single bridge that persists those
/// bytes through the Artifact asset service rather than embedding them in a
/// Deck/Document snapshot.
#[derive(Debug, Clone)]
struct ImportedBinaryAsset {
    asset_id: String,
    content_type: String,
    file_name: String,
    bytes: Vec<u8>,
}

/// Stable paths used by the canonical Artifact API.
pub const ARTIFACTS_PATH: &str = "/api/artifacts";
pub const ARTIFACT_IMPORT_PATH: &str = "/api/artifacts/import";
pub const ARTIFACT_META_PATH: &str = "/api/artifacts/{id}";
pub const ARTIFACT_SNAPSHOT_PATH: &str = "/api/artifacts/{id}/snapshot";
pub const ARTIFACT_REVISIONS_PATH: &str = "/api/artifacts/{id}/revisions";
pub const ARTIFACT_REVISION_PATH: &str = "/api/artifacts/{id}/revisions/{version}";
pub const ARTIFACT_REVISION_LABEL_PATH: &str = "/api/artifacts/{id}/revisions/{version}/label";
pub const ARTIFACT_REVISION_COPY_PATH: &str = "/api/artifacts/{id}/revisions/{version}/copy";
pub const ARTIFACT_REVISION_RESTORE_PATH: &str = "/api/artifacts/{id}/revisions/{version}/restore";
pub const ARTIFACT_HISTORY_PATH: &str = "/api/artifacts/{id}/history";
pub const ARTIFACT_TRANSACTIONS_PATH: &str = "/api/artifacts/{id}/transactions";
pub const ARTIFACT_SOURCE_PATH: &str = "/api/artifacts/{id}/source";
pub const ARTIFACT_EXPORT_PATH: &str = "/api/artifacts/{id}/export/{format}";
pub const ARTIFACT_ACCESS_PATH: &str = "/api/artifacts/{id}/access";
pub const ARTIFACT_COLLABORATORS_PATH: &str = "/api/artifacts/{id}/collaborators";
pub const ARTIFACT_COLLABORATOR_PATH: &str = "/api/artifacts/{id}/collaborators/{userId}";
pub const ARTIFACT_ASSETS_PATH: &str = "/api/artifacts/{id}/assets";
pub const ARTIFACT_ASSET_PATH: &str = "/api/artifacts/{id}/assets/{asset_id}";

/// `GET /api/capabilities` is the single machine-readable discovery document
/// for agents, SDKs and MCP adapters. It lists only commands that the current
/// server can dispatch; future Artifact kinds remain explicit namespaces with
/// an empty command set rather than speculative pseudo-capabilities.
pub async fn capabilities() -> Json<CapabilityCatalog> {
    Json(CapabilityCatalog {
        protocol_version: CURRENT_PROTOCOL_VERSION,
        contract_version: CAPABILITY_CONTRACT_VERSION,
        transport: ArtifactTransportCapability {
            snapshot_endpoint: "/api/artifacts/{artifactId}/snapshot".into(),
            transaction_endpoint: "/api/artifacts/{artifactId}/transactions".into(),
            revision_header: "If-Match".into(),
            idempotency_header: "x-transaction-id".into(),
        },
        artifacts: vec![
            ArtifactCapability {
                kind: ArtifactKind::Document,
                namespace: "document".into(),
                features: ArtifactFeatureCapabilities {
                    edit: ArtifactCapabilityStatus::Stable,
                    history: ArtifactCapabilityStatus::Stable,
                    projection: ArtifactCapabilityStatus::Stable,
                    import: ArtifactCapabilityStatus::Stable,
                    export: ArtifactCapabilityStatus::Preview,
                    assets: ArtifactCapabilityStatus::Stable,
                    presence: ArtifactCapabilityStatus::Preview,
                },
                commands: document_command_capabilities(),
            },
            ArtifactCapability {
                kind: ArtifactKind::Spreadsheet,
                namespace: "spreadsheet".into(),
                features: ArtifactFeatureCapabilities {
                    edit: ArtifactCapabilityStatus::Stable,
                    history: ArtifactCapabilityStatus::Stable,
                    projection: ArtifactCapabilityStatus::Stable,
                    import: ArtifactCapabilityStatus::Preview,
                    export: ArtifactCapabilityStatus::Preview,
                    assets: ArtifactCapabilityStatus::Preview,
                    presence: ArtifactCapabilityStatus::Preview,
                },
                commands: spreadsheet_command_capabilities(),
            },
            ArtifactCapability {
                kind: ArtifactKind::Presentation,
                namespace: "presentation".into(),
                features: ArtifactFeatureCapabilities {
                    edit: ArtifactCapabilityStatus::Stable,
                    history: ArtifactCapabilityStatus::Stable,
                    projection: ArtifactCapabilityStatus::Stable,
                    import: ArtifactCapabilityStatus::Preview,
                    export: ArtifactCapabilityStatus::Preview,
                    assets: ArtifactCapabilityStatus::Stable,
                    presence: ArtifactCapabilityStatus::Preview,
                },
                commands: presentation_command_capabilities(),
            },
            ArtifactCapability {
                kind: ArtifactKind::Mindmap,
                namespace: "mindmap".into(),
                features: ArtifactFeatureCapabilities {
                    edit: ArtifactCapabilityStatus::Stable,
                    history: ArtifactCapabilityStatus::Stable,
                    projection: ArtifactCapabilityStatus::Stable,
                    import: ArtifactCapabilityStatus::Stable,
                    export: ArtifactCapabilityStatus::Stable,
                    assets: ArtifactCapabilityStatus::Stable,
                    presence: ArtifactCapabilityStatus::Preview,
                },
                commands: mindmap_command_capabilities(),
            },
            ArtifactCapability {
                kind: ArtifactKind::Whiteboard,
                namespace: "whiteboard".into(),
                features: ArtifactFeatureCapabilities {
                    edit: ArtifactCapabilityStatus::Stable,
                    history: ArtifactCapabilityStatus::Stable,
                    projection: ArtifactCapabilityStatus::Stable,
                    import: ArtifactCapabilityStatus::Unsupported,
                    export: ArtifactCapabilityStatus::Stable,
                    assets: ArtifactCapabilityStatus::Stable,
                    presence: ArtifactCapabilityStatus::Planned,
                },
                commands: whiteboard_command_capabilities(),
            },
        ],
    })
}

fn spreadsheet_command_capabilities() -> Vec<ArtifactCommandCapability> {
    // M0 单一事实源：目录由引擎的 spreadsheet_command_registry 派生，
    // 注册表测试保证每个条目都能反序列化为真实命令，杜绝 catalog 与
    // engine 命令面漂移。
    let mut commands = spreadsheet_command_registry()
        .into_iter()
        .map(|descriptor| ArtifactCommandCapability {
            type_id: descriptor.type_id.into(),
            scope: descriptor.scope.into(),
            requires_revision: true,
            supports_idempotency: true,
        })
        .collect::<Vec<_>>();
    // history 是 intent-only 命令（由 durable 命令日志重放实现），不属于
    // 引擎变体，但客户端必须能从 catalog 发现撤销/重做入口。
    commands.push(ArtifactCommandCapability {
        type_id: "spreadsheet.history".into(),
        scope: "spreadsheet.sheet".into(),
        requires_revision: true,
        supports_idempotency: true,
    });
    commands
}

fn whiteboard_command_capabilities() -> Vec<ArtifactCommandCapability> {
    let mut commands = whiteboard_command_registry()
        .iter()
        .map(|descriptor| ArtifactCommandCapability {
            type_id: descriptor.type_id.into(),
            scope: descriptor.scope.into(),
            requires_revision: true,
            supports_idempotency: true,
        })
        .collect::<Vec<_>>();
    commands.push(ArtifactCommandCapability {
        type_id: oo_protocol::WHITEBOARD_HISTORY_TYPE_ID.into(),
        scope: "whiteboard.scene".into(),
        requires_revision: true,
        supports_idempotency: true,
    });
    commands
}

fn mindmap_command_capabilities() -> Vec<ArtifactCommandCapability> {
    let mut commands = mindmap_command_registry()
        .into_iter()
        .map(|descriptor| ArtifactCommandCapability {
            type_id: descriptor.type_id.into(),
            scope: descriptor.scope.into(),
            requires_revision: true,
            supports_idempotency: true,
        })
        .collect::<Vec<_>>();
    // History is an intent resolved from the durable transaction journal,
    // rather than an editable graph command.
    commands.push(ArtifactCommandCapability {
        type_id: "mindmap.history".into(),
        scope: "mindmap.graph".into(),
        requires_revision: true,
        supports_idempotency: true,
    });
    commands
}

fn document_command_capabilities() -> Vec<ArtifactCommandCapability> {
    let mut commands = document_command_registry()
        .iter()
        .map(|descriptor| ArtifactCommandCapability {
            type_id: descriptor.type_id.into(),
            scope: descriptor.scope.into(),
            requires_revision: true,
            supports_idempotency: true,
        })
        .collect::<Vec<_>>();
    commands.push(ArtifactCommandCapability {
        type_id: "document.history".into(),
        scope: "document.history".into(),
        requires_revision: true,
        supports_idempotency: true,
    });
    commands
}

/// The capability catalog intentionally mirrors only concrete variants in
/// `PresentationCommand` plus the server-authoritative history intent. In
/// particular it does not advertise renderer gestures or generic patches.
fn presentation_command_capabilities() -> Vec<ArtifactCommandCapability> {
    let mut commands = presentation_command_registry()
        .iter()
        .map(|descriptor| ArtifactCommandCapability {
            type_id: descriptor.type_id.into(),
            scope: descriptor.scope.into(),
            requires_revision: true,
            supports_idempotency: true,
        })
        .collect::<Vec<_>>();
    commands.push(ArtifactCommandCapability {
        type_id: "presentation.history".into(),
        scope: "presentation.history".into(),
        requires_revision: true,
        supports_idempotency: true,
    });
    commands
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactList {
    pub artifacts: Vec<ArtifactMeta>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct UpsertCollaboratorRequest {
    pub role: String,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CreateArtifactRequest {
    pub kind: ArtifactKind,
    pub title: Option<String>,
    template: Option<TemplateSource>,
    folder_id: Option<String>,
    space_id: Option<String>,
    space_folder_id: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct TemplateSource {
    template_id: String,
    transaction_id: String,
}

pub use crate::artifact_search::{ArtifactListQuery, SearchIndex};

#[derive(Serialize)]
struct LinkTargets {
    targets: Vec<LinkTarget>,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct LinkTarget {
    #[serde(flatten)]
    access: ArtifactAccess,
    #[serde(skip_serializing_if = "Option::is_none")]
    starred: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    last_viewed_at: Option<String>,
}

/// The default owner list and its offline cache must not include collaborators' files.
pub async fn list(
    State(state): State<AppState>,
    user: CurrentUser,
    Query(query): Query<ArtifactListQuery>,
    axum::Extension(index): axum::Extension<SearchIndex>,
) -> Result<Response, AppError> {
    if query.scope.as_deref() == Some("search") {
        return crate::artifact_search::search(&state, &user, query, &index).await;
    }
    if query.scope.as_deref() == Some("linkable") {
        // Only the requesting user's opt-in visits may be surfaced, and only
        // for targets still present in their authorized file list.
        let mut visits: HashMap<String, String> = sqlx::query_as::<_, (String, String)>(
            "SELECT v.artifact_id, MAX(v.viewed_at) FROM artifact_views v
             JOIN artifact_view_settings s ON s.artifact_id=v.artifact_id
             WHERE v.viewer_id=? AND s.enabled=1 GROUP BY v.artifact_id",
        )
        .bind(&user.id)
        .fetch_all(&state.pool)
        .await?
        .into_iter()
        .collect();
        let targets = db::linkable_artifacts(&state.pool, &user.tenant_id, &user.id)
            .await?
            .into_iter()
            .map(|(meta, role)| {
                Ok(LinkTarget {
                    starred: (role == "owner" && meta.starred).then_some(true),
                    last_viewed_at: visits.remove(&meta.id),
                    access: ArtifactAccess {
                        security: None,
                        watermark: None,
                        enforced_watermark: None,
                        artifact_id: meta.id,
                        title: meta.title,
                        kind: meta.kind,
                        role: if role == "owner" {
                            Role::Owner
                        } else {
                            Role::from_str(&role).ok_or(AppError::Forbidden)?
                        },
                    },
                })
            })
            .collect::<Result<_, AppError>>()?;
        return Ok((
            [(header::CACHE_CONTROL, "private, no-store")],
            Json(LinkTargets { targets }),
        )
            .into_response());
    }
    let artifacts = db::list_artifacts(&state.pool, &user.tenant_id, &user.id).await?;
    Ok(Json(ArtifactList { artifacts }).into_response())
}

/// `POST /api/artifacts` creates an empty model for the requested kind.
pub async fn create(
    State(state): State<AppState>,
    user: CurrentUser,
    Json(request): Json<CreateArtifactRequest>,
) -> Result<Response, AppError> {
    if let Some(source) = &request.template {
        if !crate::artifact_search::valid_template_id(&source.template_id)
            || source.transaction_id.trim().is_empty()
            || source.transaction_id.len() > 128
        {
            return Err(AppError::BadRequest("创建模板或事务标识无效".into()));
        }
    }
    let id = uuid::Uuid::new_v4().to_string();
    let payload = empty_payload(request.kind);
    let artifact = artifact_for(&id, 1, payload)?;
    let snapshot = serde_json::to_vec(&artifact)
        .map_err(|error| AppError::Internal(format!("序列化 Artifact 失败：{error}")))?;
    let title = request
        .title
        .as_deref()
        .map(str::trim)
        .filter(|title| !title.is_empty())
        .map(ToOwned::to_owned)
        .unwrap_or_else(|| default_title(request.kind).to_string());
    let source_key = format!("{id}/source.{}", source_extension(request.kind));
    let snapshot_key = document_support::artifact_snapshot_key(&id, 1);
    let _guard = state.write_lock.lock().await?;
    let result = async {
        state.store.put(&source_key, &[]).await?;
        state.store.put(&snapshot_key, &snapshot).await?;
        let events = [created_event(&id, request.kind, &user.id)];
        // Insert first, then index the exact snapshot in this write transaction.
        // A separate read-then-write transaction can race other SQLite writers.
        let mut tx = state.pool.begin().await?;
        let meta = db::insert_native_artifact(
            &mut tx,
            NewArtifact {
                id: &id,
                kind: request.kind,
                title: &title,
                owner_id: &user.id,
                tenant_id: &user.tenant_id,
                size: snapshot.len() as i64,
                source_key: &source_key,
                snapshot_key: &snapshot_key,
                events: &events,
            },
            &snapshot,
        )
        .await?;
        if let Some(folder) = &request.folder_id {
            crate::artifact_folders::place(&mut tx, &user, &id, folder).await?;
        }
        if let Some(space) = &request.space_id {
            crate::artifact_spaces::place(
                &mut tx,
                &user,
                &id,
                space,
                request.space_folder_id.as_deref(),
            )
            .await?;
        } else if request.space_folder_id.is_some() {
            return Err(AppError::BadRequest("缺少共享空间 ID".into()));
        }
        if let Some(source) = request.template {
            db::record_template_source(&mut tx, &id, &source.template_id, &source.transaction_id)
                .await?;
        }
        db::set_asset_references_in_transaction(
            &mut tx,
            &id,
            &snapshot_key,
            &artifact.payload.asset_references(),
        )
        .await?;
        tx.commit().await?;
        Ok::<_, AppError>(meta)
    }
    .await;
    if result.is_err() && matches!(db::get_artifact(&state.pool, &id).await, Ok(None)) {
        for key in [&source_key, &snapshot_key] {
            if let Err(error) = state.store.delete(key).await {
                tracing::warn!(%error, "无法清理未创建文件的存储对象");
            }
        }
    }
    let meta = result?;
    Ok((StatusCode::CREATED, Json(meta)).into_response())
}

/// `POST /api/artifacts/import` imports Office files plus Mindmap exchange formats.
pub async fn import(
    State(state): State<AppState>,
    user: CurrentUser,
    mut multipart: Multipart,
) -> Result<Response, AppError> {
    let mut file_name = None;
    let mut bytes = None;
    let mut folder_id = None;
    let mut space_id = None;
    let mut space_folder_id = None;
    let mut import_mode = ImportMode::Audit;
    while let Some(field) = multipart
        .next_field()
        .await
        .map_err(|error| AppError::BadRequest(format!("表单解析失败：{error}")))?
    {
        if field.name() == Some("file") {
            file_name = field.file_name().map(str::to_string);
            let data = field
                .bytes()
                .await
                .map_err(|error| AppError::BadRequest(format!("读取上传内容失败：{error}")))?;
            if data.len() > MAX_UPLOAD_BYTES {
                return Err(AppError::BadRequest(format!(
                    "文件超过 {} MB 的上限",
                    MAX_UPLOAD_BYTES / 1024 / 1024
                )));
            }
            bytes = Some(data);
        } else if field.name() == Some("spaceId") {
            space_id = Some(
                field
                    .text()
                    .await
                    .map_err(|_| AppError::BadRequest("无效的共享空间".into()))?,
            );
        } else if field.name() == Some("spaceFolderId") {
            space_folder_id = Some(
                field
                    .text()
                    .await
                    .map_err(|_| AppError::BadRequest("无效的空间目录".into()))?,
            );
        } else if field.name() == Some("folderId") {
            folder_id = Some(
                field
                    .text()
                    .await
                    .map_err(|_| AppError::BadRequest("无效的目标文件夹".into()))?,
            );
        } else if field.name() == Some("mode") {
            let value = field
                .text()
                .await
                .map_err(|error| AppError::BadRequest(format!("读取导入模式失败：{error}")))?;
            import_mode = match value.as_str() {
                "audit" => ImportMode::Audit,
                "strict" => ImportMode::Strict,
                _ => {
                    return Err(AppError::BadRequest(
                        "导入 mode 必须是 audit 或 strict".into(),
                    ))
                }
            };
        }
    }
    let bytes = bytes.ok_or_else(|| AppError::BadRequest("缺少 file 字段".into()))?;
    if bytes.is_empty() {
        return Err(AppError::BadRequest("上传内容为空".into()));
    }
    let file_name = file_name.ok_or_else(|| AppError::BadRequest("缺少文件名扩展名".into()))?;
    let kind = import_kind(&file_name)?;
    let id = uuid::Uuid::new_v4().to_string();
    let imported_assets: Vec<ImportedBinaryAsset>;
    let mut notes = Vec::new();
    let (payload, warnings) = match kind {
        ArtifactKind::Document => {
            let imported = if file_name.to_ascii_lowercase().ends_with(".doc") {
                crate::doc_import::import_doc_with_assets(&bytes, &id).await?
            } else {
                oo_docx::parse_docx_with_assets(&bytes, &id)?
            };
            let warnings = imported
                .loss_report
                .unsupported
                .iter()
                .map(|loss| format!("{}:{} — {}", loss.capability, loss.count, loss.detail))
                .collect();
            imported_assets = imported
                .assets
                .into_iter()
                .map(|asset| ImportedBinaryAsset {
                    asset_id: asset.asset_id,
                    content_type: asset.content_type,
                    file_name: asset.file_name,
                    bytes: asset.bytes,
                })
                .collect();
            (ArtifactPayload::Document(imported.document), warnings)
        }
        ArtifactKind::Spreadsheet => {
            let result = oo_xlsx::read_xlsx_with_report(&bytes)
                .map_err(|error| AppError::BadRequest(format!("XLSX 解析失败：{error}")))?;
            notes = result.notes;
            let mut warnings: Vec<String> = result
                .unsupported_parts
                .iter()
                .map(|loss| format!("{} — {}", loss.part, loss.reason))
                .collect();
            if !notes.is_empty() {
                warnings.push(format!("已导入 {} 条单元格批注，按纯文本归入导入者账号，不保留原作者、解决状态或提及通知。",notes.len()));
            }
            imported_assets = result
                .assets
                .into_iter()
                .map(|(asset_id, asset)| ImportedBinaryAsset {
                    asset_id,
                    content_type: asset.content_type,
                    file_name: asset.file_name,
                    bytes: asset.bytes,
                })
                .collect();
            (ArtifactPayload::Spreadsheet(result.model), warnings)
        }
        ArtifactKind::Presentation => {
            let imported = oo_pptx::parse_pptx_with_report(&bytes)
                .map_err(|error| AppError::BadRequest(format!("PPTX 解析失败：{error}")))?;
            require_lossless_pptx_import(&imported.loss_report)?;
            imported_assets = imported
                .assets
                .into_iter()
                .map(|asset| ImportedBinaryAsset {
                    file_name: presentation_asset_file_name(
                        &asset.asset.asset_id,
                        &asset.asset.mime_type,
                    ),
                    asset_id: asset.asset.asset_id,
                    content_type: asset.asset.mime_type,
                    bytes: asset.bytes,
                })
                .collect();
            (ArtifactPayload::Presentation(imported.deck), Vec::new())
        }
        ArtifactKind::Mindmap => {
            let imported = import_mindmap(&file_name, &bytes)?;
            imported_assets = imported.assets;
            (ArtifactPayload::Mindmap(imported.model), imported.warnings)
        }
        ArtifactKind::Whiteboard
            if file_name.to_ascii_lowercase().ends_with(".whiteboard.json") =>
        {
            let (model, assets) = whiteboard_exchange::decode(&bytes)?;
            imported_assets = assets;
            (ArtifactPayload::Whiteboard(model), Vec::new())
        }
        ArtifactKind::Whiteboard => {
            imported_assets = Vec::new();
            let source = bytes.clone();
            let pages = tokio::task::spawn_blocking(move || -> Result<usize, AppError> {
                if !source.starts_with(b"%PDF-") {
                    return Err(AppError::BadRequest("PDF 文件头无效".into()));
                }
                let pdf = lopdf::Document::load_mem(&source)
                    .map_err(|_| AppError::BadRequest("无法解析 PDF，请检查原件".into()))?;
                if pdf.is_encrypted() {
                    return Err(AppError::BadRequest("请先解除 PDF 密码保护".into()));
                }
                let pages = pdf.page_iter().take(2001).count();
                if !(1..=2000).contains(&pages) {
                    return Err(AppError::BadRequest("PDF 页数应为 1 至 2000".into()));
                }
                Ok(pages)
            })
            .await
            .map_err(|_| AppError::BadRequest("PDF 页面无效".into()))??;
            let mut el = oo_schema::SceneElement {
                id: "pdf-source".into(),
                type_id: "whiteboard.pdf".into(),
                ..Default::default()
            };
            el.attrs.insert("pages".into(), serde_json::json!(pages));
            (
                ArtifactPayload::Whiteboard(oo_schema::WhiteboardModel {
                    elements: vec![el],
                    ..Default::default()
                }),
                Vec::new(),
            )
        }
    };
    let artifact = artifact_for(&id, 1, payload)?;
    if import_mode == ImportMode::Strict && !warnings.is_empty() {
        return Err(AppError::UnsupportedCapability(format!(
            "strict 导入拒绝有损内容：{}",
            warnings.join("；")
        )));
    }
    let snapshot = serde_json::to_vec(&artifact)
        .map_err(|error| AppError::Internal(format!("序列化 Artifact 失败：{error}")))?;
    let source_key = format!("{id}/source.{}", import_source_extension(&file_name, kind));
    let snapshot_key = document_support::artifact_snapshot_key(&id, 1);
    let mut staged_keys = vec![source_key.clone(), snapshot_key.clone()];
    let _guard = state.write_lock.lock().await?;
    let result = async {
        state.store.put(&source_key, &bytes).await?;
        state.store.put(&snapshot_key, &snapshot).await?;
        let assets = stage_imported_assets(&state, &id, &imported_assets, &mut staged_keys).await?;
        let references = artifact.payload.asset_references();
        let title = title_from_file_name(&file_name, kind);
        let events = [created_event(&id, kind, &user.id)];
        let mut tx = state.pool.begin().await?;
        let meta = db::insert_artifact_in_transaction(
            &mut tx,
            NewArtifact {
                id: &id,
                kind,
                title: &title,
                owner_id: &user.id,
                tenant_id: &user.tenant_id,
                size: bytes.len() as i64,
                source_key: &source_key,
                snapshot_key: &snapshot_key,
                events: &events,
            },
        )
        .await?;
        if let Some(folder) = &folder_id {
            crate::artifact_folders::place(&mut tx, &user, &id, folder).await?;
        }
        if let Some(space) = &space_id {
            crate::artifact_spaces::place(&mut tx, &user, &id, space, space_folder_id.as_deref())
                .await?;
        } else if space_folder_id.is_some() {
            return Err(AppError::BadRequest("缺少共享空间 ID".into()));
        }
        register_blob_integrity(&mut tx, &id, &source_key, "source", &bytes).await?;
        register_blob_integrity(&mut tx, &id, &snapshot_key, "snapshot", &snapshot).await?;
        if let ArtifactPayload::Spreadsheet(model) = &artifact.payload {
            crate::review::xlsx::import(&mut tx, &id, &user, model, &notes).await?;
        }
        for asset in &assets {
            db::register_asset(&mut tx, asset).await?;
        }
        db::set_asset_references_in_transaction(&mut tx, &id, &snapshot_key, &references).await?;
        tx.commit().await?;
        Ok::<_, AppError>(meta)
    }
    .await;
    if result.is_err() && matches!(db::get_artifact(&state.pool, &id).await, Ok(None)) {
        // A failed COMMIT can leave its outcome uncertain. Clean up only
        // after a separate read confirms this import was never published.
        for key in staged_keys {
            if let Err(error) = state.store.delete(&key).await {
                tracing::warn!(%error, "无法清理导入失败的对象");
            }
        }
    }
    let meta = result?;
    Ok((
        StatusCode::CREATED,
        Json(ImportResponse {
            artifact: meta,
            warnings,
        }),
    )
        .into_response())
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ImportMode {
    Audit,
    Strict,
}

/// Online imports must never materialize a partial Presentation as if it were
/// a faithful editable deck.  The original upload is only persisted after the
/// complete canonical payload (including binary assets) has passed this gate.
///
/// The adapter's report is deliberately surfaced in the error instead of being
/// converted to a warning: callers can preserve the original PPTX externally
/// and retry once the missing typed capability exists.
fn require_lossless_pptx_import(report: &oo_pptx::PptxLossReport) -> Result<(), AppError> {
    if report.unsupported.is_empty() {
        return Ok(());
    }
    let details = report
        .unsupported
        .iter()
        .map(|item| format!("{} ({})", item.capability, item.part))
        .collect::<Vec<_>>()
        .join("，");
    Err(AppError::UnsupportedCapability(format!(
        "PPTX 导入包含尚不支持的内容，拒绝创建不完整的 Presentation：{details}"
    )))
}

/// DOCX receives only the currently rendered image, never a hidden recovery copy.
fn document_image_render_asset_ids(document: &DocumentModel) -> Vec<String> {
    let blocks = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect::<std::collections::HashMap<_, _>>();
    let mut references = Vec::new();
    fn visit(
        id: &str,
        blocks: &std::collections::HashMap<&str, &oo_schema::DocumentBlock>,
        references: &mut Vec<String>,
    ) {
        let Some(block) = blocks.get(id) else {
            return;
        };
        if let BlockData::Image(image) = &block.data {
            references.push(image.asset_id.clone());
        } else if let BlockData::Table(table) = &block.data {
            references.extend(
                table
                    .rows
                    .iter()
                    .flat_map(|row| &row.cells)
                    .flat_map(|cell| &cell.images)
                    .map(|image| image.asset_id.clone()),
            );
        }
        for child in &block.children {
            visit(child, blocks, references);
        }
    }
    for root in &document.root {
        visit(root, &blocks, &mut references);
    }
    references
}

async fn docx_assets_for_export(
    state: &AppState,
    artifact_id: &str,
    document: &DocumentModel,
) -> Result<Vec<oo_docx::DocxAsset>, AppError> {
    let mut assets = Vec::new();
    let mut loaded = HashSet::new();
    for asset_id in document_image_render_asset_ids(document) {
        if !loaded.insert(asset_id.clone()) {
            continue;
        }
        let asset = db::get_artifact_asset(&state.pool, artifact_id, &asset_id)
            .await?
            .ok_or_else(|| {
                AppError::Internal(format!(
                    "Document 引用了不存在的图片资产 {artifact_id}/{asset_id}"
                ))
            })?;
        let bytes =
            crate::store::get_verified(state.store.as_ref(), &asset.object_key, &asset.checksum)
                .await
                .map_err(|error| {
                    AppError::Internal(format!("读取 DOCX 图片资产 {asset_id} 失败：{error}"))
                })?;
        assets.push(oo_docx::DocxAsset {
            asset_id: asset.asset_id,
            content_type: asset.content_type,
            file_name: asset.file_name,
            bytes,
        });
    }
    Ok(assets)
}

/// Canonical Mindmap JSON is a portable exchange package rather than a copy
/// of the persisted Artifact envelope. It embeds only the verified image
/// closure and deliberately excludes artifact id, revision and view state.
async fn mindmap_exchange_for_export(
    state: &AppState,
    artifact_id: &str,
    model: &oo_schema::MindmapModel,
) -> Result<Vec<u8>, AppError> {
    let assets = mindmap_assets_for_export(state, artifact_id, model).await?;
    write_mindmap_exchange(&MindmapExchangeEnvelope::new(model.clone(), assets)).map_err(|error| {
        AppError::UnsupportedCapability(format!("生成 Mindmap JSON 失败：{error}"))
    })
}

/// Resolve only image objects in the requested immutable version. Bound the
/// encoded output by accounting for each placement, even if it reuses a blob.
async fn whiteboard_images_for_export(
    state: &AppState,
    artifact_id: &str,
    model: &oo_schema::WhiteboardModel,
) -> Result<HashMap<String, String>, AppError> {
    let mut images = HashMap::new();
    let mut remaining = 64 * 1024 * 1024usize;
    for el in model
        .elements
        .iter()
        .filter(|el| el.type_id == "whiteboard.image")
    {
        let Some(id) = el
            .attrs
            .get("assetId")
            .and_then(serde_json::Value::as_str)
            .map(str::trim)
            .filter(|id| !id.is_empty())
        else {
            continue;
        };
        let uri = match images.entry(id.to_owned()) {
            std::collections::hash_map::Entry::Occupied(entry) => entry.into_mut(),
            std::collections::hash_map::Entry::Vacant(entry) => {
                let asset = db::get_artifact_asset(&state.pool, artifact_id, id)
                    .await?
                    .ok_or_else(|| AppError::Internal("白板图片资源缺失".into()))?;
                let mime = asset
                    .content_type
                    .split(';')
                    .next()
                    .unwrap_or_default()
                    .trim()
                    .to_ascii_lowercase();
                if !matches!(
                    mime.as_str(),
                    "image/png"
                        | "image/jpeg"
                        | "image/gif"
                        | "image/webp"
                        | "image/svg+xml"
                        | "image/avif"
                        | "image/bmp"
                ) {
                    return Err(AppError::UnsupportedCapability(
                        "白板图片格式不支持嵌入导出".into(),
                    ));
                }
                let bytes = crate::store::get_verified(
                    state.store.as_ref(),
                    &asset.object_key,
                    &asset.checksum,
                )
                .await?;
                if bytes.len() as i64 != asset.size {
                    return Err(AppError::Internal("白板图片资源大小不一致".into()));
                }
                let mut uri = format!("data:{mime};base64,");
                base64::engine::general_purpose::STANDARD.encode_string(bytes, &mut uri);
                entry.insert(uri)
            }
        };
        remaining = remaining
            .checked_sub(uri.len())
            .ok_or_else(|| AppError::UnsupportedCapability("白板导出内嵌图片超过 64 MiB".into()))?;
    }
    Ok(images)
}

async fn mindmap_assets_for_export(
    state: &AppState,
    artifact_id: &str,
    model: &oo_schema::MindmapModel,
) -> Result<Vec<MindmapExchangeAsset>, AppError> {
    let mut assets = Vec::new();
    for reference in model.asset_references() {
        let stored = db::get_artifact_asset(&state.pool, artifact_id, &reference.asset_id)
            .await?
            .ok_or_else(|| {
                AppError::Internal(format!(
                    "Mindmap 引用了不存在的图片资产 {artifact_id}/{}",
                    reference.asset_id
                ))
            })?;
        let bytes =
            crate::store::get_verified(state.store.as_ref(), &stored.object_key, &stored.checksum)
                .await
                .map_err(|error| {
                    AppError::Internal(format!(
                        "读取 Mindmap 图片资产 {} 失败：{error}",
                        reference.asset_id
                    ))
                })?;
        assets.push(MindmapExchangeAsset {
            asset_id: stored.asset_id,
            file_name: safe_mindmap_asset_file_name(&stored.file_name, &reference.asset_id),
            content_type: stored.content_type,
            checksum: stored.checksum,
            data_base64: base64::engine::general_purpose::STANDARD.encode(bytes),
        });
    }
    Ok(assets)
}

fn safe_mindmap_asset_file_name(file_name: &str, asset_id: &str) -> String {
    let candidate = file_name
        .rsplit(['/', '\\'])
        .next()
        .unwrap_or_default()
        .trim();
    if candidate.is_empty() || candidate == "." || candidate == ".." || candidate.len() > 255 {
        format!("{asset_id}.bin")
    } else {
        candidate.to_string()
    }
}

/// Presentation export resolves image bytes through the Artifact asset store.
/// Deck only contains immutable asset metadata, never a data URI or renderer
/// cache, so missing bytes are a server integrity error rather than a lossy
/// PPTX export.
async fn presentation_asset_bytes(
    state: &AppState,
    artifact_id: &str,
    asset_ref: &oo_schema::presentation_v5::AssetRef,
) -> Result<Vec<u8>, AppError> {
    let asset = db::get_artifact_asset(&state.pool, artifact_id, &asset_ref.asset_id)
        .await?
        .ok_or_else(|| {
            AppError::Internal(format!(
                "Presentation 引用了不存在的图片资产 {artifact_id}/{}",
                asset_ref.asset_id
            ))
        })?;
    require_presentation_asset_matches_store(asset_ref, &asset)?;
    let bytes =
        crate::store::get_verified(state.store.as_ref(), &asset.object_key, &asset.checksum)
            .await
            .map_err(|error| {
                AppError::Internal(format!(
                    "读取 Presentation 图片资产 {} 失败：{error}",
                    asset_ref.asset_id
                ))
            })?;

    Ok(bytes)
}

// Handouts are standalone. Count each image placement against the encoded
// budget, but read only the referenced assets, once each, from this revision.
async fn presentation_html_images(
    state: &AppState,
    artifact_id: &str,
    deck: &oo_schema::presentation_v5::Deck,
) -> Result<HashMap<String, String>, AppError> {
    use oo_schema::presentation_v5::SceneNodeKind;
    let mut images = HashMap::new();
    let refs = deck
        .assets
        .iter()
        .map(|a| (a.asset_id.as_str(), a))
        .collect::<HashMap<_, _>>();
    let mut remaining = 64 * 1024 * 1024usize;
    for node in deck
        .slides
        .iter()
        .flat_map(|s| &s.nodes)
        .filter(|n| n.visible)
    {
        let SceneNodeKind::Image(image) = &node.kind else {
            continue;
        };
        let uri = match images.entry(image.asset_id.clone()) {
            std::collections::hash_map::Entry::Occupied(e) => e.into_mut(),
            std::collections::hash_map::Entry::Vacant(e) => {
                let asset_ref = refs
                    .get(image.asset_id.as_str())
                    .ok_or_else(|| AppError::Internal("幻灯片图片缺少资源记录".into()))?;
                let mime = asset_ref.mime_type.as_str();
                if !matches!(
                    mime,
                    "image/png"
                        | "image/jpeg"
                        | "image/gif"
                        | "image/webp"
                        | "image/avif"
                        | "image/svg+xml"
                ) {
                    return Err(AppError::UnsupportedCapability(
                        "幻灯片 HTML 暂不支持此图片格式".into(),
                    ));
                }
                let bytes = presentation_asset_bytes(state, artifact_id, asset_ref).await?;
                let mut uri = format!("data:{mime};base64,");
                base64::engine::general_purpose::STANDARD.encode_string(bytes, &mut uri);
                e.insert(uri)
            }
        };
        remaining = remaining.checked_sub(uri.len()).ok_or_else(|| {
            AppError::UnsupportedCapability("幻灯片导出内嵌图片超过 64 MiB".into())
        })?;
    }
    Ok(images)
}

async fn pptx_assets_for_export(
    state: &AppState,
    artifact_id: &str,
    deck: &oo_schema::presentation_v5::Deck,
) -> Result<oo_pptx::PptxAssetSource, AppError> {
    let mut assets = oo_pptx::PptxAssetSource::new();
    for asset_ref in &deck.assets {
        let bytes = presentation_asset_bytes(state, artifact_id, asset_ref).await?;
        assets.insert(asset_ref.asset_id.clone(), bytes);
    }
    Ok(assets)
}

/// A Presentation snapshot is an immutable declaration of the binary assets
/// it renders.  Looking up only by asset id would permit a corrupted snapshot
/// to export different bytes from the declared digest/MIME metadata.  Validate
/// the closure before the adapter sees the bytes.
fn require_presentation_asset_matches_store(
    asset_ref: &oo_schema::presentation_v5::AssetRef,
    stored: &db::ArtifactAsset,
) -> Result<(), AppError> {
    if asset_ref.digest != stored.checksum {
        return Err(AppError::Internal(format!(
            "Presentation asset {} 摘要与已验证存储不一致",
            asset_ref.asset_id
        )));
    }
    if asset_ref.mime_type != stored.content_type {
        return Err(AppError::Internal(format!(
            "Presentation asset {} MIME 类型与已验证存储不一致",
            asset_ref.asset_id
        )));
    }
    Ok(())
}

async fn stage_imported_assets(
    state: &AppState,
    artifact_id: &str,
    assets: &[ImportedBinaryAsset],
    staged_keys: &mut Vec<String>,
) -> Result<Vec<db::ArtifactAsset>, AppError> {
    let mut rows = Vec::with_capacity(assets.len());
    for asset in assets {
        let object_key = format!("{artifact_id}/assets/{}", asset.asset_id);
        staged_keys.push(object_key.clone());
        let digest =
            crate::store::put_verified(state.store.as_ref(), &object_key, &asset.bytes).await?;
        let now = chrono::Utc::now();
        let row = db::ArtifactAsset {
            artifact_id: artifact_id.into(),
            asset_id: asset.asset_id.clone(),
            object_key,
            content_type: asset.content_type.clone(),
            file_name: asset.file_name.clone(),
            checksum: digest.checksum,
            size: i64::try_from(digest.size)
                .map_err(|_| AppError::BadRequest("导入资产过大".into()))?,
            ref_count: 0,
            created_at: now,
            updated_at: now,
        };
        rows.push(row);
    }
    Ok(rows)
}

fn presentation_asset_file_name(asset_id: &str, mime_type: &str) -> String {
    let extension = match mime_type {
        "image/png" => "png",
        "image/jpeg" => "jpg",
        "image/gif" => "gif",
        "image/bmp" => "bmp",
        "image/tiff" => "tiff",
        "image/svg+xml" => "svg",
        _ => "bin",
    };
    format!("{asset_id}.{extension}")
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AssetList {
    pub assets: Vec<db::ArtifactAsset>,
}

/// `POST /api/artifacts/{id}/assets` stores one binary asset with a verified
/// SHA-256 digest. Assets are independent objects; the snapshot only stores
/// the stable asset id and never embeds bytes.
pub async fn upload_asset(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    mut multipart: Multipart,
) -> Result<Response, AppError> {
    authorize(&state, &user, &id, Role::Editor).await?;
    let mut file_name = None;
    let mut content_type = None;
    let mut bytes = None;
    while let Some(field) = multipart
        .next_field()
        .await
        .map_err(|error| AppError::BadRequest(format!("资产表单解析失败：{error}")))?
    {
        if field.name() == Some("file") {
            file_name = field.file_name().map(str::to_string);
            content_type = field.content_type().map(str::to_string);
            let data = field
                .bytes()
                .await
                .map_err(|error| AppError::BadRequest(format!("读取资产失败：{error}")))?;
            if data.len() > MAX_UPLOAD_BYTES {
                return Err(AppError::BadRequest(format!(
                    "资产超过 {} MB 的上限",
                    MAX_UPLOAD_BYTES / 1024 / 1024
                )));
            }
            bytes = Some(data);
        }
    }
    let bytes = bytes.ok_or_else(|| AppError::BadRequest("缺少 file 字段".into()))?;
    if bytes.is_empty() {
        return Err(AppError::BadRequest("资产内容为空".into()));
    }
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Editor).await?;
    store_asset(
        &state,
        id,
        file_name.unwrap_or_else(|| "asset.bin".into()),
        content_type.unwrap_or_else(|| "application/octet-stream".into()),
        &bytes,
    )
    .await
}

async fn store_asset(
    state: &AppState,
    id: String,
    file_name: String,
    content_type: String,
    bytes: &[u8],
) -> Result<Response, AppError> {
    let asset_id = uuid::Uuid::new_v4().to_string();
    let object_key = format!("{id}/assets/{asset_id}");
    let digest = crate::store::put_verified(state.store.as_ref(), &object_key, bytes).await?;
    let now = chrono::Utc::now();
    let asset = db::ArtifactAsset {
        artifact_id: id.clone(),
        asset_id: asset_id.clone(),
        object_key: object_key.clone(),
        content_type,
        file_name,
        checksum: digest.checksum.clone(),
        size: i64::try_from(digest.size).map_err(|_| AppError::BadRequest("资产过大".into()))?,
        ref_count: 0,
        created_at: now,
        updated_at: now,
    };
    let result = async {
        let mut tx = state.pool.begin().await?;
        db::register_asset(&mut tx, &asset).await?;
        tx.commit().await
    }
    .await;
    if let Err(error) = result {
        if matches!(
            db::get_artifact_asset(&state.pool, &id, &asset_id).await,
            Ok(None)
        ) {
            if let Err(cleanup) = state.store.delete(&object_key).await {
                tracing::warn!(%cleanup, "无法清理上传失败的对象");
            }
        }
        return Err(error.into());
    }
    Ok((StatusCode::CREATED, Json(asset)).into_response())
}

pub async fn list_assets(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<AssetList>, AppError> {
    let meta = authorize(&state, &user, &id, Role::Viewer).await?;
    crate::spreadsheet_protection::require_full_view(&state, &user, &meta).await?;
    Ok(Json(AssetList {
        assets: db::list_artifact_assets(&state.pool, &id).await?,
    }))
}

pub async fn get_asset(
    State(state): State<AppState>,
    method: axum::http::Method,
    headers: HeaderMap,
    user: CurrentUser,
    Path((id, asset_id)): Path<(String, String)>,
) -> Result<Response, AppError> {
    let meta = authorize(&state, &user, &id, Role::Viewer).await?;
    crate::spreadsheet_protection::require_full_view(&state, &user, &meta).await?;
    let asset = db::get_artifact_asset(&state.pool, &id, &asset_id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("资产 {asset_id} 不存在")))?;
    // Inline media must still render. Other attachments are downloads only.
    if !["image/", "video/", "audio/"]
        .iter()
        .any(|prefix| asset.content_type.starts_with(prefix))
    {
        if state.enforce_watermark {
            return Err(AppError::Forbidden);
        }
        crate::artifact_security::require_copy(&state, &user, &meta).await?;
    }
    let bytes =
        crate::store::get_verified(state.store.as_ref(), &asset.object_key, &asset.checksum)
            .await?;
    let body =
        if asset.content_type.starts_with("video/") || asset.content_type.starts_with("audio/") {
            media::response(&method, &headers, bytes)
        } else {
            bytes.into_response()
        };
    Ok((
        [
            (header::CACHE_CONTROL, "private, no-store".to_string()),
            (header::CONTENT_TYPE, asset.content_type),
            (
                header::CONTENT_DISPOSITION,
                document_support::uploaded_file_content_disposition(&asset.file_name),
            ),
        ],
        body,
    )
        .into_response())
}

pub async fn delete_asset(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, asset_id)): Path<(String, String)>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Editor).await?;
    let asset = db::get_artifact_asset(&state.pool, &id, &asset_id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("资产 {asset_id} 不存在")))?;
    if asset.ref_count > 0 {
        return Err(AppError::BadRequest(
            "资产仍被 snapshot 引用，不能删除".into(),
        ));
    }
    if !db::delete_artifact_asset(&state.pool, &id, &asset_id).await? {
        return Err(AppError::BadRequest(
            "资产仍被保留的 snapshot 引用，或历史引用索引尚未回填，不能删除".into(),
        ));
    }
    state.store.delete(&asset.object_key).await?;
    Ok(StatusCode::NO_CONTENT)
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ImportResponse {
    #[serde(flatten)]
    pub artifact: ArtifactMeta,
    pub warnings: Vec<String>,
}

/// `GET /api/artifacts/{id}`.
pub async fn meta(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<ArtifactMeta>, AppError> {
    Ok(Json(owned_meta(&state, &user, &id).await?))
}

/// `PATCH /api/artifacts/{id}`.
pub async fn patch(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(request): Json<document_support::PatchRequest>,
) -> Result<Json<ArtifactMeta>, AppError> {
    let _guard = state.write_lock.lock().await?;
    let mut meta = owned_meta(&state, &user, &id).await?;
    if let Some(title) = request.title {
        let title = title.trim();
        if title.is_empty() {
            return Err(AppError::BadRequest("标题不能为空".into()));
        }
        meta = db::rename_artifact(&state.pool, &id, title, request.expected_title.as_deref())
            .await?
            .ok_or(AppError::VersionConflict)?;
    }
    if let Some(starred) = request.starred {
        meta = db::set_artifact_starred(&state.pool, &id, starred).await?;
    }
    Ok(Json(meta))
}

/// `DELETE /api/artifacts/{id}`.
pub async fn delete(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    let meta = owned_meta(&state, &user, &id).await?;
    let keys = db::remove_owned_artifact(&state.pool, &meta)
        .await?
        .ok_or(AppError::VersionConflict)?;
    // IDs and object keys are never reused. A failed cleanup can be retried
    // by the existing orphan collector, but the deletion already committed.
    drop(_guard);
    for key in keys {
        if let Err(error) = state.store.delete(&key).await {
            tracing::warn!(%id, %key, %error, "文档已删除，遗留对象待回收");
        }
    }
    Ok(StatusCode::NO_CONTENT)
}

/// `GET /api/artifacts/{id}/snapshot`.
pub async fn snapshot(
    State(state): State<AppState>,
    axum::Extension(heads): axum::Extension<LiveHeads>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
) -> Result<Response, AppError> {
    // Shared grid sessions must not rebase in-flight writes onto a snapshot
    // whose privacy layout differs from the one used by the editor.
    let expected = headers
        .get("x-spreadsheet-protection-version")
        .map(|raw| {
            raw.to_str()
                .ok()
                .and_then(|s| s.parse::<i64>().ok())
                .ok_or_else(|| AppError::BadRequest("表格保护版本无效".into()))
        })
        .transpose()?;
    let (meta, blobs) = authorized_head(&state, &user, &id, Role::Viewer).await?;
    let (artifact, offline_owner) = if meta.kind == ArtifactKind::Spreadsheet {
        let (sheet, allow) =
            sheet_snapshot::project(&state, &heads, &user, meta, blobs, expected).await?;
        (sheet, Some(allow))
    } else {
        (read_head(&state, meta, blobs).await?.1, None)
    };
    let mut response = Json(SnapshotEnvelope {
        protocol_version: CURRENT_PROTOCOL_VERSION,
        artifact,
    })
    .into_response();
    if let Some(allow) = offline_owner {
        response.headers_mut().insert(
            "x-office-offline-copy",
            HeaderValue::from_static(if allow { "owner" } else { "deny" }),
        );
    }
    Ok(response)
}

/// `GET /api/artifacts/{id}/revisions`.
pub async fn revisions(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<Vec<document_support::SnapshotMeta>>, AppError> {
    document_support::list_snapshots(State(state), user, Path(id)).await
}

/// `GET /api/artifacts/{id}/revisions/{version}`.
pub async fn revision(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, version)): Path<(String, i64)>,
) -> Result<Json<SnapshotEnvelope>, AppError> {
    document_support::get_snapshot(State(state), user, Path((id, version))).await
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RevisionLabelRequest {
    // Require an explicit null to remove a name.
    #[serde(deserialize_with = "Option::deserialize")]
    name: Option<String>,
    expected_label_version: i64,
}

pub async fn set_revision_label(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, version)): Path<(String, i64)>,
    Json(request): Json<RevisionLabelRequest>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Editor).await?;
    let name = request.name.as_deref().map(str::trim);
    if request.expected_label_version < 0
        || name.is_some_and(|s| {
            s.is_empty() || s.chars().count() > 80 || s.chars().any(char::is_control)
        })
    {
        return Err(AppError::BadRequest(
            "版本名称应为 1 至 80 个字符，不能包含控制字符".into(),
        ));
    }
    if !db::set_revision_label(
        &state.pool,
        &id,
        version,
        request.expected_label_version,
        name,
        &user.id,
    )
    .await?
    {
        if db::get_artifact_snapshot(&state.pool, &id, version)
            .await?
            .is_none()
        {
            return Err(AppError::NotFound("指定的历史版本不存在".into()));
        }
        return Err(AppError::VersionConflict);
    }
    Ok(StatusCode::NO_CONTENT)
}

/// Create an independent Artifact from one retained immutable revision.
pub async fn copy_revision(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, version)): Path<(String, i64)>,
    headers: HeaderMap,
) -> Result<(StatusCode, Json<ArtifactMeta>), AppError> {
    let tx_id = crate::request_context::transaction_id(&headers)?;
    let _guard = state.write_lock.lock().await?;
    if state.enforce_watermark {
        return Err(AppError::Forbidden);
    }
    let copy = crate::revision_copy::copy(&state, &user, &id, version, &tx_id).await?;
    Ok((StatusCode::CREATED, Json(copy)))
}

/// `POST /api/artifacts/{id}/revisions/{version}/restore`.
pub async fn restore_revision(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, version)): Path<(String, i64)>,
    headers: HeaderMap,
) -> Result<Json<document_support::TransactionCommit>, AppError> {
    crate::revision_restore::restore(&state, &user, &id, version, &headers)
        .await
        .map(Json)
}

/// `GET /api/artifacts/{id}/history`.
pub async fn history(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<document_support::ArtifactHistoryState>, AppError> {
    document_support::history_state(State(state), user, Path(id)).await
}

/// `POST /api/artifacts/{id}/transactions`.
pub async fn transactions(
    State(state): State<AppState>,
    axum::Extension(heads): axum::Extension<LiveHeads>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    body: String,
) -> Result<Json<document_support::TransactionCommit>, AppError> {
    // 事务是写路径：editor 及以上（C4 授权分层）；owner 之外由协作者角色决定。
    let meta = authorize(&state, &user, &id, Role::Editor).await?;
    match meta.kind {
        ArtifactKind::Document => {
            document_support::submit_transaction(State(state), user, Path(id), headers, body).await
        }
        ArtifactKind::Presentation => {
            crate::presentation_support::submit_transaction(
                State(state),
                user,
                Path(id),
                headers,
                body,
            )
            .await
        }
        ArtifactKind::Mindmap => {
            crate::mindmap_support::submit_transaction(State(state), user, Path(id), headers, body)
                .await
        }
        ArtifactKind::Spreadsheet => {
            let mut write = heads.sheet_updates(&meta).begin();
            let response = crate::spreadsheet_support::submit_queued(
                state,
                user,
                id,
                headers,
                body,
                Some(&write),
            )
            .await?;
            if response.result.revision > meta.version as u64 {
                write.revision = response.result.revision;
            }
            Ok(response)
        }
        ArtifactKind::Whiteboard => {
            crate::whiteboard_support::submit_transaction(
                State(state),
                user,
                Path(id),
                headers,
                body,
            )
            .await
        }
    }
}

/// Check the registry binding even for identical bytes belonging to different artifacts.
pub(crate) async fn registered_bytes(
    state: &AppState,
    id: &str,
    key: &str,
    kind: &str,
) -> Result<Vec<u8>, AppError> {
    Ok(verified_object(state, id, key, kind).await?.0)
}

async fn verified_object(
    state: &AppState,
    id: &str,
    key: &str,
    kind: &str,
) -> Result<(Vec<u8>, String), AppError> {
    let integrity = db::get_blob_integrity(&state.pool, key)
        .await?
        .filter(|v| {
            v.artifact_id == id
                && v.object_kind == kind
                && !v.checksum.is_empty()
                && key.split('/').next() == Some(id)
        })
        .ok_or_else(|| AppError::Internal("文件归属或完整性记录无效".into()))?;
    let bytes = crate::store::get_verified(state.store.as_ref(), key, &integrity.checksum).await?;
    if bytes.len() as i64 != integrity.size {
        return Err(AppError::Internal("文件大小不一致".into()));
    }
    Ok((bytes, integrity.checksum))
}

pub(crate) async fn pdf_bytes(state: &AppState, id: &str, key: &str) -> Result<Vec<u8>, AppError> {
    let bytes = registered_bytes(state, id, key, "source").await?;
    if bytes.is_empty() {
        return Err(AppError::Internal("缺少 PDF 原件校验信息".into()));
    }
    Ok(bytes)
}

/// `GET /api/artifacts/{id}/source` returns the immutable uploaded source.
pub async fn source(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Response, AppError> {
    let meta = authorize(&state, &user, &id, Role::Viewer).await?;
    if state.enforce_watermark {
        return Err(AppError::Forbidden);
    }
    crate::artifact_security::require_copy(&state, &user, &meta).await?;
    crate::spreadsheet_protection::require_full_view(&state, &user, &meta).await?;
    let blobs = db::get_artifact_blob_keys(&state.pool, &id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("Artifact {id} 不存在")))?;
    let source_extension = source_extension_from_key(&blobs.source_key, meta.kind);
    let bytes = if source_extension == "pdf" {
        crate::pdf_preview::require_original(&state, &user, &meta).await?;
        pdf_bytes(&state, &id, &blobs.source_key).await?
    } else {
        registered_bytes(&state, &id, &blobs.source_key, "source").await?
    };
    // Reading and hashing the upload can overlap a permission change.
    let _guard = state.write_lock.lock().await?;
    let current = authorize(&state, &user, &id, Role::Viewer).await?;
    crate::artifact_security::require_copy(&state, &user, &current).await?;
    crate::spreadsheet_protection::require_full_view(&state, &user, &current).await?;
    if source_extension == "pdf" {
        crate::pdf_preview::require_original(&state, &user, &current).await?;
    }
    Ok((
        [
            (
                header::CONTENT_TYPE,
                source_content_type_for_extension(source_extension, meta.kind).to_string(),
            ),
            (header::CACHE_CONTROL, "private, no-store".to_string()),
            (
                header::CONTENT_DISPOSITION,
                document_support::download_content_disposition(&meta.title, source_extension),
            ),
        ],
        bytes,
    )
        .into_response())
}

/// `GET /api/artifacts/{id}/export/{format}` dispatches to the matching adapter.
#[derive(Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ArtifactExportQuery {
    page_id: Option<String>,
    version: Option<i64>,
    paper: Option<String>,
    orientation: Option<String>,
    mode: Option<String>,
    margin: Option<f32>,
    sheet_id: Option<String>,
    values_only: Option<bool>,
    include_comments: Option<bool>,
}

pub async fn export(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, format)): Path<(String, String)>,
    Query(query): Query<ArtifactExportQuery>,
) -> Result<Response, AppError> {
    let (meta, artifact, mut access) =
        OutputAccess::load(&state, &user, &id, query.version).await?;
    crate::artifact_security::require_copy(&state, &user, &meta).await?;
    let include_comments = query.include_comments.unwrap_or(false);
    if include_comments {
        if meta.kind != ArtifactKind::Spreadsheet
            || format != "xlsx"
            || query.values_only.is_some()
            || query.version.is_some()
            || query.sheet_id.is_some()
        {
            return Err(AppError::BadRequest(
                "仅当前整份 XLSX 工作簿支持包含批注".into(),
            ));
        }
        authorize(&state, &user, &id, Role::Owner).await?;
    }
    let stamped = format == "watermarkedPdf";
    if state.enforce_watermark && !stamped {
        return Err(AppError::Forbidden);
    }
    if stamped
        && (query.values_only.is_some() || query.sheet_id.is_some() || query.page_id.is_some())
    {
        return Err(AppError::BadRequest("水印 PDF 仅支持整份文件".into()));
    }
    let stamp = if stamped {
        crate::spreadsheet_protection::require_full_view(&state, &user, &meta).await?;
        Some(crate::watermarked_export::label(&state, &user, &meta).await?)
    } else {
        None
    };
    let format = if stamped {
        match meta.kind {
            ArtifactKind::Mindmap | ArtifactKind::Whiteboard => "pdf".to_owned(),
            _ => export_format(meta.kind).to_owned(),
        }
    } else {
        format
    };
    let values_only =
        (stamped && meta.kind == ArtifactKind::Spreadsheet) || query.values_only.unwrap_or(false);
    if query.values_only.is_some()
        && (meta.kind != ArtifactKind::Spreadsheet
            || format != "xlsx"
            || query.sheet_id.is_some()
            || query.version.is_some())
    {
        return Err(AppError::BadRequest(
            "valuesOnly 仅适用于当前整份工作簿的 XLSX 导出".into(),
        ));
    }
    let filename = if values_only {
        Some(format!("{}-仅值", meta.title))
    } else {
        query
            .version
            .map(|version| format!("{}-版本{version}", meta.title))
    };
    let original = matches!(&artifact.payload,ArtifactPayload::Whiteboard(board) if board.pdf_pages().is_some());
    if original && !stamped {
        if query.page_id.is_some() || !matches!(format.as_str(), "pdf" | "originalOrSvg") {
            return Err(AppError::BadRequest("请在在线 PDF 中按页导出图片".into()));
        }
        return source(State(state), user, Path(id)).await;
    }
    let format = if meta.kind == ArtifactKind::Whiteboard && format == "originalOrSvg" {
        "svg".to_string()
    } else {
        format
    };
    let expected = export_format(meta.kind);
    let allowed = format == expected
        || (meta.kind == ArtifactKind::Document
            && matches!(format.as_str(), "md" | "html" | "txt"))
        || (meta.kind == ArtifactKind::Spreadsheet
            && matches!(format.as_str(), "csv" | "tsv" | "html"))
        || (meta.kind == ArtifactKind::Presentation && matches!(format.as_str(), "html" | "md"))
        || (meta.kind == ArtifactKind::Mindmap
            && matches!(format.as_str(), "md" | "svg" | "pdf" | "html"))
        || (meta.kind == ArtifactKind::Whiteboard
            && matches!(format.as_str(), "svg" | "html" | "pdf"));
    if query.page_id.is_some()
        && (meta.kind != ArtifactKind::Whiteboard || !matches!(format.as_str(), "pdf" | "svg"))
    {
        return Err(AppError::BadRequest(
            "pageId 只适用于白板 SVG 或 PDF".into(),
        ));
    }
    if !allowed {
        return Err(AppError::BadRequest(format!(
            "Artifact 类型 {:?} 不支持导出为 .{}",
            meta.kind, format
        )));
    }
    let mut loss_header: Option<(&'static str, String)> = None;
    let bytes = if original {
        let keys = db::get_artifact_blob_keys(&state.pool, &id)
            .await?
            .ok_or(AppError::Forbidden)?;
        pdf_bytes(&state, &id, &keys.source_key).await?
    } else {
        match &artifact.payload {
            ArtifactPayload::Document(model) => match format.as_str() {
                "docx" => {
                    let assets = docx_assets_for_export(&state, &id, model).await?;
                    // DOCX keeps all text content; the report enumerates semantic
                    // approximations (todo state, link targets, containers) so clients
                    // can surface them instead of discovering silent data loss.
                    let exported = oo_docx::write_docx_with_report(model, &assets)
                        .map_err(|error| AppError::Internal(format!("生成 DOCX 失败：{error}")))?;
                    if let Some(summary) = exported.loss_report.header_summary() {
                        loss_header = Some(("x-docx-losses", summary));
                    }
                    exported.bytes
                }
                "md" => oo_document::export::export_markdown(model).into_bytes(),
                "html" => oo_document::export::export_html(model, &meta.title).into_bytes(),
                "txt" => oo_document::export::export_plain_text(model).into_bytes(),
                _ => unreachable!("format was validated above"),
            },
            ArtifactPayload::Spreadsheet(model) => {
                let linked = if values_only || matches!(format.as_str(), "tsv" | "csv" | "html") {
                    crate::spreadsheet_imports::linked_grid(
                        &state,
                        &user,
                        &meta,
                        model,
                        &mut access,
                    )
                    .await?
                } else {
                    None
                };
                match format.as_str() {
                    "xlsx" => {
                        let mut assets = std::collections::BTreeMap::new();
                        let mut total = 0i64;
                        for reference in model.asset_references() {
                            if assets.contains_key(&reference.asset_id) {
                                continue;
                            }
                            let row = db::get_artifact_asset(&state.pool, &id, &reference.asset_id)
                                .await?
                                .ok_or_else(|| AppError::BadRequest("工作表资源不存在".into()))?;
                            total = total.saturating_add(row.size);
                            if total > 192 * 1024 * 1024 {
                                return Err(AppError::BadRequest(
                                    "工作簿中的媒体超过 192 MB".into(),
                                ));
                            }
                            let bytes = crate::store::get_verified(
                                state.store.as_ref(),
                                &row.object_key,
                                &row.checksum,
                            )
                            .await?;
                            assets.insert(
                                reference.asset_id,
                                oo_xlsx::XlsxAsset {
                                    file_name: row.file_name,
                                    content_type: row.content_type,
                                    bytes: bytes.to_vec(),
                                },
                            );
                        }
                        let (workbook, arrays) = if values_only {
                            let grid = linked.unwrap_or_else(|| {
                                oo_spreadsheet::imports::ImportPlan::default()
                                    .finish(model.clone(), |_, _| true)
                            });
                            let flat = grid.export_values().map_err(AppError::BadRequest)?;
                            (
                                std::borrow::Cow::Owned(flat),
                                std::collections::BTreeMap::new(),
                            )
                        } else {
                            let policy = &access.policy;
                            let export =
                                oo_spreadsheet::export::editable_xlsx(model, |sheet, area| {
                                    policy.can_view_range(sheet, area)
                                })
                                .map_err(AppError::BadRequest)?;
                            (export.workbook, export.arrays)
                        };
                        let notes = if include_comments {
                            crate::review::xlsx::export(&state, &user, &id, artifact.revision)
                                .await?
                        } else {
                            Vec::new()
                        };
                        // Editable XLSX contains temporary follower values. They
                        // would obstruct their own array if evaluated again.
                        let source = if values_only {
                            workbook.as_ref()
                        } else {
                            model
                        };
                        let filtered = oo_spreadsheet::export::filtered_rows(source);
                        oo_xlsx::write_xlsx_with_projection(
                            &workbook, &assets, &notes, &arrays, &filtered,
                        )
                        .map_err(|error| {
                            AppError::UnsupportedCapability(format!("XLSX 导出失败：{error}"))
                        })?
                    }
                    "csv" | "tsv" | "html" if linked.is_some() => linked
                        .unwrap()
                        .export_text(&format, query.sheet_id.as_deref(), &meta.title)
                        .map_err(AppError::BadRequest)?
                        .into_bytes(),
                    "csv" => oo_spreadsheet::export::export_csv(model, query.sheet_id.as_deref())
                        .into_bytes(),
                    "tsv" => oo_spreadsheet::export::export_tsv(model, query.sheet_id.as_deref())
                        .into_bytes(),
                    "html" => oo_spreadsheet::export::export_html(model, &meta.title).into_bytes(),
                    _ => unreachable!("format was validated above"),
                }
            }
            ArtifactPayload::Presentation(model) => match format.as_str() {
                "pptx" => {
                    if model.slides.is_empty() {
                        return Err(AppError::BadRequest(
                            "请至少添加一张幻灯片后再导出 PPTX".into(),
                        ));
                    }
                    let assets = pptx_assets_for_export(&state, &id, model).await?;
                    let exported =
                        oo_pptx::write_pptx_with_assets(model, &assets).map_err(|error| {
                            AppError::UnsupportedCapability(format!("PPTX 导出失败：{error}"))
                        })?;
                    if let Some(summary) = exported.loss_report.header_summary() {
                        loss_header = Some(("x-pptx-losses", summary));
                    }
                    exported.bytes
                }
                "html" => {
                    let images = presentation_html_images(&state, &id, model).await?;
                    oo_presentation::export::export_html_with_images(model, &meta.title, &images)
                        .into_bytes()
                }
                "md" => oo_presentation::export::export_markdown(model, &meta.title).into_bytes(),
                _ => unreachable!("format was validated above"),
            },
            ArtifactPayload::Mindmap(model) => match format.as_str() {
                "json" => mindmap_exchange_for_export(&state, &id, model).await?,
                "md" => {
                    let exported =
                        oo_mindmap::export_markdown_with_report(model).map_err(|error| {
                            AppError::Internal(format!("生成 Mindmap Markdown 失败：{error}"))
                        })?;
                    if let Some(summary) = exported.loss_report.header_summary() {
                        loss_header = Some(("x-mindmap-losses", summary));
                    }
                    exported.text.into_bytes()
                }
                "svg" => {
                    let assets = mindmap_assets_for_export(&state, &id, model).await?;
                    let exported = export_svg(model, &assets).map_err(|error| {
                        AppError::Internal(format!("生成 Mindmap SVG 失败：{error}"))
                    })?;
                    if let Some(summary) = exported.loss_report.header_summary() {
                        loss_header = Some(("x-mindmap-losses", summary));
                    }
                    exported.text.into_bytes()
                }
                "html" => {
                    let assets = mindmap_assets_for_export(&state, &id, model).await?;
                    let exported =
                        export_mindmap_html(model, &meta.title, &assets).map_err(|error| {
                            AppError::Internal(format!("生成 Mindmap HTML 失败：{error}"))
                        })?;
                    if let Some(summary) = exported.loss_report.header_summary() {
                        loss_header = Some(("x-mindmap-losses", summary));
                    }
                    exported.text.into_bytes()
                }
                "pdf" => {
                    let assets = mindmap_assets_for_export(&state, &id, model).await?;
                    let svg = export_svg(model, &assets).map_err(|error| {
                        AppError::Internal(format!("生成 Mindmap PDF 投影失败：{error}"))
                    })?;
                    let exported =
                        export_pdf(&svg.text, mindmap_pdf_options(&query)?).map_err(|error| {
                            AppError::UnsupportedCapability(format!(
                                "生成 Mindmap PDF 失败：{error}"
                            ))
                        })?;
                    let mut losses = svg.loss_report.unsupported;
                    losses.extend(exported.loss_report.unsupported);
                    let report = oo_mindmap::MindmapExchangeLossReport {
                        unsupported: losses,
                    };
                    if let Some(summary) = report.header_summary() {
                        loss_header = Some(("x-mindmap-losses", summary));
                    }
                    exported.bytes
                }
                _ => unreachable!("format was validated above"),
            },
            ArtifactPayload::Whiteboard(model) => match format.as_str() {
                "json" => whiteboard_exchange::encode(&state, &id, model).await?,
                "pdf" => {
                    let images = whiteboard_images_for_export(&state, &id, model).await?;
                    let title = meta.title.clone();
                    let page_id = query.page_id.clone();
                    tokio::task::spawn_blocking(move || {
                        let ArtifactPayload::Whiteboard(board) = artifact.payload else {
                            unreachable!()
                        };
                        oo_whiteboard::export::export_pdf(
                            &board,
                            &title,
                            &images,
                            page_id.as_deref(),
                        )
                    })
                    .await
                    .map_err(|_| AppError::Internal("流程图 PDF 导出失败".into()))?
                    .map_err(AppError::BadRequest)?
                }
                "svg" | "html" => {
                    let images = whiteboard_images_for_export(&state, &id, model).await?;
                    if let Some(page_id) = &query.page_id {
                        oo_whiteboard::export::export_page_svg(model, &meta.title, &images, page_id)
                            .ok_or_else(|| AppError::BadRequest("找不到流程图页面".into()))?
                    } else if format == "svg" {
                        oo_whiteboard::export::export_svg_with_images(model, &meta.title, &images)
                    } else {
                        oo_whiteboard::export::export_html_with_images(model, &meta.title, &images)
                    }
                    .into_bytes()
                }
                _ => unreachable!("format was validated above"),
            },
        }
    };
    let bytes = if let Some(stamp) = &stamp {
        crate::watermarked_export::generate(bytes, &format, stamp).await?
    } else {
        bytes
    };
    let min = if include_comments {
        Role::Owner
    } else if query.version.is_some() {
        Role::Editor
    } else {
        Role::Viewer
    };
    let guard = state.write_lock.lock().await?;
    let current = access
        .verify(&guard, &state, &user, &meta, min, true)
        .await?;
    if let Some(stamp) = stamp {
        crate::spreadsheet_protection::require_full_view(&state, &user, &current).await?;
        if current.version != meta.version
            || crate::watermarked_export::label(&state, &user, &current).await? != stamp
        {
            return Err(AppError::VersionConflict);
        }
        let name = format!("{}-水印", filename.as_deref().unwrap_or(&meta.title));
        return Ok((
            [
                (header::CONTENT_TYPE, "application/pdf".to_string()),
                (header::CACHE_CONTROL, "private, no-store".to_string()),
                (
                    header::CONTENT_DISPOSITION,
                    document_support::download_content_disposition(&name, "pdf"),
                ),
            ],
            bytes,
        )
            .into_response());
    }
    let mut headers = vec![
        (
            header::CACHE_CONTROL,
            HeaderValue::from_static("private, no-store"),
        ),
        (
            header::CONTENT_TYPE,
            HeaderValue::from_str(match (meta.kind, format.as_str()) {
                (ArtifactKind::Document, "md") => "text/markdown; charset=utf-8",
                (ArtifactKind::Document, "html") => "text/html; charset=utf-8",
                (ArtifactKind::Document, "txt") => "text/plain; charset=utf-8",
                (ArtifactKind::Spreadsheet, "csv") => "text/csv; charset=utf-8",
                (ArtifactKind::Spreadsheet, "tsv") => "text/tab-separated-values; charset=utf-8",
                (ArtifactKind::Spreadsheet, "html") => "text/html; charset=utf-8",
                (ArtifactKind::Presentation, "html") => "text/html; charset=utf-8",
                (ArtifactKind::Presentation, "md") => "text/markdown; charset=utf-8",
                (ArtifactKind::Mindmap, "md") => "text/markdown; charset=utf-8",
                (ArtifactKind::Mindmap, "json") => "application/vnd.open-office.mindmap+json",
                (ArtifactKind::Mindmap, "svg") => "image/svg+xml; charset=utf-8",
                (ArtifactKind::Mindmap, "html") => "text/html; charset=utf-8",
                (ArtifactKind::Mindmap | ArtifactKind::Whiteboard, "pdf") => "application/pdf",
                (ArtifactKind::Whiteboard, "json") => "application/vnd.open-office.whiteboard+json",
                (ArtifactKind::Whiteboard, "svg") => "image/svg+xml; charset=utf-8",
                (ArtifactKind::Whiteboard, "html") => "text/html; charset=utf-8",
                _ => export_content_type(meta.kind),
            })
            .expect("export content type is valid header value"),
        ),
        (
            header::CONTENT_DISPOSITION,
            HeaderValue::from_str(&document_support::download_content_disposition(
                filename.as_deref().unwrap_or(&meta.title),
                if meta.kind == ArtifactKind::Mindmap && format == "json" {
                    "mindmap.json"
                } else if meta.kind == ArtifactKind::Whiteboard && format == "json" {
                    "whiteboard.json"
                } else {
                    &format
                },
            ))
            .expect("content disposition is valid header value"),
        ),
    ];
    if meta.kind == ArtifactKind::Spreadsheet {
        headers.push((
            header::CACHE_CONTROL,
            HeaderValue::from_static("private, no-store"),
        ));
    }
    if let Some((name, value)) = loss_header {
        headers.push((
            axum::http::HeaderName::from_static(name),
            HeaderValue::from_str(&value).expect("loss summary is ASCII"),
        ));
    }
    let mut builder = Response::builder().status(StatusCode::OK);
    for (name, value) in headers {
        builder = builder.header(name, value);
    }
    builder
        .body(axum::body::Body::from(bytes))
        .map_err(|error| AppError::Internal(format!("导出响应构建失败：{error}")))
}

fn mindmap_pdf_options(query: &ArtifactExportQuery) -> Result<MindmapPdfOptions, AppError> {
    let paper = match query.paper.as_deref().unwrap_or("a4") {
        "a4" => MindmapPdfPaper::A4,
        "a3" => MindmapPdfPaper::A3,
        value => return Err(AppError::BadRequest(format!("PDF paper 不受支持：{value}"))),
    };
    let orientation = match query.orientation.as_deref().unwrap_or("landscape") {
        "portrait" => MindmapPdfOrientation::Portrait,
        "landscape" => MindmapPdfOrientation::Landscape,
        value => {
            return Err(AppError::BadRequest(format!(
                "PDF orientation 不受支持：{value}"
            )))
        }
    };
    let mode = match query.mode.as_deref().unwrap_or("fit") {
        "fit" => MindmapPdfMode::Fit,
        "tile" => MindmapPdfMode::Tile,
        value => return Err(AppError::BadRequest(format!("PDF mode 不受支持：{value}"))),
    };
    Ok(MindmapPdfOptions {
        paper,
        orientation,
        mode,
        margin_points: query.margin.unwrap_or(28.0),
    })
}

pub(crate) async fn owned_meta(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<ArtifactMeta, AppError> {
    authorize(state, user, id, Role::Owner).await
}

/// 委派角色层级。owner 即 `artifacts.owner_id`，editor/viewer 来自
/// 单文件、组织和共享空间授权的合并视图；owner 拥有全部能力，不需要出现在表里。
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub(crate) enum Role {
    Viewer,
    Editor,
    Owner,
}

impl Role {
    fn from_str(role: &str) -> Option<Self> {
        match role {
            "viewer" => Some(Self::Viewer),
            "editor" => Some(Self::Editor),
            _ => None,
        }
    }
}

/// 统一授权入口：解析 artifact 元数据并断言调用者至少拥有 [`Role::min`]。
pub(crate) async fn authorize(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    min: Role,
) -> Result<ArtifactMeta, AppError> {
    let meta = db::get_artifact(&state.pool, id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("Artifact {id} 不存在")))?;
    authorize_meta(state, user, &meta, min).await?;
    Ok(meta)
}

/// Authorize exactly the metadata version paired with the requested snapshot.
/// The role rules are shared with metadata-only routes.
async fn authorize_meta(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
    min: Role,
) -> Result<(), AppError> {
    user.require_membership(state).await?;
    if effective_role(state, user, meta).await? >= min {
        Ok(())
    } else {
        Err(AppError::Forbidden)
    }
}

pub(crate) async fn effective_role(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<Role, AppError> {
    if meta.tenant_id != user.tenant_id {
        return Err(AppError::Forbidden);
    }
    if meta.owner_id == user.id {
        return Ok(Role::Owner);
    }
    let role: Option<String> = sqlx::query_scalar(
        "SELECT role FROM artifact_effective_collaborators WHERE artifact_id = ? AND user_id = ?",
    )
    .bind(&meta.id)
    .bind(&user.id)
    .fetch_optional(&state.pool)
    .await?;
    role.as_deref()
        .and_then(Role::from_str)
        .ok_or(AppError::Forbidden)
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactAccess {
    #[serde(skip_serializing_if = "Option::is_none")]
    security: Option<crate::artifact_security::Policy>,
    #[serde(skip_serializing_if = "Option::is_none")]
    watermark: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    enforced_watermark: Option<bool>,
    artifact_id: String,
    title: String,
    kind: ArtifactKind,
    role: Role,
}

pub async fn access(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Response, AppError> {
    let meta = db::get_artifact(&state.pool, &id)
        .await?
        .ok_or_else(|| AppError::NotFound("文件不存在".into()))?;
    let role = effective_role(&state, &user, &meta).await?;
    let security = crate::artifact_security::read(&state, &id).await?;
    let marked = crate::artifact_security::marked(&state, &user, &id, role, &security).await?;
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(ArtifactAccess {
            security: Some(security.for_access(role)),
            watermark: marked.then_some(user.id),
            enforced_watermark: state.enforce_watermark.then_some(true),
            artifact_id: id,
            title: meta.title,
            kind: meta.kind,
            role,
        }),
    )
        .into_response())
}

/// `GET /api/artifacts/{id}/collaborators`（editor 及以上）：viewer 不应能枚举
/// 同一 artifact 上的其他 Principal。
pub async fn list_collaborators(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<db::CollaboratorList>, AppError> {
    authorize(&state, &user, &id, Role::Editor).await?;
    let collaborators = db::visible_collaborators(&state.pool, &id, Some(&user.id)).await?;
    Ok(Json(db::CollaboratorList { collaborators }))
}

/// `PUT /api/artifacts/{id}/collaborators/{userId}`（仅 owner）。
pub async fn upsert_collaborator(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, target_user)): Path<(String, String)>,
    headers: HeaderMap,
    Json(request): Json<UpsertCollaboratorRequest>,
) -> Result<StatusCode, AppError> {
    state
        .oidc
        .require_recipient(&headers, &user, &target_user)
        .await?;
    let _guard = state.write_lock.lock().await?;
    let meta = authorize(&state, &user, &id, Role::Owner).await?;
    if target_user == meta.owner_id
        || target_user.trim() != target_user
        || target_user.is_empty()
        || target_user.len() > 128
    {
        return Err(AppError::BadRequest(
            "协作者需要使用有效的非所有者用户 ID".into(),
        ));
    }
    if !db::COLLABORATOR_ROLES.contains(&request.role.as_str()) {
        return Err(AppError::BadRequest(format!(
            "角色必须是 {:?} 之一",
            db::COLLABORATOR_ROLES
        )));
    }
    if meta.kind == ArtifactKind::Spreadsheet && request.role == "viewer" {
        crate::spreadsheet_protection::revoke(&state, &id, &target_user, false).await?;
    }
    db::upsert_collaborator(&state.pool, &id, &target_user, &request.role).await?;
    Ok(StatusCode::NO_CONTENT)
}

/// `DELETE /api/artifacts/{id}/collaborators/{userId}`（仅 owner）。
pub async fn delete_collaborator(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, target_user)): Path<(String, String)>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    let meta = authorize(&state, &user, &id, Role::Owner).await?;
    if meta.kind == ArtifactKind::Spreadsheet {
        crate::spreadsheet_protection::revoke(&state, &id, &target_user, true).await?;
    }
    db::delete_collaborator(&state.pool, &id, &target_user).await?;
    Ok(StatusCode::NO_CONTENT)
}

pub(crate) async fn load_artifact(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<(ArtifactMeta, ArtifactEnvelope), AppError> {
    let (meta, artifact, _) = OutputAccess::load(state, user, id, None).await?;
    Ok((meta, artifact))
}

pub(crate) async fn load_canonical_artifact(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<(ArtifactMeta, ArtifactEnvelope), AppError> {
    let (meta, blobs) = authorized_head(state, user, id, Role::Viewer).await?;
    read_head(state, meta, blobs).await
}

/// Check the requested role on exactly the head that provides the snapshot key.
pub(crate) async fn authorized_head(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    role: Role,
) -> Result<(ArtifactMeta, db::ArtifactBlobKeys), AppError> {
    let (meta, blobs) = db::get_artifact_head(&state.pool, id)
        .await?
        .ok_or_else(|| AppError::NotFound(format!("Artifact {id} 不存在")))?;
    authorize_meta(state, user, &meta, role).await?;
    Ok((meta, blobs))
}

/// Only call after authorization, including the restricted collection endpoint.
pub(crate) async fn read_head(
    state: &AppState,
    meta: ArtifactMeta,
    blobs: db::ArtifactBlobKeys,
) -> Result<(ArtifactMeta, ArtifactEnvelope), AppError> {
    let id = meta.id.as_str();
    let bytes = registered_bytes(state, id, &blobs.snapshot_key, "snapshot").await?;
    let artifact = decode_head(&meta, &bytes)?;
    Ok((meta, artifact))
}

fn decode_head(meta: &ArtifactMeta, bytes: &[u8]) -> Result<ArtifactEnvelope, AppError> {
    check_head(meta, decode_envelope(bytes)?)
}

fn decode_envelope(bytes: &[u8]) -> Result<ArtifactEnvelope, AppError> {
    let artifact: ArtifactEnvelope = serde_json::from_slice(bytes)
        .map_err(|error| AppError::Internal(format!("已保存的 Artifact JSON 无效：{error}")))?;
    artifact
        .validate()
        .map_err(|error| AppError::Internal(format!("已保存的 Artifact 无效：{error}")))?;
    Ok(artifact)
}

fn check_head(
    meta: &ArtifactMeta,
    artifact: ArtifactEnvelope,
) -> Result<ArtifactEnvelope, AppError> {
    if artifact.artifact_id != meta.id || artifact.kind != meta.kind {
        return Err(AppError::Internal(
            "Artifact id 或 kind 与元数据不一致".into(),
        ));
    }
    if artifact.revision != u64::try_from(meta.version).unwrap_or_default() {
        return Err(AppError::Internal("Artifact 与元数据版本不一致".into()));
    }
    Ok(artifact)
}

fn empty_payload(kind: ArtifactKind) -> ArtifactPayload {
    match kind {
        ArtifactKind::Document => ArtifactPayload::Document(DocumentModel::blank()),
        ArtifactKind::Spreadsheet => ArtifactPayload::Spreadsheet(SpreadsheetModel {
            metadata: SpreadsheetMetadata {
                active_sheet_id: Some("sheet-1".into()),
                ..SpreadsheetMetadata::default()
            },
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: Vec::new(),
                metadata: SheetMetadata::default(),
            }],
        }),
        ArtifactKind::Presentation => ArtifactPayload::Presentation(Default::default()),
        ArtifactKind::Mindmap => ArtifactPayload::Mindmap(Default::default()),
        ArtifactKind::Whiteboard => ArtifactPayload::Whiteboard(Default::default()),
    }
}

pub(crate) fn artifact_for(
    id: &str,
    revision: u64,
    payload: ArtifactPayload,
) -> Result<ArtifactEnvelope, AppError> {
    let mut artifact = ArtifactEnvelope::new(id, payload);
    artifact.revision = revision;
    artifact
        .validate()
        .map_err(|error| AppError::BadRequest(format!("Artifact 无效：{error}")))?;
    Ok(artifact)
}

fn import_kind(file_name: &str) -> Result<ArtifactKind, AppError> {
    let lower = file_name.to_ascii_lowercase();
    if lower.ends_with(".whiteboard.json") {
        return Ok(ArtifactKind::Whiteboard);
    }
    if lower.ends_with(".mindmap.json")
        || lower.ends_with(".opmm")
        || lower.ends_with(".md")
        || lower.ends_with(".mm")
        || lower.ends_with(".xmind")
    {
        return Ok(ArtifactKind::Mindmap);
    }
    match file_name
        .rsplit('.')
        .next()
        .unwrap_or_default()
        .to_ascii_lowercase()
        .as_str()
    {
        "doc" | "docx" => Ok(ArtifactKind::Document),
        "xlsx" => Ok(ArtifactKind::Spreadsheet),
        "pptx" => Ok(ArtifactKind::Presentation),
        "pdf" => Ok(ArtifactKind::Whiteboard),
        "json" => Ok(ArtifactKind::Mindmap),
        extension => Err(AppError::BadRequest(format!(
            "不支持的导入格式：.{extension}，仅支持 .whiteboard.json、.pdf、.doc、.docx、.xlsx、.pptx、.mindmap.json、.md、.mm、.xmind"
        ))),
    }
}

struct ImportedMindmap {
    model: oo_schema::MindmapModel,
    assets: Vec<ImportedBinaryAsset>,
    warnings: Vec<String>,
}

fn import_mindmap(file_name: &str, bytes: &[u8]) -> Result<ImportedMindmap, AppError> {
    let lower = file_name.to_ascii_lowercase();
    if lower.ends_with(".xmind") {
        let imported = oo_mindmap::import_xmind(bytes)
            .map_err(|error| AppError::BadRequest(format!("XMind 解析失败：{error}")))?;
        let mut model = imported.model;
        let assets = remap_external_mindmap_assets(&mut model, imported.assets)?;
        ArtifactEnvelope::new("xmind-import", ArtifactPayload::Mindmap(model.clone()))
            .validate()
            .map_err(|error| AppError::BadRequest(format!("XMind 导入结果无效：{error}")))?;
        return Ok(ImportedMindmap {
            model,
            assets,
            warnings: imported
                .loss_report
                .unsupported
                .into_iter()
                .map(|loss| format!("{}:{} — {}", loss.capability, loss.count, loss.detail))
                .collect(),
        });
    }
    if lower.ends_with(".mm") {
        let imported = oo_mindmap::import_freemind(bytes)
            .map_err(|error| AppError::BadRequest(format!("FreeMind 解析失败：{error}")))?;
        return Ok(ImportedMindmap {
            model: imported.model,
            assets: Vec::new(),
            warnings: imported
                .loss_report
                .unsupported
                .into_iter()
                .map(|loss| format!("{}:{} — {}", loss.capability, loss.count, loss.detail))
                .collect(),
        });
    }
    if lower.ends_with(".md") {
        let text = std::str::from_utf8(bytes).map_err(|error| {
            AppError::BadRequest(format!("Mindmap Markdown 不是 UTF-8：{error}"))
        })?;
        let model = oo_mindmap::import_markdown(text)
            .map_err(|error| AppError::BadRequest(format!("Mindmap Markdown 解析失败：{error}")))?;
        return Ok(ImportedMindmap {
            model,
            assets: Vec::new(),
            warnings: Vec::new(),
        });
    }
    let package = parse_mindmap_exchange(bytes)
        .map_err(|error| AppError::BadRequest(format!("Mindmap JSON 解析失败：{error}")))?;
    let mut model = package.model;
    let mut remap = HashMap::<String, String>::new();
    let mut assets = Vec::with_capacity(package.assets.len());
    let mut decoded_total = 0usize;
    for embedded in package.assets {
        let decoded = base64::engine::general_purpose::STANDARD
            .decode(&embedded.data_base64)
            .map_err(|error| {
                AppError::BadRequest(format!(
                    "Mindmap asset {} 的 dataBase64 无效：{error}",
                    embedded.asset_id
                ))
            })?;
        if decoded.is_empty() {
            return Err(AppError::BadRequest(format!(
                "Mindmap asset {} 内容为空",
                embedded.asset_id
            )));
        }
        decoded_total = decoded_total
            .checked_add(decoded.len())
            .ok_or_else(|| AppError::BadRequest("Mindmap embedded asset 总量溢出".into()))?;
        if decoded_total > MAX_UPLOAD_BYTES {
            return Err(AppError::BadRequest(format!(
                "Mindmap embedded assets 超过 {} MB 的上限",
                MAX_UPLOAD_BYTES / 1024 / 1024
            )));
        }
        let actual_checksum = crate::store::checksum(&decoded);
        if actual_checksum != embedded.checksum {
            return Err(AppError::BadRequest(format!(
                "Mindmap asset {} checksum 不匹配",
                embedded.asset_id
            )));
        }
        let new_id = uuid::Uuid::new_v4().to_string();
        remap.insert(embedded.asset_id, new_id.clone());
        assets.push(ImportedBinaryAsset {
            asset_id: new_id,
            content_type: embedded.content_type,
            file_name: embedded.file_name,
            bytes: decoded,
        });
    }
    for node in &mut model.nodes {
        if let Some(image) = &mut node.supplement.image {
            image.asset_id = remap.get(&image.asset_id).cloned().ok_or_else(|| {
                AppError::BadRequest(format!(
                    "Mindmap 图片 {} 缺少 embedded asset",
                    image.asset_id
                ))
            })?;
        }
    }
    ArtifactEnvelope::new("mindmap-import", ArtifactPayload::Mindmap(model.clone()))
        .validate()
        .map_err(|error| AppError::BadRequest(format!("Mindmap JSON 无效：{error}")))?;
    Ok(ImportedMindmap {
        model,
        assets,
        warnings: Vec::new(),
    })
}

fn remap_external_mindmap_assets(
    model: &mut oo_schema::MindmapModel,
    external_assets: Vec<oo_mindmap::MindmapExternalAsset>,
) -> Result<Vec<ImportedBinaryAsset>, AppError> {
    let mut remap = HashMap::<String, String>::new();
    let mut assets = Vec::with_capacity(external_assets.len());
    let mut decoded_total = 0usize;
    for asset in external_assets {
        if asset.bytes.is_empty() {
            return Err(AppError::BadRequest(format!(
                "Mindmap asset {} 内容为空",
                asset.asset_id
            )));
        }
        decoded_total = decoded_total
            .checked_add(asset.bytes.len())
            .ok_or_else(|| AppError::BadRequest("Mindmap embedded asset 总量溢出".into()))?;
        if decoded_total > MAX_UPLOAD_BYTES {
            return Err(AppError::BadRequest(format!(
                "Mindmap embedded assets 超过 {} MB 的上限",
                MAX_UPLOAD_BYTES / 1024 / 1024
            )));
        }
        let new_id = uuid::Uuid::new_v4().to_string();
        if remap
            .insert(asset.asset_id.clone(), new_id.clone())
            .is_some()
        {
            return Err(AppError::BadRequest(format!(
                "Mindmap asset id 重复：{}",
                asset.asset_id
            )));
        }
        assets.push(ImportedBinaryAsset {
            asset_id: new_id,
            content_type: asset.content_type,
            file_name: asset.file_name,
            bytes: asset.bytes,
        });
    }
    for node in &mut model.nodes {
        if let Some(image) = &mut node.supplement.image {
            image.asset_id = remap.get(&image.asset_id).cloned().ok_or_else(|| {
                AppError::BadRequest(format!(
                    "Mindmap 图片 {} 缺少 embedded asset",
                    image.asset_id
                ))
            })?;
        }
    }
    Ok(assets)
}

fn title_from_file_name(file_name: &str, kind: ArtifactKind) -> String {
    let stem = file_name.rsplit('/').next().unwrap_or(file_name);
    let extension = import_source_extension(stem, kind);
    let stem = if stem
        .to_ascii_lowercase()
        .ends_with(&format!(".{extension}"))
    {
        &stem[..stem.len() - extension.len() - 1]
    } else {
        stem.rsplit_once('.').map_or(stem, |(stem, _)| stem)
    };
    if stem.trim().is_empty() {
        default_title(kind).to_string()
    } else {
        stem.trim().to_string()
    }
}

fn default_title(kind: ArtifactKind) -> &'static str {
    match kind {
        ArtifactKind::Document => "未命名文档",
        ArtifactKind::Spreadsheet => "未命名表格",
        ArtifactKind::Presentation => "未命名演示文稿",
        ArtifactKind::Mindmap => "未命名思维导图",
        ArtifactKind::Whiteboard => "未命名白板",
    }
}

pub(crate) fn source_extension(kind: ArtifactKind) -> &'static str {
    match kind {
        ArtifactKind::Document => "docx",
        ArtifactKind::Spreadsheet => "xlsx",
        ArtifactKind::Presentation => "pptx",
        ArtifactKind::Mindmap => "json",
        ArtifactKind::Whiteboard => "json",
    }
}

fn import_source_extension(file_name: &str, kind: ArtifactKind) -> &'static str {
    let lower = file_name.to_ascii_lowercase();
    if kind == ArtifactKind::Whiteboard && lower.ends_with(".whiteboard.json") {
        return "whiteboard.json";
    }
    if kind == ArtifactKind::Whiteboard && lower.ends_with(".pdf") {
        return "pdf";
    }
    if kind == ArtifactKind::Document && lower.ends_with(".doc") {
        return "doc";
    }
    if kind == ArtifactKind::Mindmap {
        if lower.ends_with(".mindmap.json") {
            return "mindmap.json";
        }
        if lower.ends_with(".md") {
            return "md";
        }
        if lower.ends_with(".mm") {
            return "mm";
        }
        if lower.ends_with(".xmind") {
            return "xmind";
        }
    }
    source_extension(kind)
}

fn source_extension_from_key(key: &str, kind: ArtifactKind) -> &'static str {
    if key.ends_with(".pdf") {
        "pdf"
    } else if key.ends_with(".doc") {
        "doc"
    } else if key.ends_with(".whiteboard.json") {
        "whiteboard.json"
    } else if key.ends_with(".mindmap.json") {
        "mindmap.json"
    } else if key.ends_with(".md") {
        "md"
    } else if key.ends_with(".mm") {
        "mm"
    } else if key.ends_with(".xmind") {
        "xmind"
    } else {
        source_extension(kind)
    }
}

fn source_content_type_for_extension(extension: &str, kind: ArtifactKind) -> &'static str {
    match extension {
        "pdf" => "application/pdf",
        "doc" => "application/msword",
        "whiteboard.json" => "application/vnd.open-office.whiteboard+json",
        "mindmap.json" => "application/vnd.open-office.mindmap+json",
        "md" => "text/markdown; charset=utf-8",
        "mm" => "application/x-freemind; charset=utf-8",
        "xmind" => "application/vnd.xmind.workbook",
        _ => source_content_type(kind),
    }
}

fn export_format(kind: ArtifactKind) -> &'static str {
    match kind {
        ArtifactKind::Document => "docx",
        ArtifactKind::Spreadsheet => "xlsx",
        ArtifactKind::Presentation => "pptx",
        ArtifactKind::Mindmap | ArtifactKind::Whiteboard => "json",
    }
}

fn source_content_type(kind: ArtifactKind) -> &'static str {
    match kind {
        ArtifactKind::Document => {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        }
        ArtifactKind::Spreadsheet => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }
        ArtifactKind::Presentation => {
            "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        }
        ArtifactKind::Mindmap | ArtifactKind::Whiteboard => "application/json",
    }
}

fn export_content_type(kind: ArtifactKind) -> &'static str {
    source_content_type(kind)
}

async fn register_blob_integrity(
    tx: &mut sqlx::Transaction<'_, sqlx::Sqlite>,
    artifact_id: &str,
    object_key: &str,
    object_kind: &str,
    bytes: &[u8],
) -> Result<(), AppError> {
    let checksum = crate::store::checksum(bytes);
    db::register_blob_integrity(
        &mut **tx,
        artifact_id,
        object_key,
        object_kind,
        &checksum,
        i64::try_from(bytes.len()).map_err(|_| AppError::Internal("Blob 过大".into()))?,
    )
    .await
    .map_err(AppError::from)
}

pub(crate) fn created_event(id: &str, kind: ArtifactKind, actor_id: &str) -> DomainEventRecord {
    DomainEventRecord {
        event_id: format!("artifact:create:{id}:1:0"),
        type_id: "artifact.created".into(),
        payload: serde_json::json!({
            "artifactId": id,
            "artifactKind": serde_json::to_value(kind).unwrap_or_default(),
            "revision": 1,
            "actorId": actor_id,
        }),
    }
}

/// Read-only rendering remains available when original downloads and exports are restricted.
pub async fn mindmap_preview(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Response, AppError> {
    let (_, artifact) = load_artifact(&state, &user, &id).await?;
    let ArtifactPayload::Mindmap(model) = artifact.payload else {
        return Err(AppError::BadRequest("文件不是思维导图".into()));
    };
    let assets = mindmap_assets_for_export(&state, &id, &model).await?;
    let svg = export_svg(&model, &assets)
        .map_err(|error| AppError::Internal(format!("生成导图预览失败：{error}")))?;
    Ok((
        [
            (header::CONTENT_TYPE, "image/svg+xml"),
            (header::CACHE_CONTROL, "private, no-store"),
            (
                header::CONTENT_SECURITY_POLICY,
                "sandbox; default-src 'none'; style-src 'unsafe-inline'; img-src data:",
            ),
        ],
        svg.text,
    )
        .into_response())
}

#[cfg(test)]
mod tests {
    use super::{
        document_image_render_asset_ids, require_lossless_pptx_import,
        require_presentation_asset_matches_store,
    };
    use crate::{db, error::AppError};
    use oo_pptx::{PptxLossReport, PptxReportKind, PptxUnsupported};
    use oo_schema::presentation_v5::AssetRef;
    use oo_schema::{
        AssetReferenceSource, BlockData, BlockPresentation, DocumentBlock, DocumentBlockKind,
        DocumentModel, ImageBlock, ImageTransform,
    };

    #[test]
    fn compressed_image_keeps_original_asset_referenced_but_exports_only_active_image() {
        let document = DocumentModel {
            root: vec!["image-1".into()],
            blocks: vec![DocumentBlock {
                id: "image-1".into(),
                kind: DocumentBlockKind::Image,
                presentation: BlockPresentation::default(),
                content: None,
                children: Vec::new(),
                data: BlockData::Image(ImageBlock {
                    asset_id: "asset-compressed".into(),
                    original_asset_id: Some("asset-original".into()),
                    alt: String::new(),
                    transform: ImageTransform::default(),
                    size: Default::default(),
                    placement: Default::default(),
                    caption: String::new(),
                }),
            }],
            page_setup: None,
            page_semantics: Default::default(),
            references: Default::default(),
        };

        assert_eq!(
            document
                .asset_references()
                .into_iter()
                .map(|reference| reference.asset_id)
                .collect::<Vec<_>>(),
            ["asset-compressed", "asset-original"]
        );
        assert_eq!(
            document_image_render_asset_ids(&document),
            ["asset-compressed"]
        );
    }

    #[test]
    fn lossy_pptx_import_is_rejected_with_machine_relevant_capability_detail() {
        let report = PptxLossReport {
            unsupported: vec![PptxUnsupported {
                kind: PptxReportKind::Unsupported,
                capability: "chart".into(),
                part: "ppt/slides/slide1.xml".into(),
                detail: "chart relationship 没有 typed Deck 映射".into(),
                suggestion: Some("保留原始 PPTX source asset".into()),
            }],
        };

        let error = require_lossless_pptx_import(&report).expect_err("lossy import must fail");
        assert!(matches!(error, AppError::UnsupportedCapability(_)));
        assert!(error.to_string().contains("chart (ppt/slides/slide1.xml)"));
    }

    #[test]
    fn lossless_pptx_import_is_accepted() {
        require_lossless_pptx_import(&PptxLossReport::default())
            .expect("lossless PPTX should reach canonical asset persistence");
    }

    fn stored_asset(checksum: &str, content_type: &str) -> db::ArtifactAsset {
        let now = chrono::Utc::now();
        db::ArtifactAsset {
            artifact_id: "presentation-1".into(),
            asset_id: "asset-1".into(),
            object_key: "presentation-1/assets/asset-1".into(),
            content_type: content_type.into(),
            file_name: "asset-1.png".into(),
            checksum: checksum.into(),
            size: 1,
            ref_count: 1,
            created_at: now,
            updated_at: now,
        }
    }

    #[test]
    fn presentation_export_rejects_asset_metadata_that_does_not_match_storage() {
        let reference = AssetRef {
            asset_id: "asset-1".into(),
            digest: "expected-digest".into(),
            mime_type: "image/png".into(),
            width: None,
            height: None,
            original_asset_id: None,
        };
        let error = require_presentation_asset_matches_store(
            &reference,
            &stored_asset("actual-digest", "image/png"),
        )
        .expect_err("digest mismatch must stop export");
        assert!(error.to_string().contains("摘要与已验证存储不一致"));

        let error = require_presentation_asset_matches_store(
            &reference,
            &stored_asset("expected-digest", "image/jpeg"),
        )
        .expect_err("MIME mismatch must stop export");
        assert!(error.to_string().contains("MIME 类型与已验证存储不一致"));
    }
}
