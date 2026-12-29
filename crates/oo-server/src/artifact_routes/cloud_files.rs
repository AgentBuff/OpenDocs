//! Copy a published workspace file into the destination's staging area.
//! No cross-document asset IDs or access tokens enter the destination snapshot.
use super::*;

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Choice {
    key: String,
    file_name: String,
    size: Option<i64>,
    #[serde(skip)]
    blob: Option<(String, String)>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct Selection {
    source_id: String,
    version: i64,
    key: String,
    file_name: String,
}

fn filename(title: &str, ext: &str, suffix: &str) -> String {
    let clean: String = title
        .trim()
        .chars()
        .map(|c| {
            if c.is_control() || matches!(c, '/' | '\\') {
                '_'
            } else {
                c
            }
        })
        .take(254 - ext.len() - suffix.chars().count())
        .collect();
    format!("{clean}{suffix}.{ext}")
}

async fn readable(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<ArtifactMeta, AppError> {
    let meta = authorize(state, user, id, Role::Viewer).await?;
    crate::artifact_security::require_copy(state, user, &meta).await?;
    crate::spreadsheet_protection::require_full_view(state, user, &meta).await?;
    Ok(meta)
}

async fn choices(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<(ArtifactMeta, Vec<Choice>), AppError> {
    let allowed = readable(state, user, id).await?;
    let (meta, artifact) = load_canonical_artifact(state, user, id).await?;
    if meta.version != allowed.version {
        return Err(AppError::VersionConflict);
    }
    let keys = db::get_artifact_blob_keys(&state.pool, id)
        .await?
        .ok_or(AppError::VersionConflict)?;
    let mut files = Vec::new();
    // An online PDF exposes its exact source, never the whiteboard backing data.
    if !matches!(&artifact.payload, ArtifactPayload::Whiteboard(board) if board.pdf_pages().is_some())
        && !matches!(&artifact.payload, ArtifactPayload::Presentation(deck) if deck.slides.is_empty())
    {
        let ext = match meta.kind {
            ArtifactKind::Mindmap => "mindmap.json",
            ArtifactKind::Whiteboard => "whiteboard.json",
            kind => export_format(kind),
        };
        files.push(Choice {
            key: "current".into(),
            file_name: filename(&meta.title, ext, ""),
            size: None,
            blob: None,
        });
    }
    if let Some(src) = db::get_blob_integrity(&state.pool, &keys.source_key).await? {
        if src.artifact_id == id && src.object_kind == "source" && src.size > 0 {
            let ext = source_extension_from_key(&keys.source_key, meta.kind);
            files.push(Choice {
                key: "original".into(),
                file_name: filename(
                    &meta.title,
                    ext,
                    if files.is_empty() { "" } else { "（原件）" },
                ),
                size: Some(src.size),
                blob: Some((src.object_key, src.checksum)),
            });
        }
    }
    // The asset table also contains uncommitted uploads and historical objects.
    // Only expose objects referenced by the current immutable snapshot.
    let active: HashSet<_> = artifact
        .payload
        .asset_references()
        .into_iter()
        .map(|r| r.asset_id)
        .collect();
    if !active.is_empty() {
        for asset in db::list_artifact_assets(&state.pool, id).await? {
            if active.contains(&asset.asset_id) {
                let name = asset.file_name.replace(['/', '\\'], "_");
                let name: String = name.chars().filter(|c| !c.is_control()).take(255).collect();
                if matches!(name.trim(), "" | "." | "..") {
                    continue;
                }
                files.push(Choice {
                    key: format!("asset:{}", asset.asset_id),
                    file_name: name,
                    size: Some(asset.size),
                    blob: Some((asset.object_key, asset.checksum)),
                });
            }
        }
    }
    Ok((meta, files))
}

pub(crate) async fn list(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Response, AppError> {
    let (meta, files) = choices(&state, &user, &id).await?;
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(serde_json::json!({"artifactId":id,"version":meta.version,"files":files})),
    )
        .into_response())
}

async fn writable(state: &AppState, user: &CurrentUser, id: &str) -> Result<(), AppError> {
    let destination = authorize(state, user, id, Role::Editor).await?;
    if destination.kind != ArtifactKind::Document {
        return Err(AppError::BadRequest("请选择文档作为插入位置".into()));
    }
    crate::document_protection::read(state, id)
        .await?
        .require_unprotected()
}

pub(crate) async fn stage(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(selection): Json<Selection>,
) -> Result<Response, AppError> {
    writable(&state, &user, &id).await?;
    let src = &selection.source_id;
    if src == &id {
        return Err(AppError::BadRequest("不能插入当前文档".into()));
    }
    let (meta, options) = choices(&state, &user, src).await?;
    if meta.version != selection.version {
        return Err(AppError::VersionConflict);
    }
    let file = options
        .into_iter()
        .find(|item| item.key == selection.key && item.file_name == selection.file_name)
        .ok_or(AppError::VersionConflict)?;
    let too_large = || AppError::BadRequest("单个云文件不能超过 32 MB".into());
    if file.size.is_some_and(|n| n > MAX_UPLOAD_BYTES as i64) {
        return Err(too_large());
    }
    let bytes = if let Some((key, checksum)) = file.blob {
        crate::store::get_verified(state.store.as_ref(), &key, &checksum).await?
    } else {
        // Use the same policy-aware exporters as an ordinary download.
        let response = export(
            State(state.clone()),
            user.clone(),
            Path((src.clone(), export_format(meta.kind).into())),
            Query(ArtifactExportQuery::default()),
        )
        .await?;
        axum::body::to_bytes(response.into_body(), MAX_UPLOAD_BYTES)
            .await
            .map_err(|_| too_large())?
            .to_vec()
    };
    if bytes.is_empty() || bytes.len() > MAX_UPLOAD_BYTES {
        return Err(AppError::BadRequest("云文件为空或超过 32 MB".into()));
    }
    let current = readable(&state, &user, src).await?;
    if current.version != meta.version || current.title != meta.title {
        return Err(AppError::VersionConflict);
    }
    writable(&state, &user, &id).await?;
    // Copies are downloads, including media. Never grant inline-media access
    // to attachments through a destination that disallows copying.
    store_asset(
        &state,
        id,
        file.file_name,
        "application/octet-stream".into(),
        &bytes,
    )
    .await
}
