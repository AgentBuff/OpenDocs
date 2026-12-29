//! Portable exchange boundary. Assets stay outside the immutable scene in storage.
use super::{db, AppError, AppState, ImportedBinaryAsset, MAX_UPLOAD_BYTES};
use base64::{engine::general_purpose::STANDARD, Engine as _};
use oo_schema::{AssetReferenceSource, Camera, SceneElement, WhiteboardModel};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

const FORMAT: &str = "open-office.whiteboard";
const VERSION: u32 = 1;

#[derive(Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Asset {
    asset_id: String,
    file_name: String,
    content_type: String,
    checksum: String,
    data_base64: String,
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct Package {
    format: String,
    version: u32,
    elements: Vec<SceneElement>,
    camera: Camera,
    assets: Vec<Asset>,
}

fn invalid() -> AppError {
    AppError::BadRequest("白板交换文件版本、场景或资源无效".into())
}

pub(super) fn decode(
    bytes: &[u8],
) -> Result<(WhiteboardModel, Vec<ImportedBinaryAsset>), AppError> {
    let package: Package = serde_json::from_slice(bytes).map_err(|_| invalid())?;
    if package.format != FORMAT || package.version != VERSION {
        return Err(invalid());
    }
    let mut scene = WhiteboardModel {
        elements: package.elements,
        camera: package.camera,
    };
    scene.validate().map_err(|_| invalid())?;
    if scene.pdf_pages().is_some() {
        return Err(AppError::BadRequest("请直接导入 PDF 原件".into()));
    }
    let mut ids = HashMap::new();
    let mut assets = Vec::new();
    for asset in package.assets {
        if asset.asset_id.trim().is_empty()
            || asset.file_name.trim().is_empty()
            || asset.file_name.contains(['/', '\\'])
            || asset.file_name.chars().any(char::is_control)
            || matches!(asset.file_name.as_str(), "." | "..")
            || !asset.content_type.contains('/')
            || asset.content_type.chars().any(char::is_control)
            || axum::http::HeaderValue::from_str(&asset.content_type).is_err()
            || ids.insert(asset.asset_id, assets.len()).is_some()
        {
            return Err(invalid());
        }
        let data = STANDARD.decode(asset.data_base64).map_err(|_| invalid())?;
        if crate::store::checksum(&data) != asset.checksum {
            return Err(invalid());
        }
        assets.push(ImportedBinaryAsset {
            asset_id: uuid::Uuid::new_v4().to_string(),
            bytes: data,
            file_name: asset.file_name,
            content_type: asset.content_type,
        });
    }
    let mut used = HashSet::new();
    for element in &mut scene.elements {
        let Some(value) = element.attrs.get_mut("assetId") else {
            if matches!(
                element.type_id.as_str(),
                "whiteboard.image" | "whiteboard.attachment"
            ) {
                return Err(invalid());
            }
            continue;
        };
        let index = *ids
            .get(value.as_str().ok_or_else(invalid)?)
            .ok_or_else(invalid)?;
        used.insert(index);
        let asset = &assets[index];
        *value = serde_json::Value::String(asset.asset_id.clone());
        if element.type_id == "whiteboard.image" && !asset.content_type.starts_with("image/") {
            return Err(invalid());
        }
        if element.type_id == "whiteboard.attachment"
            && (element.attrs.get("fileName").and_then(|v| v.as_str())
                != Some(asset.file_name.as_str())
                || element.attrs.get("size").and_then(|v| v.as_u64())
                    != Some(asset.bytes.len() as u64))
        {
            return Err(invalid());
        }
    }
    if used.len() != assets.len() {
        return Err(invalid());
    }
    Ok((scene, assets))
}

pub(super) async fn encode(
    state: &AppState,
    id: &str,
    scene: &WhiteboardModel,
) -> Result<Vec<u8>, AppError> {
    if scene.pdf_pages().is_some() {
        return Err(AppError::BadRequest("请下载 PDF 原件".into()));
    }
    let mut assets = Vec::new();
    let mut seen = HashSet::new();
    let mut budget = MAX_UPLOAD_BYTES;
    for reference in scene.asset_references() {
        if !seen.insert(reference.asset_id.clone()) {
            continue;
        }
        let asset = db::get_artifact_asset(&state.pool, id, &reference.asset_id)
            .await?
            .ok_or_else(|| AppError::BadRequest("白板资源缺失".into()))?;
        let bytes =
            crate::store::get_verified(state.store.as_ref(), &asset.object_key, &asset.checksum)
                .await?;
        let data_base64 = STANDARD.encode(bytes);
        budget = budget
            .checked_sub(data_base64.len())
            .ok_or_else(too_large)?;
        assets.push(Asset {
            asset_id: asset.asset_id,
            file_name: asset.file_name,
            content_type: asset.content_type,
            checksum: asset.checksum,
            data_base64,
        });
    }
    let bytes = serde_json::to_vec(&Package {
        format: FORMAT.into(),
        version: VERSION,
        elements: scene.elements.clone(),
        camera: scene.camera.clone(),
        assets,
    })
    .map_err(|_| invalid())?;
    if bytes.len() > MAX_UPLOAD_BYTES {
        return Err(too_large());
    }
    Ok(bytes)
}

fn too_large() -> AppError {
    AppError::BadRequest("白板文件超过 32 MB，请减少图片或附件后重试".into())
}
