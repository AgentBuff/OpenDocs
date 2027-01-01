//! One rasterized PDF page, never a source URL or an embedded PDF.
use crate::{
    artifact_routes::{authorize, effective_role, load_canonical_artifact, pdf_bytes, Role},
    artifact_security::{marked, read},
    auth::CurrentUser,
    db::{self, ArtifactMeta},
    error::AppError,
    AppState,
};
use axum::{
    extract::{Path, State},
    http::header,
    response::{IntoResponse, Response},
};
use oo_schema::ArtifactPayload;
use resvg::{
    tiny_skia::{Pixmap, Transform},
    usvg,
};
use std::{
    process::Stdio,
    sync::{Arc, OnceLock},
    time::Duration,
};
use tokio::{
    io::{AsyncReadExt, AsyncWriteExt},
    process::Command,
    sync::Semaphore,
    time::timeout,
};

static RENDERERS: Semaphore = Semaphore::const_new(3);
const MAX_BYTES: u64 = 12 * 1024 * 1024;

pub(crate) async fn label(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<Option<String>, AppError> {
    let role = effective_role(state, user, meta).await?;
    let policy = read(state, &meta.id).await?;
    if !marked(state, user, &meta.id, role, &policy).await? {
        return Ok(None);
    }
    let caption = if policy.watermark {
        policy.caption.as_str()
    } else {
        ""
    };
    Ok(Some(format!("{} {caption}", user.id)))
}

pub(crate) async fn require_original(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<(), AppError> {
    if label(state, user, meta).await?.is_some() {
        return Err(AppError::Forbidden);
    }
    Ok(())
}

pub async fn page(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, page)): Path<(String, u64)>,
) -> Result<Response, AppError> {
    let (meta, snapshot) = load_canonical_artifact(&state, &user, &id).await?;
    if !matches!(&snapshot.payload,ArtifactPayload::Whiteboard(board) if board.pdf_pages().is_some_and(|n| (1..=n).contains(&page)))
    {
        return Err(AppError::BadRequest("PDF 页码无效".into()));
    }
    let stamp = label(&state, &user, &meta).await?;
    let permit = timeout(Duration::from_secs(10), RENDERERS.acquire())
        .await
        .map_err(|_| AppError::BadRequest("预览繁忙，请稍后重试".into()))?
        .map_err(|_| unavailable())?;
    let keys = db::get_artifact_blob_keys(&state.pool, &id)
        .await?
        .ok_or(AppError::Forbidden)?;
    let source = pdf_bytes(&state, &id, &keys.source_key).await?;
    let raster = timeout(Duration::from_secs(15), render(&source, page))
        .await
        .map_err(|_| unavailable())??;
    let expected = stamp.clone();
    let bytes = tokio::task::spawn_blocking(move || {
        let _permit = permit;
        encode(&raster, stamp.as_deref())
    })
    .await
    .map_err(|_| unavailable())??;
    // Recheck the current owner, membership and watermark after slow rendering.
    let _guard = state.write_lock.lock().await?;
    let current = authorize(&state, &user, &id, Role::Viewer).await?;
    if current.version != meta.version || label(&state, &user, &current).await? != expected {
        return Err(AppError::VersionConflict);
    }
    Ok((
        [
            (header::CONTENT_TYPE, "image/png"),
            (header::CACHE_CONTROL, "private, no-store"),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff"),
            (
                header::HeaderName::from_static("cross-origin-resource-policy"),
                "same-origin",
            ),
        ],
        bytes,
    )
        .into_response())
}
fn unavailable() -> AppError {
    AppError::UnsupportedCapability("PDF 分页预览不可用，请检查服务端 Poppler 和字体配置".into())
}
pub(crate) async fn render(bytes: &[u8], page: u64) -> Result<Vec<u8>, AppError> {
    let n = page.to_string();
    let mut renderer =
        Command::new(std::env::var_os("OO_PDFTOPPM").unwrap_or_else(|| "pdftoppm".into()));
    renderer.env_clear();
    for name in [
        "PATH",
        "HOME",
        "FONTCONFIG_FILE",
        "FONTCONFIG_PATH",
        "SYSTEMROOT",
        "TMPDIR",
    ] {
        if let Some(value) = std::env::var_os(name) {
            renderer.env(name, value);
        }
    }
    #[cfg(target_os = "macos")]
    if std::env::var_os("FONTCONFIG_FILE").is_none()
        && std::env::var_os("FONTCONFIG_PATH").is_none()
    {
        if let Some(config) = [
            "/opt/homebrew/etc/fonts/fonts.conf",
            "/usr/local/etc/fonts/fonts.conf",
        ]
        .into_iter()
        .find(|p| std::path::Path::new(p).is_file())
        {
            renderer.env("FONTCONFIG_FILE", config);
        }
    }
    let mut child = renderer
        .args([
            "-f",
            &n,
            "-l",
            &n,
            "-singlefile",
            "-scale-to",
            "1600",
            "-cropbox",
            "-png",
            "-",
        ])
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .kill_on_drop(true)
        .spawn()
        .map_err(|_| unavailable())?;
    let mut input = child.stdin.take().ok_or_else(unavailable)?;
    let mut output = child
        .stdout
        .take()
        .ok_or_else(unavailable)?
        .take(MAX_BYTES + 1);
    let mut result = Vec::new();
    let write = async move {
        input.write_all(bytes).await?;
        input.shutdown().await
    };
    tokio::try_join!(write, output.read_to_end(&mut result)).map_err(|_| unavailable())?;
    if result.len() as u64 > MAX_BYTES || !child.wait().await.map_err(|_| unavailable())?.success()
    {
        return Err(unavailable());
    }
    Ok(result)
}

fn encode(png: &[u8], stamp: Option<&str>) -> Result<Vec<u8>, AppError> {
    stamped_pixels(png, stamp)?
        .encode_png()
        .map_err(|_| unavailable())
}

pub(crate) fn stamped_pixels(png: &[u8], stamp: Option<&str>) -> Result<Pixmap, AppError> {
    // Bound memory before decoding. Re-encoding strips ancillary data.
    if png.len() < 24
        || !png.starts_with(b"\x89PNG\r\n\x1a\n")
        || !png[16..24]
            .chunks_exact(4)
            .all(|b| (1..=1601).contains(&u32::from_be_bytes([b[0], b[1], b[2], b[3]])))
    {
        return Err(unavailable());
    }
    let mut image = Pixmap::decode_png(png).map_err(|_| unavailable())?;
    if let Some(text) = stamp {
        static FONTS: OnceLock<Arc<usvg::fontdb::Database>> = OnceLock::new();
        let fonts = FONTS.get_or_init(|| {
            let mut db = usvg::fontdb::Database::new();
            db.load_system_fonts();
            Arc::new(db)
        });
        let options = usvg::Options {
            fontdb: fonts.clone(),
            ..Default::default()
        };
        // A long common account prefix must not push the unique suffix out of
        // the tile. Wrap before XML escaping so entities remain intact.
        let chars: Vec<_> = text.trim().chars().collect();
        let (width, size, angle) = match chars.len() {
            1..=15 => (15, 24, 20),
            16..=51 => (17, 21, 15),
            52..=161 => (21, 16, 7),
            _ => return Err(unavailable()),
        };
        let lines = chars.len().div_ceil(width);
        let mut spans = String::new();
        for (index, line) in chars.chunks(width).enumerate() {
            let safe = line
                .iter()
                .collect::<String>()
                .replace('&', "&amp;")
                .replace('<', "&lt;")
                .replace('>', "&gt;");
            let y = 105 + size / 3 + index * (size + 2) - (lines - 1) * (size + 2) / 2;
            spans.push_str(&format!(r#"<tspan x="230" y="{y}">{safe}</tspan>"#));
        }
        let svg = format!(
            r##"<svg xmlns="http://www.w3.org/2000/svg" width="460" height="210"><text transform="rotate(-{angle} 230 105)" text-anchor="middle" font-family="Arial, DejaVu Sans, PingFang SC, Noto Sans CJK SC, sans-serif" font-size="{size}" fill="#4c647a" fill-opacity="0.26">{spans}</text></svg>"##
        );
        let tree = usvg::Tree::from_str(&svg, &options).map_err(|_| unavailable())?;
        if tree.root().children().is_empty() {
            return Err(unavailable());
        }
        let mut tile = Pixmap::new(460, 210).ok_or_else(unavailable)?;
        resvg::render(&tree, Transform::identity(), &mut tile.as_mut());
        if !tile.pixels().iter().any(|p| p.alpha() > 0) {
            return Err(unavailable());
        }
        let scale = (image.width() as f32 / 460.)
            .min(image.height() as f32 / 210.)
            .min(1.);
        if scale < 0.1 {
            return Err(unavailable());
        }
        for x in (0..image.width()).step_by((460. * scale) as usize) {
            for y in (0..image.height()).step_by((210. * scale) as usize) {
                image.draw_pixmap(
                    0,
                    0,
                    tile.as_ref(),
                    &Default::default(),
                    Transform::from_row(scale, 0., 0., scale, x as f32, y as f32),
                    None,
                );
            }
        }
    }
    Ok(image)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn long_account_suffix_changes_watermark_pixels() {
        let source = Pixmap::new(460, 210).unwrap().encode_png().unwrap();
        let prefix = "x".repeat(127);
        let render = |suffix| {
            stamped_pixels(
                &source,
                Some(&format!("{prefix}{suffix} {}", "y".repeat(32))),
            )
            .unwrap()
        };
        assert_ne!(render('1').data(), render('2').data());
    }
}
