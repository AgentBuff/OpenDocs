//! Build a new image-only PDF. No original streams, annotations, attachments,
//! links or editable watermark layers are carried into a download.
use crate::{auth::CurrentUser, db::ArtifactMeta, error::AppError, pdf_preview, AppState};
use lopdf::{dictionary, Document, Object, ObjectId, Stream};
use std::{path::PathBuf, process::Stdio, time::Duration};
use tokio::{process::Command, sync::Semaphore, time::timeout};

const MAX_PDF: usize = 96 * 1024 * 1024;
const MAX_PAGES: usize = 200;
static JOBS: Semaphore = Semaphore::const_new(2);

pub(crate) async fn label(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<String, AppError> {
    Ok(pdf_preview::label(state, user, meta)
        .await?
        .unwrap_or_else(|| user.id.clone()))
}

fn unavailable() -> AppError {
    AppError::UnsupportedCapability(
        "水印 PDF 生成失败，请检查 PDF 渲染工具和字体。未返回原件。".into(),
    )
}

fn limit() -> AppError {
    AppError::BadRequest("单次水印导出最多 200 页、96 MB，请缩小文件后重试".into())
}

struct Workspace(PathBuf);
impl Drop for Workspace {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

// Only canonical Office exports are passed to LibreOffice. Never pass an
// uploaded Office archive, user-selected path, filename or filter argument.
async fn office_pdf(input: Vec<u8>, format: &str) -> Result<Vec<u8>, AppError> {
    let extension = match format {
        "docx" => "docx",
        "pptx" => "pptx",
        "xlsx" => "xlsx",
        _ => return Err(unavailable()),
    };
    let path = std::env::temp_dir().join(format!("oo-print-{}", uuid::Uuid::new_v4()));
    let mut builder = std::fs::DirBuilder::new();
    #[cfg(unix)]
    {
        use std::os::unix::fs::DirBuilderExt;
        builder.mode(0o700);
    }
    builder.create(&path).map_err(|_| unavailable())?;
    let workspace = Workspace(path);
    let root = &workspace.0;
    let source = root.join(format!("file.{extension}"));
    tokio::fs::write(&source, input)
        .await
        .map_err(|_| unavailable())?;
    let profile = url::Url::from_directory_path(root.join("profile")).map_err(|_| unavailable())?;
    let missing_converter = || {
        AppError::UnsupportedCapability(
            "水印导出需要 LibreOffice，请配置 OO_SOFFICE_BIN。未返回原件。".into(),
        )
    };
    let mut converter =
        Command::new(crate::doc_import::find_soffice_binary().ok_or_else(missing_converter)?);
    converter.env_clear();
    for key in [
        "PATH",
        "SYSTEMROOT",
        "FONTCONFIG_FILE",
        "FONTCONFIG_PATH",
        "LANG",
    ] {
        if let Some(value) = std::env::var_os(key) {
            converter.env(key, value);
        }
    }
    let status = converter
        .current_dir(root)
        .env("HOME", root)
        .env("TMPDIR", root)
        .arg(format!("-env:UserInstallation={profile}"))
        .args([
            "--headless",
            "--nologo",
            "--nodefault",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
        ])
        .arg(root)
        .arg(source)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .kill_on_drop(true)
        .status()
        .await
        .map_err(|_| missing_converter())?;
    if !status.success() {
        return Err(unavailable());
    }
    let pdf = root.join("file.pdf");
    if tokio::fs::metadata(&pdf)
        .await
        .map_err(|_| unavailable())?
        .len()
        > MAX_PDF as u64
    {
        return Err(limit());
    }
    tokio::fs::read(pdf).await.map_err(|_| unavailable())
}

pub(crate) async fn generate(
    input: Vec<u8>,
    format: &str,
    label: &str,
) -> Result<Vec<u8>, AppError> {
    if input.len() > MAX_PDF {
        return Err(limit());
    }
    if label.trim().is_empty() {
        return Err(unavailable());
    }
    let _permit = timeout(Duration::from_secs(5), JOBS.acquire())
        .await
        .map_err(|_| AppError::BadRequest("正在处理其他水印导出，请稍后重试".into()))?
        .map_err(|_| unavailable())?;
    timeout(Duration::from_secs(120), async {
        let pdf = if format == "pdf" {
            input
        } else {
            office_pdf(input, format).await?
        };
        rasterize(pdf, label).await
    })
    .await
    .map_err(|_| AppError::BadRequest("水印导出超时，请稍后重试".into()))?
}

async fn rasterize(pdf: Vec<u8>, label: &str) -> Result<Vec<u8>, AppError> {
    let (pdf, count) = tokio::task::spawn_blocking(move || {
        let doc = Document::load_mem(&pdf).map_err(|_| unavailable())?;
        if doc.is_encrypted() {
            return Err(unavailable());
        }
        let count = doc.page_iter().take(MAX_PAGES + 1).count();
        if count == 0 {
            return Err(unavailable());
        }
        if count > MAX_PAGES {
            return Err(limit());
        }
        Ok((pdf, count))
    })
    .await
    .map_err(|_| unavailable())??;
    let mut output = Document::with_version("1.5");
    let pages = output.new_object_id();
    let mut children = Vec::new();
    let mut total = 0usize;
    for page in 1..=count {
        let png = pdf_preview::render(&pdf, page as u64).await?;
        let text = label.to_owned();
        let (image, width, height) = tokio::task::spawn_blocking(move || {
            let pixels = pdf_preview::stamped_pixels(&png, Some(&text))?;
            let (w, h) = (pixels.width(), pixels.height());
            let mut rgb = Vec::with_capacity((w * h * 3) as usize);
            for pixel in pixels.pixels() {
                let bg = 255 - pixel.alpha();
                rgb.extend_from_slice(&[pixel.red() + bg, pixel.green() + bg, pixel.blue() + bg]);
            }
            let mut image = Stream::new(
                dictionary! {
                    "Type"=>"XObject","Subtype"=>"Image","Width"=>w as i64,"Height"=>h as i64,
                    "ColorSpace"=>"DeviceRGB","BitsPerComponent"=>8
                },
                rgb,
            );
            image.compress().map_err(|_| unavailable())?;
            Ok::<_, AppError>((image, w, h))
        })
        .await
        .map_err(|_| unavailable())??;
        total += image.content.len();
        if total > MAX_PDF {
            return Err(limit());
        }
        children.push(Object::Reference(add_page(
            &mut output,
            pages,
            image,
            width,
            height,
        )));
    }
    output.objects.insert(
        pages,
        Object::Dictionary(dictionary! {
            "Type"=>"Pages","Count"=>count as i64,"Kids"=>Object::Array(children)
        }),
    );
    let root = output.add_object(dictionary! {"Type"=>"Catalog","Pages"=>pages});
    output.trailer.set("Root", root);
    let mut result = Vec::new();
    output.save_to(&mut result).map_err(|_| unavailable())?;
    if result.len() > MAX_PDF {
        return Err(limit());
    }
    Ok(result)
}

fn add_page(
    doc: &mut Document,
    parent: ObjectId,
    image: Stream,
    width: u32,
    height: u32,
) -> ObjectId {
    let bitmap = doc.add_object(image);
    let scale = 842.0 / width.max(height) as f32;
    let (w, h) = (width as f32 * scale, height as f32 * scale);
    let content = doc.add_object(Stream::new(
        dictionary! {},
        format!("q {w:.3} 0 0 {h:.3} 0 0 cm /Raster Do Q").into_bytes(),
    ));
    doc.add_object(dictionary! {
        "Type"=>"Page","Parent"=>parent,"MediaBox"=>vec![0.into(),0.into(),w.into(),h.into()],
        "Resources"=>dictionary!{"XObject"=>dictionary!{"Raster"=>bitmap}},"Contents"=>content
    })
}
