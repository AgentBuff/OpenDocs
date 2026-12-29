//! 服务端 `.doc` 多级混合导入管线。
//!
//! 架构分层：
//! 0. **零外部依赖嗅探与安全闸门**（`oo_docx::inspect_doc`）：
//!    - 改名伪装的 `.docx`（ZIP 魔数）直接走 `oo_docx::parse_docx_with_assets` 无损快速路径；
//!    - 加密/设密码的 `.doc`（OLE2 `fEncrypted` 或 `EncryptedPackage`）在拉起子进程前即刻拒绝；
//!    - 识别 VBA 宏并记录审计提示；区分 OLE2 Word 97–2003、RTF、HTML/MHTML 与 Word 2003 XML。
//! 1. **高保真转换桥接（主路径）**：
//!    - 优先调用隔离 Profile 的 `soffice --headless --convert-to docx`（支持 `OO_SOFFICE_BIN` 指定路径），
//!      带并发信号量与严格超时，把旧版 `.doc` 完整还原为 ECMA-376 `.docx`（保留标题、字体/颜色、表格与合并单元格、
//!      内嵌图片、页眉页脚与页面设置），再交由 canonical `oo_docx::parse_docx_with_assets` 入库；
//!    - macOS 环境若未装 LibreOffice，次选系统自带 `/usr/bin/textutil -convert docx`。
//! 2. **纯 Rust 零依赖兜底引擎（`oo_docx::parse_doc_native`）**：
//!    - 无任何外部二进制的精简容器或显式设置 `OO_DOC_CONVERTER=native` 时自动启用，
//!      通过自研 `[MS-CFB]` + `[MS-DOC]` `PlcPcd` / 表格 / 超链接 / RTF / HTML 解析器提取文档，
//!      并向 `DocxLossReport` 写入显式降级告警（`audit` 模式透明告知，`strict` 模式诚实拒绝）。

use std::path::{Path, PathBuf};
use std::sync::{Arc, OnceLock};
use std::time::Duration;

use oo_docx::{DocContainerKind, DocxError, DocxImport, DocxLoss};
use tokio::process::Command;
use tokio::sync::Semaphore;

use crate::error::AppError;

const DEFAULT_CONVERT_TIMEOUT_SECS: u64 = 30;
const MAX_CONCURRENT_CONVERSIONS: usize = 2;

static CONVERSION_SEMAPHORE: OnceLock<Arc<Semaphore>> = OnceLock::new();

fn conversion_semaphore() -> Arc<Semaphore> {
    CONVERSION_SEMAPHORE
        .get_or_init(|| Arc::new(Semaphore::new(MAX_CONCURRENT_CONVERSIONS)))
        .clone()
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DocConverterMode {
    Auto,
    LibreOffice,
    TextUtil,
    Native,
}

impl DocConverterMode {
    fn from_env() -> Self {
        match std::env::var("OO_DOC_CONVERTER")
            .unwrap_or_default()
            .trim()
            .to_ascii_lowercase()
            .as_str()
        {
            "libreoffice" | "soffice" => Self::LibreOffice,
            "textutil" => Self::TextUtil,
            "native" | "rust" => Self::Native,
            _ => Self::Auto,
        }
    }
}

fn convert_timeout() -> Duration {
    let secs = std::env::var("OO_DOC_CONVERT_TIMEOUT_SECS")
        .ok()
        .and_then(|raw| raw.trim().parse::<u64>().ok())
        .unwrap_or(DEFAULT_CONVERT_TIMEOUT_SECS)
        .clamp(5, 120);
    Duration::from_secs(secs)
}

/// 临时目录 RAII 守卫，保证无论成功、报错还是超时取消都清理干净临时文件与隔离 Profile。
struct TempWorkDir {
    path: PathBuf,
}

impl TempWorkDir {
    fn create() -> std::io::Result<Self> {
        let path = std::env::temp_dir().join(format!("oo-doc-import-{}", uuid::Uuid::new_v4()));
        std::fs::create_dir_all(&path)?;
        Ok(Self { path })
    }

    fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for TempWorkDir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.path);
    }
}

/// 导入一份 `.doc` 文件字节流并产出 canonical `DocxImport`（DocumentModel + 图片资产 + 损失报告）。
pub async fn import_doc_with_assets(bytes: &[u8], doc_id: &str) -> Result<DocxImport, AppError> {
    let kind = oo_docx::inspect_doc(bytes)?;
    let has_macros = match kind {
        DocContainerKind::DocxZip => {
            return Ok(oo_docx::parse_docx_with_assets(bytes, doc_id)?);
        }
        DocContainerKind::Ole2WordBinary {
            encrypted: true, ..
        } => {
            return Err(AppError::Docx(DocxError::EncryptedDocument));
        }
        DocContainerKind::Ole2WordBinary {
            encrypted: false,
            has_macros,
        } => has_macros,
        DocContainerKind::Rtf | DocContainerKind::Html | DocContainerKind::WordXml2003 => false,
    };

    let mode = DocConverterMode::from_env();
    let input_ext = match kind {
        DocContainerKind::Ole2WordBinary { .. } => "doc",
        DocContainerKind::Rtf => "rtf",
        DocContainerKind::Html => "html",
        DocContainerKind::WordXml2003 => "xml",
        DocContainerKind::DocxZip => "docx",
    };

    // 1. 尝试高保真外部转换器（LibreOffice / macOS textutil）
    if mode != DocConverterMode::Native {
        let converted = match mode {
            DocConverterMode::LibreOffice => {
                let soffice = find_soffice_binary().ok_or_else(|| {
                    AppError::UnsupportedCapability(
                        "已指定 OO_DOC_CONVERTER=libreoffice，但系统未找到 soffice 可执行文件"
                            .into(),
                    )
                })?;
                convert_via_soffice(&soffice, bytes, input_ext)
                    .await
                    .map_err(|err| {
                        AppError::BadRequest(format!("LibreOffice 转换 .doc 失败：{err}"))
                    })?
                    .into()
            }
            DocConverterMode::TextUtil => {
                let textutil = find_textutil_binary().ok_or_else(|| {
                    AppError::UnsupportedCapability(
                        "已指定 OO_DOC_CONVERTER=textutil，但系统未找到 /usr/bin/textutil".into(),
                    )
                })?;
                convert_via_textutil(&textutil, bytes, input_ext)
                    .await
                    .map_err(|err| AppError::BadRequest(format!("textutil 转换 .doc 失败：{err}")))?
                    .into()
            }
            DocConverterMode::Auto => try_auto_convert_to_docx(bytes, input_ext).await,
            DocConverterMode::Native => None,
        };

        if let Some(docx_bytes) = converted {
            match oo_docx::parse_docx_with_assets(&docx_bytes, doc_id) {
                Ok(mut imported) => {
                    if has_macros {
                        imported.loss_report.unsupported.push(DocxLoss {
                            capability: "docMacros",
                            count: 1,
                            detail: "原 .doc 文档包含 VBA 宏代码，导入时已安全剥离".into(),
                        });
                    }
                    return Ok(imported);
                }
                Err(error) if mode == DocConverterMode::Auto => {
                    tracing::warn!(
                        error = %error,
                        "外部转换器产出的 .docx 解析失败，回退至纯 Rust MS-DOC 原生解析器"
                    );
                }
                Err(error) => return Err(AppError::Docx(error)),
            }
        }
    }

    // 2. 纯 Rust 零依赖原生引擎兜底
    Ok(oo_docx::parse_doc_native(bytes, doc_id)?)
}

async fn try_auto_convert_to_docx(bytes: &[u8], input_ext: &str) -> Option<Vec<u8>> {
    if let Some(soffice) = find_soffice_binary() {
        match convert_via_soffice(&soffice, bytes, input_ext).await {
            Ok(docx) => return Some(docx),
            Err(error) => {
                tracing::warn!(
                    bin = %soffice.display(),
                    error = %error,
                    "LibreOffice 转换 .doc 失败，尝试后续转换通道"
                );
            }
        }
    }
    if let Some(textutil) = find_textutil_binary() {
        match convert_via_textutil(&textutil, bytes, input_ext).await {
            Ok(docx) => return Some(docx),
            Err(error) => {
                tracing::warn!(
                    bin = %textutil.display(),
                    error = %error,
                    "textutil 转换 .doc 失败，回退至纯 Rust MS-DOC 原生解析器"
                );
            }
        }
    }
    None
}

async fn convert_via_soffice(
    soffice: &Path,
    bytes: &[u8],
    input_ext: &str,
) -> Result<Vec<u8>, String> {
    let permit = conversion_semaphore()
        .acquire_owned()
        .await
        .map_err(|_| "转换信号量已关闭".to_string())?;
    let _permit = permit;

    let work = TempWorkDir::create().map_err(|e| format!("创建临时工作目录失败：{e}"))?;
    let profile_dir = work.path().join("profile");
    let out_dir = work.path().join("out");
    std::fs::create_dir_all(&profile_dir).map_err(|e| format!("创建隔离 profile 失败：{e}"))?;
    std::fs::create_dir_all(&out_dir).map_err(|e| format!("创建输出目录失败：{e}"))?;

    let input_path = work.path().join(format!("input.{input_ext}"));
    tokio::fs::write(&input_path, bytes)
        .await
        .map_err(|e| format!("写入临时 .doc 文件失败：{e}"))?;

    let user_install = format!("-env:UserInstallation={}", file_url_from_path(&profile_dir));
    let mut cmd = Command::new(soffice);
    cmd.arg(&user_install)
        .arg("--headless")
        .arg("--invisible")
        .arg("--nocrashreport")
        .arg("--nodefault")
        .arg("--nofirststartwizard")
        .arg("--nologo")
        .arg("--norestore")
        .arg("--nolockcheck");
    if input_ext == "html" {
        // LibreOffice 默认用 Writer/Web 打开 HTML（无法导出 docx），必须显式指定 StarWriter 导入过滤器。
        cmd.arg("--infilter=HTML (StarWriter)");
    }
    cmd.arg("--convert-to")
        .arg("docx")
        .arg("--outdir")
        .arg(&out_dir)
        .arg(&input_path)
        .env("HOME", work.path())
        .kill_on_drop(true);

    let output = tokio::time::timeout(convert_timeout(), cmd.output())
        .await
        .map_err(|_| format!("LibreOffice 转换超时（>{}s）", convert_timeout().as_secs()))?
        .map_err(|e| format!("启动 LibreOffice 进程失败：{e}"))?;

    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr);
        let stdout = String::from_utf8_lossy(&output.stdout);
        return Err(format!(
            "exit={} stderr={} stdout={}",
            output.status,
            stderr.trim(),
            stdout.trim()
        ));
    }

    let out_path = out_dir.join("input.docx");
    let docx_bytes = tokio::fs::read(&out_path)
        .await
        .map_err(|e| format!("未找到转换后的 input.docx：{e}"))?;
    if docx_bytes.is_empty() {
        return Err("LibreOffice 输出了空的 .docx 文件".into());
    }
    Ok(docx_bytes)
}

fn undeclared_utf8_html(bytes: &[u8]) -> bool {
    if bytes.is_ascii() || std::str::from_utf8(bytes).is_err() {
        return false;
    }
    let head = String::from_utf8_lossy(&bytes[..bytes.len().min(8192)]).to_ascii_lowercase();
    !head
        .split('<')
        .skip(1)
        .map(|part| part.split('>').next().unwrap_or(""))
        .any(|tag| {
            (tag.starts_with("meta") && tag.contains("charset"))
                || (tag.starts_with("?xml") && tag.contains("encoding"))
        })
}

async fn convert_via_textutil(
    textutil: &Path,
    bytes: &[u8],
    input_ext: &str,
) -> Result<Vec<u8>, String> {
    if input_ext == "xml" {
        return Err("textutil 不支持 Word 2003 XML".into());
    }
    let permit = conversion_semaphore()
        .acquire_owned()
        .await
        .map_err(|_| "转换信号量已关闭".to_string())?;
    let _permit = permit;

    let work = TempWorkDir::create().map_err(|e| format!("创建临时工作目录失败：{e}"))?;
    let input_path = work.path().join(format!("input.{input_ext}"));
    let out_path = work.path().join("input.docx");
    tokio::fs::write(&input_path, bytes)
        .await
        .map_err(|e| format!("写入临时文件失败：{e}"))?;

    let mut cmd = Command::new(textutil);
    // Without a declared encoding textutil can interpret Chinese UTF-8 HTML
    // as a local 8-bit encoding even though conversion exits successfully.
    if input_ext == "html" && undeclared_utf8_html(bytes) {
        cmd.args(["-inputencoding", "UTF-8"]);
    }
    cmd.arg("-convert")
        .arg("docx")
        .arg("-output")
        .arg(&out_path)
        .arg(&input_path)
        .kill_on_drop(true);

    let output = tokio::time::timeout(convert_timeout(), cmd.output())
        .await
        .map_err(|_| format!("textutil 转换超时（>{}s）", convert_timeout().as_secs()))?
        .map_err(|e| format!("启动 textutil 失败：{e}"))?;

    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr);
        return Err(format!("exit={} stderr={}", output.status, stderr.trim()));
    }

    let docx_bytes = tokio::fs::read(&out_path)
        .await
        .map_err(|e| format!("读取 textutil 输出失败：{e}"))?;
    if docx_bytes.is_empty() {
        return Err("textutil 输出了空的 .docx 文件".into());
    }
    Ok(docx_bytes)
}

pub(crate) fn find_soffice_binary() -> Option<PathBuf> {
    if let Ok(explicit) = std::env::var("OO_SOFFICE_BIN") {
        let trimmed = explicit.trim();
        if !trimmed.is_empty() {
            let candidate = PathBuf::from(trimmed);
            if candidate.is_file() {
                return Some(candidate);
            }
        }
    }
    for name in ["soffice", "libreoffice"] {
        if let Some(found) = find_in_path(name) {
            return Some(found);
        }
    }
    for candidate in [
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
    ] {
        let path = PathBuf::from(candidate);
        if path.is_file() {
            return Some(path);
        }
    }
    None
}

fn find_textutil_binary() -> Option<PathBuf> {
    #[cfg(target_os = "macos")]
    {
        let path = PathBuf::from("/usr/bin/textutil");
        if path.is_file() {
            return Some(path);
        }
    }
    None
}

fn find_in_path(binary: &str) -> Option<PathBuf> {
    let path_var = std::env::var_os("PATH")?;
    for dir in std::env::split_paths(&path_var) {
        let full = dir.join(binary);
        if full.is_file() {
            return Some(full);
        }
    }
    None
}

fn file_url_from_path(path: &Path) -> String {
    let raw = path.to_string_lossy();
    let mut encoded = String::with_capacity(raw.len() + 16);
    encoded.push_str("file://");
    if !raw.starts_with('/') {
        encoded.push('/');
    }
    for byte in raw.as_bytes() {
        match byte {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'/' | b'-' | b'_' | b'.' | b'~' => {
                encoded.push(*byte as char);
            }
            other => {
                encoded.push_str(&format!("%{other:02X}"));
            }
        }
    }
    encoded
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_infer_utf8_for_html_without_encoding_metadata() {
        assert!(undeclared_utf8_html(
            "<html><body>会议纪要</body></html>".as_bytes()
        ));
        assert!(!undeclared_utf8_html(
            r#"<META CHARSET="GBK">会议"#.as_bytes()
        ));
        assert!(!undeclared_utf8_html(b"<html>\xbb\xe1\xd2\xe9</html>"));
        assert!(!undeclared_utf8_html(b"<body>sample</body>"));
    }

    #[cfg(target_os = "macos")]
    #[tokio::test]
    async fn textutil_preserves_chinese_in_unmarked_utf8_html() {
        let Some(tool) = find_textutil_binary() else {
            return;
        };
        let sample = "<html><body><h1>会议纪要</h1><p>已确认下季度路线图。</p></body></html>";
        let bytes = convert_via_textutil(&tool, sample.as_bytes(), "html")
            .await
            .unwrap();
        let imported = oo_docx::parse_docx(&bytes, "textutil")
            .unwrap()
            .plain_text();
        assert!(imported.contains("会议纪要") && imported.contains("已确认下季度路线图。"));
    }

    #[test]
    fn encodes_profile_path_as_valid_file_url() {
        assert_eq!(
            file_url_from_path(Path::new("/tmp/oo doc/profile")),
            "file:///tmp/oo%20doc/profile"
        );
    }

    #[tokio::test]
    async fn imports_rtf_and_html_disguised_docs_via_pipeline() {
        let html = r#"<html><body><h1>季度总结</h1><p>核心指标达成</p><table><tr><td>Q1</td><td>120%</td></tr></table></body></html>"#.as_bytes();
        let imported = import_doc_with_assets(html, "doc-html-test")
            .await
            .expect("html-disguised .doc should import");
        let plain = imported.document.plain_text();
        assert!(plain.contains("季度总结"), "plain={plain}");
        assert!(plain.contains("核心指标达成"), "plain={plain}");
    }
}
