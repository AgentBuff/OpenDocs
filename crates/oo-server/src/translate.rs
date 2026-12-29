//! 无状态文本翻译接口（`POST /api/translate`）。
//!
//! 仅作为文档/表格/演示文稿等前端编辑器的辅助翻译能力，不持有任何领域状态、不写库。
//! 优先调用高质量神经网络翻译上游（Google Translate 公共接口），在受限网络下自动回退至 MyMemory。

use axum::Json;
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::process::Stdio;
use tokio::{io::AsyncWriteExt, process::Command};

use crate::auth::CurrentUser;

use crate::error::AppError;

const MAX_TRANSLATE_CHARS: usize = 20_000;
const GOOGLE_CHUNK_CHARS: usize = 1_800;
const MYMEMORY_CHUNK_BYTES: usize = 420;

const TARGET_LANGS: &[&str] = &[
    "zh-CN", "zh-TW", "en", "ja", "ko", "fr", "de", "es", "ru", "pt", "it", "ar",
];

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TranslateRequest {
    pub text: String,
    #[serde(default = "default_source_lang")]
    pub source_lang: String,
    pub target_lang: String,
}

fn default_source_lang() -> String {
    "auto".to_string()
}

#[derive(Debug, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct TranslateResponse {
    pub translated_text: String,
    pub detected_source_lang: Option<String>,
    pub source_lang: String,
    pub target_lang: String,
    pub provider: String,
}

pub async fn translate(
    _user: CurrentUser,
    Json(req): Json<TranslateRequest>,
) -> Result<Json<TranslateResponse>, AppError> {
    let source_lang = normalize_lang(&req.source_lang, true)
        .ok_or_else(|| AppError::BadRequest(format!("不支持的源语言：{}", req.source_lang)))?;
    let target_lang = normalize_lang(&req.target_lang, false)
        .ok_or_else(|| AppError::BadRequest(format!("不支持的目标语言：{}", req.target_lang)))?;

    let char_count = req.text.chars().count();
    if char_count > MAX_TRANSLATE_CHARS {
        return Err(AppError::BadRequest(format!(
            "单次翻译文本不能超过 {MAX_TRANSLATE_CHARS} 个字符（当前 {char_count} 个字符）"
        )));
    }

    if req.text.trim().is_empty() {
        return Ok(Json(TranslateResponse {
            translated_text: String::new(),
            detected_source_lang: None,
            source_lang: source_lang.to_string(),
            target_lang: target_lang.to_string(),
            provider: "passthrough".to_string(),
        }));
    }

    if source_lang != "auto" && source_lang == target_lang {
        return Ok(Json(TranslateResponse {
            translated_text: req.text,
            detected_source_lang: Some(source_lang.to_string()),
            source_lang: source_lang.to_string(),
            target_lang: target_lang.to_string(),
            provider: "passthrough".to_string(),
        }));
    }

    match translate_via_google(&req.text, source_lang, target_lang).await {
        Ok((translated_text, detected)) => Ok(Json(TranslateResponse {
            translated_text,
            detected_source_lang: detected,
            source_lang: source_lang.to_string(),
            target_lang: target_lang.to_string(),
            provider: "google".to_string(),
        })),
        Err(_) => {
            tracing::warn!("google translate failed, falling back to mymemory");
            match translate_via_mymemory(&req.text, source_lang, target_lang).await {
                Ok((translated_text, detected)) => Ok(Json(TranslateResponse {
                    translated_text,
                    detected_source_lang: detected,
                    source_lang: source_lang.to_string(),
                    target_lang: target_lang.to_string(),
                    provider: "mymemory".to_string(),
                })),
                Err(_) => {
                    tracing::warn!("mymemory translate fallback also failed");
                    Err(AppError::Internal(
                        "翻译服务暂时不可用，请检查网络连接后重试".to_string(),
                    ))
                }
            }
        }
    }
}

pub fn normalize_lang(raw: &str, allow_auto: bool) -> Option<&'static str> {
    let trimmed = raw.trim();
    if allow_auto && trimmed.eq_ignore_ascii_case("auto") {
        return Some("auto");
    }
    let lower = trimmed.to_ascii_lowercase();
    match lower.as_str() {
        "zh" | "zh-cn" | "zh_cn" | "zh-hans" | "zh-sg" => Some("zh-CN"),
        "zh-tw" | "zh_tw" | "zh-hant" | "zh-hk" => Some("zh-TW"),
        "en" | "en-us" | "en-gb" => Some("en"),
        "ja" | "jp" | "ja-jp" => Some("ja"),
        "ko" | "kr" | "ko-kr" => Some("ko"),
        "fr" | "fr-fr" => Some("fr"),
        "de" | "de-de" => Some("de"),
        "es" | "es-es" => Some("es"),
        "ru" | "ru-ru" => Some("ru"),
        "pt" | "pt-br" | "pt-pt" => Some("pt"),
        "it" | "it-it" => Some("it"),
        "ar" | "ar-sa" => Some("ar"),
        _ => TARGET_LANGS
            .iter()
            .copied()
            .find(|code| code.eq_ignore_ascii_case(trimmed)),
    }
}

// Keep document text out of argv and logs. Neither local curl configuration nor
// unrelated service credentials should be inherited by the external process.
async fn provider_request(text: &str, args: &[&str]) -> Result<String, String> {
    let mut cmd = Command::new("curl");
    cmd.env_clear();
    for name in [
        "PATH",
        "HTTPS_PROXY",
        "https_proxy",
        "ALL_PROXY",
        "all_proxy",
        "NO_PROXY",
        "no_proxy",
        "SSL_CERT_FILE",
        "SSL_CERT_DIR",
        "CURL_CA_BUNDLE",
    ] {
        if let Some(value) = std::env::var_os(name) {
            cmd.env(name, value);
        }
    }
    let mut child = cmd
        .args([
            "--disable",
            "--silent",
            "--fail",
            "--max-time",
            "8",
            "--max-filesize",
            "1048576",
            "--data-urlencode",
            "q@-",
        ])
        .args(args)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .kill_on_drop(true)
        .spawn()
        .map_err(|_| "translation process unavailable")?;
    let mut input = child.stdin.take().ok_or("translation input unavailable")?;
    input
        .write_all(text.as_bytes())
        .await
        .map_err(|_| "translation input failed")?;
    drop(input);
    let output = child
        .wait_with_output()
        .await
        .map_err(|_| "translation request failed")?;
    if !output.status.success() {
        return Err("translation service unsuccessful".into());
    }
    String::from_utf8(output.stdout).map_err(|_| "invalid translation encoding".into())
}

async fn translate_via_google(
    text: &str,
    source_lang: &str,
    target_lang: &str,
) -> Result<(String, Option<String>), String> {
    let chunks = split_chunks_by_chars(text, GOOGLE_CHUNK_CHARS);
    let mut parts = Vec::with_capacity(chunks.len());
    let mut detected_lang: Option<String> = None;

    for chunk in chunks {
        if chunk.trim().is_empty() {
            parts.push(chunk);
            continue;
        }
        let url = format!(
            "https://translate.googleapis.com/translate_a/single?client=gtx&sl={source_lang}&tl={target_lang}&dt=t"
        );
        let body = provider_request(&chunk, &["--user-agent", "Mozilla/5.0", &url]).await?;
        let (translated, detected) = parse_google_response(&body)?;
        if detected_lang.is_none() {
            detected_lang = detected;
        }
        parts.push(translated);
    }

    Ok((parts.join("\n"), detected_lang))
}

async fn translate_via_mymemory(
    text: &str,
    source_lang: &str,
    target_lang: &str,
) -> Result<(String, Option<String>), String> {
    let effective_source = if source_lang == "auto" {
        detect_script_lang(text, target_lang)
    } else {
        source_lang
    };
    if effective_source == target_lang {
        return Ok((text.to_string(), Some(effective_source.to_string())));
    }

    let chunks = split_chunks_by_utf8_bytes(text, MYMEMORY_CHUNK_BYTES);
    let mut parts = Vec::with_capacity(chunks.len());
    for chunk in chunks {
        if chunk.trim().is_empty() {
            parts.push(chunk);
            continue;
        }
        let langpair = format!("langpair={effective_source}|{target_lang}");
        let body = provider_request(
            &chunk,
            &[
                "--get",
                "--data-urlencode",
                &langpair,
                "https://api.mymemory.translated.net/get",
            ],
        )
        .await?;
        let translated = parse_mymemory_response(&body)?;
        parts.push(translated);
    }

    Ok((parts.join("\n"), Some(effective_source.to_string())))
}

pub fn parse_google_response(body: &str) -> Result<(String, Option<String>), String> {
    let parsed: Value =
        serde_json::from_str(body).map_err(|err| format!("invalid google json: {err}"))?;
    let segments = parsed
        .get(0)
        .and_then(Value::as_array)
        .ok_or_else(|| "google response missing segment array".to_string())?;

    let mut translated = String::new();
    for segment in segments {
        if let Some(piece) = segment.get(0).and_then(Value::as_str) {
            translated.push_str(piece);
        }
    }

    let detected = parsed
        .get(2)
        .and_then(Value::as_str)
        .map(|raw| normalize_lang(raw, false).unwrap_or(raw).to_string());

    Ok((translated, detected))
}

pub fn parse_mymemory_response(body: &str) -> Result<String, String> {
    let parsed: Value =
        serde_json::from_str(body).map_err(|err| format!("invalid mymemory json: {err}"))?;
    let status = parsed
        .get("responseStatus")
        .and_then(|v| v.as_u64().or_else(|| v.as_str()?.parse::<u64>().ok()))
        .unwrap_or(200);
    if status != 200 {
        return Err(format!("mymemory returned status {status}"));
    }
    let translated = parsed
        .get("responseData")
        .and_then(|d| d.get("translatedText"))
        .and_then(Value::as_str)
        .ok_or_else(|| "mymemory response missing translatedText".to_string())?;
    Ok(translated.trim().to_string())
}

pub fn detect_script_lang(text: &str, target_lang: &str) -> &'static str {
    let mut cjk = 0usize;
    let mut kana = 0usize;
    let mut hangul = 0usize;
    let mut cyrillic = 0usize;
    let mut arabic = 0usize;
    let mut latin = 0usize;

    for ch in text.chars() {
        let code = ch as u32;
        if (0x3040..=0x30FF).contains(&code) {
            kana += 1;
        } else if (0xAC00..=0xD7AF).contains(&code) || (0x1100..=0x11FF).contains(&code) {
            hangul += 1;
        } else if (0x4E00..=0x9FFF).contains(&code) || (0x3400..=0x4DBF).contains(&code) {
            cjk += 1;
        } else if (0x0400..=0x04FF).contains(&code) {
            cyrillic += 1;
        } else if (0x0600..=0x06FF).contains(&code) {
            arabic += 1;
        } else if ch.is_ascii_alphabetic() {
            latin += 1;
        }
    }

    if kana > 0 {
        "ja"
    } else if hangul > 0 {
        "ko"
    } else if cjk > 0 && cjk * 2 >= latin {
        "zh-CN"
    } else if cyrillic > latin {
        "ru"
    } else if arabic > latin {
        "ar"
    } else if target_lang == "en" && cjk > 0 {
        "zh-CN"
    } else {
        "en"
    }
}

pub fn split_chunks_by_chars(text: &str, max_chars: usize) -> Vec<String> {
    if text.chars().count() <= max_chars {
        return vec![text.to_string()];
    }
    let mut chunks = Vec::new();
    let mut current = String::new();
    let mut current_chars = 0usize;

    for line in text.split('\n') {
        let line_chars = line.chars().count();
        if current_chars > 0 && current_chars + 1 + line_chars > max_chars {
            chunks.push(std::mem::take(&mut current));
            current_chars = 0;
        }
        if line_chars > max_chars {
            let mut slice = String::new();
            let mut count = 0usize;
            for ch in line.chars() {
                slice.push(ch);
                count += 1;
                if count >= max_chars {
                    chunks.push(std::mem::take(&mut slice));
                    count = 0;
                }
            }
            if !slice.is_empty() {
                current = slice;
                current_chars = count;
            }
            continue;
        }
        if current_chars > 0 {
            current.push('\n');
            current_chars += 1;
        }
        current.push_str(line);
        current_chars += line_chars;
    }

    if !current.is_empty() || chunks.is_empty() {
        chunks.push(current);
    }
    chunks
}

pub fn split_chunks_by_utf8_bytes(text: &str, max_bytes: usize) -> Vec<String> {
    if text.len() <= max_bytes {
        return vec![text.to_string()];
    }
    let mut chunks = Vec::new();
    let mut current = String::new();

    for line in text.split('\n') {
        if !current.is_empty() && current.len() + 1 + line.len() > max_bytes {
            chunks.push(std::mem::take(&mut current));
        }
        if line.len() > max_bytes {
            let mut slice = String::new();
            for ch in line.chars() {
                if slice.len() + ch.len_utf8() > max_bytes && !slice.is_empty() {
                    chunks.push(std::mem::take(&mut slice));
                }
                slice.push(ch);
            }
            if !slice.is_empty() {
                current = slice;
            }
            continue;
        }
        if !current.is_empty() {
            current.push('\n');
        }
        current.push_str(line);
    }

    if !current.is_empty() || chunks.is_empty() {
        chunks.push(current);
    }
    chunks
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn normalizes_language_codes_and_rejects_unknown() {
        assert_eq!(normalize_lang("auto", true), Some("auto"));
        assert_eq!(normalize_lang("auto", false), None);
        assert_eq!(normalize_lang("zh", false), Some("zh-CN"));
        assert_eq!(normalize_lang("zh-Hans", false), Some("zh-CN"));
        assert_eq!(normalize_lang("zh-TW", false), Some("zh-TW"));
        assert_eq!(normalize_lang("en-US", false), Some("en"));
        assert_eq!(normalize_lang("ja", false), Some("ja"));
        assert_eq!(normalize_lang("invalid;rm -rf", true), None);
    }

    #[test]
    fn parses_multiline_google_translate_payload() {
        let payload = r#"[[["Hello, world.\n","你好，世界。\n",null,null,3],["Second line.","第二行。",null,null,3]],null,"zh-CN",null,null,null,1]"#;
        let (text, detected) = parse_google_response(payload).expect("valid google payload");
        assert_eq!(text, "Hello, world.\nSecond line.");
        assert_eq!(detected.as_deref(), Some("zh-CN"));
    }

    #[test]
    fn parses_mymemory_payload_and_errors() {
        let ok = r#"{"responseData":{"translatedText":"Hello"},"responseStatus":200}"#;
        assert_eq!(parse_mymemory_response(ok).unwrap(), "Hello");
        let err = r#"{"responseData":{"translatedText":""},"responseStatus":403}"#;
        assert!(parse_mymemory_response(err).is_err());
    }

    #[test]
    fn detects_scripts_accurately() {
        assert_eq!(detect_script_lang("你好，今天开会", "en"), "zh-CN");
        assert_eq!(detect_script_lang("Hello world", "zh-CN"), "en");
        assert_eq!(detect_script_lang("こんにちは世界", "en"), "ja");
        assert_eq!(detect_script_lang("안녕하세요", "en"), "ko");
    }

    #[test]
    fn splits_long_text_without_losing_lines() {
        let input = "第一行\n第二行\n第三行";
        let chunks = split_chunks_by_chars(input, 7);
        assert_eq!(chunks.join("\n"), input);
        let byte_chunks = split_chunks_by_utf8_bytes(input, 12);
        assert_eq!(byte_chunks.join("\n"), input);
    }

    fn test_user() -> CurrentUser {
        CurrentUser {
            id: "test-user".into(),
            username: "test-user".into(),
            display_name: "Test User".into(),
            email: None,
            tenant_id: "tenant-1".into(),
            tenant_code: Some("agentbuff".into()),
            tenant_type: Some("enterprise".into()),
            org_id: None,
            roles: vec![],
        }
    }

    #[tokio::test]
    async fn handler_handles_empty_and_passthrough_and_invalid_lang() {
        let empty = translate(
            test_user(),
            Json(TranslateRequest {
                text: "   ".into(),
                source_lang: "auto".into(),
                target_lang: "en".into(),
            }),
        )
        .await
        .expect("empty text succeeds")
        .0;
        assert_eq!(empty.translated_text, "");
        assert_eq!(empty.provider, "passthrough");

        let same = translate(
            test_user(),
            Json(TranslateRequest {
                text: "Hello".into(),
                source_lang: "en".into(),
                target_lang: "en".into(),
            }),
        )
        .await
        .expect("same lang succeeds")
        .0;
        assert_eq!(same.translated_text, "Hello");
        assert_eq!(same.provider, "passthrough");

        let bad = translate(
            test_user(),
            Json(TranslateRequest {
                text: "Hello".into(),
                source_lang: "auto".into(),
                target_lang: "klingon".into(),
            }),
        )
        .await;
        assert!(bad.is_err());
    }
}
