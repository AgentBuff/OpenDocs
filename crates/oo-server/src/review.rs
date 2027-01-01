//! Durable review threads across all five artifact kinds.
//!
//! Comments and suggestions are collaboration metadata, not RichText styles
//! and not a second model. Documents anchor to text ranges. Whiteboards use
//! fixed scene coordinates. Slide, object and topic anchors follow stable
//! identifiers, including across reordering and restoration from history.

mod advance;
pub(crate) mod spreadsheet_mentions;
mod suggestion;
pub(crate) mod xlsx;
pub(crate) use advance::Acceptance;

use std::collections::{HashMap, HashSet};

use axum::extract::{Path, State};
use axum::http::StatusCode;
use axum::http::{HeaderMap, HeaderValue};
use axum::Json;
use chrono::{DateTime, Utc};
use oo_schema::{ArtifactPayload, BlockData, DocumentModel, GridRange, RichText, SpreadsheetModel};
use serde::{Deserialize, Serialize};
use sqlx::Row;

use crate::artifact_routes::{authorize, load_artifact, load_canonical_artifact, Role};
use crate::auth::CurrentUser;
use crate::db::ArtifactKind;
use crate::error::AppError;
use crate::AppState;

const MAX_IDENTIFIER_BYTES: usize = 128;
const MAX_BODY_BYTES: usize = 10_000;
const MAX_MENTIONS: usize = 32;
const MAX_ANCHOR_RANGES: usize = 10_000;
const MAX_ANCHOR_CONTEXT_BYTES: usize = 4 * 1024 * 1024;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentReviewRange {
    pub block_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub row_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_id: Option<String>,
    pub start: usize,
    pub end: usize,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentReviewAnchor {
    pub version: u8,
    pub revision: u64,
    pub ranges: Vec<DocumentReviewRange>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct WhiteboardReviewAnchor {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub pdf: Option<PdfSelection>,
    pub version: u8,
    pub revision: u64,
    pub x: f64,
    pub y: f64,
}

/// Coordinates are fractions of the upright page, independent of device DPI.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PdfSelection {
    pub page: u64,
    pub style: PdfStyle,
    pub color: String,
    pub quote: String,
    pub rects: Vec<[f64; 4]>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PdfStyle {
    Highlight,
    Underline,
    Strikeout,
    Note,
}

impl PdfSelection {
    fn valid(&self, pages: u64) -> bool {
        (1..=pages).contains(&self.page)
            && self.quote.chars().count() <= 4096
            && matches!(self.color.as_str(), "yellow" | "red" | "green" | "blue")
            && (1..=128).contains(&self.rects.len())
            && self.rects.iter().all(|&[x, y, w, h]| {
                x >= 0. && y >= 0. && w > 0. && h > 0. && x + w <= 1.000001 && y + h <= 1.000001
            })
            && (matches!(self.style, PdfStyle::Note) || !self.quote.trim().is_empty())
    }
}

/// Grid addresses move with whole-row and whole-column transactions.
/// When merged, the top-left cell represents the entire protected range.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SpreadsheetReviewAnchor {
    pub version: u8,
    pub revision: u64,
    pub sheet_id: String,
    pub row: u32,
    pub column: u32,
}
impl SpreadsheetReviewAnchor {
    fn range(&self, model: &SpreadsheetModel) -> Option<GridRange> {
        if self.version != 1
            || self.row >= 1_048_576
            || self.column >= 16_384
            || self.sheet_id.trim().is_empty()
        {
            return None;
        }
        let sheet = model.sheets.iter().find(|s| s.id == self.sheet_id)?;
        let (row, column) = (self.row, self.column);
        let merged = sheet.metadata.merged_ranges.iter().find(|r| {
            (r.start_row..=r.end_row).contains(&row)
                && (r.start_column..=r.end_column).contains(&column)
        });
        match merged {
            Some(r) if (r.start_row, r.start_column) != (row, column) => None,
            Some(r) => Some(*r),
            None => Some(GridRange {
                start_row: row,
                end_row: row,
                start_column: column,
                end_column: column,
            }),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SlideAnchor {
    pub version: u8,
    pub revision: u64,
    pub slide_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub object_id: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TopicAnchor {
    pub version: u8,
    pub revision: u64,
    pub topic_id: String,
}

/// Build one lookup per snapshot, not one scan for each message.
#[derive(Default)]
struct SceneTargets<'a> {
    slides: HashMap<&'a str, HashSet<&'a str>>,
    topics: HashSet<&'a str>,
}
impl<'a> SceneTargets<'a> {
    fn index(payload: &'a ArtifactPayload) -> Self {
        let mut targets = Self::default();
        match payload {
            ArtifactPayload::Presentation(deck) => {
                for slide in &deck.slides {
                    targets.slides.insert(
                        &slide.id,
                        slide.nodes.iter().map(|node| node.id.as_str()).collect(),
                    );
                }
            }
            ArtifactPayload::Mindmap(map) => targets
                .topics
                .extend(map.nodes.iter().map(|n| n.id.as_str())),
            _ => {}
        }
        targets
    }
    fn contains(&self, anchor: &ReviewAnchor) -> bool {
        match anchor {
            ReviewAnchor::Slide(a) => {
                a.version == 1
                    && self.slides.get(a.slide_id.as_str()).is_some_and(|objects| {
                        a.object_id
                            .as_ref()
                            .is_none_or(|id| objects.contains(id.as_str()))
                    })
            }
            ReviewAnchor::Topic(a) => a.version == 1 && self.topics.contains(a.topic_id.as_str()),
            _ => false,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(untagged)]
pub enum ReviewAnchor {
    Slide(SlideAnchor),
    Topic(TopicAnchor),
    Document(DocumentReviewAnchor),
    Whiteboard(WhiteboardReviewAnchor),
    Spreadsheet(SpreadsheetReviewAnchor),
}

impl ReviewAnchor {
    fn revision(&self) -> u64 {
        match self {
            Self::Slide(a) => a.revision,
            Self::Topic(a) => a.revision,
            Self::Document(a) => a.revision,
            Self::Whiteboard(a) => a.revision,
            Self::Spreadsheet(a) => a.revision,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum StructureChange {
    JoinParagraphs,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentSuggestion {
    pub original_text: String,
    pub replacement: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub structure: Option<StructureChange>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub format: Option<suggestion::FormatChange>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CreateReviewRequest {
    pub thread_id: String,
    pub message_id: String,
    pub anchor: ReviewAnchor,
    pub body: String,
    #[serde(default)]
    pub mentions: Vec<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CreateSuggestionRequest {
    pub thread_id: String,
    pub message_id: String,
    pub anchor: DocumentReviewAnchor,
    pub body: String,
    #[serde(default)]
    pub mentions: Vec<String>,
    pub suggestion: DocumentSuggestion,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CreateReviewMessageRequest {
    pub message_id: String,
    pub body: String,
    #[serde(default)]
    pub mentions: Vec<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct UpdateReviewRequest {
    pub state: ReviewState,
    pub expected_state_version: Option<u64>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReviewKind {
    Comment,
    Suggestion,
}

impl ReviewKind {
    fn as_str(self) -> &'static str {
        match self {
            Self::Comment => "comment",
            Self::Suggestion => "suggestion",
        }
    }

    fn parse(value: &str) -> Result<Self, AppError> {
        match value {
            "comment" => Ok(Self::Comment),
            "suggestion" => Ok(Self::Suggestion),
            _ => Err(AppError::Internal("数据库中存在未知 review kind".into())),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReviewState {
    Open,
    Resolved,
    Accepted,
    Rejected,
}

impl ReviewState {
    fn as_str(self) -> &'static str {
        match self {
            Self::Open => "open",
            Self::Resolved => "resolved",
            Self::Accepted => "accepted",
            Self::Rejected => "rejected",
        }
    }

    fn parse(value: &str) -> Result<Self, AppError> {
        match value {
            "open" => Ok(Self::Open),
            "resolved" => Ok(Self::Resolved),
            "accepted" => Ok(Self::Accepted),
            "rejected" => Ok(Self::Rejected),
            _ => Err(AppError::Internal("数据库中存在未知 review state".into())),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ReviewAnchorState {
    Current,
    Stale,
    Detached,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReviewMessage {
    pub message_id: String,
    pub author_id: String,
    pub body: String,
    pub mentions: Vec<String>,
    pub created_at: DateTime<Utc>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReviewThread {
    pub thread_id: String,
    pub artifact_id: String,
    pub kind: ReviewKind,
    pub state: ReviewState,
    pub state_version: u64,
    pub author_id: String,
    pub anchor: Option<ReviewAnchor>,
    pub anchor_state: ReviewAnchorState,
    pub base_revision: u64,
    pub quoted_text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub suggestion: Option<DocumentSuggestion>,
    pub messages: Vec<ReviewMessage>,
    pub created_at: DateTime<Utc>,
    pub updated_at: DateTime<Utc>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReviewPage {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub viewer: Option<ReviewViewer>,
    pub artifact_id: String,
    pub revision: u64,
    pub threads: Vec<ReviewThread>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReviewViewer {
    user_id: String,
    can_comment: bool,
}

pub async fn list(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<ReviewPage>, AppError> {
    // Polling a board only needs the role and current revision, not a full scene read.
    let meta = authorize(&state, &user, &id, Role::Viewer).await?;
    let (mut current, mut revision, viewer) = match meta.kind {
        ArtifactKind::Document => {
            let (_, artifact) = load_document(&state, &user, &id).await?;
            (Some(artifact.payload), artifact.revision, None)
        }
        ArtifactKind::Whiteboard
        | ArtifactKind::Spreadsheet
        | ArtifactKind::Mindmap
        | ArtifactKind::Presentation => {
            let can_comment = crate::artifact_security::can_comment(&state, &user, &meta).await?;
            (
                None,
                meta.version as u64,
                Some(ReviewViewer {
                    user_id: user.id.clone(),
                    can_comment,
                }),
            )
        }
    };
    let rows = sqlx::query(
        "SELECT thread_id, kind, state, state_version, author_id, anchor_json, anchor_context_json, base_revision, suggestion_json, created_at, updated_at
         FROM artifact_review_threads WHERE artifact_id = ? ORDER BY updated_at, thread_id",
    )
    .bind(&id)
    .fetch_all(&state.pool)
    .await?;
    // A file without discussions needs no snapshot read on each poll.
    let policy = crate::spreadsheet_protection::restrictions(&state, &user, &meta).await?;
    if needs_target_check(meta.kind) && !rows.is_empty() {
        let (_, artifact) = load_canonical_artifact(&state, &user, &id).await?;
        revision = artifact.revision;
        current = Some(artifact.payload);
    }
    let policy = match &current {
        Some(ArtifactPayload::Spreadsheet(model)) => policy.include_merges(model),
        _ => policy,
    };
    let message_rows = sqlx::query(
        "SELECT m.message_id, m.thread_id, m.author_id, m.body, m.mentions_json, m.created_at
         FROM artifact_review_messages m JOIN artifact_review_threads t ON t.thread_id = m.thread_id
         WHERE t.artifact_id = ? ORDER BY m.created_at, m.message_id",
    )
    .bind(&id)
    .fetch_all(&state.pool)
    .await?;
    let mut messages: HashMap<String, Vec<ReviewMessage>> = HashMap::new();
    for row in message_rows {
        let thread_id: String = row.try_get("thread_id")?;
        let mentions_json: String = row.try_get("mentions_json")?;
        messages.entry(thread_id).or_default().push(ReviewMessage {
            message_id: row.try_get("message_id")?,
            author_id: row.try_get("author_id")?,
            body: row.try_get("body")?,
            mentions: decode_json(&mentions_json, "review mentions")?,
            created_at: row.try_get("created_at")?,
        });
    }
    let targets = current
        .as_ref()
        .map(SceneTargets::index)
        .unwrap_or_default();
    let mut threads = Vec::with_capacity(rows.len());
    for row in rows {
        let thread_id: String = row.try_get("thread_id")?;
        let anchor_json: String = row.try_get("anchor_json")?;
        let anchor: ReviewAnchor = decode_json(&anchor_json, "review anchor")?;
        let context: Option<Vec<String>> = row
            .try_get::<Option<String>, _>("anchor_context_json")?
            .as_deref()
            .map(|value| decode_json(value, "review anchor context"))
            .transpose()?;
        let suggestion_json: Option<String> = row.try_get("suggestion_json")?;
        let suggestion: Option<DocumentSuggestion> = suggestion_json
            .as_deref()
            .map(|value| decode_json(value, "review suggestion"))
            .transpose()?;
        let (anchor_state, quoted_text, anchor) = match (current.as_ref(), anchor) {
            (Some(ArtifactPayload::Document(model)), ReviewAnchor::Document(mut a)) => {
                let (mut status, text) = anchor_status(model, &a, context.as_deref(), revision);
                if status == ReviewAnchorState::Current
                    && row.try_get::<String, _>("state")? == "open"
                {
                    if suggestion.as_ref().is_some_and(|s| s.structure.is_some())
                        && row.try_get::<i64, _>("base_revision")? as u64 != revision
                    {
                        status = ReviewAnchorState::Stale;
                    }
                    if let Some(format) = suggestion.as_ref().and_then(|s| s.format.as_ref()) {
                        if !format.matches(model, &a)? {
                            status = ReviewAnchorState::Stale;
                        }
                    }
                }
                a.revision = revision;
                (status, text, ReviewAnchor::Document(a))
            }
            (Some(ArtifactPayload::Presentation(_)), mut a @ ReviewAnchor::Slide(_))
            | (Some(ArtifactPayload::Mindmap(_)), mut a @ ReviewAnchor::Topic(_)) => {
                if !targets.contains(&a) {
                    continue;
                }
                match &mut a {
                    ReviewAnchor::Slide(anchor) => anchor.revision = revision,
                    ReviewAnchor::Topic(anchor) => anchor.revision = revision,
                    _ => unreachable!(),
                }
                (ReviewAnchorState::Current, String::new(), a)
            }
            (Some(ArtifactPayload::Spreadsheet(model)), ReviewAnchor::Spreadsheet(mut a)) => {
                let Some(range) = a.range(model) else {
                    continue;
                };
                if policy.private_range(&a.sheet_id, range)
                    || !policy.can_view_range(&a.sheet_id, range)
                {
                    continue;
                }
                a.revision = revision;
                (
                    ReviewAnchorState::Current,
                    String::new(),
                    ReviewAnchor::Spreadsheet(a),
                )
            }
            (None, ReviewAnchor::Whiteboard(mut a)) if meta.kind == ArtifactKind::Whiteboard => {
                a.revision = revision;
                (
                    ReviewAnchorState::Current,
                    String::new(),
                    ReviewAnchor::Whiteboard(a),
                )
            }
            _ => return Err(AppError::Internal("评论锚点与文件类型不符".into())),
        };
        threads.push(ReviewThread {
            thread_id: thread_id.clone(),
            artifact_id: id.clone(),
            kind: ReviewKind::parse(&row.try_get::<String, _>("kind")?)?,
            state: ReviewState::parse(&row.try_get::<String, _>("state")?)?,
            state_version: row.try_get::<i64, _>("state_version")? as u64,
            author_id: row.try_get("author_id")?,
            anchor: (anchor_state == ReviewAnchorState::Current).then_some(anchor),
            anchor_state,
            base_revision: row.try_get::<i64, _>("base_revision")? as u64,
            quoted_text,
            suggestion,
            messages: messages.remove(&thread_id).unwrap_or_default(),
            created_at: row.try_get("created_at")?,
            updated_at: row.try_get("updated_at")?,
        });
    }
    Ok(Json(ReviewPage {
        artifact_id: id,
        revision,
        viewer,
        threads,
    }))
}

pub async fn create_comment(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(request): Json<CreateReviewRequest>,
) -> Result<(StatusCode, Json<ReviewPage>), AppError> {
    create_thread(
        &state,
        &user,
        &id,
        ReviewKind::Comment,
        request.thread_id,
        request.message_id,
        request.anchor,
        request.body,
        request.mentions,
        None,
    )
    .await?;
    let page = list(State(state), user, Path(id)).await?.0;
    Ok((StatusCode::CREATED, Json(page)))
}

pub async fn create_suggestion(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(request): Json<CreateSuggestionRequest>,
) -> Result<(StatusCode, Json<ReviewPage>), AppError> {
    create_thread(
        &state,
        &user,
        &id,
        ReviewKind::Suggestion,
        request.thread_id,
        request.message_id,
        ReviewAnchor::Document(request.anchor),
        request.body,
        request.mentions,
        Some(request.suggestion),
    )
    .await?;
    let page = list(State(state), user, Path(id)).await?.0;
    Ok((StatusCode::CREATED, Json(page)))
}

#[allow(clippy::too_many_arguments)]
async fn create_thread(
    state: &AppState,
    user: &CurrentUser,
    artifact_id: &str,
    kind: ReviewKind,
    thread_id: String,
    message_id: String,
    anchor: ReviewAnchor,
    body: String,
    mentions: Vec<String>,
    suggestion: Option<DocumentSuggestion>,
) -> Result<(), AppError> {
    let _write_guard = state.write_lock.lock().await?;
    if kind == ReviewKind::Comment {
        require_comment(state, user, artifact_id).await?;
    } else {
        authorize(state, user, artifact_id, Role::Editor).await?;
    }
    let request_json = serde_json::to_string(&serde_json::json!({
        "kind": kind, "threadId": thread_id, "messageId": message_id,
        "anchor": anchor, "body": body, "mentions": mentions, "suggestion": suggestion,
    }))
    .map_err(|error| AppError::Internal(error.to_string()))?;
    // Compare the original request, not whichever reply happens to sort first.
    // A response-lost retry remains safe after later document changes.
    if let Some(existing) = sqlx::query(
        "SELECT author_id, create_request_json FROM artifact_review_threads WHERE artifact_id = ? AND thread_id = ?",
    ).bind(artifact_id).bind(&thread_id).fetch_optional(&state.pool).await? {
        if existing.try_get::<String, _>("author_id")? == user.id
            && existing.try_get::<Option<String>, _>("create_request_json")?.as_deref() == Some(request_json.as_str()) {
            return Ok(());
        }
        return Err(AppError::BadRequest("review threadId 已用于不同的请求".into()));
    }
    if kind == ReviewKind::Suggestion
        && crate::document_protection::read(state, artifact_id)
            .await?
            .mode
            == crate::document_protection::Mode::CommentsOnly
    {
        return Err(AppError::Forbidden);
    }
    let (meta, artifact) = load_canonical_artifact(state, user, artifact_id).await?;
    validate_identifier(&thread_id, "threadId")?;
    validate_identifier(&message_id, "messageId")?;
    validate_message(&body, &mentions)?;
    if anchor.revision() != artifact.revision {
        return Err(AppError::VersionConflict);
    }
    let context = match (&artifact.payload, &anchor) {
        (ArtifactPayload::Document(current_document), ReviewAnchor::Document(anchor)) => {
            let context = anchor_context(current_document, anchor)?;
            let selected = quoted_text(anchor, &context);
            if context.iter().map(String::len).sum::<usize>() > MAX_ANCHOR_CONTEXT_BYTES {
                return Err(AppError::BadRequest("批注范围过大，请缩小选区".into()));
            }
            if let Some(suggestion) = &suggestion {
                if suggestion.replacement.len() > MAX_BODY_BYTES {
                    return Err(AppError::BadRequest("suggestion replacement 过长".into()));
                }
                if suggestion.structure.is_some() {
                    suggestion::commands(current_document, anchor, suggestion)?;
                } else if let Some(format) = &suggestion.format {
                    if suggestion.original_text != suggestion.replacement
                        || !format.changes_anything()?
                    {
                        return Err(AppError::BadRequest(
                            "格式建议必须只更改选中文字的格式".into(),
                        ));
                    }
                    if !format.matches(current_document, anchor)? {
                        return Err(AppError::VersionConflict);
                    }
                } else {
                    suggestion::replacement_parts(&suggestion.replacement, anchor.ranges.len())?;
                    if suggestion.original_text == suggestion.replacement {
                        return Err(AppError::BadRequest("建议没有更改选中文字".into()));
                    }
                }
                if suggestion.original_text != selected {
                    return Err(AppError::BadRequest(
                        "suggestion originalText 与当前锚点文本不一致".into(),
                    ));
                }
            }
            context
        }
        (ArtifactPayload::Spreadsheet(model), ReviewAnchor::Spreadsheet(cell))
            if suggestion.is_none() =>
        {
            let range = cell
                .range(model)
                .ok_or_else(|| AppError::BadRequest("工作表、单元格地址或批注版本无效".into()))?;
            let policy = crate::spreadsheet_protection::restrictions(state, user, &meta).await?;
            if policy.private_range(&cell.sheet_id, range)
                || !policy.can_edit_range(&cell.sheet_id, range)
            {
                return Err(AppError::Forbidden);
            }
            Vec::new()
        }
        (ArtifactPayload::Presentation(_), ReviewAnchor::Slide(_))
        | (ArtifactPayload::Mindmap(_), ReviewAnchor::Topic(_))
            if suggestion.is_none() =>
        {
            if !SceneTargets::index(&artifact.payload).contains(&anchor) {
                return Err(AppError::BadRequest(
                    "评论所指的页面、对象或主题不存在，或锚点版本不受支持".into(),
                ));
            }
            Vec::new()
        }
        (ArtifactPayload::Whiteboard(board), ReviewAnchor::Whiteboard(point))
            if suggestion.is_none() =>
        {
            match (board.pdf_pages(), point.pdf.as_ref()) {
                (None, None) => (),
                (Some(pages), Some(pdf))
                    if pdf.valid(pages)
                        && point.x == pdf.rects[0][0]
                        && point.y == pdf.rects[0][1] => {}
                _ => return Err(AppError::BadRequest("PDF 批注范围无效".into())),
            }
            if point.version != 1
                || ![point.x, point.y]
                    .iter()
                    .all(|v| v.is_finite() && v.abs() <= 10_000_000.0)
            {
                return Err(AppError::BadRequest("白板评论坐标或版本无效".into()));
            }
            Vec::new()
        }
        _ => return Err(AppError::BadRequest("评论锚点与文件类型不符".into())),
    };
    let now = Utc::now();
    let accept_transaction_id = uuid::Uuid::new_v4().to_string();
    let anchor_json = serde_json::to_string(&anchor)
        .map_err(|error| AppError::Internal(format!("review anchor 序列化失败：{error}")))?;
    let suggestion_json = suggestion
        .as_ref()
        .map(serde_json::to_string)
        .transpose()
        .map_err(|error| AppError::Internal(format!("review suggestion 序列化失败：{error}")))?;
    let mentions_json = serde_json::to_string(&mentions)
        .map_err(|error| AppError::Internal(format!("review mentions 序列化失败：{error}")))?;
    let mut transaction = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    // Validation can overlap another save or a replay of this create. Compare
    // both identities under the writer lock before persisting the anchor.
    if let Some(existing) = sqlx::query("SELECT artifact_id, author_id, create_request_json FROM artifact_review_threads WHERE thread_id = ?")
        .bind(&thread_id).fetch_optional(&mut *transaction).await? {
        if existing.try_get::<String, _>("artifact_id")? == artifact_id
            && existing.try_get::<String, _>("author_id")? == user.id
            && existing.try_get::<Option<String>, _>("create_request_json")?.as_deref() == Some(request_json.as_str()) { return Ok(()); }
        return Err(AppError::BadRequest("review threadId 已用于不同的请求".into()));
    }
    let revision: Option<i64> = sqlx::query_scalar("SELECT version FROM artifacts WHERE id = ?")
        .bind(artifact_id)
        .fetch_optional(&mut *transaction)
        .await?;
    if revision != i64::try_from(anchor.revision()).ok() {
        return Err(AppError::VersionConflict);
    }
    sqlx::query(
        "INSERT INTO artifact_review_threads
         (thread_id, artifact_id, kind, state, author_id, anchor_json, anchor_context_json, create_request_json, base_revision, suggestion_json, accept_transaction_id, created_at, updated_at)
         VALUES (?, ?, ?, 'open', ?, ?, ?, ?, ?, ?, ?, ?, ?)",
    )
    .bind(&thread_id)
    .bind(artifact_id)
    .bind(kind.as_str())
    .bind(&user.id)
    .bind(anchor_json)
    .bind(serde_json::to_string(&context).map_err(|error| AppError::Internal(error.to_string()))?)
    .bind(request_json)
    .bind(artifact.revision as i64)
    .bind(suggestion_json)
    .bind(accept_transaction_id)
    .bind(now)
    .bind(now)
    .execute(&mut *transaction)
    .await
    .map_err(map_constraint)?;
    sqlx::query(
        "INSERT INTO artifact_review_messages
         (message_id, thread_id, author_id, body, mentions_json, created_at) VALUES (?, ?, ?, ?, ?, ?)",
    )
    .bind(message_id)
    .bind(thread_id)
    .bind(&user.id)
    .bind(body)
    .bind(mentions_json)
    .bind(now)
    .execute(&mut *transaction)
    .await
    .map_err(map_constraint)?;
    transaction.commit().await?;
    Ok(())
}

// Hold the same lock as spreadsheet edits and protection changes through the
// write. Document suggestion acceptance acquires its own lock in the kernel.
async fn require_comment(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<crate::db::ArtifactMeta, AppError> {
    let meta = authorize(state, user, id, Role::Viewer).await?;
    if !crate::artifact_security::can_comment(state, user, &meta).await? {
        return Err(AppError::Forbidden);
    }
    Ok(meta)
}

fn needs_target_check(kind: ArtifactKind) -> bool {
    matches!(
        kind,
        ArtifactKind::Spreadsheet | ArtifactKind::Presentation | ArtifactKind::Mindmap
    )
}

async fn check_thread_access<'a>(
    state: &'a AppState,
    user: &CurrentUser,
    id: &str,
    thread_id: &str,
    replying: bool,
) -> Result<(ArtifactKind, Option<crate::write_lock::WriteGuard<'a>>), AppError> {
    // Never hold this lock across suggestion acceptance: it executes its own transaction.
    if !replying {
        let meta = authorize(state, user, id, Role::Editor).await?;
        if !needs_target_check(meta.kind) {
            return Ok((meta.kind, None));
        }
    }
    let guard = state.write_lock.lock().await?;
    let meta = if replying {
        require_comment(state, user, id).await?
    } else {
        authorize(state, user, id, Role::Editor).await?
    };
    if !needs_target_check(meta.kind) {
        return Ok((meta.kind, Some(guard)));
    }
    let raw: String = sqlx::query_scalar(
        "SELECT anchor_json FROM artifact_review_threads WHERE artifact_id = ? AND thread_id = ?",
    )
    .bind(id)
    .bind(thread_id)
    .fetch_optional(&state.pool)
    .await?
    .ok_or_else(|| AppError::NotFound("批注不存在".into()))?;
    let (_, artifact) = load_canonical_artifact(state, user, id).await?;
    if meta.kind != ArtifactKind::Spreadsheet {
        let anchor: ReviewAnchor = decode_json(&raw, "scene anchor")?;
        if !SceneTargets::index(&artifact.payload).contains(&anchor) {
            return Err(AppError::VersionConflict);
        }
        return Ok((meta.kind, Some(guard)));
    }
    let cell: SpreadsheetReviewAnchor = decode_json(&raw, "cell anchor")?;
    let ArtifactPayload::Spreadsheet(model) = artifact.payload else {
        return Err(AppError::Forbidden);
    };
    let range = cell.range(&model).ok_or(AppError::VersionConflict)?;
    let policy = crate::spreadsheet_protection::restrictions(state, user, &meta).await?;
    if policy.private_range(&cell.sheet_id, range) || !policy.can_edit_range(&cell.sheet_id, range)
    {
        return Err(AppError::Forbidden);
    }
    Ok((meta.kind, Some(guard)))
}

pub async fn reply(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, thread_id)): Path<(String, String)>,
    Json(request): Json<CreateReviewMessageRequest>,
) -> Result<StatusCode, AppError> {
    let (kind, _guard) = check_thread_access(&state, &user, &id, &thread_id, true).await?;
    validate_identifier(&thread_id, "threadId")?;
    validate_identifier(&request.message_id, "messageId")?;
    validate_message(&request.body, &request.mentions)?;
    let mentions_json = serde_json::to_string(&request.mentions)
        .map_err(|error| AppError::Internal(format!("review mentions 序列化失败：{error}")))?;
    let now = Utc::now();
    let mut transaction = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let thread_state: Option<String> = sqlx::query_scalar(
        "SELECT state FROM artifact_review_threads WHERE artifact_id = ? AND thread_id = ?",
    )
    .bind(&id)
    .bind(&thread_id)
    .fetch_optional(&mut *transaction)
    .await?;
    if thread_state.is_none() {
        return Err(AppError::NotFound(format!(
            "Review thread {thread_id} 不存在"
        )));
    }
    let inserted = sqlx::query(
        "INSERT INTO artifact_review_messages
         (message_id, thread_id, author_id, body, mentions_json, created_at) VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT(message_id) DO NOTHING",
    )
    .bind(&request.message_id)
    .bind(&thread_id)
    .bind(&user.id)
    .bind(&request.body)
    .bind(&mentions_json)
    .bind(now)
    .execute(&mut *transaction)
    .await
    .map_err(map_constraint)?;
    if inserted.rows_affected() == 0 {
        let identical: bool = sqlx::query_scalar(
            "SELECT EXISTS(SELECT 1 FROM artifact_review_messages
             WHERE message_id = ? AND thread_id = ? AND author_id = ? AND body = ? AND mentions_json = ?)",
        )
        .bind(&request.message_id)
        .bind(&thread_id)
        .bind(&user.id)
        .bind(&request.body)
        .bind(&mentions_json)
        .fetch_one(&mut *transaction)
        .await?;
        if !identical {
            return Err(AppError::BadRequest("messageId 已用于不同的回复".into()));
        }
        return Ok(StatusCode::CREATED);
    }
    // A previously accepted retry above is valid even after resolution.
    if kind != ArtifactKind::Document && thread_state.as_deref() != Some("open") {
        return Err(AppError::VersionConflict);
    }
    sqlx::query("UPDATE artifact_review_threads SET updated_at = ? WHERE thread_id = ?")
        .bind(now)
        .bind(thread_id)
        .execute(&mut *transaction)
        .await?;
    transaction.commit().await?;
    Ok(StatusCode::CREATED)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DeletePdfReview {
    expected_state_version: u64,
    expected_messages: i64,
}

/// Only the author or file owner may remove a PDF note. Refuse a stale
/// confirmation if another reader added a reply or changed resolution state.
pub async fn delete_pdf_review(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, thread)): Path<(String, String)>,
    Json(request): Json<DeletePdfReview>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    let meta = require_comment(&state, &user, &id).await?;
    let row=sqlx::query("SELECT author_id,anchor_json FROM artifact_review_threads WHERE artifact_id=? AND thread_id=? AND kind='comment'")
        .bind(&id).bind(&thread).fetch_optional(&state.pool).await?
        .ok_or_else(||AppError::NotFound("批注不存在".into()))?;
    if meta.kind != ArtifactKind::Whiteboard
        || (meta.owner_id != user.id && row.try_get::<String, _>("author_id")? != user.id)
    {
        return Err(AppError::Forbidden);
    }
    let anchor: ReviewAnchor =
        decode_json(&row.try_get::<String, _>("anchor_json")?, "review anchor")?;
    if !matches!(
        anchor,
        ReviewAnchor::Whiteboard(WhiteboardReviewAnchor { pdf: Some(_), .. })
    ) {
        return Err(AppError::BadRequest("仅可移除 PDF 批注".into()));
    }
    let changed=sqlx::query("DELETE FROM artifact_review_threads WHERE artifact_id=? AND thread_id=? AND state_version=? AND (SELECT COUNT(*) FROM artifact_review_messages WHERE thread_id=?)=?")
      .bind(id).bind(&thread).bind(request.expected_state_version as i64).bind(&thread).bind(request.expected_messages)
      .execute(&state.pool).await?;
    if changed.rows_affected() != 1 {
        return Err(AppError::VersionConflict);
    }
    Ok(StatusCode::NO_CONTENT)
}

pub async fn update(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, thread_id)): Path<(String, String)>,
    Json(request): Json<UpdateReviewRequest>,
) -> Result<StatusCode, AppError> {
    let (_, _guard) = check_thread_access(&state, &user, &id, &thread_id, false).await?;
    let row = sqlx::query(
        "SELECT kind, state, state_version, base_revision, anchor_json, anchor_context_json, suggestion_json, accept_transaction_id
         FROM artifact_review_threads WHERE artifact_id = ? AND thread_id = ?",
    )
    .bind(&id)
    .bind(&thread_id)
    .fetch_optional(&state.pool)
    .await?;
    let row = row.ok_or_else(|| AppError::NotFound(format!("Review thread {thread_id} 不存在")))?;
    let kind: String = row.try_get("kind")?;
    let current_state: String = row.try_get("state")?;
    if current_state == request.state.as_str() {
        return Ok(StatusCode::NO_CONTENT);
    }
    let version: i64 = row.try_get("state_version")?;
    if request
        .expected_state_version
        .is_some_and(|expected| expected != version as u64)
    {
        return Err(AppError::VersionConflict);
    }
    let parsed_current_state = ReviewState::parse(&current_state)?;
    let valid = match ReviewKind::parse(&kind)? {
        ReviewKind::Comment => matches!(request.state, ReviewState::Open | ReviewState::Resolved),
        ReviewKind::Suggestion => {
            parsed_current_state == ReviewState::Open
                && matches!(request.state, ReviewState::Accepted | ReviewState::Rejected)
        }
    };
    if !valid {
        return Err(AppError::BadRequest(
            "review state 与 thread kind 不匹配".into(),
        ));
    }
    if request.state == ReviewState::Accepted {
        accept_suggestion(&state, &user, &id, &thread_id, &row).await?;
        return Ok(StatusCode::NO_CONTENT);
    }
    // Acceptance reauthorizes under the transaction lock. Other decisions
    // (including resolving/reopening comments) must do the same here.
    let _decision_guard = if _guard.is_none() {
        let guard = state.write_lock.lock().await?;
        authorize(&state, &user, &id, Role::Editor).await?;
        Some(guard)
    } else {
        None
    };
    if request.state == ReviewState::Rejected {
        use crate::document_protection::{read, Mode};
        if matches!(
            read(&state, &id).await?.mode,
            Mode::CommentsOnly | Mode::SuggestionsOnly
        ) {
            return Err(AppError::Forbidden);
        }
    }
    let changed = sqlx::query(
        "UPDATE artifact_review_threads SET state = ?, updated_at = ?, state_version = state_version + 1 WHERE artifact_id = ? AND thread_id = ? AND state_version = ?",
    )
    .bind(request.state.as_str())
    .bind(Utc::now())
    .bind(id)
    .bind(thread_id)
    .bind(version)
    .execute(&state.pool)
    .await?;
    if changed.rows_affected() == 0 {
        return Err(AppError::VersionConflict);
    }
    Ok(StatusCode::NO_CONTENT)
}

async fn accept_suggestion(
    state: &AppState,
    user: &CurrentUser,
    artifact_id: &str,
    thread_id: &str,
    row: &sqlx::sqlite::SqliteRow,
) -> Result<(), AppError> {
    let anchor: DocumentReviewAnchor =
        decode_json(&row.try_get::<String, _>("anchor_json")?, "review anchor")?;
    let suggestion: DocumentSuggestion = decode_json(
        &row.try_get::<Option<String>, _>("suggestion_json")?
            .ok_or_else(|| AppError::Internal("Suggestion thread 缺少 suggestion".into()))?,
        "review suggestion",
    )?;
    let transaction_id: String = row.try_get("accept_transaction_id")?;
    let (_, artifact) = load_document(state, user, artifact_id).await?;
    let model = document(&artifact.payload)?;
    // Text equality cannot prove that a section, bookmark, child, or list
    // was not added to a paragraph the user previously agreed to remove.
    if suggestion.structure.is_some()
        && row.try_get::<i64, _>("base_revision")? as u64 != artifact.revision
    {
        return Err(AppError::VersionConflict);
    }
    let context: Option<Vec<String>> = row
        .try_get::<Option<String>, _>("anchor_context_json")?
        .as_deref()
        .map(|value| decode_json(value, "review anchor context"))
        .transpose()?;
    let (status, quote) = anchor_status(model, &anchor, context.as_deref(), artifact.revision);
    if status != ReviewAnchorState::Current || quote != suggestion.original_text {
        return Err(AppError::VersionConflict);
    }
    let mut commands = Vec::new();
    for (index, command) in suggestion::commands(model, &anchor, &suggestion)?
        .into_iter()
        .enumerate()
    {
        let payload =
            serde_json::to_value(command).map_err(|e| AppError::Internal(e.to_string()))?;
        let kind = payload["type"]
            .as_str()
            .ok_or_else(|| AppError::Internal("建议缺少命令类型".into()))?;
        commands.push(serde_json::json!({"commandId": format!("{transaction_id}-{index}"), "typeId": format!("document.{kind}"), "payload": payload}));
    }
    let body = serde_json::json!({
        "protocolVersion": oo_protocol::CURRENT_PROTOCOL_VERSION,
        "transactionId": transaction_id,
        "intentId": format!("accept-{thread_id}"),
        "artifactId": artifact_id,
        "actorId": user.id,
        "baseRevision": artifact.revision,
        "origin": "local",
        "commands": commands
    })
    .to_string();
    let mut headers = HeaderMap::new();
    headers.insert(
        axum::http::header::IF_MATCH,
        HeaderValue::from_str(&format!("\"{}\"", artifact.revision))
            .map_err(|error| AppError::Internal(format!("review revision header 无效：{error}")))?,
    );
    headers.insert(
        "x-transaction-id",
        HeaderValue::from_str(&transaction_id)
            .map_err(|error| AppError::Internal(format!("review transaction id 无效：{error}")))?,
    );
    let _commit = crate::document_support::commit_document_commands(
        state.clone(),
        user.clone(),
        artifact_id.to_string(),
        crate::transaction_kernel::prepare(&headers, artifact_id, &body)?,
        Some(Acceptance {
            thread_id,
            before: model,
            anchor: &anchor,
            suggestion: &suggestion,
        }),
    )
    .await?;
    Ok(())
}

async fn load_document(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<(crate::db::ArtifactMeta, oo_schema::ArtifactEnvelope), AppError> {
    let loaded = load_artifact(state, user, id).await?;
    if loaded.0.kind != ArtifactKind::Document {
        return Err(AppError::UnsupportedArtifact(loaded.0.kind));
    }
    Ok(loaded)
}

fn document(payload: &ArtifactPayload) -> Result<&DocumentModel, AppError> {
    match payload {
        ArtifactPayload::Document(document) => Ok(document),
        _ => Err(AppError::Internal(
            "Document 元数据与 payload 不一致".into(),
        )),
    }
}

#[cfg(test)]
fn resolve_anchor(
    document: &DocumentModel,
    anchor: &DocumentReviewAnchor,
) -> Result<String, AppError> {
    let contexts = anchor_context(document, anchor)?;
    Ok(quoted_text(anchor, &contexts))
}

fn quoted_text(anchor: &DocumentReviewAnchor, context: &[String]) -> String {
    anchor
        .ranges
        .iter()
        .zip(context)
        .map(|(range, text)| {
            text.chars()
                .skip(range.start)
                .take(range.end - range.start)
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n")
}

/// Original complete text prevents an equal-length edit from silently moving
/// the highlight to unrelated characters. Unrelated blocks may change freely.
fn anchor_status(
    document: &DocumentModel,
    anchor: &DocumentReviewAnchor,
    context: Option<&[String]>,
    revision: u64,
) -> (ReviewAnchorState, String) {
    let quoted = context
        .map(|texts| quoted_text(anchor, texts))
        .unwrap_or_default();
    let current = match anchor_context(document, anchor) {
        Ok(current) => current,
        Err(_) => return (ReviewAnchorState::Detached, quoted),
    };
    let verified = match context {
        Some(original) => original == current,
        // Migration retained old comments without inventing original text.
        // Their coordinates are safe only on their exact recorded revision.
        None => anchor.revision == revision,
    };
    if verified {
        (ReviewAnchorState::Current, quoted_text(anchor, &current))
    } else {
        (ReviewAnchorState::Stale, quoted)
    }
}

fn anchor_context<'a>(
    document: &'a DocumentModel,
    anchor: &DocumentReviewAnchor,
) -> Result<Vec<String>, AppError> {
    if anchor.version != 2 || anchor.ranges.is_empty() || anchor.ranges.len() > MAX_ANCHOR_RANGES {
        return Err(AppError::BadRequest(
            "Document 批注锚点版本或范围数量无效".into(),
        ));
    }
    if let [range] = anchor.ranges.as_slice() {
        let text = &range_text(document, range)?.text;
        if range.start > range.end || range.end > text.chars().count() {
            return Err(AppError::BadRequest("Document 文本锚点越界".into()));
        }
        return Ok(vec![text.clone()]);
    }

    // Walk visible text in document order. Keep an index only for the requested
    // targets. Objects count as a gap between text selections.
    let targets: HashMap<_, _> = anchor
        .ranges
        .iter()
        .enumerate()
        .map(|(index, range)| {
            (
                (
                    range.block_id.as_str(),
                    range.row_id.as_deref(),
                    range.cell_id.as_deref(),
                ),
                index,
            )
        })
        .collect();
    if targets.len() != anchor.ranges.len() {
        return Err(AppError::BadRequest("批注包含重复目标".into()));
    }
    let blocks: HashMap<_, _> = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect();
    let mut matches = vec![None; targets.len()];
    let mut position = 0usize;
    let mut visit =
        |block_id: &str, row: Option<&str>, cell: Option<&str>, text: Option<&'a RichText>| {
            if let Some(index) = targets.get(&(block_id, row, cell)) {
                matches[*index] = text.map(|text| (position, text.text.as_str()));
            }
            position += 1;
        };
    let mut pending: Vec<_> = document.root.iter().rev().collect();
    while let Some(id) = pending.pop() {
        let block = blocks
            .get(id.as_str())
            .ok_or_else(|| AppError::BadRequest("批注文档结构无效".into()))?;
        if let BlockData::Table(table) = &block.data {
            let grid = oo_document::TableGridProjection::new(table);
            for row in &table.rows {
                for (cell, column) in row.cells.iter().zip(&table.columns) {
                    if grid
                        .merged_range_for_cell(&row.id, &column.id)
                        .ok()
                        .flatten()
                        .is_some_and(|merge| {
                            merge.start_row_id != row.id || merge.start_column_id != column.id
                        })
                    {
                        continue;
                    }
                    visit(id, Some(&row.id), Some(&cell.id), Some(&cell.content));
                }
            }
        } else if block.content.is_some() || block.children.is_empty() {
            visit(id, None, None, block.content.as_ref());
        }
        pending.extend(block.children.iter().rev());
    }

    let mut result = Vec::with_capacity(anchor.ranges.len());
    let mut previous = None;
    let mut contiguous = true;
    let mut complete_cells = true;
    let mut bytes = 0usize;
    for (index, (range, found)) in anchor.ranges.iter().zip(matches).enumerate() {
        validate_identifier(&range.block_id, "blockId")?;
        if let (Some(row), Some(cell)) = (&range.row_id, &range.cell_id) {
            validate_identifier(row, "rowId")?;
            validate_identifier(cell, "cellId")?;
        }
        let (position, text) =
            found.ok_or_else(|| AppError::BadRequest("批注目标已失效".into()))?;
        let length = text.chars().count();
        if previous.is_some_and(|prior| prior >= position)
            || range.start > range.end
            || range.end > length
            || (index > 0 && range.start != 0)
            || (index + 1 < anchor.ranges.len() && range.end != length)
        {
            return Err(AppError::BadRequest("批注范围无效或顺序已改变".into()));
        }
        contiguous &= previous.is_none_or(|prior| prior + 1 == position);
        complete_cells &= range.cell_id.is_some()
            && range.block_id == anchor.ranges[0].block_id
            && range.start == 0
            && range.end == length;
        previous = Some(position);
        bytes += text.len();
        if bytes > MAX_ANCHOR_CONTEXT_BYTES {
            return Err(AppError::BadRequest("批注范围过大，请缩小选区".into()));
        }
        result.push(text.to_owned());
    }
    if !contiguous && !complete_cells {
        return Err(AppError::BadRequest(
            "跨段批注需要连续文字或同表完整单元格".into(),
        ));
    }
    Ok(result)
}

fn range_text<'a>(
    document: &'a DocumentModel,
    range: &DocumentReviewRange,
) -> Result<&'a RichText, AppError> {
    validate_identifier(&range.block_id, "blockId")?;
    let block = document
        .blocks
        .iter()
        .find(|block| block.id == range.block_id)
        .ok_or_else(|| AppError::BadRequest("Document 文本锚点已失效".into()))?;
    match (&range.row_id, &range.cell_id) {
        (None, None) => block
            .content
            .as_ref()
            .ok_or_else(|| AppError::BadRequest("目标 block 没有文本内容".into())),
        (Some(row_id), Some(cell_id)) => {
            validate_identifier(row_id, "rowId")?;
            validate_identifier(cell_id, "cellId")?;
            match &block.data {
                BlockData::Table(table) => {
                    let grid = oo_document::TableGridProjection::new(table);
                    let target = grid.cell_index(row_id, cell_id).map_err(|_| {
                        AppError::BadRequest("Document table cell 锚点已失效".into())
                    })?;
                    let column = &table.columns[target.column].id;
                    if grid
                        .merged_range_for_cell(row_id, column)
                        .ok()
                        .flatten()
                        .is_some_and(|merge| {
                            merge.start_row_id != *row_id || merge.start_column_id != *column
                        })
                    {
                        return Err(AppError::BadRequest("单元格已被合并".into()));
                    }
                    Ok(&table.rows[target.row].cells[target.column].content)
                }
                _ => Err(AppError::BadRequest("目标 block 不是表格".into())),
            }
        }
        _ => Err(AppError::BadRequest("rowId 与 cellId 必须同时提供".into())),
    }
}

fn validate_identifier(value: &str, field: &str) -> Result<(), AppError> {
    if value.is_empty()
        || value.len() > MAX_IDENTIFIER_BYTES
        || !value
            .bytes()
            .all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'-' | b'_' | b'.'))
    {
        return Err(AppError::BadRequest(format!("review {field} 非法")));
    }
    Ok(())
}

fn validate_message(body: &str, mentions: &[String]) -> Result<(), AppError> {
    if body.trim().is_empty() || body.len() > MAX_BODY_BYTES {
        return Err(AppError::BadRequest(
            "review body 不能为空或超过限制".into(),
        ));
    }
    if mentions.len() > MAX_MENTIONS
        || mentions
            .iter()
            .any(|mention| validate_identifier(mention, "mention").is_err())
        || mentions.iter().collect::<HashSet<_>>().len() != mentions.len()
    {
        return Err(AppError::BadRequest("review mentions 非法或重复".into()));
    }
    Ok(())
}

fn decode_json<T: serde::de::DeserializeOwned>(value: &str, label: &str) -> Result<T, AppError> {
    serde_json::from_str(value)
        .map_err(|error| AppError::Internal(format!("数据库 {label} JSON 无效：{error}")))
}

fn map_constraint(error: sqlx::Error) -> AppError {
    if matches!(&error, sqlx::Error::Database(database) if database.is_unique_violation()) {
        AppError::BadRequest("review threadId 或 messageId 已存在".into())
    } else {
        AppError::Database(error)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn stable_anchor_resolves_unicode_scalar_range() {
        let document = DocumentModel::empty();
        let mut document = document;
        document.blocks[0].content.as_mut().unwrap().text = "A中🙂Z".into();
        let anchor = DocumentReviewAnchor {
            version: 2,
            revision: 0,
            ranges: vec![DocumentReviewRange {
                block_id: "block-1".into(),
                row_id: None,
                cell_id: None,
                start: 1,
                end: 3,
            }],
        };
        assert_eq!(resolve_anchor(&document, &anchor).unwrap(), "中🙂");
    }

    #[test]
    fn deleted_entity_detaches_anchor() {
        let document = DocumentModel::empty();
        let anchor = DocumentReviewAnchor {
            version: 2,
            revision: 0,
            ranges: vec![DocumentReviewRange {
                block_id: "gone".into(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 0,
            }],
        };
        assert!(resolve_anchor(&document, &anchor).is_err());
    }

    #[test]
    fn moving_stable_entity_does_not_detach_anchor() {
        let mut document = DocumentModel::empty();
        document.blocks[0].content.as_mut().unwrap().text = "kept".into();
        document.root.reverse();
        let anchor = DocumentReviewAnchor {
            version: 2,
            revision: 0,
            ranges: vec![DocumentReviewRange {
                block_id: "block-1".into(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 4,
            }],
        };
        assert_eq!(resolve_anchor(&document, &anchor).unwrap(), "kept");
    }
    fn multi_paragraph() -> (DocumentModel, DocumentReviewAnchor) {
        let mut document = DocumentModel::empty();
        let first = document.blocks[0].clone();
        for (id, text) in [("empty", ""), ("last", "尾文字"), ("unrelated", "other")] {
            let mut block = first.clone();
            block.id = id.into();
            block.content.as_mut().unwrap().text = text.into();
            document.root.push(block.id.clone());
            document.blocks.push(block);
        }
        document.blocks[0].content.as_mut().unwrap().text = "A中🙂Z".into();
        let anchor = DocumentReviewAnchor {
            version: 2,
            revision: 1,
            ranges: vec![
                DocumentReviewRange {
                    block_id: "block-1".into(),
                    row_id: None,
                    cell_id: None,
                    start: 1,
                    end: 4,
                },
                DocumentReviewRange {
                    block_id: "empty".into(),
                    row_id: None,
                    cell_id: None,
                    start: 0,
                    end: 0,
                },
                DocumentReviewRange {
                    block_id: "last".into(),
                    row_id: None,
                    cell_id: None,
                    start: 0,
                    end: 2,
                },
            ],
        };
        (document, anchor)
    }

    #[test]
    fn cross_paragraph_anchor_includes_empty_paragraph_and_unicode() {
        let (document, anchor) = multi_paragraph();
        assert_eq!(resolve_anchor(&document, &anchor).unwrap(), "中🙂Z\n\n尾文");
        let mut skipped = anchor.clone();
        skipped.ranges.remove(1);
        assert!(resolve_anchor(&document, &skipped).is_err());
        let mut partial = anchor.clone();
        partial.ranges[0].end = 3;
        assert!(resolve_anchor(&document, &partial).is_err());
        let mut reversed = anchor.clone();
        reversed.ranges.reverse();
        assert!(resolve_anchor(&document, &reversed).is_err());
        let mut mixed = anchor.clone();
        mixed.ranges[1].row_id = Some("row".into());
        mixed.ranges[1].cell_id = Some("cell".into());
        assert!(resolve_anchor(&document, &mixed).is_err());
    }

    #[test]
    fn original_context_never_retargets_same_length_changed_text() {
        let (mut document, anchor) = multi_paragraph();
        let context = anchor_context(&document, &anchor).unwrap();
        document.blocks[3].content.as_mut().unwrap().text = "unrelated changed".into();
        assert_eq!(
            anchor_status(&document, &anchor, Some(&context), 2).0,
            ReviewAnchorState::Current
        );
        document.blocks[0].content.as_mut().unwrap().text = "A另🙂Z".into();
        assert_eq!(
            anchor_status(&document, &anchor, Some(&context), 3),
            (ReviewAnchorState::Stale, "中🙂Z\n\n尾文".into())
        );
        document.root.swap(0, 2);
        assert_eq!(
            anchor_status(&document, &anchor, Some(&context), 4).0,
            ReviewAnchorState::Detached
        );
    }

    #[test]
    fn mixed_cell_quotes_and_suggestions_preserve_notes_and_reject_hidden_cells() {
        use oo_document::DocumentCommand;
        let (mut model, mut anchor) = multi_paragraph();
        let table = serde_json::from_value(serde_json::json!({
            "columns":[{"id":"left"},{"id":"right"}],
            "rows":[{"id":"row","cells":[{"id":"a","content":{"text":"中🙂","runs":[]}},{"id":"b","content":{"text":"尾","runs":[]}}]}],
            "mergedRanges":[]
        })).unwrap();
        model.blocks[1].kind = oo_schema::DocumentBlockKind::Table;
        model.blocks[1].content = None;
        model.blocks[1].data = BlockData::Table(table);
        let cell = DocumentReviewRange {
            block_id: "empty".into(),
            row_id: Some("row".into()),
            cell_id: Some("a".into()),
            start: 0,
            end: 1,
        };
        anchor.ranges = vec![anchor.ranges[0].clone(), cell.clone()];
        assert_eq!(resolve_anchor(&model, &anchor).unwrap(), "中🙂Z\n中");
        model.page_semantics.footnotes.push(
            serde_json::from_value(serde_json::json!({
                "id":"n", "anchor":{"blockId":"empty","rowId":"row","cellId":"a","start":1,"end":2},
                "content":[{"text":"注","runs":[]}]
            }))
            .unwrap(),
        );
        let commands = suggestion::commands(
            &model,
            &anchor,
            &DocumentSuggestion {
                original_text: "中🙂Z\n中".into(),
                replacement: "新\n第一".into(),
                structure: None,
                format: None,
            },
        )
        .unwrap();
        assert!(
            matches!(&commands[0],DocumentCommand::ReplaceBlockText{content,..} if content.text == "A新")
        );
        assert!(
            matches!(&commands[1],DocumentCommand::ReplaceTableCellText{content,..} if content.text == "第一🙂")
        );
        assert!(
            matches!(&commands[2],DocumentCommand::UpsertNote{note,..} if note.anchor.start==2 && note.anchor.end==3)
        );
        let mut format: DocumentSuggestion = serde_json::from_value(serde_json::json!({
            "originalText":"中🙂Z\n中", "replacement":"中🙂Z\n中",
            "format":{"attribute":"bold","enabled":true,"original":"0000"}
        }))
        .unwrap();
        let commands = suggestion::commands(&model, &anchor, &format).unwrap();
        assert_eq!(commands.len(), 2);
        assert!(
            matches!(&commands[0], DocumentCommand::PatchInlineRange{range,patch,..} if range.start==1 && range.end==4 && patch.bold==Some(Some(true)))
        );
        assert!(
            matches!(&commands[1], DocumentCommand::PatchTableCellInlineRange{cell_id,range,..} if cell_id=="a" && range.end==1)
        );
        format.format = Some(
            serde_json::from_value(
                serde_json::json!({"attribute":"bold","enabled":true,"original":"0100"}),
            )
            .unwrap(),
        );
        assert!(matches!(
            suggestion::commands(&model, &anchor, &format),
            Err(AppError::VersionConflict)
        ));
        if let BlockData::Table(table) = &mut model.blocks[1].data {
            table.merged_ranges.push(serde_json::from_value(serde_json::json!({"startRowId":"row","endRowId":"row","startColumnId":"left","endColumnId":"right"})).unwrap());
        }
        anchor.ranges = vec![DocumentReviewRange {
            cell_id: Some("b".into()),
            ..cell
        }];
        assert!(resolve_anchor(&model, &anchor).is_err());
    }

    #[tokio::test]
    async fn review_v2_database_migration_preserves_single_block_comments() {
        use sqlx::Connection;
        let mut connection = sqlx::SqliteConnection::connect("sqlite::memory:")
            .await
            .unwrap();
        sqlx::raw_sql("CREATE TABLE artifact_review_threads (thread_id TEXT, anchor_json TEXT); INSERT INTO artifact_review_threads VALUES ('old', '{\"blockId\":\"block-1\",\"rowId\":null,\"cellId\":null,\"start\":1,\"end\":3,\"revision\":4}');").execute(&mut connection).await.unwrap();
        sqlx::raw_sql(include_str!(
            "../migrations/0015_document_review_ranges.sql"
        ))
        .execute(&mut connection)
        .await
        .unwrap();
        let value: String = sqlx::query_scalar(
            "SELECT anchor_json FROM artifact_review_threads WHERE thread_id = 'old'",
        )
        .fetch_one(&mut connection)
        .await
        .unwrap();
        let anchor: DocumentReviewAnchor = serde_json::from_str(&value).unwrap();
        assert_eq!(anchor.version, 2);
        assert_eq!(anchor.revision, 4);
        assert_eq!(anchor.ranges.len(), 1);
        assert_eq!(anchor.ranges[0].block_id, "block-1");
        assert_eq!(anchor.ranges[0].start, 1);
        let mut document = DocumentModel::empty();
        document.blocks[0].content.as_mut().unwrap().text = "A中🙂Z".into();
        assert_eq!(
            anchor_status(&document, &anchor, None, 4).0,
            ReviewAnchorState::Current
        );
        assert_eq!(
            anchor_status(&document, &anchor, None, 5).0,
            ReviewAnchorState::Stale
        );
        assert!(serde_json::from_str::<DocumentReviewAnchor>(
            r#"{"blockId":"block-1","start":1,"end":3,"revision":4}"#
        )
        .is_err());
    }
}
