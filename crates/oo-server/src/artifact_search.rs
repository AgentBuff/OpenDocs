//! Read-only search of the current, authorized Artifact projection.
use crate::{artifact_routes::load_artifact, auth::CurrentUser, db, error::AppError, AppState};
use axum::{
    http::header,
    response::{IntoResponse, Response},
    Json,
};
use oo_schema::{presentation_v5::SceneNodeKind, ArtifactKind, ArtifactPayload, BlockData};
use serde::{Deserialize, Serialize};
use std::{collections::VecDeque, sync::Arc};
use tokio::sync::Mutex;

#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactListQuery {
    pub(crate) scope: Option<String>,
    #[serde(default)]
    q: String,
    #[serde(default)]
    field: Field,
    #[serde(default)]
    access: Access,
    owner_id: Option<String>,
    template_id: Option<String>,
    origin: Option<Origin>,
    kind: Option<ArtifactKind>,
    modified_from: Option<i64>,
    modified_before: Option<i64>,
    #[serde(default)]
    offset: usize,
    limit: Option<usize>,
}

#[derive(Default, Deserialize, PartialEq)]
#[serde(rename_all = "lowercase")]
enum Field {
    #[default]
    All,
    Title,
    Body,
}
#[derive(Default, Deserialize, PartialEq)]
#[serde(rename_all = "lowercase")]
enum Access {
    #[default]
    Owned,
    Shared,
    All,
}
#[derive(Deserialize, Serialize, Copy, Clone, PartialEq)]
#[serde(rename_all = "lowercase")]
enum Origin {
    Imported,
    Native,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Match {
    id: String,
    title: String,
    owner_id: String,
    kind: ArtifactKind,
    updated_at: chrono::DateTime<chrono::Utc>,
    role: String,
    origin: Option<Origin>,
    snippet: Option<String>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Page {
    matches: Vec<Match>,
    next_offset: Option<usize>,
}

// Per-router, bounded and disposable. A revision is immutable, but ACLs and
// protected ranges can change without a revision. Never reuse an owner's text
// for another user or cache the projections of shared files.
#[derive(Clone, Default)]
pub struct SearchIndex(Arc<Mutex<VecDeque<Entry>>>);
struct Entry {
    id: String,
    version: i64,
    text: Arc<Text>,
}
struct Text {
    original: String,
    folded: String,
}
impl Text {
    fn size(&self) -> usize {
        self.original.capacity() + self.folded.capacity()
    }

    fn excerpt(&self, offset: usize) -> String {
        // Lowercasing can change UTF-8 byte counts (e.g. İ), so translate
        // the offset instead of slicing the original at a folded byte index.
        let mut bytes = 0;
        let mut line_start = 0;
        let mut column = 0usize;
        for (index, c) in self.original.char_indices() {
            bytes += c.to_lowercase().map(char::len_utf8).sum::<usize>();
            if bytes > offset {
                break;
            }
            if matches!(c, '\n' | '\r' | '\t') {
                line_start = index + c.len_utf8();
                column = 0;
            } else {
                column += 1;
            }
        }
        let start = column.saturating_sub(26);
        let mut chars = self.original[line_start..]
            .chars()
            .take_while(|c| !matches!(c, '\n' | '\r' | '\t'))
            .skip(start);
        let piece: String = chars.by_ref().take(128).collect();
        let mut out = piece.split_whitespace().collect::<Vec<_>>().join(" ");
        if start > 0 {
            out.insert(0, '…');
        }
        if chars.next().is_some() {
            out.push('…');
        }
        out
    }
}

impl SearchIndex {
    async fn text(
        &self,
        state: &AppState,
        user: &CurrentUser,
        meta: &db::ArtifactMeta,
    ) -> Result<Arc<Text>, AppError> {
        let owned = meta.owner_id == user.id;
        if owned {
            let mut entries = self.0.lock().await;
            if let Some(pos) = entries
                .iter()
                .position(|e| e.id == meta.id && e.version == meta.version)
            {
                let entry = entries.remove(pos).expect("position found while locked");
                let text = entry.text.clone();
                entries.push_front(entry);
                return Ok(text);
            }
        }
        let (head, artifact) = load_artifact(state, user, &meta.id).await?;
        if head.version != meta.version {
            return Err(AppError::VersionConflict);
        }
        let text = tokio::task::spawn_blocking(move || {
            let original = extract(&artifact.payload);
            let folded = original.to_lowercase();
            Arc::new(Text { original, folded })
        })
        .await
        .map_err(|_| AppError::Internal("无法读取搜索文本".into()))?;
        const MAX_BYTES: usize = 32 * 1024 * 1024;
        if owned && text.size() <= MAX_BYTES {
            let mut entries = self.0.lock().await;
            entries.retain(|entry| entry.id != meta.id);
            let mut bytes = text.size() + entries.iter().map(|e| e.text.size()).sum::<usize>();
            while entries.len() >= 1024 || bytes > MAX_BYTES {
                if let Some(last) = entries.pop_back() {
                    bytes -= last.text.size();
                } else {
                    break;
                }
            }
            entries.push_front(Entry {
                id: meta.id.clone(),
                version: meta.version,
                text: text.clone(),
            });
        }
        Ok(text)
    }
}

// Only user-facing fields. Raw extension payloads, asset keys, URLs, comments,
// revisions, and presentation/style metadata are deliberately excluded.
fn extract(payload: &ArtifactPayload) -> String {
    let mut fields = Vec::new();
    let mut derived = Vec::new();
    match payload {
        ArtifactPayload::Document(doc) => {
            let mut body = doc.plain_text();
            for block in &doc.blocks {
                if let BlockData::Image(image) = &block.data {
                    for value in [&image.alt, &image.caption] {
                        body.push('\n');
                        body.push_str(value);
                    }
                }
            }
            return body;
        }
        ArtifactPayload::Spreadsheet(book) => {
            use oo_spreadsheet::{calculate_targets_with_errors, CalculatedValue, CellAddress};
            let mut formulas = Vec::new();
            for sheet in &book.sheets {
                fields.push(sheet.name.as_str());
                for cell in &sheet.cells {
                    if let Some(formula) = &cell.formula {
                        fields.push(formula);
                        formulas.push(CellAddress {
                            sheet_id: sheet.id.clone(),
                            row: cell.row,
                            column: cell.column,
                        });
                        continue;
                    }
                    match &cell.value {
                        Some(serde_json::Value::String(s)) => fields.push(s),
                        Some(v @ (serde_json::Value::Bool(_) | serde_json::Value::Number(_))) => {
                            derived.push(v.to_string())
                        }
                        _ => {}
                    }
                }
            }
            // Recalculate only formula targets from the already masked projection.
            // A stored XLSX formula cache can still contain a now-hidden source.
            if !formulas.is_empty() {
                if let Ok(result) = calculate_targets_with_errors(book, &formulas) {
                    for target in formulas {
                        match result.value(&target) {
                            Some(CalculatedValue::Text(text)) => derived.push(text.clone()),
                            Some(CalculatedValue::Number(n)) => derived.push(n.to_string()),
                            Some(CalculatedValue::Bool(b)) => derived.push(b.to_string()),
                            _ => {}
                        }
                    }
                }
            }
        }
        ArtifactPayload::Presentation(deck) => {
            for slide in &deck.slides {
                fields.push(&slide.name);
                fields.extend(slide.notes.as_deref());
                for node in &slide.nodes {
                    fields.extend(node.alt_text.as_deref());
                    match &node.kind {
                        SceneNodeKind::Text(node) => fields.push(&node.frame.body.text),
                        SceneNodeKind::Table(node) => {
                            fields.extend(node.cells.iter().map(|cell| cell.content.text.as_str()))
                        }
                        SceneNodeKind::Chart(node) => {
                            fields.extend(node.spec.title.as_deref());
                            fields.extend(node.spec.categories.iter().map(String::as_str));
                            fields.extend(node.spec.series.iter().map(|s| s.name.as_str()));
                        }
                        _ => {}
                    }
                }
            }
        }
        ArtifactPayload::Mindmap(map) => {
            for node in &map.nodes {
                for rich in [&node.content, &node.supplement.note].into_iter().flatten() {
                    fields.push(&rich.text);
                }
            }
            fields.extend(
                map.edges
                    .iter()
                    .filter_map(|e| e.label.as_ref().map(|s| s.text.as_str())),
            );
            fields.extend(
                map.boundaries
                    .iter()
                    .filter_map(|b| b.label.as_ref().map(|s| s.text.as_str())),
            );
            fields.extend(map.summaries.iter().map(|s| s.content.text.as_str()));
            fields.extend(map.formulas.iter().map(|f| f.source.as_str()));
        }
        ArtifactPayload::Whiteboard(board) => {
            for element in &board.elements {
                for field in ["text", "title", "fileName", "emoji", "alt", "label"] {
                    if let Some(value) = element.attrs.get(field).and_then(|v| v.as_str()) {
                        fields.push(value);
                    }
                }
            }
        }
    }
    fields.extend(derived.iter().map(String::as_str));
    fields.join("\n")
}

pub(crate) fn valid_template_id(id: &str) -> bool {
    (1..=64).contains(&id.len())
        && id
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b == b'-' || b == b'_')
}

pub(crate) async fn search(
    state: &AppState,
    user: &CurrentUser,
    query: ArtifactListQuery,
    index: &SearchIndex,
) -> Result<Response, AppError> {
    let limit = query.limit.unwrap_or(30);
    if !(1..=100).contains(&limit)
        || query
            .template_id
            .as_deref()
            .is_some_and(|id| !valid_template_id(id))
        || query.q.chars().count() > 256
        || query.q.split_whitespace().count() > 16
        || query.owner_id.as_ref().is_some_and(|id| id.len() > 256)
        || matches!((query.modified_from, query.modified_before), (Some(from), Some(before)) if from >= before)
    {
        return Err(AppError::BadRequest(
            "请检查时间范围、分页或关键词（最多 256 字、16 个词）".into(),
        ));
    }
    let folded = query.q.to_lowercase();
    let terms: Vec<_> = folded.split_whitespace().collect();
    let mut matches = Vec::new();
    let mut skipped = 0;
    let mut next_offset = None;
    for db::SearchCandidate {
        viewer_copy,
        meta,
        role,
        source_bytes,
        template_id,
    } in db::search_candidates(&state.pool, &user.tenant_id, &user.id).await?
    {
        let origin = source_bytes.map(|size| {
            if size > 0 {
                Origin::Imported
            } else {
                Origin::Native
            }
        });
        let owned = meta.owner_id == user.id;
        let updated = meta.updated_at.timestamp_millis();
        if (query.access == Access::Owned && !owned)
            || (query.access == Access::Shared && owned)
            || query
                .template_id
                .as_ref()
                .is_some_and(|id| Some(id) != template_id.as_ref())
            || query.kind.is_some_and(|kind| kind != meta.kind)
            || query.origin.is_some_and(|filter| Some(filter) != origin)
            || query
                .owner_id
                .as_deref()
                .is_some_and(|id| id.trim() != meta.owner_id)
            || query.modified_from.is_some_and(|from| updated < from)
            || query
                .modified_before
                .is_some_and(|before| updated >= before)
        {
            continue;
        }
        let title = meta.title.to_lowercase();
        let missing: Vec<_> = terms
            .iter()
            .copied()
            .filter(|term| query.field == Field::Body || !title.contains(term))
            .collect();
        let mut snippet = None;
        if !missing.is_empty() {
            if query.field == Field::Title || (role == "viewer" && !viewer_copy) {
                continue;
            }
            let body = match index.text(state, user, &meta).await {
                Ok(text) => text,
                Err(AppError::Forbidden | AppError::NotFound(_)) => continue,
                Err(error) => return Err(error),
            };
            let Some(offset) = body.folded.find(missing[0]) else {
                continue;
            };
            if !missing
                .iter()
                .skip(1)
                .all(|term| body.folded.contains(term))
            {
                continue;
            }
            if skipped >= query.offset && matches.len() < limit {
                snippet = Some(body.excerpt(offset));
            }
        }
        if skipped < query.offset {
            skipped += 1;
            continue;
        }
        if matches.len() == limit {
            next_offset = Some(skipped + limit);
            break;
        }
        matches.push(Match {
            id: meta.id,
            title: meta.title,
            owner_id: meta.owner_id,
            kind: meta.kind,
            updated_at: meta.updated_at,
            role,
            origin,
            snippet,
        });
    }
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(Page {
            matches,
            next_offset,
        }),
    )
        .into_response())
}
