//! Studio supplies only the new text. Office fixes the target at handoff and
//! rechecks it against the canonical snapshot at preview and again at commit.
use super::*;
use oo_document::{
    search::{DocumentSearchOptions, DocumentTextTarget},
    DocumentCommand, TextRange,
};
use oo_presentation::PresentationCommand;
use oo_whiteboard::WhiteboardCommand;

#[derive(Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub(crate) enum Change {
    Replacement(String),
    Notes(String),
    Text(String),
}

#[derive(Clone, Serialize, Deserialize)]
pub(super) enum Selection {
    Passage {
        block: String,
        index: usize,
        range: TextRange,
        quote: String,
    },
    Notes {
        slide: String,
        index: usize,
    },
    Board(String),
}

fn invalid() -> AppError {
    AppError::BadRequest("请重新选择单段文字、当前幻灯片或一个未锁定的便签或文本框".into())
}

impl Selection {
    pub(super) fn capture(p: &Pending, anchor: &str) -> Option<Self> {
        let m = &p.selection.metadata;
        let id = |key: &str| {
            m.get(key)?
                .as_str()
                .filter(|s| !s.is_empty())
                .map(str::to_owned)
        };
        let number = |key: &str| usize::try_from(m.get(key)?.as_u64()?).ok();
        match p.scope.kind.as_str() {
            "doc" => {
                let index = number("paragraphIndex")?.checked_sub(1)?;
                let range = TextRange {
                    start: number("selectionStart")?,
                    end: number("selectionEnd")?,
                };
                let quote = p.selection.selection_text.as_ref()?;
                if anchor != format!("para-{}", index + 1)
                    || quote.trim().is_empty()
                    || range.end.checked_sub(range.start)? != quote.chars().count()
                {
                    return None;
                }
                Some(Self::Passage {
                    block: id("blockId")?,
                    index,
                    range,
                    quote: quote.clone(),
                })
            }
            "deck" => {
                let index = number("slideNumber")?.checked_sub(1)?;
                if anchor != format!("slide-{}", index + 1) {
                    return None;
                }
                Some(Self::Notes {
                    slide: id("slideId")?,
                    index,
                })
            }
            "whiteboard"
                if matches!(
                    m.get("objectType")?.as_str()?,
                    "whiteboard.text" | "whiteboard.sticky"
                ) =>
            {
                let element = id("objectId")?;
                let [only] = m.get("selectedIds")?.as_array()?.as_slice() else {
                    return None;
                };
                (anchor.strip_prefix("obj-") == Some(element.as_str())
                    && only.as_str() == Some(element.as_str()))
                .then_some(Self::Board(element))
            }
            _ => None,
        }
    }

    pub(super) async fn prepare(
        &self,
        state: &AppState,
        user: &CurrentUser,
        e: &Entry,
        edit: &Change,
    ) -> Result<(Value, ArtifactCommandEnvelope), AppError> {
        let after = match edit {
            Change::Replacement(s) | Change::Notes(s) | Change::Text(s) => s,
        };
        if after.trim().is_empty()
            || after.chars().count() > 1200
            || after.chars().any(|ch| {
                ch.is_control() && ch != '\n'
                    || matches!(ch,'\u{202a}'..='\u{202e}'|'\u{2066}'..='\u{2069}')
            })
            || matches!(edit, Change::Replacement(_))
                && after.contains(['\n', '\u{2028}', '\u{2029}'])
        {
            return Err(AppError::BadRequest(
                "请提供 1 至 1200 个字符的纯文本，文档改写限单段".into(),
            ));
        }
        let (kind, target, label, before, command) = match (self, edit) {
            (
                Self::Passage {
                    block,
                    index,
                    range,
                    quote,
                },
                Change::Replacement(_),
            ) => {
                let (_, snapshot) = transaction_kernel::load_target(
                    state,
                    user,
                    &e.artifact,
                    ArtifactKind::Document,
                )
                .await?;
                let ArtifactPayload::Document(model) = snapshot.payload else {
                    return Err(invalid());
                };
                if model.root.get(*index) != Some(block) {
                    return Err(invalid());
                }
                let options = DocumentSearchOptions {
                    case_sensitive: true,
                    whole_word: false,
                };
                let target = DocumentTextTarget::Block {
                    block_id: block.clone(),
                };
                if !oo_document::search::find_text(&model, quote, options)
                    .iter()
                    .any(|m| m.target == target && m.start == range.start && m.end == range.end)
                {
                    return Err(invalid());
                }
                let cmd = DocumentCommand::ReplaceTextMatch {
                    target,
                    range: *range,
                    query: quote.clone(),
                    replacement: after.clone(),
                    options,
                };
                crate::document_protection::for_user(state, user, &e.artifact)
                    .await?
                    .authorize_commands(&model, std::slice::from_ref(&cmd))?;
                (
                    "doc",
                    block,
                    format!(
                        "第 {} 段 · 第 {}–{} 字",
                        index + 1,
                        range.start + 1,
                        range.end
                    ),
                    quote.clone(),
                    ("document.replaceTextMatch", json!(cmd)),
                )
            }
            (Self::Notes { slide, index }, Change::Notes(_)) => {
                let (meta, snapshot) = transaction_kernel::load_target(
                    state,
                    user,
                    &e.artifact,
                    ArtifactKind::Presentation,
                )
                .await?;
                let ArtifactPayload::Presentation(mut deck) = snapshot.payload else {
                    return Err(invalid());
                };
                let page = deck
                    .slides
                    .iter_mut()
                    .find(|s| &s.id == slide)
                    .ok_or_else(invalid)?;
                let before = page.notes.replace(after.clone()).unwrap_or_default();
                let mut ordered: Vec<_> = deck.slides.iter().collect();
                ordered.sort_by_key(|s| &s.order_key);
                if ordered.get(*index).is_none_or(|s| &s.id != slide) {
                    return Err(invalid());
                }
                crate::presentation_locks::check_candidate(state, user, &meta, &deck).await?;
                let cmd = PresentationCommand::SetSlideNotes {
                    slide_id: slide.clone(),
                    notes: Some(after.clone()),
                };
                (
                    "deck",
                    slide,
                    format!("第 {} 页 · 演讲者备注", index + 1),
                    before,
                    ("presentation.setSlideNotes", json!(cmd)),
                )
            }
            (Self::Board(element), Change::Text(_)) => {
                let (_, snapshot) = transaction_kernel::load_target(
                    state,
                    user,
                    &e.artifact,
                    ArtifactKind::Whiteboard,
                )
                .await?;
                let ArtifactPayload::Whiteboard(board) = snapshot.payload else {
                    return Err(invalid());
                };
                if board.pdf_pages().is_some() {
                    return Err(AppError::Forbidden);
                }
                let el = board
                    .elements
                    .iter()
                    .find(|el| &el.id == element)
                    .ok_or_else(invalid)?;
                let label = match el.type_id.as_str() {
                    "whiteboard.sticky" => "便签文字",
                    "whiteboard.text" => "文本框文字",
                    _ => return Err(invalid()),
                };
                // A nested item inherits every enclosing group lock. Walk up
                // without recursion and tolerate shared or cyclic references.
                let mut parents = HashMap::<&str, Vec<_>>::new();
                for item in &board.elements {
                    for child in &item.children {
                        parents.entry(child).or_default().push(item);
                    }
                }
                let mut seen = std::collections::HashSet::new();
                let mut pending = vec![el];
                while let Some(item) = pending.pop() {
                    if !seen.insert(&item.id) {
                        continue;
                    }
                    if item.attrs.get("locked").is_some_and(|v| v != false) {
                        return Err(AppError::Forbidden);
                    }
                    if let Some(up) = parents.get(item.id.as_str()) {
                        pending.extend(up.iter().copied());
                    }
                }
                let before = match el.attrs.get("text") {
                    None => String::new(),
                    Some(v) => v.as_str().ok_or_else(invalid)?.to_owned(),
                };
                let mut attrs = el.attrs.clone();
                attrs.insert("text".into(), json!(after));
                let cmd = WhiteboardCommand::UpdateElement {
                    element_id: element.clone(),
                    attrs: Some(attrs),
                    children: None,
                    transform: None,
                    type_id: None,
                };
                (
                    "whiteboard",
                    element,
                    label.to_owned(),
                    before,
                    ("whiteboard.updateElement", json!(cmd)),
                )
            }
            _ => return Err(invalid()),
        };
        if &before == after {
            return Err(AppError::BadRequest("文字没有变化".into()));
        }
        if before.chars().count() > 1200 {
            return Err(AppError::BadRequest(
                "原文超过 1200 个字符，请缩短后再试".into(),
            ));
        }
        let mut preview =
            json!({"format":kind,"targetId":target,"label":label,"before":before,"after":after});
        if let Self::Passage { range, .. } = self {
            preview["range"] = json!(range);
        }
        Ok((preview, envelope(e, [command])?))
    }

    pub(super) async fn commit(
        &self,
        state: &AppState,
        user: &CurrentUser,
        e: &Entry,
        change: &Change,
    ) -> Result<Json<crate::document_support::TransactionCommit>, AppError> {
        let (_, envelope) = self.prepare(state, user, e, change).await?;
        let prepared = transaction_kernel::PreparedTransaction {
            transaction_id: e.tx.clone(),
            expected_version: e.scope.revision,
            expected_revision: envelope.base_revision,
            envelope,
        };
        let id = e.artifact.clone();
        match self {
            Self::Passage { .. } => {
                crate::document_support::commit_locked(
                    state.clone(),
                    user.clone(),
                    id,
                    prepared,
                    None,
                )
                .await
            }
            Self::Notes { .. } => {
                crate::presentation_support::commit_locked(
                    state.clone(),
                    user.clone(),
                    id,
                    prepared,
                )
                .await
            }
            Self::Board(_) => {
                crate::whiteboard_support::commit_locked(state.clone(), user.clone(), id, prepared)
                    .await
            }
        }
    }
}
