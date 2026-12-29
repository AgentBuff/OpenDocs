use crate::{DocumentBlock, DocumentModel, SchemaValidationError};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
pub enum InlineLink {
    External {
        url: String,
    },
    Reference {
        #[serde(rename = "targetId")]
        target_id: String,
    },
}
impl InlineLink {
    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        match self {
            Self::External { url } => {
                let lower = url.to_ascii_lowercase();
                if url.trim() != url
                    || url.chars().count() > 8192
                    || url.chars().any(char::is_control)
                    || !["https://", "http://", "mailto:", "tel:"]
                        .iter()
                        .any(|prefix| lower.starts_with(prefix) && url.len() > prefix.len())
                {
                    return Err(SchemaValidationError::InvalidValue(
                        "超链接必须是有效的 http/https/mailto/tel 地址".into(),
                    ));
                }
            }
            Self::Reference { target_id } => validate_id(target_id)?,
        }
        Ok(())
    }
}
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentReferences {
    pub bookmarks: Vec<DocumentBookmark>,
    pub captions: Vec<DocumentCaption>,
    pub cross_references: Vec<DocumentCrossReference>,
}
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentBookmark {
    pub id: String,
    pub name: String,
    pub block_id: String,
}
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentCaption {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub chapter_level: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub chapter_separator: Option<String>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub hide_label: bool,
    pub id: String,
    pub target_block_id: String,
    pub block_id: String,
    pub label: String,
}
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentCrossReference {
    pub id: String,
    pub block_id: String,
    pub target_id: String,
    pub display: ReferenceDisplay,
}
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReferenceDisplay {
    Text,
    Number,
    LabelAndNumber,
}
fn validate_id(value: &str) -> Result<(), SchemaValidationError> {
    if value.is_empty()
        || value.len() > 128
        || !value
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || matches!(c, '-' | '_' | '.' | ':'))
    {
        return Err(SchemaValidationError::InvalidValue(
            "引用 id 必须是 1 到 128 位字母、数字或 -_.:".into(),
        ));
    }
    Ok(())
}
impl DocumentReferences {
    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        if self.bookmarks.len() + self.captions.len() + self.cross_references.len() > 10000 {
            return Err(SchemaValidationError::InvalidValue("文档引用过多".into()));
        }
        let mut ids = HashSet::new();
        let mut names = HashSet::new();
        let mut generated_blocks = HashSet::new();
        for (id, block_id) in self
            .bookmarks
            .iter()
            .map(|v| (&v.id, &v.block_id))
            .chain(self.captions.iter().map(|v| (&v.id, &v.block_id)))
            .chain(self.cross_references.iter().map(|v| (&v.id, &v.block_id)))
        {
            validate_id(id)?;
            validate_id(block_id)?;
            if !ids.insert(id) {
                return Err(SchemaValidationError::DuplicateId("document reference"));
            }
        }
        for bookmark in &self.bookmarks {
            if bookmark.name.trim().is_empty()
                || bookmark.name.chars().count() > 256
                || !names.insert(bookmark.name.trim())
            {
                return Err(SchemaValidationError::InvalidValue(
                    "书签名称不能为空、重复或超过256字".into(),
                ));
            }
        }
        for caption in &self.captions {
            validate_id(&caption.target_block_id)?;
            if caption
                .chapter_level
                .is_some_and(|level| !(1..=9).contains(&level))
                || caption.chapter_separator.as_deref().is_some_and(|s| {
                    caption.chapter_level.is_none() || !matches!(s, "-" | "." | ":" | "—" | "–")
                })
                || caption.label.trim().is_empty()
                || caption.label.chars().count() > 64
                || caption.target_block_id == caption.block_id
            {
                return Err(SchemaValidationError::InvalidValue(
                    "题注标签或目标无效".into(),
                ));
            }
            if !generated_blocks.insert(&caption.block_id) {
                return Err(SchemaValidationError::DuplicateId(
                    "generated reference block",
                ));
            }
        }
        for reference in &self.cross_references {
            validate_id(&reference.target_id)?;
            if !generated_blocks.insert(&reference.block_id) {
                return Err(SchemaValidationError::DuplicateId(
                    "generated reference block",
                ));
            }
        }
        // Dangling targets are intentionally representable after delete: views show an explicit error.
        Ok(())
    }
}
/// Ephemeral lookup for bookmarks and captions in one validated snapshot.
pub struct DocumentReferenceIndex<'a> {
    targets: HashMap<&'a str, ReferenceTarget<'a>>,
}

struct ReferenceTarget<'a> {
    block: &'a DocumentBlock,
    label: &'a str,
    number: Option<String>,
}

impl<'a> DocumentReferenceIndex<'a> {
    pub fn new(model: &'a DocumentModel) -> Self {
        let references = &model.references;
        let mut targets =
            HashMap::with_capacity(references.bookmarks.len() + references.captions.len());
        if references.captions.is_empty() && references.bookmarks.is_empty() {
            return Self { targets };
        }
        let blocks: HashMap<_, _> = model
            .blocks
            .iter()
            .map(|block| (block.id.as_str(), block))
            .collect();
        for bookmark in &references.bookmarks {
            if let Some(&block) = blocks.get(bookmark.block_id.as_str()) {
                targets.insert(
                    bookmark.id.as_str(),
                    ReferenceTarget {
                        block,
                        label: &bookmark.name,
                        number: None,
                    },
                );
            }
        }
        // Deleted caption targets neither resolve nor consume their label's next number.
        let captions: HashMap<_, _> = references
            .captions
            .iter()
            .filter(|caption| blocks.contains_key(caption.target_block_id.as_str()))
            .map(|caption| (caption.block_id.as_str(), caption))
            .collect();
        if !captions.is_empty() {
            let mut counts = HashMap::new();
            let mut chapters = [0usize; 9];
            let mut pending: Vec<_> = model.root.iter().rev().map(String::as_str).collect();
            while let Some(id) = pending.pop() {
                let Some(&block) = blocks.get(id) else {
                    continue;
                };
                if let Some(level) = block
                    .effective_outline_level()
                    .filter(|l| (1..=9).contains(l))
                {
                    chapters[level as usize - 1] += 1;
                    chapters[level as usize..].fill(0);
                }
                if let Some(caption) = captions.get(id) {
                    let level = usize::from(caption.chapter_level.unwrap_or_default()).min(9);
                    let chapter = chapters[..level]
                        .iter()
                        .map(usize::to_string)
                        .collect::<Vec<_>>()
                        .join(".");
                    let count = counts
                        .entry((&caption.label, chapter.clone()))
                        .or_insert(0usize);
                    *count += 1;
                    let number = if level == 0 {
                        count.to_string()
                    } else {
                        format!(
                            "{chapter}{}{count}",
                            caption.chapter_separator.as_deref().unwrap_or("-")
                        )
                    };
                    targets.insert(
                        caption.id.as_str(),
                        ReferenceTarget {
                            block,
                            label: if caption.hide_label {
                                ""
                            } else {
                                &caption.label
                            },
                            number: Some(number),
                        },
                    );
                }
                pending.extend(block.children.iter().rev().map(String::as_str));
            }
        }
        Self { targets }
    }

    pub fn resolve(&self, target_id: &str, display: &ReferenceDisplay) -> Option<(String, String)> {
        let target = self.targets.get(target_id)?;
        let text = target
            .block
            .content
            .as_ref()
            .map(|content| content.text.as_str())
            .unwrap_or("");
        let value = match (display, target.number.as_deref()) {
            (ReferenceDisplay::Text, _) if !text.is_empty() => text.to_owned(),
            (ReferenceDisplay::Number, Some(number)) => number.to_string(),
            (_, Some(number)) if target.label.is_empty() => number.to_owned(),
            (_, Some(number)) => format!("{} {}", target.label, number),
            (_, None) => target.label.to_owned(),
        };
        Some((target.block.id.clone(), value))
    }
}

/// Resolve one reference. Batch consumers can share a DocumentReferenceIndex across lookups.
pub fn resolve_document_reference(
    model: &DocumentModel,
    target_id: &str,
    display: &ReferenceDisplay,
) -> Option<(String, String)> {
    DocumentReferenceIndex::new(model).resolve(target_id, display)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn links_are_typed_and_reject_active_or_invalid_schemes() {
        for url in [
            "https://example.org/中",
            "mailto:test@example.org",
            "tel:+123",
        ] {
            assert!(InlineLink::External { url: url.into() }.validate().is_ok());
        }
        for url in [
            "javascript:alert(1)",
            "data:text/html,x",
            "https://",
            " https://example.org",
            "https://example.org\n",
        ] {
            assert!(InlineLink::External { url: url.into() }.validate().is_err());
        }
        assert!(serde_json::from_value::<InlineLink>(
            serde_json::json!({"type":"external","url":"https://example.org","onClick":"x"})
        )
        .is_err());
    }
    #[test]
    fn migration_materializes_reference_metadata_once_and_online_rejects_old_schema() {
        let source = crate::ArtifactEnvelope::new(
            "migration",
            crate::ArtifactPayload::Document(DocumentModel::empty()),
        );
        let mut raw = serde_json::to_value(source).unwrap();
        raw["schemaVersion"] = 10.into();
        raw["payload"]["data"]
            .as_object_mut()
            .unwrap()
            .remove("references");
        let migrated = crate::migrate_artifact_v10_to_v11(raw.clone()).unwrap();
        assert_eq!(migrated.schema_version, crate::CURRENT_SCHEMA_VERSION);
        assert!(serde_json::from_value::<crate::ArtifactEnvelope>(raw).is_err());
    }
    #[test]
    fn document_migration_never_adds_link_fields_to_presentation_styles() {
        let mut deck: serde_json::Value = serde_json::from_str(include_str!(
            "../../../fixtures/presentation/v5/minimal-deck.json"
        ))
        .unwrap();
        fn add_run(value: &mut serde_json::Value) {
            match value {
                serde_json::Value::Array(items) => {
                    for item in items {
                        add_run(item);
                    }
                }
                serde_json::Value::Object(row) => {
                    if row.get("text").and_then(serde_json::Value::as_str) == Some("Hello") {
                        row.insert(
                            "runs".into(),
                            serde_json::json!([{"start":0,"end":5,"style":{"bold":true}}]),
                        );
                    }
                    for child in row.values_mut() {
                        add_run(child);
                    }
                }
                _ => {}
            }
        }
        add_run(&mut deck);
        let payload = crate::ArtifactPayload::Presentation(serde_json::from_value(deck).unwrap());
        let source = crate::ArtifactEnvelope::new("presentation-migration", payload.clone());
        let mut raw = serde_json::to_value(source).unwrap();
        raw["schemaVersion"] = 10.into();
        assert_eq!(
            crate::migrate_artifact_v10_to_v11(raw).unwrap().payload,
            payload
        );
    }
    #[test]
    fn reference_migration_preserves_opaque_extension_data() {
        let mut model = DocumentModel::empty();
        model.blocks[0].kind = crate::DocumentBlockKind::Extension {
            type_id: "custom/chart".into(),
        };
        model.blocks[0].data = crate::BlockData::Extension(crate::BlockExtension {
            type_id: "custom/chart".into(),
            raw: serde_json::json!({"runs":[{"style":{"color":"arbitrary"}}],"cells":[{"content":"opaque"}]}),
        });
        let original = model.blocks[0].clone();
        let mut raw = serde_json::to_value(crate::ArtifactEnvelope::new(
            "extension-migration",
            crate::ArtifactPayload::Document(model),
        ))
        .unwrap();
        raw["schemaVersion"] = 10.into();
        let migrated = crate::migrate_artifact_v10_to_v11(raw).unwrap();
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("document")
        };
        assert_eq!(document.blocks[0], original);
    }
}
