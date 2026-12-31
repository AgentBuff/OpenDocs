//! Offline-only Artifact schema migration.
//!
//! Runtime parsers accept only the current schema version. This module is intentionally a
//! one-way converter used by maintenance tooling before a deployment; it is never called from
//! HTTP handlers, the editor, or WASM.

use serde_json::{Map, Value};

use crate::{
    ArtifactEnvelope, BlockPresentation, MindmapConnectorStyle, MindmapNodeStyle,
    MindmapNodeSupplement, MindmapSettings, CURRENT_SCHEMA_VERSION,
};

#[derive(Debug, thiserror::Error)]
pub enum ArtifactMigrationError {
    #[error("迁移输入必须是 Artifact object")]
    InvalidEnvelope,
    #[error("当前迁移步骤不接受源 schema v{0}")]
    UnsupportedSourceVersion(u64),
    #[error("schema v4 的 Presentation 必须使用专用的 v4→v5 staging migration")]
    PresentationRequiresDedicatedMigration,
    #[error("v1 Link block {0} 缺少非空 attrs.url")]
    MissingLinkTarget(String),
    #[error("v1 Todo block {0} 的 attrs.checked 必须是 boolean")]
    InvalidTodoChecked(String),
    #[error("block {0} 的 attrs/payload 与 v4 schema 不兼容")]
    InvalidBlockShape(String),
    #[error("block {0} 包含无法迁移的 attrs 字段：{1}")]
    UnsupportedBlockAttribute(String, String),
    #[error("block {0} 的旧段落格式无效：{1}")]
    InvalidBlockPresentation(String, String),
    #[error("迁移后的 Artifact 无效：{0}")]
    InvalidTarget(#[from] crate::SchemaValidationError),
    #[error("迁移后的 Artifact 无法反序列化：{0}")]
    Deserialize(#[from] serde_json::Error),
}

/// Convert a raw v1 Artifact JSON object into a validated current envelope.
///
/// V3 includes the typed Todo/Link payloads introduced by the first cutover and the explicit
/// `mergedRanges` field for table payloads. The function deliberately performs the complete
/// offline cutover in one pass; there is no v1/v2 runtime representation to expose.
pub fn migrate_artifact_v1_to_v3(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 1 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }

    if let Some(document) = document_data_mut(envelope) {
        let blocks = document
            .get_mut("blocks")
            .and_then(Value::as_array_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for block in blocks {
            migrate_document_block(block)?;
        }
    }

    envelope.insert(
        "schemaVersion".into(),
        Value::Number(serde_json::Number::from(3)),
    );
    migrate_artifact_v3_to_v4(raw)
}

/// Add the v3 table merge-range field to a validated v2 snapshot and finish the current cutover.
pub fn migrate_artifact_v2_to_v3(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 2 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if let Some(document) = document_data_mut(envelope) {
        let blocks = document
            .get_mut("blocks")
            .and_then(Value::as_array_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for block in blocks {
            migrate_inline_styles(block)?;
            let Some(block_object) = block.as_object_mut() else {
                return Err(ArtifactMigrationError::InvalidEnvelope);
            };
            let is_table = block_object
                .get("kind")
                .and_then(Value::as_object)
                .and_then(|kind| kind.get("type"))
                .and_then(Value::as_str)
                == Some("table");
            if is_table {
                if let Some(data) = block_object
                    .get_mut("payload")
                    .and_then(Value::as_object_mut)
                    .and_then(|payload| payload.get_mut("data"))
                    .and_then(Value::as_object_mut)
                {
                    data.entry("mergedRanges")
                        .or_insert_with(|| Value::Array(Vec::new()));
                } else {
                    return Err(ArtifactMigrationError::InvalidEnvelope);
                }
            }
        }
    }
    envelope.insert(
        "schemaVersion".into(),
        Value::Number(serde_json::Number::from(3)),
    );
    migrate_artifact_v3_to_v4(raw)
}

/// Convert a validated v3 snapshot into the strict Document block shape and current envelope.
///
/// This is an offline-only operation. It removes the open-ended `attrs` and `payload` fields,
/// maps paragraph values into `presentation`, and writes the typed `data` envelope. The online
/// parser never accepts the old fields and therefore cannot accidentally perform a dual read.
pub fn migrate_artifact_v3_to_v4(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 3 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if let Some(document) = document_data_mut(envelope) {
        let blocks = document
            .get_mut("blocks")
            .and_then(Value::as_array_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for block in blocks {
            migrate_v3_block_to_v4(block)?;
        }
    }
    envelope.insert(
        "schemaVersion".into(),
        Value::Number(serde_json::Number::from(4)),
    );
    migrate_artifact_v4_to_v5(raw)
}

/// Promote an already strict v4 Document envelope to the current v5 Artifact
/// envelope. v5 changes Presentation only; Document's typed block shape is
/// unchanged. Keeping this as an explicit offline step prevents the online
/// parser from accepting two schema versions.
pub fn migrate_artifact_v4_to_v5(raw: Value) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let mut envelope = raw
        .as_object()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?
        .clone();
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 4 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    let kind = envelope
        .get("kind")
        .and_then(Value::as_str)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if kind != "document" {
        return Err(ArtifactMigrationError::PresentationRequiresDedicatedMigration);
    }
    envelope.insert(
        "schemaVersion".into(),
        Value::Number(serde_json::Number::from(5)),
    );
    migrate_artifact_v5_to_v6(Value::Object(envelope))
}

/// Offline v5 → v6 cutover. v6 introduces first-class Mindmap settings and
/// typed node/connector style. Other Artifact kinds only advance their
/// envelope version; Mindmap defaults are materialized explicitly so online
/// readers never need a v5 compatibility branch.
pub fn migrate_artifact_v5_to_v6(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 5 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if envelope.get("kind").and_then(Value::as_str) == Some("mindmap") {
        let data = envelope
            .get_mut("payload")
            .and_then(Value::as_object_mut)
            .and_then(|payload| payload.get_mut("data"))
            .and_then(Value::as_object_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        data.entry("settings")
            .or_insert(serde_json::to_value(MindmapSettings::default())?);
        let nodes = data
            .get_mut("nodes")
            .and_then(Value::as_array_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for node in nodes {
            let node = node
                .as_object_mut()
                .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
            node.entry("style")
                .or_insert(serde_json::to_value(MindmapNodeStyle::default())?);
            node.entry("supplement")
                .or_insert(serde_json::to_value(MindmapNodeSupplement::default())?);
        }
        let edges = data
            .get_mut("edges")
            .and_then(Value::as_array_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for edge in edges {
            let edge = edge
                .as_object_mut()
                .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
            edge.entry("label").or_insert(Value::Null);
            edge.entry("style")
                .or_insert(serde_json::to_value(MindmapConnectorStyle::default())?);
        }
    }
    envelope.insert(
        "schemaVersion".into(),
        Value::Number(serde_json::Number::from(6)),
    );
    migrate_artifact_v6_to_v7(raw)
}

/// Offline v6 → v7 cutover. v7 adds typed Document page semantics. Existing
/// documents materialize an empty page-semantics envelope; other Artifact
/// domains only advance the global schema envelope version.
pub fn migrate_artifact_v6_to_v7(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 6 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if let Some(document) = document_data_mut(envelope) {
        document.entry("pageSemantics").or_insert_with(|| {
            serde_json::json!({
                "sections": [],
                "footnotes": [],
                "endnotes": []
            })
        });
    }
    envelope.insert("schemaVersion".into(), Value::Number(7.into()));
    migrate_artifact_v7_to_v8(raw)
}

/// Offline v7 → v8 cutover. v8 adds workbook-level typed named ranges.
/// Existing spreadsheets materialize an empty collection; other Artifact
/// domains only advance the global envelope version.
pub fn migrate_artifact_v7_to_v8(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 7 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if envelope.get("kind").and_then(Value::as_str) == Some("spreadsheet") {
        let metadata = envelope
            .get_mut("payload")
            .and_then(Value::as_object_mut)
            .and_then(|payload| payload.get_mut("data"))
            .and_then(Value::as_object_mut)
            .and_then(|data| data.get_mut("metadata"))
            .and_then(Value::as_object_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        metadata
            .entry("namedRanges")
            .or_insert_with(|| Value::Array(Vec::new()));
    }
    envelope.insert("schemaVersion".into(), Value::Number(8.into()));
    migrate_artifact_v8_to_v9(raw)
}

/// Offline v8 → v9 cutover. Presentation rich text gains required typed
/// paragraph ranges, alignment and list semantics. Runtime parsing stays
/// strict; only this offline path materializes defaults for old snapshots.
pub fn migrate_artifact_v8_to_v9(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 8 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if envelope.get("kind").and_then(Value::as_str) == Some("presentation") {
        let deck = envelope
            .get_mut("payload")
            .and_then(Value::as_object_mut)
            .and_then(|payload| payload.get_mut("data"))
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        add_presentation_paragraphs(deck)?;
    }
    envelope.insert("schemaVersion".into(), Value::Number(9.into()));
    migrate_artifact_v9_to_v10(raw)
}

/// Offline v9 → v10 cutover. Mindmap advanced graph entities become explicit
/// typed collections. Other Artifact domains only advance the global version.
pub fn migrate_artifact_v9_to_v10(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 9 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if envelope.get("kind").and_then(Value::as_str) == Some("mindmap") {
        let model = envelope
            .get_mut("payload")
            .and_then(Value::as_object_mut)
            .and_then(|payload| payload.get_mut("data"))
            .and_then(Value::as_object_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for field in ["summaries", "boundaries", "formulas"] {
            model
                .entry(field)
                .or_insert_with(|| Value::Array(Vec::new()));
        }
    }
    envelope.insert("schemaVersion".into(), Value::Number(10.into()));
    migrate_artifact_v10_to_v11(raw)
}

/// Offline-only v10 → v11 adds typed Document references and inline link targets.
pub fn migrate_artifact_v10_to_v11(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 10 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    fn add_link(content: &mut Value) {
        if let Some(runs) = content.get_mut("runs").and_then(Value::as_array_mut) {
            for run in runs {
                if let Some(style) = run.get_mut("style").and_then(Value::as_object_mut) {
                    style.entry("link").or_insert(Value::Null);
                }
            }
        }
    }
    if let Some(document) = document_data_mut(envelope) {
        document.insert(
            "references".into(),
            serde_json::json!({"bookmarks":[],"captions":[],"crossReferences":[]}),
        );
        if let Some(blocks) = document.get_mut("blocks").and_then(Value::as_array_mut) {
            for block in blocks {
                if let Some(content) = block.get_mut("content") {
                    add_link(content);
                }
                if block
                    .get("data")
                    .and_then(|data| data.get("type"))
                    .and_then(Value::as_str)
                    == Some("table")
                {
                    if let Some(rows) = block
                        .get_mut("data")
                        .and_then(|data| data.get_mut("data"))
                        .and_then(|data| data.get_mut("rows"))
                        .and_then(Value::as_array_mut)
                    {
                        for row in rows {
                            if let Some(cells) = row.get_mut("cells").and_then(Value::as_array_mut)
                            {
                                for cell in cells {
                                    if let Some(content) = cell.get_mut("content") {
                                        add_link(content);
                                    }
                                    if let Some(cell) = cell.as_object_mut() {
                                        let style = cell
                                            .entry("style")
                                            .or_insert_with(|| serde_json::json!({}));
                                        if let Some(style) = style.as_object_mut() {
                                            style.entry("defaultTextStyle").or_insert(Value::Null);
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                // Extension payloads and unknown block kinds remain byte-equivalent JSON values.
            }
        }
        if let Some(semantics) = document.get_mut("pageSemantics") {
            if let Some(sections) = semantics.get_mut("sections").and_then(Value::as_array_mut) {
                for section in sections {
                    for side in ["header", "footer"] {
                        if let Some(header) = section.get_mut(side) {
                            for variant in ["default", "firstPage", "evenPages"] {
                                if let Some(segments) = header
                                    .get_mut(variant)
                                    .and_then(|value| value.get_mut("segments"))
                                    .and_then(Value::as_array_mut)
                                {
                                    for segment in segments {
                                        if segment.get("type").and_then(Value::as_str)
                                            == Some("text")
                                        {
                                            if let Some(content) = segment.get_mut("content") {
                                                add_link(content);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            for kind in ["footnotes", "endnotes"] {
                if let Some(notes) = semantics.get_mut(kind).and_then(Value::as_array_mut) {
                    for note in notes {
                        if let Some(contents) =
                            note.get_mut("content").and_then(Value::as_array_mut)
                        {
                            for content in contents {
                                add_link(content);
                            }
                        }
                    }
                }
            }
        }
    }
    raw["schemaVersion"] = 11.into();
    migrate_artifact_v11_to_v12(raw)
}

/// V11 could store a vendor-defined block using the newly reserved attachment discriminator.
/// Keep its original kind and opaque payload together as an unknown block, so it continues
/// to round-trip without claiming ownership of an artifact asset.
pub fn migrate_artifact_v11_to_v12(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let envelope = raw
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let version = envelope
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 11 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if let Some(document) = document_data_mut(envelope) {
        let blocks = document
            .get_mut("blocks")
            .and_then(Value::as_array_mut)
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        for block in blocks {
            let kind = &block["kind"];
            let legacy_attachment = match kind["type"].as_str() {
                Some("attachment") => true,
                Some("unknown") => kind["typeId"] == "attachment",
                _ => false,
            };
            if legacy_attachment {
                if block["data"]["type"] != "extension"
                    || block["data"]["data"]["typeId"] != "attachment"
                {
                    return Err(ArtifactMigrationError::InvalidEnvelope);
                }
                const LEGACY_ATTACHMENT: &str = "legacy/v11/attachment";
                let original_kind = block["kind"].take();
                block["kind"] =
                    serde_json::json!({ "type": LEGACY_ATTACHMENT, "originalKind": original_kind });
                block["data"]["data"]["typeId"] = LEGACY_ATTACHMENT.into();
            }
        }
    }
    raw["schemaVersion"] = Value::Number(12.into());
    migrate_artifact_v12_to_v13(raw)
}

/// V13 adds optional inline metrics. Absence preserves the v12 defaults
/// (solid underline, normal spacing and 100% width), including empty cells.
pub fn migrate_artifact_v12_to_v13(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 12 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = Value::Number(13.into());
    migrate_artifact_v13_to_v14(raw)
}

/// List markers are optional. Older lists use their existing default symbol or decimal numbering.
pub fn migrate_artifact_v13_to_v14(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 13 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = Value::Number(14.into());
    migrate_artifact_v14_to_v15(raw)
}

/// v14 had a single highlight field. Leave it intact. No independent shading existed.
pub fn migrate_artifact_v14_to_v15(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 14 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 15.into();
    migrate_artifact_v15_to_v16(raw)
}

/// v15 pivots have one primary row, optional column and a single value.
/// Their materialized cells and source coordinates remain unchanged.
pub fn migrate_artifact_v15_to_v16(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 15 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 16.into();
    migrate_artifact_v16_to_v17(raw)
}

/// Existing multilevel pivots retain their original shape and single filter.
pub fn migrate_artifact_v16_to_v17(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 16 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 17.into();
    migrate_artifact_v17_to_v18(raw)
}

/// Appearance was local to a single editor window before v18. No historical
/// value can be inferred from document contents or security watermarks.
pub fn migrate_artifact_v17_to_v18(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 17 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 18.into();
    migrate_artifact_v18_to_v19(raw)
}

/// v18 had only plain text footers. Never infer a field from a name or digits.
pub fn migrate_artifact_v18_to_v19(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 18 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw.pointer("/payload/kind").and_then(Value::as_str) == Some("presentation") {
        for slide in raw
            .pointer_mut("/payload/data/slides")
            .and_then(Value::as_array_mut)
            .into_iter()
            .flatten()
        {
            for node in slide
                .get_mut("nodes")
                .and_then(Value::as_array_mut)
                .into_iter()
                .flatten()
            {
                if node.pointer("/kind/type").and_then(Value::as_str) == Some("text")
                    && node.pointer("/kind/data/slideNumber").is_some()
                {
                    return Err(ArtifactMigrationError::InvalidEnvelope);
                }
            }
        }
    }
    raw["schemaVersion"] = 19.into();
    migrate_artifact_v19_to_v20(raw)
}

/// Links must be explicit. Never turn URL-looking text into an active target.
pub fn migrate_artifact_v19_to_v20(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 19 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    let has_link = |body: &Value| {
        body["runs"]
            .as_array()
            .is_some_and(|runs| runs.iter().any(|r| r["style"].get("link").is_some()))
    };
    if raw.pointer("/payload/kind").and_then(Value::as_str) == Some("presentation") {
        for node in raw["payload"]["data"]["slides"]
            .as_array()
            .into_iter()
            .flatten()
            .flat_map(|s| s["nodes"].as_array().into_iter().flatten())
        {
            let kind = &node["kind"];
            let data = &kind["data"];
            let future_field = match kind["type"].as_str() {
                Some("text") => has_link(&data["frame"]["body"]),
                Some("table") => data["cells"]
                    .as_array()
                    .is_some_and(|cells| cells.iter().any(|c| has_link(&c["content"]))),
                Some("embed") => data.get("tooltip").is_some(),
                _ => false,
            };
            if future_field {
                return Err(ArtifactMigrationError::InvalidEnvelope);
            }
        }
    }
    raw["schemaVersion"] = 20.into();
    migrate_artifact_v20_to_v21(raw)
}

/// v21 expands the underline vocabulary and the negative spacing range.
/// Preserve the original CSS pixels, including values off the new 0.1 pt grid.
pub fn migrate_artifact_v20_to_v21(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 20 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 21.into();
    migrate_artifact_v21_to_v22(raw)
}

/// Existing lists keep their single-marker semantics. Only new commands
/// can opt a paragraph into a shared multi-level definition.
pub fn migrate_artifact_v21_to_v22(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 21 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw["payload"]["kind"] == "document"
        && raw["payload"]["data"]["blocks"]
            .as_array()
            .into_iter()
            .flatten()
            .any(|b| b["presentation"]["list"].get("levels").is_some())
    {
        return Err(ArtifactMigrationError::InvalidEnvelope);
    }
    raw["schemaVersion"] = 22.into();
    migrate_artifact_v22_to_v23(raw)
}

/// Existing numeric line heights remain multipliers. Reject fields that
/// could not have appeared in a validated v22 document.
pub fn migrate_artifact_v22_to_v23(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 22 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw["payload"]["kind"] == "document"
        && raw["payload"]["data"]["blocks"]
            .as_array()
            .into_iter()
            .flatten()
            .any(|b| {
                let p = &b["presentation"];
                p.get("lineHeight").is_some_and(|v| !v.is_number())
                    || [
                        "keepNext",
                        "widowControl",
                        "contextualSpacing",
                        "kinsoku",
                        "wrapLatin",
                        "autoSpaceLatin",
                        "autoSpaceDigits",
                    ]
                    .iter()
                    .any(|key| p.get(*key).is_some())
            })
    {
        return Err(ArtifactMigrationError::InvalidEnvelope);
    }
    raw["schemaVersion"] = 23.into();
    migrate_artifact_v23_to_v24(raw)
}

/// An omitted override inherits the existing block kind, including headings.
pub fn migrate_artifact_v23_to_v24(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 23 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw["payload"]["kind"] == "document"
        && raw["payload"]["data"]["blocks"]
            .as_array()
            .into_iter()
            .flatten()
            .any(|b| b["presentation"].get("outlineLevel").is_some())
    {
        return Err(ArtifactMigrationError::InvalidEnvelope);
    }
    raw["schemaVersion"] = 24.into();
    migrate_artifact_v24_to_v25(raw)
}

/// Positive whole levels keep their 24px width. Existing gaps remain physical pixels.
pub fn migrate_artifact_v24_to_v25(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 24 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw["payload"]["kind"] == "document" {
        for b in raw["payload"]["data"]["blocks"]
            .as_array()
            .into_iter()
            .flatten()
        {
            let p = &b["presentation"];
            if p.get("indentStart").is_some_and(|n| {
                !n.as_f64()
                    .is_some_and(|v| v.fract() == 0. && (0.0..=20.).contains(&v))
            }) || ["indentEnd", "spacingBefore", "spacingAfter"]
                .iter()
                .any(|k| {
                    p.get(k)
                        .is_some_and(|n| !n.as_f64().is_some_and(|v| v >= 0.))
                })
            {
                return Err(ArtifactMigrationError::InvalidEnvelope);
            }
        }
    }
    raw["schemaVersion"] = 25.into();
    migrate_artifact_v25_to_v26(raw)
}

/// Existing text keeps the inherited baseline. Do not materialize an override.
pub fn migrate_artifact_v25_to_v26(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 25 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw["payload"]["kind"] == "document"
        && raw["payload"]["data"]["blocks"]
            .as_array()
            .into_iter()
            .flatten()
            .any(|b| b["presentation"].get("textAlignment").is_some())
    {
        return Err(ArtifactMigrationError::InvalidEnvelope);
    }
    raw["schemaVersion"] = 26.into();
    migrate_artifact_v26_to_v27(raw)
}

/// v26 carries no case effects, duplicate strike or independently colored lines.
pub fn migrate_artifact_v26_to_v27(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 26 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 27.into();
    migrate_artifact_v27_to_v28(raw)
}

/// Old runs keep a single family for all scripts, without a guessed Western override.
pub fn migrate_artifact_v27_to_v28(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 27 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 28.into();
    migrate_artifact_v28_to_v29(raw)
}

/// Missing grids stay disabled. Unspecified paragraph and character overrides inherit.
pub fn migrate_artifact_v28_to_v29(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 28 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 29.into();
    migrate_artifact_v29_to_v30(raw)
}

/// Existing tabs remain text. Do not infer custom stops from their previous visual widths.
pub fn migrate_artifact_v29_to_v30(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 29 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 30.into();
    migrate_artifact_v30_to_v31(raw)
}

/// Do not interpret existing parenthesized text as phonetic annotations.
pub fn migrate_artifact_v30_to_v31(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 30 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 31.into();
    migrate_artifact_v31_to_v32(raw)
}

/// Existing circled Unicode characters are text, not formatting.
pub fn migrate_artifact_v31_to_v32(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 31 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 32.into();
    migrate_artifact_v32_to_v33(raw)
}

/// Existing list breaks restart numbering. Never infer a continuation from text.
pub fn migrate_artifact_v32_to_v33(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 32 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    raw["schemaVersion"] = 33.into();
    migrate_artifact_v33_to_v34(raw)
}

/// Never turn old cell text or untrusted metadata into asset references.
pub fn migrate_artifact_v33_to_v34(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 33 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if let Some(blocks) = raw
        .pointer("/payload/data/blocks")
        .and_then(Value::as_array)
    {
        for block in blocks {
            if block.pointer("/data/type").and_then(Value::as_str) != Some("table") {
                continue;
            }
            if block
                .pointer("/data/data/rows")
                .and_then(Value::as_array)
                .into_iter()
                .flatten()
                .flat_map(|row| row.get("cells").and_then(Value::as_array))
                .flatten()
                .any(|cell| cell.get("images").is_some())
            {
                return Err(ArtifactMigrationError::InvalidEnvelope);
            }
        }
    }
    raw["schemaVersion"] = 34.into();
    migrate_artifact_v34_to_v35(raw)
}

/// Prior snapshots always used block flow. Refuse pre-seeded wrapping
/// instructions rather than changing the layout during an upgrade.
pub fn migrate_artifact_v34_to_v35(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 34 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw.pointer("/payload/kind").and_then(Value::as_str) == Some("document")
        && raw
            .pointer("/payload/data/blocks")
            .and_then(Value::as_array)
            .is_some_and(|blocks| {
                blocks.iter().any(|b| {
                    b.pointer("/data/type").and_then(Value::as_str) == Some("image")
                        && b.pointer("/data/data/placement/wrapSide").is_some()
                })
            })
    {
        return Err(ArtifactMigrationError::InvalidEnvelope);
    }
    raw["schemaVersion"] = 35.into();
    migrate_artifact_v35_to_v36(raw)
}

/// Existing list rules remain single-choice, and all previous constraints remain blocking.
pub fn migrate_artifact_v35_to_v36(
    mut raw: Value,
) -> Result<ArtifactEnvelope, ArtifactMigrationError> {
    let version = raw
        .get("schemaVersion")
        .and_then(Value::as_u64)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if version != 35 {
        return Err(ArtifactMigrationError::UnsupportedSourceVersion(version));
    }
    if raw.pointer("/payload/kind").and_then(Value::as_str) == Some("spreadsheet") {
        for sheet in raw
            .pointer("/payload/data/sheets")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
        {
            if sheet
                .pointer("/metadata/dataValidations")
                .and_then(Value::as_array)
                .is_some_and(|rules| {
                    rules
                        .iter()
                        .any(|r| r.get("multiple").is_some() || r.get("warningOnly").is_some())
                })
            {
                return Err(ArtifactMigrationError::InvalidEnvelope);
            }
        }
    }
    raw["schemaVersion"] = Value::Number(CURRENT_SCHEMA_VERSION.into());
    let artifact: ArtifactEnvelope = serde_json::from_value(raw)?;
    artifact.validate()?;
    Ok(artifact)
}

fn add_presentation_paragraphs(value: &mut Value) -> Result<(), ArtifactMigrationError> {
    match value {
        Value::Array(values) => {
            for value in values {
                add_presentation_paragraphs(value)?;
            }
        }
        Value::Object(object) => {
            let extension_payload = object.get("type").and_then(Value::as_str) == Some("extension");
            for (key, value) in object.iter_mut() {
                if extension_payload && key == "data" {
                    continue;
                }
                if matches!(key.as_str(), "body" | "content" | "defaultText") && value.is_object() {
                    add_paragraphs_to_rich_text(value)?;
                }
                add_presentation_paragraphs(value)?;
            }
        }
        _ => {}
    }
    Ok(())
}

fn add_paragraphs_to_rich_text(value: &mut Value) -> Result<(), ArtifactMigrationError> {
    let object = value
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if !object.contains_key("text")
        || !object.contains_key("runs")
        || object.contains_key("paragraphs")
    {
        return Ok(());
    }
    let text = object
        .get("text")
        .and_then(Value::as_str)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let mut paragraphs = Vec::new();
    let mut start = 0usize;
    for (index, character) in text.chars().enumerate() {
        if character == '\n' {
            paragraphs.push(serde_json::json!({ "start": start, "end": index + 1, "alignment": "left", "list": null, "indentLevel": 0 }));
            start = index + 1;
        }
    }
    let len = text.chars().count();
    if start < len {
        paragraphs.push(serde_json::json!({ "start": start, "end": len, "alignment": "left", "list": null, "indentLevel": 0 }));
    }
    object.insert("paragraphs".into(), Value::Array(paragraphs));
    Ok(())
}

fn migrate_v3_block_to_v4(value: &mut Value) -> Result<(), ArtifactMigrationError> {
    let block = value
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let block_id = block
        .get("id")
        .and_then(Value::as_str)
        .unwrap_or("<unknown>")
        .to_owned();
    if block.contains_key("presentation") || block.contains_key("data") {
        return Err(ArtifactMigrationError::InvalidBlockShape(block_id));
    }

    let kind = block
        .get("kind")
        .and_then(Value::as_object)
        .and_then(|kind| kind.get("type"))
        .and_then(Value::as_str)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?
        .to_owned();
    let attrs = match block.remove("attrs") {
        None | Some(Value::Null) => Map::new(),
        Some(Value::Object(attrs)) => attrs,
        Some(_) => return Err(ArtifactMigrationError::InvalidBlockShape(block_id)),
    };
    let presentation = migrate_block_presentation(&kind, &block_id, &attrs)?;
    let data = migrate_block_data(&kind, &block_id, block.remove("payload"))?;
    block.insert("presentation".into(), presentation);
    block.insert("data".into(), data);
    Ok(())
}

fn migrate_block_presentation(
    kind: &str,
    block_id: &str,
    attrs: &Map<String, Value>,
) -> Result<Value, ArtifactMigrationError> {
    let mut presentation = serde_json::Map::new();
    presentation.insert("align".into(), Value::String("left".into()));
    presentation.insert("list".into(), Value::Null);
    presentation.insert("indentStart".into(), Value::Number(0.into()));
    presentation.insert("indentEnd".into(), Value::from(0.0));
    presentation.insert("spacingBefore".into(), Value::from(0.0));
    presentation.insert("spacingAfter".into(), Value::from(0.0));
    presentation.insert("lineHeight".into(), Value::from(1.0));

    let style = attrs.get("paragraphStyle").and_then(Value::as_object);
    let known = [
        "align",
        "listType",
        "listLevel",
        "indentLevel",
        "indentRight",
        "spacingBefore",
        "spacingAfter",
        "lineHeight",
        "paragraphStyle",
        "namedStyle",
    ];
    for key in attrs.keys() {
        if !(known.contains(&key.as_str())
            || (kind == "todo" && key == "checked")
            || (kind == "link" && key == "url"))
        {
            return Err(ArtifactMigrationError::UnsupportedBlockAttribute(
                block_id.to_owned(),
                key.clone(),
            ));
        }
    }

    let align = attrs.get("align").and_then(Value::as_str).or_else(|| {
        style
            .and_then(|style| style.get("alignment"))
            .and_then(Value::as_str)
    });
    if let Some(align) = align {
        if !matches!(align, "left" | "center" | "right" | "justify") {
            return Err(ArtifactMigrationError::InvalidBlockPresentation(
                block_id.to_owned(),
                "align 必须是 left、center、right 或 justify".into(),
            ));
        }
        presentation.insert("align".into(), Value::String(align.into()));
    }

    let list_type = attrs.get("listType").and_then(Value::as_str).or_else(|| {
        style
            .and_then(|style| style.get("list"))
            .and_then(Value::as_object)
            .and_then(|list| list.get("kind"))
            .and_then(Value::as_str)
    });
    let list_level = attrs.get("listLevel").and_then(Value::as_u64).or_else(|| {
        style
            .and_then(|style| style.get("list"))
            .and_then(Value::as_object)
            .and_then(|list| list.get("level"))
            .and_then(Value::as_u64)
    });
    if let Some(list_type) = list_type {
        if !matches!(list_type, "bullet" | "ordered") {
            return Err(ArtifactMigrationError::InvalidBlockPresentation(
                block_id.to_owned(),
                "listType 必须是 bullet 或 ordered".into(),
            ));
        }
        let level = list_level.unwrap_or(0);
        if level > 20 {
            return Err(ArtifactMigrationError::InvalidBlockPresentation(
                block_id.to_owned(),
                "listLevel 必须是 0 到 20 的整数".into(),
            ));
        }
        presentation.insert(
            "list".into(),
            serde_json::json!({ "kind": list_type, "level": level }),
        );
    } else if list_level.is_some() {
        return Err(ArtifactMigrationError::InvalidBlockPresentation(
            block_id.to_owned(),
            "listLevel 不能脱离 listType".into(),
        ));
    }

    let indent_start = attrs
        .get("indentLevel")
        .and_then(Value::as_u64)
        .or_else(|| {
            style
                .and_then(|style| style.get("indentLeft"))
                .and_then(Value::as_f64)
                .map(|value| value.round() as u64)
        })
        .unwrap_or(0);
    if indent_start > 20 {
        return Err(ArtifactMigrationError::InvalidBlockPresentation(
            block_id.to_owned(),
            "indentLevel 必须是 0 到 20 的整数".into(),
        ));
    }
    presentation.insert("indentStart".into(), Value::Number(indent_start.into()));

    set_non_negative_number(
        &mut presentation,
        "indentEnd",
        attrs
            .get("indentRight")
            .or_else(|| style.and_then(|style| style.get("indentRight"))),
        block_id,
    )?;
    set_non_negative_number(
        &mut presentation,
        "spacingBefore",
        attrs
            .get("spacingBefore")
            .or_else(|| style.and_then(|style| style.get("spaceBefore"))),
        block_id,
    )?;
    set_non_negative_number(
        &mut presentation,
        "spacingAfter",
        attrs
            .get("spacingAfter")
            .or_else(|| style.and_then(|style| style.get("spaceAfter"))),
        block_id,
    )?;
    set_line_height(
        &mut presentation,
        attrs
            .get("lineHeight")
            .or_else(|| style.and_then(|style| style.get("lineHeight"))),
        block_id,
    )?;

    let named_style = attrs
        .get("namedStyle")
        .or_else(|| style.and_then(|style| style.get("name")))
        .and_then(|value| {
            value
                .as_str()
                .map(|name| serde_json::json!({ "name": name }))
        });
    if let Some(named_style) = named_style {
        presentation.insert("namedStyle".into(), named_style);
    }
    // Materialize the type once here so migration errors identify the block before the whole
    // artifact is deserialized, while leaving the final validation to ArtifactEnvelope.
    serde_json::from_value::<BlockPresentation>(Value::Object(presentation.clone())).map_err(
        |error| {
            ArtifactMigrationError::InvalidBlockPresentation(block_id.to_owned(), error.to_string())
        },
    )?;
    Ok(Value::Object(presentation))
}

fn set_non_negative_number(
    presentation: &mut Map<String, Value>,
    field: &str,
    value: Option<&Value>,
    block_id: &str,
) -> Result<(), ArtifactMigrationError> {
    let Some(value) = value else { return Ok(()) };
    let value = value.as_f64().ok_or_else(|| {
        ArtifactMigrationError::InvalidBlockPresentation(
            block_id.to_owned(),
            format!("{field} 必须是数字"),
        )
    })?;
    if !value.is_finite() || !(0.0..=1_000.0).contains(&value) {
        return Err(ArtifactMigrationError::InvalidBlockPresentation(
            block_id.to_owned(),
            format!("{field} 必须在 0 到 1000 之间"),
        ));
    }
    presentation.insert(field.into(), Value::from(value));
    Ok(())
}

fn set_line_height(
    presentation: &mut Map<String, Value>,
    value: Option<&Value>,
    block_id: &str,
) -> Result<(), ArtifactMigrationError> {
    let Some(value) = value else { return Ok(()) };
    let value = value.as_f64().ok_or_else(|| {
        ArtifactMigrationError::InvalidBlockPresentation(
            block_id.to_owned(),
            "lineHeight 必须是数字".into(),
        )
    })?;
    if !value.is_finite() || !(0.1..=10.0).contains(&value) {
        return Err(ArtifactMigrationError::InvalidBlockPresentation(
            block_id.to_owned(),
            "lineHeight 必须在 0.1 到 10 之间".into(),
        ));
    }
    presentation.insert("lineHeight".into(), Value::from(value));
    Ok(())
}

fn migrate_block_data(
    kind: &str,
    block_id: &str,
    payload: Option<Value>,
) -> Result<Value, ArtifactMigrationError> {
    let Some(payload) = payload.filter(|value| !value.is_null()) else {
        if matches!(kind, "todo" | "link" | "image" | "table" | "code") {
            return Err(ArtifactMigrationError::InvalidBlockShape(
                block_id.to_owned(),
            ));
        }
        return Ok(serde_json::json!({ "type": "none" }));
    };
    let payload = payload
        .as_object()
        .ok_or_else(|| ArtifactMigrationError::InvalidBlockShape(block_id.to_owned()))?;
    let type_id = payload
        .get("type")
        .and_then(Value::as_str)
        .ok_or_else(|| ArtifactMigrationError::InvalidBlockShape(block_id.to_owned()))?;
    let data = payload.get("data").cloned().unwrap_or(Value::Null);
    if matches!(type_id, "image" | "table" | "code" | "todo" | "link") {
        return Ok(Value::Object(Map::from_iter([
            ("type".into(), Value::String(type_id.into())),
            ("data".into(), data),
        ])));
    }
    if matches!(kind, "extension")
        || !matches!(
            kind,
            "paragraph"
                | "heading"
                | "quote"
                | "callout"
                | "divider"
                | "page"
                | "columns"
                | "column"
        )
    {
        return Ok(
            serde_json::json!({ "type": "extension", "data": { "typeId": kind, "raw": payload } }),
        );
    }
    Err(ArtifactMigrationError::InvalidBlockShape(
        block_id.to_owned(),
    ))
}

fn document_data_mut(envelope: &mut Map<String, Value>) -> Option<&mut Map<String, Value>> {
    let payload = envelope.get_mut("payload")?.as_object_mut()?;
    if payload.get("kind")?.as_str()? != "document" {
        return None;
    }
    payload.get_mut("data")?.as_object_mut()
}

/// Convert the retired inline `attrs` object into the strict v3 `style` object. This is an
/// offline-only step; the online parser never reads the old field or keeps a compatibility alias.
fn migrate_inline_styles(block: &mut Value) -> Result<(), ArtifactMigrationError> {
    let block_object = block
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    if let Some(content) = block_object.get_mut("content") {
        migrate_rich_text(content)?;
    }
    if let Some(rows) = block_object
        .get_mut("payload")
        .and_then(Value::as_object_mut)
        .and_then(|payload| payload.get_mut("data"))
        .and_then(Value::as_object_mut)
        .and_then(|data| data.get_mut("rows"))
        .and_then(Value::as_array_mut)
    {
        for row in rows {
            if let Some(cells) = row.get_mut("cells").and_then(Value::as_array_mut) {
                for cell in cells {
                    if let Some(content) = cell.get_mut("content") {
                        migrate_rich_text(content)?;
                    }
                }
            }
        }
    }
    Ok(())
}

fn migrate_rich_text(value: &mut Value) -> Result<(), ArtifactMigrationError> {
    let Some(runs) = value
        .as_object_mut()
        .and_then(|content| content.get_mut("runs"))
        .and_then(Value::as_array_mut)
    else {
        return Ok(());
    };
    for run in runs {
        let run_object = run
            .as_object_mut()
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        let Some(attrs) = run_object.remove("attrs") else {
            continue;
        };
        if run_object.contains_key("style") {
            return Err(ArtifactMigrationError::InvalidEnvelope);
        }
        let attrs = attrs
            .as_object()
            .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
        let mut style = Map::new();
        for (key, value) in attrs {
            let canonical = if key == "backgroundColor" {
                "highlight"
            } else {
                key.as_str()
            };
            if !matches!(
                canonical,
                "bold"
                    | "italic"
                    | "underline"
                    | "strikethrough"
                    | "fontFamily"
                    | "fontSize"
                    | "color"
                    | "highlight"
                    | "verticalAlign"
            ) {
                return Err(ArtifactMigrationError::InvalidEnvelope);
            }
            style.insert(canonical.to_string(), value.clone());
        }
        run_object.insert("style".into(), Value::Object(style));
    }
    Ok(())
}

fn migrate_document_block(value: &mut Value) -> Result<(), ArtifactMigrationError> {
    migrate_inline_styles(value)?;
    let block = value
        .as_object_mut()
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    let block_id = block
        .get("id")
        .and_then(Value::as_str)
        .unwrap_or("<unknown>")
        .to_string();
    let kind = block
        .get("kind")
        .and_then(Value::as_object)
        .and_then(|kind| kind.get("type"))
        .and_then(Value::as_str)
        .ok_or(ArtifactMigrationError::InvalidEnvelope)?;
    match kind {
        "table" => {
            if let Some(data) = block
                .get_mut("payload")
                .and_then(Value::as_object_mut)
                .and_then(|payload| payload.get_mut("data"))
                .and_then(Value::as_object_mut)
            {
                data.entry("mergedRanges")
                    .or_insert_with(|| Value::Array(Vec::new()));
            }
        }
        "todo" => {
            if block.get("payload").is_none() || block.get("payload").is_some_and(Value::is_null) {
                let checked = match block
                    .get_mut("attrs")
                    .and_then(Value::as_object_mut)
                    .and_then(|attrs| attrs.remove("checked"))
                {
                    None => false,
                    Some(Value::Bool(checked)) => checked,
                    Some(_) => return Err(ArtifactMigrationError::InvalidTodoChecked(block_id)),
                };
                block.insert(
                    "payload".into(),
                    serde_json::json!({ "type": "todo", "data": { "checked": checked } }),
                );
            }
        }
        "code" => {
            // Early v1 code blocks did not persist a configuration payload at all.  This is
            // an offline-only normalization: materialize the canonical defaults before the
            // strict v4 converter runs.  The online v4 schema remains strict and still rejects
            // a code block whose data envelope is missing.
            if block.get("payload").is_none() || block.get("payload").is_some_and(Value::is_null) {
                let config = serde_json::to_value(crate::CodeBlockConfig::default())?;
                block.insert(
                    "payload".into(),
                    serde_json::json!({ "type": "code", "data": config }),
                );
            }
        }
        "link"
            if block.get("payload").is_none()
                || block.get("payload").is_some_and(Value::is_null) =>
        {
            let url = block
                .get_mut("attrs")
                .and_then(Value::as_object_mut)
                .and_then(|attrs| attrs.remove("url"))
                .and_then(|url| url.as_str().map(str::to_owned))
                .filter(|url| !url.trim().is_empty())
                .ok_or(ArtifactMigrationError::MissingLinkTarget(block_id))?;
            block.insert(
                "payload".into(),
                serde_json::json!({ "type": "link", "data": { "url": url } }),
            );
        }
        _ => {}
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn new_blank_alignment_and_spacing_are_not_applied_to_existing_documents() {
        use crate::{DocumentModel, ParagraphSpacing};
        let blank = DocumentModel::blank();
        blank.validate().unwrap();
        let p = &blank.blocks[0].presentation;
        assert_eq!(p.align, crate::BlockAlignment::Justify);
        assert!(!p.word_break);
        assert_eq!(
            DocumentModel::empty().blocks[0].presentation.align,
            crate::BlockAlignment::Left
        );
        assert_eq!(
            (p.spacing_before, p.spacing_after),
            (ParagraphSpacing::Pixels(4.), ParagraphSpacing::Pixels(4.))
        );
        let old = ArtifactEnvelope::new(
            "old",
            crate::ArtifactPayload::Document(DocumentModel::empty()),
        );
        let mut raw = serde_json::to_value(&old).unwrap();
        raw["schemaVersion"] = 24.into();
        assert_eq!(migrate_artifact_v24_to_v25(raw).unwrap(), old);
    }

    #[test]
    fn v35_preserves_blocking_rules_and_rejects_preseeded_validation_flags() {
        let current = ArtifactEnvelope::new(
            "prior",
            crate::ArtifactPayload::Spreadsheet(crate::SpreadsheetModel {
                sheets: vec![crate::SheetModel {
                    id: "s".into(),
                    name: "Sheet".into(),
                    ..Default::default()
                }],
                ..Default::default()
            }),
        );
        let mut raw = serde_json::to_value(&current).unwrap();
        raw["schemaVersion"] = 35.into();
        raw["payload"]["data"]["sheets"][0]["metadata"]["dataValidations"] = serde_json::json!([{
            "id":"r","range":{"startRow":0,"endRow":2,"startColumn":1,"endColumn":1},
            "kind":{"type":"list","value":["01","02"]}
        }]);
        let migrated = migrate_artifact_v35_to_v36(raw.clone()).unwrap();
        let crate::ArtifactPayload::Spreadsheet(book) = migrated.payload else {
            panic!()
        };
        let rule = &book.sheets[0].metadata.data_validations[0];
        assert!(!rule.multiple && !rule.warning_only);
        for flag in ["multiple", "warningOnly"] {
            let mut invalid = raw.clone();
            invalid["payload"]["data"]["sheets"][0]["metadata"]["dataValidations"][0][flag] =
                true.into();
            assert!(migrate_artifact_v35_to_v36(invalid).is_err());
        }
    }

    #[test]
    fn v34_does_not_infer_wrapping_or_trust_future_image_fields() {
        let mut doc = crate::DocumentModel::blank();
        let image = &mut doc.blocks[0];
        image.kind = crate::DocumentBlockKind::Image;
        image.content = None;
        image.data = serde_json::from_value(serde_json::json!({
            "type":"image","data":{"assetId":"fixture","placement":{"offsetX":42,"offsetY":12}}
        }))
        .unwrap();
        let current = ArtifactEnvelope::new("prior", crate::ArtifactPayload::Document(doc));
        let mut raw = serde_json::to_value(&current).unwrap();
        assert!(migrate_artifact_v34_to_v35(raw.clone()).is_err());
        raw["schemaVersion"] = 34.into();
        assert_eq!(migrate_artifact_v34_to_v35(raw.clone()).unwrap(), current);
        raw["payload"]["data"]["blocks"][0]["data"]["data"]["placement"]["wrapSide"] =
            "left".into();
        assert!(matches!(
            migrate_artifact_v34_to_v35(raw),
            Err(ArtifactMigrationError::InvalidEnvelope)
        ));
    }

    #[test]
    fn v26_preserves_simple_marks_and_case_sensitive_text() {
        let mut doc = crate::DocumentModel::blank();
        doc.blocks[0].content = Some(crate::RichText {
            text: "Aa".into(),
            runs: vec![crate::InlineRun {
                start: 0,
                end: 2,
                style: crate::InlineStyle {
                    strikethrough: true,
                    underline: true,
                    ..Default::default()
                },
            }],
        });
        let expected = ArtifactEnvelope::new("prior", crate::ArtifactPayload::Document(doc));
        let mut raw = serde_json::to_value(&expected).unwrap();
        assert!(migrate_artifact_v33_to_v34(raw.clone()).is_err());
        raw["schemaVersion"] = 33.into();
        assert_eq!(migrate_artifact_v33_to_v34(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v32_to_v33(raw.clone()).is_err());
        raw["schemaVersion"] = 32.into();
        assert_eq!(migrate_artifact_v32_to_v33(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v31_to_v32(raw.clone()).is_err());
        raw["schemaVersion"] = 31.into();
        assert_eq!(migrate_artifact_v31_to_v32(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v30_to_v31(raw.clone()).is_err());
        raw["schemaVersion"] = 30.into();
        assert_eq!(migrate_artifact_v30_to_v31(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v29_to_v30(raw.clone()).is_err());
        raw["schemaVersion"] = 29.into();
        assert_eq!(migrate_artifact_v29_to_v30(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v28_to_v29(raw.clone()).is_err());
        raw["schemaVersion"] = 28.into();
        assert_eq!(migrate_artifact_v28_to_v29(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v27_to_v28(raw.clone()).is_err());
        raw["schemaVersion"] = 27.into();
        assert_eq!(migrate_artifact_v27_to_v28(raw.clone()).unwrap(), expected);
        assert!(migrate_artifact_v26_to_v27(raw.clone()).is_err());
        raw["schemaVersion"] = 26.into();
        assert_eq!(migrate_artifact_v26_to_v27(raw).unwrap(), expected);
    }

    #[test]
    fn v25_preserves_gaps_without_introducing_a_line_alignment_override() {
        let mut doc = crate::DocumentModel::blank();
        doc.blocks[0].presentation.indent_start = -0.5;
        doc.blocks[0].presentation.spacing_before =
            crate::ParagraphSpacing::Relative(crate::SpacingRule::Auto);
        let expected = ArtifactEnvelope::new("prior", crate::ArtifactPayload::Document(doc));
        let mut raw = serde_json::to_value(&expected).unwrap();
        assert!(migrate_artifact_v25_to_v26(raw.clone()).is_err());
        raw["schemaVersion"] = 25.into();
        assert_eq!(migrate_artifact_v25_to_v26(raw.clone()).unwrap(), expected);
        raw["payload"]["data"]["blocks"][0]["presentation"]["textAlignment"] = "top".into();
        assert!(migrate_artifact_v25_to_v26(raw).is_err());
    }

    #[test]
    fn v24_keeps_existing_units_and_rejects_new_measurements() {
        let mut doc = crate::DocumentModel::empty();
        doc.blocks[0].presentation.indent_start = 2.;
        doc.blocks[0].presentation.spacing_after = crate::ParagraphSpacing::Pixels(10.);
        let expected = ArtifactEnvelope::new("prior", crate::ArtifactPayload::Document(doc));
        let mut raw = serde_json::to_value(&expected).unwrap();
        raw["schemaVersion"] = 24.into();
        raw["payload"]["data"]["blocks"][0]["presentation"]["indentStart"] = 2.into();
        assert_eq!(migrate_artifact_v24_to_v25(raw.clone()).unwrap(), expected);
        for (name, v) in [
            ("indentStart", serde_json::json!(1.5)),
            ("indentEnd", (-1).into()),
            ("spacingAfter", "auto".into()),
            ("spacingBefore", serde_json::json!({"lineHundredths":50})),
        ] {
            let mut bad = raw.clone();
            bad["payload"]["data"]["blocks"][0]["presentation"][name] = v;
            assert!(migrate_artifact_v24_to_v25(bad).is_err());
        }
    }

    #[test]
    fn v23_keeps_heading_inheritance_and_rejects_new_keys() {
        let mut doc = crate::DocumentModel::empty();
        doc.blocks[0].kind = crate::DocumentBlockKind::Heading { level: 8 };
        doc.blocks[0].presentation.keep_next = Some(true);
        let expected = ArtifactEnvelope::new("prior", crate::ArtifactPayload::Document(doc));
        let mut raw = serde_json::to_value(&expected).unwrap();
        assert!(migrate_artifact_v23_to_v24(raw.clone()).is_err());
        raw["schemaVersion"] = 23.into();
        assert_eq!(migrate_artifact_v23_to_v24(raw.clone()).unwrap(), expected);
        raw["payload"]["data"]["blocks"][0]["presentation"]["outlineLevel"] = 0.into();
        assert!(migrate_artifact_v23_to_v24(raw).is_err());
    }

    #[test]
    fn v20_preserves_off_grid_spacing_and_existing_underline_styles() {
        let mut doc = crate::DocumentModel::empty();
        doc.blocks[0].content = Some(crate::RichText {
            text: "字".into(),
            runs: vec![crate::InlineRun {
                start: 0,
                end: 1,
                style: crate::InlineStyle {
                    underline: true,
                    underline_style: Some(crate::UnderlineStyle::Wavy),
                    letter_spacing: Some(-0.5),
                    char_scale: Some(85),
                    ..Default::default()
                },
            }],
        });
        let mut expected = ArtifactEnvelope::new("prior", crate::ArtifactPayload::Document(doc));
        expected.revision = 17;
        let mut raw = serde_json::to_value(&expected).unwrap();
        assert!(migrate_artifact_v20_to_v21(raw.clone()).is_err());
        raw["schemaVersion"] = 20.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(raw.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v20_to_v21(raw).unwrap(), expected);
    }

    #[test]
    fn v19_text_does_not_gain_web_links() {
        let deck: crate::presentation_v5::Deck = serde_json::from_str(include_str!(
            "../../../fixtures/presentation/v5/minimal-deck.json"
        ))
        .unwrap();
        let mut raw = serde_json::to_value(ArtifactEnvelope::new(
            "ppt",
            crate::ArtifactPayload::Presentation(deck),
        ))
        .unwrap();
        raw["schemaVersion"] = 19.into();
        let body =
            &mut raw["payload"]["data"]["slides"][0]["nodes"][0]["kind"]["data"]["frame"]["body"];
        *body = serde_json::to_value(crate::presentation_v5::PresentationRichText::plain(
            "https://example.org/",
        ))
        .unwrap();
        let migrated = migrate_artifact_v19_to_v20(raw.clone()).unwrap();
        let mut expected = raw.clone();
        expected["schemaVersion"] = CURRENT_SCHEMA_VERSION.into();
        assert_eq!(serde_json::to_value(migrated).unwrap(), expected);
        raw["payload"]["data"]["slides"][0]["nodes"][0]["kind"]["data"]["frame"]["body"]["runs"] = serde_json::json!([{"start":0,"end":20,"style":{"link":{"url":"https://example.org/"}}}]);
        assert!(migrate_artifact_v19_to_v20(raw).is_err());
    }

    #[test]
    fn v18_footer_text_is_never_promoted_to_a_field() {
        let deck: crate::presentation_v5::Deck = serde_json::from_str(include_str!(
            "../../../fixtures/presentation/v5/minimal-deck.json"
        ))
        .unwrap();
        let mut raw = serde_json::to_value(ArtifactEnvelope::new(
            "ppt",
            crate::ArtifactPayload::Presentation(deck),
        ))
        .unwrap();
        raw["schemaVersion"] = 18.into();
        raw["revision"] = 42.into();
        let node = &mut raw["payload"]["data"]["slides"][0]["nodes"][0];
        node["name"] = "页脚".into();
        node["kind"]["data"]["frame"]["body"] = serde_json::to_value(
            crate::presentation_v5::PresentationRichText::plain("第 1 页"),
        )
        .unwrap();
        let migrated = migrate_artifact_v18_to_v19(raw.clone()).unwrap();
        let mut expected = raw.clone();
        expected["schemaVersion"] = CURRENT_SCHEMA_VERSION.into();
        assert_eq!(serde_json::to_value(migrated).unwrap(), expected);
        raw["payload"]["data"]["slides"][0]["nodes"][0]["kind"]["data"]["slideNumber"] =
            serde_json::json!({"start":2,"end":3});
        assert!(migrate_artifact_v18_to_v19(raw).is_err());
    }

    #[test]
    fn v11_ordinary_snapshots_upgrade_without_changing_domain_data_or_revision() {
        let mut artifact = ArtifactEnvelope::new(
            "prior",
            crate::ArtifactPayload::Document(crate::DocumentModel::empty()),
        );
        artifact.revision = 17;
        let mut old = serde_json::to_value(&artifact).unwrap();
        old["schemaVersion"] = 11.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(old.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v11_to_v12(old.clone()).unwrap(), artifact);
        assert!(migrate_artifact_v12_to_v13(old.clone()).is_err());
        old["schemaVersion"] = 12.into();
        assert_eq!(migrate_artifact_v12_to_v13(old.clone()).unwrap(), artifact);
        assert!(migrate_artifact_v13_to_v14(old.clone()).is_err());
        old["schemaVersion"] = 13.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(old.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v13_to_v14(old.clone()).unwrap(), artifact);
        assert!(migrate_artifact_v14_to_v15(old.clone()).is_err());
        old["schemaVersion"] = 14.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(old.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v14_to_v15(old.clone()).unwrap(), artifact);
        assert!(migrate_artifact_v15_to_v16(old.clone()).is_err());
        old["schemaVersion"] = 15.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(old.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v15_to_v16(old.clone()).unwrap(), artifact);
        assert!(migrate_artifact_v16_to_v17(old.clone()).is_err());
        old["schemaVersion"] = 16.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(old.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v16_to_v17(old.clone()).unwrap(), artifact);
        assert!(migrate_artifact_v17_to_v18(old.clone()).is_err());
        old["schemaVersion"] = 17.into();
        assert!(serde_json::from_value::<ArtifactEnvelope>(old.clone())
            .unwrap()
            .validate()
            .is_err());
        assert_eq!(migrate_artifact_v17_to_v18(old).unwrap(), artifact);
    }

    #[test]
    fn v11_opaque_attachment_names_stay_extensions_and_do_not_create_asset_references() {
        use crate::AssetReferenceSource;
        for old_kind in [
            serde_json::json!({ "type": "attachment", "vendor": { "rev": 3 } }),
            serde_json::json!({ "type": "unknown", "typeId": "attachment", "raw": ["custom"] }),
        ] {
            let mut raw = serde_json::to_value(ArtifactEnvelope::new(
                "legacy",
                crate::ArtifactPayload::Document(crate::DocumentModel::empty()),
            ))
            .unwrap();
            raw["schemaVersion"] = 11.into();
            let payload =
                serde_json::json!({ "assetId": "vendor-private", "arbitrary": [false, null] });
            let block = &mut raw["payload"]["data"]["blocks"][0];
            block["kind"] = old_kind.clone();
            block["data"] = serde_json::json!({ "type": "extension", "data": { "typeId": "attachment", "raw": payload } });
            let migrated = migrate_artifact_v11_to_v12(raw).unwrap();
            let crate::ArtifactPayload::Document(ref document) = migrated.payload else {
                panic!("document")
            };
            assert!(document.asset_references().is_empty());
            let encoded = serde_json::to_value(&migrated).unwrap();
            let block = &encoded["payload"]["data"]["blocks"][0];
            assert_eq!(block["kind"]["originalKind"], old_kind);
            assert_eq!(block["data"]["data"]["raw"], payload);
            assert_eq!(
                serde_json::from_value::<ArtifactEnvelope>(encoded).unwrap(),
                migrated
            );
        }
    }

    #[test]
    fn migrates_todo_and_link_data_without_runtime_fallback() {
        let raw = serde_json::json!({
            "format": "open-office-artifact",
            "schemaVersion": 1,
            "artifactId": "doc-1",
            "revision": 4,
            "kind": "document",
            "payload": {
                "kind": "document",
                "data": {
                    "root": ["todo", "link"],
                    "blocks": [
                        { "id": "todo", "kind": { "type": "todo" }, "attrs": { "checked": true }, "content": { "text": "ship", "runs": [] }, "children": [] },
                        { "id": "link", "kind": { "type": "link" }, "attrs": { "url": "https://openoffice.example" }, "content": { "text": "Open Office", "runs": [] }, "children": [] }
                    ],
                    "pageSetup": null
                }
            }
        });

        let migrated = migrate_artifact_v1_to_v3(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("expected document");
        };
        let wire = serde_json::to_value(&document).unwrap();
        assert!(wire["blocks"][0].get("attrs").is_none());
        assert!(wire["blocks"][0].get("payload").is_none());
        assert!(matches!(document.blocks[0].data, crate::BlockData::Todo(_)));
        assert!(matches!(document.blocks[1].data, crate::BlockData::Link(_)));
    }

    #[test]
    fn migrates_inline_attrs_to_strict_style_once() {
        let raw = serde_json::json!({
            "format": "open-office-artifact",
            "schemaVersion": 1,
            "artifactId": "doc-inline",
            "revision": 0,
            "kind": "document",
            "payload": { "kind": "document", "data": {
                "root": ["p"],
                "blocks": [{ "id": "p", "kind": { "type": "paragraph" }, "attrs": {},
                    "content": { "text": "hi", "runs": [{ "start": 0, "end": 2,
                        "attrs": { "bold": true, "backgroundColor": "#fff2ac" } }] },
                    "children": [] }], "pageSetup": null
            }}
        });
        let migrated = migrate_artifact_v1_to_v3(raw).unwrap();
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("expected document")
        };
        let run = document.blocks[0].content.as_ref().unwrap().runs[0].clone();
        assert!(run.style.bold);
        assert_eq!(run.style.highlight.as_deref(), Some("#fff2ac"));
        let wire = serde_json::to_value(run).unwrap();
        assert!(wire.get("attrs").is_none());
        assert_eq!(wire["style"]["highlight"], "#fff2ac");
    }

    #[test]
    fn materializes_defaults_for_legacy_code_without_payload() {
        let raw = serde_json::json!({
            "format": "open-office-artifact",
            "schemaVersion": 1,
            "artifactId": "doc-code-v1",
            "revision": 1,
            "kind": "document",
            "payload": { "kind": "document", "data": {
                "root": ["code"],
                "blocks": [{
                    "id": "code",
                    "kind": { "type": "code" },
                    "attrs": {},
                    "content": { "text": "fn main() {}", "runs": [] },
                    "children": [],
                    "payload": null
                }],
                "pageSetup": null
            }}
        });

        let migrated = migrate_artifact_v1_to_v3(raw).unwrap();
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("expected document")
        };
        let crate::BlockData::Code(config) = &document.blocks[0].data else {
            panic!("expected code data")
        };
        assert_eq!(config, &crate::CodeBlockConfig::default());
    }

    #[test]
    fn migrates_v2_table_merge_ranges_without_runtime_fallback() {
        let raw = serde_json::json!({
            "format": "open-office-artifact",
            "schemaVersion": 2,
            "artifactId": "doc-1",
            "revision": 4,
            "kind": "document",
            "payload": { "kind": "document", "data": { "root": ["table"], "blocks": [{
                "id": "table", "kind": { "type": "table" }, "attrs": {}, "content": null, "children": [],
                "payload": { "type": "table", "data": { "columns": [{ "id": "c-1", "width": null }, { "id": "c-2", "width": null }], "rows": [{ "id": "r-1", "cells": [{ "id": "a", "content": { "text": "A", "runs": [] } }, { "id": "b", "content": { "text": "B", "runs": [] } }]}] } }
            }], "pageSetup": null } }
        });
        let migrated = migrate_artifact_v2_to_v3(raw).unwrap();
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("expected document")
        };
        let crate::BlockData::Table(table) = &document.blocks[0].data else {
            panic!("expected table")
        };
        assert!(table.merged_ranges.is_empty());
    }

    #[test]
    fn migrates_v3_block_attrs_and_payload_to_strict_v4_shape() {
        let raw = serde_json::json!({
            "format": "open-office-artifact",
            "schemaVersion": 3,
            "artifactId": "doc-v3",
            "revision": 7,
            "kind": "document",
            "payload": { "kind": "document", "data": {
                "root": ["p", "future"],
                "blocks": [
                    { "id": "p", "kind": { "type": "paragraph" },
                      "attrs": { "align": "center", "listType": "ordered", "listLevel": 2, "lineHeight": 1.5 },
                      "content": { "text": "hello", "runs": [] }, "children": [] },
                    { "id": "future", "kind": { "type": "future.widget", "provider": "demo" },
                      "attrs": {}, "content": null, "children": [], "payload": { "type": "future.widget", "data": { "answer": 42 } } }
                ], "pageSetup": null
            }}
        });
        let migrated = migrate_artifact_v3_to_v4(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("expected document")
        };
        assert_eq!(
            document.blocks[0].presentation.align,
            crate::BlockAlignment::Center
        );
        assert_eq!(
            document.blocks[0].presentation.list.as_ref().unwrap().level,
            2
        );
        assert_eq!(
            document.blocks[0].presentation.line_height,
            crate::LineHeight::Multiple(1.5)
        );
        let crate::BlockData::Extension(extension) = &document.blocks[1].data else {
            panic!("expected extension")
        };
        assert_eq!(extension.type_id, "future.widget");
        assert_eq!(extension.raw["data"]["answer"], 42);
        let wire = serde_json::to_value(&document).unwrap();
        assert!(wire["blocks"][0].get("attrs").is_none());
        assert!(wire["blocks"][0].get("payload").is_none());
        assert!(wire["blocks"][0].get("presentation").is_some());
        assert!(wire["blocks"][0].get("data").is_some());
        let round_trip: crate::DocumentModel = serde_json::from_value(wire).unwrap();
        assert_eq!(round_trip, document);
    }

    #[test]
    fn rejects_ambiguous_v3_shape_and_unknown_attrs_without_guessing() {
        let raw = serde_json::json!({
            "format": "open-office-artifact", "schemaVersion": 3,
            "artifactId": "doc-v3", "revision": 0, "kind": "document",
            "payload": { "kind": "document", "data": {
                "root": ["p"], "blocks": [{
                    "id": "p", "kind": { "type": "paragraph" }, "attrs": { "madeUp": true },
                    "presentation": { "align": "left" }, "content": null, "children": [], "payload": null
                }], "pageSetup": null
            }}
        });
        assert!(matches!(
            migrate_artifact_v3_to_v4(raw),
            Err(ArtifactMigrationError::InvalidBlockShape(_))
        ));

        let raw = serde_json::json!({
            "format": "open-office-artifact", "schemaVersion": 3,
            "artifactId": "doc-v3", "revision": 0, "kind": "document",
            "payload": { "kind": "document", "data": {
                "root": ["p"], "blocks": [{
                    "id": "p", "kind": { "type": "paragraph" }, "attrs": { "madeUp": true },
                    "content": null, "children": [], "payload": null
                }], "pageSetup": null
            }}
        });
        assert!(matches!(
            migrate_artifact_v3_to_v4(raw),
            Err(ArtifactMigrationError::UnsupportedBlockAttribute(_, _))
        ));
    }

    #[test]
    fn promotes_a_strict_v4_document_without_online_dual_read() {
        let current = crate::ArtifactEnvelope::new(
            "doc-v4",
            crate::ArtifactPayload::Document(crate::DocumentModel::default()),
        );
        let mut raw = serde_json::to_value(current).unwrap();
        raw["schemaVersion"] = serde_json::json!(4);
        let migrated = migrate_artifact_v4_to_v5(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        assert_eq!(migrated.kind, crate::ArtifactKind::Document);

        let presentation = serde_json::json!({
            "format": "open-office-artifact", "schemaVersion": 4,
            "artifactId": "deck-v4", "revision": 1, "kind": "presentation",
            "payload": { "kind": "presentation", "data": {} }
        });
        assert!(matches!(
            migrate_artifact_v4_to_v5(presentation),
            Err(ArtifactMigrationError::PresentationRequiresDedicatedMigration)
        ));
    }

    #[test]
    fn migrates_v5_mindmap_to_typed_v6_defaults() {
        let raw = serde_json::json!({
            "format": "open-office-artifact", "schemaVersion": 5,
            "artifactId": "map-v5", "revision": 9, "kind": "mindmap",
            "payload": { "kind": "mindmap", "data": {
                "root": "root",
                "nodes": [{
                    "id": "root", "parentId": null, "content": null,
                    "attrs": {}, "collapsed": false
                }],
                "edges": []
            }}
        });
        let migrated = migrate_artifact_v5_to_v6(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Mindmap(model) = migrated.payload else {
            panic!("expected mindmap")
        };
        assert_eq!(model.settings, MindmapSettings::default());
        assert_eq!(model.nodes[0].style, MindmapNodeStyle::default());
    }

    #[test]
    fn migrates_v6_document_to_typed_v7_page_semantics() {
        let current = crate::ArtifactEnvelope::new(
            "doc-v6",
            crate::ArtifactPayload::Document(crate::DocumentModel::empty()),
        );
        let mut raw = serde_json::to_value(current).unwrap();
        raw["schemaVersion"] = serde_json::json!(6);
        raw["payload"]["data"]
            .as_object_mut()
            .unwrap()
            .remove("pageSemantics");
        let migrated = migrate_artifact_v6_to_v7(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Document(document) = migrated.payload else {
            panic!("expected document")
        };
        assert_eq!(
            document.page_semantics,
            crate::DocumentPageSemantics::default()
        );
    }

    #[test]
    fn migrates_v7_spreadsheet_to_typed_v8_named_ranges() {
        let current = crate::ArtifactEnvelope::new(
            "sheet-v7",
            crate::ArtifactPayload::Spreadsheet(crate::SpreadsheetModel::default()),
        );
        let mut raw = serde_json::to_value(current).unwrap();
        raw["schemaVersion"] = serde_json::json!(7);
        raw["payload"]["data"]["metadata"]
            .as_object_mut()
            .unwrap()
            .remove("namedRanges");
        let migrated = migrate_artifact_v7_to_v8(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Spreadsheet(spreadsheet) = migrated.payload else {
            panic!("expected spreadsheet")
        };
        assert!(spreadsheet.metadata.named_ranges.is_empty());
    }

    #[test]
    fn migrates_v8_presentation_to_typed_paragraph_ranges() {
        let mut deck: Value = serde_json::from_str(include_str!(
            "../../../fixtures/presentation/v5/minimal-deck.json"
        ))
        .unwrap();
        deck["slides"][0]["nodes"][0]["kind"]["data"]["frame"]["body"]
            .as_object_mut()
            .unwrap()
            .remove("paragraphs");
        let raw = serde_json::json!({
            "format": "open-office-artifact", "schemaVersion": 8,
            "artifactId": "deck-v8", "revision": 0, "kind": "presentation",
            "payload": { "kind": "presentation", "data": deck }
        });
        let migrated = migrate_artifact_v8_to_v9(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Presentation(deck) = migrated.payload else {
            panic!("expected presentation")
        };
        let crate::presentation_v5::SceneNodeKind::Text(text) = &deck.slides[0].nodes[0].kind
        else {
            panic!("expected text")
        };
        assert_eq!(text.frame.body.paragraphs.len(), 1);
        assert_eq!(
            (
                text.frame.body.paragraphs[0].start,
                text.frame.body.paragraphs[0].end
            ),
            (0, 5)
        );
    }

    #[test]
    fn presentation_v9_migration_preserves_opaque_extension_payloads() {
        let mut deck: Value = serde_json::from_str(include_str!(
            "../../../fixtures/presentation/v5/minimal-deck.json"
        ))
        .unwrap();
        deck["slides"][0]["nodes"]
            .as_array_mut()
            .unwrap()
            .push(serde_json::json!({
                "id": "extension-1", "parentId": null, "orderKey": "z", "name": null,
                "altText": null, "layoutPlaceholderId": null,
                "transform": { "x": 0, "y": 0, "width": 10, "height": 10, "rotation": 0 },
                "visible": true, "locked": false, "opacity": 1,
                "kind": { "type": "extension", "data": {
                    "namespace": "example", "version": "1", "typeId": "opaque",
                    "data": { "text": "private", "runs": [] }
                }}
            }));
        let raw = serde_json::json!({
            "format": "open-office-artifact", "schemaVersion": 8,
            "artifactId": "deck-extension-v8", "revision": 0, "kind": "presentation",
            "payload": { "kind": "presentation", "data": deck }
        });
        let migrated = migrate_artifact_v8_to_v9(raw).unwrap();
        let crate::ArtifactPayload::Presentation(deck) = migrated.payload else {
            panic!("expected presentation")
        };
        let crate::presentation_v5::SceneNodeKind::Extension(extension) = &deck.slides[0]
            .nodes
            .iter()
            .find(|node| node.id == "extension-1")
            .expect("extension node")
            .kind
        else {
            panic!("expected extension")
        };
        assert_eq!(
            serde_json::to_value(&extension.data).unwrap(),
            serde_json::json!({ "text": "private", "runs": [] })
        );
    }

    #[test]
    fn migrates_v9_mindmap_to_typed_advanced_entity_collections() {
        let artifact = crate::ArtifactEnvelope::new(
            "mindmap-v9",
            crate::ArtifactPayload::Mindmap(crate::MindmapModel::default()),
        );
        let mut raw = serde_json::to_value(artifact).unwrap();
        raw["schemaVersion"] = Value::Number(9.into());
        let data = raw["payload"]["data"].as_object_mut().unwrap();
        data.remove("summaries");
        data.remove("boundaries");
        data.remove("formulas");
        let migrated = migrate_artifact_v9_to_v10(raw).unwrap();
        assert_eq!(migrated.schema_version, CURRENT_SCHEMA_VERSION);
        let crate::ArtifactPayload::Mindmap(model) = migrated.payload else {
            panic!("expected mindmap")
        };
        assert!(model.summaries.is_empty());
        assert!(model.boundaries.is_empty());
        assert!(model.formulas.is_empty());
    }
}
