//! open-office 的版本化 Artifact schema。
//!
//! 这里故意不依赖 Canvas、DOM、WASM 或具体编辑器。它只描述可持久化、可同步、可迁移
//! 的数据结构。Document 使用 Block Tree；Spreadsheet、Presentation、Mindmap、Whiteboard
//! 使用各自的模型，避免把所有产品错误地抽象成 Paragraph 或 Block。

mod smart_table;
pub use smart_table::*;
mod pivot;
pub use pivot::*;
mod whiteboard_cards;
pub use web_link as whiteboard_web_link;
mod document_references;
pub use document_references::*;

use std::collections::{BTreeMap, HashMap, HashSet};

use serde::de::{self, Deserializer};
use serde::ser::Serializer;
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value};

pub mod font_family;
mod migration;
/// Offline v4 → v5 Presentation compiler. It is an import/migration boundary only; online
/// snapshots accept the v5 Deck and reject retired v4 presentation payloads.
pub mod presentation_migration;
/// The canonical v5 Presentation schema. It is the only Presentation payload accepted by an
/// online Artifact envelope; legacy v4 scene graph data is parsed exclusively by the offline
/// migration compiler above.
pub mod presentation_v5;

pub use migration::{
    migrate_artifact_v10_to_v11, migrate_artifact_v11_to_v12, migrate_artifact_v12_to_v13,
    migrate_artifact_v13_to_v14, migrate_artifact_v14_to_v15, migrate_artifact_v15_to_v16,
    migrate_artifact_v16_to_v17, migrate_artifact_v17_to_v18, migrate_artifact_v18_to_v19,
    migrate_artifact_v19_to_v20, migrate_artifact_v1_to_v3, migrate_artifact_v20_to_v21,
    migrate_artifact_v21_to_v22, migrate_artifact_v22_to_v23, migrate_artifact_v23_to_v24,
    migrate_artifact_v24_to_v25, migrate_artifact_v25_to_v26, migrate_artifact_v26_to_v27,
    migrate_artifact_v27_to_v28, migrate_artifact_v28_to_v29, migrate_artifact_v29_to_v30,
    migrate_artifact_v2_to_v3, migrate_artifact_v30_to_v31, migrate_artifact_v31_to_v32,
    migrate_artifact_v32_to_v33, migrate_artifact_v33_to_v34, migrate_artifact_v34_to_v35,
    migrate_artifact_v35_to_v36, migrate_artifact_v3_to_v4, migrate_artifact_v4_to_v5,
    migrate_artifact_v5_to_v6, migrate_artifact_v6_to_v7, migrate_artifact_v7_to_v8,
    migrate_artifact_v8_to_v9, migrate_artifact_v9_to_v10, ArtifactMigrationError,
};

pub type ArtifactId = String;
pub type BlockId = String;
pub type ElementId = String;
pub type AssetId = String;

/// 持久化 schema 版本，与服务端 revision、协同 clock 完全分离。
pub const CURRENT_SCHEMA_VERSION: u16 = 36;

/// 所有可编辑内容共享的外层信封。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ArtifactEnvelope {
    pub format: String,
    pub schema_version: u16,
    pub artifact_id: ArtifactId,
    pub revision: u64,
    pub kind: ArtifactKind,
    pub payload: ArtifactPayload,
}

impl ArtifactEnvelope {
    pub fn new(artifact_id: impl Into<ArtifactId>, payload: ArtifactPayload) -> Self {
        let kind = payload.kind();
        Self {
            format: "open-office-artifact".into(),
            schema_version: CURRENT_SCHEMA_VERSION,
            artifact_id: artifact_id.into(),
            revision: 0,
            kind,
            payload,
        }
    }

    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        if self.format != "open-office-artifact" {
            return Err(SchemaValidationError::UnsupportedFormat(
                self.format.clone(),
            ));
        }
        if self.schema_version != CURRENT_SCHEMA_VERSION {
            return Err(SchemaValidationError::UnsupportedSchemaVersion(
                self.schema_version,
            ));
        }
        if self.artifact_id.trim().is_empty() {
            return Err(SchemaValidationError::EmptyId("artifactId"));
        }
        if self.kind != self.payload.kind() {
            return Err(SchemaValidationError::KindMismatch {
                envelope: self.kind,
                payload: self.payload.kind(),
            });
        }
        self.payload.validate()
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, schemars::JsonSchema)]
#[serde(rename_all = "camelCase")]
pub enum ArtifactKind {
    Document,
    Spreadsheet,
    Presentation,
    Mindmap,
    Whiteboard,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "kind", content = "data", rename_all = "camelCase")]
pub enum ArtifactPayload {
    Document(DocumentModel),
    Spreadsheet(SpreadsheetModel),
    Presentation(presentation_v5::Deck),
    Mindmap(MindmapModel),
    Whiteboard(WhiteboardModel),
}

impl ArtifactPayload {
    pub fn kind(&self) -> ArtifactKind {
        match self {
            Self::Document(_) => ArtifactKind::Document,
            Self::Spreadsheet(_) => ArtifactKind::Spreadsheet,
            Self::Presentation(_) => ArtifactKind::Presentation,
            Self::Mindmap(_) => ArtifactKind::Mindmap,
            Self::Whiteboard(_) => ArtifactKind::Whiteboard,
        }
    }

    fn validate(&self) -> Result<(), SchemaValidationError> {
        match self {
            Self::Document(document) => document.validate(),
            Self::Spreadsheet(sheet) => sheet.validate(),
            Self::Presentation(deck) => deck.validate(),
            Self::Mindmap(map) => map.validate(),
            Self::Whiteboard(board) => board.validate(),
        }
    }

    /// Returns the complete immutable asset closure declared by this payload.
    /// Duplicate occurrences are retained so persistence can rebuild an exact
    /// reference count without knowing any domain-specific model shape.
    pub fn asset_references(&self) -> Vec<AssetReference> {
        match self {
            Self::Document(model) => model.asset_references(),
            Self::Spreadsheet(model) => model.asset_references(),
            Self::Presentation(model) => model.asset_references(),
            Self::Mindmap(model) => model.asset_references(),
            Self::Whiteboard(model) => model.asset_references(),
        }
    }
}

/// One binary object referenced by a canonical Artifact payload. Only models
/// that persist an authoritative digest or MIME type populate those fields;
/// the server verifies every populated expectation in the same transaction
/// that advances the snapshot and rebuilds reference counts.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AssetReference {
    pub asset_id: AssetId,
    pub expected_checksum: Option<String>,
    pub expected_content_type: Option<String>,
    /// An empty list leaves the type unconstrained. Never serialized in a snapshot.
    pub allowed_content_types: &'static [&'static str],
    pub expected_file_name: Option<String>,
    pub expected_size: Option<u64>,
}

impl AssetReference {
    pub fn by_id(asset_id: impl Into<AssetId>) -> Self {
        Self {
            asset_id: asset_id.into(),
            expected_checksum: None,
            expected_content_type: None,
            allowed_content_types: &[],
            expected_file_name: None,
            expected_size: None,
        }
    }
}

/// Read-only bridge from domain-specific payloads to persistence. It does not
/// allow the asset service to mutate Document/Grid/Graph/Scene state.
pub trait AssetReferenceSource {
    fn asset_references(&self) -> Vec<AssetReference>;
}

impl AssetReferenceSource for DocumentModel {
    fn asset_references(&self) -> Vec<AssetReference> {
        let mut references = Vec::new();
        for block in &self.blocks {
            if let BlockData::Attachment(file) = &block.data {
                references.push(AssetReference {
                    expected_file_name: Some(file.file_name.clone()),
                    expected_size: Some(file.size),
                    ..AssetReference::by_id(file.asset_id.clone())
                });
            }
            if let BlockData::Table(table) = &block.data {
                references.extend(
                    table
                        .rows
                        .iter()
                        .flat_map(|row| &row.cells)
                        .flat_map(|cell| &cell.images)
                        .map(|image| AssetReference {
                            allowed_content_types: &[
                                "image/jpeg",
                                "image/png",
                                "image/gif",
                                "image/bmp",
                            ],
                            ..AssetReference::by_id(image.asset_id.clone())
                        }),
                );
            }
            if let BlockData::Image(image) = &block.data {
                references.push(AssetReference::by_id(image.asset_id.clone()));
                if let Some(original_asset_id) = &image.original_asset_id {
                    references.push(AssetReference::by_id(original_asset_id.clone()));
                }
            }
        }
        references.sort_by(|left, right| left.asset_id.cmp(&right.asset_id));
        references
    }
}

impl AssetReferenceSource for SpreadsheetModel {
    fn asset_references(&self) -> Vec<AssetReference> {
        self.sheets
            .iter()
            .flat_map(|sheet| &sheet.metadata.media)
            .map(|item| AssetReference {
                expected_content_type: Some(item.content_type.clone()),
                ..AssetReference::by_id(&item.target)
            })
            .collect()
    }
}

impl AssetReferenceSource for presentation_v5::Deck {
    fn asset_references(&self) -> Vec<AssetReference> {
        let mut references = self
            .assets
            .iter()
            .map(|asset| AssetReference {
                expected_checksum: Some(asset.digest.clone()),
                expected_content_type: Some(asset.mime_type.clone()),
                ..AssetReference::by_id(asset.asset_id.clone())
            })
            .collect::<Vec<_>>();
        references.sort_by(|left, right| left.asset_id.cmp(&right.asset_id));
        references
    }
}

impl AssetReferenceSource for MindmapModel {
    fn asset_references(&self) -> Vec<AssetReference> {
        let mut references = self
            .nodes
            .iter()
            .filter_map(|node| node.supplement.image.as_ref())
            .map(|image| AssetReference::by_id(image.asset_id.clone()))
            .collect::<Vec<_>>();
        references.sort_by(|left, right| left.asset_id.cmp(&right.asset_id));
        references
    }
}

impl AssetReferenceSource for WhiteboardModel {
    fn asset_references(&self) -> Vec<AssetReference> {
        let mut references = self
            .elements
            .iter()
            .filter_map(|element| {
                element
                    .attrs
                    .get("assetId")
                    .and_then(Value::as_str)
                    .map(str::trim)
                    .filter(|id| !id.is_empty())
                    .map(|id| {
                        let mut reference = AssetReference::by_id(id.to_string());
                        if element.type_id == "whiteboard.attachment" {
                            reference.expected_file_name = element
                                .attrs
                                .get("fileName")
                                .and_then(Value::as_str)
                                .map(str::to_owned);
                            reference.expected_size =
                                element.attrs.get("size").and_then(Value::as_u64);
                        }
                        reference
                    })
            })
            .collect::<Vec<_>>();
        references.sort_by(|left, right| left.asset_id.cmp(&right.asset_id));
        references
    }
}

/// 文档模型：根节点和 block 记录分开保存，children 是唯一的父子顺序真相。
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentModel {
    #[serde(default)]
    pub root: Vec<BlockId>,
    #[serde(default)]
    pub blocks: Vec<DocumentBlock>,
    #[serde(default)]
    pub page_setup: Option<PageSetup>,
    /// Ordered section boundaries. A section starts at a root block and owns
    /// only page semantics; block content remains in the canonical tree.
    pub page_semantics: DocumentPageSemantics,
    pub references: DocumentReferences,
}

impl DocumentModel {
    /// 返回文档中可见文本的线性摘要。
    ///
    /// 这只是元数据（例如未命名文档的标题）需要的查询，不参与编辑和排版；真正的
    /// 内容仍然保存在 block tree 中。只遍历 root，避免把同一 block 因为未来扩展
    /// 容器而重复计入摘要。
    pub fn plain_text(&self) -> String {
        let by_id: HashMap<&str, &DocumentBlock> = self
            .blocks
            .iter()
            .map(|block| (block.id.as_str(), block))
            .collect();
        let mut lines = Vec::new();
        for id in &self.root {
            collect_text(id, &by_id, &mut lines);
        }
        lines.join("\n")
    }

    /// Neutral root for importers and callers supplying their own formatting.
    pub fn empty() -> Self {
        Self::with_first_paragraph(BlockPresentation::default())
    }

    /// New editable documents start justified, with single spacing and 3pt
    /// above and below. Import and deserialization keep their neutral defaults.
    pub fn blank() -> Self {
        let mut model = Self::with_first_paragraph(BlockPresentation {
            align: BlockAlignment::Justify,
            spacing_before: ParagraphSpacing::Pixels(4.0),
            spacing_after: ParagraphSpacing::Pixels(4.0),
            ..BlockPresentation::default()
        });
        // Persist the preset only for new documents. Unspecified layouts on
        // imported and existing documents keep their original fallback.
        model.page_setup = Some(PageSetup {
            width: 595.28,
            height: 841.89,
            margin_top: 72.0,
            margin_bottom: 72.0,
            margin_left: 90.0,
            margin_right: 90.0,
            grid: None,
        });
        model
    }

    fn with_first_paragraph(presentation: BlockPresentation) -> Self {
        let block = DocumentBlock {
            id: "block-1".into(),
            kind: DocumentBlockKind::Paragraph,
            presentation,
            content: Some(RichText::default()),
            children: Vec::new(),
            data: BlockData::None,
        };
        Self {
            root: vec![block.id.clone()],
            blocks: vec![block],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        }
    }

    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        self.references.validate()?;
        let mut ids = HashSet::new();
        let by_id: HashMap<&str, &DocumentBlock> = self
            .blocks
            .iter()
            .map(|block| (block.id.as_str(), block))
            .collect();

        if by_id.len() != self.blocks.len() {
            return Err(SchemaValidationError::DuplicateId("block"));
        }
        for id in &self.root {
            if id.trim().is_empty() {
                return Err(SchemaValidationError::EmptyId("block"));
            }
            if !ids.insert(id) {
                return Err(SchemaValidationError::DuplicateChild(id.clone()));
            }
            if !by_id.contains_key(id.as_str()) {
                return Err(SchemaValidationError::MissingReference {
                    owner: "root".into(),
                    target: id.clone(),
                });
            }
        }

        for block in &self.blocks {
            if block.id.trim().is_empty() {
                return Err(SchemaValidationError::EmptyId("block"));
            }
            block.kind.validate(&block.id)?;
            block.presentation.validate(&block.id)?;
            if let Some(content) = &block.content {
                content.validate(&block.id)?;
            }
            validate_block_data(block)?;
            let mut children = HashSet::new();
            for child in &block.children {
                if child.trim().is_empty() {
                    return Err(SchemaValidationError::EmptyId("block"));
                }
                if !children.insert(child) {
                    return Err(SchemaValidationError::DuplicateChild(child.clone()));
                }
                if !by_id.contains_key(child.as_str()) {
                    return Err(SchemaValidationError::MissingReference {
                        owner: block.id.clone(),
                        target: child.clone(),
                    });
                }
            }
        }

        // Block Tree 不能有环。父节点只通过 children 表达，避免 parent_id/children 双写漂移。
        let mut visiting = HashSet::new();
        let mut visited = HashSet::new();
        let mut owners = HashMap::new();
        for id in &self.root {
            visit_block(
                id,
                "<root>",
                &by_id,
                &mut visiting,
                &mut visited,
                &mut owners,
            )?;
        }
        if let Some(block) = self
            .blocks
            .iter()
            .find(|block| !visited.contains(block.id.as_str()))
        {
            return Err(SchemaValidationError::UnreachableBlock(block.id.clone()));
        }
        if let Some(page_setup) = &self.page_setup {
            page_setup.validate()?;
        }
        self.validate_page_semantics(&by_id)?;
        Ok(())
    }

    fn validate_page_semantics(
        &self,
        by_id: &HashMap<&str, &DocumentBlock>,
    ) -> Result<(), SchemaValidationError> {
        let semantics = &self.page_semantics;
        if semantics
            .default_tab_stop_twips
            .is_some_and(|n| !(1..=31680).contains(&n))
        {
            return Err(SchemaValidationError::InvalidValue(
                "默认制表位必须为 1 到 31680 缇".into(),
            ));
        }
        if let Some(appearance) = &semantics.appearance {
            appearance.validate()?;
        }
        unique_ids(
            semantics.sections.iter().map(|section| section.id.as_str()),
            "section",
        )?;
        let root_positions = self
            .root
            .iter()
            .enumerate()
            .map(|(index, id)| (id.as_str(), index))
            .collect::<HashMap<_, _>>();
        let mut previous = None;
        for section in &semantics.sections {
            if section.id.trim().is_empty() {
                return Err(SchemaValidationError::EmptyId("section"));
            }
            let position = root_positions
                .get(section.start_block_id.as_str())
                .copied()
                .ok_or_else(|| SchemaValidationError::MissingReference {
                    owner: section.id.clone(),
                    target: section.start_block_id.clone(),
                })?;
            if previous.is_none() && position != 0 {
                return Err(SchemaValidationError::InvalidValue(
                    "首个 section 必须从第一个根 block 开始".into(),
                ));
            }
            if previous.is_some_and(|last| position <= last) {
                return Err(SchemaValidationError::InvalidValue(
                    "section 必须按根 block 顺序排列且起点不能重复".into(),
                ));
            }
            section.validate()?;
            previous = Some(position);
        }
        unique_ids(
            semantics.footnotes.iter().map(|note| note.id.as_str()),
            "footnote",
        )?;
        unique_ids(
            semantics.endnotes.iter().map(|note| note.id.as_str()),
            "endnote",
        )?;
        let mut note_ids = HashSet::new();
        for (kind, notes) in [
            ("footnote", &semantics.footnotes),
            ("endnote", &semantics.endnotes),
        ] {
            for note in notes {
                if note.id.trim().is_empty() {
                    return Err(SchemaValidationError::EmptyId("document note"));
                }
                if !note_ids.insert(note.id.as_str()) {
                    return Err(SchemaValidationError::DuplicateId("document note"));
                }
                note.validate(kind, by_id)?;
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentPageSemantics {
    /// Distance between automatic tab stops. Absent uses the editor default (21 pt).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub default_tab_stop_twips: Option<u16>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub appearance: Option<DocumentPageAppearance>,
    pub sections: Vec<DocumentSection>,
    pub footnotes: Vec<DocumentNote>,
    pub endnotes: Vec<DocumentNote>,
}

/// Whole-document paper settings, independent from per-section geometry
/// and from server-enforced viewer watermarks.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentPageAppearance {
    pub columns: PageColumns,
    pub shading: String,
    pub watermark: Option<DocumentWatermark>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PageColumns {
    Single,
    Two,
    Three,
    Left,
    Right,
    Custom(CustomColumns),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CustomColumns {
    /// Percentages, with a zero third entry for two-column layouts.
    pub widths: [u8; 3],
    pub gap_twips: u16,
    pub separator: bool,
}

impl CustomColumns {
    pub fn valid(self) -> bool {
        self.widths[0] >= 10
            && self.widths[1] >= 10
            && (self.widths[2] == 0 || self.widths[2] >= 10)
            && self.widths.iter().copied().map(u16::from).sum::<u16>() == 100
            && self.gap_twips <= 1440
    }
}

impl PageColumns {
    fn validate(self) -> Result<(), SchemaValidationError> {
        if matches!(self, Self::Custom(settings) if !settings.valid()) {
            return Err(SchemaValidationError::InvalidValue(
                "分栏比例或间距无效".into(),
            ));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentWatermark {
    pub text: String,
    pub density: WatermarkDensity,
    pub opacity: f64,
    pub color: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum WatermarkDensity {
    Sparse,
    Dense,
}

impl DocumentPageAppearance {
    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        self.columns.validate()?;
        let valid_color = |value: &str| value.len() == 7 && is_hex_color(value);
        if !valid_color(&self.shading) {
            return Err(SchemaValidationError::InvalidValue(
                "页面底纹必须为 #RRGGBB".into(),
            ));
        }
        if let Some(mark) = &self.watermark {
            if mark.text.trim().is_empty()
                || mark.text.chars().count() > 20
                || mark
                    .text
                    .chars()
                    .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                || !valid_color(&mark.color)
                || !(0.06..=0.35).contains(&mark.opacity)
            {
                return Err(SchemaValidationError::InvalidValue(
                    "文档水印文字、颜色或不透明度无效".into(),
                ));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub enum SectionBreak {
    NextPage,
    Continuous,
    EvenPage,
    OddPage,
    NextColumn,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentSection {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub break_type: Option<SectionBreak>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<PageColumns>,
    pub id: String,
    pub start_block_id: BlockId,
    #[serde(default)]
    pub page_setup: Option<PageSetup>,
    #[serde(default)]
    pub header: Option<DocumentHeaderFooter>,
    #[serde(default)]
    pub footer: Option<DocumentHeaderFooter>,
    #[serde(default)]
    pub page_numbering: Option<DocumentPageNumbering>,
}

impl DocumentSection {
    fn validate(&self) -> Result<(), SchemaValidationError> {
        if let Some(columns) = self.columns {
            columns.validate()?;
        }
        if let Some(page_setup) = &self.page_setup {
            page_setup.validate()?;
        }
        if let Some(header) = &self.header {
            header.validate("section header")?;
        }
        if let Some(footer) = &self.footer {
            footer.validate("section footer")?;
        }
        if let Some(numbering) = &self.page_numbering {
            numbering.validate()?;
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentHeaderFooter {
    #[serde(default)]
    pub default: HeaderFooterContent,
    #[serde(default)]
    pub first_page: Option<HeaderFooterContent>,
    #[serde(default)]
    pub even_pages: Option<HeaderFooterContent>,
}

impl DocumentHeaderFooter {
    fn validate(&self, owner: &str) -> Result<(), SchemaValidationError> {
        self.default.validate(owner)?;
        if let Some(content) = &self.first_page {
            content.validate(owner)?;
        }
        if let Some(content) = &self.even_pages {
            content.validate(owner)?;
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct HeaderFooterContent {
    #[serde(default)]
    pub segments: Vec<HeaderFooterSegment>,
}

impl HeaderFooterContent {
    fn validate(&self, owner: &str) -> Result<(), SchemaValidationError> {
        if self.segments.len() > 256 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "{owner} 片段不能超过 256 个"
            )));
        }
        for segment in &self.segments {
            if let HeaderFooterSegment::Text { content } = segment {
                content.validate(owner)?;
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
pub enum HeaderFooterSegment {
    Text { content: RichText },
    PageNumber,
    PageCount,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentPageNumbering {
    #[serde(default = "default_page_number_start")]
    pub start_at: u32,
    #[serde(default)]
    pub format: PageNumberFormat,
}

fn default_page_number_start() -> u32 {
    1
}

impl DocumentPageNumbering {
    fn validate(&self) -> Result<(), SchemaValidationError> {
        if self.start_at == 0 || self.start_at > 1_000_000 {
            return Err(SchemaValidationError::InvalidValue(
                "pageNumbering.startAt 必须在 1 到 1000000 之间".into(),
            ));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PageNumberFormat {
    #[default]
    Decimal,
    UpperRoman,
    LowerRoman,
    UpperLetter,
    LowerLetter,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentNote {
    pub id: String,
    pub anchor: DocumentTextAnchor,
    pub content: Vec<RichText>,
}

impl DocumentNote {
    fn validate(
        &self,
        kind: &str,
        by_id: &HashMap<&str, &DocumentBlock>,
    ) -> Result<(), SchemaValidationError> {
        if self.content.is_empty() {
            return Err(SchemaValidationError::InvalidValue(format!(
                "{kind} {} 内容不能为空",
                self.id
            )));
        }
        for content in &self.content {
            content.validate(&self.id)?;
        }
        self.anchor.validate(&self.id, by_id)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentTextAnchor {
    pub block_id: BlockId,
    #[serde(default)]
    pub row_id: Option<String>,
    #[serde(default)]
    pub cell_id: Option<String>,
    pub start: usize,
    pub end: usize,
}

impl DocumentTextAnchor {
    fn validate(
        &self,
        owner: &str,
        by_id: &HashMap<&str, &DocumentBlock>,
    ) -> Result<(), SchemaValidationError> {
        let block = by_id.get(self.block_id.as_str()).ok_or_else(|| {
            SchemaValidationError::MissingReference {
                owner: owner.into(),
                target: self.block_id.clone(),
            }
        })?;
        let text_len = match (&self.row_id, &self.cell_id) {
            (None, None) => block
                .content
                .as_ref()
                .ok_or_else(|| {
                    SchemaValidationError::InvalidValue(format!(
                        "note {owner} 的 anchor block 不是文本 block"
                    ))
                })?
                .text
                .chars()
                .count(),
            (Some(row_id), Some(cell_id)) => {
                let BlockData::Table(table) = &block.data else {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "note {owner} 的 anchor block 不是表格"
                    )));
                };
                table
                    .rows
                    .iter()
                    .find(|row| row.id == *row_id)
                    .and_then(|row| row.cells.iter().find(|cell| cell.id == *cell_id))
                    .ok_or_else(|| SchemaValidationError::MissingReference {
                        owner: owner.into(),
                        target: format!("{row_id}/{cell_id}"),
                    })?
                    .content
                    .text
                    .chars()
                    .count()
            }
            _ => {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "note {owner} 的 rowId/cellId 必须同时存在或同时省略"
                )))
            }
        };
        if self.start > self.end || self.end > text_len {
            return Err(SchemaValidationError::InvalidValue(format!(
                "note {owner} 的 anchor 范围 {}..{} 超出文本长度 {text_len}",
                self.start, self.end
            )));
        }
        Ok(())
    }
}

fn collect_text(id: &str, by_id: &HashMap<&str, &DocumentBlock>, lines: &mut Vec<String>) {
    let Some(block) = by_id.get(id) else { return };
    if let Some(content) = &block.content {
        lines.push(content.text.clone());
    }
    if let BlockData::Attachment(file) = &block.data {
        lines.push(file.file_name.clone());
    }
    if let BlockData::Table(table) = &block.data {
        for row in &table.rows {
            lines.push(
                row.cells
                    .iter()
                    .map(|cell| cell.content.text.as_str())
                    .collect::<Vec<_>>()
                    .join("\t"),
            );
        }
    }
    for child in &block.children {
        collect_text(child, by_id, lines);
    }
}

fn validate_block_data(block: &DocumentBlock) -> Result<(), SchemaValidationError> {
    match (&block.kind, &block.data) {
        (DocumentBlockKind::Attachment, BlockData::Attachment(file)) => {
            if block.content.is_some() || !block.children.is_empty() {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "附件块 {} 不能包含正文或子块",
                    block.id
                )));
            }
            if file.asset_id.trim().is_empty() {
                return Err(SchemaValidationError::EmptyId("attachment assetId"));
            }
            if file.file_name.trim().is_empty()
                || matches!(file.file_name.as_str(), "." | "..")
                || file.file_name.chars().count() > 255
                || file.file_name.contains(['/', '\\'])
                || file.file_name.chars().any(char::is_control)
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "附件块 {} 的文件名无效",
                    block.id
                )));
            }
            if !(1..=(1u64 << 53) - 1).contains(&file.size) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "附件块 {} 的字节数必须是正的安全整数",
                    block.id
                )));
            }
        }
        (DocumentBlockKind::Attachment, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "附件块 {} 缺少 attachment data",
                block.id
            )));
        }
        (DocumentBlockKind::Image, BlockData::Image(image)) => {
            if image.asset_id.trim().is_empty() {
                return Err(SchemaValidationError::EmptyId("image assetId"));
            }
            if image
                .original_asset_id
                .as_deref()
                .is_some_and(|asset_id| asset_id.trim().is_empty())
            {
                return Err(SchemaValidationError::EmptyId("image originalAssetId"));
            }
            if image.caption.chars().count() > 512 {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "image block {} 的题注不能超过 512 个字符",
                    block.id
                )));
            }
            if image.alt.chars().count() > 2_048 {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "image block {} 的替代文本不能超过 2048 个字符",
                    block.id
                )));
            }
            image.transform.crop.validate(&block.id)?;
            image.size.validate(&block.id)?;
            image.placement.validate(&block.id)?;
        }
        (DocumentBlockKind::Table, BlockData::Table(table)) => {
            validate_table_payload(table, &block.id)?;
        }
        (DocumentBlockKind::Code, BlockData::Code(code)) => {
            code.validate(&block.id)?;
        }
        (DocumentBlockKind::Todo, BlockData::Todo(_)) => {}
        (DocumentBlockKind::Link, BlockData::Link(link)) => {
            link.validate(&block.id)?;
        }
        (DocumentBlockKind::Image, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "image block {} 必须包含 image data",
                block.id
            )));
        }
        (DocumentBlockKind::Table, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "table block {} 必须包含 table data",
                block.id
            )));
        }
        (DocumentBlockKind::Code, BlockData::None) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "code block {} 必须包含 code data",
                block.id
            )));
        }
        (DocumentBlockKind::Code, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "code block {} 的 data.type 必须是 code",
                block.id
            )));
        }
        (DocumentBlockKind::Todo, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "todo block {} 必须包含 todo data",
                block.id
            )));
        }
        (DocumentBlockKind::Link, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "link block {} 必须包含 link data",
                block.id
            )));
        }
        (DocumentBlockKind::Extension { type_id }, BlockData::Extension(extension))
            if type_id == &extension.type_id =>
        {
            validate_extension(extension, &block.id)?;
        }
        (DocumentBlockKind::Unknown { type_id, .. }, BlockData::Extension(extension))
            if type_id == &extension.type_id =>
        {
            validate_extension(extension, &block.id)?;
        }
        (DocumentBlockKind::Extension { .. } | DocumentBlockKind::Unknown { .. }, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "扩展 block {} 必须携带匹配的 extension data",
                block.id
            )));
        }
        (_, BlockData::None) => {}
        (_, BlockData::Extension(_)) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "文本 block {} 不允许携带 extension data",
                block.id
            )));
        }
        (_, _) => {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {} 的 data 与 kind 不匹配",
                block.id
            )));
        }
    }
    Ok(())
}

fn validate_extension(
    extension: &BlockExtension,
    block_id: &str,
) -> Result<(), SchemaValidationError> {
    if extension.type_id.trim().is_empty() || extension.type_id.chars().count() > 128 {
        return Err(SchemaValidationError::InvalidValue(format!(
            "block {block_id} 的 extension.typeId 必须是 1 到 128 个字符"
        )));
    }
    if extension.type_id == "oo.control" {
        extension.prompt_formatting()?;
    }
    Ok(())
}

fn validate_table_payload(table: &TableBlock, block_id: &str) -> Result<(), SchemaValidationError> {
    if table.columns.is_empty() {
        return Err(SchemaValidationError::InvalidValue(format!(
            "table block {block_id} 至少需要一列"
        )));
    }
    let column_ids = table.columns.iter().map(|column| column.id.as_str());
    unique_ids(column_ids, "table column")?;
    for column in &table.columns {
        if let Some(width) = column.width {
            if !width.is_finite() || width <= 0.0 {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 的列 {} 宽度必须是正数",
                    column.id
                )));
            }
        }
    }
    unique_ids(table.rows.iter().map(|row| row.id.as_str()), "table row")?;
    for row in &table.rows {
        if let Some(height) = row.height {
            if !height.is_finite() || height <= 0.0 {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 的行 {} 高度必须是正数",
                    row.id
                )));
            }
        }
        if row.cells.len() != table.columns.len() {
            return Err(SchemaValidationError::InvalidValue(format!(
                "table block {block_id} 的行 {} 单元格数量与列数不一致",
                row.id
            )));
        }
        unique_ids(row.cells.iter().map(|cell| cell.id.as_str()), "table cell")?;
        for cell in &row.cells {
            cell.content.validate(block_id)?;
            cell.validate_images()?;
            cell.style.borders.validate(block_id, &cell.id)?;
            if let Some(style) = &cell.style.default_text_style {
                style.validate(block_id)?;
            }
        }
    }
    for (index, range) in table.merged_ranges.iter().enumerate() {
        let start_row = table
            .rows
            .iter()
            .position(|row| row.id == range.start_row_id)
            .ok_or_else(|| {
                SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 合并范围起始行不存在"
                ))
            })?;
        let end_row = table
            .rows
            .iter()
            .position(|row| row.id == range.end_row_id)
            .ok_or_else(|| {
                SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 合并范围结束行不存在"
                ))
            })?;
        let start_column = table
            .columns
            .iter()
            .position(|column| column.id == range.start_column_id)
            .ok_or_else(|| {
                SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 合并范围起始列不存在"
                ))
            })?;
        let end_column = table
            .columns
            .iter()
            .position(|column| column.id == range.end_column_id)
            .ok_or_else(|| {
                SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 合并范围结束列不存在"
                ))
            })?;
        if start_row > end_row
            || start_column > end_column
            || (start_row == end_row && start_column == end_column)
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "table block {block_id} 合并范围无效"
            )));
        }
        for previous in &table.merged_ranges[..index] {
            let previous_start_row = table
                .rows
                .iter()
                .position(|row| row.id == previous.start_row_id)
                .unwrap();
            let previous_end_row = table
                .rows
                .iter()
                .position(|row| row.id == previous.end_row_id)
                .unwrap();
            let previous_start_column = table
                .columns
                .iter()
                .position(|column| column.id == previous.start_column_id)
                .unwrap();
            let previous_end_column = table
                .columns
                .iter()
                .position(|column| column.id == previous.end_column_id)
                .unwrap();
            if start_row <= previous_end_row
                && previous_start_row <= end_row
                && start_column <= previous_end_column
                && previous_start_column <= end_column
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "table block {block_id} 合并范围重叠"
                )));
            }
        }
    }
    Ok(())
}

fn visit_block(
    id: &str,
    owner: &str,
    by_id: &HashMap<&str, &DocumentBlock>,
    visiting: &mut HashSet<String>,
    visited: &mut HashSet<String>,
    owners: &mut HashMap<String, String>,
) -> Result<(), SchemaValidationError> {
    if visiting.contains(id) {
        return Err(SchemaValidationError::BlockCycle(id.to_string()));
    }
    if let Some(previous_owner) = owners.insert(id.to_string(), owner.to_string()) {
        if previous_owner != owner {
            return Err(SchemaValidationError::MultipleParents {
                child: id.to_string(),
                first: previous_owner,
                second: owner.to_string(),
            });
        }
        if visited.contains(id) {
            return Ok(());
        }
    }
    visiting.insert(id.to_string());
    let block = by_id
        .get(id)
        .ok_or_else(|| SchemaValidationError::MissingReference {
            owner: "block".into(),
            target: id.to_string(),
        })?;
    for child in &block.children {
        visit_block(child, id, by_id, visiting, visited, owners)?;
    }
    visiting.remove(id);
    visited.insert(id.to_string());
    Ok(())
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentBlock {
    pub id: BlockId,
    pub kind: DocumentBlockKind,
    #[serde(default)]
    pub presentation: BlockPresentation,
    #[serde(default)]
    pub content: Option<RichText>,
    #[serde(default)]
    pub children: Vec<BlockId>,
    /// 结构化 block 的领域 data；文本 block 使用 `none`。
    #[serde(default)]
    pub data: BlockData,
}

impl DocumentBlock {
    pub fn effective_outline_level(&self) -> Option<u8> {
        match self.presentation.outline_level {
            Some(0) => None,
            Some(level) => Some(level),
            None => match self.kind {
                DocumentBlockKind::Heading { level } => Some(level),
                _ => None,
            },
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
#[serde(tag = "type", content = "data", rename_all = "camelCase")]
pub enum BlockData {
    #[default]
    None,
    Attachment(AttachmentBlock),
    Image(ImageBlock),
    Table(TableBlock),
    Code(CodeBlockConfig),
    Todo(TodoBlock),
    Link(LinkBlock),
    Extension(BlockExtension),
}

/// Opaque, namespaced data for a block type unknown to this schema version.
///
/// Unknown data is intentionally kept behind a typed envelope rather than a free-form field on
/// every block. A client which does not understand the extension can still round-trip its raw
/// payload without applying renderer semantics to it.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct BlockExtension {
    pub type_id: String,
    pub raw: Value,
}

impl BlockExtension {
    /// Versioned style metadata for the existing oo.control value. Offsets
    /// count Unicode scalars. Only inert presentation fields may be filled.
    pub fn prompt_formatting(&self) -> Result<Option<RichText>, SchemaValidationError> {
        let Some(runs) = self.raw.get("promptRunsV1") else {
            return Ok(None);
        };
        let invalid = || SchemaValidationError::InvalidValue("格式文本控件的样式或范围无效".into());
        if self.type_id != "oo.control"
            || self.raw.get("controlKind").and_then(Value::as_str) != Some("prompt")
        {
            return Err(invalid());
        }
        let text = self
            .raw
            .get("value")
            .and_then(Value::as_str)
            .ok_or_else(invalid)?;
        let items = runs.as_array().ok_or_else(invalid)?;
        if items.is_empty() || items.len() > 4096 {
            return Err(invalid());
        }
        for item in items {
            let style = item
                .get("style")
                .and_then(Value::as_object)
                .ok_or_else(invalid)?;
            for (key, value) in style {
                match key.as_str() {
                    "bold" | "italic" | "underline" | "strikethrough" if value.is_boolean() => {}
                    "fontFamily"
                        if value.as_str().is_some_and(|font| {
                            !font.trim().is_empty()
                                && font.chars().count() <= 80
                                && font.chars().all(|c| {
                                    c.is_ascii_alphanumeric()
                                        || matches!(c, ' ' | '-' | '_' | '\u{3400}'..='\u{9fff}')
                                })
                        }) => {}
                    "fontSize" if value.as_u64().is_some_and(|n| (8..=96).contains(&n)) => {}
                    _ => return Err(invalid()),
                }
            }
        }
        let content = RichText {
            text: text.into(),
            runs: serde_json::from_value(runs.clone()).map_err(|_| invalid())?,
        };
        content.validate("oo.control")?;
        Ok(Some(content))
    }
}

/// Alignment of different font sizes within a line, independent of paragraph
/// justification, table-cell alignment and superscript/subscript marks.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LineTextAlignment {
    Top,
    Center,
    Baseline,
    Bottom,
    Auto,
}

/// Multiples and physical measurements have different units and cannot coexist.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(untagged, deny_unknown_fields)]
pub enum LineHeight {
    Multiple(f32),
    Absolute { rule: LineRule, twips: u16 },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LineRule {
    Exact,
    AtLeast,
}

impl Default for LineHeight {
    fn default() -> Self {
        Self::Multiple(1.0)
    }
}

impl LineHeight {
    pub fn valid(self) -> bool {
        match self {
            Self::Multiple(m) => (0.1..=10.0).contains(&m),
            Self::Absolute { twips, .. } => (1..=31680).contains(&twips),
        }
    }
}

/// Physical gaps use CSS pixels. Relative gaps retain their unit across edits.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(untagged)]
pub enum ParagraphSpacing {
    Pixels(f32),
    Relative(SpacingRule),
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SpacingRule {
    Auto,
    LineHundredths(u16),
}

impl Default for ParagraphSpacing {
    fn default() -> Self {
        Self::Pixels(0.)
    }
}

impl ParagraphSpacing {
    pub fn valid(self) -> bool {
        match self {
            Self::Pixels(n) => (0.0..=1000.).contains(&n),
            Self::Relative(SpacingRule::LineHundredths(n)) => n <= 6250,
            Self::Relative(SpacingRule::Auto) => true,
        }
    }
}

/// Paragraph-level presentation. This is the only place where paragraph formatting is persisted;
/// content, renderer state and extension data must not be put in a generic map.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct BlockPresentation {
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tab_stops: Vec<ParagraphTabStop>,
    #[serde(default)]
    pub align: BlockAlignment,
    #[serde(default)]
    pub list: Option<ListPresentation>,
    #[serde(default)]
    pub indent_start: f32,
    #[serde(default)]
    pub indent_end: f32,
    /// First-line indent in `em` units. Independent from `indentStart` /
    /// `indentEnd` block margins so a paragraph can wear a list-level block
    /// indent on top of a first-line indent. Tencent Docs only sets one at a
    /// time, but the field is non-negative to keep the schema monotone.
    #[serde(default)]
    pub first_line_indent: f32,
    /// Hanging indent in `em` units. Rendered as `text-indent: -hanging em`
    /// on the first line so the rest of the paragraph keeps its left margin
    /// while the first line projects to the left.
    #[serde(default)]
    pub hanging_indent: f32,
    #[serde(default)]
    pub spacing_before: ParagraphSpacing,
    #[serde(default)]
    pub spacing_after: ParagraphSpacing,
    #[serde(default)]
    pub line_height: LineHeight,
    /// None inherits the block kind, 0 opts out, 1..=9 override navigation depth.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub outline_level: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub keep_next: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub widow_control: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub contextual_spacing: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub snap_to_grid: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kinsoku: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap_latin: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub auto_space_latin: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub auto_space_digits: Option<bool>,
    /// Absence preserves inheritance. Explicit auto overrides a DOCX style.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_alignment: Option<LineTextAlignment>,

    #[serde(default)]
    pub named_style: Option<ParagraphStyleRef>,
    /// Force a page break immediately before this block. Renderer maps it to
    /// CSS `break-before: page` for print / paginated views and to an explicit
    /// scroll anchor in the editor surface.
    #[serde(default)]
    pub page_break_before: bool,
    /// Keep all of the block's lines on the same page (CSS
    /// `break-inside: avoid`). Independent of the global widow/orphan control
    /// so individual callouts or quoted paragraphs can opt in without
    /// changing document defaults.
    #[serde(default)]
    pub keep_lines: bool,
    /// Allow CJK line-breaking rules to fold punctuation onto the next line.
    /// Mirrors CSS `line-break: anywhere` with the additional
    /// `word-break: break-all` for mixed-script content; lets the renderer
    /// keep justified lines visually balanced when a Latin fragment sits next
    /// to Chinese text.
    #[serde(default)]
    pub word_break: bool,
}

impl Default for BlockPresentation {
    fn default() -> Self {
        Self {
            align: BlockAlignment::default(),
            list: None,
            indent_start: 0.0,
            indent_end: 0.0,
            first_line_indent: 0.0,
            hanging_indent: 0.0,
            spacing_before: ParagraphSpacing::default(),
            spacing_after: ParagraphSpacing::default(),
            line_height: LineHeight::default(),
            outline_level: None,
            keep_next: None,
            widow_control: None,
            tab_stops: Vec::new(),
            contextual_spacing: None,
            snap_to_grid: None,
            kinsoku: None,
            wrap_latin: None,
            auto_space_latin: None,
            auto_space_digits: None,
            text_alignment: None,

            named_style: None,
            page_break_before: false,
            keep_lines: false,
            word_break: false,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ParagraphTabStop {
    pub position_twips: u16,
    pub align: TabAlignment,
    pub leader: TabLeader,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TabAlignment {
    Left,
    Center,
    Right,
    Decimal,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TabLeader {
    None,
    Hyphen,
    Dot,
    Underscore,
    MiddleDot,
    Heavy,
}

impl BlockPresentation {
    pub(crate) fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        if self.tab_stops.len() > 64
            || self
                .tab_stops
                .iter()
                .any(|s| !(1..=31680).contains(&s.position_twips))
            || self
                .tab_stops
                .windows(2)
                .any(|p| p[0].position_twips >= p[1].position_twips)
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的制表位位置无效、重复或未按升序排列"
            )));
        }
        if let Some(list) = &self.list {
            list.validate(block_id)?;
        }
        if !(-20.0..=20.0).contains(&self.indent_start)
            || !(-20.0..=1000.).contains(&self.indent_end)
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 indentStart 或 indentEnd 超出缩进范围"
            )));
        }
        if !self.spacing_before.valid() || !self.spacing_after.valid() {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的段前或段后间距无效"
            )));
        }
        for (field, value) in [
            ("firstLineIndent", self.first_line_indent),
            ("hangingIndent", self.hanging_indent),
        ] {
            if !value.is_finite() || !(0.0..=1_000.0).contains(&value) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "block {block_id} 的 {field} 必须在 0 到 1000 之间"
                )));
            }
        }
        if self.outline_level.is_some_and(|l| l > 9) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 outlineLevel 必须是 0 到 9 的整数"
            )));
        }
        if !self.line_height.valid() {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的行距应为 0.1 到 10 倍或 1 到 31680 个二十分之一磅"
            )));
        }
        if let Some(named_style) = &self.named_style {
            named_style.validate(block_id)?;
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum BlockAlignment {
    #[default]
    Left,
    Center,
    Right,
    Justify,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ListPresentation {
    /// Keep compatible numbering across an intervening non-list sibling.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub continue_previous: bool,
    pub kind: ListKind,
    #[serde(default)]
    pub level: u8,
    /// Absent for the default solid disc or decimal with a trailing period.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub marker: Option<ListMarker>,
    /// Per-depth native numbering, independent of literal paragraph text.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub levels: Option<Box<[ListLevel; 9]>>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ListMarker {
    Circle,
    Square,
    Diamond,
    Arrow,
    Check,
    Star,
    Dash,
    DecimalParen,
    DecimalParentheses,
    Chinese,
    ChineseParentheses,
    UpperAlpha,
    LowerAlpha,
    Circled,
}

impl ListMarker {
    pub fn kind(self) -> ListKind {
        use ListMarker::*;
        match self {
            Circle | Square | Diamond | Arrow | Check | Star | Dash => ListKind::Bullet,
            DecimalParen | DecimalParentheses | Chinese | ChineseParentheses | UpperAlpha
            | LowerAlpha | Circled => ListKind::Ordered,
        }
    }
}

mod list_levels;
pub use list_levels::{ListAlignment, ListFormat, ListLevel, ListSuffix};
impl ListPresentation {
    pub fn definition(&self) -> Option<&ListLevel> {
        self.levels.as_ref()?.get(self.level as usize)
    }
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        if self.continue_previous && self.kind != ListKind::Ordered {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 仅编号列表可续排"
            )));
        }
        if let Some(levels) = &self.levels {
            if self.marker.is_some()
                || self.level > 8
                || !levels.iter().enumerate().all(|(i, l)| l.valid(i))
                || (self.kind == ListKind::Bullet
                    && levels.iter().any(|l| l.format != ListFormat::Bullet))
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "block {block_id} 的 list.levels 无效"
                )));
            }
        }
        if self.marker.is_some_and(|marker| marker.kind() != self.kind) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 list.marker 与列表类型不匹配"
            )));
        }
        if self.level > 20 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 list.level 必须是 0 到 20 的整数"
            )));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ListKind {
    Bullet,
    Ordered,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ParagraphStyleRef {
    pub name: String,
}

impl ParagraphStyleRef {
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        if self.name.trim().is_empty() || self.name.chars().count() > 256 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 namedStyle.name 必须是 1 到 256 个字符"
            )));
        }
        Ok(())
    }
}

/// Todo 的完成状态是文档领域数据，不属于 renderer 或自由 attrs。
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TodoBlock {
    #[serde(default)]
    pub checked: bool,
}

/// Link 的目标地址是 block 领域数据；内容仍由 RichText 承载，避免 URL 混入自由 attrs。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LinkBlock {
    pub url: String,
}

impl LinkBlock {
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        if self.url.trim().is_empty() {
            return Err(SchemaValidationError::InvalidValue(format!(
                "link block {block_id} 必须包含非空 url"
            )));
        }
        if self.url.chars().count() > 8_192 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "link block {block_id} 的 url 不能超过 8192 个字符"
            )));
        }
        Ok(())
    }
}

/// Code block 的可持久化配置。
///
/// 源码仍然保存在 `DocumentBlock.content` 中，配置只描述代码块的展示和编辑偏好。
/// 这样高亮 token、滚动位置等渲染态不会污染 Artifact snapshot，也不会形成第二份
/// 源码真相。height 只保存用户调整后的编辑 viewport，高度以外的代码通过 renderer 滚动。
/// 每个 code block 都必须显式携带此配置，默认值由创建命令写入模型。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CodeBlockConfig {
    #[serde(default)]
    pub title: String,
    #[serde(default = "default_code_language")]
    pub language: String,
    #[serde(default = "default_code_theme")]
    pub theme: String,
    #[serde(default = "default_code_height")]
    pub height: u16,
    #[serde(default = "default_code_show_line_numbers")]
    pub show_line_numbers: bool,
    #[serde(default)]
    pub wrap: bool,
    #[serde(default)]
    pub indent_mode: CodeIndentMode,
    #[serde(default = "default_code_indent_width")]
    pub indent_width: u8,
    #[serde(default = "default_code_font_size")]
    pub font_size: u8,
}

impl Default for CodeBlockConfig {
    fn default() -> Self {
        Self {
            title: String::new(),
            language: default_code_language(),
            theme: default_code_theme(),
            height: default_code_height(),
            show_line_numbers: default_code_show_line_numbers(),
            wrap: false,
            indent_mode: CodeIndentMode::default(),
            indent_width: default_code_indent_width(),
            font_size: default_code_font_size(),
        }
    }
}

impl CodeBlockConfig {
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        validate_code_identifier(&self.language, "language", block_id)?;
        validate_code_identifier(&self.theme, "theme", block_id)?;
        if !(160..=640).contains(&self.height) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "code block {block_id} 的 height 必须在 160 到 640 之间"
            )));
        }
        if self.title.chars().count() > 256 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "code block {block_id} 的 title 不能超过 256 个字符"
            )));
        }
        if !matches!(self.indent_width, 2 | 4 | 8) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "code block {block_id} 的 indentWidth 必须是 2、4 或 8"
            )));
        }
        if !(8..=32).contains(&self.font_size) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "code block {block_id} 的 fontSize 必须在 8 到 32 之间"
            )));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum CodeIndentMode {
    #[default]
    Spaces,
    Tabs,
}

fn default_code_language() -> String {
    "plainText".into()
}

fn default_code_theme() -> String {
    "light".into()
}

const fn default_code_show_line_numbers() -> bool {
    true
}

const fn default_code_height() -> u16 {
    200
}

const fn default_code_indent_width() -> u8 {
    2
}

const fn default_code_font_size() -> u8 {
    14
}

fn validate_code_identifier(
    value: &str,
    field: &str,
    block_id: &str,
) -> Result<(), SchemaValidationError> {
    if value.trim().is_empty()
        || value.chars().count() > 64
        || value.chars().any(char::is_whitespace)
    {
        return Err(SchemaValidationError::InvalidValue(format!(
            "code block {block_id} 的 {field} 必须是 1 到 64 个不含空白的字符"
        )));
    }
    Ok(())
}

/// Attachment bytes stay in the Artifact-scoped asset store.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct AttachmentBlock {
    pub asset_id: AssetId,
    pub file_name: String,
    pub size: u64,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageBlock {
    pub asset_id: AssetId,
    #[serde(default)]
    pub alt: String,
    /// The original uploaded asset is retained when a browser-side compression
    /// creates a derivative. This makes "restore original" deterministic and
    /// avoids keeping renderer-only history state.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub original_asset_id: Option<AssetId>,
    #[serde(default)]
    pub transform: ImageTransform,
    /// Explicit display dimensions in CSS pixels. `None` preserves the image's
    /// intrinsic dimension, while a persisted size is shared by every renderer.
    #[serde(default)]
    pub size: ImageSize,
    /// Flow-relative placement of the rendered image. Keeping placement as
    /// domain data (rather than a DOM transform) lets a left/top resize keep
    /// its opposite edge stable in every renderer.
    #[serde(default)]
    pub placement: ImagePlacement,
    #[serde(default)]
    pub caption: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ImageSize {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width: Option<f32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub height: Option<f32>,
    /// Images retain their source aspect ratio by default, matching document
    /// and scene-graph editors. A future inspector can explicitly unlock it.
    #[serde(default = "default_image_lock_aspect_ratio")]
    pub lock_aspect_ratio: bool,
}

fn default_image_lock_aspect_ratio() -> bool {
    true
}

impl Default for ImageSize {
    fn default() -> Self {
        Self {
            width: None,
            height: None,
            lock_aspect_ratio: true,
        }
    }
}

impl ImageSize {
    pub fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        for (axis, value) in [("width", self.width), ("height", self.height)] {
            if let Some(value) = value {
                if !value.is_finite() || !(24.0..=8192.0).contains(&value) {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "image block {block_id} 的 {axis} 必须在 24 到 8192 之间"
                    )));
                }
            }
        }
        Ok(())
    }
}

/// Side occupied by a square-wrapped image within its text column.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ImageWrapSide {
    Left,
    Right,
}

/// Placement is deliberately separate from visual transforms such as crop and
/// flip. These offsets are part of block-flow layout, not a renderer-local
/// CSS translation. They make a west/north handle change the near edge while
/// preserving the opposite edge in a DOM-first document renderer.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ImagePlacement {
    /// Omission keeps an image on its own line. Right-aligned wrapping
    /// uses the column edge rather than an absolute horizontal position.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap_side: Option<ImageWrapSide>,
    #[serde(default)]
    pub offset_x: f32,
    #[serde(default)]
    pub offset_y: f32,
}

impl ImagePlacement {
    pub fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        if self.wrap_side == Some(ImageWrapSide::Right) && self.offset_x != 0. {
            return Err(SchemaValidationError::InvalidValue(format!(
                "image block {block_id} 右侧环绕须贴齐栏右侧"
            )));
        }
        for (axis, value) in [("offsetX", self.offset_x), ("offsetY", self.offset_y)] {
            if !value.is_finite() || !(-8192.0..=8192.0).contains(&value) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "image block {block_id} 的 {axis} 必须在 -8192 到 8192 之间"
                )));
            }
        }
        Ok(())
    }
}

/// Persisted, non-destructive image display state. Percentages use the
/// original bitmap's coordinate space, so every renderer can reproduce the
/// same crop without owning a second image model.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ImageTransform {
    #[serde(default)]
    pub crop: ImageCrop,
    #[serde(default)]
    pub flip_horizontal: bool,
    #[serde(default)]
    pub flip_vertical: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ImageCrop {
    #[serde(default)]
    pub top: f32,
    #[serde(default)]
    pub right: f32,
    #[serde(default)]
    pub bottom: f32,
    #[serde(default)]
    pub left: f32,
}

impl ImageCrop {
    pub fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        for (edge, value) in [
            ("top", self.top),
            ("right", self.right),
            ("bottom", self.bottom),
            ("left", self.left),
        ] {
            if !value.is_finite() || !(0.0..1.0).contains(&value) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "image block {block_id} 的 crop.{edge} 必须在 0 到 1 之间"
                )));
            }
        }
        if self.left + self.right >= 0.95 || self.top + self.bottom >= 0.95 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "image block {block_id} 的裁剪区域不能为空"
            )));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableBlock {
    pub columns: Vec<TableColumn>,
    pub rows: Vec<TableRow>,
    pub merged_ranges: Vec<TableRange>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableRange {
    pub start_row_id: String,
    pub end_row_id: String,
    pub start_column_id: String,
    pub end_column_id: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableColumn {
    pub id: String,
    #[serde(default)]
    pub width: Option<f32>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableRow {
    pub id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub height: Option<f32>,
    pub cells: Vec<TableCell>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableCell {
    pub id: String,
    /// In reading order, one inline drawing per U+FFFC in content.text.
    /// Without images, U+FFFC in legacy/plain text stays literal.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub images: Vec<TableCellImage>,
    pub content: RichText,
    #[serde(default)]
    pub style: TableCellStyle,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableCellImage {
    pub asset_id: AssetId,
    pub alt: String,
    pub width: Option<f32>,
    pub height: Option<f32>,
}

impl TableCell {
    fn validate_images(&self) -> Result<(), SchemaValidationError> {
        if self.images.is_empty() {
            return Ok(());
        }
        if self.images.len() > 2000
            || self.images.len() != self.content.text.matches('\u{fffc}').count()
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "单元格 {} 图片数量或锚点无效",
                self.id
            )));
        }
        for image in &self.images {
            if image.asset_id.trim().is_empty()
                || image.alt.chars().count() > 2048
                || [image.width, image.height]
                    .into_iter()
                    .flatten()
                    .any(|v| !(1.0..=8192.0).contains(&v))
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "单元格 {} 图片属性无效",
                    self.id
                )));
            }
        }
        Ok(())
    }
}

/// Persisted cell-level presentation. Inline text formatting remains in
/// `RichText.runs`; this object owns only the cell surface and alignment.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableCellStyle {
    #[serde(default)]
    pub default_text_style: Option<InlineStyle>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill_color: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub horizontal_align: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<String>,
    #[serde(default, skip_serializing_if = "TableBorderEdges::is_empty")]
    pub borders: TableBorderEdges,
}

/// Per-cell border edges. Keeping edges on the cell style makes the grid
/// renderer deterministic while a range command can still update many cells
/// atomically. `None` means the edge is not painted.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableBorderEdges {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub top: Option<TableBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub right: Option<TableBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bottom: Option<TableBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub left: Option<TableBorder>,
    /// Cell-local diagonal from top-left to bottom-right. It is intentionally
    /// distinct from grid edges because it never crosses into a neighbour.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub diagonal_down: Option<TableBorder>,
    /// Cell-local diagonal from bottom-left to top-right.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub diagonal_up: Option<TableBorder>,
}

impl TableBorderEdges {
    pub fn is_empty(&self) -> bool {
        self.top.is_none()
            && self.right.is_none()
            && self.bottom.is_none()
            && self.left.is_none()
            && self.diagonal_down.is_none()
            && self.diagonal_up.is_none()
    }

    fn validate(&self, block_id: &str, cell_id: &str) -> Result<(), SchemaValidationError> {
        for (edge, border) in [
            ("top", &self.top),
            ("right", &self.right),
            ("bottom", &self.bottom),
            ("left", &self.left),
            ("diagonalDown", &self.diagonal_down),
            ("diagonalUp", &self.diagonal_up),
        ] {
            if let Some(border) = border {
                border.validate(block_id, cell_id, edge)?;
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TableBorderStyle {
    Solid,
    Dashed,
    Dotted,
    Double,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableBorder {
    pub style: TableBorderStyle,
    pub color: String,
    pub width: f32,
}

impl TableBorder {
    fn validate(
        &self,
        block_id: &str,
        cell_id: &str,
        edge: &str,
    ) -> Result<(), SchemaValidationError> {
        if !is_hex_color(&self.color) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "table block {block_id} 单元格 {cell_id} 的 {edge} 边框颜色必须是 #RRGGBB 或 #RRGGBBAA"
            )));
        }
        if !self.width.is_finite() || self.width <= 0.0 || self.width > 32.0 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "table block {block_id} 单元格 {cell_id} 的 {edge} 边框宽度必须大于 0 且不超过 32"
            )));
        }
        Ok(())
    }
}

fn is_hex_color(value: &str) -> bool {
    let bytes = value.as_bytes();
    (bytes.len() == 7 || bytes.len() == 9)
        && bytes[0] == b'#'
        && bytes[1..].iter().all(u8::is_ascii_hexdigit)
}

#[derive(Debug, Clone, PartialEq)]
pub enum DocumentBlockKind {
    Paragraph,
    Heading { level: u8 },
    Quote,
    Code,
    Attachment,
    Image,
    Table,
    Callout,
    Todo,
    Divider,
    Page,
    Columns,
    Column,
    Link,
    Extension { type_id: String },
    Unknown { type_id: String, raw: Value },
}

/// Known block kinds use the compact tagged representation. Unknown kinds retain the complete
/// original object so a client that does not understand a future block can still round-trip it.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "camelCase")]
enum KnownDocumentBlockKind {
    Paragraph,
    Heading {
        level: u8,
    },
    Quote,
    Code,
    Attachment,
    Image,
    Table,
    Callout,
    Todo,
    Divider,
    Page,
    Columns,
    Column,
    Link,
    Extension {
        #[serde(rename = "typeId")]
        type_id: String,
    },
}

impl Serialize for DocumentBlockKind {
    fn serialize<S>(&self, serializer: S) -> Result<S::Ok, S::Error>
    where
        S: Serializer,
    {
        match self {
            Self::Unknown { type_id, raw } => {
                let mut object = match raw {
                    Value::Object(object) => object.clone(),
                    _ => Map::new(),
                };
                object.insert("type".into(), Value::String(type_id.clone()));
                if !matches!(raw, Value::Object(_)) {
                    object.insert("raw".into(), raw.clone());
                }
                Value::Object(object).serialize(serializer)
            }
            known => {
                let known =
                    KnownDocumentBlockKind::try_from(known).map_err(serde::ser::Error::custom)?;
                known.serialize(serializer)
            }
        }
    }
}

impl<'de> Deserialize<'de> for DocumentBlockKind {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: Deserializer<'de>,
    {
        let value = Value::deserialize(deserializer)?;
        let object = value
            .as_object()
            .ok_or_else(|| de::Error::custom("block kind 必须是对象"))?;
        let type_id = object
            .get("type")
            .and_then(Value::as_str)
            .ok_or_else(|| de::Error::custom("block kind.type 必须是字符串"))?;
        if type_id == "unknown" {
            let original_type = object
                .get("typeId")
                .and_then(Value::as_str)
                .ok_or_else(|| de::Error::custom("unknown block 缺少 typeId"))?;
            let raw = object.get("raw").cloned().unwrap_or_else(|| value.clone());
            return Ok(Self::Unknown {
                type_id: original_type.to_string(),
                raw,
            });
        }
        match type_id {
            "paragraph" | "heading" | "quote" | "code" | "attachment" | "image" | "table"
            | "callout" | "todo" | "divider" | "page" | "columns" | "column" | "link"
            | "extension" => {
                let known: KnownDocumentBlockKind =
                    serde_json::from_value(value).map_err(de::Error::custom)?;
                Ok(known.into())
            }
            _ => Ok(Self::Unknown {
                type_id: type_id.to_string(),
                raw: value,
            }),
        }
    }
}

impl TryFrom<&DocumentBlockKind> for KnownDocumentBlockKind {
    type Error = &'static str;

    fn try_from(value: &DocumentBlockKind) -> Result<Self, Self::Error> {
        Ok(match value {
            DocumentBlockKind::Paragraph => Self::Paragraph,
            DocumentBlockKind::Heading { level } => Self::Heading { level: *level },
            DocumentBlockKind::Quote => Self::Quote,
            DocumentBlockKind::Code => Self::Code,
            DocumentBlockKind::Attachment => Self::Attachment,
            DocumentBlockKind::Image => Self::Image,
            DocumentBlockKind::Table => Self::Table,
            DocumentBlockKind::Callout => Self::Callout,
            DocumentBlockKind::Todo => Self::Todo,
            DocumentBlockKind::Divider => Self::Divider,
            DocumentBlockKind::Page => Self::Page,
            DocumentBlockKind::Columns => Self::Columns,
            DocumentBlockKind::Column => Self::Column,
            DocumentBlockKind::Link => Self::Link,
            DocumentBlockKind::Extension { type_id } => Self::Extension {
                type_id: type_id.clone(),
            },
            DocumentBlockKind::Unknown { .. } => return Err("unknown block kind"),
        })
    }
}

impl From<KnownDocumentBlockKind> for DocumentBlockKind {
    fn from(value: KnownDocumentBlockKind) -> Self {
        match value {
            KnownDocumentBlockKind::Paragraph => Self::Paragraph,
            KnownDocumentBlockKind::Heading { level } => Self::Heading { level },
            KnownDocumentBlockKind::Quote => Self::Quote,
            KnownDocumentBlockKind::Code => Self::Code,
            KnownDocumentBlockKind::Attachment => Self::Attachment,
            KnownDocumentBlockKind::Image => Self::Image,
            KnownDocumentBlockKind::Table => Self::Table,
            KnownDocumentBlockKind::Callout => Self::Callout,
            KnownDocumentBlockKind::Todo => Self::Todo,
            KnownDocumentBlockKind::Divider => Self::Divider,
            KnownDocumentBlockKind::Page => Self::Page,
            KnownDocumentBlockKind::Columns => Self::Columns,
            KnownDocumentBlockKind::Column => Self::Column,
            KnownDocumentBlockKind::Link => Self::Link,
            KnownDocumentBlockKind::Extension { type_id } => Self::Extension { type_id },
        }
    }
}

impl DocumentBlockKind {
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        match self {
            Self::Heading { level } if !(1..=9).contains(level) => {
                Err(SchemaValidationError::InvalidValue(format!(
                    "block {block_id} 的 heading level 必须在 1 到 9 之间"
                )))
            }
            Self::Extension { type_id } | Self::Unknown { type_id, .. }
                if type_id.trim().is_empty() =>
            {
                Err(SchemaValidationError::EmptyId("block type"))
            }
            _ => Ok(()),
        }
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RichText {
    pub text: String,
    #[serde(default)]
    pub runs: Vec<InlineRun>,
}

impl RichText {
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        let text_len = self.text.chars().count();
        // runs 为空表示整段使用默认样式，合法且是最小模型；一旦存在 runs，则必须
        // 连续覆盖整个文本，避免出现不可解释的区间空洞。
        if self.runs.is_empty() {
            return Ok(());
        }

        let mut expected_start = 0;
        for (index, run) in self.runs.iter().enumerate() {
            run.style.validate(block_id)?;
            if run.start != expected_start || run.start >= run.end || run.end > text_len {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "block {block_id} 的 RichText run[{index}] 区间无效：{}..{}，文本长度 {text_len}",
                    run.start, run.end
                )));
            }
            expected_start = run.end;
        }
        if expected_start != text_len {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 RichText runs 未覆盖全文"
            )));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct InlineRun {
    /// 下标是 Unicode scalar value 计数；浏览器输入层负责与 UTF-16 selection 做转换。
    pub start: usize,
    pub end: usize,
    pub style: InlineStyle,
}

/// Render an enclosure around one scalar, or a pair such as a two-digit number.
/// No decorative symbols are inserted into the source text.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CharacterEnclosure {
    pub shape: EnclosureShape,
    pub size: EnclosureSize,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub pair: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum EnclosureShape {
    Circle,
    Square,
    Triangle,
    Diamond,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum EnclosureSize {
    Shrink,
    Enlarge,
}

/// A strict, renderer-independent inline presentation value.
///
/// The wire format deliberately has no free-form `attrs` map.  Future values must use an
/// explicitly namespaced extension envelope rather than silently becoming part of the core
/// document style contract.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct InlineStyle {
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline_style: Option<UnderlineStyle>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline_color: Option<Color>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub double_strike: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub enclosure: Option<CharacterEnclosure>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub phonetic: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_caps: Option<FontCaps>,
    /// Extra advance per character, in CSS pixels.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub letter_spacing: Option<f32>,
    /// Horizontal glyph scale, in percent.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub char_scale: Option<u16>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub snap_to_grid: Option<bool>,
    #[serde(default)]
    pub strikethrough: bool,
    #[serde(default)]
    pub font_family: Option<String>,
    /// Optional Western override. Omission follows the base family, including after edits.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub western_font_family: Option<String>,
    /// Document type size in typographic points (1/72 inch), as in DOCX.
    #[serde(default)]
    pub font_size: Option<f32>,
    #[serde(default)]
    pub color: Option<Color>,
    #[serde(default)]
    pub highlight: Option<Color>,
    /// Character shading is retained underneath a text highlight.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shading: Option<Color>,
    #[serde(default)]
    pub vertical_align: Option<VerticalAlign>,
    #[serde(default)]
    pub link: Option<InlineLink>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum UnderlineStyle {
    Solid,
    Double,
    Thick,
    Dotted,
    Dashed,
    DotDash,
    DotDotDash,
    Wavy,
    DoubleWavy,
}

/// A display effect. Source text and scalar offsets stay unchanged.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum FontCaps {
    AllCaps,
    SmallCaps,
}

pub fn validate_character_metrics(
    spacing: Option<f32>,
    scale: Option<u16>,
) -> Result<(), SchemaValidationError> {
    if spacing.is_some_and(|v| !(-128.0..=128.0).contains(&v)) {
        return Err(SchemaValidationError::InvalidValue(
            "letterSpacing 必须介于 -128 和 128 像素之间".into(),
        ));
    }
    if scale.is_some_and(|v| !(1..=600).contains(&v)) {
        return Err(SchemaValidationError::InvalidValue(
            "charScale 必须介于 1 和 600 之间".into(),
        ));
    }
    Ok(())
}

/// A single reading repeated per base character, independent of the text offsets.
pub fn valid_phonetic(value: &str) -> bool {
    (1..=24).contains(&value.chars().count())
        && !value
            .chars()
            .any(|c| c.is_whitespace() || c.is_control() || c == '\u{feff}')
}

impl InlineStyle {
    fn validate(&self, block_id: &str) -> Result<(), SchemaValidationError> {
        validate_character_metrics(self.letter_spacing, self.char_scale)?;
        if self.phonetic.as_deref().is_some_and(|v| !valid_phonetic(v)) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的注音无效"
            )));
        }
        if self.double_strike && !self.strikethrough {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的双删除线需要启用删除线"
            )));
        }
        if self
            .underline_color
            .as_ref()
            .is_some_and(|c| !self.underline || !is_valid_color(c.as_str()))
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的下划线颜色无效或未启用下划线"
            )));
        }
        if let Some(link) = &self.link {
            link.validate()?;
        }
        if [&self.font_family, &self.western_font_family]
            .into_iter()
            .flatten()
            .any(|value| value.trim().is_empty())
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 fontFamily / westernFontFamily 必须是非空字符串"
            )));
        }
        if self
            .font_size
            .is_some_and(|value| !value.is_finite() || value <= 0.0 || value > 512.0)
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 fontSize 必须在 0 到 512 之间"
            )));
        }
        if self
            .color
            .as_ref()
            .is_some_and(|value| !is_valid_color(value.as_str()))
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 color 必须是合法的 hex/rgb 颜色"
            )));
        }
        if self
            .shading
            .as_ref()
            .is_some_and(|v| !is_valid_color(v.as_str()))
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 shading 必须是合法的 hex/rgb 颜色"
            )));
        }
        if self
            .highlight
            .as_ref()
            .is_some_and(|value| !is_valid_color(value.as_str()))
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "block {block_id} 的 highlight 必须是合法的 hex/rgb 颜色"
            )));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum VerticalAlign {
    Baseline,
    Superscript,
    Subscript,
}

/// CSS hex/rgb token carried by the persisted schema. Validation happens at the schema boundary.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(transparent)]
pub struct Color(String);

impl Color {
    pub fn new(value: impl Into<String>) -> Result<Self, String> {
        let value = value.into();
        if is_valid_color(&value) {
            Ok(Self(value))
        } else {
            Err(format!("非法颜色 token: {value}"))
        }
    }

    pub fn as_str(&self) -> &str {
        &self.0
    }
}

impl std::ops::Deref for Color {
    type Target = str;

    fn deref(&self) -> &Self::Target {
        self.as_str()
    }
}

pub(crate) fn is_valid_color(value: &str) -> bool {
    let value = value.trim();
    let hex = value.strip_prefix('#').unwrap_or("");
    if matches!(hex.len(), 3 | 4 | 6 | 8)
        && hex.chars().all(|character| character.is_ascii_hexdigit())
    {
        return true;
    }
    let lower = value.to_ascii_lowercase();
    let Some((name, body)) = lower.split_once('(') else {
        return false;
    };
    if !matches!(name, "rgb" | "rgba") || !body.ends_with(')') {
        return false;
    }
    let parts: Vec<_> = body[..body.len() - 1].split(',').map(str::trim).collect();
    if (name == "rgb" && parts.len() != 3) || (name == "rgba" && parts.len() != 4) {
        return false;
    }
    if parts[..3].iter().any(|part| part.parse::<u8>().is_err()) {
        return false;
    }
    name == "rgb"
        || parts[3]
            .parse::<f32>()
            .is_ok_and(|alpha| alpha.is_finite() && (0.0..=1.0).contains(&alpha))
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PageSetup {
    pub width: f32,
    pub height: f32,
    pub margin_top: f32,
    pub margin_right: f32,
    pub margin_bottom: f32,
    pub margin_left: f32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub grid: Option<DocumentGrid>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentGrid {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_pitch_twips: Option<u16>,
    /// Additional character advance, in 1/4096 pt.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub char_space: Option<i32>,
}

impl DocumentGrid {
    pub fn is_valid(self) -> bool {
        (self.line_pitch_twips.is_some() || self.char_space.is_some())
            && self
                .line_pitch_twips
                .is_none_or(|value| (1..=31680).contains(&value))
            && self
                .char_space
                .is_none_or(|value| (-40960..=393216).contains(&value))
    }
}

impl PageSetup {
    fn validate(&self) -> Result<(), SchemaValidationError> {
        if self.grid.is_some_and(|grid| !grid.is_valid()) {
            return Err(SchemaValidationError::InvalidValue(
                "pageSetup.grid 网格参数无效".into(),
            ));
        }
        let values = [
            ("width", self.width),
            ("height", self.height),
            ("marginTop", self.margin_top),
            ("marginRight", self.margin_right),
            ("marginBottom", self.margin_bottom),
            ("marginLeft", self.margin_left),
        ];
        if values.iter().any(|(_, value)| !value.is_finite()) {
            return Err(SchemaValidationError::InvalidValue(
                "pageSetup 只能包含有限数字".into(),
            ));
        }
        if self.width <= 0.0 || self.height <= 0.0 {
            return Err(SchemaValidationError::InvalidValue(
                "pageSetup 宽高必须大于 0".into(),
            ));
        }
        if [
            self.margin_top,
            self.margin_right,
            self.margin_bottom,
            self.margin_left,
        ]
        .iter()
        .any(|margin| *margin < 0.0)
        {
            return Err(SchemaValidationError::InvalidValue(
                "pageSetup 页边距不能为负数".into(),
            ));
        }
        if self.margin_left + self.margin_right >= self.width
            || self.margin_top + self.margin_bottom >= self.height
        {
            return Err(SchemaValidationError::InvalidValue(
                "pageSetup 页边距必须小于页面尺寸".into(),
            ));
        }
        Ok(())
    }
}

/// 表格使用稀疏 cell 模型，不复用文档 Block。
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SpreadsheetModel {
    /// Workbook-level metadata that is part of the Spreadsheet artifact, never renderer state.
    #[serde(default)]
    pub metadata: SpreadsheetMetadata,
    #[serde(default)]
    pub sheets: Vec<SheetModel>,
}

/// External navigation is limited to absolute HTTP(S) URLs without credentials.
pub fn web_link(value: &str) -> Option<url::Url> {
    if value.len() > 8192
        || value.contains('\\')
        || value.chars().any(|c| c.is_control() || c.is_whitespace())
    {
        return None;
    }
    let (scheme, rest) = value.split_once("://")?;
    if !matches!(scheme.to_ascii_lowercase().as_str(), "http" | "https") || rest.starts_with('/') {
        return None;
    }
    let parsed = url::Url::parse(value).ok()?;
    (parsed.has_host() && parsed.username().is_empty() && parsed.password().is_none())
        .then_some(parsed)
}

/// Reserved XLSX cell extension. The displayed content stays in value/formula.
pub const CELL_HYPERLINK: &str = "hyperlink";

pub const CELL_INTERNAL_LINK: &str = "internalLink";
pub const CELL_LINK_TOOLTIP: &str = "linkTooltip";

/// Keep screen tips on one line and use the same UTF-16 budget as the browser.
pub fn valid_link_tooltip(value: &str) -> bool {
    !value.trim().is_empty()
        && value.encode_utf16().count() <= 255
        && !value.chars().any(|c| {
            c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}' | '\u{2028}' | '\u{2029}')
        })
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SheetLink {
    pub sheet_id: String,
    pub range: GridRange,
}

/// Internal hyperlinks cache the resolved address for navigation. Only an
/// explicit binding follows edits in the name manager.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CellLinkTarget {
    pub sheet_id: String,
    pub range: GridRange,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub named_range: Option<NamedRangeKey>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NamedRangeKey {
    pub name: String,
    pub scope_sheet_id: Option<String>,
}

impl From<&SpreadsheetNamedRange> for CellLinkTarget {
    fn from(named: &SpreadsheetNamedRange) -> Self {
        Self {
            sheet_id: named.sheet_id.clone(),
            range: named.range,
            named_range: Some(NamedRangeKey {
                name: named.name.clone(),
                scope_sheet_id: named.scope_sheet_id.clone(),
            }),
        }
    }
}

impl CellModel {
    pub fn link_tooltip(&self) -> Option<&str> {
        self.attrs
            .get(CELL_LINK_TOOLTIP)?
            .as_str()
            .filter(|text| valid_link_tooltip(text))
    }

    pub fn internal_link(&self) -> Option<CellLinkTarget> {
        serde_json::from_value(self.attrs.get(CELL_INTERNAL_LINK)?.clone()).ok()
    }

    pub fn hyperlink(&self) -> Option<&str> {
        self.attrs
            .get(CELL_HYPERLINK)?
            .as_str()
            .filter(|url| web_link(url).is_some())
    }
}

impl SpreadsheetModel {
    /// Validate the workbook in place without requiring an owned artifact envelope.
    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        unique_ids(self.sheets.iter().map(|sheet| sheet.id.as_str()), "sheet")?;
        if let Some(active_sheet_id) = &self.metadata.active_sheet_id {
            if !self.sheets.iter().any(|sheet| &sheet.id == active_sheet_id) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "activeSheetId {} 不存在",
                    active_sheet_id
                )));
            }
        }
        let mut named_ranges = HashMap::new();
        for named in &self.metadata.named_ranges {
            if named.name.trim().is_empty()
                || named_ranges
                    .insert(
                        (
                            named.scope_sheet_id.as_deref(),
                            named.name.to_ascii_lowercase(),
                        ),
                        named,
                    )
                    .is_some()
                || !self.sheets.iter().any(|sheet| sheet.id == named.sheet_id)
                || named
                    .scope_sheet_id
                    .as_ref()
                    .is_some_and(|id| !self.sheets.iter().any(|sheet| &sheet.id == id))
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "named range {} 无效、重名或引用未知 sheet",
                    named.name
                )));
            }
            named.range.validate(&named.sheet_id)?;
        }
        for sheet in &self.sheets {
            pivot::validate(sheet, &self.sheets)?;
            smart_table::validate(sheet)?;
            if sheet.name.trim().is_empty() {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {} 名称不能为空",
                    sheet.id
                )));
            }
            // Strict row-major order proves uniqueness. Imported sheets may
            // arrive in arbitrary order and still require the full set check.
            let ordered = sheet
                .cells
                .windows(2)
                .all(|pair| (pair[0].row, pair[0].column) < (pair[1].row, pair[1].column));
            let mut cells = HashSet::new();
            for cell in &sheet.cells {
                if cell.attrs.contains_key(CELL_LINK_TOOLTIP)
                    && (cell.link_tooltip().is_none()
                        || !(cell.attrs.contains_key(CELL_HYPERLINK)
                            || cell.attrs.contains_key(CELL_INTERNAL_LINK)))
                {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "sheet {} 的 cell ({}, {}) 链接提示无效",
                        sheet.id, cell.row, cell.column
                    )));
                }
                if cell.attrs.contains_key(CELL_HYPERLINK) && cell.hyperlink().is_none() {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "sheet {} 的 cell ({}, {}) 网页链接无效",
                        sheet.id, cell.row, cell.column
                    )));
                }
                if cell.attrs.contains_key(CELL_INTERNAL_LINK) {
                    let valid = !cell.attrs.contains_key(CELL_HYPERLINK)
                        && cell.internal_link().is_some_and(|link| {
                            self.sheets.iter().any(|s| s.id == link.sheet_id)
                                && link.range.validate(&link.sheet_id).is_ok()
                                && link.range.end_row < 1_048_576
                                && link.range.end_column < 16_384
                                && link.named_range.as_ref().is_none_or(|key| {
                                    named_ranges
                                        .get(&(
                                            key.scope_sheet_id.as_deref(),
                                            key.name.to_ascii_lowercase(),
                                        ))
                                        .is_some_and(|named| {
                                            named.name == key.name
                                                && named.sheet_id == link.sheet_id
                                                && named.range == link.range
                                        })
                                })
                        });
                    if !valid {
                        return Err(SchemaValidationError::InvalidValue(format!(
                            "sheet {} 的 cell ({}, {}) 表内链接无效",
                            sheet.id, cell.row, cell.column
                        )));
                    }
                }
                if !ordered && !cells.insert((cell.row, cell.column)) {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "sheet {} 的 cell ({}, {}) 重复",
                        sheet.id, cell.row, cell.column
                    )));
                }
                if let Some(style) = &cell.style {
                    style
                        .borders
                        .as_ref()
                        .map_or(Ok(()), |borders| borders.validate(&sheet.id))?;
                }
            }
            sheet.metadata.validate(&sheet.id)?;
        }
        Ok(())
    }
}

/// Spreadsheet 的 workbook 级设置。它们是持久化语义，不包含 viewport 的像素位置。
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SpreadsheetMetadata {
    #[serde(default)]
    pub active_sheet_id: Option<String>,
    #[serde(default)]
    pub calculation_mode: CalculationMode,
    #[serde(default)]
    pub date_system: DateSystem,
    #[serde(default)]
    pub named_ranges: Vec<SpreadsheetNamedRange>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SpreadsheetNamedRange {
    pub name: String,
    #[serde(default)]
    pub scope_sheet_id: Option<String>,
    pub sheet_id: String,
    pub range: GridRange,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum CalculationMode {
    #[default]
    Automatic,
    Manual,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum DateSystem {
    #[default]
    Excel1900,
    Excel1904,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetModel {
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub cells: Vec<CellModel>,
    #[serde(default)]
    pub metadata: SheetMetadata,
}

/// Sparse column layout in CSS pixels at 100% zoom. Hiding keeps the width.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SheetColumnLayout {
    pub column: u32,
    #[serde(default)]
    pub width: Option<u32>,
    #[serde(default)]
    pub hidden: bool,
}

/// Sparse, persisted row layout. Height uses Office points (1 pt = 4/3 CSS px).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetRowLayout {
    pub row: u32,
    #[serde(default)]
    pub height: Option<f64>,
    #[serde(default)]
    pub hidden: bool,
}

/// A chart references its owning sheet's live cells. Calculated values and
/// renderer output are projections and are never written into the snapshot.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SpreadsheetChart {
    pub id: String,
    pub title: String,
    #[serde(rename = "type")]
    pub chart_type: SpreadsheetChartType,
    pub range: GridRange,
    pub series_in_rows: bool,
    pub show_legend: bool,
    pub show_data_labels: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub frame: Option<SpreadsheetChartFrame>,
}

/// Absolute worksheet coordinates in CSS pixels at 100% zoom. Independent
/// of data range edits, row heights, column widths and the viewer's scroll.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SpreadsheetChartFrame {
    pub x: u32,
    pub y: u32,
    pub width: u32,
    pub height: u32,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SpreadsheetChartType {
    Column,
    Bar,
    Line,
    Area,
    Pie,
    Donut,
    Scatter,
}

/// One inclusive row or column outline group on a worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct OutlineGroup {
    pub start: u32,
    pub end: u32,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub collapsed: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum OutlineAxis {
    Row,
    Column,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum OutlineAxisTarget {
    Row,
    Column,
    Both,
}

/// Worksheet metadata and data-management rules. Rules are typed so adapters can report loss
/// explicitly instead of putting opaque renderer flags into `CellModel.attrs`.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetMetadata {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub smart_table: Option<SmartTable>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub pivots: Vec<SpreadsheetPivot>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub charts: Vec<SpreadsheetChart>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub row_layout: Vec<SheetRowLayout>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub column_layout: Vec<SheetColumnLayout>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub row_groups: Vec<OutlineGroup>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub column_groups: Vec<OutlineGroup>,
    #[serde(default)]
    pub visibility: SheetVisibility,
    #[serde(default)]
    pub row_count: Option<u32>,
    #[serde(default)]
    pub column_count: Option<u32>,
    #[serde(default)]
    pub freeze: FreezePane,
    #[serde(default)]
    pub auto_filter: Option<FilterSpec>,
    #[serde(default)]
    pub sort: Option<SortSpec>,
    #[serde(default)]
    pub conditional_formats: Vec<ConditionalFormatRule>,
    #[serde(default)]
    pub data_validations: Vec<DataValidationRule>,
    #[serde(default)]
    pub merged_ranges: Vec<GridRange>,
    #[serde(default)]
    pub media: Vec<SheetMedia>,
}

/// Validates outline group invariants: `start <= end`, within worksheet axis limit,
/// no exact duplicates, no partial overlaps (must be disjoint or strictly nested),
/// and maximum nesting depth of 8.
pub fn validate_outline_groups(
    groups: &[OutlineGroup],
    limit: u32,
    sheet_id: &str,
    axis_label: &str,
) -> Result<(), SchemaValidationError> {
    for (i, group) in groups.iter().enumerate() {
        if group.start > group.end || group.end >= limit {
            return Err(SchemaValidationError::InvalidValue(format!(
                "sheet {sheet_id} {axis_label}分组范围无效：[{}..={}]",
                group.start, group.end
            )));
        }
        let mut depth: usize = 1;
        for (j, other) in groups.iter().enumerate() {
            if i == j {
                continue;
            }
            if group.start == other.start && group.end == other.end {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} {axis_label}分组存在重复范围：[{}..={}]",
                    group.start, group.end
                )));
            }
            let disjoint = group.end < other.start || other.end < group.start;
            if disjoint {
                continue;
            }
            let other_contains = other.start <= group.start && group.end <= other.end;
            let group_contains = group.start <= other.start && other.end <= group.end;
            if !other_contains && !group_contains {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} {axis_label}分组不能部分重叠"
                )));
            }
            if other_contains {
                depth += 1;
            }
        }
        if depth > 8 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "sheet {sheet_id} {axis_label}分组嵌套层级不能超过 8 级"
            )));
        }
    }
    Ok(())
}

impl SheetMetadata {
    fn validate(&self, sheet_id: &str) -> Result<(), SchemaValidationError> {
        let mut rows = std::collections::HashSet::new();
        let mut columns = std::collections::HashSet::new();
        for entry in &self.column_layout {
            if entry.column >= self.column_count.unwrap_or(16_384).min(16_384)
                || !columns.insert(entry.column)
                || entry.width.is_some_and(|w| !(1..=1785).contains(&w))
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {} column layout 无效",
                    sheet_id
                )));
            }
        }
        for entry in &self.row_layout {
            if entry.row >= self.row_count.unwrap_or(1_048_576)
                || !rows.insert(entry.row)
                || entry
                    .height
                    .is_some_and(|h| !h.is_finite() || h <= 0.0 || h > 409.5)
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {} row layout 无效",
                    sheet_id
                )));
            }
        }
        if self.freeze.rows > self.row_count.unwrap_or(u32::MAX)
            || self.freeze.columns > self.column_count.unwrap_or(u32::MAX)
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "sheet {} freeze pane 超出 worksheet 边界",
                sheet_id
            )));
        }
        unique_ids(
            self.charts.iter().map(|chart| chart.id.as_str()),
            "spreadsheet chart",
        )?;
        unique_ids(
            self.media.iter().map(|item| item.id.as_str()),
            "spreadsheet media",
        )?;
        let mut occupied = HashSet::new();
        for item in &self.media {
            let r = item.anchor;
            r.validate(sheet_id)?;
            let single = item.relationship != SheetMediaKind::FloatingImage;
            if single
                && self.merged_ranges.iter().any(|m| {
                    (m.start_row..=m.end_row).contains(&r.start_row)
                        && (m.start_column..=m.end_column).contains(&r.start_column)
                        && (m.start_row, m.start_column) != (r.start_row, r.start_column)
                })
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 的合并区域会遮住图片或附件，请先移动到左上角"
                )));
            }
            if item.target.is_empty()
                || item.target.len() > 128
                || !item
                    .target
                    .bytes()
                    .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'-' | b'_'))
                || item.content_type.trim().is_empty()
                || item.content_type.len() > 255
                || item.content_type.chars().any(char::is_control)
                || (item.relationship != SheetMediaKind::Attachment
                    && !matches!(
                        item.content_type.as_str(),
                        "image/png" | "image/jpeg" | "image/gif" | "image/webp"
                    ))
                || r.end_row >= 1_048_576
                || r.end_column >= 16_384
                || single
                    && (r.start_row != r.end_row
                        || r.start_column != r.end_column
                        || !occupied.insert((r.start_row, r.start_column)))
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 的图片或附件引用、格式或位置无效"
                )));
            }
        }
        for chart in &self.charts {
            chart.range.validate(sheet_id)?;
            if chart.frame.is_some_and(|frame| {
                frame.x > 16_000_000
                    || frame.y > 32_000_000
                    || !(200..=4096).contains(&frame.width)
                    || !(128..=4096).contains(&frame.height)
            }) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {} 图表位置或尺寸超出边界",
                    sheet_id
                )));
            }
            if chart.range.end_row >= 1_048_576 || chart.range.end_column >= 16_384 {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {} 图表数据区域超出工作表边界",
                    sheet_id
                )));
            }
        }
        for range in &self.merged_ranges {
            range.validate(sheet_id)?;
        }
        for rule in &self.conditional_formats {
            rule.range.validate(sheet_id)?;
            if !rule.predicate.valid_visual() {
                return Err(SchemaValidationError::InvalidValue(
                    "条件格式的阈值、颜色或图标集无效".into(),
                ));
            }
            match &rule.predicate {
                ConditionalPredicate::Top10 { rank, percent, .. }
                    if *rank > if *percent { 100 } else { 1000 } =>
                {
                    return Err(SchemaValidationError::InvalidValue(
                        "条件格式排名超出范围".into(),
                    ));
                }
                ConditionalPredicate::AboveAverage { deviations, .. } if *deviations > 3 => {
                    return Err(SchemaValidationError::InvalidValue(
                        "条件格式的标准差倍数不能超过 3".into(),
                    ));
                }
                _ => {}
            }
        }
        for rule in &self.data_validations {
            rule.range.validate(sheet_id)?;
            rule.validate_options()?;
        }
        validate_outline_groups(&self.row_groups, 1_048_576, sheet_id, "行")?;
        validate_outline_groups(&self.column_groups, 16_384, sheet_id, "列")?;
        if let Some(filter) = &self.auto_filter {
            filter.range.validate(sheet_id)?;
            for column in &filter.columns {
                if !filter.range.contains_column(column.column) {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "sheet {} filter column {} 超出范围",
                        sheet_id, column.column
                    )));
                }
                column.predicate.validate(sheet_id)?;
            }
        }
        if let Some(sort) = &self.sort {
            sort.range.validate(sheet_id)?;
            for key in &sort.keys {
                if !sort.range.contains_column(key.column) {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "sheet {} sort column {} 超出范围",
                        sheet_id, key.column
                    )));
                }
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SheetVisibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FreezePane {
    pub rows: u32,
    pub columns: u32,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GridRange {
    pub start_row: u32,
    pub start_column: u32,
    pub end_row: u32,
    pub end_column: u32,
}

impl GridRange {
    fn validate(&self, sheet_id: &str) -> Result<(), SchemaValidationError> {
        if self.start_row > self.end_row || self.start_column > self.end_column {
            return Err(SchemaValidationError::InvalidValue(format!(
                "sheet {} GridRange 起点不得超过终点",
                sheet_id
            )));
        }
        Ok(())
    }

    fn contains_column(&self, column: u32) -> bool {
        self.start_column <= column && column <= self.end_column
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FilterSpec {
    pub range: GridRange,
    #[serde(default)]
    pub columns: Vec<FilterColumn>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FilterColumn {
    pub column: u32,
    pub predicate: FilterPredicate,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum FilterPredicate {
    Values(Vec<Value>),
    Contains(String),
    NotContains(String),
    Equals(Value),
    NotEquals(Value),
    StartsWith(String),
    EndsWith(String),
    GreaterThan(f64),
    GreaterThanOrEqual(f64),
    LessThan(f64),
    LessThanOrEqual(f64),
    Between { min: f64, max: f64 },
    IsBlank,
    IsNotBlank,
    FillColor(Option<String>),
    FontColor(Option<String>),
    Icon(Option<ConditionalIcon>),
}

#[derive(Debug, Clone, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct ConditionalIcon {
    pub icons: String,
    pub index: u8,
}

pub fn icon_count(icons: &str) -> Option<usize> {
    match icons {
        "3Arrows" | "3ArrowsGray" | "3Flags" | "3TrafficLights1" | "3TrafficLights2" | "3Signs"
        | "3Symbols" | "3Symbols2" => Some(3),
        "4Arrows" | "4ArrowsGray" | "4RedToBlack" | "4Rating" | "4TrafficLights" => Some(4),
        "5Arrows" | "5ArrowsGray" | "5Rating" | "5Quarters" => Some(5),
        _ => None,
    }
}

impl ConditionalIcon {
    pub fn valid(&self) -> bool {
        icon_count(&self.icons).is_some_and(|n| usize::from(self.index) < n)
    }
}

impl FilterPredicate {
    pub fn validate(&self, sheet_id: &str) -> Result<(), SchemaValidationError> {
        match self {
            Self::GreaterThan(n)
            | Self::GreaterThanOrEqual(n)
            | Self::LessThan(n)
            | Self::LessThanOrEqual(n)
                if !n.is_finite() =>
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 筛选数值条件无效"
                )));
            }
            Self::Between { min, max } if !min.is_finite() || !max.is_finite() || min > max => {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 介于筛选范围无效"
                )));
            }
            Self::Icon(Some(icon)) if !icon.valid() => {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 图标筛选值无效"
                )));
            }
            Self::FillColor(Some(color)) | Self::FontColor(Some(color))
                if color.len() > 96 || color.chars().any(char::is_control) =>
            {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 颜色筛选值无效"
                )));
            }
            _ => {}
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SortSpec {
    pub range: GridRange,
    #[serde(default)]
    pub keys: Vec<SortKey>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SortDirection {
    Ascending,
    Descending,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SortKey {
    pub column: u32,
    pub direction: SortDirection,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ConditionalFormatRule {
    pub id: String,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub stop_if_true: bool,
    pub range: GridRange,
    pub predicate: ConditionalPredicate,
    #[serde(default)]
    pub style: CellStyle,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum ConditionalPredicate {
    CellIs {
        operator: ComparisonOperator,
        value: Value,
    },
    Formula(String),
    Top10 {
        rank: u32,
        percent: bool,
        bottom: bool,
    },
    AboveAverage {
        above: bool,
        equal: bool,
        deviations: u8,
    },
    ColorScale {
        min: String,
        max: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        low: Option<ConditionalThreshold>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        high: Option<ConditionalThreshold>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        middle: Option<ScaleMidpoint>,
    },
    #[serde(rename_all = "camelCase")]
    DataBar {
        color: String,
        low: ConditionalThreshold,
        high: ConditionalThreshold,
        min_length: u8,
        max_length: u8,
        show_value: bool,
    },
    #[serde(rename_all = "camelCase")]
    IconSet {
        icons: String,
        thresholds: Vec<IconThreshold>,
        reverse: bool,
        show_value: bool,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum ConditionalThreshold {
    Min,
    Max,
    Num(f64),
    Percent(f64),
    Percentile(f64),
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ScaleMidpoint {
    pub threshold: ConditionalThreshold,
    pub color: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct IconThreshold {
    pub threshold: ConditionalThreshold,
    pub exclusive: bool,
}

impl ConditionalThreshold {
    fn valid(self) -> bool {
        match self {
            Self::Min | Self::Max => true,
            Self::Num(n) => n.is_finite(),
            Self::Percent(n) | Self::Percentile(n) => (0.0..=100.0).contains(&n),
        }
    }
}

impl ConditionalPredicate {
    pub fn valid_visual(&self) -> bool {
        use ConditionalThreshold::*;
        let rgb = |s: &str| {
            s.len() == 7
                && s.starts_with('#')
                && s.as_bytes()[1..].iter().all(u8::is_ascii_hexdigit)
        };
        let ordered = |a: ConditionalThreshold, b: ConditionalThreshold| {
            a.valid()
                && b.valid()
                && match (a, b) {
                    (Num(x), Num(y))
                    | (Percent(x), Percent(y))
                    | (Percentile(x), Percentile(y)) => x <= y,
                    (Max, _) | (_, Min) => false,
                    _ => true,
                }
        };
        match self {
            Self::ColorScale {
                min,
                max,
                low,
                high,
                middle,
            } => {
                let (lo, hi) = (low.unwrap_or(Min), high.unwrap_or(Max));
                // Existing two-color rules can use short or unprefixed hex.
                let endpoint = |c: &str| {
                    let hex = c.strip_prefix('#').unwrap_or(c);
                    matches!(hex.len(), 3 | 6) && hex.bytes().all(|b| b.is_ascii_hexdigit())
                };
                endpoint(min)
                    && endpoint(max)
                    && ordered(lo, hi)
                    && middle.as_ref().is_none_or(|m| {
                        rgb(&m.color) && ordered(lo, m.threshold) && ordered(m.threshold, hi)
                    })
            }
            Self::DataBar {
                color,
                low,
                high,
                min_length,
                max_length,
                ..
            } => {
                rgb(color) && ordered(*low, *high) && min_length <= max_length && *max_length <= 100
            }
            Self::IconSet {
                icons, thresholds, ..
            } => {
                icon_count(icons) == Some(thresholds.len())
                    && thresholds.iter().all(|t| t.threshold.valid())
                    // The first cfvo denotes the fallback bucket, with no lower cutoff.
                    && thresholds[1..]
                        .windows(2)
                        .all(|pair| ordered(pair[0].threshold, pair[1].threshold))
            }
            _ => true,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ComparisonOperator {
    Equal,
    NotEqual,
    GreaterThan,
    GreaterThanOrEqual,
    LessThan,
    LessThanOrEqual,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ValidationOperator {
    #[default]
    Between,
    NotBetween,
    Equal,
    NotEqual,
    GreaterThan,
    GreaterThanOrEqual,
    LessThan,
    LessThanOrEqual,
}

impl ValidationOperator {
    pub fn is_default(&self) -> bool {
        matches!(self, Self::Between)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DataValidationRule {
    pub id: String,
    pub range: GridRange,
    pub kind: DataValidationKind,
    #[serde(default)]
    pub allow_blank: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub multiple: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub warning_only: bool,
    #[serde(default)]
    pub error_message: Option<String>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub option_colors: BTreeMap<String, String>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum DataValidationKind {
    List(Vec<String>),
    ListRange(String),
    WholeNumber {
        #[serde(default)]
        min: i64,
        #[serde(default)]
        max: i64,
        #[serde(default, skip_serializing_if = "ValidationOperator::is_default")]
        operator: ValidationOperator,
    },
    Decimal {
        #[serde(default)]
        min: f64,
        #[serde(default)]
        max: f64,
        #[serde(default, skip_serializing_if = "ValidationOperator::is_default")]
        operator: ValidationOperator,
    },
    Date {
        #[serde(default)]
        min_serial: f64,
        #[serde(default)]
        max_serial: f64,
        #[serde(default, skip_serializing_if = "ValidationOperator::is_default")]
        operator: ValidationOperator,
    },
    TextLength {
        #[serde(default, skip_serializing_if = "Option::is_none")]
        min: Option<u32>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        max: Option<u32>,
        #[serde(default, skip_serializing_if = "ValidationOperator::is_default")]
        operator: ValidationOperator,
    },
    Unique,
    CustomFormula(String),
}

pub const MULTI_SELECT_SEPARATORS: &[char] = &[',', '，', ';', '；', '、', '\r', '\n'];

impl DataValidationRule {
    pub fn validate_options(&self) -> Result<(), SchemaValidationError> {
        if self.option_colors.len() > 512
            || self.option_colors.values().any(|color| {
                color.trim().is_empty() || color.len() > 64 || color.chars().any(char::is_control)
            })
        {
            return Err(SchemaValidationError::InvalidValue(
                "下拉选项颜色配置无效".into(),
            ));
        }
        match &self.kind {
            DataValidationKind::ListRange(reference) => {
                if reference.trim().is_empty() {
                    return Err(SchemaValidationError::InvalidValue(
                        "下拉引用区域不能为空".into(),
                    ));
                }
            }
            DataValidationKind::Decimal { min, max, operator } => {
                if !min.is_finite() || !max.is_finite() {
                    return Err(SchemaValidationError::InvalidValue(
                        "小数验证范围必须为有效数字".into(),
                    ));
                }
                if matches!(
                    operator,
                    ValidationOperator::Between | ValidationOperator::NotBetween
                ) && min > max
                {
                    return Err(SchemaValidationError::InvalidValue(
                        "验证最小值不能大于最大值".into(),
                    ));
                }
            }
            DataValidationKind::WholeNumber { min, max, operator } => {
                if matches!(
                    operator,
                    ValidationOperator::Between | ValidationOperator::NotBetween
                ) && min > max
                {
                    return Err(SchemaValidationError::InvalidValue(
                        "验证最小值不能大于最大值".into(),
                    ));
                }
            }
            DataValidationKind::Date {
                min_serial,
                max_serial,
                operator,
            } => {
                if !min_serial.is_finite() || !max_serial.is_finite() {
                    return Err(SchemaValidationError::InvalidValue(
                        "日期验证范围必须为有效序列号".into(),
                    ));
                }
                if matches!(
                    operator,
                    ValidationOperator::Between | ValidationOperator::NotBetween
                ) && min_serial > max_serial
                {
                    return Err(SchemaValidationError::InvalidValue(
                        "开始日期不能晚于结束日期".into(),
                    ));
                }
            }
            DataValidationKind::TextLength { min, max, operator } => match operator {
                ValidationOperator::Between | ValidationOperator::NotBetween => {
                    if min.is_none() && max.is_none() {
                        return Err(SchemaValidationError::InvalidValue(
                            "文本长度验证需要至少指定一个边界".into(),
                        ));
                    }
                    if let (Some(lo), Some(hi)) = (min, max) {
                        if lo > hi {
                            return Err(SchemaValidationError::InvalidValue(
                                "文本长度最小值不能大于最大值".into(),
                            ));
                        }
                    }
                }
                _ => {
                    if min.or(*max).is_none() {
                        return Err(SchemaValidationError::InvalidValue(
                            "文本长度验证需要指定目标长度".into(),
                        ));
                    }
                }
            },
            DataValidationKind::List(_)
            | DataValidationKind::Unique
            | DataValidationKind::CustomFormula(_) => {}
        }
        if !self.multiple {
            return Ok(());
        }
        match &self.kind {
            DataValidationKind::List(options) => {
                let mut seen = HashSet::new();
                if options.is_empty()
                    || options.iter().any(|item| {
                        item.trim().is_empty()
                            || item.trim() != item
                            || item.contains(MULTI_SELECT_SEPARATORS)
                            || !seen.insert(item)
                    })
                {
                    return Err(SchemaValidationError::InvalidValue(
                        "多选项不能重复、留空、带首尾空格或包含逗号、分号、顿号和换行".into(),
                    ));
                }
            }
            DataValidationKind::ListRange(_) => {}
            _ => {
                return Err(SchemaValidationError::InvalidValue(
                    "只有下拉列表可以多选".into(),
                ));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellStyle {
    #[serde(default)]
    pub number_format: Option<String>,
    #[serde(default)]
    pub font: Option<FontStyle>,
    #[serde(default)]
    pub fill: Option<FillStyle>,
    #[serde(default)]
    pub alignment: Option<AlignmentStyle>,
    #[serde(default)]
    pub borders: Option<CellBorders>,
}

/// One cell border edge. `style` uses the common spreadsheet vocabulary so a
/// future XLSX adapter can map it without translation.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellBorderEdge {
    #[serde(default)]
    pub style: Option<String>,
    #[serde(default)]
    pub color: Option<String>,
}

/// The four edges of one cell. `None` fields mean "no border on that side".
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellBorders {
    #[serde(default)]
    pub top: Option<CellBorderEdge>,
    #[serde(default)]
    pub bottom: Option<CellBorderEdge>,
    #[serde(default)]
    pub left: Option<CellBorderEdge>,
    #[serde(default)]
    pub right: Option<CellBorderEdge>,
}

impl CellBorders {
    /// Rejects unknown border style words at the schema boundary so renderers
    /// and the future XLSX adapter share one closed vocabulary.
    const KNOWN_STYLES: &'static [&'static str] = &[
        "thin", "medium", "thick", "dashed", "dotted", "double", "hair",
    ];

    pub fn validate(&self, sheet_id: &str) -> Result<(), SchemaValidationError> {
        for (side, edge) in [
            ("top", &self.top),
            ("bottom", &self.bottom),
            ("left", &self.left),
            ("right", &self.right),
        ] {
            let Some(edge) = edge else { continue };
            if let Some(style) = &edge.style {
                if !Self::KNOWN_STYLES.contains(&style.as_str()) {
                    return Err(SchemaValidationError::InvalidValue(format!(
                        "sheet {sheet_id} 边框 {side} 样式无效：{style}"
                    )));
                }
            }
            if edge.style.is_none() && edge.color.is_none() {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "sheet {sheet_id} 边框 {side} 的样式与颜色不能同时为空"
                )));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FontStyle {
    #[serde(default)]
    pub family: Option<String>,
    #[serde(default)]
    pub size: Option<f32>,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub strikethrough: bool,
    #[serde(default)]
    pub underline: bool,
    #[serde(default)]
    pub color: Option<String>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FillStyle {
    #[serde(default)]
    pub foreground: Option<String>,
    #[serde(default)]
    pub background: Option<String>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AlignmentStyle {
    #[serde(default)]
    pub horizontal: Option<String>,
    #[serde(default)]
    pub vertical: Option<String>,
    #[serde(default)]
    pub wrap: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetMedia {
    pub id: String,
    pub relationship: SheetMediaKind,
    pub content_type: String,
    /// Stable id of a resource owned by this artifact, never a URL or a path.
    pub target: String,
    pub anchor: GridRange,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SheetMediaKind {
    CellImage,
    FloatingImage,
    Attachment,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellModel {
    pub row: u32,
    pub column: u32,
    #[serde(default)]
    pub value: Option<Value>,
    #[serde(default)]
    pub formula: Option<String>,
    #[serde(default)]
    pub attrs: Map<String, Value>,
    /// Typed cell style. `attrs` remains only for adapter-owned extensions and is never used for
    /// core formatting, so spreadsheet consumers can validate styles without guessing keys.
    #[serde(default)]
    pub style: Option<CellStyle>,
}

/// 幻灯片使用 scene graph；白板复用 scene element，但拥有自己的 camera。
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct LegacyPresentationModel {
    #[serde(default)]
    pub slides: Vec<LegacySlideModel>,
    /// Theme tokens are presentation-scoped rather than renderer state.  Keeping them on the
    /// artifact lets PPTX import/export preserve a stable theme identity without leaking theme
    /// details into Document or the canvas renderer.
    #[serde(default)]
    pub theme: Option<LegacyPresentationTheme>,
}

impl LegacyPresentationModel {
    /// Validates the retired v4 Presentation scene graph for the offline v4 → v5 compiler.
    ///
    /// This remains crate-private: no HTTP, WASM or browser path can call it to accept a legacy
    /// payload after the destructive v5 cutover.
    pub(crate) fn validate(&self) -> Result<(), SchemaValidationError> {
        unique_ids(self.slides.iter().map(|slide| slide.id.as_str()), "slide")?;
        for slide in &self.slides {
            validate_scene_elements(&slide.elements, &format!("slide {}", slide.id))?;
            validate_slide_metadata(slide, &self.theme)?;
        }
        if let Some(theme) = &self.theme {
            theme.validate()?;
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct LegacySlideModel {
    pub id: String,
    /// Human-readable slide title from the source package. It is metadata, not renderer state.
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub elements: Vec<SceneElement>,
    /// Speaker notes remain part of the slide artifact and are not rendered as scene elements.
    #[serde(default)]
    pub notes: Option<String>,
    /// Playback order is explicit and stable; renderers may ignore it when in edit mode.
    #[serde(default)]
    pub animations: Vec<LegacyPresentationAnimation>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct LegacyPresentationTheme {
    pub id: String,
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub colors: BTreeMap<String, String>,
    #[serde(default)]
    pub fonts: BTreeMap<String, String>,
}

impl LegacyPresentationTheme {
    fn validate(&self) -> Result<(), SchemaValidationError> {
        if self.id.trim().is_empty() {
            return Err(SchemaValidationError::EmptyId("presentation theme"));
        }
        for (name, color) in &self.colors {
            if name.trim().is_empty() || !is_css_color(color) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "presentation theme color {name} 无效"
                )));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct LegacyPresentationAnimation {
    pub id: String,
    pub target_element_id: String,
    pub effect: String,
    pub order: u32,
    #[serde(default)]
    pub duration_ms: u32,
}

impl Default for LegacyPresentationAnimation {
    fn default() -> Self {
        Self {
            id: String::new(),
            target_element_id: String::new(),
            effect: "appear".into(),
            order: 0,
            duration_ms: 0,
        }
    }
}

fn validate_slide_metadata(
    slide: &LegacySlideModel,
    theme: &Option<LegacyPresentationTheme>,
) -> Result<(), SchemaValidationError> {
    let mut animation_ids = HashSet::new();
    let element_ids: HashSet<&str> = slide
        .elements
        .iter()
        .map(|element| element.id.as_str())
        .collect();
    for animation in &slide.animations {
        if animation.id.trim().is_empty() {
            return Err(SchemaValidationError::EmptyId("presentation animation"));
        }
        if !animation_ids.insert(animation.id.as_str()) {
            return Err(SchemaValidationError::DuplicateId("presentation animation"));
        }
        if !element_ids.contains(animation.target_element_id.as_str()) {
            return Err(SchemaValidationError::MissingReference {
                owner: animation.id.clone(),
                target: animation.target_element_id.clone(),
            });
        }
        if animation.effect.trim().is_empty() {
            return Err(SchemaValidationError::InvalidValue(format!(
                "animation {} effect 不能为空",
                animation.id
            )));
        }
    }
    if theme.is_some() && slide.name.trim().is_empty() {
        // Empty names are valid for legacy slides; this branch intentionally does not reject them.
    }
    Ok(())
}

fn is_css_color(value: &str) -> bool {
    let value = value.trim();
    value.starts_with('#') && (value.len() == 4 || value.len() == 7 || value.len() == 9)
        || value.starts_with("rgb(")
        || value.starts_with("rgba(")
        || value.starts_with("var(")
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapModel {
    /// Shared document settings. Viewport color mode, zoom, pan and selection
    /// deliberately stay out of the persisted Artifact.
    pub settings: MindmapSettings,
    pub root: Option<String>,
    #[serde(default)]
    pub nodes: Vec<MindmapNode>,
    /// Optional cross-links between nodes. Parent/child hierarchy remains the
    /// canonical tree; edges are explicit graph semantics and are validated as
    /// references, never inferred by a renderer.
    #[serde(default)]
    pub edges: Vec<MindmapEdge>,
    #[serde(default)]
    pub summaries: Vec<MindmapSummary>,
    #[serde(default)]
    pub boundaries: Vec<MindmapBoundary>,
    #[serde(default)]
    pub formulas: Vec<MindmapFormula>,
}

impl MindmapModel {
    /// Validate graph identity, parent reachability, rich content, typed style and assets.
    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        self.settings.validate()?;
        unique_ids(
            self.nodes.iter().map(|node| node.id.as_str()),
            "mindmap node",
        )?;
        unique_ids(
            self.edges.iter().map(|edge| edge.id.as_str()),
            "mindmap edge",
        )?;
        unique_ids(
            self.summaries.iter().map(|summary| summary.id.as_str()),
            "mindmap summary",
        )?;
        unique_ids(
            self.boundaries.iter().map(|boundary| boundary.id.as_str()),
            "mindmap boundary",
        )?;
        unique_ids(
            self.formulas.iter().map(|formula| formula.id.as_str()),
            "mindmap formula",
        )?;
        let mut entity_ids = HashSet::new();
        for (kind, id) in self
            .nodes
            .iter()
            .map(|item| ("node", item.id.as_str()))
            .chain(self.edges.iter().map(|item| ("edge", item.id.as_str())))
            .chain(
                self.summaries
                    .iter()
                    .map(|item| ("summary", item.id.as_str())),
            )
            .chain(
                self.boundaries
                    .iter()
                    .map(|item| ("boundary", item.id.as_str())),
            )
            .chain(
                self.formulas
                    .iter()
                    .map(|item| ("formula", item.id.as_str())),
            )
        {
            if id.trim().is_empty() {
                return Err(SchemaValidationError::EmptyId("mindmap entity"));
            }
            if !entity_ids.insert(id) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap {kind} id 与其它 graph entity 重复：{id}"
                )));
            }
        }
        let by_id: HashMap<&str, &MindmapNode> = self
            .nodes
            .iter()
            .map(|node| (node.id.as_str(), node))
            .collect();
        if self.nodes.is_empty() {
            if self.root.is_some() {
                return Err(SchemaValidationError::InvalidValue(
                    "空 mindmap 不能设置 root".into(),
                ));
            }
            if !self.edges.is_empty() {
                return Err(SchemaValidationError::InvalidValue(
                    "空 mindmap 不能设置 edge".into(),
                ));
            }
            if !self.summaries.is_empty()
                || !self.boundaries.is_empty()
                || !self.formulas.is_empty()
            {
                return Err(SchemaValidationError::InvalidValue(
                    "空 mindmap 不能设置高级结构".into(),
                ));
            }
            return Ok(());
        }
        let root = self.root.as_deref().ok_or_else(|| {
            SchemaValidationError::InvalidValue("非空 mindmap 必须设置 root".into())
        })?;
        let root_node = by_id
            .get(root)
            .ok_or_else(|| SchemaValidationError::MissingReference {
                owner: "mindmap root".into(),
                target: root.to_string(),
            })?;
        if root_node.parent_id.is_some() {
            return Err(SchemaValidationError::InvalidValue(
                "mindmap root 不能有 parentId".into(),
            ));
        }
        for node in &self.nodes {
            if let Some(parent_id) = &node.parent_id {
                if parent_id == &node.id {
                    return Err(SchemaValidationError::BlockCycle(node.id.clone()));
                }
                if !by_id.contains_key(parent_id.as_str()) {
                    return Err(SchemaValidationError::MissingReference {
                        owner: node.id.clone(),
                        target: parent_id.clone(),
                    });
                }
            } else if node.id != root {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap 节点 {} 缺少 parentId",
                    node.id
                )));
            }
            if let Some(content) = &node.content {
                content.validate(&node.id)?;
            }
            node.style.validate(&node.id)?;
            node.supplement.validate(&node.id)?;
        }
        let node_ids: HashSet<&str> = by_id.keys().copied().collect();
        for edge in &self.edges {
            if edge.source_id == edge.target_id {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap edge {} 不能连接自身",
                    edge.id
                )));
            }
            if !node_ids.contains(edge.source_id.as_str()) {
                return Err(SchemaValidationError::MissingReference {
                    owner: edge.id.clone(),
                    target: edge.source_id.clone(),
                });
            }
            if !node_ids.contains(edge.target_id.as_str()) {
                return Err(SchemaValidationError::MissingReference {
                    owner: edge.id.clone(),
                    target: edge.target_id.clone(),
                });
            }
            if let Some(label) = &edge.label {
                label.validate(&edge.id)?;
            }
            edge.style.validate(&edge.id)?;
        }
        for summary in &self.summaries {
            let start = by_id.get(summary.start_node_id.as_str()).ok_or_else(|| {
                SchemaValidationError::MissingReference {
                    owner: summary.id.clone(),
                    target: summary.start_node_id.clone(),
                }
            })?;
            let end = by_id.get(summary.end_node_id.as_str()).ok_or_else(|| {
                SchemaValidationError::MissingReference {
                    owner: summary.id.clone(),
                    target: summary.end_node_id.clone(),
                }
            })?;
            if start.id == end.id || start.parent_id.is_none() || start.parent_id != end.parent_id {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap summary {} 必须引用同一非空 parent 下的不同兄弟节点",
                    summary.id
                )));
            }
            let siblings = self
                .nodes
                .iter()
                .filter(|node| node.parent_id == start.parent_id)
                .map(|node| node.id.as_str())
                .collect::<Vec<_>>();
            let start_index = siblings.iter().position(|id| *id == start.id).unwrap();
            let end_index = siblings.iter().position(|id| *id == end.id).unwrap();
            if start_index >= end_index {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap summary {} 的兄弟区间必须为正向非空区间",
                    summary.id
                )));
            }
            summary.content.validate(&summary.id)?;
        }
        for boundary in &self.boundaries {
            if !by_id.contains_key(boundary.root_node_id.as_str()) {
                return Err(SchemaValidationError::MissingReference {
                    owner: boundary.id.clone(),
                    target: boundary.root_node_id.clone(),
                });
            }
            if let Some(label) = &boundary.label {
                label.validate(&boundary.id)?;
            }
        }
        for formula in &self.formulas {
            if !by_id.contains_key(formula.node_id.as_str()) {
                return Err(SchemaValidationError::MissingReference {
                    owner: formula.id.clone(),
                    target: formula.node_id.clone(),
                });
            }
            let source = formula.source.trim();
            if source.is_empty() || source.chars().count() > 4096 {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap formula {} source 必须为 1 到 4096 个字符",
                    formula.id
                )));
            }
        }
        let mut visiting = HashSet::new();
        let mut visited = HashSet::new();
        for node in &self.nodes {
            visit_mindmap(node.id.as_str(), &by_id, &mut visiting, &mut visited)?;
        }
        Ok(())
    }
}

/// Persisted layout semantics. Direction belongs to the selected strategy,
/// avoiding renderer-owned booleans such as `isLeft` or arbitrary layout ids.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MindmapLayoutKind {
    #[default]
    LogicalRight,
    LogicalLeft,
    MindMap,
    Organization,
    Catalog,
    TimelineHorizontal,
    TimelineVertical,
    Fishbone,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MindmapConnectorShape {
    #[default]
    Orthogonal,
    Curve,
    Straight,
}

/// Document-wide visual semantics shared by collaborators. `theme_id` names a
/// product theme; light/dark/high-contrast is a personal renderer preference.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapSettings {
    #[serde(default)]
    pub layout: MindmapLayoutKind,
    #[serde(default)]
    pub theme_id: Option<String>,
    #[serde(default)]
    pub connector: MindmapConnectorStyle,
}

impl MindmapSettings {
    fn validate(&self) -> Result<(), SchemaValidationError> {
        if self
            .theme_id
            .as_ref()
            .is_some_and(|value| value.trim().is_empty())
        {
            return Err(SchemaValidationError::InvalidValue(
                "mindmap themeId 不能为空".into(),
            ));
        }
        self.connector.validate("settings")
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapConnectorStyle {
    #[serde(default)]
    pub shape: MindmapConnectorShape,
    #[serde(default)]
    pub color: Option<String>,
    #[serde(default = "default_mindmap_connector_width")]
    pub width: f32,
    #[serde(default)]
    pub dashed: bool,
}

const fn default_mindmap_connector_width() -> f32 {
    2.0
}

impl Default for MindmapConnectorStyle {
    fn default() -> Self {
        Self {
            shape: MindmapConnectorShape::default(),
            color: None,
            width: default_mindmap_connector_width(),
            dashed: false,
        }
    }
}

impl MindmapConnectorStyle {
    fn validate(&self, owner: &str) -> Result<(), SchemaValidationError> {
        if !self.width.is_finite() || !(0.5..=16.0).contains(&self.width) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "mindmap {owner} connector width 必须在 0.5 到 16 之间"
            )));
        }
        validate_optional_mindmap_token(self.color.as_deref(), owner, "connector color")
    }
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MindmapNodeShape {
    #[default]
    RoundedRectangle,
    Rectangle,
    Ellipse,
    Diamond,
    Pill,
    Underline,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MindmapTextAlign {
    #[default]
    Start,
    Center,
    End,
}

/// First-party node styling is strongly typed. `attrs` remains extension-only
/// compatibility storage and must not be used for these fields.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapNodeStyle {
    #[serde(default)]
    pub shape: MindmapNodeShape,
    #[serde(default)]
    pub fill_color: Option<String>,
    #[serde(default)]
    pub border_color: Option<String>,
    #[serde(default)]
    pub text_color: Option<String>,
    #[serde(default = "default_mindmap_border_width")]
    pub border_width: f32,
    #[serde(default)]
    pub text_align: MindmapTextAlign,
    #[serde(default = "default_mindmap_min_width")]
    pub min_width: f32,
    #[serde(default = "default_mindmap_max_width")]
    pub max_width: f32,
}

/// Rich node attachments remain renderer-independent and reference verified
/// Artifact assets by stable id instead of embedding binary data in snapshots.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapNodeSupplement {
    #[serde(default)]
    pub note: Option<RichText>,
    #[serde(default)]
    pub hyperlink: Option<String>,
    #[serde(default)]
    pub image: Option<MindmapImage>,
    #[serde(default)]
    pub markers: Vec<String>,
}

impl MindmapNodeSupplement {
    fn validate(&self, owner: &str) -> Result<(), SchemaValidationError> {
        if let Some(note) = &self.note {
            note.validate(owner)?;
        }
        if self
            .hyperlink
            .as_ref()
            .is_some_and(|value| value.trim().is_empty() || value.len() > 2048)
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "mindmap node {owner} hyperlink 无效"
            )));
        }
        if let Some(image) = &self.image {
            image.validate(owner)?;
        }
        let mut markers = HashSet::new();
        for marker in &self.markers {
            if marker.trim().is_empty() || marker.len() > 64 || !markers.insert(marker) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap node {owner} marker 无效或重复"
                )));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapImage {
    pub asset_id: String,
    #[serde(default)]
    pub alt: String,
    #[serde(default)]
    pub width: Option<f32>,
    #[serde(default)]
    pub height: Option<f32>,
}

impl MindmapImage {
    fn validate(&self, owner: &str) -> Result<(), SchemaValidationError> {
        if self.asset_id.trim().is_empty() || self.alt.len() > 1024 {
            return Err(SchemaValidationError::InvalidValue(format!(
                "mindmap node {owner} image 无效"
            )));
        }
        for (name, value) in [("width", self.width), ("height", self.height)] {
            if value.is_some_and(|value| !value.is_finite() || !(8.0..=4096.0).contains(&value)) {
                return Err(SchemaValidationError::InvalidValue(format!(
                    "mindmap node {owner} image {name} 无效"
                )));
            }
        }
        Ok(())
    }
}

const fn default_mindmap_border_width() -> f32 {
    1.0
}
const fn default_mindmap_min_width() -> f32 {
    96.0
}
const fn default_mindmap_max_width() -> f32 {
    320.0
}

impl Default for MindmapNodeStyle {
    fn default() -> Self {
        Self {
            shape: MindmapNodeShape::default(),
            fill_color: None,
            border_color: None,
            text_color: None,
            border_width: default_mindmap_border_width(),
            text_align: MindmapTextAlign::default(),
            min_width: default_mindmap_min_width(),
            max_width: default_mindmap_max_width(),
        }
    }
}

impl MindmapNodeStyle {
    fn validate(&self, owner: &str) -> Result<(), SchemaValidationError> {
        if !self.border_width.is_finite() || !(0.0..=16.0).contains(&self.border_width) {
            return Err(SchemaValidationError::InvalidValue(format!(
                "mindmap node {owner} borderWidth 必须在 0 到 16 之间"
            )));
        }
        if !self.min_width.is_finite()
            || !self.max_width.is_finite()
            || self.min_width < 24.0
            || self.max_width > 2048.0
            || self.min_width > self.max_width
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "mindmap node {owner} 宽度约束无效"
            )));
        }
        for (name, value) in [
            ("fillColor", self.fill_color.as_deref()),
            ("borderColor", self.border_color.as_deref()),
            ("textColor", self.text_color.as_deref()),
        ] {
            validate_optional_mindmap_token(value, owner, name)?;
        }
        Ok(())
    }
}

fn validate_optional_mindmap_token(
    value: Option<&str>,
    owner: &str,
    name: &str,
) -> Result<(), SchemaValidationError> {
    if value.is_some_and(|value| value.trim().is_empty() || value.len() > 128) {
        return Err(SchemaValidationError::InvalidValue(format!(
            "mindmap {owner} {name} 无效"
        )));
    }
    Ok(())
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapNode {
    pub id: String,
    #[serde(default)]
    pub parent_id: Option<String>,
    #[serde(default)]
    pub content: Option<RichText>,
    pub style: MindmapNodeStyle,
    pub supplement: MindmapNodeSupplement,
    #[serde(default)]
    pub attrs: Map<String, Value>,
    /// Whether descendants are hidden in the layout projection. This is graph
    /// presentation state, but persisted with the node so collaborators see the
    /// same collapsed tree deterministically.
    #[serde(default)]
    pub collapsed: bool,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MindmapEdge {
    pub id: String,
    pub source_id: String,
    pub target_id: String,
    #[serde(default)]
    pub label: Option<RichText>,
    pub style: MindmapConnectorStyle,
    #[serde(default)]
    pub attrs: Map<String, Value>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MindmapSummary {
    pub id: String,
    pub start_node_id: String,
    pub end_node_id: String,
    pub content: RichText,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MindmapBoundary {
    pub id: String,
    pub root_node_id: String,
    #[serde(default)]
    pub label: Option<RichText>,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MindmapFormulaDisplay {
    #[default]
    Inline,
    Block,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MindmapFormula {
    pub id: String,
    pub node_id: String,
    pub source: String,
    #[serde(default)]
    pub display: MindmapFormulaDisplay,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WhiteboardModel {
    #[serde(default)]
    pub elements: Vec<SceneElement>,
    #[serde(default)]
    pub camera: Camera,
}

/// A sheet of paper or a pool is a frame in the scene, never a second graph.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
pub enum DiagramFrame {
    Page { grid: DiagramGrid },
    Pool { vertical: bool, lanes: Vec<String> },
}
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum DiagramGrid {
    None,
    Dots,
    Squares,
}

impl SceneElement {
    pub fn diagram_frame(&self) -> Result<Option<DiagramFrame>, SchemaValidationError> {
        if self.type_id != "whiteboard.frame" {
            return Ok(None);
        }
        let Some(raw) = self.attrs.get("diagram") else {
            return Ok(None);
        };
        let invalid = || SchemaValidationError::InvalidValue("流程图页面或泳道设置无效".into());
        let frame: DiagramFrame = serde_json::from_value(raw.clone()).map_err(|_| invalid())?;
        let t = &self.transform;
        if !(180.0..=8192.0).contains(&t.width)
            || !(128.0..=8192.0).contains(&t.height)
            || t.rotation != 0.0
        {
            return Err(invalid());
        }
        if let DiagramFrame::Pool { vertical, lanes } = &frame {
            if !(1..=32).contains(&lanes.len())
                || lanes
                    .iter()
                    .any(|name| name.trim().is_empty() || name.chars().count() > 48)
                || (if *vertical { t.width } else { t.height }) < 48.0 * lanes.len() as f32
            {
                return Err(invalid());
            }
        }
        Ok(Some(frame))
    }
}

impl WhiteboardModel {
    /// A PDF is an immutable, paginated source. Its annotations live in reviews.
    pub fn pdf_pages(&self) -> Option<u64> {
        let [item] = self.elements.as_slice() else {
            return None;
        };
        if item.type_id != "whiteboard.pdf" || !item.children.is_empty() {
            return None;
        }
        item.attrs
            .get("pages")?
            .as_u64()
            .filter(|n| (1..=2000).contains(n))
    }

    /// Validate a whiteboard snapshot without taking ownership or cloning scene elements. The
    /// runtime engines use this borrowed boundary after live mutations and before committing a
    /// revision.
    pub fn validate(&self) -> Result<(), SchemaValidationError> {
        validate_scene_elements(&self.elements, "whiteboard")?;
        if self.elements.iter().any(|e| e.type_id == "whiteboard.pdf") && self.pdf_pages().is_none()
        {
            return Err(SchemaValidationError::InvalidValue(
                "PDF 页面信息无效".into(),
            ));
        }
        let topics: HashSet<_> = self
            .elements
            .iter()
            .filter(|el| el.type_id == "whiteboard.topic")
            .map(|el| el.id.as_str())
            .collect();
        for element in &self.elements {
            whiteboard_cards::validate_card(element)?;
            element.diagram_frame()?;
            if element.type_id == "whiteboard.shape"
                && element
                    .attrs
                    .get("textInset")
                    .is_some_and(|v| !v.as_f64().is_some_and(|n| (0.0..=64.0).contains(&n)))
            {
                return Err(SchemaValidationError::InvalidValue(
                    "图形文字边距无效".into(),
                ));
            }
            let topic = element.type_id == "whiteboard.topic";
            if element
                .children
                .iter()
                .any(|id| topics.contains(id.as_str()) != topic)
            {
                return Err(SchemaValidationError::InvalidValue(
                    "白板脑图分支只能连接脑图节点".into(),
                ));
            }
            if topic
                && (!element.attrs.get("text").is_some_and(Value::is_string)
                    || element.attrs.get("locked").is_some_and(|v| !v.is_boolean())
                    || element.attrs.keys().any(|k| k != "text" && k != "locked"))
            {
                return Err(SchemaValidationError::InvalidValue(
                    "白板脑图节点属性无效".into(),
                ));
            }
        }
        if !self.camera.x.is_finite()
            || !self.camera.y.is_finite()
            || !self.camera.scale.is_finite()
            || self.camera.scale <= 0.0
        {
            return Err(SchemaValidationError::InvalidValue(
                "whiteboard camera 必须是有限数字且 scale 大于 0".into(),
            ));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SceneElement {
    pub id: ElementId,
    pub type_id: String,
    #[serde(default)]
    pub transform: Transform,
    #[serde(default)]
    pub attrs: Map<String, Value>,
    #[serde(default)]
    pub children: Vec<ElementId>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Transform {
    pub x: f32,
    pub y: f32,
    pub width: f32,
    pub height: f32,
    #[serde(default)]
    pub rotation: f32,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Camera {
    pub x: f32,
    pub y: f32,
    pub scale: f32,
}

impl Default for Camera {
    fn default() -> Self {
        Self {
            x: 0.0,
            y: 0.0,
            scale: 1.0,
        }
    }
}

fn unique_ids<'a>(
    ids: impl Iterator<Item = &'a str>,
    kind: &'static str,
) -> Result<(), SchemaValidationError> {
    let mut seen = HashSet::new();
    for id in ids {
        if id.trim().is_empty() {
            return Err(SchemaValidationError::EmptyId(kind));
        }
        if !seen.insert(id) {
            return Err(SchemaValidationError::DuplicateId(kind));
        }
    }
    Ok(())
}

fn validate_scene_elements(
    elements: &[SceneElement],
    owner: &str,
) -> Result<(), SchemaValidationError> {
    unique_ids(
        elements.iter().map(|element| element.id.as_str()),
        "scene element",
    )?;
    let by_id: HashMap<&str, &SceneElement> = elements
        .iter()
        .map(|element| (element.id.as_str(), element))
        .collect();
    for element in elements {
        if element.type_id.trim().is_empty() {
            return Err(SchemaValidationError::EmptyId("scene element type"));
        }
        let transform = &element.transform;
        if [
            transform.x,
            transform.y,
            transform.width,
            transform.height,
            transform.rotation,
        ]
        .iter()
        .any(|value| !value.is_finite())
            || transform.width < 0.0
            || transform.height < 0.0
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "{owner} element {} 的 transform 无效",
                element.id
            )));
        }
        let mut children = HashSet::new();
        for child in &element.children {
            if !children.insert(child) {
                return Err(SchemaValidationError::DuplicateChild(child.clone()));
            }
            if !by_id.contains_key(child.as_str()) {
                return Err(SchemaValidationError::MissingReference {
                    owner: element.id.clone(),
                    target: child.clone(),
                });
            }
        }
    }
    let mut visiting = HashSet::new();
    let mut visited = HashSet::new();
    let mut owners = HashMap::new();
    let referenced: HashSet<&str> = elements
        .iter()
        .flat_map(|element| element.children.iter().map(String::as_str))
        .collect();
    for element in elements {
        if referenced.contains(element.id.as_str()) {
            continue;
        }
        visit_scene_element(
            element.id.as_str(),
            "<root>",
            &by_id,
            &mut visiting,
            &mut visited,
            &mut owners,
        )?;
    }
    if let Some(unvisited) = elements
        .iter()
        .find(|element| !visited.contains(&element.id))
    {
        visit_scene_element(
            unvisited.id.as_str(),
            "<root>",
            &by_id,
            &mut visiting,
            &mut visited,
            &mut owners,
        )?;
    }
    Ok(())
}

fn visit_scene_element(
    id: &str,
    owner: &str,
    by_id: &HashMap<&str, &SceneElement>,
    visiting: &mut HashSet<String>,
    visited: &mut HashSet<String>,
    owners: &mut HashMap<String, String>,
) -> Result<(), SchemaValidationError> {
    if visiting.contains(id) {
        return Err(SchemaValidationError::BlockCycle(id.to_string()));
    }
    if let Some(previous_owner) = owners.insert(id.to_string(), owner.to_string()) {
        if previous_owner != owner {
            return Err(SchemaValidationError::MultipleParents {
                child: id.to_string(),
                first: previous_owner,
                second: owner.to_string(),
            });
        }
        if visited.contains(id) {
            return Ok(());
        }
    }
    if visited.contains(id) {
        return Ok(());
    }
    visiting.insert(id.to_string());
    let element = by_id
        .get(id)
        .ok_or_else(|| SchemaValidationError::MissingReference {
            owner: "scene element".into(),
            target: id.to_string(),
        })?;
    for child in &element.children {
        visit_scene_element(child, id, by_id, visiting, visited, owners)?;
    }
    visiting.remove(id);
    visited.insert(id.to_string());
    Ok(())
}

fn visit_mindmap(
    id: &str,
    by_id: &HashMap<&str, &MindmapNode>,
    visiting: &mut HashSet<String>,
    visited: &mut HashSet<String>,
) -> Result<(), SchemaValidationError> {
    if visiting.contains(id) {
        return Err(SchemaValidationError::BlockCycle(id.to_string()));
    }
    if visited.contains(id) {
        return Ok(());
    }
    visiting.insert(id.to_string());
    if let Some(parent_id) = &by_id
        .get(id)
        .ok_or_else(|| SchemaValidationError::MissingReference {
            owner: "mindmap".into(),
            target: id.to_string(),
        })?
        .parent_id
    {
        visit_mindmap(parent_id, by_id, visiting, visited)?;
    }
    visiting.remove(id);
    visited.insert(id.to_string());
    Ok(())
}

#[derive(Debug, Clone, PartialEq, Eq, thiserror::Error)]
pub enum SchemaValidationError {
    #[error("不支持的格式：{0}")]
    UnsupportedFormat(String),
    #[error("不支持的 schema 版本：{0}")]
    UnsupportedSchemaVersion(u16),
    #[error("{0} 不能为空")]
    EmptyId(&'static str),
    #[error("{0} id 重复")]
    DuplicateId(&'static str),
    #[error("子节点 {0} 重复")]
    DuplicateChild(String),
    #[error("节点 {child} 被多个父节点引用：{first} 和 {second}")]
    MultipleParents {
        child: String,
        first: String,
        second: String,
    },
    #[error("{owner} 引用了不存在的节点 {target}")]
    MissingReference { owner: String, target: String },
    #[error("Block Tree 存在环：{0}")]
    BlockCycle(String),
    #[error("节点 {0} 不在 root 可达树中")]
    UnreachableBlock(String),
    #[error("Artifact kind 不匹配：信封是 {envelope:?}，payload 是 {payload:?}")]
    KindMismatch {
        envelope: ArtifactKind,
        payload: ArtifactKind,
    },
    #[error("schema 值无效：{0}")]
    InvalidValue(String),
}

#[cfg(test)]
mod tests {
    #[test]
    fn new_document_margins_do_not_change_unspecified_layouts() {
        let page = super::DocumentModel::blank().page_setup.unwrap();
        assert_eq!((page.margin_left, page.margin_right), (90., 90.));
        assert_eq!((page.margin_top, page.margin_bottom), (72., 72.));
        assert!(super::DocumentModel::empty().page_setup.is_none());
    }
    use super::*;

    #[test]
    fn payload_asset_reference_projection_preserves_occurrences_and_expectations() {
        let image = |id: &str, asset_id: &str| DocumentBlock {
            id: id.into(),
            kind: DocumentBlockKind::Image,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Image(ImageBlock {
                asset_id: asset_id.into(),
                alt: String::new(),
                original_asset_id: None,
                transform: ImageTransform::default(),
                size: ImageSize::default(),
                placement: ImagePlacement::default(),
                caption: String::new(),
            }),
        };
        let document = ArtifactPayload::Document(DocumentModel {
            root: vec!["image-1".into(), "image-2".into()],
            blocks: vec![image("image-1", "shared"), image("image-2", "shared")],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        });
        assert_eq!(
            document
                .asset_references()
                .iter()
                .map(|reference| reference.asset_id.as_str())
                .collect::<Vec<_>>(),
            vec!["shared", "shared"]
        );

        let mut deck = presentation_v5::Deck::default();
        deck.assets.push(presentation_v5::AssetRef {
            asset_id: "poster".into(),
            digest: "digest-1".into(),
            mime_type: "image/png".into(),
            width: None,
            height: None,
            original_asset_id: None,
        });
        assert_eq!(
            deck.asset_references(),
            vec![AssetReference {
                expected_checksum: Some("digest-1".into()),
                expected_content_type: Some("image/png".into()),
                ..AssetReference::by_id("poster")
            }]
        );

        assert!(SpreadsheetModel::default().asset_references().is_empty());
        assert!(WhiteboardModel::default().asset_references().is_empty());
    }

    #[test]
    fn attachment_is_a_leaf_with_a_valid_uploaded_file_descriptor() {
        let block: DocumentBlock = serde_json::from_value(serde_json::json!({
            "id": "file", "kind": {"type":"attachment"},
            "data": {"type":"attachment","data":{"assetId":"asset", "fileName":"资料 📙.txt", "size":20}}
        })).unwrap();
        assert!(validate_block_data(&block).is_ok());
        for (field, invalid) in [
            ("assetId", serde_json::json!(" ")),
            ("fileName", serde_json::json!("  ")),
            ("fileName", serde_json::json!("..")),
            ("fileName", serde_json::json!("a/b")),
            ("fileName", serde_json::json!("a\\b")),
            ("fileName", serde_json::json!("a\nb")),
            ("fileName", serde_json::json!("文".repeat(256))),
            ("size", serde_json::json!(0)),
            ("size", serde_json::json!(1u64 << 53)),
        ] {
            let mut value = serde_json::to_value(&block).unwrap();
            value["data"]["data"][field] = invalid;
            assert!(
                validate_block_data(&serde_json::from_value(value).unwrap()).is_err(),
                "{field}"
            );
        }
        let mut changed = block.clone();
        changed.content = Some(RichText::default());
        assert!(validate_block_data(&changed).is_err());
        changed = block.clone();
        changed.children.push("child".into());
        assert!(validate_block_data(&changed).is_err());
        changed = block.clone();
        changed.data = BlockData::None;
        assert!(validate_block_data(&changed).is_err());
        changed = block;
        changed.kind = DocumentBlockKind::Paragraph;
        assert!(validate_block_data(&changed).is_err());
    }

    fn block(id: &str, kind: DocumentBlockKind, children: Vec<&str>) -> DocumentBlock {
        DocumentBlock {
            id: id.into(),
            kind,
            presentation: BlockPresentation::default(),
            content: None,
            children: children.into_iter().map(str::to_string).collect(),
            data: BlockData::None,
        }
    }

    #[test]
    fn document_tree_round_trips_and_validates() {
        let document = DocumentModel {
            root: vec!["p-1".into()],
            blocks: vec![
                block("p-1", DocumentBlockKind::Columns, vec!["col-1", "col-2"]),
                block("col-1", DocumentBlockKind::Column, vec!["text-1"]),
                block("col-2", DocumentBlockKind::Column, vec![]),
                block("text-1", DocumentBlockKind::Paragraph, vec![]),
            ],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        document.validate().unwrap();
        let json = serde_json::to_string(&document).unwrap();
        let back: DocumentModel = serde_json::from_str(&json).unwrap();
        assert_eq!(document, back);
    }

    #[test]
    fn document_page_semantics_validate_section_order_and_note_anchors() {
        let mut document = DocumentModel::empty();
        document.page_semantics.sections.push(DocumentSection {
            break_type: None,
            columns: None,
            id: "section-1".into(),
            start_block_id: "block-1".into(),
            page_setup: None,
            header: Some(DocumentHeaderFooter {
                default: HeaderFooterContent {
                    segments: vec![HeaderFooterSegment::PageNumber],
                },
                ..Default::default()
            }),
            footer: None,
            page_numbering: Some(DocumentPageNumbering {
                start_at: 1,
                format: PageNumberFormat::Decimal,
            }),
        });
        document.page_semantics.footnotes.push(DocumentNote {
            id: "note-1".into(),
            anchor: DocumentTextAnchor {
                block_id: "block-1".into(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 0,
            },
            content: vec![RichText {
                text: "note".into(),
                runs: Vec::new(),
            }],
        });
        document.validate().unwrap();

        let mut stale = document.clone();
        stale.page_semantics.footnotes[0].anchor.end = 1;
        assert!(matches!(
            stale.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("anchor")
        ));

        let mut duplicate = document;
        duplicate.page_semantics.endnotes = duplicate.page_semantics.footnotes.clone();
        assert!(matches!(
            duplicate.validate(),
            Err(SchemaValidationError::DuplicateId("document note"))
        ));
    }

    #[test]
    fn document_rejects_cycles() {
        let document = DocumentModel {
            root: vec!["a".into()],
            blocks: vec![
                block("a", DocumentBlockKind::Page, vec!["b"]),
                block("b", DocumentBlockKind::Page, vec!["a"]),
            ],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            document.validate(),
            Err(SchemaValidationError::BlockCycle(_))
        ));
    }

    #[test]
    fn document_rejects_multiple_parents_and_orphans() {
        let multiple_parent = DocumentModel {
            root: vec!["a".into(), "b".into()],
            blocks: vec![
                block("a", DocumentBlockKind::Page, vec!["child"]),
                block("b", DocumentBlockKind::Page, vec!["child"]),
                block("child", DocumentBlockKind::Paragraph, vec![]),
            ],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            multiple_parent.validate(),
            Err(SchemaValidationError::MultipleParents { .. })
        ));

        let orphan = DocumentModel {
            root: vec!["a".into()],
            blocks: vec![
                block("a", DocumentBlockKind::Page, vec![]),
                block("orphan", DocumentBlockKind::Paragraph, vec![]),
            ],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            orphan.validate(),
            Err(SchemaValidationError::UnreachableBlock(_))
        ));
    }

    #[test]
    fn envelope_separates_kind_schema_and_revision() {
        let envelope =
            ArtifactEnvelope::new("doc-1", ArtifactPayload::Document(DocumentModel::default()));
        assert_eq!(envelope.schema_version, CURRENT_SCHEMA_VERSION);
        assert_eq!(envelope.revision, 0);
        assert_eq!(envelope.kind, ArtifactKind::Document);
        envelope.validate().unwrap();
    }

    #[test]
    fn unknown_block_kind_round_trips_without_losing_the_original_object() {
        let raw = serde_json::json!({
            "type": "future.databaseView",
            "provider": "example",
            "config": {"columns": ["name", "status"]}
        });
        let kind: DocumentBlockKind = serde_json::from_value(raw.clone()).unwrap();
        assert!(matches!(kind, DocumentBlockKind::Unknown { .. }));
        assert_eq!(serde_json::to_value(kind).unwrap(), raw);
    }

    #[test]
    fn document_rejects_invalid_rich_text_ranges_and_page_setup() {
        let invalid_runs = DocumentModel {
            root: vec!["p".into()],
            blocks: vec![DocumentBlock {
                id: "p".into(),
                kind: DocumentBlockKind::Paragraph,
                presentation: BlockPresentation::default(),
                content: Some(RichText {
                    text: "你好".into(),
                    runs: vec![InlineRun {
                        start: 1,
                        end: 3,
                        style: InlineStyle::default(),
                    }],
                }),
                children: Vec::new(),
                data: BlockData::None,
            }],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            invalid_runs.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));

        let invalid_page = DocumentModel {
            page_setup: Some(PageSetup {
                width: 100.0,
                height: 100.0,
                margin_top: 100.0,
                margin_right: 60.0,
                margin_bottom: 0.0,
                grid: None,
                margin_left: 0.0,
            }),
            ..DocumentModel::default()
        };
        assert!(matches!(
            invalid_page.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
    }

    #[test]
    fn document_rejects_invalid_word_format_attributes() {
        let mut attrs = Map::new();
        attrs.insert("align".into(), Value::String("diagonal".into()));
        let invalid_block = DocumentModel {
            root: vec!["p".into()],
            blocks: vec![DocumentBlock {
                id: "p".into(),
                kind: DocumentBlockKind::Paragraph,
                presentation: BlockPresentation {
                    align: serde_json::from_value(
                        attrs
                            .remove("align")
                            .unwrap_or(Value::String("left".into())),
                    )
                    .unwrap_or_default(),
                    ..BlockPresentation::default()
                },
                content: Some(RichText {
                    text: "text".into(),
                    runs: vec![InlineRun {
                        start: 0,
                        end: 4,
                        style: InlineStyle {
                            font_size: Some(1024.0),
                            ..Default::default()
                        },
                    }],
                }),
                children: Vec::new(),
                data: BlockData::None,
            }],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            invalid_block.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));

        let invalid_link = DocumentModel {
            root: vec!["link".into()],
            blocks: vec![DocumentBlock {
                id: "link".into(),
                kind: DocumentBlockKind::Link,
                presentation: BlockPresentation::default(),
                content: Some(RichText {
                    text: "Open".into(),
                    runs: Vec::new(),
                }),
                children: Vec::new(),
                data: BlockData::None,
            }],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            invalid_link.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
    }

    #[test]
    fn inline_style_is_strict_and_uses_highlight_not_background_alias() {
        let legacy = serde_json::json!({ "start": 0, "end": 1, "attrs": { "bold": true } });
        assert!(serde_json::from_value::<InlineRun>(legacy).is_err());

        let invalid_color = DocumentModel {
            root: vec!["p".into()],
            blocks: vec![DocumentBlock {
                id: "p".into(),
                kind: DocumentBlockKind::Paragraph,
                presentation: BlockPresentation::default(),
                content: Some(RichText {
                    text: "x".into(),
                    runs: vec![InlineRun {
                        start: 0,
                        end: 1,
                        style: InlineStyle {
                            highlight: Some(Color("not-a-color".into())),
                            ..Default::default()
                        },
                    }],
                }),
                children: Vec::new(),
                data: BlockData::None,
            }],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            invalid_color.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("highlight")
        ));
    }

    #[test]
    fn structured_table_payload_round_trips_and_validates() {
        let mut table = DocumentBlock {
            id: "table-1".into(),
            kind: DocumentBlockKind::Table,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Table(TableBlock {
                columns: vec![
                    TableColumn {
                        id: "c-1".into(),
                        width: None,
                    },
                    TableColumn {
                        id: "c-2".into(),
                        width: Some(120.0),
                    },
                ],
                rows: vec![TableRow {
                    id: "r-1".into(),
                    height: None,
                    cells: vec![
                        TableCell {
                            images: Vec::new(),
                            id: "cell-1".into(),
                            content: RichText {
                                text: "A".into(),
                                runs: Vec::new(),
                            },
                            style: TableCellStyle::default(),
                        },
                        TableCell {
                            images: Vec::new(),
                            id: "cell-2".into(),
                            content: RichText {
                                text: "B".into(),
                                runs: Vec::new(),
                            },
                            style: TableCellStyle::default(),
                        },
                    ],
                }],
                merged_ranges: Vec::new(),
            }),
        };
        if let BlockData::Table(table_payload) = &mut table.data {
            table_payload.rows[0].cells[0].style.borders.top = Some(TableBorder {
                style: TableBorderStyle::Solid,
                color: "#1677ff".into(),
                width: 1.0,
            });
        }
        let document = DocumentModel {
            root: vec![table.id.clone()],
            blocks: vec![table],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        document.validate().unwrap();
        assert_eq!(document.plain_text(), "A\tB");
        let json = serde_json::to_string(&document).unwrap();
        let parsed: DocumentModel = serde_json::from_str(&json).unwrap();
        assert_eq!(document, parsed);

        let mut invalid = document.clone();
        if let BlockData::Table(table_payload) = &mut invalid.blocks[0].data {
            table_payload.rows[0].cells[0]
                .style
                .borders
                .top
                .as_mut()
                .unwrap()
                .color = "red".into();
        }
        assert!(matches!(
            invalid.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
    }

    #[test]
    fn structured_payload_rejects_kind_mismatch_and_bad_dimensions() {
        let mut table = DocumentBlock {
            id: "table-1".into(),
            kind: DocumentBlockKind::Table,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Table(TableBlock {
                columns: vec![TableColumn {
                    id: "c-1".into(),
                    width: None,
                }],
                rows: vec![TableRow {
                    id: "r-1".into(),
                    height: None,
                    cells: Vec::new(),
                }],
                merged_ranges: Vec::new(),
            }),
        };
        let document = DocumentModel {
            root: vec![table.id.clone()],
            blocks: vec![table.clone()],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            document.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
        table.kind = DocumentBlockKind::Paragraph;
        let mismatch = DocumentModel {
            root: vec![table.id.clone()],
            blocks: vec![table],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            mismatch.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
    }

    #[test]
    fn code_payload_round_trips_and_uses_explicit_defaults() {
        let code = DocumentBlock {
            id: "code-1".into(),
            kind: DocumentBlockKind::Code,
            presentation: BlockPresentation::default(),
            content: Some(RichText {
                text: "fn main() {}".into(),
                runs: Vec::new(),
            }),
            children: Vec::new(),
            data: BlockData::Code(CodeBlockConfig {
                title: "Example".into(),
                language: "rust".into(),
                theme: "dark".into(),
                height: 200,
                show_line_numbers: true,
                wrap: false,
                indent_mode: CodeIndentMode::Spaces,
                indent_width: 4,
                font_size: 16,
            }),
        };
        let document = DocumentModel {
            root: vec![code.id.clone()],
            blocks: vec![code],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        document.validate().unwrap();
        let json = serde_json::to_value(&document).unwrap();
        assert_eq!(json["blocks"][0]["data"]["type"], "code");
        assert_eq!(json["blocks"][0]["data"]["data"]["indentMode"], "spaces");
        let parsed: DocumentModel = serde_json::from_value(json).unwrap();
        assert_eq!(document, parsed);

        let defaults: CodeBlockConfig = serde_json::from_value(serde_json::json!({})).unwrap();
        assert_eq!(defaults, CodeBlockConfig::default());
        assert_eq!(defaults.language, "plainText");
        assert_eq!(defaults.theme, "light");
        assert_eq!(defaults.height, 200);
        assert!(defaults.show_line_numbers);
        assert_eq!(defaults.indent_width, 2);
        assert_eq!(defaults.font_size, 14);
    }

    #[test]
    fn code_without_payload_is_rejected_and_wrong_payload_is_rejected() {
        let code = DocumentBlock {
            id: "code-missing-config".into(),
            kind: DocumentBlockKind::Code,
            presentation: BlockPresentation::default(),
            content: Some(RichText::default()),
            children: Vec::new(),
            data: BlockData::None,
        };
        let document = DocumentModel {
            root: vec![code.id.clone()],
            blocks: vec![code.clone()],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            document.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("必须包含 code")
        ));

        let mut wrong = code;
        wrong.data = BlockData::Image(ImageBlock {
            asset_id: "asset-1".into(),
            alt: String::new(),
            original_asset_id: None,
            transform: Default::default(),
            size: Default::default(),
            placement: Default::default(),
            caption: String::new(),
        });
        let document = DocumentModel {
            root: vec![wrong.id.clone()],
            blocks: vec![wrong],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            document.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("data.type")
        ));
    }

    #[test]
    fn code_payload_rejects_invalid_settings() {
        let config = CodeBlockConfig {
            language: "java script".into(),
            ..CodeBlockConfig::default()
        };
        let invalid_language = DocumentBlock {
            id: "code-language".into(),
            kind: DocumentBlockKind::Code,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Code(config),
        };
        let document = DocumentModel {
            root: vec![invalid_language.id.clone()],
            blocks: vec![invalid_language],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            document.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("language")
        ));

        let config = CodeBlockConfig {
            indent_width: 3,
            ..CodeBlockConfig::default()
        };
        let invalid_indent = DocumentBlock {
            id: "code-indent".into(),
            kind: DocumentBlockKind::Code,
            presentation: BlockPresentation::default(),
            content: None,
            children: Vec::new(),
            data: BlockData::Code(config),
        };
        let document = DocumentModel {
            root: vec![invalid_indent.id.clone()],
            blocks: vec![invalid_indent],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };
        assert!(matches!(
            document.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("indentWidth")
        ));
    }

    #[test]
    fn sparse_column_layout_validates_dimensions_and_unique_indices() {
        let column = SheetColumnLayout {
            column: 25,
            width: Some(1785),
            hidden: true,
        };
        let mut metadata = SheetMetadata {
            column_count: Some(26),
            column_layout: vec![column.clone()],
            ..Default::default()
        };
        metadata.validate("s").unwrap();
        let wire = serde_json::to_value(&metadata).unwrap();
        assert_eq!(wire["columnLayout"][0]["width"], 1785);
        assert_eq!(
            serde_json::from_value::<SheetMetadata>(wire).unwrap(),
            metadata
        );
        metadata.column_layout.push(column);
        assert!(metadata.validate("s").is_err());
        metadata.column_layout.pop();
        metadata.column_count = Some(25);
        assert!(metadata.validate("s").is_err());
        metadata.column_count = None;
        metadata.column_layout[0].width = Some(0);
        assert!(metadata.validate("s").is_err());
        metadata.column_layout[0].width = Some(1786);
        assert!(metadata.validate("s").is_err());
    }

    #[test]
    fn spreadsheet_chart_schema_is_typed_and_validates_local_ids_and_grid_bounds() {
        let chart = serde_json::json!({"id":"sales", "title":"销售", "type":"column",
            "range":{"startRow":0,"endRow":3,"startColumn":0,"endColumn":1},
            "seriesInRows":false, "showLegend":true, "showDataLabels":false});
        let parsed: SpreadsheetChart = serde_json::from_value(chart.clone()).unwrap();
        assert_eq!(serde_json::to_value(&parsed).unwrap(), chart);
        let mut metadata = SheetMetadata::default();
        assert!(serde_json::to_value(&metadata)
            .unwrap()
            .get("charts")
            .is_none());
        metadata.charts.push(parsed.clone());
        metadata.validate("s").unwrap();
        metadata.charts.push(parsed);
        assert!(metadata.validate("s").is_err());
        metadata.charts.pop();
        let frame = SpreadsheetChartFrame {
            x: 320,
            y: 24,
            width: 416,
            height: 256,
        };
        metadata.charts[0].frame = Some(frame);
        metadata.validate("s").unwrap();
        for bad in [
            SpreadsheetChartFrame {
                x: 16_000_001,
                ..frame
            },
            SpreadsheetChartFrame {
                y: 32_000_001,
                ..frame
            },
            SpreadsheetChartFrame {
                width: 199,
                ..frame
            },
            SpreadsheetChartFrame {
                height: 4097,
                ..frame
            },
        ] {
            metadata.charts[0].frame = Some(bad);
            assert!(metadata.validate("s").is_err());
        }
        metadata.charts[0].frame = None;
        metadata.charts[0].range.end_column = 16_384;
        assert!(metadata.validate("s").is_err());
        let mut invalid = chart;
        invalid["type"] = serde_json::json!("unsupported");
        assert!(serde_json::from_value::<SpreadsheetChart>(invalid).is_err());
    }

    #[test]
    fn spreadsheet_accepts_unsorted_cells_but_rejects_nonadjacent_duplicates() {
        let cell = |row, column| CellModel {
            row,
            column,
            ..CellModel::default()
        };
        let mut model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "s".into(),
                name: "Sheet".into(),
                cells: vec![cell(0, 0), cell(0, 1), cell(1, 0)],
                metadata: SheetMetadata::default(),
            }],
            metadata: SpreadsheetMetadata::default(),
        };
        model.validate().unwrap();
        model.sheets[0].cells.swap(1, 2);
        model.validate().unwrap();
        model.sheets[0].cells.push(cell(0, 0));
        assert!(matches!(
            model.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
    }

    #[test]
    fn spreadsheet_rejects_duplicate_cells() {
        let spreadsheet = SpreadsheetModel {
            metadata: SpreadsheetMetadata::default(),
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![
                    CellModel {
                        row: 1,
                        column: 1,
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 1,
                        column: 1,
                        ..CellModel::default()
                    },
                ],
                metadata: SheetMetadata::default(),
            }],
        };
        let envelope =
            ArtifactEnvelope::new("sheet-artifact", ArtifactPayload::Spreadsheet(spreadsheet));
        assert!(matches!(
            envelope.validate(),
            Err(SchemaValidationError::InvalidValue(_))
        ));
    }

    #[test]
    fn spreadsheet_cell_style_roundtrips_font_decorations_and_borders() {
        let style = CellStyle {
            number_format: None,
            font: Some(FontStyle {
                strikethrough: true,
                underline: true,
                ..FontStyle::default()
            }),
            fill: None,
            alignment: None,
            borders: Some(CellBorders {
                top: Some(CellBorderEdge {
                    style: Some("thin".into()),
                    color: Some("#1f2329".into()),
                }),
                ..CellBorders::default()
            }),
        };
        let json = serde_json::to_value(&style).unwrap();
        assert_eq!(json["font"]["strikethrough"], true);
        assert_eq!(json["font"]["underline"], true);
        assert_eq!(json["borders"]["top"]["style"], "thin");
        let parsed: CellStyle = serde_json::from_value(json).unwrap();
        assert_eq!(parsed, style);

        // 缺省字段反序列化保持向后兼容：旧 JSON（无新字段）依然有效。
        let legacy: CellStyle =
            serde_json::from_value(serde_json::json!({ "numberFormat": null })).unwrap();
        assert_eq!(legacy, CellStyle::default());
    }

    #[test]
    fn spreadsheet_borders_reject_unknown_style_and_empty_edge() {
        let bad_style = CellBorders {
            top: Some(CellBorderEdge {
                style: Some("rainbow".into()),
                color: None,
            }),
            ..CellBorders::default()
        };
        assert!(bad_style.validate("sheet-1").is_err());

        let empty_edge = CellBorders {
            left: Some(CellBorderEdge {
                style: None,
                color: None,
            }),
            ..CellBorders::default()
        };
        assert!(empty_edge.validate("sheet-1").is_err());

        let ok = CellBorders {
            bottom: Some(CellBorderEdge {
                style: Some("dashed".into()),
                color: Some("#4a90d9".into()),
            }),
            ..CellBorders::default()
        };
        assert!(ok.validate("sheet-1").is_ok());
    }

    #[test]
    fn spreadsheet_model_rejects_cell_with_invalid_border_style() {
        let spreadsheet = SpreadsheetModel {
            metadata: SpreadsheetMetadata::default(),
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![CellModel {
                    row: 0,
                    column: 0,
                    style: Some(CellStyle {
                        borders: Some(CellBorders {
                            top: Some(CellBorderEdge {
                                style: Some("glitter".into()),
                                color: None,
                            }),
                            ..CellBorders::default()
                        }),
                        ..CellStyle::default()
                    }),
                    ..CellModel::default()
                }],
                metadata: SheetMetadata::default(),
            }],
        };
        assert!(SpreadsheetModel::validate(&spreadsheet).is_err());
    }

    #[test]
    fn mindmap_and_scene_graph_reject_invalid_references() {
        let mindmap = MindmapModel {
            root: Some("root".into()),
            nodes: vec![
                MindmapNode {
                    id: "root".into(),
                    ..MindmapNode::default()
                },
                MindmapNode {
                    id: "a".into(),
                    parent_id: Some("b".into()),
                    ..MindmapNode::default()
                },
                MindmapNode {
                    id: "b".into(),
                    parent_id: Some("a".into()),
                    ..MindmapNode::default()
                },
            ],
            ..MindmapModel::default()
        };
        let mindmap = ArtifactEnvelope::new("mindmap-artifact", ArtifactPayload::Mindmap(mindmap));
        assert!(matches!(
            mindmap.validate(),
            Err(SchemaValidationError::BlockCycle(_))
        ));

        let whiteboard = ArtifactEnvelope::new(
            "whiteboard-artifact",
            ArtifactPayload::Whiteboard(WhiteboardModel {
                elements: vec![SceneElement {
                    id: "shape-1".into(),
                    type_id: "rect".into(),
                    children: vec!["missing".into()],
                    ..SceneElement::default()
                }],
                camera: Camera {
                    x: 0.0,
                    y: 0.0,
                    scale: 1.0,
                },
            }),
        );
        assert!(matches!(
            whiteboard.validate(),
            Err(SchemaValidationError::MissingReference { .. })
        ));
    }

    #[test]
    fn mindmap_typed_settings_and_styles_roundtrip_and_validate() {
        let model = MindmapModel {
            settings: MindmapSettings {
                layout: MindmapLayoutKind::MindMap,
                theme_id: Some("ocean".into()),
                connector: MindmapConnectorStyle {
                    shape: MindmapConnectorShape::Curve,
                    color: Some("var(--mindmap-line)".into()),
                    width: 3.0,
                    dashed: true,
                },
            },
            root: Some("root".into()),
            nodes: vec![MindmapNode {
                id: "root".into(),
                style: MindmapNodeStyle {
                    shape: MindmapNodeShape::Pill,
                    fill_color: Some("#ffffff".into()),
                    text_align: MindmapTextAlign::Center,
                    ..MindmapNodeStyle::default()
                },
                ..MindmapNode::default()
            }],
            ..MindmapModel::default()
        };
        let artifact = ArtifactEnvelope::new("mindmap", ArtifactPayload::Mindmap(model.clone()));
        artifact.validate().unwrap();
        let json = serde_json::to_value(&artifact).unwrap();
        assert_eq!(json["payload"]["data"]["settings"]["layout"], "mindMap");
        assert_eq!(
            json["payload"]["data"]["nodes"][0]["style"]["shape"],
            "pill"
        );
        let roundtrip: ArtifactEnvelope = serde_json::from_value(json).unwrap();
        assert_eq!(roundtrip, artifact);

        let invalid = MindmapModel {
            settings: MindmapSettings {
                connector: MindmapConnectorStyle {
                    width: 0.1,
                    ..MindmapConnectorStyle::default()
                },
                ..MindmapSettings::default()
            },
            ..MindmapModel::default()
        };
        assert!(
            ArtifactEnvelope::new("mindmap", ArtifactPayload::Mindmap(invalid))
                .validate()
                .is_err()
        );
    }

    #[test]
    fn mindmap_advanced_entities_validate_ids_references_and_summary_ranges() {
        let node = |id: &str, parent_id: Option<&str>| MindmapNode {
            id: id.into(),
            parent_id: parent_id.map(str::to_owned),
            content: Some(RichText {
                text: id.into(),
                runs: Vec::new(),
            }),
            ..MindmapNode::default()
        };
        let valid = MindmapModel {
            root: Some("root".into()),
            nodes: vec![
                node("root", None),
                node("a", Some("root")),
                node("b", Some("root")),
            ],
            summaries: vec![MindmapSummary {
                id: "summary-1".into(),
                start_node_id: "a".into(),
                end_node_id: "b".into(),
                content: RichText {
                    text: "结论".into(),
                    runs: Vec::new(),
                },
            }],
            boundaries: vec![MindmapBoundary {
                id: "boundary-1".into(),
                root_node_id: "a".into(),
                label: None,
            }],
            formulas: vec![MindmapFormula {
                id: "formula-1".into(),
                node_id: "b".into(),
                source: "x^2 + y^2".into(),
                display: MindmapFormulaDisplay::Block,
            }],
            ..MindmapModel::default()
        };
        valid.validate().unwrap();

        let mut reversed = valid.clone();
        reversed.summaries[0].start_node_id = "b".into();
        reversed.summaries[0].end_node_id = "a".into();
        assert!(matches!(
            reversed.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("正向")
        ));

        let mut dangling = valid.clone();
        dangling.boundaries[0].root_node_id = "missing".into();
        assert!(matches!(
            dangling.validate(),
            Err(SchemaValidationError::MissingReference { .. })
        ));

        let mut duplicate = valid.clone();
        duplicate.formulas[0].id = "a".into();
        assert!(matches!(
            duplicate.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("重复")
        ));

        let mut empty_formula = valid;
        empty_formula.formulas[0].source = "  ".into();
        assert!(matches!(
            empty_formula.validate(),
            Err(SchemaValidationError::InvalidValue(message)) if message.contains("source")
        ));
    }

    #[test]
    fn spreadsheet_named_ranges_validate_scope_targets_and_case_insensitive_uniqueness() {
        let sheet = |id: &str| SheetModel {
            id: id.into(),
            name: id.into(),
            ..SheetModel::default()
        };
        let named = SpreadsheetNamedRange {
            name: "Revenue".into(),
            scope_sheet_id: Some("summary".into()),
            sheet_id: "data".into(),
            range: GridRange {
                start_row: 0,
                start_column: 0,
                end_row: 4,
                end_column: 0,
            },
        };
        let model = SpreadsheetModel {
            metadata: SpreadsheetMetadata {
                named_ranges: vec![named.clone()],
                ..SpreadsheetMetadata::default()
            },
            sheets: vec![sheet("data"), sheet("summary")],
        };
        ArtifactEnvelope::new("named", ArtifactPayload::Spreadsheet(model.clone()))
            .validate()
            .unwrap();

        let mut duplicate = model.clone();
        duplicate.metadata.named_ranges.push(SpreadsheetNamedRange {
            name: "revenue".into(),
            ..named.clone()
        });
        assert!(
            ArtifactEnvelope::new("duplicate", ArtifactPayload::Spreadsheet(duplicate))
                .validate()
                .is_err()
        );

        let mut dangling = model;
        dangling.metadata.named_ranges[0].sheet_id = "missing".into();
        assert!(
            ArtifactEnvelope::new("dangling", ArtifactPayload::Spreadsheet(dangling))
                .validate()
                .is_err()
        );
    }

    #[test]
    fn online_presentation_rejects_retired_generic_scene_graph() {
        let legacy = serde_json::json!({
            "format": "open-office-artifact",
            "schemaVersion": CURRENT_SCHEMA_VERSION,
            "artifactId": "presentation-artifact",
            "revision": 0,
            "kind": "presentation",
            "payload": { "kind": "presentation", "data": {
                "slides": [{ "id": "slide-1", "elements": [{
                    "id": "shape-1", "typeId": "shape", "attrs": {},
                    "transform": { "x": 0, "y": 0, "width": 1, "height": 1 }, "children": []
                }], "theme": null }]
            }}
        });
        assert!(serde_json::from_value::<ArtifactEnvelope>(legacy).is_err());
    }

    #[test]
    fn v36_additive_filter_validation_and_outline_schema_is_backwards_compatible() {
        // Legacy v36 payload without optionColors, operator, rowGroups, columnGroups still loads.
        let legacy_rule: DataValidationRule = serde_json::from_value(serde_json::json!({
            "id": "dv-legacy",
            "range": { "startRow": 0, "startColumn": 0, "endRow": 5, "endColumn": 0 },
            "kind": { "type": "wholeNumber", "value": { "min": 1, "max": 10 } },
            "allowBlank": true,
            "errorMessage": null
        }))
        .unwrap();
        assert!(legacy_rule.option_colors.is_empty());
        assert_eq!(
            legacy_rule.kind,
            DataValidationKind::WholeNumber {
                min: 1,
                max: 10,
                operator: ValidationOperator::Between,
            }
        );
        // Default operator and empty optionColors are omitted when re-serialized.
        let encoded = serde_json::to_value(&legacy_rule).unwrap();
        assert!(encoded.get("optionColors").is_none());
        assert!(encoded["kind"]["value"].get("operator").is_none());

        // New FilterPredicate variants roundtrip cleanly.
        let predicates = vec![
            FilterPredicate::NotContains("draft".into()),
            FilterPredicate::NotEquals(serde_json::json!(42)),
            FilterPredicate::StartsWith("AB".into()),
            FilterPredicate::EndsWith("99".into()),
            FilterPredicate::GreaterThanOrEqual(10.0),
            FilterPredicate::LessThanOrEqual(20.0),
            FilterPredicate::Between { min: 1.0, max: 5.0 },
            FilterPredicate::IsBlank,
            FilterPredicate::IsNotBlank,
            FilterPredicate::FillColor(None),
            FilterPredicate::FillColor(Some("#ffee00".into())),
            FilterPredicate::FontColor(Some("#112233".into())),
        ];
        for predicate in predicates {
            let json = serde_json::to_value(&predicate).unwrap();
            let decoded: FilterPredicate = serde_json::from_value(json).unwrap();
            assert_eq!(decoded, predicate);
        }

        // New DataValidationKind variants + optionColors roundtrip cleanly.
        let mut colors = BTreeMap::new();
        colors.insert("进行中".into(), "#1677ff".into());
        let range_rule = DataValidationRule {
            id: "dv-range".into(),
            range: GridRange {
                start_row: 0,
                start_column: 0,
                end_row: 10,
                end_column: 0,
            },
            kind: DataValidationKind::ListRange("=Sheet2!A1:A5".into()),
            allow_blank: true,
            multiple: true,
            warning_only: false,
            error_message: None,
            option_colors: colors,
        };
        range_rule.validate_options().unwrap();
        let unique_rule: DataValidationRule = serde_json::from_value(serde_json::json!({
            "id": "dv-unique",
            "range": { "startRow": 0, "startColumn": 0, "endRow": 10, "endColumn": 0 },
            "kind": { "type": "unique" },
            "allowBlank": true
        }))
        .unwrap();
        assert_eq!(unique_rule.kind, DataValidationKind::Unique);
        unique_rule.validate_options().unwrap();

        let text_len_rule: DataValidationRule = serde_json::from_value(serde_json::json!({
            "id": "dv-len",
            "range": { "startRow": 0, "startColumn": 0, "endRow": 10, "endColumn": 0 },
            "kind": { "type": "textLength", "value": { "min": 2, "max": 8, "operator": "between" } },
            "allowBlank": true
        }))
        .unwrap();
        text_len_rule.validate_options().unwrap();

        // Outline group invariants: nested OK up to 8, partial overlap and depth 9 rejected.
        let nested_8: Vec<OutlineGroup> = (0..8u32)
            .map(|d| OutlineGroup {
                start: d,
                end: 20 - d,
                collapsed: false,
            })
            .collect();
        validate_outline_groups(&nested_8, 1_048_576, "s1", "行").unwrap();

        let mut nested_9 = nested_8.clone();
        nested_9.push(OutlineGroup {
            start: 8,
            end: 12,
            collapsed: false,
        });
        assert!(validate_outline_groups(&nested_9, 1_048_576, "s1", "行").is_err());

        let overlap = vec![
            OutlineGroup {
                start: 1,
                end: 5,
                collapsed: false,
            },
            OutlineGroup {
                start: 3,
                end: 7,
                collapsed: false,
            },
        ];
        assert!(validate_outline_groups(&overlap, 1_048_576, "s1", "行").is_err());
    }
}
