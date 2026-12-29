//! 把 .docx（ECMA-376 WordprocessingML）解析成 canonical `oo_schema::DocumentModel`。
//!
//! .docx 是一个 zip 包，当前 importer 读取其中两个部件：
//! - `word/document.xml`：正文内容与页面设置
//! - `word/styles.xml`：文档默认值与具名段落样式
//!
//! 尚未支持的脚注和尾注部件会进入结构化 loss report；它们不会被静默丢弃。
//! 表格以原生行列和合并范围交换；隐藏单元格来源保存在 DOCX 交换元数据中。
//! 编号和项目符号通过 word/numbering.xml 交换。
//! 图片会从 `document.xml.rels` 提取为稳定 assetId；写出端通过显式资产参数恢复
//! `word/media` 与关系部件，避免把二进制内容塞回 Document schema。

mod appearance;
mod archive;
mod doc;
mod document;
mod enclosure;
mod header_footer;
mod list_styles;
mod numbering;
mod props;
mod references;
mod shapes;
mod signature_png;
mod styles;
mod tables;
mod toc;
mod xml;

pub use doc::{inspect_doc, parse_doc_native, DocContainerKind};
pub use numbering::{parse_numbering, NumberingTable};
pub use props::{parse_shading_fill, ParaProps, TextProps};
pub use styles::{parse_styles, StyleSheet};

use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::io::{Cursor, Read};

use oo_schema::{
    BlockData, DocumentBlock, DocumentBlockKind, DocumentModel, HeaderFooterContent,
    HeaderFooterSegment, InlineStyle, RichText,
};
use quick_xml::events::Event;
use quick_xml::Reader;

use crate::xml::{attr, local_name};
use serde::Serialize;
use sha2::{Digest, Sha256};
use zip::write::SimpleFileOptions;

use archive::ImportArchive;

const DOCUMENT_PART: &str = "word/document.xml";
const STYLES_PART: &str = "word/styles.xml";
const NUMBERING_PART: &str = "word/numbering.xml";
const DOCUMENT_RELATIONSHIPS_PART: &str = "word/_rels/document.xml.rels";

#[derive(Debug, thiserror::Error)]
pub enum DocxError {
    #[error("不是有效的 zip 包：{0}")]
    Zip(#[from] zip::result::ZipError),

    #[error("XML 解析失败：{0}")]
    Xml(#[from] quick_xml::Error),

    #[error("读取部件失败：{0}")]
    Io(#[from] std::io::Error),

    #[error("缺少必需的部件 {0}，这可能不是一个 .docx 文件")]
    MissingPart(&'static str),

    #[error("部件 {0} 不是合法的 UTF-8")]
    NotUtf8(&'static str),

    #[error("XML 在 {0} 内提前结束")]
    UnexpectedEof(&'static str),

    #[error("DOCX 关系无效：{0}")]
    InvalidRelationship(String),

    #[error("DOCX 关系 {0} 引用的媒体不存在")]
    MissingMedia(String),

    #[error("Document schema 校验失败：{0}")]
    Schema(#[from] oo_schema::SchemaValidationError),

    #[error("DOCX 导出暂不支持 {0} block；请先使用原始 Artifact 保存")]
    UnsupportedBlock(&'static str),

    #[error("DOCX 导出缺少图片资产 {0}")]
    MissingAsset(String),

    #[error("DOCX 导出不支持媒体类型 {0}")]
    UnsupportedMedia(String),

    #[error("DOCX 表格样式不受支持：{0}")]
    UnsupportedTableStyle(String),

    #[error("DOCX 导入资源超限：{0}")]
    ResourceLimit(String),

    #[error("该 .doc 文档已加密或设置了打开密码，请先解除密码后再导入")]
    EncryptedDocument,

    #[error("无法解析 .doc 文件：{0}")]
    InvalidDoc(String),
}

/// DOCX 导入时从 ZIP 中提取的二进制资产。
///
/// `asset_id` 使用媒体内容的 SHA-256 派生，因此同一文档重复引用同一媒体时不会
/// 生成重复对象；服务端可以直接把它映射为 Artifact Asset 的稳定主键。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DocxAsset {
    pub asset_id: String,
    pub content_type: String,
    pub file_name: String,
    pub bytes: Vec<u8>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct DocxImport {
    pub document: DocumentModel,
    pub assets: Vec<DocxAsset>,
    pub loss_report: DocxLossReport,
}

/// 解析一份 .docx 的字节内容，直接产出 canonical `DocumentModel`。
///
/// `doc_id` 会进入 Artifact 外层，由调用方决定其取值。
pub fn parse_docx(bytes: &[u8], doc_id: impl Into<String>) -> Result<DocumentModel, DocxError> {
    Ok(parse_docx_with_assets(bytes, doc_id)?.document)
}

/// 解析 .docx，同时提取 `document.xml.rels` 声明的图片媒体。
pub fn parse_docx_with_assets(
    bytes: &[u8],
    doc_id: impl Into<String>,
) -> Result<DocxImport, DocxError> {
    let mut archive = ImportArchive::new(Cursor::new(bytes))?;
    let part_names = archive.file_names()?.into_iter().collect::<HashSet<_>>();
    let document_xml =
        read_part(&mut archive, DOCUMENT_PART)?.ok_or(DocxError::MissingPart(DOCUMENT_PART))?;
    let sheet = match read_part(&mut archive, STYLES_PART)? {
        Some(xml) => parse_styles(&xml)?,
        None => StyleSheet::default(),
    };
    let numbering = match read_part(&mut archive, NUMBERING_PART)? {
        Some(xml) => parse_numbering(&xml)?,
        None => NumberingTable::default(),
    };
    let relationship_xml = read_part_bytes(&mut archive, DOCUMENT_RELATIONSHIPS_PART)?;
    let relationships = relationship_xml
        .as_deref()
        .map(parse_media_relationships)
        .transpose()?;
    let mut media_relations = HashMap::new();
    let mut assets = Vec::new();
    let mut known_asset_ids = HashSet::new();
    for (rel_id, target) in relationships.unwrap_or_default() {
        let media_path = resolve_media_target(&target)?;
        let media = read_part_bytes(&mut archive, &media_path)?
            .ok_or_else(|| DocxError::MissingMedia(media_path.clone()))?;
        let digest = Sha256::digest(&media);
        let asset_id = format!("docx-{}", hex::encode(digest));
        media_relations.insert(rel_id, asset_id.clone());
        if known_asset_ids.insert(asset_id.clone()) {
            assets.push(DocxAsset {
                asset_id,
                content_type: content_type_for_path(&media_path).into(),
                file_name: media_path
                    .rsplit('/')
                    .next()
                    .filter(|name| !name.is_empty())
                    .unwrap_or("asset.bin")
                    .into(),
                bytes: media,
            });
        }
    }
    let hyperlinks = references::parse_hyperlinks(relationship_xml.as_deref())?;
    let reference_part = read_part_bytes(&mut archive, references::PART)?;
    let exchange = references::parse_exchange(reference_part.as_deref())?;
    let (mut model, losses, bands) = document::parse_document_with_links(
        &document_xml,
        &sheet,
        &numbering,
        doc_id,
        &media_relations,
        &hyperlinks,
        exchange.is_some(),
    )?;
    let settings = read_part(&mut archive, "word/settings.xml")?.unwrap_or_default();
    let interval = xml::default_tab_stop(&settings)?;
    // When the setting is absent Word uses half an inch. Avoid adding
    // unrelated settings to imported files which have no tabs at all.
    model.page_semantics.default_tab_stop_twips =
        interval.or_else(|| uses_tabs(&model).then_some(720));
    references::import_references(&mut model, &document_xml, exchange, &media_relations)?;
    let used = header_footer::attach(
        &mut archive,
        &mut model,
        bands,
        relationship_xml.as_deref().unwrap_or_default(),
    )?;
    model.validate()?;
    let loss_report = collect_docx_import_losses(&part_names, &losses, &used);
    Ok(DocxImport {
        document: model,
        assets,
        loss_report,
    })
}

fn collect_docx_import_losses(
    part_names: &HashSet<String>,
    body: &document::ImportLossCounters,
    used: &HashSet<String>,
) -> DocxLossReport {
    let mut unsupported = Vec::new();
    // 正文解析阶段就已经降级的结构：文字还在，结构语义没了。这些以前完全不上报，
    // 导入方只能靠肉眼发现「表格变成了一堆段落」。
    if body.flattened_tables > 0 {
        unsupported.push(DocxLoss {
            capability: "tableStructure",
            count: body.flattened_tables,
            detail: "嵌套表格已展开为一张可编辑的表格，相邻内容使用合并单元格保留。原嵌套层级和部分行列尺寸未保留。".into(),
        });
    }
    if body.dropped_list_numbering > 0 {
        unsupported.push(DocxLoss {
            capability: "listNumbering",
            count: body.dropped_list_numbering,
            detail: "未找到对应的 DOCX 编号定义，部分列表段落丢失项目符号或编号".into(),
        });
    }
    if body.dropped_hyperlink_targets > 0 {
        unsupported.push(DocxLoss {
            capability: "linkTarget",
            count: body.dropped_hyperlink_targets,
            detail: "DOCX 超链接文字已导入，链接目标（外部关系或书签锚点）未捕获".into(),
        });
    }
    if body.dropped_phonetics > 0 {
        unsupported.push(DocxLoss {
            capability: "phonetic",
            count: body.dropped_phonetics,
            detail: "已保留原文字，部分注音无法逐字对应".into(),
        });
    }
    if body.flattened_fields > 0 {
        unsupported.push(DocxLoss {
            capability: "fieldSemantics",
            count: body.flattened_fields,
            detail: "外部 DOCX 字段保留当前显示文字；尚不能完整恢复其自动更新规则".into(),
        });
    }
    let header_footer_count = part_names
        .iter()
        .filter(|name| {
            (name.starts_with("word/header") || name.starts_with("word/footer"))
                && name.ends_with(".xml")
                && !used.contains(*name)
        })
        .count();
    if header_footer_count > 0 {
        unsupported.push(DocxLoss {
            capability: "headerFooter",
            count: header_footer_count,
            detail: "未启用或缺少有效节引用的页眉页脚部件未导入".into(),
        });
    }
    if part_names.contains("word/footnotes.xml") {
        unsupported.push(DocxLoss {
            capability: "footnotes",
            count: 1,
            detail: "DOCX 脚注部件尚未导入".into(),
        });
    }
    if part_names.contains("word/endnotes.xml") {
        unsupported.push(DocxLoss {
            capability: "endnotes",
            count: 1,
            detail: "DOCX 尾注部件尚未导入".into(),
        });
    }
    DocxLossReport { unsupported }
}

fn parse_header_footer_content(xml: &str) -> Result<HeaderFooterContent, DocxError> {
    let mut reader = Reader::from_reader(xml.as_bytes());
    let mut segments = Vec::new();
    let mut style = InlineStyle::default();
    let mut instruction = String::new();
    let mut depth = 0usize;
    // Complex fields may split an instruction across runs. Never append
    // cached PAGE / NUMPAGES text in addition to its dynamic value.
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"fldSimple" => {
                if depth == 0 {
                    push_header_field(&mut segments, &attr(&e, "instr").unwrap_or_default());
                }
                reader.read_to_end(e.name())?;
            }
            Event::Empty(e) if local_name(&e) == b"fldSimple" && depth == 0 => {
                push_header_field(&mut segments, &attr(&e, "instr").unwrap_or_default())
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"fldChar" => {
                match attr(&e, "fldCharType").as_deref() {
                    Some("begin") => {
                        if depth == 0 {
                            instruction.clear();
                        }
                        depth += 1;
                    }
                    Some("end") if depth > 0 => {
                        depth -= 1;
                        if depth == 0 {
                            push_header_field(&mut segments, &instruction);
                        }
                    }
                    _ => {}
                }
            }
            Event::Start(e) if local_name(&e) == b"instrText" && depth == 1 => instruction
                .push_str(
                    &reader
                        .read_text(e.name())?
                        .decode()
                        .map_err(quick_xml::Error::from)?,
                ),
            Event::Start(e) if depth == 0 => match local_name(&e).as_slice() {
                b"r" => style = InlineStyle::default(),
                b"rPr" => {
                    let props = xml::read_text_props(&mut reader)?;
                    style = document::text_style(&props);
                    if props.font_family.is_none() && props.western_font_family.is_none() {
                        style.font_family = None;
                    }
                    if props.font_size.is_none() {
                        style.font_size = None;
                    }
                    if props.color.is_none() {
                        style.color = None;
                    }
                    if props.vertical_align.is_none() {
                        style.vertical_align = None;
                    }
                }
                b"t" => {
                    let encoded = reader
                        .read_text(e.name())?
                        .decode()
                        .map_err(quick_xml::Error::from)?;
                    let text =
                        quick_xml::escape::unescape(&encoded).map_err(quick_xml::Error::from)?;
                    push_header_text(&mut segments, &text, &style);
                }
                _ => {}
            },
            Event::Empty(e) if depth == 0 => match local_name(&e).as_slice() {
                b"br" => push_header_text(&mut segments, "\n", &style),
                b"tab" => push_header_text(&mut segments, "\t", &style),
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    for segment in &mut segments {
        if let HeaderFooterSegment::Text { content } = segment {
            if content
                .runs
                .iter()
                .all(|run| run.style == InlineStyle::default())
            {
                content.runs.clear();
            }
        }
    }
    Ok(HeaderFooterContent { segments })
}

fn push_header_field(segments: &mut Vec<HeaderFooterSegment>, instr: &str) {
    match instr
        .split_whitespace()
        .next()
        .unwrap_or("")
        .to_ascii_uppercase()
        .as_str()
    {
        "PAGE" => segments.push(HeaderFooterSegment::PageNumber),
        "NUMPAGES" => segments.push(HeaderFooterSegment::PageCount),
        _ => {}
    }
}

fn push_header_text(segments: &mut Vec<HeaderFooterSegment>, text: &str, style: &InlineStyle) {
    if text.is_empty() {
        return;
    }
    if !matches!(segments.last(), Some(HeaderFooterSegment::Text { .. })) {
        segments.push(HeaderFooterSegment::Text {
            content: RichText {
                text: String::new(),
                runs: Vec::new(),
            },
        });
    }
    if let Some(HeaderFooterSegment::Text { content }) = segments.last_mut() {
        let start = content.runs.last().map_or(0, |run| run.end);
        let end = start + text.chars().count();
        content.text.push_str(text);
        if let Some(last) = content.runs.last_mut().filter(|run| run.style == *style) {
            last.end = end;
        } else {
            content.runs.push(oo_schema::InlineRun {
                start,
                end,
                style: style.clone(),
            });
        }
    }
}

fn parse_media_relationships(xml: &[u8]) -> Result<Vec<(String, String)>, DocxError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(true);
    let mut relationships = Vec::new();
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e)
                if crate::xml::local_name(&e).as_slice() == b"Relationship" =>
            {
                let relation_type = crate::xml::attr(&e, "Type").unwrap_or_default();
                if relation_type.ends_with("/image") {
                    let id = crate::xml::attr(&e, "Id")
                        .ok_or_else(|| DocxError::InvalidRelationship("图片关系缺少 Id".into()))?;
                    let target = crate::xml::attr(&e, "Target").ok_or_else(|| {
                        DocxError::InvalidRelationship(format!("{id} 缺少 Target"))
                    })?;
                    relationships.push((id, target));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(relationships)
}

fn resolve_media_target(target: &str) -> Result<String, DocxError> {
    let mut parts = vec!["word".to_string()];
    let target = target.split('#').next().unwrap_or(target);
    for part in target.trim_start_matches('/').split('/') {
        match part {
            "" | "." => {}
            ".." => {
                parts
                    .pop()
                    .ok_or_else(|| DocxError::InvalidRelationship(target.to_string()))?;
            }
            segment if segment.contains('\\') => {
                return Err(DocxError::InvalidRelationship(target.to_string()))
            }
            segment => parts.push(segment.to_string()),
        }
    }
    let path = parts.join("/");
    if !path.starts_with("word/media/") {
        return Err(DocxError::InvalidRelationship(target.to_string()));
    }
    Ok(path)
}

fn content_type_for_path(path: &str) -> &'static str {
    match path
        .rsplit('.')
        .next()
        .map(str::to_ascii_lowercase)
        .as_deref()
    {
        Some("png") => "image/png",
        Some("jpg") | Some("jpeg") => "image/jpeg",
        Some("gif") => "image/gif",
        Some("svg") => "image/svg+xml",
        Some("webp") => "image/webp",
        Some("bmp") => "image/bmp",
        Some("tif") | Some("tiff") => "image/tiff",
        _ => "application/octet-stream",
    }
}

/// 将不含媒体的 canonical DocumentModel 导出为可被 Word/WPS 打开的最小 DOCX 包。
/// 一类被导出器近似或丢弃的文档能力。文本内容总是保留；这里列出的是
/// 无法在 DOCX 中保真的语义（如 todo 勾选态、链接目标）。
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxLoss {
    /// 稳定能力码，供 UI/SDK 直接消费：todoState | linkTarget | calloutStyle |
    /// structuralContainer | unknownKind，以及导入侧的 tableStructure | listNumbering |
    /// headerFooter | footnotes | endnotes。
    pub capability: &'static str,
    /// 受影响的 block 数量。
    pub count: usize,
    /// 面向用户的中文说明。
    pub detail: String,
}

/// DOCX 导出的能力损失报告。与 PPTX 的 `PptxLossReport` 同构：调用方可以
/// 把它展示给用户，而不是让导出器静默近似。表格、extension block 与缺失
/// 图片资产仍然是硬错误，不会进入报告。
#[derive(Debug, Clone, Default, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxLossReport {
    pub unsupported: Vec<DocxLoss>,
}

impl DocxLossReport {
    pub fn is_empty(&self) -> bool {
        self.unsupported.is_empty()
    }

    /// 适合放进 HTTP 响应头的紧凑 ASCII 摘要：`capability:count` 对。
    pub fn header_summary(&self) -> Option<String> {
        if self.unsupported.is_empty() {
            return None;
        }
        let summary = self
            .unsupported
            .iter()
            .map(|loss| format!("{}:{}", loss.capability, loss.count))
            .collect::<Vec<_>>()
            .join(",");
        Some(summary)
    }
}

fn collect_docx_losses(document: &DocumentModel) -> DocxLossReport {
    fn push(entries: &mut Vec<DocxLoss>, capability: &'static str, detail: &str) {
        if let Some(existing) = entries
            .iter_mut()
            .find(|entry| entry.capability == capability)
        {
            existing.count += 1;
        } else {
            entries.push(DocxLoss {
                capability,
                count: 1,
                detail: detail.to_string(),
            });
        }
    }
    let mut unsupported = Vec::new();
    for block in &document.blocks {
        if matches!(&block.data,BlockData::Image(image) if image.placement.wrap_side.is_none() && image.placement.offset_y < 0.)
        {
            push(
                &mut unsupported,
                "imagePlacement",
                "DOCX 行内图片不支持负段前距，向上偏移已归零",
            );
        }
        if let BlockData::Table(table) = &block.data {
            let alpha = table.rows.iter().flat_map(|row| &row.cells).any(|cell| {
                cell.style.fill_color.as_ref().is_some_and(|color| {
                    color.len() == 9 && !color.ends_with("ff") && !color.ends_with("FF")
                }) || [
                    &cell.style.borders.top,
                    &cell.style.borders.right,
                    &cell.style.borders.bottom,
                    &cell.style.borders.left,
                    &cell.style.borders.diagonal_down,
                    &cell.style.borders.diagonal_up,
                ]
                .into_iter()
                .flatten()
                .any(|border| {
                    border.color.len() == 9
                        && !border.color.ends_with("ff")
                        && !border.color.ends_with("FF")
                })
            });
            if alpha {
                push(
                    &mut unsupported,
                    "tableColorOpacity",
                    "DOCX 表格颜色仅显示不透明 RGB；原透明度保留在交换来源中",
                );
            }
        }
        match (&block.kind, &block.data) {
            (_, BlockData::Attachment(_)) => push(
                &mut unsupported,
                "attachmentBinary",
                "DOCX 中保留附件文件名；原始附件可在在线文档中下载",
            ),
            (_, BlockData::Todo { .. }) => {
                push(
                    &mut unsupported,
                    "todoState",
                    "todo 的勾选状态无法写入 DOCX，仅保留文本",
                );
            }
            (DocumentBlockKind::Link, _) => push(
                &mut unsupported,
                "linkTarget",
                "link block 的目标 URL 无法写回 DOCX，仅保留可见文本",
            ),
            (DocumentBlockKind::Callout, _) => push(
                &mut unsupported,
                "calloutStyle",
                "callout 的容器样式被导出为普通段落",
            ),
            (
                DocumentBlockKind::Page | DocumentBlockKind::Columns | DocumentBlockKind::Column,
                _,
            ) => push(
                &mut unsupported,
                "structuralContainer",
                "分页/多栏容器结构在 DOCX 中被展平为顺序段落",
            ),
            (DocumentBlockKind::Extension { type_id }, _)
                if matches!(
                    type_id.as_str(),
                    "oo.formula" | "oo.toc" | "oo.countdown" | "oo.signature" | "oo.control"
                ) =>
            {
                let detail = match type_id.as_str() {
                    "oo.signature" => "电子签名已作为签名图片与签署信息导出至 DOCX".to_string(),
                    _ => format!("扩展块 {type_id} 在 DOCX 中以文本段落近似导出"),
                };
                push(&mut unsupported, "extensionBlock", &detail);
            }
            (DocumentBlockKind::Unknown { type_id, .. }, _) => push(
                &mut unsupported,
                "unknownKind",
                &format!("未知块 {type_id} 仅保留原始文本"),
            ),
            _ => {}
        }
    }
    if !document.page_semantics.footnotes.is_empty() {
        unsupported.push(DocxLoss {
            capability: "footnotes",
            count: document.page_semantics.footnotes.len(),
            detail: "脚注已保留在 Artifact，但当前 DOCX writer 尚不写出 footnotes 部件".into(),
        });
    }
    if !document.page_semantics.endnotes.is_empty() {
        unsupported.push(DocxLoss {
            capability: "endnotes",
            count: document.page_semantics.endnotes.len(),
            detail: "尾注已保留在 Artifact，但当前 DOCX writer 尚不写出 endnotes 部件".into(),
        });
    }
    let detached = shapes::links::detached(document).len();
    if detached > 0 {
        unsupported.push(DocxLoss {
            capability: "shapeConnector",
            count: detached,
            detail: "独立绘图之间的连线仅保留在本应用回读信息中，Word 中不可见".into(),
        });
    }
    DocxLossReport { unsupported }
}

/// 导出 DOCX 并返回能力损失报告。字节与 [`write_docx`] 完全一致；表格、
/// extension 与资产错误仍按原样硬失败，不会出现在报告中。
pub fn write_docx_with_report(
    document: &DocumentModel,
    assets: &[DocxAsset],
) -> Result<DocxExport, DocxError> {
    let loss_report = collect_docx_losses(document);
    let bytes = write_docx_with_assets(document, assets)?;
    Ok(DocxExport { bytes, loss_report })
}

/// [`write_docx_with_report`] 的返回值。
#[derive(Debug)]
pub struct DocxExport {
    pub bytes: Vec<u8>,
    pub loss_report: DocxLossReport,
}

pub fn write_docx(document: &DocumentModel) -> Result<Vec<u8>, DocxError> {
    write_docx_internal(document, &[])
}

/// 导出包含图片 block 的 DOCX。
///
/// 图片字节必须由上层资产存储按 `asset_id` 显式提供；导出器不读取文件系统，也不
/// 把二进制对象写进 DocumentModel。缺少资产或媒体类型不可逆时会稳定失败。
pub fn write_docx_with_assets(
    document: &DocumentModel,
    assets: &[DocxAsset],
) -> Result<Vec<u8>, DocxError> {
    let mut asset_by_id = HashMap::new();
    for asset in assets {
        asset_by_id.insert(asset.asset_id.as_str(), asset);
    }
    let image_ids = image_asset_ids(document);
    let mut media = Vec::with_capacity(image_ids.len());
    for (index, asset_id) in image_ids.iter().enumerate() {
        let asset = asset_by_id
            .get(asset_id.as_str())
            .ok_or(DocxError::MissingAsset(asset_id.clone()))?;
        let extension = media_extension(&asset.content_type)
            .ok_or_else(|| DocxError::UnsupportedMedia(asset.content_type.clone()))?;
        media.push((
            asset_id.clone(),
            format!("rId{}", index + 3),
            format!("word/media/asset-{}.{}", index + 1, extension),
            *asset,
        ));
    }
    write_docx_internal(document, &media)
}

type ExportMedia<'a> = (String, String, String, &'a DocxAsset);

fn write_docx_internal(
    document: &DocumentModel,
    media: &[ExportMedia<'_>],
) -> Result<Vec<u8>, DocxError> {
    document.validate()?;
    for block in &document.blocks {
        if let BlockData::Table(table) = &block.data {
            tables::validate_export(table)?;
        }
    }
    if media.is_empty() && !image_asset_ids(document).is_empty() {
        return Err(DocxError::UnsupportedBlock("image"));
    }
    if document.blocks.iter().any(|block| {
        matches!(
            &block.data,
            BlockData::Extension(ext)
                if !matches!(
                    ext.type_id.as_str(),
                    "oo.formula"
                        | "oo.toc"
                        | "oo.countdown"
                        | "oo.signature"
                        | "oo.control"
                        | "oo.shape"
                )
        )
    }) {
        return Err(DocxError::UnsupportedBlock("extension"));
    }
    let mut all_media: Vec<OwnedExportMedia> = media
        .iter()
        .map(|item| OwnedExportMedia {
            asset_id: item.0.clone(),
            relationship_id: item.1.clone(),
            path: item.2.clone(),
            bytes: item.3.bytes.clone(),
        })
        .collect();
    let mut signature_index = 0usize;
    for block in &document.blocks {
        if let BlockData::Extension(ext) = &block.data {
            if ext.type_id == "oo.signature" {
                if let Some(png_bytes) = signature_png::render_signature_png(&ext.raw) {
                    signature_index += 1;
                    let rel_id = format!("rId{}", all_media.len() + 3);
                    all_media.push(OwnedExportMedia {
                        asset_id: signature_media_key(&block.id),
                        relationship_id: rel_id,
                        path: format!("word/media/signature-{signature_index}.png"),
                        bytes: png_bytes,
                    });
                }
            }
        }
    }
    let bands = header_footer::export(document, all_media.len());
    let interval = document
        .page_semantics
        .default_tab_stop_twips
        .or_else(|| uses_tabs(document).then_some(420));
    let settings = interval.is_some() || bands.even || document.page_semantics.appearance.is_some();
    let content_types = build_content_types_xml(
        all_media.iter().map(MediaExport::extension),
        &bands.types,
        settings,
    );
    let numbering = list_styles::export(document);
    let document_xml = build_document_xml(document, &all_media, &bands.sections, &numbering);
    let relationships = build_document_relationships_xml(
        all_media.iter().map(MediaExport::relationship),
        &bands.relationships,
        document,
        settings,
    );
    let mut parts: Vec<(String, String)> = vec![
        ("[Content_Types].xml".into(), content_types),
        ("_rels/.rels".into(), build_root_relationships_xml()),
        ("word/document.xml".into(), document_xml),
        ("word/styles.xml".into(), build_styles_xml()),
        ("word/numbering.xml".into(), numbering.xml),
        ("word/_rels/document.xml.rels".into(), relationships),
        (
            references::PART.into(),
            references::exchange_xml(document, &all_media),
        ),
    ];
    if settings {
        let background = if document.page_semantics.appearance.is_some() {
            "<w:displayBackgroundShape/>"
        } else {
            ""
        };
        let even = if bands.even {
            "<w:evenAndOddHeaders/>"
        } else {
            ""
        };
        let tab = interval
            .map(|n| format!(r#"<w:defaultTabStop w:val="{n}"/>"#))
            .unwrap_or_default();
        parts.push(("word/settings.xml".into(),format!(r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{background}{tab}{even}</w:settings>"#)));
    }
    parts.extend(bands.parts);
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in &parts {
        archive.start_file(name.as_str(), SimpleFileOptions::default())?;
        std::io::Write::write_all(&mut archive, content.as_bytes())?;
    }
    for item in &all_media {
        archive.start_file(item.path(), SimpleFileOptions::default())?;
        std::io::Write::write_all(&mut archive, item.bytes())?;
    }
    Ok(archive.finish()?.into_inner())
}

fn signature_media_key(block_id: &str) -> String {
    format!("__oo_signature__{block_id}")
}

struct OwnedExportMedia {
    asset_id: String,
    relationship_id: String,
    path: String,
    bytes: Vec<u8>,
}

impl MediaExport for OwnedExportMedia {
    fn asset_id(&self) -> &str {
        &self.asset_id
    }

    fn extension(&self) -> &str {
        self.path.rsplit('.').next().unwrap_or("bin")
    }

    fn relationship(&self) -> (&str, &str) {
        (
            self.relationship_id.as_str(),
            self.path
                .strip_prefix("word/")
                .unwrap_or(self.path.as_str()),
        )
    }

    fn path(&self) -> &str {
        &self.path
    }

    fn bytes(&self) -> &[u8] {
        &self.bytes
    }
}

trait MediaExport {
    fn asset_id(&self) -> &str;
    fn extension(&self) -> &str;
    fn relationship(&self) -> (&str, &str);
    fn path(&self) -> &str;
    fn bytes(&self) -> &[u8];
}

impl<'a> MediaExport for ExportMedia<'a> {
    fn asset_id(&self) -> &str {
        self.0.as_str()
    }

    fn extension(&self) -> &str {
        self.2.rsplit('.').next().unwrap_or("bin")
    }

    fn relationship(&self) -> (&str, &str) {
        (
            self.1.as_str(),
            self.2.strip_prefix("word/").unwrap_or(self.2.as_str()),
        )
    }

    fn path(&self) -> &str {
        &self.2
    }

    fn bytes(&self) -> &[u8] {
        &self.3.bytes
    }
}

fn build_header_footer_xml(
    root: &str,
    content: Option<&oo_schema::HeaderFooterContent>,
    mark: Option<&oo_schema::DocumentWatermark>,
) -> String {
    let mut body = String::new();
    if let Some(mark) = mark {
        body.push_str(&appearance::watermark_run(mark));
    }
    if let Some(content) = content {
        append_header_footer_segments(&mut body, content);
    }
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:{root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>{body}</w:p></w:{root}>"#
    )
}

fn append_header_footer_segments(xml: &mut String, content: &oo_schema::HeaderFooterContent) {
    for segment in &content.segments {
        match segment {
            oo_schema::HeaderFooterSegment::Text { content } => {
                append_rich_text(xml, content);
            }
            // 页码是字段而不是静态文本，Word 靠 fldSimple 在打开时刷新。
            oo_schema::HeaderFooterSegment::PageNumber => xml.push_str(
                r#"<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:noProof/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>"#,
            ),
            oo_schema::HeaderFooterSegment::PageCount => xml.push_str(
                r#"<w:fldSimple w:instr=" NUMPAGES \* Arabic "><w:r><w:rPr><w:noProof/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>"#,
            ),
        }
    }
}

fn build_document_xml<T: MediaExport>(
    document: &DocumentModel,
    media: &[T],
    bands: &[header_footer::Section],
    numbering: &list_styles::ExportNumbering<'_>,
) -> String {
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
    );
    if let Some(style) = &document.page_semantics.appearance {
        let _ = write!(
            xml,
            r#"<w:background w:color="{}"/>"#,
            xml_escape(style.shading.trim_start_matches('#'))
        );
    }
    xml.push_str("<w:body>");
    let block_map: std::collections::HashMap<&str, &DocumentBlock> = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect();
    // Word stores a non-final section on the paragraph preceding the next
    // section. Descendants belong to the same section as their root.
    let mut breaks = document.page_semantics.sections.windows(2).peekable();
    let mut band_index = 0;
    let mut pictures = TablePictures {
        sizes: media
            .iter()
            .filter_map(|asset| {
                let size = imagesize::blob_size(asset.bytes()).ok()?;
                (size.width > 0 && size.height > 0)
                    .then_some((asset.asset_id(), (size.width as f32, size.height as f32)))
            })
            .collect(),
        relations: media
            .iter()
            .map(|asset| (asset.asset_id(), asset.relationship().0))
            .collect(),
        next_id: (media.len() + document.blocks.len() + 1) as u32,
    };
    let section_starts = document
        .page_semantics
        .sections
        .iter()
        .map(|s| s.start_block_id.as_str())
        .collect();
    let indexes: HashMap<_, _> = document
        .blocks
        .iter()
        .enumerate()
        .map(|(i, b)| (b.id.as_str(), i))
        .collect();
    let mut next = 0;
    for (index, id) in document.root.iter().enumerate() {
        if index < next {
            continue;
        }
        let group = shapes::group::span(&document.root[index..], &block_map, &section_starts);
        next = index + group.map_or(1, |g| g.0);
        let setup = document
            .page_semantics
            .sections
            .get(band_index)
            .and_then(|s| s.page_setup.as_ref())
            .or(document.page_setup.as_ref());
        let mut boundary = String::new();
        if let Some(pair) =
            breaks.next_if(|pair| document.root.get(next) == Some(&pair[1].start_block_id))
        {
            append_section_properties(
                &mut boundary,
                Some(&pair[0]),
                pair[0].page_setup.as_ref().or(document.page_setup.as_ref()),
                pair[0].page_numbering.as_ref(),
                document.page_semantics.appearance.as_ref(),
                &bands[band_index],
            );
            band_index += 1;
        }
        if let Some((_, explicit)) = group {
            let members: Vec<_> = document.root[index..next]
                .iter()
                .map(|id| (indexes[id.as_str()], block_map[id.as_str()]))
                .collect();
            shapes::group::append(
                &mut xml,
                &members,
                explicit,
                setup,
                &boundary,
                &mut pictures.next_id,
                document,
            );
            continue;
        }
        append_block(
            &mut xml,
            &block_map,
            id,
            (media, &mut pictures),
            document,
            numbering,
            &boundary,
        );
    }
    let final_section = document.page_semantics.sections.last();
    append_section_properties(
        &mut xml,
        final_section,
        final_section
            .and_then(|section| section.page_setup.as_ref())
            .or(document.page_setup.as_ref()),
        final_section.and_then(|section| section.page_numbering.as_ref()),
        document.page_semantics.appearance.as_ref(),
        &bands[band_index],
    );
    xml.push_str("</w:body></w:document>");
    xml
}

struct TablePictures<'a> {
    sizes: HashMap<&'a str, (f32, f32)>,
    relations: HashMap<&'a str, &'a str>,
    next_id: u32,
}

impl TablePictures<'_> {
    fn extent(
        &self,
        asset: &str,
        width: Option<f32>,
        height: Option<f32>,
        fallback: (f32, f32),
        min: f32,
    ) -> (u32, u32) {
        let intrinsic = width.is_none() && height.is_none();
        let (w, h) = self.sizes.get(asset).copied().unwrap_or(fallback);
        let width = width.unwrap_or_else(|| height.map_or(w, |v| v * w / h));
        let height = height.unwrap_or(width * h / w);
        // Scale both axes together when only an intrinsic size was available.
        let scale = if !intrinsic {
            1.
        } else if width.max(height) > 8192. {
            8192. / width.max(height)
        } else if width.min(height) < min {
            min / width.min(height)
        } else {
            1.
        };
        let emu = |v: f32| ((v * scale).clamp(min, 8192.) * 9525.).round() as u32;
        (emu(width), emu(height))
    }
}

fn append_block(
    xml: &mut String,
    block_map: &std::collections::HashMap<&str, &DocumentBlock>,
    id: &str,
    (media, pictures): (&[impl MediaExport], &mut TablePictures<'_>),
    document: &DocumentModel,
    numbering: &list_styles::ExportNumbering<'_>,
    boundary: &str,
) {
    let Some(block) = block_map.get(id) else {
        return;
    };
    let index = document
        .blocks
        .iter()
        .position(|block| block.id == id)
        .unwrap_or(0);
    let (starts, ends) = references::block_bookmarks(document, id, index);
    let mut here = if block.children.is_empty() {
        boundary
    } else {
        ""
    };
    if let BlockData::Table(table) = &block.data {
        tables::append_table(xml, table, (&starts, &ends), pictures);
    } else if matches!(block.kind, DocumentBlockKind::Divider) {
        xml.push_str("<w:p><w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"6\" w:space=\"1\" w:color=\"B7B7B7\"/></w:pBdr></w:pPr>");
        xml.push_str(&starts);
        xml.push_str(&ends);
        xml.push_str("</w:p>");
    } else if let BlockData::Image(image) = &block.data {
        if let Some(relation) = media.iter().find(|item| item.asset_id() == image.asset_id) {
            // Keep offsets in the paragraph's coordinate system. One CSS pixel
            // is 15 twips for paragraph layout and 9525 EMU for DrawingML.
            let wrap = image.placement.wrap_side.map(|_| &image.placement);
            let (x, y) = if wrap.is_some() {
                (0, 0)
            } else {
                (
                    (image.placement.offset_x * 15.).round() as i32,
                    (image.placement.offset_y * 15.).round() as u32,
                )
            };
            xml.push_str("<w:p><w:pPr>");
            if block.presentation.page_break_before {
                xml.push_str("<w:pageBreakBefore/>");
            }
            let _ = write!(
                xml,
                r#"<w:spacing w:before="{y}" w:after="0"/><w:ind w:left="{x}"/>{}</w:pPr>{starts}"#,
                std::mem::take(&mut here)
            );
            let (cx, cy) = pictures.extent(
                &image.asset_id,
                image.size.width,
                image.size.height,
                (480., 240.),
                24.,
            );
            append_picture(
                xml,
                relation.relationship().0,
                pictures.next_id,
                cx,
                cy,
                &image.alt,
                wrap,
            );
            pictures.next_id += 1;
            xml.push_str(&ends);
            xml.push_str("</w:p>");
        }
    } else if let BlockData::Extension(ext) = &block.data {
        if ext.type_id == "oo.toc" {
            toc::append(
                xml,
                document,
                oo_document::export::TocSettings::from_raw(&ext.raw),
                &starts,
                &ends,
            );
        } else if ext.type_id == "oo.shape" {
            let shape = oo_document::shape::Shape::from_raw(&ext.raw);
            let _ = write!(
                xml,
                r#"<w:p><w:pPr>{}<w:jc w:val="{}"/>{}</w:pPr>{starts}"#,
                if shape.wrap_side.is_some() || shape.floating.is_some() {
                    r#"<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>"#
                        .to_owned()
                } else if shape.offset_x == 0 && shape.offset_y == 0 {
                    String::new()
                } else {
                    format!(
                        r#"<w:spacing w:before="{}"/><w:ind w:left="{}"/>"#,
                        shape.offset_y * 15,
                        shape.offset_x * 15
                    )
                },
                shape.align,
                std::mem::take(&mut here)
            );
            shapes::append(xml, shape, media.len() + index + 1);
            xml.push_str(&ends);
            xml.push_str("</w:p>");
        } else if ext.type_id == "oo.signature" {
            let signer = ext
                .raw
                .get("signer")
                .and_then(|v| v.as_str())
                .filter(|s| !s.trim().is_empty())
                .unwrap_or("签署人");
            let signed_at = ext
                .raw
                .get("signedAt")
                .and_then(|v| v.as_str())
                .unwrap_or("");
            let label = if signed_at.trim().is_empty() {
                format!("电子签名 · 签署人：{signer}")
            } else {
                format!("电子签名 · 签署人：{signer} · 签署日期：{signed_at}")
            };
            xml.push_str("<w:p><w:pPr><w:spacing w:before=\"120\" w:after=\"60\"/></w:pPr>");
            xml.push_str(&starts);
            xml.push_str("<w:r><w:rPr><w:b/><w:color w:val=\"334155\"/><w:sz w:val=\"20\"/></w:rPr><w:t xml:space=\"preserve\">");
            xml.push_str(&xml_escape(&label));
            xml.push_str("</w:t></w:r>");
            xml.push_str(&ends);
            xml.push_str("</w:p>");
            let sig_key = signature_media_key(&block.id);
            if let Some((media_idx, relation)) = media
                .iter()
                .enumerate()
                .find(|(_, item)| item.asset_id() == sig_key)
            {
                append_image_run(
                    xml,
                    relation.relationship().0,
                    media_idx as u32 + 1,
                    signature_png::SIGNATURE_EMU_CX,
                    signature_png::SIGNATURE_EMU_CY,
                );
            }
        } else {
            let formatted = ext.prompt_formatting().ok().flatten();
            let fallback_text = match ext.type_id.as_str() {
                "oo.formula" => {
                    let latex = ext.raw.get("latex").and_then(|v| v.as_str()).unwrap_or("");
                    format!("$$ {latex} $$")
                }
                "oo.countdown" => {
                    let title = ext
                        .raw
                        .get("title")
                        .and_then(|v| v.as_str())
                        .unwrap_or("倒计时");
                    let date = ext
                        .raw
                        .get("targetDate")
                        .and_then(|v| v.as_str())
                        .unwrap_or("");
                    format!("倒计时：{title} ({date})")
                }
                "oo.control" => {
                    let label = ext
                        .raw
                        .get("label")
                        .and_then(|v| v.as_str())
                        .unwrap_or("文档控件");
                    let value = ext.raw.get("value").and_then(|v| v.as_str()).unwrap_or("");
                    if formatted.is_some() {
                        format!("【{label}】")
                    } else {
                        format!("【{label}】{value}")
                    }
                }
                _ => String::new(),
            };
            xml.push_str("<w:p>");
            append_paragraph_properties(xml, block, numbering, std::mem::take(&mut here));
            xml.push_str(&starts);
            if !fallback_text.is_empty() {
                xml.push_str("<w:r><w:t xml:space=\"preserve\">");
                xml.push_str(&xml_escape(&fallback_text));
                xml.push_str("</w:t></w:r>");
            }
            if let Some(content) = formatted {
                append_rich_text(xml, &content);
            }
            xml.push_str(&ends);
            xml.push_str("</w:p>");
        }
    } else {
        xml.push_str("<w:p>");
        append_paragraph_properties(xml, block, numbering, std::mem::take(&mut here));
        xml.push_str(&starts);
        references::append_generated(xml, document, id, index, true);
        let (text_start, text_end) = references::caption_text_bookmark(document, id, index);
        xml.push_str(&text_start);
        if let Some(content) = &block.content {
            append_rich_text(xml, content);
        } else if let BlockData::Attachment(file) = &block.data {
            xml.push_str("<w:r><w:t xml:space=\"preserve\">");
            xml.push_str(&xml_escape(&file.file_name));
            xml.push_str("</w:t></w:r>");
        }
        xml.push_str(&text_end);
        references::append_generated(xml, document, id, index, false);
        xml.push_str(&ends);
        xml.push_str("</w:p>");
    }
    if !here.is_empty() {
        // Tables, images and content controls lack an outer paragraph to
        // hold the boundary. Mark the carrier to avoid importing a blank row.
        let _ = write!(
            xml,
            r#"<w:p><w:pPr><w:pStyle w:val="AgentBuffSectionBoundary"/><w:spacing w:line="1" w:lineRule="exact"/>{here}</w:pPr></w:p>"#
        );
    }
    for (i, child) in block.children.iter().enumerate() {
        let tail = if i + 1 == block.children.len() {
            boundary
        } else {
            ""
        };
        append_block(
            xml,
            block_map,
            child,
            (media, pictures),
            document,
            numbering,
            tail,
        );
    }
}

fn append_image_run(xml: &mut String, relation_id: &str, drawing_id: u32, cx: u32, cy: u32) {
    xml.push_str("<w:p>");
    append_inline_picture(xml, relation_id, drawing_id, cx, cy, "");
    xml.push_str("</w:p>");
}

fn append_inline_picture(
    xml: &mut String,
    relation_id: &str,
    drawing_id: u32,
    cx: u32,
    cy: u32,
    alt: &str,
) {
    append_picture(xml, relation_id, drawing_id, cx, cy, alt, None);
}

fn append_picture(
    xml: &mut String,
    relation_id: &str,
    drawing_id: u32,
    cx: u32,
    cy: u32,
    alt: &str,
    wrap: Option<&oo_schema::ImagePlacement>,
) {
    xml.push_str("<w:r><w:drawing>");
    if let Some(placement) = wrap {
        let right = placement.wrap_side == Some(oo_schema::ImageWrapSide::Right);
        let text = if right { "left" } else { "right" };
        let horizontal = if right {
            "<wp:align>right</wp:align>".to_owned()
        } else {
            format!(
                "<wp:posOffset>{}</wp:posOffset>",
                (placement.offset_x * 9525.).round() as i32
            )
        };
        let vertical = (placement.offset_y * 9525.).round() as i32;
        let _ = write!(
            xml,
            r#"<wp:anchor distT="0" distB="76200" distL="114300" distR="114300" simplePos="0" relativeHeight="{drawing_id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">{horizontal}</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{vertical}</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:wrapSquare wrapText="{text}"/>"#
        );
    } else {
        let _ = write!(xml, r#"<wp:inline><wp:extent cx="{cx}" cy="{cy}"/>"#);
    }
    let alt = xml_escape(&alt.chars().filter(|c| is_xml_char(*c)).collect::<String>())
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
        .replace('\t', "&#9;");
    let _ = write!(
        xml,
        "<wp:docPr id=\"{drawing_id}\" name=\"Open Office image\" descr=\"{alt}\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"{drawing_id}\" name=\"image\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"{}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>",
        xml_escape(relation_id)
    );
    xml.push_str(if wrap.is_some() {
        "</wp:anchor>"
    } else {
        "</wp:inline>"
    });
    xml.push_str("</w:drawing></w:r>");
}

fn image_asset_ids(document: &DocumentModel) -> Vec<String> {
    let blocks = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect::<HashMap<_, _>>();
    let mut result = Vec::new();
    fn visit(id: &str, blocks: &HashMap<&str, &DocumentBlock>, result: &mut Vec<String>) {
        let Some(block) = blocks.get(id) else {
            return;
        };
        if let BlockData::Image(image) = &block.data {
            result.push(image.asset_id.clone());
        } else if let BlockData::Table(table) = &block.data {
            result.extend(
                table
                    .rows
                    .iter()
                    .flat_map(|row| &row.cells)
                    .flat_map(|cell| &cell.images)
                    .map(|image| image.asset_id.clone()),
            );
        }
        for child in &block.children {
            visit(child, blocks, result);
        }
    }
    for id in &document.root {
        visit(id, &blocks, &mut result);
    }
    // Many anchors can share a single binary. Preserve first-use order and
    // give each drawing a distinct docPr ID without duplicating ZIP media.
    let mut seen = HashSet::new();
    result.retain(|id| seen.insert(id.clone()));
    result
}

fn append_paragraph_properties(
    xml: &mut String,
    block: &DocumentBlock,
    numbering: &list_styles::ExportNumbering<'_>,
    boundary: &str,
) {
    let mut properties = String::new();
    match block.kind {
        DocumentBlockKind::Heading { level } => {
            let _ = write!(
                properties,
                "<w:pStyle w:val=\"Heading{}\"/>",
                level.clamp(1, 9)
            );
        }
        DocumentBlockKind::Quote => properties.push_str("<w:pStyle w:val=\"Quote\"/>"),
        DocumentBlockKind::Code => properties.push_str("<w:pStyle w:val=\"Code\"/>"),
        _ => {}
    }
    if matches!(block.kind, DocumentBlockKind::Paragraph) {
        if let Some(named_style) = &block.presentation.named_style {
            let name = xml_escape(&named_style.name);
            let _ = write!(properties, "<w:pStyle w:val=\"{name}\"/>");
        }
    }
    let presentation = &block.presentation;
    let alignment = match presentation.align {
        oo_schema::BlockAlignment::Center => "center",
        oo_schema::BlockAlignment::Right => "right",
        oo_schema::BlockAlignment::Justify if presentation.word_break => "distribute",
        oo_schema::BlockAlignment::Justify => "both",
        oo_schema::BlockAlignment::Left => "left",
    };
    let _ = write!(properties, "<w:jc w:val=\"{alignment}\"/>");

    if let Some(value) = presentation.text_alignment {
        use oo_schema::LineTextAlignment::*;
        let name = match value {
            Top => "top",
            Center => "center",
            Baseline => "baseline",
            Bottom => "bottom",
            Auto => "auto",
        };
        let _ = write!(properties, r#"<w:textAlignment w:val="{name}"/>"#);
    }
    if !presentation.tab_stops.is_empty() {
        use oo_schema::{TabAlignment as A, TabLeader as L};
        properties.push_str("<w:tabs>");
        for stop in &presentation.tab_stops {
            let align = match stop.align {
                A::Left => "left",
                A::Right => "right",
                A::Center => "center",
                A::Decimal => "decimal",
            };
            let leader = match stop.leader {
                L::None => "none",
                L::Dot => "dot",
                L::MiddleDot => "middleDot",
                L::Hyphen => "hyphen",
                L::Underscore => "underscore",
                L::Heavy => "heavy",
            };
            let _ = write!(
                properties,
                r#"<w:tab w:val="{align}" w:leader="{leader}" w:pos="{}"/>"#,
                stop.position_twips
            );
        }
        properties.push_str("</w:tabs>");
    }
    let (line, rule) = match presentation.line_height {
        oo_schema::LineHeight::Multiple(m) => ((m * 240.0).round() as u16, "auto"),
        oo_schema::LineHeight::Absolute { rule, twips } => (
            twips,
            match rule {
                oo_schema::LineRule::Exact => "exact",
                oo_schema::LineRule::AtLeast => "atLeast",
            },
        ),
    };
    properties.push_str("<w:spacing");
    for (side, gap) in [
        ("before", presentation.spacing_before),
        ("after", presentation.spacing_after),
    ] {
        use oo_schema::{ParagraphSpacing::*, SpacingRule::*};
        match gap {
            Pixels(px) => write!(properties, r#" w:{side}="{}""#, (px * 15.).round() as u32),
            Relative(Auto) => write!(properties, r#" w:{side}Autospacing="1""#),
            Relative(LineHundredths(n)) => write!(properties, r#" w:{side}Lines="{n}""#),
        }
        .unwrap();
    }
    let _ = write!(properties, r#" w:line="{line}" w:lineRule="{rule}"/>"#);
    for (tag, value) in [
        ("keepNext", presentation.keep_next),
        ("widowControl", presentation.widow_control),
        ("contextualSpacing", presentation.contextual_spacing),
        ("snapToGrid", presentation.snap_to_grid),
        ("kinsoku", presentation.kinsoku),
        ("wordWrap", presentation.wrap_latin.map(|v| !v)),
        ("autoSpaceDE", presentation.auto_space_latin),
        ("autoSpaceDN", presentation.auto_space_digits),
    ] {
        if let Some(on) = value {
            let _ = write!(properties, r#"<w:{tag} w:val="{}"/>"#, u8::from(on));
        }
    }

    if presentation.indent_start != 0.
        || presentation.indent_end != 0.0
        || presentation.first_line_indent > 0.0
        || presentation.hanging_indent > 0.0
    {
        properties.push_str("<w:ind");
        if presentation.indent_start != 0.
            && presentation
                .list
                .as_ref()
                .and_then(|l| l.definition())
                .is_none()
        {
            let _ = write!(
                properties,
                " w:left=\"{}\"",
                twips(presentation.indent_start as f64 * f64::from(props::PT_PER_INDENT_LEVEL))
            );
        }
        if presentation.indent_end != 0.0 {
            let _ = write!(
                properties,
                " w:right=\"{}\"",
                twips(presentation.indent_end as f64 * f64::from(props::PT_PER_INDENT_LEVEL))
            );
        }
        if presentation.first_line_indent > 0.0 {
            let _ = write!(
                properties,
                " w:firstLine=\"{}\" w:firstLineChars=\"{}\"",
                twips(presentation.first_line_indent as f64 * 12.0),
                (presentation.first_line_indent as f64 * 100.0).round() as i64
            );
        } else if presentation.hanging_indent > 0.0 {
            let _ = write!(
                properties,
                " w:hanging=\"{}\" w:hangingChars=\"{}\"",
                twips(presentation.hanging_indent as f64 * 12.0),
                (presentation.hanging_indent as f64 * 100.0).round() as i64
            );
        }
        properties.push_str("/>");
    }
    if presentation.page_break_before {
        properties.push_str("<w:pageBreakBefore/>");
    }
    if presentation.keep_lines {
        properties.push_str("<w:keepLines/>");
    }
    if let Some(list) = &presentation.list {
        let level = u64::from(list.level).min(8);
        let num_id = numbering.ids[block.id.as_str()];
        let _ = write!(
            properties,
            "<w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{num_id}\"/></w:numPr>"
        );
    }
    if let Some(level) = presentation.outline_level {
        let value = level.checked_sub(1).unwrap_or(9);
        let _ = write!(properties, r#"<w:outlineLvl w:val="{value}"/>"#);
    }
    if !properties.is_empty() {
        xml.push_str("<w:pPr>");
        xml.push_str(&properties);
        xml.push_str(boundary);
        xml.push_str("</w:pPr>");
    }
}

fn append_rich_text(xml: &mut String, content: &RichText) {
    let chars: Vec<char> = content.text.chars().collect();
    if content.runs.is_empty() {
        append_run(xml, &chars, &InlineStyle::default());
        return;
    }
    for run in &content.runs {
        append_run(xml, &chars[run.start..run.end], &run.style);
    }
}

fn append_run(xml: &mut String, chars: &[char], style: &InlineStyle) {
    if chars.is_empty() {
        return;
    }
    if let Some(link) = &style.link {
        match link {
            oo_schema::InlineLink::External { url } => {
                let _ = write!(
                    xml,
                    "<w:hyperlink r:id=\"{}\">",
                    references::link_relationship(url)
                );
            }
            oo_schema::InlineLink::Reference { target_id } => {
                let _ = write!(
                    xml,
                    "<w:hyperlink w:anchor=\"{}\">",
                    references::reference_anchor(target_id)
                );
            }
        }
    }
    if let Some(format) = style.enclosure {
        enclosure::write(xml, chars, style, format);
        if style.link.is_some() {
            xml.push_str("</w:hyperlink>");
        }
        return;
    }
    xml.push_str("<w:r>");
    append_run_properties(xml, style);
    let mut text = String::new();
    for &character in chars {
        match character {
            '\n' => {
                append_text_node(xml, &text);
                text.clear();
                xml.push_str("<w:br/>");
            }
            '\t' => {
                append_text_node(xml, &text);
                text.clear();
                xml.push_str("<w:tab/>");
            }
            character
                if style.phonetic.is_some()
                    && is_xml_char(character)
                    && !character.is_whitespace() =>
            {
                append_text_node(xml, &text);
                text.clear();
                let size =
                    half_points(style.font_size.unwrap_or(oo_document::BODY_FONT_SIZE_PT) as f64);
                let rt_size = (size / 2).max(2);
                let _ = write!(
                    xml,
                    r#"<w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="{rt_size}"/><w:hpsRaise w:val="{size}"/><w:hpsBaseText w:val="{size}"/><w:lid w:val="zh-CN"/></w:rubyPr><w:rt><w:r><w:rPr><w:sz w:val="{rt_size}"/></w:rPr>"#
                );
                append_text_node(xml, style.phonetic.as_deref().unwrap_or_default());
                xml.push_str("</w:r></w:rt><w:rubyBase><w:r>");
                append_run_properties(xml, style);
                append_text_node(xml, &character.to_string());
                xml.push_str("</w:r></w:rubyBase></w:ruby>");
            }
            character if is_xml_char(character) => text.push(character),
            _ => {}
        }
    }
    append_text_node(xml, &text);
    xml.push_str("</w:r>");
    if style.link.is_some() {
        xml.push_str("</w:hyperlink>");
    }
}

const RUN_COLOR_NS: &str = "urn:agentbuff:docs:run-color:1";

fn run_alpha(token: Option<&str>, rgb: &str) -> String {
    token.and_then(props::opacity_hex).map(|a|
        format!(r##" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:ab="{RUN_COLOR_NS}" mc:Ignorable="ab" ab:rgba="#{rgb}{a}""##)
    ).unwrap_or_default()
}

/// Word has RGB shading and only 16 native highlight colors. For other
/// highlights show the exact visible RGB as shading, retaining the two roles
/// as ignorable metadata. External readers may discard that distinction.
fn append_run_background(properties: &mut String, style: &InlineStyle) {
    let shading = style.shading.as_deref().and_then(props::word_rgb);
    if let Some(highlight) = style.highlight.as_deref().and_then(props::word_rgb) {
        if let Some(value) = props::highlight_name(&highlight) {
            let extra = run_alpha(style.highlight.as_deref(), &highlight);
            let _ = write!(properties, r#"<w:highlight w:val="{value}"{extra}/>"#);
        } else {
            let alpha = style
                .highlight
                .as_deref()
                .and_then(props::opacity_hex)
                .unwrap_or_default();
            let base_alpha = style
                .shading
                .as_deref()
                .and_then(props::opacity_hex)
                .unwrap_or_default();
            let under = shading
                .map(|v| format!(r##" ab:shading="#{v}{base_alpha}""##))
                .unwrap_or_default();
            let _ = write!(
                properties,
                r##"<w:shd w:val="clear" w:color="auto" w:fill="{highlight}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:ab="{RUN_COLOR_NS}" mc:Ignorable="ab" ab:highlight="#{highlight}{alpha}"{under}/>"##
            );
            return;
        }
    }
    if let Some(fill) = shading {
        let extra = run_alpha(style.shading.as_deref(), &fill);
        let _ = write!(
            properties,
            r#"<w:shd w:val="clear" w:color="auto" w:fill="{fill}"{extra}/>"#
        );
    }
}

fn append_run_properties(xml: &mut String, style: &InlineStyle) {
    let mut properties = String::new();
    if style.bold {
        properties.push_str("<w:b/>");
    }
    if style.italic {
        properties.push_str("<w:i/>");
    }
    match style.font_caps {
        Some(oo_schema::FontCaps::AllCaps) => properties.push_str("<w:caps/>"),
        Some(oo_schema::FontCaps::SmallCaps) => properties.push_str("<w:smallCaps/>"),
        None => {}
    }
    if style.strikethrough {
        properties.push_str(if style.double_strike {
            "<w:dstrike/>"
        } else {
            "<w:strike/>"
        });
    }
    if style.font_family.is_some() || style.western_font_family.is_some() {
        let primary = |stack: &str| xml_escape(&oo_schema::font_family::primary_font_family(stack));
        let east = style.font_family.as_deref().map(primary);
        let east_attr = east
            .as_ref()
            .map(|face| format!(r#" w:eastAsia="{face}""#))
            .unwrap_or_default();
        let font = style
            .western_font_family
            .as_deref()
            .map(primary)
            .or(east)
            .unwrap_or_default();
        let _ = write!(
            properties,
            "<w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"{east_attr} w:cs=\"{font}\"/>"
        );
    }
    if let Some(enabled) = style.snap_to_grid {
        let _ = write!(
            properties,
            r#"<w:snapToGrid w:val="{}"/>"#,
            u8::from(enabled)
        );
    }
    if let Some(spacing) = style.letter_spacing {
        let _ = write!(
            properties,
            "<w:spacing w:val=\"{}\"/>",
            (spacing * 15.0).round() as i32
        );
    }
    if let Some(scale) = style.char_scale {
        let _ = write!(properties, "<w:w w:val=\"{scale}\"/>");
    }
    if let Some(size) = style.font_size {
        // The canonical run has one resolved size for all its characters.
        let _ = write!(
            properties,
            r#"<w:sz w:val="{0}"/><w:szCs w:val="{0}"/>"#,
            half_points(size as f64)
        );
    }
    if let Some(color) = style.color.as_deref() {
        if let Some(color) = props::word_rgb(color) {
            let extra = run_alpha(style.color.as_deref(), &color);
            let _ = write!(properties, "<w:color w:val=\"{color}\"{extra}/>");
        }
    }
    if style.underline {
        use oo_schema::UnderlineStyle;
        let line = match style.underline_style {
            Some(UnderlineStyle::Double) => "double",
            Some(UnderlineStyle::Thick) => "thick",
            Some(UnderlineStyle::DotDash) => "dotDash",
            Some(UnderlineStyle::DotDotDash) => "dotDotDash",
            Some(UnderlineStyle::Dotted) => "dotted",
            Some(UnderlineStyle::Dashed) => "dash",
            Some(UnderlineStyle::Wavy) => "wave",
            Some(UnderlineStyle::DoubleWavy) => "wavyDouble",
            _ => "single",
        };
        if let Some(color) = style.underline_color.as_deref().and_then(props::word_rgb) {
            let extra = run_alpha(style.underline_color.as_deref(), &color);
            let _ = write!(
                properties,
                r#"<w:u w:val="{line}" w:color="{color}"{extra}/>"#
            );
        } else {
            let _ = write!(properties, "<w:u w:val=\"{line}\"/>");
        }
    }
    append_run_background(&mut properties, style);
    match style.vertical_align {
        Some(oo_schema::VerticalAlign::Superscript) => {
            properties.push_str("<w:vertAlign w:val=\"superscript\"/>")
        }
        Some(oo_schema::VerticalAlign::Subscript) => {
            properties.push_str("<w:vertAlign w:val=\"subscript\"/>")
        }
        _ => {}
    }
    if !properties.is_empty() {
        xml.push_str("<w:rPr>");
        xml.push_str(&properties);
        xml.push_str("</w:rPr>");
    }
}

fn append_text_node(xml: &mut String, text: &str) {
    if text.is_empty() {
        return;
    }
    let escaped = xml_escape(text);
    if text.starts_with(' ') || text.ends_with(' ') {
        let _ = write!(xml, "<w:t xml:space=\"preserve\">{escaped}</w:t>");
    } else {
        let _ = write!(xml, "<w:t>{escaped}</w:t>");
    }
}

fn append_section_properties(
    xml: &mut String,
    section: Option<&oo_schema::DocumentSection>,
    page_setup: Option<&oo_schema::PageSetup>,
    page_numbering: Option<&oo_schema::DocumentPageNumbering>,
    appearance: Option<&oo_schema::DocumentPageAppearance>,
    band: &header_footer::Section,
) {
    let page = page_setup.cloned().unwrap_or(oo_schema::PageSetup {
        width: 612.0,
        height: 792.0,
        margin_top: 72.0,
        margin_right: 72.0,
        margin_bottom: 72.0,
        grid: None,
        margin_left: 72.0,
    });
    xml.push_str("<w:sectPr>");
    xml.push_str(&band.references);
    if let Some(kind) = section.and_then(|s| s.break_type.as_ref()) {
        use oo_schema::SectionBreak::*;
        let value = match kind {
            Continuous => "continuous",
            NextColumn => "nextColumn",
            EvenPage => "evenPage",
            OddPage => "oddPage",
            NextPage => "nextPage",
        };
        let _ = write!(xml, r#"<w:type w:val="{value}"/>"#);
    }
    let _ = write!(
        xml,
        "<w:pgSz w:w=\"{}\" w:h=\"{}\"/><w:pgMar w:top=\"{}\" w:right=\"{}\" w:bottom=\"{}\" w:left=\"{}\"/>",
        twips(page.width as f64),
        twips(page.height as f64),
        twips(page.margin_top as f64),
        twips(page.margin_right as f64),
        twips(page.margin_bottom as f64),
        twips(page.margin_left as f64)
    );
    if let Some(numbering) = page_numbering {
        let format = match numbering.format {
            oo_schema::PageNumberFormat::Decimal => "decimal",
            oo_schema::PageNumberFormat::UpperRoman => "upperRoman",
            oo_schema::PageNumberFormat::LowerRoman => "lowerRoman",
            oo_schema::PageNumberFormat::UpperLetter => "upperLetter",
            oo_schema::PageNumberFormat::LowerLetter => "lowerLetter",
        };
        let _ = write!(
            xml,
            "<w:pgNumType w:start=\"{}\" w:fmt=\"{}\"/>",
            numbering.start_at, format
        );
    }
    if let Some(columns) = section
        .and_then(|s| s.columns)
        .or_else(|| appearance.map(|style| style.columns))
    {
        appearance::append_columns(xml, columns, &page);
    }
    if band.first {
        xml.push_str("<w:titlePg/>");
    }
    if let Some(grid) = page.grid {
        let kind = match (grid.line_pitch_twips, grid.char_space) {
            (Some(_), Some(_)) => "linesAndChars",
            (Some(_), None) => "lines",
            _ => "snapToChars",
        };
        let _ = write!(xml, r#"<w:docGrid w:type="{kind}""#);
        if let Some(pitch) = grid.line_pitch_twips {
            let _ = write!(xml, r#" w:linePitch="{pitch}""#);
        }
        if let Some(space) = grid.char_space {
            let _ = write!(xml, r#" w:charSpace="{space}""#);
        }
        xml.push_str("/>");
    }
    xml.push_str("</w:sectPr>");
}

fn uses_tabs(document: &oo_schema::DocumentModel) -> bool {
    document.blocks.iter().any(|b| {
        !b.presentation.tab_stops.is_empty()
            || b.content.as_ref().is_some_and(|c| c.text.contains('\t'))
    })
}

fn twips(points: f64) -> i64 {
    (points * 20.0).round() as i64
}

fn half_points(points: f64) -> i64 {
    (points * 2.0).round() as i64
}

fn xml_escape(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
}

fn is_xml_char(character: char) -> bool {
    matches!(
        character,
        '\u{9}'
            | '\u{A}'
            | '\u{D}'
            | '\u{20}'..='\u{D7FF}'
            | '\u{E000}'..='\u{FFFD}'
            | '\u{10000}'..='\u{10FFFF}'
    )
}

fn build_styles_xml() -> String {
    let body_half_points = (oo_document::BODY_FONT_SIZE_PT * 2.0) as u16;
    let mut styles = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="等线"/><w:sz w:val="{body_half_points}"/><w:szCs w:val="{body_half_points}"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:pPr><w:ind w:left="360"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr></w:style>
"#,
    );
    for (level, half_points) in (1..=9).zip([36, 32, 28, 24, 22, 22, 22, 22, 22]) {
        let _ = writeln!(
            styles,
            r#"<w:style w:type="paragraph" w:styleId="Heading{level}"><w:name w:val="heading {level}"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="{}"/></w:pPr><w:rPr><w:b/><w:sz w:val="{half_points}"/><w:szCs w:val="{half_points}"/></w:rPr></w:style>"#,
            level - 1
        );
    }
    for style in oo_document::quick_styles::quick_styles() {
        let _ = write!(
            styles,
            r#"<w:style w:type="paragraph" w:styleId="{}"><w:name w:val="{}"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr>"#,
            style.id,
            xml_escape(&style.label)
        );
        if style.rule {
            styles.push_str(r#"<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="2058A0"/></w:pBdr>"#);
        }
        styles.push_str("</w:pPr><w:rPr>");
        if style.bold {
            styles.push_str("<w:b/>");
        }
        if style.italic {
            styles.push_str("<w:i/>");
        }
        if style.small_caps {
            styles.push_str("<w:smallCaps/>");
        }
        if let Some(spacing) = style.spacing_twips {
            let _ = write!(styles, r#"<w:spacing w:val="{}"/>"#, spacing);
        }
        if let Some(color) = &style.color {
            let _ = write!(
                styles,
                r#"<w:color w:val="{}"/>"#,
                color.trim_start_matches('#')
            );
        }
        if let Some(size) = style.size {
            let _ = write!(
                styles,
                r#"<w:sz w:val="{0}"/><w:szCs w:val="{0}"/>"#,
                size * 2
            );
        }
        styles.push_str("</w:rPr></w:style>\n");
    }
    styles.push_str("</w:styles>");
    styles
}

fn build_content_types_xml<'a>(
    extensions: impl Iterator<Item = &'a str>,
    header_types: &str,
    settings: bool,
) -> String {
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>"#,
    );
    if settings {
        xml.push_str(r#"<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>"#);
    }
    let mut seen = HashSet::new();
    for extension in extensions {
        if !seen.insert(extension) {
            continue;
        }
        let content_type = match extension {
            "png" => "image/png",
            "jpg" | "jpeg" => "image/jpeg",
            "gif" => "image/gif",
            "bmp" => "image/bmp",
            _ => continue,
        };
        let _ = write!(
            xml,
            "<Default Extension=\"{extension}\" ContentType=\"{content_type}\"/>"
        );
    }
    xml.push_str(header_types);
    xml.push_str("</Types>");
    xml
}

fn build_root_relationships_xml() -> String {
    String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
    )
}

fn build_document_relationships_xml<'a>(
    relationships: impl Iterator<Item = (&'a str, &'a str)>,
    header_rels: &str,
    document: &DocumentModel,
    settings: bool,
) -> String {
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>"#,
    );
    if settings {
        xml.push_str(r#"<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>"#);
    }
    for (id, target) in relationships {
        let _ = write!(xml, "<Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"{}\"/>", xml_escape(id), xml_escape(target));
    }
    xml.push_str(header_rels);
    references::append_link_relationships(&mut xml, document);
    xml.push_str("</Relationships>");
    xml
}

fn media_extension(content_type: &str) -> Option<&'static str> {
    match content_type.to_ascii_lowercase().as_str() {
        "image/png" => Some("png"),
        "image/jpeg" => Some("jpg"),
        "image/gif" => Some("gif"),
        "image/bmp" => Some("bmp"),
        _ => None,
    }
}

fn read_part<R: Read + std::io::Seek>(
    archive: &mut ImportArchive<R>,
    name: &'static str,
) -> Result<Option<String>, DocxError> {
    let Some(buf) = archive.read_xml_part(name)? else {
        return Ok(None);
    };
    String::from_utf8(buf)
        .map(Some)
        .map_err(|_| DocxError::NotUtf8(name))
}

fn read_part_bytes<R: Read + std::io::Seek>(
    archive: &mut ImportArchive<R>,
    name: &str,
) -> Result<Option<Vec<u8>>, DocxError> {
    archive.read_part(name)
}

#[cfg(test)]
mod signature_export_tests {
    use super::*;
    use oo_schema::{BlockExtension, BlockPresentation, DocumentPageSemantics};

    #[test]
    fn exports_signature_control_and_shape_extensions_to_docx_with_embedded_signature_png() {
        let document = DocumentModel {
            root: vec!["sig-1".into(), "ctrl-1".into(), "shape-1".into()],
            blocks: vec![
                DocumentBlock {
                    id: "sig-1".into(),
                    kind: DocumentBlockKind::Extension {
                        type_id: "oo.signature".into(),
                    },
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec![],
                    data: BlockData::Extension(BlockExtension {
                        type_id: "oo.signature".into(),
                        raw: serde_json::json!({
                            "signer": "张明",
                            "signedAt": "2026-12-11",
                            "viewBox": [480, 140],
                            "inkColor": "#111827",
                            "strokeWidth": 2.6,
                            "strokes": ["M 40 80 Q 120 20 220 90 L 320 64"]
                        }),
                    }),
                },
                DocumentBlock {
                    id: "ctrl-1".into(),
                    kind: DocumentBlockKind::Extension {
                        type_id: "oo.control".into(),
                    },
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec![],
                    data: BlockData::Extension(BlockExtension {
                        type_id: "oo.control".into(),
                        raw: serde_json::json!({
                            "controlKind": "status",
                            "label": "当前状态",
                            "value": "已完成"
                        }),
                    }),
                },
                DocumentBlock {
                    id: "shape-1".into(),
                    kind: DocumentBlockKind::Extension {
                        type_id: "oo.shape".into(),
                    },
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec![],
                    data: BlockData::Extension(BlockExtension {
                        type_id: "oo.shape".into(),
                        raw: serde_json::json!({
                            "shapeKind": "flow",
                            "label": "方案评审"
                        }),
                    }),
                },
            ],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: Default::default(),
        };

        let exported = write_docx_with_report(&document, &[]).expect("docx export succeeds");
        let mut archive = zip::ZipArchive::new(Cursor::new(exported.bytes)).expect("valid zip");
        let mut doc_xml = String::new();
        archive
            .by_name("word/document.xml")
            .unwrap()
            .read_to_string(&mut doc_xml)
            .unwrap();
        assert!(doc_xml.contains("电子签名 · 签署人：张明 · 签署日期：2026-12-11"));
        assert!(doc_xml.contains("<w:drawing>"));
        assert!(doc_xml.contains("【当前状态】已完成"));
        assert!(doc_xml.contains("<wps:wsp "));
        assert!(doc_xml.contains("<a:custGeom>"));
        assert!(doc_xml.contains(">方案评审</w:t>"));
        assert!(!doc_xml.contains("〔图形："));

        let mut png_bytes = Vec::new();
        archive
            .by_name("word/media/signature-1.png")
            .expect("signature PNG embedded")
            .read_to_end(&mut png_bytes)
            .unwrap();
        assert!(png_bytes.starts_with(b"\x89PNG\r\n\x1a\n"));

        let mut content_types = String::new();
        archive
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_string(&mut content_types)
            .unwrap();
        assert!(content_types.contains("Extension=\"png\""));
    }
}
