//! 解析 `word/document.xml`：段落、run、页面设置。

use std::collections::HashMap;

use oo_schema::{
    BlockAlignment, BlockData, BlockExtension, BlockPresentation, DocumentBlock, DocumentBlockKind,
    DocumentModel, DocumentPageNumbering, DocumentSection, ImageBlock, InlineLink, InlineRun,
    InlineStyle, ListPresentation, PageNumberFormat, PageSetup, ParagraphStyleRef, RichText,
};
use quick_xml::events::Event;
use quick_xml::Reader;

use crate::numbering::{NumberingCounters, NumberingKind, NumberingTable};
use crate::props::{twips_to_pt, ParaProps, TextProps, PT_PER_INDENT_LEVEL};
use crate::shapes::{read_drawing, Drawing};
use crate::styles::StyleSheet;
use crate::xml::{
    attr, attr_f32, end_local_name, local_name, read_body_props, read_text_props, skip_subtree,
};
use crate::DocxError;

/// 导入时被压平或降级的结构计数。
///
/// 这些都是「已知但尚未建模」的内容：文字会保留，但结构语义只能降级表达。计数交给
/// [`crate::collect_docx_import_losses`] 汇总进损失报告，让调用方明确知道发生了什么，
/// 而不是静默丢失。
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ImportLossCounters {
    /// 展开到外层可编辑网格的嵌套表格数。
    pub flattened_tables: usize,
    /// 含 `w:numPr` 但未保留编号语义的段落数。
    pub dropped_list_numbering: usize,
    /// 指向外部目标（`r:id` 或 `w:anchor`）但目标未被捕获的超链接数。
    pub dropped_hyperlink_targets: usize,
    /// Foreign Word fields retain their cached text; unsupported field semantics are reported.
    pub flattened_fields: usize,
    pub dropped_phonetics: usize,
}

#[cfg(test)]
pub fn parse_document(
    xml: &str,
    sheet: &StyleSheet,
    doc_id: impl Into<String>,
    media_relations: &HashMap<String, String>,
) -> Result<(DocumentModel, ImportLossCounters), DocxError> {
    parse_document_with_links(
        xml,
        sheet,
        &NumberingTable::default(),
        doc_id,
        media_relations,
        &HashMap::new(),
        false,
    )
    .map(|(model, losses, _)| (model, losses))
}

pub fn parse_document_with_links(
    xml: &str,
    sheet: &StyleSheet,
    numbering: &NumberingTable,
    doc_id: impl Into<String>,
    media_relations: &HashMap<String, String>,
    hyperlinks: &HashMap<String, String>,
    has_reference_metadata: bool,
) -> Result<
    (
        DocumentModel,
        ImportLossCounters,
        Vec<crate::header_footer::Refs>,
    ),
    DocxError,
> {
    let mut bands = Vec::new();
    let mut last_band = crate::header_footer::Refs::default();
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);

    // ArtifactEnvelope 单独持有 artifactId；DocumentModel 只负责 block 树和页面设置。
    let _ = doc_id.into();
    let mut doc = DocumentModel::default();
    let mut losses = ImportLossCounters::default();
    let mut counters = NumberingCounters::default();
    let mut paragraph_seq = 0usize;
    let mut section_start = 0;
    let mut final_break = None;
    let mut break_before = false;
    let mut page_numbering = None;
    let mut columns = oo_schema::PageColumns::Single;
    let mut shading = String::from("#FFFFFF");

    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                b"tbl" => {
                    let mut table = crate::tables::read_table(
                        &mut reader,
                        &mut crate::tables::TableContext {
                            media_relations,
                            sheet,
                            numbering,
                            counters: &mut counters,
                            seq: &mut paragraph_seq,
                            losses: &mut losses,
                            links: hyperlinks,
                            metadata: has_reference_metadata,
                        },
                    )?;
                    table.presentation.page_break_before |= std::mem::take(&mut break_before);
                    doc.root.push(table.id.clone());
                    doc.blocks.push(table);
                }
                b"sdt" => {
                    let first = doc.blocks.len();
                    read_body_sdt(
                        &mut reader,
                        sheet,
                        numbering,
                        &mut counters,
                        &mut doc,
                        &mut paragraph_seq,
                        &mut losses,
                        media_relations,
                        hyperlinks,
                        has_reference_metadata,
                    )?;
                    if let Some(block) = doc.blocks.get_mut(first) {
                        block.presentation.page_break_before |= std::mem::take(&mut break_before);
                    }
                }
                b"background" => {
                    shading = crate::appearance::background(attr(&e, "color"));
                    skip_subtree(&mut reader, &e)?;
                }
                b"document" | b"body" | b"tr" | b"tc" => {}
                b"p" => {
                    paragraph_seq += 1;
                    let (para, drawings, _, boundary, breaks) = read_paragraph(
                        &mut reader,
                        sheet,
                        numbering,
                        &mut counters,
                        paragraph_seq,
                        &mut losses,
                        hyperlinks,
                        has_reference_metadata,
                        false,
                    )?;
                    if !boundary.as_ref().is_some_and(|b| b.carrier) {
                        let mut pieces =
                            split_page_breaks(para, breaks, &mut break_before).into_iter();
                        if let Some(first) = pieces.next() {
                            append_paragraph(
                                &mut doc,
                                first,
                                paragraph_seq,
                                drawings,
                                media_relations,
                            )?;
                        }
                        for piece in pieces {
                            doc.root.push(piece.id.clone());
                            doc.blocks.push(piece);
                        }
                    }
                    if let Some(section) = boundary {
                        if let Some(first) = doc.root.get(section_start) {
                            bands.push(section.band);
                            doc.page_semantics.sections.push(DocumentSection {
                                break_type: section.break_type,
                                columns: Some(section.columns),
                                id: format!("section-{}", doc.page_semantics.sections.len() + 1),
                                start_block_id: first.clone(),
                                page_setup: section.page_setup,
                                header: None,
                                footer: None,
                                page_numbering: section.numbering,
                            });
                            section_start = doc.root.len();
                        }
                    }
                }
                b"sectPr" => {
                    let section = read_section_properties(&mut reader)?;
                    last_band = section.band;
                    doc.page_setup = section.page_setup;
                    page_numbering = section.numbering;
                    columns = section.columns;
                    final_break = section.break_type;
                }
                _ => skip_subtree(&mut reader, &e)?,
            },
            Event::Empty(e) if local_name(&e) == b"background" => {
                shading = crate::appearance::background(attr(&e, "color"));
            }
            // 空段落 <w:p/> 也要占一行。
            Event::Empty(e) if local_name(&e) == b"p" => {
                paragraph_seq += 1;
                let mut para = new_paragraph(
                    paragraph_seq,
                    DocumentBlockKind::Paragraph,
                    String::new(),
                    Vec::new(),
                    &ParaProps::default().merge(&sheet.default_para),
                    None,
                    12.0,
                    false,
                );
                para.presentation.page_break_before |= std::mem::take(&mut break_before);
                doc.root.push(para.id.clone());
                doc.blocks.push(para);
            }
            Event::Eof => break,
            _ => {}
        }
    }

    // Picture-only documents need one place to continue typing. Without
    // this row the last picture would also be an undeletable sole root.
    // Keep exactly one editable tail across repeated Word round trips.
    if !doc.blocks.is_empty()
        && doc
            .blocks
            .iter()
            .all(|b| matches!(b.kind, DocumentBlockKind::Image))
    {
        let tail = new_paragraph(
            paragraph_seq + 1,
            DocumentBlockKind::Paragraph,
            String::new(),
            Vec::new(),
            &ParaProps::default(),
            None,
            12.0,
            false,
        );
        doc.root.push(tail.id.clone());
        doc.blocks.push(tail);
    }

    if columns != oo_schema::PageColumns::Single || shading != "#FFFFFF" {
        doc.page_semantics.appearance = Some(oo_schema::DocumentPageAppearance {
            columns,
            shading,
            watermark: None,
        });
    }
    if let Some(start_block_id) = doc.root.get(section_start).cloned() {
        if section_start > 0 || doc.page_setup.is_some() || page_numbering.is_some() {
            bands.push(last_band);
            doc.page_semantics.sections.push(DocumentSection {
                break_type: final_break,
                columns: None,
                id: format!("section-{}", doc.page_semantics.sections.len() + 1),
                start_block_id,
                page_setup: doc.page_setup.clone(),
                header: None,
                footer: None,
                page_numbering,
            });
        }
    }
    // The final section supplies the document default. Retain distinct layouts.
    for section in &mut doc.page_semantics.sections {
        if section.columns == Some(columns) {
            section.columns = None;
        }
    }
    Ok((doc, losses, bands))
}

/// 读取顶层 `<w:sdt>`（Structured Document Tag）：
/// - 若为 Word 目录控件（`Table of Contents`），导入为 canonical `oo.toc` 动态目录块，
///   避免把 Word 里过期页码的静态目录文本当作普通段落；
/// - 其余内容控件则展开其 `<w:sdtContent>`，保留内部的段落与表格。
#[allow(clippy::too_many_arguments)]
fn read_body_sdt(
    reader: &mut Reader<&[u8]>,
    sheet: &StyleSheet,
    numbering: &NumberingTable,
    counters: &mut NumberingCounters,
    doc: &mut DocumentModel,
    paragraph_seq: &mut usize,
    losses: &mut ImportLossCounters,
    media_relations: &HashMap<String, String>,
    hyperlinks: &HashMap<String, String>,
    has_reference_metadata: bool,
) -> Result<(), DocxError> {
    let mut is_toc = false;
    let mut tag = None;
    let mut in_sdt_pr = false;
    let mut in_sdt_content = false;

    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) if in_sdt_pr && local_name(&e) == b"tag" => {
                tag = attr(&e, "val")
            }
            Event::Start(e) => match local_name(&e).as_slice() {
                b"sdtPr" => in_sdt_pr = true,
                b"docPartGallery" if in_sdt_pr => {
                    is_toc |= crate::toc::gallery(&e);
                    skip_subtree(reader, &e)?;
                }
                b"docPartObj" if in_sdt_pr => {}
                b"sdtContent" => {
                    if is_toc {
                        let (raw, _) = crate::toc::read(reader, tag.as_deref())?;
                        *paragraph_seq += 1;
                        let toc_id = format!("toc-{}", *paragraph_seq);
                        doc.root.push(toc_id.clone());
                        doc.blocks.push(DocumentBlock {
                            id: toc_id,
                            kind: DocumentBlockKind::Extension {
                                type_id: "oo.toc".into(),
                            },
                            presentation: BlockPresentation::default(),
                            content: None,
                            children: Vec::new(),
                            data: BlockData::Extension(BlockExtension {
                                type_id: "oo.toc".into(),
                                raw,
                            }),
                        });
                    } else {
                        in_sdt_content = true;
                    }
                }
                b"p" if in_sdt_content => {
                    *paragraph_seq += 1;
                    let (para, drawings, _, _, _) = read_paragraph(
                        reader,
                        sheet,
                        numbering,
                        counters,
                        *paragraph_seq,
                        losses,
                        hyperlinks,
                        has_reference_metadata,
                        false,
                    )?;
                    append_paragraph(doc, para, *paragraph_seq, drawings, media_relations)?;
                }
                b"tbl" if in_sdt_content => {
                    let table = crate::tables::read_table(
                        reader,
                        &mut crate::tables::TableContext {
                            media_relations,
                            sheet,
                            numbering,
                            counters,
                            seq: paragraph_seq,
                            losses,
                            links: hyperlinks,
                            metadata: has_reference_metadata,
                        },
                    )?;
                    doc.root.push(table.id.clone());
                    doc.blocks.push(table);
                }
                b"sdt" if in_sdt_content => {
                    read_body_sdt(
                        reader,
                        sheet,
                        numbering,
                        counters,
                        doc,
                        paragraph_seq,
                        losses,
                        media_relations,
                        hyperlinks,
                        has_reference_metadata,
                    )?;
                }
                _ => skip_subtree(reader, &e)?,
            },
            Event::Empty(e) if in_sdt_pr && crate::toc::gallery(&e) => is_toc = true,
            Event::End(e) => match end_local_name(&e).as_slice() {
                b"sdtPr" => in_sdt_pr = false,
                b"sdtContent" => in_sdt_content = false,
                b"sdt" => break,
                _ => {}
            },
            Event::Eof => return Err(DocxError::UnexpectedEof("w:sdt")),
            _ => {}
        }
    }
    Ok(())
}

type ParsedParagraph = (
    DocumentBlock,
    Vec<Drawing>,
    InlineStyle,
    Option<SectionProperties>,
    Vec<usize>,
);

/// 读取一个 `w:p`，直到它的结束标签。
#[allow(clippy::too_many_arguments)]
pub(crate) fn read_paragraph(
    reader: &mut Reader<&[u8]>,
    sheet: &StyleSheet,
    numbering: &NumberingTable,
    counters: &mut NumberingCounters,
    seq: usize,
    losses: &mut ImportLossCounters,
    hyperlinks: &HashMap<String, String>,
    has_reference_metadata: bool,
    in_cell: bool,
) -> Result<ParsedParagraph, DocxError> {
    let mut boundary = None;
    let mut breaks = Vec::new();
    let mut direct_para = ParaProps::default();
    // ECMA-376 §17.3.1.29：w:pPr/w:rPr 只作用于段落标记自身（空段落/空单元格默认样式），
    // 不能污染正文 w:r 里的文字（否则像表格里遗留在段落标记上的黄色高亮会染黄整行文字）。
    let mut mark_text = TextProps::default();
    let mut text = String::new();
    let mut runs: Vec<InlineRun> = Vec::new();
    let mut drawings = Vec::new();
    let mut link: Option<InlineLink> = None;
    let mut generated: Option<String> = None;
    let mut empty_style = None;
    let mut has_toc_bookmark = false;
    let mut enclosed = None;

    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                _ if generated.is_some() => skip_subtree(reader, &e)?,
                b"pPr" => {
                    let (para, mark) = read_body_props(reader, &mut boundary)?;
                    direct_para = direct_para.merge(&para);
                    mark_text = mark_text.merge(&mark);
                }
                b"r" => {
                    let base_text = if direct_para
                        .style_id
                        .as_deref()
                        .and_then(oo_document::quick_styles::QuickStyle::find)
                        .is_some()
                    {
                        None
                    } else {
                        Some(resolve_run_base_text(sheet, &direct_para))
                    };
                    let before = text.len();
                    let style = read_run(
                        reader,
                        sheet,
                        crate::enclosure::Hint::read(&e, enclosed.take()),
                        base_text.as_ref(),
                        link.as_ref(),
                        RunOutput {
                            in_cell,
                            text: &mut text,
                            runs: &mut runs,
                            drawings: &mut drawings,
                            breaks: &mut breaks,
                            losses,
                        },
                    )?;
                    if before == text.len() {
                        empty_style = Some(style);
                    }
                }
                b"bookmarkStart" => {
                    if let Some(name) = attr(&e, "name") {
                        if is_toc_bookmark(&name) {
                            has_toc_bookmark = true;
                        }
                        if has_reference_metadata && name.starts_with("oo_g_") {
                            generated = attr(&e, "id");
                        }
                    }
                    skip_subtree(reader, &e)?;
                }
                // 超链接、书签等容器：不跳过子树，让内部的 w:r 照常被处理。
                b"hyperlink" => {
                    link = attr(&e, "anchor")
                        .map(|target_id| InlineLink::Reference {
                            target_id: format!("docx-anchor:{target_id}"),
                        })
                        .or_else(|| {
                            attr(&e, "id")
                                .and_then(|id| hyperlinks.get(&id).cloned())
                                .map(|url| InlineLink::External { url })
                        });
                    if link.is_none() && (attr(&e, "id").is_some() || attr(&e, "anchor").is_some())
                    {
                        losses.dropped_hyperlink_targets += 1;
                    }
                }
                b"fldSimple" => {
                    enclosed = crate::enclosure::field(&e);
                    if enclosed.is_none() {
                        losses.flattened_fields += 1;
                    }
                }
                b"smartTag" | b"sdtContent" | b"sdt" => {}
                _ => skip_subtree(reader, &e)?,
            },
            Event::Empty(e) if local_name(&e) == b"bookmarkStart" => {
                if let Some(name) = attr(&e, "name") {
                    if is_toc_bookmark(&name) {
                        has_toc_bookmark = true;
                    }
                    if has_reference_metadata && name.starts_with("oo_g_") {
                        generated = attr(&e, "id");
                    }
                }
            }
            Event::Empty(e) if local_name(&e) == b"bookmarkEnd" && attr(&e, "id") == generated => {
                generated = None
            }
            Event::End(e) if end_local_name(&e) == b"fldSimple" => enclosed = None,
            Event::End(e) if end_local_name(&e) == b"hyperlink" => link = None,
            Event::End(e) if end_local_name(&e) == b"p" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:p")),
            _ => {}
        }
    }

    // Direct outline levels affect the TOC but never imply a visual heading
    // style. In particular, keep list numbering editable on body paragraphs.
    let direct_outline = direct_para.outline_lvl.take().and_then(|n| match n {
        0..=8 => Some(n + 1),
        9 => Some(0),
        _ => None,
    });
    let style = resolve_para_props(sheet, &direct_para);
    let run_base = resolve_run_base_text(sheet, &direct_para);
    let font_size_pt = run_base.font_size.unwrap_or(12.0).max(6.0);

    // 解析列表编号定义（numbering.xml）。
    let active_num_id = style.num_id.as_deref().filter(|id| *id != "0");
    let ilvl = style.list_level.unwrap_or(0);
    let resolved_num = active_num_id.and_then(|id| numbering.resolve(id, ilvl));
    if active_num_id.is_some() && resolved_num.is_none() {
        // 段落引用了编号定义，但文档未提供对应的 numbering.xml 条目。
        losses.dropped_list_numbering += 1;
    } else if active_num_id.is_none() && style.list_level.is_some() {
        losses.dropped_list_numbering += 1;
    }

    let has_active_outline_num =
        resolved_num.is_some_and(|resolved| resolved.level.kind() == NumberingKind::Ordered);

    // 仅对非空段落应用大纲标题类型，避免空白占位段落污染文档目录。
    let heading_level = if text.trim().is_empty() {
        None
    } else {
        sheet.heading_level(
            direct_para.style_id.as_deref(),
            style.outline_lvl,
            has_toc_bookmark,
            has_active_outline_num,
        )
    };

    let (kind, mut list, is_numbered_heading) = if let Some(level) = heading_level {
        let mut numbered_heading = false;
        if let (Some(num_id), Some(resolved)) = (active_num_id, resolved_num) {
            if resolved.level.kind() == NumberingKind::Ordered {
                if let Some(prefix) = counters.next_label(numbering, num_id, ilvl) {
                    numbered_heading = true;
                    let len = text.len();
                    prepend_heading_number(&mut text, &mut runs, &prefix, &run_base);
                    for pos in &mut breaks {
                        *pos += text.len() - len;
                    }
                }
            }
        }
        (DocumentBlockKind::Heading { level }, None, numbered_heading)
    } else {
        let list = active_num_id
            .and_then(|id| crate::list_styles::import(numbering, id, ilvl))
            .or_else(|| {
                resolved_num.and_then(|resolved| {
                    resolved
                        .level
                        .kind()
                        .list_kind()
                        .map(|kind| ListPresentation {
                            continue_previous: false,
                            levels: None,
                            marker: crate::list_styles::marker(resolved.level, ilvl),
                            kind,
                            level: ilvl.min(20),
                        })
                })
            });
        (DocumentBlockKind::Paragraph, list, false)
    };

    if counters.continues_list(active_num_id.filter(|_| list.is_some())) {
        if let Some(list) = &mut list {
            list.continue_previous = list.kind == oo_schema::ListKind::Ordered;
        }
    }

    for drawing in &mut drawings {
        drawing.resolve_links(hyperlinks);
    }
    // Recover exact object placement before paragraph indents are quantized.
    if let [drawing] = drawings.as_mut_slice() {
        let x = direct_para
            .indent_left
            .map(|v| v.to_pt(font_size_pt))
            .unwrap_or_default();
        let y = direct_para.space_before.unwrap_or_default();
        match drawing {
            Drawing::Shape(shape) => shape.position(x, y),
            Drawing::Group(group) => group.position(x, y),
            Drawing::Image { placement, .. } if text.is_empty() && placement.is_none() => {
                let px = |pt: f32| {
                    if pt.is_finite() {
                        (pt * 4. / 3.).clamp(-8192., 8192.)
                    } else {
                        0.
                    }
                };
                *placement = Some(oo_schema::ImagePlacement {
                    wrap_side: None,
                    offset_x: px(x),
                    offset_y: px(y).max(0.),
                });
            }
            Drawing::Image { .. } => {}
        }
    }
    let default = empty_style
        .unwrap_or_else(|| text_style(&resolve_base_text(sheet, &direct_para, &mark_text)));
    if let Some(section) = &mut boundary {
        section.carrier = direct_para.style_id.as_deref() == Some("AgentBuffSectionBoundary")
            && text.is_empty()
            && drawings.is_empty();
    }
    let mut paragraph = new_paragraph(
        seq,
        kind,
        text,
        runs,
        &style,
        list,
        font_size_pt,
        is_numbered_heading,
    );
    paragraph.presentation.outline_level = direct_outline;
    Ok((paragraph, drawings, default, boundary, breaks))
}

// Word can place a page break inside a run. Convert it at the import
// boundary, without treating ordinary soft returns or rendered page hints
// as hard page breaks. Byte offsets index XML text, run offsets count scalars.
fn split_page_breaks(
    mut para: DocumentBlock,
    breaks: Vec<usize>,
    pending: &mut bool,
) -> Vec<DocumentBlock> {
    para.presentation.page_break_before |= std::mem::take(pending);
    if breaks.is_empty() {
        return vec![para];
    }
    let Some(content) = para.content.take() else {
        return vec![para];
    };
    let mut pieces = Vec::new();
    let mut start = 0;
    let mut offset = 0;
    let mut run_idx = 0;
    for end in breaks.into_iter().chain([content.text.len()]) {
        let text = &content.text[start..end];
        let limit = offset + text.chars().count();
        if end == content.text.len() && text.is_empty() && !pieces.is_empty() {
            *pending = true;
            break;
        }
        if !text.is_empty() || start != 0 {
            let mut runs = Vec::new();
            while let Some(run) = content.runs.get(run_idx) {
                if run.start >= limit {
                    break;
                }
                if run.end > offset {
                    runs.push(InlineRun {
                        start: run.start.saturating_sub(offset),
                        end: run.end.min(limit) - offset,
                        style: run.style.clone(),
                    });
                }
                if run.end > limit {
                    break;
                }
                run_idx += 1;
            }
            let mut piece = para.clone();
            if !pieces.is_empty() {
                piece.id = format!("{}-part-{}", para.id, pieces.len() + 1);
                piece.kind = DocumentBlockKind::Paragraph;
                piece.presentation.list = None;
                piece.presentation.first_line_indent = 0.0;
            }
            piece.presentation.page_break_before |= start != 0;
            piece.content = Some(RichText {
                text: text.to_owned(),
                runs,
            });
            pieces.push(piece);
        }
        offset = limit + 1;
        start = end + 1;
    }
    pieces
}

fn is_toc_bookmark(name: &str) -> bool {
    name.starts_with("__RefHeading___Toc") || name.starts_with("_Toc")
}

/// 为带自动多级编号的标题补齐可见编号前缀（如 `1. `、`4.1. `），与原文档目录完全对齐。
fn prepend_heading_number(
    text: &mut String,
    runs: &mut Vec<InlineRun>,
    prefix: &str,
    run_base: &TextProps,
) {
    let trimmed = text.trim_start();
    if trimmed.starts_with(prefix) {
        return;
    }
    let full_prefix = format!("{prefix} ");
    let delta = full_prefix.chars().count();
    let prefix_style = runs
        .first()
        .map(|run| run.style.clone())
        .unwrap_or_else(|| text_style(run_base));
    text.insert_str(0, &full_prefix);
    for run in runs.iter_mut() {
        run.start += delta;
        run.end += delta;
    }
    if let Some(first) = runs.first_mut() {
        if first.start == delta && first.style == prefix_style {
            first.start = 0;
            return;
        }
    }
    runs.insert(
        0,
        InlineRun {
            start: 0,
            end: delta,
            style: prefix_style,
        },
    );
}

fn append_paragraph(
    doc: &mut DocumentModel,
    mut para: DocumentBlock,
    paragraph_seq: usize,
    mut drawings: Vec<Drawing>,
    media_relations: &HashMap<String, String>,
) -> Result<(), DocxError> {
    let align = para.presentation.align;
    if para
        .content
        .as_ref()
        .is_none_or(|text| text.text.is_empty())
        && matches!(drawings.as_slice(), [Drawing::Group(_)])
    {
        if let Some(Drawing::Group(group)) = drawings.pop() {
            group.insert(doc, &para.id);
            return Ok(());
        }
    }
    // A standalone shape occupies its carrier paragraph, so no extra blank
    // line appears on each round trip. Keep real text for mixed paragraphs.
    if para
        .content
        .as_ref()
        .is_none_or(|text| text.text.is_empty())
        && matches!(drawings.as_slice(), [Drawing::Shape(_)])
    {
        if let Some(Drawing::Shape(shape)) = drawings.pop() {
            para = shape.block(para.id, &align);
        }
    }
    // In Word the anchor can share a paragraph with the text that flows
    // beside it. Put those objects before the text, preserving drawing IDs
    // and the existing order for inline shapes and pictures.
    let (anchors, inline): (Vec<_>, Vec<_>) = drawings
        .into_iter()
        .enumerate()
        .partition(|(_, drawing)| matches!(drawing,Drawing::Shape(s) if s.wraps_paragraph()));
    for (index, drawing) in anchors {
        if let Drawing::Shape(shape) = drawing {
            let block = shape.block(format!("shape-{paragraph_seq}-{index}"), &align);
            doc.root.push(block.id.clone());
            doc.blocks.push(block);
        }
    }
    // A standalone picture already has a block. Recreating its Word carrier as
    // a blank paragraph would add one empty line on every export/import.
    let picture_only = matches!(para.kind, DocumentBlockKind::Paragraph)
        && para.presentation.list.is_none()
        && para
            .content
            .as_ref()
            .is_some_and(|text| text.text.is_empty())
        && matches!(inline.as_slice(), [(_, Drawing::Image { .. })]);
    let page_break_before = picture_only && para.presentation.page_break_before;
    let mut before_text = doc.root.len();
    let mut before_text_block = doc.blocks.len();
    if !picture_only {
        doc.root.push(para.id.clone());
        doc.blocks.push(para);
    }
    for (image_index, drawing) in inline {
        let (relation_id, alt, width, height, placement) = match drawing {
            Drawing::Image {
                relation,
                alt,
                width,
                height,
                placement,
            } => (relation, alt, width, height, placement),
            Drawing::Group(group) => {
                group.insert(doc, &format!("shape-{paragraph_seq}-{image_index}"));
                continue;
            }
            Drawing::Shape(shape) => {
                let block = shape.block(format!("shape-{paragraph_seq}-{image_index}"), &align);
                doc.root.push(block.id.clone());
                doc.blocks.push(block);
                continue;
            }
        };
        let asset_id = media_relations
            .get(&relation_id)
            .ok_or_else(|| DocxError::InvalidRelationship(relation_id.clone()))?;
        let beside_text =
            !picture_only && placement.as_ref().is_some_and(|p| p.wrap_side.is_some());
        let image = DocumentBlock {
            id: format!("image-{paragraph_seq}-{image_index}"),
            kind: DocumentBlockKind::Image,
            presentation: BlockPresentation {
                page_break_before,
                ..Default::default()
            },
            content: None,
            children: Vec::new(),
            data: BlockData::Image(ImageBlock {
                asset_id: asset_id.clone(),
                alt: alt.chars().take(2048).collect(),
                original_asset_id: None,
                transform: Default::default(),
                size: oo_schema::ImageSize {
                    width: width.filter(|v| *v >= 24.),
                    height: height.filter(|v| *v >= 24.),
                    ..Default::default()
                },
                placement: placement.unwrap_or_default(),
                caption: String::new(),
            }),
        };
        if beside_text {
            doc.root.insert(before_text, image.id.clone());
            doc.blocks.insert(before_text_block, image);
            before_text += 1;
            before_text_block += 1;
        } else {
            doc.root.push(image.id.clone());
            doc.blocks.push(image);
        }
    }
    Ok(())
}

/// 段落样式的三层合并：文档默认 → 具名样式 → 直接格式。
fn resolve_para_props(sheet: &StyleSheet, direct: &ParaProps) -> ParaProps {
    let mut merged = sheet.default_para.clone();
    if let Some(style_id) = &direct.style_id {
        // The renderer applies our own paragraph style. Flattening it here
        // would double its indent and make resetting to Normal ineffective.
        if oo_document::quick_styles::QuickStyle::find(style_id).is_some() {
            return merged.merge(direct);
        }
        let (named_para, _) = sheet.resolve_named(style_id);
        merged = merged.merge(&named_para);
    }
    merged.merge(direct)
}

/// run 样式的基线：文档默认 → 具名段落样式里的字符格式。
/// 按 ECMA-376 §17.3.1.29，正文 `w:r` 不继承段落标记 `w:pPr/w:rPr`。
fn resolve_run_base_text(sheet: &StyleSheet, direct: &ParaProps) -> TextProps {
    let mut merged = sheet.default_text.clone();
    if let Some(style_id) = &direct.style_id {
        if oo_document::quick_styles::QuickStyle::find(style_id).is_some() {
            return TextProps::default();
        }
        let (_, named_text) = sheet.resolve_named(style_id);
        merged = merged.merge(&named_text);
    }
    merged
}

/// 空段落 / 空单元格默认输入样式的基线：文档默认 → 具名段落样式 → 段落标记 `w:pPr/w:rPr`。
fn resolve_base_text(sheet: &StyleSheet, direct: &ParaProps, mark: &TextProps) -> TextProps {
    sheet.resolve_run(&resolve_run_base_text(sheet, direct), mark)
}

fn read_word_text(reader: &mut Reader<&[u8]>, text: &mut String) -> Result<(), DocxError> {
    // w:t 的内容可能被 CDATA 或实体分段，这里逐段拼接。
    loop {
        match reader.read_event()? {
            t @ (Event::Text(_) | Event::GeneralRef(_)) => text.push_str(&oo_xml::text(&t)?),
            Event::CData(c) => text.push_str(&String::from_utf8_lossy(&c.into_inner())),
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:t")),
            _ => {}
        }
    }

    Ok(())
}

struct RubySpan {
    from: usize,
    to: usize,
    readings: Vec<String>,
    props: Option<TextProps>,
}

// Read ruby as one unit. Annotation runs must never become paragraph text or
// prematurely close the outer run. Only the ruby base contributes offsets.
fn read_ruby(
    reader: &mut Reader<&[u8]>,
    text: &mut String,
    losses: &mut ImportLossCounters,
) -> Result<RubySpan, DocxError> {
    let from = text.len();
    let mut annotation = String::new();
    let mut base = false;
    let mut rt = false;
    let mut props = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                b"rt" => rt = true,
                b"rubyBase" => base = true,
                b"r" | b"hyperlink" => {}
                b"rPr" if base => props = Some(read_text_props(reader)?),
                b"t" if base => read_word_text(reader, text)?,
                b"t" if rt => read_word_text(reader, &mut annotation)?,
                _ => skip_subtree(reader, &e)?,
            },
            Event::End(e) => match end_local_name(&e).as_slice() {
                b"ruby" => break,
                b"rt" => rt = false,
                b"rubyBase" => base = false,
                _ => {}
            },
            Event::Eof => return Err(DocxError::UnexpectedEof("w:ruby")),
            _ => {}
        }
    }
    let mut readings: Vec<_> = annotation.split_whitespace().map(str::to_owned).collect();
    if readings.len() != text[from..].chars().count()
        || readings.iter().any(|s| !oo_schema::valid_phonetic(s))
    {
        readings.clear();
        losses.dropped_phonetics += 1;
    }
    Ok(RubySpan {
        from,
        to: text.len(),
        readings,
        props,
    })
}

struct RunOutput<'a> {
    text: &'a mut String,
    runs: &'a mut Vec<InlineRun>,
    drawings: &'a mut Vec<Drawing>,
    in_cell: bool,
    breaks: &'a mut Vec<usize>,
    losses: &'a mut ImportLossCounters,
}

/// 读取一个 `w:r`，把文字追加进段落，并登记对应的样式区间。
fn read_run(
    reader: &mut Reader<&[u8]>,
    sheet: &StyleSheet,
    enclosure: Option<crate::enclosure::Hint>,
    base: Option<&TextProps>,
    link: Option<&InlineLink>,
    output: RunOutput<'_>,
) -> Result<InlineStyle, DocxError> {
    let RunOutput {
        text,
        runs,
        drawings,
        in_cell,
        breaks,
        losses,
    } = output;
    let mut props = base.cloned().unwrap_or_default();
    let start = text.chars().count();
    let byte_start = text.len();
    let mut rubies = Vec::new();

    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                b"rPr" => {
                    let direct = read_text_props(reader)?;
                    props = sheet.resolve_run(base.unwrap_or(&TextProps::default()), &direct);
                }
                b"t" => read_word_text(reader, text)?,
                b"ruby" => rubies.push(read_ruby(reader, text, losses)?),
                b"drawing" => {
                    drawings.push(read_drawing(reader)?);
                    if in_cell {
                        text.push('\u{fffc}');
                    }
                }
                b"br" => {
                    if attr(&e, "type").as_deref() == Some("page") {
                        breaks.push(text.len());
                    }
                    text.push('\n');
                    skip_subtree(reader, &e)?;
                }
                b"pict" => crate::shapes::read_vml(reader, drawings)?,
                b"AlternateContent" => {
                    let previous = drawings.len();
                    crate::shapes::read_alternate(reader, drawings)?;
                    if in_cell {
                        for _ in previous..drawings.len() {
                            text.push('\u{fffc}');
                        }
                    }
                }
                _ => skip_subtree(reader, &e)?,
            },
            Event::Empty(e) => match local_name(&e).as_slice() {
                b"fldChar" if attr(&e, "fldCharType").as_deref() == Some("begin") => {
                    losses.flattened_fields += 1
                }
                // 软换行：段落内的强制断行，排版引擎按 '\n' 处理。
                b"br" => {
                    if attr(&e, "type").as_deref() == Some("page") {
                        breaks.push(text.len());
                    }
                    text.push('\n');
                }
                b"tab" => text.push('\t'),
                b"noBreakHyphen" => text.push('-'),
                _ => {}
            },
            Event::End(e) if end_local_name(&e) == b"r" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:r")),
            _ => {}
        }
    }

    let mut style = text_style(&props);
    if let Some(mut hint) =
        enclosure.filter(|_| rubies.is_empty() && breaks.last().is_none_or(|p| *p < byte_start))
    {
        let reading = hint.reading.take();
        style.enclosure = hint.apply(text, byte_start);
        if style.enclosure.is_some() {
            style.phonetic = reading;
        }
    }
    if base.is_none() {
        // Leave unspecified defaults inherited from the named style, so
        // switching back to Normal never leaves a frozen font on each run.
        if props.font_family.is_none() && props.western_font_family.is_none() {
            style.font_family = None;
        }
        if props.font_size.is_none() {
            style.font_size = None;
        }
        if props.color.is_none() {
            style.color = None;
        }
    }
    style.link = link.cloned();
    if !rubies.is_empty() {
        let mut byte = byte_start;
        let mut offset = start;
        for span in rubies {
            let end = offset + text[byte..span.from].chars().count();
            if offset < end {
                push_run(
                    runs,
                    InlineRun {
                        start: offset,
                        end,
                        style: style.clone(),
                    },
                );
            }
            offset = end;
            let mut glyph = style.clone();
            if let Some(direct) = span.props {
                let merged = sheet.resolve_run(&props, &direct);
                glyph = text_style(&merged);
                if merged.font_family.is_none() {
                    glyph.font_family = style.font_family.clone();
                }
                if merged.font_size.is_none() {
                    glyph.font_size = style.font_size;
                }
                if merged.color.is_none() {
                    glyph.color = style.color.clone();
                }
                glyph.link = link.cloned();
            }
            for (index, _) in text[span.from..span.to].chars().enumerate() {
                glyph.phonetic = span.readings.get(index).cloned();
                push_run(
                    runs,
                    InlineRun {
                        start: offset,
                        end: offset + 1,
                        style: glyph.clone(),
                    },
                );
                offset += 1;
            }
            byte = span.to;
        }
        if byte < text.len() {
            push_run(
                runs,
                InlineRun {
                    start: offset,
                    end: offset + text[byte..].chars().count(),
                    style: style.clone(),
                },
            );
        }
        return Ok(style);
    }
    let content = &text[byte_start..];
    if let Some(size) = props
        .complex_font_size
        .filter(|size| Some(*size) != style.font_size)
    {
        if props.complex_script == Some(true) || props.rtl == Some(true) {
            style.font_size = Some(size);
        } else {
            append_script_runs(runs, content, start, &style, size);
            return Ok(style);
        }
    }
    if !content.is_empty() {
        push_run(
            runs,
            InlineRun {
                start,
                end: start + content.chars().count(),
                style: style.clone(),
            },
        );
    }
    Ok(style)
}

// A Word run can contain more than one script. Materialize only boundaries
// where the effective size changes. Offsets in InlineRun count Unicode scalars.
fn append_script_runs(
    runs: &mut Vec<InlineRun>,
    content: &str,
    start: usize,
    style: &InlineStyle,
    complex_size: f32,
) {
    use unicode_script::{Script, UnicodeScript};
    let mut from = start;
    let mut end = start;
    let mut complex = false;
    let emit = |runs: &mut Vec<InlineRun>, start, end, complex| {
        if start == end {
            return;
        }
        let mut style = style.clone();
        if complex {
            style.font_size = Some(complex_size);
        }
        push_run(runs, InlineRun { start, end, style });
    };
    for ch in content.chars() {
        let next = match ch.script() {
            Script::Inherited => complex,
            Script::Arabic
            | Script::Hebrew
            | Script::Syriac
            | Script::Thaana
            | Script::Devanagari
            | Script::Bengali
            | Script::Gurmukhi
            | Script::Gujarati
            | Script::Oriya
            | Script::Tamil
            | Script::Telugu
            | Script::Kannada
            | Script::Malayalam
            | Script::Sinhala
            | Script::Thai
            | Script::Lao
            | Script::Tibetan
            | Script::Myanmar
            | Script::Khmer => true,
            _ => false,
        };
        if next != complex {
            emit(runs, from, end, complex);
            from = end;
            complex = next;
        }
        end += 1;
    }
    emit(runs, from, end, complex);
}

/// 追加样式区间，与前一个区间样式相同时直接延长，避免产生大量碎片区间。
fn push_run(runs: &mut Vec<InlineRun>, run: InlineRun) {
    match runs.last_mut() {
        Some(last) if last.end == run.start && last.style == run.style => last.end = run.end,
        _ => runs.push(run),
    }
}

#[allow(clippy::too_many_arguments)]
fn new_paragraph(
    seq: usize,
    kind: DocumentBlockKind,
    text: String,
    runs: Vec<InlineRun>,
    props: &ParaProps,
    list: Option<ListPresentation>,
    font_size_pt: f32,
    is_numbered_heading: bool,
) -> DocumentBlock {
    DocumentBlock {
        id: format!("p-{seq}"),
        kind,
        presentation: paragraph_presentation(props, list, font_size_pt, is_numbered_heading),
        content: Some(RichText { text, runs }),
        children: Vec::new(),
        data: BlockData::None,
    }
}

fn paragraph_presentation(
    props: &ParaProps,
    list: Option<ListPresentation>,
    font_size_pt: f32,
    is_numbered_heading: bool,
) -> BlockPresentation {
    let style = props.resolve();
    let left_pt = props
        .indent_left
        .map(|spec| spec.to_pt(font_size_pt))
        .unwrap_or(0.0);
    let right_pt = props
        .indent_right
        .map(|spec| spec.to_pt(font_size_pt))
        .unwrap_or(0.0);
    let (first_line_em, hanging_em) = props
        .first_line
        .map(|spec| spec.to_em(font_size_pt))
        .unwrap_or((0.0, 0.0));
    let hanging_pt = props
        .first_line
        .map(|spec| spec.hanging_pt(font_size_pt))
        .unwrap_or(0.0);

    // 把 OOXML 物理磅值（twips/20）正确换算为 canonical 缩进层级（1 级 = 18pt = 24px）
    // 与 CSS em 首行缩进，避免把 21pt 直接当成 20 级（480px）把正文挤成右侧窄条。
    let (indent_start, first_line_indent, hanging_indent) = if let Some(ref list_pres) = list {
        // 列表项在 DOM 渲染器里已自带项目符号/编号列，扣除悬挂占位避免双重缩进。
        let extra_pt = (left_pt - hanging_pt).max(0.0);
        let extra_levels = (extra_pt / PT_PER_INDENT_LEVEL).clamp(0.0, 20.0);
        let indent_start = f32::from(list_pres.level).max(extra_levels).min(20.);
        (indent_start, 0.0, 0.0)
    } else if is_numbered_heading {
        // 多级编号标题的 start/hanging 仅用于悬挂章号，扣减后保持标题左对齐。
        let effective_pt = (left_pt - hanging_pt).max(0.0);
        let indent_start = (effective_pt / PT_PER_INDENT_LEVEL).clamp(0.0, 20.0);
        (indent_start, 0.0, 0.0)
    } else {
        let indent_start = (left_pt / PT_PER_INDENT_LEVEL).clamp(-20.0, 20.0);
        let first_line_indent = ((first_line_em * 100.0).round() / 100.0).clamp(0.0, 20.0);
        let hanging_indent = ((hanging_em * 100.0).round() / 100.0).clamp(0.0, 20.0);
        (indent_start, first_line_indent, hanging_indent)
    };
    let indent_end = (right_pt / PT_PER_INDENT_LEVEL).clamp(-20.0, 1000.0);
    let spacing = |rule: Option<Option<oo_schema::SpacingRule>>, pts: f32| {
        rule.flatten()
            .map(oo_schema::ParagraphSpacing::Relative)
            .unwrap_or_else(|| {
                oo_schema::ParagraphSpacing::Pixels((pts * 4. / 3.).clamp(0., 1000.))
            })
    };

    BlockPresentation {
        align: match style.alignment {
            crate::props::Alignment::Left => BlockAlignment::Left,
            crate::props::Alignment::Center => BlockAlignment::Center,
            crate::props::Alignment::Right => BlockAlignment::Right,
            crate::props::Alignment::Justify | crate::props::Alignment::Distribute => {
                BlockAlignment::Justify
            }
        },
        list,
        indent_start,
        indent_end,
        first_line_indent,
        hanging_indent,
        spacing_before: spacing(props.before_rule, style.space_before),
        spacing_after: spacing(props.after_rule, style.space_after),
        line_height: style.line_height,
        page_break_before: props.page_break_before.unwrap_or(false),
        keep_lines: props.keep_lines.unwrap_or(false),
        outline_level: None,
        keep_next: props.keep_next,
        widow_control: props.widow_control,
        tab_stops: props
            .tab_stops
            .values()
            .flatten()
            .copied()
            .take(64)
            .collect(),
        contextual_spacing: props.contextual_spacing,
        snap_to_grid: props.snap_to_grid,
        kinsoku: props.kinsoku,
        wrap_latin: props.wrap_latin,
        auto_space_latin: props.auto_space_latin,
        auto_space_digits: props.auto_space_digits,
        text_alignment: props.text_alignment,

        word_break: style.alignment == crate::props::Alignment::Distribute,
        named_style: props
            .style_id
            .as_ref()
            .map(|name| ParagraphStyleRef { name: name.clone() }),
    }
}

pub(crate) fn text_style(props: &TextProps) -> InlineStyle {
    serde_json::from_value(
        serde_json::to_value(props.resolve()).expect("text style must serialize"),
    )
    .expect("text style must match InlineStyle schema")
}

pub(crate) struct SectionProperties {
    break_type: Option<oo_schema::SectionBreak>,
    page_setup: Option<PageSetup>,
    numbering: Option<DocumentPageNumbering>,
    columns: oo_schema::PageColumns,
    carrier: bool,
    band: crate::header_footer::Refs,
}

pub(crate) fn read_section_properties(
    reader: &mut Reader<&[u8]>,
) -> Result<SectionProperties, DocxError> {
    let mut page = PageSetup {
        width: 595.28,
        height: 841.89,
        margin_top: 72.0,
        margin_right: 72.0,
        margin_bottom: 72.0,
        grid: None,
        margin_left: 72.0,
    };
    let mut page_numbering = None;
    let mut break_type = None;
    let mut count = None;
    let mut widths = Vec::new();
    let mut column_gap = None;
    let mut separator = None;
    let mut band = crate::header_footer::Refs::default();
    loop {
        let event = reader.read_event()?;
        if let Event::Start(e) | Event::Empty(e) = &event {
            band.accept(e);
        }
        // sectPr 的子元素几乎都是自闭合的；带子树的（如 w:footnotePr）整体跳过，
        // 否则它们的结束标签会被误判成 sectPr 结束。
        if let Event::Start(e) = &event {
            if !matches!(
                local_name(e).as_slice(),
                b"type" | b"docGrid" | b"pgSz" | b"pgMar" | b"pgNumType" | b"cols" | b"col"
            ) {
                skip_subtree(reader, e)?;
                continue;
            }
        }
        match event {
            Event::Empty(e) | Event::Start(e) => {
                match local_name(&e).as_slice() {
                    b"type" => {
                        use oo_schema::SectionBreak::*;
                        break_type = match attr(&e, "val").as_deref() {
                            Some("continuous") => Some(Continuous),
                            Some("nextColumn") => Some(NextColumn),
                            Some("oddPage") => Some(OddPage),
                            Some("evenPage") => Some(EvenPage),
                            Some("nextPage") => Some(NextPage),
                            _ => None,
                        };
                    }
                    b"cols" => {
                        count = attr(&e, "num").and_then(|v| v.parse().ok());
                        column_gap = attr(&e, "space").and_then(|v| v.parse().ok());
                        separator =
                            attr(&e, "sep").map(|v| matches!(v.as_str(), "1" | "true" | "on"));
                        widths.clear();
                    }
                    b"col" if widths.len() < 4 => {
                        if widths.is_empty() && column_gap.is_none() {
                            column_gap = attr(&e, "space").and_then(|v| v.parse().ok());
                        }
                        if let Some(w) = attr_f32(&e, "w").filter(|w| w.is_finite() && *w > 0.0) {
                            widths.push(w);
                        }
                    }
                    b"pgSz" => {
                        if let Some(w) = attr_f32(&e, "w") {
                            page.width = twips_to_pt(w);
                        }
                        if let Some(h) = attr_f32(&e, "h") {
                            page.height = twips_to_pt(h);
                        }
                        // 横向纸张：w:orient="landscape" 时 pgSz 已给出交换后的尺寸，
                        // 无需额外处理，这里仅确保方向属性不被误当作长度。
                        let _ = attr(&e, "orient");
                    }
                    b"docGrid" => {
                        let kind = attr(&e, "type");
                        let mut grid = oo_schema::DocumentGrid {
                            line_pitch_twips: None,
                            char_space: None,
                        };
                        if matches!(kind.as_deref(), Some("lines" | "linesAndChars")) {
                            grid.line_pitch_twips =
                                attr(&e, "linePitch").and_then(|v| v.parse().ok());
                        }
                        if matches!(kind.as_deref(), Some("snapToChars" | "linesAndChars")) {
                            grid.char_space = attr(&e, "charSpace").and_then(|v| v.parse().ok());
                        }
                        page.grid = grid.is_valid().then_some(grid);
                    }
                    b"pgMar" => {
                        if let Some(v) = attr_f32(&e, "top") {
                            page.margin_top = twips_to_pt(v);
                        }
                        if let Some(v) = attr_f32(&e, "right") {
                            page.margin_right = twips_to_pt(v);
                        }
                        if let Some(v) = attr_f32(&e, "bottom") {
                            page.margin_bottom = twips_to_pt(v);
                        }
                        if let Some(v) = attr_f32(&e, "left") {
                            page.margin_left = twips_to_pt(v);
                        }
                    }
                    b"pgNumType" => {
                        let start_at = attr(&e, "start")
                            .and_then(|value| value.parse::<u32>().ok())
                            .filter(|value| *value > 0)
                            .unwrap_or(1);
                        let format = match attr(&e, "fmt").as_deref() {
                            Some("upperRoman") => PageNumberFormat::UpperRoman,
                            Some("lowerRoman") => PageNumberFormat::LowerRoman,
                            Some("upperLetter") => PageNumberFormat::UpperLetter,
                            Some("lowerLetter") => PageNumberFormat::LowerLetter,
                            _ => PageNumberFormat::Decimal,
                        };
                        page_numbering = Some(DocumentPageNumbering { start_at, format });
                    }
                    _ => {}
                }
            }
            Event::End(e) if end_local_name(&e) == b"sectPr" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:sectPr")),
            _ => {}
        }
    }
    Ok(SectionProperties {
        break_type,
        page_setup: Some(page),
        numbering: page_numbering,
        columns: crate::appearance::columns(count, &widths, column_gap, separator),
        carrier: false,
        band,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn parse(xml: &str) -> (DocumentModel, ImportLossCounters) {
        parse_document(xml, &StyleSheet::default(), "doc", &HashMap::new()).unwrap()
    }

    #[test]
    fn character_styles_cascade_in_paragraphs_and_cells_and_survive_word_roundtrip() {
        let sheet = crate::styles::parse_styles(r#"<w:styles>
          <w:style w:type="paragraph" w:styleId="Body"><w:rPr><w:sz w:val="28"/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="base"><w:rPr><w:color w:val="0F4761"/><w:i/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="ref"><w:basedOn w:val="base"/>
            <w:rPr><w:b/><w:i/><w:smallCaps/><w:spacing w:val="5"/></w:rPr>
          </w:style>
        </w:styles>"#).unwrap();
        let (doc, _) = parse_document(r#"<w:document><w:body>
          <w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr>
            <w:r><w:t>前🙂</w:t></w:r>
            <w:r><w:rPr><w:rStyle w:val="ref"/></w:rPr><w:t>AaBb</w:t></w:r>
            <w:r><w:rPr><w:i w:val="0"/><w:rStyle w:val="base"/></w:rPr><w:t>后</w:t></w:r>
          </w:p>
          <w:tbl><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid>
          <w:tr><w:tc><w:p><w:r><w:rPr><w:rStyle w:val="ref"/><w:spacing w:val="0"/><w:b w:val="0"/></w:rPr><w:t>Ab</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
        </w:body></w:document>"#, &sheet, "cascade", &HashMap::new()).unwrap();
        let check = |doc: &DocumentModel| {
            let text = doc.blocks[0].content.as_ref().unwrap();
            assert_eq!(text.text, "前🙂AaBb后");
            assert_eq!(
                text.runs
                    .iter()
                    .map(|r| (r.start, r.end))
                    .collect::<Vec<_>>(),
                [(0, 2), (2, 6), (6, 7)]
            );
            let run = &text.runs[1].style;
            assert!(run.bold && !run.italic);
            assert_eq!(run.font_size, Some(14.0));
            assert!(run
                .color
                .as_deref()
                .unwrap()
                .eq_ignore_ascii_case("#0F4761"));
            assert_eq!(run.font_caps, Some(oo_schema::FontCaps::SmallCaps));
            assert_eq!(run.letter_spacing, Some(5.0 / 15.0));
            assert!(!text.runs[2].style.italic);
            assert_eq!(text.runs[2].style.color, run.color);
            let oo_schema::BlockData::Table(table) = &doc.blocks[1].data else {
                panic!("missing table")
            };
            let cell = &table.rows[0].cells[0].content.runs[0].style;
            assert!(!cell.bold);
            assert_eq!(cell.letter_spacing, Some(0.0));
            assert_eq!(cell.font_caps, Some(oo_schema::FontCaps::SmallCaps));
        };
        check(&doc);
        check(&crate::parse_docx(&crate::write_docx(&doc).unwrap(), "copy").unwrap());
    }

    #[test]
    fn run_style_lookup_is_bounded_and_never_uses_paragraph_styles() {
        let sheet = crate::styles::parse_styles(r#"<w:styles>
          <w:style w:type="paragraph" w:styleId="Title"><w:rPr><w:b/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="a"><w:basedOn w:val="b"/><w:rPr><w:i/></w:rPr></w:style>
          <w:style w:type="character" w:styleId="b"><w:basedOn w:val="a"/><w:rPr><w:color w:val="404040"/></w:rPr></w:style>
        </w:styles>"#).unwrap();
        let (doc, _) = parse_document(
            r#"<w:document><w:body><w:p>
           <w:r><w:rPr><w:rStyle w:val="a"/></w:rPr><w:t>A</w:t></w:r>
           <w:r><w:rPr><w:rStyle w:val="Title"/></w:rPr><w:t>B</w:t></w:r>
           <w:r><w:rPr><w:rStyle w:val="missing"/><w:smallCaps/></w:rPr><w:t>C</w:t></w:r>
        </w:p></w:body></w:document>"#,
            &sheet,
            "cycle",
            &HashMap::new(),
        )
        .unwrap();
        let runs = &doc.blocks[0].content.as_ref().unwrap().runs;
        assert!(runs[0].style.italic);
        assert_eq!(runs[0].style.color.as_deref(), Some("#404040"));
        assert!(!runs[1].style.bold && !runs[1].style.italic);
        assert_eq!(
            runs[2].style.font_caps,
            Some(oo_schema::FontCaps::SmallCaps)
        );
    }

    #[test]
    fn enclosed_fields_keep_text_and_do_not_swallow_unrelated_fields() {
        let (doc, losses) = parse(
            r#"<w:document><w:body><w:p><w:r><w:t>🙂</w:t></w:r>
         <w:fldSimple w:instr=" EQ \o\ac(◇,21) "><w:r><w:t>21</w:t></w:r></w:fldSimple>
         <w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:body></w:document>"#,
        );
        assert_eq!(losses.flattened_fields, 1);
        let rich = doc.blocks[0].content.as_ref().unwrap();
        assert_eq!(rich.text, "🙂211");
        let mark = rich.runs[1].style.enclosure.unwrap();
        assert_eq!(mark.shape, oo_schema::EnclosureShape::Diamond);
        assert!(mark.pair);
        assert!(rich.runs[2].style.enclosure.is_none());
    }

    #[test]
    fn word_ruby_keeps_base_text_and_reports_ambiguous_groups() {
        let (doc, losses) = parse(
            r#"<w:document><w:body><w:p><w:r><w:t>😀</w:t>
          <w:ruby><w:rt><w:r><w:t>yín háng</w:t></w:r></w:rt><w:rubyBase><w:r><w:rPr><w:b/></w:rPr><w:t>银行</w:t></w:r></w:rubyBase></w:ruby>
          <w:ruby><w:rt><w:r><w:t>unknown</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>你好</w:t></w:r></w:rubyBase></w:ruby><w:t>!</w:t>
        </w:r></w:p></w:body></w:document>"#,
        );
        assert_eq!(losses.dropped_phonetics, 1);
        let rich = doc.blocks[0].content.as_ref().unwrap();
        assert_eq!(rich.text, "😀银行你好!");
        assert_eq!(rich.runs[1].style.phonetic.as_deref(), Some("yín"));
        assert!(rich.runs[1].style.bold);
        assert_eq!(rich.runs[2].style.phonetic.as_deref(), Some("háng"));
        assert!(rich.runs.last().unwrap().style.phonetic.is_none());
    }

    #[test]
    fn word_page_breaks_are_distinct_from_soft_returns() {
        let (doc, _) = parse(
            r#"<w:document><w:body>
          <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>甲🙂</w:t><w:br/><w:t>乙</w:t><w:br w:type="page"/><w:t>丙</w:t></w:r><w:r><w:t>丁</w:t><w:br w:type="page"/></w:r></w:p>
          <w:p><w:r><w:t>戊</w:t></w:r></w:p>
          <w:p><w:r><w:br w:type="page"></w:br><w:t>己</w:t></w:r></w:p>
        </w:body></w:document>"#,
        );
        let parts: Vec<_> = doc
            .blocks
            .iter()
            .map(|b| {
                (
                    b.content.as_ref().unwrap().text.as_str(),
                    b.presentation.page_break_before,
                )
            })
            .collect();
        assert_eq!(
            parts,
            [
                ("甲🙂\n乙", false),
                ("丙丁", true),
                ("戊", true),
                ("己", true)
            ]
        );
        let runs = &doc.blocks[1].content.as_ref().unwrap().runs;
        assert_eq!((runs[0].start, runs[0].end, runs[1].end), (0, 1, 2));
        assert!(runs[0].style.bold);
        crate::write_docx(&doc).unwrap();
    }

    /// 表格被压平、列表编号被丢弃、超链接目标被丢弃——这三种降级以前完全不进损失
    /// 报告，导入方只能靠肉眼发现「表格变成了一堆段落」。它们必须被计数。
    #[test]
    fn structural_downgrades_are_counted() {
        let xml = r#"<w:document><w:body>
            <w:tbl><w:tr><w:tc><w:p><w:r><w:t>单元格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>列表项</w:t></w:r></w:p>
            <w:p><w:hyperlink r:id="rId7"><w:r><w:t>外链文字</w:t></w:r></w:hyperlink></w:p>
            <w:p><w:hyperlink w:anchor="section-2"><w:r><w:t>书签文字</w:t></w:r></w:hyperlink></w:p>
        </w:body></w:document>"#;

        let (model, losses) = parse(xml);

        assert_eq!(losses.flattened_tables, 0);
        assert!(model
            .blocks
            .iter()
            .any(|block| matches!(block.data, BlockData::Table(_))));
        assert_eq!(losses.dropped_list_numbering, 1);
        assert_eq!(losses.dropped_hyperlink_targets, 1);

        // 降级的是结构，不是内容：文字必须一个不少。
        let text = model.plain_text();
        for expected in ["单元格", "列表项", "外链文字", "书签文字"] {
            assert!(text.contains(expected), "丢失了 {expected}：{text:?}");
        }
    }

    #[test]
    fn anchored_word_shape_precedes_the_text_in_its_own_paragraph() {
        let xml = r#"<w:document><w:body><w:p><w:r><w:t>会前</w:t></w:r>
          <w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH>
          <wp:positionV relativeFrom="paragraph"><wp:align>top</wp:align></wp:positionV>
          <wp:wrapSquare wrapText="bothSides"/><wp:docPr id="3" name="Text Box 3"/>
          <a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>
          <a:xfrm><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"/>
          </wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>本周议程</w:t></w:r></w:p></w:txbxContent></wps:txbx>
          </wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>
          <w:r><w:t>检查</w:t></w:r></w:p></w:body></w:document>"#;
        let (model, _) = parse(xml);
        model.validate().unwrap();
        assert_eq!(model.root.len(), 2);
        let object = &model.blocks[0];
        assert_eq!(model.root[0], object.id);
        let BlockData::Extension(ext) = &object.data else {
            panic!()
        };
        assert_eq!(ext.raw["wrapSide"], "left");
        assert_eq!(ext.raw["label"], "本周议程");
        assert_eq!(model.blocks[1].content.as_ref().unwrap().text, "会前检查");
    }

    /// 没有这些结构时不能凭空产生损失计数。
    #[test]
    fn plain_paragraphs_report_no_structural_losses() {
        let xml = r#"<w:document><w:body><w:p><w:r><w:t>普通段落</w:t></w:r></w:p></w:body></w:document>"#;

        let (model, losses) = parse(xml);

        assert_eq!(losses, ImportLossCounters::default());
        assert_eq!(model.plain_text().trim(), "普通段落");
    }

    /// 没有目标的超链接容器（例如仅作书签锚点占位）不该被算作链接丢失。
    #[test]
    fn hyperlink_without_a_target_is_not_reported() {
        let xml = r#"<w:document><w:body><w:p><w:hyperlink><w:r><w:t>纯文字</w:t></w:r></w:hyperlink></w:p></w:body></w:document>"#;

        let (_, losses) = parse(xml);

        assert_eq!(losses.dropped_hyperlink_targets, 0);
    }
}
