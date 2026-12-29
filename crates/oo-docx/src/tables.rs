//! Canonical table exchange. Word grid spans become explicit merged ranges; covered cells
//! remain in the canonical grid and their hidden source is retained in the exchange part.
use crate::{
    document::{read_paragraph, ImportLossCounters},
    numbering::{NumberingCounters, NumberingTable},
    styles::StyleSheet,
    xml::{attr, attr_f32, end_local_name, local_name, skip_subtree},
    DocxError,
};
use oo_schema::*;
use quick_xml::{events::Event, Reader};
use std::collections::HashMap;
use std::fmt::Write;

mod grid;
use grid::Grid;

#[derive(Default)]
struct Cell {
    parts: Vec<Grid>,
    images: Vec<TableCellImage>,
    content: RichText,
    style: TableCellStyle,
    span: usize,
    vertical: Option<bool>,
}
struct Row {
    height: Option<f32>,
    cells: Vec<Cell>,
}
pub struct TableContext<'a> {
    pub media_relations: &'a HashMap<String, String>,
    pub sheet: &'a StyleSheet,
    pub numbering: &'a NumberingTable,
    pub counters: &'a mut NumberingCounters,
    pub seq: &'a mut usize,
    pub losses: &'a mut ImportLossCounters,
    pub links: &'a HashMap<String, String>,
    pub metadata: bool,
}

pub fn read_table(
    reader: &mut Reader<&[u8]>,
    context: &mut TableContext<'_>,
) -> Result<DocumentBlock, DocxError> {
    let id = format!("table-{}", *context.seq + 1);
    let table = read_grid(reader, context, 0)?.into_table(&id);
    Ok(DocumentBlock {
        id,
        kind: DocumentBlockKind::Table,
        presentation: Default::default(),
        content: None,
        children: vec![],
        data: BlockData::Table(table),
    })
}

fn read_grid(
    reader: &mut Reader<&[u8]>,
    context: &mut TableContext<'_>,
    depth: usize,
) -> Result<Grid, DocxError> {
    let mut widths = Vec::new();
    let mut rows = Vec::new();
    let mut table_borders = TableBorderEdges::default();
    let mut in_table_borders = false;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"tr" => {
                rows.push(read_row(reader, context, &table_borders, depth)?)
            }
            Event::Start(e) if local_name(&e) == b"tblBorders" => in_table_borders = true,
            Event::End(e) if end_local_name(&e) == b"tblBorders" => in_table_borders = false,
            Event::Empty(e) if in_table_borders => apply_border_edge(&mut table_borders, &e),
            Event::Empty(e) if local_name(&e) == b"gridCol" => widths.push(
                attr_f32(&e, "w")
                    .filter(|value| *value > 0.)
                    .map(|value| value / 15.),
            ),
            Event::Start(e)
                if ![b"tblPr".as_slice(), b"tblGrid"].contains(&local_name(&e).as_slice()) =>
            {
                skip_subtree(reader, &e)?
            }
            Event::End(e) if end_local_name(&e) == b"tbl" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:tbl")),
            _ => {}
        }
    }
    let count = rows
        .iter()
        .map(|row| row.cells.iter().map(|cell| cell.span).sum())
        .max()
        .unwrap_or(0)
        .max(widths.len());
    if count == 0 || rows.is_empty() || count > 1000 || rows.len().saturating_mul(count) > 100_000 {
        return Err(DocxError::ResourceLimit("表格为空或单元格过多".into()));
    }
    widths.resize(count, None);
    Grid::from_rows(widths, rows, depth)
}
fn read_row(
    reader: &mut Reader<&[u8]>,
    context: &mut TableContext<'_>,
    table_borders: &TableBorderEdges,
    depth: usize,
) -> Result<Row, DocxError> {
    let mut row = Row {
        height: None,
        cells: vec![],
    };
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"tc" => {
                row.cells
                    .push(read_cell(reader, context, table_borders, depth)?)
            }
            Event::Start(e) if local_name(&e) == b"trPr" => {}
            Event::Empty(e) if local_name(&e) == b"trHeight" => {
                row.height = attr_f32(&e, "val")
                    .filter(|value| *value > 0.)
                    .map(|value| value / 15.)
            }
            Event::Start(e) => skip_subtree(reader, &e)?,
            Event::End(e) if end_local_name(&e) == b"tr" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:tr")),
            _ => {}
        }
    }
    Ok(row)
}
fn read_cell(
    reader: &mut Reader<&[u8]>,
    context: &mut TableContext<'_>,
    table_borders: &TableBorderEdges,
    depth: usize,
) -> Result<Cell, DocxError> {
    let mut cell = Cell {
        span: 1,
        style: TableCellStyle {
            borders: table_borders.clone(),
            ..Default::default()
        },
        ..Default::default()
    };
    let mut paragraphs = 0;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"p" => {
                *context.seq += 1;
                let (paragraph, images, default, _, _) = read_paragraph(
                    reader,
                    context.sheet,
                    context.numbering,
                    context.counters,
                    *context.seq,
                    context.losses,
                    context.links,
                    context.metadata,
                    true,
                )?;
                for drawing in images {
                    let crate::shapes::Drawing::Image {
                        relation,
                        alt,
                        width,
                        height,
                        ..
                    } = drawing
                    else {
                        return Err(DocxError::UnsupportedBlock("shape in table cell"));
                    };
                    let asset_id = context
                        .media_relations
                        .get(&relation)
                        .ok_or_else(|| DocxError::InvalidRelationship(relation.clone()))?
                        .clone();
                    cell.images.push(TableCellImage {
                        asset_id,
                        alt,
                        width,
                        height,
                    });
                }
                if paragraphs == 0 {
                    cell.style.default_text_style =
                        (default != InlineStyle::default()).then_some(default);
                    cell.style.horizontal_align = Some(
                        match paragraph.presentation.align {
                            BlockAlignment::Center => "center",
                            BlockAlignment::Right => "right",
                            BlockAlignment::Justify => "justify",
                            _ => "left",
                        }
                        .into(),
                    );
                }
                if paragraphs > 0 {
                    append_text(
                        &mut cell.content,
                        RichText {
                            text: "\n".into(),
                            runs: vec![],
                        },
                    );
                }
                append_text(&mut cell.content, paragraph.content.unwrap_or_default());
                paragraphs += 1;
            }
            Event::Empty(e) if local_name(&e) == b"p" => {
                *context.seq += 1;
                if paragraphs > 0 {
                    append_text(
                        &mut cell.content,
                        RichText {
                            text: "\n".into(),
                            runs: vec![],
                        },
                    );
                }
                paragraphs += 1;
            }
            Event::Start(e) if local_name(&e) == b"tbl" => {
                if depth >= 8 {
                    return Err(DocxError::ResourceLimit("嵌套表格超过 8 层".into()));
                }
                cell.flush_paragraphs();
                paragraphs = 0;
                let child = read_grid(reader, context, depth + 1)?;
                cell.parts.push(child);
                context.losses.flattened_tables += 1;
            }
            Event::Start(e)
                if [b"tcPr".as_slice(), b"tcBorders"].contains(&local_name(&e).as_slice()) => {}
            Event::Empty(e) | Event::Start(e) => match local_name(&e).as_slice() {
                b"gridSpan" => {
                    cell.span = attr(&e, "val")
                        .and_then(|value| value.parse().ok())
                        .filter(|value| *value > 0 && *value <= 1000)
                        .ok_or_else(|| DocxError::InvalidRelationship("表格跨列数无效".into()))?;
                }
                b"vMerge" => cell.vertical = Some(attr(&e, "val").as_deref() == Some("restart")),
                b"shd" => {
                    cell.style.fill_color = attr(&e, "fill")
                        .filter(|value| {
                            value.len() == 6
                                && value.chars().all(|character| character.is_ascii_hexdigit())
                        })
                        .map(|value| format!("#{value}"))
                }
                b"vAlign" => {
                    cell.style.vertical_align =
                        attr(&e, "val").and_then(|value| match value.as_str() {
                            "center" => Some("middle".into()),
                            "top" | "bottom" => Some(value),
                            _ => None,
                        })
                }
                b"top" | b"right" | b"end" | b"bottom" | b"left" | b"start" | b"tl2br"
                | b"tr2bl" => {
                    apply_border_edge(&mut cell.style.borders, &e);
                }
                _ => {}
            },
            Event::End(e) if end_local_name(&e) == b"tc" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:tc")),
            _ => {}
        }
    }
    if !cell.parts.is_empty() {
        cell.flush_paragraphs();
    }
    Ok(cell)
}

fn apply_border_edge(borders: &mut TableBorderEdges, e: &quick_xml::events::BytesStart<'_>) {
    let name = local_name(e);
    if !matches!(
        name.as_slice(),
        b"top" | b"right" | b"end" | b"bottom" | b"left" | b"start" | b"tl2br" | b"tr2bl"
    ) {
        return;
    }
    let value = attr(e, "val").unwrap_or_default();
    let border = if value == "nil" || value == "none" {
        None
    } else {
        Some(TableBorder {
            style: match value.as_str() {
                "dashed" | "dashSmallGap" => TableBorderStyle::Dashed,
                "dotted" => TableBorderStyle::Dotted,
                "double" => TableBorderStyle::Double,
                _ => TableBorderStyle::Solid,
            },
            color: attr(e, "color")
                .filter(|value| {
                    value.len() == 6 && value.chars().all(|character| character.is_ascii_hexdigit())
                })
                .map(|value| format!("#{value}"))
                .unwrap_or_else(|| "#000000".into()),
            width: (attr_f32(e, "sz").unwrap_or(6.) / 6.).clamp(0.01, 32.),
        })
    };
    match name.as_slice() {
        b"top" => borders.top = border,
        b"right" | b"end" => borders.right = border,
        b"bottom" => borders.bottom = border,
        b"left" | b"start" => borders.left = border,
        b"tl2br" => borders.diagonal_down = border,
        b"tr2bl" => borders.diagonal_up = border,
        _ => {}
    }
}
fn append_text(target: &mut RichText, mut incoming: RichText) {
    let offset = target.text.chars().count();
    let len = incoming.text.chars().count();
    if len == 0 {
        return;
    }
    if target.runs.is_empty() && offset > 0 {
        target.runs.push(InlineRun {
            start: 0,
            end: offset,
            style: Default::default(),
        });
    }
    if incoming.runs.is_empty() {
        incoming.runs.push(InlineRun {
            start: 0,
            end: len,
            style: Default::default(),
        });
    }
    target.text.push_str(&incoming.text);
    target
        .runs
        .extend(incoming.runs.into_iter().map(|run| InlineRun {
            start: offset + run.start,
            end: offset + run.end,
            style: run.style,
        }));
}
pub fn coordinates(table: &TableBlock) -> Vec<(usize, usize, usize, usize)> {
    table
        .merged_ranges
        .iter()
        .filter_map(|range| {
            Some((
                table
                    .rows
                    .iter()
                    .position(|row| row.id == range.start_row_id)?,
                table
                    .rows
                    .iter()
                    .position(|row| row.id == range.end_row_id)?,
                table
                    .columns
                    .iter()
                    .position(|column| column.id == range.start_column_id)?,
                table
                    .columns
                    .iter()
                    .position(|column| column.id == range.end_column_id)?,
            ))
        })
        .collect()
}
fn append_cell(xml: &mut String, cell: &TableCell, pictures: &mut crate::TablePictures<'_>) {
    if cell.images.is_empty() {
        crate::append_rich_text(xml, &cell.content);
        return;
    }
    let chars: Vec<_> = cell.content.text.chars().collect();
    let mut images = cell.images.iter();
    let mut append = |slice: &[char], style: &InlineStyle| {
        let mut parts = slice.split(|c| *c == '\u{fffc}');
        crate::append_run(xml, parts.next().unwrap_or_default(), style);
        for part in parts {
            let image = images.next().expect("validated inline image anchor");
            let rel = pictures.relations[image.asset_id.as_str()];
            let (cx, cy) =
                pictures.extent(&image.asset_id, image.width, image.height, (96., 96.), 1.);
            crate::append_inline_picture(xml, rel, pictures.next_id, cx, cy, &image.alt);
            pictures.next_id += 1;
            crate::append_run(xml, part, style);
        }
    };
    if cell.content.runs.is_empty() {
        append(&chars, &InlineStyle::default());
    }
    for run in &cell.content.runs {
        append(&chars[run.start..run.end], &run.style);
    }
}

pub fn append_table(
    xml: &mut String,
    table: &TableBlock,
    bookmarks: (&str, &str),
    pictures: &mut crate::TablePictures<'_>,
) {
    xml.push_str("<w:tbl><w:tblPr><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid>");
    for column in &table.columns {
        let _ = write!(
            xml,
            "<w:gridCol w:w=\"{}\"/>",
            (column.width.unwrap_or(96.) * 15.).round() as u32
        );
    }
    xml.push_str("</w:tblGrid>");
    let merges = coordinates(table);
    for (r, row) in table.rows.iter().enumerate() {
        xml.push_str("<w:tr>");
        if let Some(height) = row.height {
            let _ = write!(
                xml,
                "<w:trPr><w:trHeight w:val=\"{}\" w:hRule=\"atLeast\"/></w:trPr>",
                (height * 15.).round() as u32
            );
        }
        for (c, cell) in row.cells.iter().enumerate() {
            let merged = merges
                .iter()
                .find(|(r0, r1, c0, c1)| r >= *r0 && r <= *r1 && c >= *c0 && c <= *c1);
            if merged.is_some_and(|(_, _, c0, _)| c != *c0) {
                continue;
            }
            xml.push_str("<w:tc><w:tcPr>");
            if let Some((r0, r1, c0, c1)) = merged {
                if c1 > c0 {
                    let _ = write!(xml, "<w:gridSpan w:val=\"{}\"/>", c1 - c0 + 1);
                }
                if r1 > r0 {
                    xml.push_str(if r == *r0 {
                        "<w:vMerge w:val=\"restart\"/>"
                    } else {
                        "<w:vMerge/>"
                    });
                }
            }
            if let Some(fill) = &cell.style.fill_color {
                let _ = write!(
                    xml,
                    "<w:shd w:val=\"clear\" w:fill=\"{}\"/>",
                    word_color(fill).unwrap_or_default()
                );
            }
            if let Some(align) = &cell.style.vertical_align {
                let _ = write!(
                    xml,
                    "<w:vAlign w:val=\"{}\"/>",
                    if align == "middle" { "center" } else { align }
                );
            }
            xml.push_str("<w:tcBorders>");
            for (name, border) in [
                ("top", &cell.style.borders.top),
                ("right", &cell.style.borders.right),
                ("bottom", &cell.style.borders.bottom),
                ("left", &cell.style.borders.left),
                ("tl2br", &cell.style.borders.diagonal_down),
                ("tr2bl", &cell.style.borders.diagonal_up),
            ] {
                if let Some(border) = border {
                    let _ = write!(
                        xml,
                        "<w:{name} w:val=\"{}\" w:color=\"{}\" w:sz=\"{}\"/>",
                        match border.style {
                            TableBorderStyle::Solid => "single",
                            TableBorderStyle::Dashed => "dashed",
                            TableBorderStyle::Dotted => "dotted",
                            TableBorderStyle::Double => "double",
                        },
                        word_color(&border.color).unwrap_or_default(),
                        (border.width * 6.).round().max(1.) as u32
                    );
                }
            }
            xml.push_str("</w:tcBorders></w:tcPr><w:p><w:pPr>");
            if let Some(align) = &cell.style.horizontal_align {
                let _ = write!(
                    xml,
                    "<w:jc w:val=\"{}\"/>",
                    if align == "justify" { "both" } else { align }
                );
            }
            if let Some(style) = &cell.style.default_text_style {
                crate::append_run_properties(xml, style);
            }
            xml.push_str("</w:pPr>");
            if r == 0 && c == 0 {
                xml.push_str(bookmarks.0);
            }
            if merged.is_none_or(|(r0, _, _, _)| r <= *r0) {
                append_cell(xml, cell, pictures);
            }
            if r == 0 && c == 0 {
                xml.push_str(bookmarks.1);
            }
            xml.push_str("</w:p></w:tc>");
        }
        xml.push_str("</w:tr>");
    }
    xml.push_str("</w:tbl>");
}
pub fn restore_metadata(
    imported: &mut TableBlock,
    saved: &TableBlock,
    media_relations: &HashMap<String, String>,
    expanded: bool,
) -> Result<(), DocxError> {
    // A nested grid may happen to have the same dimensions as its parent.
    // Its hidden sources and input links must not be transferred by position.
    if expanded
        || imported.rows.len() != saved.rows.len()
        || imported.columns.len() != saved.columns.len()
        || coordinates(imported) != coordinates(saved)
    {
        let has_hidden_source = coordinates(saved).iter().any(|(r0, r1, c0, c1)| {
            (*r0..=*r1).any(|r| {
                (*c0..=*c1).any(|c| {
                    (r != *r0 || c != *c0)
                        && (!saved.rows[r].cells[c].content.text.is_empty()
                            || saved.rows[r].cells[c].style != TableCellStyle::default())
                })
            })
        });
        let has_input_link = saved.rows.iter().flat_map(|row| &row.cells).any(|cell| {
            cell.style
                .default_text_style
                .as_ref()
                .is_some_and(|style| style.link.is_some())
        });
        if has_hidden_source || has_input_link {
            return Err(DocxError::InvalidRelationship("合并表格结构已在外部修改，无法安全对应隐藏单元格或空格链接来源；原始 DOCX 中的来源数据仍保留".into()));
        }
        return Ok(());
    }
    let merges = coordinates(saved);
    for (r, row) in imported.rows.iter_mut().enumerate() {
        row.id = saved.rows[r].id.clone();
        for (c, cell) in row.cells.iter_mut().enumerate() {
            let source = &saved.rows[r].cells[c];
            cell.id = source.id.clone();
            if merges.iter().any(|(r0, r1, c0, c1)| {
                r >= *r0 && r <= *r1 && c >= *c0 && c <= *c1 && (r != *r0 || c != *c0)
            }) {
                *cell = source.clone();
                for image in &mut cell.images {
                    image.asset_id = media_relations
                        .get(&image.asset_id)
                        .ok_or_else(|| DocxError::InvalidRelationship(image.asset_id.clone()))?
                        .clone();
                }
            } else if let Some(default) = &source.style.default_text_style {
                if let Some(imported_default) = &mut cell.style.default_text_style {
                    imported_default.link = default.link.clone();
                } else if default.link.is_some() {
                    cell.style.default_text_style = Some(InlineStyle {
                        link: default.link.clone(),
                        ..Default::default()
                    });
                }
            }
            if let (Some(actual), Some(original)) =
                (&mut cell.style.fill_color, &source.style.fill_color)
            {
                if original.len() == 9 && word_color(actual) == word_color(original) {
                    *actual = original.clone();
                }
            }
            for (actual, original) in [
                (&mut cell.style.borders.top, &source.style.borders.top),
                (&mut cell.style.borders.right, &source.style.borders.right),
                (&mut cell.style.borders.bottom, &source.style.borders.bottom),
                (&mut cell.style.borders.left, &source.style.borders.left),
                (
                    &mut cell.style.borders.diagonal_down,
                    &source.style.borders.diagonal_down,
                ),
                (
                    &mut cell.style.borders.diagonal_up,
                    &source.style.borders.diagonal_up,
                ),
            ] {
                if let (Some(actual), Some(original)) = (actual, original) {
                    if original.color.len() == 9
                        && word_color(&actual.color) == word_color(&original.color)
                    {
                        actual.color = original.color.clone();
                    }
                }
            }
        }
    }
    for (column, source) in imported.columns.iter_mut().zip(&saved.columns) {
        column.id = source.id.clone();
    }
    imported.merged_ranges = saved.merged_ranges.clone();
    Ok(())
}
fn word_color(value: &str) -> Option<String> {
    let value = value.strip_prefix('#')?;
    if !value.chars().all(|character| character.is_ascii_hexdigit()) {
        return None;
    }
    match value.len() {
        3 => Some(
            value
                .chars()
                .flat_map(|character| [character, character])
                .collect(),
        ),
        6 | 8 => Some(value[..6].to_ascii_lowercase()),
        _ => None,
    }
}
pub fn validate_export(table: &TableBlock) -> Result<(), DocxError> {
    for cell in table.rows.iter().flat_map(|row| &row.cells) {
        if let Some(fill) = &cell.style.fill_color {
            if word_color(fill).is_none() {
                return Err(DocxError::UnsupportedTableStyle(format!(
                    "单元格 {} 的填充颜色 {fill}",
                    cell.id
                )));
            }
        }
        if cell
            .style
            .horizontal_align
            .as_ref()
            .is_some_and(|value| !["left", "center", "right", "justify"].contains(&value.as_str()))
            || cell
                .style
                .vertical_align
                .as_ref()
                .is_some_and(|value| !["top", "middle", "bottom"].contains(&value.as_str()))
        {
            return Err(DocxError::UnsupportedTableStyle(format!(
                "单元格 {} 的对齐方式",
                cell.id
            )));
        }
    }
    Ok(())
}
