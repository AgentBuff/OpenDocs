//! Native numbering definitions and instances. Numbering stays out of the paragraph text.
use oo_document::lists::{bullet, positions};
use oo_schema::{
    DocumentModel, ListAlignment, ListFormat, ListKind, ListLevel, ListMarker, ListSuffix,
};
use std::collections::HashMap;
use std::fmt::Write;

use crate::numbering::NumberingLevel;

const MARKERS: [ListMarker; 14] = {
    use ListMarker::*;
    [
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
    ]
};

fn definition(kind: ListKind, marker: Option<ListMarker>, level: u8) -> (&'static str, String) {
    use ListMarker::*;
    if kind == ListKind::Bullet {
        return ("bullet", bullet(marker).into());
    }
    let n = format!("%{}", level + 1);
    match marker {
        Some(DecimalParen) => ("decimal", format!("{n})")),
        Some(DecimalParentheses) => ("decimal", format!("({n})")),
        Some(Chinese) => ("chineseCounting", format!("{n}、")),
        Some(ChineseParentheses) => ("chineseCounting", format!("（{n}）")),
        Some(UpperAlpha) => ("upperLetter", format!("{n}.")),
        Some(LowerAlpha) => ("lowerLetter", format!("{n}.")),
        Some(Circled) => ("decimalEnclosedCircle", n),
        _ => ("decimal", format!("{n}.")),
    }
}

pub fn marker(level: &NumberingLevel, depth: u8) -> Option<ListMarker> {
    let fmt = match level.num_fmt.as_str() {
        "chineseCountingThousand" => "chineseCounting",
        other => other,
    };
    MARKERS.into_iter().find(|&m| {
        let (format, text) = definition(m.kind(), Some(m), depth.min(8));
        fmt == format && level.lvl_text == text
    })
}

pub struct ExportNumbering<'a> {
    pub ids: HashMap<&'a str, usize>,
    pub xml: String,
}

pub fn export(doc: &DocumentModel) -> ExportNumbering<'_> {
    let positions = positions(doc);
    let mut ids = HashMap::new();
    let mut definitions = Vec::new();
    let mut indices = HashMap::new();
    let mut instances = HashMap::new();
    let mut nums = String::new();
    for block in &doc.blocks {
        let Some(pos) = positions.get(block.id.as_str()) else {
            continue;
        };
        let next_id = instances.len() + 1;
        let id = instances.entry(pos.first).or_insert_with(|| {
            let key = (pos.list.kind, pos.list.marker, pos.list.levels.as_deref());
            let index=*indices.entry(key).or_insert_with(|| {
                definitions.push(key);
                definitions.len()-1
            });
            if let Some(levels)=key.2{
                let _=write!(nums,r#"<w:num w:numId="{next_id}"><w:abstractNumId w:val="{index}"/>"#);
                for (depth,l) in levels.iter().enumerate(){
                    let _=write!(nums,r#"<w:lvlOverride w:ilvl="{depth}"><w:startOverride w:val="{}"/></w:lvlOverride>"#,l.start);
                }
                nums.push_str("</w:num>");
                return next_id
            }
            // Separate numIds alone still continue a previous run in LibreOffice.
            let level = pos.list.level.min(8);
            let _ = write!(
                nums,
                r#"<w:num w:numId="{next_id}"><w:abstractNumId w:val="{index}"/><w:lvlOverride w:ilvl="{level}"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#
            );
            next_id
        });
        ids.insert(block.id.as_str(), *id);
    }
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
    );
    for (index, (kind, marker, levels)) in definitions.into_iter().enumerate() {
        if let Some(levels) = levels {
            let _ = write!(
                xml,
                r#"<w:abstractNum w:abstractNumId="{index}"><w:multiLevelType w:val="multilevel"/>"#
            );
            for (depth, l) in levels.iter().enumerate() {
                write_level(&mut xml, depth, l);
            }
            xml.push_str("</w:abstractNum>");
            continue;
        }
        let _ = write!(
            xml,
            r#"<w:abstractNum w:abstractNumId="{index}"><w:multiLevelType w:val="hybridMultilevel"/>"#
        );
        for level in 0..9 {
            let indent = 360 * (usize::from(level) + 1);
            let (fmt, text) = definition(kind, marker, level);
            let _ = write!(
                xml,
                r#"<w:lvl w:ilvl="{level}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{indent}" w:hanging="360"/></w:pPr></w:lvl>"#
            );
        }
        xml.push_str("</w:abstractNum>");
    }
    xml.push_str(&nums);
    xml.push_str("</w:numbering>");
    ExportNumbering { ids, xml }
}

fn write_level(xml: &mut String, depth: usize, l: &ListLevel) {
    let format = serde_json::to_value(l.format).unwrap();
    let align = serde_json::to_value(l.align).unwrap();
    let suffix = serde_json::to_value(l.suffix).unwrap();
    let _ = write!(
        xml,
        r#"<w:lvl w:ilvl="{depth}"><w:start w:val="{}"/><w:numFmt w:val={format}/>"#,
        l.start
    );
    if l.legal {
        xml.push_str("<w:isLgl/>");
    }
    let _ = write!(
        xml,
        r#"<w:suff w:val={suffix}/><w:lvlText w:val="{}"/><w:lvlJc w:val={align}/><w:pPr>"#,
        crate::xml_escape(&l.pattern)
    );
    if let Some(tab) = l.tab {
        let _ = write!(
            xml,
            r#"<w:tabs><w:tab w:val="num" w:pos="{tab}"/></w:tabs>"#
        );
    }
    let attr = if l.text_indent >= l.indent {
        "hanging"
    } else {
        "firstLine"
    };
    let _ = write!(
        xml,
        r#"<w:ind w:left="{}" w:{attr}="{}"/></w:pPr><w:rPr>"#,
        l.text_indent,
        l.text_indent.abs_diff(l.indent)
    );
    if let Some(font) = &l.font {
        let _ = write!(
            xml,
            r#"<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}"/>"#
        );
    }
    if l.bold {
        xml.push_str("<w:b/>");
    }
    if l.italic {
        xml.push_str("<w:i/>");
    }
    if let Some(color) = &l.color {
        let _ = write!(
            xml,
            r#"<w:color w:val="{}"/>"#,
            color.trim_start_matches('#')
        );
    }
    if let Some(size) = l.size_pt {
        let _ = write!(xml, r#"<w:sz w:val="{}"/>"#, size * 2);
    }
    xml.push_str("</w:rPr></w:lvl>");
}

// Writer may encode a Unicode bullet as a private-use character in a
// legacy symbol font. Do not rewrite arbitrary private-use text or fonts.
fn normalize_symbol(l: &mut ListLevel) {
    if l.format != ListFormat::Bullet {
        return;
    }
    let Some(font) = &l.font else { return };
    let original = match (font.as_str(), l.pattern.as_str()) {
        ("Wingdings", "\u{f06c}") => "●",
        ("Wingdings", "\u{f0d8}") => "➢",
        ("Wingdings 2", "\u{f081}") => "○",
        ("Wingdings 2", "\u{f0f8}") => "※",
        ("Monotype Sorts", "\u{f046}") => "✦",
        _ => return,
    };
    l.font = None;
    l.pattern = original.into();
}
pub fn import(
    table: &crate::numbering::NumberingTable,
    id: &str,
    depth: u8,
) -> Option<oo_schema::ListPresentation> {
    if depth >= 9 {
        return None;
    }
    // Old fixed-marker lists are emitted as hybridMultilevel. Keep their
    // canonical representation when all nine levels repeat the same marker.
    let first = table.resolve(id, 0)?.level;
    let fixed = (0..9).all(|i| {
        table.resolve(id, i).is_some_and(|r| {
            let l = r.level;
            let kind = l.kind().list_kind().unwrap_or(ListKind::Ordered);
            let (fmt, pattern) = definition(kind, marker(first, 0), i);
            l.num_fmt == fmt
                && l.lvl_text == pattern
                && r.start == 1
                && l.indent_left.map(|ind| ind.to_pt(12.)) == Some(18. * (i as f32 + 1.))
                && !l.legal
                && l.suffix == ListSuffix::Tab
                && l.tab.is_none()
                && l.align == ListAlignment::Left
                && l.font.is_none()
                && l.color.is_none()
                && !l.bold
                && !l.italic
                && l.size_pt.is_none()
        })
    });
    if fixed {
        return None;
    }
    let mut levels = Vec::with_capacity(9);
    for i in 0..9 {
        let r = table.resolve(id, i)?;
        let level = r.level;
        let fmt = match level.num_fmt.as_str() {
            "chineseCountingThousand" => "chineseCounting",
            s => s,
        };
        let format: ListFormat =
            serde_json::from_value(serde_json::Value::String(fmt.into())).ok()?;
        let text_indent = (level.indent_left?.to_pt(12.) * 20.).round() as u16;
        let indent =
            (text_indent as f32 - level.indent_hanging_pt.unwrap_or_default() * 20.).round() as u16;
        let mut l = ListLevel {
            format,
            pattern: level.lvl_text.clone(),
            start: r.start.try_into().ok()?,
            legal: level.legal,
            align: level.align,
            suffix: level.suffix,
            indent,
            text_indent,
            tab: level.tab,
            font: level.font.clone(),
            size_pt: level.size_pt,
            color: level.color.clone(),
            bold: level.bold,
            italic: level.italic,
        };
        normalize_symbol(&mut l);
        if !l.valid(i as usize) {
            return None;
        }
        levels.push(l);
    }
    let kind = if levels.iter().all(|l| l.format == ListFormat::Bullet) {
        ListKind::Bullet
    } else {
        ListKind::Ordered
    };
    Some(oo_schema::ListPresentation {
        continue_previous: false,
        kind,
        level: depth,
        marker: None,
        levels: Some(Box::new(levels.try_into().ok()?)),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn only_normalize_known_bullet_and_font_pairs() {
        for (font, code, text) in [
            ("Monotype Sorts", '\u{f046}', "✦"),
            ("Wingdings 2", '\u{f081}', "○"),
            ("Wingdings 2", '\u{f0f8}', "※"),
            ("Wingdings", '\u{f06c}', "●"),
            ("Wingdings", '\u{f0d8}', "➢"),
        ] {
            let mut l = ListLevel {
                format: ListFormat::Bullet,
                pattern: code.to_string(),
                font: Some("Custom".into()),
                start: 1,
                legal: false,
                align: ListAlignment::Left,
                suffix: ListSuffix::Tab,
                indent: 0,
                text_indent: 335,
                tab: None,
                size_pt: None,
                bold: false,
                italic: false,
                color: None,
            };
            normalize_symbol(&mut l);
            assert_eq!(l.pattern, code.to_string());
            l.font = Some(font.into());
            normalize_symbol(&mut l);
            assert_eq!(l.pattern, text);
            assert_eq!(l.font, None);
        }
    }
}
