//! 解析 `word/numbering.xml`：把 Word 列表编号定义映射到 canonical 列表语义，
//! 并为多级标题编号计算可还原的层级前缀（如 `1. `、`4.1. `）。

use std::collections::HashMap;

use oo_schema::ListKind;
use quick_xml::events::Event;
use quick_xml::Reader;

use crate::props::{twips_to_pt, IndentSpec};
use crate::xml::{attr, attr_f32, end_local_name, local_name, skip_subtree};
use crate::DocxError;

#[derive(Debug, Clone, PartialEq)]
pub struct NumberingLevel {
    pub num_fmt: String,
    pub lvl_text: String,
    pub start: u32,
    pub indent_left: Option<IndentSpec>,
    pub indent_hanging_pt: Option<f32>,
    pub legal: bool,
    pub align: oo_schema::ListAlignment,
    pub suffix: oo_schema::ListSuffix,
    pub tab: Option<u16>,
    pub font: Option<String>,
    pub color: Option<String>,
    pub size_pt: Option<u8>,
    pub bold: bool,
    pub italic: bool,
}

impl Default for NumberingLevel {
    fn default() -> Self {
        Self {
            num_fmt: String::new(),
            lvl_text: String::new(),
            start: 1,
            indent_left: None,
            indent_hanging_pt: None,
            legal: false,
            align: oo_schema::ListAlignment::Left,
            suffix: oo_schema::ListSuffix::Tab,
            tab: None,
            font: None,
            color: None,
            size_pt: None,
            bold: false,
            italic: false,
        }
    }
}

impl NumberingLevel {
    pub fn kind(&self) -> NumberingKind {
        match self.num_fmt.as_str() {
            "" | "none" => NumberingKind::None,
            "bullet" => NumberingKind::Bullet,
            _ => NumberingKind::Ordered,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NumberingKind {
    None,
    Bullet,
    Ordered,
}

impl NumberingKind {
    pub fn list_kind(self) -> Option<ListKind> {
        match self {
            Self::Bullet => Some(ListKind::Bullet),
            Self::Ordered => Some(ListKind::Ordered),
            Self::None => None,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct NumberingInstance {
    pub abstract_num_id: String,
    pub start_overrides: HashMap<u8, u32>,
}

#[derive(Debug, Clone, Default)]
pub struct NumberingTable {
    pub abstract_nums: HashMap<String, HashMap<u8, NumberingLevel>>,
    pub nums: HashMap<String, NumberingInstance>,
}

impl NumberingTable {
    pub fn resolve(&self, num_id: &str, ilvl: u8) -> Option<ResolvedLevel<'_>> {
        if num_id == "0" {
            return None;
        }
        let instance = self.nums.get(num_id)?;
        let levels = self.abstract_nums.get(&instance.abstract_num_id)?;
        let level = levels.get(&ilvl)?;
        let start = instance
            .start_overrides
            .get(&ilvl)
            .copied()
            .unwrap_or(level.start);
        Some(ResolvedLevel {
            abstract_num_id: &instance.abstract_num_id,
            level,
            start,
        })
    }

    pub fn is_empty(&self) -> bool {
        self.nums.is_empty() && self.abstract_nums.is_empty()
    }
}

#[derive(Debug, Clone, Copy)]
pub struct ResolvedLevel<'a> {
    pub abstract_num_id: &'a str,
    pub level: &'a NumberingLevel,
    pub start: u32,
}

/// 跟踪单个文档解析过程中的多级列表计数器，供有序标题渲染前缀（如 `4.1. `）。
#[derive(Debug, Default)]
pub struct NumberingCounters {
    last_list: Option<String>,
    paragraph_gap: bool,
    /// `num_id -> [counter; 9]`（`None` 表示该层级尚未开始）。
    counters: HashMap<String, [Option<u32>; 9]>,
}

impl NumberingCounters {
    pub fn continues_list(&mut self, id: Option<&str>) -> bool {
        if let Some(id) = id {
            let resume = self.paragraph_gap && self.last_list.as_deref() == Some(id);
            self.last_list = Some(id.to_owned());
            self.paragraph_gap = false;
            resume
        } else {
            self.paragraph_gap = true;
            false
        }
    }

    /// 推进 `(num_id, ilvl)` 的计数并返回按 `lvlText` 格式化后的编号前缀（不含尾随空白）。
    pub fn next_label(&mut self, table: &NumberingTable, num_id: &str, ilvl: u8) -> Option<String> {
        let idx = usize::from(ilvl);
        if idx >= 9 {
            return None;
        }
        let resolved = table.resolve(num_id, ilvl)?;
        if resolved.level.kind() != NumberingKind::Ordered {
            return None;
        }

        let entry = self.counters.entry(num_id.to_string()).or_insert([None; 9]);
        let next_val = match entry[idx] {
            Some(current) => current.saturating_add(1),
            None => resolved.start,
        };
        entry[idx] = Some(next_val);
        // 高层级推进时，重置所有更深层级的计数。
        entry[idx + 1..].fill(None);
        // 确保引用到的父层级至少有其起始值（如直接从 1.1 开始时父级为 1）。
        for (parent, value) in entry[..idx].iter_mut().enumerate() {
            if value.is_none() {
                let parent_start = table
                    .resolve(num_id, parent as u8)
                    .map(|p| p.start)
                    .unwrap_or(1);
                *value = Some(parent_start);
            }
        }

        let template = resolved.level.lvl_text.as_str();
        if template.is_empty() {
            return Some(format!(
                "{}.",
                format_counter(next_val, &resolved.level.num_fmt)
            ));
        }

        let mut rendered = String::with_capacity(template.len() + 8);
        let bytes = template.as_bytes();
        let mut i = 0;
        while i < bytes.len() {
            if bytes[i] == b'%' && i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit() {
                let level_one_based = (bytes[i + 1] - b'0') as usize;
                if (1..=9).contains(&level_one_based) {
                    let target = level_one_based - 1;
                    let val = entry[target].unwrap_or(1);
                    let fmt = table
                        .resolve(num_id, target as u8)
                        .map(|r| r.level.num_fmt.as_str())
                        .unwrap_or("decimal");
                    rendered.push_str(&format_counter(val, fmt));
                    i += 2;
                    continue;
                }
            }
            if let Some(ch) = template[i..].chars().next() {
                rendered.push(ch);
                i += ch.len_utf8();
            } else {
                break;
            }
        }
        let trimmed = rendered.trim();
        if trimmed.is_empty() {
            None
        } else {
            Some(trimmed.to_string())
        }
    }
}

fn format_counter(value: u32, num_fmt: &str) -> String {
    match num_fmt {
        "lowerLetter" => alpha_counter(value, false),
        "upperLetter" => alpha_counter(value, true),
        "lowerRoman" => roman_counter(value).to_ascii_lowercase(),
        "upperRoman" => roman_counter(value),
        "chineseCounting" | "chineseCountingThousand" | "ideographTraditional" => {
            chinese_counter(value)
        }
        _ => value.to_string(),
    }
}

fn alpha_counter(mut value: u32, upper: bool) -> String {
    if value == 0 {
        return "0".into();
    }
    let base = if upper { b'A' } else { b'a' };
    let mut chars = Vec::new();
    while value > 0 {
        let rem = ((value - 1) % 26) as u8;
        chars.push((base + rem) as char);
        value = (value - 1) / 26;
    }
    chars.into_iter().rev().collect()
}

fn roman_counter(mut value: u32) -> String {
    if value == 0 {
        return "0".into();
    }
    let table = [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ];
    let mut out = String::new();
    for (num, sym) in table {
        while value >= num {
            out.push_str(sym);
            value -= num;
        }
    }
    out
}

fn chinese_counter(value: u32) -> String {
    const DIGITS: [&str; 10] = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
    match value {
        0..=9 => DIGITS[value as usize].into(),
        10 => "十".into(),
        11..=19 => format!("十{}", DIGITS[(value - 10) as usize]),
        20..=99 => {
            let tens = (value / 10) as usize;
            let ones = (value % 10) as usize;
            if ones == 0 {
                format!("{}十", DIGITS[tens])
            } else {
                format!("{}十{}", DIGITS[tens], DIGITS[ones])
            }
        }
        _ => value.to_string(),
    }
}

pub fn parse_numbering(xml: &str) -> Result<NumberingTable, DocxError> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);
    let mut table = NumberingTable::default();

    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                b"numbering" => {}
                b"abstractNum" => {
                    let id = attr(&e, "abstractNumId");
                    let levels = read_abstract_num(&mut reader)?;
                    if let Some(id) = id {
                        table.abstract_nums.insert(id, levels);
                    }
                }
                b"num" => {
                    let id = attr(&e, "numId");
                    let instance = read_num(&mut reader)?;
                    if let Some(id) = id {
                        if !instance.abstract_num_id.is_empty() {
                            table.nums.insert(id, instance);
                        }
                    }
                }
                _ => skip_subtree(&mut reader, &e)?,
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(table)
}

fn read_abstract_num(reader: &mut Reader<&[u8]>) -> Result<HashMap<u8, NumberingLevel>, DocxError> {
    let mut levels = HashMap::new();
    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                b"lvl" => {
                    let ilvl = attr(&e, "ilvl").and_then(|v| v.parse::<u8>().ok());
                    let level = read_lvl(reader)?;
                    if let Some(ilvl) = ilvl {
                        levels.insert(ilvl, level);
                    }
                }
                _ => skip_subtree(reader, &e)?,
            },
            Event::End(e) if end_local_name(&e) == b"abstractNum" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:abstractNum")),
            _ => {}
        }
    }
    Ok(levels)
}

fn read_lvl(reader: &mut Reader<&[u8]>) -> Result<NumberingLevel, DocxError> {
    let mut level = NumberingLevel::default();
    loop {
        match reader.read_event()? {
            Event::Empty(e) => apply_lvl_prop(&mut level, &e),
            Event::Start(e) => match local_name(&e).as_slice() {
                b"pPr" | b"rPr" => read_lvl_ppr(reader, &mut level)?,

                _ => {
                    apply_lvl_prop(&mut level, &e);
                    skip_subtree(reader, &e)?;
                }
            },
            Event::End(e) if end_local_name(&e) == b"lvl" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:lvl")),
            _ => {}
        }
    }
    Ok(level)
}

fn read_lvl_ppr(reader: &mut Reader<&[u8]>, level: &mut NumberingLevel) -> Result<(), DocxError> {
    loop {
        match reader.read_event()? {
            Event::Empty(e) => apply_lvl_ind(level, &e),
            Event::Start(e) => {
                if local_name(&e) == b"tabs" {
                    continue;
                }
                apply_lvl_ind(level, &e);
                skip_subtree(reader, &e)?;
            }
            Event::End(e) if matches!(end_local_name(&e).as_slice(), b"pPr" | b"rPr") => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:lvl/w:pPr")),
            _ => {}
        }
    }
    Ok(())
}

fn apply_lvl_ind(level: &mut NumberingLevel, e: &quick_xml::events::BytesStart<'_>) {
    let val = attr(e, "val").unwrap_or_default();
    match local_name(e).as_slice() {
        b"tab" if val == "num" => level.tab = attr(e, "pos").and_then(|s| s.parse().ok()),
        b"b" => level.bold = !matches!(val.as_str(), "0" | "false" | "off"),
        b"i" => level.italic = !matches!(val.as_str(), "0" | "false" | "off"),
        b"rFonts" => level.font = attr(e, "ascii").or_else(|| attr(e, "eastAsia")),
        b"sz" => level.size_pt = val.parse::<u8>().ok().map(|n| n / 2),
        b"color" if val.len() == 6 => level.color = Some(format!("#{val}")),
        _ => {}
    }
    if local_name(e).as_slice() == b"ind" {
        if let Some(left) = attr_f32(e, "left").or_else(|| attr_f32(e, "start")) {
            level.indent_left = Some(IndentSpec::Pt(twips_to_pt(left)));
        }
        if let Some(first) = attr_f32(e, "firstLine") {
            level.indent_hanging_pt = Some(-twips_to_pt(first));
        }
        if let Some(hanging) = attr_f32(e, "hanging") {
            level.indent_hanging_pt = Some(twips_to_pt(hanging));
        }
    }
}

fn apply_lvl_prop(level: &mut NumberingLevel, e: &quick_xml::events::BytesStart<'_>) {
    match local_name(e).as_slice() {
        b"start" => {
            if let Some(v) = attr(e, "val").and_then(|s| s.parse::<u32>().ok()) {
                level.start = v;
            }
        }
        b"isLgl" => level.legal = !matches!(attr(e, "val").as_deref(), Some("0" | "false" | "off")),
        b"suff" => {
            level.suffix = match attr(e, "val").as_deref() {
                Some("space") => oo_schema::ListSuffix::Space,
                Some("nothing") => oo_schema::ListSuffix::Nothing,
                _ => oo_schema::ListSuffix::Tab,
            }
        }
        b"lvlJc" => {
            level.align = match attr(e, "val").as_deref() {
                Some("right" | "end") => oo_schema::ListAlignment::Right,
                Some("center") => oo_schema::ListAlignment::Center,
                _ => oo_schema::ListAlignment::Left,
            }
        }
        b"numFmt" => {
            if let Some(v) = attr(e, "val") {
                level.num_fmt = v;
            }
        }
        b"lvlText" => {
            if let Some(v) = attr(e, "val") {
                level.lvl_text = v;
            }
        }
        _ => {}
    }
}

fn read_num(reader: &mut Reader<&[u8]>) -> Result<NumberingInstance, DocxError> {
    let mut instance = NumberingInstance::default();
    loop {
        match reader.read_event()? {
            Event::Empty(e) => {
                if local_name(&e) == b"abstractNumId" {
                    if let Some(v) = attr(&e, "val") {
                        instance.abstract_num_id = v;
                    }
                }
            }
            Event::Start(e) => match local_name(&e).as_slice() {
                b"abstractNumId" => {
                    if let Some(v) = attr(&e, "val") {
                        instance.abstract_num_id = v;
                    }
                    skip_subtree(reader, &e)?;
                }
                b"lvlOverride" => {
                    let ilvl = attr(&e, "ilvl").and_then(|v| v.parse::<u8>().ok());
                    let start = read_lvl_override(reader)?;
                    if let (Some(ilvl), Some(start)) = (ilvl, start) {
                        instance.start_overrides.insert(ilvl, start);
                    }
                }
                _ => skip_subtree(reader, &e)?,
            },
            Event::End(e) if end_local_name(&e) == b"num" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:num")),
            _ => {}
        }
    }
    Ok(instance)
}

fn read_lvl_override(reader: &mut Reader<&[u8]>) -> Result<Option<u32>, DocxError> {
    let mut start = None;
    loop {
        match reader.read_event()? {
            Event::Empty(e) if local_name(&e) == b"startOverride" => {
                start = attr(&e, "val").and_then(|v| v.parse::<u32>().ok());
            }
            Event::Start(e) => {
                if local_name(&e) == b"startOverride" {
                    start = attr(&e, "val").and_then(|v| v.parse::<u32>().ok());
                }
                skip_subtree(reader, &e)?;
            }
            Event::End(e) if end_local_name(&e) == b"lvlOverride" => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:lvlOverride")),
            _ => {}
        }
    }
    Ok(start)
}

#[cfg(test)]
mod tests {
    use super::*;

    const XML: &str = r#"<?xml version="1.0"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:numFmt w:val="none"/><w:lvlText w:val=""/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="3">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="4">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:start="420" w:hanging="420"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>
  <w:num w:numId="4"><w:abstractNumId w:val="4"/></w:num>
</w:numbering>"#;

    #[test]
    fn parses_numbering_and_formats_multilevel_headings() {
        let table = parse_numbering(XML).unwrap();
        assert_eq!(
            table.resolve("1", 0).unwrap().level.kind(),
            NumberingKind::None
        );
        assert_eq!(
            table.resolve("4", 0).unwrap().level.kind(),
            NumberingKind::Bullet
        );
        assert_eq!(
            table.resolve("3", 0).unwrap().level.kind(),
            NumberingKind::Ordered
        );

        let mut counters = NumberingCounters::default();
        assert_eq!(counters.next_label(&table, "3", 0).as_deref(), Some("1."));
        assert_eq!(counters.next_label(&table, "3", 0).as_deref(), Some("2."));
        assert_eq!(counters.next_label(&table, "3", 1).as_deref(), Some("2.1."));
        assert_eq!(counters.next_label(&table, "3", 1).as_deref(), Some("2.2."));
        assert_eq!(counters.next_label(&table, "3", 0).as_deref(), Some("3."));
        assert_eq!(counters.next_label(&table, "3", 1).as_deref(), Some("3.1."));
    }
}
