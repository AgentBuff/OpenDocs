//! 解析 `word/styles.xml`：文档默认值 + 具名段落和字符样式。

use std::collections::HashMap;

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::props::{ParaProps, TextProps};
use crate::xml::{attr, local_name, read_para_props, read_text_props, skip_subtree};
use crate::DocxError;

/// 一条具名样式。
#[derive(Debug, Clone, Default)]
pub struct NamedStyle {
    pub name: Option<String>,
    pub based_on: Option<String>,
    pub para: ParaProps,
    pub text: TextProps,
}

/// 整份样式表。
#[derive(Debug, Clone, Default)]
pub struct StyleSheet {
    pub default_para: ParaProps,
    pub default_text: TextProps,
    pub styles: HashMap<String, NamedStyle>,
    characters: HashMap<String, NamedStyle>,
}

impl StyleSheet {
    /// 解析出某个具名样式在继承链展开后的完整声明。
    ///
    /// `w:basedOn` 可以串成一条链，这里自底向上展开。为防御构造错误的文档里出现
    /// 环状继承，最多向上追溯 [`MAX_INHERITANCE_DEPTH`] 层。
    pub fn resolve_named(&self, style_id: &str) -> (ParaProps, TextProps) {
        let chain = Self::inheritance(&self.styles, style_id);
        // chain 是「子 → 父」顺序，合并要从父开始，故反向遍历。
        let mut para = ParaProps::default();
        let mut text = TextProps::default();
        for style in chain.iter().rev() {
            para = para.merge(&style.para);
            text = text.merge(&style.text);
        }
        (para, text)
    }

    fn inheritance<'a>(styles: &'a HashMap<String, NamedStyle>, id: &str) -> Vec<&'a NamedStyle> {
        let mut chain: Vec<&NamedStyle> = Vec::new();
        let mut cursor = styles.get(id);
        while let Some(current) = cursor {
            if chain.len() >= MAX_INHERITANCE_DEPTH
                || chain.iter().any(|&style| std::ptr::eq(style, current))
            {
                break;
            }
            chain.push(current);
            cursor = current
                .based_on
                .as_ref()
                .and_then(|parent| styles.get(parent));
        }
        chain
    }

    /// Document and paragraph defaults precede the character style. Direct
    /// formatting wins regardless of the order of siblings inside w:rPr.
    pub fn resolve_run(&self, base: &TextProps, direct: &TextProps) -> TextProps {
        let Some(id) = direct.character_style.as_deref() else {
            return base.merge(direct);
        };
        let mut text = base.clone();
        for style in Self::inheritance(&self.characters, id).into_iter().rev() {
            let mut layer = style.text.clone();
            // In style definitions these switches toggle inherited formatting.
            // In the run itself they are absolute, including explicit false.
            fn toggle(inherited: Option<bool>, value: Option<bool>) -> Option<bool> {
                value
                    .filter(|&enabled| enabled)
                    .map(|_| !inherited.unwrap_or(false))
            }
            layer.bold = toggle(text.bold, layer.bold);
            layer.italic = toggle(text.italic, layer.italic);
            layer.small_caps = toggle(text.small_caps, layer.small_caps);
            layer.caps = toggle(text.caps, layer.caps);
            layer.strikethrough = toggle(text.strikethrough, layer.strikethrough);
            text = text.merge(&layer);
        }
        text.merge(direct)
    }

    /// 判断段落是否属于大纲标题并返回 1..=9 级别。
    ///
    /// 优先级：
    /// 1. 只根据继承的样式推断标题。段落直接指定的大纲级别单独保留。
    /// 2. 排除目录标题/目录项样式（`TOC`、`TOC 标题`、`TOC1..9`）；
    /// 3. 样式链解析出的 `w:outlineLvl`（`0..=8`）；
    /// 4. 具名样式 ID/名称本身是标准标题（`Heading1..9` / `heading 1..9` / `标题 1..9` / `標題一..九`）；
    /// 5. 继承链（`basedOn`）指向标准标题：即使 LibreOffice 在 `.doc -> .docx` 转换时给自定义
    ///    企业标题样式（如 `营业厅1` basedOn `Heading1`）补了 `outlineLvl=9`，只要它仍挂着大纲编号
    ///    或 TOC 书签，就还原其真实标题层级，避免整篇报告的大纲目录全部缺失。
    pub fn heading_level(
        &self,
        style_id: Option<&str>,
        resolved_outline_lvl: Option<u8>,
        has_toc_bookmark: bool,
        has_active_outline_num: bool,
    ) -> Option<u8> {
        if let Some(id) = style_id {
            if is_toc_style(id, self.styles.get(id).and_then(|s| s.name.as_deref())) {
                return None;
            }
        }
        if let Some(lvl) = resolved_outline_lvl.filter(|lvl| *lvl <= 8) {
            return Some(lvl + 1);
        }
        let style_id = style_id?;
        if let Some(lvl) = parse_heading_identifier(style_id).or_else(|| {
            self.styles
                .get(style_id)
                .and_then(|s| s.name.as_deref())
                .and_then(parse_heading_identifier)
        }) {
            return Some(lvl);
        }

        // 沿 basedOn 链向上寻找标准 Heading 祖先。
        let mut cursor = self
            .styles
            .get(style_id)
            .and_then(|s| s.based_on.as_deref());
        let mut seen = vec![style_id];
        let mut ancestor_level = None;
        while let Some(id) = cursor {
            if seen.contains(&id) || seen.len() >= MAX_INHERITANCE_DEPTH {
                break;
            }
            seen.push(id);
            if let Some(lvl) = parse_heading_identifier(id).or_else(|| {
                self.styles
                    .get(id)
                    .and_then(|s| s.name.as_deref())
                    .and_then(parse_heading_identifier)
            }) {
                ancestor_level = Some(lvl);
                break;
            }
            cursor = self.styles.get(id).and_then(|s| s.based_on.as_deref());
        }

        if let Some(lvl) = ancestor_level {
            if resolved_outline_lvl != Some(9) || has_toc_bookmark || has_active_outline_num {
                return Some(lvl);
            }
        }
        None
    }
}

fn is_toc_style(style_id: &str, style_name: Option<&str>) -> bool {
    let check = |s: &str| {
        let lower = s.trim().to_ascii_lowercase();
        lower == "toc"
            || lower.starts_with("toc ")
            || lower.starts_with("tocheading")
            || (lower.starts_with("toc")
                && lower.len() == 4
                && lower.as_bytes()[3].is_ascii_digit())
    };
    check(style_id) || style_name.is_some_and(check)
}

fn parse_heading_identifier(raw: &str) -> Option<u8> {
    let trimmed = raw.trim();
    let lower = trimmed.to_ascii_lowercase();
    for prefix in ["heading ", "heading"] {
        if let Some(rest) = lower.strip_prefix(prefix) {
            if let Ok(lvl) = rest.trim().parse::<u8>() {
                if (1..=9).contains(&lvl) {
                    return Some(lvl);
                }
            }
        }
    }
    for prefix in ["标题", "標題"] {
        if let Some(rest) = trimmed.strip_prefix(prefix) {
            let rest = rest.trim();
            if let Ok(lvl) = rest.parse::<u8>() {
                if (1..=9).contains(&lvl) {
                    return Some(lvl);
                }
            }
            return match rest {
                "一" => Some(1),
                "二" => Some(2),
                "三" => Some(3),
                "四" => Some(4),
                "五" => Some(5),
                "六" => Some(6),
                "七" => Some(7),
                "八" => Some(8),
                "九" => Some(9),
                _ => None,
            };
        }
    }
    None
}

const MAX_INHERITANCE_DEPTH: usize = 16;

pub fn parse_styles(xml: &str) -> Result<StyleSheet, DocxError> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);

    let mut sheet = StyleSheet::default();

    loop {
        match reader.read_event()? {
            Event::Start(e) => match local_name(&e).as_slice() {
                b"docDefaults" | b"styles" => {} // 继续下探
                b"rPrDefault" => {
                    // 内层可能直接就是 w:rPr，也可能是空的 rPrDefault。
                    if let Some(props) = read_nested_rpr(&mut reader)? {
                        sheet.default_text = props;
                    }
                }
                b"pPrDefault" => {
                    if let Some((para, text)) = read_nested_ppr(&mut reader)? {
                        sheet.default_para = para;
                        sheet.default_text = sheet.default_text.merge(&text);
                    }
                }
                b"style" => {
                    let style_type = attr(&e, "type");
                    let style_id = attr(&e, "styleId");
                    let parsed = read_style_body(&mut reader)?;
                    if let Some(id) = style_id {
                        match style_type.as_deref() {
                            Some("paragraph") => {
                                sheet.styles.insert(id, parsed);
                            }
                            Some("character") => {
                                sheet.characters.insert(id, parsed);
                            }
                            _ => {}
                        }
                    }
                }
                _ => skip_subtree(&mut reader, &e)?,
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(sheet)
}

/// 读取 `w:rPrDefault` 内部包裹的 `w:rPr`。
fn read_nested_rpr(reader: &mut Reader<&[u8]>) -> Result<Option<TextProps>, DocxError> {
    let mut found = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"rPr" => found = Some(read_text_props(reader)?),
            Event::Start(e) => skip_subtree(reader, &e)?,
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:rPrDefault")),
            _ => {}
        }
    }
    Ok(found)
}

/// 读取 `w:pPrDefault` 内部包裹的 `w:pPr`。
fn read_nested_ppr(
    reader: &mut Reader<&[u8]>,
) -> Result<Option<(ParaProps, TextProps)>, DocxError> {
    let mut found = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"pPr" => found = Some(read_para_props(reader)?),
            Event::Start(e) => skip_subtree(reader, &e)?,
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:pPrDefault")),
            _ => {}
        }
    }
    Ok(found)
}

/// 读取一条 `w:style` 的内容。
fn read_style_body(reader: &mut Reader<&[u8]>) -> Result<NamedStyle, DocxError> {
    let mut style = NamedStyle::default();
    loop {
        match reader.read_event()? {
            Event::Empty(e) => match local_name(&e).as_slice() {
                b"name" => style.name = attr(&e, "val"),
                b"basedOn" => style.based_on = attr(&e, "val"),
                _ => {}
            },
            Event::Start(e) => match local_name(&e).as_slice() {
                b"name" => {
                    style.name = attr(&e, "val");
                    skip_subtree(reader, &e)?;
                }
                b"pPr" => {
                    let (para, mark_text) = read_para_props(reader)?;
                    style.para = style.para.merge(&para);
                    style.text = style.text.merge(&mark_text);
                }
                b"rPr" => {
                    let text = read_text_props(reader)?;
                    style.text = style.text.merge(&text);
                }
                b"basedOn" => {
                    style.based_on = attr(&e, "val");
                    skip_subtree(reader, &e)?;
                }
                _ => skip_subtree(reader, &e)?,
            },
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:style")),
            _ => {}
        }
    }
    Ok(style)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::props::Alignment;

    const XML: &str = r#"<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Base">
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:rPr><w:b/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Derived">
    <w:basedOn w:val="Base"/>
    <w:rPr><w:sz w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="Ignored">
    <w:rPr><w:i/></w:rPr>
  </w:style>
</w:styles>"#;

    #[test]
    fn parses_document_defaults() {
        let sheet = parse_styles(XML).unwrap();
        assert_eq!(sheet.default_text.font_size, Some(11.0), "22 半磅 = 11 磅");
        assert_eq!(
            sheet.default_text.western_font_family.as_deref(),
            Some("Calibri")
        );
        assert_eq!(sheet.default_para.space_after, Some(8.0), "160 twip = 8 磅");
        assert_eq!(
            sheet.default_para.line_height,
            Some(oo_schema::LineHeight::Multiple(1.15))
        );
    }

    #[test]
    fn character_styles_are_isolated_from_paragraph_and_heading_resolution() {
        let sheet = parse_styles(XML).unwrap();
        assert!(sheet.styles.contains_key("Base"));
        assert!(sheet.styles.contains_key("Derived"));
        assert_eq!(sheet.characters["Ignored"].text.italic, Some(true));
        assert!(!sheet.characters.contains_key("Base"));
        assert!(
            !sheet.styles.contains_key("Ignored"),
            "字符样式不应进入段落样式表"
        );
    }

    #[test]
    fn based_on_chain_is_flattened_child_wins() {
        let sheet = parse_styles(XML).unwrap();
        let (para, text) = sheet.resolve_named("Derived");
        assert_eq!(
            para.alignment,
            Some(Alignment::Center),
            "应继承父样式的对齐"
        );
        assert_eq!(text.bold, Some(true), "应继承父样式的加粗");
        assert_eq!(text.font_size, Some(16.0), "自身声明的字号应生效");
    }

    #[test]
    fn unknown_style_id_resolves_to_empty() {
        let sheet = parse_styles(XML).unwrap();
        let (para, text) = sheet.resolve_named("NoSuchStyle");
        assert_eq!(para, ParaProps::default());
        assert_eq!(text, TextProps::default());
    }
}
