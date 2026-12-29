//! quick-xml 之上的一层薄封装，处理 docx XML 的两个共性问题：
//! 命名空间前缀（`w:p` / `p` 都要能匹配）和 `w:rPr`/`w:pPr` 这类属性块的重复解析。

use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::Reader;

use crate::props::{
    parse_alignment, parse_color, parse_highlight, parse_on_off, parse_shading_fill, twips_to_pt,
    FirstLineSpec, IndentSpec, ParaProps, TextProps, VerticalAlign,
};
use crate::DocxError;

/// 取开始标签的本地名（去掉命名空间前缀）。
pub fn local_name(e: &BytesStart<'_>) -> Vec<u8> {
    e.local_name().as_ref().to_vec()
}

/// 取结束标签的本地名。
pub fn end_local_name(e: &BytesEnd<'_>) -> Vec<u8> {
    e.local_name().as_ref().to_vec()
}

/// 按本地名读取属性值。docx 的属性同样带 `w:` 前缀。
pub fn attr(e: &BytesStart<'_>, name: &str) -> Option<String> {
    e.attributes().flatten().find_map(|a| {
        if a.key.local_name().as_ref() == name.as_bytes() {
            a.normalized_value(quick_xml::XmlVersion::Implicit1_0)
                .ok()
                .map(|v| v.into_owned())
        } else {
            None
        }
    })
}

/// 读取属性并解析为浮点数。
pub fn attr_f32(e: &BytesStart<'_>, name: &str) -> Option<f32> {
    attr(e, name)?.trim().parse::<f32>().ok()
}

/// 消费掉当前元素的整个子树。
pub fn skip_subtree(reader: &mut Reader<&[u8]>, e: &BytesStart<'_>) -> Result<(), DocxError> {
    reader.read_to_end(e.name())?;
    Ok(())
}

/// 解析一个 `w:rPr` 块，读到它的结束标签为止。调用时 `w:rPr` 的开始标签已被消费。
pub fn read_text_props(reader: &mut Reader<&[u8]>) -> Result<TextProps, DocxError> {
    let mut props = TextProps::default();
    loop {
        match reader.read_event()? {
            Event::Empty(e) => apply_text_prop(&mut props, &e),
            Event::Start(e) => {
                apply_text_prop(&mut props, &e);
                // 属性元素一般自闭合；带子元素时整体跳过，避免把子元素的结束标签
                // 误当成 w:rPr 的结束而提前退出。
                skip_subtree(reader, &e)?;
            }
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:rPr")),
            _ => {}
        }
    }
    Ok(props)
}

/// 解析一个 `w:pPr` 块，读到它的结束标签为止。
///
/// `w:pPr` 里可以嵌一个 `w:rPr`（段落标记本身的字符格式），它同样是这个段落
/// 默认字符格式的一部分，因此一并返回。
pub fn read_para_props(reader: &mut Reader<&[u8]>) -> Result<(ParaProps, TextProps), DocxError> {
    read_body_props(reader, &mut None)
}

pub fn read_body_props(
    reader: &mut Reader<&[u8]>,
    boundary: &mut Option<crate::document::SectionProperties>,
) -> Result<(ParaProps, TextProps), DocxError> {
    let mut para = ParaProps::default();
    let mut text = TextProps::default();
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"sectPr" => {
                *boundary = Some(crate::document::read_section_properties(reader)?)
            }
            Event::Empty(e) => apply_para_prop(&mut para, &e),
            Event::Start(e) => {
                let name = local_name(&e);
                if name == b"rPr" {
                    text = read_text_props(reader)?;
                } else if name == b"tabs" {
                    read_tabs(reader, &mut para)?;
                } else if name == b"numPr" {
                    read_numbering_props(reader, &mut para)?;
                } else {
                    apply_para_prop(&mut para, &e);
                    skip_subtree(reader, &e)?;
                }
            }
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:pPr")),
            _ => {}
        }
    }
    Ok((para, text))
}

/// 读取 `w:numPr`：列表层级在子元素 `w:ilvl` 上，`w:numPr` 自身只是容器。
///
/// 编号定义（`w:numId` 指向 `numbering.xml` 里的项目符号与编号格式）本模块不解析，
/// 因此导入只能保留层级、无法还原实际编号，由损失报告向调用方披露。
pub fn default_tab_stop(settings: &str) -> Result<Option<u16>, DocxError> {
    let mut reader = Reader::from_str(settings);
    loop {
        match reader.read_event()? {
            Event::Empty(e) | Event::Start(e) if local_name(&e) == b"defaultTabStop" => {
                return Ok(attr(&e, "val")
                    .and_then(|s| s.parse().ok())
                    .filter(|n| (1..=31680).contains(n)));
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

fn read_tabs(reader: &mut Reader<&[u8]>, props: &mut ParaProps) -> Result<(), DocxError> {
    use oo_schema::{ParagraphTabStop, TabAlignment as A, TabLeader as L};
    loop {
        match reader.read_event()? {
            Event::Empty(e) | Event::Start(e) if local_name(&e) == b"tab" => {
                let Some(position_twips) = attr(&e, "pos")
                    .and_then(|s| s.parse::<u16>().ok())
                    .filter(|n| (1..=31680).contains(n))
                else {
                    continue;
                };
                if props.tab_stops.len() >= 128 && !props.tab_stops.contains_key(&position_twips) {
                    continue;
                }
                let align = match attr(&e, "val").as_deref() {
                    Some("clear") => {
                        props.tab_stops.insert(position_twips, None);
                        continue;
                    }
                    Some("left" | "start") => A::Left,
                    Some("center") => A::Center,
                    Some("right" | "end") => A::Right,
                    Some("decimal") => A::Decimal,
                    _ => continue,
                };
                let leader = match attr(&e, "leader").as_deref() {
                    Some("dot") => L::Dot,
                    Some("middleDot") => L::MiddleDot,
                    Some("hyphen") => L::Hyphen,
                    Some("underscore") => L::Underscore,
                    Some("heavy") => L::Heavy,
                    _ => L::None,
                };
                props.tab_stops.insert(
                    position_twips,
                    Some(ParagraphTabStop {
                        position_twips,
                        align,
                        leader,
                    }),
                );
            }
            Event::End(e) if end_local_name(&e) == b"tabs" => return Ok(()),
            Event::Eof => return Err(DocxError::UnexpectedEof("w:tabs")),
            _ => {}
        }
    }
}

fn read_numbering_props(reader: &mut Reader<&[u8]>, para: &mut ParaProps) -> Result<(), DocxError> {
    loop {
        match reader.read_event()? {
            Event::Start(e) => {
                apply_para_prop(para, &e);
                skip_subtree(reader, &e)?;
            }
            Event::Empty(e) => apply_para_prop(para, &e),
            Event::End(_) => break,
            Event::Eof => return Err(DocxError::UnexpectedEof("w:numPr")),
            _ => {}
        }
    }
    Ok(())
}

/// LibreOffice 转换 `.doc -> .docx` 时会在 `w:rFonts` 中写出以分号分隔的字体回退链
/// （例如 `"宋体;汉仪书宋二KW"`），直接塞进 CSS `font-family` 会因分号语法非法而被浏览器整条丢弃。
/// 这里只取第一个合法主字体名。
fn clean_office_font_name(raw: &str) -> Option<String> {
    raw.split([';', ','])
        .map(|part| part.trim().trim_matches(['"', '\'']).trim())
        .find(|part| !part.is_empty())
        .map(str::to_owned)
}

fn run_color_hint(e: &BytesStart<'_>, key: &[u8], visible: Option<&str>) -> Option<String> {
    let get = |name: &[u8]| {
        e.attributes()
            .flatten()
            .find(|a| a.key.as_ref() == name)
            .and_then(|a| {
                a.normalized_value(quick_xml::XmlVersion::Implicit1_0)
                    .ok()
                    .map(|v| v.into_owned())
            })
    };
    if get(b"xmlns:ab").as_deref() != Some(crate::RUN_COLOR_NS) {
        return None;
    }
    let value = get(key)?;
    let hex = value.strip_prefix('#')?;
    if !matches!(hex.len(), 6 | 8) || !hex.bytes().all(|c| c.is_ascii_hexdigit()) {
        return None;
    }
    // An external edit to the native color invalidates the old channel hint.
    if visible.is_some_and(|rgb| !rgb.eq_ignore_ascii_case(&value[..7])) {
        return None;
    }
    Some(value.to_ascii_lowercase())
}

fn with_run_alpha(e: &BytesStart<'_>, rgb: String) -> String {
    run_color_hint(e, b"ab:rgba", Some(&rgb)).unwrap_or(rgb)
}

/// 把 `w:rPr` 的一个子元素应用到 [`TextProps`] 上。
pub fn apply_text_prop(props: &mut TextProps, e: &BytesStart<'_>) {
    match local_name(e).as_slice() {
        b"rStyle" => props.character_style = attr(e, "val"),
        b"snapToGrid" => props.snap_to_grid = Some(parse_on_off(attr(e, "val").as_deref())),
        b"rFonts" => {
            // Keep the two slots independent until all style layers have cascaded.
            props.font_family = attr(e, "eastAsia").and_then(|v| clean_office_font_name(&v));
            props.western_font_family = attr(e, "ascii")
                .and_then(|v| clean_office_font_name(&v))
                .or_else(|| attr(e, "hAnsi").and_then(|v| clean_office_font_name(&v)));
        }
        // Both are half-points. The order of these siblings carries no priority.
        b"sz" => props.font_size = attr_f32(e, "val").map(|v| v / 2.0),
        b"szCs" => props.complex_font_size = attr_f32(e, "val").map(|v| v / 2.0),
        b"cs" => props.complex_script = Some(parse_on_off(attr(e, "val").as_deref())),
        b"rtl" => props.rtl = Some(parse_on_off(attr(e, "val").as_deref())),
        b"b" => props.bold = Some(parse_on_off(attr(e, "val").as_deref())),
        b"i" => props.italic = Some(parse_on_off(attr(e, "val").as_deref())),
        b"u" => {
            // w:u 的 val 是线型，"none" 表示不加下划线。
            let val = attr(e, "val");
            use oo_schema::UnderlineStyle;
            props.underline = Some(!matches!(val.as_deref(), Some("none") | None));
            props.underline_color = attr(e, "color")
                .filter(|v| !v.eq_ignore_ascii_case("auto"))
                .and_then(|v| parse_color(&v))
                .map(|rgb| with_run_alpha(e, rgb));
            props.underline_style = match val.as_deref() {
                Some("double") => Some(UnderlineStyle::Double),
                Some("thick") => Some(UnderlineStyle::Thick),
                Some("dotDash" | "dashDotHeavy") => Some(UnderlineStyle::DotDash),
                Some("dotDotDash" | "dashDotDotHeavy") => Some(UnderlineStyle::DotDotDash),
                Some("dotted" | "dottedHeavy") => Some(UnderlineStyle::Dotted),
                Some("dash" | "dashedHeavy" | "dashLong" | "dashLongHeavy") => {
                    Some(UnderlineStyle::Dashed)
                }
                Some("wavyDouble") => Some(UnderlineStyle::DoubleWavy),
                Some("wave" | "wavyHeavy") => Some(UnderlineStyle::Wavy),
                _ => None,
            };
        }
        b"spacing" => {
            props.letter_spacing = attr_f32(e, "val")
                .map(|v| v / 15.0)
                .filter(|v| oo_schema::validate_character_metrics(Some(*v), None).is_ok());
        }
        b"w" => {
            props.char_scale = attr(e, "val")
                .and_then(|v| v.parse().ok())
                .filter(|v| oo_schema::validate_character_metrics(None, Some(*v)).is_ok());
        }
        b"color" => {
            if let Some(v) = attr(e, "val") {
                props.color = parse_color(&v).map(|rgb| with_run_alpha(e, rgb));
            }
        }
        b"strike" => props.strikethrough = Some(parse_on_off(attr(e, "val").as_deref())),
        b"dstrike" => props.double_strike = Some(parse_on_off(attr(e, "val").as_deref())),
        b"caps" => props.caps = Some(parse_on_off(attr(e, "val").as_deref())),
        b"smallCaps" => props.small_caps = Some(parse_on_off(attr(e, "val").as_deref())),
        b"highlight" => {
            props.highlight = Some(
                attr(e, "val")
                    .and_then(|v| parse_highlight(&v))
                    .map(|rgb| with_run_alpha(e, rgb)),
            );
        }
        b"shd" => {
            let fill = attr(e, "fill").and_then(|v| parse_shading_fill(&v));
            if attr(e, "val").as_deref() == Some("nil") {
                props.shading_fill = Some(None);
            } else if let Some(fill) = fill {
                if let Some(highlight) = run_color_hint(e, b"ab:highlight", Some(&fill)) {
                    props.highlight = Some(Some(highlight));
                    props.shading_fill = Some(run_color_hint(e, b"ab:shading", None));
                } else {
                    props.shading_fill = Some(Some(with_run_alpha(e, fill)));
                }
            } else if attr(e, "fill").as_deref() == Some("auto") {
                props.shading_fill = Some(None);
            }
        }
        b"vertAlign" => {
            props.vertical_align = Some(match attr(e, "val").as_deref() {
                Some("superscript") => VerticalAlign::Superscript,
                Some("subscript") => VerticalAlign::Subscript,
                _ => VerticalAlign::Baseline,
            });
        }
        _ => {}
    }
}

/// 把 `w:pPr` 的一个子元素应用到 [`ParaProps`] 上。
pub fn apply_para_prop(props: &mut ParaProps, e: &BytesStart<'_>) {
    match local_name(e).as_slice() {
        b"pStyle" => props.style_id = attr(e, "val"),
        b"numId" => props.num_id = attr(e, "val"),
        b"ilvl" => {
            props.list_level = attr(e, "val").and_then(|v| v.parse::<u8>().ok());
        }
        b"outlineLvl" => {
            props.outline_lvl = attr(e, "val").and_then(|v| v.parse::<u8>().ok());
        }
        b"pageBreakBefore" => {
            props.page_break_before = Some(parse_on_off(attr(e, "val").as_deref()));
        }
        b"keepNext" => props.keep_next = Some(parse_on_off(attr(e, "val").as_deref())),
        b"widowControl" => props.widow_control = Some(parse_on_off(attr(e, "val").as_deref())),
        b"snapToGrid" => props.snap_to_grid = Some(parse_on_off(attr(e, "val").as_deref())),
        b"contextualSpacing" => {
            props.contextual_spacing = Some(parse_on_off(attr(e, "val").as_deref()))
        }
        b"kinsoku" => props.kinsoku = Some(parse_on_off(attr(e, "val").as_deref())),
        b"wordWrap" => props.wrap_latin = Some(!parse_on_off(attr(e, "val").as_deref())),
        b"autoSpaceDE" => props.auto_space_latin = Some(parse_on_off(attr(e, "val").as_deref())),
        b"textAlignment" => {
            use oo_schema::LineTextAlignment::*;
            props.text_alignment = match attr(e, "val").as_deref() {
                Some("top") => Some(Top),
                Some("center") => Some(Center),
                Some("baseline") => Some(Baseline),
                Some("bottom") => Some(Bottom),
                Some("auto") => Some(Auto),
                _ => props.text_alignment,
            };
        }
        b"autoSpaceDN" => props.auto_space_digits = Some(parse_on_off(attr(e, "val").as_deref())),
        b"keepLines" => {
            props.keep_lines = Some(parse_on_off(attr(e, "val").as_deref()));
        }
        b"jc" => {
            if let Some(v) = attr(e, "val") {
                props.alignment = parse_alignment(&v);
            }
        }
        b"spacing" => {
            let rule = |side: &str| {
                let auto = attr(e, &format!("{side}Autospacing"));
                if auto.as_ref().is_some_and(|v| parse_on_off(Some(v))) {
                    Some(Some(oo_schema::SpacingRule::Auto))
                } else if let Some(lines) = attr_f32(e, &format!("{side}Lines")) {
                    Some(Some(oo_schema::SpacingRule::LineHundredths(
                        lines.clamp(0., 6250.) as u16,
                    )))
                } else {
                    (auto.is_some() || attr_f32(e, side).is_some()).then_some(None)
                }
            };
            props.before_rule = rule("before");
            props.after_rule = rule("after");
            if let Some(before) = attr_f32(e, "before") {
                props.space_before = Some(twips_to_pt(before));
            }
            if let Some(after) = attr_f32(e, "after") {
                props.space_after = Some(twips_to_pt(after));
            }
            if let Some(line) = attr_f32(e, "line") {
                props.line_height =
                    ParaProps::line_height_from(line, attr(e, "lineRule").as_deref());
            }
        }
        b"ind" => {
            // ECMA-376：*Chars 属性单位为 1/100 字符（即 0.01 em），非零时优先于 twips。
            let left_chars = attr_f32(e, "leftChars").or_else(|| attr_f32(e, "startChars"));
            let left_twips = attr_f32(e, "left").or_else(|| attr_f32(e, "start"));
            if let Some(c) = left_chars.filter(|v| *v != 0.0) {
                props.indent_left = Some(IndentSpec::Chars(c / 100.0));
            } else if let Some(t) = left_twips {
                props.indent_left = Some(IndentSpec::Pt(twips_to_pt(t)));
            } else if left_chars.is_some() {
                props.indent_left = Some(IndentSpec::Pt(0.0));
            }

            let right_chars = attr_f32(e, "rightChars").or_else(|| attr_f32(e, "endChars"));
            let right_twips = attr_f32(e, "right").or_else(|| attr_f32(e, "end"));
            if let Some(c) = right_chars.filter(|v| *v != 0.0) {
                props.indent_right = Some(IndentSpec::Chars(c / 100.0));
            } else if let Some(t) = right_twips {
                props.indent_right = Some(IndentSpec::Pt(twips_to_pt(t)));
            } else if right_chars.is_some() {
                props.indent_right = Some(IndentSpec::Pt(0.0));
            }

            let first_chars = attr_f32(e, "firstLineChars");
            let first_twips = attr_f32(e, "firstLine");
            let hanging_chars = attr_f32(e, "hangingChars");
            let hanging_twips = attr_f32(e, "hanging");
            if let Some(c) = first_chars.filter(|v| *v > 0.0) {
                props.first_line = Some(FirstLineSpec::FirstLineChars(c / 100.0));
            } else if let Some(t) = first_twips.filter(|v| *v > 0.0) {
                props.first_line = Some(FirstLineSpec::FirstLinePt(twips_to_pt(t)));
            } else if let Some(c) = hanging_chars.filter(|v| *v > 0.0) {
                props.first_line = Some(FirstLineSpec::HangingChars(c / 100.0));
            } else if let Some(t) = hanging_twips.filter(|v| *v > 0.0) {
                props.first_line = Some(FirstLineSpec::HangingPt(twips_to_pt(t)));
            } else if first_chars.is_some()
                || first_twips.is_some()
                || hanging_chars.is_some()
                || hanging_twips.is_some()
            {
                // 段落显式声明 0 时，需要覆盖父样式里继承下来的首行/悬挂缩进。
                props.first_line = Some(FirstLineSpec::None);
            }
        }
        _ => {}
    }
}

#[cfg(test)]
mod run_opacity_tests {
    use super::*;

    #[test]
    fn stale_malformed_or_foreign_opacity_does_not_override_rgb() {
        for (ns, hint) in [
            (crate::RUN_COLOR_NS, "#12345680"),
            (crate::RUN_COLOR_NS, "#224466zz"),
            ("foreign", "#22446680"),
            (crate::RUN_COLOR_NS, "#22446600;bad"),
        ] {
            let mut element = BytesStart::new("w:color");
            element.push_attribute(("w:val", "224466"));
            element.push_attribute(("xmlns:ab", ns));
            element.push_attribute(("ab:rgba", hint));
            let mut p = TextProps::default();
            apply_text_prop(&mut p, &element);
            assert_eq!(p.color.as_deref(), Some("#224466"));
        }
    }
}
