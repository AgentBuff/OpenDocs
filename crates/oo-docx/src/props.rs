//! docx 的「部分样式」及其合并规则。
//!
//! ECMA-376 里的样式是层层覆盖的：文档默认值（`docDefaults`）→ 具名段落样式
//! （`w:pStyle` 指向的 `w:style`）→ 直接格式（写在段落/run 上的 `w:pPr`/`w:rPr`）。
//! 每一层只声明它关心的属性，因此这里的字段全是 `Option`，由 [`TextProps::merge`]
//! 和 [`ParaProps::merge`] 按「后者覆盖前者」的方向合并，最后再落成模型层的完整样式。

use oo_schema::{LineHeight, LineRule};
use serde::Serialize;

/// DOCX importer 内部的样式值。它们只负责把 Word 属性解析成 typed
/// `BlockPresentation`，不属于文档存储模型；解析完成后由 adapter 显式映射到 schema。
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum VerticalAlign {
    #[default]
    Baseline,
    Superscript,
    Subscript,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum Alignment {
    #[default]
    Left,
    Center,
    Right,
    Justify,
    Distribute,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", default)]
pub struct TextStyle {
    pub font_family: String,
    pub western_font_family: Option<String>,
    pub font_size: f32,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub underline_style: Option<oo_schema::UnderlineStyle>,
    pub letter_spacing: Option<f32>,
    pub char_scale: Option<u16>,
    pub snap_to_grid: Option<bool>,
    pub strikethrough: bool,
    pub double_strike: bool,
    pub font_caps: Option<oo_schema::FontCaps>,
    pub underline_color: Option<String>,
    pub color: String,
    pub highlight: Option<String>,
    pub shading: Option<String>,
    pub vertical_align: VerticalAlign,
}

impl Default for TextStyle {
    fn default() -> Self {
        Self {
            font_family: "Calibri".into(),
            western_font_family: None,
            font_size: oo_document::BODY_FONT_SIZE_PT,
            bold: false,
            italic: false,
            underline: false,
            underline_style: None,
            letter_spacing: None,
            char_scale: None,
            snap_to_grid: None,
            strikethrough: false,
            double_strike: false,
            font_caps: None,
            underline_color: None,
            color: "#000000".into(),
            highlight: None,
            shading: None,
            vertical_align: VerticalAlign::Baseline,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ListKind {
    Bullet,
    Ordered,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ListStyle {
    pub kind: ListKind,
    pub level: u8,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", default)]
pub struct ParagraphStyle {
    pub alignment: Alignment,
    pub list: Option<ListStyle>,
    pub line_height: LineHeight,
    pub space_before: f32,
    pub space_after: f32,
    pub indent_left: f32,
    pub indent_right: f32,
    pub indent_first_line: f32,
}

impl Default for ParagraphStyle {
    fn default() -> Self {
        Self {
            alignment: Alignment::Left,
            list: None,
            line_height: LineHeight::Multiple(1.15),
            space_before: 0.0,
            space_after: 8.0,
            indent_left: 0.0,
            indent_right: 0.0,
            indent_first_line: 0.0,
        }
    }
}

/// 一个 twip（缇）等于 1/20 磅，是 docx 里长度的通用单位。
pub const TWIPS_PER_PT: f32 = 20.0;
/// 1 个缩进层级对应的物理点数：18pt = 24px（96dpi）= 360 twips = 0.25 英寸，
/// 与前端 `BlockNode.tsx`（`indentLevel * 24`）及标尺 `DocumentRuler` 保持完全一致。
pub const PT_PER_INDENT_LEVEL: f32 = 18.0;
/// `w:spacing/@w:line` 在 `lineRule="auto"` 下以 1/240 行为单位。
const LINE_UNITS_PER_LINE: f32 = 240.0;

pub fn twips_to_pt(twips: f32) -> f32 {
    twips / TWIPS_PER_PT
}

/// 段落左右缩进的原始度量单位。OOXML 同时允许物理点数（twips）和字符数（1/100 char）。
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum IndentSpec {
    Pt(f32),
    Chars(f32),
}

impl IndentSpec {
    pub fn to_pt(self, font_size_pt: f32) -> f32 {
        match self {
            Self::Pt(pt) => pt,
            Self::Chars(chars) => chars * font_size_pt.max(6.0),
        }
    }
}

/// 段落首行缩进或悬挂缩进。合并时直接格式显式声明 `0` 会清除父样式的缩进。
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum FirstLineSpec {
    None,
    FirstLinePt(f32),
    FirstLineChars(f32),
    HangingPt(f32),
    HangingChars(f32),
}

impl FirstLineSpec {
    pub fn to_em(self, font_size_pt: f32) -> (f32, f32) {
        let base = font_size_pt.max(6.0);
        match self {
            Self::None => (0.0, 0.0),
            Self::FirstLinePt(pt) => ((pt / base).max(0.0), 0.0),
            Self::FirstLineChars(chars) => (chars.max(0.0), 0.0),
            Self::HangingPt(pt) => (0.0, (pt / base).max(0.0)),
            Self::HangingChars(chars) => (0.0, chars.max(0.0)),
        }
    }

    pub fn hanging_pt(self, font_size_pt: f32) -> f32 {
        match self {
            Self::HangingPt(pt) => pt.max(0.0),
            Self::HangingChars(chars) => (chars * font_size_pt.max(6.0)).max(0.0),
            _ => 0.0,
        }
    }
}

/// 行内样式的部分声明（对应 `w:rPr`）。
#[derive(Debug, Clone, Default, PartialEq)]
pub struct TextProps {
    /// Import-only pointer, resolved after the whole rPr is read.
    pub character_style: Option<String>,
    pub font_family: Option<String>,
    pub western_font_family: Option<String>,
    /// 已换算为磅（`w:sz` 的值是半磅）。
    pub font_size: Option<f32>,
    /// Word cascades these independently of w:sz, even in one w:rPr.
    pub complex_font_size: Option<f32>,
    pub complex_script: Option<bool>,
    pub rtl: Option<bool>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub underline_style: Option<oo_schema::UnderlineStyle>,
    pub letter_spacing: Option<f32>,
    pub char_scale: Option<u16>,
    pub snap_to_grid: Option<bool>,
    pub strikethrough: Option<bool>,
    pub double_strike: Option<bool>,
    pub caps: Option<bool>,
    pub small_caps: Option<bool>,
    pub underline_color: Option<String>,
    /// 已补上 `#` 前缀的 CSS 颜色。
    pub color: Option<String>,
    /// 文字高亮底色。`Some(None)` 表示显式取消高亮。
    pub highlight: Option<Option<String>>,
    /// Explicit None cancels inherited character shading without affecting highlights.
    pub shading_fill: Option<Option<String>>,
    pub vertical_align: Option<VerticalAlign>,
}

// A positive local toggle replaces its inherited counterpart. Explicit
// false only cancels that particular toggle (e.g. strike=false, dstrike=true).
fn exclusive(local: Option<bool>, opposite: Option<bool>, inherited: Option<bool>) -> Option<bool> {
    local.or_else(|| {
        if opposite == Some(true) {
            Some(false)
        } else {
            inherited
        }
    })
}

impl TextProps {
    /// 用 `over` 覆盖 `self`，`over` 中为 `None` 的字段保持不变。
    pub fn merge(&self, over: &TextProps) -> TextProps {
        TextProps {
            character_style: over
                .character_style
                .clone()
                .or_else(|| self.character_style.clone()),
            western_font_family: over
                .western_font_family
                .clone()
                .or_else(|| self.western_font_family.clone()),
            font_family: over
                .font_family
                .clone()
                .or_else(|| self.font_family.clone()),
            font_size: over.font_size.or(self.font_size),
            complex_font_size: over.complex_font_size.or(self.complex_font_size),
            complex_script: over.complex_script.or(self.complex_script),
            rtl: over.rtl.or(self.rtl),
            bold: over.bold.or(self.bold),
            italic: over.italic.or(self.italic),
            underline: over.underline.or(self.underline),
            underline_style: if over.underline.is_some() {
                over.underline_style
            } else {
                self.underline_style
            },
            letter_spacing: over.letter_spacing.or(self.letter_spacing),
            char_scale: over.char_scale.or(self.char_scale),
            snap_to_grid: over.snap_to_grid.or(self.snap_to_grid),
            strikethrough: exclusive(over.strikethrough, over.double_strike, self.strikethrough),
            double_strike: exclusive(over.double_strike, over.strikethrough, self.double_strike),
            caps: exclusive(over.caps, over.small_caps, self.caps),
            small_caps: exclusive(over.small_caps, over.caps, self.small_caps),
            underline_color: if over.underline.is_some() {
                over.underline_color.clone()
            } else {
                self.underline_color.clone()
            },
            color: over.color.clone().or_else(|| self.color.clone()),
            highlight: over.highlight.clone().or_else(|| self.highlight.clone()),
            shading_fill: over
                .shading_fill
                .clone()
                .or_else(|| self.shading_fill.clone()),
            vertical_align: over.vertical_align.or(self.vertical_align),
        }
    }

    /// 落成完整样式，未声明的属性取模型层默认值。
    pub fn resolve(&self) -> TextStyle {
        let base = TextStyle::default();
        TextStyle {
            font_family: self
                .font_family
                .clone()
                .or_else(|| self.western_font_family.clone())
                .unwrap_or(base.font_family),
            western_font_family: self
                .western_font_family
                .clone()
                .filter(|family| self.font_family.as_ref().is_some_and(|east| east != family)),
            font_size: self.font_size.unwrap_or(base.font_size),
            bold: self.bold.unwrap_or(base.bold),
            italic: self.italic.unwrap_or(base.italic),
            underline: self.underline.unwrap_or(base.underline),
            underline_style: self.underline_style,
            letter_spacing: self.letter_spacing,
            char_scale: self.char_scale,
            snap_to_grid: self.snap_to_grid,
            strikethrough: self.double_strike == Some(true)
                || self.strikethrough.unwrap_or(base.strikethrough),
            double_strike: self.double_strike == Some(true),
            font_caps: if self.small_caps == Some(true) {
                Some(oo_schema::FontCaps::SmallCaps)
            } else if self.caps == Some(true) {
                Some(oo_schema::FontCaps::AllCaps)
            } else {
                None
            },
            underline_color: self
                .underline_color
                .clone()
                .filter(|_| self.underline == Some(true)),
            color: self.color.clone().unwrap_or(base.color),
            highlight: self.highlight.clone().unwrap_or(base.highlight),
            shading: self.shading_fill.clone().unwrap_or(base.shading),
            vertical_align: self.vertical_align.unwrap_or(base.vertical_align),
        }
    }
}

/// 段落样式的部分声明（对应 `w:pPr`）。
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ParaProps {
    // Keep explicit clears until the style hierarchy and direct formatting have merged.
    pub tab_stops: std::collections::BTreeMap<u16, Option<oo_schema::ParagraphTabStop>>,
    /// 指向具名样式的 `w:pStyle w:val`。
    pub style_id: Option<String>,
    /// `w:numPr/w:numId w:val`，`"0"` 表示显式清除继承的列表编号。
    pub num_id: Option<String>,
    /// `w:numPr/w:ilvl w:val`（0..=8）。
    pub list_level: Option<u8>,
    /// `w:outlineLvl w:val`（`0..=8` 对应标题 1..9，`9` 表示正文）。
    pub outline_lvl: Option<u8>,
    pub alignment: Option<Alignment>,
    /// 行高倍数。
    pub line_height: Option<LineHeight>,
    /// 以下间距单位均为磅。
    pub space_before: Option<f32>,
    pub space_after: Option<f32>,
    // An explicit physical gap resets any inherited line or automatic spacing.
    pub before_rule: Option<Option<oo_schema::SpacingRule>>,
    pub after_rule: Option<Option<oo_schema::SpacingRule>>,
    pub indent_left: Option<IndentSpec>,
    pub indent_right: Option<IndentSpec>,
    pub first_line: Option<FirstLineSpec>,
    pub page_break_before: Option<bool>,
    pub keep_lines: Option<bool>,
    pub keep_next: Option<bool>,
    pub widow_control: Option<bool>,
    pub contextual_spacing: Option<bool>,
    pub snap_to_grid: Option<bool>,
    pub kinsoku: Option<bool>,
    pub wrap_latin: Option<bool>,
    pub auto_space_latin: Option<bool>,
    pub auto_space_digits: Option<bool>,
    pub text_alignment: Option<oo_schema::LineTextAlignment>,
}

impl ParaProps {
    pub fn merge(&self, over: &ParaProps) -> ParaProps {
        let num_cleared = over.num_id.as_deref() == Some("0");
        let mut tab_stops = self.tab_stops.clone();
        tab_stops.extend(over.tab_stops.iter().map(|(&key, &value)| (key, value)));
        ParaProps {
            tab_stops,
            // style_id 只应来自直接格式，合并时同样遵循「后者优先」。
            style_id: over.style_id.clone().or_else(|| self.style_id.clone()),
            num_id: over.num_id.clone().or_else(|| self.num_id.clone()),
            list_level: if num_cleared {
                None
            } else {
                over.list_level.or(self.list_level)
            },
            outline_lvl: over.outline_lvl.or(self.outline_lvl),
            alignment: over.alignment.or(self.alignment),
            line_height: over.line_height.or(self.line_height),
            space_before: over.space_before.or(self.space_before),
            space_after: over.space_after.or(self.space_after),
            before_rule: over.before_rule.or(self.before_rule),
            after_rule: over.after_rule.or(self.after_rule),
            indent_left: over.indent_left.or(self.indent_left),
            indent_right: over.indent_right.or(self.indent_right),
            first_line: over.first_line.or(self.first_line),
            page_break_before: over.page_break_before.or(self.page_break_before),
            keep_lines: over.keep_lines.or(self.keep_lines),
            keep_next: over.keep_next.or(self.keep_next),
            widow_control: over.widow_control.or(self.widow_control),
            contextual_spacing: over.contextual_spacing.or(self.contextual_spacing),
            snap_to_grid: over.snap_to_grid.or(self.snap_to_grid),
            kinsoku: over.kinsoku.or(self.kinsoku),
            wrap_latin: over.wrap_latin.or(self.wrap_latin),
            auto_space_latin: over.auto_space_latin.or(self.auto_space_latin),
            auto_space_digits: over.auto_space_digits.or(self.auto_space_digits),
            text_alignment: over.text_alignment.or(self.text_alignment),
        }
    }

    pub fn resolve(&self) -> ParagraphStyle {
        let base = ParagraphStyle::default();
        let (first_line_em, hanging_em) = self
            .first_line
            .map(|spec| spec.to_em(12.0))
            .unwrap_or((0.0, 0.0));
        ParagraphStyle {
            alignment: self.alignment.unwrap_or(base.alignment),
            list: base.list,
            line_height: self.line_height.unwrap_or(base.line_height),
            space_before: self.space_before.unwrap_or(base.space_before),
            space_after: self.space_after.unwrap_or(base.space_after),
            indent_left: self
                .indent_left
                .map(|spec| spec.to_pt(12.0))
                .unwrap_or(base.indent_left),
            indent_right: self
                .indent_right
                .map(|spec| spec.to_pt(12.0))
                .unwrap_or(base.indent_right),
            indent_first_line: first_line_em - hanging_em,
        }
    }

    /// 解析 `w:spacing/@w:line` 与 `@w:lineRule`。
    ///
    /// auto uses 240 units per line. Absolute rules use twentieths of a point.
    pub fn line_height_from(line: f32, rule: Option<&str>) -> Option<LineHeight> {
        let value = match rule.unwrap_or("auto") {
            "auto" => LineHeight::Multiple(line / LINE_UNITS_PER_LINE),
            kind @ ("exact" | "atLeast") if line.fract() == 0.0 => LineHeight::Absolute {
                rule: if kind == "exact" {
                    LineRule::Exact
                } else {
                    LineRule::AtLeast
                },
                twips: line as u16,
            },
            _ => return None,
        };
        value.valid().then_some(value)
    }
}

/// 解析 `w:b`、`w:i` 这类布尔开关。缺省 `w:val` 时表示 true。
pub fn parse_on_off(val: Option<&str>) -> bool {
    !matches!(val, Some("0") | Some("false") | Some("off"))
}

/// 解析 `w:jc w:val`。
pub fn parse_alignment(val: &str) -> Option<Alignment> {
    match val {
        "left" | "start" => Some(Alignment::Left),
        "center" => Some(Alignment::Center),
        "right" | "end" => Some(Alignment::Right),
        "both" | "justify" => Some(Alignment::Justify),
        "distribute" => Some(Alignment::Distribute),
        _ => None,
    }
}

const HIGHLIGHTS: &[(&str, &str)] = &[
    ("yellow", "ffff00"),
    ("green", "00ff00"),
    ("cyan", "00ffff"),
    ("magenta", "ff00ff"),
    ("blue", "0000ff"),
    ("red", "ff0000"),
    ("darkBlue", "000080"),
    ("darkCyan", "008080"),
    ("darkGreen", "008000"),
    ("darkMagenta", "800080"),
    ("darkRed", "800000"),
    ("darkYellow", "808000"),
    ("darkGray", "808080"),
    ("lightGray", "c0c0c0"),
    ("black", "000000"),
    ("white", "ffffff"),
];

pub fn parse_highlight(val: &str) -> Option<String> {
    HIGHLIGHTS
        .iter()
        .find(|(name, _)| *name == val)
        .map(|(_, hex)| format!("#{hex}"))
}

pub fn highlight_name(hex: &str) -> Option<&'static str> {
    HIGHLIGHTS
        .iter()
        .find(|(_, rgb)| *rgb == hex)
        .map(|(name, _)| *name)
}

/// Keep the opacity byte for an AgentBuff round trip. Word's native RGB
/// channels remain usable by readers that discard ignorable extensions.
pub(super) fn opacity_hex(token: &str) -> Option<String> {
    let value = token.trim().to_ascii_lowercase();
    let alpha = match value.strip_prefix('#') {
        Some(hex) if hex.is_ascii() && hex.len() == 4 => {
            u8::from_str_radix(&hex[3..], 16).ok()? * 17
        }
        Some(hex) if hex.is_ascii() && hex.len() == 8 => u8::from_str_radix(&hex[6..], 16).ok()?,
        None => {
            let a = value
                .strip_prefix("rgba(")?
                .strip_suffix(')')?
                .split(',')
                .nth(3)?
                .trim()
                .parse::<f64>()
                .ok()?;
            if !(0.0..=1.0).contains(&a) {
                return None;
            }
            (a * 255.0).round() as u8
        }
        _ => return None,
    };
    (alpha < 255).then(|| format!("{alpha:02x}"))
}

/// Convert validated CSS colors to the opaque RGB channels supported by Word.
pub fn word_rgb(token: &str) -> Option<String> {
    let token = token.trim().to_ascii_lowercase();
    if let Some(hex) = token.strip_prefix('#') {
        if !hex.is_ascii() || !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
            return None;
        }
        return match hex.len() {
            3 | 4 => Some(hex.chars().take(3).flat_map(|c| [c, c]).collect()),
            6 | 8 => Some(hex[..6].into()),
            _ => None,
        };
    }
    let body = token
        .strip_prefix("rgb(")
        .or_else(|| token.strip_prefix("rgba("))?
        .strip_suffix(')')?;
    let mut parts = body.split(',').map(|s| s.trim().parse::<u8>().ok());
    Some(format!(
        "{:02x}{:02x}{:02x}",
        parts.next()??,
        parts.next()??,
        parts.next()??
    ))
}

/// 解析 `w:shd/@w:fill` 的十六进制底色。
///
pub fn parse_shading_fill(val: &str) -> Option<String> {
    let hex = val.trim().trim_start_matches('#').to_ascii_lowercase();
    if hex.len() != 6 || !hex.chars().all(|character| character.is_ascii_hexdigit()) {
        return None;
    }
    Some(format!("#{hex}"))
}

/// 解析 `w:color w:val`。`auto` 表示由阅读器决定，按黑色处理。
pub fn parse_color(val: &str) -> Option<String> {
    if val.eq_ignore_ascii_case("auto") {
        return Some("#000000".to_string());
    }
    let hex = val.trim_start_matches('#');
    if hex.len() == 6 && hex.chars().all(|c| c.is_ascii_hexdigit()) {
        Some(format!("#{hex}"))
    } else {
        None
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn merge_prefers_the_overriding_layer() {
        let base = TextProps {
            font_size: Some(11.0),
            bold: Some(true),
            ..Default::default()
        };
        let over = TextProps {
            bold: Some(false),
            italic: Some(true),
            ..Default::default()
        };
        let merged = base.merge(&over);
        assert_eq!(merged.font_size, Some(11.0), "未被覆盖的字段应保留");
        assert_eq!(merged.bold, Some(false), "被覆盖的字段应取新值");
        assert_eq!(merged.italic, Some(true), "新增字段应生效");
    }

    #[test]
    fn resolve_falls_back_to_model_defaults() {
        let style = TextProps::default().resolve();
        assert_eq!(style, TextStyle::default());
    }

    #[test]
    fn on_off_defaults_to_true_when_val_absent() {
        assert!(parse_on_off(None));
        assert!(parse_on_off(Some("1")));
        assert!(!parse_on_off(Some("0")));
        assert!(!parse_on_off(Some("false")));
    }

    #[test]
    fn line_rule_auto_yields_multiplier() {
        assert_eq!(
            ParaProps::line_height_from(276.0, Some("auto")),
            Some(LineHeight::Multiple(1.15))
        );
        assert_eq!(
            ParaProps::line_height_from(240.0, None),
            Some(LineHeight::Multiple(1.0))
        );
        assert_eq!(
            ParaProps::line_height_from(240.0, Some("exact")),
            Some(LineHeight::Absolute {
                rule: LineRule::Exact,
                twips: 240
            })
        );
    }

    #[test]
    fn highlight_names_map_to_colors() {
        assert_eq!(parse_highlight("yellow").as_deref(), Some("#ffff00"));
        assert_eq!(parse_highlight("none"), None, "none 表示不高亮");
        assert_eq!(parse_highlight("不存在的名字"), None);
    }

    #[test]
    fn color_parsing_handles_auto_and_invalid() {
        assert_eq!(parse_color("C00000").as_deref(), Some("#C00000"));
        assert_eq!(parse_color("auto").as_deref(), Some("#000000"));
        assert_eq!(parse_color("zzz"), None);
    }

    #[test]
    fn twips_convert_to_points() {
        assert_eq!(twips_to_pt(1440.0), 72.0, "1440 twip 应等于一英寸");
    }
}
