//! Numbered paragraphs carry a complete, bounded Word-compatible list template.
//! Indents and tab stops are twentieths of a point from the paragraph origin.
use serde::{Deserialize, Serialize};
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ListFormat {
    Decimal,
    UpperRoman,
    LowerRoman,
    UpperLetter,
    LowerLetter,
    DecimalEnclosedCircle,
    ChineseCounting,
    Bullet,
    None,
}
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ListSuffix {
    Tab,
    Space,
    Nothing,
}
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ListAlignment {
    Left,
    Center,
    Right,
}

#[derive(Debug, Clone, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ListLevel {
    pub format: ListFormat,
    pub pattern: String,
    pub start: u16,
    pub legal: bool,
    pub align: ListAlignment,
    pub suffix: ListSuffix,
    pub indent: u16,
    pub text_indent: u16,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tab: Option<u16>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub size_pt: Option<u8>,
    pub bold: bool,
    pub italic: bool,
}
impl ListLevel {
    pub fn valid(&self, depth: usize) -> bool {
        self.start <= 32767
            && self.indent <= 18000
            && self.text_indent <= 18000
            && self
                .tab
                .is_none_or(|v| v <= 18000 && self.suffix == ListSuffix::Tab)
            && self.size_pt.is_none_or(|v| (6..=96).contains(&v))
            && self.color.as_deref().is_none_or(|c| {
                c.len() == 7 && c.starts_with('#') && c[1..].bytes().all(|b| b.is_ascii_hexdigit())
            })
            && self.font.as_deref().is_none_or(|s| {
                !s.trim().is_empty()
                    && s.chars().count() <= 64
                    && s.chars().all(|c| c.is_alphanumeric() || " -_".contains(c))
            })
            && self.pattern.chars().count() <= 64
            && !self
                .pattern
                .chars()
                .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
            && (self.format != ListFormat::Bullet || !self.pattern.trim().is_empty())
            && self
                .pattern
                .as_bytes()
                .windows(2)
                .filter(|w| w[0] == b'%' && w[1].is_ascii_digit())
                .all(|w| {
                    self.format != ListFormat::Bullet
                        && w[1] > b'0'
                        && (w[1] - b'1') as usize <= depth
                })
    }
}
