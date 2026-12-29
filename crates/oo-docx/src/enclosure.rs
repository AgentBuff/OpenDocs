//! Enclosed characters are overstrike fields in Word. Only emit a literal
//! overstrike with one symbol and one short, inert argument. Other characters
//! use a Unicode combining mark, never arbitrary field instructions.
use crate::{append_run_properties, append_text_node, xml::attr, xml_escape};
use oo_schema::{CharacterEnclosure, EnclosureShape, EnclosureSize, InlineStyle};
use quick_xml::events::BytesStart;
use std::fmt::Write as _;

const SHAPES: [(EnclosureShape, char, char); 4] = [
    (EnclosureShape::Circle, '○', '\u{20dd}'),
    (EnclosureShape::Square, '□', '\u{20de}'),
    (EnclosureShape::Triangle, '△', '\u{20e4}'),
    (EnclosureShape::Diamond, '◇', '\u{20df}'),
];
fn literal(c: char) -> bool {
    c.is_alphanumeric()
        || matches!(
            c,
            '!' | '?' | '@' | '#' | '%' | '&' | '+' | '-' | '=' | '。' | '！'
        )
}

pub(super) fn write(
    xml: &mut String,
    chars: &[char],
    style: &InlineStyle,
    format: CharacterEnclosure,
) {
    let (_, symbol, mark) = SHAPES
        .iter()
        .copied()
        .find(|entry| entry.0 == format.shape)
        .unwrap();
    let mut iter = chars.iter().copied().peekable();
    while let Some(first) = iter.next() {
        if !crate::is_xml_char(first) {
            continue;
        }
        if first.is_whitespace() {
            xml.push_str("<w:r>");
            append_run_properties(xml, style);
            match first {
                '\n' => xml.push_str("<w:br/>"),
                '\t' => xml.push_str("<w:tab/>"),
                c => append_text_node(xml, &c.to_string()),
            }
            xml.push_str("</w:r>");
            continue;
        }
        let mut base = first.to_string();
        if format.pair && iter.peek().is_some_and(|c| c.is_ascii_digit()) {
            base.push(iter.next().unwrap());
        }
        let field = base.chars().all(literal);
        if field {
            let _ = write!(
                xml,
                r#"<w:fldSimple w:instr=" EQ \o\ac({symbol},{}) " w:dirty="true">"#,
                xml_escape(&base)
            );
        }
        let size = match format.size {
            EnclosureSize::Shrink => "shrink",
            EnclosureSize::Enlarge => "enlarge",
        };
        let _ = write!(
            xml,
            r#"<w:r xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:ab="urn:agentbuff:docs:enclosure:1" mc:Ignorable="ab" ab:enclosure="{symbol}" ab:enclosureSize="{size}""#
        );
        if let Some(r) = style.phonetic.as_deref() {
            let _ = write!(xml, r#" ab:enclosureReading="{}""#, xml_escape(r));
        }
        xml.push('>');
        append_run_properties(xml, style);
        base.push(mark);
        append_text_node(xml, &base);
        xml.push_str("</w:r>");
        if field {
            xml.push_str("</w:fldSimple>");
        }
    }
}

pub(super) fn field(e: &BytesStart<'_>) -> Option<(char, String)> {
    let instruction = attr(e, "instr")?;
    let s = instruction.trim();
    let body = s
        .strip_prefix("EQ ")
        .or_else(|| s.strip_prefix("eq "))?
        .trim_start()
        .strip_prefix(r"\o\ac(")?
        .strip_suffix(')')?;
    let (shape, base) = body.split_once(',')?;
    let symbol = SHAPES.iter().find(|s| shape == s.1.to_string())?.1;
    if !(1..=2).contains(&base.chars().count()) || !base.chars().all(literal) {
        return None;
    }
    Some((symbol, base.to_owned()))
}

pub(super) struct Hint {
    shape: EnclosureShape,
    size: EnclosureSize,
    mark: char,
    base: Option<String>,
    pub(super) reading: Option<String>,
}
impl Hint {
    pub(super) fn read(run: &BytesStart<'_>, field: Option<(char, String)>) -> Option<Self> {
        let symbol = field
            .as_ref()
            .map(|v| v.0)
            .or_else(|| attr(run, "enclosure")?.chars().next())?;
        let (shape, _, mark) = SHAPES.iter().copied().find(|v| v.1 == symbol)?;
        let size = if attr(run, "enclosureSize").as_deref() == Some("enlarge") {
            EnclosureSize::Enlarge
        } else {
            EnclosureSize::Shrink
        };
        Some(Self {
            shape,
            size,
            mark,
            base: field.map(|v| v.1),
            reading: attr(run, "enclosureReading").filter(|r| oo_schema::valid_phonetic(r)),
        })
    }

    pub(super) fn apply(self, text: &mut String, start: usize) -> Option<CharacterEnclosure> {
        let cached = &text[start..];
        let base = cached.strip_suffix(self.mark).unwrap_or(cached);
        let count = base.chars().count();
        if !(1..=2).contains(&count)
            || self.base.as_ref().is_some_and(|expected| expected != base)
            || (self.base.is_none() && cached == base)
        {
            return None;
        }
        text.truncate(start + base.len());
        Some(CharacterEnclosure {
            shape: self.shape,
            size: self.size,
            pair: count == 2,
        })
    }
}
