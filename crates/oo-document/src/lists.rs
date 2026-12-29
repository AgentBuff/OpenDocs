//! Read-only list projection shared by the server exporters.
use oo_schema::{
    DocumentBlock, DocumentModel, ListFormat, ListKind, ListLevel, ListMarker, ListPresentation,
};
use std::collections::HashMap;

#[derive(Clone, Copy, Debug)]
pub struct ListPosition<'a> {
    pub list: &'a ListPresentation,
    /// The first sibling in this sequence, used for independent DOCX numbering instances.
    pub first: &'a str,
    pub ordinal: usize,
    counts: [usize; 9],
}

/// Every sibling group starts fresh. A deeper level suspends its parent; a
/// different marker or an unbridged paragraph gap ends the run.
pub fn positions(model: &DocumentModel) -> HashMap<&str, ListPosition<'_>> {
    let blocks: HashMap<&str, &DocumentBlock> =
        model.blocks.iter().map(|b| (b.id.as_str(), b)).collect();
    let mut result = HashMap::new();
    for ids in std::iter::once(&model.root).chain(model.blocks.iter().map(|b| &b.children)) {
        let mut levels: Vec<Option<ListPosition<'_>>> = Vec::new();
        let mut sequence = OutlineSequence::default();
        let mut active: Option<(&str, &ListPresentation)> = None;
        let mut gap = false;
        for id in ids {
            let Some(list) = blocks
                .get(id.as_str())
                .and_then(|b| b.presentation.list.as_ref())
            else {
                gap = true;
                continue;
            };
            if gap && !list.continue_previous {
                levels.clear();
                active = None;
            }
            gap = false;
            if let Some(def) = &list.levels {
                levels.clear();
                if !active
                    .is_some_and(|(_, prev)| prev.kind == list.kind && prev.levels == list.levels)
                {
                    sequence = OutlineSequence::default();
                    active = Some((id, list));
                }
                let counts = sequence.step(def, list.level as usize);
                let first = active.unwrap().0;
                result.insert(
                    id.as_str(),
                    ListPosition {
                        list,
                        first,
                        ordinal: counts[list.level as usize],
                        counts,
                    },
                );
                continue;
            }
            active = None;
            let level = usize::from(list.level);
            levels.resize(level + 1, None);
            let mut position = levels[level]
                .filter(|prev| prev.list.kind == list.kind && prev.list.marker == list.marker)
                .unwrap_or(ListPosition {
                    list,
                    first: id,
                    ordinal: 0,
                    counts: [0; 9],
                });
            position.list = list;
            position.ordinal += 1;
            levels[level] = Some(position);
            result.insert(id.as_str(), position);
        }
    }
    result
}

pub fn bullet(marker: Option<ListMarker>) -> &'static str {
    use ListMarker::*;
    match marker {
        Some(Circle) => "○",
        Some(Square) => "■",
        Some(Diamond) => "◆",
        Some(Arrow) => "➢",
        Some(Check) => "✓",
        Some(Star) => "★",
        Some(Dash) => "—",
        _ => "●",
    }
}

impl ListPosition<'_> {
    pub fn label(&self) -> String {
        use ListMarker::*;
        if let Some(levels) = &self.list.levels {
            return outline_label(levels, self.list.level as usize, &self.counts);
        }
        let n = self.ordinal;
        if self.list.kind == ListKind::Bullet {
            return bullet(self.list.marker).into();
        }
        match self.list.marker {
            Some(DecimalParen) => format!("{n})"),
            Some(DecimalParentheses) => format!("({n})"),
            Some(Chinese) => format!("{}、", chinese(n)),
            Some(ChineseParentheses) => format!("（{}）", chinese(n)),
            Some(UpperAlpha) => format!("{}.", counter(ListFormat::UpperLetter, n)),
            Some(LowerAlpha) => format!("{}.", counter(ListFormat::LowerLetter, n)),
            Some(Circled) => counter(ListFormat::DecimalEnclosedCircle, n),
            _ => format!("{n}."),
        }
    }
}

#[derive(Default)]
struct OutlineSequence([Option<usize>; 9]);
impl OutlineSequence {
    fn step(&mut self, levels: &[ListLevel; 9], level: usize) -> [usize; 9] {
        self.0[level + 1..].fill(None);
        self.0[level] = Some(self.0[level].map_or(levels[level].start as usize, |v| v + 1));
        std::array::from_fn(|i| self.0[i].unwrap_or(levels[i].start as usize))
    }
}

/// One contiguous run, projected without a document session (used by the browser
/// for virtualized siblings and the custom numbering preview).
pub fn project_levels(levels: &[ListLevel; 9], depths: &[u8]) -> Option<Vec<String>> {
    if !levels.iter().enumerate().all(|(i, l)| l.valid(i)) || depths.iter().any(|d| *d > 8) {
        return None;
    }
    let mut seq = OutlineSequence::default();
    Some(
        depths
            .iter()
            .map(|&d| {
                let i = d as usize;
                outline_label(levels, i, &seq.step(levels, i))
            })
            .collect(),
    )
}

fn outline_label(levels: &[ListLevel; 9], level: usize, counts: &[usize; 9]) -> String {
    let current = &levels[level];
    let mut label = String::new();
    let mut chars = current.pattern.chars().peekable();
    while let Some(c) = chars.next() {
        if c == '%' {
            if let Some(d @ '1'..='9') = chars.peek().copied() {
                chars.next();
                let i = (d as u8 - b'1') as usize;
                let fmt = if current.legal {
                    ListFormat::Decimal
                } else {
                    levels[i].format
                };
                label.push_str(&counter(fmt, counts[i]));
                continue;
            }
        }
        label.push(c);
    }
    label
}

fn counter(fmt: ListFormat, mut n: usize) -> String {
    use ListFormat::*;
    match fmt {
        None | Bullet => String::new(),
        ChineseCounting => chinese(n),
        DecimalEnclosedCircle => {
            let start = match n {
                0 => return "⓪".into(),
                1..=20 => 0x2460 - 1,
                21..=35 => 0x3251 - 21,
                36..=50 => 0x32b1 - 36,
                _ => return format!("({n})"),
            };
            char::from_u32(start + n as u32).unwrap().to_string()
        }
        UpperLetter | LowerLetter if n > 0 => {
            let base = if fmt == UpperLetter { b'A' } else { b'a' };
            let mut text = Vec::new();
            while n > 0 {
                n -= 1;
                text.push(char::from(base + (n % 26) as u8));
                n /= 26;
            }
            text.into_iter().rev().collect()
        }
        UpperRoman | LowerRoman if (1..=3999).contains(&n) => {
            let mut text = String::new();
            for (size, s) in [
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
            ] {
                while n >= size {
                    n -= size;
                    text.push_str(s)
                }
            }
            if fmt == LowerRoman {
                text.make_ascii_lowercase()
            }
            text
        }
        _ => n.to_string(),
    }
}

fn chinese(n: usize) -> String {
    const DIGITS: [&str; 10] = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
    if n < 10 {
        return DIGITS[n].into();
    }
    for (value, unit) in [(10_000, "万"), (1000, "千"), (100, "百"), (10, "十")] {
        if n < value {
            continue;
        }
        let mut text = if (10..20).contains(&n) {
            String::new()
        } else {
            chinese(n / value)
        };
        text.push_str(unit);
        let rest = n % value;
        if rest > 0 {
            if rest < value / 10 {
                text.push('零');
            }
            if (10..20).contains(&rest) {
                text.push('一');
            }
            text.push_str(&chinese(rest));
        }
        return text;
    }
    unreachable!()
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn numbering_gap_requires_explicit_continuation() {
        let mut doc = DocumentModel::blank();
        for i in 1..6 {
            let mut block = doc.blocks[0].clone();
            block.id = format!("b{i}");
            doc.root.push(block.id.clone());
            doc.blocks.push(block);
        }
        for i in [0, 2, 3, 5] {
            doc.blocks[i].presentation.list = Some(ListPresentation {
                kind: ListKind::Ordered,
                marker: None,
                level: 0,
                levels: None,
                continue_previous: i == 2,
            });
        }
        let pos = positions(&doc);
        assert_eq!(
            (pos["b2"].ordinal, pos["b3"].ordinal, pos["b5"].ordinal),
            (2, 3, 1)
        );
        assert_eq!(pos["b2"].first, doc.root[0]);
        doc.blocks[2].presentation.list.as_mut().unwrap().kind = ListKind::Bullet;
        assert!(doc.validate().is_err());
    }

    #[test]
    fn formats_long_sequences() {
        for (n, expected) in [
            (10, "十"),
            (19, "十九"),
            (103, "一百零三"),
            (110, "一百一十"),
            (12345, "一万二千三百四十五"),
        ] {
            assert_eq!(chinese(n), expected);
        }
        for (marker, ordinal, expected) in [
            (ListMarker::UpperAlpha, 27, "AA."),
            (ListMarker::LowerAlpha, 52, "az."),
            (ListMarker::Circled, 21, "㉑"),
            (ListMarker::Circled, 50, "㊿"),
            (ListMarker::Circled, 51, "(51)"),
        ] {
            let list = ListPresentation {
                continue_previous: false,
                levels: None,
                level: 0,
                kind: ListKind::Ordered,
                marker: Some(marker),
            };
            assert_eq!(
                ListPosition {
                    list: &list,
                    first: "x",
                    counts: [0; 9],
                    ordinal
                }
                .label(),
                expected
            );
        }
    }
}
