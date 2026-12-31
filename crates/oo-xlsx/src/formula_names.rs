//! Map only supported Excel extension calls, never identifiers in quoted text,
//! quoted sheet names, external workbook names or structured references.
use std::borrow::Cow;

const PREFIX: &str = "_xlfn.";
const FUTURE: &[&str] = &[
    "FILTER",
    "SORT",
    "SORTBY",
    "UNIQUE",
    "SEQUENCE",
    "CONCAT",
    "DAYS",
    "IFNA",
    "IFS",
    "ISOWEEKNUM",
    "STDEV.P",
    "STDEV.S",
    "SWITCH",
    "TEXTJOIN",
    "XLOOKUP",
    "XMATCH",
    "XOR",
];

pub(super) fn encode(formula: &str) -> Cow<'_, str> {
    let text = translate(formula, true);
    oo_spreadsheet::translate_spill_references(&text, true)
        .map(Cow::Owned)
        .unwrap_or(text)
}

pub(super) fn decode(formula: &str) -> Cow<'_, str> {
    let text = translate(formula, false);
    oo_spreadsheet::translate_spill_references(&text, false)
        .map(Cow::Owned)
        .unwrap_or(text)
}

fn translate(formula: &str, write: bool) -> Cow<'_, str> {
    if !formula.contains('(') || (!write && !formula.contains('_')) {
        return Cow::Borrowed(formula);
    }
    let mut result = String::new();
    let mut chars = formula.char_indices().peekable();
    let mut last = 0;
    let mut brackets = 0usize;
    let is_word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\');
    while let Some((start, c)) = chars.next() {
        if c == '[' {
            brackets += 1;
            continue;
        }
        if c == ']' {
            brackets = brackets.saturating_sub(1);
            continue;
        }
        if brackets > 0 {
            continue;
        }
        if matches!(c, '\'' | '"') {
            while let Some((_, quoted)) = chars.next() {
                if quoted == c && chars.next_if(|(_, next)| *next == c).is_none() {
                    break;
                }
            }
            continue;
        }
        if !is_word(c) {
            continue;
        }
        while chars.next_if(|(_, part)| is_word(*part)).is_some() {}
        let Some(&(end, _)) = chars.peek() else { break };
        if !formula[end..].trim_start().starts_with('(') {
            continue;
        }
        let token = &formula[start..end];
        let name = if write {
            token
        } else if token
            .get(..PREFIX.len())
            .is_some_and(|p| p.eq_ignore_ascii_case(PREFIX))
        {
            &token[PREFIX.len()..]
        } else {
            continue;
        };
        let ws =
            |name: &str| name.eq_ignore_ascii_case("FILTER") || name.eq_ignore_ascii_case("SORT");
        let name = if !write
            && name
                .get(..6)
                .is_some_and(|s| s.eq_ignore_ascii_case("_xlws."))
            && ws(&name[6..])
        {
            &name[6..]
        } else {
            name
        };
        // The INTL pair normally uses bare names. Also read prefixed forms from other producers.
        if !FUTURE.iter().any(|n| name.eq_ignore_ascii_case(n))
            && (write
                || !(name.eq_ignore_ascii_case("WORKDAY.INTL")
                    || name.eq_ignore_ascii_case("NETWORKDAYS.INTL")))
        {
            continue;
        }
        result.push_str(&formula[last..start]);
        if write {
            result.push_str(PREFIX);
            if ws(name) {
                result.push_str("_xlws.");
            }
        }
        result.push_str(name);
        last = end;
    }
    if last == 0 {
        return Cow::Borrowed(formula);
    }
    result.push_str(&formula[last..]);
    Cow::Owned(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn spill_references_preserve_quotes_and_sheet_qualifiers() {
        let raw = r#"SUM('一 月'!$A$2#,B3#,"C2#",#REF!,Table1[#All])"#;
        let xml = r#"SUM(_xlfn.ANCHORARRAY('一 月'!$A$2),_xlfn.ANCHORARRAY(B3),"C2#",#REF!,Table1[#All])"#;
        assert_eq!(encode(raw), xml);
        assert_eq!(decode(xml), raw);
        assert_eq!(
            decode(r#""_xlfn.ANCHORARRAY(B2)""#),
            r#""_xlfn.ANCHORARRAY(B2)""#
        );
    }

    #[test]
    fn array_names_round_trip_without_modifying_text() {
        let local = r#"SORT(UNIQUE(FILTER(A1:C9,B1:B9="SORT(")),2,-1)"#;
        let excel =
            r#"_xlfn._xlws.SORT(_xlfn.UNIQUE(_xlfn._xlws.FILTER(A1:C9,B1:B9="SORT(")),2,-1)"#;
        assert_eq!(encode(local), excel);
        assert_eq!(decode(excel), local);
        assert_eq!(encode(excel), excel);
        assert_eq!(decode("_xlfn._xlws.UNKNOWN(A1)"), "_xlfn._xlws.UNKNOWN(A1)");
    }

    #[test]
    fn changes_only_supported_function_calls() {
        let raw = r#"IF(A1="DAYS(""XLOOKUP(""",isoweeknum ('DAYS(''1'!B1),DAYS(A2,A3))"#;
        let xml =
            r#"IF(A1="DAYS(""XLOOKUP(""",_xlfn.isoweeknum ('DAYS(''1'!B1),_xlfn.DAYS(A2,A3))"#;
        assert_eq!(encode(raw), xml);
        assert_eq!(decode(xml), raw);
        assert_eq!(encode(xml), xml);
        assert_eq!(decode("_xlfn.WORKDAY.INTL(A1,3)"), "WORKDAY.INTL(A1,3)");
        let unchanged = "_xlfn.UNKNOWN([DAYS()],A1)+MY.DAYS(2)+WEEKNUM(B1)+NETWORKDAYS.INTL(A1,B1)";
        assert_eq!(encode(unchanged), unchanged);
        assert_eq!(decode(unchanged), unchanged);
    }
}
