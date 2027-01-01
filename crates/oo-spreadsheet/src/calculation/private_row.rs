//! Eligibility for ordinary worksheets with per-row writer isolation.
//! Use the calculator's AST, including references in untaken branches. A
//! function that fetches data or constructs an address is never a row input.
use super::{CellAddress, Expr, Parser, Reference, Token};
use oo_schema::GridRange;

/// Every referenced rectangle must be local to this row, exclude the
/// destination and be readable by the writer. Never evaluate to check access.
pub fn private_row_formula(
    row: u32,
    column: u32,
    formula: &str,
    readable: impl Fn(GridRange) -> bool,
) -> bool {
    if formula.len() > 32768 || row >= crate::MAX_SHEET_ROWS || column >= crate::MAX_SHEET_COLUMNS {
        return false;
    }
    inspect_inputs(row, column, formula, local_function, |first, last, area| {
        first.is_none()
            && last.is_none()
            && area.start_row == row
            && area.end_row == row
            && !(area.start_column..=area.end_column).contains(&column)
            && readable(area)
    })
}

/// Check the parser tree, including inactive branches. Callers define their
/// function and cell policies independently of formula evaluation.
pub(crate) fn inspect_inputs(
    row: u32,
    column: u32,
    formula: &str,
    allowed: impl Fn(&str) -> bool,
    mut readable: impl FnMut(Option<&str>, Option<&str>, GridRange) -> bool,
) -> bool {
    let mut local = |a: &Reference, b: &Reference| {
        let area = GridRange {
            start_row: a.row.min(b.row),
            end_row: a.row.max(b.row),
            start_column: a.column.min(b.column),
            end_column: a.column.max(b.column),
        };
        area.end_row < crate::MAX_SHEET_ROWS
            && area.end_column < crate::MAX_SHEET_COLUMNS
            && readable(a.sheet.as_deref(), b.sheet.as_deref(), area)
    };
    let parser = Parser::new(formula);
    // Bound the recursive descent before parsing a formula supplied by a client.
    if parser.tokens.len() > 1024 {
        return false;
    }
    let (mut depth, mut signs) = (0usize, 0usize);
    for token in &parser.tokens {
        if matches!(
            token,
            Token::AxisRange(..) | Token::InvalidReference | Token::ExternalWorkbook
        ) {
            return false;
        }
        if matches!(token, Token::LeftParen) {
            depth += 1;
        }
        if matches!(token, Token::RightParen) {
            depth = depth.saturating_sub(1);
        }
        if matches!(token, Token::Plus | Token::Minus) {
            signs += 1;
        } else {
            signs = 0;
        }
        if depth > 48 || signs > 32 {
            return false;
        }
    }
    let address = CellAddress {
        sheet_id: String::new(),
        row,
        column,
    };
    let Ok(expression) = parser.parse(&address) else {
        return false;
    };
    let mut todo = vec![&expression];
    while let Some(node) = todo.pop() {
        match node {
            Expr::Span(..) | Expr::InvalidReference => return false,
            Expr::Number(_) | Expr::Text(_) | Expr::Omitted => (),
            Expr::Reference(r) => {
                if !local(r, r) {
                    return false;
                }
            }
            Expr::Range { start, end } => {
                if !local(start, end) {
                    return false;
                }
            }
            Expr::Unary { value, .. } => todo.push(value),
            Expr::Binary { left, right, .. } => {
                todo.push(left);
                todo.push(right);
            }
            Expr::Function { name, args } => {
                // Opt in only functions known to operate on explicit inputs.
                if !allowed(&name.to_ascii_uppercase()) {
                    return false;
                }
                todo.extend(args);
            }
        }
    }
    true
}

pub(super) fn local_function(name: &str) -> bool {
    matches!(
        name,
        "SUM"
            | "AVERAGE"
            | "AVG"
            | "MIN"
            | "MAX"
            | "COUNT"
            | "ROUND"
            | "ROUNDUP"
            | "ROUNDDOWN"
            | "ABS"
            | "INT"
            | "MOD"
            | "POWER"
            | "SQRT"
            | "CEILING"
            | "FLOOR"
            | "AND"
            | "OR"
            | "TRUE"
            | "FALSE"
            | "NOT"
            | "IF"
            | "IFERROR"
            | "CONCAT"
            | "LEFT"
            | "RIGHT"
            | "MID"
            | "LEN"
            | "UPPER"
            | "LOWER"
            | "TRIM"
            | "SUBSTITUTE"
            | "REPLACE"
            | "FIND"
            | "SEARCH"
            | "EXACT"
            | "TEXTJOIN"
            | "COUNTA"
            | "COUNTIF"
            | "SUMIF"
            | "AVERAGEIF"
            | "MEDIAN"
            | "STDEV.S"
            | "STDEV"
            | "LARGE"
            | "SMALL"
            | "TODAY"
            | "NOW"
            | "DATE"
            | "YEAR"
            | "MONTH"
            | "DAY"
            | "VLOOKUP"
            | "HLOOKUP"
            | "MATCH"
            | "XMATCH"
            | "LOOKUP"
            | "ISERR"
            | "NA"
            | "INDEX"
            | "XLOOKUP"
            | "PV"
            | "FV"
            | "PMT"
            | "NPV"
            | "IRR"
            | "COUNTIFS"
            | "SUMIFS"
            | "AVERAGEIFS"
            | "COUNTBLANK"
            | "SUMPRODUCT"
            | "PRODUCT"
            | "RANK"
            | "STDEV.P"
            | "IFS"
            | "IFNA"
            | "SWITCH"
            | "XOR"
            | "CONCATENATE"
            | "PROPER"
            | "REPT"
            | "VALUE"
            | "TEXT"
            | "T"
            | "EDATE"
            | "EOMONTH"
            | "DATEDIF"
            | "WEEKDAY"
            | "DAYS"
            | "NETWORKDAYS"
            | "WORKDAY"
            | "NETWORKDAYS.INTL"
            | "WORKDAY.INTL"
            | "WEEKNUM"
            | "ISOWEEKNUM"
            | "DATEVALUE"
            | "TIMEVALUE"
            | "TIME"
            | "HOUR"
            | "MINUTE"
            | "SECOND"
            | "PI"
            | "LN"
            | "LOG"
            | "LOG10"
            | "EXP"
            | "SIGN"
            | "TRUNC"
            | "EVEN"
            | "ODD"
            | "MROUND"
            | "ISBLANK"
            | "ISNUMBER"
            | "ISTEXT"
            | "ISERROR"
            | "ISNA"
            | "ISLOGICAL"
            | "ROW"
            | "COLUMN"
            | "ROWS"
            | "COLUMNS"
            | "CHOOSE"
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn checks_actual_ast_including_every_argument() {
        let ok = |s| private_row_formula(1, 3, s, |_| true);
        for f in [
            r#"=IF(A2="A100",ROUND(sum($B2:C$2),2),0)"#,
            "=B2*C2",
            "=-A2+1",
            "=ROW()",
            "=IFERROR(1/0,TRUE)",
            "=SUM(C2:A2)",
            "=WORKDAY.INTL(A2,3,,B2:C2)",
            "=NETWORKDAYS(A2,B2,C2)",
            "=IFNA(XMATCH(A2,B2:C2,0,-1),0)",
            "=XLOOKUP(A2,B2:C2,B2:C2,,0,-1)",
        ] {
            assert!(ok(f), "{f}");
        }
        for f in [
            "=A1",
            "=D2",
            "=SUM(C2:E2)",
            "=SUM(A:A)",
            "=SUM(2:2)",
            "=SUM(B2:A3)",
            "=IF(FALSE,B1,A2)",
            "=Sheet1!B2",
            "='表'!B2",
            "=SUM(A2:Sheet2!B2)",
            "=INDIRECT(A2)",
            "=WORKDAY.INTL(A2,3,,B2:B3)",
            "=NETWORKDAYS(A2,B2,C1)",
            "=XLOOKUP(A2,B2:C2,B2:C2,A1,0,-1)",
            "=LOOKUP(A2,B2:C2,B3:C3)",
            "=OFFSET(B2,0,0)",
            "=1+",
            "=#REF!",
            "=XFE2",
            r#"=iferror(IMPORTRANGE("id","A2"),B2)"#,
        ] {
            assert!(!ok(f), "{f}");
        }
    }
    #[test]
    fn checks_interior_of_ranges_and_limits_nesting() {
        assert!(!private_row_formula(1, 3, "=SUM(C2:A2)", |r| {
            !(r.start_column..=r.end_column).contains(&1)
        }));
        assert!(!private_row_formula(
            1,
            3,
            &format!("={}1", "-".repeat(10000)),
            |_| true
        ));
        assert!(!private_row_formula(
            1,
            3,
            &format!("={}1{}", "(".repeat(60), ")".repeat(60)),
            |_| true
        ));
    }
}
