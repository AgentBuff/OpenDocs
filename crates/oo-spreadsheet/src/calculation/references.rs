//! Reference-valued functions. Only resolve coordinates in the current model.
//! In particular, cell text passed to INDIRECT is never run as a formula.
use super::*;
use crate::{MAX_SHEET_COLUMNS, MAX_SHEET_ROWS};

#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub(crate) struct LocalArea {
    pub(crate) origin: CellAddress,
    pub(crate) width: u32,
    pub(crate) height: u32,
}

impl LocalArea {
    pub(crate) fn contains(&self, source: &CellAddress) -> bool {
        self.origin.sheet_id == source.sheet_id
            && (self.origin.row..self.origin.row + self.height).contains(&source.row)
            && (self.origin.column..self.origin.column + self.width).contains(&source.column)
    }
}

impl Expr {
    pub(super) fn dynamic_reference(&self) -> bool {
        matches!(self, Self::Span(..))
            || matches!(self, Self::Function {name,..} if name.eq_ignore_ascii_case("INDIRECT")
            || name.eq_ignore_ascii_case("OFFSET") || name.eq_ignore_ascii_case("ANCHORARRAY"))
    }

    pub(super) fn reference_endpoint(&self) -> bool {
        matches!(self, Expr::Reference(_))
            || self.dynamic_reference()
            || matches!(self, Expr::Function {name,..} if name.eq_ignore_ascii_case("INDEX"))
    }
}

fn invalid(at: &CellAddress) -> FormulaCalculationError {
    FormulaCalculationError::InvalidReference { cell: at.clone() }
}

// Only references allowed here. Do not use a general expression parser for text.
fn a1(input: &str) -> Option<Expr> {
    match Lexer::new(input).tokenize().as_slice() {
        [Token::Reference(r), Token::End] => Some(Expr::Reference(r.clone())),
        [Token::AxisRange(start, end), Token::End]
        | [Token::Reference(start), Token::Colon, Token::Reference(end), Token::End] => {
            let mut end = end.clone();
            if end.sheet.is_none() {
                end.sheet.clone_from(&start.sheet);
            }
            Some(Expr::Range {
                start: start.clone(),
                end,
            })
        }
        _ => None,
    }
}

fn r1c1(at: &CellAddress, input: &str) -> Option<Expr> {
    fn coordinate(part: &str, here: u32) -> Option<u32> {
        if part.is_empty() {
            return Some(here);
        }
        if let Some(offset) = part.strip_prefix('[').and_then(|s| s.strip_suffix(']')) {
            return here.checked_add_signed(offset.parse().ok()?);
        }
        part.parse::<u32>().ok()?.checked_sub(1)
    }
    let chars: Vec<_> = input.chars().collect();
    let (sheet, pos) = crate::formula::parse_sheet_prefix(&chars, 0);
    let text = chars[pos..].iter().collect::<String>().to_ascii_uppercase();
    let cell = |s: &str| {
        let (r, c) = s.strip_prefix('R')?.split_once('C')?;
        Some(Reference {
            sheet: sheet.clone(),
            row: coordinate(r, at.row)?,
            column: coordinate(c, at.column)?,
        })
    };
    if let Some((a, b)) = text.split_once(':') {
        if let (Some(start), Some(end)) = (cell(a), cell(b)) {
            return Some(Expr::Range { start, end });
        }
        let axis = |s: &str, end: bool| {
            let (row, column) = if let Some(r) = s.strip_prefix('R') {
                (
                    coordinate(r, at.row)?,
                    if end { MAX_SHEET_COLUMNS - 1 } else { 0 },
                )
            } else {
                (
                    if end { MAX_SHEET_ROWS - 1 } else { 0 },
                    coordinate(s.strip_prefix('C')?, at.column)?,
                )
            };
            Some(Reference {
                sheet: sheet.clone(),
                row,
                column,
            })
        };
        if a.as_bytes().first() != b.as_bytes().first() {
            return None;
        }
        Some(Expr::Range {
            start: axis(a, false)?,
            end: axis(b, true)?,
        })
    } else {
        Some(Expr::Reference(cell(&text)?))
    }
}

impl Calculator<'_> {
    fn a1_style(
        &mut self,
        at: &CellAddress,
        arg: Option<&Expr>,
    ) -> Result<bool, FormulaCalculationError> {
        match arg {
            None | Some(Expr::Omitted) => Ok(true),
            Some(expr) => is_truthy(at, self.evaluate_expression(at, expr)?),
        }
    }

    fn indirect(
        &mut self,
        at: &CellAddress,
        args: &[Expr],
    ) -> Result<LocalArea, FormulaCalculationError> {
        if !(1..=2).contains(&args.len()) {
            return Err(invalid(at));
        }
        let input = self.text_arg(at, args, 0)?;
        let input = input.trim();
        let style = self.a1_style(at, args.get(1))?;
        let bound = self.names.bind(&at.sheet_id, input);
        let expr = if style || bound != input {
            a1(&bound)
        } else {
            r1c1(at, input)
        }
        .ok_or_else(|| invalid(at))?;
        self.local_area(at, &expr).map_err(|_| invalid(at))
    }

    fn offset(
        &mut self,
        at: &CellAddress,
        args: &[Expr],
    ) -> Result<LocalArea, FormulaCalculationError> {
        if !(3..=5).contains(&args.len()) {
            return Err(invalid(at));
        }
        let mut area = self.local_area(at, &args[0])?;
        let dr = self.single_number(at, args, 1)? as i32;
        let dc = self.single_number(at, args, 2)? as i32;
        area.origin.row = area
            .origin
            .row
            .checked_add_signed(dr)
            .ok_or_else(|| invalid(at))?;
        area.origin.column = area
            .origin
            .column
            .checked_add_signed(dc)
            .ok_or_else(|| invalid(at))?;
        area.height = self.optional_number(at, args, 3, area.height.into())? as u32;
        area.width = self.optional_number(at, args, 4, area.width.into())? as u32;
        if area.height == 0
            || area.width == 0
            || area.origin.row >= MAX_SHEET_ROWS
            || area.origin.column >= MAX_SHEET_COLUMNS
            || area.height > MAX_SHEET_ROWS - area.origin.row
            || area.width > MAX_SHEET_COLUMNS - area.origin.column
        {
            return Err(invalid(at));
        }
        Ok(area)
    }

    pub(super) fn reference_value(
        &mut self,
        at: &CellAddress,
        expr: &Expr,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let area = self.local_area(at, expr)?;
        if matches!(expr, Expr::Function{name,..} if name.eq_ignore_ascii_case("ANCHORARRAY")) {
            return self.value_at(&area.origin);
        }
        // Scalar consumers intersect a single row or column with the formula cell.
        let mut cell = area.origin;
        if area.height > 1
            && area.width == 1
            && (cell.row..cell.row + area.height).contains(&at.row)
        {
            cell.row = at.row;
        } else if area.width > 1
            && area.height == 1
            && (cell.column..cell.column + area.width).contains(&at.column)
        {
            cell.column = at.column;
        } else if area.height > 1 || area.width > 1 {
            return Err(FormulaCalculationError::UnsupportedRange { cell: at.clone() });
        }
        self.value_at(&cell)
    }

    pub(super) fn local_area(
        &mut self,
        at: &CellAddress,
        expr: &Expr,
    ) -> Result<LocalArea, FormulaCalculationError> {
        match expr {
            Expr::Reference(r) => Ok(LocalArea {
                origin: self.resolve_coordinate(at, r)?,
                width: 1,
                height: 1,
            }),
            Expr::Range { start, end } => {
                let a = self.resolve_coordinate(at, start)?;
                let b = self.resolve_coordinate(at, end)?;
                if a.sheet_id != b.sheet_id {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: at.clone(),
                        operation: "跨工作表范围".into(),
                    });
                }
                Ok(LocalArea {
                    width: a.column.abs_diff(b.column) + 1,
                    height: a.row.abs_diff(b.row) + 1,
                    origin: CellAddress {
                        sheet_id: a.sheet_id,
                        row: a.row.min(b.row),
                        column: a.column.min(b.column),
                    },
                })
            }
            Expr::Span(start, end) => {
                let a = self.local_area(at, start)?;
                let b = self.local_area(at, end)?;
                if a.origin.sheet_id != b.origin.sheet_id {
                    return Err(invalid(at));
                }
                let row = a.origin.row.min(b.origin.row);
                let column = a.origin.column.min(b.origin.column);
                let area = LocalArea {
                    width: (a.origin.column + a.width).max(b.origin.column + b.width) - column,
                    height: (a.origin.row + a.height).max(b.origin.row + b.height) - row,
                    origin: CellAddress {
                        sheet_id: a.origin.sheet_id,
                        row,
                        column,
                    },
                };
                if let Some(trace) = &mut self.reference_trace {
                    trace.entry(at.clone()).or_default().push(area.clone());
                }
                Ok(area)
            }
            Expr::Function { name, args }
                if name.eq_ignore_ascii_case("INDEX") && (2..=3).contains(&args.len()) =>
            {
                let mut area = self.local_area(at, &args[0])?;
                let row = self.single_number(at, args, 1)? as i64;
                let column = self.optional_number(at, args, 2, 1.)? as i64;
                if !(0..=i64::from(area.height)).contains(&row)
                    || !(0..=i64::from(area.width)).contains(&column)
                {
                    return Err(invalid(at));
                }
                if row > 0 {
                    area.origin.row += row as u32 - 1;
                    area.height = 1;
                }
                if column > 0 {
                    area.origin.column += column as u32 - 1;
                    area.width = 1;
                }
                Ok(area)
            }
            Expr::Function { name, args } if expr.dynamic_reference() => {
                let area = if name.eq_ignore_ascii_case("ANCHORARRAY") {
                    let [Expr::Reference(anchor)] = args.as_slice() else {
                        return Err(invalid(at));
                    };
                    let origin = self.resolve_coordinate(at, anchor)?;
                    let ctx = self.context.ok_or_else(|| invalid(at))?;
                    let &(width, height) = ctx
                        .arrays
                        .ranges
                        .get(&origin)
                        .or_else(|| ctx.imports.ranges.get(&origin))
                        .ok_or_else(|| invalid(at))?;
                    LocalArea {
                        origin,
                        width,
                        height,
                    }
                } else if name.eq_ignore_ascii_case("OFFSET") {
                    self.offset(at, args)?
                } else {
                    self.indirect(at, args)?
                };
                if let Some(trace) = &mut self.reference_trace {
                    trace.entry(at.clone()).or_default().push(area.clone());
                }
                Ok(area)
            }
            Expr::InvalidReference => Err(invalid(at)),
            _ => Err(FormulaCalculationError::UnsupportedRange { cell: at.clone() }),
        }
    }

    pub(super) fn address_text(
        &mut self,
        at: &CellAddress,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        if !(2..=5).contains(&args.len()) {
            return Err(invalid(at));
        }
        let row = self.single_number(at, args, 0)? as i64;
        let col = self.single_number(at, args, 1)? as i64;
        let mode = self.optional_number(at, args, 2, 1.)? as u32;
        let style = self.a1_style(at, args.get(3))?;
        let fixed_row = matches!(mode, 1 | 2);
        let fixed_col = matches!(mode, 1 | 3);
        if !(1..=4).contains(&mode)
            || row > i64::from(MAX_SHEET_ROWS)
            || col > i64::from(MAX_SHEET_COLUMNS)
            || (style || fixed_row) && row < 1
            || (style || fixed_col) && col < 1
            || row < -i64::from(MAX_SHEET_ROWS)
            || col < -i64::from(MAX_SHEET_COLUMNS)
        {
            return Err(invalid(at));
        }
        let mut text = String::new();
        if args.len() == 5 && !matches!(args[4], Expr::Omitted) {
            let sheet = self.text_arg(at, args, 4)?;
            if !sheet.is_empty() {
                if sheet.chars().all(crate::formula::is_sheet_char) {
                    text.push_str(&sheet);
                } else {
                    text.push_str(&format!("'{}'", sheet.replace('\'', "''")));
                }
                text.push('!');
            }
        }
        if style {
            if fixed_col {
                text.push('$');
            }
            text.push_str(&crate::formula::column_label(col as u32 - 1));
            if fixed_row {
                text.push('$');
            }
            text.push_str(&row.to_string());
        } else {
            let axis = |n: i64, fixed: bool| {
                if fixed {
                    n.to_string()
                } else {
                    format!("[{n}]")
                }
            };
            text.push_str(&format!(
                "R{}C{}",
                axis(row, fixed_row),
                axis(col, fixed_col)
            ));
        }
        Ok(CalculatedValue::Text(text))
    }
}
