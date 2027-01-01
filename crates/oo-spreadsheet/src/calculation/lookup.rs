//! One-dimensional key search over lazy local ranges and authorized import blocks.
//! Only the matching result cell is evaluated. Logical offsets retain empty rows.
use super::*;
use std::cmp::Ordering;

fn invalid(at: &CellAddress, message: &str) -> FormulaCalculationError {
    FormulaCalculationError::TypeMismatch {
        cell: at.clone(),
        operation: message.into(),
    }
}

fn missing(at: &CellAddress) -> FormulaCalculationError {
    FormulaCalculationError::NotAvailable { cell: at.clone() }
}

// Unlike arithmetic coercion, looking up numeric 7 must not match employee ID "007".
fn compare(a: &CalculatedValue, b: &CalculatedValue) -> Option<Ordering> {
    use CalculatedValue::*;
    match (a, b) {
        (Number(x), Number(y)) => x.partial_cmp(y),
        (Bool(x), Bool(y)) => Some(x.cmp(y)),
        (Blank, Blank) => Some(Ordering::Equal),
        (Text(x), Text(y)) => Some(
            x.chars()
                .flat_map(char::to_lowercase)
                .cmp(y.chars().flat_map(char::to_lowercase)),
        ),
        _ => None,
    }
}

#[derive(Clone, Copy, PartialEq)]
enum Part {
    Star,
    One,
    Literal(char),
}

struct Pattern(Vec<Part>);
impl Pattern {
    fn new(text: &str) -> Option<Self> {
        if !text.contains(['*', '?', '~']) {
            return None;
        }
        let mut parts = Vec::new();
        let mut chars = text.chars().flat_map(char::to_lowercase).peekable();
        while let Some(c) = chars.next() {
            parts.push(match c {
                '~' if matches!(chars.peek(), Some('*' | '?' | '~')) => {
                    Part::Literal(chars.next().unwrap())
                }
                '?' => Part::One,
                '*' if parts.last() == Some(&Part::Star) => continue,
                '*' => Part::Star,
                _ => Part::Literal(c),
            });
        }
        Some(Self(parts))
    }
    fn matches(&self, text: &str) -> bool {
        let chars: Vec<_> = text.chars().flat_map(char::to_lowercase).collect();
        let (mut i, mut j) = (0, 0);
        let mut star = None;
        while i < chars.len() {
            match self.0.get(j) {
                Some(Part::Star) => {
                    j += 1;
                    star = Some((i, j));
                }
                Some(Part::One) => {
                    i += 1;
                    j += 1;
                }
                Some(Part::Literal(c)) if *c == chars[i] => {
                    i += 1;
                    j += 1;
                }
                _ => {
                    let Some((consumed, next)) = star else {
                        return false;
                    };
                    i = consumed + 1;
                    j = next;
                    star = Some((i, j));
                }
            }
        }
        self.0[j..].iter().all(|p| *p == Part::Star)
    }
}

pub(super) fn wildcard_criterion(mask: &str, value: &CalculatedValue) -> Option<bool> {
    let pattern = Pattern::new(mask)?;
    Some(matches!(value,CalculatedValue::Text(s) if pattern.matches(s)))
}

#[derive(Clone, Copy, PartialEq)]
enum Mode {
    Exact,
    Wildcard,
    Smaller,
    Larger,
}

struct Search {
    mode: Mode,
    direction: i8,
    // MATCH, LOOKUP and V/HLOOKUP use the last eligible sorted threshold.
    last_equal: bool,
}

impl Search {
    fn classic(kind: i8) -> Self {
        Self {
            mode: match kind {
                1 => Mode::Smaller,
                -1 => Mode::Larger,
                _ => Mode::Wildcard,
            },
            direction: 1,
            last_equal: kind != 0,
        }
    }
    fn modern(
        at: &CellAddress,
        kind: f64,
        direction: f64,
    ) -> Result<Self, FormulaCalculationError> {
        let mode = match kind {
            0. => Mode::Exact,
            -1. => Mode::Smaller,
            1. => Mode::Larger,
            2. => Mode::Wildcard,
            _ => return Err(invalid(at, "匹配模式应为 0、-1、1 或 2")),
        };
        if !matches!(direction, 1. | -1. | 2. | -2.)
            || (direction.abs() == 2. && mode == Mode::Wildcard)
        {
            return Err(invalid(at, "查找方向无效，二分查找不能使用通配符"));
        }
        Ok(Self {
            mode,
            direction: direction as i8,
            last_equal: false,
        })
    }
    fn accepts(&self, order: Ordering) -> bool {
        matches!(
            (self.mode, order),
            (Mode::Smaller, Ordering::Less) | (Mode::Larger, Ordering::Greater)
        )
    }
}

#[derive(Clone, Copy)]
struct Vector<'m, 'a> {
    matrix: &'m Matrix<'a>,
    horizontal: bool,
    lane: u32,
}

impl<'m, 'a> Vector<'m, 'a> {
    fn one(at: &CellAddress, matrix: &'m Matrix<'a>) -> Result<Self, FormulaCalculationError> {
        if matrix.width > 1 && matrix.height > 1 {
            return Err(invalid(at, "查找区域必须为一行或一列"));
        }
        Ok(Self {
            matrix,
            horizontal: matrix.height == 1,
            lane: 0,
        })
    }

    fn len(self) -> u32 {
        if self.horizontal {
            self.matrix.width
        } else {
            self.matrix.height
        }
    }

    fn read(
        self,
        calc: &mut Calculator,
        i: u32,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        if self.horizontal {
            self.matrix.read(calc, self.lane, i)
        } else {
            self.matrix.read(calc, i, self.lane)
        }
    }

    fn result(
        self,
        calc: &mut Calculator,
        i: u32,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        match self.read(calc, i)? {
            CalculatedValue::Blank => Ok(CalculatedValue::Number(0.)),
            v => Ok(v),
        }
    }

    fn find(
        self,
        calc: &mut Calculator,
        needle: &CalculatedValue,
        search: Search,
    ) -> Result<Option<u32>, FormulaCalculationError> {
        let length = self.len();
        if search.direction.abs() == 2 {
            // Probe a sorted vector directly without enumerating the cells.
            // Empty or mixed-type entries have no ordering relative to the
            // key, so use the sparse scan below if one is encountered.
            let (mut lo, mut hi) = (0, length);
            let mut candidate = None;
            while lo < hi {
                let mid = lo + (hi - lo) / 2;
                let key = self.read(calc, mid)?;
                let Some(order) = compare(&key, needle) else {
                    break;
                };
                if order == Ordering::Equal {
                    return Ok(Some(mid));
                }
                if search.accepts(order) {
                    candidate = Some(mid);
                }
                if (order == Ordering::Less) == (search.direction > 0) {
                    lo = mid + 1;
                } else {
                    hi = mid;
                }
            }
            if lo == hi {
                return Ok(candidate);
            }
        }
        let mut keys: Vec<u32> = match &self.matrix.source {
            MatrixSource::Values(..) | MatrixSource::Computed(_) => (0..length).collect(),
            MatrixSource::Local(origin) => calc
                .populated_offsets(
                    origin,
                    if self.horizontal { length } else { 1 },
                    if self.horizontal { 1 } else { length },
                )
                .into_iter()
                .map(|i| i as u32)
                .collect(),
        };
        // For an omitted XLOOKUP key the first/last unoccupied cell is a real candidate.
        if matches!(needle, CalculatedValue::Blank) && keys.len() < length as usize {
            if search.direction < 0 {
                let suffix = keys
                    .iter()
                    .rev()
                    .zip((0..length).rev())
                    .take_while(|(k, i)| **k == *i)
                    .count();
                keys.insert(keys.len() - suffix, length - 1 - suffix as u32);
            } else {
                let prefix = keys
                    .iter()
                    .enumerate()
                    .take_while(|(i, k)| **k == *i as u32)
                    .count();
                keys.insert(prefix, prefix as u32);
            }
        }
        if search.direction == -1 {
            keys.reverse();
        }
        let pattern = match needle {
            CalculatedValue::Text(s) if search.mode == Mode::Wildcard => Pattern::new(s),
            _ => None,
        };
        let mut best: Option<(u32, CalculatedValue)> = None;
        for i in keys {
            let key = self.read(calc, i)?;
            if let Some(p) = &pattern {
                if matches!(&key,CalculatedValue::Text(s) if p.matches(s)) {
                    return Ok(Some(i));
                }
                continue;
            }
            let Some(order) = compare(&key, needle) else {
                continue;
            };
            if order == Ordering::Equal {
                if !search.last_equal {
                    return Ok(Some(i));
                }
                best = Some((i, key));
            } else if search.accepts(order)
                && best.as_ref().is_none_or(|(_, previous)| {
                    compare(previous, &key)
                        .is_some_and(|o| o == order || (search.last_equal && o == Ordering::Equal))
                })
            {
                best = Some((i, key));
            }
        }
        Ok(best.map(|(i, _)| i))
    }
}

impl Matrix<'_> {
    pub(super) fn lookup_value(
        &self,
        calc: &mut Calculator,
        offset: u32,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let value = self.read(calc, offset / self.width, offset % self.width)?;
        Ok(if value == CalculatedValue::Blank {
            CalculatedValue::Number(0.)
        } else {
            value
        })
    }
}

impl<'a> Calculator<'a> {
    pub(super) fn xlookup_fallback(
        &mut self,
        at: &CellAddress,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        match args.get(3) {
            None | Some(Expr::Omitted) => Err(missing(at)),
            Some(fallback) => self.evaluate_expression(at, fallback),
        }
    }

    // Keep the selected row/column lazy. INDEX and a second XLOOKUP can
    // consume a slice directly, and errors in unselected lanes stay local.
    pub(super) fn xlookup_selection(
        &mut self,
        at: &CellAddress,
        args: &[Expr],
    ) -> Result<Option<Matrix<'a>>, FormulaCalculationError> {
        if !(3..=6).contains(&args.len()) {
            return Err(invalid(at, "XLOOKUP 需要 3 到 6 个参数"));
        }
        let needle = if matches!(args[0], Expr::Omitted) {
            CalculatedValue::Blank
        } else {
            self.evaluate_expression(at, &args[0])?
        };
        let keys = self.matrix(at, &args[1])?;
        let input = Vector::one(at, &keys)?;
        let mut output = self.matrix(at, &args[2])?;
        let across = keys.width == 1 && keys.height == output.height;
        let down = keys.height == 1 && keys.width == output.width;
        if !(across || down) {
            return Err(invalid(at, "纵向查找需行数一致，横向查找需列数一致"));
        }
        let search = Search::modern(
            at,
            self.optional_number(at, args, 4, 0.)?,
            self.optional_number(at, args, 5, 1.)?,
        )?;
        let Some(i) = input.find(self, &needle, search)? else {
            return Ok(None);
        };
        let (row, column) = if across {
            output.height = 1;
            (i, 0)
        } else {
            output.width = 1;
            (0, i)
        };
        match &mut output.source {
            MatrixSource::Local(origin) => {
                origin.row += row;
                origin.column += column;
            }
            MatrixSource::Computed(buffer) => buffer.crop(row, column),
            MatrixSource::Values(values, stride) => {
                *values = &values[(row * *stride + column) as usize..];
            }
        }
        Ok(Some(output))
    }

    pub(super) fn lookup_function(
        &mut self,
        at: &CellAddress,
        name: &str,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let count = match name {
            "MATCH" | "LOOKUP" => 2..=3,
            "XMATCH" => 2..=4,
            "XLOOKUP" => 3..=6,
            _ => 3..=4,
        };
        if !count.contains(&args.len()) {
            return Err(invalid(at, "查找函数的参数数量不正确"));
        }
        if name == "XLOOKUP" {
            return match self.xlookup_selection(at, args)? {
                Some(selection) => selection.lookup_value(self, 0),
                None => self.xlookup_fallback(at, args),
            };
        }
        let needle = self.evaluate_expression(at, &args[0])?;
        let keys = self.matrix(at, &args[1])?;
        match name {
            "VLOOKUP" | "HLOOKUP" => {
                let horizontal = name == "HLOOKUP";
                let index = self.single_number(at, args, 2)? as u32;
                if index == 0 {
                    return Err(invalid(at, "返回行列序号从 1 开始"));
                }
                if index > if horizontal { keys.height } else { keys.width } {
                    return Err(FormulaCalculationError::InvalidReference { cell: at.clone() });
                }
                let approx = match args.get(3) {
                    None | Some(Expr::Omitted) => true,
                    Some(value) => is_truthy(at, self.evaluate_expression(at, value)?)?,
                };
                let first = Vector {
                    matrix: &keys,
                    horizontal,
                    lane: 0,
                };
                let i = first
                    .find(self, &needle, Search::classic(i8::from(approx)))?
                    .ok_or_else(|| missing(at))?;
                Vector {
                    lane: index - 1,
                    ..first
                }
                .result(self, i)
            }
            "LOOKUP" => {
                let output;
                let (first, last) = if args.len() == 3 {
                    output = self.matrix(at, &args[2])?;
                    (Vector::one(at, &keys)?, Vector::one(at, &output)?)
                } else {
                    let horizontal = keys.width > keys.height;
                    let first = Vector {
                        matrix: &keys,
                        horizontal,
                        lane: 0,
                    };
                    (
                        first,
                        Vector {
                            lane: if horizontal {
                                keys.height - 1
                            } else {
                                keys.width - 1
                            },
                            ..first
                        },
                    )
                };
                if first.len() != last.len() {
                    return Err(missing(at));
                }
                let i = first
                    .find(self, &needle, Search::classic(1))?
                    .ok_or_else(|| missing(at))?;
                last.result(self, i)
            }
            "MATCH" | "XMATCH" => {
                let input = Vector::one(at, &keys)?;
                let search = if name == "MATCH" {
                    let kind = self.optional_number(at, args, 2, 1.)?;
                    if !matches!(kind, 0. | 1. | -1.) {
                        return Err(invalid(at, "MATCH 匹配类型应为 0、1 或 -1"));
                    }
                    Search::classic(kind as i8)
                } else {
                    Search::modern(
                        at,
                        self.optional_number(at, args, 2, 0.)?,
                        self.optional_number(at, args, 3, 1.)?,
                    )?
                };
                let i = input
                    .find(self, &needle, search)?
                    .ok_or_else(|| missing(at))?;
                Ok(CalculatedValue::Number((i + 1) as f64))
            }
            _ => unreachable!(),
        }
    }
}
