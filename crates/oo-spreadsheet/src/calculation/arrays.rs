//! Bounded dynamic array operations. Matrices remain lazy while matching
//! conditions, so a rejected row cannot introduce errors in returned values.
use super::*;
use std::cmp::Ordering;
use std::collections::{BTreeSet, HashSet};

type Error = FormulaCalculationError;
type Item = Result<CalculatedValue, Error>;
type Output<'a> = Result<Matrix<'a>, Error>;

pub(super) fn supported(name: &str) -> bool {
    [
        "FILTER",
        "SORT",
        "SORTBY",
        "UNIQUE",
        "SEQUENCE",
        "TRANSPOSE",
    ]
    .iter()
    .any(|n| name.eq_ignore_ascii_case(n))
}

pub(super) fn guard(name: &str) -> bool {
    name.eq_ignore_ascii_case("IFERROR") || name.eq_ignore_ascii_case("IFNA")
}

// A scalar expression such as IFERROR(SUM(FILTER(...)),0) stays scalar.
// Inspect only the guarded operand, never the fallback or nested aggregates.
pub(super) fn returns_array(name: &str, args: &[Expr]) -> bool {
    supported(name)
        || (guard(name)
            && args.len() == 2
            && matches!(&args[0], Expr::Function { name, args } if returns_array(name, args) || name.eq_ignore_ascii_case("ANCHORARRAY")))
}

fn invalid(at: &CellAddress, reason: &str) -> Error {
    Error::TypeMismatch {
        cell: at.clone(),
        operation: reason.into(),
    }
}

fn empty(at: &CellAddress) -> Error {
    Error::EmptyArray { cell: at.clone() }
}

fn size(at: &CellAddress, w: u32, h: u32) -> Result<u32, Error> {
    if w == 0 || h == 0 {
        return Err(empty(at));
    }
    w.checked_mul(h)
        .filter(|&count| count <= spill::MAX_OUTPUT)
        .ok_or_else(|| Error::Spill { cell: at.clone() })
}

// Keep errors per element. An error in a returned field should not prevent
// the other fields in that record being read.
pub(super) struct Buffer {
    items: Vec<Result<CalculatedValue, Box<Error>>>,
    stride: u32,
    offset: u32,
}
impl Buffer {
    pub(super) fn get(&self, row: u32, column: u32) -> Item {
        self.items[(self.offset + row * self.stride + column) as usize]
            .as_ref()
            .cloned()
            .map_err(|e| (**e).clone())
    }
    pub(super) fn crop(&mut self, row: u32, column: u32) {
        self.offset += row * self.stride + column;
    }
}
fn build<'a>(
    at: &CellAddress,
    w: u32,
    h: u32,
    mut read: impl FnMut(u32, u32) -> Item,
) -> Output<'a> {
    let count = size(at, w, h)?;
    let mut items = Vec::with_capacity(count as usize);
    let mut bytes = 0usize;
    for i in 0..count {
        let v = match read(i / w, i % w) {
            Ok(CalculatedValue::Blank) => Ok(CalculatedValue::Number(0.)),
            Ok(CalculatedValue::Text(t)) => {
                bytes = bytes.saturating_add(t.len());
                if bytes > 16 * 1024 * 1024 {
                    return Err(Error::Spill { cell: at.clone() });
                }
                Ok(CalculatedValue::Text(t))
            }
            v => v,
        };
        items.push(v.map_err(Box::new));
    }
    Ok(Matrix {
        width: w,
        height: h,
        source: MatrixSource::Computed(Buffer {
            items,
            stride: w,
            offset: 0,
        }),
    })
}

#[derive(Clone, Eq, PartialEq, PartialOrd, Ord, Hash)]
enum Key {
    Number(u64),
    Text(String),
    Bool(bool),
    Error(String),
    Blank,
}
fn key(v: Item) -> Key {
    use CalculatedValue::*;
    match v {
        Ok(Number(n)) => {
            // Monotone unsigned key with a single representation for zero.
            let bits = if n == 0. { 0 } else { n.to_bits() };
            Key::Number(if n < 0. { !bits } else { bits ^ (1 << 63) })
        }
        Ok(Text(t)) => Key::Text(t.to_lowercase()),
        Ok(Bool(b)) => Key::Bool(b),
        Ok(Blank) => Key::Blank,
        Ok(Error { code, .. }) => Key::Error(code.display_text()),
        Err(e) => Key::Error(as_text(&CalculatedValue::from_error(&e))),
    }
}

fn compare(a: &Key, b: &Key, descending: bool) -> Ordering {
    match (a, b) {
        (Key::Blank, _) | (_, Key::Blank) => a.cmp(b),
        _ if descending => b.cmp(a),
        _ => a.cmp(b),
    }
}

pub(super) fn predicate_op(
    at: &CellAddress,
    a: CalculatedValue,
    b: CalculatedValue,
    op: BinOp,
) -> Item {
    use CalculatedValue::*;
    let number = |v| match v {
        Bool(b) => Ok(u8::from(b) as f64),
        _ => number_value(at, v, "数组运算"),
    };
    let result = match op {
        BinOp::Add => number(a)? + number(b)?,
        BinOp::Sub => number(a)? - number(b)?,
        BinOp::Mul => number(a)? * number(b)?,
        BinOp::Div => {
            let d = number(b)?;
            if d == 0. {
                return Err(FormulaCalculationError::DivisionByZero { cell: at.clone() });
            }
            number(a)? / d
        }
        _ => {
            let zero = |like: &CalculatedValue| match like {
                Text(_) => Text(String::new()),
                Bool(_) => Bool(false),
                _ => Number(0.),
            };
            let a = if a == Blank { zero(&b) } else { a };
            let b = if b == Blank { zero(&a) } else { b };
            let order = key(Ok(a)).cmp(&key(Ok(b)));
            return Ok(Bool(match op {
                BinOp::Eq => order.is_eq(),
                BinOp::Ne => order.is_ne(),
                BinOp::Lt => order.is_lt(),
                BinOp::Gt => order.is_gt(),
                BinOp::Le => order.is_le(),
                BinOp::Ge => order.is_ge(),
                _ => unreachable!(),
            }));
        }
    };
    finite_number(at, result)
}

// A scalar broadcasts over one vector. Retain its shape independently of
// length: a one-row mask selects columns, a one-column mask selects rows.
enum Mask<'a> {
    One(CalculatedValue),
    Range(Matrix<'a>),
    Op(Box<Self>, Box<Self>, BinOp),
    Test(String, Box<Self>),
}
impl<'a> Mask<'a> {
    fn parse(calc: &mut Calculator<'a>, at: &CellAddress, e: &Expr) -> Result<Self, Error> {
        Ok(match e {
            Expr::Binary {
                left,
                right,
                operator,
            } => Self::Op(
                Box::new(Self::parse(calc, at, left)?),
                Box::new(Self::parse(calc, at, right)?),
                *operator,
            ),
            Expr::Unary { operator, value } => Self::Op(
                Box::new(Self::One(CalculatedValue::Number(if *operator == '-' {
                    -1.
                } else {
                    1.
                }))),
                Box::new(Self::parse(calc, at, value)?),
                BinOp::Mul,
            ),
            Expr::Function { name, args }
                if args.len() == 1
                    && matches!(
                        name.to_ascii_uppercase().as_str(),
                        "NOT"
                            | "ISNUMBER"
                            | "ISTEXT"
                            | "ISBLANK"
                            | "ISERROR"
                            | "ISNA"
                            | "ISLOGICAL"
                    ) =>
            {
                Self::Test(
                    name.to_ascii_uppercase(),
                    Box::new(Self::parse(calc, at, &args[0])?),
                )
            }
            _ if is_matrix(e) => Self::Range(calc.matrix(at, e)?),
            _ => Self::One(calc.evaluate_expression(at, e)?),
        })
    }
    fn shape(&self, at: &CellAddress) -> Result<(u32, u32), Error> {
        match self {
            Self::One(_) => Ok((1, 1)),
            Self::Range(m) => Ok((m.width, m.height)),
            Self::Test(_, v) => v.shape(at),
            Self::Op(a, b, _) => {
                let a = a.shape(at)?;
                let b = b.shape(at)?;
                if a == b || b == (1, 1) {
                    Ok(a)
                } else if a == (1, 1) {
                    Ok(b)
                } else {
                    Err(invalid(at, "筛选条件维度不同"))
                }
            }
        }
    }
    fn read(&self, calc: &mut Calculator, at: &CellAddress, i: u32) -> Item {
        use CalculatedValue::*;
        match self {
            Self::One(v) => Ok(v.clone()),
            Self::Range(m) => m.read(
                calc,
                if m.height == 1 { 0 } else { i },
                if m.width == 1 { 0 } else { i },
            ),
            Self::Op(a, b, op) => predicate_op(at, a.read(calc, at, i)?, b.read(calc, at, i)?, *op),
            Self::Test(name, v) => {
                let v = v.read(calc, at, i);
                Ok(Bool(match name.as_str() {
                    "NOT" => !is_truthy(at, v?)?,
                    "ISBLANK" => matches!(v, Ok(Blank)),
                    "ISNUMBER" => matches!(v, Ok(Number(_))),
                    "ISTEXT" => matches!(v, Ok(Text(_))),
                    "ISLOGICAL" => matches!(v, Ok(Bool(_))),
                    "ISNA" => matches!(v, Err(FormulaCalculationError::NotAvailable { .. })),
                    _ => v.is_err(),
                }))
            }
        }
    }
    fn occupied(&self, calc: &Calculator, set: &mut BTreeSet<u32>) {
        match self {
            Self::Op(a, b, _) => {
                a.occupied(calc, set);
                b.occupied(calc, set)
            }
            Self::Test(_, v) => v.occupied(calc, set),
            Self::Range(m) if m.width > 1 || m.height > 1 => {
                if let MatrixSource::Local(origin) = &m.source {
                    set.extend(
                        calc.populated_offsets(origin, m.width, m.height)
                            .into_iter()
                            .map(|n| n as u32),
                    );
                } else {
                    set.extend(0..m.width.max(m.height));
                }
            }
            _ => {}
        }
    }
}

fn is_matrix(e: &Expr) -> bool {
    matches!(e, Expr::Range { .. })
        || e.dynamic_reference()
        || matches!(e,Expr::Function{name,args} if returns_array(name,args)||name.eq_ignore_ascii_case("XLOOKUP")||name.eq_ignore_ascii_case("IMPORTRANGE"))
}
fn shape(m: &Matrix, columns: bool) -> (u32, u32) {
    if columns {
        (m.width, m.height)
    } else {
        (m.height, m.width)
    }
}
fn lane(m: &Matrix, calc: &mut Calculator, columns: bool, i: u32, j: u32) -> Item {
    if columns {
        m.read(calc, j, i)
    } else {
        m.read(calc, i, j)
    }
}
fn select<'a>(
    calc: &mut Calculator,
    at: &CellAddress,
    input: &Matrix,
    columns: bool,
    order: &[u32],
) -> Output<'a> {
    let n = order.len() as u32;
    if columns {
        build(at, n, input.height, |r, c| {
            input.read(calc, r, order[c as usize])
        })
    } else {
        build(at, input.width, n, |r, c| {
            input.read(calc, order[r as usize], c)
        })
    }
}

impl<'a> Calculator<'a> {
    pub(super) fn array_function(
        &mut self,
        at: &CellAddress,
        name: &str,
        args: &[Expr],
    ) -> Output<'a> {
        let name = name.to_ascii_uppercase();
        if guard(&name) {
            // An empty FILTER is an error for the entire expression. A bad
            // field within a returned row is an error for that field alone.
            let replace = |value: &Item| match value {
                Err(Error::NotAvailable { .. })
                | Ok(CalculatedValue::Error {
                    code: FormulaErrorCode::NotAvailable,
                    ..
                }) => true,
                Err(_) | Ok(CalculatedValue::Error { .. }) => name == "IFERROR",
                _ => false,
            };
            let input = match self.matrix(at, &args[0]) {
                Ok(m) => m,
                Err(e) if replace(&Err(e.clone())) => return self.array_operand(at, &args[1]),
                Err(e) => return Err(e),
            };
            let mut fallback = None;
            return build(at, input.width, input.height, |row, col| {
                let value = input.read(self, row, col);
                if !replace(&value) {
                    return value;
                }
                let other = fallback.get_or_insert_with(|| self.array_operand(at, &args[1]));
                let other = other.as_ref().map_err(Clone::clone)?;
                if (other.width != 1 && other.width != input.width)
                    || (other.height != 1 && other.height != input.height)
                {
                    return Err(invalid(at, "替换区域与数组维度不一致"));
                }
                other.read(self, row % other.height, col % other.width)
            });
        }
        let arity = match name.as_str() {
            "SEQUENCE" | "SORT" => 1..=4,
            "TRANSPOSE" => 1..=1,
            "FILTER" => 2..=3,
            "SORTBY" => 2..=253,
            "UNIQUE" => 1..=3,
            _ => unreachable!(),
        };
        if !arity.contains(&args.len()) {
            return Err(invalid(at, "数组函数参数数量错误"));
        }
        if name == "SEQUENCE" {
            let rows = self.optional_number(at, args, 0, 1.)?;
            let cols = self.optional_number(at, args, 1, 1.)?;
            let start = self.optional_number(at, args, 2, 1.)?;
            let step = self.optional_number(at, args, 3, 1.)?;
            if rows < 1. || cols < 1. {
                return Err(invalid(at, "序列行列数必须为正"));
            }
            return build(at, cols as u32, rows as u32, |r, c| {
                finite_number(at, start + f64::from(r * cols as u32 + c) * step)
            });
        }
        let input = self.array_operand(at, &args[0])?;
        match name.as_str() {
            "TRANSPOSE" => build(at, input.height, input.width, |r, c| input.read(self, c, r)),
            "FILTER" => self.filter_array(at, &input, args),
            "UNIQUE" => self.unique_array(at, &input, args),
            "SORT" | "SORTBY" => self.sorted_array(at, &input, args, name == "SORTBY"),
            _ => unreachable!(),
        }
    }
    fn array_operand(&mut self, at: &CellAddress, expr: &Expr) -> Output<'a> {
        if is_matrix(expr) || matches!(expr, Expr::Reference(_)) {
            return self.matrix(at, expr);
        }
        if let Expr::Binary {
            left,
            right,
            operator,
        } = expr
        {
            let l = self.array_operand(at, left)?;
            let r = self.array_operand(at, right)?;
            let w = l.width.max(r.width);
            let h = l.height.max(r.height);
            if [l.width, r.width].iter().any(|&n| n != 1 && n != w)
                || [l.height, r.height].iter().any(|&n| n != 1 && n != h)
            {
                return Err(invalid(at, "数组维度不一致"));
            }
            return build(at, w, h, |y, x| {
                predicate_op(
                    at,
                    l.read(self, y % l.height, x % l.width)?,
                    r.read(self, y % r.height, x % r.width)?,
                    *operator,
                )
            });
        }
        let scalar = self.evaluate_expression(at, expr)?;
        build(at, 1, 1, |_, _| Ok(scalar.clone()))
    }
    fn flag(&mut self, at: &CellAddress, arg: Option<&Expr>) -> Result<bool, Error> {
        match arg {
            Some(Expr::Omitted) | None => Ok(false),
            Some(e) => is_truthy(at, self.evaluate_expression(at, e)?),
        }
    }
    fn filter_array(&mut self, at: &CellAddress, input: &Matrix, args: &[Expr]) -> Output<'a> {
        let mask = Mask::parse(self, at, &args[1])?;
        let (w, h) = mask.shape(at)?;
        let columns = if w == 1 && h == input.height {
            false
        } else if h == 1 && w == input.width {
            true
        } else {
            return Err(invalid(at, "筛选条件需要与数据的行数或列数对应"));
        };
        let (count, width) = shape(input, columns);
        let mut order = Vec::new();
        let max = spill::MAX_OUTPUT / width;
        let mut keep = |i: u32, calc: &mut Self| -> Result<(), Error> {
            if is_truthy(at, mask.read(calc, at, i)?)? {
                if order.len() >= max as usize {
                    return Err(Error::Spill { cell: at.clone() });
                }
                order.push(i);
            }
            Ok(())
        };
        if count > spill::MAX_OUTPUT {
            // Evaluate an empty position once. Avoid scanning a million
            // blank positions for FILTER(A:C,B:B="研发").
            let mut positions = BTreeSet::new();
            mask.occupied(self, &mut positions);
            let gap = (0..count).find(|i| !positions.contains(i));
            let full = if let Some(i) = gap {
                is_truthy(at, mask.read(self, at, i)?)?
            } else {
                true
            };
            if full {
                for i in 0..count {
                    keep(i, self)?
                }
            } else {
                for i in positions {
                    keep(i, self)?
                }
            }
        } else {
            for i in 0..count {
                keep(i, self)?
            }
        }
        if order.is_empty() {
            return match args.get(2) {
                None => Err(empty(at)),
                Some(Expr::Omitted) => build(at, 1, 1, |_, _| Ok(CalculatedValue::Number(0.))),
                Some(e) => self.array_operand(at, e),
            };
        }
        select(self, at, input, columns, &order)
    }

    fn unique_array(&mut self, at: &CellAddress, input: &Matrix, args: &[Expr]) -> Output<'a> {
        let columns = self.flag(at, args.get(1))?;
        let once = self.flag(at, args.get(2))?;
        let (count, width) = shape(input, columns);
        // All absent records have one identical key. Visit just the first
        // two of them so "exactly once" also works for whole-column inputs.
        let rows: Vec<_> = if count.saturating_mul(width) > spill::MAX_OUTPUT {
            let MatrixSource::Local(origin) = &input.source else {
                return Err(Error::Spill { cell: at.clone() });
            };
            let mut rows: BTreeSet<_> = self
                .populated_offsets(origin, input.width, input.height)
                .into_iter()
                .map(|i| {
                    if columns {
                        (i % u64::from(input.width)) as u32
                    } else {
                        (i / u64::from(input.width)) as u32
                    }
                })
                .collect();
            let gaps: Vec<_> = (0..count).filter(|i| !rows.contains(i)).take(2).collect();
            rows.extend(gaps);
            if rows.len().saturating_mul(width as usize) > spill::MAX_OUTPUT as usize {
                return Err(Error::Spill { cell: at.clone() });
            }
            rows.into_iter().collect()
        } else {
            (0..count).collect()
        };
        let mut groups = HashMap::new();
        let mut order = Vec::new();
        let mut duplicate = HashSet::new();
        for i in rows {
            let record: Vec<_> = (0..width)
                .map(|j| key(lane(input, self, columns, i, j)))
                .collect();
            let first = *groups.entry(record).or_insert(i);
            if i == first {
                order.push(i)
            } else {
                duplicate.insert(first);
            }
        }
        if once {
            order.retain(|i| !duplicate.contains(i))
        }
        select(self, at, input, columns, &order)
    }
    fn sorted_array(
        &mut self,
        at: &CellAddress,
        input: &Matrix,
        args: &[Expr],
        by: bool,
    ) -> Output<'a> {
        size(at, input.width, input.height)?;
        let mut levels = Vec::new();
        let mut columns = false;
        let direction = |n: f64| match n {
            1. => Ok(false),
            -1. => Ok(true),
            _ => Err(invalid(at, "排序方向应为 1 或 -1")),
        };
        if by {
            for pair in args[1..].chunks(2) {
                let m = self.array_operand(at, &pair[0])?;
                if levels.is_empty() {
                    columns = m.height == 1
                        && m.width == input.width
                        && (m.width > 1 || input.height > 1);
                }
                let count = shape(input, columns).0;
                if (levels.len() + 1) * count as usize > 1_000_000 {
                    return Err(Error::Spill { cell: at.clone() });
                }
                if shape(&m, columns) != (count, 1) {
                    return Err(invalid(at, "排序依据需要同向且等长"));
                }
                let desc = direction(self.optional_number(at, pair, 1, 1.)?)?;
                let keys: Vec<_> = (0..count)
                    .map(|i| key(lane(&m, self, columns, i, 0)))
                    .collect();
                levels.push((desc, keys));
            }
        } else {
            columns = self.flag(at, args.get(3))?;
            let (count, width) = shape(input, columns);
            let field = self.optional_number(at, args, 1, 1.)?;
            if field < 1. || field > f64::from(width) || field.fract() != 0. {
                return Err(invalid(at, "排序序号越界"));
            }
            let desc = direction(self.optional_number(at, args, 2, 1.)?)?;
            let keys = (0..count)
                .map(|i| key(lane(input, self, columns, i, field as u32 - 1)))
                .collect();
            levels.push((desc, keys));
        }
        let mut order: Vec<_> = (0..shape(input, columns).0).collect();
        order.sort_by(|&a, &b| {
            levels
                .iter()
                .map(|(d, values)| compare(&values[a as usize], &values[b as usize], *d))
                .find(|o| !o.is_eq())
                .unwrap_or(Ordering::Equal)
        });
        select(self, at, input, columns, &order)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{projection::project_grid, GridViewport};
    use oo_schema::SheetModel;
    use serde_json::json;
    fn model(formulas: &[(u32, u32, &str)]) -> SpreadsheetModel {
        let mut cells = vec![];
        for (r, row) in [
            json!(["Ada", "研发", 30]),
            json!(["Bo", "财务", 40]),
            json!(["ADA", "研发", 20]),
            json!(["Chi", "财务", 40]),
            json!(["Du", "研发", 35]),
        ]
        .iter()
        .enumerate()
        {
            for (c, v) in row.as_array().unwrap().iter().enumerate() {
                cells.push(CellModel {
                    row: r as u32,
                    column: c as u32,
                    value: Some(v.clone()),
                    ..Default::default()
                });
            }
        }
        for &(row, column, f) in formulas {
            cells.push(CellModel {
                row,
                column,
                formula: Some(f.into()),
                ..Default::default()
            });
        }
        SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "s".into(),
                name: "明细".into(),
                cells,
                ..Default::default()
            }],
            ..Default::default()
        }
    }
    fn project(m: &SpreadsheetModel) -> Value {
        project_grid(m, "s", GridViewport::new(0, 20, 0, 16).unwrap()).unwrap()["values"].clone()
    }
    fn assert_lines(v: &Value, r: u32, c: u32, expected: &[&str]) {
        for (dy, line) in expected.iter().enumerate() {
            for (dx, want) in line.split('|').enumerate() {
                let key = format!("{}:{}", r + dy as u32, c + dx as u32);
                let item = &v[&key];
                let value: CalculatedValue = serde_json::from_value(item.clone())
                    .unwrap_or_else(|_| panic!("missing {key}: {v}"));
                assert_eq!(as_text(&value), want, "{key}: {v}");
            }
        }
    }
    #[test]
    fn mask_broadcast_conditions_distinct_and_single_match() {
        let v = project(&model(&[
            (
                0,
                4,
                r#"=SORT(FILTER(A1:C8,(B1:B8="研发")*(C1:C8>=30)),3,-1)"#,
            ),
            (3, 4, r#"=UNIQUE(FILTER(A1:A8,(B1:B8="财务")+(C1:C8=20)))"#),
            (7, 4, r#"=FILTER(A1:A5,A1:A5="bo",1/0)"#),
            (8, 4, "=ROWS(E8#)"),
            (9, 4, r#"=UNIQUE(A1:A5,,TRUE)"#),
            (13, 4, r#"=FILTER(A1:A5,C1:C5>100,"没有记录")"#),
            (14, 4, "=SUM(FILTER(C1:C5,C1:C5>=35))"),
            (15, 4, "=COUNTA(UNIQUE(A1:A5))"),
            (16, 4, r#"=XLOOKUP("du",SORT(A1:A5),SEQUENCE(5))"#),
            (17, 4, "=INDEX(SORTBY(A1:C5,C1:C5,-1),2,1)"),
        ]));
        assert_lines(&v, 0, 4, &["Du|研发|35", "Ada|研发|30"]);
        assert_lines(&v, 3, 4, &["Bo", "ADA", "Chi"]);
        assert_lines(&v, 7, 4, &["Bo", "1", "Bo", "Chi", "Du"]);
        assert_lines(&v, 13, 4, &["没有记录", "115", "4", "5", "Chi"]);
    }
    #[test]
    fn sorting_stays_stable_multilevel_keys_and_column_orientation() {
        let v = project(&model(&[
            (0, 4, "=SORTBY(A1:C5,C1:C5,-1,A1:A5,-1)"),
            (6, 4, "=SORT(TRANSPOSE(A1:C5),3,-1,TRUE)"),
            (10, 4, "=SORTBY(TRANSPOSE(A1:C5),TRANSPOSE(C1:C5),-1)"),
            (14, 4, "=FILTER(TRANSPOSE(A1:C5),TRANSPOSE(C1:C5)>35)"),
            (18, 4, "=UNIQUE(TRANSPOSE(A1:A5),TRUE,TRUE)"),
        ]));
        assert_lines(
            &v,
            0,
            4,
            &[
                "Chi|财务|40",
                "Bo|财务|40",
                "Du|研发|35",
                "Ada|研发|30",
                "ADA|研发|20",
            ],
        );
        for row in [6, 10] {
            assert_lines(
                &v,
                row,
                4,
                &[
                    "Bo|Chi|Du|Ada|ADA",
                    "财务|财务|研发|研发|研发",
                    "40|40|35|30|20",
                ],
            );
        }
        assert_lines(&v, 14, 4, &["Bo|Chi", "财务|财务", "40|40"]);
        assert_lines(&v, 18, 4, &["Bo|Chi|Du"]);
    }
    #[test]
    fn sparse_axes_sequence_frozen_errors_and_bounds() {
        let mut m = model(&[
            (0, 4, r#"=FILTER(A:C,(B:B="研发")*(C:C>=35))"#),
            (3, 4, "=UNIQUE(A:A,,TRUE)"),
            (8, 4, "=SEQUENCE(2,3,10,-2)"),
            (10, 4, "=SUM(E9#)"),
            (11, 4, "=SEQUENCE(1000000,20)"),
            (12, 4, "=FILTER(A1:A5,C1:C5>200)"),
            (13, 4, "=SORT(C1:C5,2)"),
            (14, 4, "=SORTBY(A1:C5,B1:B4)"),
            (15, 4, "=IFERROR(UNIQUE(B1:B4,,TRUE),99)"),
            (16, 4, "=FILTER(A1:C5,B1:B2)"),
            (17, 4, "=TRANSPOSE(SEQUENCE(3,,1,2))"),
            (18, 4, "=SEQUENCE(1,3)"),
            (18, 6, "=7"),
        ]);
        for (col, v) in [json!("唐"), json!("研发"), json!(83)]
            .into_iter()
            .enumerate()
        {
            m.sheets[0].cells.push(CellModel {
                row: 999999,
                column: col as u32,
                value: Some(v),
                ..Default::default()
            })
        }
        let v = project(&m);
        assert_lines(&v, 0, 4, &["Du|研发|35", "唐|研发|83"]);
        assert_lines(&v, 3, 4, &["Bo", "Chi", "Du", "唐"]);
        assert_lines(
            &v,
            8,
            4,
            &[
                "10|8|6", "4|2|0", "30", "#SPILL!", "#CALC!", "#VALUE!", "#VALUE!", "99",
                "#VALUE!", "1|3|5", "#SPILL!",
            ],
        );
        assert!(v.get("18:5").is_none());
        assert_lines(&v, 18, 6, &["7"]);
    }
    #[test]
    fn error_handlers_preserve_rectangles_and_only_replace_matching_errors() {
        let mut m = model(&[
            (0, 4, r#"=IFERROR(FILTER(A1:C5,B1:B5="研发"),"缺失")"#),
            (4, 4, r#"=IFNA(FILTER(A1:C5,B1:B5="研发"),"缺失")"#),
            (8, 4, r#"=IFERROR(FILTER(A1:C5,B1:B5="外勤"),"无记录")"#),
            (9, 4, "=SUM(IFERROR(FILTER(C1:C5,A1:A5<>0),0))"),
            (10, 4, "=IFERROR(SUM(SEQUENCE(3)),1/0)"),
            (11, 4, "=IFERROR(SEQUENCE(2,2),1/0)"),
            (13, 4, "=IFERROR(E5#,0)"),
        ]);
        for (index, formula) in [(2, "=1/0"), (8, "=NA()")] {
            let c = &mut m.sheets[0].cells[index];
            c.value = None;
            c.formula = Some(formula.into());
        }
        let v = project(&m);
        assert_lines(&v, 0, 4, &["Ada|研发|缺失", "ADA|研发|缺失", "Du|研发|35"]);
        assert_lines(
            &v,
            4,
            4,
            &["Ada|研发|#DIV/0!", "ADA|研发|缺失", "Du|研发|35"],
        );
        assert_lines(&v, 8, 4, &["无记录", "115", "6", "1|2", "3|4"]);
        assert_lines(&v, 13, 4, &["Ada|研发|0", "ADA|研发|缺失", "Du|研发|35"]);
        for f in ["=IFERROR(FILTER(staff,paid),0)", "=IFNA(E1#,0)", "=E5#"] {
            assert!(crate::rectangular_array_formula(f), "{f}");
        }
        for f in ["=IFERROR(SUM(E5#),0)", "=IFERROR(A1,SEQUENCE(3))", "=E5#+1"] {
            assert!(!crate::rectangular_array_formula(f), "{f}");
        }
        let anchors = crate::dynamic_array_anchors(&m);
        assert_eq!(anchors.len(), 5);
    }
    #[test]
    fn errors_in_excluded_records_do_not_infect_the_result() {
        let mut m = model(&[
            (0, 4, r#"=FILTER(A1:C5,B1:B5="财务")"#),
            (3, 4, r#"=FILTER(A1:A5,C1:C5>0)"#),
            (4, 4, r#"=FILTER(A1:A5,ISNUMBER(C1:C5))"#),
            (9, 4, r#"=UNIQUE(FILTER(A1:A5,A1:A5<>""))"#),
            (14, 4, r#"=IF(A6<>"",A6,"未填")"#),
            (15, 4, r#"=IF(A1="ada",1,0)"#),
            (16, 4, r#"=IF(A1!="Bo",1,0)"#),
        ]);
        m.sheets[0].cells[2].formula = Some("=1/0".into());
        let v = project(&m);
        assert_lines(&v, 0, 4, &["Bo|财务|40", "Chi|财务|40"]);
        assert_lines(&v, 3, 4, &["#DIV/0!", "Bo", "ADA", "Chi", "Du"]);
        assert_lines(&v, 9, 4, &["Ada", "Bo", "Chi", "Du"]);
        assert_lines(&v, 14, 4, &["未填", "1", "1"]);
    }
}
