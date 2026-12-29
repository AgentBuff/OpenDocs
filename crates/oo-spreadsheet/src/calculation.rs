//! Pure spreadsheet formula calculation as a derived projection.
//!
//! This module reads a validated [`SpreadsheetModel`] and never writes a calculated value back
//! to a canonical cell. IMPORTRANGE can only use caller-supplied, authorized data.
pub mod imports;

use std::collections::{BTreeMap, HashMap};

use oo_schema::{ArtifactEnvelope, ArtifactPayload, CellModel, DateSystem, SpreadsheetModel};
use serde::{Deserialize, Serialize};
use serde_json::Value;

use super::CellAddress;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CalculationResult {
    /// Derived values keyed by canonical cell address. The source model is not mutated.
    pub values: BTreeMap<CellAddress, CalculatedValue>,
}

impl CalculationResult {
    pub fn value(&self, address: &CellAddress) -> Option<&CalculatedValue> {
        self.values.get(address)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum CalculatedValue {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    /// Spreadsheet errors are values in the read projection. A strict caller can continue using
    /// [`calculate`] while a grid renderer can use [`calculate_with_errors`] to display all errors
    /// in one pass without aborting the viewport.
    Error {
        code: FormulaErrorCode,
        message: String,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum SpreadsheetFunctionCategory {
    Aggregate,
    Math,
    Logic,
    Text,
    Statistics,
    DateTime,
    Lookup,
    Financial,
    Info,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SpreadsheetFunctionDescriptor {
    pub name: &'static str,
    pub category: SpreadsheetFunctionCategory,
    pub volatile: bool,
}

/// Explicit formula support matrix. `TODAY`/`NOW` are the only volatile
/// functions; unknown names remain typed `unsupportedFunction` errors.
pub fn spreadsheet_function_catalog() -> &'static [SpreadsheetFunctionDescriptor] {
    use SpreadsheetFunctionCategory as C;
    const FUNCTIONS: &[SpreadsheetFunctionDescriptor] = &[
        SpreadsheetFunctionDescriptor {
            name: "SUM",
            category: C::Aggregate,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "AVERAGE",
            category: C::Aggregate,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MIN",
            category: C::Aggregate,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MAX",
            category: C::Aggregate,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "COUNT",
            category: C::Aggregate,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ROUND",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ROUNDUP",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ROUNDDOWN",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ABS",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "INT",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MOD",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "POWER",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SQRT",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "CEILING",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "FLOOR",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "AND",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "OR",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TRUE",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "FALSE",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "NOT",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "IF",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "IFERROR",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "CONCAT",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LEFT",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "RIGHT",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MID",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LEN",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "UPPER",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LOWER",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TRIM",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SUBSTITUTE",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "REPLACE",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "FIND",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SEARCH",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "EXACT",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TEXTJOIN",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "COUNTA",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "COUNTIF",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SUMIF",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "AVERAGEIF",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MEDIAN",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "STDEV.S",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LARGE",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SMALL",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TODAY",
            category: C::DateTime,
            volatile: true,
        },
        SpreadsheetFunctionDescriptor {
            name: "NOW",
            category: C::DateTime,
            volatile: true,
        },
        SpreadsheetFunctionDescriptor {
            name: "DATE",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "YEAR",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MONTH",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "DAY",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "VLOOKUP",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "HLOOKUP",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MATCH",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "INDEX",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "XLOOKUP",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "PV",
            category: C::Financial,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "FV",
            category: C::Financial,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "PMT",
            category: C::Financial,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "NPV",
            category: C::Financial,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "IRR",
            category: C::Financial,
            volatile: false,
        },
        // ---- 扩展统计与条件聚合 ----
        SpreadsheetFunctionDescriptor {
            name: "COUNTIFS",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SUMIFS",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "AVERAGEIFS",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "COUNTBLANK",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SUMPRODUCT",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "PRODUCT",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "RANK",
            category: C::Statistics,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "STDEV.P",
            category: C::Statistics,
            volatile: false,
        },
        // ---- 扩展逻辑 ----
        SpreadsheetFunctionDescriptor {
            name: "IFS",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "IFNA",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SWITCH",
            category: C::Logic,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "XOR",
            category: C::Logic,
            volatile: false,
        },
        // ---- 扩展文本 ----
        SpreadsheetFunctionDescriptor {
            name: "CONCATENATE",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "PROPER",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "REPT",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "VALUE",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TEXT",
            category: C::Text,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "T",
            category: C::Text,
            volatile: false,
        },
        // ---- 扩展日期与时间 ----
        SpreadsheetFunctionDescriptor {
            name: "EDATE",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "EOMONTH",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "DATEDIF",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "WEEKDAY",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "DAYS",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "NETWORKDAYS",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TIME",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "HOUR",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MINUTE",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SECOND",
            category: C::DateTime,
            volatile: false,
        },
        // ---- 扩展数学 ----
        SpreadsheetFunctionDescriptor {
            name: "PI",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LN",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LOG",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "LOG10",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "EXP",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SIGN",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TRUNC",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "EVEN",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ODD",
            category: C::Math,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MROUND",
            category: C::Math,
            volatile: false,
        },
        // ---- 信息判断 ----
        SpreadsheetFunctionDescriptor {
            name: "ISBLANK",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISNUMBER",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISTEXT",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISERROR",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISNA",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISLOGICAL",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "IMPORTRANGE",
            category: C::Lookup,
            volatile: false,
        },
        // ---- 扩展查找与引用 ----
        SpreadsheetFunctionDescriptor {
            name: "ROW",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "COLUMN",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ROWS",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "COLUMNS",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "CHOOSE",
            category: C::Lookup,
            volatile: false,
        },
    ];
    FUNCTIONS
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum FormulaErrorCode {
    Cycle,
    UnknownReference,
    InvalidReference,
    UnknownSheet,
    Syntax,
    UnsupportedFunction,
    UnsupportedRange,
    UnsupportedExternalWorkbook,
    TypeMismatch,
    DivisionByZero,
    NonFinite,
    UnsupportedValue,
    EmptyFormula,
}

/// Evaluate every materialized cell in a validated snapshot into a detached projection.
pub fn calculate(model: &SpreadsheetModel) -> Result<CalculationResult, FormulaCalculationError> {
    ArtifactEnvelope::new(
        "spreadsheet-formula-calculation",
        ArtifactPayload::Spreadsheet(model.clone()),
    )
    .validate()
    .map_err(FormulaCalculationError::Schema)?;

    let mut calculator = Calculator::new(model)?;
    for address in materialized_addresses(model) {
        calculator.evaluate_cell(&address)?;
    }
    Ok(CalculationResult {
        values: calculator.values,
    })
}

/// Calculates every materialized cell while representing per-cell failures as typed error
/// values. This is the spreadsheet-friendly projection: a bad formula does not prevent unrelated
/// cells from rendering, and cyclic references are visible instead of silently becoming blank.
pub fn calculate_with_errors(
    model: &SpreadsheetModel,
) -> Result<CalculationResult, FormulaCalculationError> {
    ArtifactEnvelope::new(
        "spreadsheet-formula-calculation",
        ArtifactPayload::Spreadsheet(model.clone()),
    )
    .validate()
    .map_err(FormulaCalculationError::Schema)?;
    let mut calculator = Calculator::new(model)?;
    for address in materialized_addresses(model) {
        if let Err(error) = calculator.evaluate_cell(&address) {
            calculator
                .values
                .insert(address, CalculatedValue::from_error(&error));
        }
    }
    Ok(CalculationResult {
        values: calculator.values,
    })
}

/// Enumerates every materialized cell address without allocating an index.
fn materialized_addresses(model: &SpreadsheetModel) -> Vec<CellAddress> {
    model
        .sheets
        .iter()
        .flat_map(|sheet| {
            sheet.cells.iter().map(move |cell| CellAddress {
                sheet_id: sheet.id.clone(),
                row: cell.row,
                column: cell.column,
            })
        })
        .collect()
}

/// Computes the derived values for exactly the requested addresses. The
/// evaluator is pull-based and memoized, so each target transitively evaluates
/// only the cells it reads — the evaluation set is graph-bounded, not
/// model-bounded. A viewport request on a 100k-cell sheet therefore no longer
/// evaluates every materialized cell; it evaluates the window's formulas plus
/// their transitive inputs.
///
/// The model must already be schema-validated (server artifacts and engine
/// output always are); unlike [`calculate_with_errors`] this entry point does
/// not re-clone the whole payload for validation. Failures are projected as
/// typed error values, exactly like [`calculate_with_errors`].
pub fn calculate_targets_with_errors(
    model: &SpreadsheetModel,
    targets: &[CellAddress],
) -> Result<CalculationResult, FormulaCalculationError> {
    calculate_targets_using(model, targets, None)
}

/// Session-only formula results, never serialized into a cell or its attributes.
/// Capture every formula, including offscreen sheets, so scrolling cannot change
/// which values are frozen. Literals continue to come from the live snapshot.
#[derive(Default)]
pub(crate) struct CalculationContext {
    imports: imports::Bindings,
    formulas: BTreeMap<CellAddress, (String, Result<CalculatedValue, FormulaCalculationError>)>,
}

impl CalculationContext {
    pub(crate) fn capture(
        model: &SpreadsheetModel,
        previous: Option<&Self>,
    ) -> Result<Self, FormulaCalculationError> {
        let mut calculator = Calculator::new(model)?;
        calculator.context = previous;
        let mut cache = Self::default();
        for sheet in &model.sheets {
            for cell in &sheet.cells {
                let Some(formula) = &cell.formula else {
                    continue;
                };
                let address = CellAddress {
                    sheet_id: sheet.id.clone(),
                    row: cell.row,
                    column: cell.column,
                };
                let value = calculator.evaluate_cell(&address);
                cache.formulas.insert(address, (formula.clone(), value));
            }
        }
        Ok(cache)
    }
}

pub(crate) fn calculate_targets_using(
    model: &SpreadsheetModel,
    targets: &[CellAddress],
    context: Option<&CalculationContext>,
) -> Result<CalculationResult, FormulaCalculationError> {
    let mut calculator = Calculator::new(model)?;
    calculator.context = context;
    let mut values = BTreeMap::new();
    for address in targets {
        if values.contains_key(address) {
            continue;
        }
        let value = match calculator.evaluate_cell(address) {
            Ok(value) => value,
            Err(error) => CalculatedValue::from_error(&error),
        };
        values.insert(address.clone(), value);
    }
    Ok(CalculationResult { values })
}

/// Evaluates a transient formula (such as a conditional formatting predicate)
/// against a validated workbook snapshot without mutating any cell.
pub(crate) fn evaluate_formula_predicate(
    model: &SpreadsheetModel,
    address: &CellAddress,
    formula: &str,
    context: Option<&CalculationContext>,
) -> bool {
    let Ok(mut calculator) = Calculator::new(model) else {
        return false;
    };
    calculator.context = context;
    calculator.predicate(address, formula)
}

fn parse_predicate(address: &CellAddress, formula: &str) -> Result<Expr, FormulaCalculationError> {
    let trimmed = formula.trim();
    let normalized = if trimmed.starts_with('=') {
        trimmed.to_owned()
    } else {
        format!("={trimmed}")
    };
    Parser::new(&normalized).parse(address)
}

pub(super) fn validate_predicate(
    address: &CellAddress,
    formula: &str,
) -> Result<(), FormulaCalculationError> {
    parse_predicate(address, formula).map(|_| ())
}

impl Calculator<'_> {
    pub(super) fn predicate(&mut self, address: &CellAddress, formula: &str) -> bool {
        parse_predicate(address, formula)
            .and_then(|expr| self.evaluate_expression(address, &expr))
            .is_ok_and(|value| is_truthy_value(&value))
    }
}

impl FormulaErrorCode {
    pub(crate) fn display_text(&self) -> String {
        match self {
            Self::InvalidReference => "#REF!".into(),
            _ => format!("#{self:?}"),
        }
    }
}

impl CalculatedValue {
    fn from_error(error: &FormulaCalculationError) -> Self {
        let code = match error {
            FormulaCalculationError::Cycle { .. } => FormulaErrorCode::Cycle,
            FormulaCalculationError::UnknownReference { .. } => FormulaErrorCode::UnknownReference,
            FormulaCalculationError::InvalidReference { .. } => FormulaErrorCode::InvalidReference,
            FormulaCalculationError::UnknownSheet { .. } => FormulaErrorCode::UnknownSheet,
            FormulaCalculationError::Syntax { .. } => FormulaErrorCode::Syntax,
            FormulaCalculationError::UnsupportedFunction { .. } => {
                FormulaErrorCode::UnsupportedFunction
            }
            FormulaCalculationError::UnsupportedRange { .. } => FormulaErrorCode::UnsupportedRange,
            FormulaCalculationError::UnsupportedExternalWorkbook { .. } => {
                FormulaErrorCode::UnsupportedExternalWorkbook
            }
            FormulaCalculationError::TypeMismatch { .. } => FormulaErrorCode::TypeMismatch,
            FormulaCalculationError::DivisionByZero { .. } => FormulaErrorCode::DivisionByZero,
            FormulaCalculationError::NonFinite { .. } => FormulaErrorCode::NonFinite,
            FormulaCalculationError::UnsupportedValue { .. } => FormulaErrorCode::UnsupportedValue,
            FormulaCalculationError::EmptyFormula { .. } => FormulaErrorCode::EmptyFormula,
            FormulaCalculationError::Schema(_) => FormulaErrorCode::UnsupportedValue,
        };
        Self::Error {
            code,
            message: error.to_string(),
        }
    }
}

#[derive(Debug, thiserror::Error, Clone, PartialEq)]
pub enum FormulaCalculationError {
    #[error("Spreadsheet schema 校验失败：{0}")]
    Schema(#[source] oo_schema::SchemaValidationError),
    #[error("公式单元格 {cell:?} 为空")]
    EmptyFormula { cell: CellAddress },
    #[error("公式 {cell:?} 语法无效：{message}")]
    Syntax { cell: CellAddress, message: String },
    #[error("公式 {cell:?} 使用了不支持的函数：{function}")]
    UnsupportedFunction { cell: CellAddress, function: String },
    #[error("公式 {cell:?} 使用了不支持的范围")]
    UnsupportedRange { cell: CellAddress },
    #[error("公式 {cell:?} 使用了外部工作簿引用")]
    UnsupportedExternalWorkbook { cell: CellAddress },
    #[error("公式 {cell:?} 引用了未知工作表：{sheet}")]
    UnknownSheet { cell: CellAddress, sheet: String },
    #[error("公式 {cell:?} 的单元格引用已失效（#REF!）")]
    InvalidReference { cell: CellAddress },
    #[error("公式 {cell:?} 引用了未知单元格：{reference:?}")]
    UnknownReference {
        cell: CellAddress,
        reference: CellAddress,
    },
    #[error("公式循环引用：{cells:?}")]
    Cycle { cells: Vec<CellAddress> },
    #[error("公式 {cell:?} 的值类型不支持 {operation}")]
    TypeMismatch {
        cell: CellAddress,
        operation: String,
    },
    #[error("公式 {cell:?} 除数不能为零")]
    DivisionByZero { cell: CellAddress },
    #[error("公式 {cell:?} 产生了非有限数字")]
    NonFinite { cell: CellAddress },
    #[error("单元格 {cell:?} 的常量值类型不支持")]
    UnsupportedValue { cell: CellAddress },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum VisitState {
    Visiting,
    Done,
}

/// A row-major view over either a sparse local range or a bounded external
/// result. Local lookups stay lazy and do not materialize whole columns.
struct Matrix<'a> {
    width: u32,
    height: u32,
    source: MatrixSource<'a>,
}
enum MatrixSource<'a> {
    Local(CellAddress),
    Values(&'a [CalculatedValue]),
}
impl Matrix<'_> {
    fn read(
        &self,
        calc: &mut Calculator,
        row: u32,
        column: u32,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        debug_assert!(row < self.height && column < self.width);
        match &self.source {
            MatrixSource::Local(origin) => calc.value_at(&CellAddress {
                sheet_id: origin.sheet_id.clone(),
                row: origin.row + row,
                column: origin.column + column,
            }),
            MatrixSource::Values(values) => {
                Ok(values[(row * self.width + column) as usize].clone())
            }
        }
    }
}

pub(super) struct Calculator<'a> {
    context: Option<&'a CalculationContext>,
    model: &'a SpreadsheetModel,
    sheets: HashMap<String, String>,
    /// sheet id -> position in `model.sheets`; built on demand per sheet id.
    sheet_positions: std::cell::RefCell<HashMap<String, usize>>,
    /// sheet position -> cells verified sorted by (row, column); the engine
    /// keeps the sparse Vec sorted, so lookups can binary-search instead of
    /// cloning every cell into a BTreeMap per request.
    sorted_sheets: std::cell::RefCell<HashMap<usize, bool>>,
    states: HashMap<CellAddress, VisitState>,
    stack: Vec<CellAddress>,
    values: BTreeMap<CellAddress, CalculatedValue>,
}

impl<'a> Calculator<'a> {
    pub(super) fn new(model: &'a SpreadsheetModel) -> Result<Self, FormulaCalculationError> {
        let mut sheets = HashMap::new();
        for sheet in &model.sheets {
            for key in [&sheet.id, &sheet.name] {
                let normalized = normalize_sheet(key);
                if let Some(previous) = sheets.insert(normalized.clone(), sheet.id.clone()) {
                    if previous != sheet.id {
                        return Err(FormulaCalculationError::UnknownSheet {
                            cell: CellAddress {
                                sheet_id: sheet.id.clone(),
                                row: 0,
                                column: 0,
                            },
                            sheet: normalized,
                        });
                    }
                }
            }
        }
        Ok(Self {
            context: None,
            model,
            sheets,
            sheet_positions: std::cell::RefCell::new(HashMap::new()),
            sorted_sheets: std::cell::RefCell::new(HashMap::new()),
            states: HashMap::new(),
            stack: Vec::new(),
            values: BTreeMap::new(),
        })
    }

    /// Resolves one materialized cell by address. Sheets are looked up through
    /// a lazily built id -> position map and cells through binary search, so a
    /// bounded viewport evaluation never allocates a per-cell index.
    fn cell_at(&self, address: &CellAddress) -> Option<&'a CellModel> {
        let position = {
            let mut positions = self.sheet_positions.borrow_mut();
            *positions
                .entry(address.sheet_id.clone())
                .or_insert_with_key(|sheet_id| {
                    self.model
                        .sheets
                        .iter()
                        .position(|sheet| sheet.id == *sheet_id)
                        .unwrap_or(usize::MAX)
                })
        };
        if position == usize::MAX {
            return None;
        }
        let sheet = &self.model.sheets[position];
        let sorted = {
            let mut sorted = self.sorted_sheets.borrow_mut();
            *sorted.entry(position).or_insert_with(|| {
                sheet
                    .cells
                    .windows(2)
                    .all(|pair| (pair[0].row, pair[0].column) < (pair[1].row, pair[1].column))
            })
        };
        if sorted {
            sheet
                .cells
                .binary_search_by_key(&(address.row, address.column), |cell| {
                    (cell.row, cell.column)
                })
                .ok()
                .map(|index| &sheet.cells[index])
        } else {
            sheet
                .cells
                .iter()
                .find(|cell| cell.row == address.row && cell.column == address.column)
        }
    }

    pub(super) fn evaluate_cell(
        &mut self,
        address: &CellAddress,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        if let Some(value) = self.context.and_then(|ctx| ctx.imports.spills.get(address)) {
            return Ok(value.clone());
        }
        if let Some(value) = self.values.get(address) {
            // Full-sheet projection may already have materialized a failed
            // cell. Its dependents still need an error for IFERROR and ISERROR.
            if matches!(
                value,
                CalculatedValue::Error {
                    code: FormulaErrorCode::InvalidReference,
                    ..
                }
            ) {
                return Err(FormulaCalculationError::InvalidReference {
                    cell: address.clone(),
                });
            }
            return Ok(value.clone());
        }
        if matches!(self.states.get(address), Some(VisitState::Visiting)) {
            let start = self
                .stack
                .iter()
                .position(|item| item == address)
                .unwrap_or(0);
            return Err(FormulaCalculationError::Cycle {
                cells: self.stack[start..].to_vec(),
            });
        }
        let cell =
            self.cell_at(address)
                .ok_or_else(|| FormulaCalculationError::UnknownReference {
                    cell: self
                        .stack
                        .last()
                        .cloned()
                        .unwrap_or_else(|| address.clone()),
                    reference: address.clone(),
                })?;
        if let Some((source, result)) = self.context.and_then(|cache| cache.formulas.get(address)) {
            if cell.formula.as_ref() == Some(source) {
                return result.clone();
            }
        }
        self.states.insert(address.clone(), VisitState::Visiting);
        self.stack.push(address.clone());
        let result = if let Some(formula) = cell.formula.as_deref() {
            if formula.trim().is_empty() {
                Err(FormulaCalculationError::EmptyFormula {
                    cell: address.clone(),
                })
            } else {
                // Parse failures must also unwind the visit stack below.
                Parser::new(formula)
                    .parse(address)
                    .and_then(|expression| self.evaluate_expression(address, &expression))
            }
        } else {
            constant_value(address, cell.value.as_ref())
        };
        self.stack.pop();
        match result {
            Ok(value) => {
                self.states.insert(address.clone(), VisitState::Done);
                self.values.insert(address.clone(), value.clone());
                Ok(value)
            }
            Err(error) => {
                self.states.remove(address);
                Err(error)
            }
        }
    }

    fn evaluate_expression(
        &mut self,
        current: &CellAddress,
        expression: &Expr,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        match expression {
            Expr::InvalidReference => Err(FormulaCalculationError::InvalidReference {
                cell: current.clone(),
            }),
            Expr::Number(value) => Ok(CalculatedValue::Number(*value)),
            Expr::Text(value) => Ok(CalculatedValue::Text(value.clone())),
            Expr::Reference(reference) => {
                let address = self.resolve_reference(current, reference)?;
                self.evaluate_cell(&address)
            }
            Expr::Range { .. } => Err(FormulaCalculationError::UnsupportedRange {
                cell: current.clone(),
            }),
            Expr::Function { name, args } => self.evaluate_function(current, name, args),
            Expr::Unary { operator, value } => {
                let value = self.evaluate_expression(current, value)?;
                let number = number_value(current, value, "一元运算")?;
                let result = if *operator == '-' { -number } else { number };
                finite_number(current, result)
            }
            Expr::Binary {
                left,
                operator,
                right,
            } => match operator {
                BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div => {
                    let left = number_value(
                        current,
                        self.evaluate_expression(current, left)?,
                        "四则运算",
                    )?;
                    let right = number_value(
                        current,
                        self.evaluate_expression(current, right)?,
                        "四则运算",
                    )?;
                    let result = match operator {
                        BinOp::Add => left + right,
                        BinOp::Sub => left - right,
                        BinOp::Mul => left * right,
                        BinOp::Div if right == 0.0 => {
                            return Err(FormulaCalculationError::DivisionByZero {
                                cell: current.clone(),
                            })
                        }
                        BinOp::Div => left / right,
                        _ => unreachable!("arithmetic operator"),
                    };
                    finite_number(current, result)
                }
                BinOp::Eq | BinOp::Ne | BinOp::Gt | BinOp::Lt | BinOp::Ge | BinOp::Le => {
                    let left = self.evaluate_expression(current, left)?;
                    let right = self.evaluate_expression(current, right)?;
                    Ok(CalculatedValue::Bool(compare_values(
                        current, left, right, *operator,
                    )?))
                }
            },
        }
    }

    /// Evaluates a cell expression into a value list. A range yields every cell
    /// in the box (empty cells become `Blank`), whereas any other expression
    /// yields a single value. This is how `SUM(A1:A5)` / `AVG` consume ranges
    /// without a second aggregation model in the browser.
    fn evaluate_values(
        &mut self,
        current: &CellAddress,
        expression: &Expr,
    ) -> Result<Vec<CalculatedValue>, FormulaCalculationError> {
        match expression {
            Expr::Function { name, args } if name.eq_ignore_ascii_case("IMPORTRANGE") => {
                Ok(self.import_values(current, args)?.to_vec())
            }
            Expr::Range { start, end } => {
                let start = self.resolve_coordinate(current, start)?;
                let end = self.resolve_coordinate(current, end)?;
                if start.sheet_id != end.sheet_id {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "跨工作表范围".into(),
                    });
                }
                let sheet_id = start.sheet_id.clone();
                let mut values = Vec::new();
                for row in start.row.min(end.row)..=start.row.max(end.row) {
                    for column in start.column.min(end.column)..=start.column.max(end.column) {
                        let address = CellAddress {
                            sheet_id: sheet_id.clone(),
                            row,
                            column,
                        };
                        values.push(self.value_at(&address)?);
                    }
                }
                Ok(values)
            }
            other => Ok(vec![self.evaluate_expression(current, other)?]),
        }
    }

    fn value_at(
        &mut self,
        address: &CellAddress,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        if self.cell_at(address).is_some() {
            self.evaluate_cell(address)
        } else {
            Ok(CalculatedValue::Blank)
        }
    }

    fn evaluate_function(
        &mut self,
        current: &CellAddress,
        name: &str,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let function = name.trim().to_ascii_uppercase();
        match function.as_str() {
            "IMPORTRANGE" => Ok(self.import_values(current, args)?[0].clone()),
            // ---- 数学（10）----
            "ROUND" => {
                let number = self.single_number(current, args, 0)?;
                let digits = self.optional_number(current, args, 1, 0.0)?;
                let factor = 10f64.powf(digits);
                Ok(CalculatedValue::Number((number * factor).round() / factor))
            }
            "ROUNDUP" => {
                let number = self.single_number(current, args, 0)?;
                let digits = self.optional_number(current, args, 1, 0.0)?;
                let factor = 10f64.powf(digits);
                let scaled = number * factor;
                let rounded = if scaled > 0.0 {
                    scaled.ceil()
                } else {
                    scaled.floor()
                };
                Ok(CalculatedValue::Number(rounded / factor))
            }
            "ROUNDDOWN" => {
                let number = self.single_number(current, args, 0)?;
                let digits = self.optional_number(current, args, 1, 0.0)?;
                let factor = 10f64.powf(digits);
                let scaled = number * factor;
                let rounded = if scaled > 0.0 {
                    scaled.floor()
                } else {
                    scaled.ceil()
                };
                Ok(CalculatedValue::Number(rounded / factor))
            }
            "ABS" => {
                let number = self.single_number(current, args, 0)?;
                Ok(CalculatedValue::Number(number.abs()))
            }
            "INT" => {
                let number = self.single_number(current, args, 0)?;
                Ok(CalculatedValue::Number(number.floor()))
            }
            "MOD" => {
                let number = self.single_number(current, args, 0)?;
                let divisor = self.single_number(current, args, 1)?;
                if divisor == 0.0 {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                Ok(CalculatedValue::Number(
                    number - divisor * (number / divisor).floor(),
                ))
            }
            "POWER" => {
                let base = self.single_number(current, args, 0)?;
                let exponent = self.single_number(current, args, 1)?;
                finite_number(current, base.powf(exponent))
            }
            "SQRT" => {
                let number = self.single_number(current, args, 0)?;
                if number < 0.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "SQRT 负数".into(),
                    });
                }
                Ok(CalculatedValue::Number(number.sqrt()))
            }
            "CEILING" => {
                let number = self.single_number(current, args, 0)?;
                let factor = self.optional_number(current, args, 1, 1.0)?;
                if factor == 0.0 {
                    return Ok(CalculatedValue::Number(0.0));
                }
                Ok(CalculatedValue::Number((number / factor).ceil() * factor))
            }
            "FLOOR" => {
                let number = self.single_number(current, args, 0)?;
                let factor = self.optional_number(current, args, 1, 1.0)?;
                if factor == 0.0 {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                Ok(CalculatedValue::Number((number / factor).floor() * factor))
            }
            // ---- 逻辑 ----
            "TRUE" | "FALSE" => {
                if !args.is_empty() {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: format!("{function} 不接受参数"),
                    });
                }
                Ok(CalculatedValue::Bool(function == "TRUE"))
            }
            "AND" => {
                let values = self.collect_all(current, args)?;
                if values.is_empty() {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "AND 无参数".into(),
                    });
                }
                Ok(CalculatedValue::Bool(values.iter().all(is_truthy_value)))
            }
            "OR" => {
                let values = self.collect_all(current, args)?;
                Ok(CalculatedValue::Bool(values.iter().any(is_truthy_value)))
            }
            "NOT" => {
                let value = self.evaluate_expression(current, first_arg(args)?)?;
                Ok(CalculatedValue::Bool(!is_truthy(current, value)?))
            }
            // ---- 文本（12）----
            "CONCAT" | "CONCATENATE" => {
                let values = self.collect_all(current, args)?;
                Ok(CalculatedValue::Text(
                    values.iter().map(as_text).collect::<String>(),
                ))
            }
            "LEFT" => {
                let text = self.text_arg(current, args, 0)?;
                let count = self.optional_number(current, args, 1, 1.0)? as usize;
                Ok(CalculatedValue::Text(text.chars().take(count).collect()))
            }
            "RIGHT" => {
                let text = self.text_arg(current, args, 0)?;
                let count = self.optional_number(current, args, 1, 1.0)? as usize;
                let chars: Vec<char> = text.chars().collect();
                let start = chars.len().saturating_sub(count);
                Ok(CalculatedValue::Text(chars[start..].iter().collect()))
            }
            "MID" => {
                let text = self.text_arg(current, args, 0)?;
                let start = self.single_number(current, args, 1)?;
                let count = self.single_number(current, args, 2)?;
                if start < 1.0 || count < 0.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "MID 参数越界".into(),
                    });
                }
                let chars: Vec<char> = text.chars().collect();
                let begin = (start as usize).saturating_sub(1);
                Ok(CalculatedValue::Text(
                    chars.iter().skip(begin).take(count as usize).collect(),
                ))
            }
            "LEN" => {
                let text = self.text_arg(current, args, 0)?;
                Ok(CalculatedValue::Number(text.chars().count() as f64))
            }
            "UPPER" => {
                let text = self.text_arg(current, args, 0)?;
                Ok(CalculatedValue::Text(text.to_uppercase()))
            }
            "LOWER" => {
                let text = self.text_arg(current, args, 0)?;
                Ok(CalculatedValue::Text(text.to_lowercase()))
            }
            "TRIM" => {
                let text = self.text_arg(current, args, 0)?;
                Ok(CalculatedValue::Text(
                    text.split_whitespace().collect::<Vec<_>>().join(" "),
                ))
            }
            "SUBSTITUTE" => {
                let text = self.text_arg(current, args, 0)?;
                let search = self.text_arg(current, args, 1)?;
                let replace = self.text_arg(current, args, 2)?;
                if args.len() > 4 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "SUBSTITUTE 需要三个或四个参数".into(),
                    });
                }
                let occurrence = if args.len() == 4 {
                    let n = self.single_number(current, args, 3)?;
                    if n < 1.0 || !n.is_finite() {
                        return Err(FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: "SUBSTITUTE 替换序号必须为正数".into(),
                        });
                    }
                    Some(n as usize)
                } else {
                    None
                };
                if search.is_empty() {
                    return Ok(CalculatedValue::Text(text));
                }
                if let Some(n) = occurrence {
                    let mut result = text;
                    let index = result.match_indices(&search).nth(n - 1).map(|(i, _)| i);
                    if let Some(i) = index {
                        result.replace_range(i..i + search.len(), &replace);
                    }
                    return Ok(CalculatedValue::Text(result));
                }
                Ok(CalculatedValue::Text(text.replace(&search, &replace)))
            }
            "REPLACE" => {
                let text = self.text_arg(current, args, 0)?;
                let start = self.single_number(current, args, 1)?;
                let count = self.single_number(current, args, 2)?;
                let replacement = self.text_arg(current, args, 3)?;
                if start < 1.0 || count < 0.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "REPLACE 参数越界".into(),
                    });
                }
                let chars: Vec<char> = text.chars().collect();
                let begin = (start as usize).saturating_sub(1).min(chars.len());
                let end = (begin + count as usize).min(chars.len());
                let mut out = String::new();
                out.extend(&chars[..begin]);
                out.push_str(&replacement);
                out.extend(&chars[end..]);
                Ok(CalculatedValue::Text(out))
            }
            "FIND" => {
                let needle = self.text_arg(current, args, 0)?;
                let haystack = self.text_arg(current, args, 1)?;
                let start = self.optional_number(current, args, 2, 1.0)?;
                if start < 1.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "FIND 起始位越界".into(),
                    });
                }
                let haystack_chars: Vec<char> = haystack.chars().collect();
                let from = (start as usize).saturating_sub(1).min(haystack_chars.len());
                let needle_chars: Vec<char> = needle.chars().collect();
                let found = haystack_chars[from..]
                    .windows(needle_chars.len().max(1))
                    .position(|window| window == needle_chars.as_slice())
                    .map(|position| position + from + 1);
                Ok(CalculatedValue::Number(found.ok_or_else(|| {
                    FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "FIND 未找到子串".into(),
                    }
                })? as f64))
            }
            "SEARCH" => {
                let needle = self.text_arg(current, args, 0)?.to_lowercase();
                let haystack = self.text_arg(current, args, 1)?.to_lowercase();
                let start = self.optional_number(current, args, 2, 1.0)?;
                if start < 1.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "SEARCH 起始位越界".into(),
                    });
                }
                let from = (start as usize)
                    .saturating_sub(1)
                    .min(haystack.chars().count());
                let suffix: String = haystack.chars().skip(from).collect();
                let byte =
                    suffix
                        .find(&needle)
                        .ok_or_else(|| FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: "SEARCH 未找到子串".into(),
                        })?;
                let scalar_offset = suffix[..byte].chars().count();
                Ok(CalculatedValue::Number((from + scalar_offset + 1) as f64))
            }
            "EXACT" => Ok(CalculatedValue::Bool(
                self.text_arg(current, args, 0)? == self.text_arg(current, args, 1)?,
            )),
            "TEXTJOIN" => {
                let delimiter = self.text_arg(current, args, 0)?;
                let ignore_empty = is_truthy(
                    current,
                    self.evaluate_expression(current, second_arg(args)?)?,
                )?;
                let mut values = Vec::new();
                for argument in args.iter().skip(2) {
                    values.extend(self.evaluate_values(current, argument)?);
                }
                Ok(CalculatedValue::Text(
                    values
                        .into_iter()
                        .filter_map(|value| {
                            let text = as_text(&value);
                            (!ignore_empty || !text.is_empty()).then_some(text)
                        })
                        .collect::<Vec<_>>()
                        .join(&delimiter),
                ))
            }
            // ---- 统计（4）----
            "COUNTA" => {
                let values = self.collect_all(current, args)?;
                Ok(CalculatedValue::Number(
                    values
                        .iter()
                        .filter(|value| !matches!(value, CalculatedValue::Blank))
                        .count() as f64,
                ))
            }
            "COUNTIF" => {
                let criteria_values = self.evaluate_values(current, first_arg(args)?)?;
                let criteria = self.evaluate_expression(current, second_arg(args)?)?;
                Ok(CalculatedValue::Number(
                    criteria_values
                        .iter()
                        .filter(|value| matches_criteria(value, &criteria))
                        .count() as f64,
                ))
            }
            "SUMIF" => {
                let range_values = self.evaluate_values(current, first_arg(args)?)?;
                let criteria = self.evaluate_expression(current, second_arg(args)?)?;
                let sum_range_values = if args.len() >= 3 {
                    self.evaluate_values(current, &args[2])?
                } else {
                    range_values.clone()
                };
                let total: f64 = range_values
                    .iter()
                    .zip(sum_range_values.iter())
                    .filter(|(value, _)| matches_criteria(value, &criteria))
                    .filter_map(|(_, sum)| as_number(sum))
                    .sum();
                Ok(CalculatedValue::Number(total))
            }
            "MEDIAN" => {
                let mut numbers = self.collect_numeric(current, args)?;
                numbers.sort_by(f64::total_cmp);
                let value = match numbers.len() {
                    0 => {
                        return Err(FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: "MEDIAN 空集".into(),
                        })
                    }
                    length if length % 2 == 1 => numbers[length / 2],
                    length => (numbers[length / 2 - 1] + numbers[length / 2]) / 2.0,
                };
                Ok(CalculatedValue::Number(value))
            }
            "AVERAGEIF" => {
                let range_values = self.evaluate_values(current, first_arg(args)?)?;
                let criteria = self.evaluate_expression(current, second_arg(args)?)?;
                let average_values = if args.len() >= 3 {
                    self.evaluate_values(current, &args[2])?
                } else {
                    range_values.clone()
                };
                let numbers: Vec<f64> = range_values
                    .iter()
                    .zip(average_values.iter())
                    .filter(|(value, _)| matches_criteria(value, &criteria))
                    .filter_map(|(_, value)| as_number(value))
                    .collect();
                if numbers.is_empty() {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                Ok(CalculatedValue::Number(
                    numbers.iter().sum::<f64>() / numbers.len() as f64,
                ))
            }
            "STDEV" | "STDEV.S" => {
                let values = self.collect_numeric(current, args)?;
                if values.len() < 2 {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                let mean = values.iter().sum::<f64>() / values.len() as f64;
                let variance = values
                    .iter()
                    .map(|value| (value - mean).powi(2))
                    .sum::<f64>()
                    / (values.len() - 1) as f64;
                Ok(CalculatedValue::Number(variance.sqrt()))
            }
            "LARGE" | "SMALL" => {
                let mut values = self
                    .evaluate_values(current, first_arg(args)?)?
                    .iter()
                    .filter_map(as_number)
                    .collect::<Vec<_>>();
                values.sort_by(f64::total_cmp);
                let rank = self.single_number(current, args, 1)? as usize;
                if rank == 0 || rank > values.len() {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: format!("{function} 排名越界"),
                    });
                }
                let index = if function == "LARGE" {
                    values.len() - rank
                } else {
                    rank - 1
                };
                Ok(CalculatedValue::Number(values[index]))
            }
            // ---- 日期（6）----
            "TODAY" => Ok(CalculatedValue::Number(
                serial_now(self.model.metadata.date_system).floor(),
            )),
            "NOW" => Ok(CalculatedValue::Number(serial_now(
                self.model.metadata.date_system,
            ))),
            "DATE" => {
                let year = self.single_number(current, args, 0)? as i64;
                let month = self.single_number(current, args, 1)? as i64;
                let day = self.single_number(current, args, 2)? as i64;
                if !(1..=9999).contains(&year)
                    || !(1..=12).contains(&month)
                    || !(1..=31).contains(&day)
                {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "DATE 年月日越界".into(),
                    });
                }
                Ok(CalculatedValue::Number(serial_from_ymd_system(
                    year,
                    month,
                    day,
                    self.model.metadata.date_system,
                )))
            }
            "YEAR" => {
                let (year, _, _) = ymd_from_serial_system(
                    self.single_number(current, args, 0)?,
                    self.model.metadata.date_system,
                );
                Ok(CalculatedValue::Number(year as f64))
            }
            "MONTH" => {
                let (_, month, _) = ymd_from_serial_system(
                    self.single_number(current, args, 0)?,
                    self.model.metadata.date_system,
                );
                Ok(CalculatedValue::Number(month as f64))
            }
            "DAY" => {
                let (_, _, day) = ymd_from_serial_system(
                    self.single_number(current, args, 0)?,
                    self.model.metadata.date_system,
                );
                Ok(CalculatedValue::Number(day as f64))
            }
            // ---- 查找（1）----
            "VLOOKUP" | "HLOOKUP" => self.lookup_matrix(current, args, function == "HLOOKUP"),
            "MATCH" => {
                let needle = self.evaluate_expression(current, first_arg(args)?)?;
                let values = self.evaluate_values(current, second_arg(args)?)?;
                let mode = self.optional_number(current, args, 2, 0.0)?;
                if mode != 0.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "MATCH 当前只支持精确匹配 0".into(),
                    });
                }
                let index = values
                    .iter()
                    .position(|value| values_equal_loose(value, &needle))
                    .ok_or_else(|| FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "MATCH 未找到匹配值".into(),
                    })?;
                Ok(CalculatedValue::Number((index + 1) as f64))
            }
            "INDEX" => self.index_range(current, args),
            "XLOOKUP" => {
                let needle = self.evaluate_expression(current, first_arg(args)?)?;
                let lookup = self.evaluate_values(current, second_arg(args)?)?;
                let returns = self.evaluate_values(
                    current,
                    args.get(2)
                        .ok_or_else(|| FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: "XLOOKUP 缺少返回区域".into(),
                        })?,
                )?;
                if lookup.len() != returns.len() {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "XLOOKUP 查找与返回区域大小不一致".into(),
                    });
                }
                if let Some(index) = lookup
                    .iter()
                    .position(|value| values_equal_loose(value, &needle))
                {
                    return Ok(returns[index].clone());
                }
                if let Some(fallback) = args.get(3) {
                    self.evaluate_expression(current, fallback)
                } else {
                    Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "XLOOKUP 未找到匹配值".into(),
                    })
                }
            }
            // ---- 财务 ----
            "PV" | "FV" | "PMT" => self.evaluate_financial_annuity(current, &function, args),
            "NPV" => {
                let rate = self.single_number(current, args, 0)?;
                let mut values = Vec::new();
                for argument in args.iter().skip(1) {
                    values.extend(self.evaluate_values(current, argument)?);
                }
                let result = values
                    .iter()
                    .enumerate()
                    .filter_map(|(index, value)| {
                        as_number(value).map(|number| number / (1.0 + rate).powi(index as i32 + 1))
                    })
                    .sum();
                finite_number(current, result)
            }
            "IRR" => {
                let values = self
                    .evaluate_values(current, first_arg(args)?)?
                    .iter()
                    .filter_map(as_number)
                    .collect::<Vec<_>>();
                let mut rate = self.optional_number(current, args, 1, 0.1)?;
                for _ in 0..64 {
                    let value: f64 = values
                        .iter()
                        .enumerate()
                        .map(|(period, cash)| cash / (1.0 + rate).powi(period as i32))
                        .sum();
                    let derivative: f64 = values
                        .iter()
                        .enumerate()
                        .skip(1)
                        .map(|(period, cash)| {
                            -(period as f64) * cash / (1.0 + rate).powi(period as i32 + 1)
                        })
                        .sum();
                    if derivative.abs() < 1e-12 {
                        break;
                    }
                    let next = rate - value / derivative;
                    if (next - rate).abs() < 1e-10 {
                        return finite_number(current, next);
                    }
                    rate = next;
                }
                Err(FormulaCalculationError::TypeMismatch {
                    cell: current.clone(),
                    operation: "IRR 未收敛".into(),
                })
            }
            "SUM" => Ok(CalculatedValue::Number(
                self.collect_numeric(current, args)?.iter().sum(),
            )),
            "AVG" | "AVERAGE" => {
                let values = self.collect_numeric(current, args)?;
                if values.is_empty() {
                    Ok(CalculatedValue::Number(0.0))
                } else {
                    Ok(CalculatedValue::Number(
                        values.iter().sum::<f64>() / values.len() as f64,
                    ))
                }
            }
            "MIN" => {
                let values = self.collect_numeric(current, args)?;
                Ok(CalculatedValue::Number(
                    values.into_iter().min_by(f64::total_cmp).unwrap_or(0.0),
                ))
            }
            "MAX" => {
                let values = self.collect_numeric(current, args)?;
                Ok(CalculatedValue::Number(
                    values.into_iter().max_by(f64::total_cmp).unwrap_or(0.0),
                ))
            }
            "COUNT" => Ok(CalculatedValue::Number(
                self.collect_numeric(current, args)?.len() as f64,
            )),
            "IF" => {
                if args.len() != 3 {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: "IF 需要三个参数".into(),
                    });
                }
                let condition = self.evaluate_expression(current, &args[0])?;
                let truthy = is_truthy(current, condition)?;
                let branch = if truthy { &args[1] } else { &args[2] };
                self.evaluate_expression(current, branch)
            }
            "IFERROR" => match self.evaluate_expression(current, first_arg(args)?) {
                Ok(value) => Ok(value),
                Err(_) => self.evaluate_expression(current, second_arg(args)?),
            },
            "IFNA" => match self.evaluate_expression(current, first_arg(args)?) {
                Ok(value) => Ok(value),
                Err(_) => self.evaluate_expression(current, second_arg(args)?),
            },
            "IFS" => {
                if args.len() < 2 || !args.len().is_multiple_of(2) {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: "IFS 需要成对的条件和返回值".into(),
                    });
                }
                for pair in args.chunks(2) {
                    let cond = self.evaluate_expression(current, &pair[0])?;
                    if is_truthy(current, cond)? {
                        return self.evaluate_expression(current, &pair[1]);
                    }
                }
                Err(FormulaCalculationError::TypeMismatch {
                    cell: current.clone(),
                    operation: "IFS 无匹配条件".into(),
                })
            }
            "SWITCH" => {
                if args.len() < 3 {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: "SWITCH 至少需要三个参数".into(),
                    });
                }
                let target = self.evaluate_expression(current, &args[0])?;
                let mut i = 1;
                while i + 1 < args.len() {
                    let candidate = self.evaluate_expression(current, &args[i])?;
                    if values_equal_loose(&target, &candidate) {
                        return self.evaluate_expression(current, &args[i + 1]);
                    }
                    i += 2;
                }
                if i < args.len() {
                    return self.evaluate_expression(current, &args[i]);
                }
                Err(FormulaCalculationError::TypeMismatch {
                    cell: current.clone(),
                    operation: "SWITCH 无匹配值".into(),
                })
            }
            "XOR" => {
                let mut truthy_count = 0usize;
                for arg in args {
                    for value in self.evaluate_values(current, arg)? {
                        if is_truthy_value(&value) {
                            truthy_count += 1;
                        }
                    }
                }
                Ok(CalculatedValue::Bool(truthy_count % 2 == 1))
            }
            "COUNTIFS" => {
                if args.len() < 2 || !args.len().is_multiple_of(2) {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: "COUNTIFS 需要成对的范围和条件".into(),
                    });
                }
                let mut pairs = Vec::new();
                for chunk in args.chunks(2) {
                    let vals = self.evaluate_values(current, &chunk[0])?;
                    let crit = self.evaluate_expression(current, &chunk[1])?;
                    pairs.push((vals, crit));
                }
                let len = pairs[0].0.len();
                let mut matched = 0usize;
                for idx in 0..len {
                    if pairs.iter().all(|(vals, crit)| {
                        vals.get(idx).is_some_and(|v| matches_criteria(v, crit))
                    }) {
                        matched += 1;
                    }
                }
                Ok(CalculatedValue::Number(matched as f64))
            }
            "SUMIFS" | "AVERAGEIFS" => {
                if args.len() < 3 || !(args.len() - 1).is_multiple_of(2) {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: format!("{function} 参数数量无效"),
                    });
                }
                let target_vals = self.evaluate_values(current, &args[0])?;
                let mut pairs = Vec::new();
                for chunk in args[1..].chunks(2) {
                    let vals = self.evaluate_values(current, &chunk[0])?;
                    let crit = self.evaluate_expression(current, &chunk[1])?;
                    pairs.push((vals, crit));
                }
                let mut sum = 0.0;
                let mut count = 0usize;
                for (idx, value) in target_vals.iter().enumerate() {
                    if pairs.iter().all(|(vals, crit)| {
                        vals.get(idx).is_some_and(|v| matches_criteria(v, crit))
                    }) {
                        if let Some(n) = as_number(value) {
                            sum += n;
                            count += 1;
                        }
                    }
                }
                if function == "AVERAGEIFS" {
                    if count == 0 {
                        return Err(FormulaCalculationError::DivisionByZero {
                            cell: current.clone(),
                        });
                    }
                    Ok(CalculatedValue::Number(sum / count as f64))
                } else {
                    Ok(CalculatedValue::Number(sum))
                }
            }
            "COUNTBLANK" => {
                let values = self.evaluate_values(current, first_arg(args)?)?;
                let blanks = values
                    .iter()
                    .filter(|v| match v {
                        CalculatedValue::Blank => true,
                        CalculatedValue::Text(s) => s.is_empty(),
                        _ => false,
                    })
                    .count();
                Ok(CalculatedValue::Number(blanks as f64))
            }
            "SUMPRODUCT" => {
                if args.is_empty() {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: "SUMPRODUCT 至少需要一个数组参数".into(),
                    });
                }
                let mut arrays = Vec::with_capacity(args.len());
                for arg in args {
                    arrays.push(self.evaluate_values(current, arg)?);
                }
                let len = arrays[0].len();
                let mut total = 0.0;
                for idx in 0..len {
                    let mut prod = 1.0;
                    for arr in &arrays {
                        prod *= arr.get(idx).and_then(as_number).unwrap_or(0.0);
                    }
                    total += prod;
                }
                finite_number(current, total)
            }
            "PRODUCT" => {
                let nums = self.collect_numeric(current, args)?;
                if nums.is_empty() {
                    Ok(CalculatedValue::Number(0.0))
                } else {
                    finite_number(current, nums.iter().product())
                }
            }
            "RANK" => {
                let target = self.single_number(current, args, 0)?;
                let nums: Vec<f64> = self
                    .evaluate_values(current, second_arg(args)?)?
                    .iter()
                    .filter_map(as_number)
                    .collect();
                let ascending = self.optional_number(current, args, 2, 0.0)? != 0.0;
                let rank = if ascending {
                    nums.iter().filter(|&&n| n < target).count() + 1
                } else {
                    nums.iter().filter(|&&n| n > target).count() + 1
                };
                Ok(CalculatedValue::Number(rank as f64))
            }
            "STDEV.P" => {
                let values = self.collect_numeric(current, args)?;
                if values.is_empty() {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                let mean = values.iter().sum::<f64>() / values.len() as f64;
                let variance =
                    values.iter().map(|v| (v - mean).powi(2)).sum::<f64>() / values.len() as f64;
                finite_number(current, variance.sqrt())
            }
            "PROPER" => {
                let text = self.text_arg(current, args, 0)?;
                let mut out = String::with_capacity(text.len());
                let mut start_word = true;
                for ch in text.chars() {
                    if ch.is_alphabetic() {
                        if start_word {
                            for up in ch.to_uppercase() {
                                out.push(up);
                            }
                            start_word = false;
                        } else {
                            for low in ch.to_lowercase() {
                                out.push(low);
                            }
                        }
                    } else {
                        out.push(ch);
                        start_word = true;
                    }
                }
                Ok(CalculatedValue::Text(out))
            }
            "REPT" => {
                let text = self.text_arg(current, args, 0)?;
                let count = self.single_number(current, args, 1)?;
                if !(0.0..=10_000.0).contains(&count) {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "REPT 重复次数越界".into(),
                    });
                }
                Ok(CalculatedValue::Text(text.repeat(count as usize)))
            }
            "VALUE" => {
                let text = self.text_arg(current, args, 0)?;
                let cleaned = text.trim().replace(',', "").replace(['¥', '$'], "");
                if let Some(pct) = cleaned.strip_suffix('%') {
                    let parsed = pct.trim().parse::<f64>().map_err(|_| {
                        FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: "VALUE 无法解析数字".into(),
                        }
                    })?;
                    return finite_number(current, parsed / 100.0);
                }
                let parsed =
                    cleaned
                        .parse::<f64>()
                        .map_err(|_| FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: "VALUE 无法解析数字".into(),
                        })?;
                finite_number(current, parsed)
            }
            "TEXT" => {
                let val = self.evaluate_expression(current, first_arg(args)?)?;
                let fmt = self.text_arg(current, args, 1)?;
                let Some(num) = as_number(&val) else {
                    return Ok(CalculatedValue::Text(as_text(&val)));
                };
                let lower = fmt.to_lowercase();
                if lower.contains("yyyy") {
                    let (y, m, d) = ymd_from_serial_system(num, self.model.metadata.date_system);
                    let formatted = lower
                        .replace("yyyy", &format!("{y:04}"))
                        .replace("mm", &format!("{m:02}"))
                        .replace("dd", &format!("{d:02}"));
                    return Ok(CalculatedValue::Text(formatted));
                }
                if fmt.contains('%') {
                    let decimals = fmt
                        .split('.')
                        .nth(1)
                        .map(|p| p.chars().filter(|c| *c == '0').count())
                        .unwrap_or(0);
                    return Ok(CalculatedValue::Text(format!(
                        "{:.prec$}%",
                        num * 100.0,
                        prec = decimals
                    )));
                }
                let decimals = fmt
                    .split('.')
                    .nth(1)
                    .map(|p| p.chars().filter(|c| *c == '0').count())
                    .unwrap_or(0);
                let prefix = if fmt.starts_with('¥') {
                    "¥"
                } else if fmt.starts_with('$') {
                    "$"
                } else {
                    ""
                };
                Ok(CalculatedValue::Text(format!(
                    "{prefix}{:.prec$}",
                    num,
                    prec = decimals
                )))
            }
            "T" => match self.evaluate_expression(current, first_arg(args)?)? {
                CalculatedValue::Text(s) => Ok(CalculatedValue::Text(s)),
                _ => Ok(CalculatedValue::Text(String::new())),
            },
            "EDATE" | "EOMONTH" => {
                let start = self.single_number(current, args, 0)?;
                let months = self.single_number(current, args, 1)?.trunc() as i64;
                let (year, month, day) =
                    ymd_from_serial_system(start, self.model.metadata.date_system);
                let total_months = year * 12 + (month - 1) + months;
                let next_year = total_months.div_euclid(12);
                let next_month = total_months.rem_euclid(12) + 1;
                let max_day = days_in_month(next_year, next_month);
                let target_day = if function == "EOMONTH" {
                    max_day
                } else {
                    day.min(max_day)
                };
                Ok(CalculatedValue::Number(serial_from_ymd_system(
                    next_year,
                    next_month,
                    target_day,
                    self.model.metadata.date_system,
                )))
            }
            "DATEDIF" => {
                let start = self.single_number(current, args, 0)?.floor();
                let end = self.single_number(current, args, 1)?.floor();
                let unit = self.text_arg(current, args, 2)?.to_uppercase();
                if end < start {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "DATEDIF 结束日期早于开始日期".into(),
                    });
                }
                let (sy, sm, sd) = ymd_from_serial_system(start, self.model.metadata.date_system);
                let (ey, em, ed) = ymd_from_serial_system(end, self.model.metadata.date_system);
                let diff = match unit.as_str() {
                    "D" => (end - start) as i64,
                    "M" => {
                        let mut m = (ey - sy) * 12 + (em - sm);
                        if ed < sd {
                            m -= 1;
                        }
                        m.max(0)
                    }
                    "Y" => {
                        let mut y = ey - sy;
                        if em < sm || (em == sm && ed < sd) {
                            y -= 1;
                        }
                        y.max(0)
                    }
                    _ => {
                        return Err(FormulaCalculationError::TypeMismatch {
                            cell: current.clone(),
                            operation: format!("DATEDIF 不支持单位：{unit}"),
                        })
                    }
                };
                Ok(CalculatedValue::Number(diff as f64))
            }
            "WEEKDAY" => {
                let serial = self.single_number(current, args, 0)?.floor();
                let return_type = self.optional_number(current, args, 1, 1.0)? as i64;
                let (y, m, d) = ymd_from_serial_system(serial, self.model.metadata.date_system);
                // 1970-01-01 was Thursday (4 when Sun=0..Sat=6)
                let sun0 = (days_from_civil(y, m, d) + 4).rem_euclid(7);
                let result = match return_type {
                    1 => sun0 + 1,
                    2 => ((sun0 + 6) % 7) + 1,
                    3 => (sun0 + 6) % 7,
                    _ => sun0 + 1,
                };
                Ok(CalculatedValue::Number(result as f64))
            }
            "DAYS" => {
                let end = self.single_number(current, args, 0)?.floor();
                let start = self.single_number(current, args, 1)?.floor();
                Ok(CalculatedValue::Number(end - start))
            }
            "NETWORKDAYS" => {
                let start = self.single_number(current, args, 0)?.floor() as i64;
                let end = self.single_number(current, args, 1)?.floor() as i64;
                let (lo, hi, sign) = if start <= end {
                    (start, end, 1)
                } else {
                    (end, start, -1)
                };
                let mut count = 0i64;
                for s in lo..=hi {
                    let (y, m, d) =
                        ymd_from_serial_system(s as f64, self.model.metadata.date_system);
                    let sun0 = (days_from_civil(y, m, d) + 4).rem_euclid(7);
                    if sun0 != 0 && sun0 != 6 {
                        count += 1;
                    }
                }
                Ok(CalculatedValue::Number((count * sign) as f64))
            }
            "TIME" => {
                let h = self.single_number(current, args, 0)?;
                let m = self.single_number(current, args, 1)?;
                let s = self.single_number(current, args, 2)?;
                let secs = (h * 3600.0 + m * 60.0 + s).rem_euclid(86_400.0);
                Ok(CalculatedValue::Number(secs / 86_400.0))
            }
            "HOUR" | "MINUTE" | "SECOND" => {
                let serial = self.single_number(current, args, 0)?;
                let frac = serial.rem_euclid(1.0);
                let total_secs = (frac * 86_400.0).round() as u64;
                let out = match function.as_str() {
                    "HOUR" => (total_secs / 3600) % 24,
                    "MINUTE" => (total_secs / 60) % 60,
                    _ => total_secs % 60,
                };
                Ok(CalculatedValue::Number(out as f64))
            }
            "PI" => Ok(CalculatedValue::Number(std::f64::consts::PI)),
            "LN" => {
                let v = self.single_number(current, args, 0)?;
                if v <= 0.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "LN 参数必须大于 0".into(),
                    });
                }
                finite_number(current, v.ln())
            }
            "LOG10" => {
                let v = self.single_number(current, args, 0)?;
                if v <= 0.0 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "LOG10 参数必须大于 0".into(),
                    });
                }
                finite_number(current, v.log10())
            }
            "LOG" => {
                let v = self.single_number(current, args, 0)?;
                let base = self.optional_number(current, args, 1, 10.0)?;
                if v <= 0.0 || base <= 0.0 || (base - 1.0).abs() < 1e-12 {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "LOG 参数越界".into(),
                    });
                }
                finite_number(current, v.log(base))
            }
            "EXP" => finite_number(current, self.single_number(current, args, 0)?.exp()),
            "SIGN" => {
                let v = self.single_number(current, args, 0)?;
                Ok(CalculatedValue::Number(if v > 0.0 {
                    1.0
                } else if v < 0.0 {
                    -1.0
                } else {
                    0.0
                }))
            }
            "TRUNC" => {
                let v = self.single_number(current, args, 0)?;
                let digits = self.optional_number(current, args, 1, 0.0)? as i32;
                let factor = 10f64.powi(digits);
                finite_number(current, (v * factor).trunc() / factor)
            }
            "EVEN" => {
                let v = self.single_number(current, args, 0)?;
                let res = if v >= 0.0 {
                    (v / 2.0).ceil() * 2.0
                } else {
                    (v / 2.0).floor() * 2.0
                };
                finite_number(current, res)
            }
            "ODD" => {
                let v = self.single_number(current, args, 0)?;
                let res = if v == 0.0 {
                    1.0
                } else if v > 0.0 {
                    let c = v.ceil();
                    if (c as i64) % 2 == 0 {
                        c + 1.0
                    } else {
                        c
                    }
                } else {
                    let f = v.floor();
                    if (f as i64) % 2 == 0 {
                        f - 1.0
                    } else {
                        f
                    }
                };
                finite_number(current, res)
            }
            "MROUND" => {
                let v = self.single_number(current, args, 0)?;
                let multiple = self.single_number(current, args, 1)?;
                if multiple == 0.0 {
                    return Ok(CalculatedValue::Number(0.0));
                }
                finite_number(current, (v / multiple).round() * multiple)
            }
            "ISBLANK" => match self.evaluate_expression(current, first_arg(args)?) {
                Ok(CalculatedValue::Blank) => Ok(CalculatedValue::Bool(true)),
                Err(FormulaCalculationError::UnknownReference { .. }) => {
                    Ok(CalculatedValue::Bool(true))
                }
                _ => Ok(CalculatedValue::Bool(false)),
            },
            "ISNUMBER" => Ok(CalculatedValue::Bool(matches!(
                self.evaluate_expression(current, first_arg(args)?),
                Ok(CalculatedValue::Number(_))
            ))),
            "ISTEXT" => Ok(CalculatedValue::Bool(matches!(
                self.evaluate_expression(current, first_arg(args)?),
                Ok(CalculatedValue::Text(_))
            ))),
            "ISLOGICAL" => Ok(CalculatedValue::Bool(matches!(
                self.evaluate_expression(current, first_arg(args)?),
                Ok(CalculatedValue::Bool(_))
            ))),
            "ISERROR" | "ISNA" => Ok(CalculatedValue::Bool(matches!(
                self.evaluate_expression(current, first_arg(args)?),
                Err(_) | Ok(CalculatedValue::Error { .. })
            ))),
            "ROW" => {
                if let Some(arg) = args.first() {
                    match arg {
                        Expr::Reference(reference) => {
                            let resolved = self.resolve_coordinate(current, reference)?;
                            return Ok(CalculatedValue::Number((resolved.row + 1) as f64));
                        }
                        Expr::Range { start, .. } => {
                            let resolved = self.resolve_coordinate(current, start)?;
                            return Ok(CalculatedValue::Number((resolved.row + 1) as f64));
                        }
                        _ => {}
                    }
                }
                Ok(CalculatedValue::Number((current.row + 1) as f64))
            }
            "COLUMN" => {
                if let Some(arg) = args.first() {
                    match arg {
                        Expr::Reference(reference) => {
                            let resolved = self.resolve_coordinate(current, reference)?;
                            return Ok(CalculatedValue::Number((resolved.column + 1) as f64));
                        }
                        Expr::Range { start, .. } => {
                            let resolved = self.resolve_coordinate(current, start)?;
                            return Ok(CalculatedValue::Number((resolved.column + 1) as f64));
                        }
                        _ => {}
                    }
                }
                Ok(CalculatedValue::Number((current.column + 1) as f64))
            }
            "ROWS" | "COLUMNS" => {
                let input = first_arg(args)?;
                if matches!(input, Expr::Reference(_)) {
                    return Ok(CalculatedValue::Number(1.));
                }
                let matrix = self.matrix(current, input)?;
                Ok(CalculatedValue::Number(if function == "ROWS" {
                    matrix.height
                } else {
                    matrix.width
                } as f64))
            }
            "CHOOSE" => {
                let index = self.single_number(current, args, 0)? as usize;
                if index == 0 || index >= args.len() {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "CHOOSE 索引越界".into(),
                    });
                }
                self.evaluate_expression(current, &args[index])
            }
            other => Err(FormulaCalculationError::UnsupportedFunction {
                cell: current.clone(),
                function: other.into(),
            }),
        }
    }

    fn matrix(
        &self,
        current: &CellAddress,
        expr: &Expr,
    ) -> Result<Matrix<'a>, FormulaCalculationError> {
        match expr {
            Expr::Function { name, args } if name.eq_ignore_ascii_case("IMPORTRANGE") => {
                self.import_matrix(current, args)
            }
            Expr::Range { start, end } => {
                let a = self.resolve_coordinate(current, start)?;
                let b = self.resolve_coordinate(current, end)?;
                if a.sheet_id != b.sheet_id {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "跨工作表范围".into(),
                    });
                }
                Ok(Matrix {
                    width: a.column.abs_diff(b.column) + 1,
                    height: a.row.abs_diff(b.row) + 1,
                    source: MatrixSource::Local(CellAddress {
                        sheet_id: a.sheet_id,
                        row: a.row.min(b.row),
                        column: a.column.min(b.column),
                    }),
                })
            }
            _ => Err(FormulaCalculationError::UnsupportedRange {
                cell: current.clone(),
            }),
        }
    }

    fn lookup_matrix(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
        horizontal: bool,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let needle = self.evaluate_expression(current, first_arg(args)?)?;
        let table = self.matrix(current, second_arg(args)?)?;
        let index = self.single_number(current, args, 2)? as u32;
        let (length, extent, name) = if horizontal {
            (table.width, table.height, "HLOOKUP")
        } else {
            (table.height, table.width, "VLOOKUP")
        };
        if index == 0 || index > extent {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: format!("{name} 行列序号越界"),
            });
        }
        for offset in 0..length {
            let read = |calc: &mut Self, i| {
                if horizontal {
                    table.read(calc, i, offset)
                } else {
                    table.read(calc, offset, i)
                }
            };
            if values_equal_loose(&read(self, 0)?, &needle) {
                return read(self, index - 1);
            }
        }
        Err(FormulaCalculationError::TypeMismatch {
            cell: current.clone(),
            operation: format!("{name} 未找到匹配值"),
        })
    }

    fn index_range(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let table = self.matrix(current, first_arg(args)?)?;
        let row = self.single_number(current, args, 1)? as u32;
        let column = self.optional_number(current, args, 2, 1.)? as u32;
        if row == 0 || column == 0 || row > table.height || column > table.width {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: "INDEX 行列序号越界".into(),
            });
        }
        table.read(self, row - 1, column - 1)
    }

    fn evaluate_financial_annuity(
        &mut self,
        current: &CellAddress,
        function: &str,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let rate = self.single_number(current, args, 0)?;
        let periods = self.single_number(current, args, 1)?;
        if periods <= 0.0 || rate <= -1.0 {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: format!("{function} 参数越界"),
            });
        }
        let third = self.single_number(current, args, 2)?;
        let fourth = self.optional_number(current, args, 3, 0.0)?;
        let timing = self.optional_number(current, args, 4, 0.0)?;
        if timing != 0.0 && timing != 1.0 {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: format!("{function} type 只能为 0 或 1"),
            });
        }
        let growth = (1.0 + rate).powf(periods);
        let factor = if rate.abs() < 1e-12 {
            periods
        } else {
            (growth - 1.0) / rate
        };
        let result = match function {
            "PV" => -(fourth + third * (1.0 + rate * timing) * factor) / growth,
            "FV" => -(fourth * growth + third * (1.0 + rate * timing) * factor),
            "PMT" => -(fourth + third * growth) / ((1.0 + rate * timing) * factor),
            _ => unreachable!("financial dispatcher uses a closed function set"),
        };
        finite_number(current, result)
    }

    /// 求第 `index` 个参数的数值（Excel 数字语义）。
    fn single_number(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
        index: usize,
    ) -> Result<f64, FormulaCalculationError> {
        let Some(expression) = args.get(index) else {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: format!("缺少第 {} 个参数", index + 1),
            });
        };
        let value = self.evaluate_expression(current, expression)?;
        number_value(current, value, "数值参数")
    }

    fn optional_number(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
        index: usize,
        default: f64,
    ) -> Result<f64, FormulaCalculationError> {
        match args.get(index) {
            Some(expression) => number_value(
                current,
                self.evaluate_expression(current, expression)?,
                "数值参数",
            ),
            None => Ok(default),
        }
    }

    /// 求第 `index` 个参数的文本。
    fn text_arg(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
        index: usize,
    ) -> Result<String, FormulaCalculationError> {
        let Some(expression) = args.get(index) else {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: format!("缺少第 {} 个参数", index + 1),
            });
        };
        let value = self.evaluate_expression(current, expression)?;
        Ok(as_text(&value))
    }

    /// 平铺收集全部参数的值（范围展开成单值序列）。
    fn collect_all(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<Vec<CalculatedValue>, FormulaCalculationError> {
        let mut out = Vec::new();
        for arg in args {
            out.extend(self.evaluate_values(current, arg)?);
        }
        Ok(out)
    }

    /// Collects the numeric values of an argument list, ignoring blanks and text
    /// the same way an Excel range aggregate does.
    fn collect_numeric(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<Vec<f64>, FormulaCalculationError> {
        let mut out = Vec::new();
        for arg in args {
            for value in self.evaluate_values(current, arg)? {
                if let Some(number) = range_number(value) {
                    out.push(number);
                }
            }
        }
        Ok(out)
    }

    /// Resolves a reference to coordinates without requiring the cell to exist,
    /// which is required for range endpoints that may be empty.
    fn resolve_coordinate(
        &self,
        current: &CellAddress,
        reference: &Reference,
    ) -> Result<CellAddress, FormulaCalculationError> {
        let sheet_id = match &reference.sheet {
            Some(sheet) => self
                .sheets
                .get(&normalize_sheet(sheet))
                .cloned()
                .ok_or_else(|| FormulaCalculationError::UnknownSheet {
                    cell: current.clone(),
                    sheet: sheet.clone(),
                })?,
            None => current.sheet_id.clone(),
        };
        Ok(CellAddress {
            sheet_id,
            row: reference.row,
            column: reference.column,
        })
    }

    fn resolve_reference(
        &self,
        current: &CellAddress,
        reference: &Reference,
    ) -> Result<CellAddress, FormulaCalculationError> {
        let sheet_id = match &reference.sheet {
            Some(sheet) => self
                .sheets
                .get(&normalize_sheet(sheet))
                .cloned()
                .ok_or_else(|| FormulaCalculationError::UnknownSheet {
                    cell: current.clone(),
                    sheet: sheet.clone(),
                })?,
            None => current.sheet_id.clone(),
        };
        let address = CellAddress {
            sheet_id,
            row: reference.row,
            column: reference.column,
        };
        if self.cell_at(&address).is_none() {
            return Err(FormulaCalculationError::UnknownReference {
                cell: current.clone(),
                reference: address,
            });
        }
        Ok(address)
    }
}

/// Excel 1900 日期系统在 serial 60 保留虚构的 1900-02-29。
const EXCEL_EPOCH_DAYS: i64 = -25_569; // days_from_civil(1899, 12, 30) 相对 1970-01-01

/// Howard Hinnant 的 civil_from_days / days_from_civil 算法（公历日数互转）。
fn days_in_month(year: i64, month: i64) -> i64 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if (year % 4 == 0 && year % 100 != 0) || year % 400 == 0 {
                29
            } else {
                28
            }
        }
        _ => 30,
    }
}

fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = if year >= 0 { year } else { year - 399 } / 400;
    let year_of_era = year - era * 400;
    let day_of_year = (153 * (if month > 2 { month - 3 } else { month + 9 }) + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

fn civil_from_days(days: i64) -> (i64, i64, i64) {
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let day_of_era = z - era * 146_097;
    let year_of_era =
        (day_of_era - day_of_era / 1460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let year = year_of_era + era * 400;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let mp = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * mp + 2) / 5 + 1;
    let month = if mp < 10 { mp + 3 } else { mp - 9 };
    (if month <= 2 { year + 1 } else { year }, month, day)
}

/// Excel serial（含小数天 = 时间）。
fn serial_now(date_system: DateSystem) -> f64 {
    // wasm32-unknown-unknown has no OS clock. Keep the same UTC serial
    // conversion in the native engine and the browser.
    #[cfg(all(target_arch = "wasm32", target_os = "unknown"))]
    let seconds = js_sys::Date::now() / 1000.0;
    #[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
    let seconds = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs_f64();
    serial_from_unix_seconds(seconds, date_system)
}

fn serial_from_unix_seconds(seconds: f64, date_system: DateSystem) -> f64 {
    seconds / 86_400.0
        - EXCEL_EPOCH_DAYS as f64
        - if date_system == DateSystem::Excel1904 {
            1_462.0
        } else {
            0.0
        }
}

fn serial_from_ymd_system(year: i64, month: i64, day: i64, date_system: DateSystem) -> f64 {
    serial_from_ymd(year, month, day)
        - if date_system == DateSystem::Excel1904 {
            1_462.0
        } else {
            0.0
        }
}

fn ymd_from_serial_system(serial: f64, date_system: DateSystem) -> (i64, i64, i64) {
    ymd_from_serial(
        serial
            + if date_system == DateSystem::Excel1904 {
                1_462.0
            } else {
                0.0
            },
    )
}

fn serial_from_ymd(year: i64, month: i64, day: i64) -> f64 {
    if (year, month, day) == (1900, 2, 29) {
        return 60.0;
    }
    let days = days_from_civil(year, month, day) - EXCEL_EPOCH_DAYS;
    (if days <= 60 { days - 1 } else { days }) as f64
}

fn ymd_from_serial(serial: f64) -> (i64, i64, i64) {
    let days = serial.floor() as i64;
    if days == 60 {
        return (1900, 2, 29);
    }
    civil_from_days(EXCEL_EPOCH_DAYS + days + i64::from(days < 60))
}

/// 数值文本互认：Excel 的 "5" 参与数值比较。
fn as_number(value: &CalculatedValue) -> Option<f64> {
    match value {
        CalculatedValue::Number(number) => Some(*number),
        CalculatedValue::Blank => Some(0.0),
        CalculatedValue::Text(text) => text.trim().parse::<f64>().ok(),
        CalculatedValue::Bool(flag) => Some(if *flag { 1.0 } else { 0.0 }),
        CalculatedValue::Error { .. } => None,
    }
}

fn as_text(value: &CalculatedValue) -> String {
    match value {
        CalculatedValue::Blank => String::new(),
        CalculatedValue::Number(number) => {
            if number.fract() == 0.0 && number.abs() < 1e15 {
                format!("{}", *number as i64)
            } else {
                format!("{number}")
            }
        }
        CalculatedValue::Text(text) => text.clone(),
        CalculatedValue::Bool(flag) => if *flag { "TRUE" } else { "FALSE" }.into(),
        CalculatedValue::Error { code, .. } => code.display_text(),
    }
}

/// COUNTIF/SUMIF 条件匹配器：支持 "">=5""/""<>x""/""文本"" 与裸值。
fn matches_criteria(value: &CalculatedValue, criteria: &CalculatedValue) -> bool {
    let text = as_text(criteria);
    let (operator, operand) = if let Some(stripped) = text.strip_prefix(">=") {
        (">=", stripped)
    } else if let Some(stripped) = text.strip_prefix("<=") {
        ("<=", stripped)
    } else if let Some(stripped) = text.strip_prefix("<>") {
        ("<>", stripped)
    } else if let Some(stripped) = text.strip_prefix('>') {
        (">", stripped)
    } else if let Some(stripped) = text.strip_prefix('<') {
        ("<", stripped)
    } else if let Some(stripped) = text.strip_prefix('=') {
        ("=", stripped)
    } else {
        ("=", text.as_str())
    };
    let operand_number = operand.trim().parse::<f64>().ok();
    let value_number = as_number(value);
    match operator {
        "=" => match (operand_number, value_number) {
            (Some(expected), Some(actual)) => (actual - expected).abs() < 1e-9,
            _ => as_text(value).eq_ignore_ascii_case(operand),
        },
        "<>" => match (operand_number, value_number) {
            (Some(expected), Some(actual)) => (actual - expected).abs() >= 1e-9,
            _ => !as_text(value).eq_ignore_ascii_case(operand),
        },
        _ => {
            let (Some(expected), Some(actual)) = (operand_number, value_number) else {
                return false;
            };
            match operator {
                ">" => actual > expected,
                ">=" => actual >= expected,
                "<" => actual < expected,
                "<=" => actual <= expected,
                _ => false,
            }
        }
    }
}

fn normalize_sheet(value: &str) -> String {
    value.trim().to_ascii_lowercase()
}

fn constant_value(
    cell: &CellAddress,
    value: Option<&Value>,
) -> Result<CalculatedValue, FormulaCalculationError> {
    match value {
        None | Some(Value::Null) => Ok(CalculatedValue::Blank),
        Some(Value::Bool(value)) => Ok(CalculatedValue::Bool(*value)),
        Some(Value::String(value)) => Ok(CalculatedValue::Text(value.clone())),
        Some(Value::Number(value)) => value
            .as_f64()
            .filter(|number| number.is_finite())
            .map(CalculatedValue::Number)
            .ok_or_else(|| FormulaCalculationError::UnsupportedValue { cell: cell.clone() }),
        Some(Value::Array(_) | Value::Object(_)) => {
            Err(FormulaCalculationError::UnsupportedValue { cell: cell.clone() })
        }
    }
}

fn number_value(
    cell: &CellAddress,
    value: CalculatedValue,
    operation: &str,
) -> Result<f64, FormulaCalculationError> {
    match value {
        CalculatedValue::Number(value) => Ok(value),
        _ => Err(FormulaCalculationError::TypeMismatch {
            cell: cell.clone(),
            operation: operation.into(),
        }),
    }
}

fn finite_number(
    cell: &CellAddress,
    value: f64,
) -> Result<CalculatedValue, FormulaCalculationError> {
    value
        .is_finite()
        .then_some(CalculatedValue::Number(value))
        .ok_or_else(|| FormulaCalculationError::NonFinite { cell: cell.clone() })
}

/// Coerces a value into a numeric cell for range functions; `None` for a blank
/// or text cell so range aggregates skip them like Excel does.
fn range_number(value: CalculatedValue) -> Option<f64> {
    match value {
        CalculatedValue::Number(value) => Some(value),
        CalculatedValue::Bool(value) => Some(if value { 1.0 } else { 0.0 }),
        CalculatedValue::Blank | CalculatedValue::Text(_) | CalculatedValue::Error { .. } => None,
    }
}

fn first_arg(args: &[Expr]) -> Result<&Expr, FormulaCalculationError> {
    args.first().ok_or(FormulaCalculationError::TypeMismatch {
        cell: CellAddress {
            sheet_id: String::new(),
            row: 0,
            column: 0,
        },
        operation: "缺少参数".into(),
    })
}

fn second_arg(args: &[Expr]) -> Result<&Expr, FormulaCalculationError> {
    args.get(1).ok_or(FormulaCalculationError::TypeMismatch {
        cell: CellAddress {
            sheet_id: String::new(),
            row: 0,
            column: 0,
        },
        operation: "缺少第二个参数".into(),
    })
}

/// 宽松布尔判定（AND/OR 用）：Blank=false、Number!=0、Text 非空、Bool 本身。
fn is_truthy_value(value: &CalculatedValue) -> bool {
    match value {
        CalculatedValue::Blank => false,
        CalculatedValue::Number(number) => *number != 0.0,
        CalculatedValue::Bool(flag) => *flag,
        CalculatedValue::Text(text) => !text.is_empty(),
        CalculatedValue::Error { .. } => false,
    }
}

/// VLOOKUP 匹配：数字按值、文本按大小写不敏感、Bool 相等。
fn values_equal_loose(left: &CalculatedValue, right: &CalculatedValue) -> bool {
    match (as_number(left), as_number(right)) {
        (Some(a), Some(b)) => (a - b).abs() < 1e-9,
        _ => as_text(left).eq_ignore_ascii_case(&as_text(right)),
    }
}

fn is_truthy(cell: &CellAddress, value: CalculatedValue) -> Result<bool, FormulaCalculationError> {
    match value {
        CalculatedValue::Bool(value) => Ok(value),
        CalculatedValue::Number(value) => Ok(value != 0.0),
        CalculatedValue::Blank => Ok(false),
        CalculatedValue::Text(_) | CalculatedValue::Error { .. } => {
            Err(FormulaCalculationError::TypeMismatch {
                cell: cell.clone(),
                operation: "IF 条件".into(),
            })
        }
    }
}

fn compare_values(
    cell: &CellAddress,
    left: CalculatedValue,
    right: CalculatedValue,
    operator: BinOp,
) -> Result<bool, FormulaCalculationError> {
    let ordering = match (left, right) {
        (CalculatedValue::Number(a), CalculatedValue::Number(b)) => a.partial_cmp(&b),
        (CalculatedValue::Text(a), CalculatedValue::Text(b)) => Some(a.cmp(&b)),
        (CalculatedValue::Bool(a), CalculatedValue::Bool(b)) => Some(a.cmp(&b)),
        (CalculatedValue::Blank, CalculatedValue::Blank) => Some(std::cmp::Ordering::Equal),
        (CalculatedValue::Blank, CalculatedValue::Number(_))
        | (CalculatedValue::Number(_), CalculatedValue::Blank)
        | (CalculatedValue::Blank, CalculatedValue::Text(_))
        | (CalculatedValue::Text(_), CalculatedValue::Blank)
        | (CalculatedValue::Blank, CalculatedValue::Bool(_))
        | (CalculatedValue::Bool(_), CalculatedValue::Blank) => {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: cell.clone(),
                operation: "比较".into(),
            })
        }
        _ => {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: cell.clone(),
                operation: "比较".into(),
            })
        }
    };
    let ordering =
        ordering.ok_or_else(|| FormulaCalculationError::NonFinite { cell: cell.clone() })?;
    Ok(match operator {
        BinOp::Eq => ordering == std::cmp::Ordering::Equal,
        BinOp::Ne => ordering != std::cmp::Ordering::Equal,
        BinOp::Gt => ordering == std::cmp::Ordering::Greater,
        BinOp::Lt => ordering == std::cmp::Ordering::Less,
        BinOp::Ge => ordering != std::cmp::Ordering::Less,
        BinOp::Le => ordering != std::cmp::Ordering::Greater,
        _ => unreachable!("comparison operator"),
    })
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum BinOp {
    Add,
    Sub,
    Mul,
    Div,
    Eq,
    Ne,
    Gt,
    Lt,
    Ge,
    Le,
}

#[derive(Debug, Clone, PartialEq)]
enum Expr {
    InvalidReference,
    Number(f64),
    Text(String),
    Reference(Reference),
    Range {
        start: Reference,
        end: Reference,
    },
    Function {
        name: String,
        args: Vec<Expr>,
    },
    Unary {
        operator: char,
        value: Box<Expr>,
    },
    Binary {
        left: Box<Expr>,
        operator: BinOp,
        right: Box<Expr>,
    },
}

#[derive(Debug, Clone, PartialEq)]
struct Reference {
    sheet: Option<String>,
    row: u32,
    column: u32,
}

#[derive(Debug, Clone, PartialEq)]
enum Token {
    InvalidReference,
    Number(f64),
    Text(String),
    Reference(Reference),
    Identifier(String),
    Plus,
    Ampersand,
    Minus,
    Star,
    Slash,
    LeftParen,
    RightParen,
    Comma,
    Colon,
    Equal,
    NotEqual,
    Greater,
    Less,
    GreaterEqual,
    LessEqual,
    ExternalWorkbook,
    End,
}

struct Parser {
    tokens: Vec<Token>,
    position: usize,
}

impl Parser {
    fn new(formula: &str) -> Self {
        let source = formula.trim().strip_prefix('=').unwrap_or(formula.trim());
        Self {
            tokens: Lexer::new(source).tokenize(),
            position: 0,
        }
    }

    fn parse(mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
        let expression = self.parse_comparison(cell)?;
        match self.peek() {
            Token::End => Ok(expression),
            Token::Colon => Err(FormulaCalculationError::UnsupportedRange { cell: cell.clone() }),
            Token::ExternalWorkbook => {
                Err(FormulaCalculationError::UnsupportedExternalWorkbook { cell: cell.clone() })
            }
            token => Err(self.syntax(cell, format!("多余的 token {token:?}"))),
        }
    }

    fn parse_comparison(&mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
        let mut expression = self.parse_concat(cell)?;
        loop {
            let operator = match self.peek() {
                Token::Equal => BinOp::Eq,
                Token::NotEqual => BinOp::Ne,
                Token::Greater => BinOp::Gt,
                Token::Less => BinOp::Lt,
                Token::GreaterEqual => BinOp::Ge,
                Token::LessEqual => BinOp::Le,
                _ => break,
            };
            self.next();
            expression = Expr::Binary {
                left: Box::new(expression),
                operator,
                right: Box::new(self.parse_concat(cell)?),
            };
        }
        Ok(expression)
    }

    // & binds less tightly than arithmetic and more tightly than comparison.
    fn parse_concat(&mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
        let first = self.parse_expression(cell)?;
        if !matches!(self.peek(), Token::Ampersand) {
            return Ok(first);
        }
        let mut args = vec![first];
        while matches!(self.peek(), Token::Ampersand) {
            self.next();
            args.push(self.parse_expression(cell)?);
        }
        Ok(Expr::Function {
            name: "CONCAT".into(),
            args,
        })
    }

    fn parse_expression(&mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
        let mut expression = self.parse_term(cell)?;
        loop {
            let operator = match self.peek() {
                Token::Plus => BinOp::Add,
                Token::Minus => BinOp::Sub,
                _ => break,
            };
            self.next();
            expression = Expr::Binary {
                left: Box::new(expression),
                operator,
                right: Box::new(self.parse_term(cell)?),
            };
        }
        Ok(expression)
    }

    fn parse_term(&mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
        let mut expression = self.parse_factor(cell)?;
        loop {
            let operator = match self.peek() {
                Token::Star => BinOp::Mul,
                Token::Slash => BinOp::Div,
                _ => break,
            };
            self.next();
            expression = Expr::Binary {
                left: Box::new(expression),
                operator,
                right: Box::new(self.parse_factor(cell)?),
            };
        }
        Ok(expression)
    }

    fn parse_factor(&mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
        match self.next() {
            Token::Plus => Ok(Expr::Unary {
                operator: '+',
                value: Box::new(self.parse_factor(cell)?),
            }),
            Token::Minus => Ok(Expr::Unary {
                operator: '-',
                value: Box::new(self.parse_factor(cell)?),
            }),
            Token::InvalidReference => Ok(Expr::InvalidReference),
            Token::Number(value) => Ok(Expr::Number(value)),
            Token::Text(value) => Ok(Expr::Text(value)),
            Token::Reference(reference) => {
                if matches!(self.peek(), Token::Colon) {
                    self.next();
                    // 明细!A1:B2 qualifies both endpoints. Keep an explicit
                    // second qualifier so genuinely mixed sheets still fail.
                    let mut end = self.parse_reference(cell)?;
                    if end.sheet.is_none() {
                        end.sheet.clone_from(&reference.sheet);
                    }
                    return Ok(Expr::Range {
                        start: reference,
                        end,
                    });
                }
                Ok(Expr::Reference(reference))
            }
            Token::LeftParen => {
                let expression = self.parse_comparison(cell)?;
                if !matches!(self.next(), Token::RightParen) {
                    return Err(self.syntax(cell, "缺少右括号"));
                }
                Ok(expression)
            }
            Token::Identifier(function) if matches!(self.peek(), Token::LeftParen) => {
                self.next();
                let mut args = Vec::new();
                if !matches!(self.peek(), Token::RightParen) {
                    loop {
                        args.push(self.parse_comparison(cell)?);
                        match self.next() {
                            Token::Comma => continue,
                            Token::RightParen => break,
                            _ => return Err(self.syntax(cell, "函数参数缺少逗号或右括号")),
                        }
                    }
                } else {
                    self.next();
                }
                Ok(Expr::Function {
                    name: function,
                    args,
                })
            }
            Token::Identifier(identifier) => {
                // 布尔字面量（函数参数与比较两侧均可用）。
                match identifier.to_ascii_uppercase().as_str() {
                    "TRUE" | "FALSE" => Ok(Expr::Function {
                        name: identifier,
                        args: Vec::new(),
                    }),
                    _ => Err(self.syntax(cell, format!("未知标识符 {identifier}"))),
                }
            }
            Token::ExternalWorkbook => {
                Err(FormulaCalculationError::UnsupportedExternalWorkbook { cell: cell.clone() })
            }
            token => Err(self.syntax(cell, format!("意外的 token {token:?}"))),
        }
    }

    fn parse_reference(
        &mut self,
        cell: &CellAddress,
    ) -> Result<Reference, FormulaCalculationError> {
        match self.next() {
            Token::Reference(reference) => Ok(reference),
            token => Err(self.syntax(cell, format!("期望单元格引用，得到 {token:?}"))),
        }
    }

    fn peek(&self) -> &Token {
        self.tokens.get(self.position).unwrap_or(&Token::End)
    }

    fn next(&mut self) -> Token {
        let token = self.peek().clone();
        self.position += 1;
        token
    }

    fn syntax(&self, cell: &CellAddress, message: impl Into<String>) -> FormulaCalculationError {
        FormulaCalculationError::Syntax {
            cell: cell.clone(),
            message: message.into(),
        }
    }
}

struct Lexer {
    chars: Vec<char>,
    position: usize,
}

impl Lexer {
    fn new(source: &str) -> Self {
        Self {
            chars: source.chars().collect(),
            position: 0,
        }
    }

    fn tokenize(mut self) -> Vec<Token> {
        let mut tokens = Vec::new();
        loop {
            let token = self.next_token();
            let done = matches!(token, Token::End);
            tokens.push(token);
            if done {
                return tokens;
            }
        }
    }

    fn next_token(&mut self) -> Token {
        while self.position < self.chars.len() && self.chars[self.position].is_whitespace() {
            self.position += 1;
        }
        let Some(character) = self.chars.get(self.position).copied() else {
            return Token::End;
        };
        match character {
            '#' if self
                .chars
                .get(self.position..self.position + 5)
                .is_some_and(|s| {
                    s.iter()
                        .zip("#REF!".chars())
                        .all(|(c, want)| c.eq_ignore_ascii_case(&want))
                }) =>
            {
                self.position += 5;
                Token::InvalidReference
            }
            '&' => {
                self.position += 1;
                Token::Ampersand
            }
            '+' => {
                self.position += 1;
                Token::Plus
            }
            '-' => {
                self.position += 1;
                Token::Minus
            }
            '*' => {
                self.position += 1;
                Token::Star
            }
            '/' => {
                self.position += 1;
                Token::Slash
            }
            '(' => {
                self.position += 1;
                Token::LeftParen
            }
            ')' => {
                self.position += 1;
                Token::RightParen
            }
            ':' => {
                self.position += 1;
                Token::Colon
            }
            ',' => {
                self.position += 1;
                Token::Comma
            }
            '=' => {
                self.position += 1;
                Token::Equal
            }
            '!' if self.chars.get(self.position + 1) == Some(&'=') => {
                self.position += 2;
                Token::NotEqual
            }
            '>' => {
                self.position += 1;
                if self.chars.get(self.position) == Some(&'=') {
                    self.position += 1;
                    Token::GreaterEqual
                } else {
                    Token::Greater
                }
            }
            '<' => {
                self.position += 1;
                if self.chars.get(self.position) == Some(&'=') {
                    self.position += 1;
                    Token::LessEqual
                } else {
                    Token::Less
                }
            }
            '[' => {
                self.position += 1;
                Token::ExternalWorkbook
            }
            '"' => self.read_text(),
            '\'' => self.read_quoted_sheet_reference(),
            '0'..='9' | '.' => {
                let tail = &self.chars[self.position..];
                let end = tail
                    .iter()
                    .take_while(|&&c| crate::formula::is_sheet_char(c))
                    .count();
                if tail.get(end) == Some(&'!') {
                    self.read_word_or_reference()
                } else {
                    self.read_number()
                }
            }
            '$' => self.read_reference(None),
            c if crate::formula::is_sheet_char(c) => self.read_word_or_reference(),
            _ => {
                self.position += 1;
                Token::Identifier(character.to_string())
            }
        }
    }

    fn read_text(&mut self) -> Token {
        self.position += 1;
        let mut value = String::new();
        while self.position < self.chars.len() {
            let character = self.chars[self.position];
            self.position += 1;
            if character == '"' {
                if self.chars.get(self.position) == Some(&'"') {
                    value.push('"');
                    self.position += 1;
                } else {
                    return Token::Text(value);
                }
            } else {
                value.push(character);
            }
        }
        Token::Identifier("unterminated string".into())
    }

    fn read_quoted_sheet_reference(&mut self) -> Token {
        self.position += 1;
        let mut sheet = String::new();
        while self.position < self.chars.len() {
            let character = self.chars[self.position];
            self.position += 1;
            if character == '\'' {
                if self.chars.get(self.position) == Some(&'\'') {
                    sheet.push('\'');
                    self.position += 1;
                    continue;
                }
                if self.chars.get(self.position) == Some(&'!') {
                    self.position += 1;
                    return self.read_reference(Some(sheet));
                }
                return Token::Identifier("未闭合的工作表引用".into());
            }
            sheet.push(character);
        }
        Token::Identifier("未闭合的工作表引用".into())
    }

    fn read_word_or_reference(&mut self) -> Token {
        let start = self.position;
        while self
            .chars
            .get(self.position)
            .is_some_and(|&c| crate::formula::is_sheet_char(c))
        {
            self.position += 1;
        }
        if self.chars.get(self.position) == Some(&'!') {
            let sheet = self.chars[start..self.position].iter().collect::<String>();
            self.position += 1;
            return self.read_reference(Some(sheet));
        }
        let word = self.chars[start..self.position].iter().collect::<String>();
        if self.chars.get(self.position) == Some(&'$')
            && word.chars().all(|c| c.is_ascii_alphabetic())
        {
            self.position = start;
            return self.read_reference(None);
        }
        if looks_like_reference(&word) && !crate::formula::starts_call(&self.chars, self.position) {
            if let Some(reference) = parse_reference(&word, None) {
                return Token::Reference(reference);
            }
        }
        Token::Identifier(word)
    }

    fn read_reference(&mut self, sheet: Option<String>) -> Token {
        let start = self.position;
        if self.chars.get(self.position) == Some(&'$') {
            self.position += 1;
        }
        while self
            .chars
            .get(self.position)
            .is_some_and(|character| character.is_ascii_alphabetic())
        {
            self.position += 1;
        }
        if self.chars.get(self.position) == Some(&'$') {
            self.position += 1;
        }
        while self
            .chars
            .get(self.position)
            .is_some_and(|character| character.is_ascii_digit())
        {
            self.position += 1;
        }
        let value = self.chars[start..self.position].iter().collect::<String>();
        parse_reference(&value, sheet).map_or_else(
            || Token::Identifier("无效单元格引用".into()),
            Token::Reference,
        )
    }

    fn read_number(&mut self) -> Token {
        let start = self.position;
        // A sign belongs to the numeric literal only immediately after e/E.
        while self
            .chars
            .get(self.position)
            .is_some_and(|c| c.is_ascii_digit() || *c == '.')
        {
            self.position += 1;
        }
        if matches!(self.chars.get(self.position), Some('e' | 'E')) {
            self.position += 1;
            if matches!(self.chars.get(self.position), Some('+' | '-')) {
                self.position += 1;
            }
            while self
                .chars
                .get(self.position)
                .is_some_and(char::is_ascii_digit)
            {
                self.position += 1;
            }
        }
        let text = self.chars[start..self.position].iter().collect::<String>();
        text.parse::<f64>()
            .ok()
            .filter(|value| value.is_finite())
            .map_or_else(
                || Token::Identifier(format!("无效数字 {text}")),
                Token::Number,
            )
    }
}

fn looks_like_reference(value: &str) -> bool {
    let trimmed = value.trim_start_matches('$');
    let letters = trimmed
        .chars()
        .take_while(|character| character.is_ascii_alphabetic())
        .count();
    letters > 0
        && letters <= 4
        && trimmed[letters..]
            .chars()
            .all(|character| character.is_ascii_digit())
        && !trimmed[letters..].is_empty()
}

fn parse_reference(value: &str, sheet: Option<String>) -> Option<Reference> {
    let mut value = value;
    if let Some(stripped) = value.strip_prefix('$') {
        value = stripped;
    }
    let column_end = value
        .chars()
        .take_while(|character| character.is_ascii_alphabetic())
        .count();
    if column_end == 0 || column_end > 4 {
        return None;
    }
    let row_start = if value.as_bytes().get(column_end) == Some(&b'$') {
        column_end + 1
    } else {
        column_end
    };
    let row_text = value.get(row_start..)?;
    if row_text.is_empty() || !row_text.chars().all(|character| character.is_ascii_digit()) {
        return None;
    }
    let row = row_text.parse::<u32>().ok()?.checked_sub(1)?;
    let mut column = 0u32;
    for character in value[..column_end].chars() {
        column = column
            .checked_mul(26)?
            .checked_add((character.to_ascii_uppercase() as u8).checked_sub(b'A')? as u32 + 1)?;
    }
    Some(Reference {
        sheet,
        row,
        column: column.checked_sub(1)?,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{CellModel, SheetModel};

    #[test]
    fn error_projection_keeps_unrelated_values_and_marks_cycles() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![
                    CellModel {
                        row: 0,
                        column: 0,
                        value: Some(1.into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 0,
                        column: 1,
                        formula: Some("=C1".into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 0,
                        column: 2,
                        formula: Some("=B1".into()),
                        ..CellModel::default()
                    },
                ],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let result = calculate_with_errors(&model).unwrap();
        assert_eq!(
            result.value(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 0
            }),
            Some(&CalculatedValue::Number(1.0))
        );
        assert!(matches!(
            result.value(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 1
            }),
            Some(CalculatedValue::Error {
                code: FormulaErrorCode::Cycle,
                ..
            })
        ));
        assert!(matches!(
            result.value(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 2
            }),
            Some(CalculatedValue::Error {
                code: FormulaErrorCode::Cycle,
                ..
            })
        ));
    }

    #[test]
    fn division_by_zero_is_a_typed_error_value() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![CellModel {
                    row: 0,
                    column: 0,
                    formula: Some("=1/0".into()),
                    ..CellModel::default()
                }],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let result = calculate_with_errors(&model).unwrap();
        assert!(matches!(
            result.values.values().next(),
            Some(CalculatedValue::Error {
                code: FormulaErrorCode::DivisionByZero,
                ..
            })
        ));
    }

    fn numeric_model(formulas: &[(u32, u32, &str)]) -> SpreadsheetModel {
        SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: formulas
                    .iter()
                    .map(|(row, column, formula)| CellModel {
                        row: *row,
                        column: *column,
                        formula: Some((*formula).into()),
                        ..CellModel::default()
                    })
                    .collect(),
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        }
    }

    #[test]
    fn sum_avg_min_max_count_evaluate_ranges() {
        // A1 = 10, A2 = 20, A3 = 30 -> aggregates over A1:A3.
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![
                    CellModel {
                        row: 0,
                        column: 0,
                        value: Some(10.into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 1,
                        column: 0,
                        value: Some(20.into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 2,
                        column: 0,
                        value: Some(30.into()),
                        ..CellModel::default()
                    },
                    // A5 holds a formula that aggregates the range.
                    CellModel {
                        row: 4,
                        column: 0,
                        formula: Some("=SUM(A1:A3)".into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 4,
                        column: 1,
                        formula: Some("=AVG(A1:A3)".into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 4,
                        column: 2,
                        formula: Some("=MIN(A1:A3)+MAX(A1:A3)".into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 4,
                        column: 3,
                        formula: Some("=COUNT(A1:A4)".into()),
                        ..CellModel::default()
                    },
                ],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let result = calculate_with_errors(&model).unwrap();
        let sheet: String = "sheet-1".into();
        let value = |column: u32| {
            result
                .value(&CellAddress {
                    sheet_id: sheet.clone(),
                    row: 4,
                    column,
                })
                .cloned()
        };
        assert_eq!(value(0), Some(CalculatedValue::Number(60.0)), "SUM");
        assert_eq!(value(1), Some(CalculatedValue::Number(20.0)), "AVG");
        assert_eq!(value(2), Some(CalculatedValue::Number(40.0)), "MIN+MAX");
        // COUNT(A1:A4) counts 3 numeric cells; A4 is blank so it is skipped.
        assert_eq!(value(3), Some(CalculatedValue::Number(3.0)), "COUNT");
    }

    #[test]
    fn if_with_comparison_returns_the_correct_branch() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![
                    CellModel {
                        row: 0,
                        column: 0,
                        value: Some(42.into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 0,
                        column: 1,
                        formula: Some("=IF(A1>10, \"big\", \"small\")".into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 0,
                        column: 2,
                        formula: Some("=IF(A1<5, 1, 2)".into()),
                        ..CellModel::default()
                    },
                ],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let result = calculate_with_errors(&model).unwrap();
        let sheet: String = "sheet-1".into();
        assert_eq!(
            result.value(&CellAddress {
                sheet_id: sheet.clone(),
                row: 0,
                column: 1
            }),
            Some(&CalculatedValue::Text("big".into()))
        );
        assert_eq!(
            result.value(&CellAddress {
                sheet_id: sheet.clone(),
                row: 0,
                column: 2
            }),
            Some(&CalculatedValue::Number(2.0))
        );
    }

    #[test]
    fn unsupported_function_is_a_typed_error_not_a_crash() {
        let model = numeric_model(&[(0, 0, "=UNKNOWNFN(1,2)")]);
        let result = calculate_with_errors(&model).unwrap();
        assert!(matches!(
            result.values.values().next(),
            Some(CalculatedValue::Error {
                code: FormulaErrorCode::UnsupportedFunction,
                ..
            })
        ));
    }

    #[test]
    fn deleted_reference_is_a_value_error_not_a_syntax_error() {
        assert!(matches!(
            eval_one("=#REF!*2", &[]),
            CalculatedValue::Error {
                code: FormulaErrorCode::InvalidReference,
                ..
            }
        ));
        assert_eq!(
            eval_one("=IFERROR(SUM(#ref!),42)", &[]),
            CalculatedValue::Number(42.0)
        );
        assert_eq!(
            eval_one("=IF(1,7,#REF!)", &[]),
            CalculatedValue::Number(7.0)
        );
        assert_eq!(
            eval_one(r##"="#REF!""##, &[]),
            CalculatedValue::Text("#REF!".into())
        );
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "s".into(),
                name: "数据".into(),
                cells: ["=#REF!", "=IFERROR(A1,42)", "=A1*2"]
                    .iter()
                    .enumerate()
                    .map(|(i, f)| CellModel {
                        column: i as u32,
                        formula: Some(f.to_string()),
                        ..Default::default()
                    })
                    .collect(),
                ..Default::default()
            }],
            ..Default::default()
        };
        let values = calculate_with_errors(&model).unwrap().values;
        let cell = |column| CellAddress {
            sheet_id: "s".into(),
            row: 0,
            column,
        };
        assert_eq!(values[&cell(1)], CalculatedValue::Number(42.0));
        assert!(matches!(
            values[&cell(2)],
            CalculatedValue::Error {
                code: FormulaErrorCode::InvalidReference,
                ..
            }
        ));
    }

    fn eval_one(formula: &str, cells: &[(u32, u32, &str)]) -> CalculatedValue {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: cells
                    .iter()
                    .map(|(row, column, text)| {
                        if let Ok(number) = text.parse::<f64>() {
                            CellModel {
                                row: *row,
                                column: *column,
                                value: Some(number.into()),
                                ..CellModel::default()
                            }
                        } else {
                            CellModel {
                                row: *row,
                                column: *column,
                                value: Some(text.to_string().into()),
                                ..CellModel::default()
                            }
                        }
                    })
                    .collect(),
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let with_formula = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: {
                    let mut all = model.sheets[0].cells.clone();
                    all.push(CellModel {
                        row: 99,
                        column: 99,
                        formula: Some(formula.to_string()),
                        ..CellModel::default()
                    });
                    all
                },
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let result = calculate_with_errors(&with_formula).unwrap();
        result
            .value(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 99,
                column: 99,
            })
            .cloned()
            .expect("公式格必须被求值")
    }

    #[test]
    fn function_names_with_digits_and_mixed_references_are_unambiguous() {
        let cells = [(0, 0, "100")];
        assert_eq!(
            eval_one("=LOG10(A$1)+log10 ($A1)", &cells),
            CalculatedValue::Number(4.0)
        );
        assert_eq!(
            eval_one("=LOG10", &[(9, 8508, "123")]),
            CalculatedValue::Number(123.0)
        );
    }

    #[test]
    fn substitute_counts_non_overlapping_unicode_occurrences() {
        assert_eq!(
            eval_one(r#"=SUBSTITUTE("甲乙甲","甲","丙",2)"#, &[]),
            CalculatedValue::Text("甲乙丙".into())
        );
        assert_eq!(
            eval_one(r#"=SUBSTITUTE("aaa","aa","b",2)"#, &[]),
            CalculatedValue::Text("aaa".into())
        );
        assert_eq!(
            eval_one(r#"=IFERROR(SUBSTITUTE("a","a","b",0),"越界")"#, &[]),
            CalculatedValue::Text("越界".into())
        );
    }

    #[test]
    fn unix_time_includes_fractions_for_both_workbook_date_systems() {
        assert_eq!(
            serial_from_unix_seconds(43200.0, DateSystem::Excel1900),
            25569.5
        );
        assert_eq!(
            serial_from_unix_seconds(43200.0, DateSystem::Excel1904),
            24107.5
        );
    }

    #[test]
    fn math_functions_round_abs_int_mod_power_sqrt_ceiling_floor() {
        assert_eq!(
            eval_one("=ROUND(2.345, 2)", &[]),
            CalculatedValue::Number(2.35)
        );
        assert_eq!(
            eval_one("=ROUNDUP(2.1, 0)", &[]),
            CalculatedValue::Number(3.0)
        );
        assert_eq!(
            eval_one("=ROUNDDOWN(2.9, 0)", &[]),
            CalculatedValue::Number(2.0)
        );
        assert_eq!(eval_one("=ABS(-7)", &[]), CalculatedValue::Number(7.0));
        assert_eq!(eval_one("=INT(2.9)", &[]), CalculatedValue::Number(2.0));
        assert_eq!(eval_one("=INT(-2.1)", &[]), CalculatedValue::Number(-3.0));
        assert_eq!(eval_one("=MOD(7, 3)", &[]), CalculatedValue::Number(1.0));
        assert_eq!(
            eval_one("=POWER(2, 10)", &[]),
            CalculatedValue::Number(1024.0)
        );
        assert_eq!(eval_one("=SQRT(81)", &[]), CalculatedValue::Number(9.0));
        assert_eq!(eval_one("=CEILING(2.1)", &[]), CalculatedValue::Number(3.0));
        assert_eq!(eval_one("=FLOOR(2.9)", &[]), CalculatedValue::Number(2.0));
    }

    #[test]
    fn boolean_literals_and_zero_argument_functions_are_typed() {
        for (formula, expected) in [
            ("=TRUE", true),
            ("=true()", true),
            ("=FALSE", false),
            ("=False()", false),
            ("=ISLOGICAL(FALSE)", true),
            ("=ISERROR(TRUE(1))", true),
        ] {
            assert_eq!(eval_one(formula, &[]), CalculatedValue::Bool(expected));
        }
    }

    #[test]
    fn logic_and_text_functions() {
        assert_eq!(
            eval_one("=AND(TRUE, 1, \"x\")", &[]),
            CalculatedValue::Bool(true)
        );
        assert_eq!(eval_one("=AND(TRUE, 0)", &[]), CalculatedValue::Bool(false));
        assert_eq!(eval_one("=OR(FALSE, 0)", &[]), CalculatedValue::Bool(false));
        assert_eq!(eval_one("=OR(FALSE, 3)", &[]), CalculatedValue::Bool(true));
        assert_eq!(eval_one("=NOT(FALSE)", &[]), CalculatedValue::Bool(true));

        assert_eq!(
            eval_one("=CONCAT(\"a\", 1, \"b\")", &[]),
            CalculatedValue::Text("a1b".into())
        );
        assert_eq!(
            eval_one("=LEFT(\"hello\", 2)", &[]),
            CalculatedValue::Text("he".into())
        );
        assert_eq!(
            eval_one("=RIGHT(\"hello\", 2)", &[]),
            CalculatedValue::Text("lo".into())
        );
        assert_eq!(
            eval_one("=MID(\"hello\", 2, 3)", &[]),
            CalculatedValue::Text("ell".into())
        );
        assert_eq!(
            eval_one("=LEN(\"你好\")", &[]),
            CalculatedValue::Number(2.0)
        );
        assert_eq!(
            eval_one("=UPPER(\"abc\")", &[]),
            CalculatedValue::Text("ABC".into())
        );
        assert_eq!(
            eval_one("=LOWER(\"ABC\")", &[]),
            CalculatedValue::Text("abc".into())
        );
        assert_eq!(
            eval_one("=TRIM(\"  a   b  \")", &[]),
            CalculatedValue::Text("a b".into())
        );
        assert_eq!(
            eval_one("=SUBSTITUTE(\"aaa\", \"a\", \"b\")", &[]),
            CalculatedValue::Text("bbb".into())
        );
        assert_eq!(
            eval_one("=REPLACE(\"abcdef\", 2, 3, \"XY\")", &[]),
            CalculatedValue::Text("aXYef".into())
        );
        assert_eq!(
            eval_one("=FIND(\"b\", \"abcb\")", &[]),
            CalculatedValue::Number(2.0)
        );
    }

    #[test]
    fn statistics_functions_counta_countif_sumif_median() {
        let cells = vec![
            (0u32, 0u32, "10"),
            (1, 0, "20"),
            (2, 0, "30"),
            (3, 0, "text"),
        ];
        assert_eq!(
            eval_one("=COUNTA(A1:A4)", &cells),
            CalculatedValue::Number(4.0)
        );
        assert_eq!(
            eval_one("=COUNTIF(A1:A4, \">=20\")", &cells),
            CalculatedValue::Number(2.0)
        );
        assert_eq!(
            eval_one("=COUNTIF(A1:A4, \"text\")", &cells),
            CalculatedValue::Number(1.0)
        );
        assert_eq!(
            eval_one("=SUMIF(A1:A4, \">10\")", &cells),
            CalculatedValue::Number(50.0)
        );
        assert_eq!(
            eval_one("=MEDIAN(A1:A3)", &cells),
            CalculatedValue::Number(20.0)
        );
        assert_eq!(
            eval_one("=MEDIAN(A1:A2)", &cells),
            CalculatedValue::Number(15.0)
        );
    }

    #[test]
    fn excel_serial_dates_preserve_the_1900_leap_day_boundary() {
        for (serial, date) in [
            (1.0, (1900, 1, 1)),
            (59.0, (1900, 2, 28)),
            (60.0, (1900, 2, 29)),
            (61.0, (1900, 3, 1)),
            (25569.0, (1970, 1, 1)),
            (46267.0, (2026, 9, 2)),
        ] {
            assert_eq!(ymd_from_serial(serial), date);
            assert_eq!(serial_from_ymd(date.0, date.1, date.2), serial);
        }
        assert_eq!(eval_one("=DAY(60)", &[]), CalculatedValue::Number(29.0));
        assert_eq!(eval_one("=MONTH(60)", &[]), CalculatedValue::Number(2.0));
    }

    #[test]
    fn date_functions_use_excel_1900_serial() {
        assert_eq!(
            eval_one("=DATE(1900, 1, 1)", &[]),
            CalculatedValue::Number(1.0)
        );
        assert_eq!(
            eval_one("=YEAR(DATE(2026, 9, 2))", &[]),
            CalculatedValue::Number(2026.0)
        );
        assert_eq!(
            eval_one("=MONTH(DATE(2026, 9, 2))", &[]),
            CalculatedValue::Number(9.0)
        );
        assert_eq!(
            eval_one("=DAY(DATE(2026, 9, 2))", &[]),
            CalculatedValue::Number(2.0)
        );
        match eval_one("=TODAY()", &[]) {
            CalculatedValue::Number(value) => assert!(value > 45_000.0 && value == value.floor()),
            other => panic!("TODAY 应返回数字：{other:?}"),
        }
    }

    #[test]
    fn vlookup_finds_exact_match_by_row() {
        let cells = vec![
            (0u32, 0u32, "apple"),
            (0, 1, "10"),
            (1, 0, "banana"),
            (1, 1, "20"),
            (2, 0, "cherry"),
            (2, 1, "30"),
        ];
        assert_eq!(
            eval_one("=VLOOKUP(\"banana\", A1:B3, 2)", &cells),
            CalculatedValue::Number(20.0)
        );
        assert_eq!(
            eval_one("=VLOOKUP(\"BANANA\", A1:B3, 2)", &cells),
            CalculatedValue::Number(20.0)
        );
        let numeric = vec![(0u32, 0u32, "1"), (0, 1, "one"), (1, 0, "2"), (1, 1, "two")];
        assert_eq!(
            eval_one("=VLOOKUP(2, A1:B2, 2)", &numeric),
            CalculatedValue::Text("two".into())
        );
        assert!(matches!(
            eval_one("=VLOOKUP(\"missing\", A1:B3, 2)", &cells),
            CalculatedValue::Error { .. }
        ));
        assert!(matches!(
            eval_one("=VLOOKUP(\"apple\", A1:B3, 3)", &cells),
            CalculatedValue::Error { .. }
        ));
    }

    #[test]
    fn lookup_text_statistics_and_financial_functions_cover_the_matrix() {
        let cells = vec![
            (0u32, 0u32, "name"),
            (0, 1, "apple"),
            (0, 2, "banana"),
            (1, 0, "value"),
            (1, 1, "10"),
            (1, 2, "20"),
            (2, 0, "-100"),
            (3, 0, "60"),
            (4, 0, "60"),
        ];
        assert_eq!(
            eval_one("=HLOOKUP(\"banana\", A1:C2, 2)", &cells),
            CalculatedValue::Number(20.0)
        );
        assert_eq!(
            eval_one("=MATCH(\"apple\", B1:C1, 0)", &cells),
            CalculatedValue::Number(1.0)
        );
        assert_eq!(
            eval_one("=INDEX(B1:C2, 2, 2)", &cells),
            CalculatedValue::Number(20.0)
        );
        assert_eq!(
            eval_one("=XLOOKUP(\"banana\", B1:C1, B2:C2)", &cells),
            CalculatedValue::Number(20.0)
        );
        assert_eq!(
            eval_one("=SEARCH(\"好\", \"你好吗\")", &[]),
            CalculatedValue::Number(2.0)
        );
        assert_eq!(
            eval_one("=EXACT(\"A\", \"a\")", &[]),
            CalculatedValue::Bool(false)
        );
        assert_eq!(
            eval_one("=TEXTJOIN(\"-\", TRUE, \"a\", \"\", \"b\")", &[]),
            CalculatedValue::Text("a-b".into())
        );
        assert_eq!(
            eval_one("=AVERAGEIF(B2:C2, \">10\")", &cells),
            CalculatedValue::Number(20.0)
        );
        assert_eq!(
            eval_one("=SMALL(B2:C2, 1)", &cells),
            CalculatedValue::Number(10.0)
        );
        assert_eq!(
            eval_one("=LARGE(B2:C2, 1)", &cells),
            CalculatedValue::Number(20.0)
        );
        match eval_one("=IRR(A3:A5)", &cells) {
            CalculatedValue::Number(value) => assert!((value - 0.13066).abs() < 0.001),
            other => panic!("IRR 应返回数字：{other:?}"),
        }
        match eval_one("=PMT(0.01, 12, 1000)", &[]) {
            CalculatedValue::Number(value) => assert!((value + 88.8488).abs() < 0.001),
            other => panic!("PMT 应返回数字：{other:?}"),
        }
    }

    #[test]
    fn function_catalog_date_system_and_error_propagation_are_explicit() {
        let catalog = spreadsheet_function_catalog();
        let names: std::collections::HashSet<_> =
            catalog.iter().map(|function| function.name).collect();
        assert_eq!(names.len(), catalog.len());
        assert!(catalog
            .iter()
            .find(|function| function.name == "NOW")
            .is_some_and(|function| function.volatile));
        assert!(catalog
            .iter()
            .find(|function| function.name == "PMT")
            .is_some_and(|function| function.category == SpreadsheetFunctionCategory::Financial));
        assert_eq!(
            eval_one("=IFERROR(UNKNOWNFN(), 42)", &[]),
            CalculatedValue::Number(42.0)
        );
        assert!(matches!(
            eval_one("=ROUND(1, UNKNOWNFN())", &[]),
            CalculatedValue::Error {
                code: FormulaErrorCode::UnsupportedFunction,
                ..
            }
        ));

        let model = SpreadsheetModel {
            metadata: oo_schema::SpreadsheetMetadata {
                date_system: DateSystem::Excel1904,
                ..Default::default()
            },
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![CellModel {
                    row: 0,
                    column: 0,
                    formula: Some("=DATE(1904,1,1)".into()),
                    ..Default::default()
                }],
                ..Default::default()
            }],
        };
        let result = calculate_with_errors(&model).unwrap();
        assert_eq!(
            result.values.values().next(),
            Some(&CalculatedValue::Number(0.0))
        );
        assert_eq!(
            ymd_from_serial_system(0.0, DateSystem::Excel1904),
            (1904, 1, 1)
        );
    }

    #[test]
    fn adjacent_operators_are_not_consumed_by_number_literals() {
        for (expression, expected) in [
            ("=2+2", 4.0),
            ("=8-3-2", 3.0),
            ("=1+2*3", 7.0),
            ("=2.5-.5", 2.0),
            ("=1e-3+2E+2-1", 199.001),
            ("=SUM(1+2,7-4)", 6.0),
            ("=1--2", 3.0),
            ("=10-A1", 6.0),
        ] {
            assert_eq!(
                eval_one(expression, &[(0, 0, "4")]),
                CalculatedValue::Number(expected),
                "{expression}"
            );
        }
        for invalid in ["=2e+", "=2e--3", "=1.2.3"] {
            assert!(calculate(&numeric_model(&[(0, 0, invalid)])).is_err());
        }
    }

    #[test]
    fn target_evaluation_pulls_only_transitive_inputs() {
        // A1=1 (constant), B1 reads A1, C1 is an unrelated formula far away.
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![
                    CellModel {
                        row: 0,
                        column: 0,
                        value: Some(1.into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 0,
                        column: 1,
                        formula: Some("=A1 + 1".into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 999,
                        column: 999,
                        formula: Some("=1 + 1".into()),
                        ..CellModel::default()
                    },
                ],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let sheet: String = "sheet-1".into();
        let targets = vec![CellAddress {
            sheet_id: sheet.clone(),
            row: 0,
            column: 1,
        }];
        let result = calculate_targets_with_errors(&model, &targets).unwrap();
        // The result is exactly the requested targets; transitive inputs are
        // consumed by the DFS and memoized internally, not surfaced.
        assert_eq!(result.values.len(), 1);
        assert_eq!(
            result.value(&CellAddress {
                sheet_id: sheet.clone(),
                row: 0,
                column: 1
            }),
            Some(&CalculatedValue::Number(2.0))
        );
        // The unrelated formula was never evaluated.
        assert_eq!(
            result.value(&CellAddress {
                sheet_id: sheet.clone(),
                row: 999,
                column: 999
            }),
            None
        );
    }

    #[test]
    fn target_evaluation_reports_cycles_as_error_values() {
        let model = numeric_model(&[(0, 0, "=B1"), (0, 1, "=A1")]);
        let sheet: String = "sheet-1".into();
        let targets = vec![CellAddress {
            sheet_id: sheet.clone(),
            row: 0,
            column: 0,
        }];
        let result = calculate_targets_with_errors(&model, &targets).unwrap();
        assert!(matches!(
            result.value(&CellAddress {
                sheet_id: sheet.clone(),
                row: 0,
                column: 0
            }),
            Some(CalculatedValue::Error {
                code: FormulaErrorCode::Cycle,
                ..
            })
        ));
        // Only the requested root is reported; the cycle partner stays unevaluated.
        assert_eq!(result.values.len(), 1);
    }

    #[test]
    fn extended_tencent_docs_formula_catalog_evaluates_accurately() {
        let cells = vec![
            (0u32, 0u32, "华东"),
            (0, 1, "A"),
            (0, 2, "100"),
            (1, 0, "华东"),
            (1, 1, "B"),
            (1, 2, "200"),
            (2, 0, "华北"),
            (2, 1, "A"),
            (2, 2, "150"),
        ];
        assert_eq!(
            eval_one("=COUNTIFS(A1:A3, \"华东\", B1:B3, \"A\")", &cells),
            CalculatedValue::Number(1.0)
        );
        assert_eq!(
            eval_one("=SUMIFS(C1:C3, A1:A3, \"华东\")", &cells),
            CalculatedValue::Number(300.0)
        );
        assert_eq!(
            eval_one("=AVERAGEIFS(C1:C3, A1:A3, \"华东\")", &cells),
            CalculatedValue::Number(150.0)
        );
        assert_eq!(
            eval_one("=SUMPRODUCT(C1:C3, C1:C3)", &cells),
            CalculatedValue::Number(72500.0)
        );
        assert_eq!(
            eval_one("=RANK(200, C1:C3)", &cells),
            CalculatedValue::Number(1.0)
        );
        assert_eq!(
            eval_one(
                "=IFS(C1>150, \"高\", C1>=100, \"中\", TRUE, \"低\")",
                &cells
            ),
            CalculatedValue::Text("中".into())
        );
        assert_eq!(
            eval_one("=SWITCH(\"B\", \"A\", 1, \"B\", 2, 0)", &cells),
            CalculatedValue::Number(2.0)
        );
        assert_eq!(
            eval_one("=PROPER(\"hello world\")", &cells),
            CalculatedValue::Text("Hello World".into())
        );
        assert_eq!(
            eval_one("=REPT(\"★\", 3)", &cells),
            CalculatedValue::Text("★★★".into())
        );
        assert_eq!(
            eval_one("=DATEDIF(DATE(2026,1,1), DATE(2026,3,15), \"M\")", &cells),
            CalculatedValue::Number(2.0)
        );
        assert_eq!(
            eval_one("=NETWORKDAYS(DATE(2026,12,7), DATE(2026,12,13))", &cells),
            CalculatedValue::Number(5.0)
        );
        assert_eq!(
            eval_one("=MROUND(17, 5)", &cells),
            CalculatedValue::Number(15.0)
        );
        assert_eq!(
            eval_one("=ISNUMBER(C1)", &cells),
            CalculatedValue::Bool(true)
        );
        assert_eq!(eval_one("=ISTEXT(A1)", &cells), CalculatedValue::Bool(true));
        assert_eq!(
            eval_one("=CHOOSE(2, \"一\", \"二\", \"三\")", &cells),
            CalculatedValue::Text("二".into())
        );
        assert_eq!(
            eval_one("=ROWS(A1:C3)*COLUMNS(A1:C3)", &cells),
            CalculatedValue::Number(9.0)
        );
    }
}
