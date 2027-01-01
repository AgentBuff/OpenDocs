//! Pure spreadsheet formula calculation as a derived projection.
//!
//! This module reads a validated [`SpreadsheetModel`] and never writes a calculated value back
//! to a canonical cell. IMPORTRANGE can only use caller-supplied, authorized data.
mod arrays;
mod calendar;
mod display;
mod lookup;
pub(crate) mod spill;
pub(crate) use display::display_number;
pub mod imports;
mod private_row;
mod review;
pub(crate) use private_row::inspect_inputs;
pub use private_row::private_row_formula;
pub use review::{review_formula_inputs, FormulaReview};
mod lists;
mod references;
mod series;
pub(super) use references::LocalArea;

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

/// Clock and dynamic reference functions are volatile. Unknown names
/// remain typed `unsupportedFunction` errors.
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
            name: "SUBTOTAL",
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
            name: "LOOKUP",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "XMATCH",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "NA",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISERR",
            category: C::Info,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "MATCH",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "INDIRECT",
            category: C::Lookup,
            volatile: true,
        },
        SpreadsheetFunctionDescriptor {
            name: "OFFSET",
            category: C::Lookup,
            volatile: true,
        },
        SpreadsheetFunctionDescriptor {
            name: "ADDRESS",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISREF",
            category: C::Info,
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
            name: "WORKDAY",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "NETWORKDAYS.INTL",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "WORKDAY.INTL",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "WEEKNUM",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "ISOWEEKNUM",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "DATEVALUE",
            category: C::DateTime,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TIMEVALUE",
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
            name: "FILTER",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "UNIQUE",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SORT",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SORTBY",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "TRANSPOSE",
            category: C::Lookup,
            volatile: false,
        },
        SpreadsheetFunctionDescriptor {
            name: "SEQUENCE",
            category: C::Math,
            volatile: false,
        },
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
    EmptyArray,
    Spill,
    NotAvailable,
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

    let context = spill::local(model);
    let mut calculator = Calculator::new(model)?;
    calculator.context = context.as_ref();
    for address in materialized_addresses(model).into_iter().chain(
        context
            .iter()
            .flat_map(|ctx| ctx.arrays.slots.keys().cloned()),
    ) {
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
    let context = spill::local(model);
    let mut calculator = Calculator::new(model)?;
    calculator.context = context.as_ref();
    // Keep errors out of the success cache. IFNA/IFERROR must observe
    // the same typed failure regardless of which cell was visited first.
    let mut errors = Vec::new();
    for address in materialized_addresses(model).into_iter().chain(
        context
            .iter()
            .flat_map(|ctx| ctx.arrays.slots.keys().cloned()),
    ) {
        if let Err(error) = calculator.evaluate_cell(&address) {
            errors.push((address, CalculatedValue::from_error(&error)));
        }
    }
    calculator.values.extend(errors);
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
    calculate_targets_using(model, targets, spill::local(model).as_ref())
}

/// Session-only formula results, never serialized into a cell or its attributes.
/// Capture every formula, including offscreen sheets, so scrolling cannot change
/// which values are frozen. Literals continue to come from the live snapshot.
#[derive(Default)]
pub(crate) struct CalculationContext {
    imports: imports::Bindings,
    arrays: spill::Layout,
    formulas: BTreeMap<CellAddress, (String, Result<CalculatedValue, FormulaCalculationError>)>,
}

impl CalculationContext {
    pub(crate) fn capture(
        model: &SpreadsheetModel,
        previous: Option<&Self>,
    ) -> Result<Self, FormulaCalculationError> {
        let mut cache = Self::default();
        if let Some(old) = previous {
            for sheet in &model.sheets {
                for cell in &sheet.cells {
                    let Some(formula) = &cell.formula else {
                        continue;
                    };
                    let at = CellAddress {
                        sheet_id: sheet.id.clone(),
                        row: cell.row,
                        column: cell.column,
                    };
                    if let Some(entry) = old
                        .formulas
                        .get(&at)
                        .filter(|(s, _)| s == formula && !old.arrays.blocked.contains(&at))
                    {
                        cache.formulas.insert(at, entry.clone());
                    }
                }
            }
        }
        cache.prepare_arrays(model, |_, _| true, previous);
        let mut calculator = Calculator::new(model)?;
        calculator.context = Some(&cache);
        let mut results = BTreeMap::new();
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
                results.insert(address, (formula.clone(), value));
            }
        }
        let frozen: Vec<_> = cache
            .arrays
            .slots
            .keys()
            .map(|addr| (addr.clone(), calculator.evaluate_cell(addr)))
            .collect();
        for (addr, result) in frozen {
            if let Some((_, source)) = cache.arrays.slots.get_mut(&addr) {
                *source = spill::Source::Frozen(result);
            }
        }
        cache.formulas = results;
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

/// Share reference lookups and computed dependencies across all predicates
/// in a projection. This calculator is never reused across snapshots.
pub(super) fn predicate_calculator<'a>(
    model: &'a SpreadsheetModel,
    context: Option<&'a CalculationContext>,
) -> Option<Calculator<'a>> {
    let mut calculator = Calculator::new(model).ok()?;
    calculator.context = context;
    Some(calculator)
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
        parse_predicate(address, &self.names.bind(&address.sheet_id, formula))
            .and_then(|expr| self.evaluate_expression(address, &expr))
            .is_ok_and(|value| is_truthy_value(&value))
    }
}

impl FormulaErrorCode {
    pub(crate) fn display_text(&self) -> String {
        match self {
            Self::EmptyArray => "#CALC!".into(),
            Self::Spill => "#SPILL!".into(),
            Self::NotAvailable => "#N/A".into(),
            Self::DivisionByZero => "#DIV/0!".into(),
            Self::InvalidReference | Self::UnknownReference | Self::UnknownSheet => "#REF!".into(),
            Self::UnsupportedFunction => "#NAME?".into(),
            Self::NonFinite => "#NUM!".into(),
            Self::Cycle => "#CYCLE!".into(),
            _ => "#VALUE!".into(),
        }
    }
}

impl CalculatedValue {
    fn from_error(error: &FormulaCalculationError) -> Self {
        let code = match error {
            FormulaCalculationError::EmptyArray { .. } => FormulaErrorCode::EmptyArray,
            FormulaCalculationError::Spill { .. } => FormulaErrorCode::Spill,
            FormulaCalculationError::NotAvailable { .. } => FormulaErrorCode::NotAvailable,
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
    #[error("公式 {cell:?} 没有返回任何记录（#CALC!）")]
    EmptyArray { cell: CellAddress },
    #[error("公式 {cell:?} 无法展开，请检查结果区域是否被占用、合并、受保护或超出范围（#SPILL!）")]
    Spill { cell: CellAddress },
    #[error("公式 {cell:?} 没有可用的匹配结果（#N/A）")]
    NotAvailable { cell: CellAddress },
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
    Values(&'a [CalculatedValue], u32),
    Computed(arrays::Buffer),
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
            MatrixSource::Computed(values) => values.get(row, column),
            MatrixSource::Values(values, stride) => {
                Ok(values[(row * stride + column) as usize].clone())
            }
        }
    }
}

pub(super) struct Calculator<'a> {
    // Sticky across indirect references and IFERROR. A row permutation must be
    // reproducible without a clock or request-local import bindings.
    pub(super) transient_input: std::cell::Cell<bool>,
    pub(super) context: Option<&'a CalculationContext>,
    model: &'a SpreadsheetModel,
    names: crate::names::Names<'a>,
    pub(super) reference_trace: Option<HashMap<CellAddress, Vec<LocalArea>>>,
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
    filtered_rows_cache: HashMap<String, Vec<[u32; 2]>>,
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
            transient_input: std::cell::Cell::new(false),
            model,
            names: crate::names::Names::new(model),
            reference_trace: None,
            sheets,
            sheet_positions: std::cell::RefCell::new(HashMap::new()),
            sorted_sheets: std::cell::RefCell::new(HashMap::new()),
            states: HashMap::new(),
            stack: Vec::new(),
            values: BTreeMap::new(),
            filtered_rows_cache: HashMap::new(),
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
        if let Some(ctx) = self.context {
            if ctx.arrays.blocked.contains(address) {
                return Err(FormulaCalculationError::Spill {
                    cell: address.clone(),
                });
            }
            if let Some((_, source)) = ctx.arrays.slots.get(address) {
                if self.stack.len() >= 128 {
                    return Err(FormulaCalculationError::Cycle {
                        cells: self.stack.clone(),
                    });
                }
                self.states.insert(address.clone(), VisitState::Visiting);
                self.stack.push(address.clone());
                let result = match source {
                    spill::Source::Local(origin) => self.value_at(origin).map(|value| {
                        if value == CalculatedValue::Blank {
                            CalculatedValue::Number(0.)
                        } else {
                            value
                        }
                    }),
                    spill::Source::Frozen(result) => result.clone(),
                };
                self.stack.pop();
                self.states.remove(address);
                if let Ok(value) = &result {
                    self.values.insert(address.clone(), value.clone());
                }
                return result;
            }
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
                Parser::new(&self.names.bind(&address.sheet_id, formula))
                    .parse(address)
                    .and_then(|expression| {
                        let result = self.evaluate_expression(address, &expression)?;
                        // A direct reference displays zero. Keep nested blanks
                        // distinct for ISBLANK, COUNT and other functions.
                        if (matches!(expression, Expr::Reference(_))
                            || expression.dynamic_reference())
                            && result == CalculatedValue::Blank
                        {
                            Ok(CalculatedValue::Number(0.0))
                        } else {
                            Ok(result)
                        }
                    })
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
            Expr::Omitted => Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: "缺少必填参数".into(),
            }),
            Expr::InvalidReference => Err(FormulaCalculationError::InvalidReference {
                cell: current.clone(),
            }),
            Expr::Number(value) => Ok(CalculatedValue::Number(*value)),
            Expr::Text(value) => Ok(CalculatedValue::Text(value.clone())),
            Expr::Reference(reference) => {
                let address = self.resolve_coordinate(current, reference)?;
                self.value_at(&address)
            }
            Expr::Range { .. } => Err(FormulaCalculationError::UnsupportedRange {
                cell: current.clone(),
            }),
            Expr::Span(..) => self.reference_value(current, expression),
            Expr::Function { .. } if expression.dynamic_reference() => {
                self.reference_value(current, expression)
            }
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
                    arrays::predicate_op(current, left, right, *operator)
                }
            },
        }
    }

    /// Aggregations ignoring blanks can discard logical offsets. Functions
    /// that pair ranges or count empty cells must use evaluate_series instead.
    fn evaluate_values(
        &mut self,
        current: &CellAddress,
        expression: &Expr,
    ) -> Result<Vec<CalculatedValue>, FormulaCalculationError> {
        Ok(self
            .evaluate_series(current, expression)?
            .entries
            .into_iter()
            .map(|(_, v)| v)
            .collect())
    }

    fn value_at(
        &mut self,
        address: &CellAddress,
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        if self.context.is_some_and(|ctx| {
            ctx.imports.spills.contains_key(address) || ctx.arrays.slots.contains_key(address)
        }) || self.cell_at(address).is_some()
        {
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
        if matches!(function.as_str(), "TODAY" | "NOW") {
            self.transient_input.set(true);
        }
        match function.as_str() {
            _ if arrays::returns_array(&function, args) => self
                .array_function(current, &function, args)?
                .lookup_value(self, 0),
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
                let mut text = String::new();
                let mut started = false;
                for argument in args.iter().skip(2) {
                    let values = self.evaluate_series(current, argument)?;
                    let mut next = 0;
                    for (i, value) in values.entries {
                        let part = as_text(&value);
                        if ignore_empty && part.is_empty() {
                            continue;
                        }
                        let separators =
                            if ignore_empty { 0 } else { i - next } + u64::from(started);
                        append_separators(current, &mut text, &delimiter, separators)?;
                        text.push_str(&part);
                        next = i + 1;
                        started = true;
                    }
                    if !ignore_empty && values.len > next {
                        append_separators(
                            current,
                            &mut text,
                            &delimiter,
                            values.len - next - u64::from(!started),
                        )?;
                        started = true;
                    }
                }
                Ok(CalculatedValue::Text(text))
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
                let values = self.evaluate_series(current, first_arg(args)?)?;
                let criteria = self.evaluate_expression(current, second_arg(args)?)?;
                Ok(CalculatedValue::Number(
                    values.count(|v| matches_criteria(v, &criteria)) as f64,
                ))
            }
            "SUMIF" | "AVERAGEIF" => {
                let criteria_range = self.evaluate_series(current, first_arg(args)?)?;
                let criteria = self.evaluate_expression(current, second_arg(args)?)?;
                let separate = args
                    .get(2)
                    .map(|expr| self.evaluate_series(current, expr))
                    .transpose()?;
                let target = separate.as_ref().unwrap_or(&criteria_range);
                let mut total = 0.0;
                let mut count = 0u64;
                for (i, value) in &target.entries {
                    if criteria_range
                        .get(*i)
                        .is_some_and(|v| matches_criteria(v, &criteria))
                    {
                        if let Some(n) = as_number(value) {
                            count += 1;
                            total += n;
                        }
                    }
                }
                if function == "AVERAGEIF" {
                    if count == 0 {
                        return Err(FormulaCalculationError::DivisionByZero {
                            cell: current.clone(),
                        });
                    }
                    total /= count as f64;
                }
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
            "DATE" | "YEAR" | "MONTH" | "DAY" | "DAYS" | "WEEKDAY" | "WEEKNUM" | "ISOWEEKNUM"
            | "NETWORKDAYS" | "NETWORKDAYS.INTL" | "WORKDAY" | "WORKDAY.INTL" | "DATEVALUE"
            | "TIMEVALUE" => self.calendar_function(current, &function, args),
            "VLOOKUP" | "HLOOKUP" | "MATCH" | "XMATCH" | "XLOOKUP" | "LOOKUP" => {
                self.lookup_function(current, &function, args)
            }
            "INDEX" => self.index_range(current, args),
            // ---- 财务 ----
            "PV" | "FV" | "PMT" => self.evaluate_financial_annuity(current, &function, args),
            "NPV" => {
                let rate = self.single_number(current, args, 0)?;
                let mut result = 0.0;
                let mut offset = 0u64;
                for argument in args.iter().skip(1) {
                    let series = self.evaluate_series(current, argument)?;
                    for (i, value) in series.entries {
                        if let Some(n) = as_number(&value) {
                            result += n / (1.0 + rate).powf((offset + i + 1) as f64);
                        }
                    }
                    offset += series.len;
                }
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
            "SUBTOTAL" => self.evaluate_subtotal(current, args),
            "IF" => {
                if !(2..=3).contains(&args.len()) {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: "IF 需要两个或三个参数".into(),
                    });
                }
                let condition = self.evaluate_expression(current, &args[0])?;
                let truthy = is_truthy(current, condition)?;
                match args.get(if truthy { 1 } else { 2 }) {
                    Some(branch) => self.evaluate_expression(current, branch),
                    None => Ok(CalculatedValue::Bool(false)),
                }
            }
            "IFERROR" => match self.evaluate_expression(current, first_arg(args)?) {
                Ok(value) => Ok(value),
                Err(_) => self.evaluate_expression(current, second_arg(args)?),
            },
            "IFNA" => match self.evaluate_expression(current, first_arg(args)?) {
                Err(FormulaCalculationError::NotAvailable { .. })
                | Ok(CalculatedValue::Error {
                    code: FormulaErrorCode::NotAvailable,
                    ..
                }) => self.evaluate_expression(current, second_arg(args)?),
                other => other,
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
                Err(FormulaCalculationError::NotAvailable {
                    cell: current.clone(),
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
                Err(FormulaCalculationError::NotAvailable {
                    cell: current.clone(),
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
                    let vals = self.evaluate_series(current, &chunk[0])?;
                    let crit = self.evaluate_expression(current, &chunk[1])?;
                    pairs.push((vals, crit));
                }
                Ok(CalculatedValue::Number(
                    series::Series::count_matching(&pairs) as f64,
                ))
            }
            "SUMIFS" | "AVERAGEIFS" => {
                if args.len() < 3 || !(args.len() - 1).is_multiple_of(2) {
                    return Err(FormulaCalculationError::Syntax {
                        cell: current.clone(),
                        message: format!("{function} 参数数量无效"),
                    });
                }
                let target_vals = self.evaluate_series(current, &args[0])?;
                let mut pairs = Vec::new();
                for chunk in args[1..].chunks(2) {
                    let vals = self.evaluate_series(current, &chunk[0])?;
                    let crit = self.evaluate_expression(current, &chunk[1])?;
                    pairs.push((vals, crit));
                }
                let mut sum = 0.0;
                let mut count = 0usize;
                for (idx, value) in target_vals.entries {
                    if pairs.iter().all(|(vals, crit)| {
                        vals.get(idx).is_some_and(|v| matches_criteria(v, crit))
                    }) {
                        if let Some(n) = as_number(&value) {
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
                let values = self.evaluate_series(current, first_arg(args)?)?;
                let blanks = values.count(|v| {
                    matches!(v, CalculatedValue::Blank)
                        || matches!(v, CalculatedValue::Text(s) if s.is_empty())
                });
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
                    arrays.push(self.evaluate_series(current, arg)?);
                }
                let mut total = 0.0;
                for &(idx, _) in &arrays[0].entries {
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
                if let Some(display) = display_number(num, &fmt, self.model.metadata.date_system) {
                    return Ok(CalculatedValue::Text(display));
                }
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
                let start = self.calendar_day(current, args, 0)? as f64;
                let months = self.single_number(current, args, 1)?.trunc() as i64;
                if !(-120_000..=120_000).contains(&months) {
                    return Err(FormulaCalculationError::TypeMismatch {
                        cell: current.clone(),
                        operation: "月份偏移超出范围".into(),
                    });
                }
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
                let start = self.calendar_day(current, args, 0)? as f64;
                let end = self.calendar_day(current, args, 1)? as f64;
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
            "NA" if args.is_empty() => Err(FormulaCalculationError::NotAvailable {
                cell: current.clone(),
            }),
            "ISERROR" | "ISNA" | "ISERR" => {
                let matches = match self.evaluate_expression(current, first_arg(args)?) {
                    Err(FormulaCalculationError::NotAvailable { .. })
                    | Ok(CalculatedValue::Error {
                        code: FormulaErrorCode::NotAvailable,
                        ..
                    }) => function != "ISERR",
                    Err(_) | Ok(CalculatedValue::Error { .. }) => function != "ISNA",
                    _ => false,
                };
                Ok(CalculatedValue::Bool(matches))
            }
            "ADDRESS" => self.address_text(current, args),
            "ISREF" => Ok(CalculatedValue::Bool(
                args.len() == 1 && self.local_area(current, &args[0]).is_ok(),
            )),
            "ROW" | "COLUMN" if args.first().is_some_and(Expr::dynamic_reference) => {
                let area = self.local_area(current, &args[0])?;
                let axis = if function == "ROW" {
                    area.origin.row
                } else {
                    area.origin.column
                };
                Ok(CalculatedValue::Number(f64::from(axis + 1)))
            }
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
        &mut self,
        current: &CellAddress,
        expr: &Expr,
    ) -> Result<Matrix<'a>, FormulaCalculationError> {
        if let Expr::Function { name, args } = expr {
            if name.eq_ignore_ascii_case("IMPORTRANGE") {
                return self.import_matrix(current, args);
            }
            if arrays::returns_array(name, args) {
                return self.array_function(current, name, args);
            }
            if name.eq_ignore_ascii_case("XLOOKUP") {
                return self.xlookup_selection(current, args)?.ok_or_else(|| {
                    FormulaCalculationError::NotAvailable {
                        cell: current.clone(),
                    }
                });
            }
        }
        let area = self.local_area(current, expr)?;
        Ok(Matrix {
            width: area.width,
            height: area.height,
            source: MatrixSource::Local(area.origin),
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
            Some(Expr::Omitted) => Ok(default),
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

    pub(super) fn filtered_rows_for_sheet(&mut self, sheet_id: &str) -> Vec<[u32; 2]> {
        if let Some(cached) = self.filtered_rows_cache.get(sheet_id) {
            return cached.clone();
        }
        let Some(sheet) = self.model.sheets.iter().find(|s| s.id == sheet_id) else {
            return Vec::new();
        };
        let Some(filter) = sheet
            .metadata
            .auto_filter
            .as_ref()
            .filter(|f| !f.columns.is_empty())
        else {
            self.filtered_rows_cache
                .insert(sheet_id.to_owned(), Vec::new());
            return Vec::new();
        };
        // A conditional formatting expression may itself contain SUBTOTAL.
        // While the filter is being constructed, break visibility cycles by
        // reading its inputs before exclusion, then replace this guard below.
        self.filtered_rows_cache
            .insert(sheet_id.to_owned(), Vec::new());
        let columns: std::collections::HashSet<u32> =
            filter.columns.iter().map(|c| c.column).collect();
        let mut cells = Vec::new();
        let mut styles = Vec::new();
        for cell in sheet.cells.iter().filter(|c| {
            (filter.range.start_row..=filter.range.end_row).contains(&c.row)
                && columns.contains(&c.column)
        }) {
            let value = if cell.formula.is_some() {
                let addr = CellAddress {
                    sheet_id: sheet_id.to_owned(),
                    row: cell.row,
                    column: cell.column,
                };
                if matches!(self.states.get(&addr), Some(VisitState::Visiting)) {
                    Value::Null
                } else {
                    match self.evaluate_cell(&addr) {
                        Ok(CalculatedValue::Number(n)) => serde_json::json!(n),
                        Ok(CalculatedValue::Text(s)) => serde_json::json!(s),
                        Ok(CalculatedValue::Bool(b)) => serde_json::json!(b),
                        _ => Value::Null,
                    }
                }
            } else {
                cell.value.clone().unwrap_or(Value::Null)
            };
            cells.push((cell.row, cell.column, value));
            if let Some(style) = &cell.style {
                let fill_color = style.fill.as_ref().and_then(|f| f.background.clone());
                let font_color = style.font.as_ref().and_then(|f| f.color.clone());
                if fill_color.is_some() || font_color.is_some() {
                    styles.push((
                        cell.row,
                        cell.column,
                        crate::projection::FilterCellStyle {
                            icon: None,
                            fill_color,
                            font_color,
                        },
                    ));
                }
            }
        }
        // A filter may target a spill follower without a stored cell. Its
        // projected value also supersedes an empty styled placeholder.
        if let Some(ctx) = self.context {
            for addr in ctx.derived_cells().filter(|a| {
                a.sheet_id == sheet_id
                    && (filter.range.start_row..=filter.range.end_row).contains(&a.row)
                    && columns.contains(&a.column)
            }) {
                if !matches!(self.states.get(addr), Some(VisitState::Visiting)) {
                    if let Ok(value) = self.evaluate_cell(addr) {
                        cells.push((
                            addr.row,
                            addr.column,
                            crate::export::static_value(value).unwrap_or_default(),
                        ));
                    }
                }
            }
        }
        let mut colors = crate::projection::ColorMap::new();
        for c in filter
            .columns
            .iter()
            .filter(|c| crate::projection::color_filter(c))
        {
            colors.extend(crate::projection::column_colors(
                self.model,
                sheet_id,
                self,
                c.column,
                filter.range.start_row,
                filter.range.end_row + 1,
                None,
            ));
        }
        crate::projection::merge_colors(&mut styles, colors);
        let intervals = crate::projection::filtered_intervals_with_styles(filter, cells, styles);
        self.filtered_rows_cache
            .insert(sheet_id.to_owned(), intervals.clone());
        intervals
    }

    fn subtotal_row_ignored(&mut self, sheet_id: &str, row: u32, ignore_hidden: bool) -> bool {
        if !self.filtered_rows_cache.contains_key(sheet_id) {
            self.filtered_rows_for_sheet(sheet_id);
        }
        if let Some(filtered) = self.filtered_rows_cache.get(sheet_id) {
            let i = filtered.partition_point(|&[_, end]| end <= row);
            if filtered.get(i).is_some_and(|&[start, _]| start <= row) {
                return true;
            }
        }
        if ignore_hidden {
            if let Some(sheet) = self.model.sheets.iter().find(|s| s.id == sheet_id) {
                if sheet
                    .metadata
                    .row_layout
                    .iter()
                    .any(|entry| entry.row == row && entry.hidden)
                {
                    return true;
                }
                if sheet
                    .metadata
                    .row_groups
                    .iter()
                    .any(|group| group.collapsed && (group.start..=group.end).contains(&row))
                {
                    return true;
                }
            }
        }
        false
    }

    fn cell_has_nested_subtotal(&self, address: &CellAddress) -> bool {
        let Some(formula) = self.cell_at(address).and_then(|c| c.formula.as_deref()) else {
            return false;
        };
        Parser::new(&self.names.bind(&address.sheet_id, formula))
            .parse(address)
            .is_ok_and(|expr| expr_contains_subtotal(&expr))
    }

    fn evaluate_subtotal(
        &mut self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        if args.len() < 2 {
            return Err(FormulaCalculationError::Syntax {
                cell: current.clone(),
                message: "SUBTOTAL 需要至少两个参数（函数编号和引用区域）".into(),
            });
        }
        let raw_code = self.single_number(current, args, 0)?;
        if !raw_code.is_finite() || raw_code.fract() != 0.0 {
            return Err(FormulaCalculationError::TypeMismatch {
                cell: current.clone(),
                operation: "SUBTOTAL 函数编号必须是 1-11 或 101-111".into(),
            });
        }
        let code = raw_code as i64;
        let (ignore_hidden, op) = match code {
            1..=11 => (false, code),
            101..=111 => (true, code - 100),
            _ => {
                return Err(FormulaCalculationError::TypeMismatch {
                    cell: current.clone(),
                    operation: "SUBTOTAL 函数编号必须是 1-11 或 101-111".into(),
                });
            }
        };

        let mut values = Vec::new();
        for arg in args.iter().skip(1) {
            match arg {
                _ if matches!(arg, Expr::Range { .. }) || arg.dynamic_reference() => {
                    let matrix = self.matrix(current, arg)?;
                    let MatrixSource::Local(origin) = matrix.source else {
                        unreachable!()
                    };
                    let width = u64::from(matrix.width);
                    let positions = self.populated_offsets(&origin, matrix.width, matrix.height);
                    for i in positions {
                        let row = origin.row + (i / width) as u32;
                        let column = origin.column + (i % width) as u32;
                        if self.subtotal_row_ignored(&origin.sheet_id, row, ignore_hidden) {
                            continue;
                        }
                        let addr = CellAddress {
                            sheet_id: origin.sheet_id.clone(),
                            row,
                            column,
                        };
                        if self.cell_has_nested_subtotal(&addr) {
                            continue;
                        }
                        let value = self.value_at(&addr)?;
                        if value != CalculatedValue::Blank {
                            values.push(value);
                        }
                    }
                }
                Expr::Reference(reference) => {
                    let addr = self.resolve_coordinate(current, reference)?;
                    if self.subtotal_row_ignored(&addr.sheet_id, addr.row, ignore_hidden)
                        || self.cell_has_nested_subtotal(&addr)
                    {
                        continue;
                    }
                    let value = self.value_at(&addr)?;
                    if value != CalculatedValue::Blank {
                        values.push(value);
                    }
                }
                _ => {
                    let value = self.evaluate_expression(current, arg)?;
                    if value != CalculatedValue::Blank {
                        values.push(value);
                    }
                }
            }
        }

        let nums: Vec<f64> = values.iter().cloned().filter_map(range_number).collect();
        match op {
            // 1 / 101: AVERAGE
            1 => {
                if nums.is_empty() {
                    Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    })
                } else {
                    finite_number(current, nums.iter().sum::<f64>() / nums.len() as f64)
                }
            }
            // 2 / 102: COUNT
            2 => Ok(CalculatedValue::Number(nums.len() as f64)),
            // 3 / 103: COUNTA
            3 => Ok(CalculatedValue::Number(
                values
                    .iter()
                    .filter(|v| !matches!(v, CalculatedValue::Blank))
                    .count() as f64,
            )),
            // 4 / 104: MAX
            4 => Ok(CalculatedValue::Number(
                nums.into_iter().max_by(f64::total_cmp).unwrap_or(0.0),
            )),
            // 5 / 105: MIN
            5 => Ok(CalculatedValue::Number(
                nums.into_iter().min_by(f64::total_cmp).unwrap_or(0.0),
            )),
            // 6 / 106: PRODUCT
            6 => {
                if nums.is_empty() {
                    Ok(CalculatedValue::Number(0.0))
                } else {
                    finite_number(current, nums.iter().product())
                }
            }
            // 7 / 107: STDEV (sample)
            7 => {
                if nums.len() < 2 {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                let mean = nums.iter().sum::<f64>() / nums.len() as f64;
                let variance =
                    nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>() / (nums.len() - 1) as f64;
                finite_number(current, variance.sqrt())
            }
            // 8 / 108: STDEVP (population)
            8 => {
                if nums.is_empty() {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                let mean = nums.iter().sum::<f64>() / nums.len() as f64;
                let variance =
                    nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>() / nums.len() as f64;
                finite_number(current, variance.sqrt())
            }
            // 9 / 109: SUM
            9 => finite_number(current, nums.iter().sum()),
            // 10 / 110: VAR (sample)
            10 => {
                if nums.len() < 2 {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                let mean = nums.iter().sum::<f64>() / nums.len() as f64;
                let variance =
                    nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>() / (nums.len() - 1) as f64;
                finite_number(current, variance)
            }
            // 11 / 111: VARP (population)
            11 => {
                if nums.is_empty() {
                    return Err(FormulaCalculationError::DivisionByZero {
                        cell: current.clone(),
                    });
                }
                let mean = nums.iter().sum::<f64>() / nums.len() as f64;
                let variance =
                    nums.iter().map(|v| (v - mean).powi(2)).sum::<f64>() / nums.len() as f64;
                finite_number(current, variance)
            }
            _ => unreachable!(),
        }
    }

    /// Resolves a reference to coordinates without requiring the cell to exist,
    /// which is required for range endpoints that may be empty.
    fn resolve_coordinate(
        &self,
        current: &CellAddress,
        reference: &Reference,
    ) -> Result<CellAddress, FormulaCalculationError> {
        if reference.row >= super::MAX_SHEET_ROWS || reference.column >= super::MAX_SHEET_COLUMNS {
            return Err(FormulaCalculationError::InvalidReference {
                cell: current.clone(),
            });
        }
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
        let address = self.resolve_coordinate(current, reference)?;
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

fn append_separators(
    current: &CellAddress,
    text: &mut String,
    delimiter: &str,
    count: u64,
) -> Result<(), FormulaCalculationError> {
    if delimiter.is_empty() || count == 0 {
        return Ok(());
    }
    if count
        .saturating_mul(delimiter.len() as u64)
        .saturating_add(text.len() as u64)
        > 1_048_576
    {
        return Err(FormulaCalculationError::TypeMismatch {
            cell: current.clone(),
            operation: "TEXTJOIN 结果过长".into(),
        });
    }
    text.push_str(&delimiter.repeat(count as usize));
    Ok(())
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
    if matches!(operator, "=" | "<>") {
        if let Some(hit) = lookup::wildcard_criterion(operand, value) {
            return hit == (operator == "=");
        }
    }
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
        CalculatedValue::Blank => Ok(0.0),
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
    Omitted,
    Span(Box<Expr>, Box<Expr>),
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
    Spill,
    NotAvailable,
    AxisRange(Reference, Reference),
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
        let left = self.parse_atom(cell)?;
        if !matches!(self.peek(), Token::Colon) {
            return Ok(left);
        }
        self.next();
        let right = self.parse_atom(cell)?;
        match (left, right) {
            (Expr::Reference(start), Expr::Reference(mut end)) => {
                // A qualifier on the first address applies to both endpoints.
                if end.sheet.is_none() {
                    end.sheet.clone_from(&start.sheet);
                }
                Ok(Expr::Range { start, end })
            }
            (start, end) if start.reference_endpoint() && end.reference_endpoint() => {
                Ok(Expr::Span(Box::new(start), Box::new(end)))
            }
            _ => Err(FormulaCalculationError::UnsupportedRange { cell: cell.clone() }),
        }
    }

    fn parse_atom(&mut self, cell: &CellAddress) -> Result<Expr, FormulaCalculationError> {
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
            Token::NotAvailable => Ok(Expr::Function {
                name: "NA".into(),
                args: vec![],
            }),
            Token::Number(value) => Ok(Expr::Number(value)),
            Token::Text(value) => Ok(Expr::Text(value)),
            Token::AxisRange(start, end) => Ok(Expr::Range { start, end }),
            Token::Reference(reference) if matches!(self.peek(), Token::Spill) => {
                self.next();
                Ok(Expr::Function {
                    name: "ANCHORARRAY".into(),
                    args: vec![Expr::Reference(reference)],
                })
            }
            Token::Reference(reference) => Ok(Expr::Reference(reference)),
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
                        if matches!(self.peek(), Token::Comma | Token::RightParen)
                            && matches!(
                                function.to_ascii_uppercase().as_str(),
                                "ADDRESS"
                                    | "OFFSET"
                                    | "INDIRECT"
                                    | "WEEKNUM"
                                    | "WEEKDAY"
                                    | "WORKDAY"
                                    | "WORKDAY.INTL"
                                    | "NETWORKDAYS"
                                    | "NETWORKDAYS.INTL"
                                    | "XLOOKUP"
                                    | "XMATCH"
                                    | "VLOOKUP"
                                    | "HLOOKUP"
                                    | "MATCH"
                                    | "FILTER"
                                    | "SORT"
                                    | "SORTBY"
                                    | "SEQUENCE"
                                    | "UNIQUE"
                            )
                        {
                            args.push(Expr::Omitted);
                        } else {
                            args.push(self.parse_comparison(cell)?);
                        }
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
        if character == '\'' || character == '$' || crate::formula::is_sheet_char(character) {
            let (sheet, at) = crate::formula::parse_sheet_prefix(&self.chars, self.position);
            if let Some((area, stop)) = crate::formula::parse_axis(&self.chars, at) {
                let ((row, column), (last_row, last_column)) = area.corners();
                self.position = stop;
                return Token::AxisRange(
                    Reference {
                        sheet: sheet.clone(),
                        row,
                        column,
                    },
                    Reference {
                        sheet,
                        row: last_row,
                        column: last_column,
                    },
                );
            }
        }
        match character {
            '#' if self
                .chars
                .get(self.position..self.position + 4)
                .is_some_and(|s| {
                    s.iter()
                        .zip("#N/A".chars())
                        .all(|(c, want)| c.eq_ignore_ascii_case(&want))
                }) =>
            {
                self.position += 4;
                Token::NotAvailable
            }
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
            '#' => {
                self.position += 1;
                Token::Spill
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
            '<' if self.chars.get(self.position + 1) == Some(&'>') => {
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
        if self.chars.get(self.position) == Some(&'!')
            && self.chars.get(self.position + 1) != Some(&'=')
        {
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

fn expr_contains_subtotal(expr: &Expr) -> bool {
    match expr {
        Expr::Function { name, args } => {
            name.eq_ignore_ascii_case("SUBTOTAL") || args.iter().any(expr_contains_subtotal)
        }
        Expr::Unary { value, .. } => expr_contains_subtotal(value),
        Expr::Span(left, right) | Expr::Binary { left, right, .. } => {
            expr_contains_subtotal(left) || expr_contains_subtotal(right)
        }
        _ => false,
    }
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
    fn sparse_references_preserve_blank_semantics_and_reject_invalid_coordinates() {
        use CalculatedValue::{Bool, Number};
        assert_eq!(eval_one("=B3", &[]), Number(0.0));
        assert_eq!(eval_one("=B3+4", &[]), Number(4.0));
        assert_eq!(
            eval_one("=SUM('Sheet 1'!$B$1:$B$2)+A1", &[(0, 1, "8"), (1, 1, "9")]),
            Number(17.0)
        );
        assert_eq!(eval_one("=ISBLANK(B3)", &[]), Bool(true));
        assert_eq!(eval_one("=COUNT(B3)", &[]), Number(0.0));
        assert_eq!(eval_one("=IFERROR(1/B3,42)", &[]), Number(42.0));
        assert_eq!(eval_one("=IFERROR('Missing'!A1,42)", &[]), Number(42.0));
        for formula in ["=XFE1", "=A1048577", "=SUM(A1:A1048577)"] {
            assert!(matches!(
                eval_one(formula, &[]),
                CalculatedValue::Error {
                    code: FormulaErrorCode::InvalidReference,
                    ..
                }
            ));
        }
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

    #[test]
    fn if_without_a_false_branch_is_lazy_and_defaults_to_false() {
        assert_eq!(
            eval_one("=IF(1=1,AVERAGE(A1))", &[(0, 0, "7")]),
            CalculatedValue::Number(7.0)
        );
        assert_eq!(
            eval_one("=IF(FALSE,1/0)", &[]),
            CalculatedValue::Bool(false)
        );
        assert_eq!(eval_one("=IF(0,1/0,9)", &[]), CalculatedValue::Number(9.0));
    }

    #[test]
    fn whole_axes_keep_sparse_positions_across_aggregates_lookups_and_sheets() {
        let data = [
            (0, 0, "North"),
            (0, 1, "7"),
            (20, 1, "8"),
            (1_048_575, 0, "South"),
            (1_048_575, 1, "13"),
            (1_048_575, 2, "3"),
            (1, 16383, "10"),
        ];
        for (text, expected) in [
            ("=SUM(B:B)", 28.),
            ("=SUM($C:$B)", 31.),
            ("=SUM('Sheet 1'!$1:$2)", 17.),
            ("=SUM(1048576:1048576)", 16.),
            ("=ROWS(A:B)", 1048576.),
            ("=COLUMNS(1:1)", 16384.),
            ("=COUNTA(A:A)", 2.),
            ("=COUNTBLANK(A:A)", 1048574.),
            ("=COUNTIF(A:A,\"\")", 1048574.),
            ("=COUNTIFS(A:A,\"\",B:B,\"\")", 1048573.),
            ("=SUMIF(A:A,\"South\",B:B)", 13.),
            ("=SUMIF(A:A,\"\",B:B)", 8.),
            ("=AVERAGEIF(A:A,\"<>\",B:B)", 10.),
            ("=SUMIFS(B:B,C:C,3,A:A,\"South\")", 13.),
            ("=SUMPRODUCT(B:B,C:C)", 39.),
            ("=MATCH(\"South\",A:A,0)", 1048576.),
            ("=XLOOKUP(\"South\",A:A,B:B)", 13.),
            ("=VLOOKUP(\"South\",A:B,2,FALSE)", 13.),
            ("=INDEX(B:B,1048576)", 13.),
            ("=INDEX(2:2,1,16384)", 10.),
        ] {
            assert_eq!(
                eval_one(text, &data),
                CalculatedValue::Number(expected),
                "{text}"
            );
        }
        assert_eq!(
            eval_one("=TEXTJOIN(\",\",TRUE,A:A)", &data),
            CalculatedValue::Text("North,South".into())
        );
        assert_eq!(
            eval_one("=TEXTJOIN(\",\",FALSE,A1:B2)", &data),
            CalculatedValue::Text("North,7,,".into())
        );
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
    fn dynamic_references_support_lookup_series_and_relative_coordinates() {
        let inputs = [
            (0, 0, "1"),
            (0, 1, "10"),
            (1, 0, "2"),
            (1, 1, "20"),
            (2, 0, "3"),
            (2, 1, "30"),
            (0, 2, "B2"),
        ];
        for (formula, expected) in [
            ("=INDIRECT(C1)", 20.),
            (r#"=INDIRECT("B"&A3)"#, 30.),
            (r#"=SUM(INDIRECT("'Sheet 1'!$B$1:$B$3"))"#, 60.),
            (r#"=SUM(INDIRECT("B:B"))"#, 60.),
            (r#"=INDIRECT("R[-98]C[-98]", FALSE)"#, 20.),
            (r#"=SUM(INDIRECT("R1C2:R3C2", 0))"#, 60.),
            (r#"=SUM(INDIRECT("C2:C2", 0))"#, 60.),
            (r#"=INDIRECT(ADDRESS(2,2,,,"Sheet 1"))"#, 20.),
            ("=OFFSET(A3,-1,1)", 20.),
            ("=SUM(OFFSET(A1:B2,1,0))", 55.),
            ("=SUM(A1:OFFSET(A1,2,0))", 6.),
            (r#"=SUM(INDIRECT("B1"):B3)"#, 60.),
            ("=SUM(A1:INDEX(A:A,COUNT(A:A)))", 6.),
            ("=SUM(OFFSET(A3,-1,0):OFFSET(B3,-2,0))", 33.),
            ("=SUM(OFFSET(B1,0,0,COUNTA(A:A),1))", 60.),
            ("=SUBTOTAL(9,OFFSET(A1,0,0,,2))", 11.),
            (r#"=SUMIF(INDIRECT("A1:A3"),">1",OFFSET(A1,0,1,3,1))"#, 50.),
            (r#"=INDEX(INDIRECT("B1:B3"),2)"#, 20.),
            (r#"=VLOOKUP(2,OFFSET(INDIRECT("A1"),0,0,3,2),2,FALSE)"#, 20.),
            (r#"=COLUMN(INDIRECT(C1))+ROW(OFFSET(B1,2,0))"#, 5.),
            ("=ROWS(OFFSET(A1,0,0,3,2))+COLUMNS(OFFSET(A1,0,0,3,2))", 5.),
            (r#"=INDIRECT("D4")"#, 0.),
        ] {
            assert_eq!(
                eval_one(formula, &inputs),
                CalculatedValue::Number(expected),
                "{formula}"
            );
        }
        assert_eq!(
            eval_one(r#"=ISBLANK(INDIRECT("D4"))"#, &inputs),
            CalculatedValue::Bool(true)
        );
    }

    #[test]
    fn address_modes_and_invalid_references_are_explicit() {
        for (formula, expected) in [
            ("=ADDRESS(77,300)", "$KN$77"),
            ("=ADDRESS(2,3,2)", "C$2"),
            ("=ADDRESS(2,3,3)", "$C2"),
            ("=ADDRESS(2,3,4)", "C2"),
            ("=ADDRESS(2,3,2,FALSE)", "R2C[3]"),
            (r#"=ADDRESS(2,3,,,"O'Brien")"#, "'O''Brien'!$C$2"),
            ("=ADDRESS(1048576,16384)", "$XFD$1048576"),
        ] {
            assert_eq!(
                eval_one(formula, &[]),
                CalculatedValue::Text(expected.into()),
                "{formula}"
            );
        }
        for formula in [
            r#"INDIRECT("=A1")"#,
            r#"INDIRECT("B1+1")"#,
            r#"INDIRECT("SUM(B1)")"#,
            r#"INDIRECT("[Other.xlsx]Data!A1")"#,
            r#"INDIRECT("XFE1")"#,
            r#"INDIRECT("Missing!A1")"#,
            r#"INDIRECT("R[-100]C",FALSE)"#,
            "OFFSET(A1,-1,0)",
            "OFFSET(A1,0,0,0)",
            "OFFSET(XFD1,0,1)",
            "OFFSET(A1048576,0,0,2)",
            "OFFSET(A1,0,0,4294967295)",
        ] {
            assert!(
                matches!(
                    eval_one(&format!("={formula}"), &[]),
                    CalculatedValue::Error {
                        code: FormulaErrorCode::InvalidReference,
                        ..
                    }
                ),
                "{formula}"
            );
            assert_eq!(
                eval_one(&format!("=IFERROR({formula},7)"), &[]),
                CalculatedValue::Number(7.),
                "{formula}"
            );
            assert_eq!(
                eval_one(&format!("=ISREF({formula})"), &[]),
                CalculatedValue::Bool(false),
                "{formula}"
            );
        }
        for arg in ["A1", "B2:C3", "OFFSET(A1,1,0)", r#"INDIRECT("A1")"#] {
            assert_eq!(
                eval_one(&format!("=ISREF({arg})"), &[]),
                CalculatedValue::Bool(true)
            );
        }
        assert_eq!(
            eval_one(r#"=ISREF("B2")"#, &[]),
            CalculatedValue::Bool(false)
        );
        assert!(matches!(
            eval_one(r#"=INDIRECT("RC",0)"#, &[]),
            CalculatedValue::Error {
                code: FormulaErrorCode::Cycle,
                ..
            }
        ));
        assert_eq!(
            eval_one(r#"=IF(TRUE,5,INDIRECT("RC",0))"#, &[]),
            CalculatedValue::Number(5.)
        );
    }

    #[test]
    fn text_keeps_number_formatting_distinct_from_numeric_value() {
        for (value, code, expected) in [
            ("1.005", "0.00", "1.01"),
            ("-1234.5", "¥#,##0.00", "-¥1,234.50"),
            ("42", "000000", "000042"),
            ("0.05", "0.000%", "5.000%"),
            ("0.9999", "0.0%", "100.0%"),
            ("0", "0.00", "0.00"),
            ("1.5", "[h]:mm:ss", "36:00:00"),
            ("0.5", "hh:mm", "12:00"),
            ("60.5", "yyyy-mm-dd hh:mm:ss", "1900-02-29 12:00:00"),
        ] {
            let formula = format!(r#"=TEXT({value},"{code}")"#);
            assert_eq!(
                eval_one(&formula, &[]),
                CalculatedValue::Text(expected.into()),
                "{formula}"
            );
        }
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
    fn sorted_thresholds_reverse_keys_and_binary_search_agree() {
        let cells = [
            (0, 0, "10"),
            (1, 0, "20"),
            (2, 0, "40"),
            (3, 0, "80"),
            (0, 1, "80"),
            (1, 1, "40"),
            (2, 1, "20"),
            (3, 1, "10"),
        ];
        for (formula, expected) in [
            ("=VLOOKUP(35,A1:B4,2)", 40.),
            ("=VLOOKUP(35,A1:B4,2,TRUE)", 40.),
            ("=IFNA(VLOOKUP(35,A1:B4,2,FALSE),-1)", -1.),
            ("=HLOOKUP(77,A1:B4,2,TRUE)", 20.),
            ("=MATCH(35,A1:A4)", 2.),
            ("=MATCH(35,B1:B4,-1)", 2.),
            ("=LOOKUP(35,A1:B4)", 40.),
            ("=LOOKUP(35,A1:A4,B1:B4)", 40.),
            ("=XMATCH(35,A1:A4,1,2)", 3.),
            ("=XMATCH(35,B1:B4,-1,-2)", 3.),
            ("=XMATCH(20,A1:A4,,2)", 2.),
            ("=XLOOKUP(35,B1:B4,A1:A4,,1,-2)", 20.),
            ("=XLOOKUP(35,A1:A4,B1:B4,,-1,2)", 40.),
            ("=XLOOKUP(35,A1:A4,B1:B4,99)", 99.),
            ("=XLOOKUP(10,A1:A4,B1:B4,1/0)", 80.),
            ("=XLOOKUP(,A1:A5,B1:B5)", 0.),
            ("=XLOOKUP(40,A:A,B:B,,0,-1)", 20.),
            ("=XMATCH(10,1:1)", 1.),
            ("=XLOOKUP(10,OFFSET(A1,0,0,4),INDIRECT(\"B1:B4\"))", 80.),
        ] {
            assert_eq!(
                eval_one(formula, &cells),
                CalculatedValue::Number(expected),
                "{formula}"
            );
        }
        for formula in [
            "=XMATCH(1,A1:A4,5)",
            "=XMATCH(1,A1:A4,2,2)",
            "=XLOOKUP(1,A1:A4,B1:B3,1)",
            "=MATCH(3,A1:B4,0)",
            "=MATCH(2,A1:A4,2)",
            "=VLOOKUP(1,A1:B4,2,TRUE,TRUE)",
        ] {
            assert!(
                matches!(eval_one(formula, &cells), CalculatedValue::Error { .. }),
                "{formula}"
            );
        }
    }

    #[test]
    fn wildcard_escapes_unicode_and_numeric_identity() {
        let cells = [
            (0, 0, "小吴"),
            (1, 0, "小张"),
            (2, 0, "小吴"),
            (3, 0, "工号*"),
            (4, 0, "工号?"),
            (5, 0, "工号~"),
            (6, 0, "Hello"),
            (7, 0, "7"),
            (8, 0, "小张三"),
        ];
        for (formula, expected) in [
            (r#"=MATCH("小?",A1:A9,0)"#, 1.),
            (r#"=XMATCH("小?",A1:A9,2,-1)"#, 3.),
            (r#"=XMATCH("小*",A1:A9,2,-1)"#, 9.),
            (r#"=XMATCH("小吴",A1:A9,0,-1)"#, 3.),
            (r#"=XMATCH("工号~*",A1:A9,2)"#, 4.),
            (r#"=XMATCH("工号~?",A1:A9,2)"#, 5.),
            (r#"=XMATCH("工号~~",A1:A9,2)"#, 6.),
            (r#"=XMATCH("H*l?o",A1:A9,2)"#, 7.),
            (r#"=COUNTIF(A1:A9,"小?")"#, 3.),
            (r#"=COUNTIF(A1:A9,"工号~*")"#, 1.),
            (r#"=IFNA(XMATCH("小*",A1:A9),-1)"#, -1.),
            (r#"=IFNA(XMATCH("007",A1:A9),-1)"#, -1.),
        ] {
            assert_eq!(
                eval_one(formula, &cells),
                CalculatedValue::Number(expected),
                "{formula}"
            );
        }
    }

    #[test]
    fn missing_keys_remain_distinct_from_other_errors_and_unselected_values() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "main".into(),
                name: "Main".into(),
                cells: [
                    "=NA()",
                    "=1/0",
                    "=IFNA(A1,42)",
                    "=IFNA(B1,99)",
                    "=ISNA(B1)",
                    "=ISERR(A1)",
                    "=ISERR(B1)",
                    "=ISNA(#N/A)",
                    "=IFERROR(B1,7)",
                    "=1",
                    "=2",
                    "=XLOOKUP(1,J1:K1,C1:D1)",
                ]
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
        let result = calculate_with_errors(&model).unwrap();
        let values: Vec<_> = result.values.values().map(as_text).collect();
        assert_eq!(
            values,
            [
                "#N/A", "#DIV/0!", "42", "#DIV/0!", "FALSE", "FALSE", "TRUE", "TRUE", "7", "1",
                "2", "42"
            ]
        );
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
            eval_one("=VLOOKUP(\"missing\", A1:B3, 2, FALSE)", &cells),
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
    fn workdays_skip_unique_holidays_and_support_custom_calendars() {
        let holidays = [
            (0, 0, "45293"),
            (1, 0, "45293.5"),
            (2, 0, "45297"),
            (3, 0, "2024年1月4日"),
            (1048575, 0, "2024-01-08"),
        ];
        for (formula, expected) in [
            ("=NETWORKDAYS(45292,45298,A:A)", 3.),
            ("=NETWORKDAYS(45298,45292,A:A)", -3.),
            ("=NETWORKDAYS(45292,45292)", 1.),
            ("=WORKDAY(45292,3.9,A:A)", 45300.),
            ("=WORKDAY(45300,-3,A:A)", 45292.),
            ("=WORKDAY(45297,0)", 45297.),
            ("=WORKDAY.INTL(45292,3,,A:A)", 45300.),
            ("=WORKDAY.INTL(DATE(2012,1,1),90,11)", 41013.),
            ("=WORKDAY.INTL(DATE(2012,1,1),30,17)", 40944.),
            ("=NETWORKDAYS.INTL(45292,45298,7,A1:A4)", 3.),
            (r#"=NETWORKDAYS.INTL(45292,45298,"1111111")"#, 0.),
            (r#"=NETWORKDAYS.INTL(45292,45298,"0000001",A:A)"#, 3.),
            (r#"=WORKDAY.INTL(45296,1,"0000001")"#, 45297.),
            (r#"=WORKDAY("2024-01-05",1)"#, 45299.),
            ("=NETWORKDAYS(1,2958465)", 2113190.),
        ] {
            assert_eq!(
                eval_one(formula, &holidays),
                CalculatedValue::Number(expected),
                "{formula}"
            );
        }
        for invalid in [
            "=WORKDAY.INTL(45292,1,0)",
            "=NETWORKDAYS.INTL(45292,45293,8)",
            r#"=WORKDAY.INTL(45292,1,"1111111")"#,
            r#"=NETWORKDAYS.INTL(1,2,"010")"#,
            "=WORKDAY(1,-1E20)",
            "=NETWORKDAYS(1,1E20)",
            "=WORKDAY(2958465,1)",
            "=WEEKDAY(45292,8)",
            "=WEEKNUM(45292,3)",
            "=ISOWEEKNUM(45292,2)",
            r#"=DATEVALUE("2023-02-29")"#,
            r#"=TIMEVALUE("23:60")"#,
            "=NETWORKDAYS(1,2,1/0)",
            "=WORKDAY.INTL(,1,1)",
        ] {
            assert!(
                matches!(eval_one(invalid, &[]), CalculatedValue::Error { .. }),
                "{invalid}"
            );
        }
    }

    #[test]
    fn week_year_and_text_dates_respect_the_calendar() {
        for (formula, expected) in [
            ("=ISOWEEKNUM(DATE(2021,1,1))", 53.),
            ("=WEEKNUM(DATE(2021,1,1),21)", 53.),
            ("=WEEKNUM(DATE(2021,1,1),2)", 1.),
            ("=WEEKNUM(DATE(2021,1,3))", 2.),
            ("=WEEKNUM(DATE(2021,1,3),12)", 1.),
            ("=WEEKDAY(DATE(2024,1,1),17)", 2.),
            ("=WEEKDAY(DATE(2024,1,1),12)", 7.),
            ("=ISOWEEKNUM(DATE(2018,12,31))", 1.),
            ("=DATE(124,3,0)", 45351.),
            ("=DATE(2023,13,1)", 45292.),
            (r#"=DATEVALUE("2024/2/29 12:00")"#, 45351.),
            (r#"=TIMEVALUE("2024-01-01T06:00:00")"#, 0.25),
            (r#"=TIMEVALUE("12:00 AM")"#, 0.),
            (r#"=TIMEVALUE("6:00 PM")"#, 0.75),
            (r#"=DAY("2024年2月29日")"#, 29.),
        ] {
            assert_eq!(
                eval_one(formula, &[]),
                CalculatedValue::Number(expected),
                "{formula}"
            );
        }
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

    #[test]
    fn subtotal_and_xlsx_filter_use_spill_followers() {
        let sheet = oo_schema::SheetModel {
            id: "main".into(),
            name: "Main".into(),
            cells: vec![
                CellModel {
                    row: 1,
                    column: 0,
                    formula: Some("=SEQUENCE(3,1)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 1,
                    column: 1,
                    value: Some(serde_json::json!(10)),
                    ..Default::default()
                },
                CellModel {
                    row: 2,
                    column: 1,
                    value: Some(serde_json::json!(20)),
                    ..Default::default()
                },
                CellModel {
                    row: 3,
                    column: 1,
                    value: Some(serde_json::json!(30)),
                    ..Default::default()
                },
                CellModel {
                    row: 4,
                    column: 1,
                    formula: Some("=SUBTOTAL(109,B2:B4)".into()),
                    ..Default::default()
                },
            ],
            metadata: oo_schema::SheetMetadata {
                auto_filter: Some(oo_schema::FilterSpec {
                    range: oo_schema::GridRange {
                        start_row: 0,
                        end_row: 3,
                        start_column: 0,
                        end_column: 1,
                    },
                    columns: vec![oo_schema::FilterColumn {
                        column: 0,
                        predicate: oo_schema::FilterPredicate::Equals(serde_json::json!(2)),
                    }],
                }),
                ..Default::default()
            },
        };
        let model = SpreadsheetModel {
            sheets: vec![sheet],
            ..Default::default()
        };
        assert_eq!(
            crate::export::filtered_rows(&model)["main"],
            [[1, 2], [3, 4]]
        );
        let result = calculate_with_errors(&model).unwrap();
        let total = CellAddress {
            sheet_id: "main".into(),
            row: 4,
            column: 1,
        };
        assert_eq!(result.value(&total), Some(&CalculatedValue::Number(20.0)));
    }

    #[test]
    fn subtotal_handles_all_codes_filtered_hidden_outline_and_nested_subtotals() {
        use oo_schema::{
            FilterColumn, FilterPredicate, FilterSpec, GridRange, OutlineGroup, SheetModel,
            SheetRowLayout,
        };
        let mut sheet = SheetModel {
            id: "main".into(),
            name: "Main".into(),
            cells: vec![
                // Row 0: header
                CellModel {
                    row: 0,
                    column: 0,
                    value: Some(serde_json::json!("区域")),
                    ..Default::default()
                },
                CellModel {
                    row: 0,
                    column: 1,
                    value: Some(serde_json::json!("金额")),
                    ..Default::default()
                },
                // Row 1: 华东 10 (visible)
                CellModel {
                    row: 1,
                    column: 0,
                    value: Some(serde_json::json!("华东")),
                    ..Default::default()
                },
                CellModel {
                    row: 1,
                    column: 1,
                    value: Some(serde_json::json!(10)),
                    ..Default::default()
                },
                // Row 2: 华北 20 (will be filtered out by autoFilter)
                CellModel {
                    row: 2,
                    column: 0,
                    value: Some(serde_json::json!("华北")),
                    ..Default::default()
                },
                CellModel {
                    row: 2,
                    column: 1,
                    value: Some(serde_json::json!(20)),
                    ..Default::default()
                },
                // Row 3: 华东 30 (manually hidden via row_layout)
                CellModel {
                    row: 3,
                    column: 0,
                    value: Some(serde_json::json!("华东")),
                    ..Default::default()
                },
                CellModel {
                    row: 3,
                    column: 1,
                    value: Some(serde_json::json!(30)),
                    ..Default::default()
                },
                // Row 4: 华东 40 (inside collapsed row outline group)
                CellModel {
                    row: 4,
                    column: 0,
                    value: Some(serde_json::json!("华东")),
                    ..Default::default()
                },
                CellModel {
                    row: 4,
                    column: 1,
                    value: Some(serde_json::json!(40)),
                    ..Default::default()
                },
                // Row 5: nested SUBTOTAL cell (must always be ignored by outer SUBTOTAL)
                CellModel {
                    row: 5,
                    column: 0,
                    value: Some(serde_json::json!("华东")),
                    ..Default::default()
                },
                CellModel {
                    row: 5,
                    column: 1,
                    formula: Some("=SUBTOTAL(9, B2:B5)".into()),
                    ..Default::default()
                },
                // Row 6: text label in col B for COUNTA vs COUNT
                CellModel {
                    row: 6,
                    column: 0,
                    value: Some(serde_json::json!("华东")),
                    ..Default::default()
                },
                CellModel {
                    row: 6,
                    column: 1,
                    value: Some(serde_json::json!("备注")),
                    ..Default::default()
                },
                // Row 7: 华东 50 (visible)
                CellModel {
                    row: 7,
                    column: 0,
                    value: Some(serde_json::json!("华东")),
                    ..Default::default()
                },
                CellModel {
                    row: 7,
                    column: 1,
                    value: Some(serde_json::json!(50)),
                    ..Default::default()
                },
                // Row 8+: outer SUBTOTAL formulas over B2:B8
                CellModel {
                    row: 8,
                    column: 1,
                    formula: Some("=SUBTOTAL(9, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 9,
                    column: 1,
                    formula: Some("=SUBTOTAL(109, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 10,
                    column: 1,
                    formula: Some("=SUBTOTAL(1, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 11,
                    column: 1,
                    formula: Some("=SUBTOTAL(101, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 12,
                    column: 1,
                    formula: Some("=SUBTOTAL(2, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 13,
                    column: 1,
                    formula: Some("=SUBTOTAL(3, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 14,
                    column: 1,
                    formula: Some("=SUBTOTAL(103, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 15,
                    column: 1,
                    formula: Some("=SUBTOTAL(4, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 16,
                    column: 1,
                    formula: Some("=SUBTOTAL(5, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 17,
                    column: 1,
                    formula: Some("=SUBTOTAL(106, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 18,
                    column: 1,
                    formula: Some("=SUBTOTAL(107, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 19,
                    column: 1,
                    formula: Some("=SUBTOTAL(108, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 20,
                    column: 1,
                    formula: Some("=SUBTOTAL(110, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 21,
                    column: 1,
                    formula: Some("=SUBTOTAL(111, B2:B8)".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 22,
                    column: 1,
                    formula: Some("=SUBTOTAL(99, B2:B8)".into()),
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        sheet.metadata.auto_filter = Some(FilterSpec {
            range: GridRange {
                start_row: 0,
                start_column: 0,
                end_row: 7,
                end_column: 1,
            },
            columns: vec![FilterColumn {
                column: 0,
                predicate: FilterPredicate::Equals(serde_json::json!("华东")),
            }],
        });
        sheet.metadata.row_layout = vec![SheetRowLayout {
            row: 3,
            height: None,
            hidden: true,
        }];
        sheet.metadata.row_groups = vec![OutlineGroup {
            start: 4,
            end: 4,
            collapsed: true,
        }];
        let model = SpreadsheetModel {
            sheets: vec![sheet],
            ..Default::default()
        };
        let result = calculate_with_errors(&model).unwrap();
        let val = |row: u32| {
            result
                .value(&CellAddress {
                    sheet_id: "main".into(),
                    row,
                    column: 1,
                })
                .cloned()
        };
        // Codes 1-11 ignore filtered row 2 (20) and nested SUBTOTAL row 5, keeping 10, 30, 40, 50 (+ text "备注").
        assert_eq!(val(8), Some(CalculatedValue::Number(130.0)), "SUBTOTAL(9)");
        // Codes 101-111 ALSO ignore manually hidden row 3 (30) and collapsed outline row 4 (40), keeping 10, 50 (+ "备注").
        assert_eq!(val(9), Some(CalculatedValue::Number(60.0)), "SUBTOTAL(109)");
        assert_eq!(val(10), Some(CalculatedValue::Number(32.5)), "SUBTOTAL(1)");
        assert_eq!(
            val(11),
            Some(CalculatedValue::Number(30.0)),
            "SUBTOTAL(101)"
        );
        assert_eq!(val(12), Some(CalculatedValue::Number(4.0)), "SUBTOTAL(2)");
        assert_eq!(val(13), Some(CalculatedValue::Number(5.0)), "SUBTOTAL(3)");
        assert_eq!(val(14), Some(CalculatedValue::Number(3.0)), "SUBTOTAL(103)");
        assert_eq!(val(15), Some(CalculatedValue::Number(50.0)), "SUBTOTAL(4)");
        assert_eq!(val(16), Some(CalculatedValue::Number(10.0)), "SUBTOTAL(5)");
        assert_eq!(
            val(17),
            Some(CalculatedValue::Number(500.0)),
            "SUBTOTAL(106)"
        );
        // Sample variance of [10, 50]: mean=30, sum_sq=800, var=800, stdev=sqrt(800)
        // Pop variance of [10, 50]: mean=30, sum_sq=800, varp=400, stdevp=20
        match val(18) {
            Some(CalculatedValue::Number(n)) => assert!((n - 800.0_f64.sqrt()).abs() < 1e-9),
            other => panic!("SUBTOTAL(107) = {other:?}"),
        }
        assert_eq!(
            val(19),
            Some(CalculatedValue::Number(20.0)),
            "SUBTOTAL(108)"
        );
        assert_eq!(
            val(20),
            Some(CalculatedValue::Number(800.0)),
            "SUBTOTAL(110)"
        );
        assert_eq!(
            val(21),
            Some(CalculatedValue::Number(400.0)),
            "SUBTOTAL(111)"
        );
        assert!(matches!(val(22), Some(CalculatedValue::Error { .. })));
    }
}
