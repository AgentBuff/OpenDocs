//! Canonical CSV, TSV and HTML exporters for `SpreadsheetModel`.
//!
//! Exports evaluate formulas via `calculate_with_errors` so downloaded sheets
//! contain up-to-date computed values without relying on renderer caches.

use std::collections::{BTreeMap, HashMap};
use std::fmt::Write;

use oo_schema::{SheetModel, SpreadsheetModel};
use serde_json::Value;

use crate::{calculate_with_errors, CalculatedValue, CellAddress};

pub(crate) fn formula_addresses(model: &SpreadsheetModel) -> Vec<CellAddress> {
    model
        .sheets
        .iter()
        .flat_map(|sheet| {
            sheet
                .cells
                .iter()
                .filter(|cell| cell.formula.is_some())
                .map(|cell| CellAddress {
                    sheet_id: sheet.id.clone(),
                    row: cell.row,
                    column: cell.column,
                })
        })
        .collect()
}

pub(crate) fn static_value(value: CalculatedValue) -> Option<Value> {
    Some(match value {
        CalculatedValue::Blank => return None,
        CalculatedValue::Number(n) if n.fract() == 0.0 && n.abs() < 1e15 => Value::from(n as i64),
        CalculatedValue::Number(n) if n.is_finite() => Value::from(n),
        CalculatedValue::Number(_) => Value::String("#NUM!".into()),
        CalculatedValue::Bool(b) => Value::Bool(b),
        CalculatedValue::Text(s) => Value::String(s),
        CalculatedValue::Error { code, .. } => Value::String(code.display_text()),
    })
}

/// Half-open row intervals for editable XLSX exports. Use the same shared
/// filter as SUBTOTAL and never persist user-specific import visibility.
pub fn filtered_rows(model: &SpreadsheetModel) -> BTreeMap<String, Vec<[u32; 2]>> {
    let active = |sheet: &&SheetModel| {
        sheet
            .metadata
            .auto_filter
            .as_ref()
            .is_some_and(|f| !f.columns.is_empty())
    };
    let mut sheets = model.sheets.iter().filter(active).peekable();
    if sheets.peek().is_none() || crate::imports::ImportPlan::scan(model).has_imports() {
        return BTreeMap::new();
    }
    let context = crate::calculation::spill::local(model);
    let Ok(mut calc) = crate::calculation::Calculator::new(model) else {
        return BTreeMap::new();
    };
    calc.context = context.as_ref();
    sheets
        .map(|s| (s.id.clone(), calc.filtered_rows_for_sheet(&s.id)))
        .collect()
}

/// Refresh local formula caches for readers that never run a calculation
/// engine. Do not embed request-specific results in an editable file. A local
/// formula can depend on an implicit spill position, so omit *all* caches in
/// linked workbooks. The values-only action explicitly freezes those results.
/// The returned copy includes virtual followers for serialization only. Derive
/// array extents and filter visibility from the original, never from this copy.
pub fn with_formula_caches(
    model: &SpreadsheetModel,
) -> Result<std::borrow::Cow<'_, SpreadsheetModel>, String> {
    Ok(editable_xlsx(model, |_, _| true)?.workbook)
}

/// The XLSX writer must receive cache values and extents from the same
/// authorization-aware layout. Virtual followers are never canonical cells.
pub struct EditableXlsx<'a> {
    pub workbook: std::borrow::Cow<'a, SpreadsheetModel>,
    pub arrays: BTreeMap<CellAddress, oo_schema::GridRange>,
}

pub fn editable_xlsx(
    model: &SpreadsheetModel,
    visible: impl Fn(&str, oo_schema::GridRange) -> bool,
) -> Result<EditableXlsx<'_>, String> {
    let mut targets = formula_addresses(model);
    if targets.is_empty() {
        return Ok(EditableXlsx {
            workbook: std::borrow::Cow::Borrowed(model),
            arrays: BTreeMap::new(),
        });
    }
    let linked = crate::imports::ImportPlan::scan(model).has_imports();
    let mut copy = model.clone();
    let context = if linked {
        None
    } else {
        crate::calculation::spill::local_visible(model, visible)
    };
    if let Some(ctx) = &context {
        targets.extend(ctx.derived_cells().cloned());
        ctx.place_array_cells(&mut copy);
    }
    let mut values = if linked {
        BTreeMap::new()
    } else {
        crate::calculation::calculate_targets_using(model, &targets, context.as_ref())
            .map_err(|e| e.to_string())?
            .values
    };
    for sheet in &mut copy.sheets {
        for cell in &mut sheet.cells {
            if cell.formula.is_none() && context.is_none() {
                continue;
            }
            let address = CellAddress {
                sheet_id: sheet.id.clone(),
                row: cell.row,
                column: cell.column,
            };
            if cell.formula.is_none() && !values.contains_key(&address) {
                continue;
            }
            cell.value = match values.remove(&address) {
                None | Some(CalculatedValue::Error { .. }) => None,
                Some(CalculatedValue::Number(n)) if !n.is_finite() => None,
                Some(value) => static_value(value),
            };
        }
    }
    Ok(EditableXlsx {
        workbook: std::borrow::Cow::Owned(copy),
        arrays: crate::calculation::spill::ranges_for_context(model, context.as_ref()),
    })
}

fn sheet_by_id_or_first<'a>(
    model: &'a SpreadsheetModel,
    sheet_id: Option<&str>,
) -> Option<&'a SheetModel> {
    if let Some(id) = sheet_id {
        if let Some(found) = model.sheets.iter().find(|s| s.id == id) {
            return Some(found);
        }
    }
    if let Some(active) = model.metadata.active_sheet_id.as_deref() {
        if let Some(found) = model.sheets.iter().find(|s| s.id == active) {
            return Some(found);
        }
    }
    model.sheets.first()
}

fn calculated_cell_text(
    cell_value: Option<&Value>,
    has_formula: bool,
    computed: Option<&CalculatedValue>,
) -> String {
    if has_formula {
        if let Some(val) = computed {
            return match val {
                CalculatedValue::Blank => String::new(),
                CalculatedValue::Number(n) => format_number(*n),
                CalculatedValue::Text(s) => s.clone(),
                CalculatedValue::Bool(b) => if *b { "TRUE" } else { "FALSE" }.into(),
                CalculatedValue::Error { code, .. } => code.display_text(),
            };
        }
    }
    match cell_value {
        None | Some(Value::Null) => String::new(),
        Some(Value::String(s)) => s.clone(),
        Some(Value::Number(n)) => n.to_string(),
        Some(Value::Bool(b)) => if *b { "TRUE" } else { "FALSE" }.into(),
        Some(other) => other.to_string(),
    }
}

fn format_number(n: f64) -> String {
    if n.fract() == 0.0 && n.abs() < 1e15 {
        format!("{n:.0}")
    } else {
        let s = format!("{n:.10}");
        s.trim_end_matches('0').trim_end_matches('.').to_string()
    }
}

fn sheet_bounds(sheet: &SheetModel) -> Option<(u32, u32)> {
    let mut max_row = 0u32;
    let mut max_col = 0u32;
    let mut has_any = false;
    for cell in &sheet.cells {
        if cell.value.is_some() || cell.formula.is_some() {
            has_any = true;
            max_row = max_row.max(cell.row);
            max_col = max_col.max(cell.column);
        }
    }
    has_any.then_some((max_row, max_col))
}

fn escape_csv_field(text: &str, delimiter: char) -> String {
    if text.contains(delimiter) || text.contains('"') || text.contains('\n') || text.contains('\r')
    {
        format!("\"{}\"", text.replace('"', "\"\""))
    } else {
        text.to_string()
    }
}

fn export_delimited(
    model: &SpreadsheetModel,
    sheet_id: Option<&str>,
    delimiter: char,
    include_bom: bool,
) -> String {
    if crate::calculation::spill::has_candidates(model) {
        if let Ok(text) = crate::imports::ImportPlan::default()
            .finish(model.clone(), |_, _| true)
            .export_text(if include_bom { "csv" } else { "tsv" }, sheet_id, "")
        {
            return text;
        }
    }
    let Some(sheet) = sheet_by_id_or_first(model, sheet_id) else {
        return String::new();
    };
    let Some((max_row, max_col)) = sheet_bounds(sheet) else {
        return if include_bom {
            "\u{feff}".into()
        } else {
            String::new()
        };
    };
    let computed = calculate_with_errors(model)
        .map(|res| res.values)
        .unwrap_or_default();
    let cell_map: HashMap<(u32, u32), &oo_schema::CellModel> = sheet
        .cells
        .iter()
        .map(|cell| ((cell.row, cell.column), cell))
        .collect();

    let mut out = String::new();
    if include_bom {
        out.push('\u{feff}');
    }
    for row in 0..=max_row {
        for col in 0..=max_col {
            if col > 0 {
                out.push(delimiter);
            }
            if let Some(cell) = cell_map.get(&(row, col)) {
                let addr = CellAddress {
                    sheet_id: sheet.id.clone(),
                    row,
                    column: col,
                };
                let text = calculated_cell_text(
                    cell.value.as_ref(),
                    cell.formula.is_some(),
                    computed.get(&addr),
                );
                out.push_str(&escape_csv_field(&text, delimiter));
            }
        }
        out.push_str("\r\n");
    }
    out
}

/// Export one worksheet as UTF-8 BOM CSV (Excel / Tencent Docs friendly for CJK).
pub fn export_csv(model: &SpreadsheetModel, sheet_id: Option<&str>) -> String {
    export_delimited(model, sheet_id, ',', true)
}

/// Export one worksheet as UTF-8 TSV.
pub fn export_tsv(model: &SpreadsheetModel, sheet_id: Option<&str>) -> String {
    export_delimited(model, sheet_id, '\t', false)
}

fn escape_html(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

/// Export the entire workbook as a clean self-contained HTML document.
pub fn export_html(model: &SpreadsheetModel, title: &str) -> String {
    if crate::calculation::spill::has_candidates(model) {
        if let Ok(text) = crate::imports::ImportPlan::default()
            .finish(model.clone(), |_, _| true)
            .export_text("html", None, title)
        {
            return text;
        }
    }
    let computed: BTreeMap<CellAddress, CalculatedValue> = calculate_with_errors(model)
        .map(|res| res.values)
        .unwrap_or_default();

    let mut out = String::new();
    let safe_title = escape_html(if title.trim().is_empty() {
        "未命名表格"
    } else {
        title.trim()
    });
    let _ = write!(
        out,
        "<!doctype html>\n<html lang=\"zh-CN\">\n<head>\n<meta charset=\"utf-8\" />\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\" />\n<title>{safe_title}</title>\n<style>\n\
  body {{ font-family: -apple-system, BlinkMacSystemFont, \"SF Pro Text\", \"PingFang SC\", \"Microsoft YaHei\", sans-serif; color: #161822; background: #f3f4f8; margin: 0; padding: 28px 20px; }}\n\
  main {{ max-width: 1120px; margin: 0 auto; display: flex; flex-direction: column; gap: 24px; }}\n\
  section {{ background: #fff; border: 1px solid #e5e7f0; border-radius: 16px 10px 16px 10px; padding: 20px 24px; box-shadow: 0 2px 12px rgba(28,32,66,.05); overflow-x: auto; }}\n\
  h2 {{ margin: 0 0 12px; font-size: 16px; color: #161822; }}\n\
  table {{ border-collapse: collapse; width: 100%; font-size: 13px; }}\n\
  td {{ border: 1px solid #d9dee9; padding: 6px 10px; white-space: pre-wrap; min-width: 60px; }}\n\
  @media print {{ body {{ background: #fff; padding: 0; }} section {{ border: 0; box-shadow: none; padding: 0; page-break-after: always; }} }}\n\
</style>\n</head>\n<body>\n<main>\n"
    );

    // Only materialize anchors inside the existing table. A link to a distant
    // blank cell must never expand a sparse sheet into millions of HTML rows.
    let bounds: Vec<_> = model.sheets.iter().map(sheet_bounds).collect();
    let mut destinations = HashMap::new();
    let mut anchors = std::collections::HashSet::new();
    for link in model
        .sheets
        .iter()
        .flat_map(|s| &s.cells)
        .filter_map(|cell| cell.internal_link())
    {
        let (row, col) = (link.range.start_row, link.range.start_column);
        if let Some(index) = model.sheets.iter().position(|s| s.id == link.sheet_id) {
            let dest = &model.sheets[index];
            let (r, c) = dest
                .metadata
                .merged_ranges
                .iter()
                .find(|m| {
                    (m.start_row..=m.end_row).contains(&row)
                        && (m.start_column..=m.end_column).contains(&col)
                })
                .map(|m| (m.start_row, m.start_column))
                .unwrap_or((row, col));
            let id = if bounds[index]
                .is_some_and(|(last_row, last_col)| r <= last_row && c <= last_col)
            {
                anchors.insert((index, r, c));
                format!("sheet-{index}-{r}-{c}")
            } else {
                format!("sheet-{index}")
            };
            destinations.insert((link.sheet_id, row, col), id);
        }
    }
    for (index, sheet) in model.sheets.iter().enumerate() {
        let _ = writeln!(
            out,
            "<section id=\"sheet-{index}\"><h2>{}</h2>",
            escape_html(&sheet.name)
        );
        if let Some((max_row, max_col)) = sheet_bounds(sheet) {
            let cell_map: HashMap<(u32, u32), &oo_schema::CellModel> = sheet
                .cells
                .iter()
                .map(|cell| ((cell.row, cell.column), cell))
                .collect();
            let mut merged_anchor: HashMap<(u32, u32), (u32, u32)> = HashMap::new();
            let mut merged_covered = std::collections::HashSet::new();
            for merge in &sheet.metadata.merged_ranges {
                let rs = merge.end_row - merge.start_row + 1;
                let cs = merge.end_column - merge.start_column + 1;
                merged_anchor.insert((merge.start_row, merge.start_column), (rs, cs));
                for r in merge.start_row..=merge.end_row {
                    for c in merge.start_column..=merge.end_column {
                        if (r, c) != (merge.start_row, merge.start_column) {
                            merged_covered.insert((r, c));
                        }
                    }
                }
            }
            out.push_str("<table><tbody>\n");
            for row in 0..=max_row {
                out.push_str("<tr>");
                for col in 0..=max_col {
                    if merged_covered.contains(&(row, col)) {
                        continue;
                    }
                    let span_attr = if let Some(&(rs, cs)) = merged_anchor.get(&(row, col)) {
                        format!(
                            "{}{}",
                            if rs > 1 {
                                format!(" rowspan=\"{rs}\"")
                            } else {
                                String::new()
                            },
                            if cs > 1 {
                                format!(" colspan=\"{cs}\"")
                            } else {
                                String::new()
                            }
                        )
                    } else {
                        String::new()
                    };
                    let mut style_parts = Vec::new();
                    let text = if let Some(cell) = cell_map.get(&(row, col)) {
                        if let Some(style) = &cell.style {
                            if let Some(bg) =
                                style.fill.as_ref().and_then(|f| f.background.as_deref())
                            {
                                style_parts.push(format!("background:{}", escape_html(bg)));
                            }
                            if let Some(font) = &style.font {
                                if font.bold {
                                    style_parts.push("font-weight:700".into());
                                }
                                if font.italic {
                                    style_parts.push("font-style:italic".into());
                                }
                                if let Some(color) = &font.color {
                                    style_parts.push(format!("color:{}", escape_html(color)));
                                }
                            }
                            if let Some(align) = style.alignment.as_ref() {
                                match align.vertical.as_deref() {
                                    Some("top") => style_parts.push("vertical-align:top".into()),
                                    Some("bottom") => {
                                        style_parts.push("vertical-align:bottom".into())
                                    }
                                    Some("middle" | "center") => {
                                        style_parts.push("vertical-align:middle".into())
                                    }
                                    _ => {}
                                }
                            }
                        }
                        let addr = CellAddress {
                            sheet_id: sheet.id.clone(),
                            row,
                            column: col,
                        };
                        let calc = computed.get(&addr);
                        let number = match calc {
                            Some(CalculatedValue::Number(n)) => Some(*n),
                            None if cell.formula.is_none() => {
                                cell.value.as_ref().and_then(Value::as_f64)
                            }
                            _ => None,
                        };
                        let center = matches!(
                            calc,
                            Some(CalculatedValue::Bool(_) | CalculatedValue::Error { .. })
                        ) || (cell.formula.is_none()
                            && matches!(cell.value, Some(Value::Bool(_))));
                        let style = cell.style.as_ref();
                        let align = match style
                            .and_then(|s| s.alignment.as_ref())
                            .and_then(|a| a.horizontal.as_deref())
                        {
                            Some("left") => Some("left"),
                            Some("right") => Some("right"),
                            Some("center" | "centerContinuous") => Some("center"),
                            Some("justify" | "distributed") => Some("justify"),
                            _ if number.is_some() => Some("right"),
                            _ if center => Some("center"),
                            _ => None,
                        };
                        if let Some(align) = align {
                            style_parts.push(format!("text-align:{align}"));
                        }
                        number
                            .and_then(|n| {
                                crate::calculation::display_number(
                                    n,
                                    style?.number_format.as_deref()?,
                                    model.metadata.date_system,
                                )
                            })
                            .unwrap_or_else(|| {
                                calculated_cell_text(
                                    cell.value.as_ref(),
                                    cell.formula.is_some(),
                                    calc,
                                )
                            })
                    } else {
                        String::new()
                    };
                    let style_attr = if style_parts.is_empty() {
                        String::new()
                    } else {
                        format!(" style=\"{}\"", style_parts.join(";"))
                    };
                    let text = escape_html(&text);
                    let id = if anchors.contains(&(index, row, col)) {
                        format!(" id=\"sheet-{index}-{row}-{col}\"")
                    } else {
                        String::new()
                    };
                    let _ = write!(out, "<td{id}{span_attr}{style_attr}>");
                    let cell = cell_map.get(&(row, col));
                    let tip = cell
                        .and_then(|c| c.link_tooltip())
                        .map(|s| format!(r#" title="{}""#, escape_html(s)))
                        .unwrap_or_default();
                    if let Some(href) = cell.and_then(|cell| cell.hyperlink()) {
                        let _ = write!(
                            out,
                            r#"<a href="{}" target="_blank" rel="noopener noreferrer"{tip}>{text}</a>"#,
                            escape_html(href)
                        );
                    } else if let Some(anchor) = cell_map
                        .get(&(row, col))
                        .and_then(|cell| cell.internal_link())
                        .and_then(|link| {
                            destinations.get(&(
                                link.sheet_id,
                                link.range.start_row,
                                link.range.start_column,
                            ))
                        })
                    {
                        let _ = write!(out, r##"<a href="#{anchor}"{tip}>{text}</a>"##);
                    } else {
                        out.push_str(&text);
                    }
                    out.push_str("</td>");
                }
                out.push_str("</tr>\n");
            }
            out.push_str("</tbody></table>\n");
        } else {
            out.push_str("<p>（空白工作表）</p>\n");
        }
        out.push_str("</section>\n");
    }

    out.push_str("</main>\n</body>\n</html>\n");
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::CellModel;
    use serde_json::json;

    #[test]
    fn array_caches_are_export_only_typed_and_omitted_for_linked_books() {
        let mut model: SpreadsheetModel = serde_json::from_value(json!({
            "sheets":[{"id":"a","name":"订单","cells":[
                {"row":0,"column":0,"formula":"=SEQUENCE(2,2,100,5)"},
                {"row":0,"column":2,"value":"文本"},
                {"row":0,"column":3,"formula":"=TRANSPOSE(C1:C2)"},
                {"row":1,"column":1,"style":{"numberFormat":"0.00"}},
                {"row":1,"column":2,"value":true}
            ]}]
        }))
        .unwrap();
        let copy = with_formula_caches(&model).unwrap();
        let cells = &copy.sheets[0].cells;
        let values: Vec<_> = cells
            .iter()
            .map(|cell| cell.value.clone().unwrap())
            .collect();
        assert_eq!(
            json!(values),
            json!([100, 105, "文本", "文本", true, 110, 115, true])
        );
        assert_eq!(
            cells[6].style.as_ref().unwrap().number_format.as_deref(),
            Some("0.00")
        );
        let denied = editable_xlsx(&model, |_, area| area.start_column != 0).unwrap();
        let masked = &denied.workbook.sheets[0].cells;
        assert!(masked[0].value.is_none());
        assert!(!masked.iter().any(|c| c.row == 0 && c.column == 1));
        assert_eq!(denied.arrays.values().next().unwrap().end_column, 0);
        assert_eq!(cells.iter().filter(|c| c.formula.is_some()).count(), 2);
        assert_eq!(model.sheets[0].cells.len(), 5);
        assert!(model.sheets[0].cells[3].value.is_none());
        model.sheets[0].cells.push(CellModel {
            row: 3,
            column: 0,
            formula: Some(r#"=IMPORTRANGE("src","A1")"#.into()),
            ..Default::default()
        });
        let linked = with_formula_caches(&model).unwrap();
        assert_eq!(linked.sheets[0].cells.len(), 6);
        assert!(linked.sheets[0]
            .cells
            .iter()
            .filter(|cell| cell.formula.is_some())
            .all(|cell| cell.value.is_none()));
    }

    #[test]
    fn exports_csv_tsv_and_html_with_calculated_formula_values() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "s1".into(),
                name: "季度报表".into(),
                cells: vec![
                    CellModel {
                        row: 0,
                        column: 0,
                        value: Some(json!("项目,名称")),
                        ..Default::default()
                    },
                    CellModel {
                        row: 0,
                        column: 1,
                        value: Some(json!("金额")),
                        ..Default::default()
                    },
                    CellModel {
                        row: 1,
                        column: 0,
                        value: Some(json!("研发")),
                        ..Default::default()
                    },
                    CellModel {
                        row: 1,
                        column: 1,
                        value: Some(json!(120)),
                        ..Default::default()
                    },
                    CellModel {
                        row: 2,
                        column: 0,
                        value: Some(json!("合计")),
                        ..Default::default()
                    },
                    CellModel {
                        row: 2,
                        column: 1,
                        formula: Some("=SUM(B2:B2)*2".into()),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };

        let csv = export_csv(&model, Some("s1"));
        assert!(csv.starts_with('\u{feff}'));
        assert!(csv.contains("\"项目,名称\",金额"));
        assert!(csv.contains("合计,240"));

        let tsv = export_tsv(&model, Some("s1"));
        assert!(tsv.contains("研发\t120"));
        assert!(tsv.contains("合计\t240"));

        let html = export_html(&model, "2026 预算");
        assert!(html.contains("<title>2026 预算</title>"));
        assert!(html.contains("<h2>季度报表</h2>"));
        assert!(html.contains(r#"<td style="text-align:right">240</td>"#));
    }
}
