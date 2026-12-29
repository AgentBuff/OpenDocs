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

/// Refresh local formula caches for readers that never run a calculation
/// engine. Do not embed request-specific results in an editable file. A local
/// formula can depend on an implicit spill position, so omit *all* caches in
/// linked workbooks. The values-only action explicitly freezes those results.
pub fn with_formula_caches(
    model: &SpreadsheetModel,
) -> Result<std::borrow::Cow<'_, SpreadsheetModel>, String> {
    let targets = formula_addresses(model);
    if targets.is_empty() {
        return Ok(std::borrow::Cow::Borrowed(model));
    }
    let linked = crate::imports::ImportPlan::scan(model).has_imports();
    let mut values = if linked {
        BTreeMap::new()
    } else {
        crate::calculation::calculate_targets_with_errors(model, &targets)
            .map_err(|e| e.to_string())?
            .values
    };
    let mut copy = model.clone();
    for sheet in &mut copy.sheets {
        for cell in sheet.cells.iter_mut().filter(|cell| cell.formula.is_some()) {
            let address = CellAddress {
                sheet_id: sheet.id.clone(),
                row: cell.row,
                column: cell.column,
            };
            cell.value = match values.remove(&address) {
                None | Some(CalculatedValue::Error { .. }) => None,
                Some(CalculatedValue::Number(n)) if !n.is_finite() => None,
                Some(value) => static_value(value),
            };
        }
    }
    Ok(std::borrow::Cow::Owned(copy))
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
                            if let Some(align) = style
                                .alignment
                                .as_ref()
                                .and_then(|a| a.horizontal.as_deref())
                            {
                                style_parts.push(format!("text-align:{}", escape_html(align)));
                            }
                        }
                        let addr = CellAddress {
                            sheet_id: sheet.id.clone(),
                            row,
                            column: col,
                        };
                        calculated_cell_text(
                            cell.value.as_ref(),
                            cell.formula.is_some(),
                            computed.get(&addr),
                        )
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
        assert!(html.contains("<td>240</td>"));
    }
}
