//! A read-only formula audit. Keep references as rectangles and follow only
//! sparse formula cells inside each rectangle, including on other sheets.
use super::*;
use oo_schema::{GridRange, SheetVisibility};
use serde::Serialize;

const TOO_LARGE: &str = "引用关系过多，请减少追踪层数或从更近的单元格开始。";

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TraceArrow {
    pub level: u32,
    pub sheet_id: String,
    pub source: GridRange,
    pub formula: CellAddress,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FormulaTrace {
    pub arrows: Vec<TraceArrow>,
    pub cyclic: bool,
    pub more: bool,
    pub dynamic: bool,
    pub external: bool,
    pub hidden: bool,
}

fn single(origin: CellAddress) -> LocalArea {
    LocalArea {
        origin,
        width: 1,
        height: 1,
    }
}

struct ReferenceSet {
    areas: Vec<LocalArea>,
    dynamic: bool,
    external: bool,
    hidden: bool,
}

/// Trace a validated workbook. Downstream queries include references to blank
/// cells. Every breadth-first step consumes a level, even across a worksheet.
pub fn trace_formula(
    model: &SpreadsheetModel,
    root: CellAddress,
    downstream: bool,
    depth: u32,
) -> Result<FormulaTrace, String> {
    if !(1..=32).contains(&depth)
        || root.row >= crate::MAX_SHEET_ROWS
        || root.column >= crate::MAX_SHEET_COLUMNS
    {
        return Err("追踪位置或层数超出范围。".into());
    }
    let visible: BTreeSet<_> = model
        .sheets
        .iter()
        .filter(|s| s.metadata.visibility == SheetVisibility::Visible)
        .map(|s| s.id.as_str())
        .collect();
    if !visible.contains(root.sheet_id.as_str()) {
        return Err("请在可见工作表中选择起点。".into());
    }
    let lookup = build_sheet_lookup(model).map_err(|e| e.to_string())?;
    let names = crate::names::Names::new(model);
    let mut tracer = DynamicTracer::new(model);
    let mut formulas = BTreeMap::new();
    for sheet in &model.sheets {
        if !visible.contains(sheet.id.as_str()) {
            continue;
        }
        for c in &sheet.cells {
            if let Some(text) = &c.formula {
                formulas.insert(
                    CellAddress {
                        sheet_id: sheet.id.clone(),
                        row: c.row,
                        column: c.column,
                    },
                    text,
                );
            }
        }
    }
    let mut read = |at: &CellAddress, text: &str| -> Result<ReferenceSet, String> {
        let bound = names.bind(&at.sheet_id, text);
        let mut areas = vec![];
        let mut points = scan_references(&bound, &at.sheet_id, &lookup, &mut areas, true)
            .map_err(|e| e.to_string())?;
        let dynamic = tracer.extend(at, &bound, &mut points, &mut areas);
        areas.extend(points.into_iter().map(single));
        areas.sort_by(|a, b| (&a.origin, a.height, a.width).cmp(&(&b.origin, b.height, b.width)));
        areas.dedup();
        let hidden = areas
            .iter()
            .any(|a| !visible.contains(a.origin.sheet_id.as_str()));
        areas.retain(|a| visible.contains(a.origin.sheet_id.as_str()));
        Ok(ReferenceSet {
            areas,
            dynamic,
            hidden,
            external: bound.to_ascii_uppercase().contains("IMPORTRANGE"),
        })
    };
    // Only reverse queries need a workbook-wide lookup. Ordinary point
    // references are indexed directly, without scanning all formulas per hop.
    let mut points: BTreeMap<CellAddress, Vec<&CellAddress>> = BTreeMap::new();
    let mut rectangles = vec![];
    let mut flags = BTreeMap::new();
    if downstream {
        let mut count = 0;
        for (at, text) in &formulas {
            let refs = read(at, text)?;
            count += refs.areas.len();
            if count > 500_000 {
                return Err(TOO_LARGE.into());
            }
            flags.insert(at, (refs.dynamic, refs.external, refs.hidden));
            for area in refs.areas {
                if area.width == 1 && area.height == 1 {
                    points.entry(area.origin).or_default().push(at);
                } else {
                    rectangles.push((area, at));
                }
            }
        }
    }
    let mut trace = FormulaTrace::default();
    let mut seen = BTreeSet::from([root.clone()]);
    let mut queue = VecDeque::from([(root, 1)]);
    let mut edges = BTreeSet::new();
    let mut work = 0usize;
    while let Some((cell, level)) = queue.pop_front() {
        let mut links = Vec::new();
        if downstream {
            let mut destinations: BTreeSet<_> =
                points.get(&cell).into_iter().flatten().copied().collect();
            work += rectangles.len();
            if work > 5_000_000 {
                return Err(TOO_LARGE.into());
            }
            for (area, at) in &rectangles {
                if area.contains(&cell) {
                    destinations.insert(*at);
                }
            }
            if level > depth && !destinations.is_empty() {
                trace.more = true;
                break;
            }
            for at in destinations {
                let (dynamic, external, hidden) = flags[at];
                trace.dynamic |= dynamic;
                trace.external |= external;
                trace.hidden |= hidden;
                links.push((single(cell.clone()), at.clone()));
                if links.len() > 2048 {
                    return Err(TOO_LARGE.into());
                }
            }
        } else if let Some(text) = formulas.get(&cell) {
            let refs = read(&cell, text)?;
            if level > depth {
                if !refs.areas.is_empty() {
                    trace.more = true;
                    break;
                }
                continue;
            }
            trace.dynamic |= refs.dynamic;
            trace.external |= refs.external;
            trace.hidden |= refs.hidden;
            links.extend(refs.areas.into_iter().map(|a| (a, cell.clone())));
        }
        if trace.arrows.len() + links.len() > 2048 {
            return Err(TOO_LARGE.into());
        }
        for (area, formula) in links {
            let start = &area.origin;
            let end = CellAddress {
                sheet_id: start.sheet_id.clone(),
                row: start.row + area.height - 1,
                column: start.column + area.width - 1,
            };
            trace.arrows.push(TraceArrow {
                level,
                sheet_id: start.sheet_id.clone(),
                source: GridRange {
                    start_row: start.row,
                    start_column: start.column,
                    end_row: end.row,
                    end_column: end.column,
                },
                formula: formula.clone(),
            });
            let mut visit = |from: &CellAddress, to: &CellAddress| {
                edges.insert(FormulaDependencyEdge {
                    source: from.clone(),
                    dependent: to.clone(),
                });
                let next = if downstream { to } else { from };
                if seen.insert(next.clone()) {
                    queue.push_back((next.clone(), level + 1));
                }
                edges.len()
            };
            if downstream {
                visit(start, &formula);
            } else {
                for (source, _) in formulas.range(start..=&end) {
                    work += 1;
                    if work > 5_000_000 {
                        return Err(TOO_LARGE.into());
                    }
                    if area.contains(source) && visit(source, &formula) > 50_000 {
                        return Err(TOO_LARGE.into());
                    }
                }
            }
        }
    }
    trace.cyclic = topological_order(&seen, &edges.into_iter().collect::<Vec<_>>()).is_none();
    Ok(trace)
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{CellModel, SheetModel, SpreadsheetNamedRange};
    fn pos(sheet: &str, row: u32, column: u32) -> CellAddress {
        CellAddress {
            sheet_id: sheet.into(),
            row,
            column,
        }
    }
    fn formula(row: u32, column: u32, text: &str) -> CellModel {
        CellModel {
            row,
            column,
            formula: Some(text.into()),
            ..Default::default()
        }
    }
    fn book() -> SpreadsheetModel {
        let mut model = SpreadsheetModel {
            sheets: vec![
                SheetModel {
                    id: "a".into(),
                    name: "明细".into(),
                    cells: vec![
                        formula(0, 1, "=A1*2"),
                        formula(1, 1, "=A2*2"),
                        formula(0, 2, "=SUM(B:B)"),
                        formula(0, 3, "=SUM(B1:B500000)"),
                    ],
                    ..Default::default()
                },
                SheetModel {
                    id: "b".into(),
                    name: "汇总".into(),
                    cells: vec![
                        formula(0, 0, "=SUM(Sales)+'明细'!B1"),
                        formula(1, 0, "=A1+1"),
                    ],
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        model.metadata.named_ranges.push(SpreadsheetNamedRange {
            name: "Sales".into(),
            scope_sheet_id: None,
            sheet_id: "a".into(),
            range: GridRange {
                start_row: 0,
                start_column: 1,
                end_row: 1,
                end_column: 1,
            },
        });
        model
    }
    #[test]
    fn names_cross_sheet_diamond_and_blank_dependents() {
        let m = book();
        let root = pos("b", 1, 0);
        let first = trace_formula(&m, root.clone(), false, 1).unwrap();
        assert!(first.more);
        assert_eq!(first.arrows.len(), 1);
        let t = trace_formula(&m, root, false, 3).unwrap();
        assert!(!t.cyclic && !t.more);
        assert_eq!(t.arrows.len(), 5);
        assert_eq!(t.arrows[2].source.end_row, 1);
        assert_eq!(t.arrows[2].sheet_id, "a");
        let reverse = trace_formula(&m, pos("a", 0, 0), true, 3).unwrap();
        assert_eq!(reverse.arrows.len(), 5);
        assert!(!reverse.more && !reverse.cyclic);
        assert_eq!(reverse.arrows.last().unwrap().formula, pos("b", 1, 0));
    }
    #[test]
    fn whole_columns_and_large_rectangles_stay_compact() {
        let m = book();
        for (col, last) in [(2, 1048575), (3, 499999)] {
            let t = trace_formula(&m, pos("a", 0, col), false, 8).unwrap();
            assert_eq!(t.arrows.len(), 3);
            assert_eq!(t.arrows[0].source.end_row, last);
        }
        let t = trace_formula(&m, pos("a", 999999, 1), true, 1).unwrap();
        assert_eq!(t.arrows.len(), 1);
        assert_eq!(t.arrows[0].formula, pos("a", 0, 2));
    }
    #[test]
    fn detects_cycles_and_ignores_literals() {
        let mut m = book();
        m.sheets[0].cells = vec![formula(0, 0, r#"=B1&"A1""#), formula(0, 1, "=SUM(A1:A9)")];
        for downstream in [true, false] {
            let t = trace_formula(&m, pos("a", 0, 0), downstream, 32).unwrap();
            assert!(t.cyclic && !t.more);
        }
        let t = trace_formula(&m, pos("a", 0, 0), false, 1).unwrap();
        assert!(!t.cyclic && t.more);
        assert_eq!(t.arrows.len(), 1);
    }
    #[test]
    fn dynamic_references_follow_the_current_snapshot_without_exposing_hidden_sheets() {
        let mut m = book();
        m.sheets[0].cells = vec![formula(0, 0, r#"="B8""#), formula(0, 1, "=INDIRECT(A1)")];
        let at = pos("a", 0, 1);
        let t = trace_formula(&m, at.clone(), false, 1).unwrap();
        assert!(t.dynamic);
        assert_eq!(t.arrows[1].source.start_row, 7);
        m.sheets[0].cells[0] = formula(0, 0, r#"="B9""#);
        let t = trace_formula(&m, at, false, 1).unwrap();
        assert_eq!(t.arrows[1].source.start_row, 8);
        m.sheets[0].metadata.visibility = SheetVisibility::Hidden;
        let t = trace_formula(&m, pos("b", 0, 0), false, 1).unwrap();
        assert!(t.hidden && t.arrows.is_empty());
        assert!(trace_formula(&m, pos("a", 0, 0), true, 1).is_err());
    }
}
