use super::*;
use oo_schema::{PivotAxis, PivotBase, PivotItem, PivotMeasure, PivotShowAs};
use serde_json::json;

fn sample() -> SpreadsheetModel {
    let mut model: SpreadsheetModel = serde_json::from_value(
        json!({"sheets":[{"name":"Result","id":"dest"},{"name":"O'Brien & 明细","id":"src"}]}),
    )
    .unwrap();
    let rows = [
        json!(["地区", "产品", "销售额"]),
        json!(["华东", "B", 100]),
        json!(["华东", "A", 200]),
        json!(["华北", "B", 200]),
    ];
    for (y, row) in rows.iter().enumerate() {
        for (x, v) in row.as_array().unwrap().iter().enumerate() {
            model.sheets[1]
                .cells
                .push(serde_json::from_value(json!({"row":y+2,"column":x+1,"value":v})).unwrap());
        }
    }
    let source = oo_schema::SheetLink {
        sheet_id: "src".into(),
        range: GridRange {
            start_row: 2,
            end_row: 5,
            start_column: 1,
            end_column: 3,
        },
    };
    let mut f = oo_spreadsheet::pivot::preview(&model, &source, None)
        .unwrap()
        .fields;
    f.column_sort = Some(oo_schema::SortDirection::Ascending);
    f.show_as = PivotShowAs::PercentDifferenceFrom;
    f.base = Some(PivotBase {
        axis: PivotAxis::Column,
        field: 2,
        item: Some(PivotItem::Value("B".into())),
    });
    f.additional_values = vec![PivotMeasure {
        field: 3,
        aggregation: f.aggregation,
        show_as: PivotShowAs::RunningTotal,
        base: Some(PivotBase {
            axis: PivotAxis::Row,
            field: 1,
            item: None,
        }),
        label: None,
    }];
    let view = oo_spreadsheet::pivot::preview(&model, &source, Some(f.clone())).unwrap();
    let sheet = &mut model.sheets[0];
    for (y, line) in view.rows.iter().enumerate() {
        for (x, v) in line.iter().enumerate() {
            sheet
                .cells
                .push(serde_json::from_value(json!({"row":y+1,"column":x+2,"value":v})).unwrap());
        }
    }
    sheet.metadata.pivots.push(SpreadsheetPivot {
        id: "sales".into(),
        fields: f,
        source,
        output: GridRange {
            start_row: 1,
            end_row: 5,
            start_column: 2,
            end_column: 8,
        },
    });
    model
}
fn rewrite(bytes: &[u8], mut edit: impl FnMut(&str, String) -> String) -> Vec<u8> {
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let mut xml = String::new();
        part.read_to_string(&mut xml).unwrap();
        let name = part.name().unwrap();
        out.start_file(name.as_ref(), SimpleFileOptions::default())
            .unwrap();
        out.write_all(edit(&name, xml).as_bytes()).unwrap();
    }
    out.finish().unwrap().into_inner()
}

fn strip(path: &str, xml: String) -> String {
    if path == "xl/worksheets/sheet1.xml" {
        format!("{}</worksheet>", xml.split("<extLst>").next().unwrap())
    } else {
        xml
    }
}

#[test]
fn native_records_bind_forward_escaped_source_and_ordered_base() {
    let model = sample();
    let bytes = write_xlsx(&model).unwrap();
    let mut zip = ImportArchive::new(Cursor::new(&bytes)).unwrap();
    let mut part = |name| String::from_utf8(read_part(&mut zip, name).unwrap()).unwrap();
    let table = part("xl/pivotTables/pivotTable1.xml");
    assert!(table.contains(r#"ref="C2:I6""#));
    assert!(table.contains(r#"showDataAs="percentDiff" numFmtId="10" baseField="1" baseItem="1""#));
    assert!(table.contains(r#"showDataAs="runTotal" baseField="0""#));
    assert!(part("xl/pivotCache/pivotCacheDefinition1.xml")
        .contains(r#"ref="B3:D6" sheet="O&apos;Brien &amp; 明细""#));
    assert_eq!(
        part("xl/pivotCache/pivotCacheRecords1.xml")
            .matches("<r>")
            .count(),
        3
    );
    assert!(part(WORKBOOK).contains(r#"<pivotCache cacheId="1" r:id="rIdPivot1"/>"#));
    let own = read_xlsx(&bytes).unwrap();
    assert_eq!(
        own.sheets[0].metadata.pivots[0].fields,
        model.sheets[0].metadata.pivots[0].fields
    );
    let external = rewrite(&bytes, strip);
    assert!(read_xlsx(&external).is_err());
    let imported = read_xlsx_with_report(&external).unwrap();
    assert!(imported.ignored_parts.is_empty());
    assert_eq!(imported.unsupported_parts.len(), 1);
    assert!(imported.unsupported_parts[0].reason.contains("已恢复"));
    let p = &imported.model.sheets[0].metadata.pivots[0];
    assert_eq!(p.fields, model.sheets[0].metadata.pivots[0].fields);
    assert_eq!(p.source.sheet_id, imported.model.sheets[1].id);
    assert_eq!(p.output, model.sheets[0].metadata.pivots[0].output);
    let mut edited = imported.model.clone();
    edited.sheets[1].cells[5].value = Some(json!(200));
    let refreshed =
        oo_spreadsheet::pivot::preview(&edited, &p.source, Some(p.fields.clone())).unwrap();
    assert_eq!(refreshed.rows[2][1], 0.);
    assert_eq!(refreshed.rows[3][6], 600.);
}

#[test]
fn tampered_links_hidden_items_and_stale_cache_never_pass_strict_import() {
    let bytes = write_xlsx(&sample()).unwrap();
    for (path, from, to) in [
        ("xl/pivotCache/pivotCacheRecords1.xml", "<r>", "<r><m/>"),
        (
            "xl/pivotTables/pivotTable1.xml",
            "baseItem=\"1\"",
            "baseItem=\"12\"",
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            "<item x=",
            "<item h=\"1\" x=",
        ),
        (
            "xl/pivotTables/_rels/pivotTable1.xml.rels",
            "Target=",
            "TargetMode=\"External\" Target=",
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            "../pivotTables/",
            "../../pivotTables/",
        ),
        (
            "xl/pivotCache/pivotCacheDefinition1.xml",
            "type=\"worksheet\"",
            "type=\"external\"",
        ),
    ] {
        let modified = rewrite(&bytes, |name, xml| {
            if name == path {
                assert!(xml.contains(from));
                xml.replace(from, to)
            } else {
                xml
            }
        });
        assert!(read_xlsx(&modified).is_err(), "{path}");
        if !path.ends_with("Records1.xml") {
            let imported = read_xlsx_with_report(&rewrite(&modified, strip)).unwrap();
            assert!(
                imported.model.sheets[0].metadata.pivots.is_empty(),
                "{path}"
            );
            assert!(!imported.unsupported_parts.is_empty());
        }
    }
}

#[test]
fn native_refresh_never_overwrites_neighbors_or_misrepresents_unmapped_layouts() {
    for case in 0..4 {
        let mut model = sample();
        let sheet = &mut model.sheets[0];
        let f = &mut sheet.metadata.pivots[0].fields;
        match case {
            0 => sheet
                .cells
                .push(serde_json::from_value(json!({"row":6,"column":5,"value":"保留"})).unwrap()),
            1 => {
                f.filter_field = Some(1);
                f.filter_value = Some("华东".into())
            }
            2 => f.additional_values[0].show_as = PivotShowAs::RankAscending,
            _ => {
                f.additional_values[0].show_as = PivotShowAs::Normal;
                f.additional_values[0].base = None;
            }
        }
        let bytes = write_xlsx(&model).unwrap();
        assert!(ImportArchive::new(Cursor::new(&bytes))
            .unwrap()
            .file_names()
            .unwrap()
            .iter()
            .all(|p| !p.starts_with("xl/pivot")));
        let imported = read_xlsx(&bytes).unwrap();
        assert_eq!(
            imported.sheets[0].metadata.pivots[0].fields,
            model.sheets[0].metadata.pivots[0].fields
        );
    }
}

#[test]
fn sheet_relationships_keep_charts_links_and_multiple_independent_pivots() {
    let mut model = sample();
    let sheet = &mut model.sheets[0];
    let mut copy = sheet.metadata.pivots[0].clone();
    copy.id = "sales-2".into();
    copy.output.start_row += 9;
    copy.output.end_row += 9;
    sheet.metadata.pivots.push(copy);
    let mut cells = sheet.cells.clone();
    for c in &mut cells {
        c.row += 9
    }
    sheet.cells.extend(cells);
    sheet.cells[0].attrs.insert(
        oo_schema::CELL_HYPERLINK.into(),
        json!("https://example.org/"),
    );
    sheet.metadata.charts.push(oo_schema::SpreadsheetChart {
        id: "chart-1".into(),
        title: "销售".into(),
        chart_type: oo_schema::SpreadsheetChartType::Line,
        range: GridRange {
            start_row: 1,
            end_row: 5,
            start_column: 2,
            end_column: 8,
        },
        series_in_rows: false,
        show_legend: true,
        show_data_labels: true,
        frame: None,
    });
    let bytes = write_xlsx(&model).unwrap();
    let mut zip = ImportArchive::new(Cursor::new(&bytes)).unwrap();
    let rels = read_part(&mut zip, "xl/worksheets/_rels/sheet1.xml.rels").unwrap();
    assert_eq!(parse_relationships(&rels).unwrap().len(), 4);
    let imported = read_xlsx(&bytes).unwrap();
    let sheet = &imported.sheets[0];
    assert_eq!(sheet.metadata.pivots.len(), 2);
    assert_eq!(sheet.metadata.charts.len(), 1);
    assert_eq!(sheet.cells[0].hyperlink(), Some("https://example.org/"));
}

fn filtered(filter: u32, keys: &[&str]) -> SpreadsheetModel {
    let mut model = sample();
    let mut p = model.sheets[0].metadata.pivots.pop().unwrap();
    p.source.range.end_column = 4;
    for (row, name) in [(2, "渠道"), (3, "线上"), (4, "门店")] {
        model.sheets[1]
            .cells
            .push(serde_json::from_value(json!({"row":row,"column":4,"value":name})).unwrap());
    }
    model.sheets[1].cells.sort_by_key(|c| (c.row, c.column));
    let f = &mut p.fields;
    f.show_as = PivotShowAs::Normal;
    f.base = None;
    f.additional_values.clear();
    f.filter_field = Some(filter);
    f.filter_header = filter == 4;
    f.filter_value = keys.first().map(|s| s.to_string());
    f.additional_filter_values = keys.iter().skip(1).map(|s| s.to_string()).collect();
    display_pivot(&mut model, p);
    model
}
fn display_pivot(model: &mut SpreadsheetModel, mut p: SpreadsheetPivot) {
    let view = oo_spreadsheet::pivot::preview(model, &p.source, Some(p.fields.clone())).unwrap();
    assert!(view.issue.is_none());
    let sheet = &mut model.sheets[0];
    sheet.cells.clear();
    p.output.end_row = p.output.start_row + view.rows.len() as u32 - 1;
    p.output.end_column = p.output.start_column + view.rows[0].len() as u32 - 1;
    for (y, line) in view.rows.iter().enumerate() {
        for (x, v) in line.iter().enumerate() {
            sheet
                .cells
                .push(serde_json::from_value(json!({"row":y+1,"column":x+2,"value":v})).unwrap());
        }
    }
    sheet.metadata.pivots.push(p);
}

#[test]
fn page_and_axis_filters_recover_raw_members_including_blank_with_nonzero_origin() {
    for (field, values) in [
        (4, vec![]),
        (4, vec![""]),
        (4, vec!["线上", ""]),
        (1, vec!["华北"]),
        (2, vec!["B"]),
    ] {
        let model = filtered(field, &values);
        let p = &model.sheets[0].metadata.pivots[0];
        let bytes = write_xlsx(&model).unwrap();
        assert_eq!(
            read_xlsx(&bytes).unwrap().sheets[0].metadata.pivots[0].fields,
            p.fields
        );
        let other = read_xlsx_with_report(&rewrite(&bytes, strip)).unwrap();
        let recovered = &other.model.sheets[0].metadata.pivots[0];
        assert_eq!(recovered.output, p.output);
        assert_eq!(recovered.fields, p.fields);
        assert_eq!(other.unsupported_parts.len(), 1);
        assert!(other.ignored_parts.is_empty());
    }
}

#[test]
fn filter_selection_is_a_field_item_position_and_conflicting_masks_do_not_broaden_it() {
    let bytes = write_xlsx(&filtered(4, &["线上"])).unwrap();
    let external = |from: &str, to: &str| {
        let raw = rewrite(&bytes, |path, xml| {
            if path == "xl/pivotTables/pivotTable1.xml" {
                assert!(xml.contains(from));
                xml.replace(from, to)
            } else {
                strip(path, xml)
            }
        });
        read_xlsx_with_report(&raw).unwrap().model.sheets[0]
            .metadata
            .pivots
            .clone()
    };
    let changed = external(
        r#"<item x="0"/><item x="1"/><item x="2"/>"#,
        r#"<item x="1"/><item x="0"/><item x="2"/>"#,
    );
    assert_eq!(changed[0].fields.filter_value.as_deref(), Some("门店"));
    for (from, to) in [
        ("item=\"0\"", "item=\"3\""),
        (r#"<item x="0"/>"#, r#"<item t="default"/><item x="0"/>"#),
        (
            "axis=\"axisPage\"",
            "axis=\"axisPage\" multipleItemSelectionAllowed=\"1\"",
        ),
        ("<item x=\"0\"/>", "<item x=\"0\" h=\"1\"/>"),
        ("<pageField fld=\"3\"", "<pageField fld=\"2\""),
    ] {
        assert!(external(from, to).is_empty());
    }
}

fn grouped_sales(depth: usize, subtotals: bool) -> SpreadsheetModel {
    let mut model = sample();
    let mut p = model.sheets[0].metadata.pivots.pop().unwrap();
    let source = &mut model.sheets[1];
    source.cells.clear();
    let rows = [
        json!([
            "地区",
            "产品",
            "销售额",
            "渠道",
            "季度",
            "门店",
            "月份",
            "订单"
        ]),
        json!(["华东", "B", 100, "线上", "Q1", "上海", "1月", "确认"]),
        json!(["华东", "B", 50, "线上", "Q1", "上海", "1月", "确认"]),
        json!(["华东", "A", 150, "门店", "Q2", "杭州", "5月", "确认"]),
        json!(["华北", "B", 200, "线上", "Q1", "北京", "2月", "确认"]),
        json!(["华北", "A", 70, "门店", "Q1", "北京", "1月", "确认"]),
        json!(["华北", "A", 30, "线上", "Q1", "天津", "2月", "确认"]),
        json!(["西南", "B", 800, "经销", "Q3", "成都", "7月", "取消"]),
    ];
    for (y, line) in rows.iter().enumerate() {
        for (x, v) in line.as_array().unwrap().iter().enumerate() {
            source
                .cells
                .push(serde_json::from_value(json!({"row":y+2,"column":x+1,"value":v})).unwrap());
        }
    }
    p.source.range.end_row = 9;
    p.source.range.end_column = 8;
    let f = &mut p.fields;
    f.show_as = PivotShowAs::Normal;
    f.base = None;
    f.value_label = Some("实收金额".into());
    f.additional_values[0].label = Some("订单额".into());
    f.additional_values[0].aggregation = oo_schema::PivotAggregation::Average;
    f.additional_values[0].base = None;
    f.additional_values[0].show_as = PivotShowAs::Normal;
    let level = |field| oo_schema::PivotLevel {
        field,
        sort: Some(oo_schema::SortDirection::Descending),
        label: None,
    };
    f.row_levels = vec![level(4)];
    f.column_levels = vec![level(5)];
    f.row_subtotals = subtotals;
    f.column_subtotals = subtotals;
    if depth == 3 {
        f.row_levels.push(level(6));
        f.column_levels.push(level(7));
        f.hidden_row_subtotals = vec![1];
        f.hidden_column_subtotals = vec![0];
    }
    f.filter_field = Some(8);
    f.filter_header = true;
    f.filter_value = Some("确认".into());
    display_pivot(&mut model, p);
    model
}

#[test]
fn nested_dimensions_roundtrip_with_sparse_paths_and_selective_totals() {
    for (name, depth, totals) in [
        ("layers", 2, false),
        ("subtotals", 2, true),
        ("selective", 3, true),
    ] {
        let model = grouped_sales(depth, totals);
        let p = &model.sheets[0].metadata.pivots[0];
        let bytes = write_xlsx(&model).unwrap();
        let mut archive = ImportArchive::new(Cursor::new(&bytes)).unwrap();
        let xml =
            String::from_utf8(read_part(&mut archive, "xl/pivotTables/pivotTable1.xml").unwrap())
                .unwrap();
        assert!(xml.contains(&format!(r#"<rowFields count="{depth}">"#)));
        assert!(xml.contains(&format!(r#"<colFields count="{}">"#, depth + 1)));
        assert!(xml.contains(&format!(r#"firstDataCol="{depth}""#)));
        assert_eq!(xml.contains(r#"<i t="default""#), totals);
        assert_eq!(
            read_xlsx(&bytes).unwrap().sheets[0].metadata.pivots[0].fields,
            p.fields
        );
        let mut copies = vec![rewrite(&bytes, strip)];
        if let Some(dir) = std::env::var_os("OO_NESTED_PIVOT_OUT") {
            std::fs::write(
                std::path::Path::new(&dir).join(format!("{name}.xlsx")),
                &bytes,
            )
            .unwrap();
        }
        if let Some(dir) = std::env::var_os("OO_NESTED_PIVOT_RESAVED") {
            copies.push(
                std::fs::read(std::path::Path::new(&dir).join(format!("{name}-external.xlsx")))
                    .unwrap(),
            );
        }
        for other in copies {
            let mut imported = read_xlsx_with_report(&other).unwrap().model;
            let recovered = &imported.sheets[0].metadata.pivots[0];
            assert_eq!(recovered.fields, p.fields);
            assert_eq!(recovered.output, p.output);
            let source = recovered.source.clone();
            let fields = recovered.fields.clone();
            let preview = |m: &SpreadsheetModel| {
                oo_spreadsheet::pivot::preview(m, &source, Some(fields.clone())).unwrap()
            };
            let before = preview(&imported);
            assert_eq!(before.rows.last().unwrap().last().unwrap(), 100.);
            imported.sheets[1]
                .cells
                .iter_mut()
                .find(|c| c.row == 3 && c.column == 3)
                .unwrap()
                .value = Some(json!(400));
            let after = preview(&imported);
            let last = after.rows.last().unwrap();
            assert_eq!(last[last.len() - 2], 900.);
            assert_eq!(last[last.len() - 1], 150.);
            assert_eq!(before.subtotal_rows, after.subtotal_rows);
            assert_eq!(before.subtotal_columns, after.subtotal_columns);
        }
    }
}

#[test]
fn nested_member_filters_and_comparisons_keep_their_axis_and_offsets() {
    for (field, choice, axis) in [(4, "线上", PivotAxis::Row), (5, "Q1", PivotAxis::Column)] {
        let mut model = grouped_sales(2, true);
        let mut pivot = model.sheets[0].metadata.pivots.pop().unwrap();
        let f = &mut pivot.fields;
        f.filter_header = false;
        f.filter_field = Some(field);
        f.filter_value = Some(choice.into());
        f.additional_values[0].show_as = PivotShowAs::PercentOfBase;
        f.additional_values[0].base = Some(PivotBase {
            axis,
            field,
            item: Some(PivotItem::Value(choice.into())),
        });
        let expected = f.clone();
        display_pivot(&mut model, pivot);
        let bytes = write_xlsx(&model).unwrap();
        let report = read_xlsx_with_report(&rewrite(&bytes, strip)).unwrap();
        assert_eq!(report.model.sheets[0].metadata.pivots[0].fields, expected);
    }
}

#[test]
fn nested_invalid_or_ambiguous_layouts_never_guess_group_members() {
    for case in 0..4 {
        let mut model = grouped_sales(2, true);
        let sheet = &mut model.sheets[0];
        match case {
            0 => sheet.metadata.pivots[0].fields.row_levels[0].field = 5,
            1 => {
                sheet
                    .cells
                    .iter_mut()
                    .find(|c| c.column == 3 && c.row == 6)
                    .unwrap()
                    .value = Some(json!("错误的成员"))
            }
            2 => sheet.cells.push(
                serde_json::from_value(json!({"row":13,"column":6,"value":"下方备注"})).unwrap(),
            ),
            _ => {
                model.sheets[1]
                    .cells
                    .iter_mut()
                    .find(|c| c.column == 4 && c.row == 3)
                    .unwrap()
                    .value = Some(json!("小计"))
            }
        }
        let bytes = write_xlsx(&model).unwrap();
        let zip = ImportArchive::new(Cursor::new(&bytes)).unwrap();
        assert!(
            zip.file_names()
                .unwrap()
                .iter()
                .all(|p| !p.starts_with("xl/pivot")),
            "case {case}"
        );
        assert_eq!(
            read_xlsx(&bytes).unwrap().sheets[0].metadata.pivots[0].fields,
            model.sheets[0].metadata.pivots[0].fields
        );
    }
    let bytes = write_xlsx(&grouped_sales(2, true)).unwrap();
    for (from, to) in [
        (r#"<rowFields count="2">"#, r#"<rowFields count="1">"#),
        (r#"<field x="3"/>"#, r#"<field x="0"/>"#),
        (r#"<field x="4"/>"#, r#"<field x="3"/>"#),
        (
            r#"defaultSubtotal="1""#,
            r#"defaultSubtotal="1" minSubtotal="1""#,
        ),
    ] {
        let other = rewrite(&bytes, |name, xml| {
            if name == "xl/pivotTables/pivotTable1.xml" {
                assert!(xml.contains(from));
                xml.replacen(from, to, 1)
            } else {
                strip(name, xml)
            }
        });
        assert!(read_xlsx_with_report(&other).unwrap().model.sheets[0]
            .metadata
            .pivots
            .is_empty());
    }
}
