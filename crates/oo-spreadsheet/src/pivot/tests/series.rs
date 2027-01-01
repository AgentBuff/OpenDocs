use super::*;
use oo_schema::{PivotAxis::*, PivotBase, PivotItem::*, PivotMeasure, PivotShowAs::*};

fn series_metric(show_as: PivotShowAs, base: PivotBase) -> PivotMeasure {
    PivotMeasure {
        field: 2,
        aggregation: PivotAggregation::Sum,
        label: None,
        show_as,
        base: Some(base),
    }
}

#[test]
fn sparse_series_match_other_dimensions_and_reset_at_the_parent() {
    let (e, s) = fixture();
    let mut f = preview(e.model(), &s, None).unwrap().fields;
    f.column_field = None;
    f.row_levels = vec![oo_schema::PivotLevel {
        field: 1,
        sort: None,
        label: None,
    }];
    f.row_subtotals = true;
    let outer = PivotBase {
        axis: Row,
        field: 0,
        item: None,
    };
    let inner = PivotBase {
        axis: Row,
        field: 1,
        item: None,
    };
    f.base = Some(inner.clone());
    f.show_as = RunningTotal;
    f.additional_values = vec![
        series_metric(RunningTotal, outer.clone()),
        series_metric(PercentRunningTotal, inner.clone()),
        series_metric(RankDescending, inner.clone()),
        series_metric(
            DifferenceFrom,
            PivotBase {
                item: Some(Previous),
                ..outer
            },
        ),
        series_metric(
            PercentDifferenceFrom,
            PivotBase {
                item: Some(Next),
                ..inner.clone()
            },
        ),
        series_metric(
            PercentOfBase,
            PivotBase {
                item: Some(Value("A".into())),
                ..inner
            },
        ),
    ];
    let rows = preview(e.model(), &s, Some(f.clone())).unwrap().rows;
    assert_eq!(
        rows[1],
        json!(["华东", "A", 100., 100., 1. / 3., 2, "", -0.5, 1.])
            .as_array()
            .unwrap()
            .clone()
    );
    assert_eq!(
        rows[2],
        json!(["华东", "B", 300., 200., 1., 1, "", "", 2.])
            .as_array()
            .unwrap()
            .clone()
    );
    assert_eq!(
        rows[3],
        json!(["华东", "小计", "", 300., "", "", "", "", ""])
            .as_array()
            .unwrap()
            .clone()
    );
    assert_eq!(
        rows[4],
        json!(["华北", "A", 150., 250., 1., 1, 50., "", 1.])
            .as_array()
            .unwrap()
            .clone()
    );
    assert_eq!(rows[5][3], 450.);
    assert_eq!(rows[5][6], -150.);
    assert!(rows[6][2..].iter().all(|v| v == ""));
    f.row_subtotals = false;
    f.row_levels[0].sort = Some(SortDirection::Descending);
    let sorted = preview(e.model(), &s, Some(f.clone())).unwrap();
    assert_eq!(sorted.base_items[&1], ["B", "A"]);
    assert_eq!(sorted.rows[1][2], 200.);
    assert_eq!(sorted.rows[1][7], 1.);
    f.filter_field = Some(1);
    f.filter_value = Some("B".into());
    let filtered = preview(e.model(), &s, Some(f)).unwrap();
    assert_eq!(filtered.base_items[&1], ["B"]);
    assert_eq!(filtered.rows[1][8], "");
}

#[test]
fn column_series_keep_missing_cells_blank_and_track_inserted_columns() {
    let (mut e, s) = fixture();
    let mut f = preview(e.model(), &s, None).unwrap().fields;
    let col = PivotBase {
        axis: Column,
        field: 1,
        item: None,
    };
    f.show_as = RunningTotal;
    f.base = Some(col.clone());
    f.additional_values = vec![series_metric(
        PercentDifferenceFrom,
        PivotBase {
            item: Some(Previous),
            ..col
        },
    )];
    let rows = preview(e.model(), &s, Some(f.clone())).unwrap().rows;
    assert_eq!(rows[2][3], 300.);
    assert_eq!(rows[2][4], 1.);
    assert_eq!(rows[3][3], "");
    assert_eq!(rows[4][3], 450.);
    assert_eq!(rows[4][4], -0.2);
    assert_eq!(rows[4][5], "");
    apply(&mut e, vec![command(&s, f)]).unwrap();
    let before = e.model().clone();
    apply(
        &mut e,
        vec![InsertColumns {
            sheet_id: "data".into(),
            at: 1,
            count: 2,
        }],
    )
    .unwrap();
    let fields = &e.model().sheets[1].metadata.pivots[0].fields;
    assert_eq!(fields.base.as_ref().unwrap().field, 3);
    assert_eq!(fields.additional_values[0].base.as_ref().unwrap().field, 3);
    assert!(fields.valid_for(e.model().sheets[1].metadata.pivots[0].source.range));
    apply(
        &mut e,
        vec![DeleteColumns {
            sheet_id: "data".into(),
            at: 3,
            count: 1,
        }],
    )
    .unwrap();
    assert!(e.model().sheets[1].metadata.pivots.is_empty());
    e.undo().unwrap();
    e.undo().unwrap();
    assert_eq!(e.model(), &before);
}

#[test]
fn series_require_a_grouped_field_and_exactly_the_expected_item() {
    let (e, s) = fixture();
    let mut f = preview(e.model(), &s, None).unwrap().fields;
    f.show_as = RankAscending;
    assert!(!f.valid_for(s.range));
    let mut b = PivotBase {
        axis: Column,
        field: 0,
        item: None,
    };
    f.base = Some(b.clone());
    assert!(!f.valid_for(s.range));
    b.axis = Row;
    f.base = Some(b.clone());
    assert!(f.valid_for(s.range));
    f.additional_values = vec![series_metric(RankAscending, b.clone())];
    assert!(!f.valid_for(s.range));
    f.additional_values.clear();
    f.show_as = DifferenceFrom;
    assert!(!f.valid_for(s.range));
    b.item = Some(Value("".into()));
    f.base = Some(b);
    assert!(f.valid_for(s.range));
    f.show_as = Normal;
    assert!(!f.valid_for(s.range));
}

#[test]
fn a_named_blank_uses_the_raw_member_even_if_a_caption_matches() {
    let (e, s) = fixture();
    let mut model = e.model().clone();
    let sheet = &mut model.sheets[0];
    sheet.cells.retain(|c| (c.row, c.column) != (1, 1));
    sheet
        .cells
        .iter_mut()
        .find(|c| (c.row, c.column) == (2, 1))
        .unwrap()
        .value = Some(json!("（空白）"));
    let mut f = preview(&model, &s, None).unwrap().fields;
    f.show_as = PercentOfBase;
    f.base = Some(PivotBase {
        axis: Column,
        field: 1,
        item: Some(Value(String::new())),
    });
    let v = preview(&model, &s, Some(f)).unwrap();
    assert_eq!(v.base_items[&1], ["", "（空白）", "A"]);
    assert_eq!(v.rows[1][1], 1.);
    assert_eq!(v.rows[1][2], 2.);
    assert_eq!(v.rows[2][3], "");
}

#[test]
fn report_header_shifts_subtotals_without_changing_running_totals() {
    let (mut e, s) = fixture();
    let mut f = preview(e.model(), &s, None).unwrap().fields;
    f.column_field = None;
    f.row_levels = vec![oo_schema::PivotLevel {
        field: 1,
        sort: None,
        label: None,
    }];
    f.row_subtotals = true;
    f.filter_field = Some(3);
    f.base = Some(PivotBase {
        axis: Row,
        field: 1,
        item: None,
    });
    f.show_as = RunningTotal;
    let original = preview(e.model(), &s, Some(f.clone())).unwrap();
    assert!(!original.subtotal_rows.is_empty());
    apply(&mut e, vec![command(&s, f.clone())]).unwrap();
    let saved = e.model().clone();
    f.filter_header = true;
    let report = preview(e.model(), &s, Some(f.clone())).unwrap();
    assert_eq!(
        report.rows[0][..2],
        [json!("销售额 (2)"), json!("（全部）")]
    );
    assert!(report.rows[1].iter().all(|v| v == ""));
    assert_eq!(report.rows[2..], original.rows);
    assert_eq!(
        report.subtotal_rows,
        original
            .subtotal_rows
            .iter()
            .map(|r| r + 2)
            .collect::<Vec<_>>()
    );
    apply(&mut e, vec![command(&s, f)]).unwrap();
    assert_eq!(
        e.model().sheets[1].metadata.pivots[0].output.end_row,
        saved.sheets[1].metadata.pivots[0].output.end_row + 2
    );
    e.undo().unwrap();
    assert_eq!(e.model(), &saved);
}
