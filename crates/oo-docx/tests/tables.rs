use oo_schema::*;
use std::io::{Cursor, Read, Write};
fn cell(id: &str, text: &str) -> TableCell {
    TableCell {
        images: Vec::new(),
        id: id.into(),
        content: RichText {
            text: text.into(),
            runs: vec![],
        },
        style: Default::default(),
    }
}
fn table() -> TableBlock {
    TableBlock {
        columns: vec![
            TableColumn {
                id: "left".into(),
                width: Some(140.),
            },
            TableColumn {
                id: "right".into(),
                width: Some(210.),
            },
            TableColumn {
                id: "empty".into(),
                width: Some(90.),
            },
        ],
        rows: vec![
            TableRow {
                id: "top".into(),
                height: Some(48.),
                cells: vec![
                    cell("anchor", "可见合并内容"),
                    cell("covered1", "隐藏横向来源"),
                    cell("empty-cell", ""),
                ],
            },
            TableRow {
                id: "bottom".into(),
                height: Some(32.),
                cells: vec![
                    cell("covered2", "隐藏纵向来源"),
                    cell("covered3", "隐藏交叉来源"),
                    cell("normal", "尾格"),
                ],
            },
        ],
        merged_ranges: vec![TableRange {
            start_row_id: "top".into(),
            end_row_id: "bottom".into(),
            start_column_id: "left".into(),
            end_column_id: "right".into(),
        }],
    }
}
fn document(table: TableBlock) -> DocumentModel {
    DocumentModel {
        root: vec!["table".into()],
        blocks: vec![DocumentBlock {
            id: "table".into(),
            kind: DocumentBlockKind::Table,
            presentation: Default::default(),
            content: None,
            children: vec![],
            data: BlockData::Table(table),
        }],
        ..Default::default()
    }
}
fn imported_table(document: &DocumentModel) -> &TableBlock {
    document
        .blocks
        .iter()
        .find_map(|block| match &block.data {
            BlockData::Table(table) => Some(table),
            _ => None,
        })
        .unwrap()
}
fn part(bytes: &[u8], name: &str) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut value = String::new();
    zip.by_name(name)
        .unwrap()
        .read_to_string(&mut value)
        .unwrap();
    value
}
fn edit_document(bytes: &[u8], edit: impl FnOnce(String) -> String) -> Vec<u8> {
    let changed = edit(part(bytes, "word/document.xml"));
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let mut item = input.by_index(index).unwrap();
        let mut bytes = Vec::new();
        item.read_to_end(&mut bytes).unwrap();
        output
            .start_file(
                item.name().unwrap(),
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
        output
            .write_all(if item.name().unwrap() == "word/document.xml" {
                changed.as_bytes()
            } else {
                &bytes
            })
            .unwrap();
    }
    output.finish().unwrap().into_inner()
}
#[test]
fn native_grid_and_merged_hidden_sources_roundtrip_with_empty_cell_defaults() {
    let mut source = table();
    source.rows[0].cells[0].style = TableCellStyle {
        fill_color: Some("#ffeecc".into()),
        horizontal_align: Some("center".into()),
        vertical_align: Some("middle".into()),
        borders: TableBorderEdges {
            diagonal_down: Some(TableBorder {
                style: TableBorderStyle::Dashed,
                color: "#224466".into(),
                width: 2.,
            }),
            top: Some(TableBorder {
                style: TableBorderStyle::Double,
                color: "#336699".into(),
                width: 3.,
            }),
            ..Default::default()
        },
        ..Default::default()
    };
    source.rows[0].cells[2].style.default_text_style = Some(InlineStyle {
        bold: true,
        font_family: Some("Arial".into()),
        font_size: Some(22.),
        color: Some(Color::new("#aa2233").unwrap()),
        link: Some(InlineLink::External {
            url: "https://example.com/default".into(),
        }),
        ..Default::default()
    });
    source.rows[1].cells[2].content.runs = vec![InlineRun {
        start: 0,
        end: 2,
        style: InlineStyle {
            italic: true,
            link: Some(InlineLink::External {
                url: "https://example.com/cell".into(),
            }),
            ..Default::default()
        },
    }];
    let model = document(source.clone());
    let exported = oo_docx::write_docx_with_report(&model, &[]).unwrap();
    assert!(exported.loss_report.is_empty());
    let xml = part(&exported.bytes, "word/document.xml");
    assert!(xml.contains("<w:tbl>"));
    assert!(xml.contains("w:gridSpan w:val=\"2\""));
    assert!(xml.contains("w:vMerge w:val=\"restart\""));
    assert!(xml.contains("<w:vMerge/>"));
    assert!(xml.contains("w:tl2br"));
    assert!(!xml.contains("隐藏横向来源"));
    assert!(xml.contains("w:sz w:val=\"44\""));
    let imported = oo_docx::parse_docx_with_assets(&exported.bytes, "table").unwrap();
    assert!(imported.loss_report.is_empty());
    let actual = imported_table(&imported.document);
    assert_eq!(actual.columns, source.columns);
    assert_eq!(actual.merged_ranges, source.merged_ranges);
    assert_eq!(actual.rows[0].height, Some(48.));
    assert_eq!(actual.rows[0].cells[1], source.rows[0].cells[1]);
    assert_eq!(actual.rows[1].cells[0], source.rows[1].cells[0]);
    assert_eq!(actual.rows[1].cells[1], source.rows[1].cells[1]);
    assert_eq!(
        actual.rows[0].cells[0].style.borders,
        source.rows[0].cells[0].style.borders
    );
    let default = actual.rows[0].cells[2]
        .style
        .default_text_style
        .as_ref()
        .unwrap();
    assert_eq!(default.font_family.as_deref(), Some("Arial"));
    assert_eq!(default.font_size, Some(22.));
    assert!(default.bold);
    assert_eq!(
        default.link,
        source.rows[0].cells[2]
            .style
            .default_text_style
            .as_ref()
            .unwrap()
            .link
    );
    assert_eq!(
        actual.rows[1].cells[2].content.runs[0].style.link,
        source.rows[1].cells[2].content.runs[0].style.link
    );
}
#[test]
fn imports_foreign_merged_table_and_empty_run_format_without_flattening() {
    let xml = r#"<w:document xmlns:w="w"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="2700"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>甲</w:t></w:r></w:p><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:sz w:val="36"/></w:rPr></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>丙</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>表后正文</w:t></w:r></w:p></w:body></w:document>"#;
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    zip.start_file(
        "word/document.xml",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    zip.write_all(xml.as_bytes()).unwrap();
    let imported =
        oo_docx::parse_docx_with_assets(&zip.finish().unwrap().into_inner(), "foreign").unwrap();
    assert!(imported.loss_report.is_empty());
    assert_eq!(imported.document.blocks.len(), 2);
    let table = imported_table(&imported.document);
    assert_eq!(table.columns[0].width, Some(120.));
    assert_eq!(table.rows[0].cells[0].content.text, "甲\n乙");
    assert_eq!(table.merged_ranges.len(), 1);
    let default = table.rows[0].cells[1]
        .style
        .default_text_style
        .as_ref()
        .unwrap();
    assert_eq!(default.font_family.as_deref(), Some("Arial"));
    assert_eq!(default.font_size, Some(18.));
    assert!(default.bold);
    assert!(imported.document.plain_text().contains("表后正文"));
}
#[test]
fn recovery_sources_never_overwrite_text_edited_by_word() {
    let source = table();
    let bytes = oo_docx::write_docx_with_assets(&document(source.clone()), &[]).unwrap();
    let changed = edit_document(&bytes, |xml| {
        xml.replace("可见合并内容", "Word 中新增的内容🙂")
    });
    let imported = oo_docx::parse_docx(&changed, "edited").unwrap();
    let actual = imported_table(&imported);
    assert_eq!(actual.rows[0].cells[0].content.text, "Word 中新增的内容🙂");
    assert_eq!(actual.rows[0].cells[1], source.rows[0].cells[1]);
}
#[test]
fn refuses_ambiguous_hidden_sources_after_external_merge_structure_changes() {
    let bytes = oo_docx::write_docx_with_assets(&document(table()), &[]).unwrap();
    let changed = edit_document(&bytes, |xml| {
        xml.replace("<w:vMerge w:val=\"restart\"/>", "")
            .replace("<w:vMerge/>", "")
    });
    let error = oo_docx::parse_docx(&changed, "changed").unwrap_err();
    assert!(error.to_string().contains("隐藏单元格"));
}
#[test]
fn reports_word_color_opacity_approximation_and_retains_the_original_source() {
    let mut source = table();
    source.rows[0].cells[0].style.fill_color = Some("#ffeecc80".into());
    let exported = oo_docx::write_docx_with_report(&document(source.clone()), &[]).unwrap();
    assert!(exported
        .loss_report
        .unsupported
        .iter()
        .any(|loss| loss.capability == "tableColorOpacity"));
    assert!(part(&exported.bytes, "word/document.xml").contains("w:fill=\"ffeecc\""));
    let imported = oo_docx::parse_docx(&exported.bytes, "alpha").unwrap();
    assert_eq!(
        imported_table(&imported).rows[0].cells[0].style.fill_color,
        source.rows[0].cells[0].style.fill_color
    );
}

#[test]
fn mixed_cell_pictures_round_trip_as_real_word_drawings() {
    let mut grid = table();
    let mut first = cell("anchor", "甲🙂\u{fffc}乙\u{fffc}尾");
    first.content.runs = vec![
        InlineRun {
            start: 0,
            end: 3,
            style: InlineStyle {
                bold: true,
                ..Default::default()
            },
        },
        InlineRun {
            start: 3,
            end: 6,
            style: InlineStyle::default(),
        },
    ];
    let picture = |alt: &str| TableCellImage {
        asset_id: "private-id".into(),
        alt: alt.into(),
        width: Some(80.),
        height: Some(40.),
    };
    first.images = vec![picture("首图&1"), picture("次图")];
    grid.rows[0].cells[0] = first;
    grid.rows[0].cells[1] = cell("covered1", "隐藏\u{fffc}");
    grid.rows[0].cells[1].images = vec![picture("合并前图片")];
    let document = document(grid);
    let plain = oo_document::export::export_plain_text(&document);
    let html = oo_document::export::export_html(&document, "图片");
    let md = oo_document::export::export_markdown(&document);
    assert!(plain.contains("甲🙂[图片：首图&1]乙[图片：次图]尾"));
    assert!(html.contains("[图片：首图&amp;1]"));
    assert!(md.contains("图片：首图&#38;1"));
    assert!(oo_docx::write_docx(&document).is_err());
    let asset=oo_docx::DocxAsset{asset_id:"private-id".into(),file_name:"image.png".into(),content_type:"image/png".into(),
    bytes:hex::decode("89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082").unwrap()};
    let bytes = oo_docx::write_docx_with_assets(&document, &[asset]).unwrap();
    let xml = part(&bytes, "word/document.xml");
    assert_eq!(xml.matches("<w:drawing>").count(), 2);
    let archive = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    assert_eq!(
        archive
            .file_names()
            .map(Result::unwrap)
            .filter(|path| path.starts_with("word/media/"))
            .count(),
        1
    );
    assert!(xml.find("甲🙂").unwrap() < xml.find("首图&amp;1").unwrap());
    assert!(xml.find("乙").unwrap() < xml.find("次图").unwrap());
    assert!(!xml.contains('\u{fffc}'));
    let imported = oo_docx::parse_docx_with_assets(&bytes, "roundtrip").unwrap();
    let result = imported_table(&imported.document);
    let cell = &result.rows[0].cells[0];
    assert_eq!(cell.content.text, "甲🙂\u{fffc}乙\u{fffc}尾");
    assert_eq!(cell.images.len(), 2);
    assert_eq!(cell.images[0].alt, "首图&1");
    assert_eq!(cell.images[1].height, Some(40.));
    assert!(cell.content.runs[0].style.bold);
    assert_eq!(imported.assets.len(), 1);
    assert_eq!(cell.images[0].asset_id, imported.assets[0].asset_id);
    assert_eq!(
        result.rows[0].cells[1].images[0].asset_id,
        imported.assets[0].asset_id
    );
    let broken = edit_document(&bytes, |xml| {
        xml.replace("r:embed=\"rId", "r:embed=\"missing")
    });
    assert!(oo_docx::parse_docx_with_assets(&broken, "broken").is_err());
}

fn foreign_table(body: &str) -> Result<oo_docx::DocxImport, oo_docx::DocxError> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    zip.start_file(
        "word/document.xml",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    write!(
        zip,
        r#"<w:document xmlns:w="w"><w:body>{body}</w:body></w:document>"#
    )
    .unwrap();
    oo_docx::parse_docx_with_assets(&zip.finish().unwrap().into_inner(), "nested")
}

#[test]
fn nested_cell_pictures_retain_text_positions_and_neighbors_across_roundtrip() {
    // Same synthetic package used for the WPS paste comparison.
    let bytes = include_bytes!("../../../fixtures/import-export/nested-cell-pictures.docx");
    let imported = oo_docx::parse_docx_with_assets(bytes, "wps").unwrap();
    assert_eq!(imported.loss_report.unsupported.len(), 1);
    let loss = &imported.loss_report.unsupported[0];
    assert_eq!((loss.capability, loss.count), ("tableStructure", 1));
    assert!(loss.detail.contains("嵌套表格"));
    let exported = oo_docx::write_docx_with_assets(&imported.document, &imported.assets).unwrap();
    let copy = oo_docx::parse_docx_with_assets(&exported, "copy").unwrap();
    assert!(copy.loss_report.is_empty());
    for result in [&imported, &copy] {
        let table = imported_table(&result.document);
        assert_eq!((table.columns.len(), table.rows.len()), (3, 3));
        let text: Vec<_> = table
            .rows
            .iter()
            .flat_map(|row| row.cells.iter().map(|c| c.content.text.as_str()))
            .collect();
        assert_eq!(
            text,
            [
                "上层开始",
                "",
                "相邻外格",
                "甲🙂\u{fffc}中\u{fffc}尾",
                "乙",
                "",
                "下层结束",
                "",
                ""
            ]
        );
        let first = &table.rows[1].cells[0];
        assert!(first.content.runs[0].style.bold);
        assert_eq!(first.images.len(), 2);
        assert_eq!(first.images[0].alt, "首图");
        assert_eq!(first.images[1].alt, "次图");
        for image in &first.images {
            assert!(result
                .assets
                .iter()
                .any(|asset| asset.asset_id == image.asset_id));
        }
        let mut ranges: Vec<_> = table
            .merged_ranges
            .iter()
            .map(|range| {
                let row = |id: &str| table.rows.iter().position(|r| r.id == id).unwrap();
                let col = |id: &str| table.columns.iter().position(|c| c.id == id).unwrap();
                (
                    row(&range.start_row_id),
                    row(&range.end_row_id),
                    col(&range.start_column_id),
                    col(&range.end_column_id),
                )
            })
            .collect();
        ranges.sort();
        assert_eq!(ranges, [(0, 0, 0, 1), (0, 2, 2, 2), (2, 2, 0, 1)]);
        assert!(result
            .document
            .blocks
            .iter()
            .any(|b| b.content.as_ref().is_some_and(|p| p.text == "尾段")));
    }
}

#[test]
fn nested_grids_resolve_siblings_spans_and_multiple_levels() {
    let inner = r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let wrapper = format!(
        r#"<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>{inner}<w:p/></w:tc></w:tr></w:tbl>"#
    );
    let body = format!(
        r#"<w:tbl><w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>{wrapper}{inner}<w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>上</w:t></w:r></w:p>{inner}<w:p/></w:tc>
        </w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>下</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
    );
    let imported = foreign_table(&body).unwrap();
    assert_eq!(imported.loss_report.unsupported[0].count, 4);
    let table = imported_table(&imported.document);
    assert_eq!((table.rows.len(), table.columns.len()), (3, 4));
    let rows: Vec<Vec<_>> = table
        .rows
        .iter()
        .map(|r| r.cells.iter().map(|c| c.content.text.as_str()).collect())
        .collect();
    assert_eq!(
        rows,
        [
            ["A", "B", "上", ""],
            ["A", "B", "A", "B"],
            ["", "", "下", ""]
        ]
    );
    assert_eq!(table.merged_ranges.len(), 4);
    let hidden = body.replace(
        "<w:vMerge/></w:tcPr><w:p/>",
        "<w:vMerge/></w:tcPr><w:p><w:r><w:t>隐藏</w:t></w:r></w:p>",
    );
    assert!(foreign_table(&hidden).is_err());
}

#[test]
fn bounds_checked_before_building_the_expanded_grid() {
    let wrap = |s: &str| format!("<w:tbl><w:tr><w:tc>{s}<w:p/></w:tc></w:tr></w:tbl>");
    let mut body = wrap("<w:p/>");
    for _ in 0..8 {
        body = wrap(&body);
    }
    assert!(foreign_table(&body).is_ok());
    assert!(matches!(
        foreign_table(&wrap(&body)),
        Err(oo_docx::DocxError::ResourceLimit(_))
    ));
    let wide = format!(
        "<w:tbl><w:tr>{}</w:tr></w:tbl>",
        "<w:tc><w:p/></w:tc>".repeat(20)
    );
    let too_wide = format!("<w:tbl><w:tr><w:tc>{wide}</w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>");
    assert!(matches!(
        foreign_table(&too_wide),
        Err(oo_docx::DocxError::ResourceLimit(_))
    ));
    let too_tall = wrap(&wide.repeat(101));
    assert!(matches!(
        foreign_table(&too_tall),
        Err(oo_docx::DocxError::ResourceLimit(_))
    ));
}

#[test]
fn nested_table_cannot_reattach_hidden_data_even_when_grid_dimensions_match() {
    let bytes = oo_docx::write_docx_with_assets(&document(table()), &[]).unwrap();
    let wrapped = edit_document(&bytes, |xml| {
        xml.replace("<w:tbl>", "<w:tbl><w:tr><w:tc><w:tbl>")
            .replace("</w:tbl>", "</w:tbl><w:p/></w:tc></w:tr></w:tbl>")
    });
    let error = oo_docx::parse_docx(&wrapped, "wrapped").unwrap_err();
    assert!(error.to_string().contains("隐藏单元格"), "{error}");
}
