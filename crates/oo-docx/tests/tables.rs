use oo_schema::*;
use std::io::{Cursor, Read, Write};
fn cell(id: &str, text: &str) -> TableCell {
    TableCell {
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
            .start_file(item.name(), zip::write::SimpleFileOptions::default())
            .unwrap();
        output
            .write_all(if item.name() == "word/document.xml" {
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
