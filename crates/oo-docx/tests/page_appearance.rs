use oo_schema::*;
use std::io::{Cursor, Read};
fn paragraph(id: &str, text: &str) -> DocumentBlock {
    DocumentBlock {
        id: id.into(),
        kind: DocumentBlockKind::Paragraph,
        presentation: Default::default(),
        content: Some(RichText {
            text: text.into(),
            runs: vec![],
        }),
        children: vec![],
        data: BlockData::None,
    }
}
fn xml(bytes: &[u8], name: &str) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut result = String::new();
    zip.by_name(name)
        .unwrap()
        .read_to_string(&mut result)
        .unwrap();
    result
}

#[test]
fn column_presets_background_and_watermark_survive_without_a_text_header() {
    for columns in [
        PageColumns::Single,
        PageColumns::Two,
        PageColumns::Three,
        PageColumns::Left,
        PageColumns::Right,
    ] {
        let mut model = DocumentModel::default();
        model.root.push("intro".into());
        model.blocks.push(paragraph("intro", "内部报告"));
        model.page_semantics.appearance = Some(DocumentPageAppearance {
            columns,
            shading: "#EDF7EE".into(),
            watermark: Some(DocumentWatermark {
                text: r#"评审 & <甲> "乙""#.into(),
                density: WatermarkDensity::Dense,
                color: "#168053".into(),
                opacity: 0.14,
            }),
        });
        let bytes = oo_docx::write_docx(&model).unwrap();
        assert!(xml(&bytes, "word/settings.xml").contains("<w:displayBackgroundShape/>"));
        assert!(xml(&bytes, "word/_rels/document.xml.rels").contains("relationships/settings"));
        assert!(xml(&bytes, "[Content_Types].xml").contains("/word/settings.xml"));
        assert!(xml(&bytes, "word/document.xml").contains(r#"<w:background w:color="EDF7EE"/>"#));
        let restored = oo_docx::parse_docx(&bytes, "test").unwrap();
        assert_eq!(
            model.page_semantics.appearance,
            restored.page_semantics.appearance
        );
        assert!(restored
            .page_semantics
            .sections
            .iter()
            .all(|s| s.header.is_none()));
    }
}

#[test]
fn unequal_column_presets_survive_every_twip_remainder_without_hiding_custom_widths() {
    for available in 9000..=9002 {
        for columns in [
            PageColumns::Left,
            PageColumns::Right,
            PageColumns::Custom(CustomColumns {
                widths: [33, 67, 0],
                gap_twips: 420,
                separator: true,
            }),
        ] {
            let mut model = DocumentModel::default();
            model.root.push("intro".into());
            model.blocks.push(paragraph("intro", "分栏"));
            model.page_setup = Some(PageSetup {
                width: 144.0 + (available + 420) as f32 / 20.0,
                height: 842.0,
                margin_left: 72.0,
                margin_right: 72.0,
                margin_top: 72.0,
                margin_bottom: 72.0,
                grid: None,
            });
            model.page_semantics.appearance = Some(DocumentPageAppearance {
                columns,
                shading: "#FFFFFF".into(),
                watermark: None,
            });
            let bytes = oo_docx::write_docx(&model).unwrap();
            let roundtrip = oo_docx::parse_docx(&bytes, "test").unwrap();
            assert_eq!(
                roundtrip.page_semantics.appearance.unwrap().columns,
                columns,
                "available twips = {available}"
            );
        }
    }
}
