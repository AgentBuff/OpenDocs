use std::collections::HashMap;
use std::io::{Cursor, Read};

use oo_schema::{
    DocumentHeaderFooter, DocumentSection, HeaderFooterContent, HeaderFooterSegment, RichText,
};

fn content(label: &str) -> DocumentHeaderFooter {
    DocumentHeaderFooter {
        default: HeaderFooterContent {
            segments: vec![
                HeaderFooterSegment::Text {
                    content: RichText {
                        text: format!("{label} <>&"),
                        runs: vec![],
                    },
                },
                HeaderFooterSegment::PageNumber,
                HeaderFooterSegment::Text {
                    content: RichText {
                        text: "/".into(),
                        runs: vec![],
                    },
                },
                HeaderFooterSegment::PageCount,
            ],
        },
        first_page: None,
        even_pages: None,
    }
}

fn parts(bytes: &[u8]) -> HashMap<String, String> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..archive.len())
        .map(|index| {
            let mut part = archive.by_index(index).unwrap();
            let mut xml = String::new();
            part.read_to_string(&mut xml).unwrap();
            (part.name().to_string(), xml)
        })
        .collect()
}

fn check_combination(has_header: bool, has_footer: bool) {
    let fixture = include_bytes!("../../../fixtures/minimal.docx");
    let mut model = oo_docx::parse_docx(fixture, "header-footer-export").unwrap();
    let header = has_header.then(|| content("HEADER_ONLY"));
    let footer = has_footer.then(|| content("FOOTER_ONLY"));
    model.page_semantics.sections = vec![DocumentSection {
        id: "final-section".into(),
        start_block_id: model.root[0].clone(),
        page_setup: model.page_setup.clone(),
        header: header.clone(),
        footer: footer.clone(),
        page_numbering: None,
    }];
    let exported = oo_docx::write_docx_with_report(&model, &[]).unwrap();
    assert!(exported.loss_report.is_empty());
    let entries = parts(&exported.bytes);
    let document = &entries["word/document.xml"];
    let relationships = &entries["word/_rels/document.xml.rels"];
    let content_types = &entries["[Content_Types].xml"];
    for (kind, expected, rid) in [
        ("header", has_header, "rId3"),
        ("footer", has_footer, "rId4"),
    ] {
        assert_eq!(
            entries.contains_key(&format!("word/{kind}1.xml")),
            expected,
            "{kind} ZIP part must exist exactly when content exists"
        );
        assert_eq!(
            document.contains(&format!(
                "<w:{kind}Reference w:type=\"default\" r:id=\"{rid}\"/>"
            )),
            expected,
            "section reference must match the generated part"
        );
        assert_eq!(
            relationships.contains(&format!("Target=\"{kind}1.xml\"")),
            expected,
            "relationship must match the generated part"
        );
        assert_eq!(
            content_types.contains(&format!("PartName=\"/word/{kind}1.xml\"")),
            expected,
            "content-type override must match the generated part"
        );
    }
    let imported = oo_docx::parse_docx_with_assets(&exported.bytes, "roundtrip").unwrap();
    assert!(imported.loss_report.is_empty());
    let section = imported.document.page_semantics.sections.last().unwrap();
    assert_eq!(section.header, header);
    assert_eq!(section.footer, footer);
}

#[test]
fn header_only_exports_references_and_roundtrips_content() {
    check_combination(true, false);
}

#[test]
fn footer_only_exports_references_and_roundtrips_content() {
    check_combination(false, true);
}

#[test]
fn both_header_and_footer_export_and_roundtrip_content() {
    check_combination(true, true);
}

#[test]
fn no_header_or_footer_emits_no_dangling_references() {
    check_combination(false, false);
}
