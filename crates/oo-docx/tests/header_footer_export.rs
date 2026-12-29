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
            (part.name().unwrap().into_owned(), xml)
        })
        .collect()
}

fn check_combination(has_header: bool, has_footer: bool) {
    let fixture = include_bytes!("../../../fixtures/minimal.docx");
    let mut model = oo_docx::parse_docx(fixture, "header-footer-export").unwrap();
    let header = has_header.then(|| content("HEADER_ONLY"));
    let footer = has_footer.then(|| content("FOOTER_ONLY"));
    model.page_semantics.sections = vec![DocumentSection {
        break_type: None,
        columns: None,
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
        if expected {
            assert!(
                entries[&format!("word/{kind}1.xml")].contains(r#"w:instr=" NUMPAGES \* Arabic ""#)
            );
        }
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

#[test]
fn multiple_sections_keep_blank_overrides_dynamic_fields_and_independent_footers() {
    let fixture = include_bytes!("../../../fixtures/minimal.docx");
    let mut doc = oo_docx::parse_docx(fixture, "sections").unwrap();
    for id in ["next", "last"] {
        let mut block = doc.blocks[0].clone();
        block.id = id.into();
        doc.root.push(block.id.clone());
        doc.blocks.push(block);
    }
    let mut header = content("第一页眉");
    header.first_page = Some(HeaderFooterContent::default());
    header.even_pages = Some(content("偶数").default);
    if let HeaderFooterSegment::Text { content } = &mut header.default.segments[0] {
        content.runs.push(oo_schema::InlineRun {
            start: 0,
            end: content.text.chars().count(),
            style: oo_schema::InlineStyle {
                bold: true,
                ..Default::default()
            },
        });
    }
    let mut footer = content("普通页脚");
    footer.first_page = Some(content("首页页脚").default);
    doc.page_semantics.sections = doc
        .root
        .iter()
        .enumerate()
        .map(|(i, id)| DocumentSection {
            break_type: None,
            columns: None,
            id: format!("sec{i}"),
            start_block_id: id.clone(),
            page_setup: None,
            page_numbering: None,
            header: match i {
                0 => Some(header.clone()),
                1 => Some(content("第二页眉")),
                _ => None,
            },
            footer: if i == 1 { None } else { Some(footer.clone()) },
        })
        .collect();
    let out = oo_docx::write_docx_with_report(&doc, &[]).unwrap();
    assert!(out.loss_report.is_empty());
    let xml = parts(&out.bytes);
    assert!(xml["word/settings.xml"].contains("w:evenAndOddHeaders"));
    assert_eq!(xml["word/document.xml"].matches("<w:titlePg/>").count(), 2);
    let back = oo_docx::parse_docx_with_assets(&out.bytes, "back").unwrap();
    assert!(back.loss_report.is_empty());
    assert_eq!(back.document.page_semantics.sections.len(), 3);
    for (i, section) in back.document.page_semantics.sections.iter().enumerate() {
        let expected = &doc.page_semantics.sections[i];
        assert_eq!(section.header, expected.header);
        assert_eq!(section.footer, expected.footer);
    }
}

#[test]
fn resolves_relationship_names_inheritance_and_split_field_instructions() {
    use std::io::Write;
    let mut zip = zip::ZipWriter::new(Cursor::new(vec![]));
    for (name, xml) in [
        (
            "word/document.xml",
            r#"<w:document xmlns:w="w" xmlns:r="r"><w:body>
        <w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="custom"/><w:headerReference w:type="first" r:id="one"/><w:titlePg w:val="false"/></w:sectPr></w:pPr><w:r><w:t>一</w:t></w:r></w:p>
        <w:p><w:r><w:t>二</w:t></w:r></w:p><w:sectPr><w:titlePg/></w:sectPr></w:body></w:document>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships><Relationship Id="custom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header7.xml"/><Relationship Id="one" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="/word/header4.xml"/></Relationships>"#,
        ),
        (
            "word/header7.xml",
            r#"<w:hdr xmlns:w="w"><w:p><w:r><w:t>ABC </w:t><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>pa</w:instrText></w:r><w:r><w:instrText>ge \* MERGEFORMAT</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>999</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:fldSimple w:instr=" NUMPAGES "/></w:p></w:hdr>"#,
        ),
        (
            "word/header4.xml",
            r#"<w:hdr xmlns:w="w"><w:p><w:r><w:t>封面</w:t></w:r></w:p></w:hdr>"#,
        ),
    ] {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(xml.as_bytes()).unwrap();
    }
    let back =
        oo_docx::parse_docx_with_assets(&zip.finish().unwrap().into_inner(), "external").unwrap();
    let sections = back.document.page_semantics.sections;
    assert_eq!(sections.len(), 2);
    let mut header = DocumentHeaderFooter {
        default: HeaderFooterContent {
            segments: vec![
                HeaderFooterSegment::Text {
                    content: RichText {
                        text: "ABC ".into(),
                        runs: vec![],
                    },
                },
                HeaderFooterSegment::PageNumber,
                HeaderFooterSegment::PageCount,
            ],
        },
        ..Default::default()
    };
    assert_eq!(sections[0].header.as_ref(), Some(&header));
    header.first_page = Some(HeaderFooterContent {
        segments: vec![HeaderFooterSegment::Text {
            content: RichText {
                text: "封面".into(),
                runs: vec![],
            },
        }],
    });
    assert_eq!(sections[1].header.as_ref(), Some(&header));
    assert!(back.loss_report.is_empty());
}
