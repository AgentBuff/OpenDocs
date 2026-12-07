use oo_schema::*;
use std::io::{Cursor, Read, Write};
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
fn model() -> DocumentModel {
    let blocks = vec![
        paragraph("target", "目标"),
        paragraph("caption", "说明"),
        paragraph("reference", "参见："),
        paragraph("link", "网站与引用"),
    ];
    let mut model = DocumentModel {
        root: blocks.iter().map(|block| block.id.clone()).collect(),
        blocks,
        ..Default::default()
    };
    model.references.bookmarks.push(DocumentBookmark {
        id: "bookmark".into(),
        name: "章节书签".into(),
        block_id: "target".into(),
    });
    model.references.captions.push(DocumentCaption {
        id: "caption-ref".into(),
        target_block_id: "target".into(),
        block_id: "caption".into(),
        label: "图".into(),
    });
    model
        .references
        .cross_references
        .push(DocumentCrossReference {
            id: "cross".into(),
            block_id: "reference".into(),
            target_id: "caption-ref".into(),
            display: ReferenceDisplay::LabelAndNumber,
        });
    model.blocks[3].content.as_mut().unwrap().runs = vec![
        InlineRun {
            start: 0,
            end: 2,
            style: InlineStyle {
                bold: true,
                link: Some(InlineLink::External {
                    url: "https://example.com/?a=1&b=2".into(),
                }),
                ..Default::default()
            },
        },
        InlineRun {
            start: 2,
            end: 5,
            style: InlineStyle {
                link: Some(InlineLink::Reference {
                    target_id: "bookmark".into(),
                }),
                ..Default::default()
            },
        },
    ];
    model
}
#[test]
fn native_links_and_reference_fields_roundtrip_without_polluting_editable_text() {
    let model = model();
    let before = model.clone();
    let bytes = oo_docx::write_docx_with_assets(&model, &[]).unwrap();
    let document = xml(&bytes, "word/document.xml");
    assert!(document.contains("w:hyperlink r:id="));
    assert!(document.contains("w:hyperlink w:anchor="));
    assert!(document.contains(" SEQ "));
    assert!(document.contains(" REF "));
    assert!(
        xml(&bytes, "word/_rels/document.xml.rels").contains("https://example.com/?a=1&amp;b=2")
    );
    assert_eq!(model, before);
    let imported = oo_docx::parse_docx_with_assets(&bytes, "roundtrip").unwrap();
    assert!(imported.loss_report.is_empty());
    assert_eq!(
        imported
            .document
            .blocks
            .iter()
            .map(|block| block.content.as_ref().unwrap().text.as_str())
            .collect::<Vec<_>>(),
        ["目标", "说明", "参见：", "网站与引用"]
    );
    assert_eq!(imported.document.references.bookmarks[0].name, "章节书签");
    assert_eq!(
        resolve_document_reference(
            &imported.document,
            "caption-ref",
            &ReferenceDisplay::LabelAndNumber
        )
        .unwrap()
        .1,
        "图 1"
    );
    let runs = &imported.document.blocks[3].content.as_ref().unwrap().runs;
    assert_eq!(
        runs[0].style.link,
        model.blocks[3].content.as_ref().unwrap().runs[0].style.link
    );
    assert_eq!(
        runs[1].style.link,
        Some(InlineLink::Reference {
            target_id: "bookmark".into()
        })
    );
}
#[test]
fn external_docx_bookmarks_and_safe_link_targets_are_preserved_and_unsafe_targets_reported() {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, body) in [
        (
            "word/document.xml",
            r#"<w:document xmlns:w="w" xmlns:r="r"><w:body><w:p><w:bookmarkStart w:id="0" w:name="章一"/><w:r><w:t>目标</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p><w:p><w:hyperlink r:id="safe"><w:r><w:t>安全</w:t></w:r></w:hyperlink><w:hyperlink w:anchor="章一"><w:r><w:t>引用</w:t></w:r></w:hyperlink><w:hyperlink r:id="bad"><w:r><w:t>危险</w:t></w:r></w:hyperlink><w:fldSimple w:instr=" DATE "><w:r><w:t>今日</w:t></w:r></w:fldSimple></w:p></w:body></w:document>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships><Relationship Id="safe" Type="x/hyperlink" Target="https://example.com" TargetMode="External"/><Relationship Id="bad" Type="x/hyperlink" Target="javascript:alert(1)" TargetMode="External"/></Relationships>"#,
        ),
    ] {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    let imported =
        oo_docx::parse_docx_with_assets(&zip.finish().unwrap().into_inner(), "external").unwrap();
    assert_eq!(imported.document.references.bookmarks[0].name, "章一");
    assert!(imported.document.plain_text().contains("安全引用危险今日"));
    let runs = &imported.document.blocks[1].content.as_ref().unwrap().runs;
    assert!(matches!(
        runs[0].style.link,
        Some(InlineLink::External { .. })
    ));
    assert!(matches!(
        runs[1].style.link,
        Some(InlineLink::Reference { .. })
    ));
    assert_eq!(runs[2].style.link, None);
    assert!(imported
        .loss_report
        .unsupported
        .iter()
        .any(|loss| loss.capability == "linkTarget" && loss.count == 1));
    assert!(imported
        .loss_report
        .unsupported
        .iter()
        .any(|loss| loss.capability == "fieldSemantics" && loss.count == 1));
}
