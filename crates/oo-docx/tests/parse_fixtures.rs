//! 针对真实 .docx 包的 canonical Block Tree 集成测试。

use oo_schema::{
    DocumentBlock, DocumentBlockKind, DocumentModel, DocumentPageNumbering, PageNumberFormat,
};
use sha2::{Digest, Sha256};
use std::io::{Cursor, Write};
use zip::write::SimpleFileOptions;

fn fixture(name: &str) -> Vec<u8> {
    let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../../fixtures/");
    std::fs::read(format!("{path}{name}"))
        .unwrap_or_else(|e| panic!("读取 fixture {name} 失败：{e}（先跑 make_fixtures.py）"))
}

fn parse(name: &str) -> DocumentModel {
    oo_docx::parse_docx(&fixture(name), "test-doc").expect("解析失败")
}

fn roots(doc: &DocumentModel) -> Vec<&DocumentBlock> {
    doc.root
        .iter()
        .map(|id| doc.blocks.iter().find(|block| &block.id == id).unwrap())
        .collect()
}

fn text(block: &DocumentBlock) -> &str {
    block
        .content
        .as_ref()
        .map(|content| content.text.as_str())
        .unwrap_or("")
}

#[test]
fn line_text_alignment_round_trips_and_respects_style_precedence() {
    use oo_schema::LineTextAlignment::*;
    let mut doc = DocumentModel::empty();
    assert!(!document_xml(&oo_docx::write_docx(&doc).unwrap()).contains("w:textAlignment"));
    for (name, value) in [
        ("top", Top),
        ("center", Center),
        ("baseline", Baseline),
        ("bottom", Bottom),
        ("auto", Auto),
    ] {
        doc.blocks[0].presentation.text_alignment = Some(value);
        let data = oo_docx::write_docx(&doc).unwrap();
        assert!(document_xml(&data).contains(&format!(r#"<w:textAlignment w:val="{name}"/>"#)));
        let copy = oo_docx::parse_docx(&data, "alignment").unwrap();
        assert_eq!(copy.blocks[0].presentation.text_alignment, Some(value));
    }
    let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Mixed"><w:name w:val="Mixed"/><w:pPr><w:textAlignment w:val="top"/></w:pPr></w:style>
        </w:styles>"#;
    let doc = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:pPr><w:pStyle w:val="Mixed"/></w:pPr><w:r><w:t>甲</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Mixed"/><w:textAlignment w:val="auto"/></w:pPr><w:r><w:t>乙</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Mixed"/><w:textAlignment w:val="unknown"/></w:pPr><w:r><w:t>丙</w:t></w:r></w:p>
        </w:body></w:document>"#;
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, xml) in [("word/document.xml", doc), ("word/styles.xml", styles)] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(xml.as_bytes()).unwrap();
    }
    let imported = oo_docx::parse_docx(&archive.finish().unwrap().into_inner(), "styles").unwrap();
    assert_eq!(
        roots(&imported)
            .iter()
            .map(|b| b.presentation.text_alignment)
            .collect::<Vec<_>>(),
        vec![Some(Top), Some(Auto), Some(Top)]
    );
}

#[test]
fn signed_indents_line_gaps_and_distributed_text_round_trip() {
    use oo_schema::{BlockAlignment, ParagraphSpacing::Relative, SpacingRule::*};
    use std::io::Read;
    let mut doc = DocumentModel::empty();
    let p = &mut doc.blocks[0].presentation;
    p.align = BlockAlignment::Justify;
    p.word_break = true;
    p.indent_start = -0.5;
    p.indent_end = 1.25;
    p.spacing_before = Relative(LineHundredths(75));
    p.spacing_after = Relative(Auto);
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let mut xml = String::new();
    zip::ZipArchive::new(Cursor::new(&bytes))
        .unwrap()
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    for field in [
        r#"w:left="-180""#,
        r#"w:right="450""#,
        r#"w:beforeLines="75""#,
        r#"w:afterAutospacing="1""#,
        r#"w:jc w:val="distribute""#,
    ] {
        assert!(xml.contains(field), "{field}");
    }
    let copy = oo_docx::parse_docx(&bytes, "indent").unwrap();
    let p = &copy.blocks[0].presentation;
    assert_eq!((p.indent_start, p.indent_end), (-0.5, 1.25));
    assert_eq!(
        (p.spacing_before, p.spacing_after),
        (Relative(LineHundredths(75)), Relative(Auto))
    );
    assert!(p.word_break && p.align == BlockAlignment::Justify);
}

#[test]
fn physical_spacing_and_pagination_round_trip_as_native_properties() {
    use oo_schema::{LineHeight, LineRule};
    use std::io::Read;
    let mut doc = parse("sample.docx");
    let rules = [
        LineHeight::Absolute {
            rule: LineRule::Exact,
            twips: 365,
        },
        LineHeight::Absolute {
            rule: LineRule::AtLeast,
            twips: 480,
        },
        LineHeight::Multiple(1.25),
    ];
    for (id, h) in doc.root.iter().zip(rules) {
        let p = &mut doc
            .blocks
            .iter_mut()
            .find(|b| b.id == *id)
            .unwrap()
            .presentation;
        p.line_height = h;
        p.spacing_before = oo_schema::ParagraphSpacing::Pixels(4.);
        p.keep_next = Some(true);
        p.contextual_spacing = Some(true);
        p.wrap_latin = Some(true);
        p.widow_control = Some(false);
        p.auto_space_latin = Some(false);
    }
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let mut xml = String::new();
    zip::ZipArchive::new(Cursor::new(&bytes))
        .unwrap()
        .by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    for s in [
        r#"w:line="365" w:lineRule="exact""#,
        r#"w:line="480" w:lineRule="atLeast""#,
        r#"w:line="300" w:lineRule="auto""#,
        r#"w:before="60""#,
        r#"<w:wordWrap w:val="0"/>"#,
    ] {
        assert!(xml.contains(s), "{s}");
    }
    let copy = oo_docx::parse_docx(&bytes, "spacing").unwrap();
    for (b, h) in roots(&copy).iter().zip(rules) {
        let p = &b.presentation;
        assert_eq!(p.line_height, h);
        assert_eq!(p.spacing_before, oo_schema::ParagraphSpacing::Pixels(4.));
        assert_eq!(p.keep_next, Some(true));
        assert_eq!(p.widow_control, Some(false));
        assert_eq!(p.contextual_spacing, Some(true));
        assert_eq!(p.wrap_latin, Some(true));
        assert_eq!(p.auto_space_latin, Some(false));
    }
}

#[test]
fn font_stack_exports_as_a_real_office_family() {
    let mut original = parse("sample.docx");
    for block in &mut original.blocks {
        if let Some(content) = &mut block.content {
            for run in &mut content.runs {
                run.style.font_family = Some("\"Noto Serif SC\", serif".into());
            }
        }
    }
    let bytes = oo_docx::write_docx(&original).unwrap();
    let imported = oo_docx::parse_docx(&bytes, "font-roundtrip").unwrap();
    let families: Vec<_> = imported
        .blocks
        .iter()
        .filter_map(|block| block.content.as_ref())
        .flat_map(|content| &content.runs)
        .filter_map(|run| run.style.font_family.as_deref())
        .collect();
    assert!(!families.is_empty());
    assert!(families.iter().all(|family| *family == "Noto Serif SC"));
}

fn image_docx_fixture() -> (Vec<u8>, Vec<u8>) {
    let image = vec![0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a];
    let document = br#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/word" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <w:body><w:p><w:r><w:t>before</w:t></w:r><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><a:blip r:embed="rId5"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>
</w:document>"#;
    let relationships = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#;
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        ("word/document.xml", document.as_slice()),
        ("word/_rels/document.xml.rels", relationships.as_slice()),
        ("word/media/image1.png", image.as_slice()),
    ] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(content).unwrap();
    }
    (archive.finish().unwrap().into_inner(), image)
}

#[test]
fn import_reports_unmapped_note_parts() {
    let document = br#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>body</w:t></w:r></w:p></w:body></w:document>"#;
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        ("word/document.xml", document.as_slice()),
        // 孤立的 header2 没有对应节引用，应报告导入损失。
        ("word/header2.xml", b"<w:hdr/>".as_slice()),
        ("word/footnotes.xml", b"<w:footnotes/>".as_slice()),
        ("word/endnotes.xml", b"<w:endnotes/>".as_slice()),
    ] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(content).unwrap();
    }
    let bytes = archive.finish().unwrap().into_inner();
    let imported = oo_docx::parse_docx_with_assets(&bytes, "loss-report").unwrap();
    let capabilities = imported
        .loss_report
        .unsupported
        .iter()
        .map(|loss| loss.capability)
        .collect::<Vec<_>>();
    assert_eq!(capabilities, ["headerFooter", "footnotes", "endnotes"]);
}

#[test]
fn header_and_footer_survive_a_docx_round_trip() {
    // 页眉页脚是用户能在编辑器里设置的内容，导出后必须真的出现在文件里，
    // 再导入回来也要能读回同一段文字和页码字段。
    let mut original = parse("sample.docx");
    let start_block_id = original.root.first().cloned().unwrap();
    original.page_semantics.sections = vec![oo_schema::DocumentSection {
        break_type: None,
        columns: None,
        id: "section-roundtrip".into(),
        start_block_id,
        page_setup: original.page_setup.clone(),
        header: Some(oo_schema::DocumentHeaderFooter {
            default: oo_schema::HeaderFooterContent {
                segments: vec![oo_schema::HeaderFooterSegment::Text {
                    content: oo_schema::RichText {
                        text: "审计文档页眉".into(),
                        runs: vec![],
                    },
                }],
            },
            first_page: None,
            even_pages: None,
        }),
        footer: Some(oo_schema::DocumentHeaderFooter {
            default: oo_schema::HeaderFooterContent {
                segments: vec![oo_schema::HeaderFooterSegment::PageNumber],
            },
            first_page: None,
            even_pages: None,
        }),
        page_numbering: Some(oo_schema::DocumentPageNumbering {
            start_at: 1,
            format: oo_schema::PageNumberFormat::Decimal,
        }),
    }];

    let bytes = oo_docx::write_docx(&original).unwrap();
    let xml = document_xml(&bytes);
    assert!(
        xml.contains("<w:headerReference"),
        "sectPr 必须引用页眉部件：{xml}"
    );
    assert!(
        xml.contains("<w:footerReference"),
        "sectPr 必须引用页脚部件：{xml}"
    );

    let imported = oo_docx::parse_docx(&bytes, "header-roundtrip").unwrap();
    let section = imported
        .page_semantics
        .sections
        .last()
        .expect("导入后应当保留一节");
    let header_text = section
        .header
        .as_ref()
        .map(|header| {
            header
                .default
                .segments
                .iter()
                .map(|segment| match segment {
                    oo_schema::HeaderFooterSegment::Text { content } => content.text.clone(),
                    oo_schema::HeaderFooterSegment::PageNumber => "PAGE".into(),
                    oo_schema::HeaderFooterSegment::PageCount => "NUMPAGES".into(),
                })
                .collect::<String>()
        })
        .unwrap_or_default();
    assert_eq!(header_text, "审计文档页眉");
    let footer_kinds: Vec<_> = section
        .footer
        .as_ref()
        .map(|footer| {
            footer
                .default
                .segments
                .iter()
                .map(|segment| matches!(segment, oo_schema::HeaderFooterSegment::PageNumber))
                .collect()
        })
        .unwrap_or_default();
    assert_eq!(footer_kinds, vec![true], "页脚的页码字段应当读回");
}

#[test]
fn minimal_document_yields_one_paragraph() {
    let doc = parse("minimal.docx");
    assert_eq!(doc.root.len(), 1);
    assert_eq!(text(roots(&doc)[0]), "Hello, World!");
    doc.validate().unwrap();
}

#[test]
fn sample_document_has_a_valid_block_tree() {
    let doc = parse("sample.docx");
    doc.validate().expect("canonical DocumentModel 应通过校验");
    assert_eq!(doc.root.len(), 7);
    assert_eq!(doc.blocks.len(), 7);
    assert!(matches!(
        doc.blocks[0].kind,
        DocumentBlockKind::Heading { level: 1 }
    ));
    assert_eq!(text(&doc.blocks[1]), "普通文本，加粗，斜体，红色下划线。");
    assert_eq!(
        doc.blocks[0].presentation.align,
        oo_schema::BlockAlignment::Center
    );
    let wire = serde_json::to_value(&doc.blocks[0]).unwrap();
    assert!(wire.get("attrs").is_none());
    assert!(wire.get("payload").is_none());
    assert_eq!(wire["data"]["type"], "none");
}

#[test]
fn run_style_carries_direct_formatting() {
    let doc = parse("sample.docx");
    let block = roots(&doc)[1];
    let content = block.content.as_ref().unwrap();
    let bold_at = content.text.chars().position(|c| c == '加').unwrap();
    let bold = content
        .runs
        .iter()
        .find(|run| run.start <= bold_at && bold_at < run.end)
        .unwrap();
    assert!(bold.style.bold);
    let italic_at = content.text.chars().position(|c| c == '斜').unwrap();
    let italic = content
        .runs
        .iter()
        .find(|run| run.start <= italic_at && italic_at < run.end)
        .unwrap();
    assert!(italic.style.italic);
    let colored_at = content.text.chars().position(|c| c == '红').unwrap();
    let colored = content
        .runs
        .iter()
        .find(|run| run.start <= colored_at && colored_at < run.end)
        .unwrap();
    assert!(colored.style.underline);
    assert_eq!(colored.style.color.as_deref(), Some("#C00000"));
}

#[test]
fn named_and_direct_paragraph_presentation_is_resolved() {
    let doc = parse("sample.docx");
    let heading = &roots(&doc)[0].presentation;
    assert_eq!(heading.align, oo_schema::BlockAlignment::Center);
    let heading_run = roots(&doc)[0].content.as_ref().unwrap().runs[0]
        .style
        .clone();
    assert!(heading_run.bold);
    assert_eq!(heading_run.font_size, Some(16.0));
    assert_eq!(heading_run.color.as_deref(), Some("#2F5496"));

    let right = &roots(&doc)[2].presentation;
    assert_eq!(right.align, oo_schema::BlockAlignment::Right);
    assert_eq!(
        roots(&doc)[2].content.as_ref().unwrap().runs[0]
            .style
            .font_size,
        Some(14.0)
    );
}

#[test]
fn paragraph_spacing_and_indent_are_in_typed_presentation() {
    let doc = parse("sample.docx");
    let style = &roots(&doc)[3].presentation;
    assert_eq!(style.indent_start, 0.);
    assert_eq!(style.indent_end, 0.0);
    assert_eq!(
        style.spacing_after,
        oo_schema::ParagraphSpacing::Pixels(8.0 * 4.0 / 3.0)
    );
    assert_eq!(style.line_height, oo_schema::LineHeight::Multiple(1.15));
}

#[test]
fn soft_break_stays_inside_rich_text() {
    let doc = parse("sample.docx");
    assert_eq!(
        text(roots(&doc)[6]),
        "末段：空段落之后应当仍然正确排版。\n软换行之后的内容。"
    );
}

#[test]
fn section_properties_define_page_setup() {
    let doc = parse("sample.docx");
    let page = doc.page_setup.clone().unwrap();
    assert!((page.width - 595.3).abs() < 0.1);
    assert!((page.height - 841.9).abs() < 0.1);
    assert_eq!(page.margin_left, 72.0);
    assert_eq!(page.margin_top, 72.0);
    assert_eq!(doc.page_semantics.sections.len(), 1);
    assert_eq!(
        doc.page_semantics.sections[0].page_setup.as_ref(),
        Some(&page)
    );
}

#[test]
fn page_numbering_round_trips_through_section_properties() {
    let mut doc = parse("sample.docx");
    let section = doc.page_semantics.sections.first_mut().expect("section");
    section.page_numbering = Some(DocumentPageNumbering {
        start_at: 3,
        format: PageNumberFormat::LowerRoman,
    });
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let roundtrip = oo_docx::parse_docx(&bytes, "page-numbering").unwrap();
    let numbering = roundtrip.page_semantics.sections[0]
        .page_numbering
        .as_ref()
        .expect("page numbering");
    assert_eq!(numbering.start_at, 3);
    assert_eq!(numbering.format, PageNumberFormat::LowerRoman);
}

#[test]
fn run_intervals_are_contiguous_and_ordered() {
    for block in roots(&parse("sample.docx")) {
        let Some(content) = &block.content else {
            continue;
        };
        let mut cursor = 0usize;
        for run in &content.runs {
            assert!(run.start >= cursor);
            assert!(run.end > run.start);
            cursor = run.end;
        }
        assert!(cursor <= content.text.chars().count());
    }
}

#[test]
fn non_docx_input_is_rejected_without_panicking() {
    let err = oo_docx::parse_docx(b"this is not a zip archive", "x").unwrap_err();
    assert!(matches!(err, oo_docx::DocxError::Zip(_)), "实际错误：{err}");
}

#[test]
fn docx_media_relationships_become_stable_image_assets() {
    let (bytes, image) = image_docx_fixture();
    let imported = oo_docx::parse_docx_with_assets(&bytes, "image-doc").unwrap();
    imported.document.validate().unwrap();
    assert_eq!(imported.assets.len(), 1);
    assert_eq!(imported.assets[0].bytes, image);
    assert_eq!(imported.assets[0].content_type, "image/png");
    assert_eq!(imported.assets[0].file_name, "image1.png");
    let expected = format!("docx-{}", hex::encode(Sha256::digest(&image)));
    assert_eq!(imported.assets[0].asset_id, expected);
    let image_block = imported
        .document
        .blocks
        .iter()
        .find(|block| matches!(block.kind, DocumentBlockKind::Image))
        .unwrap();
    assert!(matches!(
        &image_block.data,
        oo_schema::BlockData::Image(image) if image.asset_id == expected
    ));
}

#[test]
fn exported_docx_roundtrips_image_asset_relationships() {
    let (bytes, _) = image_docx_fixture();
    let imported = oo_docx::parse_docx_with_assets(&bytes, "image-doc").unwrap();
    let exported = oo_docx::write_docx_with_assets(&imported.document, &imported.assets).unwrap();
    let roundtrip = oo_docx::parse_docx_with_assets(&exported, "roundtrip-image").unwrap();
    assert_eq!(roundtrip.assets.len(), 1);
    assert_eq!(roundtrip.assets[0].bytes, imported.assets[0].bytes);
    assert!(roundtrip
        .document
        .blocks
        .iter()
        .any(|block| matches!(block.data, oo_schema::BlockData::Image(_))));
}

#[test]
fn root_picture_geometry_alt_and_block_count_survive_repeated_word_exports() {
    use oo_schema::{BlockData, ImagePlacement, ImageSize};
    let (bytes, _) = image_docx_fixture();
    let mut imported = oo_docx::parse_docx_with_assets(&bytes, "source").unwrap();
    let BlockData::Image(image) = &mut imported.document.blocks[1].data else {
        panic!()
    };
    image.alt = "图例 & <说明>🙂".into();
    image.size = ImageSize {
        width: Some(96.),
        height: Some(48.),
        ..Default::default()
    };
    image.placement = ImagePlacement {
        wrap_side: None,
        offset_x: 32.,
        offset_y: 16.,
    };
    let expected = image.clone();
    for _ in 0..3 {
        let docx = oo_docx::write_docx_with_assets(&imported.document, &imported.assets).unwrap();
        let xml = document_xml(&docx);
        assert!(xml.contains(r#"<wp:extent cx="914400" cy="457200"/>"#));
        assert!(xml.contains(r#"descr="图例 &amp; &lt;说明&gt;🙂""#));
        assert!(xml.contains(r#"<w:spacing w:before="240""#));
        assert!(xml.contains(r#"<w:ind w:left="480""#));
        imported = oo_docx::parse_docx_with_assets(&docx, "again").unwrap();
        assert_eq!(imported.document.root.len(), 2);
        let blocks = roots(&imported.document);
        assert_eq!(blocks[0].content.as_ref().unwrap().text, "before");
        assert_eq!(blocks[1].data, BlockData::Image(expected.clone()));
    }
}

#[test]
fn wrapped_body_picture_exports_native_square_anchor_and_restores_its_side() {
    use oo_schema::{BlockData, ImagePlacement, ImageWrapSide};
    for (side, text, x) in [
        (ImageWrapSide::Left, "right", 32.),
        (ImageWrapSide::Right, "left", 0.),
    ] {
        let (bytes, _) = image_docx_fixture();
        let mut imported = oo_docx::parse_docx_with_assets(&bytes, "wrap").unwrap();
        let BlockData::Image(image) = &mut imported.document.blocks[1].data else {
            panic!()
        };
        image.placement = ImagePlacement {
            wrap_side: Some(side),
            offset_x: x,
            offset_y: 16.,
        };
        image.alt = "图文 & 环绕".into();
        let expected = image.placement.clone();
        for _ in 0..2 {
            let bytes =
                oo_docx::write_docx_with_assets(&imported.document, &imported.assets).unwrap();
            let xml = document_xml(&bytes);
            assert!(xml.contains(&format!(r#"<wp:wrapSquare wrapText="{text}"/>"#)));
            assert!(!xml.contains("<wp:inline>"));
            imported = oo_docx::parse_docx_with_assets(&bytes, "again").unwrap();
            let blocks = roots(&imported.document);
            assert_eq!(blocks.len(), 2);
            let BlockData::Image(image) = &blocks[1].data else {
                panic!()
            };
            assert_eq!(image.placement, expected);
            assert_eq!(image.alt, "图文 & 环绕");
        }
    }
}

#[test]
fn picture_only_document_has_one_editable_tail_after_each_import() {
    let (bytes, _) = image_docx_fixture();
    let mut imported = oo_docx::parse_docx_with_assets(&bytes, "only-picture").unwrap();
    imported.document.root.remove(0);
    imported.document.blocks.remove(0);
    for _ in 0..3 {
        let docx = oo_docx::write_docx_with_assets(&imported.document, &imported.assets).unwrap();
        imported = oo_docx::parse_docx_with_assets(&docx, "again").unwrap();
        let blocks = roots(&imported.document);
        assert_eq!(blocks.len(), 2);
        assert_eq!(blocks[0].kind, DocumentBlockKind::Image);
        assert_eq!(blocks[1].kind, DocumentBlockKind::Paragraph);
        assert!(blocks[1].content.as_ref().unwrap().text.is_empty());
    }
}

#[test]
fn exported_docx_reports_missing_or_unsupported_image_assets() {
    let (bytes, _) = image_docx_fixture();
    let imported = oo_docx::parse_docx_with_assets(&bytes, "image-doc").unwrap();
    let missing = oo_docx::write_docx_with_assets(&imported.document, &[]).unwrap_err();
    assert!(matches!(missing, oo_docx::DocxError::MissingAsset(_)));

    let mut unsupported = imported.assets[0].clone();
    unsupported.content_type = "video/mp4".into();
    let error = oo_docx::write_docx_with_assets(&imported.document, &[unsupported]).unwrap_err();
    assert!(matches!(error, oo_docx::DocxError::UnsupportedMedia(_)));
}

#[test]
fn exported_document_roundtrips_text_and_formatting() {
    let original = parse("sample.docx");
    let bytes = oo_docx::write_docx(&original).expect("导出失败");
    let roundtrip = oo_docx::parse_docx(&bytes, "roundtrip").expect("导出的 docx 无法重新导入");
    roundtrip
        .validate()
        .expect("导出后的模型应通过 schema 校验");
    assert_eq!(roundtrip.plain_text(), original.plain_text());
    let original_run = roots(&original)[1]
        .content
        .as_ref()
        .unwrap()
        .runs
        .iter()
        .find(|run| run.style.bold)
        .unwrap();
    let roundtrip_run = roots(&roundtrip)[1]
        .content
        .as_ref()
        .unwrap()
        .runs
        .iter()
        .find(|run| run.style.bold)
        .unwrap();
    assert_eq!(original_run.start, roundtrip_run.start);
    assert_eq!(original_run.end, roundtrip_run.end);
    assert_eq!(
        roots(&original)[3].presentation.line_height,
        roots(&roundtrip)[3].presentation.line_height
    );
}

#[test]
fn zip_without_document_part_is_reported() {
    let mut buf = Vec::new();
    {
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(&mut buf));
        zip.start_file::<_, ()>("hello.txt", Default::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, b"hi").unwrap();
        zip.finish().unwrap();
    }
    let err = oo_docx::parse_docx(&buf, "x").unwrap_err();
    assert!(
        matches!(err, oo_docx::DocxError::MissingPart(_)),
        "实际错误：{err}"
    );
}

#[test]
fn export_reports_semantic_losses_instead_of_dropping_them_silently() {
    let mut document = parse("minimal.docx");
    let text = |text: &str| {
        Some(oo_schema::RichText {
            text: text.to_string(),
            runs: Vec::new(),
        })
    };
    let make_block = |id: &str,
                      kind: &oo_schema::DocumentBlockKind,
                      content: &str|
     -> oo_schema::DocumentBlock {
        let kind = kind.clone();
        oo_schema::DocumentBlock {
            id: id.to_string(),
            kind: kind.clone(),
            presentation: Default::default(),
            content: text(content),
            children: Vec::new(),
            data: match kind {
                oo_schema::DocumentBlockKind::Todo => {
                    oo_schema::BlockData::Todo(oo_schema::TodoBlock { checked: true })
                }
                oo_schema::DocumentBlockKind::Link => {
                    oo_schema::BlockData::Link(oo_schema::LinkBlock {
                        url: "https://example.com".into(),
                    })
                }
                _ => oo_schema::BlockData::None,
            },
        }
    };
    let kinds: Vec<(&str, oo_schema::DocumentBlockKind, &str)> = vec![
        ("todo-1", oo_schema::DocumentBlockKind::Todo, "买牛奶"),
        ("link-1", oo_schema::DocumentBlockKind::Link, "示例链接"),
        ("callout-1", oo_schema::DocumentBlockKind::Callout, "注意"),
        ("page-1", oo_schema::DocumentBlockKind::Page, ""),
        ("cols-1", oo_schema::DocumentBlockKind::Columns, ""),
    ];
    for (id, kind, content) in &kinds {
        document.blocks.push(make_block(id, kind, content));
        document.root.push(id.to_string());
    }
    document.blocks.push(oo_schema::DocumentBlock {
        id: "file".into(),
        kind: oo_schema::DocumentBlockKind::Attachment,
        presentation: Default::default(),
        content: None,
        children: vec![],
        data: oo_schema::BlockData::Attachment(oo_schema::AttachmentBlock {
            asset_id: "asset-file".into(),
            file_name: "报价单 & 说明.pdf".into(),
            size: 30,
        }),
    });
    document.root.push("file".into());
    document.validate().expect("测试模型应通过 schema 校验");

    let exported = oo_docx::write_docx_with_report(&document, &[]).expect("导出失败");
    assert!(!exported.loss_report.is_empty());
    assert_eq!(
        exported.loss_report.header_summary().as_deref(),
        Some("todoState:1,linkTarget:1,calloutStyle:1,structuralContainer:2,attachmentBinary:1")
    );
    // Text content survives every approximation.
    let roundtrip = oo_docx::parse_docx(&exported.bytes, "loss-roundtrip").unwrap();
    assert!(roundtrip.plain_text().contains("买牛奶"));
    assert!(roundtrip.plain_text().contains("示例链接"));
    assert!(roundtrip.plain_text().contains("报价单 & 说明.pdf"));

    // Native tables now retain their grid instead of being rejected or flattened.
    let mut with_table = parse("minimal.docx");
    with_table
        .blocks
        .push(make_block("tbl", &oo_schema::DocumentBlockKind::Table, ""));
    with_table.root.push("tbl".into());
    // A table block requires table data; reuse the parser's own model instead of
    // hand-building it: flip an existing paragraph's data would fail validate(),
    // so assert via the dedicated error path using a synthetic table payload.
    with_table.blocks.last_mut().unwrap().data = {
        use oo_schema::TableRange;
        use oo_schema::{TableBlock, TableCell, TableColumn, TableRow};
        oo_schema::BlockData::Table(TableBlock {
            columns: vec![TableColumn {
                id: "c1".into(),
                width: None,
            }],
            rows: vec![TableRow {
                id: "r1".into(),
                height: None,
                cells: vec![TableCell {
                    images: Vec::new(),
                    id: "cell-1".into(),
                    content: text("cell").unwrap(),
                    style: Default::default(),
                }],
            }],
            merged_ranges: Vec::<TableRange>::new(),
        })
    };
    let exported = oo_docx::write_docx_with_assets(&with_table, &[]).unwrap();
    let imported = oo_docx::parse_docx(&exported, "table-roundtrip").unwrap();
    assert!(imported.blocks.iter().any(|block| matches!(&block.data, oo_schema::BlockData::Table(table) if table.rows[0].cells[0].content.text == "cell")));
}

/// 取出导出包里的 `word/document.xml`，让断言能直接落在 OOXML 上。
fn document_xml(bytes: &[u8]) -> String {
    use std::io::Read;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("导出包应当是可读的 zip");
    let mut entry = archive
        .by_name("word/document.xml")
        .expect("导出包应当包含 word/document.xml");
    let mut xml = String::new();
    entry.read_to_string(&mut xml).unwrap();
    xml
}

#[test]
fn shading_survives_independently_of_named_and_custom_highlights() {
    let mut model = parse("sample.docx");
    let values = [None, Some("#ffff00"), Some("#0fc6c2"), Some("#800080")];
    let mut n = 0;
    for block in &mut model.blocks {
        if let Some(content) = &mut block.content {
            for run in &mut content.runs {
                run.style.shading = Some(oo_schema::Color::new("rgb(17, 34, 51)").unwrap());
                run.style.highlight = values[n % 4].map(|v| oo_schema::Color::new(v).unwrap());
                n += 1;
            }
        }
    }
    assert!(n >= 4);
    let bytes = oo_docx::write_docx(&model).unwrap();
    let xml = document_xml(&bytes);
    assert!(xml.contains(r#"<w:shd w:val="clear" w:color="auto" w:fill="112233"/>"#));
    assert!(xml.contains(r#"<w:highlight w:val="darkMagenta"/>"#));
    assert!(xml.contains(r##"ab:highlight="#0fc6c2" ab:shading="#112233""##));
    let result = oo_docx::parse_docx(&bytes, "layers").unwrap();
    let mut index = 0;
    for run in result
        .blocks
        .iter()
        .filter_map(|b| b.content.as_ref())
        .flat_map(|c| &c.runs)
    {
        assert_eq!(run.style.shading.as_deref(), Some("#112233"));
        assert_eq!(run.style.highlight.as_deref(), values[index % 4]);
        index += 1;
    }
    assert_eq!(index, n);
}

#[test]
fn arbitrary_highlight_colours_survive_a_docx_round_trip() {
    // `w:highlight` 只接受 Word 的十六种具名颜色，编辑器的调色板颜色过去会在
    // 导出时被直接丢弃。其余颜色必须写成 `w:shd` 并能在导入时读回。
    let mut original = parse("sample.docx");
    let colours = ["#0fc6c2", "#fadc19", "#722ed1", "#ffff00"];
    let mut index = 0usize;
    for block in &mut original.blocks {
        if let Some(content) = &mut block.content {
            for run in &mut content.runs {
                run.style.highlight = Some(
                    oo_schema::Color::new(colours[index % colours.len()])
                        .expect("测试用的颜色必须是合法 token"),
                );
                index += 1;
            }
        }
    }
    assert!(index >= colours.len(), "fixture 应当包含足够的文本 run");

    let bytes = oo_docx::write_docx(&original).unwrap();
    let xml = document_xml(&bytes);
    assert!(
        xml.contains("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"0fc6c2\" "),
        "调色板高亮必须写成 w:shd：{xml}"
    );
    assert!(
        xml.contains("<w:highlight w:val=\"yellow\"/>"),
        "Word 具名颜色仍然用 w:highlight：{xml}"
    );

    let imported = oo_docx::parse_docx(&bytes, "highlight-roundtrip").unwrap();
    let imported_colours: Vec<String> = imported
        .blocks
        .iter()
        .filter_map(|block| block.content.as_ref())
        .flat_map(|content| &content.runs)
        .filter_map(|run| {
            run.style
                .highlight
                .as_ref()
                .map(|colour| colour.as_str().to_string())
        })
        .collect();
    assert_eq!(imported_colours.len(), index, "每个 run 的高亮都应当导出");
    for colour in &imported_colours {
        assert!(
            colours.contains(&colour.as_str()),
            "导出导入后出现了意外的颜色 {colour}"
        );
    }
}

#[test]
fn shading_fill_parses_hex_and_rejects_placeholders() {
    use oo_docx::parse_shading_fill;
    assert_eq!(parse_shading_fill("0fc6c2").as_deref(), Some("#0fc6c2"));
    assert_eq!(parse_shading_fill("#FADC19").as_deref(), Some("#fadc19"));
    assert_eq!(parse_shading_fill("auto"), None);
    assert_eq!(parse_shading_fill(""), None);
}

#[test]
fn real_word_headings_indents_numbering_toc_and_borders_import_faithfully() {
    let styles = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:eastAsia="宋体;汉仪书宋二KW"/><w:sz w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="2"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="11">
    <w:name w:val="营业厅1"/><w:basedOn w:val="Heading1"/>
    <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr><w:ind w:start="284" w:hanging="284"/><w:outlineLvl w:val="9"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="23">
    <w:name w:val="营业厅2"/><w:basedOn w:val="Heading2"/>
    <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr><w:outlineLvl w:val="9"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC">
    <w:name w:val="TOC 标题"/><w:basedOn w:val="Heading1"/>
    <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr><w:outlineLvl w:val="9"/></w:pPr>
  </w:style>
</w:styles>"#;

    let numbering = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="2"><w:numFmt w:val="none"/><w:lvlText w:val=""/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="3">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="4">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:start="420" w:hanging="420"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>
  <w:num w:numId="4"><w:abstractNumId w:val="4"/></w:num>
</w:numbering>"#;

    let document = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="TOC"/></w:pPr><w:r><w:t>目录</w:t></w:r></w:p>
    <w:sdt>
      <w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>
      <w:sdtContent><w:p><w:r><w:t>stale toc</w:t></w:r></w:p></w:sdtContent>
    </w:sdt>
    <w:p><w:pPr><w:pStyle w:val="11"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:bookmarkStart w:id="0" w:name="__RefHeading___Toc1"/><w:r><w:t>测试简介</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="23"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr><w:bookmarkStart w:id="1" w:name="__RefHeading___Toc2"/><w:r><w:t>测试环境</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>场景一</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>测试结论</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/><w:ind w:start="420" w:end="0"/></w:pPr><w:r><w:t>根据测试结果显示通过。</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/><w:ind w:firstLineChars="200" w:start="0"/></w:pPr><w:r><w:t>首行缩进两字符。</w:t></w:r></w:p>
    <w:tbl>
      <w:tblGrid><w:gridCol w:w="1920"/><w:gridCol w:w="6608"/></w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcBorders><w:top w:val="single" w:sz="4" w:color="000000"/><w:start w:val="single" w:sz="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:color="000000"/><w:end w:val="single" w:sz="4" w:color="000000"/></w:tcBorders></w:tcPr>
          <w:p><w:pPr><w:rPr><w:highlight w:val="yellow"/></w:rPr></w:pPr><w:r><w:t>软件运行环境</w:t></w:r></w:p>
        </w:tc>
        <w:tc><w:p><w:r><w:t>Jdk 1.8</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"#;

    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        ("word/document.xml", document.as_bytes()),
        ("word/styles.xml", styles.as_bytes()),
        ("word/numbering.xml", numbering.as_bytes()),
    ] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(content).unwrap();
    }
    let bytes = archive.finish().unwrap().into_inner();
    let imported = oo_docx::parse_docx_with_assets(&bytes, "fidelity").unwrap();
    imported.document.validate().unwrap();
    assert!(
        imported.loss_report.is_empty(),
        "parsed numbering.xml must not report listNumbering losses: {:?}",
        imported.loss_report
    );

    let blocks = roots(&imported.document);
    // [0] TOC title stays paragraph
    assert!(matches!(blocks[0].kind, DocumentBlockKind::Paragraph));
    // [1] TOC SDT becomes canonical oo.toc block
    assert!(matches!(
        &blocks[1].kind,
        DocumentBlockKind::Extension { type_id } if type_id == "oo.toc"
    ));
    // [2] custom style '11' basedOn Heading1 -> Heading 1 with prefix "1. " and indent_start == 0
    assert!(matches!(
        blocks[2].kind,
        DocumentBlockKind::Heading { level: 1 }
    ));
    assert_eq!(text(blocks[2]), "1. 测试简介");
    assert_eq!(blocks[2].presentation.indent_start, 0.);
    // [3] custom style '23' basedOn Heading2 -> Heading 2 with prefix "1.1. "
    assert!(matches!(
        blocks[3].kind,
        DocumentBlockKind::Heading { level: 2 }
    ));
    assert_eq!(text(blocks[3]), "1.1. 测试环境");
    // [4] Heading3 -> Heading 3
    assert!(matches!(
        blocks[4].kind,
        DocumentBlockKind::Heading { level: 3 }
    ));
    assert_eq!(text(blocks[4]), "场景一");
    // [5] bullet list item
    assert_eq!(
        blocks[5].presentation.list,
        Some(oo_schema::ListPresentation {
            continue_previous: false,
            levels: None,
            marker: None,
            kind: oo_schema::ListKind::Bullet,
            level: 0,
        })
    );
    // [6] start="420" (21pt) -> indent_start == 21/18 (no quantization)
    assert_eq!(blocks[6].presentation.indent_start, 21. / 18.);
    assert_eq!(blocks[6].presentation.first_line_indent, 0.0);
    // Font fallback chain "宋体;汉仪书宋二KW" sanitized to "宋体"
    assert_eq!(
        blocks[6].content.as_ref().unwrap().runs[0]
            .style
            .font_family
            .as_deref(),
        Some("宋体")
    );
    // [7] firstLineChars="200" -> 2.0em
    assert_eq!(blocks[7].presentation.indent_start, 0.);
    assert!((blocks[7].presentation.first_line_indent - 2.0).abs() < 1e-4);
    // [8] table: pPr/rPr yellow highlight does NOT leak onto run, start/end borders preserved
    let oo_schema::BlockData::Table(table) = &blocks[8].data else {
        panic!("expected table block");
    };
    let cell0 = &table.rows[0].cells[0];
    assert_eq!(cell0.content.runs[0].style.highlight, None);
    assert!(cell0.style.borders.left.is_some());
    assert!(cell0.style.borders.right.is_some());
}

#[test]
fn native_lists_round_trip_markers_levels_and_restart_after_plain_or_different_styles() {
    use oo_schema::{ListKind::*, ListMarker::*, ListPresentation};
    let mut doc = parse("minimal.docx");
    let mut template = doc.blocks[0].clone();
    doc.blocks.clear();
    doc.root.clear();
    template.children.clear();
    let entries = [
        (Ordered, Some(UpperAlpha), 0),
        (Ordered, Some(Chinese), 1),
        (Ordered, Some(Chinese), 1),
        (Ordered, Some(UpperAlpha), 0),
        (Ordered, Some(DecimalParen), 0),
        (Ordered, Some(DecimalParentheses), 0),
        (Ordered, Some(ChineseParentheses), 0),
        (Ordered, Some(LowerAlpha), 0),
        (Ordered, Some(Circled), 0),
        (Ordered, None, 0),
        (Bullet, None, 0),
        (Bullet, Some(Circle), 0),
        (Bullet, Some(Square), 0),
        (Bullet, Some(Diamond), 0),
        (Bullet, Some(Arrow), 0),
        (Bullet, Some(Check), 0),
        (Bullet, Some(Star), 0),
        (Bullet, Some(Dash), 0),
        (Ordered, Some(UpperAlpha), 0),
        (Bullet, None, 0),
        (Ordered, Some(UpperAlpha), 0),
    ];
    for (i, (kind, marker, level)) in entries.into_iter().enumerate() {
        let mut block = template.clone();
        block.id = format!("item-{i}");
        block.presentation.list = (i != 19).then_some(ListPresentation {
            continue_previous: false,
            levels: None,
            kind,
            marker,
            level,
        });
        block.content = Some(oo_schema::RichText {
            text: format!("text-{i}"),
            runs: vec![],
        });
        doc.root.push(block.id.clone());
        doc.blocks.push(block);
    }
    let bytes = oo_docx::write_docx(&doc).unwrap();
    use std::io::Read;
    let mut package = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let mut numbering = String::new();
    package
        .by_name("word/numbering.xml")
        .unwrap()
        .read_to_string(&mut numbering)
        .unwrap();
    assert_eq!(numbering.matches("<w:num w:numId=").count(), 18);
    assert_eq!(
        numbering.matches(r#"<w:startOverride w:val="1"/>"#).count(),
        18
    );
    assert!(numbering.contains(r#"<w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/>"#));
    let imported = oo_docx::parse_docx(&bytes, "lists").unwrap();
    assert_eq!(imported.blocks.len(), entries.len());
    for (a, b) in doc.blocks.iter().zip(imported.blocks.iter()) {
        assert_eq!(a.presentation.list, b.presentation.list, "{}", a.id);
        assert_eq!(text(a), text(b));
    }
    let html = oo_document::export::export_html(&imported, "lists");
    let plain = oo_document::export::export_plain_text(&imported);
    for (i, marker) in [
        "A.",
        "一、",
        "二、",
        "B.",
        "1)",
        "(1)",
        "（一）",
        "a.",
        "①",
        "1.",
        "●",
        "○",
        "■",
        "◆",
        "➢",
        "✓",
        "★",
        "—",
        "A.",
        "",
        "A.",
    ]
    .into_iter()
    .enumerate()
    {
        let line = format!("{marker} text-{i}");
        let paragraph = html
            .lines()
            .find(|line| line.contains(&format!(">text-{i}<")))
            .unwrap();
        let visible = paragraph
            .split('<')
            .filter_map(|part| part.split_once('>').map(|(_, text)| text))
            .collect::<String>();
        assert_eq!(visible, line.trim());
        assert!(plain.contains(line.trim()));
    }
    let plan = oo_document::lists::positions(&imported);
    assert_eq!(
        plan[imported.root[0].as_str()].first,
        plan[imported.root[3].as_str()].first
    );
    assert_ne!(
        plan[imported.root[18].as_str()].first,
        plan[imported.root[20].as_str()].first
    );
}

#[test]
fn editable_outline_keeps_ancestors_native_typography_and_escapes_text() {
    let mut doc = parse("minimal.docx");
    let template = doc.blocks[0].clone();
    doc.blocks.clear();
    doc.root.clear();
    let mut levels:Vec<_>=(1..=9).map(|i|serde_json::json!({"format":"decimal","pattern":format!("%{i}."),"start":1,"indent":336*(i-1),"textIndent":336*i,"legal":false,"align":"left","suffix":"tab","bold":false,"italic":false})).collect();
    levels[0]["pattern"] = "第%1章".into();
    levels[0]["format"] = "chineseCounting".into();
    levels[1] = serde_json::json!({"format":"upperRoman","pattern":"<%1&%2>","start":4,"legal":false,"align":"right","suffix":"tab","tab":700,"indent":215,"textIndent":680,"font":"宋体","color":"#123456","sizePt":14,"bold":true,"italic":true});
    for (i, depth) in [0, 1, 1, 0, 1].into_iter().enumerate() {
        let mut block = template.clone();
        block.children.clear();
        block.id = format!("x{i}");
        block.presentation.list = Some(
            serde_json::from_value(
                serde_json::json!({"level":depth,"kind":"ordered","levels":levels}),
            )
            .unwrap(),
        );
        doc.root.push(block.id.clone());
        doc.blocks.push(block);
    }
    let data = oo_docx::write_docx(&doc).unwrap();
    let copy = oo_docx::parse_docx(&data, "numbered").unwrap();
    assert_eq!(copy.blocks.len(), 5);
    let positions = oo_document::lists::positions(&copy);
    for ((a, b), label) in doc.blocks.iter().zip(copy.blocks.iter()).zip([
        "第一章",
        "<一&IV>",
        "<一&V>",
        "第二章",
        "<二&IV>",
    ]) {
        assert_eq!(a.presentation.list, b.presentation.list);
        assert_eq!(text(a), text(b));
        assert_eq!(positions[b.id.as_str()].label(), label);
    }
    let html = oo_document::export::export_html(&copy, "numbered");
    assert!(html.contains("&lt;一&amp;IV&gt;") && html.contains("color:#123456"));
}

#[test]
fn normal_and_complex_script_sizes_cascade_independently_in_either_xml_order() {
    // LibreOffice writes 22 and 20 half-points respectively into Normal.
    let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
          <w:rPr><w:sz w:val="22"/><w:szCs w:val="20"/></w:rPr>
        </w:style></w:styles>"#;
    let body = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>
          <w:r><w:t>甲A🙂عَب乙</w:t></w:r>
          <w:r><w:rPr><w:szCs w:val="34"/><w:sz w:val="26"/></w:rPr><w:t>丙א</w:t></w:r>
          <w:r><w:rPr><w:szCs w:val="30"/></w:rPr><w:t>丁א</w:t></w:r>
          <w:r><w:rPr><w:cs/><w:szCs w:val="32"/></w:rPr><w:t>AB</w:t></w:r>
          <w:r><w:rPr><w:rtl/><w:szCs w:val="36"/></w:rPr><w:t>12</w:t></w:r>
        </w:p></w:body></w:document>"#;
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, xml) in [("word/document.xml", body), ("word/styles.xml", styles)] {
        archive
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        archive.write_all(xml.as_bytes()).unwrap();
    }
    let doc = oo_docx::parse_docx(&archive.finish().unwrap().into_inner(), "sizes").unwrap();
    let check = |doc: &DocumentModel| {
        let content = doc.blocks[0].content.as_ref().unwrap();
        assert_eq!(content.text, "甲A🙂عَب乙丙א丁אAB12");
        assert_eq!(
            content
                .runs
                .iter()
                .map(|r| (r.start, r.end, r.style.font_size.unwrap()))
                .collect::<Vec<_>>(),
            [
                (0, 3, 11.0),
                (3, 6, 10.0),
                (6, 7, 11.0),
                (7, 8, 13.0),
                (8, 9, 17.0),
                (9, 10, 11.0),
                (10, 11, 15.0),
                (11, 13, 16.0),
                (13, 15, 18.0)
            ]
        );
    };
    check(&doc);
    let copy = oo_docx::write_docx(&doc).unwrap();
    assert!(document_xml(&copy).contains(r#"<w:sz w:val="34"/><w:szCs w:val="34"/>"#));
    check(&oo_docx::parse_docx(&copy, "again").unwrap());
}

#[test]
fn run_opacity_round_trips_across_named_and_custom_colors() {
    let mut model = parse("sample.docx");
    let choices = [Some("#ffff0080"), Some("#abcdef00"), None];
    for (i, run) in model
        .blocks
        .iter_mut()
        .filter_map(|b| b.content.as_mut())
        .flat_map(|c| &mut c.runs)
        .enumerate()
    {
        run.style.color = Some(oo_schema::Color::new("#1248").unwrap());
        run.style.underline = true;
        run.style.underline_color = Some(oo_schema::Color::new("rgba(51, 102, 153, 0.5)").unwrap());
        run.style.shading = Some(oo_schema::Color::new("#ffeeddcc").unwrap());
        run.style.highlight = choices[i % 3].map(|v| oo_schema::Color::new(v).unwrap());
    }
    let bytes = oo_docx::write_docx(&model).unwrap();
    let xml = document_xml(&bytes);
    assert!(xml.contains(r#"<w:highlight w:val="yellow" "#));
    assert!(xml.contains(r##"ab:highlight="#abcdef00" ab:shading="#ffeeddcc""##));
    let result = oo_docx::parse_docx(&bytes, "translucent").unwrap();
    for (i, run) in result
        .blocks
        .iter()
        .filter_map(|b| b.content.as_ref())
        .flat_map(|c| &c.runs)
        .enumerate()
    {
        assert_eq!(run.style.color.as_deref(), Some("#11224488"));
        assert_eq!(run.style.underline_color.as_deref(), Some("#33669980"));
        assert_eq!(run.style.shading.as_deref(), Some("#ffeeddcc"));
        assert_eq!(run.style.highlight.as_deref(), choices[i % 3]);
    }
}
