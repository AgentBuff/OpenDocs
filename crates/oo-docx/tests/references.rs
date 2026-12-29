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
#[test]
fn font_effects_round_trip_without_rewriting_text() {
    use oo_schema::{Color, FontCaps};
    let mut block = paragraph("p", "Ab🙂cd");
    let content = block.content.as_mut().unwrap();
    for (start, end, caps, double) in [
        (0, 3, FontCaps::SmallCaps, true),
        (3, 5, FontCaps::AllCaps, false),
    ] {
        content.runs.push(InlineRun {
            start,
            end,
            style: InlineStyle {
                font_caps: Some(caps),
                double_strike: double,
                strikethrough: true,
                underline: true,
                underline_color: Some(Color::new("#d34567").unwrap()),
                underline_style: Some(UnderlineStyle::DoubleWavy),
                ..Default::default()
            },
        });
    }
    let doc = DocumentModel {
        root: vec!["p".into()],
        blocks: vec![block],
        ..Default::default()
    };
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let native = xml(&bytes, "word/document.xml");
    for token in [
        "<w:dstrike/>",
        "<w:strike/>",
        "<w:caps/>",
        "<w:smallCaps/>",
        r#"<w:u w:val="wavyDouble" w:color="d34567"/>"#,
    ] {
        assert!(native.contains(token), "{token}");
    }
    let html = oo_document::export::export_html(&doc, "字形");
    for token in [
        "text-decoration-color:#d34567",
        "font-variant-caps:small-caps",
        "text-transform:uppercase",
        "text-decoration-style:double",
        "doubleWavy",
        "Ab🙂",
    ] {
        assert!(html.contains(token), "{token}");
    }
    let imported = oo_docx::parse_docx(&bytes, "back").unwrap();
    let actual = imported.blocks[0].content.as_ref().unwrap();
    assert_eq!(actual.text, "Ab🙂cd");
    assert_eq!(actual.runs.len(), 2);
    for (run, expected) in actual
        .runs
        .iter()
        .zip(&doc.blocks[0].content.as_ref().unwrap().runs)
    {
        assert_eq!((run.start, run.end), (expected.start, expected.end));
        assert_eq!(run.style.underline_color, expected.style.underline_color);
        assert_eq!(run.style.underline_style, expected.style.underline_style);
        assert_eq!(run.style.font_caps, expected.style.font_caps);
        assert_eq!(run.style.double_strike, expected.style.double_strike);
        assert!(run.style.strikethrough);
    }
}

#[test]
fn native_character_metrics_round_trip_with_all_ribbon_underlines() {
    use UnderlineStyle::*;
    let mut block = paragraph("p", "一二三四五六七八");
    let lines = [
        (None, "single"),
        (Some(Double), "double"),
        (Some(Thick), "thick"),
        (Some(DotDash), "dotDash"),
        (Some(DotDotDash), "dotDotDash"),
        (Some(Dotted), "dotted"),
        (Some(Dashed), "dash"),
        (Some(Wavy), "wave"),
    ];
    for (i, (line, _)) in lines.iter().enumerate() {
        block.content.as_mut().unwrap().runs.push(InlineRun {
            start: i,
            end: i + 1,
            style: InlineStyle {
                underline: true,
                underline_style: *line,
                letter_spacing: Some(-1.0),
                char_scale: Some(125),
                ..Default::default()
            },
        });
    }
    let doc = DocumentModel {
        root: vec!["p".into()],
        blocks: vec![block],
        ..Default::default()
    };
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let native = xml(&bytes, "word/document.xml");
    let html = oo_document::export::export_html(&doc, "线型");
    for name in ["thick", "dotDash", "dotDotDash"] {
        assert!(html.contains(&format!(r#"data-underline-style="{name}""#)));
    }
    assert!(native.contains(r#"<w:spacing w:val="-15"/>"#));
    assert!(native.contains(r#"<w:w w:val="125"/>"#));
    let imported = oo_docx::parse_docx(&bytes, "back").unwrap();
    let runs = &imported.blocks[0].content.as_ref().unwrap().runs;
    assert_eq!(runs.len(), lines.len());
    for (i, (line, word)) in lines.iter().enumerate() {
        assert!(native.contains(&format!(r#"<w:u w:val="{word}"/>"#)));
        assert_eq!(runs[i].style.underline_style, *line);
        assert_eq!(runs[i].style.letter_spacing, Some(-1.0));
        assert_eq!(runs[i].style.char_scale, Some(125));
    }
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
        chapter_level: None,
        chapter_separator: None,
        hide_label: false,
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

#[test]
fn toc_round_trip_keeps_outline_filter_and_reference_identity() {
    use oo_document::export::{export_html, export_markdown, export_plain_text};
    for pages in [false, true] {
        let raw = serde_json::json!({"title":"总览 & <索引>","maxLevel":2,"indent":false,"showPageNumbers":pages});
        let mut toc = paragraph("toc", "");
        toc.kind = DocumentBlockKind::Extension {
            type_id: "oo.toc".into(),
        };
        toc.data = BlockData::Extension(BlockExtension {
            type_id: "oo.toc".into(),
            raw: raw.clone(),
        });
        toc.content = None;
        let mut model = model();
        model.blocks[0].kind = DocumentBlockKind::Heading { level: 1 };
        for (id, level) in [("略去", 3), ("下级", 2)] {
            let mut sub = paragraph(id, id);
            sub.kind = DocumentBlockKind::Heading { level };
            model.blocks.push(sub);
            model.root.push(id.into());
        }
        model.blocks.push(toc);
        model.root.insert(0, "toc".into());
        let bytes = oo_docx::write_docx(&model).unwrap();
        let native = xml(&bytes, "word/document.xml");
        let field = native.split("</w:sdt>").next().unwrap();
        assert!(field.contains(r#"TOC \o "1-2" \h"#));
        assert_eq!(field.contains(" PAGEREF "), pages);
        assert_eq!(field.matches("<w:hyperlink ").count(), 2);
        assert!(field.contains("下级") && !field.contains("略去"));
        let result = oo_docx::parse_docx(&bytes, "back").unwrap();
        assert_eq!(result.root.len(), model.root.len());
        let BlockData::Extension(ext) = &result.blocks[0].data else {
            panic!()
        };
        assert_eq!(ext.raw, raw);
        assert_eq!(result.references.bookmarks[0].block_id, result.root[1]);
        assert_eq!(result.references.captions[0].block_id, result.root[2]);
        let html = export_html(&model, "测试");
        let nav = html.split("</nav>").next().unwrap();
        assert!(
            nav.contains("总览 &amp; &lt;索引&gt;")
                && nav.contains("href=\"#target\"")
                && !nav.contains("略去")
        );
        assert!(
            export_markdown(&model).starts_with("## 总览 &amp; &lt;索引&gt;\n\n- 目标\n- 下级\n")
        );
        assert!(export_plain_text(&model).starts_with("总览 & <索引>\n目标\n下级\n"));
    }
}

#[test]
fn section_break_after_directory_and_heading_preserves_numbering_without_phantom_rows() {
    let mut toc = paragraph("contents", "");
    toc.kind = DocumentBlockKind::Extension {
        type_id: "oo.toc".into(),
    };
    toc.data = BlockData::Extension(BlockExtension {
        type_id: "oo.toc".into(),
        raw: serde_json::json!({}),
    });
    toc.content = None;
    let mut model = model();
    model.blocks[0].kind = DocumentBlockKind::Heading { level: 1 };
    model.blocks.push(toc);
    model.root.insert(0, "contents".into());
    for (i, format) in [
        PageNumberFormat::UpperRoman,
        PageNumberFormat::Decimal,
        PageNumberFormat::UpperLetter,
    ]
    .into_iter()
    .enumerate()
    {
        model.page_semantics.sections.push(DocumentSection {
            break_type: None,
            columns: None,
            id: format!("s{i}"),
            start_block_id: model.root[i].clone(),
            page_setup: Some(PageSetup {
                width: 600.0 + i as f32 * 10.0,
                height: 800.0,
                margin_top: 72.0,
                margin_bottom: 72.0,
                grid: None,
                margin_left: 72.0,
                margin_right: 72.0,
            }),
            header: None,
            footer: None,
            page_numbering: Some(DocumentPageNumbering {
                format,
                start_at: i as u32 + 3,
            }),
        });
    }
    let bytes = oo_docx::write_docx(&model).unwrap();
    let native = xml(&bytes, "word/document.xml");
    assert_eq!(native.matches("<w:sectPr>").count(), 3);
    let restored = oo_docx::parse_docx(&bytes, "back").unwrap();
    assert_eq!(restored.root.len(), model.root.len());
    assert_eq!(restored.page_semantics.sections.len(), 3);
    for (i, section) in restored.page_semantics.sections.iter().enumerate() {
        assert_eq!(section.start_block_id, restored.root[i]);
        assert_eq!(
            section.page_numbering,
            model.page_semantics.sections[i].page_numbering
        );
        assert_eq!(
            section.page_setup,
            model.page_semantics.sections[i].page_setup
        );
    }
    assert_eq!(restored.references.bookmarks[0].block_id, restored.root[1]);
    assert_eq!(restored.references.captions[0].block_id, restored.root[2]);
}

#[test]
fn nine_heading_levels_and_quick_styles_round_trip_without_direct_formatting() {
    use oo_document::quick_styles::quick_styles;
    let mut doc = DocumentModel::default();
    for level in 1..=9 {
        let mut block = paragraph(&format!("h{level}"), "章节");
        block.kind = DocumentBlockKind::Heading { level };
        doc.root.push(block.id.clone());
        doc.blocks.push(block);
    }
    for style in quick_styles() {
        let mut block = paragraph(&style.id, &style.label);
        block.presentation.named_style = Some(ParagraphStyleRef {
            name: style.id.clone(),
        });
        doc.root.push(block.id.clone());
        doc.blocks.push(block);
    }
    let html = oo_document::export::export_html(&doc, "测试");
    let markdown = oo_document::export::export_markdown(&doc);
    for text in [html.as_str(), markdown.as_str()] {
        assert!(text.contains(r#"<h6 role="heading" aria-level="9" id="h9">章节</h6>"#));
        assert!(!text.contains("<h9"));
    }
    assert!(html.contains("font-size:24pt;"));
    assert!(html.contains("border-left:3px solid currentColor;"));
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let styles = xml(&bytes, "word/styles.xml");
    assert!(styles.contains(r#"<w:outlineLvl w:val="8"/>"#));
    assert!(styles.contains(r#"<w:sz w:val="48"/>"#));
    let subtitle = styles
        .lines()
        .find(|line| line.contains(r#"w:styleId="AgentBuffSubtitle""#))
        .unwrap();
    assert!(subtitle.contains("<w:b/>") && subtitle.contains(r#"<w:sz w:val="44"/>"#));
    for (level, size) in (1..=9).zip([18, 16, 14, 12, 11, 11, 11, 11, 11]) {
        let heading = styles
            .lines()
            .find(|line| line.contains(&format!(r#"w:styleId="Heading{level}""#)))
            .unwrap();
        assert!(heading.contains(&format!(r#"<w:b/><w:sz w:val="{}"/>"#, size * 2)));
    }
    assert!(styles.contains("<w:smallCaps/>"));
    let back = oo_docx::parse_docx(&bytes, "back").unwrap();
    assert_eq!(back.blocks.len(), 21);
    for (block, expected) in back.blocks.iter().zip(&doc.blocks) {
        assert_eq!(block.kind, expected.kind);
        if let Some(style) = &expected.presentation.named_style {
            assert!(styles.contains(&format!("w:styleId=\"{}\"", style.name)));
            assert_eq!(block.presentation.named_style.as_ref(), Some(style));
            assert_eq!(block.presentation.indent_start, 0.);
            for run in &block.content.as_ref().unwrap().runs {
                assert!(!run.style.bold && !run.style.italic && run.style.color.is_none());
            }
        }
    }
}

#[test]
fn outline_overrides_preserve_visual_styles_and_dynamic_toc_anchors() {
    let mut toc = paragraph("toc", "");
    toc.kind = DocumentBlockKind::Extension {
        type_id: "oo.toc".into(),
    };
    toc.data = BlockData::Extension(BlockExtension {
        type_id: "oo.toc".into(),
        raw: serde_json::json!({"maxLevel":9}),
    });
    toc.content = None;
    let mut blocks = vec![toc];
    for n in 0..=9 {
        let mut block = paragraph(&format!("item-{n}"), &format!("章节{n}"));
        if n < 2 {
            block.kind = DocumentBlockKind::Heading { level: 3 };
        }
        if n == 2 {
            block.presentation.list = Some(ListPresentation {
                continue_previous: false,
                kind: ListKind::Ordered,
                level: 0,
                marker: None,
                levels: None,
            });
        }
        block.presentation.outline_level = Some(n);
        blocks.push(block);
    }
    let doc = DocumentModel {
        root: blocks.iter().map(|b| b.id.clone()).collect(),
        blocks,
        ..Default::default()
    };
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let native = xml(&bytes, "word/document.xml");
    assert!(native.contains(r" \u "));
    let field = native.split("</w:sdt>").next().unwrap();
    assert!(!field.contains("章节0"));
    assert_eq!(field.matches("<w:hyperlink ").count(), 9);
    let back = oo_docx::parse_docx(&bytes, "back").unwrap();
    assert_eq!(back.blocks.len(), 11);
    for (a, b) in doc.blocks.iter().zip(&back.blocks).skip(1) {
        assert_eq!(a.kind, b.kind);
        assert_eq!(a.presentation.outline_level, b.presentation.outline_level);
        assert_eq!(a.presentation.list, b.presentation.list);
        assert_eq!(
            a.content.as_ref().unwrap().text,
            b.content.as_ref().unwrap().text
        );
    }
    let entries = oo_document::search::table_of_contents(&back);
    assert_eq!(
        entries.iter().map(|e| e.level).collect::<Vec<_>>(),
        (1..=9).collect::<Vec<_>>()
    );
    let html = oo_document::export::export_html(&doc, "大纲");
    assert!(html.contains(r##"href="#item-9""##));
    assert!(html.contains(r#"id="item-9" role="heading" aria-level="9""#));
    assert!(!html.contains(r##"href="#item-0""##));
}

#[test]
fn split_typefaces_survive_office_and_html_export() {
    let mut block = paragraph("p", "中Ab12，文");
    block.content.as_mut().unwrap().runs.push(InlineRun {
        start: 0,
        end: 7,
        style: InlineStyle {
            font_family: Some("\"Noto Serif SC\", serif".into()),
            western_font_family: Some("Arial, sans-serif".into()),
            ..Default::default()
        },
    });
    let doc = DocumentModel {
        root: vec!["p".into()],
        blocks: vec![block],
        ..Default::default()
    };
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let native = xml(&bytes, "word/document.xml");
    assert!(native.contains(r#"w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Noto Serif SC""#));
    let html = oo_document::export::export_html(&doc, "混排");
    assert!(html.contains(r#"中<span style="font-family:Arial, sans-serif">Ab12</span>，文"#));
    let back = oo_docx::parse_docx(&bytes, "back").unwrap();
    let content = back.blocks[0].content.as_ref().unwrap();
    assert_eq!(content.text, "中Ab12，文");
    assert_eq!(content.runs.len(), 1);
    assert_eq!(
        content.runs[0].style.font_family.as_deref(),
        Some("Noto Serif SC")
    );
    assert_eq!(
        content.runs[0].style.western_font_family.as_deref(),
        Some("Arial")
    );
}

#[test]
fn document_grid_and_independent_opt_outs_round_trip() {
    for (line_pitch_twips, char_space, kind) in [
        (Some(480), Some(8192), "linesAndChars"),
        (Some(400), None, "lines"),
        (None, Some(-2048), "snapToChars"),
    ] {
        let grid = Some(oo_schema::DocumentGrid {
            line_pitch_twips,
            char_space,
        });
        let mut block = paragraph("p", "中AB");
        block.presentation.snap_to_grid = Some(false);
        block.content.as_mut().unwrap().runs.push(InlineRun {
            start: 0,
            end: 1,
            style: InlineStyle::default(),
        });
        block.content.as_mut().unwrap().runs.push(InlineRun {
            start: 1,
            end: 3,
            style: InlineStyle {
                snap_to_grid: Some(false),
                ..Default::default()
            },
        });
        let doc = DocumentModel {
            root: vec!["p".into()],
            blocks: vec![block],
            page_setup: Some(oo_schema::PageSetup {
                width: 600.,
                height: 800.,
                margin_left: 72.,
                margin_right: 72.,
                margin_top: 72.,
                margin_bottom: 72.,
                grid,
            }),
            ..Default::default()
        };
        let bytes = oo_docx::write_docx(&doc).unwrap();
        let native = xml(&bytes, "word/document.xml");
        assert!(native.contains(&format!(r#"<w:docGrid w:type="{kind}""#)));
        assert_eq!(native.matches("<w:snapToGrid").count(), 2);
        let back = oo_docx::parse_docx(&bytes, "back").unwrap();
        assert_eq!(back.page_setup.unwrap().grid, grid);
        assert_eq!(back.blocks[0].presentation.snap_to_grid, Some(false));
        assert!(back.blocks[0]
            .content
            .as_ref()
            .unwrap()
            .runs
            .iter()
            .any(|r| r.start == 1 && r.style.snap_to_grid == Some(false)));
        let html = oo_document::export::export_html(&doc, "网格");
        assert!(!html.contains("round(up,"));
        assert_eq!(html.contains("--doc-grid-spacing:"), char_space.is_some());
        assert!(html.contains("letter-spacing:0px"));
    }
}

#[test]
fn native_paragraph_tabs_and_automatic_interval_survive_docx() {
    use TabAlignment as A;
    use TabLeader as L;
    let mut block = paragraph("p", "名称\t中\t右\t12.30\t尾");
    block.presentation.tab_stops = [
        (A::Left, L::None),
        (A::Center, L::Dot),
        (A::Right, L::Hyphen),
        (A::Decimal, L::MiddleDot),
        (A::Left, L::Underscore),
        (A::Right, L::Heavy),
    ]
    .into_iter()
    .enumerate()
    .map(|(i, (align, leader))| ParagraphTabStop {
        align,
        leader,
        position_twips: (i as u16 + 1) * 1200,
    })
    .collect();
    let mut doc = DocumentModel {
        root: vec!["p".into()],
        blocks: vec![block],
        ..Default::default()
    };
    doc.page_semantics.default_tab_stop_twips = Some(480);
    let bytes = oo_docx::write_docx(&doc).unwrap();
    let native = xml(&bytes, "word/document.xml");
    assert_eq!(native.matches("<w:tab/>").count(), 4);
    assert!(native.contains(r#"<w:tab w:val="decimal" w:leader="middleDot" w:pos="4800"/>"#));
    assert!(xml(&bytes, "word/settings.xml").contains(r#"<w:defaultTabStop w:val="480"/>"#));
    let back = oo_docx::parse_docx(&bytes, "back").unwrap();
    assert_eq!(back.page_semantics.default_tab_stop_twips, Some(480));
    assert_eq!(
        back.blocks[0].presentation.tab_stops,
        doc.blocks[0].presentation.tab_stops
    );
    assert_eq!(
        back.blocks[0].content.as_ref().unwrap().text,
        doc.blocks[0].content.as_ref().unwrap().text
    );
}
