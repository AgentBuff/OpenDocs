//! Regression checks for forward-only section projection on canonical validated documents.
#[path = "../benches/support/legacy_print_projection.rs"]
mod legacy;

use oo_document::print_projection::document_print_projection;
use oo_schema::{
    BlockData, BlockPresentation, DocumentBlock, DocumentBlockKind, DocumentHeaderFooter,
    DocumentModel, DocumentNote, DocumentPageNumbering, DocumentSection, DocumentTextAnchor,
    HeaderFooterContent, HeaderFooterSegment, PageNumberFormat, PageSetup, RichText,
};

fn page_setup(width: f32) -> PageSetup {
    PageSetup {
        width,
        height: 792.0,
        margin_top: 48.0,
        margin_right: 48.0,
        margin_bottom: 48.0,
        grid: None,
        margin_left: 48.0,
    }
}

fn model(blocks: usize, starts: &[usize]) -> DocumentModel {
    let mut model = DocumentModel::default();
    for index in 0..blocks {
        let id = format!("段落:{index}:🙂");
        model.root.push(id.clone());
        model.blocks.push(DocumentBlock {
            id,
            kind: DocumentBlockKind::Paragraph,
            presentation: BlockPresentation::default(),
            content: Some(RichText {
                text: "中文 test 🙂".into(),
                runs: Vec::new(),
            }),
            children: Vec::new(),
            data: BlockData::None,
        });
    }
    model.page_setup = Some(page_setup(612.0));
    model.page_semantics.sections = starts
        .iter()
        .enumerate()
        .map(|(index, start)| DocumentSection {
            break_type: None,
            columns: None,
            id: format!("section-{index}"),
            start_block_id: model.root[*start].clone(),
            page_setup: (index % 2 == 1).then(|| page_setup(595.0)),
            header: Some(DocumentHeaderFooter {
                default: HeaderFooterContent {
                    segments: vec![HeaderFooterSegment::PageNumber],
                },
                first_page: None,
                even_pages: None,
            }),
            footer: Some(DocumentHeaderFooter {
                default: HeaderFooterContent {
                    segments: vec![HeaderFooterSegment::PageCount],
                },
                first_page: None,
                even_pages: None,
            }),
            page_numbering: Some(DocumentPageNumbering {
                start_at: index as u32 + 1,
                format: PageNumberFormat::UpperRoman,
            }),
        })
        .collect();
    if blocks > 0 {
        let note = |id: &str| DocumentNote {
            id: id.into(),
            anchor: DocumentTextAnchor {
                block_id: model.root[0].clone(),
                row_id: None,
                cell_id: None,
                start: 0,
                end: 1,
            },
            content: vec![RichText {
                text: format!("note {id}"),
                runs: Vec::new(),
            }],
        };
        model.page_semantics.footnotes = vec![note("footnote")];
        model.page_semantics.endnotes = vec![note("endnote")];
    }
    model.validate().unwrap();
    model
}

fn assert_equivalent(model: &DocumentModel) {
    let expected = legacy::legacy_document_print_projection(model, 73);
    let actual = document_print_projection(model, 73);
    assert_eq!(actual, expected);
    assert_eq!(
        serde_json::to_value(&actual).unwrap(),
        serde_json::to_value(&expected).unwrap(),
    );
    assert_eq!(
        actual
            .sections
            .iter()
            .flat_map(|section| section.root_block_ids.iter())
            .collect::<Vec<_>>(),
        model.root.iter().collect::<Vec<_>>(),
        "every root occurs once, in canonical order",
    );
    assert_eq!(actual.footnotes, model.page_semantics.footnotes);
    assert_eq!(actual.endnotes, model.page_semantics.endnotes);
    assert_eq!(actual.revision, 73);
}

#[test]
fn empty_and_implicit_default_sections_match_the_previous_projection() {
    assert_equivalent(&model(0, &[]));
    assert_equivalent(&model(1, &[]));
    assert_equivalent(&model(32, &[]));
}

#[test]
fn explicit_sections_preserve_boundaries_inheritance_and_page_semantics() {
    for starts in [vec![0], vec![0, 31], vec![0, 1, 30, 31], (0..32).collect()] {
        let model = model(32, &starts);
        assert_equivalent(&model);
        let projection = document_print_projection(&model, 73);
        for (index, section) in projection.sections.iter().enumerate() {
            let end = starts.get(index + 1).copied().unwrap_or(model.root.len());
            assert_eq!(section.root_block_ids, model.root[starts[index]..end]);
            assert_eq!(
                section.page_setup,
                Some(page_setup(if index % 2 == 1 { 595.0 } else { 612.0 }))
            );
        }
    }
}

#[test]
fn varied_valid_boundary_distributions_are_equivalent() {
    // Exercise many gaps and adjacent boundaries, including the last root, without RNG or fixtures.
    for blocks in [1, 2, 3, 17, 129] {
        for stride in [1, 2, 3, 7, 31] {
            let mut starts = (0..blocks).step_by(stride).collect::<Vec<_>>();
            if starts.last() != Some(&(blocks - 1)) {
                starts.push(blocks - 1);
            }
            assert_equivalent(&model(blocks, &starts));
        }
    }
}
