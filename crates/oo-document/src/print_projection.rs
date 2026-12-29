//! Derived pagination/print input for Document renderers.
//!
//! The projection resolves section inheritance and logical root-block ranges. It deliberately
//! contains no page coordinates: physical pagination belongs to a renderer and is never persisted.

use oo_schema::{
    BlockId, DocumentHeaderFooter, DocumentModel, DocumentNote, DocumentPageNumbering,
    DocumentReferenceIndex, PageSetup, ReferenceDisplay,
};
use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentPrintProjection {
    pub revision: u64,
    pub sections: Vec<DocumentPrintSection>,
    pub footnotes: Vec<DocumentNote>,
    pub endnotes: Vec<DocumentNote>,
    pub generated_references: Vec<DocumentPrintReference>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentPrintReference {
    pub reference_id: String,
    pub block_id: BlockId,
    pub target_block_id: Option<BlockId>,
    pub text: String,
    pub placement: String,
    pub valid: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentPrintSection {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub break_type: Option<oo_schema::SectionBreak>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub appearance: Option<oo_schema::DocumentPageAppearance>,
    /// `None` identifies the derived default section used by documents without explicit sections.
    pub section_id: Option<String>,
    pub root_block_ids: Vec<BlockId>,
    pub page_setup: Option<PageSetup>,
    pub header: Option<DocumentHeaderFooter>,
    pub footer: Option<DocumentHeaderFooter>,
    pub page_numbering: Option<DocumentPageNumbering>,
}

/// Derive logical section ranges from a model that has passed `DocumentModel::validate`.
pub fn document_print_projection(model: &DocumentModel, revision: u64) -> DocumentPrintProjection {
    let sections = if model.page_semantics.sections.is_empty() {
        vec![DocumentPrintSection {
            break_type: None,
            appearance: model.page_semantics.appearance.clone(),
            section_id: None,
            root_block_ids: model.root.clone(),
            page_setup: model.page_setup.clone(),
            header: None,
            footer: None,
            page_numbering: None,
        }]
    } else {
        // Schema validation guarantees that the first section starts at root[0] and
        // subsequent starts are strictly ordered. Keep a forward cursor instead of
        // rescanning the entire root twice for every section.
        let mut start = 0;
        model
            .page_semantics
            .sections
            .iter()
            .enumerate()
            .map(|(index, section)| {
                debug_assert_eq!(model.root.get(start), Some(&section.start_block_id));
                let end = model
                    .page_semantics
                    .sections
                    .get(index + 1)
                    .map(|next| {
                        start
                            + model.root[start..]
                                .iter()
                                .position(|block_id| block_id == &next.start_block_id)
                                .expect("validated section starts are ordered in root")
                    })
                    .unwrap_or(model.root.len());
                let projected = DocumentPrintSection {
                    break_type: section.break_type.clone(),
                    appearance: {
                        let mut style = model.page_semantics.appearance.clone();
                        if let Some(columns) = section.columns {
                            style
                                .get_or_insert_with(|| oo_schema::DocumentPageAppearance {
                                    columns,
                                    shading: "#FFFFFF".into(),
                                    watermark: None,
                                })
                                .columns = columns;
                        }
                        style
                    },
                    section_id: Some(section.id.clone()),
                    root_block_ids: model.root[start..end].to_vec(),
                    page_setup: section
                        .page_setup
                        .clone()
                        .or_else(|| model.page_setup.clone()),
                    header: section.header.clone(),
                    footer: section.footer.clone(),
                    page_numbering: section.page_numbering.clone(),
                };
                start = end;
                projected
            })
            .collect()
    };

    DocumentPrintProjection {
        revision,
        sections,
        footnotes: model.page_semantics.footnotes.clone(),
        endnotes: model.page_semantics.endnotes.clone(),
        generated_references: generated_references(model),
    }
}

fn generated_references(model: &DocumentModel) -> Vec<DocumentPrintReference> {
    let refs = &model.references;
    if refs.captions.is_empty() && refs.cross_references.is_empty() {
        return Vec::new();
    }
    let index = DocumentReferenceIndex::new(model);
    refs.captions
        .iter()
        .map(|caption| {
            (
                &caption.id,
                &caption.block_id,
                &caption.id,
                &ReferenceDisplay::LabelAndNumber,
                "before",
            )
        })
        .chain(refs.cross_references.iter().map(|reference| {
            (
                &reference.id,
                &reference.block_id,
                &reference.target_id,
                &reference.display,
                "after",
            )
        }))
        .map(|(id, block_id, target_id, display, placement)| {
            let (target_block_id, text) = match index.resolve(target_id, display) {
                Some((target, text)) => (Some(target), text),
                None => (None, "引用失效".into()),
            };
            DocumentPrintReference {
                reference_id: id.clone(),
                block_id: block_id.clone(),
                valid: target_block_id.is_some(),
                target_block_id,
                text,
                placement: placement.into(),
            }
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{
        BlockData, BlockPresentation, DocumentBlock, DocumentBlockKind, DocumentSection,
        HeaderFooterContent, HeaderFooterSegment, RichText,
    };

    #[test]
    fn resolves_numbered_captions_and_broken_references_without_mutating_text() {
        let mut model = DocumentModel::empty();
        for (id, text) in [
            ("target", "对象"),
            ("caption", "说明"),
            ("reference", "参见"),
        ] {
            model.root.push(id.into());
            model.blocks.push(DocumentBlock {
                id: id.into(),
                kind: DocumentBlockKind::Paragraph,
                presentation: Default::default(),
                content: Some(RichText {
                    text: text.into(),
                    runs: vec![],
                }),
                children: vec![],
                data: BlockData::None,
            });
        }
        model.references.captions.push(oo_schema::DocumentCaption {
            chapter_level: None,
            chapter_separator: None,
            hide_label: false,
            id: "cap".into(),
            target_block_id: "target".into(),
            block_id: "caption".into(),
            label: "图".into(),
        });
        model
            .references
            .cross_references
            .push(oo_schema::DocumentCrossReference {
                id: "ref".into(),
                block_id: "reference".into(),
                target_id: "cap".into(),
                display: oo_schema::ReferenceDisplay::LabelAndNumber,
            });
        let before = model.clone();
        let projection = document_print_projection(&model, 3);
        assert_eq!(projection.generated_references[0].text, "图 1");
        assert_eq!(projection.generated_references[1].text, "图 1");
        assert_eq!(model, before);
        model.blocks[0].kind = DocumentBlockKind::Heading { level: 1 };
        let caption = &mut model.references.captions[0];
        caption.chapter_level = Some(1);
        caption.chapter_separator = Some("—".into());
        caption.hide_label = true;
        let chapter = document_print_projection(&model, 4);
        assert_eq!(chapter.generated_references[0].text, "1—1");
        assert_eq!(chapter.generated_references[1].text, "1—1");
        model.blocks.retain(|block| block.id != "target");
        model.root.retain(|id| id != "target");
        let projection = document_print_projection(&model, 4);
        assert!(!projection.generated_references[1].valid);
        assert_eq!(projection.generated_references[1].text, "引用失效");
    }

    #[test]
    fn nested_caption_numbers_follow_tree_order_and_links_preserve_display_modes() {
        use oo_schema::{DocumentBookmark, DocumentCaption, DocumentCrossReference};
        let mut model = DocumentModel::empty();
        let root = model.root[0].clone();
        let mut children = Vec::new();
        for i in 0..120 {
            let id = format!("caption-block-{i}");
            let mut block = model.blocks[0].clone();
            block.id = id.clone();
            block.content.as_mut().unwrap().text = format!("说明 {i}");
            children.push(id.clone());
            model.blocks.push(block);
            model.references.captions.push(DocumentCaption {
                chapter_level: None,
                chapter_separator: None,
                hide_label: false,
                id: format!("cap-{i}"),
                block_id: id,
                target_block_id: if i == 6 {
                    "deleted".into()
                } else {
                    root.clone()
                },
                label: if i % 2 == 0 {
                    "图".into()
                } else {
                    "表".into()
                },
            });
        }
        model.blocks[0].children = children;
        // Caption #3 is nested one level deeper within caption #2's block.
        let nested = model.blocks[0].children.remove(3);
        model.blocks[3].children.push(nested);
        model.references.bookmarks.push(DocumentBookmark {
            id: "book".into(),
            block_id: root.clone(),
            name: "对象".into(),
        });
        for (i, (target_id, display)) in [
            ("cap-119", ReferenceDisplay::LabelAndNumber),
            ("cap-118", ReferenceDisplay::Number),
            ("cap-3", ReferenceDisplay::Text),
            ("cap-6", ReferenceDisplay::LabelAndNumber),
            ("unknown", ReferenceDisplay::Number),
            ("book", ReferenceDisplay::Text),
        ]
        .into_iter()
        .enumerate()
        {
            let mut block = model.blocks[1].clone();
            block.id = format!("link-block-{i}");
            model.root.push(block.id.clone());
            model
                .references
                .cross_references
                .push(DocumentCrossReference {
                    id: format!("link-{i}"),
                    block_id: block.id.clone(),
                    target_id: target_id.into(),
                    display,
                });
            model.blocks.push(block);
        }
        model.blocks.reverse();
        model.references.captions.reverse();
        model.validate().unwrap();
        let projection = document_print_projection(&model, 0);
        let generated = &projection.generated_references;
        assert_eq!(generated.len(), 126);
        assert_eq!(generated[0].reference_id, "cap-119");
        assert_eq!(generated[0].text, "表 60");
        for (index, (text, target)) in [
            ("表 60", Some("caption-block-119")),
            ("59", Some("caption-block-118")),
            ("说明 3", Some("caption-block-3")),
            ("引用失效", None),
            ("引用失效", None),
            ("对象", Some(root.as_str())),
        ]
        .into_iter()
        .enumerate()
        {
            let link = &generated[120 + index];
            assert_eq!(link.text, text);
            assert_eq!(link.target_block_id.as_deref(), target);
            assert_eq!(link.valid, target.is_some());
            assert_eq!(link.placement, "after");
        }
    }

    #[test]
    fn resolves_logical_section_ranges_and_inherited_page_setup() {
        let mut model = DocumentModel::empty();
        model.root = vec!["a".into(), "b".into(), "c".into()];
        model.blocks = model
            .root
            .iter()
            .map(|id| DocumentBlock {
                id: id.clone(),
                kind: DocumentBlockKind::Paragraph,
                presentation: BlockPresentation::default(),
                content: Some(RichText::default()),
                children: Vec::new(),
                data: BlockData::None,
            })
            .collect();
        model.page_setup = Some(PageSetup {
            width: 612.0,
            height: 792.0,
            margin_top: 72.0,
            margin_right: 72.0,
            margin_bottom: 72.0,
            grid: None,
            margin_left: 72.0,
        });
        model.page_semantics.sections = vec![
            DocumentSection {
                break_type: None,
                columns: None,
                id: "s1".into(),
                start_block_id: "a".into(),
                page_setup: None,
                header: Some(DocumentHeaderFooter {
                    default: HeaderFooterContent {
                        segments: vec![HeaderFooterSegment::PageNumber],
                    },
                    ..Default::default()
                }),
                footer: None,
                page_numbering: None,
            },
            DocumentSection {
                break_type: Some(oo_schema::SectionBreak::EvenPage),
                columns: Some(oo_schema::PageColumns::Three),
                id: "s2".into(),
                start_block_id: "c".into(),
                page_setup: None,
                header: None,
                footer: None,
                page_numbering: None,
            },
        ];
        model.validate().unwrap();

        let projection = document_print_projection(&model, 7);
        assert_eq!(projection.revision, 7);
        assert_eq!(projection.sections[0].root_block_ids, ["a", "b"]);
        assert_eq!(projection.sections[1].root_block_ids, ["c"]);
        assert_eq!(projection.sections[1].page_setup, model.page_setup);
        assert_eq!(
            projection.sections[1].break_type,
            Some(oo_schema::SectionBreak::EvenPage)
        );
        assert_eq!(
            projection.sections[1].appearance.as_ref().unwrap().columns,
            oo_schema::PageColumns::Three
        );
        assert!(projection.sections[0].appearance.is_none());
    }
}
