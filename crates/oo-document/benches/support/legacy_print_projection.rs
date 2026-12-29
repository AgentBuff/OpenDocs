//! Frozen pre-optimization projection for equivalence tests and same-process benchmarks.
//! Keep this implementation independent of the production boundary traversal.
use oo_document::print_projection::{DocumentPrintProjection, DocumentPrintSection};
use oo_schema::DocumentModel;

pub fn legacy_document_print_projection(
    model: &DocumentModel,
    revision: u64,
) -> DocumentPrintProjection {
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
        model
            .page_semantics
            .sections
            .iter()
            .enumerate()
            .map(|(index, section)| {
                let start = model
                    .root
                    .iter()
                    .position(|block_id| block_id == &section.start_block_id)
                    .expect("validated section start exists in root");
                let end = model
                    .page_semantics
                    .sections
                    .get(index + 1)
                    .and_then(|next| {
                        model
                            .root
                            .iter()
                            .position(|block_id| block_id == &next.start_block_id)
                    })
                    .unwrap_or(model.root.len());
                DocumentPrintSection {
                    break_type: section.break_type.clone(),
                    appearance: model.page_semantics.appearance.clone(),
                    section_id: Some(section.id.clone()),
                    root_block_ids: model.root[start..end].to_vec(),
                    page_setup: section
                        .page_setup
                        .clone()
                        .or_else(|| model.page_setup.clone()),
                    header: section.header.clone(),
                    footer: section.footer.clone(),
                    page_numbering: section.page_numbering.clone(),
                }
            })
            .collect()
    };
    DocumentPrintProjection {
        revision,
        sections,
        footnotes: model.page_semantics.footnotes.clone(),
        endnotes: model.page_semantics.endnotes.clone(),
        generated_references: Vec::new(),
    }
}
