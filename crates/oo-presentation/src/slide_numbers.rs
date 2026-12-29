use super::{InverseMutation, PresentationMutation};
use oo_schema::presentation_v5::{Deck, SceneNodeKind, SlideNumberField, TextNode};
use oo_schema::SchemaValidationError;

// Style changes and edits before or after the field preserve its binding.
// Typing over the digits converts the number to ordinary text.
pub(super) fn rebase(node: &mut TextNode, next: &str) -> Option<SlideNumberField> {
    let field = node.slide_number?;
    let old = &node.frame.body.text;
    let common = |(a, b): &(char, char)| a == b;
    if old.chars().zip(next.chars()).take_while(common).count() < field.end {
        let suffix = old
            .chars()
            .rev()
            .zip(next.chars().rev())
            .take_while(common)
            .count();
        let tail = old.chars().count().saturating_sub(field.start);
        node.slide_number = (suffix >= tail && field.digits(&node.frame.body).is_ok()).then(|| {
            let start = next.chars().count() - tail;
            SlideNumberField {
                start,
                end: start + (field.end - field.start),
            }
        });
    }
    Some(field)
}

// Resolve only the final order of a batch. Journal changed frames, including
// their run boundaries, so undo restores even the original multi-digit styling.
pub(super) fn refresh(
    deck: &mut Deck,
    inverses: &mut Vec<InverseMutation>,
    mutations: &mut Vec<PresentationMutation>,
) -> Result<(), SchemaValidationError> {
    for (index, slide) in deck.slides.iter_mut().enumerate() {
        for node in &mut slide.nodes {
            let SceneNodeKind::Text(text) = &mut node.kind else {
                continue;
            };
            let Some(field) = text.slide_number else {
                continue;
            };
            let number = (index + 1).to_string();
            if field.digits(&text.frame.body)? == number {
                continue;
            }
            text.frame.body.validate(&node.id)?;
            inverses.push(InverseMutation::SetTextFrame {
                slide_id: slide.id.clone(),
                node_id: node.id.clone(),
                frame: text.frame.clone(),
                slide_number: Some(field),
            });
            let body = &mut text.frame.body;
            let byte = body
                .text
                .char_indices()
                .nth(field.start)
                .expect("validated field")
                .0;
            let width = field.end - field.start;
            body.text.replace_range(byte..byte + width, &number);
            let remap = |offset: usize| {
                if offset <= field.start {
                    offset
                } else if offset >= field.end {
                    offset - width + number.len()
                } else {
                    field.start + (offset - field.start).min(number.len())
                }
            };
            for run in &mut body.runs {
                run.start = remap(run.start);
                run.end = remap(run.end);
            }
            body.runs.retain(|run| run.start < run.end);
            for paragraph in &mut body.paragraphs {
                paragraph.start = remap(paragraph.start);
                paragraph.end = remap(paragraph.end);
            }
            text.slide_number = Some(SlideNumberField {
                start: field.start,
                end: field.start + number.len(),
            });
            mutations.push(PresentationMutation::TextContentSet {
                slide_id: slide.id.clone(),
                node_id: node.id.clone(),
            });
        }
    }
    Ok(())
}
