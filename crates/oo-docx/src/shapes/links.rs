//! Word cannot bind a connector between independent inline drawings. Preserve
//! only those edges in the exchange part. Native edges must never be restored
//! from metadata after someone deletes or edits a connector in Word.
use super::{group, BlockData, DocumentBlock};
use crate::references::block_anchor;
use oo_schema::DocumentModel;
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct Link {
    source: String,
    target: String,
    start: u8,
    end: u8,
    straight: bool,
}

fn shape(block: &DocumentBlock) -> Option<&serde_json::Value> {
    match &block.data {
        BlockData::Extension(ext) if ext.type_id == "oo.shape" => Some(&ext.raw),
        _ => None,
    }
}

pub(crate) fn detached(model: &DocumentModel) -> Vec<Link> {
    if !model
        .blocks
        .iter()
        .any(|b| shape(b).is_some_and(|raw| raw["connections"].is_array()))
    {
        return vec![];
    }
    let blocks: HashMap<_, _> = model.blocks.iter().map(|b| (b.id.as_str(), b)).collect();
    let starts: HashSet<_> = model
        .page_semantics
        .sections
        .iter()
        .map(|s| s.start_block_id.as_str())
        .collect();
    let mut section = 0;
    let mut ranges = HashMap::new();
    let mut next = 0;
    for (i, id) in model.root.iter().enumerate() {
        if starts.contains(id.as_str()) {
            section += 1;
        }
        if i == next {
            next += group::span(&model.root[i..], &blocks, &starts).map_or(1, |v| v.0);
        }
        if blocks.get(id.as_str()).and_then(|b| shape(b)).is_some() {
            ranges.insert(id.as_str(), (section, next));
        }
    }
    let mut links = Vec::new();
    for id in &model.root {
        let Some((section, range)) = ranges.get(id.as_str()) else {
            continue;
        };
        for (target, start, end, straight) in group::edges(id, shape(blocks[id.as_str()]).unwrap())
        {
            if ranges
                .get(target)
                .is_some_and(|(s, r)| s == section && r != range)
            {
                links.push(Link {
                    source: block_anchor(id),
                    target: block_anchor(target),
                    start: start as u8,
                    end: end as u8,
                    straight,
                });
            }
        }
    }
    links
}

pub(crate) fn restore(
    model: &mut DocumentModel,
    links: Vec<Link>,
    anchors: &HashMap<String, String>,
) {
    if links.is_empty() {
        return;
    }
    let mut scope = HashMap::new();
    let starts: HashSet<_> = model
        .page_semantics
        .sections
        .iter()
        .map(|s| s.start_block_id.as_str())
        .collect();
    let mut section = 0;
    for id in &model.root {
        if starts.contains(id.as_str()) {
            section += 1;
        }
        scope.insert(id.as_str(), section);
    }
    let index: HashMap<_, _> = model
        .blocks
        .iter()
        .enumerate()
        .filter(|(_, b)| shape(b).is_some() && scope.contains_key(b.id.as_str()))
        .map(|(i, b)| (b.id.clone(), i))
        .collect();
    for link in links {
        if !link.source.starts_with("oo_b_") || !link.target.starts_with("oo_b_") {
            continue;
        }
        let (Some(a), Some(b)) = (anchors.get(&link.source), anchors.get(&link.target)) else {
            continue;
        };
        let Some(&i) = index.get(a) else {
            continue;
        };
        if a == b || !index.contains_key(b) || scope.get(a.as_str()) != scope.get(b.as_str()) {
            continue;
        }
        let (Some(start), Some(end)) = (
            group::SIDES.get(link.start as usize),
            group::SIDES.get(link.end as usize),
        ) else {
            continue;
        };
        if let BlockData::Extension(ext) = &mut model.blocks[i].data {
            let list = &mut ext.raw["connections"];
            if list.is_null() {
                *list = serde_json::json!([]);
            }
            if let Some(items) = list.as_array_mut() {
                let item = serde_json::json!({"source":a,"target":b,"start":start,"end":end,"line":if link.straight{"straight"}else{"elbow"}});
                if items.len() < 32 && !items.contains(&item) {
                    items.push(item);
                }
            }
        }
    }
}
