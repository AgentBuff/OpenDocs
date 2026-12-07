//! Native Word links/fields plus a bounded exchange part for canonical reference metadata.
//! Stable block bookmarks attach metadata to content even when Word reorders paragraphs.
use crate::{
    xml::{attr, end_local_name, local_name},
    DocxError,
};
use oo_schema::{
    BlockData, DocumentBookmark, DocumentModel, DocumentReferences, InlineLink, ReferenceDisplay,
    TableBlock,
};
use quick_xml::{events::Event, Reader};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::collections::{HashMap, HashSet};
use std::fmt::Write;

pub const PART: &str = "customXml/open-office-references.xml";
#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ReferenceExchange {
    version: u8,
    references: DocumentReferences,
    blocks: HashMap<String, String>,
    tables: HashMap<String, TableBlock>,
}
fn token(prefix: &str, id: &str) -> String {
    format!(
        "{prefix}{}",
        &hex::encode(Sha256::digest(id.as_bytes()))[..32]
    )
}
pub fn block_anchor(id: &str) -> String {
    token("oo_b_", id)
}
pub fn reference_anchor(id: &str) -> String {
    token("oo_r_", id)
}
pub fn link_relationship(url: &str) -> String {
    token("oo_h_", url)
}
pub fn foreign_bookmark_id(name: &str) -> String {
    token("docx-bookmark-", name)
}

pub fn exchange_xml(model: &DocumentModel) -> String {
    let data = ReferenceExchange {
        version: 1,
        references: model.references.clone(),
        blocks: model
            .blocks
            .iter()
            .map(|block| (block_anchor(&block.id), block.id.clone()))
            .collect(),
        tables: model
            .blocks
            .iter()
            .filter_map(|block| match &block.data {
                BlockData::Table(table) => Some((block_anchor(&block.id), table.clone())),
                _ => None,
            })
            .collect(),
    };
    format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?><references xmlns=\"urn:open-office:docx:references:1\">{}</references>", crate::xml_escape(&serde_json::to_string(&data).expect("reference metadata serializes")))
}
pub fn parse_exchange(xml: Option<&[u8]>) -> Result<Option<ReferenceExchange>, DocxError> {
    let Some(xml) = xml else {
        return Ok(None);
    };
    let mut reader = Reader::from_reader(xml);
    let mut text = String::new();
    loop {
        match reader.read_event()? {
            Event::Text(value) => text.push_str(&value.unescape()?),
            Event::Eof => break,
            _ => {}
        }
    }
    let metadata: ReferenceExchange = serde_json::from_str(&text)
        .map_err(|error| DocxError::InvalidRelationship(format!("引用元数据无效：{error}")))?;
    if metadata.version != 1 || metadata.blocks.len() > 100_000 {
        return Err(DocxError::ResourceLimit("引用交换数据超出限制".into()));
    }
    metadata.references.validate()?;
    Ok(Some(metadata))
}
pub fn parse_hyperlinks(xml: Option<&[u8]>) -> Result<HashMap<String, String>, DocxError> {
    let Some(xml) = xml else {
        return Ok(HashMap::new());
    };
    let mut reader = Reader::from_reader(xml);
    let mut links = HashMap::new();
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"Relationship" => {
                if attr(&e, "Type").is_some_and(|kind| kind.ends_with("/hyperlink")) {
                    if let (Some(id), Some(url)) = (attr(&e, "Id"), attr(&e, "Target")) {
                        if (InlineLink::External { url: url.clone() })
                            .validate()
                            .is_ok()
                        {
                            links.insert(id, url);
                        }
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(links)
}
pub fn import_references(
    model: &mut DocumentModel,
    xml: &str,
    exchange: Option<ReferenceExchange>,
) -> Result<(), DocxError> {
    // This mirrors paragraph/media identities produced by the importer, not a second document model.
    let mut reader = Reader::from_str(xml);
    let mut seq = 0;
    let mut current = false;
    let mut image = false;
    let mut names = Vec::new();
    let mut anchors = HashMap::new();
    let mut table = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"tbl" => {
                table = Some(format!("table-{}", seq + 1))
            }
            Event::End(e) if end_local_name(&e) == b"tbl" => table = None,
            Event::Start(e) if local_name(&e) == b"p" => {
                seq += 1;
                current = true;
                image = false;
                names.clear();
            }
            Event::Empty(e) if local_name(&e) == b"p" => seq += 1,
            Event::Start(e) if current && local_name(&e) == b"drawing" => image = true,
            Event::Start(e) | Event::Empty(e) if current && local_name(&e) == b"bookmarkStart" => {
                if let Some(name) = attr(&e, "name") {
                    names.push(name);
                }
            }
            Event::End(e) if end_local_name(&e) == b"p" => {
                let block = table.clone().unwrap_or_else(|| {
                    if image {
                        format!("image-{seq}-0")
                    } else {
                        format!("p-{seq}")
                    }
                });
                for name in names.drain(..) {
                    anchors.insert(name, block.clone());
                }
                current = false;
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let mut target_ids = HashMap::new();
    if let Some(exchange) = exchange {
        for (anchor, saved) in &exchange.tables {
            // Validate untrusted hidden cell sources before restoring any of them.
            let test = DocumentModel {
                root: vec!["table".into()],
                blocks: vec![oo_schema::DocumentBlock {
                    id: "table".into(),
                    kind: oo_schema::DocumentBlockKind::Table,
                    presentation: Default::default(),
                    content: None,
                    children: vec![],
                    data: BlockData::Table(saved.clone()),
                }],
                ..Default::default()
            };
            test.validate()?;
            if let Some(current) = anchors.get(anchor) {
                if let Some(block) = model.blocks.iter_mut().find(|block| &block.id == current) {
                    if let BlockData::Table(imported) = &mut block.data {
                        crate::tables::restore_metadata(imported, saved)?;
                    }
                }
            }
        }
        let mapping: HashMap<_, _> = exchange
            .blocks
            .into_iter()
            .filter_map(|(anchor, original)| {
                anchors
                    .get(&anchor)
                    .map(|current| (original, current.clone()))
            })
            .collect();
        let map = |id: &str| {
            mapping.get(id).cloned().unwrap_or_else(|| {
                format!(
                    "missing-{}",
                    &hex::encode(Sha256::digest(id.as_bytes()))[..32]
                )
            })
        };
        model.references = exchange.references;
        for bookmark in &mut model.references.bookmarks {
            target_ids.insert(reference_anchor(&bookmark.id), bookmark.id.clone());
            bookmark.block_id = map(&bookmark.block_id);
        }
        for caption in &mut model.references.captions {
            target_ids.insert(reference_anchor(&caption.id), caption.id.clone());
            caption.block_id = map(&caption.block_id);
            caption.target_block_id = map(&caption.target_block_id);
        }
        for reference in &mut model.references.cross_references {
            reference.block_id = map(&reference.block_id);
        }
    }
    let mut names: HashSet<_> = model
        .references
        .bookmarks
        .iter()
        .map(|bookmark| bookmark.name.clone())
        .collect();
    for (name, block_id) in anchors {
        if ["oo_b_", "oo_r_", "oo_g_", "oo_l_", "oo_n_", "oo_t_"]
            .iter()
            .any(|prefix| name.starts_with(prefix))
            || name == "_GoBack"
            || !names.insert(name.clone())
        {
            continue;
        }
        model.references.bookmarks.push(DocumentBookmark {
            id: foreign_bookmark_id(&name),
            name,
            block_id,
        });
    }
    let map_links = |content: &mut oo_schema::RichText| {
        for run in &mut content.runs {
            if let Some(InlineLink::Reference { target_id }) = &mut run.style.link {
                if let Some(anchor) = target_id.strip_prefix("docx-anchor:") {
                    *target_id = target_ids
                        .get(anchor)
                        .cloned()
                        .unwrap_or_else(|| foreign_bookmark_id(anchor));
                }
            }
        }
    };
    for block in &mut model.blocks {
        if let Some(content) = &mut block.content {
            map_links(content);
        }
        if let BlockData::Table(table) = &mut block.data {
            for row in &mut table.rows {
                for cell in &mut row.cells {
                    map_links(&mut cell.content);
                }
            }
        }
    }
    Ok(())
}
pub fn append_link_relationships(xml: &mut String, document: &DocumentModel) {
    let mut urls = HashSet::new();
    let mut add = |content: &'_ oo_schema::RichText| {
        for run in &content.runs {
            if let Some(InlineLink::External { url }) = &run.style.link {
                urls.insert(url.clone());
            }
        }
    };
    for block in &document.blocks {
        if let Some(content) = &block.content {
            add(content);
        }
        if let BlockData::Table(table) = &block.data {
            for row in &table.rows {
                for cell in &row.cells {
                    add(&cell.content);
                }
            }
        }
    }
    let mut urls: Vec<_> = urls.into_iter().collect();
    urls.sort();
    for url in urls {
        let _ = write!(xml, "<Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"{}\" TargetMode=\"External\"/>", link_relationship(&url), crate::xml_escape(&url));
    }
    xml.push_str("<Relationship Id=\"ooReferences\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml\" Target=\"../customXml/open-office-references.xml\"/>");
}
pub fn block_bookmarks(document: &DocumentModel, block_id: &str, index: usize) -> (String, String) {
    let mut names = vec![block_anchor(block_id)];
    names.extend(
        document
            .references
            .bookmarks
            .iter()
            .filter(|reference| reference.block_id == block_id)
            .map(|reference| reference_anchor(&reference.id)),
    );
    names.extend(
        document
            .references
            .captions
            .iter()
            .filter(|reference| reference.block_id == block_id)
            .map(|reference| reference_anchor(&reference.id)),
    );
    let mut starts = String::new();
    let mut ends = String::new();
    for (offset, name) in names.iter().enumerate() {
        let id = index * 10002 + offset;
        let _ = write!(starts, "<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/>");
        let _ = write!(ends, "<w:bookmarkEnd w:id=\"{id}\"/>");
    }
    (starts, ends)
}
pub fn append_generated(
    xml: &mut String,
    model: &DocumentModel,
    block_id: &str,
    index: usize,
    caption: bool,
) {
    let id = 1_100_000_000 + index;
    let _ = if caption {
        let Some(item) = model
            .references
            .captions
            .iter()
            .find(|item| item.block_id == block_id)
        else {
            return;
        };
        let number =
            oo_schema::resolve_document_reference(model, &item.id, &ReferenceDisplay::Number)
                .map(|(_, value)| value)
                .unwrap_or_else(|| "引用失效".into());
        let label_id = 1_200_000_000 + index * 3;
        let number_id = label_id + 1;
        write!(xml, "<w:bookmarkStart w:id=\"{id}\" w:name=\"oo_g_{index}\"/><w:bookmarkStart w:id=\"{label_id}\" w:name=\"{}\"/><w:r><w:t xml:space=\"preserve\">{} </w:t></w:r><w:bookmarkStart w:id=\"{number_id}\" w:name=\"{}\"/><w:fldSimple w:instr=\" SEQ {} \"><w:r><w:t>{}</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id=\"{number_id}\"/><w:bookmarkEnd w:id=\"{label_id}\"/><w:r><w:t xml:space=\"preserve\"> </w:t></w:r><w:bookmarkEnd w:id=\"{id}\"/>", token("oo_l_", &item.id), crate::xml_escape(&item.label), token("oo_n_", &item.id), token("Caption", &item.label), crate::xml_escape(&number))
    } else {
        let Some(item) = model
            .references
            .cross_references
            .iter()
            .find(|item| item.block_id == block_id)
        else {
            return;
        };
        let text = oo_schema::resolve_document_reference(model, &item.target_id, &item.display)
            .map(|(_, value)| value)
            .unwrap_or_else(|| "引用失效".into());
        let caption = model
            .references
            .captions
            .iter()
            .any(|target| target.id == item.target_id);
        let target = if caption {
            token(
                match item.display {
                    ReferenceDisplay::Text => "oo_t_",
                    ReferenceDisplay::Number => "oo_n_",
                    ReferenceDisplay::LabelAndNumber => "oo_l_",
                },
                &item.target_id,
            )
        } else {
            reference_anchor(&item.target_id)
        };
        let lock = if !caption && item.display != ReferenceDisplay::Text {
            " w:fldLock=\"true\""
        } else {
            ""
        };
        write!(xml, "<w:bookmarkStart w:id=\"{id}\" w:name=\"oo_g_{index}\"/><w:fldSimple w:instr=\" REF {target} \\h \"{lock}><w:r><w:t xml:space=\"preserve\">{}</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id=\"{id}\"/>", crate::xml_escape(&text))
    };
}
pub fn caption_text_bookmark(
    model: &DocumentModel,
    block_id: &str,
    index: usize,
) -> (String, String) {
    model
        .references
        .captions
        .iter()
        .find(|item| item.block_id == block_id)
        .map(|item| {
            let id = 1_200_000_002 + index * 3;
            (
                format!(
                    "<w:bookmarkStart w:id=\"{id}\" w:name=\"{}\"/>",
                    token("oo_t_", &item.id)
                ),
                format!("<w:bookmarkEnd w:id=\"{id}\"/>"),
            )
        })
        .unwrap_or_default()
}
