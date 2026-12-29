//! Section-scoped Word header/footer relationships. Word inherits missing
//! references from earlier sections. The snapshot stores resolved values.
use super::{
    appearance, archive::ImportArchive, build_header_footer_xml, parse_header_footer_content,
    DocxError,
};
use crate::xml::{attr, local_name};
use oo_schema::{DocumentHeaderFooter, DocumentModel, HeaderFooterContent};
use quick_xml::{
    events::{BytesStart, Event},
    Reader,
};
use std::{
    collections::{HashMap, HashSet},
    fmt::Write as _,
    io::{Read, Seek},
};

const KINDS: [&str; 2] = ["header", "footer"];
const VARIANTS: [&str; 3] = ["default", "first", "even"];

#[derive(Default)]
pub(crate) struct Section {
    pub references: String,
    pub first: bool,
}

#[derive(Default)]
pub(crate) struct Export {
    pub sections: Vec<Section>,
    pub parts: Vec<(String, String)>,
    pub types: String,
    pub relationships: String,
    pub even: bool,
}

pub(crate) fn export(document: &DocumentModel, media_len: usize) -> Export {
    let sections = &document.page_semantics.sections;
    let mark = document
        .page_semantics
        .appearance
        .as_ref()
        .and_then(|s| s.watermark.as_ref());
    let even = sections.iter().any(|s| {
        [&s.header, &s.footer]
            .into_iter()
            .flatten()
            .any(|b| b.even_pages.is_some())
    });
    let mut export = Export {
        even,
        ..Default::default()
    };
    let enabled = [
        mark.is_some() || sections.iter().any(|s| s.header.is_some()),
        sections.iter().any(|s| s.footer.is_some()),
    ];
    let mut counts = [0, 0];
    for i in 0..sections.len().max(1) {
        let bands = sections
            .get(i)
            .map(|s| [s.header.as_ref(), s.footer.as_ref()])
            .unwrap_or_default();
        let mut section = Section {
            first: bands.iter().flatten().any(|b| b.first_page.is_some()),
            ..Default::default()
        };
        for (k, kind) in KINDS.iter().enumerate() {
            if !enabled[k] {
                continue;
            }
            let band = bands[k];
            let mut default_id = String::new();
            for (slot, variant) in VARIANTS.iter().enumerate() {
                if slot == 1 && !section.first || slot == 2 && !export.even {
                    continue;
                }
                let content = band.and_then(|b| match slot {
                    0 => Some(&b.default),
                    1 => b.first_page.as_ref(),
                    _ => b.even_pages.as_ref(),
                });
                // A missing override means "same as default" even when a
                // different band enables first/odd-even handling globally.
                let id = if slot != 0 && content.is_none() {
                    default_id.clone()
                } else {
                    let n = counts[k];
                    counts[k] += 1;
                    let id = format!("rId{}", media_len + 3 + 2 * n + k);
                    let target = format!("{kind}{}.xml", n + 1);
                    let xml = build_header_footer_xml(
                        if k == 0 { "hdr" } else { "ftr" },
                        content,
                        if k == 0 { mark } else { None },
                    );
                    let _ = write!(
                        export.types,
                        r#"<Override PartName="/word/{target}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
                    );
                    let _ = write!(
                        export.relationships,
                        r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#
                    );
                    export.parts.push((format!("word/{target}"), xml));
                    if slot == 0 {
                        default_id = id.clone();
                    }
                    id
                };
                let _ = write!(
                    section.references,
                    r#"<w:{kind}Reference w:type="{variant}" r:id="{id}"/>"#
                );
            }
        }
        export.sections.push(section);
    }
    export
}

#[derive(Default)]
pub(crate) struct Refs {
    ids: [[Option<String>; 3]; 2],
    first: bool,
}
fn on(e: &BytesStart<'_>) -> bool {
    !matches!(attr(e, "val").as_deref(), Some("false" | "off" | "0"))
}
impl Refs {
    pub fn accept(&mut self, e: &BytesStart<'_>) {
        let k = match local_name(e).as_slice() {
            b"titlePg" => {
                self.first = on(e);
                return;
            }
            b"headerReference" => 0,
            b"footerReference" => 1,
            _ => return,
        };
        if let Some(index) = VARIANTS
            .iter()
            .position(|&name| attr(e, "type").as_deref() == Some(name))
        {
            self.ids[k][index] = attr(e, "id");
        }
    }
}

fn targets(xml: &[u8]) -> Result<HashMap<String, (usize, String)>, DocxError> {
    let mut reader = Reader::from_reader(xml);
    let mut map = HashMap::new();
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"Relationship" => {
                let (Some(id), Some(rel), Some(target)) =
                    (attr(&e, "Id"), attr(&e, "Type"), attr(&e, "Target"))
                else {
                    continue;
                };
                if attr(&e, "TargetMode").is_some_and(|s| s != "Internal") {
                    continue;
                }
                let Some(kind) = KINDS
                    .iter()
                    .position(|&k| rel.rsplit('/').next() == Some(k))
                else {
                    continue;
                };
                let target = target.strip_prefix("/word/").unwrap_or(&target);
                if !target.ends_with(".xml")
                    || target.contains([':', '\\'])
                    || target.split('/').any(|s| matches!(s, "" | "." | ".."))
                {
                    continue;
                }
                map.insert(id, (kind, format!("word/{target}")));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(map)
}

fn even_enabled(xml: &[u8]) -> Result<bool, DocxError> {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"evenAndOddHeaders" => {
                return Ok(on(&e))
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

pub(crate) fn attach<R: Read + Seek>(
    archive: &mut ImportArchive<R>,
    model: &mut DocumentModel,
    refs: Vec<Refs>,
    rels: &[u8],
) -> Result<HashSet<String>, DocxError> {
    let targets = targets(rels)?;
    let even = even_enabled(
        &archive
            .read_xml_part("word/settings.xml")?
            .unwrap_or_default(),
    )?;
    let mut previous = Refs::default();
    let mut cache = HashMap::<String, HeaderFooterContent>::new();
    let mut mark = None;
    let mut budget = 256 * 1024 * 1024usize;
    for (section, refs) in model.page_semantics.sections.iter_mut().zip(refs) {
        for (k, band) in [&mut section.header, &mut section.footer]
            .into_iter()
            .enumerate()
        {
            let ids = &mut previous.ids[k];
            for (id, new) in ids.iter_mut().zip(&refs.ids[k]) {
                if new.is_some() {
                    id.clone_from(new);
                }
            }
            let mut load = |id: Option<&str>| -> Result<HeaderFooterContent, DocxError> {
                let Some((_, name)) = id
                    .and_then(|id| targets.get(id))
                    .filter(|(kind, _)| *kind == k)
                else {
                    return Ok(Default::default());
                };
                if !cache.contains_key(name) {
                    let Some(bytes) = archive.read_xml_part(name)? else {
                        return Ok(Default::default());
                    };
                    let xml = std::str::from_utf8(&bytes)
                        .map_err(|_| DocxError::NotUtf8("header/footer"))?;
                    if k == 0 && mark.is_none() {
                        mark = appearance::read_watermark(xml)?;
                    }
                    cache.insert(name.clone(), parse_header_footer_content(xml)?);
                }
                let value = &cache[name];
                // A single large shared part can be referenced by many sections.
                for segment in &value.segments {
                    let size = match segment {
                        oo_schema::HeaderFooterSegment::Text { content } => {
                            content.text.len() + std::mem::size_of_val(content.runs.as_slice())
                        }
                        _ => 0,
                    };
                    budget = budget
                        .checked_sub(size + std::mem::size_of_val(segment))
                        .ok_or_else(|| DocxError::ResourceLimit("页眉页脚内容过大".into()))?;
                }
                Ok(value.clone())
            };
            let default = load(ids[0].as_deref())?;
            let first_page = if refs.first && ids[1] != ids[0] {
                Some(load(ids[1].as_deref())?)
            } else {
                None
            };
            let even_pages = if even && ids[2] != ids[0] {
                Some(load(ids[2].as_deref())?)
            } else {
                None
            };
            if !default.segments.is_empty() || first_page.is_some() || even_pages.is_some() {
                *band = Some(DocumentHeaderFooter {
                    default,
                    first_page,
                    even_pages,
                });
            }
        }
    }
    if let Some(mark) = mark {
        model
            .page_semantics
            .appearance
            .get_or_insert_with(|| oo_schema::DocumentPageAppearance {
                columns: oo_schema::PageColumns::Single,
                shading: "#FFFFFF".into(),
                watermark: None,
            })
            .watermark = Some(mark);
    }
    Ok(cache.into_keys().collect())
}
