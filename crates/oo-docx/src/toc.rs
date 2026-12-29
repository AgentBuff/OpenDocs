//! Native Word table of contents. The SDT occupies a single block even
//! when Word has cached its result as many paragraphs.
use crate::xml::{attr, end_local_name, local_name};
use crate::{references::block_anchor, xml_escape, DocxError};
use oo_document::export::TocSettings;
use oo_schema::DocumentModel;
use quick_xml::{
    events::{BytesStart, Event},
    Reader,
};
use std::fmt::Write;

pub fn append(
    xml: &mut String,
    document: &DocumentModel,
    toc: TocSettings,
    starts: &str,
    ends: &str,
) {
    let font = toc
        .font
        .as_ref()
        .map(|name| format!(r#"<w:rFonts w:ascii="{name}" w:hAnsi="{name}" w:eastAsia="{name}"/>"#))
        .unwrap_or_default();
    let run = if font.is_empty() {
        String::new()
    } else {
        format!("<w:rPr>{font}</w:rPr>")
    };
    let tabs = if toc.show_page_numbers {
        let leader = match toc.leader {
            "solid" => "underscore",
            "dashed" => "hyphen",
            "none" => "none",
            _ => "dot",
        };
        let pos = document.page_setup.as_ref().map_or(9026, |p| {
            ((p.width - p.margin_left - p.margin_right) * 20.).round() as u32
        });
        format!(r#"<w:tabs><w:tab w:val="right" w:leader="{leader}" w:pos="{pos}"/></w:tabs>"#)
    } else {
        String::new()
    };
    let tag = if toc.indent {
        "AgentBuff.Toc"
    } else {
        "AgentBuff.Toc.Flat"
    };
    let _ = write!(
        xml,
        r#"<w:sdt><w:sdtPr><w:tag w:val="{tag}"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p>{starts}<w:r><w:rPr>{font}<w:b/></w:rPr><w:t>{}</w:t></w:r>{ends}</w:p>"#,
        xml_escape(&toc.title)
    );
    let pages = if toc.show_page_numbers { "" } else { r" \n" };
    let outline = if document
        .blocks
        .iter()
        .any(|b| b.presentation.outline_level.is_some())
    {
        r" \u"
    } else {
        ""
    };
    let field = format!(
        r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-{}" \h{pages}{outline} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        toc.max_level
    );
    let mut empty = true;
    for item in toc.items(document) {
        if !empty {
            xml.push_str("</w:p>");
        }
        let _ = write!(
            xml,
            r#"<w:p><w:pPr>{tabs}<w:ind w:left="{}"/></w:pPr>"#,
            toc.depth(item.level) * 240
        );
        if empty {
            xml.push_str(&field);
            empty = false;
        }
        let anchor = block_anchor(&item.block_id);
        let _ = write!(
            xml,
            r#"<w:hyperlink w:anchor="{anchor}"><w:r>{run}<w:t xml:space="preserve">{}</w:t></w:r></w:hyperlink>"#,
            xml_escape(&item.text)
        );
        if toc.show_page_numbers {
            // Word resolves the page after repagination. Never invent a cached page.
            let _ = write!(
                xml,
                r#"<w:r><w:tab/></w:r><w:fldSimple w:instr=" PAGEREF {anchor} \h " w:dirty="true"><w:r><w:t/></w:r></w:fldSimple>"#
            );
        }
    }
    if empty {
        let _ = write!(xml, "<w:p><w:pPr>{tabs}</w:pPr>");
        xml.push_str(&field);
    }
    xml.push_str(r#"<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>"#);
}

pub fn gallery(e: &BytesStart<'_>) -> bool {
    local_name(e) == b"docPartGallery"
        && attr(e, "val").is_some_and(|v| {
            let name = v.trim().to_ascii_lowercase();
            name.contains("table of contents") || name == "toc"
        })
}

pub fn read(
    reader: &mut Reader<&[u8]>,
    tag: Option<&str>,
) -> Result<(serde_json::Value, Vec<String>), DocxError> {
    let mut names = Vec::new();
    let mut raw = serde_json::json!({});
    let mut title = String::new();
    let mut field = String::new();
    let mut depth = 1;
    // LibreOffice drops the SDT tag, but keeps the standalone heading
    // paragraph before the TOC field. Never use cached entries as a title.
    let tagged = matches!(tag, Some("AgentBuff.Toc" | "AgentBuff.Toc.Flat"));
    let mut in_title = true;
    let mut standalone_title = false;
    let mut instr = false;
    let mut text = false;
    let mut separated = false;
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e)
                if tagged && in_title && local_name(&e) == b"rFonts" =>
            {
                if let Some(font) = attr(&e, "eastAsia").or_else(|| attr(&e, "ascii")) {
                    raw["font"] = font.into();
                    if TocSettings::from_raw(&raw).font.is_none() {
                        raw.as_object_mut().unwrap().remove("font");
                    }
                }
            }
            Event::Start(e) | Event::Empty(e)
                if tagged
                    && local_name(&e) == b"tab"
                    && attr(&e, "val").as_deref() == Some("right") =>
            {
                match attr(&e, "leader").as_deref() {
                    Some("underscore") => raw["leader"] = "solid".into(),
                    Some("hyphen") => raw["leader"] = "dashed".into(),
                    Some("none") => raw["leader"] = "none".into(),
                    _ => {}
                }
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"bookmarkStart" => {
                if let Some(name) = attr(&e, "name") {
                    names.push(name);
                }
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"fldChar" => {
                in_title = false;
                separated |= attr(&e, "fldCharType").as_deref() == Some("separate");
            }
            Event::Start(e) => match local_name(&e).as_slice() {
                b"sdtContent" => depth += 1,
                b"instrText" => {
                    in_title = false;
                    instr = true;
                }
                b"hyperlink" | b"fldSimple" => in_title = false,
                b"t" => text = true,
                _ => {}
            },
            t @ (Event::Text(_) | Event::GeneralRef(_))
                if instr && !separated && field.len() < 1024 =>
            {
                field.push_str(&oo_xml::text(&t)?)
            }
            t @ (Event::Text(_) | Event::GeneralRef(_))
                if text && in_title && title.len() < 256 =>
            {
                title.push_str(&oo_xml::text(&t)?)
            }
            Event::End(e) => match end_local_name(&e).as_slice() {
                b"sdtContent" => {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                }
                b"instrText" => instr = false,
                b"t" => text = false,
                b"p" if in_title => {
                    standalone_title = true;
                    in_title = false;
                }
                _ => {}
            },
            Event::Eof => return Err(DocxError::UnexpectedEof("w:sdtContent")),
            _ => {}
        }
    }
    let code = field.to_ascii_lowercase();
    let parts: Vec<_> = code.split_whitespace().collect();
    if standalone_title
        && !title.trim().is_empty()
        && (tagged || parts.first() == Some(&"toc"))
        && title.chars().count() <= 48
    {
        raw["title"] = title.into();
        raw["indent"] = (tag != Some("AgentBuff.Toc.Flat")).into();
    }
    if parts.first() == Some(&"toc") {
        for pair in parts.windows(2) {
            if pair[0] == r"\o" {
                if let Some(n) = pair[1]
                    .trim_matches('"')
                    .strip_prefix("1-")
                    .and_then(|v| v.parse::<u8>().ok())
                    .filter(|v| (1..=9).contains(v))
                {
                    raw["maxLevel"] = n.into();
                }
            }
        }
        raw["showPageNumbers"] = (!parts.contains(&r"\n")).into();
    }
    Ok((raw, names))
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn untagged_toc_uses_only_a_standalone_title_before_the_field() {
        let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \o "1-2" \u \h</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>走访路线</w:t></w:r>"#;
        for (prefix, expected) in [
            (
                "<w:p><w:r><w:t>路线</w:t></w:r><w:r><w:t>索引</w:t></w:r></w:p>",
                Some("路线索引"),
            ),
            ("", None),
        ] {
            let xml = format!("<w:sdtContent>{prefix}<w:p>{field}</w:p></w:sdtContent>");
            let mut reader = Reader::from_str(&xml);
            reader.read_event().unwrap();
            let (raw, _) = read(&mut reader, None).unwrap();
            assert_eq!(raw["title"].as_str(), expected);
            assert_eq!(raw["maxLevel"], 2);
        }
    }
}
