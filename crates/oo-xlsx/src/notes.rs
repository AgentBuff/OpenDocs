//! Legacy Excel notes, separate from the grid and its revision history.
//! Author IDs, mentions, formulas, links, formatting and VML are never executed
//! or translated into collaboration identities.
use super::*;
use std::io::Seek;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const DRAWING: &str = r#"<legacyDrawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdNotesVml"/>"#;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxNote {
    pub sheet_id: String,
    pub row: u32,
    pub column: u32,
    pub text: String,
}

fn valid(note: &XlsxNote) -> Result<(), XlsxError> {
    if note.row >= 1_048_576
        || note.column >= 16_384
        || note.text.trim().is_empty()
        || note
            .text
            .chars()
            .any(|c| c.is_control() && !matches!(c, '\t' | '\n' | '\r'))
    {
        return Err(XlsxError::InvalidPart("XLSX 批注地址或正文无效".into()));
    }
    if note.text.len() > 10_000 {
        return Err(XlsxError::ResourceLimit(
            "单格批注不能超过 10000 字节".into(),
        ));
    }
    Ok(())
}

pub(super) fn validate(model: &SpreadsheetModel, notes: &[XlsxNote]) -> Result<(), XlsxError> {
    if notes.len() > 1000 {
        return Err(XlsxError::ResourceLimit(
            "工作簿批注不能超过 1000 条".into(),
        ));
    }
    let mut seen = BTreeSet::new();
    for note in notes {
        valid(note)?;
        if !model.sheets.iter().any(|s| s.id == note.sheet_id)
            || !seen.insert((&note.sheet_id, note.row, note.column))
        {
            return Err(XlsxError::InvalidPart("批注工作表不存在或地址重复".into()));
        }
    }
    Ok(())
}

pub(super) fn read<R: Read + Seek>(
    zip: &mut ImportArchive<R>,
    sheet: &str,
    id: &str,
    consumed: &mut BTreeSet<String>,
    notes: &mut Vec<XlsxNote>,
) -> Result<(), XlsxError> {
    let Some((dir, name)) = sheet.rsplit_once('/') else {
        return Ok(());
    };
    let path = format!("{dir}/_rels/{name}.rels");
    let Some(rels) = zip.read_xml_part(&path)? else {
        return Ok(());
    };
    let relationships = parse_relationships(&rels)?;
    for rel in relationships.values().filter(|rel| {
        rel.kind.as_deref()
            == Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments")
    }) {
        if rel.external {
            return Err(XlsxError::UnsupportedFeature("不支持外部批注文件".into()));
        }
        // Only package-local comments. Resolve one parent relative to the
        // worksheet, never extract a filename supplied by an archive.
        let target = if let Some(file) = rel.target.strip_prefix("../") {
            let parent = dir
                .rsplit_once('/')
                .ok_or_else(|| XlsxError::InvalidPart("无效批注路径".into()))?
                .0;
            normalize_target(&format!("{parent}/{file}"))?
        } else if rel.target.starts_with("/xl/") {
            normalize_target(&rel.target)?
        } else {
            normalize_target(&format!("{dir}/{}", rel.target))?
        };
        if !target.ends_with(".xml") || !consumed.insert(target.clone()) {
            return Err(XlsxError::InvalidPart("批注文件重复或无效".into()));
        }
        let bytes = read_part(zip, &target)?;
        let mut reader = Reader::from_reader(bytes.as_slice());
        let mut current: Option<XlsxNote> = None;
        let mut in_text = false;
        let mut in_run = false;
        let mut root = false;
        loop {
            match reader.read_event()? {
                Event::Start(e) => match e.local_name().as_ref() {
                    b"comments" => root = true,
                    b"comment" if root && current.is_none() => {
                        let (row, column) = parse_a1(&attr(&e, "ref").unwrap_or_default())?;
                        current = Some(XlsxNote {
                            sheet_id: id.to_owned(),
                            row,
                            column,
                            text: String::new(),
                        });
                    }
                    b"text" => in_text = current.is_some(),
                    b"t" => in_run = in_text,
                    _ => {}
                },
                Event::End(e) => match e.local_name().as_ref() {
                    b"t" => in_run = false,
                    b"text" => {
                        in_text = false;
                        in_run = false;
                    }
                    b"comment" => {
                        let note = current
                            .take()
                            .ok_or_else(|| XlsxError::InvalidPart("无效批注".into()))?;
                        if !note.text.trim().is_empty() {
                            valid(&note)?;
                            if notes.len() >= 1000 {
                                return Err(XlsxError::ResourceLimit(
                                    "工作簿批注不能超过 1000 条".into(),
                                ));
                            }
                            notes.push(note);
                        }
                    }
                    _ => {}
                },
                text @ (Event::Text(_) | Event::GeneralRef(_)) if in_run => {
                    if let Some(note) = &mut current {
                        note.text.push_str(&oo_xml::text(&text)?);
                    }
                }
                Event::CData(text) if in_run => {
                    if let Some(note) = &mut current {
                        note.text.push_str(&String::from_utf8_lossy(&text))
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        if !root || current.is_some() {
            return Err(XlsxError::InvalidPart("无效批注文件".into()));
        }
        if relationships.len() == 1 {
            consumed.insert(path.clone());
        }
    }
    Ok(())
}

pub(super) fn append(
    parts: &mut Vec<(String, String)>,
    n: usize,
    notes: &[&XlsxNote],
    rels: &mut Option<String>,
) {
    let mut xml = String::from(
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>AgentBuff Office</author></authors><commentList>"#,
    );
    let mut vml = String::from(
        r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"##,
    );
    for (index, note) in notes.iter().enumerate() {
        let _ = write!(
            xml,
            r#"<comment ref="{}{}" authorId="0"><text><t xml:space="preserve">{}</t></text></comment>"#,
            column_name(note.column),
            note.row + 1,
            xml_escape(&note.text)
        );
        let _ = write!(
            vml,
            r##"<v:shape id="_x0000_s{}" type="#_x0000_t202" style="position:absolute;width:144pt;height:80pt;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:textbox><div/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>{}</x:Row><x:Column>{}</x:Column></x:ClientData></v:shape>"##,
            1025 + index,
            note.row,
            note.column
        );
    }
    xml.push_str("</commentList></comments>");
    vml.push_str("</xml>");
    parts.push((format!("xl/comments{n}.xml"), xml));
    parts.push((format!("xl/drawings/vmlDrawing{n}.vml"), vml));
    let relations=rels.get_or_insert_with(||r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#.to_string());
    relations.insert_str(relations.len()-"</Relationships>".len(),&format!(r#"<Relationship Id="rIdNotes" Type="{REL}/comments" Target="../comments{n}.xml"/><Relationship Id="rIdNotesVml" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing{n}.vml"/>"#));
}
