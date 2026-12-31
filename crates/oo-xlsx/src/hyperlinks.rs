//! Web hyperlinks are worksheet relationships, never formulas or downloaded resources.
use super::*;
use std::io::Seek;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn links(sheet: &SheetModel) -> Vec<(&CellModel, &str)> {
    let mut cells: Vec<_> = sheet
        .cells
        .iter()
        .filter_map(|c| c.hyperlink().map(|href| (c, href)))
        .collect();
    cells.sort_unstable_by_key(|(c, _)| (c.row, c.column));
    cells
}

fn tooltip_attr(cell: &CellModel) -> String {
    cell.link_tooltip()
        .map(|tip| format!(r#" tooltip="{}""#, xml_escape(tip)))
        .unwrap_or_default()
}

pub(super) fn append_xml(xml: &mut String, sheet: &SheetModel, sheets: &[SheetModel]) {
    let cells = links(sheet);
    let internal = sheet
        .cells
        .iter()
        .filter_map(|c| c.internal_link().map(|link| (c, link)))
        .collect::<Vec<_>>();
    if cells.is_empty() && internal.is_empty() {
        return;
    }
    let _ = write!(xml, r#"<hyperlinks xmlns:r="{REL}">"#);
    for (index, (cell, _)) in cells.iter().enumerate() {
        let _ = write!(
            xml,
            r#"<hyperlink ref="{}{}" r:id="rIdLink{}"{}/>"#,
            column_name(cell.column),
            cell.row + 1,
            index + 1,
            tooltip_attr(cell)
        );
    }
    for (cell, link) in internal {
        let Some(target) = sheets.iter().find(|s| s.id == link.sheet_id) else {
            continue;
        };
        let r = link.range;
        let address = if r.start_row == r.end_row && r.start_column == r.end_column {
            format!("{}{}", column_name(r.start_column), r.start_row + 1)
        } else {
            range_ref(r)
        };
        let location = match &link.named_range {
            Some(key) => match &key.scope_sheet_id {
                None => key.name.clone(),
                Some(id) => {
                    let Some(scope) = sheets.iter().find(|s| &s.id == id) else {
                        continue;
                    };
                    format!("'{}'!{}", scope.name.replace("'", "''"), key.name)
                }
            },
            None => format!("'{}'!{}", target.name.replace("'", "''"), address),
        };
        let _ = write!(
            xml,
            r#"<hyperlink ref="{}{}" location="{}"{}/>"#,
            column_name(cell.column),
            cell.row + 1,
            xml_escape(&location),
            tooltip_attr(cell)
        );
    }
    xml.push_str("</hyperlinks>");
}

// Charts and hyperlinks must share exactly one .rels part per worksheet.
pub(super) fn relationships(sheet: &SheetModel, drawing: Option<usize>) -> Option<String> {
    let cells = links(sheet);
    if cells.is_empty() && drawing.is_none() {
        return None;
    }
    let mut xml = format!(r#"<Relationships xmlns="{RELS}">"#);
    if let Some(n) = drawing {
        let _ = write!(
            xml,
            r#"<Relationship Id="rIdDrawing" Type="{REL}/drawing" Target="../drawings/drawing{n}.xml"/>"#
        );
    }
    for (index, (_, href)) in cells.iter().enumerate() {
        let _ = write!(
            xml,
            r#"<Relationship Id="rIdLink{}" Type="{REL}/hyperlink" Target="{}" TargetMode="External"/>"#,
            index + 1,
            xml_escape(href)
        );
    }
    xml.push_str("</Relationships>");
    Some(xml)
}

pub(super) struct Destinations<'a> {
    sheets: &'a HashMap<String, String>,
    names: HashMap<(&'a str, String), &'a oo_schema::SpreadsheetNamedRange>,
}

impl<'a> Destinations<'a> {
    pub fn new(
        sheets: &'a HashMap<String, String>,
        names: &'a [oo_schema::SpreadsheetNamedRange],
    ) -> Self {
        Self {
            sheets,
            names: names
                .iter()
                .map(|n| {
                    (
                        (
                            n.scope_sheet_id.as_deref().unwrap_or_default(),
                            n.name.to_ascii_lowercase(),
                        ),
                        n,
                    )
                })
                .collect(),
        }
    }
}

fn parse_location(
    location: &str,
    current: &str,
    destinations: &Destinations<'_>,
) -> Option<oo_schema::CellLinkTarget> {
    let (sheet_id, address) = if let Some((name, address)) = location.rsplit_once('!') {
        let name = if let Some(quoted) = name.strip_prefix('\'') {
            let quoted = quoted.strip_suffix('\'')?;
            let name = quoted.replace("''", "'");
            if name.replace("'", "''") != quoted {
                return None;
            }
            name
        } else {
            name.to_owned()
        };
        (
            destinations
                .sheets
                .get(&name)
                .filter(|id| !id.is_empty())?
                .clone(),
            address,
        )
    } else {
        (current.to_owned(), location)
    };
    // A bare name identifies a workbook definition. A qualified name uses
    // the named sheet as its scope, which can differ from its destination.
    let scope = if location.contains('!') {
        sheet_id.as_str()
    } else {
        ""
    };
    if let Some(named) = destinations
        .names
        .get(&(scope, address.to_ascii_lowercase()))
    {
        return Some((*named).into());
    }
    let mut clean = Vec::new();
    for part in address.split(':') {
        let part = part.strip_prefix('$').unwrap_or(part);
        let end = part.find(|c: char| !c.is_ascii_alphabetic())?;
        let (column, row) = part.split_at(end);
        let row = row.strip_prefix('$').unwrap_or(row);
        if !row.bytes().all(|b| b.is_ascii_digit()) || clean.len() >= 2 {
            return None;
        }
        clean.push(format!("{column}{row}"));
    }
    let range = parse_range_ref(&clean.join(":")).ok()??;
    (range.end_row < 1_048_576 && range.end_column < 16_384).then_some(oo_schema::CellLinkTarget {
        sheet_id,
        range,
        named_range: None,
    })
}

pub(super) fn read<R: Read + Seek>(
    archive: &mut ImportArchive<R>,
    target: &str,
    xml: &[u8],
    sheet: &mut SheetModel,
    destinations: &Destinations<'_>,
    consumed: &mut BTreeSet<String>,
    losses: &mut Vec<XlsxUnsupportedPart>,
) -> Result<(), XlsxError> {
    if !xml.windows(9).any(|part| part == b"hyperlink") {
        return Ok(());
    }
    let (dir, name) = target
        .rsplit_once('/')
        .ok_or_else(|| XlsxError::InvalidPart(target.into()))?;
    let path = format!("{dir}/_rels/{name}.rels");
    let relationships = match archive.read_xml_part(&path)? {
        Some(bytes) => parse_relationships(&bytes)?,
        None => HashMap::new(),
    };
    let mut used = BTreeSet::new();
    let mut reader = Reader::from_reader(xml);
    let by_cell: HashMap<_, _> = sheet
        .cells
        .iter()
        .enumerate()
        .map(|(i, c)| ((c.row, c.column), i))
        .collect();
    let mut unsupported = false;
    loop {
        match reader.read_event()? {
            Event::Empty(event) | Event::Start(event)
                if event.local_name().as_ref() == b"hyperlink" =>
            {
                let Some((index, key, value)) = (|| {
                    let reference = attr(&event, "ref")?;
                    let pos = parse_a1(&reference).ok()?;
                    let index = *by_cell.get(&pos)?;
                    if sheet.cells[index]
                        .attrs
                        .contains_key(oo_schema::CELL_HYPERLINK)
                        || sheet.cells[index]
                            .attrs
                            .contains_key(oo_schema::CELL_INTERNAL_LINK)
                    {
                        return None;
                    }
                    if let Some(location) = attr(&event, "location") {
                        if attr(&event, "id").is_some() {
                            return None;
                        }
                        let link = parse_location(&location, &sheet.id, destinations)?;
                        return Some((
                            index,
                            oo_schema::CELL_INTERNAL_LINK,
                            serde_json::json!(link),
                        ));
                    }
                    let id = attr(&event, "id")?;
                    let rel = relationships.get(&id)?;
                    if !rel.external || rel.kind.as_deref() != Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink")
                        || oo_schema::web_link(&rel.target).is_none() {
                        return None;
                    }
                    used.insert(id);
                    Some((
                        index,
                        oo_schema::CELL_HYPERLINK,
                        Value::String(rel.target.clone()),
                    ))
                })() else {
                    unsupported = true;
                    continue;
                };
                if let Some(tip) = attr(&event, "tooltip") {
                    if oo_schema::valid_link_tooltip(&tip) {
                        sheet.cells[index]
                            .attrs
                            .insert(oo_schema::CELL_LINK_TOOLTIP.into(), Value::String(tip));
                    } else {
                        unsupported = true;
                    }
                }
                if attr(&event, "display").is_some_and(|v| {
                    sheet.cells[index].value.as_ref().and_then(Value::as_str) != Some(&v)
                }) {
                    unsupported = true;
                }
                sheet.cells[index].attrs.insert(key.into(), value);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if !used.is_empty() && used.len() == relationships.len() {
        consumed.insert(path);
    }
    if unsupported {
        losses.push(XlsxUnsupportedPart {
            part: target.into(),
            reason: "unsupported worksheet hyperlink, target or display metadata".into(),
        });
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn absolute_local_and_quoted_targets_reject_malformed_or_ambiguous_locations() {
        let sheets = HashMap::from([
            ("O'Brien!".into(), "target".into()),
            ("duplicate".into(), String::new()),
        ]);
        let destinations = Destinations::new(&sheets, &[]);
        let parse = |s| parse_location(s, "local", &destinations);
        assert_eq!(parse("A1").unwrap().sheet_id, "local");
        let target = parse("'O''Brien!'!$B$2:$C$4").unwrap();
        assert_eq!(target.sheet_id, "target");
        assert_eq!(
            target.range,
            GridRange {
                start_row: 1,
                start_column: 1,
                end_row: 3,
                end_column: 2
            }
        );
        for invalid in [
            "duplicate!A1",
            "[remote.xlsx]Data!A1",
            "A1:",
            "$A$$2",
            "A1:B2:C3",
            "XFE1",
            "A1048577",
            "'O'Brien!'!B2",
        ] {
            assert!(parse(invalid).is_none(), "{invalid}");
        }
    }
}
