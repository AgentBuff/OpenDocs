//! DrawingML images and labelled file shapes share the worksheet's chart
//! drawing. The extension preserves placement mode and stable asset identity.
//! Attachments are inert package parts: no executable OLE or external links.
use super::*;
use oo_schema::{SheetMedia, SheetMediaKind};
use std::io::Seek;

const NS: &str = "urn:agentbuff:spreadsheet:media:1";

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxAsset {
    pub file_name: String,
    pub content_type: String,
    pub bytes: Vec<u8>,
}

#[derive(serde::Serialize, serde::Deserialize)]
pub(super) struct Entry {
    pub item: SheetMedia,
    pub name: String,
}

fn invalid() -> XlsxError {
    XlsxError::InvalidPart("图片或附件的内容、名称或资源引用无效".into())
}

fn extension(item: &SheetMedia) -> Result<&'static str, XlsxError> {
    if item.relationship == SheetMediaKind::Attachment {
        return Ok("bin");
    }
    match item.content_type.as_str() {
        "image/png" => Ok("png"),
        "image/jpeg" => Ok("jpeg"),
        "image/gif" => Ok("gif"),
        "image/webp" => Ok("webp"),
        _ => Err(invalid()),
    }
}

impl Entry {
    fn validate(&self, asset: &XlsxAsset) -> Result<(), XlsxError> {
        let bytes = &asset.bytes;
        if self.name.trim().is_empty()
            || self.name.len() > 1024
            || self.name.contains(['/', '\\'])
            || self.name.chars().any(char::is_control)
            || asset.content_type != self.item.content_type
            || asset.file_name != self.name
            || bytes.is_empty()
            || bytes.len() > 32 * 1024 * 1024
        {
            return Err(invalid());
        }
        let matches = match extension(&self.item)? {
            "png" => bytes.starts_with(b"\x89PNG\r\n\x1a\n"),
            "jpeg" => bytes.starts_with(&[255, 216, 255]),
            "gif" => bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a"),
            "webp" => bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP"),
            "bin" => true,
            _ => false,
        };
        if !matches {
            return Err(invalid());
        }
        Ok(())
    }
}

pub(super) fn part(item: &SheetMedia, n: usize, i: usize) -> Result<String, XlsxError> {
    let extension = extension(item)?;
    Ok(format!("xl/media/item{n}_{i}.{extension}"))
}

pub(super) fn entries(
    sheet: &SheetModel,
    assets: &BTreeMap<String, XlsxAsset>,
) -> Result<Vec<Entry>, XlsxError> {
    sheet
        .metadata
        .media
        .iter()
        .map(|item| {
            let asset = assets.get(&item.target).ok_or_else(invalid)?;
            let entry = Entry {
                item: item.clone(),
                name: asset.file_name.clone(),
            };
            entry.validate(asset)?;
            Ok(entry)
        })
        .collect()
}

pub(super) fn append(
    xml: &mut String,
    links: &mut String,
    n: usize,
    chart_count: usize,
    media: &[Entry],
) -> Result<(), XlsxError> {
    for (index, entry) in media.iter().enumerate() {
        let i = index + 1;
        let object = chart_count + i;
        let path = part(&entry.item, n, i)?;
        let target = &path[3..];
        let r = entry.item.anchor;
        let tag = xml_escape(&serde_json::to_string(entry).map_err(|_| invalid())?);
        let name = xml_escape(&entry.name);
        let nv = format!(
            r#"<xdr:cNvPr id="{object}" name="{name}" descr="{name}"><a:extLst><a:ext uri="{NS}"><ab:media xmlns:ab="{NS}" data="{tag}"/></a:ext></a:extLst></xdr:cNvPr>"#
        );
        let _ = write!(xml, r#"<xdr:twoCellAnchor editAs="twoCell">"#);
        for (key, row, col) in [
            ("from", r.start_row, r.start_column),
            (
                "to",
                r.end_row.checked_add(1).ok_or_else(invalid)?,
                r.end_column.checked_add(1).ok_or_else(invalid)?,
            ),
        ] {
            let _ = write!(
                xml,
                r#"<xdr:{key}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{key}>"#
            );
        }
        if entry.item.relationship == SheetMediaKind::Attachment {
            let _ = write!(
                xml,
                r#"<xdr:sp><xdr:nvSpPr>{nv}<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="E6EFFF"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{name}</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#
            );
            let _ = write!(
                links,
                r#"<Relationship Id="rIdMedia{i}" Type="{NS}/attachment" Target="../{target}"/>"#
            );
        } else {
            let _ = write!(
                xml,
                r#"<xdr:pic><xdr:nvPicPr>{nv}<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdMedia{i}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>"#
            );
            let _ = write!(
                links,
                r#"<Relationship Id="rIdMedia{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../{target}"/>"#
            );
        }
        xml.push_str("<xdr:clientData/></xdr:twoCellAnchor>");
    }
    Ok(())
}

pub(super) fn parse(xml: &[u8]) -> Result<Vec<Entry>, XlsxError> {
    let mut reader = Reader::from_reader(xml);
    let mut entries = Vec::new();
    loop {
        match reader.read_event()? {
            Event::Empty(e)
                if e.name().as_ref() == b"ab:media" && attr(&e, "ab").as_deref() == Some(NS) =>
            {
                let data = attr(&e, "data").ok_or_else(invalid)?;
                entries.push(serde_json::from_str(&data).map_err(|_| invalid())?);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(entries)
}

pub(super) fn load<R: Read + Seek>(
    archive: &mut ImportArchive<R>,
    n: usize,
    entries: Vec<Entry>,
    sheet: &mut SheetModel,
    assets: &mut BTreeMap<String, XlsxAsset>,
    parts: &mut Vec<String>,
) -> Result<(), XlsxError> {
    for (idx, entry) in entries.into_iter().enumerate() {
        let path = part(&entry.item, n, idx + 1)?;
        let asset = XlsxAsset {
            file_name: entry.name.clone(),
            content_type: entry.item.content_type.clone(),
            bytes: archive.read_part(&path)?.ok_or_else(invalid)?,
        };
        entry.validate(&asset)?;
        if assets
            .get(&entry.item.target)
            .is_some_and(|existing| existing != &asset)
        {
            return Err(invalid());
        }
        assets.insert(entry.item.target.clone(), asset);
        sheet.metadata.media.push(entry.item);
        parts.push(path);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{GridRange, SpreadsheetChart, SpreadsheetChartType};
    #[test]
    fn embedded_media_roundtrips_with_charts_and_missing_bytes_fail_closed() {
        let mut sheet = SheetModel {
            id: "sheet-1".into(),
            name: "门店".into(),
            metadata: Default::default(),
            cells: vec![],
        };
        let mut assets = BTreeMap::new();
        for (i, kind) in [
            SheetMediaKind::CellImage,
            SheetMediaKind::FloatingImage,
            SheetMediaKind::Attachment,
        ]
        .into_iter()
        .enumerate()
        {
            let image = kind != SheetMediaKind::Attachment;
            let target = format!("file-{i}");
            let content_type = if image { "image/png" } else { "text/plain" }.to_string();
            let row = i as u32;
            assets.insert(
                target.clone(),
                XlsxAsset {
                    file_name: format!("门店 & {i}.{}", if image { "png" } else { "txt" }),
                    content_type: content_type.clone(),
                    bytes: if image {
                        b"\x89PNG\r\n\x1a\nfixture".to_vec()
                    } else {
                        b"report".to_vec()
                    },
                },
            );
            sheet.metadata.media.push(SheetMedia {
                id: format!("m{i}"),
                relationship: kind,
                content_type,
                target,
                anchor: GridRange {
                    start_row: row,
                    end_row: row + if i == 1 { 2 } else { 0 },
                    start_column: row,
                    end_column: row,
                },
            });
        }
        let mut book = SpreadsheetModel {
            sheets: vec![sheet],
            ..Default::default()
        };
        for charts in [false, true] {
            if charts {
                book.sheets[0].metadata.charts.push(SpreadsheetChart {
                    id: "c".into(),
                    title: "测试".into(),
                    chart_type: SpreadsheetChartType::Column,
                    range: GridRange {
                        end_column: 2,
                        end_row: 2,
                        ..Default::default()
                    },
                    series_in_rows: false,
                    show_legend: true,
                    show_data_labels: false,
                    frame: None,
                });
            }
            let bytes = write_xlsx_with_assets(&book, &assets).unwrap();
            let imported = read_xlsx_with_report(&bytes).unwrap();
            assert!(
                imported.unsupported_parts.is_empty(),
                "{:?}",
                imported.unsupported_parts
            );
            assert_eq!(imported.model.sheets[0].metadata, book.sheets[0].metadata);
            assert_eq!(imported.assets, assets);
        }
        assert!(write_xlsx(&book).is_err());
        assets.get_mut("file-0").unwrap().bytes = b"not an image".to_vec();
        assert!(write_xlsx_with_assets(&book, &assets).is_err());
        assets.remove("file-0");
        assert!(write_xlsx_with_assets(&book, &assets).is_err());
    }
}
