use super::*;
use std::io::Seek;

/// A native table paired with an extension is lossless only when the entire
/// representation matches, including every cache record and relationship.
/// Foreign/modified parts remain visible in the normal loss report.
pub(crate) fn read_native<R: Read + Seek>(
    archive: &mut ImportArchive<R>,
    book: &[u8],
    links: &[u8],
    model: &SpreadsheetModel,
    consumed: &mut BTreeSet<String>,
) -> Result<(), XlsxError> {
    let package = native::package(model);
    if package.parts.is_empty() {
        return Ok(());
    }
    let types = read_part(archive, CONTENT_TYPES)?;
    if !String::from_utf8_lossy(book).ends_with(&format!(
        "<pivotCaches>{}</pivotCaches></workbook>",
        package.caches
    )) || !String::from_utf8_lossy(links)
        .ends_with(&format!("{}</Relationships>", package.cache_links))
        || !String::from_utf8_lossy(&types).ends_with(&format!("{}</Types>", package.types))
    {
        return Ok(());
    }
    let mut paths = Vec::new();
    for (n, extra) in package.links {
        let path = format!("xl/worksheets/_rels/sheet{n}.xml.rels");
        let Some(raw) = archive.read_xml_part(&path)? else {
            return Ok(());
        };
        let Some(base) = String::from_utf8_lossy(&raw)
            .strip_suffix("</Relationships>")
            .and_then(|x| x.strip_suffix(&extra))
            .map(|s| format!("{s}</Relationships>"))
        else {
            return Ok(());
        };
        let sheet = &model.sheets[n - 1];
        let drawing =
            (!sheet.metadata.charts.is_empty() || !sheet.metadata.media.is_empty()).then_some(n);
        let expected = hyperlinks::relationships(sheet, drawing).unwrap_or_else(|| {
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#.into()
        });
        if base != expected {
            return Ok(());
        }
        paths.push(path);
    }
    for (path, xml) in package.parts {
        if archive.read_xml_part(&path)?.as_deref() != Some(xml.as_bytes()) {
            return Ok(());
        }
        paths.push(path);
    }
    consumed.extend(paths);
    Ok(())
}

/// A drawing and a native pivot share a worksheet relationship file. Check
/// the chart portion exactly, leaving consumption of the whole file to the
/// pivot reader after validating both the workbook and the cache.
pub(crate) fn shares_drawing_links(raw: &[u8], expected: Option<&str>) -> bool {
    let Some(prefix) = expected.and_then(|s| s.strip_suffix("</Relationships>")) else {
        return false;
    };
    let Some(rest) = std::str::from_utf8(raw)
        .ok()
        .and_then(|s| s.strip_prefix(prefix))
    else {
        return false;
    };
    rest.starts_with(r#"<Relationship Id="rIdPivot"#) && rest.ends_with("</Relationships>")
}
