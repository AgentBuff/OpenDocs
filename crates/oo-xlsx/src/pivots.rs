//! The extension preserves the exact editor definition, including layout
//! features with no mapping to a native SpreadsheetML table.
mod native;
mod reader;
mod recover;
use super::*;
pub(super) use native::package;
use oo_schema::SpreadsheetPivot;
pub(super) use reader::{read_native, shares_drawing_links};
pub(super) use recover::recover;

const URI: &str = "urn:agentbuff:docs:spreadsheet:pivots:v1";

pub(super) fn append(
    xml: &mut String,
    sheet: &SheetModel,
    sheets: &[SheetModel],
) -> Result<(), XlsxError> {
    if sheet.metadata.pivots.is_empty() {
        return Ok(());
    }
    let mut definitions = sheet.metadata.pivots.clone();
    for p in &mut definitions {
        let i = sheets
            .iter()
            .position(|s| s.id == p.source.sheet_id)
            .ok_or_else(|| XlsxError::InvalidPart("透视表来源工作表不存在".into()))?;
        // Match workbook_xml's numeric sheetId, independent of display names.
        p.source.sheet_id = (i + 1).to_string();
    }
    let json =
        serde_json::to_string(&definitions).map_err(|e| XlsxError::InvalidPart(e.to_string()))?;
    let _ = write!(
        xml,
        r#"<extLst><ext uri="{URI}"><ab:pivots xmlns:ab="{URI}" data="{}"/></ext></extLst>"#,
        xml_escape(&json)
    );
    Ok(())
}

/// Grant lossless status only to our complete, isolated extension list. Extra
/// extensions keep the existing unsupported-feature diagnostic in strict mode.
pub(super) fn read(
    xml: &[u8],
    book: &[(String, String)],
    sheet: &mut SheetModel,
) -> Result<bool, XlsxError> {
    if !xml.windows(7).any(|b| b == b"<extLst") {
        return Ok(false);
    }
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(true);
    let mut depth = 0;
    let mut found = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) if depth == 1 && e.name().as_ref() == b"extLst" => {
                if found.is_some() {
                    return Ok(false);
                }
                let Event::Start(ext) = reader.read_event()? else {
                    return Ok(false);
                };
                if ext.name().as_ref() != b"ext" || attr(&ext, "uri").as_deref() != Some(URI) {
                    return Ok(false);
                }
                let Event::Empty(p) = reader.read_event()? else {
                    return Ok(false);
                };
                if p.name().as_ref() != b"ab:pivots" || attr(&p, "ab").as_deref() != Some(URI) {
                    return Ok(false);
                }
                let data = attr(&p, "data")
                    .ok_or_else(|| XlsxError::InvalidPart("缺少透视表定义".into()))?;
                let mut entries: Vec<SpreadsheetPivot> = serde_json::from_str(&data)
                    .map_err(|e| XlsxError::InvalidPart(format!("无效的透视表定义 {e}")))?;
                for entry in &mut entries {
                    let mut targets = book.iter().filter(|(key, _)| key == &entry.source.sheet_id);
                    let Some((_, id)) = targets.next() else {
                        return Err(XlsxError::InvalidPart("缺少透视表来源".into()));
                    };
                    if targets.next().is_some() {
                        return Err(XlsxError::InvalidPart("透视表来源标识重复".into()));
                    }
                    entry.source.sheet_id = id.clone();
                }
                if !matches!(reader.read_event()?,Event::End(e) if e.name().as_ref()==b"ext")
                    || !matches!(reader.read_event()?,Event::End(e) if e.name().as_ref()==b"extLst")
                {
                    return Ok(false);
                }
                found = Some(entries);
            }
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"extLst" => {
                return Ok(false)
            }
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => break,
            _ => {}
        }
    }
    if let Some(pivots) = found {
        sheet.metadata.pivots = pivots;
        Ok(true)
    } else {
        Ok(false)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn forward_pivot_source_rebinds_with_special_characters_and_unknown_extensions_stay_reported() {
        let model:SpreadsheetModel=serde_json::from_value(serde_json::json!({"sheets":[
            {"id":"out","name":"结果","metadata":{"pivots":[{"id":"ab","source":{"sheetId":"src","range":{"startRow":0,"endRow":1,"startColumn":0,"endColumn":1}},
            "fields":{"rowField":0,"valueField":1,"valueLabel":"<额>&","filterField":0,"filterValue":"O'Brien","aggregation":"sum"},
            "output":{"startRow":0,"endRow":2,"startColumn":0,"endColumn":1}}]},
            "cells":[{"row":0,"column":0,"value":"地区"},{"row":0,"column":1,"value":"金额"},{"row":1,"column":0,"value":"O'Brien"},{"row":1,"column":1,"value":42},{"row":2,"column":0,"value":"总计"},{"row":2,"column":1,"value":42}]},
            {"id":"src","name":"O'Brien","cells":[{"row":0,"column":0,"value":"地区"},{"row":0,"column":1,"value":"金额"},{"row":1,"column":0,"value":"O'Brien"},{"row":1,"column":1,"value":42}]}
        ]})).unwrap();
        let mut parsed = read_xlsx(&write_xlsx(&model).unwrap()).unwrap();
        let pivot = &parsed.sheets[0].metadata.pivots[0];
        assert_eq!(pivot.source.sheet_id, parsed.sheets[1].id);
        assert_eq!(pivot.fields, model.sheets[0].metadata.pivots[0].fields);
        assert_eq!(parsed.sheets[0].cells[3].value, Some(Value::from(42)));
        let mut xml = "<worksheet>".to_string();
        append(&mut xml, &model.sheets[0], &model.sheets).unwrap();
        xml.push_str("<extLst><ext uri=\"unknown\"/></extLst></worksheet>");
        assert!(!read(
            xml.as_bytes(),
            &[("2".into(), "sheet-2".into())],
            &mut parsed.sheets[0]
        )
        .unwrap());
    }
}

#[cfg(test)]
mod native_tests;
