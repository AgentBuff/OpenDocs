use super::*;

pub(super) const METADATA: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#;

pub(super) fn only_dynamic(xml: &[u8]) -> bool {
    let xml = String::from_utf8_lossy(xml);
    xml.contains("dynamicArrayProperties")
        && xml.contains("name=\"XLDAPR\"")
        && xml.matches("<metadataType ").count() == 1
        && !xml.contains("<valueMetadata")
}

// Only the declared followers of a supported formula
// are caches. A different formula in that area remains an obstruction.
#[derive(Default)]
pub(super) struct Arrays {
    pub unsupported: bool,
    followers: BTreeSet<(u32, u32)>,
}
impl Arrays {
    pub fn read(&mut self, raw: &mut RawCell) -> Result<(), XlsxError> {
        let Some(reference) = raw.reference.as_deref() else {
            return Ok(());
        };
        let (r, c) = parse_a1(reference)?;
        if raw.formula_type.as_deref() == Some("array") {
            let formula = formula_names::decode(raw.formula.as_deref().unwrap_or_default());
            let Some(range) = parse_range_ref(raw.array_ref.as_deref().unwrap_or(reference))?
            else {
                self.unsupported = true;
                return Ok(());
            };
            let name = formula
                .trim_start_matches('=')
                .trim_start()
                .split_once('(')
                .map(|v| v.0.trim());
            let array_function = oo_spreadsheet::rectangular_array_formula(&formula);
            if !(array_function || name.is_some_and(|s| s.eq_ignore_ascii_case("XLOOKUP")))
                || (range.start_row, range.start_column) != (r, c)
                || (!array_function && range.end_row != r && range.end_column != c)
                || range.end_row >= 1_048_576
                || range.end_column >= 16_384
                || u64::from(range.end_row - r + 1) * u64::from(range.end_column - c + 1) - 1
                    + self.followers.len() as u64
                    > 100_000
            {
                self.unsupported = true;
                return Ok(());
            }
            for row in r..=range.end_row {
                for column in c..=range.end_column {
                    if (row, column) != (r, c) {
                        self.followers.insert((row, column));
                    }
                }
            }
        } else if raw.formula.is_none() && self.followers.contains(&(r, c)) {
            raw.cell_type = None;
            raw.value = None;
            raw.inline_value.clear();
        }
        Ok(())
    }
    pub fn retain(&self, c: &CellModel) -> bool {
        !self.followers.contains(&(c.row, c.column))
            || c.style.is_some()
            || c.formula.is_some()
            || c.value.is_some()
    }
}
