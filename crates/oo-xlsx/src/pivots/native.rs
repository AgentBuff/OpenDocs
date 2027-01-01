//! Native SpreadsheetML tables are an additional representation of the same
//! authorized projection. Never evaluate a formula, open a link or consult the
//! original file here. Unrepresentable layouts retain their cells and extension.
mod axis;
use super::*;
use axis::Axis;
use oo_schema::{PivotAggregation, PivotBase, PivotFields, PivotItem, PivotShowAs};
use std::collections::HashSet;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const PART_LIMIT: usize = 16 * 1024 * 1024;

#[derive(Default)]
pub(crate) struct Package {
    pub parts: Vec<(String, String)>,
    pub links: BTreeMap<usize, String>,
    pub caches: String,
    pub cache_links: String,
    pub types: String,
}

fn relationship(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn insert(xml: &mut String, end: &str, addition: &str) {
    let offset = xml.strip_suffix(end).expect("writer-generated XML").len();
    xml.insert_str(offset, addition);
}

impl Package {
    fn add(&mut self, n: usize, id: usize, table: String, cache: String, records: String) {
        let link = format!("rIdPivot{id}");
        self.links.entry(n).or_default().push_str(&relationship(
            &link,
            "pivotTable",
            &format!("../pivotTables/pivotTable{id}.xml"),
        ));
        self.cache_links.push_str(&relationship(
            &link,
            "pivotCacheDefinition",
            &format!("pivotCache/pivotCacheDefinition{id}.xml"),
        ));
        let _ = write!(self.caches, r#"<pivotCache cacheId="{id}" r:id="{link}"/>"#);
        for (dir, kind, xml) in [
            ("pivotTables", "pivotTable", table),
            ("pivotCache", "pivotCacheDefinition", cache),
            ("pivotCache", "pivotCacheRecords", records),
        ] {
            let path = format!("xl/{dir}/{kind}{id}.xml");
            let _ = write!(
                self.types,
                r#"<Override PartName="/{path}" ContentType="{CONTENT}.{kind}+xml"/>"#
            );
            self.parts.push((path, xml));
        }
        for (dir, from, kind, target) in [
            (
                "pivotTables",
                "pivotTable",
                "pivotCacheDefinition",
                format!("../pivotCache/pivotCacheDefinition{id}.xml"),
            ),
            (
                "pivotCache",
                "pivotCacheDefinition",
                "pivotCacheRecords",
                format!("pivotCacheRecords{id}.xml"),
            ),
        ] {
            let rel = relationship("rId1", kind, &target);
            self.parts.push((
                format!("xl/{dir}/_rels/{from}{id}.xml.rels"),
                format!(r#"<Relationships xmlns="{RELS}">{rel}</Relationships>"#),
            ));
        }
    }
    pub fn append(self, parts: &mut Vec<(String, String)>) {
        if self.parts.is_empty() {
            return;
        }
        for (name, xml) in parts.iter_mut() {
            match name.as_str() {
                WORKBOOK => insert(
                    xml,
                    "</workbook>",
                    &format!("<pivotCaches>{}</pivotCaches>", self.caches),
                ),
                WORKBOOK_RELS => insert(xml, "</Relationships>", &self.cache_links),
                CONTENT_TYPES => insert(xml, "</Types>", &self.types),
                _ => {}
            }
        }
        for (n, links) in self.links {
            let path = format!("xl/worksheets/_rels/sheet{n}.xml.rels");
            if let Some((_, xml)) = parts.iter_mut().find(|(name, _)| *name == path) {
                insert(xml, "</Relationships>", &links);
            } else {
                parts.push((
                    path,
                    format!(r#"<Relationships xmlns="{RELS}">{links}</Relationships>"#),
                ));
            }
        }
        parts.extend(self.parts);
    }
}

type Cells<'a> = HashMap<(u32, u32), &'a CellModel>;

fn cells(s: &SheetModel) -> Cells<'_> {
    s.cells.iter().map(|c| ((c.row, c.column), c)).collect()
}

pub(crate) fn package(model: &SpreadsheetModel) -> Package {
    let mut out = Package::default();
    let mut indexes = HashMap::new();
    let mut remaining = oo_schema::MAX_PIVOT_SOURCE;
    let mut bytes_left = 64 * 1024 * 1024;
    let mut id = 0;
    for (i, sheet) in model.sheets.iter().enumerate() {
        for p in &sheet.metadata.pivots {
            let f = &p.fields;
            // Each cache field has just one axis in SpreadsheetML.
            let row_fields =
                std::iter::once(f.row_field).chain(f.row_levels.iter().map(|v| v.field));
            if f.column_field
                .into_iter()
                .chain(f.column_levels.iter().map(|v| v.field))
                .any(|col| row_fields.clone().any(|row| row == col))
            {
                continue;
            }
            let r = p.source.range;
            let size = u64::from(r.end_row - r.start_row + 1)
                * u64::from(r.end_column - r.start_column + 1);
            if size > remaining || id >= 256 {
                continue;
            }
            remaining -= size;
            let Some(source) = model.sheets.iter().find(|s| s.id == p.source.sheet_id) else {
                continue;
            };
            indexes.entry(&source.id).or_insert_with(|| cells(source));
            indexes.entry(&sheet.id).or_insert_with(|| cells(sheet));
            // Calc inserts another header row for column dimensions. Do not
            // let a native refresh overwrite content below this footprint.
            if f.column_field.is_some() {
                let below = p.output.end_row + 1;
                if below >= 1_048_576
                    || (p.output.start_column..=p.output.end_column)
                        .any(|col| indexes[&sheet.id].contains_key(&(below, col)))
                    || sheet
                        .metadata
                        .merged_ranges
                        .iter()
                        .chain(sheet.metadata.media.iter().map(|m| &m.anchor))
                        .chain(sheet.metadata.pivots.iter().map(|p| &p.output))
                        .any(|r| {
                            r.start_row <= below
                                && r.end_row >= below
                                && r.start_column <= p.output.end_column
                                && r.end_column >= p.output.start_column
                        })
                {
                    continue;
                }
            }
            let Some((table, cache, records)) = build(
                p,
                &source.name,
                &indexes[&source.id],
                &indexes[&sheet.id],
                id + 1,
            ) else {
                continue;
            };
            let bytes = table.len() + cache.len() + records.len();
            if bytes > bytes_left || table.len().max(cache.len()).max(records.len()) > PART_LIMIT {
                continue;
            }
            bytes_left -= bytes;
            id += 1;
            out.add(i + 1, id, table, cache, records);
        }
    }
    out
}

#[derive(Default)]
struct Field {
    name: String,
    keys: HashMap<String, usize>,
    members: Vec<String>,
    items: String,
    numbers: usize,
    blanks: bool,
    strings: bool,
    booleans: bool,
}

fn text(v: &str) -> Option<String> {
    (!v.contains(['\n', '\r', '\t']) && v.len() <= 32767).then(|| xml_escape(v))
}

impl Field {
    fn push(&mut self, value: Option<&Value>) -> Option<usize> {
        let (kind, key) = match value {
            None | Some(Value::Null) => ("m", String::new()),
            Some(Value::String(v)) if v.is_empty() => ("m", String::new()),
            Some(Value::String(v)) => ("s", v.clone()),
            Some(Value::Number(v)) => ("n", v.as_f64()?.to_string()),
            Some(Value::Bool(v)) => ("b", v.to_string()),
            _ => return None,
        };
        let token = format!("{kind}{key}");
        if let Some(index) = self.keys.get(&token) {
            return Some(*index);
        }
        let index = self.members.len();
        match kind {
            "m" => {
                self.blanks = true;
                self.items.push_str("<m/>");
            }
            "n" => {
                self.numbers += 1;
                let _ = write!(self.items, r#"<n v="{key}"/>"#);
            }
            "b" => {
                self.booleans = true;
                let _ = write!(self.items, r#"<b v="{}"/>"#, u8::from(key == "true"));
            }
            _ => {
                self.strings = true;
                let _ = write!(self.items, r#"<s v="{}"/>"#, text(&key)?);
            }
        }
        self.members.push(key);
        self.keys.insert(token, index);
        Some(index)
    }
    fn append(&self, xml: &mut String) {
        let mixed = self.strings as u8 + self.booleans as u8 + (self.numbers > 0) as u8 > 1;
        let _ = write!(
            xml,
            r#"<cacheField name="{}"><sharedItems count="{}" containsBlank="{}" containsString="{}" containsNumber="{}" containsMixedTypes="{}" containsSemiMixedTypes="{}">{}</sharedItems></cacheField>"#,
            xml_escape(&self.name),
            self.members.len(),
            self.blanks as u8,
            (self.strings || self.booleans) as u8,
            (self.numbers > 0) as u8,
            mixed as u8,
            (self.strings || self.booleans || self.blanks) as u8,
            self.items
        );
    }
}

struct Records {
    fields: Vec<Field>,
    records: String,
    selected: HashSet<usize>,
}

// A report filter changes the displayed axes, never the authorized source
// range. Keep all members available for switching the filter after export.
fn source_records(
    r: GridRange,
    src: &Cells,
    f: &PivotFields,
    rows: &mut Axis,
    cols: &mut Axis,
) -> Option<Records> {
    let mut names = HashSet::new();
    let mut fields = Vec::new();
    for c in r.start_column..=r.end_column {
        let name = src.get(&(r.start_row, c))?.value.as_ref()?.as_str()?;
        if name.trim().is_empty()
            || name.chars().count() > 255
            || text(name).is_none()
            || !names.insert(name.to_lowercase())
        {
            return None;
        }
        fields.push(Field {
            name: name.to_owned(),
            ..Default::default()
        });
    }
    let count = r.end_row - r.start_row;
    let mut records = format!(r#"<pivotCacheRecords xmlns="{MAIN}" count="{count}">"#);
    let mut size = 0;
    let mut selected = HashSet::new();
    let wanted = f
        .filter_value
        .iter()
        .chain(&f.additional_filter_values)
        .collect::<HashSet<_>>();
    let mut indices = vec![0; fields.len()];
    let local = |c: u32| (c - r.start_column) as usize;
    for row in r.start_row + 1..=r.end_row {
        records.push_str("<r>");
        let mut populated = false;
        for (j, field) in fields.iter_mut().enumerate() {
            let cell = src.get(&(row, r.start_column + j as u32));
            let value = cell.and_then(|c| c.value.as_ref());
            if cell.is_some_and(|c| c.formula.is_some()) && value.is_none() {
                return None;
            }
            populated |= value.is_some_and(|v| !v.is_null() && v != "");
            let before = field.items.len();
            let index = field.push(value)?;
            indices[j] = index;
            size += field.items.len() - before;
            if size > PART_LIMIT {
                return None;
            }
            let _ = write!(records, r#"<x v="{index}"/>"#);
        }
        if !populated {
            return None;
        }
        records.push_str("</r>");
        if let Some(c) = f.filter_field {
            let member = indices[local(c)];
            if !wanted.is_empty() {
                if !wanted.contains(&fields[local(c)].members[member]) {
                    continue;
                }
                selected.insert(member);
            }
        }
        rows.collect(&indices, r.start_column)?;
        cols.collect(&indices, r.start_column)?;
    }
    records.push_str("</pivotCacheRecords>");
    if selected.len() != wanted.len() {
        return None;
    }
    if let Some(c) = f.filter_field {
        let members = &fields[local(c)].members;
        if members.iter().collect::<HashSet<_>>().len() != members.len() {
            return None;
        }
    }
    Some(Records {
        fields,
        records,
        selected,
    })
}

fn build(
    p: &SpreadsheetPivot,
    sheet: &str,
    src: &Cells,
    dst: &Cells,
    id: usize,
) -> Option<(String, String, String)> {
    let r = p.source.range;
    let mut o = p.output;
    let f = &p.fields;
    let mut rows = Axis::new(
        Some(f.row_field),
        f.row_sort,
        &f.row_label,
        &f.row_levels,
        f.row_subtotals,
        &f.hidden_row_subtotals,
    );
    let mut cols = Axis::new(
        f.column_field,
        f.column_sort,
        &f.column_label,
        &f.column_levels,
        f.column_subtotals,
        &f.hidden_column_subtotals,
    );
    let page = f.filter_field.filter(|c| {
        !rows
            .levels
            .iter()
            .chain(&cols.levels)
            .any(|l| l.field == *c)
    });
    // The location excludes the two reserved rows above the table. Never
    // move existing cells to make room for an Excel report filter.
    if page.is_some() != f.filter_header {
        return None;
    }
    if f.filter_header {
        o.start_row += 2;
    }
    let local = |col: u32| (col - r.start_column) as usize;
    let Records {
        fields,
        records,
        selected,
    } = source_records(r, src, f, &mut rows, &mut cols)?;
    let count = r.end_row - r.start_row;
    let mut names = fields
        .iter()
        .map(|field| field.name.to_lowercase())
        .collect::<HashSet<_>>();
    let mut cache = format!(
        r#"<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{REL}" r:id="rId1" recordCount="{count}" createdVersion="3" refreshedVersion="3" minRefreshableVersion="3"><cacheSource type="worksheet"><worksheetSource ref="{}" sheet="{}"/></cacheSource><cacheFields count="{}">"#,
        range_ref(r),
        text(sheet)?,
        fields.len()
    );
    let measures = std::iter::once((
        f.value_field,
        f.aggregation,
        f.show_as,
        &f.base,
        &f.value_label,
    ))
    .chain(
        f.additional_values
            .iter()
            .map(|m| (m.field, m.aggregation, m.show_as, &m.base, &m.label)),
    )
    .collect::<Vec<_>>();
    // Calc reuses a preceding comparison for a later unmodified copy
    // of the same source field. Retain the static result in that case.
    let mut computed = HashSet::new();
    for &(field, _, show, _, _) in &measures {
        if show != PivotShowAs::Normal {
            computed.insert(field);
        } else if computed.contains(&field) {
            return None;
        }
    }
    let n = measures.len();
    let width = rows.levels.len() as u32;
    let height = cols.levels.len() as u32 + u32::from(cols.levels.is_empty() || n > 1);
    let page_counts = if page.is_some() {
        r#" rowPageCount="1" colPageCount="1""#
    } else {
        ""
    };
    if rows.count() == 0
        || o.end_row.checked_sub(o.start_row)? != rows.count() as u32 + height
        || o.end_column - o.start_column + 1 != width + (cols.count() + 1) as u32 * n as u32
    {
        return None;
    }
    let mut table = format!(
        r#"<pivotTableDefinition xmlns="{MAIN}" name="AgentBuffPivot{id}" cacheId="{id}" dataCaption="Values" compact="0" compactData="0" outline="0" outlineData="0" useAutoFormatting="0" createdVersion="3" updatedVersion="3" minRefreshableVersion="3"><location ref="{}" firstHeaderRow="1" firstDataRow="{height}" firstDataCol="{width}"{page_counts}/><pivotFields count="{}">"#,
        range_ref(o),
        fields.len()
    );
    let mut orders = HashMap::new();
    let caption = |y, x| {
        dst.get(&(o.start_row + y, o.start_column + x))?
            .value
            .as_ref()?
            .as_str()
    };
    rows.bind(&fields, r.start_column, &mut orders, |k, depth| {
        caption(height + k, depth)
    })?;
    cols.bind(&fields, r.start_column, &mut orders, |k, depth| {
        caption(depth, width + k * n as u32)
    })?;
    for (j, field) in fields.iter().enumerate() {
        field.append(&mut cache);
        let c = r.start_column + j as u32;
        table.push_str("<pivotField compact=\"0\" showAll=\"0\"");
        if measures.iter().any(|m| m.0 == c) {
            table.push_str(" dataField=\"1\"");
        }
        if page == Some(c) {
            table.push_str(r#" axis="axisPage" defaultSubtotal="0""#);
            let multiple = selected.len() > 1;
            if multiple {
                table.push_str(r#" multipleItemSelectionAllowed="1""#);
            }
            let _ = write!(table, r#"><items count="{}">"#, field.members.len());
            for index in 0..field.members.len() {
                let hidden = if multiple && !selected.contains(&index) {
                    r#" h="1""#
                } else {
                    ""
                };
                let _ = write!(table, r#"<item x="{index}"{hidden}/>"#);
            }
            table.push_str("</items></pivotField>");
            continue;
        }
        let (axis, levels, level) = if let Some(level) = rows.levels.iter().find(|v| v.field == c) {
            ("axisRow", rows.levels.len(), level)
        } else if let Some(level) = cols.levels.iter().find(|v| v.field == c) {
            ("axisCol", cols.levels.len(), level)
        } else {
            table.push_str("/>");
            continue;
        };
        let (sort, label) = (level.sort, level.label);
        let _ = write!(
            table,
            r#" axis="{axis}" defaultSubtotal="{}""#,
            level.subtotal as u8
        );
        if levels > 1 {
            table.push_str(r#" outline="0" subtotalTop="0""#);
        }
        if let Some(v) = label {
            let _ = write!(table, r#" name="{}""#, text(v)?);
        }
        if let Some(dir) = sort {
            let sort = if dir == oo_schema::SortDirection::Ascending {
                "ascending"
            } else {
                "descending"
            };
            let _ = write!(table, r#" sortType="{sort}""#);
        }
        let _ = write!(
            table,
            r#"><items count="{}">"#,
            field.members.len() + usize::from(level.subtotal)
        );
        let order = orders.get(&c)?;
        let active = order.iter().copied().collect::<HashSet<_>>();
        for index in order {
            let _ = write!(table, r#"<item x="{index}"/>"#);
        }
        // An independent page can remove members from the current display.
        // Only hide them manually when filtering this very dimension.
        for index in 0..field.members.len() {
            if active.contains(&index) {
                continue;
            }
            let hidden = if f.filter_field == Some(c) {
                r#" h="1""#
            } else {
                ""
            };
            let _ = write!(table, r#"<item x="{index}"{hidden}/>"#);
        }
        if level.subtotal {
            table.push_str(r#"<item t="default"/>"#);
        }
        table.push_str("</items></pivotField>");
    }
    cache.push_str("</cacheFields></pivotCacheDefinition>");
    table.push_str("</pivotFields>");
    rows.write(&mut table, "row", r.start_column, 1);
    cols.write(&mut table, "col", r.start_column, n);
    if let Some(c) = page {
        let _ = write!(
            table,
            r#"<pageFields count="1"><pageField fld="{}" hier="-1""#,
            local(c)
        );
        if selected.len() == 1 {
            let _ = write!(table, r#" item="{}""#, selected.iter().next()?);
        }
        table.push_str("/></pageFields>");
    }
    let _ = write!(table, r#"<dataFields count="{n}">"#);
    for (i, (c, agg, show, base, label)) in measures.into_iter().enumerate() {
        let field = &fields[local(c)];
        if agg != PivotAggregation::Count && (field.strings || field.booleans) {
            return None;
        }
        let op = match agg {
            PivotAggregation::Sum => "sum",
            PivotAggregation::Count => "count",
            PivotAggregation::Average => "average",
            PivotAggregation::Min => "min",
            PivotAggregation::Max => "max",
        };
        let mut name = format!("{op} · {}", label.as_ref().unwrap_or(&field.name));
        if !names.insert(name.to_lowercase()) {
            name = format!("{name} ({})", i + 1);
            if !names.insert(name.to_lowercase()) {
                return None;
            }
        }
        if name.chars().count() > 255 {
            return None;
        }
        let _ = write!(
            table,
            r#"<dataField name="{}" fld="{}" subtotal="{op}""#,
            text(&name)?,
            local(c)
        );
        let how = display(show)?;
        if show != PivotShowAs::Normal {
            let _ = write!(table, r#" showDataAs="{how}""#);
        }
        if base.is_none() && show != PivotShowAs::Normal {
            let _ = write!(table, r#" baseField="{}" baseItem="0""#, local(f.row_field));
        }
        if show.is_percentage() {
            table.push_str(r#" numFmtId="10""#);
        }
        if let Some(PivotBase { field, item, .. }) = base {
            let key = local(*field);
            let _ = write!(table, r#" baseField="{key}""#);
            if let Some(item) = item {
                let value = match item {
                    PivotItem::Previous => 1048828,
                    PivotItem::Next => 1048829,
                    PivotItem::Value(v) => orders
                        .get(field)?
                        .iter()
                        .position(|&i| fields[key].members[i] == *v)?,
                };
                let _ = write!(table, r#" baseItem="{value}""#);
            }
        }
        table.push_str("/>");
    }
    table.push_str(r#"</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>"#);
    Some((table, cache, records))
}

fn display(show: PivotShowAs) -> Option<&'static str> {
    use PivotShowAs::*;
    Some(match show {
        Normal => "normal",
        PercentOfGrandTotal => "percentOfTotal",
        PercentOfRow => "percentOfRow",
        PercentOfColumn => "percentOfCol",
        Index => "index",
        RunningTotal => "runTotal",
        PercentOfBase => "percent",
        DifferenceFrom => "difference",
        PercentDifferenceFrom => "percentDiff",
        _ => return None,
    })
}
