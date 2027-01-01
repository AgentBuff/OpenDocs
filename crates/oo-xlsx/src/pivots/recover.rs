//! Recover editable fields from native-only worksheet pivots after a third
//! party removes extensions. Source cells remain authoritative. Cached records
//! never enter the model, and partial imports always carry a loss diagnostic.
use super::*;
use oo_schema::{
    PivotAggregation, PivotAxis, PivotBase, PivotFields, PivotItem, PivotMeasure, PivotShowAs,
    SheetLink, SortDirection,
};
use std::io::Seek;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
fn target(rel: &Relationship, kind: &str, dir: &str) -> Option<String> {
    if rel.external || rel.kind.as_deref()?.strip_prefix(REL)? != kind {
        return None;
    }
    let name = &rel.target;
    let file = if let Some(absolute) = name.strip_prefix("/xl/") {
        absolute.strip_prefix(dir)?.strip_prefix('/')?
    } else if let Some(path) = name.strip_prefix("../") {
        path.strip_prefix(dir)?.strip_prefix('/')?
    } else if kind == "pivotCacheRecords" && !name.contains('/') {
        name
    } else if let Some(path) = name.strip_prefix(dir) {
        path.strip_prefix('/')?
    } else {
        return None;
    };
    if !file.ends_with(".xml")
        || !file
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b"._-".contains(&b))
    {
        return None;
    }
    Some(format!("xl/{dir}/{file}"))
}

fn walk(
    xml: &[u8],
    mut visit: impl FnMut(&[String], &str, &BytesStart) -> Option<()>,
) -> Option<()> {
    let mut reader = Reader::from_reader(xml);
    let mut path = Vec::new();
    loop {
        let event = reader.read_event().ok()?;
        match &event {
            Event::Empty(e) | Event::Start(e) => {
                let key = e.local_name();
                let name = std::str::from_utf8(key.as_ref()).ok()?;
                if path.len() > 64 {
                    return None;
                }
                visit(&path, name, e)?;
                if matches!(event, Event::Start(_)) {
                    path.push(name.to_owned());
                }
            }
            Event::End(_) => {
                path.pop()?;
            }
            Event::DocType(_) => return None,
            Event::Eof => return path.is_empty().then_some(()),
            _ => {}
        }
    }
}
fn yes(e: &BytesStart, k: &str) -> bool {
    matches!(attr(e, k).as_deref(), Some("1" | "true"))
}
fn no(e: &BytesStart, k: &str) -> bool {
    matches!(attr(e, k).as_deref(), Some("0" | "false"))
}
fn number<T: std::str::FromStr>(e: &BytesStart, k: &str) -> Option<T> {
    attr(e, k)?.parse().ok()
}
fn range(e: &BytesStart) -> Option<GridRange> {
    parse_range_ref(&attr(e, "ref")?.replace('$', "")).ok()?
}

#[derive(Default)]
struct AxisField {
    axis: Option<String>,
    sort: Option<SortDirection>,
    label: Option<String>,
    items: Vec<usize>,
    hidden: BTreeSet<usize>,
    multiple: bool,
    subtotal: bool,
}

struct Table {
    cache: u32,
    output: GridRange,
    rows: Vec<usize>,
    columns: Vec<usize>,
    page: Option<(usize, Option<usize>)>,
    fields: Vec<AxisField>,
    values: Vec<BytesStart<'static>>,
}
fn parse_table(xml: &[u8]) -> Option<Table> {
    let (mut cache, mut output) = (None, None);
    let (mut rows, mut columns) = (Vec::new(), Vec::new());
    let mut declared_rows = None;
    let mut declared_cols = None;
    let mut fields = Vec::<AxisField>::new();
    let mut values = Vec::new();
    let mut data_axis = false;
    let mut totals_started = false;
    let mut page = None;
    walk(xml, |path, name, e| {
        let parent = path.last().map(String::as_str);
        match (parent, name) {
            (None, "pivotTableDefinition") if cache.is_none() => {
                if yes(e, "dataOnRows") || no(e, "rowGrandTotals") || no(e, "colGrandTotals") {
                    return None;
                }
                cache = Some(number(e, "cacheId")?);
            }
            (Some("pivotTableDefinition"), "location") if output.is_none() => {
                output = Some(range(e)?)
            }
            (Some("pivotFields"), "pivotField") if fields.len() < 16384 => {
                if yes(e, "autoShow")
                    || [
                        "sumSubtotal",
                        "countASubtotal",
                        "avgSubtotal",
                        "minSubtotal",
                        "maxSubtotal",
                        "productSubtotal",
                        "countSubtotal",
                        "stdDevSubtotal",
                        "stdDevPSubtotal",
                        "varSubtotal",
                        "varPSubtotal",
                    ]
                    .iter()
                    .any(|key| yes(e, key))
                {
                    return None;
                }
                let sort = match attr(e, "sortType").as_deref() {
                    None | Some("manual") => None,
                    Some("ascending") => Some(SortDirection::Ascending),
                    Some("descending") => Some(SortDirection::Descending),
                    _ => return None,
                };
                totals_started = false;
                fields.push(AxisField {
                    axis: attr(e, "axis"),
                    sort,
                    label: attr(e, "name"),
                    items: Vec::new(),
                    hidden: BTreeSet::new(),
                    multiple: yes(e, "multipleItemSelectionAllowed"),
                    subtotal: !no(e, "defaultSubtotal"),
                });
            }
            (Some("items"), "item") => {
                if no(e, "sd") || yes(e, "f") {
                    return None;
                }
                let field = fields.last_mut()?;
                if attr(e, "x").is_some() {
                    // Page and base items address positions, including any total
                    // entries. Only trailing totals may be safely omitted here.
                    if totals_started || !matches!(attr(e, "t").as_deref(), None | Some("data")) {
                        return None;
                    }
                    let x = number(e, "x")?;
                    if yes(e, "h") {
                        field.hidden.insert(field.items.len());
                    }
                    field.items.push(x);
                } else if yes(e, "h")
                    || !matches!(attr(e, "t").as_deref(), Some("default" | "grand"))
                {
                    return None;
                } else {
                    totals_started = true;
                }
            }
            (Some("pageFields"), "pageField") if page.is_none() => {
                let item = attr(e, "item")
                    .map(|s| s.parse::<usize>())
                    .transpose()
                    .ok()?;
                page = Some((number::<usize>(e, "fld")?, item));
            }
            (Some("pivotTableDefinition"), "rowFields") if declared_rows.is_none() => {
                declared_rows = Some(
                    attr(e, "count")
                        .map(|s| s.parse::<usize>())
                        .transpose()
                        .ok()?,
                )
            }
            (Some("pivotTableDefinition"), "colFields") if declared_cols.is_none() => {
                declared_cols = Some(
                    attr(e, "count")
                        .map(|s| s.parse::<usize>())
                        .transpose()
                        .ok()?,
                )
            }
            (Some("rowFields"), "field") if rows.len() < oo_schema::MAX_PIVOT_FIELDS_PER_AXIS => {
                rows.push(number::<usize>(e, "x")?)
            }
            (Some("colFields"), "field") if !data_axis => {
                if attr(e, "x")? == "-2" {
                    data_axis = true
                } else if columns.len() < oo_schema::MAX_PIVOT_FIELDS_PER_AXIS {
                    columns.push(number::<usize>(e, "x")?)
                } else {
                    return None;
                }
            }
            (Some("dataFields"), "dataField") if values.len() < 8 => values.push(e.to_owned()),
            (
                Some("pivotTableDefinition"),
                "pivotFields"
                | "pageFields"
                | "dataFields"
                | "rowItems"
                | "colItems"
                | "pivotTableStyleInfo",
            )
            | (Some("pivotField"), "items")
            | (Some("rowItems" | "colItems"), "i")
            | (Some("i"), "x") => {}
            _ => return None,
        }
        Some(())
    })?;
    if rows.is_empty()
        || values.is_empty()
        || (values.len() > 1 && !data_axis)
        || declared_rows.flatten().is_some_and(|n| n != rows.len())
        || declared_cols
            .flatten()
            .is_some_and(|n| n != columns.len() + usize::from(data_axis))
    {
        return None;
    }
    let mut seen = BTreeSet::new();
    for (axis, keys) in [("axisRow", &rows), ("axisCol", &columns)] {
        for &key in keys {
            if !seen.insert(key) || fields.get(key)?.axis.as_deref() != Some(axis) {
                return None;
            }
        }
    }
    let page_index = page.map(|(i, _)| i);
    if let Some(i) = page_index {
        if fields.get(i)?.axis.as_deref() != Some("axisPage") {
            return None;
        }
    }
    for (i, field) in fields.iter().enumerate() {
        if (matches!(field.axis.as_deref(), Some("axisRow" | "axisCol")) && !seen.contains(&i))
            || ((field.axis.as_deref() == Some("axisPage") || field.multiple)
                && Some(i) != page_index)
        {
            return None;
        }
    }
    Some(Table {
        page,
        cache: cache?,
        output: output?,
        rows,
        columns,
        fields,
        values,
    })
}

struct Cache {
    source: SheetLink,
    fields: Vec<Vec<String>>,
    names: Vec<String>,
    link: String,
}
fn parse_cache(xml: &[u8], sheets: &[SheetModel]) -> Option<Cache> {
    let mut source = None;
    let mut fields = Vec::<Vec<String>>::new();
    let mut names = vec![];
    let mut link = None;
    walk(xml, |path, name, e| {
        match (path.last().map(String::as_str), name) {
            (None, "pivotCacheDefinition") if link.is_none() => link = Some(attr(e, "id")?),
            (Some("pivotCacheDefinition"), "cacheSource") if attr(e, "type")? == "worksheet" => {}
            (Some("cacheSource"), "worksheetSource")
                if source.is_none() && attr(e, "id").is_none() =>
            {
                let title = attr(e, "sheet")?;
                let mut matching = sheets.iter().filter(|s| s.name == title);
                let sheet = matching.next()?;
                let r = range(e)?;
                if matching.next().is_some() || !oo_schema::valid_pivot_source(r) {
                    return None;
                }
                source = Some(SheetLink {
                    sheet_id: sheet.id.clone(),
                    range: r,
                });
            }
            (Some("pivotCacheDefinition"), "cacheFields") | (Some("cacheField"), "sharedItems") => {
            }
            (Some("cacheFields"), "cacheField")
                if fields.len() < 16384
                    && attr(e, "formula").is_none()
                    && !no(e, "databaseField") =>
            {
                names.push(attr(e, "name")?);
                fields.push(Vec::new())
            }
            (Some("sharedItems"), k) => {
                let raw = match k {
                    "s" => attr(e, "v")?,
                    "m" => String::new(),
                    "n" => number::<f64>(e, "v").filter(|n| n.is_finite())?.to_string(),
                    "b" => yes(e, "v").to_string(),
                    _ => return None,
                };
                fields.last_mut()?.push(raw);
            }
            _ => return None,
        }
        Some(())
    })?;
    let source = source?;
    if fields.len() != (source.range.end_column - source.range.start_column + 1) as usize {
        return None;
    }
    Some(Cache {
        names,
        source,
        fields,
        link: link?,
    })
}

impl Table {
    fn measure(&self, e: &BytesStart, cache: &Cache) -> Option<PivotMeasure> {
        use PivotShowAs::*;
        let j = number::<usize>(e, "fld")?;
        self.fields.get(j)?;
        let aggregation = match attr(e, "subtotal").as_deref() {
            None | Some("sum") => PivotAggregation::Sum,
            Some("count") => PivotAggregation::Count,
            Some("average") => PivotAggregation::Average,
            Some("min") => PivotAggregation::Min,
            Some("max") => PivotAggregation::Max,
            _ => return None,
        };
        let show_as = match attr(e, "showDataAs").as_deref() {
            None | Some("normal") => Normal,
            Some("runTotal") => RunningTotal,
            Some("percentOfTotal") => PercentOfGrandTotal,
            Some("percentOfRow") => PercentOfRow,
            Some("percentOfCol") => PercentOfColumn,
            Some("index") => Index,
            Some("difference") => DifferenceFrom,
            Some("percentDiff") => PercentDifferenceFrom,
            Some("percent") => PercentOfBase,
            _ => return None,
        };
        let offset = cache.source.range.start_column;
        let base = if matches!(
            show_as,
            RunningTotal | DifferenceFrom | PercentDifferenceFrom | PercentOfBase
        ) {
            let k = number::<usize>(e, "baseField")?;
            let axis = if self.rows.contains(&k) {
                PivotAxis::Row
            } else if self.columns.contains(&k) {
                PivotAxis::Column
            } else {
                return None;
            };
            let item = if show_as == RunningTotal {
                None
            } else {
                Some(match number::<usize>(e, "baseItem")? {
                    1048828 => PivotItem::Previous,
                    1048829 => PivotItem::Next,
                    i => PivotItem::Value(
                        cache
                            .fields
                            .get(k)?
                            .get(*self.fields.get(k)?.items.get(i)?)?
                            .clone(),
                    ),
                })
            };
            Some(PivotBase {
                axis,
                field: offset + k as u32,
                item,
            })
        } else {
            None
        };
        // Recover our explicit measure label without folding an automatically
        // generated aggregate or a collision suffix into the next caption.
        let name = attr(e, "name");
        let op = attr(e, "subtotal").unwrap_or_else(|| "sum".into());
        let label = name
            .as_deref()
            .and_then(|v| v.strip_prefix(&format!("{op} · ")))
            .filter(|v| !v.trim().is_empty() && v.chars().count() <= 128 && *v != cache.names[j])
            .filter(|v| {
                !v.strip_prefix(&cache.names[j]).is_some_and(|tail| {
                    tail.strip_prefix(" (")
                        .and_then(|s| s.strip_suffix(')'))
                        .is_some_and(|s| s.parse::<usize>().is_ok())
                })
            })
            .map(str::to_owned);
        Some(PivotMeasure {
            field: offset + j as u32,
            aggregation,
            show_as,
            base,
            label,
        })
    }

    fn filter(&self, cache: &Cache) -> Option<(Option<u32>, Vec<String>)> {
        let mut selected = self.page;
        for (i, axis) in self.fields.iter().enumerate() {
            if axis.hidden.is_empty() {
                continue;
            }
            if Some(i) == self.page.map(|p| p.0) {
                if !axis.multiple {
                    return None;
                }
            } else if selected.is_none() && (self.rows.contains(&i) || self.columns.contains(&i)) {
                selected = Some((i, None));
            } else {
                // Never broaden multiple independent predicates to one.
                return None;
            }
        }
        let Some((i, item)) = selected else {
            return Some((None, vec![]));
        };
        let field = self.fields.get(i)?;
        let values = cache.fields.get(i)?;
        let mut indices = BTreeSet::new();
        if field
            .items
            .iter()
            .any(|&x| x >= values.len() || !indices.insert(x))
            || values.iter().collect::<BTreeSet<_>>().len() != values.len()
        {
            return None;
        }
        let mut picked = Vec::new();
        if let Some(position) = item {
            if field.multiple {
                return None;
            }
            picked.push(values.get(*field.items.get(position)?)?.clone());
        } else if field.multiple || !field.hidden.is_empty() {
            if field.items.len() != values.len() {
                return None;
            }
            for (position, &x) in field.items.iter().enumerate() {
                if !field.hidden.contains(&position) {
                    picked.push(values.get(x)?.clone());
                }
            }
            if picked.is_empty() {
                return None;
            }
        }
        Some((Some(cache.source.range.start_column + i as u32), picked))
    }

    // Claim a report header only when its field label matches and the
    // remaining area is empty. Never clear adjacent user data on refresh.
    fn header(&self, cache: &Cache, sheet: &SheetModel) -> bool {
        let Some((page, _)) = self.page else {
            return false;
        };
        let o = self.output;
        let Some(top) = o.start_row.checked_sub(2) else {
            return false;
        };
        let mut label = false;
        for cell in &sheet.cells {
            if !(top..o.start_row).contains(&cell.row)
                || !(o.start_column..=o.end_column).contains(&cell.column)
            {
                continue;
            }
            if cell.formula.is_some() || !cell.attrs.is_empty() {
                return false;
            }
            if cell.row == top && cell.column == o.start_column {
                label =
                    cell.value.as_ref().and_then(Value::as_str) == Some(cache.names[page].as_str());
            } else if !(cell.row == top && cell.column == o.start_column + 1)
                && cell.value.as_ref().is_some_and(|v| !v.is_null() && v != "")
            {
                return false;
            }
        }
        label
    }

    fn pivot(&self, cache: Cache, id: String, sheet: &SheetModel) -> Option<SpreadsheetPivot> {
        if self.fields.len() != cache.fields.len() {
            return None;
        }
        let mut measures = self.values.iter().map(|e| self.measure(e, &cache));
        let first = measures.next()??;
        let additional_values = measures.collect::<Option<Vec<_>>>()?;
        let row = *self.rows.first()?;
        let col = self.columns.first().map(|&c| &self.fields[c]);
        let offset = cache.source.range.start_column;
        let (filter_field, values) = self.filter(&cache)?;
        let mut values = values.into_iter();
        let filter_header = self.header(&cache, sheet);
        let mut output = self.output;
        if filter_header {
            output.start_row -= 2;
        }
        let levels = |ids: &[usize]| {
            ids.iter()
                .skip(1)
                .map(|&i| oo_schema::PivotLevel {
                    field: offset + i as u32,
                    sort: self.fields[i].sort,
                    label: self.fields[i].label.clone(),
                })
                .collect()
        };
        // Only parents can have subtotals. Canonicalize all-hidden to off.
        let totals = |ids: &[usize]| {
            let parents = ids.len().saturating_sub(1);
            let hidden: Vec<_> = (0..parents)
                .filter(|&i| !self.fields[ids[i]].subtotal)
                .collect();
            if hidden.len() == parents {
                (false, vec![])
            } else {
                (true, hidden)
            }
        };
        let (row_subtotals, hidden_row_subtotals) = totals(&self.rows);
        let (column_subtotals, hidden_column_subtotals) = totals(&self.columns);
        let fields = PivotFields {
            row_field: offset + row as u32,
            column_field: self.columns.first().map(|&c| offset + c as u32),
            value_field: first.field,
            aggregation: first.aggregation,
            show_as: first.show_as,
            base: first.base,
            filter_field,
            filter_value: values.next(),
            filter_header,
            additional_filter_values: values.collect(),
            row_sort: self.fields[row].sort,
            column_sort: col.and_then(|v| v.sort),
            row_label: self.fields[row].label.clone(),
            column_label: col.and_then(|v| v.label.clone()),
            value_label: first.label,
            row_levels: levels(&self.rows),
            column_levels: levels(&self.columns),
            additional_values,
            row_subtotals,
            column_subtotals,
            hidden_row_subtotals,
            hidden_column_subtotals,
        };
        if !fields.valid_for(cache.source.range) {
            return None;
        }
        Some(SpreadsheetPivot {
            id,
            source: cache.source,
            fields,
            output,
        })
    }
}

fn rel_path(path: &str) -> Option<String> {
    let (dir, name) = path.rsplit_once('/')?;
    Some(format!("{dir}/_rels/{name}.rels"))
}

pub(crate) fn recover<R: Read + Seek>(
    archive: &mut ImportArchive<R>,
    book: &[u8],
    rels: &HashMap<String, Relationship>,
    workbook: &[WorkbookSheet],
    model: &mut SpreadsheetModel,
    consumed: &mut BTreeSet<String>,
    warnings: &mut Vec<XlsxUnsupportedPart>,
) -> Result<(), XlsxError> {
    let mut caches = HashMap::new();
    if walk(book, |path, name, e| {
        if name == "pivotCache" && path.last().is_some_and(|p| p == "pivotCaches") {
            let id = number::<u32>(e, "cacheId")?;
            let link = rels.get(&attr(e, "id")?)?;
            let file = target(link, "pivotCacheDefinition", "pivotCache")?;
            if caches.insert(id, file).is_some() {
                return None;
            }
        }
        Some(())
    })
    .is_none()
        || caches.is_empty()
    {
        return Ok(());
    }
    let mut recovered = Vec::new();
    let mut unique = BTreeSet::new();
    for (i, ws) in workbook.iter().enumerate() {
        // Do not let a modified native part silently override an extension.
        if !model.sheets[i].metadata.pivots.is_empty() {
            continue;
        }
        let sheet_path = normalize_target(&rels[&ws.relationship_id].target)?;
        let Some(path) = rel_path(&sheet_path) else {
            continue;
        };
        if consumed.contains(&path) {
            continue;
        }
        let Some(bytes) = archive.read_xml_part(&path)? else {
            continue;
        };
        let links = parse_relationships(&bytes)?;
        let mut tables = links
            .values()
            .filter_map(|r| target(r, "pivotTable", "pivotTables"))
            .collect::<Vec<_>>();
        tables.sort();
        let own = tables.len() == links.len();
        let mut recovered_here = 0;
        for (j, file) in tables.iter().enumerate() {
            if recovered.len() >= 256 || !unique.insert(file.clone()) {
                continue;
            }
            let Some(xml) = archive.read_xml_part(file)? else {
                continue;
            };
            let Some(table) = parse_table(&xml) else {
                continue;
            };
            let Some(cache_file) = caches.get(&table.cache) else {
                continue;
            };
            let Some(table_rels) = rel_path(file) else {
                continue;
            };
            let Some(bytes) = archive.read_xml_part(&table_rels)? else {
                continue;
            };
            let refs = parse_relationships(&bytes)?;
            if refs.len() != 1
                || !refs.values().any(|r| {
                    target(r, "pivotCacheDefinition", "pivotCache").as_ref() == Some(cache_file)
                })
            {
                continue;
            }
            let Some(xml) = archive.read_xml_part(cache_file)? else {
                continue;
            };
            let Some(cache) = parse_cache(&xml, &model.sheets) else {
                continue;
            };
            let Some(cache_rels) = rel_path(cache_file) else {
                continue;
            };
            let Some(bytes) = archive.read_xml_part(&cache_rels)? else {
                continue;
            };
            let refs = parse_relationships(&bytes)?;
            if refs.len() != 1 {
                continue;
            }
            let Some(records) = refs
                .get(&cache.link)
                .and_then(|r| target(r, "pivotCacheRecords", "pivotCache"))
            else {
                continue;
            };
            // Never use the records to populate missing cells. They may be stale.
            if archive.read_xml_part(&records)?.is_none() {
                continue;
            }
            let Some(pivot) = table.pivot(
                cache,
                format!("xlsx-pivot-{}-{}", i + 1, j + 1),
                &model.sheets[i],
            ) else {
                continue;
            };
            let mut parts = vec![
                file.clone(),
                table_rels,
                cache_file.clone(),
                cache_rels,
                records,
            ];
            recovered_here += 1;
            if own && recovered_here == links.len() {
                parts.push(path.clone());
            }
            recovered.push((i, pivot, parts));
        }
    }
    if recovered.is_empty() {
        return Ok(());
    }
    for (i, p, _) in &recovered {
        model.sheets[*i].metadata.pivots.push(p.clone())
    }
    // Use canonical validation for intersections, merged cells and size bounds.
    if ArtifactEnvelope::new("xlsx-adapter", ArtifactPayload::Spreadsheet(model.clone()))
        .validate()
        .is_err()
    {
        for (i, _, _) in recovered {
            model.sheets[i].metadata.pivots.pop();
        }
        return Ok(());
    }
    for (_, _, parts) in recovered {
        warnings.push(XlsxUnsupportedPart{part:parts[0].clone(),reason:"已恢复原生透视表的来源、分组与指标。刷新会按源单元格重新计算，原始缓存、标题和排版可能改变".into()});
        consumed.extend(parts);
    }
    Ok(())
}
