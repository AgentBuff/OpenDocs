//! Native DrawingML charts. Only the source rectangle, orientation and stable
//! id need an extension: a pie series alone cannot describe a wider selection.
use super::*;
use oo_schema::{
    SpreadsheetChart as Chart, SpreadsheetChartFrame as Frame, SpreadsheetChartType as Kind,
};
use std::io::Seek;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DRAW: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const SOURCE: &str = "urn:agentbuff:spreadsheet:source:1";
pub(super) const DRAWING: &str = r#"<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdDrawing"/>"#;

pub(super) fn check(chart: &Chart) -> Option<&'static str> {
    let (_, width) = dimensions(chart);
    if width > 256 && !matches!(chart.chart_type, Kind::Pie | Kind::Donut) {
        return Some("XLSX 图表最多支持 255 个系列，请缩小数据范围或切换行列");
    }
    if chart
        .title
        .chars()
        .chain(chart.id.chars())
        .any(|c| c < ' ' && !matches!(c, '\t' | '\n' | '\r'))
    {
        return Some("图表名称或标识包含无效 XML 字符");
    }
    None
}

fn dimensions(chart: &Chart) -> (u32, u32) {
    let r = chart.range;
    let height = r.end_row.saturating_sub(r.start_row).saturating_add(1);
    let width = r
        .end_column
        .saturating_sub(r.start_column)
        .saturating_add(1);
    if chart.series_in_rows {
        (width, height)
    } else {
        (height, width)
    }
}

pub(super) fn content_types(xml: &mut String, sheets: &[SheetModel]) {
    for (index, sheet) in sheets.iter().enumerate() {
        let n = index + 1;
        if sheet.metadata.charts.is_empty() && sheet.metadata.media.is_empty() {
            continue;
        }
        let _ = write!(
            xml,
            r#"<Override PartName="/xl/drawings/drawing{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>"#
        );
        for i in 1..=sheet.metadata.charts.len() {
            let _ = write!(
                xml,
                r#"<Override PartName="/xl/charts/chart{n}_{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#
            );
        }
    }
}

const EMU_PER_PIXEL: u64 = 9525;

fn drawing_parts(
    n: usize,
    frames: &[Option<Frame>],
    media: &[media::Entry],
) -> Result<[(String, String); 2], XlsxError> {
    let mut xml = format!(
        r#"<xdr:wsDr xmlns:xdr="{DRAW}/spreadsheetDrawing" xmlns:a="{DRAW}/main" xmlns:c="{DRAW}/chart" xmlns:r="{REL}">"#
    );
    let mut links = format!(r#"<Relationships xmlns="{RELS}">"#);
    for (index, frame) in frames.iter().enumerate() {
        let i = index + 1;
        let top = (i - 1) * 18 + 1;
        let bottom = top + 16;
        let anchor = if let Some(frame) = frame {
            let [x, y, cx, cy] = [frame.x, frame.y, frame.width, frame.height]
                .map(|px| u64::from(px) * EMU_PER_PIXEL);
            let _ = write!(
                xml,
                r#"<xdr:absoluteAnchor><xdr:pos x="{x}" y="{y}"/><xdr:ext cx="{cx}" cy="{cy}"/>"#
            );
            "absoluteAnchor"
        } else {
            let _ = write!(
                xml,
                r#"<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{top}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{bottom}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#
            );
            "twoCellAnchor"
        };
        let _ = write!(
            xml,
            r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{i}" name="Chart {i}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{DRAW}/chart"><c:chart r:id="rId{i}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:{anchor}>"#
        );
        let _ = write!(
            links,
            r#"<Relationship Id="rId{i}" Type="{REL}/chart" Target="../charts/chart{n}_{i}.xml"/>"#
        );
    }
    media::append(&mut xml, &mut links, n, frames.len(), media)?;
    xml.push_str("</xdr:wsDr>");
    links.push_str("</Relationships>");
    Ok([
        (format!("xl/drawings/drawing{n}.xml"), xml),
        (format!("xl/drawings/_rels/drawing{n}.xml.rels"), links),
    ])
}

pub(super) fn append(
    parts: &mut Vec<(String, String)>,
    n: usize,
    sheet: &SheetModel,
    media: &[media::Entry],
) -> Result<(), XlsxError> {
    let count = sheet.metadata.charts.len();
    if count == 0 && media.is_empty() {
        return Ok(());
    }
    let frames: Vec<_> = sheet.metadata.charts.iter().map(|c| c.frame).collect();
    parts.extend(drawing_parts(n, &frames, media)?);
    for (index, chart) in sheet.metadata.charts.iter().enumerate() {
        parts.push((
            format!("xl/charts/chart{n}_{}.xml", index + 1),
            chart_xml(sheet, chart),
        ));
    }
    Ok(())
}

fn chart_xml(sheet: &SheetModel, chart: &Chart) -> String {
    let kind = chart.chart_type;
    let (tag, options) = match kind {
        Kind::Column => (
            "barChart",
            r#"<c:barDir val="col"/><c:grouping val="clustered"/>"#,
        ),
        Kind::Bar => (
            "barChart",
            r#"<c:barDir val="bar"/><c:grouping val="clustered"/>"#,
        ),
        Kind::Line => ("lineChart", r#"<c:grouping val="standard"/>"#),
        Kind::Area => ("areaChart", r#"<c:grouping val="standard"/>"#),
        Kind::Scatter => ("scatterChart", r#"<c:scatterStyle val="marker"/>"#),
        Kind::Pie => ("pieChart", r#"<c:varyColors val="1"/>"#),
        Kind::Donut => ("doughnutChart", r#"<c:varyColors val="1"/>"#),
    };
    let circular = matches!(kind, Kind::Pie | Kind::Donut);
    let mut xml = format!(
        r#"<c:chartSpace xmlns:c="{DRAW}/chart" xmlns:a="{DRAW}/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:{tag}>{options}"#,
        xml_escape(&chart.title)
    );
    let (height, width) = dimensions(chart);
    let range = chart.range;
    let point = |row, col| {
        if chart.series_in_rows {
            (range.start_row + col, range.start_column + row)
        } else {
            (range.start_row + row, range.start_column + col)
        }
    };
    let cell = |row, col| {
        let (r, c) = point(row, col);
        format!("${}${}", column_name(c), r + 1)
    };
    let name = xml_escape(&sheet.name.replace('\'', "''"));
    let first = u32::from(width > 1);
    let series_count = if circular { 1 } else { width - first };
    let has_header = height > 1
        && sheet.cells.iter().any(|entry| {
            let (r, c) = if chart.series_in_rows {
                (entry.column, entry.row)
            } else {
                (entry.row, entry.column)
            };
            let start = point(0, first);
            let (row, col) = if chart.series_in_rows {
                (start.1, start.0)
            } else {
                start
            };
            r == row
                && c >= col
                && c - col < width - first
                && entry.formula.is_none()
                && entry.value.as_ref().is_some_and(|v| match v {
                    Value::String(s) => s
                        .trim()
                        .replace(['¥', '$', ',', '%'], "")
                        .parse::<f64>()
                        .is_err(),
                    Value::Number(_) | Value::Null => false,
                    _ => true,
                })
        });
    let source = |column| {
        format!(
            "'{name}'!{}:{}",
            cell(u32::from(has_header), column),
            cell(height - 1, column)
        )
    };
    for index in 0..series_count {
        let column = first + index;
        let _ = write!(
            xml,
            r#"<c:ser><c:idx val="{index}"/><c:order val="{index}"/>"#
        );
        if has_header {
            let _ = write!(
                xml,
                "<c:tx><c:strRef><c:f>'{name}'!{}</c:f></c:strRef></c:tx>",
                cell(0, column)
            );
        } else {
            let _ = write!(xml, "<c:tx><c:v>系列 {}</c:v></c:tx>", index + 1);
        }
        if kind == Kind::Scatter {
            xml.push_str(r#"<c:marker><c:symbol val="circle"/></c:marker>"#);
            if width > 1 {
                let _ = write!(
                    xml,
                    "<c:xVal><c:numRef><c:f>{}</c:f></c:numRef></c:xVal>",
                    source(0)
                );
            }
            let _ = write!(
                xml,
                "<c:yVal><c:numRef><c:f>{}</c:f></c:numRef></c:yVal>",
                source(column)
            );
        } else {
            if width > 1 {
                let _ = write!(
                    xml,
                    "<c:cat><c:strRef><c:f>{}</c:f></c:strRef></c:cat>",
                    source(0)
                );
            }
            let _ = write!(
                xml,
                "<c:val><c:numRef><c:f>{}</c:f></c:numRef></c:val>",
                source(column)
            );
        }
        xml.push_str("</c:ser>");
    }
    let _ = write!(
        xml,
        r#"<c:dLbls><c:showVal val="{}"/></c:dLbls>"#,
        u8::from(chart.show_data_labels)
    );
    if kind == Kind::Donut {
        xml.push_str(r#"<c:holeSize val="54"/>"#);
    }
    if !circular {
        xml.push_str(r#"<c:axId val="1"/><c:axId val="2"/>"#);
    }
    let _ = write!(xml, "</c:{tag}>");
    if !circular {
        let (x, y) = if kind == Kind::Bar {
            ("l", "b")
        } else {
            ("b", "l")
        };
        let x_tag = if kind == Kind::Scatter {
            "valAx"
        } else {
            "catAx"
        };
        for (axis, id, pos, cross) in [(x_tag, 1, x, 2), ("valAx", 2, y, 1)] {
            let _ = write!(
                xml,
                r#"<c:{axis}><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="{pos}"/><c:crossAx val="{cross}"/><c:crosses val="autoZero"/></c:{axis}>"#
            );
        }
    }
    xml.push_str("</c:plotArea>");
    if chart.show_legend {
        xml.push_str(r#"<c:legend><c:legendPos val="b"/></c:legend>"#);
    }
    let _ = write!(
        xml,
        r#"<c:plotVisOnly val="1"/></c:chart><c:extLst><c:ext uri="{SOURCE}"><ab:source xmlns:ab="{SOURCE}" id="{}" range="{}" rows="{}"/></c:ext></c:extLst></c:chartSpace>"#,
        xml_escape(&chart.id),
        range_ref(chart.range),
        u8::from(chart.series_in_rows)
    );
    xml
}

/// Only consume drawings whose anchors, relationships and series are fully
/// represented. A foreign or externally edited part stays in the loss report.
pub(super) fn read<R: Read + Seek>(
    archive: &mut ImportArchive<R>,
    n: usize,
    sheet: &mut SheetModel,
    consumed: &mut BTreeSet<String>,
    assets: &mut BTreeMap<String, XlsxAsset>,
) -> Result<bool, XlsxError> {
    let path = format!("xl/drawings/_rels/drawing{n}.xml.rels");
    let Some(links) = archive.read_xml_part(&path)? else {
        return Ok(false);
    };
    let count = parse_relationships(&links)?.len();
    if !(1..=4096).contains(&count) {
        return Ok(false);
    }
    let drawing_path = format!("xl/drawings/drawing{n}.xml");
    let Some(drawing) = archive.read_xml_part(&drawing_path)? else {
        return Ok(false);
    };
    let entries = media::parse(&drawing)?;
    let Some(count) = count.checked_sub(entries.len()) else {
        return Ok(false);
    };
    let frames = drawing_frames(&drawing, count)?;
    if frames.len() != count {
        return Ok(false);
    }
    let sheet_rels = format!("xl/worksheets/_rels/sheet{n}.xml.rels");
    let expected = hyperlinks::relationships(sheet, Some(n));
    let Some(raw) = archive.read_xml_part(&sheet_rels)? else {
        return Ok(false);
    };
    let mut parts = Vec::new();
    if Some(raw.as_slice()) == expected.as_deref().map(str::as_bytes) {
        parts.push(sheet_rels);
    } else if !pivots::shares_drawing_links(&raw, expected.as_deref()) {
        return Ok(false);
    }
    // Shared relationships are accounted for after all sheets are available.
    for (part, expected) in drawing_parts(n, &frames, &entries)? {
        let bytes = if path == part {
            links.as_slice()
        } else if drawing_path == part {
            drawing.as_slice()
        } else {
            if archive.read_xml_part(&part)?.as_deref() != Some(expected.as_bytes()) {
                return Ok(false);
            }
            parts.push(part);
            continue;
        };
        if bytes != expected.as_bytes() {
            return Ok(false);
        }
        parts.push(part);
    }
    let mut charts = Vec::new();
    for (index, frame) in frames.into_iter().enumerate() {
        let i = index + 1;
        let part = format!("xl/charts/chart{n}_{i}.xml");
        let Some(bytes) = archive.read_xml_part(&part)? else {
            return Ok(false);
        };
        let Some(chart) = parse_chart(&bytes, frame)? else {
            return Ok(false);
        };
        if check(&chart).is_some() || chart_xml(sheet, &chart).as_bytes() != bytes {
            return Ok(false);
        }
        parts.push(part);
        charts.push(chart);
    }
    media::load(archive, n, entries, sheet, assets, &mut parts)?;
    sheet.metadata.charts = charts;
    consumed.extend(parts);
    Ok(true)
}

// Read native anchors in relationship order. The caller re-encodes the
// drawing and compares all bytes before accepting positions or relationships.
fn drawing_frames(bytes: &[u8], count: usize) -> Result<Vec<Option<Frame>>, XlsxError> {
    let mut reader = Reader::from_reader(bytes);
    let mut frames = Vec::with_capacity(count);
    let mut position = None;
    loop {
        match reader.read_event()? {
            Event::Start(e)
                if e.name().as_ref() == b"xdr:twoCellAnchor" && attr(&e, "editAs").is_none() =>
            {
                frames.push(None)
            }
            Event::Empty(e) => {
                let px = |name| {
                    attr(&e, name)?
                        .parse::<u64>()
                        .ok()?
                        .checked_div(EMU_PER_PIXEL)?
                        .try_into()
                        .ok()
                };
                match e.name().as_ref() {
                    b"xdr:pos" => position = px("x").zip(px("y")),
                    b"xdr:ext" => {
                        let (Some((x, y)), Some(width), Some(height)) =
                            (position.take(), px("cx"), px("cy"))
                        else {
                            return Ok(vec![]);
                        };
                        frames.push(Some(Frame {
                            x,
                            y,
                            width,
                            height,
                        }));
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
        if frames.len() > count {
            return Ok(vec![]);
        }
    }
    Ok(frames)
}

fn parse_chart(bytes: &[u8], frame: Option<Frame>) -> Result<Option<Chart>, XlsxError> {
    let mut reader = Reader::from_reader(bytes);
    let (mut kind, mut source) = (None, None);
    let mut title = String::new();
    let (mut text, mut show_legend, mut show_data_labels) = (false, false, false);
    loop {
        match reader.read_event()? {
            Event::Start(event) | Event::Empty(event) => match event.local_name().as_ref() {
                b"lineChart" => kind = Some(Kind::Line),
                b"areaChart" => kind = Some(Kind::Area),
                b"scatterChart" => kind = Some(Kind::Scatter),
                b"pieChart" => kind = Some(Kind::Pie),
                b"doughnutChart" => kind = Some(Kind::Donut),
                b"barDir" => {
                    kind = match attr(&event, "val").as_deref() {
                        Some("bar") => Some(Kind::Bar),
                        Some("col") => Some(Kind::Column),
                        _ => None,
                    }
                }
                b"legend" => show_legend = true,
                b"showVal" => show_data_labels = truthy_attr(&event, "val"),
                b"t" => text = true,
                b"source" if attr(&event, "ab").as_deref() == Some(SOURCE) => {
                    let Some(id) = attr(&event, "id") else {
                        return Ok(None);
                    };
                    let Some(range) = parse_range_ref(&attr(&event, "range").unwrap_or_default())?
                    else {
                        return Ok(None);
                    };
                    if range.end_row >= 1_048_576 || range.end_column >= 16_384 {
                        return Ok(None);
                    }
                    source = Some((id, range, truthy_attr(&event, "rows")));
                }
                _ => {}
            },
            value @ (Event::Text(_) | Event::GeneralRef(_)) if text => {
                title.push_str(&oo_xml::text(&value)?)
            }
            Event::End(event) if event.local_name().as_ref() == b"t" => text = false,
            Event::Eof => break,
            _ => {}
        }
    }
    let (Some(chart_type), Some((id, range, series_in_rows))) = (kind, source) else {
        return Ok(None);
    };
    Ok(Some(Chart {
        frame,
        id,
        chart_type,
        title,
        range,
        series_in_rows,
        show_legend,
        show_data_labels,
    }))
}
