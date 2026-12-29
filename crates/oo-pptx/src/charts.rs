//! Editable DrawingML charts. An embedded sheet is accepted only when its
//! references and values agree with the chart cache.
use super::*;
use oo_schema::presentation_v5::{ChartNode, ChartSeries, ChartSpec, ChartType};
use oo_schema::{CellModel, SheetModel, SpreadsheetModel};
use roxmltree::{Document, Node};
use std::collections::HashSet;
use std::fmt::Write as _;

const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(super) const REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const PACKAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";

fn data_sheet(spec: &ChartSpec) -> SpreadsheetModel {
    let mut cells = Vec::new();
    let mut push = |row: usize, column: usize, value: serde_json::Value| {
        cells.push(CellModel {
            row: row as u32,
            column: column as u32,
            value: Some(value),
            ..Default::default()
        })
    };
    for (index, series) in spec.series.iter().enumerate() {
        push(0, index + 1, series.name.clone().into());
    }
    for (row, label) in spec.categories.iter().enumerate() {
        push(row + 1, 0, label.clone().into());
        for (index, series) in spec.series.iter().enumerate() {
            push(row + 1, index + 1, series.values[row].into());
        }
    }
    SpreadsheetModel {
        sheets: vec![SheetModel {
            id: "chart-data".into(),
            name: "Sheet1".into(),
            cells,
            metadata: Default::default(),
        }],
        ..Default::default()
    }
}

#[derive(Default)]
pub(super) struct Parts {
    pub xml: Vec<(String, String)>,
    pub types: String,
}

impl Parts {
    fn add(
        &mut self,
        spec: &ChartSpec,
        binary: &mut Vec<(String, Vec<u8>)>,
    ) -> Result<usize, String> {
        if spec.categories.len() >= 1_048_576 || spec.series.len() >= 16_384 {
            return Err("图表数据超出内嵌工作簿的容量".into());
        }
        let index = self.xml.len() / 2 + 1;
        let chart = chart_xml(spec)?;
        let bytes = oo_xlsx::write_xlsx(&data_sheet(spec)).map_err(|err| err.to_string())?;
        let file = format!("chart{index}");
        self.xml.push((format!("ppt/charts/{file}.xml"), chart));
        self.xml.push((format!("ppt/charts/_rels/{file}.xml.rels"),relationships_xml(&format!(
            r#"<Relationship Id="rIdData" Type="{PACKAGE}" Target="../embeddings/{file}.xlsx"/>"#
        ))));
        binary.push((format!("ppt/embeddings/{file}.xlsx"), bytes));
        write!(self.types,r#"<Override PartName="/ppt/charts/{file}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/ppt/embeddings/{file}.xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>"#).unwrap();
        Ok(index)
    }
}

pub(super) fn append(
    node: &SceneNode,
    chart: &ChartNode,
    output: &mut String,
    ctx: &mut SlideExportContext<'_>,
) {
    let id = match ctx.charts.add(&chart.spec, ctx.binary_parts) {
        Ok(id) => id,
        Err(detail) => {
            ctx.report.unsupported.push(report_item(
                PptxReportKind::Unsupported,
                "chartSpec",
                &node.id,
                detail,
                Some("简化图表数据后重试"),
            ));
            return;
        }
    };
    write!(
        ctx.relationships,
        r#"<Relationship Id="rIdChart{id}" Type="{REL}" Target="../charts/chart{id}.xml"/>"#
    )
    .unwrap();
    write!(output,r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{}" name="{}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm rot="{}">{}</p:xfrm><a:graphic><a:graphicData uri="{C}"><c:chart xmlns:c="{C}" r:id="rIdChart{id}"/></a:graphicData></a:graphic></p:graphicFrame>"#,
        numeric_id(&node.id),xml_escaped(node.name.as_deref().unwrap_or("")),(node.transform.rotation*60_000.).round(),graphic_frame_xfrm_xml(node)).unwrap();
}

// The minimal deck has no master theme. Relying on automatic fills produces
// invisible plots in Impress. Write the same palette as the editor explicitly.
const PALETTE: [&str; 6] = ["2458D3", "17A88B", "EF9F28", "8B5CF6", "EF5E8D", "40A9FF"];

fn default_fill(i: usize) -> String {
    format!(
        r#"<a:solidFill><a:srgbClr val="{}"/></a:solidFill>"#,
        PALETTE[i % PALETTE.len()]
    )
}

fn series_fill(color: &ColorRef) -> String {
    if let ColorRef::Rgba(c) = color {
        let alpha = (u32::from(c.a) * 100_000 + 127) / 255;
        return format!(
            r#"<a:solidFill><a:srgbClr val="{:02X}{:02X}{:02X}"><a:alpha val="{alpha}"/></a:srgbClr></a:solidFill>"#,
            c.r, c.g, c.b
        );
    }
    text_color_xml(color)
}

fn range(col: &str, rows: usize) -> String {
    format!("Sheet1!${col}$2:${col}${}", rows + 1)
}

fn points(xml: &mut String, values: &[impl ToString]) -> Result<(), String> {
    write!(xml, r#"<c:ptCount val="{}"/>"#, values.len()).unwrap();
    for (i, value) in values.iter().enumerate() {
        write!(
            xml,
            r#"<c:pt idx="{i}"><c:v>{}</c:v></c:pt>"#,
            xml_escaped(&value.to_string())
        )
        .unwrap();
        if xml.len() > MAX_XML_PART_BYTES {
            return Err("图表 XML 超出容量".into());
        }
    }
    Ok(())
}

fn chart_xml(spec: &ChartSpec) -> Result<String, String> {
    let mut xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"><c:chart>"#
    );
    if let Some(title) = &spec.title {
        write!(xml,r#"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>"#,xml_escaped(title)).unwrap();
    } else {
        xml.push_str(r#"<c:autoTitleDeleted val="1"/>"#);
    }
    let (family, params) = match spec.chart_type {
        ChartType::Column => (
            "barChart",
            r#"<c:barDir val="col"/><c:grouping val="clustered"/>"#,
        ),
        ChartType::Bar => (
            "barChart",
            r#"<c:barDir val="bar"/><c:grouping val="clustered"/>"#,
        ),
        ChartType::Line => ("lineChart", r#"<c:grouping val="standard"/>"#),
        ChartType::Pie => ("pieChart", r#"<c:varyColors val="1"/>"#),
    };
    write!(xml, "<c:plotArea><c:layout/><c:{family}>{params}").unwrap();
    for (i, series) in spec.series.iter().enumerate() {
        let col = oo_xlsx::column_name((i + 1) as u32);
        write!(xml,r#"<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache>"#).unwrap();
        points(&mut xml, std::slice::from_ref(&series.name))?;
        xml.push_str("</c:strCache></c:strRef></c:tx>");
        let fill = series
            .color
            .as_ref()
            .map(series_fill)
            .unwrap_or_else(|| default_fill(i));
        if spec.chart_type == ChartType::Line {
            write!(xml,r#"<c:spPr><a:ln w="33200">{fill}</a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>{fill}<a:ln>{fill}</a:ln></c:spPr></c:marker>"#).unwrap();
        } else {
            if spec.chart_type != ChartType::Pie || series.color.is_some() {
                write!(xml, "<c:spPr>{fill}</c:spPr>").unwrap();
            }
            if spec.chart_type == ChartType::Pie {
                for j in 0..series.values.len() {
                    write!(
                        xml,
                        r#"<c:dPt><c:idx val="{j}"/><c:spPr>{}</c:spPr></c:dPt>"#,
                        default_fill(j)
                    )
                    .unwrap();
                    if xml.len() > MAX_XML_PART_BYTES {
                        return Err("图表 XML 超出容量".into());
                    }
                }
            }
        }
        write!(
            xml,
            "<c:cat><c:strRef><c:f>{}</c:f><c:strCache>",
            range("A", spec.categories.len())
        )
        .unwrap();
        points(&mut xml, &spec.categories)?;
        write!(xml,"</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>{}</c:f><c:numCache><c:formatCode>General</c:formatCode>",range(&col,series.values.len())).unwrap();
        points(&mut xml, &series.values)?;
        xml.push_str("</c:numCache></c:numRef></c:val></c:ser>");
    }
    if spec.chart_type == ChartType::Pie {
        xml.push_str("</c:pieChart>");
    } else {
        let (cat, val, orientation) = if spec.chart_type == ChartType::Bar {
            ("l", "b", "maxMin")
        } else {
            ("b", "l", "minMax")
        };
        write!(xml,r#"<c:axId val="1"/><c:axId val="2"/></c:{family}><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="{orientation}"/></c:scaling><c:axPos val="{cat}"/><c:crossAx val="2"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="{val}"/><c:majorGridlines/><c:crossAx val="1"/><c:crosses val="autoZero"/></c:valAx>"#).unwrap();
    }
    xml.push_str(r#"</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart><c:externalData r:id="rIdData"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>"#);
    if xml.len() > MAX_XML_PART_BYTES {
        return Err("图表 XML 超出容量".into());
    }
    Ok(xml)
}

type ChartResult<T> = Result<T, &'static str>;

fn child<'a, 'i>(n: Node<'a, 'i>, name: &str) -> ChartResult<Node<'a, 'i>> {
    let mut matches = n.children().filter(|v| v.has_tag_name((C, name)));
    let item = matches.next().ok_or("图表缺少必需元素")?;
    if matches.next().is_some() {
        return Err("图表元素重复");
    }
    Ok(item)
}

fn val<'a, 'i>(n: Node<'a, 'i>, name: &str) -> ChartResult<&'a str> {
    child(n, name)?.attribute("val").ok_or("缺少图表属性值")
}

// Use the actual point collection as the bound. Never allocate based on the
// declared ptCount or a potentially sparse point index.
fn read_points<'a, 'i>(
    source: Node<'a, 'i>,
    kind: &str,
    expected: Option<&str>,
) -> ChartResult<Vec<&'a str>> {
    let mut elements = source.children().filter(Node::is_element);
    let base = elements.next().ok_or("没有图表数据")?;
    if elements.next().is_some() {
        return Err("单组数据有多个来源");
    }
    let cache = if base.has_tag_name((C, format!("{kind}Ref").as_str())) {
        let reference = child(base, "f")?.text().ok_or("缺少图表数据引用")?;
        if expected.is_none_or(|r| {
            reference != r && reference.strip_prefix("'Sheet1'!") != r.strip_prefix("Sheet1!")
        }) {
            return Err("数据引用未对应内嵌工作表");
        }
        child(base, &format!("{kind}Cache"))?
    } else if expected.is_none() && base.has_tag_name((C, format!("{kind}Lit").as_str())) {
        base
    } else {
        return Err("暂不支持此图表数据源");
    };
    let mut points = cache
        .children()
        .filter(|v| v.has_tag_name((C, "pt")))
        .map(|p| {
            Ok((
                p.attribute("idx")
                    .and_then(|v| v.parse::<usize>().ok())
                    .ok_or("图表点序号无效")?,
                child(p, "v")?.text().ok_or("图表点为空")?,
            ))
        })
        .collect::<ChartResult<Vec<_>>>()?;
    if points.is_empty() || val(cache, "ptCount")?.parse() != Ok(points.len()) {
        return Err("图表数据点数量不完整");
    }
    points.sort_unstable_by_key(|p| p.0);
    if points.iter().enumerate().any(|(i, p)| i != p.0) {
        return Err("图表点序号重复或不连续");
    }
    Ok(points.into_iter().map(|p| p.1).collect())
}

fn read_color(ser: Node<'_, '_>, line: bool, index: usize) -> ChartResult<Option<ColorRef>> {
    let Some(props) = ser.children().find(|v| v.has_tag_name((C, "spPr"))) else {
        return Ok(None);
    };
    let fill = if line {
        props
            .children()
            .find(|v| v.has_tag_name((A, "ln")))
            .ok_or("折线样式无法保留")?
    } else {
        props
    };
    let mut children = fill.children().filter(Node::is_element);
    let Some(solid) = children.next() else {
        return Ok(None);
    };
    if !solid.has_tag_name((A, "solidFill")) || children.next().is_some() {
        return Err("暂不支持复杂系列样式");
    }
    let mut colors = solid.children().filter(Node::is_element);
    let color = colors.next().ok_or("缺少系列颜色")?;
    if colors.next().is_some() {
        return Err("系列颜色重复");
    }
    let code = color.attribute("val").ok_or("系列颜色无效")?;
    if color.has_tag_name((A, "schemeClr")) && !color.children().any(|n| n.is_element()) {
        return theme_color_token(code.as_bytes())
            .map(ColorRef::Theme)
            .map(Some)
            .ok_or("未知主题色");
    }
    if !color.has_tag_name((A, "srgbClr")) {
        return Err("不支持的系列颜色类型");
    }
    let mut rgba = parse_hex_color(code).ok_or("系列颜色值无效")?;
    let mut transforms = color.children().filter(Node::is_element);
    if let Some(alpha) = transforms.next() {
        if !alpha.has_tag_name((A, "alpha")) || transforms.next().is_some() {
            return Err("不支持的颜色变换");
        }
        let value = alpha
            .attribute("val")
            .and_then(|x| x.parse::<u32>().ok())
            .filter(|n| *n <= 100_000)
            .ok_or("透明度无效")?;
        rgba.a = ((value * 255 + 50_000) / 100_000) as u8;
    } else if code == PALETTE[index % PALETTE.len()] {
        // Explicit RGBA values (even opaque ones) always carry their alpha.
        return Ok(None);
    }
    Ok(Some(ColorRef::Rgba(rgba)))
}

fn parse_chart(root: Node<'_, '_>, embedded: bool) -> ChartResult<ChartSpec> {
    if !root.has_tag_name((C, "chartSpace")) {
        return Err("图表命名空间错误");
    }
    let chart = child(root, "chart")?;
    let plot = child(chart, "plotArea")?;
    let mut families = plot
        .children()
        .filter(|n| n.is_element() && n.tag_name().name().ends_with("Chart"));
    let family = families.next().ok_or("未找到图表类型")?;
    if families.next().is_some() || family.tag_name().namespace() != Some(C) {
        return Err("暂不支持组合图");
    }
    let chart_type = match family.tag_name().name() {
        "barChart" => match val(family, "barDir")? {
            "bar" => ChartType::Bar,
            "col" => ChartType::Column,
            _ => return Err("未知柱形方向"),
        },
        "lineChart" => ChartType::Line,
        "pieChart" => ChartType::Pie,
        _ => return Err("暂不支持此图表类型"),
    };
    if family.children().any(|v| {
        v.has_tag_name((C, "grouping"))
            && !matches!(v.attribute("val"), Some("clustered" | "standard"))
    }) {
        return Err("暂不支持堆积图");
    }
    if plot.descendants().any(|v| {
        v.is_element()
            && matches!(
                v.tag_name().name(),
                "trendline"
                    | "errBars"
                    | "dLbls"
                    | "title"
                    | "logBase"
                    | "extLst"
                    | "pictureOptions"
                    | "explosion"
                    | "dTable"
            )
    }) {
        return Err("暂不支持自定义数据点、标签、趋势线或坐标轴效果");
    }
    let title = if chart.children().any(|n| n.has_tag_name((C, "title"))) {
        let rich = child(child(child(chart, "title")?, "tx")?, "rich")?;
        let text = rich
            .children()
            .filter(|n| n.has_tag_name((A, "p")))
            .map(|p| {
                p.descendants()
                    .filter(|n| n.has_tag_name((A, "t")))
                    .filter_map(|n| n.text())
                    .collect::<String>()
            })
            .collect::<Vec<_>>()
            .join("\n");
        Some(text)
    } else {
        None
    };
    let mut categories = vec![];
    let mut series = Vec::new();
    for (i, ser) in family
        .children()
        .filter(|n| n.has_tag_name((C, "ser")))
        .enumerate()
    {
        if val(ser, "order")?.parse() != Ok(i) || val(ser, "idx")?.parse() != Ok(i) {
            return Err("系列顺序无法无损映射");
        }
        let col = oo_xlsx::column_name((i + 1) as u32);
        let tx = child(ser, "tx")?;
        let name = if !embedded {
            child(tx, "v")?.text().ok_or("缺少系列名称")?
        } else {
            let labels = read_points(tx, "str", Some(&format!("Sheet1!${col}$1")))?;
            if labels.len() != 1 {
                return Err("图表系列名称无效");
            }
            labels[0]
        };
        let count = child(ser, "val")?
            .descendants()
            .filter(|v| v.has_tag_name((C, "pt")))
            .count();
        let labels = read_points(
            child(ser, "cat")?,
            "str",
            embedded.then_some(range("A", count).as_str()),
        )?;
        let values = read_points(
            child(ser, "val")?,
            "num",
            embedded.then_some(range(&col, count).as_str()),
        )?
        .into_iter()
        .map(|x| {
            x.parse::<f64>()
                .ok()
                .filter(|v| v.is_finite())
                .ok_or("图表数值无效")
        })
        .collect::<ChartResult<Vec<_>>>()?;
        if i == 0 {
            categories = labels.into_iter().map(String::from).collect()
        } else if categories != labels {
            return Err("各系列的图表分类不一致");
        }
        if values.len() != categories.len() {
            return Err("图表数值与分类数量不一致");
        }
        for (point_index, point) in ser
            .children()
            .filter(|n| n.has_tag_name((C, "dPt")))
            .enumerate()
        {
            if chart_type != ChartType::Pie
                || point_index >= values.len()
                || val(point, "idx")?.parse() != Ok(point_index)
                || child(point, "spPr").is_err()
                || read_color(point, false, point_index)?.is_some()
                || !point.descendants().any(|n| {
                    n.has_tag_name((A, "srgbClr"))
                        && n.attribute("val") == Some(PALETTE[point_index % PALETTE.len()])
                })
            {
                return Err("暂不支持自定义数据点样式");
            }
        }
        series.push(ChartSeries {
            name: name.into(),
            values,
            color: read_color(ser, chart_type == ChartType::Line, i)?,
        });
    }
    if series.is_empty() {
        return Err("图表缺少数据系列");
    }
    Ok(ChartSpec {
        chart_type,
        title,
        categories,
        series,
    })
}

#[derive(Default)]
pub(super) struct Import {
    seen: HashSet<String>,
    expanded: u64,
}

impl Import {
    fn workbook(&mut self, bytes: &[u8], spec: &ChartSpec) -> ChartResult<()> {
        let mut nested = open_archive(bytes).map_err(|_| "图表工作簿无效")?;
        for i in 0..nested.len() {
            let part = nested.by_index(i).map_err(|_| "图表工作簿无法读取")?;
            self.expanded = self.expanded.saturating_add(part.size());
            if self.expanded > MAX_ARCHIVE_UNCOMPRESSED_BYTES {
                return Err("内嵌图表工作簿合计大小超限");
            }
        }
        let model = oo_xlsx::read_xlsx(bytes).map_err(|_| "图表需要可读取的独立 XLSX 数据表")?;
        let [sheet] = model.sheets.as_slice() else {
            return Err("仅支持单表图表数据");
        };
        if sheet.name != "Sheet1"
            || sheet.metadata != Default::default()
            || !model.metadata.named_ranges.is_empty()
        {
            return Err("图表工作表名称或元数据无法保留");
        }
        let cells = sheet
            .cells
            .iter()
            .map(|c| ((c.row, c.column), c))
            .collect::<HashMap<_, _>>();
        let expected = data_sheet(spec);
        if cells.len() != expected.sheets[0].cells.len() {
            return Err("图表内嵌工作表存在额外或缺失的单元格");
        }
        for want in &expected.sheets[0].cells {
            let cell = cells
                .get(&(want.row, want.column))
                .ok_or("内嵌表格数据范围不匹配")?;
            if cell.formula.is_some() || !cell.attrs.is_empty() || cell.style.is_some() {
                return Err("图表数据含公式、样式或附加属性");
            }
            if cell.value != want.value
                && (want.value.as_ref().and_then(|v| v.as_f64()).is_none()
                    || cell.value.as_ref().and_then(|v| v.as_f64())
                        != want.value.as_ref().and_then(|v| v.as_f64()))
            {
                return Err("内嵌工作簿与图表缓存的值不一致");
            }
        }
        Ok(())
    }

    fn load<Rd: Read + std::io::Seek>(
        &mut self,
        archive: &mut zip::ZipArchive<Rd>,
        path: &str,
        report: &mut PptxLossReport,
    ) -> ChartResult<ChartSpec> {
        if !path.starts_with("ppt/charts/")
            || !path.ends_with(".xml")
            || !self.seen.insert(path.into())
        {
            return Err("必须使用独立的图表部件");
        }
        let bytes = read_relationship_part(archive, path, MAX_XML_PART_BYTES)
            .map_err(|_| "无法读取图表部件")?;
        let doc = Document::parse_with_options(
            std::str::from_utf8(&bytes).map_err(|_| "图表编码无效")?,
            roxmltree::ParsingOptions {
                nodes_limit: 2_000_000,
                ..Default::default()
            },
        )
        .map_err(|_| "无法解析图表 XML")?;
        let root = doc.root_element();
        let rels = relationships_for(archive, path, report).map_err(|_| "图表关联文件无效")?;
        let embedded = root.children().any(|v| v.has_tag_name((C, "externalData")));
        let spec = parse_chart(root, embedded)?;
        if embedded {
            let id = child(root, "externalData")?
                .attribute((R, "id"))
                .ok_or("图表缺少工作簿引用")?;
            let book = rels
                .get(id)
                .filter(|r| {
                    rels.len() == 1
                        && r.kind == PACKAGE
                        && r.target.starts_with("ppt/embeddings/")
                        && r.target.ends_with(".xlsx")
                })
                .ok_or("只支持内部 XLSX 工作簿关联")?;
            if !self.seen.insert(book.target.clone()) {
                return Err("图表工作簿不可共用");
            }
            let bytes = read_relationship_part(archive, &book.target, MAX_MEDIA_PART_BYTES)
                .map_err(|_| "无法读取图表工作簿")?;
            self.workbook(&bytes, &spec)?;
            // The initial archive scan conservatively flags every embedding.
            // Clear only this exact validated data source, never arbitrary OLE parts.
            report
                .unsupported
                .retain(|item| item.capability != "ole" || item.part != book.target);
        } else if !rels.is_empty() {
            return Err("图表含有未映射的关系");
        }
        Ok(spec)
    }

    pub fn slide<Rd: Read + std::io::Seek>(
        &mut self,
        archive: &mut zip::ZipArchive<Rd>,
        rels: &HashMap<String, Relationship>,
        report: &mut PptxLossReport,
    ) -> HashMap<String, ChartSpec> {
        let mut charts = HashMap::new();
        for (id, rel) in rels.iter().filter(|(_, rel)| rel.kind == REL) {
            match self.load(archive, &rel.target, report) {
                Ok(spec) => {
                    charts.insert(id.clone(), spec);
                }
                Err(detail) => unsupported(report, &rel.target, detail),
            }
        }
        charts
    }
}

pub(super) fn unsupported(report: &mut PptxLossReport, part: &str, detail: &str) {
    report.unsupported.push(report_item(
        PptxReportKind::Unsupported,
        "chart",
        part,
        detail,
        Some("请使用独立、未堆积的柱状图、条形图、折线图或饼图"),
    ));
}

// Consume the frame so its non-visual properties and transform cannot override
// a parent group. Table contents are handled in the separate table pass.
pub(super) fn frame(
    reader: &mut Reader<&[u8]>,
    slide: usize,
    sequence: usize,
    charts: &mut HashMap<String, ChartSpec>,
    report: &mut PptxLossReport,
) -> Result<Option<SceneNode>, PptxError> {
    let mut draft = SlideNodeDraft {
        sequence,
        transform: default_transform(sequence),
        ..Default::default()
    };
    let mut reference = None;
    let mut kind = None;
    let mut offset = false;
    let mut size = false;
    let mut depth = 1;
    loop {
        let event = reader.read_event()?;
        if matches!(event, Event::Start(_)) {
            depth += 1;
        }
        match event {
            Event::Start(e) | Event::Empty(e) => match local_name(e.name().as_ref()) {
                b"graphicData" => kind = attr(&e, b"uri"),
                b"cNvPr" => {
                    if let Some(id) = attr(&e, b"id") {
                        draft.id = format!("slide-{}-node-{id}", slide + 1);
                    }
                    draft.name = attr(&e, b"name");
                }
                b"xfrm" => draft.transform.rotation = parse_coordinate(&e, b"rot", 0.)? / 60_000.,
                b"off" if kind.is_none() => {
                    draft.transform.x = parse_coordinate(&e, b"x", 0.)?;
                    draft.transform.y = parse_coordinate(&e, b"y", 0.)?;
                    offset = true;
                }
                b"ext" if kind.is_none() && attr(&e, b"cx").is_some() => {
                    draft.transform.width = parse_coordinate(&e, b"cx", 0.)?;
                    draft.transform.height = parse_coordinate(&e, b"cy", 0.)?;
                    size = true;
                }
                b"chart" => {
                    if reference.is_some() {
                        unsupported(report, "graphicFrame", "一个框架包含多个图表")
                    }
                    reference = relationship_id_attr(&e);
                }
                _ => {}
            },
            Event::End(_) => {
                depth -= 1;
                if depth == 0 {
                    break;
                }
            }
            Event::Eof => return Err(PptxError::InvalidStructure("图表框架不完整".into())),
            _ => {}
        }
    }
    if kind.as_deref() != Some(C) && reference.is_none() {
        return Ok(None);
    }
    if kind.as_deref() != Some(C) || draft.id.is_empty() || !offset || !size {
        unsupported(report, "graphicFrame", "图表类型或位置不完整");
        return Ok(None);
    }
    let Some(spec) = reference.and_then(|id| charts.remove(&id)) else {
        unsupported(report, &draft.id, "图表缺少可用的关联数据");
        return Ok(None);
    };
    Ok(Some(scene_node_from_draft(
        draft,
        SceneNodeKind::Chart(ChartNode { spec }),
    )))
}
