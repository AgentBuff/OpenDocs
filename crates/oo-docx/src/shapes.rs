//! WordprocessingShape export. Convert only paths from the application
//! catalog. Word gets real editable curves and text, not an attached snapshot.
pub(crate) mod group;
pub(crate) mod links;
mod vml;
use kurbo::{BezPath, PathEl, Point};
use oo_document::shape::{presets, Floating, Shape};
use std::fmt::Write as _;
pub(crate) use vml::read as read_vml;

const EMU: u32 = 9525; // 96 CSS pixels/inch
const NAME: &str = "AgentBuff Shape ";
const BOX: &str = "AgentBuff TextBox ";

fn path_xml(xml: &mut String, shape: &Shape<'_>, path: &str, fill: bool) {
    if path.is_empty() {
        return;
    }
    let geometry = BezPath::from_svg(path).expect("invalid path in document-shapes.json");
    let (w, h) = shape.extent();
    let cx = w * EMU;
    let cy = h * EMU;
    let inset = (shape.weight + 3) as f64 * EMU as f64;
    let point = |xml: &mut String, p: Point| {
        let p = match shape.angle {
            90 => Point::new(100. - p.y, p.x),
            270 => Point::new(p.y, 100. - p.x),
            _ => p,
        };
        let x = (inset * 0.5 + p.x * (cx as f64 - inset) / 100.).round() as i64;
        let y = (inset * 0.5 + p.y * (cy as f64 - inset) / 100.).round() as i64;
        let _ = write!(xml, r#"<a:pt x="{x}" y="{y}"/>"#);
    };
    let _ = write!(
        xml,
        r#"<a:path w="{cx}" h="{cy}" fill="{}">"#,
        if fill { "norm" } else { "none" }
    );
    for segment in geometry.elements() {
        let (tag, points): (_, &[Point]) = match *segment {
            PathEl::MoveTo(p) => ("moveTo", &[p]),
            PathEl::LineTo(p) => ("lnTo", &[p]),
            PathEl::QuadTo(p, q) => ("quadBezTo", &[p, q]),
            PathEl::CurveTo(p, q, r) => ("cubicBezTo", &[p, q, r]),
            PathEl::ClosePath => {
                xml.push_str("<a:close/>");
                continue;
            }
        };
        let _ = write!(xml, "<a:{tag}>");
        for p in points {
            point(xml, *p);
        }
        let _ = write!(xml, "</a:{tag}>");
    }
    xml.push_str("</a:path>");
}

fn text_frame(xml: &mut String, s: &Shape<'_>, frame: &oo_document::shape::TextBox) {
    let size = (frame.font_px as f64 * 1.5).round() as u32;
    // An explicit East Asian face and language keep vertical CJK runs
    // together on readers that otherwise mix fallback fonts within a column.
    let font = if frame.vertical {
        "SimSun"
    } else {
        "Microsoft YaHei"
    };
    let line = frame.font_px * 21;
    xml.push_str("<wps:txbx><w:txbxContent>");
    for paragraph in s.label.split('\n') {
        let _ = write!(
            xml,
            r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/><w:jc w:val="{}"/></w:pPr><w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="{font}" w:eastAsia="{font}" w:hAnsi="{font}"/><w:b w:val="{}"/><w:i w:val="{}"/><w:color w:val="{}"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/><w:lang w:val="zh-CN" w:eastAsia="zh-CN"/></w:rPr>"#,
            frame.align,
            u8::from(frame.bold),
            u8::from(frame.italic),
            &s.ink[1..]
        );
        for (i, part) in paragraph.split('\t').enumerate() {
            if i > 0 {
                xml.push_str("<w:tab/>");
            }
            let value = part
                .chars()
                .filter(|c| crate::is_xml_char(*c))
                .collect::<String>();
            let _ = write!(
                xml,
                r#"<w:t xml:space="preserve">{}</w:t>"#,
                crate::xml_escape(&value)
            );
        }
        xml.push_str("</w:r></w:p>");
    }
    let pad = (s.weight + 8) * EMU;
    let warp = frame
        .warp
        .map(|id| format!(r#"<a:prstTxWarp prst="{id}"><a:avLst/></a:prstTxWarp>"#))
        .unwrap_or_default();
    let _ = write!(
        xml,
        r#"</w:txbxContent></wps:txbx><wps:bodyPr vert="{}" wrap="square" lIns="{pad}" tIns="{pad}" rIns="{pad}" bIns="{pad}" anchor="t">{warp}<a:noAutofit/></wps:bodyPr>"#,
        if frame.vertical { "vert" } else { "horz" }
    );
}

fn textbox(xml: &mut String, s: &Shape<'_>) {
    let size = (s.font_size() * 1.5).round() as u32;
    let (_, _, span) = s.text_area();
    let label = s
        .label
        .chars()
        .filter(|c| crate::is_xml_char(*c))
        .collect::<String>();
    let flow = s.preset.id == "flow";
    xml.push_str("<wps:txbx><w:txbxContent><w:p><w:pPr>");
    if flow {
        let dx = (s.width - s.weight - 3) as f64 * 0.36;
        xml.push_str("<w:tabs>");
        for center in [-dx, 0., dx] {
            let pos = ((s.width as f64 / 2. + center) * 15.).round() as u32;
            let _ = write!(xml, r#"<w:tab w:val="center" w:pos="{pos}"/>"#);
        }
        xml.push_str("</w:tabs>");
    }
    let _ = write!(
        xml,
        r#"<w:spacing w:before="0" w:after="0"/><w:jc w:val="{}"/></w:pPr>"#,
        if flow { "left" } else { "center" }
    );
    let mut text = |value: &str| {
        let pct = (span / (value.chars().count().max(1) as f64 * s.font_size()) * 100.)
            .round()
            .clamp(1., 100.) as u32;
        let _ = write!(
            xml,
            r#"<w:r><w:rPr><w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei"/><w:color w:val="{}"/><w:w w:val="{pct}"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr>"#,
            &s.ink[1..]
        );
        if flow {
            xml.push_str("<w:tab/>");
        }
        let _ = write!(
            xml,
            r#"<w:t xml:space="preserve">{}</w:t></w:r>"#,
            crate::xml_escape(value)
        );
    };
    if flow {
        text("输入阶段");
    }
    text(&label);
    if flow {
        text("成果交付");
    }
    xml.push_str("</w:p></w:txbxContent></wps:txbx>");
}

fn close_properties(shape: &Shape<'_>, tag: &str) -> String {
    if let Some(url) = &shape.action_url {
        format!(
            r#"><a:hlinkClick r:id="{}"/></{tag}>"#,
            crate::references::link_relationship(url)
        )
    } else {
        "/>".into()
    }
}

pub(crate) fn append(xml: &mut String, s: Shape<'_>, id: usize) {
    let (width, height) = s.extent();
    // Inline Word shapes can be laid out using either extent. Project a
    // quarter-turn into the editable path so both boxes have the same size.
    let object_name = if s.text_box.is_some() { BOX } else { NAME };
    let cx = width * EMU;
    let cy = height * EMU;
    xml.push_str("<w:r><w:drawing>");
    let container = if let Some(f) = s.floating {
        let position = |align: Option<&str>, offset: i32| match align {
            Some(value) => format!("<wp:align>{value}</wp:align>"),
            None => format!("<wp:posOffset>{}</wp:posOffset>", offset * EMU as i32),
        };
        let _ = write!(
            xml,
            r#"<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{}" behindDoc="{}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="{}">{}</wp:positionH><wp:positionV relativeFrom="{}">{}</wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:wrapNone/>"#,
            f.order,
            u8::from(f.behind),
            f.relative_h,
            position(f.align_h, f.x),
            f.relative_v,
            position(f.align_v, f.y)
        );
        "anchor"
    } else if let Some(side) = s.wrap_side {
        let text = if side == "left" { "right" } else { "left" };
        let _ = write!(
            xml,
            r#"<wp:anchor distT="0" distB="76200" distL="114300" distR="114300" simplePos="0" relativeHeight="{id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>{side}</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:wrapSquare wrapText="{text}"/>"#
        );
        "anchor"
    } else {
        let _ = write!(
            xml,
            r#"<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>"#
        );
        "inline"
    };
    let _ = write!(
        xml,
        r#"<wp:docPr id="{id}" name="{object_name}{} {id}" descr="{}"{}<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
        s.preset.id,
        crate::xml_escape(&s.preset.name),
        close_properties(&s, "wp:docPr")
    );
    append_shape(xml, &s, None);
    let _ = write!(
        xml,
        "</a:graphicData></a:graphic></wp:{container}></w:drawing></w:r>"
    );
}

fn append_shape(xml: &mut String, s: &Shape<'_>, placement: Option<(u32, u32, u32, &str)>) {
    let (width, height) = s.extent();
    let properties = if s.text_box.is_some() {
        r#"txBox="1""#
    } else {
        ""
    };
    let cx = width * EMU;
    let cy = height * EMU;
    let side = !s.angle.is_multiple_of(180);
    let (flip_x, flip_y) = if side {
        (s.flip_y, s.flip_x)
    } else {
        (s.flip_x, s.flip_y)
    };
    xml.push_str(r#"<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#);
    let (x, y) = if let Some((id, x, y, title)) = placement {
        let object_name = if s.text_box.is_some() { BOX } else { NAME };
        let _ = write!(
            xml,
            r#"<wps:cNvPr id="{id}" name="{object_name}{} {id}" title="{title}"{}"#,
            s.preset.id,
            close_properties(s, "wps:cNvPr")
        );
        (x * EMU, y * EMU)
    } else {
        (0, 0)
    };
    let _ = write!(
        xml,
        r#"<wps:cNvSpPr {properties}/><wps:spPr><a:xfrm rot="{}" flipH="{}" flipV="{}"><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>"#,
        if side { 0 } else { s.angle * 60000 },
        u8::from(flip_x),
        u8::from(flip_y)
    );
    if s.text_box.is_some() {
        xml.push_str(r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#);
    } else {
        xml.push_str("<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/>");
        if placement.is_some() {
            xml.push_str(r#"<a:cxnLst><a:cxn ang="16200000"><a:pos x="hc" y="t"/></a:cxn><a:cxn ang="10800000"><a:pos x="l" y="vc"/></a:cxn><a:cxn ang="5400000"><a:pos x="hc" y="b"/></a:cxn><a:cxn ang="0"><a:pos x="r" y="vc"/></a:cxn></a:cxnLst>"#);
        } else {
            xml.push_str("<a:cxnLst/>");
        }
        xml.push_str(r#"<a:rect l="l" t="t" r="r" b="b"/><a:pathLst>"#);
        path_xml(xml, s, &s.preset.path, true);
        path_xml(xml, s, &s.preset.detail, false);
        xml.push_str("</a:pathLst></a:custGeom>");
    }
    // Writer applies a transparent solid shape's alpha to warped glyphs too.
    // An explicit noFill on the frame keeps the text ink opaque.
    if s.no_fill && s.text_box.as_ref().is_some_and(|b| b.warp.is_some()) {
        xml.push_str("<a:noFill/>");
    } else {
        let alpha = if s.no_fill {
            r#"<a:alpha val="0"/>"#
        } else {
            ""
        };
        let _ = write!(
            xml,
            r#"<a:solidFill><a:srgbClr val="{}">{alpha}</a:srgbClr></a:solidFill>"#,
            &s.fill[1..]
        );
    }
    if s.text_box.as_ref().is_some_and(|b| b.no_stroke) {
        let _ = write!(
            xml,
            r#"<a:ln w="{}"><a:noFill/></a:ln></wps:spPr>"#,
            s.weight * EMU
        );
    } else {
        let _ = write!(
            xml,
            r#"<a:ln w="{}" cap="rnd"><a:solidFill><a:srgbClr val="{}"/></a:solidFill><a:prstDash val="{}"/><a:round/></a:ln></wps:spPr>"#,
            s.weight * EMU,
            &s.stroke[1..],
            if s.dashed { "dash" } else { "solid" }
        );
    }
    if let Some(frame) = &s.text_box {
        text_frame(xml, s, frame);
        let _ = write!(xml, "</wps:wsp>");
        return;
    }
    textbox(xml, s);
    let (x, y, _) = s.text_area();
    let (x, y, vert) = match s.angle {
        90 => (-y, x, "vert"),
        270 => (y, -x, "vert270"),
        _ => (x, y, "horz"),
    };
    let inset = |offset: f64| (offset * 2. * EMU as f64).round() as u32;
    let _ = write!(
        xml,
        r#"<wps:bodyPr vert="{vert}" wrap="none" lIns="{}" tIns="{}" rIns="{}" bIns="{}" anchor="ctr"><a:noAutofit/></wps:bodyPr></wps:wsp>"#,
        inset(x),
        inset(y),
        inset(-x),
        inset(-y)
    );
}

use crate::{
    xml::{attr, end_local_name, local_name, skip_subtree},
    DocxError,
};
use oo_schema::{
    BlockAlignment, BlockData, BlockExtension, BlockPresentation, DocumentBlock, DocumentBlockKind,
};
use quick_xml::{events::Event, Reader};

pub(crate) enum Drawing {
    Image {
        relation: String,
        alt: String,
        width: Option<f32>,
        height: Option<f32>,
        // Inline pictures get their offsets from the carrier paragraph.
        placement: Option<oo_schema::ImagePlacement>,
    },
    Shape(Box<WordShape>),
    Group(group::Group),
}

#[derive(Default)]
pub(crate) struct WordShape {
    hyperlink: Option<String>,
    pub(crate) member: Option<Box<group::Member>>,
    kind: String,
    text_box: bool,
    warp: Option<&'static str>,
    vertical: bool,
    font_px: Option<u32>,
    text_align: String,
    bold: bool,
    italic: bool,
    no_stroke: bool,
    floating: Option<Floating>,
    wrap_side: Option<&'static str>,
    offset_x: u32,
    offset_y: u32,
    label: String,
    width: u32,
    height: u32,
    angle: u32,
    weight: u32,
    flip_x: bool,
    flip_y: bool,
    dashed: bool,
    transparent: bool,
    fill: Option<String>,
    stroke: Option<String>,
    ink: Option<String>,
}

impl Drawing {
    pub(crate) fn resolve_links(&mut self, links: &std::collections::HashMap<String, String>) {
        let resolve = |shape: &mut WordShape| {
            shape.hyperlink = shape
                .hyperlink
                .take()
                .as_ref()
                .and_then(|id| links.get(id))
                .and_then(|url| oo_document::shape::action_url(url));
        };
        match self {
            Self::Shape(s) => resolve(s),
            Self::Group(g) => g.shapes.iter_mut().for_each(resolve),
            Self::Image { .. } => {}
        }
    }
}
impl WordShape {
    pub(crate) fn wraps_paragraph(&self) -> bool {
        self.wrap_side.is_some() || self.floating.is_some()
    }

    pub(crate) fn position(&mut self, x: f32, y: f32) {
        if self.floating.is_some() {
            return;
        }
        let pixels = |pt: f32| (pt * 4. / 3.).round().clamp(0., 960.) as u32;
        self.offset_x = pixels(x);
        self.offset_y = pixels(y);
    }
    pub(crate) fn block(self, id: String, align: &BlockAlignment) -> DocumentBlock {
        let mut raw = serde_json::json!({
            "shapeKind":self.kind,"label":self.label,"width":self.width,"height":self.height,
            "angle":self.angle,"flipX":self.flip_x,"flipY":self.flip_y,
            "weight":self.weight,"dashed":self.dashed,"noFill":self.transparent,
            "align":match align { BlockAlignment::Right=>"right",BlockAlignment::Center=>"center",_=>"left" }
        });
        if let Some(url) = self.hyperlink {
            raw["actionUrl"] = url.into();
        }
        if let Some(floating) = self.floating {
            raw["floating"] = serde_json::json!(floating);
            raw["align"] = "left".into();
        }
        if let Some(side) = self.wrap_side {
            raw["wrapSide"] = side.into();
            raw["align"] = side.into();
        }
        if self.wrap_side.is_none() && self.offset_x > 0 && matches!(align, BlockAlignment::Left) {
            raw["offsetX"] = self.offset_x.into();
        }
        if self.wrap_side.is_none() && self.offset_y > 0 {
            raw["offsetY"] = self.offset_y.into();
        }
        if self.text_box {
            raw["textBox"] = true.into();
            if let Some(warp) = self.warp {
                raw["textWarp"] = warp.into();
            }
            raw["vertical"] = self.vertical.into();
            raw["bold"] = self.bold.into();
            raw["italic"] = self.italic.into();
            raw["noStroke"] = self.no_stroke.into();
            raw["textAlign"] = self.text_align.into();
            raw["fontPx"] = self.font_px.unwrap_or(16).into();
        }
        for (name, value) in [
            ("fill", self.fill),
            ("stroke", self.stroke),
            ("ink", self.ink),
        ] {
            if let Some(color) = value {
                raw[name] = format!("#{color}").into();
            }
        }
        DocumentBlock {
            id,
            kind: DocumentBlockKind::Extension {
                type_id: "oo.shape".into(),
            },
            presentation: BlockPresentation::default(),
            content: None,
            children: vec![],
            data: BlockData::Extension(BlockExtension {
                type_id: "oo.shape".into(),
                raw,
            }),
        }
    }
}

// The name identifies our catalog item. Geometry settings and text always
// come from the visible Word shape, including edits made in the other app.
fn read_shape(reader: &mut Reader<&[u8]>, name: &str) -> Result<WordShape, DocxError> {
    let mut shape = WordShape {
        kind: name
            .strip_prefix(NAME)
            .and_then(|tail| tail.split_whitespace().next())
            .unwrap_or("")
            .to_string(),
        text_box: name.starts_with(BOX),
        text_align: "left".into(),
        weight: 2,
        ..Default::default()
    };
    let mut seen_paragraph = false;
    let mut in_textbox = false;
    let mut frame_fill = false;
    let mut frame_line = false;
    let mut quarter = 0;
    let mut line = false;
    let mut xfrm = false;
    let mut text = false;
    let mut tab = 0;
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) => {
                let num = |key| attr(&e, key).and_then(|s| s.parse::<u32>().ok());
                let flag = |key| matches!(attr(&e, key).as_deref(), Some("1" | "true"));
                let px = |key| num(key).map(|v| (v as f64 / EMU as f64).round() as u32);
                let rgb = || {
                    attr(&e, "val")
                        .filter(|s| s.len() == 6 && s.bytes().all(|c| c.is_ascii_hexdigit()))
                };
                match local_name(&e).as_slice() {
                    b"hlinkClick" if !in_textbox => shape.hyperlink = attr(&e, "id"),
                    b"cNvPr" if !in_textbox => {
                        let member = shape.member.get_or_insert_with(Default::default);
                        member.id = num("id");
                        member.anchor = attr(&e, "title").filter(|s| s.starts_with("oo_b_"));
                        let label = attr(&e, "name").unwrap_or_default();
                        member.name(&label);
                        if let Some(tail) = label.strip_prefix(NAME) {
                            shape.kind = tail.split_whitespace().next().unwrap_or_default().into();
                        }
                        shape.text_box |= label.starts_with(BOX);
                    }
                    b"cNvCnPr" => shape.member.get_or_insert_with(Default::default).native(),
                    b"stCxn" | b"endCxn" if !in_textbox => {
                        let member = shape.member.get_or_insert_with(Default::default);
                        let site = num("id").zip(num("idx").map(|n| n as usize));
                        if local_name(&e) == b"stCxn" {
                            member.start = site;
                        } else {
                            member.end = site;
                        }
                    }
                    b"off" if xfrm && shape.member.is_some() => {
                        shape.offset_x = px("x").unwrap_or_default();
                        shape.offset_y = px("y").unwrap_or_default();
                    }
                    b"txbxContent" => in_textbox = true,
                    b"srgbClr" | b"noFill" | b"alpha" if in_textbox => {}
                    b"cNvSpPr" if flag("txBox") => shape.text_box = true,
                    b"prstTxWarp" if shape.text_box => {
                        shape.warp = attr(&e, "prst")
                            .as_deref()
                            .and_then(oo_document::word_art::preset);
                    }
                    b"bodyPr" if shape.text_box => {
                        shape.vertical = matches!(
                            attr(&e, "vert").as_deref(),
                            Some("eaVert" | "vert" | "vert270" | "wordArtVert")
                        );
                    }
                    b"p" if shape.text_box => {
                        if seen_paragraph {
                            shape.label.push('\n');
                        }
                        seen_paragraph = true;
                    }
                    b"br" | b"cr" if shape.text_box => shape.label.push('\n'),
                    b"tab" if shape.text_box && attr(&e, "pos").is_none() => shape.label.push('\t'),
                    b"b" if shape.text_box => {
                        shape.bold =
                            !matches!(attr(&e, "val").as_deref(), Some("0" | "false" | "off"))
                    }
                    b"i" if shape.text_box => {
                        shape.italic =
                            !matches!(attr(&e, "val").as_deref(), Some("0" | "false" | "off"))
                    }
                    b"sz" if shape.text_box => {
                        shape.font_px =
                            num("val").map(|n| ((n as f64 / 1.5).round() as u32).clamp(8, 96))
                    }
                    b"jc" if shape.text_box => {
                        shape.text_align = match attr(&e, "val").as_deref() {
                            Some("center") => "center",
                            Some("right" | "end") => "right",
                            _ => "left",
                        }
                        .into()
                    }
                    b"solidFill" | b"gradFill" | b"pattFill" if !line && !in_textbox => {
                        frame_fill = true
                    }
                    b"noFill" if line => shape.no_stroke = true,
                    b"bodyPr"
                        if name.starts_with(NAME)
                            || (shape.member.is_some() && !shape.text_box) =>
                    {
                        quarter = match attr(&e, "vert").as_deref() {
                            Some("vert") => 90,
                            Some("vert270") => 270,
                            _ => 0,
                        };
                    }
                    b"xfrm" => {
                        xfrm = true;
                        shape.angle = (num("rot").unwrap_or(0) / 60000) % 360;
                        shape.flip_x = flag("flipH");
                        shape.flip_y = flag("flipV");
                    }
                    b"ext" if xfrm => {
                        shape.width = px("cx").unwrap_or_default().clamp(32, 960);
                        shape.height = px("cy").unwrap_or_default().clamp(32, 960);
                    }
                    b"ln" => {
                        frame_line = true;
                        line = true;
                        if let Some(v) = px("w") {
                            shape.weight = match v {
                                0 => 1,
                                5 => 4,
                                n => n.min(6),
                            };
                        }
                    }
                    b"prstGeom" => {
                        if let Some(prst) = attr(&e, "prst") {
                            shape.kind = match prst.as_str() {
                                "rect" => "rectangle",
                                "diamond" => "rhombus",
                                "pentagon" => "polygon5",
                                "hexagon" => "polygon6",
                                "heptagon" => "polygon7",
                                "octagon" => "polygon8",
                                "decagon" => "polygon10",
                                "dodecagon" => "polygon12",
                                other => other,
                            }
                            .into();
                        }
                    }
                    b"prstDash" if line => {
                        shape.dashed = attr(&e, "val").is_some_and(|v| v != "solid")
                    }
                    b"srgbClr" if line => shape.stroke = rgb(),
                    b"srgbClr" => shape.fill = rgb(),
                    b"noFill" if !line => shape.transparent = true,
                    b"alpha" if !line && num("val") == Some(0) => shape.transparent = true,
                    b"color" => shape.ink = rgb(),
                    b"tab" if attr(&e, "pos").is_none() => tab += 1,
                    b"t" => text = true,
                    b"wsp" | b"drawing" => {
                        return Err(DocxError::UnsupportedBlock("nested drawing"))
                    }
                    _ => {}
                }
            }
            t @ (Event::Text(_) | Event::GeneralRef(_))
                if text && (shape.kind != "flow" || tab == 2) =>
            {
                shape.label.push_str(&oo_xml::text(&t)?)
            }
            Event::CData(c) if text && (shape.kind != "flow" || tab == 2) => {
                shape.label.push_str(&String::from_utf8_lossy(c.as_ref()))
            }
            Event::End(e) => match end_local_name(&e).as_slice() {
                b"xfrm" => xfrm = false,
                b"txbxContent" => in_textbox = false,
                b"ln" => line = false,
                b"t" => text = false,
                b"wsp" => break,
                _ => {}
            },
            Event::Eof => return Err(DocxError::UnexpectedEof("wps:wsp")),
            _ => {}
        }
    }
    if shape.text_box {
        shape.kind = "rectangle".into();
        // Writer omits both frame properties for borderless WordArt. The
        // w14:textFill below the run is glyph ink and must not paint a frame.
        if shape.warp.is_some() {
            shape.transparent |= !frame_fill;
            shape.no_stroke |= !frame_line;
        }
    }
    if shape.member.as_ref().is_some_and(|m| m.connector) {
        return Ok(shape);
    }
    if shape.width == 0 || shape.height == 0 || !presets().iter().any(|p| p.id == shape.kind) {
        return Err(DocxError::UnsupportedBlock("unrecognized Word shape"));
    }
    if quarter != 0 {
        std::mem::swap(&mut shape.width, &mut shape.height);
        std::mem::swap(&mut shape.flip_x, &mut shape.flip_y);
        shape.angle = (shape.angle + quarter) % 360;
    }
    Ok(shape)
}

fn picture_offset(
    anchor: &serde_json::Value,
    square: bool,
    side: Option<&str>,
) -> oo_schema::ImagePlacement {
    use oo_schema::ImageWrapSide::{Left, Right};
    let wrap_side = if square
        && anchor["relativeH"] == "column"
        && anchor["relativeV"] == "paragraph"
        && anchor["behind"] != true
        && (anchor["alignH"].is_null()
            || matches!(anchor["alignH"].as_str(), Some("left" | "right")))
    {
        match side {
            Some("right") => Some(Right),
            Some("left") => Some(Left),
            // For bothSides, an explicit column offset positions the picture
            // from the left. Reserve that inset as well as the image width.
            _ if anchor["x"].as_i64().is_some_and(|x| x >= 0) => Some(Left),
            _ => None,
        }
    } else {
        None
    };
    // Page/margin coordinates and alignment rules are not paragraph offsets.
    let offset = |axis: &str, relative: &str, alignment: &str, base: &str| {
        if anchor[relative] != base || !anchor[alignment].is_null() {
            return 0.;
        }
        anchor[axis]
            .as_f64()
            .filter(|v| (0.0..=8192.0).contains(v))
            .unwrap_or_default() as f32
    };
    oo_schema::ImagePlacement {
        wrap_side,
        offset_x: if wrap_side == Some(Right) {
            0.
        } else {
            offset("x", "relativeH", "alignH", "column")
        },
        offset_y: offset("y", "relativeV", "alignV", "paragraph"),
    }
}

pub(crate) fn read_drawing(reader: &mut Reader<&[u8]>) -> Result<Drawing, DocxError> {
    let mut name = String::new();
    let mut hyperlink = None;
    let mut drawing = None;
    let mut alt = String::new();
    let mut width = None;
    let mut height = None;
    let mut anchor = serde_json::json!({});
    let mut positioned = false;
    let mut no_wrap = false;
    let mut axis = None;
    let mut side = None;
    let mut square = false;
    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"hlinkClick" => {
                hyperlink = attr(&e, "id")
            }
            Event::Start(e) if local_name(&e) == b"anchor" => {
                positioned = true;
                anchor["behind"] =
                    matches!(attr(&e, "behindDoc").as_deref(), Some("1" | "true" | "on")).into();
                anchor["order"] = attr(&e, "relativeHeight")
                    .and_then(|v| v.parse::<u32>().ok())
                    .unwrap_or_default()
                    .into();
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"wrapNone" => no_wrap = true,
            Event::Start(e) if matches!(local_name(&e).as_slice(), b"positionH" | b"positionV") => {
                let h = local_name(&e) == b"positionH";
                axis = Some(h);
                anchor[if h { "relativeH" } else { "relativeV" }] =
                    attr(&e, "relativeFrom").unwrap_or_default().into();
            }
            Event::End(e)
                if matches!(end_local_name(&e).as_slice(), b"positionH" | b"positionV") =>
            {
                axis = None
            }
            Event::Start(e) if axis.is_some() && local_name(&e) == b"posOffset" => {
                let text = reader
                    .read_text(e.name())?
                    .decode()
                    .map_err(quick_xml::Error::from)?;
                if let Ok(emu) = text.trim().parse::<i64>() {
                    anchor[if axis == Some(true) { "x" } else { "y" }] =
                        ((emu as f64 / EMU as f64).round() as i32).into();
                }
            }
            Event::Start(e) if axis.is_some() && local_name(&e) == b"align" => {
                let text = reader
                    .read_text(e.name())?
                    .decode()
                    .map_err(quick_xml::Error::from)?;
                anchor[if axis == Some(true) {
                    "alignH"
                } else {
                    "alignV"
                }] = text.trim().into();
                if axis != Some(true) {
                    continue;
                }
                side = match text.trim() {
                    "left" => Some("left"),
                    "right" => Some("right"),
                    _ => None,
                };
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"wrapSquare" => {
                square = true;
                // wrapText names the text side, opposite the drawing.
                side = side.or(match attr(&e, "wrapText").as_deref() {
                    Some("right") => Some("left"),
                    Some("left") => Some("right"),
                    _ => None,
                });
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"docPr" => {
                alt = attr(&e, "descr").unwrap_or_default();
                name = attr(&e, "name").unwrap_or_default()
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"extent" => {
                let pixels = |key| {
                    crate::xml::attr_f32(&e, key)
                        .map(|v| v / EMU as f32)
                        .filter(|v| (1.0..=8192.0).contains(v))
                };
                width = pixels("cx");
                height = pixels("cy");
            }
            Event::Start(e) if local_name(&e) == b"wgp" => {
                drawing = Some(Drawing::Group(group::read(reader, &name)?));
            }
            Event::Start(e) if local_name(&e) == b"wsp" => {
                let mut shape = read_shape(reader, &name)?;
                shape.hyperlink = hyperlink.take();
                if square {
                    shape.wrap_side = side;
                } else if positioned && no_wrap {
                    shape.floating = Floating::from_raw(&serde_json::json!({"floating":anchor}));
                }
                drawing = Some(Drawing::Shape(Box::new(shape)))
            }
            Event::Start(e) if local_name(&e) == b"blip" => {
                drawing = attr(&e, "embed").map(|relation| Drawing::Image {
                    relation,
                    alt: alt.clone(),
                    width,
                    height,
                    placement: positioned
                        .then(|| picture_offset(&anchor, square && !no_wrap, side)),
                });
                skip_subtree(reader, &e)?;
            }
            Event::Empty(e) if local_name(&e) == b"blip" => {
                drawing = attr(&e, "embed").map(|relation| Drawing::Image {
                    relation,
                    alt: alt.clone(),
                    width,
                    height,
                    placement: positioned
                        .then(|| picture_offset(&anchor, square && !no_wrap, side)),
                })
            }
            Event::End(e) if end_local_name(&e) == b"drawing" => {
                return drawing
                    .ok_or_else(|| DocxError::InvalidRelationship("drawing 缺少图片关系".into()))
            }
            Event::Eof => return Err(DocxError::UnexpectedEof("w:drawing")),
            _ => {}
        }
    }
}

// LibreOffice and Word can wrap a drawing in mc:Choice and append a VML
// fallback. Consume one supported branch only, without duplicating the label.
pub(crate) fn read_alternate(
    reader: &mut Reader<&[u8]>,
    drawings: &mut Vec<Drawing>,
) -> Result<(), DocxError> {
    let mut selected = false;
    let mut fallback = false;
    loop {
        match reader.read_event()? {
            Event::Start(e)
                if local_name(&e) == b"Choice"
                    && !selected
                    && matches!(
                        attr(&e, "Requires").as_deref(),
                        Some("wps" | "wpg" | "wps wpg" | "wpg wps")
                    ) =>
            {
                selected = true;
            }
            Event::Start(e) if !selected && local_name(&e) == b"Fallback" => fallback = true,
            Event::Start(e) if fallback && local_name(&e) == b"pict" => read_vml(reader, drawings)?,
            Event::Start(e) if selected && local_name(&e) == b"drawing" => {
                drawings.push(read_drawing(reader)?)
            }
            Event::Start(e) => skip_subtree(reader, &e)?,
            Event::End(e) if end_local_name(&e) == b"AlternateContent" => return Ok(()),
            Event::Eof => return Err(DocxError::UnexpectedEof("mc:AlternateContent")),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{document::parse_document, styles::StyleSheet};
    use std::collections::HashMap;

    #[test]
    fn writer_art_without_frame_properties_keeps_only_the_text_ink() {
        let xml = r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:ext cx="3467100" cy="1104900"/></a:xfrm></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:color w:val="214FC2"/>
            <w14:textFill><w14:solidFill><w14:srgbClr w14:val="214FC2"/></w14:solidFill></w14:textFill>
            </w:rPr><w:t>春日创意市集</w:t></w:r></w:p></w:txbxContent></wps:txbx>
            <wps:bodyPr><a:prstTxWarp prst="textArchUpPour"/></wps:bodyPr></wps:wsp>"#;
        let mut reader = Reader::from_str(xml);
        assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
        let shape = read_shape(&mut reader, "art").unwrap();
        assert_eq!(shape.ink.as_deref(), Some("214FC2"));
        assert_eq!(shape.label, "春日创意市集");
        assert!(shape.transparent && shape.no_stroke && shape.fill.is_none());
        assert_eq!(shape.warp, Some("textArchUpPour"));
    }

    #[test]
    fn only_column_and_paragraph_offsets_apply_to_body_pictures() {
        let xml = r#"<w:document><w:body><w:p><w:pPr><w:ind w:left="720"/></w:pPr>
            <w:r><w:drawing><wp:anchor>
            <wp:positionH relativeFrom="column"><wp:posOffset>304800</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>152400</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/><wp:wrapSquare wrapText="right"/>
            <wp:docPr id="1" descr="甲 &amp; 乙"/><a:graphic><a:blip r:embed="rId1"/></a:graphic>
            </wp:anchor></w:drawing></w:r></w:p></w:body></w:document>"#;
        for (input, x, y) in [
            (xml.to_owned(), 32., 16.),
            (
                xml.replace("column", "page").replace("paragraph", "margin"),
                0.,
                0.,
            ),
        ] {
            let (doc, _) = parse_document(
                &input,
                &StyleSheet::default(),
                "picture",
                &HashMap::from([("rId1".to_owned(), "asset".to_owned())]),
            )
            .unwrap();
            assert_eq!(doc.root.len(), 2);
            assert_eq!(doc.blocks[1].kind, DocumentBlockKind::Paragraph);
            let BlockData::Image(image) = &doc.blocks[0].data else {
                panic!()
            };
            assert_eq!(image.alt, "甲 & 乙");
            assert_eq!(image.size.width, Some(96.));
            assert_eq!(image.placement.offset_x, x);
            assert_eq!(image.placement.offset_y, y);
            assert_eq!(
                image.placement.wrap_side,
                (x > 0.).then_some(oo_schema::ImageWrapSide::Left)
            );
        }
    }

    #[test]
    fn foreign_anchor_keeps_carrier_text_and_signed_position() {
        let xml = r#"<w:document><w:body><w:p><w:pPr><w:ind w:left="720"/></w:pPr>
            <w:r><w:t>之前</w:t></w:r><w:r><w:drawing>
            <wp:anchor relativeHeight="63" behindDoc="true" allowOverlap="1">
            <wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>-114300</wp:posOffset></wp:positionV>
            <wp:extent cx="1905000" cy="952500"/><wp:wrapNone/><wp:docPr id="2" name="Text Box 2"/>
            <a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/>
            <wps:spPr><a:xfrm><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>边注</w:t></w:r></w:p></w:txbxContent></wps:txbx>
            <wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor>
            </w:drawing></w:r><w:r><w:t>之后</w:t></w:r></w:p></w:body></w:document>"#;
        let (doc, _) =
            parse_document(xml, &StyleSheet::default(), "foreign", &HashMap::new()).unwrap();
        assert_eq!(doc.root.len(), 2);
        let BlockData::Extension(shape) = &doc.blocks[0].data else {
            panic!("expected anchor before text")
        };
        assert_eq!(doc.root[0], doc.blocks[0].id);
        assert_eq!(shape.raw["width"], 200);
        assert_eq!(shape.raw["label"], "边注");
        assert_eq!(
            shape.raw["floating"],
            serde_json::json!({"x":0,"y":-12,"order":63,"behind":true,"relativeH":"margin","relativeV":"paragraph","alignH":"right"})
        );
        assert!(doc.plain_text().contains("之前之后"));
    }

    #[test]
    fn edited_word_drawing_is_read_once_without_vml_fallback() {
        let raw = serde_json::json!({"shapeKind":"heart","angle":90,"flipX":true,"width":218,"height":170,"label":"原文"});
        let mut xml = String::new();
        append(&mut xml, Shape::from_raw(&raw), 1);
        let wrapped=xml.replace("<w:drawing>",r#"<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>"#)
            .replace("</w:drawing>",r#"</w:drawing></mc:Choice><mc:Fallback><w:pict><w:t>重复文字</w:t></w:pict></mc:Fallback></mc:AlternateContent>"#)
            .replace("原文","已修改 &amp; 另存").replace("eff6ff","ff8800");
        let xml = format!(
            r#"<w:document><w:body><w:p><w:pPr><w:jc w:val="right"/></w:pPr>{wrapped}</w:p></w:body></w:document>"#
        );
        let (document, _) =
            parse_document(&xml, &StyleSheet::default(), "doc", &HashMap::new()).unwrap();
        assert_eq!(document.blocks.len(), 1);
        let BlockData::Extension(shape) = &document.blocks[0].data else {
            panic!("missing Word shape")
        };
        assert_eq!(shape.raw["label"], "已修改 & 另存");
        assert_eq!(shape.raw["fill"], "#ff8800");
        assert_eq!(shape.raw["align"], "right");
        assert_eq!(shape.raw["angle"], 90);
        assert_eq!(shape.raw["flipX"], true);
        assert_eq!(shape.raw["width"], 218);
    }
}
