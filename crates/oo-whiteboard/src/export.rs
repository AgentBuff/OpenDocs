//! Whiteboard 矢量导出（SVG / HTML / JSON）。
//!
//! 导出直接消费规范 `WhiteboardModel`，不依赖浏览器 DOM 或 Canvas，保证服务端导出与
//! 前端画布语义一致。

use std::collections::HashMap;
use std::fmt::Write as _;

use super::{anchor_point, ConnectorAnchor, WorldPoint};
use oo_schema::{DiagramFrame, DiagramGrid, SceneElement, WhiteboardModel};
#[cfg(feature = "pdf-export")]
mod pdf;
#[cfg(feature = "pdf-export")]
pub use pdf::export_pdf;

fn shape_path(kind: &str) -> Option<&'static str> {
    type Library = Vec<(String, String, String, String)>;
    static PATHS: std::sync::OnceLock<Library> = std::sync::OnceLock::new();
    PATHS
        .get_or_init(|| {
            serde_json::from_str(include_str!("../../../shared/diagram-shapes.json"))
                .expect("built-in diagram library")
        })
        .iter()
        .find(|s| s.0 == kind)
        .map(|s| s.3.as_str())
}

fn is_page(el: &SceneElement) -> bool {
    matches!(el.diagram_frame(), Ok(Some(DiagramFrame::Page { .. })))
}

pub fn export_page_svg(
    model: &WhiteboardModel,
    title: &str,
    images: &HashMap<String, String>,
    page_id: &str,
) -> Option<String> {
    let page = model
        .elements
        .iter()
        .find(|el| el.id == page_id && is_page(el))?;
    Some(render_svg(model, title, images, Some(page)))
}
use serde_json::Value;

pub fn export_json(model: &WhiteboardModel) -> Result<Vec<u8>, serde_json::Error> {
    serde_json::to_vec_pretty(model)
}

pub fn export_svg(model: &WhiteboardModel, title: &str) -> String {
    export_svg_with_images(model, title, &HashMap::new())
}

/// Only resolved asset bytes supplied by the caller can become image URLs.
/// Element attributes may reference an id, never a remote source.
pub fn export_svg_with_images(
    model: &WhiteboardModel,
    title: &str,
    images: &HashMap<String, String>,
) -> String {
    render_svg(model, title, images, None)
}

fn render_svg(
    model: &WhiteboardModel,
    title: &str,
    images: &HashMap<String, String>,
    page: Option<&SceneElement>,
) -> String {
    let (min_x, min_y, width, height) = page
        .map(|p| {
            let t = &p.transform;
            (t.x, t.y, t.width, t.height)
        })
        .unwrap_or_else(|| scene_bounds(&model.elements));
    let visible = |el: &SceneElement| {
        if page.is_none() || el.type_id == "whiteboard.connector" {
            return true;
        }
        if is_page(el) {
            return page.is_some_and(|p| p.id == el.id);
        }
        let t = &el.transform;
        let (x, y) = (t.x + t.width / 2., t.y + t.height / 2.);
        let angle = t.rotation.to_radians();
        let (s, c) = (angle.sin().abs(), angle.cos().abs());
        let (rx, ry) = (
            (t.width * c + t.height * s) / 2.,
            (t.width * s + t.height * c) / 2.,
        );
        x + rx > min_x && x - rx < min_x + width && y + ry > min_y && y - ry < min_y + height
    };
    let by_id: HashMap<&str, &SceneElement> = model
        .elements
        .iter()
        .map(|el| (el.id.as_str(), el))
        .collect();

    let mut out = String::with_capacity(4096);
    let _ = writeln!(
        out,
        r#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="{min_x:.1} {min_y:.1} {width:.1} {height:.1}" width="{width:.0}" height="{height:.0}" role="img" aria-label="{}">"#,
        escape_xml(if title.trim().is_empty() {
            "白板"
        } else {
            title
        })
    );
    let _ = writeln!(
        out,
        r##"  <defs>
    <filter id="wb-shadow" x="-12%" y="-12%" width="128%" height="132%">
      <feDropShadow dx="0" dy="6" stdDeviation="8" flood-color="#0f172a" flood-opacity="0.10" />
    </filter>
    <marker id="wb-arrow-end" viewBox="0 0 10 10" refX="8.5" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">
      <path d="M 0 1.2 L 9 5 L 0 8.8 z" fill="context-stroke" />
    </marker>
    <marker id="wb-arrow-start" viewBox="0 0 10 10" refX="1.5" refY="5" markerWidth="7" markerHeight="7" orient="auto">
      <path d="M 10 1.2 L 1 5 L 10 8.8 z" fill="context-stroke" />
    </marker>
  </defs>"##
    );
    let _ = writeln!(
        out,
        r##"  <rect x="{min_x:.1}" y="{min_y:.1}" width="{width:.1}" height="{height:.1}" fill="#ffffff" />"##
    );

    // Paper is always beneath the other frames, regardless of insertion order.
    for (index, el) in model
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| visible(e) && is_page(e))
    {
        render_diagram(&mut out, el, index, page.is_some());
    }
    for el in model
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| visible(e) && e.type_id == "whiteboard.frame" && !is_page(e))
    {
        let (index, el) = el;
        if el.attrs.contains_key("diagram") {
            render_diagram(&mut out, el, index, false);
        } else {
            render_frame(&mut out, el);
        }
    }
    let mut branches = std::collections::HashSet::new();
    for parent in model
        .elements
        .iter()
        .filter(|el| visible(el) && el.type_id == "whiteboard.topic")
    {
        for id in &parent.children {
            if let Some(child) = by_id.get(id.as_str()) {
                branches.insert(id.as_str());
                let a = &parent.transform;
                let b = &child.transform;
                let (x1, x2) = if a.x + a.width <= b.x {
                    (a.x + a.width, b.x)
                } else if b.x + b.width <= a.x {
                    (a.x, b.x + b.width)
                } else {
                    (a.x + a.width / 2., b.x + b.width / 2.)
                };
                let y1 = a.y + a.height / 2.;
                let y2 = b.y + b.height / 2.;
                let mid = (x1 + x2) / 2.;
                let _ = writeln!(
                    out,
                    r##"  <path class="wb-topic-edge" d="M{x1:.1} {y1:.1} C{mid:.1} {y1:.1} {mid:.1} {y2:.1} {x2:.1} {y2:.1}" stroke="#8199ed" stroke-width="2" fill="none"/>"##
                );
            }
        }
    }
    for (out_index, el) in model
        .elements
        .iter()
        .filter(|e| visible(e) && e.type_id != "whiteboard.frame")
        .enumerate()
    {
        match el.type_id.as_str() {
            "whiteboard.topic" => {
                render_topic(&mut out, el, out_index, !branches.contains(el.id.as_str()))
            }
            "whiteboard.shape" => render_shape(&mut out, el),
            "whiteboard.sticky" => render_sticky(&mut out, el),
            "whiteboard.text" => render_text(&mut out, el),
            "whiteboard.connector" => render_connector(&mut out, el, &by_id, page),
            "whiteboard.path" => render_path(&mut out, el),
            "whiteboard.sticker" => render_sticker(&mut out, el),
            "whiteboard.comment" => render_comment(&mut out, el),
            "whiteboard.table" => render_table(&mut out, el),
            "whiteboard.link" | "whiteboard.artifact" | "whiteboard.attachment" => {
                render_card(&mut out, el, out_index)
            }
            "whiteboard.image" => render_image(&mut out, el, images, out_index),
            _ => render_generic(&mut out, el),
        }
    }

    out.push_str("</svg>\n");
    out
}

pub fn export_html(model: &WhiteboardModel, title: &str) -> String {
    export_html_with_images(model, title, &HashMap::new())
}

pub fn export_html_with_images(
    model: &WhiteboardModel,
    title: &str,
    images: &HashMap<String, String>,
) -> String {
    let safe_title = escape_xml(if title.trim().is_empty() {
        "未命名白板"
    } else {
        title
    });
    let svg = export_svg_with_images(model, title, images);
    format!(
        r##"<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{safe_title}</title>
<style>
  html, body {{ margin: 0; padding: 0; background: #f5f7fb; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Noto Sans SC", sans-serif; color: #1d2129; }}
  .wb-export-head {{ padding: 14px 24px; background: #ffffff; border-bottom: 1px solid #e5e6eb; display: flex; align-items: center; justify-content: space-between; }}
  .wb-export-head h1 {{ margin: 0; font-size: 16px; font-weight: 600; }}
  .wb-export-head span {{ font-size: 12px; color: #86909c; }}
  .wb-export-body {{ padding: 24px; display: flex; justify-content: center; }}
  .wb-export-body svg {{ max-width: 100%; height: auto; background: #ffffff; border-radius: 12px; box-shadow: 0 8px 28px rgba(15, 23, 42, 0.08); }}
  @media print {{ .wb-export-head {{ display: none; }} .wb-export-body {{ padding: 0; }} .wb-export-body svg {{ box-shadow: none; }} }}
</style>
</head>
<body>
  <header class="wb-export-head"><h1>{safe_title}</h1><span>共 {} 个画布对象</span></header>
  <main class="wb-export-body">{svg}</main>
</body>
</html>
"##,
        model.elements.len()
    )
}

fn scene_bounds(elements: &[SceneElement]) -> (f32, f32, f32, f32) {
    if elements.is_empty() {
        return (0.0, 0.0, 1200.0, 760.0);
    }
    let mut min_x = f32::INFINITY;
    let mut min_y = f32::INFINITY;
    let mut max_x = f32::NEG_INFINITY;
    let mut max_y = f32::NEG_INFINITY;
    for el in elements {
        let x0 = el.transform.x;
        let y0 = el.transform.y;
        let x1 = x0 + el.transform.width.max(24.0);
        let y1 = y0 + el.transform.height.max(24.0);
        min_x = min_x.min(x0);
        min_y = min_y.min(y0);
        max_x = max_x.max(x1);
        max_y = max_y.max(y1);
        if el.type_id == "whiteboard.connector" {
            for (kx, ky) in [("x1", "y1"), ("x2", "y2")] {
                if let (Some(px), Some(py)) = (attr_f32(el, kx), attr_f32(el, ky)) {
                    min_x = min_x.min(px);
                    min_y = min_y.min(py);
                    max_x = max_x.max(px);
                    max_y = max_y.max(py);
                }
            }
        }
    }
    if !min_x.is_finite() {
        return (0.0, 0.0, 1200.0, 760.0);
    }
    let pad = 64.0;
    let x = min_x - pad;
    let y = min_y - pad;
    let w = (max_x - min_x + pad * 2.0).max(400.0);
    let h = (max_y - min_y + pad * 2.0).max(300.0);
    (x, y, w, h)
}

fn attr_str<'a>(el: &'a SceneElement, key: &str, default: &'a str) -> &'a str {
    el.attrs.get(key).and_then(Value::as_str).unwrap_or(default)
}

fn attr_f32(el: &SceneElement, key: &str) -> Option<f32> {
    el.attrs
        .get(key)
        .and_then(Value::as_f64)
        .map(|v| v as f32)
        .filter(|v| v.is_finite())
}

fn attr_bool(el: &SceneElement, key: &str) -> bool {
    el.attrs.get(key).and_then(Value::as_bool).unwrap_or(false)
}

fn group_open(out: &mut String, el: &SceneElement) {
    let rot = el.transform.rotation;
    let opacity = attr_f32(el, "opacity").unwrap_or(1.0).clamp(0.05, 1.0);
    if rot.abs() > 0.01 {
        let cx = el.transform.x + el.transform.width / 2.0;
        let cy = el.transform.y + el.transform.height / 2.0;
        let _ = writeln!(
            out,
            r#"  <g transform="rotate({rot:.1} {cx:.1} {cy:.1})" opacity="{opacity:.2}">"#
        );
    } else if (opacity - 1.0).abs() > 0.01 {
        let _ = writeln!(out, r#"  <g opacity="{opacity:.2}">"#);
    } else {
        out.push_str("  <g>\n");
    }
}

fn render_frame(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    // Match the editor's border-box. SVG strokes straddle their path,
    // so inset the rectangle to keep all four edges inside the PNG crop.
    let stroke_width = attr_f32(el, "strokeWidth").unwrap_or(1.5).clamp(1.0, 8.0);
    let inset = stroke_width / 2.0;
    let left = x + inset;
    let top = y + inset;
    let w = el.transform.width.max(24.0) - stroke_width;
    let h = el.transform.height.max(24.0) - stroke_width;
    let radius = 12.0 - inset;
    let fill = attr_str(el, "fill", "#ffffff");
    let stroke = attr_str(el, "stroke", "#d0d7e6");
    let title = attr_str(el, "title", "分区");
    group_open(out, el);
    let _ = writeln!(
        out,
        r##"    <text x="{x:.1}" y="{:.1}" font-size="14" font-weight="600" fill="#4e5969">{}</text>"##,
        y - 10.0,
        escape_xml(title)
    );
    let _ = writeln!(
        out,
        r#"    <rect x="{left:.2}" y="{top:.2}" width="{w:.2}" height="{h:.2}" rx="{radius:.2}" fill="{}" stroke="{}" stroke-width="{stroke_width:.1}" />"#,
        escape_xml(fill),
        escape_xml(stroke)
    );
    out.push_str("  </g>\n");
}

fn render_sticky(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(80.0);
    let h = el.transform.height.max(80.0);
    let fill = attr_str(el, "fill", "#fff3a8");
    let color = attr_str(el, "color", "#1d2129");
    let text = attr_str(el, "text", "");
    let font_size = attr_f32(el, "fontSize").unwrap_or(16.0);
    group_open(out, el);
    let _ = writeln!(
        out,
        r#"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="10" fill="{}" filter="url(#wb-shadow)" />"#,
        escape_xml(fill)
    );
    render_multiline_text(
        out,
        text,
        x + 16.0,
        y + 24.0 + font_size * 0.6,
        w - 32.0,
        font_size,
        color,
        attr_bool(el, "bold"),
        "start",
    );
    let author = attr_str(el, "author", "");
    if attr_bool(el, "showAuthor") && !author.is_empty() {
        let max = ((w - 28.0) / 12.0).floor() as usize;
        let label = author.chars().take(max).collect::<String>();
        let _ = writeln!(
            out,
            r##"    <text x="{}" y="{}" font-size="12" fill="#475569">{}</text>"##,
            x + 14.0,
            y + h - 12.0,
            escape_xml(&label)
        );
    }
    out.push_str("  </g>\n");
}

fn render_shape(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(20.0);
    let h = el.transform.height.max(4.0);
    let shape = attr_str(el, "shape", "rectangle");
    let fill = attr_str(el, "fill", "#e8f0ff");
    let stroke = attr_str(el, "stroke", "#2458d3");
    let stroke_w = attr_f32(el, "strokeWidth").unwrap_or(2.0);
    let dash = match attr_str(el, "strokeStyle", "solid") {
        "dashed" => r#" stroke-dasharray="8 5""#,
        "dotted" => r#" stroke-dasharray="2.5 4.5""#,
        _ => "",
    };
    group_open(out, el);
    match shape {
        "ellipse" => {
            let _ = writeln!(
                out,
                r#"    <ellipse cx="{:.1}" cy="{:.1}" rx="{:.1}" ry="{:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                x + w / 2.0,
                y + h / 2.0,
                w / 2.0,
                h / 2.0,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "diamond" => {
            let _ = writeln!(
                out,
                r#"    <polygon points="{:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                x + w / 2.0,
                y,
                x + w,
                y + h / 2.0,
                x + w / 2.0,
                y + h,
                x,
                y + h / 2.0,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "triangle" => {
            let _ = writeln!(
                out,
                r#"    <polygon points="{:.1},{:.1} {:.1},{:.1} {:.1},{:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                x + w / 2.0,
                y,
                x + w,
                y + h,
                x,
                y + h,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "parallelogram" => {
            let skew = w * 0.18;
            let _ = writeln!(
                out,
                r#"    <polygon points="{:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                x + skew,
                y,
                x + w,
                y,
                x + w - skew,
                y + h,
                x,
                y + h,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "hexagon" => {
            let dx = w * 0.22;
            let _ = writeln!(
                out,
                r#"    <polygon points="{:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                x + dx,
                y,
                x + w - dx,
                y,
                x + w,
                y + h / 2.0,
                x + w - dx,
                y + h,
                x + dx,
                y + h,
                x,
                y + h / 2.0,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "star" => {
            let cx = x + w / 2.0;
            let cy = y + h / 2.0;
            let mut pts = String::new();
            for i in 0..10 {
                let angle = -std::f32::consts::FRAC_PI_2 + i as f32 * std::f32::consts::PI / 5.0;
                let ratio = if i % 2 == 0 { 0.5 } else { 0.22 };
                let px = cx + w * ratio * angle.cos();
                let py = cy + h * ratio * angle.sin();
                if i > 0 {
                    pts.push(' ');
                }
                let _ = write!(pts, "{px:.1},{py:.1}");
            }
            let _ = writeln!(
                out,
                r#"    <polygon points="{pts}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "arrowRight" => {
            let _ = writeln!(
                out,
                r#"    <polygon points="{:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1} {:.1},{:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                x,
                y + h * 0.28,
                x + w * 0.65,
                y + h * 0.28,
                x + w * 0.65,
                y,
                x + w,
                y + h * 0.5,
                x + w * 0.65,
                y + h,
                x + w * 0.65,
                y + h * 0.72,
                x,
                y + h * 0.72,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "line" => {
            let _ = writeln!(
                out,
                r#"    <line x1="{x:.1}" y1="{:.1}" x2="{:.1}" y2="{:.1}" stroke="{}" stroke-width="{:.1}" stroke-linecap="round"{dash} />"#,
                y + h / 2.0,
                x + w,
                y + h / 2.0,
                escape_xml(stroke),
                stroke_w.max(2.5)
            );
        }
        kind if shape_path(kind).is_some() => {
            let path = shape_path(kind).unwrap();
            let (sx, sy) = (w / 100., h / 100.);
            let sw = stroke_w / (sx * sy).sqrt();
            let _ = writeln!(
                out,
                r#"    <path d="{path}" transform="translate({x} {y}) scale({sx} {sy})" fill="{}" stroke="{}" stroke-linejoin="round" stroke-width="{sw}"{dash}/>"#,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        "roundedRect" | "callout" | "cylinder" | "cloud" => {
            let rx = if shape == "cloud" { 24.0 } else { 14.0 };
            let _ = writeln!(
                out,
                r#"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="{rx:.1}" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
        _ => {
            let _ = writeln!(
                out,
                r#"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="6" fill="{}" stroke="{}" stroke-width="{stroke_w:.1}"{dash} />"#,
                escape_xml(fill),
                escape_xml(stroke)
            );
        }
    }
    let text = attr_str(el, "text", "");
    if !text.is_empty() {
        let color = attr_str(el, "color", "#1d2129");
        let font_size = attr_f32(el, "fontSize").unwrap_or(15.0);
        let inset = attr_f32(el, "textInset")
            .unwrap_or(10.)
            .min(w / 2.)
            .min(h / 2.);
        let (tx, anchor) = match attr_str(el, "align", "center") {
            "left" => (x + inset, "start"),
            "right" => (x + w - inset, "end"),
            _ => (x + w / 2., "middle"),
        };
        let ty = match attr_str(el, "verticalAlign", "center") {
            "top" => y + inset + font_size,
            "bottom" => y + h - inset - font_size * 0.2,
            _ => y + h / 2. + font_size * 0.35,
        };
        render_multiline_text(
            out,
            text,
            tx,
            ty,
            w - inset * 2.,
            font_size,
            color,
            attr_bool(el, "bold"),
            anchor,
        );
    }
    out.push_str("  </g>\n");
}

fn render_text(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(40.0);
    let text = attr_str(el, "text", "");
    let color = attr_str(el, "color", "#1d2129");
    let font_size = attr_f32(el, "fontSize").unwrap_or(18.0);
    let align = match attr_str(el, "align", "left") {
        "center" => "middle",
        "right" => "end",
        _ => "start",
    };
    let anchor_x = match align {
        "middle" => x + w / 2.0,
        "end" => x + w - 8.0,
        _ => x + 8.0,
    };
    group_open(out, el);
    if let Some(bg) = el
        .attrs
        .get("highlight")
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty() && *s != "transparent")
    {
        let _ = writeln!(
            out,
            r#"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{:.1}" rx="6" fill="{}" />"#,
            el.transform.height.max(32.0),
            escape_xml(bg)
        );
    }
    render_multiline_text(
        out,
        text,
        anchor_x,
        y + font_size + 6.0,
        w - 16.0,
        font_size,
        color,
        attr_bool(el, "bold"),
        align,
    );
    out.push_str("  </g>\n");
}

fn render_connector(
    out: &mut String,
    el: &SceneElement,
    by_id: &HashMap<&str, &SceneElement>,
    page: Option<&SceneElement>,
) {
    // Choose the facing edges using the original centers, before snapping either end.
    // A missing object leaves that end at its stored world coordinates.
    let linked = |key: &str| {
        el.attrs
            .get(key)?
            .as_str()
            .and_then(|id| by_id.get(id).copied())
    };
    let source = linked("fromElementId");
    let target = linked("toElementId");
    let start = source.map_or_else(
        || WorldPoint {
            x: attr_f32(el, "x1").unwrap_or(el.transform.x),
            y: attr_f32(el, "y1").unwrap_or(el.transform.y),
        },
        |item| anchor_point(&item.transform, ConnectorAnchor::Center),
    );
    let end = target.map_or_else(
        || WorldPoint {
            x: attr_f32(el, "x2").unwrap_or(el.transform.x + el.transform.width),
            y: attr_f32(el, "y2").unwrap_or(el.transform.y + el.transform.height),
        },
        |item| anchor_point(&item.transform, ConnectorAnchor::Center),
    );
    let (dx, dy) = (end.x - start.x, end.y - start.y);
    let (from, to) = if dx.abs() >= dy.abs() {
        if dx >= 0.0 {
            (ConnectorAnchor::Right, ConnectorAnchor::Left)
        } else {
            (ConnectorAnchor::Left, ConnectorAnchor::Right)
        }
    } else if dy >= 0.0 {
        (ConnectorAnchor::Bottom, ConnectorAnchor::Top)
    } else {
        (ConnectorAnchor::Top, ConnectorAnchor::Bottom)
    };
    let WorldPoint { x: x1, y: y1 } =
        source.map_or(start, |item| anchor_point(&item.transform, from));
    let WorldPoint { x: x2, y: y2 } = target.map_or(end, |item| anchor_point(&item.transform, to));
    let routing = attr_str(el, "routing", "curved");
    let stroke = attr_str(el, "stroke", "#4e5969");
    let stroke_w = attr_f32(el, "strokeWidth").unwrap_or(2.0);
    let dash = match attr_str(el, "strokeStyle", "solid") {
        "dashed" => r#" stroke-dasharray="8 5""#,
        "dotted" => r#" stroke-dasharray="2.5 4.5""#,
        _ => "",
    };
    let end_marker = match attr_str(el, "endArrow", "arrow") {
        "none" => "",
        _ => r#" marker-end="url(#wb-arrow-end)""#,
    };
    let start_marker = match attr_str(el, "startArrow", "none") {
        "arrow" => r#" marker-start="url(#wb-arrow-start)""#,
        _ => "",
    };
    let mid_x = (x1 + x2) / 2.0;
    let mid_y = (y1 + y2) / 2.0;
    // The stored box of a bound connector can lag behind its anchors.
    // Cull using the actual endpoints and the Bézier control hull.
    if let Some(frame) = page {
        let t = &frame.transform;
        let overshoot = if routing == "curved" {
            (40.0 - (x1 - x2).abs()).max(0.0)
        } else {
            0.0
        };
        let pad = stroke_w * 7.0;
        let intersects = x2.max(x1) + overshoot + pad >= t.x
            && x2.min(x1) - overshoot - pad <= t.x + t.width
            && y2.max(y1) + pad >= t.y
            && y2.min(y1) - pad <= t.y + t.height;
        let caption = !attr_str(el, "label", "").is_empty()
            && mid_x + 44. >= t.x
            && mid_x - 44. <= t.x + t.width
            && mid_y + 12. >= t.y
            && mid_y - 12. <= t.y + t.height;
        if !intersects && !caption {
            return;
        }
    }
    let d = match routing {
        "straight" => format!("M {x1:.1} {y1:.1} L {x2:.1} {y2:.1}"),
        "elbow" => {
            format!("M {x1:.1} {y1:.1} L {mid_x:.1} {y1:.1} L {mid_x:.1} {y2:.1} L {x2:.1} {y2:.1}")
        }
        _ => {
            let dx = ((x2 - x1).abs() * 0.45).max(40.0);
            format!(
                "M {x1:.1} {y1:.1} C {:.1} {y1:.1}, {:.1} {y2:.1}, {x2:.1} {y2:.1}",
                x1 + if x2 >= x1 { dx } else { -dx },
                x2 - if x2 >= x1 { dx } else { -dx }
            )
        }
    };
    let _ = writeln!(
        out,
        r#"  <g><path d="{d}" fill="none" stroke="{}" stroke-width="{stroke_w:.1}" stroke-linecap="round" stroke-linejoin="round"{dash}{start_marker}{end_marker} />"#,
        escape_xml(stroke)
    );
    let label = attr_str(el, "label", "");
    if !label.is_empty() {
        let _ = writeln!(
            out,
            r##"    <rect x="{:.1}" y="{:.1}" width="88" height="24" rx="6" fill="#ffffff" stroke="#e5e6eb" />
    <text x="{mid_x:.1}" y="{:.1}" font-size="12" text-anchor="middle" fill="#1d2129">{}</text>"##,
            mid_x - 44.0,
            mid_y - 12.0,
            mid_y + 4.0,
            escape_xml(label)
        );
    }
    out.push_str("  </g>\n");
}

fn render_path(out: &mut String, el: &SceneElement) {
    let Some(points) = el.attrs.get("points").and_then(Value::as_array) else {
        return;
    };
    let mut d = String::new();
    for (idx, pt) in points.iter().enumerate() {
        let (Some(px), Some(py)) = (
            pt.get("x").and_then(Value::as_f64),
            pt.get("y").and_then(Value::as_f64),
        ) else {
            continue;
        };
        let wx = el.transform.x + px as f32;
        let wy = el.transform.y + py as f32;
        if idx == 0 {
            let _ = write!(d, "M {wx:.1} {wy:.1}");
        } else {
            let _ = write!(d, " L {wx:.1} {wy:.1}");
        }
    }
    if d.is_empty() {
        return;
    }
    let stroke = attr_str(el, "stroke", "#1d2129");
    let stroke_w = attr_f32(el, "strokeWidth").unwrap_or(3.0);
    let opacity = attr_f32(el, "opacity").unwrap_or(1.0).clamp(0.1, 1.0);
    let _ = writeln!(
        out,
        r#"  <path d="{d}" fill="none" stroke="{}" stroke-width="{stroke_w:.1}" stroke-linecap="round" stroke-linejoin="round" opacity="{opacity:.2}" />"#,
        escape_xml(stroke)
    );
}

fn render_sticker(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(48.0);
    let h = el.transform.height.max(48.0);
    let emoji = attr_str(el, "emoji", "⭐");
    let size = (w.min(h) * 0.68).max(24.0);
    group_open(out, el);
    let _ = writeln!(
        out,
        r#"    <text x="{:.1}" y="{:.1}" font-size="{size:.1}" text-anchor="middle" dominant-baseline="central">{}</text>"#,
        x + w / 2.0,
        y + h / 2.0,
        escape_xml(emoji)
    );
    out.push_str("  </g>\n");
}

fn render_comment(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(200.0);
    let h = el.transform.height.max(84.0);
    let author = attr_str(el, "author", "协作者");
    let text = attr_str(el, "text", "");
    group_open(out, el);
    let _ = writeln!(
        out,
        r##"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="12" fill="#fffbeb" stroke="#f59e0b" stroke-width="1.5" filter="url(#wb-shadow)" />
    <text x="{:.1}" y="{:.1}" font-size="12" font-weight="600" fill="#b45309">{}</text>"##,
        x + 12.0,
        y + 22.0,
        escape_xml(author)
    );
    render_multiline_text(
        out,
        text,
        x + 12.0,
        y + 42.0,
        w - 24.0,
        13.0,
        "#1d2129",
        false,
        "start",
    );
    out.push_str("  </g>\n");
}

fn render_table(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(240.0);
    let h = el.transform.height.max(120.0);
    let rows = el
        .attrs
        .get("cells")
        .and_then(Value::as_array)
        .map(|arr| {
            arr.iter()
                .map(|row| {
                    row.as_array()
                        .map(|cols| {
                            cols.iter()
                                .map(|c| c.as_str().unwrap_or("").to_string())
                                .collect::<Vec<_>>()
                        })
                        .unwrap_or_default()
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default();
    let row_count = rows.len().max(1);
    let col_count = rows.iter().map(Vec::len).max().unwrap_or(1).max(1);
    let cell_w = w / col_count as f32;
    let cell_h = h / row_count as f32;
    group_open(out, el);
    let _ = writeln!(
        out,
        r##"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="8" fill="#ffffff" stroke="#d0d7e6" stroke-width="1.5" />"##
    );
    for (r, row) in rows.iter().enumerate() {
        let cy = y + r as f32 * cell_h;
        if r == 0 {
            let _ = writeln!(
                out,
                r##"    <rect x="{x:.1}" y="{cy:.1}" width="{w:.1}" height="{cell_h:.1}" fill="#f2f5fc" />"##
            );
        }
        for (c, val) in row.iter().enumerate() {
            let cx = x + c as f32 * cell_w;
            let _ = writeln!(
                out,
                r##"    <rect x="{cx:.1}" y="{cy:.1}" width="{cell_w:.1}" height="{cell_h:.1}" fill="none" stroke="#e5e6eb" stroke-width="1" />
    <text x="{:.1}" y="{:.1}" font-size="13" font-weight="{}" fill="#1d2129">{}</text>"##,
                cx + 10.0,
                cy + cell_h * 0.62,
                if r == 0 { "600" } else { "400" },
                escape_xml(val)
            );
        }
    }
    out.push_str("  </g>\n");
}

fn render_image(
    out: &mut String,
    el: &SceneElement,
    images: &HashMap<String, String>,
    index: usize,
) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(24.0);
    let h = el.transform.height.max(24.0);
    let alt = attr_str(el, "alt", "白板图片");
    group_open(out, el);
    let id = attr_str(el, "assetId", "").trim();
    if let Some(uri) = images.get(id).filter(|uri| uri.starts_with("data:image/")) {
        let radius = attr_f32(el, "borderRadius")
            .unwrap_or(10.0)
            .clamp(0.0, w.min(h) / 2.0);
        let _ = writeln!(
            out,
            r##"    <clipPath id="wb-img-{index}"><rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="{radius:.1}"/></clipPath>
    <image x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" preserveAspectRatio="xMidYMid slice" clip-path="url(#wb-img-{index})" href="{}"><title>{}</title></image>"##,
            escape_xml(uri),
            escape_xml(alt)
        );
        out.push_str("  </g>\n");
        return;
    }
    let _ = writeln!(
        out,
        r##"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="10" fill="#f2f3f5" stroke="#c9cdd4" stroke-width="1.5" />
    <text x="{:.1}" y="{:.1}" font-size="13" text-anchor="middle" fill="#4e5969">[图片] {}</text>"##,
        x + w / 2.0,
        y + h / 2.0 + 4.0,
        escape_xml(alt)
    );
    out.push_str("  </g>\n");
}

fn render_topic(out: &mut String, el: &SceneElement, index: usize, root: bool) {
    let t = &el.transform;
    let (x, y, w, h) = (t.x, t.y, t.width, t.height);
    let (fill, stroke, color) = if root {
        ("#385adb", "#385adb", "#ffffff")
    } else {
        ("#f1f5ff", "#b6c8fc", "#213a83")
    };
    let label = escape_xml(attr_str(el, "text", ""));
    group_open(out, el);
    let _ = writeln!(
        out,
        r##"    <title>{label}</title>
    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="10" stroke="{stroke}" fill="{fill}"/>
    <clipPath id="topic-{index}"><rect x="{:.1}" y="{y:.1}" width="{:.1}" height="{h:.1}"/></clipPath>
    <text x="{:.1}" y="{:.1}" text-anchor="middle" font-weight="600" font-size="15" clip-path="url(#topic-{index})" fill="{color}">{label}</text></g>"##,
        x + 6.,
        (w - 12.).max(0.),
        x + w / 2.,
        y + h / 2. + 5.
    );
}

fn render_card(out: &mut String, el: &SceneElement, index: usize) {
    let t = &el.transform;
    let (x, y, w, h) = (t.x, t.y, t.width, t.height);
    let href = (el.type_id == "whiteboard.link")
        .then(|| oo_schema::whiteboard_web_link(attr_str(el, "href", "")))
        .flatten();
    // Export is independent of the viewer. Never resolve protected target titles or embed downloads.
    let (title, detail) = match el.type_id.as_str() {
        "whiteboard.link" => (
            attr_str(el, "title", "链接"),
            href.as_ref()
                .and_then(|url| url.host_str())
                .unwrap_or("链接不可用"),
        ),
        "whiteboard.attachment" => (attr_str(el, "fileName", "附件"), "本地文件 · 在白板中下载"),
        _ => ("在线文档", "在白板中按权限打开"),
    };
    group_open(out, el);
    if let Some(url) = &href {
        let _ = writeln!(
            out,
            r#"    <a href="{}" target="_blank" rel="noopener noreferrer">"#,
            escape_xml(url.as_str())
        );
    }
    let _ = writeln!(
        out,
        r##"    <clipPath id="wb-card-{index}"><rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="10"/></clipPath>
    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="10" fill="#ffffff" stroke="#cfd8e8"/>
    <g clip-path="url(#wb-card-{index})"><title>{}</title>
    <text x="{:.1}" y="{:.1}" font-size="15" font-weight="600" fill="#22324a">{}</text>
    <text x="{:.1}" y="{:.1}" font-size="12" fill="#546a91">{}</text></g>"##,
        escape_xml(title),
        x + 16.,
        y + h / 2. - 3.,
        escape_xml(title),
        x + 16.,
        y + h / 2. + 18.,
        escape_xml(detail)
    );
    if href.is_some() {
        out.push_str("    </a>\n");
    }
    out.push_str("  </g>\n");
}

fn render_generic(out: &mut String, el: &SceneElement) {
    let x = el.transform.x;
    let y = el.transform.y;
    let w = el.transform.width.max(100.0);
    let h = el.transform.height.max(60.0);
    group_open(out, el);
    let _ = writeln!(
        out,
        r##"    <rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="8" fill="#ffffff" stroke="#d0d7e6" />
    <text x="{:.1}" y="{:.1}" font-size="12" text-anchor="middle" fill="#86909c">{}</text>"##,
        x + w / 2.0,
        y + h / 2.0 + 4.0,
        escape_xml(&el.type_id)
    );
    out.push_str("  </g>\n");
}

#[allow(clippy::too_many_arguments)]
fn render_multiline_text(
    out: &mut String,
    text: &str,
    x: f32,
    y: f32,
    _max_width: f32,
    font_size: f32,
    color: &str,
    bold: bool,
    anchor: &str,
) {
    let weight = if bold { "700" } else { "400" };
    let line_h = font_size * 1.38;
    for (idx, line) in text.lines().enumerate() {
        let ly = y + idx as f32 * line_h;
        let _ = writeln!(
            out,
            r#"    <text x="{x:.1}" y="{ly:.1}" font-size="{font_size:.1}" font-weight="{weight}" text-anchor="{anchor}" fill="{}">{}</text>"#,
            escape_xml(color),
            escape_xml(line)
        );
    }
}

fn escape_xml(input: &str) -> String {
    let mut out = String::with_capacity(input.len());
    for ch in input.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            other => out.push(other),
        }
    }
    out
}

fn render_diagram(out: &mut String, el: &SceneElement, index: usize, crop: bool) {
    let Ok(Some(diagram)) = el.diagram_frame() else {
        return;
    };
    let t = &el.transform;
    let (x, y, w, h) = (t.x, t.y, t.width, t.height);
    let fill = escape_xml(attr_str(el, "fill", "#ffffff"));
    let stroke = escape_xml(attr_str(el, "stroke", "#94a3b8"));
    let sw = attr_f32(el, "strokeWidth").unwrap_or(1.).clamp(1., 8.);
    group_open(out, el);
    if !crop {
        let _ = writeln!(
            out,
            r##"<text x="{x}" y="{}" fill="#475569" font-size="14">{}</text>"##,
            y - 9.,
            escape_xml(attr_str(el, "title", ""))
        );
    }
    let _ = writeln!(
        out,
        r#"<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="{fill}"/>"#
    );
    match diagram {
        DiagramFrame::Page { grid } => {
            let marks = match grid {
                DiagramGrid::None => "",
                DiagramGrid::Dots => r##"<circle cx="10" cy="10" r="1.15" fill="#94a3b8"/>"##,
                DiagramGrid::Squares => {
                    r##"<path d="M0 20 V0 H20" fill="none" stroke="#94a3b8" stroke-width="1"/>"##
                }
            };
            if !marks.is_empty() {
                let _ = writeln!(
                    out,
                    r##"<defs><pattern id="grid-{index}" width="20" height="20" x="{x}" y="{y}" patternUnits="userSpaceOnUse">{marks}</pattern></defs><rect width="{w}" height="{h}" x="{x}" y="{y}" fill="url(#grid-{index})" opacity=".55"/>"##
                );
            }
        }
        DiagramFrame::Pool { vertical, lanes } => {
            let count = lanes.len() as f32;
            let (lw, lh) = if vertical {
                (w / count, h)
            } else {
                (w, h / count)
            };
            for (i, label) in lanes.iter().enumerate() {
                let (left, top) = if vertical {
                    (x + i as f32 * lw, y)
                } else {
                    (x, y + i as f32 * lh)
                };
                let (hw, hh) = if vertical { (lw, 40.) } else { (40., lh) };
                let (tx, ty) = (left + hw / 2., top + hh / 2.);
                let angle = if vertical { 0 } else { -90 };
                let len = if vertical { lw } else { lh };
                let label = short_label(label, len);
                let _ = writeln!(
                    out,
                    r##"<rect x="{left}" y="{top}" width="{lw}" height="{lh}" stroke="{stroke}" stroke-width="{sw}" fill="none"/><rect x="{left}" y="{top}" width="{hw}" height="{hh}" fill="#e5efff" stroke="{stroke}" stroke-width="{sw}"/><text transform="translate({tx} {ty}) rotate({angle})" text-anchor="middle" y="5" font-size="14" font-weight="600" fill="#234170">{}</text>"##,
                    escape_xml(&label)
                );
            }
        }
    }
    if !crop {
        let _ = writeln!(
            out,
            r#"<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="none" stroke="{stroke}" stroke-width="{sw}"/>"#
        );
    }
    out.push_str("</g>\n");
}

fn short_label(value: &str, len: f32) -> String {
    let limit = ((len - 8.) / 14.) as usize;
    if value.chars().count() <= limit {
        return value.into();
    }
    value
        .chars()
        .take(limit.saturating_sub(1))
        .chain(['…'])
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{Camera, Transform};
    use serde_json::json;

    #[test]
    fn frame_border_stays_inside_custom_dimensions() {
        let mut model = WhiteboardModel::default();
        model.elements.push(SceneElement {
            id: "frame".into(),
            type_id: "whiteboard.frame".into(),
            transform: Transform {
                x: -12.,
                y: 60.,
                width: 48.,
                height: 32.,
                rotation: 0.,
            },
            attrs: json!({"title":"评审", "strokeWidth":8, "stroke":"#2458d3"})
                .as_object()
                .unwrap()
                .clone(),
            children: vec![],
        });
        for markup in [export_svg(&model, "小分区"), export_html(&model, "小分区")] {
            assert!(
                markup.contains(r#"x="-8.00" y="64.00" width="40.00" height="24.00" rx="8.00""#)
            );
            assert!(markup.contains(r##"stroke="#2458d3" stroke-width="8.0""##));
        }
        model.elements[0].attrs.remove("strokeWidth");
        let default = export_svg(&model, "小分区");
        assert!(default.contains(r#"x="-11.25" y="60.75" width="46.50" height="30.50""#));
    }

    #[test]
    fn card_export_keeps_web_links_and_omits_private_targets() {
        let mut model = WhiteboardModel::default();
        for (kind, attrs) in [
            (
                "link",
                json!({"title":"<网页>","href":"https://example.com/?a=1&b=2"}),
            ),
            (
                "attachment",
                json!({"assetId":"secret-asset","fileName":"报告&表.csv","size":6}),
            ),
            ("artifact", json!({"targetId":"secret-doc"})),
            ("link", json!({"title":"不可用","href":"javascript:bad()"})),
        ] {
            model.elements.push(SceneElement {
                id: model.elements.len().to_string(),
                type_id: format!("whiteboard.{kind}"),
                attrs: attrs.as_object().unwrap().clone(),
                ..Default::default()
            });
        }
        let html = export_html(&model, "test");
        assert!(html.contains("报告&amp;表.csv"));
        assert!(html.contains("&lt;网页&gt;"));
        assert!(html.contains("https://example.com/?a=1&amp;b=2"));
        assert_eq!(html.matches("<a href=").count(), 1);
        assert!(!html.contains("secret-") && !html.contains("javascript:"));
    }

    #[test]
    fn connector_export_tracks_shape_edges_and_free_endpoints() {
        let shape = |id: &str, x, y| SceneElement {
            id: id.into(),
            type_id: "whiteboard.shape".into(),
            transform: Transform {
                x,
                y,
                width: 120.,
                height: 80.,
                rotation: 0.,
            },
            attrs: Default::default(),
            children: vec![],
        };
        let mut connector = shape("link", 0., 0.);
        connector.type_id = "whiteboard.connector".into();
        connector.attrs = json!({
            "fromElementId":"a", "toElementId":"b", "routing":"straight",
            "x1":0, "y1":0, "x2":50, "y2":360, "startArrow":"arrow"
        })
        .as_object()
        .unwrap()
        .clone();
        let mut model = WhiteboardModel {
            camera: Camera::default(),
            elements: vec![shape("a", -10., 0.), shape("b", 300., 10.), connector],
        };
        let svg = export_svg(&model, "test");
        assert!(svg.contains("M 110.0 40.0 L 300.0 50.0"));
        assert!(
            svg.contains(r#"refX="1.5" refY="5" markerWidth="7" markerHeight="7" orient="auto""#)
        );
        let mut page = shape("paper", 600., 0.);
        page.type_id = "whiteboard.frame".into();
        page.transform.width = 300.;
        page.transform.height = 180.;
        page.attrs
            .insert("diagram".into(), json!({"kind":"page","grid":"dots"}));
        model.elements[2]
            .attrs
            .insert("label".into(), json!("审批去向"));
        let project = |p: &SceneElement| render_svg(&model, "test", &HashMap::new(), Some(p));
        assert!(!project(&page).contains("审批去向"));
        page.transform.x = 160.;
        assert!(project(&page).contains("审批去向"));
        model.elements[1].transform.x = -10.;
        model.elements[1].transform.y = -280.;
        assert!(export_html(&model, "test").contains("M 50.0 0.0 L 50.0 -200.0"));
        model.elements[2]
            .attrs
            .insert("routing".into(), json!("curved"));
        model.elements.remove(1);
        assert!(
            export_svg(&model, "test").contains("M 50.0 80.0 C 90.0 80.0, 10.0 360.0, 50.0 360.0")
        );
    }

    #[test]
    fn exports_svg_html_and_json_for_rich_whiteboard() {
        let model = WhiteboardModel {
            camera: Camera::default(),
            elements: vec![
                SceneElement {
                    id: "f1".into(),
                    type_id: "whiteboard.frame".into(),
                    transform: Transform { x: 0.0, y: 0.0, width: 600.0, height: 400.0, rotation: 0.0 },
                    attrs: json!({"title": "第一阶段", "fill": "#f8fafc"}).as_object().unwrap().clone(),
                    children: vec![],
                },
                SceneElement {
                    id: "s1".into(),
                    type_id: "whiteboard.sticky".into(),
                    transform: Transform { x: 40.0, y: 60.0, width: 200.0, height: 180.0, rotation: 0.0 },
                    attrs: json!({"text": "头脑风暴想法", "fill": "#fff3a8"}).as_object().unwrap().clone(),
                    children: vec![],
                },
                SceneElement {
                    id: "c1".into(),
                    type_id: "whiteboard.connector".into(),
                    transform: Transform { x: 240.0, y: 120.0, width: 120.0, height: 40.0, rotation: 0.0 },
                    attrs: json!({"fromElementId": "s1", "x2": 360.0, "y2": 160.0, "routing": "elbow", "label": "推进"}).as_object().unwrap().clone(),
                    children: vec![],
                },
                SceneElement {
                    id: "p1".into(),
                    type_id: "whiteboard.path".into(),
                    transform: Transform { x: 100.0, y: 260.0, width: 160.0, height: 60.0, rotation: 0.0 },
                    attrs: json!({"points": [{"x": 0, "y": 0}, {"x": 80, "y": 40}, {"x": 150, "y": 20}], "stroke": "#2458d3", "strokeWidth": 4}).as_object().unwrap().clone(),
                    children: vec![],
                },
            ],
        };

        let svg = export_svg(&model, "产品白板");
        assert!(svg.contains("<svg"));
        assert!(svg.contains("第一阶段"));
        assert!(svg.contains("头脑风暴想法"));
        assert!(svg.contains("推进"));
        assert!(svg.contains("M 240.0 150.0 L 300.0 150.0 L 300.0 160.0 L 360.0 160.0"));
        assert!(svg.contains("<path"));

        let html = export_html(&model, "产品白板");
        assert!(html.contains("<!DOCTYPE html>"));
        assert!(html.contains("共 4 个画布对象"));

        let json_bytes = export_json(&model).unwrap();
        let parsed: WhiteboardModel = serde_json::from_slice(&json_bytes).unwrap();
        assert_eq!(parsed.elements.len(), 4);
    }
}
