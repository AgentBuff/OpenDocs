//! Multi-format presentation exporters (`HTML` slide handout and `Markdown` outline).
//!
//! Operates strictly on the immutable canonical v5 `Deck`.

use std::collections::HashMap;
use std::fmt::Write as _;

use oo_schema::presentation_v5::{
    ChartSpec, ChartType, ColorRef, Deck, HorizontalAlign, Paint, PresentationListStyle,
    PresentationRichText, SceneNode, SceneNodeKind, ShapeGeometry, SlideBackground,
    TextHorizontalAlign, TextVerticalAlign, ThemeColorToken,
};

fn escape_html(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#39;"),
            _ => out.push(ch),
        }
    }
    out
}

fn color_to_css(color: &ColorRef) -> String {
    match color {
        ColorRef::Rgba(rgba) => {
            let alpha = (rgba.a as f32) / 255.0;
            if rgba.a == 255 {
                format!("rgb({},{},{})", rgba.r, rgba.g, rgba.b)
            } else {
                format!("rgba({},{},{},{alpha:.3})", rgba.r, rgba.g, rgba.b)
            }
        }
        ColorRef::Theme(token) => match token {
            ThemeColorToken::Background => "#ffffff",
            ThemeColorToken::Text => "#192033",
            ThemeColorToken::Accent1 => "#2458d3",
            ThemeColorToken::Accent2 => "#17a88b",
            ThemeColorToken::Accent3 => "#ef9f28",
            ThemeColorToken::Accent4 => "#8b5cf6",
            ThemeColorToken::Accent5 => "#ef5e8d",
            ThemeColorToken::Accent6 => "#40a9ff",
            ThemeColorToken::Hyperlink => "#2458d3",
            ThemeColorToken::FollowedHyperlink => "#7c4ec2",
        }
        .to_string(),
    }
}

fn paint_to_css(paint: &Paint) -> Option<String> {
    match paint {
        Paint::None => None,
        Paint::Solid(color) => Some(color_to_css(color)),
    }
}

fn background_to_css(bg: &SlideBackground) -> String {
    match bg {
        SlideBackground::None => "#ffffff".to_string(),
        SlideBackground::Solid(color) => color_to_css(color),
    }
}

fn open_web_link(url: &str, tooltip: Option<&str>) -> Option<String> {
    let url = oo_schema::web_link(url)?;
    let title = tooltip
        .map(|s| format!(r#" title="{}""#, escape_html(s)))
        .unwrap_or_default();
    Some(format!(
        r#"<a href="{}"{title} rel="noopener noreferrer" target="_blank">"#,
        escape_html(url.as_str())
    ))
}

fn markdown_text(body: &PresentationRichText) -> String {
    if !body.runs.iter().any(|run| run.style.link.is_some()) {
        return body.text.clone();
    }
    let chars: Vec<char> = body.text.chars().collect();
    let mut out = String::new();
    for run in &body.runs {
        let Some(part) = chars.get(run.start..run.end) else {
            return body.text.clone();
        };
        let text: String = part.iter().collect();
        if let Some((link, url)) = run
            .style
            .link
            .as_ref()
            .and_then(|l| oo_schema::web_link(&l.url).map(|u| (l, u)))
        {
            let tip = link
                .tooltip
                .as_ref()
                .map(|s| format!(" \"{}\"", escape_html(s).replace('\\', "\\\\")))
                .unwrap_or_default();
            for line in text.split_inclusive('\n') {
                let label = escape_html(line.trim_end_matches('\n'))
                    .replace('\\', "\\\\")
                    .replace('[', "\\[")
                    .replace(']', "\\]");
                if !label.is_empty() {
                    let _ = write!(out, "[{label}](<{}>{tip})", url.as_str());
                }
                if line.ends_with('\n') {
                    out.push('\n');
                }
            }
        } else {
            out.push_str(&text);
        }
    }
    out
}

fn render_rich_text_html(body: &PresentationRichText, page_width_emu: f64) -> String {
    let chars: Vec<char> = body.text.chars().collect();
    if body.paragraphs.is_empty() {
        return escape_html(&body.text);
    }
    let pt_to_px = 960.0 / page_width_emu * 12_700.0;
    let mut out = String::new();
    let mut ordered_counter: u32 = 1;
    for para in &body.paragraphs {
        let end = if para.end > para.start && chars.get(para.end - 1) == Some(&'\n') {
            para.end - 1
        } else {
            para.end
        };
        let align = match para.alignment {
            TextHorizontalAlign::Left => "left",
            TextHorizontalAlign::Center => "center",
            TextHorizontalAlign::Right => "right",
            TextHorizontalAlign::Justify => "justify",
        };
        let indent = (para.indent_level as f32) * 1.4;
        let marker = match &para.list {
            Some(PresentationListStyle::Bullet) => {
                ordered_counter = 1;
                Some("• ".to_string())
            }
            Some(PresentationListStyle::Ordered { start_at }) => {
                if ordered_counter < *start_at {
                    ordered_counter = *start_at;
                }
                let m = format!("{ordered_counter}. ");
                ordered_counter += 1;
                Some(m)
            }
            None => {
                ordered_counter = 1;
                None
            }
        };
        let _ = write!(
            out,
            "<div style=\"text-align:{align};padding-left:{indent:.2}em;margin:0;line-height:1.35\">"
        );
        if let Some(m) = marker {
            let _ = write!(out, "<span>{}</span>", escape_html(&m));
        }
        if body.runs.is_empty() {
            let slice: String = chars[para.start..end].iter().collect();
            out.push_str(&escape_html(&slice));
        } else {
            for run in &body.runs {
                let s = run.start.max(para.start);
                let e = run.end.min(end);
                if s >= e {
                    continue;
                }
                let slice: String = chars[s..e].iter().collect();
                let mut css = String::new();
                if run.style.bold {
                    css.push_str("font-weight:700;");
                }
                if run.style.italic {
                    css.push_str("font-style:italic;");
                }
                if run.style.underline || run.style.strikethrough {
                    let dec = match (run.style.underline, run.style.strikethrough) {
                        (true, true) => "underline line-through",
                        (true, false) => "underline",
                        _ => "line-through",
                    };
                    let _ = write!(css, "text-decoration:{dec};");
                }
                if let Some(font) = &run.style.font_family {
                    let _ = write!(css, "font-family:{};", escape_html(font));
                }
                if let Some(size) = run.style.font_size {
                    let px = (size as f64) * pt_to_px;
                    let _ = write!(css, "font-size:{px:.1}px;");
                }
                if let Some(color) = &run.style.color {
                    let _ = write!(css, "color:{};", color_to_css(color));
                }
                let link = run
                    .style
                    .link
                    .as_ref()
                    .and_then(|l| open_web_link(&l.url, l.tooltip.as_deref()));
                if let Some(open) = &link {
                    out.push_str(open);
                }
                if css.is_empty() {
                    out.push_str(&escape_html(&slice));
                } else {
                    let _ = write!(out, "<span style=\"{css}\">{}</span>", escape_html(&slice));
                }
                if link.is_some() {
                    out.push_str("</a>");
                }
            }
        }
        out.push_str("</div>");
    }
    out
}

fn render_chart_svg(spec: &ChartSpec) -> String {
    const PALETTE: &[&str] = &[
        "#2458d3", "#17a88b", "#ef9f28", "#8b5cf6", "#ef5e8d", "#40a9ff",
    ];
    let mut svg = String::from(
        "<svg viewBox=\"0 0 400 240\" style=\"width:100%;height:100%;background:#ffffff;border-radius:6px\">",
    );
    if let Some(title) = &spec.title {
        let _ = write!(
            svg,
            "<text x=\"200\" y=\"22\" text-anchor=\"middle\" font-size=\"13\" font-weight=\"600\" fill=\"#192033\">{}</text>",
            escape_html(title)
        );
    }
    let count = spec.categories.len().max(1);
    let max_val = spec
        .series
        .iter()
        .flat_map(|s| s.values.iter().copied())
        .fold(1.0_f64, f64::max);
    let min_val = spec
        .series
        .iter()
        .flat_map(|s| s.values.iter().copied())
        .fold(0.0_f64, f64::min);
    let plot_x = 40.0;
    let plot_y = 36.0;
    let plot_w = 340.0;
    let plot_h = 148.0;
    let y_for = |value: f64| plot_y + (max_val - value) / (max_val - min_val) * plot_h;
    let x_for = |value: f64| plot_x + (value - min_val) / (max_val - min_val) * plot_w;
    let horizontal = spec.chart_type == ChartType::Bar;

    if spec.chart_type == ChartType::Pie {
        if let Some(series) = spec.series.first() {
            let total: f64 = series.values.iter().map(|v| v.max(0.0)).sum::<f64>();
            let total = if total > 0.0 { total } else { 1.0 };
            let mut angle = -std::f64::consts::FRAC_PI_2;
            let cx = 200.0;
            let cy = 128.0;
            let r = 74.0;
            for (idx, val) in series.values.iter().enumerate() {
                let sweep = (val.max(0.0) / total) * std::f64::consts::TAU;
                if sweep <= 0.0 {
                    continue;
                }
                if sweep >= std::f64::consts::TAU {
                    let _ = write!(
                        svg,
                        r#"<circle cx="{cx}" cy="{cy}" r="{r}" fill="{}"/>"#,
                        PALETTE[idx % PALETTE.len()]
                    );
                    continue;
                }
                let x1 = cx + r * angle.cos();
                let y1 = cy + r * angle.sin();
                let end = angle + sweep;
                let x2 = cx + r * end.cos();
                let y2 = cy + r * end.sin();
                let large = if sweep > std::f64::consts::PI { 1 } else { 0 };
                let color = PALETTE[idx % PALETTE.len()];
                let _ = write!(
                    svg,
                    "<path d=\"M{cx},{cy} L{x1:.1},{y1:.1} A{r},{r} 0 {large} 1 {x2:.1},{y2:.1} Z\" fill=\"{color}\" stroke=\"#fff\" stroke-width=\"1.5\"/>"
                );
                angle = end;
            }
        }
    } else {
        let _ = write!(
            svg,
            "<line x1=\"{plot_x}\" y1=\"{}\" x2=\"{}\" y2=\"{}\" stroke=\"#cbd5e1\" stroke-width=\"1\"/>",
            y_for(0.0),
            plot_x + plot_w,
            y_for(0.0)
        );
        let _ = write!(
            svg,
            "<line x1=\"{}\" y1=\"{plot_y}\" x2=\"{}\" y2=\"{}\" stroke=\"#cbd5e1\" stroke-width=\"1\"/>",
            x_for(0.0),
            x_for(0.0),
            plot_y + plot_h,
        );
        let group_w = (if horizontal { plot_h } else { plot_w }) / count as f64;
        let series_count = spec.series.len().max(1);
        for (s_idx, series) in spec.series.iter().enumerate() {
            let color = series
                .color
                .as_ref()
                .map(color_to_css)
                .unwrap_or_else(|| PALETTE[s_idx % PALETTE.len()].to_string());
            if spec.chart_type == ChartType::Line {
                let mut d = String::new();
                for (i, val) in series.values.iter().enumerate() {
                    let x = plot_x + (i as f64 + 0.5) * group_w;
                    let y = y_for(*val);
                    let _ = write!(
                        svg,
                        r#"<circle cx="{x:.1}" cy="{y:.1}" r="2.5" fill="{color}"/>"#
                    );
                    let _ = write!(d, "{}{x:.1},{y:.1} ", if i == 0 { "M" } else { "L" });
                }
                let _ = write!(
                    svg,
                    "<path d=\"{d}\" fill=\"none\" stroke=\"{color}\" stroke-width=\"2.5\"/>"
                );
            } else {
                let slot = group_w * 0.72 / series_count as f64;
                for (i, val) in series.values.iter().enumerate() {
                    let offset = (i as f64 + 0.14) * group_w + s_idx as f64 * slot;
                    let (x, y, w, h) = if horizontal {
                        (
                            x_for(0.0).min(x_for(*val)),
                            plot_y + offset,
                            (x_for(*val) - x_for(0.0)).abs(),
                            slot * 0.9,
                        )
                    } else {
                        (
                            plot_x + offset,
                            y_for(0.0).min(y_for(*val)),
                            slot * 0.9,
                            (y_for(*val) - y_for(0.0)).abs(),
                        )
                    };
                    let _ = write!(
                        svg,
                        r#"<rect x="{x:.1}" y="{y:.1}" width="{w:.1}" height="{h:.1}" rx="2" fill="{color}"/>"#
                    );
                }
            }
        }
        for (i, cat) in spec.categories.iter().enumerate() {
            let offset = (i as f64 + 0.5) * group_w;
            let (x, y, align) = if horizontal {
                (plot_x - 5.0, plot_y + offset + 4.0, "end")
            } else {
                (plot_x + offset, 201.0, "middle")
            };
            let _ = write!(
                svg,
                r##"<text x="{x:.1}" y="{y:.1}" text-anchor="{align}" font-size="10" fill="#4e5969">{}</text>"##,
                escape_html(cat)
            );
        }
    }
    let pie = spec.chart_type == ChartType::Pie;
    let labels = if pie {
        spec.categories.len()
    } else {
        spec.series.len()
    };
    let shown = labels.min(6);
    let width = (388.0 / shown as f64).min(126.0);
    for i in 0..shown {
        let label = if pie {
            &spec.categories[i]
        } else {
            &spec.series[i].name
        };
        let color = if pie {
            None
        } else {
            spec.series[i].color.as_ref().map(color_to_css)
        }
        .unwrap_or_else(|| PALETTE[i % PALETTE.len()].into());
        let x = 200.0 + (i as f64 - shown as f64 / 2.0) * width;
        let limit = 32 / shown;
        let text = if i == 5 && labels > 6 {
            format!("+{}", labels - 5)
        } else if label.chars().count() > limit {
            format!("{}…", label.chars().take(limit - 1).collect::<String>())
        } else {
            label.clone()
        };
        let _ = write!(
            svg,
            r##"<g transform="translate({x:.1},224)"><title>{}</title><line x1="5" x2="12" stroke="{color}" stroke-width="6" stroke-linecap="round"/><text x="20" y="4" font-size="10" fill="#475569">{}</text></g>"##,
            escape_html(label),
            escape_html(&text)
        );
    }
    svg.push_str("</svg>");
    svg
}

fn embed_caption(node: &SceneNode, embed: &oo_schema::presentation_v5::EmbedNode) -> String {
    let label = node.name.as_deref().unwrap_or("链接");
    if embed.attachment_asset_id().is_some() {
        format!("{label}（请在原演示文稿中下载）")
    } else if embed.source.starts_with("?doc=") {
        format!("{label}（请在原演示文稿中打开）")
    } else {
        label.into()
    }
}

fn render_node_html(
    node: &SceneNode,
    page_w: f64,
    page_h: f64,
    images: &HashMap<String, String>,
) -> String {
    if !node.visible {
        return String::new();
    }
    let left = (node.transform.x / page_w) * 100.0;
    let top = (node.transform.y / page_h) * 100.0;
    let width = (node.transform.width / page_w) * 100.0;
    let height = (node.transform.height / page_h) * 100.0;
    let rot = node.transform.rotation;
    let op = node.opacity;
    let base_style = format!(
        "position:absolute;left:{left:.3}%;top:{top:.3}%;width:{width:.3}%;height:{height:.3}%;opacity:{op:.3};transform:rotate({rot:.2}deg);box-sizing:border-box;"
    );

    match &node.kind {
        SceneNodeKind::Text(text) => {
            let valign = match text.frame.vertical_align {
                TextVerticalAlign::Top => "flex-start",
                TextVerticalAlign::Middle => "center",
                TextVerticalAlign::Bottom => "flex-end",
            };
            let inner = render_rich_text_html(&text.frame.body, page_w);
            format!(
                "<div style=\"{base_style}display:flex;flex-direction:column;justify-content:{valign};padding:6px 8px;color:#192033;font-size:16px;\">{inner}</div>"
            )
        }
        SceneNodeKind::Shape(shape) => {
            let fill = paint_to_css(&shape.style.fill).unwrap_or_else(|| "transparent".into());
            let stroke = shape
                .style
                .stroke
                .as_ref()
                .map(|s| format!("{}px solid {}", s.width.max(1.0), color_to_css(&s.color)))
                .unwrap_or_else(|| "none".into());
            match shape.geometry {
                ShapeGeometry::Ellipse => format!(
                    "<div style=\"{base_style}background:{fill};border:{stroke};border-radius:50%;\"></div>"
                ),
                ShapeGeometry::Line | ShapeGeometry::Arrow => {
                    let stroke_color = shape
                        .style
                        .stroke
                        .as_ref()
                        .map(|s| color_to_css(&s.color))
                        .unwrap_or_else(|| "#2458d3".into());
                    let arrow_head = if shape.geometry == ShapeGeometry::Arrow {
                        format!(
                            "<polygon points=\"96,50 84,38 84,62\" fill=\"{stroke_color}\"/>"
                        )
                    } else {
                        String::new()
                    };
                    format!(
                        "<svg viewBox=\"0 0 100 100\" preserveAspectRatio=\"none\" style=\"{base_style}\"><line x1=\"0\" y1=\"50\" x2=\"94\" y2=\"50\" stroke=\"{stroke_color}\" stroke-width=\"6\"/>{arrow_head}</svg>"
                    )
                }
                ShapeGeometry::Rectangle => format!(
                    "<div style=\"{base_style}background:{fill};border:{stroke};border-radius:4px;\"></div>"
                ),
            }
        }
        SceneNodeKind::Table(table) => {
            let mut html = format!(
                "<div style=\"{base_style}display:grid;grid-template-columns:repeat({},minmax(0,1fr));grid-template-rows:repeat({},minmax(0,1fr));border:1px solid #cbd5e1;background:#ffffff;\">",
                table.columns, table.rows
            );
            for cell in &table.cells {
                let bg = paint_to_css(&cell.style.fill).unwrap_or_else(|| "#ffffff".into());
                let halign = match cell.style.horizontal_align {
                    HorizontalAlign::Left => "left",
                    HorizontalAlign::Center => "center",
                    HorizontalAlign::Right => "right",
                };
                let inner = render_rich_text_html(&cell.content, page_w);
                let _ = write!(
                    html,
                    "<div style=\"grid-column:{} / span {};grid-row:{} / span {};background:{bg};text-align:{halign};padding:4px 6px;border-right:1px solid #dbe2ed;border-bottom:1px solid #dbe2ed;font-size:13px;overflow:hidden;\">{inner}</div>",
                    cell.column + 1,
                    cell.column_span,
                    cell.row + 1,
                    cell.row_span
                );
            }
            html.push_str("</div>");
            html
        }
        SceneNodeKind::Chart(chart) => {
            format!(
                "<div style=\"{base_style}\">{}</div>",
                render_chart_svg(&chart.spec)
            )
        }
        SceneNodeKind::Embed(embed) => {
            let label = escape_html(&embed_caption(node, embed));
            let body = if let Some(open) = open_web_link(&embed.source, embed.tooltip.as_deref()) {
                format!("{open}{label}</a>")
            } else {
                label
            };
            format!(
                r#"<div style="{base_style}display:flex;align-items:center;overflow:hidden;padding:0 1%;background:#f4f8ff;color:#174c9b;">{body}</div>"#
            )
        }
        SceneNodeKind::Image(img) => {
            if let Some(uri) = images.get(&img.asset_id) {
                let c = &img.crop;
                let w = 100.0 / (1.0 - c.left - c.right);
                let h = 100.0 / (1.0 - c.top - c.bottom);
                let x = -w * c.left;
                let y = -h * c.top;
                let fx = if img.flip_h { -1 } else { 1 };
                let fy = if img.flip_v { -1 } else { 1 };
                let caption=img.caption.as_deref().filter(|s|!s.is_empty()).map(|text|
                    format!(r#"<span style="position:absolute;bottom:0;left:0;right:0;padding:4px 6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;background:rgba(23,33,49,.65);color:white;font-size:11px">{}</span>"#,escape_html(text))
                ).unwrap_or_default();
                let alt = escape_html(
                    node.alt_text
                        .as_deref()
                        .or(img.caption.as_deref())
                        .unwrap_or("图片"),
                );
                return format!(
                    r#"<div style="{base_style}overflow:hidden;"><div style="width:100%;height:100%;transform:scale({fx},{fy});"><img src="{}" alt="{alt}" style="position:absolute;max-width:none;left:{x}%;top:{y}%;width:{w}%;height:{h}%"></div>{caption}</div>"#,
                    escape_html(uri)
                );
            }
            let label = img
                .caption
                .as_deref()
                .or(node.name.as_deref())
                .unwrap_or("图片");
            format!(
                "<div style=\"{base_style}display:grid;place-items:center;background:#eef2f7;border:1px dashed #94a3b8;color:#475569;font-size:13px;\">{}</div>",
                escape_html(label)
            )
        }
        _ => String::new(),
    }
}

/// Export the entire v5 Presentation `Deck` into a standalone printable HTML handout.
pub fn export_html(deck: &Deck, title: &str) -> String {
    export_html_with_images(deck, title, &HashMap::new())
}

/// The caller resolves and authenticates immutable image assets as data URIs.
pub fn export_html_with_images(
    deck: &Deck,
    title: &str,
    images: &HashMap<String, String>,
) -> String {
    let page_w = deck.page_spec.width.max(1.0);
    let page_h = deck.page_spec.height.max(1.0);
    let ratio = page_w / page_h;
    let mut out =
        String::from("<!DOCTYPE html>\n<html lang=\"zh-CN\">\n<head>\n<meta charset=\"utf-8\">\n");
    let _ = writeln!(out, "<title>{}</title>", escape_html(title));
    out.push_str(
        "<style>\
        body{margin:0;padding:32px;background:#f3f4f8;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;color:#161822;}\
        .deck-head{max-width:960px;margin:0 auto 24px;display:flex;justify-content:space-between;align-items:baseline;}\
        .deck-head h1{margin:0;font-size:22px;}\
        .deck-head span{color:#64748b;font-size:13px;}\
        .slide-card{max-width:960px;margin:0 auto 28px;background:#fff;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;box-shadow:0 8px 24px rgba(15,23,42,.08);page-break-inside:avoid;}\
        .slide-meta{padding:10px 16px;background:#f8fafc;border-bottom:1px solid #e2e8f0;font-size:12px;color:#64748b;display:flex;justify-content:space-between;}\
        .slide-stage{position:relative;width:100%;overflow:hidden;}\
        .slide-notes{padding:12px 16px;border-top:1px solid #e2e8f0;background:#fcfdff;font-size:13px;color:#475569;white-space:pre-wrap;}\
        @media print{body{background:#fff;padding:0;}.slide-card{box-shadow:none;border:0;margin:0 0 16px;}}\
        </style>\n</head>\n<body>\n",
    );
    let _ = writeln!(
        out,
        "<header class=\"deck-head\"><h1>{}</h1><span>共 {} 张幻灯片</span></header>",
        escape_html(title),
        deck.slides.len()
    );
    for (idx, slide) in deck.slides.iter().enumerate() {
        let name = if slide.name.trim().is_empty() {
            "未命名幻灯片"
        } else {
            slide.name.as_str()
        };
        let bg = background_to_css(&slide.background);
        let _ = writeln!(out, "<article class=\"slide-card\">");
        let _ = writeln!(
            out,
            "<div class=\"slide-meta\"><strong>第 {} 页 · {}</strong><span>{} 个对象</span></div>",
            idx + 1,
            escape_html(name),
            slide.nodes.len()
        );
        let _ = writeln!(
            out,
            "<div class=\"slide-stage\" style=\"aspect-ratio:{ratio:.5};background:{bg};\">"
        );
        for node in &slide.nodes {
            out.push_str(&render_node_html(node, page_w, page_h, images));
        }
        out.push_str("</div>\n");
        if let Some(notes) = slide.notes.as_deref().filter(|n| !n.trim().is_empty()) {
            let _ = writeln!(
                out,
                "<div class=\"slide-notes\"><strong>演讲者备注：</strong>{}</div>",
                escape_html(notes)
            );
        }
        out.push_str("</article>\n");
    }
    out.push_str("</body>\n</html>\n");
    out
}

/// Export the v5 Presentation `Deck` as a structured Markdown slide outline.
pub fn export_markdown(deck: &Deck, title: &str) -> String {
    let mut out = String::new();
    let _ = writeln!(out, "# {}\n", title.trim());
    for (idx, slide) in deck.slides.iter().enumerate() {
        let name = if slide.name.trim().is_empty() {
            "未命名幻灯片"
        } else {
            slide.name.as_str()
        };
        let _ = writeln!(out, "## 第 {} 页：{name}\n", idx + 1);
        for node in &slide.nodes {
            if !node.visible {
                continue;
            }
            match &node.kind {
                SceneNodeKind::Text(text) => {
                    let markdown = markdown_text(&text.frame.body);
                    let trimmed = markdown.trim();
                    if !trimmed.is_empty() {
                        for line in trimmed.lines() {
                            if !line.trim().is_empty() {
                                let _ = writeln!(out, "- {}", line.trim());
                            }
                        }
                        out.push('\n');
                    }
                }
                SceneNodeKind::Table(table) => {
                    let mut grid =
                        vec![vec![String::new(); table.columns as usize]; table.rows as usize];
                    for cell in &table.cells {
                        if (cell.row as usize) < grid.len()
                            && (cell.column as usize) < grid[0].len()
                        {
                            grid[cell.row as usize][cell.column as usize] =
                                cell.content.text.replace('\n', " ").replace('|', "\\|");
                        }
                    }
                    if let Some(header) = grid.first() {
                        let _ = writeln!(out, "| {} |", header.join(" | "));
                        let _ = writeln!(
                            out,
                            "| {} |",
                            header.iter().map(|_| "---").collect::<Vec<_>>().join(" | ")
                        );
                        for row in grid.iter().skip(1) {
                            let _ = writeln!(out, "| {} |", row.join(" | "));
                        }
                        out.push('\n');
                    }
                }
                SceneNodeKind::Chart(chart) => {
                    let chart_title = chart.spec.title.as_deref().unwrap_or("图表");
                    let _ = writeln!(out, "**图表：{chart_title}**");
                    for s in &chart.spec.series {
                        let pairs: Vec<String> = chart
                            .spec
                            .categories
                            .iter()
                            .zip(s.values.iter())
                            .map(|(c, v)| format!("{c}={v}"))
                            .collect();
                        let _ = writeln!(out, "- {}: {}", s.name, pairs.join("，"));
                    }
                    out.push('\n');
                }
                SceneNodeKind::Embed(embed) => {
                    let label = escape_html(&embed_caption(node, embed))
                        .replace(['\r', '\n'], " ")
                        .replace('\\', "\\\\")
                        .replace('[', "\\[")
                        .replace(']', "\\]");
                    if let Some(url) = oo_schema::web_link(&embed.source) {
                        let _ = writeln!(out, "- [{label}](<{}>)", url.as_str());
                    } else {
                        let _ = writeln!(out, "- {label}");
                    }
                }
                _ => {}
            }
        }
        if let Some(notes) = slide.notes.as_deref().filter(|n| !n.trim().is_empty()) {
            let _ = writeln!(out, "> 备注：{}\n", notes.trim().replace('\n', "\n> "));
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::presentation_v5::{
        ChartNode, ChartSeries, DeckTheme, Insets, NodeTransform, Rgba, Slide, SlidePageSpec,
        TextAutoFit, TextFrame, TextNode, Timeline,
    };

    #[test]
    fn exports_presentation_html_and_markdown_with_notes_and_charts() {
        let deck = Deck {
            page_spec: SlidePageSpec::default(),
            theme: DeckTheme {
                id: "default".into(),
                name: "商务蓝".into(),
                ..Default::default()
            },
            masters: Vec::new(),
            layouts: Vec::new(),
            assets: Vec::new(),
            slides: vec![Slide {
                id: "s1".into(),
                order_key: "a".into(),
                name: "年度汇报封面".into(),
                layout_id: None,
                background: SlideBackground::Solid(ColorRef::Rgba(Rgba {
                    r: 245,
                    g: 248,
                    b: 255,
                    a: 255,
                })),
                notes: Some("重点介绍年度增长".into()),
                transition: None,
                timeline: Timeline::default(),
                nodes: vec![
                    SceneNode {
                        id: "n1".into(),
                        parent_id: None,
                        order_key: "a".into(),
                        name: Some("标题".into()),
                        alt_text: None,
                        layout_placeholder_id: None,
                        transform: NodeTransform {
                            x: 1_000_000.0,
                            y: 1_000_000.0,
                            width: 8_000_000.0,
                            height: 1_000_000.0,
                            rotation: 0.0,
                        },
                        visible: true,
                        locked: false,
                        opacity: 1.0,
                        kind: SceneNodeKind::Text(TextNode {
                            slide_number: None,
                            frame: TextFrame {
                                body: PresentationRichText::plain("2026 年度业务总结"),
                                vertical_align: TextVerticalAlign::Middle,
                                padding: Insets::default(),
                                auto_fit: TextAutoFit::None,
                            },
                        }),
                    },
                    SceneNode {
                        id: "n2".into(),
                        parent_id: None,
                        order_key: "b".into(),
                        name: Some("增长图表".into()),
                        alt_text: None,
                        layout_placeholder_id: None,
                        transform: NodeTransform {
                            x: 1_000_000.0,
                            y: 2_500_000.0,
                            width: 6_000_000.0,
                            height: 3_000_000.0,
                            rotation: 0.0,
                        },
                        visible: true,
                        locked: false,
                        opacity: 1.0,
                        kind: SceneNodeKind::Chart(ChartNode {
                            spec: ChartSpec {
                                chart_type: ChartType::Column,
                                title: Some("季度增长".into()),
                                categories: vec!["Q1".into(), "Q2".into()],
                                series: vec![ChartSeries {
                                    name: "营收".into(),
                                    values: vec![120.0, 180.0],
                                    color: None,
                                }],
                            },
                        }),
                    },
                ],
            }],
        };

        let html = export_html(&deck, "年度汇报");
        assert!(html.contains("<title>年度汇报</title>"));
        assert!(html.contains("2026 年度业务总结"));
        assert!(html.contains("rgb(245,248,255)"));
        assert!(html.contains("季度增长"));
        assert!(html.contains("重点介绍年度增长"));

        let md = export_markdown(&deck, "年度汇报");
        assert!(md.contains("# 年度汇报"));
        assert!(md.contains("## 第 1 页：年度汇报封面"));
        assert!(md.contains("- 2026 年度业务总结"));
        assert!(md.contains("Q1=120，Q2=180"));
        assert!(md.contains("> 备注：重点介绍年度增长"));
    }
}
