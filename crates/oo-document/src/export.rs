//! Canonical pure-Rust document exporters (Markdown, standalone HTML, plain text).
//!
//! Exporters read only committed [`oo_schema::DocumentModel`] snapshots so server
//! downloads never depend on a browser DOM renderer.

mod tabs;

use crate::lists::{positions, ListPosition};
use std::collections::HashMap;
use std::fmt::Write as _;

use oo_schema::{
    BlockAlignment, BlockData, DocumentBlock, DocumentBlockKind, DocumentModel, InlineLink,
    InlineRun, InlineStyle, ListKind, RichText, TableBlock, VerticalAlign,
};

/// Export a canonical [`DocumentModel`] to GitHub-flavored Markdown.
pub fn export_markdown(document: &DocumentModel) -> String {
    let block_map: HashMap<&str, &DocumentBlock> = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect();
    let mut out = String::new();
    let lists = positions(document);

    for (index, root_id) in document.root.iter().enumerate() {
        let Some(block) = block_map.get(root_id.as_str()) else {
            continue;
        };
        if index > 0 && block.presentation.page_break_before {
            push_blank_line(&mut out);
            out.push_str("---\n\n");
        }
        render_markdown_block(block, &block_map, document, &lists, &mut out, 0);
    }

    append_markdown_notes(&mut out, "脚注", &document.page_semantics.footnotes);
    append_markdown_notes(&mut out, "尾注", &document.page_semantics.endnotes);

    let trimmed = out.trim_end_matches('\n');
    if trimmed.is_empty() {
        String::new()
    } else {
        format!("{trimmed}\n")
    }
}

/// Export a canonical [`DocumentModel`] to a standalone styled HTML5 document.
pub fn export_html(document: &DocumentModel, title: &str) -> String {
    let block_map: HashMap<&str, &DocumentBlock> = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect();
    let mut body = String::new();
    let lists = positions(document);

    let sections: HashMap<_, _> = document
        .page_semantics
        .sections
        .iter()
        .map(|s| (&s.start_block_id, s))
        .collect();
    let mut page = document.page_setup.as_ref();
    for (index, root_id) in document.root.iter().enumerate() {
        if let Some(section) = sections.get(root_id) {
            page = section.page_setup.as_ref().or(document.page_setup.as_ref());
        }
        let Some(block) = block_map.get(root_id.as_str()) else {
            continue;
        };
        if index > 0 && block.presentation.page_break_before {
            body.push_str("<div class=\"oo-page-break\" style=\"page-break-before:always;break-before:page;border-top:1px dashed #cfd5e3;margin:24px 0;\"></div>\n");
        }
        render_html_block(
            block,
            &block_map,
            document,
            &lists,
            page.and_then(|p| p.grid),
            &mut body,
        );
    }

    append_html_notes(&mut body, "脚注", &document.page_semantics.footnotes);
    append_html_notes(&mut body, "尾注", &document.page_semantics.endnotes);

    let tab_css = if body.contains("class=\"oo-tabbed\"") {
        tabs::CSS
    } else {
        ""
    };
    let enclosure_css = if body.contains("data-enclosure=") {
        include_str!("../../../shared/document-enclosure.css")
    } else {
        ""
    };
    let body_size = crate::BODY_FONT_SIZE_PT;
    let escaped_title = escape_html(if title.trim().is_empty() {
        "未命名文档"
    } else {
        title
    });
    format!(
        r#"<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{escaped_title}</title>
<style>
  body {{ font-size: {body_size}pt; font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "PingFang SC", "Microsoft YaHei", sans-serif; color: #161822; background: #f3f4f8; margin: 0; padding: 32px 16px; line-height: 1.75; }}
  article {{ isolation:isolate; max-width: 820px; margin: 0 auto; background: #fff; border: 1px solid #e5e7f0; border-radius: 18px 10px 18px 10px; padding: 56px 68px; box-shadow: 0 2px 16px rgba(28,32,66,.06); }}
  h1, h2, h3, h4, h5, h6 {{ line-height: 1.35; margin: 1.2em 0 0.5em; font-weight: 700; }}
  h1 {{ font-size: 18pt; }} h2 {{ font-size: 16pt; }} h3 {{ font-size: 14pt; }}
  h4 {{ font-size: 12pt; }} h5, h6 {{ font-size: 11pt; }}
  p {{ margin: 0.55em 0; }}
  blockquote {{ margin: 0.9em 0; padding: 10px 16px; border-left: 3.5px solid #4f5ee8; background: #f7f8fc; border-radius: 0 10px 10px 0; color: #4a4f61; }}
  .oo-callout {{ margin: 0.9em 0; padding: 12px 16px; border: 1px solid #d5daf9; border-left: 4px solid #4f5ee8; background: #eef1ff; border-radius: 10px 8px 10px 8px; }}
  .oo-todo {{ display: flex; align-items: baseline; gap: 8px; margin: 0.45em 0; }}
  .oo-todo.is-checked span {{ text-decoration: line-through; color: #7c8296; }}
  pre {{ margin: 1em 0; padding: 14px 16px; border-radius: 10px; background: #f6f7fb; border: 1px solid #e5e7f0; overflow-x: auto; font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 13px; line-height: 1.6; }}
  table {{ width: 100%; border-collapse: collapse; margin: 1em 0; font-size: inherit; }}
  td {{ border: 1px solid #d3d7e5; padding: 8px 10px; vertical-align: top; }}
  hr {{ border: 0; border-top: 1px solid #e5e7f0; margin: 1.5em 0; }}
  .oo-formula {{ margin: 1em 0; padding: 14px 18px; border: 1px solid #e5e7f0; border-radius: 12px 8px 12px 8px; background: #f8f9fe; text-align: center; font-family: Georgia, "Times New Roman", serif; font-size: 17px; }}
  .oo-toc {{ margin: 1em 0; padding: 14px 18px; border: 1px solid #e5e7f0; border-radius: 14px 8px 14px 8px; background: #f7f8fc; }}
  .oo-toc h4 {{ margin: 0 0 8px; font-size: 13px; color: #4a4f61; }}
  .oo-toc ul {{ margin: 0; padding-left: 18px; }}
  .oo-countdown {{ margin: 1em 0; padding: 14px 18px; border: 1px solid #d5daf9; border-radius: 14px 8px 14px 8px; background: #eef1ff; }}
  .oo-signature {{ margin: 1.2em 0; padding: 14px 16px; border: 1px solid #e2e8f0; border-radius: 12px; background: #f8fafc; }}
  .oo-signature__head {{ display: flex; align-items: center; gap: 10px; margin-bottom: 10px; font-size: 13px; color: #334155; }}
  .oo-signature__badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; background: #e0e7ff; color: #4338ca; font-size: 11px; font-weight: 600; }}
  .oo-signature__pad {{ background: #fff; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 6px; }}
  .oo-signature__pad svg {{ display: block; width: 100%; max-width: 480px; height: auto; margin: 0 auto; }}
  .oo-control {{ display: inline-flex; align-items: center; gap: 8px; margin: 0.6em 0; padding: 6px 12px; border: 1px solid #e2e8f0; border-radius: 8px; background: #f8fafc; font-size: 13px; }}
  article {{ display: flow-root; }}
  .oo-shape {{ margin: 1em 0; break-inside: avoid; }}
  .oo-shape svg {{ max-width: 100%; height: auto; vertical-align: middle; }}
  .oo-attachment {{ margin: 0.8em 0; padding: 10px 14px; border: 1px solid #e5e7f0; border-radius: 10px; background: #f7f8fc; font-size: 13px; }}
  .oo-notes {{ margin-top: 28px; padding-top: 14px; border-top: 1px solid #e5e7f0; font-size: 13px; color: #4a4f61; }}
  {enclosure_css}{tab_css}@media print {{ body {{ background: #fff; padding: 0; }} article {{ border: 0; box-shadow: none; padding: 0; max-width: none; }} }}
</style>
</head>
<body>
<article>
{body}</article>
</body>
</html>
"#
    )
}

/// Export a canonical [`DocumentModel`] to clean plain text.
pub fn export_plain_text(document: &DocumentModel) -> String {
    let block_map: HashMap<&str, &DocumentBlock> = document
        .blocks
        .iter()
        .map(|block| (block.id.as_str(), block))
        .collect();
    let mut lines = Vec::new();
    let lists = positions(document);
    for root_id in &document.root {
        if let Some(block) = block_map.get(root_id.as_str()) {
            collect_plain_text(block, &block_map, document, &lists, &mut lines);
        }
    }
    if lines.is_empty() {
        String::new()
    } else {
        format!("{}\n", lines.join("\n"))
    }
}

fn push_blank_line(out: &mut String) {
    if !out.is_empty() && !out.ends_with("\n\n") {
        if !out.ends_with('\n') {
            out.push('\n');
        }
        out.push('\n');
    }
}

fn render_markdown_block(
    block: &DocumentBlock,
    block_map: &HashMap<&str, &DocumentBlock>,
    document: &DocumentModel,
    lists: &HashMap<&str, ListPosition<'_>>,
    out: &mut String,
    depth: usize,
) {
    match &block.kind {
        DocumentBlockKind::Heading { level } => {
            push_blank_line(out);
            // Markdown has six native levels. Preserve deeper headings as accessible HTML.
            if *level > 6 {
                let inner = block
                    .content
                    .as_ref()
                    .map(|rt| aligned_text_to_html(rt, block.presentation.text_alignment))
                    .unwrap_or_default();
                render_heading(block, *level, "", &inner, out);
                out.push('\n');
            } else {
                let hashes = "#".repeat(*level as usize);
                let text = block
                    .content
                    .as_ref()
                    .map(rich_text_to_markdown)
                    .unwrap_or_default();
                let _ = writeln!(out, "{hashes} {text}\n");
            }
        }
        DocumentBlockKind::Quote => {
            push_blank_line(out);
            let text = block
                .content
                .as_ref()
                .map(rich_text_to_markdown)
                .unwrap_or_default();
            for line in text.split('\n') {
                let _ = writeln!(out, "> {line}");
            }
            out.push('\n');
        }
        DocumentBlockKind::Callout => {
            push_blank_line(out);
            let text = block
                .content
                .as_ref()
                .map(rich_text_to_markdown)
                .unwrap_or_default();
            out.push_str("> [!NOTE]\n");
            for line in text.split('\n') {
                let _ = writeln!(out, "> {line}");
            }
            out.push('\n');
        }
        DocumentBlockKind::Code => {
            push_blank_line(out);
            let lang = match &block.data {
                BlockData::Code(cfg) if cfg.language != "plainText" => cfg.language.as_str(),
                _ => "",
            };
            let code = block
                .content
                .as_ref()
                .map(|rt| rt.text.as_str())
                .unwrap_or("");
            let _ = writeln!(out, "```{lang}\n{code}\n```\n");
        }
        DocumentBlockKind::Todo => {
            let checked = matches!(&block.data, BlockData::Todo(todo) if todo.checked);
            let mark = if checked { "x" } else { " " };
            let text = block
                .content
                .as_ref()
                .map(rich_text_to_markdown)
                .unwrap_or_default();
            let indent = "  ".repeat(depth);
            let _ = writeln!(out, "{indent}- [{mark}] {text}");
        }
        DocumentBlockKind::Divider => {
            push_blank_line(out);
            out.push_str("---\n\n");
        }
        DocumentBlockKind::Link => {
            push_blank_line(out);
            let url = match &block.data {
                BlockData::Link(link) => link.url.as_str(),
                _ => "",
            };
            let label = block
                .content
                .as_ref()
                .map(|rt| rt.text.trim())
                .filter(|s| !s.is_empty())
                .unwrap_or(url);
            let _ = writeln!(out, "[{label}]({url})\n");
        }
        DocumentBlockKind::Image => {
            push_blank_line(out);
            if let BlockData::Image(image) = &block.data {
                let alt = if !image.caption.trim().is_empty() {
                    image.caption.trim()
                } else if !image.alt.trim().is_empty() {
                    image.alt.trim()
                } else {
                    "image"
                };
                let _ = writeln!(out, "![{alt}](asset:{})\n", image.asset_id);
            }
        }
        DocumentBlockKind::Attachment => {
            push_blank_line(out);
            if let BlockData::Attachment(file) = &block.data {
                let _ = writeln!(out, "📎 [{}](asset:{})\n", file.file_name, file.asset_id);
            }
        }
        DocumentBlockKind::Table => {
            push_blank_line(out);
            if let BlockData::Table(table) = &block.data {
                append_markdown_table(out, table);
                out.push('\n');
            }
        }
        DocumentBlockKind::Extension { type_id } => {
            push_blank_line(out);
            if let BlockData::Extension(ext) = &block.data {
                match type_id.as_str() {
                    "oo.formula" => {
                        let latex = ext.raw.get("latex").and_then(|v| v.as_str()).unwrap_or("");
                        let _ = writeln!(out, "$$\n{latex}\n$$\n");
                    }
                    "oo.toc" => {
                        let toc = TocSettings::from_raw(&ext.raw);
                        let _ = writeln!(out, "## {}\n", escape_html(&toc.title));
                        for item in toc.items(document) {
                            let indent = "  ".repeat(toc.depth(item.level));
                            let _ = writeln!(out, "{indent}- {}", escape_html(&item.text));
                        }
                        out.push('\n');
                    }
                    "oo.countdown" => {
                        let title = ext
                            .raw
                            .get("title")
                            .and_then(|v| v.as_str())
                            .unwrap_or("倒计时");
                        let date = ext
                            .raw
                            .get("targetDate")
                            .and_then(|v| v.as_str())
                            .unwrap_or("");
                        let _ = writeln!(out, "> ⏱ **{title}** — 目标日期：{date}\n");
                    }
                    "oo.signature" => {
                        let signer = ext
                            .raw
                            .get("signer")
                            .and_then(|v| v.as_str())
                            .filter(|s| !s.trim().is_empty())
                            .unwrap_or("签署人");
                        let date = ext
                            .raw
                            .get("signedAt")
                            .and_then(|v| v.as_str())
                            .unwrap_or("");
                        let _ = writeln!(
                            out,
                            "> ✍ **电子签名** · 签署人：{signer} · 签署日期：{date}\n"
                        );
                    }
                    "oo.control" => {
                        let label = ext
                            .raw
                            .get("label")
                            .and_then(|v| v.as_str())
                            .unwrap_or("文档控件");
                        let value = ext.raw.get("value").and_then(|v| v.as_str()).unwrap_or("");
                        let rendered = ext
                            .prompt_formatting()
                            .ok()
                            .flatten()
                            .map(|r| rich_text_to_markdown(&r));
                        let _ = writeln!(
                            out,
                            "> **[{label}]** {}\n",
                            rendered.as_deref().unwrap_or(value)
                        );
                    }
                    "oo.shape" => {
                        let label = ext
                            .raw
                            .get("label")
                            .and_then(|v| v.as_str())
                            .unwrap_or("流程节点");
                        let _ = writeln!(out, "> ▭ {}\n", label.replace('\n', "\n> "));
                    }
                    _ => {}
                }
            }
        }
        DocumentBlockKind::Paragraph => {
            let text = block
                .content
                .as_ref()
                .map(rich_text_to_markdown)
                .unwrap_or_default();
            if let Some(list) = &block.presentation.list {
                let indent = "  ".repeat(list.level as usize + depth);
                // Keep native Markdown list syntax for default markers. For
                // other styles preserve the visible label and hard line break.
                let pos = lists[block.id.as_str()];
                if list.marker.is_some() || list.levels.is_some() {
                    let _ = writeln!(out, "{indent}{} {text}  ", pos.label());
                } else if list.kind == ListKind::Ordered {
                    let _ = writeln!(out, "{indent}{}. {text}", pos.ordinal);
                } else {
                    let _ = writeln!(out, "{indent}- {text}");
                }
            } else {
                push_blank_line(out);
                if !text.is_empty() {
                    let _ = writeln!(out, "{text}\n");
                }
            }
        }
        DocumentBlockKind::Page
        | DocumentBlockKind::Columns
        | DocumentBlockKind::Column
        | DocumentBlockKind::Unknown { .. } => {
            if let Some(content) = &block.content {
                let text = rich_text_to_markdown(content);
                if !text.is_empty() {
                    push_blank_line(out);
                    let _ = writeln!(out, "{text}\n");
                }
            }
        }
    }

    for child_id in &block.children {
        if let Some(child) = block_map.get(child_id.as_str()) {
            render_markdown_block(child, block_map, document, lists, out, depth + 1);
        }
    }
}

// Formats without embedded media expose accessible labels. Expand only text
// scalars, never marker-like characters in a link, font name or HTML attribute.
fn cell_text(cell: &oo_schema::TableCell, markdown: bool) -> std::borrow::Cow<'_, RichText> {
    use std::borrow::Cow;
    if cell.images.is_empty() {
        return Cow::Borrowed(&cell.content);
    }
    let mut images = cell.images.iter();
    let mut text = String::new();
    let mut boundaries = Vec::new();
    let mut offset = 0;
    for ch in cell.content.text.chars() {
        boundaries.push(offset);
        if ch == '\u{fffc}' {
            if let Some(image) = images.next() {
                let label = if image.alt.is_empty() {
                    "[图片]".to_owned()
                } else {
                    format!("[图片：{}]", image.alt)
                };
                let from = text.len();
                for c in label.chars() {
                    if markdown && c.is_ascii_punctuation() {
                        let _ = write!(text, "&#{};", c as u32);
                    } else {
                        text.push(c);
                    }
                }
                offset += text[from..].chars().count();
                continue;
            }
        }
        text.push(ch);
        offset += 1;
    }
    boundaries.push(offset);
    let mut runs = cell.content.runs.clone();
    for run in &mut runs {
        run.start = boundaries[run.start];
        run.end = boundaries[run.end];
    }
    Cow::Owned(RichText { text, runs })
}

fn append_markdown_table(out: &mut String, table: &TableBlock) {
    let col_count = table.columns.len();
    if col_count == 0 || table.rows.is_empty() {
        return;
    }
    for (row_idx, row) in table.rows.iter().enumerate() {
        out.push('|');
        for col_idx in 0..col_count {
            let cell_text = row
                .cells
                .get(col_idx)
                .map(|cell| {
                    rich_text_to_markdown(&cell_text(cell, true))
                        .replace('|', "\\|")
                        .replace('\n', "<br>")
                })
                .unwrap_or_default();
            let _ = write!(out, " {cell_text} |");
        }
        out.push('\n');
        if row_idx == 0 {
            out.push('|');
            for _ in 0..col_count {
                out.push_str(" --- |");
            }
            out.push('\n');
        }
    }
}

fn append_markdown_notes(out: &mut String, title: &str, notes: &[oo_schema::DocumentNote]) {
    if notes.is_empty() {
        return;
    }
    push_blank_line(out);
    let _ = writeln!(out, "---\n\n### {title}\n");
    for (idx, note) in notes.iter().enumerate() {
        let text = note
            .content
            .iter()
            .map(rich_text_to_markdown)
            .collect::<Vec<_>>()
            .join(" ");
        let _ = writeln!(out, "{}. {text}", idx + 1);
    }
    out.push('\n');
}

fn rich_text_to_markdown(rt: &RichText) -> String {
    if rt.text.is_empty() {
        return String::new();
    }
    let chars: Vec<char> = rt.text.chars().collect();
    let segments = slice_styled_segments(&chars, &rt.runs);
    let mut out = String::new();
    for (seg, style) in segments {
        if seg.is_empty() {
            continue;
        }
        let mut piece = seg;
        if let Some(style) = style {
            if let Some(caps) = style.font_caps {
                piece = format!(r#"<span style="{}">{piece}</span>"#, caps_css(caps));
            }
            if style.bold && style.italic {
                piece = format!("***{piece}***");
            } else if style.bold {
                piece = format!("**{piece}**");
            } else if style.italic {
                piece = format!("*{piece}*");
            }
            if style.strikethrough {
                piece = strike_markup(piece, style.double_strike, true);
            }
            if style.underline {
                piece = underline_markup(
                    piece,
                    style.underline_style,
                    style.underline_color.as_deref(),
                );
            }
            match style.vertical_align {
                Some(VerticalAlign::Superscript) => piece = format!("<sup>{piece}</sup>"),
                Some(VerticalAlign::Subscript) => piece = format!("<sub>{piece}</sub>"),
                _ => {}
            }
            if let Some(link) = &style.link {
                match link {
                    InlineLink::External { url } => piece = format!("[{piece}]({url})"),
                    InlineLink::Reference { target_id } => {
                        piece = format!("[{piece}](#{target_id})")
                    }
                }
            }
        }
        out.push_str(&piece);
    }
    out
}

fn caps_css(caps: oo_schema::FontCaps) -> &'static str {
    match caps {
        oo_schema::FontCaps::AllCaps => "text-transform:uppercase",
        oo_schema::FontCaps::SmallCaps => "font-variant-caps:small-caps",
    }
}

fn strike_markup(piece: String, double: bool, markdown: bool) -> String {
    if double {
        format!(r#"<s style="text-decoration-style:double">{piece}</s>"#)
    } else if markdown {
        format!("~~{piece}~~")
    } else {
        format!("<s>{piece}</s>")
    }
}

fn underline_markup(
    piece: String,
    style: Option<oo_schema::UnderlineStyle>,
    color: Option<&str>,
) -> String {
    let color = color.filter(|c| oo_schema::Color::new(*c).is_ok());
    let ink = color.map_or(String::new(), |c| format!("text-decoration-color:{c};"));
    let pattern = color.unwrap_or("currentColor");
    use oo_schema::UnderlineStyle;
    let line = match style {
        Some(UnderlineStyle::Thick) => {
            return format!(
                r#"<u data-underline-style="thick" style="{ink}text-decoration-thickness:0.14em">{piece}</u>"#
            )
        }
        Some(UnderlineStyle::DotDash | UnderlineStyle::DotDotDash) => {
            // Native CSS text-decoration cannot represent the two compound patterns.
            let (name, stops) = if style == Some(UnderlineStyle::DotDash) {
                ("dotDash", "currentColor 0 7px,transparent 7px 10px,currentColor 10px 12px,transparent 12px 15px")
            } else {
                ("dotDotDash", "currentColor 0 6px,transparent 6px 8px,currentColor 8px 10px,transparent 10px 12px,currentColor 12px 14px,transparent 14px 16px")
            };
            let stops = stops.replace("currentColor", pattern);
            return format!(
                r#"<u data-underline-style="{name}" style="{ink}text-decoration-line:none;background:repeating-linear-gradient(90deg,{stops}) left bottom/100% max(1px,0.07em) no-repeat;box-decoration-break:clone">{piece}</u>"#
            );
        }
        Some(UnderlineStyle::Double) => "double",
        Some(UnderlineStyle::Dotted) => "dotted",
        Some(UnderlineStyle::Dashed) => "dashed",
        Some(UnderlineStyle::Wavy) => "wavy",
        Some(UnderlineStyle::DoubleWavy) => {
            return format!(
                r#"<u data-underline-style="doubleWavy" style="{ink}text-decoration-style:wavy;text-underline-offset:0.08em"><span style="text-decoration:underline wavy {pattern};text-underline-offset:0.29em">{piece}</span></u>"#
            )
        }
        _ => "solid",
    };
    if line == "solid" && color.is_none() {
        format!("<u>{piece}</u>")
    } else {
        format!("<u style=\"{ink}text-decoration-style:{line}\">{piece}</u>")
    }
}

fn render_heading(
    block: &DocumentBlock,
    level: u8,
    align_style: &str,
    inner: &str,
    out: &mut String,
) {
    let lvl = level.clamp(1, 6);
    let depth = match block.effective_outline_level() {
        None => r#" role="presentation""#.to_owned(),
        Some(nav) if nav != level || level > 6 => format!(r#" role="heading" aria-level="{nav}""#),
        _ => String::new(),
    };
    let _ = writeln!(
        out,
        "<h{lvl}{depth} id=\"{}\"{align_style}>{inner}</h{lvl}>",
        escape_html(&block.id)
    );
}

fn render_html_block(
    block: &DocumentBlock,
    block_map: &HashMap<&str, &DocumentBlock>,
    document: &DocumentModel,
    lists: &HashMap<&str, ListPosition<'_>>,
    grid: Option<oo_schema::DocumentGrid>,
    out: &mut String,
) {
    let align = match block.presentation.align {
        BlockAlignment::Center => "text-align:center",
        BlockAlignment::Right => "text-align:right",
        BlockAlignment::Justify => "text-align:justify",
        BlockAlignment::Left => "",
    };
    let p = &block.presentation;
    let mut layout = String::new();
    match p.line_height {
        oo_schema::LineHeight::Multiple(v) if v != 1.0 => {
            let _ = write!(layout, "line-height:{v};");
        }
        oo_schema::LineHeight::Absolute { rule, twips } => {
            let pt = f32::from(twips) / 20.0;
            match rule {
                oo_schema::LineRule::Exact => {
                    let _ = write!(layout, "line-height:{pt}pt;");
                }
                oo_schema::LineRule::AtLeast => {
                    let _ = write!(layout, "line-height:max(1.2em,{pt}pt);");
                }
            }
        }
        _ => {}
    }
    if let Some(space) = grid.and_then(|g| g.char_space) {
        let _ = write!(
            layout,
            "--doc-grid-spacing:{}pt;letter-spacing:var(--doc-grid-spacing);",
            space as f32 / 4096.
        );
    }
    if let Some(pitch) = grid
        .and_then(|g| g.line_pitch_twips)
        .filter(|_| p.snap_to_grid != Some(false))
    {
        let step = f32::from(pitch) / 20.;
        match p.line_height {
            oo_schema::LineHeight::Multiple(n) => {
                let _ = write!(layout, "line-height:calc(round(up,1em,{step}pt) * {n});");
            }
            oo_schema::LineHeight::Absolute {
                rule: oo_schema::LineRule::AtLeast,
                twips,
            } => {
                let _ = write!(
                    layout,
                    "line-height:round(up,max(1.2em,{}pt),{step}pt);",
                    f32::from(twips) / 20.
                );
            }
            _ => {}
        }
    }
    if p.keep_next == Some(true) {
        layout.push_str("break-after:avoid;");
    }
    if p.keep_lines {
        layout.push_str("break-inside:avoid;");
    }
    if p.widow_control == Some(true) {
        layout.push_str("orphans:2;widows:2;");
    }
    if p.kinsoku == Some(true) {
        layout.push_str("line-break:strict;");
    }
    if p.wrap_latin == Some(true) {
        layout.push_str("word-break:break-all;");
    }
    for (side, value) in [("left", p.indent_start), ("right", p.indent_end)] {
        if value != 0.0 {
            let _ = write!(layout, "margin-{side}:{}px;", value * 24.);
        }
    }
    if p.first_line_indent != p.hanging_indent {
        let _ = write!(
            layout,
            "text-indent:{}em;",
            p.first_line_indent - p.hanging_indent
        );
    }
    if p.word_break && p.align == BlockAlignment::Justify {
        layout.push_str("text-align-last:justify;word-break:break-all;");
    }
    for (side, gap) in [("top", p.spacing_before), ("bottom", p.spacing_after)] {
        use oo_schema::{ParagraphSpacing::*, SpacingRule::*};
        match gap {
            Pixels(0.) => continue,
            Pixels(n) => write!(layout, "margin-{side}:{n}px;"),
            Relative(LineHundredths(n)) => {
                write!(layout, "margin-{side}:{}lh;", f32::from(n) / 100.)
            }
            Relative(Auto) => write!(layout, "margin-{side}:0.5em;"),
        }
        .unwrap();
    }
    let align_style = if align.is_empty() && layout.is_empty() {
        String::new()
    } else {
        format!(r#" style="{layout}{align}""#)
    };

    let text_html = || {
        block
            .content
            .as_ref()
            .map(|rt| {
                if !rt.text.contains('\t') {
                    return aligned_text_to_html(rt, p.text_alignment);
                }
                let interval = document
                    .page_semantics
                    .default_tab_stop_twips
                    .unwrap_or(420);
                tabs::render(rt, p, interval)
            })
            .unwrap_or_default()
    };

    // The navigation target can be a list, quote or other text block.
    // Leave its visual markup untouched, including nested inline styles.
    let navigation = block.effective_outline_level().filter(|_| {
        block.content.is_some() && !matches!(block.kind, DocumentBlockKind::Heading { .. })
    });
    if let Some(level) = navigation {
        let _ = write!(
            out,
            r#"<div id="{}" role="heading" aria-level="{level}">"#,
            escape_html(&block.id)
        );
    }
    match &block.kind {
        DocumentBlockKind::Heading { level } => {
            render_heading(block, *level, &align_style, &text_html(), out);
        }
        DocumentBlockKind::Quote => {
            let inner = text_html();
            let _ = writeln!(out, "<blockquote{align_style}>{inner}</blockquote>");
        }
        DocumentBlockKind::Callout => {
            let inner = text_html();
            let _ = writeln!(out, "<div class=\"oo-callout\"{align_style}>{inner}</div>");
        }
        DocumentBlockKind::Code => {
            let code = block
                .content
                .as_ref()
                .map(|rt| escape_html(&rt.text))
                .unwrap_or_default();
            let _ = writeln!(out, "<pre><code>{code}</code></pre>");
        }
        DocumentBlockKind::Todo => {
            let checked = matches!(&block.data, BlockData::Todo(todo) if todo.checked);
            let inner = text_html();
            let cls = if checked {
                "oo-todo is-checked"
            } else {
                "oo-todo"
            };
            let box_char = if checked { "☑" } else { "☐" };
            let _ = writeln!(
                out,
                "<div class=\"{cls}\"><strong>{box_char}</strong><span>{inner}</span></div>"
            );
        }
        DocumentBlockKind::Divider => {
            out.push_str("<hr />\n");
        }
        DocumentBlockKind::Link => {
            let url = match &block.data {
                BlockData::Link(link) => link.url.as_str(),
                _ => "",
            };
            let label = block
                .content
                .as_ref()
                .map(|rt| rt.text.trim())
                .filter(|s| !s.is_empty())
                .unwrap_or(url);
            let _ = writeln!(
                out,
                "<p><a href=\"{}\" target=\"_blank\" rel=\"noopener noreferrer\">{}</a></p>",
                escape_html(url),
                escape_html(label)
            );
        }
        DocumentBlockKind::Image => {
            if let BlockData::Image(image) = &block.data {
                let caption = if !image.caption.trim().is_empty() {
                    image.caption.trim()
                } else {
                    image.alt.trim()
                };
                let _ =
                    writeln!(
                    out,
                    "<figure class=\"oo-attachment\"><figcaption>[图片] {}</figcaption></figure>",
                    escape_html(if caption.is_empty() { &image.asset_id } else { caption })
                );
            }
        }
        DocumentBlockKind::Attachment => {
            if let BlockData::Attachment(file) = &block.data {
                let _ = writeln!(
                    out,
                    "<div class=\"oo-attachment\">📎 {} ({} B)</div>",
                    escape_html(&file.file_name),
                    file.size
                );
            }
        }
        DocumentBlockKind::Table => {
            if let BlockData::Table(table) = &block.data {
                out.push_str("<table><tbody>\n");
                for row in &table.rows {
                    out.push_str("<tr>");
                    for cell in &row.cells {
                        let inner = rich_text_to_html(&cell_text(cell, false));
                        let bg = cell
                            .style
                            .fill_color
                            .as_deref()
                            .map(|c| format!(" style=\"background:{}\"", escape_html(c)))
                            .unwrap_or_default();
                        let _ = write!(out, "<td{bg}>{inner}</td>");
                    }
                    out.push_str("</tr>\n");
                }
                out.push_str("</tbody></table>\n");
            }
        }
        DocumentBlockKind::Extension { type_id } => {
            if let BlockData::Extension(ext) = &block.data {
                match type_id.as_str() {
                    "oo.formula" => {
                        let latex = ext.raw.get("latex").and_then(|v| v.as_str()).unwrap_or("");
                        let _ = writeln!(
                            out,
                            "<div class=\"oo-formula\"><code>{}</code></div>",
                            escape_html(latex)
                        );
                    }
                    "oo.toc" => {
                        let toc = TocSettings::from_raw(&ext.raw);
                        let _ = write!(
                            out,
                            "<nav class=\"oo-toc\"{}><h4>{}</h4><ul>",
                            toc.font
                                .as_ref()
                                .map(|font| format!(" style=\"font-family:'{font}'\""))
                                .unwrap_or_default(),
                            escape_html(&toc.title)
                        );
                        for item in toc.items(document) {
                            let pad = toc.depth(item.level) * 16;
                            let _ = write!(
                                out,
                                "<li style=\"margin-left:{pad}px\"><a href=\"#{}\">{}</a></li>",
                                escape_html(&item.block_id),
                                escape_html(&item.text)
                            );
                        }
                        out.push_str("</ul></nav>\n");
                    }
                    "oo.countdown" => {
                        let title = ext
                            .raw
                            .get("title")
                            .and_then(|v| v.as_str())
                            .unwrap_or("倒计时");
                        let date = ext
                            .raw
                            .get("targetDate")
                            .and_then(|v| v.as_str())
                            .unwrap_or("");
                        let _ = writeln!(
                            out,
                            "<div class=\"oo-countdown\"><strong>⏱ {}</strong> · 目标日期：{}</div>",
                            escape_html(title),
                            escape_html(date)
                        );
                    }
                    "oo.signature" => {
                        let signer = ext
                            .raw
                            .get("signer")
                            .and_then(|v| v.as_str())
                            .filter(|s| !s.trim().is_empty())
                            .unwrap_or("签署人");
                        let date = ext
                            .raw
                            .get("signedAt")
                            .and_then(|v| v.as_str())
                            .unwrap_or("");
                        let ink = ext
                            .raw
                            .get("inkColor")
                            .and_then(|v| v.as_str())
                            .filter(|c| is_safe_css_color(c))
                            .unwrap_or("#111827");
                        let stroke_width = ext
                            .raw
                            .get("strokeWidth")
                            .and_then(|v| v.as_f64())
                            .map(|w| w.clamp(1.2, 8.0))
                            .unwrap_or(2.6);
                        let strokes: Vec<String> = ext
                            .raw
                            .get("strokes")
                            .and_then(|v| v.as_array())
                            .map(|arr| {
                                arr.iter()
                                    .filter_map(|v| v.as_str())
                                    .map(sanitize_svg_path)
                                    .filter(|s| !s.is_empty())
                                    .collect()
                            })
                            .unwrap_or_default();
                        let (vw, vh) = ext
                            .raw
                            .get("viewBox")
                            .and_then(|v| v.as_array())
                            .and_then(|a| Some((a.first()?.as_f64()?, a.get(1)?.as_f64()?)))
                            .filter(|(w, h)| *w > 10.0 && *h > 10.0)
                            .unwrap_or((320.0, 88.0));
                        let paths_html = if strokes.is_empty() {
                            format!(
                                "<text x=\"{}\" y=\"{}\" text-anchor=\"middle\" fill=\"#64748b\" font-size=\"15\">{}</text>",
                                vw / 2.0,
                                vh * 0.56,
                                escape_html(signer)
                            )
                        } else {
                            strokes
                                .iter()
                                .map(|d| {
                                    format!(
                                        "<path d=\"{}\" fill=\"none\" stroke=\"{}\" stroke-width=\"{stroke_width}\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/>",
                                        escape_html(d),
                                        escape_html(ink)
                                    )
                                })
                                .collect::<String>()
                        };
                        let _ = writeln!(
                            out,
                            "<div class=\"oo-signature\"><div class=\"oo-signature__head\"><span class=\"oo-signature__badge\">电子签名</span><strong>{}</strong><span>签署日期：{}</span></div><div class=\"oo-signature__pad\"><svg viewBox=\"0 0 {vw} {vh}\" xmlns=\"http://www.w3.org/2000/svg\">{paths_html}</svg></div></div>",
                            escape_html(signer),
                            escape_html(date)
                        );
                    }
                    "oo.control" => {
                        let label = ext
                            .raw
                            .get("label")
                            .and_then(|v| v.as_str())
                            .unwrap_or("文档控件");
                        let value = ext.raw.get("value").and_then(|v| v.as_str()).unwrap_or("");
                        let _ = writeln!(
                            out,
                            "<div class=\"oo-control\"><strong>{}</strong><span>{}</span></div>",
                            escape_html(label),
                            ext.prompt_formatting()
                                .ok()
                                .flatten()
                                .map(|r| rich_text_to_html(&r))
                                .unwrap_or_else(|| escape_html(value))
                        );
                    }
                    "oo.shape" => {
                        let shape = crate::shape::Shape::from_raw(&ext.raw);
                        let linked = shape.action_url.is_some();
                        if let Some(url) = &shape.action_url {
                            let _ = write!(
                                out,
                                r#"<a href="{}" target="_blank" rel="noopener noreferrer">"#,
                                escape_html(url)
                            );
                        }
                        shape_html(out, shape);
                        if linked {
                            out.push_str("</a>");
                        }
                    }
                    _ => {}
                }
            }
        }
        DocumentBlockKind::Paragraph => {
            let inner = text_html();
            let style = block
                .presentation
                .named_style
                .as_ref()
                .and_then(|s| crate::quick_styles::QuickStyle::find(&s.name));
            let mut css = style.map(|s| s.css()).unwrap_or_default();
            css.push_str(&layout);
            if let Some(list) = &block.presentation.list {
                let pad = (list.level as usize + 1) * 20;
                let bullet = escape_html(&lists[block.id.as_str()].label());
                if let Some(l) = list.definition() {
                    let start = l.indent as f32 / 15.;
                    let width = f32::from(
                        l.text_indent
                            .max(l.tab.unwrap_or(0))
                            .saturating_sub(l.indent),
                    ) / 15.;
                    let gap = match l.suffix {
                        oo_schema::ListSuffix::Nothing => "0",
                        oo_schema::ListSuffix::Space => "0.3em",
                        _ => "0.5em",
                    };
                    let align = match l.align {
                        oo_schema::ListAlignment::Center => "center",
                        oo_schema::ListAlignment::Right => "right",
                        _ => "left",
                    };
                    let mut style=format!("display:inline-block;text-align:{align};min-width:{width}px;box-sizing:border-box;padding-right:{gap};");
                    if l.bold {
                        style.push_str("font-weight:bold;");
                    }
                    if l.italic {
                        style.push_str("font-style:italic;");
                    }
                    if let Some(color) = &l.color {
                        let _ = write!(style, "color:{color};");
                    }
                    if let Some(font) = &l.font {
                        let _ = write!(style, "font-family:'{font}';");
                    }
                    if let Some(size) = l.size_pt {
                        let _ = write!(style, "font-size:{size}pt;");
                    }
                    let _ = writeln!(
                        out,
                        r#"<p style="{css}display:flex;padding-left:{start}px"><span style="{style}">{bullet}</span><span>{inner}</span></p>"#
                    );
                } else {
                    let _ = write!(css, "padding-left:{pad}px;");
                    let _ = writeln!(out, "<p style=\"{css}\">{bullet} {inner}</p>");
                }
            } else if style.is_some() {
                let _ = writeln!(out, "<p style=\"{css}{align}\">{inner}</p>");
            } else {
                let _ = writeln!(out, "<p{align_style}>{inner}</p>");
            }
        }
        DocumentBlockKind::Page
        | DocumentBlockKind::Columns
        | DocumentBlockKind::Column
        | DocumentBlockKind::Unknown { .. } => {
            if block.content.is_some() {
                let _ = writeln!(out, "<p{align_style}>{}</p>", text_html());
            }
        }
    }

    if navigation.is_some() {
        out.push_str("</div>\n");
    }
    for child_id in &block.children {
        if let Some(child) = block_map.get(child_id.as_str()) {
            render_html_block(child, block_map, document, lists, grid, out);
        }
    }
}

fn append_html_notes(out: &mut String, title: &str, notes: &[oo_schema::DocumentNote]) {
    if notes.is_empty() {
        return;
    }
    let _ = writeln!(out, "<section class=\"oo-notes\"><h4>{title}</h4><ol>");
    for note in notes {
        let html = note
            .content
            .iter()
            .map(rich_text_to_html)
            .collect::<Vec<_>>()
            .join(" ");
        let _ = writeln!(out, "<li>{html}</li>");
    }
    out.push_str("</ol></section>\n");
}

// Keep in sync with typography/scriptFonts.ts. Never interpolate CSS delimiters
// from imported font names into a style declaration.
fn html_font_stack(family: &str) -> Option<String> {
    (!family.contains([';', '{', '}', '(', ')', '\\', '\n', '\r'])).then(|| escape_html(family))
}

fn western_html(text: &str, family: &str) -> String {
    let mut output = String::new();
    let mut start = 0;
    let mut western = false;
    for (offset, ch) in text.char_indices() {
        let next = match ch as u32 {
            0x300..=0x36f | 0xfe00..=0xfe0f => western,
            0x20..=0x2ff
            | 0x370..=0x52f
            | 0x1e00..=0x1fff
            | 0x2000..=0x206f
            | 0x20a0..=0x20cf
            | 0xfb00..=0xfb06 => true,
            _ => false,
        };
        if next == western {
            continue;
        }
        output.push_str(&escape_html(&text[start..offset]).replace('\n', "<br />"));
        if next {
            let _ = write!(output, r#"<span style="font-family:{family}">"#);
        } else {
            output.push_str("</span>");
        }
        western = next;
        start = offset;
    }
    output.push_str(&escape_html(&text[start..]).replace('\n', "<br />"));
    if western {
        output.push_str("</span>");
    }
    output
}

fn rich_text_to_html(rt: &RichText) -> String {
    aligned_text_to_html(rt, None)
}

fn aligned_text_to_html(rt: &RichText, alignment: Option<oo_schema::LineTextAlignment>) -> String {
    let chars: Vec<char> = rt.text.chars().collect();
    let segments = slice_styled_segments(&chars, &rt.runs);
    segments_html(
        segments.iter().map(|(s, style)| (s.as_str(), *style)),
        alignment,
    )
}

fn segments_html<'a>(
    segments: impl IntoIterator<Item = (&'a str, Option<&'a InlineStyle>)>,
    alignment: Option<oo_schema::LineTextAlignment>,
) -> String {
    use oo_schema::LineTextAlignment::*;
    let align = match alignment {
        Some(Top) => Some("top"),
        Some(Center) => Some("middle"),
        Some(Bottom) => Some("bottom"),
        Some(Baseline) => Some("baseline"),
        Some(Auto) | None => None,
    };
    let mut out = String::new();
    for (seg, style) in segments {
        if seg.is_empty() {
            continue;
        }
        let mut piece = escape_html(seg).replace('\n', "<br />");
        if let Some(style) = style {
            let mut css = Vec::new();
            if let Some(caps) = style.font_caps {
                css.push(caps_css(caps).into());
            }
            if let Some(alignment) = align {
                css.push(format!("vertical-align:{alignment}"));
            }
            if let Some(color) = &style.color {
                css.push(format!("color:{}", escape_html(color)));
            }
            if let Some(bg) = &style.highlight {
                css.push(format!("background:{}", escape_html(bg)));
            }
            if let Some(size) = style.font_size {
                css.push(format!("font-size:{size}pt"));
            }
            if style.snap_to_grid == Some(false) {
                css.push(format!(
                    "letter-spacing:{}px",
                    style.letter_spacing.unwrap_or_default()
                ));
            } else if let Some(spacing) = style.letter_spacing {
                css.push(format!("letter-spacing:{spacing}px;letter-spacing:calc({spacing}px + var(--doc-grid-spacing,0pt))"));
            }
            if let Some(scale) = style.char_scale.filter(|s| *s != 100) {
                css.push(format!("display:inline-block;max-width:100%;zoom:{}%;transform:scaleY({});transform-origin:left 80%",scale,100.0 / scale as f32));
            }
            if let Some(family) = style.font_family.as_deref().and_then(html_font_stack) {
                css.push(format!("font-family:{family}"));
            }
            if let Some(family) = style
                .western_font_family
                .as_deref()
                .and_then(html_font_stack)
            {
                piece = western_html(seg, &family);
            }
            if let Some(enclosure) = style.enclosure {
                let shape = match enclosure.shape {
                    oo_schema::EnclosureShape::Circle => "circle",
                    oo_schema::EnclosureShape::Square => "square",
                    oo_schema::EnclosureShape::Triangle => "triangle",
                    oo_schema::EnclosureShape::Diamond => "diamond",
                };
                let size = match enclosure.size {
                    oo_schema::EnclosureSize::Shrink => "shrink",
                    oo_schema::EnclosureSize::Enlarge => "enlarge",
                };
                let mut chars = seg.chars().peekable();
                piece.clear();
                while let Some(ch) = chars.next() {
                    if ch == '\n' {
                        piece.push_str("<br />");
                        continue;
                    }
                    if ch.is_whitespace() {
                        piece.push(ch);
                        continue;
                    }
                    let mut base = ch.to_string();
                    let pair = if enclosure.pair && chars.peek().is_some_and(char::is_ascii_digit) {
                        base.push(chars.next().unwrap());
                        " data-pair"
                    } else {
                        ""
                    };
                    let base = escape_html(&base);
                    let mut display = base.clone();
                    if let Some(reading) = &style.phonetic {
                        display = format!("<ruby>{base}<rt>{}</rt></ruby>", escape_html(reading));
                    }
                    let _ = write!(
                        piece,
                        r#"<span class="ab-enclosure" data-enclosure="{shape}" data-enclosure-size="{size}" data-enclosure-base="{base}"><span class="ab-enclosure-text"{pair}>{display}</span></span>"#
                    );
                }
            } else if let Some(reading) = &style.phonetic {
                let rt = escape_html(reading);
                piece = seg
                    .chars()
                    .map(|ch| match ch {
                        '\n' => "<br />".into(),
                        c if c.is_whitespace() => c.to_string(),
                        c => format!("<ruby>{}<rt>{rt}</rt></ruby>", escape_html(&c.to_string())),
                    })
                    .collect();
            }
            if style.bold {
                piece = format!("<strong>{piece}</strong>");
            }
            if style.italic {
                piece = format!("<em>{piece}</em>");
            }
            if style.underline {
                piece = underline_markup(
                    piece,
                    style.underline_style,
                    style.underline_color.as_deref(),
                );
            }
            if style.strikethrough {
                piece = strike_markup(piece, style.double_strike, false);
            }
            match style.vertical_align {
                Some(VerticalAlign::Superscript) => piece = format!("<sup>{piece}</sup>"),
                Some(VerticalAlign::Subscript) => piece = format!("<sub>{piece}</sub>"),
                _ => {}
            }
            if !css.is_empty() {
                piece = format!("<span style=\"{}\">{piece}</span>", css.join(";"));
            }
            if let Some(fill) = &style.shading {
                piece = format!(
                    r#"<span data-shading="true" style="background-color:{}">{piece}</span>"#,
                    escape_html(fill)
                );
            }
            if let Some(link) = &style.link {
                match link {
                    InlineLink::External { url } => {
                        piece = format!(
                            "<a href=\"{}\" target=\"_blank\" rel=\"noopener noreferrer\">{piece}</a>",
                            escape_html(url)
                        );
                    }
                    InlineLink::Reference { target_id } => {
                        piece = format!("<a href=\"#{}\">{piece}</a>", escape_html(target_id));
                    }
                }
            }
        }
        if let Some(css) = align.filter(|_| style.is_none()) {
            let _ = write!(out, r#"<span style="vertical-align:{css}">{piece}</span>"#);
        } else {
            out.push_str(&piece);
        }
    }
    out
}

fn collect_plain_text(
    block: &DocumentBlock,
    block_map: &HashMap<&str, &DocumentBlock>,
    document: &DocumentModel,
    lists: &HashMap<&str, ListPosition<'_>>,
    lines: &mut Vec<String>,
) {
    match &block.data {
        BlockData::Table(table) => {
            for row in &table.rows {
                let row_text = row
                    .cells
                    .iter()
                    .map(|cell| cell_text(cell, false).text.trim().to_owned())
                    .collect::<Vec<_>>()
                    .join("\t");
                if !row_text.trim().is_empty() {
                    lines.push(row_text);
                }
            }
        }
        BlockData::Attachment(file) => lines.push(format!("[附件] {}", file.file_name)),
        BlockData::Image(image) => {
            if !image.caption.trim().is_empty() {
                lines.push(format!("[图片] {}", image.caption.trim()));
            }
        }
        BlockData::Extension(ext) => match ext.type_id.as_str() {
            "oo.formula" => {
                if let Some(latex) = ext.raw.get("latex").and_then(|v| v.as_str()) {
                    lines.push(format!("[公式] {latex}"));
                }
            }
            "oo.toc" => {
                let toc = TocSettings::from_raw(&ext.raw);
                lines.push(toc.title.clone());
                for item in toc.items(document) {
                    lines.push(format!(
                        "{}{}",
                        "  ".repeat(toc.depth(item.level)),
                        item.text
                    ));
                }
            }
            "oo.countdown" => {
                let title = ext
                    .raw
                    .get("title")
                    .and_then(|v| v.as_str())
                    .unwrap_or("倒计时");
                let date = ext
                    .raw
                    .get("targetDate")
                    .and_then(|v| v.as_str())
                    .unwrap_or("");
                lines.push(format!("[倒计时] {title} {date}"));
            }
            "oo.signature" => {
                let signer = ext
                    .raw
                    .get("signer")
                    .and_then(|v| v.as_str())
                    .filter(|s| !s.trim().is_empty())
                    .unwrap_or("签署人");
                let date = ext
                    .raw
                    .get("signedAt")
                    .and_then(|v| v.as_str())
                    .unwrap_or("");
                lines.push(format!("[电子签名] 签署人：{signer} · 日期：{date}"));
            }
            "oo.control" => {
                let label = ext
                    .raw
                    .get("label")
                    .and_then(|v| v.as_str())
                    .unwrap_or("文档控件");
                let value = ext.raw.get("value").and_then(|v| v.as_str()).unwrap_or("");
                lines.push(format!("[{label}] {value}"));
            }
            "oo.shape" => {
                let label = ext
                    .raw
                    .get("label")
                    .and_then(|v| v.as_str())
                    .unwrap_or("流程节点");
                let kind = if ext.raw["textBox"] == true {
                    "文本框"
                } else {
                    "图形"
                };
                lines.push(format!("[{kind}] {label}"));
            }
            _ => {}
        },
        _ => {
            if matches!(block.kind, DocumentBlockKind::Divider) {
                lines.push("--------".into());
            } else if let Some(content) = &block.content {
                if let Some(position) = lists.get(block.id.as_str()) {
                    lines.push(format!(
                        "{}{} {}",
                        "  ".repeat(position.list.level as usize),
                        position.label(),
                        content.text
                    ));
                } else if !content.text.is_empty() {
                    lines.push(content.text.clone());
                }
            }
        }
    }
    for child_id in &block.children {
        if let Some(child) = block_map.get(child_id.as_str()) {
            collect_plain_text(child, block_map, document, lists, lines);
        }
    }
}

/// Resolved settings for an oo.toc extension. Its raw payload is open-ended,
/// so malformed optional presentation hints must not hide the document.
pub struct TocSettings {
    pub font: Option<String>,
    pub leader: &'static str,
    pub title: String,
    pub max_level: u8,
    pub indent: bool,
    pub show_page_numbers: bool,
}

impl TocSettings {
    pub fn from_raw(raw: &serde_json::Value) -> Self {
        Self {
            font: raw
                .get("font")
                .and_then(|v| v.as_str())
                .filter(|name| {
                    matches!(
                        *name,
                        "宋体"
                            | "黑体"
                            | "微软雅黑"
                            | "楷体"
                            | "仿宋"
                            | "Arial"
                            | "Times New Roman"
                    )
                })
                .map(str::to_owned),
            leader: match raw.get("leader").and_then(|v| v.as_str()) {
                Some("solid") => "solid",
                Some("dashed") => "dashed",
                Some("none") => "none",
                _ => "dotted",
            },
            title: raw
                .get("title")
                .and_then(|v| v.as_str())
                .map(str::trim)
                .filter(|t| !t.is_empty() && !t.contains(['\r', '\n']) && t.chars().count() <= 48)
                .unwrap_or("文档目录")
                .into(),
            max_level: raw
                .get("maxLevel")
                .and_then(|v| v.as_f64())
                .filter(|v| v.fract() == 0.0 && (1.0..=9.0).contains(v))
                .unwrap_or(9.0) as u8,
            indent: raw.get("indent").and_then(|v| v.as_bool()).unwrap_or(true),
            show_page_numbers: raw
                .get("showPageNumbers")
                .and_then(|v| v.as_bool())
                .unwrap_or(true),
        }
    }

    pub fn items(
        &self,
        document: &DocumentModel,
    ) -> impl Iterator<Item = crate::search::DocumentTocItem> {
        let max = self.max_level;
        crate::search::table_of_contents(document)
            .into_iter()
            .filter(move |item| item.level <= max)
            .map(|mut item| {
                if item.text.trim().is_empty() {
                    item.text = "未命名标题".into();
                }
                item
            })
    }

    pub fn depth(&self, level: u8) -> usize {
        if self.indent {
            level.saturating_sub(1) as usize
        } else {
            0
        }
    }
}

fn slice_styled_segments<'a>(
    chars: &[char],
    runs: &'a [InlineRun],
) -> Vec<(String, Option<&'a InlineStyle>)> {
    let len = chars.len();
    if runs.is_empty() {
        return vec![(chars.iter().collect(), None)];
    }
    let mut sorted: Vec<&InlineRun> = runs.iter().collect();
    sorted.sort_by_key(|run| (run.start, run.end));
    let mut result = Vec::new();
    let mut cursor = 0usize;
    for run in sorted {
        let start = run.start.min(len);
        let end = run.end.min(len);
        if end <= start || end <= cursor {
            continue;
        }
        if start > cursor {
            result.push((chars[cursor..start].iter().collect(), None));
        }
        let seg_start = start.max(cursor);
        result.push((chars[seg_start..end].iter().collect(), Some(&run.style)));
        cursor = end;
    }
    if cursor < len {
        result.push((chars[cursor..len].iter().collect(), None));
    }
    result
}

fn shape_html(out: &mut String, shape: crate::shape::Shape<'_>) {
    let (w, h) = shape.extent();
    let placement = if let Some(f) = shape.floating {
        let order = f.order.min(2_147_483_000) as i32;
        let z = if f.behind {
            order - 2_147_483_001
        } else {
            order + 5
        };
        let left = match f.align_h {
            Some("center") => format!("calc(50% - {}px)", w / 2),
            Some("right") => format!("calc(100% - {w}px)"),
            _ => format!("{}px", f.x),
        };
        format!("position:relative;height:0;margin:0;width:{w}px;max-width:100%;left:{left};top:{}px;z-index:{z}",f.y)
    } else if let Some(side) = shape.wrap_side {
        let gap = if side == "left" { "right" } else { "left" };
        format!("float:{side};clear:both;width:{w}px;max-width:calc(100% - 12px);margin:0 0 8px;margin-{gap}:12px")
    } else {
        format!(
            "padding-top:{}px;padding-left:min({}px,max(0px,100% - {w}px))",
            shape.offset_y, shape.offset_x
        )
    };
    if let Some(frame) = &shape.text_box {
        if let Some(glyphs) = crate::word_art::layout(&shape) {
            let margin = match shape.align {
                "right" => "auto 0",
                "center" => "auto",
                _ => "0 auto",
            };
            let stroke = if frame.no_stroke {
                "none"
            } else {
                shape.stroke
            };
            let fill = if shape.no_fill { "none" } else { shape.fill };
            let weight = shape.weight;
            let dash = if shape.dashed {
                format!("{} {}", 3 * weight, 2 * weight)
            } else {
                "none".to_string()
            };
            let _ = write!(
                out,
                r#"<div class="oo-shape" style="{placement}"><svg class="oo-text-box" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" role="img" aria-label="{}" data-text-warp="{}" style="display:block;max-width:100%;height:auto;margin-inline:{margin}"><rect x="{half}" y="{half}" width="{}" height="{}" fill="{fill}" stroke="{stroke}" stroke-width="{weight}" stroke-dasharray="{dash}"/><g font-family="Microsoft YaHei, PingFang SC, sans-serif" font-size="{}" font-weight="{}" font-style="{}" text-anchor="middle" dominant-baseline="central" fill="{}" style="white-space:pre">"#,
                escape_html(shape.label),
                frame.warp.unwrap(),
                w - weight,
                h - weight,
                frame.font_px,
                if frame.bold { "bold" } else { "normal" },
                if frame.italic { "italic" } else { "normal" },
                shape.ink,
                half = weight as f64 / 2.
            );
            for glyph in glyphs {
                let _ = write!(
                    out,
                    r#"<text transform="{}" textLength="{}" lengthAdjust="spacingAndGlyphs">{}</text>"#,
                    glyph.transform,
                    glyph.advance,
                    escape_html(glyph.text)
                );
            }
            out.push_str("</g></svg></div>");
            return;
        }
        let _ = write!(
            out,
            r#"<div class="oo-shape" style="{placement}"><div class="oo-text-box" style="box-sizing:border-box;width:{w}px;height:{h}px;max-width:100%;margin-inline:{};border:{}px {} {};background:{};color:{};padding:8px;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;writing-mode:{};text-align:{};font-size:{}px;line-height:1.4;font-weight:{};font-style:{}">{}</div></div>"#,
            match shape.align {
                "right" => "auto 0",
                "center" => "auto",
                _ => "0 auto",
            },
            shape.weight,
            if shape.dashed { "dashed" } else { "solid" },
            if frame.no_stroke {
                "transparent"
            } else {
                shape.stroke
            },
            if shape.no_fill {
                "transparent"
            } else {
                shape.fill
            },
            shape.ink,
            if frame.vertical {
                "vertical-rl"
            } else {
                "horizontal-tb"
            },
            frame.align,
            frame.font_px,
            if frame.bold { "bold" } else { "normal" },
            if frame.italic { "italic" } else { "normal" },
            escape_html(shape.label)
        );
        return;
    }
    let sx = (shape.width - shape.weight - 3) as f64 / if shape.flip_x { -100. } else { 100. };
    let sy = (shape.height - shape.weight - 3) as f64 / if shape.flip_y { -100. } else { 100. };
    let _ = write!(
        out,
        r#"<div class="oo-shape" style="text-align:{};{placement}"><svg xmlns="http://www.w3.org/2000/svg" role="img" data-shape="{}" viewBox="0 0 {w} {h}" width="{w}" height="{h}"><title>{}</title><g transform="translate({} {}) rotate({})"><g transform="scale({sx} {sy}) translate(-50 -50)" stroke="{}" stroke-width="{}" stroke-linejoin="round" stroke-linecap="round""#,
        shape.align,
        shape.preset.id,
        escape_html(&shape.preset.name),
        w as f64 / 2.,
        h as f64 / 2.,
        shape.angle,
        shape.stroke,
        shape.weight
    );
    if shape.dashed {
        let _ = write!(
            out,
            r#" stroke-dasharray="{} {}""#,
            shape.weight * 3,
            shape.weight * 2
        );
    }
    out.push('>');
    for (path, fill) in [
        (
            &shape.preset.path,
            if shape.no_fill { "none" } else { shape.fill },
        ),
        (&shape.preset.detail, "none"),
    ] {
        if !path.is_empty() {
            let _ = write!(
                out,
                r#"<path d="{path}" fill="{fill}" fill-rule="evenodd" vector-effect="non-scaling-stroke"/>"#
            );
        }
    }
    out.push_str("</g>");
    let (x, y, span) = shape.text_area();
    let size = shape.font_size();
    let mut text = |label: &str, x: f64| {
        if label.is_empty() {
            return;
        }
        let _ = write!(
            out,
            r#"<text x="{x}" y="{y}" text-anchor="middle" dominant-baseline="central" font-size="{size}" fill="{}""#,
            shape.ink
        );
        if label.chars().count() as f64 * size > span {
            let _ = write!(
                out,
                r#" textLength="{span}" lengthAdjust="spacingAndGlyphs""#
            );
        }
        let _ = write!(out, ">{}</text>", escape_html(label));
    };
    if shape.preset.id == "flow" {
        let dx = (shape.width - shape.weight - 3) as f64 * 0.36;
        text("输入阶段", -dx);
        text(shape.label, x);
        text("成果交付", dx);
    } else {
        text(shape.label, x);
    }
    out.push_str("</g></svg></div>\n");
}

fn escape_html(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn sanitize_svg_path(path: &str) -> String {
    path.chars()
        .filter(|c| {
            c.is_ascii_digit()
                || matches!(
                    c,
                    'M' | 'm'
                        | 'L'
                        | 'l'
                        | 'H'
                        | 'h'
                        | 'V'
                        | 'v'
                        | 'C'
                        | 'c'
                        | 'S'
                        | 's'
                        | 'Q'
                        | 'q'
                        | 'T'
                        | 't'
                        | 'Z'
                        | 'z'
                        | '.'
                        | ','
                        | '-'
                        | '+'
                        | ' '
                )
        })
        .collect()
}

fn is_safe_css_color(color: &str) -> bool {
    let bytes = color.as_bytes();
    (bytes.len() == 4 || bytes.len() == 7)
        && bytes[0] == b'#'
        && bytes[1..].iter().all(u8::is_ascii_hexdigit)
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{
        BlockExtension, BlockPresentation, CodeBlockConfig, DocumentPageSemantics,
        DocumentReferences, ListPresentation, TableCell, TableColumn, TableRow, TodoBlock,
    };

    #[test]
    fn exports_markdown_html_and_plain_text_for_rich_document() {
        let doc = DocumentModel {
            root: vec![
                "h1".into(),
                "p1".into(),
                "todo1".into(),
                "code1".into(),
                "formula1".into(),
                "tbl1".into(),
            ],
            blocks: vec![
                DocumentBlock {
                    id: "h1".into(),
                    kind: DocumentBlockKind::Heading { level: 1 },
                    presentation: BlockPresentation::default(),
                    content: Some(RichText {
                        text: "项目方案".into(),
                        runs: vec![],
                    }),
                    children: vec![],
                    data: BlockData::None,
                },
                DocumentBlock {
                    id: "p1".into(),
                    kind: DocumentBlockKind::Paragraph,
                    presentation: BlockPresentation {
                        list: Some(ListPresentation {
                            continue_previous: false,
                            levels: None,
                            marker: None,
                            kind: ListKind::Bullet,
                            level: 0,
                        }),
                        ..BlockPresentation::default()
                    },
                    content: Some(RichText {
                        text: "核心功能完成".into(),
                        runs: vec![InlineRun {
                            start: 0,
                            end: 4,
                            style: InlineStyle {
                                bold: true,
                                ..InlineStyle::default()
                            },
                        }],
                    }),
                    children: vec![],
                    data: BlockData::None,
                },
                DocumentBlock {
                    id: "todo1".into(),
                    kind: DocumentBlockKind::Todo,
                    presentation: BlockPresentation::default(),
                    content: Some(RichText {
                        text: "验收上线".into(),
                        runs: vec![],
                    }),
                    children: vec![],
                    data: BlockData::Todo(TodoBlock { checked: true }),
                },
                DocumentBlock {
                    id: "code1".into(),
                    kind: DocumentBlockKind::Code,
                    presentation: BlockPresentation::default(),
                    content: Some(RichText {
                        text: "const x = 1;".into(),
                        runs: vec![],
                    }),
                    children: vec![],
                    data: BlockData::Code(CodeBlockConfig {
                        language: "typescript".into(),
                        ..CodeBlockConfig::default()
                    }),
                },
                DocumentBlock {
                    id: "formula1".into(),
                    kind: DocumentBlockKind::Extension {
                        type_id: "oo.formula".into(),
                    },
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec![],
                    data: BlockData::Extension(BlockExtension {
                        type_id: "oo.formula".into(),
                        raw: serde_json::json!({ "latex": "E = mc^2" }),
                    }),
                },
                DocumentBlock {
                    id: "tbl1".into(),
                    kind: DocumentBlockKind::Table,
                    presentation: BlockPresentation::default(),
                    content: None,
                    children: vec![],
                    data: BlockData::Table(TableBlock {
                        columns: vec![
                            TableColumn {
                                id: "c1".into(),
                                width: None,
                            },
                            TableColumn {
                                id: "c2".into(),
                                width: None,
                            },
                        ],
                        rows: vec![
                            TableRow {
                                id: "r1".into(),
                                height: None,
                                cells: vec![
                                    TableCell {
                                        images: Vec::new(),
                                        id: "a1".into(),
                                        content: RichText {
                                            text: "指标".into(),
                                            runs: vec![],
                                        },
                                        style: Default::default(),
                                    },
                                    TableCell {
                                        images: Vec::new(),
                                        id: "b1".into(),
                                        content: RichText {
                                            text: "状态".into(),
                                            runs: vec![],
                                        },
                                        style: Default::default(),
                                    },
                                ],
                            },
                            TableRow {
                                id: "r2".into(),
                                height: None,
                                cells: vec![
                                    TableCell {
                                        images: Vec::new(),
                                        id: "a2".into(),
                                        content: RichText {
                                            text: "导出".into(),
                                            runs: vec![],
                                        },
                                        style: Default::default(),
                                    },
                                    TableCell {
                                        images: Vec::new(),
                                        id: "b2".into(),
                                        content: RichText {
                                            text: "通过".into(),
                                            runs: vec![],
                                        },
                                        style: Default::default(),
                                    },
                                ],
                            },
                        ],
                        merged_ranges: vec![],
                    }),
                },
            ],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: DocumentReferences::default(),
        };

        let md = export_markdown(&doc);
        assert!(md.contains("# 项目方案"));
        assert!(md.contains("- **核心功能**完成"));
        assert!(md.contains("- [x] 验收上线"));
        assert!(md.contains("```typescript\nconst x = 1;\n```"));
        assert!(md.contains("$$\nE = mc^2\n$$"));
        assert!(md.contains("| 指标 | 状态 |"));
        assert!(md.contains("| 导出 | 通过 |"));

        let html = export_html(&doc, "项目方案");
        assert!(html.contains("<title>项目方案</title>"));
        assert!(html.contains("<strong>核心功能</strong>完成"));
        assert!(html.contains("oo-todo is-checked"));
        assert!(html.contains("E = mc^2"));
        assert!(html.contains("<table>"));

        let txt = export_plain_text(&doc);
        assert!(txt.contains("项目方案"));
        assert!(txt.contains("核心功能完成"));
        assert!(txt.contains("[公式] E = mc^2"));
        assert!(txt.contains("指标\t状态"));
    }

    #[test]
    fn exports_signature_strokes_in_html_and_metadata_in_markdown_and_text() {
        let doc = DocumentModel {
            root: vec!["sig-1".into()],
            blocks: vec![DocumentBlock {
                id: "sig-1".into(),
                kind: DocumentBlockKind::Extension {
                    type_id: "oo.signature".into(),
                },
                presentation: BlockPresentation::default(),
                content: None,
                children: vec![],
                data: BlockData::Extension(BlockExtension {
                    type_id: "oo.signature".into(),
                    raw: serde_json::json!({
                        "signer": "李明",
                        "signedAt": "2026-12-11",
                        "viewBox": [480, 140],
                        "inkColor": "#1D4ED8",
                        "strokeWidth": 3.0,
                        "strokes": ["M 40 70 Q 120 20 220 80"]
                    }),
                }),
            }],
            page_setup: None,
            page_semantics: DocumentPageSemantics::default(),
            references: DocumentReferences::default(),
        };

        let html = export_html(&doc, "合同");
        assert!(html.contains("oo-signature"));
        assert!(html.contains("李明"));
        assert!(html.contains("<path d=\"M 40 70 Q 120 20 220 80\""));

        let md = export_markdown(&doc);
        assert!(md.contains("电子签名"));
        assert!(md.contains("李明"));

        let txt = export_plain_text(&doc);
        assert!(txt.contains("[电子签名] 签署人：李明"));
    }
}
