//! Standalone, script-free tab layout. Font metrics come from the reader's
//! browser. Never measure glyphs in Rust or replace tabs with padding text.
use super::{aligned_text_to_html, segments_html, slice_styled_segments};
use oo_schema::{BlockPresentation, InlineStyle, RichText, TabAlignment as Align, TabLeader};
use std::fmt::Write;

// Inline boxes preserve the copied text, whereas flex/grid items insert a
// line break before every field in the browser selection.
pub(super) const CSS: &str = r#"
  .oo-tabbed { white-space:pre-wrap }
  .oo-tab-line { display:inline-block; position:relative; anchor-scope:all; white-space:pre; text-indent:0 }
  .oo-tab-line > span, .oo-tab-line > span > span { display:inline-block }
  .oo-tab-char { tab-size:0; letter-spacing:0 }
  .oo-leader { position:absolute; top:0; bottom:0; pointer-events:none; print-color-adjust:exact }
  .oo-leader.dot { background:radial-gradient(circle,currentColor .8px,transparent 1px) 0 87% / 4px 3px repeat-x }
  .oo-leader.middle-dot { background:radial-gradient(circle,currentColor .9px,transparent 1px) 0 55% / 5px 3px repeat-x }
  .oo-leader.hyphen { background:repeating-linear-gradient(to right,currentColor 0 5px,transparent 5px 8px) 0 55% / 100% 1px no-repeat }
  .oo-leader.underscore, .oo-leader.heavy { background:linear-gradient(currentColor,currentColor) 0 92% / 100% 1px no-repeat }
  .oo-leader.heavy { background-size:100% 2px }
  "#;

struct Field<'a> {
    pos: u32,
    automatic: bool,
    align: Align,
    leader: TabLeader,
    parts: Vec<(&'a str, Option<&'a InlineStyle>)>,
}

impl<'a> Field<'a> {
    fn new(pos: u32, align: Align, leader: TabLeader) -> Self {
        Self {
            pos,
            automatic: false,
            align,
            leader,
            parts: vec![],
        }
    }

    fn push(&mut self, text: &'a str, style: Option<&'a InlineStyle>) {
        if !text.is_empty() {
            self.parts.push((text, style));
        }
    }
}

pub(super) fn render(rt: &RichText, p: &BlockPresentation, interval: u16) -> String {
    let interval = u32::from(interval.max(1));
    let mut out = format!(
        r#"<span class="oo-tabbed" style="tab-size:{}pt">"#,
        interval as f32 / 20.
    );
    if p.tab_stops.is_empty() {
        out.push_str(&aligned_text_to_html(rt, p.text_alignment));
    } else {
        let chars: Vec<_> = rt.text.chars().collect();
        let segments = slice_styled_segments(&chars, &rt.runs);
        let start = || Field::new(0, Align::Left, TabLeader::None);
        let mut line = vec![start()];
        let mut index = 0;
        for (segment, style) in &segments {
            for part in segment.split_inclusive(['\t', '\n']) {
                let text = part.strip_suffix(['\t', '\n']).unwrap_or(part);
                let field = line.last_mut().unwrap();
                if let Some(at) = text
                    .find(['.', '．'])
                    .filter(|_| field.align == Align::Decimal)
                {
                    field.push(&text[..at], *style);
                    let mut fraction = Field::new(field.pos, Align::Left, TabLeader::None);
                    fraction.push(&text[at..], *style);
                    line.push(fraction);
                } else {
                    field.push(text, *style);
                }
                if part.ends_with('\n') {
                    render_line(&line, p, interval, &mut out);
                    out.push('\n');
                    line.clear();
                    line.push(start());
                    index = 0;
                } else if part.ends_with('\t') {
                    if let Some(stop) = p.tab_stops.get(index) {
                        line.push(Field::new(
                            stop.position_twips.into(),
                            stop.align,
                            stop.leader,
                        ));
                    } else if index == p.tab_stops.len() {
                        // Start the automatic tail on the document grid, not a
                        // multiple measured from the last explicit position.
                        let pos = (line.last().unwrap().pos / interval + 1) * interval;
                        line.push(Field {
                            automatic: true,
                            ..Field::new(pos, Align::Left, TabLeader::None)
                        });
                    } else {
                        line.last_mut().unwrap().push("\t", *style);
                    }
                    index += 1;
                }
            }
        }
        render_line(&line, p, interval, &mut out);
    }
    out.push_str("</span>");
    out
}

// Allocate space on either side of each stop according to its alignment.
// Minimum widths let unusually long fields expand instead of overlapping.
// A decimal's integer and fractional parts meet at the same stop.
fn render_line(line: &[Field<'_>], p: &BlockPresentation, interval: u32, out: &mut String) {
    let html = |field: &Field<'_>| segments_html(field.parts.iter().copied(), p.text_alignment);
    if line.len() == 1 {
        out.push_str(&html(&line[0]));
        return;
    }
    out.push_str(r#"<span class="oo-tab-line">"#);
    let mut cursor = 0.;
    for (i, field) in line.iter().enumerate() {
        let pos = field.pos as f32;
        let before = pos - cursor;
        let next = line.get(i + 1);
        let after = next.map_or(
            if field.align == Align::Center {
                before
            } else {
                0.
            },
            |next| {
                let gap = next.pos as f32 - pos;
                if next.align == Align::Left {
                    gap
                } else {
                    gap / 2.
                }
            },
        );
        let (left, right, align) = match field.align {
            Align::Left => (0., after, "left"),
            Align::Right | Align::Decimal => (before, 0., "right"),
            Align::Center => (before.min(after), before.min(after), "center"),
        };
        let tab = if i > 0 && field.pos != line[i - 1].pos {
            "<span class=\"oo-tab-char\">\t</span>"
        } else {
            ""
        };
        // The preceding text may already fill several default intervals.
        // Round its intrinsic end to the next stop where calc-size is available.
        let resume = if field.align == Align::Left && next.is_some_and(|n| n.automatic) {
            let origin = pos / 20.;
            let step = interval as f32 / 20.;
            format!(";width:calc-size(max-content,round(up,size + {origin}pt + .1px,{step}pt) - {origin}pt)")
        } else {
            String::new()
        };
        let _ = write!(
            out,
            r#"<span style="margin-left:{}pt;min-width:{}pt;text-align:{align}{resume}"><span style="anchor-name:--f{i}">{tab}{}</span></span>"#,
            (before - left) / 20.,
            (left + right) / 20.,
            html(field)
        );
        cursor = pos + right;
    }
    for (i, field) in line.iter().enumerate().skip(1) {
        let class = match field.leader {
            TabLeader::None => continue,
            TabLeader::Dot => "dot",
            TabLeader::Hyphen => "hyphen",
            TabLeader::MiddleDot => "middle-dot",
            TabLeader::Underscore => "underscore",
            TabLeader::Heavy => "heavy",
        };
        let prev = i - 1;
        let _ = write!(
            out,
            r#"<span class="oo-leader {class}" aria-hidden="true" style="left:anchor(--f{prev} right);right:anchor(--f{i} left)"></span>"#
        );
    }
    out.push_str("</span>");
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{InlineLink, InlineRun, ParagraphTabStop};

    #[test]
    fn split_fields_keep_unicode_runs_and_reset_at_breaks() {
        let p = BlockPresentation {
            tab_stops: vec![
                ParagraphTabStop {
                    position_twips: 900,
                    align: Align::Center,
                    leader: TabLeader::Heavy,
                },
                ParagraphTabStop {
                    position_twips: 2111,
                    align: Align::Decimal,
                    leader: TabLeader::Dot,
                },
            ],
            ..Default::default()
        };
        let rt = RichText {
            text: "🙂\tB\t7．89\t尾\tX\n\t\t3.2\n<script>&".into(),
            runs: vec![InlineRun {
                start: 2,
                end: 7,
                style: InlineStyle {
                    bold: true,
                    link: Some(InlineLink::Reference {
                        target_id: "a\"b".into(),
                    }),
                    ..Default::default()
                },
            }],
        };
        let html = render(&rt, &p, 600);
        assert_eq!(html.matches("class=\"oo-tab-line\"").count(), 2);
        assert_eq!(html.matches("class=\"oo-leader heavy\"").count(), 2);
        assert_eq!(html.matches("class=\"oo-leader dot\"").count(), 2);
        assert_eq!(html.matches('\t').count(), 6);
        assert_eq!(html.matches("href=\"#a&quot;b\"").count(), 3);
        assert!(html.contains("<strong>．8</strong>"));
        assert!(html.contains("<strong>7</strong>"));
        assert!(html.contains("&lt;script&gt;&amp;"));
        assert!(!html.contains("<script"));
        assert!(html.contains("text-align:center"));
        assert!(html.contains("tab-size:30pt"));
        assert!(html.contains("105.55pt"));
    }

    #[test]
    fn native_tabs_without_custom_stops_keep_runs_together() {
        let rt = RichText {
            text: "前\t\t后".into(),
            runs: vec![InlineRun {
                start: 0,
                end: 4,
                style: InlineStyle {
                    italic: true,
                    ..Default::default()
                },
            }],
        };
        let html = render(&rt, &BlockPresentation::default(), 420);
        assert!(html.contains("tab-size:21pt"));
        assert!(html.contains("<em>前\t\t后</em>"));
        assert!(!html.contains("oo-tab-line"));
    }
}
