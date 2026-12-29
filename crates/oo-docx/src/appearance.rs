use crate::xml::{attr, local_name};
use crate::{twips, xml_escape, DocxError};
use oo_schema::{
    DocumentPageAppearance, DocumentWatermark, PageColumns, PageSetup, WatermarkDensity,
};
use quick_xml::{events::Event, Reader};
use std::fmt::Write;

pub fn background(color: Option<String>) -> String {
    color
        .filter(|s| s.len() == 6 && s.bytes().all(|b| b.is_ascii_hexdigit()))
        .map(|s| format!("#{s}"))
        .unwrap_or_else(|| "#FFFFFF".into())
}

pub fn columns(
    count: Option<u32>,
    widths: &[f32],
    gap: Option<u16>,
    separator: Option<bool>,
) -> PageColumns {
    let count = count.unwrap_or(widths.len() as u32);
    if matches!(count, 2 | 3) {
        let default_gap = if count == 2 { 420 } else { 330 };
        let gap_twips = gap.unwrap_or(default_gap);
        let mut shares = if count == 2 {
            [50, 50, 0]
        } else {
            [33, 33, 34]
        };
        let explicit = widths.len() == count as usize;
        if explicit {
            let sum: f32 = widths.iter().sum();
            let mut left = 100u8;
            for i in 0..count as usize - 1 {
                shares[i] = (widths[i] / sum * 100.).round() as u8;
                left = left.saturating_sub(shares[i]);
            }
            shares[count as usize - 1] = left;
        }
        // Presets give the narrow column floor(available / 3) twips. The
        // wider column receives both leftover twips when available % 3 == 2.
        let preset = !explicit
            || (count == 2
                && (widths[0] * 2. - widths[1])
                    .abs()
                    .min((widths[1] * 2. - widths[0]).abs())
                    <= 2.);
        let settings = oo_schema::CustomColumns {
            widths: shares,
            gap_twips,
            separator: separator.unwrap_or(true),
        };
        if settings.valid() && (!preset || !settings.separator || gap_twips != default_gap) {
            return PageColumns::Custom(settings);
        }
    }
    match count {
        2 if widths.len() == 2 && widths[0] < widths[1] => PageColumns::Left,
        2 if widths.len() == 2 && widths[0] > widths[1] => PageColumns::Right,
        2 => PageColumns::Two,
        3 => PageColumns::Three,
        _ => PageColumns::Single,
    }
}

pub fn append_columns(xml: &mut String, columns: PageColumns, page: &PageSetup) {
    match columns {
        PageColumns::Custom(settings) => {
            let count = if settings.widths[2] == 0 { 2 } else { 3 };
            let total = twips((page.width - page.margin_left - page.margin_right) as f64).max(3);
            let gap = i64::from(settings.gap_twips).min(total / 4);
            let available = total - gap * (count as i64 - 1);
            let mut remaining = available;
            let separator = u8::from(settings.separator);
            let _ = write!(
                xml,
                r#"<w:cols w:num="{count}" w:equalWidth="0" w:space="{gap}" w:sep="{separator}">"#
            );
            for (index, percent) in settings.widths[..count].iter().enumerate() {
                if index + 1 == count {
                    let _ = write!(xml, r#"<w:col w:w="{remaining}"/>"#);
                } else {
                    let width = (available * i64::from(*percent) + 50) / 100;
                    remaining -= width;
                    let _ = write!(xml, r#"<w:col w:w="{width}" w:space="{gap}"/>"#);
                }
            }
            xml.push_str("</w:cols>");
        }
        PageColumns::Single => (),
        PageColumns::Two => xml.push_str(r#"<w:cols w:num="2" w:space="420" w:sep="1"/>"#),
        PageColumns::Three => xml.push_str(r#"<w:cols w:num="3" w:space="330" w:sep="1"/>"#),
        PageColumns::Left | PageColumns::Right => {
            let total = twips((page.width - page.margin_left - page.margin_right) as f64).max(3);
            let gap = 420.min(total / 4);
            let available = total - gap;
            let narrow = available / 3;
            let wide = available - narrow;
            let (left, right) = if columns == PageColumns::Left {
                (narrow, wide)
            } else {
                (wide, narrow)
            };
            let _ = write!(
                xml,
                r#"<w:cols w:num="2" w:equalWidth="0" w:sep="1"><w:col w:w="{left}" w:space="{gap}"/><w:col w:w="{right}"/></w:cols>"#
            );
        }
    }
}

// Word anchors a text watermark to the header. Keep the tiling preference in
// the shape name as Word displays one centered shape per page.
pub fn watermark_run(mark: &DocumentWatermark) -> String {
    let density = match mark.density {
        WatermarkDensity::Dense => "Dense",
        WatermarkDensity::Sparse => "Sparse",
    };
    let color = xml_escape(&mark.color);
    let opacity = mark.opacity;
    let text = xml_escape(&mark.text);
    format!(
        r##"<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" path="m0,0l21600,0m0,21600l21600,21600e"><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype><v:shape id="PowerPlusWaterMarkObjectAgentBuff{density}" type="#_x0000_t136" style="position:absolute;width:340pt;height:60pt;rotation:334;z-index:-251654144;mso-position-horizontal:center;mso-position-horizontal-relative:page;mso-position-vertical:center;mso-position-vertical-relative:page" fillcolor="{color}" stroked="f"><v:fill opacity="{opacity}"/><v:textpath style="font-family:Arial;font-size:1pt" string="{text}"/></v:shape></w:pict></w:r>"##
    )
}

pub fn read_watermark(xml: &str) -> Result<Option<DocumentWatermark>, DocxError> {
    let mut reader = Reader::from_str(xml);
    let mut candidate = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"shape" => {
                let density = match attr(&e, "id").as_deref() {
                    Some("PowerPlusWaterMarkObjectAgentBuffDense") => WatermarkDensity::Dense,
                    Some("PowerPlusWaterMarkObjectAgentBuffSparse") => WatermarkDensity::Sparse,
                    _ => {
                        candidate = None;
                        continue;
                    }
                };
                candidate = Some(DocumentWatermark {
                    density,
                    text: String::new(),
                    color: attr(&e, "fillcolor").unwrap_or_default(),
                    opacity: 0.0,
                });
            }
            Event::Start(e) | Event::Empty(e) => {
                if let Some(mark) = &mut candidate {
                    match local_name(&e).as_slice() {
                        b"fill" => {
                            mark.opacity = attr(&e, "opacity")
                                .and_then(|v| v.parse().ok())
                                .unwrap_or_default()
                        }
                        b"textpath" => mark.text = attr(&e, "string").unwrap_or_default(),
                        _ => (),
                    }
                }
            }
            Event::End(e) if e.local_name().as_ref() == b"shape" && candidate.is_some() => {
                let style = DocumentPageAppearance {
                    columns: PageColumns::Single,
                    shading: "#FFFFFF".into(),
                    watermark: candidate.take(),
                };
                if style.validate().is_ok() {
                    return Ok(style.watermark);
                }
            }
            Event::Eof => return Ok(None),
            _ => (),
        }
    }
}
