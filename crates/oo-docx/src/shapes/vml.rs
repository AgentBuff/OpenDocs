//! Legacy WordArt sometimes appears as the *only* drawing after a Writer
//! save. Import just known text paths, never VML formulas or arbitrary CSS.
use super::{
    attr, end_local_name, local_name, skip_subtree, DocxError, Drawing, Event, Reader, WordShape,
};

fn style<'a>(value: &'a str, key: &str) -> Option<&'a str> {
    value
        .split(';')
        .filter_map(|entry| entry.split_once(':'))
        .find_map(|(k, v)| k.trim().eq_ignore_ascii_case(key).then(|| v.trim()))
}

fn pixels(value: &str) -> Option<u32> {
    let (input, scale) = if let Some(pt) = value.strip_suffix("pt") {
        (pt, 4. / 3.)
    } else {
        (value.strip_suffix("px")?, 1.)
    };
    let size = input.trim().parse::<f64>().ok()? * scale;
    (size.is_finite() && size > 0.).then(|| size.round().clamp(1., 960.) as u32)
}

pub(crate) fn read(
    reader: &mut Reader<&[u8]>,
    drawings: &mut Vec<Drawing>,
) -> Result<(), DocxError> {
    let mut frame = None;
    loop {
        match reader.read_event()? {
            Event::Start(e) if local_name(&e) == b"shape" => {
                let warp = attr(&e, "type")
                    .as_deref()
                    .and_then(|s| s.trim_start_matches('#').strip_prefix("_x0000_t"))
                    .and_then(|n| n.parse::<u16>().ok())
                    .and_then(oo_document::word_art::from_vml);
                if warp.is_none() {
                    skip_subtree(reader, &e)?;
                    continue;
                }
                let css = attr(&e, "style").unwrap_or_default();
                let ink = attr(&e, "fillcolor")
                    .and_then(|v| v.strip_prefix('#').map(str::to_owned))
                    .filter(|rgb| rgb.len() == 6 && rgb.bytes().all(|b| b.is_ascii_hexdigit()));
                frame = Some(WordShape {
                    kind: "rectangle".into(),
                    text_box: true,
                    warp,
                    ink,
                    text_align: "center".into(),
                    transparent: true,
                    no_stroke: true,
                    weight: 1,
                    width: style(&css, "width").and_then(pixels).unwrap_or(320).max(32),
                    height: style(&css, "height")
                        .and_then(pixels)
                        .unwrap_or(110)
                        .max(32),
                    ..Default::default()
                });
            }
            Event::Start(e) | Event::Empty(e) if local_name(&e) == b"textpath" => {
                if let (Some(shape), Some(label)) = (frame.as_mut(), attr(&e, "string")) {
                    shape.label = label;
                    let css = attr(&e, "style").unwrap_or_default();
                    shape.font_px = style(&css, "font-size")
                        .and_then(pixels)
                        .map(|v| v.clamp(8, 96));
                    shape.bold = matches!(style(&css, "font-weight"), Some("bold" | "700"));
                    shape.italic = style(&css, "font-style") == Some("italic");
                }
            }
            Event::Start(e) => skip_subtree(reader, &e)?,
            Event::End(e) if end_local_name(&e) == b"shape" => {
                if let Some(shape) = frame.take().filter(|s| !s.label.is_empty()) {
                    drawings.push(Drawing::Shape(Box::new(shape)));
                }
            }
            Event::End(e) if end_local_name(&e) == b"pict" => return Ok(()),
            Event::Eof => return Err(DocxError::UnexpectedEof("w:pict")),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use crate::{document::parse_document, styles::StyleSheet};
    use oo_schema::BlockData;

    #[test]
    fn import_standalone_and_fallback_word_art_but_never_duplicate_a_choice() {
        let make = |kind: u16| {
            format!(
                r##"<w:pict><v:shapetype><v:textpath string="忽略"/></v:shapetype><v:shape type="#_x0000_t{kind}" style="width:272.95pt;height:86.95pt" fillcolor="#214fc2"><v:textpath string="春日 &amp; 夏日" style="font-size:33pt;font-weight:bold;font-style:italic"/></v:shape></w:pict>"##
            )
        };
        let fallback = make(167);
        let xml = format!(
            r#"<w:document><w:body>
        <w:p><w:r>{}</w:r></w:p>
        <w:p><w:r><mc:AlternateContent><mc:Choice Requires="other"/><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent></w:r></w:p>
        <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:ext cx="3467100" cy="1104900"/></a:xfrm></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>主分支</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></w:drawing></mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent></w:r></w:p>
        <w:p><w:r>{}{}</w:r></w:p>
        </w:body></w:document>"#,
            make(136),
            make(999),
            make(172)
        );
        let (doc, _) =
            parse_document(&xml, &StyleSheet::default(), "vml", &Default::default()).unwrap();
        assert_eq!(doc.blocks.len(), 4);
        for (i, b) in doc.blocks.iter().enumerate() {
            let BlockData::Extension(ext) = &b.data else {
                panic!()
            };
            let raw = &ext.raw;
            if i == 2 {
                assert_eq!(raw["label"], "主分支");
                continue;
            }
            assert_eq!(raw["label"], "春日 & 夏日");
            assert_eq!(
                raw["textWarp"],
                ["textPlain", "textDeflateInflateDeflate", "", "textSlantUp"][i]
            );
            assert_eq!(raw["fontPx"], 44);
            assert_eq!(raw["width"], 364);
            assert_eq!(raw["height"], 116);
            assert_eq!(raw["ink"], "#214fc2");
            assert_eq!(raw["bold"], true);
            assert_eq!(raw["italic"], true);
        }
    }
}
