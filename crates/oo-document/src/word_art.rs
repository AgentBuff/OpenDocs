//! WordArt projection shared by the offline HTML exporter and the browser.
//! Keep the source string editable. Sample the baseline and the height of its
//! envelope at extended grapheme boundaries, including combining marks and ZWJ.
use crate::shape::Shape;
use serde::{Deserialize, Serialize};
use std::{
    f64::consts::{PI, TAU},
    sync::OnceLock,
};
use unicode_segmentation::UnicodeSegmentation;

#[derive(Deserialize)]
struct Preset {
    id: String,
    vml: Option<u16>,
}
fn catalog() -> &'static [Preset] {
    static ITEMS: OnceLock<Vec<Preset>> = OnceLock::new();
    ITEMS.get_or_init(|| {
        serde_json::from_str(include_str!("../../../shared/document-word-art.json"))
            .expect("word art presets")
    })
}
pub fn from_vml(code: u16) -> Option<&'static str> {
    catalog()
        .iter()
        .find(|p| p.vml == Some(code))
        .map(|p| p.id.as_str())
}

pub fn preset(id: &str) -> Option<&'static str> {
    catalog()
        .iter()
        .find(|item| item.id == id)
        .map(|item| item.id.as_str())
}

#[derive(Serialize, Debug)]
pub struct Glyph<'a> {
    pub text: &'a str,
    pub transform: String,
    pub advance: f64,
}

// Baseline displacement in em, height multiplier, horizontal shear.
fn envelope(id: &str, t: f64) -> (f64, f64, f64) {
    let x = t * 2. - 1.;
    let peak = 1. - x.abs();
    let arch = 1. - x * x;
    match id {
        "textPlain" => (0., 1.44, 0.),
        "textStop" => (0., 0.65 + 0.5 * (2.4 * peak).min(1.), 0.),
        "textTriangle" => (-0.48 * peak, 0.54 + 0.96 * peak, 0.),
        "textTriangleInverted" => (0.48 * peak, 0.54 + 0.96 * peak, 0.),
        "textChevron" => (0.68 * (0.5 - peak), 0.93, 0.),
        "textChevronInverted" => (0.68 * (peak - 0.5), 0.93, 0.),
        "textArchUpPour" => (0.76 * (0.5 - arch), 0.9, 0.),
        "textArchDownPour" => (0.76 * (arch - 0.5), 0.9, 0.),
        "textCurveUp" => (0.34 * x - 0.31 * arch, 0.94, 0.),
        "textCurveDown" => (0.34 * x + 0.31 * arch, 0.94, 0.),
        "textCanUp" => (0.5 * (0.5 - arch), 1., -0.22 * x),
        "textCanDown" => (0.5 * (arch - 0.5), 1., 0.22 * x),
        "textWave1" => (-0.32 * (TAU * t).sin(), 0.95, 0.),
        "textWave2" => (0.32 * (TAU * t).sin(), 0.95, 0.),
        "textDoubleWave1" => (-0.24 * (2. * TAU * t).sin(), 0.9, 0.),
        "textWave4" => (0.24 * (2. * TAU * t).sin(), 0.9, 0.),
        "textInflate" => (0., 0.58 + 0.9 * arch, 0.),
        "textDeflate" => (0., 1.34 - 0.78 * arch, 0.),
        "textInflateBottom" => (0.37 * arch, 0.7 + 0.74 * arch, 0.),
        "textDeflateBottom" => (-0.36 * arch, 1.33 - 0.72 * arch, 0.),
        "textInflateTop" => (-0.37 * arch, 0.7 + 0.74 * arch, 0.),
        "textDeflateTop" => (0.36 * arch, 1.33 - 0.72 * arch, 0.),
        "textDeflateInflate" => (0., 1. - 0.37 * (TAU * t).sin(), 0.),
        "textDeflateInflateDeflate" => (0., 1. + 0.38 * (2. * TAU * t).cos(), 0.),
        "textFadeUp" => (0., 1.18, 0.46 * x),
        "textFadeDown" => (0., 1.18, -0.46 * x),
        "textSlantUp" => (-0.34 * x, 1., 0.),
        "textSlantDown" => (0.34 * x, 1., 0.),
        "textCascadeUp" => (-0.32 * x, 1. - 0.32 * x, 0.),
        "textCascadeDown" => (0.32 * x, 1. + 0.32 * x, 0.),
        _ => (0., 1., 0.),
    }
}
fn em(s: &str) -> f64 {
    match s {
        "\t" => 1.4,
        " " | "l" | "i" | "I" | "!" | "." | "," => 0.36,
        "m" | "w" | "W" | "M" => 0.94,
        _ if s.is_ascii() => 0.64,
        _ => 1.,
    }
}
/// None lets the caller render an ordinary text box. Long documents must not
/// expand into an unbounded number of per-character SVG elements.
pub fn layout<'a>(s: &Shape<'a>) -> Option<Vec<Glyph<'a>>> {
    let f = s.text_box.as_ref()?;
    let id = f.warp?;
    if id == "textNoShape"
        || s.label.len() > 32768
        || s.label.graphemes(true).take(1025).count() > 1024
    {
        return None;
    }
    let size = f.font_px as f64;
    let (w, h) = (s.width as f64, s.height as f64);
    let pad = (8. + s.weight as f64).min(w.min(h) / 4.);
    let (length, depth) = if f.vertical { (h, w) } else { (w, h) };
    let lines = s.label.split('\n');
    let step = (depth - 2. * pad) / lines.clone().count() as f64;
    let mut result = Vec::new();
    for (line_index, line) in lines.enumerate() {
        let total = line.graphemes(true).map(em).sum::<f64>();
        if total == 0. {
            continue;
        }
        let available = length - 2. * pad;
        let scale = (available / (total + 0.52)).min(step / 2.08).min(size);
        let center = pad + step * (line_index as f64 + 0.5);
        let offset = match f.align {
            "right" => available - total * scale - 0.26 * scale,
            "center" => (available - total * scale) / 2.,
            _ => 0.26 * scale,
        };
        let mut cursor = 0.;
        for text in line.graphemes(true) {
            let width = em(text);
            let pos = cursor + width / 2.;
            cursor += width;
            let t = pos / total;
            let (mut a, mut b, mut c, mut d, mut x, mut y) =
                if matches!(id, "textRingInside" | "textRingOutside" | "textCirclePour") {
                    let ratio = if id == "textCirclePour" { 1. } else { 0.48 };
                    let radius = (available.min(step / ratio)) / 2.;
                    // Map the whole circular baseline into an ellipse, including
                    // each glyph's local tangent and normal. Scaling only the
                    // centers makes the top and bottom letters overlap.
                    let letter = size.min(radius * 0.62).min(3.2 * radius / total);
                    let track = radius - letter * 0.68;
                    let sign = if id == "textRingInside" { -1. } else { 1. };
                    let theta = sign * (t - 0.5) * TAU + if sign < 0. { PI } else { 0. };
                    let (sin, cos) = theta.sin_cos();
                    let mid = match f.align {
                        "right" => length - pad - radius,
                        "center" => length / 2.,
                        _ => pad + radius,
                    };
                    (
                        letter * cos * sign,
                        letter * sin * sign * ratio,
                        -letter * sin * sign,
                        letter * cos * sign * ratio,
                        mid + track * sin,
                        center - track * cos * ratio,
                    )
                } else {
                    let (dy, height, shear) = envelope(id, t);
                    let slope = ((envelope(id, t + 0.001).0 - envelope(id, t - 0.001).0)
                        / (0.002 * total))
                        .clamp(-0.65, 0.65);
                    (
                        scale,
                        scale * slope,
                        scale * shear,
                        scale * height,
                        pad + offset + pos * scale,
                        center + dy * scale,
                    )
                };
            // Rotate the layout axes, leaving upright CJK glyphs in vertical frames.
            if f.vertical {
                (a, b, c, d, x, y) = (d, -c, -b, a, w - y, x);
            }
            let (a, b, c, d) = (a / size, b / size, c / size, d / size);
            result.push(Glyph {
                text,
                advance: width * size * 0.94,
                transform: format!("matrix({a:.5} {b:.5} {c:.5} {d:.5} {x:.3} {y:.3})"),
            });
        }
    }
    Some(result)
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    #[test]
    fn distinct_presets_and_safe_fallback() {
        let mut raw = json!({"shapeKind":"rectangle","textBox":true,"label":"开👩‍💻e\u{301}放日计划表","fontPx":32,"width":380,"height":140});
        let mut transforms = std::collections::HashSet::new();
        for p in &catalog()[1..] {
            assert_eq!(from_vml(p.vml.unwrap()), Some(p.id.as_str()));
        }
        for p in catalog() {
            raw["textWarp"] = p.id.clone().into();
            let run = layout(&Shape::from_raw(&raw));
            if p.id == "textNoShape" {
                assert!(run.is_none());
                continue;
            }
            let run = run.unwrap();
            assert_eq!(run[1].text, "👩‍💻");
            assert_eq!(run[2].text, "e\u{301}");
            assert!(
                transforms.insert(run.iter().map(|g| g.transform.clone()).collect::<Vec<_>>()),
                "{}",
                p.id
            );
        }
        assert_eq!(transforms.len(), 33);
        raw["textWarp"] = "textWave1\" onload=\"".into();
        assert!(Shape::from_raw(&raw).text_box.unwrap().warp.is_none());
        raw["textWarp"] = "textWave1".into();
        raw["label"] = "字".repeat(1025).into();
        assert!(layout(&Shape::from_raw(&raw)).is_none());
    }
}
