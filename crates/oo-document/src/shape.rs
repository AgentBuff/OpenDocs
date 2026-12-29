//! Projection of the existing oo.shape extension. All paths come from the
//! shared catalog, never from the document or an imported drawing.
use serde::Deserialize;
use serde_json::Value;
use std::sync::OnceLock;

#[derive(Debug, Deserialize)]
pub struct Preset {
    pub id: String,
    pub name: String,
    pub path: String,
    pub detail: String,
    ratio: f64,
}

pub fn presets() -> &'static [Preset] {
    #[derive(Deserialize)]
    struct Group {
        items: Vec<Preset>,
    }
    #[derive(Deserialize)]
    #[serde(rename_all = "camelCase")]
    struct Catalog {
        shape_groups: Vec<Group>,
        familiar_shapes: Vec<Preset>,
    }
    static PRESETS: OnceLock<Vec<Preset>> = OnceLock::new();
    PRESETS.get_or_init(|| {
        let catalog: Catalog =
            serde_json::from_str(include_str!("../../../shared/document-shapes.json"))
                .expect("invalid document shape catalog");
        catalog
            .familiar_shapes
            .into_iter()
            .chain(
                catalog
                    .shape_groups
                    .into_iter()
                    .flat_map(|group| group.items),
            )
            .collect()
    })
}

/// Text boxes are editable rectangle drawings with their own writing mode.
/// Paragraph alignment outside the box and text alignment inside it are independent.
pub struct TextBox {
    pub warp: Option<&'static str>,
    pub vertical: bool,
    pub bold: bool,
    pub italic: bool,
    pub no_stroke: bool,
    pub font_px: u32,
    pub align: &'static str,
}

pub fn action_url(value: &str) -> Option<String> {
    if value.len() > 2048 {
        return None;
    }
    let url = oo_schema::web_link(value)?;
    (url.as_str().len() <= 2048).then(|| url.to_string())
}

/// Position of a non-wrapping drawing. Offsets use document pixels (96 dpi),
/// including negative offsets from a paragraph or the text margins.
#[derive(Debug, Clone, Copy, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Floating {
    pub x: i32,
    pub y: i32,
    pub behind: bool,
    pub order: u32,
    pub relative_h: &'static str,
    pub relative_v: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub align_h: Option<&'static str>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub align_v: Option<&'static str>,
}

impl Floating {
    pub fn from_raw(raw: &Value) -> Option<Self> {
        let value = &raw["floating"];
        if !value.is_object()
            || matches!(raw["wrapSide"].as_str(), Some("left" | "right"))
            || raw["groupMembers"].is_array()
        {
            return None;
        }
        let offset = |key: &str| value[key].as_i64().unwrap_or_default().clamp(-8192, 8192) as i32;
        Some(Self {
            x: offset("x"),
            y: offset("y"),
            behind: value["behind"] == true,
            order: value["order"]
                .as_u64()
                .unwrap_or_default()
                .min(u32::MAX as u64) as u32,
            relative_h: match value["relativeH"].as_str() {
                Some("page") => "page",
                Some("margin") => "margin",
                Some("character") => "character",
                _ => "column",
            },
            relative_v: match value["relativeV"].as_str() {
                Some("page") => "page",
                Some("margin") => "margin",
                Some("line") => "line",
                _ => "paragraph",
            },
            align_h: match value["alignH"].as_str() {
                Some("center") => Some("center"),
                Some("right") => Some("right"),
                Some("left") => Some("left"),
                _ => None,
            },
            align_v: match value["alignV"].as_str() {
                Some("center") => Some("center"),
                Some("top") => Some("top"),
                Some("bottom") => Some("bottom"),
                _ => None,
            },
        })
    }
}

pub struct Shape<'a> {
    pub floating: Option<Floating>,
    pub action_url: Option<String>,
    pub text_box: Option<TextBox>,
    pub wrap_side: Option<&'static str>,
    pub offset_x: u32,
    pub offset_y: u32,
    pub preset: &'static Preset,
    pub label: &'a str,
    pub width: u32,
    pub height: u32,
    pub weight: u32,
    pub angle: u32,
    pub flip_x: bool,
    pub flip_y: bool,
    pub dashed: bool,
    pub no_fill: bool,
    pub fill: &'a str,
    pub stroke: &'a str,
    pub ink: &'a str,
    pub align: &'static str,
}

impl<'a> Shape<'a> {
    pub fn from_raw(raw: &'a Value) -> Self {
        let kind = raw["shapeKind"].as_str().unwrap_or("rect");
        let preset = presets()
            .iter()
            .find(|p| p.id == kind)
            .unwrap_or(&presets()[0]);
        let width = if preset.id == "flow" {
            414.
        } else {
            (150. * preset.ratio).min(340.).round()
        };
        let size = |k: &str, fallback: f64| {
            raw[k].as_f64().unwrap_or(fallback).round().clamp(32., 960.) as u32
        };
        let color = |k: &str, fallback: &'static str| {
            raw[k]
                .as_str()
                .filter(|s| {
                    s.len() == 7
                        && s.starts_with('#')
                        && s[1..].bytes().all(|b| b.is_ascii_hexdigit())
                })
                .unwrap_or(fallback)
        };
        let is_box = preset.id == "rectangle" && raw["textBox"] == true;
        let text_box = is_box.then(|| TextBox {
            warp: raw["textWarp"].as_str().and_then(crate::word_art::preset),
            vertical: raw["vertical"] == true,
            bold: raw["bold"] == true,
            italic: raw["italic"] == true,
            no_stroke: raw["noStroke"] == true,
            font_px: raw["fontPx"].as_u64().unwrap_or(16).clamp(8, 96) as u32,
            align: match raw["textAlign"].as_str() {
                Some("center") => "center",
                Some("right") => "right",
                _ => "left",
            },
        });
        let offset = |key: &str| raw[key].as_u64().unwrap_or_default().min(960) as u32;
        let wrap_side = match raw["wrapSide"].as_str() {
            Some("left") => Some("left"),
            Some("right") => Some("right"),
            _ => None,
        };
        Self {
            floating: Floating::from_raw(raw),
            action_url: raw["actionUrl"].as_str().and_then(action_url),
            text_box,
            wrap_side,
            offset_x: if wrap_side.is_none() && raw["align"] == "left" {
                offset("offsetX")
            } else {
                0
            },
            offset_y: if wrap_side.is_some() {
                0
            } else {
                offset("offsetY")
            },
            preset,
            label: raw["label"].as_str().unwrap_or(match preset.id.as_str() {
                "rect" => "核心要点说明",
                "rounded" => "阶段里程碑",
                "diamond" => "是否通过评审？",
                "flow" => "执行评审",
                _ => "",
            }),
            width: size("width", width),
            height: size("height", width / preset.ratio),
            weight: raw["weight"]
                .as_u64()
                .filter(|v| matches!(v, 1 | 2 | 3 | 4 | 6))
                .unwrap_or(2) as u32,
            angle: if is_box {
                0
            } else {
                raw["angle"]
                    .as_u64()
                    .filter(|v| matches!(v, 90 | 180 | 270))
                    .unwrap_or(0) as u32
            },
            flip_x: raw["flipX"] == true,
            flip_y: raw["flipY"] == true,
            dashed: raw["dashed"] == true,
            no_fill: raw["noFill"] == true,
            fill: color("fill", "#eff6ff"),
            stroke: color("stroke", "#2563eb"),
            ink: color("ink", "#172554"),
            align: match wrap_side.or_else(|| raw["align"].as_str()) {
                Some("left") => "left",
                Some("right") => "right",
                _ => "center",
            },
        }
    }
    pub fn extent(&self) -> (u32, u32) {
        if self.angle.is_multiple_of(180) {
            (self.width, self.height)
        } else {
            (self.height, self.width)
        }
    }
    pub fn font_size(&self) -> f64 {
        (self.height as f64 * 0.2).min(16.)
    }
    pub fn text_area(&self) -> (f64, f64, f64) {
        let id = self.preset.id.as_str();
        let leader = id.starts_with("callout");
        let x = if leader { self.width as f64 * 0.13 } else { 0. };
        let y = if leader || id.starts_with("wedge") {
            -(self.height as f64) * 0.12
        } else {
            0.
        };
        let span = if id == "flow" {
            0.24
        } else if leader || matches!(id, "diamond" | "rhombus") {
            0.57
        } else {
            0.8
        };
        (x, y, span * self.width as f64)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn trusted_catalog_and_bounded_projection() {
        let mut ids = std::collections::HashSet::new();
        for preset in presets() {
            assert!(ids.insert(&preset.id) && preset.ratio > 0.);
            assert!(!preset.path.is_empty() || !preset.detail.is_empty());
        }
        assert_eq!(ids.len(), 171);
        let raw = serde_json::json!({"shapeKind":"heart","angle":90,"width":1200,"height":1,"weight":20,"flipX":"false","fill":"url(x)","align":"justify"});
        let s = Shape::from_raw(&raw);
        assert_eq!(s.extent(), (32, 960));
        assert_eq!(
            (s.align, s.fill, s.weight, s.flip_x),
            ("center", "#eff6ff", 2, false)
        );
    }
}
