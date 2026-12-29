//! Presentation defaults shared by the editor, HTML and Word exporters.
//! Only the style ID is saved in a paragraph's named_style reference.
use serde::Deserialize;
use std::sync::OnceLock;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", default, deny_unknown_fields)]
#[derive(Default)]
pub struct QuickStyle {
    pub id: String,
    pub label: String,
    pub size: Option<u16>,
    pub bold: bool,
    pub italic: bool,
    pub rule: bool,
    pub small_caps: bool,
    pub spacing_twips: Option<i16>,
    pub color: Option<String>,
}

pub fn quick_styles() -> &'static [QuickStyle] {
    static STYLES: OnceLock<Vec<QuickStyle>> = OnceLock::new();
    STYLES.get_or_init(|| {
        serde_json::from_str(include_str!("../../../shared/document-styles.json"))
            .expect("built-in paragraph styles")
    })
}

impl QuickStyle {
    pub fn find(id: &str) -> Option<&'static Self> {
        quick_styles().iter().find(|style| style.id == id)
    }

    pub(crate) fn css(&self) -> String {
        use std::fmt::Write;
        let mut css = String::new();
        if let Some(size) = self.size {
            let _ = write!(css, "font-size:{size}pt;");
        }
        if let Some(color) = &self.color {
            let _ = write!(css, "color:{color};");
        }
        if self.bold {
            css.push_str("font-weight:bold;");
        }
        if self.italic {
            css.push_str("font-style:italic;");
        }
        if self.small_caps {
            css.push_str("font-variant:small-caps;");
        }
        if let Some(spacing) = self.spacing_twips {
            let _ = write!(css, "letter-spacing:{}pt;", f32::from(spacing) / 20.0);
        }
        if self.rule {
            css.push_str("border-left:3px solid currentColor;");
        }
        css
    }
}
