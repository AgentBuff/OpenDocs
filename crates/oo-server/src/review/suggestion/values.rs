//! Compare just the attribute being suggested. The original values are
//! run-length encoded across the selected scalars, excluding separators.
use super::{selected_styles, AppError, DocumentModel, DocumentReviewAnchor, InlineStylePatch};
use oo_schema::{InlineStyle, VerticalAlign};
use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ValueChange {
    attribute: Attribute,
    #[serde(deserialize_with = "Deserialize::deserialize")]
    value: Value,
    original: Vec<Span>,
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
enum Attribute {
    FontSize,
    FontSizeStep,
    FontFamily,
    Color,
    Highlight,
    Shading,
    LetterSpacing,
    CharScale,
    VerticalAlign,
    UnderlineStyle,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct Span {
    count: usize,
    #[serde(deserialize_with = "Deserialize::deserialize")]
    value: Value,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(untagged)]
enum Value {
    Text(String),
    Number(f32),
    Clear,
}

impl Attribute {
    fn read(self, style: &InlineStyle) -> Value {
        use Attribute::*;
        match self {
            FontSize | FontSizeStep => style.font_size.map(Value::Number),
            FontFamily => style.font_family.clone().map(Value::Text),
            Color => style.color.as_deref().map(|s| Value::Text(s.into())),
            Highlight => style.highlight.as_deref().map(|s| Value::Text(s.into())),
            Shading => style.shading.as_deref().map(|s| Value::Text(s.into())),
            LetterSpacing => style.letter_spacing.map(Value::Number),
            CharScale => style.char_scale.map(|v| Value::Number(v.into())),
            UnderlineStyle => style.underline.then(|| {
                use oo_schema::UnderlineStyle as Kind;
                Value::Text(
                    match style.underline_style.unwrap_or(Kind::Solid) {
                        Kind::Solid => "solid",
                        Kind::Double => "double",
                        Kind::Thick => "thick",
                        Kind::DotDash => "dotDash",
                        Kind::DotDotDash => "dotDotDash",
                        Kind::Dotted => "dotted",
                        Kind::Dashed => "dashed",
                        Kind::Wavy => "wavy",
                        Kind::DoubleWavy => "doubleWavy",
                    }
                    .into(),
                )
            }),
            VerticalAlign => style.vertical_align.as_ref().map(|v| {
                Value::Text(
                    match v {
                        oo_schema::VerticalAlign::Baseline => "baseline",
                        oo_schema::VerticalAlign::Superscript => "superscript",
                        oo_schema::VerticalAlign::Subscript => "subscript",
                    }
                    .into(),
                )
            }),
        }
        .unwrap_or(Value::Clear)
    }
}

impl ValueChange {
    pub(super) fn patch(&self) -> Result<InlineStylePatch, AppError> {
        let mut patch = InlineStylePatch::default();
        let invalid = || AppError::BadRequest("格式建议的目标值无效".into());
        let text = || match &self.value {
            Value::Text(s) => Ok(Some(s.clone())),
            Value::Clear => Ok(None),
            _ => Err(invalid()),
        };
        let number = || match self.value {
            Value::Number(n) if n.is_finite() => Ok(Some(n)),
            Value::Clear => Ok(None),
            _ => Err(invalid()),
        };
        match self.attribute {
            Attribute::FontFamily => patch.font_family = Some(text()?),
            Attribute::Color => patch.color = Some(text()?),
            Attribute::Highlight => patch.highlight = Some(text()?),
            Attribute::Shading => patch.shading = Some(text()?),
            Attribute::FontSize => patch.font_size = Some(number()?),
            Attribute::FontSizeStep => {
                let step = number()?.ok_or_else(invalid)?;
                if step.abs() != 1.0 {
                    return Err(invalid());
                }
                patch.font_size_step = Some(step as i8);
            }
            Attribute::LetterSpacing => patch.letter_spacing = Some(number()?),
            Attribute::CharScale => {
                let n = number()?;
                if n.is_some_and(|v| v.fract() != 0.0) {
                    return Err(invalid());
                }
                patch.char_scale = Some(n.map(|v| v as u16));
            }
            Attribute::UnderlineStyle => {
                use oo_schema::UnderlineStyle as Kind;
                let target = text()?;
                patch.underline = Some(Some(target.is_some()));
                patch.underline_style = Some(match target.as_deref() {
                    Some("solid") | None => None,
                    Some("double") => Some(Kind::Double),
                    Some("thick") => Some(Kind::Thick),
                    Some("dotDash") => Some(Kind::DotDash),
                    Some("dotDotDash") => Some(Kind::DotDotDash),
                    Some("dotted") => Some(Kind::Dotted),
                    Some("dashed") => Some(Kind::Dashed),
                    Some("wavy") => Some(Kind::Wavy),
                    Some("doubleWavy") => Some(Kind::DoubleWavy),
                    _ => return Err(invalid()),
                });
            }
            Attribute::VerticalAlign => {
                patch.vertical_align = Some(match text()?.as_deref() {
                    Some("baseline") => Some(VerticalAlign::Baseline),
                    Some("superscript") => Some(VerticalAlign::Superscript),
                    Some("subscript") => Some(VerticalAlign::Subscript),
                    None => None,
                    _ => return Err(invalid()),
                })
            }
        }
        patch
            .validate()
            .map_err(|e| AppError::BadRequest(e.to_string()))?;
        Ok(patch)
    }

    pub(super) fn changes_anything(&self) -> Result<bool, AppError> {
        let patch = self.patch()?;
        Ok(self
            .original
            .iter()
            .any(|span| match (patch.font_size_step, &span.value) {
                (Some(step), Value::Number(size)) => {
                    if step > 0 {
                        *size < 512.0
                    } else {
                        *size > 1.0
                    }
                }
                _ => span.value != self.value,
            }))
    }

    pub(super) fn matches(
        &self,
        model: &DocumentModel,
        anchor: &DocumentReviewAnchor,
    ) -> Result<bool, AppError> {
        let mut actual: Vec<Span> = Vec::new();
        selected_styles(model, anchor, |count, style| {
            let value = self.attribute.read(style);
            if let Some(last) = actual.last_mut().filter(|span| span.value == value) {
                last.count += count;
            } else {
                actual.push(Span { count, value });
            }
        })?;
        Ok(actual == self.original)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::{json, Value as Json};
    fn change(attr: &str, value: Json) -> ValueChange {
        serde_json::from_value(
            json!({"attribute":attr,"value":value,"original":[{"value":null,"count":1}]}),
        )
        .unwrap()
    }

    #[test]
    fn validates_proposed_values_before_persistence() {
        for (key, value) in [
            ("fontSize", json!(0)),
            ("fontSize", json!(513)),
            ("color", json!("red")),
            ("highlight", json!("#xyz")),
            ("fontFamily", json!(" ")),
            ("charScale", json!(75.5)),
            ("letterSpacing", json!(129)),
            ("verticalAlign", json!("top")),
            ("fontSizeStep", json!(0)),
            ("fontSizeStep", Json::Null),
        ] {
            assert!(change(key, value).changes_anything().is_err(), "{key}");
        }
        assert!(
            serde_json::from_value::<ValueChange>(json!({"attribute":"color","original":[]}))
                .is_err()
        );
        assert!(serde_json::from_value::<ValueChange>(
            json!({"attribute":"color","value":null,"original":[{"count":2}]})
        )
        .is_err());
        assert_eq!(
            change("color", Json::Null).patch().unwrap().color,
            Some(None)
        );
        assert_eq!(
            change("fontSize", json!(10.5)).patch().unwrap().font_size,
            Some(Some(10.5))
        );
        let wavy = change("underlineStyle", json!("wavy")).patch().unwrap();
        assert_eq!(wavy.underline, Some(Some(true)));
        assert_eq!(
            wavy.underline_style,
            Some(Some(oo_schema::UnderlineStyle::Wavy))
        );
        assert!(change("underlineStyle", json!("unknown")).patch().is_err());
        assert!(!change("shading", Json::Null).changes_anything().unwrap());
    }
}
