//! Reserved card type IDs within the open whiteboard scene element schema.
use super::{SceneElement, SchemaValidationError};
use serde_json::Value;

use super::web_link;

pub(super) fn validate_card(el: &SceneElement) -> Result<(), SchemaValidationError> {
    let string = |key: &str| {
        el.attrs
            .get(key)
            .and_then(Value::as_str)
            .unwrap_or_default()
    };
    let id = |s: &str| {
        !s.is_empty()
            && s.len() <= 128
            && s.bytes()
                .all(|c| c.is_ascii_alphanumeric() || matches!(c, b'-' | b'_'))
    };
    let label = |s: &str| {
        !s.trim().is_empty() && s.chars().count() <= 255 && !s.chars().any(char::is_control)
    };
    let (keys, valid): (&[&str], bool) = match el.type_id.as_str() {
        "whiteboard.link" => (
            &["title", "href"],
            label(string("title")) && web_link(string("href")).is_some(),
        ),
        "whiteboard.artifact" => (&["targetId"], id(string("targetId"))),
        "whiteboard.attachment" => {
            let name = string("fileName");
            (
                &["assetId", "fileName", "size"],
                id(string("assetId"))
                    && label(name)
                    && !matches!(name, "." | "..")
                    && !name.contains(['/', '\\'])
                    && el
                        .attrs
                        .get("size")
                        .and_then(Value::as_u64)
                        .is_some_and(|size| (1..=(1u64 << 53) - 1).contains(&size)),
            )
        }
        _ => return Ok(()),
    };
    if !valid
        || !el.children.is_empty()
        || el.attrs.get("locked").is_some_and(|v| !v.is_boolean())
        || el
            .attrs
            .keys()
            .any(|key| key != "locked" && !keys.contains(&key.as_str()))
    {
        return Err(SchemaValidationError::InvalidValue(format!(
            "白板卡片 {} 的内容或引用无效",
            el.id
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{AssetReferenceSource, WhiteboardModel};
    use serde_json::json;

    fn board(kind: &str, attrs: Value) -> WhiteboardModel {
        WhiteboardModel {
            elements: vec![SceneElement {
                id: "card".into(),
                type_id: format!("whiteboard.{kind}"),
                attrs: attrs.as_object().unwrap().clone(),
                ..Default::default()
            }],
            ..Default::default()
        }
    }

    #[test]
    fn cards_validate_web_links_and_only_store_target_identity() {
        for href in [
            "javascript:alert(1)",
            "file:///tmp",
            "https://",
            "https://a:b@example.com",
            "//example.com",
            "https://a\nb",
        ] {
            assert!(board("link", json!({"title":"链接", "href":href}))
                .validate()
                .is_err());
        }
        assert!(board(
            "link",
            json!({"title":"站点","href":"https://example.org/文档?x=1&y=2"})
        )
        .validate()
        .is_ok());
        assert!(
            board("artifact", json!({"targetId":"abc-12","locked":true}))
                .validate()
                .is_ok()
        );
        assert!(board("artifact", json!({"targetId":"../x"}))
            .validate()
            .is_err());
        assert!(
            board("artifact", json!({"targetId":"abc","title":"private"}))
                .validate()
                .is_err()
        );
        assert!(board("custom", json!({"unknown":[1,2]})).validate().is_ok());
    }

    #[test]
    fn file_cards_bind_name_and_size_to_each_asset_reference() {
        let mut file = board(
            "attachment",
            json!({"assetId":"file-1","fileName":"项目.txt","size":42}),
        );
        assert!(file.validate().is_ok());
        let mut copy = file.elements[0].clone();
        copy.id = "copy".into();
        file.elements.push(copy);
        let refs = file.asset_references();
        assert_eq!(refs.len(), 2);
        assert_eq!(refs[0].expected_file_name.as_deref(), Some("项目.txt"));
        assert_eq!(refs[0].expected_size, Some(42));
        assert_eq!(refs[1], refs[0]);
        for (key, value) in [
            ("fileName", json!("../x")),
            ("size", json!(0)),
            ("assetId", json!(".")),
            ("data", json!("bytes")),
        ] {
            let mut bad = file.clone();
            bad.elements[0].attrs.insert(key.into(), value);
            assert!(bad.validate().is_err());
        }
    }
}
