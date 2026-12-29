//! Character data shared by the streaming XML importers.
use quick_xml::events::Event;
use std::borrow::Cow;

/// quick-xml emits references separately from text. Decode each fragment once,
/// preserving whitespace and refusing unknown entities without loading a DTD.
pub fn text<'a>(fragment: &Event<'a>) -> quick_xml::Result<Cow<'a, str>> {
    match fragment {
        Event::Text(value) => Ok(value.decode()?),
        Event::GeneralRef(value) => {
            let name = value.decode()?;
            let decoded = quick_xml::escape::unescape(&format!("&{name};"))?.into_owned();
            Ok(Cow::Owned(decoded))
        }
        _ => unreachable!("expected XML character data"),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn read(xml: &str) -> quick_xml::Result<String> {
        let mut reader = quick_xml::Reader::from_str(xml);
        let mut output = String::new();
        loop {
            match reader.read_event()? {
                e @ (Event::Text(_) | Event::GeneralRef(_)) => output.push_str(&text(&e)?),
                Event::Eof => return Ok(output),
                _ => {}
            }
        }
    }

    #[test]
    fn references_are_resolved_once_between_text_fragments() {
        assert_eq!(
            read("<t>中 &amp; &#x1F600;&#33; &amp;lt;</t>").unwrap(),
            "中 & 😀! &lt;"
        );
        assert!(read("<t>&unknown;</t>").is_err());
    }
}
