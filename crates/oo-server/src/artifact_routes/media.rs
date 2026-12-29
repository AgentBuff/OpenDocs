//! Single byte ranges for browser playback. The caller authorizes the asset
//! and verifies the stored object before we return any bytes or size metadata.
use axum::body::Bytes;
use axum::http::{header, HeaderMap, Method, StatusCode};
use axum::response::{IntoResponse, Response};
use std::ops::Range;

#[derive(Debug, PartialEq)]
enum Selection {
    Full,
    Partial(Range<usize>),
    Unsatisfiable,
}

fn select(value: &str, len: usize) -> Selection {
    use Selection::*;
    let Some((unit, range)) = value.trim().split_once('=') else {
        return Full;
    };
    if !unit.eq_ignore_ascii_case("bytes") {
        return Full;
    }
    let Some((start, end)) = range.trim().split_once('-') else {
        return Full;
    };
    // Ignore malformed and multipart requests. Saturate overlong decimal
    // fields so a large end is clamped and a large start cannot wrap around.
    fn number(digits: &str) -> Option<usize> {
        (!digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit()))
            .then(|| digits.parse().unwrap_or(usize::MAX))
    }
    if start.is_empty() {
        return match number(end) {
            None => Full,
            Some(0) => Unsatisfiable,
            Some(_) if len == 0 => Unsatisfiable,
            Some(count) => Partial(len.saturating_sub(count)..len),
        };
    }
    let Some(start) = number(start) else {
        return Full;
    };
    let stop = if end.is_empty() {
        len
    } else {
        let Some(last) = number(end) else { return Full };
        if last < start {
            return Full;
        }
        last.saturating_add(1).min(len)
    };
    if start >= len {
        Unsatisfiable
    } else {
        Partial(start..stop)
    }
}

pub(super) fn response(method: &Method, headers: &HeaderMap, data: Vec<u8>) -> Response {
    let bytes = Bytes::from(data);
    let len = bytes.len();
    // There is no strong validator for If-Range. Serve a complete response
    // when the caller requires a match, or submits more than one range.
    let selection = if method == Method::GET
        && !headers.contains_key(header::IF_RANGE)
        && headers.get_all(header::RANGE).iter().count() == 1
    {
        headers
            .get(header::RANGE)
            .and_then(|v| v.to_str().ok())
            .map(|range| select(range, len))
            .unwrap_or(Selection::Full)
    } else {
        Selection::Full
    };
    let mut result = match selection {
        Selection::Full => bytes.into_response(),
        Selection::Partial(range) => {
            let value = format!("bytes {}-{}/{len}", range.start, range.end - 1);
            (
                StatusCode::PARTIAL_CONTENT,
                [(header::CONTENT_RANGE, value)],
                bytes.slice(range),
            )
                .into_response()
        }
        Selection::Unsatisfiable => (
            StatusCode::RANGE_NOT_SATISFIABLE,
            [(header::CONTENT_RANGE, format!("bytes */{len}"))],
        )
            .into_response(),
    };
    result.headers_mut().insert(
        header::ACCEPT_RANGES,
        header::HeaderValue::from_static("bytes"),
    );
    result
}

#[cfg(test)]
mod tests {
    use super::{select, Selection::*};

    #[test]
    fn supports_closed_open_and_suffix_requests() {
        assert_eq!(select("bytes=0-0", 10), Partial(0..1));
        assert_eq!(select("bytes=4-", 10), Partial(4..10));
        assert_eq!(select("Bytes=-4", 10), Partial(6..10));
        assert_eq!(select("bytes=-11", 10), Partial(0..10));
        assert_eq!(select("bytes=9-18446744073709551616", 10), Partial(9..10));
    }
    #[test]
    fn distinguishes_out_of_bounds_from_unsupported_ranges() {
        for value in ["bytes=10-", "bytes=-0", "bytes=18446744073709551616-"] {
            assert_eq!(select(value, 10), Unsatisfiable);
        }
        assert_eq!(select("bytes=-1", 0), Unsatisfiable);
        for value in [
            "items=2-3",
            "bytes=1-2,4-5",
            "bytes=8-3",
            "bytes=-",
            "bytes=+1-",
            "bytes=2-abc",
        ] {
            assert_eq!(select(value, 10), Full);
        }
    }
}
