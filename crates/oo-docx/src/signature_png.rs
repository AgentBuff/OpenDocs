//! Pure-Rust anti-aliased PNG rasterizer for `oo.signature` vector strokes.
//!
//! Used during DOCX export so handwritten electronic signatures embed directly as crisp
//! WordprocessingML images (`word/media/signature-*.png`) without bloating the persisted
//! `DocumentModel` JSON or introducing external imaging crates.

use serde_json::Value;

pub const SIGNATURE_PNG_WIDTH: u32 = 640;
pub const SIGNATURE_PNG_HEIGHT: u32 = 186;
/// 3.6 in × 1.05 in in English Metric Units (914400 EMU/inch), matching 640:186 aspect.
pub const SIGNATURE_EMU_CX: u32 = 3_291_840;
pub const SIGNATURE_EMU_CY: u32 = 960_120;

/// Renders an `oo.signature` payload's `strokes` into a standard RGB PNG buffer.
/// Returns `None` if there are no drawable vector strokes.
pub fn render_signature_png(raw: &Value) -> Option<Vec<u8>> {
    let strokes: Vec<&str> = raw
        .get("strokes")
        .and_then(Value::as_array)?
        .iter()
        .filter_map(Value::as_str)
        .filter(|s| !s.trim().is_empty())
        .collect();
    if strokes.is_empty() {
        return None;
    }

    let (vw, vh) = detect_view_box(raw, &strokes);
    let ink = raw
        .get("inkColor")
        .and_then(Value::as_str)
        .and_then(parse_hex_rgb)
        .unwrap_or((17, 24, 39)); // #111827
    let base_stroke_width = raw
        .get("strokeWidth")
        .and_then(Value::as_f64)
        .map(|v| (v as f32).clamp(1.2, 8.0))
        .unwrap_or(2.6);

    let width = SIGNATURE_PNG_WIDTH as usize;
    let height = SIGNATURE_PNG_HEIGHT as usize;
    let mut rgb = vec![255u8; width * height * 3];

    // Subtle crisp card border (#E2E8F0) and faint signing baseline (#F1F5F9).
    let border = (226u8, 232u8, 240u8);
    for x in 0..width {
        set_pixel(&mut rgb, width, height, x, 0, border);
        set_pixel(&mut rgb, width, height, x, height - 1, border);
    }
    for y in 0..height {
        set_pixel(&mut rgb, width, height, 0, y, border);
        set_pixel(&mut rgb, width, height, width - 1, y, border);
    }
    let guide = (241u8, 245u8, 249u8);
    let guide_y = (height * 4) / 5;
    for x in 24..(width - 24) {
        if (x / 6) % 2 == 0 {
            set_pixel(&mut rgb, width, height, x, guide_y, guide);
        }
    }

    // Uniform scale preserving aspect ratio inside padded drawing box.
    let pad_x = 18.0f32;
    let pad_y = 12.0f32;
    let avail_w = (width as f32) - pad_x * 2.0;
    let avail_h = (height as f32) - pad_y * 2.0;
    let scale = (avail_w / vw).min(avail_h / vh);
    let offset_x = pad_x + (avail_w - vw * scale) * 0.5;
    let offset_y = pad_y + (avail_h - vh * scale) * 0.5;
    let radius = (base_stroke_width * scale * 0.52).clamp(1.2, 6.5);

    let mut drew_any = false;
    for path in &strokes {
        let segments = flatten_svg_path(path);
        for (p0, p1) in segments {
            let x0 = offset_x + p0.0 * scale;
            let y0 = offset_y + p0.1 * scale;
            let x1 = offset_x + p1.0 * scale;
            let y1 = offset_y + p1.1 * scale;
            draw_aa_segment(&mut rgb, width, height, x0, y0, x1, y1, radius, ink);
            drew_any = true;
        }
    }

    if !drew_any {
        return None;
    }

    Some(encode_rgb_png(
        SIGNATURE_PNG_WIDTH,
        SIGNATURE_PNG_HEIGHT,
        &rgb,
    ))
}

fn detect_view_box(raw: &Value, strokes: &[&str]) -> (f32, f32) {
    if let Some(arr) = raw.get("viewBox").and_then(Value::as_array) {
        if arr.len() == 2 {
            if let (Some(w), Some(h)) = (arr[0].as_f64(), arr[1].as_f64()) {
                if w > 10.0 && h > 10.0 {
                    return (w as f32, h as f32);
                }
            }
        }
    }
    // Auto-detect whether legacy [320, 88] or modern [480, 140] coordinates were recorded.
    let mut max_x = 0.0f32;
    let mut max_y = 0.0f32;
    for path in strokes {
        for (p0, p1) in flatten_svg_path(path) {
            max_x = max_x.max(p0.0).max(p1.0);
            max_y = max_y.max(p0.1).max(p1.1);
        }
    }
    if max_x > 325.0 || max_y > 92.0 {
        (480.0, 140.0)
    } else {
        (320.0, 88.0)
    }
}

fn parse_hex_rgb(hex: &str) -> Option<(u8, u8, u8)> {
    let trimmed = hex.trim().strip_prefix('#')?;
    if trimmed.len() == 6 {
        let r = u8::from_str_radix(&trimmed[0..2], 16).ok()?;
        let g = u8::from_str_radix(&trimmed[2..4], 16).ok()?;
        let b = u8::from_str_radix(&trimmed[4..6], 16).ok()?;
        Some((r, g, b))
    } else if trimmed.len() == 3 {
        let r = u8::from_str_radix(&trimmed[0..1], 16).ok()? * 17;
        let g = u8::from_str_radix(&trimmed[1..2], 16).ok()? * 17;
        let b = u8::from_str_radix(&trimmed[2..3], 16).ok()? * 17;
        Some((r, g, b))
    } else {
        None
    }
}

#[derive(Debug)]
enum PathToken {
    Cmd(char),
    Num(f32),
}

fn tokenize_path(d: &str) -> Vec<PathToken> {
    let mut tokens = Vec::new();
    let bytes = d.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch.is_ascii_whitespace() || ch == ',' {
            i += 1;
            continue;
        }
        if ch.is_ascii_alphabetic() {
            tokens.push(PathToken::Cmd(ch));
            i += 1;
            continue;
        }
        let start = i;
        if bytes[i] == b'+' || bytes[i] == b'-' {
            i += 1;
        }
        let mut seen_dot = false;
        while i < bytes.len() {
            let b = bytes[i];
            if b.is_ascii_digit() {
                i += 1;
            } else if b == b'.' && !seen_dot {
                seen_dot = true;
                i += 1;
            } else if (b == b'e' || b == b'E') && i + 1 < bytes.len() {
                i += 1;
                if bytes[i] == b'+' || bytes[i] == b'-' {
                    i += 1;
                }
            } else {
                break;
            }
        }
        if i > start {
            if let Ok(num) = d[start..i].parse::<f32>() {
                if num.is_finite() {
                    tokens.push(PathToken::Num(num));
                }
            }
        } else {
            i += 1;
        }
    }
    tokens
}

fn flatten_svg_path(d: &str) -> Vec<((f32, f32), (f32, f32))> {
    let tokens = tokenize_path(d);
    let mut segments = Vec::new();
    let mut i = 0usize;
    let mut cmd: Option<char> = None;
    let mut cur = (0.0f32, 0.0f32);
    let mut start = (0.0f32, 0.0f32);
    let mut had_move_segment = false;

    let read_num = |idx: &mut usize| -> Option<f32> {
        match tokens.get(*idx) {
            Some(PathToken::Num(n)) => {
                *idx += 1;
                Some(*n)
            }
            _ => None,
        }
    };

    while i < tokens.len() {
        if let Some(PathToken::Cmd(c)) = tokens.get(i) {
            cmd = Some(*c);
            i += 1;
        }
        let Some(c) = cmd else {
            break;
        };
        match c {
            'M' | 'm' => {
                let (Some(x), Some(y)) = (read_num(&mut i), read_num(&mut i)) else {
                    break;
                };
                cur = if c == 'm' {
                    (cur.0 + x, cur.1 + y)
                } else {
                    (x, y)
                };
                start = cur;
                had_move_segment = false;
                // Subsequent coordinate pairs after M/m are implicit L/l commands.
                cmd = Some(if c == 'm' { 'l' } else { 'L' });
                // If this path only has a single dot (M x y with no following segment), draw a dot.
                if !matches!(tokens.get(i), Some(PathToken::Num(_))) {
                    segments.push((cur, cur));
                }
            }
            'L' | 'l' => {
                let (Some(x), Some(y)) = (read_num(&mut i), read_num(&mut i)) else {
                    break;
                };
                let next = if c == 'l' {
                    (cur.0 + x, cur.1 + y)
                } else {
                    (x, y)
                };
                segments.push((cur, next));
                cur = next;
                had_move_segment = true;
            }
            'H' | 'h' => {
                let Some(x) = read_num(&mut i) else { break };
                let next = (if c == 'h' { cur.0 + x } else { x }, cur.1);
                segments.push((cur, next));
                cur = next;
                had_move_segment = true;
            }
            'V' | 'v' => {
                let Some(y) = read_num(&mut i) else { break };
                let next = (cur.0, if c == 'v' { cur.1 + y } else { y });
                segments.push((cur, next));
                cur = next;
                had_move_segment = true;
            }
            'Q' | 'q' => {
                let (Some(cx), Some(cy), Some(x), Some(y)) = (
                    read_num(&mut i),
                    read_num(&mut i),
                    read_num(&mut i),
                    read_num(&mut i),
                ) else {
                    break;
                };
                let p0 = cur;
                let p1 = if c == 'q' {
                    (cur.0 + cx, cur.1 + cy)
                } else {
                    (cx, cy)
                };
                let p2 = if c == 'q' {
                    (cur.0 + x, cur.1 + y)
                } else {
                    (x, y)
                };
                let steps = 10;
                let mut prev = p0;
                for s in 1..=steps {
                    let t = s as f32 / steps as f32;
                    let mt = 1.0 - t;
                    let pt = (
                        mt * mt * p0.0 + 2.0 * mt * t * p1.0 + t * t * p2.0,
                        mt * mt * p0.1 + 2.0 * mt * t * p1.1 + t * t * p2.1,
                    );
                    segments.push((prev, pt));
                    prev = pt;
                }
                cur = p2;
                had_move_segment = true;
            }
            'C' | 'c' => {
                let (Some(c1x), Some(c1y), Some(c2x), Some(c2y), Some(x), Some(y)) = (
                    read_num(&mut i),
                    read_num(&mut i),
                    read_num(&mut i),
                    read_num(&mut i),
                    read_num(&mut i),
                    read_num(&mut i),
                ) else {
                    break;
                };
                let p0 = cur;
                let p1 = if c == 'c' {
                    (cur.0 + c1x, cur.1 + c1y)
                } else {
                    (c1x, c1y)
                };
                let p2 = if c == 'c' {
                    (cur.0 + c2x, cur.1 + c2y)
                } else {
                    (c2x, c2y)
                };
                let p3 = if c == 'c' {
                    (cur.0 + x, cur.1 + y)
                } else {
                    (x, y)
                };
                let steps = 14;
                let mut prev = p0;
                for s in 1..=steps {
                    let t = s as f32 / steps as f32;
                    let mt = 1.0 - t;
                    let pt = (
                        mt * mt * mt * p0.0
                            + 3.0 * mt * mt * t * p1.0
                            + 3.0 * mt * t * t * p2.0
                            + t * t * t * p3.0,
                        mt * mt * mt * p0.1
                            + 3.0 * mt * mt * t * p1.1
                            + 3.0 * mt * t * t * p2.1
                            + t * t * t * p3.1,
                    );
                    segments.push((prev, pt));
                    prev = pt;
                }
                cur = p3;
                had_move_segment = true;
            }
            'Z' | 'z' => {
                if had_move_segment {
                    segments.push((cur, start));
                }
                cur = start;
                cmd = None;
            }
            _ => {
                // Skip unknown command numbers gracefully.
                if read_num(&mut i).is_none() {
                    cmd = None;
                }
            }
        }
    }
    segments
}

fn set_pixel(rgb: &mut [u8], width: usize, height: usize, x: usize, y: usize, color: (u8, u8, u8)) {
    if x < width && y < height {
        let idx = (y * width + x) * 3;
        rgb[idx] = color.0;
        rgb[idx + 1] = color.1;
        rgb[idx + 2] = color.2;
    }
}

#[allow(clippy::too_many_arguments)]
fn draw_aa_segment(
    rgb: &mut [u8],
    width: usize,
    height: usize,
    x0: f32,
    y0: f32,
    x1: f32,
    y1: f32,
    radius: f32,
    color: (u8, u8, u8),
) {
    let margin = radius + 1.5;
    let min_x = ((x0.min(x1) - margin).floor() as isize).clamp(0, width as isize - 1) as usize;
    let max_x = ((x0.max(x1) + margin).ceil() as isize).clamp(0, width as isize - 1) as usize;
    let min_y = ((y0.min(y1) - margin).floor() as isize).clamp(0, height as isize - 1) as usize;
    let max_y = ((y0.max(y1) + margin).ceil() as isize).clamp(0, height as isize - 1) as usize;

    let dx = x1 - x0;
    let dy = y1 - y0;
    let len_sq = dx * dx + dy * dy;

    for py in min_y..=max_y {
        let fy = py as f32 + 0.5;
        for px in min_x..=max_x {
            let fx = px as f32 + 0.5;
            let t = if len_sq > 1e-6 {
                (((fx - x0) * dx + (fy - y0) * dy) / len_sq).clamp(0.0, 1.0)
            } else {
                0.0
            };
            let cx = x0 + t * dx;
            let cy = y0 + t * dy;
            let dist = ((fx - cx).powi(2) + (fy - cy).powi(2)).sqrt();
            let alpha = (radius + 0.65 - dist).clamp(0.0, 1.0);
            if alpha <= 0.0 {
                continue;
            }
            let idx = (py * width + px) * 3;
            let inv = 1.0 - alpha;
            rgb[idx] = (rgb[idx] as f32 * inv + color.0 as f32 * alpha).round() as u8;
            rgb[idx + 1] = (rgb[idx + 1] as f32 * inv + color.1 as f32 * alpha).round() as u8;
            rgb[idx + 2] = (rgb[idx + 2] as f32 * inv + color.2 as f32 * alpha).round() as u8;
        }
    }
}

/// Encodes an RGB8 pixel buffer into a spec-compliant PNG using stored DEFLATE blocks
/// (compressed cleanly by the enclosing `.docx` ZIP archive).
fn encode_rgb_png(width: u32, height: u32, rgb: &[u8]) -> Vec<u8> {
    let row_bytes = (width as usize) * 3;
    let mut raw = Vec::with_capacity((row_bytes + 1) * (height as usize));
    for y in 0..(height as usize) {
        raw.push(0u8); // Filter type 0 (None)
        let start = y * row_bytes;
        raw.extend_from_slice(&rgb[start..start + row_bytes]);
    }

    let zlib = wrap_zlib_stored(&raw);
    let mut png = Vec::with_capacity(zlib.len() + 64);
    png.extend_from_slice(b"\x89PNG\r\n\x1a\n");

    let mut ihdr = Vec::with_capacity(13);
    ihdr.extend_from_slice(&width.to_be_bytes());
    ihdr.extend_from_slice(&height.to_be_bytes());
    ihdr.push(8); // bit depth
    ihdr.push(2); // color type: Truecolor RGB
    ihdr.push(0); // compression
    ihdr.push(0); // filter
    ihdr.push(0); // interlace
    push_png_chunk(&mut png, b"IHDR", &ihdr);
    push_png_chunk(&mut png, b"IDAT", &zlib);
    push_png_chunk(&mut png, b"IEND", &[]);
    png
}

fn wrap_zlib_stored(data: &[u8]) -> Vec<u8> {
    let max_block = 65_535usize;
    let blocks = data.len().div_ceil(max_block).max(1);
    let mut out = Vec::with_capacity(2 + data.len() + blocks * 5 + 4);
    out.push(0x78); // CMF: deflate, 32K window
    out.push(0x01); // FLG: no dict, check bits valid (0x7801 % 31 == 0)

    let mut offset = 0usize;
    loop {
        let remaining = data.len() - offset;
        let len = remaining.min(max_block);
        let is_final = offset + len >= data.len();
        out.push(if is_final { 0x01 } else { 0x00 });
        let len16 = len as u16;
        out.extend_from_slice(&len16.to_le_bytes());
        out.extend_from_slice(&(!len16).to_le_bytes());
        out.extend_from_slice(&data[offset..offset + len]);
        offset += len;
        if is_final {
            break;
        }
    }

    out.extend_from_slice(&adler32(data).to_be_bytes());
    out
}

fn push_png_chunk(out: &mut Vec<u8>, chunk_type: &[u8; 4], payload: &[u8]) {
    out.extend_from_slice(&(payload.len() as u32).to_be_bytes());
    out.extend_from_slice(chunk_type);
    out.extend_from_slice(payload);
    let mut crc_input = Vec::with_capacity(4 + payload.len());
    crc_input.extend_from_slice(chunk_type);
    crc_input.extend_from_slice(payload);
    out.extend_from_slice(&crc32(&crc_input).to_be_bytes());
}

fn adler32(data: &[u8]) -> u32 {
    const MOD: u32 = 65_521;
    let mut a = 1u32;
    let mut b = 0u32;
    for &byte in data {
        a = (a + byte as u32) % MOD;
        b = (b + a) % MOD;
    }
    (b << 16) | a
}

fn crc32(data: &[u8]) -> u32 {
    let mut crc = 0xFFFF_FFFFu32;
    for &byte in data {
        crc ^= byte as u32;
        for _ in 0..8 {
            let mask = (crc & 1).wrapping_neg();
            crc = (crc >> 1) ^ (0xEDB8_8320 & mask);
        }
    }
    !crc
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn renders_valid_png_with_ink_pixels_for_bezier_and_line_strokes() {
        let raw = json!({
            "signer": "张明",
            "signedAt": "2026-12-11",
            "viewBox": [480, 140],
            "inkColor": "#1D4ED8",
            "strokeWidth": 3.0,
            "strokes": [
                "M 46 82 C 86 24 148 26 172 86",
                "M 210 60 Q 260 20 320 76 L 380 70"
            ]
        });
        let png = render_signature_png(&raw).expect("renders PNG");
        assert!(png.starts_with(b"\x89PNG\r\n\x1a\n"));
        assert_eq!(&png[12..16], b"IHDR");
        let w = u32::from_be_bytes(png[16..20].try_into().unwrap());
        let h = u32::from_be_bytes(png[20..24].try_into().unwrap());
        assert_eq!((w, h), (SIGNATURE_PNG_WIDTH, SIGNATURE_PNG_HEIGHT));
        assert!(png.ends_with(b"IEND\xaeB`\x82"));
    }

    #[test]
    fn returns_none_when_signature_has_no_strokes() {
        let raw = json!({ "signer": "待签署", "strokes": [] });
        assert!(render_signature_png(&raw).is_none());
    }
}
