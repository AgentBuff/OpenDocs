//! Stable display formats shared by TEXT and HTML. CSV/TSV and typed files keep
//! their values. Unknown custom codes are left to the caller's fallback.
use super::*;

pub(crate) fn display_number(n: f64, code: &str, system: DateSystem) -> Option<String> {
    if !n.is_finite() {
        return None;
    }
    let code = code.to_ascii_lowercase();
    match code.as_str() {
        "general" | "@" => Some(n.to_string()),
        "h:mm"
        | "hh:mm"
        | "h:mm:ss"
        | "hh:mm:ss"
        | "[h]:mm:ss"
        | "mm-dd-yy"
        | "yyyy-mm-dd"
        | "yyyy/mm/dd"
        | "yyyy-mm-dd hh:mm:ss"
        | "m/d/yy h:mm" => {
            if !(0.0..2_958_466.0).contains(&n) {
                return Some("########".into());
            }
            let with_time = code.contains(':');
            let seconds = code.ends_with(":ss");
            let units = if seconds { 86_400 } else { 1_440 };
            let ticks = if with_time {
                (n * units as f64).round() as u64
            } else {
                n.floor() as u64 * units
            };
            let day = ticks / units;
            let mut s = String::new();
            if code.contains('d') {
                let serial = day
                    + if system == DateSystem::Excel1904 {
                        1462
                    } else {
                        0
                    };
                if !(1..=2_958_465).contains(&serial) {
                    return Some("########".into());
                }
                let (y, m, d) = ymd_from_serial_system(day as f64, system);
                s = match code.as_str() {
                    "mm-dd-yy" => format!("{m:02}-{d:02}-{:02}", y % 100),
                    "m/d/yy h:mm" => format!("{m}/{d}/{:02}", y % 100),
                    "yyyy/mm/dd" => format!("{y:04}/{m:02}/{d:02}"),
                    _ => format!("{y:04}-{m:02}-{d:02}"),
                };
                if with_time {
                    s.push(' ');
                }
            }
            if with_time {
                let mins = if seconds { ticks / 60 } else { ticks };
                let hour = if code.starts_with("[h]") {
                    mins / 60
                } else {
                    mins / 60 % 24
                };
                s.push_str(&if code.contains("hh:") {
                    format!("{hour:02}")
                } else {
                    hour.to_string()
                });
                s.push_str(&format!(":{:02}", mins % 60));
                if seconds {
                    s.push_str(&format!(":{:02}", ticks % 60));
                }
            }
            Some(s)
        }
        _ => decimal(n, &code),
    }
}

fn decimal(n: f64, code: &str) -> Option<String> {
    let currency = code
        .chars()
        .next()
        .filter(|c| matches!(c, '¥' | '$' | '€' | '£'));
    let code = currency.map_or(code, |c| &code[c.len_utf8()..]);
    let percent = code.ends_with('%');
    if currency.is_some() && percent {
        return None;
    }
    let code = code.strip_suffix('%').unwrap_or(code);
    let group = code.starts_with("#,##");
    let code = code.strip_prefix("#,##").unwrap_or(code);
    let (integer, fraction) = code.split_once('.').unwrap_or((code, ""));
    if !(1..=15).contains(&integer.len())
        || fraction.len() > 15
        || code.ends_with('.')
        || !integer.bytes().chain(fraction.bytes()).all(|b| b == b'0')
    {
        return None;
    }
    // Work from the shortest decimal spelling so a tie (1.005, for example)
    // rounds away from zero without multiplying a binary float by 100.
    let raw = n.abs().to_string();
    let before = raw.find('.').unwrap_or(raw.len()) + if percent { 2 } else { 0 };
    let keep = before + fraction.len();
    let mut digits: Vec<_> = raw.bytes().filter(u8::is_ascii_digit).collect();
    let up = digits.get(keep).is_some_and(|d| *d >= b'5');
    digits.resize(keep, b'0');
    if up {
        let mut carry = true;
        for d in digits.iter_mut().rev() {
            if *d != b'9' {
                *d += 1;
                carry = false;
                break;
            }
            *d = b'0';
        }
        if carry {
            digits.insert(0, b'1');
        }
    }
    let (whole, decimals) = digits.split_at(digits.len() - fraction.len());
    let whole = std::str::from_utf8(whole).ok()?.trim_start_matches('0');
    let padded = format!("{whole:0>width$}", width = integer.len());
    let mut out = String::new();
    if n < 0. {
        out.push('-');
    }
    if let Some(c) = currency {
        out.push(c);
    }
    for (i, c) in padded.chars().enumerate() {
        if group && i > 0 && (padded.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(c);
    }
    if !fraction.is_empty() {
        out.push('.');
        out.push_str(std::str::from_utf8(decimals).ok()?);
    }
    if percent {
        out.push('%');
    }
    Some(out)
}
