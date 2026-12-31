//! Excel serial calendars. Workday arithmetic counts complete weeks at once,
//! even for whole-column holiday lists or offsets spanning thousands of years.
use super::*;

fn invalid(at: &CellAddress, message: &str) -> FormulaCalculationError {
    FormulaCalculationError::TypeMismatch {
        cell: at.clone(),
        operation: message.into(),
    }
}

fn offset(system: DateSystem) -> i64 {
    if system == DateSystem::Excel1904 {
        1462
    } else {
        0
    }
}

fn serial(n: f64, system: DateSystem) -> Option<i64> {
    (n >= 0.0 && n < (2_958_466 - offset(system)) as f64).then_some(n as i64)
}

fn digits(s: &str, max: usize) -> Option<i64> {
    if s.is_empty() || s.len() > max || !s.bytes().all(|c| c.is_ascii_digit()) {
        return None;
    }
    s.parse().ok()
}

// Accept unambiguous year-first dates from the editor, including Chinese date text.
fn date_text(s: &str, system: DateSystem) -> Option<i64> {
    let date = s.trim();
    let date = if let Some((d, t)) = date.split_once([' ', 'T']) {
        clock(t)?;
        d
    } else {
        date
    };
    let (y, m, d) = if let Some((y, md)) = date.split_once('年') {
        let (m, d) = md.strip_suffix('日')?.split_once('月')?;
        (y, m, d)
    } else {
        let sep = date
            .chars()
            .nth(4)
            .filter(|c| matches!(c, '/' | '-' | '.'))?;
        let (y, md) = date.split_once(sep)?;
        let (m, d) = md.split_once(sep)?;
        (y, m, d)
    };
    let (y, m, d) = (digits(y, 4)?, digits(m, 2)?, digits(d, 2)?);
    if y < 1900 || !(1..=12).contains(&m) || !(1..=days_in_month(y, m)).contains(&d) {
        return None;
    }
    serial(serial_from_ymd_system(y, m, d, system), system)
}

fn clock(s: &str) -> Option<f64> {
    let s = s.trim();
    let meridiem = s
        .get(s.len().saturating_sub(2)..)
        .filter(|t| t.eq_ignore_ascii_case("am") || t.eq_ignore_ascii_case("pm"));
    let time = if meridiem.is_some() {
        s[..s.len() - 2].trim_end()
    } else {
        s
    };
    let mut parts = time.split(':');
    let mut h = digits(parts.next()?, 2)?;
    let m = digits(parts.next()?, 2)?;
    let sec = digits(parts.next().unwrap_or("0"), 2)?;
    if parts.next().is_some() || m > 59 || sec > 59 || h > 23 {
        return None;
    }
    if let Some(am_pm) = meridiem {
        if !(1..=12).contains(&h) {
            return None;
        }
        h = h % 12
            + if am_pm.eq_ignore_ascii_case("pm") {
                12
            } else {
                0
            };
    }
    Some((h * 3600 + m * 60 + sec) as f64 / 86400.)
}

// Monday = 0. Use the serial weekday, including Excel's fictitious 1900 leap day.
fn weekday(day: i64, system: DateSystem) -> i64 {
    (day + offset(system) - 2).rem_euclid(7)
}

fn week_number(day: i64, system: DateSystem, mode: i64) -> Option<i64> {
    if mode == 21 {
        // The Thursday in the same ISO week determines its year.
        let thursday = day + 3 - weekday(day, system);
        let year = ymd_from_serial_system(thursday as f64, system).0;
        let jan1 = serial_from_ymd_system(year, 1, 1, system) as i64;
        return Some((thursday - jan1).div_euclid(7) + 1);
    }
    let start = week_start(mode)?;
    let year = ymd_from_serial_system(day as f64, system).0;
    let jan1 = serial_from_ymd_system(year, 1, 1, system) as i64;
    Some((day - jan1 + (weekday(jan1, system) - start).rem_euclid(7)).div_euclid(7) + 1)
}

fn week_start(mode: i64) -> Option<i64> {
    match mode {
        1 => Some(6),
        2 => Some(0),
        11..=17 => Some(mode - 11),
        _ => None,
    }
}

fn weekend(value: CalculatedValue) -> Option<u8> {
    match value {
        CalculatedValue::Text(s) if s.len() == 7 && s.bytes().all(|b| b == b'0' || b == b'1') => {
            Some(
                s.bytes()
                    .enumerate()
                    .fold(0, |bits, (i, b)| bits | ((b - b'0') << i)),
            )
        }
        CalculatedValue::Number(n) if n.fract() == 0. => match n as u8 {
            code @ 1..=7 => Some((1 << ((code + 4) % 7)) | (1 << ((code + 5) % 7))),
            code @ 11..=17 => Some(1 << ((code - 5) % 7)),
            _ => None,
        },
        _ => None,
    }
}

struct Calendar {
    system: DateSystem,
    rest: u8,
    holidays: Vec<i64>,
}

impl Calendar {
    fn scheduled(&self, day: i64) -> bool {
        self.rest & (1 << weekday(day, self.system)) == 0
    }

    fn count(&self, lo: i64, hi: i64) -> i64 {
        if hi < lo {
            return 0;
        }
        let days = hi - lo + 1;
        let weeks = days / 7;
        let tail = (0..days % 7).filter(|n| self.scheduled(lo + n)).count() as i64;
        let excluded = self.holidays.partition_point(|&d| d <= hi)
            - self.holidays.partition_point(|&d| d < lo);
        weeks * (7 - i64::from(self.rest.count_ones())) + tail - excluded as i64
    }

    fn advance(&self, start: i64, delta: i64) -> Option<i64> {
        if self.rest == 127 {
            return None;
        }
        if delta == 0 {
            return Some(start);
        }
        let limit = if delta > 0 {
            2_958_465 - offset(self.system) - start
        } else {
            start
        };
        let count = |distance| {
            if delta > 0 {
                self.count(start + 1, start + distance)
            } else {
                self.count(start - distance, start - 1)
            }
        };
        let required = delta.checked_abs()?;
        if required > count(limit) {
            return None;
        }
        let (mut left, mut right) = (1, limit);
        while left < right {
            let mid = (left + right) / 2;
            if count(mid) >= required {
                right = mid;
            } else {
                left = mid + 1;
            }
        }
        Some(start + left * delta.signum())
    }
}

impl Calculator<'_> {
    pub(super) fn calendar_day(
        &mut self,
        at: &CellAddress,
        args: &[Expr],
        index: usize,
    ) -> Result<i64, FormulaCalculationError> {
        let expr = args.get(index).ok_or_else(|| invalid(at, "缺少日期参数"))?;
        let value = self.evaluate_expression(at, expr)?;
        let system = self.model.metadata.date_system;
        match &value {
            CalculatedValue::Text(s) => {
                date_text(s, system).or_else(|| serial(s.trim().parse().ok()?, system))
            }
            _ => serial(number_value(at, value, "日期")?, system),
        }
        .ok_or_else(|| invalid(at, "无效日期或日期超出范围"))
    }

    pub(super) fn calendar_function(
        &mut self,
        at: &CellAddress,
        name: &str,
        args: &[Expr],
    ) -> Result<CalculatedValue, FormulaCalculationError> {
        let system = self.model.metadata.date_system;
        let bad = || invalid(at, "日期或时间参数无效");
        let n = match name {
            "DATE" if args.len() == 3 => {
                let mut y = self.single_number(at, args, 0)?.trunc() as i64;
                let m = self.single_number(at, args, 1)?.trunc() as i64;
                let d = self.single_number(at, args, 2)?.trunc();
                if !(0..=9999).contains(&y) || !(-120000..=120000).contains(&m) {
                    return Err(bad());
                }
                if y < 1900 {
                    y += 1900;
                }
                y += (m - 1).div_euclid(12);
                let first = serial_from_ymd_system(y, (m - 1).rem_euclid(12) + 1, 1, system);
                serial(first + d - 1., system).ok_or_else(bad)?
            }
            "DATEVALUE" | "TIMEVALUE" if args.len() == 1 => {
                let text = self.text_arg(at, args, 0)?;
                if name == "TIMEVALUE" {
                    let time = text.trim();
                    let value = clock(time).or_else(|| {
                        let (date, time) = time.split_once([' ', 'T'])?;
                        date_text(date, system)?;
                        clock(time)
                    });
                    return finite_number(at, value.ok_or_else(bad)?);
                }
                date_text(&text, system).ok_or_else(bad)?
            }
            "YEAR" | "MONTH" | "DAY" if args.len() == 1 => {
                let day = self.calendar_day(at, args, 0)?;
                let (y, m, d) = ymd_from_serial_system(day as f64, system);
                match name {
                    "YEAR" => y,
                    "MONTH" => m,
                    _ => d,
                }
            }
            "DAYS" if args.len() == 2 => {
                self.calendar_day(at, args, 0)? - self.calendar_day(at, args, 1)?
            }
            "WEEKNUM" | "WEEKDAY" | "ISOWEEKNUM" if (1..=2).contains(&args.len()) => {
                let day = self.calendar_day(at, args, 0)?;
                if name == "ISOWEEKNUM" && args.len() != 1 {
                    return Err(bad());
                }
                let mode = if name == "ISOWEEKNUM" {
                    21
                } else {
                    self.optional_number(at, args, 1, 1.)? as i64
                };
                if name == "WEEKDAY" {
                    let dow = weekday(day, system);
                    if mode == 3 {
                        dow
                    } else {
                        (dow - week_start(mode).ok_or_else(bad)?).rem_euclid(7) + 1
                    }
                } else {
                    week_number(day, system, mode).ok_or_else(bad)?
                }
            }
            "NETWORKDAYS" | "NETWORKDAYS.INTL" | "WORKDAY" | "WORKDAY.INTL" => {
                let intl = name.ends_with(".INTL");
                let holiday_index = if intl { 3 } else { 2 };
                if !(2..=holiday_index + 1).contains(&args.len()) {
                    return Err(bad());
                }
                let start = self.calendar_day(at, args, 0)?;
                let rest = match (intl, args.get(2)) {
                    (true, Some(expr)) if !matches!(expr, Expr::Omitted) => {
                        weekend(self.evaluate_expression(at, expr)?)
                            .ok_or_else(|| invalid(at, "无效的周末编号或七位休息日设置"))?
                    }
                    _ => 0b1100000,
                };
                let mut calendar = Calendar {
                    system,
                    rest,
                    holidays: Vec::new(),
                };
                if let Some(expr) = args
                    .get(holiday_index)
                    .filter(|e| !matches!(e, Expr::Omitted))
                {
                    for value in self.evaluate_values(at, expr)? {
                        let day = match value {
                            CalculatedValue::Blank => continue,
                            CalculatedValue::Number(n) => serial(n, system).ok_or_else(bad)?,
                            CalculatedValue::Text(s) if s.trim().is_empty() => continue,
                            CalculatedValue::Text(s) => match date_text(&s, system) {
                                Some(day) => day,
                                None if matches!(expr, Expr::Range { .. }) => continue,
                                None => return Err(bad()),
                            },
                            _ => return Err(bad()),
                        };
                        if calendar.scheduled(day) {
                            calendar.holidays.push(day);
                        }
                    }
                    calendar.holidays.sort_unstable();
                    calendar.holidays.dedup();
                }
                if name.starts_with("NETWORKDAYS") {
                    let end = self.calendar_day(at, args, 1)?;
                    if start <= end {
                        calendar.count(start, end)
                    } else {
                        -calendar.count(end, start)
                    }
                } else {
                    let steps = self.single_number(at, args, 1)?.trunc() as i64;
                    calendar
                        .advance(start, steps)
                        .ok_or_else(|| invalid(at, "无可用工作日或目标日期超出范围"))?
                }
            }
            _ => return Err(bad()),
        };
        finite_number(at, n as f64)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn all_weekend_masks_match_day_by_day_in_both_systems() {
        for system in [DateSystem::Excel1900, DateSystem::Excel1904] {
            let start = serial_from_ymd_system(2024, 1, 1, system) as i64;
            assert_eq!(weekday(start, system), 0);
            for rest in 0..127 {
                let closed = |day: i64| rest & (1u8 << (day - start).rem_euclid(7)) != 0;
                let holidays = [start - 10, start, start + 4, start + 12];
                let calendar = Calendar {
                    system,
                    rest,
                    holidays: holidays.into_iter().filter(|d| !closed(*d)).collect(),
                };
                let working = |day: &i64| !closed(*day) && !holidays.contains(day);
                for length in [0, 1, 6, 7, 14, 31, 365] {
                    let end = start + length;
                    assert_eq!(
                        calendar.count(start, end),
                        (start..=end).filter(working).count() as i64
                    );
                }
                for dir in [-1, 1] {
                    for (i, day) in (1..)
                        .map(|n| start + n * dir)
                        .filter(working)
                        .take(25)
                        .enumerate()
                    {
                        assert_eq!(calendar.advance(start, (i as i64 + 1) * dir), Some(day));
                    }
                }
            }
        }
    }
}
