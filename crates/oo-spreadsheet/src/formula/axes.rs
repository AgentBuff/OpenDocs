//! Whole-column and whole-row A1 tokens, shared by the calculator, dependency
//! graph, copy/fill, structural edits and sheet renames. Coordinates are zero based.
use super::{has_identifier_after, rewrite_interval, starts_call, RewriteAxis, RewriteOp};
use crate::{MAX_SHEET_COLUMNS, MAX_SHEET_ROWS};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct AxisRange {
    pub(super) axis: RewriteAxis,
    first: u32,
    last: u32,
    fixed: [bool; 2],
}

impl AxisRange {
    pub(crate) fn corners(self) -> ((u32, u32), (u32, u32)) {
        let lo = self.first.min(self.last);
        let hi = self.first.max(self.last);
        match self.axis {
            RewriteAxis::Column => ((0, lo), (MAX_SHEET_ROWS - 1, hi)),
            RewriteAxis::Row => ((lo, 0), (hi, MAX_SHEET_COLUMNS - 1)),
        }
    }
    fn format(self, first: u32, last: u32) -> Option<String> {
        let mut out = String::new();
        for (i, n) in [first, last].into_iter().enumerate() {
            if i > 0 {
                out.push(':');
            }
            if self.fixed[i] {
                out.push('$');
            }
            match self.axis {
                RewriteAxis::Row if n < MAX_SHEET_ROWS => out.push_str(&(n + 1).to_string()),
                RewriteAxis::Column if n < MAX_SHEET_COLUMNS => {
                    out.push_str(&super::column_label(n));
                }
                _ => return None,
            }
        }
        Some(out)
    }
    pub(super) fn translate(self, rows: i64, columns: i64) -> Option<String> {
        let delta = match self.axis {
            RewriteAxis::Row => rows,
            RewriteAxis::Column => columns,
        };
        let shift = |value: u32, fixed: bool| {
            if fixed {
                Some(value)
            } else {
                u32::try_from(i64::from(value).checked_add(delta)?).ok()
            }
        };
        self.format(
            shift(self.first, self.fixed[0])?,
            shift(self.last, self.fixed[1])?,
        )
    }
    pub(super) fn rewrite(self, op: RewriteOp) -> Option<String> {
        let (a, b) = rewrite_interval(self.first.min(self.last), self.first.max(self.last), op)?;
        if self.first > self.last {
            self.format(b, a)
        } else {
            self.format(a, b)
        }
    }
}

pub(crate) fn parse_axis(chars: &[char], start: usize) -> Option<(AxisRange, usize)> {
    let mut pos = start;
    let axis = match chars.get(pos + usize::from(chars.get(pos) == Some(&'$')))? {
        c if c.is_ascii_alphabetic() => RewriteAxis::Column,
        '1'..='9' => RewriteAxis::Row,
        _ => return None,
    };
    let mut fixed = [false; 2];
    let mut coords = [0u32; 2];
    for i in 0..2 {
        if i == 1 {
            if chars.get(pos) != Some(&':') {
                return None;
            }
            pos += 1;
        }
        fixed[i] = chars.get(pos) == Some(&'$');
        pos += usize::from(fixed[i]);
        if chars.get(pos) == Some(&'0') {
            return None;
        }
        let mut n = 0u32;
        while let Some(c) = chars.get(pos) {
            match axis {
                RewriteAxis::Row if c.is_ascii_digit() => {
                    n = 10 * n + c.to_digit(10)?;
                    if n > MAX_SHEET_ROWS {
                        return None;
                    }
                }
                RewriteAxis::Column if c.is_ascii_alphabetic() => {
                    n = 26 * n + (c.to_ascii_uppercase() as u8 - b'A' + 1) as u32;
                    if n > MAX_SHEET_COLUMNS {
                        return None;
                    }
                }
                _ => break,
            }
            pos += 1;
        }
        coords[i] = n.checked_sub(1)?;
    }
    if has_identifier_after(chars, pos)
        || starts_call(chars, pos)
        || matches!(chars.get(pos), Some('$' | '!' | '.' | ':'))
    {
        return None;
    }
    Some((
        AxisRange {
            axis,
            first: coords[0],
            last: coords[1],
            fixed,
        },
        pos,
    ))
}
