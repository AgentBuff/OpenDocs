//! A local insertion or deletion can move just one strip of a protected
//! rectangle. Keep the unaffected strips in place and apply the ordinary
//! endpoint checks to the moving strip. Never materialize individual cells.
use super::super::{Rule, MAX_RULES};
use super::{AppError, Edit, GridRange};
use std::collections::BTreeSet;

impl Edit {
    // Return pieces in the original coordinate space, before any motion.
    fn strips(&self, area: GridRange) -> Option<Vec<GridRange>> {
        let (lo, hi) = self.band?;
        if self.sorted.is_some() || self.transfer.is_some() {
            return None;
        }
        let (start, end, last) = if self.rows {
            (area.start_column, area.end_column, area.end_row)
        } else {
            (area.start_row, area.end_row, area.end_column)
        };
        // Whole-axis rules are indivisible. apply() retains their coverage
        // across the entire axis or refuses to displace only part of a lock.
        if last < self.at
            || end < lo
            || start > hi
            || (lo <= start && end <= hi)
            || (area.start_column == 0 && area.end_column == 16_383)
            || (area.start_row == 0 && area.end_row == 1_048_575)
        {
            return None;
        }
        let segment = |a, b| {
            if self.rows {
                GridRange {
                    start_column: a,
                    end_column: b,
                    ..area
                }
            } else {
                GridRange {
                    start_row: a,
                    end_row: b,
                    ..area
                }
            }
        };
        let mut parts = Vec::with_capacity(3);
        if start < lo {
            parts.push(segment(start, lo - 1));
        }
        parts.push(segment(lo.max(start), hi.min(end)));
        if hi < end {
            parts.push(segment(hi + 1, end));
        }
        Some(parts)
    }

    // Undo only our own partition, and only if all current parts agree.
    // Never merge unrelated adjacent rules or recreate a removed exception.
    fn rejoin(&self, rules: &mut Vec<Rule>, original: GridRange) -> bool {
        let Some(parts) = self.strips(original) else {
            return false;
        };
        let mut indices = Vec::with_capacity(parts.len());
        for (i, rule) in rules.iter().enumerate() {
            if rule.sheet_id != self.sheet_id {
                continue;
            }
            if rule.range == Some(original) {
                return false;
            }
            if rule.range.is_some_and(|r| parts.contains(&r)) {
                indices.push(i);
            }
        }
        if indices.len() != parts.len() {
            return false;
        }
        let first = indices[0];
        if indices.iter().any(|&i| {
            rules[i].default_access != rules[first].default_access
                || rules[i].members != rules[first].members
        }) {
            return false;
        }
        rules[first].range = Some(original);
        for &i in indices[1..].iter().rev() {
            rules.remove(i);
        }
        true
    }

    pub(super) fn apply_rules(&mut self, rules: &mut Vec<Rule>) -> Result<bool, AppError> {
        if self.transfer.is_some() {
            return Ok(false);
        }
        // During history replay the owner may have changed or removed rules.
        // Journal the actual partitions of this transition.
        self.splits.clear();
        let joins = std::mem::take(&mut self.joins);
        let mut changed = false;
        let mut next = Vec::with_capacity(rules.len());
        for mut rule in std::mem::take(rules) {
            if let Some(original) = rule.range.filter(|_| rule.sheet_id == self.sheet_id) {
                if let Some(mut parts) = self.strips(original) {
                    for part in &mut parts {
                        self.apply(part)?;
                    }
                    self.splits.push(original);
                    changed = true;
                    for part in parts {
                        next.push(Rule {
                            range: Some(part),
                            ..rule.clone()
                        });
                    }
                    continue;
                }
                let mut moved = original;
                self.apply(&mut moved)?;
                changed |= moved != original;
                rule.range = Some(moved);
            }
            next.push(rule);
        }
        if !self.splits.is_empty() {
            let mut seen = BTreeSet::new();
            for r in next
                .iter()
                .filter(|r| r.sheet_id == self.sheet_id)
                .filter_map(|r| r.range)
            {
                if !seen.insert((r.start_row, r.end_row, r.start_column, r.end_column)) {
                    return Err(AppError::BadRequest(
                        "移动后会产生重复的保护范围，请扩大选区或先调整保护规则".into(),
                    ));
                }
            }
        }
        for original in joins {
            if self.rejoin(&mut next, original) {
                self.joins.push(original);
                changed = true;
            }
        }
        if next.len() > MAX_RULES {
            return Err(AppError::BadRequest(format!(
                "移动后保护规则超过 {MAX_RULES} 条，请扩大选区或先合并保护范围"
            )));
        }
        *rules = next;
        Ok(changed)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::spreadsheet_protection::Access;
    use oo_spreadsheet::{CellShift, SpreadsheetCommand};

    fn area(a: u32, b: u32, c: u32, d: u32) -> GridRange {
        GridRange {
            start_row: a,
            end_row: b,
            start_column: c,
            end_column: d,
        }
    }
    fn rule(range: GridRange) -> Rule {
        Rule {
            sheet_id: "s".into(),
            range: Some(range),
            default_access: Access::Hidden,
            members: [("writer".to_owned(), Access::Edit)].into(),
        }
    }
    fn shift(range: GridRange, direction: CellShift) -> Edit {
        Edit::command(&SpreadsheetCommand::ShiftCells {
            sheet_id: "s".into(),
            range,
            direction,
        })
        .unwrap()
    }
    fn ranges(rules: &[Rule]) -> Vec<GridRange> {
        rules.iter().map(|r| r.range.unwrap()).collect()
    }

    #[test]
    fn all_four_directions_cover_only_the_transformed_strips_and_restore_the_original() {
        use CellShift::*;
        for dir in [Right, Left, Down, Up] {
            let vertical = matches!(dir, Down | Up);
            let insert = matches!(dir, Down | Right);
            let rect = |a, b, c, d| {
                if vertical {
                    area(a, b, c, d)
                } else {
                    area(c, d, a, b)
                }
            };
            for at in 0..=9 {
                for lo in 0..=6 {
                    for hi in lo..=6 {
                        let mut edit = shift(rect(at, at + 1, lo, hi), dir);
                        let source = rect(2, 7, 1, 5);
                        let mut rules = vec![rule(source)];
                        let result = edit.apply_rules(&mut rules);
                        let deletes_edge = !insert
                            && lo <= 5
                            && hi >= 1
                            && [2, 7].iter().any(|n| (at..=at + 1).contains(n));
                        if deletes_edge {
                            assert!(result.is_err());
                            continue;
                        }
                        result.unwrap();
                        let covered = |r: GridRange, p, q| {
                            let (row, col) = if vertical { (p, q) } else { (q, p) };
                            (r.start_row..=r.end_row).contains(&row)
                                && (r.start_column..=r.end_column).contains(&col)
                        };
                        let out = ranges(&rules);
                        for q in 0..=6 {
                            for p in 0..=10 {
                                let want = if q < lo || q > hi || p < at {
                                    covered(source, p, q)
                                } else if !insert {
                                    covered(source, p + 2, q)
                                } else if p < at + 2 {
                                    at > 2 && at <= 7 && (1..=5).contains(&q)
                                } else {
                                    covered(source, p - 2, q)
                                };
                                assert_eq!(
                                    out.iter().filter(|&&r| covered(r, p, q)).count(),
                                    usize::from(want),
                                    "{edit:?} {p},{q}"
                                );
                            }
                        }
                        let log = serde_json::to_string(&edit).unwrap();
                        assert!(!log.contains("writer") && !log.contains("hidden"));
                        let mut inverse = serde_json::from_str::<Edit>(&log).unwrap().inverse();
                        inverse.apply_rules(&mut rules).unwrap();
                        assert_eq!(ranges(&rules), [source]);
                        assert_eq!(inverse.inverse(), edit);
                    }
                }
            }
        }
    }

    #[test]
    fn changed_or_deleted_strips_are_not_restored_and_unrelated_neighbors_stay_distinct() {
        let mut edit = shift(area(1, 1, 0, 1), CellShift::Right);
        let initial = area(0, 2, 1, 3);
        let adjacent = area(3, 3, 1, 3);
        let mut rules = vec![rule(initial), rule(adjacent)];
        edit.apply_rules(&mut rules).unwrap();
        assert_eq!(
            ranges(&rules),
            [
                area(0, 0, 1, 3),
                area(1, 1, 3, 5),
                area(2, 2, 1, 3),
                adjacent
            ]
        );
        let mut changed = rules.clone();
        changed[1].members.clear();
        edit.clone().inverse().apply_rules(&mut changed).unwrap();
        assert_eq!(changed.len(), 4);
        assert!(changed[1].members.is_empty());
        let mut removed = rules.clone();
        removed.remove(1);
        edit.clone().inverse().apply_rules(&mut removed).unwrap();
        assert_eq!(
            ranges(&removed),
            [area(0, 0, 1, 3), area(2, 2, 1, 3), adjacent]
        );
        for r in &mut rules {
            r.members.clear();
            r.default_access = Access::View;
        }
        edit.inverse().apply_rules(&mut rules).unwrap();
        assert_eq!(ranges(&rules), [initial, adjacent]);
        assert!(rules
            .iter()
            .all(|r| r.members.is_empty() && r.default_access == Access::View));
    }

    #[test]
    fn indivisible_locks_duplicates_and_rule_budget_are_checked() {
        let mut edit = shift(area(2, 2, 2, 2), CellShift::Down);
        for r in [area(3, 3, 0, 16383), area(1_048_575, 1_048_575, 1, 3)] {
            assert!(edit.apply_rules(&mut vec![rule(r)]).is_err());
        }
        let col = area(0, 1_048_575, 1, 3);
        let mut rules = vec![rule(col)];
        assert!(!edit.apply_rules(&mut rules).unwrap());
        assert_eq!(ranges(&rules), [col]);
        let base = rule(area(2, 4, 1, 3));
        assert!(edit
            .apply_rules(&mut vec![base.clone(), rule(area(2, 4, 1, 1))])
            .is_err());
        let mut rules = vec![base];
        for n in 0..MAX_RULES as u32 - 2 {
            rules.push(rule(area(0, 0, n, n)));
        }
        assert!(edit.apply_rules(&mut rules).is_err());
    }
}
