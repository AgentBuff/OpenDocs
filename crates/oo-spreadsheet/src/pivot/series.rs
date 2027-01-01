//! Compute independent series after sorting and filtering. Each point belongs to
//! exactly one series per measure, including the opposite axis's grand total.
use super::{
    invalid, Axis, Bucket, HashMap, HashSet, PivotPreview, PivotShowAs, SpreadsheetEngineError,
    Value,
};
use oo_schema::{PivotAxis, PivotItem};

pub(super) fn apply(
    view: &mut PivotPreview,
    rows: (&Axis, &[Bucket]),
    cols: (&Axis, &[Bucket]),
    height: usize,
    dimensions: usize,
) -> Result<(), SpreadsheetEngineError> {
    let fields = &view.fields;
    let stride = 1 + fields.additional_values.len();
    let measures = std::iter::once((fields.show_as, &fields.base)).chain(
        fields
            .additional_values
            .iter()
            .map(|m| (m.show_as, &m.base)),
    );
    for (i, (show, base)) in measures.enumerate() {
        let Some(base) = base else { continue };
        let vertical = base.axis == PivotAxis::Row;
        let (axis, groups) = if vertical { rows } else { cols };
        let depth = axis
            .levels
            .iter()
            .position(|v| v.0 == base.field)
            .ok_or_else(|| invalid("请重新选择基准字段"))?;
        let lanes = if vertical {
            (view.rows[0].len() - dimensions) / stride
        } else {
            view.rows.len() - height
        };
        let at = |pos: usize, lane: usize| {
            let (r, c) = if vertical { (pos, lane) } else { (lane, pos) };
            (height + r, dimensions + i + c * stride)
        };
        // Match all other dimensions by raw key. A subtotal has a shorter
        // path, so it can never be mistaken for a member named "小计".
        let mut series = HashMap::<(&[String], &[String]), Vec<usize>>::new();
        let mut seen = HashSet::new();
        let mut choices = (base.item.is_some() && !view.base_items.contains_key(&base.field))
            .then(|| view.base_items.entry(base.field).or_default());
        for pos in 0..=groups.len() {
            if let Some(path) = groups.get(pos).map(|g| &g.path).filter(|p| p.len() > depth) {
                series
                    .entry((&path[..depth], &path[depth + 1..]))
                    .or_default()
                    .push(pos);
                if let Some(items) = choices.as_deref_mut() {
                    if seen.insert(&path[depth]) {
                        items.push(path[depth].clone());
                    }
                }
            } else {
                // No base member exists at this subtotal or grand total.
                for lane in 0..lanes {
                    let (r, c) = at(pos, lane);
                    view.rows[r][c] = Value::from("");
                }
            }
        }
        for positions in series.values() {
            let named = match &base.item {
                Some(PivotItem::Value(key)) => positions
                    .iter()
                    .position(|&p| groups[p].path[depth] == *key),
                _ => None,
            };
            for lane in 0..lanes {
                let mut values = Vec::with_capacity(positions.len());
                for &pos in positions {
                    let (r, c) = at(pos, lane);
                    let v = &view.rows[r][c];
                    if v.is_null() {
                        return Err(invalid("汇总结果超出数值范围"));
                    }
                    values.push(v.as_f64());
                }
                let computed = calculate(&values, show, base.item.as_ref(), named);
                for (&pos, value) in positions.iter().zip(computed) {
                    let (r, c) = at(pos, lane);
                    view.rows[r][c] = value;
                }
            }
        }
    }
    Ok(())
}

fn calculate(
    values: &[Option<f64>],
    show: PivotShowAs,
    item: Option<&PivotItem>,
    named: Option<usize>,
) -> Vec<Value> {
    use PivotShowAs::*;
    let mut out = vec![Value::from(""); values.len()];
    let numbers = values
        .iter()
        .enumerate()
        .filter_map(|(i, v)| v.map(|v| (i, v)));
    let ratio = |x: f64, base: f64| {
        if !x.is_finite() || !base.is_finite() {
            Value::Null
        } else if base == 0. {
            Value::from("#DIV/0!")
        } else {
            Value::from(x / base)
        }
    };
    match show {
        RunningTotal | PercentRunningTotal => {
            let total = values.iter().flatten().sum();
            let mut sum = 0.;
            for (i, v) in numbers {
                sum += v;
                out[i] = if show == RunningTotal {
                    Value::from(sum)
                } else {
                    ratio(sum, total)
                };
            }
        }
        RankAscending | RankDescending => {
            let mut ordered: Vec<_> = numbers.collect();
            ordered.sort_unstable_by(|a, b| {
                let order = a.1.partial_cmp(&b.1).expect("finite JSON numbers");
                if show == RankAscending {
                    order
                } else {
                    order.reverse()
                }
            });
            let mut rank = 1;
            for (j, &(i, v)) in ordered.iter().enumerate() {
                if j > 0 && ordered[j - 1].1 != v {
                    rank = j + 1;
                }
                out[i] = Value::from(rank);
            }
        }
        DifferenceFrom | PercentDifferenceFrom | PercentOfBase => {
            for (i, v) in numbers {
                let reference = match item {
                    Some(PivotItem::Previous) => i.checked_sub(1),
                    Some(PivotItem::Next) => Some(i + 1),
                    _ => named,
                };
                let Some(j) = reference else { continue };
                let Some(&Some(base)) = values.get(j) else {
                    continue;
                };
                if i == j && show != PercentOfBase {
                    continue;
                }
                out[i] = match show {
                    DifferenceFrom => Value::from(v - base),
                    PercentDifferenceFrom => ratio(v - base, base),
                    _ => ratio(v, base),
                };
            }
        }
        _ => unreachable!("only series have a base"),
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use PivotShowAs::*;
    #[test]
    fn zero_is_not_a_missing_member_and_ties_skip_ranks() {
        let values = [Some(0.), None, Some(0.), Some(1.)];
        assert_eq!(
            calculate(&values, RankAscending, None, None),
            [
                Value::from(1),
                Value::from(""),
                Value::from(1),
                Value::from(3)
            ]
        );
        assert_eq!(calculate(&values, RankDescending, None, None)[0], 2);
        let diffs = calculate(
            &values,
            PercentDifferenceFrom,
            Some(&PivotItem::Previous),
            None,
        );
        assert_eq!(diffs[2], "");
        assert_eq!(diffs[3], "#DIV/0!");
        assert_eq!(
            calculate(&[Some(-1.), Some(1.)], PercentRunningTotal, None, None)[0],
            "#DIV/0!"
        );
    }
}
