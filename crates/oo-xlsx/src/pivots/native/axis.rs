//! Match the exact materialized tuples to shared cache entries. One item
//! index per field is reused under every parent, including sparse axes.
use super::*;
use oo_schema::{PivotLevel, SortDirection};

pub(super) struct Level<'a> {
    pub field: u32,
    pub sort: Option<SortDirection>,
    pub label: &'a Option<String>,
    pub subtotal: bool,
}

pub(super) struct Axis<'a> {
    pub levels: Vec<Level<'a>>,
    expected: HashSet<Vec<usize>>,
    paths: Vec<Vec<usize>>,
}

impl<'a> Axis<'a> {
    pub fn new(
        first: Option<u32>,
        sort: Option<SortDirection>,
        label: &'a Option<String>,
        rest: &'a [PivotLevel],
        totals: bool,
        hidden: &[usize],
    ) -> Self {
        let levels = first
            .into_iter()
            .map(|c| (c, sort, label))
            .chain(rest.iter().map(|l| (l.field, l.sort, &l.label)))
            .enumerate()
            .map(|(i, (field, sort, label))| Level {
                field,
                sort,
                label,
                subtotal: totals && i < rest.len() && !hidden.contains(&i),
            })
            .collect();
        Self {
            levels,
            expected: HashSet::new(),
            paths: Vec::new(),
        }
    }

    pub fn collect(&mut self, indices: &[usize], start: u32) -> Option<()> {
        let mut path = [0; oo_schema::MAX_PIVOT_FIELDS_PER_AXIS];
        for (i, level) in self.levels.iter().enumerate() {
            path[i] = indices[(level.field - start) as usize];
            if level.subtotal || i + 1 == self.levels.len() {
                let prefix = &path[..=i];
                if !self.expected.contains(prefix) {
                    if self.expected.len() as u64 >= oo_schema::MAX_PIVOT_OUTPUT {
                        return None;
                    }
                    self.expected.insert(prefix.to_vec());
                }
            }
        }
        Some(())
    }

    pub fn count(&self) -> usize {
        self.expected.len()
    }

    // Member captions come from the saved output, not a second sort or
    // aggregation in the file adapter. Omit native parts on a stale layout.
    pub fn bind(
        &mut self,
        fields: &[Field],
        start: u32,
        orders: &mut HashMap<u32, Vec<usize>>,
        caption: impl Fn(u32, u32) -> Option<&'a str>,
    ) -> Option<()> {
        if self.levels.is_empty() {
            return Some(());
        }
        let mut maps = Vec::new();
        for (depth, level) in self.levels.iter().enumerate() {
            let mut map = HashMap::new();
            for (index, key) in fields[(level.field - start) as usize]
                .members
                .iter()
                .enumerate()
            {
                let label = if key.is_empty() {
                    "（空白）"
                } else {
                    key.as_str()
                };
                if (depth > 0 && self.levels[depth - 1].subtotal && label == "小计")
                    || map.insert(label, (index, None)).is_some()
                {
                    return None;
                }
            }
            maps.push(map);
            orders.insert(level.field, Vec::new());
        }
        let size = self.expected.len();
        let mut previous = Vec::new();
        for k in 0..size {
            let mut path = Vec::new();
            let mut item = Vec::new();
            for (d, level) in self.levels.iter().enumerate() {
                let label = caption(k as u32, d as u32)?;
                if d > 0 && label == "小计" && self.levels[d - 1].subtotal {
                    if !previous.starts_with(&path) || previous.len() <= d {
                        return None;
                    }
                    for j in d + 1..self.levels.len() {
                        if caption(k as u32, j as u32).is_some_and(|v| !v.is_empty()) {
                            return None;
                        }
                    }
                    break;
                }
                let (index, position) = maps[d].get_mut(label)?;
                let order = orders.get_mut(&level.field)?;
                let pos = *position.get_or_insert_with(|| {
                    order.push(*index);
                    order.len() - 1
                });
                path.push(*index);
                item.push(pos);
                // A subtotal already emitted closes that entire group.
                if level.subtotal && !self.expected.contains(&path) {
                    return None;
                }
            }
            if !self.expected.remove(&path) {
                return None;
            }
            previous = path;
            self.paths.push(item);
        }
        Some(())
    }

    pub fn write(&self, xml: &mut String, axis: &str, start: u32, n: usize) {
        let data = n > 1;
        let count = self.levels.len() + usize::from(data);
        if count > 0 {
            let _ = write!(xml, r#"<{axis}Fields count="{count}">"#);
            for level in &self.levels {
                let _ = write!(xml, r#"<field x="{}"/>"#, level.field - start);
            }
            if data {
                xml.push_str(r#"<field x="-2"/>"#);
            }
            let _ = write!(xml, "</{axis}Fields>");
        }
        let _ = write!(
            xml,
            r#"<{axis}Items count="{}">"#,
            (self.paths.len() + 1) * n
        );
        let total: &[usize] = if self.levels.is_empty() { &[] } else { &[0] };
        let mut prev: &[usize] = &[];
        for k in 0..=self.paths.len() {
            let grand = k == self.paths.len() && !self.levels.is_empty();
            let path = self.paths.get(k).map_or(total, Vec::as_slice);
            let subtotal = !grand && path.len() < self.levels.len();
            for metric in 0..n {
                xml.push_str("<i");
                if grand {
                    xml.push_str(r#" t="grand""#);
                } else if subtotal {
                    xml.push_str(r#" t="default""#);
                }
                let repeat = if metric > 0 {
                    let _ = write!(xml, r#" i="{metric}""#);
                    path.len()
                } else if grand || subtotal {
                    0
                } else {
                    prev.iter().zip(path).take_while(|(a, b)| a == b).count()
                };
                if repeat > 0 {
                    let _ = write!(xml, r#" r="{repeat}""#);
                }
                xml.push('>');
                for value in &path[repeat..] {
                    let _ = write!(xml, r#"<x v="{value}"/>"#);
                }
                if data {
                    let _ = write!(xml, r#"<x v="{metric}"/>"#);
                }
                xml.push_str("</i>");
            }
            prev = path;
        }
        let _ = write!(xml, "</{axis}Items>");
    }
}
