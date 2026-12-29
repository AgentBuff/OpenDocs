//! Import-only coordinates. Build a dense canonical grid only once, after
//! resolving spans and checking the size of the expanded outer table.
use super::{Cell, Row};
use crate::DocxError;
use oo_schema::{TableBlock, TableCell, TableColumn, TableRange, TableRow};
use std::collections::HashMap;
use std::ops::Range;

pub(super) struct Grid {
    widths: Vec<Option<f32>>,
    heights: Vec<Option<f32>>,
    cells: Vec<Region>,
}

struct Region {
    x: Range<usize>,
    y: Range<usize>,
    value: Cell,
}

impl Cell {
    pub(super) fn flush_paragraphs(&mut self) {
        // Word requires a final paragraph after a nested table. Don't give
        // an empty placeholder a row of its own.
        if self.content.text.is_empty() && self.images.is_empty() {
            return;
        }
        let value = Cell {
            content: std::mem::take(&mut self.content),
            images: std::mem::take(&mut self.images),
            style: self.style.clone(),
            ..Cell::default()
        };
        self.parts.push(Grid {
            widths: vec![None],
            heights: vec![None],
            cells: vec![Region {
                x: 0..1,
                y: 0..1,
                value,
            }],
        });
    }
}

fn check_nested(width: usize, height: usize) -> Result<(), DocxError> {
    if width > 20 || height > 100 {
        return Err(DocxError::ResourceLimit(
            "嵌套表格展开后超过 100 行或 20 列".into(),
        ));
    }
    Ok(())
}

impl Grid {
    pub(super) fn from_rows(
        widths: Vec<Option<f32>>,
        rows: Vec<Row>,
        depth: usize,
    ) -> Result<Self, DocxError> {
        let expand = rows
            .iter()
            .flat_map(|r| &r.cells)
            .any(|c| !c.parts.is_empty());
        if expand || depth > 0 {
            check_nested(widths.len(), rows.len())?;
        }
        let mut grid = Self {
            widths,
            heights: rows.iter().map(|r| r.height).collect(),
            cells: Vec::new(),
        };
        let mut active: HashMap<(usize, usize), usize> = HashMap::new();
        for (r, row) in rows.into_iter().enumerate() {
            let mut next = HashMap::new();
            let mut c = 0;
            for value in row.cells {
                let key = (c, value.span);
                let end = c + value.span;
                let mut x = c..end;
                if value.vertical == Some(false) {
                    let index = *active.get(&key).ok_or_else(|| {
                        DocxError::InvalidRelationship("表格纵向合并没有起始单元格".into())
                    })?;
                    grid.cells[index].y.end = r + 1;
                    next.insert(key, index);
                    // Preserve the original covered source in a flat table. A
                    // remapped continuation must never overwrite a child cell.
                    if expand || depth > 0 {
                        if !value.parts.is_empty()
                            || !value.content.text.is_empty()
                            || !value.images.is_empty()
                        {
                            return Err(DocxError::InvalidRelationship(
                                "嵌套表格纵向合并的覆盖单元格包含内容".into(),
                            ));
                        }
                        c = end;
                        continue;
                    }
                    x.end = c + 1;
                } else if value.vertical == Some(true) {
                    next.insert(key, grid.cells.len());
                }
                grid.cells.push(Region {
                    x,
                    y: r..r + 1,
                    value,
                });
                c = end;
            }
            active = next;
        }
        if expand {
            grid.expand()?;
        }
        Ok(grid)
    }

    fn expand(&mut self) -> Result<(), DocxError> {
        // Give the last track of a spanning anchor any extra space it
        // needs. Each adjacent cell stays one rectangle, never duplicated.
        let mut widths = vec![1; self.widths.len()];
        let mut heights = vec![1; self.heights.len()];
        for cell in &self.cells {
            if cell.value.parts.is_empty() {
                continue;
            }
            let w = cell
                .value
                .parts
                .iter()
                .map(|p| p.widths.len())
                .max()
                .unwrap();
            let h = cell
                .value
                .parts
                .iter()
                .map(|p| p.heights.len())
                .sum::<usize>();
            check_nested(w, h)?;
            grow(&mut widths, cell.x.clone(), w);
            grow(&mut heights, cell.y.clone(), h);
        }
        check_nested(widths.iter().sum(), heights.iter().sum())?;
        let x = split(&mut self.widths, &widths);
        let y = split(&mut self.heights, &heights);
        for mut cell in std::mem::take(&mut self.cells) {
            cell.x = x[cell.x.start]..x[cell.x.end];
            cell.y = y[cell.y.start]..y[cell.y.end];
            if cell.value.parts.is_empty() {
                self.cells.push(cell);
                continue;
            }
            let mut top = cell.y.start;
            let mut parts = cell.value.parts.into_iter().peekable();
            while let Some(part) = parts.next() {
                let bottom = if parts.peek().is_some() {
                    top + part.heights.len()
                } else {
                    cell.y.end
                };
                for mut child in part.cells {
                    child.x = place(child.x, part.widths.len(), cell.x.clone());
                    child.y = place(child.y, part.heights.len(), top..bottom);
                    self.cells.push(child);
                }
                top = bottom;
            }
        }
        Ok(())
    }

    pub(super) fn into_table(self, id: &str) -> TableBlock {
        let columns: Vec<_> = self
            .widths
            .into_iter()
            .enumerate()
            .map(|(c, width)| TableColumn {
                id: format!("{id}-c{c}"),
                width,
            })
            .collect();
        let mut rows: Vec<_> = self
            .heights
            .into_iter()
            .enumerate()
            .map(|(r, height)| TableRow {
                id: format!("{id}-r{r}"),
                height,
                cells: (0..columns.len())
                    .map(|c| TableCell {
                        id: format!("{id}-r{r}-c{c}"),
                        images: Vec::new(),
                        content: Default::default(),
                        style: Default::default(),
                    })
                    .collect(),
            })
            .collect();
        let mut merged_ranges = Vec::new();
        for Region { x, y, value } in self.cells {
            let target = &mut rows[y.start].cells[x.start];
            target.content = value.content;
            target.images = value.images;
            target.style = value.style;
            if x.len() > 1 || y.len() > 1 {
                merged_ranges.push(TableRange {
                    start_row_id: rows[y.start].id.clone(),
                    end_row_id: rows[y.end - 1].id.clone(),
                    start_column_id: columns[x.start].id.clone(),
                    end_column_id: columns[x.end - 1].id.clone(),
                });
            }
        }
        TableBlock {
            columns,
            rows,
            merged_ranges,
        }
    }
}

fn grow(tracks: &mut [usize], range: Range<usize>, needed: usize) {
    let current: usize = tracks[range.clone()].iter().sum();
    tracks[range.end - 1] += needed.saturating_sub(current);
}

fn split(sizes: &mut Vec<Option<f32>>, tracks: &[usize]) -> Vec<usize> {
    let mut edges = vec![0];
    for (size, &n) in std::mem::take(sizes).into_iter().zip(tracks) {
        sizes.extend(std::iter::repeat_n(size.map(|s| s / n as f32), n));
        edges.push(sizes.len());
    }
    edges
}

fn place(range: Range<usize>, size: usize, parent: Range<usize>) -> Range<usize> {
    let end = if range.end == size {
        parent.end
    } else {
        parent.start + range.end
    };
    parent.start + range.start..end
}
