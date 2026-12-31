use super::*;

/// A write restriction only. Reading the row still requires its existing grant.
#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct InputPolicy {
    all_columns: bool,
    columns: Vec<u32>,
    paused: bool,
}

impl InputPolicy {
    pub(super) fn valid(&self) -> bool {
        self.all_columns == self.columns.is_empty()
            && self.columns.len() <= 16_384
            && self.columns.last().is_none_or(|&n| n < 16_384)
            && self.columns.windows(2).all(|p| p[0] < p[1])
    }

    pub(super) fn restricted(&self) -> bool {
        self.paused || !self.all_columns
    }

    pub(super) fn allows(&self, first: u32, last: u32) -> bool {
        if self.paused || first > last || last >= 16_384 {
            return false;
        }
        if self.all_columns {
            return true;
        }
        let i = self.columns.partition_point(|&col| col < first);
        self.columns.get(i) == Some(&first)
            && self.columns.get(i + (last - first) as usize) == Some(&last)
    }

    pub(super) fn rebase(
        &mut self,
        move_index: impl Fn(u32, u32) -> Result<u32, AppError>,
    ) -> Result<(), AppError> {
        for col in &mut self.columns {
            *col = move_index(*col, 16_384).map_err(|_| {
                AppError::BadRequest("不能删除可填写列或将其移出表格，请先调整填写范围".into())
            })?;
        }
        Ok(())
    }
}

impl PrivateColumn {
    pub(in crate::spreadsheet_protection) fn valid_inputs(&self) -> bool {
        self.input_policy
            .as_ref()
            .is_none_or(|p| self.whole_row && p.valid())
    }

    // Clip validation hints to contiguous writable segments, including blanks.
    pub(super) fn append_input(&self, r: GridRange, out: &mut Vec<GridRange>, limit: usize) {
        let Some(policy) = self.input_policy.as_ref() else {
            out.push(r);
            return;
        };
        if policy.paused {
            return;
        }
        if policy.all_columns {
            out.push(r);
            return;
        }
        let columns = &policy.columns;
        let mut i = columns.partition_point(|&n| n < r.start_column);
        while i < columns.len() && columns[i] <= r.end_column && out.len() < limit {
            let start_column = columns[i];
            i += 1;
            while i < columns.len()
                && columns[i] <= r.end_column
                && columns[i] == columns[i - 1] + 1
            {
                i += 1;
            }
            out.push(GridRange {
                start_column,
                end_column: columns[i - 1],
                ..r
            });
        }
    }
}
