//! Tables, pivot tables, filters and data validation.

use napi::bindgen_prelude::*;
use napi_derive::napi;

use super::RuscWorksheet;
use crate::filter::RuscFilterCondition;
use crate::pivot_table::RuscPivotTable;
use crate::table::RuscTable;
use crate::utility::{col_index, range, row_index};
use crate::utils::{OrJsError, invalid_arg};
use crate::validation::RuscDataValidation;

#[napi]
impl RuscWorksheet {
    /// Add data validation to a cell or range
    #[napi]
    pub fn add_data_validation(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        validation: &RuscDataValidation,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            ws.add_data_validation(
                first_row,
                first_col,
                last_row,
                last_col,
                validation.get_validation(),
            )
            .or_js_error("add data validation")
        })
    }

    /// Set autofilter on a range. It replaces an earlier range and removes its
    /// filter conditions.
    #[napi]
    pub fn autofilter(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.check_filters_hid_no_rows()?;
        self.with_worksheet(|ws| {
            ws.autofilter(first_row, first_col, last_row, last_col)
                .or_js_error("set autofilter")
        })?;
        self.state.hides_rows_after_saves.set(None);
        Ok(())
    }

    /// Set the filter condition of a column in the autofilter range. Saving hides
    /// the rows that don't match, unless `filterAutomaticOff()` was called, which
    /// constant and low memory mode need.
    #[napi]
    pub fn filter_column(&self, col: f64, condition: &RuscFilterCondition) -> Result<()> {
        let col = col_index("The column", col)?;
        let automatic = !self.state.filter_automatic_off.get();
        // `rust_xlsxwriter` hides rows on saving, by the data it has in memory.
        if automatic && self.writes_rows_to_disk() {
            return Err(Error::new(
                Status::GenericFailure,
                "Filters can't hide rows that are already written to disk in constant or low memory mode: call filterAutomaticOff() first and hide each row that doesn't match with setRowHidden() before writing it",
            ));
        }
        self.check_filters_hid_no_rows()?;
        let condition = condition.complete(automatic)?;
        self.with_worksheet(|ws| {
            ws.filter_column(col, condition)
                .or_js_error("filter column")
        })?;
        if automatic && self.state.hides_rows_after_saves.get().is_none() {
            self.state
                .hides_rows_after_saves
                .set(Some(self.workbook.save_count()));
        }
        Ok(())
    }

    /// Leave it to the caller to hide the rows that don't match the filter
    /// conditions
    #[napi]
    pub fn filter_automatic_off(&self) -> Result<()> {
        self.check_filters_hid_no_rows()?;
        self.with_worksheet(|ws| {
            ws.filter_automatic_off();
            Ok(())
        })?;
        self.state.filter_automatic_off.set(true);
        self.state.hides_rows_after_saves.set(None);
        Ok(())
    }

    /// Add a table to the worksheet
    #[napi]
    pub fn add_table(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        table: &RuscTable,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            ws.add_table(first_row, first_col, last_row, last_col, table.get_table())
                .or_js_error("add table")?;
            self.note_table((first_row, first_col, last_row, last_col), table);
            Ok(())
        })
    }

    /// Add a pivot table whose top left cell is at the position. The worksheet
    /// keeps a copy.
    #[napi]
    pub fn add_pivot_table(&self, row: f64, col: f64, pivot_table: &RuscPivotTable) -> Result<()> {
        let row = row_index("The row", row)?;
        let col = col_index("The column", col)?;
        let (table, source) = pivot_table.checked()?;
        pivot_table.check_position(row, col)?;

        let mut wb = self.workbook.lock()?;
        let source_index = wb
            .worksheets()
            .iter()
            .position(|ws| ws.name() == source.sheet_name);
        if !pivot_table.has_field_names()
            && source_index.is_some_and(|index| self.workbook.is_disk_worksheet(index))
        {
            return Err(invalid_arg(format!(
                "The headers in the worksheet '{}' are already written to disk in constant or low memory mode: set them for the pivot table with setFieldNames()",
                source.sheet_name
            )));
        }
        // What is left to check is whether the position is free.
        wb.worksheet_from_index(self.index)
            .and_then(|ws| ws.add_pivot_table(row, col, &table).map(drop))
            .map_err(|e| invalid_arg(format!("Failed to add pivot table: {e}")))?;
        self.state
            .pivot_table_cells
            .borrow_mut()
            .push((col, row, pivot_table.body_row(row)));
        Ok(())
    }
}

impl RuscWorksheet {
    /// Takes note of the cells that a table writes.
    fn note_table(&self, range: (u32, u16, u32, u16), table: &RuscTable) {
        let (mut first_row, first_col, mut last_row, last_col) = range;
        if table.get_table().has_header_row() {
            self.note_no_formulas((first_row, first_col, first_row, last_col));
            first_row += 1;
        }
        let total_row = table.get_table().has_total_row().then_some(last_row);
        if total_row.is_some() {
            last_row = last_row.saturating_sub(1);
        }
        for (col, cells) in (first_col..=last_col).zip(table.column_cells()) {
            if let Some(total_row) = total_row {
                if cells.has_total_label {
                    self.note_no_formula(total_row, col);
                } else if cells.has_total_formula {
                    self.note_formula(total_row, col);
                }
            }
            if cells.has_formula {
                for row in first_row..=last_row {
                    self.note_formula(row, col);
                }
            }
        }
    }

    /// Fails if a save has hidden rows for the filters of this worksheet.
    /// `rust_xlsxwriter` doesn't show them again when the filters change.
    fn check_filters_hid_no_rows(&self) -> Result<()> {
        match self.state.hides_rows_after_saves.get() {
            Some(saves) if self.workbook.save_count() > saves => Err(Error::new(
                Status::GenericFailure,
                "The filters can't be changed after saving: the rows hidden by the earlier filters would stay hidden",
            )),
            _ => Ok(()),
        }
    }
}
