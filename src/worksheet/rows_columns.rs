//! Sizes, formats, visibility and groups of rows and columns.

use napi::bindgen_prelude::*;
use napi_derive::napi;

use super::RuscWorksheet;
use crate::format::RuscFormat;
use crate::utility::{col_index, col_range, row_index, row_range};
use crate::utils::{MAX_OBJECT_HEIGHT, OrJsError, number_between, whole_number};
use crate::workbook::default_row_height_pixels;

/// The largest column width in characters.
const MAX_COLUMN_WIDTH: f64 = 255.0;

/// What `cellAutofitWidth()` adds to the width of a text.
const AUTOFIT_PADDING: u32 = 7;

/// The largest width in pixels of a column that `autofit()` widens.
const MAX_AUTOFIT_WIDTH: f64 = 1790.0;

/// The row heights in points that are one pixel and `MAX_OBJECT_HEIGHT` pixels.
const MIN_DEFAULT_ROW_HEIGHT: f64 = 0.375;

const MAX_ROW_HEIGHT: f64 = MAX_OBJECT_HEIGHT * 0.75;

#[napi]
impl RuscWorksheet {
    /// Set the width of a column
    #[napi]
    pub fn set_column_width(&self, col: f64, width: f64) -> Result<()> {
        let col = col_index("The column", col)?;
        let width = number_between("The column width", width, 0.0, MAX_COLUMN_WIDTH)?;
        self.with_worksheet(|ws| {
            ws.set_column_width(col, width)
                .or_js_error("set column width")
        })
    }

    /// Set the height of a row
    #[napi]
    pub fn set_row_height(&self, row: f64, height: f64) -> Result<()> {
        let row = row_index("The row", row)?;
        let height = number_between("The row height", height, 0.0, MAX_ROW_HEIGHT)?;
        self.with_worksheet(|ws| ws.set_row_height(row, height).or_js_error("set row height"))
    }

    /// Set the default height for all worksheet rows efficiently
    #[napi]
    pub fn set_default_row_height(&self, height: f64) -> Result<()> {
        let height = number_between(
            "The default row height",
            height,
            MIN_DEFAULT_ROW_HEIGHT,
            MAX_ROW_HEIGHT,
        )?;
        self.with_worksheet(|ws| {
            ws.set_default_row_height(height);
            Ok(())
        })
    }

    /// Set the width of a column in pixels
    #[napi]
    pub fn set_column_width_pixels(&self, col: f64, width: f64) -> Result<()> {
        let col = col_index("The column", col)?;
        let width = self.column_width_pixels(width, 0)?;
        self.with_worksheet(|ws| {
            ws.set_column_width_pixels(col, width)
                .or_js_error("set column width")
        })
    }

    /// Set the width of a range of columns in character units
    #[napi]
    pub fn set_column_range_width(&self, first_col: f64, last_col: f64, width: f64) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        let width = number_between("The column width", width, 0.0, MAX_COLUMN_WIDTH)?;
        self.with_worksheet(|ws| {
            ws.set_column_range_width(first_col, last_col, width)
                .or_js_error("set column range width")
        })
    }

    /// Set the width of a range of columns in pixels
    #[napi]
    pub fn set_column_range_width_pixels(
        &self,
        first_col: f64,
        last_col: f64,
        width: f64,
    ) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        let width = self.column_width_pixels(width, 0)?;
        self.with_worksheet(|ws| {
            ws.set_column_range_width_pixels(first_col, last_col, width)
                .or_js_error("set column range width")
        })
    }

    /// Set the width of a column in pixels in auto-fit mode: as with a column
    /// Excel auto-fitted, Excel widens it when a number in it gets more digits
    #[napi]
    pub fn set_column_autofit_width(&self, col: f64, width: f64) -> Result<()> {
        let col = col_index("The column", col)?;
        let width = self.column_width_pixels(width, AUTOFIT_PADDING)?;
        self.with_worksheet(|ws| {
            ws.set_column_autofit_width(col, width)
                .or_js_error("set column autofit width")
        })
    }

    /// Set the default format of a column, used by its cells that have no format
    #[napi]
    pub fn set_column_format(&self, col: f64, format: &RuscFormat) -> Result<()> {
        let col = col_index("The column", col)?;
        self.with_worksheet(|ws| {
            ws.set_column_format(col, &format.to_format())
                .or_js_error("set column format")
        })
    }

    /// Set the default format of a range of columns
    #[napi]
    pub fn set_column_range_format(
        &self,
        first_col: f64,
        last_col: f64,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_column_range_format(first_col, last_col, &format.to_format())
                .or_js_error("set column range format")
        })
    }

    /// Hide a column
    #[napi]
    pub fn set_column_hidden(&self, col: f64) -> Result<()> {
        let col = col_index("The column", col)?;
        self.with_worksheet(|ws| ws.set_column_hidden(col).or_js_error("hide column"))
    }

    /// Hide a range of columns
    #[napi]
    pub fn set_column_range_hidden(&self, first_col: f64, last_col: f64) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_column_range_hidden(first_col, last_col)
                .or_js_error("hide column range")
        })
    }

    /// Set the height of a row in pixels
    #[napi]
    pub fn set_row_height_pixels(&self, row: f64, height: f64) -> Result<()> {
        let row = row_index("The row", row)?;
        let height = whole_number("The row height", height, 0.0, MAX_OBJECT_HEIGHT)? as u32;
        self.with_worksheet(|ws| {
            ws.set_row_height_pixels(row, height)
                .or_js_error("set row height")
        })
    }

    /// Set the default height of all worksheet rows in pixels
    #[napi]
    pub fn set_default_row_height_pixels(&self, height: f64) -> Result<()> {
        let height = default_row_height_pixels(height)?;
        self.with_worksheet(|ws| {
            ws.set_default_row_height_pixels(height);
            Ok(())
        })
    }

    /// Set the default format of a row, used by its cells that have no format
    #[napi]
    pub fn set_row_format(&self, row: f64, format: &RuscFormat) -> Result<()> {
        let row = row_index("The row", row)?;
        self.with_worksheet(|ws| {
            ws.set_row_format(row, &format.to_format())
                .or_js_error("set row format")
        })
    }

    /// Hide a row
    #[napi]
    pub fn set_row_hidden(&self, row: f64) -> Result<()> {
        let row = row_index("The row", row)?;
        self.with_worksheet(|ws| ws.set_row_hidden(row).or_js_error("hide row"))
    }

    /// Unhide a row hidden with setRowHidden()
    #[napi]
    pub fn set_row_unhidden(&self, row: f64) -> Result<()> {
        let row = row_index("The row", row)?;
        self.with_worksheet(|ws| ws.set_row_unhidden(row).or_js_error("unhide row"))
    }

    /// Hide all rows that have no data, format or row settings, with a single
    /// worksheet setting instead of one per row
    #[napi]
    pub fn hide_unused_rows(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.hide_unused_rows(enable);
            Ok(())
        })
    }

    /// Group a range of rows into an outline level; a range inside an existing
    /// group adds a nested level. In constant or low memory mode, group rows before
    /// writing them.
    #[napi]
    pub fn group_rows(&self, first_row: f64, last_row: f64) -> Result<()> {
        let (first_row, last_row) = row_range(first_row, last_row)?;
        self.with_worksheet(|ws| ws.group_rows(first_row, last_row).or_js_error("group rows"))
    }

    /// Group a range of rows into a collapsed outline level. In constant or low
    /// memory mode, group rows before writing them.
    #[napi]
    pub fn group_rows_collapsed(&self, first_row: f64, last_row: f64) -> Result<()> {
        let (first_row, last_row) = row_range(first_row, last_row)?;
        self.with_worksheet(|ws| {
            ws.group_rows_collapsed(first_row, last_row)
                .or_js_error("group rows")
        })
    }

    /// Group a range of columns into an outline level; a range inside an existing
    /// group adds a nested level
    #[napi]
    pub fn group_columns(&self, first_col: f64, last_col: f64) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        self.with_worksheet(|ws| {
            ws.group_columns(first_col, last_col)
                .or_js_error("group columns")
        })
    }

    /// Group a range of columns into a collapsed outline level
    #[napi]
    pub fn group_columns_collapsed(&self, first_col: f64, last_col: f64) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        self.with_worksheet(|ws| {
            ws.group_columns_collapsed(first_col, last_col)
                .or_js_error("group columns")
        })
    }

    /// Show the row outline expand/collapse symbols above the groups instead of below
    #[napi]
    pub fn group_symbols_above(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.group_symbols_above(enable);
            Ok(())
        })
    }

    /// Show the column outline expand/collapse symbols to the left of the groups
    /// instead of to the right
    #[napi]
    pub fn group_symbols_to_left(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.group_symbols_to_left(enable);
            Ok(())
        })
    }

    /// Set the exclusive upper row bound inspected by autofit.
    #[napi]
    pub fn set_autofit_max_row(&self, max_row: f64) -> Result<()> {
        let max_row = row_index("The maximum row", max_row)?;
        self.with_worksheet(|ws| {
            ws.set_autofit_max_row(max_row);
            Ok(())
        })
    }

    /// Limit the autofitted column width in pixels.
    #[napi]
    pub fn set_autofit_max_width(&self, max_width: f64) -> Result<()> {
        let max_width =
            whole_number("The maximum width", max_width, 0.0, MAX_AUTOFIT_WIDTH)? as u32;
        self.with_worksheet(|ws| {
            ws.set_autofit_max_width(max_width);
            Ok(())
        })
    }

    /// Autofit worksheet columns based on their cell contents.
    #[napi]
    pub fn autofit(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.autofit();
            Ok(())
        })
    }
}

impl RuscWorksheet {
    /// Checks a column width in pixels. `cellAutofitWidth()` returns up to
    /// `padding` more than the largest width.
    fn column_width_pixels(&self, width: f64, padding: u32) -> Result<u32> {
        let max = self.workbook.max_column_width() + padding;
        whole_number("The column width", width, 0.0, f64::from(max)).map(|width| width as u32)
    }
}
