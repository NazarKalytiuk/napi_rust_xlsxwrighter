//! Cell values, formulas, links, merged cells and cell formats.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{ExcelDateTime, Format, Url};

use super::{BlankNumbers, RuscWorksheet};
use crate::datetime::{DateTimeFormats, and_hms, from_js_time, from_timestamp, from_ymd};
use crate::format::RuscFormat;
use crate::formula::{RuscFormula, RuscFormulaData, to_formula};
use crate::richtext::{RuscRichText, rich_string_segments};
use crate::url::{RuscUrlData, to_url};
use crate::utility::{cell, range};
use crate::utils::{OrJsError, failed_to, invalid_arg, parse_ignore_error};

/// A value written to one cell.
enum CellValue {
    String(String),
    Number(f64),
    Boolean(bool),
    /// A JavaScript `Date`, as milliseconds since the Unix epoch.
    DateTime(f64),
}

impl CellValue {
    /// Reads a JavaScript cell value; `null` and `undefined` are no value, as
    /// `None` is for `rust_xlsxwriter`'s `Option` cell data.
    fn from_js(value: &Unknown<'_>) -> Result<Option<Self>> {
        // SAFETY: each `cast` follows the `get_type()` check for its type.
        let cell_value = match value.get_type()? {
            ValueType::String => Self::String(unsafe { value.cast()? }),
            ValueType::Number => Self::Number(unsafe { value.cast()? }),
            ValueType::Boolean => Self::Boolean(unsafe { value.cast()? }),
            ValueType::Object if value.is_date()? => {
                // SAFETY: `is_date()` established that this is a JavaScript Date.
                let time = unsafe { value.cast::<napi::JsDate>()? }.value_of()?;
                if time.is_nan() {
                    return Err(invalid_arg("Unsupported cell value: Invalid Date"));
                }
                Self::DateTime(time)
            }
            ValueType::Null | ValueType::Undefined => return Ok(None),
            value_type => return Err(unsupported_cell_value(value, value_type)?),
        };
        Ok(Some(cell_value))
    }
}

/// The error for a JavaScript value that cannot be written to a cell.
fn unsupported_cell_value(value: &Unknown<'_>, value_type: ValueType) -> Result<Error> {
    let kind = match value_type {
        ValueType::Object if value.is_array()? => "array",
        ValueType::Object => "object",
        ValueType::Function => "function",
        ValueType::Symbol => "symbol",
        ValueType::BigInt => "bigint",
        _ => "unknown",
    };
    Ok(invalid_arg(format!(
        "Unsupported cell value type: {kind}. Use a string, number, boolean, Date or null"
    )))
}

/// Writes `value` like `rust_xlsxwriter` writes `Option` cell data: no value
/// leaves the cell alone, or writes a blank cell when there is a format, and so
/// does an empty string or one of `blank_numbers`. A date is written with its
/// format from `dates`, so that it displays as a date. Returns whether the cell
/// was written.
fn write_cell(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    row: u32,
    col: u16,
    value: Option<CellValue>,
    format: Option<&Format>,
    dates: &DateTimeFormats,
    blank_numbers: BlankNumbers,
) -> std::result::Result<bool, rust_xlsxwriter::XlsxError> {
    let is_written = match (&value, format) {
        (None, None) => false,
        (Some(CellValue::String(s)), None) => !s.is_empty(),
        (Some(CellValue::Number(n)), None) => !blank_numbers.contains(*n),
        _ => true,
    };
    match (value, format) {
        (Some(CellValue::DateTime(time)), _) => {
            let datetime = from_js_time(time)?;
            worksheet.write_datetime_with_format(row, col, &datetime, dates.get(&datetime))
        }
        (Some(CellValue::String(s)), None) => worksheet.write_string(row, col, &s),
        (Some(CellValue::Number(n)), None) => worksheet.write_number(row, col, n),
        (Some(CellValue::Boolean(b)), None) => worksheet.write_boolean(row, col, b),
        (Some(CellValue::String(s)), Some(f)) => {
            worksheet.write_string_with_format(row, col, &s, f)
        }
        (Some(CellValue::Number(n)), Some(f)) => worksheet.write_number_with_format(row, col, n, f),
        (Some(CellValue::Boolean(b)), Some(f)) => {
            worksheet.write_boolean_with_format(row, col, b, f)
        }
        (None, Some(f)) => worksheet.write_blank(row, col, f),
        (None, None) => Ok(worksheet),
    }
    .map(|_| is_written)
}

/// Reads the array of cell values at `index` of `arrays`; `kind` names it in
/// the error, as a row or a column.
fn cell_values_at<'env>(arrays: &Array<'env>, index: u32, kind: &str) -> Result<Array<'env>> {
    match arrays.get::<Unknown<'env>>(index)? {
        // SAFETY: `is_array()` established that this is a JavaScript array.
        Some(values) if values.is_array()? => unsafe { values.cast::<Array>() },
        _ => Err(invalid_arg(format!(
            "Invalid {kind} at index {index}: expected an array of cell values"
        ))),
    }
}

#[napi]
impl RuscWorksheet {
    /// Write a value to a cell (auto-detects type). `null` or `undefined`
    /// writes nothing, or a blank cell with the format when one is given. A
    /// `Date` is written as a UTC datetime; without a number format of its own it
    /// gets Excel's built-in date or date-time format.
    #[napi]
    pub fn write(
        &self,
        row: f64,
        col: f64,
        #[napi(ts_arg_type = "string | number | boolean | Date | null | undefined")] value: Unknown,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let value = CellValue::from_js(&value)?;
        self.with_worksheet(|ws| {
            let dates = DateTimeFormats::new(format);
            let format = format.map(RuscFormat::to_format);
            let is_written = write_cell(
                ws,
                row,
                col,
                value,
                format.as_deref(),
                &dates,
                self.state.blank_numbers.get(),
            )
            .map_err(failed_to("write"))?;
            if is_written {
                self.note_no_formula(row, col);
            }
            Ok(())
        })
    }

    /// Write an array of values as a row starting at the given column.
    /// Uses lazy Array iteration — reads one cell at a time from the JS array
    /// instead of deserializing the entire row into Rust memory.
    /// Values are written as `write` writes them: `null`, `undefined` and
    /// holes leave the cell empty, or write a blank cell with the format.
    #[napi(strict)]
    pub fn write_row(
        &self,
        row: f64,
        start_col: f64,
        values: Array,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, start_col) = cell(row, start_col)?;
        let dates = DateTimeFormats::new(format);
        let format = format.map(RuscFormat::to_format);

        self.write_array_values(row, start_col, &values, format.as_deref(), &dates)
    }

    /// Write a 2D array of values starting at the given position.
    /// Uses lazy Array iteration — reads one row/cell at a time from JS,
    /// never materializing the entire grid in Rust memory.
    /// Values are written as `write` writes them: `null`, `undefined` and
    /// holes leave the cell empty, or write a blank cell with the format.
    #[napi(strict)]
    pub fn write_rows(
        &self,
        start_row: f64,
        start_col: f64,
        rows: Array,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (start_row, start_col) = cell(start_row, start_col)?;
        let dates = DateTimeFormats::new(format);
        let format = format.map(RuscFormat::to_format);

        for row_offset in 0..rows.len() {
            // Saturating is enough to reject a row: `u32::MAX` is past Excel's limit.
            let row = start_row.saturating_add(row_offset);
            let values = cell_values_at(&rows, row_offset, "row")?;
            self.write_array_values(row, start_col, &values, format.as_deref(), &dates)?;
        }

        Ok(())
    }

    /// Write an array of values as a column starting at the given row.
    /// Values are written as `write` writes them: `null`, `undefined` and
    /// holes leave the cell empty, or write a blank cell with the format.
    #[napi(strict)]
    pub fn write_column(
        &self,
        start_row: f64,
        col: f64,
        values: Array,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (start_row, col) = cell(start_row, col)?;
        let dates = DateTimeFormats::new(format);
        let format = format.map(RuscFormat::to_format);

        for index in 0..values.len() {
            let row = start_row.saturating_add(index);
            self.write_array_value(row, col.into(), &values, index, format.as_deref(), &dates)?;
        }

        Ok(())
    }

    /// Write a 2D array of values, an array per column, starting at the given
    /// position. Values are written as `write` writes them, row by row, so that
    /// every column is complete in constant and low memory mode too.
    #[napi(strict)]
    pub fn write_column_matrix(
        &self,
        start_row: f64,
        start_col: f64,
        columns: Array,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (start_row, start_col) = cell(start_row, start_col)?;
        let dates = DateTimeFormats::new(format);
        let format = format.map(RuscFormat::to_format);
        let columns = (0..columns.len())
            .map(|index| cell_values_at(&columns, index, "column"))
            .collect::<Result<Vec<_>>>()?;
        let row_count = columns.iter().map(Array::len).max().unwrap_or(0);

        for index in 0..row_count {
            let row = start_row.saturating_add(index);
            for (col, values) in (u32::from(start_col)..).zip(&columns) {
                if index < values.len() {
                    self.write_array_value(row, col, values, index, format.as_deref(), &dates)?;
                }
            }
        }

        Ok(())
    }

    /// Write a string to a cell
    #[napi]
    pub fn write_string(&self, row: f64, col: f64, value: String) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.write_string(row, col, &value)
                .or_js_error("write string")?;
            // An empty string leaves the cell alone.
            if !value.is_empty() {
                self.note_no_formula(row, col);
            }
            Ok(())
        })
    }

    /// Write a number to a cell
    #[napi]
    pub fn write_number(&self, row: f64, col: f64, value: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.write_number(row, col, value)
                .or_js_error("write number")?;
            if !self.state.blank_numbers.get().contains(value) {
                self.note_no_formula(row, col);
            }
            Ok(())
        })
    }

    /// Write a boolean to a cell
    #[napi]
    pub fn write_boolean(&self, row: f64, col: f64, value: bool) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.write_boolean(row, col, value)
                .or_js_error("write boolean")?;
            self.note_no_formula(row, col);
            Ok(())
        })
    }

    /// Write a blank cell with formatting
    #[napi]
    pub fn write_blank(&self, row: f64, col: f64, format: &RuscFormat) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.write_blank(row, col, &format.to_format())
                .or_js_error("write blank cell")?;
            self.note_no_formula(row, col);
            Ok(())
        })
    }

    /// Write a rich text string (multi-format text) to a cell.
    ///
    /// `richText` is `[text, format]` segments, or a deprecated `RuscRichText`; a
    /// segment without a format uses the default cell font. Segments are plain data,
    /// so nothing outlives the call. Empty segments are skipped, and a rich string
    /// whose segments are all empty leaves the cell untouched.
    #[napi]
    pub fn write_rich_string(
        &self,
        row: f64,
        col: f64,
        rich_text: Either<&RuscRichText, Vec<(String, Option<&RuscFormat>)>>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.write_rich_text(row, col, &rich_text, None)
    }

    /// Write a rich text string with an additional cell format.
    ///
    /// `richText` is as for `writeRichString`. A rich string whose segments are all
    /// empty writes a blank cell with the cell format.
    #[napi]
    pub fn write_rich_string_with_format(
        &self,
        row: f64,
        col: f64,
        rich_text: Either<&RuscRichText, Vec<(String, Option<&RuscFormat>)>>,
        cell_format: &RuscFormat,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.write_rich_text(row, col, &rich_text, Some(cell_format))
    }

    /// Write a datetime from a Unix timestamp (seconds since 1970-01-01 UTC),
    /// including its fraction of a second
    #[napi]
    pub fn write_datetime_from_timestamp(
        &self,
        row: f64,
        col: f64,
        timestamp: f64,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let datetime = from_timestamp(timestamp)
            .map_err(|e| invalid_arg(format!("Failed to create datetime from timestamp: {e}")))?;
        self.write_datetime(row, col, &datetime, format)
    }

    /// Write a datetime from year, month, day components
    #[napi]
    pub fn write_datetime_from_ymd(
        &self,
        row: f64,
        col: f64,
        year: f64,
        month: f64,
        day: f64,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let datetime = from_ymd(year, month, day)?;
        self.write_datetime(row, col, &datetime, format)
    }

    /// Write a datetime from year, month, day, hour, minute, second components
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn write_datetime_from_ymd_hms(
        &self,
        row: f64,
        col: f64,
        year: f64,
        month: f64,
        day: f64,
        hour: f64,
        min: f64,
        sec: f64,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let datetime = and_hms(from_ymd(year, month, day)?, hour, min, sec)?;
        self.write_datetime(row, col, &datetime, format)
    }

    /// Write a datetime from an ISO 8601 string (e.g., "2023-01-25T12:30:00")
    #[napi]
    pub fn write_datetime_from_string(
        &self,
        row: f64,
        col: f64,
        datetime_str: String,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let datetime = ExcelDateTime::parse_from_str(&datetime_str)
            .map_err(failed_to("parse datetime string"))?;
        self.write_datetime(row, col, &datetime, format)
    }

    /// Write a value with formatting to a cell; `null` or `undefined` writes
    /// a blank cell with the format
    #[napi]
    pub fn write_with_format(
        &self,
        row: f64,
        col: f64,
        #[napi(ts_arg_type = "string | number | boolean | Date | null | undefined")] value: Unknown,
        format: &RuscFormat,
    ) -> Result<()> {
        self.write(row, col, value, Some(format))
    }

    /// Set the format of a cell, keeping its data, or of an empty cell
    #[napi]
    pub fn set_cell_format(&self, row: f64, col: f64, format: &RuscFormat) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.set_cell_format(row, col, &format.to_format())
                .or_js_error("set cell format")
        })
    }

    /// Set the format of every cell in a range, keeping their data
    #[napi]
    pub fn set_range_format(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_range_format(
                first_row,
                first_col,
                last_row,
                last_col,
                &format.to_format(),
            )
            .or_js_error("set range format")
        })
    }

    /// Set the format of every cell in a range, keeping their data, and draw the
    /// border of `borderFormat` around the range
    #[napi]
    pub fn set_range_format_with_border(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        cell_format: &RuscFormat,
        border_format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_range_format_with_border(
                first_row,
                first_col,
                last_row,
                last_col,
                &cell_format.to_format(),
                &border_format.to_format(),
            )
            .or_js_error("set range format")
        })
    }

    /// Remove the data and format of a cell
    #[napi]
    pub fn clear_cell(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.clear_cell(row, col);
            Ok(())
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }

    /// Remove the format of a cell, keeping its data
    #[napi]
    pub fn clear_cell_format(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.clear_cell_format(row, col);
            Ok(())
        })
    }

    /// Turn off an Excel warning, such as "number stored as text", for a cell.
    /// Excel allows one rule per cell or range.
    #[napi]
    pub fn ignore_error(&self, row: f64, col: f64, error_type: String) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let error_type = parse_ignore_error(&error_type)?;
        self.with_worksheet(|ws| {
            ws.ignore_error(row, col, error_type)
                .or_js_error("ignore error")
        })
    }

    /// Turn off an Excel warning for a range of cells. Excel allows one rule per
    /// cell or range.
    #[napi]
    pub fn ignore_error_range(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        error_type: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let error_type = parse_ignore_error(&error_type)?;
        self.with_worksheet(|ws| {
            ws.ignore_error_range(first_row, first_col, last_row, last_col, error_type)
                .or_js_error("ignore error")
        })
    }

    /// Merge a range of cells
    #[napi]
    pub fn merge_range(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        value: String,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            // `rust_xlsxwriter` checks this only for a pivot table over merged cells.
            let pivot_tables = self.state.pivot_table_cells.borrow();
            if let Some((col, row, _)) = pivot_tables.iter().find(|(col, first, last)| {
                (first_col..=last_col).contains(col) && first_row <= *last && last_row >= *first
            }) {
                return Err(invalid_arg(format!(
                    "The range to merge overlaps the pivot table at {}",
                    rust_xlsxwriter::utility::row_col_to_cell(*row, *col)
                )));
            }

            if let Some(fmt) = format {
                let f = fmt.to_format();
                ws.merge_range(first_row, first_col, last_row, last_col, &value, &f)
            } else {
                ws.merge_range(
                    first_row,
                    first_col,
                    last_row,
                    last_col,
                    &value,
                    &Format::new(),
                )
            }
            .or_js_error("merge range")?;
            self.note_no_formulas((first_row, first_col, last_row, last_col));
            Ok(())
        })
    }

    /// Merge a range of cells with formatting
    #[napi]
    pub fn merge_range_with_format(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        value: String,
        format: &RuscFormat,
    ) -> Result<()> {
        self.merge_range(
            first_row,
            first_col,
            last_row,
            last_col,
            value,
            Some(format),
        )
    }

    /// Write a formula to a cell
    #[napi]
    pub fn write_formula(
        &self,
        row: f64,
        col: f64,
        formula: Either<&RuscFormula, RuscFormulaData>,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let formula = to_formula(formula);
        self.with_worksheet(|ws| {
            if let Some(fmt) = format {
                let f = fmt.to_format();
                ws.write_formula_with_format(row, col, formula, &f)
            } else {
                ws.write_formula(row, col, formula)
            }
            .or_js_error("write formula")?;
            self.note_formula(row, col);
            Ok(())
        })
    }

    /// Write a dynamic array formula to a cell (Excel 365)
    #[napi]
    pub fn write_dynamic_formula(
        &self,
        row: f64,
        col: f64,
        formula: Either<&RuscFormula, RuscFormulaData>,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let formula = to_formula(formula);
        self.with_worksheet(|ws| {
            if let Some(fmt) = format {
                let f = fmt.to_format();
                ws.write_dynamic_array_formula_with_format(row, col, row, col, formula, &f)
            } else {
                ws.write_dynamic_array_formula(row, col, row, col, formula)
            }
            .or_js_error("write dynamic formula")?;
            self.note_formula(row, col);
            Ok(())
        })
    }

    /// Write an array formula to a range of cells
    #[napi]
    pub fn write_array_formula(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        formula: Either<&RuscFormula, RuscFormulaData>,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let formula = to_formula(formula);
        self.with_worksheet(|ws| {
            if let Some(fmt) = format {
                let f = fmt.to_format();
                ws.write_array_formula_with_format(
                    first_row, first_col, last_row, last_col, formula, &f,
                )
            } else {
                ws.write_array_formula(first_row, first_col, last_row, last_col, formula)
            }
            .or_js_error("write array formula")?;
            self.note_array_formula((first_row, first_col, last_row, last_col));
            Ok(())
        })
    }

    /// Write a dynamic array formula to a range of cells (Excel 365)
    #[napi]
    pub fn write_dynamic_array_formula(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        formula: Either<&RuscFormula, RuscFormulaData>,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let formula = to_formula(formula);
        self.with_worksheet(|ws| {
            match format {
                Some(format) => ws.write_dynamic_array_formula_with_format(
                    first_row,
                    first_col,
                    last_row,
                    last_col,
                    formula,
                    &format.to_format(),
                ),
                None => ws
                    .write_dynamic_array_formula(first_row, first_col, last_row, last_col, formula),
            }
            .or_js_error("write dynamic array formula")
        })?;
        self.note_array_formula((first_row, first_col, last_row, last_col));
        Ok(())
    }

    /// Set the result of a formula that is already written, for applications
    /// that don't recalculate. Not available in constant and low memory mode.
    #[napi]
    pub fn set_formula_result(&self, row: f64, col: f64, result: String) -> Result<()> {
        let (row, col) = cell(row, col)?;
        // There `rust_xlsxwriter` looks for the formula in the row being
        // written, whatever `row` is.
        if self.writes_rows_to_disk() {
            return Err(Error::new(
                Status::GenericFailure,
                "Formula results can't be set after writing the formula in constant or low memory mode: set the result of the Formula before writing it",
            ));
        }

        // `rust_xlsxwriter` only prints a warning.
        if !self.state.formula_cells.borrow().contains(&(row, col)) {
            return Err(invalid_arg(format!(
                "The cell at row {row}, col {col} doesn't contain a formula"
            )));
        }
        self.with_worksheet(|ws| {
            ws.set_formula_result(row, col, result);
            Ok(())
        })
    }

    /// Set the result of formulas that are written afterwards without one; it is
    /// 0 by default
    #[napi]
    pub fn set_formula_result_default(&self, result: String) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_formula_result_default(result);
            Ok(())
        })
    }

    /// Set the string that is written for NaN; it is the error #NUM! by default
    #[napi]
    pub fn set_nan_value(&self, value: String) -> Result<()> {
        let nan = value.is_empty();
        self.with_worksheet(|ws| {
            ws.set_nan_value(value);
            Ok(())
        })?;
        let numbers = self.state.blank_numbers.get();
        self.state
            .blank_numbers
            .set(BlankNumbers { nan, ..numbers });
        Ok(())
    }

    /// Set the string that is written for Infinity; it is the error #DIV/0! by default
    #[napi]
    pub fn set_infinity_value(&self, value: String) -> Result<()> {
        let infinity = value.is_empty();
        self.with_worksheet(|ws| {
            ws.set_infinity_value(value);
            Ok(())
        })?;
        let numbers = self.state.blank_numbers.get();
        self.state.blank_numbers.set(BlankNumbers {
            infinity,
            ..numbers
        });
        Ok(())
    }

    /// Set the string that is written for -Infinity; it is the error #DIV/0! by default
    #[napi]
    pub fn set_neg_infinity_value(&self, value: String) -> Result<()> {
        let neg_infinity = value.is_empty();
        self.with_worksheet(|ws| {
            ws.set_neg_infinity_value(value);
            Ok(())
        })?;
        let numbers = self.state.blank_numbers.get();
        self.state.blank_numbers.set(BlankNumbers {
            neg_infinity,
            ..numbers
        });
        Ok(())
    }

    /// Insert a checkbox, a boolean that Excel 365 shows as a checkbox
    #[napi]
    pub fn insert_checkbox(
        &self,
        row: f64,
        col: f64,
        checked: bool,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            match format {
                Some(format) => {
                    ws.insert_checkbox_with_format(row, col, checked, &format.to_format())
                }
                None => ws.insert_checkbox(row, col, checked),
            }
            .or_js_error("insert checkbox")
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }

    /// Write a URL to a cell
    #[napi]
    pub fn write_url(
        &self,
        row: f64,
        col: f64,
        url: Either<String, RuscUrlData>,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.write_link(row, col, &to_url(url.into())?, format)
    }

    /// Write a URL to a cell with custom display text, which replaces the text
    /// of the URL if it has one
    #[napi]
    pub fn write_url_with_text(
        &self,
        row: f64,
        col: f64,
        url: Either<String, RuscUrlData>,
        text: String,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.write_link(row, col, &to_url(url.into())?.set_text(text), format)
    }
}

impl RuscWorksheet {
    /// Writes a URL, with the cell format when one is given.
    fn write_link(&self, row: u32, col: u16, url: &Url, format: Option<&RuscFormat>) -> Result<()> {
        self.with_worksheet(|ws| {
            match format {
                Some(format) => ws.write_url_with_format(row, col, url, &format.to_format()),
                None => ws.write_url(row, col, url),
            }
            .or_js_error("write URL")
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }

    /// Writes a rich string, with the cell format when one is given.
    fn write_rich_text(
        &self,
        row: u32,
        col: u16,
        rich_text: &Either<&RuscRichText, Vec<(String, Option<&RuscFormat>)>>,
        cell_format: Option<&RuscFormat>,
    ) -> Result<()> {
        self.with_worksheet(|ws| {
            let default_format = self.workbook.default_format();
            let segments = rich_string_segments(rich_text, &default_format);
            let cell_format = cell_format.map(RuscFormat::to_format);

            if segments.is_empty() {
                if let Some(format) = &cell_format {
                    ws.write_blank(row, col, format)
                        .or_js_error("write blank cell")?;
                    self.note_no_formula(row, col);
                }
                return Ok(());
            }

            let rich_string: Vec<(&Format, &str)> = segments
                .iter()
                .map(|(format, text)| (&**format, *text))
                .collect();
            match &cell_format {
                Some(format) => ws.write_rich_string_with_format(row, col, &rich_string, format),
                None => ws.write_rich_string(row, col, &rich_string),
            }
            .or_js_error("write rich string")?;
            self.note_no_formula(row, col);
            Ok(())
        })
    }

    /// Writes `values` to consecutive cells of `row`, starting at `start_col`.
    fn write_array_values(
        &self,
        row: u32,
        start_col: u16,
        values: &Array<'_>,
        format: Option<&Format>,
        dates: &DateTimeFormats,
    ) -> Result<()> {
        for index in 0..values.len() {
            let col = u32::from(start_col).saturating_add(index);
            self.write_array_value(row, col, values, index, format, dates)?;
        }

        Ok(())
    }

    /// Writes the value at `index` of `values` the way `write` writes one value,
    /// so a missing value leaves the cell empty or writes a formatted blank.
    ///
    /// Reading an array element can run JavaScript, a getter or a `Proxy` trap,
    /// that uses this workbook. The lock isn't reentrant, so it is held only
    /// while a value is written, never while one is read.
    fn write_array_value(
        &self,
        row: u32,
        column: u32,
        values: &Array<'_>,
        index: u32,
        format: Option<&Format>,
        dates: &DateTimeFormats,
    ) -> Result<()> {
        let value = match values.get::<Unknown<'_>>(index)? {
            Some(value) => CellValue::from_js(&value).map_err(|error| {
                Error::new(
                    error.status,
                    format!("Invalid value at row {row}, col {column}: {}", error.reason),
                )
            })?,
            None => None,
        };

        // `u16::MAX` is past Excel's column limit too, so a column that doesn't
        // fit is rejected like any other after the last one.
        let col = u16::try_from(column).unwrap_or(u16::MAX);
        let is_written = self.with_worksheet(|ws| {
            write_cell(
                ws,
                row,
                col,
                value,
                format,
                dates,
                self.state.blank_numbers.get(),
            )
            .map_err(|error| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to write at row {row}, col {column}: {error}"),
                )
            })
        })?;
        if is_written {
            self.note_no_formula(row, col);
        }
        Ok(())
    }

    /// Writes a datetime with the format, or with one of Excel's built-in date
    /// formats if it has no number format.
    fn write_datetime(
        &self,
        row: u32,
        col: u16,
        datetime: &ExcelDateTime,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.write_datetime_with_format(
                row,
                col,
                datetime,
                DateTimeFormats::new(format).get(datetime),
            )
            .or_js_error("write datetime")
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }
}
