use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    ConditionalFormat, ConditionalFormat2ColorScale, ConditionalFormat3ColorScale,
    ConditionalFormatAverage, ConditionalFormatBlank, ConditionalFormatCell,
    ConditionalFormatDataBar, ConditionalFormatDate, ConditionalFormatDuplicate,
    ConditionalFormatError, ConditionalFormatFormula, ConditionalFormatIconSet,
    ConditionalFormatText, ConditionalFormatTop, ExcelDateTime, Format, Url,
};
use std::cell::{Cell, RefCell};
use std::collections::HashSet;
use std::rc::Rc;
use std::sync::Arc;

use crate::button::RuscButton;
use crate::chart::RuscChart;
use crate::conditional_format::{
    RuscConditionalFormat, parse_average_rule, parse_cell_rule, parse_date_rule, parse_icon_type,
    parse_text_rule, parse_top_rule,
};
use crate::datetime::{DateTimeFormats, and_hms, from_js_time, from_timestamp, from_ymd};
use crate::filter::RuscFilterCondition;
use crate::format::RuscFormat;
use crate::formula::{RuscFormula, RuscFormulaData, to_formula};
use crate::header_footer::{HeaderFooter, Section};
use crate::image::RuscImage;
use crate::note::RuscNote;
use crate::pivot_table::RuscPivotTable;
use crate::protection::RuscProtectionOptions;
use crate::richtext::{RuscRichText, rich_string_segments};
use crate::shape::RuscShape;
use crate::shared::SharedWorkbook;
use crate::sparkline::RuscSparkline;
use crate::table::RuscTable;
use crate::url::{RuscUrlData, to_url};
use crate::utility::{
    cell, col_index, col_range, offsets, range, range_cells, row_index, row_range,
};
use crate::utils::{
    MAX_OBJECT_HEIGHT, finite_number, invalid_arg, non_negative_number, number_between,
    parse_color_or_default, parse_ignore_error, parse_rgb_color, whole_number,
};
use crate::validation::RuscDataValidation;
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

/// What this package has to remember of a sheet, because `rust_xlsxwriter` has no
/// getter for it. All `RuscWorksheet`s of a sheet share it.
pub(crate) struct SheetState {
    /// The cell of the last `setFreezePanes()` call, `(0, 0)` without panes.
    freeze_cell: Cell<(u32, u16)>,
    header: RefCell<HeaderFooter>,
    footer: RefCell<HeaderFooter>,
    /// Whether `filterAutomaticOff()` was called.
    filter_automatic_off: Cell<bool>,
    /// The number of saves before the first filter condition that hides rows
    /// automatically was set; `None` without such a condition.
    hides_rows_after_saves: Cell<Option<u32>>,
    /// The cells that pivot tables are known to have: a column with the first and
    /// the last row.
    pivot_table_cells: RefCell<Vec<(u16, u32, u32)>>,
    objects: RefCell<DrawingObjects>,
    /// The cells with a formula. They stay empty in constant and low memory mode,
    /// where the result of a written formula can't be set.
    formula_cells: RefCell<HashSet<(u32, u16)>>,
    blank_numbers: Cell<BlankNumbers>,
    is_chartsheet: bool,
}

/// The numbers without a place in a file that are written as an empty string,
/// which leaves a cell alone unless there is a format.
#[derive(Clone, Copy, Default)]
struct BlankNumbers {
    nan: bool,
    infinity: bool,
    neg_infinity: bool,
}

impl BlankNumbers {
    fn contains(self, number: f64) -> bool {
        self.nan && number.is_nan()
            || self.infinity && number == f64::INFINITY
            || self.neg_infinity && number == f64::NEG_INFINITY
    }
}

/// The row, the column and the offsets of an object. Another object of the same kind
/// at the same position replaces it.
type Position = (u32, u16, u32, u32);

/// The objects of a sheet that matter for the links of shapes: `rust_xlsxwriter` gives
/// these links the id of another object if the sheet has more than one chart.
#[derive(Default)]
struct DrawingObjects {
    charts: HashSet<Position>,
    linked_shapes: HashSet<Position>,
}

impl DrawingObjects {
    fn check_new_chart(&self, position: Position) -> Result<()> {
        let is_new = !self.charts.contains(&position);
        Self::check(
            self.charts.len() + usize::from(is_new),
            self.linked_shapes.len(),
        )
    }

    fn check_new_linked_shape(&self) -> Result<()> {
        Self::check(self.charts.len(), self.linked_shapes.len() + 1)
    }

    fn check(charts: usize, linked_shapes: usize) -> Result<()> {
        if charts > 1 && linked_shapes > 0 {
            return Err(invalid_arg(
                "A worksheet that has a shape with a URL can only have one chart",
            ));
        }
        Ok(())
    }
}

impl SheetState {
    pub(crate) fn new(is_chartsheet: bool) -> Self {
        Self {
            freeze_cell: Cell::new((0, 0)),
            header: RefCell::new(HeaderFooter::new("header")),
            footer: RefCell::new(HeaderFooter::new("footer")),
            filter_automatic_off: Cell::new(false),
            hides_rows_after_saves: Cell::new(None),
            pivot_table_cells: RefCell::new(vec![]),
            objects: RefCell::default(),
            formula_cells: RefCell::default(),
            blank_numbers: Cell::default(),
            is_chartsheet,
        }
    }
}

/// Worksheet wrapper for Excel sheet manipulation. It is also the one of a
/// chartsheet, which has only a part of the methods in the public API.
#[napi]
pub struct RuscWorksheet {
    workbook: Arc<SharedWorkbook>,
    index: usize,
    state: Rc<SheetState>,
}

impl RuscWorksheet {
    pub(crate) fn new(workbook: Arc<SharedWorkbook>, index: usize, state: Rc<SheetState>) -> Self {
        Self {
            workbook,
            index,
            state,
        }
    }

    /// Checks a column width in pixels. `cellAutofitWidth()` returns up to
    /// `padding` more than the largest width.
    fn column_width_pixels(&self, width: f64, padding: u32) -> Result<u32> {
        let max = self.workbook.max_column_width() + padding;
        whole_number("The column width", width, 0.0, f64::from(max)).map(|width| width as u32)
    }

    /// Whether rows are written to disk as they are completed, in constant and
    /// low memory mode.
    fn writes_rows_to_disk(&self) -> bool {
        self.workbook.is_disk_worksheet(self.index)
    }

    /// Takes note of a cell that got a formula.
    fn note_formula(&self, row: u32, col: u16) {
        if !self.writes_rows_to_disk() {
            self.state.formula_cells.borrow_mut().insert((row, col));
        }
    }

    /// Takes note of a cell whose content was replaced or removed.
    fn note_no_formula(&self, row: u32, col: u16) {
        let mut cells = self.state.formula_cells.borrow_mut();
        if !cells.is_empty() {
            cells.remove(&(row, col));
        }
    }

    /// Takes note of cells whose content was replaced.
    fn note_no_formulas(&self, (first_row, first_col, last_row, last_col): (u32, u16, u32, u16)) {
        let mut cells = self.state.formula_cells.borrow_mut();
        let rows = first_row..=last_row;
        let cols = first_col..=last_col;
        // Goes through the range or the formulas, whichever are fewer.
        if rows.clone().count().saturating_mul(cols.len()) > cells.len() {
            cells.retain(|(row, col)| !rows.contains(row) || !cols.contains(col));
        } else {
            for row in rows {
                for col in cols.clone() {
                    cells.remove(&(row, col));
                }
            }
        }
    }

    /// Takes note of an array formula, which is in the first cell of its range.
    /// The others get a number.
    fn note_array_formula(&self, range: (u32, u16, u32, u16)) {
        self.note_no_formulas(range);
        self.note_formula(range.0, range.1);
    }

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
}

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
                    return Err(Error::new(
                        Status::InvalidArg,
                        "Unsupported cell value: Invalid Date",
                    ));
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
    Ok(Error::new(
        Status::InvalidArg,
        format!("Unsupported cell value type: {kind}. Use a string, number, boolean, Date or null"),
    ))
}

/// Converts the result of a fluent `rust_xlsxwriter` call into a JavaScript
/// result, naming the failed action in the error.
pub(crate) trait OrJsError {
    fn or_js_error(self, action: &str) -> Result<()>;
}

impl<T> OrJsError for std::result::Result<T, rust_xlsxwriter::XlsxError> {
    fn or_js_error(self, action: &str) -> Result<()> {
        self.map(drop)
            .map_err(|e| Error::new(Status::GenericFailure, format!("Failed to {action}: {e}")))
    }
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
        _ => Err(Error::new(
            Status::InvalidArg,
            format!("Invalid {kind} at index {index}: expected an array of cell values"),
        )),
    }
}

/// Checks the rows or columns to break pages at. `rust_xlsxwriter` ignores an
/// empty list and a break at 0, and panics if 0 is the only break.
fn page_breaks(breaks: &[f64], max: u32) -> Result<Vec<u32>> {
    if breaks.is_empty() {
        return Err(Error::new(
            Status::InvalidArg,
            "Page breaks must have at least one break",
        ));
    }
    breaks
        .iter()
        .map(|&page_break| {
            if page_break.fract() == 0.0 && (1.0..=f64::from(max)).contains(&page_break) {
                // Lossless: a whole number in the range of `u32`.
                Ok(page_break as u32)
            } else {
                Err(Error::new(
                    Status::InvalidArg,
                    format!("Page breaks must be whole numbers from 1 to {max}, got {page_break}"),
                ))
            }
        })
        .collect()
}

#[napi]
impl RuscWorksheet {
    /// The position of the sheet in the workbook, from 0
    #[napi]
    pub fn index(&self) -> u32 {
        self.index as u32
    }

    /// Whether the sheet is a chartsheet
    #[napi]
    pub fn is_chartsheet(&self) -> bool {
        self.state.is_chartsheet
    }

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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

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
        .map_err(|e| Error::new(Status::GenericFailure, format!("Failed to write: {}", e)))?;
        if is_written {
            self.note_no_formula(row, col);
        }
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.write_string(row, col, &value).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write string: {}", e),
            )
        })?;
        // An empty string leaves the cell alone.
        if !value.is_empty() {
            self.note_no_formula(row, col);
        }
        Ok(())
    }

    /// Write a number to a cell
    #[napi]
    pub fn write_number(&self, row: f64, col: f64, value: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.write_number(row, col, value).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write number: {}", e),
            )
        })?;
        if !self.state.blank_numbers.get().contains(value) {
            self.note_no_formula(row, col);
        }
        Ok(())
    }

    /// Write a boolean to a cell
    #[napi]
    pub fn write_boolean(&self, row: f64, col: f64, value: bool) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.write_boolean(row, col, value).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write boolean: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }

    /// Write a blank cell with formatting
    #[napi]
    pub fn write_blank(&self, row: f64, col: f64, format: &RuscFormat) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.write_blank(row, col, &format.to_format()).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write blank cell: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let datetime = from_timestamp(timestamp)
            .map_err(|e| invalid_arg(format!("Failed to create datetime from timestamp: {e}")))?;

        ws.write_datetime_with_format(
            row,
            col,
            &datetime,
            DateTimeFormats::new(format).get(&datetime),
        )
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write datetime: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let datetime = from_ymd(year, month, day)?;

        ws.write_datetime_with_format(
            row,
            col,
            &datetime,
            DateTimeFormats::new(format).get(&datetime),
        )
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write datetime: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let datetime = and_hms(from_ymd(year, month, day)?, hour, min, sec)?;

        ws.write_datetime_with_format(
            row,
            col,
            &datetime,
            DateTimeFormats::new(format).get(&datetime),
        )
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write datetime: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let datetime = ExcelDateTime::parse_from_str(&datetime_str).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to parse datetime string: {}", e),
            )
        })?;

        ws.write_datetime_with_format(
            row,
            col,
            &datetime,
            DateTimeFormats::new(format).get(&datetime),
        )
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write datetime: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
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

    /// Set the width of a column
    #[napi]
    pub fn set_column_width(&self, col: f64, width: f64) -> Result<()> {
        let col = col_index("The column", col)?;
        let width = number_between("The column width", width, 0.0, MAX_COLUMN_WIDTH)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_column_width(col, width).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set column width: {}", e),
            )
        })?;
        Ok(())
    }

    /// Set the height of a row
    #[napi]
    pub fn set_row_height(&self, row: f64, height: f64) -> Result<()> {
        let row = row_index("The row", row)?;
        let height = number_between("The row height", height, 0.0, MAX_ROW_HEIGHT)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_row_height(row, height).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set row height: {}", e),
            )
        })?;
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_default_row_height(height);
        Ok(())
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

    /// Set the exclusive upper row bound inspected by autofit.
    #[napi]
    pub fn set_autofit_max_row(&self, max_row: f64) -> Result<()> {
        let max_row = row_index("The maximum row", max_row)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_autofit_max_row(max_row);
        Ok(())
    }

    /// Limit the autofitted column width in pixels.
    #[napi]
    pub fn set_autofit_max_width(&self, max_width: f64) -> Result<()> {
        let max_width =
            whole_number("The maximum width", max_width, 0.0, MAX_AUTOFIT_WIDTH)? as u32;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_autofit_max_width(max_width);
        Ok(())
    }

    /// Autofit worksheet columns based on their cell contents.
    #[napi]
    pub fn autofit(&self) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.autofit();
        Ok(())
    }

    /// Set the name of the worksheet
    #[napi]
    pub fn set_name(&self, name: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_name(&name).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set worksheet name: {}", e),
            )
        })?;
        Ok(())
    }

    /// The name of the worksheet
    #[napi]
    pub fn name(&self) -> Result<String> {
        self.with_worksheet(|ws| Ok(ws.name()))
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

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
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to merge range: {}", e),
            )
        })?;
        self.note_no_formulas((first_row, first_col, last_row, last_col));
        Ok(())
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

    /// Insert a note (post-it style comment) to a cell
    #[napi]
    pub fn insert_note(&self, row: f64, col: f64, note: &RuscNote) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_note(row, col, note.get_note()).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to insert note: {}", e),
            )
        })?;
        Ok(())
    }

    /// Set the default author name for all notes in the worksheet
    #[napi]
    pub fn set_default_note_author(&self, name: String) -> Result<()> {
        if name.chars().count() > 52 {
            return Err(Error::new(
                Status::InvalidArg,
                "Author name must be less than 52 characters".to_string(),
            ));
        }

        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_default_note_author(&name);
        Ok(())
    }

    /// Show all notes of the worksheet, except those hidden with
    /// `setVisible(false)`
    #[napi]
    pub fn show_all_notes(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.show_all_notes(enable);
            Ok(())
        })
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        if let Some(fmt) = format {
            let f = fmt.to_format();
            ws.write_formula_with_format(row, col, formula, &f)
        } else {
            ws.write_formula(row, col, formula)
        }
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write formula: {}", e),
            )
        })?;
        self.note_formula(row, col);
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        if let Some(fmt) = format {
            let f = fmt.to_format();
            ws.write_dynamic_array_formula_with_format(row, col, row, col, formula, &f)
        } else {
            ws.write_dynamic_array_formula(row, col, row, col, formula)
        }
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write dynamic formula: {}", e),
            )
        })?;
        self.note_formula(row, col);
        Ok(())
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        if let Some(fmt) = format {
            let f = fmt.to_format();
            ws.write_array_formula_with_format(
                first_row, first_col, last_row, last_col, formula, &f,
            )
        } else {
            ws.write_array_formula(first_row, first_col, last_row, last_col, formula)
        }
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write array formula: {}", e),
            )
        })?;
        self.note_array_formula((first_row, first_col, last_row, last_col));
        Ok(())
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
            return Err(Error::new(
                Status::InvalidArg,
                format!("The cell at row {row}, col {col} doesn't contain a formula"),
            ));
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.add_data_validation(
            first_row,
            first_col,
            last_row,
            last_col,
            validation.get_validation(),
        )
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to add data validation: {}", e),
            )
        })?;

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

    /// Freeze panes at the specified row and column
    #[napi]
    pub fn set_freeze_panes(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.set_freeze_panes(row, col)
                // (0, 0) is the default: the first cell that isn't frozen. The
                // top cell of earlier panes may be frozen in these.
                .and_then(|ws| ws.set_freeze_panes_top_cell(0, 0))
                .or_js_error("set freeze panes")
        })?;
        self.state.freeze_cell.set((row, col));
        Ok(())
    }

    /// Set the first visible cell in the scrolling area of the frozen panes.
    /// Call it after `setFreezePanes`, which resets it.
    #[napi]
    pub fn set_freeze_panes_top_cell(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (freeze_row, freeze_col) = self.state.freeze_cell.get();
        if (freeze_row, freeze_col) == (0, 0) {
            return Err(Error::new(
                Status::GenericFailure,
                "The worksheet has no frozen panes: call setFreezePanes() first",
            ));
        }
        if row < freeze_row || col < freeze_col {
            return Err(Error::new(
                Status::InvalidArg,
                format!(
                    "The top cell at row {row}, col {col} is in the frozen area: the scrolling area starts at row {freeze_row}, col {freeze_col}"
                ),
            ));
        }
        self.with_worksheet(|ws| {
            ws.set_freeze_panes_top_cell(row, col)
                .or_js_error("set freeze panes top cell")
        })
    }

    /// Add a conditional format of any type. The worksheet keeps a copy, so the
    /// conditional format can be added again and changed.
    #[napi]
    pub fn add_conditional_format(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        conditional_format: RuscConditionalFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let range = (first_row, first_col, last_row, last_col);
        match conditional_format {
            Either13::A(cell) => self.add_complete_conditional_format(range, &cell.format),
            Either13::B(text) => self.add_complete_conditional_format(range, &text.format),
            Either13::C(top) => self.add_complete_conditional_format(range, &top.format),
            Either13::D(average) => self.add_complete_conditional_format(range, &average.format),
            Either13::E(date) => self.add_complete_conditional_format(range, &date.format),
            Either13::F(formula) => self.add_complete_conditional_format(range, &formula.format),
            Either13::G(blank) => self.add_complete_conditional_format(range, &blank.format),
            Either13::H(error) => self.add_complete_conditional_format(range, &error.format),
            Either13::I(duplicate) => {
                self.add_complete_conditional_format(range, &duplicate.format)
            }
            Either13::J(scale) => self.add_complete_conditional_format(range, &scale.format),
            Either13::K(scale) => self.add_complete_conditional_format(range, &scale.format),
            Either13::L(data_bar) => self.add_complete_conditional_format(range, &data_bar.format),
            Either13::M(icon_set) => {
                self.add_complete_conditional_format(range, &icon_set.build()?)
            }
        }
    }

    /// Add 2-color scale conditional formatting
    #[napi]
    pub fn add_conditional_format_2color_scale(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        min_color: String,
        max_color: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormat2ColorScale::new()
            .set_minimum_color(parse_rgb_color("min color", &min_color)?)
            .set_maximum_color(parse_rgb_color("max color", &max_color)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add 2-color scale",
        )
    }

    /// Add 3-color scale conditional formatting
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_3color_scale(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        min_color: String,
        mid_color: String,
        max_color: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormat3ColorScale::new()
            .set_minimum_color(parse_rgb_color("min color", &min_color)?)
            .set_midpoint_color(parse_rgb_color("mid color", &mid_color)?)
            .set_maximum_color(parse_rgb_color("max color", &max_color)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add 3-color scale",
        )
    }

    /// Add data bar conditional formatting
    #[napi]
    pub fn add_conditional_format_data_bar(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        bar_color: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatDataBar::new()
            .set_fill_color(parse_rgb_color("bar color", &bar_color)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add data bar",
        )
    }

    /// Add cell-based conditional formatting (greater than, less than, etc.)
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_cell(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        value: f64,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatCell::new()
            .set_rule(parse_cell_rule(
                &rule,
                finite_number("The value of a cell rule", value)?,
            )?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add cell conditional format",
        )
    }

    /// Add text-based conditional formatting
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_text(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        text: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatText::new()
            .set_rule(parse_text_rule(&rule, text)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add text conditional format",
        )
    }

    /// Add average/standard deviation conditional formatting
    #[napi]
    pub fn add_conditional_format_average(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatAverage::new()
            .set_rule(parse_average_rule(&rule)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add average conditional format",
        )
    }

    /// Add top/bottom N conditional formatting
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_top(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        value: f64,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatTop::new()
            .set_rule(parse_top_rule(&rule, value)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add top/bottom conditional format",
        )
    }

    /// Add duplicate/unique values conditional formatting
    #[napi]
    pub fn add_conditional_format_duplicate(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        invert: bool,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut conditional_format =
            ConditionalFormatDuplicate::new().set_format(&*format.to_format());
        if invert {
            conditional_format = conditional_format.invert();
        }
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add duplicate conditional format",
        )
    }

    /// Add blank/non-blank conditional formatting
    #[napi]
    pub fn add_conditional_format_blank(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        invert: bool,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut conditional_format = ConditionalFormatBlank::new().set_format(&*format.to_format());
        if invert {
            conditional_format = conditional_format.invert();
        }
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add blank conditional format",
        )
    }

    /// Add error/non-error conditional formatting
    #[napi]
    pub fn add_conditional_format_error(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        invert: bool,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut conditional_format = ConditionalFormatError::new().set_format(&*format.to_format());
        if invert {
            conditional_format = conditional_format.invert();
        }
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add error conditional format",
        )
    }

    /// Add date-based conditional formatting
    #[napi]
    pub fn add_conditional_format_date(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatDate::new()
            .set_rule(parse_date_rule(&rule)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add date conditional format",
        )
    }

    /// Add formula-based conditional formatting
    #[napi]
    pub fn add_conditional_format_formula(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        formula: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatFormula::new()
            .set_rule(&*formula)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add formula conditional format",
        )
    }

    /// Add icon set conditional formatting
    #[napi]
    pub fn add_conditional_format_icon_set(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        icon_type: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format =
            ConditionalFormatIconSet::new().set_icon_type(parse_icon_type(&icon_type)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add icon set conditional format",
        )
    }

    /// Set page margins (in inches); -1 keeps a margin as it is
    #[napi]
    pub fn set_margins(
        &self,
        left: f64,
        right: f64,
        top: f64,
        bottom: f64,
        header: f64,
        footer: f64,
    ) -> Result<()> {
        // `rust_xlsxwriter` keeps a margin for which it gets -1, and also for any other
        // negative number, which is a mistake.
        for (name, margin) in [
            ("left", left),
            ("right", right),
            ("top", top),
            ("bottom", bottom),
            ("header", header),
            ("footer", footer),
        ] {
            if margin != -1.0 {
                non_negative_number(&format!("The {name} margin"), margin)?;
            }
        }
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_margins(left, right, top, bottom, header, footer);
        Ok(())
    }

    /// Set page orientation to portrait
    #[napi]
    pub fn set_portrait(&self) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_portrait();
        Ok(())
    }

    /// Set page orientation to landscape
    #[napi]
    pub fn set_landscape(&self) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_landscape();
        Ok(())
    }

    /// Set paper size (1=Letter, 9=A4, etc.)
    #[napi]
    pub fn set_paper_size(&self, paper_size: f64) -> Result<()> {
        let paper_size = whole_number("The paper size", paper_size, 0.0, f64::from(u8::MAX))? as u8;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_paper_size(paper_size);
        Ok(())
    }

    /// Set header text
    #[napi]
    pub fn set_header(&self, header: String) -> Result<()> {
        self.with_worksheet(|ws| {
            self.state.header.borrow_mut().set_text(&header)?;
            ws.set_header(header);
            Ok(())
        })
    }

    /// Set an image in a section of the header: 'left', 'center' or 'right'.
    /// The header text needs a `&[Picture]` or `&G` in the section, so call
    /// `setHeader` first.
    #[napi]
    pub fn set_header_image(&self, image: &RuscImage, position: String) -> Result<()> {
        let section = Section::parse(&position)?;
        self.with_worksheet(|ws| {
            self.state
                .header
                .borrow_mut()
                .set_image(section, |position| {
                    ws.set_header_image(image.get_image(), position)
                })
        })
    }

    /// Set footer text
    #[napi]
    pub fn set_footer(&self, footer: String) -> Result<()> {
        self.with_worksheet(|ws| {
            self.state.footer.borrow_mut().set_text(&footer)?;
            ws.set_footer(footer);
            Ok(())
        })
    }

    /// Set an image in a section of the footer: 'left', 'center' or 'right'.
    /// The footer text needs a `&[Picture]` or `&G` in the section, so call
    /// `setFooter` first.
    #[napi]
    pub fn set_footer_image(&self, image: &RuscImage, position: String) -> Result<()> {
        let section = Section::parse(&position)?;
        self.with_worksheet(|ws| {
            self.state
                .footer
                .borrow_mut()
                .set_image(section, |position| {
                    ws.set_footer_image(image.get_image(), position)
                })
        })
    }

    /// Set print area
    #[napi]
    pub fn set_print_area(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_area(first_row, first_col, last_row, last_col)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set print area: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set print gridlines
    #[napi]
    pub fn set_print_gridlines(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_gridlines(enable);
        Ok(())
    }

    /// Show or hide the gridlines of the worksheet on screen
    #[napi]
    pub fn set_screen_gridlines(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_screen_gridlines(enable);
        Ok(())
    }

    /// Center content horizontally on the page when printing
    #[napi]
    pub fn set_print_center_horizontally(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_center_horizontally(enable);
        Ok(())
    }

    /// Center content vertically on the page when printing
    #[napi]
    pub fn set_print_center_vertically(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_center_vertically(enable);
        Ok(())
    }

    /// Fit worksheet to N pages wide by M pages tall when printing
    #[napi]
    pub fn set_print_fit_to_pages(&self, width: f64, height: f64) -> Result<()> {
        let max = f64::from(u16::MAX);
        let width = whole_number("The number of pages wide", width, 0.0, max)? as u16;
        let height = whole_number("The number of pages tall", height, 0.0, max)? as u16;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_fit_to_pages(width, height);
        Ok(())
    }

    /// Set print scale as a percentage (10-400)
    #[napi]
    pub fn set_print_scale(&self, scale: f64) -> Result<()> {
        let scale = whole_number("The print scale", scale, 10.0, 400.0)? as u16;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_scale(scale);
        Ok(())
    }

    /// Set the first page number for printing
    #[napi]
    pub fn set_print_first_page_number(&self, page_number: f64) -> Result<()> {
        let page_number = whole_number(
            "The first page number",
            page_number,
            0.0,
            f64::from(u16::MAX),
        )? as u16;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_first_page_number(page_number);
        Ok(())
    }

    /// Enable/disable black and white printing
    #[napi]
    pub fn set_print_black_and_white(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_black_and_white(enable);
        Ok(())
    }

    /// Enable/disable draft quality printing
    #[napi]
    pub fn set_print_draft(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_draft(enable);
        Ok(())
    }

    /// Enable/disable printing of row and column headings
    #[napi]
    pub fn set_print_headings(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_print_headings(enable);
        Ok(())
    }

    /// Repeat rows at the top of each printed page
    #[napi]
    pub fn set_repeat_rows(&self, first_row: f64, last_row: f64) -> Result<()> {
        let (first_row, last_row) = row_range(first_row, last_row)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_repeat_rows(first_row, last_row).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set repeat rows: {}", e),
            )
        })?;
        Ok(())
    }

    /// Repeat columns at the left of each printed page
    #[napi]
    pub fn set_repeat_columns(&self, first_col: f64, last_col: f64) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_repeat_columns(first_col, last_col).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set repeat columns: {}", e),
            )
        })?;
        Ok(())
    }

    /// Set the rows to start a new printed page at, in place of earlier ones
    #[napi]
    pub fn set_page_breaks(&self, rows: Vec<f64>) -> Result<()> {
        let breaks = page_breaks(&rows, 1_048_575)?;
        self.with_worksheet(|ws| ws.set_page_breaks(&breaks).or_js_error("set page breaks"))
    }

    /// Set the columns to start a new printed page at, in place of earlier ones
    #[napi]
    pub fn set_vertical_page_breaks(&self, cols: Vec<f64>) -> Result<()> {
        let breaks = page_breaks(&cols, 16_383)?;
        self.with_worksheet(|ws| {
            ws.set_vertical_page_breaks(&breaks)
                .or_js_error("set vertical page breaks")
        })
    }

    /// Set the order of printed pages: `true`, the default, is down then over and
    /// `false` is over then down
    #[napi]
    pub fn set_page_order(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_page_order(enable);
            Ok(())
        })
    }

    /// Scale header and footer with document
    #[napi]
    pub fn set_header_footer_scale_with_doc(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_header_footer_scale_with_doc(enable);
        Ok(())
    }

    /// Align header and footer with page margins
    #[napi]
    pub fn set_header_footer_align_with_page(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_header_footer_align_with_page(enable);
        Ok(())
    }

    /// Set the worksheet tab color; `default` removes it
    #[napi]
    pub fn set_tab_color(&self, color: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_tab_color(parse_color_or_default(&color)?);
        Ok(())
    }

    /// Hide or show the worksheet
    #[napi]
    pub fn set_hidden(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_hidden(enable);
        Ok(())
    }

    /// Hide the worksheet so that only VBA can show it again, or show it
    #[napi]
    pub fn set_very_hidden(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_very_hidden(enable);
            Ok(())
        })
    }

    /// Make this the worksheet that is shown when the workbook is opened
    #[napi]
    pub fn set_active(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_active(enable);
            Ok(())
        })
    }

    /// Select the worksheet tab, which groups it with the active worksheet
    #[napi]
    pub fn set_selected(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_selected(enable);
            Ok(())
        })
    }

    /// Make this the leftmost worksheet tab that is visible in the tab bar
    #[napi]
    pub fn set_first_tab(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_first_tab(enable);
            Ok(())
        })
    }

    /// Show the worksheet from right to left, with column A on the right
    #[napi]
    pub fn set_right_to_left(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_right_to_left(enable);
            Ok(())
        })
    }

    /// Show the worksheet in normal view, the default
    #[napi]
    pub fn set_view_normal(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_view_normal();
            Ok(())
        })
    }

    /// Show the worksheet in page layout view
    #[napi]
    pub fn set_view_page_layout(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_view_page_layout();
            Ok(())
        })
    }

    /// Show the worksheet in page break preview
    #[napi]
    pub fn set_view_page_break_preview(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_view_page_break_preview();
            Ok(())
        })
    }

    /// Set the worksheet zoom level (10-400)
    #[napi]
    pub fn set_zoom(&self, zoom: f64) -> Result<()> {
        let zoom = whole_number("Zoom", zoom, 10.0, 400.0)? as u16;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_zoom(zoom);
        Ok(())
    }

    /// Let Excel fit the chart of a chartsheet to the window
    #[napi]
    pub fn set_zoom_to_fit(&self, enable: bool) -> Result<()> {
        if !self.state.is_chartsheet {
            return Err(invalid_arg("Only a chartsheet can be zoomed to fit"));
        }
        self.with_worksheet(|ws| {
            ws.set_zoom_to_fit(enable);
            Ok(())
        })
    }

    /// Hide zero values in worksheet cells, the equivalent of turning off the
    /// Excel option "Show a zero in cells that have zero value"
    #[napi]
    pub fn set_hidden_zeroes(&self, enable: bool) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_hidden_zeroes(enable);
        Ok(())
    }

    /// Set the default cell selection when opening the worksheet
    #[napi]
    pub fn set_selection(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range_cells(first_row, first_col, last_row, last_col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_selection(first_row, first_col, last_row, last_col)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set selection: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set which cell appears in the top-left corner when opening the worksheet
    #[napi]
    pub fn set_top_left_cell(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.set_top_left_cell(row, col).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set top left cell: {}", e),
            )
        })?;
        Ok(())
    }

    /// Protect the worksheet from editing
    #[napi]
    pub fn protect(&self) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.protect();
        Ok(())
    }

    /// Protect the worksheet with a password
    #[napi]
    pub fn protect_with_password(&self, password: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.protect_with_password(&password);
        Ok(())
    }

    /// Protect the worksheet with granular protection options
    #[napi]
    pub fn protect_with_options(&self, options: &RuscProtectionOptions) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.protect_with_options(options.get_options());
        Ok(())
    }

    /// Protect the worksheet with a password and granular protection options
    #[napi]
    pub fn protect_with_password_and_options(
        &self,
        password: String,
        options: &RuscProtectionOptions,
    ) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.protect_with_password(&password);
        ws.protect_with_options(options.get_options());
        Ok(())
    }

    /// Let users edit a range of a protected worksheet, optionally only with a
    /// password. Without a name the range is named "Range1", "Range2", etc.
    #[napi]
    pub fn unprotect_range(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        name: Option<String>,
        password: Option<String>,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        // `rust_xlsxwriter` takes an empty name or password as none.
        let name = name.unwrap_or_default();
        let password = password.unwrap_or_default();
        self.with_worksheet(|ws| {
            ws.unprotect_range_with_options(
                first_row, first_col, last_row, last_col, &name, &password,
            )
            .or_js_error("unprotect range")
        })
    }

    /// Set the name that VBA macros use for the worksheet
    #[napi]
    pub fn set_vba_name(&self, name: String) -> Result<()> {
        self.with_worksheet(|ws| ws.set_vba_name(name).or_js_error("set VBA name"))
    }

    /// Write the `x14ac` row attributes of Excel 2010 and later
    #[napi]
    pub fn use_x14_extensions(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.use_x14_extensions(enable);
            Ok(())
        })
    }

    /// Insert a chart at the specified cell position
    #[napi]
    pub fn insert_chart(&self, row: f64, col: f64, chart: &RuscChart) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.place_chart("insert chart", chart, (row, col, 0, 0))
    }

    /// Insert a chart at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_chart_with_offset(
        &self,
        row: f64,
        col: f64,
        chart: &RuscChart,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        self.place_chart(
            "insert chart with offset",
            chart,
            (row, col, x_offset, y_offset),
        )
    }

    /// Insert an image at the specified cell position
    #[napi]
    pub fn insert_image(&self, row: f64, col: f64, image: &RuscImage) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_image(row, col, image.get_image()).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to insert image: {}", e),
            )
        })?;

        Ok(())
    }

    /// Insert an image at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_image_with_offset(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_image_with_offset(row, col, image.get_image(), x_offset, y_offset)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to insert image with offset: {}", e),
                )
            })?;

        Ok(())
    }

    /// Insert an image that fits to a cell
    #[napi]
    pub fn insert_image_fit_to_cell(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
        keep_aspect_ratio: bool,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_image_fit_to_cell(row, col, image.get_image(), keep_aspect_ratio)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to insert fitted image: {}", e),
                )
            })?;

        Ok(())
    }
    /// Insert an image scaled proportionally and centered within a cell.
    #[napi]
    pub fn insert_image_fit_to_cell_centered(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_image_fit_to_cell_centered(row, col, image.get_image())
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to insert centered fitted image: {}", e),
                )
            })?;

        Ok(())
    }

    /// Embed an image in a cell, scaled to the size of the cell
    #[napi]
    pub fn embed_image(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            match format {
                Some(format) => {
                    ws.embed_image_with_format(row, col, image.get_image(), &format.to_format())
                }
                None => ws.embed_image(row, col, image.get_image()),
            }
            .or_js_error("embed image")
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }

    /// Set an image as the background of the worksheet
    #[napi]
    pub fn insert_background_image(&self, image: &RuscImage) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.insert_background_image(image.get_image());
            Ok(())
        })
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
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.add_table(first_row, first_col, last_row, last_col, table.get_table())
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to add table: {}", e),
                )
            })?;
        self.note_table((first_row, first_col, last_row, last_col), table);
        Ok(())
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

    /// Add a sparkline to a single cell
    #[napi]
    pub fn add_sparkline(&self, row: f64, col: f64, sparkline: &RuscSparkline) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let sparkline = sparkline.for_worksheet(&ws.name());
        ws.add_sparkline(row, col, &sparkline).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to add sparkline: {}", e),
            )
        })?;

        Ok(())
    }

    /// Add a sparkline group to a range of cells
    #[napi]
    pub fn add_sparkline_group(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        sparkline: &RuscSparkline,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let sparkline = sparkline.for_worksheet(&ws.name());
        ws.add_sparkline_group(first_row, first_col, last_row, last_col, &sparkline)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to add sparkline group: {}", e),
                )
            })?;

        Ok(())
    }

    /// Insert a button at the specified cell position
    #[napi]
    pub fn insert_button(&self, row: f64, col: f64, button: &RuscButton) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_button(row, col, button.get_button())
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to insert button: {}", e),
                )
            })?;

        Ok(())
    }

    /// Insert a button at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_button_with_offset(
        &self,
        row: f64,
        col: f64,
        button: &RuscButton,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        ws.insert_button_with_offset(row, col, button.get_button(), x_offset, y_offset)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to insert button with offset: {}", e),
                )
            })?;

        Ok(())
    }

    /// Insert a shape (textbox) at the specified cell position
    #[napi]
    pub fn insert_shape(&self, row: f64, col: f64, shape: &RuscShape) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.place_shape("insert shape", shape, (row, col, 0, 0))
    }

    /// Insert a shape (textbox) at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_shape_with_offset(
        &self,
        row: f64,
        col: f64,
        shape: &RuscShape,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        self.place_shape(
            "insert shape with offset",
            shape,
            (row, col, x_offset, y_offset),
        )
    }
}

impl RuscWorksheet {
    fn place_chart(&self, action: &str, chart: &RuscChart, position: Position) -> Result<()> {
        let (row, col, x_offset, y_offset) = position;
        let chart = chart.checked()?;
        let mut objects = self.state.objects.borrow_mut();
        objects.check_new_chart(position)?;
        self.with_worksheet(|ws| {
            ws.insert_chart_with_offset(row, col, chart, x_offset, y_offset)
                .or_js_error(action)
        })?;
        objects.charts.insert(position);
        Ok(())
    }

    fn place_shape(&self, action: &str, shape: &RuscShape, position: Position) -> Result<()> {
        let (row, col, x_offset, y_offset) = position;
        let mut objects = self.state.objects.borrow_mut();
        if shape.has_url() {
            objects.check_new_linked_shape()?;
        }
        self.with_worksheet(|ws| {
            ws.insert_shape_with_offset(row, col, shape.get_shape(), x_offset, y_offset)
                .or_js_error(action)
        })?;
        if shape.has_url() {
            objects.linked_shapes.insert(position);
        } else {
            objects.linked_shapes.remove(&position);
        }
        Ok(())
    }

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

    /// Writes a rich string, with the cell format when one is given.
    fn write_rich_text(
        &self,
        row: u32,
        col: u16,
        rich_text: &Either<&RuscRichText, Vec<(String, Option<&RuscFormat>)>>,
        cell_format: Option<&RuscFormat>,
    ) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;

        let default_format = self.workbook.default_format();
        let segments = rich_string_segments(rich_text, &default_format);
        let cell_format = cell_format.map(RuscFormat::to_format);

        if segments.is_empty() {
            if let Some(format) = &cell_format {
                ws.write_blank(row, col, format).map_err(|e| {
                    Error::new(
                        Status::GenericFailure,
                        format!("Failed to write blank cell: {}", e),
                    )
                })?;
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
        .map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to write rich string: {}", e),
            )
        })?;
        self.note_no_formula(row, col);
        Ok(())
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

    /// Runs `f` on this worksheet while holding the workbook lock.
    fn with_worksheet<T>(
        &self,
        f: impl FnOnce(&mut rust_xlsxwriter::Worksheet) -> Result<T>,
    ) -> Result<T> {
        let mut wb = self.workbook.lock()?;
        let ws = wb.worksheet_from_index(self.index).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to get worksheet: {}", e),
            )
        })?;
        f(ws)
    }

    /// Adds a conditional format class instance. `rust_xlsxwriter` checks that
    /// it is complete, which makes an incomplete one an invalid argument.
    fn add_complete_conditional_format<T>(
        &self,
        range: (u32, u16, u32, u16),
        conditional_format: &T,
    ) -> Result<()>
    where
        T: ConditionalFormat + Send + Sync,
    {
        conditional_format
            .validate()
            .map_err(|e| Error::new(Status::InvalidArg, format!("{e}")))?;
        self.apply_conditional_format(range, conditional_format, "add conditional format")
    }

    /// Adds a conditional format to the range (first row, first col, last row,
    /// last col). `action` names the call in errors.
    fn apply_conditional_format<T>(
        &self,
        (first_row, first_col, last_row, last_col): (u32, u16, u32, u16),
        conditional_format: &T,
        action: &str,
    ) -> Result<()>
    where
        T: ConditionalFormat + Send + Sync,
    {
        self.with_worksheet(|ws| {
            ws.add_conditional_format(first_row, first_col, last_row, last_col, conditional_format)
                .or_js_error(action)
        })
    }
}
