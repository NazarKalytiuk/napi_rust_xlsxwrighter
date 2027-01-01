//! Functions for cell references, names and widths. `rust_xlsxwriter` takes any
//! number and text in most of them, so the arguments are checked here.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::utility;

use crate::utils::{MAX_COLS, MAX_ROWS, invalid_arg, object_height, object_width, whole_number};

pub(crate) fn row_index(name: &str, row: f64) -> Result<u32> {
    whole_number(name, row, 0.0, f64::from(MAX_ROWS - 1)).map(|row| row as u32)
}

pub(crate) fn col_index(name: &str, col: f64) -> Result<u16> {
    whole_number(name, col, 0.0, f64::from(MAX_COLS - 1)).map(|col| col as u16)
}

/// Checks the row and column of a cell.
pub(crate) fn cell(row: f64, col: f64) -> Result<(u32, u16)> {
    Ok((row_index("The row", row)?, col_index("The column", col)?))
}

/// Checks the first and last row of a range of rows.
pub(crate) fn row_range(first_row: f64, last_row: f64) -> Result<(u32, u32)> {
    let (first_row, _, last_row, _) = range(first_row, 0.0, last_row, 0.0)?;
    Ok((first_row, last_row))
}

/// Checks the first and last column of a range of columns.
pub(crate) fn col_range(first_col: f64, last_col: f64) -> Result<(u16, u16)> {
    let (_, first_col, _, last_col) = range(0.0, first_col, 0.0, last_col)?;
    Ok((first_col, last_col))
}

/// Checks the distance in pixels of an object from the left and top of its cell.
pub(crate) fn offsets(x_offset: f64, y_offset: f64) -> Result<(u32, u32)> {
    Ok((
        object_width("The x offset", x_offset, 0.0)?,
        object_height("The y offset", y_offset, 0.0)?,
    ))
}

/// Checks a range (first row, first column, last row, last column).
pub(crate) fn range(
    first_row: f64,
    first_col: f64,
    last_row: f64,
    last_col: f64,
) -> Result<(u32, u16, u32, u16)> {
    let range = range_cells(first_row, first_col, last_row, last_col)?;
    if range.0 > range.2 || range.1 > range.3 {
        return Err(invalid_arg(
            "The first row and column of a range must not be after the last ones",
        ));
    }
    Ok(range)
}

/// Checks the first and last cell of a range, which can be in any order.
pub(crate) fn range_cells(
    first_row: f64,
    first_col: f64,
    last_row: f64,
    last_col: f64,
) -> Result<(u32, u16, u32, u16)> {
    Ok((
        row_index("The first row", first_row)?,
        col_index("The first column", first_col)?,
        row_index("The last row", last_row)?,
        col_index("The last column", last_col)?,
    ))
}

/// Checks a worksheet name that may already be quoted, like `'Sales 2026'`,
/// with the quotes inside doubled. `quote_sheet_name()` leaves such a name as it
/// is, and takes any name that starts with a quote for one.
fn check_quotable_name(name: &str) -> Result<()> {
    let quoted = name
        .strip_prefix('\'')
        .and_then(|name| name.strip_suffix('\''));
    match quoted {
        Some(inner) if !inner.replace("''", "").contains('\'') => {
            check_sheet_name(inner.replace("''", "'"))
        }
        _ => check_sheet_name(name.to_string()),
    }
}

/// Get the A1 reference of a cell.
///
/// @param row - Row number (0-indexed)
/// @param col - Column number (0-indexed)
/// @throws If the row or column isn't a whole number within Excel's limits
/// @example
/// rowColToCell(0, 0); // 'A1'
/// worksheet.writeFormula(3, 1, `=SUM(${rowColToCell(0, 1)}:${rowColToCell(2, 1)})`);
#[napi]
pub fn row_col_to_cell(row: f64, col: f64) -> Result<String> {
    Ok(utility::row_col_to_cell(
        row_index("The row", row)?,
        col_index("The column", col)?,
    ))
}

/// Get the absolute A1 reference of a cell.
///
/// @param row - Row number (0-indexed)
/// @param col - Column number (0-indexed)
/// @throws If the row or column isn't a whole number within Excel's limits
/// @example
/// rowColToCellAbsolute(0, 0); // '$A$1'
#[napi]
pub fn row_col_to_cell_absolute(row: f64, col: f64) -> Result<String> {
    Ok(utility::row_col_to_cell_absolute(
        row_index("The row", row)?,
        col_index("The column", col)?,
    ))
}

/// Get the A1 reference of a range; a range of one cell is a cell reference.
///
/// @param firstRow - First row of range (0-indexed)
/// @param firstCol - First column of range (0-indexed)
/// @param lastRow - Last row of range (0-indexed)
/// @param lastCol - Last column of range (0-indexed)
/// @throws If a row or column isn't a whole number within Excel's limits, or the first
///   one is after the last one
/// @example
/// cellRange(0, 0, 9, 1); // 'A1:B10'
/// cellRange(0, 0, 0, 0); // 'A1'
#[napi]
pub fn cell_range(first_row: f64, first_col: f64, last_row: f64, last_col: f64) -> Result<String> {
    let (first_row, first_col, last_row, last_col) =
        range(first_row, first_col, last_row, last_col)?;
    Ok(utility::cell_range(
        first_row, first_col, last_row, last_col,
    ))
}

/// Get the absolute A1 reference of a range; a range of one cell is a cell reference.
///
/// @param firstRow - First row of range (0-indexed)
/// @param firstCol - First column of range (0-indexed)
/// @param lastRow - Last row of range (0-indexed)
/// @param lastCol - Last column of range (0-indexed)
/// @throws If a row or column isn't a whole number within Excel's limits, or the first
///   one is after the last one
/// @example
/// cellRangeAbsolute(0, 0, 9, 1); // '$A$1:$B$10'
#[napi]
pub fn cell_range_absolute(
    first_row: f64,
    first_col: f64,
    last_row: f64,
    last_col: f64,
) -> Result<String> {
    let (first_row, first_col, last_row, last_col) =
        range(first_row, first_col, last_row, last_col)?;
    Ok(utility::cell_range_absolute(
        first_row, first_col, last_row, last_col,
    ))
}

/// Get the reference of a range in a worksheet, for a formula in another one. The
/// name is quoted if it needs to be.
///
/// @param sheetName - Worksheet name, quoted or not
/// @param firstRow - First row of range (0-indexed)
/// @param firstCol - First column of range (0-indexed)
/// @param lastRow - Last row of range (0-indexed)
/// @param lastCol - Last column of range (0-indexed)
/// @throws If the name isn't a valid worksheet name, a row or column isn't a whole number
///   within Excel's limits, or the first one is after the last one
/// @example
/// worksheetRange('Sheet1', 0, 0, 9, 1); // 'Sheet1!A1:B10'
/// worksheetRange('Sales 2026', 0, 0, 0, 0); // "'Sales 2026'!A1"
#[napi]
pub fn worksheet_range(
    sheet_name: String,
    first_row: f64,
    first_col: f64,
    last_row: f64,
    last_col: f64,
) -> Result<String> {
    check_quotable_name(&sheet_name)?;
    let (first_row, first_col, last_row, last_col) =
        range(first_row, first_col, last_row, last_col)?;
    Ok(utility::worksheet_range(
        &sheet_name,
        first_row,
        first_col,
        last_row,
        last_col,
    ))
}

/// Get the absolute reference of a range in a worksheet, as chart series, defined names
/// and data validation lists use it. The name is quoted if it needs to be.
///
/// @param sheetName - Worksheet name, quoted or not
/// @param firstRow - First row of range (0-indexed)
/// @param firstCol - First column of range (0-indexed)
/// @param lastRow - Last row of range (0-indexed)
/// @param lastCol - Last column of range (0-indexed)
/// @throws If the name isn't a valid worksheet name, a row or column isn't a whole number
///   within Excel's limits, or the first one is after the last one
/// @example
/// chart.addSeries({ values: worksheetRangeAbsolute('Sales 2026', 1, 1, 12, 1) });
#[napi]
pub fn worksheet_range_absolute(
    sheet_name: String,
    first_row: f64,
    first_col: f64,
    last_row: f64,
    last_col: f64,
) -> Result<String> {
    check_quotable_name(&sheet_name)?;
    let (first_row, first_col, last_row, last_col) =
        range(first_row, first_col, last_row, last_col)?;
    Ok(utility::worksheet_range_absolute(
        &sheet_name,
        first_row,
        first_col,
        last_row,
        last_col,
    ))
}

/// Get the name of a column.
///
/// @param col - Column number (0-indexed)
/// @throws If the column isn't a whole number within Excel's limits
/// @example
/// columnNumberToName(0); // 'A'
/// columnNumberToName(16383); // 'XFD'
#[napi]
pub fn column_number_to_name(col: f64) -> Result<String> {
    Ok(utility::column_number_to_name(col_index(
        "The column",
        col,
    )?))
}

/// Get the number of a column.
///
/// @param column - Column name from `'A'` to `'XFD'`, in upper or lower case
/// @returns Column number (0-indexed)
/// @throws If there is no column with the name
/// @example
/// columnNameToNumber('A'); // 0
/// columnNameToNumber('xfd'); // 16383
#[napi]
pub fn column_name_to_number(column: String) -> Result<u32> {
    // Longer names could exceed the integer type of the upstream function.
    let is_name =
        (1..=3).contains(&column.len()) && column.bytes().all(|byte| byte.is_ascii_alphabetic());
    is_name
        .then(|| utility::column_name_to_number(&column.to_ascii_uppercase()))
        .filter(|number| *number < MAX_COLS)
        .map(u32::from)
        .ok_or_else(|| {
            invalid_arg(format!(
                "Invalid column name: {column}. Use a name from A to XFD"
            ))
        })
}

/// Quote a worksheet name for a formula if it needs to be, for example because it has a
/// space or looks like a cell reference. A name that is already quoted stays the same.
///
/// @param sheetName - Worksheet name
/// @throws If the name isn't a valid worksheet name
/// @example
/// quoteSheetName('Sheet1'); // 'Sheet1'
/// quoteSheetName("Bob's data"); // "'Bob''s data'"
#[napi]
pub fn quote_sheet_name(sheet_name: String) -> Result<String> {
    check_quotable_name(&sheet_name)?;
    Ok(utility::quote_sheet_name(&sheet_name))
}

/// Check that Excel accepts a worksheet name: 1 to 31 characters, without
/// `[ ] : * ? / \` and not starting or ending with an apostrophe. Returns nothing for a
/// valid name and throws an error with the reason for an invalid one. A workbook can't have
/// two worksheets with the same name, which isn't checked here.
///
/// @param name - Worksheet name
/// @throws If the name is invalid
/// @example
/// checkSheetName('Sales 2026');
/// checkSheetName('Sales 01/2026'); // Throws: the name has a slash
#[napi]
pub fn check_sheet_name(name: String) -> Result<()> {
    utility::check_sheet_name(&name).map_err(|e| invalid_arg(e.to_string()))
}

/// Check that Excel accepts a name for a defined name or a table: up to 255 characters,
/// without spaces and most punctuation, not starting with a digit and not looking like a cell
/// reference. Returns nothing for a valid name and throws an error with the reason for an
/// invalid one.
///
/// @param name - Defined name or table name, without a worksheet name
/// @throws If the name is invalid
/// @example
/// checkName('Exchange_Rate');
/// checkName('Q1'); // Throws: a cell reference
#[napi]
pub fn check_name(name: String) -> Result<()> {
    utility::check_name(&name).map_err(|e| invalid_arg(e.to_string()))
}

/// Get the width that fits a text in a cell, for `worksheet.setColumnAutofitWidth()`. It is
/// an estimate for the default font, Calibri 11.
///
/// @param text - Text of the cell
/// @returns Width in pixels, up to Excel's limit of 1790 plus the padding of a cell
/// @example
/// const cities = ['Addis Ababa', 'Buenos Aires', 'Cairo'];
/// worksheet.writeColumn(0, 0, cities);
/// worksheet.setColumnAutofitWidth(0, Math.max(...cities.map(cellAutofitWidth)));
#[napi]
pub fn cell_autofit_width(text: String) -> u32 {
    utility::cell_autofit_width(&text)
}
