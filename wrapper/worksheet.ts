// Worksheets.

import type { Button } from './button.ts';
import type { Chart } from './chart.ts';
import type {
  ConditionalFormat,
  ConditionalFormatAverageRule,
  ConditionalFormatCellRule,
  ConditionalFormatDateRule,
  ConditionalFormatIconType,
  ConditionalFormatTextRule,
  ConditionalFormatTopRule,
} from './conditional-format.ts';
import type { DataValidation } from './data-validation.ts';
import type { FilterCondition } from './filter.ts';
import type { Format } from './format.ts';
import { type Formula, formulaData } from './formula.ts';
import type { Image } from './image.ts';
import type { Note } from './note.ts';
import type { PivotTable } from './pivot-table.ts';
import type { UnprotectRangeOptions } from './protection.ts';
import type { RichText } from './rich-text.ts';
import type { Shape } from './shape.ts';
import { Sheet } from './sheet.ts';
import type { Sparkline } from './sparkline.ts';
import type { Table } from './table.ts';
import type { DatetimeValue, RgbColor } from './types.ts';
import { type Url, urlData } from './url.ts';

/**
 * A value that {@link Worksheet.write}, {@link Worksheet.writeRow} and
 * {@link Worksheet.writeRows} write to a cell. A `Date` is written as its UTC
 * date and time; `null` and `undefined` are no value.
 */
export type CellValue = string | number | boolean | Date | null | undefined;

/**
 * An Excel warning (the green triangle in a cell's corner) that
 * {@link Worksheet.ignoreError} turns off:
 * - `numberStoredAsText`: a number stored as text
 * - `formulaError`: a formula that evaluates to an error, such as `#DIV/0!`
 * - `formulaDiffers`: a formula that differs from the formulas around it
 * - `formulaRefersToEmptyCells`: a formula that refers to empty cells
 * - `formulaOmitsCells`: a formula that omits cells next to its range
 * - `dataValidationError`: a value that breaks the cell's data validation
 * - `unlockedCellsWithFormula`: an unlocked cell that contains a formula
 * - `inconsistentColumnFormula`: a table cell whose formula differs from its
 *   column's formula
 * - `twoDigitTextYear`: a date stored as text with a two-digit year
 */
export type IgnoreErrorType =
  | 'numberStoredAsText'
  | 'formulaError'
  | 'formulaDiffers'
  | 'formulaRefersToEmptyCells'
  | 'formulaOmitsCells'
  | 'dataValidationError'
  | 'unlockedCellsWithFormula'
  | 'inconsistentColumnFormula'
  | 'twoDigitTextYear';

/**
 * Worksheet class for Excel sheet manipulation
 * All methods except `name()` return `this` for method chaining
 *
 * @example
 * const worksheet = workbook
 *   .addWorksheet('Data')
 *   .write(0, 0, 'Name')
 *   .write(0, 1, 'Age')
 *   .setColumnWidth(0, 20);
 */
export class Worksheet extends Sheet {
  /**
   * Write a value to a cell (auto-detects type)
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Value to write (string, number, boolean or Date); `null` or
   *   `undefined` writes nothing, or a blank cell when a format is given. A Date
   *   is written as its UTC date and time and, unless the format has a number
   *   format of its own, shown with Excel's built-in date or date-time format.
   * @param format - Optional format to apply
   * @throws If the value is of another type, such as an object, or an invalid
   *   Date or one outside Excel's 1900-9999 range
   * @example
   * worksheet.write(0, 0, new Date('2024-01-15')); // shown as a date, e.g. 1/15/2024
   */
  write(row: number, col: number, value: CellValue, format?: Format): this {
    if (format) {
      this._native.write(row, col, value, format._native);
      return this;
    }

    switch (typeof value) {
      case 'string':
        this._native.writeString(row, col, value);
        break;
      case 'number':
        this._native.writeNumber(row, col, value);
        break;
      case 'boolean':
        this._native.writeBoolean(row, col, value);
        break;
      default:
        this._native.write(row, col, value);
    }
    return this;
  }

  /**
   * Write an array of values as a row starting at the given column.
   * Batches all writes into a single native call — much faster than calling write() in a loop.
   * Each value is written as {@link Worksheet.write} writes it: `null`, `undefined` and
   * array holes leave the cell empty, or write a blank cell when a format is given.
   *
   * @param row - Row number (0-indexed)
   * @param startCol - Starting column number (0-indexed)
   * @param values - Array of values to write
   * @param format - Optional format to apply to all cells in the row
   * @throws If a value is of another type, such as an object, or an invalid
   *   Date; the values before it are already written
   * @example
   * worksheet.writeRow(0, 0, ['Name', 'Age', 'Active'], headerFormat);
   * worksheet.writeRow(1, 0, ['Alice', 30, true]);
   */
  writeRow(row: number, startCol: number, values: CellValue[], format?: Format): this {
    this._native.writeRow(row, startCol, values, format ? format._native : undefined);
    return this;
  }

  /**
   * Write a 2D array of values starting at the given position.
   * Batches all writes — much faster than nested write() loops.
   * Each value is written as {@link Worksheet.write} writes it: `null`, `undefined` and
   * array holes leave the cell empty, or write a blank cell when a format is given.
   *
   * @param startRow - Starting row number (0-indexed)
   * @param startCol - Starting column number (0-indexed)
   * @param rows - 2D array of values to write
   * @param format - Optional format to apply to all cells
   * @throws If a row is not an array or a value is of another type, such as an
   *   object, or an invalid Date; the values before it are already written
   * @example
   * worksheet.writeRows(0, 0, [
   *   ['Name', 'Age', 'Active'],
   *   ['Alice', 30, true],
   *   ['Bob', 25, false],
   * ]);
   */
  writeRows(startRow: number, startCol: number, rows: CellValue[][], format?: Format): this {
    this._native.writeRows(startRow, startCol, rows, format ? format._native : undefined);
    return this;
  }

  /**
   * Write an array of values as a column starting at the given row, in a single
   * native call. Each value is written as {@link Worksheet.write} writes it: `null`,
   * `undefined` and array holes leave the cell empty, or write a blank cell when a
   * format is given.
   *
   * In constant and low memory mode, values for rows above the last written one are
   * dropped, as with every other writer. A second column beside the first one is
   * therefore lost except for its end: write such columns together with
   * {@link Worksheet.writeColumnMatrix}.
   *
   * @param startRow - Starting row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param values - Array of values to write
   * @param format - Optional format to apply to all cells in the column
   * @throws If a value is of another type, such as an object, or an invalid
   *   Date; the values before it are already written
   * @example
   * worksheet.writeColumn(0, 0, ['Name', 'Alice', 'Bob']);
   */
  writeColumn(startRow: number, col: number, values: CellValue[], format?: Format): this {
    this._native.writeColumn(startRow, col, values, format ? format._native : undefined);
    return this;
  }

  /**
   * Write a 2D array of values, an array per column, starting at the given position.
   * Columns can have different lengths. Each value is written as
   * {@link Worksheet.write} writes it: `null`, `undefined` and array holes leave the
   * cell empty, or write a blank cell when a format is given.
   *
   * The cells are written row by row, so this also works in constant and low memory
   * mode, as long as no row below `startRow` is written yet.
   *
   * @param startRow - Starting row number (0-indexed)
   * @param startCol - Starting column number (0-indexed)
   * @param columns - Array of columns, each an array of values to write
   * @param format - Optional format to apply to all cells
   * @throws If a column is not an array, before anything is written, or if a value
   *   is of another type, such as an object, or an invalid Date; the values in the
   *   rows above it are already written
   * @example
   * worksheet.writeColumnMatrix(0, 0, [
   *   ['Name', 'Alice', 'Bob'],
   *   ['Age', 30, 25],
   * ]);
   */
  writeColumnMatrix(
    startRow: number,
    startCol: number,
    columns: CellValue[][],
    format?: Format,
  ): this {
    this._native.writeColumnMatrix(
      startRow,
      startCol,
      columns,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a string to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - String value to write
   */
  writeString(row: number, col: number, value: string): this {
    this._native.writeString(row, col, value);
    return this;
  }

  /**
   * Write a number to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Number value to write
   */
  writeNumber(row: number, col: number, value: number): this {
    this._native.writeNumber(row, col, value);
    return this;
  }

  /**
   * Write a boolean to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Boolean value to write
   */
  writeBoolean(row: number, col: number, value: boolean): this {
    this._native.writeBoolean(row, col, value);
    return this;
  }

  /**
   * Write a blank cell with formatting
   * Useful for creating styled empty cells or clearing cells while keeping formatting
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param format - Format to apply to the blank cell
   * @example
   * const grayFormat = new Format().setBackgroundColor('gray');
   * worksheet.writeBlank(0, 0, grayFormat); // Gray empty cell
   */
  writeBlank(row: number, col: number, format: Format): this {
    this._native.writeBlank(row, col, format._native);
    return this;
  }

  /**
   * Write a datetime from a Unix timestamp (seconds since 1970-01-01 UTC)
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param timestamp - Unix timestamp in seconds, which can have a fraction
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * const dateFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm');
   * worksheet.writeDatetimeFromTimestamp(0, 0, 1706184600, dateFormat);
   */
  writeDatetimeFromTimestamp(row: number, col: number, timestamp: number, format?: Format): this {
    this._native.writeDatetimeFromTimestamp(
      row,
      col,
      timestamp,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime from year, month, day components
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param year - Year (1900-9999)
   * @param month - Month (1-12)
   * @param day - Day (1-31)
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date format
   * @example
   * const dateFormat = new Format().setNumFormat('yyyy-mm-dd');
   * worksheet.writeDatetimeFromYmd(0, 0, 2023, 1, 25, dateFormat);
   */
  writeDatetimeFromYmd(
    row: number,
    col: number,
    year: number,
    month: number,
    day: number,
    format?: Format,
  ): this {
    this._native.writeDatetimeFromYmd(
      row,
      col,
      year,
      month,
      day,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime from year, month, day, hour, minute, second components
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param year - Year (1900-9999)
   * @param month - Month (1-12)
   * @param day - Day (1-31)
   * @param hour - Hour (0-23)
   * @param min - Minute (0-59)
   * @param sec - Second (0-59.999...)
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * const datetimeFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm:ss');
   * worksheet.writeDatetimeFromYmdHms(0, 0, 2023, 1, 25, 12, 30, 45.5, datetimeFormat);
   */
  writeDatetimeFromYmdHms(
    row: number,
    col: number,
    year: number,
    month: number,
    day: number,
    hour: number,
    min: number,
    sec: number,
    format?: Format,
  ): this {
    this._native.writeDatetimeFromYmdHms(
      row,
      col,
      year,
      month,
      day,
      hour,
      min,
      sec,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime from an ISO 8601 string
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param datetimeStr - ISO 8601 date/time string (e.g., "2023-01-25T12:30:00" or "2023-01-25")
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * const datetimeFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm');
   * worksheet.writeDatetimeFromString(0, 0, '2023-01-25T12:30:00', datetimeFormat);
   */
  writeDatetimeFromString(row: number, col: number, datetimeStr: string, format?: Format): this {
    this._native.writeDatetimeFromString(
      row,
      col,
      datetimeStr,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime (convenience method that auto-detects input type)
   * Accepts: Date object (written as its UTC date and time), Unix timestamp in seconds
   * (number), ISO string, or object with date components
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param datetime - Date/time value in various formats
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * // Using JavaScript Date
   * const dateFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm');
   * worksheet.writeDatetime(0, 0, new Date(), dateFormat);
   *
   * @example
   * // Using timestamp
   * worksheet.writeDatetime(1, 0, 1706184600, dateFormat);
   *
   * @example
   * // Using ISO string
   * worksheet.writeDatetime(2, 0, '2023-01-25T12:30:00', dateFormat);
   *
   * @example
   * // Using object
   * worksheet.writeDatetime(3, 0, { year: 2023, month: 1, day: 25, hour: 12, min: 30 }, dateFormat);
   */
  writeDatetime(row: number, col: number, datetime: DatetimeValue, format?: Format): this {
    // Convenience method that handles multiple input types
    if (datetime instanceof Date) {
      // A Date is a cell value of its own, written with its milliseconds
      this._native.write(row, col, datetime, format ? format._native : undefined);
      return this;
    } else if (typeof datetime === 'number') {
      // Unix timestamp
      return this.writeDatetimeFromTimestamp(row, col, datetime, format);
    } else if (typeof datetime === 'string') {
      // ISO string
      return this.writeDatetimeFromString(row, col, datetime, format);
    } else if (typeof datetime === 'object' && datetime !== null) {
      // Object with year, month, day, etc.
      if (datetime.hour !== undefined || datetime.min !== undefined || datetime.sec !== undefined) {
        return this.writeDatetimeFromYmdHms(
          row,
          col,
          datetime.year,
          datetime.month,
          datetime.day,
          datetime.hour ?? 0,
          datetime.min ?? 0,
          datetime.sec ?? 0,
          format,
        );
      } else {
        return this.writeDatetimeFromYmd(
          row,
          col,
          datetime.year,
          datetime.month,
          datetime.day,
          format,
        );
      }
    } else {
      throw new Error(
        'Invalid datetime input: must be Date, number (timestamp), string (ISO), or object',
      );
    }
  }

  /**
   * Write a value with formatting to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Value to write (string, number, boolean or Date); `null` or
   *   `undefined` writes a blank cell with the format
   * @param format - Format to apply; a Date shown with Excel's built-in date
   *   format unless the format has a number format of its own
   * @throws If the value is of another type, such as an object, or an invalid Date
   */
  writeWithFormat(row: number, col: number, value: CellValue, format: Format): this {
    this._native.writeWithFormat(row, col, value, format._native);
    return this;
  }

  /**
   * Set the width of a column
   * @param col - Column number (0-indexed)
   * @param width - Width in Excel units (approximately character width), from 0 to 255
   */
  setColumnWidth(col: number, width: number): this {
    this._native.setColumnWidth(col, width);
    return this;
  }

  /**
   * Set the height of a row
   * @param row - Row number (0-indexed)
   * @param height - Height in points, from 0, which hides the row, to 15728640. Excel itself shows
   *   up to 409.5 points.
   */
  setRowHeight(row: number, height: number): this {
    this._native.setRowHeight(row, height);
    return this;
  }

  /**
   * Set the default height for all worksheet rows without per-row metadata
   * @param height - Height in points, from 0.375 to 15728640
   */
  setDefaultRowHeight(height: number): this {
    this._native.setDefaultRowHeight(height);
    return this;
  }

  /**
   * Set the width of a column in pixels
   * @param col - Column number (0-indexed)
   * @param width - Width in whole pixels, from 0 to 1790, or the 255 characters of another default font
   */
  setColumnWidthPixels(col: number, width: number): this {
    this._native.setColumnWidthPixels(col, width);
    return this;
  }

  /**
   * Set the width of a range of columns
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   * @param width - Width in Excel units (approximately character width), from 0 to 255
   */
  setColumnRangeWidth(firstCol: number, lastCol: number, width: number): this {
    this._native.setColumnRangeWidth(firstCol, lastCol, width);
    return this;
  }

  /**
   * Set the width of a range of columns in pixels
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   * @param width - Width in whole pixels, from 0 to 1790, or the 255 characters of another default font
   */
  setColumnRangeWidthPixels(firstCol: number, lastCol: number, width: number): this {
    this._native.setColumnRangeWidthPixels(firstCol, lastCol, width);
    return this;
  }

  /**
   * Set the width of a column in pixels in auto-fit mode. As with a column that
   * Excel auto-fitted, Excel widens it when the user enters a number with more
   * digits; a width from {@link Worksheet.setColumnWidthPixels} stays fixed.
   * @param col - Column number (0-indexed)
   * @param width - Width in whole pixels, from 0 to 1797, or the 255 characters of another default font
   */
  setColumnAutofitWidth(col: number, width: number): this {
    this._native.setColumnAutofitWidth(col, width);
    return this;
  }

  /**
   * Set the default format of a column, used by its cells that have no format
   * of their own
   * @param col - Column number (0-indexed)
   * @param format - Format for the column
   * @example
   * worksheet.setColumnFormat(2, new Format().setNumFormat('0.00%'));
   */
  setColumnFormat(col: number, format: Format): this {
    this._native.setColumnFormat(col, format._native);
    return this;
  }

  /**
   * Set the default format of a range of columns
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   * @param format - Format for the columns
   */
  setColumnRangeFormat(firstCol: number, lastCol: number, format: Format): this {
    this._native.setColumnRangeFormat(firstCol, lastCol, format._native);
    return this;
  }

  /**
   * Hide a column
   * @param col - Column number (0-indexed)
   */
  setColumnHidden(col: number): this {
    this._native.setColumnHidden(col);
    return this;
  }

  /**
   * Hide a range of columns
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   */
  setColumnRangeHidden(firstCol: number, lastCol: number): this {
    this._native.setColumnRangeHidden(firstCol, lastCol);
    return this;
  }

  /**
   * Set the height of a row in pixels
   * @param row - Row number (0-indexed)
   * @param height - Height in whole pixels, from 0, which hides the row, to 20971520. Excel itself
   *   shows up to 546 pixels.
   */
  setRowHeightPixels(row: number, height: number): this {
    this._native.setRowHeightPixels(row, height);
    return this;
  }

  /**
   * Set the default height of all worksheet rows in pixels
   * @param height - Height in whole pixels, from 1 to 20971520
   */
  setDefaultRowHeightPixels(height: number): this {
    this._native.setDefaultRowHeightPixels(height);
    return this;
  }

  /**
   * Set the default format of a row, used by its cells that have no format of
   * their own
   * @param row - Row number (0-indexed)
   * @param format - Format for the row
   * @example
   * worksheet.setRowFormat(0, new Format().setBold());
   */
  setRowFormat(row: number, format: Format): this {
    this._native.setRowFormat(row, format._native);
    return this;
  }

  /**
   * Hide a row
   * @param row - Row number (0-indexed)
   */
  setRowHidden(row: number): this {
    this._native.setRowHidden(row);
    return this;
  }

  /**
   * Unhide a row hidden with {@link Worksheet.setRowHidden}
   * @param row - Row number (0-indexed)
   */
  setRowUnhidden(row: number): this {
    this._native.setRowUnhidden(row);
    return this;
  }

  /**
   * Hide every row that has no data, format or row settings. It uses a single
   * worksheet setting, so it is much smaller and quicker than hiding each row.
   * @param enable - True to hide the unused rows
   */
  hideUnusedRows(enable: boolean): this {
    this._native.hideUnusedRows(enable);
    return this;
  }

  /**
   * Group a range of rows into an outline level. A range inside an existing
   * group adds a nested level; groups nest up to 7 deep.
   *
   * On a constant or low memory worksheet, group rows before writing them:
   * finished rows are already in the temporary file.
   * @param firstRow - First row (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @example
   * worksheet.groupRows(1, 10);
   * worksheet.groupRows(2, 5); // nested level
   */
  groupRows(firstRow: number, lastRow: number): this {
    this._native.groupRows(firstRow, lastRow);
    return this;
  }

  /**
   * Group a range of rows into a collapsed outline level, with the rows hidden.
   * On a constant or low memory worksheet, group rows before writing them.
   * @param firstRow - First row (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   */
  groupRowsCollapsed(firstRow: number, lastRow: number): this {
    this._native.groupRowsCollapsed(firstRow, lastRow);
    return this;
  }

  /**
   * Group a range of columns into an outline level. A range inside an existing
   * group adds a nested level; groups nest up to 7 deep.
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   */
  groupColumns(firstCol: number, lastCol: number): this {
    this._native.groupColumns(firstCol, lastCol);
    return this;
  }

  /**
   * Group a range of columns into a collapsed outline level, with the columns
   * hidden
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   */
  groupColumnsCollapsed(firstCol: number, lastCol: number): this {
    this._native.groupColumnsCollapsed(firstCol, lastCol);
    return this;
  }

  /**
   * Show the row outline expand/collapse symbols above each group instead of
   * below it
   * @param enable - True to show the symbols above
   */
  groupSymbolsAbove(enable: boolean): this {
    this._native.groupSymbolsAbove(enable);
    return this;
  }

  /**
   * Show the column outline expand/collapse symbols to the left of each group
   * instead of to the right
   * @param enable - True to show the symbols to the left
   */
  groupSymbolsToLeft(enable: boolean): this {
    this._native.groupSymbolsToLeft(enable);
    return this;
  }

  /**
   * Set the format of a cell without changing its data; an empty cell becomes a
   * formatted blank cell. In constant memory mode only cells of the row being
   * written can be formatted: rows already written are left unchanged.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param format - Format for the cell
   */
  setCellFormat(row: number, col: number, format: Format): this {
    this._native.setCellFormat(row, col, format._native);
    return this;
  }

  /**
   * Set the format of every cell in a range without changing their data. In
   * constant memory mode only cells of the row being written can be formatted.
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @param lastCol - Last column (0-indexed), inclusive
   * @param format - Format for the cells
   * @example
   * worksheet.writeRows(0, 0, rows);
   * worksheet.setRangeFormat(0, 0, 0, 3, headerFormat);
   */
  setRangeFormat(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    format: Format,
  ): this {
    this._native.setRangeFormat(firstRow, firstCol, lastRow, lastCol, format._native);
    return this;
  }

  /**
   * Set the format of every cell in a range without changing their data, and
   * draw the border of `borderFormat` around the outside of the range. In
   * constant memory mode only cells of the row being written can be formatted.
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @param lastCol - Last column (0-indexed), inclusive
   * @param cellFormat - Format for the cells
   * @param borderFormat - Format whose border is drawn around the range
   * @example
   * worksheet.setRangeFormatWithBorder(0, 0, 9, 3, new Format(), new Format().setBorder('thick'));
   */
  setRangeFormatWithBorder(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    cellFormat: Format,
    borderFormat: Format,
  ): this {
    this._native.setRangeFormatWithBorder(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      cellFormat._native,
      borderFormat._native,
    );
    return this;
  }

  /**
   * Remove the data and the format of a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   */
  clearCell(row: number, col: number): this {
    this._native.clearCell(row, col);
    return this;
  }

  /**
   * Remove the format of a cell without changing its data
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   */
  clearCellFormat(row: number, col: number): this {
    this._native.clearCellFormat(row, col);
    return this;
  }

  /**
   * Turn off an Excel warning, such as "number stored as text", for a cell.
   * Excel allows one rule per cell or range, so a cell or range that already
   * has one can't get another.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param errorType - The warning to turn off
   * @throws If the type is unknown, or the cell already has a rule
   * @example
   * worksheet.write(0, 0, '0123');
   * worksheet.ignoreError(0, 0, 'numberStoredAsText');
   */
  ignoreError(row: number, col: number, errorType: IgnoreErrorType): this {
    this._native.ignoreError(row, col, errorType);
    return this;
  }

  /**
   * Turn off an Excel warning, such as "number stored as text", for a range of
   * cells. Excel allows one rule per cell or range, so a range that already has
   * one can't get another.
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @param lastCol - Last column (0-indexed), inclusive
   * @param errorType - The warning to turn off
   * @throws If the type is unknown, the range is inverted, or the range already
   *   has a rule
   * @example
   * worksheet.ignoreErrorRange(1, 0, 1000, 0, 'numberStoredAsText');
   */
  ignoreErrorRange(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    errorType: IgnoreErrorType,
  ): this {
    this._native.ignoreErrorRange(firstRow, firstCol, lastRow, lastCol, errorType);
    return this;
  }

  /**
   * Set the exclusive upper row bound inspected by autofit
   * @param maxRow - Rows at or above this zero-indexed bound are skipped; up to 1048575
   */
  setAutofitMaxRow(maxRow: number): this {
    this._native.setAutofitMaxRow(maxRow);
    return this;
  }

  /**
   * Limit the maximum autofitted column width
   * @param maxWidth - Maximum width in whole pixels, from 0 to 1790
   */
  setAutofitMaxWidth(maxWidth: number): this {
    this._native.setAutofitMaxWidth(maxWidth);
    return this;
  }

  /** Autofit worksheet columns based on cell contents */
  autofit(): this {
    this._native.autofit();
    return this;
  }

  /**
   * Merge a range of cells and write a value to it
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param value - Value to write to merged cell
   * @param format - Optional format to apply
   * @throws If the range overlaps other merged cells, a table or a pivot table
   */
  mergeRange(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    value: string,
    format?: Format,
  ): this {
    this._native.mergeRange(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      value,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Merge a range of cells with formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param value - Value to write to merged cell
   * @param format - Format to apply
   * @throws If the range overlaps other merged cells, a table or a pivot table
   */
  mergeRangeWithFormat(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    value: string,
    format: Format,
  ): this {
    this._native.mergeRangeWithFormat(firstRow, firstCol, lastRow, lastCol, value, format._native);
    return this;
  }

  /**
   * Insert a note (post-it style comment) to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param note - Note object to insert
   */
  insertNote(row: number, col: number, note: Note): this {
    this._native.insertNote(row, col, note._native);
    return this;
  }

  /**
   * Set the default author name for all notes in the worksheet
   * @param name - Author name (max 52 characters)
   */
  setDefaultNoteAuthor(name: string): this {
    this._native.setDefaultNoteAuthor(name);
    return this;
  }

  /**
   * Show all notes of the worksheet instead of showing each one on hover. Notes with
   * a visibility of their own, from {@link Note.setVisible}, keep it. Notes that
   * were saved as shown stay shown in later saves of the same workbook.
   * @param enable - True to show all notes, false to show them on hover (the default)
   * @example
   * worksheet.insertNote(0, 0, new Note('Checked')).showAllNotes(true);
   */
  showAllNotes(enable: boolean): this {
    this._native.showAllNotes(enable);
    return this;
  }

  /**
   * Write a formula to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param formula - Formula object or formula string (e.g., '=SUM(A1:A10)')
   * @param format - Optional format to apply
   * @example
   * worksheet.writeFormula(0, 2, '=A1+B1');
   * worksheet.writeFormula(1, 2, new Formula('=A2+B2').setResult('42'));
   */
  writeFormula(row: number, col: number, formula: Formula | string, format?: Format): this {
    this._native.writeFormula(row, col, formulaData(formula), format ? format._native : undefined);
    return this;
  }

  /**
   * Write a dynamic array formula to a cell (Excel 365+)
   * Dynamic arrays automatically spill into adjacent cells
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param formula - Formula object or formula string with a dynamic array
   *   function (FILTER, SORT, UNIQUE, etc.)
   * @param format - Optional format to apply
   */
  writeDynamicFormula(row: number, col: number, formula: Formula | string, format?: Format): this {
    this._native.writeDynamicFormula(
      row,
      col,
      formulaData(formula),
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write an array formula to a range of cells
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param formula - Formula object or formula string
   * @param format - Optional format to apply
   */
  writeArrayFormula(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    formula: Formula | string,
    format?: Format,
  ): this {
    this._native.writeArrayFormula(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      formulaData(formula),
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a dynamic array formula to a range of cells (Excel 365+), for a formula
   * whose results are known to fill that range. {@link Worksheet.writeDynamicFormula}
   * writes one to a single cell, from which Excel spills the results.
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param formula - Formula object or formula string
   * @param format - Optional format to apply
   * @example
   * worksheet.writeDynamicArrayFormula(1, 3, 4, 3, '=LEN(A2:A5)');
   */
  writeDynamicArrayFormula(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    formula: Formula | string,
    format?: Format,
  ): this {
    this._native.writeDynamicArrayFormula(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      formulaData(formula),
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Set the result of a formula that is already written to a cell, for applications
   * that don't recalculate formulas. Excel does when it opens the file.
   *
   * Not available in constant and low memory mode: use {@link Formula.setResult}
   * there, before writing the formula.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed); for an array formula, its first cell
   * @param result - The calculated result as a string
   * @throws If the cell doesn't contain a formula, or in constant or low memory mode
   * @example
   * worksheet.writeFormula(0, 0, '=1+1').setFormulaResult(0, 0, '2');
   */
  setFormulaResult(row: number, col: number, result: string): this {
    this._native.setFormulaResult(row, col, result);
    return this;
  }

  /**
   * Set the result of formulas that have none of their own, for applications that
   * don't recalculate formulas. It applies to formulas that are written after the
   * call.
   * @param result - The result as a string (default: `0`); an empty string shows
   *   nothing until the formula is calculated
   * @example
   * worksheet.setFormulaResultDefault('').writeFormula(0, 0, '=A2');
   */
  setFormulaResultDefault(result: string): this {
    this._native.setFormulaResultDefault(result);
    return this;
  }

  /**
   * Set a string to write for `NaN`, which Excel has no number for. Without one the cell
   * gets the error `#NUM!`. The string applies to numbers that are written after the call.
   * An empty string leaves the cell alone, or writes a blank cell when a format is given.
   * @param value - String to write
   * @example
   * worksheet.setNanValue('n/a').write(0, 0, NaN);
   */
  setNanValue(value: string): this {
    this._native.setNanValue(value);
    return this;
  }

  /**
   * Set a string to write for `Infinity`, which Excel has no number for. Without one the
   * cell gets the error `#DIV/0!`. The string applies to numbers that are written after the
   * call. An empty string leaves the cell alone, or writes a blank cell when a format is given.
   * @param value - String to write
   * @example
   * worksheet.setInfinityValue('∞').write(0, 0, Infinity);
   */
  setInfinityValue(value: string): this {
    this._native.setInfinityValue(value);
    return this;
  }

  /**
   * Set a string to write for `-Infinity`, which Excel has no number for. Without one the
   * cell gets the error `#DIV/0!`. The string applies to numbers that are written after the
   * call. An empty string leaves the cell alone, or writes a blank cell when a format is given.
   * @param value - String to write
   * @example
   * worksheet.setNegInfinityValue('-∞').write(0, 0, -Infinity);
   */
  setNegInfinityValue(value: string): this {
    this._native.setNegInfinityValue(value);
    return this;
  }

  /**
   * Insert a checkbox into a cell: a boolean value that Excel 365 shows as a checkbox
   * and other versions as TRUE or FALSE
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param checked - Whether the checkbox is checked
   * @param format - Optional format to apply
   * @example
   * worksheet.insertCheckbox(0, 0, true);
   */
  insertCheckbox(row: number, col: number, checked: boolean, format?: Format): this {
    this._native.insertCheckbox(row, col, checked, format ? format._native : undefined);
    return this;
  }

  /**
   * Add data validation to a cell or range
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param validation - DataValidation object with rules
   */
  addDataValidation(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    validation: DataValidation,
  ): this {
    this._native.addDataValidation(firstRow, firstCol, lastRow, lastCol, validation._native);
    return this;
  }

  /**
   * Write a URL/hyperlink to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param url - URL string (http://, https://, file://, or internal:Sheet1!A1), or a
   *   {@link Url} with a display text and a tip
   * @param format - Optional format to apply
   * @example
   * worksheet.writeUrl(0, 0, 'https://example.com');
   * worksheet.writeUrl(1, 0, new Url('internal:Totals!A1').setText('Totals').setTip('Go to totals'));
   */
  writeUrl(row: number, col: number, url: Url | string, format?: Format): this {
    this._native.writeUrl(row, col, urlData(url), format ? format._native : undefined);
    return this;
  }

  /**
   * Write a URL/hyperlink to a cell with custom display text
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param url - URL string, or a {@link Url} with a tip
   * @param text - Display text for the link, used instead of the text of a `Url`
   * @param format - Optional format to apply
   */
  writeUrlWithText(
    row: number,
    col: number,
    url: Url | string,
    text: string,
    format?: Format,
  ): this {
    this._native.writeUrlWithText(
      row,
      col,
      urlData(url),
      text,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Add autofilter dropdown buttons to a range. A worksheet has one autofilter: another call
   * replaces the range and removes the conditions set with {@link Worksheet.filterColumn}.
   * @param firstRow - First row of range (0-indexed, typically header row)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   */
  autofilter(firstRow: number, firstCol: number, lastRow: number, lastCol: number): this {
    this._native.autofilter(firstRow, firstCol, lastRow, lastCol);
    return this;
  }

  /**
   * Set the filter condition of a column in the range of {@link Worksheet.autofilter}. Rows
   * have to match the conditions of all columns.
   *
   * An Excel file stores the condition and, separately, which rows are hidden: Excel applies
   * the filter itself only when the user does. Saving therefore hides the rows that don't
   * match, by comparing the values in the column:
   * - **A formula has the result that was set for it**, or 0 without one: nothing calculates it
   *   before Excel opens the file. Set results with {@link Formula.setResult}.
   * - A custom filter with a number compares only numbers, which `Date`s are too: a cell with
   *   the text `'n/a'` or `'5'` isn't "greater than 4". A list filter for 5 also shows the text
   *   `'5'`. So does Excel for `'equal'` and 5, but only when the user applies the filter again:
   *   saving hides the text. Use the list filter to show both.
   * - Booleans match a list filter with the text `'TRUE'` or `'FALSE'`. Booleans and errors
   *   match no custom filter, except for `notEqual` and the other `not*` criteria.
   * - Conditions that would hide the wrong rows throw: wildcards, and spaces around a text that
   *   cells begin with, end with or contain, or don't.
   * - In constant and low memory mode the rows are already on disk, so every condition throws.
   * - Rows hidden by a save stay hidden. After it `filterColumn()`, `autofilter()` and
   *   `filterAutomaticOff()` throw. If you write a matching value to a hidden row, show the row
   *   with {@link Worksheet.setRowUnhidden}.
   *
   * If a condition throws or a formula has no result, call {@link Worksheet.filterAutomaticOff}
   * first and hide the rows yourself.
   * @param col - Column number (0-indexed) in the autofilter range
   * @param condition - Values to show or comparisons; the worksheet keeps a copy
   * @throws If there is no autofilter, the column is outside its range, the condition is empty
   *   or the rows can't be hidden automatically
   * @example
   * worksheet
   *   .autofilter(0, 0, 50, 3)
   *   .filterColumn(0, new FilterCondition().addListFilter('East').addListFilter('West'))
   *   .filterColumn(3, new FilterCondition().addCustomFilter('greaterThan', 4000));
   */
  filterColumn(col: number, condition: FilterCondition): this {
    this._native.filterColumn(col, condition._native);
    return this;
  }

  /**
   * Turn off hiding the rows that don't match the conditions of
   * {@link Worksheet.filterColumn}, and hide them yourself with
   * {@link Worksheet.setRowHidden}. It can't be turned on again.
   *
   * Any condition can be set after this call, in every memory mode. In constant and low
   * memory mode hide a row before writing the next one.
   * @example
   * worksheet
   *   .filterAutomaticOff()
   *   .autofilter(0, 0, orders.length, 1)
   *   .filterColumn(1, new FilterCondition().addCustomFilter('notEqual', 'paid'));
   * orders.forEach((order, index) => {
   *   worksheet.writeRow(index + 1, 0, [order.id, order.status]);
   *   if (order.status === 'paid') worksheet.setRowHidden(index + 1);
   * });
   */
  filterAutomaticOff(): this {
    this._native.filterAutomaticOff();
    return this;
  }

  /**
   * Freeze panes at the specified row and column
   * @param row - Row to freeze above (0 = no horizontal freeze)
   * @param col - Column to freeze left of (0 = no vertical freeze)
   * @example
   * worksheet.setFreezePanes(1, 0); // Freeze top row
   * worksheet.setFreezePanes(0, 1); // Freeze first column
   * worksheet.setFreezePanes(1, 1); // Freeze both top row and first column
   */
  setFreezePanes(row: number, col: number): this {
    this._native.setFreezePanes(row, col);
    return this;
  }

  /**
   * Set the first visible cell in the scrolling area of frozen panes, to open the
   * worksheet scrolled. Call it after {@link Worksheet.setFreezePanes}, which resets
   * it to the first cell that isn't frozen.
   * @param row - Row number (0-indexed), not one of the frozen rows
   * @param col - Column number (0-indexed), not one of the frozen columns
   * @throws If no panes are frozen, or the cell is in a frozen row or column
   * @example
   * worksheet.setFreezePanes(1, 0).setFreezePanesTopCell(19, 0); // Scrolled to row 20
   */
  setFreezePanesTopCell(row: number, col: number): this {
    this._native.setFreezePanesTopCell(row, col);
    return this;
  }

  /**
   * Add a conditional format of any type to a range of cells. The worksheet keeps a
   * copy, so the same object can be added to more ranges and worksheets, and later
   * changes don't affect the ranges it was added to.
   *
   * Several conditional formats can apply to the same cells. An earlier one takes
   * precedence, and {@link ConditionalFormatCell.setStopIfTrue} keeps later ones from
   * applying at all. The `addConditionalFormat*` methods for one type are short forms with
   * fewer options.
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param conditionalFormat - Conditional format. One without a rule that it needs is
   *   rejected with an error.
   * @example
   * const inRange = new ConditionalFormatCell()
   *   .setRule('between', 40, 60)
   *   .setFormat(new Format().setBackgroundColor('#C6EFCE'));
   * worksheet
   *   .addConditionalFormat(0, 0, 9, 0, inRange)
   *   .addConditionalFormat(0, 2, 9, 2, new ConditionalFormatDataBar().setSolidFill(true));
   */
  addConditionalFormat(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    conditionalFormat: ConditionalFormat,
  ): this {
    this._native.addConditionalFormat(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      conditionalFormat._native,
    );
    return this;
  }

  /**
   * Add 2-color scale conditional formatting (gradient between two colors)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param minColor - Color for minimum value
   * @param maxColor - Color for maximum value
   */
  addConditionalFormat2ColorScale(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    minColor: RgbColor,
    maxColor: RgbColor,
  ): this {
    this._native.addConditionalFormat2ColorScale(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      minColor,
      maxColor,
    );
    return this;
  }

  /**
   * Add 3-color scale conditional formatting (gradient across three colors)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param minColor - Color for minimum value
   * @param midColor - Color for middle value
   * @param maxColor - Color for maximum value
   */
  addConditionalFormat3ColorScale(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    minColor: RgbColor,
    midColor: RgbColor,
    maxColor: RgbColor,
  ): this {
    this._native.addConditionalFormat3ColorScale(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      minColor,
      midColor,
      maxColor,
    );
    return this;
  }

  /**
   * Add data bar conditional formatting (horizontal bar visualization in cells)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param barColor - Color for the data bars
   */
  addConditionalFormatDataBar(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    barColor: RgbColor,
  ): this {
    this._native.addConditionalFormatDataBar(firstRow, firstCol, lastRow, lastCol, barColor);
    return this;
  }

  /**
   * Add cell-based conditional formatting (highlight cells based on value)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Comparison rule ('greaterThan', 'lessThan', 'equal', 'notEqual', 'greaterThanOrEqual', 'lessThanOrEqual')
   * @param value - Comparison value (a finite number)
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatCell(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatCellRule,
    value: number,
    format: Format,
  ): this {
    this._native.addConditionalFormatCell(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      value,
      format._native,
    );
    return this;
  }

  /**
   * Add text-based conditional formatting (highlight cells based on text content)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Text matching rule ('contains', 'notContains', 'beginsWith', 'endsWith')
   * @param text - Text to match
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatText(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatTextRule,
    text: string,
    format: Format,
  ): this {
    this._native.addConditionalFormatText(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      text,
      format._native,
    );
    return this;
  }

  /**
   * Add average/standard deviation conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Average or standard deviation rule, such as 'aboveAverage'
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatAverage(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatAverageRule,
    format: Format,
  ): this {
    this._native.addConditionalFormatAverage(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      format._native,
    );
    return this;
  }

  /**
   * Add top/bottom N values conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Top/bottom rule ('top', 'bottom', 'topPercent', 'bottomPercent')
   * @param value - Number of items (a whole number from 1 to 1000) or percentage (from 1 to 100)
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatTop(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatTopRule,
    value: number,
    format: Format,
  ): this {
    this._native.addConditionalFormatTop(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      value,
      format._native,
    );
    return this;
  }

  /**
   * Add duplicate/unique values conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param invert - If true, highlight unique values instead of duplicates
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatDuplicate(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    invert: boolean,
    format: Format,
  ): this {
    this._native.addConditionalFormatDuplicate(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      invert,
      format._native,
    );
    return this;
  }

  /**
   * Add blank/non-blank cells conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param invert - If true, highlight non-blank cells instead of blank
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatBlank(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    invert: boolean,
    format: Format,
  ): this {
    this._native.addConditionalFormatBlank(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      invert,
      format._native,
    );
    return this;
  }

  /**
   * Add error/non-error cells conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param invert - If true, highlight non-error cells instead of errors
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatError(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    invert: boolean,
    format: Format,
  ): this {
    this._native.addConditionalFormatError(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      invert,
      format._native,
    );
    return this;
  }

  /**
   * Add date-based conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Date rule ('yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth')
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatDate(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatDateRule,
    format: Format,
  ): this {
    this._native.addConditionalFormatDate(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      format._native,
    );
    return this;
  }

  /**
   * Add formula-based conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param formula - Excel formula (e.g., '=MOD(ROW(),2)=0' for even rows)
   * @param format - Format to apply when formula returns true
   */
  addConditionalFormatFormula(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    formula: string,
    format: Format,
  ): this {
    this._native.addConditionalFormatFormula(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      formula,
      format._native,
    );
    return this;
  }

  /**
   * Add icon set conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param iconType - Icon set type (e.g., 'threeArrows', 'threeTrafficLights', 'fiveBoxes', etc.)
   */
  addConditionalFormatIconSet(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    iconType: ConditionalFormatIconType,
  ): this {
    this._native.addConditionalFormatIconSet(firstRow, firstCol, lastRow, lastCol, iconType);
    return this;
  }

  /**
   * Set print area (only this range will be printed)
   * @param firstRow - First row of print area (0-indexed)
   * @param firstCol - First column of print area (0-indexed)
   * @param lastRow - Last row of print area (0-indexed)
   * @param lastCol - Last column of print area (0-indexed)
   */
  setPrintArea(firstRow: number, firstCol: number, lastRow: number, lastCol: number): this {
    this._native.setPrintArea(firstRow, firstCol, lastRow, lastCol);
    return this;
  }

  /**
   * Show or hide gridlines when printing
   * @param enable - True to show gridlines, false to hide
   */
  setPrintGridlines(enable: boolean): this {
    this._native.setPrintGridlines(enable);
    return this;
  }

  /**
   * Show or hide the gridlines of the worksheet on screen (shown by default)
   * @param enable - True to show gridlines, false to hide
   */
  setScreenGridlines(enable: boolean): this {
    this._native.setScreenGridlines(enable);
    return this;
  }

  /**
   * Center worksheet horizontally on the page when printing
   * @param enable - True to center horizontally
   */
  setPrintCenterHorizontally(enable: boolean): this {
    this._native.setPrintCenterHorizontally(enable);
    return this;
  }

  /**
   * Center worksheet vertically on the page when printing
   * @param enable - True to center vertically
   */
  setPrintCenterVertically(enable: boolean): this {
    this._native.setPrintCenterVertically(enable);
    return this;
  }

  /**
   * Fit worksheet to N pages wide by M pages tall when printing
   * @param width - Number of pages wide (0 = no limit), up to 65535
   * @param height - Number of pages tall (0 = no limit), up to 65535
   * @example
   * worksheet.setPrintFitToPages(1, 0); // Fit to 1 page wide, unlimited height
   */
  setPrintFitToPages(width: number, height: number): this {
    this._native.setPrintFitToPages(width, height);
    return this;
  }

  /**
   * Set print scale as a percentage
   * @param scale - Scale percentage, a whole number from 10 to 400
   * @example
   * worksheet.setPrintScale(75); // Print at 75% scale
   */
  setPrintScale(scale: number): this {
    this._native.setPrintScale(scale);
    return this;
  }

  /**
   * Enable/disable printing of row and column headings
   * @param enable - True to print headings
   */
  setPrintHeadings(enable: boolean): this {
    this._native.setPrintHeadings(enable);
    return this;
  }

  /**
   * Repeat rows at the top of each printed page
   * @param firstRow - First row to repeat (0-indexed)
   * @param lastRow - Last row to repeat (0-indexed)
   * @example
   * worksheet.setRepeatRows(0, 0); // Repeat first row on each page
   * worksheet.setRepeatRows(0, 2); // Repeat first 3 rows on each page
   */
  setRepeatRows(firstRow: number, lastRow: number): this {
    this._native.setRepeatRows(firstRow, lastRow);
    return this;
  }

  /**
   * Repeat columns at the left of each printed page
   * @param firstCol - First column to repeat (0-indexed)
   * @param lastCol - Last column to repeat (0-indexed)
   * @example
   * worksheet.setRepeatColumns(0, 0); // Repeat first column on each page
   * worksheet.setRepeatColumns(0, 1); // Repeat first 2 columns on each page
   */
  setRepeatColumns(firstCol: number, lastCol: number): this {
    this._native.setRepeatColumns(firstCol, lastCol);
    return this;
  }

  /**
   * Set horizontal page breaks: each row in the list starts a new printed page. The
   * list replaces the one of an earlier call. Breaks can't be removed once set, so
   * an empty list throws.
   * @param rows - Rows to start a page at (0-indexed, 1-1048575), at most 1023
   * @throws If the list is empty, or has a row outside the range or too many rows
   * @example
   * worksheet.setPageBreaks([20, 40]); // Break between rows 20 and 21, and 40 and 41
   */
  setPageBreaks(rows: number[]): this {
    this._native.setPageBreaks(rows);
    return this;
  }

  /**
   * Set vertical page breaks: each column in the list starts a new printed page. The
   * list replaces the one of an earlier call. Breaks can't be removed once set, so
   * an empty list throws.
   * @param cols - Columns to start a page at (0-indexed, 1-16383), at most 1023
   * @throws If the list is empty, or has a column outside the range or too many columns
   * @example
   * worksheet.setVerticalPageBreaks([5]); // Break between columns E and F
   */
  setVerticalPageBreaks(cols: number[]): this {
    this._native.setVerticalPageBreaks(cols);
    return this;
  }

  /**
   * Set the order in which pages are printed when the worksheet is more than one page
   * wide and high
   * @param enable - True for "down, then over" (the default), false for "over, then down"
   * @example
   * worksheet.setPageOrder(false); // Over, then down
   */
  setPageOrder(enable: boolean): this {
    this._native.setPageOrder(enable);
    return this;
  }

  /**
   * Insert a chart at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param chart - Chart object to insert
   * @example
   * const chart = new Chart('column');
   * chart.addSeries({ values: 'Sheet1!$B$2:$B$7', categories: 'Sheet1!$A$2:$A$7' });
   * worksheet.insertChart(1, 3, chart);
   */
  insertChart(row: number, col: number, chart: Chart): this {
    this._native.insertChart(row, col, chart._native);
    return this;
  }

  /**
   * Insert a chart at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param chart - Chart object to insert
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const chart = new Chart('line');
   * chart.addSeries({ values: 'Sheet1!$B$2:$B$7' });
   * worksheet.insertChartWithOffset(1, 3, chart, 25, 10);
   */
  insertChartWithOffset(
    row: number,
    col: number,
    chart: Chart,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertChartWithOffset(row, col, chart._native, xOffset, yOffset);
    return this;
  }

  /**
   * Insert an image at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @example
   * const image = new Image('logo.png');
   * worksheet.insertImage(0, 0, image);
   */
  insertImage(row: number, col: number, image: Image): this {
    this._native.insertImage(row, col, image._native);
    return this;
  }

  /**
   * Insert an image at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const image = new Image('logo.png');
   * worksheet.insertImageWithOffset(1, 2, image, 10, 20);
   */
  insertImageWithOffset(
    row: number,
    col: number,
    image: Image,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertImageWithOffset(row, col, image._native, xOffset, yOffset);
    return this;
  }

  /**
   * Insert an image that fits to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @param keepAspectRatio - Whether to maintain aspect ratio (default: true)
   * @example
   * const image = new Image('photo.jpg');
   * worksheet.insertImageFitToCell(0, 0, image, true);
   */
  insertImageFitToCell(
    row: number,
    col: number,
    image: Image,
    keepAspectRatio: boolean = true,
  ): this {
    this._native.insertImageFitToCell(row, col, image._native, keepAspectRatio);
    return this;
  }

  /**
   * Insert an image scaled proportionally and centered within a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   */
  insertImageFitToCellCentered(row: number, col: number, image: Image): this {
    this._native.insertImageFitToCellCentered(row, col, image._native);
    return this;
  }

  /**
   * Embed an image in a cell, like Excel's "Place in Cell". The image is scaled to the
   * size of the cell and moves with it, so its own size, scale and object movement are
   * not used. Excel versions before 365 show `#VALUE!` instead.
   *
   * A file embedded several times is stored once; each copy has its own alt text and
   * decorative setting.
   * In constant and low memory mode, the image belongs to a row like any other cell
   * value: it is lost if a later row has already been written.
   *
   * A link set with {@link Image.setUrl} becomes the link of the cell.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @param format - Optional format to apply to the cell
   * @example
   * worksheet
   *   .setRowHeight(1, 60)
   *   .embedImage(1, 0, new Image('product.png').setAltText('Red chair'));
   */
  embedImage(row: number, col: number, image: Image, format?: Format): this {
    this._native.embedImage(row, col, image._native, format ? format._native : undefined);
    return this;
  }

  /**
   * Set an image as the background of the worksheet. Excel repeats it across the sheet
   * on screen and doesn't print it; for a printed watermark use {@link setHeaderImage}.
   * A second call replaces the image. The size, scale, alt text, link and object movement
   * of the image are not used: a background has none.
   * @param image - Image instance
   * @example
   * worksheet.insertBackgroundImage(new Image('pattern.png'));
   */
  insertBackgroundImage(image: Image): this {
    this._native.insertBackgroundImage(image._native);
    return this;
  }

  /**
   * Add a table to the worksheet
   * @param firstRow - First row of the table (0-indexed)
   * @param firstCol - First column of the table (0-indexed)
   * @param lastRow - Last row of the table (0-indexed)
   * @param lastCol - Last column of the table (0-indexed)
   * @param table - Table instance
   * @example
   * const table = new Table();
   * table.setName('Sales').setStyle(9);
   * worksheet.addTable(0, 0, 10, 4, table);
   */
  addTable(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    table: Table,
  ): this {
    this._native.addTable(firstRow, firstCol, lastRow, lastCol, table._native);
    return this;
  }

  /**
   * Add a pivot table. Excel fills it when it opens the file, see {@link PivotTable}.
   *
   * It may be on the worksheet with the source data, and a worksheet can have several. Their final
   * size isn't known before, so leave enough room: Excel reports an error if a pivot table gets
   * over another one, and asks before it replaces other cells.
   * @param row - Row of the top left cell (0-indexed), which is a filter if there are any
   * @param col - Column of the top left cell (0-indexed)
   * @param pivotTable - Pivot table, of which the worksheet keeps a copy
   * @throws If the pivot table has no data source, its fields don't match the names from
   *   {@link PivotTable.setFieldNames}, or these are missing for a source in constant or low memory
   *   mode
   * @throws If there is no room at the position, or its column overlaps the source data, a table,
   *   merged cells or another pivot table from the filters to the first row below them
   * @example
   * const pivotTable = new PivotTable()
   *   .setDataSource('Data!A1:D9')
   *   .addRowField('Region')
   *   .addValueField(new PivotTableValueField('Volume'));
   * worksheet.addPivotTable(2, 0, pivotTable);
   */
  addPivotTable(row: number, col: number, pivotTable: PivotTable): this {
    this._native.addPivotTable(row, col, pivotTable._native);
    return this;
  }

  /**
   * Add a sparkline to a single cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param sparkline - Sparkline instance
   * @example
   * const sparkline = new Sparkline();
   * sparkline.setRange('A1:E1').setType('column');
   * worksheet.addSparkline(0, 5, sparkline);
   */
  addSparkline(row: number, col: number, sparkline: Sparkline): this {
    this._native.addSparkline(row, col, sparkline._native);
    return this;
  }

  /**
   * Add a sparkline group to a range of cells
   * @param firstRow - First row of the sparkline range (0-indexed)
   * @param firstCol - First column of the sparkline range (0-indexed)
   * @param lastRow - Last row of the sparkline range (0-indexed)
   * @param lastCol - Last column of the sparkline range (0-indexed)
   * @param sparkline - Sparkline instance
   * @example
   * const sparkline = new Sparkline();
   * sparkline.setRange('A1:E3').setType('line');
   * worksheet.addSparklineGroup(0, 5, 2, 5, sparkline);
   */
  addSparklineGroup(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    sparkline: Sparkline,
  ): this {
    this._native.addSparklineGroup(firstRow, firstCol, lastRow, lastCol, sparkline._native);
    return this;
  }

  /**
   * Show the worksheet from right to left, with column A on the right
   * @param enable - True for right to left, false for left to right (the default)
   * @example
   * worksheet.setRightToLeft(true);
   */
  setRightToLeft(enable: boolean): this {
    this._native.setRightToLeft(enable);
    return this;
  }

  /**
   * Show the worksheet in normal view (the default)
   * @example
   * worksheet.setViewNormal();
   */
  setViewNormal(): this {
    this._native.setViewNormal();
    return this;
  }

  /**
   * Show the worksheet in page layout view. {@link Worksheet.setZoom} applies to the
   * view that is set.
   * @example
   * worksheet.setViewPageLayout();
   */
  setViewPageLayout(): this {
    this._native.setViewPageLayout();
    return this;
  }

  /**
   * Show the worksheet in page break preview. {@link Worksheet.setZoom} applies to the
   * view that is set.
   * @example
   * worksheet.setViewPageBreakPreview();
   */
  setViewPageBreakPreview(): this {
    this._native.setViewPageBreakPreview();
    return this;
  }

  /**
   * Hide zero values in worksheet cells, the equivalent of turning off the Excel
   * option "Show a zero in cells that have zero value"
   * @param enable - True to hide zero values, false to show them (the default)
   * @example
   * worksheet.setHiddenZeroes(true);
   */
  setHiddenZeroes(enable: boolean): this {
    this._native.setHiddenZeroes(enable);
    return this;
  }

  /**
   * Set the default cell selection when opening the worksheet
   * @param firstRow - First row of selection (0-indexed)
   * @param firstCol - First column of selection (0-indexed)
   * @param lastRow - Last row of selection (0-indexed)
   * @param lastCol - Last column of selection (0-indexed)
   * @example
   * worksheet.setSelection(0, 0, 5, 5); // Select A1:F6
   */
  setSelection(firstRow: number, firstCol: number, lastRow: number, lastCol: number): this {
    this._native.setSelection(firstRow, firstCol, lastRow, lastCol);
    return this;
  }

  /**
   * Set which cell appears in the top-left corner when opening the worksheet
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @example
   * worksheet.setTopLeftCell(10, 0); // Start view at row 11
   */
  setTopLeftCell(row: number, col: number): this {
    this._native.setTopLeftCell(row, col);
    return this;
  }

  /**
   * Let users edit a range of cells in a worksheet that is protected with
   * {@link Worksheet.protect} or a variant of it
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param options - Optional name of the range and password for editing it
   * @example
   * worksheet.protect();
   * worksheet.unprotectRange(1, 1, 9, 3);
   * worksheet.unprotectRange(1, 5, 9, 5, { name: 'Prices', password: 'secret123' });
   */
  unprotectRange(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    options?: UnprotectRangeOptions,
  ): this {
    this._native.unprotectRange(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      options?.name,
      options?.password,
    );
    return this;
  }

  /**
   * Write the `x14ac` row attributes that Excel 2010 and later write, to get closer to
   * the files Excel saves. This isn't needed to open the file. In constant and low
   * memory mode, call it before writing rows.
   * @param enable - True to write the attributes, false to leave them out (the default)
   * @example
   * worksheet.useX14Extensions(true);
   */
  useX14Extensions(enable: boolean): this {
    this._native.useX14Extensions(enable);
    return this;
  }

  /**
   * Write a rich text string (multi-format text) to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param richText - RichText instance with formatted segments
   * @example
   * const richText = new RichText()
   *   .addSegment('This is ', normal)
   *   .addSegment('bold', bold);
   * worksheet.writeRichString(0, 0, richText);
   */
  writeRichString(row: number, col: number, richText: RichText): this {
    this._native.writeRichString(row, col, richText._segments);
    return this;
  }

  /**
   * Write a rich text string with an additional cell format
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param richText - RichText instance with formatted segments
   * @param cellFormat - Format to apply to the entire cell
   * @example
   * const richText = new RichText()
   *   .addSegment('Hello ', normal)
   *   .addSegment('World', bold);
   * const cellFormat = new Format().setAlign('center');
   * worksheet.writeRichStringWithFormat(0, 0, richText, cellFormat);
   */
  writeRichStringWithFormat(
    row: number,
    col: number,
    richText: RichText,
    cellFormat: Format,
  ): this {
    this._native.writeRichStringWithFormat(row, col, richText._segments, cellFormat._native);
    return this;
  }

  /**
   * Insert a button at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param button - Button instance
   * @example
   * const button = new Button();
   * button.setCaption('Run Macro').setMacro('MyMacro');
   * worksheet.insertButton(0, 0, button);
   */
  insertButton(row: number, col: number, button: Button): this {
    this._native.insertButton(row, col, button._native);
    return this;
  }

  /**
   * Insert a button at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param button - Button instance
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const button = new Button();
   * button.setCaption('Click Me');
   * worksheet.insertButtonWithOffset(0, 0, button, 10, 5);
   */
  insertButtonWithOffset(
    row: number,
    col: number,
    button: Button,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertButtonWithOffset(row, col, button._native, xOffset, yOffset);
    return this;
  }

  /**
   * Insert a shape at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param shape - Shape instance
   * @throws If the shape has a URL and the worksheet has more than one chart, or if a second
   *   chart is inserted later: such links can't be written correctly
   * @example
   * const shape = Shape.textbox();
   * shape.setText('Important: Read carefully');
   * worksheet.insertShape(0, 0, shape);
   */
  insertShape(row: number, col: number, shape: Shape): this {
    this._native.insertShape(row, col, shape._native);
    return this;
  }

  /**
   * Insert a shape at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param shape - Shape instance
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const shape = Shape.textbox();
   * shape.setText('Note');
   * worksheet.insertShapeWithOffset(1, 1, shape, 15, 10);
   */
  insertShapeWithOffset(
    row: number,
    col: number,
    shape: Shape,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertShapeWithOffset(row, col, shape._native, xOffset, yOffset);
    return this;
  }
}
