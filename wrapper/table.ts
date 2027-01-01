// Worksheet tables.

import type { Format } from './format.ts';
import { type Formula, formulaData } from './formula.ts';
import { RuscTable, RuscTableColumn } from './native.ts';

/**
 * Table class for creating Excel tables
 *
 * @example
 * const table = new Table();
 * table.setName('SalesData')
 *      .setStyle(9)
 *      .setTotalRow(true);
 * worksheet.addTable(0, 0, 10, 4, table);
 */
export class Table {
  /** Internal native binding */
  _native: RuscTable;

  /** Create a new table */
  constructor() {
    this._native = RuscTable.new();
  }

  /**
   * Set whether the table has a header row
   * @param show - Show header row (default: true)
   */
  setHeaderRow(show: boolean): this {
    this._native.setHeaderRow(show);
    return this;
  }

  /**
   * Set whether the header row has an autofilter, the buttons to filter and sort
   * @param show - Show the autofilter (default: true). `setHeaderRow(false)` turns it off.
   * @throws If it is turned on for a table without a header row
   */
  setAutofilter(show: boolean): this {
    this._native.setAutofilter(show);
    return this;
  }

  /**
   * Set whether the table has a total row
   * @param show - Show total row (default: false)
   */
  setTotalRow(show: boolean): this {
    this._native.setTotalRow(show);
    return this;
  }

  /**
   * Set whether the table has banded rows
   * @param show - Show banded rows (default: true)
   */
  setBandedRows(show: boolean): this {
    this._native.setBandedRows(show);
    return this;
  }

  /**
   * Set whether the table has banded columns
   * @param show - Show banded columns (default: false)
   */
  setBandedColumns(show: boolean): this {
    this._native.setBandedColumns(show);
    return this;
  }

  /**
   * Set whether the first column is formatted
   * @param show - Format first column (default: false)
   */
  setFirstColumn(show: boolean): this {
    this._native.setFirstColumn(show);
    return this;
  }

  /**
   * Set whether the last column is formatted
   * @param show - Format last column (default: false)
   */
  setLastColumn(show: boolean): this {
    this._native.setLastColumn(show);
    return this;
  }

  /**
   * Set the name of the table
   * @param name - Table name (must be unique)
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /** Set alternative text for screen readers */
  setAltText(altText: string): this {
    this._native.setAltText(altText);
    return this;
  }

  /** Set the alternative text title for screen readers */
  setAltTextTitle(title: string): this {
    this._native.setAltTextTitle(title);
    return this;
  }

  /**
   * Set the style of the table
   * @param styleId - Table style ID (0: no style, 1-21: light, 22-49: medium, 50-60: dark)
   * @throws If the ID is outside 0-60
   * @example
   * table.setStyle(30); // Medium style 9, Excel's default
   */
  setStyle(styleId: number): this {
    this._native.setStyle(styleId);
    return this;
  }

  /**
   * Set columns for the table
   * @param columns - Array of TableColumn objects
   */
  setColumns(columns: TableColumn[]): this {
    const nativeColumns = columns.map((col) => col._native);
    this._native.setColumns(nativeColumns);
    return this;
  }
}

/**
 * Function of a {@link TableColumn} total. The totals leave out the rows that are filtered out.
 * `count` counts all values, `countNumbers` only numbers; `none` is no total.
 */
export type TableTotalFunction =
  | 'none'
  | 'average'
  | 'count'
  | 'countNumbers'
  | 'max'
  | 'min'
  | 'stdDev'
  | 'sum'
  | 'var';

/**
 * TableColumn class for configuring table columns
 *
 * @example
 * const col = new TableColumn();
 * col.setHeader('Sales')
 *    .setTotalFunction('sum');
 */
export class TableColumn {
  /** Internal native binding */
  _native: RuscTableColumn;

  /** Create a new table column */
  constructor() {
    this._native = RuscTableColumn.new();
  }

  /**
   * Set the header name for the column
   * @param header - Column header text
   */
  setHeader(header: string): this {
    this._native.setHeader(header);
    return this;
  }

  /**
   * Set the total function for the column, shown if the table has a total row
   * @param func - Name of a function, or a {@link Formula} for a total of your own. The formula
   *   can refer to columns of the table, such as `[Sales]`.
   * @throws If the name is unknown or the formula is empty
   * @example
   * new TableColumn().setHeader('Sales').setTotalFunction('sum');
   *
   * @example
   * new TableColumn()
   *   .setHeader('Sales')
   *   .setTotalFunction(new Formula('=SUM([Sales])*1.2').setResult('1200'));
   */
  setTotalFunction(func: TableTotalFunction | Formula): this {
    this._native.setTotalFunction(typeof func === 'string' ? func : func._data);
    return this;
  }

  /**
   * Set a custom total label for the column, shown instead of a total function
   * @param label - Total row label text
   */
  setTotalLabel(label: string): this {
    this._native.setTotalLabel(label);
    return this;
  }

  /**
   * Set a custom formula for the column
   * @param formula - Formula string, or a {@link Formula} with a result for applications that
   *   don't calculate formulas. `[@Price]` is the value of the column `Price` in the same row.
   * @example
   * new TableColumn().setHeader('Total').setFormula('=[@Price]*[@Quantity]');
   */
  setFormula(formula: Formula | string): this {
    this._native.setFormula(formulaData(formula));
    return this;
  }

  /**
   * Set the format of the cells of the column, which also new rows get in Excel
   *
   * The cells that were written before the table get it, so write the data first. In constant and
   * low memory mode only the formulas and the total get it: write the data with the same format.
   * @param format - Cell format, of which the column keeps a copy
   * @example
   * new TableColumn().setHeader('Sales').setFormat(new Format().setNumFormat('#,##0.00'));
   */
  setFormat(format: Format): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the format of the header of the column
   * @param format - Cell format, of which the column keeps a copy
   * @example
   * new TableColumn().setHeader('Sales').setHeaderFormat(new Format().setAlign('right'));
   */
  setHeaderFormat(format: Format): this {
    this._native.setHeaderFormat(format._native);
    return this;
  }
}
