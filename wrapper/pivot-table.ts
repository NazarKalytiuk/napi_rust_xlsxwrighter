// Pivot tables.

import { RuscPivotTable, RuscPivotTableValueField } from './native.ts';

/**
 * Function that a {@link PivotTableValueField} summarizes values with:
 * - `sum`: the default
 * - `count`: how many values there are, also texts
 * - `countNumbers`: how many numbers there are
 * - `average`, `max`, `min`, `product`
 * - `stdDev` and `var`: standard deviation and variance of a sample
 * - `stdDevP` and `varP`: standard deviation and variance of a whole population
 */
export type PivotTableFunction =
  | 'sum'
  | 'count'
  | 'average'
  | 'max'
  | 'min'
  | 'product'
  | 'countNumbers'
  | 'stdDev'
  | 'stdDevP'
  | 'var'
  | 'varP';

/**
 * Layout of a {@link PivotTable}:
 * - `compact`: the labels of all row fields share one column, the default
 * - `outline`: each row field has its own column, and the labels of the next one start a row below
 * - `tabular`: each row field has its own column, and the labels of the next one start in the same
 *   row
 */
export type PivotTableLayout = 'compact' | 'outline' | 'tabular';

/** Number of a {@link PivotTableStyle}. */
type PivotTableStyleNumber =
  | 1
  | 2
  | 3
  | 4
  | 5
  | 6
  | 7
  | 8
  | 9
  | 10
  | 11
  | 12
  | 13
  | 14
  | 15
  | 16
  | 17
  | 18
  | 19
  | 20
  | 21
  | 22
  | 23
  | 24
  | 25
  | 26
  | 27
  | 28;

/**
 * Style of a {@link PivotTable}, by its name in Excel: `light1` to `light28`, `medium1` to
 * `medium28`, `dark1` to `dark28`, or `none`.
 */
export type PivotTableStyle = 'none' | `${'light' | 'medium' | 'dark'}${PivotTableStyleNumber}`;

/**
 * A field whose values a {@link PivotTable} summarizes, for {@link PivotTable.addValueField}.
 *
 * @example
 * const total = new PivotTableValueField('Volume')
 *   .setFunction('average')
 *   .setCustomName('Average volume')
 *   .setNumFormat('#,##0.00');
 */
export class PivotTableValueField {
  /** Internal native binding */
  _native: RuscPivotTableValueField;

  /**
   * Create a value field that shows the sum of a source column
   * @param field - Header of the column in the source data, in the same upper and lower case
   * @throws If the name is empty
   */
  constructor(field: string) {
    this._native = new RuscPivotTableValueField(field);
  }

  /**
   * Set the function that summarizes the values
   * @param func - `sum` by default
   */
  setFunction(func: PivotTableFunction): this {
    this._native.setFunction(func);
    return this;
  }

  /**
   * Set the name to show, instead of one like `Sum of Volume`
   * @param name - Name that no other value field and no header of the source has, upper and lower
   *   case being the same. To show the name of a header, add a space: `'Volume '`.
   * @throws If the name is empty
   */
  setCustomName(name: string): this {
    this._native.setCustomName(name);
    return this;
  }

  /**
   * Set the number format of the values
   * @param numFormat - Excel number format
   * @throws If the format is empty
   * @example
   * valueField.setNumFormat('#,##0.00');
   */
  setNumFormat(numFormat: string): this {
    this._native.setNumFormat(numFormat);
    return this;
  }
}

/**
 * A pivot table, which groups and summarizes the rows of a worksheet range, for
 * {@link Worksheet.addPivotTable}.
 *
 * The file has only the settings of a pivot table, not its content. Excel builds it from the source
 * data when it opens the file, and then asks to save the file on closing. The pivot table stays
 * empty in applications that don't do this, and in Excel on a protected worksheet or in Protected
 * View until editing is enabled.
 *
 * @example
 * const pivotTable = new PivotTable()
 *   .setDataSource('Data!A1:D9')
 *   .addRowField('Region')
 *   .addColumnField('Item')
 *   .addFilterField('Month')
 *   .addValueField(new PivotTableValueField('Volume').setNumFormat('#,##0'))
 *   .setStyle('medium4')
 *   .setLayout('tabular');
 * workbook.addWorksheet('Report').addPivotTable(0, 0, pivotTable);
 */
export class PivotTable {
  /** Internal native binding */
  _native: RuscPivotTable;

  /** Create a pivot table. It needs {@link setDataSource}. */
  constructor() {
    this._native = new RuscPivotTable();
  }

  /**
   * Set the range with the source data: a header row with the field names and at least one row of
   * data.
   *
   * The headers must not be empty or the same, also not in another case. Use texts: a number is
   * taken without its format and a date as its serial number, which Excel then doesn't find. A
   * formula needs a result, from {@link Formula.setResult} or {@link Worksheet.setFormulaResult}.
   * Saving fails for other headers, and if the workbook has no such worksheet; it can be added after
   * the pivot table.
   * @param range - Range with the worksheet name, e.g. `'Data!A1:D9'` or
   *   `"'Sales 2026'!$A$1:$D$9"`
   * @throws If the range is invalid or has only one row
   * @example
   * pivotTable.setDataSource('Data!A1:D9');
   */
  setDataSource(range: string): this;
  /**
   * Set the range with the source data by its position
   * @param sheetName - Worksheet name, without quotes
   * @param firstRow - Row of the headers (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed)
   * @param lastCol - Last column (0-indexed)
   * @throws If the name or the range is invalid, or the range has only one row
   * @example
   * pivotTable.setDataSource('Data', 0, 0, rows.length, 3);
   */
  setDataSource(
    sheetName: string,
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
  ): this;
  setDataSource(source: string, ...range: [] | [number, number, number, number]): this {
    if (range.length === 0) this._native.setDataSource(source);
    else this._native.setDataSourceRange(source, ...range);
    return this;
  }

  /**
   * Set the names in the header row of the source data.
   *
   * They are needed if the source worksheet is in constant or low memory mode, where the headers
   * can't be read back. They must be the texts of the headers, which isn't checked in these modes.
   * For other worksheets saving fails if they differ.
   * @param names - Name of each source column
   * @throws If there are no names, or one is empty or used twice, also in another case
   * @example
   * const headers = ['Region', 'Item', 'Volume', 'Month'];
   * workbook.addWorksheetWithConstantMemory('Data').writeRow(0, 0, headers);
   * pivotTable.setDataSource('Data!A1:D9').setFieldNames(headers);
   */
  setFieldNames(names: string[]): this {
    this._native.setFieldNames(names);
    return this;
  }

  /**
   * Show the values of a field as labels on the left. A second row field is nested under the first.
   * @param name - Header of the column in the source data, in the same upper and lower case
   * @throws If the field is already a row, column or filter field
   */
  addRowField(name: string): this {
    this._native.addRowField(name);
    return this;
  }

  /**
   * Show the values of a field as labels at the top. A second column field is nested under the first.
   * @param name - Header of the column in the source data, in the same upper and lower case
   * @throws If the field is already a row, column or filter field
   */
  addColumnField(name: string): this {
    this._native.addColumnField(name);
    return this;
  }

  /**
   * Add a filter for a field, which shows all values at first. The filters are above the rest of the
   * pivot table, one in each row, with an empty row below.
   * @param name - Header of the column in the source data, in the same upper and lower case
   * @throws If the field is already a row, column or filter field
   */
  addFilterField(name: string): this {
    this._native.addFilterField(name);
    return this;
  }

  /**
   * Summarize the values of a field. Several value fields are shown side by side, and can use the
   * same source column. It can be a row, column or filter field as well.
   * @param valueField - Value field, of which the pivot table keeps a copy
   * @throws If its custom name is the name of another value field
   * @example
   * pivotTable
   *   .addValueField(new PivotTableValueField('Volume'))
   *   .addValueField(new PivotTableValueField('Volume').setFunction('count'));
   */
  addValueField(valueField: PivotTableValueField): this {
    this._native.addValueField(valueField._native);
    return this;
  }

  /**
   * Set the layout
   * @param layout - `compact` by default
   */
  setLayout(layout: PivotTableLayout): this {
    this._native.setLayout(layout);
    return this;
  }

  /**
   * Set the style
   * @param style - `light16` by default, as in Excel
   * @example
   * pivotTable.setStyle('medium9');
   */
  setStyle(style: PivotTableStyle): this {
    this._native.setStyle(style);
    return this;
  }

  /**
   * Show the grand totals of the rows, in the last column
   * @param enable - On by default
   */
  setRowGrandTotals(enable: boolean): this {
    this._native.setRowGrandTotals(enable);
    return this;
  }

  /**
   * Show the grand totals of the columns, in the last row
   * @param enable - On by default
   */
  setColumnGrandTotals(enable: boolean): this {
    this._native.setColumnGrandTotals(enable);
    return this;
  }
}
