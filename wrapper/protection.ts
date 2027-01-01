// Worksheet protection.

import { RuscProtectionOptions } from './native.ts';

/**
 * Protection Options for worksheet protection
 * Configure granular permissions for protected worksheets
 *
 * @example
 * const options = new ProtectionOptions()
 *   .setInsertRows(true)
 *   .setInsertColumns(true)
 *   .setFormatCells(false);
 * worksheet.protectWithOptions(options);
 */
export class ProtectionOptions {
  /** Internal native binding */
  _native: RuscProtectionOptions;

  /** Create a new ProtectionOptions with default settings */
  constructor() {
    this._native = new RuscProtectionOptions();
  }

  /**
   * Allow or prevent selecting locked cells (default: true)
   * @param allow - true to allow, false to prevent
   */
  setSelectLockedCells(allow: boolean): this {
    this._native.setSelectLockedCells(allow);
    return this;
  }

  /**
   * Allow or prevent selecting unlocked cells (default: true)
   * @param allow - true to allow, false to prevent
   */
  setSelectUnlockedCells(allow: boolean): this {
    this._native.setSelectUnlockedCells(allow);
    return this;
  }

  /**
   * Allow or prevent formatting cells (default: false)
   * @param allow - true to allow, false to prevent
   */
  setFormatCells(allow: boolean): this {
    this._native.setFormatCells(allow);
    return this;
  }

  /**
   * Allow or prevent formatting columns (default: false)
   * @param allow - true to allow, false to prevent
   */
  setFormatColumns(allow: boolean): this {
    this._native.setFormatColumns(allow);
    return this;
  }

  /**
   * Allow or prevent formatting rows (default: false)
   * @param allow - true to allow, false to prevent
   */
  setFormatRows(allow: boolean): this {
    this._native.setFormatRows(allow);
    return this;
  }

  /**
   * Allow or prevent inserting columns (default: false)
   * @param allow - true to allow, false to prevent
   */
  setInsertColumns(allow: boolean): this {
    this._native.setInsertColumns(allow);
    return this;
  }

  /**
   * Allow or prevent inserting rows (default: false)
   * @param allow - true to allow, false to prevent
   */
  setInsertRows(allow: boolean): this {
    this._native.setInsertRows(allow);
    return this;
  }

  /**
   * Allow or prevent inserting hyperlinks (default: false)
   * @param allow - true to allow, false to prevent
   */
  setInsertLinks(allow: boolean): this {
    this._native.setInsertLinks(allow);
    return this;
  }

  /**
   * Allow or prevent deleting columns (default: false)
   * @param allow - true to allow, false to prevent
   */
  setDeleteColumns(allow: boolean): this {
    this._native.setDeleteColumns(allow);
    return this;
  }

  /**
   * Allow or prevent deleting rows (default: false)
   * @param allow - true to allow, false to prevent
   */
  setDeleteRows(allow: boolean): this {
    this._native.setDeleteRows(allow);
    return this;
  }

  /**
   * Allow or prevent sorting data (default: false)
   * @param allow - true to allow, false to prevent
   */
  setSort(allow: boolean): this {
    this._native.setSort(allow);
    return this;
  }

  /**
   * Allow or prevent using autofilters (default: false)
   * @param allow - true to allow, false to prevent
   */
  setUseAutofilter(allow: boolean): this {
    this._native.setUseAutofilter(allow);
    return this;
  }

  /**
   * Allow or prevent using pivot tables (default: false)
   * @param allow - true to allow, false to prevent
   */
  setUsePivotTables(allow: boolean): this {
    this._native.setUsePivotTables(allow);
    return this;
  }

  /**
   * Allow or prevent editing scenarios (default: false)
   * @param allow - true to allow, false to prevent
   */
  setEditScenarios(allow: boolean): this {
    this._native.setEditScenarios(allow);
    return this;
  }

  /**
   * Allow or prevent editing objects like images (default: false)
   *
   * In a chartsheet it is the other way round, as in Excel's dialog there: true protects the
   * objects, such as text boxes on the chart.
   * @param allow - true to allow, false to prevent
   */
  setEditObjects(allow: boolean): this {
    this._native.setEditObjects(allow);
    return this;
  }

  /**
   * Protect the contents of a chartsheet, which are the chart and its data (default: true).
   * Worksheets ignore it.
   * @param protect - true to protect the contents, false to allow changes
   */
  setContents(protect: boolean): this {
    this._native.setContents(protect);
    return this;
  }
}

/** Options of {@link Worksheet.unprotectRange}. */
export interface UnprotectRangeOptions {
  /** Name of the range, unique in the worksheet (default: `Range1`, `Range2`, etc.) */
  name?: string;
  /** Password that users need to edit the range (default: none) */
  password?: string;
}
