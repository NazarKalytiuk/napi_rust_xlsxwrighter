// Sparklines.

import { RuscSparkline } from './native.ts';
import type { EmptyCells } from './types.ts';

/**
 * Sparkline class for creating Excel sparklines
 *
 * @example
 * const sparkline = new Sparkline();
 * sparkline.setRange('Sheet1!A1:E1')
 *          .setType('column')
 *          .setStyle(12);
 * worksheet.addSparkline(0, 5, sparkline);
 */
export class Sparkline {
  /** Internal native binding */
  _native: RuscSparkline;

  /** Create a new sparkline */
  constructor() {
    this._native = RuscSparkline.new();
  }

  /**
   * Set the data range for the sparkline
   * @param range - Range string (e.g., 'Sheet1!A1:E1', 'A1:E1' or '$A$1:$E$1'); a range
   *   without a sheet name refers to the worksheet the sparkline is added to
   */
  setRange(range: string): this;
  /**
   * Set the data range for the sparkline by its position
   * @param sheetName - Worksheet name, without quotes
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed)
   * @param lastCol - Last column (0-indexed)
   * @example
   * sparkline.setRange('Sheet1', 0, 0, 0, 4);
   */
  setRange(
    sheetName: string,
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
  ): this;
  setRange(source: string, ...range: [] | [number, number, number, number]): this {
    if (range.length === 0) this._native.setRange(source);
    else this._native.setRangeCells(source, ...range);
    return this;
  }

  /**
   * Set the dates of the values, so that the points are as far apart as their dates
   * @param range - Range of one row or one column, with as many cells as the sparkline has
   *   points. Without a sheet name it refers to the worksheet the sparkline is added to.
   * @throws If the range is invalid or has several rows and columns
   * @example
   * new Sparkline().setRange('A2:E2').setDateRange('A1:E1');
   */
  setDateRange(range: string): this;
  /**
   * Set the dates of the values by their position
   * @param sheetName - Worksheet name, without quotes
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed)
   * @param lastCol - Last column (0-indexed)
   */
  setDateRange(
    sheetName: string,
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
  ): this;
  setDateRange(source: string, ...range: [] | [number, number, number, number]): this {
    if (range.length === 0) this._native.setDateRange(source);
    else this._native.setDateRangeCells(source, ...range);
    return this;
  }

  /**
   * Let each sparkline of a group show a column of the data range instead of a row, for
   * {@link Worksheet.addSparklineGroup}
   * @param enable - Off by default
   * @example
   * // B10 shows B2:B9, C10 shows C2:C9 and D10 shows D2:D9
   * const sparkline = new Sparkline().setRange('B2:D9').setColumnOrder(true);
   * worksheet.addSparklineGroup(9, 1, 9, 3, sparkline);
   */
  setColumnOrder(enable: boolean): this {
    this._native.setColumnOrder(enable);
    return this;
  }

  /**
   * Set the type of sparkline
   * @param type - Sparkline type: 'line', 'column', or 'winLose'
   */
  setType(type: 'line' | 'column' | 'winLose'): this {
    this._native.setType(type);
    return this;
  }

  /**
   * Show markers for the highest point
   * @param enable - Enable high point marker
   */
  showHighPoint(enable: boolean): this {
    this._native.showHighPoint(enable);
    return this;
  }

  /**
   * Show markers for the lowest point
   * @param enable - Enable low point marker
   */
  showLowPoint(enable: boolean): this {
    this._native.showLowPoint(enable);
    return this;
  }

  /**
   * Show markers for the first point
   * @param enable - Enable first point marker
   */
  showFirstPoint(enable: boolean): this {
    this._native.showFirstPoint(enable);
    return this;
  }

  /**
   * Show markers for the last point
   * @param enable - Enable last point marker
   */
  showLastPoint(enable: boolean): this {
    this._native.showLastPoint(enable);
    return this;
  }

  /**
   * Show markers for negative points
   * @param enable - Enable negative point markers
   */
  showNegativePoints(enable: boolean): this {
    this._native.showNegativePoints(enable);
    return this;
  }

  /**
   * Show markers for all points
   * @param enable - Enable all point markers
   */
  showMarkers(enable: boolean): this {
    this._native.showMarkers(enable);
    return this;
  }

  /**
   * Show the horizontal axis
   * @param enable - Enable axis display
   */
  showAxis(enable: boolean): this {
    this._native.showAxis(enable);
    return this;
  }

  /**
   * Show data from hidden rows/columns
   * @param enable - Enable hidden data display
   */
  showHiddenData(enable: boolean): this {
    this._native.showHiddenData(enable);
    return this;
  }

  /**
   * Display sparkline right to left
   * @param enable - Enable right-to-left direction
   */
  setRightToLeft(enable: boolean): this {
    this._native.setRightToLeft(enable);
    return this;
  }

  /**
   * Set the color of the sparkline
   * @param color - {@link Color}, e.g. '#FF0000' or 'red'
   */
  setSparklineColor(color: string): this {
    this._native.setSparklineColor(color);
    return this;
  }

  /**
   * Set the color of the high point marker
   * @param color - {@link Color}, e.g. '#00FF00' or 'red'
   */
  setHighPointColor(color: string): this {
    this._native.setHighPointColor(color);
    return this;
  }

  /**
   * Set the color of the low point marker
   * @param color - {@link Color}, e.g. '#FF0000' or 'red'
   */
  setLowPointColor(color: string): this {
    this._native.setLowPointColor(color);
    return this;
  }

  /**
   * Set the color of the first point marker
   * @param color - {@link Color}, e.g. '#0000FF' or 'red'
   */
  setFirstPointColor(color: string): this {
    this._native.setFirstPointColor(color);
    return this;
  }

  /**
   * Set the color of the last point marker
   * @param color - {@link Color}, e.g. '#0000FF' or 'red'
   */
  setLastPointColor(color: string): this {
    this._native.setLastPointColor(color);
    return this;
  }

  /**
   * Set the color of negative point markers
   * @param color - {@link Color}, e.g. '#FFA500' or 'red'
   */
  setNegativePointsColor(color: string): this {
    this._native.setNegativePointsColor(color);
    return this;
  }

  /**
   * Set the color of all point markers
   * @param color - {@link Color}, e.g. '#000000' or 'red'
   */
  setMarkersColor(color: string): this {
    this._native.setMarkersColor(color);
    return this;
  }

  /**
   * Set the line weight/width
   * @param weight - Line weight in points, from 0 to 1584 (default: 0.75)
   */
  setLineWeight(weight: number): this {
    this._native.setLineWeight(weight);
    return this;
  }

  /**
   * Set the custom maximum value for vertical axis
   * @param max - Maximum value (a finite number)
   */
  setCustomMax(max: number): this {
    this._native.setCustomMax(max);
    return this;
  }

  /**
   * Set the custom minimum value for vertical axis
   * @param min - Minimum value (a finite number)
   */
  setCustomMin(min: number): this {
    this._native.setCustomMin(min);
    return this;
  }

  /**
   * Set maximum value based on group maximum
   * @param enable - Use group maximum
   */
  setGroupMax(enable: boolean): this {
    this._native.setGroupMax(enable);
    return this;
  }

  /**
   * Set minimum value based on group minimum
   * @param enable - Use group minimum
   */
  setGroupMin(enable: boolean): this {
    this._native.setGroupMin(enable);
    return this;
  }

  /**
   * Set a predefined style
   * @param style - Style number, a whole number from 1 to 36
   */
  setStyle(style: number): this {
    this._native.setStyle(style);
    return this;
  }

  /**
   * Set how empty cells are displayed
   * @param option - Display option: 'gaps', 'zero', or 'connected'
   */
  showEmptyCellsAs(option: EmptyCells): this {
    this._native.showEmptyCellsAs(option);
    return this;
  }
}
