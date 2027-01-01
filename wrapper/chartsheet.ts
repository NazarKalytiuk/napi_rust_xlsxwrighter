// Chartsheets.

import type { Chart } from './chart.ts';
import { Sheet } from './sheet.ts';

/**
 * A sheet that only has a chart, which fills it, from {@link Workbook.addChartsheet}
 *
 * It has the methods of a {@link Worksheet} for the tab, the zoom, the printed page and the
 * protection, but no cells.
 *
 * @example
 * const chart = new Chart('column').pushSeries(
 *   new ChartSeries().setValues('Sheet1!$B$2:$B$7'),
 * );
 * workbook.addChartsheet('Sales chart').insertChart(chart).setZoomToFit(true);
 */
export class Chartsheet extends Sheet {
  /**
   * Set the chart. A chartsheet must have one when the workbook is saved; a second call replaces
   * the first one.
   * @param chart - Chart, of which the chartsheet keeps a copy. Its size and position aren't used.
   * @throws If the chart is incomplete, for example if it has no series
   * @example
   * workbook.addChartsheet().insertChart(chart);
   */
  insertChart(chart: Chart): this {
    this._native.insertChart(0, 0, chart._native);
    return this;
  }

  /**
   * Fit the chart to the window, also when the window is resized, instead of a fixed
   * {@link setZoom}
   * @param enable - Off by default
   * @example
   * chartsheet.setZoomToFit(true);
   */
  setZoomToFit(enable: boolean): this {
    this._native.setZoomToFit(enable);
    return this;
  }
}
