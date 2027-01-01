// Charts.

import { ChartAxis } from './chart-axis.ts';
import {
  ChartArea,
  type ChartDataTable,
  ChartLegend,
  ChartPlotArea,
  ChartTitle,
} from './chart-elements.ts';
import type { ChartFormatLike } from './chart-format.ts';
import type { ChartSeries } from './chart-series.ts';
import { RuscChart } from './native.ts';
import type { EmptyCells, ObjectMovement } from './types.ts';

/** Chart type options */
export type ChartType =
  | 'area'
  | 'areaStacked'
  | 'area_stacked'
  | 'areaPercentStacked'
  | 'area_percent_stacked'
  | 'bar'
  | 'barStacked'
  | 'bar_stacked'
  | 'barPercentStacked'
  | 'bar_percent_stacked'
  | 'column'
  | 'columnStacked'
  | 'column_stacked'
  | 'columnPercentStacked'
  | 'column_percent_stacked'
  | 'doughnut'
  | 'line'
  | 'lineStacked'
  | 'line_stacked'
  | 'linePercentStacked'
  | 'line_percent_stacked'
  | 'pie'
  | 'radar'
  | 'radarWithMarkers'
  | 'radar_with_markers'
  | 'radarFilled'
  | 'radar_filled'
  | 'scatter'
  | 'scatterStraight'
  | 'scatter_straight'
  | 'scatterStraightWithMarkers'
  | 'scatter_straight_with_markers'
  | 'scatterSmooth'
  | 'scatter_smooth'
  | 'scatterSmoothWithMarkers'
  | 'scatter_smooth_with_markers'
  | 'stock';

/** Chart series configuration options */
export interface ChartSeriesOptions {
  /** Data values range (e.g., 'Sheet1!$B$2:$B$7') */
  values: string;
  /** Category labels range (optional, e.g., 'Sheet1!$A$2:$A$7') */
  categories?: string;
  /** Series name (optional, e.g., 'Sales Q1' or 'Sheet1!$B$1') */
  name?: string;
}

/**
 * Chart class for creating Excel charts
 *
 * @example
 * const chart = new Chart('column');
 * chart.addSeries({
 *   categories: 'Sheet1!$A$2:$A$7',
 *   values: 'Sheet1!$B$2:$B$7',
 *   name: 'Q1 Sales'
 * });
 * chart.setTitle('Sales Report');
 * chart.setXAxisName('Month');
 * chart.setYAxisName('Revenue');
 * chart.setStyle(11);
 * worksheet.insertChart(0, 2, chart);
 *
 * @example
 * // Elements of the chart have their own settings, and the calls can be chained
 * chart.title().setFont(new ChartFont().setSize(18)).setOverlay(true);
 */
export class Chart {
  /** Internal native binding */
  _native: RuscChart;

  /**
   * Create a new chart
   * @param chartType - Type of chart to create
   * @example
   * const chart = new Chart('column');
   * const pieChart = new Chart('pie');
   * const lineChart = new Chart('line');
   */
  constructor(chartType: ChartType) {
    this._native = new RuscChart(chartType);
  }

  /**
   * Add a data series with values, categories and a name: a short form of
   * {@link pushSeries}, which has all settings and checks the ranges. An invalid range here
   * only fails when the chart is inserted or the workbook is saved.
   *
   * Categories with several levels are a range of several columns, such as `Sheet1!$A$2:$B$7`.
   * Each row of it must have a cell in the worksheet when the workbook is saved, or the save
   * fails and the workbook can't be used any more. If a row is empty, write any cell in it, in
   * any column. In constant and low memory mode also write a cell below the range before saving.
   * @see https://github.com/jmcnamara/rust_xlsxwriter/issues/267
   * @param options - Series configuration options
   * @example
   * chart.addSeries({
   *   categories: 'Sheet1!$A$2:$A$7',
   *   values: 'Sheet1!$B$2:$B$7',
   *   name: 'Sales'
   * });
   */
  addSeries(options: ChartSeriesOptions): void {
    const { categories, values, name } = options;
    return this._native.addSeries(categories || null, values, name || null);
  }

  /**
   * Add a data series with markers, points, data labels and other settings. The chart keeps a
   * copy of `series`.
   * @param series - Chart series with values
   * @throws If the series has no values, or settings that a chart of this type can't have and
   *   with which Excel couldn't open the file: see {@link ChartSeries}
   * @example
   * chart.pushSeries(
   *   new ChartSeries()
   *     .setValues('Sheet1!$B$2:$B$7')
   *     .setFormat(new ChartSolidFill().setColor('#4C9900'))
   *     .setDataLabel(new ChartDataLabel().showValue())
   * );
   */
  pushSeries(series: ChartSeries): this {
    this._native.pushSeries(series._native);
    return this;
  }

  /**
   * Set the chart title
   * @param title - Chart title text
   * @example
   * chart.setTitle('Q1 Sales Results');
   */
  setTitle(title: string): this {
    this._native.setTitle(title);
    return this;
  }

  /**
   * Set the X-axis label
   * @param name - X-axis label text
   * @example
   * chart.setXAxisName('Month');
   */
  setXAxisName(name: string): this {
    this._native.setXAxisName(name);
    return this;
  }

  /**
   * Set the Y-axis label
   * @param name - Y-axis label text
   * @example
   * chart.setYAxisName('Revenue ($)');
   */
  setYAxisName(name: string): this {
    this._native.setYAxisName(name);
    return this;
  }

  /**
   * Set the chart style (1-48)
   * @param style - Excel chart style number, a whole number from 1 to 48
   * @example
   * chart.setStyle(11); // Apply Excel style 11
   */
  setStyle(style: number): this {
    this._native.setStyle(style);
    return this;
  }

  /**
   * Hide the chart legend, the same as `legend().setHidden()`
   * @example
   * chart.setLegendHidden();
   */
  setLegendHidden(): this {
    this._native.setLegendHidden();
    return this;
  }

  /**
   * Get the chart title, to set its text, font, format and position
   * @example
   * chart.title().setName('Sales').setFont(new ChartFont().setSize(18));
   */
  title(): ChartTitle {
    return new ChartTitle(this._native);
  }

  /**
   * Get the legend, to set its position, font and format, or to leave entries out of it
   * @example
   * chart.legend().setPosition('bottom').setFont(new ChartFont().setBold());
   */
  legend(): ChartLegend {
    return new ChartLegend(this._native);
  }

  /**
   * Get the chart area, the background of the whole chart, to set its format
   * @example
   * chart.chartArea().setFormat(new ChartSolidFill().setColor('#F2F2F2'));
   */
  chartArea(): ChartArea {
    return new ChartArea(this._native);
  }

  /**
   * Get the plot area, where the data is drawn, to set its format, position and size
   * @example
   * chart.plotArea().setFormat(new ChartSolidFill().setColor('#FFFFB3'));
   */
  plotArea(): ChartPlotArea {
    return new ChartPlotArea(this._native);
  }

  /**
   * Get the X axis, to set its title, scale, labels and format. It is the horizontal axis, also
   * in bar charts, where it has the values. Pie and doughnut charts have no axes, so the methods
   * of an axis throw there.
   * @example
   * chart.xAxis().setName('Month').setLabelPosition('low');
   */
  xAxis(): ChartAxis {
    return new ChartAxis(this._native, 'x');
  }

  /**
   * Get the Y axis, to set its title, scale, labels and format. It is the vertical axis, also in
   * bar charts, where it has the categories.
   * @example
   * chart.yAxis().setMin(0).setMax(100).setMajorUnit(25);
   */
  yAxis(): ChartAxis {
    return new ChartAxis(this._native, 'y');
  }

  /**
   * Get the secondary X axis. The secondary axes are for the series with
   * {@link ChartSeries.setSecondaryAxis}, and their settings are ignored without one. The one
   * with the categories is hidden and has no labels by default, except in radar charts.
   * @example
   * chart.x2Axis().setHidden(false).setLabelPosition('nextTo');
   */
  x2Axis(): ChartAxis {
    return new ChartAxis(this._native, 'x2');
  }

  /**
   * Get the secondary Y axis, which is on the right. See {@link x2Axis}.
   * @example
   * chart.pushSeries(new ChartSeries().setValues('Sheet1!$C$2:$C$7').setSecondaryAxis(true));
   * chart.y2Axis().setName('Share').setNumFormat('0%');
   */
  y2Axis(): ChartAxis {
    return new ChartAxis(this._native, 'y2');
  }

  /**
   * Combine this chart with a second one of another type, such as columns with a line. The
   * chart keeps a copy, so the second chart has to be complete, and isn't inserted itself.
   *
   * Only these parts of the second chart are used: its series, and the settings of its type,
   * which are the up-down bars, high-low lines, drop lines, rotation and hole size. Its title,
   * legend, axes, data table, style, size and other settings are ignored: set them on this
   * chart. Its series follow those of this chart in the order of the legend.
   *
   * Excel can plot one area, one column, one line or stock, and one scatter chart on the same
   * axes, or a pie and a doughnut chart. For other types, and for two charts of the same type,
   * call {@link ChartSeries.setSecondaryAxis} for all series of the second chart. The secondary
   * axes belong to this chart as well. If one chart is a bar chart and the other one isn't, or
   * if the second one is a scatter chart, they only have settings that all axes have. With a bar
   * chart, the secondary axis that is hidden by default is the one with the values.
   * @param chart - Second chart, with at least one series
   * @throws If Excel can't combine the charts; if this chart is a scatter chart, or a pie or
   *   doughnut chart and the second one isn't; if one of them is already combined; or if a series
   *   or trendline of the second chart uses {@link ChartSeries.deleteFromLegend}, for which there
   *   is {@link ChartLegend.deleteEntries}. Series that are added to this chart later are checked
   *   when it is inserted.
   * @example
   * const columns = new Chart('column').pushSeries(
   *   new ChartSeries().setName('Sales').setValues('Sheet1!$B$2:$B$7')
   * );
   * const line = new Chart('line').pushSeries(
   *   new ChartSeries().setName('Share').setValues('Sheet1!$C$2:$C$7').setSecondaryAxis(true)
   * );
   * columns.combine(line);
   * columns.y2Axis().setNumFormat('0%');
   * worksheet.insertChart(0, 4, columns);
   */
  combine(chart: Chart): this {
    if (chart._native === this._native) {
      throw Object.assign(new Error("A chart can't be combined with itself"), {
        code: 'InvalidArg',
      });
    }
    this._native.combine(chart._native);
    return this;
  }

  /**
   * Show a table with the values below the plot area. The chart keeps a copy of `table`.
   * @param table - Data table
   * @throws If this isn't an area, bar, column, line or stock chart. A chart that is combined
   *   with one of another type can't have a data table either, and throws when it is inserted.
   * @example
   * chart.setDataTable(new ChartDataTable().showLegendKeys(true));
   */
  setDataTable(table: ChartDataTable): this {
    this._native.setDataTable(table._native);
    return this;
  }

  /**
   * Set the width of the chart
   * @param width - Width in pixels, 480 by default. {@link setScaleWidth} multiplies it, in any
   *   order of the calls.
   * @example
   * chart.setWidth(640).setHeight(360);
   */
  setWidth(width: number): this {
    this._native.setWidth(width);
    return this;
  }

  /**
   * Set the height of the chart
   * @param height - Height in pixels, 288 by default. {@link setScaleHeight} multiplies it.
   */
  setHeight(height: number): this {
    this._native.setHeight(height);
    return this;
  }

  /**
   * Scale the width of the chart
   * @param scale - Factor above 0 for the width: 1.5 is 150 %. A later call replaces it.
   * @example
   * chart.setScaleWidth(1.5).setScaleHeight(1.5); // 720 x 432 pixels
   */
  setScaleWidth(scale: number): this {
    this._native.setScaleWidth(scale);
    return this;
  }

  /**
   * Scale the height of the chart
   * @param scale - Factor above 0 for the height
   */
  setScaleHeight(scale: number): this {
    this._native.setScaleHeight(scale);
    return this;
  }

  /**
   * Set the name of the chart, which Excel shows in the Selection Pane and macros use
   * @param name - Name; an empty string goes back to the default one, such as `Chart 1`
   * @example
   * chart.setName('Sales chart');
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /**
   * Set alt text for accessibility
   * @param altText - Description of the chart, with at most 255 characters
   * @throws If the text is longer
   * @example
   * chart.setAltText('Sales grew from 10 in January to 60 in June');
   */
  setAltText(altText: string): this {
    this._native.setAltText(altText);
    return this;
  }

  /**
   * Mark the chart as decorative, so that screen readers skip it
   * @param enable - True to mark it; off by default
   */
  setDecorative(enable: boolean): this {
    this._native.setDecorative(enable);
    return this;
  }

  /**
   * Set how the chart moves and sizes with cells
   * @param option - Movement option; `moveAndSize` by default
   * @example
   * chart.setObjectMovement('moveOnly');
   */
  setObjectMovement(option: ObjectMovement): this {
    this._native.setObjectMovement(option);
    return this;
  }

  /**
   * Rotate a pie or doughnut chart
   * @param rotation - Angle at which the first slice starts, clockwise from the top in whole
   *   degrees from 0 to 360
   * @throws If this is a chart of another type
   * @example
   * new Chart('pie').setRotation(90);
   */
  setRotation(rotation: number): this {
    this._native.setRotation(rotation);
    return this;
  }

  /**
   * Set the size of the hole of a doughnut chart
   * @param holeSize - Diameter in percent of the chart, from 1 to 90; 50 by default
   * @throws If this is a chart of another type
   * @example
   * new Chart('doughnut').setHoleSize(70);
   */
  setHoleSize(holeSize: number): this {
    this._native.setHoleSize(holeSize);
    return this;
  }

  /**
   * Show bars from the first to the last series in a line or stock chart, such as from the
   * opening to the closing price
   * @param enable - True to show them; off by default
   * @throws If this is a chart of another type
   * @example
   * new Chart('line').setUpDownBars(true);
   */
  setUpDownBars(enable: boolean): this {
    this._native.setUpDownBars(enable);
    return this;
  }

  /**
   * Show up-down bars and format those where the last series is above the first one. The chart
   * keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   * @throws If this isn't a line or stock chart
   * @example
   * chart
   *   .setUpBarFormat(new ChartSolidFill().setColor('#00B050'))
   *   .setDownBarFormat(new ChartSolidFill().setColor('#FF0000'));
   */
  setUpBarFormat(format: ChartFormatLike): this {
    this._native.setUpBarFormat(format._native);
    return this;
  }

  /**
   * Show up-down bars and format those where the last series is below the first one. The chart
   * keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   * @throws If this isn't a line or stock chart
   */
  setDownBarFormat(format: ChartFormatLike): this {
    this._native.setDownBarFormat(format._native);
    return this;
  }

  /**
   * Show lines from the highest to the lowest value of each category in a line or stock chart.
   * In a stock chart, only the series on the primary axis get them.
   * @param enable - True to show them; off by default
   * @throws If this is a chart of another type
   * @example
   * new Chart('stock').setHighLowLines(true);
   */
  setHighLowLines(enable: boolean): this {
    this._native.setHighLowLines(enable);
    return this;
  }

  /**
   * Show high-low lines and format them. The chart keeps a copy of `format`.
   * @param format - Chart line, or a format with only a line
   * @throws If the format has a fill, or if this isn't a line or stock chart
   * @example
   * chart.setHighLowLinesFormat(new ChartLine().setColor('gray').setDashType('dash'));
   */
  setHighLowLinesFormat(format: ChartFormatLike): this {
    this._native.setHighLowLinesFormat(format._native);
    return this;
  }

  /**
   * Show lines from the points to the category axis in an area, line or stock chart
   * @param enable - True to show them; off by default
   * @throws If this is a chart of another type
   * @example
   * new Chart('area').setDropLines(true);
   */
  setDropLines(enable: boolean): this {
    this._native.setDropLines(enable);
    return this;
  }

  /**
   * Show drop lines and format them. The chart keeps a copy of `format`.
   * @param format - Chart line, or a format with only a line
   * @throws If the format has a fill, or if this isn't an area, line or stock chart
   * @example
   * chart.setDropLinesFormat(new ChartLine().setColor('silver'));
   */
  setDropLinesFormat(format: ChartFormatLike): this {
    this._native.setDropLinesFormat(format._native);
    return this;
  }

  /**
   * Set how the chart shows empty cells. Without this, Excel uses the default of the type: zeros
   * in stacked area and line charts, and gaps in others.
   * @param option - Display option. `connected` is for line charts that aren't stacked, and stock,
   *   scatter and radar charts; `gaps` isn't for stacked area and line charts. The chart throws
   *   when it is inserted if neither it nor a combined chart can have the option.
   * @example
   * new Chart('line').showEmptyCellsAs('connected');
   */
  showEmptyCellsAs(option: EmptyCells): this {
    this._native.showEmptyCellsAs(option);
    return this;
  }

  /**
   * Show `#N/A` errors as empty cells, see {@link showEmptyCellsAs}. For Excel 365 and later
   * versions; others connect the points next to them.
   */
  showNaAsEmptyCell(): this {
    this._native.showNaAsEmptyCell();
    return this;
  }

  /**
   * Show the data of hidden rows and columns, which a chart leaves out by default
   */
  showHiddenData(): this {
    this._native.showHiddenData();
    return this;
  }

  /**
   * Check the chart before it is inserted. `insertChart()` does the same: some settings can only
   * be checked together with others, when the chart is complete.
   * @throws If the chart has no series, or if its settings don't go together
   * @example
   * chart.validate();
   */
  validate(): this {
    this._native.validate();
    return this;
  }
}
