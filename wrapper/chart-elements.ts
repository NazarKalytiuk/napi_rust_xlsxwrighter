// The title, legend, data table and areas of a chart.

import type { ChartFont, ChartFormatLike, ChartLayout } from './chart-format.ts';
import { type RuscChart, RuscChartDataTable } from './native.ts';

/**
 * Where the legend of a chart is. `right` is the default.
 */
export type ChartLegendPosition = 'right' | 'left' | 'top' | 'bottom' | 'topRight';

/**
 * Legend of a chart, from {@link Chart.legend}. It names the series and their trendlines, or the
 * points in a pie or doughnut chart.
 *
 * @example
 * chart
 *   .legend()
 *   .setPosition('bottom')
 *   .setFont(new ChartFont().setSize(9))
 *   .setFormat(new ChartSolidFill().setColor('#F2F2F2'));
 */
export class ChartLegend {
  /** Internal native binding of the chart */
  _native: RuscChart;

  /** @internal */
  constructor(nativeChart: RuscChart) {
    this._native = nativeChart;
  }

  /**
   * Hide the legend. It can't be shown again.
   */
  setHidden(): this {
    this._native.setLegendHidden();
    return this;
  }

  /**
   * Set the position of the legend
   * @param position - Side or corner of the chart
   * @example
   * chart.legend().setPosition('top');
   */
  setPosition(position: ChartLegendPosition): this {
    this._native.setLegendPosition(position);
    return this;
  }

  /**
   * Let the legend overlap the plot area, instead of making room for it
   * @param enable - True to overlap; off by default. A legend that overlaps can't have a format:
   *   the chart throws when it is inserted, because of an error in `rust_xlsxwriter`.
   */
  setOverlay(enable: boolean): this {
    this._native.setLegendOverlay(enable);
    return this;
  }

  /**
   * Set the position and size of the legend, instead of {@link setPosition}. The chart keeps a
   * copy of `layout`.
   * @param layout - Layout; a new `ChartLayout` leaves the position and size to Excel
   * @example
   * chart.legend().setLayout(new ChartLayout().setOffset(0.8, 0.1).setDimensions(0.2, 0.3));
   */
  setLayout(layout: ChartLayout): this {
    this._native.setLegendLayout(layout._native);
    return this;
  }

  /**
   * Set the fill and border of the legend. The chart keeps a copy of `format`.
   * @param format - Chart format, or one line or fill. See {@link setOverlay}.
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setLegendFormat(format._native);
    return this;
  }

  /**
   * Set the font of the legend. The chart keeps a copy of `font`.
   * @param font - Chart font
   */
  setFont(font: ChartFont): this {
    this._native.setLegendFont(font._native);
    return this;
  }

  /**
   * Leave entries out of the legend. The series or points are still in the chart.
   * @param entries - Numbers of the entries, from 0; they replace those of an earlier call, and an
   *   empty array shows all entries again. A pie or doughnut chart has an entry for each point,
   *   and so has a chart whose only series has formats for its points. Others have one for each
   *   series: first those on the primary axis, then those on the secondary axis, and then those
   *   of a combined chart in the same order. The trendlines follow after all series.
   * @throws If a number isn't a whole number from 0. An entry that doesn't exist throws when the
   *   chart is inserted, and so do entries together with {@link ChartSeries.deleteFromLegend}.
   * @example
   * chart.legend().deleteEntries([0, 2]);
   */
  deleteEntries(entries: number[]): this {
    this._native.deleteLegendEntries(entries);
    return this;
  }
}

/**
 * Table with the values of a chart, for {@link Chart.setDataTable}. It has all borders and no
 * legend keys by default.
 *
 * @example
 * chart.setDataTable(
 *   new ChartDataTable()
 *     .showVerticalBorders(false)
 *     .showLegendKeys(true)
 *     .setFont(new ChartFont().setSize(8))
 * );
 */
export class ChartDataTable {
  /** Internal native binding */
  _native: RuscChartDataTable;

  constructor() {
    this._native = new RuscChartDataTable();
  }

  /**
   * Show the horizontal borders between the cells
   * @param enable - False to hide them; on by default
   */
  showHorizontalBorders(enable: boolean): this {
    this._native.showHorizontalBorders(enable);
    return this;
  }

  /**
   * Show the vertical borders between the cells
   * @param enable - False to hide them; on by default
   */
  showVerticalBorders(enable: boolean): this {
    this._native.showVerticalBorders(enable);
    return this;
  }

  /**
   * Show the border around the table
   * @param enable - False to hide it; on by default
   */
  showOutlineBorders(enable: boolean): this {
    this._native.showOutlineBorders(enable);
    return this;
  }

  /**
   * Show the legend keys next to the names of the series, as in a legend
   * @param enable - True to show them; off by default
   */
  showLegendKeys(enable: boolean): this {
    this._native.showLegendKeys(enable);
    return this;
  }

  /**
   * Set the fill and the lines of the table. The table keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the font of the table. The table keeps a copy of `font`.
   * @param font - Chart font
   */
  setFont(font: ChartFont): this {
    this._native.setFont(font._native);
    return this;
  }
}

/**
 * Title of a chart, from {@link Chart.title}. Excel shows the font, position and overlap
 * only for a title with a name, and the format also for the title that it adds itself.
 *
 * @example
 * chart
 *   .title()
 *   .setName('Quarterly revenue')
 *   .setFont(new ChartFont().setSize(18).setColor('theme:4:0'))
 *   .setFormat(new ChartSolidFill().setColor('#F2F2F2'));
 */
export class ChartTitle {
  /** Internal native binding of the chart */
  _native: RuscChart;

  /** @internal */
  constructor(nativeChart: RuscChart) {
    this._native = nativeChart;
  }

  /**
   * Set the text of the title, or the cell to take it from
   * @param name - Title text or a cell reference such as `'=Sheet1!$A$1'`; an empty
   *   string removes the title
   * @throws If the reference is invalid, or if it would replace a text. Clear the text first,
   *   with `setName('')`.
   */
  setName(name: string): this {
    this._native.setTitleName(name);
    return this;
  }

  /**
   * Hide the title, also the one that Excel adds to a chart with one series. It stays
   * hidden if a name is set later.
   */
  setHidden(): this {
    this._native.setTitleHidden();
    return this;
  }

  /**
   * Set the fill and border of the title. The chart keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setTitleFormat(format._native);
    return this;
  }

  /**
   * Set the font of the title. The chart keeps a copy of `font`.
   * @param font - Chart font
   */
  setFont(font: ChartFont): this {
    this._native.setTitleFont(font._native);
    return this;
  }

  /**
   * Set the position of the title. The chart keeps a copy of `layout`.
   * @param layout - Layout with an offset; a new `ChartLayout` leaves the position to Excel
   * @throws If the layout has dimensions: the size of a title follows from its text
   * @example
   * chart.title().setLayout(new ChartLayout().setOffset(0.05, 0.02));
   */
  setLayout(layout: ChartLayout): this {
    this._native.setTitleLayout(layout._native);
    return this;
  }

  /**
   * Let the title overlap the plot area, instead of making room for it
   * @param enable - True to overlap; off by default
   */
  setOverlay(enable: boolean): this {
    this._native.setTitleOverlay(enable);
    return this;
  }
}

/**
 * Area behind all elements of a chart, from {@link Chart.chartArea}
 *
 * @example
 * chart.chartArea().setFormat(new ChartFormat().setNoFill().setNoBorder());
 */
export class ChartArea {
  /** Internal native binding of the chart */
  _native: RuscChart;

  /** @internal */
  constructor(nativeChart: RuscChart) {
    this._native = nativeChart;
  }

  /**
   * Set the fill and border of the chart area. The chart keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setChartAreaFormat(format._native);
    return this;
  }
}

/**
 * Area between the axes where a chart draws its data, from {@link Chart.plotArea}
 *
 * @example
 * chart
 *   .plotArea()
 *   .setFormat(new ChartSolidFill().setColor('#FFFFB3'))
 *   .setLayout(new ChartLayout().setOffset(0.2, 0.3).setDimensions(0.7, 0.5));
 */
export class ChartPlotArea {
  /** Internal native binding of the chart */
  _native: RuscChart;

  /** @internal */
  constructor(nativeChart: RuscChart) {
    this._native = nativeChart;
  }

  /**
   * Set the fill and border of the plot area. The chart keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setPlotAreaFormat(format._native);
    return this;
  }

  /**
   * Set the position and size of the plot area. The chart keeps a copy of `layout`.
   * @param layout - Layout; a new `ChartLayout` leaves the position and size to Excel
   */
  setLayout(layout: ChartLayout): this {
    this._native.setPlotAreaLayout(layout._native);
    return this;
  }
}
