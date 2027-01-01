// Chart series with their markers, points, data labels, trendlines and error bars.

import type { ChartFont, ChartFormatLike } from './chart-format.ts';
import {
  RuscChartDataLabel,
  RuscChartErrorBars,
  RuscChartMarker,
  RuscChartPoint,
  RuscChartSeries,
  RuscChartTrendline,
} from './native.ts';
import type { Color } from './types.ts';

/** Symbol of a {@link ChartMarker}. */
export type ChartMarkerType =
  | 'square'
  | 'diamond'
  | 'triangle'
  | 'x'
  | 'star'
  | 'shortDash'
  | 'longDash'
  | 'circle'
  | 'plusSign';

/**
 * Position of a {@link ChartDataLabel}, next to or in its point. Which ones there are
 * depends on the type of the chart:
 *
 * - Line, stock and scatter: `center`, `left`, `right`, `above` and `below`
 * - Bar and column: `center`, `insideBase`, `insideEnd` and `outsideEnd`; stacked ones have
 *   no `outsideEnd`
 * - Pie: `center`, `insideEnd`, `outsideEnd` and `bestFit`
 * - Area, doughnut and radar: none
 *
 * `default` leaves the position to Excel, for every type.
 */
export type ChartDataLabelPosition =
  | 'default'
  | 'center'
  | 'right'
  | 'left'
  | 'above'
  | 'below'
  | 'insideBase'
  | 'insideEnd'
  | 'outsideEnd'
  | 'bestFit';

/** What separates the parts of a {@link ChartDataLabel}. */
export type ChartDataLabelSeparator = ',' | ';' | '.' | '\n' | ' ';

/**
 * Series of a chart with all of its settings, for {@link Chart.pushSeries}. It needs
 * {@link setValues}. A chart keeps a copy, so a series can be changed and added again.
 *
 * Ranges are strings such as `'Sheet1!$A$1:$A$5'`: one row or column, with or without `$`
 * and a leading `=`. A worksheet name with spaces or punctuation is quoted, and a quote in
 * it doubled: `"'Sales 2026'!$A$1:$A$5"`. `worksheetRangeAbsolute()` makes such a string
 * from numbers. Several areas, `'=(Sheet1!$A$1:$A$2,Sheet1!$A$4:$A$5)'`, and table columns,
 * `'=Table1[Sales]'`, work too, but programs other than Excel may show no data for them.
 *
 * @example
 * const series = new ChartSeries()
 *   .setName('=Sheet1!$B$1')
 *   .setCategories('Sheet1!$A$2:$A$7')
 *   .setValues('Sheet1!$B$2:$B$7')
 *   .setFormat(new ChartLine().setColor('navy').setWidth(2))
 *   .setMarker(new ChartMarker().setType('circle').setSize(8))
 *   .setDataLabel(new ChartDataLabel().showValue().setPosition('above'));
 * new Chart('line').pushSeries(series);
 */
export class ChartSeries {
  /** Internal native binding */
  _native: RuscChartSeries;

  constructor() {
    this._native = new RuscChartSeries();
  }

  /**
   * Set the values to plot: the Y values of a scatter chart
   * @param range - Range of one row or column
   * @throws If the range is invalid
   * @example
   * series.setValues('Sheet1!$B$2:$B$7');
   * series.setValues(worksheetRangeAbsolute('Sales 2026', 1, 1, 6, 1));
   */
  setValues(range: string): this {
    this._native.setValues(range);
    return this;
  }

  /**
   * Set the categories, which label the values: the X values of a scatter chart, which needs
   * them
   * @param range - Range of one row or column
   * @throws If the range is invalid
   */
  setCategories(range: string): this {
    this._native.setCategories(range);
    return this;
  }

  /**
   * Set the name, which the legend shows. Excel names a series without one `Series1`.
   * @param name - Text, or a reference to the cell with the text such as `'=Sheet1!$B$1'`;
   *   an empty string removes the name. A text with the form of a reference, like
   *   `'Sheet1!B1'`, is one.
   * @throws If the reference is invalid, or if it would replace a text. Clear the text first,
   *   with `setName('')`.
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /**
   * Set the fill and line of the series. The series keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the markers of the points. Only line, scatter, radar and stock charts have markers;
   * other types don't take a series with them. The series keeps a copy of `marker`.
   * @param marker - Marker with a type, or an automatic one or none
   */
  setMarker(marker: ChartMarker): this {
    this._native.setMarker(marker._native);
    return this;
  }

  /**
   * Add data labels to all points. The series keeps a copy of `dataLabel`.
   * @param dataLabel - Data label. A new `ChartDataLabel` shows the value.
   * @throws If the label has a value of its own or is hidden, which is only for
   *   {@link setCustomDataLabels}, or if it would show nothing besides the series name or
   *   legend key
   */
  setDataLabel(dataLabel: ChartDataLabel): this {
    this._native.setDataLabel(dataLabel._native);
    return this;
  }

  /**
   * Set the data labels of single points. The series keeps copies.
   *
   * The points without a custom label, and those with a new and unchanged `ChartDataLabel`,
   * have the one of {@link setDataLabel}, or else a label with the value.
   * @param dataLabels - Labels of the first points, in order, and no more than there are
   *   values. Each needs something to show, or `setHidden()`. A custom label takes nothing
   *   from the one of the series.
   * @example
   * series.setCustomDataLabels([
   *   new ChartDataLabel().setValue('Start'),
   *   new ChartDataLabel(),
   *   new ChartDataLabel().setHidden(),
   *   new ChartDataLabel().setValue('=Sheet1!$C$5'),
   * ]);
   */
  setCustomDataLabels(dataLabels: ChartDataLabel[]): this {
    this._native.setCustomDataLabels(dataLabels.map((dataLabel) => dataLabel._native));
    return this;
  }

  /**
   * Set the formats of single points, such as the slices of a pie. The series keeps copies,
   * in place of earlier points and point colors.
   * @param points - Formats of the first points, in order, and no more than there are values.
   *   A new `ChartPoint` leaves the format of a point unchanged.
   * @example
   * series.setPoints([
   *   new ChartPoint().setFormat(new ChartSolidFill().setColor('green')),
   *   new ChartPoint(),
   *   new ChartPoint().setFormat(new ChartLine().setColor('red')),
   * ]);
   */
  setPoints(points: ChartPoint[]): this {
    this._native.setPoints(points.map((point) => point._native));
    return this;
  }

  /**
   * Set the fill colors of single points: a short form of {@link setPoints}
   * @param colors - Colors of the first points, in order, and no more than there are values
   * @example
   * series.setPointColors(['#FF9900', 'green', 'theme:4:0']);
   */
  setPointColors(colors: Color[]): this {
    this._native.setPointColors(colors);
    return this;
  }

  /**
   * Plot the series on the secondary axis, on the other side of the chart. A chart needs at
   * least one series on the primary axis.
   * @param enable - True for the secondary axis; off by default
   */
  setSecondaryAxis(enable: boolean): this {
    this._native.setSecondaryAxis(enable);
    return this;
  }

  /**
   * Set how far the bars or columns of a category overlap. It counts for all series of the
   * chart, so set it for one of them. A series on the secondary axis can have another one.
   * Other chart types ignore it.
   * @param overlap - Integer percentage from -100 (apart) to 100 (on top of each other)
   */
  setOverlap(overlap: number): this {
    this._native.setOverlap(overlap);
    return this;
  }

  /**
   * Set the gap between the categories of a bar or column chart. It counts for all series of
   * the chart, so set it for one of them. A series on the secondary axis can have another
   * one. Other chart types ignore it.
   * @param gap - Integer percentage of the width of a bar, from 0 to 500; 150 by default
   */
  setGap(gap: number): this {
    this._native.setGap(gap);
    return this;
  }

  /**
   * Smooth the line between the points. Only for line and scatter charts; other types ignore
   * it.
   * @param enable - True for a smooth line; the default depends on the chart type
   */
  setSmooth(enable: boolean): this {
    this._native.setSmooth(enable);
    return this;
  }

  /**
   * Show negative values with a white fill. Only bar and column charts take a series with this
   * setting.
   */
  setInvertIfNegative(): this {
    this._native.setInvertIfNegative();
    return this;
  }

  /**
   * Show negative values with another fill color. Only bar and column charts take a series
   * with this setting, and the series needs a solid fill.
   * @param color - Color name, hex code or theme color
   * @example
   * series
   *   .setFormat(new ChartSolidFill().setColor('green'))
   *   .setInvertIfNegativeColor('red');
   */
  setInvertIfNegativeColor(color: Color): this {
    this._native.setInvertIfNegativeColor(color);
    return this;
  }

  /**
   * Add a trendline, such as a moving average. Area, bar, column, line, stock and scatter charts
   * that aren't stacked take a series with one. The series keeps a copy of `trendline`, in place
   * of an earlier one.
   * @param trendline - Trendline with a type; the type `none` takes the trendline away
   * @throws If the trendline has no type, or settings that its type can't have
   * @example
   * series.setTrendline(new ChartTrendline().setType('linear').displayEquation(true));
   */
  setTrendline(trendline: ChartTrendline): this {
    this._native.setTrendline(trendline._native);
    return this;
  }

  /**
   * Add horizontal error bars. Only bar charts, whose values are horizontal, and scatter charts
   * take a series with them. The series keeps a copy of `errorBars`, in place of earlier ones.
   * @param errorBars - Error bars
   * @example
   * series.setXErrorBars(new ChartErrorBars().setType('fixedValue', 0.5));
   */
  setXErrorBars(errorBars: ChartErrorBars): this {
    this._native.setXErrorBars(errorBars._native);
    return this;
  }

  /**
   * Add vertical error bars. Area, column, line, stock and scatter charts take a series with
   * them, also stacked ones. The series keeps a copy of `errorBars`, in place of earlier ones.
   * @param errorBars - Error bars
   * @example
   * series.setYErrorBars(new ChartErrorBars().setType('percentage', 5));
   */
  setYErrorBars(errorBars: ChartErrorBars): this {
    this._native.setYErrorBars(errorBars._native);
    return this;
  }

  /**
   * Leave the series out of the legend. Its trendline has an entry of its own, see
   * {@link ChartTrendline.deleteFromLegend}. Pie and doughnut charts don't take such a series:
   * their legends have the points. So has the legend of a chart whose only series has
   * {@link setPoints}. In a chart with a secondary axis, add the series on that axis last.
   * @param enable - True to leave it out; off by default
   */
  deleteFromLegend(enable: boolean): this {
    this._native.deleteFromLegend(enable);
    return this;
  }
}

/**
 * Type of a {@link ChartTrendline}:
 * - `none`: no trendline, to take one away from a series
 * - `linear`, `exponential`, `logarithmic` and `power`: a curve of that form
 * - `polynomial`: a curve with an order, from 2 to 6
 * - `movingAverage`: the average of a period, from 2 to 255 values and less than the series has
 */
export type ChartTrendlineType =
  | [type: 'none' | 'linear' | 'exponential' | 'logarithmic' | 'power']
  | [type: 'polynomial', order: number]
  | [type: 'movingAverage', period: number];

/**
 * Trendline of a series, for {@link ChartSeries.setTrendline}. It needs {@link setType}. Excel
 * calculates it when it opens the file.
 *
 * @example
 * const trendline = new ChartTrendline()
 *   .setType('polynomial', 3)
 *   .setName('Forecast')
 *   .setForwardPeriod(2)
 *   .setFormat(new ChartLine().setColor('red').setDashType('dash'))
 *   .displayEquation(true)
 *   .displayRSquared(true);
 * series.setTrendline(trendline);
 */
export class ChartTrendline {
  /** Internal native binding */
  _native: RuscChartTrendline;

  constructor() {
    this._native = new RuscChartTrendline();
  }

  /**
   * Set the type
   * @param type - Trendline type, with the order of a polynomial or the period of a moving
   *   average
   * @throws If the order or period is missing, or not a whole number in its range
   * @example
   * trendline.setType('linear');
   * trendline.setType('polynomial', 3);
   * trendline.setType('movingAverage', 4);
   */
  setType(...type: ChartTrendlineType): this {
    const [name, value] = type;
    this._native.setType(name, value);
    return this;
  }

  /**
   * Set the format of the line. The trendline keeps a copy of `format`.
   * @param format - Line, or a chart format without a fill
   * @throws If the format has a fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the fill and border of the label. The trendline keeps a copy of `format`.
   * @param format - Chart format, or one line or fill. A series only takes it if the trendline
   *   has a label, see {@link displayEquation} and {@link displayRSquared}.
   */
  setLabelFormat(format: ChartFormatLike): this {
    this._native.setLabelFormat(format._native);
    return this;
  }

  /**
   * Set the font of the label. The trendline keeps a copy of `font`.
   * @param font - Chart font. A series only takes it if the trendline has a label, see
   *   {@link displayEquation} and {@link displayRSquared}.
   */
  setLabelFont(font: ChartFont): this {
    this._native.setLabelFont(font._native);
    return this;
  }

  /**
   * Set the name that the legend shows
   * @param name - Name, which is always a text and never a cell reference. An empty string goes
   *   back to the one of Excel, such as `Linear (Sales)`.
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /**
   * Extend the trendline beyond the last value. Not for a moving average.
   * @param period - Number of categories, or the distance on the X axis of a scatter chart; 0
   *   by default. It can have a fraction.
   * @throws If the number is negative
   */
  setForwardPeriod(period: number): this {
    this._native.setForwardPeriod(period);
    return this;
  }

  /**
   * Extend the trendline before the first value. Not for a moving average.
   * @param period - Number of categories, or the distance on the X axis of a scatter chart; 0
   *   by default. It can have a fraction.
   * @throws If the number is negative
   */
  setBackwardPeriod(period: number): this {
    this._native.setBackwardPeriod(period);
    return this;
  }

  /**
   * Show the equation in a label. Not for a moving average.
   * @param enable - True to show it; off by default
   */
  displayEquation(enable: boolean): this {
    this._native.displayEquation(enable);
    return this;
  }

  /**
   * Show the R-squared value, which tells how well the trendline fits, in a label. Not for a
   * moving average.
   * @param enable - True to show it; off by default
   */
  displayRSquared(enable: boolean): this {
    this._native.displayRSquared(enable);
    return this;
  }

  /**
   * Set where the trendline crosses the Y axis. Only for linear, polynomial and exponential
   * trendlines.
   * @param intercept - Value on the Y axis, which must be above 0 for an exponential trendline
   */
  setIntercept(intercept: number): this {
    this._native.setIntercept(intercept);
    return this;
  }

  /**
   * Leave the trendline out of the legend. See {@link ChartSeries.deleteFromLegend} for when
   * this doesn't work; in a combined chart it never does.
   * @param enable - True to leave it out; off by default
   */
  deleteFromLegend(enable: boolean): this {
    this._native.deleteFromLegend(enable);
    return this;
  }
}

/**
 * Type of {@link ChartErrorBars}, which says how long they are:
 * - `standardError`: the standard error of the values, the default
 * - `fixedValue`: a number above 0
 * - `percentage`: a percentage of each value, from 0
 * - `standardDeviation`: a number of standard deviations, from 0
 * - `custom`: the ranges with the plus and the minus values, each with one cell for all points or
 *   a cell for each point
 */
export type ChartErrorBarsType =
  | [type: 'standardError']
  | [type: 'fixedValue' | 'percentage' | 'standardDeviation', value: number]
  | [type: 'custom', plus: string, minus: string];

/** Direction of {@link ChartErrorBars}: to larger values, to smaller ones, or both. */
export type ChartErrorBarsDirection = 'both' | 'minus' | 'plus';

/**
 * Error bars of a series, for {@link ChartSeries.setYErrorBars} and
 * {@link ChartSeries.setXErrorBars}. New ones show the standard error in both directions.
 *
 * @example
 * const errorBars = new ChartErrorBars()
 *   .setType('percentage', 5)
 *   .setDirection('plus')
 *   .setEndCap(false)
 *   .setFormat(new ChartLine().setColor('gray'));
 * series.setYErrorBars(errorBars);
 */
export class ChartErrorBars {
  /** Internal native binding */
  _native: RuscChartErrorBars;

  constructor() {
    this._native = new RuscChartErrorBars();
  }

  /**
   * Set the type
   * @param type - Error bars type, with its number, or the two ranges of custom error bars in
   *   the form that {@link ChartSeries.setValues} takes
   * @throws If the number or a range is missing or invalid
   * @example
   * errorBars.setType('standardError');
   * errorBars.setType('fixedValue', 2.5);
   * errorBars.setType('custom', 'Sheet1!$C$2:$C$7', 'Sheet1!$D$2:$D$7');
   */
  setType(...type: ChartErrorBarsType): this {
    const [name, value, minus] = type;
    this._native.setType(name, value, minus);
    return this;
  }

  /**
   * Set the direction
   * @param direction - `both` by default
   */
  setDirection(direction: ChartErrorBarsDirection): this {
    this._native.setDirection(direction);
    return this;
  }

  /**
   * Show a cap at the end of each error bar
   * @param enable - False for bars without caps; on by default
   */
  setEndCap(enable: boolean): this {
    this._native.setEndCap(enable);
    return this;
  }

  /**
   * Set the format of the lines. The error bars keep a copy of `format`.
   * @param format - Line, or a chart format without a fill
   * @throws If the format has a fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }
}

/**
 * Markers of the points of a line, scatter, radar or stock series. A marker needs
 * {@link setType}, {@link setAutomatic} or {@link setNone}, and the last one counts.
 *
 * @example
 * const marker = new ChartMarker()
 *   .setType('diamond')
 *   .setSize(10)
 *   .setFormat(new ChartSolidFill().setColor('red'));
 * series.setMarker(marker);
 */
export class ChartMarker {
  /** Internal native binding */
  _native: RuscChartMarker;

  constructor() {
    this._native = new RuscChartMarker();
  }

  /** Let Excel choose the symbol, size and format */
  setAutomatic(): this {
    this._native.setAutomatic();
    return this;
  }

  /** Show no markers */
  setNone(): this {
    this._native.setNone();
    return this;
  }

  /**
   * Set the symbol
   * @param markerType - Marker type
   */
  setType(markerType: ChartMarkerType): this {
    this._native.setType(markerType);
    return this;
  }

  /**
   * Set the size
   * @param size - Integer from 2 to 72
   */
  setSize(size: number): this {
    this._native.setSize(size);
    return this;
  }

  /**
   * Set the fill and border. The marker keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }
}

/**
 * Format of one point of a series: a slice, bar, marker or line segment. A new point keeps
 * the format of the series.
 *
 * @example
 * series.setPoints([new ChartPoint().setFormat(new ChartSolidFill().setColor('#FF9900'))]);
 */
export class ChartPoint {
  /** Internal native binding */
  _native: RuscChartPoint;

  constructor() {
    this._native = new RuscChartPoint();
  }

  /**
   * Set the fill and border. The point keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }
}

/**
 * Data labels of a series, for {@link ChartSeries.setDataLabel}, or the label of one point,
 * for {@link ChartSeries.setCustomDataLabels}.
 *
 * @example
 * // Percentages on the slices of a pie
 * new ChartDataLabel()
 *   .showPercentage()
 *   .setNumFormat('0.0%')
 *   .setPosition('insideEnd')
 *   .setFont(new ChartFont().setBold().setColor('white'));
 *
 * @example
 * // A text on one point
 * new ChartDataLabel().setValue('Record').setPosition('above');
 */
export class ChartDataLabel {
  /** Internal native binding */
  _native: RuscChartDataLabel;

  constructor() {
    this._native = new RuscChartDataLabel();
  }

  /** Show the value of the point */
  showValue(): this {
    this._native.showValue();
    return this;
  }

  /** Show the category of the point */
  showCategoryName(): this {
    this._native.showCategoryName();
    return this;
  }

  /** Show the Y value of a scatter chart: the same as {@link showValue} */
  showYValue(): this {
    this._native.showYValue();
    return this;
  }

  /** Show the X value of a scatter chart: the same as {@link showCategoryName} */
  showXValue(): this {
    this._native.showXValue();
    return this;
  }

  /** Show the name of the series. The label of a whole series needs something else as well. */
  showSeriesName(): this {
    this._native.showSeriesName();
    return this;
  }

  /**
   * Show the legend key, the color of the series. The label of a whole series needs something
   * else as well.
   */
  showLegendKey(): this {
    this._native.showLegendKey();
    return this;
  }

  /** Show the percentage of the whole. Only pie and doughnut charts have percentages. */
  showPercentage(): this {
    this._native.showPercentage();
    return this;
  }

  /**
   * Show lines between the points and the labels that were moved away from them. Not for a
   * custom label.
   */
  showLeaderLines(): this {
    this._native.showLeaderLines();
    return this;
  }

  /**
   * Set where the label is. A chart doesn't take a series with a position that its type
   * doesn't have.
   * @param position - Position, `'default'` by default
   */
  setPosition(position: ChartDataLabelPosition): this {
    this._native.setPosition(position);
    return this;
  }

  /**
   * Set the fill and border of the label. The label keeps a copy of `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the font. The label keeps a copy of `font`.
   * @param font - Chart font. In a custom label with a number format but without a value or a
   *   format, it needs a color.
   */
  setFont(font: ChartFont): this {
    this._native.setFont(font._native);
    return this;
  }

  /**
   * Set the number format of the value or percentage
   * @param numFormat - Number format such as `'0.00'`; an empty string goes back to the one
   *   of the cells
   */
  setNumFormat(numFormat: string): this {
    this._native.setNumFormat(numFormat);
    return this;
  }

  /**
   * Set what separates the parts of a label that shows several ones
   * @param separator - Separator, `','` by default
   */
  setSeparator(separator: ChartDataLabelSeparator): this {
    this._native.setSeparator(separator);
    return this;
  }

  /**
   * Set the text of a custom label, in place of the value of the point
   * @param value - Text, or a reference to the cell with the text such as `'=Sheet1!$C$2'`;
   *   an empty string goes back to the value of the point
   * @throws If the reference is invalid, or if it would replace a text. Clear the text first,
   *   with `setValue('')`.
   */
  setValue(value: string): this {
    this._native.setValue(value);
    return this;
  }

  /** Hide a custom label, so that its point has none */
  setHidden(): this {
    this._native.setHidden();
    return this;
  }

  /**
   * Copy the label, to make custom labels from a common one
   * @example
   * const label = new ChartDataLabel().setFont(new ChartFont().setColor('red'));
   * series.setCustomDataLabels([
   *   label.toCustom().setValue('First'),
   *   label.toCustom().setValue('Second'),
   * ]);
   */
  toCustom(): ChartDataLabel {
    const copy = new ChartDataLabel();
    copy._native = this._native.toCustom();
    return copy;
  }
}
