// Chart axes.

import type { ChartFont, ChartFormatLike, ChartLayout, ChartLine } from './chart-format.ts';
import type { RuscChart } from './native.ts';
import type { DatetimeValue } from './types.ts';

/**
 * Where the other axis crosses a {@link ChartAxis}:
 * - `automatic`, at zero or the first category, `min` or `max`
 * - `categoryNumber`: at a category of a text axis, where 1 is the first one
 * - `axisValue`: at a number on a value axis, or a `Date` (its UTC date) on a date axis
 */
export type ChartAxisCrossing =
  | [crossing: 'automatic' | 'min' | 'max']
  | [crossing: 'categoryNumber', value: number]
  | [crossing: 'axisValue', value: number | Date];

/** Unit of the intervals on a date axis. */
export type ChartAxisDateUnitType = 'days' | 'months' | 'years';

/** Unit in which a {@link ChartAxis} shows its numbers. */
export type ChartAxisDisplayUnitType =
  | 'none'
  | 'hundreds'
  | 'thousands'
  | 'tenThousands'
  | 'hundredThousands'
  | 'millions'
  | 'tenMillions'
  | 'hundredMillions'
  | 'billions'
  | 'trillions';

/** Alignment of the labels of a {@link ChartAxis} to their tick marks. */
export type ChartAxisLabelAlignment = 'center' | 'left' | 'right';

/**
 * Where the labels of a {@link ChartAxis} are: next to the axis, at the top or right of the
 * plot area (`high`), at its bottom or left (`low`), or nowhere.
 */
export type ChartAxisLabelPosition = 'nextTo' | 'high' | 'low' | 'none';

/** Where the tick marks of a {@link ChartAxis} are; `cross` is on both sides of the axis. */
export type ChartAxisTickType = 'none' | 'inside' | 'outside' | 'cross';

/**
 * Axis of a chart, from {@link Chart.xAxis}, {@link Chart.yAxis}, {@link Chart.x2Axis} or
 * {@link Chart.y2Axis}. What an axis can have depends on its kind:
 * - A value axis has numbers: the Y axis of most charts, the X axis of bar charts, and both
 *   axes of scatter charts.
 * - A category axis has the categories of the series, evenly spaced: the other axis. It is a
 *   text axis, or a date axis after {@link setDateAxis}. Stock charts start with a date axis.
 *
 * A method throws if the axis can't have the setting in a chart of this type. What depends on
 * other settings, such as {@link setDateAxis}, is checked when the chart is inserted.
 *
 * @example
 * chart
 *   .yAxis()
 *   .setName('Revenue')
 *   .setMin(0)
 *   .setMax(5_000_000)
 *   .setMajorUnit(1_000_000)
 *   .setDisplayUnitType('millions')
 *   .setMajorGridlinesLine(new ChartLine().setColor('silver').setDashType('dash'));
 *
 * @example
 * // Dates from January to June, with a label for each month
 * chart
 *   .xAxis()
 *   .setDateAxis(true)
 *   .setMinDate('2026-01-01')
 *   .setMaxDate('2026-06-30')
 *   .setMajorUnit(1)
 *   .setMajorUnitDateType('months')
 *   .setNumFormat('mmm yyyy');
 */
export class ChartAxis {
  /** Internal native binding of the chart */
  _native: RuscChart;
  /** Which axis of the chart this is */
  private readonly _axis: 'x' | 'y' | 'x2' | 'y2';

  /** @internal */
  constructor(nativeChart: RuscChart, axis: 'x' | 'y' | 'x2' | 'y2') {
    this._native = nativeChart;
    this._axis = axis;
  }

  /**
   * Set the text of the axis title, or the cell to take it from
   * @param name - Title text or a cell reference such as `'=Sheet1!$A$1'`; an empty
   *   string removes the title
   * @throws If the reference is invalid, or if it would replace a text. Clear the text first,
   *   with `setName('')`.
   */
  setName(name: string): this {
    this._native.setAxisName(this._axis, name);
    return this;
  }

  /**
   * Set the font of the axis title, which needs a name. The chart keeps a copy of `font`.
   * @param font - Chart font
   */
  setNameFont(font: ChartFont): this {
    this._native.setAxisNameFont(this._axis, font._native);
    return this;
  }

  /**
   * Set the fill and border of the axis title. The chart keeps a copy of `format`.
   * @param format - Chart format, or one line or fill. Without a name, Excel shows a title
   *   with a text of its own.
   */
  setNameFormat(format: ChartFormatLike): this {
    this._native.setAxisNameFormat(this._axis, format._native);
    return this;
  }

  /**
   * Set the position of the axis title, which needs a name. The chart keeps a copy of
   * `layout`.
   * @param layout - Layout with an offset; a new `ChartLayout` leaves the position to Excel
   * @throws If the layout has dimensions: the size of a title follows from its text
   * @example
   * chart.xAxis().setName('Month').setLabelLayout(new ChartLayout().setOffset(0.8, 0.9));
   */
  setLabelLayout(layout: ChartLayout): this {
    this._native.setAxisLabelLayout(this._axis, layout._native);
    return this;
  }

  /**
   * Set the font of the numbers or categories on the axis. The chart keeps a copy of `font`.
   * @param font - Chart font
   * @example
   * chart.xAxis().setFont(new ChartFont().setBold().setRotation(45));
   */
  setFont(font: ChartFont): this {
    this._native.setAxisFont(this._axis, font._native);
    return this;
  }

  /**
   * Set the line of the axis and the fill behind its labels. The chart keeps a copy of
   * `format`.
   * @param format - Chart format, or one line or fill
   */
  setFormat(format: ChartFormatLike): this {
    this._native.setAxisFormat(this._axis, format._native);
    return this;
  }

  /**
   * Set the number format of the numbers or dates on the axis
   * @param numFormat - Excel number format, such as `'0.00%'` or `'mmm yyyy'`; an empty
   *   string goes back to the one of the cells
   */
  setNumFormat(numFormat: string): this {
    this._native.setAxisNumFormat(this._axis, numFormat);
    return this;
  }

  /**
   * Make a category axis a date axis, which places the categories by their dates and can have
   * a minimum, maximum and units. The cells of the categories need dates.
   * @param enable - True for a date axis, false for a text axis even if the categories are
   *   dates. The secondary axis follows the primary one, and can't be different.
   * @throws In bar, radar and scatter charts, and for a value axis
   * @example
   * chart.xAxis().setDateAxis(true).setMinDate('2026-01-01');
   */
  setDateAxis(enable: boolean): this {
    this._native.setDateAxis(this._axis, enable);
    return this;
  }

  /**
   * Make a category axis a text axis, which shows each category at the same distance, also
   * if the categories are dates
   * @param enable - False lets Excel choose from the data, the default
   * @throws For a value axis, and for a date axis: use `setDateAxis(false)` there
   */
  setTextAxis(enable: boolean): this {
    this._native.setTextAxis(this._axis, enable);
    return this;
  }

  /**
   * Let Excel choose whether a date axis shows its categories as dates or texts
   * @param enable - True to let Excel choose, the default in stock charts; false for dates
   * @throws If this isn't a date axis. Use `setTextAxis(false)` for other category axes.
   */
  setAutomaticAxis(enable: boolean): this {
    this._native.setAutomaticAxis(this._axis, enable);
    return this;
  }

  /**
   * Set where the other axis crosses this one
   * @param crossing - `'automatic'`, `'min'`, `'max'`, `'categoryNumber'` or `'axisValue'`,
   *   and the value for the last two
   * @throws For a category number on a value axis. Inserting the chart throws for a value on a
   *   text axis, a category number on a date axis, and a date with a time.
   * @example
   * chart.xAxis().setCrossing('categoryNumber', 3); // The Y axis is at the third category
   * chart.yAxis().setCrossing('axisValue', 20); // The X axis is at 20
   */
  setCrossing(...crossing: ChartAxisCrossing): this {
    const [type, value] = crossing;
    this._native.setAxisCrossing(this._axis, type, value);
    return this;
  }

  /** Reverse the axis, so that it runs from right to left or from top to bottom */
  setReverse(): this {
    this._native.setAxisReverse(this._axis);
    return this;
  }

  /**
   * Set the largest number of a value axis
   * @param max - Maximum, above the minimum. On a date axis it is the serial number of a
   *   date: see {@link setMaxDate}.
   * @throws For an axis that can't be a value or date axis. Inserting the chart throws for a
   *   text axis.
   */
  setMax(max: number): this {
    this._native.setAxisMax(this._axis, max);
    return this;
  }

  /**
   * Set the smallest number of a value axis
   * @param min - Minimum, below the maximum. On a date axis it is the serial number of a
   *   date: see {@link setMinDate}.
   * @throws For an axis that can't be a value or date axis. Inserting the chart throws for a
   *   text axis.
   */
  setMin(min: number): this {
    this._native.setAxisMin(this._axis, min);
    return this;
  }

  /**
   * Set the last date of a date axis, or of a value axis with dates in a scatter chart
   * @param date - Date after the minimum. Unlike in {@link setMax}, a number is a Unix
   *   timestamp.
   */
  setMaxDate(date: DatetimeValue): this {
    this._native.setAxisMaxDate(this._axis, date);
    return this;
  }

  /**
   * Set the first date of a date axis, or of a value axis with dates in a scatter chart
   * @param date - Date before the maximum. Unlike in {@link setMin}, a number is a Unix
   *   timestamp.
   */
  setMinDate(date: DatetimeValue): this {
    this._native.setAxisMinDate(this._axis, date);
    return this;
  }

  /**
   * Set the distance between the labels, major tick marks and gridlines of a value or date axis
   * @param unit - Distance above 0. On a date axis it is at least 1, in days unless
   *   {@link setMajorUnitDateType} sets another unit.
   */
  setMajorUnit(unit: number): this {
    this._native.setAxisMajorUnit(this._axis, unit);
    return this;
  }

  /**
   * Set the distance between the minor tick marks and gridlines of a value or date axis
   * @param unit - Distance above 0. On a date axis it is at least 1, in days unless
   *   {@link setMinorUnitDateType} sets another unit.
   */
  setMinorUnit(unit: number): this {
    this._native.setAxisMinorUnit(this._axis, unit);
    return this;
  }

  /**
   * Set the unit of {@link setMajorUnit} on a date axis
   * @param unitType - `'days'`, `'months'` or `'years'`
   */
  setMajorUnitDateType(unitType: ChartAxisDateUnitType): this {
    this._native.setAxisMajorUnitDateType(this._axis, unitType);
    return this;
  }

  /**
   * Set the unit of {@link setMinorUnit} on a date axis
   * @param unitType - `'days'`, `'months'` or `'years'`
   */
  setMinorUnitDateType(unitType: ChartAxisDateUnitType): this {
    this._native.setAxisMinorUnitDateType(this._axis, unitType);
    return this;
  }

  /**
   * Show the numbers of a value axis in a unit, such as 5 for 5,000,000, with a label that
   * names the unit
   * @param unitType - Unit; `'none'` shows the numbers as they are
   * @throws For a category axis
   */
  setDisplayUnitType(unitType: ChartAxisDisplayUnitType): this {
    this._native.setAxisDisplayUnitType(this._axis, unitType);
    return this;
  }

  /**
   * Show or hide the label that names the display units
   * @param enable - False to hide it. {@link setDisplayUnitType} shows it again.
   * @throws If the axis has no display units
   * @example
   * chart.yAxis().setName('Millions of euros').setDisplayUnitType('millions').setDisplayUnitsVisible(false);
   */
  setDisplayUnitsVisible(enable: boolean): this {
    this._native.setAxisDisplayUnitsVisible(this._axis, enable);
    return this;
  }

  /**
   * Show or hide the lines across the plot area at the major units
   * @param enable - True to show them. By default a value axis has them, except in the X
   *   direction of a scatter chart and on the secondary axes.
   */
  setMajorGridlines(enable: boolean): this {
    this._native.setAxisMajorGridlines(this._axis, enable);
    return this;
  }

  /**
   * Show or hide the lines across the plot area at the minor units
   * @param enable - True to show them; off by default
   */
  setMinorGridlines(enable: boolean): this {
    this._native.setAxisMinorGridlines(this._axis, enable);
    return this;
  }

  /**
   * Show the major gridlines with a color, width or dash style. The chart keeps a copy of
   * `line`.
   * @param line - Chart line
   */
  setMajorGridlinesLine(line: ChartLine): this {
    this._native.setAxisMajorGridlinesLine(this._axis, line._native);
    return this;
  }

  /**
   * Show the minor gridlines with a color, width or dash style. The chart keeps a copy of
   * `line`.
   * @param line - Chart line
   */
  setMinorGridlinesLine(line: ChartLine): this {
    this._native.setAxisMinorGridlinesLine(this._axis, line._native);
    return this;
  }

  /**
   * Set where the labels of the axis are
   * @param position - Label position; `'nextTo'` by default, and `'none'` for the secondary
   *   category axis
   * @example
   * // Keep the categories below the columns of negative values
   * chart.xAxis().setLabelPosition('low');
   */
  setLabelPosition(position: ChartAxisLabelPosition): this {
    this._native.setAxisLabelPosition(this._axis, position);
    return this;
  }

  /**
   * Set the alignment of the labels of a text axis to their tick marks
   * @param alignment - Label alignment; `'center'` by default
   * @throws For a value axis. Inserting the chart throws for a date axis.
   */
  setLabelAlignment(alignment: ChartAxisLabelAlignment): this {
    this._native.setAxisLabelAlignment(this._axis, alignment);
    return this;
  }

  /**
   * Place the categories between the tick marks of a category axis, or on them
   * @param enable - True for between, the default except in area charts
   * @throws For a value axis
   */
  setPositionBetweenTicks(enable: boolean): this {
    this._native.setAxisPositionBetweenTicks(this._axis, enable);
    return this;
  }

  /**
   * Set how many categories of a text axis share one label
   * @param interval - Whole number up to 65535, such as 2 for every other category. 1, the
   *   default, leaves it to Excel, which skips labels if there isn't enough room.
   * @throws For a value axis. Inserting the chart throws for a date axis: use
   *   {@link setMajorUnit} there.
   */
  setLabelInterval(interval: number): this {
    this._native.setAxisLabelInterval(this._axis, interval);
    return this;
  }

  /**
   * Set how many categories of a text axis share one tick mark
   * @param interval - Whole number up to 65535. 1, the default, leaves it to Excel.
   * @throws For a value axis. Inserting the chart throws for a date axis: use
   *   {@link setMajorUnit} there.
   */
  setTickInterval(interval: number): this {
    this._native.setAxisTickInterval(this._axis, interval);
    return this;
  }

  /**
   * Set the tick marks at the major units
   * @param tickType - Tick type
   */
  setMajorTickType(tickType: ChartAxisTickType): this {
    this._native.setAxisMajorTickType(this._axis, tickType);
    return this;
  }

  /**
   * Set the tick marks at the minor units
   * @param tickType - Tick type
   */
  setMinorTickType(tickType: ChartAxisTickType): this {
    this._native.setAxisMinorTickType(this._axis, tickType);
    return this;
  }

  /**
   * Give a value axis a logarithmic scale
   * @param base - Whole number from 2 to 1000, usually 10
   * @throws For a category axis. Inserting the chart throws if the minimum or maximum of the
   *   axis isn't above 0.
   */
  setLogBase(base: number): this {
    this._native.setAxisLogBase(this._axis, base);
    return this;
  }

  /**
   * Hide the axis with its labels, or show it
   * @param enable - True to hide it. The secondary category axis, or the secondary X axis of a
   *   scatter chart, is hidden by default, except in radar charts.
   */
  setHidden(enable: boolean): this {
    this._native.setAxisHidden(this._axis, enable);
    return this;
  }
}
