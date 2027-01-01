// Conditional formats.

import type { Format } from './format.ts';
import { Formula, formulaData } from './formula.ts';
import {
  RuscConditionalFormat2ColorScale,
  RuscConditionalFormat3ColorScale,
  RuscConditionalFormatAverage,
  RuscConditionalFormatBlank,
  RuscConditionalFormatCell,
  RuscConditionalFormatCustomIcon,
  RuscConditionalFormatDataBar,
  RuscConditionalFormatDate,
  RuscConditionalFormatDuplicate,
  RuscConditionalFormatError,
  RuscConditionalFormatFormula,
  RuscConditionalFormatIconSet,
  RuscConditionalFormatText,
  RuscConditionalFormatTop,
  type RuscFormat,
  type RuscFormulaData,
} from './native.ts';
import type { RgbColor } from './types.ts';

/**
 * A value that a {@link ConditionalFormatCell} compares cells with:
 * - a `string` is text, also when it starts with `=`; Excel allows up to 255
 *   characters
 * - a `Date` is its UTC date and time, as {@link Worksheet.write} writes it
 * - a {@link Formula} is a formula or a cell reference, such as
 *   `new Formula('=$B$1')`
 */
export type ConditionalFormatValue = string | number | boolean | Date | Formula;

/** Rule of a {@link ConditionalFormatCell} that compares cells with one value */
export type ConditionalFormatCellRule =
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

/**
 * Rule of a {@link ConditionalFormatCell} that compares cells with a minimum and
 * a maximum, both inclusive
 */
export type ConditionalFormatCellRangeRule = 'between' | 'notBetween';

/** Rule of a {@link ConditionalFormatText} */
export type ConditionalFormatTextRule = 'contains' | 'notContains' | 'beginsWith' | 'endsWith';

/** Rule of a {@link ConditionalFormatTop} */
export type ConditionalFormatTopRule = 'top' | 'bottom' | 'topPercent' | 'bottomPercent';

/** Rule of a {@link ConditionalFormatAverage} */
export type ConditionalFormatAverageRule =
  | 'aboveAverage'
  | 'belowAverage'
  | 'equalOrAboveAverage'
  | 'equalOrBelowAverage'
  | 'oneStandardDeviationAbove'
  | 'oneStandardDeviationBelow'
  | 'twoStandardDeviationsAbove'
  | 'twoStandardDeviationsBelow'
  | 'threeStandardDeviationsAbove'
  | 'threeStandardDeviationsBelow';

/** Rule of a {@link ConditionalFormatDate}, relative to the day the file is viewed */
export type ConditionalFormatDateRule =
  | 'yesterday'
  | 'today'
  | 'tomorrow'
  | 'last7Days'
  | 'lastWeek'
  | 'thisWeek'
  | 'nextWeek'
  | 'lastMonth'
  | 'thisMonth'
  | 'nextMonth';

/** Icons of a {@link ConditionalFormatIconSet}, named after their number */
export type ConditionalFormatIconType =
  | 'threeArrows'
  | 'threeArrowsGray'
  | 'threeFlags'
  | 'threeTrafficLights'
  | 'threeTrafficLightsWithRim'
  | 'threeSigns'
  | 'threeSymbols'
  | 'threeSymbolsCircled'
  | 'threeStars'
  | 'threeTriangles'
  | 'fourArrows'
  | 'fourArrowsGray'
  | 'fourRedToBlack'
  | 'fourHistograms'
  | 'fourTrafficLights'
  | 'fiveArrows'
  | 'fiveArrowsGray'
  | 'fiveHistograms'
  | 'fiveQuadrants'
  | 'fiveBoxes';

/**
 * Type and value of a limit in a color scale, data bar or icon set:
 * - `'number'`: a number, or a `Date` for cells with dates
 * - `'percent'`: a percentage of the way from the lowest to the highest value, from
 *   0 to 100
 * - `'percentile'`: a percentile of the values, from 0 to 100
 * - `'formula'`: a {@link Formula} or a formula string
 *
 * The value of every type can be a {@link Formula}. Excel needs absolute
 * references in it, such as `=$B$1`.
 */
export type ConditionalFormatLimit =
  | [type: 'number', value: number | Date | Formula]
  | [type: 'percent' | 'percentile', value: number | Formula]
  | [type: 'formula', value: Formula | string];

/** Direction of the bars of a {@link ConditionalFormatDataBar} */
export type ConditionalFormatDataBarDirection = 'context' | 'leftToRight' | 'rightToLeft';

/** Position of the axis of a {@link ConditionalFormatDataBar} */
export type ConditionalFormatDataBarAxisPosition = 'automatic' | 'midpoint' | 'none';

/** The value as the native setters take it: a `Formula` is passed as its data. */
function conditionalFormatData<Value>(value: Value): Exclude<Value, Formula> | RuscFormulaData {
  return value instanceof Formula ? value._data : (value as Exclude<Value, Formula>);
}

/** What every conditional format has. */
abstract class ConditionalFormatBase<Native extends { setMultiRange(range: string): unknown }> {
  /** Internal native binding */
  _native: Native;

  protected constructor(native: Native) {
    this._native = native;
  }

  /**
   * Apply the conditional format to several separate ranges as one rule. They replace
   * the range given to {@link Worksheet.addConditionalFormat}.
   * @param range - Cells and ranges separated by spaces or commas, with or without `$`,
   *   such as `'B3:D6 I3:K6'` or `'$B$3:$D$6,$I$3:$K$6'`
   */
  setMultiRange(range: string): this {
    this._native.setMultiRange(range);
    return this;
  }
}

/** What the conditional formats that apply a cell format have. */
abstract class ConditionalFormatWithFormat<
  Native extends {
    setMultiRange(range: string): unknown;
    setFormat(format: RuscFormat): unknown;
    setStopIfTrue(enable: boolean): unknown;
  },
> extends ConditionalFormatBase<Native> {
  /**
   * Set the format of the cells that match the rule. The conditional format keeps a
   * copy. Without a format Excel shows no change, which is only useful with
   * {@link setStopIfTrue}.
   *
   * Excel can't change the font name, font size, superscript, subscript, diagonal
   * borders, alignment and protection of a cell in a conditional format, so these
   * properties are not used.
   * @param format - Format instance
   */
  setFormat(format: Format): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Don't apply the rules that are added later to the cells that match this one. Excel
   * has this option only for rules with a format, not for color scales, data bars and
   * icon sets.
   * @param enable - True to stop; off by default
   */
  setStopIfTrue(enable: boolean): this {
    this._native.setStopIfTrue(enable);
    return this;
  }
}

/**
 * Conditional format that compares cells with a value, for
 * {@link Worksheet.addConditionalFormat}. It needs {@link setRule}.
 *
 * @example
 * const high = new ConditionalFormatCell()
 *   .setRule('greaterThan', 90)
 *   .setFormat(new Format().setBackgroundColor('#C6EFCE'));
 * worksheet.addConditionalFormat(0, 0, 9, 0, high);
 *
 * @example
 * new ConditionalFormatCell().setRule('between', 40, 60);
 * new ConditionalFormatCell().setRule('equal', 'Done');
 * new ConditionalFormatCell().setRule('lessThan', new Formula('=$B$1'));
 */
export class ConditionalFormatCell extends ConditionalFormatWithFormat<RuscConditionalFormatCell> {
  constructor() {
    super(new RuscConditionalFormatCell());
  }

  /**
   * Compare cells with one value
   * @param rule - Comparison
   * @param value - Number, text, boolean, date or formula
   */
  setRule(rule: ConditionalFormatCellRule, value: ConditionalFormatValue): this;
  /**
   * Compare cells with a range of values
   * @param rule - `'between'` or `'notBetween'`
   * @param minimum - Lowest value of the range (inclusive)
   * @param maximum - Highest value of the range (inclusive)
   */
  setRule(
    rule: ConditionalFormatCellRangeRule,
    minimum: ConditionalFormatValue,
    maximum: ConditionalFormatValue,
  ): this;
  setRule(
    rule: ConditionalFormatCellRule | ConditionalFormatCellRangeRule,
    value: ConditionalFormatValue,
    maximum?: ConditionalFormatValue,
  ): this {
    this._native.setRule(rule, conditionalFormatData(value), conditionalFormatData(maximum));
    return this;
  }
}

/**
 * Conditional format for cells with a text, which ignores case, for
 * {@link Worksheet.addConditionalFormat}. It needs {@link setRule}.
 *
 * @example
 * const errors = new ConditionalFormatText()
 *   .setRule('beginsWith', 'Error')
 *   .setFormat(new Format().setFontColor('red'));
 * worksheet.addConditionalFormat(0, 0, 9, 0, errors);
 */
export class ConditionalFormatText extends ConditionalFormatWithFormat<RuscConditionalFormatText> {
  constructor() {
    super(new RuscConditionalFormatText());
  }

  /**
   * Set the text to look for
   * @param rule - Where the text has to be
   * @param text - Text of up to 255 characters
   */
  setRule(rule: ConditionalFormatTextRule, text: string): this {
    this._native.setRule(rule, text);
    return this;
  }
}

/**
 * Conditional format for the highest or lowest values of the range, the top 10 by
 * default, for {@link Worksheet.addConditionalFormat}.
 *
 * @example
 * const best = new ConditionalFormatTop()
 *   .setRule('topPercent', 20)
 *   .setFormat(new Format().setBold());
 * worksheet.addConditionalFormat(0, 0, 99, 0, best);
 */
export class ConditionalFormatTop extends ConditionalFormatWithFormat<RuscConditionalFormatTop> {
  constructor() {
    super(new RuscConditionalFormatTop());
  }

  /**
   * Set which values to format
   * @param rule - Highest or lowest values, by number or by percentage
   * @param value - Whole number of values from 1 to 1000, or percentage from 1 to 100
   */
  setRule(rule: ConditionalFormatTopRule, value: number): this {
    this._native.setRule(rule, value);
    return this;
  }
}

/**
 * Conditional format that compares cells with the average of the range, by default for
 * values above it, for {@link Worksheet.addConditionalFormat}.
 *
 * @example
 * const outliers = new ConditionalFormatAverage()
 *   .setRule('twoStandardDeviationsAbove')
 *   .setFormat(new Format().setBackgroundColor('yellow'));
 * worksheet.addConditionalFormat(0, 0, 99, 0, outliers);
 */
export class ConditionalFormatAverage extends ConditionalFormatWithFormat<RuscConditionalFormatAverage> {
  constructor() {
    super(new RuscConditionalFormatAverage());
  }

  /**
   * Set which values to format
   * @param rule - Distance from the average
   */
  setRule(rule: ConditionalFormatAverageRule): this {
    this._native.setRule(rule);
    return this;
  }
}

/**
 * Conditional format for dates relative to the day the file is viewed, by default for
 * yesterday, for {@link Worksheet.addConditionalFormat}. To compare with a fixed date
 * use {@link ConditionalFormatCell} with a `Date`.
 *
 * @example
 * const due = new ConditionalFormatDate()
 *   .setRule('nextWeek')
 *   .setFormat(new Format().setBackgroundColor('orange'));
 * worksheet.addConditionalFormat(1, 3, 50, 3, due);
 */
export class ConditionalFormatDate extends ConditionalFormatWithFormat<RuscConditionalFormatDate> {
  constructor() {
    super(new RuscConditionalFormatDate());
  }

  /**
   * Set which dates to format
   * @param rule - Period
   */
  setRule(rule: ConditionalFormatDateRule): this {
    this._native.setRule(rule);
    return this;
  }
}

/**
 * Conditional format for cells that a formula is true for, for
 * {@link Worksheet.addConditionalFormat}. It needs {@link setRule}.
 *
 * @example
 * const evenRows = new ConditionalFormatFormula()
 *   .setRule('=MOD(ROW(),2)=0')
 *   .setFormat(new Format().setBackgroundColor('#EEEEEE'));
 * worksheet.addConditionalFormat(0, 0, 99, 5, evenRows);
 */
export class ConditionalFormatFormula extends ConditionalFormatWithFormat<RuscConditionalFormatFormula> {
  constructor() {
    super(new RuscConditionalFormatFormula());
  }

  /**
   * Set the formula
   * @param formula - Formula for the top left cell of the range. Relative references
   *   move with the cell, as in a copied formula.
   */
  setRule(formula: Formula | string): this {
    this._native.setRule(formulaData(formula));
    return this;
  }
}

/**
 * Conditional format for blank cells, for {@link Worksheet.addConditionalFormat}.
 *
 * @example
 * const missing = new ConditionalFormatBlank()
 *   .setFormat(new Format().setBackgroundColor('pink'));
 * worksheet.addConditionalFormat(1, 0, 50, 4, missing);
 */
export class ConditionalFormatBlank extends ConditionalFormatWithFormat<RuscConditionalFormatBlank> {
  constructor() {
    super(new RuscConditionalFormatBlank());
  }

  /** Format the cells that aren't blank instead */
  invert(): this {
    this._native.invert();
    return this;
  }
}

/**
 * Conditional format for cells with an error such as `#DIV/0!`, for
 * {@link Worksheet.addConditionalFormat}.
 *
 * @example
 * const failed = new ConditionalFormatError()
 *   .setFormat(new Format().setFontColor('red'));
 * worksheet.addConditionalFormat(1, 0, 50, 4, failed);
 */
export class ConditionalFormatError extends ConditionalFormatWithFormat<RuscConditionalFormatError> {
  constructor() {
    super(new RuscConditionalFormatError());
  }

  /** Format the cells without an error instead */
  invert(): this {
    this._native.invert();
    return this;
  }
}

/**
 * Conditional format for values that occur more than once in the range, for
 * {@link Worksheet.addConditionalFormat}.
 *
 * @example
 * const unique = new ConditionalFormatDuplicate()
 *   .invert()
 *   .setFormat(new Format().setBold());
 * worksheet.addConditionalFormat(1, 0, 50, 0, unique);
 */
export class ConditionalFormatDuplicate extends ConditionalFormatWithFormat<RuscConditionalFormatDuplicate> {
  constructor() {
    super(new RuscConditionalFormatDuplicate());
  }

  /** Format the unique values instead */
  invert(): this {
    this._native.invert();
    return this;
  }
}

/**
 * Conditional format that colors cells on a scale of two colors, for
 * {@link Worksheet.addConditionalFormat}. By default it goes from the lowest value in
 * yellow (`#FFEF9C`) to the highest one in green (`#63BE7B`).
 *
 * @example
 * const scale = new ConditionalFormat2ColorScale()
 *   .setMinimum('number', 0)
 *   .setMaximum('percentile', 90)
 *   .setMinimumColor('white')
 *   .setMaximumColor('#F8696B');
 * worksheet.addConditionalFormat(0, 0, 9, 4, scale);
 */
export class ConditionalFormat2ColorScale extends ConditionalFormatBase<RuscConditionalFormat2ColorScale> {
  constructor() {
    super(new RuscConditionalFormat2ColorScale());
  }

  /**
   * Set where the scale starts, instead of the lowest value
   * @param minimum - Type and value, such as `'number', 0`
   */
  setMinimum(...minimum: ConditionalFormatLimit): this {
    this._native.setMinimum(minimum[0], conditionalFormatData(minimum[1]));
    return this;
  }

  /**
   * Set where the scale ends, instead of the highest value
   * @param maximum - Type and value, such as `'percentile', 90`
   */
  setMaximum(...maximum: ConditionalFormatLimit): this {
    this._native.setMaximum(maximum[0], conditionalFormatData(maximum[1]));
    return this;
  }

  /**
   * Set the color of the minimum
   * @param color - Color name or hex code
   */
  setMinimumColor(color: RgbColor): this {
    this._native.setMinimumColor(color);
    return this;
  }

  /**
   * Set the color of the maximum
   * @param color - Color name or hex code
   */
  setMaximumColor(color: RgbColor): this {
    this._native.setMaximumColor(color);
    return this;
  }
}

/**
 * Conditional format that colors cells on a scale of three colors, for
 * {@link Worksheet.addConditionalFormat}. By default it goes from the lowest value in
 * red (`#F8696B`) through the 50th percentile in yellow (`#FFEB84`) to the highest
 * value in green (`#63BE7B`).
 *
 * @example
 * const scale = new ConditionalFormat3ColorScale()
 *   .setMinimum('number', -10)
 *   .setMidpoint('number', 0)
 *   .setMaximum('number', 10)
 *   .setMidpointColor('white');
 * worksheet.addConditionalFormat(0, 0, 9, 4, scale);
 */
export class ConditionalFormat3ColorScale extends ConditionalFormatBase<RuscConditionalFormat3ColorScale> {
  constructor() {
    super(new RuscConditionalFormat3ColorScale());
  }

  /**
   * Set where the scale starts, instead of the lowest value
   * @param minimum - Type and value, such as `'number', 0`
   */
  setMinimum(...minimum: ConditionalFormatLimit): this {
    this._native.setMinimum(minimum[0], conditionalFormatData(minimum[1]));
    return this;
  }

  /**
   * Set the middle of the scale, instead of the 50th percentile
   * @param midpoint - Type and value, such as `'percent', 50`
   */
  setMidpoint(...midpoint: ConditionalFormatLimit): this {
    this._native.setMidpoint(midpoint[0], conditionalFormatData(midpoint[1]));
    return this;
  }

  /**
   * Set where the scale ends, instead of the highest value
   * @param maximum - Type and value, such as `'percentile', 90`
   */
  setMaximum(...maximum: ConditionalFormatLimit): this {
    this._native.setMaximum(maximum[0], conditionalFormatData(maximum[1]));
    return this;
  }

  /**
   * Set the color of the minimum
   * @param color - Color name or hex code
   */
  setMinimumColor(color: RgbColor): this {
    this._native.setMinimumColor(color);
    return this;
  }

  /**
   * Set the color of the midpoint
   * @param color - Color name or hex code
   */
  setMidpointColor(color: RgbColor): this {
    this._native.setMidpointColor(color);
    return this;
  }

  /**
   * Set the color of the maximum
   * @param color - Color name or hex code
   */
  setMaximumColor(color: RgbColor): this {
    this._native.setMaximumColor(color);
    return this;
  }
}

/**
 * Conditional format that shows a bar in each cell, for
 * {@link Worksheet.addConditionalFormat}. By default the bars are blue (`#638EC6`), red
 * for negative values, with a gradient fill, a border and automatic limits.
 *
 * Excel 2007 shows only the fill color, the limits and {@link setBarOnly}; later
 * versions show every option.
 *
 * @example
 * const progress = new ConditionalFormatDataBar()
 *   .setMinimum('number', 0)
 *   .setMaximum('number', 100)
 *   .setFillColor('#63C384')
 *   .setSolidFill(true);
 * worksheet.addConditionalFormat(1, 2, 20, 2, progress);
 */
export class ConditionalFormatDataBar extends ConditionalFormatBase<RuscConditionalFormatDataBar> {
  constructor() {
    super(new RuscConditionalFormatDataBar());
  }

  /**
   * Set the value of the shortest bar
   * @param minimum - Type and value, such as `'number', 0`; or only a type:
   *   `'automatic'` (the default), which is 0 or the lowest negative value, or `'lowest'`
   */
  setMinimum(
    ...minimum: ConditionalFormatLimit | [type: 'automatic' | 'lowest', value?: undefined]
  ): this {
    this._native.setMinimum(minimum[0], conditionalFormatData(minimum[1]));
    return this;
  }

  /**
   * Set the value of the longest bar
   * @param maximum - Type and value, such as `'number', 100`; or only a type:
   *   `'automatic'` (the default) or `'highest'`
   */
  setMaximum(
    ...maximum: ConditionalFormatLimit | [type: 'automatic' | 'highest', value?: undefined]
  ): this {
    this._native.setMaximum(maximum[0], conditionalFormatData(maximum[1]));
    return this;
  }

  /**
   * Set the color of the bars, and of their border unless {@link setBorderColor} sets it
   * @param color - Color name or hex code
   */
  setFillColor(color: RgbColor): this {
    this._native.setFillColor(color);
    return this;
  }

  /**
   * Set the color of the border
   * @param color - Color name or hex code
   */
  setBorderColor(color: RgbColor): this {
    this._native.setBorderColor(color);
    return this;
  }

  /**
   * Set the color of the bars of negative values, and of their border unless
   * {@link setNegativeBorderColor} sets it
   * @param color - Color name or hex code
   */
  setNegativeFillColor(color: RgbColor): this {
    this._native.setNegativeFillColor(color);
    return this;
  }

  /**
   * Set the color of the border of the bars of negative values
   * @param color - Color name or hex code
   */
  setNegativeBorderColor(color: RgbColor): this {
    this._native.setNegativeBorderColor(color);
    return this;
  }

  /**
   * Fill the bars with a solid color instead of a gradient
   * @param enable - True for a solid fill; off by default
   */
  setSolidFill(enable: boolean): this {
    this._native.setSolidFill(enable);
    return this;
  }

  /**
   * Draw the bars without a border
   * @param enable - True to remove the border; off by default
   */
  setBorderOff(enable: boolean): this {
    this._native.setBorderOff(enable);
    return this;
  }

  /**
   * Set the direction of the bars
   * @param direction - `'context'` (the default) follows the direction of the worksheet
   */
  setDirection(direction: ConditionalFormatDataBarDirection): this {
    this._native.setDirection(direction);
    return this;
  }

  /**
   * Show the bars without the values of the cells
   * @param enable - True to hide the values; off by default
   */
  setBarOnly(enable: boolean): this {
    this._native.setBarOnly(enable);
    return this;
  }

  /**
   * Set the position of the axis between negative and positive values
   * @param position - `'automatic'` (the default) depends on the values, `'midpoint'` is
   *   the middle of the cell, `'none'` shows negative bars in the direction of positive ones
   */
  setAxisPosition(position: ConditionalFormatDataBarAxisPosition): this {
    this._native.setAxisPosition(position);
    return this;
  }

  /**
   * Set the color of the axis, black by default
   * @param color - Color name or hex code
   */
  setAxisColor(color: RgbColor): this {
    this._native.setAxisColor(color);
    return this;
  }
}

/**
 * Rule and icon for one icon of a {@link ConditionalFormatIconSet}. By default it is the
 * icon of the set, for values from 0 percent.
 *
 * @example
 * new ConditionalFormatCustomIcon().setRule('number', 50);
 * new ConditionalFormatCustomIcon().setRule('percent', 33).setNoIcon(true);
 */
export class ConditionalFormatCustomIcon {
  /** Internal native binding */
  _native: RuscConditionalFormatCustomIcon;

  constructor() {
    this._native = new RuscConditionalFormatCustomIcon();
  }

  /**
   * Set the lowest value that gets this icon. The first icon of a set is for the values
   * below the second one, so its rule stays at `'percent', 0`.
   * @param rule - Type and value, such as `'number', 50`
   */
  setRule(...rule: ConditionalFormatLimit): this {
    this._native.setRule(rule[0], conditionalFormatData(rule[1]));
    return this;
  }

  /**
   * Use an icon of another set (Excel 2010 and later)
   * @param iconType - Icon set to take the icon from
   * @param index - Position of the icon in that set, from 0 for the one of the lowest
   *   values
   */
  setIconType(iconType: ConditionalFormatIconType, index: number): this {
    this._native.setIconType(iconType, index);
    return this;
  }

  /**
   * Show no icon, whatever the icon type is (Excel 2010 and later)
   * @param enable - True to hide the icon; off by default
   */
  setNoIcon(enable: boolean): this {
    this._native.setNoIcon(enable);
    return this;
  }

  /**
   * Leave out the value of the rule itself: `>` instead of `>=`
   * @param enable - True for `>`; off by default
   */
  setGreaterThan(enable: boolean): this {
    this._native.setGreaterThan(enable);
    return this;
  }
}

/**
 * Conditional format that shows an icon in each cell, for
 * {@link Worksheet.addConditionalFormat}. It needs {@link setIconType}.
 *
 * @example
 * const lights = new ConditionalFormatIconSet()
 *   .setIconType('threeTrafficLights')
 *   .reverseIcons(true)
 *   .showIconsOnly(true);
 * worksheet.addConditionalFormat(1, 1, 20, 1, lights);
 *
 * @example
 * // A star from 90, nothing below it
 * const stars = new ConditionalFormatIconSet().setIconType('threeStars').setIcons([
 *   new ConditionalFormatCustomIcon().setNoIcon(true),
 *   new ConditionalFormatCustomIcon().setRule('number', 50).setNoIcon(true),
 *   new ConditionalFormatCustomIcon().setRule('number', 90),
 * ]);
 */
export class ConditionalFormatIconSet extends ConditionalFormatBase<RuscConditionalFormatIconSet> {
  constructor() {
    super(new RuscConditionalFormatIconSet());
  }

  /**
   * Set the icons. Excel splits the values between them evenly by percent;
   * {@link setIcons} changes that.
   * @param iconType - Icon set. Excel 2007 doesn't show `'threeStars'`,
   *   `'threeTriangles'` and `'fiveBoxes'`.
   */
  setIconType(iconType: ConditionalFormatIconType): this {
    this._native.setIconType(iconType);
    return this;
  }

  /**
   * Reverse the order of the icons
   * @param enable - True to give the lowest values the last icon; off by default
   */
  reverseIcons(enable: boolean): this {
    this._native.reverseIcons(enable);
    return this;
  }

  /**
   * Show the icons without the values of the cells
   * @param enable - True to hide the values; off by default
   */
  showIconsOnly(enable: boolean): this {
    this._native.showIconsOnly(enable);
    return this;
  }

  /**
   * Set the rule of each icon, and optionally another icon. The icon set keeps a copy.
   * @param icons - As many icons as the icon type has (3, 4 or 5), from the one of the
   *   lowest values to the one of the highest
   */
  setIcons(icons: ConditionalFormatCustomIcon[]): this {
    this._native.setIcons(icons.map((icon) => icon._native));
    return this;
  }
}

/** A conditional format of any type, for {@link Worksheet.addConditionalFormat} */
export type ConditionalFormat =
  | ConditionalFormatCell
  | ConditionalFormatText
  | ConditionalFormatTop
  | ConditionalFormatAverage
  | ConditionalFormatDate
  | ConditionalFormatFormula
  | ConditionalFormatBlank
  | ConditionalFormatError
  | ConditionalFormatDuplicate
  | ConditionalFormat2ColorScale
  | ConditionalFormat3ColorScale
  | ConditionalFormatDataBar
  | ConditionalFormatIconSet;
