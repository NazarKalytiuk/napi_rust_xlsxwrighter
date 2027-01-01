// Lines, fills, fonts and layouts of chart elements.

import {
  RuscChartFont,
  RuscChartFormat,
  RuscChartGradientFill,
  RuscChartGradientStop,
  RuscChartLayout,
  RuscChartLine,
  RuscChartPatternFill,
  RuscChartSolidFill,
} from './native.ts';
import type { ShapeLineDashType, ShapePatternFillType } from './shape.ts';
import type { Color } from './types.ts';

/** Dash style of a {@link ChartLine}. */
export type ChartLineDashType = ShapeLineDashType;

/** Pattern of a {@link ChartPatternFill}, as named in Excel's Format pane. */
export type ChartPatternFillType = ShapePatternFillType;

/**
 * Shape of a {@link ChartGradientFill}: `linear` runs along an angle, `radial` and
 * `rectangular` from the bottom right corner to the top left one, and `path` from the center
 * to the corners.
 */
export type ChartGradientFillType = 'linear' | 'radial' | 'rectangular' | 'path';

/**
 * What the `setFormat()` methods of chart elements take: a {@link ChartFormat}, or a single
 * line or fill, which is the same as a new format with only that.
 */
export type ChartFormatLike =
  | ChartFormat
  | ChartLine
  | ChartSolidFill
  | ChartPatternFill
  | ChartGradientFill;

/**
 * Fill and line of a chart element. What isn't set keeps Excel's default. An element has one
 * fill and one line, so the last one set is used.
 *
 * @example
 * const format = new ChartFormat()
 *   .setSolidFill(new ChartSolidFill().setColor('#FFFFB3'))
 *   .setBorder(new ChartLine().setColor('black').setDashType('dash'));
 * chart.plotArea().setFormat(format);
 */
export class ChartFormat {
  /** Internal native binding */
  _native: RuscChartFormat;

  constructor() {
    this._native = new RuscChartFormat();
  }

  /**
   * Fill the element with a solid color. The format keeps a copy of `fill`.
   * @param fill - Solid fill
   */
  setSolidFill(fill: ChartSolidFill): this {
    this._native.setSolidFill(fill._native);
    return this;
  }

  /**
   * Fill the element with a pattern. The format keeps a copy of `fill`.
   * @param fill - Pattern fill
   */
  setPatternFill(fill: ChartPatternFill): this {
    this._native.setPatternFill(fill._native);
    return this;
  }

  /**
   * Fill the element with a gradient. The format keeps a copy of `fill`.
   * @param fill - Gradient fill with its stops
   * @throws If the gradient has no stops
   */
  setGradientFill(fill: ChartGradientFill): this {
    this._native.setGradientFill(fill._native);
    return this;
  }

  /** Give the element no fill, so that what is behind it shows through */
  setNoFill(): this {
    this._native.setNoFill();
    return this;
  }

  /**
   * Set the line of the element. The format keeps a copy of `line`.
   * @param line - Line
   * @throws If the line has a transparency but no color
   */
  setLine(line: ChartLine): this {
    this._native.setLine(line._native);
    return this;
  }

  /**
   * Set the border of the element: the same as {@link setLine}, for elements with an area
   * @param line - Border line
   * @throws If the line has a transparency but no color
   */
  setBorder(line: ChartLine): this {
    this._native.setBorder(line._native);
    return this;
  }

  /** Give the element no line */
  setNoLine(): this {
    this._native.setNoLine();
    return this;
  }

  /** Give the element no border: the same as {@link setNoLine} */
  setNoBorder(): this {
    this._native.setNoBorder();
    return this;
  }
}

/**
 * Line or border of a chart element: by default a solid line in the color and width that
 * Excel gives the element.
 *
 * @example
 * new ChartLine().setColor('#FF9900').setWidth(1.5).setDashType('longDash');
 */
export class ChartLine {
  /** Internal native binding */
  _native: RuscChartLine;

  constructor() {
    this._native = new RuscChartLine();
  }

  /**
   * Set the line color
   * @param color - Color name, hex code or theme color
   */
  setColor(color: Color): this {
    this._native.setColor(color);
    return this;
  }

  /**
   * Set the line width. Excel rounds it to the nearest quarter point.
   * @param width - Width in points, from 0 to 1584
   */
  setWidth(width: number): this {
    this._native.setWidth(width);
    return this;
  }

  /**
   * Set the dash style of the line
   * @param dashType - Dash style
   */
  setDashType(dashType: ChartLineDashType): this {
    this._native.setDashType(dashType);
    return this;
  }

  /**
   * Set the line transparency. The line needs a color as well.
   * @param transparency - Integer percentage, from 0 (opaque) to 100
   */
  setTransparency(transparency: number): this {
    this._native.setTransparency(transparency);
    return this;
  }

  /**
   * Hide the line, or show it again
   * @param hidden - True to hide the line
   */
  setHidden(hidden: boolean): this {
    this._native.setHidden(hidden);
    return this;
  }
}

/** Solid fill of a chart element, black by default. */
export class ChartSolidFill {
  /** Internal native binding */
  _native: RuscChartSolidFill;

  constructor() {
    this._native = new RuscChartSolidFill();
  }

  /**
   * Set the fill color
   * @param color - Color name, hex code or theme color
   */
  setColor(color: Color): this {
    this._native.setColor(color);
    return this;
  }

  /**
   * Set the fill transparency
   * @param transparency - Integer percentage, from 0 (opaque) to 100
   */
  setTransparency(transparency: number): this {
    this._native.setTransparency(transparency);
    return this;
  }
}

/**
 * Pattern fill of a chart element: `dotted5Percent` in Excel's default colors unless set.
 *
 * @example
 * new ChartPatternFill()
 *   .setPattern('diagonalBrick')
 *   .setForegroundColor('#C0504D')
 *   .setBackgroundColor('white');
 */
export class ChartPatternFill {
  /** Internal native binding */
  _native: RuscChartPatternFill;

  constructor() {
    this._native = new RuscChartPatternFill();
  }

  /**
   * Set the pattern
   * @param pattern - Pattern type
   */
  setPattern(pattern: ChartPatternFillType): this {
    this._native.setPattern(pattern);
    return this;
  }

  /**
   * Set the color of the pattern
   * @param color - Color name, hex code or theme color
   */
  setForegroundColor(color: Color): this {
    this._native.setForegroundColor(color);
    return this;
  }

  /**
   * Set the color behind the pattern (white when only a foreground color is set)
   * @param color - Color name, hex code or theme color
   */
  setBackgroundColor(color: Color): this {
    this._native.setBackgroundColor(color);
    return this;
  }
}

/** Color at one position of a {@link ChartGradientFill}. */
export class ChartGradientStop {
  /** Internal native binding */
  _native: RuscChartGradientStop;

  /**
   * Create a gradient stop
   * @param color - Color name, hex code or theme color
   * @param position - Integer percentage of the way along the gradient, from 0 to 100
   */
  constructor(color: Color, position: number) {
    this._native = new RuscChartGradientStop(color, position);
  }
}

/**
 * Gradient fill of a chart element: linear from top to bottom by default. It needs
 * {@link setGradientStops}.
 *
 * @example
 * new ChartGradientFill()
 *   .setGradientStops([
 *     new ChartGradientStop('#963735', 0),
 *     new ChartGradientStop('#F1DCDB', 100),
 *   ])
 *   .setAngle(45);
 */
export class ChartGradientFill {
  /** Internal native binding */
  _native: RuscChartGradientFill;

  constructor() {
    this._native = new RuscChartGradientFill();
  }

  /**
   * Set the shape of the gradient
   * @param gradientType - Gradient type, `'linear'` by default
   */
  setType(gradientType: ChartGradientFillType): this {
    this._native.setType(gradientType);
    return this;
  }

  /**
   * Set the colors of the gradient. The fill keeps a copy of `stops`.
   * @param stops - 2 to 10 gradient stops
   */
  setGradientStops(stops: ChartGradientStop[]): this {
    this._native.setGradientStops(stops.map((stop) => stop._native));
    return this;
  }

  /**
   * Set the angle of a linear gradient. The other types have no angle and ignore it.
   * @param angle - Integer number of degrees clockwise, from 0 (left to right) to 359; 90
   *   (top to bottom) by default
   */
  setAngle(angle: number): this {
    this._native.setAngle(angle);
    return this;
  }
}

/**
 * Font of a chart element. What isn't set keeps Excel's default for the element.
 *
 * @example
 * chart.title().setFont(new ChartFont().setName('Arial').setSize(14).unsetBold());
 */
export class ChartFont {
  /** Internal native binding */
  _native: RuscChartFont;

  constructor() {
    this._native = new RuscChartFont();
  }

  /**
   * Set the font name
   * @param name - Font name, e.g. 'Arial'
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /**
   * Set the font size
   * @param size - Size in points, from 1 to 4000, rounded to hundredths
   */
  setSize(size: number): this {
    this._native.setSize(size);
    return this;
  }

  /** Make the text bold */
  setBold(): this {
    this._native.setBold();
    return this;
  }

  /** Make the text not bold, for elements that are bold by default, such as titles */
  unsetBold(): this {
    this._native.unsetBold();
    return this;
  }

  /** Make the text italic */
  setItalic(): this {
    this._native.setItalic();
    return this;
  }

  /** Underline the text with a single line */
  setUnderline(): this {
    this._native.setUnderline();
    return this;
  }

  /** Strike through the text with a single line */
  setStrikethrough(): this {
    this._native.setStrikethrough();
    return this;
  }

  /**
   * Set the text color
   * @param color - Color name, hex code or theme color
   */
  setColor(color: Color): this {
    this._native.setColor(color);
    return this;
  }

  /**
   * Set the rotation of the text
   * @param rotation - Integer number of degrees from -90 to 90; or 270 for stacked text, with
   *   one letter under the other, and 271 for its variant for East Asian fonts
   */
  setRotation(rotation: number): this {
    this._native.setRotation(rotation);
    return this;
  }

  /**
   * Set the direction of the text
   * @param enable - True for right to left, false for left to right
   */
  setRightToLeft(enable: boolean): this {
    this._native.setRightToLeft(enable);
    return this;
  }

  /**
   * Set the pitch and family, by which a program that doesn't have the font finds a similar
   * one. Rarely needed.
   * @param family - Pitch (0 default, 1 fixed, 2 variable) plus 16 times the family (0 none,
   *   1 Roman, 2 Swiss, 3 modern, 4 script, 5 decorative), e.g. 34 for Arial
   */
  setPitchFamily(family: number): this {
    this._native.setPitchFamily(family);
    return this;
  }

  /**
   * Set the character set of the font. Rarely needed.
   * @param characterSet - Windows character set from 0 to 127, e.g. 2 for symbol fonts
   */
  setCharacterSet(characterSet: number): this {
    this._native.setCharacterSet(characterSet);
    return this;
  }
}

/**
 * Position and size of a chart element, as fractions of the width and height of the chart.
 * A new layout is empty and leaves them to Excel.
 *
 * @example
 * // The right half of the chart
 * new ChartLayout().setOffset(0.5, 0).setDimensions(0.5, 1);
 */
export class ChartLayout {
  /** Internal native binding */
  _native: RuscChartLayout;

  constructor() {
    this._native = new RuscChartLayout();
  }

  /**
   * Set the position of the top left corner of the element
   * @param xOffset - Distance from the left edge of the chart, from 0 to 1
   * @param yOffset - Distance from the top edge of the chart, from 0 to 1
   */
  setOffset(xOffset: number, yOffset: number): this {
    this._native.setOffset(xOffset, yOffset);
    return this;
  }

  /**
   * Set the size of the element. Only for elements whose size doesn't follow from their text,
   * such as the plot area.
   * @param width - Width, above 0 and up to 1
   * @param height - Height, above 0 and up to 1
   */
  setDimensions(width: number, height: number): this {
    this._native.setDimensions(width, height);
    return this;
  }
}
