// Shapes with their lines, fills, fonts and texts.

import { type Formula, formulaText } from './formula.ts';
import {
  RuscShape,
  RuscShapeFont,
  RuscShapeFormat,
  RuscShapeGradientFill,
  RuscShapeGradientStop,
  RuscShapeLine,
  RuscShapePatternFill,
  RuscShapeSolidFill,
  RuscShapeText,
} from './native.ts';
import type { Color, ObjectMovement } from './types.ts';
import { type Url, urlData } from './url.ts';

/** Dash style of a {@link ShapeLine}. */
export type ShapeLineDashType =
  | 'solid'
  | 'roundDot'
  | 'squareDot'
  | 'dash'
  | 'dashDot'
  | 'longDash'
  | 'longDashDot'
  | 'longDashDotDot';

/** Pattern of a {@link ShapePatternFill}, as named in Excel's Format Shape pane. */
export type ShapePatternFillType =
  | 'dotted5Percent'
  | 'dotted10Percent'
  | 'dotted20Percent'
  | 'dotted25Percent'
  | 'dotted30Percent'
  | 'dotted40Percent'
  | 'dotted50Percent'
  | 'dotted60Percent'
  | 'dotted70Percent'
  | 'dotted75Percent'
  | 'dotted80Percent'
  | 'dotted90Percent'
  | 'diagonalStripesLightDownwards'
  | 'diagonalStripesLightUpwards'
  | 'diagonalStripesDarkDownwards'
  | 'diagonalStripesDarkUpwards'
  | 'diagonalStripesWideDownwards'
  | 'diagonalStripesWideUpwards'
  | 'verticalStripesLight'
  | 'horizontalStripesLight'
  | 'verticalStripesNarrow'
  | 'horizontalStripesNarrow'
  | 'verticalStripesDark'
  | 'horizontalStripesDark'
  | 'stripesBackslashes'
  | 'stripesForwardSlashes'
  | 'horizontalStripesAlternating'
  | 'verticalStripesAlternating'
  | 'smallConfetti'
  | 'largeConfetti'
  | 'zigzag'
  | 'wave'
  | 'diagonalBrick'
  | 'horizontalBrick'
  | 'weave'
  | 'plaid'
  | 'divot'
  | 'dottedGrid'
  | 'dottedDiamond'
  | 'shingle'
  | 'trellis'
  | 'sphere'
  | 'smallGrid'
  | 'largeGrid'
  | 'smallCheckerboard'
  | 'largeCheckerboard'
  | 'outlinedDiamondGrid'
  | 'solidDiamondGrid';

/** Shape of a {@link ShapeGradientFill}. */
export type ShapeGradientFillType = 'linear' | 'radial' | 'rectangular' | 'path';

/** Horizontal alignment of shape text; `default` leaves it to Excel (left). */
export type ShapeTextHorizontalAlignment = 'default' | 'left' | 'center' | 'right';

/**
 * Vertical alignment of shape text. The `…Centered` variants also center the
 * block of text horizontally, keeping the lines aligned with each other.
 */
export type ShapeTextVerticalAlignment =
  | 'top'
  | 'middle'
  | 'bottom'
  | 'topCentered'
  | 'middleCentered'
  | 'bottomCentered';

/**
 * Direction of shape text: `rotate90` reads top to bottom, `rotate270` bottom
 * to top, `stacked` puts one letter under the other, and `rotate90EastAsian`
 * rotates Latin text but keeps East Asian characters upright.
 */
export type ShapeTextDirection =
  | 'horizontal'
  | 'rotate90'
  | 'rotate270'
  | 'stacked'
  | 'rotate90EastAsian';

/**
 * Fill and border line of a {@link Shape}. Without a fill or line setting the
 * shape gets Excel's defaults: a white fill and a thin theme-colored line.
 *
 * Set one kind of fill. With several of them, no fill comes before a solid fill, then a pattern
 * and then a gradient, in whatever order they were set.
 *
 * @example
 * const format = new ShapeFormat()
 *   .setSolidFill(new ShapeSolidFill().setColor('yellow'))
 *   .setLine(new ShapeLine().setColor('black').setWidth(0.75));
 * Shape.textbox().setFormat(format);
 */
export class ShapeFormat {
  /** Internal native binding */
  _native: RuscShapeFormat;

  constructor() {
    this._native = new RuscShapeFormat();
  }

  /**
   * Fill the shape with a solid color. The format keeps a copy of `fill`.
   * @param fill - Solid fill
   */
  setSolidFill(fill: ShapeSolidFill): this {
    this._native.setSolidFill(fill._native);
    return this;
  }

  /**
   * Fill the shape with a pattern. The format keeps a copy of `fill`.
   * @param fill - Pattern fill
   */
  setPatternFill(fill: ShapePatternFill): this {
    this._native.setPatternFill(fill._native);
    return this;
  }

  /**
   * Fill the shape with a gradient. The format keeps a copy of `fill`.
   * @param fill - Gradient fill
   * @throws If the fill has no gradient stops
   */
  setGradientFill(fill: ShapeGradientFill): this {
    this._native.setGradientFill(fill._native);
    return this;
  }

  /** Give the shape no fill, so the cells behind it show through */
  setNoFill(): this {
    this._native.setNoFill();
    return this;
  }

  /**
   * Set the border line of the shape. The format keeps a copy of `line`.
   * @param line - Border line
   */
  setLine(line: ShapeLine): this {
    this._native.setLine(line._native);
    return this;
  }

  /** Give the shape no border line */
  setNoLine(): this {
    this._native.setNoLine();
    return this;
  }
}

/** Border line of a shape: a solid 0.75 pt line in the theme color by default. */
export class ShapeLine {
  /** Internal native binding */
  _native: RuscShapeLine;

  constructor() {
    this._native = new RuscShapeLine();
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
  setDashType(dashType: ShapeLineDashType): this {
    this._native.setDashType(dashType);
    return this;
  }

  /**
   * Set the line transparency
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

/** Solid fill of a shape, for {@link ShapeFormat.setSolidFill}. */
export class ShapeSolidFill {
  /** Internal native binding */
  _native: RuscShapeSolidFill;

  constructor() {
    this._native = new RuscShapeSolidFill();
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

/** Pattern fill of a shape, for {@link ShapeFormat.setPatternFill}. */
export class ShapePatternFill {
  /** Internal native binding */
  _native: RuscShapePatternFill;

  /** Create a pattern fill: `dotted5Percent` in the theme colors */
  constructor() {
    this._native = new RuscShapePatternFill();
  }

  /**
   * Set the pattern
   * @param pattern - Pattern type
   */
  setPattern(pattern: ShapePatternFillType): this {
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

/** Color at one position of a {@link ShapeGradientFill}. */
export class ShapeGradientStop {
  /** Internal native binding */
  _native: RuscShapeGradientStop;

  /**
   * Create a gradient stop
   * @param color - Color name, hex code or theme color
   * @param position - Integer percentage of the way along the gradient, from 0 to 100
   */
  constructor(color: Color, position: number) {
    this._native = new RuscShapeGradientStop(color, position);
  }
}

/**
 * Gradient fill of a shape: linear from top to bottom by default. It needs
 * {@link setGradientStops}.
 *
 * @example
 * new ShapeGradientFill()
 *   .setGradientStops([
 *     new ShapeGradientStop('#963735', 0),
 *     new ShapeGradientStop('#F1DCDB', 100),
 *   ])
 *   .setAngle(45);
 */
export class ShapeGradientFill {
  /** Internal native binding */
  _native: RuscShapeGradientFill;

  constructor() {
    this._native = new RuscShapeGradientFill();
  }

  /**
   * Set the shape of the gradient
   * @param gradientType - Gradient type, `'linear'` by default
   */
  setType(gradientType: ShapeGradientFillType): this {
    this._native.setType(gradientType);
    return this;
  }

  /**
   * Set the colors of the gradient. The fill keeps a copy of `stops`.
   * @param stops - 2 to 10 gradient stops
   */
  setGradientStops(stops: ShapeGradientStop[]): this {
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
 * Font of shape text, for {@link Shape.setFont}: the theme font at 11 pt by
 * default.
 */
export class ShapeFont {
  /** Internal native binding */
  _native: RuscShapeFont;

  constructor() {
    this._native = new RuscShapeFont();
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

  /** Make the text not bold */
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
 * Alignment and direction of shape text, for {@link Shape.setTextOptions}: by
 * default horizontal text at the top, with the default horizontal alignment.
 */
export class ShapeText {
  /** Internal native binding */
  _native: RuscShapeText;

  constructor() {
    this._native = new RuscShapeText();
  }

  /**
   * Set the horizontal alignment of the text
   * @param alignment - Horizontal alignment
   */
  setHorizontalAlignment(alignment: ShapeTextHorizontalAlignment): this {
    this._native.setHorizontalAlignment(alignment);
    return this;
  }

  /**
   * Set the vertical alignment of the text
   * @param alignment - Vertical alignment
   */
  setVerticalAlignment(alignment: ShapeTextVerticalAlignment): this {
    this._native.setVerticalAlignment(alignment);
    return this;
  }

  /**
   * Set the direction of the text
   * @param direction - Text direction
   */
  setDirection(direction: ShapeTextDirection): this {
    this._native.setDirection(direction);
    return this;
  }
}

/**
 * Shape class for Excel shapes (textboxes)
 *
 * @example
 * const shape = Shape.textbox();
 * shape.setText('Important Note')
 *      .setWidth(200)
 *      .setHeight(100);
 * worksheet.insertShape(0, 0, shape);
 */
export class Shape {
  /** Internal native binding */
  _native: RuscShape;

  /** Shapes are created through factories such as {@link Shape.textbox}. */
  private constructor(native: RuscShape) {
    this._native = native;
  }

  /**
   * Create a new textbox shape
   * @returns Shape instance configured as a textbox
   */
  static textbox(): Shape {
    return new Shape(RuscShape.textbox());
  }

  /**
   * Set the text content of the textbox
   * @param text - Text content
   */
  setText(text: string): this {
    this._native.setText(text);
    return this;
  }

  /**
   * Show the text of a cell in the textbox. Excel updates it when the cell changes.
   * @param cell - Cell, such as `'=Sheet1!$A$1'`, or `'=$A$1'` for the worksheet of the shape, or
   *   a defined name. {@link Shape.setText} sets the text to show until Excel updates it.
   * @throws If it isn't one cell or a name
   * @example
   * worksheet.write(0, 0, 'Total: 1,250');
   * worksheet.insertShape(2, 0, Shape.textbox().setText('Total: 1,250').setTextLink('=$A$1'));
   */
  setTextLink(cell: Formula | string): this {
    this._native.setTextLink(formulaText(cell));
    return this;
  }

  /**
   * Set the shape width in pixels
   * @param width - Width in whole pixels, from 5 to 1048576
   */
  setWidth(width: number): this {
    this._native.setWidth(width);
    return this;
  }

  /**
   * Set the shape height in pixels
   * @param height - Height in whole pixels, from 5 to 20971520
   */
  setHeight(height: number): this {
    this._native.setHeight(height);
    return this;
  }

  /**
   * Set alt text for accessibility
   * @param altText - Accessibility description
   */
  setAltText(altText: string): this {
    this._native.setAltText(altText);
    return this;
  }

  /**
   * Add a link to the shape
   * @param url - URL string, or a {@link Url} with a tip; a `Url` with a text throws,
   *   because shapes have none
   * @throws If the URL is invalid
   * @example
   * shape.setUrl(new Url('https://example.com').setTip('Open the website'));
   */
  setUrl(url: Url | string): this {
    this._native.setUrl(urlData(url));
    return this;
  }

  /**
   * Set how the shape moves and sizes with cells
   * @param option - Movement option: 'moveAndSize', 'moveOnly', 'none', or 'moveAndSizeAfter'
   */
  setObjectMovement(option: ObjectMovement): this {
    this._native.setObjectMovement(option);
    return this;
  }

  /**
   * Set the fill and border line of the shape. The shape keeps a copy of
   * `format`, so later changes to it don't affect this shape.
   * @param format - Shape format
   * @example
   * shape.setFormat(new ShapeFormat().setSolidFill(new ShapeSolidFill().setColor('yellow')));
   */
  setFormat(format: ShapeFormat): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the font of the shape text. The shape keeps a copy of `font`.
   * @param font - Shape font
   * @example
   * shape.setFont(new ShapeFont().setName('Arial').setSize(8).setBold());
   */
  setFont(font: ShapeFont): this {
    this._native.setFont(font._native);
    return this;
  }

  /**
   * Set the alignment and direction of the shape text. The shape keeps a copy
   * of `options`.
   * @param options - Text options
   * @example
   * shape.setTextOptions(new ShapeText().setHorizontalAlignment('center').setDirection('rotate270'));
   */
  setTextOptions(options: ShapeText): this {
    this._native.setTextOptions(options._native);
    return this;
  }
}
