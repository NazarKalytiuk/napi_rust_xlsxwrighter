// Cell formats.

import { RuscFormat } from './native.ts';
import type { Color } from './types.ts';

/**
 * A color in a cell format: a {@link Color}, or
 * - `default`: no color of its own, which undoes an earlier color
 * - `automatic`: Excel's "Automatic" color, which for text and borders is the system's text
 *   color, and for fills is the same as `default`
 */
export type CellColor = Color | 'default' | 'automatic';

/** Horizontal alignment options; `general`, the default, depends on the type of the value */
export type HorizontalAlign =
  | 'general'
  | 'left'
  | 'center'
  | 'right'
  | 'fill'
  | 'justify'
  | 'centerAcross'
  | 'distributed';

/** Vertical alignment options; `general`, the default, is the bottom of the cell */
export type VerticalAlign = 'general' | 'top' | 'center' | 'bottom' | 'justify' | 'distributed';

/** Border style options; `none`, the default, is no border */
export type BorderStyle =
  | 'none'
  | 'thin'
  | 'medium'
  | 'thick'
  | 'double'
  | 'dotted'
  | 'dashed'
  | 'dashDot'
  | 'dashDotDot'
  | 'slantDashDot'
  | 'mediumDashed'
  | 'mediumDashDot'
  | 'mediumDashDotDot'
  | 'hair';

/** Underline style options; `none`, the default, is no underline */
export type UnderlineStyle = 'none' | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';

/** Fill pattern options; `none`, the default, is no pattern */
export type FillPattern =
  | 'none'
  | 'solid'
  | 'mediumGray'
  | 'darkGray'
  | 'lightGray'
  | 'darkHorizontal'
  | 'darkVertical'
  | 'darkDown'
  | 'darkUp'
  | 'darkGrid'
  | 'darkTrellis'
  | 'lightHorizontal'
  | 'lightVertical'
  | 'lightDown'
  | 'lightUp'
  | 'lightGrid'
  | 'lightTrellis'
  | 'gray125'
  | 'gray0625';

/** Font theme scheme */
export type FontScheme = 'body' | 'headings' | 'none';

/**
 * Format class for cell styling with fluent API
 * All methods return `this` for method chaining
 *
 * @example
 * const format = new Format()
 *   .setBold()
 *   .setFontColor('red')
 *   .setAlign('center');
 */
export class Format {
  /** Internal native binding */
  _native: RuscFormat;

  /** Create a new format */
  constructor() {
    this._native = new RuscFormat();
  }

  // Font styling methods (return this for chaining)
  /** Set bold text */
  setBold(): this {
    this._native.setBold();
    return this;
  }
  /** Turn bold text off */
  unsetBold(): this {
    this._native.unsetBold();
    return this;
  }
  /** Set italic text */
  setItalic(): this {
    this._native.setItalic();
    return this;
  }
  /** Turn italic text off */
  unsetItalic(): this {
    this._native.unsetItalic();
    return this;
  }
  /** Set font size in points, above 0 */
  setFontSize(size: number): this {
    this._native.setFontSize(size);
    return this;
  }
  /** Set font name (e.g., 'Arial', 'Calibri', 'Times New Roman') */
  setFontName(fontName: string): this {
    this._native.setFontName(fontName);
    return this;
  }
  /** Set whether the font belongs to the body, headings, or no theme scheme */
  setFontScheme(scheme: FontScheme): this {
    this._native.setFontScheme(scheme);
    return this;
  }
  /**
   * Set the font family, a number from 0 to 14 that tells Excel which kind of font to use if the
   * font isn't installed: 1 is Roman (with serifs), 2 is Swiss (without serifs, the default),
   * 3 is Modern (monospaced), 4 is Script and 5 is Decorative. Rarely needed.
   * @example
   * format.setFontName('Consolas').setFontFamily(3);
   */
  setFontFamily(family: number): this {
    this._native.setFontFamily(family);
    return this;
  }
  /**
   * Set the character set of the font, a Windows charset number from 0 to 255, such as 128 for
   * Japanese, 204 for Cyrillic or 238 for Central European. Rarely needed: for old fonts that
   * aren't Unicode fonts.
   * @example
   * format.setFontName('Arial Cyr').setFontCharset(204);
   */
  setFontCharset(charset: number): this {
    this._native.setFontCharset(charset);
    return this;
  }
  /** Set font color using named color or hex code */
  setFontColor(color: CellColor): this {
    this._native.setFontColor(color);
    return this;
  }
  /** Set text underline style */
  setUnderline(underline: UnderlineStyle): this {
    this._native.setUnderline(underline);
    return this;
  }
  /** Set strikethrough text */
  setStrikethrough(): this {
    this._native.setStrikethrough();
    return this;
  }
  /** Turn strikethrough text off */
  unsetStrikethrough(): this {
    this._native.unsetStrikethrough();
    return this;
  }

  // Fill and background methods
  /** Set background color using named color or hex code */
  setBackgroundColor(color: CellColor): this {
    this._native.setBackgroundColor(color);
    return this;
  }
  /** Set foreground color (for patterns) using named color or hex code */
  setForegroundColor(color: CellColor): this {
    this._native.setForegroundColor(color);
    return this;
  }
  /** Set fill pattern */
  setPattern(pattern: FillPattern): this {
    this._native.setPattern(pattern);
    return this;
  }

  // Alignment and text formatting methods
  /** Set horizontal alignment */
  setAlign(align: HorizontalAlign): this {
    this._native.setAlign(align);
    return this;
  }
  /** Set vertical alignment */
  setVerticalAlign(align: VerticalAlign): this {
    this._native.setVerticalAlign(align);
    return this;
  }
  /** Enable text wrapping in the cell */
  setTextWrap(): this {
    this._native.setTextWrap();
    return this;
  }
  /** Turn text wrapping off */
  unsetTextWrap(): this {
    this._native.unsetTextWrap();
    return this;
  }
  /** Set text indentation level (a whole number from 0 to 15) */
  setIndent(indent: number): this {
    this._native.setIndent(indent);
    return this;
  }
  /** Set text rotation in whole degrees (-90 to 90, or 270 for vertical text) */
  setRotation(rotation: number): this {
    this._native.setRotation(rotation);
    return this;
  }
  /** Shrink text to fit cell */
  setShrink(): this {
    this._native.setShrink();
    return this;
  }
  /** Turn shrinking of text off */
  unsetShrink(): this {
    this._native.unsetShrink();
    return this;
  }

  // Border methods
  /** Set border style for all borders */
  setBorder(border: BorderStyle): this {
    this._native.setBorder(border);
    return this;
  }
  /** Set top border style */
  setBorderTop(border: BorderStyle): this {
    this._native.setBorderTop(border);
    return this;
  }
  /** Set bottom border style */
  setBorderBottom(border: BorderStyle): this {
    this._native.setBorderBottom(border);
    return this;
  }
  /** Set left border style */
  setBorderLeft(border: BorderStyle): this {
    this._native.setBorderLeft(border);
    return this;
  }
  /** Set right border style */
  setBorderRight(border: BorderStyle): this {
    this._native.setBorderRight(border);
    return this;
  }
  /** Set color for all borders */
  setBorderColor(color: CellColor): this {
    this._native.setBorderColor(color);
    return this;
  }
  /** Set top border color */
  setBorderTopColor(color: CellColor): this {
    this._native.setBorderTopColor(color);
    return this;
  }
  /** Set bottom border color */
  setBorderBottomColor(color: CellColor): this {
    this._native.setBorderBottomColor(color);
    return this;
  }
  /** Set left border color */
  setBorderLeftColor(color: CellColor): this {
    this._native.setBorderLeftColor(color);
    return this;
  }
  /** Set right border color */
  setBorderRightColor(color: CellColor): this {
    this._native.setBorderRightColor(color);
    return this;
  }

  // Number format
  /**
   * Set number format using Excel format strings
   * @example
   * format.setNumFormat('#,##0.00');      // Thousands separator
   * format.setNumFormat('$#,##0.00');     // Currency
   * format.setNumFormat('0.00%');         // Percentage
   * format.setNumFormat('yyyy-mm-dd');    // Date
   */
  setNumFormat(format: string): this {
    this._native.setNumFormat(format);
    return this;
  }
  /**
   * Set one of Excel's built-in number formats by its index, from 0 to 22 or from 37 to 49.
   * Excel shows some of them, such as the dates, as the regional settings of the computer say.
   * This and {@link Format.setNumFormat} set the same property, so the last call counts.
   * @example
   * format.setNumFormatIndex(2);  // 0.00
   * format.setNumFormatIndex(14); // A short date, such as 1/25/2026 or 25.01.2026
   * format.setNumFormatIndex(0);  // General
   */
  setNumFormatIndex(index: number): this {
    this._native.setNumFormatIndex(index);
    return this;
  }

  // Cell protection
  /** Unlock cell (for use with worksheet protection) */
  setUnlocked(): this {
    this._native.setUnlocked();
    return this;
  }
  /** Lock cell (cell will be protected when worksheet is protected) */
  setLocked(): this {
    this._native.setLocked();
    return this;
  }
  /** Hide formulas in cell (for use with worksheet protection) */
  setHidden(): this {
    this._native.setHidden();
    return this;
  }
  /** Show formulas in cell again */
  unsetHidden(): this {
    this._native.unsetHidden();
    return this;
  }

  /**
   * Set font script (superscript or subscript)
   * @param script - 'superscript' for X², 'subscript' for H₂O or 'none' for normal text
   * @example
   * format.setFontScript('superscript'); // X²
   * format.setFontScript('subscript');   // H₂O
   */
  setFontScript(script: 'superscript' | 'subscript' | 'none'): this {
    this._native.setFontScript(script);
    return this;
  }

  /**
   * Set diagonal border style
   * @param border - Border style
   * @example
   * format.setBorderDiagonal('thin');
   */
  setBorderDiagonal(border: BorderStyle): this {
    this._native.setBorderDiagonal(border);
    return this;
  }

  /**
   * Set diagonal border color
   * @param color - Color for diagonal border
   */
  setBorderDiagonalColor(color: CellColor): this {
    this._native.setBorderDiagonalColor(color);
    return this;
  }

  /**
   * Set diagonal border type
   * @param type - 'up' for / border, 'down' for \ border, 'both' for X, 'none' for no
   *   diagonal border
   * @example
   * format.setBorderDiagonalType('up');   // /
   * format.setBorderDiagonalType('down'); // \
   * format.setBorderDiagonalType('both'); // X
   */
  setBorderDiagonalType(type: 'up' | 'down' | 'both' | 'none'): this {
    this._native.setBorderDiagonalType(type);
    return this;
  }

  /**
   * Set reading direction for RTL languages
   * @param direction - 0=context, 1=left-to-right, 2=right-to-left
   * @example
   * format.setReadingDirection(2); // Right-to-left (Arabic, Hebrew)
   */
  setReadingDirection(direction: 0 | 1 | 2): this {
    this._native.setReadingDirection(direction);
    return this;
  }

  /**
   * Force string interpretation with leading apostrophe
   * Useful for numbers that should be treated as text
   * @example
   * format.setQuotePrefix(); // '00123 will display as 00123
   */
  setQuotePrefix(): this {
    this._native.setQuotePrefix();
    return this;
  }
  /** Turn the leading apostrophe off */
  unsetQuotePrefix(): this {
    this._native.unsetQuotePrefix();
    return this;
  }

  /**
   * Show the boolean value of the cell as a checkbox. {@link Worksheet.insertCheckbox} writes
   * the value and the format in one call.
   *
   * Excel versions without checkboxes show `TRUE` or `FALSE`.
   * @example
   * const done = new Format().setCheckbox().setAlign('center');
   * worksheet.write(1, 0, true, done);
   */
  setCheckbox(): this {
    this._native.setCheckbox();
    return this;
  }
  /** Show the boolean value of the cell as text again */
  unsetCheckbox(): this {
    this._native.unsetCheckbox();
    return this;
  }

  /**
   * Use Excel's "Hyperlink" cell style, which links have by default: underlined, in the theme's
   * link color. Call it first to change the color or the underline.
   * @example
   * const link = new Format().setHyperlink().setBold();
   * worksheet.writeUrl(0, 0, 'https://example.com', link);
   */
  setHyperlink(): this {
    this._native.setHyperlink();
    return this;
  }

  /**
   * Stop using the "Hyperlink" cell style and its link color. A color set after
   * {@link setHyperlink} and the underline stay; `setUnderline('none')` removes the underline.
   */
  unsetHyperlinkStyle(): this {
    this._native.unsetHyperlinkStyle();
    return this;
  }

  /**
   * Create a format that has the properties of this format and, where this one doesn't set a
   * property, those of `other`.
   *
   * - A property with Excel's default value, such as the alignment `'general'` or the font size
   *   11, counts as not set.
   * - What only can be on or off, such as bold text, is on if it is on in one of the formats. A
   *   cell is unlocked if one of them unlocks it.
   * - The "Hyperlink" cell style of `other` and its link color are left out, but not its
   *   underline.
   *
   * Both formats stay as they are, and later changes to them don't change the new one.
   * @example
   * const money = new Format().setNumFormat('#,##0.00').setFontColor('green');
   * const total = new Format().setBold().setFontColor('red');
   * worksheet.write(0, 0, 1234.5, total.merge(money)); // Bold, red, 1,234.50
   */
  merge(other: Format): Format {
    const merged = new Format();
    merged._native = this._native.merge(other._native);
    return merged;
  }
}
