// Fluent, chainable JavaScript API over the native bindings in ./index.js.
// tsdown compiles this file into the published wrapper.js and wrapper.d.ts,
// and into wrapper.browser.mjs, the browser entry, which loads the WebAssembly
// build through ./browser.js instead of ./index.js.

import type { Writable } from 'node:stream';

import {
  __napiBindingTarget,
  RuscButton,
  RuscChart,
  RuscChartDataLabel,
  RuscChartDataTable,
  RuscChartErrorBars,
  RuscChartFont,
  RuscChartFormat,
  RuscChartGradientFill,
  RuscChartGradientStop,
  RuscChartLayout,
  RuscChartLine,
  RuscChartMarker,
  RuscChartPatternFill,
  RuscChartPoint,
  RuscChartSeries,
  RuscChartSolidFill,
  RuscChartTrendline,
  type RuscConditionalFormat,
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
  RuscDataValidation,
  RuscDocProperties,
  RuscFilterCondition,
  RuscFormat,
  RuscFormula,
  type RuscFormulaData,
  RuscImage,
  RuscNote,
  RuscPivotTable,
  RuscPivotTableValueField,
  RuscProtectionOptions,
  RuscRichText,
  RuscShape,
  RuscShapeFont,
  RuscShapeFormat,
  RuscShapeGradientFill,
  RuscShapeGradientStop,
  RuscShapeLine,
  RuscShapePatternFill,
  RuscShapeSolidFill,
  RuscShapeText,
  RuscSparkline,
  RuscTable,
  RuscTableColumn,
  type RuscUrlData,
  RuscWorkbook,
  RuscWorksheet,
} from './index.js';

/**
 * Returns `process` on Node.js and `undefined` in browsers.
 *
 * Node.js built-in modules are looked up with `process.getBuiltinModule()` when
 * a method that needs them runs, instead of being imported, so this module also
 * loads in browsers. It returns the same module objects an import would, which
 * keeps their functions replaceable (tests stub `os.tmpdir`, for example).
 */
function nodeProcess(): NodeJS.Process | undefined {
  const candidate = globalThis.process;
  return typeof candidate?.getBuiltinModule === 'function' ? candidate : undefined;
}

/**
 * Prepares a file path for the native binding.
 *
 * The WebAssembly build reaches the file system through WASI, which resolves a
 * relative path against `/` instead of the working directory, so on Node.js the
 * path is made absolute first. That gives relative paths the same meaning in
 * both builds. The native addon gets the path unchanged.
 */
function bindingPath(path: string): string {
  if (__napiBindingTarget === 'native') {
    return path;
  }
  return nodeProcess()?.getBuiltinModule('node:path').resolve(path) ?? path;
}

function isErrnoException(error: unknown): error is NodeJS.ErrnoException {
  return error instanceof Error && 'code' in error;
}

/** A color stored as an RGB value: a named color or a `#RRGGBB` hex code */
export type RgbColor =
  | 'black'
  | 'blue'
  | 'brown'
  | 'cyan'
  | 'gray'
  | 'green'
  | 'lime'
  | 'magenta'
  | 'navy'
  | 'orange'
  | 'pink'
  | 'purple'
  | 'red'
  | 'silver'
  | 'white'
  | 'yellow'
  | `#${string}`; // Hex colors like #FF0000

/**
 * A color on the workbook theme's palette, as shown in Excel's color picker:
 * `theme:<color>:<shade>` with a column `color` from 0 to 9 and a `shade` row
 * from 0 (the theme color itself) to 5. For example, `'theme:4:0'` is
 * "Blue, Accent 1" in the default Office theme and `'theme:4:2'` is
 * "Blue, Accent 1, Lighter 60%".
 */
export type ThemeColor = `theme:${number}:${number}`;

/**
 * Color value - a named color, a `#RRGGBB` hex code, or a theme color.
 * Theme colors are accepted by cell formats (font, fill and border colors),
 * worksheet tab colors, shapes, charts and sparklines.
 */
export type Color = RgbColor | ThemeColor;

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

/** Section of a worksheet header or footer that an image is set in */
export type HeaderImagePosition = 'left' | 'center' | 'right';

/** Data validation rule type */
export type ValidationRule =
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

/** Data validation error style */
export type ValidationErrorStyle = 'stop' | 'warning' | 'information';

/**
 * A value that {@link Worksheet.write}, {@link Worksheet.writeRow} and
 * {@link Worksheet.writeRows} write to a cell. A `Date` is written as its UTC
 * date and time; `null` and `undefined` are no value.
 */
export type CellValue = string | number | boolean | Date | null | undefined;

/**
 * A date and optional time of day, taken as it is, without a time zone:
 * - a `Date` is its UTC date and time
 * - a `number` is a Unix timestamp in seconds
 * - a `string` is an ISO 8601 date with an optional time, such as `'2026-01-25'` or
 *   `'2026-01-25T12:30:00'`
 * - an object has the parts; January is month 1
 */
export type DatetimeValue =
  | Date
  | number
  | string
  | { year: number; month: number; day: number; hour?: number; min?: number; sec?: number };

/**
 * A time of day from 00:00 to 23:59:59.999: a string such as `'09:30'`, `'09:30:15'` or
 * `'09:30:15.250'`, or an object with the parts
 */
export type TimeValue = string | { hour: number; min?: number; sec?: number };

/**
 * When Excel recalculates formulas: `automatic` (the default), `manual` (only on
 * request, e.g. F9), or `partial` (automatic except for data tables).
 */
export type CalculationMode = 'automatic' | 'manual' | 'partial';

/**
 * An Excel warning (the green triangle in a cell's corner) that
 * {@link Worksheet.ignoreError} turns off:
 * - `numberStoredAsText`: a number stored as text
 * - `formulaError`: a formula that evaluates to an error, such as `#DIV/0!`
 * - `formulaDiffers`: a formula that differs from the formulas around it
 * - `formulaRefersToEmptyCells`: a formula that refers to empty cells
 * - `formulaOmitsCells`: a formula that omits cells next to its range
 * - `dataValidationError`: a value that breaks the cell's data validation
 * - `unlockedCellsWithFormula`: an unlocked cell that contains a formula
 * - `inconsistentColumnFormula`: a table cell whose formula differs from its
 *   column's formula
 * - `twoDigitTextYear`: a date stored as text with a two-digit year
 */
export type IgnoreErrorType =
  | 'numberStoredAsText'
  | 'formulaError'
  | 'formulaDiffers'
  | 'formulaRefersToEmptyCells'
  | 'formulaOmitsCells'
  | 'dataValidationError'
  | 'unlockedCellsWithFormula'
  | 'inconsistentColumnFormula'
  | 'twoDigitTextYear';

/**
 * How an image, chart, shape, button or note changes with the cells under it: it moves and sizes
 * with them, only moves, or does neither. `moveAndSizeAfter` is like `moveAndSize`, but an
 * object on hidden rows or columns gets its size only when they are shown.
 */
export type ObjectMovement = 'moveAndSize' | 'moveOnly' | 'none' | 'moveAndSizeAfter';

/**
 * How a chart or sparkline shows empty cells: as gaps, as zeros, or with a line that connects
 * the points next to them.
 */
export type EmptyCells = 'gaps' | 'zero' | 'connected';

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

/**
 * Note class for Excel cell notes (comments) with fluent API
 * All methods return `this` for method chaining
 *
 * Notes are post-it style comments that appear when hovering over a cell.
 * They show as a small red triangle in the cell corner.
 *
 * @example
 * const note = new Note('Important: Review this data')
 *   .setAuthor('John Doe')
 *   .setWidth(200)
 *   .setBackgroundColor('#FFFFE1');
 */
export class Note {
  /** Internal native binding */
  _native: RuscNote;

  /**
   * Create a new note with text
   * @param text - The text content of the note
   */
  constructor(text: string) {
    this._native = new RuscNote(text);
  }

  /**
   * Set the author name for the note (max 52 characters)
   * @param name - Author name
   */
  setAuthor(name: string): this {
    this._native.setAuthor(name);
    return this;
  }

  /**
   * Start the text of the note with the author name in bold, as Excel does
   * @param enable - On by default
   * @example
   * new Note('Checked').setAuthor('Ann').addAuthorPrefix(false); // Shows only "Checked"
   */
  addAuthorPrefix(enable: boolean): this {
    this._native.addAuthorPrefix(enable);
    return this;
  }

  /**
   * Replace the text, to use one note for several cells. The notes already inserted keep theirs.
   * @param text - New text content
   * @example
   * const note = new Note('First').setWidth(200);
   * worksheet.insertNote(0, 0, note);
   * worksheet.insertNote(1, 0, note.resetText('Second'));
   */
  resetText(text: string): this {
    this._native.resetText(text);
    return this;
  }

  /**
   * Set the width of the note in pixels
   * @param width - Width in whole pixels, from 1 to 1048576
   */
  setWidth(width: number): this {
    this._native.setWidth(width);
    return this;
  }

  /**
   * Set the height of the note in pixels
   * @param height - Height in whole pixels, from 1 to 20971520
   */
  setHeight(height: number): this {
    this._native.setHeight(height);
    return this;
  }

  /**
   * Set the background color of the note. Notes don't take theme colors.
   * @param color - Color name or hex code
   */
  setBackgroundColor(color: RgbColor): this {
    this._native.setBackgroundColor(color);
    return this;
  }

  /**
   * Set the font of the note text (Tahoma by default)
   * @param name - Font name, e.g. 'Arial'
   */
  setFontName(name: string): this {
    this._native.setFontName(name);
    return this;
  }

  /**
   * Set the font size of the note text (8 by default)
   * @param size - Font size in points, above 0
   */
  setFontSize(size: number): this {
    this._native.setFontSize(size);
    return this;
  }

  /**
   * Make the note visible by default (normally hidden until hover)
   * @param visible - True to show by default, false to show on hover
   */
  setVisible(visible: boolean): this {
    this._native.setVisible(visible);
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
}

/**
 * Formula class for Excel formulas with fluent API
 *
 * @example
 * const formula = new Formula('=SUM(A1:A10)');
 * const formulaWithResult = new Formula('=2+2').setResult('4');
 */
export class Formula {
  /**
   * Internal formula data passed to the native writer. A `Formula` is plain
   * JavaScript data, so creating one per row allocates no Rust memory.
   */
  readonly _data: RuscFormulaData;

  /**
   * Create a new formula
   * @param formula - Excel formula string (e.g., '=SUM(A1:A10)')
   */
  constructor(formula: string) {
    this._data = { formula };
  }

  /**
   * Set the result value for applications that don't auto-calculate formulas
   * @param result - The calculated result as a string
   */
  setResult(result: string): this {
    this._data.result = result;
    return this;
  }
}

/** The data the native formula writers take for a `Formula` or a formula string. */
function formulaData(formula: Formula | string): RuscFormulaData {
  return typeof formula === 'string' ? { formula } : formula._data;
}

/** The text of a `Formula` or a formula string. */
function formulaText(formula: Formula | string): string {
  return formulaData(formula).formula;
}

/**
 * Link with a display text and a tip, for {@link Worksheet.writeUrl},
 * {@link Worksheet.writeUrlWithText}, {@link Image.setUrl} and {@link Shape.setUrl}
 *
 * The link is checked when it is written. It can be a web address (`https://`, `ftp://`,
 * `mailto:`), a cell in the workbook (`internal:Sheet2!A1`) or a file
 * (`file:///C:\\Reports\\May.xlsx`), up to 2080 characters.
 *
 * @example
 * const url = new Url('https://example.com/report')
 *   .setText('Report')
 *   .setTip('Opens the monthly report');
 * worksheet.writeUrl(0, 0, url);
 */
export class Url {
  /**
   * Internal link data passed to the native writer. A `Url` is plain JavaScript
   * data, so creating one per row allocates no Rust memory.
   */
  readonly _data: RuscUrlData;

  /**
   * Create a new link
   * @param url - URL string (https://, mailto:, file:// or internal:Sheet1!A1)
   */
  constructor(url: string) {
    this._data = { url };
  }

  /**
   * Set the text that the cell shows instead of the link. Images have no such text and
   * reject a link with one.
   * @param text - Display text, up to 32,767 characters like any cell text; the cell shows
   *   the link if it is empty
   */
  setText(text: string): this {
    this._data.text = text;
    return this;
  }

  /**
   * Set the tip that Excel shows when the mouse is over the link, instead of the address
   * @param tip - Tip text, up to 255 characters; a longer one makes writing the link throw
   */
  setTip(tip: string): this {
    this._data.tip = tip;
    return this;
  }
}

/** The link as the native writers take it. */
function urlData(url: Url | string): RuscUrlData | string {
  return typeof url === 'string' ? url : url._data;
}

/**
 * DataValidation class for restricting cell input with fluent API
 *
 * Allows you to create dropdown lists, number ranges, date validation, etc.
 *
 * Whole and decimal numbers, dates, times and text lengths have the same six methods. For
 * dates these are `allowDate`, `allowDateBetween`, `allowDateNotBetween` and, to compare with
 * formulas or cells, `allowDateFormula`, `allowDateFormulaBetween` and
 * `allowDateFormulaNotBetween`. The last `allow*` call replaces earlier ones.
 *
 * @example
 * // Dropdown list
 * const validation = new DataValidation()
 *   .allowListStrings(['Option 1', 'Option 2', 'Option 3'])
 *   .setInputTitle('Select an option')
 *   .setInputMessage('Choose from the dropdown');
 *
 * @example
 * // Number range
 * const validation = new DataValidation()
 *   .allowWholeNumberBetween(1, 100)
 *   .setErrorTitle('Invalid number')
 *   .setErrorMessage('Please enter a number between 1 and 100');
 *
 * @example
 * // Dates from a day until the one in cell B1
 * const validation = new DataValidation().allowDateFormulaBetween('=DATE(2026,1,1)', '=$B$1');
 */
export class DataValidation {
  /** Internal native binding */
  _native: RuscDataValidation;

  /** Create a new data validation */
  constructor() {
    this._native = new RuscDataValidation();
  }

  /**
   * Allow whole number validation with a rule
   * @param rule - Validation rule type
   * @param value - Comparison value (a whole number from -2147483648 to 2147483647)
   */
  allowWholeNumber(rule: ValidationRule, value: number): this {
    this._native.allowWholeNumber(rule, value);
    return this;
  }

  /**
   * Allow whole number validation between min and max
   * @param min - Minimum value (inclusive), a whole number from -2147483648 to 2147483647
   * @param max - Maximum value (inclusive), with the same limits
   */
  allowWholeNumberBetween(min: number, max: number): this {
    this._native.allowWholeNumberBetween(min, max);
    return this;
  }

  /**
   * Allow a whole number that is not between min and max
   * @param min - Minimum value (a whole number)
   * @param max - Maximum value (a whole number)
   */
  allowWholeNumberNotBetween(min: number, max: number): this {
    this._native.allowWholeNumberNotBetween(min, max);
    return this;
  }

  /**
   * Allow a whole number that matches a rule against a formula, such as a cell reference
   * @param rule - Validation rule type
   * @param formula - Formula giving the value to compare with (e.g., '=$B$1')
   */
  allowWholeNumberFormula(rule: ValidationRule, formula: Formula | string): this {
    this._native.allowWholeNumberFormula(rule, formulaText(formula));
    return this;
  }

  /**
   * Allow a whole number between the results of two formulas
   * @param min - Formula giving the minimum (inclusive)
   * @param max - Formula giving the maximum (inclusive)
   */
  allowWholeNumberFormulaBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowWholeNumberFormula('between', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow a whole number that is not between the results of two formulas
   * @param min - Formula giving the minimum
   * @param max - Formula giving the maximum
   */
  allowWholeNumberFormulaNotBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowWholeNumberFormula('notBetween', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow decimal number validation with a rule
   * @param rule - Validation rule type
   * @param value - Comparison value (a finite number)
   */
  allowDecimalNumber(rule: ValidationRule, value: number): this {
    this._native.allowDecimalNumber(rule, value);
    return this;
  }

  /**
   * Allow decimal number validation between min and max
   * @param min - Minimum value (inclusive), a finite number
   * @param max - Maximum value (inclusive), a finite number
   */
  allowDecimalNumberBetween(min: number, max: number): this {
    this._native.allowDecimalNumberBetween(min, max);
    return this;
  }

  /**
   * Allow a decimal number that is not between min and max
   * @param min - Minimum value
   * @param max - Maximum value
   */
  allowDecimalNumberNotBetween(min: number, max: number): this {
    this._native.allowDecimalNumberNotBetween(min, max);
    return this;
  }

  /**
   * Allow a decimal number that matches a rule against a formula, such as a cell reference
   * @param rule - Validation rule type
   * @param formula - Formula giving the value to compare with (e.g., '=$B$1')
   */
  allowDecimalNumberFormula(rule: ValidationRule, formula: Formula | string): this {
    this._native.allowDecimalNumberFormula(rule, formulaText(formula));
    return this;
  }

  /**
   * Allow a decimal number between the results of two formulas
   * @param min - Formula giving the minimum (inclusive)
   * @param max - Formula giving the maximum (inclusive)
   */
  allowDecimalNumberFormulaBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowDecimalNumberFormula('between', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow a decimal number that is not between the results of two formulas
   * @param min - Formula giving the minimum
   * @param max - Formula giving the maximum
   */
  allowDecimalNumberFormulaNotBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowDecimalNumberFormula('notBetween', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow a date that matches a rule
   * @param rule - Validation rule type
   * @param date - Date to compare with, from 1900 to 9999; it can have a time of day
   * @example
   * new DataValidation().allowDate('greaterThanOrEqual', '2026-01-01');
   */
  allowDate(rule: ValidationRule, date: DatetimeValue): this {
    this._native.allowDate(rule, date);
    return this;
  }

  /**
   * Allow a date between min and max
   * @param min - Minimum date (inclusive)
   * @param max - Maximum date (inclusive)
   */
  allowDateBetween(min: DatetimeValue, max: DatetimeValue): this {
    this._native.allowDate('between', min, max);
    return this;
  }

  /**
   * Allow a date that is not between min and max
   * @param min - Minimum date
   * @param max - Maximum date
   */
  allowDateNotBetween(min: DatetimeValue, max: DatetimeValue): this {
    this._native.allowDate('notBetween', min, max);
    return this;
  }

  /**
   * Allow a date that matches a rule against a formula, such as a cell reference
   * @param rule - Validation rule type
   * @param formula - Formula giving the value to compare with (e.g., '=TODAY()')
   */
  allowDateFormula(rule: ValidationRule, formula: Formula | string): this {
    this._native.allowDateFormula(rule, formulaText(formula));
    return this;
  }

  /**
   * Allow a date between the results of two formulas
   * @param min - Formula giving the minimum (inclusive)
   * @param max - Formula giving the maximum (inclusive)
   */
  allowDateFormulaBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowDateFormula('between', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow a date that is not between the results of two formulas
   * @param min - Formula giving the minimum
   * @param max - Formula giving the maximum
   */
  allowDateFormulaNotBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowDateFormula('notBetween', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow a time of day that matches a rule
   * @param rule - Validation rule type
   * @param time - Time to compare with
   * @example
   * new DataValidation().allowTimeBetween('09:00', { hour: 17, min: 30 });
   */
  allowTime(rule: ValidationRule, time: TimeValue): this {
    this._native.allowTime(rule, time);
    return this;
  }

  /**
   * Allow a time of day between min and max
   * @param min - Minimum time (inclusive)
   * @param max - Maximum time (inclusive)
   */
  allowTimeBetween(min: TimeValue, max: TimeValue): this {
    this._native.allowTime('between', min, max);
    return this;
  }

  /**
   * Allow a time of day that is not between min and max
   * @param min - Minimum time
   * @param max - Maximum time
   */
  allowTimeNotBetween(min: TimeValue, max: TimeValue): this {
    this._native.allowTime('notBetween', min, max);
    return this;
  }

  /**
   * Allow a time of day that matches a rule against a formula, such as a cell reference
   * @param rule - Validation rule type
   * @param formula - Formula giving the value to compare with (e.g., '=$B$1')
   */
  allowTimeFormula(rule: ValidationRule, formula: Formula | string): this {
    this._native.allowTimeFormula(rule, formulaText(formula));
    return this;
  }

  /**
   * Allow a time of day between the results of two formulas
   * @param min - Formula giving the minimum (inclusive)
   * @param max - Formula giving the maximum (inclusive)
   */
  allowTimeFormulaBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowTimeFormula('between', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow a time of day that is not between the results of two formulas
   * @param min - Formula giving the minimum
   * @param max - Formula giving the maximum
   */
  allowTimeFormulaNotBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowTimeFormula('notBetween', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow text whose length (number of characters) matches a rule.
   * Excel shows this as a "Text length" validation.
   * @param rule - Validation rule type
   * @param length - Length to compare with (a non-negative integer)
   * @example
   * new DataValidation().allowTextLength('lessThanOrEqual', 40);
   */
  allowTextLength(rule: ValidationRule, length: number): this {
    this._native.allowTextLength(rule, length);
    return this;
  }

  /**
   * Allow text whose length is between min and max
   * @param min - Minimum length (inclusive, a non-negative integer)
   * @param max - Maximum length (inclusive, a non-negative integer)
   */
  allowTextLengthBetween(min: number, max: number): this {
    this._native.allowTextLengthBetween(min, max);
    return this;
  }

  /**
   * Allow text whose length is not between min and max
   * @param min - Minimum length (a non-negative integer)
   * @param max - Maximum length (a non-negative integer)
   */
  allowTextLengthNotBetween(min: number, max: number): this {
    this._native.allowTextLengthNotBetween(min, max);
    return this;
  }

  /**
   * Allow text whose length matches a rule against a formula, such as a cell
   * reference holding the limit
   * @param rule - Validation rule type
   * @param formula - Formula giving the length (e.g., '=$B$1')
   */
  allowTextLengthFormula(rule: ValidationRule, formula: Formula | string): this {
    this._native.allowTextLengthFormula(rule, formulaText(formula));
    return this;
  }

  /**
   * Allow text whose length is between the results of two formulas
   * @param min - Formula giving the minimum (inclusive)
   * @param max - Formula giving the maximum (inclusive)
   */
  allowTextLengthFormulaBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowTextLengthFormula('between', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow text whose length is not between the results of two formulas
   * @param min - Formula giving the minimum
   * @param max - Formula giving the maximum
   */
  allowTextLengthFormulaNotBetween(min: Formula | string, max: Formula | string): this {
    this._native.allowTextLengthFormula('notBetween', formulaText(min), formulaText(max));
    return this;
  }

  /**
   * Allow list validation with an array of strings (creates dropdown)
   * @param list - Array of allowed values (max 255 chars total)
   */
  allowListStrings(list: string[]): this {
    this._native.allowListStrings(list);
    return this;
  }

  /**
   * Allow list validation from a cell range formula
   * @param formula - Cell range formula (e.g., '=$A$1:$A$10')
   */
  allowListFormula(formula: Formula | string): this {
    this._native.allowListFormula(formulaText(formula));
    return this;
  }

  /**
   * Allow custom formula validation
   * @param formula - Excel formula that returns true/false
   */
  allowCustom(formula: Formula | string): this {
    this._native.allowCustom(formulaText(formula));
    return this;
  }

  /**
   * Allow any value (mainly used for displaying input messages)
   */
  allowAnyValue(): this {
    this._native.allowAnyValue();
    return this;
  }

  /**
   * Set whether to ignore blank cells
   * @param enable - True to allow blank cells (default: true)
   */
  ignoreBlank(enable: boolean): this {
    this._native.ignoreBlank(enable);
    return this;
  }

  /**
   * Set whether to show dropdown arrow for list validations
   * @param enable - True to show dropdown (default: true)
   */
  showDropdown(enable: boolean): this {
    this._native.showDropdown(enable);
    return this;
  }

  /**
   * Set whether to show input message when cell is selected
   * @param enable - True to show message (default: true)
   */
  showInputMessage(enable: boolean): this {
    this._native.showInputMessage(enable);
    return this;
  }

  /**
   * Set whether to show error message on invalid input
   * @param enable - True to show message (default: true)
   */
  showErrorMessage(enable: boolean): this {
    this._native.showErrorMessage(enable);
    return this;
  }

  /**
   * Set the input message title (shown when cell is selected)
   * @param title - Title text (max 32 characters)
   */
  setInputTitle(title: string): this {
    this._native.setInputTitle(title);
    return this;
  }

  /**
   * Set the input message text (shown when cell is selected)
   * @param message - Message text (max 255 characters)
   */
  setInputMessage(message: string): this {
    this._native.setInputMessage(message);
    return this;
  }

  /**
   * Set the error message title (shown on invalid input)
   * @param title - Title text (max 32 characters)
   */
  setErrorTitle(title: string): this {
    this._native.setErrorTitle(title);
    return this;
  }

  /**
   * Set the error message text (shown on invalid input)
   * @param message - Message text (max 255 characters)
   */
  setErrorMessage(message: string): this {
    this._native.setErrorMessage(message);
    return this;
  }

  /**
   * Set the error dialog style
   * @param style - Error style: 'stop' (red X), 'warning' (yellow !), or 'information' (blue i)
   */
  setErrorStyle(style: ValidationErrorStyle): this {
    this._native.setErrorStyle(style);
    return this;
  }

  /**
   * Apply the validation to several separate ranges. They replace the range given to
   * {@link Worksheet.addDataValidation}.
   * @param range - Cells and ranges separated by spaces or commas, with or without `$`,
   *   such as `'B3:D6 I3:K6'` or `'$B$3:$D$6,$I$3:$K$6'`
   */
  setMultiRange(range: string): this {
    this._native.setMultiRange(range);
    return this;
  }
}

/**
 * Comparison of a custom filter in a {@link FilterCondition}. The criteria from
 * `beginsWith` on compare only text, not numbers.
 */
export type FilterCriteria =
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'greaterThanOrEqual'
  | 'lessThan'
  | 'lessThanOrEqual'
  | 'beginsWith'
  | 'notBeginsWith'
  | 'endsWith'
  | 'notEndsWith'
  | 'contains'
  | 'notContains';

/**
 * Condition for a column of an autofilter, set with {@link Worksheet.filterColumn}
 *
 * It is either a list of the values to show, or one or two custom filters such as
 * "greater than 4000". Excel has no mix of both, so adding one to the other throws. Upper and
 * lower case are the same. It makes no difference whether a filter has the number 5 or the
 * text `'5'`.
 *
 * @example
 * // Cells with one of the values, and blank cells
 * const regions = new FilterCondition()
 *   .addListFilter('East')
 *   .addListFilter('West')
 *   .addListBlanksFilter();
 *
 * @example
 * // Numbers from 4000 to 8000
 * const sales = new FilterCondition()
 *   .addCustomFilter('greaterThanOrEqual', 4000)
 *   .addCustomFilter('lessThanOrEqual', 8000);
 */
export class FilterCondition {
  /** Internal native binding */
  _native: RuscFilterCondition;

  /** Create a filter condition; it needs at least one filter */
  constructor() {
    this._native = new RuscFilterCondition();
  }

  /**
   * Show the cells with a value, besides those of earlier calls
   * @param value - Text or number. Excel compares it with the text that a cell displays, so
   *   use custom filters for numbers with a number format such as `$#,##0`. Numbers between
   *   -0.01 and 0.01 are written as `5E-3`, which cells don't display: pass the text `'0.005'`.
   * @throws If the text is blank, the number isn't finite or there is a custom filter
   */
  addListFilter(value: string | number): this {
    this._native.addListFilter(value);
    return this;
  }

  /**
   * Show blank cells: empty ones and those with only spaces
   * @throws If there is a custom filter
   */
  addListBlanksFilter(): this {
    this._native.addListBlanksFilter();
    return this;
  }

  /**
   * Show the cells that compare to a value. Two custom filters must both match, unless
   * {@link FilterCondition.addCustomBooleanOr} is called.
   *
   * With `equal`, `notEqual` and the criteria that compare only text, Excel takes `*` for any
   * characters and `?` for one; `~` before them makes them plain. To show all cells that
   * aren't blank, use `'notEqual'` with one space, `' '`.
   *
   * {@link Worksheet.filterColumn} can't hide rows automatically for wildcards, and for spaces
   * around the text of the criteria from `beginsWith` on.
   * @param criteria - Comparison
   * @param value - Text or number to compare with
   * @throws If there are two custom filters already or a list filter, or the value is blank
   *   text or a number that isn't finite
   */
  addCustomFilter(criteria: FilterCriteria, value: string | number): this {
    this._native.addCustomFilter(criteria, value);
    return this;
  }

  /**
   * Show the cells that match one of two custom filters instead of both
   * @example
   * const extremes = new FilterCondition()
   *   .addCustomFilter('lessThan', 1000)
   *   .addCustomFilter('greaterThan', 9000)
   *   .addCustomBooleanOr();
   */
  addCustomBooleanOr(): this {
    this._native.addCustomBooleanOr();
    return this;
  }
}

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

/**
 * Protection Options for worksheet protection
 * Configure granular permissions for protected worksheets
 *
 * @example
 * const options = new ProtectionOptions()
 *   .setInsertRows(true)
 *   .setInsertColumns(true)
 *   .setFormatCells(false);
 * worksheet.protectWithOptions(options);
 */
export class ProtectionOptions {
  /** Internal native binding */
  _native: RuscProtectionOptions;

  /** Create a new ProtectionOptions with default settings */
  constructor() {
    this._native = new RuscProtectionOptions();
  }

  /**
   * Allow or prevent selecting locked cells (default: true)
   * @param allow - true to allow, false to prevent
   */
  setSelectLockedCells(allow: boolean): this {
    this._native.setSelectLockedCells(allow);
    return this;
  }

  /**
   * Allow or prevent selecting unlocked cells (default: true)
   * @param allow - true to allow, false to prevent
   */
  setSelectUnlockedCells(allow: boolean): this {
    this._native.setSelectUnlockedCells(allow);
    return this;
  }

  /**
   * Allow or prevent formatting cells (default: false)
   * @param allow - true to allow, false to prevent
   */
  setFormatCells(allow: boolean): this {
    this._native.setFormatCells(allow);
    return this;
  }

  /**
   * Allow or prevent formatting columns (default: false)
   * @param allow - true to allow, false to prevent
   */
  setFormatColumns(allow: boolean): this {
    this._native.setFormatColumns(allow);
    return this;
  }

  /**
   * Allow or prevent formatting rows (default: false)
   * @param allow - true to allow, false to prevent
   */
  setFormatRows(allow: boolean): this {
    this._native.setFormatRows(allow);
    return this;
  }

  /**
   * Allow or prevent inserting columns (default: false)
   * @param allow - true to allow, false to prevent
   */
  setInsertColumns(allow: boolean): this {
    this._native.setInsertColumns(allow);
    return this;
  }

  /**
   * Allow or prevent inserting rows (default: false)
   * @param allow - true to allow, false to prevent
   */
  setInsertRows(allow: boolean): this {
    this._native.setInsertRows(allow);
    return this;
  }

  /**
   * Allow or prevent inserting hyperlinks (default: false)
   * @param allow - true to allow, false to prevent
   */
  setInsertLinks(allow: boolean): this {
    this._native.setInsertLinks(allow);
    return this;
  }

  /**
   * Allow or prevent deleting columns (default: false)
   * @param allow - true to allow, false to prevent
   */
  setDeleteColumns(allow: boolean): this {
    this._native.setDeleteColumns(allow);
    return this;
  }

  /**
   * Allow or prevent deleting rows (default: false)
   * @param allow - true to allow, false to prevent
   */
  setDeleteRows(allow: boolean): this {
    this._native.setDeleteRows(allow);
    return this;
  }

  /**
   * Allow or prevent sorting data (default: false)
   * @param allow - true to allow, false to prevent
   */
  setSort(allow: boolean): this {
    this._native.setSort(allow);
    return this;
  }

  /**
   * Allow or prevent using autofilters (default: false)
   * @param allow - true to allow, false to prevent
   */
  setUseAutofilter(allow: boolean): this {
    this._native.setUseAutofilter(allow);
    return this;
  }

  /**
   * Allow or prevent using pivot tables (default: false)
   * @param allow - true to allow, false to prevent
   */
  setUsePivotTables(allow: boolean): this {
    this._native.setUsePivotTables(allow);
    return this;
  }

  /**
   * Allow or prevent editing scenarios (default: false)
   * @param allow - true to allow, false to prevent
   */
  setEditScenarios(allow: boolean): this {
    this._native.setEditScenarios(allow);
    return this;
  }

  /**
   * Allow or prevent editing objects like images (default: false)
   *
   * In a chartsheet it is the other way round, as in Excel's dialog there: true protects the
   * objects, such as text boxes on the chart.
   * @param allow - true to allow, false to prevent
   */
  setEditObjects(allow: boolean): this {
    this._native.setEditObjects(allow);
    return this;
  }

  /**
   * Protect the contents of a chartsheet, which are the chart and its data (default: true).
   * Worksheets ignore it.
   * @param protect - true to protect the contents, false to allow changes
   */
  setContents(protect: boolean): this {
    this._native.setContents(protect);
    return this;
  }
}

/**
 * Image for inserting images into worksheets
 * Supports PNG, JPG, GIF, and BMP formats
 *
 * @example
 * const image = new Image('logo.png');
 * image.setWidth(200).setHeight(100);
 * worksheet.insertImage(0, 0, image);
 */
export class Image {
  /** Internal native binding */
  _native: RuscImage;

  /**
   * Create a new Image from a file path
   * @param path - Path to the image file (PNG, JPG, GIF, or BMP)
   * @throws Error if file cannot be read or format is unsupported
   */
  constructor(path: string) {
    this._native = RuscImage.new(bindingPath(path));
  }

  /**
   * Create an Image from a buffer
   * @param buffer - Buffer or Uint8Array containing image data
   * @returns Image instance
   * @example
   * const buffer = fs.readFileSync('logo.png');
   * const image = Image.fromBuffer(buffer);
   *
   * @example
   * // In a browser
   * const response = await fetch('/logo.png');
   * const image = Image.fromBuffer(new Uint8Array(await response.arrayBuffer()));
   */
  static fromBuffer(buffer: Uint8Array): Image {
    // Bypasses the path-based constructor; the native image comes from the buffer.
    const image: Image = Object.create(Image.prototype);
    image._native = RuscImage.newFromBuffer(buffer);
    return image;
  }

  /**
   * Get the width of the image file. Like {@link height}, it stays the same when the
   * image is scaled or given another size.
   * @returns Width in pixels
   * @example
   * // Show the image at half its size
   * image.setWidth(Math.round(image.width() / 2)).setHeight(Math.round(image.height() / 2));
   */
  width(): number {
    return this._native.width();
  }

  /**
   * Get the height of the image file, whatever size the image is given
   * @returns Height in pixels
   */
  height(): number {
    return this._native.height();
  }

  /**
   * Get the horizontal resolution of the image file. Excel shows an image of another
   * resolution than 96 DPI scaled by `96 / widthDpi()`.
   * @returns Dots per inch; 96 if the file doesn't specify it
   */
  widthDpi(): number {
    return this._native.widthDpi();
  }

  /**
   * Get the vertical resolution of the image file
   * @returns Dots per inch; 96 if the file doesn't specify it
   */
  heightDpi(): number {
    return this._native.heightDpi();
  }

  /**
   * Set the width of the image in pixels
   * @param width - Width in whole pixels, from 1 to 1048576
   * @returns this for method chaining
   */
  setWidth(width: number): this {
    this._native.setWidth(width);
    return this;
  }

  /**
   * Set the height of the image in pixels
   * @param height - Height in whole pixels, from 1 to 20971520
   * @returns this for method chaining
   */
  setHeight(height: number): this {
    this._native.setHeight(height);
    return this;
  }

  /**
   * Scale the width of the image
   * @param scale - Factor above 0 (e.g., 1.5 for 150%). The scaled image can't be larger
   *   than a worksheet: 1048576 x 20971520 pixels.
   * @returns this for method chaining
   */
  setScaleWidth(scale: number): this {
    this._native.setScaleWidth(scale);
    return this;
  }

  /**
   * Scale the height of the image
   * @param scale - Factor above 0 (e.g., 0.5 for 50%). The scaled image can't be larger
   *   than a worksheet: 1048576 x 20971520 pixels.
   * @returns this for method chaining
   */
  setScaleHeight(scale: number): this {
    this._native.setScaleHeight(scale);
    return this;
  }

  /**
   * Scale the image to a specific size
   * @param width - Target width in pixels, above 0 and up to 1048576
   * @param height - Target height in pixels, above 0 and up to 20971520
   * @param keepAspectRatio - Whether to maintain aspect ratio (default: true)
   * @returns this for method chaining
   * @example
   * image.setScaleToSize(300, 200, true);
   */
  setScaleToSize(width: number, height: number, keepAspectRatio: boolean = true): this {
    this._native.setScaleToSize(width, height, keepAspectRatio);
    return this;
  }

  /**
   * Set alt text for the image (for accessibility)
   * @param altText - Descriptive text for the image
   * @returns this for method chaining
   */
  setAltText(altText: string): this {
    this._native.setAltText(altText);
    return this;
  }

  /**
   * Mark the image as decorative (no alt text required)
   * @param enable - true to mark as decorative
   * @returns this for method chaining
   */
  setDecorative(enable: boolean): this {
    this._native.setDecorative(enable);
    return this;
  }

  /**
   * Set how the image moves and sizes with cells
   * @param option - 'moveAndSize' | 'moveOnly' | 'none' | 'moveAndSizeAfter'
   * @returns this for method chaining
   * @example
   * image.setObjectMovement('moveOnly'); // Image moves but doesn't resize with cells
   */
  setObjectMovement(option: ObjectMovement): this {
    this._native.setObjectMovement(option);
    return this;
  }

  /**
   * Add a URL link to the image
   * @param url - URL string, or a {@link Url} with a tip; a `Url` with a text throws,
   *   because images have none
   * @returns this for method chaining
   * @example
   * image.setUrl('https://example.com');
   *
   * @example
   * image.setUrl(new Url('https://example.com').setTip('Open the website'));
   */
  setUrl(url: Url | string): this {
    this._native.setUrl(urlData(url));
    return this;
  }
}

/**
 * Rich Text for multi-format text in a single cell
 *
 * @example
 * const richText = new RichText()
 *   .addSegment('This is ', defaultFormat)
 *   .addSegment('bold', boldFormat)
 *   .addSegment(' and this is ', defaultFormat)
 *   .addSegment('italic', italicFormat);
 * worksheet.writeRichString(0, 0, richText);
 */
export class RichText {
  /**
   * Internal `[text, format]` segments passed to the native writer. A
   * `RichText` is plain JavaScript data, so creating one per row allocates no
   * Rust memory.
   */
  readonly _segments: [text: string, format: RuscFormat | undefined][] = [];

  /**
   * Add a text segment with formatting. The format is read when the rich text
   * is written, as the format of any other write is.
   * @param text - The text content
   * @param format - Optional format to apply to this segment; without one the
   *   segment uses the default cell font
   * @returns this for method chaining
   * @example
   * richText.addSegment('Hello ', normalFormat)
   *         .addSegment('World', boldFormat);
   */
  addSegment(text: string, format?: Format): this {
    this._segments.push([text, format?._native]);
    return this;
  }
}

/** Options of {@link Worksheet.unprotectRange}. */
export interface UnprotectRangeOptions {
  /** Name of the range, unique in the worksheet (default: `Range1`, `Range2`, etc.) */
  name?: string;
  /** Password that users need to edit the range (default: none) */
  password?: string;
}

/** What a {@link Worksheet} and a {@link Chartsheet} have in common. */
abstract class Sheet {
  /** Internal native binding */
  _native: RuscWorksheet;

  /** @internal */
  constructor(nativeWorksheet: RuscWorksheet) {
    this._native = nativeWorksheet;
  }

  /**
   * Get the worksheet name
   * @returns The name set with `addWorksheet()` or {@link setName}, or
   *   the default name, such as `Sheet1`
   * @example
   * workbook.addWorksheet().name(); // 'Sheet1'
   */
  name(): string {
    return this._native.name();
  }

  /**
   * Set the worksheet name
   * @param name - Worksheet name
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /**
   * Set the worksheet tab color
   * @param color - Color name, hex code or theme color, or `'default'` for no color
   * @example
   * worksheet.setTabColor('red');
   * worksheet.setTabColor('#FF0000');
   */
  setTabColor(color: Color | 'default'): this {
    this._native.setTabColor(color);
    return this;
  }

  /**
   * Hide or show the worksheet
   *
   * A hidden worksheet can't be active or selected. The first worksheet is the
   * active one by default and is shown when the workbook is saved, so to hide it,
   * make another one active with {@link setActive}.
   * @param enable - True to hide worksheet, false to show
   * @example
   * worksheet.setHidden(true); // Hide worksheet
   */
  setHidden(enable: boolean): this {
    this._native.setHidden(enable);
    return this;
  }

  /**
   * Hide the worksheet so that users can't unhide it in Excel, only VBA code can, or
   * show it. What {@link setHidden} says about the first worksheet applies
   * here too.
   * @param enable - True to hide worksheet, false to show
   * @example
   * worksheet.setVeryHidden(true);
   */
  setVeryHidden(enable: boolean): this {
    this._native.setVeryHidden(enable);
    return this;
  }

  /**
   * Make this the worksheet that is shown when the workbook is opened; by default it
   * is the first one. This also selects the worksheet and shows it if it is hidden.
   *
   * Activate one worksheet only: others that were activated stay selected, even after
   * `setActive(false)`, until {@link setSelected} deselects them. Saving
   * a workbook without an active worksheet activates the first one.
   * @param enable - True to make the worksheet active, false to undo it
   * @example
   * workbook.addWorksheet('Summary').setActive(true);
   */
  setActive(enable: boolean): this {
    this._native.setActive(enable);
    return this;
  }

  /**
   * Select the worksheet tab. Selected worksheets are grouped with the active one, and
   * in Excel an edit or a print applies to the whole group. This also shows the
   * worksheet if it is hidden. The active worksheet is always selected.
   * @param enable - True to select the worksheet, false to deselect it
   * @example
   * worksheet.setSelected(true);
   */
  setSelected(enable: boolean): this {
    this._native.setSelected(enable);
    return this;
  }

  /**
   * Make this the leftmost worksheet tab that is visible in the tab bar when the
   * workbook is opened, for workbooks with more tabs than fit. This also shows the
   * worksheet if it is hidden. The last worksheet set this way counts. Once the
   * workbook is saved, only another worksheet can replace it.
   * @param enable - True to make it the first visible tab, false to undo it
   * @example
   * worksheet.setFirstTab(true);
   */
  setFirstTab(enable: boolean): this {
    this._native.setFirstTab(enable);
    return this;
  }

  /**
   * Set the worksheet zoom level
   * @param zoom - Zoom percentage, a whole number from 10 to 400
   * @example
   * worksheet.setZoom(150); // 150% zoom
   */
  setZoom(zoom: number): this {
    this._native.setZoom(zoom);
    return this;
  }

  /**
   * Set paper size for printing
   * @param paperSize - Paper size code (1=Letter, 5=Legal, 9=A4, 11=A5, etc.), from 0 to 255
   */
  setPaperSize(paperSize: number): this {
    this._native.setPaperSize(paperSize);
    return this;
  }

  /**
   * Set page orientation to portrait
   */
  setPortrait(): this {
    this._native.setPortrait();
    return this;
  }

  /**
   * Set page orientation to landscape
   */
  setLandscape(): this {
    this._native.setLandscape();
    return this;
  }

  /**
   * Set page margins for printing (in inches). -1 keeps a margin as it is.
   * @param left - Left margin
   * @param right - Right margin
   * @param top - Top margin
   * @param bottom - Bottom margin
   * @param header - Header margin
   * @param footer - Footer margin
   */
  setMargins(
    left: number,
    right: number,
    top: number,
    bottom: number,
    header: number,
    footer: number,
  ): this {
    this._native.setMargins(left, right, top, bottom, header, footer);
    return this;
  }

  /**
   * Set header text for printing
   * @param header - Header text (use &L, &C, &R for left/center/right, &P for page number, &D for
   *   date, &[Picture] for the place of {@link setHeaderImage})
   * @throws If a section with an image has no `&[Picture]` in the new text
   * @example
   * worksheet.setHeader('&CReport Title'); // Centered header
   * worksheet.setHeader('&LCompany&CTitle&RPage &P'); // Left, center, and right
   */
  setHeader(header: string): this {
    this._native.setHeader(header);
    return this;
  }

  /**
   * Set footer text for printing
   * @param footer - Footer text (use &L, &C, &R for left/center/right, &P for page number, &D for
   *   date, &[Picture] for the place of {@link setFooterImage})
   * @throws If a section with an image has no `&[Picture]` in the new text
   * @example
   * worksheet.setFooter('&CPage &P of &N'); // Centered page number
   * worksheet.setFooter('&L&D&RPage &P'); // Date left, page right
   */
  setFooter(footer: string): this {
    this._native.setFooter(footer);
    return this;
  }

  /**
   * Set an image in a section of the printed header. First call {@link setHeader} with a
   * text that has the placeholder `&[Picture]` (or `&G`) in that section. A later
   * {@link setHeader} must keep the placeholder.
   *
   * Each section has one image: a second call replaces it. The image keeps the size and
   * scale it was given; its alt text, link and object movement are not used. Make
   * room for a tall image with the top margin of {@link setMargins}.
   * @param image - Image instance
   * @param position - 'left', 'center' or 'right'
   * @throws If the header has no placeholder in the section
   * @example
   * worksheet
   *   .setHeader('&L&[Picture]&CMonthly report')
   *   .setHeaderImage(new Image('logo.png').setScaleToSize(120, 40), 'left');
   */
  setHeaderImage(image: Image, position: HeaderImagePosition): this {
    this._native.setHeaderImage(image._native, position);
    return this;
  }

  /**
   * Set an image in a section of the printed footer. It works like
   * {@link setHeaderImage}: first call {@link setFooter} with a text that has the
   * placeholder `&[Picture]` (or `&G`) in that section.
   * @param image - Image instance
   * @param position - 'left', 'center' or 'right'
   * @throws If the footer has no placeholder in the section
   * @example
   * worksheet
   *   .setFooter('&CPage &P&R&[Picture]')
   *   .setFooterImage(new Image('logo.png').setScaleToSize(120, 40), 'right');
   */
  setFooterImage(image: Image, position: HeaderImagePosition): this {
    this._native.setFooterImage(image._native, position);
    return this;
  }

  /**
   * Scale header and footer with document
   * @param enable - True to scale with document
   */
  setHeaderFooterScaleWithDoc(enable: boolean): this {
    this._native.setHeaderFooterScaleWithDoc(enable);
    return this;
  }

  /**
   * Align header and footer with page margins
   * @param enable - True to align with page margins
   */
  setHeaderFooterAlignWithPage(enable: boolean): this {
    this._native.setHeaderFooterAlignWithPage(enable);
    return this;
  }

  /**
   * Set the first page number for printing
   * @param pageNumber - Starting page number, from 0 to 65535
   */
  setPrintFirstPageNumber(pageNumber: number): this {
    this._native.setPrintFirstPageNumber(pageNumber);
    return this;
  }

  /**
   * Enable/disable black and white printing
   * @param enable - True to print in black and white
   */
  setPrintBlackAndWhite(enable: boolean): this {
    this._native.setPrintBlackAndWhite(enable);
    return this;
  }

  /**
   * Enable/disable draft quality printing
   * @param enable - True for draft quality
   */
  setPrintDraft(enable: boolean): this {
    this._native.setPrintDraft(enable);
    return this;
  }

  /**
   * Protect the worksheet from editing
   * Cells must be unlocked via format.setUnlocked() to remain editable
   * @example
   * worksheet.protect(); // Protect all cells
   */
  protect(): this {
    this._native.protect();
    return this;
  }

  /**
   * Protect the worksheet with a password
   * @param password - Password to protect worksheet
   * @example
   * worksheet.protectWithPassword('secret123');
   */
  protectWithPassword(password: string): this {
    this._native.protectWithPassword(password);
    return this;
  }

  /**
   * Protect the worksheet with granular protection options
   * @param options - ProtectionOptions instance with desired settings. In a chartsheet only
   *   {@link ProtectionOptions.setContents} and {@link ProtectionOptions.setEditObjects} count.
   * @example
   * const options = new ProtectionOptions()
   *   .setInsertRows(true)
   *   .setInsertColumns(true);
   * worksheet.protectWithOptions(options);
   */
  protectWithOptions(options: ProtectionOptions): this {
    this._native.protectWithOptions(options._native);
    return this;
  }

  /**
   * Protect the worksheet with a password and granular protection options
   * @param password - Password to protect worksheet
   * @param options - ProtectionOptions instance with desired settings
   * @example
   * const options = new ProtectionOptions()
   *   .setInsertRows(true);
   * worksheet.protectWithPasswordAndOptions('secret123', options);
   */
  protectWithPasswordAndOptions(password: string, options: ProtectionOptions): this {
    this._native.protectWithPasswordAndOptions(password, options._native);
    return this;
  }

  /**
   * Set the name that VBA macros use for the worksheet, when it isn't the default one:
   * `Sheet1`, `Sheet2`, etc., by position. See {@link Workbook.addVbaProject}.
   * @param name - Name of at most 31 letters, digits and underscores that starts with
   *   a letter. It must be unique in the workbook, which isn't checked.
   * @throws If the name isn't valid
   * @example
   * worksheet.setVbaName('Report');
   */
  setVbaName(name: string): this {
    this._native.setVbaName(name);
    return this;
  }
}

/**
 * Worksheet class for Excel sheet manipulation
 * All methods except `name()` return `this` for method chaining
 *
 * @example
 * const worksheet = workbook
 *   .addWorksheet('Data')
 *   .write(0, 0, 'Name')
 *   .write(0, 1, 'Age')
 *   .setColumnWidth(0, 20);
 */
export class Worksheet extends Sheet {
  /**
   * Write a value to a cell (auto-detects type)
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Value to write (string, number, boolean or Date); `null` or
   *   `undefined` writes nothing, or a blank cell when a format is given. A Date
   *   is written as its UTC date and time and, unless the format has a number
   *   format of its own, shown with Excel's built-in date or date-time format.
   * @param format - Optional format to apply
   * @throws If the value is of another type, such as an object, or an invalid
   *   Date or one outside Excel's 1900-9999 range
   * @example
   * worksheet.write(0, 0, new Date('2024-01-15')); // shown as a date, e.g. 1/15/2024
   */
  write(row: number, col: number, value: CellValue, format?: Format): this {
    if (format) {
      this._native.write(row, col, value, format._native);
      return this;
    }

    switch (typeof value) {
      case 'string':
        this._native.writeString(row, col, value);
        break;
      case 'number':
        this._native.writeNumber(row, col, value);
        break;
      case 'boolean':
        this._native.writeBoolean(row, col, value);
        break;
      default:
        this._native.write(row, col, value);
    }
    return this;
  }

  /**
   * Write an array of values as a row starting at the given column.
   * Batches all writes into a single native call — much faster than calling write() in a loop.
   * Each value is written as {@link Worksheet.write} writes it: `null`, `undefined` and
   * array holes leave the cell empty, or write a blank cell when a format is given.
   *
   * @param row - Row number (0-indexed)
   * @param startCol - Starting column number (0-indexed)
   * @param values - Array of values to write
   * @param format - Optional format to apply to all cells in the row
   * @throws If a value is of another type, such as an object, or an invalid
   *   Date; the values before it are already written
   * @example
   * worksheet.writeRow(0, 0, ['Name', 'Age', 'Active'], headerFormat);
   * worksheet.writeRow(1, 0, ['Alice', 30, true]);
   */
  writeRow(row: number, startCol: number, values: CellValue[], format?: Format): this {
    this._native.writeRow(row, startCol, values, format ? format._native : undefined);
    return this;
  }

  /**
   * Write a 2D array of values starting at the given position.
   * Batches all writes — much faster than nested write() loops.
   * Each value is written as {@link Worksheet.write} writes it: `null`, `undefined` and
   * array holes leave the cell empty, or write a blank cell when a format is given.
   *
   * @param startRow - Starting row number (0-indexed)
   * @param startCol - Starting column number (0-indexed)
   * @param rows - 2D array of values to write
   * @param format - Optional format to apply to all cells
   * @throws If a row is not an array or a value is of another type, such as an
   *   object, or an invalid Date; the values before it are already written
   * @example
   * worksheet.writeRows(0, 0, [
   *   ['Name', 'Age', 'Active'],
   *   ['Alice', 30, true],
   *   ['Bob', 25, false],
   * ]);
   */
  writeRows(startRow: number, startCol: number, rows: CellValue[][], format?: Format): this {
    this._native.writeRows(startRow, startCol, rows, format ? format._native : undefined);
    return this;
  }

  /**
   * Write an array of values as a column starting at the given row, in a single
   * native call. Each value is written as {@link Worksheet.write} writes it: `null`,
   * `undefined` and array holes leave the cell empty, or write a blank cell when a
   * format is given.
   *
   * In constant and low memory mode, values for rows above the last written one are
   * dropped, as with every other writer. A second column beside the first one is
   * therefore lost except for its end: write such columns together with
   * {@link Worksheet.writeColumnMatrix}.
   *
   * @param startRow - Starting row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param values - Array of values to write
   * @param format - Optional format to apply to all cells in the column
   * @throws If a value is of another type, such as an object, or an invalid
   *   Date; the values before it are already written
   * @example
   * worksheet.writeColumn(0, 0, ['Name', 'Alice', 'Bob']);
   */
  writeColumn(startRow: number, col: number, values: CellValue[], format?: Format): this {
    this._native.writeColumn(startRow, col, values, format ? format._native : undefined);
    return this;
  }

  /**
   * Write a 2D array of values, an array per column, starting at the given position.
   * Columns can have different lengths. Each value is written as
   * {@link Worksheet.write} writes it: `null`, `undefined` and array holes leave the
   * cell empty, or write a blank cell when a format is given.
   *
   * The cells are written row by row, so this also works in constant and low memory
   * mode, as long as no row below `startRow` is written yet.
   *
   * @param startRow - Starting row number (0-indexed)
   * @param startCol - Starting column number (0-indexed)
   * @param columns - Array of columns, each an array of values to write
   * @param format - Optional format to apply to all cells
   * @throws If a column is not an array, before anything is written, or if a value
   *   is of another type, such as an object, or an invalid Date; the values in the
   *   rows above it are already written
   * @example
   * worksheet.writeColumnMatrix(0, 0, [
   *   ['Name', 'Alice', 'Bob'],
   *   ['Age', 30, 25],
   * ]);
   */
  writeColumnMatrix(
    startRow: number,
    startCol: number,
    columns: CellValue[][],
    format?: Format,
  ): this {
    this._native.writeColumnMatrix(
      startRow,
      startCol,
      columns,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a string to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - String value to write
   */
  writeString(row: number, col: number, value: string): this {
    this._native.writeString(row, col, value);
    return this;
  }

  /**
   * Write a number to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Number value to write
   */
  writeNumber(row: number, col: number, value: number): this {
    this._native.writeNumber(row, col, value);
    return this;
  }

  /**
   * Write a boolean to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Boolean value to write
   */
  writeBoolean(row: number, col: number, value: boolean): this {
    this._native.writeBoolean(row, col, value);
    return this;
  }

  /**
   * Write a blank cell with formatting
   * Useful for creating styled empty cells or clearing cells while keeping formatting
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param format - Format to apply to the blank cell
   * @example
   * const grayFormat = new Format().setBackgroundColor('gray');
   * worksheet.writeBlank(0, 0, grayFormat); // Gray empty cell
   */
  writeBlank(row: number, col: number, format: Format): this {
    this._native.writeBlank(row, col, format._native);
    return this;
  }

  /**
   * Write a datetime from a Unix timestamp (seconds since 1970-01-01 UTC)
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param timestamp - Unix timestamp in seconds, which can have a fraction
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * const dateFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm');
   * worksheet.writeDatetimeFromTimestamp(0, 0, 1706184600, dateFormat);
   */
  writeDatetimeFromTimestamp(row: number, col: number, timestamp: number, format?: Format): this {
    this._native.writeDatetimeFromTimestamp(
      row,
      col,
      timestamp,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime from year, month, day components
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param year - Year (1900-9999)
   * @param month - Month (1-12)
   * @param day - Day (1-31)
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date format
   * @example
   * const dateFormat = new Format().setNumFormat('yyyy-mm-dd');
   * worksheet.writeDatetimeFromYmd(0, 0, 2023, 1, 25, dateFormat);
   */
  writeDatetimeFromYmd(
    row: number,
    col: number,
    year: number,
    month: number,
    day: number,
    format?: Format,
  ): this {
    this._native.writeDatetimeFromYmd(
      row,
      col,
      year,
      month,
      day,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime from year, month, day, hour, minute, second components
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param year - Year (1900-9999)
   * @param month - Month (1-12)
   * @param day - Day (1-31)
   * @param hour - Hour (0-23)
   * @param min - Minute (0-59)
   * @param sec - Second (0-59.999...)
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * const datetimeFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm:ss');
   * worksheet.writeDatetimeFromYmdHms(0, 0, 2023, 1, 25, 12, 30, 45.5, datetimeFormat);
   */
  writeDatetimeFromYmdHms(
    row: number,
    col: number,
    year: number,
    month: number,
    day: number,
    hour: number,
    min: number,
    sec: number,
    format?: Format,
  ): this {
    this._native.writeDatetimeFromYmdHms(
      row,
      col,
      year,
      month,
      day,
      hour,
      min,
      sec,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime from an ISO 8601 string
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param datetimeStr - ISO 8601 date/time string (e.g., "2023-01-25T12:30:00" or "2023-01-25")
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * const datetimeFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm');
   * worksheet.writeDatetimeFromString(0, 0, '2023-01-25T12:30:00', datetimeFormat);
   */
  writeDatetimeFromString(row: number, col: number, datetimeStr: string, format?: Format): this {
    this._native.writeDatetimeFromString(
      row,
      col,
      datetimeStr,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a datetime (convenience method that auto-detects input type)
   * Accepts: Date object (written as its UTC date and time), Unix timestamp in seconds
   * (number), ISO string, or object with date components
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param datetime - Date/time value in various formats
   * @param format - Optional format; unless it has a number format of its own,
   *   the value is shown with Excel's built-in date, date-time or time format
   * @example
   * // Using JavaScript Date
   * const dateFormat = new Format().setNumFormat('yyyy-mm-dd hh:mm');
   * worksheet.writeDatetime(0, 0, new Date(), dateFormat);
   *
   * @example
   * // Using timestamp
   * worksheet.writeDatetime(1, 0, 1706184600, dateFormat);
   *
   * @example
   * // Using ISO string
   * worksheet.writeDatetime(2, 0, '2023-01-25T12:30:00', dateFormat);
   *
   * @example
   * // Using object
   * worksheet.writeDatetime(3, 0, { year: 2023, month: 1, day: 25, hour: 12, min: 30 }, dateFormat);
   */
  writeDatetime(row: number, col: number, datetime: DatetimeValue, format?: Format): this {
    // Convenience method that handles multiple input types
    if (datetime instanceof Date) {
      // A Date is a cell value of its own, written with its milliseconds
      this._native.write(row, col, datetime, format ? format._native : undefined);
      return this;
    } else if (typeof datetime === 'number') {
      // Unix timestamp
      return this.writeDatetimeFromTimestamp(row, col, datetime, format);
    } else if (typeof datetime === 'string') {
      // ISO string
      return this.writeDatetimeFromString(row, col, datetime, format);
    } else if (typeof datetime === 'object' && datetime !== null) {
      // Object with year, month, day, etc.
      if (datetime.hour !== undefined || datetime.min !== undefined || datetime.sec !== undefined) {
        return this.writeDatetimeFromYmdHms(
          row,
          col,
          datetime.year,
          datetime.month,
          datetime.day,
          datetime.hour ?? 0,
          datetime.min ?? 0,
          datetime.sec ?? 0,
          format,
        );
      } else {
        return this.writeDatetimeFromYmd(
          row,
          col,
          datetime.year,
          datetime.month,
          datetime.day,
          format,
        );
      }
    } else {
      throw new Error(
        'Invalid datetime input: must be Date, number (timestamp), string (ISO), or object',
      );
    }
  }

  /**
   * Write a value with formatting to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param value - Value to write (string, number, boolean or Date); `null` or
   *   `undefined` writes a blank cell with the format
   * @param format - Format to apply; a Date shown with Excel's built-in date
   *   format unless the format has a number format of its own
   * @throws If the value is of another type, such as an object, or an invalid Date
   */
  writeWithFormat(row: number, col: number, value: CellValue, format: Format): this {
    this._native.writeWithFormat(row, col, value, format._native);
    return this;
  }

  /**
   * Set the width of a column
   * @param col - Column number (0-indexed)
   * @param width - Width in Excel units (approximately character width), from 0 to 255
   */
  setColumnWidth(col: number, width: number): this {
    this._native.setColumnWidth(col, width);
    return this;
  }

  /**
   * Set the height of a row
   * @param row - Row number (0-indexed)
   * @param height - Height in points, from 0, which hides the row, to 15728640. Excel itself shows
   *   up to 409.5 points.
   */
  setRowHeight(row: number, height: number): this {
    this._native.setRowHeight(row, height);
    return this;
  }

  /**
   * Set the default height for all worksheet rows without per-row metadata
   * @param height - Height in points, from 0.375 to 15728640
   */
  setDefaultRowHeight(height: number): this {
    this._native.setDefaultRowHeight(height);
    return this;
  }

  /**
   * Set the width of a column in pixels
   * @param col - Column number (0-indexed)
   * @param width - Width in whole pixels, from 0 to 1790, or the 255 characters of another default font
   */
  setColumnWidthPixels(col: number, width: number): this {
    this._native.setColumnWidthPixels(col, width);
    return this;
  }

  /**
   * Set the width of a range of columns
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   * @param width - Width in Excel units (approximately character width), from 0 to 255
   */
  setColumnRangeWidth(firstCol: number, lastCol: number, width: number): this {
    this._native.setColumnRangeWidth(firstCol, lastCol, width);
    return this;
  }

  /**
   * Set the width of a range of columns in pixels
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   * @param width - Width in whole pixels, from 0 to 1790, or the 255 characters of another default font
   */
  setColumnRangeWidthPixels(firstCol: number, lastCol: number, width: number): this {
    this._native.setColumnRangeWidthPixels(firstCol, lastCol, width);
    return this;
  }

  /**
   * Set the width of a column in pixels in auto-fit mode. As with a column that
   * Excel auto-fitted, Excel widens it when the user enters a number with more
   * digits; a width from {@link Worksheet.setColumnWidthPixels} stays fixed.
   * @param col - Column number (0-indexed)
   * @param width - Width in whole pixels, from 0 to 1797, or the 255 characters of another default font
   */
  setColumnAutofitWidth(col: number, width: number): this {
    this._native.setColumnAutofitWidth(col, width);
    return this;
  }

  /**
   * Set the default format of a column, used by its cells that have no format
   * of their own
   * @param col - Column number (0-indexed)
   * @param format - Format for the column
   * @example
   * worksheet.setColumnFormat(2, new Format().setNumFormat('0.00%'));
   */
  setColumnFormat(col: number, format: Format): this {
    this._native.setColumnFormat(col, format._native);
    return this;
  }

  /**
   * Set the default format of a range of columns
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   * @param format - Format for the columns
   */
  setColumnRangeFormat(firstCol: number, lastCol: number, format: Format): this {
    this._native.setColumnRangeFormat(firstCol, lastCol, format._native);
    return this;
  }

  /**
   * Hide a column
   * @param col - Column number (0-indexed)
   */
  setColumnHidden(col: number): this {
    this._native.setColumnHidden(col);
    return this;
  }

  /**
   * Hide a range of columns
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   */
  setColumnRangeHidden(firstCol: number, lastCol: number): this {
    this._native.setColumnRangeHidden(firstCol, lastCol);
    return this;
  }

  /**
   * Set the height of a row in pixels
   * @param row - Row number (0-indexed)
   * @param height - Height in whole pixels, from 0, which hides the row, to 20971520. Excel itself
   *   shows up to 546 pixels.
   */
  setRowHeightPixels(row: number, height: number): this {
    this._native.setRowHeightPixels(row, height);
    return this;
  }

  /**
   * Set the default height of all worksheet rows in pixels
   * @param height - Height in whole pixels, from 1 to 20971520
   */
  setDefaultRowHeightPixels(height: number): this {
    this._native.setDefaultRowHeightPixels(height);
    return this;
  }

  /**
   * Set the default format of a row, used by its cells that have no format of
   * their own
   * @param row - Row number (0-indexed)
   * @param format - Format for the row
   * @example
   * worksheet.setRowFormat(0, new Format().setBold());
   */
  setRowFormat(row: number, format: Format): this {
    this._native.setRowFormat(row, format._native);
    return this;
  }

  /**
   * Hide a row
   * @param row - Row number (0-indexed)
   */
  setRowHidden(row: number): this {
    this._native.setRowHidden(row);
    return this;
  }

  /**
   * Unhide a row hidden with {@link Worksheet.setRowHidden}
   * @param row - Row number (0-indexed)
   */
  setRowUnhidden(row: number): this {
    this._native.setRowUnhidden(row);
    return this;
  }

  /**
   * Hide every row that has no data, format or row settings. It uses a single
   * worksheet setting, so it is much smaller and quicker than hiding each row.
   * @param enable - True to hide the unused rows
   */
  hideUnusedRows(enable: boolean): this {
    this._native.hideUnusedRows(enable);
    return this;
  }

  /**
   * Group a range of rows into an outline level. A range inside an existing
   * group adds a nested level; groups nest up to 7 deep.
   *
   * On a constant or low memory worksheet, group rows before writing them:
   * finished rows are already in the temporary file.
   * @param firstRow - First row (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @example
   * worksheet.groupRows(1, 10);
   * worksheet.groupRows(2, 5); // nested level
   */
  groupRows(firstRow: number, lastRow: number): this {
    this._native.groupRows(firstRow, lastRow);
    return this;
  }

  /**
   * Group a range of rows into a collapsed outline level, with the rows hidden.
   * On a constant or low memory worksheet, group rows before writing them.
   * @param firstRow - First row (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   */
  groupRowsCollapsed(firstRow: number, lastRow: number): this {
    this._native.groupRowsCollapsed(firstRow, lastRow);
    return this;
  }

  /**
   * Group a range of columns into an outline level. A range inside an existing
   * group adds a nested level; groups nest up to 7 deep.
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   */
  groupColumns(firstCol: number, lastCol: number): this {
    this._native.groupColumns(firstCol, lastCol);
    return this;
  }

  /**
   * Group a range of columns into a collapsed outline level, with the columns
   * hidden
   * @param firstCol - First column (0-indexed)
   * @param lastCol - Last column (0-indexed), inclusive
   */
  groupColumnsCollapsed(firstCol: number, lastCol: number): this {
    this._native.groupColumnsCollapsed(firstCol, lastCol);
    return this;
  }

  /**
   * Show the row outline expand/collapse symbols above each group instead of
   * below it
   * @param enable - True to show the symbols above
   */
  groupSymbolsAbove(enable: boolean): this {
    this._native.groupSymbolsAbove(enable);
    return this;
  }

  /**
   * Show the column outline expand/collapse symbols to the left of each group
   * instead of to the right
   * @param enable - True to show the symbols to the left
   */
  groupSymbolsToLeft(enable: boolean): this {
    this._native.groupSymbolsToLeft(enable);
    return this;
  }

  /**
   * Set the format of a cell without changing its data; an empty cell becomes a
   * formatted blank cell. In constant memory mode only cells of the row being
   * written can be formatted: rows already written are left unchanged.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param format - Format for the cell
   */
  setCellFormat(row: number, col: number, format: Format): this {
    this._native.setCellFormat(row, col, format._native);
    return this;
  }

  /**
   * Set the format of every cell in a range without changing their data. In
   * constant memory mode only cells of the row being written can be formatted.
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @param lastCol - Last column (0-indexed), inclusive
   * @param format - Format for the cells
   * @example
   * worksheet.writeRows(0, 0, rows);
   * worksheet.setRangeFormat(0, 0, 0, 3, headerFormat);
   */
  setRangeFormat(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    format: Format,
  ): this {
    this._native.setRangeFormat(firstRow, firstCol, lastRow, lastCol, format._native);
    return this;
  }

  /**
   * Set the format of every cell in a range without changing their data, and
   * draw the border of `borderFormat` around the outside of the range. In
   * constant memory mode only cells of the row being written can be formatted.
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @param lastCol - Last column (0-indexed), inclusive
   * @param cellFormat - Format for the cells
   * @param borderFormat - Format whose border is drawn around the range
   * @example
   * worksheet.setRangeFormatWithBorder(0, 0, 9, 3, new Format(), new Format().setBorder('thick'));
   */
  setRangeFormatWithBorder(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    cellFormat: Format,
    borderFormat: Format,
  ): this {
    this._native.setRangeFormatWithBorder(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      cellFormat._native,
      borderFormat._native,
    );
    return this;
  }

  /**
   * Remove the data and the format of a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   */
  clearCell(row: number, col: number): this {
    this._native.clearCell(row, col);
    return this;
  }

  /**
   * Remove the format of a cell without changing its data
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   */
  clearCellFormat(row: number, col: number): this {
    this._native.clearCellFormat(row, col);
    return this;
  }

  /**
   * Turn off an Excel warning, such as "number stored as text", for a cell.
   * Excel allows one rule per cell or range, so a cell or range that already
   * has one can't get another.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param errorType - The warning to turn off
   * @throws If the type is unknown, or the cell already has a rule
   * @example
   * worksheet.write(0, 0, '0123');
   * worksheet.ignoreError(0, 0, 'numberStoredAsText');
   */
  ignoreError(row: number, col: number, errorType: IgnoreErrorType): this {
    this._native.ignoreError(row, col, errorType);
    return this;
  }

  /**
   * Turn off an Excel warning, such as "number stored as text", for a range of
   * cells. Excel allows one rule per cell or range, so a range that already has
   * one can't get another.
   * @param firstRow - First row (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed), inclusive
   * @param lastCol - Last column (0-indexed), inclusive
   * @param errorType - The warning to turn off
   * @throws If the type is unknown, the range is inverted, or the range already
   *   has a rule
   * @example
   * worksheet.ignoreErrorRange(1, 0, 1000, 0, 'numberStoredAsText');
   */
  ignoreErrorRange(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    errorType: IgnoreErrorType,
  ): this {
    this._native.ignoreErrorRange(firstRow, firstCol, lastRow, lastCol, errorType);
    return this;
  }

  /**
   * Set the exclusive upper row bound inspected by autofit
   * @param maxRow - Rows at or above this zero-indexed bound are skipped; up to 1048575
   */
  setAutofitMaxRow(maxRow: number): this {
    this._native.setAutofitMaxRow(maxRow);
    return this;
  }

  /**
   * Limit the maximum autofitted column width
   * @param maxWidth - Maximum width in whole pixels, from 0 to 1790
   */
  setAutofitMaxWidth(maxWidth: number): this {
    this._native.setAutofitMaxWidth(maxWidth);
    return this;
  }

  /** Autofit worksheet columns based on cell contents */
  autofit(): this {
    this._native.autofit();
    return this;
  }

  /**
   * Merge a range of cells and write a value to it
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param value - Value to write to merged cell
   * @param format - Optional format to apply
   * @throws If the range overlaps other merged cells, a table or a pivot table
   */
  mergeRange(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    value: string,
    format?: Format,
  ): this {
    this._native.mergeRange(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      value,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Merge a range of cells with formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param value - Value to write to merged cell
   * @param format - Format to apply
   * @throws If the range overlaps other merged cells, a table or a pivot table
   */
  mergeRangeWithFormat(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    value: string,
    format: Format,
  ): this {
    this._native.mergeRangeWithFormat(firstRow, firstCol, lastRow, lastCol, value, format._native);
    return this;
  }

  /**
   * Insert a note (post-it style comment) to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param note - Note object to insert
   */
  insertNote(row: number, col: number, note: Note): this {
    this._native.insertNote(row, col, note._native);
    return this;
  }

  /**
   * Set the default author name for all notes in the worksheet
   * @param name - Author name (max 52 characters)
   */
  setDefaultNoteAuthor(name: string): this {
    this._native.setDefaultNoteAuthor(name);
    return this;
  }

  /**
   * Show all notes of the worksheet instead of showing each one on hover. Notes with
   * a visibility of their own, from {@link Note.setVisible}, keep it. Notes that
   * were saved as shown stay shown in later saves of the same workbook.
   * @param enable - True to show all notes, false to show them on hover (the default)
   * @example
   * worksheet.insertNote(0, 0, new Note('Checked')).showAllNotes(true);
   */
  showAllNotes(enable: boolean): this {
    this._native.showAllNotes(enable);
    return this;
  }

  /**
   * Write a formula to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param formula - Formula object or formula string (e.g., '=SUM(A1:A10)')
   * @param format - Optional format to apply
   * @example
   * worksheet.writeFormula(0, 2, '=A1+B1');
   * worksheet.writeFormula(1, 2, new Formula('=A2+B2').setResult('42'));
   */
  writeFormula(row: number, col: number, formula: Formula | string, format?: Format): this {
    this._native.writeFormula(row, col, formulaData(formula), format ? format._native : undefined);
    return this;
  }

  /**
   * Write a dynamic array formula to a cell (Excel 365+)
   * Dynamic arrays automatically spill into adjacent cells
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param formula - Formula object or formula string with a dynamic array
   *   function (FILTER, SORT, UNIQUE, etc.)
   * @param format - Optional format to apply
   */
  writeDynamicFormula(row: number, col: number, formula: Formula | string, format?: Format): this {
    this._native.writeDynamicFormula(
      row,
      col,
      formulaData(formula),
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write an array formula to a range of cells
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param formula - Formula object or formula string
   * @param format - Optional format to apply
   */
  writeArrayFormula(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    formula: Formula | string,
    format?: Format,
  ): this {
    this._native.writeArrayFormula(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      formulaData(formula),
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Write a dynamic array formula to a range of cells (Excel 365+), for a formula
   * whose results are known to fill that range. {@link Worksheet.writeDynamicFormula}
   * writes one to a single cell, from which Excel spills the results.
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param formula - Formula object or formula string
   * @param format - Optional format to apply
   * @example
   * worksheet.writeDynamicArrayFormula(1, 3, 4, 3, '=LEN(A2:A5)');
   */
  writeDynamicArrayFormula(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    formula: Formula | string,
    format?: Format,
  ): this {
    this._native.writeDynamicArrayFormula(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      formulaData(formula),
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Set the result of a formula that is already written to a cell, for applications
   * that don't recalculate formulas. Excel does when it opens the file.
   *
   * Not available in constant and low memory mode: use {@link Formula.setResult}
   * there, before writing the formula.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed); for an array formula, its first cell
   * @param result - The calculated result as a string
   * @throws If the cell doesn't contain a formula, or in constant or low memory mode
   * @example
   * worksheet.writeFormula(0, 0, '=1+1').setFormulaResult(0, 0, '2');
   */
  setFormulaResult(row: number, col: number, result: string): this {
    this._native.setFormulaResult(row, col, result);
    return this;
  }

  /**
   * Set the result of formulas that have none of their own, for applications that
   * don't recalculate formulas. It applies to formulas that are written after the
   * call.
   * @param result - The result as a string (default: `0`); an empty string shows
   *   nothing until the formula is calculated
   * @example
   * worksheet.setFormulaResultDefault('').writeFormula(0, 0, '=A2');
   */
  setFormulaResultDefault(result: string): this {
    this._native.setFormulaResultDefault(result);
    return this;
  }

  /**
   * Set a string to write for `NaN`, which Excel has no number for. Without one the cell
   * gets the error `#NUM!`. The string applies to numbers that are written after the call.
   * An empty string leaves the cell alone, or writes a blank cell when a format is given.
   * @param value - String to write
   * @example
   * worksheet.setNanValue('n/a').write(0, 0, NaN);
   */
  setNanValue(value: string): this {
    this._native.setNanValue(value);
    return this;
  }

  /**
   * Set a string to write for `Infinity`, which Excel has no number for. Without one the
   * cell gets the error `#DIV/0!`. The string applies to numbers that are written after the
   * call. An empty string leaves the cell alone, or writes a blank cell when a format is given.
   * @param value - String to write
   * @example
   * worksheet.setInfinityValue('∞').write(0, 0, Infinity);
   */
  setInfinityValue(value: string): this {
    this._native.setInfinityValue(value);
    return this;
  }

  /**
   * Set a string to write for `-Infinity`, which Excel has no number for. Without one the
   * cell gets the error `#DIV/0!`. The string applies to numbers that are written after the
   * call. An empty string leaves the cell alone, or writes a blank cell when a format is given.
   * @param value - String to write
   * @example
   * worksheet.setNegInfinityValue('-∞').write(0, 0, -Infinity);
   */
  setNegInfinityValue(value: string): this {
    this._native.setNegInfinityValue(value);
    return this;
  }

  /**
   * Insert a checkbox into a cell: a boolean value that Excel 365 shows as a checkbox
   * and other versions as TRUE or FALSE
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param checked - Whether the checkbox is checked
   * @param format - Optional format to apply
   * @example
   * worksheet.insertCheckbox(0, 0, true);
   */
  insertCheckbox(row: number, col: number, checked: boolean, format?: Format): this {
    this._native.insertCheckbox(row, col, checked, format ? format._native : undefined);
    return this;
  }

  /**
   * Add data validation to a cell or range
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param validation - DataValidation object with rules
   */
  addDataValidation(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    validation: DataValidation,
  ): this {
    this._native.addDataValidation(firstRow, firstCol, lastRow, lastCol, validation._native);
    return this;
  }

  /**
   * Write a URL/hyperlink to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param url - URL string (http://, https://, file://, or internal:Sheet1!A1), or a
   *   {@link Url} with a display text and a tip
   * @param format - Optional format to apply
   * @example
   * worksheet.writeUrl(0, 0, 'https://example.com');
   * worksheet.writeUrl(1, 0, new Url('internal:Totals!A1').setText('Totals').setTip('Go to totals'));
   */
  writeUrl(row: number, col: number, url: Url | string, format?: Format): this {
    this._native.writeUrl(row, col, urlData(url), format ? format._native : undefined);
    return this;
  }

  /**
   * Write a URL/hyperlink to a cell with custom display text
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param url - URL string, or a {@link Url} with a tip
   * @param text - Display text for the link, used instead of the text of a `Url`
   * @param format - Optional format to apply
   */
  writeUrlWithText(
    row: number,
    col: number,
    url: Url | string,
    text: string,
    format?: Format,
  ): this {
    this._native.writeUrlWithText(
      row,
      col,
      urlData(url),
      text,
      format ? format._native : undefined,
    );
    return this;
  }

  /**
   * Add autofilter dropdown buttons to a range. A worksheet has one autofilter: another call
   * replaces the range and removes the conditions set with {@link Worksheet.filterColumn}.
   * @param firstRow - First row of range (0-indexed, typically header row)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   */
  autofilter(firstRow: number, firstCol: number, lastRow: number, lastCol: number): this {
    this._native.autofilter(firstRow, firstCol, lastRow, lastCol);
    return this;
  }

  /**
   * Set the filter condition of a column in the range of {@link Worksheet.autofilter}. Rows
   * have to match the conditions of all columns.
   *
   * An Excel file stores the condition and, separately, which rows are hidden: Excel applies
   * the filter itself only when the user does. Saving therefore hides the rows that don't
   * match, by comparing the values in the column:
   * - **A formula has the result that was set for it**, or 0 without one: nothing calculates it
   *   before Excel opens the file. Set results with {@link Formula.setResult}.
   * - A custom filter with a number compares only numbers, which `Date`s are too: a cell with
   *   the text `'n/a'` or `'5'` isn't "greater than 4". A list filter for 5 also shows the text
   *   `'5'`. So does Excel for `'equal'` and 5, but only when the user applies the filter again:
   *   saving hides the text. Use the list filter to show both.
   * - Booleans match a list filter with the text `'TRUE'` or `'FALSE'`. Booleans and errors
   *   match no custom filter, except for `notEqual` and the other `not*` criteria.
   * - Conditions that would hide the wrong rows throw: wildcards, and spaces around a text that
   *   cells begin with, end with or contain, or don't.
   * - In constant and low memory mode the rows are already on disk, so every condition throws.
   * - Rows hidden by a save stay hidden. After it `filterColumn()`, `autofilter()` and
   *   `filterAutomaticOff()` throw. If you write a matching value to a hidden row, show the row
   *   with {@link Worksheet.setRowUnhidden}.
   *
   * If a condition throws or a formula has no result, call {@link Worksheet.filterAutomaticOff}
   * first and hide the rows yourself.
   * @param col - Column number (0-indexed) in the autofilter range
   * @param condition - Values to show or comparisons; the worksheet keeps a copy
   * @throws If there is no autofilter, the column is outside its range, the condition is empty
   *   or the rows can't be hidden automatically
   * @example
   * worksheet
   *   .autofilter(0, 0, 50, 3)
   *   .filterColumn(0, new FilterCondition().addListFilter('East').addListFilter('West'))
   *   .filterColumn(3, new FilterCondition().addCustomFilter('greaterThan', 4000));
   */
  filterColumn(col: number, condition: FilterCondition): this {
    this._native.filterColumn(col, condition._native);
    return this;
  }

  /**
   * Turn off hiding the rows that don't match the conditions of
   * {@link Worksheet.filterColumn}, and hide them yourself with
   * {@link Worksheet.setRowHidden}. It can't be turned on again.
   *
   * Any condition can be set after this call, in every memory mode. In constant and low
   * memory mode hide a row before writing the next one.
   * @example
   * worksheet
   *   .filterAutomaticOff()
   *   .autofilter(0, 0, orders.length, 1)
   *   .filterColumn(1, new FilterCondition().addCustomFilter('notEqual', 'paid'));
   * orders.forEach((order, index) => {
   *   worksheet.writeRow(index + 1, 0, [order.id, order.status]);
   *   if (order.status === 'paid') worksheet.setRowHidden(index + 1);
   * });
   */
  filterAutomaticOff(): this {
    this._native.filterAutomaticOff();
    return this;
  }

  /**
   * Freeze panes at the specified row and column
   * @param row - Row to freeze above (0 = no horizontal freeze)
   * @param col - Column to freeze left of (0 = no vertical freeze)
   * @example
   * worksheet.setFreezePanes(1, 0); // Freeze top row
   * worksheet.setFreezePanes(0, 1); // Freeze first column
   * worksheet.setFreezePanes(1, 1); // Freeze both top row and first column
   */
  setFreezePanes(row: number, col: number): this {
    this._native.setFreezePanes(row, col);
    return this;
  }

  /**
   * Set the first visible cell in the scrolling area of frozen panes, to open the
   * worksheet scrolled. Call it after {@link Worksheet.setFreezePanes}, which resets
   * it to the first cell that isn't frozen.
   * @param row - Row number (0-indexed), not one of the frozen rows
   * @param col - Column number (0-indexed), not one of the frozen columns
   * @throws If no panes are frozen, or the cell is in a frozen row or column
   * @example
   * worksheet.setFreezePanes(1, 0).setFreezePanesTopCell(19, 0); // Scrolled to row 20
   */
  setFreezePanesTopCell(row: number, col: number): this {
    this._native.setFreezePanesTopCell(row, col);
    return this;
  }

  /**
   * Add a conditional format of any type to a range of cells. The worksheet keeps a
   * copy, so the same object can be added to more ranges and worksheets, and later
   * changes don't affect the ranges it was added to.
   *
   * Several conditional formats can apply to the same cells. An earlier one takes
   * precedence, and {@link ConditionalFormatCell.setStopIfTrue} keeps later ones from
   * applying at all. The `addConditionalFormat*` methods for one type are short forms with
   * fewer options.
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param conditionalFormat - Conditional format. One without a rule that it needs is
   *   rejected with an error.
   * @example
   * const inRange = new ConditionalFormatCell()
   *   .setRule('between', 40, 60)
   *   .setFormat(new Format().setBackgroundColor('#C6EFCE'));
   * worksheet
   *   .addConditionalFormat(0, 0, 9, 0, inRange)
   *   .addConditionalFormat(0, 2, 9, 2, new ConditionalFormatDataBar().setSolidFill(true));
   */
  addConditionalFormat(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    conditionalFormat: ConditionalFormat,
  ): this {
    this._native.addConditionalFormat(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      conditionalFormat._native,
    );
    return this;
  }

  /**
   * Add 2-color scale conditional formatting (gradient between two colors)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param minColor - Color for minimum value
   * @param maxColor - Color for maximum value
   */
  addConditionalFormat2ColorScale(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    minColor: RgbColor,
    maxColor: RgbColor,
  ): this {
    this._native.addConditionalFormat2ColorScale(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      minColor,
      maxColor,
    );
    return this;
  }

  /**
   * Add 3-color scale conditional formatting (gradient across three colors)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param minColor - Color for minimum value
   * @param midColor - Color for middle value
   * @param maxColor - Color for maximum value
   */
  addConditionalFormat3ColorScale(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    minColor: RgbColor,
    midColor: RgbColor,
    maxColor: RgbColor,
  ): this {
    this._native.addConditionalFormat3ColorScale(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      minColor,
      midColor,
      maxColor,
    );
    return this;
  }

  /**
   * Add data bar conditional formatting (horizontal bar visualization in cells)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param barColor - Color for the data bars
   */
  addConditionalFormatDataBar(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    barColor: RgbColor,
  ): this {
    this._native.addConditionalFormatDataBar(firstRow, firstCol, lastRow, lastCol, barColor);
    return this;
  }

  /**
   * Add cell-based conditional formatting (highlight cells based on value)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Comparison rule ('greaterThan', 'lessThan', 'equal', 'notEqual', 'greaterThanOrEqual', 'lessThanOrEqual')
   * @param value - Comparison value (a finite number)
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatCell(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatCellRule,
    value: number,
    format: Format,
  ): this {
    this._native.addConditionalFormatCell(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      value,
      format._native,
    );
    return this;
  }

  /**
   * Add text-based conditional formatting (highlight cells based on text content)
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Text matching rule ('contains', 'notContains', 'beginsWith', 'endsWith')
   * @param text - Text to match
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatText(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatTextRule,
    text: string,
    format: Format,
  ): this {
    this._native.addConditionalFormatText(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      text,
      format._native,
    );
    return this;
  }

  /**
   * Add average/standard deviation conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Average or standard deviation rule, such as 'aboveAverage'
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatAverage(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatAverageRule,
    format: Format,
  ): this {
    this._native.addConditionalFormatAverage(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      format._native,
    );
    return this;
  }

  /**
   * Add top/bottom N values conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Top/bottom rule ('top', 'bottom', 'topPercent', 'bottomPercent')
   * @param value - Number of items (a whole number from 1 to 1000) or percentage (from 1 to 100)
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatTop(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatTopRule,
    value: number,
    format: Format,
  ): this {
    this._native.addConditionalFormatTop(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      value,
      format._native,
    );
    return this;
  }

  /**
   * Add duplicate/unique values conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param invert - If true, highlight unique values instead of duplicates
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatDuplicate(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    invert: boolean,
    format: Format,
  ): this {
    this._native.addConditionalFormatDuplicate(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      invert,
      format._native,
    );
    return this;
  }

  /**
   * Add blank/non-blank cells conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param invert - If true, highlight non-blank cells instead of blank
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatBlank(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    invert: boolean,
    format: Format,
  ): this {
    this._native.addConditionalFormatBlank(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      invert,
      format._native,
    );
    return this;
  }

  /**
   * Add error/non-error cells conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param invert - If true, highlight non-error cells instead of errors
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatError(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    invert: boolean,
    format: Format,
  ): this {
    this._native.addConditionalFormatError(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      invert,
      format._native,
    );
    return this;
  }

  /**
   * Add date-based conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param rule - Date rule ('yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth')
   * @param format - Format to apply to matching cells
   */
  addConditionalFormatDate(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    rule: ConditionalFormatDateRule,
    format: Format,
  ): this {
    this._native.addConditionalFormatDate(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      rule,
      format._native,
    );
    return this;
  }

  /**
   * Add formula-based conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param formula - Excel formula (e.g., '=MOD(ROW(),2)=0' for even rows)
   * @param format - Format to apply when formula returns true
   */
  addConditionalFormatFormula(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    formula: string,
    format: Format,
  ): this {
    this._native.addConditionalFormatFormula(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      formula,
      format._native,
    );
    return this;
  }

  /**
   * Add icon set conditional formatting
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param iconType - Icon set type (e.g., 'threeArrows', 'threeTrafficLights', 'fiveBoxes', etc.)
   */
  addConditionalFormatIconSet(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    iconType: ConditionalFormatIconType,
  ): this {
    this._native.addConditionalFormatIconSet(firstRow, firstCol, lastRow, lastCol, iconType);
    return this;
  }

  /**
   * Set print area (only this range will be printed)
   * @param firstRow - First row of print area (0-indexed)
   * @param firstCol - First column of print area (0-indexed)
   * @param lastRow - Last row of print area (0-indexed)
   * @param lastCol - Last column of print area (0-indexed)
   */
  setPrintArea(firstRow: number, firstCol: number, lastRow: number, lastCol: number): this {
    this._native.setPrintArea(firstRow, firstCol, lastRow, lastCol);
    return this;
  }

  /**
   * Show or hide gridlines when printing
   * @param enable - True to show gridlines, false to hide
   */
  setPrintGridlines(enable: boolean): this {
    this._native.setPrintGridlines(enable);
    return this;
  }

  /**
   * Show or hide the gridlines of the worksheet on screen (shown by default)
   * @param enable - True to show gridlines, false to hide
   */
  setScreenGridlines(enable: boolean): this {
    this._native.setScreenGridlines(enable);
    return this;
  }

  /**
   * Center worksheet horizontally on the page when printing
   * @param enable - True to center horizontally
   */
  setPrintCenterHorizontally(enable: boolean): this {
    this._native.setPrintCenterHorizontally(enable);
    return this;
  }

  /**
   * Center worksheet vertically on the page when printing
   * @param enable - True to center vertically
   */
  setPrintCenterVertically(enable: boolean): this {
    this._native.setPrintCenterVertically(enable);
    return this;
  }

  /**
   * Fit worksheet to N pages wide by M pages tall when printing
   * @param width - Number of pages wide (0 = no limit), up to 65535
   * @param height - Number of pages tall (0 = no limit), up to 65535
   * @example
   * worksheet.setPrintFitToPages(1, 0); // Fit to 1 page wide, unlimited height
   */
  setPrintFitToPages(width: number, height: number): this {
    this._native.setPrintFitToPages(width, height);
    return this;
  }

  /**
   * Set print scale as a percentage
   * @param scale - Scale percentage, a whole number from 10 to 400
   * @example
   * worksheet.setPrintScale(75); // Print at 75% scale
   */
  setPrintScale(scale: number): this {
    this._native.setPrintScale(scale);
    return this;
  }

  /**
   * Enable/disable printing of row and column headings
   * @param enable - True to print headings
   */
  setPrintHeadings(enable: boolean): this {
    this._native.setPrintHeadings(enable);
    return this;
  }

  /**
   * Repeat rows at the top of each printed page
   * @param firstRow - First row to repeat (0-indexed)
   * @param lastRow - Last row to repeat (0-indexed)
   * @example
   * worksheet.setRepeatRows(0, 0); // Repeat first row on each page
   * worksheet.setRepeatRows(0, 2); // Repeat first 3 rows on each page
   */
  setRepeatRows(firstRow: number, lastRow: number): this {
    this._native.setRepeatRows(firstRow, lastRow);
    return this;
  }

  /**
   * Repeat columns at the left of each printed page
   * @param firstCol - First column to repeat (0-indexed)
   * @param lastCol - Last column to repeat (0-indexed)
   * @example
   * worksheet.setRepeatColumns(0, 0); // Repeat first column on each page
   * worksheet.setRepeatColumns(0, 1); // Repeat first 2 columns on each page
   */
  setRepeatColumns(firstCol: number, lastCol: number): this {
    this._native.setRepeatColumns(firstCol, lastCol);
    return this;
  }

  /**
   * Set horizontal page breaks: each row in the list starts a new printed page. The
   * list replaces the one of an earlier call. Breaks can't be removed once set, so
   * an empty list throws.
   * @param rows - Rows to start a page at (0-indexed, 1-1048575), at most 1023
   * @throws If the list is empty, or has a row outside the range or too many rows
   * @example
   * worksheet.setPageBreaks([20, 40]); // Break between rows 20 and 21, and 40 and 41
   */
  setPageBreaks(rows: number[]): this {
    this._native.setPageBreaks(rows);
    return this;
  }

  /**
   * Set vertical page breaks: each column in the list starts a new printed page. The
   * list replaces the one of an earlier call. Breaks can't be removed once set, so
   * an empty list throws.
   * @param cols - Columns to start a page at (0-indexed, 1-16383), at most 1023
   * @throws If the list is empty, or has a column outside the range or too many columns
   * @example
   * worksheet.setVerticalPageBreaks([5]); // Break between columns E and F
   */
  setVerticalPageBreaks(cols: number[]): this {
    this._native.setVerticalPageBreaks(cols);
    return this;
  }

  /**
   * Set the order in which pages are printed when the worksheet is more than one page
   * wide and high
   * @param enable - True for "down, then over" (the default), false for "over, then down"
   * @example
   * worksheet.setPageOrder(false); // Over, then down
   */
  setPageOrder(enable: boolean): this {
    this._native.setPageOrder(enable);
    return this;
  }

  /**
   * Insert a chart at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param chart - Chart object to insert
   * @example
   * const chart = new Chart('column');
   * chart.addSeries({ values: 'Sheet1!$B$2:$B$7', categories: 'Sheet1!$A$2:$A$7' });
   * worksheet.insertChart(1, 3, chart);
   */
  insertChart(row: number, col: number, chart: Chart): this {
    this._native.insertChart(row, col, chart._native);
    return this;
  }

  /**
   * Insert a chart at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param chart - Chart object to insert
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const chart = new Chart('line');
   * chart.addSeries({ values: 'Sheet1!$B$2:$B$7' });
   * worksheet.insertChartWithOffset(1, 3, chart, 25, 10);
   */
  insertChartWithOffset(
    row: number,
    col: number,
    chart: Chart,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertChartWithOffset(row, col, chart._native, xOffset, yOffset);
    return this;
  }

  /**
   * Insert an image at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @example
   * const image = new Image('logo.png');
   * worksheet.insertImage(0, 0, image);
   */
  insertImage(row: number, col: number, image: Image): this {
    this._native.insertImage(row, col, image._native);
    return this;
  }

  /**
   * Insert an image at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const image = new Image('logo.png');
   * worksheet.insertImageWithOffset(1, 2, image, 10, 20);
   */
  insertImageWithOffset(
    row: number,
    col: number,
    image: Image,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertImageWithOffset(row, col, image._native, xOffset, yOffset);
    return this;
  }

  /**
   * Insert an image that fits to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @param keepAspectRatio - Whether to maintain aspect ratio (default: true)
   * @example
   * const image = new Image('photo.jpg');
   * worksheet.insertImageFitToCell(0, 0, image, true);
   */
  insertImageFitToCell(
    row: number,
    col: number,
    image: Image,
    keepAspectRatio: boolean = true,
  ): this {
    this._native.insertImageFitToCell(row, col, image._native, keepAspectRatio);
    return this;
  }

  /**
   * Insert an image scaled proportionally and centered within a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   */
  insertImageFitToCellCentered(row: number, col: number, image: Image): this {
    this._native.insertImageFitToCellCentered(row, col, image._native);
    return this;
  }

  /**
   * Embed an image in a cell, like Excel's "Place in Cell". The image is scaled to the
   * size of the cell and moves with it, so its own size, scale and object movement are
   * not used. Excel versions before 365 show `#VALUE!` instead.
   *
   * A file embedded several times is stored once; each copy has its own alt text and
   * decorative setting.
   * In constant and low memory mode, the image belongs to a row like any other cell
   * value: it is lost if a later row has already been written.
   *
   * A link set with {@link Image.setUrl} becomes the link of the cell.
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param image - Image instance
   * @param format - Optional format to apply to the cell
   * @example
   * worksheet
   *   .setRowHeight(1, 60)
   *   .embedImage(1, 0, new Image('product.png').setAltText('Red chair'));
   */
  embedImage(row: number, col: number, image: Image, format?: Format): this {
    this._native.embedImage(row, col, image._native, format ? format._native : undefined);
    return this;
  }

  /**
   * Set an image as the background of the worksheet. Excel repeats it across the sheet
   * on screen and doesn't print it; for a printed watermark use {@link setHeaderImage}.
   * A second call replaces the image. The size, scale, alt text, link and object movement
   * of the image are not used: a background has none.
   * @param image - Image instance
   * @example
   * worksheet.insertBackgroundImage(new Image('pattern.png'));
   */
  insertBackgroundImage(image: Image): this {
    this._native.insertBackgroundImage(image._native);
    return this;
  }

  /**
   * Add a table to the worksheet
   * @param firstRow - First row of the table (0-indexed)
   * @param firstCol - First column of the table (0-indexed)
   * @param lastRow - Last row of the table (0-indexed)
   * @param lastCol - Last column of the table (0-indexed)
   * @param table - Table instance
   * @example
   * const table = new Table();
   * table.setName('Sales').setStyle(9);
   * worksheet.addTable(0, 0, 10, 4, table);
   */
  addTable(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    table: Table,
  ): this {
    this._native.addTable(firstRow, firstCol, lastRow, lastCol, table._native);
    return this;
  }

  /**
   * Add a pivot table. Excel fills it when it opens the file, see {@link PivotTable}.
   *
   * It may be on the worksheet with the source data, and a worksheet can have several. Their final
   * size isn't known before, so leave enough room: Excel reports an error if a pivot table gets
   * over another one, and asks before it replaces other cells.
   * @param row - Row of the top left cell (0-indexed), which is a filter if there are any
   * @param col - Column of the top left cell (0-indexed)
   * @param pivotTable - Pivot table, of which the worksheet keeps a copy
   * @throws If the pivot table has no data source, its fields don't match the names from
   *   {@link PivotTable.setFieldNames}, or these are missing for a source in constant or low memory
   *   mode
   * @throws If there is no room at the position, or its column overlaps the source data, a table,
   *   merged cells or another pivot table from the filters to the first row below them
   * @example
   * const pivotTable = new PivotTable()
   *   .setDataSource('Data!A1:D9')
   *   .addRowField('Region')
   *   .addValueField(new PivotTableValueField('Volume'));
   * worksheet.addPivotTable(2, 0, pivotTable);
   */
  addPivotTable(row: number, col: number, pivotTable: PivotTable): this {
    this._native.addPivotTable(row, col, pivotTable._native);
    return this;
  }

  /**
   * Add a sparkline to a single cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param sparkline - Sparkline instance
   * @example
   * const sparkline = new Sparkline();
   * sparkline.setRange('A1:E1').setType('column');
   * worksheet.addSparkline(0, 5, sparkline);
   */
  addSparkline(row: number, col: number, sparkline: Sparkline): this {
    this._native.addSparkline(row, col, sparkline._native);
    return this;
  }

  /**
   * Add a sparkline group to a range of cells
   * @param firstRow - First row of the sparkline range (0-indexed)
   * @param firstCol - First column of the sparkline range (0-indexed)
   * @param lastRow - Last row of the sparkline range (0-indexed)
   * @param lastCol - Last column of the sparkline range (0-indexed)
   * @param sparkline - Sparkline instance
   * @example
   * const sparkline = new Sparkline();
   * sparkline.setRange('A1:E3').setType('line');
   * worksheet.addSparklineGroup(0, 5, 2, 5, sparkline);
   */
  addSparklineGroup(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    sparkline: Sparkline,
  ): this {
    this._native.addSparklineGroup(firstRow, firstCol, lastRow, lastCol, sparkline._native);
    return this;
  }

  /**
   * Show the worksheet from right to left, with column A on the right
   * @param enable - True for right to left, false for left to right (the default)
   * @example
   * worksheet.setRightToLeft(true);
   */
  setRightToLeft(enable: boolean): this {
    this._native.setRightToLeft(enable);
    return this;
  }

  /**
   * Show the worksheet in normal view (the default)
   * @example
   * worksheet.setViewNormal();
   */
  setViewNormal(): this {
    this._native.setViewNormal();
    return this;
  }

  /**
   * Show the worksheet in page layout view. {@link Worksheet.setZoom} applies to the
   * view that is set.
   * @example
   * worksheet.setViewPageLayout();
   */
  setViewPageLayout(): this {
    this._native.setViewPageLayout();
    return this;
  }

  /**
   * Show the worksheet in page break preview. {@link Worksheet.setZoom} applies to the
   * view that is set.
   * @example
   * worksheet.setViewPageBreakPreview();
   */
  setViewPageBreakPreview(): this {
    this._native.setViewPageBreakPreview();
    return this;
  }

  /**
   * Hide zero values in worksheet cells, the equivalent of turning off the Excel
   * option "Show a zero in cells that have zero value"
   * @param enable - True to hide zero values, false to show them (the default)
   * @example
   * worksheet.setHiddenZeroes(true);
   */
  setHiddenZeroes(enable: boolean): this {
    this._native.setHiddenZeroes(enable);
    return this;
  }

  /**
   * Set the default cell selection when opening the worksheet
   * @param firstRow - First row of selection (0-indexed)
   * @param firstCol - First column of selection (0-indexed)
   * @param lastRow - Last row of selection (0-indexed)
   * @param lastCol - Last column of selection (0-indexed)
   * @example
   * worksheet.setSelection(0, 0, 5, 5); // Select A1:F6
   */
  setSelection(firstRow: number, firstCol: number, lastRow: number, lastCol: number): this {
    this._native.setSelection(firstRow, firstCol, lastRow, lastCol);
    return this;
  }

  /**
   * Set which cell appears in the top-left corner when opening the worksheet
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @example
   * worksheet.setTopLeftCell(10, 0); // Start view at row 11
   */
  setTopLeftCell(row: number, col: number): this {
    this._native.setTopLeftCell(row, col);
    return this;
  }

  /**
   * Let users edit a range of cells in a worksheet that is protected with
   * {@link Worksheet.protect} or a variant of it
   * @param firstRow - First row of range (0-indexed)
   * @param firstCol - First column of range (0-indexed)
   * @param lastRow - Last row of range (0-indexed)
   * @param lastCol - Last column of range (0-indexed)
   * @param options - Optional name of the range and password for editing it
   * @example
   * worksheet.protect();
   * worksheet.unprotectRange(1, 1, 9, 3);
   * worksheet.unprotectRange(1, 5, 9, 5, { name: 'Prices', password: 'secret123' });
   */
  unprotectRange(
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
    options?: UnprotectRangeOptions,
  ): this {
    this._native.unprotectRange(
      firstRow,
      firstCol,
      lastRow,
      lastCol,
      options?.name,
      options?.password,
    );
    return this;
  }

  /**
   * Write the `x14ac` row attributes that Excel 2010 and later write, to get closer to
   * the files Excel saves. This isn't needed to open the file. In constant and low
   * memory mode, call it before writing rows.
   * @param enable - True to write the attributes, false to leave them out (the default)
   * @example
   * worksheet.useX14Extensions(true);
   */
  useX14Extensions(enable: boolean): this {
    this._native.useX14Extensions(enable);
    return this;
  }

  /**
   * Write a rich text string (multi-format text) to a cell
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param richText - RichText instance with formatted segments
   * @example
   * const richText = new RichText()
   *   .addSegment('This is ', normal)
   *   .addSegment('bold', bold);
   * worksheet.writeRichString(0, 0, richText);
   */
  writeRichString(row: number, col: number, richText: RichText): this {
    this._native.writeRichString(row, col, richText._segments);
    return this;
  }

  /**
   * Write a rich text string with an additional cell format
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param richText - RichText instance with formatted segments
   * @param cellFormat - Format to apply to the entire cell
   * @example
   * const richText = new RichText()
   *   .addSegment('Hello ', normal)
   *   .addSegment('World', bold);
   * const cellFormat = new Format().setAlign('center');
   * worksheet.writeRichStringWithFormat(0, 0, richText, cellFormat);
   */
  writeRichStringWithFormat(
    row: number,
    col: number,
    richText: RichText,
    cellFormat: Format,
  ): this {
    this._native.writeRichStringWithFormat(row, col, richText._segments, cellFormat._native);
    return this;
  }

  /**
   * Insert a button at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param button - Button instance
   * @example
   * const button = new Button();
   * button.setCaption('Run Macro').setMacro('MyMacro');
   * worksheet.insertButton(0, 0, button);
   */
  insertButton(row: number, col: number, button: Button): this {
    this._native.insertButton(row, col, button._native);
    return this;
  }

  /**
   * Insert a button at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param button - Button instance
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const button = new Button();
   * button.setCaption('Click Me');
   * worksheet.insertButtonWithOffset(0, 0, button, 10, 5);
   */
  insertButtonWithOffset(
    row: number,
    col: number,
    button: Button,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertButtonWithOffset(row, col, button._native, xOffset, yOffset);
    return this;
  }

  /**
   * Insert a shape at the specified cell position
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param shape - Shape instance
   * @throws If the shape has a URL and the worksheet has more than one chart, or if a second
   *   chart is inserted later: such links can't be written correctly
   * @example
   * const shape = Shape.textbox();
   * shape.setText('Important: Read carefully');
   * worksheet.insertShape(0, 0, shape);
   */
  insertShape(row: number, col: number, shape: Shape): this {
    this._native.insertShape(row, col, shape._native);
    return this;
  }

  /**
   * Insert a shape at the specified cell position with pixel offsets
   * @param row - Row number (0-indexed)
   * @param col - Column number (0-indexed)
   * @param shape - Shape instance
   * @param xOffset - Horizontal offset in whole pixels, from 0 to 1048576
   * @param yOffset - Vertical offset in whole pixels, from 0 to 20971520
   * @example
   * const shape = Shape.textbox();
   * shape.setText('Note');
   * worksheet.insertShapeWithOffset(1, 1, shape, 15, 10);
   */
  insertShapeWithOffset(
    row: number,
    col: number,
    shape: Shape,
    xOffset: number,
    yOffset: number,
  ): this {
    this._native.insertShapeWithOffset(row, col, shape._native, xOffset, yOffset);
    return this;
  }
}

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

/**
 * Table class for creating Excel tables
 *
 * @example
 * const table = new Table();
 * table.setName('SalesData')
 *      .setStyle(9)
 *      .setTotalRow(true);
 * worksheet.addTable(0, 0, 10, 4, table);
 */
export class Table {
  /** Internal native binding */
  _native: RuscTable;

  /** Create a new table */
  constructor() {
    this._native = RuscTable.new();
  }

  /**
   * Set whether the table has a header row
   * @param show - Show header row (default: true)
   */
  setHeaderRow(show: boolean): this {
    this._native.setHeaderRow(show);
    return this;
  }

  /**
   * Set whether the header row has an autofilter, the buttons to filter and sort
   * @param show - Show the autofilter (default: true). `setHeaderRow(false)` turns it off.
   * @throws If it is turned on for a table without a header row
   */
  setAutofilter(show: boolean): this {
    this._native.setAutofilter(show);
    return this;
  }

  /**
   * Set whether the table has a total row
   * @param show - Show total row (default: false)
   */
  setTotalRow(show: boolean): this {
    this._native.setTotalRow(show);
    return this;
  }

  /**
   * Set whether the table has banded rows
   * @param show - Show banded rows (default: true)
   */
  setBandedRows(show: boolean): this {
    this._native.setBandedRows(show);
    return this;
  }

  /**
   * Set whether the table has banded columns
   * @param show - Show banded columns (default: false)
   */
  setBandedColumns(show: boolean): this {
    this._native.setBandedColumns(show);
    return this;
  }

  /**
   * Set whether the first column is formatted
   * @param show - Format first column (default: false)
   */
  setFirstColumn(show: boolean): this {
    this._native.setFirstColumn(show);
    return this;
  }

  /**
   * Set whether the last column is formatted
   * @param show - Format last column (default: false)
   */
  setLastColumn(show: boolean): this {
    this._native.setLastColumn(show);
    return this;
  }

  /**
   * Set the name of the table
   * @param name - Table name (must be unique)
   */
  setName(name: string): this {
    this._native.setName(name);
    return this;
  }

  /** Set alternative text for screen readers */
  setAltText(altText: string): this {
    this._native.setAltText(altText);
    return this;
  }

  /** Set the alternative text title for screen readers */
  setAltTextTitle(title: string): this {
    this._native.setAltTextTitle(title);
    return this;
  }

  /**
   * Set the style of the table
   * @param styleId - Table style ID (0: no style, 1-21: light, 22-49: medium, 50-60: dark)
   * @throws If the ID is outside 0-60
   * @example
   * table.setStyle(30); // Medium style 9, Excel's default
   */
  setStyle(styleId: number): this {
    this._native.setStyle(styleId);
    return this;
  }

  /**
   * Set columns for the table
   * @param columns - Array of TableColumn objects
   */
  setColumns(columns: TableColumn[]): this {
    const nativeColumns = columns.map((col) => col._native);
    this._native.setColumns(nativeColumns);
    return this;
  }
}

/**
 * Function of a {@link TableColumn} total. The totals leave out the rows that are filtered out.
 * `count` counts all values, `countNumbers` only numbers; `none` is no total.
 */
export type TableTotalFunction =
  | 'none'
  | 'average'
  | 'count'
  | 'countNumbers'
  | 'max'
  | 'min'
  | 'stdDev'
  | 'sum'
  | 'var';

/**
 * TableColumn class for configuring table columns
 *
 * @example
 * const col = new TableColumn();
 * col.setHeader('Sales')
 *    .setTotalFunction('sum');
 */
export class TableColumn {
  /** Internal native binding */
  _native: RuscTableColumn;

  /** Create a new table column */
  constructor() {
    this._native = RuscTableColumn.new();
  }

  /**
   * Set the header name for the column
   * @param header - Column header text
   */
  setHeader(header: string): this {
    this._native.setHeader(header);
    return this;
  }

  /**
   * Set the total function for the column, shown if the table has a total row
   * @param func - Name of a function, or a {@link Formula} for a total of your own. The formula
   *   can refer to columns of the table, such as `[Sales]`.
   * @throws If the name is unknown or the formula is empty
   * @example
   * new TableColumn().setHeader('Sales').setTotalFunction('sum');
   *
   * @example
   * new TableColumn()
   *   .setHeader('Sales')
   *   .setTotalFunction(new Formula('=SUM([Sales])*1.2').setResult('1200'));
   */
  setTotalFunction(func: TableTotalFunction | Formula): this {
    this._native.setTotalFunction(typeof func === 'string' ? func : func._data);
    return this;
  }

  /**
   * Set a custom total label for the column, shown instead of a total function
   * @param label - Total row label text
   */
  setTotalLabel(label: string): this {
    this._native.setTotalLabel(label);
    return this;
  }

  /**
   * Set a custom formula for the column
   * @param formula - Formula string, or a {@link Formula} with a result for applications that
   *   don't calculate formulas. `[@Price]` is the value of the column `Price` in the same row.
   * @example
   * new TableColumn().setHeader('Total').setFormula('=[@Price]*[@Quantity]');
   */
  setFormula(formula: Formula | string): this {
    this._native.setFormula(formulaData(formula));
    return this;
  }

  /**
   * Set the format of the cells of the column, which also new rows get in Excel
   *
   * The cells that were written before the table get it, so write the data first. In constant and
   * low memory mode only the formulas and the total get it: write the data with the same format.
   * @param format - Cell format, of which the column keeps a copy
   * @example
   * new TableColumn().setHeader('Sales').setFormat(new Format().setNumFormat('#,##0.00'));
   */
  setFormat(format: Format): this {
    this._native.setFormat(format._native);
    return this;
  }

  /**
   * Set the format of the header of the column
   * @param format - Cell format, of which the column keeps a copy
   * @example
   * new TableColumn().setHeader('Sales').setHeaderFormat(new Format().setAlign('right'));
   */
  setHeaderFormat(format: Format): this {
    this._native.setHeaderFormat(format._native);
    return this;
  }
}

/**
 * Function that a {@link PivotTableValueField} summarizes values with:
 * - `sum`: the default
 * - `count`: how many values there are, also texts
 * - `countNumbers`: how many numbers there are
 * - `average`, `max`, `min`, `product`
 * - `stdDev` and `var`: standard deviation and variance of a sample
 * - `stdDevP` and `varP`: standard deviation and variance of a whole population
 */
export type PivotTableFunction =
  | 'sum'
  | 'count'
  | 'average'
  | 'max'
  | 'min'
  | 'product'
  | 'countNumbers'
  | 'stdDev'
  | 'stdDevP'
  | 'var'
  | 'varP';

/**
 * Layout of a {@link PivotTable}:
 * - `compact`: the labels of all row fields share one column, the default
 * - `outline`: each row field has its own column, and the labels of the next one start a row below
 * - `tabular`: each row field has its own column, and the labels of the next one start in the same
 *   row
 */
export type PivotTableLayout = 'compact' | 'outline' | 'tabular';

/** Number of a {@link PivotTableStyle}. */
type PivotTableStyleNumber =
  | 1
  | 2
  | 3
  | 4
  | 5
  | 6
  | 7
  | 8
  | 9
  | 10
  | 11
  | 12
  | 13
  | 14
  | 15
  | 16
  | 17
  | 18
  | 19
  | 20
  | 21
  | 22
  | 23
  | 24
  | 25
  | 26
  | 27
  | 28;

/**
 * Style of a {@link PivotTable}, by its name in Excel: `light1` to `light28`, `medium1` to
 * `medium28`, `dark1` to `dark28`, or `none`.
 */
export type PivotTableStyle = 'none' | `${'light' | 'medium' | 'dark'}${PivotTableStyleNumber}`;

/**
 * A field whose values a {@link PivotTable} summarizes, for {@link PivotTable.addValueField}.
 *
 * @example
 * const total = new PivotTableValueField('Volume')
 *   .setFunction('average')
 *   .setCustomName('Average volume')
 *   .setNumFormat('#,##0.00');
 */
export class PivotTableValueField {
  /** Internal native binding */
  _native: RuscPivotTableValueField;

  /**
   * Create a value field that shows the sum of a source column
   * @param field - Header of the column in the source data, in the same upper and lower case
   * @throws If the name is empty
   */
  constructor(field: string) {
    this._native = new RuscPivotTableValueField(field);
  }

  /**
   * Set the function that summarizes the values
   * @param func - `sum` by default
   */
  setFunction(func: PivotTableFunction): this {
    this._native.setFunction(func);
    return this;
  }

  /**
   * Set the name to show, instead of one like `Sum of Volume`
   * @param name - Name that no other value field and no header of the source has, upper and lower
   *   case being the same. To show the name of a header, add a space: `'Volume '`.
   * @throws If the name is empty
   */
  setCustomName(name: string): this {
    this._native.setCustomName(name);
    return this;
  }

  /**
   * Set the number format of the values
   * @param numFormat - Excel number format
   * @throws If the format is empty
   * @example
   * valueField.setNumFormat('#,##0.00');
   */
  setNumFormat(numFormat: string): this {
    this._native.setNumFormat(numFormat);
    return this;
  }
}

/**
 * A pivot table, which groups and summarizes the rows of a worksheet range, for
 * {@link Worksheet.addPivotTable}.
 *
 * The file has only the settings of a pivot table, not its content. Excel builds it from the source
 * data when it opens the file, and then asks to save the file on closing. The pivot table stays
 * empty in applications that don't do this, and in Excel on a protected worksheet or in Protected
 * View until editing is enabled.
 *
 * @example
 * const pivotTable = new PivotTable()
 *   .setDataSource('Data!A1:D9')
 *   .addRowField('Region')
 *   .addColumnField('Item')
 *   .addFilterField('Month')
 *   .addValueField(new PivotTableValueField('Volume').setNumFormat('#,##0'))
 *   .setStyle('medium4')
 *   .setLayout('tabular');
 * workbook.addWorksheet('Report').addPivotTable(0, 0, pivotTable);
 */
export class PivotTable {
  /** Internal native binding */
  _native: RuscPivotTable;

  /** Create a pivot table. It needs {@link setDataSource}. */
  constructor() {
    this._native = new RuscPivotTable();
  }

  /**
   * Set the range with the source data: a header row with the field names and at least one row of
   * data.
   *
   * The headers must not be empty or the same, also not in another case. Use texts: a number is
   * taken without its format and a date as its serial number, which Excel then doesn't find. A
   * formula needs a result, from {@link Formula.setResult} or {@link Worksheet.setFormulaResult}.
   * Saving fails for other headers, and if the workbook has no such worksheet; it can be added after
   * the pivot table.
   * @param range - Range with the worksheet name, e.g. `'Data!A1:D9'` or
   *   `"'Sales 2026'!$A$1:$D$9"`
   * @throws If the range is invalid or has only one row
   * @example
   * pivotTable.setDataSource('Data!A1:D9');
   */
  setDataSource(range: string): this;
  /**
   * Set the range with the source data by its position
   * @param sheetName - Worksheet name, without quotes
   * @param firstRow - Row of the headers (0-indexed)
   * @param firstCol - First column (0-indexed)
   * @param lastRow - Last row (0-indexed)
   * @param lastCol - Last column (0-indexed)
   * @throws If the name or the range is invalid, or the range has only one row
   * @example
   * pivotTable.setDataSource('Data', 0, 0, rows.length, 3);
   */
  setDataSource(
    sheetName: string,
    firstRow: number,
    firstCol: number,
    lastRow: number,
    lastCol: number,
  ): this;
  setDataSource(source: string, ...range: [] | [number, number, number, number]): this {
    if (range.length === 0) this._native.setDataSource(source);
    else this._native.setDataSourceRange(source, ...range);
    return this;
  }

  /**
   * Set the names in the header row of the source data.
   *
   * They are needed if the source worksheet is in constant or low memory mode, where the headers
   * can't be read back. They must be the texts of the headers, which isn't checked in these modes.
   * For other worksheets saving fails if they differ.
   * @param names - Name of each source column
   * @throws If there are no names, or one is empty or used twice, also in another case
   * @example
   * const headers = ['Region', 'Item', 'Volume', 'Month'];
   * workbook.addWorksheetWithConstantMemory('Data').writeRow(0, 0, headers);
   * pivotTable.setDataSource('Data!A1:D9').setFieldNames(headers);
   */
  setFieldNames(names: string[]): this {
    this._native.setFieldNames(names);
    return this;
  }

  /**
   * Show the values of a field as labels on the left. A second row field is nested under the first.
   * @param name - Header of the column in the source data, in the same upper and lower case
   * @throws If the field is already a row, column or filter field
   */
  addRowField(name: string): this {
    this._native.addRowField(name);
    return this;
  }

  /**
   * Show the values of a field as labels at the top. A second column field is nested under the first.
   * @param name - Header of the column in the source data, in the same upper and lower case
   * @throws If the field is already a row, column or filter field
   */
  addColumnField(name: string): this {
    this._native.addColumnField(name);
    return this;
  }

  /**
   * Add a filter for a field, which shows all values at first. The filters are above the rest of the
   * pivot table, one in each row, with an empty row below.
   * @param name - Header of the column in the source data, in the same upper and lower case
   * @throws If the field is already a row, column or filter field
   */
  addFilterField(name: string): this {
    this._native.addFilterField(name);
    return this;
  }

  /**
   * Summarize the values of a field. Several value fields are shown side by side, and can use the
   * same source column. It can be a row, column or filter field as well.
   * @param valueField - Value field, of which the pivot table keeps a copy
   * @throws If its custom name is the name of another value field
   * @example
   * pivotTable
   *   .addValueField(new PivotTableValueField('Volume'))
   *   .addValueField(new PivotTableValueField('Volume').setFunction('count'));
   */
  addValueField(valueField: PivotTableValueField): this {
    this._native.addValueField(valueField._native);
    return this;
  }

  /**
   * Set the layout
   * @param layout - `compact` by default
   */
  setLayout(layout: PivotTableLayout): this {
    this._native.setLayout(layout);
    return this;
  }

  /**
   * Set the style
   * @param style - `light16` by default, as in Excel
   * @example
   * pivotTable.setStyle('medium9');
   */
  setStyle(style: PivotTableStyle): this {
    this._native.setStyle(style);
    return this;
  }

  /**
   * Show the grand totals of the rows, in the last column
   * @param enable - On by default
   */
  setRowGrandTotals(enable: boolean): this {
    this._native.setRowGrandTotals(enable);
    return this;
  }

  /**
   * Show the grand totals of the columns, in the last row
   * @param enable - On by default
   */
  setColumnGrandTotals(enable: boolean): this {
    this._native.setColumnGrandTotals(enable);
    return this;
  }
}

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

/**
 * DocProperties class for setting document metadata
 *
 * @example
 * const props = new DocProperties();
 * props.setAuthor('John Doe')
 *      .setTitle('Sales Report')
 *      .setCompany('ACME Corp');
 * workbook.setProperties(props);
 */
export class DocProperties {
  /** Internal native binding */
  _native: RuscDocProperties;

  /** Create a new DocProperties instance */
  constructor() {
    this._native = RuscDocProperties.new();
  }

  /**
   * Set the document author
   * @param author - Author name
   */
  setAuthor(author: string): this {
    this._native.setAuthor(author);
    return this;
  }

  /**
   * Set the document title
   * @param title - Document title
   */
  setTitle(title: string): this {
    this._native.setTitle(title);
    return this;
  }

  /**
   * Set the document subject
   * @param subject - Document subject
   */
  setSubject(subject: string): this {
    this._native.setSubject(subject);
    return this;
  }

  /**
   * Set the document comment/description
   * @param comment - Document comment
   */
  setComment(comment: string): this {
    this._native.setComment(comment);
    return this;
  }

  /**
   * Set the company name
   * @param company - Company name
   */
  setCompany(company: string): this {
    this._native.setCompany(company);
    return this;
  }

  /**
   * Set the manager name
   * @param manager - Manager name
   */
  setManager(manager: string): this {
    this._native.setManager(manager);
    return this;
  }

  /**
   * Set the document status
   * @param status - Document status (e.g., 'Draft', 'Final')
   */
  setStatus(status: string): this {
    this._native.setStatus(status);
    return this;
  }

  /**
   * Set the document category
   * @param category - Document category
   */
  setCategory(category: string): this {
    this._native.setCategory(category);
    return this;
  }

  /**
   * Set document keywords for searching
   * @param keywords - Comma-separated keywords
   */
  setKeywords(keywords: string): this {
    this._native.setKeywords(keywords);
    return this;
  }

  /**
   * Set the hyperlink base URL
   * @param base - Base URL for relative hyperlinks
   */
  setHyperlinkBase(base: string): this {
    this._native.setHyperlinkBase(base);
    return this;
  }

  /**
   * Set the creation time of the document, which is the current time by default. A fixed time makes files with the same content identical.
   * @param datetime - Date and time in UTC, without a fraction of a second
   * @throws If the date is invalid or outside of the years 1900 to 9999
   * @example
   * props.setCreationDatetime(new Date('2026-01-25T12:30:00Z'));
   */
  setCreationDatetime(datetime: DatetimeValue): this {
    this._native.setCreationDatetime(datetime);
    return this;
  }

  /**
   * Set a custom property, shown in the Custom tab of Excel's document properties. Setting a
   * name again replaces its value; upper and lower case are the same.
   * @param name - Name of up to 255 characters
   * @param value - Text of up to 255 characters, number, boolean or date. A `Date` is its UTC
   *   date and time, without a fraction of a second.
   * @throws If the name is empty, or the name or the value is too long or invalid
   * @example
   * props
   *   .setCustomProperty('Checked by', 'Admin')
   *   .setCustomProperty('Document number', 55301)
   *   .setCustomProperty('Approved', true)
   *   .setCustomProperty('Due', new Date('2026-06-30'));
   */
  setCustomProperty(name: string, value: string | number | boolean | Date): this {
    this._native.setCustomProperty(name, value);
    return this;
  }
}

/**
 * Button class for Excel form control buttons
 *
 * @example
 * const button = new Button();
 * button.setCaption('Click Me')
 *       .setMacro('MyMacro')
 *       .setWidth(100)
 *       .setHeight(30);
 * worksheet.insertButton(0, 0, button);
 */
export class Button {
  /** Internal native binding */
  _native: RuscButton;

  /** Create a new button */
  constructor() {
    this._native = RuscButton.new();
  }

  /**
   * Set the button caption/text
   * @param caption - Text displayed on the button
   */
  setCaption(caption: string): this {
    this._native.setCaption(caption);
    return this;
  }

  /**
   * Set the VBA macro to run when button is clicked
   * @param macroName - Name of the VBA macro
   */
  setMacro(macroName: string): this {
    this._native.setMacro(macroName);
    return this;
  }

  /**
   * Set the button width in pixels
   * @param width - Width in whole pixels, from 1 to 1048576
   */
  setWidth(width: number): this {
    this._native.setWidth(width);
    return this;
  }

  /**
   * Set the button height in pixels
   * @param height - Height in whole pixels, from 1 to 20971520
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
   * Set how the button moves and sizes with cells
   * @param option - Movement option: 'moveAndSize', 'moveOnly', 'none', or 'moveAndSizeAfter'
   */
  setObjectMovement(option: ObjectMovement): this {
    this._native.setObjectMovement(option);
    return this;
  }
}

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

/**
 * Workbook class for Excel file creation
 *
 * @example
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet('Sheet1');
 * worksheet.write(0, 0, 'Hello World');
 * workbook.save('output.xlsx');
 */
export class Workbook {
  /** Internal native binding */
  _native: RuscWorkbook;

  /** The worksheet and chartsheet objects by their index, so that each sheet has one object. */
  private readonly _worksheets = new Map<number, Worksheet>();
  private readonly _chartsheets = new Map<number, Chartsheet>();

  /** Create a new workbook */
  constructor() {
    this._native = new RuscWorkbook();
  }

  /**
   * Add a new worksheet to the workbook
   * @param name - Optional worksheet name
   * @returns Worksheet instance
   */
  addWorksheet(name?: string): Worksheet {
    return this.worksheetOf(this._native.addWorksheet(name));
  }

  /**
   * Add a new worksheet with constant memory mode (minimal memory footprint)
   * Sequential row writing only, limited merge support, no tables.
   * @param name - Optional worksheet name
   * @returns Worksheet instance in constant memory mode
   */
  addWorksheetWithConstantMemory(name?: string): Worksheet {
    return this.worksheetOf(this._native.addWorksheetWithConstantMemory(name));
  }

  /**
   * Add a new worksheet with low memory mode (balanced optimization)
   * Good for large datasets with repeated strings.
   * @param name - Optional worksheet name
   * @returns Worksheet instance in low memory mode
   */
  addWorksheetWithLowMemory(name?: string): Worksheet {
    return this.worksheetOf(this._native.addWorksheetWithLowMemory(name));
  }

  /**
   * Add a new chartsheet, a sheet that only has a chart
   *
   * The tab comes after those of the sheets added before. The data of the chart are in a
   * worksheet.
   * @param name - Optional name; the default names are `Chart1`, `Chart2`, etc.
   * @returns Chartsheet instance, which needs a chart: {@link Chartsheet.insertChart}
   * @throws If the name isn't valid
   * @example
   * const chart = new Chart('pie').pushSeries(
   *   new ChartSeries().setCategories('Data!$A$2:$A$5').setValues('Data!$B$2:$B$5'),
   * );
   * workbook.addChartsheet('Shares').insertChart(chart).setActive(true);
   */
  addChartsheet(name?: string): Chartsheet {
    return this.chartsheetOf(this._native.addChartsheet(name));
  }

  /**
   * Get all worksheets and chartsheets, in the order of their tabs
   * @returns New array with the objects that {@link addWorksheet} and {@link addChartsheet}
   *   returned. Saving an empty workbook adds a worksheet to it.
   * @example
   * for (const sheet of workbook.worksheets()) {
   *   sheet.setLandscape();
   *   if (sheet instanceof Worksheet) sheet.autofit();
   * }
   */
  worksheets(): (Worksheet | Chartsheet)[] {
    return this._native
      .worksheets()
      .map((sheet) => (sheet.isChartsheet() ? this.chartsheetOf(sheet) : this.worksheetOf(sheet)));
  }

  /**
   * Get a worksheet by its position
   * @param index - Position among all sheets, chartsheets included (0-indexed)
   * @returns The object that {@link addWorksheet} returned
   * @throws If there is no such sheet or it is a chartsheet
   * @example
   * workbook.worksheetFromIndex(0).write(0, 0, 'First sheet');
   */
  worksheetFromIndex(index: number): Worksheet {
    return this.worksheetOf(this._native.worksheetFromIndex(index));
  }

  /**
   * Get a worksheet by its current name
   * @param name - Name, in the same upper and lower case
   * @returns The object that {@link addWorksheet} returned
   * @throws If there is no such sheet or it is a chartsheet
   * @example
   * workbook.worksheetFromName('Data').write(0, 0, 'Name');
   */
  worksheetFromName(name: string): Worksheet {
    return this.worksheetOf(this._native.worksheetFromName(name));
  }

  /**
   * Get a chartsheet by its position
   * @param index - Position among all sheets, worksheets included (0-indexed)
   * @returns The object that {@link addChartsheet} returned
   * @throws If there is no such sheet or it is a worksheet
   */
  chartsheetFromIndex(index: number): Chartsheet {
    return this.chartsheetOf(this._native.chartsheetFromIndex(index));
  }

  /**
   * Get a chartsheet by its current name
   * @param name - Name, in the same upper and lower case
   * @returns The object that {@link addChartsheet} returned
   * @throws If there is no such sheet or it is a worksheet
   */
  chartsheetFromName(name: string): Chartsheet {
    return this.chartsheetOf(this._native.chartsheetFromName(name));
  }

  /** The object of a worksheet, which is made for the first native one. */
  private worksheetOf(native: RuscWorksheet): Worksheet {
    const index = native.index();
    const worksheet = this._worksheets.get(index) ?? new Worksheet(native);
    this._worksheets.set(index, worksheet);
    return worksheet;
  }

  /** The object of a chartsheet, which is made for the first native one. */
  private chartsheetOf(native: RuscWorksheet): Chartsheet {
    const index = native.index();
    const chartsheet = this._chartsheets.get(index) ?? new Chartsheet(native);
    this._chartsheets.set(index, chartsheet);
    return chartsheet;
  }

  /**
   * Set custom temporary directory for constant/low memory modes
   * Must be called BEFORE adding memory mode worksheets
   * @param dir - Directory path for temporary files
   */
  setTempdir(dir: string): void {
    return this._native.setTempdir(bindingPath(dir));
  }

  /**
   * Set the default workbook format and row/column dimensions.
   * Must be called before adding worksheets.
   * @param format - Default cell format
   * @param rowHeight - Default row height in whole pixels, from 1
   * @param columnWidth - Supported default column width in pixels: 56, 64, 72, 80, 88, 96, 104,
   *   120, 128 or 136
   */
  setDefaultFormat(format: Format, rowHeight: number, columnWidth: number): void {
    return this._native.setDefaultFormat(format._native, rowHeight, columnWidth);
  }

  /**
   * Use the Excel 2023 Office theme with the Aptos default font.
   * Must be called before adding worksheets.
   */
  useExcel2023Theme(): void {
    return this._native.useExcel2023Theme();
  }

  /**
   * Set the zip compression level of the xlsx container.
   * Lower levels are faster, higher levels produce smaller files.
   * @param level - Compression level from 1 to 9 (default: 6)
   * @throws Error if the level is outside 1-9
   * @example
   * workbook.setZipCompressionLevel(1); // fastest
   */
  setZipCompressionLevel(level: number): void {
    return this._native.setZipCompressionLevel(level);
  }

  /**
   * Allow the xlsx file, and the files inside it, to exceed the 4 GB limit of a
   * standard zip file by using ZIP64. Without it, saving such a workbook fails.
   * Worksheets reach the limit at roughly 150 million cells. Excel reads ZIP64
   * files; some other readers don't.
   * @param enable - True to use ZIP64
   * @example
   * workbook.useZipLargeFile(true);
   */
  useZipLargeFile(enable: boolean): void {
    return this._native.useZipLargeFile(enable);
  }

  /**
   * Set when Excel recalculates the workbook's formulas
   * @param mode - `automatic` (default), `manual`, or `partial` (all but data tables)
   * @example
   * workbook.setCalculationMode('manual');
   */
  setCalculationMode(mode: CalculationMode): void {
    return this._native.setCalculationMode(mode);
  }

  /**
   * Set the width of the worksheet tab bar as a percentage of the space it
   * shares with the horizontal scroll bar
   * @param ratio - Percentage from 0 to 100 (default: 60)
   * @throws Error if the ratio is outside 0-100
   * @example
   * workbook.setTabRatio(80);
   */
  setTabRatio(ratio: number): void {
    return this._native.setTabRatio(ratio);
  }

  /**
   * Load a custom theme from a .thmx, .xlsx, or theme XML file.
   * Must be called before adding worksheets.
   */
  useCustomTheme(path: string): void {
    return this._native.useCustomTheme(bindingPath(path));
  }

  /**
   * Save the workbook to a file
   *
   * If rust_xlsxwriter fails unexpectedly, this and the other ways of saving give an error, and
   * the workbook can't be used any more: it may have lost content. Create it again. As after
   * other errors while the file is written, an incomplete file can be left.
   * @param filename - Path where the file should be saved
   */
  save(filename: string): void {
    return this._native.save(bindingPath(filename));
  }

  /**
   * Save the workbook to a Buffer
   *
   * In browsers the result is a `Buffer` from the `buffer` package, a
   * `Uint8Array` subclass, so it can be passed to `Blob` directly.
   * @returns Buffer containing the Excel file data
   * @example
   * // In a browser
   * const blob = new Blob([workbook.saveToBuffer()], {
   *   type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
   * });
   */
  saveToBuffer(): Buffer {
    return this._native.saveToBuffer();
  }

  /**
   * Save the workbook to a file without blocking the event loop
   *
   * The file is written on a worker thread. Until the promise settles, the
   * workbook and its worksheets can't be used: their methods throw, and another
   * save rejects. Afterwards the workbook can be changed and saved again.
   *
   * The WebAssembly build has no threads, so there the save still blocks.
   * @param filename - Path where the file should be saved
   * @returns A promise that resolves when the file is written
   * @example
   * await workbook.saveAsync('report.xlsx');
   */
  async saveAsync(filename: string): Promise<void> {
    await this._native.saveAsync(bindingPath(filename));
  }

  /**
   * Save the workbook to a Buffer without blocking the event loop
   *
   * Works like {@link saveAsync}, including that the workbook can't be used
   * until the promise settles, and resolves with what {@link saveToBuffer} returns.
   * @returns A promise for a Buffer containing the Excel file data
   * @example
   * response.end(await workbook.saveToBufferAsync());
   */
  async saveToBufferAsync(): Promise<Buffer> {
    return await this._native.saveToBufferAsync();
  }

  /**
   * Save the workbook to a Writable stream
   *
   * Saves the workbook to a temporary file, then pipes that file into the
   * writable without buffering the entire XLSX file in JavaScript memory.
   * The temporary file is removed after the pipeline succeeds or fails.
   * The file is written on a worker thread, as by {@link saveAsync}: until it is
   * complete, the methods of the workbook and its worksheets throw.
   * The promise rejects on native save, read, writable, pipeline, or cleanup errors.
   * Node.js only: in browsers the promise rejects; use {@link saveToBuffer} there.
   *
   * @param writable - A Node.js Writable stream (e.g., fs.createWriteStream, HTTP response)
   * @returns A promise that settles after streaming and temporary-file cleanup complete
   * @example
   * const fs = require('fs');
   * const stream = fs.createWriteStream('output.xlsx');
   * await workbook.saveToStream(stream);
   *
   * @example
   * // HTTP response
   * res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
   * await workbook.saveToStream(res);
   */
  async saveToStream(writable: Writable): Promise<void> {
    const node = nodeProcess();
    if (node === undefined) {
      throw new Error('saveToStream() needs Node.js streams; use saveToBuffer() instead');
    }
    const fs = node.getBuiltinModule('node:fs');
    const os = node.getBuiltinModule('node:os');
    const { join } = node.getBuiltinModule('node:path');
    const { randomBytes } = node.getBuiltinModule('node:crypto');
    const { pipeline } = node.getBuiltinModule('node:stream/promises');
    const tmpFile = join(os.tmpdir(), `rusc-xlsx-${randomBytes(8).toString('hex')}.xlsx`);
    let operationError: unknown;

    try {
      await this._native.saveAsync(tmpFile);
      await pipeline(fs.createReadStream(tmpFile), writable);
    } catch (error) {
      operationError = error;
    }

    try {
      await fs.promises.unlink(tmpFile);
    } catch (cleanupError) {
      if (!isErrnoException(cleanupError) || cleanupError.code !== 'ENOENT') {
        if (operationError) {
          throw new AggregateError(
            [operationError, cleanupError],
            'Failed to save workbook to stream and remove the temporary file',
            { cause: cleanupError },
          );
        }
        throw cleanupError;
      }
    }

    if (operationError) {
      throw operationError;
    }
  }

  /**
   * Define a named range or formula
   * @param name - Name for the range (e.g., 'Sales' or 'Sheet1!Sales' for local names)
   * @param formula - Formula or range (e.g., '=Sheet1!$A$1:$A$10' or '=SUM(A1:A10)')
   * @example
   * workbook.defineName('Sales', '=Sheet1!$A$1:$A$10');
   * workbook.defineName('Sheet1!LocalName', '=Sheet1!$B$1:$B$10');
   */
  defineName(name: string, formula: string): void {
    return this._native.defineName(name, formula);
  }

  /**
   * Set the workbook to be opened in read-only recommended mode
   * Users will be prompted to open as read-only but can choose to edit
   * @example
   * workbook.readOnlyRecommended();
   */
  readOnlyRecommended(): void {
    return this._native.readOnlyRecommended();
  }

  /**
   * Add a VBA macro file to the workbook
   * @param path - Path to the vbaProject.bin file
   * @example
   * workbook.addVbaProject('./vbaProject.bin');
   */
  addVbaProject(path: string): void {
    return this._native.addVbaProject(bindingPath(path));
  }

  /**
   * Add a VBA macro file with its digital signature to the workbook
   *
   * Both files come from the same signed `.xlsm` file, which is a zip file: `xl/vbaProject.bin`
   * and `xl/vbaProjectSignature.bin`. The signature isn't checked against the macros; Excel does
   * that when it opens the file.
   * @param project - Path to the vbaProject.bin file
   * @param signature - Path to the vbaProjectSignature.bin file
   * @throws If a file can't be read or isn't what it should be
   * @example
   * workbook.addVbaProjectWithSignature('./vbaProject.bin', './vbaProjectSignature.bin');
   * workbook.save('macros.xlsm');
   */
  addVbaProjectWithSignature(project: string, signature: string): void {
    return this._native.addVbaProjectWithSignature(bindingPath(project), bindingPath(signature));
  }

  /**
   * Set the name that VBA macros use for the workbook, when it isn't the default one,
   * `ThisWorkbook`. {@link Worksheet.setVbaName} sets the one of a worksheet.
   * @param name - Name of at most 31 letters, digits and underscores that starts with a letter
   * @throws If the name isn't valid
   * @example
   * workbook.setVbaName('MyWorkbook');
   */
  setVbaName(name: string): void {
    return this._native.setVbaName(name);
  }

  /**
   * Add a Custom UI XML file, which customizes the ribbon
   *
   * A workbook can have one file for Excel 2007, with the namespace
   * `http://schemas.microsoft.com/office/2006/01/customui`, and one for Excel 2010 and later, with
   * `http://schemas.microsoft.com/office/2009/07/customui`. Mostly the second one is enough.
   * Controls that run macros also need {@link addVbaProject}, and then the name of the saved file
   * must end with `.xlsm`.
   * @param path - Path to the XML file, in UTF-8
   * @throws If the file can't be read, its root element isn't `customUI` in one of the namespaces,
   *   or the workbook already has a file with the same namespace
   * @example
   * workbook.addCustomUi('./customUI14.xml');
   * workbook.addVbaProject('./vbaProject.bin');
   * workbook.save('ribbon.xlsm');
   */
  addCustomUi(path: string): void {
    return this._native.addCustomUi(bindingPath(path));
  }

  /**
   * Set document properties (metadata) for the workbook
   * @param properties - DocProperties instance with metadata
   * @example
   * const props = new DocProperties();
   * props.setAuthor('Jane Doe').setTitle('Report');
   * workbook.setProperties(props);
   */
  setProperties(properties: DocProperties): void {
    return this._native.setProperties(properties._native);
  }
}

// Native bindings for advanced use
export {
  RuscFormat,
  RuscNote,
  RuscFormula,
  RuscDataValidation,
  RuscFilterCondition,
  RuscChart,
  RuscChartDataLabel,
  RuscChartDataTable,
  RuscChartErrorBars,
  RuscChartFont,
  RuscChartFormat,
  RuscChartGradientFill,
  RuscChartGradientStop,
  RuscChartLayout,
  RuscChartLine,
  RuscChartMarker,
  RuscChartPatternFill,
  RuscChartPoint,
  RuscChartSeries,
  RuscChartSolidFill,
  RuscChartTrendline,
  RuscWorkbook,
  RuscWorksheet,
  RuscProtectionOptions,
  RuscRichText,
  RuscImage,
  RuscTable,
  RuscTableColumn,
  RuscPivotTable,
  RuscPivotTableValueField,
  RuscSparkline,
  RuscDocProperties,
  RuscButton,
  RuscShape,
  RuscShapeFormat,
  RuscShapeLine,
  RuscShapeSolidFill,
  RuscShapePatternFill,
  RuscShapeGradientFill,
  RuscShapeGradientStop,
  RuscShapeFont,
  RuscShapeText,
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
};
export type { RuscConditionalFormat, RuscFormulaData, RuscUrlData };

// Cell references, names and widths; documented on the Rust functions in src/utility.rs
export {
  cellAutofitWidth,
  cellRange,
  cellRangeAbsolute,
  checkName,
  checkSheetName,
  columnNameToNumber,
  columnNumberToName,
  quoteSheetName,
  rowColToCell,
  rowColToCellAbsolute,
  worksheetRange,
  worksheetRangeAbsolute,
} from './index.js';

// Rust allocator diagnostics; documented on the Rust functions in src/lib.rs
export { rustMemoryResetPeak, rustMemoryStats } from './index.js';
