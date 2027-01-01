// Cell notes.

import { RuscNote } from './native.ts';
import type { RgbColor } from './types.ts';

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
