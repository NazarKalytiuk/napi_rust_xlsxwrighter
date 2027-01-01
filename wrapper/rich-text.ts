// Strings with more than one format.

import type { Format } from './format.ts';
import type { RuscFormat } from './native.ts';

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
