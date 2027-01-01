// Links of cells and objects.

import type { RuscUrlData } from './native.ts';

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
export function urlData(url: Url | string): RuscUrlData | string {
  return typeof url === 'string' ? url : url._data;
}
