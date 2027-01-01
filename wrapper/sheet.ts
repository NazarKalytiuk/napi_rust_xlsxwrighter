// What worksheets and chartsheets have in common.

import type { Image } from './image.ts';
import type { RuscWorksheet } from './native.ts';
import type { ProtectionOptions } from './protection.ts';
import type { Color } from './types.ts';

/** Section of a worksheet header or footer that an image is set in */
export type HeaderImagePosition = 'left' | 'center' | 'right';

/** What a {@link Worksheet} and a {@link Chartsheet} have in common. */
export abstract class Sheet {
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
