// Images.

import { RuscImage } from './native.ts';
import { bindingPath } from './runtime.ts';
import type { ObjectMovement } from './types.ts';
import { type Url, urlData } from './url.ts';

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
