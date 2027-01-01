// Form buttons.

import { RuscButton } from './native.ts';
import type { ObjectMovement } from './types.ts';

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
