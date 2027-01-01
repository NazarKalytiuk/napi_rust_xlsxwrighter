// Document properties.

import { RuscDocProperties } from './native.ts';
import type { DatetimeValue } from './types.ts';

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
