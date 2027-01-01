// Data validation rules.

import { type Formula, formulaText } from './formula.ts';
import { RuscDataValidation } from './native.ts';
import type { DatetimeValue } from './types.ts';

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
 * A time of day from 00:00 to 23:59:59.999: a string such as `'09:30'`, `'09:30:15'` or
 * `'09:30:15.250'`, or an object with the parts
 */
export type TimeValue = string | { hour: number; min?: number; sec?: number };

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
