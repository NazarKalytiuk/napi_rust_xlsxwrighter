// Conditions of autofilters.

import { RuscFilterCondition } from './native.ts';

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
