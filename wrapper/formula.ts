// Formulas with their results.

import type { RuscFormulaData } from './native.ts';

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
export function formulaData(formula: Formula | string): RuscFormulaData {
  return typeof formula === 'string' ? { formula } : formula._data;
}

/** The text of a `Formula` or a formula string. */
export function formulaText(formula: Formula | string): string {
  return formulaData(formula).formula;
}
