# Формули (`formula`)

[← Coverage dashboard](../rust-xlsxwriter-coverage-checklist.md)

> Pinned baseline: `rust_xlsxwriter 0.109.0`; **10 grouped capabilities**, **15 canonical symbol rows**.

- Grouped: **3 full · 0 partial · 7 missing · 0 N/A**.
- Symbol rows: **3 full · 0 partial · 12 missing · 0 N/A**.
- `[x] FULL`; `[ ] PARTIAL`; `[ ] MISSING`; plain `N/A` is outside the compiled/runtime denominator.
- Before marking `FULL`, satisfy the [shared definition of done](../rust-xlsxwriter-coverage-checklist.md#definition-of-done).

## `Formula`

- [x] **FULL** `rust_xlsxwriter::formula::Formula#struct` — → `Formula class`, `RuscFormula class/factory` — evidence: `runtime` <!-- coverage-capability:rust_xlsxwriter::formula::Formula#struct --><!-- coverage-row:rust_xlsxwriter::formula::Formula#struct -->
- [x] **FULL** `rust_xlsxwriter::formula::Formula#struct::new#function` — → `Formula::constructor`, `RuscFormula::constructor` — evidence: `static-forwarding` — tests: `tests/conditional-format-classes.test.mjs:103`, `tests/conditional-format-classes.test.mjs:120`, `tests/conditional-format-classes.test.mjs:136` <!-- coverage-capability:rust_xlsxwriter::formula::Formula#struct::new#function --><!-- coverage-row:rust_xlsxwriter::formula::Formula#struct::new#function -->
- [x] **FULL** `rust_xlsxwriter::formula::Formula#struct::set_result#function` — → `Formula.prototype.setResult`, `RuscFormula.prototype.setResult` — evidence: `differential-runtime` — tests: `tests/conditional-format-classes.test.mjs:120`, `tests/filter-conditions.test.mjs:338`, `tests/filter-conditions.test.mjs:339` <!-- coverage-capability:rust_xlsxwriter::formula::Formula#struct::set_result#function --><!-- coverage-row:rust_xlsxwriter::formula::Formula#struct::set_result#function -->
- [ ] **MISSING** `rust_xlsxwriter::formula::Formula#struct::set_result_typed#function` — evidence: `runtime` — gap: `Formula.setResult()` takes only a string, whose type is guessed: the text `'5'` or `'TRUE'` can't be a result. Needs `setResult()` to also take a number, a boolean or a cell error, and a way to force a text. <!-- coverage-capability:rust_xlsxwriter::formula::Formula#struct::set_result_typed#function --><!-- coverage-row:rust_xlsxwriter::formula::Formula#struct::set_result_typed#function -->

## `FormulaResult`

- [ ] **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum` — evidence: `runtime` — gap: No class or method takes a typed result, and every result goes through `Formula.setResult()` as a string. <!-- coverage-capability:rust_xlsxwriter::formula::FormulaResult#enum --><!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum -->
- [ ] **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Boolean#variant` — evidence: `runtime` — gap: Only the string `'TRUE'` or `'FALSE'` gives a boolean result. <!-- coverage-capability:rust_xlsxwriter::formula::FormulaResult#enum::Boolean#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Boolean#variant` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Boolean#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Boolean#variant::0#field` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Boolean#variant::0#field -->
- [ ] **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Error#variant` — evidence: `runtime` — gap: Only the string of an error, such as `'#N/A'`, gives an error result; a misspelled one becomes a text. <!-- coverage-capability:rust_xlsxwriter::formula::FormulaResult#enum::Error#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Error#variant` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Error#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Error#variant::0#field` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Error#variant::0#field -->
- [ ] **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Inferred#variant` — evidence: `runtime` — gap: `setResult()` works like this variant, but there is no typed result to choose it from. <!-- coverage-capability:rust_xlsxwriter::formula::FormulaResult#enum::Inferred#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Inferred#variant` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Inferred#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Inferred#variant::0#field` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Inferred#variant::0#field -->
- [ ] **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Number#variant` — evidence: `runtime` — gap: A number has to be converted to a string for `setResult()`; `NaN` and infinite numbers would become errors here, but are texts there. <!-- coverage-capability:rust_xlsxwriter::formula::FormulaResult#enum::Number#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Number#variant` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Number#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::Number#variant::0#field` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::Number#variant::0#field -->
- [ ] **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::String#variant` — evidence: `runtime` — gap: A text that looks like a number, a boolean or an error, such as `'007'`, can't be a text result. <!-- coverage-capability:rust_xlsxwriter::formula::FormulaResult#enum::String#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::String#variant` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::String#variant -->
  - **MISSING** `rust_xlsxwriter::formula::FormulaResult#enum::String#variant::0#field` <!-- coverage-row:rust_xlsxwriter::formula::FormulaResult#enum::String#variant::0#field -->
