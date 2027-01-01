/**
 * Tests for DataValidation
 */

import { afterAll, beforeAll, describe, expect, test } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { DataValidation, Formula, Workbook } from '../wrapper.ts';
import { cleanupTestOutput, createTestOutputDir, readXlsxPart } from './test-helpers.mjs';

describe('Data Validation', () => {
  let testOutputDir;

  beforeAll(() => {
    testOutputDir = createTestOutputDir();
  });

  afterAll(() => cleanupTestOutput(testOutputDir));

  describe('DataValidation Creation', () => {
    test('should create a new data validation', () => {
      const validation = new DataValidation();
      expect(validation).toBeInstanceOf(DataValidation);
      expect(validation._native).toBeDefined();
    });
  });

  describe('List Validation', () => {
    test('should create dropdown with string list', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('List');

      worksheet.write(0, 0, 'Select Status:');

      const validation = new DataValidation().allowListStrings([
        'Pending',
        'In Progress',
        'Completed',
      ]);

      worksheet.addDataValidation(0, 1, 0, 1, validation);

      const outputPath = path.join(testOutputDir, 'validation-list.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should create dropdown with input and error messages', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('List with Messages');

      const validation = new DataValidation()
        .allowListStrings(['Option 1', 'Option 2', 'Option 3'])
        .setInputTitle('Select Option')
        .setInputMessage('Choose one of the available options')
        .setErrorTitle('Invalid Selection')
        .setErrorMessage('Please select from the dropdown list')
        .setErrorStyle('stop');

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-list-messages.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should create dropdown from cell range formula', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('List Formula');

      // Write list values
      worksheet.write(5, 0, 'Apple');
      worksheet.write(6, 0, 'Banana');
      worksheet.write(7, 0, 'Orange');

      // Reference the list
      const validation = new DataValidation().allowListFormula('=$A$6:$A$8');

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-list-formula.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Number Validation', () => {
    test('should validate whole number between range', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Whole Number Range');

      worksheet.write(0, 0, 'Enter Age (18-100):');

      const validation = new DataValidation()
        .allowWholeNumberBetween(18, 100)
        .setInputTitle('Age')
        .setInputMessage('Enter your age between 18 and 100');

      worksheet.addDataValidation(0, 1, 0, 1, validation);

      const outputPath = path.join(testOutputDir, 'validation-whole-number.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should validate whole number with rule', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Whole Number Rule');

      worksheet.write(0, 0, 'Enter value > 10:');

      const validation = new DataValidation()
        .allowWholeNumber('greaterThan', 10)
        .setErrorTitle('Too Small')
        .setErrorMessage('Value must be greater than 10');

      worksheet.addDataValidation(0, 1, 0, 1, validation);

      const outputPath = path.join(testOutputDir, 'validation-whole-rule.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should validate decimal number between range', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Decimal Range');

      worksheet.write(0, 0, 'Enter Price ($0.01 - $999.99):');

      const validation = new DataValidation()
        .allowDecimalNumberBetween(0.01, 999.99)
        .setInputTitle('Price')
        .setInputMessage('Enter a price between $0.01 and $999.99');

      worksheet.addDataValidation(0, 1, 0, 1, validation);

      const outputPath = path.join(testOutputDir, 'validation-decimal.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should validate decimal number with rule', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Decimal Rule');

      worksheet.write(0, 0, 'Enter value >= 0:');

      const validation = new DataValidation()
        .allowDecimalNumber('greaterThanOrEqual', 0)
        .setErrorStyle('warning')
        .setErrorTitle('Negative Value')
        .setErrorMessage('Value should not be negative');

      worksheet.addDataValidation(0, 1, 0, 1, validation);

      const outputPath = path.join(testOutputDir, 'validation-decimal-rule.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Custom Validation', () => {
    test('should validate with custom formula', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Custom');

      worksheet.write(0, 0, 'Enter Even Number:');

      const validation = new DataValidation()
        .allowCustom('=MOD(B1,2)=0')
        .setInputTitle('Even Number')
        .setInputMessage('Enter an even number')
        .setErrorTitle('Not Even')
        .setErrorMessage('The number must be even');

      worksheet.addDataValidation(0, 1, 0, 1, validation);

      const outputPath = path.join(testOutputDir, 'validation-custom.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should allow any value with info message', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Any Value');

      const validation = new DataValidation()
        .allowAnyValue()
        .setInputTitle('Information')
        .setInputMessage('You can enter any value here');

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-any.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Validation Configuration', () => {
    test('should configure ignore blank', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Ignore Blank');

      const validation = new DataValidation().allowWholeNumberBetween(1, 100).ignoreBlank(false); // Don't allow blank

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-no-blank.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should configure dropdown visibility', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('No Dropdown');

      const validation = new DataValidation().allowListStrings(['A', 'B', 'C']).showDropdown(false); // Hide dropdown arrow

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-no-dropdown.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should configure message visibility', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('No Messages');

      const validation = new DataValidation()
        .allowWholeNumberBetween(1, 10)
        .showInputMessage(false)
        .showErrorMessage(false);

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-no-messages.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Error Styles', () => {
    test('should use stop error style', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Stop');

      const validation = new DataValidation()
        .allowWholeNumberBetween(1, 10)
        .setErrorStyle('stop')
        .setErrorMessage('You cannot proceed with invalid data');

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-error-stop.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should use warning error style', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Warning');

      const validation = new DataValidation()
        .allowWholeNumberBetween(1, 10)
        .setErrorStyle('warning')
        .setErrorMessage('Data is outside recommended range, but you can continue');

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-error-warning.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should use information error style', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Information');

      const validation = new DataValidation()
        .allowWholeNumberBetween(1, 10)
        .setErrorStyle('information')
        .setErrorMessage('Note: Value is outside the normal range');

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-error-info.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Multiple Validations', () => {
    test('should apply validation to multiple cells', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Multiple Cells');

      const validation = new DataValidation().allowListStrings(['Red', 'Green', 'Blue']);

      // Apply to a range
      worksheet.addDataValidation(0, 0, 5, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-multiple.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });

    test('should apply different validations to different ranges', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Different Validations');

      worksheet.write(0, 0, 'Status:');
      const statusValidation = new DataValidation().allowListStrings(['Active', 'Inactive']);
      worksheet.addDataValidation(0, 1, 0, 1, statusValidation);

      worksheet.write(1, 0, 'Priority:');
      const priorityValidation = new DataValidation().allowWholeNumberBetween(1, 5);
      worksheet.addDataValidation(1, 1, 1, 1, priorityValidation);

      worksheet.write(2, 0, 'Category:');
      const categoryValidation = new DataValidation().allowListStrings(['Bug', 'Feature', 'Task']);
      worksheet.addDataValidation(2, 1, 2, 1, categoryValidation);

      const outputPath = path.join(testOutputDir, 'validation-different.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Method Chaining', () => {
    test('should support full method chaining', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Chained');

      const validation = new DataValidation()
        .allowWholeNumberBetween(1, 100)
        .ignoreBlank(true)
        .showDropdown(true)
        .showInputMessage(true)
        .showErrorMessage(true)
        .setInputTitle('Score')
        .setInputMessage('Enter a score between 1 and 100')
        .setErrorTitle('Invalid Score')
        .setErrorMessage('Score must be between 1 and 100')
        .setErrorStyle('stop');

      expect(validation).toBeInstanceOf(DataValidation);

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const outputPath = path.join(testOutputDir, 'validation-chained.xlsx');
      workbook.save(outputPath);

      expect(fs.existsSync(outputPath)).toBe(true);
    });
  });

  describe('Validation to Buffer', () => {
    test('should save validation to buffer', () => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet('Buffer');

      const validation = new DataValidation().allowListStrings(['A', 'B', 'C']);

      worksheet.addDataValidation(0, 0, 0, 0, validation);

      const buffer = workbook.saveToBuffer();
      expect(buffer).toBeInstanceOf(Buffer);
      expect(buffer.length).toBeGreaterThan(0);
    });
  });
});

/** The `<dataValidation>` element written for a validation on A1. */
function validationXml(validation) {
  const workbook = new Workbook();
  workbook.addWorksheet().addDataValidation(0, 0, 0, 0, validation);
  const sheet = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
  return /<dataValidation [^>]*(?:\/>|>[\s\S]*?<\/dataValidation>)/.exec(sheet)?.[0];
}

describe('Data validation XLSX output', () => {
  const RULES = [
    'equal',
    'notEqual',
    'greaterThan',
    'lessThan',
    'greaterThanOrEqual',
    'lessThanOrEqual',
  ];

  test.each(RULES)('writes the %s rule for whole numbers', (rule) => {
    const xml = validationXml(new DataValidation().allowWholeNumber(rule, 5));
    expect(xml).toContain(`type="whole" operator="${rule}"`);
    expect(xml).toContain('<formula1>5</formula1>');
  });

  test.each(RULES)('writes the %s rule for decimal numbers', (rule) => {
    const xml = validationXml(new DataValidation().allowDecimalNumber(rule, 2.5));
    expect(xml).toContain(`type="decimal" operator="${rule}"`);
    expect(xml).toContain('<formula1>2.5</formula1>');
  });

  test.each(RULES)('writes the %s rule for text lengths', (rule) => {
    const xml = validationXml(new DataValidation().allowTextLength(rule, 40));
    expect(xml).toContain(`type="textLength" operator="${rule}"`);
    expect(xml).toContain('<formula1>40</formula1>');
  });

  test('writes a text length between two lengths', () => {
    const xml = validationXml(new DataValidation().allowTextLengthBetween(0, 32767));
    // Between is Excel's default operator, so it isn't written.
    expect(xml).toMatch(/^<dataValidation type="textLength" allowBlank/);
    expect(xml).toContain('<formula1>0</formula1><formula2>32767</formula2>');
  });

  test.each(RULES)('writes the %s rule for text lengths from a formula', (rule) => {
    const xml = validationXml(new DataValidation().allowTextLengthFormula(rule, '=$B$1'));
    expect(xml).toContain(`type="textLength" operator="${rule}"`);
    expect(xml).toContain('<formula1>$B$1</formula1>');
  });

  test('replaces an earlier rule and keeps later messages', () => {
    const xml = validationXml(
      new DataValidation()
        .allowWholeNumber('equal', 1)
        .allowTextLength('lessThanOrEqual', 10)
        .setErrorTitle('Too long'),
    );
    expect(xml).toContain('type="textLength" operator="lessThanOrEqual"');
    expect(xml).toContain('errorTitle="Too long"');
  });

  test.each([-1, 2.5, Number.NaN, Number.POSITIVE_INFINITY, 2 ** 32])(
    'rejects the text length %s',
    (length) => {
      expect(() => new DataValidation().allowTextLength('equal', length)).toThrow(
        'Text length must be a whole number from 0 to 4294967295',
      );
    },
  );

  test('rejects a negative or fractional text length range', () => {
    expect(() => new DataValidation().allowTextLengthBetween(-1, 5)).toThrow(
      'Minimum text length must be a whole number from 0 to 4294967295, got -1',
    );
    expect(() => new DataValidation().allowTextLengthBetween(1, 5.5)).toThrow(
      'Maximum text length must be a whole number from 0 to 4294967295, got 5.5',
    );
  });

  test('rejects an unknown text length rule', () => {
    expect(() => new DataValidation().allowTextLength('between', 5)).toThrow(
      'Invalid validation rule: between',
    );
    expect(() => new DataValidation().allowTextLengthFormula('between', '=$B$1')).toThrow(
      'Invalid validation rule: between',
    );
  });
});

const setOptions = (validation) =>
  validation
    .ignoreBlank(false)
    .showDropdown(false)
    .showInputMessage(false)
    .showErrorMessage(false)
    .setInputTitle('Input title')
    .setInputMessage('Input message')
    .setErrorTitle('Error title')
    .setErrorMessage('Error message')
    .setErrorStyle('warning');

describe('DataValidation options and the allow methods', () => {
  test.each([
    ['allowWholeNumber', ['equal', 1]],
    ['allowWholeNumberBetween', [1, 5]],
    ['allowDecimalNumber', ['equal', 1.5]],
    ['allowDecimalNumberBetween', [1.5, 2.5]],
    ['allowTextLength', ['equal', 3]],
    ['allowTextLengthBetween', [1, 5]],
    ['allowTextLengthFormula', ['equal', '=$B$1']],
    ['allowListStrings', [['a', 'b']]],
    ['allowListFormula', ['=$B$1:$B$3']],
    ['allowCustom', ['=A1>1']],
    ['allowAnyValue', []],
  ])('%s keeps the options set before it', (method, args) => {
    const before = setOptions(new DataValidation())[method](...args);
    const after = setOptions(new DataValidation()[method](...args));

    expect(validationXml(before)).toContain('errorTitle="Error title"');
    expect(validationXml(before)).toBe(validationXml(after));
  });

  test('the last allow method replaces the rule of an earlier one', () => {
    const replaced = new DataValidation().allowWholeNumberBetween(1, 5).allowListStrings(['a']);
    const list = new DataValidation().allowListStrings(['a']);

    expect(validationXml(replaced)).toBe(validationXml(list));
  });
});

/** The rules with one value; `between` and `notBetween` have methods of their own. */
const ONE_VALUE_RULES = [
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

/** The type, operator and formulas of a data validation. */
function validationRule(validation) {
  const xml = validationXml(validation);
  return {
    type: / type="(\w+)"/.exec(xml)?.[1],
    // Between is Excel's default operator, so it isn't written.
    operator: / operator="(\w+)"/.exec(xml)?.[1] ?? 'between',
    formulas: [...xml.matchAll(/<formula\d>([^<]*)<\/formula\d>/g)].map(([, text]) => text),
  };
}

describe('Values that are not between two others', () => {
  test.each([
    ['whole', (validation) => validation.allowWholeNumberNotBetween(-5, 10), ['-5', '10']],
    ['decimal', (validation) => validation.allowDecimalNumberNotBetween(0.5, 1.5), ['0.5', '1.5']],
    ['textLength', (validation) => validation.allowTextLengthNotBetween(3, 9), ['3', '9']],
  ])('writes the rule for the type %s', (type, allow, formulas) => {
    expect(validationRule(allow(new DataValidation()))).toEqual({
      type,
      operator: 'notBetween',
      formulas,
    });
  });

  test.each([1.5, Number.NaN, 2 ** 31, -(2 ** 31) - 1])('rejects the whole number %d', (value) => {
    const validation = new DataValidation();
    expect(() => validation.allowWholeNumberNotBetween(value, 1)).toThrow(
      invalidArg('The minimum must be a whole number from -2147483648 to 2147483647'),
    );
    expect(() => validation.allowWholeNumberNotBetween(1, value)).toThrow(
      invalidArg('The maximum must be a whole number'),
    );
  });

  test.each([Number.NaN, Number.NEGATIVE_INFINITY])('rejects the decimal number %d', (value) => {
    const validation = new DataValidation();
    expect(() => validation.allowDecimalNumberNotBetween(value, 1)).toThrow(
      invalidArg('The minimum must be a finite number'),
    );
    expect(() => validation.allowDecimalNumberNotBetween(1, value)).toThrow(
      invalidArg('The maximum must be a finite number'),
    );
  });

  test('rejects a text length that is not a length', () => {
    expect(() => new DataValidation().allowTextLengthNotBetween(-1, 5)).toThrow(
      invalidArg('Minimum text length must be a whole number from 0 to 4294967295'),
    );
  });
});

describe('Dates', () => {
  // 2026-01-25 is day 46047 in Excel.
  test.each([
    ['a Date, read as UTC', new Date('2026-01-25T12:00:00Z'), '46047.5'],
    ['a Unix timestamp', Date.UTC(2026, 0, 25) / 1000, '46047'],
    ['an ISO date', '2026-01-25', '46047'],
    ['an ISO date and time', '2026-01-25T12:00', '46047.5'],
    ['a date and time with a space', '2026-01-25 18:00:00', '46047.75'],
    ['an ISO date and time in UTC', '2026-01-25T06:00:00.000Z', '46047.25'],
    ['parts', { year: 2026, month: 1, day: 25 }, '46047'],
    ['parts with an hour', { year: 2026, month: 1, day: 25, hour: 6 }, '46047.25'],
  ])('allowDate takes %s', (_form, date, serial) => {
    expect(validationRule(new DataValidation().allowDate('equal', date))).toEqual({
      type: 'date',
      operator: 'equal',
      formulas: [serial],
    });
  });

  test.each(ONE_VALUE_RULES)('allowDate writes the rule %s', (rule) => {
    const { operator } = validationRule(new DataValidation().allowDate(rule, '2026-01-25'));
    expect(operator).toBe(rule);
  });

  test('allowDateBetween and allowDateNotBetween write two dates', () => {
    const last = { year: 2026, month: 2, day: 28 };
    const formulas = ['46047', '46081'];
    expect(validationRule(new DataValidation().allowDateBetween('2026-01-25', last))).toEqual({
      type: 'date',
      operator: 'between',
      formulas,
    });
    expect(validationRule(new DataValidation().allowDateNotBetween('2026-01-25', last))).toEqual({
      type: 'date',
      operator: 'notBetween',
      formulas,
    });
  });

  test.each([
    ['2026-02-30', 'Invalid validation date'],
    ['2026-13-01', 'The month of a validation date must be a whole number from 1 to 12'],
    ['1899-12-31', 'The year of a validation date must be a whole number from 1900 to 9999'],
    ['25.01.2026', "Use 'YYYY-MM-DD'"],
    ['2026-01-25T12', "Use 'YYYY-MM-DD'"],
    ['2026-01-25T12:xx', "Use 'YYYY-MM-DD'"],
    ['2026-01-25T12:00+02:00', "Use 'YYYY-MM-DD'"],
    ['2026-01-25T24:00', 'The hour of a validation date must be a whole number from 0 to 23'],
    ['', "Use 'YYYY-MM-DD'"],
    [{ year: 2026, month: 1, day: 1.5 }, 'The day of a validation date must be a whole number'],
    [{ year: 2026, month: 1, day: 1, sec: 60 }, 'The second of a validation date'],
    [new Date(Number.NaN), 'Invalid Date'],
    [new Date('1800-01-01'), 'Invalid validation date'],
    [Number.NaN, 'Invalid validation date'],
    [Number.POSITIVE_INFINITY, 'Invalid validation date'],
    [true, 'Unsupported validation date'],
    [null, 'Unsupported validation date'],
    [[2026, 1, 1], 'Unsupported validation date'],
  ])('rejects the date %j', (date, message) => {
    const validation = new DataValidation();
    expect(() => validation.allowDate('equal', date)).toThrow(invalidArg(message));
    expect(() => validation.allowDateBetween('2026-01-01', date)).toThrow(
      expect.objectContaining({ code: 'InvalidArg' }),
    );
  });

  test('rejects parts without a month', () => {
    expect(() => new DataValidation().allowDate('equal', { year: 2026 })).toThrow('month');
  });
});

describe('Times', () => {
  test.each([
    ['00:00', '0'],
    ['06:00', '0.25'],
    ['6:00', '0.25'],
    ['18:00:00', '0.75'],
    ['00:00:43.200', '0.0005'],
    [{ hour: 6 }, '0.25'],
    [{ hour: 7, min: 12 }, '0.3'],
    [{ hour: 0, min: 0, sec: 43.2 }, '0.0005'],
  ])('allowTime takes %j', (time, serial) => {
    expect(validationRule(new DataValidation().allowTime('lessThan', time))).toEqual({
      type: 'time',
      operator: 'lessThan',
      formulas: [serial],
    });
  });

  test.each(ONE_VALUE_RULES)('allowTime writes the rule %s', (rule) => {
    const { operator } = validationRule(new DataValidation().allowTime(rule, '12:00'));
    expect(operator).toBe(rule);
  });

  test('allowTimeBetween and allowTimeNotBetween write two times', () => {
    const formulas = ['0.25', '0.75'];
    expect(validationRule(new DataValidation().allowTimeBetween('06:00', { hour: 18 }))).toEqual({
      type: 'time',
      operator: 'between',
      formulas,
    });
    expect(validationRule(new DataValidation().allowTimeNotBetween('06:00', { hour: 18 }))).toEqual(
      { type: 'time', operator: 'notBetween', formulas },
    );
  });

  test.each([
    ['24:00', 'The hour of a validation time must be a whole number from 0 to 23'],
    ['12:60', 'The minute of a validation time must be a whole number from 0 to 59'],
    ['12:00:60', 'The second of a validation time must be from 0 to 59.999'],
    ['12', "Use 'HH:MM'"],
    ['12:00 PM', "Use 'HH:MM'"],
    ['-1:00', "Use 'HH:MM'"],
    ['', "Use 'HH:MM'"],
    [{ hour: 1.5 }, 'The hour of a validation time must be a whole number'],
    [{ hour: 1, sec: -1 }, 'The second of a validation time'],
    [{ hour: 1, sec: Number.NaN }, 'The second of a validation time'],
    [0.5, 'Unsupported validation time'],
    [new Date(0), 'Unsupported validation time'],
    [null, 'Unsupported validation time'],
  ])('rejects the time %j', (time, message) => {
    expect(() => new DataValidation().allowTime('equal', time)).toThrow(invalidArg(message));
    expect(() => new DataValidation().allowTimeNotBetween(time, '23:00')).toThrow(
      invalidArg(message),
    );
  });
});

describe('Rules with formulas', () => {
  const formula = new Formula('=$B$1');
  const types = [
    [
      'whole',
      (validation, rule) => validation.allowWholeNumberFormula(rule, formula),
      (validation, min, max) => validation.allowWholeNumberFormulaBetween(min, max),
      (validation, min, max) => validation.allowWholeNumberFormulaNotBetween(min, max),
    ],
    [
      'decimal',
      (validation, rule) => validation.allowDecimalNumberFormula(rule, formula),
      (validation, min, max) => validation.allowDecimalNumberFormulaBetween(min, max),
      (validation, min, max) => validation.allowDecimalNumberFormulaNotBetween(min, max),
    ],
    [
      'date',
      (validation, rule) => validation.allowDateFormula(rule, formula),
      (validation, min, max) => validation.allowDateFormulaBetween(min, max),
      (validation, min, max) => validation.allowDateFormulaNotBetween(min, max),
    ],
    [
      'time',
      (validation, rule) => validation.allowTimeFormula(rule, formula),
      (validation, min, max) => validation.allowTimeFormulaBetween(min, max),
      (validation, min, max) => validation.allowTimeFormulaNotBetween(min, max),
    ],
    [
      'textLength',
      (validation, rule) => validation.allowTextLengthFormula(rule, formula),
      (validation, min, max) => validation.allowTextLengthFormulaBetween(min, max),
      (validation, min, max) => validation.allowTextLengthFormulaNotBetween(min, max),
    ],
  ];

  test.each(types)('writes every rule for the type %s', (type, one, between, notBetween) => {
    for (const rule of ONE_VALUE_RULES) {
      expect(validationRule(one(new DataValidation(), rule))).toEqual({
        type,
        operator: rule,
        formulas: ['$B$1'],
      });
    }
    const formulas = ['$B$1', 'MAX(C1:C9)'];
    expect(validationRule(between(new DataValidation(), formula, '=MAX(C1:C9)'))).toEqual({
      type,
      operator: 'between',
      formulas,
    });
    expect(validationRule(notBetween(new DataValidation(), '=$B$1', 'MAX(C1:C9)'))).toEqual({
      type,
      operator: 'notBetween',
      formulas,
    });
  });

  test.each(types)('rejects invalid rules for the type %s', (_type, one, between, notBetween) => {
    const validation = new DataValidation();
    for (const rule of ['between', 'notBetween', 'like']) {
      expect(() => one(validation, rule)).toThrow(invalidArg(`Invalid validation rule: ${rule}`));
    }
    const message = invalidArg('The formula of a data validation must not be empty');
    expect(() => between(validation, '=A1', '')).toThrow(message);
    expect(() => notBetween(validation, '=', '=A1')).toThrow(message);
  });

  test.each(['', '=', '{=}'])('rejects the empty formula %j', (empty) => {
    const message = invalidArg('must not be empty');
    const validation = new DataValidation();
    expect(() => validation.allowWholeNumberFormula('equal', empty)).toThrow(message);
    expect(() => validation.allowDecimalNumberFormula('equal', empty)).toThrow(message);
    expect(() => validation.allowDateFormula('equal', empty)).toThrow(message);
    expect(() => validation.allowTimeFormula('equal', empty)).toThrow(message);
  });

  test('lists and custom rules also take a Formula', () => {
    const list = new DataValidation().allowListFormula(new Formula('=$E$4:$G$4'));
    expect(validationRule(list).formulas).toEqual(['$E$4:$G$4']);
    const custom = new DataValidation().allowCustom(new Formula('=ISTEXT(A1)'));
    expect(validationRule(custom).formulas).toEqual(['ISTEXT(A1)']);
  });
});

const list = () => new DataValidation().allowListStrings(['a', 'b']);

describe('DataValidation.setMultiRange', () => {
  test.each(['B3:D6 I3:K6 B9', '$B$3:$D$6,$I$3:$K$6,$B$9'])(
    '%s replaces the range of the worksheet',
    (range) => {
      expect(validationXml(list().setMultiRange(range))).toContain('sqref="B3:D6 I3:K6 B9"');
    },
  );

  test.each(['', 'B3:', 'Sheet1!A1', 'XFE1', 'A0'])('rejects the range %j', (range) => {
    expect(() => list().setMultiRange(range)).toThrow(
      expect.objectContaining({ code: 'InvalidArg' }),
    );
  });
});
