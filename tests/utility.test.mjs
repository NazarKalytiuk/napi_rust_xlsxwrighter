/**
 * Tests for the functions for cell references, names and widths
 */

import { describe, expect, test } from 'vitest';
import {
  Workbook,
  cellAutofitWidth,
  cellRange,
  cellRangeAbsolute,
  checkName,
  checkSheetName,
  columnNameToNumber,
  columnNumberToName,
  quoteSheetName,
  rowColToCell,
  rowColToCellAbsolute,
  worksheetRange,
  worksheetRangeAbsolute,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const LAST_ROW = 1_048_575;
const LAST_COL = 16_383;

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

describe('Cell references', () => {
  test.each([
    [0, 0, 'A1', '$A$1'],
    [9, 25, 'Z10', '$Z$10'],
    [0, 26, 'AA1', '$AA$1'],
    [LAST_ROW, LAST_COL, 'XFD1048576', '$XFD$1048576'],
  ])('row %i, column %i is %s', (row, col, cell, absolute) => {
    expect(rowColToCell(row, col)).toBe(cell);
    expect(rowColToCellAbsolute(row, col)).toBe(absolute);
  });

  test.each([
    [[0, 0, 9, 1], 'A1:B10', '$A$1:$B$10'],
    [[2, 2, 2, 2], 'C3', '$C$3'],
    [[0, 0, LAST_ROW, LAST_COL], 'A1:XFD1048576', '$A$1:$XFD$1048576'],
  ])('the range %j is %s', (range, cells, absolute) => {
    expect(cellRange(...range)).toBe(cells);
    expect(cellRangeAbsolute(...range)).toBe(absolute);
    expect(worksheetRange('Sheet1', ...range)).toBe(`Sheet1!${cells}`);
    expect(worksheetRangeAbsolute('Sheet1', ...range)).toBe(`Sheet1!${absolute}`);
  });

  test.each(['Sales 2026', "'Sales 2026'"])('a range quotes the worksheet name %s', (name) => {
    expect(worksheetRange(name, 0, 0, 1, 1)).toBe("'Sales 2026'!A1:B2");
    expect(worksheetRangeAbsolute(name, 0, 0, 0, 0)).toBe("'Sales 2026'!$A$1");
  });

  test('a defined name takes an absolute worksheet range', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Sales 2026');
    workbook.defineName('Sales', `=${worksheetRangeAbsolute('Sales 2026', 1, 1, 6, 1)}`);
    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/workbook.xml')).toContain(
      '<definedName name="Sales">\'Sales 2026\'!$B$2:$B$7</definedName>',
    );
  });

  test.each([-1, 0.5, LAST_ROW + 1, 2 ** 32, Number.NaN, Number.POSITIVE_INFINITY])(
    'the row %d is rejected',
    (row) => {
      const message = invalidArg(
        `row must be a whole number from 0 to ${LAST_ROW}, got ${row}`.replace('Infinity', 'inf'),
      );
      expect(() => rowColToCell(row, 0)).toThrow(message);
      expect(() => rowColToCellAbsolute(row, 0)).toThrow(message);
      expect(() => cellRange(row, 0, LAST_ROW, 0)).toThrow(message);
      expect(() => cellRangeAbsolute(0, 0, row, 0)).toThrow(message);
      expect(() => worksheetRange('Sheet1', row, 0, LAST_ROW, 0)).toThrow(message);
      expect(() => worksheetRangeAbsolute('Sheet1', 0, 0, row, 0)).toThrow(message);
    },
  );

  test.each([-1, 0.5, LAST_COL + 1, 65_536, Number.NaN])('the column %d is rejected', (col) => {
    const message = invalidArg(`column must be a whole number from 0 to ${LAST_COL}, got ${col}`);
    expect(() => rowColToCell(0, col)).toThrow(message);
    expect(() => rowColToCellAbsolute(0, col)).toThrow(message);
    expect(() => cellRange(0, 0, 0, col)).toThrow(message);
    expect(() => cellRangeAbsolute(0, col, 0, LAST_COL)).toThrow(message);
    expect(() => columnNumberToName(col)).toThrow(message);
  });

  test.each([
    [5, 0, 4, 0],
    [0, 5, 0, 4],
  ])('the range %i, %i, %i, %i in the wrong order is rejected', (...range) => {
    const message = invalidArg('must not be after the last ones');
    expect(() => cellRange(...range)).toThrow(message);
    expect(() => cellRangeAbsolute(...range)).toThrow(message);
    expect(() => worksheetRange('Sheet1', ...range)).toThrow(message);
    expect(() => worksheetRangeAbsolute('Sheet1', ...range)).toThrow(message);
  });
});

describe('Column names', () => {
  test.each([
    [0, 'A'],
    [25, 'Z'],
    [26, 'AA'],
    [701, 'ZZ'],
    [702, 'AAA'],
    [LAST_COL, 'XFD'],
  ])('column %i is %s', (number, name) => {
    expect(columnNumberToName(number)).toBe(name);
    expect(columnNameToNumber(name)).toBe(number);
    expect(columnNameToNumber(name.toLowerCase())).toBe(number);
  });

  test.each(['', ' A', 'A1', '$A', 'XFE', 'ZZZ', 'AAAA', 'É', 'Я'])(
    'the column name %j is rejected',
    (name) => {
      expect(() => columnNameToNumber(name)).toThrow(
        invalidArg(`Invalid column name: ${name}. Use a name from A to XFD`),
      );
    },
  );
});

describe('Worksheet names', () => {
  test.each([
    ['Sheet1', 'Sheet1'],
    ['Звіт', 'Звіт'],
    ['Sales 2026', "'Sales 2026'"],
    ["Bob's data", "'Bob''s data'"],
    ['2026', "'2026'"],
    ['A1', "'A1'"],
    ['R1C1', "'R1C1'"],
    ['true', "'true'"],
    ["'Sales 2026'", "'Sales 2026'"],
    ["'Bob''s data'", "'Bob''s data'"],
  ])('quoteSheetName(%j) is %s', (name, quoted) => {
    expect(quoteSheetName(name)).toBe(quoted);
  });

  const invalidNames = [
    ['', 'blank'],
    ['x'.repeat(32), '31'],
    ['a/b', 'cannot contain invalid characters'],
    ['a\0b', 'cannot contain invalid characters'],
    ["'a", 'cannot start or end with an apostrophe'],
    ["a'", 'cannot start or end with an apostrophe'],
  ];

  test.each(invalidNames)('the worksheet name %j is rejected', (name, reason) => {
    const message = invalidArg(reason);
    expect(() => checkSheetName(name)).toThrow(message);
    expect(() => quoteSheetName(name)).toThrow(message);
    expect(() => worksheetRange(name, 0, 0, 0, 0)).toThrow(message);
    expect(() => worksheetRangeAbsolute(name, 0, 0, 0, 0)).toThrow(message);
    expect(() => new Workbook().addWorksheet(name)).toThrow(reason);
  });

  test.each(["''", "'", "'a'b'", "'a/b'"])('the quoted name %j is rejected', (name) => {
    expect(() => quoteSheetName(name)).toThrow(invalidArg('Worksheet name'));
  });

  test.each(['Sheet1', 'Sales 2026', "Bob's data", 'x'.repeat(31), '😀'.repeat(15)])(
    'checkSheetName accepts %j',
    (name) => {
      expect(checkSheetName(name)).toBeUndefined();
      expect(new Workbook().addWorksheet(name).name()).toBe(name);
    },
  );
});

describe('Defined names', () => {
  test.each(['Sales', '_total', 'Exchange_Rate', 'Звіт.2026', 'x'.repeat(255)])(
    'checkName accepts %j',
    (name) => {
      expect(checkName(name)).toBeUndefined();
      expect(() => new Workbook().defineName(name, '=1')).not.toThrow();
    },
  );

  test.each([
    ['', 'cannot be blank'],
    ['x'.repeat(256), 'exceeds Excel limit of 255 characters'],
    ['Exchange Rate', "a character that isn't allowed"],
    ['1st', "starts with a character that isn't allowed"],
    ['Q1', 'cannot be an Excel cell reference'],
    ['R1C1', 'cannot be an Excel cell reference'],
    ['TRUE', 'logical constants'],
    ['_xlnm.Print_Area', 'internally reserved names'],
  ])('checkName rejects %j', (name, reason) => {
    expect(() => checkName(name)).toThrow(invalidArg(reason));
  });
});

/** The column widths of a worksheet with a text in A1. */
const columnXml = (write) => {
  const workbook = new Workbook();
  write(workbook.addWorksheet().write(0, 0, 'Buenos Aires'));
  return /<cols>.*<\/cols>/.exec(
    readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml'),
  )[0];
};

describe('cellAutofitWidth', () => {
  test.each([
    ['', 7],
    ['i', 11],
    ['Addis Ababa', 84],
    ['x'.repeat(1000), 1797],
  ])('the width of %j is %i pixels', (text, width) => {
    expect(cellAutofitWidth(text)).toBe(width);
  });

  test('gives a column the width that autofit gives it', () => {
    expect(
      columnXml((worksheet) =>
        worksheet.setColumnAutofitWidth(0, cellAutofitWidth('Buenos Aires')),
      ),
    ).toBe(columnXml((worksheet) => worksheet.autofit()));
  });
});
