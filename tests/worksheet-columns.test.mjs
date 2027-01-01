/**
 * Tests for writing columns, and for values that Excel has no number for
 */

import { describe, expect, test } from 'vitest';
import { Format, Formula, Workbook } from '../wrapper.ts';
import { readCellStyle, readXlsxPart } from './test-helpers.mjs';

const modes = [
  ['standard', (workbook) => workbook.addWorksheet('Data')],
  ['constant memory', (workbook) => workbook.addWorksheetWithConstantMemory('Data')],
  ['low memory', (workbook) => workbook.addWorksheetWithLowMemory('Data')],
];
const memoryModes = modes.slice(1);

/** Saves a workbook whose only worksheet, added with `add`, was set up by `write`. */
function save(add, write) {
  const workbook = new Workbook();
  write(add(workbook));
  return workbook.saveToBuffer();
}

/** The worksheet XML of such a workbook. */
const sheetXml = (add, write) => readXlsxPart(save(add, write), 'xl/worksheets/sheet1.xml');

/** The values of the first worksheet by cell; a blank cell has the value `null`. */
function readCells(xlsx) {
  const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
  const sharedStrings = xlsx.includes('xl/sharedStrings.xml')
    ? [...readXlsxPart(xlsx, 'xl/sharedStrings.xml').matchAll(/<si><t>([^<]*)<\/t><\/si>/g)]
    : [];
  const value = (type, content) => {
    const text = /<(?:v|t)>([^<]*)<\/(?:v|t)>/.exec(content ?? '')?.[1];
    switch (type) {
      case 's':
        return sharedStrings[Number(text)][1];
      case 'b':
        return text === '1';
      case 'inlineStr':
        return text;
      default:
        return text === undefined ? null : Number(text);
    }
  };
  return Object.fromEntries(
    [...sheet.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/g)].map(
      ([, cell, attributes, content]) => [cell, value(/ t="(\w+)"/.exec(attributes)?.[1], content)],
    ),
  );
}

describe('writeColumn', () => {
  test.each(modes)('writes each kind of value below the other in %s mode', (_mode, add) => {
    const xlsx = save(add, (worksheet) =>
      // oxlint-disable-next-line no-sparse-arrays -- a hole is an empty value
      worksheet.writeColumn(1, 2, ['text', 1.5, true, null, undefined, , new Date('2024-01-15')]),
    );

    expect(readCells(xlsx)).toEqual({ C2: 'text', C3: 1.5, C4: true, C8: 45306 });
    expect(readCellStyle(xlsx, 'C8').xf).toContain('numFmtId="14"');
  });

  test.each(modes)('formats every cell, empty ones too, in %s mode', (_mode, add) => {
    const xlsx = save(add, (worksheet) =>
      worksheet.writeColumn(0, 0, ['a', null, new Date('2024-01-15')], new Format().setBold()),
    );

    expect(readCells(xlsx)).toEqual({ A1: 'a', A2: null, A3: 45306 });
    for (const cell of ['A1', 'A2', 'A3']) {
      expect(readCellStyle(xlsx, cell).font).toContain('<b/>');
    }
    expect(readCellStyle(xlsx, 'A3').xf).toContain('numFmtId="14"');
  });

  test('writes nothing for an empty array', () => {
    expect(readCells(save(modes[0][1], (worksheet) => worksheet.writeColumn(0, 0, [])))).toEqual(
      {},
    );
  });

  // Rows are written to disk in order, and one that is there can't be changed.
  test.each(memoryModes)(
    'a second column keeps only its unwritten rows in %s mode',
    (_mode, add) => {
      const xlsx = save(add, (worksheet) =>
        worksheet.writeColumn(0, 0, ['a', 'b']).writeColumn(0, 1, ['c', 'd', 'e']),
      );

      expect(readCells(xlsx)).toEqual({ A1: 'a', A2: 'b', B2: 'd', B3: 'e' });
    },
  );

  test.each([
    ['not an array', 'abc', 'Expected an array'],
    ['an object value', ['a', {}], 'Invalid value at row 3, col 1: Unsupported cell value type'],
    ['an invalid Date', [new Date(Number.NaN)], 'Invalid value at row 2, col 1'],
  ])('%s is InvalidArg', (_case, values, message) => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.writeColumn(2, 1, values)).toThrow(
      expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) }),
    );
  });

  test.each([
    [1_048_575, "exceeds Excel's allowed limits"],
    [2 ** 32 - 1, 'The row must be a whole number from 0 to 1048575, got 4294967295'],
  ])('rejects a column past the last row from row %i', (row, message) => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.writeColumn(row, 0, [1, 2])).toThrow(message);
  });
});

describe('writeColumnMatrix', () => {
  test.each(modes)('writes columns of different lengths in %s mode', (_mode, add) => {
    const xlsx = save(add, (worksheet) =>
      worksheet.writeColumnMatrix(1, 1, [['a', 1.5, 'b'], [], [true], [null, 'c', undefined, 2.5]]),
    );

    expect(readCells(xlsx)).toEqual({ B2: 'a', D2: true, B3: 1.5, E3: 'c', B4: 'b', E5: 2.5 });
  });

  test.each(modes)('formats every cell in %s mode', (_mode, add) => {
    const xlsx = save(add, (worksheet) =>
      worksheet.writeColumnMatrix(0, 0, [['a', null], ['b']], new Format().setItalic()),
    );

    expect(readCells(xlsx)).toEqual({ A1: 'a', B1: 'b', A2: null });
    for (const cell of ['A1', 'B1', 'A2']) {
      expect(readCellStyle(xlsx, cell).font).toContain('<i/>');
    }
  });

  test('a column that is not an array is InvalidArg, before anything is written', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();

    expect(() => worksheet.writeColumnMatrix(0, 0, [['a'], 'b'])).toThrow(
      expect.objectContaining({
        code: 'InvalidArg',
        message: 'Invalid column at index 1: expected an array of cell values',
      }),
    );
    expect(readCells(workbook.saveToBuffer())).toEqual({});
  });

  test('names the cell of an invalid value', () => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.writeColumnMatrix(1, 1, [['a'], ['b', []]])).toThrow(
      'Invalid value at row 2, col 2: Unsupported cell value type: array',
    );
  });

  test('rejects columns past the last one', () => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.writeColumnMatrix(0, 16_383, [[1], [2]])).toThrow(
      "Failed to write at row 0, col 16384: Row or column exceeds Excel's allowed limits",
    );
  });
});

describe('NaN and infinite numbers', () => {
  const numbers = [Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY];
  const bold = new Format().setBold();
  const writers = [
    ['write', (ws) => numbers.forEach((number, row) => ws.write(row, 0, number))],
    [
      'write with a format',
      (ws) => numbers.forEach((number, row) => ws.write(row, 0, number, bold)),
    ],
    ['writeNumber', (ws) => numbers.forEach((number, row) => ws.writeNumber(row, 0, number))],
    [
      'writeWithFormat',
      (ws) => numbers.forEach((number, row) => ws.writeWithFormat(row, 0, number, bold)),
    ],
    ['writeRow', (ws) => numbers.forEach((number, row) => ws.writeRow(row, 0, [number]))],
    [
      'writeRows',
      (ws) =>
        ws.writeRows(
          0,
          0,
          numbers.map((number) => [number]),
          bold,
        ),
    ],
    ['writeColumn', (ws) => ws.writeColumn(0, 0, numbers, bold)],
    ['writeColumnMatrix', (ws) => ws.writeColumnMatrix(0, 0, [numbers])],
  ];

  describe.each(modes)('in %s mode', (_mode, add) => {
    test.each(writers)('%s writes the default strings', (_writer, write) => {
      expect(readCells(save(add, write))).toEqual({ A1: 'NAN', A2: 'INF', A3: '-INF' });
    });

    test.each(writers)('%s writes the strings that were set', (_writer, write) => {
      const xlsx = save(add, (worksheet) => {
        worksheet.setNanValue('n/a').setInfinityValue('∞').setNegInfinityValue('-∞');
        write(worksheet);
      });
      expect(readCells(xlsx)).toEqual({ A1: 'n/a', A2: '∞', A3: '-∞' });
    });
  });

  test('the strings apply to numbers written afterwards', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeRow(0, 0, numbers)
      .setNanValue('n/a')
      .setInfinityValue('max')
      .setNegInfinityValue('min')
      .writeRow(1, 0, numbers);

    expect(readCells(workbook.saveToBuffer())).toEqual({
      A1: 'NAN',
      B1: 'INF',
      C1: '-INF',
      A2: 'n/a',
      B2: 'max',
      C2: 'min',
    });
  });

  test('an empty string leaves the cell empty, or blank with a format', () => {
    const xlsx = save(modes[0][1], (worksheet) =>
      worksheet
        .setNanValue('')
        .writeColumn(0, 0, [Number.NaN])
        .writeColumn(0, 1, [Number.NaN], bold),
    );
    expect(readCells(xlsx)).toEqual({ B1: null });
  });
});

describe('Formulas', () => {
  test.each(modes)('writeDynamicArrayFormula fills its range in %s mode', (_mode, add) => {
    const xlsx = save(add, (worksheet) =>
      worksheet
        .write(0, 0, 'a')
        .writeDynamicArrayFormula(0, 1, 1, 2, new Formula('=LEN(A1:A2)').setResult('9'))
        // The rest of the range is written ahead: its rows still take other cells.
        .write(1, 0, 'b')
        .writeDynamicArrayFormula(3, 0, 3, 0, '=SORT(A1:A2)', new Format().setBold()),
    );

    const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="B1" cm="1"><f t="array" ref="B1:C2">LEN(A1:A2)</f><v>9</v></c>');
    expect(sheet).toContain(
      '<c r="A4" s="1" cm="1"><f t="array" ref="A4">_xlfn._xlws.SORT(A1:A2)</f><v>0</v></c>',
    );
    expect(readCells(xlsx)).toEqual({ A1: 'a', B1: 9, C1: 0, A2: 'b', B2: 0, C2: 0, A4: 0 });
    expect(readCellStyle(xlsx, 'A4').font).toContain('<b/>');
    expect(readXlsxPart(xlsx, 'xl/metadata.xml')).toContain('XLDAPR');
  });

  test.each([
    ['a reversed range', [1, 0, 0, 0], 'must not be after the last ones'],
    ['a range past the last column', [0, 0, 0, 16_384], 'from 0 to 16383, got 16384'],
  ])('writeDynamicArrayFormula rejects %s', (_case, range, message) => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.writeDynamicArrayFormula(...range, '=A1')).toThrow(message);
  });

  test('setFormulaResult replaces the result of each kind of formula', () => {
    const sheet = sheetXml(modes[0][1], (worksheet) =>
      worksheet
        .writeFormula(0, 0, new Formula('=1+1').setResult('1'))
        .writeArrayFormula(1, 0, 2, 0, '=B1:B2')
        .writeDynamicFormula(3, 0, '=SORT(B1:B2)')
        .setFormulaResult(0, 0, '2')
        .setFormulaResult(1, 0, '3')
        .setFormulaResult(3, 0, 'text'),
    );

    expect(sheet).toContain('<c r="A1"><f>1+1</f><v>2</v></c>');
    expect(sheet).toContain('<c r="A2"><f t="array" ref="A2:A3">B1:B2</f><v>3</v></c>');
    expect(sheet).toMatch(/<c r="A4" t="str" cm="1"><f [^>]*>[^<]*<\/f><v>text<\/v><\/c>/);
  });

  test.each([
    ['an empty cell', () => {}],
    ['a number', (worksheet) => worksheet.write(2, 1, 5)],
    ['a formula that was replaced', (ws) => ws.writeFormula(2, 1, '=A1').write(2, 1, 5)],
    ['another formula in the row', (worksheet) => worksheet.writeFormula(2, 0, '=A1')],
    ['the rest of an array', (worksheet) => worksheet.writeArrayFormula(1, 1, 2, 1, '=A1:A2')],
  ])('setFormulaResult rejects %s', (_case, write) => {
    const worksheet = new Workbook().addWorksheet();
    write(worksheet);
    expect(() => worksheet.setFormulaResult(2, 1, '1')).toThrow(
      expect.objectContaining({
        code: 'InvalidArg',
        message: "The cell at row 2, col 1 doesn't contain a formula",
      }),
    );
  });

  test.each(memoryModes)('setFormulaResult throws and changes nothing in %s mode', (_mode, add) => {
    const sheet = sheetXml(add, (worksheet) => {
      worksheet.writeFormula(0, 0, '=1+1').writeFormula(1, 0, '=2+2');
      for (const row of [0, 1]) {
        expect(() => worksheet.setFormulaResult(row, 0, '7')).toThrow(
          "Formula results can't be set after writing the formula in constant or low memory mode",
        );
      }
    });

    expect(sheet).toContain('<c r="A1"><f>1+1</f><v>0</v></c>');
    expect(sheet).toContain('<c r="A2"><f>2+2</f><v>0</v></c>');
  });

  test('setFormulaResultDefault applies to formulas written afterwards without a result', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeFormula(0, 0, '=B1')
      .setFormulaResultDefault('')
      .writeFormula(1, 0, '=B2')
      .writeFormula(2, 0, new Formula('=B3').setResult('7'));

    const sheet = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="A1"><f>B1</f><v>0</v></c>');
    expect(sheet).toContain('<c r="A2" t="str"><f>B2</f><v></v></c>');
    expect(sheet).toContain('<c r="A3"><f>B3</f><v>7</v></c>');
  });

  test.each(memoryModes)('setFormulaResultDefault works in %s mode', (_mode, add) => {
    const sheet = sheetXml(add, (worksheet) =>
      worksheet.setFormulaResultDefault('5').writeFormula(0, 0, '=B1').writeFormula(1, 0, '=B2'),
    );

    expect(sheet).toContain('<c r="A1"><f>B1</f><v>5</v></c>');
    expect(sheet).toContain('<c r="A2"><f>B2</f><v>5</v></c>');
  });
});
