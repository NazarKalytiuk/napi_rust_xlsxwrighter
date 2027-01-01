/**
 * Tests for writing columns, and for values that Excel has no number for
 */

import { describe, expect, test } from 'vitest';
import { Format, Formula, Image, RichText, Table, TableColumn, Workbook } from '../wrapper.ts';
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
      case 'e':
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

test.each(modes)('writes every digit of large and small numbers in %s mode', (_mode, add) => {
  const numbers = [0.01, 0.001, 1.1e-7, 0.1 + 0.2, 1e15, 1e16, -1.5e300, 5e-324, Number.MAX_VALUE];
  const xlsx = save(add, (worksheet) => worksheet.writeColumn(0, 0, numbers));
  expect(Object.values(readCells(xlsx))).toEqual(numbers);
  const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
  expect(sheet).toContain('<c r="A2"><v>1E-3</v></c>');
  expect(sheet).toContain('<c r="A6"><v>1E+16</v></c>');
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
    test.each(writers)('%s writes errors by default', (_writer, write) => {
      const xlsx = save(add, write);
      expect(readCells(xlsx)).toEqual({ A1: '#NUM!', A2: '#DIV/0!', A3: '#DIV/0!' });
      const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
      expect(sheet.match(/ t="e"><v>#/g)).toHaveLength(3);
      expect(xlsx.includes('xl/sharedStrings.xml')).toBe(false);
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
      A1: '#NUM!',
      B1: '#DIV/0!',
      C1: '#DIV/0!',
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

/** A table with a total row, whose columns are set up by `columns`. */
const tableWithTotals = (columns) =>
  new Table().setColumns(columns.map((set) => set(new TableColumn()))).setTotalRow(true);

/**
 * Sets the result of each formula in A1:D5 to the name of its cell. Returns the
 * cells that took it, with the result.
 */
function setFormulaResults(worksheet) {
  const accepted = [];
  for (let row = 0; row < 5; row++) {
    for (const [col, letter] of ['A', 'B', 'C', 'D'].entries()) {
      const cell = `${letter}${row + 1}`;
      try {
        worksheet.setFormulaResult(row, col, cell);
        accepted.push([cell, cell]);
      } catch (error) {
        if (!error.message.includes("doesn't contain a formula")) throw error;
      }
    }
  }
  return accepted;
}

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

  describe('setFormulaResult takes the cells that have a formula in the file', () => {
    const bold = new Format().setBold();
    const date = [2026, 1, 2];
    const writers = {
      'write a number': (ws) => ws.write(2, 1, 5),
      'write a text': (ws) => ws.write(2, 1, 'text'),
      'write an empty text': (ws) => ws.write(2, 1, ''),
      'write an empty text with a format': (ws) => ws.write(2, 1, '', bold),
      'write null': (ws) => ws.write(2, 1, null),
      'write null with a format': (ws) => ws.write(2, 1, null, bold),
      'write NaN': (ws) => ws.write(2, 1, Number.NaN),
      'write NaN as an empty text': (ws) => ws.setNanValue('').write(2, 1, Number.NaN),
      'write Infinity as an empty text with a format': (ws) =>
        ws.setInfinityValue('').write(2, 1, Number.POSITIVE_INFINITY, bold),
      'write a date': (ws) => ws.write(2, 1, new Date(0)),
      writeWithFormat: (ws) => ws.writeWithFormat(2, 1, 5, bold),
      writeRow: (ws) => ws.writeRow(2, 0, [1, 2]),
      'writeRow without a value': (ws) => ws.writeRow(2, 0, [1, null]),
      writeRows: (ws) =>
        ws.writeRows(1, 1, [
          [1, 2],
          ['', 3],
        ]),
      writeColumn: (ws) => ws.writeColumn(0, 1, [1, 2, true]),
      writeColumnMatrix: (ws) => ws.writeColumnMatrix(2, 0, [[1], [2]]),
      writeString: (ws) => ws.writeString(2, 1, 'text'),
      'writeString without a text': (ws) => ws.writeString(2, 1, ''),
      writeNumber: (ws) => ws.writeNumber(2, 1, 5),
      'writeNumber with NaN': (ws) => ws.writeNumber(2, 1, Number.NaN),
      'writeNumber with NaN as an empty text': (ws) =>
        ws.setNanValue('').writeNumber(2, 1, Number.NaN),
      writeBoolean: (ws) => ws.writeBoolean(2, 1, true),
      writeBlank: (ws) => ws.writeBlank(2, 1, bold),
      writeDatetimeFromTimestamp: (ws) => ws.writeDatetimeFromTimestamp(2, 1, 0),
      writeDatetimeFromYmd: (ws) => ws.writeDatetimeFromYmd(2, 1, ...date),
      writeDatetimeFromYmdHms: (ws) => ws.writeDatetimeFromYmdHms(2, 1, ...date, 3, 4, 5),
      writeDatetimeFromString: (ws) => ws.writeDatetimeFromString(2, 1, '2026-01-02'),
      writeRichString: (ws) =>
        ws.writeRichString(2, 1, new RichText().addSegment('a').addSegment('b', bold)),
      'writeRichString without a text': (ws) => ws.writeRichString(2, 1, new RichText()),
      'writeRichStringWithFormat without a text': (ws) =>
        ws.writeRichStringWithFormat(2, 1, new RichText(), bold),
      writeUrl: (ws) => ws.writeUrl(2, 1, 'https://example.com'),
      writeUrlWithText: (ws) => ws.writeUrlWithText(2, 1, 'https://example.com', 'text'),
      insertCheckbox: (ws) => ws.insertCheckbox(2, 1, true),
      embedImage: (ws) => ws.embedImage(2, 1, new Image('tests/test-image.png')),
      mergeRange: (ws) => ws.mergeRange(1, 0, 3, 2, 'text'),
      'mergeRange beginning with the cell': (ws) => ws.mergeRange(2, 1, 3, 2, 'text'),
      writeFormula: (ws) => ws.writeFormula(2, 1, '=B9'),
      writeDynamicFormula: (ws) => ws.writeDynamicFormula(2, 1, '=SORT(A1:A2)'),
      writeArrayFormula: (ws) => ws.writeArrayFormula(1, 0, 3, 2, '=A7:C9'),
      'writeArrayFormula beginning with the cell': (ws) =>
        ws.writeArrayFormula(2, 1, 3, 2, '=A7:B8'),
      writeDynamicArrayFormula: (ws) => ws.writeDynamicArrayFormula(1, 0, 3, 2, '=A7:C9'),
      clearCell: (ws) => ws.clearCell(2, 1),
      clearCellFormat: (ws) => ws.clearCellFormat(2, 1),
      setCellFormat: (ws) => ws.setCellFormat(2, 1, bold),
      setRangeFormat: (ws) => ws.setRangeFormat(0, 0, 4, 4, bold),
      insertImage: (ws) => ws.insertImage(2, 1, new Image('tests/test-image.png')),
      'addTable with its header in the row': (ws) => ws.addTable(2, 0, 4, 2, new Table()),
      'addTable with data in the row': (ws) => ws.addTable(1, 0, 4, 2, new Table()),
      'addTable without a header': (ws) => ws.addTable(2, 0, 4, 2, new Table().setHeaderRow(false)),
      'addTable with column formulas': (ws) =>
        ws.addTable(
          1,
          0,
          4,
          2,
          tableWithTotals([
            (column) => column,
            (column) => column.setFormula('=1+1'),
            (column) => column,
          ]),
        ),
      'addTable with a total': (ws) =>
        ws.addTable(
          0,
          0,
          2,
          2,
          tableWithTotals([
            (column) => column.setFormula('=1+1'),
            (column) => column.setTotalFunction('sum'),
            (column) => column.setFormula('=2+2').setTotalLabel('Total'),
          ]),
        ),
      'addTable with a total label': (ws) =>
        ws.addTable(
          0,
          0,
          2,
          1,
          tableWithTotals([
            (column) => column,
            (column) => column.setTotalLabel('Total').setTotalFunction('sum'),
          ]),
        ),
      'addTable with an empty total label': (ws) =>
        ws.addTable(
          0,
          0,
          2,
          1,
          tableWithTotals([(column) => column, (column) => column.setTotalLabel('')]),
        ),
      'addTable without a total function': (ws) =>
        ws.addTable(
          0,
          0,
          2,
          1,
          tableWithTotals([
            (column) => column.setTotalLabel('Total'),
            (column) => column.setTotalFunction('none'),
          ]),
        ),
    };

    describe.each([
      ['empty cells', (worksheet) => worksheet],
      [
        'formulas',
        (worksheet) => {
          for (let row = 0; row < 5; row++) {
            for (let col = 0; col < 4; col++) worksheet.writeFormula(row, col, '=Z1');
          }
          return worksheet;
        },
      ],
    ])('after %s', (_case, prepare) => {
      test.each(Object.entries(writers))('%s', (_writer, write) => {
        const workbook = new Workbook();
        const worksheet = prepare(workbook.addWorksheet());
        write(worksheet);

        const accepted = setFormulaResults(worksheet);
        const sheet = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
        const formulas = sheet.matchAll(/<c r="(\w+)"[^>]*><f[ >][^<]*<\/f><v>([^<]*)<\/v>/g);
        expect(accepted).toEqual([...formulas].map(([, cell, result]) => [cell, result]));
      });
    });
  });

  test.each(['NaN', 'inf', '-Infinity'])('writes the result %s as a text', (result) => {
    for (const [, add] of modes) {
      const sheet = sheetXml(add, (worksheet) =>
        worksheet.writeFormula(0, 0, new Formula('=B1').setResult(result)),
      );
      expect(sheet).toContain(`<c r="A1" t="str"><f>B1</f><v>${result}</v></c>`);
    }
  });

  test.each(['#NUM!', '#DIV/0!'])('writes the result %s as an error', (result) => {
    for (const [, add] of modes) {
      const sheet = sheetXml(add, (worksheet) =>
        worksheet.writeFormula(0, 0, new Formula('=B1').setResult(result)),
      );
      expect(sheet).toContain(`<c r="A1" t="e"><f>B1</f><v>${result}</v></c>`);
    }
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
