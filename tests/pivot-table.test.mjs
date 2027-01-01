/**
 * Tests for pivot tables.
 */

import AdmZip from 'adm-zip';
import { describe, expect, test } from 'vitest';
import {
  Formula,
  Image,
  PivotTable,
  PivotTableValueField,
  Table,
  Workbook,
  worksheetRange,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const headers = ['Region', 'Item', 'Volume', 'Month'];
const rows = [
  ['East', 'Apple', 9000, 'July'],
  ['West', 'Pear', 5000, 'July'],
  ['East', 'Pear', 7000, 'August'],
];

/** A workbook with the source data in the worksheet `Data`. */
function newWorkbook(names = headers) {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').writeRow(0, 0, names).writeRows(1, 0, rows);
  return workbook;
}

/** A pivot table of the source data without fields. */
function newPivotTable() {
  return new PivotTable().setDataSource('Data!A1:D4');
}

function volume() {
  return new PivotTableValueField('Volume');
}

/** Saves `pivotTable` on a worksheet of its own, next to its source with the headers `names`. */
function save(pivotTable, names = headers) {
  const workbook = newWorkbook(names);
  workbook.addWorksheet('Report').addPivotTable(2, 0, pivotTable);
  return workbook.saveToBuffer();
}

/** The XML of a pivot table. */
function pivotTableXml(pivotTable) {
  return readXlsxPart(save(pivotTable), 'xl/pivotTables/pivotTable1.xml');
}

/** An element of a pivot table with its children. */
function element(pivotTable, name) {
  const pattern = new RegExp(`<${name}\\b(?:[^>]*/>|.*?</${name}>)`);
  return pattern.exec(pivotTableXml(pivotTable))?.[0];
}

/** The source of the first pivot cache of a workbook. */
function sourceXml(workbook) {
  const cache = readXlsxPart(workbook.saveToBuffer(), 'xl/pivotCache/pivotCacheDefinition1.xml');
  return /<worksheetSource [^>]*>/.exec(cache)[0];
}

/** The relationships in a part, as their targets by id. */
function relationships(xlsx, part) {
  const xml = readXlsxPart(xlsx, part);
  return Object.fromEntries(
    [...xml.matchAll(/ Id="(\w+)" Type="[^"]*" Target="([^"]+)"/g)].map(([, id, target]) => [
      id,
      target,
    ]),
  );
}

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

/** Matches the error of a save that fails. */
function failure(message) {
  return expect.objectContaining({
    code: 'GenericFailure',
    message: expect.stringContaining(message),
  });
}

describe('Pivot table XML', () => {
  const allItems = '<items count="1"><item t="default"/></items>';

  test('has the fields in their areas', () => {
    const pivotTable = newPivotTable()
      .addRowField('Region')
      .addColumnField('Item')
      .addFilterField('Month')
      .addValueField(volume());
    const xml = pivotTableXml(pivotTable);
    expect(xml).toContain(' name="PivotTable1" cacheId="1" ');
    // The filter is in A3, and the body is below it and an empty row.
    expect(xml.slice(xml.indexOf('<location'))).toBe(
      '<location ref="A5" firstHeaderRow="1" firstDataRow="2" firstDataCol="1" rowPageCount="1" colPageCount="1"/>' +
        '<pivotFields count="4">' +
        `<pivotField axis="axisRow" showAll="0">${allItems}</pivotField>` +
        `<pivotField axis="axisCol" showAll="0">${allItems}</pivotField>` +
        '<pivotField dataField="1" showAll="0"/>' +
        `<pivotField axis="axisPage" showAll="0">${allItems}</pivotField>` +
        '</pivotFields>' +
        '<rowFields count="1"><field x="0"/></rowFields>' +
        '<rowItems count="1"><i t="grand"><x/></i></rowItems>' +
        '<colFields count="1"><field x="1"/></colFields>' +
        '<colItems count="1"><i t="grand"><x/></i></colItems>' +
        '<pageFields count="1"><pageField fld="3" hier="-1"/></pageFields>' +
        '<dataFields count="1"><dataField name="Sum of Volume" fld="2" baseField="0" baseItem="0"/></dataFields>' +
        '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
        '</pivotTableDefinition>',
    );
  });

  test('has no fields by default', () => {
    const xml = pivotTableXml(newPivotTable());
    expect(xml).toContain('<location ref="A3" ');
    expect(xml).not.toMatch(/axis=|dataField|rowFields|colFields|pageFields/);
  });

  test('makes Excel read the source data when it opens the file', () => {
    const cache = readXlsxPart(save(newPivotTable()), 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect(cache).toContain(' saveData="0" refreshOnLoad="1" ');
    expect(cache).toContain(' recordCount="3">');
    expect(cache).toContain(
      '<cacheSource type="worksheet"><worksheetSource ref="A1:D4" sheet="Data"/></cacheSource>',
    );
    expect([...cache.matchAll(/<cacheField name="([^"]*)"/g)].map(([, name]) => name)).toEqual(
      headers,
    );
  });

  test('keeps the order of fields, and a field can also have values', () => {
    const pivotTable = newPivotTable()
      .addRowField('Month')
      .addRowField('Region')
      .addValueField(new PivotTableValueField('Region').setFunction('count'));
    expect(element(pivotTable, 'rowFields')).toBe(
      '<rowFields count="2"><field x="3"/><field x="0"/></rowFields>',
    );
    expect(element(pivotTable, 'pivotField')).toContain('axis="axisRow" dataField="1"');
  });

  test.each([
    ['sum', 'Sum', null],
    ['count', 'Count', 'count'],
    ['average', 'Average', 'average'],
    ['max', 'Max', 'max'],
    ['min', 'Min', 'min'],
    ['product', 'Product', 'product'],
    ['countNumbers', 'Count', 'countNums'],
    ['stdDev', 'StdDev', 'stdDev'],
    ['stdDevP', 'StdDevp', 'stdDevp'],
    ['var', 'Var', 'var'],
    ['varP', 'Varp', 'varp'],
  ])('has the function %s', (func, label, subtotal) => {
    const valueField = new PivotTableValueField('Volume').setFunction(func);
    expect(element(newPivotTable().addValueField(valueField), 'dataField ')).toBe(
      `<dataField name="${label} of Volume" fld="2"${subtotal ? ` subtotal="${subtotal}"` : ''} baseField="0" baseItem="0"/>`,
    );
  });

  test('gives every value field a name of its own', () => {
    const pivotTable = newPivotTable()
      .addValueField(volume())
      .addValueField(volume())
      .addValueField(volume().setCustomName('count of volume'))
      .addValueField(volume().setFunction('count'))
      .addValueField(volume().setCustomName('Volume '));
    const fields = element(pivotTable, 'dataFields');
    expect([...fields.matchAll(/ name="([^"]*)"/g)].map(([, name]) => name)).toEqual([
      'Sum of Volume',
      'Sum of Volume2',
      'count of volume',
      'Count of Volume2',
      'Volume ',
    ]);
    // Several value fields are shown in columns, which the field -2 stands for.
    expect(element(pivotTable, 'colFields')).toBe(
      '<colFields count="1"><field x="-2"/></colFields>',
    );
  });

  test('has number formats, which cells share', () => {
    const workbook = newWorkbook();
    const pivotTable = newPivotTable()
      .addValueField(volume().setNumFormat('#,##0.0'))
      .addValueField(volume().setNumFormat('0 "pcs"'))
      .addValueField(volume());
    workbook.addWorksheet().addPivotTable(0, 0, pivotTable);
    const xlsx = workbook.saveToBuffer();
    expect(readXlsxPart(xlsx, 'xl/styles.xml')).toContain(
      '<numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.0"/><numFmt numFmtId="165" formatCode="0 &quot;pcs&quot;"/></numFmts>',
    );
    const xml = readXlsxPart(xlsx, 'xl/pivotTables/pivotTable1.xml');
    expect([...xml.matchAll(/baseItem="0"([^/]*)\/>/g)].map(([, format]) => format)).toEqual([
      ' numFmtId="164"',
      ' numFmtId="165"',
      '',
    ]);
  });

  test.each([
    ['compact', ' outline="1" outlineData="1" multiple', '<pivotField showAll="0"/>', 1],
    [
      'outline',
      ' compact="0" outline="1" outlineData="1" compactData="0" multiple',
      '<pivotField compact="0" showAll="0"/>',
      2,
    ],
    [
      'tabular',
      ' indent="0" compact="0" compactData="0" multiple',
      '<pivotField compact="0" outline="0" showAll="0"/>',
      2,
    ],
  ])('has the layout %s', (layout, attributes, field, labelColumns) => {
    const pivotTable = new PivotTable()
      .setDataSource('Data!A1:D4')
      .addRowField('Region')
      .addRowField('Item')
      .setLayout(layout);
    const xml = pivotTableXml(pivotTable);
    expect(xml).toContain(attributes);
    expect(xml).toContain(field);
    expect(xml).toContain(` firstDataCol="${labelColumns}"/>`);
  });

  test.each([
    'none',
    'light1',
    'light2',
    'light3',
    'light4',
    'light5',
    'light6',
    'light7',
    'light8',
    'light9',
    'light10',
    'light11',
    'light12',
    'light13',
    'light14',
    'light15',
    'light16',
    'light17',
    'light18',
    'light19',
    'light20',
    'light21',
    'light22',
    'light23',
    'light24',
    'light25',
    'light26',
    'light27',
    'light28',
    'medium1',
    'medium2',
    'medium3',
    'medium4',
    'medium5',
    'medium6',
    'medium7',
    'medium8',
    'medium9',
    'medium10',
    'medium11',
    'medium12',
    'medium13',
    'medium14',
    'medium15',
    'medium16',
    'medium17',
    'medium18',
    'medium19',
    'medium20',
    'medium21',
    'medium22',
    'medium23',
    'medium24',
    'medium25',
    'medium26',
    'medium27',
    'medium28',
    'dark1',
    'dark2',
    'dark3',
    'dark4',
    'dark5',
    'dark6',
    'dark7',
    'dark8',
    'dark9',
    'dark10',
    'dark11',
    'dark12',
    'dark13',
    'dark14',
    'dark15',
    'dark16',
    'dark17',
    'dark18',
    'dark19',
    'dark20',
    'dark21',
    'dark22',
    'dark23',
    'dark24',
    'dark25',
    'dark26',
    'dark27',
    'dark28',
  ])('has the style %s', (style) => {
    const pivotTable = new PivotTable().setDataSource('Data!A1:D4').setStyle(style);
    const name = `PivotStyle${style[0].toUpperCase()}${style.slice(1)}`;
    expect(element(pivotTable, 'pivotTableStyleInfo')).toBe(
      `<pivotTableStyleInfo${style === 'none' ? '' : ` name="${name}"`} showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>`,
    );
  });

  test('has grand totals unless they are turned off', () => {
    const pivotTable = newPivotTable()
      .addRowField('Region')
      .addColumnField('Item')
      .addValueField(volume());
    expect(pivotTableXml(pivotTable)).not.toContain('GrandTotals');

    // The file format names them the other way around than Excel's menu.
    pivotTable.setRowGrandTotals(false);
    expect(pivotTableXml(pivotTable)).toContain(' colGrandTotals="0"');
    expect(pivotTableXml(pivotTable)).not.toContain('rowGrandTotals');
    expect(element(pivotTable, 'colItems')).toBeUndefined();

    pivotTable.setRowGrandTotals(true).setColumnGrandTotals(false);
    expect(pivotTableXml(pivotTable)).toContain(' rowGrandTotals="0"');
    expect(pivotTableXml(pivotTable)).not.toContain('colGrandTotals');
    expect(element(pivotTable, 'rowItems')).toBeUndefined();
  });

  test('escapes names', () => {
    const names = ['R&D "x" <y>', 'two\nlines', '_x0041_', "Ї's 😀"];
    const pivotTable = newPivotTable().addRowField(names[0]);
    pivotTable.addValueField(new PivotTableValueField(names[3]).setCustomName('<&>'));
    const xlsx = save(pivotTable, names);
    const cache = readXlsxPart(xlsx, 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect([...cache.matchAll(/<cacheField name="([^"]*)"/g)].map(([, name]) => name)).toEqual([
      'R&amp;D &quot;x&quot; &lt;y&gt;',
      'two&#xA;lines',
      '_x005f_x0041_',
      "Ї's 😀",
    ]);
    expect(readXlsxPart(xlsx, 'xl/pivotTables/pivotTable1.xml')).toContain(
      '<dataField name="&lt;&amp;&gt;" fld="3"',
    );
  });
});

describe('Pivot table data source', () => {
  test.each([
    ['Data!A1:D4'],
    ['=Data!$A$1:$D$4'],
    ["'Data'!a1:d4"],
    [worksheetRange('Data', 0, 0, 3, 3)],
  ])('is the range %s', (range) => {
    const workbook = newWorkbook();
    workbook.addWorksheet().addPivotTable(0, 0, new PivotTable().setDataSource(range));
    expect(sourceXml(workbook)).toBe('<worksheetSource ref="A1:D4" sheet="Data"/>');
  });

  test('is a range by position, on a worksheet whose name needs quotes', () => {
    for (const source of [["It's 5!", 2, 1, 4, 2], ["'It''s 5!'!B3:C5"]]) {
      const workbook = new Workbook();
      workbook.addWorksheet("It's 5!").writeRow(2, 1, ['Name', 'Value']);
      const pivotTable = new PivotTable().setDataSource(...source).addRowField('Value');
      workbook.addWorksheet().addPivotTable(0, 0, pivotTable);
      expect(sourceXml(workbook)).toBe('<worksheetSource ref="B3:C5" sheet="It\'s 5!"/>');
    }
  });

  test.each([
    ['', 'It needs a worksheet name'],
    ['A1:D4', 'It needs a worksheet name'],
    ['!A1:D4', 'It needs a worksheet name'],
    ['Sales', 'It needs a worksheet name'],
    ["'Data!A1:D4", 'The quotes around the worksheet name are incomplete'],
    ['Da/ta!A1:D4', 'Invalid Excel worksheet name'],
    ['Data!', 'Invalid cell reference'],
    ['Data!A:D', 'Invalid cell reference: A'],
    ['Data!A1:XFE4', 'Invalid cell reference: XFE4'],
    ['Data!A1:D1048577', 'Invalid cell reference: D1048577'],
    ['Data!A1:B2:C3', 'Invalid cell reference: B2:C3'],
    ['Data!D4:A1', 'The first cell must not be after the last one'],
    ['Data!D1:A4', 'The first cell must not be after the last one'],
    ['Data!A1:B4,Data!C1:D4', 'It must be one range'],
    ['Data!A1:D1', 'Data!$A$1:$D$1 needs a header row and at least one row of data'],
    ['Data!A1', 'needs a header row and at least one row of data'],
  ])("can't be the range '%s'", (range, message) => {
    expect(() => new PivotTable().setDataSource(range)).toThrow(invalidArg(message));
  });

  test.each([
    [['', 0, 0, 3, 3], 'worksheet name'],
    [['Data', 0, 0, 0, 3], 'needs a header row and at least one row of data'],
    [['Data', 3, 0, 0, 3], 'must not be after the last ones'],
    [['Data', 0, 3, 3, 0], 'must not be after the last ones'],
    [['Data', -1, 0, 3, 3], 'The first row must be a whole number from 0 to 1048575'],
    [['Data', 0, 0, 1048576, 3], 'The last row must be a whole number from 0 to 1048575'],
    [['Data', 0, 0, 3, 16384], 'The last column must be a whole number from 0 to 16383'],
    [['Data', 0, 0.5, 3, 3], 'The first column must be a whole number'],
    [['Data', 0, 0, Number.NaN, 3], 'The last row must be a whole number'],
  ])("can't be the position %j", (source, message) => {
    expect(() => new PivotTable().setDataSource(...source)).toThrow(invalidArg(message));
  });

  test('stays when a new one is invalid', () => {
    const pivotTable = newPivotTable();
    expect(() => pivotTable.setDataSource('Data!A1:D1')).toThrow('needs a header row');
    expect(pivotTableXml(pivotTable)).toContain('<pivotFields count="4">');
  });

  test('is needed', () => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.addPivotTable(0, 0, new PivotTable())).toThrow(
      invalidArg('A pivot table needs a data source: call setDataSource()'),
    );
  });

  test('can be a worksheet that is added later, and is needed on saving', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Report').addPivotTable(0, 0, newPivotTable().addRowField('Item'));
    expect(() => workbook.saveToBuffer()).toThrow(failure("Unknown worksheet name 'Data'"));

    workbook.addWorksheet('Data').writeRow(0, 0, headers);
    const xlsx = workbook.saveToBuffer();
    expect(relationships(xlsx, 'xl/worksheets/_rels/sheet1.xml.rels')).toEqual({
      rId1: '../pivotTables/pivotTable1.xml',
    });
  });

  test.each([
    [['Region', null, 'Volume', 'Month'], "Header cell 'Data!B1' in the source data is blank"],
    [['Region', '', 'Volume', 'Month'], "Header cell 'Data!B1' in the source data is blank"],
    [['Region', 'REGION', 'Volume', 'Month'], "Header 'REGION' in cell 'Data!B1' is duplicated"],
    [['region', 'Item', 'Volume', 'Month'], "Field 'Region' doesn't match a header"],
    [['Region', 'sum of volume', 'Volume', 'Month'], "'Sum of Volume' is the same as a header"],
  ])("can't have the headers %j", (names, message) => {
    const pivotTable = newPivotTable().addRowField('Region').addValueField(volume());
    expect(() => save(pivotTable, names)).toThrow(failure(message));
  });

  test('can have numbers, booleans and formulas with a result as headers', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet('Data')
      .writeRow(0, 0, [2026, 0.5, true])
      .writeFormula(0, 3, new Formula('="Mon"&"th"').setResult('Month'))
      .writeRow(1, 0, [1, 2, 3, 4]);
    const pivotTable = newPivotTable().addRowField('2026').addColumnField('TRUE');
    pivotTable.addFilterField('0.5').addValueField(new PivotTableValueField('Month'));
    workbook.addWorksheet().addPivotTable(0, 0, pivotTable);
    const cache = readXlsxPart(workbook.saveToBuffer(), 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect([...cache.matchAll(/<cacheField name="([^"]*)"/g)].map(([, name]) => name)).toEqual([
      '2026',
      '0.5',
      'TRUE',
      'Month',
    ]);
  });

  test("can't have a formula without a result as a header", () => {
    const workbook = newWorkbook();
    const report = workbook.addWorksheet('Report').writeFormula(0, 0, '="Month"');
    report.addPivotTable(0, 5, new PivotTable().setDataSource('Report!A1:A4'));
    expect(() => workbook.saveToBuffer()).toThrow(
      failure("Header cell 'Report!A1' is a formula without a result"),
    );
    report.setFormulaResult(0, 0, 'Month');
    expect(() => workbook.saveToBuffer()).not.toThrow();
  });
});

describe('Pivot table fields', () => {
  test.each([
    ['addRowField', (pivotTable, name) => pivotTable.addRowField(name)],
    ['addColumnField', (pivotTable, name) => pivotTable.addColumnField(name)],
    ['addFilterField', (pivotTable, name) => pivotTable.addFilterField(name)],
  ])('are rejected by %s() if they are empty or used', (_method, add) => {
    const pivotTable = newPivotTable()
      .addRowField('Region')
      .addColumnField('Item')
      .addFilterField('Month');
    expect(() => add(pivotTable, '')).toThrow(invalidArg('must not be empty'));
    for (const name of ['Region', 'Item', 'Month']) {
      expect(() => add(pivotTable, name)).toThrow(
        invalidArg(`The field '${name}' is already a row, column or filter field`),
      );
    }
  });

  test('need valid value fields', () => {
    expect(() => new PivotTableValueField('')).toThrow(invalidArg('must not be empty'));
    expect(() => volume().setCustomName('')).toThrow(invalidArg('needs 1 to 32767 characters'));
    expect(() => volume().setCustomName('x'.repeat(32768))).toThrow(invalidArg('got 32768'));
    expect(() => volume().setNumFormat('')).toThrow(invalidArg('must not be empty'));
    expect(() => volume().setFunction('median')).toThrow(
      invalidArg('Invalid pivot table function: median'),
    );
  });

  test('need value fields with different names', () => {
    const pivotTable = newPivotTable().addValueField(volume());
    expect(() => pivotTable.addValueField(volume().setCustomName('SUM OF VOLUME'))).toThrow(
      invalidArg("already has a value field with the name 'SUM OF VOLUME'"),
    );
    expect(() => save(newPivotTable().addValueField(volume().setCustomName('item')))).toThrow(
      failure("Value field name 'item' is the same as a header"),
    );
  });

  test('need a layout and a style that exist', () => {
    expect(() => newPivotTable().setLayout('Compact')).toThrow(
      invalidArg('Invalid pivot table layout: Compact'),
    );
    for (const style of ['light0', 'light29', 'Light1', '']) {
      expect(() => newPivotTable().setStyle(style)).toThrow(
        invalidArg(`Invalid pivot table style: ${style}.`),
      );
    }
  });

  test('are checked against field names before saving', () => {
    const worksheet = newWorkbook().addWorksheet();
    const add = (pivotTable, names = headers) =>
      worksheet.addPivotTable(0, 0, pivotTable.setFieldNames(names));
    expect(() => add(newPivotTable(), ['Region'])).toThrow(
      invalidArg('The pivot table has 1 field names, but its data source Data!$A$1:$D$4 has 4'),
    );
    expect(() => add(newPivotTable().addRowField('region'))).toThrow(
      invalidArg("The pivot table field 'region' is not one of its field names"),
    );
    expect(() => add(newPivotTable().addValueField(new PivotTableValueField('Sales')))).toThrow(
      invalidArg("The pivot table field 'Sales' is not one of its field names"),
    );
    expect(() => add(newPivotTable().addValueField(volume().setCustomName('item')))).toThrow(
      invalidArg("The value field name 'item' is also a field name"),
    );
    expect(() => add(newPivotTable().addRowField('Region').addValueField(volume()))).not.toThrow();
  });

  test('have valid field names', () => {
    expect(() => newPivotTable().setFieldNames([])).toThrow(invalidArg('are missing'));
    expect(() => newPivotTable().setFieldNames(['a', ''])).toThrow(invalidArg('not be empty'));
    expect(() => newPivotTable().setFieldNames(['a', 'A'])).toThrow(
      invalidArg("The pivot table field name 'A' is used more than once"),
    );
    // Saving compares them with the cells.
    expect(() => save(newPivotTable().setFieldNames(['a', 'b', 'c', 'd']))).toThrow(
      failure("don't match the source data headers"),
    );
  });
});

describe('Pivot table position', () => {
  test.each([
    [-1, 0, 'The row must be a whole number from 0 to 1048575'],
    [1048576, 0, 'The row must be a whole number from 0 to 1048575'],
    [0, 16384, 'The column must be a whole number from 0 to 16383'],
    [0, 65536, 'The column must be a whole number from 0 to 16383'],
    [Number.NaN, 0, 'The row must be a whole number'],
  ])("can't be row %d and column %d", (row, col, message) => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.addPivotTable(row, col, newPivotTable())).toThrow(invalidArg(message));
  });

  test('needs room for the labels, values and filters', () => {
    const worksheet = newWorkbook().addWorksheet();
    const pivotTable = newPivotTable().addRowField('Region').addRowField('Item');
    pivotTable.addValueField(volume());
    // Labels and values
    worksheet.addPivotTable(1048574, 16382, pivotTable);
    expect(() => worksheet.addPivotTable(0, 16383, pivotTable)).toThrow(
      invalidArg("needs at least 2 rows and 2 columns, which the worksheet doesn't have from XFD1"),
    );
    expect(() => worksheet.addPivotTable(1048575, 0, pivotTable)).toThrow(
      invalidArg('needs at least 2 rows and 2 columns'),
    );
    expect(() => worksheet.addPivotTable(0, 16382, pivotTable.setLayout('tabular'))).toThrow(
      invalidArg('needs at least 2 rows and 3 columns'),
    );

    const filter = newPivotTable().addFilterField('Month');
    worksheet.addPivotTable(1048573, 0, filter);
    expect(() => worksheet.addPivotTable(1048574, 0, filter)).toThrow(
      invalidArg('needs at least 3 rows and 2 columns'),
    );
    expect(() => worksheet.addPivotTable(0, 16383, filter)).toThrow(
      invalidArg('needs at least 3 rows and 2 columns'),
    );
  });

  test("can't overlap the source data, tables, merged cells or other pivot tables", () => {
    const workbook = newWorkbook();
    const report = workbook
      .addWorksheet('Report')
      .mergeRange(4, 0, 5, 1, 'Merged')
      .addTable(4, 3, 6, 4, new Table())
      .addPivotTable(4, 6, newPivotTable());
    // The body is in the third row below the filter.
    const pivotTable = newPivotTable().addFilterField('Month');
    expect(() => report.addPivotTable(2, 0, pivotTable)).toThrow(
      invalidArg("Pivot table at 'A3' overlaps merged range (4, 0, 5, 1) / A5:B6"),
    );
    expect(() => report.addPivotTable(2, 3, pivotTable)).toThrow(
      invalidArg("Pivot table at 'D3' overlaps worksheet table range (4, 3, 6, 4) / D5:E7"),
    );
    expect(() => report.addPivotTable(2, 6, pivotTable)).toThrow(
      invalidArg("Pivot table at 'G3' overlaps a previous pivot table"),
    );
    report.addPivotTable(1, 0, pivotTable);

    const data = new Workbook().addWorksheet('Data');
    expect(() => data.addPivotTable(3, 3, newPivotTable())).toThrow(
      invalidArg("Pivot table at 'D4' overlaps its source data"),
    );
    data.addPivotTable(0, 5, newPivotTable());

    // A rejected pivot table leaves nothing behind.
    const xlsx = workbook.saveToBuffer();
    expect(Object.keys(relationships(xlsx, 'xl/worksheets/_rels/sheet2.xml.rels'))).toHaveLength(3);
  });

  test("can't be merged or become a table later", () => {
    const worksheet = newWorkbook().addWorksheet();
    worksheet.addPivotTable(2, 1, newPivotTable().addFilterField('Month'));
    for (const [firstRow, lastRow] of [
      [1, 2],
      [3, 3],
      [4, 9],
    ]) {
      expect(() => worksheet.mergeRange(firstRow, 0, lastRow, 1, 'x')).toThrow(
        invalidArg('The range to merge overlaps the pivot table at B3'),
      );
    }
    expect(() => worksheet.addTable(4, 0, 6, 1, new Table())).toThrow('overlaps a pivot table');
    worksheet.mergeRange(0, 0, 1, 1, 'Above').mergeRange(2, 2, 4, 3, 'Right');
  });
});

describe('Several pivot tables', () => {
  test('share the cache of the same source', () => {
    const workbook = newWorkbook();
    workbook
      .addWorksheet('First')
      .addPivotTable(0, 0, newPivotTable().addRowField('Region'))
      .addPivotTable(0, 5, new PivotTable().setDataSource('Data!A1:B4').addRowField('Item'));
    workbook.addWorksheet('Empty');
    workbook.addWorksheet('Second').addPivotTable(0, 0, newPivotTable().addRowField('Month'));
    // A cell image adds relationships and content types of its own.
    workbook.addWorksheet('Image').embedImage(0, 0, new Image('tests/test-image.png'));

    const first = workbook.saveToBuffer();
    const second = workbook.saveToBuffer();
    for (const xlsx of [first, second]) {
      const parts = new AdmZip(xlsx)
        .getEntries()
        .map(({ entryName }) => entryName)
        .filter((name) => /pivot\w+\.xml$/i.test(name));
      expect(parts).toEqual([
        'xl/pivotTables/pivotTable1.xml',
        'xl/pivotTables/pivotTable2.xml',
        'xl/pivotTables/pivotTable3.xml',
        'xl/pivotCache/pivotCacheDefinition1.xml',
        'xl/pivotCache/pivotCacheDefinition2.xml',
      ]);

      const contentTypes = readXlsxPart(xlsx, '[Content_Types].xml');
      for (const part of parts) {
        const type = part.includes('Cache') ? 'pivotCacheDefinition' : 'pivotTable';
        const override = `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${type}+xml"/>`;
        expect(contentTypes.split(override)).toHaveLength(2);
      }

      // The workbook has an id for each cache, which the pivot tables refer to.
      const targets = relationships(xlsx, 'xl/_rels/workbook.xml.rels');
      const caches = [
        ...readXlsxPart(xlsx, 'xl/workbook.xml').matchAll(
          /<pivotCache cacheId="(\d+)" r:id="(\w+)"\/>/g,
        ),
      ].map(([, id, relationship]) => [id, targets[relationship]]);
      expect(caches).toEqual([
        ['1', 'pivotCache/pivotCacheDefinition1.xml'],
        ['2', 'pivotCache/pivotCacheDefinition2.xml'],
      ]);
      const pivotTables = [1, 2, 3].map((number) => {
        const xml = readXlsxPart(xlsx, `xl/pivotTables/pivotTable${number}.xml`);
        const [, name, cacheId] = / name="(\w+)" cacheId="(\d+)"/.exec(xml);
        const rels = relationships(xlsx, `xl/pivotTables/_rels/pivotTable${number}.xml.rels`);
        return [name, cacheId, rels];
      });
      // The names only have to differ within a worksheet.
      expect(pivotTables).toEqual([
        ['PivotTable1', '1', { rId1: '../pivotCache/pivotCacheDefinition1.xml' }],
        ['PivotTable2', '2', { rId1: '../pivotCache/pivotCacheDefinition2.xml' }],
        ['PivotTable1', '1', { rId1: '../pivotCache/pivotCacheDefinition1.xml' }],
      ]);

      expect(relationships(xlsx, 'xl/worksheets/_rels/sheet2.xml.rels')).toEqual({
        rId1: '../pivotTables/pivotTable1.xml',
        rId2: '../pivotTables/pivotTable2.xml',
      });
      expect(relationships(xlsx, 'xl/worksheets/_rels/sheet4.xml.rels')).toEqual({
        rId1: '../pivotTables/pivotTable3.xml',
      });
    }
    for (const entry of new AdmZip(first).getEntries()) {
      if (entry.entryName === 'docProps/core.xml') continue; // has the time of the save
      expect(readXlsxPart(second, entry.entryName)).toBe(entry.getData().toString('utf8'));
    }
  });

  test('can be added between saves', () => {
    const workbook = newWorkbook();
    const worksheet = workbook.addWorksheet().addPivotTable(0, 0, newPivotTable());
    workbook.saveToBuffer();
    worksheet.addPivotTable(0, 5, newPivotTable().addRowField('Item'));
    const xlsx = workbook.saveToBuffer();
    expect(readXlsxPart(xlsx, 'xl/pivotTables/pivotTable2.xml')).toContain(
      ' name="PivotTable2" cacheId="1" ',
    );
    expect(Object.keys(relationships(xlsx, 'xl/worksheets/_rels/sheet2.xml.rels'))).toHaveLength(2);
  });

  test('are copies that can be changed', () => {
    const valueField = volume();
    const pivotTable = newPivotTable().addValueField(valueField);
    const workbook = newWorkbook();
    const worksheet = workbook.addWorksheet().addPivotTable(0, 0, pivotTable);
    valueField.setFunction('max');
    worksheet.addPivotTable(0, 5, pivotTable.addValueField(valueField).setStyle('dark1'));

    const xlsx = workbook.saveToBuffer();
    const first = readXlsxPart(xlsx, 'xl/pivotTables/pivotTable1.xml');
    expect(first).toContain('<dataFields count="1"><dataField name="Sum of Volume"');
    expect(first).toContain('PivotStyleLight16');
    const second = readXlsxPart(xlsx, 'xl/pivotTables/pivotTable2.xml');
    expect(second).toContain('<dataField name="Sum of Volume" fld="2" baseField');
    expect(second).toContain('<dataField name="Max of Volume" fld="2" subtotal="max"');
    expect(second).toContain('PivotStyleDark1');
  });
});

describe.each([
  ['constant memory', (workbook, name) => workbook.addWorksheetWithConstantMemory(name)],
  ['low memory', (workbook, name) => workbook.addWorksheetWithLowMemory(name)],
])('Pivot tables in %s mode', (_mode, addWorksheet) => {
  test('need the field names of their source', () => {
    const workbook = new Workbook();
    addWorksheet(workbook, 'Data').writeRow(0, 0, headers).writeRows(1, 0, rows);
    const report = workbook.addWorksheet('Report');
    const pivotTable = newPivotTable().addRowField('Region').addValueField(volume());
    expect(() => report.addPivotTable(0, 0, pivotTable)).toThrow(
      invalidArg(
        "The headers in the worksheet 'Data' are already written to disk in constant or low memory mode: set them for the pivot table with setFieldNames()",
      ),
    );

    report.addPivotTable(0, 0, pivotTable.setFieldNames(headers));
    const xlsx = workbook.saveToBuffer();
    expect(readXlsxPart(xlsx, 'xl/pivotTables/pivotTable1.xml')).toContain(
      '<rowFields count="1"><field x="0"/></rowFields>',
    );
    const cache = readXlsxPart(xlsx, 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect([...cache.matchAll(/<cacheField name="([^"]*)"/g)].map(([, name]) => name)).toEqual(
      headers,
    );
  });

  test('need them on saving if the source is added later', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Report').addPivotTable(0, 0, newPivotTable());
    addWorksheet(workbook, 'Data').writeRow(0, 0, headers);
    expect(() => workbook.saveToBuffer()).toThrow(failure('without specifying the headers'));
  });

  test('can be on a worksheet that writes its rows to disk', () => {
    const workbook = newWorkbook();
    const pivotTable = newPivotTable().addRowField('Region').addValueField(volume());
    addWorksheet(workbook, 'Report').writeRow(0, 0, ['Title']).addPivotTable(2, 0, pivotTable);
    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/pivotTables/pivotTable1.xml')).toContain(
      '<location ref="A3" ',
    );
  });
});
