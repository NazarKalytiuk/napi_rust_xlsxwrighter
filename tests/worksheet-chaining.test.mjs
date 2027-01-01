/**
 * Tests for chaining Worksheet methods
 */

import path from 'node:path';
import { describe, expect, test } from 'vitest';
import {
  Button,
  Chart,
  ConditionalFormatBlank,
  DataValidation,
  FilterCondition,
  Format,
  Image,
  Note,
  PivotTable,
  ProtectionOptions,
  RichText,
  Shape,
  Sparkline,
  Table,
  Workbook,
  Worksheet,
} from '../wrapper.ts';
import { readCellStyle, readXlsxPart } from './test-helpers.mjs';

const chart = () => {
  const column = new Chart('column');
  column.addSeries({ values: 'Sheet1!$A$1:$A$3' });
  return column;
};
const image = () => new Image(path.join(import.meta.dirname, 'test-image.png'));

/** Valid arguments for every chainable method of Worksheet, by method name. */
const chainable = {
  write: () => [0, 0, 'text'],
  writeRow: () => [0, 0, ['a', 1]],
  writeRows: () => [0, 0, [['a', 1]]],
  writeColumn: () => [0, 0, ['a', 1]],
  writeColumnMatrix: () => [0, 0, [['a', 1]]],
  writeString: () => [0, 0, 'text'],
  writeNumber: () => [0, 0, 1],
  writeBoolean: () => [0, 0, true],
  writeBlank: () => [0, 0, new Format()],
  writeDatetime: () => [0, 0, new Date('2024-01-15')],
  writeDatetimeFromTimestamp: () => [0, 0, 1706184600],
  writeDatetimeFromYmd: () => [0, 0, 2024, 1, 15],
  writeDatetimeFromYmdHms: () => [0, 0, 2024, 1, 15, 12, 30, 0],
  writeDatetimeFromString: () => [0, 0, '2024-01-15'],
  writeWithFormat: () => [0, 0, 'text', new Format()],
  writeFormula: () => [0, 0, '=A2'],
  writeDynamicFormula: () => [0, 0, '=SORT(A2:A3)'],
  writeArrayFormula: () => [0, 0, 1, 0, '=B1:B2'],
  writeDynamicArrayFormula: () => [0, 0, 1, 0, '=LEN(B1:B2)'],
  setFormulaResultDefault: () => [''],
  setNanValue: () => ['n/a'],
  setInfinityValue: () => ['n/a'],
  setNegInfinityValue: () => ['n/a'],
  insertCheckbox: () => [0, 0, true],
  writeUrl: () => [0, 0, 'https://example.com'],
  writeUrlWithText: () => [0, 0, 'https://example.com', 'Example'],
  writeRichString: () => [0, 0, new RichText().addSegment('text')],
  writeRichStringWithFormat: () => [0, 0, new RichText().addSegment('text'), new Format()],
  setColumnWidth: () => [0, 20],
  setColumnWidthPixels: () => [0, 100],
  setColumnRangeWidth: () => [0, 1, 20],
  setColumnRangeWidthPixels: () => [0, 1, 100],
  setColumnAutofitWidth: () => [0, 100],
  setColumnFormat: () => [0, new Format()],
  setColumnRangeFormat: () => [0, 1, new Format()],
  setColumnHidden: () => [0],
  setColumnRangeHidden: () => [0, 1],
  setRowHeight: () => [0, 30],
  setRowHeightPixels: () => [0, 40],
  setDefaultRowHeight: () => [20],
  setDefaultRowHeightPixels: () => [30],
  setRowFormat: () => [0, new Format()],
  setRowHidden: () => [0],
  setRowUnhidden: () => [0],
  hideUnusedRows: () => [true],
  groupRows: () => [1, 2],
  groupRowsCollapsed: () => [1, 2],
  groupColumns: () => [1, 2],
  groupColumnsCollapsed: () => [1, 2],
  groupSymbolsAbove: () => [true],
  groupSymbolsToLeft: () => [true],
  setCellFormat: () => [0, 0, new Format()],
  setRangeFormat: () => [0, 0, 1, 1, new Format()],
  setRangeFormatWithBorder: () => [0, 0, 1, 1, new Format(), new Format()],
  clearCell: () => [0, 0],
  clearCellFormat: () => [0, 0],
  ignoreError: () => [0, 0, 'formulaError'],
  ignoreErrorRange: () => [0, 0, 1, 0, 'formulaError'],
  setAutofitMaxRow: () => [10],
  setAutofitMaxWidth: () => [100],
  autofit: () => [],
  setName: () => ['Renamed'],
  mergeRange: () => [0, 0, 0, 1, 'Merged'],
  mergeRangeWithFormat: () => [0, 0, 0, 1, 'Merged', new Format()],
  insertNote: () => [0, 0, new Note('text')],
  showAllNotes: () => [true],
  setDefaultNoteAuthor: () => ['Author'],
  addDataValidation: () => [0, 0, 0, 0, new DataValidation().allowListStrings(['a', 'b'])],
  autofilter: () => [0, 0, 2, 1],
  filterAutomaticOff: () => [],
  setFreezePanes: () => [1, 0],
  addConditionalFormat: () => [0, 0, 9, 0, new ConditionalFormatBlank()],
  addConditionalFormat2ColorScale: () => [0, 0, 9, 0, 'red', 'green'],
  addConditionalFormat3ColorScale: () => [0, 0, 9, 0, 'red', 'yellow', 'green'],
  addConditionalFormatDataBar: () => [0, 0, 9, 0, 'blue'],
  addConditionalFormatCell: () => [0, 0, 9, 0, 'greaterThan', 5, new Format()],
  addConditionalFormatText: () => [0, 0, 9, 0, 'contains', 'a', new Format()],
  addConditionalFormatAverage: () => [0, 0, 9, 0, 'aboveAverage', new Format()],
  addConditionalFormatTop: () => [0, 0, 9, 0, 'top', 3, new Format()],
  addConditionalFormatDuplicate: () => [0, 0, 9, 0, false, new Format()],
  addConditionalFormatBlank: () => [0, 0, 9, 0, false, new Format()],
  addConditionalFormatError: () => [0, 0, 9, 0, false, new Format()],
  addConditionalFormatDate: () => [0, 0, 9, 0, 'today', new Format()],
  addConditionalFormatFormula: () => [0, 0, 9, 0, '=A1>5', new Format()],
  addConditionalFormatIconSet: () => [0, 0, 9, 0, 'threeArrows'],
  setMargins: () => [1, 1, 1, 1, 0.5, 0.5],
  setPortrait: () => [],
  setLandscape: () => [],
  setPaperSize: () => [9],
  setHeader: () => ['&CHeader'],
  setFooter: () => ['&CFooter'],
  setPrintArea: () => [0, 0, 9, 4],
  setPrintGridlines: () => [true],
  setScreenGridlines: () => [false],
  setPrintCenterHorizontally: () => [true],
  setPrintCenterVertically: () => [true],
  setPrintFitToPages: () => [1, 0],
  setPrintScale: () => [75],
  setPrintFirstPageNumber: () => [2],
  setPrintBlackAndWhite: () => [true],
  setPrintDraft: () => [true],
  setPrintHeadings: () => [true],
  setRepeatRows: () => [0, 1],
  setRepeatColumns: () => [0, 1],
  setPageBreaks: () => [[20]],
  setVerticalPageBreaks: () => [[5]],
  setPageOrder: () => [false],
  setHeaderFooterScaleWithDoc: () => [false],
  setHeaderFooterAlignWithPage: () => [false],
  insertChart: () => [0, 0, chart()],
  insertChartWithOffset: () => [0, 0, chart(), 5, 10],
  insertImage: () => [0, 0, image()],
  insertImageWithOffset: () => [0, 0, image(), 5, 10],
  insertImageFitToCell: () => [0, 0, image()],
  insertImageFitToCellCentered: () => [0, 0, image()],
  embedImage: () => [0, 0, image(), new Format()],
  insertBackgroundImage: () => [image()],
  addTable: () => [0, 0, 2, 1, new Table()],
  addPivotTable: () => [0, 4, new PivotTable().setDataSource('Sheet1!A1:B3')],
  addSparkline: () => [0, 5, new Sparkline().setRange('A1:E1')],
  addSparklineGroup: () => [0, 5, 1, 5, new Sparkline().setRange('A1:E2')],
  setTabColor: () => ['red'],
  setHidden: () => [true],
  setVeryHidden: () => [true],
  setActive: () => [true],
  setSelected: () => [true],
  setFirstTab: () => [true],
  setRightToLeft: () => [true],
  setViewNormal: () => [],
  setViewPageLayout: () => [],
  setViewPageBreakPreview: () => [],
  setZoom: () => [150],
  setHiddenZeroes: () => [true],
  setSelection: () => [0, 0, 5, 5],
  setTopLeftCell: () => [10, 0],
  protect: () => [],
  protectWithPassword: () => ['secret'],
  protectWithOptions: () => [new ProtectionOptions()],
  protectWithPasswordAndOptions: () => ['secret', new ProtectionOptions()],
  unprotectRange: () => [0, 0, 1, 1, { name: 'Input', password: 'secret' }],
  setVbaName: () => ['Report'],
  useX14Extensions: () => [true],
  insertButton: () => [0, 0, new Button()],
  insertButtonWithOffset: () => [0, 0, new Button(), 5, 10],
  insertShape: () => [0, 0, Shape.textbox()],
  insertShapeWithOffset: () => [0, 0, Shape.textbox(), 5, 10],
};

/** Chainable methods that need an earlier call to have something to change. */
const chainableAfterSetup = [
  'setFormulaResult',
  'setFreezePanesTopCell',
  'filterColumn',
  'setHeaderImage',
  'setFooterImage',
];

/** Methods of Worksheet that return a value of their own. */
const notChainable = ['name'];

describe('Worksheet method chaining', () => {
  test('the tables above list every method of Worksheet', () => {
    // The methods that a chartsheet also has are in the base class.
    const methods = [Worksheet.prototype, Object.getPrototypeOf(Worksheet.prototype)]
      .flatMap((prototype) => Object.getOwnPropertyNames(prototype))
      .filter((name) => name !== 'constructor');
    const listed = [...Object.keys(chainable), ...chainableAfterSetup, ...notChainable];
    expect(listed.toSorted()).toEqual(methods.toSorted());
  });

  test.each(Object.entries(chainable))('%s returns the worksheet', (method, args) => {
    const worksheet = new Workbook().addWorksheet('Sheet1');
    expect(worksheet[method](...args())).toBe(worksheet);
  });

  test('the methods that need an earlier call return the worksheet', () => {
    const worksheet = new Workbook().addWorksheet().writeFormula(0, 0, '=1+1').setFreezePanes(1, 0);
    expect(worksheet.setFormulaResult(0, 0, '2')).toBe(worksheet);
    expect(worksheet.setFreezePanesTopCell(9, 0)).toBe(worksheet);
    worksheet.autofilter(0, 0, 2, 1);
    expect(worksheet.filterColumn(0, new FilterCondition().addListFilter('a'))).toBe(worksheet);
    worksheet.setHeader('&L&G').setFooter('&R&G');
    expect(worksheet.setHeaderImage(image(), 'left')).toBe(worksheet);
    expect(worksheet.setFooterImage(image(), 'right')).toBe(worksheet);
  });

  test.each(['text', 1, true, new Date('2024-01-15'), null, undefined])(
    'write returns the worksheet for the value %o',
    (value) => {
      const worksheet = new Workbook().addWorksheet();
      expect(worksheet.write(0, 0, value)).toBe(worksheet);
      expect(worksheet.write(0, 0, value, new Format())).toBe(worksheet);
    },
  );

  test.each([
    new Date('2024-01-15'),
    1706184600,
    '2024-01-15T12:30:00',
    { year: 2024, month: 1, day: 15 },
    { year: 2024, month: 1, day: 15, hour: 12 },
  ])('writeDatetime returns the worksheet for the value %o', (datetime) => {
    const worksheet = new Workbook().addWorksheet();
    expect(worksheet.writeDatetime(0, 0, datetime)).toBe(worksheet);
  });

  test('a chain writes what its calls write one by one', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet('Report')
      .setColumnWidthPixels(0, 100)
      .writeRow(0, 0, ['Item', 'Price'], new Format().setBold())
      .write(1, 0, true)
      .writeNumber(1, 1, 2.5)
      .writeFormula(2, 1, '=SUM(B2:B2)')
      .setFreezePanes(1, 0)
      .autofilter(0, 0, 1, 1)
      .setLandscape();

    const xlsx = workbook.saveToBuffer();
    const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<col min="1" max="1" width="14.28515625" customWidth="1"/>');
    expect(sheet).toContain(
      '<row r="1" spans="1:2"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1" t="s"><v>1</v></c></row>' +
        '<row r="2" spans="1:2"><c r="A2" t="b"><v>1</v></c><c r="B2"><v>2.5</v></c></row>' +
        '<row r="3" spans="1:2"><c r="B3"><f>SUM(B2:B2)</f><v>0</v></c></row>',
    );
    expect(sheet).toContain('<pane ySplit="1" topLeftCell="A2"');
    expect(sheet).toContain('<autoFilter ref="A1:B2"/>');
    expect(sheet).toMatch(/<pageSetup [^>]*orientation="landscape"/);
    expect(readCellStyle(xlsx, 'B1').font).toContain('<b/>');
  });

  test('a failing call throws and ends the chain', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();

    expect(() =>
      worksheet.writeNumber(0, 0, 1).writeNumber(1_048_576, 0, 2).writeNumber(2, 0, 3),
    ).toThrow('The row must be a whole number from 0 to 1048575, got 1048576');

    const sheet = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
    const cells = [...sheet.matchAll(/<c r="([A-Z]+\d+)"/g)].map(([, cell]) => cell);
    expect(cells).toEqual(['A1']);
  });
});
