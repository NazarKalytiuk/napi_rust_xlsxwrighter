/**
 * Tests for the XML that Worksheet methods write, and for the arguments that
 * rust_xlsxwriter rejects
 */

import path from 'node:path';
import { describe, expect, test } from 'vitest';
import {
  Button,
  Chart,
  DataValidation,
  Format,
  Formula,
  Image,
  Note,
  ProtectionOptions,
  RichText,
  Shape,
  Sparkline,
  Table,
  Workbook,
} from '../wrapper.ts';
import { readCellStyle, readXlsxPart } from './test-helpers.mjs';

const LIMITS = 'must be a whole number from 0 to';
const ORDER = 'The first row and column of a range must not be after the last ones';
const DRAWING = 'xl/drawings/drawing1.xml';
const VML = 'xl/drawings/vmlDrawing1.vml';

/** Saves a workbook whose only worksheet, `Data`, was set up by `write`. */
function save(write) {
  const workbook = new Workbook();
  write(workbook.addWorksheet('Data'));
  return workbook.saveToBuffer();
}

/** The worksheet XML written by `write`. */
const sheetXml = (write) => readXlsxPart(save(write), 'xl/worksheets/sheet1.xml');

const bold = () => new Format().setBold();
const image = () => new Image(path.join(import.meta.dirname, 'test-image.png'));
const chart = () => {
  const column = new Chart('column');
  column.addSeries({ values: 'Data!$A$1:$A$3' });
  return column;
};

/** The XML of a worksheet of a workbook, the first one by default. */
const savedSheet = (workbook, number = 1) =>
  readXlsxPart(workbook.saveToBuffer(), `xl/worksheets/sheet${number}.xml`);

/** Freezes panes and scrolls them twice, which leaves D20 as the top cell. */
const freezeAndScroll = (worksheet) =>
  worksheet.setFreezePanes(2, 1).setFreezePanesTopCell(5, 1).setFreezePanesTopCell(19, 3);

/** The tabs of a workbook with three worksheets set up by `set`. */
function tabs(set) {
  const workbook = new Workbook();
  const worksheets = [1, 2, 3].map(() => workbook.addWorksheet());
  set(...worksheets);
  const xlsx = workbook.saveToBuffer();
  const xml = readXlsxPart(xlsx, 'xl/workbook.xml');
  const view = (name) => Number(new RegExp(` ${name}="(\\d+)"`).exec(xml)?.[1] ?? 0);
  return {
    active: view('activeTab'),
    first: view('firstSheet'),
    selected: [0, 1, 2].filter((index) =>
      readXlsxPart(xlsx, `xl/worksheets/sheet${index + 1}.xml`).includes('tabSelected="1"'),
    ),
    states: [...xml.matchAll(/<sheet [^>]*>/g)].map(
      ([sheet]) => / state="(\w+)"/.exec(sheet)?.[1] ?? 'visible',
    ),
  };
}

describe('Cell values', () => {
  test('typed writers write a string, a number and a boolean', () => {
    const xlsx = save((worksheet) => {
      worksheet.writeString(0, 0, 'text');
      worksheet.writeNumber(0, 1, -99.99);
      worksheet.writeBoolean(0, 2, true);
      worksheet.writeBoolean(0, 3, false);
    });

    expect(readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml')).toContain(
      '<c r="A1" t="s"><v>0</v></c><c r="B1"><v>-99.99</v></c>' +
        '<c r="C1" t="b"><v>1</v></c><c r="D1" t="b"><v>0</v></c>',
    );
    expect(readXlsxPart(xlsx, 'xl/sharedStrings.xml')).toContain('<si><t>text</t></si>');
  });

  test('writeBlank writes an empty cell with the format', () => {
    const xlsx = save((worksheet) => worksheet.writeBlank(1, 1, bold()));

    expect(readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml')).toContain('<c r="B2" s="1"/>');
    expect(readCellStyle(xlsx, 'B2').font).toContain('<b/>');
  });

  test('formula writers apply the format', () => {
    const xlsx = save((worksheet) => {
      worksheet.writeFormula(0, 0, '=1+1', bold());
      worksheet.writeArrayFormula(1, 0, 2, 0, new Formula('=B1:B2*2').setResult('7'), bold());
      worksheet.writeDynamicFormula(3, 0, '=SORT(B1:B2)', bold());
    });

    const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="A1" s="1"><f>1+1</f><v>0</v></c>');
    expect(sheet).toContain('<c r="A2" s="1"><f t="array" ref="A2:A3">B1:B2*2</f><v>7</v></c>');
    expect(sheet).toContain(
      '<c r="A4" s="1" cm="1"><f t="array" ref="A4">_xlfn._xlws.SORT(B1:B2)</f><v>0</v></c>',
    );
    for (const cell of ['A1', 'A2', 'A3', 'A4']) {
      expect(readCellStyle(xlsx, cell).font).toContain('<b/>');
    }
  });

  test('writeRichStringWithFormat formats the cell around the segments', () => {
    const xlsx = save((worksheet) =>
      worksheet.writeRichStringWithFormat(
        0,
        0,
        new RichText().addSegment('plain ').addSegment('bold', bold()),
        new Format().setAlign('center'),
      ),
    );

    expect(readCellStyle(xlsx, 'A1').xf).toContain('<alignment horizontal="center"/>');
    expect(readXlsxPart(xlsx, 'xl/sharedStrings.xml')).toMatch(
      /<si><r><t xml:space="preserve">plain <\/t><\/r><r><rPr><b\/>.*<t>bold<\/t><\/r><\/si>/,
    );
  });

  test('URL writers write external and internal links', () => {
    const xlsx = save((worksheet) => {
      worksheet.writeUrl(0, 0, 'https://example.com/?a=1', bold());
      worksheet.writeUrlWithText(1, 0, 'internal:Data!A5', 'Go');
    });

    expect(readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml')).toContain(
      '<hyperlinks><hyperlink ref="A1" r:id="rId1"/>' +
        '<hyperlink ref="A2" location="Data!A5" display="Go"/></hyperlinks>',
    );
    expect(readXlsxPart(xlsx, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain(
      'Target="https://example.com/?a=1" TargetMode="External"',
    );
    expect(readCellStyle(xlsx, 'A1').font).toContain('<b/>');
  });
});

describe('Checkboxes', () => {
  test('insertCheckbox writes a boolean with a checkbox format', () => {
    const workbook = new Workbook();
    workbook.addWorksheet().insertCheckbox(0, 0, true).insertCheckbox(1, 0, false, bold());
    const xlsx = workbook.saveToBuffer();

    const sheet = readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="A1" s="1" t="b"><v>1</v></c>');
    expect(sheet).toContain('<c r="A2" s="2" t="b"><v>0</v></c>');
    const styles = readXlsxPart(xlsx, 'xl/styles.xml');
    expect(styles.match(/<xfpb:xfComplement i="0"\/>/g)).toHaveLength(2);
    expect(readCellStyle(xlsx, 'A1').font).not.toContain('<b/>');
    expect(readCellStyle(xlsx, 'A2').font).toContain('<b/>');
    expect(readXlsxPart(xlsx, 'xl/featurePropertyBag/featurePropertyBag.xml')).toContain(
      '<bag type="Checkbox"/>',
    );
  });

  test.each([
    ['constant memory', (workbook) => workbook.addWorksheetWithConstantMemory()],
    ['low memory', (workbook) => workbook.addWorksheetWithLowMemory()],
  ])('insertCheckbox works in %s mode', (_mode, add) => {
    const workbook = new Workbook();
    add(workbook).insertCheckbox(0, 0, true).insertCheckbox(1, 0, false);

    expect(savedSheet(workbook)).toContain(
      '<row r="1"><c r="A1" s="1" t="b"><v>1</v></c></row>' +
        '<row r="2"><c r="A2" s="1" t="b"><v>0</v></c></row>',
    );
    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/styles.xml')).toContain(
      '<xfpb:xfComplement i="0"/>',
    );
  });
});

describe('Columns, rows and names', () => {
  test('sets column widths in characters', () => {
    const sheet = sheetXml((worksheet) => {
      worksheet.setColumnWidth(0, 20);
      worksheet.setColumnWidth(1, 15.5);
    });
    expect(sheet).toContain(
      '<cols><col min="1" max="1" width="20.7109375" customWidth="1"/>' +
        '<col min="2" max="2" width="16.28515625" customWidth="1"/></cols>',
    );
  });

  test('sets row heights in points', () => {
    const sheet = sheetXml((worksheet) => {
      worksheet.setRowHeight(0, 30);
      worksheet.setRowHeight(1, 25.5);
    });
    expect(sheet).toContain(
      '<row r="1" ht="30" customHeight="1"/><row r="2" ht="25.5" customHeight="1"/>',
    );
  });

  test('sets the default row height in points', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();

    worksheet.setDefaultRowHeight(22.5);

    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml')).toContain(
      '<sheetFormatPr defaultRowHeight="22.5" customHeight="1"/>',
    );
  });

  test('renames the worksheet', () => {
    const xlsx = save((worksheet) => worksheet.setName('New Name'));
    expect(readXlsxPart(xlsx, 'xl/workbook.xml')).toContain('<sheet name="New Name" sheetId="1"');
  });
});

describe('Worksheet name', () => {
  test('name returns the default, the given and the changed name', () => {
    const workbook = new Workbook();
    expect(workbook.addWorksheet().name()).toBe('Sheet1');
    expect(workbook.addWorksheetWithConstantMemory('Дані').name()).toBe('Дані');
    expect(workbook.addWorksheetWithLowMemory().setName('A & B').name()).toBe('A & B');
  });

  test('a rejected name is not kept', () => {
    const worksheet = new Workbook().addWorksheet('Data');
    expect(() => worksheet.setName('a/b')).toThrow('Failed to set worksheet name');
    expect(worksheet.name()).toBe('Data');
  });
});

describe('Page breaks and order', () => {
  test('sorts the breaks, and replaces earlier ones', () => {
    const sheet = sheetXml((worksheet) =>
      worksheet
        .setPageBreaks([7])
        .setPageBreaks([40, 1_048_575, 20, 40, 1])
        .setVerticalPageBreaks([7])
        .setVerticalPageBreaks([16_383, 5]),
    );

    expect(sheet).toContain(
      '<rowBreaks count="4" manualBreakCount="4"><brk id="1" max="16383" man="1"/>' +
        '<brk id="20" max="16383" man="1"/><brk id="40" max="16383" man="1"/>' +
        '<brk id="1048575" max="16383" man="1"/></rowBreaks>' +
        '<colBreaks count="2" manualBreakCount="2"><brk id="5" max="1048575" man="1"/>' +
        '<brk id="16383" max="1048575" man="1"/></colBreaks>',
    );
  });

  // rust_xlsxwriter ignores an empty list and 0, and panics for a list of only 0.
  test.each([
    ['an empty list', [], 'Page breaks must have at least one break'],
    ['only 0', [0], 'got 0'],
    ['0', [0, 5], 'got 0'],
    ['a negative number', [-1], 'got -1'],
    ['a fraction', [1.5], 'got 1.5'],
    ['NaN', [Number.NaN], 'got NaN'],
    ['a number that wraps around as u32', [2 ** 32 + 5], 'got 4294967301'],
    ['a number past the limit', [1_048_576], 'got 1048576'],
  ])('%s is InvalidArg, and keeps earlier breaks', (_case, breaks, message) => {
    const error = expect.objectContaining({
      code: 'InvalidArg',
      message: expect.stringContaining(message),
    });
    const sheet = sheetXml((worksheet) => {
      worksheet.setPageBreaks([3]).setVerticalPageBreaks([4]);
      expect(() => worksheet.setPageBreaks(breaks)).toThrow(error);
      expect(() => worksheet.setVerticalPageBreaks(breaks)).toThrow(error);
    });
    expect(sheet).toContain('<rowBreaks count="1" manualBreakCount="1"><brk id="3" ');
    expect(sheet).toContain('<colBreaks count="1" manualBreakCount="1"><brk id="4" ');
  });

  test('a vertical break past the last column is InvalidArg', () => {
    expect(() => new Workbook().addWorksheet().setVerticalPageBreaks([16_384])).toThrow(
      'Page breaks must be whole numbers from 1 to 16383, got 16384',
    );
  });

  test('takes at most 1023 breaks', () => {
    const breaks = Array.from({ length: 1024 }, (_, index) => index + 1);
    const worksheet = new Workbook().addWorksheet().setPageBreaks(breaks.slice(1));
    expect(() => worksheet.setPageBreaks(breaks)).toThrow('allowed by Excel is 1023');
    expect(() => worksheet.setVerticalPageBreaks(breaks)).toThrow('allowed by Excel is 1023');
  });

  test('sets the page order', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet().setPageOrder(false);
    expect(savedSheet(workbook)).toContain('<pageSetup pageOrder="overThenDown" ');

    worksheet.setPageOrder(true);
    expect(savedSheet(workbook)).not.toContain('pageOrder');
  });
});

describe('Page setup', () => {
  test('sets the orientation', () => {
    expect(sheetXml((worksheet) => worksheet.setLandscape())).toMatch(
      /<pageSetup [^>]*orientation="landscape"/,
    );
    expect(sheetXml((worksheet) => worksheet.setLandscape().setPortrait())).toMatch(
      /<pageSetup [^>]*orientation="portrait"/,
    );
  });

  test('sets the margins, and keeps the default of a negative one', () => {
    expect(sheetXml((worksheet) => worksheet.setMargins(1, 1.1, 1.5, 1.6, 0.5, -1))).toContain(
      '<pageMargins left="1" right="1.1" top="1.5" bottom="1.6" header="0.5" footer="0.3"/>',
    );
  });

  test.each([
    ['setPaperSize', (worksheet) => worksheet.setPaperSize(9), 'paperSize="9"'],
    ['setPrintScale', (worksheet) => worksheet.setPrintScale(75), 'scale="75"'],
    [
      'setPrintFirstPageNumber',
      (worksheet) => worksheet.setPrintFirstPageNumber(5),
      'firstPageNumber="5" orientation="portrait" useFirstPageNumber="1"',
    ],
    [
      'setPrintBlackAndWhite',
      (worksheet) => worksheet.setPrintBlackAndWhite(true),
      'blackAndWhite="1"',
    ],
    ['setPrintDraft', (worksheet) => worksheet.setPrintDraft(true), 'draft="1"'],
  ])('%s sets its page setup attribute', (_method, setUp, attribute) => {
    expect(/<pageSetup [^>]*>/.exec(sheetXml(setUp))[0]).toContain(` ${attribute} `);
  });

  test.each([
    ['setPrintGridlines', (worksheet, on) => worksheet.setPrintGridlines(on), 'gridLines'],
    ['setPrintHeadings', (worksheet, on) => worksheet.setPrintHeadings(on), 'headings'],
    [
      'setPrintCenterHorizontally',
      (worksheet, on) => worksheet.setPrintCenterHorizontally(on),
      'horizontalCentered',
    ],
    [
      'setPrintCenterVertically',
      (worksheet, on) => worksheet.setPrintCenterVertically(on),
      'verticalCentered',
    ],
  ])('%s turns its print option on and off', (_method, set, attribute) => {
    expect(sheetXml((worksheet) => set(worksheet, true))).toContain(
      `<printOptions ${attribute}="1"/>`,
    );
    expect(sheetXml((worksheet) => set(worksheet, false))).not.toContain('<printOptions');
  });

  test('fits the printout to pages, which replaces the print scale', () => {
    const sheet = sheetXml((worksheet) => worksheet.setPrintScale(75).setPrintFitToPages(2, 0));
    expect(sheet).toContain('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
    expect(sheet).toMatch(/<pageSetup fitToWidth="2" fitToHeight="0" /);
    expect(sheet).not.toContain('scale=');
  });

  test('writes the header and the footer', () => {
    const sheet = sheetXml((worksheet) => {
      worksheet.setHeader('&LA & B');
      worksheet.setFooter('&CPage &P of &N');
    });
    expect(sheet).toContain(
      '<headerFooter><oddHeader>&amp;LA &amp; B</oddHeader>' +
        '<oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>',
    );
  });

  test('sets how the header and footer follow the page', () => {
    expect(
      sheetXml((worksheet) => worksheet.setHeader('H').setHeaderFooterScaleWithDoc(false)),
    ).toContain('<headerFooter scaleWithDoc="0">');
    expect(
      sheetXml((worksheet) => worksheet.setHeader('H').setHeaderFooterAlignWithPage(false)),
    ).toContain('<headerFooter alignWithMargins="0">');
    expect(
      sheetXml((worksheet) =>
        worksheet
          .setHeader('H')
          .setHeaderFooterScaleWithDoc(true)
          .setHeaderFooterAlignWithPage(true),
      ),
    ).toContain('<headerFooter><oddHeader>');
  });

  test('defines the print area and the repeated rows and columns', () => {
    const xlsx = save((worksheet) => {
      worksheet.setPrintArea(0, 0, 9, 4);
      worksheet.setRepeatRows(0, 1);
      worksheet.setRepeatColumns(0, 2);
    });
    const workbookXml = readXlsxPart(xlsx, 'xl/workbook.xml');
    expect(workbookXml).toContain(
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$E$10</definedName>',
    );
    expect(workbookXml).toContain(
      '<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$C,Data!$1:$2</definedName>',
    );
  });
});

describe('Worksheet view', () => {
  test('sets the zoom', () => {
    expect(sheetXml((worksheet) => worksheet.setZoom(150))).toContain(
      'zoomScale="150" zoomScaleNormal="150"',
    );
  });

  test('selects a range with its first cell active, in either direction', () => {
    expect(sheetXml((worksheet) => worksheet.setSelection(0, 0, 5, 5))).toContain(
      '<selection activeCell="A1" sqref="A1:F6"/>',
    );
    expect(sheetXml((worksheet) => worksheet.setSelection(5, 5, 0, 0))).toContain(
      '<selection activeCell="F6" sqref="A1:F6"/>',
    );
  });

  test('sets the top left cell', () => {
    expect(sheetXml((worksheet) => worksheet.setTopLeftCell(10, 1))).toMatch(
      /<sheetView [^>]*topLeftCell="B11"/,
    );
  });

  test('freezes rows and columns', () => {
    expect(sheetXml((worksheet) => worksheet.setFreezePanes(1, 2))).toContain(
      '<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>',
    );
  });

  test('scrolls frozen panes to the top cell, until panes are frozen anew', () => {
    expect(sheetXml(freezeAndScroll)).toContain(
      '<pane xSplit="1" ySplit="2" topLeftCell="D20" activePane="bottomRight" state="frozen"/>',
    );
    expect(sheetXml((worksheet) => freezeAndScroll(worksheet).setFreezePanes(25, 0))).toContain(
      '<pane ySplit="25" topLeftCell="A26" ',
    );
  });

  test.each([
    ['without frozen panes', (ws) => ws, 'GenericFailure', 'call setFreezePanes() first'],
    [
      'after unfreezing panes',
      (ws) => ws.setFreezePanes(1, 0).setFreezePanes(0, 0),
      'GenericFailure',
      'call setFreezePanes() first',
    ],
    [
      'in a frozen row',
      (ws) => ws.setFreezePanes(6, 0),
      'InvalidArg',
      'The top cell at row 5, col 2 is in the frozen area: the scrolling area starts at row 6, col 0',
    ],
    ['in a frozen column', (ws) => ws.setFreezePanes(0, 3), 'InvalidArg', 'in the frozen area'],
  ])('setFreezePanesTopCell throws %s', (_case, freeze, code, message) => {
    const worksheet = freeze(new Workbook().addWorksheet());
    expect(() => worksheet.setFreezePanesTopCell(5, 2)).toThrow(
      expect.objectContaining({ code, message: expect.stringContaining(message) }),
    );
  });

  test('sets the view, to which the zoom applies', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet().setZoom(50).setViewPageLayout();
    expect(savedSheet(workbook)).toContain(
      'view="pageLayout" zoomScale="50" zoomScalePageLayoutView="50"',
    );

    worksheet.setViewPageBreakPreview();
    expect(savedSheet(workbook)).toContain(
      'view="pageBreakPreview" zoomScale="50" zoomScaleSheetLayoutView="50"',
    );

    worksheet.setViewNormal();
    expect(savedSheet(workbook)).toContain(
      '<sheetView tabSelected="1" zoomScale="50" zoomScaleNormal="50" ',
    );
  });

  test('shows the worksheet from right to left', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet().setRightToLeft(true);
    expect(savedSheet(workbook)).toContain('<sheetView rightToLeft="1" ');

    worksheet.setRightToLeft(false);
    expect(savedSheet(workbook)).not.toContain('rightToLeft');
  });

  test('sets the tab color', () => {
    expect(sheetXml((worksheet) => worksheet.setTabColor('#FF9900'))).toContain(
      '<sheetPr><tabColor rgb="FFFF9900"/></sheetPr>',
    );
  });

  test('hides the worksheet and shows it again', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Visible');
    const worksheet = workbook.addWorksheet('Hidden');
    const sheetTag = () =>
      /<sheet name="Hidden"[^>]*>/.exec(
        readXlsxPart(workbook.saveToBuffer(), 'xl/workbook.xml'),
      )[0];

    worksheet.setHidden(true);
    expect(sheetTag()).toContain('state="hidden"');
    worksheet.setHidden(false);
    expect(sheetTag()).not.toContain('state=');
  });

  test('adds an autofilter', () => {
    const xlsx = save((worksheet) => worksheet.autofilter(0, 0, 5, 2));
    expect(readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml')).toContain('<autoFilter ref="A1:C6"/>');
    expect(readXlsxPart(xlsx, 'xl/workbook.xml')).toContain(
      '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$6</definedName>',
    );
  });
});

describe('Worksheet tabs', () => {
  const visible = ['visible', 'visible', 'visible'];

  test('opens the workbook with the tabs that were set', () => {
    const workbook = new Workbook();
    workbook.addWorksheet().setVeryHidden(true);
    workbook.addWorksheet().setFirstTab(true);
    workbook.addWorksheet().setActive(true);
    workbook.addWorksheet().setSelected(true);

    const xml = readXlsxPart(workbook.saveToBuffer(), 'xl/workbook.xml');
    expect(xml).toContain('firstSheet="1" activeTab="2"/>');
    expect(xml).toContain('<sheet name="Sheet1" sheetId="1" state="veryHidden" ');
    expect(
      [1, 2, 3, 4].filter((number) => savedSheet(workbook, number).includes('tabSelected="1"')),
    ).toEqual([3, 4]);
  });

  test.each([
    ['the first worksheet is active by default', () => {}, { active: 0, selected: [0] }],
    ['setActive', (_a, b) => b.setActive(true), { active: 1, selected: [1] }],
    [
      'setActive(false) leaves the worksheet selected',
      (_a, b) => b.setActive(true).setActive(false),
      { active: 0, selected: [0, 1] },
    ],
    [
      'of two active worksheets the last one counts and both are selected',
      (_a, b, c) => [c.setActive(true), b.setActive(true)],
      { active: 2, selected: [1, 2] },
    ],
    ['setSelected', (_a, _b, c) => c.setSelected(true), { active: 0, selected: [0, 2] }],
    [
      'setSelected(false)',
      (_a, _b, c) => c.setSelected(true).setSelected(false),
      { active: 0, selected: [0] },
    ],
    [
      'the active worksheet stays selected',
      (_a, b) => b.setActive(true).setSelected(false),
      { active: 1, selected: [1] },
    ],
    ['setFirstTab', (_a, _b, c) => c.setFirstTab(true), { first: 2 }],
    ['setFirstTab(false)', (_a, _b, c) => c.setFirstTab(true).setFirstTab(false), { first: 0 }],
    [
      'setVeryHidden',
      (_a, b) => b.setVeryHidden(true),
      { states: ['visible', 'veryHidden', 'visible'] },
    ],
    ['setVeryHidden(false)', (_a, b) => b.setVeryHidden(true).setVeryHidden(false), {}],
    [
      'hiding deselects the worksheet and makes it inactive',
      (_a, b) => b.setActive(true).setVeryHidden(true),
      { active: 0, selected: [0], states: ['visible', 'veryHidden', 'visible'] },
    ],
    [
      'setActive shows a hidden worksheet',
      (_a, b) => b.setVeryHidden(true).setActive(true),
      { active: 1, selected: [1] },
    ],
    [
      'setSelected shows a hidden worksheet',
      (_a, b) => b.setHidden(true).setSelected(true),
      { selected: [0, 1] },
    ],
    [
      'setFirstTab shows a hidden worksheet',
      (_a, b) => b.setVeryHidden(true).setFirstTab(true),
      { first: 1 },
    ],
    ['the first worksheet stays visible while it is active', (a) => a.setVeryHidden(true), {}],
    [
      'the first worksheet can be hidden when another is active',
      (a, b) => [a.setVeryHidden(true), b.setActive(true)],
      { active: 1, selected: [1], states: ['veryHidden', 'visible', 'visible'] },
    ],
  ])('%s', (_case, set, expected) => {
    expect(tabs(set)).toEqual({
      active: 0,
      first: 0,
      selected: [0],
      states: visible,
      ...expected,
    });
  });
});

describe('Compatibility', () => {
  test('sets the VBA name', () => {
    const workbook = new Workbook();
    workbook.addWorksheet().setVbaName('My_Sheet1');
    expect(savedSheet(workbook)).toContain('<sheetPr codeName="My_Sheet1"/>');
  });

  test('writes the x14ac attributes', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet().write(0, 0, 'a').useX14Extensions(true);
    const sheet = savedSheet(workbook);
    expect(sheet).toContain('mc:Ignorable="x14ac"');
    expect(sheet).toMatch(/<sheetFormatPr [^>]*x14ac:dyDescent="0.25"/);
    expect(sheet).toMatch(/<row r="1" [^>]*x14ac:dyDescent="0.25"/);

    worksheet.useX14Extensions(false);
    expect(savedSheet(workbook)).not.toContain('x14ac');
  });
});

describe('Protection', () => {
  test('unprotectRange lets users edit ranges, with an optional name and password', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .protect()
      .unprotectRange(1, 1, 2, 2)
      .unprotectRange(1, 5, 1, 5, { name: 'A & B', password: 'abc' })
      .unprotectRange(3, 3, 3, 3, { password: 'abc' })
      .unprotectRange(4, 3, 4, 3, { name: 'Last' });
    const sheet = savedSheet(workbook);

    expect(sheet).toMatch(/<sheetProtection [^>]*\/><protectedRanges>/);
    expect(sheet).toContain(
      '<protectedRanges><protectedRange sqref="B2:C3" name="Range1"/>' +
        '<protectedRange password="CC1A" sqref="F2" name="A &amp; B"/>' +
        '<protectedRange password="CC1A" sqref="D4" name="Range3"/>' +
        '<protectedRange sqref="D5" name="Last"/></protectedRanges>',
    );
  });

  test.each([
    [
      'protect',
      (worksheet) => worksheet.protect(),
      '<sheetProtection sheet="1" objects="1" scenarios="1"/>',
    ],
    [
      'protectWithPassword',
      (worksheet) => worksheet.protectWithPassword('secret123'),
      '<sheetProtection password="9628" sheet="1" objects="1" scenarios="1"/>',
    ],
    [
      'protectWithOptions',
      (worksheet) =>
        worksheet.protectWithOptions(
          new ProtectionOptions().setInsertRows(true).setSelectLockedCells(false),
        ),
      '<sheetProtection sheet="1" objects="1" scenarios="1" insertRows="0" selectLockedCells="1"/>',
    ],
  ])('%s protects the worksheet', (_method, protect, xml) => {
    expect(sheetXml(protect)).toContain(xml);
  });
});

/** The `from` or `to` anchor of a drawing, as [column, x offset, row, y offset]. */
function drawingAnchor(drawing, tag) {
  const anchor = new RegExp(`<xdr:${tag}>(.*?)</xdr:${tag}>`).exec(drawing)[1];
  return [...anchor.matchAll(/>(\d+)</g)].map(([, value]) => Number(value));
}

// Offsets are written in EMU, 9525 to a pixel.
describe('Inserted objects', () => {
  test.each([
    ['insertChart', (worksheet) => worksheet.insertChart(2, 3, chart()), 'c:chart'],
    ['insertImage', (worksheet) => worksheet.insertImage(2, 3, image()), 'xdr:pic'],
    ['insertShape', (worksheet) => worksheet.insertShape(2, 3, Shape.textbox()), 'xdr:sp'],
  ])('%s anchors the object at the cell', (_method, insert, element) => {
    const drawing = readXlsxPart(save(insert), DRAWING);
    expect(drawingAnchor(drawing, 'from')).toEqual([3, 0, 2, 0]);
    expect(drawing).toContain(`<${element}`);
  });

  test.each([
    [
      'insertChartWithOffset',
      (worksheet) => worksheet.insertChartWithOffset(2, 3, chart(), 10, 5),
      'c:chart',
    ],
    [
      'insertImageWithOffset',
      (worksheet) => worksheet.insertImageWithOffset(2, 3, image(), 10, 5),
      'xdr:pic',
    ],
    [
      'insertShapeWithOffset',
      (worksheet) => worksheet.insertShapeWithOffset(2, 3, Shape.textbox(), 10, 5),
      'xdr:sp',
    ],
  ])('%s moves the object from the cell corner', (_method, insert, element) => {
    const drawing = readXlsxPart(save(insert), DRAWING);
    expect(drawingAnchor(drawing, 'from')).toEqual([3, 95250, 2, 47625]);
    expect(drawing).toContain(`<${element}`);
  });

  test('buttons are anchored at the cell, with an optional offset', () => {
    expect(
      readXlsxPart(
        save((worksheet) => worksheet.insertButton(2, 3, new Button())),
        VML,
      ),
    ).toContain('<x:Anchor>3, 0, 2, 0, 4, 0, 3, 0</x:Anchor>');
    expect(
      readXlsxPart(
        save((worksheet) => worksheet.insertButtonWithOffset(2, 3, new Button(), 10, 5)),
        VML,
      ),
    ).toContain('<x:Anchor>3, 10, 2, 5, 4, 10, 3, 5</x:Anchor>');
  });

  // The cell is 64 x 20 pixels and the image is square.
  test.each([
    ['keeps the aspect ratio by default', undefined, [3, 190500, 3, 0]],
    ['keeps the aspect ratio', true, [3, 190500, 3, 0]],
    ['fills the cell', false, [4, 0, 3, 0]],
  ])('insertImageFitToCell %s', (_title, keepAspectRatio, to) => {
    const drawing = readXlsxPart(
      save((worksheet) => worksheet.insertImageFitToCell(2, 3, image(), keepAspectRatio)),
      DRAWING,
    );
    expect(drawingAnchor(drawing, 'from')).toEqual([3, 0, 2, 0]);
    expect(drawingAnchor(drawing, 'to')).toEqual(to);
  });

  test('insertNote attaches the note to the cell, by the default author', () => {
    const comments = readXlsxPart(
      save((worksheet) => {
        worksheet.setDefaultNoteAuthor('Ann');
        worksheet.insertNote(2, 3, new Note('Check this'));
      }),
      'xl/comments1.xml',
    );
    expect(comments).toContain('<authors><author>Ann</author></authors>');
    expect(comments).toContain('<comment ref="D3" authorId="0">');
    expect(comments).toContain('Check this</t>');
  });

  test.each([
    [true, [true, false, true]],
    [false, [false, false, true]],
  ])('showAllNotes(%s) keeps the visibility that notes have of their own', (enable, shown) => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .insertNote(0, 0, new Note('default'))
      .insertNote(1, 0, new Note('hidden').setVisible(false))
      .insertNote(2, 0, new Note('visible').setVisible(true))
      .showAllNotes(enable);

    const notes = readXlsxPart(workbook.saveToBuffer(), VML).match(/<v:shape .*?<\/v:shape>/gs);
    expect(notes.map((note) => note.includes('<x:Visible'))).toEqual(shown);
  });

  test('addTable writes the table and its headers', () => {
    const xlsx = save((worksheet) => worksheet.addTable(0, 1, 3, 2, new Table()));
    expect(readXlsxPart(xlsx, 'xl/tables/table1.xml')).toContain(
      'ref="B1:C4" totalsRowShown="0"><autoFilter ref="B1:C4"/>',
    );
    expect(readXlsxPart(xlsx, 'xl/sharedStrings.xml')).toContain(
      '<si><t>Column1</t></si><si><t>Column2</t></si>',
    );
  });

  test('addDataValidation validates the range', () => {
    const validation = new DataValidation().allowListStrings(['a', 'b']);
    expect(sheetXml((worksheet) => worksheet.addDataValidation(0, 1, 4, 2, validation))).toMatch(
      /<dataValidation type="list" [^>]*sqref="B1:C5"><formula1>"a,b"<\/formula1>/,
    );
  });
});

const list = () => new DataValidation().allowListStrings(['a']);
const sparkline = (range) => new Sparkline().setRange(range);

describe('Numbers that Excel does not have', () => {
  test.each([
    ['writeNumber', (ws) => ws.writeNumber(0, 16_384, 1), LIMITS],
    ['writeBoolean', (ws) => ws.writeBoolean(1_048_576, 0, true), LIMITS],
    ['writeBlank', (ws) => ws.writeBlank(1_048_576, 0, bold()), LIMITS],
    ['writeFormula', (ws) => ws.writeFormula(1_048_576, 0, '=A1'), LIMITS],
    ['writeDynamicFormula', (ws) => ws.writeDynamicFormula(1_048_576, 0, '=A1'), LIMITS],
    ['writeArrayFormula', (ws) => ws.writeArrayFormula(1, 0, 0, 0, '=A1'), ORDER],
    ['setColumnWidth', (ws) => ws.setColumnWidth(16_384, 20), LIMITS],
    ['setRowHeight', (ws) => ws.setRowHeight(1_048_576, 20), LIMITS],
    ['a small setPrintScale', (ws) => ws.setPrintScale(9), 'from 10 to 400, got 9'],
    ['a large setPrintScale', (ws) => ws.setPrintScale(401), 'from 10 to 400, got 401'],
    ['setDefaultRowHeight', (ws) => ws.setDefaultRowHeight(0), 'from 0.375 to 15728640, got 0'],
    ['setFreezePanes', (ws) => ws.setFreezePanes(1_048_576, 0), LIMITS],
    [
      'setFreezePanesTopCell',
      (ws) => ws.setFreezePanes(1, 0).setFreezePanesTopCell(1_048_576, 0),
      LIMITS,
    ],
    ['insertCheckbox', (ws) => ws.insertCheckbox(1_048_576, 0, true), LIMITS],
    ['unprotectRange', (ws) => ws.unprotectRange(2, 0, 1, 0), ORDER],
    ['setTopLeftCell', (ws) => ws.setTopLeftCell(0, 16_384), LIMITS],
    ['setSelection', (ws) => ws.setSelection(0, 0, 1_048_576, 0), LIMITS],
    ['setPrintArea', (ws) => ws.setPrintArea(2, 0, 1, 0), ORDER],
    ['setRepeatRows', (ws) => ws.setRepeatRows(2, 1), ORDER],
    ['setRepeatColumns', (ws) => ws.setRepeatColumns(2, 1), ORDER],
    ['autofilter', (ws) => ws.autofilter(2, 0, 1, 0), ORDER],
    ['insertImage', (ws) => ws.insertImage(1_048_576, 0, image()), LIMITS],
    ['insertImageFitToCell', (ws) => ws.insertImageFitToCell(0, 16_384, image()), LIMITS],
    ['insertShape', (ws) => ws.insertShape(0, 16_384, Shape.textbox()), LIMITS],
    ['insertButton', (ws) => ws.insertButton(0, 16_384, new Button()), LIMITS],
    ['addDataValidation', (ws) => ws.addDataValidation(3, 0, 0, 0, list()), ORDER],
  ])('%s throws', (_method, call, message) => {
    expect(() => call(new Workbook().addWorksheet())).toThrow(
      expect.objectContaining({
        code: 'InvalidArg',
        message: expect.stringContaining(message),
      }),
    );
  });
});

describe('Arguments that rust_xlsxwriter rejects', () => {
  test.each([
    ['writeString', (ws) => ws.writeString(0, 0, 'x'.repeat(32_768)), '32,767 characters'],
    ['an empty setVbaName', (ws) => ws.setVbaName(''), 'VBA name cannot be blank'],
    ['a long setVbaName', (ws) => ws.setVbaName('x'.repeat(32)), 'limit of 31 characters'],
    ['setVbaName with a space', (ws) => ws.setVbaName('a b'), 'non-word character'],
    ['setVbaName with a first digit', (ws) => ws.setVbaName('1a'), 'start with letter'],
    ['a single cell mergeRange', (ws) => ws.mergeRange(0, 0, 0, 0, 'x'), 'cannot be a single cell'],
    [
      'an overlapping mergeRange',
      (ws) => ws.mergeRange(0, 0, 1, 1, 'x').mergeRange(1, 1, 2, 2, 'y'),
      'overlaps with previous merge range',
    ],
    ['insertChart', (ws) => ws.insertChart(0, 0, new Chart('bar')), 'at least one series'],
    ['insertNote', (ws) => ws.insertNote(0, 0, new Note('x'.repeat(32_767))), '32,767 characters'],
    ['a one-row addTable', (ws) => ws.addTable(0, 0, 0, 3, new Table()), 'at least one row'],
    [
      'an overlapping addTable',
      (ws) => ws.addTable(0, 0, 3, 3, new Table()).addTable(2, 2, 5, 5, new Table()),
      'overlaps with previous table range',
    ],
    ['addSparkline without a range', (ws) => ws.addSparkline(0, 0, new Sparkline()), 'not set'],
    ['a 2D addSparkline', (ws) => ws.addSparkline(0, 0, sparkline('A1:B2')), 'must be a 1D range'],
    [
      'a 1D addSparklineGroup',
      (ws) => ws.addSparklineGroup(0, 5, 1, 5, sparkline('A1:E1')),
      'must be a 2D range',
    ],
  ])('%s throws', (_method, call, message) => {
    expect(() => call(new Workbook().addWorksheet())).toThrow(
      expect.objectContaining({
        code: 'GenericFailure',
        message: expect.stringContaining(message),
      }),
    );
  });

  // rust_xlsxwriter prints a warning for these, or nothing, and keeps the value it had.
  test.each([
    ['a header', (ws) => ws.setHeader('x'.repeat(256)), '<oddHeader>'],
    ['a footer', (ws) => ws.setFooter('x'.repeat(256)), '<oddFooter>'],
  ])("%s outside Excel's limits is ignored", (_value, set, xml) => {
    expect(sheetXml(set)).not.toContain(xml);
  });
});
