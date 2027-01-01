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

const LIMITS = "Row or column exceeds Excel's allowed limits";
const ORDER = 'First row or column in range is greater than last row or column';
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

describe('Protection', () => {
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

describe('Arguments that rust_xlsxwriter rejects', () => {
  test.each([
    ['writeString', (ws) => ws.writeString(0, 0, 'x'.repeat(32_768)), '32,767 characters'],
    ['writeNumber', (ws) => ws.writeNumber(0, 16_384, 1), LIMITS],
    ['writeBoolean', (ws) => ws.writeBoolean(1_048_576, 0, true), LIMITS],
    ['writeBlank', (ws) => ws.writeBlank(1_048_576, 0, bold()), LIMITS],
    ['writeFormula', (ws) => ws.writeFormula(1_048_576, 0, '=A1'), LIMITS],
    ['writeDynamicFormula', (ws) => ws.writeDynamicFormula(1_048_576, 0, '=A1'), LIMITS],
    ['writeArrayFormula', (ws) => ws.writeArrayFormula(1, 0, 0, 0, '=A1'), ORDER],
    ['setColumnWidth', (ws) => ws.setColumnWidth(16_384, 20), LIMITS],
    ['setRowHeight', (ws) => ws.setRowHeight(1_048_576, 20), LIMITS],
    ['setFreezePanes', (ws) => ws.setFreezePanes(1_048_576, 0), LIMITS],
    ['setTopLeftCell', (ws) => ws.setTopLeftCell(0, 16_384), LIMITS],
    ['setSelection', (ws) => ws.setSelection(0, 0, 1_048_576, 0), LIMITS],
    ['setPrintArea', (ws) => ws.setPrintArea(2, 0, 1, 0), ORDER],
    ['setRepeatRows', (ws) => ws.setRepeatRows(2, 1), ORDER],
    ['setRepeatColumns', (ws) => ws.setRepeatColumns(2, 1), ORDER],
    ['autofilter', (ws) => ws.autofilter(2, 0, 1, 0), ORDER],
    ['a single cell mergeRange', (ws) => ws.mergeRange(0, 0, 0, 0, 'x'), 'cannot be a single cell'],
    [
      'an overlapping mergeRange',
      (ws) => ws.mergeRange(0, 0, 1, 1, 'x').mergeRange(1, 1, 2, 2, 'y'),
      'overlaps with previous merge range',
    ],
    ['insertChart', (ws) => ws.insertChart(0, 0, new Chart('bar')), 'at least one series'],
    ['insertImage', (ws) => ws.insertImage(1_048_576, 0, image()), LIMITS],
    ['insertImageFitToCell', (ws) => ws.insertImageFitToCell(0, 16_384, image()), LIMITS],
    ['insertShape', (ws) => ws.insertShape(0, 16_384, Shape.textbox()), LIMITS],
    ['insertButton', (ws) => ws.insertButton(0, 16_384, new Button()), LIMITS],
    ['insertNote', (ws) => ws.insertNote(0, 0, new Note('x'.repeat(32_767))), '32,767 characters'],
    ['addDataValidation', (ws) => ws.addDataValidation(3, 0, 0, 0, list()), ORDER],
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
    ['a print scale', (ws) => ws.setPrintScale(9).setPrintScale(401), 'scale='],
    ['a header', (ws) => ws.setHeader('x'.repeat(256)), '<oddHeader>'],
    ['a footer', (ws) => ws.setFooter('x'.repeat(256)), '<oddFooter>'],
    ['a default row height', (ws) => ws.setDefaultRowHeight(0), 'customHeight'],
  ])("%s outside Excel's limits is ignored", (_value, set, xml) => {
    expect(sheetXml(set)).not.toContain(xml);
  });
});
