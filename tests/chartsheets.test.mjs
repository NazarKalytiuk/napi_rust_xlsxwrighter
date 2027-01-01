/**
 * Tests for chartsheets and for getting sheets from the workbook
 */

import path from 'node:path';
import { describe, expect, test } from 'vitest';
import {
  Chart,
  Chartsheet,
  ChartSeries,
  FilterCondition,
  Image,
  PivotTable,
  ProtectionOptions,
  Workbook,
  Worksheet,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

const chart = (type = 'column') =>
  new Chart(type).pushSeries(new ChartSeries().setValues('Data!$A$1:$A$3'));

/** A workbook with the data of `chart()` on its first worksheet. */
function workbookWithData(add = (workbook) => workbook.addWorksheet('Data')) {
  const workbook = new Workbook();
  add(workbook).writeColumn(0, 0, [1, 2, 3]);
  return workbook;
}

/** The chartsheet XML of a workbook with one chartsheet. */
function chartsheetXml(change) {
  const workbook = workbookWithData();
  change(workbook.addChartsheet().insertChart(chart()));
  return readXlsxPart(workbook.saveToBuffer(), 'xl/chartsheets/sheet1.xml');
}

const protection = (change) => /<sheetProtection[^>]*>/.exec(chartsheetXml(change))[0];

const pivotTable = () => new PivotTable().setDataSource('Data!A1:B3').addRowField('Item');

const sheetNames = (xlsx) =>
  [...readXlsxPart(xlsx, 'xl/workbook.xml').matchAll(/<sheet name="([^"]*)"/g)].map(
    ([, name]) => name,
  );

describe('Workbook.addChartsheet', () => {
  test.each([
    ['standard', (workbook) => workbook.addWorksheet('Data')],
    ['constant memory', (workbook) => workbook.addWorksheetWithConstantMemory('Data')],
    ['low memory', (workbook) => workbook.addWorksheetWithLowMemory('Data')],
  ])('writes a chartsheet between other sheets, with data from a %s worksheet', (_mode, add) => {
    const workbook = workbookWithData(add);
    const chartsheet = workbook.addChartsheet('Sales chart');
    expect(chartsheet).toBeInstanceOf(Chartsheet);
    expect(chartsheet.insertChart(chart())).toBe(chartsheet);
    workbook.addWorksheet('Notes').write(0, 0, 'after the chartsheet');
    workbook.addChartsheet().insertChart(chart('line'));

    workbook.saveToBuffer();
    const xlsx = workbook.saveToBuffer();
    expect(sheetNames(xlsx)).toEqual(['Data', 'Sales chart', 'Notes', 'Chart2']);
    const rels = readXlsxPart(xlsx, 'xl/_rels/workbook.xml.rels');
    expect([...rels.matchAll(/Target="((?:work|chart)sheets\/[^"]*)"/g)].map(([, t]) => t)).toEqual(
      [
        'worksheets/sheet1.xml',
        'chartsheets/sheet1.xml',
        'worksheets/sheet2.xml',
        'chartsheets/sheet2.xml',
      ],
    );
    const types = readXlsxPart(xlsx, '[Content_Types].xml');
    for (const number of [1, 2]) {
      expect(types).toContain(
        `<Override PartName="/xl/chartsheets/sheet${number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>`,
      );
    }
    expect(readXlsxPart(xlsx, 'xl/chartsheets/sheet1.xml')).toMatch(
      /^<\?xml.*?\?>\s*<chartsheet .*<drawing r:id="rId1"\/><\/chartsheet>$/s,
    );
    expect(readXlsxPart(xlsx, 'xl/drawings/drawing1.xml')).toContain('<xdr:absoluteAnchor>');
    expect(readXlsxPart(xlsx, 'xl/charts/chart1.xml')).toContain('<c:f>Data!$A$1:$A$3</c:f>');
    expect(readXlsxPart(xlsx, 'xl/charts/chart2.xml')).toContain('<c:lineChart>');
  });

  test('names chartsheets Chart1, Chart2, etc.', () => {
    const workbook = workbookWithData();
    expect([workbook.addChartsheet(), workbook.addChartsheet()].map((s) => s.name())).toEqual([
      'Chart1',
      'Chart2',
    ]);
  });

  test.each([
    ['', 'cannot be blank'],
    ['a/b', 'invalid characters'],
    ['x'.repeat(32), 'exceeds'],
    ["'quoted", 'apostrophe'],
  ])('rejects the name %j and adds no sheet', (name, message) => {
    const workbook = workbookWithData();
    expect(() => workbook.addChartsheet(name)).toThrow(invalidArg(message));
    for (const add of [
      'addWorksheet',
      'addWorksheetWithConstantMemory',
      'addWorksheetWithLowMemory',
    ]) {
      expect(() => workbook[add](name)).toThrow('Failed to set worksheet name');
    }
    expect(workbook.worksheets()).toHaveLength(1);
    expect(sheetNames(workbook.saveToBuffer())).toEqual(['Data']);
  });

  test('a name that is used twice fails when the workbook is saved', () => {
    const workbook = workbookWithData();
    workbook.addChartsheet('DATA').insertChart(chart());
    expect(() => workbook.saveToBuffer()).toThrow('has already been used in this workbook');
  });

  test('needs a chart when the workbook is saved', () => {
    const workbook = workbookWithData();
    const chartsheet = workbook.addChartsheet('Empty');
    expect(() => workbook.saveToBuffer()).toThrow("Chartsheet 'Empty' doesn't contain a chart");
    chartsheet.insertChart(chart());
    expect(sheetNames(workbook.saveToBuffer())).toEqual(['Data', 'Empty']);
  });

  test('a second chart replaces the first one, and the sheet keeps a copy', () => {
    const workbook = workbookWithData();
    const line = chart('line');
    workbook.addChartsheet().insertChart(chart('pie')).insertChart(line);
    line.setTitle('Later');
    const xlsx = workbook.saveToBuffer();
    const xml = readXlsxPart(xlsx, 'xl/charts/chart1.xml');
    expect(xml).toContain('<c:lineChart>');
    expect(xml).not.toContain('Later');
    expect(() => readXlsxPart(xlsx, 'xl/charts/chart2.xml')).toThrow('has no part');
  });

  test('rejects an incomplete chart', () => {
    const chartsheet = workbookWithData().addChartsheet();
    expect(() => chartsheet.insertChart(new Chart('column'))).toThrow('Failed to insert chart');
    expect(() => chartsheet.insertChart()).toThrow(TypeError);
  });

  test('has no methods for cells and objects, which a chartsheet cannot have', () => {
    const chartsheet = workbookWithData().addChartsheet();
    for (const method of ['write', 'addTable', 'insertImage', 'insertShape', 'insertNote']) {
      expect(chartsheet[method]).toBeUndefined();
    }
    // The native object is shared with worksheets, and doesn't accept them either.
    expect(() =>
      chartsheet._native.insertImage(
        0,
        0,
        new Image(path.join(import.meta.dirname, 'test-image.png'))._native,
      ),
    ).toThrow('Failed to insert image');
  });
});

describe('Chartsheet settings', () => {
  test('writes the tab, the zoom and the VBA name', () => {
    const xml = chartsheetXml((sheet) => sheet.setTabColor('red').setZoom(150).setVbaName('Foo'));
    expect(xml).toContain('<sheetPr codeName="Foo"><tabColor rgb="FFFF0000"/></sheetPr>');
    expect(xml).toContain('<sheetView zoomScale="150" workbookViewId="0"/>');
  });

  test('fits the chart to the window', () => {
    const workbook = workbookWithData();
    const fitted = workbook.addChartsheet('Fitted').insertChart(chart());
    const unfitted = workbook.addChartsheet('Unfitted').insertChart(chart());
    fitted.setZoomToFit(true);
    unfitted.setZoomToFit(true).setZoomToFit(false);
    const xlsx = workbook.saveToBuffer();
    expect(readXlsxPart(xlsx, 'xl/chartsheets/sheet1.xml')).toContain(
      '<sheetView workbookViewId="0" zoomToFit="1"/>',
    );
    expect(readXlsxPart(xlsx, 'xl/chartsheets/sheet2.xml')).not.toContain('zoomToFit');
  });

  test('only a chartsheet can be zoomed to fit', () => {
    const worksheet = new Workbook().addWorksheet();
    expect(worksheet.setZoomToFit).toBeUndefined();
    expect(() => worksheet._native.setZoomToFit(true)).toThrow(
      invalidArg('Only a chartsheet can be zoomed to fit'),
    );
  });

  test('writes the page setup', () => {
    const xml = chartsheetXml((sheet) =>
      sheet
        .setPaperSize(9)
        .setLandscape()
        .setMargins(1, 1.5, 2, 2.5, 0.5, 0.25)
        .setPrintFirstPageNumber(3)
        .setPrintBlackAndWhite(true)
        .setPrintDraft(true)
        .setHeader('&L&[Picture]&CTitle')
        .setHeaderImage(new Image(path.join(import.meta.dirname, 'test-image.png')), 'left')
        .setFooter('&CPage &P')
        .setHeaderFooterScaleWithDoc(false)
        .setHeaderFooterAlignWithPage(false),
    );
    expect(xml).toContain(
      '<pageMargins left="1" right="1.5" top="2" bottom="2.5" header="0.5" footer="0.25"/>',
    );
    expect(xml).toMatch(
      /<pageSetup paperSize="9" firstPageNumber="3" orientation="landscape" blackAndWhite="1" draft="1" useFirstPageNumber="1"/,
    );
    expect(xml).toContain(
      '<headerFooter scaleWithDoc="0" alignWithMargins="0"><oddHeader>&amp;L&amp;G&amp;CTitle</oddHeader><oddFooter>&amp;CPage &amp;P</oddFooter></headerFooter>',
    );
    expect(xml).toMatch(/<drawing r:id="rId1"\/><legacyDrawingHF r:id="rId2"\/><\/chartsheet>$/);
  });

  test('protects the chart and its objects', () => {
    expect(protection((sheet) => sheet.protect())).toBe(
      '<sheetProtection content="1" objects="1"/>',
    );
    expect(protection((sheet) => sheet.protectWithPassword('abc'))).toBe(
      '<sheetProtection password="CC1A" content="1" objects="1"/>',
    );
    const options = new ProtectionOptions();
    expect(protection((sheet) => sheet.protectWithOptions(options))).toBe(
      '<sheetProtection content="1"/>',
    );
    options.setContents(false).setEditObjects(true);
    expect(protection((sheet) => sheet.protectWithPasswordAndOptions('abc', options))).toBe(
      '<sheetProtection password="CC1A" objects="1"/>',
    );
  });

  test('activates, selects and hides chartsheets', () => {
    const workbook = workbookWithData();
    workbook.addChartsheet('Active').insertChart(chart()).setActive(true);
    workbook.addChartsheet('Selected').insertChart(chart()).setSelected(true).setFirstTab(true);
    workbook.addChartsheet('Hidden').insertChart(chart()).setHidden(true);
    workbook.addChartsheet('Very hidden').insertChart(chart()).setVeryHidden(true);
    const xlsx = workbook.saveToBuffer();
    const xml = readXlsxPart(xlsx, 'xl/workbook.xml');
    expect(xml).toContain('firstSheet="2" activeTab="1"');
    expect(xml).toContain('<sheet name="Hidden" sheetId="4" state="hidden"');
    expect(xml).toContain('<sheet name="Very hidden" sheetId="5" state="veryHidden"');
    for (const [number, selected] of [
      [1, true],
      [2, true],
      [3, false],
    ]) {
      const sheet = readXlsxPart(xlsx, `xl/chartsheets/sheet${number}.xml`);
      expect(sheet.includes('tabSelected="1"')).toBe(selected);
    }
    expect(readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml')).not.toContain('tabSelected');
  });

  test('renames a chartsheet', () => {
    const workbook = workbookWithData();
    const chartsheet = workbook.addChartsheet().insertChart(chart());
    chartsheet.setName('Renamed');
    expect(chartsheet.name()).toBe('Renamed');
    expect(sheetNames(workbook.saveToBuffer())).toEqual(['Data', 'Renamed']);
  });
});

describe('Worksheet.setTabColor', () => {
  test.each(['default'])('%s removes the color', (color) => {
    const workbook = new Workbook();
    workbook.addWorksheet().setTabColor('red').setTabColor(color);
    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml')).not.toContain(
      'tabColor',
    );
  });
});

describe('Getting sheets from the workbook', () => {
  test('returns the objects that were added, in the order of the tabs', () => {
    const workbook = new Workbook();
    const sheets = [
      workbook.addWorksheet('First'),
      workbook.addChartsheet('Second'),
      workbook.addWorksheetWithConstantMemory('Third'),
      workbook.addWorksheetWithLowMemory('Fourth'),
    ];
    const listed = workbook.worksheets();
    expect(listed).toHaveLength(4);
    for (const [index, sheet] of sheets.entries()) expect(listed[index]).toBe(sheet);

    expect(workbook.worksheetFromIndex(0)).toBe(sheets[0]);
    expect(workbook.chartsheetFromIndex(1)).toBe(sheets[1]);
    expect(workbook.worksheetFromIndex(3)).toBe(sheets[3]);
    expect(workbook.worksheetFromName('Third')).toBe(sheets[2]);
    expect(workbook.chartsheetFromName('Second')).toBe(sheets[1]);
  });

  test('the array is a copy and an empty workbook has no sheets', () => {
    const workbook = new Workbook();
    expect(workbook.worksheets()).toEqual([]);
    workbook.addWorksheet();
    workbook.worksheets().pop();
    expect(workbook.worksheets()).toHaveLength(1);
  });

  test('finds the sheet that saving adds to an empty workbook', () => {
    const workbook = new Workbook();
    workbook.saveToBuffer();
    const worksheet = workbook.worksheetFromName('Sheet1');
    expect(worksheet).toBeInstanceOf(Worksheet);
    expect(workbook.worksheets()).toEqual([worksheet]);
    worksheet.write(0, 0, 42);
    workbook.addWorksheet('Data');
    workbook.addChartsheet().insertChart(chart());
    expect(workbook.chartsheetFromIndex(2).name()).toBe('Chart1');
    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml')).toContain('<v>42');
  });

  test('uses the current name', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet('Old');
    worksheet.setName('New');
    expect(workbook.worksheetFromName('New')).toBe(worksheet);
    expect(() => workbook.worksheetFromName('Old')).toThrow(
      invalidArg("The workbook has no sheet with the name 'Old'"),
    );
  });

  test.each([
    ['worksheetFromIndex', 1, "The sheet 'Chart' is a chartsheet, not a worksheet"],
    ['worksheetFromName', 'Chart', "The sheet 'Chart' is a chartsheet, not a worksheet"],
    ['chartsheetFromIndex', 0, "The sheet 'Data' is a worksheet, not a chartsheet"],
    ['chartsheetFromName', 'Data', "The sheet 'Data' is a worksheet, not a chartsheet"],
    ['worksheetFromIndex', 2, 'The workbook has no sheet with the index 2: it has 2 sheets'],
    ['chartsheetFromIndex', 2, 'The workbook has no sheet with the index 2'],
    ['worksheetFromIndex', -1, 'must be a whole number'],
    ['worksheetFromIndex', 0.5, 'must be a whole number'],
    ['worksheetFromIndex', Number.NaN, 'must be a whole number'],
    ['worksheetFromIndex', 2 ** 32, 'must be a whole number'],
    ['worksheetFromName', 'data', "no sheet with the name 'data'"],
    ['chartsheetFromName', '', "no sheet with the name ''"],
  ])('%s(%j) throws', (method, sheet, message) => {
    const workbook = workbookWithData();
    workbook.addChartsheet('Chart');
    expect(() => workbook[method](sheet)).toThrow(invalidArg(message));
  });

  test('two native objects of a sheet share what the package remembers of it', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet('Data');
    const other = new Worksheet(workbook._native.worksheetFromIndex(0));
    expect(other).not.toBe(worksheet);

    worksheet.setFreezePanes(3, 0);
    other.setFreezePanesTopCell(9, 0);
    worksheet.setHeader('&L&[Picture]');
    other.setHeaderImage(new Image(path.join(import.meta.dirname, 'test-image.png')), 'left');
    worksheet.writeRows(0, 0, [
      ['Item', 'Value'],
      ['a', 1],
      ['b', 2],
    ]);
    worksheet.autofilter(0, 0, 2, 1);
    other.filterAutomaticOff();
    worksheet.filterColumn(1, new FilterCondition().addCustomFilter('lessThan', -1));
    worksheet.addPivotTable(10, 5, pivotTable());
    expect(() => other.addPivotTable(10, 5, pivotTable())).toThrow(invalidArg('pivot table'));

    const xml = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<pane ySplit="3" topLeftCell="A10"');
    expect(xml).toContain('<oddHeader>&amp;L&amp;G</oddHeader>');
    expect(xml).toContain('<customFilter operator="lessThan" val="-1"/>');
  });
});
