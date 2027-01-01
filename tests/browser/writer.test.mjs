/**
 * The browser entry (wrapper.browser.mjs) on the WebAssembly build, in real
 * browsers. The Node.js suite already runs every API against the same `.wasm`
 * (`npm run test:wasm`); these tests cover what differs in a browser: the
 * loader, the missing file system, the Buffer polyfill, memory growth and Web
 * Workers. Workbooks are checked in Node.js with ExcelJS (see the commands in
 * vitest.browser.config.mts).
 */

import { describe, expect, test } from 'vitest';
import { commands } from 'vitest/browser';
import { __napiBindingTarget } from '../../browser.js';
import {
  Button,
  Chart,
  ChartDataLabel,
  ChartDataTable,
  ChartErrorBars,
  ChartFont,
  ChartFormat,
  ChartGradientFill,
  ChartGradientStop,
  ChartLayout,
  ChartLine,
  ChartMarker,
  ChartPoint,
  ChartSeries,
  ChartSolidFill,
  ChartTrendline,
  ConditionalFormatCell,
  ConditionalFormatCustomIcon,
  ConditionalFormatIconSet,
  DataValidation,
  DocProperties,
  FilterCondition,
  Format,
  Formula,
  Image,
  Note,
  PivotTable,
  PivotTableValueField,
  ProtectionOptions,
  RichText,
  Shape,
  ShapeFont,
  ShapeFormat,
  ShapeGradientFill,
  ShapeGradientStop,
  ShapeSolidFill,
  ShapeText,
  Sparkline,
  Table,
  TableColumn,
  Url,
  Workbook,
  cellRange,
  checkSheetName,
  columnNameToNumber,
  rustMemoryStats,
  worksheetRangeAbsolute,
} from '../../wrapper.browser.mjs';
import imageUrl from '../test-image.png?url';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function imageBytes() {
  const response = await fetch(imageUrl);
  return new Uint8Array(await response.arrayBuffer());
}

describe('Browser entry', () => {
  test('loads the WebAssembly build', () => {
    expect(__napiBindingTarget).toBe('wasm32-wasip1');
    expect(globalThis.process).toBeUndefined();
  });

  test('filters, validates dates, writes links with tips and builds references', async () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet('Sales 2026')
      .writeRows(0, 0, [
        ['Region', 'Sales'],
        ['East', 3000],
        ['West', 8000],
      ])
      .autofilter(0, 0, 2, 1)
      .filterColumn(
        columnNameToNumber('b'),
        new FilterCondition().addCustomFilter('lessThan', 5000),
      )
      .addDataValidation(0, 3, 9, 3, new DataValidation().allowDate('greaterThan', '2026-01-25'))
      .addDataValidation(0, 4, 9, 4, new DataValidation().allowTimeBetween('06:00', { hour: 18 }))
      .writeUrl(4, 0, new Url('https://example.com').setText('Example').setTip('Website'));
    workbook.defineName('Sales', `=${worksheetRangeAbsolute('Sales 2026', 1, 1, 2, 1)}`);

    const base64 = workbook.saveToBuffer().toString('base64');
    const sheet = await commands.readXlsxPart(base64, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<customFilter operator="lessThan" val="5000"/>');
    expect(sheet.match(/<row r="\d+"[^>]* hidden="1"/g)).toHaveLength(1);
    expect(sheet).toContain('<formula1>46047</formula1>');
    expect(sheet).toContain('<formula1>0.25</formula1><formula2>0.75</formula2>');
    expect(sheet).toContain('tooltip="Website"');
    expect(await commands.readXlsxPart(base64, 'xl/workbook.xml')).toContain(
      '<definedName name="Sales">\'Sales 2026\'!$B$2:$B$3</definedName>',
    );

    expect(cellRange(0, 0, 9, 1)).toBe('A1:B10');
    expect(() => checkSheetName('a/b')).toThrow(
      expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining('a/b') }),
    );
  });

  test('saves to a buffer asynchronously', async () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet('Async');
    worksheet.write(0, 0, 'saved');

    const saving = workbook.saveToBufferAsync();
    expect(() => worksheet.write(1, 0, 'too early')).toThrow('The workbook is being saved');
    const buffer = await saving;

    const { sheets } = await commands.inspectXlsx(buffer.toString('base64'));
    expect(sheets[0].cells.A1.text).toBe('saved');
    worksheet.write(1, 0, 'usable again');
  });

  test('writes a workbook that uses every part of the API', async () => {
    const workbook = new Workbook();
    workbook.setProperties(new DocProperties().setTitle('Browser report').setAuthor('Vitest'));

    const data = workbook.addWorksheet('Data');
    const bold = new Format().setBold().setBackgroundColor('yellow');
    const money = new Format().setNumFormat('#,##0.00');
    data.writeRow(0, 0, ['Month', 'Sales', 'Active', 'Updated'], bold);
    const updated = new Date(Date.UTC(2024, 0, 15, 12, 30));
    for (let month = 1; month <= 6; month++) {
      data.writeRow(month, 0, [`M${month}`, month * 100, month % 2 === 0, updated]);
      data.write(month, 1, month * 100, money);
    }
    data.writeFormula(7, 1, new Formula('=SUM(B2:B7)').setResult('2100'));
    data.writeUrlWithText(8, 0, 'https://example.com/', 'Example');
    data.writeRichString(
      9,
      0,
      new RichText().addSegment('plain ').addSegment('bold', new Format().setBold()),
    );
    data.mergeRange(10, 0, 10, 3, 'Merged', bold);
    data.setColumnWidth(0, 20);
    data.setFreezePanes(1, 0);
    data.autofilter(0, 0, 6, 3);
    data.insertNote(0, 5, new Note('A note').setAuthor('Vitest'));
    data.addDataValidation(1, 1, 6, 1, new DataValidation().allowWholeNumberBetween(0, 1000));
    data.addConditionalFormatDataBar(1, 1, 6, 1, 'blue');
    data.addConditionalFormat(
      1,
      1,
      6,
      1,
      new ConditionalFormatCell().setRule('between', 200, 400).setFormat(bold),
    );
    data.addConditionalFormat(
      1,
      1,
      6,
      1,
      new ConditionalFormatIconSet()
        .setIconType('threeStars')
        .setIcons([
          new ConditionalFormatCustomIcon().setNoIcon(true),
          new ConditionalFormatCustomIcon().setRule('number', 300),
          new ConditionalFormatCustomIcon().setRule('formula', new Formula('=$B$7')),
        ]),
    );
    data.addSparkline(0, 6, new Sparkline().setRange('Data!B2:B7').setType('column'));

    const chart = new Chart('column');
    chart.addSeries({ categories: 'Data!$A$2:$A$7', values: 'Data!$B$2:$B$7', name: 'Sales' });
    chart
      .title()
      .setName('Sales')
      .setFont(new ChartFont().setSize(18).setColor('theme:4:0'))
      .setLayout(new ChartLayout().setOffset(0.1, 0.05));
    chart
      .plotArea()
      .setFormat(
        new ChartFormat()
          .setGradientFill(
            new ChartGradientFill().setGradientStops([
              new ChartGradientStop('yellow', 0),
              new ChartGradientStop('white', 100),
            ]),
          )
          .setBorder(new ChartLine().setColor('gray').setDashType('dash')),
      );
    chart.xAxis().setName('Month').setLabelInterval(2).setCrossing('categoryNumber', 2);
    chart
      .yAxis()
      .setMin(0)
      .setMax(800)
      .setMajorUnit(200)
      .setDisplayUnitType('hundreds')
      .setMajorGridlinesLine(new ChartLine().setColor('silver'));
    chart.legend().setPosition('bottom').setFont(new ChartFont().setBold());
    chart
      .combine(
        new Chart('line')
          .pushSeries(new ChartSeries().setValues('Data!$B$2:$B$7').setSecondaryAxis(true))
          .setDropLines(true),
      )
      .setDataTable(new ChartDataTable().showLegendKeys(true))
      .setWidth(400)
      .setAltText('Sales by month');
    data.insertChart(12, 0, chart);
    data.insertChart(
      12,
      12,
      new Chart('line').pushSeries(
        new ChartSeries()
          .setValues('Data!$B$2:$B$7')
          .setMarker(new ChartMarker().setType('diamond').setSize(9))
          .setPoints([new ChartPoint().setFormat(new ChartSolidFill().setColor('red'))])
          .setDataLabel(new ChartDataLabel().showValue().setPosition('above'))
          .setCustomDataLabels([new ChartDataLabel().setValue('Start')])
          .setTrendline(new ChartTrendline().setType('movingAverage', 2).setName('Average'))
          .setYErrorBars(
            new ChartErrorBars().setType('custom', 'Data!$B$2:$B$7', 'Data!$B$2').setEndCap(false),
          ),
      ),
    );
    data.insertImage(12, 8, Image.fromBuffer(await imageBytes()));
    data.insertButton(30, 0, new Button().setCaption('Run'));
    data.insertShape(
      30,
      4,
      Shape.textbox()
        .setText('Textbox')
        .setFormat(new ShapeFormat().setSolidFill(new ShapeSolidFill().setColor('yellow')))
        .setFont(new ShapeFont().setName('Arial').setSize(8).setBold())
        .setTextOptions(new ShapeText().setDirection('rotate270')),
    );

    const tables = workbook.addWorksheet('Table');
    tables.writeRow(0, 0, ['Item', 'Qty']);
    tables.writeRows(1, 0, [
      ['A', 1],
      ['B', 2],
    ]);
    tables.addTable(
      0,
      0,
      3,
      1,
      new Table()
        .setName('Items')
        .setTotalRow(true)
        .setColumns([
          new TableColumn().setHeader('Item'),
          new TableColumn().setHeader('Qty').setTotalFunction('sum'),
        ]),
    );
    tables.protectWithOptions(new ProtectionOptions().setFormatColumns(true));
    workbook.defineName('Sales', '=Data!$B$2:$B$7');

    const buffer = workbook.saveToBuffer();
    const base64 = buffer.toString('base64');
    const { parts, sheets } = await commands.inspectXlsx(base64);

    expect(sheets.map((sheet) => sheet.name)).toEqual(['Data', 'Table']);
    const cells = sheets[0].cells;
    expect(cells.A1.text).toBe('Month');
    expect(cells.B7.text).toBe('600');
    expect(cells.C3.text).toBe('true');
    expect(cells.D2.date).toBe(updated.toISOString());
    expect(cells.B2.numFmt).toBe('#,##0.00');
    expect(cells.B8.formula).toBe('SUM(B2:B7)');
    expect(cells.A9.hyperlink).toBe('https://example.com/');
    expect(cells.A10.text).toBe('plain bold');
    expect(cells.A11.text).toBe('Merged');
    expect(sheets[1].cells.B2.text).toBe('1');

    expect(parts).toEqual(
      expect.arrayContaining([
        'docProps/core.xml',
        'xl/charts/chart1.xml',
        'xl/comments1.xml',
        'xl/media/image1.png',
        'xl/tables/table1.xml',
      ]),
    );
    expect(await commands.readXlsxPart(base64, 'docProps/core.xml')).toContain('Browser report');
    expect(await commands.readXlsxPart(base64, 'xl/workbook.xml')).toContain(
      '<definedName name="Sales">Data!$B$2:$B$7</definedName>',
    );
    const dataSheet = await commands.readXlsxPart(base64, 'xl/worksheets/sheet1.xml');
    for (const element of [
      '<dataValidation ',
      'operator="between"><formula>200</formula><formula>400</formula></cfRule>',
      '<x14:dataBar ',
      '<x14:iconSet iconSet="3Stars" custom="1">',
      'x14:sparkline',
      '<pane ',
    ]) {
      expect(dataSheet).toContain(element);
    }
    expect(await commands.readXlsxPart(base64, 'xl/worksheets/sheet2.xml')).toContain(
      '<sheetProtection ',
    );
    const chartXml = await commands.readXlsxPart(base64, 'xl/charts/chart1.xml');
    for (const element of [
      '<a:rPr lang="en-US" sz="1800"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr><a:t>Sales</a:t>',
      '<c:x val="0.1"/><c:y val="0.05"/>',
      '<a:gs pos="0"><a:srgbClr val="FFFF00"/></a:gs>',
      '<a:prstDash val="dash"/>',
      '<a:t>Month</a:t>',
      '<c:tickLblSkip val="2"/>',
      '<c:crossesAt val="2"/>',
      '<c:max val="800"/><c:min val="0"/>',
      '<c:majorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val="C0C0C0"/>',
      '<c:majorUnit val="200"/><c:dispUnits><c:builtInUnit val="hundreds"/>',
      '<c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="1"/>',
      '<c:dropLines/>',
      '<c:showKeys val="1"/></c:dTable>',
      '<c:legendPos val="b"/>',
    ]) {
      expect(chartXml).toContain(element);
    }
    const lineChartXml = await commands.readXlsxPart(base64, 'xl/charts/chart2.xml');
    for (const element of [
      '<c:marker><c:symbol val="diamond"/><c:size val="9"/></c:marker>',
      '<c:dPt><c:idx val="0"/>',
      '<a:t>Start</a:t>',
      '<c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>',
      '<c:name>Average</c:name><c:trendlineType val="movingAvg"/><c:period val="2"/>',
      '<c:errValType val="cust"/><c:noEndCap val="1"/><c:plus><c:numRef><c:f>Data!$B$2:$B$7</c:f>',
    ]) {
      expect(lineChartXml).toContain(element);
    }
    const drawing = await commands.readXlsxPart(base64, 'xl/drawings/drawing1.xml');
    for (const element of [
      '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>',
      '<a:rPr lang="en-US" sz="800" b="1">',
      '<a:bodyPr vert="vert270" ',
      'descr="Sales by month"',
    ]) {
      expect(drawing).toContain(element);
    }
  });

  test('writes pivot tables and reports invalid ones', async () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet('Data')
      .writeRow(0, 0, ['Region', 'Volume'])
      .writeRows(1, 0, [
        ['East', 9000],
        ['West', 5000],
      ]);
    const pivotTable = new PivotTable()
      .setDataSource('Data!A1:B3')
      .addRowField('Region')
      .addValueField(new PivotTableValueField('Volume').setFunction('max').setNumFormat('#,##0'))
      .setStyle('dark2');
    const report = workbook.addWorksheet('Report').addPivotTable(2, 0, pivotTable);

    expect(() => report.addPivotTable(2, 0, pivotTable)).toThrow(/overlaps a previous pivot table/);
    expect(() => report.addPivotTable(0, 5, new PivotTable())).toThrow(/needs a data source/);

    const base64 = workbook.saveToBuffer().toString('base64');
    const xml = await commands.readXlsxPart(base64, 'xl/pivotTables/pivotTable1.xml');
    expect(xml).toContain('<rowFields count="1"><field x="0"/></rowFields>');
    expect(xml).toContain('<dataField name="Max of Volume" fld="1" subtotal="max"');
    expect(xml).toContain('<pivotTableStyleInfo name="PivotStyleDark2" ');
    expect(
      await commands.readXlsxPart(base64, 'xl/pivotCache/pivotCacheDefinition1.xml'),
    ).toContain('<worksheetSource ref="A1:B3" sheet="Data"/>');
  });

  test('embeds images and sets header, footer and background images', async () => {
    const image = Image.fromBuffer(await imageBytes());
    expect([image.width(), image.height()]).toEqual([1, 1]);
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .embedImage(0, 0, image)
      .setHeader('&L&[Picture]')
      .setHeaderImage(image, 'left')
      .setFooter('&R&G')
      .setFooterImage(image, 'right')
      .insertBackgroundImage(image);
    const base64 = workbook.saveToBuffer().toString('base64');

    const sheet = await commands.readXlsxPart(base64, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="A1" t="e" vm="1"><v>#VALUE!</v></c>');
    expect(sheet).toMatch(/<legacyDrawingHF r:id="rId1"\/><picture r:id="rId2"\/>/);
    const vml = await commands.readXlsxPart(base64, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).toContain('<v:shape id="LH"');
    expect(vml).toContain('<v:shape id="RF"');
  });

  test('writes chartsheets, checkboxes, table formats and custom properties', async () => {
    const workbook = new Workbook();
    workbook.setProperties(
      new DocProperties()
        .setCreationDatetime('2026-01-25T12:30:00')
        .setCustomProperty('Checked', true),
    );
    const worksheet = workbook.addWorksheet('Data');
    const column = new TableColumn()
      .setTotalFunction(new Formula('=SUM([Value])*2'))
      .setFormat(new Format().setNumFormat('0.000'));
    worksheet
      .writeRows(0, 0, [
        ['Item', 'Value'],
        ['a', 1],
        ['b', 2],
      ])
      .addTable(0, 0, 3, 1, new Table().setTotalRow(true).setColumns([new TableColumn(), column]))
      .write(5, 0, true, new Format().setBold().merge(new Format().setCheckbox()))
      .insertShape(
        8,
        0,
        Shape.textbox()
          .setUrl('https://example.com')
          .setFormat(
            new ShapeFormat().setGradientFill(
              new ShapeGradientFill().setGradientStops([
                new ShapeGradientStop('red', 0),
                new ShapeGradientStop('blue', 100),
              ]),
            ),
          ),
      );
    const chart = new Chart('column').pushSeries(new ChartSeries().setValues('Data!$B$2:$B$3'));
    const chartsheet = workbook.addChartsheet('Chart').insertChart(chart).setZoomToFit(true);

    expect(workbook.worksheets()).toEqual([worksheet, chartsheet]);
    expect(workbook.chartsheetFromName('Chart')).toBe(chartsheet);
    expect(() => workbook.worksheetFromIndex(1)).toThrow(/is a chartsheet, not a worksheet/);
    expect(() => workbook.addCustomUi('customUI.xml')).toThrow(/Failed to add custom UI/);
    expect(() => workbook.addVbaProjectWithSignature('a.bin', 'b.bin')).toThrow(
      /Failed to read the VBA project/,
    );

    const base64 = workbook.saveToBuffer().toString('base64');
    for (const [part, element] of [
      ['xl/chartsheets/sheet1.xml', 'zoomToFit="1"'],
      ['xl/tables/table1.xml', 'totalsRowFunction="custom"'],
      ['xl/styles.xml', 'xfComplement'],
      ['xl/drawings/drawing1.xml', '<a:gradFill>'],
      ['docProps/custom.xml', '<vt:bool>true</vt:bool>'],
      ['docProps/core.xml', '2026-01-25T12:30:00Z'],
    ]) {
      expect(await commands.readXlsxPart(base64, part)).toContain(element);
    }
  });

  test('returns a Buffer that browser APIs accept as a Uint8Array', async () => {
    const workbook = new Workbook();
    workbook.addWorksheet().writeString(0, 0, 'Blob');
    const buffer = workbook.saveToBuffer();

    expect(buffer).toBeInstanceOf(Uint8Array);
    expect(buffer.readUInt32LE(0)).toBe(0x04034b50); // ZIP local file header "PK\x03\x04"
    const blob = new Blob([buffer], { type: XLSX_MIME });
    expect(blob.size).toBe(buffer.length);
    expect(new Uint8Array(await blob.arrayBuffer())).toEqual(new Uint8Array(buffer));
  });

  test('writes workbooks large enough to grow WebAssembly memory', async () => {
    const [before] = rustMemoryStats();
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    const rows = 50_000;
    for (let row = 0; row < rows; row++) {
      worksheet.writeRow(row, 0, [`row ${row}`, row, row * 0.5, row % 2 === 0, `text ${row % 97}`]);
    }
    // The loader starts with 1024 pages (64 MiB), of which the module's stack
    // and static data take 980, so this much heap means the memory has grown.
    const [during] = rustMemoryStats();
    expect(during - before).toBeGreaterThan(16 * 1024 * 1024);

    const { sheets } = await commands.inspectXlsx(workbook.saveToBuffer().toString('base64'));
    expect(sheets[0].rowCount).toBe(rows);
    expect(sheets[0].cells[`A${rows}`].text).toBe(`row ${rows - 1}`);
    expect(sheets[0].cells[`C${rows}`].text).toBe(String((rows - 1) * 0.5));
  });

  test('reports file system operations as errors and keeps working', async () => {
    const workbook = new Workbook();
    workbook.addWorksheet().writeString(0, 0, 'still works');

    expect(() => workbook.save('report.xlsx')).toThrow(/Failed to save workbook/);
    expect(() => new Image('logo.png')).toThrow(/Failed to load image/);
    expect(() => workbook.setTempdir('/tmp')).toThrow(/Failed to set tempdir/);
    expect(() => workbook.addWorksheetWithConstantMemory()).toThrow(
      /Failed to add constant memory worksheet/,
    );
    expect(() => workbook.addWorksheetWithLowMemory()).toThrow(
      /Failed to add low memory worksheet/,
    );
    await expect(workbook.saveToStream({})).rejects.toThrow(/saveToStream\(\) needs Node\.js/);

    const { sheets } = await commands.inspectXlsx(workbook.saveToBuffer().toString('base64'));
    expect(sheets.map((sheet) => sheet.cells.A1.text)).toEqual(['still works']);
  });

  test('reports invalid input as errors without aborting the module', async () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();

    expect(() => worksheet.setName('bad/name')).toThrow(/cannot contain invalid characters/);
    expect(() => worksheet.writeNumber(2_000_000, 0, 1)).toThrow(
      'The row must be a whole number from 0 to 1048575',
    );
    expect(() => worksheet.write(0, 0, new Date(Number.NaN))).toThrow(/Invalid Date/);
    worksheet.writeString(0, 0, 'after errors');

    const { sheets } = await commands.inspectXlsx(workbook.saveToBuffer().toString('base64'));
    expect(sheets[0].cells.A1.text).toBe('after errors');
  });

  test('runs in a module Web Worker', async () => {
    const worker = new Worker(new URL('./fixtures/export-worker.mjs', import.meta.url), {
      type: 'module',
    });
    try {
      const rows = [
        ['from', 'worker'],
        [1, 2],
      ];
      const bytes = await new Promise((resolve, reject) => {
        worker.addEventListener('message', ({ data }) => {
          if (data.type === 'ready') {
            // oxlint-disable-next-line unicorn/require-post-message-target-origin -- Worker#postMessage has no target origin
            worker.postMessage({ rows });
          } else if (data.type === 'workbook') {
            resolve(data.bytes);
          } else {
            reject(new Error(data.error));
          }
        });
        worker.addEventListener('error', (event) =>
          reject(event.error ?? new Error(event.message ?? 'The worker failed to load')),
        );
      });

      expect(bytes).toBeInstanceOf(Uint8Array);
      let binary = '';
      for (const byte of bytes) {
        binary += String.fromCharCode(byte);
      }
      const { sheets } = await commands.inspectXlsx(btoa(binary));
      expect(sheets[0].cells.A1.text).toBe('from');
      expect(sheets[0].cells.B2.text).toBe('2');
    } finally {
      worker.terminate();
    }
  });
});
