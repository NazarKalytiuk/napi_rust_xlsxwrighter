import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { Workbook, Sparkline } from '../wrapper.ts';
import fs from 'node:fs';
import { cleanupTestOutput, readXlsxPart } from './test-helpers.mjs';

describe('Sparklines', () => {
  let workbook, worksheet;

  beforeEach(() => {
    workbook = new Workbook();
    worksheet = workbook.addWorksheet('Sparklines');
  });

  afterEach(() => cleanupTestOutput('test-sparklines.xlsx'));

  describe('Sparkline Creation', () => {
    it('should create a basic line sparkline', () => {
      // Add sample data
      worksheet.write(0, 0, -2);
      worksheet.write(0, 1, 2);
      worksheet.write(0, 2, 3);
      worksheet.write(0, 3, -1);
      worksheet.write(0, 4, 0);

      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
      expect(fs.existsSync('test-sparklines.xlsx')).toBe(true);
    });

    it('should create a column sparkline', () => {
      worksheet.write(0, 0, 30);
      worksheet.write(0, 1, 20);
      worksheet.write(0, 2, 33);
      worksheet.write(0, 3, 20);
      worksheet.write(0, 4, 15);

      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setType('column');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should create a win/lose sparkline', () => {
      worksheet.write(0, 0, 1);
      worksheet.write(0, 1, -1);
      worksheet.write(0, 2, -1);
      worksheet.write(0, 3, 1);
      worksheet.write(0, 4, -1);

      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setType('winLose');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Sparkline Markers', () => {
    beforeEach(() => {
      // Write test data for all marker tests
      worksheet.write(0, 0, -2);
      worksheet.write(0, 1, 2);
      worksheet.write(0, 2, 3);
      worksheet.write(0, 3, -1);
      worksheet.write(0, 4, 0);
    });

    it('should show high point marker', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showHighPoint(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show low point marker', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showLowPoint(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show first point marker', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showFirstPoint(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show last point marker', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showLastPoint(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show negative point markers', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showNegativePoints(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show all markers', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showMarkers(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show axis', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showAxis(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Sparkline Colors', () => {
    beforeEach(() => {
      worksheet.write(0, 0, -2);
      worksheet.write(0, 1, 2);
      worksheet.write(0, 2, 3);
      worksheet.write(0, 3, -1);
      worksheet.write(0, 4, 0);
    });

    it('should set sparkline color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setSparklineColor('#FF0000');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set high point color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setHighPointColor('#00FF00');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set low point color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setLowPointColor('#0000FF');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set first point color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setFirstPointColor('#FFA500');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set last point color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setLastPointColor('#800080');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set negative points color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setNegativePointsColor('#FF00FF');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set markers color', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setMarkersColor('#000000');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Sparkline Styles', () => {
    beforeEach(() => {
      worksheet.write(0, 0, 30);
      worksheet.write(0, 1, 20);
      worksheet.write(0, 2, 33);
      worksheet.write(0, 3, 20);
      worksheet.write(0, 4, 15);
    });

    it('should set style 1', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setType('column').setStyle(1);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set style 12', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setType('column').setStyle(12);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set style 24', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setType('column').setStyle(24);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Sparkline Options', () => {
    beforeEach(() => {
      worksheet.write(0, 0, -2);
      worksheet.write(0, 1, 2);
      worksheet.write(0, 2, 3);
      worksheet.write(0, 3, -1);
      worksheet.write(0, 4, 0);
    });

    it('should set line weight', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setLineWeight(2.5);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set custom max value', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setCustomMax(5);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set custom min value', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setCustomMin(-5);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set group max', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setGroupMax(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set group min', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setGroupMin(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show hidden data', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showHiddenData(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should set right to left', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').setRightToLeft(true);

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show empty cells as gaps', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showEmptyCellsAs('gaps');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show empty cells as zero', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showEmptyCellsAs('zero');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should show empty cells as connected', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E1').showEmptyCellsAs('connected');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Sparkline Groups', () => {
    beforeEach(() => {
      // Row 1 data
      worksheet.write(0, 0, -2);
      worksheet.write(0, 1, 2);
      worksheet.write(0, 2, 3);
      worksheet.write(0, 3, -1);
      worksheet.write(0, 4, 0);

      // Row 2 data
      worksheet.write(1, 0, 30);
      worksheet.write(1, 1, 20);
      worksheet.write(1, 2, 33);
      worksheet.write(1, 3, 20);
      worksheet.write(1, 4, 15);

      // Row 3 data
      worksheet.write(2, 0, 1);
      worksheet.write(2, 1, -1);
      worksheet.write(2, 2, -1);
      worksheet.write(2, 3, 1);
      worksheet.write(2, 4, -1);
    });

    it('should create sparkline group', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E3').setType('line');

      expect(() => {
        worksheet.addSparklineGroup(0, 5, 2, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should create column sparkline group', () => {
      const sparkline = new Sparkline();
      sparkline.setRange('A1:E3').setType('column').setStyle(12);

      expect(() => {
        worksheet.addSparklineGroup(0, 5, 2, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Method Chaining', () => {
    it('should chain sparkline methods', () => {
      worksheet.write(0, 0, -2);
      worksheet.write(0, 1, 2);
      worksheet.write(0, 2, 3);
      worksheet.write(0, 3, -1);
      worksheet.write(0, 4, 0);

      const sparkline = new Sparkline();
      sparkline
        .setRange('A1:E1')
        .setType('line')
        .showMarkers(true)
        .showHighPoint(true)
        .showLowPoint(true)
        .setHighPointColor('#00FF00')
        .setLowPointColor('#FF0000');

      expect(() => {
        worksheet.addSparkline(0, 5, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });

  describe('Real World Scenarios', () => {
    it('should create dashboard with multiple sparklines', () => {
      // Sales data for 3 products across 5 months
      const products = [
        { name: 'Product A', data: [100, 120, 115, 130, 125] },
        { name: 'Product B', data: [80, 85, 90, 95, 100] },
        { name: 'Product C', data: [150, 140, 155, 160, 165] },
      ];

      products.forEach((product, row) => {
        // Write product name
        worksheet.write(row, 0, product.name);

        // Write sales data
        product.data.forEach((value, col) => {
          worksheet.write(row, col + 1, value);
        });

        // Add sparkline
        const sparkline = new Sparkline();
        sparkline
          .setRange(`B${row + 1}:F${row + 1}`)
          .setType('column')
          .setStyle(12);

        worksheet.addSparkline(row, 6, sparkline);
      });

      expect(() => {
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });

    it('should create trend analysis with markers', () => {
      worksheet.write(0, 0, 'Sales');

      const data = [50, 55, 52, 58, 60, 57, 63];
      data.forEach((value, col) => {
        worksheet.write(0, col + 1, value);
      });

      const sparkline = new Sparkline();
      sparkline
        .setRange('B1:H1')
        .setType('line')
        .showMarkers(true)
        .showHighPoint(true)
        .showLowPoint(true)
        .showFirstPoint(true)
        .showLastPoint(true)
        .setHighPointColor('#00FF00')
        .setLowPointColor('#FF0000');

      expect(() => {
        worksheet.addSparkline(0, 8, sparkline);
        workbook.save('test-sparklines.xlsx');
      }).not.toThrow();
    });
  });
});

/** Data range of each sparkline on a worksheet, keyed by the cell it is drawn in. */
function sparklineRanges(workbook, sheetIndex = 1) {
  const sheet = readXlsxPart(workbook.saveToBuffer(), `xl/worksheets/sheet${sheetIndex}.xml`);
  const sparklines = sheet.matchAll(
    /<x14:sparkline><xm:f>([^<]*)<\/xm:f><xm:sqref>([^<]*)<\/xm:sqref><\/x14:sparkline>/g,
  );
  return Object.fromEntries([...sparklines].map(([, range, cell]) => [cell, range]));
}

describe('Sparkline ranges in XLSX output', () => {
  it('resolves a range without a sheet name against the worksheet it is added to', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Data').addSparkline(0, 5, new Sparkline().setRange('A1:E1'));

    expect(sparklineRanges(workbook)).toEqual({ F1: 'Data!A1:E1' });
  });

  it('quotes the resolved worksheet name where Excel requires it', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('My Data').addSparkline(0, 5, new Sparkline().setRange('A1:E1'));

    expect(sparklineRanges(workbook)).toEqual({ F1: "'My Data'!A1:E1" });
  });

  it('resolves each row of a sparkline group against its worksheet', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Data').addSparklineGroup(0, 5, 1, 5, new Sparkline().setRange('A1:E2'));

    expect(sparklineRanges(workbook)).toEqual({ F1: 'Data!A1:E1', F2: 'Data!A2:E2' });
  });

  it('resolves one sparkline separately for each worksheet it is added to', () => {
    const workbook = new Workbook();
    const sparkline = new Sparkline().setRange('A1:E1');
    workbook.addWorksheet('North').addSparkline(0, 5, sparkline);
    workbook.addWorksheet('South').addSparkline(0, 5, sparkline);

    expect(sparklineRanges(workbook, 1)).toEqual({ F1: 'North!A1:E1' });
    expect(sparklineRanges(workbook, 2)).toEqual({ F1: 'South!A1:E1' });
  });

  it('keeps a sheet-qualified range on another worksheet', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Source');
    workbook.addWorksheet('Report').addSparkline(0, 0, new Sparkline().setRange('Source!B2:F2'));

    expect(sparklineRanges(workbook, 2)).toEqual({ A1: 'Source!B2:F2' });
  });

  it('uses the range that was set last', () => {
    const workbook = new Workbook();
    workbook.addWorksheet('Source');
    const worksheet = workbook.addWorksheet('Report');
    worksheet.addSparkline(0, 0, new Sparkline().setRange('Source!A1:E1').setRange('B1:F1'));
    worksheet.addSparkline(1, 0, new Sparkline().setRange('B1:F1').setRange('Source!A1:E1'));

    expect(sparklineRanges(workbook, 2)).toEqual({ A1: 'Report!B1:F1', A2: 'Source!A1:E1' });
  });

  it.each([
    ['A1', "Invalid cell range. Use 'A1:E1' format"],
    ['Sheet1!A1:B1:C1', "Invalid cell range. Use 'A1:E1' format"],
    ['A!B!A1:B1', "Invalid range format. Use 'Sheet!A1:B10' or 'A1:B10'"],
    ['A0:A3', 'Invalid cell reference: A0'],
    ['1:3', 'Invalid cell reference: 1'],
    ['A:C', 'Invalid cell reference: A'],
    ['A1B2:C3', 'Invalid cell reference: A1B2'],
    ['A+1:A3', 'Invalid cell reference: A+1'],
    ['é1:é3', 'Invalid cell reference: é1'],
    ['XFE1:XFE3', 'Invalid cell reference: XFE1'],
    // 65,537 columns, which wrapped around to column A
    ['CRXQ1:CRXQ3', 'Invalid cell reference: CRXQ1'],
    ['A1:A1048577', 'Invalid cell reference: A1048577'],
    ['A1:A99999999999', 'Invalid cell reference: A99999999999'],
  ])('rejects the range %s', (range, message) => {
    expect(() => new Sparkline().setRange(range)).toThrow(message);
  });

  it.each([
    ['a1:e1', 'Report!A1:E1'],
    ['$A$1:$E$1', 'Report!A1:E1'],
    ['Source!$b2:F$2', 'Source!B2:F2'],
    ['XFD1:XFD1048576', 'Report!XFD1:XFD1048576'],
  ])('reads the range %s as %s', (range, expected) => {
    const workbook = new Workbook();
    workbook.addWorksheet('Report').addSparkline(0, 0, new Sparkline().setRange(range));

    expect(sparklineRanges(workbook, 1)).toEqual({ A1: expected });
  });
});

describe('Sparkline color values', () => {
  const colorSetters = [
    ['setSparklineColor', 'colorSeries'],
    ['setHighPointColor', 'colorHigh'],
    ['setLowPointColor', 'colorLow'],
    ['setFirstPointColor', 'colorFirst'],
    ['setLastPointColor', 'colorLast'],
    ['setNegativePointsColor', 'colorNegative'],
    ['setMarkersColor', 'colorMarkers'],
  ];

  it.each(colorSetters)('%s takes hex, named and theme colors', (setter, element) => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    for (const [row, color] of ['#12ab3F', 'red', 'theme:4:0'].entries()) {
      worksheet.addSparkline(row, 0, new Sparkline().setRange('B1:F1')[setter](color));
    }

    const sheet = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
    const colors = [...sheet.matchAll(new RegExp(`<x14:${element} ([^>]*)/>`, 'g'))];
    expect(colors.map(([, attributes]) => attributes).toSorted()).toEqual([
      'rgb="FF12AB3F"',
      'rgb="FFFF0000"',
      'theme="4"',
    ]);
  });

  // '#aééa' has the seven bytes of '#RRGGBB', but not on character boundaries:
  // it used to abort the process.
  it.each(['#aééa', '#+1+1+1', '#FFF', 'FF0000', 'unknown', ''])('rejects %j', (color) => {
    for (const [setter] of colorSetters) {
      expect(() => new Sparkline()[setter](color)).toThrow(`Invalid color: ${color}`);
    }
  });
});

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

/** The sparkline groups of a worksheet named Data, to which `add` adds them. */
function sparklineXml(add) {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Data');
  add(worksheet);
  const sheet = readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');
  return /<x14:sparklineGroups.*<\/x14:sparklineGroups>/.exec(sheet)[0];
}

const ofOne = (sparkline) => sparklineXml((worksheet) => worksheet.addSparkline(0, 0, sparkline));

/** The cells of a sparkline group in B10:D10 with the ranges that they show. */
const ranges = (sparkline) =>
  [
    ...sparklineXml((worksheet) => worksheet.addSparklineGroup(9, 1, 9, 3, sparkline)).matchAll(
      /<xm:f>([^<]*)<\/xm:f><xm:sqref>([^<]*)</g,
    ),
  ].map(([, range, cell]) => [cell, range]);

describe('Sparkline ranges XLSX output', () => {
  it('takes the position of a range', () => {
    expect(ofOne(new Sparkline().setRange('Data', 0, 1, 0, 5))).toContain(
      '<xm:f>Data!B1:F1</xm:f>',
    );
    expect(ofOne(new Sparkline().setRange("It's", 2, 0, 6, 0))).toContain(
      "<xm:f>'It''s'!A3:A7</xm:f>",
    );
    // The last call counts, in both forms.
    expect(ofOne(new Sparkline().setRange('B1:F1').setRange('Other', 0, 0, 0, 3))).toContain(
      '<xm:f>Other!A1:D1</xm:f>',
    );
    expect(ofOne(new Sparkline().setRange('Other', 0, 0, 0, 3).setRange('B1:F1'))).toContain(
      '<xm:f>Data!B1:F1</xm:f>',
    );
  });

  it.each([
    [['A2:E2'], 'Data!A2:E2'],
    [['$A$2:$E$2'], 'Data!A2:E2'],
    [["'My dates'!A2:A6"], "'My dates'!A2:A6"],
    [['My dates', 1, 0, 1, 4], "'My dates'!A2:E2"],
  ])('writes the date range %j', (range, written) => {
    const xml = ofOne(new Sparkline().setRange('A1:E1').setDateRange(...range));
    expect(xml).toContain('<x14:sparklineGroup dateAxis="1"');
    expect(xml).toContain(`<xm:f>${written}</xm:f><x14:sparklines>`);
  });

  it('writes no date axis by default', () => {
    expect(ofOne(new Sparkline().setRange('A1:E1'))).not.toContain('dateAxis');
  });

  it.each([
    [['A1:B2'], 'must be one row or one column'],
    [['Data', 0, 0, 1, 1], 'must be one row or one column'],
    [['nonsense'], 'Invalid sparkline date range: nonsense'],
    [[''], 'Invalid sparkline date range'],
    [['Data', -1, 0, 0, 4], ''],
    [['Data', 0, 0, 0, 16_384], ''],
    [['Data', 0, 0, 0, 1.5], ''],
    [['Data', 0, 4, 0, 0], ''],
    [['a/b', 0, 0, 0, 4], 'a/b'],
  ])('rejects the date range %j', (range, message) => {
    expect(() => new Sparkline().setDateRange(...range)).toThrow(invalidArg(message));
  });

  it.each([[['Data', 0, 0, 1_048_576, 0]], [['Data', 0, 0, 0, Number.NaN]], [['', 0, 0, 0, 4]]])(
    'rejects the range %j',
    (range) => {
      expect(() => new Sparkline().setRange(...range)).toThrow(invalidArg(''));
    },
  );

  it('gives a group the rows or the columns of the range', () => {
    expect(ranges(new Sparkline().setRange('B2:D9').setColumnOrder(true))).toEqual([
      ['B10', 'Data!B2:B9'],
      ['C10', 'Data!C2:C9'],
      ['D10', 'Data!D2:D9'],
    ]);
    const rows = new Sparkline().setRange('B2:F4').setColumnOrder(true).setColumnOrder(false);
    expect(ranges(rows)).toEqual([
      ['B10', 'Data!B2:F2'],
      ['C10', 'Data!B3:F3'],
      ['D10', 'Data!B4:F4'],
    ]);
  });
});
