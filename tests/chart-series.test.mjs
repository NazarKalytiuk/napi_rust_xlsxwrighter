/**
 * Tests for chart series and their markers, points and data labels.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartDataLabel,
  ChartFont,
  ChartFormat,
  ChartGradientFill,
  ChartLine,
  ChartMarker,
  ChartPoint,
  ChartSeries,
  ChartSolidFill,
  Workbook,
  worksheetRangeAbsolute,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

/** A series with the three values of the worksheet `Data`. */
function newSeries() {
  return new ChartSeries().setValues('Data!$A$1:$A$3');
}

/** A chart with the given series. */
function newChart(type, ...series) {
  const chart = new Chart(type);
  for (const each of series) {
    chart.pushSeries(each);
  }
  return chart;
}

/** The chart XML of a workbook with `chart` inserted on the worksheet `sheetName`. */
function chartXml(chart, sheetName = 'Data') {
  const workbook = new Workbook();
  workbook
    .addWorksheet(sheetName)
    .writeColumn(0, 0, [10, -20, 30])
    .writeColumn(0, 1, ['North', 'South', 'West'])
    .insertChart(0, 4, chart);
  return readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
}

/** The `<c:ser>` elements of a chart with the given series. */
function seriesXml(type, ...series) {
  return chartXml(newChart(type, ...series)).match(/<c:ser>.*?<\/c:ser>/gs);
}

/** The marker of the series in a line chart, if it is written. */
function markerXml(marker) {
  const [xml] = seriesXml('line', newSeries().setMarker(marker));
  return /<c:marker>.*?<\/c:marker>/.exec(xml)?.[0];
}

/** The name of the series in a column chart, if it has one. */
function nameXml(series) {
  return /<c:tx>.*?<\/c:tx>/.exec(seriesXml('column', series)[0])?.[0];
}

/** The contents of `<c:dLbls>` of the series. */
function labelsXml(type, series) {
  return /<c:dLbls>(.*?)<\/c:dLbls>/s.exec(seriesXml(type, series)[0])[1];
}

/** The XML of a custom label on the first point, and of the label of the series. */
function customLabelXml(dataLabel) {
  return labelsXml('line', newSeries().setCustomDataLabels([dataLabel]));
}

/** The names of the elements of a custom label, without those in its text and formats. */
function customLabelElements(dataLabel) {
  return customLabelXml(dataLabel)
    .replace(/<c:(tx|spPr|txPr)>.*?<\/c:\1>/g, '<c:$1/>')
    .replace(/<\/c:dLbl>.*/, '')
    .match(/(?<=<c:)\w+/g);
}

/** The ids of the axes that a part of a chart uses. */
function axisIds(xml) {
  return xml.match(/<c:axId val="\d+"\/>/g);
}

const categories = 'Data!$B$1:$B$3';
const redFill = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
const red = () => new ChartSolidFill().setColor('red');

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

describe('Chart series', () => {
  test('writes the elements of a series in the order of the file format', () => {
    const series = new ChartSeries()
      .setName('Sales & costs')
      .setCategories(categories)
      .setValues('Data!$A$1:$A$3')
      .setFormat(new ChartFormat().setLine(new ChartLine().setColor('red').setWidth(2)))
      .setMarker(new ChartMarker().setType('circle').setSize(8).setFormat(red()))
      .setPoints([new ChartPoint(), new ChartPoint().setFormat(red())])
      .setDataLabel(new ChartDataLabel().showValue().setPosition('above'))
      .setSmooth(true);

    expect(seriesXml('line', series)).toEqual([
      '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sales &amp; costs</c:v></c:tx>' +
        `<c:spPr><a:ln w="25400">${redFill}</a:ln></c:spPr>` +
        `<c:marker><c:symbol val="circle"/><c:size val="8"/><c:spPr>${redFill}</c:spPr></c:marker>` +
        `<c:dPt><c:idx val="1"/><c:marker><c:spPr>${redFill}</c:spPr></c:marker></c:dPt>` +
        '<c:dLbls><c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>' +
        '<c:cat><c:strRef><c:f>Data!$B$1:$B$3</c:f><c:strCache><c:ptCount val="3"/>' +
        '<c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt>' +
        '<c:pt idx="2"><c:v>West</c:v></c:pt></c:strCache></c:strRef></c:cat>' +
        '<c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f><c:numCache><c:formatCode>General</c:formatCode>' +
        '<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>-20</c:v></c:pt>' +
        '<c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val>' +
        '<c:smooth val="1"/></c:ser>',
    ]);
  });

  test('is the long form of addSeries()', () => {
    const short = new Chart('column');
    short.addSeries({ categories, values: 'Data!$A$1:$A$3', name: '=Data!$B$1' });
    const long = new Chart('column');

    expect(long.pushSeries(newSeries().setCategories(categories).setName('=Data!$B$1'))).toBe(long);
    expect(chartXml(long)).toBe(chartXml(short));
  });

  test('can be combined with addSeries()', () => {
    const chart = new Chart('column');
    chart.addSeries({ values: 'Data!$A$1:$A$2', name: 'First' });
    chart.pushSeries(newSeries().setName('Second').deleteFromLegend(true));
    const xml = chartXml(chart);

    expect(xml.match(/<c:tx><c:v>\w+/g)).toEqual(['<c:tx><c:v>First', '<c:tx><c:v>Second']);
    expect(xml).toContain('<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>');
  });

  test('needs values, and X values in a scatter chart', () => {
    expect(() => new Chart('line').pushSeries(new ChartSeries())).toThrow(
      invalidArg('A chart series needs values: call setValues()'),
    );
    expect(() => new Chart('scatter').pushSeries(newSeries())).toThrow(
      invalidArg('A series of a scatter chart needs its X values: call setCategories()'),
    );
    expect(seriesXml('scatter', newSeries().setCategories('Data!$A$1:$A$3'))[0]).toContain(
      '<c:xVal><c:numRef><c:f>Data!$A$1:$A$3</c:f>',
    );
  });

  test('keeps copies, and is copied into the chart', () => {
    const fill = red();
    const marker = new ChartMarker().setType('star').setFormat(fill);
    const point = new ChartPoint().setFormat(fill);
    const label = new ChartDataLabel().showValue().setFormat(fill);
    const custom = new ChartDataLabel().setValue('Custom');
    const series = newSeries()
      .setFormat(fill)
      .setMarker(marker)
      .setPoints([point])
      .setDataLabel(label)
      .setCustomDataLabels([custom]);
    const expected = seriesXml('line', series);

    fill.setColor('blue');
    marker.setType('x').setSize(20);
    point.setFormat(fill);
    label.showSeriesName().setFormat(fill);
    custom.setValue('Changed');
    expect(seriesXml('line', series)).toEqual(expected);

    const chart = newChart('line', series);
    series.setName('Later').setMarker(marker).setPoints([]).setValues('Data!$A$1');
    expect(chartXml(chart).match(/<c:ser>.*?<\/c:ser>/gs)).toEqual(expected);
    expect(chartXml(chart.pushSeries(series)).match(/<c:v>Later<\/c:v>/g)).toHaveLength(1);
  });

  test.each(['addWorksheet', 'addWorksheetWithConstantMemory', 'addWorksheetWithLowMemory'])(
    'refers to the data of a worksheet from %s()',
    (addWorksheet) => {
      const workbook = new Workbook();
      const worksheet = workbook[addWorksheet]();
      worksheet.setName('Data').writeColumn(0, 0, [1, 2, 3]);
      const labels = [new ChartDataLabel().setValue('=Data!$A$1')];
      worksheet.insertChart(0, 4, newChart('line', newSeries().setCustomDataLabels(labels)));
      const xml = readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');

      expect(xml).toContain('<c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f>');
      expect(xml).toContain('<c:tx><c:strRef><c:f>Data!$A$1</c:f>');
    },
  );
});

describe('Chart ranges', () => {
  test.each([
    ['Data!$A$1:$A$3', 'Data', 'Data!$A$1:$A$3'],
    ['=Data!$A$1:$A$3', 'Data', 'Data!$A$1:$A$3'],
    ['Data!A1:$A3', 'Data', 'Data!$A$1:$A$3'],
    ['Data!$A$1:$C$1', 'Data', 'Data!$A$1:$C$1'],
    ['Data!$A$1', 'Data', 'Data!$A$1'],
    ['=(Data!A1:A3)', 'Data', 'Data!$A$1:$A$3'],
    ['Data!$XFD$1048576', 'Data', 'Data!$XFD$1048576'],
    ["'Data'!$A$1:$A$3", 'Data', 'Data!$A$1:$A$3'],
    ["'Sales 2026'!$A$1:$A$3", 'Sales 2026', "'Sales 2026'!$A$1:$A$3"],
    ['Sales 2026!$A$1:$A$3', 'Sales 2026', "'Sales 2026'!$A$1:$A$3"],
    ["'It''s 100%!'!$A$1:$A$3", "It's 100%!", "'It''s 100%!'!$A$1:$A$3"],
    ["'North, South'!$A$1:$A$3", 'North, South', "'North, South'!$A$1:$A$3"],
  ])('takes %s', (range, sheetName, formula) => {
    const series = new ChartSeries().setValues(range).setCategories(range).setName(`=${formula}`);
    const xml = chartXml(newChart('column', series), sheetName);

    const escaped = formula.replaceAll("'", '&apos;');
    const formulas = xml.match(/<c:f>.*?<\/c:f>/g).map((each) => each.replaceAll("'", '&apos;'));
    expect(formulas).toEqual(Array(3).fill(`<c:f>${escaped}</c:f>`));
  });

  test.each(['Data', "It's 100%!", 'Sales, 2026'])(
    'takes worksheetRangeAbsolute() of the worksheet %s',
    (sheetName) => {
      const values = worksheetRangeAbsolute(sheetName, 0, 0, 2, 0);
      const xml = chartXml(newChart('column', new ChartSeries().setValues(values)), sheetName);

      // The values were found, so the name was understood.
      expect(xml).toContain('<c:pt idx="2"><c:v>30</c:v></c:pt>');
    },
  );

  test.each([
    ['=(Data!A1:A2,Data!$A$3)', '(Data!$A$1:$A$2,Data!$A$3)'],
    ["('A, b'!A1:A2,'A, b'!A4)", "('A, b'!$A$1:$A$2,'A, b'!$A$4)"],
    ['=Table1[Sales]', 'Table1[Sales]'],
    ["=Table1[[#Data],[Sales ']]]", "Table1[[#Data],[Sales ']]]"],
  ])('writes %s without cached data', (range, formula) => {
    const [xml] = seriesXml('column', new ChartSeries().setValues(range));

    expect(xml.replaceAll('&apos;', "'")).toContain(
      `<c:val><c:numRef><c:f>${formula}</c:f></c:numRef></c:val>`,
    );
  });

  test.each([
    ['', 'It needs a worksheet name'],
    ['$A$1:$A$3', 'It needs a worksheet name'],
    ['!$A$1:$A$3', 'It needs a worksheet name'],
    ["'Data!$A$1", 'The quotes around the worksheet name are incomplete'],
    ["'Data'$A$1", 'The quotes around the worksheet name are incomplete'],
    ["'It's'!$A$1", 'The quotes around the worksheet name are incomplete'],
    ['A/B!$A$1', 'cannot contain'],
    ['Data!Sales', 'must be in upper case'],
    ['Data!a1:a3', 'The column of a1 must be in upper case'],
    ['Data!$A:$A', 'Invalid cell reference: $A'],
    ['Data!$A$0', 'Invalid cell reference: $A$0'],
    ['Data!$A$1:', 'Invalid cell reference: '],
    ['Data!$A$1:$A$2:$A$3', 'Invalid cell reference: $A$2:$A$3'],
    ['Data!$A$1048577', 'Invalid cell reference: $A$1048577'],
    ['Data!$XFE$1', 'Invalid cell reference: $XFE$1'],
    ['Data!$A$3:$A$1', 'The first cell must not be after the last one'],
    ['Data!$B$1:$A$1', 'The first cell must not be after the last one'],
    ['Data!$A$1:$B$3', 'It must be one row or one column'],
    ['Data!$A$1,Data!$A$3', 'Several areas must be in parentheses'],
    ['=(Data!$A$1,Data!$A$1:$B$3)', 'It must be one row or one column'],
    ['=(Data!$A$1,)', 'It needs a worksheet name'],
    ['=()', 'It needs a worksheet name'],
    ['=Table1[Sales', 'It needs a worksheet name'],
    ['=Table1[]', 'It needs a worksheet name'],
    ['=Table1[Sales]]', 'It needs a worksheet name'],
    ['=[Book.xlsx]Data!$A$1', 'cannot contain'],
  ])('rejects %j', (range, reason) => {
    expect(() => new ChartSeries().setValues(range)).toThrow(
      invalidArg(`Invalid values range: ${range}. `),
    );
    expect(() => new ChartSeries().setValues(range)).toThrow(invalidArg(reason));
    expect(() => new ChartSeries().setCategories(range)).toThrow(
      invalidArg(`Invalid categories range: ${range}. `),
    );
  });
});

describe('Chart series name', () => {
  test.each(['=Data!$B$1', 'Data!$B$1', 'Data!B1'])('takes the name from the cell %s', (name) => {
    expect(nameXml(newSeries().setName(name))).toBe(
      '<c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:tx>',
    );
  });

  test.each(['Sales', 'Wow!', 'Well done!b2', 'Growth (=5%)'])('takes %s as a text', (name) => {
    expect(nameXml(newSeries().setName(name))).toBe(`<c:tx><c:v>${name}</c:v></c:tx>`);
  });

  test('replaces the name, except a text by a cell reference', () => {
    const series = newSeries().setName('=Data!$B$1').setName('First').setName('Second');
    expect(nameXml(series)).toContain('<c:v>Second</c:v>');

    expect(() => series.setName('=Data!$B$1')).toThrow(
      invalidArg(
        "The cell reference =Data!$B$1 can't replace the text of a chart series: clear the text with an empty string first",
      ),
    );
    expect(nameXml(series)).toContain('<c:v>Second</c:v>');

    expect(nameXml(series.setName(''))).toBeUndefined();
    expect(nameXml(series.setName('=Data!$B$1'))).toContain('<c:f>Data!$B$1</c:f>');
    expect(nameXml(series.setName('=Data!$B$2'))).toContain('<c:f>Data!$B$2</c:f>');
  });

  test.each(['=Sales', '=Data!B', '=Data!$A$1:$B$2', 'Data!$A$1:$B$2'])('rejects %s', (name) => {
    const message = invalidArg(`Invalid cell reference for the text of a chart series: ${name}. I`);
    expect(() => newSeries().setName(name)).toThrow(message);
  });
});

describe('Chart series format', () => {
  test('sets the colors of points', () => {
    const [xml] = seriesXml('pie', newSeries().setPointColors(['red', '#00FF00', 'theme:4:0']));

    expect(xml.match(/<c:dPt>.*?<\/c:dPt>/g)).toEqual([
      `<c:dPt><c:idx val="0"/><c:spPr>${redFill}</c:spPr></c:dPt>`,
      '<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></c:spPr></c:dPt>',
      '<c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr></c:dPt>',
    ]);
  });

  test('uses the last points or point colors', () => {
    const series = newSeries()
      .setPointColors(['red', 'red', 'red'])
      .setPoints([new ChartPoint().setFormat(red()).setFormat(new ChartFormat().setNoFill())]);
    expect(seriesXml('pie', series)[0].match(/<c:dPt>.*?<\/c:dPt>/g)).toEqual([
      '<c:dPt><c:idx val="0"/><c:spPr><a:noFill/></c:spPr></c:dPt>',
    ]);
    expect(seriesXml('pie', series.setPoints([]))[0]).not.toContain('<c:dPt>');
  });

  test('rejects points that the values do not have', () => {
    const colors = ['red', 'red', 'red', 'red'];
    const message = invalidArg(
      'The chart series has points or custom data labels for 4 points, but its values have 3',
    );
    expect(() => newChart('pie', newSeries().setPointColors(colors))).toThrow(message);
    const points = colors.map(() => new ChartPoint());
    expect(() => newChart('pie', newSeries().setPoints(points))).toThrow(message);
    const labels = colors.map((color) => new ChartDataLabel().setValue(color));
    expect(() => newChart('pie', newSeries().setCustomDataLabels(labels))).toThrow(message);

    const areas = new ChartSeries().setValues('=(Data!$A$1,Data!$A$3)');
    expect(seriesXml('pie', areas.setPointColors(['red']))[0]).toContain('<c:dPt>');
    expect(() => newChart('pie', areas.setPointColors(['red', 'blue']))).toThrow(
      invalidArg('Only the first point can have a format or custom data label'),
    );
  });

  test('sets the gap and overlap of bars and columns, also apart for the secondary axis', () => {
    const xml = chartXml(
      newChart(
        'column',
        newSeries().setGap(0).setOverlap(-100),
        newSeries().setSecondaryAxis(true).setGap(500).setOverlap(100),
      ),
    );
    expect(xml.match(/<c:gapWidth.*?<c:overlap.*?>/g)).toEqual([
      '<c:gapWidth val="0"/><c:overlap val="-100"/>',
      '<c:gapWidth val="500"/><c:overlap val="100"/>',
    ]);

    const line = chartXml(newChart('line', newSeries().setGap(0).setOverlap(50)));
    expect(line).not.toMatch(/gapWidth|overlap/);
  });

  test.each([-1, 501, 1.5, 65536, Number.NaN])('rejects a gap of %s', (gap) => {
    expect(() => newSeries().setGap(gap)).toThrow(
      invalidArg(`Chart series gap must be a whole number from 0 to 500, got ${gap}`),
    );
  });

  test.each([-101, 101, 0.5, 256, Number.NaN])('rejects an overlap of %s', (overlap) => {
    expect(() => newSeries().setOverlap(overlap)).toThrow(
      invalidArg(`Chart series overlap must be a whole number from -100 to 100, got ${overlap}`),
    );
  });

  test('rejects the default gap next to another one', () => {
    const message = invalidArg(
      "A chart series can't have the default gap of 150 if another one sets the gap to 50",
    );
    expect(() =>
      chartXml(newChart('bar', newSeries().setGap(50), newSeries().setGap(150))),
    ).toThrow(message);
    expect(() =>
      chartXml(
        newChart('bar', newSeries().setGap(150).setSecondaryAxis(true), newSeries().setGap(50)),
      ),
    ).toThrow(message);

    expect(chartXml(newChart('bar', newSeries().setGap(150), newSeries().setGap(50)))).toContain(
      '<c:gapWidth val="50"/>',
    );
    expect(chartXml(newChart('bar', newSeries().setGap(150)))).not.toContain('<c:gapWidth');
  });

  test('turns smooth lines on and off', () => {
    const smooth = '<c:smooth val="1"/>';
    expect(seriesXml('line', newSeries())[0]).not.toContain(smooth);
    expect(seriesXml('line', newSeries().setSmooth(true))[0]).toContain(smooth);

    const scatter = newSeries().setCategories('Data!$A$1:$A$3');
    expect(seriesXml('scatterSmooth', scatter)[0]).toContain(smooth);
    expect(seriesXml('scatterSmooth', scatter.setSmooth(false))[0]).not.toContain(smooth);
    expect(seriesXml('scatter', scatter.setSmooth(true))[0]).toContain(smooth);
    expect(seriesXml('column', newSeries().setSmooth(true))[0]).not.toContain('c:smooth');
  });

  test('inverts negative values', () => {
    expect(seriesXml('column', newSeries().setInvertIfNegative())[0]).toContain(
      '<c:order val="0"/><c:invertIfNegative val="1"/><c:val>',
    );

    const series = newSeries().setFormat(new ChartSolidFill().setColor('green'));
    const [xml] = seriesXml('barStacked', series.setInvertIfNegativeColor('red'));
    expect(xml).toContain('<c:invertIfNegative val="1"/>');
    expect(xml).toMatch(
      new RegExp(`</c:val><c:extLst>.*<c14:invertSolidFillFmt>.*${redFill}.*</c:extLst></c:ser>$`),
    );
  });

  test('rejects an inverted color without a solid fill', () => {
    const message = invalidArg('The color for negative values needs a series with a solid fill');
    const series = newSeries().setInvertIfNegativeColor('red');
    expect(() => newChart('column', series)).toThrow(message);
    expect(() => newChart('column', series.setFormat(new ChartFormat().setNoFill()))).toThrow(
      message,
    );
    const solid = new ChartFormat().setSolidFill(red());
    expect(chartXml(newChart('column', series.setFormat(solid)))).toContain('invertSolidFillFmt');
  });

  test.each(['area', 'doughnut', 'line', 'pie', 'radar', 'scatter', 'stock'])(
    'rejects inverted values in %s charts',
    (type) => {
      const series = newSeries().setCategories('Data!$A$1:$A$3').setInvertIfNegative();
      expect(() => newChart(type, series)).toThrow(
        invalidArg('Only the series of bar and column charts can be inverted if negative'),
      );
    },
  );

  test('plots a series on the secondary axis', () => {
    const xml = chartXml(
      newChart('line', newSeries(), newSeries().setName('Second').setSecondaryAxis(true)),
    );
    const [primary, secondary] = xml.match(/<c:lineChart>.*?<\/c:lineChart>/g);
    expect(secondary).toContain('<c:v>Second</c:v>');
    expect(axisIds(primary)).toHaveLength(2);
    expect(axisIds(secondary)).not.toEqual(axisIds(primary));
    expect(xml.match(/<c:(cat|val)Ax>/g)).toHaveLength(4);

    const back = newSeries().setSecondaryAxis(true).setSecondaryAxis(false);
    expect(chartXml(newChart('line', back)).match(/<c:(cat|val)Ax>/g)).toHaveLength(2);
  });

  test('rejects a chart with all series on the secondary axis', () => {
    const chart = newChart('line', newSeries().setSecondaryAxis(true));
    const message = invalidArg('A chart needs a series on the primary axis');
    expect(() => chartXml(chart)).toThrow(message);
    expect(() => new Workbook().addWorksheet().insertChartWithOffset(0, 0, chart, 1, 1)).toThrow(
      message,
    );
    expect(chartXml(chart.pushSeries(newSeries()))).toContain('<c:lineChart>');
  });

  test('deletes a series from the legend, and shows it again', () => {
    const hidden = newSeries().deleteFromLegend(true);
    const entry = '<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>';
    expect(chartXml(newChart('column', newSeries(), hidden))).toContain(entry);
    expect(chartXml(newChart('column', newSeries(), hidden.deleteFromLegend(false)))).not.toContain(
      '<c:legendEntry>',
    );
  });

  test('rejects deleting a series from a legend where another entry would go', () => {
    const hidden = () => newSeries().deleteFromLegend(true);
    for (const type of ['pie', 'doughnut']) {
      expect(() => newChart(type, hidden())).toThrow(
        invalidArg(`The legend of ${type} charts has the points and not the series`),
      );
    }

    const secondary = newSeries().setSecondaryAxis(true);
    expect(() => chartXml(newChart('line', secondary, hidden()))).toThrow(
      invalidArg('add the series on the secondary axis after the others'),
    );
    expect(chartXml(newChart('line', hidden(), secondary))).toContain(
      '<c:legendEntry><c:idx val="0"/>',
    );
  });
});

describe('Chart markers', () => {
  test.each([
    ['square', 'square'],
    ['diamond', 'diamond'],
    ['triangle', 'triangle'],
    ['x', 'x'],
    ['star', 'star'],
    ['shortDash', 'dot'],
    ['longDash', 'dash'],
    ['circle', 'circle'],
    ['plusSign', 'plus'],
  ])('writes the type %s', (type, symbol) => {
    expect(markerXml(new ChartMarker().setType(type))).toBe(
      `<c:marker><c:symbol val="${symbol}"/></c:marker>`,
    );
  });

  test('uses the last of a type, none and automatic', () => {
    const none = '<c:marker><c:symbol val="none"/></c:marker>';
    expect(markerXml(new ChartMarker().setType('x').setNone())).toBe(none);
    expect(markerXml(new ChartMarker().setNone().setType('x'))).toContain('val="x"');
    expect(markerXml(new ChartMarker().setAutomatic().setNone())).toBe(none);
    expect(markerXml(new ChartMarker().setType('x').setAutomatic())).toBeUndefined();

    // Without a marker, a line chart has none.
    expect(seriesXml('line', newSeries())[0]).toContain(none);
  });

  test.each([2, 72])('writes the size %s', (size) => {
    expect(markerXml(new ChartMarker().setType('x').setSize(size))).toBe(
      `<c:marker><c:symbol val="x"/><c:size val="${size}"/></c:marker>`,
    );
  });

  test.each([1, 73, 7.5, 258, Number.NaN])('rejects the size %s', (size) => {
    expect(() => new ChartMarker().setSize(size)).toThrow(
      invalidArg(`Chart marker size must be a whole number from 2 to 72, got ${size}`),
    );
  });

  test('rejects an unknown type and incomplete markers', () => {
    expect(() => new ChartMarker().setType('dot')).toThrow(
      invalidArg("Invalid chart marker type: dot. Use 'square', 'diamond'"),
    );
    expect(() => newSeries().setMarker(new ChartMarker().setSize(5))).toThrow(
      invalidArg('A chart marker needs a type: call setType(), setAutomatic() or setNone()'),
    );
    const message = invalidArg("An automatic chart marker can't have a size or format");
    const automatic = new ChartMarker().setAutomatic();
    expect(() => newSeries().setMarker(automatic.setSize(5))).toThrow(message);
    expect(() => newSeries().setMarker(new ChartMarker().setFormat(red()).setAutomatic())).toThrow(
      message,
    );
  });

  test.each(['line', 'radar', 'scatter', 'stock'])('writes markers in %s charts', (type) => {
    const series = newSeries()
      .setCategories('Data!$A$1:$A$3')
      .setMarker(new ChartMarker().setType('circle'));
    expect(seriesXml(type, series)[0]).toContain('<c:marker><c:symbol val="circle"/></c:marker>');
  });

  test.each([
    ['area', 'area'],
    ['bar', 'bar and column'],
    ['columnStacked', 'stacked bar and column'],
    ['doughnut', 'doughnut'],
    ['pie', 'pie'],
  ])('rejects markers in %s charts', (type, name) => {
    const message = invalidArg(`The series of ${name} charts can't have markers`);
    expect(() =>
      newChart(type, newSeries().setMarker(new ChartMarker().setType('circle'))),
    ).toThrow(message);
    expect(() => newChart(type, newSeries().setMarker(new ChartMarker().setNone()))).toThrow(
      message,
    );

    // There is nothing to write for automatic ones.
    const automatic = newSeries().setMarker(new ChartMarker().setAutomatic());
    expect(seriesXml(type, automatic)[0]).not.toContain('<c:marker>');
  });
});

describe('Chart data labels', () => {
  test.each([
    ['center', 'line', 'ctr'],
    ['left', 'line', 'l'],
    ['above', 'stock', 't'],
    ['below', 'scatter', 'b'],
    ['center', 'columnStacked', 'ctr'],
    ['insideBase', 'column', 'inBase'],
    ['insideEnd', 'barPercentStacked', 'inEnd'],
    ['outsideEnd', 'pie', 'outEnd'],
    // What Excel does by default isn't written.
    ['right', 'line', undefined],
    ['outsideEnd', 'column', undefined],
    ['bestFit', 'pie', undefined],
    ['default', 'line', undefined],
    ['default', 'doughnut', undefined],
  ])('writes the position %s in a %s chart', (position, type, value) => {
    const series = newSeries()
      .setCategories('Data!$A$1:$A$3')
      .setDataLabel(new ChartDataLabel().showValue().setPosition('center').setPosition(position));
    const xml = labelsXml(type, series);

    expect(/<c:dLblPos val="(\w+)"\/>/.exec(xml)?.[1]).toBe(value);
    expect(xml).toContain('<c:showVal val="1"/>');
  });

  test.each([
    ['area', 'center', 'area', 'They only have the default one'],
    ['doughnut', 'bestFit', 'doughnut', 'They only have the default one'],
    ['radar', 'center', 'radar', 'They only have the default one'],
    [
      'column',
      'above',
      'bar and column',
      "Use 'default', 'center', 'insideBase', 'insideEnd', 'outsideEnd'",
    ],
    [
      'barStacked',
      'outsideEnd',
      'stacked bar and column',
      "Use 'default', 'center', 'insideBase', 'insideEnd'",
    ],
    [
      'line',
      'bestFit',
      'line and stock',
      "Use 'default', 'center', 'right', 'left', 'above', 'below'",
    ],
    ['pie', 'insideBase', 'pie', "Use 'default', 'center', 'insideEnd', 'outsideEnd', 'bestFit'"],
  ])('rejects labels of %s charts with the position %s', (type, position, name, valid) => {
    const message = invalidArg(
      `The data labels of ${name} charts can't have the position '${position}'. ${valid}`,
    );
    const placed = new ChartDataLabel().showValue().setPosition(position);
    expect(() => newChart(type, newSeries().setDataLabel(placed))).toThrow(message);
    expect(() => newChart(type, newSeries().setCustomDataLabels([placed]))).toThrow(message);
  });

  test('writes what a label shows', () => {
    const shown = (dataLabel) =>
      labelsXml('pie', newSeries().setDataLabel(dataLabel)).match(/(?<=<c:show)\w+/g);

    expect(shown(new ChartDataLabel())).toEqual(['Val']);
    expect(shown(new ChartDataLabel().showValue())).toEqual(['Val']);
    expect(shown(new ChartDataLabel().showYValue())).toEqual(['Val']);
    expect(shown(new ChartDataLabel().showCategoryName())).toEqual(['CatName']);
    expect(shown(new ChartDataLabel().showXValue())).toEqual(['CatName']);
    expect(shown(new ChartDataLabel().showPercentage())).toEqual(['Percent']);
    expect(shown(new ChartDataLabel().showPercentage().showLeaderLines())).toEqual([
      'Percent',
      'LeaderLines',
    ]);
    expect(shown(new ChartDataLabel().showValue().showSeriesName().showLegendKey())).toEqual([
      'LegendKey',
      'Val',
      'SerName',
    ]);
    expect(
      labelsXml('line', newSeries().setDataLabel(new ChartDataLabel().showLeaderLines())),
    ).toContain('<c15:showLeaderLines val="1"/>');
  });

  test('rejects a series label with only the series name or legend key', () => {
    const message = invalidArg("can't show only the series name or legend key");
    expect(() => newSeries().setDataLabel(new ChartDataLabel().showSeriesName())).toThrow(message);
    expect(() => newSeries().setDataLabel(new ChartDataLabel().showLegendKey())).toThrow(message);
    expect(
      labelsXml('line', newSeries().setCustomDataLabels([new ChartDataLabel().showSeriesName()])),
    ).toContain('<c:showSerName val="1"/></c:dLbl>');
  });

  test('writes the number format, format and font', () => {
    const dataLabel = new ChartDataLabel()
      .showValue()
      .setNumFormat('0.0"%"')
      .setFormat(red())
      .setFont(new ChartFont().setBold());
    expect(labelsXml('line', newSeries().setDataLabel(dataLabel))).toBe(
      `<c:numFmt formatCode="0.0&quot;%&quot;" sourceLinked="0"/><c:spPr>${redFill}</c:spPr>` +
        '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr b="1" i="0"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>' +
        '<c:showVal val="1"/>',
    );
    dataLabel.setNumFormat('').setFormat(new ChartFormat());
    expect(labelsXml('line', newSeries().setDataLabel(dataLabel))).not.toMatch(/numFmt|spPr/);
  });

  test.each([
    [';', '; '],
    ['.', '. '],
    ['\n', '\n '],
    [' ', '  '],
  ])('writes the separator %j, and goes back to a comma', (separator, written) => {
    const dataLabel = new ChartDataLabel().showValue().showCategoryName().setSeparator(separator);
    expect(labelsXml('line', newSeries().setDataLabel(dataLabel))).toContain(
      `<c:separator>${written}</c:separator>`,
    );
    dataLabel.setSeparator(',');
    expect(labelsXml('line', newSeries().setDataLabel(dataLabel))).not.toContain('c:separator');
  });

  test.each(['', '-', ', ', '\t'])('rejects the separator %j', (separator) => {
    expect(() => new ChartDataLabel().setSeparator(separator)).toThrow(
      invalidArg('Invalid chart data label separator: '),
    );
  });

  test('writes custom labels, and the one of the series for the others', () => {
    const series = newSeries()
      .setDataLabel(new ChartDataLabel().showCategoryName())
      .setCustomDataLabels([
        new ChartDataLabel().setValue('Start'),
        new ChartDataLabel(),
        new ChartDataLabel().setHidden(),
      ]);

    expect(labelsXml('line', series)).toBe(
      '<c:dLbl><c:idx val="0"/><c:layout/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r>' +
        '<a:rPr lang="en-US"/><a:t>Start</a:t></a:r></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl>' +
        '<c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>' +
        '<c:showCatName val="1"/>',
    );
  });

  test('shows the value next to custom labels by default', () => {
    const xml = labelsXml(
      'line',
      newSeries().setCustomDataLabels([new ChartDataLabel().setHidden()]),
    );
    expect(xml).toMatch(/<\/c:dLbl><c:showVal val="1"\/>$/);
  });

  test('takes the value of a custom label from a cell', () => {
    const custom = new ChartDataLabel().setValue('=Data!$B$2');
    expect(customLabelXml(custom)).toContain(
      '<c:tx><c:strRef><c:f>Data!$B$2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>South</c:v>',
    );

    custom.setValue('Text');
    expect(() => custom.setValue('=Data!$B$2')).toThrow(
      invalidArg("The cell reference =Data!$B$2 can't replace the text of a chart data label"),
    );
    expect(() => custom.setValue('=B2')).toThrow(
      invalidArg('Invalid cell reference for the text of a chart data label: =B2. '),
    );
    expect(customLabelXml(custom)).toContain('<a:t>Text</a:t>');
    expect(customLabelXml(custom.setValue(''))).toContain(
      '<c:layout/><c:showVal val="1"/></c:dLbl>',
    );
    expect(customLabelXml(custom.setValue('=Data!$B$3'))).toContain('<c:f>Data!$B$3</c:f>');
  });

  test('keeps the order of the file format in custom labels with a font', () => {
    const colored = new ChartFont().setColor('red');

    expect(
      customLabelElements(new ChartDataLabel().showValue().setFont(new ChartFont().setBold())),
    ).toEqual(['dLbl', 'idx', 'spPr', 'txPr', 'showVal']);
    expect(
      customLabelElements(
        new ChartDataLabel().setValue('=Data!$B$1').setFont(colored).setFormat(red()),
      ),
    ).toEqual(['dLbl', 'idx', 'layout', 'tx', 'spPr', 'txPr', 'showVal']);
    expect(
      customLabelElements(new ChartDataLabel().showValue().setNumFormat('0.0').setFont(colored)),
    ).toEqual(['dLbl', 'idx', 'numFmt', 'txPr', 'showVal']);
    const bold = new ChartFont().setBold();
    const reference = new ChartDataLabel().setValue('=Data!$B$1').setFont(bold);
    expect(customLabelElements(reference).join(' ')).toBe('dLbl idx layout tx spPr txPr showVal');
    expect(customLabelElements(reference.setNumFormat('0.0')).join(' ')).toBe(
      'dLbl idx layout tx numFmt spPr txPr showVal',
    );
    // The font of a text is inside the text.
    const text = customLabelXml(new ChartDataLabel().setValue('Text').setFont(bold));
    expect(text).toContain('<a:r><a:rPr lang="en-US" b="1"/><a:t>Text</a:t></a:r>');
    expect(text).not.toContain('<c:spPr>');
  });

  test('rejects custom labels that would be wrong in the file', () => {
    const bold = new ChartFont().setBold();
    const needsColor = invalidArg(
      'The font of a custom data label with a number format but without a value needs a color',
    );
    expect(() =>
      newSeries().setCustomDataLabels([
        new ChartDataLabel().showValue().setNumFormat('0').setFont(bold),
      ]),
    ).toThrow(needsColor);
    expect(() =>
      newSeries().setCustomDataLabels([new ChartDataLabel().setPosition('above')]),
    ).toThrow(invalidArg('A custom data label needs something to show'));
    expect(() =>
      newSeries().setCustomDataLabels([new ChartDataLabel().showValue().showLeaderLines()]),
    ).toThrow(invalidArg("A custom data label can't have leader lines"));
    expect(() => newSeries().setCustomDataLabels([])).toThrow(
      invalidArg('The custom data labels of a chart series must not be empty'),
    );
  });

  test('rejects a value or hiding for the whole series', () => {
    const message = invalidArg('Only a custom data label can have a value or be hidden');
    expect(() => newSeries().setDataLabel(new ChartDataLabel().setValue('Text'))).toThrow(message);
    expect(() => newSeries().setDataLabel(new ChartDataLabel().setHidden())).toThrow(message);
  });

  test('copies a label with toCustom()', () => {
    const common = new ChartDataLabel().setFont(new ChartFont().setColor('red'));
    const first = common.toCustom();
    expect(first).toBeInstanceOf(ChartDataLabel);
    first.setValue('First');
    const xml = labelsXml(
      'line',
      newSeries().setCustomDataLabels([first, common.toCustom().setValue('Second')]),
    );

    expect(xml.match(/<a:t>\w+/g)).toEqual(['<a:t>First', '<a:t>Second']);
    expect(xml.match(new RegExp(`<a:rPr lang="en-US">${redFill}`, 'g'))).toHaveLength(2);
  });

  test('rejects unknown positions, and formats that are incomplete', () => {
    expect(() => new ChartDataLabel().setPosition('top')).toThrow(
      invalidArg("Invalid chart data label position: top. Use 'default', 'center'"),
    );
    for (const element of [
      newSeries(),
      new ChartDataLabel(),
      new ChartMarker(),
      new ChartPoint(),
    ]) {
      expect(() => element.setFormat(new ChartGradientFill())).toThrow(
        invalidArg('A chart gradient fill needs stops'),
      );
    }
    for (const call of [
      () => newSeries().setPointColors(['red', 'no color']),
      () => newSeries().setInvertIfNegativeColor('no color'),
    ]) {
      expect(call).toThrow(invalidArg('no color'));
    }
  });
});
