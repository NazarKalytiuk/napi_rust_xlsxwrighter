/**
 * Tests for the error bars of chart series.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartErrorBars,
  ChartFormat,
  ChartLine,
  ChartSeries,
  ChartSolidFill,
  ChartTrendline,
  Workbook,
} from '../wrapper.ts';
import { childElements, readXlsxPart } from './test-helpers.mjs';

/** A series with the three values of the worksheet `Data`. */
function newSeries() {
  return new ChartSeries().setCategories('Data!$A$1:$A$3').setValues('Data!$A$1:$A$3');
}

/** The XML of `chart`, inserted next to its data. */
function chartXml(chart) {
  const workbook = new Workbook();
  workbook
    .addWorksheet('Data')
    .writeColumn(0, 0, [10, 20, 30])
    .writeColumn(0, 1, [1, 2, 3])
    .writeColumn(0, 2, [4, 'n/a', 6])
    .insertChart(0, 4, chart);
  return readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
}

/** The `<c:errBars>` elements of a chart. */
function allErrorBarsXml(chart) {
  return chartXml(chart).match(/<c:errBars>.*?<\/c:errBars>/g) ?? [];
}

/** The Y error bars of a series in a column chart. */
function errorBarsXml(errorBars) {
  return allErrorBarsXml(new Chart('column').pushSeries(newSeries().setYErrorBars(errorBars)))[0];
}

/** The XML of a custom range with its values. */
function rangeXml(range, values) {
  const points = values.map((value, index) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`);
  return (
    `<c:numRef><c:f>${range}</c:f><c:numCache><c:formatCode>General</c:formatCode>` +
    `<c:ptCount val="${values.length}"/>${points.join('')}</c:numCache></c:numRef>`
  );
}

/** Error bars with a fixed length. */
function fixed(value) {
  return new ChartErrorBars().setType('fixedValue', value);
}

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

describe('Chart error bars', () => {
  test('show the standard error in both directions by default', () => {
    const xml = '<c:errBars><c:errBarType val="both"/><c:errValType val="stdErr"/></c:errBars>';
    expect(errorBarsXml(new ChartErrorBars())).toBe(xml);
    expect(
      errorBarsXml(new ChartErrorBars().setType('fixedValue', 1).setType('standardError')),
    ).toBe(xml);
  });

  test.each([
    ['fixedValue', 0.5, 'fixedVal'],
    ['percentage', 5, 'percentage'],
    ['percentage', 0, 'percentage'],
    ['standardDeviation', 1.5, 'stdDev'],
    ['standardDeviation', 0, 'stdDev'],
  ])('write the type %s with the number %s', (type, number, value) => {
    expect(errorBarsXml(new ChartErrorBars().setType(type, number))).toBe(
      `<c:errBars><c:errBarType val="both"/><c:errValType val="${value}"/><c:val val="${number}"/></c:errBars>`,
    );
  });

  test('write custom ranges with their values', () => {
    const errorBars = new ChartErrorBars().setType('custom', '=Data!B1:B3', 'Data!$C$1:$C$3');
    expect(errorBarsXml(errorBars)).toBe(
      '<c:errBars><c:errBarType val="both"/><c:errValType val="cust"/>' +
        `<c:plus>${rangeXml('Data!$B$1:$B$3', [1, 2, 3])}</c:plus>` +
        // Excel takes texts for zero.
        `<c:minus>${rangeXml('Data!$C$1:$C$3', [4, 0, 6])}</c:minus></c:errBars>`,
    );
  });

  test('take custom ranges of one cell, several areas and table columns', () => {
    const single = new ChartErrorBars().setType('custom', 'Data!$B$1', 'Data!$B$2');
    expect(errorBarsXml(single)).toContain(
      `<c:plus>${rangeXml('Data!$B$1', [1])}</c:plus><c:minus>${rangeXml('Data!$B$2', [2])}</c:minus>`,
    );
    const others = new ChartErrorBars().setType('custom', '=(Data!B1,Data!B3)', '=Errors[Low]');
    expect(errorBarsXml(others)).toContain(
      '<c:plus><c:numRef><c:f>(Data!$B$1,Data!$B$3)</c:f></c:numRef></c:plus>' +
        '<c:minus><c:numRef><c:f>Errors[Low]</c:f></c:numRef></c:minus>',
    );
  });

  test('forget custom ranges when they get another type', () => {
    const errorBars = new ChartErrorBars().setType('custom', 'Missing!$A$1', 'Missing!$A$2');
    expect(() => errorBarsXml(errorBars)).toThrow("Unknown worksheet name 'Missing'");
    expect(errorBarsXml(errorBars.setType('percentage', 10))).toContain('<c:val val="10"/>');
  });

  test.each(['both', 'minus', 'plus'])('write the direction %s', (direction) => {
    expect(errorBarsXml(new ChartErrorBars().setDirection(direction))).toContain(
      `<c:errBars><c:errBarType val="${direction}"/>`,
    );
  });

  test('write the end cap and line in the order of the file format', () => {
    const errorBars = new ChartErrorBars()
      .setType('percentage', 5)
      .setEndCap(false)
      .setFormat(new ChartLine().setColor('red').setWidth(1));
    const xml = errorBarsXml(errorBars);
    expect(childElements(xml)).toEqual(['errBarType', 'errValType', 'noEndCap', 'val', 'spPr']);
    expect(xml).toContain('<c:noEndCap val="1"/>');
    expect(xml).toContain(
      '<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>',
    );
    expect(errorBarsXml(errorBars.setEndCap(true).setFormat(new ChartFormat()))).toBe(
      errorBarsXml(new ChartErrorBars().setType('percentage', 5)),
    );
  });

  test('are copied by the series', () => {
    const errorBars = new ChartErrorBars();
    const series = newSeries().setYErrorBars(errorBars);
    errorBars.setType('fixedValue', 9);
    expect(allErrorBarsXml(new Chart('line').pushSeries(series))[0]).toContain('val="stdErr"');
    series.setYErrorBars(errorBars);
    expect(allErrorBarsXml(new Chart('line').pushSeries(series))[0]).toContain('val="fixedVal"');
  });

  test.each([0, -1])('reject the fixed value %s', (value) => {
    expect(() => new ChartErrorBars().setType('fixedValue', value)).toThrow(
      invalidArg(`The fixed value of chart error bars must be above 0, got ${value}`),
    );
  });

  test.each([
    ['percentage', 'The percentage of chart error bars'],
    ['standardDeviation', 'The standard deviations of chart error bars'],
  ])('reject a negative number for the type %s', (type, name) => {
    expect(() => new ChartErrorBars().setType(type, -0.5)).toThrow(
      invalidArg(`${name} must not be negative, got -0.5`),
    );
  });

  test.each(['fixedValue', 'percentage', 'standardDeviation'])(
    'reject a %s that is not finite, missing or a range',
    (type) => {
      const errorBars = new ChartErrorBars();
      for (const value of [Number.NaN, Number.POSITIVE_INFINITY]) {
        expect(() => errorBars.setType(type, value)).toThrow(invalidArg('must be a finite number'));
      }
      const message = `The chart error bars type '${type}' needs one number`;
      expect(() => errorBars.setType(type)).toThrow(invalidArg(message));
      expect(() => errorBars.setType(type, 'Data!$B$1')).toThrow(invalidArg(message));
      expect(() => errorBars.setType(type, 1, 'Data!$B$1')).toThrow(invalidArg(message));
    },
  );

  test('reject unknown types and directions, and needless values', () => {
    const errorBars = new ChartErrorBars();
    expect(() => errorBars.setType('stdErr')).toThrow(
      invalidArg("Invalid chart error bars type: stdErr. Use 'fixedValue'"),
    );
    expect(() => errorBars.setType('standardError', 1)).toThrow(
      invalidArg("The chart error bars type 'standardError' takes no value"),
    );
    expect(() => errorBars.setDirection('up')).toThrow(
      invalidArg("Invalid chart error bars direction: up. Use 'both', 'minus' or 'plus'"),
    );
  });

  test('reject custom ranges that are missing or invalid', () => {
    const errorBars = new ChartErrorBars();
    const message = "The chart error bars type 'custom' needs two ranges";
    expect(() => errorBars.setType('custom')).toThrow(invalidArg(message));
    expect(() => errorBars.setType('custom', 'Data!$B$1:$B$3')).toThrow(invalidArg(message));
    expect(() => errorBars.setType('custom', 1, 'Data!$B$1')).toThrow(invalidArg(message));
    expect(() => errorBars.setType('custom', 'B1:B3', 'Data!$B$1')).toThrow(
      invalidArg('Invalid plus error bar range: B1:B3. It needs a worksheet name'),
    );
    expect(() => errorBars.setType('custom', 'Data!$B$1', 'Data!$B$1:$C$3')).toThrow(
      invalidArg('Invalid minus error bar range: Data!$B$1:$C$3. It must be one row or one column'),
    );
  });

  test('reject a fill, which a line does not have', () => {
    expect(() => new ChartErrorBars().setFormat(new ChartSolidFill().setColor('red'))).toThrow(
      invalidArg("Error bars can't have a fill: use a ChartLine"),
    );
  });
});

describe('Chart types with error bars', () => {
  test.each([
    ['area', 'y'],
    ['areaStacked', 'y'],
    ['areaPercentStacked', 'y'],
    ['line', 'y'],
    ['lineStacked', 'y'],
    ['linePercentStacked', 'y'],
    ['stock', 'y'],
    // Without a direction, which is vertical for columns ([MS-OI29500] 2.1.1461).
    ['column', undefined],
    ['columnStacked', undefined],
    ['columnPercentStacked', undefined],
  ])('%s: only vertical ones', (type, direction) => {
    const chart = new Chart(type).pushSeries(newSeries().setYErrorBars(fixed(2)));
    const [xml, ...others] = allErrorBarsXml(chart);
    expect(others).toEqual([]);
    expect(xml).toContain('<c:val val="2"/>');
    expect(/<c:errDir val="(\w)"/.exec(xml)?.[1]).toBe(direction);
    expect(() => new Chart(type).pushSeries(newSeries().setXErrorBars(fixed(1)))).toThrow(
      invalidArg('Only the series of bar and scatter charts can have X error bars'),
    );
  });

  test.each(['bar', 'barStacked', 'barPercentStacked'])('%s: only horizontal ones', (type) => {
    const chart = new Chart(type).pushSeries(newSeries().setXErrorBars(fixed(1)));
    expect(allErrorBarsXml(chart)).toEqual([
      '<c:errBars><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:val val="1"/></c:errBars>',
    ]);
    expect(() => new Chart(type).pushSeries(newSeries().setYErrorBars(fixed(2)))).toThrow(
      invalidArg('The series of bar charts have no Y error bars'),
    );
  });

  test.each([
    'scatter',
    'scatterStraight',
    'scatterStraightWithMarkers',
    'scatterSmooth',
    'scatterSmoothWithMarkers',
  ])('%s: both, after the trendline', (type) => {
    const series = newSeries()
      .setYErrorBars(fixed(2))
      .setXErrorBars(fixed(1))
      .setTrendline(new ChartTrendline().setType('linear'));
    const chart = new Chart(type).pushSeries(series);
    const [x, y] = allErrorBarsXml(chart);
    expect(x).toContain('<c:errBars><c:errDir val="x"/><c:errBarType val="both"/>');
    expect(x).toContain('<c:val val="1"/>');
    expect(y).toContain('<c:errBars><c:errDir val="y"/><c:errBarType val="both"/>');
    expect(y).toContain('<c:val val="2"/>');
    expect(chartXml(chart)).toContain(`</c:trendline>${x}${y}<c:xVal>`);
  });

  test.each(['pie', 'doughnut', 'radar', 'radarWithMarkers', 'radarFilled'])('%s: none', (type) => {
    const message = "charts can't have error bars";
    expect(() => new Chart(type).pushSeries(newSeries().setXErrorBars(fixed(1)))).toThrow(
      invalidArg(message),
    );
    expect(() => new Chart(type).pushSeries(newSeries().setYErrorBars(fixed(1)))).toThrow(
      invalidArg(message),
    );
  });

  test('the second chart of a combined one, with the values of custom ranges', () => {
    const custom = new ChartErrorBars().setType('custom', 'Data!$B$1:$B$3', 'Data!$B$1');
    const line = new Chart('line').pushSeries(newSeries().setYErrorBars(custom));
    const chart = new Chart('column').pushSeries(newSeries().setYErrorBars(fixed(2)));
    const [column, second] = allErrorBarsXml(chart.combine(line));
    expect(column).toContain('<c:val val="2"/>');
    expect(second).toContain(`<c:plus>${rangeXml('Data!$B$1:$B$3', [1, 2, 3])}</c:plus>`);
  });
});
