/**
 * Tests for the trendlines of chart series.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartFont,
  ChartFormat,
  ChartLine,
  ChartPoint,
  ChartSeries,
  ChartSolidFill,
  ChartTrendline,
  Workbook,
} from '../wrapper.ts';
import { childElements, readXlsxPart } from './test-helpers.mjs';

/** A series with the six values of the worksheet `Data`. */
function newSeries(trendline) {
  const series = new ChartSeries().setCategories('Data!$A$1:$A$6').setValues('Data!$A$1:$A$6');
  return trendline ? series.setTrendline(trendline) : series;
}

/** A chart with the given series. */
function newChart(type, ...series) {
  const chart = new Chart(type);
  for (const each of series) {
    chart.pushSeries(each);
  }
  return chart;
}

/** The XML of `chart`, inserted next to its data. */
function chartXml(chart) {
  const workbook = new Workbook();
  workbook
    .addWorksheet('Data')
    .writeColumn(0, 0, [10, 20, 30, 40, 50, 60])
    .insertChart(0, 4, chart);
  return readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
}

/** The trendline of a series in a chart, if it is written. */
function trendlineXml(trendline, type = 'line') {
  return /<c:trendline>.*?<\/c:trendline>/.exec(
    chartXml(newChart(type, newSeries(trendline))),
  )?.[0];
}

/** The numbers of the entries that are deleted from the legend of a chart. */
function deletedEntries(chart) {
  return [...chartXml(chart).matchAll(/<c:legendEntry><c:idx val="(\d+)"\/>/g)].map(([, index]) =>
    Number(index),
  );
}

const linear = () => new ChartTrendline().setType('linear');
/** A trendline that isn't in the legend. */
const hidden = () => linear().deleteFromLegend(true);
const red = () => new ChartSolidFill().setColor('red');
const redFillXml = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

describe('Chart trendline types', () => {
  test.each([
    ['exponential', 'exp'],
    ['linear', 'linear'],
    ['logarithmic', 'log'],
    ['power', 'power'],
  ])('writes the type %s', (type, value) => {
    expect(trendlineXml(new ChartTrendline().setType(type))).toBe(
      `<c:trendline><c:trendlineType val="${value}"/></c:trendline>`,
    );
  });

  test.each([2, 3, 4, 5, 6])('writes a polynomial of order %i', (order) => {
    expect(trendlineXml(new ChartTrendline().setType('polynomial', order))).toBe(
      `<c:trendline><c:trendlineType val="poly"/><c:order val="${order}"/></c:trendline>`,
    );
  });

  test.each([2, 5])('writes a moving average with the period %i', (period) => {
    expect(trendlineXml(new ChartTrendline().setType('movingAverage', period))).toBe(
      `<c:trendline><c:trendlineType val="movingAvg"/><c:period val="${period}"/></c:trendline>`,
    );
  });

  test('takes the trendline of a series away with the type none', () => {
    const none = new ChartTrendline().setType('none').setName('Unused').displayEquation(true);
    const series = newSeries(linear().deleteFromLegend(true)).setTrendline(none);
    const xml = chartXml(newChart('line', series));
    expect(xml).not.toContain('<c:trendline>');
    expect(xml).not.toContain('<c:legendEntry>');
    // So a chart that can't have a trendline takes the series.
    expect(chartXml(newChart('pie', series))).toContain('<c:pieChart>');
  });

  test('rejects a trendline without a type', () => {
    expect(() => newSeries(new ChartTrendline().setName('Trend'))).toThrow(
      invalidArg('A chart trendline needs a type: call setType()'),
    );
  });

  test.each([1, 7, 2.5, -2, Number.NaN, Number.POSITIVE_INFINITY])(
    'rejects the polynomial order %s',
    (order) => {
      expect(() => new ChartTrendline().setType('polynomial', order)).toThrow(
        invalidArg('The order of a polynomial trendline must be a whole number from 2 to 6'),
      );
    },
  );

  test.each([1, 256, 2.5, Number.NaN])('rejects the moving average period %s', (period) => {
    expect(() => new ChartTrendline().setType('movingAverage', period)).toThrow(
      invalidArg('The period of a moving average trendline must be a whole number from 2 to 255'),
    );
  });

  test('rejects unknown types, and types with a missing or needless value', () => {
    const trendline = linear();
    expect(() => trendline.setType('cubic')).toThrow(
      invalidArg("Invalid trendline type: cubic. Use 'none', 'exponential'"),
    );
    expect(() => trendline.setType('polynomial')).toThrow(
      invalidArg("The trendline type 'polynomial' needs its order"),
    );
    expect(() => trendline.setType('movingAverage')).toThrow(
      invalidArg("The trendline type 'movingAverage' needs its period"),
    );
    expect(() => trendline.setType('power', 2)).toThrow(
      invalidArg("The trendline type 'power' takes no value"),
    );
    expect(trendlineXml(trendline)).toContain('<c:trendlineType val="linear"/>');
  });

  test('compares a moving average with the number of values', () => {
    const series = newSeries(new ChartTrendline().setType('movingAverage', 6));
    expect(() => newChart('line', series)).toThrow(
      invalidArg('less than the number of values of its chart series: it is 6, and there are 6'),
    );
    expect(chartXml(newChart('line', series.setValues('Data!$A$1:$A$7')))).toContain(
      '<c:period val="6"/>',
    );
    // The number of values in several areas isn't known.
    series.setValues('=(Data!$A$1:$A$2,Data!$A$4)');
    expect(chartXml(newChart('line', series))).toContain('<c:period val="6"/>');
  });
});

describe('Chart trendline settings', () => {
  test('are written in the order of the file format', () => {
    const trendline = new ChartTrendline()
      .setType('polynomial', 2)
      .setName('Sales & more')
      .setFormat(new ChartLine().setColor('red').setWidth(2).setDashType('dash'))
      .setForwardPeriod(1.5)
      .setBackwardPeriod(0.5)
      .setIntercept(-3)
      .displayRSquared(true)
      .displayEquation(true)
      .setLabelFormat(new ChartFormat().setSolidFill(red()).setBorder(new ChartLine()))
      .setLabelFont(new ChartFont().setBold().setColor('red'));
    const xml = trendlineXml(trendline);

    expect(childElements(xml)).toEqual([
      'name',
      'spPr',
      'trendlineType',
      'order',
      'forward',
      'backward',
      'intercept',
      'dispRSqr',
      'dispEq',
      'trendlineLbl',
    ]);
    expect(xml).toContain(
      `<c:name>Sales &amp; more</c:name><c:spPr><a:ln w="25400">${redFillXml}<a:prstDash val="dash"/></a:ln></c:spPr>`,
    );
    expect(xml).toContain(
      '<c:forward val="1.5"/><c:backward val="0.5"/><c:intercept val="-3"/>' +
        '<c:dispRSqr val="1"/><c:dispEq val="1"/>',
    );
    const label = /<c:trendlineLbl>.*<\/c:trendlineLbl>/.exec(xml)[0];
    expect(childElements(label)).toEqual(['layout', 'numFmt', 'spPr', 'txPr']);
    expect(label).toContain(`<c:spPr>${redFillXml}<a:ln/></c:spPr>`);
    expect(label).toMatch(/<a:defRPr b="1"[^>]*>/);
  });

  test('can be turned off again', () => {
    const trendline = linear()
      .setName('Trend')
      .setForwardPeriod(2)
      .setBackwardPeriod(2)
      .displayEquation(true)
      .displayRSquared(true)
      .setLabelFormat(red());
    trendline
      .setName('')
      .setForwardPeriod(0)
      .setBackwardPeriod(0)
      .displayEquation(false)
      .displayRSquared(false)
      .setLabelFormat(new ChartFormat());
    expect(trendlineXml(trendline)).toBe(trendlineXml(linear()));
  });

  test('are copied by the series', () => {
    const trendline = linear();
    const series = newSeries(trendline);
    trendline.setType('power').setName('Later');
    expect(chartXml(newChart('line', series))).toContain(
      '<c:trendline><c:trendlineType val="linear"/></c:trendline>',
    );
  });

  test('have a name that is always a text, which a reference can replace', () => {
    const trendline = linear().setName('Trend').setName('=Data!$A$1');
    expect(trendlineXml(trendline)).toContain('<c:name>=Data!$A$1</c:name>');
  });

  test('show the R-squared value with a formatted label', () => {
    const font = new ChartFont().setBold();
    const xml = trendlineXml(
      linear().displayRSquared(true).setLabelFormat(red()).setLabelFont(font),
    );
    const label = /<c:trendlineLbl>.*<\/c:trendlineLbl>/.exec(xml)[0];
    expect(childElements(label)).toEqual(['layout', 'numFmt', 'spPr', 'txPr']);
    expect(label).toContain(`<c:spPr>${redFillXml}`);
    expect(label).toContain('<a:defRPr b="1"');
    expect(childElements(trendlineXml(linear().displayRSquared(true)))).toEqual([
      'trendlineType',
      'dispRSqr',
      'trendlineLbl',
    ]);
  });

  test('reject a format or font for a label that is not written', () => {
    const message = 'The label of a trendline can only have a format or font if it shows something';
    expect(() => newSeries(linear().setLabelFormat(red()))).toThrow(invalidArg(message));
    expect(() => newSeries(linear().setLabelFont(new ChartFont().setBold()))).toThrow(
      invalidArg(message),
    );
  });

  test('reject a fill, which a line does not have', () => {
    expect(() => linear().setFormat(red())).toThrow(invalidArg("Trendlines can't have a fill"));
  });

  test.each([-1, Number.NaN, Number.POSITIVE_INFINITY])('reject the period %s', (period) => {
    expect(() => linear().setForwardPeriod(period)).toThrow(
      invalidArg('The forward period of a trendline must'),
    );
    expect(() => linear().setBackwardPeriod(period)).toThrow(
      invalidArg('The backward period of a trendline must'),
    );
  });

  test.each([
    ['linear', undefined, -2.5],
    ['polynomial', 3, 0],
    ['exponential', undefined, 0.5],
  ])('set the intercept of the type %s', (type, value, intercept) => {
    const trendline = new ChartTrendline().setType(type, value).setIntercept(intercept);
    expect(trendlineXml(trendline)).toContain(`<c:intercept val="${intercept}"/>`);
  });

  test.each([
    ['logarithmic', undefined],
    ['power', undefined],
    ['movingAverage', 2],
  ])('reject an intercept of the type %s', (type, value) => {
    const trendline = new ChartTrendline().setIntercept(1).setType(type, value);
    expect(() => newSeries(trendline)).toThrow(
      invalidArg('Only exponential, linear and polynomial trendlines can have an intercept'),
    );
  });

  test('reject an intercept that is not a number or that no curve has', () => {
    expect(() => linear().setIntercept(Number.NaN)).toThrow(
      invalidArg('The intercept of a trendline must be a finite number'),
    );
    expect(() => newSeries(new ChartTrendline().setType('exponential').setIntercept(0))).toThrow(
      invalidArg('The intercept of an exponential trendline must be above 0, got 0'),
    );
  });

  test.each([
    ['an equation', (trendline) => trendline.displayEquation(true), 'has no equation'],
    ['an R-squared value', (trendline) => trendline.displayRSquared(true), 'has no equation'],
    ['a forward period', (trendline) => trendline.setForwardPeriod(1), "can't have a forward"],
    ['a backward period', (trendline) => trendline.setBackwardPeriod(1), "can't have a forward"],
  ])('reject %s of a moving average', (_, change, message) => {
    const trendline = change(new ChartTrendline().setType('movingAverage', 2));
    expect(() => newSeries(trendline)).toThrow(invalidArg(message));
  });
});

describe('Chart types with a trendline', () => {
  test.each([
    'area',
    'bar',
    'column',
    'line',
    'stock',
    'scatter',
    'scatterStraight',
    'scatterStraightWithMarkers',
    'scatterSmooth',
    'scatterSmoothWithMarkers',
  ])('%s', (type) => {
    const chart = new Chart(type).pushSeries(newSeries(linear()));
    expect(chartXml(chart)).toMatch(
      /<c:trendline><c:trendlineType val="linear"\/><\/c:trendline><c:(cat|xVal)>/,
    );
  });

  test.each([
    'areaStacked',
    'areaPercentStacked',
    'barStacked',
    'barPercentStacked',
    'columnStacked',
    'columnPercentStacked',
    'lineStacked',
    'linePercentStacked',
    'pie',
    'doughnut',
    'radar',
    'radarWithMarkers',
    'radarFilled',
  ])('not %s', (type) => {
    const chart = new Chart(type);
    expect(() => chart.pushSeries(newSeries(linear()))).toThrow(
      invalidArg("charts that aren't stacked can have a trendline"),
    );
    expect(chartXml(chart.pushSeries(newSeries()))).not.toContain('<c:trendline>');
  });
});

describe('Trendlines in the legend', () => {
  test('follow after all series', () => {
    const chart = newChart('line', newSeries(linear()), newSeries(), newSeries(hidden()));
    expect(deletedEntries(chart)).toEqual([4]);
  });

  test('are deleted together with series, and shown again', () => {
    const chart = newChart(
      'line',
      newSeries(hidden()).deleteFromLegend(true),
      newSeries(hidden().deleteFromLegend(false)),
      newSeries(hidden()),
    );
    expect(deletedEntries(chart)).toEqual([0, 3, 5]);
  });

  test('count as entries that deleteEntries() can delete', () => {
    const chart = newChart('line', newSeries(linear()), newSeries());
    chart.legend().deleteEntries([0, 2]);
    expect(deletedEntries(chart)).toEqual([0, 2]);
    chart.legend().deleteEntries([3]);
    expect(() => chartXml(chart)).toThrow(
      invalidArg('The legend has no entry 3 to delete: it has 3, counted from 0'),
    );
  });

  test('are deleted in only one of the two ways', () => {
    const chart = newChart('line', newSeries(hidden()));
    chart.legend().deleteEntries([0]);
    expect(() => chartXml(chart)).toThrow(
      invalidArg('replaces deleteFromLegend() of the series and trendlines'),
    );
    chart.legend().deleteEntries([]);
    expect(deletedEntries(chart)).toEqual([1]);
  });

  test('need the series on the secondary axis to come last', () => {
    const secondary = () => newSeries(linear()).setSecondaryAxis(true);
    expect(() => chartXml(newChart('line', secondary(), newSeries(hidden())))).toThrow(
      invalidArg(
        'To delete a series or trendline from the legend, add the series on the secondary',
      ),
    );
    expect(deletedEntries(newChart('line', newSeries(hidden()), secondary()))).toEqual([2]);
    // Without a deleted entry, the order doesn't matter.
    expect(deletedEntries(newChart('line', secondary(), newSeries(linear())))).toEqual([]);
  });

  test('can only be deleted by number in a combined chart', () => {
    const line = (trendline) => newChart('line', newSeries(trendline));
    expect(() => newChart('column', newSeries()).combine(line(hidden()))).toThrow(
      invalidArg("deleteFromLegend() doesn't work for the series and trendlines of a second chart"),
    );
    const first = newChart('column', newSeries(hidden())).combine(line(linear()));
    expect(() => chartXml(first)).toThrow(
      invalidArg("deleteFromLegend() doesn't work for the trendlines of a combined chart"),
    );

    // Two series, and then their trendlines.
    const chart = newChart('column', newSeries(linear())).combine(line(linear()));
    chart.legend().deleteEntries([2, 3]);
    expect(deletedEntries(chart)).toEqual([2, 3]);
    chart.legend().deleteEntries([4]);
    expect(() => chartXml(chart)).toThrow(invalidArg('The legend has no entry 4 to delete'));
  });

  test('are not there if the legend has the points of the only series', () => {
    const points = [new ChartPoint().setFormat(red())];
    const message = "deleteFromLegend() doesn't work if the only series of a chart has formats";
    expect(() => chartXml(newChart('column', newSeries(hidden()).setPoints(points)))).toThrow(
      invalidArg(message),
    );
    const series = newSeries().setPoints(points).deleteFromLegend(true);
    expect(() => chartXml(newChart('column', series))).toThrow(invalidArg(message));
    expect(deletedEntries(newChart('column', series, newSeries(hidden())))).toEqual([0, 2]);
  });

  test('do not matter in a hidden legend', () => {
    const chart = newChart('column', newSeries(hidden())).combine(newChart('line', newSeries()));
    expect(chartXml(chart.setLegendHidden())).not.toContain('<c:legend>');
  });
});
