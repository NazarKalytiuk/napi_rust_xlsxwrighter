/**
 * Tests for combined charts.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartDataTable,
  ChartLayout,
  ChartLine,
  ChartMarker,
  ChartPoint,
  ChartSeries,
  ChartSolidFill,
  Workbook,
} from '../wrapper.ts';
import { childElements, readXlsxPart } from './test-helpers.mjs';

/** A series with the three values of the worksheet `Data`. */
function newSeries(name = 'Series') {
  return new ChartSeries()
    .setName(name)
    .setCategories('Data!$A$1:$A$3')
    .setValues('Data!$A$1:$A$3');
}

/** A chart with one series, on the secondary axis if asked for. */
function newChart(type, { secondary = false, name } = {}) {
  return new Chart(type).pushSeries(newSeries(name).setSecondaryAxis(secondary));
}

/** The XML of `chart`, inserted next to its data. */
function chartXml(chart) {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').writeColumn(0, 0, [10, 20, 30]).insertChart(0, 4, chart);
  return readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
}

/** The charts of one type and axis that the plot area has, in the order of the file. */
function plots(chart) {
  const xml = chartXml(chart);
  return [...xml.matchAll(/<c:(\w+Chart)>.*?<\/c:\1>/g)].map(([plot, name]) => ({
    name,
    xml: plot,
    series: [...plot.matchAll(/<c:ser><c:idx val="(\d+)"/g)].map(([, index]) => Number(index)),
    axes: [...plot.matchAll(/<c:axId val="(\d+)"/g)].map(([, id]) => id),
  }));
}

/** The axes of a chart: their elements by their ids. */
function axes(chart) {
  return Object.fromEntries(
    [...chartXml(chart).matchAll(/<c:(\w+Ax)><c:axId val="(\d+)".*?<\/c:\1>/g)].map(
      ([xml, name, id]) => [id, { name, xml }],
    ),
  );
}

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

const types = [
  'area',
  'bar',
  'column',
  'doughnut',
  'line',
  'pie',
  'radar',
  'radarFilled',
  'scatter',
  'stock',
];

/** The types that share their axes with others. */
const sharing = ['area', 'column', 'line', 'scatter', 'stock'];
const round = ['doughnut', 'pie'];
const isLine = (type) => type === 'line' || type === 'stock';

/** Whether Excel plots two types on the same axes, as listed in [MS-XLS] 2.2.3.5. */
function shareAxes(first, second) {
  return (
    first !== second &&
    !(isLine(first) && isLine(second)) &&
    [sharing, round].some((group) => group.includes(first) && group.includes(second))
  );
}

/** Whether `rust_xlsxwriter` can write the axes if `first` is the first chart. */
function canBeFirst(first, second) {
  return first !== 'scatter' && (!round.includes(first) || round.includes(second));
}

const allPairs = types.flatMap((first) => types.map((second) => [first, second]));
const pairs = allPairs.filter(([first, second]) => canBeFirst(first, second));

/** Checks that each part of a combined chart has the axes that its type needs. */
function expectAxes(chart) {
  const written = axes(chart);
  const used = new Set();
  for (const plot of plots(chart)) {
    const isRound = round.some((type) => plot.name === `${type}Chart`);
    expect(plot.axes).toHaveLength(isRound ? 0 : 2);
    const names = plot.axes.map((id) => {
      used.add(id);
      return written[id]?.name;
    });
    if (isRound) continue;
    // On the axes of another chart, scatter charts use its categories.
    const firstAxis = plot.name === 'scatterChart' ? /^(cat|date|val)Ax$/ : /^(cat|date)Ax$/;
    expect(names.toSorted()).toEqual([expect.stringMatching(firstAxis), 'valAx']);
  }
  expect([...used].toSorted()).toEqual(Object.keys(written).toSorted());
}

describe('Combined charts', () => {
  test('write the series of both charts on the same axes', () => {
    const column = newChart('column', { name: 'Sales' }).pushSeries(newSeries('Costs'));
    const line = newChart('line', { name: 'Target' });
    expect(column.combine(line)).toBe(column);

    const [columns, lines, ...others] = plots(column);
    expect(others).toEqual([]);
    expect([columns.name, lines.name]).toEqual(['barChart', 'lineChart']);
    expect([columns.series, lines.series]).toEqual([[0, 1], [2]]);
    expect(lines.xml).toContain('<c:v>Target</c:v>');
    expect(lines.axes).toEqual(columns.axes);
    expect(Object.keys(axes(column))).toHaveLength(2);
  });

  test('write the second chart on the secondary axes of the first one', () => {
    const column = newChart('column').combine(newChart('line', { secondary: true }));
    column.y2Axis().setName('Share').setNumFormat('0%').setMax(1);
    const [columns, lines] = plots(column);
    expect(lines.axes).not.toEqual(columns.axes);
    const written = axes(column);
    expect(Object.keys(written)).toHaveLength(4);
    const valueAxis = written[lines.axes[1]].xml;
    expect(valueAxis).toContain('<a:t>Share</a:t>');
    expect(valueAxis).toContain('<c:numFmt formatCode="0%" sourceLinked="0"/>');
    expect(valueAxis).toContain('<c:max val="1"/>');
  });

  test('number the series by chart and axis', () => {
    const line = newChart('line', { secondary: true }).pushSeries(newSeries());
    const column = newChart('column', { secondary: true }).pushSeries(newSeries()).combine(line);
    expect(plots(column).map(({ name, series }) => [name, ...series])).toEqual([
      ['barChart', 0],
      ['barChart', 1],
      ['lineChart', 2],
      ['lineChart', 3],
    ]);
  });

  test.each(allPairs.filter(([first, second]) => !canBeFirst(first, second)))(
    'can not have %s first and %s second',
    (first, second) => {
      for (const secondary of [false, true]) {
        expect(() => newChart(first).combine(newChart(second, { secondary }))).toThrow(
          invalidArg(`A ${first} chart can't be the first of two combined charts`),
        );
      }
    },
  );

  test.each(pairs.filter(([first, second]) => shareAxes(first, second)))(
    'can have %s and %s on the same axes',
    (first, second) => {
      const chart = newChart(first).combine(newChart(second));
      expectAxes(chart);
      expect(plots(chart).map(({ series }) => series)).toEqual([[0], [1]]);
    },
  );

  test.each(pairs.filter(([first, second]) => !shareAxes(first, second)))(
    'can not have %s and %s on the same axes',
    (first, second) => {
      expect(() => newChart(first).combine(newChart(second))).toThrow(
        invalidArg('on the same axes, and both have a series on the primary axis'),
      );
    },
  );

  test.each(pairs)('can have %s and %s on separate axes', (first, second) => {
    const chart = newChart(first).combine(newChart(second, { secondary: true }));
    expectAxes(chart);
    expect(plots(chart).map(({ series }) => series)).toEqual([[0], [1]]);
  });

  test('name the types that do not go together', () => {
    expect(() => newChart('line').combine(newChart('stock'))).toThrow(
      invalidArg("Excel can't plot two line or stock charts on the same axes"),
    );
    expect(() => newChart('bar').combine(newChart('line'))).toThrow(
      invalidArg("Excel can't plot bar and line or stock charts on the same axes"),
    );
  });

  test('keep a copy of the second chart', () => {
    const line = newChart('line');
    const column = newChart('column').combine(line);
    line.pushSeries(newSeries());
    expect(plots(column)[1].series).toEqual([1]);
    expect(plots(line)[0].series).toEqual([0, 1]);
  });

  test('use the settings of the type of the second chart', () => {
    const line = newChart('line')
      .setDropLinesFormat(new ChartLine().setColor('red'))
      .setHighLowLines(true)
      .setUpDownBars(true);
    const [, lines] = plots(newChart('column').combine(line));
    expect(childElements(lines.xml)).toEqual([
      'grouping',
      'ser',
      'dropLines',
      'hiLowLines',
      'upDownBars',
      'marker',
      'axId',
      'axId',
    ]);

    const gauge = newChart('doughnut')
      .setRotation(270)
      .setHoleSize(60)
      .combine(newChart('pie').setRotation(90));
    const [doughnut, pie] = plots(gauge);
    expect(doughnut.xml).toContain('<c:firstSliceAng val="270"/><c:holeSize val="60"/>');
    expect(pie.xml).toContain('<c:firstSliceAng val="90"/>');
  });

  test('ignore the other settings of the second chart', () => {
    const plain = chartXml(newChart('column').combine(newChart('line')));
    const line = newChart('line')
      .setTitle('Ignored')
      .setStyle(10)
      .setWidth(100)
      .setDataTable(new ChartDataTable())
      .showEmptyCellsAs('zero')
      .showHiddenData();
    line.xAxis().setName('Ignored');
    line.yAxis().setMax(5);
    line.legend().setPosition('top');
    line.plotArea().setLayout(new ChartLayout().setOffset(0.1, 0.1));
    line.chartArea().setFormat(new ChartSolidFill().setColor('red'));
    expect(chartXml(newChart('column').combine(line))).toBe(plain);
  });

  test('can have formatted series, and be saved twice', () => {
    const line = new Chart('line').pushSeries(
      newSeries().setMarker(new ChartMarker().setType('circle')),
    );
    const workbook = new Workbook();
    workbook.addWorksheet('Data').insertChart(0, 4, newChart('column').combine(line));
    const part = () => readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
    const first = part();
    expect(first).toContain('<c:symbol val="circle"/>');
    expect(part()).toBe(first);
  });

  test('can be only two', () => {
    const combined = newChart('column').combine(newChart('line'));
    const message = invalidArg('Only two charts can be combined');
    expect(() => combined.combine(newChart('area'))).toThrow(message);
    expect(() => newChart('area').combine(combined)).toThrow(message);
  });

  test('can not be the same chart', () => {
    const chart = newChart('column');
    expect(() => chart.combine(chart)).toThrow(invalidArg("A chart can't be combined with itself"));
    // The native class refuses it as well, and the chart still works.
    expect(() => chart._native.combine(chart._native)).toThrow(invalidArg(''));
    expect(plots(chart)).toHaveLength(1);
  });

  test('need a complete second chart', () => {
    expect(() => newChart('column').combine(new Chart('line'))).toThrow(
      invalidArg('The second of two combined charts needs a series'),
    );
    const line = new Chart('line');
    line.addSeries({ values: '' });
    expect(() => newChart('column').combine(line).validate()).toThrow(
      invalidArg("Chart series must contain a 'values' range"),
    );
  });

  test('need a series of the first chart on the primary axis', () => {
    const column = newChart('column', { secondary: true }).combine(newChart('line'));
    expect(() => column.validate()).toThrow(
      invalidArg('A chart needs a series on the primary axis'),
    );
  });

  test('check the gaps in each chart on its own', () => {
    const gaps = (type, ...values) => {
      const chart = new Chart(type);
      for (const gap of values) chart.pushSeries(newSeries().setGap(gap).setSecondaryAxis(true));
      return chart;
    };
    const column = new Chart('column').pushSeries(newSeries().setGap(50));
    const [, bars] = plots(column.combine(gaps('bar', 150)));
    expect(bars.xml).not.toContain('gapWidth');
    expect(() => newChart('column').combine(gaps('bar', 50, 150))).toThrow(
      invalidArg("A chart series can't have the default gap of 150"),
    );
  });

  test('check series of the first chart on the secondary axis', () => {
    const line = () => newChart('line', { secondary: true });
    const column = newChart('column')
      .combine(line())
      .pushSeries(newSeries().setSecondaryAxis(true));
    expectAxes(column);

    const area = newChart('line').combine(line()).pushSeries(newSeries().setSecondaryAxis(true));
    expect(() => area.validate()).toThrow(
      invalidArg("Excel can't plot two line or stock charts on the same axes, and both"),
    );

    const scatter = newChart('column')
      .combine(newChart('scatter'))
      .pushSeries(newSeries().setSecondaryAxis(true));
    expect(() => scatter.validate()).toThrow(
      invalidArg(
        "can't have a series on the secondary axis if it is combined with a scatter chart",
      ),
    );
  });

  test('reject high-low lines that a stock chart would lose', () => {
    const stock = (secondary) => newChart('stock', { secondary }).setHighLowLines(true);
    expect(() => newChart('column').combine(stock(true))).toThrow(
      invalidArg(
        "can't write the high-low lines of a stock chart with all series on the secondary",
      ),
    );
    expect(plots(newChart('column').combine(stock(false)))[1].xml).toContain('<c:hiLowLines/>');
  });
});

/** A column chart with a scatter chart on the secondary axes. */
function newColumnWithScatter() {
  return newChart('column').combine(newChart('scatter', { secondary: true }));
}

describe('The secondary axes of combined charts', () => {
  test('keep the settings of all axes if their kinds differ', () => {
    const bar = newChart('bar').combine(newChart('line', { secondary: true }));
    bar.y2Axis().setHidden(false).setLabelPosition('nextTo').setName('Values');
    bar.x2Axis().setHidden(true);
    const written = axes(bar);
    const [categories, values] = plots(bar)[1].axes.map((id) => written[id]);
    expect(categories.name).toBe('catAx');
    expect(categories.xml).toContain('<c:delete val="1"/>');
    expect(values.name).toBe('valAx');
    expect(values.xml).toContain('<a:t>Values</a:t>');
    expect(values.xml).toContain('<c:tickLblPos val="nextTo"/>');
    expect(values.xml).not.toContain('<c:delete');
  });

  test.each([
    ['a minimum', (chart) => chart.x2Axis().setMin(1)],
    ['a maximum', (chart) => chart.x2Axis().setMax(1)],
    ['a major unit', (chart) => chart.x2Axis().setMajorUnit(1)],
    ['a minor unit', (chart) => chart.x2Axis().setMinorUnit(1)],
    ['a logarithmic scale', (chart) => chart.x2Axis().setLogBase(10)],
    ['display units', (chart) => chart.x2Axis().setDisplayUnitType('hundreds')],
    ['a crossing at a category or value', (chart) => chart.x2Axis().setCrossing('axisValue', 1)],
    ['a date or text type', (chart) => chart.y2Axis().setTextAxis(true)],
    ['a label alignment', (chart) => chart.y2Axis().setLabelAlignment('left')],
    ['a label interval', (chart) => chart.y2Axis().setLabelInterval(2)],
    ['a tick interval', (chart) => chart.y2Axis().setTickInterval(2)],
    ['a position relative to', (chart) => chart.y2Axis().setPositionBetweenTicks(false)],
  ])('reject %s if their kinds differ', (setting, set) => {
    const bar = newChart('bar').combine(newChart('line', { secondary: true }));
    set(bar);
    expect(() => bar.validate()).toThrow(invalidArg(`can't have ${setting}`));

    // On axes of the same kind the setting is valid.
    const same = newChart('bar').combine(newChart('barStacked', { secondary: true }));
    set(same);
    expect(same.validate()).toBe(same);
  });

  test('are checked for dates and scatter charts', () => {
    const dated = newColumnWithScatter();
    dated.x2Axis().setMajorUnitDateType('days');
    expect(() => dated.validate()).toThrow(
      invalidArg("The secondary X axis can't have a date unit type: it has categories in one"),
    );
    const scaled = newColumnWithScatter();
    scaled.y2Axis().setMin(1).setLogBase(10);
    expect(chartXml(scaled)).toContain('<c:logBase val="10"/>');
  });

  test('are not checked if they are not in the file', () => {
    const chart = newChart('column').combine(newChart('pie', { secondary: true }));
    chart.x2Axis().setMin(1);
    expect(Object.keys(axes(chart))).toHaveLength(2);

    const shared = newChart('column').combine(newChart('line'));
    shared.x2Axis().setMin(1);
    expect(shared.validate()).toBe(shared);
  });
});

/** A column chart with one series, combined with a line chart with two. */
function newColumnWithLines() {
  return newChart('column').combine(newChart('line').pushSeries(newSeries()));
}

describe('The legend and other settings of combined charts', () => {
  test('delete entries of both charts', () => {
    const chart = newColumnWithLines();
    chart.legend().deleteEntries([0, 2]);
    expect(chartXml(chart)).toContain(
      '<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry><c:legendEntry><c:idx val="2"/>',
    );
    chart.legend().deleteEntries([3]);
    expect(() => chart.validate()).toThrow(
      invalidArg('The legend has no entry 3 to delete: it has 3, counted from 0'),
    );
  });

  test('reject a deleted series of the second chart, which would stay', () => {
    const line = new Chart('line').pushSeries(newSeries().deleteFromLegend(true));
    expect(() => newChart('column').combine(line)).toThrow(
      invalidArg("deleteFromLegend() doesn't work for the series and trendlines of a second chart"),
    );
    const column = new Chart('column').pushSeries(newSeries().deleteFromLegend(true));
    expect(chartXml(column.combine(newChart('line')))).toContain('<c:legendEntry><c:idx val="0"/>');
  });

  test('count the points of round charts, and not those of mixed ones', () => {
    const gauge = new Chart('doughnut')
      .pushSeries(newSeries().setPoints([new ChartPoint()]))
      .combine(newChart('pie'));
    gauge.legend().deleteEntries([3]);
    expect(() => gauge.validate()).toThrow(invalidArg('The legend has no entry 3 to delete'));

    const mixed = newChart('column').combine(newChart('pie', { secondary: true }));
    mixed.legend().deleteEntries([3]);
    expect(mixed.validate()).toBe(mixed);
  });

  test.each(['area', 'line', 'bar'])('have a data table with a %s chart', (type) => {
    const chart = newChart('column').combine(newChart(type, { secondary: true }));
    expect(chartXml(chart.setDataTable(new ChartDataTable()))).toContain('<c:dTable>');
  });

  test.each(['scatter', 'pie', 'doughnut', 'radar'])(
    'have no data table with a %s chart',
    (type) => {
      const chart = newChart('column').combine(newChart(type, { secondary: true }));
      expect(() => chart.setDataTable(new ChartDataTable()).validate()).toThrow(
        invalidArg("A chart can't have a data table if"),
      );
    },
  );

  test('show empty cells in a way that one of the charts has', () => {
    expect(chartXml(newColumnWithLines().showEmptyCellsAs('connected'))).toContain('val="span"');
    const area = newChart('column').combine(newChart('area')).showEmptyCellsAs('connected');
    expect(() => area.validate()).toThrow(invalidArg("can show empty cells as 'connected'"));
  });
});
