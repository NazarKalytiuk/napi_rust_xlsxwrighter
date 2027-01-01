/**
 * Tests for the legend, data table, size and other settings of a whole chart.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartDataTable,
  ChartFont,
  ChartFormat,
  ChartLayout,
  ChartLegend,
  ChartLine,
  ChartPoint,
  ChartSeries,
  ChartSolidFill,
  Workbook,
} from '../wrapper.ts';
import { childElements, readXlsxPart } from './test-helpers.mjs';

/** A series with the three values of the worksheet `Data`. */
function newSeries() {
  return new ChartSeries().setCategories('Data!$A$1:$A$3').setValues('Data!$A$1:$A$3');
}

/** A chart with one series. */
function newChart(type = 'column') {
  return new Chart(type).pushSeries(newSeries());
}

/** A workbook with `chart` inserted in the cell E1. */
function insert(chart) {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').writeColumn(0, 0, [10, 20, 30]).insertChart(0, 4, chart);
  return workbook.saveToBuffer();
}

function chartXml(chart) {
  return readXlsxPart(insert(chart), 'xl/charts/chart1.xml');
}

/** The element `name` of a chart, if it has one. */
function element(chart, name) {
  return new RegExp(`<c:${name}>.*?</c:${name}>|<c:${name}[^>]*/>`).exec(chartXml(chart))?.[0];
}

/** The drawing that places a chart on its worksheet. */
function drawingXml(chart) {
  return readXlsxPart(insert(chart), 'xl/drawings/drawing1.xml');
}

/** The cell with the bottom right corner of a chart, and the distance from it in pixels. */
function corner(chart) {
  const numbers = [
    .../<xdr:to>(.*?)<\/xdr:to>/.exec(drawingXml(chart))[1].matchAll(/>(\d+)</g),
  ].map(([, number]) => Number(number));
  const [column, columnOffset, row, rowOffset] = numbers;
  return { column, x: columnOffset / 9525, row, y: rowOffset / 9525 };
}

/** The XML of a solid fill. */
function fillXml(rgb) {
  return `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
}

const red = () => new ChartSolidFill().setColor('red');
const grayLine = () => new ChartLine().setColor('gray');
const redFillXml = `<c:spPr>${fillXml('FF0000')}</c:spPr>`;
const grayLineXml = `<c:spPr><a:ln>${fillXml('808080')}</a:ln></c:spPr>`;

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

/** The XML of a deleted legend entry. */
function deletedEntryXml(index) {
  return `<c:legendEntry><c:idx val="${index}"/><c:delete val="1"/></c:legendEntry>`;
}

describe('Chart legend', () => {
  test.each([
    ['right', 'r'],
    ['left', 'l'],
    ['top', 't'],
    ['bottom', 'b'],
    ['topRight', 'tr'],
  ])('writes the position %s', (position, value) => {
    const chart = newChart();
    chart.legend().setPosition(position);
    expect(element(chart, 'legend')).toContain(`<c:legendPos val="${value}"/>`);
  });

  test('rejects an unknown position', () => {
    expect(() => newChart().legend().setPosition('center')).toThrow(
      invalidArg("Invalid chart legend position: center. Use 'right', 'left', 'top'"),
    );
  });

  test('chains its setters, and writes its elements in the order of the file format', () => {
    const chart = newChart();
    const legend = chart.legend();
    expect(legend).toBeInstanceOf(ChartLegend);
    expect(
      legend
        .setPosition('left')
        .deleteEntries([0])
        .setLayout(new ChartLayout().setOffset(0.1, 0.2).setDimensions(0.3, 0.4))
        .setFormat(new ChartFormat().setSolidFill(red()).setBorder(grayLine()))
        .setFont(new ChartFont().setBold().setSize(9)),
    ).toBe(legend);

    const xml = element(chart, 'legend');
    expect(childElements(xml)).toEqual(['legendPos', 'legendEntry', 'layout', 'spPr', 'txPr']);
    expect(xml).toContain(
      '<c:x val="0.1"/><c:y val="0.2"/><c:w val="0.3"/><c:h val="0.4"/></c:manualLayout>',
    );
    expect(xml).toContain(`<c:spPr>${fillXml('FF0000')}<a:ln>${fillXml('808080')}</a:ln></c:spPr>`);
    expect(xml).toContain('<a:defRPr sz="900" b="1" i="0"/>');
  });

  test('overlaps the plot area, or not', () => {
    const chart = newChart();
    chart.legend().setOverlay(true).setFont(new ChartFont().setItalic());
    expect(childElements(element(chart, 'legend'))).toEqual([
      'legendPos',
      'layout',
      'overlay',
      'txPr',
    ]);
    chart.legend().setOverlay(false);
    expect(element(chart, 'legend')).not.toContain('overlay');
  });

  test('rejects an overlay with a format, which would be in the wrong order', () => {
    const chart = newChart();
    chart.legend().setOverlay(true).setFormat(red());
    expect(() => insert(chart)).toThrow(
      invalidArg("can't write a legend with both a format and an overlay"),
    );
    chart.legend().setFormat(new ChartFormat());
    expect(element(chart, 'legend')).toContain('<c:overlay val="1"/>');
  });

  test('hides the legend, whatever its other settings are', () => {
    const chart = newChart();
    chart.legend().setOverlay(true).setFormat(red()).deleteEntries([7]).setHidden();
    expect(element(chart, 'legend')).toBeUndefined();
    expect(element(newChart().setLegendHidden(), 'legend')).toBeUndefined();
  });

  test('deletes entries once and in ascending order, and shows them again', () => {
    const chart = newChart().pushSeries(newSeries()).pushSeries(newSeries());
    chart.legend().deleteEntries([2, 0, 2]);
    expect(element(chart, 'legend')).toContain(
      `<c:legendPos val="r"/>${deletedEntryXml(0)}${deletedEntryXml(2)}<c:layout/>`,
    );
    chart.legend().deleteEntries([]);
    expect(element(chart, 'legend')).not.toContain('legendEntry');
  });

  test.each([-1, 0.5, 2 ** 31, Number.NaN])('rejects the entry %s', (entry) => {
    expect(() => newChart().legend().deleteEntries([0, entry])).toThrow(
      invalidArg(`The number of a chart legend entry must be a whole number from 0`),
    );
  });

  test('rejects entries that the legend does not have', () => {
    const chart = newChart().pushSeries(newSeries());
    chart.legend().deleteEntries([2]);
    const message = 'The legend has no entry 2 to delete: it has 2, counted from 0';
    expect(() => insert(chart)).toThrow(invalidArg(message));
    expect(element(chart.pushSeries(newSeries()), 'legend')).toContain('<c:idx val="2"/>');
  });

  test.each(['pie', 'doughnut'])('counts the points in %s charts', (type) => {
    const chart = newChart(type);
    chart.legend().deleteEntries([2]);
    expect(element(chart, 'legend')).toContain('<c:idx val="2"/>');
    chart.legend().deleteEntries([3]);
    expect(() => insert(chart)).toThrow(invalidArg('The legend has no entry 3 to delete'));

    // The points of an unchecked range aren't known.
    const unchecked = new Chart(type);
    unchecked.addSeries({ values: 'Data!$A$1:$A$3' });
    unchecked.legend().deleteEntries([3]);
    expect(element(unchecked, 'legend')).toContain('<c:idx val="3"/>');
  });

  test('counts the points of a single series with formats for them', () => {
    const chart = new Chart('column').pushSeries(
      newSeries().setPoints([new ChartPoint().setFormat(red())]),
    );
    chart.legend().deleteEntries([2]);
    expect(element(chart, 'legend')).toContain('<c:idx val="2"/>');
    expect(() => insert(chart.pushSeries(newSeries()))).toThrow(
      invalidArg('The legend has no entry 2 to delete'),
    );
  });

  test('rejects entries together with a series that is deleted from the legend', () => {
    const chart = newChart().pushSeries(newSeries().deleteFromLegend(true));
    chart.legend().deleteEntries([0]);
    expect(() => insert(chart)).toThrow(
      invalidArg('deleteEntries() of the legend replaces deleteFromLegend() of the series'),
    );
    chart.legend().deleteEntries([]);
    expect(element(chart, 'legend')).toContain('<c:legendEntry><c:idx val="1"/>');
  });
});

/** The data table of a chart with `options`. */
function tableXml(options = new ChartDataTable()) {
  return element(newChart().setDataTable(options), 'dTable');
}

describe('Chart data table', () => {
  test('has all borders and no legend keys by default', () => {
    expect(tableXml()).toBe(
      '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/></c:dTable>',
    );
  });

  test.each([
    ['showHorizontalBorders', 'showHorzBorder', true],
    ['showVerticalBorders', 'showVertBorder', true],
    ['showOutlineBorders', 'showOutline', true],
    ['showLegendKeys', 'showKeys', false],
  ])('switches %s on and off', (method, name, isDefault) => {
    const written = `<c:${name} val="1"/>`;
    expect(tableXml().includes(written)).toBe(isDefault);
    expect(tableXml(new ChartDataTable()[method](false))).not.toContain(written);
    expect(tableXml(new ChartDataTable()[method](false)[method](true))).toContain(written);
  });

  test('writes its elements in the order of the file format', () => {
    const options = new ChartDataTable();
    expect(
      options
        .setFont(new ChartFont().setSize(8))
        .setFormat(grayLine())
        .showLegendKeys(true)
        .showOutlineBorders(true)
        .showVerticalBorders(true)
        .showHorizontalBorders(true),
    ).toBe(options);
    const xml = tableXml(options);
    expect(childElements(xml)).toEqual([
      'showHorzBorder',
      'showVertBorder',
      'showOutline',
      'showKeys',
      'spPr',
      'txPr',
    ]);
    expect(xml).toContain(grayLineXml);
    expect(xml).toContain('sz="800"');
  });

  test('is copied, and follows the axes', () => {
    const options = new ChartDataTable().showLegendKeys(true);
    const chart = newChart().setDataTable(options);
    options.showLegendKeys(false);
    chart.plotArea().setFormat(red());
    expect(element(chart, 'dTable')).toContain('<c:showKeys val="1"/>');
    expect(childElements(element(chart, 'plotArea'))).toEqual([
      'layout',
      'barChart',
      'catAx',
      'valAx',
      'dTable',
      'spPr',
    ]);
  });

  test.each(['area', 'bar', 'line', 'stock'])('works in %s charts', (type) => {
    expect(element(newChart(type).setDataTable(new ChartDataTable()), 'dTable')).toBeDefined();
  });

  test.each(['pie', 'doughnut', 'radar', 'radarFilled', 'scatter'])(
    'is rejected in %s charts',
    (type) => {
      expect(() => newChart(type).setDataTable(new ChartDataTable())).toThrow(
        invalidArg('Only area, bar, column, line and stock charts can have a data table'),
      );
    },
  );
});

function setSize(chart) {
  return chart.setWidth(100).setHeight(20);
}

/** Scales a chart, with a first scale that the next one replaces. */
function setScale(chart) {
  return chart.setScaleWidth(9).setScaleWidth(1.5).setScaleHeight(2.5);
}

describe('Chart size', () => {
  test('is 480 x 288 pixels by default, on cells of 64 x 20', () => {
    expect(corner(newChart())).toEqual({ column: 11, x: 32, row: 14, y: 8 });
  });

  test('sets the width and height', () => {
    expect(corner(newChart().setWidth(650).setHeight(41))).toEqual({
      column: 14,
      x: 10,
      row: 2,
      y: 1,
    });
  });

  test('multiplies the size by the scale in any order', () => {
    const expected = { column: 6, x: 22, row: 2, y: 10 };
    expect(corner(setScale(setSize(newChart())))).toEqual(expected);
    expect(corner(setSize(setScale(newChart())))).toEqual(expected);
  });

  test.each([0, -1, 1.5, 2 ** 32, Number.NaN, Number.POSITIVE_INFINITY])(
    'rejects the size %s',
    (size) => {
      expect(() => newChart().setWidth(size)).toThrow(
        invalidArg(`The width of a chart must be a whole number from 1 to 1048576`),
      );
      expect(() => newChart().setHeight(size)).toThrow(
        invalidArg(`The height of a chart must be a whole number from 1 to 20971520`),
      );
    },
  );

  test.each([0, -0.5, Number.NaN, Number.POSITIVE_INFINITY])('rejects the scale %s', (scale) => {
    expect(() => newChart().setScaleWidth(scale)).toThrow(
      invalidArg('The width scale of a chart must be '),
    );
    expect(() => newChart().setScaleHeight(scale)).toThrow(
      invalidArg('The height scale of a chart must be '),
    );
  });

  test('rejects a scaled size that is not visible or larger than a worksheet', () => {
    expect(() => insert(newChart().setScaleWidth(1e300))).toThrow(
      invalidArg('The scaled width of a chart must be from 1 to 1048576 pixels, got '),
    );
    expect(() => insert(newChart().setHeight(20).setScaleHeight(0.01))).toThrow(
      invalidArg('The scaled height of a chart must be from 1 to 20971520 pixels, got 0.2'),
    );
  });
});

/** The last column of a chart over the columns E to L, with a hidden one among them. */
function endColumn(movement) {
  const workbook = new Workbook();
  workbook
    .addWorksheet('Data')
    .setColumnHidden(5)
    .insertChart(0, 4, newChart().setObjectMovement(movement));
  const xml = readXlsxPart(workbook.saveToBuffer(), 'xl/drawings/drawing1.xml');
  return /<xdr:to><xdr:col>(\d+)/.exec(xml)[1];
}

describe('Chart object', () => {
  test('has a name, which an empty string resets', () => {
    expect(drawingXml(newChart())).toContain('name="Chart 1"');
    const chart = newChart().setName('Sales & more');
    expect(drawingXml(chart)).toContain('<xdr:cNvPr id="2" name="Sales &amp; more"/>');
    expect(drawingXml(chart.setName(''))).toContain('name="Chart 1"');
  });

  test('has an alt text of up to 255 characters', () => {
    const longest = '\u{1F4C8}'.repeat(127) + 'x';
    expect(drawingXml(newChart().setAltText(longest))).toContain(`descr="${longest}"`);
    expect(() => newChart().setAltText(`${longest}x`)).toThrow(
      invalidArg('An alt text can have at most 255 characters, got 256'),
    );
    expect(drawingXml(newChart().setAltText('A').setAltText(''))).not.toContain('descr=');
  });

  test('is decorative, or not', () => {
    const chart = newChart().setDecorative(true);
    expect(drawingXml(chart)).toMatch(/<adec:decorative [^>]*val="1"\/>/);
    expect(drawingXml(chart.setDecorative(false))).not.toContain('decorative');
  });

  test.each([
    ['moveAndSize', '<xdr:twoCellAnchor>'],
    ['moveOnly', '<xdr:twoCellAnchor editAs="oneCell">'],
    ['none', '<xdr:twoCellAnchor editAs="absolute">'],
    ['moveAndSizeAfter', '<xdr:twoCellAnchor>'],
  ])('writes the object movement %s', (option, anchor) => {
    expect(drawingXml(newChart().setObjectMovement(option))).toContain(anchor);
  });

  test('gets its size on hidden columns now or when they are shown', () => {
    expect(endColumn('moveAndSize')).toBe('12');
    expect(endColumn('moveAndSizeAfter')).toBe('11');
  });

  test('rejects an unknown object movement', () => {
    expect(() => newChart().setObjectMovement('move')).toThrow(
      invalidArg('Invalid object movement option: move'),
    );
  });
});

describe('Chart rotation and hole size', () => {
  test.each(['pie', 'doughnut'])('rotates %s charts', (type) => {
    for (const rotation of [0, 270, 360]) {
      expect(element(newChart(type).setRotation(rotation), `${type}Chart`)).toContain(
        `<c:firstSliceAng val="${rotation}"/>`,
      );
    }
  });

  test('sets the hole size', () => {
    for (const size of [1, 90]) {
      const xml = element(newChart('doughnut').setHoleSize(size), 'doughnutChart');
      expect(xml).toContain(`<c:holeSize val="${size}"/>`);
      expect(childElements(xml)).toEqual(['varyColors', 'ser', 'firstSliceAng', 'holeSize']);
    }
  });

  test.each([-1, 361, 1.5, 65_536, Number.NaN])('rejects the rotation %s', (rotation) => {
    expect(() => newChart('pie').setRotation(rotation)).toThrow(
      invalidArg(`The rotation of a chart must be a whole number from 0 to 360, got ${rotation}`),
    );
  });

  test.each([0, 91, 50.5, 257, Number.NaN])('rejects the hole size %s', (size) => {
    expect(() => newChart('doughnut').setHoleSize(size)).toThrow(
      invalidArg(`The hole size of a chart must be a whole number from 1 to 90, got ${size}`),
    );
  });

  test('are only for round charts', () => {
    expect(() => newChart('column').setRotation(90)).toThrow(
      invalidArg('Only pie and doughnut charts can have a rotation'),
    );
    expect(() => newChart('pie').setHoleSize(50)).toThrow(
      invalidArg('Only doughnut charts can have a hole size'),
    );
  });
});

/** The XML of up-down bars, with the rest of the elements for both kinds. */
function barsXml(up, down) {
  return `<c:upDownBars><c:gapWidth val="150"/><c:upBars${up}<c:downBars${down}</c:upDownBars>`;
}

describe('Chart bars and lines between series', () => {
  test('writes them in the order of the file format', () => {
    const all = (type) =>
      element(
        newChart(type).setUpDownBars(true).setHighLowLines(true).setDropLines(true),
        `${type}Chart`,
      );
    expect(childElements(all('line'))).toEqual([
      'grouping',
      'ser',
      'dropLines',
      'hiLowLines',
      'upDownBars',
      'marker',
      'axId',
      'axId',
    ]);
    expect(childElements(all('stock'))).toEqual([
      'ser',
      'dropLines',
      'hiLowLines',
      'upDownBars',
      'axId',
      'axId',
    ]);
    expect(childElements(element(newChart('area').setDropLines(true), 'areaChart'))).toEqual([
      'grouping',
      'ser',
      'dropLines',
      'axId',
      'axId',
    ]);
  });

  test('shows up-down bars with their formats', () => {
    const chart = newChart('line').setUpDownBars(true);
    expect(element(chart, 'upDownBars')).toBe(barsXml('/>', '/>'));
    expect(element(newChart('line').setUpBarFormat(red()), 'upDownBars')).toBe(
      barsXml(`>${redFillXml}</c:upBars>`, '/>'),
    );
    expect(element(newChart('stock').setDownBarFormat(grayLine()), 'upDownBars')).toBe(
      barsXml('/>', `>${grayLineXml}</c:downBars>`),
    );
    expect(element(chart.setUpDownBars(false), 'upDownBars')).toBeUndefined();
  });

  test.each([
    ['setHighLowLines', 'hiLowLines', 'High-low lines'],
    ['setDropLines', 'dropLines', 'Drop lines'],
  ])('%s shows lines with a format', (method, name, title) => {
    const chart = newChart('line')[method](true);
    expect(element(chart, name)).toBe(`<c:${name}/>`);
    expect(element(chart[method](false), name)).toBeUndefined();

    for (const format of [
      grayLine(),
      new ChartFormat().setLine(grayLine()),
      new ChartFormat().setLine(grayLine()).setSolidFill(red()).setNoFill(),
    ]) {
      expect(element(newChart('line')[`${method}Format`](format), name)).toContain(
        `<a:ln>${fillXml('808080')}</a:ln></c:spPr></c:${name}>`,
      );
    }
    for (const format of [red(), new ChartFormat().setLine(grayLine()).setSolidFill(red())]) {
      expect(() => newChart('line')[`${method}Format`](format)).toThrow(
        invalidArg(`${title} can't have a fill: use a ChartLine`),
      );
    }
  });

  test.each(['bar', 'column', 'pie', 'doughnut', 'radar', 'scatter'])(
    'are rejected in %s charts',
    (type) => {
      const chart = newChart(type);
      const bars = invalidArg('Only line and stock charts can have up-down bars');
      expect(() => chart.setUpDownBars(true)).toThrow(bars);
      expect(() => chart.setUpBarFormat(red())).toThrow(bars);
      expect(() => chart.setDownBarFormat(red())).toThrow(bars);
      const highLow = invalidArg('Only line and stock charts can have high-low lines');
      expect(() => chart.setHighLowLines(true)).toThrow(highLow);
      expect(() => chart.setHighLowLinesFormat(grayLine())).toThrow(highLow);
      const drop = invalidArg('Only area, line and stock charts can have drop lines');
      expect(() => chart.setDropLines(true)).toThrow(drop);
      expect(() => chart.setDropLinesFormat(grayLine())).toThrow(drop);
    },
  );
});

describe('Chart data that is missing or hidden', () => {
  test.each([
    ['gaps', 'gap'],
    ['zero', 'zero'],
    ['connected', 'span'],
  ])('shows empty cells as %s', (option, value) => {
    expect(chartXml(newChart('line').showEmptyCellsAs(option))).toContain(
      `<c:dispBlanksAs val="${value}"/>`,
    );
  });

  test('leaves them to Excel by default, and rejects an unknown option', () => {
    expect(chartXml(newChart('line'))).not.toContain('dispBlanksAs');
    expect(() => newChart('line').showEmptyCellsAs('span')).toThrow(
      invalidArg("Invalid empty cells option: span. Use 'gaps', 'zero', or 'connected'"),
    );
  });

  test.each(['stock', 'scatter', 'radar'])('connects points in %s charts', (type) => {
    expect(chartXml(newChart(type).showEmptyCellsAs('connected'))).toContain('val="span"');
  });

  test.each(['area', 'bar', 'column', 'pie', 'doughnut', 'lineStacked'])(
    'rejects connected points in %s charts',
    (type) => {
      expect(() => insert(newChart(type).showEmptyCellsAs('connected'))).toThrow(
        invalidArg("charts can show empty cells as 'connected'"),
      );
    },
  );

  test.each(['areaStacked', 'areaPercentStacked', 'lineStacked', 'linePercentStacked'])(
    'rejects gaps in %s charts',
    (type) => {
      expect(() => insert(newChart(type).showEmptyCellsAs('gaps'))).toThrow(
        invalidArg("Stacked area and line charts can only show empty cells as 'zero'"),
      );
      expect(chartXml(newChart(type).showEmptyCellsAs('zero'))).toContain('val="zero"');
    },
  );

  test('shows hidden data and errors as empty cells', () => {
    const last = ['plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'extLst'];
    const chart = newChart().showNaAsEmptyCell().showEmptyCellsAs('zero');
    expect(childElements(element(chart, 'chart'))).toEqual(last);
    expect(chartXml(chart)).toContain(
      '<c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16>',
    );
    expect(childElements(element(newChart().showHiddenData(), 'chart'))).toEqual([
      'plotArea',
      'legend',
    ]);
  });
});

describe('Chart validation', () => {
  test('checks what depends on several settings', () => {
    const chart = new Chart('column');
    expect(() => chart.validate()).toThrow(invalidArg('Chart must contain at least one series'));
    chart.pushSeries(newSeries().setSecondaryAxis(true));
    expect(() => chart.validate()).toThrow(
      invalidArg('A chart needs a series on the primary axis'),
    );
    expect(chart.pushSeries(newSeries()).validate()).toBe(chart);
    expect(chartXml(chart)).toContain('<c:barChart>');
  });

  test('checks the ranges of addSeries()', () => {
    const chart = new Chart('scatter');
    chart.addSeries({ values: 'Data!$A$1:$A$3' });
    expect(() => chart.validate()).toThrow(
      invalidArg("Scatter style charts must contain a 'categories' range"),
    );
  });
});

describe('Chart style', () => {
  test.each([1, 48])('writes the style %s', (style) => {
    expect(chartXml(newChart().setStyle(style))).toContain(`<c:style val="${style}"/>`);
  });

  test.each([0, 49])('rejects the style %s', (style) => {
    expect(() => newChart().setStyle(style)).toThrow(
      invalidArg('Chart style must be a whole number from 1 to 48'),
    );
  });
});
