/**
 * Tests for the axes of charts.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartAxis,
  ChartFont,
  ChartLayout,
  ChartLine,
  ChartSeries,
  ChartSolidFill,
  Workbook,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const dates = ['2026-01-01', '2026-02-01', '2026-03-01'];
/** The serial number of 2026-01-01. */
const january = 46023;

/** A series with the dates of the worksheet `Data` as its categories. */
function newSeries() {
  return new ChartSeries().setCategories('Data!$A$1:$A$3').setValues('Data!$B$1:$B$3');
}

/** A chart with a series on the primary axes, and one on the secondary axes if asked for. */
function newChart(type = 'column', { secondary = false } = {}) {
  const chart = new Chart(type).pushSeries(newSeries());
  if (secondary) chart.pushSeries(newSeries().setSecondaryAxis(true));
  return chart;
}

/** Inserts a chart next to its data, with dates as the categories. */
function insert(chart) {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Data');
  for (const [row, date] of dates.entries()) {
    worksheet.writeDatetime(row, 0, date).write(row, 1, row + 1);
  }
  worksheet.write(0, 2, 'Title from a cell').insertChart(0, 4, chart);
  return workbook;
}

/** The XML of each axis of a chart by its name, `x`, `y`, `x2` or `y2`. */
function axes(chart) {
  const xml = readXlsxPart(insert(chart).saveToBuffer(), 'xl/charts/chart1.xml');
  // The ids are numbered in this order.
  const names = { 1: 'x', 2: 'y', 3: 'x2', 4: 'y2' };
  return Object.fromEntries(
    [...xml.matchAll(/<c:(catAx|dateAx|valAx)>.*?<\/c:\1>/gs)].map(([axis]) => [
      names[/<c:axId val="\d+(\d)"/.exec(axis)[1]],
      axis.replaceAll(/<c:(axId|crossAx) val="\d+"\/>/g, ''),
    ]),
  );
}

/** The XML of an axis, which has the native chart that it belongs to. */
function axisXml(axis) {
  const chart = new Chart('column');
  chart._native = axis._native;
  return axes(chart)[axis._axis];
}

/** The names of the child elements of an axis, without those inside of them. */
function childElements(xml) {
  const children = [];
  let depth = 0;
  for (const [, end, name, empty] of xml.matchAll(/<(\/?)\w+:(\w+)[^>]*?(\/?)>/g)) {
    if (!end && depth === 1) children.push(name);
    if (end) depth -= 1;
    else if (!empty) depth += 1;
  }
  return children;
}

/** The gridlines that an axis has. */
function gridlines(xml) {
  return childElements(xml).filter((name) => name.endsWith('Gridlines'));
}

function dashedLine(color) {
  return new ChartLine().setColor(color).setDashType('dash');
}

/** The XML of a dashed line. */
function lineXml(rgb) {
  return `<c:spPr><a:ln><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>`;
}

/** Matches an `InvalidArg` error whose message contains `message`. */
function invalidArg(message) {
  return expect.objectContaining({
    code: 'InvalidArg',
    message: expect.stringContaining(message),
  });
}

describe('Chart axes', () => {
  test('have the kind that the type of the chart gives them', () => {
    const kinds = Object.fromEntries(
      ['area', 'bar', 'column', 'line', 'radar', 'scatter', 'stock', 'pie', 'doughnut'].map(
        (type) => [
          type,
          Object.entries(axes(newChart(type))).map(([name, xml]) => `${name} ${xml.slice(3, 8)}`),
        ],
      ),
    );

    expect(kinds).toEqual({
      area: ['x catAx', 'y valAx'],
      // The category axis of a bar chart is written first, with the id of the X axis.
      bar: ['x catAx', 'y valAx'],
      column: ['x catAx', 'y valAx'],
      line: ['x catAx', 'y valAx'],
      radar: ['x catAx', 'y valAx'],
      scatter: ['x valAx', 'y valAx'],
      stock: ['x dateA', 'y valAx'],
      pie: [],
      doughnut: [],
    });
  });

  test('chain their setters, and share the settings of the chart', () => {
    const chart = newChart('column', { secondary: true });
    for (const axis of ['xAxis', 'yAxis', 'x2Axis', 'y2Axis']) {
      const chartAxis = chart[axis]();
      expect(chartAxis).toBeInstanceOf(ChartAxis);
      expect(chartAxis.setName(`Name of ${axis}`)).toBe(chartAxis);
      chart[axis]().setReverse();
    }

    const written = axes(chart);
    for (const axis of ['x', 'y', 'x2', 'y2']) {
      expect(written[axis]).toContain(`<a:t>Name of ${axis}Axis</a:t>`);
      expect(written[axis]).toContain('<c:orientation val="maxMin"/>');
    }
  });

  test('write the elements of a text axis in the order of the file format', () => {
    const xml = axisXml(
      newChart()
        .xAxis()
        .setTickInterval(3)
        .setLabelInterval(2)
        .setLabelAlignment('left')
        .setFont(new ChartFont().setBold())
        .setFormat(new ChartLine().setColor('red'))
        .setLabelPosition('low')
        .setMinorTickType('inside')
        .setMajorTickType('cross')
        .setNumFormat('mmm')
        .setName('Month')
        .setMinorGridlines(true)
        .setMajorGridlines(true)
        .setHidden(true),
    );

    expect(childElements(xml).join(' ')).toBe(
      'scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark ' +
        'minorTickMark tickLblPos spPr txPr crosses auto lblAlgn lblOffset tickLblSkip ' +
        'tickMarkSkip',
    );
  });

  test('write the elements of a date axis in the order of the file format', () => {
    const xml = axisXml(
      newChart()
        .xAxis()
        .setDateAxis(true)
        .setMinorUnitDateType('days')
        .setMinorUnit(7)
        .setMajorUnitDateType('months')
        .setMajorUnit(1)
        .setAutomaticAxis(true)
        .setMinDate(dates[0])
        .setMaxDate(dates[2]),
    );

    expect(childElements(xml).join(' ')).toBe(
      'scaling axPos numFmt tickLblPos crosses auto lblOffset majorUnit majorTimeUnit ' +
        'minorUnit minorTimeUnit',
    );
    expect(xml).toContain(
      '<c:majorUnit val="1"/><c:majorTimeUnit val="months"/><c:minorUnit val="7"/><c:minorTimeUnit val="days"/>',
    );
  });

  test('write the elements of a value axis in the order of the file format', () => {
    const xml = axisXml(
      newChart()
        .yAxis()
        .setDisplayUnitType('thousands')
        .setMinorUnit(0.5)
        .setMajorUnit(2.5)
        .setMin(1)
        .setMax(1000)
        .setLogBase(10),
    );

    expect(childElements(xml).join(' ')).toBe(
      'scaling axPos majorGridlines numFmt tickLblPos crosses crossBetween majorUnit ' +
        'minorUnit dispUnits',
    );
    expect(xml).toContain(
      '<c:scaling><c:logBase val="10"/><c:orientation val="minMax"/><c:max val="1000"/><c:min val="1"/></c:scaling>',
    );
    expect(xml).toContain('<c:majorUnit val="2.5"/><c:minorUnit val="0.5"/>');
  });

  test.each(['pie', 'doughnut'])('are missing in %s charts', (type) => {
    const chart = newChart(type);
    for (const axis of ['xAxis', 'yAxis', 'x2Axis', 'y2Axis']) {
      expect(() => chart[axis]().setName('Name')).toThrow(
        invalidArg('Pie and doughnut charts have no axes'),
      );
    }
    // These have always ignored it.
    chart.setXAxisName('Month').setYAxisName('Sales');
    expect(axes(chart)).toEqual({});
  });

  test('reject an unknown axis in the native binding', () => {
    expect(() => newChart()._native.setAxisName('z', 'Name')).toThrow(
      invalidArg("Invalid chart axis: z. Use 'x', 'y', 'x2' or 'y2'"),
    );
  });
});

describe('Chart axis title', () => {
  test('writes a text with a font, format and position', () => {
    const xml = axisXml(
      newChart()
        .xAxis()
        .setName('Month & year')
        .setNameFont(new ChartFont().setSize(14).setItalic())
        .setNameFormat(new ChartSolidFill().setColor('yellow'))
        .setLabelLayout(new ChartLayout().setOffset(0.75, 0.9)),
    );

    expect(/<c:title>.*<\/c:title>/.exec(xml)[0]).toBe(
      '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>' +
        '<a:pPr><a:defRPr sz="1400" i="1" baseline="0"/></a:pPr>' +
        '<a:r><a:rPr lang="en-US" sz="1400" i="1" baseline="0"/><a:t>Month &amp; year</a:t></a:r></a:p></c:rich></c:tx>' +
        '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.75"/><c:y val="0.9"/></c:manualLayout></c:layout>' +
        '<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></c:spPr></c:title>',
    );
  });

  test('takes the text from a cell', () => {
    const xml = axisXml(newChart().yAxis().setName('=Data!$C$1'));
    expect(xml).toContain('<c:f>Data!$C$1</c:f>');
    expect(xml).toContain('<c:v>Title from a cell</c:v>');
  });

  test.each([
    ['xAxis', 'setXAxisName'],
    ['yAxis', 'setYAxisName'],
  ])('of %s() is the same as the one of %s()', (axis, setName) => {
    const chart = newChart();
    chart[setName]('First');
    expect(() => chart[axis]().setName('=Data!$C$1')).toThrow(
      invalidArg(
        "The cell reference =Data!$C$1 can't replace the text of a chart axis title: clear the text with an empty string first",
      ),
    );
    expect(axes(chart)[axis[0]]).toContain('<a:t>First</a:t>');

    chart[axis]().setName('').setName('=Data!$C$1');
    expect(axes(chart)[axis[0]]).toContain('<c:f>Data!$C$1</c:f>');
    chart[axis]().setName('');
    expect(axes(chart)[axis[0]]).not.toContain('<c:title>');
  });

  test('rejects an invalid reference and a layout with dimensions', () => {
    const axis = newChart().xAxis();
    expect(() => axis.setName('=Data')).toThrow(
      invalidArg('Invalid cell reference for the text of a chart axis title: =Data.'),
    );
    expect(() =>
      axis.setLabelLayout(new ChartLayout().setOffset(0.1, 0.1).setDimensions(0.5, 0.5)),
    ).toThrow(invalidArg("The size of a chart axis title can't be set"));
  });
});

describe('Chart axis format', () => {
  test('writes the font, format and number format of the labels', () => {
    const xml = axisXml(
      newChart()
        .yAxis()
        .setFont(new ChartFont().setBold().setColor('red').setRotation(45))
        .setFormat(new ChartLine().setColor('blue').setWidth(2))
        .setNumFormat('0.00%'),
    );

    expect(xml).toContain('<c:numFmt formatCode="0.00%" sourceLinked="0"/>');
    expect(xml).toContain(
      '<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>' +
        '<c:txPr><a:bodyPr rot="2700000" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr b="1" i="0">' +
        '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>',
    );
  });

  test('goes back to the number format of the cells', () => {
    expect(axisXml(newChart().yAxis().setNumFormat('0.00').setNumFormat(''))).toContain(
      '<c:numFmt formatCode="General" sourceLinked="1"/>',
    );
  });

  test('turns gridlines on and off', () => {
    expect(gridlines(axisXml(newChart().yAxis()))).toEqual(['majorGridlines']);
    expect(
      gridlines(axisXml(newChart().yAxis().setMajorGridlines(false).setMinorGridlines(true))),
    ).toEqual(['minorGridlines']);
    expect(gridlines(axisXml(newChart().xAxis().setMajorGridlines(true)))).toEqual([
      'majorGridlines',
    ]);
  });

  test('writes the lines of gridlines', () => {
    expect(
      axisXml(
        newChart()
          .xAxis()
          .setMajorGridlinesLine(dashedLine('red'))
          .setMinorGridlinesLine(dashedLine('blue')),
      ),
    ).toContain(
      `<c:majorGridlines>${lineXml('FF0000')}</c:majorGridlines><c:minorGridlines>${lineXml('0000FF')}</c:minorGridlines>`,
    );

    const incomplete = new ChartLine().setTransparency(50);
    for (const set of ['setMajorGridlinesLine', 'setMinorGridlinesLine']) {
      expect(() => newChart().yAxis()[set](incomplete)).toThrow(invalidArg('needs a color'));
    }
  });

  test('reverses an axis', () => {
    expect(axisXml(newChart().yAxis())).toContain('<c:orientation val="minMax"/>');
    expect(axisXml(newChart().yAxis().setReverse())).toContain('<c:orientation val="maxMin"/>');
  });

  test('hides an axis', () => {
    expect(axisXml(newChart().yAxis().setHidden(true))).toContain('<c:delete val="1"/>');
    expect(axisXml(newChart().yAxis().setHidden(true).setHidden(false))).not.toContain('<c:delete');
  });
});

describe('Chart axis enums', () => {
  test.each([
    ['nextTo', 'nextTo'],
    ['high', 'high'],
    ['low', 'low'],
    ['none', 'none'],
  ])('writes the label position %s', (position, value) => {
    // Starts from another position, as nextTo is the default.
    const xml = axisXml(newChart().xAxis().setLabelPosition('high').setLabelPosition(position));
    expect(xml).toContain(`<c:tickLblPos val="${value}"/>`);
  });

  test.each([
    ['center', 'ctr'],
    ['left', 'l'],
    ['right', 'r'],
  ])('writes the label alignment %s', (alignment, value) => {
    const xml = axisXml(newChart().xAxis().setLabelAlignment('left').setLabelAlignment(alignment));
    expect(xml).toContain(`<c:lblAlgn val="${value}"/>`);
  });

  test.each([
    ['none', 'none'],
    ['inside', 'in'],
    ['outside', 'out'],
    ['cross', 'cross'],
  ])('writes the tick type %s', (tickType, value) => {
    const xml = axisXml(newChart().yAxis().setMajorTickType(tickType).setMinorTickType(tickType));
    expect(xml).toContain(`<c:majorTickMark val="${value}"/><c:minorTickMark val="${value}"/>`);
  });

  test.each(['days', 'months', 'years'])('writes the date unit type %s', (unitType) => {
    const xml = axisXml(
      newChart()
        .xAxis()
        .setDateAxis(true)
        .setMajorUnitDateType(unitType)
        .setMinorUnitDateType(unitType),
    );
    expect(xml).toContain(
      `<c:majorTimeUnit val="${unitType}"/><c:minorTimeUnit val="${unitType}"/>`,
    );
  });

  test.each([
    'hundreds',
    'thousands',
    'tenThousands',
    'hundredThousands',
    'millions',
    'tenMillions',
    'hundredMillions',
    'billions',
    'trillions',
  ])('writes the display unit type %s', (unitType) => {
    expect(axisXml(newChart().yAxis().setDisplayUnitType(unitType))).toContain(
      `<c:dispUnits><c:builtInUnit val="${unitType}"/><c:dispUnitsLbl><c:layout/></c:dispUnitsLbl></c:dispUnits>`,
    );
  });

  test('removes the display units with none', () => {
    const xml = axisXml(
      newChart().yAxis().setDisplayUnitType('millions').setDisplayUnitType('none'),
    );
    expect(xml).not.toContain('<c:dispUnits>');
  });

  test('hides the label of the display units', () => {
    const units = '<c:dispUnits><c:builtInUnit val="millions"/></c:dispUnits>';
    const axis = newChart().yAxis().setDisplayUnitType('millions').setDisplayUnitsVisible(false);
    expect(axisXml(axis)).toContain(units);
    expect(axisXml(axis.setDisplayUnitsVisible(true))).not.toContain(units);

    for (const withoutUnits of [newChart().yAxis(), axis.setDisplayUnitType('none')]) {
      expect(() => withoutUnits.setDisplayUnitsVisible(false)).toThrow(
        invalidArg('The Y axis has no display units: call setDisplayUnitType() first'),
      );
    }
  });

  test.each([
    ['setLabelPosition', 'nextto', 'label position'],
    ['setMajorTickType', 'in', 'tick type'],
    ['setMinorTickType', 'out', 'tick type'],
    ['setLabelAlignment', 'ctr', 'label alignment'],
    ['setMajorUnitDateType', 'weeks', 'date unit type'],
    ['setMinorUnitDateType', 'hours', 'date unit type'],
    ['setCrossing', 'zero', 'crossing'],
  ])('%s() rejects %s', (method, value, name) => {
    expect(() => newChart().xAxis()[method](value)).toThrow(
      invalidArg(`Invalid chart axis ${name}: ${value}. Use '`),
    );
  });

  test('setDisplayUnitType() rejects an unknown unit', () => {
    expect(() => newChart().yAxis().setDisplayUnitType('dozens')).toThrow(
      invalidArg("Invalid chart axis display unit type: dozens. Use 'none', 'hundreds'"),
    );
  });
});

describe('Chart axis crossing', () => {
  // The crossing of an axis is written in the other one.
  test.each([
    ['automatic', 'autoZero'],
    ['min', 'min'],
    ['max', 'max'],
  ])('writes %s', (crossing, value) => {
    const chart = newChart();
    chart.xAxis().setCrossing('min').setCrossing(crossing);
    chart.yAxis().setCrossing('min').setCrossing(crossing);
    const { x, y } = axes(chart);
    expect(x).toContain(`<c:crosses val="${value}"/>`);
    expect(y).toContain(`<c:crosses val="${value}"/>`);
  });

  test('writes a category number and a value', () => {
    const chart = newChart();
    chart.xAxis().setCrossing('categoryNumber', 3);
    chart.yAxis().setCrossing('axisValue', -2.5);
    const { x, y } = axes(chart);
    expect(y).toContain('<c:crossesAt val="3"/>');
    expect(x).toContain('<c:crossesAt val="-2.5"/>');
  });

  test('writes them for the swapped axes of a bar chart', () => {
    const chart = newChart('bar');
    chart.yAxis().setCrossing('categoryNumber', 2);
    chart.xAxis().setCrossing('axisValue', 1.5);
    const { x: categoryAxis, y: valueAxis } = axes(chart);
    expect(valueAxis).toContain('<c:crossesAt val="2"/>');
    expect(categoryAxis).toContain('<c:crossesAt val="1.5"/>');
  });

  test.each([[new Date('2026-01-01T00:00:00Z')], [january]])(
    'writes the date %s on a date axis',
    (date) => {
      const chart = newChart();
      chart.xAxis().setDateAxis(true).setCrossing('axisValue', date);
      expect(axes(chart).y).toContain(`<c:crossesAt val="${january}"/>`);
    },
  );

  test.each([
    [['categoryNumber', 0], 'must be a whole number from 1 to 2147483647, got 0'],
    [['categoryNumber', 1.5], 'must be a whole number from 1 to 2147483647, got 1.5'],
    [['categoryNumber'], "'categoryNumber' needs a number"],
    [['categoryNumber', '3'], "'categoryNumber' needs a number"],
    [['axisValue'], "'axisValue' needs a number or Date"],
    [['axisValue', '2026-01-01'], "'axisValue' needs a number or Date"],
    [['axisValue', Number.NaN], 'must be a finite number, got NaN'],
    [['axisValue', Number.POSITIVE_INFINITY], 'must be a finite number, got inf'],
    [['axisValue', new Date(Number.NaN)], 'Unsupported chart axis crossing: Invalid Date'],
    [['max', 3], "The chart axis crossing 'max' takes no value"],
  ])('rejects %j', (crossing, message) => {
    expect(() =>
      newChart()
        .xAxis()
        .setCrossing(...crossing),
    ).toThrow(invalidArg(message));
  });

  test('rejects a category number on a value axis', () => {
    for (const axis of [newChart().yAxis(), newChart('bar').xAxis(), newChart('scatter').xAxis()]) {
      expect(() => axis.setCrossing('categoryNumber', 1)).toThrow(
        invalidArg('Only a category axis can have a crossing at a category number'),
      );
    }
  });

  test('rejects a crossing that the type of a category axis does not have', () => {
    const chart = newChart();
    chart.xAxis().setCrossing('axisValue', 2);
    expect(() => insert(chart)).toThrow(
      invalidArg("The crossing of the X axis can't be a value because it has categories"),
    );

    chart.xAxis().setDateAxis(true).setCrossing('categoryNumber', 2);
    expect(() => insert(chart)).toThrow(
      invalidArg("The crossing of the X axis can't be a category number because it is a date axis"),
    );

    for (const date of [new Date('2026-01-01T12:00:00Z'), -1, 2_958_466]) {
      chart.xAxis().setCrossing('axisValue', date);
      expect(() => insert(chart)).toThrow(
        invalidArg('The crossing of the X axis must be a date without a time'),
      );
    }
  });
});

describe('Chart axis scale', () => {
  test('writes the bounds of a value axis', () => {
    expect(axisXml(newChart().yAxis().setMin(-0.5).setMax(1e21))).toContain(
      '<c:max val="1000000000000000000000"/><c:min val="-0.5"/>',
    );
    const chart = newChart('scatter');
    chart.xAxis().setMin(1).setMax(5).setMajorUnit(2);
    const { x } = axes(chart);
    expect(x).toContain('<c:max val="5"/><c:min val="1"/>');
    expect(x).toContain('<c:majorUnit val="2"/>');
  });

  test('writes the values of a bar chart on its X axis', () => {
    const chart = newChart('bar');
    chart.xAxis().setMax(9).setMajorUnit(3).setLogBase(2);
    chart.yAxis().setLabelInterval(2).setLabelAlignment('right').setPositionBetweenTicks(false);
    const { x: categoryAxis, y: valueAxis } = axes(chart);
    expect(valueAxis).toContain('<c:logBase val="2"/>');
    expect(valueAxis).toContain('<c:max val="9"/>');
    expect(valueAxis).toContain('<c:crossBetween val="midCat"/><c:majorUnit val="3"/>');
    expect(categoryAxis).toContain('<c:lblAlgn val="r"/>');
    expect(categoryAxis).toContain('<c:tickLblSkip val="2"/>');
  });

  test.each([
    [5, 5],
    [6, 5],
  ])('rejects a minimum of %s with a maximum of %s', (min, max) => {
    for (const set of [
      (axis) => axis.setMin(min).setMax(max),
      (axis) => axis.setMax(max).setMin(min),
    ]) {
      const chart = newChart();
      set(chart.yAxis());
      expect(() => insert(chart)).toThrow(
        invalidArg(
          `The minimum of the Y axis must be less than the maximum, got ${min} and ${max}`,
        ),
      );
    }
  });

  test('can have bounds that do not go together until both are replaced', () => {
    const chart = newChart();
    chart.yAxis().setMin(0).setMax(5).setMin(10).setMax(20);
    expect(axes(chart).y).toContain('<c:max val="20"/><c:min val="10"/>');
  });

  test.each([Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY])(
    'rejects the bound %s',
    (bound) => {
      const axis = newChart().yAxis();
      expect(() => axis.setMin(bound)).toThrow(
        invalidArg('The minimum of a chart axis must be a finite number'),
      );
      expect(() => axis.setMax(bound)).toThrow(
        invalidArg('The maximum of a chart axis must be a finite number'),
      );
    },
  );

  test.each([0, -1, Number.NaN, Number.POSITIVE_INFINITY])('rejects the unit %s', (unit) => {
    const axis = newChart().yAxis();
    expect(() => axis.setMajorUnit(unit)).toThrow(
      invalidArg('The major unit of a chart axis must be a finite number above 0'),
    );
    expect(() => axis.setMinorUnit(unit)).toThrow(
      invalidArg('The minor unit of a chart axis must be a finite number above 0'),
    );
  });

  test.each([2, 1000])('writes the logarithm base %s', (base) => {
    expect(axisXml(newChart().yAxis().setLogBase(base))).toContain(`<c:logBase val="${base}"/>`);
  });

  test.each([0, 1, 1001, 2.5, 65538, Number.NaN])('rejects the logarithm base %s', (base) => {
    expect(() => newChart().yAxis().setLogBase(base)).toThrow(
      invalidArg('The logarithm base of a chart axis must be a whole number from 2 to 1000'),
    );
  });

  test.each([0, -5])('rejects the bound %s on a logarithmic scale', (bound) => {
    const withMin = newChart();
    withMin.yAxis().setMin(bound).setLogBase(10);
    expect(() => insert(withMin)).toThrow(
      invalidArg('The minimum of the Y axis must be above 0 for a logarithmic scale'),
    );
    const withMax = newChart();
    withMax.yAxis().setLogBase(10).setMax(bound);
    expect(() => insert(withMax)).toThrow(
      invalidArg('The maximum of the Y axis must be above 0 for a logarithmic scale'),
    );
  });
});

describe('Chart category axes', () => {
  test('write the intervals, and leave the default to Excel', () => {
    const axis = newChart().xAxis().setLabelInterval(2).setTickInterval(65_535);
    expect(axisXml(axis)).toContain('<c:tickLblSkip val="2"/><c:tickMarkSkip val="65535"/>');
    expect(axisXml(axis.setLabelInterval(1).setTickInterval(1))).not.toMatch(/Skip/);
  });

  test.each([0, -1, 1.5, 65_536, Number.NaN])('reject the interval %s', (interval) => {
    const axis = newChart().xAxis();
    expect(() => axis.setLabelInterval(interval)).toThrow(
      invalidArg('The label interval of a chart axis must be a whole number from 1 to 65535'),
    );
    expect(() => axis.setTickInterval(interval)).toThrow(
      invalidArg('The tick interval of a chart axis must be a whole number from 1 to 65535'),
    );
  });

  // Both differ from the default of the chart type.
  test.each([
    ['column', false, 'midCat'],
    ['area', true, 'between'],
  ])(
    'place the categories of %s charts with setPositionBetweenTicks(%s)',
    (type, enable, value) => {
      const chart = newChart(type);
      expect(axes(chart).y).not.toContain(`<c:crossBetween val="${value}"/>`);
      chart.xAxis().setPositionBetweenTicks(enable);
      expect(axes(chart).y).toContain(`<c:crossBetween val="${value}"/>`);
    },
  );

  test('can be text axes or automatic', () => {
    const auto = '<c:auto val="1"/>';
    expect(axisXml(newChart().xAxis())).toContain(auto);
    expect(axisXml(newChart().xAxis().setTextAxis(true))).not.toContain(auto);
    expect(axisXml(newChart().xAxis().setTextAxis(true).setTextAxis(false))).toContain(auto);
  });

  test('can be date axes', () => {
    const xml = axisXml(
      newChart().xAxis().setDateAxis(true).setMinDate('2026-01-01').setMaxDate('2026-02-28'),
    );
    expect(xml).toMatch(/^<c:dateAx>/);
    expect(xml).toContain(`<c:max val="${january + 58}"/><c:min val="${january}"/>`);
    expect(xml).not.toContain('<c:auto');

    const text = axisXml(newChart().xAxis().setDateAxis(true).setDateAxis(false));
    expect(text).toMatch(/^<c:catAx>/);
    expect(text).not.toContain('<c:auto');
  });

  test('are automatic date axes in stock charts', () => {
    expect(axisXml(newChart('stock').xAxis().setMin(january))).toMatch(
      /^<c:dateAx>.*<c:min val="46023"\/>.*<c:auto val="1"\/>/,
    );
    expect(axisXml(newChart('stock').xAxis().setAutomaticAxis(false))).not.toContain('<c:auto');
    expect(axisXml(newChart('stock').xAxis().setDateAxis(false).setLabelInterval(2))).toMatch(
      /^<c:catAx>.*<c:tickLblSkip val="2"\/>/,
    );
  });

  test.each([
    [new Date('2026-01-01T00:00:00Z')],
    [Date.UTC(2026, 0, 1) / 1000],
    ['2026-01-01'],
    [{ year: 2026, month: 1, day: 1 }],
  ])('take the date %j', (date) => {
    expect(axisXml(newChart().xAxis().setDateAxis(true).setMinDate(date))).toContain(
      `<c:min val="${january}"/>`,
    );
    expect(axisXml(newChart().xAxis().setDateAxis(true).setMaxDate(date))).toContain(
      `<c:max val="${january}"/>`,
    );
  });

  test.each(['2026-02-30', 'January', new Date(Number.NaN), true])('reject the date %s', (date) => {
    const axis = newChart().xAxis().setDateAxis(true);
    expect(() => axis.setMinDate(date)).toThrow(invalidArg('chart axis date'));
    expect(() => axis.setMaxDate(date)).toThrow(invalidArg('chart axis date'));
  });

  test('take dates on the value axes of a scatter chart', () => {
    const chart = newChart('scatter');
    chart.xAxis().setMinDate('2026-01-01');
    expect(axes(chart).x).toContain(`<c:min val="${january}"/>`);
  });

  test.each([
    ['setMin', 1, 'a minimum'],
    ['setMax', 1, 'a maximum'],
    ['setMinDate', '2026-01-01', 'a minimum'],
    ['setMaxDate', '2026-01-01', 'a maximum'],
    ['setMajorUnit', 1, 'a major unit'],
    ['setMinorUnit', 1, 'a minor unit'],
    ['setMajorUnitDateType', 'days', 'a date unit type'],
    ['setMinorUnitDateType', 'days', 'a date unit type'],
  ])('reject %s() without setDateAxis()', (method, value, setting) => {
    const chart = newChart();
    chart.xAxis()[method](value);
    expect(() => insert(chart)).toThrow(
      invalidArg(`The X axis can only have ${setting} as a date axis: call setDateAxis(true)`),
    );
    chart.xAxis().setDateAxis(true);
    expect(() => insert(chart)).not.toThrow();
  });

  test.each([
    ['setLabelAlignment', 'left', 'center', 'a label alignment'],
    ['setLabelInterval', 2, 1, 'a label interval'],
    ['setTickInterval', 2, 1, 'a tick interval'],
  ])('reject %s() on a date axis', (method, value, defaultValue, setting) => {
    const chart = newChart();
    chart.xAxis().setDateAxis(true)[method](value);
    expect(() => insert(chart)).toThrow(
      invalidArg(`The X axis can't have ${setting} because it is a date axis`),
    );
    chart.xAxis()[method](defaultValue);
    expect(() => insert(chart)).not.toThrow();
  });

  test('reject units below a day and bounds that are not dates on a date axis', () => {
    for (const [axis, message] of [
      [newChart().xAxis().setMajorUnit(0.5), 'The major unit of the X axis must be at least 1'],
      [newChart().xAxis().setMinorUnit(0.5), 'The minor unit of the X axis must be at least 1'],
      [newChart().xAxis().setMin(-1), "The minimum of the X axis isn't a date"],
      [newChart().xAxis().setMax(2_958_466), "The maximum of the X axis isn't a date"],
      [
        newChart().xAxis().setMinDate('2026-02-01').setMaxDate('2026-01-01'),
        'The minimum of the X axis must be less than the maximum',
      ],
    ]) {
      expect(() => axisXml(axis.setDateAxis(true))).toThrow(invalidArg(message));
    }
  });

  test('reject the methods for the other type of category axis', () => {
    expect(() => newChart().xAxis().setAutomaticAxis(true)).toThrow(
      invalidArg("The X axis isn't a date axis: call setTextAxis(false) to make it automatic"),
    );
    expect(() => newChart('stock').xAxis().setTextAxis(true)).toThrow(
      invalidArg('The X axis is a date axis: call setDateAxis(false) to make it a text axis'),
    );
  });
});

describe('Chart axes of the wrong kind', () => {
  test.each([
    ['setDateAxis', true, 'be a date axis'],
    ['setTextAxis', true, 'be a text axis'],
    ['setAutomaticAxis', true, 'have an automatic type'],
    ['setLabelAlignment', 'left', 'have a label alignment'],
    ['setLabelInterval', 2, 'have a label interval'],
    ['setTickInterval', 2, 'have a tick interval'],
    ['setPositionBetweenTicks', true, 'have a position relative to the tick marks'],
    ['setMajorUnitDateType', 'days', 'have a date unit type'],
    ['setMinorUnitDateType', 'days', 'have a date unit type'],
  ])('reject %s() on a value axis', (method, value, ability) => {
    for (const [type, axis, name] of [
      ['column', 'yAxis', 'Y axis'],
      ['column', 'y2Axis', 'secondary Y axis'],
      ['bar', 'xAxis', 'X axis'],
      ['scatter', 'xAxis', 'X axis'],
    ]) {
      expect(() => newChart(type)[axis]()[method](value)).toThrow(
        invalidArg(
          `Only a category axis can ${ability}, and the ${name} of this chart is a value axis`,
        ),
      );
    }
  });

  test.each([
    ['setLogBase', 10, 'a logarithmic scale'],
    ['setDisplayUnitType', 'millions', 'display units'],
    ['setDisplayUnitsVisible', true, 'display units'],
  ])('reject %s() on a category axis', (method, value, setting) => {
    for (const [type, axis, name] of [
      ['column', 'xAxis', 'X axis'],
      ['stock', 'x2Axis', 'secondary X axis'],
      ['bar', 'yAxis', 'Y axis'],
    ]) {
      expect(() => newChart(type)[axis]()[method](value)).toThrow(
        invalidArg(
          `Only a value axis can have ${setting}, and the ${name} of this chart is a category axis`,
        ),
      );
    }
  });

  test.each([
    ['setMin', 1],
    ['setMax', 1],
    ['setMinDate', '2026-01-01'],
    ['setMaxDate', '2026-01-01'],
    ['setMajorUnit', 1],
    ['setMinorUnit', 1],
  ])('reject %s() on a category axis that can not have dates', (method, value) => {
    for (const axis of [newChart('bar').yAxis(), newChart('radar').xAxis()]) {
      expect(() => axis[method](value)).toThrow(invalidArg('Only a value axis can have'));
    }
  });

  test.each(['bar', 'barStacked', 'barPercentStacked'])('reject dates in %s charts', (type) => {
    expect(() => newChart(type).yAxis().setDateAxis(true)).toThrow(
      invalidArg("rust_xlsxwriter 0.107.0 can't write the date axis of a bar chart"),
    );
  });

  test('reject dates in radar charts', () => {
    expect(() => newChart('radar').xAxis().setDateAxis(true)).toThrow(
      invalidArg('Radar charts have no date axis'),
    );
  });
});

describe('Secondary chart axes', () => {
  test('have their own defaults', () => {
    const { x2, y2 } = axes(newChart('column', { secondary: true }));
    expect(x2).toContain('<c:delete val="1"/>');
    expect(x2).toContain('<c:tickLblPos val="none"/>');
    expect(y2).not.toContain('<c:delete');
    expect(y2).not.toContain('Gridlines');
    expect(y2).toContain('<c:crosses val="max"/>');
  });

  test('write their settings', () => {
    const chart = newChart('column', { secondary: true });
    chart.x2Axis().setHidden(false).setLabelPosition('nextTo').setLabelInterval(2);
    chart.y2Axis().setName('Share').setMin(0).setMax(1).setNumFormat('0%').setMajorGridlines(true);
    const { x, y, x2, y2 } = axes(chart);
    expect(x2).not.toContain('<c:delete');
    expect(x2).toContain('<c:tickLblPos val="nextTo"/>');
    expect(x2).toContain('<c:tickLblSkip val="2"/>');
    expect(y2).toContain('<a:t>Share</a:t>');
    expect(y2).toContain('<c:max val="1"/><c:min val="0"/>');
    expect(y2).toContain('<c:numFmt formatCode="0%" sourceLinked="0"/>');
    expect(y2).toContain('<c:majorGridlines/>');
    expect(x).not.toContain('Skip');
    expect(y).not.toContain('<c:title>');
  });

  test('are left out without a series that uses them', () => {
    const chart = newChart();
    chart.y2Axis().setMin(2).setMax(1);
    expect(Object.keys(axes(chart))).toEqual(['x', 'y']);

    chart.pushSeries(new ChartSeries().setValues('Data!$B$1:$B$3').setSecondaryAxis(true));
    expect(() => insert(chart)).toThrow(
      invalidArg('The minimum of the secondary Y axis must be less than the maximum'),
    );
  });

  test('are date axes if the primary ones are', () => {
    const chart = newChart('line', { secondary: true });
    chart.xAxis().setDateAxis(true);
    expect(axes(chart).x2).toMatch(/^<c:dateAx>/);

    chart.x2Axis().setMinDate('2026-01-01');
    expect(() => insert(chart)).toThrow(
      invalidArg('The secondary X axis can only have a minimum as a date axis'),
    );
    chart.x2Axis().setDateAxis(true);
    expect(axes(chart).x2).toMatch(/^<c:dateAx>.*<c:min val="46023"\/>/);
  });

  test('reject another type than the primary axis', () => {
    const message =
      'The secondary X axis must be a date axis if the X axis is one, and a text axis otherwise: call setDateAxis() for both';
    const onlySecondary = newChart('line', { secondary: true });
    onlySecondary.x2Axis().setDateAxis(true);
    expect(() => insert(onlySecondary)).toThrow(invalidArg(message));

    const onlyPrimary = newChart('line', { secondary: true });
    onlyPrimary.xAxis().setDateAxis(true);
    onlyPrimary.x2Axis().setTextAxis(true);
    expect(() => insert(onlyPrimary)).toThrow(invalidArg(message));
  });

  test('reject text settings if the primary axis has dates', () => {
    const chart = newChart('line', { secondary: true });
    chart.xAxis().setDateAxis(true);
    chart.x2Axis().setLabelInterval(2);
    expect(() => insert(chart)).toThrow(
      invalidArg("The secondary X axis can't have a label interval because it is a date axis"),
    );
  });

  test('swap in bar charts, and have values only in scatter charts', () => {
    const bar = newChart('bar', { secondary: true });
    bar.x2Axis().setMax(7);
    bar.y2Axis().setLabelAlignment('left');
    const { x2: categoryAxis, y2: valueAxis } = axes(bar);
    expect(valueAxis).toContain('<c:max val="7"/>');
    expect(categoryAxis).toContain('<c:lblAlgn val="l"/>');

    const scatter = newChart('scatter', { secondary: true });
    scatter.x2Axis().setMax(8);
    scatter.y2Axis().setLogBase(10);
    const { x2, y2 } = axes(scatter);
    expect(x2).toContain('<c:max val="8"/>');
    expect(y2).toContain('<c:logBase val="10"/>');
  });
});
