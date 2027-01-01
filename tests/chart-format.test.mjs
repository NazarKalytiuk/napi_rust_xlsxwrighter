/**
 * Tests for the title, chart area and plot area of charts, and for the formats,
 * fonts and layouts that chart elements take.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  ChartArea,
  ChartFont,
  ChartFormat,
  ChartGradientFill,
  ChartGradientStop,
  ChartLayout,
  ChartLine,
  ChartPatternFill,
  ChartPlotArea,
  ChartSolidFill,
  ChartTitle,
  Workbook,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

/** A column chart with one series. */
function newChart() {
  const chart = new Chart('column');
  chart.addSeries({ values: 'Data!$A$1:$A$3' });
  return chart;
}

/** The chart XML of a workbook with `chart` inserted on the worksheet `Data`. */
function chartXml(chart) {
  const workbook = new Workbook();
  workbook
    .addWorksheet('Data')
    .writeColumn(0, 0, [1, 2, 3])
    .write(0, 1, 'Title from a cell')
    .insertChart(0, 3, chart);
  return readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
}

/** The `<c:title>` element, if the chart has one. */
function titleXml(chart) {
  return /<c:title>.*?<\/c:title>/.exec(chartXml(chart))?.[0];
}

/** The `<c:spPr>` element of the plot area, if it has one. */
function plotAreaFormat(chart) {
  return /<c:spPr>((?!<c:spPr>).)*<\/c:spPr>(?=<\/c:plotArea>)/.exec(chartXml(chart))?.[0];
}

/** The `<c:spPr>` element of a plot area with `format`. */
function formatXml(format) {
  const chart = newChart();
  chart.plotArea().setFormat(format);
  return plotAreaFormat(chart);
}

/** The attributes and elements of the title text, as written for the text run. */
function runProperties(font) {
  const chart = newChart();
  chart.title().setName('Title').setFont(font);
  return /<a:rPr\b.*?(?=<a:t>)/.exec(titleXml(chart))[0];
}

/** A gradient from red to blue. */
function redToBlue() {
  return new ChartGradientFill().setGradientStops([
    new ChartGradientStop('red', 0),
    new ChartGradientStop('blue', 100),
  ]);
}

const redAndBlueStops =
  '<a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst>';

/** Matches an `InvalidArg` error with `message`. */
function invalidArg(message) {
  return expect.objectContaining({ code: 'InvalidArg', message });
}

describe('Chart title', () => {
  test('writes a text with a font, format, position and overlay', () => {
    const chart = newChart();
    const title = chart
      .title()
      .setName('Sales & costs')
      .setFont(new ChartFont().setSize(18).setColor('red'))
      .setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor('yellow')))
      .setLayout(new ChartLayout().setOffset(0.25, 0.05))
      .setOverlay(true);

    expect(title).toBeInstanceOf(ChartTitle);
    expect(titleXml(chart)).toBe(
      '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>' +
        '<a:pPr><a:defRPr sz="1800"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:pPr>' +
        '<a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>' +
        '<a:t>Sales &amp; costs</a:t></a:r></a:p></c:rich></c:tx>' +
        '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.25"/><c:y val="0.05"/></c:manualLayout></c:layout>' +
        '<c:overlay val="1"/>' +
        '<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></c:spPr></c:title>',
    );
  });

  test.each(['=Data!$B$1', 'Data!$B$1', 'Data!B1'])('takes the text from the cell %s', (name) => {
    const chart = newChart();
    chart.title().setName(name).setFont(new ChartFont().setItalic());
    const xml = titleXml(chart);

    expect(xml).toContain(
      '<c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Title from a cell</c:v></c:pt></c:strCache></c:strRef>',
    );
    expect(xml).toContain('<a:defRPr i="1" baseline="0"/>');
  });

  test('replaces the name, except a text by a cell reference', () => {
    const chart = newChart();
    chart.title().setName('=Data!$B$1').setName('First').setName('Second');
    expect(titleXml(chart)).toContain('<a:t>Second</a:t>');

    expect(() => chart.title().setName('=Data!$B$1')).toThrow(
      invalidArg(
        "The cell reference =Data!$B$1 can't replace the text of a chart title: clear the text with an empty string first",
      ),
    );
    expect(titleXml(chart)).toContain('<a:t>Second</a:t>');

    chart.title().setName('').setName('=Data!$B$1');
    expect(titleXml(chart)).toContain('<c:f>Data!$B$1</c:f>');
    chart.title().setName('');
    expect(titleXml(chart)).toBeUndefined();
  });

  test('rejects an invalid cell reference', () => {
    expect(() => newChart().title().setName('=Data')).toThrow(
      invalidArg(
        'Invalid cell reference for the text of a chart title: =Data. It needs a worksheet name, as in Sheet1!$A$1:$A$5',
      ),
    );
  });

  test('shares its settings with setTitle()', () => {
    const chart = newChart();
    chart.title().setFont(new ChartFont().setBold());
    chart.setTitle('Sales');

    expect(titleXml(chart)).toContain('<a:rPr lang="en-US" b="1"/><a:t>Sales</a:t>');
    expect(() => chart.title().setName('=Data!$B$1')).toThrow(
      invalidArg(expect.stringContaining("can't replace the text of a chart title")),
    );
  });

  test('hides the title for good', () => {
    const chart = newChart();
    chart.title().setName('Sales').setHidden().setName('Costs');

    const xml = chartXml(chart);
    expect(xml).toContain('<c:autoTitleDeleted val="1"/>');
    expect(xml).not.toContain('<c:title>');
  });

  test('turns the overlay off and the position back to automatic', () => {
    const chart = newChart();
    chart
      .title()
      .setName('Sales')
      .setLayout(new ChartLayout().setOffset(0.1, 0.1))
      .setLayout(new ChartLayout())
      .setOverlay(true)
      .setOverlay(false);

    expect(titleXml(chart)).toContain('</c:tx><c:layout/></c:title>');
  });

  test('rejects a layout with dimensions', () => {
    const layout = new ChartLayout().setOffset(0.1, 0.1).setDimensions(0.5, 0.1);
    expect(() => newChart().title().setLayout(layout)).toThrow(
      invalidArg("The size of a chart title can't be set: use a layout without setDimensions()"),
    );
  });
});

describe('Chart area and plot area', () => {
  test('writes the format of each area', () => {
    const chart = newChart();
    const chartArea = chart.chartArea().setFormat(new ChartSolidFill().setColor('#FFFFB3'));
    const plotArea = chart.plotArea().setFormat(new ChartSolidFill().setColor('#F2F2F2'));

    expect(chartArea).toBeInstanceOf(ChartArea);
    expect(plotArea).toBeInstanceOf(ChartPlotArea);
    const xml = chartXml(chart);
    expect(xml).toContain(
      '<c:spPr><a:solidFill><a:srgbClr val="F2F2F2"/></a:solidFill></c:spPr></c:plotArea>',
    );
    expect(xml).toContain(
      '</c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFB3"/></a:solidFill></c:spPr><c:printSettings>',
    );
  });

  test('writes the position and size of the plot area', () => {
    const chart = newChart();
    chart.plotArea().setLayout(new ChartLayout().setOffset(0.2, 0).setDimensions(0.7, 1));
    expect(chartXml(chart)).toContain(
      '<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.2"/><c:y val="0"/><c:w val="0.7"/><c:h val="1"/></c:manualLayout></c:layout>',
    );

    chart.plotArea().setLayout(new ChartLayout());
    expect(chartXml(chart)).toContain('<c:plotArea><c:layout/>');
  });
});

describe('Chart formats', () => {
  test('writes a fill and a border', () => {
    const format = new ChartFormat()
      .setSolidFill(new ChartSolidFill().setColor('#4F81BD').setTransparency(25))
      .setBorder(new ChartLine().setColor('black').setWidth(2.3));

    expect(formatXml(format)).toBe(
      '<c:spPr><a:solidFill><a:srgbClr val="4F81BD"><a:alpha val="75000"/></a:srgbClr></a:solidFill>' +
        '<a:ln w="28575"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr>',
    );
  });

  test('writes no fill and no line', () => {
    const none = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>';
    expect(formatXml(new ChartFormat().setNoFill().setNoLine())).toBe(none);
    expect(formatXml(new ChartFormat().setNoFill().setNoBorder())).toBe(none);
  });

  test('writes nothing for an empty format, also to reset one', () => {
    const chart = newChart();
    chart.plotArea().setFormat(new ChartSolidFill()).setFormat(new ChartFormat());
    expect(plotAreaFormat(chart)).toBeUndefined();
  });

  test('uses the last fill and the last line', () => {
    const solid = new ChartSolidFill().setColor('red');
    const pattern = new ChartPatternFill().setPattern('wave');
    const line = new ChartLine().setColor('blue');

    expect(formatXml(new ChartFormat().setNoFill().setSolidFill(solid))).toContain('<a:solidFill>');
    expect(formatXml(new ChartFormat().setSolidFill(solid).setPatternFill(pattern))).toBe(
      '<c:spPr><a:pattFill prst="wave"></a:pattFill></c:spPr>',
    );
    expect(
      formatXml(new ChartFormat().setPatternFill(pattern).setGradientFill(redToBlue())),
    ).toContain('<c:spPr><a:gradFill>');
    expect(formatXml(new ChartFormat().setGradientFill(redToBlue()).setNoFill())).toBe(
      '<c:spPr><a:noFill/></c:spPr>',
    );
    expect(formatXml(new ChartFormat().setNoLine().setLine(line))).toBe(
      '<c:spPr><a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>',
    );
  });

  test('takes a single line or fill as the format', () => {
    expect(formatXml(new ChartLine().setColor('blue'))).toBe(
      '<c:spPr><a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>',
    );
    expect(formatXml(new ChartSolidFill())).toBe(
      '<c:spPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill></c:spPr>',
    );
    expect(formatXml(new ChartPatternFill())).toBe(
      '<c:spPr><a:pattFill prst="pct5"></a:pattFill></c:spPr>',
    );
    expect(formatXml(redToBlue())).toContain(redAndBlueStops);
  });

  test('writes theme colors as scheme colors', () => {
    const format = new ChartFormat()
      .setGradientFill(
        new ChartGradientFill().setGradientStops([
          new ChartGradientStop('theme:4:0', 0),
          new ChartGradientStop('theme:0:1', 100),
        ]),
      )
      .setLine(new ChartLine().setColor('theme:5:3').setTransparency(10));
    const xml = formatXml(format);

    expect(xml).toContain('<a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>');
    expect(xml).toContain(
      '<a:gs pos="100000"><a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr></a:gs>',
    );
    expect(xml).toContain(
      '<a:schemeClr val="accent2"><a:lumMod val="60000"/><a:lumOff val="40000"/><a:alpha val="90000"/></a:schemeClr>',
    );
    expect(runProperties(new ChartFont().setColor('theme:1:0'))).toBe(
      '<a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr>',
    );
  });

  test('keeps a copy of everything it is given', () => {
    const fill = new ChartSolidFill().setColor('yellow');
    const line = new ChartLine().setColor('black');
    const format = new ChartFormat().setSolidFill(fill).setLine(line);
    const gradient = redToBlue();
    const font = new ChartFont().setSize(8);
    const layout = new ChartLayout().setOffset(0.1, 0.2);
    const chart = newChart();
    chart.plotArea().setFormat(format);
    chart.chartArea().setFormat(gradient);
    chart.title().setName('Copy').setFont(font).setLayout(layout);
    const before = chartXml(chart);

    fill.setColor('red');
    line.setColor('red');
    format.setNoFill().setNoLine();
    gradient.setType('radial');
    font.setSize(20);
    layout.setOffset(0.5, 0.5);

    expect(chartXml(chart)).toBe(before);
    expect(before).toContain('<a:srgbClr val="FFFF00"/>');
    expect(before).toContain('sz="800"');
  });

  test('copies the chart into the worksheet', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet('Data');
    const chart = newChart();
    const title = chart.title().setName('First');
    worksheet.insertChart(0, 3, chart);
    title.setName('Second').setFont(new ChartFont().setItalic());
    chart.plotArea().setFormat(new ChartFormat().setNoFill());
    worksheet.insertChartWithOffset(20, 3, chart, 5, 5);

    const buffer = workbook.saveToBuffer();
    const first = readXlsxPart(buffer, 'xl/charts/chart1.xml');
    const second = readXlsxPart(buffer, 'xl/charts/chart2.xml');
    expect(first).toContain('<a:rPr lang="en-US"/><a:t>First</a:t>');
    expect(first).not.toContain('<a:noFill/>');
    expect(second).toContain('<a:rPr lang="en-US" i="1" baseline="0"/><a:t>Second</a:t>');
    expect(second).toContain('<a:noFill/>');
  });
});

describe('Chart lines', () => {
  test.each([
    ['roundDot', 'sysDot'],
    ['squareDot', 'sysDash'],
    ['dash', 'dash'],
    ['dashDot', 'dashDot'],
    ['longDash', 'lgDash'],
    ['longDashDot', 'lgDashDot'],
    ['longDashDotDot', 'lgDashDotDot'],
  ])('writes the %s dash type as %s', (dashType, preset) => {
    expect(formatXml(new ChartLine().setColor('blue').setDashType(dashType))).toBe(
      `<c:spPr><a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="${preset}"/></a:ln></c:spPr>`,
    );
  });

  test('writes a solid dash type without a preset dash', () => {
    expect(formatXml(new ChartLine().setDashType('dash').setDashType('solid').setWidth(1))).toBe(
      '<c:spPr><a:ln w="12700"/></c:spPr>',
    );
  });

  test('hides a line and shows it again', () => {
    const line = new ChartLine().setColor('blue').setHidden(true);
    expect(formatXml(line)).toBe('<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>');
    expect(formatXml(line.setHidden(false))).toContain('<a:srgbClr val="0000FF"/>');
  });

  test('writes the transparency, which needs a color', () => {
    const line = new ChartLine().setTransparency(40);
    const message = 'A chart line with a transparency needs a color: call setColor()';
    expect(() => new ChartFormat().setLine(line)).toThrow(invalidArg(message));
    expect(() => new ChartFormat().setBorder(line)).toThrow(invalidArg(message));
    expect(() => newChart().chartArea().setFormat(line)).toThrow(invalidArg(message));

    expect(formatXml(line.setColor('blue'))).toContain(
      '<a:srgbClr val="0000FF"><a:alpha val="60000"/></a:srgbClr>',
    );
    expect(formatXml(new ChartLine().setTransparency(40).setTransparency(0))).toBe(
      '<c:spPr><a:ln/></c:spPr>',
    );
  });
});

describe('Chart pattern fills', () => {
  test.each([
    ['dotted5Percent', 'pct5'],
    ['dotted10Percent', 'pct10'],
    ['dotted20Percent', 'pct20'],
    ['dotted25Percent', 'pct25'],
    ['dotted30Percent', 'pct30'],
    ['dotted40Percent', 'pct40'],
    ['dotted50Percent', 'pct50'],
    ['dotted60Percent', 'pct60'],
    ['dotted70Percent', 'pct70'],
    ['dotted75Percent', 'pct75'],
    ['dotted80Percent', 'pct80'],
    ['dotted90Percent', 'pct90'],
    ['diagonalStripesLightDownwards', 'ltDnDiag'],
    ['diagonalStripesLightUpwards', 'ltUpDiag'],
    ['diagonalStripesDarkDownwards', 'dkDnDiag'],
    ['diagonalStripesDarkUpwards', 'dkUpDiag'],
    ['diagonalStripesWideDownwards', 'wdDnDiag'],
    ['diagonalStripesWideUpwards', 'wdUpDiag'],
    ['verticalStripesLight', 'ltVert'],
    ['horizontalStripesLight', 'ltHorz'],
    ['verticalStripesNarrow', 'narVert'],
    ['horizontalStripesNarrow', 'narHorz'],
    ['verticalStripesDark', 'dkVert'],
    ['horizontalStripesDark', 'dkHorz'],
    ['stripesBackslashes', 'dashDnDiag'],
    ['stripesForwardSlashes', 'dashUpDiag'],
    ['horizontalStripesAlternating', 'dashHorz'],
    ['verticalStripesAlternating', 'dashVert'],
    ['smallConfetti', 'smConfetti'],
    ['largeConfetti', 'lgConfetti'],
    ['zigzag', 'zigZag'],
    ['wave', 'wave'],
    ['diagonalBrick', 'diagBrick'],
    ['horizontalBrick', 'horzBrick'],
    ['weave', 'weave'],
    ['plaid', 'plaid'],
    ['divot', 'divot'],
    ['dottedGrid', 'dotGrid'],
    ['dottedDiamond', 'dotDmnd'],
    ['shingle', 'shingle'],
    ['trellis', 'trellis'],
    ['sphere', 'sphere'],
    ['smallGrid', 'smGrid'],
    ['largeGrid', 'lgGrid'],
    ['smallCheckerboard', 'smCheck'],
    ['largeCheckerboard', 'lgCheck'],
    ['outlinedDiamondGrid', 'openDmnd'],
    ['solidDiamondGrid', 'solidDmnd'],
  ])('writes the %s pattern as %s', (pattern, preset) => {
    expect(formatXml(new ChartPatternFill().setPattern(pattern).setForegroundColor('red'))).toBe(
      `<c:spPr><a:pattFill prst="${preset}"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill></c:spPr>`,
    );
  });

  test('writes the background color', () => {
    const fill = new ChartPatternFill().setForegroundColor('black').setBackgroundColor('silver');
    expect(formatXml(fill)).toContain('<a:bgClr><a:srgbClr val="C0C0C0"/></a:bgClr>');
  });
});

describe('Chart gradient fills', () => {
  test.each([
    ['linear', '<a:gradFill>', '<a:lin ang="5400000" scaled="0"/>'],
    [
      'radial',
      '<a:gradFill flip="none" rotWithShape="1">',
      '<a:path path="circle"><a:fillToRect l="100000" t="100000"/></a:path><a:tileRect r="-100000" b="-100000"/>',
    ],
    [
      'rectangular',
      '<a:gradFill flip="none" rotWithShape="1">',
      '<a:path path="rect"><a:fillToRect l="100000" t="100000"/></a:path><a:tileRect r="-100000" b="-100000"/>',
    ],
    [
      'path',
      '<a:gradFill flip="none" rotWithShape="1">',
      '<a:path path="shape"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path><a:tileRect/>',
    ],
  ])('writes a %s gradient', (type, start, end) => {
    expect(formatXml(redToBlue().setType(type))).toBe(
      `<c:spPr>${start}${redAndBlueStops}${end}</a:gradFill></c:spPr>`,
    );
  });

  test.each([
    [0, '0'],
    [45, '2700000'],
    [359, '21540000'],
  ])('writes an angle of %s degrees', (angle, units) => {
    expect(formatXml(redToBlue().setAngle(angle))).toContain(`<a:lin ang="${units}" scaled="0"/>`);
  });

  test.each([2, 10])('writes %s stops', (count) => {
    const stops = Array.from({ length: count }, (_, index) => new ChartGradientStop('red', index));
    const xml = formatXml(new ChartGradientFill().setGradientStops(stops));
    expect(xml.match(/<a:gs pos="\d000"|<a:gs pos="0"/g)).toHaveLength(count);
  });

  test.each([0, 1, 11])('rejects %s stops', (count) => {
    const stops = Array.from({ length: count }, (_, index) => new ChartGradientStop('red', index));
    expect(() => new ChartGradientFill().setGradientStops(stops)).toThrow(
      invalidArg(`A gradient fill must have 2 to 10 stops, got ${count}`),
    );
  });

  test('rejects a fill without stops', () => {
    const message = 'A chart gradient fill needs stops: call setGradientStops()';
    const fill = new ChartGradientFill().setType('radial');
    expect(() => new ChartFormat().setGradientFill(fill)).toThrow(invalidArg(message));
    expect(() => newChart().plotArea().setFormat(fill)).toThrow(invalidArg(message));
    expect(() => newChart().title().setFormat(fill)).toThrow(invalidArg(message));
  });

  test.each([-1, 101, 33.3, 256, Number.NaN])('rejects a stop at %s percent', (position) => {
    expect(() => new ChartGradientStop('red', position)).toThrow(
      invalidArg(
        `The position of a gradient stop must be a whole number from 0 to 100, got ${position}`,
      ),
    );
  });

  test.each([-1, 360, 45.5, 65536, Number.NaN])('rejects an angle of %s', (angle) => {
    expect(() => new ChartGradientFill().setAngle(angle)).toThrow(
      invalidArg(`The angle of a gradient must be a whole number from 0 to 359, got ${angle}`),
    );
  });
});

describe('Chart fonts', () => {
  test('writes every property', () => {
    const font = new ChartFont()
      .setName('Arial')
      .setSize(10.5)
      .setBold()
      .setItalic()
      .setUnderline()
      .setStrikethrough()
      .setColor('#1F497D')
      .setPitchFamily(34)
      .setCharacterSet(2);

    expect(runProperties(font)).toBe(
      '<a:rPr lang="en-US" sz="1050" b="1" i="1" u="sng" strike="sngStrike" baseline="0">' +
        '<a:solidFill><a:srgbClr val="1F497D"/></a:solidFill>' +
        '<a:latin typeface="Arial" pitchFamily="34" charset="2"/></a:rPr>',
    );
  });

  test('turns off the default bold of a title', () => {
    expect(runProperties(new ChartFont().setBold().unsetBold())).toBe(
      '<a:rPr lang="en-US" b="0"/>',
    );
  });

  test.each([
    [0, '<a:bodyPr rot="0" vert="horz"/>'],
    [-90, '<a:bodyPr rot="-5400000" vert="horz"/>'],
    [45, '<a:bodyPr rot="2700000" vert="horz"/>'],
    [90, '<a:bodyPr rot="5400000" vert="horz"/>'],
    [270, '<a:bodyPr rot="0" vert="wordArtVert"/>'],
    [271, '<a:bodyPr rot="0" vert="eaVert"/>'],
  ])('writes a rotation of %s', (rotation, bodyProperties) => {
    const chart = newChart();
    chart.title().setName('Title').setFont(new ChartFont().setRotation(rotation));
    expect(titleXml(chart)).toContain(bodyProperties);
  });

  test.each([
    [true, '<a:pPr rtl="1">'],
    [false, '<a:pPr rtl="0">'],
  ])('writes right to left text: %s', (enable, paragraphProperties) => {
    const chart = newChart();
    chart.title().setName('Title').setFont(new ChartFont().setRightToLeft(enable));
    expect(titleXml(chart)).toContain(paragraphProperties);
  });

  test.each([-91, 91, 269, 272, 12.5, 65536, Number.NaN])(
    'rejects a rotation of %s',
    (rotation) => {
      expect(() => new ChartFont().setRotation(rotation)).toThrow(
        invalidArg(
          `Chart font rotation must be an integer from -90 to 90, 270 (stacked) or 271 (stacked East Asian), got ${rotation}`,
        ),
      );
    },
  );

  test.each([0.99, 4000.01, Number.NaN])('rejects a size of %s', (size) => {
    expect(() => new ChartFont().setSize(size)).toThrow(
      invalidArg(`Chart font size must be between 1 and 4000 points, got ${size}`),
    );
  });

  test('rejects a pitch family and character set that Excel does not have', () => {
    expect(() => new ChartFont().setPitchFamily(35)).toThrow(
      invalidArg(
        'Chart font pitch family must be a pitch from 0 to 2 plus 16 times a family from 0 to 5, got 35',
      ),
    );
    expect(() => new ChartFont().setPitchFamily(96)).toThrow(
      invalidArg(
        'Chart font pitch family must be a pitch from 0 to 2 plus 16 times a family from 0 to 5, got 96',
      ),
    );
    expect(() => new ChartFont().setPitchFamily(256)).toThrow(
      invalidArg('Chart font pitch family must be a whole number from 0 to 255, got 256'),
    );
    expect(() => new ChartFont().setCharacterSet(128)).toThrow(
      invalidArg('Chart font character set must be a whole number from 0 to 127, got 128'),
    );
  });
});

describe('Chart layouts', () => {
  test.each([-0.01, 1.01, Number.NaN])('rejects an offset of %s', (offset) => {
    expect(() => new ChartLayout().setOffset(offset, 0.5)).toThrow(
      invalidArg(`The x offset of a chart layout must be from 0 to 1, got ${offset}`),
    );
    expect(() => new ChartLayout().setOffset(0.5, offset)).toThrow(
      invalidArg(`The y offset of a chart layout must be from 0 to 1, got ${offset}`),
    );
  });

  test.each([0, -0.5, 1.01, Number.NaN])('rejects a dimension of %s', (size) => {
    expect(() => new ChartLayout().setDimensions(size, 0.5)).toThrow(
      invalidArg(`The width of a chart layout must be above 0 and up to 1, got ${size}`),
    );
    expect(() => new ChartLayout().setDimensions(0.5, size)).toThrow(
      invalidArg(`The height of a chart layout must be above 0 and up to 1, got ${size}`),
    );
  });
});

describe('Chart format validation', () => {
  test.each([
    ['solid fill', (color) => new ChartSolidFill().setColor(color)],
    ['pattern foreground', (color) => new ChartPatternFill().setForegroundColor(color)],
    ['pattern background', (color) => new ChartPatternFill().setBackgroundColor(color)],
    ['gradient stop', (color) => new ChartGradientStop(color, 0)],
    ['line', (color) => new ChartLine().setColor(color)],
    ['font', (color) => new ChartFont().setColor(color)],
  ])('rejects an invalid %s color', (_target, setColor) => {
    expect(() => setColor('#12345')).toThrow(invalidArg('Invalid color: #12345'));
    expect(() => setColor('theme:4:6')).toThrow(
      invalidArg(
        "Invalid color: theme:4:6. Theme colors are 'theme:<color>:<shade>' with a color of 0-9 and a shade of 0-5",
      ),
    );
  });

  test.each([101, -1, 12.5, Number.NaN])('rejects a transparency of %s', (transparency) => {
    const message = `Transparency must be an integer from 0 to 100, got ${transparency}`;
    expect(() => new ChartSolidFill().setTransparency(transparency)).toThrow(invalidArg(message));
    expect(() => new ChartLine().setTransparency(transparency)).toThrow(invalidArg(message));
  });

  test.each([-0.5, 1584.25, Number.NaN])('rejects a line width of %s', (width) => {
    expect(() => new ChartLine().setWidth(width)).toThrow(
      invalidArg(`Chart line width must be between 0 and 1584 points, got ${width}`),
    );
  });

  test('rejects unknown option names and formats of another kind', () => {
    expect(() => new ChartPatternFill().setPattern('dotted15Percent')).toThrow(
      invalidArg('Invalid chart pattern fill type: dotted15Percent'),
    );
    expect(() => new ChartLine().setDashType('dotted')).toThrow(
      invalidArg(
        "Invalid chart line dash type: dotted. Use 'solid', 'roundDot', 'squareDot', 'dash', 'dashDot', 'longDash', 'longDashDot' or 'longDashDotDot'",
      ),
    );
    expect(() => new ChartGradientFill().setType('conic')).toThrow(
      invalidArg(
        "Invalid chart gradient fill type: conic. Use 'linear', 'radial', 'rectangular' or 'path'",
      ),
    );
    expect(() => newChart().plotArea().setFormat(new ChartFont())).toThrow(
      expect.objectContaining({ code: 'InvalidArg' }),
    );
  });
});
