/**
 * Tests for the conditional format classes and Worksheet.addConditionalFormat()
 */

import { describe, expect, test } from 'vitest';
import {
  ConditionalFormat2ColorScale,
  ConditionalFormat3ColorScale,
  ConditionalFormatAverage,
  ConditionalFormatBlank,
  ConditionalFormatCell,
  ConditionalFormatCustomIcon,
  ConditionalFormatDataBar,
  ConditionalFormatDate,
  ConditionalFormatDuplicate,
  ConditionalFormatError,
  ConditionalFormatFormula,
  ConditionalFormatIconSet,
  ConditionalFormatText,
  ConditionalFormatTop,
  Format,
  Formula,
  Workbook,
} from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const SHEET = 'xl/worksheets/sheet1.xml';

/** The XML of a worksheet with the conditional format on B2:B6. */
function sheetXml(conditionalFormat) {
  const workbook = new Workbook();
  workbook.addWorksheet().addConditionalFormat(1, 1, 5, 1, conditionalFormat);
  return readXlsxPart(workbook.saveToBuffer(), SHEET);
}

/** The `<conditionalFormatting>` elements, which every version of Excel reads. */
function classicXml(sheet) {
  return sheet.match(/<conditionalFormatting .*?<\/conditionalFormatting>/g) ?? [];
}

/** The `<x14:conditionalFormatting>` elements for Excel 2010 and later. */
function x14Xml(sheet) {
  return sheet.match(/<x14:conditionalFormatting .*?<\/x14:conditionalFormatting>/g) ?? [];
}

/** The one classic rule of a worksheet, without its range. */
function classicRule(conditionalFormat) {
  const [formatting, ...others] = classicXml(sheetXml(conditionalFormat));
  expect(others).toEqual([]);
  expect(formatting).toContain('<conditionalFormatting sqref="B2:B6">');
  return formatting.replace(/^<conditionalFormatting [^>]*>|<\/conditionalFormatting>$/g, '');
}

/** A format for the cells that match a rule. */
const red = () => new Format().setFontColor('red');

/** The `<x14:dataBar>` element with the options for Excel 2010 and later. */
const x14DataBar = (conditionalFormat) =>
  /<x14:dataBar .*<\/x14:dataBar>/.exec(x14Xml(sheetXml(conditionalFormat))[0])[0];

const icon = () => new ConditionalFormatCustomIcon();

/** The XML of the rule in the test of copies, as it was first added. */
const greaterThanOne = (sqref, priority) =>
  `<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" dxfId="0" priority="${priority}" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>`;

/** The XML of a worksheet that `add` adds a conditional format to. */
const writeSheet = (add) => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet();
  add(worksheet);
  return readXlsxPart(workbook.saveToBuffer(), SHEET);
};

/** Adds a conditional format to a new worksheet when called. */
const adding = (conditionalFormat) => () =>
  new Workbook().addWorksheet().addConditionalFormat(0, 0, 9, 0, conditionalFormat);

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

const worksheetModes = [
  ['standard', (workbook) => workbook.addWorksheet()],
  ['constant memory', (workbook) => workbook.addWorksheetWithConstantMemory()],
  ['low memory', (workbook) => workbook.addWorksheetWithLowMemory()],
];

describe('ConditionalFormatCell', () => {
  test.each([
    'equal',
    'notEqual',
    'greaterThan',
    'lessThan',
    'greaterThanOrEqual',
    'lessThanOrEqual',
  ])('writes the rule %s with one value', (rule) => {
    expect(classicRule(new ConditionalFormatCell().setRule(rule, 50))).toBe(
      `<cfRule type="cellIs" priority="1" operator="${rule}"><formula>50</formula></cfRule>`,
    );
  });

  test.each(['between', 'notBetween'])('writes the rule %s with two values', (rule) => {
    expect(classicRule(new ConditionalFormatCell().setRule(rule, 40.5, new Formula('=$D$1')))).toBe(
      `<cfRule type="cellIs" priority="1" operator="${rule}"><formula>40.5</formula><formula>$D$1</formula></cfRule>`,
    );
  });

  test.each([
    ['a number', -0.25, '-0.25'],
    ['text', 'Done', '"Done"'],
    ['empty text', '', '""'],
    ['text with quotes', 'a "b"', '"a ""b"""'],
    ['text in quotes', '"b"', '"""b"""'],
    ['text that starts with =', '=A1', '"=A1"'],
    ['text with markup', 'a<b', '"a&lt;b"'],
    ['the longest text', 'x'.repeat(255), `"${'x'.repeat(255)}"`],
    ['a boolean', true, 'TRUE'],
    ['a UTC date', new Date(Date.UTC(2024, 0, 1)), '45292'],
    ['a UTC date and time', new Date(Date.UTC(2024, 0, 1, 18)), '45292.75'],
    ['a formula', new Formula('=$A$1*2').setResult('4'), '$A$1*2'],
  ])('writes %s', (_kind, value, formula) => {
    expect(classicRule(new ConditionalFormatCell().setRule('equal', value))).toContain(
      `<formula>${formula}</formula>`,
    );
  });

  test.each([
    ['null', null, 'Unsupported conditional format value'],
    ['no value', undefined, 'Unsupported conditional format value'],
    ['an array', [1], 'Unsupported conditional format value'],
    ['another object', {}, 'Missing field `formula`'],
    ['NaN', Number.NaN, 'must be a finite number, got NaN'],
    ['Infinity', Infinity, 'must be a finite number, got inf'],
    ['an invalid date', new Date(Number.NaN), 'Invalid Date'],
    ['a date before 1900', new Date(Date.UTC(1899, 0, 1)), "outside Excel's range"],
    ['an empty formula', new Formula('='), 'must not be empty'],
    ['too long text', 'x'.repeat(256), 'must be 255 characters or less, got 256'],
  ])('rejects %s', (_kind, value, message) => {
    const conditionalFormat = new ConditionalFormatCell();
    expect(() => conditionalFormat.setRule('equal', value)).toThrow(invalidArg(message));
    expect(() => conditionalFormat.setRule('between', 1, value)).toThrow(
      invalidArg(value === null || value === undefined ? 'needs a minimum and a maximum' : message),
    );
  });

  test('rejects an unknown rule and a wrong number of values', () => {
    const conditionalFormat = new ConditionalFormatCell();
    expect(() => conditionalFormat.setRule('nope', 1)).toThrow(
      invalidArg('Invalid cell rule: nope'),
    );
    expect(() => conditionalFormat.setRule('between', 1)).toThrow(
      invalidArg("'between' needs a minimum and a maximum"),
    );
    expect(() => conditionalFormat.setRule('equal', 1, 2)).toThrow(
      invalidArg("'equal' has one value"),
    );
  });
});

describe('Other rules with a format', () => {
  test.each([
    ['contains', 'containsText', 'containsText', 'NOT(ISERROR(SEARCH("x""y",B2)))'],
    ['notContains', 'notContainsText', 'notContains', 'ISERROR(SEARCH("x""y",B2))'],
    ['beginsWith', 'beginsWith', 'beginsWith', 'LEFT(B2,3)="x""y"'],
    ['endsWith', 'endsWith', 'endsWith', 'RIGHT(B2,3)="x""y"'],
  ])('writes the text rule %s', (rule, type, operator, formula) => {
    expect(classicRule(new ConditionalFormatText().setRule(rule, 'x"y'))).toBe(
      `<cfRule type="${type}" priority="1" operator="${operator}" text="x&quot;y"><formula>${formula}</formula></cfRule>`,
    );
  });

  test.each([
    ['top', 1000, 'rank="1000"'],
    ['bottom', 1, 'bottom="1" rank="1"'],
    ['topPercent', 100, 'percent="1" rank="100"'],
    ['bottomPercent', 5, 'percent="1" bottom="1" rank="5"'],
  ])('writes the top rule %s', (rule, value, attributes) => {
    expect(classicRule(new ConditionalFormatTop().setRule(rule, value))).toBe(
      `<cfRule type="top10" priority="1" ${attributes}/>`,
    );
  });

  test.each([
    ['top', 0, 'from 1 to 1000, got 0'],
    ['bottom', 1001, 'from 1 to 1000, got 1001'],
    ['top', 2.5, 'from 1 to 1000, got 2.5'],
    ['top', Number.NaN, 'from 1 to 1000, got NaN'],
    ['topPercent', 101, 'from 1 to 100, got 101'],
    ['bottomPercent', -1, 'from 1 to 100, got -1'],
    ['nope', 1, 'Invalid top/bottom rule: nope'],
  ])('rejects the top rule %s with %d', (rule, value, message) => {
    expect(() => new ConditionalFormatTop().setRule(rule, value)).toThrow(invalidArg(message));
  });

  test.each([
    ['aboveAverage', ''],
    ['belowAverage', ' aboveAverage="0"'],
    ['equalOrAboveAverage', ' equalAverage="1"'],
    ['equalOrBelowAverage', ' aboveAverage="0" equalAverage="1"'],
    ['oneStandardDeviationAbove', ' stdDev="1"'],
    ['oneStandardDeviationBelow', ' aboveAverage="0" stdDev="1"'],
    ['twoStandardDeviationsAbove', ' stdDev="2"'],
    ['twoStandardDeviationsBelow', ' aboveAverage="0" stdDev="2"'],
    ['threeStandardDeviationsAbove', ' stdDev="3"'],
    ['threeStandardDeviationsBelow', ' aboveAverage="0" stdDev="3"'],
  ])('writes the average rule %s', (rule, attributes) => {
    const xml = `<cfRule type="aboveAverage" priority="1"${attributes}/>`;
    expect(classicRule(new ConditionalFormatAverage().setRule(rule))).toBe(xml);

    const workbook = new Workbook();
    workbook.addWorksheet().addConditionalFormatAverage(0, 0, 9, 0, rule, new Format().setBold());
    expect(readXlsxPart(workbook.saveToBuffer(), SHEET)).toContain(
      xml.replace(' priority', ' dxfId="0" priority'),
    );
  });

  test.each([
    'yesterday',
    'today',
    'tomorrow',
    'last7Days',
    'lastWeek',
    'thisWeek',
    'nextWeek',
    'lastMonth',
    'thisMonth',
    'nextMonth',
  ])('writes the date rule %s', (rule) => {
    expect(classicRule(new ConditionalFormatDate().setRule(rule))).toMatch(
      new RegExp(
        `^<cfRule type="timePeriod" priority="1" timePeriod="${rule}"><formula>.*B2.*TODAY\\(\\).*</formula></cfRule>$`,
      ),
    );
  });

  test.each([
    ['a string', '=MOD(ROW(),2)=0'],
    ['a Formula', new Formula('=MOD(ROW(),2)=0')],
  ])('writes a formula rule from %s', (_kind, formula) => {
    expect(classicRule(new ConditionalFormatFormula().setRule(formula))).toBe(
      '<cfRule type="expression" priority="1"><formula>MOD(ROW(),2)=0</formula></cfRule>',
    );
  });

  test('writes blank, error and duplicate rules and their inverse', () => {
    expect(classicRule(new ConditionalFormatBlank())).toBe(
      '<cfRule type="containsBlanks" priority="1"><formula>LEN(TRIM(B2))=0</formula></cfRule>',
    );
    expect(classicRule(new ConditionalFormatBlank().invert())).toBe(
      '<cfRule type="notContainsBlanks" priority="1"><formula>LEN(TRIM(B2))&gt;0</formula></cfRule>',
    );
    expect(classicRule(new ConditionalFormatError())).toBe(
      '<cfRule type="containsErrors" priority="1"><formula>ISERROR(B2)</formula></cfRule>',
    );
    expect(classicRule(new ConditionalFormatError().invert())).toBe(
      '<cfRule type="notContainsErrors" priority="1"><formula>NOT(ISERROR(B2))</formula></cfRule>',
    );
    expect(classicRule(new ConditionalFormatDuplicate())).toBe(
      '<cfRule type="duplicateValues" priority="1"/>',
    );
    expect(classicRule(new ConditionalFormatDuplicate().invert())).toBe(
      '<cfRule type="uniqueValues" priority="1"/>',
    );
  });

  test('has the defaults of rust_xlsxwriter', () => {
    expect(classicRule(new ConditionalFormatTop())).toContain('rank="10"');
    expect(classicRule(new ConditionalFormatAverage())).toBe(
      '<cfRule type="aboveAverage" priority="1"/>',
    );
    expect(classicRule(new ConditionalFormatDate())).toContain('timePeriod="yesterday"');
  });

  test('rejects unknown rules, too long text and empty formulas', () => {
    expect(() => new ConditionalFormatText().setRule('nope', 'x')).toThrow(
      invalidArg('Invalid text rule: nope'),
    );
    expect(() => new ConditionalFormatText().setRule('contains', 'x'.repeat(256))).toThrow(
      invalidArg('must be 255 characters or less, got 256'),
    );
    expect(() => new ConditionalFormatAverage().setRule('nope')).toThrow(
      invalidArg('Invalid average rule: nope'),
    );
    expect(() => new ConditionalFormatDate().setRule('nope')).toThrow(
      invalidArg('Invalid date rule: nope'),
    );
    for (const formula of ['', '=', ' ', '{=}']) {
      expect(() => new ConditionalFormatFormula().setRule(formula)).toThrow(
        invalidArg('must not be empty'),
      );
    }
  });
});

describe('Format and Stop If True', () => {
  test.each([
    ['cell', () => new ConditionalFormatCell().setRule('equal', 1).setFormat(red())],
    ['text', () => new ConditionalFormatText().setRule('contains', 'x').setFormat(red())],
    ['top', () => new ConditionalFormatTop().setFormat(red())],
    ['average', () => new ConditionalFormatAverage().setFormat(red())],
    ['date', () => new ConditionalFormatDate().setFormat(red())],
    ['formula', () => new ConditionalFormatFormula().setRule('=TRUE').setFormat(red())],
    ['blank', () => new ConditionalFormatBlank().setFormat(red())],
    ['error', () => new ConditionalFormatError().setFormat(red())],
    ['duplicate', () => new ConditionalFormatDuplicate().setFormat(red())],
  ])('writes the format of a %s rule', (_type, create) => {
    const workbook = new Workbook();
    workbook.addWorksheet().addConditionalFormat(0, 0, 9, 0, create());
    const buffer = workbook.saveToBuffer();

    expect(readXlsxPart(buffer, SHEET)).toMatch(/<cfRule type="\w+" dxfId="0" priority="1"/);
    expect(readXlsxPart(buffer, 'xl/styles.xml')).toContain(
      '<dxfs count="1"><dxf><font><color rgb="FFFF0000"/></font></dxf></dxfs>',
    );
  });

  test.each([
    ['cell', () => new ConditionalFormatCell().setRule('equal', 1).setStopIfTrue(true)],
    ['text', () => new ConditionalFormatText().setRule('contains', 'x').setStopIfTrue(true)],
    ['top', () => new ConditionalFormatTop().setStopIfTrue(true)],
    ['average', () => new ConditionalFormatAverage().setStopIfTrue(true)],
    ['date', () => new ConditionalFormatDate().setStopIfTrue(true)],
    ['formula', () => new ConditionalFormatFormula().setRule('=TRUE').setStopIfTrue(true)],
    ['blank', () => new ConditionalFormatBlank().setStopIfTrue(true)],
    ['error', () => new ConditionalFormatError().setStopIfTrue(true)],
    ['duplicate', () => new ConditionalFormatDuplicate().setStopIfTrue(true)],
  ])('writes Stop If True of a %s rule', (_type, create) => {
    expect(classicRule(create())).toContain(' priority="1" stopIfTrue="1"');
    expect(classicRule(create().setStopIfTrue(false))).not.toContain('stopIfTrue');
  });

  test('has no Stop If True for types that Excel does not offer it for', () => {
    for (const conditionalFormat of [
      new ConditionalFormat2ColorScale(),
      new ConditionalFormat3ColorScale(),
      new ConditionalFormatDataBar(),
      new ConditionalFormatIconSet(),
    ]) {
      expect('setStopIfTrue' in conditionalFormat).toBe(false);
      expect('setStopIfTrue' in conditionalFormat._native).toBe(false);
    }
  });

  test('writes number format, fill and border, but not the font size', () => {
    const workbook = new Workbook();
    const format = new Format()
      .setNumFormat('0.00')
      .setBackgroundColor('yellow')
      .setBorder('thin')
      .setFontSize(20);
    workbook
      .addWorksheet()
      .addConditionalFormat(0, 0, 9, 0, new ConditionalFormatBlank().setFormat(format));

    const styles = readXlsxPart(workbook.saveToBuffer(), 'xl/styles.xml');
    const dxf = /<dxf>.*<\/dxf>/.exec(styles)[0];
    expect(dxf).toContain('formatCode="0.00"');
    expect(dxf).toContain('<bgColor rgb="FFFFFF00"/>');
    expect(dxf).toContain('<left style="thin">');
    expect(dxf).not.toContain('<sz ');
  });
});

describe('Color scales', () => {
  test('has the defaults of Excel', () => {
    expect(classicRule(new ConditionalFormat2ColorScale())).toBe(
      '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min" val="0"/><cfvo type="max" val="0"/><color rgb="FFFFEF9C"/><color rgb="FF63BE7B"/></colorScale></cfRule>',
    );
    expect(classicRule(new ConditionalFormat3ColorScale())).toBe(
      '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min" val="0"/><cfvo type="percentile" val="50"/><cfvo type="max" val="0"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule>',
    );
  });

  test.each([
    ['number', -5.5, 'type="num" val="-5.5"'],
    ['number', new Date(Date.UTC(2024, 0, 1)), 'type="num" val="45292"'],
    ['number', new Formula('=$D$1'), 'type="num" val="$D$1"'],
    ['percent', 0, 'type="percent" val="0"'],
    ['percent', new Formula('=$D$1'), 'type="percent" val="$D$1"'],
    ['percentile', 100, 'type="percentile" val="100"'],
    ['percentile', new Formula('=50'), 'type="percentile" val="50"'],
    ['formula', '=$D$1+1', 'type="formula" val="$D$1+1"'],
    ['formula', new Formula('=$D$1+1'), 'type="formula" val="$D$1+1"'],
  ])('writes limits of type %s', (type, value, attributes) => {
    const limit = `<cfvo ${attributes}/>`;
    expect(classicRule(new ConditionalFormat2ColorScale().setMinimum(type, value))).toContain(
      `<colorScale>${limit}<cfvo type="max" val="0"/>`,
    );
    expect(classicRule(new ConditionalFormat2ColorScale().setMaximum(type, value))).toContain(
      `<cfvo type="min" val="0"/>${limit}<color `,
    );
    expect(
      classicRule(
        new ConditionalFormat3ColorScale()
          .setMinimum(type, value)
          .setMidpoint(type, value)
          .setMaximum(type, value),
      ),
    ).toContain(`<colorScale>${limit}${limit}${limit}<color `);
  });

  test('writes colors', () => {
    expect(
      classicRule(
        new ConditionalFormat2ColorScale().setMinimumColor('red').setMaximumColor('#00aa00'),
      ),
    ).toContain('<color rgb="FFFF0000"/><color rgb="FF00AA00"/>');
    expect(
      classicRule(
        new ConditionalFormat3ColorScale()
          .setMinimumColor('#010203')
          .setMidpointColor('white')
          .setMaximumColor('#040506'),
      ),
    ).toContain('<color rgb="FF010203"/><color rgb="FFFFFFFF"/><color rgb="FF040506"/>');
  });

  test.each([
    ['percent', 100.1, 'must be between 0 and 100, got 100.1'],
    ['percentile', -1, 'must be between 0 and 100, got -1'],
    ['percent', new Formula('=101'), 'must be between 0 and 100, got 101'],
    ['percent', new Date(0), "of type 'percent' needs a number or Formula"],
    ['number', '5', "of type 'number' needs a number, Date or Formula"],
    ['number', true, "of type 'number' needs a number, Date or Formula"],
    ['number', undefined, "of type 'number' needs a number, Date or Formula"],
    ['number', Number.NaN, 'must be a finite number'],
    ['formula', 5, "of type 'formula' needs a Formula or formula string"],
    ['formula', '=', 'must not be empty'],
    ['lowest', undefined, 'type: lowest. Valid values:'],
    ['highest', undefined, 'type: highest. Valid values:'],
    ['automatic', undefined, 'type: automatic. Valid values:'],
  ])('rejects a limit of type %s with %s', (type, value, message) => {
    for (const setLimit of [
      () => new ConditionalFormat2ColorScale().setMinimum(type, value),
      () => new ConditionalFormat2ColorScale().setMaximum(type, value),
      () => new ConditionalFormat3ColorScale().setMinimum(type, value),
      () => new ConditionalFormat3ColorScale().setMidpoint(type, value),
      () => new ConditionalFormat3ColorScale().setMaximum(type, value),
      () => new ConditionalFormatCustomIcon().setRule(type, value),
    ]) {
      expect(setLimit).toThrow(invalidArg(message));
    }
  });

  test('rejects theme and unknown colors', () => {
    expect(() => new ConditionalFormat2ColorScale().setMinimumColor('theme:1:1')).toThrow(
      invalidArg("Theme colors aren't supported here"),
    );
    expect(() => new ConditionalFormat2ColorScale().setMaximumColor('nope')).toThrow(
      invalidArg('Invalid maximum color: nope'),
    );
    expect(() => new ConditionalFormat3ColorScale().setMidpointColor('nope')).toThrow(
      invalidArg('Invalid midpoint color: nope'),
    );
  });
});

describe('ConditionalFormatDataBar', () => {
  test('writes a classic bar and its Excel 2010 extension', () => {
    const sheet = sheetXml(new ConditionalFormatDataBar());
    const id = '{DA7ABA51-AAAA-BBBB-0001-000000000001}';

    expect(classicXml(sheet)).toEqual([
      `<conditionalFormatting sqref="B2:B6"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting>`,
    ]);
    expect(x14Xml(sheet)).toEqual([
      `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" border="1" negativeBarBorderColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B6</xm:sqref></x14:conditionalFormatting>`,
    ]);
  });

  test.each([
    ['automatic', 'min', 'autoMin'],
    ['lowest', 'min', 'min'],
  ])('writes the minimum type %s', (type, classic, x14) => {
    const sheet = sheetXml(new ConditionalFormatDataBar().setMinimum('number', 1).setMinimum(type));
    expect(classicXml(sheet)[0]).toContain(`<dataBar><cfvo type="${classic}"/>`);
    expect(x14Xml(sheet)[0]).toContain(`<x14:cfvo type="${x14}"/><x14:cfvo type="autoMax"/>`);
  });

  test.each([
    ['automatic', 'max', 'autoMax'],
    ['highest', 'max', 'max'],
  ])('writes the maximum type %s', (type, classic, x14) => {
    const sheet = sheetXml(new ConditionalFormatDataBar().setMaximum('number', 1).setMaximum(type));
    expect(classicXml(sheet)[0]).toContain(`<cfvo type="${classic}"/><color `);
    expect(x14Xml(sheet)[0]).toContain(`<x14:cfvo type="autoMin"/><x14:cfvo type="${x14}"/>`);
  });

  test.each([
    ['number', 10, 'num', '10'],
    ['percent', 20, 'percent', '20'],
    ['percentile', 30, 'percentile', '30'],
    ['formula', '=$D$1', 'formula', '$D$1'],
  ])('writes limits of type %s', (type, value, xmlType, xmlValue) => {
    const sheet = sheetXml(
      new ConditionalFormatDataBar().setMinimum(type, value).setMaximum(type, value),
    );
    const classic = `<cfvo type="${xmlType}" val="${xmlValue}"/>`;
    const x14 = `<x14:cfvo type="${xmlType}"><xm:f>${xmlValue}</xm:f></x14:cfvo>`;
    expect(classicXml(sheet)[0]).toContain(classic + classic);
    expect(x14Xml(sheet)[0]).toContain(x14 + x14);
  });

  test('keeps border colors whatever the order of the calls', () => {
    const colors =
      '<x14:borderColor rgb="FF000001"/><x14:negativeFillColor rgb="FF000002"/><x14:negativeBorderColor rgb="FF000003"/><x14:axisColor rgb="FF000004"/>';
    const borderFirst = new ConditionalFormatDataBar()
      .setBorderColor('#000001')
      .setNegativeBorderColor('#000003')
      .setAxisColor('#000004')
      .setFillColor('#63C384')
      .setNegativeFillColor('#000002');
    const fillFirst = new ConditionalFormatDataBar()
      .setFillColor('#63C384')
      .setNegativeFillColor('#000002')
      .setBorderColor('#000001')
      .setNegativeBorderColor('#000003')
      .setAxisColor('#000004');

    expect(x14DataBar(borderFirst)).toContain(colors);
    expect(x14DataBar(fillFirst)).toContain(colors);
    expect(classicXml(sheetXml(borderFirst))[0]).toContain('<color rgb="FF63C384"/>');
  });

  test('gives a border the color of its fill by default', () => {
    expect(
      x14DataBar(
        new ConditionalFormatDataBar().setFillColor('#111111').setNegativeFillColor('#222222'),
      ),
    ).toContain(
      '<x14:borderColor rgb="FF111111"/><x14:negativeFillColor rgb="FF222222"/><x14:negativeBorderColor rgb="FF222222"/>',
    );
  });

  test.each([
    ['context', ''],
    ['leftToRight', ' direction="leftToRight"'],
    ['rightToLeft', ' direction="rightToLeft"'],
  ])('writes the direction %s', (direction, attribute) => {
    expect(x14DataBar(new ConditionalFormatDataBar().setDirection(direction))).toContain(
      ` border="1"${attribute} negativeBarBorderColorSameAsPositive="0">`,
    );
  });

  test.each([
    ['automatic', '', true],
    ['midpoint', ' axisPosition="middle"', true],
    ['none', ' axisPosition="none"', false],
  ])('writes the axis position %s', (position, attribute, hasAxis) => {
    const bar = x14DataBar(new ConditionalFormatDataBar().setAxisPosition(position));
    expect(bar).toContain(` negativeBarBorderColorSameAsPositive="0"${attribute}>`);
    expect(bar.includes('<x14:axisColor ')).toBe(hasAxis);
  });

  test('turns solid fill, border and values on and off', () => {
    expect(x14DataBar(new ConditionalFormatDataBar().setSolidFill(true))).toContain(
      ' gradient="0"',
    );
    const noBorder = x14DataBar(new ConditionalFormatDataBar().setBorderOff(true));
    expect(noBorder).not.toMatch(/border/i);
    expect(classicRule(new ConditionalFormatDataBar().setBarOnly(true))).toContain(
      '<dataBar showValue="0">',
    );

    const off = new ConditionalFormatDataBar()
      .setSolidFill(true)
      .setBorderOff(true)
      .setBarOnly(true)
      .setSolidFill(false)
      .setBorderOff(false)
      .setBarOnly(false);
    expect(sheetXml(off)).toBe(sheetXml(new ConditionalFormatDataBar()));
  });

  test('rejects invalid options', () => {
    const bar = new ConditionalFormatDataBar();
    expect(() => bar.setMinimum('highest')).toThrow(invalidArg('Invalid minimum type: highest'));
    expect(() => bar.setMaximum('lowest')).toThrow(invalidArg('Invalid maximum type: lowest'));
    expect(() => bar.setMinimum('lowest', 1)).toThrow(invalidArg("type 'lowest' has no value"));
    expect(() => bar.setMaximum('percent', 101)).toThrow(invalidArg('between 0 and 100, got 101'));
    expect(() => bar.setMaximum('number')).toThrow(invalidArg('needs a number, Date or Formula'));
    expect(() => bar.setDirection('nope')).toThrow(invalidArg('Invalid data bar direction: nope'));
    expect(() => bar.setAxisPosition('nope')).toThrow(
      invalidArg('Invalid data bar axis position: nope'),
    );
    for (const [setColor, name] of [
      [() => bar.setFillColor('theme:1:1'), 'fill color'],
      [() => bar.setBorderColor('theme:1:1'), 'border color'],
      [() => bar.setNegativeFillColor('theme:1:1'), 'negative fill color'],
      [() => bar.setNegativeBorderColor('theme:1:1'), 'negative border color'],
      [() => bar.setAxisColor('theme:1:1'), 'axis color'],
    ]) {
      expect(setColor).toThrow(invalidArg(`Invalid ${name}: theme:1:1`));
    }
  });
});

describe('ConditionalFormatIconSet', () => {
  test.each([
    ['threeArrows', ' iconSet="3Arrows"', [0, 33, 67]],
    ['threeTrafficLights', '', [0, 33, 67]],
    ['fourHistograms', ' iconSet="4Rating"', [0, 25, 50, 75]],
    ['fiveQuadrants', ' iconSet="5Quarters"', [0, 20, 40, 60, 80]],
  ])('writes the icons %s with their default rules', (iconType, attribute, limits) => {
    const sheet = sheetXml(new ConditionalFormatIconSet().setIconType(iconType));
    const rules = limits.map((limit) => `<cfvo type="percent" val="${limit}"/>`).join('');
    expect(classicXml(sheet)).toEqual([
      `<conditionalFormatting sqref="B2:B6"><cfRule type="iconSet" priority="1"><iconSet${attribute}>${rules}</iconSet></cfRule></conditionalFormatting>`,
    ]);
    expect(x14Xml(sheet)).toEqual([]);
  });

  test.each([
    ['threeStars', '3Stars', 3],
    ['threeTriangles', '3Triangles', 3],
    ['fiveBoxes', '5Boxes', 5],
  ])('writes the icons %s only for Excel 2010 and later', (iconType, xmlType, count) => {
    const sheet = sheetXml(new ConditionalFormatIconSet().setIconType(iconType));
    expect(classicXml(sheet)).toEqual([]);
    const [formatting] = x14Xml(sheet);
    expect(formatting).toContain(
      `<x14:iconSet iconSet="${xmlType}"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>`,
    );
    expect(formatting.match(/<x14:cfvo /g)).toHaveLength(count);
    expect(formatting).toContain('<xm:sqref>B2:B6</xm:sqref>');
  });

  test('uses the last icon type', () => {
    const sheet = sheetXml(
      new ConditionalFormatIconSet().setIconType('fiveBoxes').setIconType('threeFlags'),
    );
    expect(classicXml(sheet)[0]).toContain('<iconSet iconSet="3Flags">');
    expect(x14Xml(sheet)).toEqual([]);
  });

  test('writes reversed icons and icons without values', () => {
    expect(
      classicRule(
        new ConditionalFormatIconSet()
          .setIconType('threeFlags')
          .reverseIcons(true)
          .showIconsOnly(true),
      ),
    ).toContain('<iconSet iconSet="3Flags" showValue="0" reverse="1">');
    expect(
      classicRule(
        new ConditionalFormatIconSet()
          .setIconType('threeFlags')
          .reverseIcons(true)
          .showIconsOnly(true)
          .reverseIcons(false)
          .showIconsOnly(false),
      ),
    ).toContain('<iconSet iconSet="3Flags">');
  });

  test.each(['before', 'after'])('writes rules set %s the icon type', (order) => {
    const icons = [
      icon().setRule('percent', 0),
      icon().setRule('number', 50).setGreaterThan(true),
      icon().setRule('formula', '=$D$1').setNoIcon(false),
    ];
    const iconSet = new ConditionalFormatIconSet();
    const sheet = sheetXml(
      order === 'before'
        ? iconSet.setIcons(icons).setIconType('threeSigns')
        : iconSet.setIconType('threeSigns').setIcons(icons),
    );
    expect(classicXml(sheet)[0]).toContain(
      '<iconSet iconSet="3Signs"><cfvo type="percent" val="0"/><cfvo type="num" val="50" gte="0"/><cfvo type="formula" val="$D$1"/></iconSet>',
    );
    expect(x14Xml(sheet)).toEqual([]);
  });

  test.each([
    ['number', new Date(Date.UTC(2024, 0, 1)), 'type="num" val="45292"'],
    ['percent', 40, 'type="percent" val="40"'],
    ['percentile', 50, 'type="percentile" val="50"'],
    ['formula', new Formula('=$D$1'), 'type="formula" val="$D$1"'],
  ])('writes an icon rule of type %s', (type, value, attributes) => {
    const second = new ConditionalFormatCustomIcon().setRule(type, value);
    expect(
      classicRule(
        new ConditionalFormatIconSet()
          .setIconType('threeArrows')
          .setIcons([icon(), second, icon().setRule('percent', 90)]),
      ),
    ).toContain(
      `<cfvo type="percent" val="0"/><cfvo ${attributes}/><cfvo type="percent" val="90"/>`,
    );
  });

  test('writes other icons and no icon for Excel 2010 and later', () => {
    const sheet = sheetXml(
      new ConditionalFormatIconSet()
        .setIconType('threeTrafficLights')
        .setIcons([
          icon().setNoIcon(true),
          icon().setRule('number', 5).setGreaterThan(true),
          icon().setRule('percentile', 90).setIconType('fiveBoxes', 4),
        ]),
    );
    expect(classicXml(sheet)).toEqual([]);
    expect(x14Xml(sheet)).toEqual([
      '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="iconSet" priority="1" id="{DA7ABA51-AAAA-BBBB-0001-000000000001}"><x14:iconSet custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num" gte="0"><xm:f>5</xm:f></x14:cfvo><x14:cfvo type="percentile"><xm:f>90</xm:f></x14:cfvo><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3TrafficLights1" iconId="1"/><x14:cfIcon iconSet="5Boxes" iconId="4"/></x14:iconSet></x14:cfRule><xm:sqref>B2:B6</xm:sqref></x14:conditionalFormatting>',
    ]);
  });

  test('keeps a copy of the icons', () => {
    const second = icon().setRule('number', 10);
    const iconSet = new ConditionalFormatIconSet()
      .setIconType('threeArrows')
      .setIcons([icon(), second, icon().setRule('number', 20)]);
    second.setRule('number', 15).setNoIcon(true);

    expect(classicRule(iconSet)).toContain('<cfvo type="num" val="10"/>');
  });

  test('rejects icons that do not fit the icon type', () => {
    expect(adding(new ConditionalFormatIconSet())).toThrow(invalidArg('needs an icon type'));
    expect(adding(new ConditionalFormatIconSet().setIcons([icon(), icon(), icon()]))).toThrow(
      invalidArg('needs an icon type'),
    );
    for (const icons of [[], [icon(), icon(), icon()], [icon(), icon(), icon(), icon(), icon()]]) {
      expect(
        adding(new ConditionalFormatIconSet().setIconType('fourArrows').setIcons(icons)),
      ).toThrow(invalidArg(`has 4 icons, but setIcons() got ${icons.length}`));
    }
  });

  test('rejects a first icon that does not start at 0 percent', () => {
    for (const first of [
      icon().setRule('number', 0),
      icon().setRule('percent', 1),
      icon().setGreaterThan(true),
    ]) {
      expect(() => new ConditionalFormatIconSet().setIcons([first, icon(), icon()])).toThrow(
        invalidArg('its rule must stay at 0 percent'),
      );
    }
  });

  test.each([
    ['threeStars', 3, 'from 0 to 2, got 3'],
    ['fourArrows', 4, 'from 0 to 3, got 4'],
    ['fiveBoxes', 5, 'from 0 to 4, got 5'],
    ['fiveBoxes', -1, 'from 0 to 4, got -1'],
    ['fiveBoxes', 1.5, 'from 0 to 4, got 1.5'],
    ['nope', 0, 'Invalid icon set type: nope'],
  ])('rejects the icon %s at index %d', (iconType, index, message) => {
    expect(() => icon().setIconType(iconType, index)).toThrow(invalidArg(message));
  });

  test('rejects an unknown icon type', () => {
    expect(() => new ConditionalFormatIconSet().setIconType('nope')).toThrow(
      invalidArg('Invalid icon set type: nope'),
    );
  });
});

describe('setMultiRange', () => {
  const ranges = 'B3:D6 I3:K6';

  test.each([
    ['cell', () => new ConditionalFormatCell().setRule('equal', 1).setMultiRange(ranges)],
    ['text', () => new ConditionalFormatText().setRule('contains', 'x').setMultiRange(ranges)],
    ['top', () => new ConditionalFormatTop().setMultiRange(ranges)],
    ['average', () => new ConditionalFormatAverage().setMultiRange(ranges)],
    ['date', () => new ConditionalFormatDate().setMultiRange(ranges)],
    ['formula', () => new ConditionalFormatFormula().setRule('=TRUE').setMultiRange(ranges)],
    ['blank', () => new ConditionalFormatBlank().setMultiRange(ranges)],
    ['error', () => new ConditionalFormatError().setMultiRange(ranges)],
    ['duplicate', () => new ConditionalFormatDuplicate().setMultiRange(ranges)],
    ['2 color scale', () => new ConditionalFormat2ColorScale().setMultiRange(ranges)],
    ['3 color scale', () => new ConditionalFormat3ColorScale().setMultiRange(ranges)],
    ['data bar', () => new ConditionalFormatDataBar().setMultiRange(ranges)],
    [
      'icon set',
      () => new ConditionalFormatIconSet().setIconType('threeArrows').setMultiRange(ranges),
    ],
  ])('replaces the range of a %s', (_type, create) => {
    const [formatting, ...others] = classicXml(sheetXml(create()));
    expect(formatting).toContain(`<conditionalFormatting sqref="${ranges}"><cfRule `);
    expect(others).toEqual([]);
  });

  test('writes the ranges of the Excel 2010 extension', () => {
    const [formatting] = x14Xml(sheetXml(new ConditionalFormatDataBar().setMultiRange(ranges)));
    expect(formatting).toContain(`<xm:sqref>${ranges}</xm:sqref>`);
  });

  test('uses the first cell in formulas', () => {
    expect(
      classicXml(sheetXml(new ConditionalFormatBlank().setMultiRange('C4 A1:A3')))[0],
    ).toContain('<formula>LEN(TRIM(C4))=0</formula>');
  });

  test.each([
    ['$B$3:$D$6,$I$3:$K$6', 'B3:D6 I3:K6'],
    [' a1 ,  xfd1048576 ', 'A1 XFD1048576'],
    ['A1:A1', 'A1'],
  ])('accepts %s', (range, sqref) => {
    expect(sheetXml(new ConditionalFormatTop().setMultiRange(range))).toContain(
      `<conditionalFormatting sqref="${sqref}">`,
    );
  });

  test.each([
    ['', 'at least one range'],
    [' , ', 'at least one range'],
    ['A1:', 'Invalid cell reference'],
    ['A:A', 'Invalid cell reference: A.'],
    ['A0', 'Invalid cell reference: A0.'],
    ['XFE1', 'Invalid cell reference: XFE1.'],
    ['A1048577', 'Invalid cell reference: A1048577.'],
    ['Sheet1!A1', 'Invalid cell reference: Sheet1!A1.'],
    ['A1:B2:C3', 'Invalid cell reference: B2:C3.'],
    ['A1;B2', 'Invalid cell reference: A1;B2.'],
    ['A1 B5:A6', 'Invalid range: B5:A6.'],
    ['A6:B5', 'Invalid range: A6:B5.'],
  ])('rejects %j', (range, message) => {
    expect(() => new ConditionalFormatTop().setMultiRange(range)).toThrow(invalidArg(message));
  });
});

describe('addConditionalFormat', () => {
  test.each(worksheetModes)(
    'writes classic and extension rules on a %s worksheet',
    (_mode, add) => {
      const workbook = new Workbook();
      const worksheet = add(workbook);
      worksheet
        .writeRow(0, 0, [1, 2, 3])
        .addConditionalFormat(
          0,
          0,
          0,
          0,
          new ConditionalFormatTop().setFormat(new Format().setBold()),
        )
        .writeRow(1, 0, [4, 5, 6])
        .addConditionalFormat(0, 1, 1, 1, new ConditionalFormatDataBar())
        .addConditionalFormat(0, 2, 1, 2, new ConditionalFormatIconSet().setIconType('threeStars'));

      const sheet = readXlsxPart(workbook.saveToBuffer(), SHEET);
      expect(sheet).toMatch(/<\/sheetData><conditionalFormatting sqref="A1"><cfRule type="top10" /);
      expect(classicXml(sheet)).toHaveLength(2);
      expect(x14Xml(sheet)).toHaveLength(2);
      expect(sheet.match(/<row /g)).toHaveLength(2);
    },
  );

  test('numbers the rules of a worksheet in the order they are added', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .addConditionalFormat(0, 0, 9, 0, new ConditionalFormatBlank().setStopIfTrue(true))
      .addConditionalFormat(0, 1, 9, 1, new ConditionalFormatError())
      .addConditionalFormat(0, 0, 9, 0, new ConditionalFormatTop());

    const [first, second] = classicXml(readXlsxPart(workbook.saveToBuffer(), SHEET));
    expect(first).toMatch(/sqref="A1:A10".*containsBlanks" priority="1".*top10" priority="3"/);
    expect(second).toMatch(/sqref="B1:B10".*containsErrors" priority="2"/);
  });

  test('keeps a copy, so a conditional format can be reused and changed', () => {
    const workbook = new Workbook();
    const first = workbook.addWorksheet();
    const second = workbook.addWorksheet();
    const format = new Format().setFontColor('red');
    const conditionalFormat = new ConditionalFormatCell()
      .setRule('greaterThan', 1)
      .setFormat(format);

    first.addConditionalFormat(0, 0, 9, 0, conditionalFormat);
    // The worksheets number their formats separately, so add another one here first.
    second.addConditionalFormat(
      0,
      5,
      9,
      5,
      new ConditionalFormatBlank().setFormat(new Format().setBold()),
    );
    second.addConditionalFormat(0, 0, 9, 0, conditionalFormat);
    format.setFontColor('blue');
    first.addConditionalFormat(0, 1, 9, 1, conditionalFormat);
    conditionalFormat.setRule('lessThan', 2).setStopIfTrue(true).setMultiRange('D1 E1');
    first.addConditionalFormat(0, 2, 9, 2, conditionalFormat);

    const buffer = workbook.saveToBuffer();
    expect(classicXml(readXlsxPart(buffer, SHEET))).toEqual([
      greaterThanOne('A1:A10', 1),
      greaterThanOne('B1:B10', 2),
      '<conditionalFormatting sqref="D1 E1"><cfRule type="cellIs" dxfId="0" priority="3" stopIfTrue="1" operator="lessThan"><formula>2</formula></cfRule></conditionalFormatting>',
    ]);
    expect(classicXml(readXlsxPart(buffer, 'xl/worksheets/sheet2.xml'))[1]).toBe(
      greaterThanOne('A1:A10', 2),
    );
    expect(readXlsxPart(buffer, 'xl/styles.xml')).toContain(
      '<dxfs count="2"><dxf><font><color rgb="FFFF0000"/></font></dxf><dxf><font><b/></font></dxf></dxfs>',
    );
  });

  test('writes the same XML as the short forms', () => {
    const bold = new Format().setBold();
    const shortForms = [
      (sheet) => sheet.addConditionalFormatCell(0, 0, 9, 0, 'equal', 5, bold),
      (sheet) => sheet.addConditionalFormatText(0, 0, 9, 0, 'contains', 'x', bold),
      (sheet) => sheet.addConditionalFormatTop(0, 0, 9, 0, 'bottom', 3, bold),
      (sheet) => sheet.addConditionalFormatAverage(0, 0, 9, 0, 'belowAverage', bold),
      (sheet) => sheet.addConditionalFormatDate(0, 0, 9, 0, 'today', bold),
      (sheet) => sheet.addConditionalFormatFormula(0, 0, 9, 0, '=A1>1', bold),
      (sheet) => sheet.addConditionalFormatBlank(0, 0, 9, 0, true, bold),
      (sheet) => sheet.addConditionalFormatError(0, 0, 9, 0, false, bold),
      (sheet) => sheet.addConditionalFormatDuplicate(0, 0, 9, 0, true, bold),
      (sheet) => sheet.addConditionalFormat2ColorScale(0, 0, 9, 0, 'red', 'green'),
      (sheet) => sheet.addConditionalFormat3ColorScale(0, 0, 9, 0, 'red', 'white', 'green'),
      (sheet) => sheet.addConditionalFormatDataBar(0, 0, 9, 0, 'blue'),
      (sheet) => sheet.addConditionalFormatIconSet(0, 0, 9, 0, 'fiveBoxes'),
    ];
    const classes = [
      new ConditionalFormatCell().setRule('equal', 5).setFormat(bold),
      new ConditionalFormatText().setRule('contains', 'x').setFormat(bold),
      new ConditionalFormatTop().setRule('bottom', 3).setFormat(bold),
      new ConditionalFormatAverage().setRule('belowAverage').setFormat(bold),
      new ConditionalFormatDate().setRule('today').setFormat(bold),
      new ConditionalFormatFormula().setRule('=A1>1').setFormat(bold),
      new ConditionalFormatBlank().invert().setFormat(bold),
      new ConditionalFormatError().setFormat(bold),
      new ConditionalFormatDuplicate().invert().setFormat(bold),
      new ConditionalFormat2ColorScale().setMinimumColor('red').setMaximumColor('green'),
      new ConditionalFormat3ColorScale()
        .setMinimumColor('red')
        .setMidpointColor('white')
        .setMaximumColor('green'),
      new ConditionalFormatDataBar().setFillColor('blue'),
      new ConditionalFormatIconSet().setIconType('fiveBoxes'),
    ];

    expect(classes).toHaveLength(shortForms.length);
    for (const [index, conditionalFormat] of classes.entries()) {
      expect(writeSheet((sheet) => sheet.addConditionalFormat(0, 0, 9, 0, conditionalFormat))).toBe(
        writeSheet(shortForms[index]),
      );
    }
  });

  test('rejects a conditional format without the rule it needs', () => {
    expect(adding(new ConditionalFormatCell())).toThrow(invalidArg('rule must be set'));
    expect(adding(new ConditionalFormatText())).toThrow(invalidArg('must have a rule'));
    expect(adding(new ConditionalFormatFormula())).toThrow(invalidArg('Formula value must be set'));
  });

  test('rejects objects that are not conditional formats', () => {
    const worksheet = new Workbook().addWorksheet();
    for (const value of [new Format(), new ConditionalFormatCustomIcon(), {}]) {
      expect(() => worksheet.addConditionalFormat(0, 0, 9, 0, value)).toThrow(
        invalidArg('none of these types'),
      );
    }
  });

  test.each([
    ['reversed', [5, 0, 1, 0], 'First row or column in range is greater'],
    ['too large', [0, 0, 1_048_576, 0], "exceeds Excel's allowed limits"],
  ])('rejects a %s range', (_kind, range, message) => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.addConditionalFormat(...range, new ConditionalFormatBlank())).toThrow(
      expect.objectContaining({
        code: 'GenericFailure',
        message: expect.stringContaining(message),
      }),
    );
  });
});
