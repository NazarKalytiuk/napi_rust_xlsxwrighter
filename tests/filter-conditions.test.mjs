/**
 * Tests for FilterCondition, Worksheet.filterColumn() and
 * Worksheet.filterAutomaticOff()
 */

import { describe, expect, test } from 'vitest';
import { FilterCondition, RichText, Workbook } from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

/** The data under the header of the filtered column, from row 2 on. */
const TEXTS = ['East', 'east ', 'West'];
const DATA = [...TEXTS, 5, '5', 40, null, '  '];

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });
const failure = (message) =>
  expect.objectContaining({ code: 'GenericFailure', message: expect.stringContaining(message) });

const sheetXml = (workbook) => readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml');

/** The content of the `<filterColumn>` elements, by column id. */
function filterColumns(sheet) {
  const columns = sheet.matchAll(/<filterColumn colId="(\d+)">(.*?)<\/filterColumn>/g);
  return Object.fromEntries([...columns].map(([, id, filters]) => [id, filters]));
}

/** The numbers of the hidden rows, as Excel shows them. */
const hiddenRows = (sheet) =>
  [...sheet.matchAll(/<row r="(\d+)"[^>]* hidden="1"/g)].map(([, row]) => Number(row));

/** A workbook with `DATA` in an autofilter range, with the condition on it. */
function filtered(condition, prepare = (worksheet) => worksheet) {
  const workbook = new Workbook();
  prepare(workbook.addWorksheet())
    .writeColumn(0, 0, ['Region', ...DATA])
    .autofilter(0, 0, DATA.length, 0)
    .filterColumn(0, condition);
  return workbook;
}

/** The values of `DATA` in rows that aren't hidden. */
function shownValues(sheet) {
  const hidden = hiddenRows(sheet);
  return DATA.filter((_value, index) => !hidden.includes(index + 2));
}

const memoryModes = [
  ['constant', (workbook) => workbook.addWorksheetWithConstantMemory()],
  ['low', (workbook) => workbook.addWorksheetWithLowMemory()],
];

describe('List filters', () => {
  test.each([
    ['a text', (list) => list.addListFilter('East'), '<filter val="East"/>', ['East', 'east ']],
    ['a number', (list) => list.addListFilter(5), '<filter val="5"/>', [5, '5']],
    ['the text of a number', (list) => list.addListFilter('5'), '<filter val="5"/>', [5, '5']],
    [
      'several values',
      (list) => list.addListFilter('West').addListFilter(40),
      '<filter val="West"/><filter val="40"/>',
      ['West', 40],
    ],
    [
      'a text with wildcards, which are plain in a list',
      (list) => list.addListFilter('E*'),
      '<filter val="E*"/>',
      [],
    ],
  ])('show the cells with %s', (_case, add, filters, shown) => {
    const sheet = sheetXml(filtered(add(new FilterCondition())));
    expect(filterColumns(sheet)).toEqual({ 0: `<filters>${filters}</filters>` });
    expect(shownValues(sheet)).toEqual(shown);
    expect(sheet).toContain('<sheetPr filterMode="1"/>');
  });

  test('show blank cells', () => {
    const sheet = sheetXml(filtered(new FilterCondition().addListBlanksFilter()));
    expect(filterColumns(sheet)).toEqual({ 0: '<filters blank="1"/>' });
    expect(shownValues(sheet)).toEqual([null, '  ']);
  });

  test('show blank cells besides values', () => {
    const condition = new FilterCondition().addListFilter('West').addListBlanksFilter();
    const sheet = sheetXml(filtered(condition));
    expect(filterColumns(sheet)).toEqual({
      0: '<filters blank="1"><filter val="West"/></filters>',
    });
    expect(shownValues(sheet)).toEqual(['West', null, '  ']);
  });

  test('compare the whole text of a rich text cell', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeRichString(1, 0, new RichText().addSegment('Ea').addSegment('st'))
      .writeRichString(2, 0, new RichText().addSegment('We').addSegment('st'))
      .autofilter(0, 0, 2, 0)
      .filterColumn(0, new FilterCondition().addListFilter('East'));
    expect(hiddenRows(sheetXml(workbook))).toEqual([3]);
  });

  test.each(['', '   ', '\t'])('reject the blank text %j', (text) => {
    expect(() => new FilterCondition().addListFilter(text)).toThrow(
      invalidArg('use addListBlanksFilter() for blank cells'),
    );
  });
});

describe('Custom filters', () => {
  // Text is compared with a number as text: 'East' comes after '5', and '5' after '40'.
  test.each([
    ['equal', 'east', '<customFilter val="east"/>', ['East', 'east ']],
    ['equal', 5, '<customFilter val="5"/>', [5, '5']],
    ['greaterThan', 5, '<customFilter operator="greaterThan" val="5"/>', [...TEXTS, 40]],
    ['greaterThan', '5', '<customFilter operator="greaterThan" val="5"/>', [...TEXTS, 40]],
    [
      'greaterThanOrEqual',
      5,
      '<customFilter operator="greaterThanOrEqual" val="5"/>',
      [...TEXTS, 5, '5', 40],
    ],
    ['lessThan', 40, '<customFilter operator="lessThan" val="40"/>', [5, '  ']],
    ['lessThanOrEqual', 40, '<customFilter operator="lessThanOrEqual" val="40"/>', [5, 40, '  ']],
    ['beginsWith', 'we', '<customFilter val="we*"/>', ['West']],
    ['endsWith', 'ST', '<customFilter val="*ST"/>', ['East', 'east ', 'West']],
    ['contains', 'as', '<customFilter val="*as*"/>', ['East', 'east ']],
    ['contains', 5, '<customFilter val="*5*"/>', ['5']],
  ])('%s %j', (criteria, value, filter, shown) => {
    const sheet = sheetXml(filtered(new FilterCondition().addCustomFilter(criteria, value)));
    expect(filterColumns(sheet)).toEqual({ 0: `<customFilters>${filter}</customFilters>` });
    expect(shownValues(sheet)).toEqual(shown);
  });

  test.each([
    ['notEqual', 'East', '<customFilter operator="notEqual" val="East"/>'],
    ['notEqual', 5, '<customFilter operator="notEqual" val="5"/>'],
    ['notEqual', ' ', '<customFilter operator="notEqual" val=" "/>'],
    ['notBeginsWith', 'We', '<customFilter operator="notEqual" val="We*"/>'],
    ['notEndsWith', 'st', '<customFilter operator="notEqual" val="*st"/>'],
    ['notContains', 'as', '<customFilter operator="notEqual" val="*as*"/>'],
    ['equal', 'E?st', '<customFilter val="E?st"/>'],
    ['beginsWith', 'E*t', '<customFilter val="E*t*"/>'],
    ['endsWith', '~*', '<customFilter val="*~*"/>'],
    ['contains', ' st', '<customFilter val="* st*"/>'],
  ])('%s %j needs filterAutomaticOff()', (criteria, value, filter) => {
    const condition = new FilterCondition().addCustomFilter(criteria, value);
    expect(() => filtered(condition)).toThrow(
      invalidArg(`This filter can't hide rows automatically: for '${criteria}'`),
    );

    const sheet = sheetXml(filtered(condition, (worksheet) => worksheet.filterAutomaticOff()));
    expect(filterColumns(sheet)).toEqual({ 0: `<customFilters>${filter}</customFilters>` });
    expect(hiddenRows(sheet)).toEqual([]);
  });

  test('a comparison of the order takes wildcards and spaces as text', () => {
    const condition = new FilterCondition().addCustomFilter('greaterThan', ' e*');
    expect(shownValues(sheetXml(filtered(condition)))).toEqual(['East', 'east ', 'West']);
  });

  test('two filters must both match', () => {
    const condition = new FilterCondition()
      .addCustomFilter('beginsWith', 'e')
      .addCustomFilter('endsWith', 't');
    const sheet = sheetXml(filtered(condition));
    expect(filterColumns(sheet)).toEqual({
      0: '<customFilters and="1"><customFilter val="e*"/><customFilter val="*t"/></customFilters>',
    });
    expect(shownValues(sheet)).toEqual(['East', 'east ']);
  });

  test.each([
    ['after', (first, second) => second(first(new FilterCondition())).addCustomBooleanOr()],
    ['between', (first, second) => second(first(new FilterCondition()).addCustomBooleanOr())],
  ])('addCustomBooleanOr() %s two filters shows what matches one of them', (_case, combine) => {
    const condition = combine(
      (filter) => filter.addCustomFilter('beginsWith', 'we'),
      (filter) => filter.addCustomFilter('equal', 40),
    );
    const sheet = sheetXml(filtered(condition));
    expect(filterColumns(sheet)).toEqual({
      0: '<customFilters><customFilter val="we*"/><customFilter val="40"/></customFilters>',
    });
    expect(shownValues(sheet)).toEqual(['West', 40]);
  });

  test.each(['', '  '])('reject the blank text %j', (text) => {
    expect(() => new FilterCondition().addCustomFilter('equal', text)).toThrow(
      invalidArg("A custom filter needs a text that isn't blank"),
    );
  });

  test('reject unknown criteria', () => {
    expect(() => new FilterCondition().addCustomFilter('between', 1)).toThrow(
      invalidArg("Invalid filter criteria: between. Valid values: 'equal', 'notEqual'"),
    );
  });
});

describe('FilterCondition', () => {
  test.each([Number.NaN, Number.POSITIVE_INFINITY, true, null, undefined, {}, new Date(0)])(
    'rejects the value %o',
    (value) => {
      const code = expect.objectContaining({ code: 'InvalidArg' });
      expect(() => new FilterCondition().addListFilter(value)).toThrow(code);
      expect(() => new FilterCondition().addCustomFilter('equal', value)).toThrow(code);
    },
  );

  test('has list filters or custom filters, not both', () => {
    const message = invalidArg('either list filters or custom filters, not both');
    const list = new FilterCondition().addListFilter('East');
    expect(() => list.addCustomFilter('equal', 1)).toThrow(message);
    expect(() => new FilterCondition().addListBlanksFilter().addCustomFilter('equal', 1)).toThrow(
      message,
    );
    const custom = new FilterCondition().addCustomFilter('equal', 'West');
    expect(() => custom.addListFilter('East')).toThrow(message);
    expect(() => custom.addListBlanksFilter()).toThrow(message);
    // The rejected calls leave the conditions as they were.
    expect(shownValues(sheetXml(filtered(list)))).toEqual(['East', 'east ']);
    expect(shownValues(sheetXml(filtered(custom)))).toEqual(['West']);
  });

  test('has at most two custom filters', () => {
    const condition = new FilterCondition()
      .addCustomFilter('greaterThan', 1)
      .addCustomFilter('lessThan', 9);
    expect(() => condition.addCustomFilter('equal', 5)).toThrow(
      invalidArg('at most 2 custom filters'),
    );
  });

  test('needs two custom filters for addCustomBooleanOr()', () => {
    const message = invalidArg('addCustomBooleanOr() needs two custom filters');
    expect(() => filtered(new FilterCondition().addCustomBooleanOr())).toThrow(message);
    expect(() =>
      filtered(new FilterCondition().addCustomFilter('equal', 1).addCustomBooleanOr()),
    ).toThrow(message);
    expect(() => new FilterCondition().addListFilter('East').addCustomBooleanOr()).toThrow(
      invalidArg("List filters are always combined with 'or'"),
    );
  });

  test('needs a filter', () => {
    expect(() => filtered(new FilterCondition())).toThrow(
      invalidArg('A filter condition needs a value'),
    );
  });
});

describe('filterColumn', () => {
  test('hides a row that one of several columns hides', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeRows(0, 1, [
        ['Region', 'Sales'],
        ['East', 3000],
        ['West', 8000],
        ['East', 5000],
      ])
      .autofilter(0, 1, 3, 2)
      .filterColumn(1, new FilterCondition().addListFilter('East'))
      .filterColumn(2, new FilterCondition().addCustomFilter('greaterThan', 4000));
    const sheet = sheetXml(workbook);
    expect(filterColumns(sheet)).toEqual({
      0: '<filters><filter val="East"/></filters>',
      1: '<customFilters><customFilter operator="greaterThan" val="4000"/></customFilters>',
    });
    expect(hiddenRows(sheet)).toEqual([2, 3]);
  });

  test('keeps a copy of the condition and replaces an earlier one', () => {
    const condition = new FilterCondition().addListFilter('East');
    const workbook = filtered(new FilterCondition().addListFilter(5), (worksheet) => worksheet);
    const other = new Workbook();
    other
      .addWorksheet()
      .writeColumn(0, 0, ['Region', ...DATA])
      .autofilter(0, 0, DATA.length, 0)
      .filterColumn(0, new FilterCondition().addListFilter(5))
      .filterColumn(0, condition);
    condition.addListFilter('West');
    expect(shownValues(sheetXml(other))).toEqual(['East', 'east ']);
    expect(shownValues(sheetXml(workbook))).toEqual([5, '5']);
  });

  test('hides rows with other cells than strings and numbers, as documented', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeColumn(0, 0, ['Value', 7, true, new Date('2026-01-01')])
      .writeFormula(4, 0, '=3+4')
      .autofilter(0, 0, 4, 0)
      .filterColumn(0, new FilterCondition().addCustomFilter('greaterThan', 1));
    expect(hiddenRows(sheetXml(workbook))).toEqual([3, 4, 5]);
  });

  test('needs an autofilter range with the column', () => {
    const condition = new FilterCondition().addListFilter('East');
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.filterColumn(0, condition)).toThrow(
      failure("'autofilter()' range must be set"),
    );
    worksheet.autofilter(0, 1, 9, 2);
    expect(() => worksheet.filterColumn(0, condition)).toThrow(failure("Col '0' outside"));
    expect(() => worksheet.filterColumn(3, condition)).toThrow(failure("Col '3' outside"));
    expect(worksheet.filterColumn(2, condition)).toBe(worksheet);
  });

  test('another autofilter() call removes the conditions', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeColumn(0, 0, ['Region', ...DATA])
      .autofilter(0, 0, 3, 0)
      .filterColumn(0, new FilterCondition().addListFilter('East'))
      .autofilter(0, 0, DATA.length, 0);
    const sheet = sheetXml(workbook);
    expect(sheet).toContain('<autoFilter ref="A1:A9"/>');
    expect(hiddenRows(sheet)).toEqual([]);
  });
});

describe('Filters and saving', () => {
  const save = {
    save: (workbook) => workbook.saveToBuffer(),
    saveAsync: (workbook) => workbook.saveToBufferAsync(),
  };

  test('a workbook saved twice hides the same rows', () => {
    const workbook = filtered(new FilterCondition().addListFilter('West'));
    const first = sheetXml(workbook);
    expect(sheetXml(workbook)).toBe(first);
    expect(shownValues(first)).toEqual(['West']);
  });

  test.each(Object.entries(save))(
    'the filters cannot change after %s, which would leave rows hidden',
    async (_method, saveWorkbook) => {
      const workbook = new Workbook();
      const worksheet = workbook
        .addWorksheet()
        .writeColumn(0, 0, ['Region', ...DATA])
        .autofilter(0, 0, DATA.length, 0)
        .filterColumn(0, new FilterCondition().addListFilter('West'));
      await saveWorkbook(workbook);

      const message = failure("The filters can't be changed after saving");
      const east = new FilterCondition().addListFilter('East');
      expect(() => worksheet.filterColumn(0, east)).toThrow(message);
      expect(() => worksheet.autofilter(0, 0, 3, 0)).toThrow(message);
      expect(() => worksheet.filterAutomaticOff()).toThrow(message);
      expect(shownValues(sheetXml(workbook))).toEqual(['West']);
    },
  );

  test('the first filters can be set after a save', () => {
    const workbook = new Workbook();
    const worksheet = workbook
      .addWorksheet()
      .writeColumn(0, 0, ['Region', ...DATA])
      .autofilter(0, 0, 3, 0);
    expect(hiddenRows(sheetXml(workbook))).toEqual([]);
    worksheet
      .autofilter(0, 0, DATA.length, 0)
      .filterColumn(0, new FilterCondition().addListFilter('West'));
    expect(shownValues(sheetXml(workbook))).toEqual(['West']);
  });

  test('filters that hide no rows themselves can change after a save', () => {
    const workbook = new Workbook();
    const worksheet = workbook
      .addWorksheet()
      .filterAutomaticOff()
      .writeColumn(0, 0, ['Region', ...DATA])
      .autofilter(0, 0, DATA.length, 0)
      .filterColumn(0, new FilterCondition().addListFilter('West'));
    sheetXml(workbook);
    worksheet.filterColumn(0, new FilterCondition().addListFilter('East'));
    const sheet = sheetXml(workbook);
    expect(filterColumns(sheet)).toEqual({ 0: '<filters><filter val="East"/></filters>' });
    expect(hiddenRows(sheet)).toEqual([]);
  });

  test('setRowUnhidden() shows a row that got a matching value after a save', () => {
    const workbook = new Workbook();
    const worksheet = workbook
      .addWorksheet()
      .writeColumn(0, 0, ['Region', 'East', 'West', 'North'])
      .autofilter(0, 0, 3, 0)
      .filterColumn(0, new FilterCondition().addListFilter('West'));
    expect(hiddenRows(sheetXml(workbook))).toEqual([2, 4]);
    worksheet.write(1, 0, 'West');
    expect(hiddenRows(sheetXml(workbook))).toEqual([2, 4]);
    worksheet.setRowUnhidden(1);
    expect(hiddenRows(sheetXml(workbook))).toEqual([4]);
  });
});

describe('filterAutomaticOff', () => {
  test('hides only the rows that the caller hides', () => {
    const workbook = filtered(new FilterCondition().addListFilter('West'), (worksheet) =>
      worksheet.filterAutomaticOff().setRowHidden(1),
    );
    const sheet = sheetXml(workbook);
    expect(filterColumns(sheet)).toEqual({ 0: '<filters><filter val="West"/></filters>' });
    expect(hiddenRows(sheet)).toEqual([2]);
  });

  test('also works for conditions set before it', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .writeColumn(0, 0, ['Region', ...DATA])
      .autofilter(0, 0, DATA.length, 0)
      .filterColumn(0, new FilterCondition().addListFilter('West'))
      .filterAutomaticOff();
    expect(hiddenRows(sheetXml(workbook))).toEqual([]);
  });

  test.each(memoryModes)('is needed in %s memory mode', (_mode, addSheet) => {
    const workbook = new Workbook();
    const condition = new FilterCondition().addCustomFilter('notEqual', 'paid');
    const worksheet = addSheet(workbook).autofilter(0, 0, 3, 0);
    expect(() => worksheet.filterColumn(0, condition)).toThrow(
      failure('call filterAutomaticOff() first'),
    );

    worksheet.filterAutomaticOff().filterColumn(0, condition).write(0, 0, 'Status');
    ['open', 'paid', 'late'].forEach((status, index) => {
      worksheet.write(index + 1, 0, status);
      if (status === 'paid') worksheet.setRowHidden(index + 1);
    });
    const sheet = sheetXml(workbook);
    expect(filterColumns(sheet)).toEqual({
      0: '<customFilters><customFilter operator="notEqual" val="paid"/></customFilters>',
    });
    expect(hiddenRows(sheet)).toEqual([3]);
    expect(sheet.match(/<row /g)).toHaveLength(4);
  });
});
