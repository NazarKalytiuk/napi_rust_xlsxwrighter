import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterAll, describe, expect, test } from 'vitest';

import {
  API_KEY,
  ERROR_BOUNDARY,
  collectCallSites,
  declaredApis,
  literalArgument,
  readApiShapes,
  type SourceFile,
} from './test-refs.mts';

const wrapper = (text: string): SourceFile[] => [{ name: 'wrapper.ts', text }];

const WRAPPER = wrapper(`
export class Workbook {
  private constructor() {}
  static create(): Workbook { return new Workbook(); }
  addWorksheet(): Worksheet { return new Worksheet(); }
  save(): void {}
}
export class Worksheet {
  setZoom(): this { return this; }
  setName(): this { return this; }
}
export class Note {
  constructor() {}
  setWidth(): this { return this; }
}
export function columnName(column: number): string { return String(column); }
function internal(): void {}
`);

const root = fs.mkdtempSync(path.join(os.tmpdir(), 'coverage-refs-'));
afterAll(() => fs.rmSync(root, { recursive: true, force: true }));

function sitesFor(source: string): Map<string, number[]> {
  fs.mkdirSync(path.join(root, 'tests'), { recursive: true });
  fs.writeFileSync(path.join(root, 'tests', 'sample.test.mjs'), source);
  const sites = collectCallSites(root, ['tests/sample.test.mjs'], readApiShapes(WRAPPER));
  return new Map([...sites].map(([key, list]) => [key, list.map((site) => site.line)]));
}

describe('collectCallSites', () => {
  test('types receivers through constructors, factories and `this` chains', () => {
    const sites = sitesFor(
      [
        "import { Workbook, Note } from '../wrapper.ts';",
        'const workbook = Workbook.create();',
        'const sheet = workbook.addWorksheet()',
        '  .setZoom()',
        '  .setName();',
        'new Note().setWidth();',
      ].join('\n'),
    );
    expect(sites.get('Workbook.static.create')).toEqual([2]);
    expect(sites.get('Workbook.prototype.addWorksheet')).toEqual([3]);
    // Chained calls start where their receiver expression starts.
    expect(sites.get('Worksheet.prototype.setZoom')).toEqual([3]);
    expect(sites.get('Worksheet.prototype.setName')).toEqual([3]);
    expect(sites.get('Note.prototype.setWidth')).toEqual([6]);
  });

  test('does not guess the receiver of same-named methods', () => {
    const sites = sitesFor(
      [
        "import { Note } from '../wrapper.ts';",
        'function f(note) { note.setWidth(); }',
        'unknown.setWidth();',
      ].join('\n'),
    );
    expect(sites.get('Note.prototype.setWidth')).toBeUndefined();
  });

  test('follows hoisted helpers, destructuring, reassignment and Object.create', () => {
    const sites = sitesFor(
      [
        "import { Workbook } from '../wrapper.ts';",
        'const { workbook: wb, worksheet } = makeBook();',
        'wb.save();',
        'worksheet.setZoom();',
        'let later;',
        'later = Workbook.create();',
        'later.save();',
        'Object.create(Workbook.prototype).save();',
        'function makeBook() {',
        '  const workbook = Workbook.create();',
        '  return { workbook, worksheet: workbook.addWorksheet() };',
        '}',
      ].join('\n'),
    );
    expect(sites.get('Workbook.prototype.save')).toEqual([3, 7, 8]);
    expect(sites.get('Worksheet.prototype.setZoom')).toEqual([4]);
  });

  test('records constructors and the literal arguments of calls', () => {
    const sites = sitesFor(
      [
        "import { Note, Workbook } from '../wrapper.ts';",
        "const label = 'kept';",
        "new Note('memo').setWidth(10, 'wide', label);",
        'Workbook.create().addWorksheet().setZoom(-5);',
        'new Note().setWidth(width);',
      ].join('\n'),
    );
    expect(sites.get('Note::constructor')).toEqual([3, 5]);
    expect(sites.get("Note::constructor('memo')")).toEqual([3]);
    expect(sites.get('Note.prototype.setWidth')).toEqual([3, 5]);
    expect(sites.get('Note.prototype.setWidth(10)')).toEqual([3]);
    expect(sites.get("Note.prototype.setWidth('wide')")).toEqual([3]);
    expect(sites.get("Note.prototype.setWidth('kept')")).toEqual([3]);
    expect(sites.get('Worksheet.prototype.setZoom(-5)')).toEqual([4]);
  });

  test('records calls of imported functions, but not of local ones with the same name', () => {
    const sites = sitesFor(
      [
        "import { columnName, internal as renamed } from '../wrapper.ts';",
        "test.each([[0, 'A']])('%i', (column, name) => {",
        '  expect(columnName(column)).toBe(name);',
        '});',
        'renamed();',
        'const shadowed = (columnName) => columnName(1);',
      ].join('\n'),
    );
    expect(sites.get('columnName::function')).toEqual([3]);
    expect(sites.get('columnName::function(0)')).toEqual([3]);
    expect(sites.get('internal::function')).toEqual([5]);
  });

  test('binds .each callback parameters to the literals of their table column', () => {
    const sites = sitesFor(
      [
        "import { Note } from '../wrapper.ts';",
        "const WIDTHS = ['narrow', 'wide'];",
        'test.each(WIDTHS)("%s", (width) => new Note().setWidth(width));',
        "it.each([[1, 'one'], [2, 'two']])('%i', (count, name) => {",
        '  new Note().setWidth(name);',
        '});',
        "describe.each([['x', { not: 'literal' }]])('%s', (_label, options) => {",
        '  new Note().setWidth(options);',
        '});',
      ].join('\n'),
    );
    expect(sites.get("Note.prototype.setWidth('narrow')")).toEqual([3]);
    expect(sites.get("Note.prototype.setWidth('wide')")).toEqual([3]);
    expect(sites.get("Note.prototype.setWidth('one')")).toEqual([5]);
    expect(sites.get("Note.prototype.setWidth('two')")).toEqual([5]);
    expect(sites.get('Note.prototype.setWidth(1)')).toBeUndefined();
    expect(sites.get('Note.prototype.setWidth')).toEqual([3, 5, 8]);
    expect([...sites.keys()].filter((key) => key.includes("('x')"))).toEqual([]);
  });

  test('records throwing assertions but not negated ones', () => {
    const sites = sitesFor(
      [
        'expect(() => f()).toThrow();',
        'expect(() => g()).not.toThrow();',
        'expect(h).toThrow(/x/);',
      ].join('\n'),
    );
    expect(sites.get(ERROR_BOUNDARY)).toEqual([1, 3]);
  });
});

test('declaredApis lists public members and skips private constructors', () => {
  expect([...declaredApis(WRAPPER)].toSorted()).toEqual([
    'Note.prototype.setWidth',
    'Note::constructor',
    'Workbook.prototype.addWorksheet',
    'Workbook.prototype.save',
    'Workbook.static.create',
    'Worksheet.prototype.setName',
    'Worksheet.prototype.setZoom',
    'columnName::function',
  ]);
  expect([
    ...declaredApis(wrapper('export declare function cellRange(row: number): string')),
  ]).toEqual(['cellRange::function']);
});

test('a class has the members of the abstract class it extends', () => {
  const source = `
    abstract class Base<Native> {
      protected constructor(native: Native) {}
      setRange(range: string): this { return this; }
    }
    export class Rule extends Base<object> {
      constructor() { super({}); }
      setValue(value: number): this { return this; }
    }
  `;
  expect([...declaredApis(wrapper(source))].toSorted()).toEqual([
    'Rule.prototype.setRange',
    'Rule.prototype.setValue',
    'Rule::constructor',
  ]);
  expect(readApiShapes(wrapper(source)).get('Rule')?.methods).toEqual(
    new Map([
      ['setRange', 'Rule'],
      ['setValue', 'Rule'],
    ]),
  );
});

test('only what the entry exports from its modules is an API', () => {
  const sources: SourceFile[] = [
    {
      name: 'wrapper.ts',
      text: `
        export { Rule, type Limit } from './wrapper/rule.ts';
        export { convert } from './wrapper/convert.ts';
      `,
    },
    {
      name: 'wrapper/rule.ts',
      text: `
        import { Base } from './base.ts';
        export type Limit = number;
        export class Rule extends Base {
          setValue(value: Limit): this { return this; }
        }
        export class Helper { run(): void {} }
      `,
    },
    {
      name: 'wrapper/base.ts',
      text: 'export abstract class Base { setRange(range: string): this { return this; } }',
    },
    {
      name: 'wrapper/convert.ts',
      text: 'export function convert(): void {} export function internal(): void {}',
    },
  ];
  expect([...declaredApis(sources)].toSorted()).toEqual([
    'Rule.prototype.setRange',
    'Rule.prototype.setValue',
    'convert::function',
  ]);
  expect([...readApiShapes(sources).keys()]).toEqual(['Rule']);
});

test('API keys name an API, optionally with one literal argument', () => {
  const keys = [
    'Format.prototype.setBold',
    'Image.static.fromBuffer',
    'Chart::constructor',
    'cellRange::function',
    "Chart::constructor('radar')",
    'Table.prototype.setStyle(30)',
    "Note.prototype.setAuthor('O\\'Brien')",
  ];
  expect(keys.filter((key) => !API_KEY.test(key))).toEqual([]);
  const notKeys = ['Button class', 'Format.setBold', "Table.prototype.setStyle('a', 'b')"];
  expect(notKeys.filter((key) => API_KEY.test(key))).toEqual([]);
  expect(API_KEY.exec("Chart::constructor('radar')")?.[1]).toBe('Chart::constructor');
});

test('literalArgument renders numbers bare and quotes strings', () => {
  expect(literalArgument(30)).toBe('(30)');
  expect(literalArgument('left')).toBe("('left')");
  expect(literalArgument("O'Brien")).toBe("('O\\'Brien')");
});
