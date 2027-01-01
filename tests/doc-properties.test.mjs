/**
 * Tests for the creation date and the custom document properties
 */

import { describe, expect, test } from 'vitest';
import { DocProperties, Workbook } from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

function saved(properties) {
  const workbook = new Workbook();
  workbook.addWorksheet();
  workbook.setProperties(properties);
  return workbook.saveToBuffer();
}

const custom = (properties) => readXlsxPart(saved(properties), 'docProps/custom.xml');

const created = (datetime) =>
  readXlsxPart(saved(new DocProperties().setCreationDatetime(datetime)), 'docProps/core.xml');

describe('DocProperties.setCreationDatetime', () => {
  test.each([
    [new Date('2026-02-03T04:05:06Z'), '2026-02-03T04:05:06Z'],
    [new Date('2026-02-03T04:05:06.789Z'), '2026-02-03T04:05:06Z'],
    ['2026-02-03T04:05:06', '2026-02-03T04:05:06Z'],
    ['2026-02-03', '2026-02-03T00:00:00Z'],
    [0, '1970-01-01T00:00:00Z'],
    [new Date('1970-01-01T00:00:00Z'), '1970-01-01T00:00:00Z'],
    [1_770_091_506, '2026-02-03T04:05:06Z'],
    [{ year: 2026, month: 2, day: 3, hour: 4, min: 5, sec: 6 }, '2026-02-03T04:05:06Z'],
    [{ year: 9999, month: 12, day: 31 }, '9999-12-31T00:00:00Z'],
  ])('writes %o', (datetime, text) => {
    const core = created(datetime);
    expect(core).toContain(`<dcterms:created xsi:type="dcterms:W3CDTF">${text}</dcterms:created>`);
    expect(core).toContain(
      `<dcterms:modified xsi:type="dcterms:W3CDTF">${text}</dcterms:modified>`,
    );
  });

  test('makes the files of the same content the same', () => {
    const files = [1, 2].map(() =>
      saved(new DocProperties().setCreationDatetime('2026-01-01').setCustomProperty('Build', 7)),
    );
    expect(files[0]).toEqual(files[1]);
  });

  test.each([
    [new Date(Number.NaN)],
    ['yesterday'],
    [''],
    [Number.NaN],
    [1e20],
    [{ year: 2026, month: 13, day: 1 }],
    [{}],
  ])('rejects %o', (datetime) => {
    expect(() => new DocProperties().setCreationDatetime(datetime)).toThrow(
      expect.objectContaining({ code: 'InvalidArg' }),
    );
  });
});

describe('DocProperties.setCustomProperty', () => {
  test.each([
    ['text', 'vt:lpwstr', 'text'],
    ['a < b & "c"', 'vt:lpwstr', 'a &lt; b &amp; "c"'],
    ['', 'vt:lpwstr', ''],
    [42, 'vt:i4', '42'],
    [-2_147_483_648, 'vt:i4', '-2147483648'],
    [2_147_483_648, 'vt:r8', '2147483648'],
    [1.25, 'vt:r8', '1.25'],
    [true, 'vt:bool', 'true'],
    [false, 'vt:bool', 'false'],
    [new Date('2026-02-03T04:05:06Z'), 'vt:filetime', '2026-02-03T04:05:06Z'],
  ])('writes %o as %s', (value, type, text) => {
    expect(custom(new DocProperties().setCustomProperty('Name', value))).toContain(
      `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Name"><${type}>${text}</${type}></property>`,
    );
  });

  test('registers the part and keeps the order of the properties', () => {
    const xlsx = saved(
      new DocProperties()
        .setCustomProperty('Checked by', 'QA')
        .setCustomProperty('Build', 7)
        .setCustomProperty('Draft', false),
    );
    expect(
      [...readXlsxPart(xlsx, 'docProps/custom.xml').matchAll(/pid="(\d)" name="([^"]*)"/g)].map(
        ([, pid, name]) => [pid, name],
      ),
    ).toEqual([
      ['2', 'Checked by'],
      ['3', 'Build'],
      ['4', 'Draft'],
    ]);
    expect(readXlsxPart(xlsx, '[Content_Types].xml')).toContain(
      '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>',
    );
    expect(readXlsxPart(xlsx, '_rels/.rels')).toContain('Target="docProps/custom.xml"');
  });

  test('a name in another case replaces the property, which Excel keeps apart by name', () => {
    const xml = custom(
      new DocProperties()
        .setCustomProperty('Status', 'Draft')
        .setCustomProperty('Build', 7)
        .setCustomProperty('STATUS', true),
    );
    expect(xml.match(/<property /g)).toHaveLength(2);
    expect(xml).toContain('<vt:bool>true</vt:bool>');
    expect(xml).not.toContain('Draft');
  });

  test('takes 255 characters', () => {
    const text = 'x'.repeat(255);
    expect(custom(new DocProperties().setCustomProperty(text, text))).toContain(
      `name="${text}"><vt:lpwstr>${text}<`,
    );
  });

  test('the workbook keeps a copy', () => {
    const properties = new DocProperties().setCustomProperty('Build', 1);
    const workbook = new Workbook();
    workbook.addWorksheet();
    workbook.setProperties(properties);
    properties.setCustomProperty('Build', 2);
    expect(readXlsxPart(workbook.saveToBuffer(), 'docProps/custom.xml')).toContain(
      '<vt:i4>1</vt:i4>',
    );
  });

  test.each([
    ['', 1, 'must not be empty'],
    ['x'.repeat(256), 1, 'must be 255 characters or less, got 256'],
    // 128 emoji are 256 UTF-16 units, which Excel counts.
    ['\u{1F600}'.repeat(128), 1, 'must be 255 characters or less, got 256'],
    ['Name', 'x'.repeat(256), 'must be 255 characters or less, got 256'],
    ['Name', Number.NaN, 'finite'],
    ['Name', Infinity, 'finite'],
    ['Name', new Date(Number.NaN), ''],
    ['Name', new Date('1850-01-01T00:00:00Z'), ''],
    ['Name', {}, 'Unsupported value'],
    ['Name', null, 'Unsupported value'],
    ['Name', undefined, 'Unsupported value'],
  ])('rejects the property %j with %o', (name, value, message) => {
    expect(() => new DocProperties().setCustomProperty(name, value)).toThrow(invalidArg(message));
  });
});
