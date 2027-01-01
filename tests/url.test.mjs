/**
 * Tests for Url in Worksheet.writeUrl(), Worksheet.writeUrlWithText() and
 * Image.setUrl()
 */

import path from 'node:path';
import { describe, expect, test } from 'vitest';
import { Format, Formula, Image, Url, Workbook } from '../wrapper.ts';
import { readCellStyle, readXlsxPart } from './test-helpers.mjs';

const SHEET = 'xl/worksheets/sheet1.xml';
const image = () => new Image(path.join(import.meta.dirname, 'test-image.png'));

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

/** Saves a workbook with one worksheet that `write` writes to. */
function save(write) {
  const workbook = new Workbook();
  write(workbook.addWorksheet('Sheet1'));
  return workbook.saveToBuffer();
}

const hyperlinks = (xlsx) => readXlsxPart(xlsx, SHEET).match(/<hyperlink [^>]*>/g);
const sharedStrings = (xlsx) =>
  [...readXlsxPart(xlsx, 'xl/sharedStrings.xml').matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map(
    ([, text]) => text,
  );

describe('writeUrl with a Url', () => {
  test.each([
    ['https://example.com/a', 'https://example.com/a'],
    ['mailto:sales@example.com', 'sales@example.com'],
    ['internal:Sheet1!B2', 'Sheet1!B2'],
  ])('writes %s like the string', (link, text) => {
    const xlsx = save((worksheet) => worksheet.writeUrl(0, 0, new Url(link)));
    const fromString = save((worksheet) => worksheet.writeUrl(0, 0, link));
    expect(sharedStrings(xlsx)).toEqual([text]);
    expect(readXlsxPart(xlsx, SHEET)).toBe(readXlsxPart(fromString, SHEET));
  });

  test('writes the text and the tip', () => {
    const url = new Url('https://example.com/a').setText('Report').setTip('Tom & "Jerry"\n_x0041_');
    const xlsx = save((worksheet) => worksheet.writeUrl(0, 0, url));
    expect(sharedStrings(xlsx)).toEqual(['Report']);
    expect(hyperlinks(xlsx)).toEqual([
      '<hyperlink ref="A1" r:id="rId1" tooltip="Tom &amp; &quot;Jerry&quot;&#xA;_x005f_x0041_"/>',
    ]);
    expect(readXlsxPart(xlsx, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain(
      'Target="https://example.com/a"',
    );
  });

  test('writes the tip of a link inside the workbook', () => {
    const url = new Url('internal:Sheet1!B2').setText('Total').setTip('Go to the total');
    const xlsx = save((worksheet) => worksheet.writeUrl(0, 0, url));
    expect(hyperlinks(xlsx)).toEqual([
      '<hyperlink ref="A1" location="Sheet1!B2" tooltip="Go to the total" display="Total"/>',
    ]);
  });

  test('uses the link style or the format', () => {
    const url = new Url('https://example.com').setTip('Website');
    const xlsx = save((worksheet) =>
      worksheet.writeUrl(0, 0, url).writeUrl(1, 0, url, new Format().setBold()),
    );
    expect(readCellStyle(xlsx, 'A1').font).toContain('<u/>');
    expect(readCellStyle(xlsx, 'A2').font).toContain('<b/>');
    expect(hyperlinks(xlsx)[1]).toContain('tooltip="Website"');
  });

  test('can be changed and written again', () => {
    const url = new Url('https://example.com').setText('One').setTip('First');
    const xlsx = save((worksheet) => {
      worksheet.writeUrl(0, 0, url);
      worksheet.writeUrl(1, 0, url.setText('Two').setTip('Second'));
    });
    expect(sharedStrings(xlsx)).toEqual(['One', 'Two']);
    expect(hyperlinks(xlsx).map((link) => /tooltip="(\w+)"/.exec(link)[1])).toEqual([
      'First',
      'Second',
    ]);
  });

  test('shows the link when the text is empty', () => {
    const url = new Url('https://example.com').setText('').setTip('');
    const xlsx = save((worksheet) => worksheet.writeUrl(0, 0, url));
    expect(sharedStrings(xlsx)).toEqual(['https://example.com']);
    expect(hyperlinks(xlsx)).toEqual(['<hyperlink ref="A1" r:id="rId1"/>']);
  });
});

describe('writeUrlWithText with a Url', () => {
  test('uses the tip of the Url, and the argument instead of its text', () => {
    const url = new Url('https://example.com').setText('Url text').setTip('Website');
    const xlsx = save((worksheet) => {
      worksheet.writeUrlWithText(0, 0, url, 'Argument');
      worksheet.writeUrl(1, 0, url);
    });
    expect(sharedStrings(xlsx)).toEqual(['Argument', 'Url text']);
    expect(hyperlinks(xlsx)[0]).toContain('tooltip="Website"');
  });
});

describe('Limits of a Url', () => {
  // Excel counts UTF-16 code units, two for an emoji.
  test.each([
    ['x'.repeat(255), 'x'.repeat(256)],
    ['😀'.repeat(127), '😀'.repeat(128)],
  ])('takes a tip of 255 characters', (longest, tooLong) => {
    const worksheet = new Workbook().addWorksheet();
    const url = new Url('https://example.com');
    expect(worksheet.writeUrl(0, 0, url.setTip(longest))).toBe(worksheet);
    const message = invalidArg('The tip of a URL must be 255 characters or less, got 256');
    expect(() => worksheet.writeUrl(0, 0, url.setTip(tooLong))).toThrow(message);
    expect(() => worksheet.writeUrlWithText(0, 0, url, 'text')).toThrow(message);
    expect(() => image().setUrl(url)).toThrow(message);
  });

  test('takes a text as long as a cell text', () => {
    const worksheet = new Workbook().addWorksheet();
    const url = new Url('https://example.com');
    expect(worksheet.writeUrl(0, 0, url.setText('x'.repeat(32_767)))).toBe(worksheet);
    expect(() => worksheet.writeUrl(0, 0, url.setText('x'.repeat(32_768)))).toThrow(
      "String exceeds Excel's limit of 32,767 characters",
    );
  });

  test('rejects a link that Excel does not have', () => {
    const worksheet = new Workbook().addWorksheet();
    expect(() => worksheet.writeUrl(0, 0, new Url('example.com'))).toThrow('Failed to write URL');
    expect(() =>
      worksheet.writeUrl(0, 0, new Url(`https://example.com/${'x'.repeat(2080)}`)),
    ).toThrow('Failed to write URL');
  });

  test.each([new Formula('=A1'), new URL('https://example.com'), 5, {}])(
    'writeUrl and setUrl reject the value %o',
    (value) => {
      const code = expect.objectContaining({ code: 'InvalidArg' });
      const worksheet = new Workbook().addWorksheet();
      expect(() => worksheet.writeUrl(0, 0, value)).toThrow(code);
      expect(() => worksheet.writeUrlWithText(0, 0, value, 'text')).toThrow(code);
      expect(() => image().setUrl(value)).toThrow(code);
    },
  );

  test('write and writeRow take no Url', () => {
    const worksheet = new Workbook().addWorksheet();
    const url = new Url('https://example.com');
    const message = invalidArg('Unsupported cell value type: object');
    expect(() => worksheet.write(0, 0, url)).toThrow(message);
    expect(() => worksheet.writeRow(0, 0, [url])).toThrow(message);
  });
});

describe('Image.setUrl with a Url', () => {
  test('writes the link and the tip of an image over the cells', () => {
    const url = new Url('https://example.com/#top').setTip('Tom & Jerry');
    const xlsx = save((worksheet) => worksheet.insertImage(0, 0, image().setUrl(url)));
    expect(readXlsxPart(xlsx, 'xl/drawings/drawing1.xml')).toMatch(
      /<a:hlinkClick [^>]*r:id="rId1" tooltip="Tom &amp; Jerry"\/>/,
    );
    expect(readXlsxPart(xlsx, 'xl/drawings/_rels/drawing1.xml.rels')).toContain(
      'Target="https://example.com/#top" TargetMode="External"',
    );
  });

  test('writes the link and the tip of an embedded image', () => {
    const url = new Url('https://example.com/a').setTip('Website');
    const xlsx = save((worksheet) => worksheet.embedImage(0, 0, image().setUrl(url)));
    expect(hyperlinks(xlsx)).toEqual([
      '<hyperlink ref="A1" r:id="rId1" display="https://example.com/a" tooltip="Website"/>',
    ]);
  });

  test.each(['https://example.com/#top', 'file:///C:\\Book.xlsx#Sheet1!A1'])(
    'an embedded image rejects the link %s, whose # part would be written twice',
    (link) => {
      const worksheet = new Workbook().addWorksheet();
      const linked = image().setUrl(new Url(link).setTip('Tip'));
      expect(() => worksheet.embedImage(0, 0, linked)).toThrow(invalidArg("can't have a '#' part"));
      linked.setUrl(new Url('internal:Sheet1!A1'));
      expect(worksheet.embedImage(0, 0, linked)).toBe(worksheet);
    },
  );

  test('rejects a text and keeps the earlier link', () => {
    const linked = image().setUrl(new Url('https://example.com/kept'));
    expect(() => linked.setUrl(new Url('https://example.com/new').setText('Text'))).toThrow(
      invalidArg('The link of an image has no text'),
    );
    const xlsx = save((worksheet) => worksheet.insertImage(0, 0, linked));
    expect(readXlsxPart(xlsx, 'xl/drawings/_rels/drawing1.xml.rels')).toContain(
      'Target="https://example.com/kept"',
    );
  });
});
