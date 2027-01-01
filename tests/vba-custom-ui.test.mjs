/**
 * Tests for signed VBA projects, VBA names and custom UI files
 */

import fs from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, test } from 'vitest';
import { Workbook } from '../wrapper.ts';
import {
  cleanupTestOutput,
  createTestOutputDir,
  readXlsxEntry,
  readXlsxPart,
} from './test-helpers.mjs';

const project = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3]);
// A header of 36 bytes, which starts with the size and the position (from 8 bytes
// before the header) of the signature, and a signature of 4 bytes.
const signature = Buffer.concat([Buffer.alloc(36), Buffer.from([0x30, 0x02, 0x05, 0x00])]);
signature.writeUInt32LE(4, 0);
signature.writeUInt32LE(44, 4);

const ui = (year) =>
  `<customUI xmlns="http://schemas.microsoft.com/office/${year}/customui"><ribbon/></customUI>`;

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

const newWorkbook = () => {
  const workbook = new Workbook();
  workbook.addWorksheet();
  return workbook;
};

describe('VBA signatures, VBA names and custom UI', () => {
  let dir;
  const file = (name, contents) => {
    const filename = path.join(dir, name);
    fs.writeFileSync(filename, contents);
    return filename;
  };

  beforeAll(() => {
    dir = createTestOutputDir();
  });
  afterAll(() => cleanupTestOutput(dir));

  describe('Workbook.addVbaProjectWithSignature', () => {
    test('writes both files with their relationships and content types', () => {
      const workbook = newWorkbook();
      workbook.addVbaProjectWithSignature(
        file('vbaProject.bin', project),
        file('vbaProjectSignature.bin', signature),
      );
      workbook.saveToBuffer();
      const xlsx = workbook.saveToBuffer();
      expect(readXlsxEntry(xlsx, 'xl/vbaProject.bin')).toEqual(project);
      expect(readXlsxEntry(xlsx, 'xl/vbaProjectSignature.bin')).toEqual(signature);
      expect(readXlsxPart(xlsx, 'xl/_rels/vbaProject.bin.rels')).toContain(
        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature" Target="vbaProjectSignature.bin"',
      );
      expect(readXlsxPart(xlsx, 'xl/_rels/workbook.xml.rels')).toContain(
        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"',
      );
      const types = readXlsxPart(xlsx, '[Content_Types].xml');
      expect(types).toContain(
        '<Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>',
      );
      expect(types).toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml');
      expect(readXlsxPart(xlsx, 'xl/workbook.xml')).toContain('codeName="ThisWorkbook"');
    });

    test('rejects files that are missing, empty or something else, and adds nothing', () => {
      const workbook = newWorkbook();
      const projectFile = file('vbaProject.bin', project);
      const signatureFile = file('vbaProjectSignature.bin', signature);
      const missing = path.join(dir, 'missing.bin');
      const tooShort = Buffer.from(signature.subarray(0, 39));
      const wrongPosition = Buffer.from(signature);
      wrongPosition.writeUInt32LE(0xffffffff, 4);
      const beforeStart = Buffer.from(signature);
      beforeStart.writeUInt32LE(7, 4);

      expect(() => workbook.addVbaProjectWithSignature(missing, signatureFile)).toThrow(
        `Failed to read the VBA project '${missing}'`,
      );
      expect(() => workbook.addVbaProjectWithSignature(projectFile, missing)).toThrow(
        `Failed to read the VBA signature '${missing}'`,
      );
      expect(() => workbook.addVbaProjectWithSignature(dir, signatureFile)).toThrow(
        'Failed to read the VBA project',
      );
      for (const contents of ['', 'text', signature]) {
        expect(() =>
          workbook.addVbaProjectWithSignature(file('wrong.bin', contents), signatureFile),
        ).toThrow(invalidArg("isn't a VBA project"));
      }
      for (const contents of ['', 'text', project, tooShort, wrongPosition, beforeStart]) {
        expect(() =>
          workbook.addVbaProjectWithSignature(projectFile, file('wrong.bin', contents)),
        ).toThrow(invalidArg("isn't a VBA signature"));
      }

      const xlsx = workbook.saveToBuffer();
      expect(() => readXlsxEntry(xlsx, 'xl/vbaProject.bin')).toThrow('has no part');
      expect(readXlsxPart(xlsx, '[Content_Types].xml')).not.toContain('macroEnabled');
    });
  });

  describe('Workbook.setVbaName', () => {
    test('writes the name next to the ones of the sheets', () => {
      const workbook = newWorkbook();
      workbook.addVbaProject(file('vbaProject.bin', project));
      workbook.setVbaName('MyWorkbook');
      const xlsx = workbook.saveToBuffer();
      expect(readXlsxPart(xlsx, 'xl/workbook.xml')).toContain('codeName="MyWorkbook"');
      expect(readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml')).toContain('codeName="Sheet1"');
    });

    test('takes the name before the project, too', () => {
      const workbook = newWorkbook();
      workbook.setVbaName('MyWorkbook');
      workbook.addVbaProject(file('vbaProject.bin', project));
      expect(readXlsxPart(workbook.saveToBuffer(), 'xl/workbook.xml')).toContain(
        'codeName="MyWorkbook"',
      );
    });

    test.each(['', '1abc', 'a b', 'a-b', '_abc', 'x'.repeat(32)])('rejects %j', (name) => {
      expect(() => new Workbook().setVbaName(name)).toThrow(invalidArg('Failed to set VBA name'));
    });
  });

  describe('Workbook.addCustomUi', () => {
    test('writes the files for Excel 2007 and for Excel 2010 with their relationships', () => {
      const workbook = newWorkbook();
      workbook.addCustomUi(file('customUI.xml', ui('2006/01')));
      workbook.addCustomUi(file('customUI14.xml', ui('2009/07')));
      workbook.saveToBuffer();
      const xlsx = workbook.saveToBuffer();
      expect(readXlsxPart(xlsx, 'customUI/customUI.xml')).toBe(ui('2006/01'));
      expect(readXlsxPart(xlsx, 'customUI/customUI14.xml')).toBe(ui('2009/07'));
      const rels = readXlsxPart(xlsx, '_rels/.rels');
      for (const [year, name] of [
        ['2006', 'customUI'],
        ['2007', 'customUI14'],
      ]) {
        expect(rels).toContain(
          `Type="http://schemas.microsoft.com/office/${year}/relationships/ui/extensibility" Target="customUI/${name}.xml"`,
        );
      }
      // Without macros it stays an .xlsx file.
      expect(readXlsxPart(xlsx, '[Content_Types].xml')).not.toContain('macroEnabled');
    });

    test('takes a declaration, a byte order mark and a namespace prefix', () => {
      const xml =
        '\u{FEFF}<?xml version="1.0" encoding="UTF-8"?>\n<!-- Ribbon -->\n' +
        '<mso:customUI xmlns:mso="http://schemas.microsoft.com/office/2009/07/customui"/>';
      const workbook = newWorkbook();
      workbook.addCustomUi(file('prefix.xml', xml));
      expect(readXlsxPart(workbook.saveToBuffer(), 'customUI/customUI14.xml')).toBe(xml);
    });

    test('rejects a second file for the same Excel version', () => {
      const workbook = newWorkbook();
      workbook.addCustomUi(file('customUI.xml', ui('2009/07')));
      expect(() => workbook.addCustomUi(file('again.xml', ui('2009/07')))).toThrow(
        invalidArg('Failed to add custom UI'),
      );
    });

    test.each([
      ['an empty file', ''],
      ['text', 'not XML'],
      [
        'another root element',
        '<ribbon xmlns="http://schemas.microsoft.com/office/2009/07/customui"/>',
      ],
      ['another namespace', '<customUI xmlns="http://example.com"/>'],
      ['no namespace', '<customUI></customUI>'],
      ['bytes that are not UTF-8', Buffer.from([0x3c, 0xff, 0xfe])],
      ['a cut tag', '<customUI xmlns="'],
      ['a multibyte character after the equals sign', '<customUI xmlns=é'],
    ])('rejects %s', (_name, contents) => {
      const workbook = newWorkbook();
      expect(() => workbook.addCustomUi(file('wrong.xml', contents))).toThrow(
        invalidArg('Failed to add custom UI'),
      );
      expect(readXlsxPart(workbook.saveToBuffer(), '_rels/.rels')).not.toContain('customUI');
    });

    test('rejects a missing file', () => {
      expect(() => new Workbook().addCustomUi(path.join(dir, 'missing.xml'))).toThrow(
        expect.objectContaining({
          code: 'GenericFailure',
          message: expect.stringContaining('Failed to add custom UI'),
        }),
      );
    });
  });
});
