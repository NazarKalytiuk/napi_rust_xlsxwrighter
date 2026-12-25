/**
 * Tests for Workbook.saveAsync and Workbook.saveToBufferAsync
 */

import { afterAll, beforeAll, describe, expect, test } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { __napiBindingTarget } from '../index.js';
import { Workbook } from '../wrapper.ts';
import { cleanupTestOutput, createTestOutputDir, readXlsxPart } from './test-helpers.mjs';

const BUSY = 'The workbook is being saved';

function createWorkbook(text = 'saved value') {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Data');
  worksheet.write(0, 0, text);
  return { workbook, worksheet };
}

function sharedStrings(xlsx) {
  return readXlsxPart(xlsx, 'xl/sharedStrings.xml');
}

let testOutputDir;

beforeAll(() => {
  testOutputDir = createTestOutputDir();
});

afterAll(() => cleanupTestOutput(testOutputDir));

const saves = [
  [
    'saveAsync',
    async (workbook) => {
      const filename = path.join(testOutputDir, `${crypto.randomUUID()}.xlsx`);
      expect(await workbook.saveAsync(filename)).toBeUndefined();
      return fs.readFileSync(filename);
    },
  ],
  [
    'saveToBufferAsync',
    async (workbook) => {
      const buffer = await workbook.saveToBufferAsync();
      expect(Buffer.isBuffer(buffer)).toBe(true);
      return buffer;
    },
  ],
];

describe.each(saves)('Workbook.%s', (_method, save) => {
  test('saves the workbook', async () => {
    const { workbook } = createWorkbook();
    expect(sharedStrings(await save(workbook))).toContain('saved value');
  });

  test.each([
    ['constant', (workbook) => workbook.addWorksheetWithConstantMemory()],
    ['low', (workbook) => workbook.addWorksheetWithLowMemory()],
  ])('saves %s memory worksheets', async (_mode, add) => {
    const workbook = new Workbook();
    const worksheet = add(workbook);
    for (let row = 0; row < 100; row++) {
      worksheet.writeRow(row, 0, [`row ${row}`, row]);
    }
    const sheet = readXlsxPart(await save(workbook), 'xl/worksheets/sheet1.xml');
    expect(sheet.match(/<row /g)).toHaveLength(100);
  });

  test('rejects use of the workbook until the promise settles', async () => {
    const { workbook, worksheet } = createWorkbook();
    const saving = save(workbook);

    expect(() => worksheet.write(1, 0, 'too early')).toThrow(BUSY);
    expect(() => worksheet.writeRow(1, 0, ['too early'])).toThrow(BUSY);
    expect(() => worksheet.setColumnWidth(0, 20)).toThrow(BUSY);
    expect(() => workbook.addWorksheet()).toThrow(BUSY);
    expect(() => workbook.useZipLargeFile(true)).toThrow(BUSY);
    expect(() => workbook.saveToBuffer()).toThrow(BUSY);
    await expect(workbook.saveToBufferAsync()).rejects.toThrow(BUSY);
    await expect(workbook.saveAsync(path.join(testOutputDir, 'busy.xlsx'))).rejects.toThrow(BUSY);

    expect(sharedStrings(await saving)).not.toContain('too early');

    worksheet.write(1, 0, 'second save');
    const strings = sharedStrings(await save(workbook));
    expect(strings).toContain('saved value');
    expect(strings).toContain('second save');
  });
});

describe('Background saves', () => {
  test('a failed save rejects and leaves the workbook usable', async () => {
    const { workbook, worksheet } = createWorkbook();
    const missing = path.join(testOutputDir, 'missing', 'file.xlsx');
    await expect(workbook.saveAsync(missing)).rejects.toThrow('Failed to save workbook');

    worksheet.write(1, 0, 'after failure');
    expect(sharedStrings(await workbook.saveToBufferAsync())).toContain('after failure');
  });

  test('different workbooks can be saved at the same time', async () => {
    const names = ['first', 'second', 'third'];
    const buffers = await Promise.all(
      names.map((name) => createWorkbook(name).workbook.saveToBufferAsync()),
    );
    expect(buffers.map((buffer) => /<t>(\w+)<\/t>/.exec(sharedStrings(buffer))[1])).toEqual(names);
  });

  // The WebAssembly build has no threads, so its saves block.
  test.runIf(__napiBindingTarget === 'native')(
    'the event loop runs during a save',
    async () => {
      const { workbook, worksheet } = createWorkbook();
      for (let row = 1; row < 100_000; row++) {
        worksheet.writeRow(row, 0, [`row ${row}`, row, row * 2, row * 3]);
      }

      let settled = false;
      const saving = workbook.saveToBufferAsync().finally(() => {
        settled = true;
      });
      // A save that blocks is over, and its promise settled, by the next turn.
      await new Promise((resolve) => setImmediate(resolve));
      expect(settled).toBe(false);

      await saving;
      expect(settled).toBe(true);
      // The large workbook takes long to write on a busy machine.
    },
    30_000,
  );
});
