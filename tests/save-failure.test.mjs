/**
 * Tests for a panic in rust_xlsxwriter while it saves a workbook: an ordinary
 * error instead of the end of the process
 *
 * They need a panic that the API can reach, which is the one of
 * https://github.com/jmcnamara/rust_xlsxwriter/issues/267. When an update fixes
 * it, `failingWorkbook()` can be saved and the tests fail. Then let it cause
 * another panic if one is known. Otherwise delete this file and test in
 * chart.test.mjs that a workbook like this one is saved; the protection in
 * src/shared.rs stays. Also update the TSDoc of `addSeries()`, the README and
 * the checklist, which describe the issue.
 */

import { execFile } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Writable } from 'node:stream';
import { promisify } from 'node:util';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { __napiBindingTarget } from '../index.js';
import { Chart, Workbook } from '../wrapper.ts';
import { cleanupTestOutput, createTestOutputDir, readXlsxPart } from './test-helpers.mjs';

const native = __napiBindingTarget === 'native';
const UNUSABLE = "The workbook can't be used any more";
const failure = {
  code: 'GenericFailure',
  message: expect.stringMatching(
    /^rust_xlsxwriter failed unexpectedly while saving the workbook: index out of bounds/,
  ),
};

/** A chart whose categories have two columns. */
function chart() {
  const result = new Chart('column');
  result.addSeries({ categories: 'Sheet1!$A$1:$B$3', values: 'Sheet1!$C$1:$C$3' });
  return result;
}

/** A workbook that can't be saved: the second row of the categories has no cell. */
function failingWorkbook() {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Sheet1');
  worksheet.writeRow(0, 0, ['2025', 'Q1', 1]).writeRow(2, 0, ['2026', 'Q1', 3]);
  worksheet.insertChart(5, 5, chart());
  return { workbook, worksheet };
}

function expectOtherWorkbooksToWork() {
  const workbook = new Workbook();
  workbook.addWorksheet().write(0, 0, 'another workbook');
  expect(readXlsxPart(workbook.saveToBuffer(), 'xl/sharedStrings.xml')).toContain(
    'another workbook',
  );
}

let directory;

beforeEach(() => {
  directory = createTestOutputDir();
});

afterEach(async () => {
  vi.restoreAllMocks();
  await cleanupTestOutput(directory);
});

const saves = [
  ['save', async (workbook) => workbook.save(path.join(directory, 'file.xlsx'))],
  ['saveToBuffer', async (workbook) => workbook.saveToBuffer()],
  ['saveAsync', (workbook) => workbook.saveAsync(path.join(directory, 'file.xlsx'))],
  ['saveToBufferAsync', (workbook) => workbook.saveToBufferAsync()],
  [
    'saveToStream',
    (workbook) =>
      workbook.saveToStream(new Writable({ write: (_chunk, _encoding, done) => done() })),
  ],
];

// WebAssembly can't catch a panic; see the last test.
describe.runIf(native)('A panic while saving', () => {
  test.each(saves)('is an error of %s()', async (_method, save) => {
    await expect(save(failingWorkbook().workbook)).rejects.toMatchObject(failure);
    expectOtherWorkbooksToWork();
  });

  // rust_xlsxwriter may have lost cells, so that a file saved later would be wrong.
  test.each(saves)(
    'leaves a workbook that refuses further use after %s()',
    async (_method, save) => {
      const { workbook, worksheet } = failingWorkbook();
      await expect(save(workbook)).rejects.toMatchObject(failure);

      expect(() => worksheet.writeRow(1, 0, ['2025', 'Q2', 2])).toThrow(UNUSABLE);
      expect(() => workbook.addWorksheet()).toThrow(UNUSABLE);
      for (const [, saveAgain] of saves) {
        await expect(saveAgain(workbook)).rejects.toMatchObject({
          code: 'GenericFailure',
          message: expect.stringContaining(UNUSABLE),
        });
      }
    },
  );

  test('leaves no temporary file of saveToStream()', async () => {
    vi.spyOn(os, 'tmpdir').mockReturnValue(directory);
    const chunks = [];
    const writable = new Writable({
      write(chunk, _encoding, done) {
        chunks.push(chunk);
        done();
      },
    });
    await expect(failingWorkbook().workbook.saveToStream(writable)).rejects.toMatchObject(failure);
    expect(fs.readdirSync(directory)).toEqual([]);
    expect(chunks).toEqual([]);
  });

  test('keeps the process running and is reported on stderr', async () => {
    const script = `
      const { RuscChart, RuscWorkbook } = require(${JSON.stringify(path.resolve('index.js'))});
      const failing = () => {
        const workbook = new RuscWorkbook();
        const worksheet = workbook.addWorksheet('Sheet1');
        worksheet.writeString(0, 0, 'a');
        worksheet.writeString(2, 0, 'b');
        const chart = new RuscChart('column');
        chart.addSeries('Sheet1!$A$1:$B$3', 'Sheet1!$C$1:$C$3', null);
        worksheet.insertChart(5, 5, chart);
        return workbook;
      };
      const settled = [];
      try { failing().saveToBuffer(); } catch (error) { settled.push(error.code); }
      failing().saveToBufferAsync().then(
        () => settled.push('resolved'),
        (error) => settled.push(error.code),
      );
      process.on('exit', () => console.log(settled.join()));
    `;
    // Rejects if the exit code isn't 0.
    const { stdout, stderr } = await promisify(execFile)(process.execPath, ['-e', script]);
    expect(stdout.trim()).toBe('GenericFailure,GenericFailure');
    expect(stderr.match(/panicked at/g)).toHaveLength(2);
  });
});

describe('The categories of addSeries() with several columns', () => {
  test('can be saved when each row has any cell', () => {
    const { workbook, worksheet } = failingWorkbook();
    worksheet.write(1, 7, 'outside of the categories');
    const xml = readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml');
    expect(xml).toContain('<c:multiLvlStrCache><c:ptCount val="3"/>');
  });

  // The last row that was written is still in memory, and the others aren't.
  describe.each([
    ['constant', (workbook) => workbook.addWorksheetWithConstantMemory('Sheet1')],
    ['low', (workbook) => workbook.addWorksheetWithLowMemory('Sheet1')],
  ])('in %s memory mode', (_mode, add) => {
    const write = () => {
      const workbook = new Workbook();
      const worksheet = add(workbook);
      for (let row = 0; row < 3; row++) worksheet.writeRow(row, 0, ['2025', `Q${row}`, row]);
      return { workbook, worksheet: worksheet.insertChart(5, 5, chart()) };
    };

    test('can be saved when a later row is written', () => {
      const { workbook, worksheet } = write();
      worksheet.write(3, 0, 'below');
      expect(readXlsxPart(workbook.saveToBuffer(), 'xl/charts/chart1.xml')).toContain(
        '<c:f>Sheet1!$A$1:$B$3</c:f>',
      );
    });

    test.runIf(native)('cannot be saved when they end with the last written row', () => {
      expect(() => write().workbook.saveToBuffer()).toThrow(expect.objectContaining(failure));
    });
  });
});

// In the WebAssembly build the error is a RuntimeError, without the message.
test('a panic in a synchronous save leaves other workbooks usable in every build', () => {
  const { workbook, worksheet } = failingWorkbook();
  expect(() => workbook.saveToBuffer()).toThrow(
    native ? 'rust_xlsxwriter failed unexpectedly' : 'unreachable',
  );
  expect(() => worksheet.write(1, 0, 'later')).toThrow(UNUSABLE);
  expect(() => workbook.saveToBuffer()).toThrow(UNUSABLE);
  expectOtherWorkbooksToWork();
});
