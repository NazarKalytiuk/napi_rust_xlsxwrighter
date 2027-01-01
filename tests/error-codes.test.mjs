/**
 * Tests for the `code` of errors: `InvalidArg` for an argument this package
 * rejects itself, `GenericFailure` for an operation that failed.
 */

import { describe, expect, test } from 'vitest';
import {
  Chart,
  DataValidation,
  Format,
  Note,
  Shape,
  ShapeFormat,
  ShapeLine,
  Sparkline,
  Workbook,
} from '../wrapper.ts';

const addWorksheet = () => new Workbook().addWorksheet();

describe('Error codes', () => {
  test.each([
    ['chart type', () => new Chart('nope'), 'Invalid chart type: nope'],
    [
      'chart style',
      () => new Chart('line').setStyle(49),
      'Chart style must be a whole number from 1 to 48, got 49',
    ],
    ['font color', () => new Format().setFontColor('nope'), 'Invalid color: nope'],
    ['theme color', () => new Format().setFontColor('theme:99:0'), 'Invalid color: theme:99:0'],
    ['border', () => new Format().setBorder('nope'), 'Invalid border style: nope'],
    ['alignment', () => new Format().setAlign('nope'), 'Invalid alignment: nope'],
    [
      'vertical alignment',
      () => new Format().setVerticalAlign('nope'),
      'Invalid vertical alignment: nope',
    ],
    ['underline', () => new Format().setUnderline('nope'), 'Invalid underline style: nope'],
    ['pattern', () => new Format().setPattern('nope'), 'Invalid pattern: nope'],
    [
      'indent',
      () => new Format().setIndent(16),
      'Indent level must be a whole number from 0 to 15, got 16',
    ],
    [
      'rotation',
      () => new Format().setRotation(91),
      'Rotation must be a whole number from -90 to 90',
    ],
    ['font script', () => new Format().setFontScript('nope'), 'Invalid font script: nope'],
    [
      'diagonal border type',
      () => new Format().setBorderDiagonalType('nope'),
      'Invalid diagonal border type: nope',
    ],
    [
      'reading direction',
      () => new Format().setReadingDirection(3),
      'Reading direction must be 0 (context), 1 (LTR), or 2 (RTL)',
    ],
    [
      'note author',
      () => new Note('text').setAuthor('x'.repeat(53)),
      'Author name must be less than 52 characters',
    ],
    [
      'default note author',
      () => addWorksheet().setDefaultNoteAuthor('x'.repeat(53)),
      'Author name must be less than 52 characters',
    ],
    [
      'validation rule',
      () => new DataValidation().allowWholeNumber('nope', 1),
      'Invalid validation rule: nope',
    ],
    [
      'validation input title',
      () => new DataValidation().setInputTitle('x'.repeat(33)),
      'Input title must be 32 characters or less',
    ],
    [
      'validation input message',
      () => new DataValidation().setInputMessage('x'.repeat(256)),
      'Input message must be 255 characters or less',
    ],
    [
      'validation error title',
      () => new DataValidation().setErrorTitle('x'.repeat(33)),
      'Error title must be 32 characters or less',
    ],
    [
      'validation error message',
      () => new DataValidation().setErrorMessage('x'.repeat(256)),
      'Error message must be 255 characters or less',
    ],
    [
      'validation error style',
      () => new DataValidation().setErrorStyle('nope'),
      'Invalid error style: nope',
    ],
    [
      'zip compression level',
      () => new Workbook().setZipCompressionLevel(10),
      'Zip compression level must be a whole number from 1 to 9, got 10',
    ],
    [
      'tab ratio',
      () => new Workbook().setTabRatio(101),
      'Tab ratio must be a whole number from 0 to 100, got 101',
    ],
    ['zoom', () => addWorksheet().setZoom(9), 'Zoom must be a whole number from 10 to 400, got 9'],
    [
      'cell rule',
      () => addWorksheet().addConditionalFormatCell(0, 0, 1, 1, 'nope', 1, new Format()),
      'Invalid cell rule: nope',
    ],
    [
      'text rule',
      () => addWorksheet().addConditionalFormatText(0, 0, 1, 1, 'nope', 'x', new Format()),
      'Invalid text rule: nope',
    ],
    [
      'average rule',
      () => addWorksheet().addConditionalFormatAverage(0, 0, 1, 1, 'nope', new Format()),
      'Invalid average rule: nope',
    ],
    [
      'top/bottom rule',
      () => addWorksheet().addConditionalFormatTop(0, 0, 1, 1, 'nope', 1, new Format()),
      'Invalid top/bottom rule: nope',
    ],
    [
      'date rule',
      () => addWorksheet().addConditionalFormatDate(0, 0, 1, 1, 'nope', new Format()),
      'Invalid date rule: nope',
    ],
    [
      'icon set type',
      () => addWorksheet().addConditionalFormatIconSet(0, 0, 1, 1, 'nope'),
      'Invalid icon set type: nope',
    ],
    ['sparkline color', () => new Sparkline().setSparklineColor('nope'), 'Invalid color: nope'],
    [
      'shape line color',
      () => Shape.textbox().setFormat(new ShapeFormat().setLine(new ShapeLine().setColor('nope'))),
      'Invalid color: nope',
    ],
  ])('an invalid %s is InvalidArg', (_argument, run, message) => {
    expect(run).toThrow(
      expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) }),
    );
  });

  test('an operation rejected by rust_xlsxwriter is GenericFailure', () => {
    expect(() => addWorksheet().setName('a/b')).toThrow(
      expect.objectContaining({
        code: 'GenericFailure',
        message: expect.stringContaining('Failed to set worksheet name'),
      }),
    );
  });
});
