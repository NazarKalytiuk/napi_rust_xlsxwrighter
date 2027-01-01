/**
 * Tests for undoing format settings, merging formats and the less common
 * properties: checkboxes, built-in number formats, font families and charsets
 */

import { describe, expect, test } from 'vitest';
import { Format, Workbook } from '../wrapper.ts';
import { readCellStyle, readXlsxPart } from './test-helpers.mjs';

/** The saved workbook with A1 in the given format. */
function saved(format, value = 1) {
  const workbook = new Workbook();
  workbook.addWorksheet().write(0, 0, value, format);
  return workbook.saveToBuffer();
}

const styleOf = (format) => readCellStyle(saved(format), 'A1');

const invalidArg = (message) =>
  expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) });

/** The font, the fill and the borders of a format, which `toEqual(plain)` if it sets none. */
function looksOf(format) {
  const { font, fill, border } = styleOf(format);
  return { font, fill, border };
}
const plain = looksOf(new Format());

/** The `styles.xml` of a workbook with a text in the format. */
const stylesXml = (format) => readXlsxPart(saved(format, 'Link'), 'xl/styles.xml');

const diagonal = () => new Format().setBorderDiagonal('thin').setBorderDiagonalType('both');

describe('Undoing format settings', () => {
  test.each([
    ['setBold', 'unsetBold', '<b/>'],
    ['setItalic', 'unsetItalic', '<i/>'],
    ['setStrikethrough', 'unsetStrikethrough', '<strike/>'],
  ])('%s and %s write and remove %s', (set, unset, element) => {
    expect(styleOf(new Format()[set]()).font).toContain(element);
    expect(looksOf(new Format()[set]()[unset]())).toEqual(plain);
    expect(styleOf(new Format()[set]()[unset]()[set]()).font).toContain(element);
  });

  test('unsets bold, italic and strikethrough', () => {
    const format = new Format().setBold().setItalic().setStrikethrough();
    expect(looksOf(format.unsetBold().unsetItalic().unsetStrikethrough())).toEqual(plain);
  });

  test('unsets text wrap and shrink', () => {
    expect(styleOf(new Format().setTextWrap()).xf).toContain('wrapText="1"');
    expect(styleOf(new Format().setTextWrap().unsetTextWrap()).xf).not.toContain('wrapText');
    expect(styleOf(new Format().setShrink()).xf).toContain('shrinkToFit="1"');
    expect(styleOf(new Format().setShrink().unsetShrink()).xf).not.toContain('shrinkToFit');
  });

  test('unsets hidden and the quote prefix', () => {
    expect(styleOf(new Format().setHidden()).xf).toContain('<protection hidden="1"/>');
    expect(styleOf(new Format().setHidden().unsetHidden()).xf).not.toContain('protection');
    expect(styleOf(new Format().setQuotePrefix()).xf).toContain('quotePrefix="1"');
    expect(styleOf(new Format().setQuotePrefix().unsetQuotePrefix()).xf).not.toContain(
      'quotePrefix',
    );
  });

  test.each(['none'])('%s underline removes an underline', (underline) => {
    expect(looksOf(new Format().setUnderline('double').setUnderline(underline))).toEqual(plain);
  });

  test.each(['none'])('%s font script removes superscript', (script) => {
    expect(styleOf(new Format().setFontScript('superscript')).font).toContain('superscript');
    expect(looksOf(new Format().setFontScript('superscript').setFontScript(script))).toEqual(plain);
  });

  test.each(['none'])('%s pattern removes the fill', (pattern) => {
    expect(looksOf(new Format().setPattern('darkGrid').setPattern(pattern))).toEqual(plain);
  });

  test.each(['none'])('%s border removes all borders', (style) => {
    expect(looksOf(new Format().setBorder('thin').setBorder(style))).toEqual(plain);
  });

  test.each([
    ['setBorderTop', '<top/>'],
    ['setBorderBottom', '<bottom/>'],
    ['setBorderLeft', '<left/>'],
    ['setBorderRight', '<right/>'],
  ])('%s("none") removes only that border', (setter, element) => {
    const { border } = styleOf(new Format().setBorder('thin')[setter]('none'));
    expect(border).toContain(element);
    expect(border.match(/style="thin"/g)).toHaveLength(3);
  });

  test('removes one border of all four sides', () => {
    const format = new Format().setBorder('thin');
    format.setBorderTop('none').setBorderBottom('none').setBorderLeft('none');
    expect(styleOf(format).border).toContain('<left/><right style="thin">');
    expect(looksOf(format.setBorderRight('none'))).toEqual(plain);
  });

  test('removes a diagonal border by its style or its type', () => {
    expect(styleOf(diagonal()).border).toContain('diagonalUp="1" diagonalDown="1"');
    const { border } = styleOf(diagonal().setBorderDiagonalType('none'));
    expect(border).not.toContain('diagonalUp');
    expect(border).not.toContain('diagonalDown');
    expect(looksOf(diagonal().setBorderDiagonal('none').setBorderDiagonalType('none'))).toEqual(
      plain,
    );
  });

  test.each(['general'])('%s alignment removes the horizontal one only', (align) => {
    const { xf } = styleOf(new Format().setAlign('right').setVerticalAlign('top').setAlign(align));
    expect(xf).toContain('<alignment vertical="top"/>');
  });

  test.each(['general'])('%s vertical alignment removes the vertical one only', (align) => {
    const { xf } = styleOf(
      new Format().setAlign('right').setVerticalAlign('top').setVerticalAlign(align),
    );
    expect(xf).toContain('<alignment horizontal="right"/>');
  });
});

describe('Automatic and default colors', () => {
  test('writes an automatic font color without a color and the default one as theme color', () => {
    expect(plain.font).toContain('<color theme="1"/>');
    const automatic = styleOf(new Format().setFontColor('red').setFontColor('automatic'));
    expect(automatic.font).not.toContain('<color');
    expect(looksOf(new Format().setFontColor('red').setFontColor('default'))).toEqual(plain);
  });

  test.each(['default', 'automatic', 'Automatic'])('%s removes a fill color', (color) => {
    expect(looksOf(new Format().setBackgroundColor('red').setBackgroundColor(color))).toEqual(
      plain,
    );
    expect(
      styleOf(
        new Format()
          .setPattern('darkGrid')
          .setForegroundColor('red')
          .setBackgroundColor('blue')
          .setForegroundColor(color),
      ).fill,
    ).not.toContain('FFFF0000');
  });

  test.each([
    ['setBorderColor', ['left', 'right', 'top', 'bottom']],
    ['setBorderTopColor', ['top']],
    ['setBorderBottomColor', ['bottom']],
    ['setBorderLeftColor', ['left']],
    ['setBorderRightColor', ['right']],
  ])('%s resets %j', (setter, sides) => {
    for (const color of ['default', 'automatic']) {
      const { border } = styleOf(
        new Format().setBorder('thin').setBorderColor('red')[setter](color),
      );
      for (const side of ['left', 'right', 'top', 'bottom']) {
        const element = sides.includes(side) ? 'auto="1"' : 'rgb="FFFF0000"';
        expect(border).toContain(`<${side} style="thin"><color ${element}/></${side}>`);
      }
    }
  });

  test('resets the color of a diagonal border', () => {
    const { border } = styleOf(
      new Format()
        .setBorderDiagonal('thin')
        .setBorderDiagonalType('up')
        .setBorderDiagonalColor('red')
        .setBorderDiagonalColor('default'),
    );
    expect(border).toContain('<diagonal style="thin"><color auto="1"/></diagonal>');
  });
});

describe('Alignment values', () => {
  test.each([1, 15])('writes the indent %i', (indent) => {
    expect(styleOf(new Format().setIndent(indent)).xf).toContain(
      `<alignment horizontal="left" indent="${indent}"/>`,
    );
  });

  test.each([
    [45, 45],
    [90, 90],
    [-45, 135],
    [-90, 180],
    [270, 255],
  ])('writes the rotation %i as %i', (rotation, value) => {
    expect(styleOf(new Format().setRotation(rotation)).xf).toContain(`textRotation="${value}"`);
  });

  test('resets the rotation', () => {
    expect(styleOf(new Format().setRotation(45).setRotation(0)).xf).not.toContain('textRotation');
  });

  test.each([1, 2])('writes the reading direction %i', (direction) => {
    expect(styleOf(new Format().setReadingDirection(direction)).xf).toContain(
      `<alignment readingOrder="${direction}"/>`,
    );
  });

  test('resets the reading direction', () => {
    const { xf } = styleOf(new Format().setReadingDirection(2).setReadingDirection(0));
    expect(xf).not.toContain('readingOrder');
  });
});

describe('Number format index', () => {
  test.each([0, 1, 14, 22, 37, 49])('writes the built-in format %i', (index) => {
    expect(styleOf(new Format().setNumFormatIndex(index)).xf).toContain(`numFmtId="${index}"`);
  });

  test('the last of setNumFormat and setNumFormatIndex counts', () => {
    const custom = saved(new Format().setNumFormatIndex(14).setNumFormat('0.000'));
    expect(readCellStyle(custom, 'A1').xf).toContain('numFmtId="164"');
    expect(readXlsxPart(custom, 'xl/styles.xml')).toContain('formatCode="0.000"');

    const builtIn = saved(new Format().setNumFormat('0.000').setNumFormatIndex(14));
    expect(readCellStyle(builtIn, 'A1').xf).toContain('numFmtId="14"');
    expect(readXlsxPart(builtIn, 'xl/styles.xml')).not.toContain('<numFmts');
  });

  test('keeps the built-in format of a date cell, and dates get one without it', () => {
    const date = new Date('2026-01-25T10:30:00Z');
    const indexed = saved(new Format().setNumFormatIndex(17), date);
    expect(readCellStyle(indexed, 'A1').xf).toContain('numFmtId="17"');
    const general = saved(new Format().setBold(), date);
    expect(readCellStyle(general, 'A1').xf).toContain('numFmtId="22"');
  });

  test.each([23, 36, 50, 164, -1, 1.5, Number.NaN, Infinity])('rejects %s', (index) => {
    expect(() => new Format().setNumFormatIndex(index)).toThrow(invalidArg('number format index'));
  });
});

describe('Font family and charset', () => {
  test.each([1, 3, 14])('writes the family %i', (family) => {
    expect(styleOf(new Format().setFontFamily(family)).font).toContain(`<family val="${family}"/>`);
  });

  test('writes no family for 0', () => {
    expect(styleOf(new Format().setFontFamily(0)).font).not.toContain('<family');
  });

  test.each([1, 128, 204, 255])('writes the charset %i', (charset) => {
    expect(styleOf(new Format().setFontCharset(charset)).font).toContain(
      `<charset val="${charset}"/>`,
    );
  });

  test.each([-1, 15, 1.5, Number.NaN])('rejects the family %s', (family) => {
    expect(() => new Format().setFontFamily(family)).toThrow(invalidArg('family'));
  });

  test.each([-1, 256, 1.5, Number.NaN])('rejects the charset %s', (charset) => {
    expect(() => new Format().setFontCharset(charset)).toThrow(invalidArg('character set'));
  });
});

describe('Checkbox format', () => {
  test('writes the checkbox property and its feature part', () => {
    const workbook = new Workbook();
    workbook.addWorksheet().write(0, 0, true, new Format().setCheckbox());
    const xlsx = workbook.saveToBuffer();
    expect(readXlsxPart(xlsx, 'xl/styles.xml')).toContain('xfpb:xfComplement i="0"');
    expect(readXlsxPart(xlsx, 'xl/featurePropertyBag/featurePropertyBag.xml')).toContain(
      'type="Checkbox"',
    );
  });

  test('unsets the checkbox', () => {
    const xlsx = saved(new Format().setCheckbox().unsetCheckbox(), true);
    expect(readXlsxPart(xlsx, 'xl/styles.xml')).not.toContain('xfComplement');
    expect(() => readXlsxPart(xlsx, 'xl/featurePropertyBag/featurePropertyBag.xml')).toThrow(
      'has no part',
    );
  });
});

describe('Hyperlink cell style', () => {
  test('writes the cell style with its font', () => {
    const xml = stylesXml(new Format().setHyperlink());
    expect(xml).toContain('<cellStyle name="Hyperlink" xfId="1" builtinId="8"/>');
    expect(xml).toMatch(/<font><u\/>.*?<color theme="10"\/>/);
  });

  test('unsets the cell style with its color, but not the underline', () => {
    const xml = stylesXml(new Format().setHyperlink().unsetHyperlinkStyle());
    expect(xml).not.toContain('name="Hyperlink"');
    expect(xml).toMatch(/<font><u\/>.*?<color theme="1"\/>/);
    expect(
      stylesXml(new Format().setHyperlink().setFontColor('red').unsetHyperlinkStyle()),
    ).toMatch(/<font><u\/>.*?<color rgb="FFFF0000"\/>/);
  });

  test('merge keeps the link color of the own style and leaves out the other style', () => {
    const link = new Format().setHyperlink();
    const red = new Format().setFontColor('red');
    expect(stylesXml(link.merge(red))).toMatch(/<font><u\/>.*?<color theme="10"\/>/);
    const other = stylesXml(red.merge(link));
    expect(other).not.toContain('name="Hyperlink"');
    expect(other).toMatch(/<font><u\/>.*?<color rgb="FFFF0000"\/>/);
  });

  test('takes later colors', () => {
    const { font } = styleOf(new Format().setHyperlink().setFontColor('red'));
    expect(font).toContain('<u/>');
    expect(font).toContain('<color rgb="FFFF0000"/>');
  });
});

describe('Format.merge', () => {
  test('keeps the own properties and takes the others', () => {
    const own = new Format().setBold().setFontColor('red').setBorderTop('thick');
    const other = new Format()
      .setItalic()
      .setFontColor('green')
      .setNumFormat('0.00')
      .setBorder('thin')
      .setBorderColor('blue')
      .setBackgroundColor('yellow')
      .setAlign('center')
      .setUnlocked();
    const { xf, font, fill, border } = styleOf(own.merge(other));
    expect(font).toContain('<b/><i/>');
    expect(font).toContain('<color rgb="FFFF0000"/>');
    expect(xf).toContain('numFmtId="164"');
    expect(xf).toContain('<alignment horizontal="center"/><protection locked="0"/>');
    expect(fill).toContain('<fgColor rgb="FFFFFF00"/>');
    expect(border).toContain('<top style="thick"><color rgb="FF0000FF"/></top>');
    expect(border).toContain('<left style="thin"><color rgb="FF0000FF"/></left>');
  });

  test('a custom number format wins over a built-in one and the other way round', () => {
    const custom = new Format().setNumFormat('0.000');
    const builtIn = new Format().setNumFormatIndex(14);
    expect(styleOf(custom.merge(builtIn)).xf).toContain('numFmtId="164"');
    expect(styleOf(builtIn.merge(custom)).xf).toContain('numFmtId="14"');
  });

  test('a property with its default value counts as not set', () => {
    const own = new Format()
      .setAlign('general')
      .setUnderline('none')
      .setBorder('none')
      .setFontSize(11)
      .setFontColor('default');
    const other = new Format()
      .setAlign('right')
      .setUnderline('single')
      .setBorder('thin')
      .setFontSize(20)
      .setFontColor('red');
    const merged = styleOf(own.merge(other));
    expect(merged).toEqual(styleOf(other));
  });

  test('returns a new format that is independent of the two', () => {
    const own = new Format().setBold();
    const other = new Format().setItalic();
    const merged = own.merge(other);
    expect(merged).toBeInstanceOf(Format);
    own.unsetBold().setFontSize(30);
    other.unsetItalic().setFontName('Arial');
    expect(styleOf(merged).font).toBe(styleOf(new Format().setBold().setItalic()).font);
    merged.setUnderline('single');
    expect(styleOf(own).font).not.toContain('<u/>');
    expect(styleOf(other).font).not.toContain('<u/>');
  });

  test('merges a format with itself', () => {
    const format = new Format().setBold().setBorder('thin');
    expect(styleOf(format.merge(format))).toEqual(styleOf(format));
  });

  test('rejects what is not a format', () => {
    expect(() => new Format().merge()).toThrow(TypeError);
    expect(() => new Format().merge({})).toThrow('RuscFormat');
  });
});
