/**
 * Tests for images outside the drawing layer: embedded in cells, in headers and
 * footers, and as a worksheet background; and for the size an image file has
 */

import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, test } from 'vitest';
import { Format, Image, Note, Workbook } from '../wrapper.ts';
import { readCellStyle, readXlsxEntry, readXlsxPart } from './test-helpers.mjs';

const PNG_PATH = path.join(import.meta.dirname, 'test-image.png');
const PNG = fs.readFileSync(PNG_PATH);
const SHEET = 'xl/worksheets/sheet1.xml';
const VML = 'xl/drawings/vmlDrawing1.vml';
const LIMITS = /must be a whole number from 0 to (1048575|16383), got/;

/** A BMP file of one color; different colors make different files. */
function bmp(width, height, color = 0) {
  const rowSize = Math.ceil((width * 3) / 4) * 4;
  const file = Buffer.alloc(54 + rowSize * height, color);
  file.fill(0, 0, 54);
  file.write('BM', 0, 'latin1');
  file.writeUInt32LE(file.length, 2);
  file.writeUInt32LE(54, 10);
  file.writeUInt32LE(40, 14);
  file.writeInt32LE(width, 18);
  file.writeInt32LE(height, 22);
  file.writeUInt16LE(1, 26);
  file.writeUInt16LE(24, 28);
  return file;
}

/** The start of a JPEG file with a JFIF resolution, up to its image data. */
function jpeg(width, height, unit, xDensity, yDensity) {
  const app0 = Buffer.from('ffe000104a46494600010100000000000000', 'hex');
  app0.writeUInt8(unit, 11);
  app0.writeUInt16BE(xDensity, 12);
  app0.writeUInt16BE(yDensity, 14);
  const sof0 = Buffer.from('ffc0000b080000000001011100', 'hex');
  sof0.writeUInt16BE(height, 5);
  sof0.writeUInt16BE(width, 7);
  // The start of scan, where readers of the size stop.
  return Buffer.concat([
    Buffer.from('ffd8', 'hex'),
    app0,
    sof0,
    Buffer.from('ffda0008010100003f00', 'hex'),
  ]);
}

const png = () => new Image(PNG_PATH);
const bitmap = (color, width = 4, height = 2) => Image.fromBuffer(bmp(width, height, color));

/** The error code and message of a call that must throw. */
function thrown(call) {
  try {
    call();
  } catch (error) {
    return { code: error.code, message: error.message };
  }
  throw new Error('The call did not throw');
}

const attribute = (element, name) => new RegExp(` ${name}="([^"]*)"`).exec(element)?.[1];

/** The targets of a relationships part, by id. */
function relationships(xlsx, part) {
  const tags = readXlsxPart(xlsx, part).match(/<Relationship [^>]*>/g) ?? [];
  return Object.fromEntries(tags.map((tag) => [attribute(tag, 'Id'), attribute(tag, 'Target')]));
}

/** The bytes of the media file that a relationship points to. */
const media = (xlsx, target) => readXlsxEntry(xlsx, target.replace('../', 'xl/'));

/**
 * Follows the embedded image of a cell from the cell through the metadata and
 * rich value parts to its file.
 */
function embeddedImage(xlsx, sheet, cell) {
  const xml = readXlsxPart(xlsx, `xl/worksheets/sheet${sheet}.xml`);
  const tag = new RegExp(`<c r="${cell}"[^>]*>(?=<v>#VALUE!</v></c>)`).exec(xml)?.[0];
  if (!tag) throw new Error(`Worksheet ${sheet} has no embedded image in ${cell}`);
  expect(attribute(tag, 't')).toBe('e');

  const metadata = readXlsxPart(xlsx, 'xl/metadata.xml');
  const block = [...metadata.matchAll(/<bk><rc t="1" v="(\d+)"\/><\/bk>/g)][
    attribute(tag, 'vm') - 1
  ][1];
  const richValue = Number([...metadata.matchAll(/<xlrd:rvb i="(\d+)"\/>/g)][block][1]);

  const [, structure, values] = [
    ...readXlsxPart(xlsx, 'xl/richData/rdrichvalue.xml').matchAll(/<rv s="(\d+)">(.*?)<\/rv>/g),
  ][richValue];
  const [relation, origin, text] = [...values.matchAll(/<v>(.*?)<\/v>/g)].map(([, v]) => v);
  // Images without an alt text have a structure of their own.
  const structures = readXlsxPart(xlsx, 'xl/richData/rdrichvaluestructure.xml').match(
    /<s t="_localImage">.*?<\/s>/g,
  );
  expect(structures[structure].includes('n="Text"')).toBe(text !== undefined);

  const ids = readXlsxPart(xlsx, 'xl/richData/richValueRel.xml').match(/<rel [^>]*>/g);
  const targets = relationships(xlsx, 'xl/richData/_rels/richValueRel.xml.rels');
  return { origin, text, file: media(xlsx, targets[attribute(ids[relation], 'r:id')]) };
}

/** Saves a workbook whose only worksheet was set up by `write`. */
function save(write) {
  const workbook = new Workbook();
  write(workbook.addWorksheet());
  return workbook.saveToBuffer();
}

/** The file of the background image of a worksheet. */
function background(xlsx, sheet) {
  const picture = /<picture [^>]*>/.exec(readXlsxPart(xlsx, `xl/worksheets/sheet${sheet}.xml`))[0];
  const targets = relationships(xlsx, `xl/worksheets/_rels/sheet${sheet}.xml.rels`);
  return media(xlsx, targets[attribute(picture, 'r:id')]);
}

const count = (xlsx, part, pattern) => readXlsxPart(xlsx, part).match(pattern)?.length ?? 0;
const embeddedFiles = (xlsx) =>
  Object.keys(relationships(xlsx, 'xl/richData/_rels/richValueRel.xml.rels')).length;

const memoryModes = [
  ['normal', (workbook) => workbook.addWorksheet()],
  ['constant memory', (workbook) => workbook.addWorksheetWithConstantMemory()],
  ['low memory', (workbook) => workbook.addWorksheetWithLowMemory()],
];

describe('Image size and resolution', () => {
  test('reads the size of the file from a path and from a buffer', () => {
    const fromPath = new Image(PNG_PATH);
    expect([fromPath.width(), fromPath.height()]).toEqual([1, 1]);
    const fromBuffer = Image.fromBuffer(new Uint8Array(bmp(7, 3)));
    expect([fromBuffer.width(), fromBuffer.height()]).toEqual([7, 3]);
  });

  test('uses 96 DPI for a file without a resolution', () => {
    const image = new Image(PNG_PATH);
    expect([image.widthDpi(), image.heightDpi()]).toEqual([96, 96]);
  });

  test.each([
    ['dots per inch', 1, 300, 150, 300, 150],
    ['dots per centimeter', 2, 100, 50, 254, 127],
  ])('reads a resolution in %s', (_unit, unit, x, y, widthDpi, heightDpi) => {
    const image = Image.fromBuffer(jpeg(600, 400, unit, x, y));
    expect([image.width(), image.height()]).toEqual([600, 400]);
    expect(image.widthDpi()).toBeCloseTo(widthDpi, 9);
    expect(image.heightDpi()).toBeCloseTo(heightDpi, 9);
  });

  test('keeps the size of the file when the image is scaled', () => {
    const image = Image.fromBuffer(bmp(40, 20));
    for (const scaled of [
      image.setWidth(80).setHeight(10),
      image.setScaleWidth(3).setScaleHeight(0.5),
      image.setScaleToSize(400, 400),
    ]) {
      expect([scaled.width(), scaled.height()]).toEqual([40, 20]);
      expect([scaled.widthDpi(), scaled.heightDpi()]).toEqual([96, 96]);
    }
  });
});

describe.each(memoryModes)('embedImage in %s mode', (_mode, addSheet) => {
  test('embeds one file for repeated images and keeps inserted images apart', () => {
    const workbook = new Workbook();
    addSheet(workbook)
      .embedImage(0, 0, png())
      .insertImage(5, 5, bitmap(1))
      .embedImage(1, 0, bitmap(1))
      .embedImage(2, 1, png())
      .write(3, 0, 'text');
    addSheet(workbook).embedImage(0, 0, bitmap(2)).embedImage(1, 0, png()).insertImage(5, 5, png());
    const xlsx = workbook.saveToBuffer();

    expect(embeddedImage(xlsx, 1, 'A1').file).toEqual(PNG);
    expect(embeddedImage(xlsx, 1, 'A2').file).toEqual(bmp(4, 2, 1));
    expect(embeddedImage(xlsx, 1, 'B3').file).toEqual(PNG);
    expect(embeddedImage(xlsx, 2, 'A1').file).toEqual(bmp(4, 2, 2));
    expect(embeddedImage(xlsx, 2, 'A2').file).toEqual(PNG);

    expect(embeddedFiles(xlsx)).toBe(3);
    expect(readXlsxPart(xlsx, 'xl/richData/rdrichvalue.xml')).toContain('count="3"');
    expect(count(xlsx, 'xl/metadata.xml', /<xlrd:rvb /g)).toBe(3);

    for (const [drawing, file] of [
      [1, bmp(4, 2, 1)],
      [2, PNG],
    ]) {
      const targets = relationships(xlsx, `xl/drawings/_rels/drawing${drawing}.xml.rels`);
      expect(media(xlsx, targets.rId1)).toEqual(file);
    }

    const contentTypes = readXlsxPart(xlsx, '[Content_Types].xml');
    expect(contentTypes).toContain('<Default Extension="png" ContentType="image/png"/>');
    expect(contentTypes).toContain('<Default Extension="bmp" ContentType="image/bmp"/>');
    for (const part of [
      'rdrichvalue',
      'rdrichvaluestructure',
      'rdRichValueTypes',
      'richValueRel',
    ]) {
      expect(contentTypes).toContain(`PartName="/xl/richData/${part}.xml"`);
    }
    const workbookTargets = Object.values(relationships(xlsx, 'xl/_rels/workbook.xml.rels'));
    expect(workbookTargets).toEqual(
      expect.arrayContaining([
        'metadata.xml',
        'richData/rdrichvalue.xml',
        'richData/rdrichvaluestructure.xml',
        'richData/rdRichValueTypes.xml',
        'richData/richValueRel.xml',
      ]),
    );
  });

  test('applies a cell format', () => {
    const workbook = new Workbook();
    addSheet(workbook).embedImage(0, 0, png(), new Format().setAlign('center'));
    const xlsx = workbook.saveToBuffer();
    expect(embeddedImage(xlsx, 1, 'A1').file).toEqual(PNG);
    expect(readCellStyle(xlsx, 'A1').xf).toContain('<alignment horizontal="center"/>');
  });

  test('stores the alt text and the decorative setting', () => {
    const workbook = new Workbook();
    addSheet(workbook)
      .embedImage(0, 0, bitmap(1).setAltText('Tom & <Jerry>'))
      .embedImage(1, 0, bitmap(2).setAltText('Line').setDecorative(true));
    const xlsx = workbook.saveToBuffer();
    expect(embeddedImage(xlsx, 1, 'A1')).toMatchObject({
      origin: '5',
      text: 'Tom &amp; &lt;Jerry&gt;',
    });
    expect(embeddedImage(xlsx, 1, 'A2')).toMatchObject({ origin: '6', text: 'Line' });
    expect(readXlsxPart(xlsx, 'xl/richData/rdrichvaluestructure.xml')).toContain(
      '<k n="Text" t="s"/>',
    );
  });

  test('links the cell', () => {
    const workbook = new Workbook();
    addSheet(workbook)
      .embedImage(0, 0, png().setUrl('https://example.com/a'))
      .embedImage(1, 0, png().setUrl('internal:Sheet1!B2'));
    const xlsx = workbook.saveToBuffer();
    const sheet = readXlsxPart(xlsx, SHEET);
    expect(sheet).toContain(
      '<hyperlink ref="A1" r:id="rId1" display="https://example.com/a"/>' +
        '<hyperlink ref="A2" location="Sheet1!B2" display="Sheet1!B2"/>',
    );
    expect(relationships(xlsx, 'xl/worksheets/_rels/sheet1.xml.rels')).toEqual({
      rId1: 'https://example.com/a',
    });
  });

  test('links the cell to a place in a website or file', () => {
    const workbook = new Workbook();
    addSheet(workbook)
      .embedImage(0, 0, png().setUrl('https://example.com/#top'))
      .embedImage(1, 0, png().setUrl('file:///C:\\Book.xlsx#Sheet1!A1'));
    const xlsx = workbook.saveToBuffer();
    expect(readXlsxPart(xlsx, SHEET)).toContain(
      '<hyperlink ref="A1" r:id="rId1" location="top" display="https://example.com/ - top"/>' +
        '<hyperlink ref="A2" r:id="rId2" location="Sheet1!A1" display="C:\\Book.xlsx - Sheet1!A1"/>',
    );
    expect(relationships(xlsx, 'xl/worksheets/_rels/sheet1.xml.rels')).toEqual({
      rId1: 'https://example.com/',
      rId2: 'file:///C:\\Book.xlsx',
    });
  });

  test('keeps the description of every copy of a file', () => {
    const workbook = new Workbook();
    addSheet(workbook)
      .embedImage(0, 0, png().setAltText('First'))
      .embedImage(1, 0, png().setAltText('Second'))
      .embedImage(2, 0, png())
      .embedImage(3, 0, png().setAltText('First').setDecorative(true))
      .embedImage(4, 0, Image.fromBuffer(PNG).setAltText('First'));
    addSheet(workbook).embedImage(0, 0, png().setAltText('Third'));
    const xlsx = workbook.saveToBuffer();

    const described = (sheet, cell) => {
      const { origin, text, file } = embeddedImage(xlsx, sheet, cell);
      expect(file).toEqual(PNG);
      return [origin, text];
    };
    expect(described(1, 'A1')).toEqual(['5', 'First']);
    expect(described(1, 'A2')).toEqual(['5', 'Second']);
    expect(described(1, 'A3')).toEqual(['5', undefined]);
    expect(described(1, 'A4')).toEqual(['6', 'First']);
    expect(described(1, 'A5')).toEqual(['5', 'First']);
    expect(described(2, 'A1')).toEqual(['5', 'Third']);
    expect(embeddedFiles(xlsx)).toBe(1);
  });

  test('rejects cells outside the worksheet', () => {
    const workbook = new Workbook();
    const worksheet = addSheet(workbook);
    expect(() => worksheet.embedImage(1_048_576, 0, png())).toThrow(LIMITS);
    expect(() => worksheet.embedImage(0, 16_384, png(), new Format())).toThrow(LIMITS);
  });
});

describe('embedImage', () => {
  test('shares a file between worksheets of different memory modes', () => {
    const workbook = new Workbook();
    for (const [, addSheet] of memoryModes) {
      addSheet(workbook).embedImage(0, 0, bitmap(1)).embedImage(0, 1, png());
    }
    const xlsx = workbook.saveToBuffer();
    for (const sheet of [1, 2, 3]) {
      expect(embeddedImage(xlsx, sheet, 'A1').file).toEqual(bmp(4, 2, 1));
      expect(embeddedImage(xlsx, sheet, 'B1').file).toEqual(PNG);
    }
    expect(embeddedFiles(xlsx)).toBe(2);
  });

  test('writes the same images when the workbook is saved again', () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet().embedImage(0, 0, png());
    workbook.saveToBuffer();
    worksheet.embedImage(1, 0, bitmap(1));
    const xlsx = workbook.saveToBuffer();
    expect(embeddedImage(xlsx, 1, 'A1').file).toEqual(PNG);
    expect(embeddedImage(xlsx, 1, 'A2').file).toEqual(bmp(4, 2, 1));
    expect(embeddedFiles(xlsx)).toBe(2);
  });

  test('ignores the size and the object movement of the image', () => {
    const [plain, changed] = [
      png(),
      png().setWidth(300).setScaleHeight(2).setObjectMovement('none'),
    ].map((image) =>
      readXlsxPart(
        save((worksheet) => worksheet.embedImage(0, 0, image)),
        SHEET,
      ),
    );
    expect(changed).toBe(plain);
  });

  test('is not possible on a chartsheet', () => {
    const workbook = new Workbook();
    const chartsheet = workbook.addChartsheet();
    // The public class of a chartsheet has no embedImage().
    expect(() => chartsheet._native.embedImage(0, 0, png()._native, null)).toThrow(
      "can't be added to a chartsheet",
    );
  });

  test('keeps the alt text when a longer one is ignored', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .embedImage(0, 0, png().setAltText('Logo'))
      .embedImage(1, 0, png().setAltText('Logo').setAltText('a'.repeat(256)));
    expect(embeddedImage(workbook.saveToBuffer(), 1, 'A2').text).toBe('Logo');
  });
});

describe('insertBackgroundImage', () => {
  test.each(memoryModes)('sets the background in %s mode', (_mode, addSheet) => {
    const workbook = new Workbook();
    addSheet(workbook).write(0, 0, 'text').insertBackgroundImage(bitmap(1));
    addSheet(workbook).insertBackgroundImage(png()).insertBackgroundImage(Image.fromBuffer(PNG));
    const xlsx = workbook.saveToBuffer();
    expect(background(xlsx, 1)).toEqual(bmp(4, 2, 1));
    expect(background(xlsx, 2)).toEqual(PNG);
  });

  test('keeps its file apart from the other images of the worksheet', () => {
    const workbook = new Workbook();
    workbook
      .addWorksheet()
      .embedImage(0, 0, bitmap(1))
      .insertImage(3, 3, bitmap(2))
      .insertNote(0, 0, new Note('note'))
      .setHeader('&L&G')
      .setHeaderImage(bitmap(3), 'left')
      .insertBackgroundImage(png());
    const xlsx = workbook.saveToBuffer();
    expect(background(xlsx, 1)).toEqual(PNG);
    expect(embeddedImage(xlsx, 1, 'A1').file).toEqual(bmp(4, 2, 1));
    expect(media(xlsx, relationships(xlsx, 'xl/drawings/_rels/drawing1.xml.rels').rId1)).toEqual(
      bmp(4, 2, 2),
    );
    // The notes come first, in vmlDrawing1.
    expect(media(xlsx, relationships(xlsx, 'xl/drawings/_rels/vmlDrawing2.vml.rels').rId1)).toEqual(
      bmp(4, 2, 3),
    );
  });

  test('ignores the size, alt text, link and object movement of the image', () => {
    const [plain, changed] = [
      png(),
      png()
        .setWidth(300)
        .setAltText('Alt')
        .setUrl('https://example.com/')
        .setObjectMovement('none'),
    ].map((image) => save((worksheet) => worksheet.insertBackgroundImage(image)));
    for (const part of [SHEET, 'xl/worksheets/_rels/sheet1.xml.rels']) {
      expect(readXlsxPart(changed, part)).toBe(readXlsxPart(plain, part));
    }
  });
});

/** The images of the header and footer VML of the first worksheet, by position id. */
function headerFooterImages(xlsx) {
  const sheet = readXlsxPart(xlsx, SHEET);
  const legacy = /<legacyDrawingHF [^>]*>/.exec(sheet)[0];
  const sheetTargets = relationships(xlsx, 'xl/worksheets/_rels/sheet1.xml.rels');
  expect(sheetTargets[attribute(legacy, 'r:id')]).toBe('../drawings/vmlDrawing1.vml');

  const targets = relationships(xlsx, 'xl/drawings/_rels/vmlDrawing1.vml.rels');
  const shapes = [
    ...readXlsxPart(xlsx, VML).matchAll(
      /<v:shape id="(\w+)"[^>]* style="([^"]*)"><v:imagedata o:relid="(\w+)" o:title="([^"]*)"\/>/g,
    ),
  ];
  return Object.fromEntries(
    shapes.map(([, id, style, relation, title]) => [
      id,
      {
        file: media(xlsx, targets[relation]),
        size: /width:([\d.]+pt);height:([\d.]+pt)/.exec(style).slice(1),
        title,
      },
    ]),
  );
}

describe.each([
  ['header', 'H'],
  ['footer', 'F'],
])('Images in the %s', (name, suffix) => {
  /** Calls the text and image setters of the header or the footer. */
  const setText = (worksheet, text) =>
    name === 'header' ? worksheet.setHeader(text) : worksheet.setFooter(text);
  const setImage = (worksheet, image, position) =>
    name === 'header'
      ? worksheet.setHeaderImage(image, position)
      : worksheet.setFooterImage(image, position);

  test.each([
    ['left', '&L&[Picture]'],
    ['center', '&CText &G'],
    ['right', '&LA && B&R&"Arial,Bold"&12&&&[Picture]'],
  ])('sets an image in the %s section', (position, text) => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    setText(worksheet, text);
    if (name === 'header') worksheet.setHeaderImage(bitmap(1), position);
    else worksheet.setFooterImage(bitmap(1), position);

    const xlsx = workbook.saveToBuffer();
    expect(headerFooterImages(xlsx)).toEqual({
      [position[0].toUpperCase() + suffix]: {
        file: bmp(4, 2, 1),
        size: ['3pt', '1.5pt'],
        title: 'image',
      },
    });
    const element = name === 'header' ? 'oddHeader' : 'oddFooter';
    expect(readXlsxPart(xlsx, SHEET)).toMatch(new RegExp(`<${element}>[^<]*&amp;G</${element}>`));
  });

  test.each(memoryModes)('sets one image per section in %s mode', (_mode, addSheet) => {
    const workbook = new Workbook();
    const worksheet = setText(addSheet(workbook), '&L&G&C&G&R&G').write(0, 0, 'text');
    setImage(worksheet, bitmap(1), 'left');
    setImage(worksheet, png(), 'center');
    setImage(worksheet, bitmap(1).setWidth(40).setHeight(40), 'right');
    setImage(worksheet, bitmap(2), 'left');
    const images = headerFooterImages(workbook.saveToBuffer());
    expect(Object.keys(images)).toEqual([`L${suffix}`, `C${suffix}`, `R${suffix}`]);
    expect(images[`L${suffix}`].file).toEqual(bmp(4, 2, 2));
    expect(images[`C${suffix}`]).toMatchObject({ file: PNG, title: 'test-image' });
    expect(images[`R${suffix}`]).toMatchObject({ file: bmp(4, 2, 1), size: ['30pt', '30pt'] });
  });

  test.each([
    ['no text was set', undefined, 'left'],
    ['the placeholder is in another section', '&L&G', 'right'],
    ['the placeholder is before the first section', '&G', 'center'],
    ['the section has text only', '&CPage &P', 'center'],
    ['the section has the literal text "&G"', '&C&&G', 'center'],
  ])('rejects an image when %s', (_case, text, position) => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    if (text !== undefined) setText(worksheet, text);
    expect(thrown(() => setImage(worksheet, png(), position))).toEqual({
      code: 'InvalidArg',
      message: `The ${position} section of the ${name} has no picture placeholder: first set a text with '&${position[0].toUpperCase()}&[Picture]'`,
    });
    expect(() => readXlsxPart(workbook.saveToBuffer(), VML)).toThrow('Workbook has no part');
  });

  test('rejects a text that starts a section twice', () => {
    const worksheet = setText(new Workbook().addWorksheet(), '&L&G&LText');
    expect(thrown(() => setImage(worksheet, png(), 'left'))).toEqual({
      code: 'InvalidArg',
      message: expect.stringContaining(`Failed to set ${name} image`),
    });
  });

  test('rejects a later text without the placeholder and keeps the image', () => {
    const workbook = new Workbook();
    const worksheet = setText(workbook.addWorksheet(), '&L&G&RText');
    setImage(worksheet, png(), 'left');
    expect(thrown(() => setText(worksheet, '&LText&R&G'))).toEqual({
      code: 'InvalidArg',
      message: `The left section of the ${name} has an image: keep '&[Picture]' after '&L' in the text`,
    });
    // The rejected text is not used for the next image either.
    expect(() => setImage(worksheet, png(), 'right')).toThrow('no picture placeholder');

    setText(worksheet, '&LLogo &[Picture]&R&G');
    setImage(worksheet, bitmap(1), 'right');
    const images = headerFooterImages(workbook.saveToBuffer());
    expect(Object.keys(images)).toEqual([`L${suffix}`, `R${suffix}`]);
  });

  /** The parts of a worksheet that describe its image in the left section. */
  const imageParts = (image) => {
    const xlsx = save((worksheet) => setImage(setText(worksheet, '&L&G'), image, 'left'));
    return [VML, SHEET, 'xl/drawings/_rels/vmlDrawing1.vml.rels'].map((part) =>
      readXlsxPart(xlsx, part),
    );
  };

  test('ignores the alt text, link and object movement of the image', () => {
    expect(
      imageParts(
        png()
          .setAltText('Alt')
          .setDecorative(true)
          .setUrl('https://example.com/')
          .setObjectMovement('none'),
      ),
    ).toEqual(imageParts(png()));
  });

  test('rejects an unknown position', () => {
    const worksheet = setText(new Workbook().addWorksheet(), '&L&G');
    expect(thrown(() => setImage(worksheet, png(), 'middle'))).toEqual({
      code: 'InvalidArg',
      message: "Invalid image position: middle. Use 'left', 'center' or 'right'",
    });
  });
});

test('The header and the footer keep their images apart', () => {
  const workbook = new Workbook();
  workbook
    .addWorksheet()
    .setHeader('&L&G')
    .setFooter('&L&G&R&G')
    .setHeaderImage(png(), 'left')
    .setFooterImage(bitmap(1), 'left')
    .setFooterImage(png(), 'right');
  const images = headerFooterImages(workbook.saveToBuffer());
  expect(images.LH.file).toEqual(PNG);
  expect(images.LF.file).toEqual(bmp(4, 2, 1));
  expect(images.RF.file).toEqual(PNG);
});
