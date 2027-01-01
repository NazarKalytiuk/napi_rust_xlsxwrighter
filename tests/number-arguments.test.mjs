/**
 * Tests for the numbers that the public API takes: a number that Excel doesn't
 * have at that place is `InvalidArg`, and never changed, ignored or written.
 */

import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, test } from 'vitest';
import * as wrapper from '../wrapper.ts';
import { readXlsxPart } from './test-helpers.mjs';

const {
  Button,
  Chart,
  ChartErrorBars,
  ChartFont,
  ChartGradientFill,
  ChartGradientStop,
  ChartLayout,
  ChartLine,
  ChartMarker,
  ChartSeries,
  ChartSolidFill,
  ChartTrendline,
  ConditionalFormat2ColorScale,
  ConditionalFormat3ColorScale,
  ConditionalFormatBlank,
  ConditionalFormatCell,
  ConditionalFormatCustomIcon,
  ConditionalFormatDataBar,
  ConditionalFormatTop,
  DataValidation,
  DocProperties,
  FilterCondition,
  Format,
  Image,
  Note,
  PivotTable,
  PivotTableValueField,
  RichText,
  Shape,
  ShapeFont,
  ShapeGradientFill,
  ShapeGradientStop,
  ShapeLine,
  ShapeSolidFill,
  Sparkline,
  Table,
  Workbook,
  rowColToCell,
  rowColToCellAbsolute,
  cellRange,
  cellRangeAbsolute,
  worksheetRange,
  worksheetRangeAbsolute,
  columnNumberToName,
} = wrapper;

const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;
// The size of a worksheet with the default column width and row height.
const MAX_WIDTH = 16_384 * 64;
const MAX_HEIGHT = 1_048_576 * 20;
const NOT_FINITE = [Number.NaN, Infinity, -Infinity];

/** An argument with numbers: a valid value, others that are accepted, and wrong ones. */
class NumberArgument {
  constructor(valid, { accepts = [], rejects }) {
    Object.assign(this, { valid, accepts, rejects });
  }

  /** The argument with another valid value. */
  at(valid) {
    return new NumberArgument(valid, { accepts: [], rejects: this.rejects });
  }

  /** The argument inside of another value, such as an array. */
  in(wrap) {
    return new NumberArgument(wrap(this.valid), {
      accepts: this.accepts.map(wrap),
      rejects: this.rejects.map(wrap),
    });
  }
}

const wrongBeside = (min, max, step) =>
  [min - step, max + step, 2 ** 32, 2 ** 32 + min].filter((value) => value < min || value > max);
const whole = (min, max) =>
  new NumberArgument(min, {
    accepts: [max],
    rejects: [min + 0.5, max - 0.5, ...wrongBeside(min, max, 1), ...NOT_FINITE],
  });
const between = (min, max) =>
  new NumberArgument(min, {
    accepts: [max, (min + max) / 2],
    rejects: [...wrongBeside(min, max, 0.01), ...NOT_FINITE],
  });
const finite = new NumberArgument(1.5, { accepts: [-1.5, -0, 2 ** 32, 1e20], rejects: NOT_FINITE });
const positive = new NumberArgument(1.5, { accepts: [0.5, 100], rejects: [0, -1, ...NOT_FINITE] });
// -1 is documented: it leaves the margin as it is.
const margin = new NumberArgument(1.5, {
  accepts: [0, -0, -1],
  rejects: [-0.5, -1.5, -2, -(2 ** 32), ...NOT_FINITE],
});
const period = new NumberArgument(1.5, { accepts: [0, 100], rejects: [-1, ...NOT_FINITE] });
// NaN and infinite numbers in cells are documented: they are written as texts.
const cellValue = new NumberArgument(1, {
  accepts: [-0, 1.5, 2 ** 32, ...NOT_FINITE],
  rejects: [],
});

const date = { year: 2024, month: 1, day: 15 };
const datetime = new NumberArgument(date, {
  accepts: [0, 1.5, { ...date, hour: 23, min: 59, sec: 59.999 }],
  rejects: [
    ...NOT_FINITE,
    1e12,
    ...[2024.5, 1898, 10_000, 2 ** 32 + 2024, Number.NaN].map((year) => ({ ...date, year })),
    ...[0, 1.5, 13, 257, Number.NaN].map((month) => ({ ...date, month })),
    ...[0, 1.5, 32, 257, Number.NaN].map((day) => ({ ...date, day })),
    ...[-1, 1.5, 2 ** 32, Number.NaN].map((hour) => ({ ...date, hour })),
    ...[-1, 1.5, 61, 256, Number.NaN].map((min) => ({ ...date, min })),
    ...[-1, 60, Number.NaN, Infinity].map((sec) => ({ ...date, sec })),
  ],
});
const time = new NumberArgument(
  { hour: 9 },
  {
    accepts: [{ hour: 23, min: 59, sec: 59.999 }],
    rejects: [
      ...[-1, 1.5, 24, 2 ** 32, Number.NaN].map((hour) => ({ hour })),
      ...[-1, 1.5, 60, 2 ** 32, Number.NaN].map((min) => ({ hour: 1, min })),
      ...[-1, 60, Number.NaN, Infinity].map((sec) => ({ hour: 1, sec })),
    ],
  },
);

const row = whole(0, MAX_ROW);
const col = whole(0, MAX_COL);
const cell = [row, col];
const range = [row.at(1), col.at(1), row.at(3), col.at(3)];
const rows = [row.at(1), row.at(3)];
const cols = [col.at(1), col.at(3)];
const offsets = [whole(0, MAX_WIDTH), whole(0, MAX_HEIGHT)];
const int32 = whole(-(2 ** 31), 2 ** 31 - 1);
const textLength = whole(0, 2 ** 32 - 1);
const fontSize = between(1, 4000);
const lineWidth = between(0, 1584);
const transparency = whole(0, 100);
const gradientAngle = whole(0, 359);
const characterSet = whole(0, 127);
const pitchFamily = new NumberArgument(2, {
  accepts: [0, 82],
  rejects: [-1, 1.5, 3, 83, 2 ** 32, ...NOT_FINITE],
});

const sheet = () => new Workbook().addWorksheet();
const image = () => new Image(path.join(import.meta.dirname, 'test-image.png'));
const column = () => {
  const result = new Chart('column');
  result.addSeries({ values: 'Sheet1!$A$1:$A$3' });
  return result;
};
const sparkline = (cells) => new Sparkline().setRange(cells);
const pivotTable = () =>
  new PivotTable()
    .setDataSource('Data!A1:B3')
    .setFieldNames(['Region', 'Sales'])
    .addRowField('Region')
    .addValueField(new PivotTableValueField('Sales'));

/**
 * Every public method with a number among its arguments: how to get the object (for a
 * constructor or function: the call itself), and the arguments, of which those with a
 * number are a `NumberArgument`.
 */
const METHODS = {
  'Format.setFontSize': [() => new Format(), [positive]],
  'Format.setFontFamily': [() => new Format(), [whole(0, 14)]],
  'Format.setFontCharset': [() => new Format(), [whole(0, 255)]],
  'Format.setIndent': [() => new Format(), [whole(0, 15)]],
  'Format.setRotation': [
    () => new Format(),
    [
      new NumberArgument(45, {
        accepts: [-90, 90, 270, -0],
        rejects: [-91, 91, 269, 271, 1.5, 2 ** 32, 2 ** 32 + 45, ...NOT_FINITE],
      }),
    ],
  ],
  'Format.setNumFormatIndex': [
    () => new Format(),
    [
      new NumberArgument(0, {
        accepts: [22, 37, 49],
        rejects: [-1, 1.5, 23, 36, 50, 2 ** 32, ...NOT_FINITE],
      }),
    ],
  ],
  'Format.setReadingDirection': [() => new Format(), [whole(0, 2)]],

  'Note.setWidth': [() => new Note('text'), [whole(1, MAX_WIDTH)]],
  'Note.setHeight': [() => new Note('text'), [whole(1, MAX_HEIGHT)]],
  'Note.setFontSize': [() => new Note('text'), [positive]],

  'DataValidation.allowWholeNumber': [() => new DataValidation(), ['equal', int32]],
  'DataValidation.allowWholeNumberBetween': [() => new DataValidation(), [int32, int32]],
  'DataValidation.allowWholeNumberNotBetween': [() => new DataValidation(), [int32, int32]],
  'DataValidation.allowDecimalNumber': [() => new DataValidation(), ['equal', finite]],
  'DataValidation.allowDecimalNumberBetween': [() => new DataValidation(), [finite, finite]],
  'DataValidation.allowDecimalNumberNotBetween': [() => new DataValidation(), [finite, finite]],
  'DataValidation.allowDate': [() => new DataValidation(), ['equal', datetime]],
  'DataValidation.allowDateBetween': [() => new DataValidation(), [datetime, datetime]],
  'DataValidation.allowDateNotBetween': [() => new DataValidation(), [datetime, datetime]],
  'DataValidation.allowTime': [() => new DataValidation(), ['equal', time]],
  'DataValidation.allowTimeBetween': [() => new DataValidation(), [time, time]],
  'DataValidation.allowTimeNotBetween': [() => new DataValidation(), [time, time]],
  'DataValidation.allowTextLength': [() => new DataValidation(), ['equal', textLength]],
  'DataValidation.allowTextLengthBetween': [() => new DataValidation(), [textLength, textLength]],
  'DataValidation.allowTextLengthNotBetween': [
    () => new DataValidation(),
    [textLength, textLength],
  ],

  'FilterCondition.addListFilter': [() => new FilterCondition(), [finite]],
  'FilterCondition.addCustomFilter': [() => new FilterCondition(), ['equal', finite]],

  'ConditionalFormatCell.setRule': [() => new ConditionalFormatCell(), ['between', finite, finite]],
  'ConditionalFormatTop.setRule': [() => new ConditionalFormatTop(), ['top', whole(1, 1000)]],
  'ConditionalFormat2ColorScale.setMinimum': [
    () => new ConditionalFormat2ColorScale(),
    ['number', finite],
  ],
  'ConditionalFormat2ColorScale.setMaximum': [
    () => new ConditionalFormat2ColorScale(),
    ['percent', between(0, 100)],
  ],
  'ConditionalFormat3ColorScale.setMinimum': [
    () => new ConditionalFormat3ColorScale(),
    ['number', finite],
  ],
  'ConditionalFormat3ColorScale.setMidpoint': [
    () => new ConditionalFormat3ColorScale(),
    ['percentile', between(0, 100)],
  ],
  'ConditionalFormat3ColorScale.setMaximum': [
    () => new ConditionalFormat3ColorScale(),
    ['number', finite],
  ],
  'ConditionalFormatDataBar.setMinimum': [() => new ConditionalFormatDataBar(), ['number', finite]],
  'ConditionalFormatDataBar.setMaximum': [() => new ConditionalFormatDataBar(), ['number', finite]],
  'ConditionalFormatCustomIcon.setRule': [
    () => new ConditionalFormatCustomIcon(),
    ['number', finite],
  ],
  'ConditionalFormatCustomIcon.setIconType': [
    () => new ConditionalFormatCustomIcon(),
    ['threeArrows', whole(0, 2)],
  ],

  'Image.setWidth': [image, [whole(1, MAX_WIDTH)]],
  'Image.setHeight': [image, [whole(1, MAX_HEIGHT)]],
  'Image.setScaleWidth': [
    image,
    [
      new NumberArgument(1.5, {
        accepts: [0.01, 100],
        rejects: [0, -1, 2 ** 32, 1e300, ...NOT_FINITE],
      }),
    ],
  ],
  'Image.setScaleHeight': [
    image,
    [
      new NumberArgument(1.5, {
        accepts: [0.01, 100],
        rejects: [0, -1, 2 ** 32, 1e300, ...NOT_FINITE],
      }),
    ],
  ],
  'Image.setScaleToSize': [
    image,
    [
      new NumberArgument(100.5, {
        accepts: [0.5, MAX_WIDTH],
        rejects: [0, -1, MAX_WIDTH + 1, 2 ** 32, ...NOT_FINITE],
      }),
      new NumberArgument(100.5, {
        accepts: [0.5, MAX_HEIGHT],
        rejects: [0, -1, MAX_HEIGHT + 1, 2 ** 32, ...NOT_FINITE],
      }),
    ],
  ],

  'Sheet.setZoom': [sheet, [whole(10, 400)]],
  'Sheet.setPaperSize': [sheet, [whole(0, 255)]],
  'Sheet.setMargins': [sheet, [margin, margin, margin, margin, margin, margin]],
  'Sheet.setPrintFirstPageNumber': [sheet, [whole(0, 65_535)]],

  'Worksheet.write': [sheet, [...cell, cellValue]],
  'Worksheet.writeRow': [sheet, [...cell, cellValue.in((value) => [value])]],
  'Worksheet.writeRows': [sheet, [...cell, cellValue.in((value) => [[value]])]],
  'Worksheet.writeColumn': [sheet, [...cell, cellValue.in((value) => [value])]],
  'Worksheet.writeColumnMatrix': [sheet, [...cell, cellValue.in((value) => [[value]])]],
  'Worksheet.writeString': [sheet, [...cell, 'text']],
  'Worksheet.writeNumber': [sheet, [...cell, cellValue]],
  'Worksheet.writeBoolean': [sheet, [...cell, true]],
  'Worksheet.writeBlank': [sheet, [...cell, new Format()]],
  'Worksheet.writeDatetimeFromTimestamp': [
    sheet,
    [
      ...cell,
      new NumberArgument(0, {
        accepts: [1.5, -1.5, 2 ** 32],
        rejects: [1e12, -1e12, ...NOT_FINITE],
      }),
    ],
  ],
  'Worksheet.writeDatetimeFromYmd': [
    sheet,
    [...cell, whole(1899, 9999).at(2024), whole(1, 12), whole(1, 31)],
  ],
  'Worksheet.writeDatetimeFromYmdHms': [
    sheet,
    [
      ...cell,
      whole(1899, 9999).at(2024),
      whole(1, 12),
      whole(1, 31),
      whole(0, 65_535),
      whole(0, 60),
      between(0, 59.999),
    ],
  ],
  'Worksheet.writeDatetimeFromString': [sheet, [...cell, '2024-01-15']],
  'Worksheet.writeDatetime': [sheet, [...cell, datetime]],
  'Worksheet.writeWithFormat': [sheet, [...cell, cellValue, new Format()]],
  'Worksheet.writeFormula': [sheet, [...cell, '=A1']],
  'Worksheet.writeDynamicFormula': [sheet, [...cell, '=A1']],
  'Worksheet.writeArrayFormula': [sheet, [...range, '=A1']],
  'Worksheet.writeDynamicArrayFormula': [sheet, [...range, '=A1']],
  'Worksheet.setFormulaResult': [
    () => sheet().writeFormula(0, 0, '=A2'),
    [row.at(0), col.at(0), '1'],
  ],
  'Worksheet.writeUrl': [sheet, [...cell, 'https://example.com']],
  'Worksheet.writeUrlWithText': [sheet, [...cell, 'https://example.com', 'text']],
  'Worksheet.writeRichString': [sheet, [...cell, new RichText().addSegment('text')]],
  'Worksheet.writeRichStringWithFormat': [
    sheet,
    [...cell, new RichText().addSegment('text'), new Format()],
  ],
  'Worksheet.insertCheckbox': [sheet, [...cell, true]],

  'Worksheet.setColumnWidth': [sheet, [col, between(0, 255)]],
  'Worksheet.setColumnWidthPixels': [sheet, [col, whole(0, 1790)]],
  'Worksheet.setColumnRangeWidth': [sheet, [...cols, between(0, 255)]],
  'Worksheet.setColumnRangeWidthPixels': [sheet, [...cols, whole(0, 1790)]],
  'Worksheet.setColumnAutofitWidth': [sheet, [col, whole(0, 1797)]],
  'Worksheet.setColumnFormat': [sheet, [col, new Format()]],
  'Worksheet.setColumnRangeFormat': [sheet, [...cols, new Format()]],
  'Worksheet.setColumnHidden': [sheet, [col]],
  'Worksheet.setColumnRangeHidden': [sheet, cols],
  'Worksheet.setRowHeight': [sheet, [row, between(0, MAX_HEIGHT * 0.75)]],
  'Worksheet.setRowHeightPixels': [sheet, [row, whole(0, MAX_HEIGHT)]],
  'Worksheet.setDefaultRowHeight': [sheet, [between(0.375, MAX_HEIGHT * 0.75)]],
  'Worksheet.setDefaultRowHeightPixels': [sheet, [whole(1, MAX_HEIGHT)]],
  'Worksheet.setRowFormat': [sheet, [row, new Format()]],
  'Worksheet.setRowHidden': [sheet, [row]],
  'Worksheet.setRowUnhidden': [sheet, [row]],
  'Worksheet.groupRows': [sheet, rows],
  'Worksheet.groupRowsCollapsed': [sheet, rows],
  'Worksheet.groupColumns': [sheet, cols],
  'Worksheet.groupColumnsCollapsed': [sheet, cols],
  'Worksheet.setAutofitMaxRow': [sheet, [row]],
  'Worksheet.setAutofitMaxWidth': [sheet, [whole(0, 1790)]],

  'Worksheet.setCellFormat': [sheet, [...cell, new Format()]],
  'Worksheet.setRangeFormat': [sheet, [...range, new Format()]],
  'Worksheet.setRangeFormatWithBorder': [sheet, [...range, new Format(), new Format()]],
  'Worksheet.clearCell': [sheet, cell],
  'Worksheet.clearCellFormat': [sheet, cell],
  'Worksheet.ignoreError': [sheet, [...cell, 'formulaError']],
  'Worksheet.ignoreErrorRange': [sheet, [...range, 'formulaError']],
  'Worksheet.mergeRange': [sheet, [...range, 'text']],
  'Worksheet.mergeRangeWithFormat': [sheet, [...range, 'text', new Format()]],
  'Worksheet.addDataValidation': [
    sheet,
    [...range, new DataValidation().allowWholeNumber('equal', 1)],
  ],
  'Worksheet.autofilter': [sheet, range],
  'Worksheet.filterColumn': [
    () => sheet().autofilter(0, 0, 9, MAX_COL),
    [col, new FilterCondition().addListFilter(1)],
  ],
  'Worksheet.setFreezePanes': [sheet, cell],
  'Worksheet.setFreezePanesTopCell': [() => sheet().setFreezePanes(1, 1), [row.at(1), col.at(1)]],
  'Worksheet.setSelection': [sheet, cell.concat(cell)],
  'Worksheet.setTopLeftCell': [sheet, cell],
  'Worksheet.unprotectRange': [sheet, range],

  'Worksheet.addConditionalFormat': [sheet, [...range, new ConditionalFormatBlank()]],
  'Worksheet.addConditionalFormat2ColorScale': [sheet, [...range, 'red', 'blue']],
  'Worksheet.addConditionalFormat3ColorScale': [sheet, [...range, 'red', 'white', 'blue']],
  'Worksheet.addConditionalFormatDataBar': [sheet, [...range, 'red']],
  'Worksheet.addConditionalFormatCell': [sheet, [...range, 'equal', finite, new Format()]],
  'Worksheet.addConditionalFormatText': [sheet, [...range, 'contains', 'text', new Format()]],
  'Worksheet.addConditionalFormatAverage': [sheet, [...range, 'aboveAverage', new Format()]],
  'Worksheet.addConditionalFormatTop': [
    sheet,
    [...range, 'topPercent', whole(1, 100), new Format()],
  ],
  'Worksheet.addConditionalFormatDuplicate': [sheet, [...range, false, new Format()]],
  'Worksheet.addConditionalFormatBlank': [sheet, [...range, false, new Format()]],
  'Worksheet.addConditionalFormatError': [sheet, [...range, false, new Format()]],
  'Worksheet.addConditionalFormatDate': [sheet, [...range, 'today', new Format()]],
  'Worksheet.addConditionalFormatFormula': [sheet, [...range, '=A1', new Format()]],
  'Worksheet.addConditionalFormatIconSet': [sheet, [...range, 'threeArrows']],

  'Worksheet.setPrintArea': [sheet, range],
  'Worksheet.setPrintFitToPages': [sheet, [whole(0, 65_535), whole(0, 65_535)]],
  'Worksheet.setPrintScale': [sheet, [whole(10, 400)]],
  'Worksheet.setRepeatRows': [sheet, rows],
  'Worksheet.setRepeatColumns': [sheet, cols],
  'Worksheet.setPageBreaks': [sheet, [whole(1, MAX_ROW).in((value) => [value])]],
  'Worksheet.setVerticalPageBreaks': [sheet, [whole(1, MAX_COL).in((value) => [value])]],

  'Worksheet.insertNote': [sheet, [...cell, new Note('text')]],
  'Worksheet.insertChart': [sheet, [...cell, column()]],
  'Worksheet.insertChartWithOffset': [sheet, [...cell, column(), ...offsets]],
  'Worksheet.insertImage': [sheet, [...cell, image()]],
  'Worksheet.insertImageWithOffset': [sheet, [...cell, image(), ...offsets]],
  'Worksheet.insertImageFitToCell': [sheet, [...cell, image()]],
  'Worksheet.insertImageFitToCellCentered': [sheet, [...cell, image()]],
  'Worksheet.embedImage': [sheet, [...cell, image()]],
  'Worksheet.insertButton': [sheet, [...cell, new Button()]],
  'Worksheet.insertButtonWithOffset': [sheet, [...cell, new Button(), ...offsets]],
  'Worksheet.insertShape': [sheet, [...cell, Shape.textbox()]],
  'Worksheet.insertShapeWithOffset': [sheet, [...cell, Shape.textbox(), ...offsets]],
  'Worksheet.addTable': [sheet, [...range, new Table()]],
  // The last rows and columns have no space for the table itself.
  'Worksheet.addPivotTable': [sheet, [row.at(0), col.at(0), pivotTable()]],
  'Worksheet.addSparkline': [sheet, [...cell, sparkline('Sheet1!A1:E1')]],
  'Worksheet.addSparklineGroup': [
    sheet,
    [row.at(0), col.at(6), row.at(2), col.at(6), sparkline('Sheet1!A1:E3')],
  ],

  'Chart.setStyle': [column, [whole(1, 48)]],
  'Chart.setWidth': [column, [whole(1, MAX_WIDTH)]],
  'Chart.setHeight': [column, [whole(1, MAX_HEIGHT)]],
  'Chart.setScaleWidth': [column, [positive]],
  'Chart.setScaleHeight': [column, [positive]],
  'Chart.setRotation': [() => new Chart('pie'), [whole(0, 360)]],
  'Chart.setHoleSize': [() => new Chart('doughnut'), [whole(1, 90)]],
  'ChartLegend.deleteEntries': [
    () => column().legend(),
    [whole(0, 2 ** 31 - 1).in((value) => [value])],
  ],
  'ChartAxis.setCrossing': [() => column().xAxis(), ['categoryNumber', whole(1, 2 ** 31 - 1)]],
  'ChartAxis.setMax': [() => column().yAxis(), [finite]],
  'ChartAxis.setMin': [() => column().yAxis(), [finite]],
  'ChartAxis.setMaxDate': [() => column().xAxis().setDateAxis(true), [datetime]],
  'ChartAxis.setMinDate': [() => column().xAxis().setDateAxis(true), [datetime]],
  'ChartAxis.setMajorUnit': [() => column().yAxis(), [positive]],
  'ChartAxis.setMinorUnit': [() => column().yAxis(), [positive]],
  'ChartAxis.setLabelInterval': [() => column().xAxis(), [whole(1, 65_535)]],
  'ChartAxis.setTickInterval': [() => column().xAxis(), [whole(1, 65_535)]],
  'ChartAxis.setLogBase': [() => column().yAxis(), [whole(2, 1000)]],
  'ChartSeries.setOverlap': [() => new ChartSeries(), [whole(-100, 100)]],
  'ChartSeries.setGap': [() => new ChartSeries(), [whole(0, 500)]],
  'ChartTrendline.setType': [() => new ChartTrendline(), ['polynomial', whole(2, 6)]],
  'ChartTrendline.setForwardPeriod': [() => new ChartTrendline(), [period]],
  'ChartTrendline.setBackwardPeriod': [() => new ChartTrendline(), [period]],
  'ChartTrendline.setIntercept': [() => new ChartTrendline(), [finite]],
  'ChartErrorBars.setType': [() => new ChartErrorBars(), ['fixedValue', positive]],
  'ChartMarker.setSize': [() => new ChartMarker(), [whole(2, 72)]],
  'ChartLine.setWidth': [() => new ChartLine(), [lineWidth]],
  'ChartLine.setTransparency': [() => new ChartLine().setColor('red'), [transparency]],
  'ChartSolidFill.setTransparency': [() => new ChartSolidFill('red'), [transparency]],
  'ChartGradientStop.constructor': [
    (...args) => new ChartGradientStop(...args),
    ['red', transparency],
  ],
  'ChartGradientFill.setAngle': [() => new ChartGradientFill(), [gradientAngle]],
  'ChartFont.setSize': [() => new ChartFont(), [fontSize]],
  'ChartFont.setRotation': [
    () => new ChartFont(),
    [
      new NumberArgument(45, {
        accepts: [-90, 90, 270, 271],
        rejects: [-91, 91, 269, 272, 1.5, 2 ** 32, ...NOT_FINITE],
      }),
    ],
  ],
  'ChartFont.setPitchFamily': [() => new ChartFont(), [pitchFamily]],
  'ChartFont.setCharacterSet': [() => new ChartFont(), [characterSet]],
  'ChartLayout.setOffset': [() => new ChartLayout(), [between(0, 1), between(0, 1)]],
  'ChartLayout.setDimensions': [() => new ChartLayout(), [between(0.01, 1), between(0.01, 1)]],

  'Table.setStyle': [() => new Table(), [whole(0, 60)]],
  'PivotTable.setDataSource': [() => new PivotTable(), ['Data', ...range]],
  'Sparkline.setRange': [() => new Sparkline(), ['Data', ...range]],
  'Sparkline.setDateRange': [
    () => new Sparkline(),
    ['Data', row.at(1), col.at(1), row.at(1), col.at(3)],
  ],
  'Sparkline.setLineWeight': [() => new Sparkline(), [lineWidth]],
  'Sparkline.setCustomMax': [() => new Sparkline(), [finite]],
  'Sparkline.setCustomMin': [() => new Sparkline(), [finite]],
  'Sparkline.setStyle': [() => new Sparkline(), [whole(1, 36)]],
  'DocProperties.setCreationDatetime': [() => new DocProperties(), [datetime]],
  'DocProperties.setCustomProperty': [() => new DocProperties(), ['Name', finite]],

  'Button.setWidth': [() => new Button(), [whole(1, MAX_WIDTH)]],
  'Button.setHeight': [() => new Button(), [whole(1, MAX_HEIGHT)]],
  'ShapeLine.setWidth': [() => new ShapeLine(), [lineWidth]],
  'ShapeLine.setTransparency': [() => new ShapeLine(), [transparency]],
  'ShapeSolidFill.setTransparency': [() => new ShapeSolidFill('red'), [transparency]],
  'ShapeGradientStop.constructor': [
    (...args) => new ShapeGradientStop(...args),
    ['red', transparency],
  ],
  'ShapeGradientFill.setAngle': [() => new ShapeGradientFill(), [gradientAngle]],
  'ShapeFont.setSize': [() => new ShapeFont(), [fontSize]],
  'ShapeFont.setPitchFamily': [() => new ShapeFont(), [pitchFamily]],
  'ShapeFont.setCharacterSet': [() => new ShapeFont(), [characterSet]],
  'Shape.setWidth': [() => Shape.textbox(), [whole(5, MAX_WIDTH)]],
  'Shape.setHeight': [() => Shape.textbox(), [whole(5, MAX_HEIGHT)]],

  'Workbook.worksheetFromIndex': [() => sheets(), [whole(0, 2 ** 32 - 1).at(0)]],
  'Workbook.chartsheetFromIndex': [() => sheets(), [whole(0, 2 ** 32 - 1).at(1)]],
  'Workbook.setDefaultFormat': [
    () => new Workbook(),
    [
      new Format(),
      whole(1, MAX_HEIGHT),
      new NumberArgument(64, {
        accepts: [56, 72, 80, 88, 96, 104, 120, 128, 136],
        rejects: [0, -64, 64.5, 65, 2 ** 32 + 64, ...NOT_FINITE],
      }),
    ],
  ],
  'Workbook.setZipCompressionLevel': [() => new Workbook(), [whole(1, 9)]],
  'Workbook.setTabRatio': [() => new Workbook(), [whole(0, 100)]],

  rowColToCell: [rowColToCell, cell],
  rowColToCellAbsolute: [rowColToCellAbsolute, cell],
  cellRange: [cellRange, range],
  cellRangeAbsolute: [cellRangeAbsolute, range],
  worksheetRange: [worksheetRange, ['Sheet1', ...range]],
  worksheetRangeAbsolute: [worksheetRangeAbsolute, ['Sheet1', ...range]],
  columnNumberToName: [columnNumberToName, [col]],
};

function sheets() {
  const workbook = new Workbook();
  workbook.addWorksheet();
  workbook.addChartsheet();
  return workbook;
}

/** Calls a method of the table on a new object with one of the arguments replaced. */
function call(method, index, value) {
  const [create, args] = METHODS[method];
  const values = args.map((arg) => (arg instanceof NumberArgument ? arg.valid : arg));
  if (index !== undefined) values[index] = value;
  const [, name = 'constructor'] = method.split('.');
  return name === 'constructor' ? create(...values) : create()[name](...values);
}

const numberArguments = (method) =>
  METHODS[method][1].flatMap((arg, index) => (arg instanceof NumberArgument ? [[index, arg]] : []));

describe.each(Object.keys(METHODS))('%s', (method) => {
  test('takes valid numbers', () => {
    expect(() => call(method)).not.toThrow();
    for (const [index, { accepts }] of numberArguments(method)) {
      for (const value of accepts) {
        expect(() => call(method, index, value), `argument ${index}: ${value}`).not.toThrow();
      }
    }
  });

  test('rejects wrong numbers', () => {
    for (const [index, { rejects }] of numberArguments(method)) {
      for (const value of rejects) {
        const error = expect.objectContaining({
          code: 'InvalidArg',
        });
        expect(
          () => call(method, index, value),
          `argument ${index}: ${JSON.stringify(value) ?? value} (${value})`,
        ).toThrow(error);
      }
    }
  });
});

const declarations = (body) => body.map((statement) => statement.declaration ?? statement);

/** The public methods and functions of the package, with their arguments with numbers. */
async function methodsWithNumbers() {
  const { parseSync } = await import('oxc-parser');
  const parse = (file) => {
    const url = new URL(`../${file}`, import.meta.url);
    const { program, errors } = parseSync(file, fs.readFileSync(url, 'utf8'));
    expect(errors).toEqual([]);
    return program.body;
  };
  const source = parse('wrapper.ts');
  const named = new Map(
    declarations(source)
      .filter(({ type }) => type === 'TSTypeAliasDeclaration' || type === 'TSInterfaceDeclaration')
      .map((declaration) => [declaration.id.name, declaration.typeAnnotation ?? declaration.body]),
  );
  const hasNumber = (node, seen = []) => {
    if (node === null || typeof node !== 'object') return false;
    if (node.type === 'TSNumberKeyword') return true;
    // A text with a number in it, such as a theme color.
    if (node.type === 'TSTemplateLiteralType') return false;
    if (node.type === 'TSLiteralType') return typeof node.literal.value === 'number';
    const name = node.type === 'TSTypeReference' ? node.typeName.name : undefined;
    if (named.has(name) && !seen.includes(name) && hasNumber(named.get(name), [...seen, name])) {
      return true;
    }
    return Object.values(node).some((child) => hasNumber(child, seen));
  };
  const indexes = ({ params }) =>
    params
      .map((param, index) => ({ param, index, rest: param.type === 'RestElement' }))
      .filter(({ param }) => hasNumber(param.typeAnnotation ?? param.left?.typeAnnotation));

  const methods = [];
  for (const { type, id, body } of declarations(source)) {
    if (type !== 'ClassDeclaration') continue;
    for (const member of body.body) {
      if (!member.value?.params || (member.accessibility ?? 'public') !== 'public') continue;
      methods.push([`${id.name}.${member.key.name}`, indexes(member.value)]);
    }
  }
  const native = new Set(
    source
      .filter((statement) => statement.type === 'ExportNamedDeclaration' && statement.source)
      .flatMap(({ specifiers }) => specifiers.map(({ local }) => local.name)),
  );
  for (const declaration of [
    ...source.flatMap((statement) => statement.declaration ?? []),
    ...declarations(parse('index.d.ts')).filter(({ id }) => native.has(id?.name)),
  ]) {
    if (declaration.params) methods.push([declaration.id.name, indexes(declaration)]);
  }
  return methods.filter(([, found]) => found.length > 0);
}

// oxc-parser is a napi-rs package too, so it can't be loaded in the tests of the WebAssembly build.
test.skipIf(process.env.NAPI_RS_WASI_FLAVOR)(
  'the table has every argument with a number of the public API',
  async () => {
    const methods = await methodsWithNumbers();
    expect(methods.length).toBeGreaterThan(200);
    const missing = methods.flatMap(([method, indexes]) => {
      const checked = METHODS[method] ? numberArguments(method).map(([index]) => index) : [];
      return indexes
        .filter(({ index, rest }) => !checked.some((at) => at === index || (rest && at > index)))
        .map(({ index }) => `${method}: argument ${index}`);
    });
    expect(missing).toEqual([]);
  },
);

const save = (fill, part = 'xl/worksheets/sheet1.xml') => {
  const workbook = new Workbook();
  fill(workbook.addWorksheet(), workbook);
  return readXlsxPart(workbook.saveToBuffer(), part);
};

describe('The largest numbers', () => {
  test.each([
    [
      'the last cell',
      (ws) => ws.writeNumber(MAX_ROW, MAX_COL, 1),
      '<c r="XFD1048576"><v>1.0</v></c>',
    ],
    ['negative zero as a cell', (ws) => ws.writeNumber(-0, -0, 1), '<c r="A1"><v>1.0</v></c>'],
    [
      'the last column',
      (ws) => ws.setColumnWidth(MAX_COL, 255),
      '<col min="16384" max="16384" width="255.7109375"',
    ],
    ['the last row', (ws) => ws.setRowHeight(MAX_ROW, 409.5), '<row r="1048576" ht="409.5"'],
    ['the whole worksheet', (ws) => ws.setPrintArea(0, 0, MAX_ROW, MAX_COL), '<sheetData/>'],
    ['the zoom', (ws) => ws.setZoom(400), 'zoomScale="400"'],
    ['the print scale', (ws) => ws.setPrintScale(400), 'scale="400"'],
    ['the paper size', (ws) => ws.setPaperSize(255), 'paperSize="255"'],
    [
      'the first page number',
      (ws) => ws.setPrintFirstPageNumber(65_535),
      'firstPageNumber="65535"',
    ],
    [
      'whole numbers of a data validation',
      (ws) =>
        ws.addDataValidation(
          0,
          0,
          0,
          0,
          new DataValidation().allowWholeNumberBetween(-(2 ** 31), 2 ** 31 - 1),
        ),
      '<formula1>-2147483648</formula1><formula2>2147483647</formula2>',
    ],
  ])('%s', (_name, fill, xml) => {
    expect(save(fill)).toContain(xml);
  });

  test('an offset of the whole worksheet ends in its last cell', () => {
    const drawing = save(
      (ws) => ws.insertShapeWithOffset(0, 0, Shape.textbox(), MAX_WIDTH - 1, MAX_HEIGHT - 1),
      'xl/drawings/drawing1.xml',
    );
    expect(drawing).toContain('<xdr:from><xdr:col>16383</xdr:col>');
    expect(drawing).toContain('<xdr:row>1048575</xdr:row>');
  });

  // Images of these sizes took forever to save when their scale was infinite.
  test('an image as large as the worksheet is saved', () => {
    const drawing = save(
      (ws) => ws.insertImage(0, 0, image().setScaleToSize(MAX_WIDTH, MAX_HEIGHT, false)),
      'xl/drawings/drawing1.xml',
    );
    expect(drawing).toContain('<xdr:to><xdr:col>16384</xdr:col>');
  });
});

describe('Ranges', () => {
  const ordered = Object.keys(METHODS).filter(
    (method) =>
      METHODS[method][1].filter(
        (arg) => range.includes(arg) || rows.includes(arg) || cols.includes(arg),
      ).length > 1,
  );

  test.each(ordered)('%s rejects a last row or column before the first', (method) => {
    const first = METHODS[method][1].findIndex((arg) => arg instanceof NumberArgument);
    expect(() => call(method, first, 4)).toThrow(
      expect.objectContaining({
        code: 'InvalidArg',
        message: expect.stringContaining('must not be after the last ones'),
      }),
    );
  });

  test('setSelection takes the corners in any order', () => {
    expect(() => sheet().setSelection(5, 5, 1, 1)).not.toThrow();
  });
});

describe('Numbers that may be left out', () => {
  test.each([undefined, null])('the time of a datetime can be %s', (none) => {
    const workbook = new Workbook();
    workbook.addWorksheet().writeDatetime(0, 0, { ...date, hour: none, min: none, sec: none });
    expect(readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml')).toContain(
      '<v>45306.0</v>',
    );
  });
});

test('the margin -1 keeps the one that the worksheet has', () => {
  const workbook = new Workbook();
  workbook.addWorksheet().setMargins(1, -1, 1, -1, 0.3, 0.3);
  expect(readXlsxPart(workbook.saveToBuffer(), 'xl/worksheets/sheet1.xml')).toContain(
    '<pageMargins left="1" right="0.7" top="1" bottom="0.75" header="0.3" footer="0.3"/>',
  );
});

test('errors name the argument, its limits and the value', () => {
  expect(() => sheet().writeNumber(0, 2 ** 32, 1)).toThrow(
    'The column must be a whole number from 0 to 16383, got 4294967296',
  );
  expect(() => image().setScaleWidth(Infinity)).toThrow(/scale.*got inf/i);
});
