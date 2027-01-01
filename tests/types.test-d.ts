// Type-level contract of the public API, enforced by `npm run typecheck`.
import { expectTypeOf } from 'vitest';
import {
  type CellValue,
  Chart,
  type ChartAxis,
  type ChartAxisCrossing,
  ChartDataLabel,
  type ChartDataLabelPosition,
  ChartDataTable,
  ChartErrorBars,
  type ChartErrorBarsDirection,
  type ChartErrorBarsType,
  ChartFont,
  ChartFormat,
  type ChartFormatLike,
  ChartGradientFill,
  ChartGradientStop,
  ChartLayout,
  type ChartLegend,
  type ChartLegendPosition,
  ChartLine,
  ChartMarker,
  ChartPatternFill,
  type ChartPatternFillType,
  ChartPoint,
  ChartSeries,
  ChartSolidFill,
  type ChartTitle,
  ChartTrendline,
  type ChartTrendlineType,
  type Chartsheet,
  type Color,
  type ConditionalFormat,
  ConditionalFormat2ColorScale,
  ConditionalFormatCell,
  ConditionalFormatCustomIcon,
  ConditionalFormatDataBar,
  type ConditionalFormatIconSet,
  DataValidation,
  DocProperties,
  type EmptyCells,
  FilterCondition,
  Format,
  Formula,
  type HeaderImagePosition,
  Image,
  Note,
  type ObjectMovement,
  PivotTable,
  type PivotTableFunction,
  type PivotTableLayout,
  type PivotTableStyle,
  PivotTableValueField,
  RichText,
  Shape,
  ShapeFont,
  ShapeFormat,
  ShapeGradientFill,
  ShapeGradientStop,
  ShapeLine,
  ShapePatternFill,
  type ShapePatternFillType,
  ShapeSolidFill,
  ShapeText,
  Sparkline,
  Table,
  TableColumn,
  type UnprotectRangeOptions,
  Url,
  Workbook,
  Worksheet,
  cellAutofitWidth,
  checkName,
  checkSheetName,
  columnNameToNumber,
  rowColToCell,
  rustMemoryStats,
  worksheetRangeAbsolute,
} from '@nazarkalytiuk/rusc-xlsx';

const format = new Format();
const worksheet = new Workbook().addWorksheet();

expectTypeOf(worksheet).toEqualTypeOf<Worksheet>();
expectTypeOf(format.setBold().setItalic()).toEqualTypeOf<Format>();

// Allocator diagnostics are a [currentBytes, peakBytes] pair.
expectTypeOf(rustMemoryStats).returns.toEqualTypeOf<[number, number]>();

// Every Worksheet method but the name reader returns the worksheet, as `this`: a
// chain keeps the type it started with.
type WorksheetMethod = Exclude<
  {
    [Key in keyof Worksheet]: Worksheet[Key] extends (...args: never) => unknown ? Key : never;
  }[keyof Worksheet],
  'name'
>;
expectTypeOf(worksheet.name()).toEqualTypeOf<string>();
expectTypeOf<ReturnType<Worksheet[WorksheetMethod]>>().toEqualTypeOf<Worksheet>();
expectTypeOf(worksheet.setScreenGridlines(false).write(0, 0, 'a')).toEqualTypeOf<Worksheet>();
type LabeledWorksheet = Worksheet & { readonly label: string };
declare const labeled: LabeledWorksheet;
expectTypeOf(labeled.write(0, 0, 'a').setZoom(150)).toEqualTypeOf<LabeledWorksheet>();

// Background saves mirror the synchronous ones.
expectTypeOf(new Workbook().saveAsync).toEqualTypeOf<(filename: string) => Promise<void>>();
expectTypeOf(new Workbook().saveToBufferAsync).toEqualTypeOf<() => Promise<Buffer>>();

// Cell values include Dates.
expectTypeOf(worksheet.write).toBeCallableWith(0, 0, new Date());
expectTypeOf(worksheet.writeRow).toBeCallableWith(0, 0, ['a', 1, true, new Date(), null]);
expectTypeOf<CellValue>().toEqualTypeOf<string | number | boolean | Date | null | undefined>();

expectTypeOf(worksheet.writeColumn).toBeCallableWith(0, 0, ['a', 1, true, new Date(), null]);
expectTypeOf(worksheet.writeColumnMatrix).toBeCallableWith(0, 0, [['a'], [1, null]], format);

// An unprotected range may have a name, a password, both or neither.
expectTypeOf(worksheet.unprotectRange).toBeCallableWith(0, 0, 1, 1);
expectTypeOf(worksheet.unprotectRange).toBeCallableWith(0, 0, 1, 1, { password: 'secret' });
expectTypeOf<UnprotectRangeOptions>().toEqualTypeOf<{ name?: string; password?: string }>();

// Header and footer images are set in one of three sections.
expectTypeOf<HeaderImagePosition>().toEqualTypeOf<'left' | 'center' | 'right'>();
expectTypeOf(worksheet.setHeaderImage).parameters.toEqualTypeOf<[Image, HeaderImagePosition]>();
expectTypeOf(worksheet.setFooterImage).parameters.toEqualTypeOf<[Image, HeaderImagePosition]>();
expectTypeOf(worksheet.embedImage).toBeCallableWith(0, 0, new Image('logo.png'), format);
expectTypeOf<Image['width' | 'height' | 'widthDpi' | 'heightDpi']>().toEqualTypeOf<() => number>();

// Formula writers take a Formula or a formula string.
expectTypeOf(worksheet.writeFormula).toBeCallableWith(0, 0, '=A1+B1');
expectTypeOf(worksheet.writeFormula).toBeCallableWith(0, 0, new Formula('=A1+B1'), format);
expectTypeOf(worksheet.writeArrayFormula).toBeCallableWith(0, 0, 1, 0, '=A1:A2*2');
expectTypeOf(worksheet.writeDynamicFormula).toBeCallableWith(0, 0, '=SORT(A1:A2)');

// Rich text segments may omit their format.
expectTypeOf(new RichText().addSegment('plain')).toEqualTypeOf<RichText>();

// Shapes only come from factories: `new Shape()` has no native handle.
expectTypeOf(Shape.textbox()).toEqualTypeOf<Shape>();
expectTypeOf<typeof Shape>().not.toExtend<abstract new (...args: never) => unknown>();

// Theme colors are colors of cell formats and worksheet tabs, but not of
// notes or conditional formats, which store colors as RGB.
expectTypeOf<'theme:4:2'>().toExtend<Color>();
expectTypeOf(format.setBackgroundColor('theme:4:2').setBorder('hair')).toEqualTypeOf<Format>();
expectTypeOf(worksheet.setTabColor).toBeCallableWith('theme:5:3');
// @ts-expect-error -- notes take a named color or a hex code
new Note('note').setBackgroundColor('theme:4:2');
// @ts-expect-error -- conditional formats take a named color or a hex code
worksheet.addConditionalFormatDataBar(0, 0, 9, 0, 'theme:4:0');

// New validation and note methods chain like their siblings.
expectTypeOf(
  new DataValidation().allowTextLength('lessThanOrEqual', 40),
).toEqualTypeOf<DataValidation>();
expectTypeOf(new Note('note').setFontName('Arial').setFontSize(10)).toEqualTypeOf<Note>();

// Shape formatting setters chain, and the shape setters take each kind.
const shapeFormat = new ShapeFormat()
  .setSolidFill(new ShapeSolidFill().setColor('theme:4:1').setTransparency(20))
  .setLine(new ShapeLine().setColor('#000000').setWidth(0.75).setDashType('dash'));
expectTypeOf(shapeFormat).toEqualTypeOf<ShapeFormat>();
expectTypeOf(
  new ShapePatternFill().setPattern('dotted20Percent').setForegroundColor('gray'),
).toEqualTypeOf<ShapePatternFill>();
expectTypeOf(
  new ShapeFont().setName('Arial').setSize(8).setBold().setStrikethrough().setColor('red'),
).toEqualTypeOf<ShapeFont>();
expectTypeOf(
  new ShapeText().setHorizontalAlignment('center').setDirection('rotate270'),
).toEqualTypeOf<ShapeText>();
expectTypeOf(
  Shape.textbox().setFormat(shapeFormat).setFont(new ShapeFont()).setTextOptions(new ShapeText()),
).toEqualTypeOf<Shape>();
// @ts-expect-error -- shapes take a ShapeFormat, not a Format
Shape.textbox().setFormat(format);
// @ts-expect-error -- not a shape pattern
new ShapePatternFill().setPattern('dotted15Percent');
// @ts-expect-error -- shape text aligns with 'middle', not 'center'
new ShapeText().setVerticalAlignment('center');
// @ts-expect-error -- not a shape text direction
new ShapeText().setDirection('rotate180');

// Conditional formats chain, also through the setters they share.
const cellRule = new ConditionalFormatCell()
  .setMultiRange('A1:A5 C1:C5')
  .setStopIfTrue(true)
  .setFormat(format)
  .setRule('between', new Date(0), new Formula('=$B$1'));
expectTypeOf(cellRule).toEqualTypeOf<ConditionalFormatCell>();
expectTypeOf(
  new ConditionalFormatDataBar().setMinimum('lowest').setMaximum('percent', 90),
).toEqualTypeOf<ConditionalFormatDataBar>();
expectTypeOf(worksheet.addConditionalFormat(0, 0, 9, 0, cellRule)).toEqualTypeOf<Worksheet>();
expectTypeOf<ConditionalFormatIconSet>().toExtend<ConditionalFormat>();
expectTypeOf<ConditionalFormatCustomIcon>().not.toExtend<ConditionalFormat>();
// @ts-expect-error -- 'between' needs a minimum and a maximum
new ConditionalFormatCell().setRule('between', 1);
// @ts-expect-error -- 'equal' has one value
new ConditionalFormatCell().setRule('equal', 1, 2);
// @ts-expect-error -- a percentage is a number or a formula
new ConditionalFormat2ColorScale().setMinimum('percent', '50');
// @ts-expect-error -- color scales start at the lowest value by default, not by type
new ConditionalFormat2ColorScale().setMinimum('lowest');
// @ts-expect-error -- 'lowest' has no value
new ConditionalFormatDataBar().setMinimum('lowest', 1);
// @ts-expect-error -- 'highest' is a maximum
new ConditionalFormatDataBar().setMinimum('highest');
// @ts-expect-error -- Excel has no Stop If True for data bars
new ConditionalFormatDataBar().setStopIfTrue(true);
// @ts-expect-error -- a custom icon is a part of an icon set
worksheet.addConditionalFormat(0, 0, 9, 0, new ConditionalFormatCustomIcon());

// String-literal unions reject unknown values.
// @ts-expect-error -- not a calculation mode
new Workbook().setCalculationMode('sometimes');
// @ts-expect-error -- not a named color or a hex code
format.setFontColor('invalid-color');
// @ts-expect-error -- not a border style
format.setBorder('wavy');
// @ts-expect-error -- arrays are not cell values
worksheet.write(0, 0, []);
// A missing value leaves the cell empty.
worksheet.write(0, 0, null);
worksheet.write(0, 0, undefined, format);

// Filter conditions chain, and the criteria are a closed set.
const filter = new FilterCondition().addCustomFilter('greaterThan', 5).addCustomBooleanOr();
expectTypeOf(filter).toEqualTypeOf<FilterCondition>();
expectTypeOf(new FilterCondition().addListFilter('a').addListBlanksFilter()).toEqualTypeOf(filter);
expectTypeOf(worksheet.filterColumn).toBeCallableWith(0, filter);
// @ts-expect-error -- two conditions make a range
filter.addCustomFilter('between', 5);
// @ts-expect-error -- cells can't be filtered by a boolean
filter.addListFilter(true);

// Dates take the forms of `writeDatetime`; times have no date.
const validation = new DataValidation();
expectTypeOf(validation.allowDate('equal', new Date())).toEqualTypeOf<DataValidation>();
expectTypeOf(validation.allowDateBetween)
  .parameter(0)
  .toEqualTypeOf<Parameters<Worksheet['writeDatetime']>[2]>();
expectTypeOf(validation.allowTimeBetween).toBeCallableWith('09:00', { hour: 17, min: 30 });
expectTypeOf(validation.allowDateFormula).toBeCallableWith('lessThan', new Formula('=TODAY()'));
// @ts-expect-error -- a Date isn't a time of day
validation.allowTime('equal', new Date());
// @ts-expect-error -- two values have methods of their own
validation.allowDate('between', '2026-01-01');

// Links take a Url or a string, and cell values don't.
const url = new Url('https://example.com').setText('Example').setTip('Website');
expectTypeOf(url).toEqualTypeOf<Url>();
expectTypeOf(worksheet.writeUrl).toBeCallableWith(0, 0, url);
expectTypeOf(worksheet.writeUrl).toBeCallableWith(0, 0, 'https://example.com', format);
expectTypeOf(worksheet.writeUrlWithText).toBeCallableWith(0, 0, url, 'text');
expectTypeOf<Image['setUrl']>().toBeCallableWith(url);
expectTypeOf(url).not.toExtend<CellValue>();

// Utility functions; the checks return nothing.
expectTypeOf(rowColToCell(0, 0)).toEqualTypeOf<string>();
expectTypeOf(worksheetRangeAbsolute('Sheet1', 0, 0, 1, 1)).toEqualTypeOf<string>();
expectTypeOf(columnNameToNumber('A')).toEqualTypeOf<number>();
expectTypeOf(cellAutofitWidth('text')).toEqualTypeOf<number>();
expectTypeOf(checkName).returns.toEqualTypeOf<void>();
expectTypeOf(checkSheetName).returns.toEqualTypeOf<void>();

// Chart elements are reached through the chart, and their setters chain.
const chart = new Chart('column');
expectTypeOf(
  chart
    .title()
    .setName('Sales')
    .setFont(new ChartFont().setSize(18).unsetBold().setRotation(45).setRightToLeft(false))
    .setLayout(new ChartLayout().setOffset(0.1, 0.05))
    .setOverlay(true)
    .setHidden(),
).toEqualTypeOf<ChartTitle>();
chart.plotArea().setLayout(new ChartLayout().setDimensions(0.5, 0.5)).setFormat(new ChartFormat());

// The axes of a chart share a class.
expectTypeOf(chart.xAxis).returns.toEqualTypeOf<ChartAxis>();
expectTypeOf(chart.yAxis).returns.toEqualTypeOf<ChartAxis>();
expectTypeOf(chart.x2Axis).returns.toEqualTypeOf<ChartAxis>();
expectTypeOf(chart.y2Axis).returns.toEqualTypeOf<ChartAxis>();
expectTypeOf(
  chart
    .xAxis()
    .setName('Month')
    .setNameFont(new ChartFont())
    .setNameFormat(new ChartSolidFill())
    .setLabelLayout(new ChartLayout())
    .setDateAxis(true)
    .setMinDate('2026-01-01')
    .setMaxDate({ year: 2026, month: 6, day: 30 })
    .setMajorUnit(1)
    .setMajorUnitDateType('months')
    .setLabelPosition('low')
    .setMajorTickType('cross'),
).toEqualTypeOf<ChartAxis>();
// Only some crossings have a value.
expectTypeOf(chart.yAxis().setCrossing).parameters.toEqualTypeOf<ChartAxisCrossing>();
chart.xAxis().setCrossing('max').setCrossing('categoryNumber', 3).setCrossing('axisValue', 1.5);
// @ts-expect-error -- needs the number
chart.xAxis().setCrossing('categoryNumber');
// @ts-expect-error -- takes no value
chart.xAxis().setCrossing('min', 3);
// @ts-expect-error -- a date needs setMinDate()
chart.xAxis().setMin('2026-01-01');
// @ts-expect-error -- not a display unit
chart.yAxis().setDisplayUnitType('dozens');

// A chart element takes a whole format, or one line or fill.
expectTypeOf(chart.chartArea().setFormat).parameters.toEqualTypeOf<[ChartFormatLike]>();
expectTypeOf<ChartFormatLike>().toEqualTypeOf<
  ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill
>();
expectTypeOf<ChartPatternFillType>().toEqualTypeOf<ShapePatternFillType>();
new ChartFormat()
  .setGradientFill(
    new ChartGradientFill()
      .setType('path')
      .setGradientStops([new ChartGradientStop('theme:4:0', 0), new ChartGradientStop('red', 100)]),
  )
  .setBorder(new ChartLine().setDashType('longDash'));
// @ts-expect-error -- charts take a ChartFormat, not a Format
chart.chartArea().setFormat(format);
// @ts-expect-error -- not a gradient type
new ChartGradientFill().setType('conic');

expectTypeOf(
  chart
    .legend()
    .setPosition('topRight')
    .setLayout(new ChartLayout())
    .setFont(new ChartFont())
    .setFormat(new ChartLine())
    .setOverlay(false)
    .deleteEntries([0, 2])
    .setHidden(),
).toEqualTypeOf<ChartLegend>();
expectTypeOf(chart.legend().setPosition).parameters.toEqualTypeOf<[ChartLegendPosition]>();
// @ts-expect-error -- not a position
chart.legend().setPosition('center');

expectTypeOf(
  new Chart('doughnut')
    .setRotation(90)
    .setHoleSize(60)
    .setWidth(640)
    .setHeight(360)
    .setScaleWidth(1.5)
    .setScaleHeight(1.5)
    .setName('Share')
    .setAltText('Share of each region')
    .setDecorative(false)
    .setObjectMovement('moveOnly')
    .showEmptyCellsAs('zero')
    .showNaAsEmptyCell()
    .showHiddenData()
    .combine(new Chart('pie'))
    .validate(),
).toEqualTypeOf<Chart>();
new Chart('line')
  .setDataTable(new ChartDataTable().showLegendKeys(true).setFont(new ChartFont()))
  .setUpDownBars(true)
  .setUpBarFormat(new ChartSolidFill())
  .setDownBarFormat(new ChartFormat())
  .setHighLowLines(true)
  .setHighLowLinesFormat(new ChartLine())
  .setDropLines(true)
  .setDropLinesFormat(new ChartLine());
// Charts, images, buttons and shapes share the options.
expectTypeOf(chart.setObjectMovement).parameters.toEqualTypeOf<[ObjectMovement]>();
expectTypeOf<Shape['setObjectMovement']>().parameters.toEqualTypeOf<[ObjectMovement]>();
expectTypeOf(chart.showEmptyCellsAs).parameters.toEqualTypeOf<[EmptyCells]>();
// @ts-expect-error -- the name of the option is 'connected'
chart.showEmptyCellsAs('span');

// A series is a value of its own, and its setters chain.
const series = new ChartSeries()
  .setName('Sales')
  .setCategories('Sheet1!$A$2:$A$7')
  .setValues('Sheet1!$B$2:$B$7')
  .setFormat(new ChartLine().setColor('red'))
  .setMarker(new ChartMarker().setType('circle').setSize(8).setFormat(new ChartSolidFill()))
  .setPoints([new ChartPoint().setFormat(new ChartSolidFill())])
  .setPointColors(['red', 'theme:4:0'])
  .setDataLabel(new ChartDataLabel().showValue().setPosition('above').setSeparator('\n'))
  .setCustomDataLabels([new ChartDataLabel().toCustom().setValue('Start')])
  .setSecondaryAxis(true)
  .deleteFromLegend(true);
expectTypeOf(series).toEqualTypeOf<ChartSeries>();
expectTypeOf(chart.pushSeries(series)).toEqualTypeOf<Chart>();
expectTypeOf(new ChartDataLabel().setPosition).parameter(0).toEqualTypeOf<ChartDataLabelPosition>();
// Trendlines and error bars take only the values that their type has.
const trendline = new ChartTrendline()
  .setType('polynomial', 3)
  .setType('movingAverage', 2)
  .setType('linear')
  .setName('Trend')
  .setFormat(new ChartLine())
  .setLabelFormat(new ChartSolidFill())
  .setLabelFont(new ChartFont())
  .setForwardPeriod(1)
  .setBackwardPeriod(0.5)
  .setIntercept(0)
  .displayEquation(true)
  .displayRSquared(true)
  .deleteFromLegend(true);
expectTypeOf(trendline).toEqualTypeOf<ChartTrendline>();
expectTypeOf(trendline.setType).parameters.toEqualTypeOf<ChartTrendlineType>();
// @ts-expect-error -- a polynomial needs its order
trendline.setType('polynomial');
// @ts-expect-error -- a linear trendline has no value
trendline.setType('linear', 2);
const errorBars = new ChartErrorBars()
  .setType('standardError')
  .setType('fixedValue', 1)
  .setType('custom', 'Sheet1!$C$2:$C$7', 'Sheet1!$D$2:$D$7')
  .setDirection('plus')
  .setEndCap(false)
  .setFormat(new ChartLine());
expectTypeOf(errorBars).toEqualTypeOf<ChartErrorBars>();
expectTypeOf(errorBars.setType).parameters.toEqualTypeOf<ChartErrorBarsType>();
expectTypeOf(errorBars.setDirection).parameter(0).toEqualTypeOf<ChartErrorBarsDirection>();
// @ts-expect-error -- a percentage is a number
errorBars.setType('percentage', 'Sheet1!$C$2');
// @ts-expect-error -- custom error bars need both ranges
errorBars.setType('custom', 'Sheet1!$C$2:$C$7');
expectTypeOf(
  series.setTrendline(trendline).setXErrorBars(errorBars).setYErrorBars(errorBars),
).toEqualTypeOf<ChartSeries>();
// @ts-expect-error -- addSeries() takes options, and pushSeries() a ChartSeries
chart.addSeries(series);
// @ts-expect-error -- not a marker type
new ChartMarker().setType('dot');
// @ts-expect-error -- not a separator
new ChartDataLabel().setSeparator('-');

// A pivot table takes its source as a range or by position.
const valueField = new PivotTableValueField('Volume')
  .setFunction('countNumbers')
  .setCustomName('Sales')
  .setNumFormat('0');
expectTypeOf(valueField).toEqualTypeOf<PivotTableValueField>();
expectTypeOf(valueField.setFunction).parameters.toEqualTypeOf<[PivotTableFunction]>();
const pivotTable = new PivotTable()
  .setDataSource('Data!A1:D9')
  .setDataSource('Data', 0, 0, 8, 3)
  .setFieldNames(['Region', 'Item', 'Volume', 'Month'])
  .addRowField('Region')
  .addColumnField('Item')
  .addFilterField('Month')
  .addValueField(valueField)
  .setLayout('tabular')
  .setStyle('medium28')
  .setRowGrandTotals(false)
  .setColumnGrandTotals(false);
expectTypeOf(pivotTable).toEqualTypeOf<PivotTable>();
expectTypeOf(pivotTable.setLayout).parameters.toEqualTypeOf<[PivotTableLayout]>();
expectTypeOf(pivotTable.setStyle).parameters.toEqualTypeOf<[PivotTableStyle]>();
expectTypeOf<'none' | 'light1' | 'dark28'>().toExtend<PivotTableStyle>();
expectTypeOf(worksheet.addPivotTable(0, 0, pivotTable)).toEqualTypeOf<Worksheet>();
// @ts-expect-error -- the numbers end at 28
pivotTable.setStyle('dark29');
// @ts-expect-error -- a position has four numbers
pivotTable.setDataSource('Data', 0, 0, 8);
// @ts-expect-error -- a value field is an object, as it has settings
pivotTable.addValueField('Volume');

// A chartsheet has the sheet methods of a worksheet, but no cells.
const workbook = new Workbook();
const chartsheet = workbook.addChartsheet('Chart');
expectTypeOf(chartsheet).toEqualTypeOf<Chartsheet>();
expectTypeOf(
  chartsheet.insertChart(chart).setZoomToFit(true).setLandscape().setTabColor('default'),
).toEqualTypeOf<Chartsheet>();
// @ts-expect-error -- no cells
chartsheet.write(0, 0, 'a');
// @ts-expect-error -- only a chartsheet can be fitted
worksheet.setZoomToFit(true);
expectTypeOf(workbook.worksheets()).toEqualTypeOf<(Worksheet | Chartsheet)[]>();
for (const sheet of workbook.worksheets()) {
  if (sheet instanceof Worksheet) expectTypeOf(sheet).toEqualTypeOf<Worksheet>();
}
expectTypeOf(workbook.worksheetFromIndex(0)).toEqualTypeOf<Worksheet>();
expectTypeOf(workbook.worksheetFromName('Data')).toEqualTypeOf<Worksheet>();
expectTypeOf(workbook.chartsheetFromIndex(1)).toEqualTypeOf<Chartsheet>();
expectTypeOf(workbook.chartsheetFromName('Chart')).toEqualTypeOf<Chartsheet>();
// @ts-expect-error -- a name needs worksheetFromName()
workbook.worksheetFromIndex('Data');
expectTypeOf(workbook.addVbaProjectWithSignature).parameters.toEqualTypeOf<[string, string]>();
expectTypeOf(workbook.addCustomUi).parameters.toEqualTypeOf<[string]>();

// Cell colors can be reset, those of charts can't.
expectTypeOf(
  format
    .setFontColor('automatic')
    .setBackgroundColor('default')
    .setUnderline('none')
    .setBorder('none')
    .setPattern('none')
    .setAlign('general')
    .setNumFormatIndex(14)
    .merge(new Format()),
).toEqualTypeOf<Format>();
// @ts-expect-error -- a chart has no default color to reset to
new ChartSolidFill().setColor('default');

// Custom properties and the creation date.
const properties = new DocProperties()
  .setCreationDatetime(new Date())
  .setCreationDatetime('2026-01-25')
  .setCreationDatetime({ year: 2026, month: 1, day: 25 })
  .setCustomProperty('Text', 'a')
  .setCustomProperty('Number', 1.5)
  .setCustomProperty('Boolean', true)
  .setCustomProperty('Date', new Date());
expectTypeOf(properties).toEqualTypeOf<DocProperties>();
// @ts-expect-error -- not a property value
properties.setCustomProperty('Empty', null);

// Tables and sparklines.
const column = new TableColumn()
  .setTotalFunction('none')
  .setTotalFunction(new Formula('=SUM([Price])'))
  .setFormat(format)
  .setHeaderFormat(format);
expectTypeOf(new Table().setAutofilter(false).setColumns([column])).toEqualTypeOf<Table>();
// @ts-expect-error -- a formula is a Formula, not a string
column.setTotalFunction('=SUM([Price])');
expectTypeOf(
  new Sparkline()
    .setRange('Data', 0, 0, 0, 4)
    .setDateRange('A1:E1')
    .setDateRange('Data', 1, 0, 1, 4)
    .setColumnOrder(true),
).toEqualTypeOf<Sparkline>();
// @ts-expect-error -- a position has four numbers
new Sparkline().setRange('Data', 0, 0);

// Shapes.
const gradient = new ShapeGradientFill()
  .setType('radial')
  .setGradientStops([new ShapeGradientStop('red', 0), new ShapeGradientStop('theme:4:0', 100)]);
expectTypeOf(
  Shape.textbox()
    .setUrl(new Url('https://example.com'))
    .setTextLink('=Sheet1!$A$1')
    .setFormat(new ShapeFormat().setGradientFill(gradient)),
).toEqualTypeOf<Shape>();
