// Fluent, chainable JavaScript API over the native bindings in ./index.js. This
// file lists what the package exports; the code is in ./wrapper.
//
// tsdown compiles it into the published wrapper.js and wrapper.d.ts, and into
// wrapper.browser.mjs, the browser entry, which loads the WebAssembly build
// through ./browser.js instead of ./index.js.

export type {
  RgbColor,
  ThemeColor,
  Color,
  DatetimeValue,
  ObjectMovement,
  EmptyCells,
} from './wrapper/types.ts';
export {
  type CellColor,
  type HorizontalAlign,
  type VerticalAlign,
  type BorderStyle,
  type UnderlineStyle,
  type FillPattern,
  type FontScheme,
  Format,
} from './wrapper/format.ts';
export { Note } from './wrapper/note.ts';
export { Formula } from './wrapper/formula.ts';
export { Url } from './wrapper/url.ts';
export { RichText } from './wrapper/rich-text.ts';
export {
  type ValidationRule,
  type ValidationErrorStyle,
  type TimeValue,
  DataValidation,
} from './wrapper/data-validation.ts';
export { type FilterCriteria, FilterCondition } from './wrapper/filter.ts';
export {
  type ConditionalFormatValue,
  type ConditionalFormatCellRule,
  type ConditionalFormatCellRangeRule,
  type ConditionalFormatTextRule,
  type ConditionalFormatTopRule,
  type ConditionalFormatAverageRule,
  type ConditionalFormatDateRule,
  type ConditionalFormatIconType,
  type ConditionalFormatLimit,
  type ConditionalFormatDataBarDirection,
  type ConditionalFormatDataBarAxisPosition,
  ConditionalFormatCell,
  ConditionalFormatText,
  ConditionalFormatTop,
  ConditionalFormatAverage,
  ConditionalFormatDate,
  ConditionalFormatFormula,
  ConditionalFormatBlank,
  ConditionalFormatError,
  ConditionalFormatDuplicate,
  ConditionalFormat2ColorScale,
  ConditionalFormat3ColorScale,
  ConditionalFormatDataBar,
  ConditionalFormatCustomIcon,
  ConditionalFormatIconSet,
  type ConditionalFormat,
} from './wrapper/conditional-format.ts';
export { ProtectionOptions, type UnprotectRangeOptions } from './wrapper/protection.ts';
export { Image } from './wrapper/image.ts';
export {
  type ChartLineDashType,
  type ChartPatternFillType,
  type ChartGradientFillType,
  type ChartFormatLike,
  ChartFormat,
  ChartLine,
  ChartSolidFill,
  ChartPatternFill,
  ChartGradientStop,
  ChartGradientFill,
  ChartFont,
  ChartLayout,
} from './wrapper/chart-format.ts';
export {
  type ChartLegendPosition,
  ChartLegend,
  ChartDataTable,
  ChartTitle,
  ChartArea,
  ChartPlotArea,
} from './wrapper/chart-elements.ts';
export {
  type ChartAxisCrossing,
  type ChartAxisDateUnitType,
  type ChartAxisDisplayUnitType,
  type ChartAxisLabelAlignment,
  type ChartAxisLabelPosition,
  type ChartAxisTickType,
  ChartAxis,
} from './wrapper/chart-axis.ts';
export {
  type ChartMarkerType,
  type ChartDataLabelPosition,
  type ChartDataLabelSeparator,
  ChartSeries,
  type ChartTrendlineType,
  ChartTrendline,
  type ChartErrorBarsType,
  type ChartErrorBarsDirection,
  ChartErrorBars,
  ChartMarker,
  ChartPoint,
  ChartDataLabel,
} from './wrapper/chart-series.ts';
export { type ChartType, type ChartSeriesOptions, Chart } from './wrapper/chart.ts';
export { Table, type TableTotalFunction, TableColumn } from './wrapper/table.ts';
export {
  type PivotTableFunction,
  type PivotTableLayout,
  type PivotTableStyle,
  PivotTableValueField,
  PivotTable,
} from './wrapper/pivot-table.ts';
export { Sparkline } from './wrapper/sparkline.ts';
export { Button } from './wrapper/button.ts';
export {
  type ShapeLineDashType,
  type ShapePatternFillType,
  type ShapeGradientFillType,
  type ShapeTextHorizontalAlignment,
  type ShapeTextVerticalAlignment,
  type ShapeTextDirection,
  ShapeFormat,
  ShapeLine,
  ShapeSolidFill,
  ShapePatternFill,
  ShapeGradientStop,
  ShapeGradientFill,
  ShapeFont,
  ShapeText,
  Shape,
} from './wrapper/shape.ts';
export { DocProperties } from './wrapper/properties.ts';
export type { HeaderImagePosition } from './wrapper/sheet.ts';
export { type CellValue, type IgnoreErrorType, Worksheet } from './wrapper/worksheet.ts';
export { Chartsheet } from './wrapper/chartsheet.ts';
export { type CalculationMode, Workbook } from './wrapper/workbook.ts';

// Native bindings for advanced use
export {
  RuscFormat,
  RuscNote,
  RuscFormula,
  RuscDataValidation,
  RuscFilterCondition,
  RuscChart,
  RuscChartDataLabel,
  RuscChartDataTable,
  RuscChartErrorBars,
  RuscChartFont,
  RuscChartFormat,
  RuscChartGradientFill,
  RuscChartGradientStop,
  RuscChartLayout,
  RuscChartLine,
  RuscChartMarker,
  RuscChartPatternFill,
  RuscChartPoint,
  RuscChartSeries,
  RuscChartSolidFill,
  RuscChartTrendline,
  RuscWorkbook,
  RuscWorksheet,
  RuscProtectionOptions,
  RuscRichText,
  RuscImage,
  RuscTable,
  RuscTableColumn,
  RuscPivotTable,
  RuscPivotTableValueField,
  RuscSparkline,
  RuscDocProperties,
  RuscButton,
  RuscShape,
  RuscShapeFormat,
  RuscShapeLine,
  RuscShapeSolidFill,
  RuscShapePatternFill,
  RuscShapeGradientFill,
  RuscShapeGradientStop,
  RuscShapeFont,
  RuscShapeText,
  RuscConditionalFormat2ColorScale,
  RuscConditionalFormat3ColorScale,
  RuscConditionalFormatAverage,
  RuscConditionalFormatBlank,
  RuscConditionalFormatCell,
  RuscConditionalFormatCustomIcon,
  RuscConditionalFormatDataBar,
  RuscConditionalFormatDate,
  RuscConditionalFormatDuplicate,
  RuscConditionalFormatError,
  RuscConditionalFormatFormula,
  RuscConditionalFormatIconSet,
  RuscConditionalFormatText,
  RuscConditionalFormatTop,
} from './wrapper/native.ts';
export type { RuscConditionalFormat, RuscFormulaData, RuscUrlData } from './wrapper/native.ts';

// Cell references, names and widths
export {
  cellAutofitWidth,
  cellRange,
  cellRangeAbsolute,
  checkName,
  checkSheetName,
  columnNameToNumber,
  columnNumberToName,
  quoteSheetName,
  rowColToCell,
  rowColToCellAbsolute,
  worksheetRange,
  worksheetRangeAbsolute,
} from './wrapper/native.ts';

// Rust allocator diagnostics
export { rustMemoryResetPeak, rustMemoryStats } from './wrapper/native.ts';
