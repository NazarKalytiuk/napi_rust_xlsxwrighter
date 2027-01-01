# rusc-xlsx

[![Test](https://github.com/NazarKalytiuk/napi_rust_xlsxwrighter/actions/workflows/CI.yml/badge.svg)](https://github.com/NazarKalytiuk/napi_rust_xlsxwrighter/actions/workflows/CI.yml)
[![npm version](https://img.shields.io/npm/v/@nazarkalytiuk/rusc-xlsx.svg)]([https://www.npmjs.com/package/rusc-xlsx](https://www.npmjs.com/package/@nazarkalytiuk/rusc-xlsx))
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

Fast, feature-complete Excel XLSX library for Node.js and browsers, powered by [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter) and NAPI-RS. In browsers it runs on WebAssembly; see [Browsers](#browsers-webassembly).

## Features

### Core Excel Features
- **Workbook & Worksheets**: Multiple sheets, naming, read-only mode
- **Data Types**: Strings, numbers, booleans, dates/times
- **Formatting**:
  - Font styling (bold, italic, underline, strikethrough, size, color, script)
  - Colors: named, `#RRGGBB`, or theme palette colors such as `'theme:4:2'` (formats and tab colors)
  - Alignment (horizontal, vertical, rotation, indent, wrap, shrink)
  - Borders (13 styles including hair, individual sides with colors, diagonal)
  - Fills (18 patterns, foreground/background colors)
  - Number formats (currency, percentage, dates, custom)
  - Checkboxes, and formats merged from two others
  - Cell protection (locked/unlocked, hidden formulas)
- **Layout**: Column widths, row heights, column/row formats, hidden rows and columns, merged cells
- **Outlines**: Grouped rows and columns, nested and collapsed
- **Formatting after writing**: Format cells and ranges (with an outside border) without rewriting their data
- **Formulas**: Standard, array, and dynamic formulas
- **Data Validation**: Dropdowns, number ranges, text length, custom rules with messages
- **Conditional Formatting**:
  - Color scales (2-color, 3-color) with limits by number, percent, percentile or formula
  - Data bars with limits, border, direction, axis and negative colors
  - Cell rules (greaterThan, lessThan, between, etc.)
  - Text rules (contains, beginsWith, endsWith)
  - Top/Bottom N values
  - Above/Below average, standard deviations
  - Duplicate/Unique values
  - Icon sets (20 types), custom icons and rules
  - Date-based rules (10 types)
  - Formula-based rules, blanks and errors
  - Several ranges in one rule, Stop If True
- **Charts**: 25 chart types (area, bar, column, line, pie, scatter, radar, stock), series with markers, points and data labels, axes with scales, units and gridlines, combined charts, legends and data tables, formatted titles and areas, gradients
- **Images**: PNG, JPG, GIF, BMP with scaling, positioning, and decorative mode; over cells, embedded in cells, in headers and footers, or as a background
- **Chartsheets**: Sheets that only have a chart
- **Tables**: Excel tables with custom columns, column formats, total rows, styles (60 styles)
- **Pivot Tables**: Row, column, filter and value fields, 11 functions, 3 layouts, 85 styles; Excel fills them when it opens the file
- **Sparklines**: Line, column, win/lose sparklines with 36 styles
- **Rich Text**: Multi-format strings within cells
- **Notes**: Cell comments with custom styling and fonts
- **Hyperlinks**: External URLs and internal sheet links
- **Page Setup**: Margins, orientation, paper size, headers/footers, print area, scaling
- **View Controls**: Autofilters, freeze panes, zoom, tab colors, screen gridlines, hide/show sheets

### Advanced Features
- **Named Ranges**: Global and worksheet-scoped named ranges
- **VBA Macros**: Add VBA projects from binary files, also signed ones, and ribbons from custom UI files
- **Form Controls**: Interactive buttons with macro assignments
- **Shapes**: Textboxes with solid, pattern or gradient fills, border lines, fonts, alignment, rotated text and links
- **Document Metadata**: Author, title, subject, company, manager, keywords, creation date, custom properties, etc.
- **Protection**: Worksheet protection with granular permissions
- **Memory Modes**: Constant and low memory modes for massive datasets

### Performance & Memory
- **Fast**: Native Rust performance via NAPI-RS
- **Memory Efficient**: Three memory modes:
  - **Standard**: Full features, optimized for typical datasets
  - **Constant Memory**: ~0.02 MB regardless of size (millions of rows)
  - **Low Memory**: Optimized for repeated strings
- **TypeScript**: Complete type definitions with IntelliSense support
- **Browsers**: The same API on WebAssembly, in the page or in a Web Worker

## Installation

```bash
npm install @nazarkalytiuk/rusc-xlsx
```

### Requirements

- Node.js >= 22.13
- Rust >= 1.95 (only when building from source)

## Quick Start

```javascript
import { Workbook, Format } from '@nazarkalytiuk/rusc-xlsx';
// CommonJS: const { Workbook, Format } = require('@nazarkalytiuk/rusc-xlsx');

// Create workbook and worksheet
const workbook = new Workbook();
const worksheet = workbook.addWorksheet('Sheet1');

// Write data with formatting
const headerFormat = new Format()
  .setBold()
  .setBackgroundColor('blue')
  .setFontColor('white');

worksheet.write(0, 0, 'Name', headerFormat);
worksheet.write(0, 1, 'Age', headerFormat);
worksheet.write(1, 0, 'Alice');
worksheet.write(1, 1, 30);

// Save file
workbook.save('output.xlsx');
```

### ES Modules and CommonJS

On Node.js the package is a CommonJS module that both `import` and `require()`
load, with the same classes, so objects can be shared between ESM and CommonJS
code. Use named imports: the browser build has no default export.

When you bundle a Node.js application, keep the package external and install it
next to the bundle, because bundlers can't inline its native `.node` addon:

- Rollup, Rolldown and esbuild: add `@nazarkalytiuk/rusc-xlsx` to `external`
- Vite: server builds (`vite build --ssr`) keep it external by default
- Next.js: add it to `serverExternalPackages`

## Browsers (WebAssembly)

Bundlers that follow the `browser` field of `package.json` (Vite, webpack,
esbuild, Rollup with `@rollup/plugin-node-resolve`) pick a browser build of
the same API. It runs on the WebAssembly package
`@nazarkalytiuk/rusc-xlsx-wasm32-wasip1`, which npm installs with the
library. Vite needs no configuration, in development or in production builds.

```javascript
import { Format, Workbook } from '@nazarkalytiuk/rusc-xlsx';

const workbook = new Workbook();
const worksheet = workbook.addWorksheet('Report');
worksheet.writeRow(0, 0, ['Name', 'Amount'], new Format().setBold());
worksheet.writeRow(1, 0, ['Alice', 42]);

const blob = new Blob([workbook.saveToBuffer()], {
  type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
});
const link = document.createElement('a');
link.href = URL.createObjectURL(blob);
link.download = 'report.xlsx';
link.click();
```

What differs from Node.js:

- Browsers have no file system: use `saveToBuffer()` instead of `save()` or
  `saveToStream()`, and `Image.fromBuffer(new Uint8Array(await response.arrayBuffer()))`
  instead of `new Image(path)`. Methods that take a path (`save`,
  `useCustomTheme`, `addVbaProject`, `addVbaProjectWithSignature`,
  `addCustomUi`, `setTempdir`) throw, and so do
  `addWorksheetWithConstantMemory()` and `addWorksheetWithLowMemory()`, which
  need temporary files; use the default mode.
- Constant and low memory modes may come to browsers later, with their temporary
  files in the [origin private file system](https://developer.mozilla.org/en-US/docs/Web/API/File_System_API/Origin_private_file_system)
  (OPFS). They would then work only in Web Workers, where OPFS allows
  synchronous file access. This isn't implemented yet.
- `saveToBuffer()` returns a `Buffer` from the
  [`buffer`](https://www.npmjs.com/package/buffer) package, a `Uint8Array`
  subclass with the Node.js `Buffer` methods.
- `saveToBufferAsync()` works, but this build has no threads, so it blocks the
  page like `saveToBuffer()`; use a Web Worker for large exports.
- WebAssembly can't recover from an unexpected failure (a panic) inside
  `rust_xlsxwriter`. `saveToBuffer()` then throws a `RuntimeError`, and the
  workbook can't be used any more. The promise of `saveToBufferAsync()` never
  settles; the `RuntimeError` is an uncaught error, which ends a Node.js
  process. Other workbooks still work, but each failure takes some memory, so
  reload the page or restart the worker.
- The module loads with top-level await, so the bundle must target browsers
  that support it (current Chrome, Edge, Firefox and Safari do, and so do
  Vite's default build targets).
- It runs on any page, without cross-origin isolation headers, and in Web
  Workers, which keeps a large export off the main thread.
- TypeScript: the declarations mention Node.js types (`Buffer`, `Writable`),
  so a browser project needs `@types/node` installed or `skipLibCheck: true`
  (the default in Vite's templates).

On Node.js the native addon is used. Where no prebuilt binary exists for the
platform, Node.js falls back to the same WebAssembly package automatically;
set `NAPI_RS_WASI_FLAVOR=wasm32-wasip1` to choose it on purpose. Use Node.js 24
or newer for that: on Node.js 22 the process crashes (SIGSEGV in `node:wasi`'s
`fd_write`) when the WebAssembly build writes a file, as `save()` and the
constant and low memory modes do.

## Memory Modes for Large Datasets

### Standard Mode (Default)

```javascript
const worksheet = workbook.addWorksheet('Sheet1');
```

- **Use when**: < 100,000 rows
- **Memory**: Scales with data size
- **Features**: Full Excel feature support

### Constant Memory Mode

```javascript
const worksheet = workbook.addWorksheetWithConstantMemory('Large');
```

- **Use when**: Millions of rows with memory constraints
- **Memory**: Constant ~0.02 MB (regardless of size!)
- **Limitations**: Sequential row writing only, no tables; group rows before writing them. To write columns, use one `writeColumnMatrix()` call instead of several `writeColumn()` calls. `setFormulaResult()` throws: use `Formula.setResult()`. `filterColumn()` throws unless you hide the rows yourself (see [Filters](#filters))

> **Important:** For large exports, use `save(filename)` or `await saveToStream(writable)` instead of `saveToBuffer()`. `saveToStream()` is temp-file-backed: it saves to the operating system's temporary directory, pipes the file into the writable, waits for completion, and removes the temporary file. It avoids buffering the entire XLSX file in JavaScript memory, but it does use temporary disk I/O.

**Example: 1 million rows**
```javascript
const workbook = new Workbook();
const worksheet = workbook.addWorksheetWithConstantMemory('Data');
worksheet.setDefaultRowHeight(15.001); // Set once instead of once per row

for (let row = 0; row < 1000000; row++) {
  worksheet.write(row, 0, `Row ${row}`);
  worksheet.write(row, 1, row * 100);
}

workbook.save('large.xlsx'); // Use save(), not saveToBuffer()
```

### Low Memory Mode

```javascript
const worksheet = workbook.addWorksheetWithLowMemory('Sales');
```

- **Use when**: Large datasets with repeated strings
- **Memory**: Scales with unique strings
- **Best for**: Categorical data, status fields, repeated names
- **Limitations**: Sequential row writing only; group rows before writing them. Columns, formula results and filters work as in constant memory mode

## TypeScript Support

Full TypeScript definitions included:

```typescript
import { Workbook, Format } from '@nazarkalytiuk/rusc-xlsx';

const workbook = new Workbook();
const worksheet = workbook.addWorksheet('Data');

const format = new Format();
format.setFontColor('#FF0000');  // Hex colors supported
format.setAlign('center');        // IntelliSense shows valid values
format.setBorder('medium');       // Type-safe

worksheet.write(0, 0, 'Hello', format);
workbook.save('output.xlsx');
```

## API Overview

### Workbook
- `new Workbook()` - Create workbook
- `addWorksheet([name])` - Add worksheet
- `addWorksheetWithConstantMemory([name])` - Constant memory mode
- `addWorksheetWithLowMemory([name])` - Low memory mode
- `addChartsheet([name])` - Add a sheet that only has a chart (see [Chartsheet](#chartsheet))
- `worksheets()` - All sheets in the order of their tabs, as the objects that were returned when they were added
- `worksheetFromIndex(index)` / `worksheetFromName(name)` and `chartsheetFromIndex(index)` / `chartsheetFromName(name)` - One of them. The index counts all sheets, and the name must have the same upper and lower case
- `setTempdir(path)` - Set temp directory for memory modes
- `setDefaultFormat(format, rowHeight, columnWidth)` - Set workbook-wide default formatting before adding worksheets
- `useExcel2023Theme()` / `useCustomTheme(path)` - Select the workbook theme before adding worksheets
- `setCalculationMode(mode)` - Formula recalculation: `'automatic'`, `'manual'` or `'partial'`
- `setZipCompressionLevel(level)` - Trade file size for speed (1-9, default 6)
- `useZipLargeFile(enable)` - Allow files over the 4 GB zip limit (ZIP64)
- `setTabRatio(ratio)` - Width of the sheet tab bar vs. the horizontal scroll bar (0-100)
- `save(filename)` - Save to file
- `saveToBuffer()` - Save to Buffer
- `saveAsync(filename)` / `saveToBufferAsync()` - Save on a worker thread, without blocking the event loop. Until the promise settles, other calls on the workbook and its worksheets throw
- `saveToStream(writable)` - Save through a temp file, written on a worker thread like `saveAsync()`, and await stream completion
- If `rust_xlsxwriter` fails unexpectedly during a save, you get an error with the code `GenericFailure`, and details are on stderr. The workbook can't be used any more, because it may have lost content: create it again. The WebAssembly build can't do this, see [Browsers](#browsers-webassembly)
- `defineName(name, formula)` - Define named range
- `readOnlyRecommended()` - Mark as read-only recommended
- `addVbaProject(path)` - Add VBA macros
- `addVbaProjectWithSignature(project, signature)` - Add VBA macros that are digitally signed
- `setVbaName(name)` - Name of the workbook in VBA, `ThisWorkbook` by default
- `addCustomUi(path)` - Customize the ribbon with a Custom UI XML file
- `setProperties(props)` - Set document metadata

### Worksheet
Every method except `name()` returns the worksheet, so calls can be chained:

```javascript
worksheet
  .writeRow(0, 0, ['Name', 'Age'], headerFormat)
  .writeRow(1, 0, ['Alice', 30])
  .setColumnWidth(0, 20)
  .setFreezePanes(1, 0);
```

- **Writing**: `write()`, `writeRow()`, `writeRows()`, `writeColumn()`, `writeColumnMatrix()` (strings, numbers, booleans and `Date`s), `writeString()`, `writeNumber()`, `writeBoolean()`, `writeBlank()`, `insertCheckbox()`. Excel has no `NaN` or infinite numbers, so they are written as the strings `NAN`, `INF` and `-INF`, or those set with `setNanValue()`, `setInfinityValue()` and `setNegInfinityValue()`
- **DateTime**: `writeDatetime()`, `writeDatetimeFromTimestamp()`, `writeDatetimeFromYmd()`, etc. A datetime written without a number format is shown with Excel's built-in date, date-time or time format, in the viewer's locale
- **Formulas**: `writeFormula()`, `writeArrayFormula()`, `writeDynamicFormula()`, `writeDynamicArrayFormula()`. For applications that don't recalculate, `setFormulaResult()` sets the result of a written formula and `setFormulaResultDefault()` the one of formulas without their own
- **Layout**: `setColumnWidth()`, `setColumnWidthPixels()`, `setColumnRangeWidth()`, `setColumnAutofitWidth()`, `setRowHeight()`, `setRowHeightPixels()`, `setDefaultRowHeight()`, `mergeRange()`, `setName()`, `name()`, `autofit()`, `setAutofitMaxRow()`, `setAutofitMaxWidth()`
- **Rows & columns**: `setColumnFormat()`, `setColumnRangeFormat()`, `setColumnHidden()`, `setColumnRangeHidden()`, `setRowFormat()`, `setRowHidden()`, `setRowUnhidden()`, `hideUnusedRows()`
- **Outlines**: `groupRows()`, `groupRowsCollapsed()`, `groupColumns()`, `groupColumnsCollapsed()`, `groupSymbolsAbove()`, `groupSymbolsToLeft()`
- **Cell formatting**: `setCellFormat()`, `setRangeFormat()`, `setRangeFormatWithBorder()`, `clearCell()`, `clearCellFormat()`
- **Features**: `insertNote()`, `showAllNotes()`, `addDataValidation()`, `insertChart()`, `addTable()`, `addPivotTable()` (see [Pivot tables](#pivot-tables)), `insertButton()`, `insertShape()`
- **Images**: `insertImage()`, `insertImageWithOffset()`, `insertImageFitToCell()` and `insertImageFitToCellCentered()` place an image over the cells, `embedImage()` in a cell (Excel 365), `insertBackgroundImage()` behind the sheet, `setHeaderImage()` and `setFooterImage()` on printed pages (see [Images](#images))
- **Conditional Formatting**: `addConditionalFormat()` for conditional formats of any type, and 13 short forms such as `addConditionalFormatCell()` (see [Conditional formats](#conditional-formats))
- **Page Setup**: 29 methods for printing, margins, headers, page breaks (`setPageBreaks()`, `setVerticalPageBreaks()`), page order (`setPageOrder()`), etc.
- **Filters**: `autofilter()`, `filterColumn()`, `filterAutomaticOff()` (see [Filters](#filters))
- **View**: `setFreezePanes()`, `setFreezePanesTopCell()`, `setZoom()`, `setViewNormal()`, `setViewPageLayout()`, `setViewPageBreakPreview()`, `setRightToLeft()`, `setScreenGridlines()`, `setHiddenZeroes()`
- **Tabs**: `setTabColor()`, `setActive()`, `setSelected()`, `setFirstTab()`, `setHidden()`, `setVeryHidden()`
- **Hyperlinks**: `writeUrl()` and `writeUrlWithText()` take a string or a `Url` with a text and a tip
- **Warnings**: `ignoreError()`, `ignoreErrorRange()` turn off Excel warnings such as "number stored as text"
- **Protection**: `protect()`, `protectWithPassword()`, `unprotectRange()`
- **Compatibility**: `setVbaName()`, `useX14Extensions()`
- **Rich Text**: `writeRichString()`

#### Chartsheet
```javascript
workbook.addChartsheet('Sales chart').insertChart(chart).setZoomToFit(true).setActive(true);
```

- The chart fills the sheet, so its size and position aren't used. Its data are in a worksheet. Saving fails for a chartsheet without a chart; a second `insertChart()` replaces the first chart.
- A chartsheet has no cells, tables, images or other objects. It has the methods of a worksheet for the tab, the zoom, the page (orientation, paper, margins, headers and footers with images) and the protection.

#### Images
```javascript
const logo = new Image('logo.png');

worksheet
  .embedImage(1, 0, new Image('product.png').setAltText('Red chair'))
  // The text with &[Picture] comes before the image
  .setHeader('&L&[Picture]&CMonthly report')
  .setHeaderImage(logo, 'left')
  .insertBackgroundImage(new Image('pattern.png'));
```

- `setHeaderImage()` and `setFooterImage()` take `'left'`, `'center'` or `'right'` and throw unless that section of the header or footer text has a `&[Picture]` (or `&G`) placeholder. A later `setHeader()` or `setFooter()` must keep it.
- A file embedded in several cells is stored once, so `embedImage()` throws if the workbook already has it with another alt text or decorative setting. The link of an embedded image can't have a `#` part, except for `internal:` links.
- Only the settings that a target has are used: embedded and background images ignore size and scale; header, footer and background images ignore alt text and links; object movement applies only to images over cells.

#### Conditional formats
```javascript
const green = new Format().setBackgroundColor('#C6EFCE');

const inRange = new ConditionalFormatCell().setRule('between', 40, 60).setFormat(green);
const progress = new ConditionalFormatDataBar()
  .setMinimum('number', 0)
  .setMaximum('number', 100)
  .setSolidFill(true);
const lights = new ConditionalFormatIconSet()
  .setIconType('threeTrafficLights')
  .setIcons([
    new ConditionalFormatCustomIcon(),
    new ConditionalFormatCustomIcon().setRule('number', 50),
    new ConditionalFormatCustomIcon().setRule('number', 90),
  ]);

worksheet
  .addConditionalFormat(1, 0, 20, 0, inRange)
  .addConditionalFormat(1, 1, 20, 1, progress)
  .addConditionalFormat(1, 2, 20, 2, lights);
```

- The worksheet keeps a copy, so a conditional format can be added to more ranges and worksheets, and changed in between. `setMultiRange('B3:D6 I3:K6')` makes one rule for several ranges.
- A string in `ConditionalFormatCell` is text. Use `new Formula('=$B$1')` to compare with a cell, and a `Date` (read as UTC) to compare with a date.
- Limits of scales, data bars and icons have a type: `'number'`, `'percent'`, `'percentile'` or `'formula'`. Excel needs absolute references in them, such as `=$B$1`.
- `setStopIfTrue()` exists only for rules with a format: Excel doesn't have it for color scales, data bars and icon sets.

#### Filters
```javascript
worksheet
  .autofilter(0, 0, 50, 3)
  .filterColumn(0, new FilterCondition().addListFilter('East').addListBlanksFilter())
  .filterColumn(3, new FilterCondition().addCustomFilter('greaterThan', 4000));
```

A file stores the conditions and, separately, which rows are hidden. Saving hides the rows that don't match by comparing the strings and numbers in the column, with these limits:

- A row with a boolean, a `Date` or a formula in the column is hidden by every condition.
- Text is compared with a number as text, so `'n/a'` is shown for "greater than 5". Excel compares only numbers with a number.
- `filterColumn()` throws for conditions that would hide the wrong rows: `notEqual`, `notBeginsWith`, `notEndsWith`, `notContains`, wildcards (`*`, `?`, `~`) and spaces around the text that cells begin with, end with or contain.
- In constant and low memory mode the rows are already on disk, so `filterColumn()` throws.

In all these cases, call `filterAutomaticOff()` first and hide the rows yourself:

```javascript
worksheet
  .filterAutomaticOff()
  .autofilter(0, 0, orders.length, 1)
  .filterColumn(1, new FilterCondition().addCustomFilter('notEqual', 'paid'));
orders.forEach((order, index) => {
  worksheet.writeRow(index + 1, 0, [order.id, order.status]);
  if (order.status === 'paid') worksheet.setRowHidden(index + 1);
});
```

Rows hidden by a save stay hidden, so the filters of a worksheet can't be changed after it.

#### Pivot tables
```javascript
const pivotTable = new PivotTable()
  .setDataSource('Data!A1:D9')
  .addRowField('Region')
  .addColumnField('Item')
  .addFilterField('Month')
  .addValueField(new PivotTableValueField('Volume').setNumFormat('#,##0'))
  .setStyle('medium4');

workbook.addWorksheet('Report').addPivotTable(0, 0, pivotTable);
```

- **The file has no content of a pivot table, only its settings.** Excel builds it from the source data when it opens the file, and asks to save the file on closing. In applications that don't do this the pivot table is empty; so it is in Excel on a protected worksheet, and in Protected View until editing is enabled.
- The source is a worksheet range with a header row and at least one row of data. Its worksheet can also be added later. Fields are named by their headers, in the same upper and lower case. Saving fails for a field without a header, and for headers that are empty, used twice or formulas without a result. Use texts as headers, not dates or formatted numbers: Excel names a field by the text it shows.
- If the source worksheet is in constant or low memory mode, its headers can't be read back, so name them with `setFieldNames(['Region', 'Item', 'Volume', 'Month'])`.
- The size of a pivot table isn't known before Excel builds it. So `addPivotTable()` checks only the first column, down to the first row below the filters, for tables, merged cells, other pivot tables and the source data. Leave enough room around a pivot table: Excel reports an error if two of them overlap.
- `PivotTableValueField` has `setFunction()`, `setCustomName()` and `setNumFormat()`; `PivotTable` also has `setLayout()`, `setRowGrandTotals()` and `setColumnGrandTotals()`. Both are copied, so they can be changed and used again.

### Format (52 methods)
- **Font**: `setBold()`, `setItalic()`, `setFontSize()`, `setFontColor()`, `setFontName()`, `setFontScheme()`, `setFontFamily()`, `setFontCharset()`, `setUnderline()`, `setStrikethrough()`, `setFontScript()`
- **Alignment**: `setAlign()`, `setVerticalAlign()`, `setRotation()`, `setIndent()`, `setTextWrap()`, `setShrink()`
- **Borders**: `setBorder()`, `setBorderTop/Bottom/Left/Right()`, `setBorderColor()`, `setBorderDiagonal()`
- **Fill**: `setBackgroundColor()`, `setForegroundColor()`, `setPattern()`
- **Number**: `setNumFormat()`, or `setNumFormatIndex()` for one of Excel's built-in formats
- **Protection**: `setLocked()`, `setUnlocked()`, `setHidden()`
- **Other**: `setReadingDirection()`, `setQuotePrefix()`, `setCheckbox()`, `setHyperlink()`
- **Undo a setting**: `unsetBold()`, `unsetItalic()`, `unsetStrikethrough()`, `unsetTextWrap()`, `unsetShrink()`, `unsetHidden()`, `unsetQuotePrefix()`, `unsetCheckbox()`, `unsetHyperlinkStyle()`, `setLocked()`; `'none'` for an underline, a font script, a border or a pattern, `'general'` for an alignment and `'default'` for a color
- **Combine**: `merge(other)` returns a new format with the properties of both. Where both set a property, the one of the format itself counts

```javascript
const money = new Format().setNumFormat('#,##0.00').setFontColor('green');
const total = new Format().setBold().setFontColor('red');
worksheet.write(0, 0, 1234.5, total.merge(money)); // Bold, red, 1,234.50
```

### Chart
```javascript
const chart = new Chart('column');
chart.addSeries({ categories: 'Sales!$A$2:$A$5', values: 'Sales!$B$2:$B$5', name: 'Revenue' });
chart.setXAxisName('Quarter').setStyle(10).setLegendHidden();

chart
  .title()
  .setName('Quarterly revenue')
  .setFont(new ChartFont().setSize(18).setColor('theme:4:0'));
chart
  .plotArea()
  .setLayout(new ChartLayout().setOffset(0.1, 0.2).setDimensions(0.85, 0.65))
  .setFormat(
    new ChartFormat()
      .setGradientFill(
        new ChartGradientFill().setGradientStops([
          new ChartGradientStop('#DCE6F1', 0),
          new ChartGradientStop('white', 100),
        ]),
      )
      .setBorder(new ChartLine().setColor('gray').setDashType('dash')),
  );

worksheet.insertChart(1, 3, chart);
```

`addSeries()` is the short form for values, categories and a name. `pushSeries()` takes a `ChartSeries`, which has all settings and checks its ranges:

```javascript
const line = new Chart('line').pushSeries(
  new ChartSeries()
    .setName('=Sales!$B$1')
    .setCategories('Sales!$A$2:$A$5')
    .setValues('Sales!$B$2:$B$5')
    .setFormat(new ChartLine().setColor('navy').setWidth(2))
    .setMarker(new ChartMarker().setType('circle').setSize(8))
    .setDataLabel(new ChartDataLabel().showValue().setPosition('above'))
    .setCustomDataLabels([new ChartDataLabel().setValue('Start')]),
);
const pie = new Chart('pie').pushSeries(
  new ChartSeries()
    .setValues('Sales!$B$2:$B$5')
    .setPointColors(['#1F77B4', '#FF7F0E', '#2CA02C', '#D62728'])
    .setDataLabel(new ChartDataLabel().showPercentage()),
);
```

`xAxis()`, `yAxis()`, `x2Axis()` and `y2Axis()` return the axes, whose settings can be chained too:

```javascript
chart
  .yAxis()
  .setName('Revenue')
  .setMin(0)
  .setMax(50_000)
  .setMajorUnit(10_000)
  .setDisplayUnitType('thousands')
  .setMajorGridlinesLine(new ChartLine().setColor('silver').setDashType('dash'));

// Dates with a label for each month
line
  .xAxis()
  .setDateAxis(true)
  .setMinDate('2026-01-01')
  .setMaxDate('2026-06-30')
  .setMajorUnit(1)
  .setMajorUnitDateType('months')
  .setNumFormat('mmm yyyy');
```

`combine()` adds a second chart of another type, here with its own axis on the right:

```javascript
const columns = new Chart('column').pushSeries(
  new ChartSeries().setName('Revenue').setValues('Sales!$B$2:$B$5'),
);
columns.combine(
  new Chart('line').pushSeries(
    new ChartSeries().setName('Margin').setValues('Sales!$C$2:$C$5').setSecondaryAxis(true),
  ),
);
columns.y2Axis().setName('Margin').setNumFormat('0%');
columns.legend().setPosition('bottom');
columns.setWidth(640).setHeight(360).setAltText('Revenue and margin by quarter');
```

A series can have a trendline and error bars:

```javascript
const scatter = new Chart('scatter').pushSeries(
  new ChartSeries()
    .setCategories('Sales!$A$2:$A$7')
    .setValues('Sales!$B$2:$B$7')
    .setTrendline(
      new ChartTrendline()
        .setType('polynomial', 2)
        .setName('Forecast')
        .setForwardPeriod(1)
        .setFormat(new ChartLine().setColor('red').setDashType('dash'))
        .displayEquation(true),
    )
    .setXErrorBars(new ChartErrorBars().setType('fixedValue', 0.5))
    .setYErrorBars(
      new ChartErrorBars().setType('custom', 'Sales!$C$2:$C$7', 'Sales!$D$2:$D$7').setEndCap(false),
    ),
);
```

- **Ranges** of a `ChartSeries` are one row or column with the worksheet name: `'Sales!$B$2:$B$5'`, or `"'Sales 2026'!$B$2:$B$5"` for a name with spaces. `worksheetRangeAbsolute()` makes them from numbers. Several areas `'=(Sales!$B$2:$B$3,Sales!$B$5)'` and table columns `'=Table1[Sales]'` work too. Categories with several levels, a range of several columns, only work with `addSeries()`. Each row of the range needs a cell, in any column, or [saving fails](https://github.com/jmcnamara/rust_xlsxwriter/issues/267); in low memory mode also write a cell below the range.
- **Chart types**: `pushSeries()` throws if Excel couldn't open a chart of that type with the series: markers are for line, scatter, radar and stock charts, `setInvertIfNegative()` for bar and column charts, and label positions depend on the type. Settings without an effect, such as `setSmooth()` in a column chart, are ignored.
- **Points and custom labels** are lists that start at the first point, and can't be longer than the values. A new `ChartPoint` or `ChartDataLabel` leaves its point as it is.
- **Trendlines** are for area, bar, column, line, stock and scatter charts that aren't stacked. The types are `'linear'`, `'exponential'`, `'logarithmic'`, `'power'`, `('polynomial', order)` with an order from 2 to 6, and `('movingAverage', period)` with a period of at least 2 and less than the number of values; `'none'` removes a trendline. A moving average has no equation, R-squared value, forward or backward period, and only linear, polynomial and exponential trendlines have an intercept. `setLabelFormat()` and `setLabelFont()` need `displayEquation(true)`.
- **Error bars** are vertical with `setYErrorBars()` in area, column, line and stock charts, horizontal with `setXErrorBars()` in bar charts, and both in scatter charts. The types are `'standardError'`, `('fixedValue', number)`, `('percentage', number)`, `('standardDeviation', number)`, and `('custom', plusRange, minusRange)`.
- **Whole chart**: `setGap()` and `setOverlap()` count for all series on the same axis. At least one series must be on the primary axis.
- **Axes**: one axis has the categories and the other one the values. In bar charts the X axis has the values, in scatter charts both axes have, and pie and doughnut charts have no axes. An axis method throws if the axis can't have the setting in a chart of this type, and `insertChart()` throws if settings don't go together.
  - Value axes: `setMin()`, `setMax()`, `setMajorUnit()`, `setMinorUnit()`, `setLogBase()`, `setDisplayUnitType()` and `setDisplayUnitsVisible()`
  - Category axes: `setPositionBetweenTicks()`, `setTextAxis()` and `setDateAxis()`, except in bar and radar charts. Text axes have `setLabelInterval()`, `setTickInterval()` and `setLabelAlignment()`; date axes have a minimum, maximum and units, with `setMinDate()`, `setMaxDate()`, `setMajorUnitDateType()` and `setMinorUnitDateType()`
  - All axes: `setName()`, `setNameFont()`, `setNameFormat()`, `setLabelLayout()` (the position of the name), `setFont()`, `setFormat()`, `setNumFormat()`, `setLabelPosition()`, gridlines, tick marks, `setReverse()`, `setHidden()` and `setCrossing()`, the point where the other axis crosses: `'automatic'`, `'min'`, `'max'`, `('categoryNumber', 3)` or `('axisValue', 20)`
  - The secondary axes are for series with `setSecondaryAxis(true)`, and ignored without one. The secondary category axis is hidden: show it with `setHidden(false).setLabelPosition('nextTo')`. It is a date axis if the primary one is.
- **Combined charts** use the series of the second chart and its up-down bars, high-low lines, drop lines, rotation and hole size. Everything else, such as the title, the legend and both pairs of axes, comes from the first chart. One area, one column, one line or stock, and one scatter chart can share their axes, and so can a pie and a doughnut chart. Other types, and two charts of the same type, need `setSecondaryAxis(true)` for all series of the second chart. `combine()` throws if Excel can't show the charts together. A scatter chart can only be the second one, and so can a pie or doughnut chart next to one with axes.
- **Legend**: `legend()` with `setPosition()`, `setLayout()`, `setFont()`, `setFormat()`, `setOverlay()`, `setHidden()` and `deleteEntries([0, 2])`, which counts the series and then the trendlines, or the points of pie and doughnut charts. `deleteFromLegend()` of a series or trendline does the same in a chart that isn't combined. A legend can't have both an overlay and a format.
- **Data table**: `setDataTable(new ChartDataTable())` for area, bar, column, line and stock charts, with `showHorizontalBorders()`, `showVerticalBorders()`, `showOutlineBorders()`, `showLegendKeys()`, `setFont()` and `setFormat()`
- **Extras of some types**: `setRotation()` for pie and doughnut charts, `setHoleSize()` for doughnut charts, `setUpDownBars()`, `setUpBarFormat()`, `setDownBarFormat()`, `setHighLowLines()` and `setHighLowLinesFormat()` for line and stock charts, and `setDropLines()` and `setDropLinesFormat()` for area, line and stock charts
- **Missing data**: `showEmptyCellsAs()` with `'gaps'`, `'zero'` or `'connected'`, `showNaAsEmptyCell()` and `showHiddenData()`
- **Size and object**: `setWidth()` and `setHeight()` in pixels, `setScaleWidth()` and `setScaleHeight()` as factors, `setName()`, `setAltText()`, `setDecorative()` and `setObjectMovement()`
- `validate()` checks a chart as `insertChart()` does.
- **Elements**: `title()` with `setName()`, `setFont()`, `setFormat()`, `setLayout()`, `setOverlay()` and `setHidden()`; `chartArea()` with `setFormat()`; `plotArea()` with `setFormat()` and `setLayout()`. `setTitle()` sets the name of the same title.
- **Formats**: `setFormat()` takes a `ChartFormat` with a fill and a border, or a single line or fill: `chart.chartArea().setFormat(new ChartSolidFill().setColor('#F2F2F2'))`. The last fill and the last line of a `ChartFormat` are used.
- Charts and their elements keep a copy of series, formats, fonts and layouts, and worksheets keep a copy of charts. So they can be changed and used again.
- The title, the name of a series or axis and the value of a custom data label can be a cell, as in `setName('=Sales!$B$1')`. To replace a text by a cell, clear the text with `setName('')` or `setValue('')` first.

### Supporting Classes
- **Chart**: 25 chart types with series, titles, axes, legends, data tables and 48 styles, alone or combined (see [Chart](#chart))
- **ChartSeries**: `setValues()`, `setCategories()`, `setName()`, `setFormat()`, `setMarker()`, `setDataLabel()`, `setCustomDataLabels()`, `setPoints()`, `setPointColors()`, `setSecondaryAxis()`, `setGap()`, `setOverlap()`, `setSmooth()`, `setInvertIfNegative()`, `setInvertIfNegativeColor()`, `setTrendline()`, `setXErrorBars()`, `setYErrorBars()`, `deleteFromLegend()`
- **ChartTrendline**: 7 types, name, line format, forward and backward period, intercept, equation and R-squared value with a label format and font, `deleteFromLegend()`
- **ChartErrorBars**: 5 types, 3 directions, end cap and line format
- **ChartAxis**: title, scale, units, dates, labels, tick marks, gridlines and crossing of an axis, from `xAxis()`, `yAxis()`, `x2Axis()` or `y2Axis()`
- **ChartLegend**: position, layout, font, format, overlay and deleted entries, from `legend()`
- **ChartDataTable**: borders, legend keys, font and format of the table below a chart
- **ChartMarker**: 9 types, size and format, or `setAutomatic()` or `setNone()`
- **ChartPoint**: the format of one point, such as a slice of a pie
- **ChartDataLabel**: value, category, percentage, series name, legend key and leader lines; 10 positions, separator, number format, font and format. Custom labels also have `setValue()` and `setHidden()`
- **ChartFormat**: `setSolidFill()`, `setPatternFill()`, `setGradientFill()`, `setNoFill()`, `setLine()` or `setBorder()`, `setNoLine()` or `setNoBorder()`
- **ChartSolidFill** / **ChartPatternFill** / **ChartLine**: the same colors, transparency, patterns and dash types as for shapes. A transparent line needs a color
- **ChartGradientFill** / **ChartGradientStop**: 2 to 10 colors in a `linear` (with an angle), `radial`, `rectangular` or `path` gradient
- **ChartFont**: name, size, bold, italic, underline, strikethrough, color, rotation, right-to-left text, pitch family and character set
- **ChartLayout**: position and size as fractions of the chart, from 0 to 1. A title has only a position
- **Image**: Load from a path or with `Image.fromBuffer()`; scaling, positioning, alt text, URLs; `width()`, `height()`, `widthDpi()` and `heightDpi()` of the file
- **Table**: Custom columns, total rows, autofilter on or off, alternative text, 60 styles
- **TableColumn**: `setHeader()`, `setFormula()`, `setTotalLabel()`, `setTotalFunction()` with one of 8 functions or a `Formula`, `setFormat()` and `setHeaderFormat()`
- **PivotTable** / **PivotTableValueField**: fields, layout, style and grand totals; the function, name and number format of values (see [Pivot tables](#pivot-tables))
- **Sparkline**: 3 types, markers, colors, 36 styles, dates for the distance of the points (`setDateRange()`), groups by row or column (`setColumnOrder()`)
- **DataValidation**: Lists, custom formulas, whole and decimal numbers, dates, times and text lengths, with messages and `setMultiRange()`. Each of the last five has the same methods, e.g. `allowDate()`, `allowDateBetween()`, `allowDateNotBetween()`, `allowDateFormula()`, `allowDateFormulaBetween()` and `allowDateFormulaNotBetween()`. Dates take the forms of `writeDatetime()`, times are `'09:30'` or `{ hour: 9, min: 30 }`
- **FilterCondition**: list values and blanks, or one or two custom filters with 12 criteria
- **Url**: a link with `setText()` and `setTip()`, for `writeUrl()`, `writeUrlWithText()`, `Image.setUrl()` and `Shape.setUrl()` (images and shapes have no text)
- **ConditionalFormatCell** / **Text** / **Top** / **Average** / **Date** / **Formula** / **Blank** / **Error** / **Duplicate**: rules that apply a `Format`, with `setRule()` or `invert()`, `setMultiRange()` and `setStopIfTrue()`
- **ConditionalFormat2ColorScale** / **ConditionalFormat3ColorScale**: limits and colors
- **ConditionalFormatDataBar**: limits, fill, border, negative and axis colors, direction, axis position, bars without values
- **ConditionalFormatIconSet** / **ConditionalFormatCustomIcon**: 20 icon types, reversed icons, icons without values, a rule and an icon for each position
- **Note**: Comments with author, size, color, font (`setFontName()`, `setFontSize()`), visibility; `addAuthorPrefix(false)` leaves the author out of the text
- **Formula**: Standard, array, dynamic with preset results
- **RichText**: Multi-format text segments
- **ProtectionOptions**: 16 granular permissions
- **DocProperties**: 10 metadata fields, `setCreationDatetime()`, and `setCustomProperty(name, value)` for strings, numbers, booleans and `Date`s
- **Button**: Form controls with VBA macros
- **Shape**: Textboxes with `setFormat()`, `setFont()` and `setTextOptions()`. `setTextLink('=Sheet1!$A$1')` shows the text of a cell. `setUrl()` adds a link; then the worksheet can have only one chart, and a web or file link can't have a `#` part
- **ShapeFormat**: `setSolidFill()`, `setPatternFill()`, `setGradientFill()`, `setNoFill()`, `setLine()`, `setNoLine()`
- **ShapeSolidFill** / **ShapePatternFill** / **ShapeLine**: colors (named, `#RRGGBB`, `theme:<color>:<shade>`), transparency, 48 patterns, line width and 8 dash types
- **ShapeGradientFill** / **ShapeGradientStop**: gradients as for charts
- **ShapeFont**: name, size, bold, italic, underline, strikethrough, color, pitch family and character set
- **ShapeText**: horizontal and vertical alignment, text direction (`rotate90`, `rotate270`, `stacked`, ...)

### Utility Functions
- **References**: `rowColToCell()`, `cellRange()` and `worksheetRange()`, and the same with `$`: `rowColToCellAbsolute()`, `cellRangeAbsolute()` and `worksheetRangeAbsolute()`
- **Columns**: `columnNumberToName()`, `columnNameToNumber()`
- **Names**: `quoteSheetName()`; `checkSheetName()` and `checkName()` (defined names and tables) return nothing for a valid name and throw with the reason for an invalid one
- **Width**: `cellAutofitWidth()` in pixels, for `setColumnAutofitWidth()`

```javascript
const sales = worksheetRangeAbsolute('Sales 2026', 1, 1, 12, 1); // 'Sales 2026'!$B$2:$B$13
chart.addSeries({ values: sales });
```

Rows and columns outside Excel's limits throw.

### Numbers

A number that an argument can't have throws an `Error` with the `code` `InvalidArg`, and its message has the name of the argument, the limits and the number: `The column must be a whole number from 0 to 16383, got 16384`. This goes for rows, columns, sizes, scales, offsets and all other settings: nothing is rounded, cut off or ignored. There are two exceptions:

- `NaN` and infinite numbers as cell values are written as strings, see `setNanValue()`.
- -1 in `setMargins()` keeps the margin as it is.

## Examples

See the `examples/` directory for complete examples:
- `basic.js` - Simple workbook creation
- `formatting.js` - Cell formatting and number formats
- `data-types.js` - All supported data types
- `datetime.js` - Date/time writing methods and formats
- `multiple-sheets.js` - Working with multiple worksheets
- `advanced-styling.js` - Fonts, borders, patterns, fills
- `advanced-features.js` - Formulas, data validation, hyperlinks, freeze panes
- `charts.js` - Column, line, pie, bar, and scatter charts, a combined chart and a chartsheet
- `tables.js` - Excel tables with totals, formulas, and styles
- `pivot-tables.js` - Pivot tables with filters, several functions, layouts and styles
- `images.js` - Inserting images from buffers with scaling and links
- `sparklines.js` - Line, column, and win/lose sparklines
- `rich-text.js` - Multi-format text within cells
- `notes.js` - Cell comments with custom styling
- `conditional-formatting-and-page-setup.js` - Conditional formatting and print setup
- `protection.js` - Worksheet protection with granular permissions
- `doc-properties.js` - Document metadata (author, title, etc.)
- `constant-memory.js` - Large datasets with constant memory mode
- `low-memory.js` - Large datasets with low memory mode
- `save-to-buffer.js` - Saving to Buffer for HTTP responses
- `typescript-example.ts` - Full TypeScript usage
- `type-safety-demo.ts` - TypeScript type safety features

## Building from Source

```bash
# Clone repository
git clone https://github.com/NazarKalytiuk/napi_rust_xlsxwrighter.git
cd napi_rust_xlsxwrighter

# Install dependencies (also builds wrapper.js + wrapper.d.ts from wrapper.ts via tsdown)
npm install

# Build native module
npm run build

# Rebuild the JavaScript wrapper after editing wrapper.ts
npm run build:wrapper

# Build the WebAssembly module and run the suite on it, and in browsers
npm run build:wasm
npm run test:wasm
npx playwright install chromium firefox webkit
npm run test:browser

# Run tests (Vitest)
npm test
npm run test:watch      # re-run on change
npm run test:coverage   # V8 coverage report for wrapper.ts
npm run test:coverage:rust  # line coverage of src/*.rs via an instrumented addon;
                            # needs cargo-llvm-cov and `rustup component add llvm-tools`

# Format, lint (oxfmt, oxlint, rustfmt, clippy) and typecheck — same as CI
npm run check
npm run fmt             # apply oxfmt + rustfmt

# rust_xlsxwriter coverage checklist (rust-xlsxwriter-coverage-checklist.md)
npm run coverage:check  # verify test call sites, counts and the pinned version
npm run coverage:sync   # refresh them after editing tests or row statuses; after a
                        # rust_xlsxwriter upgrade it documents the new release with
                        # rustdoc JSON (`rustup toolchain install nightly-2026-11-13`)

# Run examples
node examples/basic.js
```

## Performance

### Fast Native Performance

Built with Rust and NAPI-RS for native-level performance:
- **Fast execution**: Native Rust performance via NAPI bindings
- **Low memory usage**: Optimized memory footprint across all modes
- **Test performance**: All 601 tests complete in < 1 second

### Memory Modes

**Memory Efficiency** (50% strings / 50% numbers):

| Rows | Standard | Low Memory | Constant Memory |
|------|----------|------------|-----------------|
| 100K | 18.0 MB | 3.0 MB | 0.0215 MB |
| 1M | 216.8 MB | 41.7 MB | 0.0215 MB |
| 10M | ~2.2 GB | ~420 MB | 0.0215 MB |

**Mode Recommendations:**
- **< 1K rows**: Default mode (fastest)
- **1K-100K rows**: Low memory mode (best balance)
- **> 100K rows**: Constant memory mode (minimal footprint)
- **Serverless/Cloud**: Low or constant memory modes

### Pure Rust vs Node.js Benchmark

Run an apples-to-apples comparison between direct `rust_xlsxwriter` calls and
this package through N-API:

```bash
npm run benchmark
```

The default workload generates exactly 200,000 rows × 20 columns (4 million
cells), split evenly between strings and numbers, in constant-memory mode. It
builds both implementations in release mode, alternates their execution order
across three runs, reports median throughput and peak RSS, and verifies that
both worksheets have identical XML size and CRC.

Override the workload or reuse existing release builds:

```bash
npm run benchmark -- --rows 100000 --columns 20 --runs 5
npm run benchmark -- --skip-build
```

The default comparison uses `worksheet.write()` once per cell. To measure the
lower-overhead bulk APIs, use row-by-row or bounded batches:

```bash
npm run benchmark -- --node-write-mode row
npm run benchmark -- --node-write-mode batch --batch-rows 1000
```

`writeRows()` in bounded batches is the fastest option for large datasets.
Larger batches reduce JavaScript-to-Rust calls but temporarily retain more
JavaScript values, so tune `--batch-rows` for the available memory.

For database cursors and other row-by-row streams, use `writeRow()` so each
cursor item crosses the JavaScript-to-Rust boundary once:

```javascript
let rowIndex = 0
for await (const item of cursor) {
  worksheet.writeRow(rowIndex++, 0, [
    item.id,
    item.name,
    item.amount,
    item.status,
  ])
}
```

This keeps memory bounded to the current cursor item while retaining
constant-memory worksheet generation.

### Node.js vs Bun Benchmarks

The runtime benchmark executes the same package workload through the same
release N-API binary on Node.js and Bun:

```bash
npm run benchmark:runtimes
```

Bun must be installed and available in `PATH`. The default workload generates
200,000 rows × 20 columns through `writeRow()` in constant-memory mode. The
runner alternates runtime order across three runs, reports both in-process
generation time and end-to-end process wall time, and verifies identical
worksheet XML size and CRC for every Node.js/Bun pair.

Override the workload or package API, or reuse the existing release build:

```bash
npm run benchmark:runtimes -- --rows 100000 --columns 20 --runs 5
npm run benchmark:runtimes -- --write-mode cell
npm run benchmark:runtimes -- --write-mode batch --batch-rows 1000
npm run benchmark:runtimes -- --skip-build
```

#### ExcelJS runtime comparison

To isolate the runtime difference for a JavaScript XLSX implementation, run the
same dataset through the ExcelJS streaming writer:

```bash
npm run benchmark:runtimes:exceljs
```

This profile uses ExcelJS `stream.xlsx.WorkbookWriter`, disables styles and
shared strings, fixes ZIP DEFLATE compression at level 6, and commits every
row. It uses the same alternating order, timing and memory metrics, and
worksheet-equivalence checks as the native-package profile. Override the
default workload when needed:

```bash
npm run benchmark:runtimes:exceljs -- --rows 100000 --columns 20 --runs 5
```

### Node.js vs Go, C#, and Python Benchmark

The cross-language benchmark compares concrete streaming XLSX libraries, not
language runtimes in isolation:

| Runtime | XLSX implementation | Bounded-memory API |
|---------|---------------------|--------------------|
| Node.js | `@nazarkalytiuk/rusc-xlsx` | Constant-memory `writeRow()` |
| Go | Excelize 2.11.0 | `StreamWriter.SetRow()` |
| C# | Open XML SDK 3.5.1 | Forward-only worksheet XML writer |
| Python | XlsxWriter 3.2.9 | `constant_memory` + `write_row()` |

Install Rust, Go 1.25+, the .NET 8 SDK, and Python 3.10+, then run:

```bash
npm run benchmark:languages
```

The runner builds release artifacts and creates an isolated Python virtual
environment under `benchmarks/python-xlsxwriter/.venv`. The default workload is
the same 200,000 rows × 20 columns, 50/50 string-and-number dataset used by the
Rust comparison. Before measurement, each implementation generates a small
workbook that is checked for its worksheet name, complete row/cell shape, and
representative values. Measured execution order is balanced across runs, and
the report includes median generation time, end-to-end process wall time,
throughput, peak RSS, and XLSX size.

Override the workload, select available runtimes, or reuse existing artifacts:

```bash
npm run benchmark:languages -- --rows 100000 --columns 20 --runs 5
npm run benchmark:languages -- --implementations node,go,python
npm run benchmark:languages -- --skip-build
```

Use `--node-write-mode cell|row|batch` to measure a different Node.js API;
`row` is the cross-language default because all four implementations consume
the workload sequentially by row.

## Limitations

- ❌ **Read-only**: Cannot read existing Excel files (rust_xlsxwriter is write-only)
- ❌ **Memory mode constraints**: Constant/low memory modes require sequential row writing, and row settings and groups must be set before the row is written
- ❌ **Pivot tables are written without their content**: Excel builds them when it opens the file, other applications may show them empty

## Contributing

Contributions are welcome! Please submit a Pull Request.

## License

MIT

## Acknowledgments

- [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter) - The excellent underlying Rust library
- [NAPI-RS](https://napi.rs/) - For making Rust/Node.js bindings seamless

## Links

- [GitHub Repository](https://github.com/NazarKalytiuk/napi_rust_xlsxwrighter)
- [rust_xlsxwriter Documentation](https://docs.rs/rust_xlsxwriter/latest/rust_xlsxwriter/)
- [NAPI-RS Documentation](https://napi.rs/)
