// Workbooks.

import type { Writable } from 'node:stream';

import { Chartsheet } from './chartsheet.ts';
import type { Format } from './format.ts';
import { RuscWorkbook, type RuscWorksheet } from './native.ts';
import type { DocProperties } from './properties.ts';
import { bindingPath, isErrnoException, nodeProcess } from './runtime.ts';
import { Worksheet } from './worksheet.ts';

/**
 * When Excel recalculates formulas: `automatic` (the default), `manual` (only on
 * request, e.g. F9), or `partial` (automatic except for data tables).
 */
export type CalculationMode = 'automatic' | 'manual' | 'partial';

/**
 * Workbook class for Excel file creation
 *
 * @example
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet('Sheet1');
 * worksheet.write(0, 0, 'Hello World');
 * workbook.save('output.xlsx');
 */
export class Workbook {
  /** Internal native binding */
  _native: RuscWorkbook;

  /** The worksheet and chartsheet objects by their index, so that each sheet has one object. */
  private readonly _worksheets = new Map<number, Worksheet>();
  private readonly _chartsheets = new Map<number, Chartsheet>();

  /** Create a new workbook */
  constructor() {
    this._native = new RuscWorkbook();
  }

  /**
   * Add a new worksheet to the workbook
   * @param name - Optional worksheet name
   * @returns Worksheet instance
   */
  addWorksheet(name?: string): Worksheet {
    return this.worksheetOf(this._native.addWorksheet(name));
  }

  /**
   * Add a new worksheet with constant memory mode (minimal memory footprint)
   * Sequential row writing only, limited merge support, no tables.
   * @param name - Optional worksheet name
   * @returns Worksheet instance in constant memory mode
   */
  addWorksheetWithConstantMemory(name?: string): Worksheet {
    return this.worksheetOf(this._native.addWorksheetWithConstantMemory(name));
  }

  /**
   * Add a new worksheet with low memory mode (balanced optimization)
   * Good for large datasets with repeated strings.
   * @param name - Optional worksheet name
   * @returns Worksheet instance in low memory mode
   */
  addWorksheetWithLowMemory(name?: string): Worksheet {
    return this.worksheetOf(this._native.addWorksheetWithLowMemory(name));
  }

  /**
   * Add a new chartsheet, a sheet that only has a chart
   *
   * The tab comes after those of the sheets added before. The data of the chart are in a
   * worksheet.
   * @param name - Optional name; the default names are `Chart1`, `Chart2`, etc.
   * @returns Chartsheet instance, which needs a chart: {@link Chartsheet.insertChart}
   * @throws If the name isn't valid
   * @example
   * const chart = new Chart('pie').pushSeries(
   *   new ChartSeries().setCategories('Data!$A$2:$A$5').setValues('Data!$B$2:$B$5'),
   * );
   * workbook.addChartsheet('Shares').insertChart(chart).setActive(true);
   */
  addChartsheet(name?: string): Chartsheet {
    return this.chartsheetOf(this._native.addChartsheet(name));
  }

  /**
   * Get all worksheets and chartsheets, in the order of their tabs
   * @returns New array with the objects that {@link addWorksheet} and {@link addChartsheet}
   *   returned. Saving an empty workbook adds a worksheet to it.
   * @example
   * for (const sheet of workbook.worksheets()) {
   *   sheet.setLandscape();
   *   if (sheet instanceof Worksheet) sheet.autofit();
   * }
   */
  worksheets(): (Worksheet | Chartsheet)[] {
    return this._native
      .worksheets()
      .map((sheet) => (sheet.isChartsheet() ? this.chartsheetOf(sheet) : this.worksheetOf(sheet)));
  }

  /**
   * Get a worksheet by its position
   * @param index - Position among all sheets, chartsheets included (0-indexed)
   * @returns The object that {@link addWorksheet} returned
   * @throws If there is no such sheet or it is a chartsheet
   * @example
   * workbook.worksheetFromIndex(0).write(0, 0, 'First sheet');
   */
  worksheetFromIndex(index: number): Worksheet {
    return this.worksheetOf(this._native.worksheetFromIndex(index));
  }

  /**
   * Get a worksheet by its current name
   * @param name - Name, in the same upper and lower case
   * @returns The object that {@link addWorksheet} returned
   * @throws If there is no such sheet or it is a chartsheet
   * @example
   * workbook.worksheetFromName('Data').write(0, 0, 'Name');
   */
  worksheetFromName(name: string): Worksheet {
    return this.worksheetOf(this._native.worksheetFromName(name));
  }

  /**
   * Get a chartsheet by its position
   * @param index - Position among all sheets, worksheets included (0-indexed)
   * @returns The object that {@link addChartsheet} returned
   * @throws If there is no such sheet or it is a worksheet
   */
  chartsheetFromIndex(index: number): Chartsheet {
    return this.chartsheetOf(this._native.chartsheetFromIndex(index));
  }

  /**
   * Get a chartsheet by its current name
   * @param name - Name, in the same upper and lower case
   * @returns The object that {@link addChartsheet} returned
   * @throws If there is no such sheet or it is a worksheet
   */
  chartsheetFromName(name: string): Chartsheet {
    return this.chartsheetOf(this._native.chartsheetFromName(name));
  }

  /** The object of a worksheet, which is made for the first native one. */
  private worksheetOf(native: RuscWorksheet): Worksheet {
    const index = native.index();
    const worksheet = this._worksheets.get(index) ?? new Worksheet(native);
    this._worksheets.set(index, worksheet);
    return worksheet;
  }

  /** The object of a chartsheet, which is made for the first native one. */
  private chartsheetOf(native: RuscWorksheet): Chartsheet {
    const index = native.index();
    const chartsheet = this._chartsheets.get(index) ?? new Chartsheet(native);
    this._chartsheets.set(index, chartsheet);
    return chartsheet;
  }

  /**
   * Set custom temporary directory for constant/low memory modes
   * Must be called BEFORE adding memory mode worksheets
   * @param dir - Directory path for temporary files
   */
  setTempdir(dir: string): void {
    return this._native.setTempdir(bindingPath(dir));
  }

  /**
   * Set the default workbook format and row/column dimensions.
   * Must be called before adding worksheets.
   * @param format - Default cell format
   * @param rowHeight - Default row height in whole pixels, from 1
   * @param columnWidth - Supported default column width in pixels: 56, 64, 72, 80, 88, 96, 104,
   *   120, 128 or 136
   */
  setDefaultFormat(format: Format, rowHeight: number, columnWidth: number): void {
    return this._native.setDefaultFormat(format._native, rowHeight, columnWidth);
  }

  /**
   * Use the Excel 2023 Office theme with the Aptos default font.
   * Must be called before adding worksheets.
   */
  useExcel2023Theme(): void {
    return this._native.useExcel2023Theme();
  }

  /**
   * Set the zip compression level of the xlsx container.
   * Lower levels are faster, higher levels produce smaller files.
   * @param level - Compression level from 1 to 9 (default: 6)
   * @throws Error if the level is outside 1-9
   * @example
   * workbook.setZipCompressionLevel(1); // fastest
   */
  setZipCompressionLevel(level: number): void {
    return this._native.setZipCompressionLevel(level);
  }

  /**
   * Allow the xlsx file, and the files inside it, to exceed the 4 GB limit of a
   * standard zip file by using ZIP64. Without it, saving such a workbook fails.
   * Worksheets reach the limit at roughly 150 million cells. Excel reads ZIP64
   * files; some other readers don't.
   * @param enable - True to use ZIP64
   * @example
   * workbook.useZipLargeFile(true);
   */
  useZipLargeFile(enable: boolean): void {
    return this._native.useZipLargeFile(enable);
  }

  /**
   * Set when Excel recalculates the workbook's formulas
   * @param mode - `automatic` (default), `manual`, or `partial` (all but data tables)
   * @example
   * workbook.setCalculationMode('manual');
   */
  setCalculationMode(mode: CalculationMode): void {
    return this._native.setCalculationMode(mode);
  }

  /**
   * Set the width of the worksheet tab bar as a percentage of the space it
   * shares with the horizontal scroll bar
   * @param ratio - Percentage from 0 to 100 (default: 60)
   * @throws Error if the ratio is outside 0-100
   * @example
   * workbook.setTabRatio(80);
   */
  setTabRatio(ratio: number): void {
    return this._native.setTabRatio(ratio);
  }

  /**
   * Load a custom theme from a .thmx, .xlsx, or theme XML file.
   * Must be called before adding worksheets.
   */
  useCustomTheme(path: string): void {
    return this._native.useCustomTheme(bindingPath(path));
  }

  /**
   * Save the workbook to a file
   *
   * If rust_xlsxwriter fails unexpectedly, this and the other ways of saving give an error, and
   * the workbook can't be used any more: it may have lost content. Create it again. As after
   * other errors while the file is written, an incomplete file can be left.
   * @param filename - Path where the file should be saved
   */
  save(filename: string): void {
    return this._native.save(bindingPath(filename));
  }

  /**
   * Save the workbook to a Buffer
   *
   * In browsers the result is a `Buffer` from the `buffer` package, a
   * `Uint8Array` subclass, so it can be passed to `Blob` directly.
   * @returns Buffer containing the Excel file data
   * @example
   * // In a browser
   * const blob = new Blob([workbook.saveToBuffer()], {
   *   type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
   * });
   */
  saveToBuffer(): Buffer {
    return this._native.saveToBuffer();
  }

  /**
   * Save the workbook to a file without blocking the event loop
   *
   * The file is written on a worker thread. Until the promise settles, the
   * workbook and its worksheets can't be used: their methods throw, and another
   * save rejects. Afterwards the workbook can be changed and saved again.
   *
   * The WebAssembly build has no threads, so there the save still blocks.
   * @param filename - Path where the file should be saved
   * @returns A promise that resolves when the file is written
   * @example
   * await workbook.saveAsync('report.xlsx');
   */
  async saveAsync(filename: string): Promise<void> {
    await this._native.saveAsync(bindingPath(filename));
  }

  /**
   * Save the workbook to a Buffer without blocking the event loop
   *
   * Works like {@link saveAsync}, including that the workbook can't be used
   * until the promise settles, and resolves with what {@link saveToBuffer} returns.
   * @returns A promise for a Buffer containing the Excel file data
   * @example
   * response.end(await workbook.saveToBufferAsync());
   */
  async saveToBufferAsync(): Promise<Buffer> {
    return await this._native.saveToBufferAsync();
  }

  /**
   * Save the workbook to a Writable stream
   *
   * Saves the workbook to a temporary file, then pipes that file into the
   * writable without buffering the entire XLSX file in JavaScript memory.
   * The temporary file is removed after the pipeline succeeds or fails.
   * The file is written on a worker thread, as by {@link saveAsync}: until it is
   * complete, the methods of the workbook and its worksheets throw.
   * The promise rejects on native save, read, writable, pipeline, or cleanup errors.
   * Node.js only: in browsers the promise rejects; use {@link saveToBuffer} there.
   *
   * @param writable - A Node.js Writable stream (e.g., fs.createWriteStream, HTTP response)
   * @returns A promise that settles after streaming and temporary-file cleanup complete
   * @example
   * const fs = require('fs');
   * const stream = fs.createWriteStream('output.xlsx');
   * await workbook.saveToStream(stream);
   *
   * @example
   * // HTTP response
   * res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
   * await workbook.saveToStream(res);
   */
  async saveToStream(writable: Writable): Promise<void> {
    const node = nodeProcess();
    if (node === undefined) {
      throw new Error('saveToStream() needs Node.js streams; use saveToBuffer() instead');
    }
    const fs = node.getBuiltinModule('node:fs');
    const os = node.getBuiltinModule('node:os');
    const { join } = node.getBuiltinModule('node:path');
    const { randomBytes } = node.getBuiltinModule('node:crypto');
    const { pipeline } = node.getBuiltinModule('node:stream/promises');
    const tmpFile = join(os.tmpdir(), `rusc-xlsx-${randomBytes(8).toString('hex')}.xlsx`);
    let operationError: unknown;

    try {
      await this._native.saveAsync(tmpFile);
      await pipeline(fs.createReadStream(tmpFile), writable);
    } catch (error) {
      operationError = error;
    }

    try {
      await fs.promises.unlink(tmpFile);
    } catch (cleanupError) {
      if (!isErrnoException(cleanupError) || cleanupError.code !== 'ENOENT') {
        if (operationError) {
          throw new AggregateError(
            [operationError, cleanupError],
            'Failed to save workbook to stream and remove the temporary file',
            { cause: cleanupError },
          );
        }
        throw cleanupError;
      }
    }

    if (operationError) {
      throw operationError;
    }
  }

  /**
   * Define a named range or formula
   * @param name - Name for the range (e.g., 'Sales' or 'Sheet1!Sales' for local names)
   * @param formula - Formula or range (e.g., '=Sheet1!$A$1:$A$10' or '=SUM(A1:A10)')
   * @example
   * workbook.defineName('Sales', '=Sheet1!$A$1:$A$10');
   * workbook.defineName('Sheet1!LocalName', '=Sheet1!$B$1:$B$10');
   */
  defineName(name: string, formula: string): void {
    return this._native.defineName(name, formula);
  }

  /**
   * Set the workbook to be opened in read-only recommended mode
   * Users will be prompted to open as read-only but can choose to edit
   * @example
   * workbook.readOnlyRecommended();
   */
  readOnlyRecommended(): void {
    return this._native.readOnlyRecommended();
  }

  /**
   * Add a VBA macro file to the workbook
   * @param path - Path to the vbaProject.bin file
   * @example
   * workbook.addVbaProject('./vbaProject.bin');
   */
  addVbaProject(path: string): void {
    return this._native.addVbaProject(bindingPath(path));
  }

  /**
   * Add a VBA macro file with its digital signature to the workbook
   *
   * Both files come from the same signed `.xlsm` file, which is a zip file: `xl/vbaProject.bin`
   * and `xl/vbaProjectSignature.bin`. The signature isn't checked against the macros; Excel does
   * that when it opens the file.
   * @param project - Path to the vbaProject.bin file
   * @param signature - Path to the vbaProjectSignature.bin file
   * @throws If a file can't be read or isn't what it should be
   * @example
   * workbook.addVbaProjectWithSignature('./vbaProject.bin', './vbaProjectSignature.bin');
   * workbook.save('macros.xlsm');
   */
  addVbaProjectWithSignature(project: string, signature: string): void {
    return this._native.addVbaProjectWithSignature(bindingPath(project), bindingPath(signature));
  }

  /**
   * Set the name that VBA macros use for the workbook, when it isn't the default one,
   * `ThisWorkbook`. {@link Worksheet.setVbaName} sets the one of a worksheet.
   * @param name - Name of at most 31 letters, digits and underscores that starts with a letter
   * @throws If the name isn't valid
   * @example
   * workbook.setVbaName('MyWorkbook');
   */
  setVbaName(name: string): void {
    return this._native.setVbaName(name);
  }

  /**
   * Add a Custom UI XML file, which customizes the ribbon
   *
   * A workbook can have one file for Excel 2007, with the namespace
   * `http://schemas.microsoft.com/office/2006/01/customui`, and one for Excel 2010 and later, with
   * `http://schemas.microsoft.com/office/2009/07/customui`. Mostly the second one is enough.
   * Controls that run macros also need {@link addVbaProject}, and then the name of the saved file
   * must end with `.xlsm`.
   * @param path - Path to the XML file, in UTF-8
   * @throws If the file can't be read, its root element isn't `customUI` in one of the namespaces,
   *   or the workbook already has a file with the same namespace
   * @example
   * workbook.addCustomUi('./customUI14.xml');
   * workbook.addVbaProject('./vbaProject.bin');
   * workbook.save('ribbon.xlsm');
   */
  addCustomUi(path: string): void {
    return this._native.addCustomUi(bindingPath(path));
  }

  /**
   * Set document properties (metadata) for the workbook
   * @param properties - DocProperties instance with metadata
   * @example
   * const props = new DocProperties();
   * props.setAuthor('Jane Doe').setTitle('Report');
   * workbook.setProperties(props);
   */
  setProperties(properties: DocProperties): void {
    return this._native.setProperties(properties._native);
  }
}
