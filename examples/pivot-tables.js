/**
 * Pivot tables example - summarizes sales with filters, several functions, layouts and styles.
 *
 * The file has only the settings of the pivot tables. Excel builds them from the source data when it
 * opens the file; other applications may show them empty.
 */

const { Workbook, Format, PivotTable, PivotTableValueField } = require('@nazarkalytiuk/rusc-xlsx');

const workbook = new Workbook();

// --- Source data ---
const headers = ['Region', 'Item', 'Volume', 'Month'];
const rows = [
  ['East', 'Apple', 9000, 'July'],
  ['West', 'Pear', 5000, 'July'],
  ['North', 'Apple', 3000, 'August'],
  ['East', 'Grape', 8000, 'August'],
  ['West', 'Apple', 6000, 'September'],
  ['North', 'Pear', 4000, 'September'],
  ['East', 'Pear', 7000, 'October'],
  ['South', 'Grape', 2000, 'October'],
];
workbook.addWorksheet('Data').writeRow(0, 0, headers, new Format().setBold()).writeRows(1, 0, rows);

// --- Volume by region and item, with a filter for the month ---
const volume = new PivotTableValueField('Volume').setNumFormat('#,##0');
const byRegion = new PivotTable()
  .setDataSource('Data', 0, 0, rows.length, headers.length - 1)
  .addRowField('Region')
  .addColumnField('Item')
  .addFilterField('Month')
  .addValueField(volume);
workbook.addWorksheet('By Region').addPivotTable(0, 0, byRegion);

// --- Two row fields in the tabular layout, with several functions ---
const details = new PivotTable()
  .setDataSource('Data!A1:D9')
  .addRowField('Region')
  .addRowField('Month')
  .addValueField(volume)
  .addValueField(
    new PivotTableValueField('Volume')
      .setFunction('average')
      .setCustomName('Average volume')
      .setNumFormat('#,##0.0'),
  )
  .addValueField(new PivotTableValueField('Item').setFunction('count').setCustomName('Sales'))
  .setLayout('tabular')
  .setStyle('medium9');
workbook.addWorksheet('Details').addPivotTable(2, 0, details);

// --- Two pivot tables side by side, without grand totals ---
const byItem = new PivotTable()
  .setDataSource('Data!A1:D9')
  .addRowField('Item')
  .addValueField(volume)
  .setColumnGrandTotals(false)
  .setStyle('light18');
const byMonth = new PivotTable()
  .setDataSource('Data!A1:D9')
  .addRowField('Month')
  .addValueField(volume)
  .setColumnGrandTotals(false)
  .setStyle('dark3');
workbook.addWorksheet('Side by Side').addPivotTable(2, 0, byItem).addPivotTable(2, 4, byMonth);

// --- Source data in constant memory mode: its headers must be named ---
workbook.addWorksheetWithConstantMemory('Large Data').writeRow(0, 0, headers).writeRows(1, 0, rows);
const largest = new PivotTable()
  .setDataSource('Large Data!A1:D9')
  .setFieldNames(headers)
  .addRowField('Region')
  .addValueField(new PivotTableValueField('Volume').setFunction('max').setCustomName('Largest'));
workbook.addWorksheet('Largest').addPivotTable(2, 0, largest);

workbook.save('pivot-tables.xlsx');
console.log('Created pivot-tables.xlsx with 5 pivot tables on 4 worksheets');
