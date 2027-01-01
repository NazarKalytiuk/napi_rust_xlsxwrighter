import { afterEach, beforeEach, describe, expect, it, test } from 'vitest';
import { Format, Formula, Workbook, Table, TableColumn } from '../wrapper.ts';
import fs from 'node:fs';
import { cleanupTestOutput, readCellStyle, readXlsxPart } from './test-helpers.mjs';

describe('Tables', () => {
  let workbook, worksheet;

  beforeEach(() => {
    workbook = new Workbook();
    worksheet = workbook.addWorksheet('Tables');
  });

  afterEach(() => cleanupTestOutput('test-tables.xlsx'));

  describe('Table Creation', () => {
    it('should create a basic table', () => {
      // Add sample data
      worksheet.write(0, 0, 'Product');
      worksheet.write(0, 1, 'Sales');
      worksheet.write(1, 0, 'Widget A');
      worksheet.write(1, 1, 100);
      worksheet.write(2, 0, 'Widget B');
      worksheet.write(2, 1, 200);

      const table = new Table();
      expect(() => {
        worksheet.addTable(0, 0, 2, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
      expect(fs.existsSync('test-tables.xlsx')).toBe(true);
    });

    it('should create a table with custom name', () => {
      worksheet.write(0, 0, 'Product');
      worksheet.write(0, 1, 'Price');
      worksheet.write(1, 0, 'Item 1');
      worksheet.write(1, 1, 29.99);

      const table = new Table();
      table.setName('PriceTable');

      expect(() => {
        worksheet.addTable(0, 0, 1, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should create a table with custom style', () => {
      worksheet.write(0, 0, 'Name');
      worksheet.write(0, 1, 'Value');
      worksheet.write(1, 0, 'A');
      worksheet.write(1, 1, 10);

      const table = new Table();
      table.setStyle(12); // Medium style 12

      expect(() => {
        worksheet.addTable(0, 0, 1, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });
  });

  describe('Table Formatting', () => {
    it('should set header row', () => {
      worksheet.write(0, 0, 'Header');
      worksheet.write(1, 0, 'Data');

      const table = new Table();
      table.setHeaderRow(true);

      expect(() => {
        worksheet.addTable(0, 0, 1, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should set total row', () => {
      worksheet.write(0, 0, 'Values');
      worksheet.write(1, 0, 100);
      worksheet.write(2, 0, 200);

      const table = new Table();
      table.setTotalRow(true);

      expect(() => {
        worksheet.addTable(0, 0, 2, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should set banded rows', () => {
      worksheet.write(0, 0, 'Item');
      worksheet.write(1, 0, 'A');
      worksheet.write(2, 0, 'B');

      const table = new Table();
      table.setBandedRows(true);

      expect(() => {
        worksheet.addTable(0, 0, 2, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should set banded columns', () => {
      worksheet.write(0, 0, 'A');
      worksheet.write(0, 1, 'B');
      worksheet.write(1, 0, 1);
      worksheet.write(1, 1, 2);

      const table = new Table();
      table.setBandedColumns(true);

      expect(() => {
        worksheet.addTable(0, 0, 1, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should set first column formatting', () => {
      worksheet.write(0, 0, 'Name');
      worksheet.write(0, 1, 'Value');
      worksheet.write(1, 0, 'Total');
      worksheet.write(1, 1, 100);

      const table = new Table();
      table.setFirstColumn(true);

      expect(() => {
        worksheet.addTable(0, 0, 1, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should set last column formatting', () => {
      worksheet.write(0, 0, 'Item');
      worksheet.write(0, 1, 'Status');
      worksheet.write(1, 0, 'A');
      worksheet.write(1, 1, 'Complete');

      const table = new Table();
      table.setLastColumn(true);

      expect(() => {
        worksheet.addTable(0, 0, 1, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });
  });

  describe('Table Columns', () => {
    it('should create table with column headers', () => {
      worksheet.write(0, 0, 'Product');
      worksheet.write(0, 1, 'Price');
      worksheet.write(0, 2, 'Quantity');
      worksheet.write(1, 0, 'Widget');
      worksheet.write(1, 1, 19.99);
      worksheet.write(1, 2, 5);

      const col1 = new TableColumn();
      col1.setHeader('Product');

      const col2 = new TableColumn();
      col2.setHeader('Price');

      const col3 = new TableColumn();
      col3.setHeader('Quantity');

      const table = new Table();
      table.setColumns([col1, col2, col3]);

      expect(() => {
        worksheet.addTable(0, 0, 1, 2, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should add total row with sum function', () => {
      worksheet.write(0, 0, 'Values');
      worksheet.write(1, 0, 100);
      worksheet.write(2, 0, 200);
      worksheet.write(3, 0, 300);

      const col = new TableColumn();
      col.setHeader('Values').setTotalFunction('sum');

      const table = new Table();
      table.setTotalRow(true).setColumns([col]);

      expect(() => {
        worksheet.addTable(0, 0, 3, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should add total row with average function', () => {
      worksheet.write(0, 0, 'Scores');
      worksheet.write(1, 0, 85);
      worksheet.write(2, 0, 92);
      worksheet.write(3, 0, 88);

      const col = new TableColumn();
      col.setHeader('Scores').setTotalFunction('average');

      const table = new Table();
      table.setTotalRow(true).setColumns([col]);

      expect(() => {
        worksheet.addTable(0, 0, 3, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should add total row with count function', () => {
      worksheet.write(0, 0, 'Items');
      worksheet.write(1, 0, 'A');
      worksheet.write(2, 0, 'B');
      worksheet.write(3, 0, 'C');

      const col = new TableColumn();
      col.setHeader('Items').setTotalFunction('count');

      const table = new Table();
      table.setTotalRow(true).setColumns([col]);

      expect(() => {
        worksheet.addTable(0, 0, 3, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should add total row with max function', () => {
      worksheet.write(0, 0, 'Values');
      worksheet.write(1, 0, 50);
      worksheet.write(2, 0, 75);
      worksheet.write(3, 0, 100);

      const col = new TableColumn();
      col.setHeader('Values').setTotalFunction('max');

      const table = new Table();
      table.setTotalRow(true).setColumns([col]);

      expect(() => {
        worksheet.addTable(0, 0, 3, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should add total row with custom label', () => {
      worksheet.write(0, 0, 'Category');
      worksheet.write(1, 0, 'A');
      worksheet.write(2, 0, 'B');

      const col = new TableColumn();
      col.setHeader('Category').setTotalLabel('Total Items');

      const table = new Table();
      table.setTotalRow(true).setColumns([col]);

      expect(() => {
        worksheet.addTable(0, 0, 2, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });
  });

  describe('Method Chaining', () => {
    it('should chain table methods', () => {
      worksheet.write(0, 0, 'Name');
      worksheet.write(0, 1, 'Value');
      worksheet.write(1, 0, 'Item');
      worksheet.write(1, 1, 100);

      const table = new Table();
      table.setName('ChainedTable').setStyle(15).setBandedRows(true).setFirstColumn(true);

      expect(() => {
        worksheet.addTable(0, 0, 1, 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should chain column methods', () => {
      worksheet.write(0, 0, 'Sales');
      worksheet.write(1, 0, 1000);
      worksheet.write(2, 0, 2000);

      const col = new TableColumn();
      col.setHeader('Sales').setTotalFunction('sum');

      const table = new Table();
      table.setTotalRow(true).setColumns([col]);

      expect(() => {
        worksheet.addTable(0, 0, 2, 0, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });
  });

  describe('Real World Scenarios', () => {
    it('should create sales report table', () => {
      const headers = ['Product', 'Q1', 'Q2', 'Q3', 'Q4'];
      const data = [
        ['Widget A', 1000, 1200, 1100, 1300],
        ['Widget B', 800, 900, 950, 1000],
        ['Widget C', 1500, 1600, 1700, 1800],
      ];

      // Write headers
      headers.forEach((header, col) => worksheet.write(0, col, header));

      // Write data
      data.forEach((row, rowIndex) => {
        row.forEach((value, col) => {
          worksheet.write(rowIndex + 1, col, value);
        });
      });

      // Create columns
      const columns = headers.map((header, index) => {
        const col = new TableColumn();
        col.setHeader(header);
        if (index > 0) {
          col.setTotalFunction('sum');
        } else {
          col.setTotalLabel('Total');
        }
        return col;
      });

      const table = new Table();
      table.setName('QuarterlySales').setStyle(9).setTotalRow(true).setColumns(columns);

      expect(() => {
        worksheet.addTable(0, 0, data.length, headers.length - 1, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });

    it('should create employee roster table', () => {
      worksheet.write(0, 0, 'Name');
      worksheet.write(0, 1, 'Department');
      worksheet.write(0, 2, 'Salary');
      worksheet.write(1, 0, 'John Doe');
      worksheet.write(1, 1, 'Engineering');
      worksheet.write(1, 2, 75000);
      worksheet.write(2, 0, 'Jane Smith');
      worksheet.write(2, 1, 'Marketing');
      worksheet.write(2, 2, 65000);

      const table = new Table();
      table.setName('Employees').setStyle(21).setBandedRows(true);

      expect(() => {
        worksheet.addTable(0, 0, 2, 2, table);
        workbook.save('test-tables.xlsx');
      }).not.toThrow();
    });
  });
});

/** Saves a two-column table over A1:B3 and returns the table and sheet XML. */
function tableXml(table) {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet();
  worksheet.writeRow(0, 0, ['Item', 'Price']);
  worksheet.writeRow(1, 0, ['Apple', 2]);
  worksheet.addTable(0, 0, 2, 1, table);
  const xlsx = workbook.saveToBuffer();
  return {
    table: readXlsxPart(xlsx, 'xl/tables/table1.xml'),
    sheet: readXlsxPart(xlsx, 'xl/worksheets/sheet1.xml'),
  };
}

describe('Table XLSX output', () => {
  test.each([
    ['average', 'average', 101],
    ['count', 'count', 103],
    ['countNumbers', 'countNums', 102],
    ['max', 'max', 104],
    ['min', 'min', 105],
    ['stdDev', 'stdDev', 107],
    ['sum', 'sum', 109],
    ['var', 'var', 110],
  ])('writes the %s total function as %s with SUBTOTAL(%i)', (func, excelName, code) => {
    const table = new Table()
      .setTotalRow(true)
      .setColumns([new TableColumn().setHeader('Item'), new TableColumn().setTotalFunction(func)]);
    const { table: xml, sheet } = tableXml(table);
    expect(xml).toContain(`<tableColumn id="2" name="Price" totalsRowFunction="${excelName}"/>`);
    expect(sheet).toContain(`<f>SUBTOTAL(${code},[Price])</f>`);
  });

  test('writes a calculated column formula with the @ reference expanded', () => {
    const table = new Table().setColumns([
      new TableColumn().setHeader('Item'),
      new TableColumn().setFormula('[@Item]&"!"'),
    ]);
    const { table: xml, sheet } = tableXml(table);
    expect(xml).toContain(
      '<calculatedColumnFormula>[[#This Row],Item]&amp;"!"</calculatedColumnFormula>',
    );
    for (const cell of ['B2', 'B3']) {
      expect(sheet).toContain(`<c r="${cell}"><f>[[#This Row],Item]&amp;"!"</f>`);
    }
  });

  test.each(['none'])('%s removes a total function', (func) => {
    const column = new TableColumn().setTotalFunction('sum').setTotalFunction(func);
    const { table: xml, sheet } = tableXml(
      new Table().setTotalRow(true).setColumns([new TableColumn(), column]),
    );
    expect(xml).toContain('<tableColumn id="2" name="Price"/>');
    expect(sheet).not.toContain('SUBTOTAL');
  });

  test('writes a formula as total function, with its result', () => {
    const column = new TableColumn().setTotalFunction(
      new Formula('=SUM([Price])*1.2').setResult('2.4'),
    );
    const { table: xml, sheet } = tableXml(
      new Table().setTotalRow(true).setColumns([new TableColumn(), column]),
    );
    expect(xml).toContain(
      '<tableColumn id="2" name="Price" totalsRowFunction="custom"><totalsRowFormula>SUM([Price])*1.2</totalsRowFormula></tableColumn>',
    );
    expect(sheet).toContain('<c r="B3"><f>SUM([Price])*1.2</f><v>2.4</v></c>');
  });

  test('writes the label of a total', () => {
    const columns = [new TableColumn().setTotalLabel('Total'), new TableColumn()];
    const { table: xml } = tableXml(new Table().setTotalRow(true).setColumns(columns));
    expect(xml).toContain('<tableColumn id="1" name="Item" totalsRowLabel="Total"/>');
  });

  test.each([
    ['median', "Invalid table function: median. Use 'average'"],
    ['', 'Invalid table function'],
    [new Formula(''), 'a table total'],
  ])('rejects the total function %o', (func, message) => {
    expect(() => new TableColumn().setTotalFunction(func)).toThrow(
      expect.objectContaining({ code: 'InvalidArg', message: expect.stringContaining(message) }),
    );
  });

  test('writes the cached result of a calculated column', () => {
    const column = new TableColumn().setFormula(new Formula('=1+1').setResult('2'));
    const { table: xml, sheet } = tableXml(new Table().setColumns([new TableColumn(), column]));
    expect(xml).toContain('<calculatedColumnFormula>1+1</calculatedColumnFormula>');
    expect(sheet).toContain('<c r="B2"><f>1+1</f><v>2</v></c>');
  });

  test('turns the autofilter off and on', () => {
    expect(tableXml(new Table()).table).toContain('<autoFilter ref="A1:B3"/>');
    expect(tableXml(new Table().setAutofilter(false)).table).not.toContain('autoFilter');
    expect(tableXml(new Table().setAutofilter(false).setAutofilter(true)).table).toContain(
      '<autoFilter ref="A1:B3"/>',
    );
    expect(tableXml(new Table().setHeaderRow(false)).table).not.toContain('autoFilter');
  });

  test('rejects an autofilter without a header row', () => {
    const table = new Table().setHeaderRow(false);
    expect(() => table.setAutofilter(true)).toThrow(
      expect.objectContaining({
        code: 'InvalidArg',
        message: 'The autofilter of a table needs the header row: call setHeaderRow(true) first',
      }),
    );
    expect(tableXml(table.setAutofilter(false)).table).toContain('headerRowCount="0"');
  });

  test.each([
    ['standard', (workbook) => workbook.addWorksheet()],
    ['constant memory', (workbook) => workbook.addWorksheetWithConstantMemory()],
    ['low memory', (workbook) => workbook.addWorksheetWithLowMemory()],
  ])('formats the header, the cells and the total of a column on a %s worksheet', (_mode, add) => {
    const format = new Format().setNumFormat('0.00');
    const header = new Format().setBold();
    const column = new TableColumn()
      .setHeader('Price')
      .setFormula('=ROW()')
      .setTotalFunction('sum')
      .setFormat(format)
      .setHeaderFormat(header);
    // The column keeps copies.
    format.setNumFormat('0.000').setItalic();
    header.unsetBold().setItalic();
    const workbook = new Workbook();
    const columns = [new TableColumn().setHeader('Item'), column];
    add(workbook).addTable(0, 0, 3, 1, new Table().setTotalRow(true).setColumns(columns));
    workbook.saveToBuffer();
    const xlsx = workbook.saveToBuffer();

    expect(readCellStyle(xlsx, 'B1').font).toContain('<b/>');
    expect(readCellStyle(xlsx, 'B1').font).not.toContain('<i/>');
    for (const cell of ['B2', 'B3', 'B4']) {
      expect(readCellStyle(xlsx, cell).xf).toContain('numFmtId="164"');
    }
    const styles = readXlsxPart(xlsx, 'xl/styles.xml');
    expect(styles).toContain(
      '<dxfs count="1"><dxf><numFmt numFmtId="164" formatCode="0.00"/></dxf></dxfs>',
    );
    expect(readXlsxPart(xlsx, 'xl/tables/table1.xml')).toContain('name="Price"');
    expect(readXlsxPart(xlsx, 'xl/tables/table1.xml')).toContain('dataDxfId="0"');
  });
});
