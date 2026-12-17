import fs from 'node:fs';
import { ExcelWriter, dataValidation } from 'excel-bridge';

const header = { bold: true, background: '#4472C4', color: '#FFFFFF', border: { bottom: 'medium' } };
const money = { numberFormat: '#,##0.00' };

const orders = [
  { id: 1001, customer: 'Northwind', placed: new Date(2024, 0, 15), quantity: 3, unitPrice: 249.5, status: 'Shipped' },
  { id: 1002, customer: 'Contoso', placed: new Date(2024, 0, 16), quantity: 12, unitPrice: 19.99, status: 'Open' },
  { id: 1003, customer: 'Fabrikam', placed: new Date(2024, 0, 18), quantity: 1, unitPrice: 1299, status: 'Open' },
  { id: 1004, customer: 'Tailspin', placed: new Date(2024, 0, 21), quantity: 7, unitPrice: 54.25, status: 'Cancelled' },
];

const headerRow = ['Order', 'Customer', 'Placed', 'Quantity', 'Unit price', 'Total', 'Status'];
const firstDataRow = 2;
const lastDataRow = orders.length + 1;
const sumRowIndex = orders.length + 1;

const data = [
  headerRow,
  ...orders.map((order, index) => {
    const row = index + firstDataRow;
    return [order.id, order.customer, order.placed, order.quantity, order.unitPrice, { formula: `D${row}*E${row}` }, order.status];
  }),
  [null, null, null, null, 'Sum', { formula: `SUM(F${firstDataRow}:F${lastDataRow})` }, null],
];

const styles = {};
headerRow.forEach((_, column) => {
  styles[`0-${column}`] = header;
});
for (let row = 1; row < sumRowIndex; row++) {
  styles[`${row}-4`] = money;
  styles[`${row}-5`] = money;
  styles[`${row}-2`] = { numberFormat: 'yyyy-mm-dd' };
}
styles[`${sumRowIndex}-4`] = { bold: true, align: 'right' };
styles[`${sumRowIndex}-5`] = { ...money, bold: true, border: { top: 'thin', bottom: 'double' } };

const report = {
  data,
  styles,
  validations: [dataValidation.list(`G${firstDataRow}:G${lastDataRow}`, ['Open', 'Shipped', 'Cancelled'])],
  conditionalFormats: [
    {
      type: 'cellValue',
      range: `G${firstDataRow}:G${lastDataRow}`,
      operator: 'equal',
      value: 'Cancelled',
      style: { background: '#FFC7CE', color: '#9C0006' },
    },
  ],
  options: {
    name: 'Orders',
    freezePane: { row: 1 },
    columnWidths: [10, 18, 12, 10, 12, 12, 12],
    autoFilter: { range: `A1:G${lastDataRow}` },
  },
};

const notes = {
  data: [['Notes'], ['Totals are formulas, so Excel recalculates them when the file opens.']],
  styles: { '0-0': { bold: true, fontSize: 14 } },
  options: { name: 'Notes', columnWidths: [70] },
};

const outputPath = 'orders-report.xlsx';
const bytes = new ExcelWriter({ creator: 'excel-bridge example', title: 'Orders report' }).createWorkbookBuffer([report, notes]);
fs.writeFileSync(outputPath, bytes);
console.log(`Wrote ${outputPath} (${bytes.byteLength} bytes)`);
