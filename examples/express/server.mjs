import express from 'express';
import { Readable } from 'node:stream';
import { ExcelWriter, XLSX_CONTENT_TYPE, createExcelWorkbookStream } from 'excel-bridge';

const port = Number(process.env.PORT ?? 3000);
const app = express();

app.get('/', (req, res) => {
  res.type('html').send(`<!doctype html>
<title>excel-bridge with Express</title>
<h1>excel-bridge with Express</h1>
<ul>
  <li><a href="/report.xlsx">report.xlsx</a>: a small styled file built in memory</li>
  <li><a href="/big.xlsx">big.xlsx</a>: 100,000 rows streamed as they are written</li>
</ul>`);
});

app.get('/report.xlsx', (req, res) => {
  const header = { bold: true, background: '#4472C4', color: '#FFFFFF' };
  const bytes = new ExcelWriter().createWorkbookBuffer([
    {
      data: [
        ['Product', 'Price', 'Qty', 'Total'],
        ['Laptop', 999.99, 5, { formula: 'B2*C2' }],
        ['Mouse', 29.99, 20, { formula: 'B3*C3' }],
      ],
      styles: { '0-0': header, '0-1': header, '0-2': header, '0-3': header },
      options: { name: 'Sales', freezePane: { row: 1 }, autoWidth: true },
    },
  ]);
  res.type(XLSX_CONTENT_TYPE);
  res.attachment('report.xlsx');
  res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
});

function* generateRows() {
  yield ['Id', 'Name', 'Value'];
  for (let id = 1; id <= 100_000; id++) yield [id, `Row ${id}`, id * 2];
}

app.get('/big.xlsx', (req, res) => {
  res.type(XLSX_CONTENT_TYPE);
  res.attachment('big.xlsx');
  const rows = generateRows();
  Readable.from(createExcelWorkbookStream([{ name: 'Data', rows, freezePane: { row: 1 } }])).pipe(res);
});

app.listen(port, () => {
  console.log(`Listening on http://localhost:${port}`);
});
