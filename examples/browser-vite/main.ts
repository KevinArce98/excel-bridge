import { ExcelReader, ExcelWriter, downloadXlsx, isExcelBridgeError } from 'excel-bridge';
import type { ExcelData, ParsedCell } from 'excel-bridge';

const MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
const PREVIEW_ROWS = 20;

const downloadButton = document.querySelector<HTMLButtonElement>('#download')!;
const uploadInput = document.querySelector<HTMLInputElement>('#upload')!;
const status = document.querySelector<HTMLParagraphElement>('#status')!;
const preview = document.querySelector<HTMLTableElement>('#preview')!;

const header = { bold: true, background: '#4472C4', color: '#FFFFFF' };

downloadButton.addEventListener('click', () => {
  const sales: ExcelData = {
    data: [
      ['Product', 'Price', 'Qty', 'Total'],
      ['Laptop', 999.99, 5, { formula: 'B2*C2' }],
      ['Mouse', 29.99, 20, { formula: 'B3*C3' }],
      ['Keyboard', 79.99, 8, { formula: 'B4*C4' }],
    ],
    styles: { '0-0': header, '0-1': header, '0-2': header, '0-3': header },
    conditionalFormats: [{ type: 'colorScale', range: 'C2:C4', colors: ['#F8696B', '#FFEB84', '#63BE7B'] }],
    options: { name: 'Sales', freezePane: { row: 1 }, autoWidth: true },
  };
  downloadXlsx(new ExcelWriter().createWorkbook([sales]), 'sales');
});

const reader = new ExcelReader({ maxCells: 200_000, maxSheets: 20 });

const formatCell = (cell: ParsedCell): string => {
  if (cell.type === 'date') return cell.value.toLocaleDateString();
  if (cell.type === 'empty') return '';
  return String(cell.value);
};

uploadInput.addEventListener('change', async () => {
  const upload = uploadInput.files?.[0];
  preview.replaceChildren();
  status.textContent = '';
  if (!upload) return;
  if (upload.size > MAX_UPLOAD_BYTES) {
    status.textContent = 'The file is larger than 10 MB.';
    return;
  }
  try {
    const workbook = await reader.parseFromFile(upload);
    const [sheet] = workbook.sheets;
    sheet.data.slice(0, PREVIEW_ROWS).forEach(row => {
      const tableRow = preview.insertRow();
      row.forEach(cell => {
        tableRow.insertCell().textContent = formatCell(cell);
      });
    });
    status.textContent = `Sheet "${sheet.name}", ${sheet.data.length} rows. Showing up to ${PREVIEW_ROWS}.`;
  } catch (error) {
    status.textContent = isExcelBridgeError(error) ? `${error.code}: ${error.message}` : 'Could not read the file.';
  }
});
