import { parseRange } from '../core/cell-ref';
import { formatCellValue } from '../format';
import type { ParsedCell, ParsedSheet } from '../reader';

export interface SheetToHtmlOptions {
  id?: string;
  editable?: boolean;
  header?: string;
  footer?: string;
}

const ENTITIES: Readonly<Record<string, string>> = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  "'": '&#39;',
};

const escapeHtml = (text: string): string =>
  text.replace(/[&<>"']/g, character => ENTITIES[character]);

const SAFE_LINK = /^(?:https?:|mailto:)/i;

const cellText = (cell: ParsedCell | undefined, numberFormat: string | undefined): string => {
  if (!cell || cell.type === 'empty') return '';
  if (cell.type === 'error') return cell.value;
  return formatCellValue(cell.value, numberFormat);
};

export function sheetToHtml(
  sheet: Pick<ParsedSheet, 'data'> &
    Partial<Pick<ParsedSheet, 'mergeCells' | 'styles' | 'hyperlinks'>>,
  { id, editable = false, header = '', footer = '' }: SheetToHtmlOptions = {}
): string {
  const spans = new Map<string, { rows: number; columns: number }>();
  const covered = new Set<string>();
  let height = sheet.data.length;
  let width = sheet.data.reduce((widest, row) => Math.max(widest, row?.length ?? 0), 0);

  for (const reference of sheet.mergeCells ?? []) {
    const { start, end } = parseRange(reference);
    spans.set(`${start.row}-${start.col}`, {
      rows: end.row - start.row + 1,
      columns: end.col - start.col + 1,
    });
    for (let row = start.row; row <= end.row; row++) {
      for (let column = start.col; column <= end.col; column++) {
        if (row !== start.row || column !== start.col) covered.add(`${row}-${column}`);
      }
    }
    height = Math.max(height, end.row + 1);
    width = Math.max(width, end.col + 1);
  }

  const links = new Map<string, string>();
  for (const link of sheet.hyperlinks ?? []) {
    if (link.url && SAFE_LINK.test(link.url)) {
      const { start } = parseRange(link.range);
      links.set(`${start.row}-${start.col}`, link.url);
    }
  }

  const rows: string[] = [];
  for (let row = 0; row < height; row++) {
    const cells: string[] = [];
    for (let column = 0; column < width; column++) {
      const key = `${row}-${column}`;
      if (covered.has(key)) continue;
      let content = escapeHtml(
        cellText(sheet.data[row]?.[column], sheet.styles?.[key]?.numberFormat)
      ).replace(/\r?\n/g, '<br/>');
      const url = links.get(key);
      if (url) content = `<a href="${escapeHtml(url)}">${content}</a>`;
      if (editable) content = `<span contenteditable="true">${content}</span>`;
      const span = spans.get(key);
      const attributes =
        (span && span.rows > 1 ? ` rowspan="${span.rows}"` : '') +
        (span && span.columns > 1 ? ` colspan="${span.columns}"` : '');
      cells.push(`<td${attributes}>${content}</td>`);
    }
    rows.push(`<tr>${cells.join('')}</tr>`);
  }

  const table = `<table${id === undefined ? '' : ` id="${escapeHtml(id)}"`}>${rows.join('')}</table>`;
  return `${header}${table}${footer}`;
}
