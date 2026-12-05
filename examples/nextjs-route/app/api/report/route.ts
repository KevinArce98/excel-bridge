import { createExcelWorkbookStream, objectsToStreamingSheet, xlsxResponse } from 'excel-bridge';

interface Order {
  id: number;
  customer: string;
  total: number;
  placed: Date;
}

async function* loadOrders(): AsyncGenerator<Order> {
  for (let id = 1; id <= 1_000; id++) {
    yield { id, customer: `Customer ${id}`, total: id * 10, placed: new Date(2024, 0, 1 + (id % 28)) };
  }
}

export async function GET() {
  const sheet = objectsToStreamingSheet(
    loadOrders(),
    [
      { key: 'id', header: 'Order', width: 10 },
      { key: 'customer', header: 'Customer', width: 24 },
      { key: 'total', header: 'Total', width: 12 },
      { key: 'placed', header: 'Placed', width: 14 },
    ],
    { name: 'Orders', freezePane: { row: 1 }, headerStyle: { bold: true, background: '#D9E1F2' } }
  );
  return xlsxResponse(createExcelWorkbookStream([sheet]), 'orders');
}
