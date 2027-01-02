import { createItem, equals, getItems, updateItem } from "../shared/lists";
import { text } from "../shared/values";
import { ReadLine } from "./erp";
import { OrderData, ORDER_CURRENCIES } from "./orders";

/*
 * Our own sales order for an approved customer order: a row in SalesOrders, and the same order in Invoices
 * (RecordType "Sales order"), where the screens also list it.
 */

const LIST = "SalesOrders";
const NOTE = "Business Central sales order";

export const salesOrderNumber = (customerPO: string): string => `SO-${customerPO}`.slice(0, 255);

export function salesOrderColumns(order: OrderData, lines: ReadLine[]) {
  const number = salesOrderNumber(order.CustomerPONumber);
  return {
    Title: number,
    SalesOrderNumber: number,
    CustomerName: order.CustomerName,
    CustomerPONumber: order.CustomerPONumber,
    OrderDate: `${order.OrderDate}T12:00:00Z`,
    DeliveryDate: order.DeliveryDate ? `${order.DeliveryDate}T12:00:00Z` : null,
    TotalAmount: order.OrderAmount,
    Currency: ORDER_CURRENCIES.includes(order.Currency) ? order.Currency : "INR",
    SalesOrderStatus: "Open",
    OrderItems: lines.map((line) => [line.description, line.quantity, line.unitPrice].map((part) => part ?? "").join(" | ")).join("\n"),
    Notes: [order.CustomerID && `Customer ID: ${order.CustomerID}`, order.QuotationNumber && `Quotation ref: ${order.QuotationNumber}`]
      .filter(Boolean)
      .join("\n"),
  };
}

export const salesOrderId = (salesOrderRowId: string): string => `SLS-${salesOrderRowId.padStart(6, "0")}`;

/** The Invoices row that shows a sales order, from the columns of its SalesOrders row. */
export function salesOrderInInvoices(salesOrderRowId: string, fields: Record<string, unknown>) {
  const id = salesOrderId(salesOrderRowId);
  return {
    Title: id,
    RecordType: "Sales order",
    SalesOrderID: id,
    SalesOrderNumber: fields.SalesOrderNumber,
    CustomerName: fields.CustomerName,
    CustomerPONumber: fields.CustomerPONumber,
    SalesOrderDate: fields.OrderDate,
    DeliveryDate: fields.DeliveryDate ?? null,
    SalesOrderStatus: fields.SalesOrderStatus,
    SalesOrderItems: fields.OrderItems,
    TotalAmount: fields.TotalAmount,
    Currency: fields.Currency,
    ProcessingStatus: "ERP Posting",
  };
}

/** The row for this sales order in Invoices. The screens may have added it already; it is then left as it is. */
async function invoicesRow(salesOrderRowId: string, fields: Record<string, unknown>): Promise<string> {
  const found = (await getItems("Invoices", equals("SalesOrderID", salesOrderId(salesOrderRowId))))[0];
  return (found ?? (await createItem("Invoices", salesOrderInInvoices(salesOrderRowId, fields)))).id;
}

export interface SalesOrderRow {
  id: string;
  invoiceRowId: string;
  status: string;
  notes: string;
}

/** The sales order for this customer order, saved as Open when there is none yet. Another one is never changed here. */
export async function ensureSalesOrder(order: OrderData, lines: ReadLine[]): Promise<SalesOrderRow> {
  const fields = salesOrderColumns(order, lines);
  const found = (await getItems(LIST, equals("SalesOrderNumber", fields.SalesOrderNumber))).find(
    (row) => text(row.fields.CustomerName).toLowerCase() === order.CustomerName.toLowerCase()
  );
  const row = found ?? (await createItem(LIST, fields));
  const saved: Record<string, unknown> = found ? found.fields : fields;
  return {
    id: row.id,
    invoiceRowId: await invoicesRow(row.id, saved),
    status: text(saved.SalesOrderStatus),
    notes: text(saved.Notes),
  };
}

/** Records the Business Central number on both rows and marks an open sales order Confirmed. */
export async function confirmSalesOrder(row: SalesOrderRow, number: string): Promise<void> {
  const now = new Date().toISOString();
  const status = row.status === "Open" ? { SalesOrderStatus: "Confirmed" } : {};
  await updateItem(LIST, row.id, {
    ...status,
    ERPDocumentNumber: number,
    ERPPostingDate: now,
    Notes: row.notes.includes(NOTE) ? row.notes : `${row.notes}\n${NOTE} ${number}`.trim(),
  });
  await updateItem("Invoices", row.invoiceRowId, {
    ...status,
    ProcessingStatus: "Completed",
    ERPVoucherNumber: number,
    ERPPostingDate: now,
  });
}
