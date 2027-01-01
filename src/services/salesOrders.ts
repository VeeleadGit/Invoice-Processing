import { createItem, equals, getItems, updateItem } from "../shared/lists";
import { text } from "../shared/values";
import { ReadLine } from "./erp";
import { OrderData, ORDER_CURRENCIES } from "./orders";

/* The SharePoint SalesOrders list: our own sales order for an approved customer order. */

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

/** The sales order for this customer order, saved as Open when there is none yet. Another one is never changed here. */
export async function ensureSalesOrder(order: OrderData, lines: ReadLine[]): Promise<{ id: string; status: string; notes: string }> {
  const fields = salesOrderColumns(order, lines);
  const found = (await getItems(LIST, equals("SalesOrderNumber", fields.SalesOrderNumber))).find(
    (row) => text(row.fields.CustomerName).toLowerCase() === order.CustomerName.toLowerCase()
  );
  const row = found ?? (await createItem(LIST, fields));
  return { id: row.id, status: found ? text(found.fields.SalesOrderStatus) : "Open", notes: found ? text(found.fields.Notes) : fields.Notes };
}

/** Marks an open sales order Confirmed and notes its Business Central number. */
export async function confirmSalesOrder(row: { id: string; status: string; notes: string }, number: string): Promise<void> {
  if (row.status !== "Open" || row.notes.includes(NOTE)) return;
  await updateItem(LIST, row.id, { SalesOrderStatus: "Confirmed", Notes: `${row.notes}\n${NOTE} ${number}`.trim() });
}
