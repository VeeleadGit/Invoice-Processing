import assert from "node:assert/strict";
import { test } from "node:test";
import { salesOrderColumns, salesOrderInInvoices } from "../src/services/salesOrders";

test("a sales order is listed in Invoices with its own id, dates and items", () => {
  const order = {
    CustomerName: "Contoso", CustomerID: "C1", CustomerPONumber: "PO-1", QuotationNumber: "", OrderAmount: 100,
    Currency: "INR", OrderDate: "2026-12-30", DeliveryDate: "",
  };
  const row = salesOrderInInvoices("7", salesOrderColumns(order, [{ description: "Desk", quantity: 2, unitPrice: 50 }] as never));
  assert.equal(row.Title, "SLS-000007");
  assert.equal(row.SalesOrderID, "SLS-000007");
  assert.equal(row.RecordType, "Sales order");
  assert.equal(row.SalesOrderNumber, "SO-PO-1");
  assert.equal(row.SalesOrderDate, "2026-12-30T12:00:00Z");
  assert.equal(row.DeliveryDate, null);
  assert.equal(row.SalesOrderItems, "Desk | 2 | 50");
});
