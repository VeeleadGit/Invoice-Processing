import { test } from "node:test";
import assert from "node:assert/strict";
import { matchParty, sumOf } from "../src/services/bc";
import { planLines } from "../src/services/erp";
import { salesOrderColumns } from "../src/services/salesOrders";
import { approvedByHand, editorMayApprove } from "../src/functions/approvedPickup";

const lines = [
  { description: "Desk", quantity: 6, unitPrice: 16500, amount: 99000 },
  { description: "Chair", quantity: 8, unitPrice: 7800, amount: 62400 },
  { description: "Storage", quantity: 4, unitPrice: 6200, amount: 24800 },
];
const net = (plan: ReturnType<typeof planLines>) => plan.lines.reduce((sum, line) => sum + line.quantity * line.price, 0) + plan.tax;

test("the invoice's lines, discount and tax add up to its total", () => {
  const plan = planLines(lines, { TotalAmount: 213124.52, TaxAmount: 32510.52, Discount: 5586 }, "Invoice 1");
  assert.equal(plan.lines.length, 4);
  assert.equal(plan.lines[3].price, -5586);
  assert.equal(Math.round(net(plan) * 100) / 100, 213124.52);
});

test("lines that no longer match the amounts are replaced by one line", () => {
  const plan = planLines(lines, { TotalAmount: 1180, TaxAmount: 180, Discount: 0 }, "Invoice 2");
  assert.deepEqual(plan.lines.map((line) => [line.description, line.quantity, line.price]), [["Invoice 2", 1, 1000]]);
  assert.equal(net(plan), 1180);
  assert.equal(planLines([], { TotalAmount: 500, TaxAmount: 0, Discount: 0 }, "x").lines[0].price, 500);
});

test("a vendor is found by tax number, then by name", () => {
  const rows = [{ number: "1", displayName: "Fabrikam, Inc.", taxRegistrationNumber: "" }, { number: "2", displayName: "Other", taxRegistrationNumber: "29AAA" }];
  assert.equal(matchParty(rows, "fabrikam inc", "")?.number, "1");
  assert.equal(matchParty(rows, "Fabrikam", "29aaa")?.number, "2");
  assert.equal(matchParty(rows, "Nobody", ""), undefined);
});

test("a document's total is added up from its lines", () => {
  assert.equal(sumOf([{ amountIncludingTax: 10000 }, { amountIncludingTax: 5000.5 }, {}], "amountIncludingTax"), 15000.5);
});

test("only a person's approval that was not sent yet is picked up", () => {
  const row = (fields: Record<string, unknown>, email?: string) => ({
    id: "1",
    fields: { ApprovalStatus: "Approved", ProcessingStatus: "ERP Posting", Modified: "2026-12-30T09:00:00Z", ...fields },
    lastModifiedBy: { user: email ? { email } : { displayName: "SharePoint App" } },
  });
  assert.equal(approvedByHand(row({}, "a@b.com"), "ERPVoucherNumber"), true);
  assert.equal(approvedByHand(row({ ProcessingStatus: "Approval" }, "a@b.com"), "ERPVoucherNumber"), true);
  assert.equal(approvedByHand(row({}), "ERPVoucherNumber"), false);
  assert.equal(approvedByHand(row({ ApprovalStatus: "Not Required" }, "a@b.com"), "ERPVoucherNumber"), true);
  assert.equal(approvedByHand(row({ ApprovalStatus: "Not Required", ProcessingStatus: "Approval" }, "a@b.com"), "ERPVoucherNumber"), false);
  assert.equal(approvedByHand(row({ ApprovalStatus: "Pending" }, "a@b.com"), "ERPVoucherNumber"), false);
  assert.equal(approvedByHand(row({ ERPVoucherNumber: "1" }, "a@b.com"), "ERPVoucherNumber"), false);
  assert.equal(approvedByHand(row({}, "a@b.com"), "ERPVoucherNumber", "2026-12-30T10:00:00Z"), false);
});

test("a sales order row is built from the customer order and its lines", () => {
  const row = salesOrderColumns(
    { CustomerName: "Acme", CustomerID: "C-1", CustomerPONumber: "PO-9", QuotationNumber: "", OrderAmount: 500, Currency: "INR", OrderDate: "2026-12-30", DeliveryDate: "" },
    [{ description: "Desk", quantity: 2, unitPrice: 250, amount: 500 }]
  );
  assert.equal(row.SalesOrderNumber, "SO-PO-9");
  assert.equal(row.OrderItems, "Desk | 2 | 250");
  assert.equal(row.Notes, "Customer ID: C-1");
  assert.equal(row.DeliveryDate, null);
});

test("only an approver with a high enough limit may approve by editing the list", () => {
  const users = [{ id: "7", email: "a@b.com", name: "A" }];
  const role = (AppRole: string, ApprovalLimit?: number) => [{ id: "1", fields: { UserAccountLookupId: "7", IsActive: true, AppRole, ApprovalLimit } }];
  const row = (email: string) => ({ id: "1", fields: { TotalAmount: 1000 }, lastModifiedBy: { user: { email } } });
  assert.equal(editorMayApprove(row("A@b.com"), users, role("AP Manager")), true);
  assert.equal(editorMayApprove(row("a@b.com"), users, role("AP Manager", 500)), false);
  assert.equal(editorMayApprove(row("a@b.com"), users, role("AP Processor")), false);
  assert.equal(editorMayApprove(row("x@b.com"), users, role("Admin")), false);
});
