import { test } from "node:test";
import assert from "node:assert/strict";
import { overdue } from "../src/functions/approvalSlaTimer";
import { applyChanges, notNow } from "../src/functions/invoiceActions";
import { applyOrderChanges } from "../src/functions/orderActions";
import { notPostable } from "../src/functions/postErp";
import { orderProblems, toOrder } from "../src/services/orders";
import { ExtractedDocument } from "../src/services/openaiExtractor";
import { checkInvoice, InvoiceData } from "../src/services/checks";
import { fileKind } from "../src/services/intake";
import { watchedAddress } from "../src/services/subscriptions";
import { chooseApprover } from "../src/services/workflow";
import { DEFAULT_RULES } from "../src/shared/rules";
import { mayAct } from "../src/shared/users";

const item = (id: string, fields: Record<string, unknown>) => ({ id, fields });
const purchaseOrders = [
  item("7", { Title: "PO-1", SupplierName: "Aster Packaging", POAmount: 11800, POCurrency: "INR", POStatus: "Open", CostCentre: "CC-1", GLAccount: "500" }),
];
const data: InvoiceData = {
  InvoiceNumber: "A-1", SupplierName: "Aster Packaging", SupplierTaxID: "", InvoiceDate: "2026-12-01", PONumber: "PO-1",
  Currency: "INR", Subtotal: 10000, Discount: 0, TaxAmount: 1800, TotalAmount: 11800, CostCentre: "", GLAccount: "",
};
const run = (changes: Partial<InvoiceData>, extra = {}) =>
  checkInvoice({ ...data, ...changes }, { purchaseOrders, sameNumber: [], rules: DEFAULT_RULES, today: "2026-12-28", ...extra });

test("a matching invoice passes and takes its coding from the purchase order", () => {
  const result = run({});
  assert.deepEqual(result.problems, []);
  assert.equal(result.costCentre, "CC-1");
});

test("a discount is taken into account, whichever way the subtotal is printed", () => {
  assert.deepEqual(run({ Subtotal: 10500, Discount: 500 }).problems, []);
  assert.deepEqual(run({ Discount: 500 }).problems, []);
  assert.equal(run({ Subtotal: 10500 }).failedStage, "Validation");
});

test("each kind of problem stops at its stage", () => {
  assert.equal(run({ InvoiceDate: "" }).failedStage, "Validation");
  assert.equal(run({ TaxAmount: 0 }).failedStage, "Validation");
  assert.equal(run({}, { confidence: 40 }).failedStage, "AI Extraction");
  assert.equal(run({ SupplierName: "Nobody", PONumber: "" }).failedStage, "PO Matching"); // no cost centre
  assert.equal(run({ SupplierName: "Nobody", PONumber: "", CostCentre: "C", GLAccount: "G" }).failedStage, undefined);
  assert.equal(run({ SupplierName: "Nobody" }).failedStage, "PO Matching");
  assert.equal(run({ PONumber: "PO-9" }).failedStage, "PO Matching");
  assert.equal(run({ Subtotal: 20000, TotalAmount: 21800 }).failedStage, "PO Matching");
  const sameNumber = [item("3", { Title: "INV-3", SupplierName: "Aster Packaging" })];
  assert.equal(run({}, { sameNumber }).duplicateOf, "INV-3");
});

test("roles and limits decide who may act and who approves", () => {
  const userRoles = [
    item("1", { UserAccountLookupId: "5", IsActive: true, AppRole: "AP Manager", ApprovalLimit: 1000 }),
    item("2", { UserAccountLookupId: "6", IsActive: true, AppRole: "CFO" }),
  ];
  const users = [{ id: "5", email: "a@x", name: "A" }, { id: "6", email: "b@x", name: "B" }];
  assert.equal(chooseApprover(500, "", users, userRoles, DEFAULT_RULES)?.id, "5");
  assert.equal(chooseApprover(5000, "", users, userRoles, DEFAULT_RULES)?.id, "6");
  const actor = { ...users[0], roles: [{ role: "AP Manager", limit: 1000 }] };
  assert.ok(mayAct(actor, ["AP Manager"], 1000));
  assert.ok(!mayAct(actor, ["AP Manager"], 1001));
  assert.ok(!mayAct(actor, ["Admin"]));
});

test("actions, corrections and posting respect the invoice's step", () => {
  assert.equal(notNow("approve", "Approval", "Pending"), undefined);
  assert.ok(notNow("approve", "Supplier Match", "Pending"));
  assert.ok(notNow("reject", "Completed", "Approved"));
  assert.ok(notNow("correct", "Completed", "Rejected"));
  assert.equal(applyChanges(data, { TotalAmount: 5, Currency: "usd" }).data.Currency, "USD");
  assert.equal(applyChanges(data, { ApprovalStatus: "Approved" }).errors.length, 1);
  assert.equal(applyChanges(data, { TotalAmount: "5" }).errors.length, 1);
  const ready = { ProcessingStatus: "ERP Posting", ApprovalStatus: "Approved" };
  assert.equal(notPostable(item("1", ready)), undefined);
  assert.ok(notPostable(item("1", { ...ready, ApprovalStatus: "Pending" })));
  assert.ok(notPostable(item("1", { ...ready, ERPVoucherNumber: "V-1" })));
});

test("late approvals, file types and watched mailboxes", () => {
  const row = item("1", { RequestedDate: "2026-12-01T00:00:00Z", SLAHours: 24 });
  assert.equal(overdue(row, DEFAULT_RULES, new Date("2026-12-01T23:00:00Z")), undefined);
  assert.equal(overdue(row, DEFAULT_RULES, new Date("2026-12-02T01:00:00Z")), "remind");
  assert.equal(overdue(row, DEFAULT_RULES, new Date("2026-12-04T01:00:00Z")), "escalate");
  assert.equal(fileKind(Buffer.from("%PDF-1.4"))?.fileType, "PDF");
  assert.equal(fileKind(Buffer.from("hello")), undefined);
  assert.equal(watchedAddress("/users/A@x.com/mailFolders('inbox')/messages"), "a@x.com");
});


test("a customer order is read into its columns and checked", () => {
  const order = toOrder({
    customerName: "Acme", poNumber: "CPO-1", total: 500, currency: "inr", invoiceDate: "2026-12-01", deliveryDate: "soon",
    customerId: null, quotationNumber: "QT-1",
  } as ExtractedDocument);
  assert.deepEqual(orderProblems(order), []);
  assert.equal(order.DeliveryDate, "");
  assert.equal(orderProblems({ ...order, OrderAmount: 0, Currency: "GBP" }).length, 2);
  assert.equal(applyOrderChanges(order, { ApprovalStatus: "Approved" }).errors.length, 1);
});
