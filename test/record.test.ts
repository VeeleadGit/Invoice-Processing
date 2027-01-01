import { test } from "node:test";
import assert from "node:assert/strict";
import { attachmentName, documentYear, folderOf, libraryOf } from "../src/services/intake";
import { headerOf, statusOf } from "../src/services/record";

test("each document gets its own folder, under the invoice's own year", () => {
  assert.equal(documentYear("2027-01-05", "2026-12-28T10:00:00Z"), "2027");
  assert.equal(documentYear("", "2026-12-28T10:00:00Z"), "2026");
  assert.equal(documentYear("0207-01-05", "2026-12-28T10:00:00Z"), "2026");
  assert.equal(folderOf("INV-2027-000031"), "records/2027/INV-2027-000031");
  assert.equal(folderOf("ORD-5018"), "ORD-5018");
  assert.equal(libraryOf("ORD-5018"), "OrderDocuments");
});

test("an attachment keeps its name, made safe for a path", () => {
  const key = "abcdef0123456789";
  assert.equal(attachmentName(key, "My bill #4 (June).PDF", "pdf"), "abcdef01-My_bill_4_June_.pdf");
  assert.equal(attachmentName(key, "../../config/access.json", "pdf"), "abcdef01-access.pdf");
  assert.equal(attachmentName(key, "", "png"), "abcdef01-document.png");
});

test("the record shows the step and keeps what was read when a person changes a value", () => {
  assert.equal(statusOf("Approval", "Pending"), "AwaitingApproval");
  assert.equal(statusOf("Completed", "Rejected"), "ClosedManual");
  assert.equal(statusOf("Supplier Match", "Pending"), "InReview");
  const header = headerOf({ total: 120, currency: "INR" }, { total: 100, currency: "INR" }, 0.9, true) as Record<string, Record<string, unknown>>;
  assert.equal(header.total.source, "corrected");
  assert.equal(header.total.originalValue, 100);
  assert.equal(header.currency.source, "extracted");
});
