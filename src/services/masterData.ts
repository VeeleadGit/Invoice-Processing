import { createItem, equals, getItems } from "../shared/lists";
import { loadRules } from "../shared/rules";
import { checkInvoice, InvoiceData, invoiceNumberKey } from "./checks";

/**
 * Before an invoice is checked, creates the purchase order it names when there is none. Nothing is added from a
 * duplicate or from values that could not be read properly. Returns notes for the approver.
 */
export async function ensurePurchaseOrder(data: InvoiceData, confidence?: number, invoiceId?: string): Promise<string[]> {
  const key = invoiceNumberKey(data.InvoiceNumber);
  const [purchaseOrders, sameNumber, rules] = await Promise.all([
    getItems("PurchaseOrders"),
    key ? getItems("Invoices", equals("InvoiceNumberKey", key)) : Promise.resolve([]),
    loadRules(),
  ]);
  const result = checkInvoice(data, {
    purchaseOrders,
    sameNumber: sameNumber.filter((other) => other.id !== invoiceId),
    rules,
    confidence,
  });
  if (result.duplicateOf || result.failedStage === "Validation" || result.failedStage === "AI Extraction") return [];

  const costCentre = data.CostCentre || rules.DEFAULT_COST_CENTRE;
  const glAccount = data.GLAccount || rules.DEFAULT_GL_ACCOUNT;
  const needsOrder = data.PONumber && !result.po && ["INR", "USD", "EUR"].includes(data.Currency);
  if (!needsOrder || !costCentre || !glAccount) return [];
  await createItem("PurchaseOrders", {
    Title: data.PONumber,
    SupplierName: data.SupplierName,
    OrderDate: `${data.InvoiceDate}T12:00:00Z`,
    POAmount: data.TotalAmount,
    POCurrency: data.Currency,
    POStatus: "Open",
    CostCentre: costCentre,
    GLAccount: glAccount,
    Notes: `Added from invoice ${data.InvoiceNumber}`,
  });
  return [`Purchase order ${data.PONumber} created from this invoice`];
}
