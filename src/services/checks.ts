import { ListItem } from "../shared/lists";
import { Rules } from "../shared/rules";
import { text } from "../shared/values";

export const CURRENCIES = ["INR", "USD", "EUR", "GBP"];
/** Stands in for a required SharePoint column whose value could not be read. */
export const UNKNOWN = "UNKNOWN";

/** The invoice values, named like the columns of the Invoices list. */
export interface InvoiceData {
  InvoiceNumber: string;
  SupplierName: string;
  SupplierTaxID: string;
  InvoiceDate: string; // YYYY-MM-DD, or ""
  PONumber: string;
  Currency: string;
  Subtotal: number;
  Discount: number;
  TaxAmount: number;
  TotalAmount: number;
  CostCentre: string;
  GLAccount: string;
}

export type Stage = "Validation" | "AI Extraction" | "Duplicate Check" | "PO Matching";

export interface CheckResult {
  /** The first stage that failed; undefined when every check passed. */
  failedStage?: Stage;
  problems: string[];
  po?: ListItem;
  duplicateOf?: string;
  costCentre: string;
  glAccount: string;
}

const plain = (value: unknown): string => text(value).toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");

/** Same invoice number written with or without spaces and dashes. */
export const invoiceNumberKey = (value: string): string => plain(value);

export interface CheckInput {
  purchaseOrders: ListItem[];
  /** Other invoices with the same invoice number. */
  sameNumber: ListItem[];
  rules: Rules;
  /** AI confidence; leave out when a person has checked the values. */
  confidence?: number;
  today?: string;
}

export function checkInvoice(data: InvoiceData, input: CheckInput): CheckResult {
  const problems: { stage: Stage; message: string }[] = [];
  const fail = (stage: Stage, message: string) => problems.push({ stage, message });
  const today = input.today ?? new Date().toISOString().slice(0, 10);

  if (!data.InvoiceNumber || data.InvoiceNumber === UNKNOWN) fail("Validation", "Invoice number is missing");
  if (!data.SupplierName || data.SupplierName === UNKNOWN) fail("Validation", "Supplier name is missing");
  if (!data.InvoiceDate) fail("Validation", "Invoice date is missing");
  else if (data.InvoiceDate > today) fail("Validation", "Invoice date is in the future");
  if (!(data.TotalAmount > 0)) fail("Validation", "Total amount is missing");
  if (!CURRENCIES.includes(data.Currency)) fail("Validation", `Currency ${data.Currency || "unknown"} is not supported`);
  // Some invoices print the subtotal before the discount and some after it.
  const addsUp = (subtotal: number) => Math.abs(subtotal + data.TaxAmount - data.TotalAmount) <= 1;
  if (data.Subtotal > 0 && !addsUp(data.Subtotal - data.Discount) && !addsUp(data.Subtotal)) {
    fail("Validation", "Subtotal, discount and tax do not add up to the total");
  }
  if (input.confidence !== undefined && input.confidence < input.rules.AI_CONFIDENCE_THRESHOLD) {
    fail("AI Extraction", `AI confidence ${input.confidence}% is below ${input.rules.AI_CONFIDENCE_THRESHOLD}%`);
  }

  // The same number from another supplier is a different invoice. The supplier is told apart by name or tax number.
  const taxId = plain(data.SupplierTaxID);
  const duplicate = input.sameNumber.find(
    ({ fields }) =>
      text(fields.ApprovalStatus) !== "Rejected" &&
      (plain(fields.SupplierName) === plain(data.SupplierName) || (taxId !== "" && plain(fields.SupplierTaxID) === taxId))
  );
  if (duplicate) fail("Duplicate Check", `Duplicate of ${text(duplicate.fields.Title)}`);

  let po: ListItem | undefined;
  if (data.PONumber) {
    po = input.purchaseOrders.find((p) => plain(p.fields.Title) === plain(data.PONumber));
    if (!po) fail("PO Matching", `Purchase order ${data.PONumber} not found`);
    else {
      const { fields } = po;
      if (plain(fields.SupplierName) && plain(fields.SupplierName) !== plain(data.SupplierName)) {
        fail("PO Matching", "Purchase order belongs to another supplier");
      }
      if (!["Open", "Partially Received", "Fully Received"].includes(text(fields.POStatus))) {
        fail("PO Matching", `Purchase order is ${text(fields.POStatus)}`);
      }
      if (text(fields.POCurrency) !== data.Currency) fail("PO Matching", "Currency differs from the purchase order");
      if (data.TotalAmount > Number(fields.POAmount) * (1 + input.rules.PRICE_TOLERANCE_PCT / 100)) {
        fail("PO Matching", `Total is above the purchase order amount of ${Number(fields.POAmount)}`);
      }
    }
  }

  const costCentre = data.CostCentre || text(po?.fields.CostCentre) || input.rules.DEFAULT_COST_CENTRE;
  const glAccount = data.GLAccount || text(po?.fields.GLAccount) || input.rules.DEFAULT_GL_ACCOUNT;
  if (!costCentre) fail("PO Matching", "Missing cost centre");
  if (!glAccount) fail("PO Matching", "Missing GL account");

  return {
    failedStage: problems[0]?.stage,
    problems: problems.map((problem) => problem.message),
    po,
    duplicateOf: duplicate ? text(duplicate.fields.Title) : undefined,
    costCentre,
    glAccount,
  };
}
