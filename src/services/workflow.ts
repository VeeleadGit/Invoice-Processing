import { createItem, equals, getItem, getItems, ListItem, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { loadRules, Rules } from "../shared/rules";
import { rolesOf, SiteUser, siteUsers } from "../shared/users";
import { lookupId, text } from "../shared/values";
import { checkInvoice, CURRENCIES, InvoiceData, invoiceNumberKey, UNKNOWN } from "./checks";

/** The stored values of an Invoices item. */
export function readData({ fields }: ListItem): InvoiceData {
  return {
    InvoiceNumber: text(fields.InvoiceNumber),
    SupplierName: text(fields.SupplierName),
    SupplierTaxID: text(fields.SupplierTaxID),
    InvoiceDate: text(fields.InvoiceDate).slice(0, 10),
    PONumber: text(fields.PONumber),
    Currency: text(fields.Currency),
    Subtotal: Number(fields.Subtotal) || 0,
    Discount: Number(fields.Discount) || 0,
    TaxAmount: Number(fields.TaxAmount) || 0,
    TotalAmount: Number(fields.TotalAmount) || 0,
    CostCentre: text(fields.CostCentre),
    GLAccount: text(fields.GLAccount),
  };
}

/** The purchase order's manager, otherwise someone whose role and limit cover the amount. */
export function chooseApprover(
  amount: number,
  poManagerId: string,
  users: SiteUser[],
  userRoles: ListItem[],
  rules: Rules
): SiteUser | undefined {
  const manager = users.find((user) => user.id === poManagerId);
  if (manager) return manager;
  const order = amount > rules.APPROVAL_LIMIT ? ["Finance Manager", "CFO", "Admin"] : ["AP Manager", "Finance Manager", "CFO", "Admin"];
  for (const wanted of order) {
    const found = users.find((user) =>
      rolesOf(user.id, userRoles).some(({ role, limit }) => role === wanted && (limit === undefined || amount <= limit))
    );
    if (found) return found;
  }
  return undefined;
}

export async function pendingApprovals(documentId: string): Promise<ListItem[]> {
  return (await getItems("ApprovalWorkflow", equals("DocumentID", documentId))).filter(
    (row) => text(row.fields.ApprovalStatus) === "Pending"
  );
}

export async function requestApproval(
  documentId: string,
  approver: SiteUser,
  level: number,
  rules: Rules,
  documentType: "Invoice" | "Order" = "Invoice"
): Promise<void> {
  const now = new Date().toISOString();
  await createItem("ApprovalWorkflow", {
    Title: `APPR-${documentId}-${level}`,
    DocumentID: documentId,
    DocumentType: documentType,
    ApproverLevel: level,
    ApproverLookupId: lookupId(approver.id),
    ApprovalStatus: "Pending",
    RequestedDate: now,
    SLAHours: rules.APPROVAL_SLA_HOURS,
  });
}

export interface RouteOptions {
  confidence?: number;
  /** Things a person must look at that do not stop approval, such as crossed-out values. */
  warnings?: string[];
  actor?: string;
}

/**
 * Checks an invoice's values and moves it on: to an exception stage, to an approver, or straight to ERP posting.
 * Returns true when it is ready to post.
 */
export async function routeInvoice(item: ListItem, data: InvoiceData, options: RouteOptions = {}): Promise<boolean> {
  const documentId = text(item.fields.Title);
  const key = invoiceNumberKey(data.InvoiceNumber === UNKNOWN ? "" : data.InvoiceNumber);
  const [purchaseOrders, sameNumber, rules] = await Promise.all([
    getItems("PurchaseOrders"),
    key ? getItems("Invoices", equals("InvoiceNumberKey", key)) : Promise.resolve([]),
    loadRules(),
  ]);
  const result = checkInvoice(data, {
    purchaseOrders,
    sameNumber: sameNumber.filter((other) => other.id !== item.id && Number(other.id) < Number(item.id)),
    rules,
    confidence: options.confidence,
  });
  const warnings = options.warnings ?? [];
  const problems = [...result.problems];

  let stage: string = result.failedStage ?? "Approval";
  let approver: SiteUser | undefined;
  const autoApprove = !result.failedStage && !warnings.length && data.TotalAmount <= rules.AUTO_APPROVE_LIMIT;
  if (autoApprove) stage = "ERP Posting";
  else if (!result.failedStage) {
    const [users, userRoles] = await Promise.all([siteUsers(), getItems("UserRoles")]);
    approver = chooseApprover(data.TotalAmount, text(result.po?.fields.ApprovingManagerLookupId), users, userRoles, rules);
    if (!approver) problems.push("No approver is set up for this amount");
  }
  const waiting = stage === "Approval" && Boolean(approver);
  const exceptions = [...problems, ...warnings];

  // Earlier requests no longer describe these values.
  for (const row of await pendingApprovals(documentId)) {
    await updateItem("ApprovalWorkflow", row.id, { ApprovalStatus: "Returned for Information", ResponseDate: new Date().toISOString() });
  }

  await updateItem("Invoices", item.id, {
    ...data,
    InvoiceDate: data.InvoiceDate ? `${data.InvoiceDate}T12:00:00Z` : null,
    Currency: CURRENCIES.includes(data.Currency) ? data.Currency : "INR",
    InvoiceNumberKey: key,
    CostCentre: result.costCentre,
    GLAccount: result.glAccount,
    POLookupIDLookupId: lookupId(result.po?.id),
    DuplicateOfID: result.duplicateOf ?? "",
    ExceptionType: exceptions.join("; "),
    Priority: exceptions.length || data.TotalAmount > rules.APPROVAL_LIMIT ? "High" : "Medium",
    ProcessingStatus: stage,
    ApprovalStatus: autoApprove ? "Not Required" : "Pending",
    TouchlessFlag: autoApprove,
    AssignedToLookupId: lookupId(approver?.id),
    Owner: approver?.name ?? "Unassigned",
    ...(options.confidence === undefined ? {} : { AIConfidenceScore: options.confidence }),
  });
  if (waiting && approver) {
    const level = (await getItems("ApprovalWorkflow", equals("DocumentID", documentId))).length + 1;
    await requestApproval(documentId, approver, level, rules);
  }

  await writeLog({
    documentId,
    event: problems.length ? "Exception" : "Stage Change",
    actor: options.actor,
    from: text(item.fields.ProcessingStatus),
    to: stage,
    code: result.failedStage?.toUpperCase().replace(/ /g, "_"),
    description: exceptions.length
      ? exceptions.join("; ")
      : autoApprove
        ? "All checks passed; approval not required"
        : `All checks passed; waiting for ${approver?.name}`,
  });
  return autoApprove;
}

/** The invoice named by a list item id or its INV- number. */
export async function findInvoice(reference: string): Promise<ListItem | undefined> {
  const id = /^(?:INV-\d{4}-0*)?(\d+)$/.exec(reference)?.[1];
  if (!id) return undefined;
  const item = await getItem("Invoices", id);
  return item && (reference === id || text(item.fields.Title) === reference) ? item : undefined;
}
