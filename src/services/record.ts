import { graph, graphBytes } from "../shared/graph";
import { equals, getItem, getItems, ListItem } from "../shared/lists";
import { siteUsers } from "../shared/users";
import { text } from "../shared/values";
import { UNKNOWN } from "./checks";
import { ReadLine } from "./erp";
import { Arrival, attachmentName, drive, fileKind, folderOf, libraryOf, storeDocument } from "./intake";
import { ExtractedDocument } from "./openaiExtractor";
import { findOrder, readOrder } from "./orders";
import { findInvoice, readData } from "./workflow";

/*
 * record.json sits beside the attachment in the document's folder, in the shape the site's application uses.
 * What was read from the file is written once; everything else is taken again from the lists whenever they change,
 * so the file never disagrees with them.
 */

const MADE_BY = "invoice-functions";

type Json = Record<string, unknown>;

const day = (value: unknown): string | null => text(value).slice(0, 10) || null;
const known = (value: unknown): unknown => (value === UNKNOWN || value === "" || value === undefined ? null : value);

async function readRecord(documentId: string): Promise<Json | undefined> {
  const root = await drive(libraryOf(documentId));
  try {
    return JSON.parse((await graphBytes(`${root}/root:/${folderOf(documentId)}/record.json:/content`)).toString("utf8"));
  } catch (err) {
    if (err instanceof Error && / failed: 404 /.test(err.message)) return undefined;
    throw err;
  }
}

/** The status words the site's application shows. */
export function statusOf(stage: string, approval: string): string {
  if (approval === "Rejected") return "ClosedManual";
  const words: Record<string, string> = {
    "Email Intake": "Received",
    Approval: "AwaitingApproval",
    "Duplicate Check": "DuplicateBlocked",
    "ERP Posting": "ReadyToPost",
    Completed: "Posted",
    Failed: "FileException",
  };
  return words[stage] ?? "InReview";
}

async function timelineOf(documentId: string): Promise<Json[]> {
  const rows = await getItems("ProcessingLogs", equals("DocumentID", documentId));
  const actors: Record<string, string> = { Human: "user", AI: "agent" };
  return rows
    .map(({ fields }) => ({
      id: text(fields.Title),
      at: text(fields.EventTimestamp),
      actor: text(fields.ActorName),
      actorType: actors[text(fields.ActorType)] ?? "system",
      action: text(fields.EventType).replace(/\s/g, ""),
      message: text(fields.EventDescription),
    }))
    .sort((a, b) => a.at.localeCompare(b.at));
}

/** Read values as they stand now; a value a person changed keeps what was read beside it. */
export function headerOf(current: Json, read: Json, confidence: number, corrected: boolean): Json {
  return Object.fromEntries(
    Object.entries(current).map(([name, value]) => {
      const original = read[name] ?? null;
      return corrected && value !== original
        ? [name, { value, confidence: 1, source: "corrected", originalValue: original }]
        : [name, { value, confidence: value === null ? 0 : confidence, source: "extracted" }];
    })
  );
}

async function invoiceView(item: ListItem, record: Json, timeline: Json[]): Promise<Json> {
  const { fields } = item;
  const data = readData(item);
  const stage = text(fields.ProcessingStatus);
  const approval = text(fields.ApprovalStatus);
  const exceptions = text(fields.ExceptionType).split("; ").filter(Boolean);
  const confidence = (Number(fields.AIConfidenceScore) || 0) / 100;
  const po = text(fields.POLookupIDLookupId) ? await getItem("PurchaseOrders", text(fields.POLookupIDLookupId)) : undefined;
  const assigned = text(fields.AssignedToLookupId);
  const duplicateOf = text(fields.DuplicateOfID);
  const current = {
    supplierName: known(data.SupplierName),
    supplierTaxId: known(data.SupplierTaxID),
    invoiceNumber: known(data.InvoiceNumber),
    invoiceDate: day(fields.InvoiceDate),
    dueDate: day(fields.DueDate),
    poNumber: known(data.PONumber),
    currency: known(data.Currency),
    paymentTerms: (record.extracted as Json | undefined)?.paymentTerms ?? null,
    subtotal: data.Subtotal,
    discount: data.Discount,
    tax: data.TaxAmount,
    total: data.TotalAmount,
  };
  const verdict = duplicateOf
    ? "DuplicateBlocked"
    : fields.TouchlessFlag === true
      ? "AutoPost"
      : stage === "Approval" || approval === "Approved"
        ? "ApprovalRequired"
        : "ManualReview";

  return {
    status: statusOf(stage, approval),
    header: headerOf(current, (record.extracted as Json) ?? {}, confidence, timeline.some((entry) => entry.actorType === "user")),
    isPoInvoice: Boolean(data.PONumber),
    // The supplier list is not this backend's: the name is the one read from the invoice.
    supplier: { outcome: "NotChecked", supplierName: known(data.SupplierName) },
    duplicate: duplicateOf
      ? { outcome: "Duplicate", matches: [{ where: "platform", reference: duplicateOf, reason: "Same supplier and invoice number." }] }
      : { outcome: "None", matches: [] },
    purchaseOrder: po
      ? {
          poNumber: text(po.fields.Title),
          currency: text(po.fields.POCurrency),
          status: text(po.fields.POStatus),
          total: Number(po.fields.POAmount) || 0,
          lines: [],
        }
      : null,
    nonPo: data.PONumber ? null : { costCentre: data.CostCentre, glAccount: data.GLAccount },
    checks: (exceptions.length ? exceptions : ["All checks passed."]).map((message, index) => ({
      id: exceptions.length ? `exception.${index + 1}` : "checks.passed",
      agent: "DataChecks",
      name: exceptions.length ? "Exception" : "Checks",
      outcome: exceptions.length ? "fail" : "pass",
      severity: exceptions.length ? "review" : "info",
      message,
    })),
    acceptedCheckIds: [],
    decision: {
      verdict,
      matchResult: exceptions.length ? "InsufficientInformation" : "FullyMatched",
      confidence,
      reasons: exceptions.length ? exceptions : ["All validation checks passed."],
      decidedBy: "rules",
    },
    approval: {
      required: approval !== "Not Required",
      state: approval === "Not Required" ? "NotRequired" : approval,
      approver: text(fields.Owner),
      comments: text(fields.ApprovalComments),
    },
    erp: {
      system: "BusinessCentral",
      state: text(fields.ERPVoucherNumber) ? "Posted" : text(fields.ERPPostingError) ? "Failed" : "NotSubmitted",
      attempts: [],
      documentNumber: text(fields.ERPVoucherNumber) || null,
      postingDate: day(fields.ERPPostingDate),
      error: text(fields.ERPPostingError) || null,
    },
    exceptions: exceptions.map((_, index) => `exception.${index + 1}`),
    assignedTo: assigned ? ((await siteUsers()).find((user) => user.id === assigned)?.email ?? null) : null,
    priority: text(fields.Priority) === "High" ? "High" : "Normal",
    entity: null,
  };
}

function orderView(item: ListItem, record: Json, timeline: Json[]): Json {
  const stage = text(item.fields.ProcessingStatus);
  const approval = text(item.fields.ApprovalStatus);
  const order = readOrder(item);
  const current = Object.fromEntries(Object.entries(order).map(([name, value]) => [name, known(value)]));
  const read = (record.extracted as Json) ?? {};
  return {
    status: statusOf(stage, approval),
    header: headerOf(current, read, Number(record.classConfidence) || 0, timeline.some((entry) => entry.actorType === "user")),
    approval: { state: approval },
    erp: {
      system: "BusinessCentral",
      state: text(item.fields.ERPSalesOrderNumber) ? "Posted" : stage === "Failed" ? "Failed" : "NotSubmitted",
      documentNumber: text(item.fields.ERPSalesOrderNumber) || null,
    },
  };
}

async function save(documentId: string, record: Json): Promise<void> {
  const timeline = await timelineOf(documentId);
  const isOrder = libraryOf(documentId) === "OrderDocuments";
  const item = await (isOrder ? findOrder(documentId) : findInvoice(documentId));
  if (!item) return;
  const view = isOrder ? orderView(item, record, timeline) : await invoiceView(item, record, timeline);
  const whole = { ...record, ...view, updatedAt: new Date().toISOString(), timeline };
  await storeDocument(libraryOf(documentId), `${folderOf(documentId)}/record.json`, Buffer.from(JSON.stringify(whole, null, 2)));
}

/** The line items read from the document. */
export async function readLines(documentId: string): Promise<ReadLine[]> {
  const lines = (await readRecord(documentId))?.lines;
  return Array.isArray(lines) ? (lines as ReadLine[]) : [];
}

/** Brings record.json up to date. A record written by another application is left alone. */
export async function syncRecord(documentId: string): Promise<void> {
  const record = await readRecord(documentId);
  if (record?.madeBy === MADE_BY) await save(documentId, record);
}

/** Writes the first record.json of a filed document: the mail, the attachment, what was read and its lines. */
export async function startRecord(
  documentId: string,
  key: string,
  file: Buffer,
  arrival: Arrival,
  document: ExtractedDocument
): Promise<void> {
  if (await readRecord(documentId)) return syncRecord(documentId);
  const kind = fileKind(file);
  if (!kind) return;
  const library = libraryOf(documentId);
  const path = `${folderOf(documentId)}/${encodeURIComponent(attachmentName(key, arrival.fileName, kind.extension))}`;
  let webUrl: string;
  try {
    ({ webUrl } = await graph<{ webUrl: string }>(`${await drive(library)}/root:/${path}`));
  } catch (err) {
    // The order was already filed from another file, so this one is not in its folder.
    if (err instanceof Error && / failed: 404 /.test(err.message)) return;
    throw err;
  }
  const isOrder = library === "OrderDocuments";
  await save(documentId, {
    id: documentId,
    madeBy: MADE_BY,
    createdAt: new Date().toISOString(),
    email: {
      mailbox: arrival.mailbox,
      messageId: arrival.messageId,
      internetMessageId: arrival.messageId,
      from: arrival.sender,
      fromName: arrival.senderName,
      subject: arrival.subject,
      receivedAt: arrival.receivedAt,
    },
    documents: [
      {
        id: key.slice(0, 32),
        name: arrival.fileName,
        role: isOrder ? "order" : "invoice",
        contentType: kind.mimeType,
        size: file.length,
        sha256: key,
        webUrl,
        contentPath: `/api/${isOrder ? "orders" : "invoices"}/${documentId}/documents/${key.slice(0, 32)}`,
      },
    ],
    documentClass: isOrder ? "CustomerOrder" : "SupplierInvoice",
    classConfidence: document.overallConfidence / 100,
    extracted: isOrder
      ? {
          CustomerName: document.customerName,
          CustomerID: document.customerId,
          CustomerPONumber: document.poNumber,
          QuotationNumber: document.quotationNumber,
          OrderAmount: document.total,
          Currency: document.currency,
          OrderDate: document.invoiceDate,
          DeliveryDate: document.deliveryDate,
        }
      : {
          supplierName: document.supplierName,
          supplierTaxId: document.supplierTaxId,
          invoiceNumber: document.invoiceNumber,
          invoiceDate: document.invoiceDate,
          dueDate: document.dueDate,
          poNumber: document.poNumber,
          currency: document.currency,
          paymentTerms: document.paymentTermsDays === null ? null : `Net ${document.paymentTermsDays} days`,
          subtotal: document.subtotal,
          discount: document.discount === null ? 0 : Math.abs(document.discount),
          tax: document.taxAmount,
          total: document.total,
        },
    lines: document.lines.map((line, index) => ({
      lineNo: index + 1,
      ...line,
      confidence: document.overallConfidence / 100,
    })),
  });
}
