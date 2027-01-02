import { app, HttpResponseInit } from "@azure/functions";
import { DefaultAzureCredential } from "@azure/identity";
import { graph } from "../shared/graph";
import { createItem, deleteItem, getColumns, getItems } from "../shared/lists";
import { companyName } from "../services/bc";
import { extractDocument } from "../services/openaiExtractor";

/** Lists, and the columns in them that the functions read or write. The SPFx team creates these. */
export const REQUIRED_LISTS: Record<string, string[]> = {
  Invoices: [
    "InvoiceNumber", "SupplierName", "SupplierTaxID", "InvoiceDate", "PONumber", "Currency", "Subtotal", "TaxAmount",
    "TotalAmount", "ProcessingStatus", "ExceptionType", "Priority", "AIConfidenceScore", "SourceChannel",
    "EmailMessageID", "ApprovalStatus", "ERPVoucherNumber", "ERPPostingDate", "ERPPostingError", "DuplicateOfID",
    "FileHash", "TouchlessFlag", "ReceivedDate", "POLookupID", "DueDate", "CostCentre", "GLAccount", "Owner",
    "AssignedTo", "ApprovedBy", "ApprovalDate", "ApprovalComments", "CycleTimeHours", "Discount", "IntakeKey", "InvoiceNumberKey",
    // A sales order is also listed here.
    "RecordType", "SalesOrderNumber", "CustomerName", "CustomerPONumber", "SalesOrderDate", "DeliveryDate",
    "SalesOrderStatus", "SalesOrderItems", "SalesOrderID",
  ],
  PurchaseOrders: ["SupplierName", "OrderDate", "Notes", "POAmount", "POCurrency", "POStatus", "CostCentre", "GLAccount", "ApprovingManager"],
  CustomerOrders: [
    "CustomerPONumber", "CustomerName", "CustomerID", "OrderDate", "DeliveryDate", "OrderAmount", "Currency",
    "QuotationNumber", "ProcessingStatus", "ApprovalStatus", "ERPSalesOrderNumber",
  ],
  SalesOrders: [
    "SalesOrderNumber", "CustomerName", "CustomerPONumber", "OrderDate", "DeliveryDate", "TotalAmount", "Currency",
    "SalesOrderStatus", "OrderItems", "Notes", "ERPDocumentNumber", "ERPPostingDate",
  ],
  OrderDocuments: ["OrderRecordID", "SourceEmail", "ReceivedTimestamp", "FileType", "FileSizeKB", "AIExtractionStatus"],
  ProcessingLogs: ["DocumentID", "DocumentType", "EventType", "ActorType", "ActorName", "EventDescription", "EventTimestamp", "PreviousStage", "NewStage", "ExceptionCode"],
  ApprovalWorkflow: ["DocumentID", "DocumentType", "ApproverLevel", "Approver", "ApprovalStatus", "RequestedDate", "SLAHours", "ResponseDate", "ApproverComments", "EscalatedTo"],
  SystemConfiguration: ["ConfigValue", "ValueType", "EffectiveFrom"],
  UserRoles: ["UserAccount", "AppRole", "IsActive", "ApprovalLimit"],
  Mailboxes: ["EmailAddress"],
  InvoiceDocuments: ["InvoiceRecordID", "SourceEmail", "ReceivedTimestamp", "FileType", "FileSizeKB", "AIExtractionStatus"],
};

/** Values the functions write into choice columns. A list may offer more, but not fewer. */
export const REQUIRED_CHOICES: Record<string, string[]> = {
  "Invoices.ProcessingStatus": [
    "Email Intake", "Validation", "AI Extraction", "Duplicate Check", "PO Matching", "Approval",
    "ERP Posting", "Completed", "Failed",
  ],
  "Invoices.Currency": ["INR", "USD", "EUR", "GBP"],
  "Invoices.Priority": ["High", "Medium", "Low"],
  "Invoices.SourceChannel": ["Email", "Manual Upload"],
  "Invoices.RecordType": ["Sales order"],
  "Invoices.ApprovalStatus": ["Pending", "Approved", "Rejected", "Returned", "Not Required"],
  "ProcessingLogs.DocumentType": ["Invoice", "Order"],
  "CustomerOrders.ProcessingStatus": ["Email Intake", "AI Extraction", "Approval", "ERP Posting", "Completed", "Failed"],
  "CustomerOrders.ApprovalStatus": ["Pending", "Approved", "Rejected", "Returned"],
  "CustomerOrders.Currency": ["INR", "USD", "EUR"],
  "SalesOrders.Currency": ["INR", "USD", "EUR"],
  "PurchaseOrders.POCurrency": ["INR", "USD", "EUR"],
  "PurchaseOrders.POStatus": ["Open"],
  "SalesOrders.SalesOrderStatus": ["Open", "Confirmed"],
  "ProcessingLogs.EventType": [
    "Stage Change", "AI Action", "Human Action", "Exception", "Approval Decision", "ERP Event", "System Error",
  ],
  "ProcessingLogs.ActorType": ["Human", "AI", "System"],
  "ApprovalWorkflow.DocumentType": ["Invoice", "Order"],
  "ApprovalWorkflow.ApprovalStatus": [
    "Pending", "Approved", "Rejected", "Returned for Information", "Escalated", "Auto-Approved",
  ],
  "InvoiceDocuments.FileType": ["PDF", "JPG", "PNG"],
  "InvoiceDocuments.AIExtractionStatus": ["Pending", "In Progress", "Completed", "Failed"],
};

/** The app searches by these columns, which SharePoint only allows when they are indexed. */
export const REQUIRED_INDEXES = [
  "Invoices.ProcessingStatus", "Invoices.IntakeKey", "Invoices.InvoiceNumberKey", "Invoices.SalesOrderID",
  "CustomerOrders.ProcessingStatus",
  "SalesOrders.SalesOrderNumber", "ProcessingLogs.DocumentID", "ApprovalWorkflow.DocumentID", "ApprovalWorkflow.ApprovalStatus",
];
/** Also set to "enforce unique values", so that one file is never taken in twice. */
export const REQUIRED_UNIQUE = ["Invoices.IntakeKey"];

export interface Check {
  name: string;
  ok: boolean;
  detail: string;
}

async function check(name: string, run: () => Promise<string>): Promise<Check> {
  try {
    return { name, ok: true, detail: await run() };
  } catch (err) {
    return { name, ok: false, detail: (err instanceof Error ? err.message : String(err)).slice(0, 300) };
  }
}

function requireSettings(...names: string[]): void {
  const missing = names.filter((name) => !process.env[name]);
  if (missing.length) throw new Error(`Missing app settings: ${missing.join(", ")}`);
}

async function checkList(list: string, columns: string[]): Promise<string> {
  const actual = new Map((await getColumns(list)).map((column) => [column.name, column]));
  const problems: string[] = [];
  const missing = columns.filter((column) => !actual.has(column));
  if (missing.length) problems.push(`Missing columns: ${missing.join(", ")}`);
  for (const column of columns) {
    const expected = REQUIRED_CHOICES[`${list}.${column}`];
    if (!expected || !actual.has(column)) continue;
    const offered = actual.get(column)?.choice?.choices ?? [];
    const absent = expected.filter((value) => !offered.includes(value));
    if (absent.length) problems.push(`${column} lacks choices: ${absent.join(", ")}`);
  }
  for (const column of columns) {
    const found = actual.get(column);
    if (!found) continue;
    if (REQUIRED_INDEXES.includes(`${list}.${column}`) && !found.indexed) problems.push(`${column} is not indexed`);
    if (REQUIRED_UNIQUE.includes(`${list}.${column}`) && !found.enforceUniqueValues) problems.push(`${column} does not enforce unique values`);
  }
  if (problems.length) throw new Error(problems.join(". "));
  return `${columns.length} required column(s) found`;
}

/** Saves a blank row and removes it again. It has no email address, so it is never watched as a mailbox. */
async function checkSaving(): Promise<string> {
  const item = await createItem("Mailboxes", { Title: "setup-check (safe to delete)" });
  await deleteItem("Mailboxes", item.id);
  return "A test row was saved and removed";
}

/** A one-line PDF, to prove the model reads PDFs. */
function samplePdf(line: string): Buffer {
  const body = `BT /F1 14 Tf 60 760 Td (${line}) Tj ET\n`;
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>",
    `<< /Length ${body.length} >>\nstream\n${body}endstream`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
  ];
  let pdf = "%PDF-1.4\n";
  const offsets = objects.map((object, i) => {
    const offset = pdf.length;
    pdf += `${i + 1} 0 obj\n${object}\nendobj\n`;
    return offset;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.map((o) => `${String(o).padStart(10, "0")} 00000 n \n`).join("")}`;
  return Buffer.from(`${pdf}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`, "latin1");
}

async function checkMailboxes(): Promise<Check[]> {
  let addresses: string[] = [];
  const list = await check("Mailbox list", async () => {
    const items = await getItems("Mailboxes");
    addresses = items.map((item) => String(item.fields.EmailAddress ?? "").trim()).filter(Boolean);
    if (!addresses.length) throw new Error("Add at least one email address to the Mailboxes list.");
    return `${addresses.length} address(es)`;
  });
  const boxes = await Promise.all(
    addresses.map((address) =>
      check(`Mailbox ${address}`, async () => {
        await graph(`/users/${encodeURIComponent(address)}/mailFolders/inbox?$select=id`);
        return "Inbox can be read";
      })
    )
  );
  return [list, ...boxes];
}

export async function runSetupCheck(): Promise<{ ready: boolean; checks: Check[] }> {
  const site = await check("SharePoint site", async () => {
    requireSettings("SP_HOSTNAME", "SP_SITE_PATH");
    const { displayName } = await graph<{ displayName: string }>(
      `/sites/${process.env.SP_HOSTNAME}:${process.env.SP_SITE_PATH}`
    );
    return displayName;
  });

  const lists = site.ok
    ? await Promise.all(
        Object.entries(REQUIRED_LISTS).map(([list, columns]) => check(`List ${list}`, () => checkList(list, columns)))
      )
    : [];

  const saving = site.ok ? [await check("Saving to SharePoint", checkSaving)] : [];

  const [mailboxes, openAi, documentIntelligence] = await Promise.all([
    site.ok ? checkMailboxes() : Promise.resolve([]),
    check("Azure OpenAI", async () => {
      requireSettings("AOAI_ENDPOINT", "AOAI_DEPLOYMENT");
      const model = process.env.AOAI_DEPLOYMENT as string;
      // The same call real documents use: a PDF in, a fixed structure out.
      const answer = await extractDocument(samplePdf("INVOICE Number SETUP-1 Total INR 100"), "application/pdf", null);
      if (!answer.documentType) throw new Error(`${model} did not read the sample PDF.`);
      return `${model} reads a PDF`;
    }),
    check("Document Intelligence", async () => {
      requireSettings("DOCINTEL_ENDPOINT");
      const endpoint = (process.env.DOCINTEL_ENDPOINT as string).replace(/\/+$/, "");
      const key = process.env.DOCINTEL_KEY;
      const headers: Record<string, string> = key
        ? { "Ocp-Apim-Subscription-Key": key }
        : { Authorization: `Bearer ${(await new DefaultAzureCredential().getToken("https://cognitiveservices.azure.com/.default"))?.token}` };
      const res = await fetch(`${endpoint}/documentintelligence/documentModels/prebuilt-invoice?api-version=2024-11-30`, { headers });
      if (!res.ok) throw new Error(`Invoice model is not reachable: ${res.status}`);
      // The reading code currently needs the key, so a managed identity alone is not enough yet.
      if (!key) throw new Error("Missing app settings: DOCINTEL_KEY");
      return "Invoice model is reachable";
    }),
  ]);

  const webhookSecret = await check("Mail notification secret", async () => {
    requireSettings("MAIL_CLIENT_STATE");
    return "Set";
  });

  const businessCentral = await check("Business Central", async () => `Company ${await companyName()} can be opened`);

  const checks = [webhookSecret, site, ...lists, ...saving, ...mailboxes, openAi, documentIntelligence, businessCentral];
  return { ready: checks.every((item) => item.ok), checks };
}

export async function setupCheckHandler(): Promise<HttpResponseInit> {
  return { status: 200, jsonBody: await runSetupCheck() };
}

app.http("setupCheck", {
  methods: ["GET"],
  authLevel: "function",
  route: "setup/check",
  handler: setupCheckHandler,
});
