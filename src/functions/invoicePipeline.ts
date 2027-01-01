import { app, InvocationContext } from "@azure/functions";
import { InvoiceData, UNKNOWN } from "../services/checks";
import { analyzeWithDocumentIntelligence } from "../services/docIntelClient";
import { fileKind, invoiceRecord, markFiled, readReceived } from "../services/intake";
import { ensurePurchaseOrder } from "../services/masterData";
import { ExtractedDocument, extractDocument } from "../services/openaiExtractor";
import { fileOrder } from "../services/orders";
import { startRecord } from "../services/record";
import { findInvoice, routeInvoice } from "../services/workflow";
import { updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { erpQueue, FileMessage } from "../shared/queues";
import { text } from "../shared/values";

const MAX_ATTEMPTS = 5;
const date = (value: string | null): string => (/^\d{4}-\d{2}-\d{2}$/.test(value ?? "") ? (value as string) : "");

export function toData(extracted: ExtractedDocument): InvoiceData {
  return {
    InvoiceNumber: text(extracted.invoiceNumber).slice(0, 255) || UNKNOWN,
    SupplierName: text(extracted.supplierName).slice(0, 255) || UNKNOWN,
    SupplierTaxID: text(extracted.supplierTaxId).slice(0, 255),
    InvoiceDate: date(extracted.invoiceDate),
    PONumber: text(extracted.poNumber).slice(0, 255),
    Currency: text(extracted.currency).toUpperCase(),
    Subtotal: extracted.subtotal ?? 0,
    Discount: Math.abs(extracted.discount ?? 0),
    TaxAmount: extracted.taxAmount ?? 0,
    TotalAmount: extracted.total ?? 0,
    CostCentre: text(extracted.costCentre).slice(0, 255),
    GLAccount: text(extracted.glAccount).slice(0, 255),
  };
}

/**
 * Reads a received file and files it. A customer's order goes to CustomerOrders. An invoice first gets its missing
 * purchase order, then gets its Invoices record and is checked. Returns the invoice id when it is ready to post.
 */
export async function processFile(key: string, context: InvocationContext): Promise<string | undefined> {
  const { file, arrival, filed } = await readReceived(key);
  if (filed) return undefined; // a repeated queue message
  const kind = fileKind(file);
  if (!kind) throw new Error("The file is not a PDF or image.");
  const ocr = await analyzeWithDocumentIntelligence(file, kind.mimeType);
  const document = await extractDocument(file, kind.mimeType, ocr);

  // A missing record.json must not undo or repeat the filing itself.
  const keepRecord = (documentId: string) =>
    startRecord(documentId, key, file, arrival, document).catch((err) =>
      context.warn(`record.json of ${documentId} was not written: ${err}`)
    );

  if (document.documentType === "CustomerOrder") {
    const order = await fileOrder(key, file, arrival, document);
    await keepRecord(order.documentId);
    await markFiled(key, order);
    context.log(`${order.documentId} filed.`);
    return undefined;
  }

  const data = toData(document);
  const confidence = Math.round(document.overallConfidence);
  const warnings = document.manualAlterations.map(
    (change) => `Crossed out ${change.field}: ${change.originalStruckOutValue} changed to ${change.correctedValue}; please confirm`
  );
  if (document.documentType !== "Invoice") warnings.push(`Document looks like: ${document.documentType}`);
  // The purchase order is created before the invoice record exists. Unconfirmed values add nothing.
  if (!warnings.length) warnings.push(...(await ensurePurchaseOrder(data, confidence)));

  const item = await invoiceRecord(key, file, arrival, data.InvoiceDate);
  const documentId = text(item.fields.Title);
  let ready = false;
  // A record that already moved on must not be changed again.
  if (["Email Intake", "AI Extraction"].includes(text(item.fields.ProcessingStatus))) {
    await writeLog({
      documentId,
      event: "AI Action",
      description: `Read ${document.supplierName ?? "unknown supplier"}, invoice ${document.invoiceNumber ?? "?"}, ` +
        `${document.currency ?? ""} ${document.total ?? "?"} (confidence ${document.overallConfidence}%)`,
    });
    if (date(document.dueDate)) await updateItem("Invoices", item.id, { DueDate: `${document.dueDate}T12:00:00Z` });
    ready = await routeInvoice(item, data, { confidence, warnings });
  }
  await keepRecord(documentId);
  await markFiled(key, { list: "Invoices", recordId: item.id, documentId });
  context.log(`${documentId} processed.`);
  return ready ? item.id : undefined;
}

app.storageQueue("invoicePipeline", {
  queueName: "invoice-pipeline",
  connection: "AzureWebJobsStorage",
  extraOutputs: [erpQueue],
  handler: async (entry, context) => {
    const { key } = entry as FileMessage;
    try {
      const invoiceId = await processFile(key, context);
      if (invoiceId) context.extraOutputs.set(erpQueue, { invoiceId });
    } catch (err) {
      // After the last try, leave a record a person can work with instead of losing the file.
      if (Number(context.triggerMetadata?.dequeueCount) >= MAX_ATTEMPTS) {
        const { file, arrival } = await readReceived(key);
        const item = await findInvoice((await invoiceRecord(key, file, arrival)).id);
        if (item) {
          const reason = "The file could not be processed. Check it and enter the values by hand.";
          await updateItem("Invoices", item.id, { ProcessingStatus: "Failed", ExceptionType: reason, Priority: "High" });
          await writeLog({ documentId: text(item.fields.Title), event: "System Error", description: reason });
        }
      }
      throw err;
    }
  },
});
