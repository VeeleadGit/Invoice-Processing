import { app, InvocationContext } from "@azure/functions";
import { refused } from "../services/bc";
import { requireComplete, sendInvoice, sendOrder } from "../services/erp";
import { findOrder, readOrder } from "../services/orders";
import { readLines, syncRecord } from "../services/record";
import { confirmSalesOrder, ensureSalesOrder } from "../services/salesOrders";
import { findInvoice, readData } from "../services/workflow";
import { ListItem, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { ErpMessage } from "../shared/queues";
import { text } from "../shared/values";

const MAX_ATTEMPTS = 5;

/** Why a stored invoice must not be posted, or undefined when it may. */
export function notPostable(item: ListItem): string | undefined {
  const { fields } = item;
  if (text(fields.ERPVoucherNumber)) return "already posted";
  if (text(fields.ProcessingStatus) !== "ERP Posting") return "not waiting for posting";
  if (!["Approved", "Not Required"].includes(text(fields.ApprovalStatus))) return "not approved";
  return undefined;
}

const reasonOf = (err: unknown): string => (err instanceof Error ? err.message : String(err)).slice(0, 400);

/** A refusal is final; anything else is tried again by the queue until the last attempt. */
const final = (err: unknown, attempt: number): boolean =>
  refused(err) || attempt >= MAX_ATTEMPTS || (err instanceof Error && err.message.endsWith("are needed."));

async function keepRecord(documentId: string, context: InvocationContext): Promise<void> {
  await syncRecord(documentId).catch((err) => context.warn(`record.json was not updated: ${err}`));
}

export async function postInvoice(invoiceId: string, context: InvocationContext): Promise<void> {
  const item = await findInvoice(invoiceId);
  if (!item) return;
  const skip = notPostable(item);
  if (skip) {
    context.log(`Invoice ${invoiceId} skipped: ${skip}.`);
    return;
  }
  const documentId = text(item.fields.Title);
  try {
    const { number, note } = await sendInvoice(item, readData(item), await readLines(documentId));
    const now = new Date();
    await updateItem("Invoices", item.id, {
      ProcessingStatus: "Completed",
      ERPVoucherNumber: number,
      ERPPostingDate: now.toISOString(),
      ERPPostingError: "",
      CycleTimeHours: Math.round(((now.getTime() - Date.parse(text(item.fields.ReceivedDate))) / 3600_000) * 100) / 100,
    });
    await writeLog({
      documentId,
      event: "ERP Event",
      from: "ERP Posting",
      to: "Completed",
      description: `Posted in Business Central as purchase invoice ${number}${note}`,
    });
  } catch (err) {
    if (!final(err, Number(context.triggerMetadata?.dequeueCount))) throw err;
    const reason = reasonOf(err);
    await updateItem("Invoices", item.id, { ProcessingStatus: "Failed", ERPPostingError: reason, Priority: "High" });
    await writeLog({ documentId, event: "ERP Event", from: "ERP Posting", to: "Failed", description: `Not posted. ${reason}` });
  }
  await keepRecord(documentId, context);
}

export async function postOrder(orderId: string, context: InvocationContext): Promise<void> {
  const item = await findOrder(orderId);
  if (!item) return;
  const { fields } = item;
  if (text(fields.ERPSalesOrderNumber) || text(fields.ProcessingStatus) !== "ERP Posting" || text(fields.ApprovalStatus) !== "Approved") {
    context.log(`Order ${orderId} skipped: already sent or not approved.`);
    return;
  }
  const documentId = text(fields.Title);
  try {
    const order = readOrder(item);
    const lines = await readLines(documentId);
    requireComplete(order);
    const salesOrder = await ensureSalesOrder(order, lines);
    const { number, note } = await sendOrder(order, lines);
    await confirmSalesOrder(salesOrder, number);
    await updateItem("CustomerOrders", item.id, { ProcessingStatus: "Completed", ERPSalesOrderNumber: number });
    await writeLog({
      documentId,
      type: "Order",
      event: "ERP Event",
      from: "ERP Posting",
      to: "Completed",
      description: `Saved in Business Central as sales order ${number}${note}`,
    });
  } catch (err) {
    if (!final(err, Number(context.triggerMetadata?.dequeueCount))) throw err;
    await updateItem("CustomerOrders", item.id, { ProcessingStatus: "Failed" });
    await writeLog({
      documentId,
      type: "Order",
      event: "ERP Event",
      from: "ERP Posting",
      to: "Failed",
      description: `Not saved in Business Central. ${reasonOf(err)}`,
    });
  }
  await keepRecord(documentId, context);
}

app.storageQueue("postErp", {
  queueName: "erp-post",
  connection: "AzureWebJobsStorage",
  handler: (entry, context) => {
    const message = entry as ErpMessage;
    return "orderId" in message ? postOrder(message.orderId, context) : postInvoice(message.invoiceId, context);
  },
});
