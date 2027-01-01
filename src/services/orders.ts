import { createItem, getItem, getItems, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { loadRules } from "../shared/rules";
import { siteUsers } from "../shared/users";
import { text } from "../shared/values";
import { UNKNOWN } from "./checks";
import { Arrival, attachmentName, fileColumns, fileKind, Filed, storeDocument } from "./intake";
import { ExtractedDocument } from "./openaiExtractor";
import { chooseApprover, requestApproval } from "./workflow";

export const ORDER_CURRENCIES = ["INR", "USD", "EUR"];

export interface OrderData {
  CustomerName: string;
  CustomerID: string;
  CustomerPONumber: string;
  QuotationNumber: string;
  OrderAmount: number;
  Currency: string;
  OrderDate: string; // YYYY-MM-DD, or ""
  DeliveryDate: string;
}

const date = (value: string | null): string => (/^\d{4}-\d{2}-\d{2}$/.test(value ?? "") ? (value as string) : "");
const short = (value: string | null): string => text(value).slice(0, 255);
const plain = (value: unknown): string => text(value).toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");

export function toOrder(document: ExtractedDocument): OrderData {
  return {
    CustomerName: short(document.customerName) || UNKNOWN,
    CustomerID: short(document.customerId),
    CustomerPONumber: short(document.poNumber) || UNKNOWN,
    QuotationNumber: short(document.quotationNumber),
    OrderAmount: document.total ?? 0,
    Currency: text(document.currency).toUpperCase(),
    OrderDate: date(document.invoiceDate),
    DeliveryDate: date(document.deliveryDate),
  };
}

export function orderProblems(order: OrderData): string[] {
  const problems: string[] = [];
  if (order.CustomerName === UNKNOWN) problems.push("Customer name is missing");
  if (order.CustomerPONumber === UNKNOWN) problems.push("Customer PO number is missing");
  if (!order.OrderDate) problems.push("Order date is missing");
  if (!(order.OrderAmount > 0)) problems.push("Order amount is missing");
  if (!ORDER_CURRENCIES.includes(order.Currency)) problems.push(`Currency ${order.Currency || "unknown"} is not supported`);
  return problems;
}

export const orderColumns = (order: OrderData, received: string) => ({
  ...order,
  OrderDate: `${order.OrderDate || received.slice(0, 10)}T12:00:00Z`,
  DeliveryDate: order.DeliveryDate ? `${order.DeliveryDate}T12:00:00Z` : null,
  Currency: ORDER_CURRENCIES.includes(order.Currency) ? order.Currency : "INR",
});

/** Sends an order with no problems to an approver, otherwise leaves it for a person to correct. */
export async function routeOrder(id: string, documentId: string, order: OrderData, problems: string[], actor?: string): Promise<void> {
  const rules = await loadRules();
  const found = [...problems];
  let approver;
  if (!found.length) {
    approver = chooseApprover(order.OrderAmount, "", await siteUsers(), await getItems("UserRoles"), rules);
    if (!approver) found.push("No approver is set up for this amount");
  }
  const stage = approver ? "Approval" : "AI Extraction";
  await updateItem("CustomerOrders", id, { ProcessingStatus: stage, ApprovalStatus: "Pending" });
  if (approver) await requestApproval(documentId, approver, 1, rules, "Order");
  await writeLog({
    documentId,
    type: "Order",
    event: approver ? "Stage Change" : "Exception",
    actor,
    to: stage,
    description: approver ? `Waiting for ${approver.name}` : found.join("; "),
  });
}

/** Files a customer's purchase order: the CustomerOrders record, its folder and PDF, then approval. */
export async function fileOrder(key: string, file: Buffer, arrival: Arrival, document: ExtractedDocument): Promise<Filed> {
  const order = toOrder(document);
  const rules = await loadRules();
  const existing = (await getItems("CustomerOrders")).find(
    ({ fields }) =>
      order.CustomerPONumber !== UNKNOWN &&
      plain(fields.CustomerPONumber) === plain(order.CustomerPONumber) &&
      plain(fields.CustomerName) === plain(order.CustomerName)
  );
  // A half-made record (title still NEW) is finished; a complete one means this order is already filed.
  if (existing && text(existing.fields.Title) !== "NEW") {
    return { list: "CustomerOrders", recordId: existing.id, documentId: text(existing.fields.Title) };
  }
  const item =
    existing ??
    (await createItem("CustomerOrders", {
      Title: "NEW",
      ...orderColumns(order, arrival.receivedAt),
      ProcessingStatus: "Email Intake",
    }));
  const documentId = `ORD-50${item.id}`;
  const name = attachmentName(key, arrival.fileName, fileKind(file)?.extension ?? "pdf");
  await storeDocument("OrderDocuments", `${documentId}/${name}`, file, {
    OrderRecordID: documentId,
    ...fileColumns(file, arrival),
  });
  await updateItem("CustomerOrders", item.id, { Title: documentId });
  await writeLog({
    documentId,
    type: "Order",
    event: "AI Action",
    description: `Read order ${order.CustomerPONumber} from ${order.CustomerName}: ${order.Currency} ${order.OrderAmount}`,
  });
  const problems = orderProblems(order);
  if (document.overallConfidence < rules.AI_CONFIDENCE_THRESHOLD) problems.push(`AI confidence is only ${document.overallConfidence}%`);
  for (const change of document.manualAlterations) {
    problems.push(`Crossed out ${change.field}: ${change.originalStruckOutValue} changed to ${change.correctedValue}; please confirm`);
  }
  await routeOrder(item.id, documentId, order, problems);
  return { list: "CustomerOrders", recordId: item.id, documentId };
}

/** The order named by a list item id or its ORD- number. */
export async function findOrder(reference: string) {
  const id = /^(?:ORD-50)?(\d+)$/.exec(reference)?.[1];
  if (!id) return undefined;
  const item = await getItem("CustomerOrders", id);
  return item && (reference === id || text(item.fields.Title) === reference) ? item : undefined;
}

export function readOrder({ fields }: { fields: Record<string, unknown> }): OrderData {
  return {
    CustomerName: text(fields.CustomerName),
    CustomerID: text(fields.CustomerID),
    CustomerPONumber: text(fields.CustomerPONumber),
    QuotationNumber: text(fields.QuotationNumber),
    OrderAmount: Number(fields.OrderAmount) || 0,
    Currency: text(fields.Currency),
    OrderDate: text(fields.OrderDate).slice(0, 10),
    DeliveryDate: text(fields.DeliveryDate).slice(0, 10),
  };
}
