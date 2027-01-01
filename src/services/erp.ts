import { getItems, ListItem, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { loadRules } from "../shared/rules";
import { text } from "../shared/values";
import { BcLine, createPurchaseOrder, createSalesOrder, ensureParty, postPurchaseInvoice, usableAccount } from "./bc";
import { InvoiceData, UNKNOWN } from "./checks";
import { OrderData } from "./orders";

/* What goes to Business Central for an approved document, built from its list row and the lines in record.json. */

export interface ReadLine {
  description?: string;
  quantity?: number | null;
  unitPrice?: number | null;
  amount?: number | null;
  glAccount?: string | null;
}

interface Planned {
  description: string;
  quantity: number;
  price: number;
  account: string;
}

const close = (a: number, b: number): boolean => Math.abs(a - b) <= 1;

/**
 * The document's own lines when they add up to its total, with the discount as a negative line. Otherwise (no lines,
 * or a person changed the amounts) one line carries the total.
 */
export function planLines(
  lines: ReadLine[],
  data: { TotalAmount: number; TaxAmount: number; Discount: number },
  summary: string
): { lines: Planned[]; tax: number } {
  const sum = lines.reduce((total, line) => total + (line.amount ?? 0), 0);
  const whole = lines.length > 0 && lines.every((line) => typeof line.amount === "number");
  const discounted = whole && close(sum - data.Discount + data.TaxAmount, data.TotalAmount);
  if (!discounted && !(whole && close(sum + data.TaxAmount, data.TotalAmount))) {
    return { lines: [{ description: summary, quantity: 1, price: data.TotalAmount - data.TaxAmount, account: "" }], tax: data.TaxAmount };
  }
  const planned = lines.map((line) => {
    const amount = line.amount as number;
    const exact = Boolean(line.quantity && line.unitPrice && close(line.quantity * line.unitPrice, amount));
    return {
      description: text(line.description) || summary,
      quantity: exact ? (line.quantity as number) : 1,
      price: exact ? (line.unitPrice as number) : amount,
      account: text(line.glAccount),
    };
  });
  if (discounted && data.Discount > 0) planned.push({ description: "Discount", quantity: 1, price: -data.Discount, account: "" });
  return { lines: planned, tax: data.TaxAmount };
}

async function withAccounts(planned: Planned[], ...fallbacks: string[]): Promise<BcLine[]> {
  const result: BcLine[] = [];
  for (const line of planned) result.push({ ...line, account: await usableAccount(line.account, ...fallbacks) });
  return result;
}

/** Posts the purchase invoice, then saves its purchase order when the PurchaseOrders list has one not yet sent. */
export async function sendInvoice(
  item: ListItem,
  data: InvoiceData,
  lines: ReadLine[]
): Promise<{ number: string; note: string }> {
  const rules = await loadRules();
  const documentId = text(item.fields.Title);
  if (data.SupplierName === UNKNOWN || data.InvoiceNumber === UNKNOWN || !data.InvoiceDate || !(data.TotalAmount > 0)) {
    throw new Error("Supplier name, invoice number, date and total are needed.");
  }
  const plan = planLines(lines, data, `Invoice ${data.InvoiceNumber}`);
  const amounts = {
    lines: await withAccounts(plan.lines, data.GLAccount, rules.DEFAULT_GL_ACCOUNT),
    tax: plan.tax,
    total: data.TotalAmount,
    taxAccount: rules.DEFAULT_TAX_ACCOUNT,
  };
  const vendor = await ensureParty("vendors", data.SupplierName, data.SupplierTaxID);
  const posted = await postPurchaseInvoice(
    {
      vendorNumber: vendor.number,
      invoiceNumber: data.InvoiceNumber,
      invoiceDate: data.InvoiceDate,
      dueDate: text(item.fields.DueDate).slice(0, 10),
      currency: data.Currency,
    },
    amounts
  );
  let note = vendor.created ? `; new vendor ${vendor.number} saved` : "";
  if (posted.existed) note += "; it was already posted there";
  if (vendor.taxRefused) note += `; tax number ${data.SupplierTaxID} was left out because Business Central does not accept its format`;

  // The invoice is posted whatever happens to the order.
  try {
    const rows = data.PONumber ? await getItems("PurchaseOrders") : [];
    const row = rows.find((candidate) => text(candidate.fields.Title) === data.PONumber);
    if (row && !text(row.fields.Notes).includes("Business Central order")) {
      const value = Number(row.fields.POAmount) || 0;
      const same = close(value, data.TotalAmount);
      const whole = same ? plan : planLines([], { TotalAmount: value, TaxAmount: 0, Discount: 0 }, `Order ${data.PONumber}`);
      const number = await createPurchaseOrder(
        {
          vendorNumber: vendor.number,
          orderDate: text(row.fields.OrderDate).slice(0, 10) || data.InvoiceDate,
          currency: text(row.fields.POCurrency) || data.Currency,
        },
        {
          lines: await withAccounts(whole.lines, text(row.fields.GLAccount), rules.DEFAULT_GL_ACCOUNT),
          tax: whole.tax,
          total: value,
          taxAccount: rules.DEFAULT_TAX_ACCOUNT,
        }
      );
      await updateItem("PurchaseOrders", row.id, { Notes: `${text(row.fields.Notes)} | Business Central order ${number}`.trim() });
      note += `; purchase order ${number} saved`;
    }
  } catch (err) {
    await writeLog({
      documentId,
      event: "ERP Event",
      description: `Purchase order ${data.PONumber} was not saved: ${err instanceof Error ? err.message : err}`,
    });
  }
  return { number: posted.number, note };
}

/** Refuses an order that is too incomplete to save anywhere. */
export function requireComplete(order: OrderData): void {
  if (order.CustomerName === UNKNOWN || order.CustomerPONumber === UNKNOWN || !order.OrderDate || !(order.OrderAmount > 0)) {
    throw new Error("Customer name, customer PO number, order date and amount are needed.");
  }
}

export async function sendOrder(order: OrderData, lines: ReadLine[]): Promise<{ number: string; note: string }> {
  const rules = await loadRules();
  requireComplete(order);
  const plan = planLines(lines, { TotalAmount: order.OrderAmount, TaxAmount: 0, Discount: 0 }, `Order ${order.CustomerPONumber}`);
  const amounts = {
    lines: await withAccounts(
      plan.lines.map((line) => ({ ...line, account: "" })),
      rules.DEFAULT_SALES_ACCOUNT
    ),
    tax: 0,
    total: order.OrderAmount,
    taxAccount: "",
  };
  const customer = await ensureParty("customers", order.CustomerName);
  const saved = await createSalesOrder(
    {
      customerNumber: customer.number,
      reference: order.CustomerPONumber,
      orderDate: order.OrderDate,
      deliveryDate: order.DeliveryDate,
      currency: order.Currency,
    },
    amounts
  );
  let note = customer.created ? `; new customer ${customer.number} saved` : "";
  if (saved.existed) note += "; it was already there";
  if (!close(saved.total, order.OrderAmount)) note += `; Business Central's total with tax is ${saved.total}`;
  return { number: saved.number, note };
}
