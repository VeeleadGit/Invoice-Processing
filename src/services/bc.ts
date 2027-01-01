import { ClientSecretCredential, DefaultAzureCredential, TokenCredential } from "@azure/identity";
import { text } from "../shared/values";

/*
 * Business Central online. In one tenant the Function App's managed identity is used; while testing across tenants the
 * BC_* settings, or else the GRAPH_* app registration, sign in to the other one.
 */

export class BcError extends Error {
  constructor(
    message: string,
    readonly status: number
  ) {
    super(message);
  }
}

/** Business Central refused the data itself, so trying again cannot help. */
export const refused = (err: unknown): err is BcError => err instanceof BcError && err.status < 500 && err.status !== 429;

type Json = Record<string, unknown>;

export type PartyKind = "vendors" | "customers";

export interface BcLine {
  description: string;
  quantity: number;
  price: number;
  account: string; // G/L account number
}

/** What a document is made of; tax is added as its own line only when Business Central adds none itself. */
export interface Amounts {
  lines: BcLine[];
  tax: number;
  total: number;
  taxAccount: string;
}

let credential: TokenCredential | undefined;
let company: { id: string; name: string } | undefined;
let homeCurrency: string | undefined;
const accounts = new Map<string, string | undefined>();

function connection() {
  const env = process.env;
  const tenant = env.BC_TENANT_ID || env.GRAPH_TENANT_ID || "";
  const id = env.BC_CLIENT_ID || env.GRAPH_CLIENT_ID;
  const secret = env.BC_CLIENT_SECRET || env.GRAPH_CLIENT_SECRET;
  if (!env.BC_ENVIRONMENT || !env.BC_COMPANY_NAME) throw new BcError("BC_ENVIRONMENT and BC_COMPANY_NAME are not set.", 400);
  credential ??= tenant && id && secret ? new ClientSecretCredential(tenant, id, secret) : new DefaultAzureCredential();
  const root = `https://api.businesscentral.dynamics.com/v2.0/${tenant ? `${tenant}/` : ""}${encodeURIComponent(env.BC_ENVIRONMENT)}`;
  return { root, companyName: env.BC_COMPANY_NAME, credential };
}

async function send<T>(url: string, method = "GET", body?: unknown): Promise<T> {
  const token = await connection().credential.getToken("https://api.businesscentral.dynamics.com/.default");
  if (!token) throw new Error("Could not get a Business Central token.");
  const res = await fetch(url, {
    method,
    headers: {
      Authorization: `Bearer ${token.token}`,
      Accept: "application/json",
      "Content-Type": "application/json",
      ...(method === "PATCH" || method === "DELETE" ? { "If-Match": "*" } : {}),
    },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const answer = await res.text();
  if (!res.ok) {
    let message = answer;
    try {
      message = JSON.parse(answer).error.message;
    } catch {
      // not JSON
    }
    throw new BcError(`Business Central: ${message.replace(/\s*CorrelationId:.*$/s, "").slice(0, 300)}`, res.status);
  }
  return (answer ? JSON.parse(answer) : undefined) as T;
}

export async function companyName(): Promise<string> {
  const { root, companyName: wanted } = connection();
  if (!company) {
    const { value } = await send<{ value: { id: string; name: string }[] }>(`${root}/api/v2.0/companies`);
    company = value.find((candidate) => candidate.name === wanted);
    if (!company) throw new BcError(`Business Central has no company "${wanted}" that this application may open.`, 404);
  }
  return company.name;
}

/** The standard API, inside the company. */
async function api<T = Json>(path: string, method = "GET", body?: unknown): Promise<T> {
  await companyName();
  return send<T>(`${connection().root}/api/v2.0/companies(${company!.id})${path}`, method, body);
}

async function all(path: string): Promise<Json[]> {
  const rows: Json[] = [];
  let page = await api<{ value: Json[]; "@odata.nextLink"?: string }>(path);
  for (;;) {
    rows.push(...page.value);
    if (!page["@odata.nextLink"]) return rows;
    page = await send(page["@odata.nextLink"]);
  }
}

const quoted = (value: string): string => `'${encodeURIComponent(value.replace(/'/g, "''"))}'`;
const find = async (set: string, filter: string): Promise<Json[]> => (await api<{ value: Json[] }>(`/${set}?$filter=${filter}`)).value;
const plain = (value: unknown): string => text(value).toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");

/** The vendor or customer with this tax number or name. */
export function matchParty(rows: Json[], name: string, taxId: string): Json | undefined {
  const tax = plain(taxId);
  const wanted = plain(name);
  return (
    (tax ? rows.find((row) => plain(row.taxRegistrationNumber) === tax) : undefined) ??
    (wanted ? rows.find((row) => plain(row.displayName) === wanted) : undefined)
  );
}

/**
 * Business Central refuses documents for a vendor or customer without posting groups, and the standard API cannot set
 * them. They are taken from the BC_*_POSTING_GROUPS setting ("posting,business,VAT"), or else from the first one.
 */
async function ensurePostingGroups(kind: PartyKind, number: string): Promise<void> {
  const vendor = kind === "vendors";
  const service = `${connection().root}/ODataV4/Company('${encodeURIComponent(await companyName())}')/${vendor ? "workflowVendors" : "workflowCustomers"}`;
  const own = vendor ? "vendorPostingGroup" : "customerPostingGroup";
  const row = (await send<{ value: Json[] }>(`${service}?$filter=number eq ${quoted(number)}`)).value[0];
  if (!row || (row[own] && row.genBusPostingGroup)) return;
  let groups = text(process.env[vendor ? "BC_VENDOR_POSTING_GROUPS" : "BC_CUSTOMER_POSTING_GROUPS"])
    .split(",")
    .map((group) => group.trim());
  if (groups.length !== 3) {
    const model = (await send<{ value: Json[] }>(`${service}?$top=50`)).value.find((other) => other[own] && other.genBusPostingGroup);
    if (!model) throw new BcError(`Business Central has no ${vendor ? "vendor" : "customer"} to copy posting groups from.`, 400);
    groups = [text(model[own]), text(model.genBusPostingGroup), text(model.vatBusPostingGroup)];
  }
  await send(`${service}(${text(row.id)})`, "PATCH", { [own]: groups[0], genBusPostingGroup: groups[1], vatBusPostingGroup: groups[2] });
}

/** The number of the vendor or customer, who is saved first when new. */
export async function ensureParty(
  kind: PartyKind,
  name: string,
  taxId = ""
): Promise<{ number: string; created: boolean; taxRefused?: boolean }> {
  const found = matchParty(await all(`/${kind}`), name, taxId);
  let party = found;
  let taxRefused = false;
  if (!party) {
    const fields = { displayName: name.slice(0, 100) };
    const tax = taxId && taxId.length <= 20 ? { taxRegistrationNumber: taxId } : {};
    // Without a country, Business Central checks the tax number against the company's own format.
    const country = /^\d{2}[A-Z]{5}\d{4}[A-Z][0-9A-Z]{3}$/i.test(taxId) ? { country: "IN" } : {};
    try {
      party = await api<Json>(`/${kind}`, "POST", { ...fields, ...tax, ...country });
    } catch (err) {
      // A tax number in a format Business Central does not accept must not stop the invoice.
      if (!(err instanceof BcError && err.message.includes("formats are acceptable"))) throw err;
      taxRefused = true;
      party = await api<Json>(`/${kind}`, "POST", fields);
    }
  }
  const number = text(party.number);
  await ensurePostingGroups(kind, number);
  return { number, created: !found, taxRefused };
}

/** Business Central leaves the currency of its own money blank. */
async function currencyCode(currency: string): Promise<string> {
  homeCurrency ??= text((await api<{ value: Json[] }>("/generalLedgerSetup")).value[0]?.localCurrencyCode);
  return currency === homeCurrency ? "" : currency;
}

async function accountId(number: string): Promise<string | undefined> {
  if (!number) return undefined;
  if (!accounts.has(number)) {
    const row = (await find("accounts", `number eq ${quoted(number)}`))[0];
    accounts.set(number, row && row.directPosting !== false && row.accountType === "Posting" ? text(row.id) : undefined);
  }
  return accounts.get(number);
}

/** The first of these account numbers that exists and takes entries. */
export async function usableAccount(...numbers: string[]): Promise<string> {
  for (const number of numbers) if (await accountId(number)) return number;
  throw new BcError(`None of the G/L accounts ${numbers.filter(Boolean).join(", ") || "(none set)"} can be used in Business Central.`, 400);
}

/**
 * The total with tax, added up from the lines: the total on the document itself can lag behind them. netAmount* are the
 * line fields Business Central fills in (amountIncludingTax stays 0 on a purchase invoice).
 */
export const sumOf = (lines: Json[], field: string): number =>
  Math.round(lines.reduce((sum, line) => sum + (Number(line[field]) || 0), 0) * 100) / 100;

const linesOf = async (set: string, lineSet: string, id: string): Promise<Json[]> =>
  (await api<{ value: Json[] }>(`/${set}(${id})/${lineSet}`)).value;

/** Adds the lines to a document and returns Business Central's total. */
async function fill(set: string, lineSet: string, id: string, priceField: string, amounts: Amounts, exact: boolean): Promise<number> {
  const add = async (line: BcLine) =>
    api(`/${set}(${id})/${lineSet}`, "POST", {
      lineType: "Account",
      accountId: await accountId(line.account),
      description: line.description.slice(0, 100),
      quantity: line.quantity,
      [priceField]: line.price,
    });
  for (const line of amounts.lines) await add(line);
  let lines = await linesOf(set, lineSet, id);
  if (amounts.tax > 0 && !sumOf(lines, "netTaxAmount")) {
    await add({ description: "Tax", quantity: 1, price: amounts.tax, account: await usableAccount(amounts.taxAccount) });
    lines = await linesOf(set, lineSet, id);
  }
  const total = sumOf(lines, "netAmountIncludingTax");
  if (exact && Math.abs(total - amounts.total) > 1) {
    throw new BcError(`Business Central makes the total ${total}, but the invoice says ${amounts.total}. Check the tax setup.`, 400);
  }
  return total;
}

/** A document that could not be completed is removed again, so that no half-made record stays behind. */
async function orRemove<T>(set: string, id: string, run: () => Promise<T>): Promise<T> {
  try {
    return await run();
  } catch (err) {
    await api(`/${set}(${id})`, "DELETE").catch(() => undefined);
    throw err;
  }
}

export interface PurchaseInvoice {
  vendorNumber: string;
  invoiceNumber: string;
  invoiceDate: string;
  dueDate: string;
  currency: string;
}

/**
 * Creates and posts a purchase invoice. One already posted for this vendor and invoice number is returned instead.
 * A draft left by a posting that failed is filled again: removing it would leave an empty entry in Business Central.
 */
export async function postPurchaseInvoice(invoice: PurchaseInvoice, amounts: Amounts): Promise<{ number: string; existed: boolean }> {
  const reference = invoice.invoiceNumber.slice(0, 35);
  const filter = `vendorNumber eq ${quoted(invoice.vendorNumber)} and vendorInvoiceNumber eq ${quoted(reference)}`;
  // Entries without an amount only keep the number series unbroken.
  const posted = async () =>
    (await find("purchaseInvoices", filter)).find((row) => row.status !== "Draft" && Number(row.totalAmountIncludingTax) > 0);
  const done = await posted();
  if (done) return { number: text(done.number), existed: true };

  const draft = (await find("purchaseInvoices", filter)).find((row) => row.status === "Draft");
  const header =
    draft ??
    (await api<Json>("/purchaseInvoices", "POST", {
      vendorNumber: invoice.vendorNumber,
      vendorInvoiceNumber: reference,
      invoiceDate: invoice.invoiceDate,
      postingDate: new Date().toISOString().slice(0, 10),
      ...(invoice.dueDate ? { dueDate: invoice.dueDate } : {}),
      currencyCode: await currencyCode(invoice.currency),
    }));
  const id = text(header.id);
  const lineSet = "purchaseInvoiceLines";
  const write = () => fill("purchaseInvoices", lineSet, id, "unitCost", amounts, true);
  if (draft) {
    for (const line of await linesOf("purchaseInvoices", lineSet, id)) {
      await api(`/purchaseInvoices(${id})/${lineSet}(${text(line.id)})`, "DELETE");
    }
    await write();
  } else await orRemove("purchaseInvoices", id, write);

  try {
    await api(`/purchaseInvoices(${id})/Microsoft.NAV.post`, "POST");
  } catch (err) {
    if (!refused(err)) throw err;
    throw new BcError(`${err.message} Draft ${text(header.number)} stays in Business Central until this is put right.`, err.status);
  }
  // Posting gives the invoice its final number.
  return { number: text((await posted())?.number ?? header.number), existed: false };
}

/** A purchase order, saved but not received or invoiced. Business Central gives it its number. */
export async function createPurchaseOrder(
  order: { vendorNumber: string; orderDate: string; currency: string },
  amounts: Amounts
): Promise<string> {
  const header = await api<Json>("/purchaseOrders", "POST", {
    vendorNumber: order.vendorNumber,
    orderDate: order.orderDate,
    currencyCode: await currencyCode(order.currency),
  });
  const id = text(header.id);
  await orRemove("purchaseOrders", id, () => fill("purchaseOrders", "purchaseOrderLines", id, "directUnitCost", amounts, false));
  return text(header.number);
}

export interface SalesOrder {
  customerNumber: string;
  reference: string; // the customer's PO number
  orderDate: string;
  deliveryDate: string;
  currency: string;
}

/** A sales order, saved but not shipped or invoiced. One already there for this customer PO is returned instead. */
export async function createSalesOrder(order: SalesOrder, amounts: Amounts): Promise<{ number: string; existed: boolean; total: number }> {
  const reference = order.reference.slice(0, 35);
  const earlier = (
    await find("salesOrders", `customerNumber eq ${quoted(order.customerNumber)} and externalDocumentNumber eq ${quoted(reference)}`)
  )[0];
  if (earlier) {
    const lines = await linesOf("salesOrders", "salesOrderLines", text(earlier.id));
    return { number: text(earlier.number), existed: true, total: sumOf(lines, "netAmountIncludingTax") };
  }
  const header = await api<Json>("/salesOrders", "POST", {
    customerNumber: order.customerNumber,
    externalDocumentNumber: reference,
    orderDate: order.orderDate,
    ...(order.deliveryDate ? { requestedDeliveryDate: order.deliveryDate } : {}),
    currencyCode: await currencyCode(order.currency),
  });
  const id = text(header.id);
  const total = await orRemove("salesOrders", id, () => fill("salesOrders", "salesOrderLines", id, "unitPrice", amounts, false));
  return { number: text(header.number), existed: false, total };
}
