import { app, HttpRequest, HttpResponseInit, InvocationContext } from "@azure/functions";
import { keepSubscriptions } from "../services/subscriptions";
import { graph } from "../shared/graph";
import { createItem, deleteItem, getItems, ListItem, updateItem } from "../shared/lists";
import { mailQueue } from "../shared/queues";
import { findActor, mayAct } from "../shared/users";
import { text } from "../shared/values";

/** A setting is a SystemConfiguration row with a value type. Other rows are internal and stay hidden. */
const isSetting = (item: ListItem): boolean => Boolean(text(item.fields.ValueType));

/** What is wrong with a new value, or undefined when it can be saved. */
function problemWith(key: string, type: string, value: string): string | undefined {
  if (!value) return "needs a value";
  if (value.length > 255) return "is longer than 255 characters";
  if (type === "Number" || type === "Percentage") {
    if (!/^\d+(\.\d+)?$/.test(value)) return "must be a number, 0 or more";
    if ((type === "Percentage" || key.includes("CONFIDENCE")) && Number(value) > 100) return "must be between 0 and 100";
  }
  if (type === "Boolean" && value !== "true" && value !== "false") return "must be true or false";
  if (type === "URL" && !/^https:\/\/[^\s/]+\S*$/.test(value)) return "must be an https:// address";
  return undefined;
}

export interface Changes {
  errors: string[];
  updates: { id: string; key: string; value: string }[];
  adds: string[];
  removes: { id: string; address: string }[];
}

/** Checks a whole save request against what is stored, so that nothing is written when any part is wrong. */
export function planChanges(body: unknown, settings: ListItem[], mailboxes: ListItem[]): Changes {
  const plan: Changes = { errors: [], updates: [], adds: [], removes: [] };
  if (!body || typeof body !== "object" || Array.isArray(body)) {
    plan.errors.push("Send a JSON object.");
    return plan;
  }
  const { settings: values = {}, addMailboxes = [], removeMailboxes = [], ...unknown } = body as Record<string, unknown>;
  for (const name of Object.keys(unknown)) plan.errors.push(`Unknown field "${name}".`);

  if (!values || typeof values !== "object" || Array.isArray(values)) {
    plan.errors.push('"settings" must be an object of key and value.');
  } else {
    const byKey = new Map(settings.filter(isSetting).map((item) => [text(item.fields.Title), item]));
    for (const [key, raw] of Object.entries(values)) {
      const item = byKey.get(key);
      if (!item) {
        plan.errors.push(`There is no setting called ${key}.`);
        continue;
      }
      const value = ["string", "number", "boolean"].includes(typeof raw) ? text(raw) : "";
      const problem = problemWith(key, text(item.fields.ValueType), value);
      if (problem) plan.errors.push(`${key} ${problem}.`);
      else if (value !== text(item.fields.ConfigValue)) plan.updates.push({ id: item.id, key, value });
    }
  }

  if (!Array.isArray(addMailboxes) || !Array.isArray(removeMailboxes)) {
    plan.errors.push('"addMailboxes" and "removeMailboxes" must be lists of email addresses.');
    return plan;
  }
  const stored = new Map(mailboxes.map((item) => [text(item.fields.EmailAddress).toLowerCase(), item]));
  for (const raw of removeMailboxes) {
    const address = text(raw);
    const item = stored.get(address.toLowerCase());
    if (!item) plan.errors.push(`${address} is not in the mailbox list.`);
    else if (!plan.removes.some((removal) => removal.id === item.id)) plan.removes.push({ id: item.id, address });
  }
  const seen = new Set(stored.keys());
  for (const raw of addMailboxes) {
    const address = text(raw);
    if (!/^[^\s@/\\?#]+@[^\s@/\\?#]+\.[^\s@/\\?#]+$/.test(address)) plan.errors.push(`"${address}" is not an email address.`);
    else if (seen.has(address.toLowerCase())) plan.errors.push(`${address} is already in the mailbox list.`);
    else {
      seen.add(address.toLowerCase());
      plan.adds.push(address);
    }
  }
  return plan;
}

async function currentSettings(): Promise<{ mailboxes: object[]; settings: object[] }> {
  const [settings, mailboxes] = await Promise.all([getItems("SystemConfiguration"), getItems("Mailboxes")]);
  return {
    mailboxes: mailboxes.map(({ id, fields }) => ({ id, address: text(fields.EmailAddress), notes: text(fields.Notes) })),
    settings: settings.filter(isSetting).map(({ fields }) => ({
      key: text(fields.Title),
      value: text(fields.ConfigValue),
      category: text(fields.ConfigCategory),
      type: text(fields.ValueType),
      description: text(fields.Description),
      default: text(fields.DefaultValue),
    })),
  };
}

async function canReadInbox(address: string): Promise<boolean> {
  try {
    await graph(`/users/${encodeURIComponent(address)}/mailFolders/inbox?$select=id`);
    return true;
  } catch (err) {
    // 4xx: the mailbox does not exist or we are not allowed in. Anything else is not the caller's mistake.
    if (err instanceof Error && /failed: 4(00|03|04) /.test(err.message)) return false;
    throw err;
  }
}

export async function settingsHandler(req: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (req.method === "GET") return { status: 200, jsonBody: await currentSettings() };

  let body: unknown;
  try {
    body = await req.json();
  } catch {
    return { status: 400, jsonBody: { errors: ["The request body is not valid JSON."] } };
  }
  const { actor: claimed, ...request } = (body && typeof body === "object" ? body : {}) as Record<string, unknown>;
  const actor = await findActor(req, claimed);
  if (!actor || !mayAct(actor, ["Admin"])) return { status: 403, jsonBody: { errors: ["Only an Admin may change settings."] } };
  const [settings, mailboxes] = await Promise.all([getItems("SystemConfiguration"), getItems("Mailboxes")]);
  const plan = planChanges(request, settings, mailboxes);
  if (!plan.errors.length) {
    for (const address of plan.adds) {
      if (!(await canReadInbox(address))) plan.errors.push(`The inbox of ${address} cannot be read.`);
    }
  }
  if (plan.errors.length) return { status: 400, jsonBody: { errors: plan.errors } };

  const now = new Date().toISOString();
  for (const { id, value } of plan.updates) {
    await updateItem("SystemConfiguration", id, { ConfigValue: value, EffectiveFrom: now });
  }
  for (const address of plan.adds) await createItem("Mailboxes", { Title: address, EmailAddress: address });
  for (const { id } of plan.removes) await deleteItem("Mailboxes", id);
  if (plan.adds.length || plan.removes.length) {
    // Start or stop watching now rather than at the next timer run, which also repairs a failure here.
    try {
      context.extraOutputs.set(mailQueue, (await keepSubscriptions()).catchUp);
    } catch (err) {
      context.error(err);
    }
  }

  return {
    status: 200,
    jsonBody: {
      saved: {
        changed: plan.updates.map((update) => update.key),
        added: plan.adds,
        removed: plan.removes.map((removal) => removal.address),
      },
      ...(await currentSettings()),
    },
  };
}

app.http("settings", {
  methods: ["GET", "POST"],
  authLevel: "function",
  route: "settings",
  extraOutputs: [mailQueue],
  handler: settingsHandler,
});
