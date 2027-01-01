import { app, HttpRequest, HttpResponseInit, InvocationContext } from "@azure/functions";
import { createHash, timingSafeEqual } from "crypto";
import { MailMessage, mailQueue } from "../shared/queues";

const hash = (value: unknown): Buffer => createHash("sha256").update(String(value)).digest();

export interface Notification {
  clientState?: string;
  subscriptionId?: string;
  resource?: string;
  resourceData?: { id?: string };
  lifecycleEvent?: string;
}

/**
 * The entries of a Microsoft Graph notification that can be trusted. Anyone can call the address, so an entry
 * counts only when it carries the secret we gave Graph when subscribing.
 */
export function trusted(body: unknown, clientState: string): Notification[] {
  const entries = (body as { value?: unknown } | null)?.value;
  if (!Array.isArray(entries)) return [];
  return entries.filter((entry) => entry && timingSafeEqual(hash(entry.clientState), hash(clientState)));
}

export function readNotifications(body: unknown, clientState: string): MailMessage[] {
  const messages: MailMessage[] = [];
  for (const entry of trusted(body, clientState)) {
    const user = /^users\/([^/]+)\//i.exec(String(entry.resource))?.[1];
    const messageId = entry.resourceData?.id;
    if (user && entry.subscriptionId && typeof messageId === "string" && messageId) {
      messages.push({ subscriptionId: entry.subscriptionId, user, messageId });
    }
  }
  return messages;
}

/** Shared by both Graph webhooks: the address check, the secret and the JSON body. */
export async function webhook(
  req: HttpRequest,
  context: InvocationContext,
  handle: (body: unknown, clientState: string) => Promise<void>
): Promise<HttpResponseInit> {
  // When subscribing, Graph sends a token that must be echoed back to prove the address is ours.
  const validationToken = req.query.get("validationToken");
  if (validationToken) return { status: 200, headers: { "Content-Type": "text/plain" }, body: validationToken };

  const clientState = process.env.MAIL_CLIENT_STATE;
  if (!clientState) {
    context.error("MAIL_CLIENT_STATE is not set, so no notification can be trusted.");
    return { status: 500 };
  }
  let body: unknown;
  try {
    body = await req.json();
  } catch {
    return { status: 400 };
  }
  await handle(body, clientState);
  return { status: 202 };
}

app.http("graphNotifications", {
  methods: ["POST"],
  authLevel: "anonymous",
  route: "graph/notifications",
  extraOutputs: [mailQueue],
  // Graph wants a quick answer; the slow work happens off the queue.
  handler: (req, context) =>
    webhook(req, context, async (body, clientState) => {
      const messages = readNotifications(body, clientState);
      if (messages.length) context.extraOutputs.set(mailQueue, messages);
      context.log(`Queued ${messages.length} new mail(s).`);
    }),
});
