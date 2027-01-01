import { app, InvocationContext } from "@azure/functions";
import { keepSubscriptions, listMailboxes, recentMail, renew, Subscription, watchedAddress } from "../services/subscriptions";
import { graph } from "../shared/graph";
import { MailMessage, mailQueue } from "../shared/queues";
import { Notification, trusted, webhook } from "./graphNotifications";

/** Acts on one warning from Graph; returns mails that may have been missed. */
async function handleEvent(entry: Notification, context: InvocationContext): Promise<MailMessage[]> {
  context.log(`Mail watch event: ${entry.lifecycleEvent}`);
  if (!entry.subscriptionId) return [];
  if (entry.lifecycleEvent === "reauthorizationRequired") await renew(entry.subscriptionId);
  if (entry.lifecycleEvent === "subscriptionRemoved") return (await keepSubscriptions()).catchUp;
  if (entry.lifecycleEvent === "missed") {
    const subscription = await graph<Subscription>(`/subscriptions/${encodeURIComponent(entry.subscriptionId)}`);
    const address = watchedAddress(subscription.resource);
    const mailbox = (await listMailboxes()).find((candidate) => candidate.address === address);
    if (mailbox) return recentMail(mailbox, subscription.id);
  }
  return [];
}

app.http("graphLifecycle", {
  methods: ["POST"],
  authLevel: "anonymous",
  route: "graph/lifecycle",
  extraOutputs: [mailQueue],
  handler: (req, context) =>
    webhook(req, context, async (body, clientState) => {
      const messages: MailMessage[] = [];
      for (const entry of trusted(body, clientState)) messages.push(...(await handleEvent(entry, context)));
      if (messages.length) context.extraOutputs.set(mailQueue, messages);
    }),
});
