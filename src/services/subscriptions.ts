import { graph } from "../shared/graph";
import { getItems } from "../shared/lists";
import { MailMessage } from "../shared/queues";
import { text } from "../shared/values";

const LIFETIME_HOURS = 70;
const RENEW_WHEN_HOURS_LEFT = 24;
const hoursFromNow = (hours: number): string => new Date(Date.now() + hours * 3600_000).toISOString();

export interface Subscription {
  id: string;
  resource: string;
  notificationUrl: string;
  lifecycleNotificationUrl?: string | null;
  expirationDateTime: string;
}

export interface Mailbox {
  address: string;
  addedAt: string;
}

export async function listMailboxes(): Promise<Mailbox[]> {
  return (await getItems("Mailboxes"))
    .map((item) => ({
      address: text(item.fields.EmailAddress).toLowerCase(),
      addedAt: text(item.fields.Created),
    }))
    .filter((mailbox) => mailbox.address);
}

/** The mailbox a subscription watches, from its resource "/users/<address>/mailFolders('inbox')/messages". */
export const watchedAddress = (resource: string): string =>
  decodeURIComponent(/users\/([^/]+)\//i.exec(resource)?.[1] ?? "").toLowerCase();

function addresses(): { notificationUrl: string; lifecycleNotificationUrl: string } {
  const host = process.env.WEBSITE_HOSTNAME;
  if (!host) throw new Error("WEBSITE_HOSTNAME is not set.");
  return {
    notificationUrl: `https://${host}/api/graph/notifications`,
    lifecycleNotificationUrl: `https://${host}/api/graph/lifecycle`,
  };
}

/** Recent mails with attachments, to cover any time a mailbox was not being watched. */
export async function recentMail(mailbox: Mailbox, subscriptionId: string): Promise<MailMessage[]> {
  const dayAgo = hoursFromNow(-24);
  const since = mailbox.addedAt > dayAgo ? mailbox.addedAt : dayAgo;
  const { value } = await graph<{ value: { id: string; hasAttachments: boolean }[] }>(
    `/users/${encodeURIComponent(mailbox.address)}/mailFolders/inbox/messages` +
      `?$filter=receivedDateTime ge ${new Date(since).toISOString()}&$select=id,hasAttachments&$top=100`
  );
  return value
    .filter((message) => message.hasAttachments)
    .map((message) => ({ subscriptionId, user: mailbox.address, messageId: message.id }));
}

export async function renew(subscriptionId: string): Promise<void> {
  await graph(`/subscriptions/${encodeURIComponent(subscriptionId)}`, "PATCH", {
    expirationDateTime: hoursFromNow(LIFETIME_HOURS),
  });
}

export interface KeepResult {
  watching: string[];
  errors: string[];
  catchUp: MailMessage[];
}

/** Makes the Graph subscriptions match the Mailboxes list: create, renew and remove. */
export async function keepSubscriptions(): Promise<KeepResult> {
  const urls = addresses();
  const clientState = process.env.MAIL_CLIENT_STATE;
  if (!clientState) throw new Error("MAIL_CLIENT_STATE is not set.");
  const result: KeepResult = { watching: [], errors: [], catchUp: [] };
  const mailboxes = await listMailboxes();
  const existing = (await graph<{ value: Subscription[] }>("/subscriptions")).value.filter(
    (subscription) => subscription.notificationUrl === urls.notificationUrl
  );

  const keep = new Map<string, Subscription>();
  for (const subscription of existing) {
    const address = watchedAddress(subscription.resource);
    const wanted = mailboxes.some((mailbox) => mailbox.address === address);
    if (wanted && subscription.lifecycleNotificationUrl && !keep.has(address)) keep.set(address, subscription);
    else await graph(`/subscriptions/${subscription.id}`, "DELETE");
  }

  for (const mailbox of mailboxes) {
    try {
      const current = keep.get(mailbox.address);
      if (!current) {
        const created = await graph<Subscription>("/subscriptions", "POST", {
          changeType: "created",
          ...urls,
          resource: `/users/${mailbox.address}/mailFolders('inbox')/messages`,
          clientState,
          expirationDateTime: hoursFromNow(LIFETIME_HOURS),
        });
        result.catchUp.push(...(await recentMail(mailbox, created.id)));
      } else if (current.expirationDateTime < hoursFromNow(RENEW_WHEN_HOURS_LEFT)) {
        await renew(current.id);
      }
      result.watching.push(mailbox.address);
    } catch (err) {
      result.errors.push(`${mailbox.address}: ${(err instanceof Error ? err.message : String(err)).slice(0, 300)}`);
    }
  }
  return result;
}
