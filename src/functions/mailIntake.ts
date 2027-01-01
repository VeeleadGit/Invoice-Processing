import { app, InvocationContext } from "@azure/functions";
import { Arrival, fileKind, libraryOf, receiveFile } from "../services/intake";
import { syncRecord } from "../services/record";
import { listMailboxes, Subscription, watchedAddress } from "../services/subscriptions";
import { graph } from "../shared/graph";
import { equals, getItems } from "../shared/lists";
import { writeLog } from "../shared/log";
import { FileMessage, invoiceQueue, MailMessage } from "../shared/queues";
import { loadRules } from "../shared/rules";

interface Message {
  receivedDateTime: string;
  internetMessageId: string;
  subject?: string;
  from?: { emailAddress?: { address?: string; name?: string } };
}

interface Attachment {
  name: string;
  isInline: boolean;
  size: number;
  contentBytes?: string;
}

const gone = (err: unknown): boolean => err instanceof Error && / failed: 404 /.test(err.message);

/** Says in the audit trail why a mail made no new record. Handling the same mail again adds nothing. */
async function noteRepeat(documentId: string, arrival: Arrival): Promise<void> {
  const description =
    `Same file received again by email from ${arrival.sender}, subject "${arrival.subject}", ` +
    `received ${arrival.receivedAt.slice(0, 16).replace("T", " ")} UTC. Not processed again.`;
  const logs = await getItems("ProcessingLogs", equals("DocumentID", documentId));
  if (logs.some((log) => log.fields.EventDescription === description)) return;
  await writeLog({
    documentId,
    type: libraryOf(documentId) === "OrderDocuments" ? "Order" : undefined,
    event: "Exception",
    code: "DUPLICATE_FILE",
    description,
  });
  await syncRecord(documentId);
}

export async function takeInMail(mail: MailMessage, context: InvocationContext): Promise<FileMessage[]> {
  let message: Message;
  let attachments: Attachment[];
  let subscription: Subscription;
  const path = `/users/${encodeURIComponent(mail.user)}/messages/${encodeURIComponent(mail.messageId)}`;
  try {
    subscription = await graph<Subscription>(`/subscriptions/${encodeURIComponent(mail.subscriptionId)}`);
    message = await graph<Message>(`${path}?$select=receivedDateTime,internetMessageId,from,subject`);
    attachments = (await graph<{ value: Attachment[] }>(`${path}/attachments`)).value;
  } catch (err) {
    if (!gone(err)) throw err;
    context.warn("The mail or its watch no longer exists; skipped.");
    return [];
  }

  // Only mailboxes still in the list, and only mail that arrived after the mailbox was added.
  const address = watchedAddress(subscription.resource);
  const mailbox = (await listMailboxes()).find((candidate) => candidate.address === address);
  if (!mailbox || new Date(message.receivedDateTime) < new Date(mailbox.addedAt)) return [];

  const { MAX_ATTACHMENT_MB } = await loadRules();
  const queued: FileMessage[] = [];
  for (const attachment of attachments) {
    // Inline files are signature pictures and the like.
    if (attachment.isInline || !attachment.contentBytes) continue;
    const file = Buffer.from(attachment.contentBytes, "base64");
    const kind = fileKind(file);
    if (!kind || file.length > MAX_ATTACHMENT_MB * 1024 * 1024) {
      context.log(`Skipped ${attachment.name}: not a PDF or image, or too large.`);
      continue;
    }
    const arrival: Arrival = {
      source: "Email",
      sender: message.from?.emailAddress?.address ?? "unknown",
      messageId: message.internetMessageId,
      receivedAt: message.receivedDateTime,
      // Blob metadata is small, so long texts are cut.
      fileName: attachment.name.slice(-150),
      subject: (message.subject ?? "").slice(0, 200),
      senderName: (message.from?.emailAddress?.name ?? "").slice(0, 100),
      mailbox: address,
    };
    const received = await receiveFile(file, arrival);
    if (received.isNew) queued.push({ key: received.key });
    else {
      context.log(`${attachment.name} was already taken in as ${received.documentId}.`);
      if (received.documentId && !received.sameMail) {
        await noteRepeat(received.documentId, arrival).catch((err) => context.warn(`The repeat was not noted: ${err}`));
      }
    }
  }
  return queued;
}

app.storageQueue("mailIntake", {
  queueName: "mail-intake",
  connection: "AzureWebJobsStorage",
  extraOutputs: [invoiceQueue],
  handler: async (entry, context) => {
    const queued = await takeInMail(entry as MailMessage, context);
    if (queued.length) context.extraOutputs.set(invoiceQueue, queued);
  },
});
