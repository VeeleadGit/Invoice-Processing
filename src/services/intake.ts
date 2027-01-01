import { BlobServiceClient, ContainerClient } from "@azure/storage-blob";
import { createHash } from "crypto";
import { graph } from "../shared/graph";
import { createItem, equals, getItem, getItems, ListItem, sitePath, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { text } from "../shared/values";
import { UNKNOWN } from "./checks";

export interface FileKind {
  mimeType: string;
  extension: string;
  fileType: "PDF" | "JPG" | "PNG";
}

/** Recognises a PDF, PNG or JPEG by its first bytes, whatever its name says. */
export function fileKind(file: Buffer): FileKind | undefined {
  const start = file.subarray(0, 4).toString("latin1");
  if (start === "%PDF") return { mimeType: "application/pdf", extension: "pdf", fileType: "PDF" };
  if (start === "\x89PNG") return { mimeType: "image/png", extension: "png", fileType: "PNG" };
  if (file[0] === 0xff && file[1] === 0xd8 && file[2] === 0xff) return { mimeType: "image/jpeg", extension: "jpg", fileType: "JPG" };
  return undefined;
}

export interface Arrival {
  source: "Email" | "Manual Upload";
  sender: string;
  messageId: string;
  receivedAt: string;
  fileName: string;
  subject: string;
  senderName: string;
  mailbox: string;
}

/** Where the record made from a file is, once there is one. */
export interface Filed {
  list: "Invoices" | "CustomerOrders";
  recordId: string;
  documentId: string;
}

/**
 * Files wait in Azure storage until they have been read, because only then is it known whether they are a supplier's
 * invoice or a customer's order. A file is stored under its hash, so the same file is taken in once.
 */
async function incoming(): Promise<ContainerClient> {
  const connection = process.env.AzureWebJobsStorage;
  if (!connection) throw new Error("AzureWebJobsStorage is not set.");
  const container = BlobServiceClient.fromConnectionString(connection).getContainerClient("incoming");
  await container.createIfNotExists();
  return container;
}

export const invoiceByHash = async (hash: string): Promise<ListItem | undefined> =>
  (await getItems("Invoices", equals("IntakeKey", hash)))[0];

/**
 * Keeps the file for reading. isNew is false when it was already filed and that record still exists; sameMail then says
 * that this is the very mail it was filed from, handled a second time, and not the file arriving again.
 */
export async function receiveFile(
  file: Buffer,
  arrival: Arrival
): Promise<{ key: string; isNew: boolean; documentId?: string; sameMail?: boolean }> {
  const key = createHash("sha256").update(file).digest("hex");
  const blob = (await incoming()).getBlockBlobClient(key);
  if (await blob.exists()) {
    const { metadata } = await blob.getProperties();
    // Not filed yet: queue it again in case the last attempt was lost.
    if (!metadata?.documentid) return { key, isNew: true };
    const record = await getItem(metadata.list, metadata.recordid);
    if (record && text(record.fields.Title) === metadata.documentid) {
      const sameMail = decodeURIComponent(metadata.messageid ?? "") === arrival.messageId && arrival.messageId !== "";
      return { key, isNew: false, documentId: metadata.documentid, sameMail };
    }
  } else {
    const known = await invoiceByHash(key);
    if (known) return { key, isNew: false, documentId: text(known.fields.Title) };
  }
  // Metadata must be plain ASCII.
  const metadata = Object.fromEntries(Object.entries(arrival).map(([name, value]) => [name.toLowerCase(), encodeURIComponent(value)]));
  await blob.uploadData(file, { metadata });
  return { key, isNew: true };
}

export async function readReceived(key: string): Promise<{ file: Buffer; arrival: Arrival; filed: boolean }> {
  const blob = (await incoming()).getBlockBlobClient(key);
  const { metadata = {} } = await blob.getProperties();
  const value = (name: string): string => decodeURIComponent(metadata[name] ?? "");
  return {
    file: await blob.downloadToBuffer(),
    arrival: {
      source: value("source") as Arrival["source"],
      sender: value("sender"),
      messageId: value("messageid"),
      receivedAt: value("receivedat"),
      fileName: value("filename"),
      subject: value("subject"),
      senderName: value("sendername"),
      mailbox: value("mailbox"),
    },
    filed: Boolean(metadata.documentid),
  };
}

export async function markFiled(key: string, filed: Filed): Promise<void> {
  const blob = (await incoming()).getBlockBlobClient(key);
  const { metadata = {} } = await blob.getProperties();
  await blob.setMetadata({ ...metadata, list: filed.list, recordid: filed.recordId, documentid: filed.documentId });
}

export type Library = "InvoiceDocuments" | "OrderDocuments";

export const libraryOf = (documentId: string): Library =>
  documentId.startsWith("ORD-") ? "OrderDocuments" : "InvoiceDocuments";

/** A document's own folder: records/<year>/INV-<year>-<id> for an invoice, ORD-50<id> for a customer order. */
export const folderOf = (documentId: string): string =>
  libraryOf(documentId) === "OrderDocuments" ? documentId : `records/${documentId.slice(4, 8)}/${documentId}`;

/** The invoice's own year decides its folder; without a readable date, the year it arrived. */
export const documentYear = (invoiceDate: string, receivedAt: string): string =>
  (/^20\d\d-/.test(invoiceDate) ? invoiceDate : receivedAt).slice(0, 4);

/** The attachment's own name, made safe, after the start of its hash. */
export function attachmentName(key: string, fileName: string, extension: string): string {
  const base = fileName
    .replace(/^.*[\\/]/, "")
    .replace(/\.[^.]*$/, "")
    .replace(/[^\p{L}\p{N}._-]+/gu, "_")
    .slice(0, 100);
  return `${key.slice(0, 8)}-${base || "document"}.${extension}`;
}

export async function drive(library: Library): Promise<string> {
  const { value } = await graph<{ value: { id: string; name: string }[] }>(`${await sitePath()}/drives`);
  const found = value.find((candidate) => candidate.name === library);
  if (!found) throw new Error(`The ${library} library was not found.`);
  return `/drives/${found.id}`;
}

/** Uploads to a document library (folders in the path are created) and fills in the file's columns, if any. */
export async function storeDocument(
  library: Library,
  path: string,
  file: Buffer,
  fields?: Record<string, unknown>
): Promise<void> {
  const root = await drive(library);
  const safe = path.split("/").map(encodeURIComponent).join("/");
  const uploaded = await graph<{ id: string }>(`${root}/root:/${safe}:/content`, "PUT", file);
  if (fields) await graph(`${root}/items/${uploaded.id}/listItem/fields`, "PATCH", fields);
}

export const fileColumns = (file: Buffer, arrival: Arrival) => ({
  SourceEmail: arrival.sender,
  ReceivedTimestamp: arrival.receivedAt,
  FileType: fileKind(file)?.fileType,
  FileSizeKB: Math.ceil(file.length / 1024),
  AIExtractionStatus: "Completed",
});

/** The Invoices record of a received file, created with its stored document when there is none yet. */
export async function invoiceRecord(key: string, file: Buffer, arrival: Arrival, invoiceDate = ""): Promise<ListItem> {
  let item = await invoiceByHash(key);
  if (item && text(item.fields.Title) !== "NEW") return item;
  item ??= await createItem("Invoices", {
    Title: "NEW",
    IntakeKey: key,
    FileHash: key,
    InvoiceNumber: UNKNOWN,
    SupplierName: UNKNOWN,
    InvoiceDate: arrival.receivedAt,
    ReceivedDate: arrival.receivedAt,
    Currency: "INR",
    Subtotal: 0,
    TotalAmount: 0,
    Priority: "Medium",
    TouchlessFlag: false,
    ProcessingStatus: "Email Intake",
    SourceChannel: arrival.source,
    EmailMessageID: arrival.messageId.slice(0, 255),
  });
  const documentId = `INV-${documentYear(invoiceDate, arrival.receivedAt)}-${item.id.padStart(6, "0")}`;
  const name = attachmentName(key, arrival.fileName, fileKind(file)?.extension ?? "pdf");
  await storeDocument("InvoiceDocuments", `${folderOf(documentId)}/${name}`, file, {
    InvoiceRecordID: documentId,
    ...fileColumns(file, arrival),
  });
  await updateItem("Invoices", item.id, { Title: documentId });
  await writeLog({
    documentId,
    event: "Stage Change",
    to: "Email Intake",
    description: `Received by ${arrival.source.toLowerCase()} from ${arrival.sender}`,
  });
  return { id: item.id, fields: { ...item.fields, Title: documentId, ProcessingStatus: "Email Intake" } };
}
