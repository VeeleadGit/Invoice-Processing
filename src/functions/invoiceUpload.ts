import { app, HttpRequest, HttpResponseInit, InvocationContext } from "@azure/functions";
import { fileKind, receiveFile } from "../services/intake";
import { invoiceQueue } from "../shared/queues";
import { loadRules } from "../shared/rules";
import { findActor, mayAct } from "../shared/users";

const MAY_UPLOAD = ["AP Processor", "AP Manager", "Admin"];

export async function uploadHandler(req: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const { MAX_ATTACHMENT_MB } = await loadRules();
  const limit = MAX_ATTACHMENT_MB * 1024 * 1024;
  const tooLarge = { status: 413, jsonBody: { error: `The file is larger than ${MAX_ATTACHMENT_MB} MB.` } };
  if (Number(req.headers.get("content-length")) > limit * 1.4) return tooLarge;

  let body: { contentBase64?: unknown; fileName?: unknown; actor?: unknown };
  try {
    body = (await req.json()) as typeof body;
  } catch {
    return { status: 400, jsonBody: { error: "The request body is not valid JSON." } };
  }
  const actor = await findActor(req, body?.actor);
  if (!actor || !mayAct(actor, MAY_UPLOAD)) return { status: 403, jsonBody: { error: "You may not upload invoices." } };

  const file = Buffer.from(typeof body.contentBase64 === "string" ? body.contentBase64 : "", "base64");
  if (file.length > limit) return tooLarge;
  const kind = fileKind(file);
  if (!kind) return { status: 400, jsonBody: { error: "Send a PDF, PNG or JPEG file as contentBase64." } };

  const fileName = typeof body.fileName === "string" && body.fileName ? body.fileName.slice(-150) : `upload.${kind.extension}`;
  const received = await receiveFile(file, {
    source: "Manual Upload",
    sender: actor.email,
    messageId: "",
    receivedAt: new Date().toISOString(),
    fileName,
    subject: `Uploaded: ${fileName}`,
    senderName: actor.name,
    mailbox: "",
  });
  if (!received.isNew) {
    return { status: 409, jsonBody: { error: "This file is already in the system.", documentId: received.documentId } };
  }
  context.extraOutputs.set(invoiceQueue, { key: received.key });
  // The record appears once the file has been read, about a minute later.
  return { status: 202, jsonBody: { message: "Received. It is being read.", fileKey: received.key } };
}

app.http("invoiceUpload", {
  methods: ["POST"],
  authLevel: "function",
  route: "invoices/upload",
  extraOutputs: [invoiceQueue],
  handler: uploadHandler,
});
