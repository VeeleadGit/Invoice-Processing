import { app, HttpRequest, HttpResponseInit, InvocationContext } from "@azure/functions";
import { InvoiceData } from "../services/checks";
import { ensurePurchaseOrder } from "../services/masterData";
import { syncRecord } from "../services/record";
import { findInvoice, pendingApprovals, readData, routeInvoice } from "../services/workflow";
import { ListItem, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { erpQueue } from "../shared/queues";
import { Actor, APPROVERS, findActor, mayAct } from "../shared/users";
import { lookupId, text } from "../shared/values";

const CORRECTORS = ["AP Processor", "AP Manager", "Admin"];
const ACTIONS = ["approve", "reject", "requestInfo", "correct"] as const;
type Action = (typeof ACTIONS)[number];

const TEXT_FIELDS = ["InvoiceNumber", "SupplierName", "SupplierTaxID", "PONumber", "CostCentre", "GLAccount"] as const;
const NUMBER_FIELDS = ["Subtotal", "Discount", "TaxAmount", "TotalAmount"] as const;

/** Applies a person's corrections to the stored values, refusing unknown columns and wrong types. */
export function applyChanges(data: InvoiceData, changes: unknown): { data: InvoiceData; errors: string[] } {
  const next = { ...data };
  const errors: string[] = [];
  if (changes === undefined) return { data: next, errors };
  if (!changes || typeof changes !== "object" || Array.isArray(changes)) {
    return { data: next, errors: ['"changes" must be an object.'] };
  }
  for (const [name, value] of Object.entries(changes)) {
    if ((TEXT_FIELDS as readonly string[]).includes(name) && typeof value === "string" && value.length <= 255) {
      next[name as (typeof TEXT_FIELDS)[number]] = value.trim();
    } else if ((NUMBER_FIELDS as readonly string[]).includes(name) && typeof value === "number" && value >= 0) {
      next[name as (typeof NUMBER_FIELDS)[number]] = value;
    } else if (name === "Currency" && typeof value === "string") {
      next.Currency = value.trim().toUpperCase();
    } else if (name === "InvoiceDate" && typeof value === "string" && /^\d{4}-\d{2}-\d{2}$/.test(value) && !Number.isNaN(Date.parse(value))) {
      next.InvoiceDate = value;
    } else errors.push(`${name} cannot be set to that value.`);
  }
  return { data: next, errors };
}

/** Why the action is not possible at the invoice's current step, or undefined when it is. */
export function notNow(action: Action, stage: string, approval: string): string | undefined {
  if (approval === "Rejected") return "The invoice was rejected.";
  if (stage === "ERP Posting" || stage === "Completed") return "The invoice is already approved.";
  if (action === "approve" && stage !== "Approval") return "Fix the exceptions first, then approve.";
  return undefined;
}

async function closeApprovals(documentId: string, status: string, actor: Actor, comment: string): Promise<void> {
  for (const row of await pendingApprovals(documentId)) {
    await updateItem("ApprovalWorkflow", row.id, {
      ApprovalStatus: status,
      ResponseDate: new Date().toISOString(),
      ApproverComments: comment,
    });
  }
}

async function decide(item: ListItem, action: Exclude<Action, "correct">, actor: Actor, comment: string): Promise<void> {
  const documentId = text(item.fields.Title);
  const now = new Date().toISOString();
  const outcome = {
    approve: { approval: "Approved", workflow: "Approved", stage: "ERP Posting" },
    reject: { approval: "Rejected", workflow: "Rejected", stage: "Completed" },
    requestInfo: { approval: "Returned", workflow: "Returned for Information", stage: text(item.fields.ProcessingStatus) },
  }[action];
  await closeApprovals(documentId, outcome.workflow, actor, comment);
  await updateItem("Invoices", item.id, {
    ApprovalStatus: outcome.approval,
    ProcessingStatus: outcome.stage,
    ApprovalComments: comment,
    ...(action === "approve" ? { ApprovedByLookupId: lookupId(actor.id), ApprovalDate: now } : {}),
  });
  await writeLog({
    documentId,
    event: "Approval Decision",
    actor: actor.name,
    from: text(item.fields.ProcessingStatus),
    to: outcome.stage,
    description: `${outcome.workflow}${comment ? `: ${comment}` : ""}`,
  });
}

export async function actionHandler(req: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const refuse = (status: number, error: string) => ({ status, jsonBody: { error } });
  let body: { action?: unknown; comment?: unknown; changes?: unknown; actor?: unknown };
  try {
    body = (await req.json()) as typeof body;
  } catch {
    return refuse(400, "The request body is not valid JSON.");
  }
  const action = ACTIONS.find((name) => name === body?.action);
  if (!action) return refuse(400, `"action" must be one of: ${ACTIONS.join(", ")}.`);
  const comment = text(body.comment).slice(0, 2000);
  if (!comment && (action === "reject" || action === "requestInfo")) return refuse(400, "Add a comment.");

  const actor = await findActor(req, body.actor);
  const allowed = action === "correct" ? CORRECTORS : APPROVERS;
  if (!actor || !mayAct(actor, allowed)) return refuse(403, "You may not do this.");
  const item = await findInvoice(req.params.id ?? "");
  if (!item) return refuse(404, "Invoice not found.");
  if (action === "approve" && !mayAct(actor, allowed, Number(item.fields.TotalAmount))) {
    return refuse(403, "The amount is above your approval limit.");
  }
  const blocked = notNow(action, text(item.fields.ProcessingStatus), text(item.fields.ApprovalStatus));
  if (blocked) return refuse(409, blocked);

  if (action === "correct") {
    const { data, errors } = applyChanges(readData(item), body.changes);
    if (errors.length) return refuse(400, errors.join(" "));
    await writeLog({
      documentId: text(item.fields.Title),
      event: "Human Action",
      actor: actor.name,
      description: `Corrected: ${Object.keys((body.changes as object) ?? {}).join(", ") || "checked again"}`,
    });
    const warnings = await ensurePurchaseOrder(data, undefined, item.id);
    if (await routeInvoice(item, data, { actor: actor.name, warnings })) context.extraOutputs.set(erpQueue, { invoiceId: item.id });
  } else {
    await decide(item, action, actor, comment);
    if (action === "approve") context.extraOutputs.set(erpQueue, { invoiceId: item.id });
  }

  await syncRecord(text(item.fields.Title)).catch((err) => context.warn(`record.json was not updated: ${err}`));
  const after = await findInvoice(item.id);
  return {
    status: 200,
    jsonBody: {
      documentId: text(item.fields.Title),
      processingStatus: text(after?.fields.ProcessingStatus),
      approvalStatus: text(after?.fields.ApprovalStatus),
      exceptions: text(after?.fields.ExceptionType),
    },
  };
}

app.http("invoiceActions", {
  methods: ["POST"],
  authLevel: "function",
  route: "invoices/{id}/actions",
  extraOutputs: [erpQueue],
  handler: actionHandler,
});
