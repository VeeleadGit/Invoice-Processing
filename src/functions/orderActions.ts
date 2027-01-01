import { app, HttpRequest, HttpResponseInit, InvocationContext } from "@azure/functions";
import { findOrder, OrderData, orderColumns, orderProblems, readOrder, routeOrder } from "../services/orders";
import { syncRecord } from "../services/record";
import { pendingApprovals } from "../services/workflow";
import { updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { erpQueue } from "../shared/queues";
import { APPROVERS, findActor, mayAct } from "../shared/users";
import { text } from "../shared/values";

const CORRECTORS = ["AP Processor", "AP Manager", "Admin"];
const ACTIONS = ["approve", "reject", "requestInfo", "correct"] as const;
const TEXT_FIELDS = ["CustomerName", "CustomerID", "CustomerPONumber", "QuotationNumber"];
const DATE_FIELDS = ["OrderDate", "DeliveryDate"];

export function applyOrderChanges(order: OrderData, changes: unknown): { order: OrderData; errors: string[] } {
  const next: Record<string, unknown> = { ...order };
  const errors: string[] = [];
  if (changes !== undefined && (!changes || typeof changes !== "object" || Array.isArray(changes))) {
    return { order, errors: ['"changes" must be an object.'] };
  }
  for (const [name, value] of Object.entries(changes ?? {})) {
    if (TEXT_FIELDS.includes(name) && typeof value === "string" && value.length <= 255) next[name] = value.trim();
    else if (name === "OrderAmount" && typeof value === "number" && value >= 0) next[name] = value;
    else if (name === "Currency" && typeof value === "string") next[name] = value.trim().toUpperCase();
    else if (DATE_FIELDS.includes(name) && typeof value === "string" && /^\d{4}-\d{2}-\d{2}$/.test(value) && !Number.isNaN(Date.parse(value))) {
      next[name] = value;
    } else errors.push(`${name} cannot be set to that value.`);
  }
  return { order: next as unknown as OrderData, errors };
}

export async function orderActionHandler(req: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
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
  const item = await findOrder(req.params.id ?? "");
  if (!item) return refuse(404, "Order not found.");
  const stage = text(item.fields.ProcessingStatus);
  if (action === "approve" && !mayAct(actor, allowed, Number(item.fields.OrderAmount))) {
    return refuse(403, "The amount is above your approval limit.");
  }
  if (text(item.fields.ApprovalStatus) === "Rejected") return refuse(409, "The order was rejected.");
  if (stage === "ERP Posting" || stage === "Completed") return refuse(409, "The order is already approved.");
  if (action === "approve" && stage !== "Approval") return refuse(409, "Fix the problems first, then approve.");

  const documentId = text(item.fields.Title);
  const close = async (status: string) => {
    for (const row of await pendingApprovals(documentId)) {
      await updateItem("ApprovalWorkflow", row.id, { ApprovalStatus: status, ResponseDate: new Date().toISOString(), ApproverComments: comment });
    }
  };
  if (action === "correct") {
    const { order, errors } = applyOrderChanges(readOrder(item), body.changes);
    if (errors.length) return refuse(400, errors.join(" "));
    await close("Returned for Information");
    await updateItem("CustomerOrders", item.id, orderColumns(order, order.OrderDate || new Date().toISOString()));
    await writeLog({ documentId, type: "Order", event: "Human Action", actor: actor.name, description: "Corrected and checked again" });
    await routeOrder(item.id, documentId, order, orderProblems(order), actor.name);
  } else {
    const outcome = {
      approve: { approval: "Approved", workflow: "Approved", stage: "ERP Posting" },
      reject: { approval: "Rejected", workflow: "Rejected", stage: "Completed" },
      requestInfo: { approval: "Returned", workflow: "Returned for Information", stage },
    }[action];
    await close(outcome.workflow);
    await updateItem("CustomerOrders", item.id, { ApprovalStatus: outcome.approval, ProcessingStatus: outcome.stage });
    await writeLog({
      documentId,
      type: "Order",
      event: "Approval Decision",
      actor: actor.name,
      from: stage,
      to: outcome.stage,
      description: `${outcome.workflow}${comment ? `: ${comment}` : ""}`,
    });
  }
  if (action === "approve") context.extraOutputs.set(erpQueue, { orderId: item.id });
  await syncRecord(documentId).catch((err) => context.warn(`record.json was not updated: ${err}`));
  const after = await findOrder(item.id);
  return {
    status: 200,
    jsonBody: {
      documentId,
      processingStatus: text(after?.fields.ProcessingStatus),
      approvalStatus: text(after?.fields.ApprovalStatus),
    },
  };
}

app.http("orderActions", {
  methods: ["POST"],
  authLevel: "function",
  route: "orders/{id}/actions",
  extraOutputs: [erpQueue],
  handler: orderActionHandler,
});
