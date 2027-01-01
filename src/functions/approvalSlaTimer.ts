import { app, InvocationContext } from "@azure/functions";
import { syncRecord } from "../services/record";
import { chooseApprover, findInvoice, requestApproval } from "../services/workflow";
import { equals, getItems, ListItem, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { loadRules, Rules } from "../shared/rules";
import { siteUsers } from "../shared/users";
import { lookupId, text } from "../shared/values";

const REMINDER = "SLA_REMINDER";

export function overdue(row: ListItem, rules: Rules, now: Date): "remind" | "escalate" | undefined {
  const hours = (now.getTime() - Date.parse(text(row.fields.RequestedDate))) / 3600_000;
  if (hours >= rules.ESCALATION_HOURS) return "escalate";
  if (hours >= (Number(row.fields.SLAHours) || rules.APPROVAL_SLA_HOURS)) return "remind";
  return undefined;
}

export async function checkApprovals(context: InvocationContext, now = new Date()): Promise<string[]> {
  const [rows, rules, users, userRoles] = await Promise.all([
    getItems("ApprovalWorkflow", equals("ApprovalStatus", "Pending")),
    loadRules(),
    siteUsers(),
    getItems("UserRoles"),
  ]);
  const done: string[] = [];
  for (const row of rows) {
    const step = overdue(row, rules, now);
    if (!step) continue;
    const documentId = text(row.fields.DocumentID);
    const invoice = await findInvoice(documentId);
    // Only invoices this application took in and that still wait for approval.
    if (!invoice || !text(invoice.fields.IntakeKey) || text(invoice.fields.ProcessingStatus) !== "Approval") continue;
    const logs = await getItems("ProcessingLogs", equals("DocumentID", documentId));
    const reminded = logs.some((log) => text(log.fields.ExceptionCode) === REMINDER);
    const current = text(row.fields.ApproverLookupId);

    let next;
    if (step === "escalate") {
      // Someone else whose role and limit cover the amount, preferring the senior roles.
      const others = users.filter((user) => user.id !== current);
      next = chooseApprover(Number(invoice.fields.TotalAmount), "", others, userRoles, { ...rules, APPROVAL_LIMIT: -1 });
    }
    if (next) {
      await updateItem("ApprovalWorkflow", row.id, {
        ApprovalStatus: "Escalated",
        ResponseDate: now.toISOString(),
        EscalatedToLookupId: lookupId(next.id),
      });
      await requestApproval(documentId, next, (Number(row.fields.ApproverLevel) || 1) + 1, rules);
      await updateItem("Invoices", invoice.id, { Priority: "High", AssignedToLookupId: lookupId(next.id), Owner: next.name });
      await writeLog({ documentId, event: "Approval Decision", description: `Late: escalated to ${next.name}`, code: "SLA_ESCALATED" });
      done.push(`${documentId} escalated`);
    } else if (!reminded) {
      // Sending the reminder by mail needs the Mail.Send permission, which the app does not have.
      await updateItem("Invoices", invoice.id, { Priority: "High" });
      await writeLog({ documentId, event: "Exception", description: "Approval is late", code: REMINDER });
      done.push(`${documentId} reminder`);
    } else continue;
    await syncRecord(documentId).catch((err) => context.warn(`record.json was not updated: ${err}`));
  }
  context.log(done.join(", ") || "No late approvals.");
  return done;
}

app.timer("approvalSlaTimer", {
  schedule: "0 0 * * * *",
  handler: async (_timer, context) => {
    await checkApprovals(context);
  },
});
