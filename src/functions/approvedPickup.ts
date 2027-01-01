import { app, InvocationContext } from "@azure/functions";
import { syncRecord } from "../services/record";
import { pendingApprovals } from "../services/workflow";
import { equals, getItems, ListItem, updateItem } from "../shared/lists";
import { writeLog } from "../shared/log";
import { ErpMessage, erpQueue } from "../shared/queues";
import { APPROVERS, mayAct, rolesOf, SiteUser, siteUsers } from "../shared/users";
import { text } from "../shared/values";

const LISTS = [
  { list: "Invoices", number: "ERPVoucherNumber", ours: (row: ListItem) => !!text(row.fields.IntakeKey) },
  { list: "CustomerOrders", number: "ERPSalesOrderNumber", ours: (row: ListItem) => /^ORD-\d+$/.test(text(row.fields.Title)) },
] as const;

/**
 * True when a person, or an app acting as that person, left the row approved (or ready to post with no approval
 * needed) directly in SharePoint and it still has to go to Business Central.
 * The application's own changes carry no email address, so its approvals (already queued) are left alone.
 */
export function approvedByHand(row: ListItem, numberColumn: string, from = ""): boolean {
  const { fields } = row;
  return (
    ((text(fields.ApprovalStatus) === "Approved" && ["Approval", "ERP Posting"].includes(text(fields.ProcessingStatus))) ||
      (text(fields.ApprovalStatus) === "Not Required" && text(fields.ProcessingStatus) === "ERP Posting")) &&
    !text(fields[numberColumn]) &&
    !!row.lastModifiedBy?.user?.email &&
    (!from || Date.parse(text(fields.Modified)) >= Date.parse(from))
  );
}

/** Whether whoever changed the row is an approver for its amount, by the same rule as the approve action. */
export function editorMayApprove(row: ListItem, users: SiteUser[], userRoles: ListItem[]): boolean {
  const email = text(row.lastModifiedBy?.user?.email).toLowerCase();
  const user = users.find((candidate) => candidate.email === email);
  const amount = Number(row.fields.TotalAmount ?? row.fields.OrderAmount);
  return !!user && Number.isFinite(amount) && mayAct({ ...user, roles: rolesOf(user.id, userRoles) }, APPROVERS, amount);
}

export async function pickUpApproved(context: InvocationContext): Promise<ErpMessage[]> {
  const messages: ErpMessage[] = [];
  for (const { list, number, ours } of LISTS) {
    const rows = [
      ...(await getItems(list, equals("ProcessingStatus", "Approval"))),
      ...(await getItems(list, equals("ProcessingStatus", "ERP Posting"))),
    ];
    // APPROVED_BY_HAND_FROM (optional date) leaves older rows alone, for a site that already has test data.
    for (const row of rows.filter((row) => ours(row) && approvedByHand(row, number, process.env.APPROVED_BY_HAND_FROM))) {
      const documentId = text(row.fields.Title);
      const order = list === "CustomerOrders";
      const editor = row.lastModifiedBy?.user?.displayName ?? row.lastModifiedBy?.user?.email;
      const [users, userRoles] = await Promise.all([siteUsers(), getItems("UserRoles")]);
      if (!editorMayApprove(row, users, userRoles)) {
        // Back to waiting, so that an approver can approve it.
        await updateItem(list, row.id, { ProcessingStatus: "Approval", ApprovalStatus: "Pending" });
        await writeLog({
          documentId,
          ...(order ? { type: "Order" as const } : {}),
          event: "Exception",
          actor: editor,
          to: "Approval",
          description: `Not sent to Business Central: ${editor} is not an approver for this amount`,
        });
        await syncRecord(documentId).catch((err) => context.warn(`record.json was not updated: ${err}`));
        continue;
      }
      // This write makes the application the last editor, so the next run does not queue the row again.
      const approval = text(row.fields.ApprovalStatus);
      await updateItem(list, row.id, { ProcessingStatus: "ERP Posting", ApprovalStatus: approval });
      for (const pending of await pendingApprovals(documentId)) {
        await updateItem("ApprovalWorkflow", pending.id, { ApprovalStatus: "Approved", ResponseDate: new Date().toISOString() });
      }
      await writeLog({
        documentId,
        ...(order ? { type: "Order" as const } : {}),
        event: "Approval Decision",
        actor: editor,
        to: "ERP Posting",
        description: approval === "Approved" ? "Approved directly in SharePoint" : "Ready to post: set directly in SharePoint",
      });
      await syncRecord(documentId).catch((err) => context.warn(`record.json was not updated: ${err}`));
      messages.push(order ? { orderId: row.id } : { invoiceId: row.id });
    }
  }
  return messages;
}

app.timer("approvedPickup", {
  schedule: "0 * * * * *",
  extraOutputs: [erpQueue],
  handler: async (_timer, context) => {
    const messages = await pickUpApproved(context);
    if (messages.length) context.extraOutputs.set(erpQueue, messages);
  },
});
