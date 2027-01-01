import { randomUUID } from "crypto";
import { createItem } from "./lists";

export interface LogEntry {
  documentId: string;
  type?: "Order"; // left out for invoices
  event: "Stage Change" | "AI Action" | "Human Action" | "Exception" | "Approval Decision" | "ERP Event" | "System Error";
  description: string;
  actor?: string; // a person's name; leave out for the system or the AI
  from?: string;
  to?: string;
  code?: string;
}

/** Adds one row to the audit trail. Rows are never changed. */
export async function writeLog(entry: LogEntry): Promise<void> {
  const now = new Date().toISOString();
  const ai = entry.event === "AI Action";
  await createItem("ProcessingLogs", {
    Title: `LOG-${now.slice(0, 10).replace(/-/g, "")}-${randomUUID().slice(0, 8)}`,
    DocumentID: entry.documentId,
    DocumentType: entry.type ?? "Invoice",
    EventType: entry.event,
    PreviousStage: entry.from ?? "",
    NewStage: entry.to ?? "",
    ActorType: entry.actor ? "Human" : ai ? "AI" : "System",
    ActorName: entry.actor ?? (ai ? "Azure AI" : "Invoice Processing"),
    EventDescription: entry.description,
    ExceptionCode: entry.code ?? "",
    EventTimestamp: now,
  });
}
