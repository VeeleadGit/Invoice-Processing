import { output } from "@azure/functions";

const queue = (queueName: string) => output.storageQueue({ queueName, connection: "AzureWebJobsStorage" });

export const mailQueue = queue("mail-intake");
export const invoiceQueue = queue("invoice-pipeline");
export const erpQueue = queue("erp-post");

/** One new mail, waiting for mailIntake to fetch it. */
export interface MailMessage {
  subscriptionId: string;
  user: string;
  messageId: string;
}

/** A received file waiting to be read; key is its hash. */
export interface FileMessage {
  key: string;
}

/** An approved invoice or customer order waiting to go to Business Central. */
export type ErpMessage = { invoiceId: string } | { orderId: string };
