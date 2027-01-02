# Invoice Processing: user guide for approvers

You send or receive a document, check it, and approve it. The system does the rest.

## 1. Send the document

Mail a PDF or picture to one of the company's listed mailboxes.

| Document | Example | Appears in |
|---|---|---|
| A supplier's invoice to us | They ask us to pay | **Invoices** |
| A customer's purchase order to us | They ask us to supply | **CustomerOrders** |

Do not send your own sales invoices. They would be treated as purchases.

## 2. Wait 1 to 3 minutes

A new row appears. Open it and compare it with the document.

## 3. Read the status

| ProcessingStatus | Meaning | What you do |
|---|---|---|
| Email Intake, AI Extraction | Being read, or a value is missing or unsure | Wait; if it stays, check the values |
| Validation | A value is wrong or missing | Read **ExceptionType** |
| Duplicate Check | Already received before | Do not approve |
| PO Matching | Purchase order does not match | Read **ExceptionType** |
| Approval | Ready for you | Approve or reject |
| ERP Posting | Being sent to Business Central | Wait |
| Completed | In Business Central (or rejected through the app) | Nothing |
| Failed | Business Central refused it | Read **ERPPostingError** |

For customer orders, the reason for a problem is in **ProcessingLogs** (search the ORD number).

## 4. Approve

1. Open the list (**Invoices** or **CustomerOrders**) and edit the row.
2. Set **ApprovalStatus** to **Approved**.
3. Save. Do not change ProcessingStatus.

You must be an approver in **UserRoles** (AP Manager, Finance Manager, CFO or Admin) with a limit that covers the
amount. If not, the row goes back to **Pending** and the log says why.

Approve **one document at a time** and wait for Completed.

## 5. Reject

Set **ApprovalStatus** to **Rejected**. Nothing is sent to Business Central.

## 6. A row with a problem

Best: ask the sender for a corrected document with today's date or earlier, and mail it.

If you have checked it and want it sent anyway:

1. Correct any wrong values on the row.
2. Set **ProcessingStatus** to **Approval** and **ApprovalStatus** to **Approved**.

This skips the automatic checks, so you are responsible for the values. Never do this for a duplicate.

## 7. A Failed row

1. Read **ERPPostingError**. A missing posting group or account is fixed in Business Central by your accountant.
2. Set **ProcessingStatus** to **ERP Posting**. Leave ApprovalStatus as Approved.

A lock or "deadlocked" message needs no fix: just do step 2.

## 8. Check the result

| You sent | In SharePoint | In Business Central |
|---|---|---|
| Supplier invoice | Completed, **ERPVoucherNumber** | Posted Purchase Invoices (and Purchase Orders, if it had a new PO number) |
| Customer order | Completed, **ERPSalesOrderNumber**; rows in SalesOrders and Invoices | Sales Orders (saved, not posted) |

New suppliers and customers are created in Business Central automatically.
