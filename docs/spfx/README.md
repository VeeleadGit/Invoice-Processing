# Invoice Processing: read this first (SPFx team)

| File | Use it for |
|---|---|
| `README.md` (this file) | Your questions, what to build, and a prompt for your AI coding tool |
| `DATA-REFERENCE.md` | Every list, column, choice, index, ID and link |
| `USER-GUIDE-APPROVAL.md` | For the people who approve documents |

**Git:** https://github.com/VeeleadGit/Invoice-Processing (backend code, template, installer)

**Installer page:** https://veeleadgit.github.io/Invoice-Processing/installer/
Your button adds `?site=<your site URL, encoded>&tenant=<your tenant ID>` (section 2).

---

## 1. How do the Azure Functions connect to the invoice app?

The web part and the functions do not call each other for daily work. **They meet in the SharePoint lists.**

```
Mail -> Azure Functions -> SharePoint lists and libraries <- SPFx web part <- user
                  |
                  +-> Business Central
```

- The functions write rows and files. The web part shows them.
- The user approves in the web part, which changes `ApprovalStatus` on the row. The functions see it within a minute.
- The functions reach the site with their own Azure identity, which has access to that one site only. The installer
  grants it. There is no password or app registration for you to create.
- The web part calls the API only to show health, setup status and settings.

Backend code in Git: `src/functions` (the functions), `src/services` (reading, checks, Business Central),
`src/shared` (SharePoint access), `infra` (Azure template), `installer` (install page).

## 2. How do I configure SPFx for the Azure Functions?

1. Create the lists and libraries (`DATA-REFERENCE.md`, section 3).
2. Create the list `Invoice Processing Settings` with columns `Title`, `ApiBaseUrl`, `FunctionKey`, `TemplateVersion`.
3. Add the **Azure setup** button, shown to administrators:

```ts
const url = "https://veeleadgit.github.io/Invoice-Processing/installer/"
  + `?site=${encodeURIComponent(this.context.pageContext.web.absoluteUrl)}`
  + `&tenant=${this.context.pageContext.aadInfo.tenantId}`;
window.open(url, "installer", "width=760,height=860");
window.addEventListener("message", e => {
  if (e.origin !== "https://veeleadgit.github.io" || e.data?.type !== "installer-result") return;
  reloadSettings();   // read the list again; do not trust the message content
  // Leave the window open: it shows the Client ID for Business Central.
});
```

4. After the install, read the settings row and check the connection:

```ts
const row = (await (await this.context.spHttpClient.get(
  `${web}/_api/web/lists/getbytitle('Invoice Processing Settings')/items?$top=1`,
  SPHttpClient.configurations.v1)).json()).value[0];

const res = await this.context.httpClient.get(
  `${row.ApiBaseUrl}/setup/check`, HttpClient.configurations.v1,
  { headers: { "x-functions-key": row.FunctionKey } });
const { ready, checks } = await res.json();
```

- Show **Connected** only when this call answers. Show each failed `checks` item with its `detail`.
- The install allows calls from the customer's SharePoint address (CORS). You add nothing in the Azure portal.
- No `webApiPermissionRequests` are needed in your package.
- The key is visible to anyone who can read the settings list. Give read access to as few people as possible.
- These snippets have not been tested inside a web part.

## 3. How is the document read, and which fields are filled?

Two Azure AI services are used:

1. **Azure AI Document Intelligence** (`prebuilt-invoice`) does the OCR: the text, and whether there is handwriting.
2. **Azure OpenAI** (the model chosen at install, for example `gpt-5-mini`) looks at the page with that text and returns
   fixed fields in a fixed format. It also decides the type: supplier invoice, customer order or something else.
   It reports crossed-out values for a person to confirm.

Supplier invoice to **Invoices**:

| Read from the document | Column |
|---|---|
| Supplier name | SupplierName |
| Tax number (ABN, GSTIN) | SupplierTaxID |
| Invoice number | InvoiceNumber |
| Invoice date, due date | InvoiceDate, DueDate |
| Purchase order number | PONumber (and POLookupID when found) |
| Currency | Currency |
| Subtotal, discount, tax, total | Subtotal, Discount, TaxAmount, TotalAmount |
| Cost centre, account (if printed) | CostCentre, GLAccount (else the defaults) |
| Confidence | AIConfidenceScore |
| Item rows | `record.json` > `lines` |

Customer purchase order to **CustomerOrders**:

| Read from the document | Column |
|---|---|
| Customer name, customer ID | CustomerName, CustomerID |
| PO number | CustomerPONumber |
| Quotation number | QuotationNumber |
| Order date, delivery date | OrderDate, DeliveryDate |
| Total, currency | OrderAmount, Currency |
| Item rows | `record.json` > `lines`, later `SalesOrders.OrderItems` |

Checks before approval: required values present, date not in the future, subtotal and tax add up to the total,
confidence at least 70%, not a duplicate, purchase order matches (supplier, currency, amount within 2%).
Currencies: invoices INR, USD, EUR, GBP; orders INR, USD, EUR. AUD works only on the test install.

## 4. What does each function do?

| Function | Runs when | What it does |
|---|---|---|
| graphNotifications | A mail arrives | Receives Microsoft's notice and queues the mail |
| graphLifecycle | Microsoft warns about the mail watch | Renews it or catches up |
| mailSubscriptionKeeper | Every 15 minutes | Watches every mailbox in `Mailboxes` |
| mailIntake | A mail is queued | Takes PDF and image attachments, skips repeats |
| invoicePipeline | A file is queued | Reads it, fills the rows and files, checks, asks for approval |
| approvedPickup | Every minute | Picks up rows approved directly in SharePoint |
| postErp | A document is approved | Sends it to Business Central, writes the number back |
| approvalSlaTimer | Every hour | Reminds about late approvals and escalates (invoices). It writes a log; it sends no mail |
| invoiceUpload | Web call | Upload a file (returns 403 until sign-in is built) |
| invoiceActions, orderActions | Web call | Approve, reject, correct (403 until sign-in is built) |
| settings | Web call | Read settings (saving returns 403 for now) |
| setupCheck | Web call | Says what is missing |
| health | Web call | Says the app is running |

## 5. First-time setup, and who creates the folders

**Folders: you do not create them.** Create the two libraries `InvoiceDocuments` and `OrderDocuments` once. The backend
makes a folder for each document: `records/<year>/<INV ID>/` and `<ORD ID>/`, holding the attachment and `record.json`.
Do not rename, move or add files by hand.

First setup for a new company:

1. SPFx app creates the site, lists, libraries, columns, choices and indexes.
2. A Global Administrator, who is also Owner of the Azure subscription, clicks **Azure setup**, signs in, chooses the
   subscription and region, and clicks **Install**.
3. In Business Central, add the **Client ID** shown by the installer (page **Microsoft Entra Applications**),
   state Enabled, permission `D365 BUS FULL ACCESS`.
   Guide: https://github.com/VeeleadGit/Invoice-Processing/blob/main/docs/BUSINESS-CENTRAL.md
4. Add mailboxes to `Mailboxes`, and approvers to `UserRoles`.
5. In `SystemConfiguration`, set `DEFAULT_GL_ACCOUNT`, `DEFAULT_SALES_ACCOUNT`, `DEFAULT_TAX_ACCOUNT` and
   `DEFAULT_COST_CENTRE`. The accounts need posting groups filled in Business Central.
6. Run the setup check until it says ready.
7. Mail one supplier invoice and one customer order, approve them, and check Business Central.

## 6. Manual status changes

See `USER-GUIDE-APPROVAL.md`. In short:

| List | Change | Result |
|---|---|---|
| Invoices, CustomerOrders | `ApprovalStatus` = Approved (row at Approval) | Sent to Business Central |
| Invoices, CustomerOrders | `ApprovalStatus` = Rejected | Nothing is sent |
| Invoices, CustomerOrders | `ProcessingStatus` = ERP Posting on a Failed, approved row | Tries again |
| SalesOrders, ProcessingLogs, ApprovalWorkflow | Nothing | Filled by the backend |

## 7. Prompt for your AI coding tool

Put this folder in your SPFx project, then paste:

```text
You are building the SharePoint side of "Invoice Processing" in this SPFx web part template.
First read README.md, DATA-REFERENCE.md and USER-GUIDE-APPROVAL.md. Use list and column internal names exactly.

Build:
1. Provisioning of the lists and two document libraries in DATA-REFERENCE.md section 3, with column types, choices,
   indexes and unique columns. Multiple-lines columns: plain text, "Append Changes to Existing Text" off.
   Provisioning must be safe to run twice and must not delete existing data.
2. The "Invoice Processing Settings" list, readable by administrators and app users only.
3. An "Azure setup" button for administrators, as in README section 2, and a connection status from /setup/check.
4. Screens: supplier invoices (RecordType is not "Sales order"), customer orders, sales orders, a document view with
   the attachment, line items from record.json and the ProcessingLogs timeline, and admin screens for UserRoles,
   Mailboxes and SystemConfiguration.
5. Approve and Reject buttons that only set ApprovalStatus on the item, as the signed-in user. A Retry button for
   Failed rows that sets ProcessingStatus to "ERP Posting". Show ExceptionType and ERPPostingError.

Rules:
- Never create invoice, order or sales order rows, never upload into the two libraries, never set ProcessingStatus
  to "Completed".
- Do not use the upload, actions or save-settings APIs: they return 403.
- Never put the function key in code, logs or the browser's storage.
- Filter on indexed columns and page through large lists.
- Ask me before assuming anything these documents do not say.
```

## Not built or not tested yet

- Sign-in for the API.
- The code snippets above inside a real web part.
- A new install in a second tenant.
- Our own sales invoices as a document type: they are read as purchase invoices.
