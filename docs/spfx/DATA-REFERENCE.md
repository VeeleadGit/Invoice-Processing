# Invoice Processing: data handover for the SPFx team

What the SharePoint site must contain, who writes each column, how the screens read data and send actions, and the IDs
you need. Backend version described: **v1.0.1** (published). Differences in the test install are marked.

Install button and settings row: see `README.md` in this folder, and `docs/SPFX-DEPLOY-HANDOVER.md` in
https://github.com/VeeleadGit/Invoice-Processing.

## Links

| What | Link |
|---|---|
| Installer page (your button adds `?site=` and `&tenant=`) | https://veeleadgit.github.io/Invoice-Processing/installer/ |
| Git repository | https://github.com/VeeleadGit/Invoice-Processing |
| Release v1.0.1 | https://github.com/VeeleadGit/Invoice-Processing/releases/tag/v1.0.1 |
| Azure template file | https://raw.githubusercontent.com/VeeleadGit/Invoice-Processing/v1.0.1/infra/azuredeploy.json |
| Setup button guide | https://github.com/VeeleadGit/Invoice-Processing/blob/main/docs/SPFX-DEPLOY-HANDOVER.md |
| Business Central guide | https://github.com/VeeleadGit/Invoice-Processing/blob/main/docs/BUSINESS-CENTRAL.md |
| Publishing and customer setup | https://github.com/VeeleadGit/Invoice-Processing/blob/main/docs/TEMPLATE.md |

## The whole concept

A company emails its documents. The app reads them, saves them in SharePoint, waits for a person to approve, and then
enters them in Business Central. We sell it as a template: each customer installs it in their own Microsoft tenant.

**What the customer needs:** Microsoft 365 (SharePoint and mailboxes), a paid Azure subscription, Business Central,
and a Global Administrator who is also Owner of the subscription.

**Install, once per customer**

| Step | Who | What happens |
|---|---|---|
| 1 | SPFx app | Creates the site, lists, libraries and screens |
| 2 | Global Administrator | Clicks **Azure setup**, signs in, chooses subscription and region, clicks **Install** |
| 3 | Installer (automatic) | Creates the Azure resources, installs the code, gives access to this one site and to mail, saves `ApiBaseUrl` and `FunctionKey` in the settings list, runs the setup check |
| 4 | Administrator, by hand | Adds the shown Client ID in Business Central with permission `D365 BUS FULL ACCESS` |
| 5 | Administrator, by hand | Fills Mailboxes, UserRoles and the three Business Central accounts in SystemConfiguration |

Mail access (`Mail.Read`) covers all mailboxes in the tenant; the app reads only those listed in Mailboxes.

**Daily use**

| Step | Who |
|---|---|
| Send the document to a listed mailbox | Supplier or customer |
| Read it and fill the lists | Automatic |
| Check problems, set Approved | Approver |
| Send to Business Central and write back the number | Automatic |

## 1. Who does what

| SPFx team | Backend (Azure Functions) |
|---|---|
| Creates the site, lists, libraries, columns, choices, indexes | Reads mail, reads the PDF, fills the rows and files |
| Builds the screens and the Azure setup button | Sets `ProcessingStatus` |
| Lets an approver set `ApprovalStatus` | Sends to Business Central, writes the ERP numbers |
| Lets an admin manage users, mailboxes, settings | Creates purchase orders, sales orders, logs, approval rows |

**Screens must not:** create invoice or order rows, upload files into the libraries, create sales order rows, or set
`ProcessingStatus` to `Completed`. A file put into a library by hand is never read, and mailing the same file later is
rejected as a duplicate.

## 2. How data flows

Purchase (a supplier bills us):

```
Mail with supplier invoice -> Invoices row + InvoiceDocuments file
  -> Approval -> approver sets ApprovalStatus = Approved
  -> ERP Posting -> Business Central purchase invoice (+ purchase order) -> Completed
```

Sales (a customer orders from us):

```
Mail with the customer's purchase order -> CustomerOrders row + OrderDocuments file
  -> Approval -> approver sets ApprovalStatus = Approved
  -> SalesOrders row + Invoices row (RecordType "Sales order")
  -> Business Central sales order (saved, not posted) -> Completed
```

Our own sales invoices are **not** supported. They are read as purchase invoices.

Document numbers:

| Thing | Format |
|---|---|
| Invoice | `INV-<year>-<Invoices item ID, 6 digits>` |
| Customer order | `ORD-50<CustomerOrders item ID>` |
| Sales order row in Invoices | `SLS-<SalesOrders item ID, 6 digits>` |
| Sales order number | `SO-<customer PO number>` |
| Approval row title | `APPR-<document ID>-<level>` |

## 3. Lists and columns

Use these **internal names** exactly. Every list also has `Title`. "Req" means required in SharePoint.

> **Multiple-lines columns must be plain text with "Append Changes to Existing Text" = No.**
> With it on, SharePoint keeps the text in version history and the current value reads as empty. The development
> site has it on (for example `OrderItems`, `SalesOrderItems`). Do not copy that setting.

### 3.1 Invoices

| Column | Type | Notes |
|---|---|---|
| Title | Text, Req | Document ID |
| InvoiceNumber, SupplierName | Text, Req | |
| SupplierTaxID, PONumber | Text | |
| InvoiceDate | Date, Req | |
| DueDate | Date | |
| POLookupID | Lookup to PurchaseOrders `Title` | |
| Currency | Choice, Req: INR, USD, EUR, GBP | Test install also has AUD |
| Subtotal, TotalAmount | Currency, Req | |
| TaxAmount, Discount | Currency | |
| ProcessingStatus | Choice, Req, indexed: Email Intake, Validation, AI Extraction, Duplicate Check, PO Matching, Approval, ERP Posting, Completed, Failed | |
| ApprovalStatus | Choice: Pending, Approved, Rejected, Returned, Not Required | Approver changes this |
| Priority | Choice, Req: High, Medium, Low | |
| SourceChannel | Choice, Req: Email, Manual Upload | |
| ExceptionType, ERPPostingError, ApprovalComments | Multiple lines | Show these to the user |
| AIConfidenceScore, CycleTimeHours | Number | |
| TouchlessFlag | Yes/No, Req | |
| ReceivedDate | Date, Req, indexed | |
| EmailMessageID, FileHash, DuplicateOfID | Text | |
| IntakeKey | Text, indexed, **unique** | |
| InvoiceNumberKey | Text, indexed | |
| AssignedTo | Person, indexed | |
| Owner | Text | |
| ApprovedBy, ApprovalDate | Person, Date | Filled only by the approve API, not by a direct SharePoint edit |
| CostCentre, GLAccount | Text | GLAccount is the Business Central account used |
| ERPVoucherNumber | Text | Business Central number |
| ERPPostingDate | Date | |
| PaymentTerms | Text | Not filled by the backend |
| RecordType | Choice: Supplier invoice, Sales order | **Empty on purchase rows**; "Sales order" on sales rows |
| SalesOrderNumber, CustomerName, CustomerPONumber, SalesOrderStatus | Text | Sales rows only |
| SalesOrderDate, DeliveryDate | Date | Sales rows only |
| SalesOrderItems | Multiple lines | One item per line: `description \| quantity \| unit price` |
| SalesOrderID | Text, indexed | Sales rows only |

Purchase screen filter: `RecordType` is not "Sales order". Sales screen filter: `RecordType` eq "Sales order".

### 3.2 CustomerOrders

| Column | Type |
|---|---|
| CustomerPONumber, CustomerName | Text, Req |
| CustomerID, QuotationNumber | Text |
| OrderDate | Date, Req |
| DeliveryDate | Date |
| OrderAmount | Currency, Req |
| Currency | Choice, Req: INR, USD, EUR (test install also AUD) |
| ProcessingStatus | Choice, Req, indexed: Email Intake, AI Extraction, Approval, ERP Posting, Completed, Failed |
| ApprovalStatus | Choice: Pending, Approved, Rejected, Returned |
| ERPSalesOrderNumber | Text |

### 3.3 SalesOrders (filled by the backend)

| Column | Type |
|---|---|
| SalesOrderNumber | Text, Req, indexed, unique |
| CustomerName | Text, Req |
| CustomerPONumber, ERPDocumentNumber | Text |
| OrderDate | Date, Req |
| DeliveryDate, ERPPostingDate | Date |
| TotalAmount | Currency, Req |
| Currency | Choice, Req: INR, USD, EUR (test install also AUD) |
| SalesOrderStatus | Choice, Req: Open, Confirmed (Delivered and Cancelled may also be offered) |
| OrderItems, Notes | Multiple lines |

### 3.4 PurchaseOrders

| Column | Type |
|---|---|
| SupplierName | Text, Req |
| OrderDate | Date, Req |
| POAmount | Currency, Req |
| POCurrency | Choice, Req: INR, USD, EUR (test install also AUD) |
| POStatus | Choice, Req: Open (others may be offered) |
| CostCentre, GLAccount | Text, Req |
| ApprovingManager | Person |
| Notes | Multiple lines; receives the Business Central order number |

`Title` is the PO number.

### 3.5 UserRoles (filled per customer)

| Column | Type |
|---|---|
| UserAccount | Person, Req |
| AppRole | Choice, Req: AP Processor, AP Manager, Finance Manager, CFO, Viewer, Admin |
| IsActive | Yes/No, Req |
| ApprovalLimit | Currency. Empty means no limit |

Can approve: AP Manager, Finance Manager, CFO, Admin, up to their limit. If anyone else sets Approved, the backend puts
the row back to `Approval` / `Pending` and writes a log line.

### 3.6 Mailboxes (filled per customer)

`EmailAddress` (Text, Req, indexed, unique), `Notes` (multiple lines). Only these mailboxes are read. A change is
picked up within 15 minutes.

### 3.7 SystemConfiguration

`ConfigValue` (Text, Req), `ValueType` (Choice: Number, Text, URL, Boolean, Percentage), `ConfigCategory` (Choice:
AI Settings, Approval Settings, ERP Settings, Email Settings, Notifications), `Description`, `DefaultValue`,
`EffectiveFrom`. `Title` is the key.

| Key | Default | Meaning |
|---|---|---|
| AI_CONFIDENCE_THRESHOLD | 70 | Below this a person must check |
| PRICE_TOLERANCE_PCT | 2 | Difference allowed against the purchase order |
| APPROVAL_LIMIT | 500000 | Above this a Finance Manager or CFO approves |
| AUTO_APPROVE_LIMIT | 0 | Clean invoices up to this skip approval. 0 = never |
| APPROVAL_SLA_HOURS / ESCALATION_HOURS | 24 / 72 | |
| MAX_ATTACHMENT_MB | 20 | |
| DEFAULT_COST_CENTRE | empty | |
| DEFAULT_GL_ACCOUNT | set per customer | Purchase account |
| DEFAULT_SALES_ACCOUNT | set per customer | Sales account |
| DEFAULT_TAX_ACCOUNT | set per customer | Tax account |

The three accounts must exist in Business Central, allow direct posting and have their posting groups filled in.

### 3.8 ProcessingLogs (backend writes, screens show as timeline)

`DocumentID` (Text, Req, indexed), `DocumentType` (Invoice, Order), `EventType` (Stage Change, AI Action, Human Action,
Exception, Approval Decision, ERP Event, System Error), `ActorType` (Human, AI, System), `ActorName`,
`EventDescription` (multiple lines), `EventTimestamp` (Date, Req, indexed), `PreviousStage`, `NewStage`,
`ExceptionCode`.

### 3.9 ApprovalWorkflow

`DocumentID` (Text, Req, indexed), `DocumentType` (Invoice, Order), `ApproverLevel` (Number), `Approver` (Person,
indexed), `ApprovalStatus` (indexed: Pending, Approved, Rejected, Returned for Information, Escalated, Auto-Approved),
`RequestedDate`, `ResponseDate`, `SLAHours`, `ApproverComments`, `EscalatedTo`.

### 3.10 Libraries

| Library | Folder | Columns |
|---|---|---|
| InvoiceDocuments | `records/<year>/<INV ID>/` | InvoiceRecordID, SourceEmail, ReceivedTimestamp, FileType (PDF, JPG, PNG), FileSizeKB, AIExtractionStatus (Pending, In Progress, Completed, Failed) |
| OrderDocuments | `<ORD ID>/` | OrderRecordID, then the same five |

Each folder holds the attachment and `record.json`. Line items are in `record.json` under `lines`
(`lineNo, description, quantity, unitPrice, amount, confidence`). Read it; do not write it.

### 3.11 Invoice Processing Settings (written by the installer)

`Title` = `Invoice Processing`, `ApiBaseUrl`, `FunctionKey`, `TemplateVersion`.
Anyone who can read this list can read the API key, so give read access only to administrators and app users.

## 4. Reading data from SPFx

Use the site's own SharePoint REST API as the signed-in user. Filter on indexed columns.

```ts
const web = this.context.pageContext.web.absoluteUrl;
const res = await this.context.spHttpClient.get(
  `${web}/_api/web/lists/getbytitle('Invoices')/items?$filter=ProcessingStatus eq 'Approval'&$top=100`,
  SPHttpClient.configurations.v1);
const rows = (await res.json()).value;
```

## 5. Sending actions

### 5.1 Approve, today's method: edit the item as the signed-in user

```ts
await this.context.spHttpClient.post(
  `${web}/_api/web/lists/getbytitle('Invoices')/items(${itemId})`,   // or 'CustomerOrders'
  SPHttpClient.configurations.v1,
  { headers: { 'Accept': 'application/json;odata=nometadata',
               'Content-type': 'application/json;odata=nometadata',
               'odata-version': '', 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
    body: JSON.stringify({ ApprovalStatus: 'Approved' }) });
```

This snippet has not been tested from an SPFx web part; editing the column by hand in the list has been.

| Action | What to set | Condition |
|---|---|---|
| Approve | `ApprovalStatus` = Approved | Row is at `Approval`, user is an approver |
| Reject | `ApprovalStatus` = Rejected | Nothing is sent |
| Retry a Failed row | `ProcessingStatus` = ERP Posting | Cause fixed, ApprovalStatus still Approved |

- The edit must be made as the user. App-only writes are ignored.
- The backend checks every minute.
- Approve one document at a time for now: two at once can fail with a Business Central lock, and there is no automatic
  retry yet.

### 5.2 API (base = `ApiBaseUrl`, header `x-functions-key: <FunctionKey>`)

| Method and path | Body | Available now |
|---|---|---|
| GET `/health` (no key) | | Yes |
| GET `/setup/check` | Returns `{ ready, checks: [{ name, ok, detail }] }` | Yes |
| GET `/settings` | Returns `{ mailboxes, settings }` | Yes |
| POST `/settings` | `{ settings: {KEY: value}, addMailboxes: [], removeMailboxes: [] }` | No, 403 (Admin) |
| POST `/invoices/upload` | `{ contentBase64, fileName }` returns 202 | No, 403 |
| POST `/invoices/{id}/actions` | `{ action, comment, changes }` | No, 403 |
| POST `/orders/{id}/actions` | `{ action, comment, changes }` | No, 403 |

`action`: approve, reject, requestInfo, correct. A comment is needed for reject and requestInfo.
Invoice `changes`: InvoiceNumber, SupplierName, SupplierTaxID, PONumber, CostCentre, GLAccount, Subtotal, Discount,
TaxAmount, TotalAmount, Currency, InvoiceDate (yyyy-mm-dd).
Order `changes`: CustomerName, CustomerID, CustomerPONumber, QuotationNumber, OrderDate, DeliveryDate, OrderAmount,
Currency.

The actions marked "No" return 403 until user sign-in is added to the API. Do not build on them yet.

## 6. IDs and addresses

| Item | Value |
|---|---|
| Installer page | `https://veeleadgit.github.io/Invoice-Processing/installer/?site=<encoded site URL>&tenant=<tenant ID>` |
| Installer message origin | `https://veeleadgit.github.io` (message type `installer-result`) |
| Installer app (client) ID | `6a7a0baf-5f18-48dc-bb43-dce9b83d36fa` |
| Business Central API app ID | `996def3d-b36c-4153-8607-a6fd3c01b89f` (role `API.ReadWrite.All`) |
| Repository | https://github.com/VeeleadGit/Invoice-Processing |
| Version | v1.0.1 |

IDs of your own site, lists and install differ on every site. **Use list names in code.**

## 7. Checklist for your template

- [ ] All lists and both libraries created with the names above.
- [ ] Choice values added; indexes and unique columns set.
- [ ] Multiple-lines columns: plain text, Append = No.
- [ ] Azure setup button added; the settings row appears after install.
- [ ] `/setup/check` returns `ready: true`.
- [ ] Rows added to UserRoles, Mailboxes and SystemConfiguration.
- [ ] One purchase PDF and one customer order PDF tested end to end.

## 8. Known limits

- Sign-in for the API is not built.
- AUD works only on the test install; it is not in v1.0.1.
- Our own sales invoices are not supported.
- "Invoice date is in the future" is checked against the UTC date.
- A new installation in a second tenant has not been tested.
