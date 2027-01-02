# SPFx team handover: Invoice Processing

You create the SharePoint site, lists, libraries and screens, and add the **Azure setup** button. The backend does the
rest. The site name can differ per customer. **List and column internal names must be exactly as below.**

## 1. Settings list (new)

List `Invoice Processing Settings`. The installer writes one row. Give read access only to administrators and app users.

| Column (internal name) | Type | Written by the installer |
|---|---|---|
| Title | Single line | `Invoice Processing` |
| ApiBaseUrl | Single line | Function address, ending in `/api` |
| FunctionKey | Single line | API key |
| TemplateVersion | Single line | For example `v1.0.1` |

## 2. Azure setup button

```ts
const installer = "https://veeleadgit.github.io/Invoice-Processing/installer/";
const url = `${installer}?site=${encodeURIComponent(this.context.pageContext.web.absoluteUrl)}`
          + `&tenant=${this.context.pageContext.aadInfo.tenantId}`;
const popup = window.open(url, "installer", "width=760,height=860");
window.addEventListener("message", e => {
  if (e.origin !== "https://veeleadgit.github.io" || e.data?.type !== "installer-result") return;
  reloadSettings();   // read the settings list again; do not trust the message itself
  // Do not close the window: it shows the Business Central Client ID the administrator has to copy.
});
```

No `webApiPermissionRequests` are needed. Show the button to administrators; the page refuses anyone else.
Show **Connected** only when `GET {ApiBaseUrl}/setup/check` answers, not merely because the row exists.

## 3. Calling the API

Send the key in the `x-functions-key` header. `GET {ApiBaseUrl}/setup/check` lists what is still missing.

- **In this version the approve, upload and settings actions return 403** until user sign-in is added.
  Until then approve by setting `ApprovalStatus` = `Approved` while `ProcessingStatus` is `Approval`.
  The person making the change must be an approver in `UserRoles` for that amount.
- **Do not create rows for uploaded files yourselves.** A file saved that way is never read, and sending it again is
  rejected as a duplicate.
- **Do not create sales order rows.** When a customer order is approved, the backend adds the `SalesOrders` row and the
  matching `Invoices` row (`RecordType` = `Sales order`, `SalesOrderID` = `SLS-` and the SalesOrders item ID, six digits).

## 4. Lists and columns

Every list keeps its normal `Title` column as well. `UserRoles`, `Mailboxes` and `SystemConfiguration` rows are filled
per customer. `SystemConfiguration` keys the administrator sets: `DEFAULT_GL_ACCOUNT`, `DEFAULT_SALES_ACCOUNT`,
`DEFAULT_TAX_ACCOUNT`.

| List or library | Columns |
|---|---|
| Invoices | InvoiceNumber, SupplierName, SupplierTaxID, InvoiceDate, PONumber, Currency, Subtotal, TaxAmount, TotalAmount, ProcessingStatus, ExceptionType, Priority, AIConfidenceScore, SourceChannel, EmailMessageID, ApprovalStatus, ERPVoucherNumber, ERPPostingDate, ERPPostingError, DuplicateOfID, FileHash, TouchlessFlag, ReceivedDate, POLookupID, DueDate, CostCentre, GLAccount, Owner, AssignedTo, ApprovedBy, ApprovalDate, ApprovalComments, CycleTimeHours, Discount, IntakeKey, InvoiceNumberKey, RecordType, SalesOrderNumber, CustomerName, CustomerPONumber, SalesOrderDate, DeliveryDate, SalesOrderStatus, SalesOrderItems (multiple lines), SalesOrderID |
| PurchaseOrders | SupplierName, OrderDate, Notes, POAmount, POCurrency, POStatus, CostCentre, GLAccount, ApprovingManager |
| CustomerOrders | CustomerPONumber, CustomerName, CustomerID, OrderDate, DeliveryDate, OrderAmount, Currency, QuotationNumber, ProcessingStatus, ApprovalStatus, ERPSalesOrderNumber |
| SalesOrders | SalesOrderNumber, CustomerName, CustomerPONumber, OrderDate, DeliveryDate, TotalAmount, Currency, SalesOrderStatus, OrderItems, Notes, ERPDocumentNumber, ERPPostingDate |
| ProcessingLogs | DocumentID, DocumentType, EventType, ActorType, ActorName, EventDescription, EventTimestamp, PreviousStage, NewStage, ExceptionCode |
| ApprovalWorkflow | DocumentID, DocumentType, ApproverLevel, Approver, ApprovalStatus, RequestedDate, SLAHours, ResponseDate, ApproverComments, EscalatedTo |
| SystemConfiguration | ConfigValue, ValueType, EffectiveFrom (screens also use ConfigCategory, Description, DefaultValue) |
| UserRoles | UserAccount, AppRole, IsActive, ApprovalLimit |
| Mailboxes | EmailAddress |
| InvoiceDocuments (library) | InvoiceRecordID, SourceEmail, ReceivedTimestamp, FileType, FileSizeKB, AIExtractionStatus |
| OrderDocuments (library) | OrderRecordID, SourceEmail, ReceivedTimestamp, FileType, FileSizeKB, AIExtractionStatus |

**Indexed columns (required).** In list settings, create an index for each of these. Without it the app cannot search
the list, and uploads fail.

| List | Index these columns |
|---|---|
| Invoices | ProcessingStatus, IntakeKey (also **Enforce unique values**), InvoiceNumberKey, SalesOrderID |
| CustomerOrders | ProcessingStatus |
| SalesOrders | SalesOrderNumber |
| ProcessingLogs | DocumentID |
| ApprovalWorkflow | DocumentID, ApprovalStatus |

Also recommended, as on the development site: unique values for `Mailboxes.EmailAddress` and `SalesOrders.SalesOrderNumber`.

Values that must exist in the choice columns:

| Column | Values |
|---|---|
| Invoices.ProcessingStatus | Email Intake, Validation, AI Extraction, Duplicate Check, PO Matching, Approval, ERP Posting, Completed, Failed |
| Invoices.Currency | INR, USD, EUR, GBP |
| Invoices.Priority | High, Medium, Low |
| Invoices.SourceChannel | Email, Manual Upload |
| Invoices.RecordType | Supplier invoice, Sales order |
| Invoices.ApprovalStatus | Pending, Approved, Rejected, Returned, Not Required |
| CustomerOrders.ProcessingStatus | Email Intake, AI Extraction, Approval, ERP Posting, Completed, Failed |
| CustomerOrders.ApprovalStatus | Pending, Approved, Rejected, Returned |
| CustomerOrders.Currency | INR, USD, EUR |
| SalesOrders.Currency | INR, USD, EUR |
| SalesOrders.SalesOrderStatus | Open, Confirmed |
| PurchaseOrders.POCurrency | INR, USD, EUR |
| PurchaseOrders.POStatus | Open |
| ProcessingLogs.DocumentType | Invoice, Order |
| ProcessingLogs.EventType | Stage Change, AI Action, Human Action, Exception, Approval Decision, ERP Event, System Error |
| ProcessingLogs.ActorType | Human, AI, System |
| ApprovalWorkflow.DocumentType | Invoice, Order |
| ApprovalWorkflow.ApprovalStatus | Pending, Approved, Rejected, Returned for Information, Escalated, Auto-Approved |
| InvoiceDocuments.FileType | PDF, JPG, PNG |
| InvoiceDocuments.AIExtractionStatus | Pending, In Progress, Completed, Failed |

## 5. To check before release

- [ ] Column types match the development site.
- [ ] Azure setup opens, installs, and the settings row appears.
- [ ] The screens work with `ApiBaseUrl` and `FunctionKey` from that row.

Not yet verified: an install in a new tenant.
