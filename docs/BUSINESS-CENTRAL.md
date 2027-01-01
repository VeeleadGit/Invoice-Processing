# Invoice Processing: Business Central (ERP) logic

For the Global Administrator who sets the product up, and the SPFx team.
Business Central online is the only ERP supported.

## 1. Who does what

| Task | Who |
|---|---|
| Create the SharePoint site, lists, libraries and screens | SPFx team |
| Azure Functions, AI reading, checks, Business Central | This backend |
| Install and give permissions | Global Administrator of the customer |

In a live installation SharePoint, mail, Azure and Business Central are all in **one Microsoft 365 tenant**.
The site name may differ per customer. The list names and column names must be the same.

## 2. Buying: supplier invoice

1. The invoice arrives by email (mailboxes are read from the `Mailboxes` list) or through the upload API.
2. AI reads it. A row is created in `Invoices`, and a `PurchaseOrders` row if the PO number is new.
3. Checks run (missing values, duplicate, PO match), then it waits for approval.
4. After approval the backend:
   - finds the **vendor** by tax number, then by name. A new vendor is saved.
   - creates and **posts** the purchase invoice.
   - saves a **purchase order** (not received, not invoiced) if that PO was not sent before.
5. `Invoices.ProcessingStatus` becomes `Completed` and `ERPVoucherNumber` holds the Business Central number.

## 3. Selling: customer purchase order

1. The customer's PO arrives the same way. A row is created in `CustomerOrders`.
2. After approval the backend:
   - adds a row to `SalesOrders` (`SalesOrderNumber` = `SO-<customer PO number>`, status `Open`).
   - finds the **customer** by name. A new customer is saved.
   - saves a **sales order** in Business Central. It is **not posted**: no shipment and no sales invoice.
3. The `SalesOrders` row becomes `Confirmed`, and `CustomerOrders.ERPSalesOrderNumber` holds the number.

The sales invoice is raised in Business Central by the customer's accounts team after delivery.

## 4. When a record is sent

A record is sent only when it is approved. There are two ways.

| Way | How | Approver's role and limit checked? |
|---|---|---|
| Approve action | `POST /api/invoices/{id}/actions` or `/api/orders/{id}/actions` | Yes |
| Edit the list | Set `ApprovalStatus` = `Approved` while `ProcessingStatus` is `Approval` or `ERP Posting` | Yes: the person who made the change |

An invoice with `ProcessingStatus` = `ERP Posting` and `ApprovalStatus` = `Not Required` is also sent.
The list is checked every minute. If the person is not an approver in `UserRoles` for the amount, the record goes back to
`Approval` and the log says why. Limit who can edit `UserRoles`.

## 5. Rules applied in Business Central

| Topic | Rule |
|---|---|
| Lines | The document's own lines are used when they add up to its total; otherwise one line carries the total |
| Discount | Sent as a negative line |
| Tax | If Business Central adds no tax itself, a `Tax` line goes to the tax account |
| Total check | A purchase invoice is posted only if Business Central's total equals the invoice total (within 1) |
| Accounts | The line's or invoice's G/L account if usable, otherwise the default account |
| Currency | The company's own currency is left blank, as Business Central expects |
| Posting date | The day of posting |
| Tax number | A number in a format Business Central refuses is left out, and the log says so |
| Country | A vendor or customer with an Indian GSTIN is saved with country `IN` |
| Posting groups | New vendors and customers get the configured groups, otherwise those of an existing one |
| Duplicates | The same vendor + invoice number, or customer + PO number, is not created twice |
| Incomplete documents | Removed. If only posting is refused, the draft stays and is reused next time |

## 6. When something fails

The record shows `ProcessingStatus` = `Failed`. For invoices the reason is in `ERPPostingError`.
The reason is also in `ProcessingLogs`.

Temporary errors are tried up to 5 times. After fixing the cause, set `ProcessingStatus` to `ERP Posting` again.

## 7. Values to set

`SystemConfiguration` list (`Title` = key, `ConfigValue` = value):

| Key | Meaning |
|---|---|
| `DEFAULT_GL_ACCOUNT` | Purchase account |
| `DEFAULT_SALES_ACCOUNT` | Sales account |
| `DEFAULT_TAX_ACCOUNT` | Tax account. In Business Central it needs a Gen. Prod. Posting Group |

Function App settings:

| Setting | Meaning |
|---|---|
| `BC_ENVIRONMENT` | For example `Production` or `Sandbox` |
| `BC_COMPANY_NAME` | Company name exactly as in Business Central |
| `BC_VENDOR_POSTING_GROUPS` | Optional: `vendor posting group,business group,VAT group` |
| `BC_CUSTOMER_POSTING_GROUPS` | Optional: `customer posting group,business group,VAT group` |

## 8. Connecting Business Central (Global Administrator)

The backend signs in with the Function App's **managed identity**. No password or client secret is stored.

1. The **Azure setup** page gives the identity the permission **API.ReadWrite.All** of *Dynamics 365 Business Central*
   and shows its Client ID. Nothing to do here.
2. In Business Central, search for **Microsoft Entra Applications** and choose **New**.
3. Enter the identity's **Application (client) ID** and a description.
4. Under user permission sets add **D365 BUS FULL ACCESS**.
5. Set **State** to **Enabled**. Do this last: the card is locked while enabled.
6. Set the values in section 7, then run `GET /api/setup/check`. The `Business Central` check must pass.

Start with a **Sandbox** environment. Posted documents cannot simply be deleted.

## 9. Status and limits

- Tested on a Business Central sandbox (demo company): posted purchase invoices, purchase orders, sales orders,
  new vendors and customers.
- That test used an app registration because the test uses two tenants. **Signing in with the managed identity
  is not yet tested.**
- Not tested: a real Indian GST company setup, and a real GSTIN.
- Not included: credit memos, goods receipt, shipment, sales invoice, payments.
- The one-click installer is **not yet published**. Section 8 describes how it will be connected.
