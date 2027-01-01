# Install guide (Global Administrator)

Everything is in your own Microsoft 365 tenant.

## Before you start

| Need | Why |
|---|---|
| Global Administrator account | Gives the permissions |
| Owner of a paid Azure subscription | Creates the resources |
| Model quota for Azure OpenAI in one region | Reads the documents |
| Business Central online, with a sandbox to start | ERP |
| SharePoint site with the lists from the [SPFx handover](SPFX-DEPLOY-HANDOVER.md), and you as a site owner | Data |

## Install

1. In the SharePoint app choose **Azure setup**. A page opens.
2. Sign in and accept the permission request. The screen shows the name **Contract AI Installer**.
3. Choose subscription and region, enter the Business Central environment and company, choose **Install**.
4. Keep the window open (about 10 to 30 minutes). If it closes, open **Azure setup** again in the same browser and
   choose **Continue the unfinished install**.

Before creating anything, the page checks your roles and every list, column and choice. If something is missing it
names it and creates nothing.

## What it does

- Creates the Function App, storage, Azure OpenAI, Document Intelligence and logging, and installs the code.
- Gives the app's identity: this SharePoint site (write), **Mail.Read**, and Business Central **API.ReadWrite.All**.
- Saves the address and API key in the list `Invoice Processing Settings`.

No password or client secret is created for SharePoint, mail, Azure OpenAI or Business Central.

**Mail.Read covers every mailbox in the organisation.** To limit it to the invoice mailboxes, add an Exchange Online
application access policy (or RBAC for Applications) for the app's client ID.

**The API key is in a SharePoint list.** Give read access to that list only to administrators and the app's users.

## After the install: connect Business Central

The last screen of the setup page shows a **Client ID**. Copy it before you close the window.

1. Open your Business Central environment (start with the sandbox).
2. Use search (magnifier at the top) and open **Microsoft Entra Applications**.
3. Choose **New**.
4. **Client ID**: paste the ID. **Description**: `Invoice Processing`.
5. Under **User Permission Sets**, add `D365 BUS FULL ACCESS`.
6. Set **State** to **Enabled**. Do this last. Answer **Yes** if asked to create the user.

If you did not copy the Client ID: Microsoft Entra admin centre > **Enterprise applications** > filter
**Application type = Managed Identities** > the app named `func-...` > **Application ID**.

## After the install: fill the lists

1. In `SystemConfiguration`, set `DEFAULT_GL_ACCOUNT`, `DEFAULT_SALES_ACCOUNT` and `DEFAULT_TAX_ACCOUNT` to account
   numbers from your Business Central chart of accounts.
2. Add the invoice mailboxes to `Mailboxes` and your people to `UserRoles`.
3. Open **Azure setup** again, or call the setup check. All checks should pass.

How invoices and orders reach Business Central: [BUSINESS-CENTRAL.md](BUSINESS-CENTRAL.md).

## Known limits in this version

- **The API's approve, upload and settings actions are refused** until user sign-in is added to the Function App.
  Approve by setting `ApprovalStatus` to `Approved` in SharePoint. Documents come in by email.
- A clean install in a new tenant has not been tested yet.
- Signing in to Business Central with the managed identity has not been tested yet.

## Publishing a new version (publisher)

1. Set the new tag in `infra/release.json` and `installer/installer.config.json`, rebuild `infra/azuredeploy.json`.
2. Push, then push the tag. The release workflow attaches `app.zip`.
3. Once only: turn on GitHub Pages for branch `main`, and add the page's `redirect.html` address to the installer app.
4. Before publishing: `npm test` and `python tests/installer_page_check.py`.
