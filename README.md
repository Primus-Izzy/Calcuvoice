# Calcuvoice

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

This Google Sheets add-on is designed for freelancers, consultants, and small businesses who need a simple way to track their time and generate invoices. The add-on connects to the user's Google Calendar, pulls in events based on specified keywords, calculates billable hours, and generates professional-looking invoices. The entire process is managed from within a Google Sheet, providing a seamless and efficient workflow.

## 1a. Current implementation status

Sections 2 onward describe the intended product. This is what the code in this folder actually does today.

**Working**

*   Calendar import by keyword, the `Timesheet` sheet, project analytics, and a guarded `Set Up Sheets` command that builds `Timesheet`, `Rates` and `Invoices`.
*   **Currency.** The document currency (`Currency.gs`, 42 codes) drives the number format on every money column of every sheet, every figure in the invoice Doc, and every amount in the sidebar. There is no hardcoded `$` anywhere.
*   **Configurable tax.** `Tax.gs` supplies the presets; the default is **no tax**. The chosen rate can be applied per invoice or per line item, and the invoice states which.
*   **Billing rates per project or per client.** The `Rates` sheet holds `Scope | Name | Hourly Rate | Currency | Effective From | Notes`. The rate is resolved *when the invoice is built*, most specific first: row `Rate Override` → Project rule → Client rule → `Default Hourly Rate` in Settings. Dated rules mean a rate change is not retroactive. The rule that priced each line is written to the row's `Rate Source` column and summarised on the invoice.
    **An entry with no resolvable rate is never billed at a stand-in figure** — `buildInvoicePreview` and `generateInvoice` refuse outright and list the offending rows.
*   **Time rounding.** Durations round to the nearest 6, 15 or 30 minutes (or not at all), with a separate minimum billable increment. Both are stored per document. The timesheet carries `Raw Duration (hrs)` and `Billed Duration (hrs)` side by side, and the sidebar and invoice show the pair (`1.20 → 1.25`) wherever rounding changed the figure.
*   **Invoice PDFs are created and stored server-side.** `generateInvoice` builds the invoice Google Doc, closes it, exports it as a PDF into the same Drive folder, and records the PDF's file id in the `PDF File ID` column of the `Invoices` sheet. It returns the file id and URL — never a Blob, which cannot cross `google.script.run`.
*   **Emailing looks the PDF up by id.** `emailInvoice(invoiceNumber, recipientEmail, subject, message)` finds the invoice row, fetches the stored PDF from Drive (falling back to re-exporting the source Doc if the PDF is missing), sends it with `GmailApp`, and only then marks the invoice `Sent`. If the send succeeds but the `Status` write fails, the reply says so rather than claiming both worked.
*   **The "Generate Invoice" menu item works.** It opens the sidebar and explains the preview-then-generate flow instead of calling `generateInvoice()` with no config and throwing on `config.startDate`.

**Upgrading an existing sheet**

`getOrCreateTimesheetSheet()` appends any missing columns to the right of the existing ones and never clears or moves anything. Two old column names are still read: `Duration (hrs)` feeds `Raw Duration (hrs)`, and `Rate ($/hr)` feeds `Rate Override`. A value left in the old rate column therefore still prices its row — and the invoice records it as `Rate Override on timesheet row N`, so it is visible rather than silent. Clear that column if you want the `Rates` sheet to take over.

**Not implemented**

*   Custom/branded invoice templates — the `CV_INVOICE_TEMPLATE` setting is stored but the Doc layout is fixed in `createInvoiceDocument`.
*   Payment tracking beyond the `Status` and `Payment Date` columns.
*   Cross-currency billing. A rate quoted in a currency other than the document currency is reported and refused; it is not converted. Live `GOOGLEFINANCE` rates lag the market by 10–20 minutes, which is not good enough to price an invoice line silently.

**Scopes** (`appsscript.json`): `spreadsheets.currentonly`, `script.container.ui`, `calendar.readonly`, `documents` (build the invoice Doc), `drive.file` (export and store the PDF, app-created files only), `gmail.send`, `userinfo.email`.

## 2. Core Features

*   **Calendar Import:**
    *   Import Google Calendar events into a Google Sheet.
    *   Filter events by keywords (e.g., "Project A", "Client B").
    *   Automatically calculate the duration of each event.
*   **Timesheet Management:**
    *   Organize imported events into a clear and easy-to-read timesheet.
    *   Allow users to set hourly rates for different projects or clients.
    *   Round durations to a chosen increment with a minimum billable amount.
    *   Calculate billable totals for each event and for the entire timesheet.
*   **Invoice Generation:**
    *   Generate professional invoices from the timesheet data using a Google Docs template.
    *   Allow users to customize the invoice template with their own branding.
    *   Generate a PDF of the invoice.
*   **Email Invoices:**
    *   Send the PDF invoice directly to the client from within Google Sheets.

## 3. Technical Stack

*   **Backend:** Google Apps Script, using the `Calendar` Advanced Service and the `Gmail` API.
*   **Frontend:** A sidebar built with HTML Service for configuring settings, importing events, and generating invoices.
*   **Templates:** Google Docs will be used for the invoice templates.
*   **Data Storage:** All data will be stored in the user's Google Sheet.

## 4. Implementation Roadmap

### Phase 1: Single-User (MVP)
*   Implement the core functionality for a single user.
*   Build the sidebar UI for importing calendar events and configuring settings.
*   Create a default invoice template in Google Docs.
*   Implement the logic for generating and emailing invoices.

### Phase 2: Multi-Calendar/Team
*   Add support for importing events from multiple calendars.
*   Allow for multiple team members to track their time on the same sheet.
*   Add a feature to generate a consolidated invoice for the entire team.

### Phase 3: Approvals
*   Add an approval workflow for timesheets. For example, a team member could submit their timesheet for approval by a manager.
*   Send email notifications for approval requests.

### Phase 4: Templates/Library
*   Create a library of pre-built invoice templates.
*   Allow users to save and share their own custom templates.

## 5. Market and Competition

*   **Target Audience:** Freelancers, consultants, and small businesses.
*   **Key Competitors:** There are many time tracking and invoicing tools available, but many are standalone applications that don't integrate directly with Google Sheets. Some popular tools include Harvest, Toggl, and FreshBooks.
*   **Competitive Advantage:**
    *   **Deep Integration with Google Workspace:** The entire workflow is contained within Google Sheets, Calendar, and Gmail.
    *   **Cost-Effective:** A free or low-cost alternative to paid invoicing software.
    *   **Simplicity:** Easy to set up and use, with no need to learn a new application.

## 6. Go-To-Market Strategy

*   **Positioning:** "The easiest way to turn your Google Calendar into billable hours."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials and guides for freelancers and small businesses on how to streamline their billing process.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Calendar API usage:** The number of calendar events that can be retrieved in a single day is limited.
    *   **Email quota:** The number of emails that can be sent per day is limited.
    *   **Script runtime:** The invoice generation process could be slow if there are many line items.