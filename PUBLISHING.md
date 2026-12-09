# Publishing Calcuvoice on the Google Workspace Marketplace

This guide takes Calcuvoice from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for Calcuvoice and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/Calcuvoice/ |
| Privacy policy | https://primus-izzy.github.io/Calcuvoice/privacy.html |
| Terms of service | https://primus-izzy.github.io/Calcuvoice/terms.html |
| Support | https://github.com/Primus-Izzy/Calcuvoice/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "Calcuvoice" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > Calcuvoice**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `calcuvoice`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `Calcuvoice` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads and writes the Timesheet, Rates and Invoices sheets of the spreadsheet where the add-on is used. No other spreadsheet is accessed. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the Calcuvoice menu, sidebar, Settings dialog and messages inside Google Sheets. |
| `https://www.googleapis.com/auth/calendar` | See, edit, share, and permanently delete all the calendars you can access | Reads the events of the calendar the user chooses, for the dates the user chooses, when the user clicks Import, and lists the user's calendars for the calendar picker. Calcuvoice never creates, changes or deletes calendar events. |
| `https://www.googleapis.com/auth/documents` | See, edit, create, and delete your Google Docs documents | Creates each invoice as a Google Doc in the user's Drive. |
| `https://www.googleapis.com/auth/drive.file` | See, edit, create, and delete only the specific Google Drive files the add-on uses | Saves the invoice PDF next to the invoice document, reads it back to attach it to an email, and moves an unfinished invoice document to the bin if creating it fails. Only files Calcuvoice created itself are touched. |
| `https://www.googleapis.com/auth/script.send_mail` | Send email as you | Sends an invoice email with the PDF attached, from the user's account, to the address the user enters, only when the user clicks Send. It cannot read mail. |
| `https://www.googleapis.com/auth/userinfo.email` | See your primary Google Account email address | Suggests the user's own email address as the business email shown on invoices until the user sets one in Settings. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing Calcuvoice, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "Calcuvoice 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/Calcuvoice/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | Calcuvoice |
| Short description (200 characters max) | Import calendar events as time entries, round and price them by client or project, generate invoices as Google Docs and email them as PDFs, from your own sheet. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Accounting & finance |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/Calcuvoice/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/Calcuvoice/privacy.html |
| Support URL | https://github.com/Primus-Izzy/Calcuvoice/issues |

Detailed description to paste:

```text
Calcuvoice turns your Google Calendar into a timesheet and invoices inside Google Sheets. Choose a date range, a calendar, a client and optional keywords: matching timed events become rows in a Timesheet sheet with date, start and end time and duration, in your spreadsheet's time zone. All-day events, events you declined and events already imported are skipped, so importing the same week twice never doubles your hours, and work that runs past midnight is counted correctly.

Review your time in the sidebar: add entries by hand, edit them, mark meetings non-billable, filter by date, project or client, and see raw hours, billed hours, the billable value and what is not invoiced yet. Bill the exact duration or round to 6, 15 or 30 minutes with a minimum increment. Set hourly rates per client or project (optionally dated) on a Rates sheet, with a default rate and a rate override on any row. Nothing is billed at a guessed rate: an entry no rule prices is named and left off the invoice.

Pick your currency from more than 40 and set the tax that applies to you: none by default, presets such as Nigerian VAT at 7.5%, or your own label and rate, on the whole invoice or on each line. Amounts are calculated from the exact minutes and rounded to the cent.

When you are ready to bill, preview the uninvoiced billable time for a client, a date range or a project, with subtotal, tax, total and the rates used. Generate the invoice as a Google Doc with a PDF in your Drive. Each invoice gets the next number, is recorded in an Invoices sheet, and its entries are marked as invoiced so they cannot be billed twice.

Email the invoice as a PDF from your own Google account with a message you can edit. Track invoices as sent or paid and see which ones are overdue. A Projects view shows hours and amounts per project.

Your data stays in your Google account: the timesheet, rates and invoice log live in your spreadsheet, invoices are Google Docs and PDFs in your Drive, and Calcuvoice calls no outside services.

Features:
- Import timed Google Calendar events by date range, calendar, client and keywords
- Skips all-day, declined and already imported events; handles work past midnight
- Timesheet sheet with add, edit, delete and billable / non-billable entries
- Time rounding to 6, 15 or 30 minutes with a minimum billable increment
- Hourly rates per client or project (optionally dated), a default rate and row overrides
- More than 40 currencies and configurable tax with presets (display only, nothing is converted)
- Invoice preview with subtotal, tax, total and the rates used
- Invoices generated as Google Docs with a PDF, automatic numbering and an Invoices log
- Invoiced entries are marked so the same time is never billed twice
- Email invoices as PDF attachments from your own account (no access to your mail)
- Track sent, paid and overdue invoices
- Project totals for any date range
- Set Up Sheets never erases existing data

How to use:
1. Open a spreadsheet and choose Extensions > Calcuvoice > Set Up Sheets.
2. Choose Extensions > Calcuvoice > Settings to enter your business details, currency, tax, rounding, hourly rates and invoice numbering.
3. Open Extensions > Calcuvoice > Open Time Tracker, pick the dates, calendar, client and keywords on the Import tab and click Import events.
4. On the Time tab review the entries, add time by hand and mark entries billable or not.
5. Choose Extensions > Calcuvoice > Generate Invoice, enter the client's name, click Preview invoice and then Generate invoice.
6. Check the recipient and message in the Email invoice box and click Send email; later mark the invoice paid in Recent invoices.

Calcuvoice is free and open source: https://github.com/Primus-Izzy/Calcuvoice
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
