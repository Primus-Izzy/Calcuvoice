# Calcuvoice

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

Turn your Google Calendar into billable hours and invoices, all inside a Google Sheets spreadsheet you own.

Repository: https://github.com/Primus-Izzy/Calcuvoice · Website: https://primus-izzy.github.io/Calcuvoice/

## Features

- **Calendar import**: pick a date range (the last day is included), a calendar, a client and optional keywords. Timed events become rows in a **Timesheet** sheet with date, start and end time, the raw duration and the billed duration, in the spreadsheet's time zone. With keywords, only events whose title or description contains one are imported; the keyword becomes the project and the event title the description. All-day events, events you declined, events longer than 24 hours and events already in the timesheet are skipped, so importing the same dates again never doubles your hours. Work that runs past midnight is counted correctly. The result says what was imported and what was skipped.
- **Time rounding**: bill the exact duration (the default), or round each entry to the nearest 6, 15 or 30 minutes, with an optional minimum billable increment. The timesheet shows the raw and the billed hours side by side, and the invoice says which rule was used.
- **Rates**: a **Rates** sheet (also editable in Settings) with hourly rates per client or per project, optionally dated ("effective from"), plus a default hourly rate and a rate override on any timesheet row. Precedence: row override, then project rate, then client rate, then the default. Amounts are calculated from the exact minutes and rounded to the cent (whole units for currencies such as JPY). An entry that no rule prices is named and left off the invoice; nothing is billed at a guessed rate, and a rate quoted in another currency is never converted silently.
- **Timesheet**: add, edit and delete time entries from the sidebar (start and end time, or just the hours such as `1.5` or `1:30`), mark entries billable or non-billable, filter by date, project, client, billable and not-yet-invoiced, and see raw and billed hours, the billable value and the amount not invoiced yet. You can also type entries straight into the Timesheet sheet.
- **Currency and tax**: more than 40 currencies (naira by default; dollars, pounds, euros and others, including a few cryptocurrencies) with matching number formats, and configurable tax: no tax by default, presets for common regimes (for example Nigerian VAT at 7.5%) or your own label and rate, applied to the whole invoice or to each line. Changing the currency re-formats figures; it never converts them.
- **Invoices**: preview the billable time that is not on an invoice yet (optionally for a date range, project or client) with subtotal, tax and total, then generate the invoice as a **Google Doc** in your Drive, with a PDF next to it, your business details, the client's details, one line per entry, the pricing rules, payment terms and notes. Each invoice gets the next number (prefix and starting number are configurable, numbers are never reused), is recorded in an **Invoices** sheet, and its entries are marked as invoiced so they cannot be billed twice. If the timesheet changed after the preview, nothing is created.
- **Email invoices**: send the invoice as a PDF attachment from your own Google account, with a recipient, subject and message you can edit. The PDF created with the invoice is attached, or a fresh one if you edited the document. The invoice is marked Sent only after the email was accepted.
- **Payment tracking**: the Invoice tab lists recent invoices with their status (Generated, Sent, Paid, Cancelled) and flags overdue ones; **Mark paid** records the payment date.
- **Project totals**: billed hours, raw hours, amount and average rate per project, for any date range.
- **Set Up Sheets** creates the Timesheet, Rates and Invoices sheets (or adds missing columns to existing ones) and never erases anything.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. For each file in [`src/`](src/), create a file with the same name in the editor (script files for `.gs`, HTML files for `.html`) and paste its contents. Replace the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json). The files are `Code.gs`, `Currency.gs`, `Rates.gs`, `Rounding.gs`, `Tax.gs`, `Sidebar.html`, `Settings.html` and `appsscript.json`.
5. Name the project **Calcuvoice** (click "Untitled project" at the top), save, then reload the spreadsheet. The menu appears under **Extensions > Calcuvoice** (a script pasted into a spreadsheet shows its menu under the project's name).

**(b) With clasp**

1. Turn on the Apps Script API at https://script.google.com/home/usersettings (once).
2. In this folder run:
   ```bash
   npm install
   npm run deploy -- login
   npm run deploy -- setup
   npm run deploy -- push
   ```
3. In the Apps Script editor (`npm run deploy -- open`), choose **Deploy > Test deployments > Install**, then open any spreadsheet and use **Extensions > Calcuvoice**.

## Usage

1. **Extensions > Calcuvoice > Set Up Sheets** creates the Timesheet, Rates and Invoices sheets. It can be run again at any time: existing rows are never erased.
2. **Extensions > Calcuvoice > Settings**: enter your business name, email and address (they appear on invoices), choose the currency, set the tax (none by default), time rounding, your default hourly rate (or leave it empty and use rates only), the invoice number prefix and next number, the days until an invoice is due and your usual payment terms. In **Billing rates** add a rate per client or project and click **Save rates to sheet**. Pick the calendar and keywords the import should use by default.
3. **Extensions > Calcuvoice > Open Time Tracker** opens the sidebar. On the **Import** tab choose the dates, calendar, client and keywords and click **Import events**, or use **Last 7 days**, **This month** or **Last month**. The menu item **Import Calendar Events** imports the last 7 days from your default calendar with your default keywords and tells you what happened.
4. On the **Time** tab check the entries, click **Not billable** for time you will not charge, **Edit** to correct an entry, or **Add entry** to record time that is not in your calendar. An end time earlier than the start time means the work ended after midnight. Entries that are on an invoice cannot be changed here.
5. **Extensions > Calcuvoice > Generate Invoice** opens the **Invoice** tab. Enter the client's name (and optionally email and address), limit the time to bill by dates, project or client if needed, set the due date, payment terms and notes, then click **Preview invoice**. Check the lines, the rates used and the totals, and click **Generate invoice**. Open the document from the link to review it.
6. In the **Email invoice** box that appears, check the recipient, subject and message and click **Send email**. Later, use **Email** or **Mark paid** in the **Recent invoices** list.
7. The **Projects** tab shows the totals per project for the dates you choose.

You can also work in the sheets directly. In the Timesheet sheet, type the date, the raw duration in hours (or start and end times), client and project; an empty Billable cell counts as billable. To bill an entry again (for example after cancelling an invoice), uncheck Invoiced and clear Invoice # in its row. To keep an imported meeting out of invoices, mark it non-billable rather than deleting the row: a deleted event is imported again the next time you import those dates.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Read and write the Timesheet, Rates and Invoices sheets of the spreadsheet where you use the add-on. No other spreadsheet is accessed. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the Calcuvoice menu, sidebar, Settings dialog and messages inside Google Sheets. |
| `https://www.googleapis.com/auth/calendar` | Read the events of the calendar you choose, for the dates you choose, when you click Import, and list your calendars for the calendar picker. Calcuvoice never creates, changes or deletes calendar events. (A sensitive scope. Google's reference lists `calendar.readonly` for the read methods too, but this repository's checker, built from the Apps Script typings, requires `calendar` for `CalendarApp`, so that is what is requested; see TESTING.md.) |
| `https://www.googleapis.com/auth/documents` | Create each invoice as a Google Doc in your Drive. |
| `https://www.googleapis.com/auth/drive.file` | Save the invoice PDF next to the invoice document, read it back to attach it to an email, and move an unfinished invoice document to the bin if creating it fails. Only files Calcuvoice created itself. |
| `https://www.googleapis.com/auth/script.send_mail` | Send an invoice email with the PDF attached, from your account, to the address you enter, only when you click Send. (Calcuvoice cannot read your mail.) |
| `https://www.googleapis.com/auth/userinfo.email` | Suggest your own email address as the business email shown on invoices until you set one in Settings. |

## Privacy

Your data stays in your Google account: time entries, rates and the invoice log are stored in your spreadsheet, invoices are Google Docs and PDF files in your Drive, and settings (including the currency, tax and rounding rules) are saved in the spreadsheet's document properties. Calendar events are read only when you import, only for the dates and calendar you choose; an event's title, start and end time and ID are written to the Timesheet sheet, and its description is only read to match your keywords. Invoice emails are sent through Google's Apps Script mail service from your account, only to the recipients you enter. Calcuvoice calls no external services (no exchange rates are read: the currency only changes how amounts are shown), loads no third-party scripts, fonts or trackers, and collects no analytics.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and the Settings dialog in headless Chromium (needs: npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/`: the add-on (Apps Script server code `Code.gs`, HTML pages, `appsscript.json`)
- `test/`: unit tests (`calcuvoice.test.mjs`) and the generic static and smoke tests
- `test-ui/`: browser tests: the generic page test and `calcuvoice-flows.test.mjs`, which drives import, editing, invoicing, email and settings with realistic data
- `tools/`: the Apps Script mock runtime, static checker, browser harness and clasp deploy helper
- `specs/`: original design documents (many ideas there are not implemented; the features above describe what the add-on does)

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/Calcuvoice. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT, see [LICENSE](LICENSE).
