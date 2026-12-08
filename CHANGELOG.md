# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- Calendar import never worked: it called `Session.getActiveUser().getTimeZone()`, which does not exist in Apps Script. Invoice generation failed the same way, after creating an empty Google Doc on every attempt.
- The Settings menu item opened `Settings.html`, which did not exist.
- The sidebar's **Billable** and **Edit** buttons called `toggleBillable()` and `editEntry()`, which did not exist.
- The Timesheet tab and the invoice preview stopped working as soon as one entry existed: dates were sent to the sidebar as `Date` objects, which `google.script.run` delivers as `null`.
- Generating an invoice from the sidebar always ended in an error after the invoice was created (the PDF was sent back to the page, which `google.script.run` cannot do), and **Email Invoice** always answered "PDF attachment not available".
- Entries were never marked as invoiced (dates were compared with `===`), so the same time could be billed again and again. Had the comparison worked, it would also have marked every row with the same date and project, including non-billable ones.
- The PDF was made before the document was saved, so it could be empty.
- The Invoices sheet and the returned total left out the tax that the document added.
- Invoice numbers were used up by failed attempts, and two people generating invoices at the same time could get the same number.
- Date pickers were read as UTC midnight and the end date was excluded, so imports and filters were a day off (the last day was never imported) depending on the time zone. The sidebar's default dates, **Last 7 days** (which covered 8 days) and **This month** had the same problem in the browser.
- All-day events were imported as 24 billable hours, declined events were imported, and importing the same dates again doubled the hours.
- Durations were rounded to 0.01 hour before multiplying by the rate (a 20-minute meeting at 90/h was billed 29.70 instead of 30.00), amounts were not rounded to the cent, and tax was not rounded before it was added to the total.
- Rows typed by hand were left off invoices: a blank Invoiced cell did not count as "not invoiced" and text such as `TRUE` did not count as billable. Text in number columns was concatenated instead of added, and a numeric or empty project crashed the filter.
- The "Uninvoiced" figure showed the billable amount including invoiced time.
- Invoice documents printed dates as "Sat Jun 15 2024 00:00:00 GMT-0400", hours with 16 decimals, and crashed on amounts stored as text.
- The **Generate Invoice** menu item did nothing visible (it called the server function without any input).
- Adding rows failed once the Timesheet reached the last row of the sheet.
- Event titles and other text starting with `=`, `+`, `-` or `@` became formulas; text that looked like a number or date was converted.
- Sheet and user data were inserted into the sidebar without escaping.
- Tab switching relied on the global `event` object.
- The US dollar sign was shown everywhere although the currency is a setting.

### Added

- **Set Up Sheets** (menu): creates the Timesheet, Rates and Invoices sheets, or adds missing columns to existing ones. It never erases anything, and refuses a sheet of the same name that is not a Calcuvoice sheet.
- **Rates** sheet and the Billing rates table in Settings: hourly rates per client or per project, optionally dated, with a Rate Override column on every timesheet row. The rate is resolved when the invoice is built (override, then project, then client, then the default hourly rate); an entry no rule prices is named and left off the invoice, and a rate in another currency is refused instead of converted.
- **Time rounding**: exact by default, or each entry rounded to the nearest 6, 15 or 30 minutes with an optional minimum billable increment; the timesheet and the invoice show raw and billed hours.
- **Currency**: more than 40 currencies (default NGN) with symbols, decimals and number formats for every money column. Display only: nothing is converted.
- **Tax**: configurable label and rate (none by default), presets for common regimes such as Nigerian VAT at 7.5%, applied to the whole invoice or to each line.
- Settings dialog: business name, email and address, currency, default hourly rate (empty means none), tax, rounding, the Billing rates table, invoice number prefix and next number, days until due, default payment terms, default calendar and keywords.
- Add, edit and delete time entries from the sidebar, with start and end times (also across midnight) or just the hours; entries on an invoice cannot be changed, and a change is refused if the row moved in the sheet since the list was loaded.
- Client column on the timesheet and a client field for imports; filters by client.
- Invoice preview listing the totals and the rates used; the invoice is checked against the preview when it is generated.
- Invoice documents with a service period line, the pricing rules (rounding, tax, rates) and a PDF saved next to the document.
- Email form with recipient(s), subject and message, pre-filled after generating an invoice; invoices are emailed with `MailApp`.
- Recent invoices list with status, overdue flag, **Email** and **Mark paid**; marking paid records the payment date.
- Invoices sheet columns Due Date and Sent Date; Timesheet column Calendar Event ID (used to skip events already imported).
- **Last month** import button; import results list what was skipped and why.
- Unit tests (`test/calcuvoice.test.mjs`), a browser test of the main flows (`test-ui/calcuvoice-flows.test.mjs`), README, test report and Marketplace listing data.

### Changed

- Emails are sent with `MailApp` (scope `script.send_mail`) instead of `GmailApp`, which needed full access to Gmail (`https://mail.google.com/`, a restricted scope). The manifest asks for `calendar`, `documents`, `drive.file`, `script.send_mail`, `userinfo.email` and the two spreadsheet scopes only.
- With keywords, the matching keyword becomes the project and the event title the description (before, every event title was its own project).
- Billable and Invoiced are checkboxes on each new row instead of a TRUE/FALSE list on the whole columns (which flagged the header cells as invalid); an empty Billable cell counts as billable.
- Hours are stored with six decimals, so minutes x rate rounds to the same cent as the exact figure.
- The menu item **Generate Invoice** opens the sidebar on the Invoice tab; **Import Calendar Events** imports the last 7 days from the default calendar with the default keywords and reports the outcome.
- Columns are found by their header name, so sheets from version 1.0 (`Duration (hrs)`, `Rate ($/hr)`) keep working and missing columns are added at the end; existing data is never cleared.
- The sidebar fits the 300 px sidebar width, uses the spreadsheet's date for its default dates, and loads no external fonts or icon fonts.
- The manifest time zone is `Etc/UTC`; every date follows the spreadsheet's own time zone.
- Concurrent changes are protected with a document lock; rows are read and written in batches.

### Removed

- The "Include only uninvoiced entries" checkbox: unchecking it put already invoiced time on a new invoice. Invoices always contain billable time that is not invoiced yet.
- The unused "invoice template" setting and the fixed tax-rate and default-rate settings of version 1.0 (replaced by the Tax and Rates settings above).

## 1.0.0

- Original release.
