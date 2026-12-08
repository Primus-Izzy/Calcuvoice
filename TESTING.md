# Calcuvoice test report

Version 1.1.0, tested 2026-12-08. This version is built on the owner's latest Calcuvoice (the August 2026 remediation in `/home/user/gsheet/Calcuvoice`: Rates sheet, time rounding, currency, configurable tax, a Settings dialog, a rewritten sidebar) with the fixes and features of our earlier review of the January copy applied on top.

## How it was tested

| Layer | Command | What it does | Result |
|---|---|---|---|
| Static checks | `npm run check` (also part of `npm test`) | Parses all server and client code, checks every `google.script.run` target, menu handler and HTML file reference, typechecks Apps Script API calls against the official typings, checks the manifest scopes against the code, inline handlers and unescaped `innerHTML`. | 0 errors, 0 warnings |
| Runtime smoke tests | `npm test` (`test/smoke.test.mjs`) | Loads the code in the Apps Script mock, builds the menu in `AuthMode.NONE` and `FULL`, runs `onInstall`, runs every menu item on a sample spreadsheet, alone and one after another. | pass |
| Unit tests | `npm test` (`test/calcuvoice.test.mjs`) | 23 tests of the add-on's behaviour through the mock runtime (list below). | 23/23 pass |
| Browser test (generic) | `npm run test:ui` (`test-ui/ui.test.mjs`) | Renders the sidebar and the Settings dialog in headless Chromium with `google.script.run` wired to the real server code, fills the forms and clicks every button. | pass |
| Browser test (flows) | `npm run test:ui` (`test-ui/calcuvoice-flows.test.mjs`) | Drives the real flows with realistic data in a 300 px sidebar: imports calendar events with 15-minute rounding (twice), checks totals and escaping, makes an entry non-billable, edits a rate, adds time that ends after midnight and deletes it, previews, generates and emails an invoice, marks it paid, reads the project totals, then changes currency, tax, due days and a project rate in the Settings dialog. | pass, no page errors |

Totals: `npm test` 37 tests, 37 pass, 0 fail; `npm run test:ui` 4 tests, 4 pass, 0 fail.

The mock's `CalendarApp` returns no events and its `DocumentApp` keeps no content, so the tests that need them install small fakes on the runtime: a calendar that serves a list of events (timed, all-day, declined, recurring, overnight, longer than 24 hours, starting before the range) and a wrapper around the mock's `DocumentApp` that records the paragraphs and table cells written to each invoice document.

### What the unit tests cover

1. The menu has six items in `AuthMode.NONE`, an add-on menu; Open Time Tracker and Generate Invoice open the sidebar on the Import and Invoice tabs (template evaluated, no detour alert), Settings opens the dialog, About shows the version; opening menus creates no sheets.
2. **Set Up Sheets** creates Timesheet, Rates and Invoices with the right headers and no example rates; a second run erases nothing (rows, rates and the message are checked); a sheet that already has one of these names but is not a Calcuvoice sheet is refused and left untouched, and an import then does nothing.
3. Settings: defaults (no invented rate, NGN, `INV-0001`, 30 days, your email), saving every field including tax and rounding, nine kinds of invalid input rejected with nothing changed, fields left out keep their value.
4. Calendar import asks the calendar for the whole first to last day in the spreadsheet's time zone; imports only matching timed events in the range; skips and counts all-day, declined, longer-than-24-hour, non-matching and earlier events; writes dates at midnight in the spreadsheet time zone, start and end times, raw and billed hours, the keyword as project, the title as description, the client, the Calendar Event ID; Rate Applied and Amount stay blank until an invoice.
5. Saved keywords are the default; an empty keyword field imports every timed event; importing the same dates again adds nothing; occurrences of a recurring event on different days are kept apart.
6. Start date after end date, impossible dates, ranges over a year and an unknown calendar give friendly messages and create no sheet; the menu import reports what happened.
7. Event titles, descriptions and the client that look like formulas are stored as text; a Timesheet with all 1,000 grid rows used grows when more events are imported; the timesheet is not filled with checkboxes to row 1000.
8. Rounding to 15 minutes with a 30-minute minimum; with no rule an entry is unpriced, named, and the invoice is refused; Rates precedence (row override, project, client, default), dated rules, a rule in another currency is refused.
9. Rates sheet: saving is all-or-nothing, unreadable rows stay below the saved ones, names and notes are stored as text.
10. Timesheet data reaches the sidebar as plain values (not `null`) for a version 1.0 sheet with hand-typed rows (text hours `1:30`, blank Billable and Invoiced, no duration) in Asia/Tokyo and Pacific/Honolulu; one-day filter includes the end date; the old sheet keeps its columns and gains the new ones.
11. Manual entries: 22:00 to 01:30 is 3.5 hours; hours typed as `1:45`; eight kinds of invalid input are refused and nothing is written.
12. Editing: change an entry, toggle billable, delete; a row that changed in the sheet or no longer exists is refused; invoiced entries cannot be changed or deleted.
13. Money: exact minutes x rate rounded to the cent (30.00, 11.67, 58.58), tax on the invoice (108.52) or per line (10.03), JPY has no decimals.
14. Generating an invoice: refused when the preview is stale (no document created); creates `Invoice INV-0001 - Acme Inc.`; logs subtotal, tax, total, currency, status and due date; marks only the invoiced rows (not the non-billable one, not the one outside the dates); a second attempt finds nothing and uses no number.
15. Missing client name, invalid client email, a due date before today or not a date are refused; when creating the document fails half way the unfinished document is moved to the bin, nothing is marked invoiced and the number is not used; numbers already in the Invoices sheet are never reissued, even after lowering the next number in Settings; a new prefix restarts the counter.
16. The invoice document: title, due date, currency, service period, client, line table with `1.50` hours and `0.33 → 0.25` for rounded time, totals with tax, the pricing rules, payment terms and notes, saved before the PDF is made.
17. Emailing: invalid address and unknown invoice send nothing; the email goes through `MailApp` with the default subject and message (amount, due date, payment terms), one PDF attachment, your business name and reply-to; the invoice becomes Sent with a sent date; custom recipients, subject and body; a used-up quota gives a friendly error.
18. The PDF created with the invoice is attached unless the document was edited afterwards, in which case a fresh PDF is exported from the document.
19. Recent invoices: plain data, newest first, overdue flag; **Mark paid** records the payment date (or a date you give) and clears the overdue flag; any other status clears the date; unknown statuses, unknown invoices and bad dates are refused; reading never creates the Invoices sheet.
20. Project totals: billed hours, amounts and average rate per project, date filter, unpriced entries counted.
21. `getSidebarContext` returns today in the spreadsheet's time zone (UTC+14 test), and every function the pages call returns data that `google.script.run` can deliver (no `Date` objects).
22. The manifest asks for the seven narrow scopes (MailApp's `script.send_mail`, not Gmail) and the `Etc/UTC` time zone, and no code uses `GmailApp`.
23. Invoicing and editing keep formulas the user typed in other timesheet cells.

## Starting point: the owner's version

The owner's Calcuvoice is the January original plus: a manifest, `createAddonMenu()`, `onInstall`, `Currency.gs` (41 currencies), `Tax.gs` (configurable tax, presets, default none), `Rates.gs` (a Rates sheet by client or project, dated rules, row overrides), `Rounding.gs` (6, 15 or 30 minutes, minimum increment), a Settings dialog (687 lines, with a rates table), a sidebar rewritten for 300 px, a Client column, raw and billed durations, rates resolved when the invoice is built, a PDF created and stored with each invoice, `Set Up Sheets` and `Import Calendar Events` menu items, and formula-preserving writes. Its manifest set `"timeZone": "Africa/Lagos"` and scopes `calendar.readonly`, `documents`, `drive.file`, `gmail.send`, `userinfo.email`.

### What the owner's version had already fixed, and what became of it

| Owner's change | Owner's file:line | Result |
|---|---|---|
| Settings dialog written, with currency, tax, rounding, rates and invoice prefix (our bug 2) | `Settings.html`, `Code.gs:219-352` | Kept as the base; gained next invoice number, days until due and default payment terms (settings of our version), field validation and no `invoiceTemplate` (it was stored and unused). |
| Rates sheet, rate precedence, dated rules, currency check | `Rates.gs` | Kept. `setupRatesSheet_` no longer clears an existing sheet (see N1); rate names and notes are stored as text; unreadable rows survive "Save rates to sheet". Our "project rates" text setting is gone: the Rates sheet replaces it. |
| Raw and billed duration, rounding rules | `Rounding.gs`, `Code.gs:617-698` | Kept; hours are stored with six decimals instead of four (N3). |
| Currency (41 currencies) and number formats on money columns | `Currency.gs`, `Code.gs:586-612` | Kept (default NGN); the unused conversion helper `writeConversionBlock` and `exchangeRateFormula` were removed. Replaces our 24-currency setting. |
| Configurable tax, default none, per invoice or per line | `Tax.gs` | Kept. Replaces our single tax-rate setting. |
| `getTimeZone()` crash fixed with `userTimeZone_()` (our bug 3) | `Code.gs:1714-1727` | Kept. |
| Plain data to the sidebar, date-key filters, tolerant totals (our bugs 10-12, 14, 15) | `Code.gs:742-931` | Kept; typed durations, time cells and a blank Billable cell are now read correctly (N4, N5). |
| Document saved before the PDF, PDF created server-side with only its id sent back (our bugs 18, 19) | `Code.gs:1359-1503` | Kept. |
| Totals and tax rounded and stored correctly, formatted lines (bugs 20-22) | `Code.gs:1087-1196` | Kept. |
| Rows marked invoiced by sheet row, formulas preserved (our bug 24) | `Code.gs:1294-1357` | Kept. |
| Status updated by header (our bug 26) | `Code.gs:1645-1664` | Kept; statuses are now validated and "Paid" records the payment date. |
| Sidebar rewritten for 300 px, escaped, no external fonts, tabs without the global `event` (our bugs 30, 31, 33, 35, 37) | `Sidebar.html` | Kept as the base; Edit, Delete, entry form, email form and recent invoices were added. |
| `Generate Invoice` menu opens the sidebar after an alert (our bug 16) | `Code.gs:79-88` | Opens the Invoice tab directly, no alert. |
| `Import Calendar Events` menu wrapper that reports the outcome | `Code.gs:1678-1708` | Kept (last 7 days, default calendar and keywords); the message lists what was skipped. |
| `Set Up Sheets` with a YES/NO confirmation before erasing | `Code.gs:134-216` | Never erases (see N1); the confirmation dialog is gone. |
| `onInstall` | `Code.gs:1733-1735` | Kept. |

Of our 37 bugs, the owner's version had fully fixed 24 (1, 2, 3, 6, 9, 10, 11, 12, 14, 15, 16, 18, 19, 20, 21, 22, 24, 26, 29, 30, 31, 33, 35, 37), partly fixed 6 (7, 13, 23, 27, 28, 32) and left 7 present (4, 5, 8, 17, 25, 34, 36). All are fixed here. Owner's locations (`Code.gs` unless stated):

| Our bug # | Owner's version |
|---|---|
| 4 | Present: `617-640` (`new Date('2024-06-15')` is UTC midnight and the end date is excluded; `getEvents(startDate, endDate)`). |
| 5 | Present: `642-698`: all-day, declined and earlier events imported, and no memory of imported events, so a second import doubled the hours. |
| 7 | Partly fixed: rates by client or project exist, but every event title is still its own project and the description is dropped (`678-690`). |
| 8 | Present: `700-726` (`project`, `description`, `client` written raw, `getRange(getLastRow() + 1, ...)`). |
| 13 | Partly fixed: text `TRUE` works, but a blank Billable cell was not billable (`460-467`, `791`). |
| 17 | Present: `1222`, `1280-1292` (number saved before the document exists, no lock, no check against the Invoices sheet). |
| 23 | Partly fixed: dates are consistently `yyyy-MM-dd`; a due date before the invoice date was accepted (`1211-1220, 1384`). |
| 25 | Present: `1580-1643` (`GmailApp.sendEmail`, restricted scope). The PDF lookup by id was fixed. |
| 27 | Partly fixed: by sheet row, but no check that the row still holds the entry shown and no protection for invoiced entries, and `updateTimesheetEntry` and `deleteTimesheetEntry` were not reachable from the sidebar (`1007-1085`). |
| 28 | Partly fixed: safe parsing and validation, but `invoiceTemplate` is stored and unused, an invoice prefix and company email were not validated (`267-331`). |
| 32 | Partly fixed: Billable toggle exists, there is no way to edit an entry (`Sidebar.html:778-790`). |
| 34 | Present: `Sidebar.html:566, 672-688` (`toISOString()` default dates; "Last 7 days" covered 8 days). |
| 36 | Present: `Sidebar.html:499-502, 803` ("Uninvoiced entries only" checkbox) and `Code.gs:1099` (`uninvoicedOnly !== false`). |

### New problems found in the owner's version (all fixed)

| # | Owner's file:line | Symptom | Fix |
|---|---|---|---|
| N1 | `Code.gs:134-216, 469-478, 529-538`, `Rates.gs:34-46` | **Set Up Sheets** rebuilt the Timesheet, Rates and Invoices sheets with `sheet.clear()` (after a YES/NO question), which a second run on a spreadsheet in use would turn into data loss; a foreign sheet with one of these names was cleared too. | Idempotent setup: creates what is missing, adds missing columns, never clears; a sheet with the name that is not a Calcuvoice sheet is refused (test 2). |
| N2 | `Code.gs:480-500` (`insertCheckboxes` at 494) | The Billable and Invoiced checkboxes were inserted into every row of the sheet, so `getLastRow()` returned 1000 and the first import wrote at row 1001, past the grid ("The coordinates of the range are outside the dimensions of the sheet"). Found with the mock; in Google Sheets a checkbox cell holds FALSE and counts as content in the same way (check item 3 of the manual list). | Checkboxes only on new rows, rows found with `lastDataRow_`, the grid grows when full (tests 4 and 7). |
| N3 | `Rounding.gs:154-158` | Hours were stored with four decimals, so 37 minutes at 95 an hour was billed 58.59 instead of 58.58. | Six decimals (test 13). |
| N4 | `Code.gs:782-783` | Start and End were read with `String(cell)`: in Sheets a time cell is a `Date`, so the sidebar showed a date string. | `cellTime_` formats time values as `HH:mm`. |
| N5 | `Code.gs:766` | A duration typed as `1:30` (or a duration-formatted cell) read as NaN: "no usable duration" and left off invoices. | `cellHours_` and `hoursBetween_` understand numbers, `1.5`, `1:30` and time values, and fall back to Start and End (test 10). |
| N6 | `Rates.gs:187-228` (`clearContent` at 221) | "Save rates to sheet" cleared every row below the header, including rows the dialog could not show (a typo in Scope). | Unreadable rows are kept below the saved rates, formulas as formulas (test 9). |
| N7 | `Code.gs:1556-1578` | `getInvoiceRecords` returned the raw cells, including `Date` objects: the sidebar would receive `null`. It was also unused (reported dead by the owner's `dead.js`, with `deleteTimesheetEntry`, `updateTimesheetEntry` and `writeConversionBlock`). | Plain recent-invoices list used by the new Recent invoices section; the other functions are wired to the UI or removed. |
| N8 | `Code.gs:1359-1460` | When building the invoice document failed after `DocumentApp.create`, the half-written document stayed in Drive and the message said only "Failed to create invoice document". | The unfinished document is moved to the bin and the message names the cause (test 15). |
| N9 | `Rates.gs`, `Code.gs:700-726` | Rate names and notes and imported project, description and client text were stored raw (formula injection). | `sheetText_` on every user text written. |
| N10 | `appsscript.json` | `"timeZone": "Africa/Lagos"`; `gmail.send` requested but the code used `GmailApp` (which needs the restricted `https://mail.google.com/`); `calendar.readonly` requested while the checker requires `calendar` for `CalendarApp`. | `Etc/UTC`; `MailApp` with `script.send_mail`; `calendar` (see "Where the checkers disagree"). |
| N11 | `Code.gs:1580-1643` | The email subject and body were composed in the page with no way to edit them; the "Sent" status was written even if the invoice had since been marked Paid. | Editable email form with defaults from the server; a Paid invoice stays Paid, with the sent date recorded. |
| N12 | `Code.gs:1211-1280` | The invoice was generated from whatever the timesheet held at that moment, not what the preview showed. | The sidebar sends the previewed total and entry count; a mismatch creates nothing (test 14). |

## Features ported from our review and kept from the owner

Ported onto the owner's version: the date range in the spreadsheet's time zone with the end day included; skipping all-day, declined, too-long, earlier and already imported events (Calendar Event ID column); the keyword as project; text stored as text; the grid growing; add, edit and delete entries from the sidebar with a stale-row check and invoiced-entry protection; invoice numbering under a lock that never reuses a number; the stale-preview check; `MailApp` instead of `GmailApp`, with quota and address checks and an editable email form; the recent invoices list with Mark paid and the payment date; Due Date and Sent Date columns; the service period line; blank Billable counts as billable; due date validation; tolerant reading of hand-typed rows and version 1.0 sheets; the Last month button; and the removal of the "uninvoiced only" checkbox.

Kept from the owner: the Rates sheet and its precedence rules, rounding, currency, tax presets, the Settings dialog, raw and billed hours, the Client column, rates resolved at invoice time, the PDF stored with each invoice, the **Set Up Sheets** and **Import Calendar Events** menu items, the unbillable-entries report, and formula-preserving writes.

Removed from the owner's version: the confirmation-guarded wipe in Set Up Sheets, `writeConversionBlock` and `exchangeRateFormula`, the unused `invoiceTemplate` setting, and the "Uninvoiced entries only" checkbox (unchecking it billed time twice). Replaced from our version: the project-rates text setting (by the Rates sheet), the 24-currency list (by the owner's), the tax-rate setting (by the owner's tax presets).

## Owner's checkers (copied to the scratch folder, run on `src/`)

`wiring`, `callgraph`, `apisig`, `honesty`, `scopes`, `addon`, `tz`, `xss`, `ux`, `smoke`, `run`, `idtest`, `crud`, `formula`, `silent`, `blast`, `undo`, `preview`, `locale`, `finance`, `logic`, `injection`, `stub`, `dead`: no findings, except:

- `crud` reports `createInvoicePDF` as "rejected: declined" (it needs a document argument); our tests 14, 15 and 18 cover it.
- `idtest`, `undo`, `preview`, `locale`, `finance`, `logic` have nothing to exercise here (invoice numbers are checked by test 15; the money rules by test 13).
- On the owner's version `dead` reported `deleteTimesheetEntry`, `updateTimesheetEntry`, `getInvoiceRecords` and `writeConversionBlock`: the first three are used by the sidebar now, the last was removed.

### Where the checkers disagree

- Their `scopes.js` accepts `gmail.send` for `GmailApp`. `GmailApp.sendEmail` needs `https://mail.google.com/`, a restricted scope (a paid security assessment for a public listing); `MailApp.sendEmail` needs only `script.send_mail`. The code uses `MailApp`.
- Their `scopes.js` accepts `calendar.readonly` for `CalendarApp`; this repository's checker (built from the Apps Script typings) requires `https://www.googleapis.com/auth/calendar`. Google's own reference lists `calendar.readonly` among the scopes for read methods, so the read-only scope may well be enough, but it was never verified live; `calendar` (a sensitive scope, like `calendar.readonly`) is requested so the add-on cannot fail authorization. Calcuvoice only reads events. If a live test shows `calendar.readonly` works, switching is a one-line manifest change.

## Known limitations

- The tests run against a mock of Apps Script. The invoice document layout was checked through a recorder of the Docs calls, not by rendering a real Google Doc or PDF, and real Calendar data was replaced by a fake; use the checklist below in real Google Sheets.
- A single (non-recurring) event that is moved after it was imported is not imported again; its row keeps the old time until you edit it. A row of an imported event that you delete comes back the next time you import those dates (mark it non-billable instead).
- One entry can be at most 24 hours; timed calendar events longer than that are skipped.
- The sidebar lists the 100 newest matching entries; the totals and invoices always use all of them.
- A rate in the Rates sheet that is quoted in another currency than the document's is refused, not converted; after changing the currency, restate the rates.
- The currency changes how amounts are displayed; no exchange rate is read and nothing is converted.
- Invoice emails count against the Apps Script daily email quota of your account (about 100 recipients a day for consumer accounts).
- Invoices and their PDFs are created in the root of My Drive. To change an invoice, edit its Google Doc (the next email re-exports the PDF); to cancel one, set its Status to Cancelled in the Invoices sheet and uncheck Invoiced (and clear Invoice #) for its entries.

## Manual checklist in Google Sheets

1. Install the test deployment and open a spreadsheet: **Extensions > Calcuvoice** shows Open Time Tracker, Set Up Sheets, Import Calendar Events, Generate Invoice, Settings and About Calcuvoice, and the menu is there right after install (`onInstall`).
2. **Set Up Sheets**: Timesheet, Rates and Invoices appear. Type something in the Timesheet, run **Set Up Sheets** again: nothing is erased.
3. Import the last 7 days with a keyword that matches a few events: rows appear at the first free row (not at row 1001) with the right times in the spreadsheet's time zone, all-day events are skipped, Billable and Invoiced are checkboxes only on the new rows. Import again: nothing new is added. (This also confirms that checkboxes do not make the sheet look "full".)
4. Settings: enter business details, choose EUR, a tax preset, 15-minute rounding, add `Acme` as a Client rate, save the rates and the settings, reopen: the values are kept; the sheets' money columns use the euro format.
5. Add an entry from 22:00 to 01:30 (3.50 hours), edit its rate override, mark another entry non-billable; the totals and the Start/End times in the list look right (times, not dates). Type a duration `1:30` into the Raw Duration cell of a new row by hand: it is priced.
6. Preview and generate an invoice: open the Google Doc and check the layout, dates, amounts, rounding line and totals; the PDF is next to it in Drive; the Invoices sheet has the new row (with Due Date) and the entries show Invoiced.
7. Email the invoice to yourself: the PDF attachment matches the document, the reply-to address is your business email, the invoice is Sent with a sent date; the authorization screen lists no Gmail access.
8. Change a word in the Doc and email the invoice again from Recent invoices: the new PDF includes the change.
9. **Mark paid**: Status and Payment Date change; set a due date in the past and check the **overdue** flag.
10. Check the Projects tab, then change the spreadsheet's time zone (File > Settings) and import again to see dates follow it.
11. Formula injection and formula preservation (the owner's `LIVE_TEST_FINDINGS.md` found Calcuvoice's timesheet update and invoicing rewriting whole rows): type a formula into the Description of an uninvoiced row, then edit another entry and generate an invoice: the formula is still a formula. Add an entry whose project is `=HYPERLINK("http://example.com","x")` and a calendar event with that title: both show as text.
