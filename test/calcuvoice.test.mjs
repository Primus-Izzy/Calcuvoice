// Unit tests for Calcuvoice: calendar import, rounding and rates, timesheet editing, invoices
// (document, numbering, email), settings and sheets, run through the Apps Script mock runtime.
//
// The mock's CalendarApp has no events and its DocumentApp keeps no content, so tests that need
// them install small fakes on the runtime (installCalendar, recordDocs below).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));

function newRuntime(options = {}) {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Freelance', sheets: { Notes: [['My notes']] } },
    timeZone: 'America/New_York',
    user: { email: 'me@studio.example' },
    ...options,
  });
  assert.equal(rt.loadError, null);
  rt.open('FULL');
  return rt;
}

/** Replaces CalendarApp with a fake that serves `events` (ISO start/end strings). */
function installCalendar(rt, events, calendars = [{ id: 'me@studio.example', name: 'Me' }]) {
  const requests = [];
  const toEvent = e => ({
    getId: () => e.id,
    getTitle: () => e.title,
    getDescription: () => e.description ?? '',
    getStartTime: () => new Date(e.start),
    getEndTime: () => new Date(e.end),
    isAllDayEvent: () => !!e.allDay,
    isRecurringEvent: () => !!e.recurring,
    getMyStatus: () => ({ toString: () => e.status ?? 'OWNER' }),
  });
  const calendar = id => ({
    getId: () => id,
    getName: () => calendars.find(c => c.id === id)?.name ?? id,
    getEvents: (start, end) => {
      requests.push({ calendar: id, start: start.toISOString(), end: end.toISOString() });
      return events.filter(e => (e.calendar ?? calendars[0].id) === id && new Date(e.start) < end && new Date(e.end) > start).map(toEvent);
    },
  });
  rt.context.CalendarApp = {
    getDefaultCalendar: () => calendar(calendars[0].id),
    getCalendarById: id => (calendars.some(c => c.id === id) ? calendar(id) : null),
    getAllCalendars: () => calendars.map(c => calendar(c.id)),
  };
  return requests;
}

/** Wraps DocumentApp.create so the paragraphs and table cells written to each document are kept. */
function recordDocs(rt) {
  const original = rt.context.DocumentApp;
  const docs = [];
  const wrapRow = (row, cells) => new Proxy(row, {
    get(target, prop) {
      if (prop === 'appendTableCell') return text => { cells.push(String(text)); return target.appendTableCell(text); };
      const value = target[prop];
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
  const wrapTable = (table, rows) => new Proxy(table, {
    get(target, prop) {
      if (prop === 'appendTableRow') return () => { const cells = []; rows.push(cells); return wrapRow(target.appendTableRow(), cells); };
      const value = target[prop];
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
  const wrapBody = (body, record) => new Proxy(body, {
    get(target, prop) {
      if (prop === 'appendParagraph') return text => { record.paragraphs.push(String(text)); return target.appendParagraph(text); };
      if (prop === 'appendTable') return () => { const rows = []; record.tables.push(rows); return wrapTable(target.appendTable(), rows); };
      const value = target[prop];
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
  rt.context.DocumentApp = new Proxy(original, {
    get(target, prop) {
      if (prop !== 'create') return target[prop];
      return name => {
        const doc = target.create(name);
        const record = { name, paragraphs: [], tables: [], saved: false };
        docs.push(record);
        return new Proxy(doc, {
          get(inner, p) {
            if (p === 'getBody') return () => wrapBody(inner.getBody(), record);
            if (p === 'saveAndClose') return () => { record.saved = true; return inner.saveAndClose(); };
            const value = inner[p];
            return typeof value === 'function' ? value.bind(inner) : value;
          },
        });
      };
    },
  });
  return docs;
}

const sheetRows = (rt, name) => {
  const [headers, ...rows] = rt.values(name);
  return rows.filter(row => row.some(cell => cell !== '' && cell !== false)).map(row => Object.fromEntries(headers.map((h, i) => [h, row[i]])));
};
const iso = d => (d instanceof Date || Object.prototype.toString.call(d) === '[object Date]' ? d.toISOString() : d);
const call = (rt, fn, ...args) => rt.callFromClient(fn, ...args);

const ACME_EVENTS = [
  { id: 'evt-review', title: 'Acme design review', start: '2024-06-14T09:00:00-04:00', end: '2024-06-14T10:30:00-04:00' },
  { id: 'evt-deploy', title: 'Acme <b>deploy</b>', start: '2024-06-14T23:00:00-04:00', end: '2024-06-15T01:30:00-04:00' },
  { id: 'evt-lunch', title: 'Lunch with Sam', start: '2024-06-14T12:00:00-04:00', end: '2024-06-14T13:00:00-04:00' },
  { id: 'evt-offsite', title: 'Acme offsite', start: '2024-06-13T00:00:00-04:00', end: '2024-06-14T00:00:00-04:00', allDay: true },
  { id: 'evt-declined', title: 'Acme sync', start: '2024-06-13T15:00:00-04:00', end: '2024-06-13T15:30:00-04:00', status: 'NO' },
  { id: 'evt-marathon', title: 'Acme hackathon', start: '2024-06-13T08:00:00-04:00', end: '2024-06-14T14:00:00-04:00' },
  { id: 'evt-early', title: 'Acme late call', start: '2024-06-12T23:00:00-04:00', end: '2024-06-13T00:30:00-04:00' },
  { id: 'evt-notes', title: 'Weekly planning', description: '<p>Prep for <b>ACME</b> launch</p>', start: '2024-06-15T10:00:00-04:00', end: '2024-06-15T10:20:00-04:00' },
];

/** A spreadsheet with settings and two Acme entries (1.5 h and 2 h), ready for invoicing. */
function acmeRuntime(options = {}) {
  const rt = newRuntime(options);
  call(rt, 'setupCalcuvoiceSheets');
  assert.equal(call(rt, 'saveSettings', { defaultHourlyRate: 100, companyName: 'Studio North', companyEmail: 'billing@studio.example', paymentTerms: 'Net 14' }).success, true);
  assert.equal(call(rt, 'addTimesheetEntry', { date: '2024-06-14', startTime: '09:00', endTime: '10:30', client: 'Acme Inc.', project: 'Website', description: 'Design review' }).success, true);
  assert.equal(call(rt, 'addTimesheetEntry', { date: '2024-06-15', hours: '2', client: 'Acme Inc.', project: 'Website', description: 'Build' }).success, true);
  return rt;
}
const INVOICE = { clientName: 'Acme Inc.', clientEmail: 'ap@acme.example', startDate: '2024-06-01', endDate: '2024-06-30', dueDate: '2099-01-31' };

test('menu items, sidebar tabs, the Settings dialog and About', () => {
  const rt = createAddonRuntime(SRC, { user: { email: 'me@studio.example' } });
  const items = rt.open('NONE');
  assert.deepEqual(items.map(i => i.caption), ['Open Time Tracker', 'Set Up Sheets', 'Import Calendar Events', 'Generate Invoice', 'Settings', 'About Calcuvoice']);
  assert.ok(rt.state.menus.at(-1).isAddon);
  for (const item of items) assert.ok(rt.hasFunction(item.functionName), item.functionName);

  rt.call('showSidebar');
  assert.equal(rt.lastUi().type, 'sidebar');
  assert.match(rt.lastUi().html, /data-initial-tab="import"/);
  assert.doesNotMatch(rt.lastUi().html, /<\?/, 'template scriptlets are evaluated');
  rt.call('openInvoiceBuilder');
  assert.match(rt.lastUi().html, /data-initial-tab="invoice"/);
  assert.equal(rt.state.alerts.length, 0, 'no detour alert before the sidebar');
  rt.call('showSidebar', 'nonsense');
  assert.match(rt.lastUi().html, /data-initial-tab="import"/);
  rt.call('showSettings');
  assert.equal(rt.lastUi().type, 'modal');
  assert.equal(rt.lastUi().title, 'Calcuvoice Settings');
  rt.call('showAbout');
  assert.match(rt.state.alerts.at(-1).prompt, /Calcuvoice v1\.1\.0/);
  assert.deepEqual(rt.sheetNames().length, 1, 'opening menus creates no sheets');
});

test('setup creates the three sheets, never erases a second time, and refuses a foreign sheet of the same name', () => {
  const rt = newRuntime();
  const first = call(rt, 'setupCalcuvoiceSheets');
  assert.deepEqual([first.success, first.created], [true, ['Timesheet', 'Rates', 'Invoices']]);
  assert.deepEqual(rt.values('Timesheet')[0], ['Date', 'Start Time', 'End Time', 'Raw Duration (hrs)', 'Billed Duration (hrs)', 'Client', 'Project', 'Description', 'Rate Override', 'Rate Applied', 'Amount', 'Rate Source', 'Billable', 'Invoiced', 'Invoice #', 'Calendar Event ID']);
  assert.deepEqual(rt.values('Rates')[0], ['Scope', 'Name', 'Hourly Rate', 'Currency', 'Effective From', 'Notes']);
  assert.deepEqual(rt.values('Invoices')[0].slice(0, 3), ['Invoice #', 'Client Name', 'Client Email']);
  assert.ok(rt.values('Invoices')[0].includes('Due Date') && rt.values('Invoices')[0].includes('Sent Date'));
  assert.equal(rt.values('Rates').length, 1, 'no example rates: a sample rate is a number waiting to be invoiced');

  // Data, rates and invoices survive another run of Set Up Sheets.
  call(rt, 'saveSettings', { defaultHourlyRate: 90 });
  call(rt, 'addTimesheetEntry', { date: '2024-06-14', hours: '1', project: 'Keep me' });
  rt.setValues('Rates', [['Scope', 'Name', 'Hourly Rate', 'Currency', 'Effective From', 'Notes'], ['Project', 'Keep me', 120, 'NGN', '', 'x']]);
  const again = call(rt, 'setupCalcuvoiceSheets');
  assert.deepEqual([again.success, again.created], [true, []]);
  assert.match(again.message, /nothing was erased/);
  assert.equal(sheetRows(rt, 'Timesheet').length, 1);
  assert.equal(rt.values('Rates')[1][1], 'Keep me');
  assert.match(rt.state.alerts.at(-1) ? 'alert shown' : '', /alert shown|^$/);

  // A sheet that already has the name but is not a Calcuvoice sheet is left alone.
  const foreign = newRuntime({ spreadsheet: { name: 'Mine', sheets: { Timesheet: [['Employee', 'Week'], ['Ann', 24]] } } });
  const refused = call(foreign, 'setupCalcuvoiceSheets');
  assert.equal(refused.success, false);
  assert.match(refused.error, /does not look like a Calcuvoice timesheet/);
  assert.deepEqual(foreign.values('Timesheet'), [['Employee', 'Week'], ['Ann', 24]]);
  assert.equal(call(foreign, 'importCalendarEvents', { startDate: '2024-06-13', endDate: '2024-06-13' }).success, false);
  assert.equal(foreign.sheetNames().includes('Rates'), false);
});

test('settings: sensible defaults, validation with nothing saved on error, per-spreadsheet storage', () => {
  const rt = newRuntime();
  const defaults = call(rt, 'getSettings');
  assert.equal(defaults.defaultHourlyRate, null, 'no invented default rate');
  assert.equal(defaults.currencyCode, 'NGN');
  assert.equal(defaults.nextInvoiceLabel, 'INV-0001');
  assert.equal(defaults.dueDays, 30);
  assert.equal(defaults.companyEmail, 'me@studio.example');
  assert.equal(defaults.taxDescription, 'No tax');

  const saved = call(rt, 'saveSettings', {
    defaultHourlyRate: '75', currencyCode: 'EUR', invoicePrefix: 'SN', nextInvoiceNumber: '42', dueDays: '14', paymentTerms: 'Net 14',
    companyName: 'Studio North', companyEmail: 'billing@studio.example', companyAddress: '1 Main St\nSpringfield', calendarId: 'primary',
    keywords: ['Acme', 'Globex', 'acme'],
    tax: { presetId: 'ng-vat', enabled: true, label: 'VAT', rate: 7.5, appliesTo: 'invoice' },
    rounding: { roundToMinutes: 15, minimumMinutes: 30 },
  });
  assert.equal(saved.success, true);
  assert.deepEqual([saved.settings.currencyCode, saved.settings.nextInvoiceLabel, saved.settings.dueDays, saved.settings.taxDescription], ['EUR', 'SN-0042', 14, 'VAT 7.5%']);
  assert.deepEqual(saved.settings.keywords, ['Acme', 'Globex']);
  assert.equal(saved.settings.roundingDescription, 'durations rounded to the nearest 15 minutes; minimum 30 minutes billed per entry');
  assert.equal(rt.state.properties.document.get('CV_LAST_INVOICE_NUM'), '41');

  const bad = [
    [{ defaultHourlyRate: '-5' }, /Default Hourly Rate/],
    [{ invoicePrefix: '-X' }, /prefix/],
    [{ nextInvoiceNumber: '0' }, /next invoice number/],
    [{ dueDays: '400' }, /0 to 365/],
    [{ companyEmail: 'billing@' }, /email address is not valid/],
    [{ tax: { presetId: 'ng-vat', rate: 120 } }, /between 0 and 100/],
    [{ tax: { presetId: 'us-sales' } }, /no fixed rate/],
    [{ rounding: { roundToMinutes: 7, minimumMinutes: 0 } }, /Rounding increment/],
    [{ currencyCode: 'EUR', keywords: Array.from({ length: 51 }, (_, i) => `k${i}`) }, /at most 50 keywords/],
  ];
  for (const [change, message] of bad) {
    const result = call(rt, 'saveSettings', change);
    assert.equal(result.success, false, JSON.stringify(change));
    assert.match(result.error, message);
  }
  assert.equal(call(rt, 'getSettings').currencyCode, 'EUR', 'failed saves change nothing');
  assert.equal(call(rt, 'getSettings').dueDays, 14);
  call(rt, 'saveSettings', { companyName: 'Studio South' });
  assert.equal(call(rt, 'getSettings').defaultHourlyRate, 75, 'fields left out keep their value');
  assert.equal(call(rt, 'getSettings').taxDescription, 'VAT 7.5%');
});

test('calendar import: timed events in the date range become timesheet rows in the spreadsheet time zone', () => {
  const rt = newRuntime();
  call(rt, 'saveSettings', { defaultHourlyRate: 90 });
  const requests = installCalendar(rt, ACME_EVENTS);
  const result = call(rt, 'importCalendarEvents', { startDate: '2024-06-13', endDate: '2024-06-15', keywords: 'Acme', client: 'Acme Inc.' });

  // The whole of June 13-15 in New York, end day included.
  assert.deepEqual(requests, [{ calendar: 'me@studio.example', start: '2024-06-13T04:00:00.000Z', end: '2024-06-16T04:00:00.000Z' }]);
  assert.deepEqual(
    { ok: result.success, imported: result.eventsImported, raw: result.rawHours, allDay: result.allDay, declined: result.declined, tooLong: result.tooLong, notMatching: result.notMatching, duplicates: result.duplicates },
    { ok: true, imported: 3, raw: 4.333333, allDay: 1, declined: 1, tooLong: 1, notMatching: 1, duplicates: 0 }
  );
  assert.match(result.message, /^Imported 3 events \(2024-06-13 to 2024-06-15\)\. Skipped: 1 all-day, 1 declined, 1 longer than 24 hours, 1 not matching the keywords\.$/);
  const rows = sheetRows(rt, 'Timesheet');
  assert.deepEqual(rows.map(r => [iso(r.Date), r.Project, r.Description, r.Client]), [
    ['2024-06-14T04:00:00.000Z', 'Acme', 'Acme design review', 'Acme Inc.'],
    ['2024-06-14T04:00:00.000Z', 'Acme', 'Acme <b>deploy</b>', 'Acme Inc.'],
    ['2024-06-15T04:00:00.000Z', 'Acme', 'Weekly planning', 'Acme Inc.'],
  ]);
  // 23:00 to 01:30 crosses midnight: 2.5 hours, dated on the day it started.
  assert.deepEqual(rows.map(r => [r['Start Time'], r['End Time'], r['Raw Duration (hrs)'], r['Billed Duration (hrs)']]), [['09:00', '10:30', 1.5, 1.5], ['23:00', '01:30', 2.5, 2.5], ['10:00', '10:20', 0.333333, 0.333333]]);
  assert.ok(rows.every(r => r.Billable === true && r.Invoiced === false && r['Calendar Event ID']));
  assert.ok(rows.every(r => r['Rate Applied'] === '' && r.Amount === ''), 'the rate is resolved when the invoice is built, not guessed at import');
  assert.ok(rt.values('Timesheet').length < 20, 'checkboxes sit on the new rows only: the sheet is not filled to row 1000');
});

test('calendar import: no keywords means every timed event, saved keywords are the default, and a rerun adds nothing', () => {
  const rt = newRuntime();
  call(rt, 'saveSettings', { keywords: 'Globex' });
  installCalendar(rt, [
    ...ACME_EVENTS.slice(0, 3),
    { id: 'standup', recurring: true, title: 'Standup', start: '2024-06-13T09:00:00-04:00', end: '2024-06-13T09:15:00-04:00' },
    { id: 'standup', recurring: true, title: 'Standup', start: '2024-06-14T09:00:00-04:00', end: '2024-06-14T09:15:00-04:00' },
  ]);
  const withSaved = call(rt, 'importCalendarEvents', { startDate: '2024-06-13', endDate: '2024-06-15' });
  assert.equal(withSaved.eventsImported, 0, 'the saved keyword Globex matches nothing');
  assert.equal(withSaved.notMatching, 5);

  const first = call(rt, 'importCalendarEvents', { startDate: '2024-06-13', endDate: '2024-06-15', keywords: '' });
  assert.equal(first.eventsImported, 5, 'an empty keyword field imports every timed event, titled by the event');
  assert.deepEqual(sheetRows(rt, 'Timesheet').map(r => r.Project).sort(), ['Acme <b>deploy</b>', 'Acme design review', 'Lunch with Sam', 'Standup', 'Standup']);
  const again = call(rt, 'importCalendarEvents', { startDate: '2024-06-12', endDate: '2024-06-16', keywords: [] });
  assert.deepEqual([again.eventsImported, again.duplicates], [0, 5]);
  assert.match(again.message, /Skipped: 5 already imported/);
  assert.equal(sheetRows(rt, 'Timesheet').length, 5);
});

test('calendar import: bad dates and an unknown calendar give friendly errors and change nothing', () => {
  const rt = newRuntime();
  installCalendar(rt, ACME_EVENTS);
  const run = config => call(rt, 'importCalendarEvents', config);
  assert.match(run({ startDate: '2024-06-15', endDate: '2024-06-13' }).error, /start date is after the end date/);
  assert.match(run({ startDate: '2024-02-30', endDate: '2024-03-02' }).error, /valid start date/);
  assert.match(run({ startDate: '2023-01-01', endDate: '2024-06-13' }).error, /one year or less/);
  assert.match(run({ startDate: '2024-06-13', endDate: '2024-06-13', calendarId: 'gone@group.calendar.google.com' }).error, /calendar was not found/);
  assert.deepEqual(rt.sheetNames(), ['Notes']);

  const menu = newRuntime();
  installCalendar(menu, ACME_EVENTS);
  menu.call('importCalendarEventsFromMenu');
  assert.match(menu.state.alerts.at(-1).prompt, /^Imported \d+ events? \(\d{4}-\d{2}-\d{2} to \d{4}-\d{2}-\d{2}\)\./);
  assert.match(menu.state.alerts.at(-1).prompt, /Open the sidebar/);
});

test('imported text is stored as text, and a Timesheet that fills the grid grows', () => {
  const rt = newRuntime();
  installCalendar(rt, [
    { id: 'evil', title: '=IMPORTXML("http://example.com","//a")', start: '2024-06-14T09:00:00-04:00', end: '2024-06-14T10:00:00-04:00' },
    { id: 'plus', title: '+1 555 0100', description: '@mention', start: '2024-06-14T11:00:00-04:00', end: '2024-06-14T12:00:00-04:00' },
  ]);
  call(rt, 'saveSettings', { keywords: [] });
  assert.equal(call(rt, 'importCalendarEvents', { startDate: '2024-06-14', endDate: '2024-06-14', keywords: '', client: '=1+1' }).eventsImported, 2);
  assert.deepEqual(sheetRows(rt, 'Timesheet').map(r => [r.Project, r.Description, r.Client]), [['=IMPORTXML("http://example.com","//a")', '', '=1+1'], ['+1 555 0100', '@mention', '=1+1']]);
  assert.ok(!rt.formulas('Timesheet').some(f => String(f.formula ?? f).startsWith('=') && f.row > 1), 'no live formulas from event data');

  // Fill all 1,000 rows of the grid, then import more.
  const big = newRuntime();
  call(big, 'setupCalcuvoiceSheets');
  const sheet = big.values('Timesheet');
  const filled = [sheet[0]];
  for (let i = 0; i < 999; i++) filled.push(['2024-06-01', '', '', 1, 1, 'C', 'P', 'd', '', '', '', '', true, false, '', `old-${i}`]);
  big.setValues('Timesheet', filled);
  installCalendar(big, [{ id: 'late', title: 'Late', start: '2024-06-14T09:00:00-04:00', end: '2024-06-14T10:00:00-04:00' }]);
  assert.equal(call(big, 'importCalendarEvents', { startDate: '2024-06-14', endDate: '2024-06-14', keywords: '' }).eventsImported, 1);
  assert.equal(big.values('Timesheet').length, 1001);
  assert.equal(big.values('Timesheet')[1000][6], 'Late');
});

test('rounding and rates: increments, minimum, precedence, effective dates, currency check, unpriced entries', () => {
  const rt = newRuntime();
  call(rt, 'setupCalcuvoiceSheets');
  call(rt, 'saveSettings', { currencyCode: 'USD', rounding: { roundToMinutes: 15, minimumMinutes: 30 } });
  installCalendar(rt, [
    { id: 'a', title: 'Acme call', start: '2024-06-14T09:00:00-04:00', end: '2024-06-14T09:08:00-04:00' }, // 8 min: rounds to 15, raised to 30
    { id: 'b', title: 'Acme work', start: '2024-06-14T10:00:00-04:00', end: '2024-06-14T11:20:00-04:00' }, // 80 min: rounds to 75
  ]);
  const imported = call(rt, 'importCalendarEvents', { startDate: '2024-06-14', endDate: '2024-06-14', keywords: 'Acme', client: 'Acme Inc.' });
  assert.deepEqual([imported.rawHours, imported.billedHours], [1.466666, 1.75]);
  assert.match(imported.roundingDescription, /nearest 15 minutes; minimum 30 minutes/);
  const rows = sheetRows(rt, 'Timesheet');
  assert.deepEqual(rows.map(r => [r['Raw Duration (hrs)'], r['Billed Duration (hrs)']]), [[0.133333, 0.5], [1.333333, 1.25]]);

  // Nothing is priced until a rule applies: no default rate, no Rates rows.
  const unpriced = call(rt, 'getTimesheetData', {});
  assert.deepEqual(unpriced.data.map(e => [e.rate, e.amount]), [[null, null], [null, null]]);
  assert.equal(unpriced.summary.unbillableEntries, 2);
  assert.match(unpriced.data[0].rateError, /No billing rate applies to this entry/);
  assert.match(call(rt, 'buildInvoicePreview', { clientName: 'Acme' }).error, /2 of the 2 matching entries have no billing rate, so no invoice was created/);

  // Rates sheet: project beats client, a dated rule applies from its date, a row override beats both.
  rt.setValues('Rates', [
    ['Scope', 'Name', 'Hourly Rate', 'Currency', 'Effective From', 'Notes'],
    ['Client', 'Acme Inc.', 100, 'USD', '', ''],
    ['Project', 'Acme', 120, 'USD', '2024-06-01', 'Acme day rate'],
    ['Project', 'Acme', 150, 'USD', '2024-07-01', 'Raised in July'],
  ]);
  const priced = call(rt, 'getTimesheetData', {});
  assert.deepEqual(priced.data.map(e => [e.rate, e.amount]), [[120, 150], [120, 60]]);
  assert.match(priced.data[1].rateSource, /Project rate — "Acme" — \$120\.00\/hr \(Rates row 3\), effective from 2024-06-01 — Acme day rate/);
  assert.equal(priced.summary.billableAmount, 210);
  const hand = call(rt, 'addTimesheetEntry', { date: '2024-06-14', hours: '2', project: 'Acme', rateOverride: '200' });
  assert.equal(hand.success, true);
  assert.equal(call(rt, 'getTimesheetData', {}).data[0].amount, 400, 'a Rate Override on the row wins');
  call(rt, 'addTimesheetEntry', { date: '2024-07-02', hours: '1', client: '', project: 'Acme' });
  assert.equal(call(rt, 'getTimesheetData', { startDate: '2024-07-01' }).data[0].rate, 150, 'the July rule applies from July');

  // A rate quoted in another currency is refused instead of silently converted.
  rt.setValues('Rates', [['Scope', 'Name', 'Hourly Rate', 'Currency', 'Effective From', 'Notes'], ['Project', 'Globex', 80, 'EUR', '', '']]);
  call(rt, 'addTimesheetEntry', { date: '2024-06-14', hours: '1', project: 'Globex' });
  const globex = call(rt, 'getTimesheetData', { project: 'Globex' }).data[0];
  assert.equal(globex.rate, null);
  assert.match(globex.rateError, /quoted in EUR, but this document bills in USD/);
});

test('rates sheet: saving is all-or-nothing, unreadable rows are kept, text is stored as text', () => {
  const rt = newRuntime();
  call(rt, 'setupCalcuvoiceSheets');
  rt.setValues('Rates', [
    ['Scope', 'Name', 'Hourly Rate', 'Currency', 'Effective From', 'Notes'],
    ['Project', 'Old', 50, 'NGN', '', ''],
    ['Team', 'Typo scope', 99, 'NGN', '', 'kept as it is'],
  ]);
  const config = call(rt, 'getBillingConfig');
  assert.deepEqual(config.rates.map(r => r.name), ['Old']);
  assert.equal(config.rateProblems.length, 1);
  assert.match(config.rateProblems[0].reason, /Scope must be "Client" or "Project"/);

  const rejected = call(rt, 'saveBillingRates', [{ scope: 'Client', name: 'Acme', rate: '0', currencyCode: 'NGN' }, { scope: 'Project', name: '', rate: '5', currencyCode: 'NGN' }]);
  assert.equal(rejected.success, false);
  assert.equal(rejected.rowErrors.length, 2);
  assert.equal(rt.values('Rates')[1][1], 'Old', 'nothing was written');

  const saved = call(rt, 'saveBillingRates', [
    { scope: 'Client', name: '=HYPERLINK("http://example.com","x")', rate: '75.5', currencyCode: 'NGN', effectiveFrom: '2024-01-01', notes: '+note' },
    { scope: 'project', name: '2024', rate: '60', currencyCode: 'NGN' },
  ]);
  assert.deepEqual([saved.success, saved.saved, saved.kept], [true, 2, 1]);
  const rates = rt.values('Rates');
  assert.deepEqual(rates.slice(1).map(r => [r[0], r[1], r[2]]), [['Client', '=HYPERLINK("http://example.com","x")', 75.5], ['Project', '2024', 60], ['Team', 'Typo scope', 99]]);
  assert.ok(!rt.formulas('Rates').some(f => String(f.formula ?? '').startsWith('=HYPER')), 'the name is text, not a formula');
});

test('timesheet data reaches the sidebar as plain values: hand-typed rows, version 1.0 sheets, time zones', () => {
  for (const timeZone of ['Asia/Tokyo', 'Pacific/Honolulu']) {
    const rt = newRuntime({
      timeZone,
      spreadsheet: {
        name: 'Old',
        sheets: {
          Timesheet: [
            ['Date', 'Start Time', 'End Time', 'Duration (hrs)', 'Project', 'Description', 'Rate ($/hr)', 'Amount', 'Billable', 'Invoiced', 'Invoice #'],
            ['2024-06-15', '', '', "'1:30", 'Acme', 'Typed by hand', 100, '', '', '', ''],
            ['2024-06-16', '', '', 2, 'Acme', 'Non-billable', 100, 200, false, false, ''],
            ['2024-06-17', '', '', 1, 'Globex', 'Billed', 60, 60, true, true, 'INV-0001'],
            ['2024-06-18', '', '', '', 'Nothing', 'No duration', 60, '', true, false, ''],
          ],
        },
      },
    });
    call(rt, 'saveSettings', { currencyCode: 'USD', defaultHourlyRate: 40 });
    const all = call(rt, 'getTimesheetData', {});
    assert.notEqual(all, null, 'no Date objects reach google.script.run');
    assert.deepEqual(all.data.map(e => [e.date, e.rawHours, e.amount, e.billable, e.invoiced]), [
      ['2024-06-18', null, null, true, false],
      ['2024-06-17', 1, 60, true, true],
      ['2024-06-16', 2, 200, false, false],
      ['2024-06-15', 1.5, 150, true, false],
    ]);
    assert.match(all.data[0].rateError, /no usable duration/);
    assert.equal(all.data[2].rate, 100, 'a version 1.0 "Rate ($/hr)" value stays the rate of its row');
    assert.equal(all.data[3].amount, 150, 'text hours 1:30 are understood');
    assert.deepEqual(all.summary.unbillableEntries, 1);
    assert.deepEqual(call(rt, 'getTimesheetData', { startDate: '2024-06-15', endDate: '2024-06-15' }).data.map(e => e.description), ['Typed by hand'], `${timeZone}: the end date is included`);
    assert.deepEqual(call(rt, 'getTimesheetData', { billableOnly: true, uninvoicedOnly: true, project: 'acm' }).data.map(e => e.description), ['Typed by hand']);
    // The version 1.0 sheet keeps its data and gains the new columns at the right.
    const headers = rt.values('Timesheet')[0];
    assert.deepEqual(headers.slice(0, 11), ['Date', 'Start Time', 'End Time', 'Duration (hrs)', 'Project', 'Description', 'Rate ($/hr)', 'Amount', 'Billable', 'Invoiced', 'Invoice #']);
    for (const added of ['Raw Duration (hrs)', 'Billed Duration (hrs)', 'Client', 'Rate Override', 'Rate Applied', 'Rate Source', 'Calendar Event ID']) assert.ok(headers.includes(added), added);
    assert.equal(rt.values('Timesheet')[1][4], 'Acme');
  }
});

test('manual entries: times across midnight, hours as h:mm, rounding, and validation', () => {
  const rt = newRuntime();
  call(rt, 'saveSettings', { defaultHourlyRate: 50 });
  const night = call(rt, 'addTimesheetEntry', { date: '2024-06-14', startTime: '22:00', endTime: '01:30', client: 'Globex', project: 'Globex', description: 'Migration', rateOverride: '80', billable: true });
  assert.equal(night.success, true);
  const short = call(rt, 'addTimesheetEntry', { date: '2024-06-15', hours: '1:45', project: 'Globex' });
  assert.equal(short.success, true);
  const rows = sheetRows(rt, 'Timesheet');
  assert.equal(iso(rows[0].Date), '2024-06-14T04:00:00.000Z');
  assert.deepEqual([rows[0]['Start Time'], rows[0]['End Time'], rows[0]['Raw Duration (hrs)'], rows[0]['Rate Override']], ['22:00', '01:30', 3.5, 80]);
  assert.deepEqual([rows[1]['Raw Duration (hrs)'], rows[1]['Rate Override']], [1.75, '']);
  const data = call(rt, 'getTimesheetData', {}).data;
  assert.deepEqual(data.map(e => e.amount).sort((a, b) => a - b), [87.5, 280]);

  const invalid = [
    [{ date: '2024-06-14', hours: '2' }, /project name/],
    [{ date: '2024-06-14', startTime: '09:00', project: 'X' }, /both a start and an end time/],
    [{ date: '2024-06-14', startTime: '09:00', endTime: '09:00', project: 'X' }, /different from the start time/],
    [{ date: '2024-06-14', hours: '25', project: 'X' }, /at most 24 hours/],
    [{ date: '2024-06-14', hours: 'two', project: 'X' }, /hours worked/],
    [{ date: '14/06/2024', hours: '1', project: 'X' }, /valid date/],
    [{ date: '2024-06-14', hours: '1', project: 'X', rateOverride: '-3' }, /hourly rate/],
    [{ date: '2024-06-14', startTime: '9am', endTime: '10:00', project: 'X' }, /HH:MM/],
  ];
  for (const [entry, message] of invalid) {
    const result = call(rt, 'addTimesheetEntry', entry);
    assert.equal(result.success, false, JSON.stringify(entry));
    assert.match(result.error, message);
  }
  assert.equal(sheetRows(rt, 'Timesheet').length, 2, 'invalid entries write nothing');
});

test('editing from the sidebar: change, toggle billable, delete; stale rows and invoiced entries are protected', () => {
  const rt = acmeRuntime();
  const [first, second] = call(rt, 'getTimesheetData', {}).data.slice().reverse();
  const expected = e => ({ date: e.date, project: e.project, hours: e.rawHours });

  assert.equal(call(rt, 'setEntryBillable', first.row, false, expected(first)).success, true);
  assert.equal(sheetRows(rt, 'Timesheet')[0].Billable, false);
  const edited = call(rt, 'updateTimesheetEntry', first.row, { date: '2024-06-14', startTime: '09:00', endTime: '11:00', client: 'Acme Inc.', project: 'Website', description: 'Longer', rateOverride: '150', billable: true }, expected(first));
  assert.equal(edited.success, true);
  const after = sheetRows(rt, 'Timesheet')[0];
  assert.deepEqual([after['Raw Duration (hrs)'], after['Billed Duration (hrs)'], after['Rate Override'], after.Billable, after.Description], [2, 2, 150, true, 'Longer']);
  assert.equal(after['Rate Applied'], '', 'columns the edit does not own are untouched');

  // The row changed in the sheet since the list was loaded.
  rt.setValues('Timesheet', rt.values('Timesheet').map((r, i) => (i === 2 ? r.map((c, j) => (j === 6 ? 'Moved project' : c)) : r)));
  const stale = call(rt, 'deleteTimesheetEntry', second.row, expected(second));
  assert.equal(stale.success, false);
  assert.match(stale.error, /changed in the sheet since the list was loaded/);
  assert.match(call(rt, 'setEntryBillable', 99, false).error, /no longer exists/);
  assert.match(call(rt, 'deleteTimesheetEntry', 1).error, /not a timesheet data row/);

  // Invoiced entries cannot be changed or deleted from the sidebar.
  call(rt, 'saveSettings', { defaultHourlyRate: 100 });
  const invoice = call(rt, 'generateInvoice', { ...INVOICE });
  assert.equal(invoice.success, true);
  const invoiced = call(rt, 'getTimesheetData', {}).data[0];
  for (const result of [call(rt, 'deleteTimesheetEntry', invoiced.row), call(rt, 'setEntryBillable', invoiced.row, false), call(rt, 'updateTimesheetEntry', invoiced.row, { date: '2024-06-14', hours: '1', project: 'X' })]) {
    assert.equal(result.success, false);
    assert.match(result.error, /is on invoice INV-0001 and cannot be changed here/);
  }
  const fresh = acmeRuntime();
  const row = call(fresh, 'getTimesheetData', {}).data[0];
  assert.equal(call(fresh, 'deleteTimesheetEntry', row.row, expected(row)).success, true);
  assert.equal(sheetRows(fresh, 'Timesheet').length, 1);
});

test('invoice money: exact minutes x rate rounded to the cent, tax rounded once, line tax, zero-decimal currencies', () => {
  const rt = newRuntime();
  call(rt, 'setupCalcuvoiceSheets');
  call(rt, 'saveSettings', { currencyCode: 'USD', defaultHourlyRate: 90, tax: { presetId: 'custom', enabled: true, label: 'Sales tax', rate: 8.25, appliesTo: 'invoice' } });
  call(rt, 'addTimesheetEntry', { date: '2024-06-14', hours: '0:20', project: 'A' }); // 20 min at 90/h = 30.00
  call(rt, 'addTimesheetEntry', { date: '2024-06-14', hours: '0:07', project: 'B', rateOverride: '100' }); // 11.67
  call(rt, 'addTimesheetEntry', { date: '2024-06-14', hours: '0:37', project: 'C', rateOverride: '95' }); // 58.58
  let preview = call(rt, 'buildInvoicePreview', { clientName: 'X' });
  assert.deepEqual(preview.entries.map(e => e.amount).sort((a, b) => a - b), [11.67, 30, 58.58]);
  assert.deepEqual([preview.subtotal, preview.taxAmount, preview.total], [100.25, 8.27, 108.52]);
  assert.deepEqual([preview.subtotalDisplay, preview.taxAmountDisplay, preview.totalDisplay], ['$100.25', '$8.27', '$108.52']);

  call(rt, 'saveSettings', { tax: { presetId: 'custom', enabled: true, label: 'GST', rate: 10, appliesTo: 'line' } });
  preview = call(rt, 'buildInvoicePreview', { clientName: 'X' });
  assert.equal(preview.taxAmount, 10.03, 'tax is rounded per line (3.00 + 1.17 + 5.86), then added');
  assert.equal(preview.total, 110.28);

  call(rt, 'saveSettings', { currencyCode: 'JPY', tax: { presetId: 'none' } });
  call(rt, 'setupCalcuvoiceSheets');
  assert.equal(call(rt, 'getTimesheetData', {}).currency.decimals, 0);
  assert.match(call(rt, 'getTimesheetData', {}).summary.billableAmountDisplay, /^¥/);
});

test('generateInvoice creates the document, logs the invoice and marks exactly the invoiced entries', () => {
  const rt = acmeRuntime();
  const docs = recordDocs(rt);
  call(rt, 'addTimesheetEntry', { date: '2024-06-16', hours: '1', client: 'Other', project: 'Other work', billable: false });
  call(rt, 'addTimesheetEntry', { date: '2024-08-01', hours: '1', client: 'Acme Inc.', project: 'Later work' });

  // Whatever the preview showed is what must be created; a changed timesheet creates nothing.
  const preview = call(rt, 'buildInvoicePreview', INVOICE);
  assert.deepEqual([preview.success, preview.entries.length, preview.subtotal, preview.total], [true, 2, 350, 350]);
  call(rt, 'addTimesheetEntry', { date: '2024-06-20', hours: '1', client: 'Acme Inc.', project: 'Website' });
  const stale = call(rt, 'generateInvoice', { ...INVOICE, expectedTotal: preview.total, expectedEntries: preview.entries.length });
  assert.equal(stale.success, false);
  assert.match(stale.error, /changed since the preview \(it now has 3 entries totalling/);
  assert.equal(docs.length, 0, 'no document created for a stale preview');
  assert.equal(rt.state.properties.document.get('CV_LAST_INVOICE_NUM') ?? '0', '0');

  const result = call(rt, 'generateInvoice', { ...INVOICE, expectedTotal: 450, expectedEntries: 3, notes: 'Pay by transfer' });
  assert.equal(result.success, true);
  assert.deepEqual([result.invoiceNumber, result.subtotal, result.totalAmount, result.entriesCount, result.entriesMarked, result.dueDate], ['INV-0001', 450, 450, 3, 3, '2099-01-31']);
  assert.match(result.documentUrl, /^https:\/\/docs\.google\.com\/document\/d\/.+\/edit$/);
  assert.equal(result.pdfGenerated, true);
  assert.equal(docs[0].name, 'Invoice INV-0001 - Acme Inc.');
  assert.equal(docs[0].saved, true);

  const log = sheetRows(rt, 'Invoices');
  assert.equal(log.length, 1);
  assert.deepEqual([log[0]['Invoice #'], log[0]['Client Name'], log[0]['Client Email'], log[0].Currency, log[0].Subtotal, log[0]['Tax Label'], log[0]['Tax Amount'], log[0]['Total Amount'], log[0]['Line Items'], log[0].Status, log[0]['Payment Date']],
    ['INV-0001', 'Acme Inc.', 'ap@acme.example', 'NGN', 450, 'No tax', 0, 450, 3, 'Generated', '']);
  assert.equal(iso(log[0]['Due Date']), '2099-01-31T05:00:00.000Z');
  assert.ok(log[0]['Document ID'] && log[0]['PDF File ID']);

  const rows = sheetRows(rt, 'Timesheet');
  assert.deepEqual(rows.map(r => [r.Project, r.Invoiced, r['Invoice #'], r.Amount]), [
    ['Website', true, 'INV-0001', 150], ['Website', true, 'INV-0001', 200], ['Other work', false, '', ''], ['Later work', false, '', ''], ['Website', true, 'INV-0001', 100],
  ]);
  assert.equal(rt.state.properties.document.get('CV_LAST_INVOICE_NUM'), '1');

  // Nothing left to invoice: no number is used up.
  const again = call(rt, 'generateInvoice', { ...INVOICE });
  assert.equal(again.success, false);
  assert.match(again.error, /No billable, uninvoiced entries/);
  assert.equal(rt.state.properties.document.get('CV_LAST_INVOICE_NUM'), '1');
});

test('invoices: validation, numbering that never repeats, and no unfinished document left behind', () => {
  const rt = acmeRuntime();
  assert.match(call(rt, 'generateInvoice', { ...INVOICE, clientName: '  ' }).error, /client name is required/);
  assert.match(call(rt, 'generateInvoice', { ...INVOICE, clientEmail: 'ap@' }).error, /client email address is not valid/);
  assert.match(call(rt, 'generateInvoice', { ...INVOICE, dueDate: '2001-01-01' }).error, /due date is before the invoice date/);
  assert.match(call(rt, 'generateInvoice', { ...INVOICE, dueDate: '31/01/2099' }).error, /valid due date/);

  // Creating the document fails half way: the half-written document is trashed, the number is not used.
  const original = rt.context.DocumentApp.create;
  let halfWritten = '';
  rt.context.DocumentApp.create = name => {
    const doc = original(name);
    halfWritten = doc.getId();
    const body = doc.getBody();
    body.appendParagraph = () => { throw new Error('Docs is unavailable'); };
    return { getId: () => doc.getId(), getBody: () => body, saveAndClose: () => {} };
  };
  const failed = call(rt, 'generateInvoice', { ...INVOICE });
  assert.equal(failed.success, false);
  assert.match(failed.error, /Failed to create the invoice document \(Docs is unavailable\)\. Nothing was marked as invoiced\./);
  assert.ok(halfWritten);
  assert.equal(rt.eval(`DriveApp.getFileById(${JSON.stringify(halfWritten)}).isTrashed()`), true, 'the unfinished document was moved to the bin');
  assert.ok(sheetRows(rt, 'Timesheet').every(r => r.Invoiced === false), 'nothing marked invoiced');
  assert.equal(sheetRows(rt, 'Invoices').length, 0);
  assert.equal(rt.state.properties.document.get('CV_LAST_INVOICE_NUM') ?? '0', '0', 'the number was not used up');
  rt.context.DocumentApp.create = original;

  // Numbers already in the Invoices sheet are never reissued, even if Settings goes back.
  const first = call(rt, 'generateInvoice', { ...INVOICE, endDate: '2024-06-14' });
  assert.equal(first.invoiceNumber, 'INV-0001');
  call(rt, 'saveSettings', { nextInvoiceNumber: '1' });
  const second = call(rt, 'generateInvoice', { ...INVOICE });
  assert.equal(second.invoiceNumber, 'INV-0002', 'INV-0001 already exists');
  call(rt, 'saveSettings', { invoicePrefix: 'SN', nextInvoiceNumber: '7' });
  call(rt, 'addTimesheetEntry', { date: '2024-06-21', hours: '1', client: 'Acme Inc.', project: 'Website' });
  assert.equal(call(rt, 'generateInvoice', { ...INVOICE }).invoiceNumber, 'SN-0007');
  assert.equal(call(rt, 'getSettings').nextInvoiceLabel, 'SN-0008');
});

test('the invoice document shows formatted dates, hours and money, the pricing rules and the service period', () => {
  const rt = acmeRuntime();
  call(rt, 'saveSettings', { currencyCode: 'EUR', tax: { presetId: 'de-ust', enabled: true, label: 'USt', rate: 19, appliesTo: 'invoice' }, rounding: { roundToMinutes: 15, minimumMinutes: 0 } });
  call(rt, 'addTimesheetEntry', { date: '2024-06-16', startTime: '10:00', endTime: '10:20', client: 'Acme Inc.', project: 'Website', description: 'Quick fix' });
  const docs = recordDocs(rt);
  const result = call(rt, 'generateInvoice', { ...INVOICE, clientAddress: '5 Rue Cler\nParis', notes: 'Thank you' });
  assert.equal(result.success, true);
  const doc = docs[0];
  assert.equal(doc.paragraphs[0], 'INVOICE INV-0001');
  for (const line of ['Studio North', 'billing@studio.example', 'Due Date: 2099-01-31', 'Currency: EUR — Euro', 'Service period: 2024-06-14 to 2024-06-16', 'Bill To:', 'Acme Inc.', 'How this invoice was priced',
    'Time rounding: durations rounded to the nearest 15 minutes', 'Tax: USt 19% (applied per invoice)', 'Payment Terms:', 'Net 14', 'Notes:', 'Thank you']) {
    assert.ok(doc.paragraphs.some(p => p.includes(line)), `paragraph: ${line}`);
  }
  assert.ok(doc.paragraphs.some(p => /^Invoice Date: \d{4}-\d{2}-\d{2}$/.test(p)));
  assert.deepEqual(doc.tables[0][0], ['Date', 'Project', 'Description', 'Hours', 'Rate', 'Amount']);
  const lines = doc.tables[0].slice(1, 4);
  assert.deepEqual(lines[0], ['2024-06-14', 'Website', 'Design review', '1.50', '€100.00', '€150.00']);
  assert.deepEqual(lines[2], ['2024-06-16', 'Website', 'Quick fix', '0.33 → 0.25', '€100.00', '€25.00'], 'rounded time shows raw and billed hours');
  const totals = doc.tables[0].slice(4).map(r => r.slice(-2));
  assert.deepEqual(totals, [['Subtotal:', '€375.00'], ['USt 19%:', '€71.25'], ['Total:', '€446.25']]);
  assert.ok(doc.saved);
});

test('emailInvoice sends the PDF with MailApp (not GmailApp) and marks the invoice Sent; bad input sends nothing', () => {
  const rt = acmeRuntime();
  const generated = call(rt, 'generateInvoice', { ...INVOICE });
  assert.equal(generated.success, true);
  const defaults = call(rt, 'getInvoiceEmailDefaults', 'INV-0001');
  assert.deepEqual([defaults.to, defaults.subject], ['ap@acme.example', 'Invoice INV-0001 from Studio North']);
  assert.match(defaults.message, /Amount due: ₦350\.00, due 2099-01-31\.\nPayment terms: Net 14\./);

  for (const [number, to, message] of [['INV-0001', 'ap@', /valid recipient/], ['INV-0001', '', /valid recipient/], ['INV-0099', 'ap@acme.example', /was not found/]]) {
    const result = call(rt, 'emailInvoice', number, to);
    assert.equal(result.success, false);
    assert.match(result.error, message);
  }
  assert.equal(rt.state.emails.length, 0);

  const sent = call(rt, 'emailInvoice', 'INV-0001', 'ap@acme.example, boss@acme.example');
  assert.equal(sent.success, true);
  assert.deepEqual([sent.statusRecorded, sent.message], [true, 'Invoice INV-0001 emailed to ap@acme.example, boss@acme.example']);
  assert.equal(rt.state.emails.length, 1);
  const email = rt.state.emails[0];
  assert.equal(email.service, 'MailApp');
  assert.deepEqual([email.to, email.subject, email.name, email.replyTo], ['ap@acme.example,boss@acme.example', 'Invoice INV-0001 from Studio North', 'Studio North', 'billing@studio.example']);
  assert.match(email.body, /Please find invoice INV-0001 attached/);
  assert.equal(email.attachments, 1, 'one PDF attachment');
  const log = sheetRows(rt, 'Invoices')[0];
  assert.equal(log.Status, 'Sent');
  assert.ok(log['Sent Date']);

  const custom = call(rt, 'emailInvoice', 'INV-0001', 'me@studio.example', 'Custom subject', 'Custom text');
  assert.equal(custom.success, true);
  assert.deepEqual([rt.state.emails[1].subject, rt.state.emails[1].body], ['Custom subject', 'Custom text']);

  const noQuota = acmeRuntime({ mailQuota: 0 });
  call(noQuota, 'generateInvoice', { ...INVOICE });
  const limited = call(noQuota, 'emailInvoice', 'INV-0001', 'ap@acme.example');
  assert.equal(limited.success, false);
  assert.match(limited.error, /daily email quota is used up/);
  assert.equal(noQuota.state.emails.length, 0);
});

test('the PDF that is emailed reflects edits made to the invoice document afterwards', () => {
  const rt = acmeRuntime();
  call(rt, 'generateInvoice', { ...INVOICE });
  const record = sheetRows(rt, 'Invoices')[0];
  const exports = [];
  const original = rt.context.DriveApp.getFileById;
  rt.context.DriveApp.getFileById = id => {
    const file = original(id);
    if (id !== record['Document ID']) return file;
    return new Proxy(file, {
      get(target, prop) {
        if (prop === 'getAs') return type => { exports.push(String(type)); return target.getAs(type); };
        const value = target[prop];
        return typeof value === 'function' ? value.bind(target) : value;
      },
    });
  };
  assert.equal(call(rt, 'emailInvoice', 'INV-0001', 'ap@acme.example').success, true);
  assert.equal(exports.length, 0, 'unedited: the PDF created with the invoice is attached');

  // Edit the document later: its last-updated time moves past the PDF.
  const docFile = original(record['Document ID']);
  docFile.setContent && docFile.setContent('edited');
  rt.eval(`DriveApp.getFileById(${JSON.stringify(record['Document ID'])})`);
  const updatedLater = new Date(Date.now() + 60000);
  const patched = rt.context.DriveApp.getFileById;
  rt.context.DriveApp.getFileById = id => {
    const file = patched(id);
    return id === record['Document ID'] ? new Proxy(file, { get: (t, p) => (p === 'getLastUpdated' ? () => updatedLater : typeof t[p] === 'function' ? t[p].bind(t) : t[p]) }) : file;
  };
  assert.equal(call(rt, 'emailInvoice', 'INV-0001', 'ap@acme.example').success, true);
  assert.equal(exports.length, 1, 'edited: a fresh PDF is exported from the document');
  assert.equal(rt.state.emails.length, 2);
});

test('recent invoices: plain data, newest first, overdue flags; marking paid records the date', () => {
  const rt = acmeRuntime();
  assert.deepEqual(call(rt, 'getInvoiceRecords'), { success: true, invoices: [] });
  call(rt, 'generateInvoice', { ...INVOICE, endDate: '2024-06-14', dueDate: addToday(rt, 0) });
  call(rt, 'generateInvoice', { ...INVOICE, dueDate: addToday(rt, 30) });
  const list = call(rt, 'getInvoiceRecords');
  assert.equal(list.success, true);
  assert.deepEqual(list.invoices.map(i => [i.number, i.status, i.total, i.overdue]), [['INV-0002', 'Generated', 200, false], ['INV-0001', 'Generated', 150, false]]);
  assert.match(list.invoices[0].documentUrl, /^https:\/\/docs\.google\.com\/document\/d\//);

  // Move the first due date into the past: it is overdue until it is paid.
  const sheet = rt.values('Invoices');
  const dueColumn = sheet[0].indexOf('Due Date');
  sheet[1][dueColumn] = '2020-01-01';
  rt.setValues('Invoices', sheet);
  assert.equal(call(rt, 'getInvoiceRecords').invoices.find(i => i.number === 'INV-0001').overdue, true);

  assert.equal(call(rt, 'emailInvoice', 'INV-0001', 'ap@acme.example').success, true);
  assert.equal(call(rt, 'getInvoiceRecords').invoices.find(i => i.number === 'INV-0001').status, 'Sent');
  const paid = call(rt, 'updateInvoiceStatus', 'INV-0001', 'paid');
  assert.deepEqual([paid.success, paid.status, paid.paymentDate], [true, 'Paid', addToday(rt, 0)]);
  const after = call(rt, 'getInvoiceRecords').invoices.find(i => i.number === 'INV-0001');
  assert.deepEqual([after.status, after.paymentDate, after.overdue], ['Paid', addToday(rt, 0), false]);
  assert.equal(call(rt, 'updateInvoiceStatus', 'INV-0001', 'Paid', '2024-07-05').paymentDate, '2024-07-05');
  assert.equal(call(rt, 'updateInvoiceStatus', 'INV-0001', 'Sent').success, true);
  assert.equal(call(rt, 'getInvoiceRecords').invoices.find(i => i.number === 'INV-0001').paymentDate, '', 'any other status clears the payment date');
  assert.match(call(rt, 'updateInvoiceStatus', 'INV-0001', 'Done').error, /must be one of: Generated, Sent, Paid, Cancelled/);
  assert.match(call(rt, 'updateInvoiceStatus', 'INV-0009', 'Paid').error, /was not found/);
  assert.match(call(rt, 'updateInvoiceStatus', 'INV-0001', 'Paid', 'yesterday').error, /valid payment date/);

  // Reading the list never creates the sheet.
  const empty = newRuntime();
  assert.deepEqual(call(empty, 'getInvoiceRecords'), { success: true, invoices: [] });
  assert.equal(empty.sheetNames().includes('Invoices'), false);
});

function addToday(rt, days) {
  const today = rt.eval("Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd')");
  return new Date(Date.parse(today) + days * 86400000).toISOString().slice(0, 10);
}

test('project totals: hours, billable amounts, not-invoiced amounts and unpriced entries per project', () => {
  const rt = acmeRuntime();
  call(rt, 'addTimesheetEntry', { date: '2024-06-16', hours: '1', project: 'Other', rateOverride: '60' });
  call(rt, 'generateInvoice', { ...INVOICE, endDate: '2024-06-14' });
  const all = call(rt, 'getProjectAnalytics', {});
  assert.equal(all.success, true);
  assert.deepEqual(all.projects.map(p => [p.project, p.entries, p.billedHours, p.amount]), [['Other', 1, 1, 60], ['Website', 2, 3.5, 350]]);
  assert.equal(all.projects[1].averageRateDisplay, '₦100.00');
  assert.deepEqual(call(rt, 'getProjectAnalytics', { startDate: '2024-06-15', endDate: '2024-06-15' }).projects.map(p => [p.project, p.amount]), [['Website', 200]]);
  call(rt, 'saveSettings', { defaultHourlyRate: '' });
  assert.equal(call(rt, 'getProjectAnalytics', {}).projects.find(p => p.project === 'Website').unpriced, 2);
});

test('the sidebar context uses the spreadsheet date, and every function the pages call returns deliverable data', () => {
  const rt = acmeRuntime({ timeZone: 'Pacific/Kiritimati' });
  const today = rt.eval("Utilities.formatDate(new Date(), 'Pacific/Kiritimati', 'yyyy-MM-dd')");
  assert.deepEqual(call(rt, 'getSidebarContext'), { today, timeZone: 'Pacific/Kiritimati', dueDays: 30, paymentTerms: 'Net 14' });
  call(rt, 'generateInvoice', { ...INVOICE });
  installCalendar(rt, ACME_EVENTS);
  for (const [fn, ...args] of [['getSettings'], ['getBillingConfig'], ['getAvailableCalendars'], ['getTimesheetData', {}], ['getProjectAnalytics', {}], ['buildInvoicePreview', { clientName: 'X' }],
    ['getInvoiceRecords'], ['getInvoiceEmailDefaults', 'INV-0001'], ['importCalendarEvents', { startDate: '2024-06-13', endDate: '2024-06-15', keywords: '' }]]) {
    const result = call(rt, fn, ...args);
    assert.notEqual(result, null, `${fn} returns plain data (a Date or Apps Script object would arrive as null)`);
  }
  assert.deepEqual(rt.state.clientProblems ?? [], []);
});

test('the manifest asks for narrow scopes (MailApp, not Gmail) and a UTC time zone', () => {
  const manifest = JSON.parse(readFileSync(new URL('../src/appsscript.json', import.meta.url), 'utf8'));
  assert.equal(manifest.timeZone, 'Etc/UTC');
  assert.deepEqual([...manifest.oauthScopes].sort(), [
    'https://www.googleapis.com/auth/calendar',
    'https://www.googleapis.com/auth/documents',
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/script.container.ui',
    'https://www.googleapis.com/auth/script.send_mail',
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
    'https://www.googleapis.com/auth/userinfo.email',
  ]);
  for (const file of ['Code.gs', 'Rates.gs', 'Tax.gs', 'Rounding.gs', 'Currency.gs']) {
    assert.doesNotMatch(readFileSync(new URL(`../src/${file}`, import.meta.url), 'utf8'), /GmailApp|getScriptTimeZone\(\)\s*[,;)]\s*(?!.*fallback)(?<!\|\| )Session/);
  }
});

test('invoicing and editing keep formulas that the user typed in the timesheet', () => {
  const rt = acmeRuntime();
  const rows = rt.values('Timesheet');
  const description = rows[0].indexOf('Description');
  rows[1][description] = '=UPPER("typed formula")';
  rows[2][description] = '=LOWER("OTHER")';
  rt.setValues('Timesheet', rows);
  const formulasOf = () => rt.formulas('Timesheet').filter(f => f.formula).map(f => f.formula);
  assert.deepEqual(formulasOf(), ['=UPPER("typed formula")', '=LOWER("OTHER")']);

  const entry = call(rt, 'getTimesheetData', {}).data.find(e => e.date === '2024-06-15');
  assert.equal(call(rt, 'setEntryBillable', entry.row, true).success, true);
  assert.equal(call(rt, 'generateInvoice', { ...INVOICE, endDate: '2024-06-14' }).success, true);
  assert.deepEqual(formulasOf(), ['=UPPER("typed formula")', '=LOWER("OTHER")'], 'formulas in cells the run did not set survive');
});
