// Browser test of Calcuvoice's main flows with real data (the generic ui.test.mjs only sees an
// empty spreadsheet and a calendar without events): import calendar events with rounding, review
// and edit the timesheet, add time that crosses midnight, preview, generate and email an invoice,
// mark it paid, read the project totals and change the Settings. google.script.run is wired to the
// real server code running in tools/gas-mock; CalendarApp is replaced by a fake with a few events.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright, bridgeScript } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();

const EVENTS = [
  { id: 'evt-review', title: 'Acme design review', start: '2024-06-14T09:00:00-04:00', end: '2024-06-14T10:30:00-04:00' },
  { id: 'evt-deploy', title: 'Acme <b>deploy</b> & checks', start: '2024-06-14T23:00:00-04:00', end: '2024-06-15T01:30:00-04:00' },
  { id: 'evt-lunch', title: 'Lunch with Sam', start: '2024-06-14T12:00:00-04:00', end: '2024-06-14T13:00:00-04:00' },
  { id: 'evt-offsite', title: 'Acme offsite', start: '2024-06-13T00:00:00-04:00', end: '2024-06-14T00:00:00-04:00', allDay: true },
  { id: 'evt-planning', title: 'Acme planning', start: '2024-06-15T10:00:00-04:00', end: '2024-06-15T10:08:00-04:00' },
];

function installCalendar(rt, events) {
  const toEvent = e => ({
    getId: () => e.id,
    getTitle: () => e.title,
    getDescription: () => '',
    getStartTime: () => new Date(e.start),
    getEndTime: () => new Date(e.end),
    isAllDayEvent: () => !!e.allDay,
    isRecurringEvent: () => false,
    getMyStatus: () => ({ toString: () => 'OWNER' }),
  });
  const calendar = {
    getId: () => 'me@studio.example',
    getName: () => 'Work',
    getEvents: (start, end) => events.filter(e => new Date(e.start) < end && new Date(e.end) > start).map(toEvent),
  };
  rt.context.CalendarApp = { getDefaultCalendar: () => calendar, getCalendarById: () => calendar, getAllCalendars: () => [calendar] };
}

/** Open an rt.state.ui entry in Chromium with google.script.run wired to the mock runtime. */
async function openUi(browser, rt, ui, viewport) {
  const page = await browser.newPage({ viewport });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => d.accept());
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      return JSON.stringify({ ok: false, error: e.message });
    }
  });
  await page.exposeBinding('__gasHost', async () => {});
  const bridge = `<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  return { page, errors };
}

const rowsOf = (rt, name) => {
  const [headers, ...rows] = rt.values(name);
  return rows.filter(row => row.some(cell => cell !== '' && cell !== false)).map(row => Object.fromEntries(headers.map((h, i) => [h, row[i]])));
};

test('import, edit, invoice, email and settings work in the browser with real data', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Freelance 2024', sheets: { Notes: [['Clients']] } },
    timeZone: 'America/New_York',
    user: { email: 'me@studio.example' },
  });
  rt.open('FULL');
  rt.callFromClient('setupCalcuvoiceSheets');
  assert.equal(rt.callFromClient('saveSettings', {
    companyName: 'Studio North', companyEmail: 'billing@studio.example', currencyCode: 'USD', defaultHourlyRate: 90, keywords: 'Acme', paymentTerms: 'Net 30',
    rounding: { roundToMinutes: 15, minimumMinutes: 30 },
    tax: { presetId: 'custom', enabled: true, label: 'Sales tax', rate: 10, appliesTo: 'invoice' },
  }).success, true);
  installCalendar(rt, EVENTS);
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), { width: 300, height: 1200 });
    const message = () => page.textContent('#status-message');
    const waitMessage = pattern => page.waitForFunction(p => new RegExp(p).test(document.querySelector('#status-message').textContent), pattern.source);

    // Import: the spreadsheet's date fills the range; the saved keyword is pre-filled.
    await page.waitForFunction(() => /Billing in USD/.test(document.querySelector('#context-note').textContent));
    assert.equal(await page.inputValue('#import-keywords'), 'Acme');
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth), true, 'no horizontal scrolling at 300 px');
    await page.fill('#import-start-date', '2024-06-13');
    await page.fill('#import-end-date', '2024-06-15');
    await page.fill('#import-client', 'Acme Inc.');
    await page.click('#import-btn');
    await waitMessage(/Imported 3 events/);
    assert.match(await message(), /Skipped: 1 all-day, 1 not matching the keywords/);
    assert.equal(await page.textContent('#events-imported'), '3');
    assert.equal(await page.textContent('#hours-imported'), '4.13');
    assert.equal(await page.textContent('#billed-imported'), '4.50');
    assert.equal(rowsOf(rt, 'Timesheet').length, 3);

    // Import again: nothing new.
    await page.click('#import-btn');
    await waitMessage(/Nothing was added\. Imported 0 events.*Skipped: 3 already imported/);
    assert.equal(rowsOf(rt, 'Timesheet').length, 3);

    // Timesheet: entries are escaped, priced and rounded.
    await page.click('#tab-timesheet');
    await page.waitForSelector('#timesheet-entries .entry');
    assert.equal(await page.locator('#timesheet-entries .entry').count(), 3);
    assert.equal(await page.locator('#timesheet-entries .entry b').count(), 0, 'event titles are not interpreted as HTML');
    assert.match(await page.textContent('#timesheet-entries'), /Acme/);
    assert.match(await page.textContent('#timesheet-entries'), /0\.13 h raw → 0\.50 h billed/);
    assert.equal(await page.textContent('#billable-amount'), '$405.00');

    // Make the short call non-billable, then edit the first entry.
    await page.locator('#timesheet-entries .entry', { hasText: 'Acme' }).first().locator('[data-action="billable"]').click();
    await page.waitForFunction(() => /Billable/.test(document.querySelector('#timesheet-entries').textContent));
    assert.equal(rowsOf(rt, 'Timesheet').filter(r => r.Billable === false).length, 1);
    await page.locator('#timesheet-entries .entry [data-action="edit"]').first().click();
    assert.equal(await page.inputValue('#entry-project'), 'Acme');
    await page.fill('#entry-rate', '120');
    await page.click('#entry-save-btn');
    await waitMessage(/Entry saved/);
    assert.ok(rowsOf(rt, 'Timesheet').some(r => r['Rate Override'] === 120));

    // Add time that finishes after midnight.
    await page.click('#add-entry-btn');
    await page.fill('#entry-date', '2024-06-16');
    await page.fill('#entry-start', '22:00');
    await page.fill('#entry-end', '01:30');
    await page.fill('#entry-client', 'Globex');
    await page.fill('#entry-project', 'Globex migration');
    await page.fill('#entry-description', '=1+1');
    await page.click('#entry-save-btn');
    await waitMessage(/Entry added/);
    const added = rowsOf(rt, 'Timesheet').find(r => r.Project === 'Globex migration');
    assert.deepEqual([added['Raw Duration (hrs)'], added.Description], [3.5, '=1+1']);
    assert.match(await page.textContent('#timesheet-entries'), /=1\+1/, 'shown as text');

    // Delete it again (the dialog is accepted by the test).
    await page.locator('#timesheet-entries .entry', { hasText: 'Globex migration' }).locator('[data-action="delete"]').click();
    await waitMessage(/Entry deleted/);
    assert.equal(rowsOf(rt, 'Timesheet').some(r => r.Project === 'Globex migration'), false);

    // Invoice: preview, generate, email.
    await page.click('#tab-invoice');
    await page.waitForFunction(() => /No invoices yet/.test(document.querySelector('#invoices-list').textContent));
    await page.fill('#client-name', 'Acme Inc.');
    await page.fill('#client-email', 'ap@acme.example');
    await page.fill('#invoice-start-date', '2024-06-01');
    await page.fill('#invoice-end-date', '2024-06-30');
    await page.click('#preview-btn');
    await page.waitForSelector('#invoice-preview:not(.hidden) .summary-total');
    const preview = await page.textContent('#preview-content');
    assert.match(preview, /Entries2/);
    assert.match(preview, /Sales tax 10%/);
    await page.click('#generate-btn');
    await waitMessage(/Invoice INV-0001 created/);
    await page.waitForFunction(() => document.querySelector('#email-to').value === 'ap@acme.example');
    assert.match(await page.inputValue('#email-subject'), /Invoice INV-0001 from Studio North/);
    assert.match(await page.inputValue('#email-message'), /Please find invoice INV-0001 attached\./);
    assert.deepEqual(rowsOf(rt, 'Timesheet').map(r => r.Invoiced), [true, true, false]);
    await page.click('#email-send-btn');
    await waitMessage(/Invoice INV-0001 emailed to ap@acme\.example/);
    assert.equal(rt.state.emails.length, 1);
    assert.equal(rt.state.emails[0].service, 'MailApp');
    await page.waitForFunction(() => /Sent/.test(document.querySelector('#invoices-list').textContent));

    // Mark paid from the list.
    await page.click('#invoices-list [data-action="paid-invoice"]');
    await waitMessage(/marked paid/);
    await page.waitForFunction(() => /Paid/.test(document.querySelector('#invoices-list').textContent));
    assert.equal(rowsOf(rt, 'Invoices')[0].Status, 'Paid');

    // Projects.
    await page.click('#tab-projects');
    await page.waitForSelector('#projects-list .entry');
    assert.match(await page.textContent('#projects-list'), /Acme/);

    assert.deepEqual(errors, [], 'no page errors, console errors or unsendable return values');
    await page.close();

    // Settings dialog: change currency and tax, add a project rate, save both.
    rt.call('showSettings');
    const settings = await openUi(browser, rt, rt.lastUi(), { width: 600, height: 1400 });
    await settings.page.waitForSelector('#settingsForm', { state: 'visible' });
    assert.equal(await settings.page.inputValue('#nextInvoiceNumber'), '2');
    await settings.page.selectOption('#currencyCode', 'EUR');
    await settings.page.selectOption('#taxPreset', 'de-ust');
    await settings.page.fill('#dueDays', '14');
    await settings.page.click('#addRateBtn');
    await settings.page.selectOption('#ratesBody tr:last-child select >> nth=0', 'Project');
    await settings.page.fill('#ratesBody tr:last-child input >> nth=0', 'Acme');
    await settings.page.fill('#ratesBody tr:last-child input >> nth=1', '95');
    await settings.page.click('#saveRatesBtn');
    await settings.page.waitForFunction(() => /rate row\(s\) written/.test(document.querySelector('#alertContainer').textContent));
    await settings.page.click('#saveBtn');
    await settings.page.waitForFunction(() => /Settings saved/.test(document.querySelector('#alertContainer').textContent));
    const saved = rt.callFromClient('getSettings');
    assert.deepEqual([saved.currencyCode, saved.taxDescription, saved.dueDays], ['EUR', 'USt 19%', 14]);
    assert.deepEqual(rowsOf(rt, 'Rates').map(r => [r.Scope, r.Name, r['Hourly Rate']]), [['Project', 'Acme', 95]]);
    assert.deepEqual(settings.errors, []);
  } finally {
    await browser.close();
  }
});
