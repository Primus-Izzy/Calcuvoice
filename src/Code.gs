/**
 * Calcuvoice - Time Tracking & Invoice Generation for Google Sheets
 * Turn your Google Calendar into billable hours and professional invoices.
 *
 * Money handling lives in three shared modules:
 *   Currency.gs — the document currency, its number format, and display
 *   Tax.gs      — configurable tax, defaulting to none
 *   Rates.gs    — per-project / per-client billing rates
 *   Rounding.gs — duration rounding and the minimum billable increment
 *
 * Nothing in here invents a rate, a duration or a total. An entry that cannot
 * be priced from a real rule is reported by name and left off the invoice.
 */

var TIMESHEET_SHEET_NAME = 'Timesheet';
var INVOICES_SHEET_NAME = 'Invoices';

var TIMESHEET_HEADERS = [
  'Date', 'Start Time', 'End Time',
  'Raw Duration (hrs)', 'Billed Duration (hrs)',
  'Client', 'Project', 'Description',
  'Rate Override', 'Rate Applied', 'Amount', 'Rate Source',
  'Billable', 'Invoiced', 'Invoice #'
];

var TIMESHEET_MONEY_HEADERS = ['Rate Override', 'Rate Applied', 'Amount'];

// Column names used by earlier versions of this add-on. Read-only fallbacks so
// an existing sheet keeps working after the new columns are appended.
var TIMESHEET_ALIASES = {
  'Raw Duration (hrs)': ['Duration (hrs)'],
  'Rate Override': ['Rate ($/hr)']
};

var INVOICE_HEADERS = [
  'Invoice #', 'Client Name', 'Client Email', 'Date Generated', 'Currency',
  'Subtotal', 'Tax Label', 'Tax Amount', 'Total Amount', 'Line Items',
  'Status', 'Document ID', 'PDF File ID', 'Payment Date'
];

var INVOICE_MONEY_HEADERS = ['Subtotal', 'Tax Amount', 'Total Amount'];

/* ------------------------------------------------------------------------- */
/* Menu and dialogs                                                           */
/* ------------------------------------------------------------------------- */

/**
 * Creates the add-on menu when the spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('Open Time Tracker', 'showSidebar')
    .addSeparator()
    .addItem('Set Up Sheets', 'setupCalcuvoiceSheets')
    .addItem('Import Calendar Events', 'importCalendarEventsFromMenu')
    .addItem('Generate Invoice', 'openInvoiceBuilder')
    .addSeparator()
    .addItem('Settings', 'showSettings')
    .addItem('About Calcuvoice', 'showAbout')
    .addToUi();
}

/**
 * Shows the main sidebar interface
 */
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Calcuvoice - Time Tracker')
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Menu entry for invoicing.
 * generateInvoice() needs a client/date-range config, which only the sidebar
 * collects, so the menu opens the sidebar rather than calling it with nothing.
 */
function openInvoiceBuilder() {
  showSidebar();
  SpreadsheetApp.getUi().alert('Generate Invoice',
    'The Calcuvoice sidebar is open. On the Invoice section, enter the client ' +
    'details and date range, click Preview Invoice, then Generate Invoice.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Shows information about the add-on
 */
function showAbout() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Calcuvoice',
    'Calcuvoice v1.1\n\n' +
    'Transform your Google Calendar into billable hours and professional invoices.\n\n' +
    'Features:\n' +
    '• Import calendar events by keywords\n' +
    '• Round durations to 6, 15 or 30 minutes with a minimum billable increment\n' +
    '• Billing rates per project or per client, resolved when the invoice is built\n' +
    '• Any of 42 currencies, plus configurable tax\n' +
    '• Generate professional invoices and email them\n\n' +
    'Author: Isreal Oyarinde',
    ui.ButtonSet.OK);
}

/**
 * Shows settings dialog
 */
function showSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setWidth(560)
    .setHeight(680);
  SpreadsheetApp.getUi().showModalDialog(html, 'Calcuvoice Settings');
}

/**
 * Returns the spreadsheet UI, or null when there is no UI context
 * (installable triggers, API executions). Callers must treat null as
 * "cannot ask the user".
 */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

/**
 * Guards setup routines that rebuild sheets from scratch.
 * Returns { proceed: boolean, message: string }. Setup is silent on first
 * run (nothing to lose). When sheets already hold data the user must
 * confirm; without a UI context we never destroy data.
 */
function confirmDestructiveSetup_(spreadsheet, sheetNames) {
  const populated = [];

  sheetNames.forEach(function (name) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) return;
    const rows = sheet.getLastRow() - 1;
    if (rows > 0) {
      populated.push('• ' + name + ' — ' + rows + ' row' + (rows === 1 ? '' : 's'));
    }
  });

  if (populated.length === 0) {
    return { proceed: true, message: '' };
  }

  const ui = getUiSafe_();
  if (!ui) {
    return {
      proceed: false,
      message: 'Setup aborted: existing data was found and there is no UI ' +
        'available to confirm erasing it. Run Set Up Sheets from the Calcuvoice menu.'
    };
  }

  const response = ui.alert('Existing data will be erased',
    'Setup rebuilds these sheets from scratch. The following data will be ' +
    'permanently erased and replaced with empty sheets that hold nothing but ' +
    'their column headers:\n\n' +
    populated.join('\n') +
    '\n\nThis cannot be undone. Continue?',
    ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Setup cancelled. No data was changed.' };
  }

  return { proceed: true, message: '' };
}

/**
 * Creates the Timesheet, Rates and Invoices sheets.
 * Destructive, so it is guarded: anything other than YES aborts, and with no
 * UI available it refuses rather than erasing.
 */
function setupCalcuvoiceSheets() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    const confirmation = confirmDestructiveSetup_(spreadsheet,
      [TIMESHEET_SHEET_NAME, RATES_SHEET_NAME, INVOICES_SHEET_NAME]);
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, error: confirmation.message, message: confirmation.message };
    }

    setupTimesheetSheet_(spreadsheet);
    setupRatesSheet_(spreadsheet);
    setupInvoicesSheet_(spreadsheet);
    applyMoneyFormats_();

    const ui = getUiSafe_();
    if (ui) {
      ui.alert('Setup complete',
        'Timesheet, Rates and Invoices are ready.\n\n' +
        'Add at least one row to the Rates sheet (Scope = Client or Project) or ' +
        'set a Default Hourly Rate in Settings, otherwise imported time cannot be billed.',
        ui.ButtonSet.OK);
    }

    return { success: true, message: 'Timesheet, Rates and Invoices sheets are ready.' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/* ------------------------------------------------------------------------- */
/* Settings                                                                   */
/* ------------------------------------------------------------------------- */

/**
 * Gets user settings from PropertiesService.
 *
 * defaultHourlyRate is null until the user sets one — there is no sensible
 * "typical" rate, and a placeholder here would end up on an invoice.
 */
function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const storedRate = properties.getProperty('CV_DEFAULT_RATE');
  const parsedRate = storedRate === null || storedRate === '' ? null : parseFloat(storedRate);
  const currency = getSelectedCurrency();

  let keywords = [];
  try {
    const raw = properties.getProperty('CV_KEYWORDS');
    if (raw) keywords = JSON.parse(raw);
    if (!Array.isArray(keywords)) keywords = [];
  } catch (e) {
    keywords = [];
  }

  let companyEmail = properties.getProperty('CV_COMPANY_EMAIL');
  if (!companyEmail) {
    try {
      companyEmail = Session.getActiveUser().getEmail();
    } catch (e) {
      companyEmail = '';
    }
  }

  return {
    defaultHourlyRate: isFinite(parsedRate) && parsedRate > 0 ? parsedRate : null,
    currency: currency,
    currencyCode: currency.code,
    invoicePrefix: properties.getProperty('CV_INVOICE_PREFIX') || 'INV',
    companyName: properties.getProperty('CV_COMPANY_NAME') || '',
    companyEmail: companyEmail,
    companyAddress: properties.getProperty('CV_COMPANY_ADDRESS') || '',
    calendarId: properties.getProperty('CV_CALENDAR_ID') || 'primary',
    keywords: keywords,
    invoiceTemplate: properties.getProperty('CV_INVOICE_TEMPLATE') || '',
    tax: getTaxSettings(),
    taxDescription: describeTax(),
    rounding: getRoundingSettings(),
    roundingDescription: describeRounding(),
    lastInvoiceNumber: parseInt(properties.getProperty('CV_LAST_INVOICE_NUM') || '0', 10)
  };
}

/**
 * Saves user settings, including currency, tax and rounding.
 * Any rejected sub-setting aborts the whole save so the dialog never reports
 * success for a value that was not stored.
 */
function saveSettings(settings) {
  try {
    const input = settings || {};
    const properties = PropertiesService.getDocumentProperties();

    let rateToStore = null;
    if (input.defaultHourlyRate !== '' && input.defaultHourlyRate != null) {
      const rate = Number(input.defaultHourlyRate);
      if (!isFinite(rate) || rate <= 0) {
        return { success: false, error: 'Default Hourly Rate must be a number greater than zero, or left blank.' };
      }
      rateToStore = rate;
    }

    const currencyResult = setSelectedCurrency(input.currencyCode || getSelectedCurrency().code);
    if (!currencyResult.success) {
      return { success: false, error: 'Currency could not be saved.' };
    }

    const taxResult = setTaxSettings(input.tax || { presetId: 'none' });
    if (!taxResult.success) {
      return { success: false, error: taxResult.error };
    }

    const roundingResult = setRoundingSettings(input.rounding || { roundToMinutes: 0, minimumMinutes: 0 });
    if (!roundingResult.success) {
      return { success: false, error: roundingResult.error };
    }

    const keywords = Array.isArray(input.keywords) ? input.keywords : [];

    properties.setProperties({
      'CV_INVOICE_PREFIX': String(input.invoicePrefix || 'INV'),
      'CV_COMPANY_NAME': String(input.companyName || ''),
      'CV_COMPANY_EMAIL': String(input.companyEmail || ''),
      'CV_COMPANY_ADDRESS': String(input.companyAddress || ''),
      'CV_CALENDAR_ID': String(input.calendarId || 'primary'),
      'CV_KEYWORDS': JSON.stringify(keywords),
      'CV_INVOICE_TEMPLATE': String(input.invoiceTemplate || '')
    });

    if (rateToStore === null) {
      properties.deleteProperty('CV_DEFAULT_RATE');
    } else {
      properties.setProperty('CV_DEFAULT_RATE', String(rateToStore));
    }

    // Superseded by CALCUVOICE_CURRENCY / CALCUVOICE_TAX. Removed so a stale
    // fixed tax rate from an older version cannot resurface in a total.
    properties.deleteProperty('CV_CURRENCY');
    properties.deleteProperty('CV_TAX_RATE');

    applyMoneyFormats_();

    return { success: true, settings: getSettings() };
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Everything the Settings dialog needs in one round trip: currency list, tax
 * presets, rounding options, the current settings and the rate table.
 * Safe before setup — a missing Rates sheet is reported, not thrown.
 */
function getBillingConfig() {
  try {
    const ratesResult = getBillingRates();
    return {
      success: true,
      settings: getSettings(),
      currencies: getCurrencies(),
      taxPresets: getTaxPresets(),
      rounding: getRoundingOptions(),
      rates: ratesResult.rates || [],
      ratesAvailable: ratesResult.success === true,
      ratesError: ratesResult.error || '',
      rateProblems: ratesResult.problems || []
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets available calendars for the user
 */
function getAvailableCalendars() {
  try {
    const calendars = CalendarApp.getAllCalendars();
    const defaultId = calendars.length ? CalendarApp.getDefaultCalendar().getId() : '';
    return calendars.map(cal => ({
      id: cal.getId(),
      name: cal.getName(),
      isPrimary: cal.getId() === defaultId
    }));
  } catch (error) {
    console.error('Error getting calendars:', error);
    return [{ id: 'primary', name: 'Primary Calendar', isPrimary: true }];
  }
}

/* ------------------------------------------------------------------------- */
/* Sheet plumbing                                                             */
/* ------------------------------------------------------------------------- */

/**
 * Reads the header row as trimmed strings.
 */
function readHeaders_(sheet) {
  const lastColumn = Math.max(1, sheet.getLastColumn());
  return sheet.getRange(1, 1, 1, lastColumn).getValues()[0]
    .map(function (h) { return String(h == null ? '' : h).trim(); });
}

/**
 * Maps header name -> zero-based column index.
 */
function headerIndexOf_(headers) {
  const index = {};
  headers.forEach(function (h, i) { if (h && index[h] === undefined) index[h] = i; });
  return index;
}

/**
 * Appends any missing headers to the right of the existing ones in a single
 * write. Existing columns and rows are never moved or cleared, so upgrading an
 * old Timesheet costs nothing.
 */
function ensureHeaders_(sheet, headers) {
  let existing = readHeaders_(sheet);
  const empty = existing.join('') === '';
  const missing = headers.filter(function (h) { return existing.indexOf(h) === -1; });

  if (missing.length) {
    const startColumn = empty ? 1 : existing.length + 1;
    const range = sheet.getRange(1, startColumn, 1, missing.length);
    range.setValues([missing]);
    range.setFontWeight('bold');
    range.setBackground('#4285f4');
    range.setFontColor('white');
    existing = readHeaders_(sheet);
  }

  return existing;
}

/**
 * Reads a value by header name, falling back to the column name an older
 * version of the add-on used.
 */
function cellByHeader_(row, index, name) {
  const primary = index[name];
  const value = primary === undefined ? '' : row[primary];
  if (value !== '' && value != null) return value;

  const aliases = TIMESHEET_ALIASES[name];
  if (aliases) {
    for (let i = 0; i < aliases.length; i++) {
      const aliasIndex = index[aliases[i]];
      if (aliasIndex !== undefined && row[aliasIndex] !== '' && row[aliasIndex] != null) {
        return row[aliasIndex];
      }
    }
  }
  return value;
}

function setCellByHeader_(row, index, name, value) {
  const column = index[name];
  if (column === undefined) return;
  row[column] = value;
}

/**
 * A yyyy-MM-dd key for a Date, a date-like string, or ''. Comparable as text.
 */
function toDateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, userTimeZone_(), 'yyyy-MM-dd');
  }
  const text = String(value == null ? '' : value).trim();
  if (!text) return '';
  const iso = /^(\d{4})-(\d{2})-(\d{2})/.exec(text);
  if (iso) return iso[1] + '-' + iso[2] + '-' + iso[3];
  const parsed = new Date(text);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, userTimeZone_(), 'yyyy-MM-dd');
  }
  return '';
}

function truthy_(value) {
  if (value === true) return true;
  const text = String(value == null ? '' : value).trim().toLowerCase();
  return text === 'true' || text === 'yes' || text === 'y' || text === '1';
}

/**
 * Builds the Timesheet sheet from scratch (setup only — destructive).
 */
function setupTimesheetSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(TIMESHEET_SHEET_NAME);
  if (sheet) {
    sheet.clear();
  } else {
    sheet = spreadsheet.insertSheet(TIMESHEET_SHEET_NAME);
  }
  writeTimesheetHeaders_(sheet);
  return sheet;
}

function writeTimesheetHeaders_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, TIMESHEET_HEADERS.length);
  headerRange.setValues([TIMESHEET_HEADERS]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4285f4');
  headerRange.setFontColor('white');
  sheet.setFrozenRows(1);

  const index = headerIndexOf_(TIMESHEET_HEADERS);
  const maxRows = Math.max(2, sheet.getMaxRows());

  sheet.getRange(2, index['Date'] + 1, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, index['Start Time'] + 1, maxRows - 1, 2).setNumberFormat('hh:mm');
  sheet.getRange(2, index['Raw Duration (hrs)'] + 1, maxRows - 1, 2).setNumberFormat('0.00');
  sheet.getRange(2, index['Billable'] + 1, maxRows - 1, 2).insertCheckboxes();

  const widths = {
    'Date': 100, 'Start Time': 80, 'End Time': 80,
    'Raw Duration (hrs)': 120, 'Billed Duration (hrs)': 130,
    'Client': 150, 'Project': 180, 'Description': 240,
    'Rate Override': 110, 'Rate Applied': 110, 'Amount': 110, 'Rate Source': 260,
    'Billable': 80, 'Invoiced': 80, 'Invoice #': 110
  };
  TIMESHEET_HEADERS.forEach(function (header, i) {
    sheet.setColumnWidth(i + 1, widths[header] || 120);
  });
}

/**
 * Gets the timesheet, creating it if absent and adding any headers a sheet from
 * an earlier version is missing. Never clears anything.
 */
function getOrCreateTimesheetSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(TIMESHEET_SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(TIMESHEET_SHEET_NAME);
    writeTimesheetHeaders_(sheet);
    return sheet;
  }

  ensureHeaders_(sheet, TIMESHEET_HEADERS);
  return sheet;
}

/**
 * Builds the Invoices sheet from scratch (setup only — destructive).
 */
function setupInvoicesSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(INVOICES_SHEET_NAME);
  if (sheet) {
    sheet.clear();
  } else {
    sheet = spreadsheet.insertSheet(INVOICES_SHEET_NAME);
  }
  writeInvoiceHeaders_(sheet);
  return sheet;
}

function writeInvoiceHeaders_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, INVOICE_HEADERS.length);
  headerRange.setValues([INVOICE_HEADERS]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#34a853');
  headerRange.setFontColor('white');
  sheet.setFrozenRows(1);

  const index = headerIndexOf_(INVOICE_HEADERS);
  const maxRows = Math.max(2, sheet.getMaxRows());
  sheet.getRange(2, index['Date Generated'] + 1, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, index['Payment Date'] + 1, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd');

  const widths = {
    'Invoice #': 120, 'Client Name': 150, 'Client Email': 200, 'Date Generated': 120,
    'Currency': 90, 'Subtotal': 110, 'Tax Label': 110, 'Tax Amount': 110,
    'Total Amount': 120, 'Line Items': 90, 'Status': 100,
    'Document ID': 200, 'PDF File ID': 200, 'Payment Date': 120
  };
  INVOICE_HEADERS.forEach(function (header, i) {
    sheet.setColumnWidth(i + 1, widths[header] || 120);
  });
}

/**
 * Gets or creates the invoices tracking sheet
 */
function getOrCreateInvoicesSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(INVOICES_SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(INVOICES_SHEET_NAME);
    writeInvoiceHeaders_(sheet);
    return sheet;
  }

  ensureHeaders_(sheet, INVOICE_HEADERS);
  return sheet;
}

/**
 * Re-applies the document currency's number format to every money column on
 * every sheet that has one. Called after setup and after the currency changes,
 * so no cell is left displaying the old symbol.
 */
function applyMoneyFormats_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const format = currencyNumberFormat(getSelectedCurrency());

  const targets = [
    { name: TIMESHEET_SHEET_NAME, columns: TIMESHEET_MONEY_HEADERS },
    { name: INVOICES_SHEET_NAME, columns: INVOICE_MONEY_HEADERS },
    { name: RATES_SHEET_NAME, columns: ['Hourly Rate'] }
  ];

  targets.forEach(function (target) {
    const sheet = spreadsheet.getSheetByName(target.name);
    if (!sheet) return;
    const index = headerIndexOf_(readHeaders_(sheet));
    const maxRows = Math.max(2, sheet.getMaxRows());
    target.columns.forEach(function (column) {
      if (index[column] === undefined) return;
      sheet.getRange(2, index[column] + 1, maxRows - 1, 1).setNumberFormat(format);
    });
  });
}

/* ------------------------------------------------------------------------- */
/* Calendar import                                                            */
/* ------------------------------------------------------------------------- */

/**
 * Imports calendar events based on date range and keywords.
 * Rounding is applied at import so the sheet records both the raw duration and
 * the duration that will actually be billed.
 */
function importCalendarEvents(config = {}) {
  try {
    const settings = getSettings();
    const rounding = settings.rounding;
    const startDate = config.startDate ? new Date(config.startDate) : new Date(Date.now() - 7 * 24 * 60 * 60 * 1000);
    const endDate = config.endDate ? new Date(config.endDate) : new Date();
    const keywords = config.keywords || settings.keywords;
    const calendarId = config.calendarId || settings.calendarId;
    const client = String(config.client == null ? '' : config.client).trim();

    let calendar;
    if (calendarId === 'primary') {
      calendar = CalendarApp.getDefaultCalendar();
    } else {
      calendar = CalendarApp.getCalendarById(calendarId);
    }

    if (!calendar) {
      return { success: false, error: 'Calendar not found or not accessible.' };
    }

    const events = calendar.getEvents(startDate, endDate);

    let filteredEvents = events;
    if (keywords && keywords.length > 0) {
      filteredEvents = events.filter(event => {
        const title = event.getTitle().toLowerCase();
        const description = (event.getDescription() || '').toLowerCase();
        return keywords.some(keyword =>
          title.includes(keyword.toLowerCase()) || description.includes(keyword.toLowerCase())
        );
      });
    }

    const timesheetData = filteredEvents.map(event => {
      const startTime = event.getStartTime();
      const endTime = event.getEndTime();
      const rawHours = (endTime.getTime() - startTime.getTime()) / (1000 * 60 * 60);
      const applied = applyTimeRounding_(rawHours, rounding);

      return {
        date: Utilities.formatDate(startTime, userTimeZone_(), 'yyyy-MM-dd'),
        startTime: Utilities.formatDate(startTime, userTimeZone_(), 'HH:mm'),
        endTime: Utilities.formatDate(endTime, userTimeZone_(), 'HH:mm'),
        rawHours: applied.rawHours,
        billedHours: applied.billedHours,
        client: client,
        project: event.getTitle(),
        description: event.getDescription() || '',
        billable: true,
        invoiced: false
      };
    });

    if (timesheetData.length > 0) {
      const added = addToTimesheet(timesheetData);
      if (!added.success) return added;
    }

    const rawTotal = timesheetData.reduce((sum, item) => sum + (item.rawHours || 0), 0);
    const billedTotal = timesheetData.reduce((sum, item) => sum + (item.billedHours || 0), 0);

    return {
      success: true,
      eventsImported: timesheetData.length,
      rawHours: roundHours_(rawTotal),
      billedHours: roundHours_(billedTotal),
      roundingDescription: describeRounding(rounding)
    };

  } catch (error) {
    console.error('Error importing calendar events:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Appends time entries in one write, laid out by header name so the order of
 * columns on the sheet is what decides where values go.
 *
 * Rate Applied, Amount and Rate Source stay blank: the rate is resolved when an
 * invoice is built, not guessed at import time.
 */
function addToTimesheet(entries) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    const headers = readHeaders_(sheet);

    const rows = (entries || []).map(function (entry) {
      return headers.map(function (header) {
        switch (header) {
          case 'Date': return entry.date;
          case 'Start Time': return entry.startTime;
          case 'End Time': return entry.endTime;
          case 'Raw Duration (hrs)': return entry.rawHours;
          case 'Duration (hrs)': return entry.rawHours;
          case 'Billed Duration (hrs)': return entry.billedHours;
          case 'Client': return entry.client || '';
          case 'Project': return entry.project || '';
          case 'Description': return entry.description || '';
          case 'Billable': return entry.billable === true;
          case 'Invoiced': return entry.invoiced === true;
          default: return '';
        }
      });
    });

    if (!rows.length) return { success: true, entriesAdded: 0 };

    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
    return { success: true, entriesAdded: rows.length };
  } catch (error) {
    console.error('Error adding to timesheet:', error);
    return { success: false, error: error.toString() };
  }
}

/* ------------------------------------------------------------------------- */
/* Reading and pricing the timesheet                                          */
/* ------------------------------------------------------------------------- */

/**
 * Reads every timesheet row in one call and prices it against the rate rules.
 * Returns entries plus the context the caller needs to explain itself.
 */
function readPricedEntries_() {
  const sheet = getOrCreateTimesheetSheet();
  const headers = readHeaders_(sheet);
  const index = headerIndexOf_(headers);
  const settings = getSettings();
  const currency = settings.currency;
  const ratesResult = getBillingRates();
  const rateIndex = buildRateIndex_(ratesResult.rates || []);

  const lastRow = sheet.getLastRow();
  const entries = [];

  if (lastRow > 1) {
    const values = sheet.getRange(2, 1, lastRow - 1, Math.max(1, sheet.getLastColumn())).getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const sheetRow = i + 2;

      const dateKey = toDateKey_(cellByHeader_(row, index, 'Date'));
      const project = String(cellByHeader_(row, index, 'Project') || '').trim();
      const description = String(cellByHeader_(row, index, 'Description') || '').trim();
      if (!dateKey && !project && !description) continue; // blank row

      const rawHours = Number(cellByHeader_(row, index, 'Raw Duration (hrs)'));
      const storedBilled = Number(cellByHeader_(row, index, 'Billed Duration (hrs)'));

      // The billed duration is recomputed from the raw duration every read, so
      // changing the rounding rule immediately shows its effect instead of
      // leaving stale numbers behind.
      const applied = applyTimeRounding_(isFinite(rawHours) ? rawHours : NaN, settings.rounding);
      let billedHours = applied.billedHours;
      if (billedHours === null && isFinite(storedBilled) && storedBilled > 0) {
        // No usable raw duration, but a billed figure was recorded earlier.
        billedHours = roundHours_(storedBilled);
      }

      const entry = {
        row: sheetRow,
        date: dateKey,
        startTime: String(cellByHeader_(row, index, 'Start Time') || ''),
        endTime: String(cellByHeader_(row, index, 'End Time') || ''),
        rawHours: applied.rawHours,
        billedHours: billedHours,
        roundingNote: applied.note,
        client: String(cellByHeader_(row, index, 'Client') || '').trim(),
        project: project,
        description: description,
        rateOverride: cellByHeader_(row, index, 'Rate Override'),
        billable: truthy_(cellByHeader_(row, index, 'Billable')),
        invoiced: truthy_(cellByHeader_(row, index, 'Invoiced')),
        invoiceNumber: String(cellByHeader_(row, index, 'Invoice #') || '')
      };

      const resolved = resolveEntryRate_(entry, rateIndex, {
        defaultRate: settings.defaultHourlyRate,
        currencyCode: currency.code
      });

      entry.rate = resolved.rate;
      entry.rateSource = resolved.source;
      entry.rateRule = resolved.rule;
      entry.rateError = resolved.error;

      if (entry.billedHours === null) {
        entry.rateError = entry.rateError ||
          'This row has no usable duration, so it cannot be billed.';
      }

      entry.amount = (entry.rate !== null && entry.billedHours !== null)
        ? Math.round(entry.rate * entry.billedHours * 100) / 100
        : null;

      entry.rateDisplay = entry.rate === null ? '—' : formatMoney(entry.rate, currency);
      entry.amountDisplay = entry.amount === null ? '—' : formatMoney(entry.amount, currency);

      entries.push(entry);
    }
  }

  return {
    sheet: sheet,
    headers: headers,
    index: index,
    settings: settings,
    currency: currency,
    entries: entries,
    ratesAvailable: ratesResult.success === true,
    ratesError: ratesResult.error || '',
    rateProblems: ratesResult.problems || []
  };
}

function matchesFilters_(entry, filters) {
  const f = filters || {};

  if (f.startDate) {
    const key = toDateKey_(f.startDate);
    if (key && (!entry.date || entry.date < key)) return false;
  }
  if (f.endDate) {
    const key = toDateKey_(f.endDate);
    if (key && (!entry.date || entry.date > key)) return false;
  }
  if (f.project) {
    if (entry.project.toLowerCase().indexOf(String(f.project).toLowerCase()) === -1) return false;
  }
  if (f.client) {
    if (entry.client.toLowerCase().indexOf(String(f.client).toLowerCase()) === -1) return false;
  }
  if (f.billableOnly && !entry.billable) return false;
  if (f.uninvoicedOnly && entry.invoiced) return false;

  return true;
}

/**
 * Gets timesheet data with optional filters, already priced and formatted in
 * the document currency. Entries that cannot be priced come back with
 * rate = null and a rateError explaining why — never with a stand-in figure.
 */
function getTimesheetData(filters = {}) {
  try {
    const context = readPricedEntries_();
    const data = context.entries.filter(function (entry) { return matchesFilters_(entry, filters); });

    let totalRawHours = 0, totalBilledHours = 0, billableHours = 0;
    let billableAmount = 0, uninvoicedAmount = 0;
    const unbillable = [];

    data.forEach(function (entry) {
      totalRawHours += entry.rawHours || 0;
      totalBilledHours += entry.billedHours || 0;
      if (entry.billable) {
        billableHours += entry.billedHours || 0;
        if (entry.amount !== null) {
          billableAmount += entry.amount;
          if (!entry.invoiced) uninvoicedAmount += entry.amount;
        } else {
          unbillable.push({
            row: entry.row,
            date: entry.date,
            client: entry.client,
            project: entry.project,
            reason: entry.rateError
          });
        }
      }
    });

    const currency = context.currency;

    return {
      success: true,
      data: data,
      currency: currency,
      taxDescription: describeTax(context.settings.tax),
      roundingDescription: describeRounding(context.settings.rounding),
      ratesAvailable: context.ratesAvailable,
      ratesError: context.ratesError,
      rateProblems: context.rateProblems,
      unbillable: unbillable,
      summary: {
        totalEntries: data.length,
        totalRawHours: roundHours_(totalRawHours),
        totalBilledHours: roundHours_(totalBilledHours),
        billableHours: roundHours_(billableHours),
        billableAmount: Math.round(billableAmount * 100) / 100,
        uninvoicedAmount: Math.round(uninvoicedAmount * 100) / 100,
        unbillableEntries: unbillable.length,
        billableAmountDisplay: formatMoney(billableAmount, currency),
        uninvoicedAmountDisplay: formatMoney(uninvoicedAmount, currency)
      }
    };

  } catch (error) {
    console.error('Error getting timesheet data:', error);
    return {
      success: false,
      data: [],
      summary: {},
      unbillable: [],
      rateProblems: [],
      error: error.toString()
    };
  }
}

/**
 * Gets project data for analytics
 */
function getProjectAnalytics(dateRange = {}) {
  try {
    const result = getTimesheetData(dateRange);
    if (!result.success) {
      return { success: false, error: result.error, projects: [] };
    }

    const currency = result.currency;
    const stats = {};

    result.data.forEach(function (entry) {
      const project = entry.project || 'Unnamed project';
      if (!stats[project]) {
        stats[project] = { project: project, billedHours: 0, rawHours: 0, amount: 0, entries: 0, unpriced: 0 };
      }
      const s = stats[project];
      s.entries += 1;
      s.rawHours += entry.rawHours || 0;
      s.billedHours += entry.billedHours || 0;
      if (entry.amount === null) s.unpriced += 1;
      else s.amount += entry.amount;
    });

    const projects = Object.keys(stats).sort().map(function (name) {
      const s = stats[name];
      const pricedHours = s.billedHours;
      return {
        project: name,
        entries: s.entries,
        rawHours: roundHours_(s.rawHours),
        billedHours: roundHours_(s.billedHours),
        unpriced: s.unpriced,
        amount: Math.round(s.amount * 100) / 100,
        amountDisplay: formatMoney(s.amount, currency),
        averageRateDisplay: (s.unpriced === 0 && pricedHours > 0)
          ? formatMoney(s.amount / pricedHours, currency)
          : '—'
      };
    });

    return { success: true, projects: projects, currency: currency };
  } catch (error) {
    console.error('Error getting project analytics:', error);
    return { success: false, error: error.toString(), projects: [] };
  }
}

/**
 * Flips the Billable checkbox on one timesheet row.
 */
function setEntryBillable(sheetRow, billable) {
  try {
    const row = parseInt(sheetRow, 10);
    if (!isFinite(row) || row < 2) {
      return { success: false, error: 'Row ' + sheetRow + ' is not a timesheet data row.' };
    }
    const sheet = getOrCreateTimesheetSheet();
    if (row > sheet.getLastRow()) {
      return { success: false, error: 'Row ' + row + ' is past the end of the timesheet.' };
    }
    const index = headerIndexOf_(readHeaders_(sheet));
    if (index['Billable'] === undefined) {
      return { success: false, error: 'The timesheet has no Billable column.' };
    }
    sheet.getRange(row, index['Billable'] + 1).setValue(billable === true);
    return { success: true, row: row, billable: billable === true };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Deletes a timesheet entry by its actual sheet row number.
 */
function deleteTimesheetEntry(sheetRow) {
  try {
    const row = parseInt(sheetRow, 10);
    if (!isFinite(row) || row < 2) {
      return { success: false, error: 'Row ' + sheetRow + ' is not a timesheet data row.' };
    }
    const sheet = getOrCreateTimesheetSheet();
    if (row > sheet.getLastRow()) {
      return { success: false, error: 'Row ' + row + ' is past the end of the timesheet.' };
    }
    sheet.deleteRow(row);
    return { success: true, row: row };
  } catch (error) {
    console.error('Error deleting timesheet entry:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Updates one timesheet row from a { headerName: value } object in a single
 * write. Unknown header names are reported rather than ignored.
 */
function updateTimesheetEntry(sheetRow, updatedEntry) {
  try {
    const row = parseInt(sheetRow, 10);
    if (!isFinite(row) || row < 2) {
      return { success: false, error: 'Row ' + sheetRow + ' is not a timesheet data row.' };
    }
    const sheet = getOrCreateTimesheetSheet();
    if (row > sheet.getLastRow()) {
      return { success: false, error: 'Row ' + row + ' is past the end of the timesheet.' };
    }

    const headers = readHeaders_(sheet);
    const index = headerIndexOf_(headers);
    const update = updatedEntry || {};
    const unknown = Object.keys(update).filter(function (key) { return index[key] === undefined; });
    if (unknown.length) {
      return { success: false, error: 'No such timesheet column: ' + unknown.join(', ') };
    }

    const range = sheet.getRange(row, 1, 1, headers.length);
    const values = range.getValues()[0];
    // The whole row is written back at once. Note which cells hold formulas so
    // the columns this edit does not name keep theirs instead of being frozen
    // into the value they happened to show.
    const formulas = range.getFormulas()[0];
    const edited = {};
    Object.keys(update).forEach(function (key) {
      values[index[key]] = update[key];
      edited[index[key]] = true;
    });

    // Rounding is derived, never typed: keep it consistent with the raw value.
    if (update['Raw Duration (hrs)'] !== undefined && index['Billed Duration (hrs)'] !== undefined) {
      const applied = applyTimeRounding_(Number(update['Raw Duration (hrs)']), getRoundingSettings());
      values[index['Billed Duration (hrs)']] = applied.billedHours === null ? '' : applied.billedHours;
      edited[index['Billed Duration (hrs)']] = true;
    }

    const written = values.map(function (cell, c) {
      return (!edited[c] && formulas[c]) ? formulas[c] : cell;
    });

    range.setValues([written]);
    return { success: true, row: row };
  } catch (error) {
    console.error('Error updating timesheet entry:', error);
    return { success: false, error: error.toString() };
  }
}

/* ------------------------------------------------------------------------- */
/* Invoicing                                                                  */
/* ------------------------------------------------------------------------- */

/**
 * Collects and prices the entries an invoice would cover, applies tax, and
 * refuses outright if any selected entry has no resolvable rate.
 */
function prepareInvoice_(config) {
  const cfg = config || {};
  const context = readPricedEntries_();
  const currency = context.currency;
  const tax = context.settings.tax;

  const filters = {
    startDate: cfg.startDate,
    endDate: cfg.endDate,
    project: cfg.project,
    client: cfg.clientFilter,
    billableOnly: true,
    uninvoicedOnly: cfg.uninvoicedOnly !== false
  };

  const selected = context.entries.filter(function (entry) { return matchesFilters_(entry, filters); });

  if (!selected.length) {
    return {
      success: false,
      error: 'No billable, uninvoiced entries match those criteria.',
      unbillable: []
    };
  }

  const unbillable = selected.filter(function (entry) { return entry.amount === null; })
    .map(function (entry) {
      return {
        row: entry.row,
        date: entry.date,
        client: entry.client,
        project: entry.project,
        reason: entry.rateError || 'This entry could not be priced.'
      };
    });

  if (unbillable.length) {
    return {
      success: false,
      error: unbillable.length + ' of the ' + selected.length + ' matching entr' +
        (unbillable.length === 1 ? 'y has' : 'ies have') +
        ' no billing rate, so no invoice was created. Fix the rows listed below or exclude them, then try again.',
      unbillable: unbillable,
      rateProblems: context.rateProblems
    };
  }

  let subtotal = 0;
  let billedHours = 0;
  let rawHours = 0;
  const rulesUsed = {};

  selected.forEach(function (entry) {
    subtotal += entry.amount;
    billedHours += entry.billedHours || 0;
    rawHours += entry.rawHours || 0;
    const source = entry.rateSource || 'Unrecorded';
    if (!rulesUsed[source]) rulesUsed[source] = { source: source, entries: 0, hours: 0 };
    rulesUsed[source].entries += 1;
    rulesUsed[source].hours += entry.billedHours || 0;
  });

  subtotal = Math.round(subtotal * 100) / 100;

  const taxRate = tax.enabled ? Number(tax.rate) : 0;
  let taxAmount = 0;

  if (tax.enabled && taxRate > 0) {
    if (tax.appliesTo === 'line') {
      selected.forEach(function (entry) {
        entry.taxAmount = Math.round(taxAmountFor(entry.amount, taxRate) * 100) / 100;
        entry.taxDisplay = formatMoney(entry.taxAmount, currency);
        taxAmount += entry.taxAmount;
      });
    } else {
      taxAmount = taxAmountFor(subtotal, taxRate);
    }
  }

  taxAmount = Math.round(taxAmount * 100) / 100;
  const total = Math.round((subtotal + taxAmount) * 100) / 100;

  return {
    success: true,
    entries: selected,
    currency: currency,
    tax: tax,
    taxDescription: describeTax(tax),
    taxAmount: taxAmount,
    subtotal: subtotal,
    total: total,
    rawHours: roundHours_(rawHours),
    billedHours: roundHours_(billedHours),
    rounding: context.settings.rounding,
    roundingDescription: describeRounding(context.settings.rounding),
    rateRulesUsed: Object.keys(rulesUsed).sort().map(function (key) {
      const r = rulesUsed[key];
      return { source: r.source, entries: r.entries, hours: roundHours_(r.hours) };
    }),
    subtotalDisplay: formatMoney(subtotal, currency),
    taxAmountDisplay: formatMoney(taxAmount, currency),
    totalDisplay: formatMoney(total, currency),
    rateProblems: context.rateProblems,
    ratesAvailable: context.ratesAvailable,
    ratesError: context.ratesError
  };
}

/**
 * Priced preview of an invoice. Writes nothing.
 */
function buildInvoicePreview(config) {
  try {
    return prepareInvoice_(config);
  } catch (error) {
    console.error('Error previewing invoice:', error);
    return { success: false, error: error.toString(), unbillable: [] };
  }
}

/**
 * Generates an invoice from timesheet data.
 * The timesheet is only marked invoiced after the document has been created.
 */
function generateInvoice(config) {
  try {
    const cfg = config || {};
    if (!String(cfg.clientName == null ? '' : cfg.clientName).trim()) {
      return { success: false, error: 'A client name is required to generate an invoice.' };
    }

    const settings = getSettings();
    const prepared = prepareInvoice_(cfg);
    if (!prepared.success) return prepared;

    const invoiceNumber = getNextInvoiceNumber();

    const invoiceDoc = createInvoiceDocument(cfg, prepared, invoiceNumber, settings);
    if (!invoiceDoc) {
      return { success: false, error: 'Failed to create invoice document. Nothing was marked as invoiced.' };
    }

    const context = readPricedEntries_();
    const entriesWritten = recordInvoicedEntries_(context.sheet, context.index, prepared.entries, invoiceNumber);

    // Blobs cannot cross google.script.run, so the PDF is created server-side
    // and only its Drive id/URL travels back.
    const pdfFile = createInvoicePDF(invoiceDoc);

    saveInvoiceRecord({
      invoiceNumber: invoiceNumber,
      clientName: cfg.clientName,
      clientEmail: cfg.clientEmail,
      currencyCode: prepared.currency.code,
      subtotal: prepared.subtotal,
      taxLabel: prepared.taxDescription,
      taxAmount: prepared.taxAmount,
      totalAmount: prepared.total,
      entries: prepared.entries.length,
      dateGenerated: new Date(),
      documentId: invoiceDoc.getId(),
      pdfFileId: pdfFile ? pdfFile.getId() : ''
    });

    return {
      success: true,
      invoiceNumber: invoiceNumber,
      documentId: invoiceDoc.getId(),
      documentUrl: invoiceDoc.getUrl(),
      currencyCode: prepared.currency.code,
      subtotal: prepared.subtotal,
      subtotalDisplay: prepared.subtotalDisplay,
      taxDescription: prepared.taxDescription,
      taxAmountDisplay: prepared.taxAmountDisplay,
      totalAmount: prepared.total,
      totalDisplay: prepared.totalDisplay,
      entriesCount: prepared.entries.length,
      entriesMarked: entriesWritten,
      rateRulesUsed: prepared.rateRulesUsed,
      pdfFileId: pdfFile ? pdfFile.getId() : '',
      pdfUrl: pdfFile ? pdfFile.getUrl() : '',
      pdfGenerated: !!pdfFile
    };

  } catch (error) {
    console.error('Error generating invoice:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets the next invoice number
 */
function getNextInvoiceNumber() {
  const properties = PropertiesService.getDocumentProperties();
  const prefix = properties.getProperty('CV_INVOICE_PREFIX') || 'INV';
  const lastNumber = parseInt(properties.getProperty('CV_LAST_INVOICE_NUM') || '0', 10);
  const nextNumber = lastNumber + 1;

  properties.setProperty('CV_LAST_INVOICE_NUM', String(nextNumber));

  return prefix + '-' + String(nextNumber).padStart(4, '0');
}

/**
 * Writes the priced result back onto the invoiced rows: one read, one write.
 */
function recordInvoicedEntries_(sheet, index, entries, invoiceNumber) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const lastColumn = Math.max(1, sheet.getLastColumn());
  const range = sheet.getRange(2, 1, lastRow - 1, lastColumn);
  const values = range.getValues();
  // The whole block goes back in one setValues, so every cell it did not mean
  // to change is rewritten too. getValues gives a formula's result, so without
  // this a formula the user added to the timesheet would be frozen into a
  // number by an unrelated invoicing run.
  const formulas = range.getFormulas();

  const byRow = {};
  (entries || []).forEach(function (entry) { byRow[entry.row] = entry; });

  let touched = 0;
  for (let i = 0; i < values.length; i++) {
    const entry = byRow[i + 2];
    if (!entry) continue;
    setCellByHeader_(values[i], index, 'Billed Duration (hrs)', entry.billedHours);
    setCellByHeader_(values[i], index, 'Rate Applied', entry.rate);
    setCellByHeader_(values[i], index, 'Amount', entry.amount);
    setCellByHeader_(values[i], index, 'Rate Source', entry.rateSource);
    setCellByHeader_(values[i], index, 'Invoiced', true);
    setCellByHeader_(values[i], index, 'Invoice #', invoiceNumber);
    touched++;
  }

  // Hand every formula cell its own formula text back, so setValues re-enters
  // it as a formula instead of the value it last produced. A cell this run did
  // mean to set is written normally — an explicit edit beats a stale formula.
  const written = calcuvoiceKeepFormulas_(values, formulas, range, index, byRow);

  range.setValues(written);
  return touched;
}

/**
 * Restores formula text into cells this operation did not deliberately set.
 * `owned` names the columns the caller writes; everything else keeps whatever
 * the user put there, formula included.
 */
function calcuvoiceKeepFormulas_(values, formulas, range, index, byRow) {
  const owned = {};
  ['Billed Duration (hrs)', 'Rate Applied', 'Amount', 'Rate Source', 'Invoiced', 'Invoice #']
    .forEach(function (header) {
      if (index[header] !== undefined) owned[index[header]] = true;
    });

  return values.map(function (row, r) {
    const touchedRow = byRow[r + 2] !== undefined;
    return row.map(function (cell, c) {
      const formula = formulas[r] ? formulas[r][c] : '';
      if (!formula) return cell;
      // Only a column this run actually wrote may replace a formula.
      return (touchedRow && owned[c]) ? cell : formula;
    });
  });
}

/**
 * Creates the invoice Google Doc. Every money figure goes through formatMoney
 * so the document currency is the one on the page.
 */
function createInvoiceDocument(config, prepared, invoiceNumber, settings) {
  try {
    const currency = prepared.currency;
    const perLineTax = prepared.tax.enabled && Number(prepared.tax.rate) > 0 && prepared.tax.appliesTo === 'line';

    const doc = DocumentApp.create(`Invoice ${invoiceNumber} - ${config.clientName}`);
    const body = doc.getBody();
    body.clear();

    const title = body.appendParagraph(`INVOICE ${invoiceNumber}`);
    title.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    title.getChild(0).asText().setFontSize(24).setBold(true);

    body.appendParagraph('');

    if (settings.companyName) {
      body.appendParagraph(settings.companyName).getChild(0).asText().setBold(true).setFontSize(16);
    }
    if (settings.companyAddress) body.appendParagraph(settings.companyAddress);
    if (settings.companyEmail) body.appendParagraph(settings.companyEmail);

    body.appendParagraph('');

    const invoiceDate = Utilities.formatDate(new Date(), userTimeZone_(), 'yyyy-MM-dd');
    body.appendParagraph(`Invoice Date: ${invoiceDate}`);
    body.appendParagraph(`Due Date: ${config.dueDate || invoiceDate}`);
    body.appendParagraph(`Currency: ${currency.code} — ${currency.name}`);

    body.appendParagraph('');

    body.appendParagraph('Bill To:').getChild(0).asText().setBold(true);
    body.appendParagraph(config.clientName);
    if (config.clientAddress) body.appendParagraph(config.clientAddress);
    if (config.clientEmail) body.appendParagraph(config.clientEmail);

    body.appendParagraph('');

    const columns = ['Date', 'Project', 'Description', 'Hours', 'Rate'];
    if (perLineTax) columns.push(prepared.tax.label);
    columns.push('Amount');

    const table = body.appendTable();
    const headerRow = table.appendTableRow();
    columns.forEach(function (label) {
      headerRow.appendTableCell(label).getChild(0).asText().setBold(true);
    });

    prepared.entries.forEach(function (entry) {
      const row = table.appendTableRow();
      row.appendTableCell(entry.date || '');
      row.appendTableCell(entry.project || '');
      row.appendTableCell(entry.description || '');
      row.appendTableCell(hoursCellText_(entry));
      row.appendTableCell(formatMoney(entry.rate, currency));
      if (perLineTax) row.appendTableCell(formatMoney(entry.taxAmount || 0, currency));
      row.appendTableCell(formatMoney(entry.amount, currency));
    });

    appendTotalsRow_(table, columns.length, 'Subtotal:', prepared.subtotalDisplay, false);
    if (prepared.taxAmount > 0) {
      appendTotalsRow_(table, columns.length, prepared.taxDescription + ':', prepared.taxAmountDisplay, false);
    }
    appendTotalsRow_(table, columns.length, 'Total:', prepared.totalDisplay, true);

    body.appendParagraph('');
    body.appendParagraph('How this invoice was priced').getChild(0).asText().setBold(true);
    body.appendParagraph('Time rounding: ' + prepared.roundingDescription);
    body.appendParagraph('Tax: ' + prepared.taxDescription +
      (prepared.tax.enabled && Number(prepared.tax.rate) > 0
        ? ' (applied per ' + (prepared.tax.appliesTo === 'line' ? 'line item' : 'invoice') + ')'
        : ''));
    prepared.rateRulesUsed.forEach(function (rule) {
      body.appendParagraph('• ' + rule.source + ' — ' + rule.entries +
        ' entr' + (rule.entries === 1 ? 'y' : 'ies') + ', ' + rule.hours.toFixed(2) + ' billed hours');
    });

    if (config.paymentTerms) {
      body.appendParagraph('');
      body.appendParagraph('Payment Terms:').getChild(0).asText().setBold(true);
      body.appendParagraph(config.paymentTerms);
    }

    if (config.notes) {
      body.appendParagraph('');
      body.appendParagraph('Notes:').getChild(0).asText().setBold(true);
      body.appendParagraph(config.notes);
    }

    // Must be flushed to Drive before it can be exported as PDF
    doc.saveAndClose();

    return doc;

  } catch (error) {
    console.error('Error creating invoice document:', error);
    return null;
  }
}

/**
 * "1.25" normally, "1.20 → 1.25" when rounding changed the figure, so the
 * client can see exactly what was added.
 */
function hoursCellText_(entry) {
  const raw = entry.rawHours;
  const billed = entry.billedHours;
  if (raw === null || billed === null) return '—';
  if (Math.abs(raw - billed) < 0.0001) return billed.toFixed(2);
  return raw.toFixed(2) + ' → ' + billed.toFixed(2);
}

function appendTotalsRow_(table, columnCount, label, value, emphasise) {
  const row = table.appendTableRow();
  for (let i = 0; i < columnCount - 2; i++) row.appendTableCell('');
  const labelCell = row.appendTableCell(label).getChild(0).asText().setBold(true);
  const valueCell = row.appendTableCell(value).getChild(0).asText().setBold(true);
  if (emphasise) {
    labelCell.setFontSize(14);
    valueCell.setFontSize(14);
  }
}

/**
 * Exports the invoice document as a PDF file saved next to it in Drive.
 * Returns the Drive File (not a Blob) so the id can travel to the client.
 */
function createInvoicePDF(doc) {
  try {
    const docFile = DriveApp.getFileById(doc.getId());
    const blob = docFile.getAs(MimeType.PDF).setName(`${doc.getName()}.pdf`);

    const parents = docFile.getParents();
    const folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

    return folder.createFile(blob);

  } catch (error) {
    console.error('Error creating PDF:', error);
    return null;
  }
}

/**
 * Saves invoice record
 */
function saveInvoiceRecord(invoice) {
  try {
    const sheet = getOrCreateInvoicesSheet();
    const headers = readHeaders_(sheet);

    const values = {
      'Invoice #': invoice.invoiceNumber,
      'Client Name': invoice.clientName,
      'Client Email': invoice.clientEmail,
      'Date Generated': invoice.dateGenerated instanceof Date ? invoice.dateGenerated : new Date(invoice.dateGenerated),
      'Currency': invoice.currencyCode,
      'Subtotal': invoice.subtotal,
      'Tax Label': invoice.taxLabel,
      'Tax Amount': invoice.taxAmount,
      'Total Amount': invoice.totalAmount,
      'Line Items': invoice.entries,
      'Status': 'Generated',
      'Document ID': invoice.documentId,
      'PDF File ID': invoice.pdfFileId || '',
      'Payment Date': ''
    };

    const row = headers.map(header => (header in values ? values[header] : ''));
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);

  } catch (error) {
    console.error('Error saving invoice record:', error);
  }
}

/**
 * Looks up one invoice row by number
 */
function getInvoiceRow_(invoiceNumber) {
  const sheet = getOrCreateInvoicesSheet();
  const values = sheet.getDataRange().getValues();
  const headers = values[0];

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === invoiceNumber) {
      const record = {};
      headers.forEach((header, index) => { record[header] = values[i][index]; });
      return { sheet: sheet, headers: headers, rowIndex: i + 1, record: record };
    }
  }

  return null;
}

/**
 * Gets invoice records
 */
function getInvoiceRecords() {
  try {
    const sheet = getOrCreateInvoicesSheet();
    const values = sheet.getDataRange().getValues();

    if (values.length <= 1) return [];

    const headers = values[0];
    return values.slice(1).map(row => {
      const record = {};
      headers.forEach((header, index) => { record[header] = row[index]; });
      return record;
    });

  } catch (error) {
    console.error('Error getting invoice records:', error);
    return [];
  }
}

/**
 * Emails an invoice to a client. The status only becomes "Sent" once GmailApp
 * has actually accepted the message.
 */
function emailInvoice(invoiceNumber, recipientEmail, subject, message) {
  try {
    const recipient = String(recipientEmail || '').trim();
    if (!/^[^@\s]+@[^@\s.]+\.[^@\s]+$/.test(recipient)) {
      return { success: false, error: 'A valid recipient email address is required.' };
    }

    const found = getInvoiceRow_(invoiceNumber);
    if (!found) {
      return { success: false, error: `Invoice ${invoiceNumber} was not found.` };
    }

    // The PDF lives in Drive — look it up server-side rather than expecting the
    // client to hand a Blob back (Blobs cannot cross google.script.run).
    let pdfBlob = null;
    const pdfFileId = found.record['PDF File ID'];

    if (pdfFileId) {
      try {
        pdfBlob = DriveApp.getFileById(pdfFileId).getBlob();
      } catch (e) {
        pdfBlob = null;
      }
    }

    if (!pdfBlob && found.record['Document ID']) {
      try {
        pdfBlob = DriveApp.getFileById(found.record['Document ID'])
          .getAs(MimeType.PDF)
          .setName(`Invoice ${invoiceNumber}.pdf`);
      } catch (e) {
        pdfBlob = null;
      }
    }

    if (!pdfBlob) {
      return { success: false, error: 'The invoice PDF could not be found in Drive. Regenerate the invoice and try again.' };
    }

    const fullSubject = subject || `Invoice ${invoiceNumber}`;
    const fullMessage = message || `Please find attached invoice ${invoiceNumber}.`;

    GmailApp.sendEmail(recipient, fullSubject, fullMessage, {
      attachments: [pdfBlob]
    });

    // Status is only changed once the send has succeeded.
    const statusUpdate = updateInvoiceStatus(invoiceNumber, 'Sent');

    return {
      success: true,
      message: `Invoice ${invoiceNumber} emailed to ${recipient}`,
      statusRecorded: statusUpdate.success === true,
      statusError: statusUpdate.success === true ? '' : statusUpdate.error
    };

  } catch (error) {
    console.error('Error emailing invoice:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Updates invoice status by header name rather than a hardcoded column.
 */
function updateInvoiceStatus(invoiceNumber, status) {
  try {
    const found = getInvoiceRow_(invoiceNumber);
    if (!found) {
      return { success: false, error: `Invoice ${invoiceNumber} was not found.` };
    }
    const column = found.headers.indexOf('Status');
    if (column === -1) {
      return { success: false, error: 'The Invoices sheet has no Status column.' };
    }
    found.sheet.getRange(found.rowIndex, column + 1).setValue(status);
    return { success: true, invoiceNumber: invoiceNumber, status: status };
  } catch (error) {
    console.error('Error updating invoice status:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Include function for HTML templating
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Menu wrapper for importCalendarEvents.
 *
 * importCalendarEvents is a sidebar API function: it hands a result object back to
 * google.script.run. Wired straight to a menu item that object went nowhere,
 * so clicking "Import Calendar Events" did nothing the user could see, including
 * when it failed. This reports the outcome either way.
 */
function importCalendarEventsFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var result;

  try {
    result = importCalendarEvents();
  } catch (error) {
    ui.alert('Import Calendar Events', 'That did not finish: ' + (error && error.message ? error.message : error), ui.ButtonSet.OK);
    return;
  }

  // A declined confirmation is the user's own answer, not something to report back at them.
  if (result && result.cancelled) return;

  if (result && result.success === false) {
    ui.alert('Import Calendar Events', String(result.error || result.message || 'That did not complete.'), ui.ButtonSet.OK);
    return;
  }

  var note = result && (result.message || result.summary);
  ui.alert('Import Calendar Events', String(note || 'Done.'), ui.ButtonSet.OK);
}


/**
 * The timezone the user is actually looking at.
 *
 * Session.getScriptTimeZone() returns whatever the manifest pins, which is one
 * fixed zone for everyone. Rendering a date with it shows the wrong time to
 * every user outside that zone, and near midnight the wrong DAY — a wrong
 * invoice date, a wrong due date. The spreadsheet's own timezone is the one the
 * user set and the one the sheet displays, so dates are rendered in that.
 *
 * The script zone is used only where there is no active spreadsheet at all (an
 * installable trigger, an API execution), because nothing better exists there.
 */
function userTimeZone_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSpreadsheetTimeZone();
  } catch (error) {
    // no active spreadsheet; fall back below
  }
  return Session.getScriptTimeZone();
}


/**
 * Runs once, the moment the add-on is installed.
 *
 * Without this the menu only appears the next time the file is opened, so a
 * new user installs the add-on, looks at an unchanged spreadsheet, and
 * reasonably concludes it is broken. onOpen builds the same menu, so this
 * simply runs it now.
 */
function onInstall(e) {
  onOpen(e);
}
