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

var CALCUVOICE_VERSION = '1.1.0';
var TIMESHEET_SHEET_NAME = 'Timesheet';
var INVOICES_SHEET_NAME = 'Invoices';

var SIDEBAR_TABS = ['import', 'timesheet', 'invoice', 'projects'];
var MAX_ENTRY_HOURS = 24;
var MAX_IMPORT_DAYS = 366;
var SIDEBAR_ENTRY_LIMIT = 100;
var RECENT_INVOICE_LIMIT = 20;
var INVOICE_STATUSES = ['Generated', 'Sent', 'Paid', 'Cancelled'];
var EMAIL_PATTERN = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;

var TIMESHEET_HEADERS = [
  'Date', 'Start Time', 'End Time',
  'Raw Duration (hrs)', 'Billed Duration (hrs)',
  'Client', 'Project', 'Description',
  'Rate Override', 'Rate Applied', 'Amount', 'Rate Source',
  'Billable', 'Invoiced', 'Invoice #', 'Calendar Event ID'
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
  'Status', 'Document ID', 'PDF File ID', 'Payment Date', 'Due Date', 'Sent Date'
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
 * Shows the main sidebar interface.
 * @param {string=} tab import, timesheet, invoice or projects (default import)
 */
function showSidebar(tab) {
  const template = HtmlService.createTemplateFromFile('Sidebar');
  template.initialTab = SIDEBAR_TABS.indexOf(tab) === -1 ? 'import' : tab;
  SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('Calcuvoice - Time Tracker'));
}

/**
 * Menu entry for invoicing.
 * generateInvoice() needs a client and a date range, which only the sidebar collects, so the
 * menu opens the sidebar on the Invoice tab instead of calling it with nothing.
 */
function openInvoiceBuilder() {
  showSidebar('invoice');
}

/**
 * Shows information about the add-on
 */
function showAbout() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Calcuvoice',
    'Calcuvoice v' + CALCUVOICE_VERSION + '\n\n' +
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
 * Creates the Timesheet, Rates and Invoices sheets, or brings existing ones up to date.
 *
 * Safe to run any number of times: a sheet that already exists keeps all its rows; missing
 * columns are added to the right of the existing ones, and the money formats are re-applied.
 * A sheet that has one of these names but is not a Calcuvoice sheet is refused, never rebuilt.
 */
function setupCalcuvoiceSheets() {
  const ui = getUiSafe_();
  try {
    const result = withDocumentLock_(function () {
      const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      const created = [];
      [
        { name: TIMESHEET_SHEET_NAME, create: function () { return getOrCreateTimesheetSheet(); } },
        { name: RATES_SHEET_NAME, create: function () { return getOrCreateRatesSheet_(spreadsheet); } },
        { name: INVOICES_SHEET_NAME, create: function () { return getOrCreateInvoicesSheet(); } }
      ].forEach(function (entry) {
        const existed = !!spreadsheet.getSheetByName(entry.name);
        entry.create();
        if (!existed) created.push(entry.name);
      });
      applyMoneyFormats_();
      return created;
    });
    const message = (result.length
      ? 'Created the ' + result.join(', ') + ' sheet' + (result.length === 1 ? '' : 's') + '. '
      : 'The Timesheet, Rates and Invoices sheets were already in place; nothing was erased. ') +
      'Add at least one row to the Rates sheet (Scope = Client or Project) or set a Default Hourly Rate in Settings, otherwise imported time cannot be billed.';
    if (ui) ui.alert('Calcuvoice sheets', message, ui.ButtonSet.OK);
    return { success: true, created: result, message: message };
  } catch (error) {
    const text = error && error.message ? error.message : String(error);
    if (ui) ui.alert('Calcuvoice sheets', text, ui.ButtonSet.OK);
    return { success: false, error: text };
  }
}

/* ------------------------------------------------------------------------- */
/* Settings                                                                   */
/* ------------------------------------------------------------------------- */

/**
 * Gets the settings from the document properties.
 *
 * defaultHourlyRate is null until the user sets one: there is no sensible "typical" rate, and a
 * placeholder here would end up on an invoice. Everything returned is plain data.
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

  const lastInvoiceNumber = Math.max(0, parseInt(properties.getProperty('CV_LAST_INVOICE_NUM') || '0', 10) || 0);
  const invoicePrefix = properties.getProperty('CV_INVOICE_PREFIX') === null ? 'INV' : properties.getProperty('CV_INVOICE_PREFIX');
  const dueDays = parseInt(properties.getProperty('CV_DUE_DAYS') || '30', 10);

  return {
    defaultHourlyRate: isFinite(parsedRate) && parsedRate > 0 ? parsedRate : null,
    currency: currency,
    currencyCode: currency.code,
    invoicePrefix: invoicePrefix,
    nextInvoiceNumber: lastInvoiceNumber + 1,
    nextInvoiceLabel: formatInvoiceNumber_(invoicePrefix, lastInvoiceNumber + 1),
    dueDays: isFinite(dueDays) && dueDays >= 0 && dueDays <= 365 ? dueDays : 30,
    paymentTerms: properties.getProperty('CV_PAYMENT_TERMS') || '',
    companyName: properties.getProperty('CV_COMPANY_NAME') || '',
    companyEmail: companyEmail,
    companyAddress: properties.getProperty('CV_COMPANY_ADDRESS') || '',
    calendarId: properties.getProperty('CV_CALENDAR_ID') || 'primary',
    keywords: keywords,
    tax: getTaxSettings(),
    taxDescription: describeTax(),
    rounding: getRoundingSettings(),
    roundingDescription: describeRounding(),
    lastInvoiceNumber: lastInvoiceNumber
  };
}

/**
 * Saves user settings, including currency, tax and rounding.
 * Any rejected sub-setting aborts the whole save so the dialog never reports success for a value
 * that was not stored.
 */
function saveSettings(settings) {
  try {
    const input = settings || {};
    const properties = PropertiesService.getDocumentProperties();
    const current = getSettings();
    // Fields that are left out keep their current value.
    const value = function (key, fallback) { return input[key] === undefined || input[key] === null ? fallback : input[key]; };

    let rateToStore = null;
    const rateInput = value('defaultHourlyRate', current.defaultHourlyRate === null ? '' : current.defaultHourlyRate);
    if (String(rateInput).trim() !== '') {
      const rate = Number(rateInput);
      if (!isFinite(rate) || rate <= 0 || rate > 1000000) {
        return { success: false, error: 'Default Hourly Rate must be a number greater than zero, or left blank.' };
      }
      rateToStore = rate;
    }

    const invoicePrefix = String(value('invoicePrefix', current.invoicePrefix)).trim();
    if (invoicePrefix.length > 20 || !/^([A-Za-z0-9][A-Za-z0-9_./-]*)?$/.test(invoicePrefix)) {
      return { success: false, error: 'The invoice prefix can have up to 20 letters, digits, dots, dashes, slashes or underscores, starting with a letter or digit.' };
    }
    const nextNumberText = String(value('nextInvoiceNumber', current.nextInvoiceNumber)).trim();
    if (!/^\d{1,9}$/.test(nextNumberText) || Number(nextNumberText) < 1) {
      return { success: false, error: 'The next invoice number must be a whole number of 1 or more.' };
    }
    const dueDaysText = String(value('dueDays', current.dueDays)).trim() || '30';
    if (!/^\d{1,3}$/.test(dueDaysText) || Number(dueDaysText) > 365) {
      return { success: false, error: 'Days until an invoice is due must be a whole number from 0 to 365.' };
    }
    const companyEmail = cleanText_(value('companyEmail', current.companyEmail), 200);
    if (companyEmail && !EMAIL_PATTERN.test(companyEmail)) {
      return { success: false, error: 'Your business email address is not valid.' };
    }

    const currencyResult = setSelectedCurrency(input.currencyCode || getSelectedCurrency().code);
    if (!currencyResult.success) {
      return { success: false, error: 'Currency could not be saved.' };
    }

    const taxResult = setTaxSettings(input.tax || current.tax);
    if (!taxResult.success) {
      return { success: false, error: taxResult.error };
    }

    const roundingResult = setRoundingSettings(input.rounding || current.rounding);
    if (!roundingResult.success) {
      return { success: false, error: roundingResult.error };
    }

    const keywords = normalizeKeywords_(value('keywords', current.keywords));

    properties.setProperties({
      'CV_INVOICE_PREFIX': invoicePrefix,
      'CV_LAST_INVOICE_NUM': String(Number(nextNumberText) - 1),
      'CV_DUE_DAYS': dueDaysText,
      'CV_PAYMENT_TERMS': cleanText_(value('paymentTerms', current.paymentTerms), 200),
      'CV_COMPANY_NAME': cleanText_(value('companyName', current.companyName), 200),
      'CV_COMPANY_EMAIL': companyEmail,
      'CV_COMPANY_ADDRESS': cleanText_(value('companyAddress', current.companyAddress), 500, true),
      'CV_CALENDAR_ID': cleanText_(value('calendarId', current.calendarId), 300) || 'primary',
      'CV_KEYWORDS': JSON.stringify(keywords)
    });

    if (rateToStore === null) {
      properties.deleteProperty('CV_DEFAULT_RATE');
    } else {
      properties.setProperty('CV_DEFAULT_RATE', String(rateToStore));
    }

    // Superseded by CALCUVOICE_CURRENCY / CALCUVOICE_TAX and by the Rates sheet. Removed so a stale
    // value from an older version cannot resurface in a total.
    ['CV_CURRENCY', 'CV_TAX_RATE', 'CV_PROJECT_RATES', 'CV_INVOICE_TEMPLATE'].forEach(function (key) {
      properties.deleteProperty(key);
    });

    applyMoneyFormats_();

    return { success: true, settings: getSettings() };
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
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
 * What the sidebar needs to choose default dates: today in the spreadsheet's time zone (not the
 * browser's), and the saved defaults for the due date and payment terms.
 */
function getSidebarContext() {
  const settings = getSettings();
  return {
    today: todayDay_(userTimeZone_()),
    timeZone: userTimeZone_(),
    dueDays: settings.dueDays,
    paymentTerms: settings.paymentTerms
  };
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

function toBoolean_(value, blankDefault) {
  if (value === true || value === false) return value;
  if (isBlank_(value)) return blankDefault;
  const text = String(value).trim().toLowerCase();
  if (['true', 'yes', 'y', '1', 'x'].indexOf(text) >= 0) return true;
  if (['false', 'no', 'n', '0'].indexOf(text) >= 0) return false;
  return blankDefault;
}

function isDateValue_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function cellText_(value) {
  return isBlank_(value) ? '' : String(value).trim();
}

/** A time of day ('HH:mm') from a Start or End cell: a time value, or text such as 9:30. */
function cellTime_(value, tz) {
  if (isDateValue_(value)) return Utilities.formatDate(value, tz, 'HH:mm');
  const match = /^(\d{1,2}):(\d{2})/.exec(String(isBlank_(value) ? '' : value).trim());
  return match && Number(match[1]) < 24 && Number(match[2]) < 60 ? pad2_(Number(match[1])) + ':' + match[2] : '';
}

/** Hours from a Duration cell: a number, text such as 1.5 or 1:30, or a duration/time value. */
function cellHours_(value, tz) {
  if (typeof value === 'number') return isFinite(value) && value > 0 ? value : 0;
  if (isDateValue_(value)) {
    const parts = Utilities.formatDate(value, tz, 'HH:mm:ss').split(':');
    return Number(parts[0]) + Number(parts[1]) / 60 + Number(parts[2]) / 3600;
  }
  const parsed = parseHoursInput_(value);
  return isFinite(parsed) && parsed > 0 ? parsed : 0;
}

/** Hours between two Start/End cells (times of day that may cross midnight). 0 when they do not say. */
function hoursBetween_(start, end) {
  if (!isDateValue_(start) || !isDateValue_(end)) return 0;
  let hours = (end.getTime() - start.getTime()) / 3600000;
  if (hours < 0 && hours > -24) hours += 24;
  return hours > 0 && hours <= MAX_ENTRY_HOURS ? hours : 0;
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

  const widths = {
    'Date': 100, 'Start Time': 80, 'End Time': 80,
    'Raw Duration (hrs)': 120, 'Billed Duration (hrs)': 130,
    'Client': 150, 'Project': 180, 'Description': 240,
    'Rate Override': 110, 'Rate Applied': 110, 'Amount': 110, 'Rate Source': 260,
    'Billable': 80, 'Invoiced': 80, 'Invoice #': 110, 'Calendar Event ID': 160
  };
  TIMESHEET_HEADERS.forEach(function (header, i) {
    sheet.setColumnWidth(i + 1, widths[header] || 120);
  });
}

/**
 * Gets the timesheet, creating it if absent and adding any headers a sheet from an earlier
 * version is missing. Never clears anything. A sheet that has the name but is not a timesheet
 * (no Date or Project column) is refused instead of being overwritten.
 */
function getOrCreateTimesheetSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(TIMESHEET_SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(TIMESHEET_SHEET_NAME);
    writeTimesheetHeaders_(sheet);
    return sheet;
  }

  const existing = readHeaders_(sheet);
  if (existing.join('') === '' && sheet.getLastRow() <= 1) {
    writeTimesheetHeaders_(sheet);
    return sheet;
  }
  if (existing.indexOf('Date') === -1 && existing.indexOf('Project') === -1) {
    throw new Error('A sheet named "' + TIMESHEET_SHEET_NAME + '" already exists but it does not look like a Calcuvoice timesheet ' +
      '(it has no Date or Project column). Rename it and try again; nothing was changed.');
  }

  ensureHeaders_(sheet, TIMESHEET_HEADERS);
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
  ['Date Generated', 'Payment Date', 'Due Date', 'Sent Date'].forEach(function (name) {
    sheet.getRange(2, index[name] + 1, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd');
  });

  const widths = {
    'Invoice #': 120, 'Client Name': 150, 'Client Email': 200, 'Date Generated': 120,
    'Currency': 90, 'Subtotal': 110, 'Tax Label': 110, 'Tax Amount': 110,
    'Total Amount': 120, 'Line Items': 90, 'Status': 100,
    'Document ID': 200, 'PDF File ID': 200, 'Payment Date': 120, 'Due Date': 110, 'Sent Date': 110
  };
  INVOICE_HEADERS.forEach(function (header, i) {
    sheet.setColumnWidth(i + 1, widths[header] || 120);
  });
}

/**
 * Gets or creates the invoices tracking sheet. Never clears anything; a sheet with the name that
 * has no Invoice # column is refused.
 */
function getOrCreateInvoicesSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(INVOICES_SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(INVOICES_SHEET_NAME);
    writeInvoiceHeaders_(sheet);
    return sheet;
  }

  const existing = readHeaders_(sheet);
  if (existing.join('') === '' && sheet.getLastRow() <= 1) {
    writeInvoiceHeaders_(sheet);
    return sheet;
  }
  if (existing.indexOf('Invoice #') === -1) {
    throw new Error('A sheet named "' + INVOICES_SHEET_NAME + '" already exists but it does not look like a Calcuvoice invoice log ' +
      '(it has no Invoice # column). Rename it and try again; nothing was changed.');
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
 * Rounding is applied at import so the sheet records both the raw duration and the duration that
 * will actually be billed.
 *
 * Skipped, and counted in the result: all-day events, events you declined, events longer than 24
 * hours, events that started before the range, events that do not match the keywords, and events
 * that are already in the Timesheet (each row keeps the Calendar Event ID it came from).
 *
 * @param {{startDate: string, endDate: string, calendarId: string, keywords: (string|Array<string>), client: string}} config
 *     dates as yyyy-MM-dd in the spreadsheet's time zone (the end date is included); defaults to
 *     the last 7 days, the saved calendar and the saved keywords
 * @return {Object} counts of imported and skipped events
 */
function importCalendarEvents(config) {
  try {
    const options = config || {};
    const settings = getSettings();
    const tz = userTimeZone_();
    const today = todayDay_(tz);
    const startDay = options.startDate ? requireDay_(options.startDate, 'start date') : addDays_(today, -6);
    const endDay = options.endDate ? requireDay_(options.endDate, 'end date') : today;
    if (startDay > endDay) {
      return { success: false, error: 'The start date is after the end date.' };
    }
    if (daysBetween_(startDay, endDay) >= MAX_IMPORT_DAYS) {
      return { success: false, error: 'Choose a date range of one year or less.' };
    }
    // No keywords given: use the saved defaults. An empty string or list means "every event".
    const keywords = normalizeKeywords_(options.keywords === undefined || options.keywords === null ? settings.keywords : options.keywords);
    const calendar = getCalendar_(options.calendarId || settings.calendarId);
    if (!calendar) {
      return { success: false, error: 'That calendar was not found or you no longer have access to it. Choose another calendar.' };
    }
    const client = cleanText_(options.client, 200);
    const rangeStart = dayToDate_(startDay, tz);
    const rangeEnd = dayToDate_(addDays_(endDay, 1), tz);
    const events = calendar.getEvents(rangeStart, rangeEnd) || [];
    const rounding = settings.rounding;

    return withDocumentLock_(function () {
      const sheet = getOrCreateTimesheetSheet();
      const index = headerIndexOf_(readHeaders_(sheet));
      const existing = {};
      if (sheet.getLastRow() > 1 && index['Calendar Event ID'] !== undefined) {
        sheet.getRange(2, index['Calendar Event ID'] + 1, sheet.getLastRow() - 1, 1).getValues().forEach(function (row) {
          if (row[0] !== '') existing[String(row[0])] = true;
        });
      }
      const result = { eventsImported: 0, duplicates: 0, allDay: 0, declined: 0, tooLong: 0, notMatching: 0, startDate: startDay, endDate: endDay };
      const items = [];

      events.forEach(function (event) {
        if (event.isAllDayEvent()) {
          result.allDay++;
          return;
        }
        const start = event.getStartTime();
        const end = event.getEndTime();
        if (start.getTime() < rangeStart.getTime() || start.getTime() >= rangeEnd.getTime()) return;
        const rawHours = (end.getTime() - start.getTime()) / 3600000;
        if (!(rawHours > 0)) return;
        if (rawHours > MAX_ENTRY_HOURS) {
          result.tooLong++;
          return;
        }
        if (isDeclined_(event)) {
          result.declined++;
          return;
        }
        const title = String(event.getTitle() || '').trim() || 'Untitled event';
        const eventText = htmlToText_(event.getDescription());
        let project = title;
        let description = eventText.trim();
        if (keywords.length) {
          const keyword = matchKeyword_(keywords, title, eventText);
          if (!keyword) {
            result.notMatching++;
            return;
          }
          project = keyword;
          description = title;
        }
        const eventKey = eventKey_(event, start, tz);
        if (existing[eventKey]) {
          result.duplicates++;
          return;
        }
        existing[eventKey] = true;
        const applied = applyTimeRounding_(rawHours, rounding);
        items.push({
          start: start,
          date: Utilities.formatDate(start, tz, 'yyyy-MM-dd'),
          startTime: Utilities.formatDate(start, tz, 'HH:mm'),
          endTime: Utilities.formatDate(end, tz, 'HH:mm'),
          rawHours: applied.rawHours,
          billedHours: applied.billedHours,
          client: client,
          project: project,
          description: description,
          billable: true,
          invoiced: false,
          eventId: eventKey
        });
      });

      items.sort(function (a, b) { return a.start.getTime() - b.start.getTime(); });
      if (items.length) {
        const added = addToTimesheet(items);
        if (!added.success) return added;
      }

      const rawTotal = items.reduce(function (sum, item) { return sum + (item.rawHours || 0); }, 0);
      const billedTotal = items.reduce(function (sum, item) { return sum + (item.billedHours || 0); }, 0);
      result.success = true;
      result.eventsImported = items.length;
      result.rawHours = roundHours_(rawTotal);
      result.billedHours = roundHours_(billedTotal);
      result.roundingDescription = describeRounding(rounding);
      result.message = importSummary_(result);
      return result;
    });

  } catch (error) {
    console.error('Error importing calendar events:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/** One sentence for the sidebar and the menu: what was imported and what was skipped, and why. */
function importSummary_(result) {
  const skipped = [];
  if (result.duplicates) skipped.push(result.duplicates + ' already imported');
  if (result.allDay) skipped.push(result.allDay + ' all-day');
  if (result.declined) skipped.push(result.declined + ' declined');
  if (result.tooLong) skipped.push(result.tooLong + ' longer than 24 hours');
  if (result.notMatching) skipped.push(result.notMatching + ' not matching the keywords');
  return 'Imported ' + result.eventsImported + ' event' + (result.eventsImported === 1 ? '' : 's') +
    ' (' + result.startDate + ' to ' + result.endDate + ').' + (skipped.length ? ' Skipped: ' + skipped.join(', ') + '.' : '');
}

function getCalendar_(calendarId) {
  const id = String(calendarId || 'primary').trim();
  try {
    return id === 'primary' ? CalendarApp.getDefaultCalendar() : CalendarApp.getCalendarById(id);
  } catch (error) {
    return null;
  }
}

function isDeclined_(event) {
  try {
    return String(event.getMyStatus()) === 'NO';
  } catch (error) {
    return false;
  }
}

/** A key that identifies a calendar event (one per occurrence for recurring events). */
function eventKey_(event, start, tz) {
  let recurring = false;
  try {
    recurring = event.isRecurringEvent();
  } catch (error) {
    recurring = false;
  }
  const id = String(event.getId());
  return recurring ? id + '|' + Utilities.formatDate(start, tz, "yyyy-MM-dd'T'HH:mm") : id;
}

function matchKeyword_(keywords, title, description) {
  const haystacks = [title.toLowerCase(), description.toLowerCase()];
  for (let i = 0; i < keywords.length; i++) {
    const needle = keywords[i].toLowerCase();
    if (haystacks.some(function (text) { return text.indexOf(needle) >= 0; })) return keywords[i];
  }
  return '';
}

/**
 * Appends time entries in one write, laid out by header name so the order of columns on the sheet
 * is what decides where values go. Text is stored as text, and the sheet grows when it is full.
 *
 * Rate Applied, Amount and Rate Source stay blank: the rate is resolved when an invoice is built,
 * not guessed at import time.
 */
function addToTimesheet(entries) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    const headers = readHeaders_(sheet);
    const tz = userTimeZone_();

    const rows = (entries || []).map(function (entry) {
      return headers.map(function (header) {
        switch (header) {
          case 'Date': return entry.date ? dayToDate_(entry.date, tz) : '';
          case 'Start Time': return entry.startTime || '';
          case 'End Time': return entry.endTime || '';
          case 'Raw Duration (hrs)': return entry.rawHours;
          case 'Duration (hrs)': return entry.rawHours;
          case 'Billed Duration (hrs)': return entry.billedHours;
          case 'Client': return sheetText_(entry.client);
          case 'Project': return sheetText_(entry.project);
          case 'Description': return sheetText_(entry.description);
          case 'Rate Override': return isBlank_(entry.rateOverride) ? '' : entry.rateOverride;
          case 'Billable': return entry.billable !== false;
          case 'Invoiced': return entry.invoiced === true;
          case 'Calendar Event ID': return sheetText_(entry.eventId);
          default: return '';
        }
      });
    });

    if (!rows.length) return { success: true, entriesAdded: 0 };

    const firstRow = lastDataRow_(sheet) + 1;
    ensureRowCapacity_(sheet, firstRow + rows.length - 1);
    sheet.getRange(firstRow, 1, rows.length, headers.length).setValues(rows);
    // Checkboxes go on the new rows only: a checkbox in every row of the sheet would count as
    // content, so "the last row" would always be the bottom of the grid.
    const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    ['Billable', 'Invoiced'].forEach(function (name) {
      const column = headers.indexOf(name);
      if (column !== -1) sheet.getRange(firstRow, column + 1, rows.length, 1).setDataValidation(checkbox);
    });
    return { success: true, entriesAdded: rows.length, firstRow: firstRow };
  } catch (error) {
    console.error('Error adding to timesheet:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * The last row that holds a time entry: a row counts when a cell other than the Billable and
 * Invoiced checkboxes has content (checkboxes make getLastRow() report the bottom of the grid).
 */
function lastDataRow_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  const headers = readHeaders_(sheet);
  const width = Math.max(1, headers.length);
  const values = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    for (let c = 0; c < width; c++) {
      if (headers[c] !== 'Billable' && headers[c] !== 'Invoiced' && values[i][c] !== '' && values[i][c] !== null) return i + 2;
    }
  }
  return 1;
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
  const tz = userTimeZone_();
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
      const project = cellText_(cellByHeader_(row, index, 'Project'));
      const description = cellText_(cellByHeader_(row, index, 'Description'));
      if (!dateKey && !project && !description) continue; // blank row

      // Hours typed by hand (1.5, 1:30) are understood; when there is no duration the Start and
      // End times decide, and when there is neither the row is reported instead of guessed.
      const startCell = cellByHeader_(row, index, 'Start Time');
      const endCell = cellByHeader_(row, index, 'End Time');
      let rawHours = cellHours_(cellByHeader_(row, index, 'Raw Duration (hrs)'), tz);
      if (!(rawHours > 0)) rawHours = hoursBetween_(startCell, endCell);
      if (!(rawHours > 0)) rawHours = NaN;
      const storedBilled = cellHours_(cellByHeader_(row, index, 'Billed Duration (hrs)'), tz);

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
        startTime: cellTime_(startCell, tz),
        endTime: cellTime_(endCell, tz),
        rawHours: applied.rawHours,
        billedHours: billedHours,
        roundingNote: applied.note,
        client: cellText_(cellByHeader_(row, index, 'Client')),
        project: project,
        description: description,
        rateOverride: cellByHeader_(row, index, 'Rate Override'),
        // A blank Billable cell counts as billable (a checkbox is never blank); a blank Invoiced
        // cell means not invoiced yet.
        billable: toBoolean_(cellByHeader_(row, index, 'Billable'), true),
        invoiced: toBoolean_(cellByHeader_(row, index, 'Invoiced'), false),
        invoiceNumber: cellText_(cellByHeader_(row, index, 'Invoice #')),
        eventId: cellText_(cellByHeader_(row, index, 'Calendar Event ID'))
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
      entry.dateDisplay = dateKey ? formatDayLong_(dateKey, tz) : '';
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
    const matching = context.entries.filter(function (entry) { return matchesFilters_(entry, filters); });
    // The list shows the newest entries; the totals and the invoice always use all of them.
    const data = matching.slice().sort(function (a, b) {
      if (a.date !== b.date) return a.date < b.date ? 1 : -1;
      return b.row - a.row;
    }).slice(0, SIDEBAR_ENTRY_LIMIT);
    const all = matching;

    let totalRawHours = 0, totalBilledHours = 0, billableHours = 0;
    let billableAmount = 0, uninvoicedAmount = 0;
    const unbillable = [];

    all.forEach(function (entry) {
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
      shownEntries: data.length,
      summary: {
        totalEntries: all.length,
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
 * Finds the entry the sidebar is showing and checks it may still be changed: it must still be at
 * that row with the same date, project and hours, and it must not be on an invoice.
 * @param {number} sheetRow
 * @param {{date: string, project: string, hours: number}=} expected what the sidebar showed
 */
function findEditableEntry_(sheetRow, expected) {
  const row = parseInt(sheetRow, 10);
  if (!isFinite(row) || row < 2) {
    throw new Error('Row ' + sheetRow + ' is not a timesheet data row.');
  }
  const context = readPricedEntries_();
  const entry = context.entries.filter(function (candidate) { return candidate.row === row; })[0];
  if (!entry) {
    throw new Error('That entry no longer exists. Click Refresh and try again.');
  }
  if (expected && (String(expected.date || '') !== entry.date || String(expected.project || '') !== entry.project ||
      Math.abs(Number(expected.hours) - Number(entry.rawHours)) > 1e-6)) {
    throw new Error('This entry was changed in the sheet since the list was loaded. Click Refresh and try again.');
  }
  if (entry.invoiced) {
    throw new Error('This entry is on invoice ' + (entry.invoiceNumber || '(no number)') +
      ' and cannot be changed here. To change it anyway, edit the Timesheet sheet directly.');
  }
  return { entry: entry, sheet: context.sheet, index: context.index };
}

/** Runs a timesheet change and turns an error into {success: false, error} for the sidebar. */
function entryAction_(action) {
  try {
    return withDocumentLock_(action);
  } catch (error) {
    console.error('Timesheet change failed:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * Validates an entry typed in the sidebar and turns it into the values written to the sheet.
 * Give a start and an end time (an end before the start means after midnight), or just the hours.
 */
function normalizeEntryInput_(input, tz) {
  const data = input || {};
  const day = requireDay_(data.date, 'date');
  const startTime = parseTimeText_(data.startTime, 'start time');
  const endTime = parseTimeText_(data.endTime, 'end time');
  const project = cleanText_(data.project, 200);
  if (!project) {
    throw new Error('Enter a project name.');
  }
  let hours;
  if (startTime || endTime) {
    if (!startTime || !endTime) {
      throw new Error('Enter both a start and an end time, or leave both empty and enter the hours.');
    }
    if (startTime === endTime) {
      throw new Error('The end time must be different from the start time.');
    }
    const start = Utilities.parseDate(day + ' ' + startTime, tz, 'yyyy-MM-dd HH:mm');
    let end = Utilities.parseDate(day + ' ' + endTime, tz, 'yyyy-MM-dd HH:mm');
    if (end.getTime() <= start.getTime()) {
      // Finished after midnight: the end time is on the next day.
      end = Utilities.parseDate(addDays_(day, 1) + ' ' + endTime, tz, 'yyyy-MM-dd HH:mm');
    }
    hours = (end.getTime() - start.getTime()) / 3600000;
  } else {
    hours = parseHoursInput_(data.hours);
    if (!isFinite(hours) || hours <= 0) {
      throw new Error('Enter the hours worked (for example 1.5 or 1:30), or a start and an end time.');
    }
  }
  if (hours > MAX_ENTRY_HOURS) {
    throw new Error('An entry can be at most 24 hours. Split longer work into one entry per day.');
  }
  let rateOverride = '';
  if (!isBlank_(data.rateOverride) && String(data.rateOverride).trim() !== '') {
    const text = String(data.rateOverride).trim().replace(/,/g, '');
    rateOverride = /^\d*\.?\d+$/.test(text) ? Number(text) : NaN;
    if (!isFinite(rateOverride) || rateOverride <= 0 || rateOverride > 1000000) {
      throw new Error('Enter a valid hourly rate (a number greater than zero), or leave it empty to use the Rates sheet.');
    }
  }
  return {
    date: day,
    startTime: startTime,
    endTime: endTime,
    rawHours: roundHours_(hours),
    client: cleanText_(data.client, 200),
    project: project,
    description: cleanText_(data.description, 1000),
    rateOverride: rateOverride,
    billable: data.billable !== false && data.billable !== 'false'
  };
}

/**
 * Adds a time entry typed in the sidebar.
 * @param {Object} entry {date, startTime, endTime, hours, client, project, description, rateOverride, billable}
 * @return {{success: boolean, row: number}}
 */
function addTimesheetEntry(entry) {
  return entryAction_(function () {
    const item = normalizeEntryInput_(entry, userTimeZone_());
    item.billedHours = applyTimeRounding_(item.rawHours, getRoundingSettings()).billedHours;
    const added = addToTimesheet([item]);
    if (!added.success) return added;
    return { success: true, row: added.firstRow };
  });
}

/**
 * Changes a time entry from the sidebar. Only the cells of the fields it edits are written.
 * @param {number} sheetRow sheet row of the entry
 * @param {Object} entry new values (same fields as addTimesheetEntry)
 * @param {{date: string, project: string, hours: number}=} expected what the sidebar showed
 * @return {{success: boolean, row: number}}
 */
function updateTimesheetEntry(sheetRow, entry, expected) {
  return entryAction_(function () {
    const found = findEditableEntry_(sheetRow, expected);
    const item = normalizeEntryInput_(entry, userTimeZone_());
    const applied = applyTimeRounding_(item.rawHours, getRoundingSettings());
    const sheet = found.sheet;
    const index = found.index;
    const row = found.entry.row;
    const tz = userTimeZone_();
    const write = function (header, value) {
      if (index[header] !== undefined) sheet.getRange(row, index[header] + 1).setValue(value);
    };
    write('Date', dayToDate_(item.date, tz));
    write('Start Time', item.startTime);
    write('End Time', item.endTime);
    write('Raw Duration (hrs)', item.rawHours);
    if (index['Raw Duration (hrs)'] === undefined) write('Duration (hrs)', item.rawHours);
    write('Billed Duration (hrs)', applied.billedHours);
    write('Client', sheetText_(item.client));
    write('Project', sheetText_(item.project));
    write('Description', sheetText_(item.description));
    write('Rate Override', item.rateOverride);
    write('Billable', item.billable);
    return { success: true, row: row };
  });
}

/**
 * Marks an entry billable or non-billable (Billable checkbox of one timesheet row).
 * @param {number} sheetRow
 * @param {boolean} billable
 * @param {Object=} expected see updateTimesheetEntry
 */
function setEntryBillable(sheetRow, billable, expected) {
  return entryAction_(function () {
    const found = findEditableEntry_(sheetRow, expected);
    if (found.index['Billable'] === undefined) {
      throw new Error('The timesheet has no Billable column.');
    }
    found.sheet.getRange(found.entry.row, found.index['Billable'] + 1).setValue(billable === true);
    return { success: true, row: found.entry.row, billable: billable === true };
  });
}

/**
 * Deletes a time entry that is not on an invoice.
 * @param {number} sheetRow
 * @param {Object=} expected see updateTimesheetEntry
 */
function deleteTimesheetEntry(sheetRow, expected) {
  return entryAction_(function () {
    const found = findEditableEntry_(sheetRow, expected);
    const sheet = found.sheet;
    if (sheet.getMaxRows() > Math.max(sheet.getFrozenRows(), 1) + 1) {
      sheet.deleteRow(found.entry.row);
    } else {
      sheet.getRange(found.entry.row, 1, 1, sheet.getMaxColumns()).clearContent();
    }
    return { success: true, row: found.entry.row };
  });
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
    // Already invoiced time is never put on a second invoice.
    uninvoicedOnly: true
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
 *
 * Everything runs under the document lock so two people cannot take the same invoice number. The
 * number is only used up once the document exists, and the timesheet is only marked invoiced after
 * the document has been created. If the entries changed since the preview (config.expectedTotal
 * and config.expectedEntries), nothing is created.
 */
function generateInvoice(config) {
  try {
    const cfg = Object.assign({}, config || {});
    const clientName = cleanText_(cfg.clientName, 200);
    if (!clientName) {
      return { success: false, error: 'A client name is required to generate an invoice.' };
    }
    const clientEmail = cleanText_(cfg.clientEmail, 200);
    if (clientEmail && !EMAIL_PATTERN.test(clientEmail)) {
      return { success: false, error: 'The client email address is not valid.' };
    }
    const settings = getSettings();
    const tz = userTimeZone_();
    const invoiceDay = todayDay_(tz);
    const dueDay = cleanText_(cfg.dueDate, 20) ? requireDay_(cfg.dueDate, 'due date') : addDays_(invoiceDay, settings.dueDays);
    if (dueDay < invoiceDay) {
      return { success: false, error: 'The due date is before the invoice date (' + invoiceDay + ').' };
    }
    cfg.clientName = clientName;
    cfg.clientEmail = clientEmail;
    cfg.dueDate = dueDay;
    cfg.clientAddress = cleanText_(cfg.clientAddress, 500, true);
    cfg.paymentTerms = cleanText_(isBlank_(cfg.paymentTerms) ? settings.paymentTerms : cfg.paymentTerms, 200);
    cfg.notes = cleanText_(cfg.notes, 1000, true);

    return withDocumentLock_(function () {
      const prepared = prepareInvoice_(cfg);
      if (!prepared.success) return prepared;

      if ((cfg.expectedTotal !== undefined && cfg.expectedTotal !== null && Math.abs(Number(cfg.expectedTotal) - prepared.total) > 0.004) ||
          (cfg.expectedEntries !== undefined && cfg.expectedEntries !== null && Number(cfg.expectedEntries) !== prepared.entries.length)) {
        return {
          success: false,
          error: 'The timesheet changed since the preview (it now has ' + prepared.entries.length + ' entries totalling ' +
            prepared.totalDisplay + '). Nothing was created. Preview the invoice again.'
        };
      }

      const number = nextInvoiceNumber_(settings);
      const invoiceNumber = number.label;
      const invoiceDoc = createInvoiceDocument(cfg, prepared, invoiceNumber, settings);

      const context = readPricedEntries_();
      const entriesWritten = recordInvoicedEntries_(context.sheet, context.index, prepared.entries, invoiceNumber);

      // Blobs cannot cross google.script.run, so the PDF is created server-side and only its Drive
      // id and URL travel back.
      const pdfFile = createInvoicePDF(invoiceDoc);

      saveInvoiceRecord({
        invoiceNumber: invoiceNumber,
        clientName: clientName,
        clientEmail: clientEmail,
        currencyCode: prepared.currency.code,
        subtotal: prepared.subtotal,
        taxLabel: prepared.taxDescription,
        taxAmount: prepared.taxAmount,
        totalAmount: prepared.total,
        entries: prepared.entries.length,
        dateGenerated: new Date(),
        dueDate: dueDay,
        documentId: invoiceDoc.getId(),
        pdfFileId: pdfFile ? pdfFile.getId() : ''
      });
      PropertiesService.getDocumentProperties().setProperty('CV_LAST_INVOICE_NUM', String(number.value));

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
        dueDate: dueDay,
        pdfFileId: pdfFile ? pdfFile.getId() : '',
        pdfUrl: pdfFile ? pdfFile.getUrl() : '',
        pdfGenerated: !!pdfFile
      };
    });

  } catch (error) {
    console.error('Error generating invoice:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * The next free invoice number: after the number saved in Settings and after every number already
 * in the Invoices sheet (so a number is never issued twice, even if the setting was lowered).
 * Nothing is stored here; the caller stores it once the invoice exists.
 * @return {{value: number, label: string}}
 */
function nextInvoiceNumber_(settings) {
  const prefix = settings.invoicePrefix;
  const used = {};
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INVOICES_SHEET_NAME);
  if (sheet && sheet.getLastRow() > 1) {
    const column = readHeaders_(sheet).indexOf('Invoice #');
    if (column !== -1) {
      sheet.getRange(2, column + 1, sheet.getLastRow() - 1, 1).getValues().forEach(function (row) {
        used[String(row[0]).trim()] = true;
      });
    }
  }
  let value = settings.lastInvoiceNumber + 1;
  while (used[formatInvoiceNumber_(prefix, value)]) value++;
  return { value: value, label: formatInvoiceNumber_(prefix, value) };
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
  let doc = null;
  try {
    const currency = prepared.currency;
    const perLineTax = prepared.tax.enabled && Number(prepared.tax.rate) > 0 && prepared.tax.appliesTo === 'line';

    doc = DocumentApp.create(`Invoice ${invoiceNumber} - ${config.clientName}`);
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
    const dates = prepared.entries.map(function (entry) { return entry.date; }).filter(Boolean).sort();
    if (dates.length) {
      body.appendParagraph(`Service period: ${dates[0]}${dates[dates.length - 1] !== dates[0] ? ' to ' + dates[dates.length - 1] : ''}`);
    }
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
    // Do not leave a half-written document in Drive.
    if (doc) {
      try {
        DriveApp.getFileById(doc.getId()).setTrashed(true);
      } catch (cleanupError) {
        console.error('Could not remove the unfinished invoice document:', cleanupError);
      }
    }
    throw new Error('Failed to create the invoice document (' + (error && error.message ? error.message : error) + '). Nothing was marked as invoiced.');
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
 * Saves the invoice record. User text is stored as text.
 */
function saveInvoiceRecord(invoice) {
  const sheet = getOrCreateInvoicesSheet();
  const headers = readHeaders_(sheet);
  const tz = userTimeZone_();

  const values = {
    'Invoice #': sheetText_(invoice.invoiceNumber),
    'Client Name': sheetText_(invoice.clientName),
    'Client Email': sheetText_(invoice.clientEmail),
    'Date Generated': invoice.dateGenerated instanceof Date ? invoice.dateGenerated : new Date(invoice.dateGenerated),
    'Currency': invoice.currencyCode,
    'Subtotal': invoice.subtotal,
    'Tax Label': sheetText_(invoice.taxLabel),
    'Tax Amount': invoice.taxAmount,
    'Total Amount': invoice.totalAmount,
    'Line Items': invoice.entries,
    'Status': 'Generated',
    'Document ID': invoice.documentId,
    'PDF File ID': invoice.pdfFileId || '',
    'Payment Date': '',
    'Due Date': invoice.dueDate ? dayToDate_(invoice.dueDate, tz) : '',
    'Sent Date': ''
  };

  const row = headers.map(function (header) { return header in values ? values[header] : ''; });
  const target = Math.max(sheet.getLastRow(), 1) + 1;
  ensureRowCapacity_(sheet, target);
  sheet.getRange(target, 1, 1, row.length).setValues([row]);
}

/**
 * Looks up one invoice row by number (matched in the Invoice # column, whatever its position).
 */
function getInvoiceRow_(invoiceNumber) {
  const sheet = getOrCreateInvoicesSheet();
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (header) { return String(header).trim(); });
  const column = headers.indexOf('Invoice #');
  const wanted = String(invoiceNumber == null ? '' : invoiceNumber).trim();

  for (let i = 1; i < values.length && column !== -1; i++) {
    if (String(values[i][column]).trim() === wanted) {
      const record = {};
      headers.forEach(function (header, index) { record[header] = values[i][index]; });
      return { sheet: sheet, headers: headers, rowIndex: i + 1, record: record };
    }
  }

  return null;
}

/**
 * The most recent invoices, newest first, as plain data (dates as yyyy-MM-dd) for the sidebar.
 * Reading never creates the Invoices sheet.
 * @return {{success: boolean, invoices: Array<Object>}}
 */
function getInvoiceRecords() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INVOICES_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return { success: true, invoices: [] };

    const tz = userTimeZone_();
    const today = todayDay_(tz);
    const values = sheet.getDataRange().getValues();
    const headers = values[0].map(function (header) { return String(header).trim(); });
    const at = function (row, name) {
      const column = headers.indexOf(name);
      return column === -1 ? '' : row[column];
    };

    const invoices = values.slice(1).map(function (row, i) {
      const number = cellText_(at(row, 'Invoice #'));
      if (!number) return null;
      const code = cellText_(at(row, 'Currency')) || getSelectedCurrency().code;
      const status = cellText_(at(row, 'Status')) || 'Generated';
      const dueDate = toDateKey_(at(row, 'Due Date'));
      const total = Number(at(row, 'Total Amount'));
      const documentId = cellText_(at(row, 'Document ID'));
      return {
        sheetRow: i + 2,
        number: number,
        clientName: cellText_(at(row, 'Client Name')),
        clientEmail: cellText_(at(row, 'Client Email')),
        dateGenerated: toDateKey_(at(row, 'Date Generated')),
        dueDate: dueDate,
        total: isFinite(total) ? total : 0,
        totalDisplay: formatMoney(isFinite(total) ? total : 0, getCurrency(code)),
        currencyCode: code,
        status: status,
        sentDate: toDateKey_(at(row, 'Sent Date')),
        paymentDate: toDateKey_(at(row, 'Payment Date')),
        overdue: !!dueDate && dueDate < today && (status === 'Generated' || status === 'Sent'),
        documentUrl: documentId ? 'https://docs.google.com/document/d/' + documentId + '/edit' : ''
      };
    }).filter(Boolean);

    invoices.sort(function (a, b) { return b.sheetRow - a.sheetRow; });
    return { success: true, invoices: invoices.slice(0, RECENT_INVOICE_LIMIT) };
  } catch (error) {
    console.error('Error getting invoice records:', error);
    return { success: false, error: error && error.message ? error.message : String(error), invoices: [] };
  }
}

/**
 * Subject and message suggested for emailing an invoice, built from its record and the settings.
 * @param {string} invoiceNumber
 * @return {{success: boolean, to: string, subject: string, message: string}}
 */
function getInvoiceEmailDefaults(invoiceNumber) {
  try {
    const found = getInvoiceRow_(invoiceNumber);
    if (!found) return { success: false, error: 'Invoice ' + invoiceNumber + ' was not found.' };
    const settings = getSettings();
    const record = found.record;
    const code = cellText_(record['Currency']) || settings.currency.code;
    const due = toDateKey_(record['Due Date']);
    const lines = [
      'Hello ' + (cellText_(record['Client Name']) || 'there') + ',',
      '',
      'Please find invoice ' + invoiceNumber + ' attached.',
      'Amount due: ' + formatMoney(Number(record['Total Amount']) || 0, getCurrency(code)) + (due ? ', due ' + due : '') + '.'
    ];
    if (settings.paymentTerms) lines.push('Payment terms: ' + settings.paymentTerms + '.');
    lines.push('', 'Thank you,', settings.companyName || '');
    return {
      success: true,
      to: cellText_(record['Client Email']),
      subject: 'Invoice ' + invoiceNumber + (settings.companyName ? ' from ' + settings.companyName : ''),
      message: lines.join('\n').trim()
    };
  } catch (error) {
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * Emails an invoice with its PDF attached, using MailApp (scope script.send_mail: the add-on can
 * send mail but cannot read it). The status only becomes "Sent" once the send has succeeded.
 * @param {string} invoiceNumber
 * @param {string} recipientEmail one address or several separated by commas
 * @param {string=} subject
 * @param {string=} message plain text body
 */
function emailInvoice(invoiceNumber, recipientEmail, subject, message) {
  try {
    const recipient = String(recipientEmail || '').trim();
    if (!isValidEmailList_(recipient)) {
      return { success: false, error: 'A valid recipient email address is required.' };
    }

    const found = getInvoiceRow_(invoiceNumber);
    if (!found) {
      return { success: false, error: 'Invoice ' + invoiceNumber + ' was not found.' };
    }

    const pdfBlob = invoicePdfBlob_(found.record, invoiceNumber);
    if (!pdfBlob) {
      return { success: false, error: 'The invoice PDF could not be found in Drive. Regenerate the invoice and try again.' };
    }

    const recipients = recipient.split(',').map(function (part) { return part.trim(); }).filter(Boolean);
    if (MailApp.getRemainingDailyQuota() < recipients.length) {
      return { success: false, error: 'Your daily email quota is used up. Try again tomorrow, or send the PDF from Drive yourself.' };
    }

    const settings = getSettings();
    const defaults = getInvoiceEmailDefaults(invoiceNumber);
    const options = {
      to: recipients.join(','),
      subject: cleanText_(subject, 200) || defaults.subject,
      body: String(isBlank_(message) ? defaults.message : message).slice(0, 20000),
      attachments: [pdfBlob]
    };
    if (settings.companyName) options.name = settings.companyName;
    if (settings.companyEmail && EMAIL_PATTERN.test(settings.companyEmail)) options.replyTo = settings.companyEmail;
    MailApp.sendEmail(options);

    // The status only changes once the send has succeeded.
    const sentDay = todayDay_(userTimeZone_());
    const statusUpdate = markInvoiceSent_(found, sentDay);

    return {
      success: true,
      message: 'Invoice ' + invoiceNumber + ' emailed to ' + recipients.join(', '),
      statusRecorded: statusUpdate.success === true,
      statusError: statusUpdate.success === true ? '' : statusUpdate.error
    };

  } catch (error) {
    console.error('Error emailing invoice:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * The PDF to attach. The PDF created with the invoice is used, unless the invoice document was
 * edited afterwards: then a fresh PDF is exported from the document.
 */
function invoicePdfBlob_(record, invoiceNumber) {
  let docFile = null;
  let pdfFile = null;
  try {
    docFile = record['Document ID'] ? DriveApp.getFileById(record['Document ID']) : null;
  } catch (e) {
    docFile = null;
  }
  try {
    pdfFile = record['PDF File ID'] ? DriveApp.getFileById(record['PDF File ID']) : null;
  } catch (e) {
    pdfFile = null;
  }
  const edited = docFile && pdfFile && docFile.getLastUpdated().getTime() > pdfFile.getDateCreated().getTime() + 2000;
  if (pdfFile && !edited) return pdfFile.getBlob();
  if (docFile) return docFile.getAs(MimeType.PDF).setName('Invoice ' + invoiceNumber + '.pdf');
  return pdfFile ? pdfFile.getBlob() : null;
}

function isValidEmailList_(text) {
  const parts = String(text).split(',').map(function (part) { return part.trim(); }).filter(Boolean);
  return parts.length > 0 && parts.every(function (part) { return EMAIL_PATTERN.test(part); });
}

/** Records the date an invoice was emailed; a Generated invoice becomes Sent (Paid stays Paid). */
function markInvoiceSent_(found, sentDay) {
  try {
    const tz = userTimeZone_();
    const column = function (name) { return found.headers.indexOf(name); };
    if (column('Sent Date') !== -1) {
      found.sheet.getRange(found.rowIndex, column('Sent Date') + 1).setValue(dayToDate_(sentDay, tz));
    }
    const status = cellText_(found.record['Status']) || 'Generated';
    if (column('Status') === -1) return { success: false, error: 'The Invoices sheet has no Status column.' };
    if (status === 'Generated') found.sheet.getRange(found.rowIndex, column('Status') + 1).setValue('Sent');
    return { success: true };
  } catch (error) {
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * Updates an invoice's status by header name. Marking an invoice Paid records the payment date
 * (today, or paymentDate as yyyy-MM-dd); any other status clears it.
 * @param {string} invoiceNumber
 * @param {string} status Generated, Sent, Paid or Cancelled
 * @param {string=} paymentDate
 */
function updateInvoiceStatus(invoiceNumber, status, paymentDate) {
  try {
    const wanted = INVOICE_STATUSES.filter(function (name) { return name.toLowerCase() === String(status || '').trim().toLowerCase(); })[0];
    if (!wanted) {
      return { success: false, error: 'The status must be one of: ' + INVOICE_STATUSES.join(', ') + '.' };
    }
    const found = getInvoiceRow_(invoiceNumber);
    if (!found) {
      return { success: false, error: 'Invoice ' + invoiceNumber + ' was not found.' };
    }
    const tz = userTimeZone_();
    const column = found.headers.indexOf('Status');
    if (column === -1) {
      return { success: false, error: 'The Invoices sheet has no Status column.' };
    }
    let paidDay = '';
    if (wanted === 'Paid') {
      paidDay = cleanText_(paymentDate, 20) ? requireDay_(paymentDate, 'payment date') : todayDay_(tz);
    }
    found.sheet.getRange(found.rowIndex, column + 1).setValue(wanted);
    const paymentColumn = found.headers.indexOf('Payment Date');
    if (paymentColumn !== -1) {
      found.sheet.getRange(found.rowIndex, paymentColumn + 1).setValue(paidDay ? dayToDate_(paidDay, tz) : '');
    }
    return { success: true, invoiceNumber: invoiceNumber, status: wanted, paymentDate: paidDay };
  } catch (error) {
    console.error('Error updating invoice status:', error);
    return { success: false, error: error && error.message ? error.message : String(error) };
  }
}

/**
 * Include function for HTML templating
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Menu wrapper for importCalendarEvents: imports the last 7 days from the saved calendar with the
 * saved keywords and tells the user what happened, including when it fails. (The sidebar's Import
 * tab lets you choose the dates, calendar, client and keywords.)
 */
function importCalendarEventsFromMenu() {
  const ui = SpreadsheetApp.getUi();
  let result;
  try {
    result = importCalendarEvents();
  } catch (error) {
    ui.alert('Import Calendar Events', 'That did not finish: ' + (error && error.message ? error.message : error), ui.ButtonSet.OK);
    return;
  }
  if (!result || result.success === false) {
    ui.alert('Import Calendar Events', String((result && (result.error || result.message)) || 'That did not complete.'), ui.ButtonSet.OK);
    return;
  }
  ui.alert('Import Calendar Events', result.message + '\n\nOpen the sidebar (Import tab) to choose other dates, a client or keywords.', ui.ButtonSet.OK);
}


/* ------------------------------------------------------------------------- */
/* Small helpers                                                              */
/* ------------------------------------------------------------------------- */

function isBlank_(value) {
  return value === undefined || value === null || value === '';
}

function pad2_(number) {
  return (number < 10 ? '0' : '') + number;
}

/** Trimmed text with a length limit; line breaks are kept only when multiline is true. */
function cleanText_(value, maxLength, multiline) {
  let text = String(isBlank_(value) ? '' : value);
  text = multiline ? text.replace(/\r\n?/g, '\n') : text.replace(/[\r\n\t]+/g, ' ');
  return text.trim().slice(0, maxLength || 1000);
}

/**
 * Keeps user text as text when it is written to a cell: text starting with = + - or @ would become
 * a formula, and text such as "1234", "3/4" or "TRUE" would become a number, a date or a boolean.
 */
function sheetText_(value) {
  const text = String(value === undefined || value === null ? '' : value);
  if (/^[=+\-@']/.test(text) || /^\s*[\d.,]+%?\s*$/.test(text) || /^\s*\d{1,4}[/.-]\d{1,2}([/.-]\d{1,4})?\b/.test(text) || /^\s*(true|false)\s*$/i.test(text)) {
    return "'" + text;
  }
  return text;
}

/** Runs fn while holding this spreadsheet's lock, so two people cannot change the sheets at once. */
function withDocumentLock_(fn) {
  const lock = LockService.getDocumentLock() || LockService.getUserLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Calcuvoice is busy with another change in this spreadsheet. Please try again in a moment.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/** Adds grid rows when the sheet is full (a new sheet has 1,000 rows; writing past them fails). */
function ensureRowCapacity_(sheet, lastRowNeeded) {
  const maxRows = sheet.getMaxRows();
  if (lastRowNeeded > maxRows) sheet.insertRowsAfter(maxRows, lastRowNeeded - maxRows);
}

function isValidDayText_(text) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
  if (!match) return false;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (year < 1900 || year > 2999 || month < 1 || month > 12 || day < 1) return false;
  return day <= new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function requireDay_(value, label) {
  const text = String(isBlank_(value) ? '' : value).trim();
  if (!isValidDayText_(text)) {
    throw new Error('Enter a valid ' + label + ' (YYYY-MM-DD).');
  }
  return text;
}

/** Midnight of a yyyy-MM-dd day in the spreadsheet's time zone. */
function dayToDate_(day, tz) {
  return Utilities.parseDate(day, tz, 'yyyy-MM-dd');
}

function todayDay_(tz) {
  return Utilities.formatDate(new Date(), tz || userTimeZone_(), 'yyyy-MM-dd');
}

/** Calendar arithmetic on yyyy-MM-dd strings (independent of time zones). */
function addDays_(day, days) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(day);
  const date = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]) + days));
  return date.getUTCFullYear() + '-' + pad2_(date.getUTCMonth() + 1) + '-' + pad2_(date.getUTCDate());
}

function daysBetween_(startDay, endDay) {
  const toUtc = function (day) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(day);
    return Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  };
  return Math.round((toUtc(endDay) - toUtc(startDay)) / 86400000);
}

function formatDayLong_(day, tz) {
  return day ? Utilities.formatDate(dayToDate_(day, tz), tz, 'MMMM d, yyyy') : '';
}

function parseTimeText_(value, label) {
  const text = String(isBlank_(value) ? '' : value).trim();
  if (!text) return '';
  const match = /^(\d{1,2}):(\d{2})$/.exec(text);
  if (!match || Number(match[1]) > 23 || Number(match[2]) > 59) {
    throw new Error('Enter the ' + label + ' as HH:MM (24-hour clock), for example 09:30.');
  }
  return pad2_(Number(match[1])) + ':' + match[2];
}

/** Hours typed by a person: 1.5, 1,5 or 1:30. */
function parseHoursInput_(value) {
  if (typeof value === 'number') return value;
  const text = String(isBlank_(value) ? '' : value).trim().replace(',', '.');
  const hoursMinutes = /^(\d{1,2}):([0-5]\d)$/.exec(text);
  if (hoursMinutes) return Number(hoursMinutes[1]) + Number(hoursMinutes[2]) / 60;
  return /^\d*\.?\d+$/.test(text) ? Number(text) : NaN;
}

/** Keywords from a comma-separated string or an array: trimmed, without duplicates. */
function normalizeKeywords_(value) {
  const list = Array.isArray(value) ? value : String(isBlank_(value) ? '' : value).split(',');
  const seen = {};
  const keywords = [];
  list.forEach(function (item) {
    const keyword = cleanText_(item, 100);
    if (keyword && !seen[keyword.toLowerCase()]) {
      seen[keyword.toLowerCase()] = true;
      keywords.push(keyword);
    }
  });
  if (keywords.length > 50) {
    throw new Error('Use at most 50 keywords.');
  }
  return keywords;
}

function formatInvoiceNumber_(prefix, number) {
  const digits = String(number).padStart(4, '0');
  return prefix ? prefix + '-' + digits : digits;
}

function htmlToText_(html) {
  return String(html || '')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, '&');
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
