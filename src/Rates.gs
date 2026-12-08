/**
 * Billing rates per project or per client.
 *
 * One global hourly rate is wrong for anyone with more than one client, so the
 * rate that applies to a time entry is looked up in the `Rates` sheet when the
 * invoice is built — not baked into the row when it was imported. Rules can be
 * dated, so raising a client's rate in April does not retroactively re-price
 * March.
 *
 * Precedence, most specific first:
 *
 *   1. Rate Override typed on the timesheet row itself
 *   2. Project rule whose Name matches the entry's Project
 *   3. Client rule whose Name matches the entry's Client
 *   4. Default Hourly Rate from Settings
 *
 * Within 2 and 3 the rule with the latest Effective From date that is not in
 * the future relative to the entry wins; a blank Effective From means "always".
 *
 * If none of the four produces a rate, the entry is reported as unbillable and
 * named. Nothing is ever billed at a guessed rate.
 */

var RATES_SHEET_NAME = 'Rates';

var RATE_HEADERS = ['Scope', 'Name', 'Hourly Rate', 'Currency', 'Effective From', 'Notes'];
var RATE_SCOPES = ['Client', 'Project'];

/**
 * Gets the Rates sheet, creating it with headers only when it does not exist. No example rows: a
 * sample rate sitting in a rate table is a number waiting to be invoiced by mistake. An existing
 * sheet keeps every row; one that does not look like a rate table is refused, never rebuilt.
 */
function getOrCreateRatesSheet_(spreadsheet) {
  var sheet = spreadsheet.getSheetByName(RATES_SHEET_NAME);
  if (sheet) {
    var existing = readHeaders_(sheet);
    if (existing.join('') !== '' || sheet.getLastRow() > 1) {
      if (existing.indexOf('Scope') === -1 || existing.indexOf('Name') === -1) {
        throw new Error('A sheet named "' + RATES_SHEET_NAME + '" already exists but it does not look like a Calcuvoice rate table ' +
          '(it has no Scope or Name column). Rename it and try again; nothing was changed.');
      }
      return sheet;
    }
  } else {
    sheet = spreadsheet.insertSheet(RATES_SHEET_NAME);
  }

  var headerRange = sheet.getRange(1, 1, 1, RATE_HEADERS.length);
  headerRange.setValues([RATE_HEADERS]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#f9ab00');
  headerRange.setFontColor('#202124');

  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 90);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 110);
  sheet.setColumnWidth(4, 90);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 260);

  var lastRow = Math.max(2, sheet.getMaxRows());
  sheet.getRange(2, 1, lastRow - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(RATE_SCOPES)
      .setAllowInvalid(false)
      .setHelpText('Scope must be Client or Project.')
      .build());
  sheet.getRange(2, 3, lastRow - 1, 1).setNumberFormat(currencyNumberFormat(getSelectedCurrency()));
  sheet.getRange(2, 5, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd');

  return sheet;
}

/**
 * Reads every rate rule. Rows that cannot be understood are reported in
 * `problems` with their sheet row number instead of being silently dropped or
 * repaired with an assumed value.
 *
 * Safe to call before setup: returns success:false with an explanation rather
 * than throwing.
 */
function getBillingRates() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss ? ss.getSheetByName(RATES_SHEET_NAME) : null;

    if (!sheet) {
      return {
        success: false,
        rates: [],
        problems: [],
        error: 'There is no "' + RATES_SHEET_NAME + '" sheet yet. Choose Extensions > Calcuvoice > Set Up Sheets to create it.'
      };
    }

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: true, rates: [], problems: [], message: 'No billing rates have been entered yet.' };
    }

    var values = sheet.getRange(2, 1, lastRow - 1, RATE_HEADERS.length).getValues();
    var currencyCodes = getCurrencies().map(function (c) { return c.code; });
    var rates = [];
    var problems = [];

    for (var i = 0; i < values.length; i++) {
      var parsed = parseRateRow_(values[i], i + 2, currencyCodes);
      if (parsed.rule) rates.push(parsed.rule);
      else if (parsed.problem) problems.push(parsed.problem);
    }

    return { success: true, rates: rates, problems: problems };

  } catch (error) {
    return { success: false, rates: [], problems: [], error: error.toString() };
  }
}

/**
 * Turns one sheet row into a rule, or into a problem describing exactly what is
 * wrong with it. A completely blank row is neither.
 */
function parseRateRow_(row, sheetRow, currencyCodes) {
  var scopeRaw = String(row[0] == null ? '' : row[0]).trim();
  var name = String(row[1] == null ? '' : row[1]).trim();
  var rateRaw = row[2];
  var currencyRaw = String(row[3] == null ? '' : row[3]).trim().toUpperCase();
  var effectiveRaw = row[4];
  var notes = String(row[5] == null ? '' : row[5]).trim();

  var blank = !scopeRaw && !name && (rateRaw === '' || rateRaw == null) && !currencyRaw && !effectiveRaw && !notes;
  if (blank) return { rule: null, problem: null };

  var scope = normaliseRateScope_(scopeRaw);
  if (!scope) {
    return { rule: null, problem: { row: sheetRow, reason: 'Scope must be "Client" or "Project" (found "' + scopeRaw + '").' } };
  }
  if (!name) {
    return { rule: null, problem: { row: sheetRow, reason: 'Name is empty, so there is nothing for this rate to match.' } };
  }

  var rate = Number(rateRaw);
  if (rateRaw === '' || rateRaw == null || !isFinite(rate) || rate <= 0) {
    return { rule: null, problem: { row: sheetRow, reason: 'Hourly Rate must be a number greater than zero (found "' + rateRaw + '").' } };
  }

  if (!currencyRaw) {
    return { rule: null, problem: { row: sheetRow, reason: 'Currency is empty. Enter the currency code this rate is quoted in.' } };
  }
  if (currencyCodes.indexOf(currencyRaw) === -1) {
    return { rule: null, problem: { row: sheetRow, reason: 'Currency "' + currencyRaw + '" is not one Calcuvoice knows about.' } };
  }

  var effectiveKey = '';
  if (effectiveRaw !== '' && effectiveRaw != null) {
    effectiveKey = toDateKey_(effectiveRaw);
    if (!effectiveKey) {
      return { rule: null, problem: { row: sheetRow, reason: 'Effective From is not a date Calcuvoice can read (found "' + effectiveRaw + '"). Leave it blank for "always".' } };
    }
  }

  return {
    rule: {
      row: sheetRow,
      scope: scope,
      name: name,
      key: name.toLowerCase(),
      rate: rate,
      currencyCode: currencyRaw,
      effectiveFrom: effectiveKey,
      notes: notes
    },
    problem: null
  };
}

function normaliseRateScope_(value) {
  var wanted = String(value || '').trim().toLowerCase();
  for (var i = 0; i < RATE_SCOPES.length; i++) {
    if (RATE_SCOPES[i].toLowerCase() === wanted) return RATE_SCOPES[i];
  }
  return '';
}

/**
 * Replaces the whole rate table with the rows the user submitted.
 *
 * Validation is all-or-nothing: if any row is unusable nothing is written and
 * every offending row is named, so a half-saved rate table can never be what
 * an invoice is priced from.
 */
function saveBillingRates(rows) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss ? ss.getSheetByName(RATES_SHEET_NAME) : null;
    if (!sheet) {
      return { success: false, error: 'There is no "' + RATES_SHEET_NAME + '" sheet yet. Choose Extensions > Calcuvoice > Set Up Sheets first.' };
    }

    var input = Array.isArray(rows) ? rows : [];
    var currencyCodes = getCurrencies().map(function (c) { return c.code; });
    var rowErrors = [];
    var clean = [];

    for (var i = 0; i < input.length; i++) {
      var r = input[i] || {};
      var candidate = [r.scope, r.name, r.rate, r.currencyCode, r.effectiveFrom, r.notes];
      var parsed = parseRateRow_(candidate, i + 1, currencyCodes);
      if (parsed.problem) {
        rowErrors.push('Row ' + (i + 1) + ': ' + parsed.problem.reason);
      } else if (parsed.rule) {
        clean.push(parsed.rule);
      }
    }

    if (rowErrors.length) {
      return {
        success: false,
        error: 'Nothing was saved. ' + rowErrors.length + ' row' + (rowErrors.length === 1 ? '' : 's') + ' could not be used.',
        rowErrors: rowErrors
      };
    }

    var existingRows = sheet.getLastRow() - 1;
    // Rows that cannot be read as a rate (a typo in Scope, a text rate, ...) are not shown in the
    // dialog, so they are kept below the saved rates exactly as they are instead of being erased.
    var unreadable = [];
    if (existingRows > 0) {
      var existingRange = sheet.getRange(2, 1, existingRows, RATE_HEADERS.length);
      var existing = existingRange.getValues();
      var existingFormulas = existingRange.getFormulas();
      existing.forEach(function (row, i) {
        if (parseRateRow_(row, i + 2, currencyCodes).problem) {
          // A formula stays a formula instead of being frozen into the value it showed.
          unreadable.push(row.map(function (cell, c) { return existingFormulas[i][c] || cell; }));
        }
      });
      sheet.getRange(2, 1, existingRows, RATE_HEADERS.length).clearContent();
    }

    var values = clean.map(function (rule) {
      return [rule.scope, sheetText_(rule.name), rule.rate, rule.currencyCode, rule.effectiveFrom, sheetText_(rule.notes)];
    }).concat(unreadable);
    if (values.length) {
      ensureRowCapacity_(sheet, values.length + 1);
      sheet.getRange(2, 1, values.length, RATE_HEADERS.length).setValues(values);
    }

    return { success: true, saved: clean.length, kept: unreadable.length, cleared: existingRows };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Groups rules by scope and lower-cased name so resolution is a lookup rather
 * than a scan per entry.
 */
function buildRateIndex_(rules) {
  var index = { Client: {}, Project: {} };
  (rules || []).forEach(function (rule) {
    var bucket = index[rule.scope];
    if (!bucket) return;
    if (!bucket[rule.key]) bucket[rule.key] = [];
    bucket[rule.key].push(rule);
  });
  return index;
}

/**
 * Picks the rule in effect on `dateKey`: the latest Effective From that is not
 * after the entry. Later sheet rows win ties, so a correction added below an
 * older row takes effect.
 */
function ruleInEffect_(rules, dateKey) {
  var best = null;
  var future = 0;
  (rules || []).forEach(function (rule) {
    if (rule.effectiveFrom && dateKey && rule.effectiveFrom > dateKey) { future++; return; }
    if (rule.effectiveFrom && !dateKey) { future++; return; }
    if (!best) { best = rule; return; }
    var a = rule.effectiveFrom || '';
    var b = best.effectiveFrom || '';
    if (a > b || (a === b && rule.row >= best.row)) best = rule;
  });
  return { rule: best, futureOnly: !best && future > 0 };
}

/**
 * Resolves the hourly rate for one entry.
 *
 * `options` needs { defaultRate: number|null, currencyCode: string }.
 * Returns { rate, source, rule, error }. When `rate` is null the entry cannot
 * be billed and `error` says why in words the user can act on.
 */
function resolveEntryRate_(entry, rateIndex, options) {
  var opts = options || {};
  var documentCurrency = String(opts.currencyCode || '').toUpperCase();
  var dateKey = toDateKey_(entry.date);

  var override = Number(entry.rateOverride);
  if (entry.rateOverride !== '' && entry.rateOverride != null && isFinite(override) && override > 0) {
    return {
      rate: override,
      source: 'Rate Override on timesheet row ' + entry.row,
      rule: null,
      error: ''
    };
  }

  var attempts = [
    { scope: 'Project', value: entry.project },
    { scope: 'Client', value: entry.client }
  ];

  var futureNotes = [];

  for (var i = 0; i < attempts.length; i++) {
    var scope = attempts[i].scope;
    var name = String(attempts[i].value == null ? '' : attempts[i].value).trim();
    if (!name) continue;

    var bucket = (rateIndex && rateIndex[scope]) ? rateIndex[scope][name.toLowerCase()] : null;
    if (!bucket || !bucket.length) continue;

    var picked = ruleInEffect_(bucket, dateKey);
    if (!picked.rule) {
      if (picked.futureOnly) {
        futureNotes.push('every ' + scope.toLowerCase() + ' rate for "' + name + '" starts after this entry\'s date');
      }
      continue;
    }

    if (picked.rule.currencyCode !== documentCurrency) {
      return {
        rate: null,
        source: '',
        rule: picked.rule,
        error: 'The ' + scope.toLowerCase() + ' rate for "' + picked.rule.name + '" (Rates row ' + picked.rule.row +
          ') is quoted in ' + picked.rule.currencyCode + ', but this document bills in ' + documentCurrency +
          '. Calcuvoice will not convert it silently — restate the rate in ' + documentCurrency + ' or change the document currency.'
      };
    }

    return {
      rate: picked.rule.rate,
      source: describeRateRule_(picked.rule),
      rule: picked.rule,
      error: ''
    };
  }

  var fallback = Number(opts.defaultRate);
  if (opts.defaultRate !== '' && opts.defaultRate != null && isFinite(fallback) && fallback > 0) {
    return {
      rate: fallback,
      source: 'Default Hourly Rate in Settings',
      rule: null,
      error: ''
    };
  }

  var reason = 'No billing rate applies to this entry.';
  if (futureNotes.length) reason += ' ' + futureNotes.join('; ') + '.';
  reason += ' Add a Project or Client rate on the Rates sheet, type a Rate Override on the row, or set a Default Hourly Rate in Settings.';

  return { rate: null, source: '', rule: null, error: reason };
}

/**
 * The human-readable "this is the rule that priced you" line printed on the
 * invoice.
 */
function describeRateRule_(rule) {
  if (!rule) return '';
  var text = rule.scope + ' rate — "' + rule.name + '" — ' +
    formatMoney(rule.rate, getCurrency(rule.currencyCode)) + '/hr (Rates row ' + rule.row + ')';
  if (rule.effectiveFrom) text += ', effective from ' + rule.effectiveFrom;
  if (rule.notes) text += ' — ' + rule.notes;
  return text;
}
