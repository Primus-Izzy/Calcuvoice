/**
 * Time rounding rules for Calcuvoice.
 *
 * Two independent settings, both stored per document:
 *
 *   roundToMinutes  — round each entry's duration to the nearest 6, 15 or 30
 *                     minutes. 0 means no rounding at all.
 *   minimumMinutes  — the minimum billable increment. An entry that survives
 *                     rounding below this floor is raised to it. 0 means no
 *                     minimum.
 *
 * The default for both is 0: billing more time than actually happened is a
 * choice the user has to make deliberately, not something this add-on assumes.
 * Every caller receives the raw duration alongside the billed duration and a
 * short note saying what changed, so the difference is always visible.
 */

var ROUNDING_PROPERTY_KEY = 'CALCUVOICE_ROUNDING';

var ROUNDING_INCREMENTS = [
  { minutes: 0, label: 'No rounding — bill the exact duration' },
  { minutes: 6, label: 'Nearest 6 minutes (0.1 h)' },
  { minutes: 15, label: 'Nearest 15 minutes (0.25 h)' },
  { minutes: 30, label: 'Nearest 30 minutes (0.5 h)' }
];

var MINIMUM_INCREMENTS = [
  { minutes: 0, label: 'No minimum' },
  { minutes: 6, label: '6 minutes (0.1 h)' },
  { minutes: 15, label: '15 minutes (0.25 h)' },
  { minutes: 30, label: '30 minutes (0.5 h)' },
  { minutes: 60, label: '60 minutes (1 h)' }
];

/**
 * The two option lists a rounding picker needs.
 */
function getRoundingOptions() {
  return {
    increments: ROUNDING_INCREMENTS.map(function (o) { return { minutes: o.minutes, label: o.label }; }),
    minimums: MINIMUM_INCREMENTS.map(function (o) { return { minutes: o.minutes, label: o.label }; })
  };
}

/**
 * Rounding configuration for this document. Never throws: an unreadable or
 * absent value falls back to "no rounding", which bills exactly what happened.
 */
function getRoundingSettings() {
  var stored = null;
  try {
    var raw = PropertiesService.getDocumentProperties().getProperty(ROUNDING_PROPERTY_KEY);
    if (raw) stored = JSON.parse(raw);
  } catch (e) {
    stored = null;
  }

  if (!stored || typeof stored !== 'object') {
    return { roundToMinutes: 0, minimumMinutes: 0, configured: false };
  }

  return {
    roundToMinutes: validRoundingMinutes_(stored.roundToMinutes, ROUNDING_INCREMENTS),
    minimumMinutes: validRoundingMinutes_(stored.minimumMinutes, MINIMUM_INCREMENTS),
    configured: true
  };
}

/**
 * Saves rounding configuration. Rejects values that are not one of the offered
 * increments rather than quietly snapping them to something else.
 */
function setRoundingSettings(settings) {
  var input = settings || {};

  var roundTo = Number(input.roundToMinutes);
  var minimum = Number(input.minimumMinutes);

  if (!isFinite(roundTo) || !isOfferedIncrement_(roundTo, ROUNDING_INCREMENTS)) {
    return {
      success: false,
      error: 'Rounding increment must be one of: ' +
        ROUNDING_INCREMENTS.map(function (o) { return o.minutes; }).join(', ') + ' minutes.'
    };
  }
  if (!isFinite(minimum) || !isOfferedIncrement_(minimum, MINIMUM_INCREMENTS)) {
    return {
      success: false,
      error: 'Minimum billable increment must be one of: ' +
        MINIMUM_INCREMENTS.map(function (o) { return o.minutes; }).join(', ') + ' minutes.'
    };
  }

  PropertiesService.getDocumentProperties().setProperty(ROUNDING_PROPERTY_KEY, JSON.stringify({
    roundToMinutes: roundTo,
    minimumMinutes: minimum
  }));

  return { success: true, settings: getRoundingSettings() };
}

function isOfferedIncrement_(minutes, list) {
  for (var i = 0; i < list.length; i++) {
    if (list[i].minutes === minutes) return true;
  }
  return false;
}

function validRoundingMinutes_(value, list) {
  var n = Number(value);
  return isFinite(n) && isOfferedIncrement_(n, list) ? n : 0;
}

/**
 * Applies the rounding rules to one raw duration in hours.
 *
 * Returns { rawHours, billedHours, note }. A duration that is missing or not a
 * number comes back with nulls and an explanation — it is never guessed at.
 */
function applyTimeRounding_(rawHours, settings) {
  var s = settings && typeof settings === 'object' ? settings : getRoundingSettings();
  var raw = Number(rawHours);

  if (!isFinite(raw) || raw < 0) {
    return { rawHours: null, billedHours: null, note: 'Duration is missing or not a number.' };
  }

  var rawMinutes = raw * 60;
  var minutes = rawMinutes;
  var steps = [];

  var increment = Number(s.roundToMinutes);
  if (isFinite(increment) && increment > 0) {
    minutes = Math.round(minutes / increment) * increment;
    steps.push('rounded to the nearest ' + increment + ' min');
  }

  var minimum = Number(s.minimumMinutes);
  if (rawMinutes > 0 && isFinite(minimum) && minimum > 0 && minutes < minimum) {
    minutes = minimum;
    steps.push('raised to the ' + minimum + ' min minimum');
  }

  return {
    rawHours: roundHours_(raw),
    billedHours: roundHours_(minutes / 60),
    note: steps.length ? steps.join(', ') : 'exact duration'
  };
}

/**
 * Hours to six decimals: enough that minutes x rate rounds to the same cent as the exact figure
 * (four decimals billed a cent too much for, say, 37 minutes at 95 an hour), without float noise.
 */
function roundHours_(hours) {
  var n = Number(hours);
  if (!isFinite(n)) return null;
  return Math.round(n * 1000000) / 1000000;
}

/**
 * A one-line description for the invoice and the sidebar.
 */
function describeRounding(settings) {
  var s = settings && typeof settings === 'object' ? settings : getRoundingSettings();
  var parts = [];

  if (Number(s.roundToMinutes) > 0) {
    parts.push('durations rounded to the nearest ' + Number(s.roundToMinutes) + ' minutes');
  } else {
    parts.push('exact durations, no rounding');
  }

  if (Number(s.minimumMinutes) > 0) {
    parts.push('minimum ' + Number(s.minimumMinutes) + ' minutes billed per entry');
  }

  return parts.join('; ');
}
