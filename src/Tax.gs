/**
 * Configurable tax, shared across the money add-ons.
 *
 * There is no single correct tax regime, so nothing here is hardcoded to one
 * country. The rate and the label are both configurable, a short list of real
 * presets is offered, and the default is **no tax** — guessing a rate on the
 * user's behalf would be inventing a number.
 *
 * Rates are stored as percentages (7.5 means 7.5%). Presets whose rate is null
 * are ones that genuinely vary (US sales tax by state and city), so the user
 * must supply the figure themselves rather than be handed a fabricated one.
 *
 * This file is self-contained so it can be copied into other projects unchanged
 * apart from TAX_PROPERTY_KEY.
 */

var TAX_PROPERTY_KEY = 'CALCUVOICE_TAX';

var TAX_PRESETS = [
  { id: 'none', label: 'No tax', rate: 0, region: 'Default — nothing is added' },
  { id: 'ng-vat', label: 'VAT', rate: 7.5, region: 'Nigeria' },
  { id: 'gh-vat', label: 'VAT', rate: 15, region: 'Ghana' },
  { id: 'ke-vat', label: 'VAT', rate: 16, region: 'Kenya' },
  { id: 'za-vat', label: 'VAT', rate: 15, region: 'South Africa' },
  { id: 'uk-vat', label: 'VAT', rate: 20, region: 'United Kingdom' },
  { id: 'ie-vat', label: 'VAT', rate: 23, region: 'Ireland' },
  { id: 'de-ust', label: 'USt', rate: 19, region: 'Germany' },
  { id: 'fr-tva', label: 'TVA', rate: 20, region: 'France' },
  { id: 'nl-btw', label: 'BTW', rate: 21, region: 'Netherlands' },
  { id: 'ae-vat', label: 'VAT', rate: 5, region: 'United Arab Emirates' },
  { id: 'sa-vat', label: 'VAT', rate: 15, region: 'Saudi Arabia' },
  { id: 'in-gst-5', label: 'GST 5%', rate: 5, region: 'India — 5% slab' },
  { id: 'in-gst-12', label: 'GST 12%', rate: 12, region: 'India — 12% slab' },
  { id: 'in-gst-18', label: 'GST 18%', rate: 18, region: 'India — 18% slab' },
  { id: 'in-gst-28', label: 'GST 28%', rate: 28, region: 'India — 28% slab' },
  { id: 'au-gst', label: 'GST', rate: 10, region: 'Australia' },
  { id: 'nz-gst', label: 'GST', rate: 15, region: 'New Zealand' },
  { id: 'sg-gst', label: 'GST', rate: 9, region: 'Singapore' },
  { id: 'ca-gst', label: 'GST', rate: 5, region: 'Canada — federal only, add PST/HST yourself' },
  { id: 'us-sales', label: 'Sales tax', rate: null, region: 'United States — varies by state and city, enter your own rate' },
  { id: 'custom', label: 'Tax', rate: null, region: 'Custom — your own label and rate' }
];

var TAX_APPLIES_TO = ['invoice', 'line'];

/**
 * The preset list for a picker. Presets with a null rate need the user to type
 * one; the UI shows that rather than filling in a made-up figure.
 */
function getTaxPresets() {
  return TAX_PRESETS.map(function (p) {
    return {
      id: p.id,
      label: p.label,
      rate: p.rate,
      region: p.region,
      needsRate: p.rate === null
    };
  });
}

function getTaxPreset(id) {
  var wanted = String(id || '');
  for (var i = 0; i < TAX_PRESETS.length; i++) {
    if (TAX_PRESETS[i].id === wanted) return TAX_PRESETS[i];
  }
  return null;
}

/**
 * Tax configuration for this document. Defaults to no tax, which is the only
 * honest default when the user's country is unknown.
 */
function getTaxSettings() {
  var raw = PropertiesService.getDocumentProperties().getProperty(TAX_PROPERTY_KEY);
  var stored = null;
  if (raw) {
    try {
      stored = JSON.parse(raw);
    } catch (e) {
      stored = null;
    }
  }

  if (!stored || typeof stored !== 'object') {
    return {
      enabled: false,
      presetId: 'none',
      label: 'No tax',
      rate: 0,
      appliesTo: 'invoice',
      configured: false
    };
  }

  var rate = Number(stored.rate);
  return {
    enabled: stored.enabled === true,
    presetId: String(stored.presetId || 'custom'),
    label: String(stored.label || 'Tax'),
    rate: isFinite(rate) ? rate : 0,
    appliesTo: TAX_APPLIES_TO.indexOf(stored.appliesTo) === -1 ? 'invoice' : stored.appliesTo,
    configured: true
  };
}

/**
 * Saves tax configuration. Rejects anything that would silently produce a wrong
 * total: a missing label, a non-numeric rate, or a rate outside 0-100.
 */
function setTaxSettings(settings) {
  var input = settings || {};
  var presetId = String(input.presetId || 'none');

  if (presetId === 'none' || input.enabled === false) {
    PropertiesService.getDocumentProperties().setProperty(TAX_PROPERTY_KEY, JSON.stringify({
      enabled: false, presetId: 'none', label: 'No tax', rate: 0,
      appliesTo: TAX_APPLIES_TO.indexOf(input.appliesTo) === -1 ? 'invoice' : input.appliesTo
    }));
    return { success: true, settings: getTaxSettings() };
  }

  var preset = getTaxPreset(presetId);
  if (!preset) {
    return { success: false, error: 'Unknown tax preset: ' + presetId };
  }

  var label = String(input.label == null ? '' : input.label).trim() || preset.label;
  if (!label) {
    return { success: false, error: 'A tax label is required (for example VAT, GST or Sales tax).' };
  }

  var rate = input.rate === '' || input.rate == null ? preset.rate : Number(input.rate);
  if (rate === null || rate === undefined || !isFinite(rate)) {
    return {
      success: false,
      error: 'This preset has no fixed rate (' + preset.region + '). Enter the rate that applies to you.'
    };
  }
  if (rate < 0 || rate > 100) {
    return { success: false, error: 'Tax rate must be between 0 and 100 percent.' };
  }

  var appliesTo = TAX_APPLIES_TO.indexOf(input.appliesTo) === -1 ? 'invoice' : input.appliesTo;

  PropertiesService.getDocumentProperties().setProperty(TAX_PROPERTY_KEY, JSON.stringify({
    enabled: rate > 0,
    presetId: presetId,
    label: label,
    rate: rate,
    appliesTo: appliesTo
  }));

  return { success: true, settings: getTaxSettings() };
}

/**
 * Tax on a base amount at a percentage rate. Returns 0 for anything that is not
 * a usable pair of numbers rather than NaN, which would poison a total.
 */
function taxAmountFor(base, ratePercent) {
  var amount = Number(base);
  var rate = Number(ratePercent);
  if (!isFinite(amount) || !isFinite(rate) || rate <= 0) return 0;
  return amount * (rate / 100);
}

/**
 * A short human description, e.g. "VAT 7.5%" or "No tax".
 */
function describeTax(settings) {
  var s = settings && typeof settings === 'object' ? settings : getTaxSettings();
  if (!s.enabled || !(Number(s.rate) > 0)) return 'No tax';
  var rate = Number(s.rate);
  var shown = rate % 1 === 0 ? String(rate) : String(rate);
  return s.label + ' ' + shown + '%';
}
