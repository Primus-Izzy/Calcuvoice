/**
 * Currency support shared across the money add-ons.
 *
 * The chosen currency decides the symbol, the number of decimals and the number format applied to
 * money columns. Nothing is converted: stored amounts are the figures the user entered, and no
 * exchange rate is read or written anywhere.
 *
 * This file is self-contained so it can be copied into other projects unchanged apart from
 * CURRENCY_PROPERTY_KEY.
 */

var CURRENCIES = [
  // code, name, symbol, decimals, type
  { code: 'NGN', name: 'Nigerian Naira', symbol: '₦', decimals: 2, type: 'fiat' },
  { code: 'USD', name: 'US Dollar', symbol: '$', decimals: 2, type: 'fiat' },
  { code: 'GBP', name: 'British Pound', symbol: '£', decimals: 2, type: 'fiat' },
  { code: 'EUR', name: 'Euro', symbol: '€', decimals: 2, type: 'fiat' },
  { code: 'GHS', name: 'Ghanaian Cedi', symbol: 'GH₵', decimals: 2, type: 'fiat' },
  { code: 'KES', name: 'Kenyan Shilling', symbol: 'KSh', decimals: 2, type: 'fiat' },
  { code: 'ZAR', name: 'South African Rand', symbol: 'R', decimals: 2, type: 'fiat' },
  { code: 'CAD', name: 'Canadian Dollar', symbol: 'CA$', decimals: 2, type: 'fiat' },
  { code: 'AUD', name: 'Australian Dollar', symbol: 'A$', decimals: 2, type: 'fiat' },
  { code: 'INR', name: 'Indian Rupee', symbol: '₹', decimals: 2, type: 'fiat' },
  { code: 'AED', name: 'UAE Dirham', symbol: 'AED ', decimals: 2, type: 'fiat' },
  { code: 'JPY', name: 'Japanese Yen', symbol: '¥', decimals: 0, type: 'fiat' },
  { code: 'CNY', name: 'Chinese Yuan', symbol: 'CN¥', decimals: 2, type: 'fiat' },
  { code: 'CHF', name: 'Swiss Franc', symbol: 'CHF ', decimals: 2, type: 'fiat' },
  { code: 'SEK', name: 'Swedish Krona', symbol: 'kr ', decimals: 2, type: 'fiat' },
  { code: 'NOK', name: 'Norwegian Krone', symbol: 'kr ', decimals: 2, type: 'fiat' },
  { code: 'DKK', name: 'Danish Krone', symbol: 'kr ', decimals: 2, type: 'fiat' },
  { code: 'PLN', name: 'Polish Zloty', symbol: 'zł ', decimals: 2, type: 'fiat' },
  { code: 'TRY', name: 'Turkish Lira', symbol: '₺', decimals: 2, type: 'fiat' },
  { code: 'SAR', name: 'Saudi Riyal', symbol: 'SAR ', decimals: 2, type: 'fiat' },
  { code: 'EGP', name: 'Egyptian Pound', symbol: 'E£', decimals: 2, type: 'fiat' },
  { code: 'TZS', name: 'Tanzanian Shilling', symbol: 'TSh ', decimals: 2, type: 'fiat' },
  { code: 'UGX', name: 'Ugandan Shilling', symbol: 'USh ', decimals: 0, type: 'fiat' },
  { code: 'XOF', name: 'West African CFA Franc', symbol: 'CFA ', decimals: 0, type: 'fiat' },
  { code: 'XAF', name: 'Central African CFA Franc', symbol: 'FCFA ', decimals: 0, type: 'fiat' },
  { code: 'MAD', name: 'Moroccan Dirham', symbol: 'MAD ', decimals: 2, type: 'fiat' },
  { code: 'BRL', name: 'Brazilian Real', symbol: 'R$', decimals: 2, type: 'fiat' },
  { code: 'MXN', name: 'Mexican Peso', symbol: 'MX$', decimals: 2, type: 'fiat' },
  { code: 'ARS', name: 'Argentine Peso', symbol: 'AR$', decimals: 2, type: 'fiat' },
  { code: 'SGD', name: 'Singapore Dollar', symbol: 'S$', decimals: 2, type: 'fiat' },
  { code: 'HKD', name: 'Hong Kong Dollar', symbol: 'HK$', decimals: 2, type: 'fiat' },
  { code: 'NZD', name: 'New Zealand Dollar', symbol: 'NZ$', decimals: 2, type: 'fiat' },
  { code: 'PHP', name: 'Philippine Peso', symbol: '₱', decimals: 2, type: 'fiat' },
  { code: 'IDR', name: 'Indonesian Rupiah', symbol: 'Rp ', decimals: 0, type: 'fiat' },
  { code: 'PKR', name: 'Pakistani Rupee', symbol: 'Rs ', decimals: 2, type: 'fiat' },
  { code: 'BDT', name: 'Bangladeshi Taka', symbol: '৳', decimals: 2, type: 'fiat' },
  { code: 'BTC', name: 'Bitcoin', symbol: '₿', decimals: 8, type: 'crypto' },
  { code: 'ETH', name: 'Ethereum', symbol: 'Ξ', decimals: 6, type: 'crypto' },
  { code: 'USDT', name: 'Tether', symbol: 'USDT ', decimals: 4, type: 'crypto' },
  { code: 'USDC', name: 'USD Coin', symbol: 'USDC ', decimals: 4, type: 'crypto' },
  { code: 'BNB', name: 'BNB', symbol: 'BNB ', decimals: 6, type: 'crypto' },
  { code: 'SOL', name: 'Solana', symbol: 'SOL ', decimals: 6, type: 'crypto' }
];

var CURRENCY_PROPERTY_KEY = 'CALCUVOICE_CURRENCY';
var DEFAULT_CURRENCY = 'NGN';

/**
 * Returns the full list for a currency picker.
 */
function getCurrencies() {
  return CURRENCIES.map(function (c) {
    return { code: c.code, name: c.name, symbol: c.symbol, decimals: c.decimals, type: c.type };
  });
}

/**
 * Looks up one currency, falling back to the default rather than throwing so a
 * stale saved code can never break a calculation.
 */
function getCurrency(code) {
  var wanted = String(code || '').toUpperCase();
  for (var i = 0; i < CURRENCIES.length; i++) {
    if (CURRENCIES[i].code === wanted) return CURRENCIES[i];
  }
  for (var j = 0; j < CURRENCIES.length; j++) {
    if (CURRENCIES[j].code === DEFAULT_CURRENCY) return CURRENCIES[j];
  }
  return CURRENCIES[0];
}

/**
 * The currency chosen for this document.
 */
function getSelectedCurrency() {
  var stored = PropertiesService.getDocumentProperties().getProperty(CURRENCY_PROPERTY_KEY);
  return getCurrency(stored || DEFAULT_CURRENCY);
}

function setSelectedCurrency(code) {
  var currency = getCurrency(code);
  PropertiesService.getDocumentProperties().setProperty(CURRENCY_PROPERTY_KEY, currency.code);
  return { success: true, currency: currency };
}

/**
 * A Sheets number-format string for the currency, so cells display correctly
 * instead of as bare numbers. Crypto needs more decimals than fiat.
 */
function currencyNumberFormat(currency) {
  var c = currency && currency.code ? currency : getSelectedCurrency();
  var decimals = c.decimals;
  var pattern = decimals > 0 ? '#,##0.' + new Array(decimals + 1).join('0') : '#,##0';
  return '"' + c.symbol + '"' + pattern;
}

/**
 * Formats a number for display in the sidebar.
 */
function formatMoney(amount, currency) {
  var c = currency && currency.code ? currency : getSelectedCurrency();
  var value = Number(amount);
  if (!isFinite(value)) return '-';
  var fixed = value.toFixed(c.decimals);
  var parts = fixed.split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return c.symbol + parts.join('.');
}
