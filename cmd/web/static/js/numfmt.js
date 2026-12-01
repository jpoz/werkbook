// Number format codes of the "Format cells" dialog (formatcells.js): the
// settings of the dialog give a format code (buildCode), and the format code
// of a cell gives the settings (parseCode).
//
// This module imports nothing and does not use the DOM, so the smoke test
// (cmd/web/smoke/smoke.mjs) loads it in Node and gives each code that the
// dialog can make to the engine.

export const MAX_DECIMALS = 10;

// [value, label]. The sequence is the sequence of the dialog.
export const CATEGORIES = [
  ['general', 'General'],
  ['number', 'Number'],
  ['currency', 'Currency'],
  ['percent', 'Percent'],
  ['scientific', 'Scientific'],
  ['date', 'Date'],
  ['time', 'Time'],
  ['text', 'Text'],
  ['custom', 'Custom'],
];

export const SYMBOLS = ['$', '€', '£', '¥', '₹'];

export const DATE_CODES = [
  'm/d/yyyy',
  'yyyy-mm-dd',
  'dd/mm/yyyy',
  'd-mmm-yy',
  'd-mmm',
  'mmm-yy',
  'mmmm d, yyyy',
  'dddd, mmmm d, yyyy',
  'm/d/yyyy h:mm',
  'yyyy-mm-dd hh:mm:ss',
];

export const TIME_CODES = ['h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss'];

// The settings of the dialog. Each category uses a part of them:
//   number:     decimals, separator, negative
//   currency:   decimals, symbol, negative
//   percent:    decimals
//   scientific: decimals
//   date, time, custom: the code of that name
export const DEFAULTS = Object.freeze({
  category: 'general',
  decimals: 2,
  separator: true, // a comma between the thousands
  symbol: '$',
  negative: 'minus', // 'minus': -1,234.10; 'parens': (1,234.10)
  date: DATE_CODES[0],
  time: TIME_CODES[0],
  custom: '',
});

const places = (spec) => {
  const n = Math.min(MAX_DECIMALS, Math.max(0, Math.trunc(Number(spec.decimals)) || 0));
  return n > 0 ? `.${'0'.repeat(n)}` : '';
};

// A format code can have a second section for negative numbers.
const signed = (body, spec) => (spec.negative === 'parens' ? `${body};(${body})` : body);

// buildCode returns the format code for the settings.
export function buildCode(spec) {
  switch (spec.category) {
    case 'number':
      return signed(`${spec.separator ? '#,##0' : '0'}${places(spec)}`, spec);
    case 'currency':
      return signed(`"${spec.symbol}"#,##0${places(spec)}`, spec);
    case 'percent':
      return `0${places(spec)}%`;
    case 'scientific':
      return `0${places(spec)}E+00`;
    case 'date':
      return spec.date;
    case 'time':
      return spec.time;
    case 'text':
      return '@';
    case 'custom':
      return spec.custom;
    default:
      return 'General';
  }
}

// parseCode returns the settings that give a format code. A code that the
// dialog cannot make is the category 'custom', with the code as it is. The
// result has each field of DEFAULTS.
export function parseCode(code) {
  const text = String(code == null ? '' : code).trim();
  const spec = (fields) => ({ ...DEFAULTS, ...fields });
  if (text === '' || /^general$/i.test(text)) return spec({ category: 'general' });
  if (text === '@') return spec({ category: 'text' });

  let body = text;
  let negative = 'minus';
  const pair = /^([^;]+);\(([^;]+)\)$/.exec(text);
  if (pair && pair[1] === pair[2]) {
    body = pair[1];
    negative = 'parens';
  }
  const count = (zeros) => (zeros ? zeros.length : 0);
  let m = /^(#,##0|0)(?:\.(0+))?$/.exec(body);
  if (m && count(m[2]) <= MAX_DECIMALS) {
    return spec({ category: 'number', separator: m[1] !== '0', decimals: count(m[2]), negative });
  }
  m = /^"([^"]+)"#,##0(?:\.(0+))?$/.exec(body);
  if (m && SYMBOLS.includes(m[1]) && count(m[2]) <= MAX_DECIMALS) {
    return spec({ category: 'currency', symbol: m[1], decimals: count(m[2]), negative });
  }
  m = /^0(?:\.(0+))?%$/.exec(text);
  if (m && count(m[1]) <= MAX_DECIMALS) return spec({ category: 'percent', decimals: count(m[1]) });
  m = /^0(?:\.(0+))?E\+00$/.exec(text);
  if (m && count(m[1]) <= MAX_DECIMALS) return spec({ category: 'scientific', decimals: count(m[1]) });
  if (DATE_CODES.includes(text)) return spec({ category: 'date', date: text });
  if (TIME_CODES.includes(text)) return spec({ category: 'time', time: text });
  return spec({ category: 'custom', custom: text });
}
