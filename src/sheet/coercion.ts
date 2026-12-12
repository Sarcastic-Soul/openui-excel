/**
 * Excel turns typed or written text into numbers, dates, times and booleans when it can
 * ("007" -> 7, "1/2" -> 2 Jan, "12%" -> 0.12, "$3,000" -> 3000, "2024-01-05" -> a date serial).
 * The renderer gives such text the text number format "@" so it stays as written; the fake
 * workbook applies the same coercion to General cells, so a test catches a missing "@".
 */

const MONTHS = "jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|january|february|march|april|june|july|august|september|october|november|december";

const PATTERNS: RegExp[] = [
  // numbers: leading zeros, signs, thousands separators, currency, percent, exponents, parentheses
  /^\s*[-+]?\s*[$€£¥]?\s*(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][-+]?\d+)?\s*%?\s*$/,
  /^\s*\(\s*[$€£¥]?\s*[\d,]*\.?\d+\s*\)\s*$/,
  /^\s*[$€£¥]\s*-?[\d,]*\.?\d+\s*$/,
  // dates: 2024-01-05, 1/2, 1/2/24, 5.1.2024
  /^\s*\d{1,4}[-/.]\d{1,2}([-/.]\d{1,4})?\s*$/,
  // dates with month names: 5 Jan, 5-Jan-24, Jan 5, Jan 5 2024, Jan-24, March 2024
  new RegExp(`^\\s*\\d{1,2}[- ](${MONTHS})([- ,]+\\d{2,4})?\\s*$`, "i"),
  new RegExp(`^\\s*(${MONTHS})[- ]\\d{1,4}(,? \\d{2,4})?\\s*$`, "i"),
  // times: 10:30, 10:30:15, 9 am, 9:30 PM
  /^\s*\d{1,2}(:\d{2}){1,2}(\.\d+)?\s*([ap]m?)?\s*$/i,
  /^\s*\d{1,2}\s*[ap]m\s*$/i,
  // booleans
  /^\s*(true|false)\s*$/i,
  // comma decimals ("1,5": a number in comma-decimal locales, 15 in en-US)
  /^\s*[-+]?\d+,\d+\s*$/,
];

/** Error values Excel stores as errors, not text. */
const ERRORS = /^\s*#(N\/A|REF!|DIV\/0!|VALUE!|NAME\?|NUM!|NULL!|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)\s*$/i;

/** Whether Excel would store this text as something other than text in a General cell. */
export function excelCoerces(text: string): boolean {
  // "=..." would be stored as a formula.
  if (text.length > 1 && text.startsWith("=")) return true;
  if (ERRORS.test(text)) return true;
  if (!/\d|true|false/i.test(text)) return false;
  return PATTERNS.some((p) => p.test(text));
}

/**
 * Roughly what Excel stores for coercible text (the fake uses it; exact values do not matter,
 * only that the text is lost).
 */
export function coerceLikeExcel(text: string): number | boolean | string {
  const t = text.trim();
  if (text.startsWith("=")) return "#NAME?";
  if (ERRORS.test(t)) return t.toUpperCase();
  if (/^(true|false)$/i.test(t)) return t.toLowerCase() === "true";
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
  if (iso) return Math.round(Date.UTC(+iso[1], +iso[2] - 1, +iso[3]) / 86400000) + 25569;
  const negative = /^\(.*\)$/.test(t) || /^-/.test(t.replace(/[$€£¥\s]/g, ""));
  const n = Number(t.replace(/[$€£¥,()%\s+-]/g, ""));
  if (Number.isFinite(n) && /^[\s$€£¥()+\-\d.,eE%]+$/.test(t)) {
    const v = t.includes("%") ? n / 100 : n;
    return negative ? -v : v;
  }
  // a date or time in another form: some serial number
  return 45000;
}

/** Excel's limit on the characters in one cell. */
export const MAX_CELL_TEXT = 32767;

/**
 * The value to send in range.values. Text that would read as a formula gets a leading
 * apostrophe, unless the cell has the text format "@" (there the apostrophe would show).
 */
export function excelValue(value: unknown, numberFormat?: string): string | number | boolean {
  const v = value ?? "";
  if (typeof v !== "string") return v as number | boolean;
  if (numberFormat === "@") return v;
  return /^[=+@-]/.test(v) && v.length > 1 && !/^-\d/.test(v) ? `'${v}` : v;
}
