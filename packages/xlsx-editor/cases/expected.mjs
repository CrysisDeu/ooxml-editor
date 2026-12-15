// Reading the "Result" cell of a Microsoft function example as a value, and comparing a cell's
// value with it the way a reader of that page would: a number shown with N decimals matches any
// value that rounds to it; $, thousands separators and % are display only; a date shown as
// m/d/yyyy is its serial number (1900 date system); errors, TRUE/FALSE and text match exactly.

const ERR = /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)$/i;
const NUM = /^(\()?([-+−])?\s?([$€£¥])?\s?(-)?((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:\s?[Ee]([-+]?\d+))?\s?(%)?(\))?$/;
const DATE = /^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(AM|PM)?)?$/i;
const TIME = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(AM|PM)?$/i;

/** Excel 1900 date serial of y-m-d (with the 1900 leap-year bug: serials from 3/1/1900 on are +1). */
export function serial(y, m, d) {
  const days = Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 31)) / 86400000);
  return days >= 60 ? days + 1 : days;
}

const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const mon = (s) => MON[s.slice(0, 3).toLowerCase()];
const yr = (s) => (s.length === 2 ? Number(s) + (Number(s) < 30 ? 2000 : 1900) : Number(s));
const iso = (y, m, d) => `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;

/**
 * A data cell of a Microsoft example as Excel stores it when the table is pasted at A1: a date in
 * any spelling Excel reads (12/8/08, 15-Apr-11, July 1, 2008, 1-Jan-2008 10:00) or a time
 * (1:30 PM) is a date-time serial number, and the serial is what is typed here, so a function's
 * row tests the function and not how a date is typed. Everything else is typed as printed.
 * Returns the text to type. (How the editor reads typed dates is its own case table, XE-.)
 */
export function asExcelStores(text) {
  const t = text.trim();
  let m = /^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?$/i.exec(t);
  let date = null;
  let time = null;
  if (m) {
    date = [yr(m[3]), Number(m[1]), Number(m[2])];
    if (m[4] !== undefined) time = [m[4], m[5], m[6], m[7]];
  } else if ((m = /^(\d{1,2})[- ]([A-Za-z]{3,9})[- ,]+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?$/.exec(t)) && mon(m[2])) {
    date = [yr(m[3]), mon(m[2]), Number(m[1])];
    if (m[4] !== undefined) time = [m[4], m[5], m[6], m[7]];
  } else if ((m = /^([A-Za-z]{3,9})\.? (\d{1,2}),? (\d{4})$/.exec(t)) && mon(m[1])) {
    date = [Number(m[3]), mon(m[1]), Number(m[2])];
  } else if ((m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i.exec(t))) {
    time = [m[1], m[2], m[3], m[4]];
  }
  if (!date && !time) return text;
  let v = 0;
  if (time) {
    let h = Number(time[0]) % (time[3] ? 12 : 24);
    if (time[3] && /PM/i.test(time[3])) h += 12;
    if (h > 23 || Number(time[1]) > 59) return text;
    v = (h * 3600 + Number(time[1]) * 60 + Number(time[2] ?? 0)) / 86400;
  }
  if (date) {
    if (date[1] < 1 || date[1] > 12 || date[2] < 1 || date[2] > 31) return text;
    v += serial(...date);
  }
  return String(v);
}

/** Microsoft's result text -> { type, value, tol } or null when it is prose, not a value. */
export function parseExpected(text) {
  const t = text.trim().replace(/\s+/g, " ");
  if (!t) return { type: "empty", value: null };
  if (ERR.test(t)) return { type: "error", value: t.toUpperCase() };
  if (/^(TRUE|FALSE)$/i.test(t)) return { type: "bool", value: /^TRUE$/i.test(t) };
  let m = NUM.exec(t);
  if (m && !(m[1] && !m[8]) && !(!m[1] && m[8])) {
    const digits = m[5].replace(/,/g, "");
    let v = Number(digits) * (m[6] ? 10 ** Number(m[6]) : 1);
    const neg = m[1] || m[2] === "-" || m[2] === "−" || m[4];
    if (neg) v = -v;
    let dec = digits.includes(".") ? digits.split(".")[1].length : 0;
    // One unit in the last printed place: Microsoft's pages round some results and cut others.
    let tol = 10 ** -dec;
    if (m[6]) tol = 10 ** (Number(m[6]) - dec);
    if (m[7]) {
      v /= 100;
      tol /= 100;
    }
    return { type: "number", value: v, tol };
  }
  m = DATE.exec(t);
  if (m) {
    let y = Number(m[3]);
    if (m[3].length === 2) y += y < 30 ? 2000 : 1900;
    let v = serial(y, Number(m[1]), Number(m[2]));
    let tol = 0.5;
    if (m[4] !== undefined) {
      let h = Number(m[4]) % (m[7] ? 12 : 24);
      if (m[7] && /PM/i.test(m[7])) h += 12;
      v += (h * 3600 + Number(m[5]) * 60 + Number(m[6] ?? 0)) / 86400;
      tol = (m[6] !== undefined ? 0.5 : 30) / 86400;
    }
    return { type: "number", value: v, tol, date: true };
  }
  const stored = asExcelStores(t);
  if (stored !== t && !TIME.test(t)) {
    const v = Number(stored);
    return { type: "number", value: v, tol: Number.isInteger(v) ? 0.5 : 30 / 86400, date: true };
  }
  m = TIME.exec(t);
  if (m) {
    let h = Number(m[1]) % (m[4] ? 12 : 24);
    if (m[4] && /PM/i.test(m[4])) h += 12;
    const v = (h * 3600 + Number(m[2]) * 60 + Number(m[3] ?? 0)) / 86400;
    return { type: "number", value: v, tol: (m[3] !== undefined ? 0.5 : 30) / 86400, time: true };
  }
  return { type: "text", value: t };
}

/** Does `actual` ({type, value}) show as Microsoft's result text? Returns null on a match, else why not. */
export function mismatch(actual, expectedText) {
  // A text result that reads like a number (BASE, DEC2BIN, FIXED: "0011", "1,234.6") is shown as printed.
  if (actual.type === "text" && actual.value.trim() === expectedText.trim()) return null;
  const cx = complexPair(expectedText);
  if (cx && actual.type === "text") {
    const a = complexPair(actual.value);
    if (!a) return `expected the complex number ${expectedText}, got ${JSON.stringify(actual.value)}`;
    const near = (x, y, d) => Math.abs(x - y) <= Math.max(10 ** -d, Math.abs(y) * 1e-13);
    return near(a.re, cx.re, cx.dre) && near(a.im, cx.im, cx.dim) && a.unit === cx.unit ? null : `expected ${expectedText}, got ${actual.value}`;
  }
  const e = parseExpected(expectedText);
  if (e.type === "number") {
    if (actual.type !== "number") return `expected the number ${expectedText}, got ${actual.type} ${JSON.stringify(actual.value)}`;
    let a = actual.value;
    // A time shown alone is the fraction of the day.
    if (e.time) a -= Math.floor(a);
    const tol = Math.max(e.tol * (1 + 1e-9), Math.abs(e.value) * 1e-12);
    return Math.abs(a - e.value) <= tol ? null : `expected ${expectedText} (${e.value}), got ${actual.value}`;
  }
  if (e.type === "text") {
    if (actual.type !== "text") return `expected the text ${JSON.stringify(e.value)}, got ${actual.type} ${JSON.stringify(actual.value)}`;
    return actual.value.replace(/\s+/g, " ").trim() === e.value ? null : `expected ${JSON.stringify(e.value)}, got ${JSON.stringify(actual.value)}`;
  }
  if (e.type === "empty") return actual.type === "empty" || (actual.type === "text" && actual.value === "") ? null : `expected an empty result, got ${actual.type} ${JSON.stringify(actual.value)}`;
  if (actual.type !== e.type || actual.value !== e.value) return `expected ${expectedText}, got ${actual.type} ${JSON.stringify(actual.value)}`;
  return null;
}

/** "3+4i", "-0.5-1.2j", "2i", "5" -> { re, im, unit, dre, dim } (printed decimals per part), or null. */
export function complexPair(text) {
  const t = text.trim();
  const pure = /^([-+]?\d*\.?\d*)([ij])$/.exec(t);
  if (pure && /\d|^[-+]?$/.test(pure[1])) {
    const n = pure[1] === "" || pure[1] === "+" ? 1 : pure[1] === "-" ? -1 : Number(pure[1]);
    return { re: 0, im: n, unit: pure[2], dre: 0, dim: pure[1].includes(".") ? pure[1].split(".")[1].length : 0 };
  }
  const m = /^([-+]?\d*\.?\d+(?:[Ee][-+]?\d+)?)?(?:([-+])(\d*\.?\d*(?:[Ee][-+]?\d+)?)?([ij]))?$/.exec(t);
  if (!m || (!m[1] && !m[4]) || !m[4]) return null;
  const dec = (x) => (x && x.includes(".") ? x.split(/[Ee]/)[0].split(".")[1].length : 0);
  const re = m[1] && m[2] ? Number(m[1]) : m[1] && !m[2] ? 0 : 0;
  let im;
  if (m[2]) im = (m[2] === "-" ? -1 : 1) * (m[3] ? Number(m[3]) : 1);
  else im = m[1] ? Number(m[1]) : 1;
  return { re: m[2] ? re : 0, im, unit: m[4], dre: m[2] ? dec(m[1]) : 0, dim: dec(m[3] ?? m[1]) };
}
