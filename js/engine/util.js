// Dates, numbers, words — shared helpers.

export const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
export const MONTHS_FULL = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
export const MONTHS_HI = ["जनवरी", "फ़रवरी", "मार्च", "अप्रैल", "मई", "जून", "जुलाई", "अगस्त", "सितंबर", "अक्टूबर", "नवंबर", "दिसंबर"];

// We keep dates as {y, m, d} plain objects ("ymd") to avoid timezone trouble.
export const ymd = (y, m, d) => ({ y, m, d });
export function validYmd(y, m, d) {
  if (!(m >= 1 && m <= 12 && d >= 1)) return false;
  return d <= daysInMonth(y, m);
}
export function daysInMonth(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
export function cmpYmd(a, b) { return (a.y - b.y) || (a.m - b.m) || (a.d - b.d); }
export const pad2 = (n) => String(n).padStart(2, "0");
export function fmtDMY(x, sep = "/") { return x ? `${pad2(x.d)}${sep}${pad2(x.m)}${sep}${x.y}` : ""; }
export function fmtNice(x) { return x ? `${x.d} ${MONTHS[x.m - 1]} ${x.y}` : ""; }
export function toUTCDate(x) { return new Date(Date.UTC(x.y, x.m - 1, x.d)); }
export function fromUTCDate(dt) { return ymd(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()); }
export function todayYmd() { const n = new Date(); return ymd(n.getFullYear(), n.getMonth() + 1, n.getDate()); }

// Read a date cell. Sheets in US locale store "7/12/2026" typed as 7 Dec under an m/d format
// (i.e. stored as 12 July). Rule: when the cell's number format shows month before day,
// the person typed day/month -> swap. Text dates are always read as dd/mm/yyyy.
export function readDateCell(value, numFmt) {
  if (value === null || value === undefined || value === "") return null;
  if (value instanceof Date) {
    const x = fromUTCDate(value);
    const f = String(numFmt || "").toLowerCase().replace(/"[^"]*"|\[[^\]]*\]/g, "");
    const order = [];
    for (const ch of f.replace(/[^dmy]/g, "")) if (!order.includes(ch)) order.push(ch);
    if (order[0] === "m" && order[1] === "d" && validYmd(x.y, x.d, x.m)) return ymd(x.y, x.d, x.m);
    return x;
  }
  if (typeof value === "number" && value > 20000 && value < 80000) {
    return fromUTCDate(new Date(Math.round((value - 25569) * 86400000)));
  }
  return parseDateText(String(value));
}

// Parse "18/11/2026", "18-11-2026", "18.11.2026", "18 Nov 2026", "2026-11-18".
export function parseDateText(s, fallbackYear) {
  if (!s) return null;
  s = String(s).trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m) { const x = ymd(+m[1], +m[2], +m[3]); return validYmd(x.y, x.m, x.d) ? x : null; }
  m = /^(\d{1,2})[\/.\-](\d{1,2})(?:[\/.\-](\d{2,4}))?$/.exec(s);
  if (m) {
    let y = m[3] ? +m[3] : fallbackYear; if (!y) return null;
    if (y < 100) y += 2000;
    const x = ymd(y, +m[2], +m[1]);
    return validYmd(x.y, x.m, x.d) ? x : null;
  }
  m = /^(\d{1,2})\s*([A-Za-z]{3,})\.?,?\s*(\d{4})?$/.exec(s);
  if (m) {
    const mi = MONTHS.findIndex((mm) => m[2].toLowerCase().startsWith(mm.toLowerCase()));
    const y = m[3] ? +m[3] : fallbackYear;
    if (mi >= 0 && y && validYmd(y, mi + 1, +m[1])) return ymd(y, mi + 1, +m[1]);
  }
  return null;
}

// ---------------------------------------------------------------- numbers
export function num(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;
  const n = parseFloat(String(v).replace(/,/g, ""));
  return isNaN(n) ? 0 : n;
}
export function round2(x) { return Math.round((x + Number.EPSILON) * 100) / 100; }
export function money(x) { return (Math.round(x * 100) / 100).toFixed(2) + "/-"; }
export function plainNum(x) {
  if (x === null || x === undefined || x === "") return "";
  const r = Math.round(x * 1000) / 1000;
  return Number.isInteger(r) ? String(r) : String(r);
}
// Indian grouping: 1191847 -> "11,91,847"; keeps 2 decimals when asked.
export function inr(x, decimals = 0) {
  if (x === null || x === undefined || isNaN(x)) return "";
  const neg = x < 0; x = Math.abs(x);
  const [i, f] = x.toFixed(decimals).split(".");
  const last3 = i.slice(-3), rest = i.slice(0, -3);
  const g = rest ? rest.replace(/\B(?=(\d{2})+(?!\d))/g, ",") + "," + last3 : last3;
  return (neg ? "-" : "") + g + (f ? "." + f : "");
}

// Amount in words, Indian system, in the style used on Rajshree invoices:
// 839631 -> "Eight Lakh Thirty Nine Thousand Six Hundred and Thirty One"
const ONES = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve",
  "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
const TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];
function two(n) { return n < 20 ? ONES[n] : (TENS[Math.floor(n / 10)] + (n % 10 ? " " + ONES[n % 10] : "")); }
export function amountInWords(amount) {
  let n = Math.round(Math.abs(amount));
  if (n === 0) return "Zero";
  const parts = [];
  const crore = Math.floor(n / 10000000); n %= 10000000;
  const lakh = Math.floor(n / 100000); n %= 100000;
  const thousand = Math.floor(n / 1000); n %= 1000;
  const hundred = Math.floor(n / 100); n %= 100;
  if (crore) parts.push((crore > 99 ? amountInWords(crore) : two(crore)) + " Crore");
  if (lakh) parts.push(two(lakh) + " Lakh");
  if (thousand) parts.push(two(thousand) + " Thousand");
  if (hundred) parts.push(ONES[hundred] + " Hundred");
  if (n) parts.push((parts.length ? "and " : "") + two(n));
  return parts.join(" ");
}

// ---------------------------------------------------------------- text
export function norm(s) { return String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim(); }
export function ordinal(n) {
  const s = ["th", "st", "nd", "rd"], v = n % 100;
  return n + (s[(v - 20) % 10] || s[v] || s[0]);
}
export function clone(x) { return x === undefined ? undefined : JSON.parse(JSON.stringify(x)); }
export function safeFileName(s) { return String(s).replace(/[\\/:*?"<>|#&']+/g, "").replace(/\s+/g, " ").trim(); }
