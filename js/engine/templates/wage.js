// Wage Register (Form I, sheet "CENTRAL FORM").
import { loadWorkbook, plain, formulaOf, copyRowStyle, clearRow } from "../workbook.js";
import { colToNum, numToCol } from "../formula.js";
import {
  readDateCell, toUTCDate, fmtDMY, daysInMonth, MONTHS, MONTHS_FULL, num, money, plainNum, inr, clone, norm, ymd, cmpYmd,
} from "../util.js";

export const type = "wage";
export const title = "Wage Register";
export const titleHi = "वेज रजिस्टर";

// Column letters of the Form I register.
const C = {
  sl: "A", code: "B", name: "C", uan: "D", esi: "E", desig: "F", dept: "G", duration: "H", period: "I", days: "J",
  ot: "K", basicRate: "L", daRate: "M", allowRate: "N", basicAmt: "O", daAmt: "P", allowAmt: "Q", otAmt: "R",
  gross: "S", pf: "T", esic: "U", society: "V", itax: "W", insurance: "X", advance: "Y", fine: "Z", damages: "AA",
  totalDed: "AB", others: "AC", net: "AD", paidOn: "AE", bank: "AF", fineNature: "AG", fineAmt: "AH", damage: "AI", sign: "AJ",
};
const LAST_COL = colToNum("AJ");
// Columns a person may type into (everything else is a formula or fixed text).
const INPUT_COLS = ["code", "name", "uan", "esi", "desig", "dept", "duration", "days", "ot", "basicRate", "daRate", "allowRate",
  "otAmt", "society", "itax", "insurance", "advance", "fine", "damages", "others", "bank", "fineNature", "fineAmt", "damage", "sign"];
// Deduction columns a person can say ("advance 2000 kaato").
export const DEDUCTIONS = { advance: "Advance", society: "Society", itax: "Income Tax", insurance: "Insurance", fine: "Fine", damages: "Damage / Loss", others: "Others" };

function findSheet(wb) {
  return wb.worksheets.find((w) => w.name === "CENTRAL FORM") || wb.worksheets[0];
}

function headerRow(ws) {
  for (let r = 1; r <= 25; r++) {
    const v = String(plain(ws.getCell(r, 1).value) || "").toLowerCase();
    if (v.startsWith("sl")) return r;
  }
  throw new Error("Wage register header (SL.No.) not found");
}

const rowCell = (ws, r, key) => ws.getCell(`${C[key]}${r}`);

export async function parse(buf) {
  const wb = await loadWorkbook(buf);
  const ws = findSheet(wb);
  const hr = headerRow(ws);
  const first = hr + 2;
  let est = "", owner = "", pan = "";
  for (let r = 1; r < hr; r++) for (let c = 1; c <= LAST_COL; c++) {
    const v = plain(ws.getCell(r, c).value);
    if (typeof v !== "string") continue;
    let m = /name of establishment\s*:\s*(.+)/i.exec(v); if (m) est = m[1].trim();
    m = /name of owner\s*:\s*(.+)/i.exec(v); if (m) owner = m[1].trim();
    if (/pan\/tan/i.test(v)) pan = String(plain(ws.getCell(r, c + 2).value) || "");
  }
  const employees = [];
  const formulaPattern = {};
  let totalRow = null;
  let period = null;
  for (let r = first; r <= ws.rowCount + 1; r++) {
    const name = plain(rowCell(ws, r, "name").value);
    if (!name || !String(name).trim()) {
      if (String(plain(rowCell(ws, r, "period").value) || "").trim().toUpperCase() === "TOTAL") { totalRow = r; break; }
      continue;
    }
    const e = { overrides: {} };
    for (const k of INPUT_COLS) {
      const cell = rowCell(ws, r, k);
      const v = plain(cell.value);
      e[k] = v instanceof Date ? null : v;
    }
    e.name = String(e.name).replace(/\s+/g, " ").trim();
    e.uan = e.uan === null ? "" : String(typeof e.uan === "number" ? Math.round(e.uan) : e.uan).trim();
    e.esi = e.esi === null ? "" : String(typeof e.esi === "number" ? Math.round(e.esi) : e.esi).trim();
    e.bankRaw = e.bank; // keep number/text type exactly as it was
    e.bank = e.bank === null ? "" : String(typeof e.bank === "number" ? Math.round(e.bank) : e.bank).trim();
    e.days = e.days === null ? null : num(e.days);
    for (const k of ["ot", "basicRate", "daRate", "allowRate", "otAmt", "society", "itax", "insurance", "advance", "fine", "damages", "others"]) e[k] = num(e[k]);
    const pc = rowCell(ws, r, "paidOn");
    e.paidOn = readDateCell(plain(pc.value), pc.numFmt);
    // computed columns: remember the formula pattern, or a typed value that replaces the formula (e.g. no PF)
    for (const k of ["basicAmt", "daAmt", "allowAmt", "gross", "pf", "esic", "totalDed", "net"]) {
      const cell = rowCell(ws, r, k);
      const f = formulaOf(cell);
      if (f) { if (!formulaPattern[k]) formulaPattern[k] = f.replace(new RegExp(`(?<![A-Z])([A-Z]{1,2})${r}(?!\\d)`, "g"), "$1{r}"); }
      else if (plain(cell.value) !== null) e.overrides[k] = num(plain(cell.value));
    }
    const p = /(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(plain(rowCell(ws, r, "period").value) || ""));
    if (p && !period) period = { y: +p[3], m: +p[2] };
    e.key = e.uan || norm(e.name);
    e.baseRow = r;
    employees.push(e);
  }
  if (!totalRow) throw new Error("TOTAL row not found in the wage register");
  const totalFormulas = {};
  for (let c = 1; c <= LAST_COL; c++) {
    const f = formulaOf(ws.getCell(totalRow, c));
    if (f && /^SUM\(/i.test(f)) totalFormulas[numToCol(c)] = true;
  }
  const model = {
    type, version: 1, est, owner, pan, period, employees,
    layout: { hr, first, baseTotalRow: totalRow, baseEmpRow: first, formulaPattern, totalFormulas, baseCount: employees.length },
  };
  return model;
}

// ---------------------------------------------------------------- writing
export function write(wb, model) {
  const ws = findSheet(wb);
  const L = model.layout;
  const n = model.employees.length;
  const blankStyleRow = L.baseTotalRow + 1;
  const { y, m } = model.period;
  const periodText = `1/${m}/${y} - ${daysInMonth(y, m)}/${m}/${y}`;
  // snapshot styles we need before overwriting rows
  const empStyle = [], totalStyle = [], blankStyle = [];
  for (let c = 1; c <= LAST_COL; c++) {
    empStyle[c] = clone(ws.getRow(L.baseEmpRow).getCell(c).style || {});
    totalStyle[c] = clone(ws.getRow(L.baseTotalRow).getCell(c).style || {});
    blankStyle[c] = clone(ws.getRow(blankStyleRow).getCell(c).style || {});
  }
  const empHeight = ws.getRow(L.baseEmpRow).height, totalHeight = ws.getRow(L.baseTotalRow).height;
  // each person keeps the formatting of their own row in the base file (e.g. a highlighted cell)
  const ownStyle = {};
  for (const e of model.employees) if (e.baseRow && e.baseRow < L.baseTotalRow && !ownStyle[e.baseRow]) {
    ownStyle[e.baseRow] = [];
    for (let c = 1; c <= LAST_COL; c++) ownStyle[e.baseRow][c] = clone(ws.getRow(e.baseRow).getCell(c).style || {});
  }
  const oldEnd = Math.max(L.baseTotalRow, L.first + n);
  for (let r = L.first; r <= oldEnd + 1; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= LAST_COL; c++) { const cell = row.getCell(c); cell.value = null; cell.style = clone(blankStyle[c]); }
  }
  model.employees.forEach((e, i) => {
    const r = L.first + i;
    const row = ws.getRow(r);
    if (empHeight) row.height = empHeight;
    const st = (e.baseRow && ownStyle[e.baseRow]) || empStyle;
    for (let c = 1; c <= LAST_COL; c++) row.getCell(c).style = clone(st[c]);
    const set = (k, v) => { ws.getCell(`${C[k]}${r}`).value = v; };
    set("sl", i + 1);
    for (const k of INPUT_COLS) {
      if (k === "bank") continue;
      let v = e[k];
      if (k === "uan" || k === "esi") v = v ? String(v) : null;
      if (v === "" || v === undefined) v = null;
      set(k, v);
    }
    // bank: keep the original type (text keeps leading zeros)
    set("bank", e.bankRaw !== undefined && String(typeof e.bankRaw === "number" ? Math.round(e.bankRaw) : e.bankRaw) === e.bank
      ? e.bankRaw : (/^[1-9]\d{0,14}$/.test(e.bank) ? Number(e.bank) : (e.bank || null)));
    set("period", periodText);
    set("days", e.days === null ? null : e.days);
    for (const k of ["basicAmt", "daAmt", "allowAmt", "gross", "pf", "esic", "totalDed", "net"]) {
      if (k in e.overrides) set(k, e.overrides[k]);
      else if (L.formulaPattern[k]) set(k, { formula: L.formulaPattern[k].replace(/\{r\}/g, r) });
    }
    if (e.paidOn) {
      const cell = ws.getCell(`${C.paidOn}${r}`);
      cell.value = toUTCDate(e.paidOn);
      cell.numFmt = "dd/mm/yyyy";
    }
  });
  const tr = L.first + n;
  const trow = ws.getRow(tr);
  if (totalHeight) trow.height = totalHeight;
  for (let c = 1; c <= LAST_COL; c++) { trow.getCell(c).style = clone(totalStyle[c]); trow.getCell(c).value = null; }
  ws.getCell(`${C.period}${tr}`).value = "TOTAL";
  for (const col of Object.keys(L.totalFormulas)) {
    ws.getCell(`${col}${tr}`).value = n ? { formula: `SUM(${col}${L.first}:${col}${tr - 1})` } : 0;
  }
}

// ---------------------------------------------------------------- reading computed values
export function computed(model, rc, wb) {
  const ws = findSheet(wb);
  const L = model.layout;
  const get = (k, r) => num(rc.get(ws.name, `${C[k]}${r}`));
  const rows = model.employees.map((e, i) => {
    const r = L.first + i;
    return {
      key: e.key, basicAmt: get("basicAmt", r), daAmt: get("daAmt", r), allowAmt: get("allowAmt", r), gross: get("gross", r),
      pf: get("pf", r), esic: get("esic", r), totalDed: get("totalDed", r), net: get("net", r),
    };
  });
  const tot = (k) => rows.reduce((s, x) => s + x[k], 0);
  return {
    rows, totals: { days: model.employees.reduce((s, e) => s + num(e.days), 0), gross: tot("gross"), pf: tot("pf"), esic: tot("esic"), totalDed: tot("totalDed"), net: tot("net") },
  };
}

// ---------------------------------------------------------------- month handling
export function periodLabel(model) { return model.period ? `${MONTHS[model.period.m - 1]} ${model.period.y}` : ""; }
export function fileName(model) { return `Wage Register - ${periodLabel(model)}.xlsx`; }
export function docKey() { return "wage"; }

// Copy last month to a new month: days and payment dates must be filled again, one-month deductions reset.
export function startMonth(model, y, m) {
  const notes = [];
  const prev = periodLabel(model);
  model.period = { y, m };
  for (const e of model.employees) {
    for (const k of ["advance", "society", "itax", "insurance", "fine", "damages", "others"]) {
      if (e[k]) notes.push(`${shortName(e)}: last month ${DEDUCTIONS[k]} ₹${inr(e[k])} was deducted — set to 0 this month`);
      e[k] = 0;
    }
    e.days = null;
    e.ot = 0; e.otAmt = 0;
    e.paidOn = null;
  }
  notes.unshift(`Copied the ${prev} register. Fill days and payment date for everyone.`);
  return notes;
}

export function shortName(e) { return e.slipName || e.name; }

// ---------------------------------------------------------------- fields for the screen and for the AI
export function fields(model, comp, master = {}) {
  const out = [];
  out.push({ id: "period", group: "Month", label: "Wage period (month)", type: "month", value: model.period, display: periodLabel(model) });
  model.employees.forEach((e, i) => {
    const ms = master[e.uan] || master[e.key] || {};
    const nm = ms.slipName || e.name;
    const g = `${i + 1}. ${nm}`;
    const c = comp && comp.rows[i];
    out.push({ id: `emp:${e.key}.days`, group: g, emp: e.key, label: `${nm} — days worked`, short: "Days", type: "int", min: 0, max: 31, value: e.days, display: e.days === null ? "—" : plainNum(e.days), required: true, aliases: [e.name, nm] });
    out.push({ id: `emp:${e.key}.paidOn`, group: g, emp: e.key, label: `${nm} — payment date`, short: "Payment date", type: "date", value: e.paidOn, display: e.paidOn ? fmtDMY(e.paidOn) : "—", required: true });
    out.push({ id: `emp:${e.key}.advance`, group: g, emp: e.key, label: `${nm} — advance deducted`, short: "Advance", type: "money", min: 0, value: e.advance, display: inr(e.advance) });
    for (const k of ["society", "insurance", "fine", "damages", "itax", "others"]) {
      if (e[k]) out.push({ id: `emp:${e.key}.${k}`, group: g, emp: e.key, label: `${nm} — ${DEDUCTIONS[k]}`, short: DEDUCTIONS[k], type: "money", min: 0, value: e[k], display: inr(e[k]) });
    }
    out.push({ id: `emp:${e.key}.basicRate`, group: g, emp: e.key, label: `${nm} — basic rate (per day)`, short: "Basic rate", type: "money", min: 0, value: e.basicRate, display: inr(e.basicRate, 2), rare: true });
    out.push({ id: `emp:${e.key}.daRate`, group: g, emp: e.key, label: `${nm} — DA rate (per day)`, short: "DA rate", type: "money", min: 0, value: e.daRate, display: inr(e.daRate, 2), rare: true });
    out.push({ id: `emp:${e.key}.desig`, group: g, emp: e.key, label: `${nm} — designation`, short: "Designation", type: "text", value: e.desig, display: e.desig, rare: true });
    if (c) out.push({ id: `emp:${e.key}.net`, group: g, emp: e.key, label: `${nm} — net payment`, short: "Net payment", type: "money", readOnly: true, value: c.net, display: "₹" + inr(c.net) });
  });
  return out;
}

const FIELD_HI = { days: "के दिन", paidOn: "की payment date", advance: "का advance", basicRate: "का basic rate", daRate: "का DA rate", desig: "की designation" };

export function setField(model, id, value, master = {}) {
  if (id === "period") {
    if (!value || !value.y || !value.m) throw new Error("Could not understand the month");
    const from = periodLabel(model);
    model.period = { y: value.y, m: value.m };
    return { id, label: "Wage period", from, to: periodLabel(model), say: `महीना ${MONTHS_FULL[value.m - 1]} ${value.y}` };
  }
  const m = /^emp:(.+)\.(\w+)$/.exec(id);
  if (!m) throw new Error("Field not found: " + id);
  const e = model.employees.find((x) => x.key === m[1]);
  if (!e) throw new Error("This employee is not in the register");
  const k = m[2];
  const nm = (master[e.uan] || {}).slipName || e.name;
  const before = e[k];
  let shown;
  if (k === "days") {
    const v = Number(value);
    if (!Number.isFinite(v) || v < 0 || v > 31) throw new Error(`${nm}: days must be between 0 and 31`);
    e.days = v; shown = plainNum(v);
  } else if (k === "paidOn") {
    if (!value || !value.y) throw new Error("Could not understand the date");
    e.paidOn = value; shown = fmtDMY(value);
  } else if (["advance", "society", "itax", "insurance", "fine", "damages", "others", "basicRate", "daRate", "ot", "otAmt"].includes(k)) {
    const v = Number(value);
    if (!Number.isFinite(v) || v < 0) throw new Error(`${nm}: amount is not valid`);
    e[k] = v; shown = inr(v, k.endsWith("Rate") ? 2 : 0);
  } else if (k === "desig") {
    e.desig = String(value).toUpperCase(); shown = e.desig;
  } else throw new Error("This field cannot be changed");
  const fmtBefore = before === null || before === undefined ? "—" : (k === "paidOn" ? fmtDMY(before) : (typeof before === "number" ? inr(before, k.endsWith("Rate") ? 2 : 0) : String(before)));
  const labels = { days: "Days", paidOn: "Payment date", advance: "Advance", society: "Society", itax: "Income Tax", insurance: "Insurance", fine: "Fine", damages: "Damage", others: "Others", basicRate: "Basic rate", daRate: "DA rate", desig: "Designation", ot: "Overtime hours", otAmt: "Overtime amount" };
  const sayVal = k === "paidOn" ? `${value.d} ${MONTHS_FULL[value.m - 1]}` : shown;
  return { id, label: `${nm} — ${labels[k] || k}`, from: fmtBefore, to: shown, say: `${nm} ${FIELD_HI[k] || ""} ${sayVal}` };
}

export function removeEmployee(model, key, master = {}) {
  const i = model.employees.findIndex((x) => x.key === key);
  if (i < 0) throw new Error("This employee is not in the register");
  const [e] = model.employees.splice(i, 1);
  const nm = (master[e.uan] || {}).slipName || e.name;
  return { id: `emp:${key}`, label: `${nm} — removed from register`, from: "In register", to: "Removed", say: `${nm} को इस महीने के register से हटाया` };
}

// Add a person from the employee list (someone who worked before) or a brand-new person.
export function addEmployee(model, person, days) {
  const key = person.uan || norm(person.name);
  if (model.employees.some((x) => x.key === key)) throw new Error(`${person.slipName || person.name} is already in the register`);
  const tmpl = model.employees[0] || {};
  const e = {
    overrides: clone(person.overrides || {}), code: null, name: person.name, uan: person.uan || "", esi: person.esi || "",
    desig: (person.desig || "HELPER").toUpperCase(), dept: person.dept || tmpl.dept || "CIVIL", duration: person.duration || tmpl.duration || "Monthly",
    days: days === undefined ? null : days, ot: 0, basicRate: num(person.basicRate ?? tmpl.basicRate), daRate: num(person.daRate ?? tmpl.daRate),
    allowRate: num(person.allowRate || 0), otAmt: 0, society: 0, itax: 0, insurance: 0, advance: 0, fine: 0, damages: 0, others: 0,
    bank: person.bank || "", bankRaw: person.bankRaw ?? undefined, fineNature: null, fineAmt: null, damage: null, sign: null, paidOn: null, key,
  };
  model.employees.push(e);
  const nm = person.slipName || person.name;
  return { id: `emp:${key}`, label: `${nm} — added to register`, from: "—", to: "Added", say: `${nm} को register में जोड़ा` };
}

// Remember everyone who appears in a register (so they can be added back later).
export function rememberEmployees(model, master) {
  for (const e of model.employees) {
    if (!e.uan) continue;
    const m = master[e.uan] || (master[e.uan] = {});
    Object.assign(m, {
      uan: e.uan, name: e.name, esi: e.esi, desig: e.desig, dept: e.dept, duration: e.duration, basicRate: e.basicRate, daRate: e.daRate,
      allowRate: e.allowRate, bank: e.bank, bankRaw: e.bankRaw, overrides: e.overrides,
    });
    if (!m.slipName) { const g = guessSplit(e.name); m.slipName = g[0]; m.father = m.father || g[1]; m.verified = !!m.verified; }
  }
  return master;
}

export function guessSplit(full) {
  const w = String(full).split(/\s+/);
  if (w.length >= 4) return [w.slice(0, 2).join(" "), w.slice(2).join(" ")];
  if (w.length === 3) return [`${w[0]} ${w[2]}`, `${w[1]} ${w[2]}`];
  return [full, ""];
}

// ---------------------------------------------------------------- checks before saving
export function validate(model, comp, master = {}) {
  const out = [];
  const name = (e) => (master[e.uan] || {}).slipName || e.name;
  if (!model.employees.length) out.push({ level: "error", msg: "No employees in the register" });
  const uans = {};
  model.employees.forEach((e, i) => {
    if (e.days === null || e.days === undefined) out.push({ level: "error", msg: `${name(e)}: days not filled`, field: `emp:${e.key}.days` });
    if (!e.paidOn) out.push({ level: "error", msg: `${name(e)}: payment date not filled`, field: `emp:${e.key}.paidOn` });
    if (!e.uan) out.push({ level: "warn", msg: `${name(e)}: UAN missing` });
    else if (!/^\d{12}$/.test(e.uan)) out.push({ level: "warn", msg: `${name(e)}: UAN ${e.uan} is not 12 digits` });
    if (e.uan) { if (uans[e.uan]) out.push({ level: "error", msg: `UAN ${e.uan} appears twice` }); uans[e.uan] = 1; }
    if (!e.bank) out.push({ level: "warn", msg: `${name(e)}: bank account number missing` });
    if (comp && comp.rows[i] && comp.rows[i].net < 0) out.push({ level: "error", msg: `${name(e)}: net payment is negative` });
    const ms = master[e.uan];
    if (!ms || !ms.father) out.push({ level: "warn", msg: `${name(e)}: father/spouse name missing (needed for wage slip)` });
    else if (!ms.verified) out.push({ level: "warn", msg: `${name(e)}: slip name "${ms.slipName}" and father/spouse "${ms.father}" are guessed — please check in Settings → Employee list` });
    if (e.paidOn && model.period) {
      const start = ymd(model.period.y, model.period.m, 1);
      if (cmpYmd(e.paidOn, start) < 0) out.push({ level: "warn", msg: `${name(e)}: payment date ${fmtDMY(e.paidOn)} is before the wage period` });
    }
  });
  return out;
}

// Short view for the list screen.
export function summaryLines(model, comp) {
  const t = comp ? comp.totals : null;
  return [
    `${model.employees.length} people`,
    t ? `Total days ${plainNum(t.days)} · Net ₹${inr(t.net)}` : "",
  ].filter(Boolean);
}
export { C as COLS, money };
