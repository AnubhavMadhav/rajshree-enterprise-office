// Measurement Sheet + Abstract (typist's file). Generic: we only change cells the person asks for,
// everything else in the file stays exactly as the typist made it.
import { loadWorkbook, plain, formulaOf } from "../workbook.js";
import { colToNum, numToCol } from "../formula.js";
import { num, inr, plainNum, norm, round2 } from "../util.js";

export const type = "measurement";
export const title = "Measurement Sheet";

const txt = (v) => (v === null || v === undefined ? "" : String(v).replace(/\s+/g, " ").trim());

function findHeader(ws, maxRow = 30) {
  for (let r = 1; r <= maxRow; r++) {
    const a = norm(plain(ws.getCell(r, 1).value));
    const c = norm(plain(ws.getCell(r, 3).value));
    if (/^sr/.test(a) && /desc/.test(c)) return r;
  }
  return 0;
}
function colsByHeader(ws, hr) {
  const map = {};
  for (let c = 1; c <= Math.min(ws.columnCount, 15); c++) {
    const t = norm(plain(ws.getCell(hr, c).value));
    if (!t) continue;
    if (/^sap/.test(t)) map.sap = c;
    else if (/desc/.test(t)) map.desc = c;
    else if (/^(qty|quantity)/.test(t)) map.qty = c;
    else if (/^unit/.test(t)) map.unit = c;
    else if (/^rate/.test(t)) map.rate = c;
    else if (/^amount/.test(t)) map.amount = c;
    else if (/^no/.test(t)) map.no = c;
    else if (/^length/.test(t)) map.len = c;
    else if (/^(width|breadth)/.test(t)) map.wid = c;
    else if (/^height/.test(t)) map.ht = c;
  }
  return map;
}

export async function parse(buf, opts = {}) {
  const wb = await loadWorkbook(buf);
  let meas = null, abs = null;
  for (const ws of wb.worksheets) {
    let kind = "";
    for (let r = 1; r <= 12; r++) for (let c = 1; c <= 8; c++) {
      const t = norm(plain(ws.getCell(r, c).value));
      if (t === "measurement sheet") kind = "m";
      if (t === "abstract sheet") kind = "a";
    }
    if (!kind) kind = /abstract/i.test(ws.name) ? "a" : /measure/i.test(ws.name) ? "m" : "";
    if (kind === "m" && !meas) meas = ws;
    if (kind === "a" && !abs) abs = ws;
  }
  if (!meas && !abs) throw new Error("Measurement or Abstract sheet not found");

  const header = [];
  const sheetsInfo = {};
  for (const ws of [meas, abs].filter(Boolean)) {
    const hr = findHeader(ws);
    sheetsInfo[ws.name] = { hr, cols: hr ? colsByHeader(ws, hr) : {} };
    for (let r = 1; r < (hr || 7); r++) for (let c = 1; c <= 8; c++) {
      const cell = ws.getCell(r, c);
      if (cell.isMerged && cell.master !== cell) continue;
      const v = plain(cell.value);
      if (typeof v === "string" && v.trim() && !/^(measurement sheet|abstract sheet)$/i.test(v.trim()))
        header.push({ sheet: ws.name, addr: numToCol(c) + r, text: v });
    }
  }

  const items = [];
  let total = null;
  if (abs) {
    const { hr, cols } = sheetsInfo[abs.name];
    for (let r = hr + 1; r <= Math.min(abs.rowCount, hr + 80); r++) {
      const sap = plain(abs.getCell(r, cols.sap || 2).value);
      const desc = txt(plain(abs.getCell(r, cols.desc || 3).value));
      const amtCell = abs.getCell(r, cols.amount || 7);
      if (sap && desc) {
        items.push({ row: r, sap: String(typeof sap === "number" ? Math.round(sap) : sap), desc,
          qtyAddr: numToCol(cols.qty) + r, rateAddr: numToCol(cols.rate) + r, amtAddr: numToCol(cols.amount || 7) + r,
          unit: txt(plain(abs.getCell(r, cols.unit).value)), qtyIsFormula: !!formulaOf(abs.getCell(r, cols.qty)) });
      } else if (!total && formulaOf(amtCell) && /^SUM\(/i.test(formulaOf(amtCell))) {
        total = numToCol(cols.amount || 7) + r;
      }
    }
  }

  const rows = [];
  const itemTotals = [];
  if (meas) {
    const { hr, cols } = sheetsInfo[meas.name];
    let curItem = "";
    for (let r = hr + 1; r <= meas.rowCount; r++) {
      const sap = plain(meas.getCell(r, cols.sap || 2).value);
      const desc = txt(plain(meas.getCell(r, cols.desc || 3).value));
      if (sap && /^\d{6,}$/.test(String(Math.round(num(sap))))) { curItem = desc; continue; }
      const dims = ["no", "len", "wid", "ht"].map((k) => (cols[k] ? meas.getCell(r, cols[k]) : null));
      const nums = dims.map((c) => (c && !formulaOf(c) && typeof plain(c.value) === "number" ? plain(c.value) : null));
      if (nums.some((x) => x !== null)) {
        rows.push({ row: r, item: curItem, desc, addrs: ["no", "len", "wid", "ht"].map((k) => (cols[k] ? numToCol(cols[k]) + r : null)),
          qtyAddr: cols.qty ? numToCol(cols.qty) + r : null });
      }
      for (let c = 1; c <= 9; c++) {
        const t = norm(plain(meas.getCell(r, c).value));
        if (/^(net|total) (total )?q(uanti)?ty/.test(t) || /^net qty/.test(t)) { itemTotals.push({ row: r, item: curItem, addr: numToCol(cols.qty || 8) + r }); break; }
      }
    }
  }

  return {
    type, version: 1, edits: {}, header, items, total, rows, itemTotals,
    sheets: { meas: meas ? meas.name : null, abs: abs ? abs.name : null }, sheetsInfo,
    sourceName: opts.fileName || null,
    bill: (header.find((h) => /RA\s*BILL|final bill/i.test(h.text)) || {}).text || "",
    work: ((header.find((h) => /name of work/i.test(h.text)) || {}).text || "").replace(/^name of work\s*:\s*/i, ""),
    woNo: ((/work order no\.?\s*:?\s*(\d+)/i.exec((header.find((h) => /work order/i.test(h.text)) || {}).text || "")) || [])[1] || "",
  };
}

export function write(wb, model) {
  for (const [key, v] of Object.entries(model.edits)) {
    const [sheet, addr] = key.split("!");
    const ws = wb.getWorksheet(sheet);
    if (ws) ws.getCell(addr).value = v;
  }
}

export function computed(model, rc) {
  const g = (sheet, addr) => num(rc.get(sheet, addr));
  const items = model.items.map((it) => ({ ...it, qty: g(model.sheets.abs, it.qtyAddr), rate: g(model.sheets.abs, it.rateAddr), amount: g(model.sheets.abs, it.amtAddr) }));
  const total = model.total ? g(model.sheets.abs, model.total) : items.reduce((s, x) => s + x.amount, 0);
  const rowQty = {};
  for (const r of model.rows) if (r.qtyAddr) rowQty[r.row] = g(model.sheets.meas, r.qtyAddr);
  return { items, total, rowQty };
}

export function periodLabel(model) { return model.bill || ""; }
export function fileName(model) { return model.sourceName || `Measurement Sheet - ${model.bill || "Bill"}.xlsx`; }
export function docKey(model) { return "measurement:" + (model.woNo || norm(model.work).slice(0, 30)); }
export function startMonth() { return ["Opened the typist's file. Tell what to change — rate, measurement, or the bill number at the top."]; }

const DIM = ["No.", "Length", "Width", "Height"];

export function fields(model, comp) {
  const out = [];
  for (const h of model.header) out.push({ id: `cell:${h.sheet}!${h.addr}`, group: "Header", label: h.text.slice(0, 60), type: "text", value: cellVal(model, h.sheet, h.addr, h.text), display: cellVal(model, h.sheet, h.addr, h.text) });
  if (comp) {
    comp.items.forEach((it, i) => {
      const g = `Abstract`;
      out.push({ id: `cell:${model.sheets.abs}!${it.rateAddr}`, group: g, label: `${i + 1}. ${it.desc} — rate`, short: `${it.desc} — Rate`, type: "money", min: 0, value: it.rate, display: "₹" + inr(it.rate, 2) });
      out.push({ id: `cell:${model.sheets.abs}!${it.qtyAddr}`, group: g, label: `${i + 1}. ${it.desc} — quantity`, short: `${it.desc} — Qty`, type: "num", readOnly: it.qtyIsFormula, value: it.qty, display: `${plainNum(round2(it.qty))} ${it.unit}` });
      out.push({ id: `amt:${i}`, group: g, label: `${i + 1}. ${it.desc} — amount`, short: `${it.desc} — Amount`, type: "money", readOnly: true, value: it.amount, display: "₹" + inr(it.amount, 2) });
    });
    out.push({ id: "total", group: "Abstract", label: "Total Amount (Abstract)", type: "money", readOnly: true, value: comp.total, display: "₹" + inr(comp.total, 2) });
  }
  return out;
}

// compact list of measurement lines for the AI (row number + description + numbers)
export function rowsForAi(model, doc) {
  const ws = doc.wb.getWorksheet(model.sheets.meas);
  const val = (a) => { const k = `${model.sheets.meas}!${a}`; return k in model.edits ? model.edits[k] : plain(ws.getCell(a).value); };
  return model.rows.map((r) => {
    const vals = r.addrs.map((a, i) => { if (!a) return ""; const v = val(a); return typeof v !== "number" ? "" : `${DIM[i]}=${plainNum(v)}`; }).filter(Boolean).join(" ");
    const q = doc.comp && doc.comp.rowQty[r.row] !== undefined ? ` => Qty=${plainNum(Math.round(doc.comp.rowQty[r.row] * 1000) / 1000)}` : "";
    return `r${r.row} [${r.item.slice(0, 30)}] ${r.desc.slice(0, 50)} | ${vals}${q}`;
  });
}

function cellVal(model, sheet, addr, fallback) {
  const k = `${sheet}!${addr}`;
  if (k in model.edits) return model.edits[k];
  return fallback !== undefined ? fallback : (model._orig && model._orig[k]);
}

export function setField(model, id, value, _master, doc) {
  const m = /^cell:(.+)!([A-Z]+\d+)$/.exec(id);
  if (!m) throw new Error("This field cannot be changed");
  const [, sheet, addr] = m;
  const ws = doc.wb.getWorksheet(sheet);
  if (!ws) throw new Error("Sheet not found");
  const cell = ws.getCell(addr);
  if (formulaOf(cell)) throw new Error("This cell is a formula — it cannot be changed directly");
  const before = plain(cell.value);
  const isNum = typeof before === "number" || (before === null && /^-?[\d.]+$/.test(String(value)));
  const v = isNum ? Number(value) : String(value);
  if (isNum && !Number.isFinite(v)) throw new Error("Number is not valid");
  model.edits[`${sheet}!${addr}`] = v;
  const label = describeCell(model, sheet, addr);
  return { id, label, from: before === null ? "—" : String(isNum ? plainNum(before) : before).slice(0, 60), to: String(isNum ? plainNum(v) : v).slice(0, 60), say: `${label.slice(0, 40)} ${isNum ? plainNum(v) : v}` };
}

// measurement lines are not listed as fields (there can be 1000 of them) — resolve them on demand
export function resolveField(model, id, doc) {
  const m = /^cell:(.+)!([A-Z]+)(\d+)$/.exec(id);
  if (!m || m[1] !== model.sheets.meas) return null;
  const row = model.rows.find((x) => x.row === +m[3]);
  if (!row || !row.addrs.includes(m[2] + m[3])) return null;
  const v = num(plain(doc.wb.getWorksheet(m[1]).getCell(m[2] + m[3]).value));
  return { id, label: describeCell(model, m[1], m[2] + m[3]), type: "num", value: v };
}

export function describeCell(model, sheet, addr) {
  const row = parseInt(addr.replace(/[A-Z]+/, ""), 10), col = addr.replace(/\d+/, "");
  if (sheet === model.sheets.abs) {
    const it = model.items.find((x) => x.row === row);
    if (it) return `${it.desc} — ${col === it.rateAddr.replace(/\d+/, "") ? "Rate" : "Qty"}`;
  }
  const r = model.rows.find((x) => x.row === row);
  if (r) { const i = r.addrs.findIndex((a) => a === addr); return `Line ${row} (${(r.desc || r.item).slice(0, 30)}) — ${DIM[i] || col}`; }
  const h = model.header.find((x) => x.sheet === sheet && x.addr === addr);
  if (h) return "Header";
  return `${sheet} ${addr}`;
}

export function validate(model, comp) {
  const out = [];
  if (comp) for (const it of comp.items) {
    if (it.rate <= 0) out.push({ level: "warn", msg: `${it.desc}: rate is 0` });
    if (it.qty < 0) out.push({ level: "error", msg: `${it.desc}: quantity is negative` });
  }
  return out;
}

export function summaryLines(model, comp) {
  return [model.bill || "", comp ? `Total ₹${inr(comp.total, 2)}` : ""].filter(Boolean);
}
