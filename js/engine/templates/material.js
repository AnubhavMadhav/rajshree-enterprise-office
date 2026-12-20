// Material Received & Consumption — one running ledger of paint received (by date) and consumed (by plant).
import { loadWorkbook, plain } from "../workbook.js";
import { colToNum, numToCol } from "../formula.js";
import { readDateCell, toUTCDate, fmtDMY, cmpYmd, num, inr, clone, norm, todayYmd, MONTHS, MONTHS_FULL, plainNum } from "../util.js";

export const type = "material";
export const title = "Material Received & Consumption";

function mainSheet(wb) {
  for (const ws of wb.worksheets) {
    for (let r = 1; r <= 6; r++) {
      const v = String(plain(ws.getCell(r, 1).value) || "");
      if (/^Date$/i.test(v.trim())) return ws;
    }
  }
  throw new Error("Material sheet (with Date header) not found");
}

// Plant / site from the file name: "Material Received & Consumption - SA-IV Plant - 14 Nov 2026.xlsx" -> "SA-IV Plant"
export function plantFromName(name) {
  const base = String(name || "").replace(/\.xlsx$/i, "").replace(/^[0-9a-f]{8}-/i, "").replace(/_/g, " ");
  const parts = base.split(/\s+-\s+/).map((s) => s.trim()).filter(Boolean);
  for (const p of parts.slice(1)) {
    if (/consum|received|^\d|^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i.test(p)) continue;
    if (/plant|shed|section|unit|site|area|rack|tank|line/i.test(p) || /[a-z]{3,}/i.test(p)) return p.slice(0, 40);
  }
  return "";
}
export async function parse(buf, opts = {}) {
  const wb = await loadWorkbook(buf);
  const ws = mainSheet(wb);
  let hr = 0;
  for (let r = 1; r <= 6; r++) if (/^Date$/i.test(String(plain(ws.getCell(r, 1).value) || "").trim())) hr = r;
  // title row with "(upto dd/mm/yyyy)"
  let titleRow = 0, titleText = "";
  for (let r = 1; r < hr; r++) {
    const v = String(plain(ws.getCell(r, 1).value) || "");
    if (/Material Received/i.test(v)) { titleRow = r; titleText = v; }
  }
  // paint columns: header row text; a merged group header (e.g. "Sigma Shield 880") + sub header colours on the next row
  const lastCol = ws.columnCount;
  const paints = [];
  let group = "";
  for (let c = 2; c <= lastCol; c++) {
    const top = plain(ws.getCell(hr, c).value);
    const cell = ws.getCell(hr, c);
    const master = cell.isMerged ? cell.master : cell;
    const topText = String(plain(master.value) || "").replace(/\s+/g, " ").trim();
    const sub = String(plain(ws.getCell(hr + 1, c).value) || "").replace(/\s+/g, " ").trim();
    if (!topText && !sub) continue;
    group = topText;
    const name = sub ? `${topText} ${sub}`.trim() : topText;
    paints.push({ col: numToCol(c), name, top: topText, sub });
  }
  // rows: receipts until "Total", then consumption rows until "Total Balance"
  let totalRow = 0, balRow = 0;
  const receipts = [], consumption = [];
  let firstReceipt = 0;
  for (let r = hr + 1; r <= ws.rowCount; r++) {
    const a = ws.getCell(r, 1);
    const av = plain(a.value);
    const at = typeof av === "string" ? av.trim() : "";
    if (/^Total Balance/i.test(at)) { balRow = r; break; }
    if (/^Total$/i.test(at)) { totalRow = r; continue; }
    if (!totalRow) {
      const d = readDateCell(av, a.numFmt);
      if (d) {
        if (!firstReceipt) firstReceipt = r;
        const qty = {};
        for (const p of paints) { const v = plain(ws.getCell(`${p.col}${r}`).value); if (v !== null && v !== "" && num(v)) qty[p.col] = num(v); }
        receipts.push({ date: d, qty, baseRow: r });
      }
    } else if (at) {
      const qty = {};
      for (const p of paints) { const v = plain(ws.getCell(`${p.col}${r}`).value); if (v !== null && v !== "" && num(v)) qty[p.col] = num(v); }
      consumption.push({ label: at.replace(/\s+/g, " "), qty, row: r, baseRow: r });
    }
  }
  if (!totalRow || !balRow) throw new Error("Total / Total Balance row not found");
  // dates in the sheet were typed in mixed formats; keep them in order as they appear
  const upto = (/upto\s*([\d\/.\-]+)/i.exec(titleText) || [])[1] || "";
  const firstCons = consumption.length ? consumption[0].row : balRow;
  return {
    type, version: 1, paints, receipts, consumption: consumption.map(({ label, qty, baseRow }) => ({ label, qty, baseRow })),
    titleText, upto: upto ? readDateCell(upto) : null, plant: plantFromName(opts.fileName),
    layout: {
      sheet: ws.name, hr, titleRow, firstReceipt: firstReceipt || hr + 2, baseTotal: totalRow, baseBal: balRow,
      gapAfterTotal: firstCons - totalRow - 1, baseFirstCons: firstCons, lastCol: colToNum(paints[paints.length - 1].col),
      baseReceiptRow: receipts.length ? receipts[receipts.length - 1].baseRow : hr + 2,
    },
  };
}

export function write(wb, model) {
  const ws = wb.getWorksheet(model.layout.sheet);
  const L = model.layout;
  const lastCol = L.lastCol;
  const style = (r) => { const out = []; for (let c = 1; c <= lastCol; c++) out[c] = clone(ws.getRow(r).getCell(c).style || {}); return { s: out, h: ws.getRow(r).height }; };
  const recS = style(L.baseReceiptRow), totS = style(L.baseTotal), consS = style(L.baseFirstCons), balS = style(L.baseBal);
  const gapS = style(L.baseTotal + 1);
  const blankS = style(L.baseBal + 1);
  const own = {};
  for (const x of [...model.receipts, ...model.consumption]) if (x.baseRow && !own[x.baseRow]) own[x.baseRow] = style(x.baseRow);
  const oldEnd = Math.max(L.baseBal, L.firstReceipt + model.receipts.length + 2 + L.gapAfterTotal + model.consumption.length);
  for (let r = L.firstReceipt; r <= oldEnd + 1; r++) for (let c = 1; c <= lastCol; c++) { const cell = ws.getRow(r).getCell(c); cell.value = null; cell.style = clone(blankS.s[c]); }
  const put = (r, st) => { const row = ws.getRow(r); if (st.h) row.height = st.h; for (let c = 1; c <= lastCol; c++) row.getCell(c).style = clone(st.s[c]); };
  let r = L.firstReceipt;
  const recs = [...model.receipts];
  for (const rc of recs) {
    put(r, (rc.baseRow && own[rc.baseRow]) || recS);
    const a = ws.getCell(r, 1);
    a.value = toUTCDate(rc.date); a.numFmt = "dd/mm/yyyy";
    for (const p of model.paints) if (rc.qty[p.col]) ws.getCell(`${p.col}${r}`).value = rc.qty[p.col];
    r++;
  }
  const lastRec = r - 1;
  const tot = r;
  put(tot, totS);
  ws.getCell(tot, 1).value = "Total";
  for (const p of model.paints) ws.getCell(`${p.col}${tot}`).value = { formula: `SUM(${p.col}${L.firstReceipt}:${p.col}${Math.max(lastRec, L.firstReceipt)})` };
  r = tot + 1;
  for (let g = 0; g < L.gapAfterTotal; g++) { put(r, gapS); r++; }
  const consRows = [];
  for (const cn of model.consumption) {
    put(r, (cn.baseRow && own[cn.baseRow]) || consS);
    ws.getCell(r, 1).value = cn.label;
    for (const p of model.paints) if (cn.qty[p.col]) ws.getCell(`${p.col}${r}`).value = cn.qty[p.col];
    consRows.push(r); r++;
  }
  put(r, balS);
  ws.getCell(r, 1).value = "Total Balance Left With Us";
  for (const p of model.paints) ws.getCell(`${p.col}${r}`).value = { formula: [`${p.col}${tot}`, ...consRows.map((x) => `${p.col}${x}`)].join("-") };
  // title "(upto dd/mm/yyyy)"
  if (L.titleRow && model.upto) {
    const t = String(model.titleText || "");
    ws.getCell(L.titleRow, 1).value = /upto/i.test(t) ? t.replace(/upto\s*[\d\/.\-]+/i, `upto ${fmtDMY(model.upto)}`) : `${t} (upto ${fmtDMY(model.upto)})`;
  }
  model._rows = { tot, consRows, bal: r };
}

export function computed(model) {
  const received = {}, used = {}, balance = {};
  for (const p of model.paints) {
    received[p.col] = model.receipts.reduce((s, x) => s + num(x.qty[p.col]), 0);
    used[p.col] = model.consumption.reduce((s, x) => s + num(x.qty[p.col]), 0);
    balance[p.col] = received[p.col] - used[p.col];
  }
  return { received, used, balance };
}

export function periodLabel(model) { return model.upto ? `upto ${fmtDMY(model.upto)}` : ""; }
export function fileName(model) {
  const d = model.upto || todayYmd();
  return `Material Received and Consumption${model.plant ? " - " + model.plant : ""} - ${d.d} ${MONTHS[d.m - 1]} ${d.y}.xlsx`;
}
export function docKey(model) { return model && model.plant ? "material:" + model.plant.toLowerCase().replace(/[^a-z0-9]+/g, "-").slice(0, 30) : "material"; }

export function startMonth(model, y, m, today = todayYmd()) {
  const before = model.upto;
  model.upto = today;
  return [`Copied the ledger (up to ${before ? fmtDMY(before) : "—"}). "Upto" date set to today.`,
    "Tell new material received (date, paint, litres) and how much was used in each plant."];
}

// ---------------------------------------------------------------- fields
export function fields(model) {
  const comp = computed(model);
  const out = [{ id: "upto", group: "Ledger", label: "Upto date (in title)", type: "date", value: model.upto, display: fmtDMY(model.upto) }];
  for (const p of model.paints) {
    out.push({ id: `paint:${p.col}`, group: "Balance (left with us)", label: p.name, type: "num", readOnly: true, paint: p.col, value: comp.balance[p.col],
      display: `${plainNum(comp.balance[p.col])} L  (received ${plainNum(comp.received[p.col])}, used ${plainNum(comp.used[p.col])})` });
  }
  model.consumption.forEach((cn, i) => {
    for (const p of model.paints) {
      out.push({ id: `cons:${i}:${p.col}`, group: cn.label, label: `${cn.label} — ${p.name}`, short: p.name, type: "num", min: 0, value: cn.qty[p.col] || 0, display: plainNum(cn.qty[p.col] || 0) + " L", hideZero: true });
    }
  });
  return out;
}

export function findPaint(model, nameOrCol) {
  const t = norm(nameOrCol);
  return model.paints.find((p) => p.col === String(nameOrCol).toUpperCase() || norm(p.name) === t) ||
    model.paints.find((p) => norm(p.name).includes(t) || t.includes(norm(p.name))) || null;
}

export function setField(model, id, value) {
  if (id === "upto") {
    if (!value || !value.y) throw new Error("Could not understand the date");
    const from = fmtDMY(model.upto); model.upto = value;
    return { id, label: "Upto date", from, to: fmtDMY(value), say: `अपटू डेट ${value.d} ${MONTHS_FULL[value.m - 1]}` };
  }
  const m = /^cons:(\d+):([A-Z]+)$/.exec(id);
  if (!m) throw new Error("This field cannot be changed");
  const cn = model.consumption[+m[1]], p = model.paints.find((x) => x.col === m[2]);
  if (!cn || !p) throw new Error("Plant or paint not found");
  const v = Number(value);
  if (!Number.isFinite(v) || v < 0) throw new Error("Litres not valid");
  const from = cn.qty[p.col] || 0;
  if (v) cn.qty[p.col] = v; else delete cn.qty[p.col];
  return { id, label: `${shortPlant(cn.label)} — ${p.name}`, from: plainNum(from) + " L", to: plainNum(v) + " L", say: `${shortPlant(cn.label)} में ${p.name} ${plainNum(v)} लीटर` };
}

export function shortPlant(label) { return String(label).replace(/^Consumed in\s*/i, "").trim(); }

// new receipt: date + paint + litres (same date -> same line)
export function addReceipt(model, date, paintCol, qty) {
  const p = model.paints.find((x) => x.col === paintCol);
  if (!p) throw new Error("Paint not found");
  const v = Number(qty);
  if (!Number.isFinite(v) || v <= 0) throw new Error("Litres not valid");
  if (!date || !date.y) throw new Error("Which date did the material come? Please tell the date");
  let rc = model.receipts.find((x) => cmpYmd(x.date, date) === 0);
  let i;
  if (!rc) {
    rc = { date, qty: {} };
    i = model.receipts.findIndex((x) => cmpYmd(x.date, date) > 0);
    if (i < 0) model.receipts.push(rc); else model.receipts.splice(i, 0, rc);
  }
  const from = rc.qty[paintCol] || 0;
  rc.qty[paintCol] = from + v;
  return { id: `rec:${fmtDMY(date)}:${paintCol}`, label: `Received ${fmtDMY(date)} — ${p.name}`, from: from ? plainNum(from) + " L" : "—", to: plainNum(rc.qty[paintCol]) + " L",
    say: `${date.d} ${MONTHS_FULL[date.m - 1]} को ${p.name} ${plainNum(v)} लीटर आया` };
}

export function removeReceipt(model, date, paintCol) {
  const rc = model.receipts.find((x) => cmpYmd(x.date, date) === 0);
  if (!rc || !rc.qty[paintCol]) throw new Error("This material entry for that date was not found");
  const p = model.paints.find((x) => x.col === paintCol);
  const from = rc.qty[paintCol];
  delete rc.qty[paintCol];
  if (!Object.keys(rc.qty).length) model.receipts.splice(model.receipts.indexOf(rc), 1);
  return { id: `rec:${fmtDMY(date)}:${paintCol}`, label: `Received ${fmtDMY(date)} — ${p.name}`, from: plainNum(from) + " L", to: "Removed", say: `${date.d} ${MONTHS_FULL[date.m - 1]} की ${p.name} की entry हटाई` };
}

export function addPlant(model, name) {
  const label = /^consumed/i.test(name) ? name : `Consumed in ${name}`;
  if (model.consumption.some((c) => norm(c.label) === norm(label))) throw new Error(`${name} already exists`);
  model.consumption.push({ label, qty: {} });
  return { id: `plant:${norm(label)}`, label: `New plant: ${shortPlant(label)}`, from: "—", to: "Added", say: `${shortPlant(label)} की line जोड़ी` };
}

export function findPlant(model, name) {
  const t = norm(name).replace(/^consumed in /, "").replace(/ plant$/, "");
  return model.consumption.findIndex((c) => { const n = norm(shortPlant(c.label)).replace(/ plant$/, ""); return n === t || n.includes(t) || t.includes(n); });
}

export function validate(model) {
  const out = [];
  const comp = computed(model);
  for (const p of model.paints) if (comp.balance[p.col] < 0) out.push({ level: "error", msg: `${p.name}: more used than received (balance ${plainNum(comp.balance[p.col])} L)` });
  for (let i = 1; i < model.receipts.length; i++) if (cmpYmd(model.receipts[i - 1].date, model.receipts[i].date) > 0)
    out.push({ level: "warn", msg: `Received dates are out of order (${fmtDMY(model.receipts[i].date)} comes after ${fmtDMY(model.receipts[i - 1].date)})` });
  if (!model.upto) out.push({ level: "error", msg: "Upto date not filled" });
  return out;
}

export function summaryLines(model) {
  const last = model.receipts[model.receipts.length - 1];
  return [`${model.paints.length} paint · ${model.consumption.length} plant`, last ? `Last received ${fmtDMY(last.date)}` : ""].filter(Boolean);
}
