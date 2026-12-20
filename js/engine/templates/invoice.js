// Tax Invoice (GSFC works-contract invoice, sheet "Invoice").
import { loadWorkbook, plain } from "../workbook.js";
import { readDateCell, toUTCDate, fmtDMY, num, inr, amountInWords, ordinal, todayYmd, MONTHS, MONTHS_FULL, round2, parseDateText } from "../util.js";

export const type = "invoice";
export const title = "Tax Invoice";

function ws0(wb) { return wb.getWorksheet("Invoice") || wb.worksheets[0]; }

// Find a cell whose text starts with a label (labels are what stays stable between invoices).
function findLabel(ws, re, maxRow = 60) {
  for (let r = 1; r <= maxRow; r++) for (let c = 1; c <= 8; c++) {
    const v = plain(ws.getCell(r, c).value);
    if (typeof v === "string" && re.test(v)) return { r, c, text: v };
  }
  return null;
}
const addr = (p) => (p ? String.fromCharCode(64 + p.c) + p.r : null);

export async function parse(buf) {
  const wb = await loadWorkbook(buf);
  const ws = ws0(wb);
  const L = {};
  const invNoLbl = findLabel(ws, /^Invoice No/i), dateLbl = findLabel(ws, /^Date\s*:/i);
  if (!invNoLbl) throw new Error("Invoice No. cell not found");
  L.invoiceNo = String.fromCharCode(65 + invNoLbl.c) + invNoLbl.r; // value is in the next column
  L.date = String.fromCharCode(65 + dateLbl.c) + dateLbl.r;
  const wo = findLabel(ws, /^1\.\s*Work order No/i), work = findLabel(ws, /^2\.\s*Name of Work/i);
  const ser = findLabel(ws, /^3\.\s*Continue\/Serial/i), com = findLabel(ws, /^4\.\s*Date of Commencement/i);
  const compl = findLabel(ws, /Actual Dt\.?\s*of Completion/i);
  const item = findLabel(ws, /^Item in Brief/i);
  const words = findLabel(ws, /^Amount\s*:\s*Rs/i);
  const sgst = findLabel(ws, /^SGST@/i), cgst = findLabel(ws, /^CGST@/i);
  L.wo = addr(wo); L.work = addr(work); L.com = addr(com); L.compl = addr(compl); L.words = addr(words);
  L.serial = ser ? String.fromCharCode(65 + 4) + ser.r : null; // bill serial lives in column E of that line
  const firstItem = item ? item.r + 2 : 26;
  const totLbl = findLabel(ws, /^\(\s*A\s*\)$/);
  const lastItem = totLbl ? totLbl.r - 1 : firstItem + 2;
  L.itemRows = [];
  for (let r = firstItem; r <= lastItem; r++) L.itemRows.push(r);
  const merged = (addr) => { const c = ws.getCell(addr); return c.isMerged && c.master === c; };
  L.unitMerged = L.itemRows.map((r) => merged("C" + r));

  const woM = /Work order No\.?\s*([\w\/-]+)\s*dated\s*([\d.\/-]+)/i.exec(wo ? wo.text : "") || [];
  const model = {
    type, version: 1, layout: L,
    invoiceNo: String(plain(ws.getCell(L.invoiceNo).value) || "").trim(),
    date: readDateCell(plain(ws.getCell(L.date).value), ws.getCell(L.date).numFmt),
    woNo: woM[1] || "", woDate: woM[2] || "",
    work: work ? work.text.replace(/^2\.\s*Name of Work\s*:\s*/i, "").trim() : "",
    serial: L.serial ? String(plain(ws.getCell(L.serial).value) || "").trim() : "",
    commencement: com ? com.text.replace(/^4\.\s*Date of Commencement\s*-?\s*/i, "").trim() : "",
    completion: compl ? compl.text.replace(/^.*Completion\s*:\s*/i, "").trim() : "",
    items: L.itemRows.map((r, i) => {
      const g = (c) => plain(ws.getCell(c + r).value);
      const n = (c) => (L.unitMerged[i] || typeof g(c) !== "number" ? null : g(c)); // inside the merged "as per abstract" cell -> no qty/rate
      return { desc: String(g("B") || "").trim(), unit: String(g("C") || "").trim(), qty: n("D"), rate: n("E"),
        amount: g("F") === null ? null : num(g("F")), sr: g("A") };
    }),
    gstRate: sgst ? parseFloat(/@\s*([\d.]+)/.exec(sgst.text)[1]) : 9,
    hasCgst: !!cgst,
  };
  return model;
}

export function write(wb, model) {
  const ws = ws0(wb);
  const L = model.layout;
  ws.getCell(L.invoiceNo).value = model.invoiceNo;
  if (model.date) {
    const c = ws.getCell(L.date);
    c.value = toUTCDate(model.date);
    c.numFmt = "dd-mm-yyyy";
  } else ws.getCell(L.date).value = null;
  if (L.wo) ws.getCell(L.wo).value = `1. Work order No. ${model.woNo} dated ${model.woDate}`;
  if (L.work) ws.getCell(L.work).value = `2. Name of Work : ${model.work}`;
  if (L.serial) ws.getCell(L.serial).value = model.serial;
  if (L.com) ws.getCell(L.com).value = `4. Date of Commencement- ${model.commencement}`;
  if (L.compl) ws.getCell(L.compl).value = `Actual Dt.of Completion : ${model.completion}`;
  model.items.forEach((it, i) => {
    const r = L.itemRows[i];
    const used = !!(it.desc || it.amount !== null);
    ws.getCell("A" + r).value = used ? countUsed(model, i) : null;
    ws.getCell("B" + r).value = it.desc || null;
    ws.getCell("C" + r).value = it.unit || null;
    if (!L.unitMerged[i]) { ws.getCell("D" + r).value = it.qty; ws.getCell("E" + r).value = it.rate; }
    ws.getCell("F" + r).value = it.amount === null ? null : round2(it.amount);
  });
  if (L.words) ws.getCell(L.words).value = `Amount: Rs. ${amountInWords(totals(model).grand)} only`;
}

function countUsed(model, i) { return model.items.slice(0, i + 1).filter((x) => x.desc || x.amount !== null).length; }
export function itemsTotal(model) { return model.items.reduce((s, x) => s + num(x.amount), 0); }
export function totals(model) {
  const a = itemsTotal(model);
  const sgst = a * model.gstRate / 100, cgst = model.hasCgst ? a * model.gstRate / 100 : 0;
  const before = a + sgst + cgst;
  return { amount: a, sgst, cgst, gst: sgst + cgst, before, grand: Math.round(before) };
}
export function computed(model) { return totals(model); }

export function periodLabel(model) { return model.date ? `${model.date.d} ${MONTHS[model.date.m - 1]} ${model.date.y}` : ""; }
export function fileName(model) {
  const d = model.date ? `${MONTHS[model.date.m - 1]} ${model.date.y}` : "";
  const ser = model.serial ? ` - ${model.serial}` : "";
  return `Tax Invoice${ser} - ${d}.xlsx`.replace(/ - \.xlsx$/, ".xlsx");
}
export function docKey(model) { return "invoice:" + (model.woNo || "x"); }

// Financial year of a date: Apr 2026 - Mar 2027 -> "26-27"
export function fy(d) { const y = d.m >= 4 ? d.y : d.y - 1; return `${String(y).slice(2)}-${String(y + 1).slice(2)}`; }

export function nextInvoiceNo(no, date) {
  const m = /^(.*?)(\d{2}-\d{2})\/(\d+)\s*$/.exec(no || "");
  if (!m) return no;
  const f = date ? fy(date) : m[2];
  return f === m[2] ? `${m[1]}${m[2]}/${parseInt(m[3], 10) + 1}` : `${m[1]}${f}/1`;
}
export function nextSerial(s) {
  const m = /^(\d+)(st|nd|rd|th)\s+(RA Bill.*)$/i.exec(s || "");
  if (!m) return null;
  return `${ordinal(parseInt(m[1], 10) + 1)} ${m[3]}`;
}

// "RE/26-27/7" vs "RE/26-27/5": which one is later (financial year first, then number)
export function laterInvoiceNo(a, b) {
  const k = (s) => { const m = /(\d{2})-(\d{2})\/(\d+)\s*$/.exec(s || ""); return m ? [+m[1], +m[3]] : null; };
  const ka = k(a), kb = k(b);
  if (!kb) return a; if (!ka) return b;
  return kb[0] > ka[0] || (kb[0] === ka[0] && kb[1] > ka[1]) ? b : a;
}
// highest invoice number saved so far, over all work orders (from the Drive index: docs[*].latest/history .ref)
export function lastInvoiceNoFrom(docs) {
  let best = "";
  for (const v of Object.values(docs || {})) {
    if (!v || (v.type && v.type !== "invoice")) continue;
    for (const it of [v.latest, ...(v.history || [])]) if (it && it.ref) best = best ? laterInvoiceNo(best, it.ref) : it.ref;
  }
  return best;
}
// ctx.lastInvoiceNo: the highest invoice number used for ANY work order (one running series)
export function startMonth(model, y, m, today = todayYmd(), ctx = {}) {
  const notes = [];
  const date = today;
  const oldNo = model.invoiceNo;
  model.invoiceNo = nextInvoiceNo(laterInvoiceNo(model.invoiceNo, ctx.lastInvoiceNo), date);
  notes.push(`Invoice No. ${oldNo} → ${model.invoiceNo}`);
  model.date = date;
  notes.push(`Date: today (${fmtDMY(date)})`);
  const ns = nextSerial(model.serial);
  if (ns) { notes.push(`Bill: ${model.serial} → ${ns}`); model.serial = ns; }
  else notes.push(`Bill "${model.serial}" — cannot make the next number automatically, please say or type it`);
  for (const it of model.items) if (it.desc || it.amount !== null) it.amount = null;
  notes.push("Fill the new amount (or take it from Measurement). Change the work description if needed.");
  return notes;
}

export function fields(model, comp) {
  const t = totals(model);
  return [
    { id: "invoiceNo", group: "Invoice", label: "Invoice No.", type: "text", value: model.invoiceNo, display: model.invoiceNo },
    { id: "date", group: "Invoice", label: "Invoice date", type: "date", value: model.date, display: fmtDMY(model.date), required: true },
    { id: "serial", group: "Invoice", label: "Bill number (e.g. 5th RA Bill)", type: "text", value: model.serial, display: model.serial },
    ...itemFields(model),
    { id: "gst", group: "Amount", label: `GST (SGST ${model.gstRate}% + CGST ${model.gstRate}%)`, type: "money", readOnly: true, value: t.gst, display: "₹" + inr(t.gst, 2) },
    { id: "grand", group: "Amount", label: "Bill amount with GST", type: "money", readOnly: true, value: t.grand, display: "₹" + inr(t.grand) },
    { id: "words", group: "Amount", label: "Amount in words", type: "text", readOnly: true, value: amountInWords(t.grand), display: `Rs. ${amountInWords(t.grand)} only` },
    { id: "woNo", group: "Work order", label: "Work order No.", type: "text", value: model.woNo, display: model.woNo, rare: true },
    { id: "woDate", group: "Work order", label: "Work order date", type: "text", value: model.woDate, display: model.woDate, rare: true },
    { id: "work", group: "Work order", label: "Name of Work", type: "text", value: model.work, display: model.work, rare: true },
    { id: "commencement", group: "Work order", label: "Date of Commencement", type: "text", value: model.commencement, display: model.commencement, rare: true },
    { id: "completion", group: "Work order", label: "Actual date of completion", type: "text", value: model.completion, display: model.completion, rare: true },
  ];
}

function itemFields(model) {
  const out = [];
  const unitMerged = model.layout.unitMerged || [];
  model.items.forEach((it, i) => {
    if (!(it.desc || it.amount !== null)) return;
    const g = `Item ${countUsed(model, i)}`;
    out.push({ id: `item:${i}.desc`, group: g, label: `Item ${i + 1} — description (work)`, short: "Description", type: "text", value: it.desc, display: it.desc || "—" });
    out.push({ id: `item:${i}.unit`, group: g, label: `Item ${i + 1} — unit`, short: "Unit", type: "text", value: it.unit, display: it.unit || "—", rare: true });
    if (!unitMerged[i]) {
      out.push({ id: `item:${i}.qty`, group: g, label: `Item ${i + 1} — quantity`, short: "Quantity", type: "num", min: 0, value: it.qty, display: it.qty === null ? "—" : String(it.qty), rare: it.qty === null });
      out.push({ id: `item:${i}.rate`, group: g, label: `Item ${i + 1} — unit rate`, short: "Unit rate", type: "money", min: 0, value: it.rate, display: it.rate === null ? "—" : inr(it.rate, 2), rare: it.rate === null });
    }
    out.push({ id: `item:${i}.amount`, group: g, label: `Item ${i + 1} — amount (before GST)`, short: "Amount", type: "money", min: 0, value: it.amount, display: it.amount === null ? "—" : "₹" + inr(it.amount, 2), required: true });
  });
  return out;
}

// the first item's amount is also called "amount" (used by voice and by "Measurement se amount lo")
export function resolveField(model, id) {
  if (id === "amount") { const i = model.items.findIndex((x) => x.desc || x.amount !== null); return { id: `item:${Math.max(0, i)}.amount`, type: "money", label: "Amount", value: model.items[Math.max(0, i)].amount }; }
  return null;
}

const LABEL = { invoiceNo: "Invoice No.", date: "Invoice date", serial: "Bill number", woNo: "Work order No.", woDate: "Work order date", work: "Name of Work", commencement: "Date of Commencement", completion: "Date of completion" };
const SAY = { invoiceNo: "इनवॉइस नंबर", date: "इनवॉइस की तारीख़", serial: "बिल", amount: "अमाउंट", woNo: "वर्क ऑर्डर नंबर", woDate: "वर्क ऑर्डर की तारीख़", work: "काम का नाम", commencement: "काम शुरू होने की तारीख़", completion: "काम पूरा होने की तारीख़" };

export function setField(model, id, value) {
  const im = /^item:(\d+)\.(desc|unit|qty|rate|amount)$/.exec(id);
  if (im) return setItem(model, +im[1], im[2], value, id);
  if (!(id in LABEL)) throw new Error("This field cannot be changed");
  const before = model[id];
  let shown, say;
  if (id === "date") {
    if (!value || !value.y) throw new Error("Could not understand the date");
    model.date = value; shown = fmtDMY(value); say = `${SAY.date} ${value.d} ${MONTHS_FULL[value.m - 1]} ${value.y}`;
  } else if (id === "completion" || id === "commencement" || id === "woDate") {
    const d = typeof value === "object" && value && value.y ? value : parseDateText(String(value));
    model[id] = d ? `${String(d.d).padStart(2, "0")}.${String(d.m).padStart(2, "0")}.${d.y}` : String(value);
    shown = model[id]; say = `${SAY[id]} ${shown}`;
  } else {
    model[id] = String(value).trim(); shown = model[id]; say = `${SAY[id]} ${shown}`;
  }
  const from = id === "date" ? fmtDMY(before) : (before || "—");
  return { id, label: LABEL[id], from, to: shown, say };
}

function setItem(model, i, k, value, id) {
  const it = model.items[i];
  if (!it) throw new Error("The invoice does not have that many item lines");
  const before = it[k];
  const n = i + 1;
  const NAMES = { desc: "description", unit: "unit", qty: "quantity", rate: "unit rate", amount: "amount" };
  if (k === "desc" || k === "unit") {
    it[k] = String(value).trim();
    return { id, label: `Item ${n} — ${NAMES[k]}`, from: before || "—", to: it[k], say: `आइटम ${n} का ${k === "desc" ? "डिस्क्रिप्शन" : "यूनिट"} ${it[k]}` };
  }
  const v = Number(value);
  if (!Number.isFinite(v) || v < 0) throw new Error("Number is not valid");
  it[k] = k === "qty" ? v : round2(v);
  if ((k === "qty" || k === "rate") && it.qty !== null && it.rate !== null) it.amount = round2(it.qty * it.rate);
  const show = (x) => (x === null || x === undefined ? "—" : k === "qty" ? String(x) : "₹" + inr(x, 2));
  return { id, label: `Item ${n} — ${NAMES[k]}`, from: show(before), to: show(it[k]), say: `आइटम ${n} ${k === "amount" ? "अमाउंट" : NAMES[k]} ${k === "qty" ? v : inr(Math.round(v)) + " रुपये"}` };
}

export function addItem(model, desc, amount) {
  const i = model.items.findIndex((x) => !x.desc && x.amount === null);
  if (i < 0) throw new Error(`The invoice has only ${model.items.length} item lines`);
  model.items[i].desc = String(desc || "").trim();
  if (amount !== undefined && amount !== null && amount !== "") model.items[i].amount = round2(Number(amount));
  return { id: `item:${i}.desc`, label: `New item ${countUsed(model, i)}`, from: "—", to: model.items[i].desc || "(no name)", say: `नया आइटम जोड़ा ${model.items[i].desc}` };
}
export function removeItem(model, i) {
  const it = model.items[i];
  if (!it || !(it.desc || it.amount !== null)) throw new Error("This item does not exist");
  if (model.items.filter((x) => x.desc || x.amount !== null).length === 1) throw new Error("At least one item is needed");
  const from = it.desc;
  Object.assign(it, { desc: "", unit: "", qty: null, rate: null, amount: null });
  return { id: `item:${i}.desc`, label: `Item removed`, from, to: "Removed", say: `आइटम हटाया` };
}

export function validate(model) {
  const out = [];
  model.items.forEach((it, i) => {
    if (!(it.desc || it.amount !== null)) return;
    if (it.amount === null) out.push({ level: "error", msg: `Item ${countUsed(model, i)}: amount not filled`, field: `item:${i}.amount` });
    if (!it.desc) out.push({ level: "warn", msg: `Item ${countUsed(model, i)}: description is empty` });
  });
  if (itemsTotal(model) <= 0) out.push({ level: "error", msg: "Amount is 0" });
  if (!model.date) out.push({ level: "error", msg: "Invoice date not filled", field: "date" });
  if (!/\/\d+$/.test(model.invoiceNo)) out.push({ level: "warn", msg: `Invoice No. "${model.invoiceNo}" looks unusual` });
  if (model.date) {
    const m = /(\d{2})-(\d{2})\//.exec(model.invoiceNo);
    if (m && `${m[1]}-${m[2]}` !== fy(model.date)) out.push({ level: "warn", msg: `Invoice No. has year ${m[1]}-${m[2]}, but the date is in year ${fy(model.date)}` });
  }
  return out;
}

export function summaryLines(model) {
  const t = totals(model);
  return [`${model.invoiceNo} · ${model.serial}`, t.amount ? `₹${inr(t.grand)} (with GST)` : "Amount pending"];
}
