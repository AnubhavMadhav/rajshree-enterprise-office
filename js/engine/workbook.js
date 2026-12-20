// Workbook helpers on top of ExcelJS (works in browser and Node).
// ExcelJS is injected so the same code runs in both places.
import { evaluate, parseAddr, numToCol, colToNum } from "./formula.js";

let ExcelJS = (typeof globalThis !== "undefined" && globalThis.ExcelJS) || null;
export function useExcelJS(lib) { ExcelJS = lib; }

export async function loadWorkbook(buf) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  return wb;
}

export async function saveWorkbook(wb) {
  recalc(wb);
  // Ask Excel / Sheets / LibreOffice to recalculate on open as a safety net.
  wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
  const out = await wb.xlsx.writeBuffer();
  return out;
}

export function sheetByName(wb, name) {
  return wb.worksheets.find((w) => w.name === name) || null;
}

export function isFormula(v) { return v && typeof v === "object" && ("formula" in v || "sharedFormula" in v); }

// Plain value of a cell (formula -> its result), rich text -> string.
export function plain(v) {
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return v;
  if (typeof v === "object") {
    if ("result" in v || "formula" in v || "sharedFormula" in v) return normResult(v.result);
    if (v.richText) return v.richText.map((r) => r.text).join("");
    if ("text" in v) return v.text;
    if ("error" in v) return null;
  }
  return v;
}
function normResult(r) {
  if (r === undefined || r === null) return null;
  if (typeof r === "object" && "error" in r) return null;
  if (typeof r === "string" && /^-?\d+(\.\d+)?$/.test(r.trim())) return parseFloat(r); // Google exports numbers as text
  return r;
}

export function cellText(ws, addr) {
  const v = plain(ws.getCell(addr).value);
  if (v === null) return "";
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  return String(v);
}

export function formulaOf(cell) {
  const v = cell.value;
  if (!isFormula(v)) return null;
  if (v.formula) return v.formula;
  // shared formula: ExcelJS exposes the translated formula on the cell
  try { if (cell.formula) return cell.formula; } catch (e) { /* ignore */ }
  return null;
}

// Recalculate every formula in the workbook and store the result in the cell (cached value).
export function recalc(wb) {
  const memo = new Map();
  const visiting = new Set();
  const sheets = new Map(wb.worksheets.map((w) => [w.name, w]));
  const errors = [];

  function getCell(sheetName, row, col) {
    const key = sheetName + "!" + row + ":" + col;
    if (memo.has(key)) return memo.get(key);
    const ws = sheets.get(sheetName);
    if (!ws) return null;
    let cell = ws.findCell(row, col);
    if (!cell) return null;
    if (cell.isMerged && cell.master && cell.master !== cell) cell = cell.master;
    const f = formulaOf(cell);
    if (!f) {
      const v = plain(cell.value);
      return v instanceof Date ? v : v;
    }
    if (visiting.has(key)) { errors.push("Circular reference at " + key); return 0; }
    visiting.add(key);
    let res;
    try {
      res = evaluate(f, { sheet: sheetName, getCell });
      if (Array.isArray(res)) res = res[0];
      if (res && typeof res === "object" && res.error) res = { error: res.error };
    } catch (e) {
      errors.push(`${sheetName}!${numToCol(col)}${row}: ${e.message}`);
      res = null;
    }
    visiting.delete(key);
    memo.set(key, res);
    return res;
  }

  for (const ws of wb.worksheets) {
    ws.eachRow({ includeEmpty: false }, (row, r) => {
      row.eachCell({ includeEmpty: false }, (cell, c) => {
        if (cell.isMerged && cell.master && cell.master !== cell) return;
        const f = formulaOf(cell);
        if (!f) return;
        const res = getCell(ws.name, r, c);
        const formula = f.startsWith("=") ? f.slice(1) : f;
        cell.value = res && typeof res === "object" && res.error
          ? { formula, result: { error: res.error } }
          : { formula, result: typeof res === "number" ? cleanFloat(res) : res };
      });
    });
  }
  return { errors, get: (sheet, addr) => { const a = parseAddr(addr); return getCell(sheet, a.row, a.col); } };
}

function cleanFloat(x) { return Math.abs(x - Math.round(x)) < 1e-9 ? Math.round(x) : parseFloat(x.toPrecision(15)); }

// Copy style + optional value from one row to another (used when adding rows).
export function copyRowStyle(ws, fromRow, toRow, lastCol) {
  const src = ws.getRow(fromRow), dst = ws.getRow(toRow);
  if (src.height) dst.height = src.height;
  for (let c = 1; c <= lastCol; c++) {
    const s = src.getCell(c), d = dst.getCell(c);
    d.style = JSON.parse(JSON.stringify(s.style || {}));
  }
}

export function clearRow(ws, r, lastCol, styleFromRow) {
  const row = ws.getRow(r);
  for (let c = 1; c <= lastCol; c++) {
    const cell = row.getCell(c);
    cell.value = null;
    if (styleFromRow) cell.style = JSON.parse(JSON.stringify(ws.getRow(styleFromRow).getCell(c).style || {}));
  }
}

export { numToCol, colToNum, parseAddr };
