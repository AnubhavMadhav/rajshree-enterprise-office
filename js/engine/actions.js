// Apply a list of actions (from the AI or from taps) to a document. Every action is checked here;
// the AI never writes to the file directly.
import { parseDateText, num, todayYmd } from "./util.js";
import * as wage from "./templates/wage.js";
import * as material from "./templates/material.js";
import * as invoice from "./templates/invoice.js";

export function parseValue(type, v, ctx = {}) {
  if (v === null || v === undefined) return null;
  if (typeof v === "object" && v.y) return v;
  const s = String(v).trim();
  switch (type) {
    case "int": case "num": case "money": {
      const n = parseFloat(s.replace(/[,₹\s]/g, "").replace(/rs\.?/i, ""));
      if (!Number.isFinite(n)) throw new Error(`"${s}" is not a number`);
      return n;
    }
    case "date": {
      const d = parseDateText(s, ctx.year || todayYmd().y);
      if (!d) throw new Error(`Could not understand the date "${s}"`);
      return d;
    }
    case "month": {
      const m = /^(\d{1,2})[\/\-](\d{4})$/.exec(s);
      if (m) return { y: +m[2], m: +m[1] };
      const d = parseDateText("1 " + s);
      if (d) return { y: d.y, m: d.m };
      throw new Error(`Could not understand the month "${s}"`);
    }
    default: return s;
  }
}

function ctxYear(doc) {
  const m = doc.model;
  return (m.period && m.period.y) || (m.date && m.date.y) || (m.upto && m.upto.y) || todayYmd().y;
}

export async function applyActions(doc, actions) {
  const applied = [], errors = [];
  if (!actions || !actions.length) return { applied, errors };
  doc.snapshot();
  const fieldsNow = () => doc.fields();
  for (const a of expand(doc, actions)) {
    try {
      const chs = await applyOne(doc, a, fieldsNow);
      for (const ch of [].concat(chs || [])) { doc.record(ch); applied.push(ch); }
      await doc.refresh();
    } catch (e) {
      errors.push(e.message || String(e));
    }
  }
  if (!applied.length) doc.history.pop(); // nothing changed: drop the undo point
  // a later change to the same thing replaces the earlier one ("sabke 22, Ramesh ke 25")
  const last = new Map();
  applied.forEach((c, i) => last.set(c.id, i));
  const final = applied.filter((c, i) => last.get(c.id) === i);
  return { applied: final, errors };
}

// "emp:*.paidOn" -> one action per employee
function expand(doc, actions) {
  const out = [];
  for (const a of actions) {
    if (a && a.target && a.target.startsWith("emp:*") && doc.type === "wage") {
      const k = a.target.split(".").pop();
      for (const e of doc.model.employees) out.push({ ...a, target: `emp:${e.key}.${k}` });
    } else out.push(a);
  }
  return out;
}

async function applyOne(doc, a, fieldsNow) {
  const T = doc.T, model = doc.model, master = doc.master;
  const op = (a.op || "set").toLowerCase();
  if (op === "set" || op === "add" || op === "subtract") {
    const f = fieldsNow().find((x) => x.id === a.target) || (T.resolveField ? T.resolveField(model, a.target, doc) : null);
    if (!f) throw new Error(`"${a.target}" not found`);
    if (f.readOnly) throw new Error(`${f.label} is calculated automatically — it cannot be changed directly`);
    let v = parseValue(f.type, a.value, { year: ctxYear(doc) });
    if (op !== "set") {
      if (!["int", "num", "money"].includes(f.type)) throw new Error(`Cannot add/subtract in ${f.label}`);
      v = num(f.value) + (op === "add" ? v : -v);
    }
    return T.setField(model, f.id, v, master, doc);  // f.id: a short name like "amount" may resolve to a real field
  }
  if (doc.type === "wage") {
    if (op === "remove") return wage.removeEmployee(model, a.target.replace(/^emp:/, "").split(".")[0], master);
    if (op === "add_employee") {
      const uan = String(a.target || "").replace(/^person:/, "");
      const p = master[uan];
      if (!p) throw new Error("This person is not in the employee list — use 'Add employee'");
      const days = a.value === undefined || a.value === null || a.value === "" ? undefined : parseValue("int", a.value);
      return wage.addEmployee(model, p, days);
    }
  }
  if (doc.type === "material") {
    const paint = a.paint || String(a.target || "").replace(/^paint:/, "");
    if (op === "add_receipt" || op === "remove_receipt") {
      const p = material.findPaint(model, paint);
      if (!p) throw new Error(`Paint "${paint}" not found in the list`);
      const d = parseValue("date", a.date || a.value2, { year: ctxYear(doc) });
      return op === "add_receipt" ? material.addReceipt(model, d, p.col, parseValue("num", a.value)) : material.removeReceipt(model, d, p.col);
    }
    if (op === "add_plant") return material.addPlant(model, String(a.value || a.target));
  }
  if (doc.type === "invoice") {
    if (op === "add_item") return invoice.addItem(model, a.value, a.amount);
    if (op === "remove_item") { const m = /^item:(\d+)/.exec(String(a.target || "")); if (!m) throw new Error("Which item?"); return invoice.removeItem(model, +m[1]); }
  }
  throw new Error(`This action (${op}) is not available here`);
}
