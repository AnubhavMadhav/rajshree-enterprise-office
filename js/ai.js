// Turns speech (audio or text) into actions using Gemini, through the Apps Script backend.
// The prompt lists exactly which things may be changed; the app checks every action again.
import { fmtDMY, MONTHS_FULL, plainNum, todayYmd, inr } from "./engine/util.js";
import * as material from "./engine/templates/material.js";
import { rowsForAi } from "./engine/templates/measurement.js";

export const RESPONSE_SCHEMA = {
  type: "OBJECT",
  properties: {
    transcript: { type: "STRING", description: "What the person said, written in Roman script (Hinglish), exactly as spoken" },
    intent: { type: "STRING", enum: ["edit", "confirm", "cancel", "undo", "question", "other"] },
    actions: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        properties: {
          op: { type: "STRING", enum: ["set", "add", "subtract", "remove", "add_employee", "add_receipt", "remove_receipt", "add_plant", "add_item", "remove_item"] },
          target: { type: "STRING" },
          value: { type: "STRING" },
          date: { type: "STRING" },
          paint: { type: "STRING" },
          amount: { type: "STRING" },
        },
        required: ["op"],
      },
    },
    question: { type: "STRING", description: "Short question in plain Hinglish (Hindi in Roman letters) if something is unclear; empty otherwise" },
  },
  required: ["transcript", "intent", "actions"],
};

const RULES = `You help Umesh Kumar Madhav, owner of RAJSHREE ENTERPRISE (a painting contractor in Vadodara), update his monthly office documents by voice.
He speaks Hindi mixed with English words (Hinglish), often casually. Convert what he says into "actions" on the document described below.

STRICT RULES
1. Use ONLY the target ids listed in the document section. Never invent ids. Never change things he did not mention.
2. Numbers: convert spoken Hindi numbers to digits. Examples: "baais"=22, "pachchis"=25, "saadhe teen sau"=350, "dhai sau"=250, "dedh hazaar"=1500,
   "paune do hazaar"=1750, "sawa sau"=125, "do hazaar"=2000, "pandrah sau"=1500, "ek lakh bees hazaar"=120000, "teen lakh pachaas hazaar"=350000,
   "nau lakh saath hazaar paanch sau"=960500. "dus/das"=10, "gyarah"=11, "barah"=12, "terah"=13, "chaudah"=14, "pandrah"=15, "solah"=16,
   "satrah"=17, "atharah"=18, "unnees"=19, "bees"=20, "ikkis"=21, "tees"=30. value must be plain digits like "2000" or "1250.50", no commas, no units.
3. Dates: write as dd/mm/yyyy. "7 tarikh" or "saat tareekh" means day 7; if month/year not said, use the month that makes sense from TODAY
   (payments for a wage period are usually made in the month after it). "aaj" = today, "kal" = yesterday when talking about something done.
4. "sabka", "sab ke", "sabhi", "everyone" for employees: use target "emp:*.<field>" (one action covers everyone).
   If he says "sabka 7 tarikh, sirf X ka 18 tarikh", give the "*" action first and then the specific one.
5. People: for privacy the app has replaced every person's name with a code before you see the text — E1, E2 … are the people in this
   month's register, P1, P2 … are past employees. Use these codes in targets (emp:E3.days, person:P1). A code like AMBIG1 means the app
   could not tell which person was meant: never act on AMBIG, and put a short question asking "Kaunse wale?" in "question".
   You will never see real names; do not ask for them.
6. "add" adds to the current number ("aur 500"), "subtract" reduces it, "set" replaces it. Default is set.
7. intent: "edit" when he asks for changes; "confirm" when he says it is correct / save it ("haan sahi hai", "theek hai save karo", "pakka karo");
   "cancel" for "nahi/galat/rehne do" without new values; "undo" for "pichhla wapas karo / undo"; "question" if he only asks something; else "other".
8. transcript: repeat his (already masked) words in Roman letters.
9. question: one short question in plain, everyday Hinglish (Hindi written in Roman letters, with common English words like "invoice", "amount", "date", "days"; no difficult Hindi words) when needed; otherwise empty string. Example: "Kaunse Khan ke 20 din? E7 ya E9?"`;

// Employees are called E1, E2… and past employees P1, P2… in the prompt, so no UAN is sent to the AI.
function aliases(doc) {
  const fwd = {}, back = {};
  if (doc.type === "wage") {
    doc.model.employees.forEach((e, i) => { fwd["emp:" + e.key] = "emp:E" + (i + 1); back["E" + (i + 1)] = e.key; });
    const inReg = new Set(doc.model.employees.map((e) => e.uan));
    Object.values(doc.master).filter((m) => m.uan && !inReg.has(m.uan)).forEach((m, i) => { fwd["person:" + m.uan] = "person:P" + (i + 1); back["P" + (i + 1)] = m.uan; });
  }
  doc._ai = { fwd, back };
  return doc._ai;
}

export function buildContext(doc, today = todayYmd()) {
  const T = doc.type;
  const A = aliases(doc);
  const eid = (e) => A.fwd["emp:" + e.key] || "emp:" + e.key;
  const lines = [`TODAY: ${fmtDMY(today)} (${today.d} ${MONTHS_FULL[today.m - 1]} ${today.y})`, `DOCUMENT: ${doc.T.title}`];
  const fields = doc.fields();
  if (T === "wage") {
    const p = doc.model.period;
    lines.push(`WAGE PERIOD: ${MONTHS_FULL[p.m - 1]} ${p.y} (target "period", value as mm/yyyy)`);
    lines.push("EMPLOYEES in this register (code, designation, current values):");
    doc.model.employees.forEach((e) => {
      lines.push(`- ${eid(e)} | ${e.desig || ""} | days=${e.days ?? "blank"} | paidOn=${e.paidOn ? fmtDMY(e.paidOn) : "blank"} | advance=${e.advance}${["society", "insurance", "fine", "damages", "itax", "others"].filter((k) => e[k]).map((k) => ` | ${k}=${e[k]}`).join("")} | basicRate=${e.basicRate} daRate=${e.daRate}`);
    });
    lines.push("Field suffixes for each employee: .days (days worked, 0-31), .paidOn (payment date), .advance (advance deducted, rupees), .society, .insurance, .fine, .damages, .itax, .others (other deductions, rupees), .basicRate, .daRate (per day rates), .desig (designation)");
    lines.push('Example targets: "emp:E1.days", "emp:*.paidOn"');
    const inReg = new Set(doc.model.employees.map((e) => e.uan));
    const past = Object.values(doc.master).filter((m) => m.uan && !inReg.has(m.uan));
    if (past.length) {
      lines.push("PAST EMPLOYEES not in this month's register (use op add_employee, target person:P<n>, value = days if said):");
      for (const m of past) lines.push(`- ${A.fwd["person:" + m.uan]} | ${m.desig || ""}`);
    }
    lines.push('To remove someone from this month: op "remove", target "emp:E<n>".');
  } else if (T === "invoice") {
    lines.push("FIELDS (target = id):");
    for (const f of fields) if (!f.readOnly) lines.push(`- ${f.id}: ${f.label} = ${f.display || "blank"} (${f.type})`);
    lines.push(`Computed automatically (cannot be set): GST, total with GST, amount in words.`);
    lines.push('Amounts are before GST. If he says a total WITH GST, ask in "question" for the amount before GST. "amount" alone means item 1 amount.');
    lines.push('Item description (kaam ka naam / item in brief) can change: target "item:<n>.desc". New item line: op "add_item", value = description, amount = rupees. Remove: op "remove_item", target "item:<n>".');
    lines.push('Invoice date: target "date" (dd/mm/yyyy). Dates inside text fields (commencement, completion, work order date) are written dd.mm.yyyy.');
  } else if (T === "material") {
    const comp = material.computed(doc.model);
    lines.push(`UPTO DATE (target "upto"): ${fmtDMY(doc.model.upto)}`);
    lines.push("PAINTS (paint id = column letter, current balance in litres):");
    for (const p of doc.model.paints) lines.push(`- ${p.col}: ${p.name} (balance ${plainNum(comp.balance[p.col])} L)`);
    lines.push("PLANTS (consumption so far, litres). Consumption numbers are running totals for that plant:");
    doc.model.consumption.forEach((c, i) => {
      lines.push(`- plant ${i}: ${c.label}: ` + doc.model.paints.map((p) => `${p.col}=${plainNum(c.qty[p.col] || 0)}`).join(", "));
    });
    lines.push('New material received: op "add_receipt", paint "<column letter>", value litres, date dd/mm/yyyy (ask if date missing).');
    lines.push('Material used in a plant: target "cons:<plant index>:<column letter>". If he says "X litre aur laga/use hua" use op "add"; if he says the total ("kul", "total") use "set".');
    lines.push('New plant: op "add_plant", value = plant name. Wrong receipt: op "remove_receipt" with paint and date.');
  } else if (T === "measurement") {
    lines.push("HEADER TEXT CELLS (target = id, value = full new text):");
    for (const f of fields.filter((x) => x.group === "Header")) lines.push(`- ${f.id}: "${f.display}"`);
    lines.push("ABSTRACT ITEMS:");
    for (const f of fields.filter((x) => x.group === "Abstract" && !x.readOnly)) lines.push(`- ${f.id}: ${f.label} = ${f.value}`);
    lines.push(`MEASUREMENT LINES (sheet "${doc.model.sheets.meas}"; to change a number use target "cell:${doc.model.sheets.meas}!<column><row>" where columns are No.=${colLetter(doc, "no")}, Length=${colLetter(doc, "len")}, Width=${colLetter(doc, "wid")}, Height=${colLetter(doc, "ht")}):`);
    for (const l of rowsForAi(doc.model, doc)) lines.push(l);
  }
  return lines.join("\n");
}

function colLetter(doc, k) {
  const info = doc.model.sheetsInfo[doc.model.sheets.meas];
  const c = info && info.cols[k];
  return c ? String.fromCharCode(64 + c) : "?";
}

// People list for the privacy mask (names stay on the phone; only the codes go out)
export function peopleFor(doc) {
  if (doc.type !== "wage") return [];
  const A = aliases(doc);
  const out = [];
  for (const [code, key] of Object.entries(A.back)) {
    const e = code.startsWith("E") ? doc.model.employees.find((x) => x.key === key) : null;
    const m = doc.master[e ? e.uan : key] || {};
    const names = [m.slipName, m.name, e && e.name].filter(Boolean);
    out.push({ alias: code, names: [...new Set(names)] });
  }
  return out;
}

// Text only (already masked). Audio is never sent.
export function buildRequest(doc, { text, recentChanges = [] }, today) {
  const ctx = buildContext(doc, today);
  const parts = [{ text: ctx }];
  if (text) parts.push({ text: `His instruction: "${text}"` });
  return {
    systemInstruction: { parts: [{ text: RULES }] },
    contents: [{ role: "user", parts }],
    generationConfig: { responseMimeType: "application/json", responseSchema: RESPONSE_SCHEMA, temperature: 0.1 },
  };
}

export function parseResponse(json, doc) {
  // Gemini response -> our object
  let txt = "";
  try { txt = json.candidates[0].content.parts.map((p) => p.text || "").join(""); } catch (e) { throw new Error("No reply from AI"); }
  let out;
  try { out = JSON.parse(txt); } catch (e) { throw new Error("Could not read the AI reply"); }
  out.actions = (out.actions || []).filter((a) => a && a.op);
  const back = (doc && doc._ai && doc._ai.back) || {};
  for (const a of out.actions) {
    if (typeof a.target === "string") a.target = a.target.replace(/^(emp|person):([EP]\d+)/, (m, k, id) => (back[id] ? `${k}:${back[id]}` : m));
  }
  out.question = (out.question || "").trim();
  // the AI only knows codes (E3, P1): show real names to him (this runs on the phone / in his own Apps Script)
  if (out.question && doc && doc.type === "wage") {
    const names = {};
    for (const p of peopleFor(doc)) names[p.alias] = p.names[0] || p.alias;
    out.question = out.question.replace(/\b([EP]\d{1,3})\b/g, (m, c) => names[c] || m);
  }
  return out;
}

export { inr };
