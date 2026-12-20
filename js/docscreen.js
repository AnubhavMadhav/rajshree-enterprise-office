// The screen for one document: start a new month, speak or tap changes, preview, and save.
import { h, sheet, toast, full, ask, busy, downloadBytes, shareFiles, openBytes } from "./ui.js";
import { TEMPLATES, Doc, openDoc } from "./engine/doc.js";
import { applyActions, parseValue } from "./engine/actions.js";
import { buildRequest, parseResponse, peopleFor } from "./ai.js";
import { speak, stopSpeaking, onDeviceState, installOnDevice, listenOnDevice, listenYesNo, canRecord, recordVoice } from "./voice.js";
import { pauseWake, resumeWake, isWakeOn } from "./wake.js";
import { maskNames, leaks } from "./privacy.js";
import { call, hasBackend, getFileBytes, putLocalFile, b64FromBytes, loadData, saveData, queue, getCfg } from "./api.js";
import { store } from "./store.js";
import { slipData, makeSlipsPdf, makeSlipPdfs } from "./engine/slips.js";
import { lastInvoiceNoFrom } from "./engine/templates/invoice.js";
import * as wageT from "./engine/templates/wage.js";
import * as matT from "./engine/templates/material.js";
import { fmtDMY, inr, plainNum, MONTHS, todayYmd, norm, safeFileName, amountInWords } from "./engine/util.js";

export const ICONS = { wage: "👷", invoice: "🧾", material: "🎨", measurement: "📐" };
export const NAMES = { wage: "Wage Register + Wage Slips", invoice: "Tax Invoice", material: "Material Received & Consumption", measurement: "Measurement Sheet" };
const SHORT = { wage: "Wage Register", invoice: "Tax Invoice", material: "Material", measurement: "Measurement" };
const EXAMPLES = {
  wage: ["\"Sabke 22 din, Ramesh ke 25 din\"", "\"Sabki payment 7 tarikh ko hui\"", "\"Suresh ka advance 2000\"", "\"Mahesh Singh is mahine nahi hai\""],
  invoice: ["\"Amount 9 lakh 60 hazaar 500\"", "\"Date 5 January\"", "\"Bill number 5th RA Bill\""],
  material: ["\"5 tarikh ko Rust-O-Cap Light Grey 200 litre aaya\"", "\"Ammonia plant mein Sea Green 10 litre aur laga\"", "\"Upto date 5 January\""],
  measurement: ["\"Item 3 ka rate 290 karo\"", "\"Line 14 ki height 6 karo\"", "\"Upar 2nd RA Bill likho\""],
};

let S = null; // shared app state from main.js
export function bindState(s) { S = s; }

// ------------------------------------------------------------------ drafts on the phone
async function saveDraft() {
  const d = S.doc;
  if (!d) return;
  await store.set("draft:" + d.type, { type: d.type, model: d.model, changes: d.changes, meta: S.meta, notes: S.notes || [], savedAt: Date.now() });
}
export async function getDraft(type) { return store.get("draft:" + type); }
async function dropDraft(type) { await store.del("draft:" + type); }

// ------------------------------------------------------------------ entry
export async function renderDoc(type, mount) {
  S.doc = null; S.meta = null; S.notes = [];
  const draft = await getDraft(type);
  if (draft) {
    try {
      const bytes = await baseBytes(draft.meta);
      const d = new Doc(type, bytes, draft.model, { master: S.data.master || {} });
      d.changes = draft.changes || [];
      await d.refresh();
      S.doc = d; S.meta = draft.meta; S.notes = draft.notes || [];
      return drawDraft(mount);
    } catch (e) {
      console.error(e);
      toast("Could not open unfinished work: " + e.message, 5000);
    }
  }
  drawStart(type, mount);
}

async function baseBytes(meta) {
  if (meta.baseId) return getFileBytes(meta.baseId);
  throw new Error("Base file not found");
}

function basesFor(type) {
  return Object.entries(S.data.docs || {}).filter(([, v]) => v.type === type && v.latest).map(([k, v]) => ({ docKey: k, ...v }))
    .sort((a, b) => String(b.latest.at).localeCompare(String(a.latest.at)));
}

function monthLabel(m) { return `${MONTHS[m.m - 1]} ${m.y}`; }

// ------------------------------------------------------------------ start screen
function drawStart(type, mount) {
  const bases = basesFor(type);
  const T = TEMPLATES[type];
  const m = S.month;
  mount.replaceChildren(
    topbar(SHORT[type], monthLabel(m)),
    h("main", {},
      type === "measurement"
        ? h("div", { class: "card" },
          h("p", {}, "Open the Excel file sent by the typist here. Or in WhatsApp, long-press the file → Share → ", h("b", {}, "Office"), "."),
          fileButton("📂 Open typist's file", (f) => startFromFile(type, f, mount), "btn primary big"))
        : null,
      bases.length ? h("h2", {}, type === "measurement" ? "Or edit a previous file" : "Make new from last file") : null,
      bases.map((b) => h("div", { class: "card" },
        h("div", {}, h("b", {}, b.label || T.title)),
        h("div", { class: "muted small" }, `${b.latest.period || ""} · saved ${new Date(b.latest.at).toLocaleDateString("en-IN")}`),
        type === "wage" && b.latest.period === monthLabel(m)
          ? h("div", { class: "msg ok" }, `${monthLabel(m)} register is already saved. For next month, change the month ▶ on Home.`)
          : type !== "measurement"
            ? h("button", { class: "btn primary big", onclick: () => startFromBase(type, b, true, mount) }, type === "wage" ? `➕ Make ${monthLabel(m)} register` : type === "invoice" ? "➕ Make next invoice" : "➕ Make new update")
            : null,
        h("button", { class: "btn ghost", onclick: () => startFromBase(type, b, false, mount) }, "✏️ Edit this file"),
      )),
      !bases.length && type !== "measurement" ? h("div", { class: "card" },
        h("p", {}, "First time: choose last month's Excel file. After that, every month starts from here."),
        fileButton("📂 Choose Excel file", (f) => startFromFile(type, f, mount), "btn primary big")) : null,
      bases.length && type !== "measurement" ? fileButton("📂 Open another Excel file", (f) => startFromFile(type, f, mount), "btn ghost") : null,
      inboxBox(type, mount),
    ));
}

// Excel files in Google Drive "Rajshree Office/Inbox" (starting files, typist's files saved from email)
function inboxBox(type, mount) {
  const box = h("div", {});
  (async () => {
    if (!(await hasBackend())) return;
    try {
      const j = await call("listInbox", {}, { timeout: 25000 });
      if (!j.files.length) return;
      box.replaceChildren(h("h2", {}, "📥 Files in Drive Inbox"), h("div", { class: "group" }, j.files.slice(0, 12).map((f) =>
        h("button", { class: "f", onclick: async () => {
          const bz = busy("Getting file from Drive…");
          try { const bytes = await getFileBytes(f.id); bz.close(); await startFromFile(type, new File([bytes], f.name), mount); }
          catch (e) { bz.close(); toast("Could not get file: " + e.message, 5000); }
        } }, h("span", { class: "l" }, f.name), h("span", { class: "v" }, "↗")))));
    } catch (e) { /* offline: nothing to show */ }
  })();
  return box;
}

export function fileButton(label, onFile, cls = "btn ghost", accept = ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") {
  const inp = h("input", { type: "file", accept, class: "hidden", onchange: () => { if (inp.files[0]) onFile(inp.files[0]); inp.value = ""; } });
  return h("div", {}, inp, h("button", { class: cls, onclick: () => inp.click() }, label));
}

async function startFromBase(type, b, newMonth, mount) {
  const bz = busy("Opening file…");
  try {
    const bytes = await getFileBytes(b.latest.fileId);
    const d = await openDoc(type, bytes, { master: S.data.master || {}, fileName: b.latest.name });
    S.meta = { baseId: b.latest.fileId, baseName: b.latest.name, docKey: b.docKey, label: b.label, newMonth };
    S.notes = [];
    if (newMonth) {
      d.snapshot();
      const t = todayYmd();
      S.notes = d.T.startMonth(d.model, S.month.y, S.month.m, t, { lastInvoiceNo: lastInvoiceNoFrom(S.data.docs) }) || [];
      d.history = [];
      await d.refresh();
    }
    if (type === "invoice") {
      const pend = await store.get("pendingInvoiceAmount");
      if (pend && pend.total) {
        await applyActions(d, [{ op: "set", target: "amount", value: String(pend.total) }]);
        S.notes.push(`Amount taken from Measurement: ₹${inr(pend.total, 2)}`);
        await store.del("pendingInvoiceAmount");
      }
    }
    S.doc = d;
    await saveDraft();
    bz.close();
    drawDraft(mount);
  } catch (e) { bz.close(); console.error(e); toast("Could not open file: " + e.message, 5000); }
}

export async function startFromFile(type, file, mount) {
  const bz = busy("Opening file…");
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const T = TEMPLATES[type];
    const model = await T.parse(bytes, { fileName: file.name });
    const d = new Doc(type, bytes, model, { master: S.data.master || {} });
    await d.refresh();
    const id = "local:" + Date.now().toString(36);
    await putLocalFile(id, file.name, bytes);
    if (type === "wage") { wageT.rememberEmployees(model, S.data.master); await saveData({ master: S.data.master }); }
    S.meta = { baseId: id, baseName: file.name, docKey: T.docKey(model), label: labelFor(type, model), newMonth: false, imported: true };
    S.notes = [type === "measurement" ? "Typist's file is open. Tell what to change." : `File opened: ${file.name}`];
    S.doc = d;
    bz.close();
    // an older file: offer to make the next one from it straight away
    let q = null;
    if (type === "wage" && model.period && (model.period.y * 12 + model.period.m) < (S.month.y * 12 + S.month.m)) q = `This is the ${T.periodLabel(model)} register. Make the ${monthLabel(S.month)} register from it?`;
    if (type === "invoice") q = `This is invoice ${model.invoiceNo} (${model.serial}). Make the next invoice from it?`;
    if (type === "material") q = `This ledger is ${T.periodLabel(model)}. Make a new update (upto date = today)?`;
    if (q && (await ask("Make new?", q, "Yes, make new", "No, edit this one"))) {
      d.snapshot();
      S.notes = d.T.startMonth(d.model, S.month.y, S.month.m, todayYmd(), { lastInvoiceNo: lastInvoiceNoFrom(S.data.docs) }) || [];
      d.history = [];
      S.meta.newMonth = true;
      await d.refresh();
    }
    await saveDraft();
    drawDraft(mount);
  } catch (e) { bz.close(); console.error(e); toast("This file does not look right for this: " + e.message, 6000); }
}

function labelFor(type, model) {
  if (type === "invoice") return `Tax Invoice — ${(model.work || "").slice(0, 60)}`;
  if (type === "measurement") return `${model.bill || "Measurement"} — ${(model.work || "").slice(0, 50)}`;
  if (type === "material" && model.plant) return `Material — ${model.plant}`;
  return NAMES[type];
}

// ------------------------------------------------------------------ draft screen
let tab = "edit";
let lastMount = null;
// a command heard through "Hey Munshi" while this screen is open
export async function voiceCommand(text) {
  if (!S.doc || !lastMount) return false;
  await voiceFlow(lastMount, text);
  return true;
}
export function hasOpenDoc() { return !!(S.doc && lastMount && /^#\/doc\//.test(location.hash)); }

// read-back helper: Hindi (default) or simple English
async function say(hi, en) {
  const cfg = await getCfg();
  if (cfg.tts === false) return;
  return cfg.readLang === "en" ? speak(en, { lang: "en" }) : speak(hi, { lang: "hi" });
}

function drawDraft(mount) {
  lastMount = mount;
  const d = S.doc;
  const T = d.T;
  const errs = d.validate();
  const nErr = errs.filter((x) => x.level === "error").length;
  const sub = (T.periodLabel && T.periodLabel(d.model)) || "";
  mount.replaceChildren(
    topbar(SHORT[d.type], sub, [h("button", { class: "iconbtn", title: "Discard", "aria-label": "Discard draft", onclick: () => discard(mount) }, "🗑")]),
    h("main", {},
      S.notes && S.notes.length ? h("div", { class: "msg info" }, S.notes.map((n) => h("div", {}, "• " + n))) : null,
      nErr ? h("button", { class: "msg error", onclick: () => showProblems(mount) }, `⚠ ${nErr} thing${nErr > 1 ? "s" : ""} pending — tap to see`) : h("div", { class: "msg ok" }, "✅ Everything is filled. Check and tap ", h("b", {}, "Save"), "."),
      h("div", { class: "tabs" },
        h("button", { class: tab === "edit" ? "on" : "", onclick: () => { tab = "edit"; drawDraft(mount); } }, "✏️ Edit"),
        h("button", { class: tab === "view" ? "on" : "", onclick: () => { tab = "view"; drawDraft(mount); } }, "👁 Preview"),
        h("button", { class: tab === "chg" ? "on" : "", onclick: () => { tab = "chg"; drawDraft(mount); } }, `🟨 Changes (${d.changes.length})`)),
      tab === "edit" ? editView(mount) : tab === "view" ? previewView(mount) : changesView(mount),
    ),
    dock(mount),
  );
}

function topbar(title, sub, right = []) {
  return h("header", { class: "top" },
    h("button", { class: "iconbtn", "aria-label": "Back", onclick: () => { location.hash = "#/"; } }, "←"),
    h("h1", {}, title, sub ? h("small", {}, sub) : null), ...right);
}

function dock(mount) {
  return h("div", { class: "dock" }, h("div", { class: "dock-in" },
    h("button", { class: "side", onclick: () => undo(mount), disabled: !S.doc.history.length }, "↶ Undo"),
    h("button", { class: "mic", "aria-label": "Speak to change", onclick: () => voiceFlow(mount) }, h("div", {}, "🎤", h("span", {}, "SPEAK"))),
    h("button", { class: "side go", onclick: () => finalize(mount) }, "✅ Save")));
}

async function undo(mount) {
  if (S.doc.undo()) { await S.doc.refresh(); await saveDraft(); toast("Last change undone"); drawDraft(mount); }
}

async function discard(mount) {
  if (await ask("Discard this work?", "All changes so far will be lost. The file will not be saved.", "Yes, discard", "No")) {
    await dropDraft(S.doc.type); S.doc = null; location.hash = "#/";
  }
}

// ------------------------------------------------------------------ edit view (tap to change)
function editView(mount) {
  const d = S.doc;
  const fields = d.fields();
  const changed = d.changedIds();
  const groups = [];
  for (const f of fields) {
    if (f.hideZero && !f.value && !changed.has(f.id)) continue;
    let g = groups.find((x) => x.name === f.group);
    if (!g) groups.push(g = { name: f.group, items: [] });
    g.items.push(f);
  }
  const extras = [];
  if (d.type === "wage") {
    extras.push(h("button", { class: "btn primary", onclick: () => guided(mount) }, "🔢 Fill days one by one"));
    extras.push(h("div", { class: "row" },
      h("button", { class: "btn ghost", onclick: () => addPerson(mount) }, "➕ Add employee"),
      h("button", { class: "btn ghost", onclick: () => allPaid(mount) }, "📅 Payment date for all")));
  }
  if (d.type === "material") {
    extras.push(h("div", { class: "row" },
      h("button", { class: "btn primary", onclick: () => receiptForm(mount) }, "➕ Material received"),
      h("button", { class: "btn ghost", onclick: () => plantForm(mount) }, "🏭 Add plant")));
  }
  if (d.type === "measurement" && d.comp) {
    extras.push(h("button", { class: "btn primary", onclick: () => invoiceFromMeasurement() }, `🧾 Make Tax Invoice from this total (₹${inr(d.comp.total, 2)})`));
  }
  if (d.type === "invoice") {
    extras.push(h("button", { class: "btn ghost", onclick: async () => {
      const desc = await fieldEditor({ id: "x", label: "New item description (work)", type: "text", value: "" });
      if (desc === undefined) return;
      const amt = await fieldEditor({ id: "y", label: "Amount for this item (before GST)", type: "money", value: null });
      if (amt === undefined) return;
      await applyAndConfirm(mount, [{ op: "add_item", value: desc, amount: amt }], "", { quiet: true });
    } }, "➕ Add item"));
    const m = latestMeasurementTotal();
    if (m) extras.push(h("button", { class: "btn ghost", onclick: () => applyAndConfirm(mount, [{ op: "set", target: "amount", value: String(m.total) }], "") }, `📐 Take amount from Measurement (₹${inr(m.total, 2)})`));
  }
  return h("div", {},
    h("div", { class: "card" }, h("b", {}, "🎤 Tap SPEAK below and say, for example:"), EXAMPLES[d.type].map((x) => h("div", { class: "example" }, x))),
    extras,
    groups.map((g) => {
      const emp = g.items[0].emp;
      const net = g.items.find((x) => x.id.endsWith(".net"));
      const visible = g.items.filter((f) => !f.rare || changed.has(f.id));
      const rare = g.items.filter((f) => f.rare && !changed.has(f.id));
      return h("section", { class: "group" },
        h("h3", {}, h("span", {}, g.name), net ? h("span", { class: "net" }, net.display) : null),
        visible.filter((f) => f !== net).map((f) => fieldRow(f, changed, mount)),
        rare.length ? h("button", { class: "f", onclick: (e) => { e.currentTarget.replaceWith(...rare.map((f) => fieldRow(f, changed, mount))); } }, h("span", { class: "l" }, "Show more…"), h("span", { class: "v" }, "▾")) : null,
        emp ? h("button", { class: "f", onclick: () => removePerson(emp, mount) }, h("span", { class: "l", style: { color: "var(--bad)" } }, "Remove from this month's register"), h("span", { class: "v" }, "✕")) : null,
      );
    }),
  );
}

function fieldRow(f, changed, mount) {
  const ch = S.doc.changes.find((c) => c.id === f.id);
  const missing = f.required && (f.value === null || f.value === undefined || f.value === "");
  return h("button", { class: `f ${changed.has(f.id) ? "chg" : ""} ${missing ? "missing" : ""} ${f.readOnly ? "ro" : ""}`, onclick: f.readOnly ? null : () => editField(f, mount) },
    h("span", { class: "l" }, f.short || f.label),
    h("span", { class: "v" }, missing ? "Fill this" : f.display, ch && ch.from !== "—" ? h("span", { class: "was" }, ch.from) : null));
}

async function editField(f, mount) {
  const val = await fieldEditor(f);
  if (val === undefined) return;
  await applyAndConfirm(mount, [{ op: "set", target: f.id, value: val }], "", { quiet: true });
}

function toInputDate(v) { return v && v.y ? `${v.y}-${String(v.m).padStart(2, "0")}-${String(v.d).padStart(2, "0")}` : ""; }

function fieldEditor(f) {
  return sheet((close) => {
    let input;
    if (f.type === "date") input = h("input", { type: "date", value: toInputDate(f.value) });
    else if (f.type === "month") input = h("input", { type: "month", value: f.value ? `${f.value.y}-${String(f.value.m).padStart(2, "0")}` : "" });
    else if (["int", "num", "money"].includes(f.type)) input = h("input", { type: "text", inputmode: "decimal", value: f.value === null || f.value === undefined ? "" : String(f.value) });
    else input = h("textarea", { rows: 3 }, f.value || "");
    const ok = () => {
      let v = input.value.trim();
      if (f.type === "date" && v) { const [y, m, dd] = v.split("-").map(Number); v = `${dd}/${m}/${y}`; }
      if (f.type === "month" && v) { const [y, m] = v.split("-").map(Number); v = `${m}/${y}`; }
      if (v === "" && f.type !== "text") return toast("Please fill something");
      close(v);
    };
    input.addEventListener("keydown", (e) => { if (e.key === "Enter" && f.type !== "text") ok(); });
    return h("div", {},
      h("h2", {}, f.label),
      h("label", { class: "inp" }, h("span", {}, "New value"), input),
      h("div", { class: "row" }, h("button", { class: "btn ghost", onclick: () => close(undefined) }, "Cancel"), h("button", { class: "btn ok", onclick: ok }, "✅ OK")));
  });
}

// ------------------------------------------------------------------ wage helpers
async function guided(mount) {
  const d = S.doc;
  let i = Math.max(0, d.model.employees.findIndex((e) => e.days === null));
  const tts = (await getCfg()).tts !== false;
  while (i >= 0 && i < d.model.employees.length) {
    const e = d.model.employees[i];
    const nm = (S.data.master[e.uan] || {}).slipName || e.name;
    if (tts) say(`${nm} के कितने दिन?`, `${nm}, how many days?`);
    const res = await sheet((close) => {
      let val = e.days === null ? "" : String(e.days);
      const show = h("div", { class: "bigval" }, val || " ");
      const press = (k) => { if (k === "⌫") val = val.slice(0, -1); else if (val.length < 2) val += k; show.textContent = val || " "; };
      return h("div", {},
        h("div", { class: "muted" }, `${i + 1} / ${d.model.employees.length}`),
        h("h2", {}, nm),
        h("div", { class: "muted small" }, e.days === null ? "Not filled yet" : `Now: ${plainNum(e.days)} days`),
        show,
        h("div", { class: "keypad" }, ["1", "2", "3", "4", "5", "6", "7", "8", "9", "⌫", "0", "✓"].map((k) =>
          h("button", { onclick: () => (k === "✓" ? (val === "" ? toast("Enter days") : close({ v: val })) : press(k)) }, k))),
        h("div", { class: "row" },
          h("button", { class: "btn ghost", onclick: () => close({ back: true }) }, "◀ Back"),
          h("button", { class: "btn ghost", onclick: () => close({ skip: true }) }, "Skip ▶")),
        h("button", { class: "btn bad", onclick: () => close(undefined) }, "Close"));
    });
    if (!res) break;
    if (res.back) { i = Math.max(0, i - 1); continue; }
    if (res.v !== undefined) {
      const r = await applyActions(d, [{ op: "set", target: `emp:${e.key}.days`, value: res.v }]);
      if (r.errors.length) { toast(r.errors[0]); continue; }
    }
    i++;
  }
  stopSpeaking();
  await saveDraft();
  drawDraft(mount);
}

async function allPaid(mount) {
  const f = { id: "emp:*.paidOn", label: "Payment date (same for everyone)", type: "date", value: todayYmd() };
  const v = await fieldEditor(f);
  if (v === undefined) return;
  await applyAndConfirm(mount, [{ op: "set", target: "emp:*.paidOn", value: v }], "", { quiet: true });
}

async function removePerson(key, mount) {
  const e = S.doc.model.employees.find((x) => x.key === key);
  const nm = (S.data.master[e.uan] || {}).slipName || e.name;
  if (!(await ask(`Remove ${nm} from this month's register?`, "The name stays in the employee list; you can add them back next month.", "Yes, remove", "No"))) return;
  await applyAndConfirm(mount, [{ op: "remove", target: `emp:${key}` }], "", { quiet: true });
}

async function addPerson(mount) {
  const inReg = new Set(S.doc.model.employees.map((e) => e.uan));
  const past = Object.values(S.data.master || {}).filter((m) => m.uan && !inReg.has(m.uan));
  const choice = await sheet((close) => h("div", {},
    h("h2", {}, "Who to add?"),
    past.length ? past.map((m) => h("button", { class: "btn ghost", onclick: () => close({ uan: m.uan }) }, `${m.slipName || m.name} (${m.desig || ""})`)) : h("p", { class: "muted" }, "All previous employees are already in the register."),
    h("button", { class: "btn primary", onclick: () => close({ fresh: true }) }, "➕ A new person"),
    h("button", { class: "btn ghost", onclick: () => close(undefined) }, "Cancel")));
  if (!choice) return;
  if (choice.uan) return applyAndConfirm(mount, [{ op: "add_employee", target: "person:" + choice.uan }], "", { quiet: true });
  const p = await employeeForm({});
  if (!p) return;
  S.data.master[p.uan] = p;
  await saveData({ master: S.data.master });
  await applyAndConfirm(mount, [{ op: "add_employee", target: "person:" + p.uan }], "", { quiet: true });
}

export function employeeForm(p) {
  const tmpl = (S.doc && S.doc.model.employees[0]) || {};
  return sheet((close) => {
    const fields = [
      ["name", "Full name (as in register, e.g. 'Ramesh Mohan Lal')", p.name || ""],
      ["slipName", "Name on wage slip", p.slipName || ""],
      ["father", "Father / spouse name", p.father || ""],
      ["uan", "UAN (12 digits)", p.uan || "", "numeric"],
      ["esi", "ESI number", p.esi || "", "numeric"],
      ["bank", "Bank account number", p.bank || "", "numeric"],
      ["desig", "Designation (HELPER / PAINTER / SUPERVISOR)", p.desig || "HELPER"],
      ["basicRate", "Basic rate (per day)", p.basicRate ?? tmpl.basicRate ?? "", "decimal"],
      ["daRate", "DA rate (per day)", p.daRate ?? tmpl.daRate ?? "", "decimal"],
    ];
    const inputs = {};
    const ok = () => {
      const v = Object.fromEntries(Object.entries(inputs).map(([k, el]) => [k, el.value.trim()]));
      if (!v.name) return toast("Enter the name");
      if (!/^\d{12}$/.test(v.uan)) return toast("UAN must be 12 digits");
      if (!v.slipName) v.slipName = wageT.guessSplit(v.name)[0];
      close({ ...p, ...v, uan: v.uan, desig: v.desig.toUpperCase(), basicRate: parseFloat(v.basicRate) || 0, daRate: parseFloat(v.daRate) || 0, verified: true, dept: p.dept || tmpl.dept || "CIVIL", duration: p.duration || "Monthly" });
    };
    return h("div", {}, h("h2", {}, p.uan ? "Edit employee" : "New employee"),
      fields.map(([k, l, v, mode]) => h("label", { class: "inp" }, h("span", {}, l), inputs[k] = h("input", { value: v, inputmode: mode || "text", autocomplete: "off" }))),
      h("div", { class: "row" }, h("button", { class: "btn ghost", onclick: () => close(undefined) }, "Cancel"), h("button", { class: "btn ok", onclick: ok }, "✅ Save")));
  });
}

// ------------------------------------------------------------------ material helpers
async function receiptForm(mount) {
  const m = S.doc.model;
  const res = await sheet((close) => {
    const date = h("input", { type: "date", value: toInputDate(todayYmd()) });
    const paint = h("select", {}, m.paints.map((p) => h("option", { value: p.col }, p.name)));
    const qty = h("input", { inputmode: "decimal", placeholder: "Litres" });
    return h("div", {}, h("h2", {}, "Material received"),
      h("label", { class: "inp" }, h("span", {}, "Date"), date),
      h("label", { class: "inp" }, h("span", {}, "Paint"), paint),
      h("label", { class: "inp" }, h("span", {}, "How many litres"), qty),
      h("div", { class: "row" }, h("button", { class: "btn ghost", onclick: () => close(undefined) }, "Cancel"),
        h("button", { class: "btn ok", onclick: () => { if (!qty.value || !date.value) return toast("Enter date and litres"); const [y, mm, dd] = date.value.split("-").map(Number); close({ date: `${dd}/${mm}/${y}`, paint: paint.value, value: qty.value }); } }, "✅ Add")));
  });
  if (res) await applyAndConfirm(mount, [{ op: "add_receipt", ...res }], "", { quiet: true });
}
async function plantForm(mount) {
  const v = await fieldEditor({ id: "x", label: "New plant name (e.g. 'Nylon 6 Pipe Rack')", type: "text", value: "" });
  if (v) await applyAndConfirm(mount, [{ op: "add_plant", value: v }], "", { quiet: true });
}

// ------------------------------------------------------------------ measurement -> invoice
function latestMeasurementTotal() {
  const docs = Object.values(S.data.docs || {}).filter((x) => x.type === "measurement" && x.latest && x.latest.total);
  if (!docs.length) return null;
  docs.sort((a, b) => String(b.latest.at).localeCompare(String(a.latest.at)));
  return { total: docs[0].latest.total, label: docs[0].label };
}
async function invoiceFromMeasurement() {
  const total = S.doc.comp.total;
  await store.set("pendingInvoiceAmount", { total: Math.round(total * 100) / 100, woNo: S.doc.model.woNo || "" });
  toast("Save this Measurement, then open Tax Invoice — the amount will be filled automatically", 5000);
}

// ------------------------------------------------------------------ problems before saving
async function showProblems(mount) {
  const list = S.doc.validate();
  const pick = await sheet((close) => h("div", {}, h("h2", {}, "Please check these"),
    list.map((x) => h("button", { class: `msg ${x.level}`, onclick: () => close(x) }, (x.level === "error" ? "⚠ " : "• ") + x.msg)),
    h("button", { class: "btn ghost", onclick: () => close(undefined) }, "OK")));
  if (pick && pick.field) {
    const f = S.doc.fields().find((x) => x.id === pick.field);
    if (f) editField(f, mount);
  }
}

// ------------------------------------------------------------------ voice
// 1) speech -> text ON THE PHONE (or the keyboard mic in a text box)  2) names -> codes on the phone
// 3) only the masked text goes to the AI  4) codes -> people again here, every change checked.
async function getSpokenText() {
  pauseWake();
  try { return await getSpokenTextInner(); } finally { resumeWake(); }
}
async function getSpokenTextInner() {
  const cfg = await getCfg();
  let state = cfg.typeOnly ? "unsupported" : await onDeviceState("hi-IN");
  if (state === "downloadable" || state === "downloading") {
    const ok = state === "downloading" || await ask("Hindi voice pack", "To understand your voice on the phone itself, download the Hindi pack once (about 60 MB, use Wi-Fi). After that your voice never leaves the phone.", "Download", "Not now");
    if (ok) {
      const bz = busy("Downloading Hindi pack…");
      const done = await installOnDevice("hi-IN");
      bz.close();
      state = done ? "available" : "unsupported";
      if (!done) toast("Pack did not download — for now, type or use the keyboard mic", 5000);
    } else state = "unsupported";
  }
  if (state === "available") {
    const handle = {};
    const liveEl = h("div", { class: "said", style: { color: "var(--ink)", minHeight: "60px", maxWidth: "460px", margin: "0 auto" } }, "…");
    const bars = Array.from({ length: 9 }, () => h("i"));
    const tick = setInterval(() => bars.forEach((b, i) => { b.style.height = `${14 + 50 * Math.abs(Math.sin(i + Date.now() / 180))}px`; }), 90);
    const ov = full(() => h("div", {},
      h("div", { class: "pulse", style: { margin: "0 auto" } }, "🎤"),
      h("div", { class: "big", style: { marginTop: "18px" } }, "Speak now…"),
      h("div", { class: "bars", style: { justifyContent: "center" } }, bars),
      liveEl,
      h("div", { class: "hint", style: { margin: "10px auto" } }, "🔒 Your voice is understood on this phone only. Pause when you finish."),
      h("button", { class: "btn ok big", style: { maxWidth: "320px", margin: "8px auto 0" }, onclick: () => handle.stop && handle.stop() }, "✅ Done"),
      h("button", { class: "btn ghost", style: { maxWidth: "320px", margin: "8px auto 0", background: "transparent", color: "#fff", border: "1px solid rgba(255,255,255,.5)" }, onclick: () => handle.cancel && handle.cancel() }, "Cancel")));
    try {
      const text = await listenOnDevice({ lang: "hi-IN", handle, onText: (t) => { liveEl.textContent = t; } });
      clearInterval(tick); ov.close();
      if (text === "") { toast("Did not hear anything — tap SPEAK again"); return null; }
      return text;
    } catch (e) {
      clearInterval(tick); ov.close();
      toast(e.message + " — please type instead", 5000);
      return typedText();
    }
  }
  // this phone can't listen by itself (iPhone, some browsers): record here, Google AI writes it down
  if (!cfg.typeOnly && cfg.cloudListen !== false && canRecord()) {
    if (!(await hasBackend())) { toast("Connect this phone first (setup link from email) — then SPEAK works. For now, type.", 6000); return typedText(); }
    return recordAndTranscribe();
  }
  return typedText();
}

async function recordAndTranscribe() {
  const handle = {};
  const bars = Array.from({ length: 9 }, () => h("i"));
  let level = 0;
  const tick = setInterval(() => bars.forEach((b, i) => { b.style.height = `${10 + 60 * level * (0.6 + 0.4 * Math.abs(Math.sin(i + Date.now() / 150)))}px`; }), 80);
  const ov = full(() => h("div", {},
    h("div", { class: "pulse", style: { margin: "0 auto" } }, "🎤"),
    h("div", { class: "big", style: { marginTop: "18px" } }, "Speak now…"),
    h("div", { class: "bars", style: { justifyContent: "center" } }, bars),
    h("div", { class: "hint", style: { margin: "10px auto" } }, "Pause when you finish. (This phone sends the voice to Google AI to write it down.)"),
    h("button", { class: "btn ok big", style: { maxWidth: "320px", margin: "8px auto 0" }, onclick: () => handle.stop && handle.stop() }, "✅ Done"),
    h("button", { class: "btn ghost", style: { maxWidth: "320px", margin: "8px auto 0", background: "transparent", color: "#fff", border: "1px solid rgba(255,255,255,.5)" }, onclick: () => handle.cancel && handle.cancel() }, "Cancel")));
  let wav = null;
  try {
    wav = await recordVoice({ handle, onLevel: (x) => { level = level * 0.6 + x * 0.4; } });
  } catch (e) {
    clearInterval(tick); ov.close();
    toast(/Permission|NotAllowed/i.test(String(e && (e.name || e.message))) ? "Microphone is blocked — allow it in the browser settings, or type" : "Microphone not working — please type", 6000);
    return typedText();
  }
  clearInterval(tick); ov.close();
  if (!wav) { toast("Did not hear anything — tap SPEAK again"); return null; }
  const bz = busy("Writing down what you said…");
  try {
    const j = await call("transcribe", { b64: b64FromBytes(wav), mime: "audio/wav" }, { timeout: 60000 });
    const text = String(j.text || "").trim();
    if (!text) { toast("Could not hear clearly — please speak again"); return null; }
    return text;
  } catch (e) {
    toast((e.message || "No reply") + " — please type", 5000);
    return typedText();
  } finally { bz.close(); }
}

// Text box. On Pixel, the keyboard's 🎤 (Gboard voice typing) can be used here.
function typedText() {
  return sheet((close) => {
    const ta = h("textarea", { rows: 3, placeholder: "Example: Sabke 22 din, Ramesh ke 25 din", "aria-label": "What to change" });
    return h("div", {}, h("h2", {}, "What to change?"),
      h("p", { class: "muted small" }, "Tap 🎤 on the keyboard to speak, or type."),
      h("label", { class: "inp" }, ta),
      h("div", { class: "row" }, h("button", { class: "btn ghost", onclick: () => close(null) }, "Cancel"),
        h("button", { class: "btn ok", onclick: () => close(ta.value.trim() || null) }, "✅ Send")));
  });
}

async function voiceFlow(mount, presetText) {
  const tts = (await getCfg()).tts !== false;
  stopSpeaking();
  const text = presetText || await getSpokenText();
  if (!text) return;
  await understand(mount, text, tts);
}

async function understand(mount, text, tts, picked = {}) {
  const people = peopleFor(S.doc);
  const m = maskNames(text, people);
  let masked = m.text;
  for (const [code, alias] of Object.entries(picked)) masked = masked.split(code).join(alias);
  const unresolved = m.ambiguous.filter((a) => !picked[a.code]);
  if (unresolved.length) {
    // ask here, with real names (they never leave the phone)
    const a = unresolved[0];
    const names = a.aliases.map((al) => ({ al, name: aliasName(al) }));
    const pick = await sheet((close) => h("div", {}, h("h2", {}, `"${a.heard}" — which one?`),
      h("div", { class: "said" }, "You said: ", text),
      names.map((n) => h("button", { class: "btn ghost", onclick: () => close(n.al) }, n.name)),
      h("button", { class: "btn bad", onclick: () => close(null) }, "Cancel")));
    if (!pick) return;
    return understand(mount, text, tts, { ...picked, [a.code]: pick });
  }
  const backend = await hasBackend();
  let resp = null;
  if (backend && navigator.onLine) {
    const leak = leaks(masked, people);
    if (leak) return toast("Safety: a name/number could not be hidden — not sent. Tap the boxes to change instead.", 6000);
    const bz = busy("Understanding…");
    try {
      const request = buildRequest(S.doc, { text: masked });
      const j = await call("gemini", { request }, { timeout: 60000 });
      resp = parseResponse(j.result, S.doc);
    } catch (e) {
      console.warn(e);
      toast("No reply from AI — the phone will try by itself", 4500);
    } finally { bz.close(); }
  }
  if (!resp) {
    const actions = localParse(S.doc, m.roman || text);
    if (!actions.length) return sheet((close) => h("div", {}, h("div", { class: "said" }, "You said: ", text), h("div", { class: "ask" }, "Could not understand this without AI. Tap a box to change."), h("button", { class: "btn ghost", onclick: () => close() }, "OK")));
    return applyAndConfirm(mount, actions, text);
  }
  resp.transcript = text; // show his own words (kept on the phone)
  resp.actions = resp.actions.filter((x) => !/AMBIG/.test(String(x.target)));
  await handleAi(mount, resp, tts);
}

function aliasName(al) {
  const A = S.doc._ai || {};
  const key = (A.back || {})[al];
  if (!key) return al;
  if (al.startsWith("E")) { const e = S.doc.model.employees.find((x) => x.key === key); return ((S.data.master || {})[e && e.uan] || {}).slipName || (e && e.name) || al; }
  const m = (S.data.master || {})[key] || {};
  return m.slipName || m.name || al;
}

async function handleAi(mount, resp, tts) {
  if (resp.intent === "undo" && !resp.actions.length) return undo(mount);
  if (resp.intent === "confirm" && !resp.actions.length) return finalize(mount);
  if (resp.intent === "cancel" && !resp.actions.length) { toast("OK, nothing changed"); return; }
  if (!resp.actions.length) {
    const q = resp.question || "Did not understand. Please speak slowly and say names and numbers clearly.";
    if (tts) speak(q, { lang: "hi" });
    return sheet((close) => h("div", {}, h("h2", {}, "🤔"),
      resp.transcript ? h("div", { class: "said" }, "You said: ", resp.transcript) : null,
      h("div", { class: "ask" }, q),
      h("button", { class: "btn primary big", onclick: () => { close(); voiceFlow(mount); } }, "🎤 Speak again"),
      h("button", { class: "btn ghost", onclick: () => close() }, "Cancel")));
  }
  await applyAndConfirm(mount, resp.actions, resp.transcript, { question: resp.question, tts });
}

// Many people getting the same value ("sabke 22 din") -> one line.
export function groupChanges(list) {
  const out = [], groups = new Map();
  for (const c of list) {
    const [who, prop] = String(c.label).split(" — ");
    const k = prop ? `${prop}|${c.to}` : null;
    if (k) { if (!groups.has(k)) groups.set(k, []); groups.get(k).push({ ...c, who, prop }); } else out.push(c);
  }
  for (const [, g] of groups) {
    if (g.length >= 3) out.push({ label: `${g.length} people — ${g[0].prop}`, from: "", to: g[0].to, names: g.map((x) => x.who).join(", "), say: `${g.length} लोगों का ${g[0].prop} ${g[0].to}` });
    else out.push(...g);
  }
  return out;
}
function chgItem(c) {
  const from = c.from && c.from !== "—" ? h("span", { class: "was" }, c.from) : null;
  return h("li", {}, h("div", { class: "t" }, h("b", {}, c.label), c.names ? h("div", { class: "small muted" }, c.names) : null,
    h("span", {}, from, from ? " → " : "", h("b", {}, c.to))));
}

// Apply actions now (so the screen updates), then ask "sahi hai?". "Nahi" undoes this batch.
async function applyAndConfirm(mount, actions, transcript, opts = {}) {
  const d = S.doc;
  const before = d.history.length;
  const r = await applyActions(d, actions);
  await saveDraft();
  drawDraft(mount);
  if (opts.quiet && !r.errors.length) {
    const g = groupChanges(r.applied);
    if (g.length) toast("✅ " + (g.length === 1 ? `${g[0].label}: ${g[0].to}` : `${r.applied.length} changes done`));
    return;
  }
  const tts = opts.tts !== undefined ? opts.tts : (await getCfg()).tts !== false;
  if (!r.applied.length) {
    const msg = r.errors[0] || "Nothing changed";
    if (tts && !opts.quiet) speak("Not done. " + msg, { lang: "en" });
    return toast(msg, 6000);
  }
  const grouped = groupChanges(r.applied);
  const sayHi = "ठीक है। " + grouped.slice(0, 6).map((c) => c.say).join("। ") + (grouped.length > 6 ? `। और ${grouped.length - 6} बदलाव` : "") + "। सही है?";
  const sayEn = "OK. " + grouped.slice(0, 6).map((c) => `${c.label}, ${c.to}`).join(". ") + (grouped.length > 6 ? `. And ${grouped.length - 6} more changes` : "") + ". Is this correct?";
  let closeSheet = null;
  const ansP = sheet((close) => { closeSheet = close; return h("div", {},
    h("h2", {}, "Is this correct?"),
    transcript ? h("div", { class: "said" }, "You said: \u201c", transcript, "\u201d") : null,
    h("ul", { class: "chg-list" }, grouped.map(chgItem)),
    r.errors.map((e) => h("div", { class: "msg warn" }, "Not done: " + e)),
    opts.question ? h("div", { class: "ask" }, "❓ ", opts.question) : null,
    isWakeOn() ? h("div", { class: "muted small", style: { textAlign: "center" } }, "🎤 You can also say \"haan\" or \"nahi\"") : null,
    h("button", { class: "btn ok big", onclick: () => close("ok") }, "✅ Yes, correct"),
    h("div", { class: "row" },
      h("button", { class: "btn bad", onclick: () => close("no") }, "✕ No, wrong"),
      h("button", { class: "btn ghost", onclick: () => close("more") }, "🎤 Say more"))); }, { dismiss: false });
  (async () => {
    if (tts) await say(sayHi, sayEn);
    if (!isWakeOn() || !closeSheet) return;
    pauseWake();
    try {
      const yn = await listenYesNo(7000);
      if (yn && closeSheet) closeSheet(yn === "yes" ? "ok" : yn);
    } finally { resumeWake(); }
  })();
  const ans = await ansP;
  closeSheet = null;
  stopSpeaking();
  if (ans === "no") {
    while (d.history.length > before) d.undo();
    await d.refresh(); await saveDraft(); drawDraft(mount);
    toast("Undone. Speak again or tap a box.");
  } else if (ans === "more") voiceFlow(mount);
}

// Simple local understanding (no AI, works offline) for the most common things.
const HN = { ek: 1, do: 2, teen: 3, char: 4, chaar: 4, paanch: 5, panch: 5, chhe: 6, che: 6, saat: 7, aath: 8, nau: 9, das: 10, dus: 10, gyarah: 11, barah: 12, baarah: 12, terah: 13, chaudah: 14, pandrah: 15, solah: 16, satrah: 17, atharah: 18, unnis: 19, bees: 20, ikkis: 21, baais: 22, bais: 22, teis: 23, chaubis: 24, pachchis: 25, pachis: 25, chhabbis: 26, sattais: 27, atthais: 28, untis: 29, tees: 30, iktis: 31 };
export function localParse(doc, text) {
  const t = " " + norm(text).replace(/\b([a-z]+)\b/g, (w) => (HN[w] !== undefined ? String(HN[w]) : w)) + " ";
  const out = [];
  if (doc.type === "wage") {
    const m = / sab\w* (?:ke |ka |ki )?(\d{1,2}) din/.exec(t);
    if (m) out.push({ op: "set", target: "emp:*.days", value: m[1] });
    for (const e of doc.model.employees) {
      const nm = norm((doc.master[e.uan] || {}).slipName || e.name).split(" ")[0];
      if (nm.length < 3) continue;
      const re = new RegExp(` ${nm}\\w* (?:\\w+ ){0,2}?(?:ke |ka |ki )?(\\d{1,2}) din`);
      const mm = re.exec(t);
      if (mm) out.push({ op: "set", target: `emp:${e.key}.days`, value: mm[1] });
      const ad = new RegExp(` ${nm}\\w* (?:\\w+ ){0,2}?(?:ka )?advance (\\d+)`).exec(t);
      if (ad) out.push({ op: "set", target: `emp:${e.key}.advance`, value: ad[1] });
    }
  } else if (doc.type === "invoice") {
    const m = / amount (\d[\d ]*)/.exec(t);
    if (m) out.push({ op: "set", target: "amount", value: m[1].replace(/ /g, "") });
  }
  return out;
}

// ------------------------------------------------------------------ preview
function previewView() {
  const d = S.doc;
  const changed = d.changedIds();
  if (d.type === "wage") {
    const comp = d.comp;
    const td = (v, id, cls = "") => h("td", { class: `${cls} ${changed.has(id) ? "chg" : ""}` }, v);
    return h("div", {},
      h("div", { class: "scroll" }, h("table", { class: "pv" },
        h("tr", {}, ["#", "Name", "Days", "Gross", "PF", "ESI", "Other ded.", "Net", "Paid on"].map((x, i) => h("th", { class: i === 1 ? "t" : "" }, x))),
        d.model.employees.map((e, i) => {
          const c = comp.rows[i];
          const nm = (S.data.master[e.uan] || {}).slipName || e.name;
          const other = c.totalDed - c.pf - c.esic;
          return h("tr", {}, h("td", {}, i + 1), td(nm, `emp:${e.key}`, "t"), td(e.days === null ? "—" : plainNum(e.days), `emp:${e.key}.days`),
            h("td", {}, inr(c.gross, 2)), h("td", {}, inr(c.pf)), h("td", {}, inr(c.esic)), td(other ? inr(other) : "", `emp:${e.key}.advance`), h("td", {}, h("b", {}, inr(c.net))),
            td(e.paidOn ? fmtDMY(e.paidOn) : "—", `emp:${e.key}.paidOn`));
        }),
        h("tr", { class: "tot" }, h("td", {}), h("td", { class: "t" }, "TOTAL"), h("td", {}, plainNum(comp.totals.days)), h("td", {}, inr(comp.totals.gross, 2)), h("td", {}, inr(comp.totals.pf)), h("td", {}, inr(comp.totals.esic)), h("td", {}, inr(comp.totals.totalDed - comp.totals.pf - comp.totals.esic)), h("td", {}, inr(comp.totals.net)), h("td", {})))),
      h("button", { class: "btn primary", onclick: () => previewSlips() }, "📄 View wage slips PDF"));
  }
  if (d.type === "invoice") {
    const m = d.model, t = d.comp;
    const r = (l, v, id) => h("div", { class: `r ${changed.has(id) ? "chg" : ""}` }, h("span", {}, l), h("b", {}, v));
    return h("div", { class: "invoice" },
      h("div", { style: { textAlign: "center", fontWeight: 700 } }, "INVOICE"),
      r("To", "GSFC Limited, Vadodara"), r("Invoice No.", m.invoiceNo, "invoiceNo"), r("Date", fmtDMY(m.date), "date"),
      r("Work order", `${m.woNo} dated ${m.woDate}`, "woNo"), h("div", { class: `r ${changed.has("work") ? "chg" : ""}` }, h("span", { class: "small" }, m.work)),
      r("Bill", m.serial, "serial"), r("Commencement", m.commencement, "commencement"), r("Completion", m.completion, "completion"),
      m.items.map((it, i) => (it.desc || it.amount !== null) ? h("div", { class: `r ${[`item:${i}.desc`, `item:${i}.amount`, `item:${i}.qty`, `item:${i}.rate`, `item:${i}.unit`].some((x) => changed.has(x)) ? "chg" : ""}` },
        h("span", { class: "small" }, `${it.desc || "—"}${it.unit ? " (" + it.unit + ")" : ""}${it.qty !== null && it.rate !== null ? ` · ${it.qty} × ${inr(it.rate, 2)}` : ""}`), h("b", {}, it.amount === null ? "—" : "₹" + inr(it.amount, 2))) : null),
      r("Total (A)", "₹" + inr(t.amount, 2)), r(`SGST @${m.gstRate}%`, "₹" + inr(t.sgst, 2)), r(`CGST @${m.gstRate}%`, "₹" + inr(t.cgst, 2)),
      r("Total GST (B)", "₹" + inr(t.gst, 2)), r("Bill amount (A+B)", "₹" + inr(t.grand)),
      h("div", { class: "r" }, h("span", { class: "small" }, `Amount: Rs. ${wordsOf(t.grand)} only`)));
  }
  if (d.type === "material") {
    const m = d.model, c = matT.computed(m);
    const recent = m.receipts.slice(-6);
    return h("div", {},
      h("h2", {}, "Balance left with us (litres)"),
      h("div", { class: "scroll" }, h("table", { class: "pv" },
        h("tr", {}, h("th", { class: "t" }, "Paint"), h("th", {}, "Received"), m.consumption.map((x) => h("th", {}, matT.shortPlant(x.label).slice(0, 14))), h("th", {}, "Balance")),
        m.paints.map((p) => h("tr", {}, h("td", { class: "t" }, p.name), h("td", {}, plainNum(c.received[p.col])),
          m.consumption.map((x, i) => h("td", { class: changed.has(`cons:${i}:${p.col}`) ? "chg" : "" }, plainNum(x.qty[p.col] || 0))),
          h("td", { class: c.balance[p.col] < 0 ? "chg" : "" }, h("b", {}, plainNum(c.balance[p.col]))))))),
      h("h2", {}, "Last material received"),
      h("div", { class: "scroll" }, h("table", { class: "pv" },
        recent.map((x) => h("tr", {}, h("td", { class: "t" }, fmtDMY(x.date)), h("td", { class: "t" },
          Object.entries(x.qty).map(([col, q]) => { const p = m.paints.find((pp) => pp.col === col); const id = `rec:${fmtDMY(x.date)}:${col}`; return h("div", { class: changed.has(id) ? "chg" : "" }, `${p ? p.name : col}: ${plainNum(q)} L`); })))))));
  }
  if (d.type === "measurement") {
    const c = d.comp;
    return h("div", {},
      h("div", { class: "scroll" }, h("table", { class: "pv" },
        h("tr", {}, h("th", { class: "t" }, "Item"), h("th", {}, "Qty"), h("th", {}, "Rate"), h("th", {}, "Amount")),
        c.items.map((it) => h("tr", {}, h("td", { class: "t" }, it.desc.slice(0, 34)), h("td", {}, plainNum(Math.round(it.qty * 1000) / 1000) + " " + it.unit),
          h("td", { class: changed.has(`cell:${d.model.sheets.abs}!${it.rateAddr}`) ? "chg" : "" }, inr(it.rate, 2)), h("td", {}, inr(it.amount, 2)))),
        h("tr", { class: "tot" }, h("td", { class: "t" }, "Total"), h("td", {}), h("td", {}), h("td", {}, inr(c.total, 2))))),
      d.changes.length ? h("h2", {}, "Changed lines") : null,
      d.changes.map((x) => h("div", { class: "msg warn" }, `${x.label}: ${x.from} → ${x.to}`)));
  }
  return h("div", {});
}
function wordsOf(n) { return amountInWords(n); }

async function previewSlips() {
  const bz = busy("Making wage slips…");
  try {
    const bytes = await slipsPdf();
    bz.close();
    openBytes(bytes, "application/pdf");
  } catch (e) { bz.close(); toast("Could not make slips: " + e.message, 5000); }
}

function slipOpts() {
  const st = S.data.settings || {};
  return {
    establishment: S.doc.model.est || "RAJSHREE ENTERPRISE", owner: S.doc.model.owner || "",
    address: st.address || "169, Prince and Princess Villa-2, Gotri-Sevasi Road, Vadodara - 390021",
    signaturePng: st.signatureB64 ? Uint8Array.from(atob(st.signatureB64), (ch) => ch.charCodeAt(0)) : null,
    title: `Wage Slips ${wageT.periodLabel(S.doc.model)}`,
  };
}
async function slipsPdf() {
  const slips = slipData(S.doc.model, S.doc.comp, S.data.master || {}, {});
  return makeSlipsPdf(slips, slipOpts());
}

function changesView(mount) {
  const d = S.doc;
  if (!d.changes.length) return h("div", { class: "card muted" }, "Nothing changed yet.");
  return h("div", {}, h("ul", { class: "chg-list" }, groupChanges(d.changes).map(chgItem)));
}

// ------------------------------------------------------------------ save
async function finalize(mount) {
  const d = S.doc;
  const list = d.validate();
  const errors = list.filter((x) => x.level === "error"), warns = list.filter((x) => x.level === "warn");
  if (errors.length) {
    say("पहले ये भरिए", "Please fill these first");
    return showProblems(mount);
  }
  const go = await sheet((close) => h("div", {},
    h("h2", {}, "Save now?"),
    h("p", {}, `${NAMES[d.type]} — ${(d.T.periodLabel && d.T.periodLabel(d.model)) || ""}`),
    warns.map((w) => h("div", { class: "msg warn" }, "• " + w.msg)),
    h("div", { class: "msg info" }, "The Excel file will be saved on the phone, uploaded to Google Drive, and emailed."),
    h("button", { class: "btn ok big", onclick: () => close(true) }, "✅ Yes, save"),
    h("button", { class: "btn ghost", onclick: () => close(false) }, "Not now")));
  if (!go) return;
  const steps = [];
  const stepEl = h("ul", { class: "steps" });
  const ov = full(() => h("div", { style: { width: "100%", maxWidth: "460px" } }, h("div", { class: "big" }, "Saving…"), h("div", { class: "card", style: { color: "var(--ink)", textAlign: "left" } }, stepEl)));
  const step = (txt) => { const li = h("li", {}, h("span", { class: "s" }, "⏳"), h("span", {}, txt)); stepEl.append(li); return { ok: (t) => { li.firstChild.textContent = "✅"; if (t) li.lastChild.textContent = t; }, bad: (t) => { li.firstChild.textContent = "⚠️"; li.lastChild.textContent = t; } }; };
  const files = [];
  try {
    const s1 = step("Making Excel file");
    const xlsx = await d.xlsx();
    const name = safeFileName(d.fileName()).replace(/(\.xlsx)?$/i, ".xlsx");
    const orient = { wage: false, invoice: true, material: false, measurement: true }[d.type];
    files.push({ name, mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", bytes: xlsx, sheet: true, pdf: { portrait: orient }, main: true });
    s1.ok(`Excel file made: ${name}`);
    let slipFiles = [];
    if (d.type === "wage") {
      const s2 = step("Making wage slips");
      const slips = slipData(d.model, d.comp, S.data.master || {}, {});
      const all = await makeSlipsPdf(slips, slipOpts());
      const per = await makeSlipPdfs(slips, slipOpts());
      const label = wageT.periodLabel(d.model);
      files.push({ name: `Wage Slips ${label}.pdf`, mime: "application/pdf", bytes: all });
      slipFiles = per.map((b, i) => ({ name: `WS${String(i + 1).padStart(2, "0")} - ${safeFileName(slips[i].name)}.pdf`, mime: "application/pdf", bytes: b, email: false }));
      s2.ok(`Wage slips made (${slips.length})`);
    }
    // phone copy
    const s3 = step("Saving on phone");
    for (const f of files) downloadBytes(f.bytes, f.name, f.mime);
    s3.ok("Saved on phone (Downloads)");
    // drive + email
    const month = `${S.month.y}-${String(S.month.m).padStart(2, "0")}`;
    const docKey = d.T.docKey(d.model) || S.meta.docKey;
    const period = (d.T.periodLabel && d.T.periodLabel(d.model)) || "";
    const title = `${NAMES[d.type]} — ${period}`;
    const extra = d.type === "measurement" ? { total: d.comp.total } : {};
    const payload = {
      type: d.type, docKey, label: S.meta.label || NAMES[d.type], title, period, month, email: true, summary: summaryText(d), ...(d.type === "invoice" ? { ref: d.model.invoiceNo } : {}), ...extra,
      checklist: { [d.type]: { at: new Date().toISOString(), period } },
      files: files.map((f) => ({ name: f.name, mime: f.mime, b64: b64FromBytes(f.bytes), sheet: !!f.sheet, pdf: f.pdf || null, main: !!f.main })),
    };
    const s4 = step("Uploading to Google Drive");
    let savedId = null;
    try {
      const j = await call("saveDoc", payload, { timeout: 180000 });
      const main = j.saved.find((x) => x.main) || j.saved[0];
      savedId = main.id;
      await putLocalFile(main.id, main.name, xlsx);
      S.data = { ...S.data, ...j.data };
      await store.set("data", S.data);
      s4.ok("Saved in Google Drive ✅" + (j.emailed ? `  ·  Emailed to: ${j.emailed}` : ""));
      if (slipFiles.length) {
        call("saveDoc", { month, folder: `Wage Slips ${wageT.periodLabel(d.model)} PDFs`, email: false, files: slipFiles.map((f) => ({ name: f.name, mime: f.mime, b64: b64FromBytes(f.bytes) })) }, { timeout: 180000 })
          .catch(() => queue({ action: "saveDoc", month, folder: `Wage Slips ${wageT.periodLabel(d.model)} PDFs`, email: false, files: slipFiles.map((f) => ({ name: f.name, mime: f.mime, b64: b64FromBytes(f.bytes) })) }));
      }
    } catch (e) {
      // offline or server problem: keep it on the phone and send later
      const id = "local:" + Date.now().toString(36);
      await putLocalFile(id, name, xlsx);
      savedId = id;
      const docs = { ...(S.data.docs || {}) };
      const prev = docs[docKey] || { history: [] };
      prev.type = d.type; prev.label = S.meta.label || NAMES[d.type];
      prev.latest = { at: new Date().toISOString(), month, title, period, fileId: id, name, ...extra };
      prev.history = [prev.latest, ...(prev.history || [])].slice(0, 36);
      docs[docKey] = prev;
      S.data.docs = docs;
      S.data.checklist = { ...(S.data.checklist || {}), [month]: { ...((S.data.checklist || {})[month] || {}), ...payload.checklist } };
      await store.set("data", S.data);
      await queue({ action: "saveDoc", ...payload });
      s4.bad(`Not uploaded yet (${e.message}). It will upload automatically when internet is back.`);
    }
    if (d.type === "wage") { wageT.rememberEmployees(d.model, S.data.master); await saveData({ master: S.data.master }); }
    await dropDraft(d.type);
    ov.el.querySelector(".big").textContent = "✅ Done!";
    ov.el.firstChild.append(
      h("button", { class: "btn ok big", onclick: () => shareFiles(files.map(({ name, mime, bytes }) => ({ name, mime, bytes })), title) }, "📤 Send on WhatsApp / Email"),
      h("button", { class: "btn ghost", style: { color: "var(--ink)" }, onclick: () => { ov.close(); S.doc = null; location.hash = "#/"; } }, "🏠 Home"));
    say("हो गया। फ़ाइल सेव हो गई।", "Done. The file is saved.");
  } catch (e) {
    console.error(e);
    ov.el.querySelector(".big").textContent = "⚠️ Not saved";
    ov.el.firstChild.append(h("div", { class: "msg error" }, e.message), h("button", { class: "btn ghost", onclick: () => ov.close() }, "Back"));
  }
}

function summaryText(d) {
  const lines = (d.T.summaryLines ? d.T.summaryLines(d.model, d.comp) : []).filter(Boolean);
  if (d.changes.length) lines.push(`${d.changes.length} changes made.`);
  return lines.join("\n");
}

export { saveDraft };
