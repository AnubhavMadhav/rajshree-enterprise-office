// Rajshree Office — app start, home screen, photos to PDF, files, settings.
import { useExcelJS } from "./engine/workbook.js";
import { usePdfLib } from "./engine/slips.js";
import { h, sheet, toast, busy, ask, downloadBytes, shareFiles } from "./ui.js";
import { store, persist } from "./store.js";
import { call, getCfg, setCfg, hasBackend, loadData, saveData, flushQueue, b64FromBytes, queue, pair } from "./api.js";
import { renderDoc, bindState, getDraft, ICONS, NAMES, startFromFile, employeeForm, voiceCommand, hasOpenDoc } from "./docscreen.js";
import { configureWake, startWake, stopWake, wakeSupported, isWakeOn, findWake } from "./wake.js";
import { toRoman, hasDevanagari } from "./privacy.js";
import { imageToJpeg, imagesToPdf } from "./imgpdf.js";
import { MONTHS, MONTHS_FULL, todayYmd } from "./engine/util.js";
import { speak, ding } from "./voice.js";

useExcelJS(window.ExcelJS);
usePdfLib(window.PDFLib);

const S = { data: null, month: defaultMonth(), doc: null, meta: null };
bindState(S);
const app = document.getElementById("app");

function defaultMonth() {
  // Before the 25th we are usually finishing last month's papers.
  const t = todayYmd();
  if (t.d < 25) return t.m === 1 ? { y: t.y - 1, m: 12 } : { y: t.y, m: t.m - 1 };
  return { y: t.y, m: t.m };
}
const monthKey = (m) => `${m.y}-${String(m.m).padStart(2, "0")}`;

const COMPLIANCE = [
  { key: "attendance", name: "Attendance Register" },
  { key: "epfo_challan", name: "EPFO Challan" },
  { key: "epfo_receipt", name: "EPFO Receipt" },
  { key: "epfo_return", name: "EPFO Return Statement" },
  { key: "esic_challan", name: "ESIC Challan" },
  { key: "esic_receipt", name: "ESIC Payment Receipt" },
  { key: "bank", name: "Bank Statement" },
  { key: "ptax", name: "Professional Tax" },
  { key: "monthly", name: "Monthly Statement" },
];

// ------------------------------------------------------------------ start
async function boot() {
  persist();
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  // one-time setup link: #pair=<base64 {u, c}> — removed from the address bar straight away
  const m = /#pair=([\w\-]+={0,2})/.exec(location.hash);
  if (m) {
    history.replaceState(null, "", location.pathname + "#/");
    try {
      const j = JSON.parse(atob(m[1].replace(/-/g, "+").replace(/_/g, "/")));
      const bz = busy("Connecting this phone…");
      try { await pair(j.u, j.c); toast("✅ Phone connected! The app is ready.", 4500); }
      finally { bz.close(); }
    } catch (e) { toast("Setup failed: " + e.message, 7000); }
  }
  S.data = await loadData();
  const saved = await store.get("month");
  if (saved && saved.until > Date.now()) S.month = saved.m;
  route();
  window.addEventListener("hashchange", route);
  await setupWake();
  window.addEventListener("online", syncNow);
  refreshData();
  syncNow();
}

// ------------------------------------------------------------------ "Hey Munshi" (hands-free, on the phone only)
export const NAME_IDEAS = ["Munshi", "Chanakya", "Lekha", "Dewan", "Sahayak"];
const chip = h("button", { class: "wakechip hidden", "aria-live": "polite", onclick: async () => { if (isWakeOn()) { stopWake(); toast("Hands-free off"); } else { const ok = await startWake(); toast(ok ? "Hands-free on" : "This phone cannot listen on-device"); } } });
document.body.append(chip);
async function setupWake() {
  const cfg = await getCfg();
  configureWake({
    name: cfg.aiName || "Munshi",
    onStatus: (st) => {
      chip.classList.toggle("hidden", !st.on);
      chip.textContent = st.listening ? `👂 Say "Hey ${st.name}"` : `⏸ ${st.name} paused`;
    },
    onCommand: handleCommand,
  });
  if (cfg.handsFree) await startWake();
}

const INTENTS = [
  ["wage", /wage|register|slip|hazri|hajri|haziri|salary|majduri|tankhwa|वेज|रजिस्टर|स्लिप|हाज़िरी|हाजिरी|तनख्वाह/],
  ["invoice", /invoice|\bbill\b|इनवॉइस|बिल/],
  ["material", /material|maal|paint|मटेरियल|माल|पेंट/],
  ["measurement", /measurement|naap|नाप|मेज़रमेंट|मेजरमेंट/],
];
async function handleCommand(text) {
  const t = (hasDevanagari(text) ? text + " " + toRoman(text) : text).toLowerCase();
  const open = /khol|kholo|open|chalu|dikhao|dikha|जाओ|खोल/.test(t);
  if (/\b(home|ghar|wapas|back)\b|होम|वापस/.test(t) && !hasOpenDoc()) { location.hash = "#/"; return; }
  for (const [type, re] of INTENTS) if (re.test(t) && (open || !hasOpenDoc())) { location.hash = "#/doc/" + type; ding(); return; }
  if (/photo|pdf|फोटो|scan/.test(t) && (open || !hasOpenDoc())) { location.hash = "#/photos"; return; }
  if (/setting/.test(t)) { location.hash = "#/settings"; return; }
  if (hasOpenDoc()) { await voiceCommand(text); return; }
  speak("कौनसा काम खोलूँ? वेज रजिस्टर, इनवॉइस, मटेरियल या मेज़रमेंट?", { lang: "hi" });
  toast("Which work? Say: \"Hey " + ((await getCfg()).aiName || "Munshi") + ", wage register kholo\"", 5000);
}

async function refreshData() {
  if (!(await hasBackend())) return;
  S.data = await loadData({ refresh: true });
  if (location.hash === "" || location.hash === "#/") route();
}
async function syncNow() {
  const n = await flushQueue(async (it, j) => { if (j && j.data) { S.data = { ...S.data, ...j.data }; await store.set("data", S.data); } });
  if (n) toast(`☁️ ${n} pending file${n > 1 ? "s" : ""} uploaded to Drive`);
}

function route() {
  const hash = location.hash || "#/";
  const m = /^#\/doc\/(\w+)/.exec(hash);
  window.scrollTo(0, 0);
  if (m) return renderDoc(m[1], app);
  if (hash.startsWith("#/photos")) return renderPhotos();
  if (hash.startsWith("#/files")) return renderFiles();
  if (hash.startsWith("#/settings")) return renderSettings();
  if (hash.startsWith("#/inbox")) return renderInbox();
  return renderHome();
}

function top(title, sub, right) {
  return h("header", { class: "top" },
    location.hash && location.hash !== "#/" ? h("button", { class: "iconbtn", "aria-label": "Back", onclick: () => { location.hash = "#/"; } }, "←") : null,
    h("h1", {}, title, sub ? h("small", {}, sub) : null), right || null);
}

// ------------------------------------------------------------------ home
async function renderHome() {
  const mk = monthKey(S.month);
  const done = ((S.data.checklist || {})[mk]) || {};
  const backend = await hasBackend();
  const queued = ((await store.get("queue")) || []).length;
  const inbox = await store.get("inbox");
  const tiles = [];
  for (const t of ["wage", "invoice", "material", "measurement"]) {
    const draft = await getDraft(t);
    const badge = draft ? h("span", { class: "badge draft" }, "Unfinished") : done[t] ? h("span", { class: "badge ok" }, "✅ Done") : h("span", { class: "badge todo" }, "Pending");
    tiles.push(h("button", { class: "tile", onclick: () => { location.hash = "#/doc/" + t; } },
      h("div", { class: "ic" }, ICONS[t]), h("div", { class: "tx" }, h("b", {}, NAMES[t]), h("span", {}, draft ? "Continue where you left" : done[t] ? done[t].period || "" : "Make by speaking")), badge));
  }
  const compDone = COMPLIANCE.filter((c) => done[c.key]).length;
  app.replaceChildren(
    top("Rajshree Office", "RAJSHREE ENTERPRISE", h("button", { class: "iconbtn", "aria-label": "Settings", onclick: () => { location.hash = "#/settings"; } }, "⚙")),
    h("main", {},
      h("p", { style: { fontSize: "22px", margin: "6px 4px" } }, "Namaste 🙏"),
      !backend ? h("div", { class: "msg warn" }, (await getCfg()).unpaired ? "This phone is no longer connected. Open the newest \"Connect this phone\" email from Rajshree Office on this phone." : "Not connected to Google Drive yet. Open the \"Connect this phone\" email from Rajshree Office on this phone and tap the button once.") : null,
      queued ? h("div", { class: "msg info" }, `☁️ ${queued} file${queued > 1 ? "s" : ""} waiting to upload to Drive (when internet is back)`) : null,
      inbox && inbox.files && inbox.files.length ? h("button", { class: "msg info", onclick: () => { location.hash = "#/inbox"; } }, `📥 ${inbox.files.length} file${inbox.files.length > 1 ? "s" : ""} received from WhatsApp — tap to see`) : null,
      h("div", { class: "monthbar" },
        h("button", { "aria-label": "Previous month", onclick: () => setMonth(-1) }, "◀"),
        h("div", { style: { textAlign: "center" } }, h("div", { class: "muted small" }, "Work for month"), h("b", {}, `${MONTHS_FULL[S.month.m - 1]} ${S.month.y}`)),
        h("button", { "aria-label": "Next month", onclick: () => setMonth(1) }, "▶")),
      tiles,
      h("button", { class: "tile", onclick: () => { location.hash = "#/photos"; } }, h("div", { class: "ic" }, "📷"),
        h("div", { class: "tx" }, h("b", {}, "Photo to PDF"), h("span", {}, "EPFO, ESIC, Bank statement…")),
        h("span", { class: `badge ${compDone === COMPLIANCE.length ? "ok" : "todo"}` }, `${compDone}/${COMPLIANCE.length}`)),
      h("button", { class: "tile", onclick: () => { location.hash = "#/files"; } }, h("div", { class: "ic" }, "📁"), h("div", { class: "tx" }, h("b", {}, "Old files"), h("span", {}, "Files of previous months")), null),
      h("button", { class: "tile", onclick: help }, h("div", { class: "ic" }, "❓"), h("div", { class: "tx" }, h("b", {}, "How to use"), h("span", {}, "6 easy steps")), null),
      h("h2", {}, `For GSFC portal — ${MONTHS[S.month.m - 1]} ${S.month.y}`),
      h("div", { class: "group" },
        [["wage", "Wage Register + Wage Slips"], ["invoice", "Tax Invoice"], ["material", "Material Received & Consumption"], ["measurement", "Measurement Sheet"], ...COMPLIANCE.map((c) => [c.key, c.name])]
          .map(([k, n]) => h("div", { class: "f ro" }, h("span", { class: "l" }, n), h("span", { class: "v" }, done[k] ? "✅" : "—")))),
    ));
}
function help() {
  const steps = [
    ["1. Choose the month", "Use ◀ ▶ at the top to choose the month of the work."],
    ["2. Choose the work", "For example Wage Register. Tap \"Make new\" — last month's file is copied."],
    ["3. Tap SPEAK", "Say what to change, in Hindi or English. For example: \"Sabke 22 din, Ramesh ke 25 din\". Pause when you finish."],
    ["4. Listen and check", "The phone reads back what changed. Changes are shown in yellow. If correct, tap \"Yes, correct\"."],
    ["5. If something is wrong", "Tap \"No, wrong\" or ↶ Undo. You can also tap any box to change it by hand."],
    ["6. Save", "When everything is right, tap ✅ Save. The file is saved on the phone, in Google Drive, and sent by email. Then you can send it on WhatsApp."],
  ];
  return sheet((close) => h("div", {}, h("h2", {}, "How to use"),
    steps.map(([t, d]) => h("div", { class: "card" }, h("b", {}, t), h("div", {}, d))),
    h("div", { class: "msg info" }, "Typist's Measurement file: in WhatsApp, long-press the file → Share → Office."),
    h("button", { class: "btn primary", onclick: () => close() }, "Got it")));
}

async function setMonth(delta) {
  let { y, m } = S.month;
  m += delta; if (m < 1) { m = 12; y--; } if (m > 12) { m = 1; y++; }
  S.month = { y, m };
  await store.set("month", { m: S.month, until: Date.now() + 6 * 3600 * 1000 });
  renderHome();
}

// ------------------------------------------------------------------ photos -> PDF
const photoState = { images: [], kind: COMPLIANCE[1] };
function renderPhotos() {
  const st = photoState;
  const cam = h("input", { type: "file", accept: "image/*", capture: "environment", class: "hidden", onchange: () => addImgs(cam.files) });
  const gal = h("input", { type: "file", accept: "image/*", multiple: true, class: "hidden", onchange: () => addImgs(gal.files) });
  async function addImgs(fl) {
    const bz = busy("Adding photo…");
    try { for (const f of fl) st.images.push(await imageToJpeg(f)); } catch (e) { toast(e.message); }
    bz.close(); renderPhotos();
  }
  const move = (i, d) => { const j = i + d; if (j < 0 || j >= st.images.length) return; [st.images[i], st.images[j]] = [st.images[j], st.images[i]]; renderPhotos(); };
  app.replaceChildren(
    top("Photo to PDF", `${MONTHS[S.month.m - 1]} ${S.month.y}`),
    h("main", {},
      h("h2", {}, "Which document is it?"),
      h("div", { class: "chips" }, COMPLIANCE.map((c) => h("button", { class: st.kind.key === c.key ? "on" : "", onclick: () => { st.kind = c; renderPhotos(); } }, c.name)),
        h("button", { class: st.kind.key === "other" ? "on" : "", onclick: async () => { const n = prompt("Document name?"); if (n) { st.kind = { key: "other", name: n }; renderPhotos(); } } }, "Other…")),
      cam, gal,
      h("div", { class: "row" }, h("button", { class: "btn primary big", onclick: () => cam.click() }, "📷 Take photo"), h("button", { class: "btn ghost big", onclick: () => gal.click() }, "🖼 Gallery")),
      st.images.length ? h("div", { class: "thumbs" }, st.images.map((im, i) => h("figure", {}, h("img", { src: im.thumb, alt: `Page ${i + 1}` }),
        h("figcaption", {}, h("button", { onclick: () => move(i, -1), "aria-label": "Move left" }, "◀"), h("button", { onclick: () => { st.images.splice(i, 1); renderPhotos(); }, "aria-label": "Remove" }, "✕"), h("button", { onclick: () => move(i, 1), "aria-label": "Move right" }, "▶"))))) : h("p", { class: "muted" }, "Take one photo per page. Change the order with ◀ ▶."),
      st.images.length ? h("button", { class: "btn ok big", onclick: makePdf }, `✅ Make PDF (${st.images.length} page${st.images.length > 1 ? "s" : ""})`) : null,
    ));
}
async function makePdf() {
  const st = photoState;
  const name = `${st.kind.name.replace(/[\\/:*?"<>|]/g, "")} - ${MONTHS[S.month.m - 1]} ${S.month.y}.pdf`;
  const bz = busy("Making PDF…");
  try {
    const bytes = await imagesToPdf(st.images, name.replace(/\.pdf$/, ""));
    downloadBytes(bytes, name, "application/pdf");
    const mk = monthKey(S.month);
    const body = { month: mk, folder: "Compliance", title: name.replace(/\.pdf$/, ""), email: true, checklist: { [st.kind.key]: { at: new Date().toISOString() } }, files: [{ name, mime: "application/pdf", b64: b64FromBytes(bytes) }] };
    let msg = "PDF saved on phone";
    if (await hasBackend()) {
      try { const j = await call("saveFile", body, { timeout: 120000 }); S.data = { ...S.data, ...j.data }; await store.set("data", S.data); msg += " · and in Drive"; }
      catch (e) { await queue({ action: "saveFile", ...body }); msg += " · will upload to Drive later"; }
    }
    S.data.checklist = { ...(S.data.checklist || {}), [mk]: { ...((S.data.checklist || {})[mk] || {}), [st.kind.key]: { at: new Date().toISOString() } } };
    await store.set("data", S.data);
    bz.close();
    const files = [{ name, mime: "application/pdf", bytes }];
    st.images = [];
    await sheet((close) => h("div", {}, h("h2", {}, "✅ " + name), h("p", {}, msg),
      h("button", { class: "btn ok big", onclick: () => shareFiles(files) }, "📤 Send on WhatsApp / Email"),
      h("button", { class: "btn ghost", onclick: () => close() }, "OK")));
    renderPhotos();
  } catch (e) { bz.close(); toast("Could not make PDF: " + e.message, 5000); }
}

// ------------------------------------------------------------------ files
async function renderFiles() {
  const docs = Object.entries(S.data.docs || {}).sort((a, b) => String((b[1].latest || {}).at).localeCompare(String((a[1].latest || {}).at)));
  const list = h("div", {});
  app.replaceChildren(top("Old files", "Google Drive"), h("main", {},
    docs.length ? docs.map(([k, v]) => h("section", { class: "group" }, h("h3", {}, h("span", {}, `${ICONS[v.type] || "📄"} ${v.label || k}`)),
      (v.history || []).slice(0, 12).map((it) => h("div", { class: "f ro" },
        h("span", { class: "l" }, `${it.period || it.month} · ${new Date(it.at).toLocaleDateString("en-IN")}`),
        h("span", { class: "v" }, (it.files || []).length ? (it.files || []).map((f) => h("a", { href: f.pdfUrl || f.url, target: "_blank", rel: "noopener", style: { display: "block", fontSize: "15px" } }, f.pdfUrl ? "PDF ↗" : "File ↗")) : "On phone"))))) : h("p", { class: "muted" }, "No files saved yet."),
    h("h2", {}, `${MONTHS[S.month.m - 1]} ${S.month.y} folder`), list));
  if (await hasBackend()) {
    try {
      const j = await call("listMonth", { month: monthKey(S.month) }, { timeout: 30000 });
      list.replaceChildren(h("div", { class: "group" }, j.files.length ? j.files.map((f) => h("a", { class: "f", href: f.url, target: "_blank", rel: "noopener" }, h("span", { class: "l" }, f.name), h("span", { class: "v" }, "↗"))) : h("div", { class: "f ro" }, h("span", { class: "l" }, "This month's folder is empty"))));
    } catch (e) { list.replaceChildren(h("p", { class: "muted" }, "Could not get list from Drive: " + e.message)); }
  }
}

// ------------------------------------------------------------------ files shared from WhatsApp
async function renderInbox() {
  const inbox = (await store.get("inbox")) || { files: [] };
  app.replaceChildren(top("File from WhatsApp"), h("main", {},
    inbox.files.length ? inbox.files.map((f, i) => h("div", { class: "card" }, h("b", {}, f.name),
      /\.xlsx$/i.test(f.name) ? ["measurement", "invoice", "material", "wage"].map((t) => h("button", { class: t === "measurement" ? "btn primary" : "btn ghost", onclick: async () => {
        const file = new File([f.bytes], f.name, { type: f.type });
        inbox.files.splice(i, 1); await store.set("inbox", inbox);
        location.hash = "#/doc/" + t;
        setTimeout(() => startFromFile(t, file, app), 300);
      } }, `${ICONS[t]} Open in ${NAMES[t]}`)) : /^image\//.test(f.type) ? h("button", { class: "btn primary", onclick: async () => {
        photoState.images.push(await imageToJpeg(new File([f.bytes], f.name, { type: f.type })));
        inbox.files.splice(i, 1); await store.set("inbox", inbox); location.hash = "#/photos";
      } }, "📷 Add to Photo to PDF") : h("p", { class: "muted" }, "This file cannot be used here"),
      h("button", { class: "btn bad", onclick: async () => { inbox.files.splice(i, 1); await store.set("inbox", inbox); renderInbox(); } }, "Remove"))) : h("p", { class: "muted" }, "No files.")));
}

// ------------------------------------------------------------------ settings
async function renderSettings() {
  const cfg = await getCfg();
  const st = S.data.settings || {};
  const status = h("div", { class: "msg info" }, "Checking…");
  const wakeRow = h("div", { class: "card" }, "Checking hands-free…");
  (async () => {
    if (!(await wakeSupported())) { wakeRow.replaceChildren(h("b", {}, "Hands-free (\"Hey " + (cfg.aiName || "Munshi") + "\")"), h("p", { class: "muted small" }, "Not available: this phone cannot understand speech on the phone itself. (Tap SPEAK once to download the Hindi pack, then come back.)")); return; }
    const on = !!cfg.handsFree;
    wakeRow.replaceChildren(h("b", {}, `Hands-free: say "Hey ${cfg.aiName || "Munshi"}"`),
      h("p", { class: "muted small" }, "Works while this app is open on the screen. Listening happens only on this phone. Turns off by itself after 20 minutes without use."),
      h("button", { class: on ? "btn bad" : "btn ok", onclick: async () => { await setCfg({ handsFree: !on }); if (!on) await startWake(); else stopWake(); renderSettings(); } }, on ? "Turn off hands-free" : "Turn on hands-free"));
  })();
  const master = Object.values(S.data.master || {}).sort((a, b) => String(a.slipName || a.name).localeCompare(String(b.slipName || b.name)));
  const sigIn = h("input", { type: "file", accept: "image/png", class: "hidden", onchange: async () => {
    const f = sigIn.files[0]; if (!f) return;
    const b = new Uint8Array(await f.arrayBuffer());
    S.data.settings = { ...st, signatureB64: b64FromBytes(b) };
    await saveData({ settings: S.data.settings }); toast("Signature saved"); renderSettings();
  } });
  app.replaceChildren(top("Settings"), h("main", {},
    h("h2", {}, "Connection"), status,

    h("label", { class: "inp" }, h("span", {}, "How to speak"), h("select", { onchange: async (e) => { const v = e.target.value; await setCfg({ typeOnly: v === "type", cloudListen: v === "voice" }); toast("Saved"); } },
      h("option", { value: "voice", selected: !cfg.typeOnly && cfg.cloudListen !== false }, "🎤 Listen (on this phone if it can, else Google AI)"),
      h("option", { value: "private", selected: !cfg.typeOnly && cfg.cloudListen === false }, "🔒 Listen only on this phone, else type"),
      h("option", { value: "type", selected: !!cfg.typeOnly }, "⌨️ Type only"))),
    h("h2", {}, "Assistant"),
    h("label", { class: "inp" }, h("span", {}, "Assistant's name (you say \"Hey <name>\")"), h("input", { value: cfg.aiName || "Munshi", onchange: async (e) => { const n = e.target.value.trim() || "Munshi"; await setCfg({ aiName: n }); configureWake({ name: n }); toast(`Name saved: Hey ${n}`); } })),
    h("div", { class: "chips" }, NAME_IDEAS.map((n) => h("button", { class: (cfg.aiName || "Munshi") === n ? "on" : "", onclick: async () => { await setCfg({ aiName: n }); configureWake({ name: n }); renderSettings(); } }, n))),
    wakeRow,
    h("label", { class: "inp" }, h("span", {}, "Read-back language"), h("select", { onchange: async (e) => { await setCfg({ readLang: e.target.value }); toast("Saved"); } },
      h("option", { value: "hi", selected: cfg.readLang !== "en" }, "Hindi"), h("option", { value: "en", selected: cfg.readLang === "en" }, "English"))),
    h("label", { class: "inp" }, h("span", {}, "Read back changes aloud"), h("select", { onchange: async (e) => { await setCfg({ tts: e.target.value === "on" }); toast("Saved"); } },
      h("option", { value: "on", selected: cfg.tts !== false }, "Yes, read back"), h("option", { value: "off", selected: cfg.tts === false }, "No, only show on screen"))),
    h("button", { class: "btn ghost", onclick: () => speak("नमस्ते। ये आवाज़ ठीक सुनाई दे रही है?") }, "🔊 Test voice"),
    h("h2", {}, "Employee list (names on wage slip)"),
    h("div", { class: "group" }, master.length ? master.map((m) => h("button", { class: "f", onclick: async () => {
      const p = await employeeForm(m); if (!p) return;
      if (p.uan !== m.uan) delete S.data.master[m.uan];
      S.data.master[p.uan] = p; await saveData({ master: S.data.master }); renderSettings();
    } }, h("span", { class: "l" }, `${m.slipName || m.name}`, h("div", { class: "small" }, `Father/Spouse: ${m.father || "—"} · ${m.uan}`)), h("span", { class: "v" }, "✏️"))) : h("div", { class: "f ro" }, h("span", { class: "l" }, "The list is made automatically when a wage register is opened"))),
    h("div", { class: "row" },
      h("button", { class: "btn ghost", onclick: async () => { const p = await employeeForm({}); if (!p) return; S.data.master[p.uan] = p; await saveData({ master: S.data.master }); renderSettings(); } }, "➕ New employee"),
      masterImport()),
    h("h2", {}, "Wage slip"),
    h("div", { class: "card" }, st.signatureB64 ? h("img", { src: "data:image/png;base64," + st.signatureB64, alt: "Signature", style: { maxWidth: "100%", maxHeight: "90px", display: "block", margin: "0 auto" } }) : h("p", { class: "muted" }, "No signature added (the slip will have an empty box)."),
      sigIn, h("button", { class: "btn ghost", onclick: () => sigIn.click() }, "🖊 Change signature (PNG)")),
    h("label", { class: "inp" }, h("span", {}, "Establishment address (on wage slip)"), h("textarea", { rows: 2, onchange: async (e) => { S.data.settings = { ...st, address: e.target.value.trim() }; await saveData({ settings: S.data.settings }); toast("Address saved"); } }, st.address || "169, Prince and Princess Villa-2, Gotri-Sevasi Road, Vadodara - 390021")),
    h("h2", {}, "More"),
    h("button", { class: "btn ghost", onclick: async () => { const bz = busy("Getting from Drive…"); S.data = await loadData({ refresh: true }); bz.close(); toast("Refreshed"); renderSettings(); } }, "🔄 Refresh from Drive"),
    h("button", { class: "btn bad", onclick: async () => { if (await ask("Disconnect this phone?", "The connection to Drive will be removed. A new setup link is needed to connect again.", "Yes, disconnect", "No")) { await setCfg({ token: null, unpaired: true }); renderSettings(); } } }, "🔌 Disconnect this phone from Drive"),
    h("p", { class: "muted small" }, "Rajshree Office · v4"),
  ));
  if (!cfg.token) { status.className = "msg warn"; status.textContent = "Not connected to Drive. Open the setup link."; return; }
  try {
    const j = await call("ping", {}, { timeout: 20000 });
    status.className = "msg ok";
    status.replaceChildren(h("div", {}, "✅ Connected to Google Drive"), h("div", { class: "small" }, `Account: ${j.owner} · Files emailed to: ${j.email}`),
      h("div", { class: "small" }, j.ai ? `AI on (${j.model}) — only text without names is sent 🔒` : "⚠ AI key not set — the phone will understand by itself"), h("div", { class: "small" }, `This phone: ${j.device}`),
      h("a", { href: j.folderUrl, target: "_blank", rel: "noopener" }, "Open Drive folder ↗"));
  } catch (e) { status.className = "msg error"; status.textContent = "Could not reach the server: " + e.message; }
}

// employee_master.xlsx (UAN | Name in Register | Name on Slip | Father's / Spouse Name | Verified)
function masterImport() {
  const inp = h("input", { type: "file", accept: ".xlsx", class: "hidden", onchange: async () => {
    const f = inp.files[0]; if (!f) return;
    try {
      const wb = new window.ExcelJS.Workbook();
      await wb.xlsx.load(await f.arrayBuffer());
      const ws = wb.worksheets[0];
      let n = 0;
      ws.eachRow((row, r) => {
        if (r === 1) return;
        const v = (c) => { const x = row.getCell(c).value; return x === null || x === undefined ? "" : String(typeof x === "object" && x.result !== undefined ? x.result : x).trim(); };
        const uan = v(1).replace(/\.0$/, "");
        if (!/^\d{6,}$/.test(uan)) return;
        const m = S.data.master[uan] || {};
        S.data.master[uan] = { ...m, uan, name: v(2) || m.name, slipName: v(3) || m.slipName, father: v(4) || m.father, verified: /^y/i.test(v(5)) || !!m.verified };
        n++;
      });
      await saveData({ master: S.data.master });
      toast(`✅ ${n} employees added to the list`); renderSettings();
    } catch (e) { toast("Could not read the file: " + e.message, 5000); }
    inp.value = "";
  } });
  return h("div", {}, inp, h("button", { class: "btn ghost", onclick: () => inp.click() }, "📂 Import list from Excel"));
}

boot().catch((e) => { console.error(e); app.textContent = "App could not start: " + e.message; });
