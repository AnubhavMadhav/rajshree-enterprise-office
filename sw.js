// Service worker: keeps the app working offline, and receives files shared from WhatsApp.
const VERSION = "office-v3";
const SHELL = [
  "./", "index.html", "manifest.webmanifest", "css/app.css",
  "js/main.js", "js/docscreen.js", "js/ui.js", "js/api.js", "js/store.js", "js/voice.js", "js/imgpdf.js", "js/ai.js", "js/privacy.js", "js/wake.js",
  "js/engine/formula.js", "js/engine/workbook.js", "js/engine/util.js", "js/engine/doc.js", "js/engine/actions.js", "js/engine/slips.js",
  "js/engine/templates/wage.js", "js/engine/templates/invoice.js", "js/engine/templates/material.js", "js/engine/templates/measurement.js",
  "vendor/exceljs.min.js", "vendor/pdf-lib.min.js", "icons/icon-192.png", "icons/icon-512.png",
];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(VERSION).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== VERSION).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method === "POST" && url.pathname.endsWith("/share-target")) {
    e.respondWith(receiveShare(e.request));
    return;
  }
  if (e.request.method !== "GET" || url.origin !== location.origin) return;
  // network first for the app's own files (so updates arrive), cache when offline
  e.respondWith(fetch(e.request).then((res) => {
    if (res.ok) { const copy = res.clone(); caches.open(VERSION).then((c) => c.put(e.request, copy)); }
    return res;
  }).catch(() => caches.match(e.request, { ignoreSearch: true }).then((r) => r || caches.match("index.html"))));
});

async function receiveShare(request) {
  try {
    const form = await request.formData();
    const files = form.getAll("files");
    const items = [];
    for (const f of files) items.push({ name: f.name || "file", type: f.type, bytes: new Uint8Array(await f.arrayBuffer()), at: Date.now() });
    const db = await openDb();
    const cur = (await get(db, "inbox")) || { files: [] };
    cur.files.push(...items);
    await put(db, "inbox", cur);
  } catch (err) { /* ignore — app will just open */ }
  return Response.redirect("./#/inbox", 303);
}

function openDb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open("rajshree-daftar", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("kv");
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
function get(db, k) { return new Promise((res, rej) => { const q = db.transaction("kv").objectStore("kv").get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); }
function put(db, k, v) { return new Promise((res, rej) => { const t = db.transaction("kv", "readwrite"); t.objectStore("kv").put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); }
