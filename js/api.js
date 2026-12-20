// Talks to the Apps Script backend. Everything still works without it (files stay on the phone and upload later).
import { store } from "./store.js";

export async function getCfg() { return (await store.get("cfg")) || {}; }
export async function setCfg(patch) { const c = { ...(await getCfg()), ...patch }; await store.set("cfg", c); return c; }

export function b64FromBytes(u8) {
  let s = "";
  const CH = 0x8000;
  for (let i = 0; i < u8.length; i += CH) s += String.fromCharCode.apply(null, u8.subarray(i, i + CH));
  return btoa(s);
}
export function bytesFromB64(b64) {
  const s = atob(b64);
  const u = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
  return u;
}

export async function call(action, body = {}, { timeout = 90000 } = {}) {
  const cfg = await getCfg();
  if (!cfg.url || (!cfg.token && action !== "pair")) throw Object.assign(new Error("Not connected to Google Drive"), { code: "NOCFG" });
  if (!navigator.onLine) throw Object.assign(new Error("No internet"), { code: "OFFLINE" });
  const ctrl = new AbortController();
  const t = setTimeout(() => ctrl.abort(), timeout);
  let res;
  try {
    // text/plain avoids a CORS pre-flight; Apps Script reads the body as text.
    res = await fetch(cfg.url, { method: "POST", body: JSON.stringify({ token: cfg.token, action, ...body }), headers: { "Content-Type": "text/plain;charset=utf-8" }, signal: ctrl.signal, redirect: "follow" });
  } catch (e) {
    throw Object.assign(new Error(e.name === "AbortError" ? "Server took too long" : "Could not reach the server"), { code: "NET" });
  } finally { clearTimeout(t); }
  let j;
  try { j = await res.json(); } catch (e) { throw Object.assign(new Error("Could not read the server reply"), { code: "BAD" }); }
  if (!j.ok) {
    if (j.code === "AUTH") await setCfg({ token: null, unpaired: true });
    throw Object.assign(new Error(j.error || "Server error"), { code: j.code || "SERVER" });
  }
  return j;
}

export async function hasBackend() { const c = await getCfg(); return !!(c.url && c.token); }

// one-time pairing: the setup link carries the backend URL + a one-time code; we get our own token back
export async function pair(url, code) {
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url)) throw new Error("Setup link address is not valid");
  await setCfg({ url, token: null });
  const name = /Pixel/i.test(navigator.userAgent) ? "Pixel phone" : /Android/i.test(navigator.userAgent) ? "Android phone" : /Mac|Windows|Linux/.test(navigator.userAgent) ? "Laptop" : "Phone";
  const j = await call("pair", { code, name }, { timeout: 30000 });
  await setCfg({ url, token: j.token, device: j.device, unpaired: false });
  return j;
}

// ---- app data (employee list, settings, docs index) — cached locally
export async function loadData({ refresh = false } = {}) {
  let local = (await store.get("data")) || { version: 1, master: {}, settings: {}, docs: {}, checklist: {} };
  if (refresh && (await hasBackend())) {
    try {
      const j = await call("getData", {}, { timeout: 30000 });
      local = mergeData(local, j.data);
      await store.set("data", local);
    } catch (e) { /* offline: keep local */ }
  }
  return local;
}
function mergeData(local, remote) {
  if (!remote) return local;
  const out = { ...local, ...remote };
  out.master = { ...(local.master || {}), ...(remote.master || {}) };
  out.settings = { ...(local.settings || {}), ...(remote.settings || {}) };
  out.docs = { ...(local.docs || {}), ...(remote.docs || {}) };
  out.checklist = { ...(local.checklist || {}), ...(remote.checklist || {}) };
  return out;
}
export async function saveData(patch) {
  const d = { ...(await loadData()), ...patch };
  await store.set("data", d);
  if (await hasBackend()) {
    try { await call("putData", { patch }); } catch (e) { await queue({ action: "putData", patch }); }
  }
  return d;
}

// ---- files: cached on the phone by Drive id or local id
export async function getFileBytes(id) {
  const cached = await store.get("file:" + id);
  if (cached) return cached.bytes;
  const j = await call("getFile", { id });
  const bytes = bytesFromB64(j.b64);
  await store.set("file:" + id, { name: j.name, bytes });
  return bytes;
}
export async function putLocalFile(id, name, bytes) { await store.set("file:" + id, { name, bytes }); }

// ---- offline queue: uploads that failed are retried later
export async function queue(item) {
  const q = (await store.get("queue")) || [];
  q.push({ ...item, at: Date.now() });
  await store.set("queue", q);
}
export async function flushQueue(onDone) {
  const q = (await store.get("queue")) || [];
  if (!q.length || !navigator.onLine || !(await hasBackend())) return 0;
  const left = [];
  let done = 0;
  for (const it of q) {
    try {
      const { action, at, ...body } = it;
      const j = await call(action, body, { timeout: 120000 });
      done++;
      if (onDone) await onDone(it, j);
    } catch (e) { left.push(it); }
  }
  await store.set("queue", left);
  return done;
}
