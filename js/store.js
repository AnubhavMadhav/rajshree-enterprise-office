// Tiny IndexedDB key-value store (works offline). Keys: "cfg", "data", "file:<id>", "draft:<docKey>", "queue", "inbox".
const DB = "rajshree-daftar", STORE = "kv";
let dbp = null;
function db() {
  if (!dbp) dbp = new Promise((res, rej) => {
    const r = indexedDB.open(DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE);
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
  return dbp;
}
const done = (t) => new Promise((res, rej) => { t.oncomplete = () => res(); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); });
const req = (r) => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });

export const store = {
  async get(k) { const d = await db(); return req(d.transaction(STORE, "readonly").objectStore(STORE).get(k)); },
  async set(k, v) { const d = await db(); const t = d.transaction(STORE, "readwrite"); t.objectStore(STORE).put(v, k); return done(t); },
  async del(k) { const d = await db(); const t = d.transaction(STORE, "readwrite"); t.objectStore(STORE).delete(k); return done(t); },
  async keys() { const d = await db(); return req(d.transaction(STORE, "readonly").objectStore(STORE).getAllKeys()); },
};

// Ask the browser not to clear our data when the phone is low on space.
export async function persist() {
  try { if (navigator.storage && navigator.storage.persist) await navigator.storage.persist(); } catch (e) { /* ignore */ }
}
