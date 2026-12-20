// Small DOM helpers: h() builds elements, sheet() shows a bottom dialog, toast() a short message.
export function h(tag, attrs = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v === null || v === undefined || v === false) continue;
    if (k === "class") el.className = v;
    else if (k === "html") el.innerHTML = v;
    else if (k.startsWith("on") && typeof v === "function") el.addEventListener(k.slice(2), v);
    else if (k === "style" && typeof v === "object") Object.assign(el.style, v);
    else el.setAttribute(k, v === true ? "" : v);
  }
  for (const kid of kids.flat(Infinity)) {
    if (kid === null || kid === undefined || kid === false) continue;
    el.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
  }
  return el;
}

let toastT = null;
export function toast(msg, ms = 2600) {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.add("on");
  clearTimeout(toastT);
  toastT = setTimeout(() => t.classList.remove("on"), ms);
}

// Bottom sheet. build(close) returns content. Resolves with the value passed to close().
export function sheet(build, { dismiss = true } = {}) {
  return new Promise((resolve) => {
    const root = document.getElementById("sheet-root");
    let closed = false;
    const close = (v) => { if (closed) return; closed = true; scrim.remove(); window.removeEventListener("popstate", onPop); resolve(v); };
    const onPop = () => close(undefined);
    const box = h("div", { class: "sheet", role: "dialog", "aria-modal": "true" });
    const scrim = h("div", { class: "scrim", onclick: (e) => { if (dismiss && e.target === scrim) close(undefined); } }, box);
    box.append(build(close));
    root.append(scrim);
    // back button closes the sheet
    history.pushState({ sheet: 1 }, "");
    window.addEventListener("popstate", onPop, { once: true });
    const first = box.querySelector("input, select, textarea");
    if (first) setTimeout(() => first.focus(), 60);
  }).then((v) => {
    if (history.state && history.state.sheet) history.back();
    return v;
  });
}

export function full(build) {
  const el = h("div", { class: "full" });
  el.append(build());
  document.body.append(el);
  return { el, close: () => el.remove() };
}

export function ask(title, msg, yes = "Yes", no = "No") {
  return sheet((close) => h("div", {},
    h("h2", {}, title),
    msg ? h("p", {}, msg) : null,
    h("div", { class: "row" },
      h("button", { class: "btn ghost", onclick: () => close(false) }, no),
      h("button", { class: "btn primary", onclick: () => close(true) }, yes))));
}

export function busy(text) {
  return full(() => h("div", {}, h("div", { class: "spinner", style: { margin: "0 auto 18px" } }), h("div", { class: "big" }, text)));
}

export function downloadBytes(bytes, name, mime) {
  const blob = new Blob([bytes], { type: mime });
  const a = h("a", { href: URL.createObjectURL(blob), download: name });
  document.body.append(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
}

export async function shareFiles(files, text) {
  const fs = files.map((f) => new File([f.bytes], f.name, { type: f.mime }));
  if (navigator.canShare && navigator.canShare({ files: fs })) {
    try { await navigator.share({ files: fs, text: text || "" }); return true; } catch (e) { return false; }
  }
  for (const f of files) downloadBytes(f.bytes, f.name, f.mime);
  toast("Could not share — files were downloaded to the phone");
  return false;
}

export function openBytes(bytes, mime) {
  const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
  window.open(url, "_blank");
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
