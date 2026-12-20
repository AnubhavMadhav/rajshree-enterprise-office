// Voice in: ONLY on-device speech recognition (audio never leaves the phone).
// If the phone can't do it, the app shows a text box — the keyboard's own mic (Gboard) can be used there.
// Voice out: only voices installed on the phone (localService), so read-back text isn't sent anywhere either.

const SR = () => window.SpeechRecognition || window.webkitSpeechRecognition;

// "available" | "downloadable" | "downloading" | "unavailable" | "unsupported"
export async function onDeviceState(lang = "hi-IN") {
  const C = SR();
  if (!C || typeof C.available !== "function") return "unsupported";
  try { return await C.available({ langs: [lang], processLocally: true }); } catch (e) { return "unsupported"; }
}
export async function installOnDevice(lang = "hi-IN") {
  const C = SR();
  try { return !!(await C.install({ langs: [lang], processLocally: true })); } catch (e) { return false; }
}

// Listen once, on the device. onText(liveText) shows words as they come. Resolves with the final text.
// handle.stop() = use what was heard so far; handle.cancel() = resolve with null
export function listenOnDevice({ lang = "hi-IN", onText, handle = {}, firstWaitMs = 2600 } = {}) {
  return new Promise((resolve, reject) => {
    const C = SR();
    if (!C) return reject(new Error("This phone has no speech feature"));
    const r = new C();
    r.lang = lang;
    r.processLocally = true;           // must stay on the phone
    if (r.processLocally !== true) return reject(new Error("On-phone listening is not available"));
    r.interimResults = true;
    r.continuous = true;
    r.maxAlternatives = 1;
    let finalText = "", live = "", quietTimer = null, done = false;
    const finish = () => { if (done) return; done = true; clearTimeout(quietTimer); try { r.stop(); } catch (e) { /* ignore */ } resolve((finalText + " " + live).trim()); };
    const arm = () => { clearTimeout(quietTimer); quietTimer = setTimeout(finish, 2600); };
    r.onresult = (e) => {
      live = "";
      for (let i = e.resultIndex; i < e.results.length; i++) {
        if (e.results[i].isFinal) finalText += " " + e.results[i][0].transcript; else live += e.results[i][0].transcript;
      }
      if (onText) onText((finalText + " " + live).trim());
      arm();
    };
    r.onerror = (e) => {
      if (done) return;
      if (e.error === "no-speech") { done = true; return resolve(""); }
      done = true; reject(new Error("Could not listen (" + e.error + ")"));
    };
    r.onend = finish;
    handle.stop = finish;
    handle.cancel = () => { if (done) return; done = true; clearTimeout(quietTimer); try { r.abort(); } catch (e) { /* ignore */ } resolve(null); };
    try { r.start(); clearTimeout(quietTimer); quietTimer = setTimeout(finish, firstWaitMs); } catch (e) { reject(e); }
  });
}

// ---- speaking back (voices installed on the phone only). lang: "hi" (default) or "en"
const voices = {};
function pickVoice(lang = "hi") {
  if (!("speechSynthesis" in window)) return null;
  const vs = speechSynthesis.getVoices().filter((v) => v.localService);
  voices[lang] = lang === "en"
    ? (vs.find((v) => v.lang === "en-IN") || vs.find((v) => /^en/i.test(v.lang)) || null)
    : (vs.find((v) => v.lang === "hi-IN") || vs.find((v) => /^hi/i.test(v.lang)) || null);
  return voices[lang];
}
if ("speechSynthesis" in window) { speechSynthesis.onvoiceschanged = () => { pickVoice("hi"); pickVoice("en"); }; pickVoice("hi"); pickVoice("en"); }
export function canSpeak(lang = "hi") { return !!(voices[lang] || pickVoice(lang)); }

export function speak(text, { enabled = true, lang = "hi" } = {}) {
  return new Promise((resolve) => {
    const v = voices[lang] || pickVoice(lang);
    if (!enabled || !text || !("speechSynthesis" in window) || !v) return resolve();
    try {
      speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(text);
      u.lang = v.lang; u.voice = v; u.rate = 0.95;
      u.onend = resolve; u.onerror = resolve;
      speechSynthesis.speak(u);
      setTimeout(resolve, Math.min(30000, 1500 + text.length * 90));
    } catch (e) { resolve(); }
  });
}
export function stopSpeaking() { try { speechSynthesis.cancel(); } catch (e) { /* ignore */ } }

// short "ding" made on the phone (no file, no network)
export function ding() {
  try {
    const AC = window.AudioContext || window.webkitAudioContext;
    const c = new AC(), o = c.createOscillator(), g = c.createGain();
    o.type = "sine"; o.frequency.setValueAtTime(880, c.currentTime); o.frequency.setValueAtTime(1320, c.currentTime + 0.12);
    g.gain.setValueAtTime(0.0001, c.currentTime); g.gain.exponentialRampToValueAtTime(0.3, c.currentTime + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, c.currentTime + 0.32);
    o.connect(g); g.connect(c.destination); o.start(); o.stop(c.currentTime + 0.34);
    setTimeout(() => c.close(), 500);
  } catch (e) { /* ignore */ }
}

// Listen briefly for yes / no (on the phone). Resolves "yes" | "no" | "more" | null
export async function listenYesNo(ms = 7000) {
  if ((await onDeviceState("hi-IN")) !== "available") return null;
  const handle = {};
  const timer = setTimeout(() => handle.cancel && handle.cancel(), ms);
  try {
    const t = String(await listenOnDevice({ lang: "hi-IN", handle }) || "").toLowerCase();
    clearTimeout(timer);
    return classifyYesNo(t);
  } catch (e) { clearTimeout(timer); return null; }
}
export function classifyYesNo(t) {
  const s = " " + String(t).toLowerCase() + " ";
  if (/(nahi|nahin|nhi|galat|wrong|\bno\b|नहीं|नही|गलत|ग़लत|mat )/.test(s)) return "no";
  if (/(aur |और|more)/.test(s)) return "more";
  if (/(haan|han |haa|ha |sahi|theek|thik|yes|ok|okay|correct|हाँ|हां|हा |सही|ठीक|ओके)/.test(s)) return "yes";
  return null;
}
