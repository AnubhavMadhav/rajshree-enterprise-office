// Voice in, best first:
//  1. on-device speech recognition (Pixel/Android Chrome with the Hindi pack): audio never leaves the phone
//  2. phones that can't (iPhone, any browser): record here (16 kHz WAV) and let Google Gemini write it down
//     through Papa's own Apps Script — the audio goes to Google for that, the edit step still uses codes, not names
//  3. typing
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

// ---- recording (for phones without on-device recognition). Resolves with WAV bytes, or null if cancelled/silent.
// handle.stop() = finish now; handle.cancel() = throw away. onLevel(0..1) for the bars.
export function canRecord() {
  return !!(navigator.mediaDevices && navigator.mediaDevices.getUserMedia && (window.AudioContext || window.webkitAudioContext));
}
export async function recordVoice({ handle = {}, onLevel, maxMs = 45000, quietMs = 2200, noSpeechMs = 9000 } = {}) {
  const stream = await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true, channelCount: 1 } });
  const AC = window.AudioContext || window.webkitAudioContext;
  const ctx = new AC();
  if (ctx.state === "suspended") { try { await ctx.resume(); } catch (e) { /* ignore */ } }
  const src = ctx.createMediaStreamSource(stream);
  const proc = ctx.createScriptProcessor(4096, 1, 1);
  const chunks = [];
  let heard = false, lastLoud = Date.now(), started = Date.now(), floor = 0.006;
  return new Promise((resolve) => {
    let done = false;
    const end = (keep) => {
      if (done) return; done = true;
      try { proc.disconnect(); src.disconnect(); } catch (e) { /* ignore */ }
      stream.getTracks().forEach((t) => t.stop());
      const rate = ctx.sampleRate;
      try { ctx.close(); } catch (e) { /* ignore */ }
      if (!keep || !heard) return resolve(null);
      resolve(encodeWav(downsample(chunks, rate, 16000), 16000));
    };
    handle.stop = () => end(true);
    handle.cancel = () => end(false);
    proc.onaudioprocess = (e) => {
      if (done) return;
      const d = e.inputBuffer.getChannelData(0);
      chunks.push(new Float32Array(d));
      let sum = 0; for (let i = 0; i < d.length; i++) sum += d[i] * d[i];
      const rms = Math.sqrt(sum / d.length);
      if (!heard) floor = floor * 0.9 + Math.min(rms, 0.05) * 0.1;          // learn the room noise
      const loud = rms > Math.max(0.012, floor * 2.5);
      if (loud) { heard = true; lastLoud = Date.now(); }
      if (onLevel) onLevel(Math.min(1, rms * 12));
      const now = Date.now();
      if (now - started > maxMs) end(true);
      else if (heard && now - lastLoud > quietMs) end(true);
      else if (!heard && now - started > noSpeechMs) end(false);
    };
    src.connect(proc);
    proc.connect(ctx.destination);   // needed on Safari for the processor to run (it outputs silence)
  });
}
function downsample(chunks, from, to) {
  let n = 0; for (const c of chunks) n += c.length;
  const all = new Float32Array(n); let o = 0; for (const c of chunks) { all.set(c, o); o += c.length; }
  if (from === to) return all;
  const ratio = from / to, out = new Float32Array(Math.floor(n / ratio));
  for (let i = 0; i < out.length; i++) {
    const a = Math.floor(i * ratio), b = Math.min(n, Math.floor((i + 1) * ratio));
    let s = 0; for (let j = a; j < b; j++) s += all[j];
    out[i] = s / Math.max(1, b - a);
  }
  return out;
}
export function encodeWav(samples, rate) {
  const buf = new ArrayBuffer(44 + samples.length * 2), v = new DataView(buf);
  const w = (o, s) => { for (let i = 0; i < s.length; i++) v.setUint8(o + i, s.charCodeAt(i)); };
  w(0, "RIFF"); v.setUint32(4, 36 + samples.length * 2, true); w(8, "WAVE"); w(12, "fmt ");
  v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true); v.setUint32(24, rate, true);
  v.setUint32(28, rate * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true); w(36, "data"); v.setUint32(40, samples.length * 2, true);
  let peak = 0; for (let i = 0; i < samples.length; i++) peak = Math.max(peak, Math.abs(samples[i]));
  const gain = peak > 0 && peak < 0.5 ? 0.9 / peak : 1;     // quiet voices: make louder
  for (let i = 0; i < samples.length; i++) v.setInt16(44 + i * 2, Math.max(-1, Math.min(1, samples[i] * gain)) * 0x7fff, true);
  return new Uint8Array(buf);
}
