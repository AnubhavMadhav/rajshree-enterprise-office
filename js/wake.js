// Hands-free: while the app is open on the screen, listen ON THE PHONE for "Hey <name>" (default "Munshi").
// Nothing is sent anywhere — it only works when the phone can recognise speech on-device.
import { onDeviceState, listenOnDevice, ding, speak } from "./voice.js";
import { toRoman, hasDevanagari, sameName, normWord } from "./privacy.js";

const state = { on: false, paused: 0, name: "Munshi", onCommand: null, onStatus: null, handle: null, lastUse: Date.now(), running: false };
const PREFIX = new Set(["hey", "hay", "he", "hai", "hi", "ae", "ay", "e", "o", "oh", "arre", "are", "ari", "suno", "sun"].map(normWord));
const IDLE_MS = 20 * 60 * 1000;

export async function wakeSupported() { return (await onDeviceState("hi-IN")) === "available"; }

export function configureWake({ name, onCommand, onStatus }) {
  if (name) state.name = name;
  if (onCommand) state.onCommand = onCommand;
  if (onStatus) state.onStatus = onStatus;
}
export function wakeName() { return state.name; }
export function isWakeOn() { return state.on; }

export async function startWake() {
  if (!(await wakeSupported())) return false;
  state.on = true; state.lastUse = Date.now();
  status();
  loop();
  return true;
}
export function stopWake() { state.on = false; if (state.handle) state.handle.cancel(); status(); }
// pause while another part of the app is using the microphone
export function pauseWake() { state.paused++; if (state.handle) state.handle.cancel(); status(); }
export function resumeWake() { state.paused = Math.max(0, state.paused - 1); state.lastUse = Date.now(); status(); if (state.paused === 0) setTimeout(loop, 400); }

function status() { if (state.onStatus) state.onStatus({ on: state.on, listening: state.on && !state.paused && document.visibilityState === "visible", name: state.name }); }

document.addEventListener("visibilitychange", () => { status(); if (document.visibilityState === "visible") setTimeout(loop, 400); });

// Finds the wake phrase in heard text; returns the words after it ("" if none), or null if not called.
export function findWake(text, name = state.name) {
  const roman = hasDevanagari(text) ? toRoman(text) : String(text);
  const words = roman.split(/[\s,.!?।]+/).filter(Boolean);
  for (let i = 0; i < words.length; i++) {
    if (!sameName(words[i], name) && normWord(words[i]) !== normWord(name)) continue;
    const prev = i > 0 ? normWord(words[i - 1]) : "";
    const next = i + 1 < words.length ? normWord(words[i + 1]) : "";
    if (PREFIX.has(prev) || next === "ji" || i === 0) return words.slice(next === "ji" ? i + 2 : i + 1).join(" ");
  }
  return null;
}

async function loop() {
  if (!state.on || state.paused || state.running || document.visibilityState !== "visible") return;
  if (Date.now() - state.lastUse > IDLE_MS) { stopWake(); return; }
  state.running = true;
  let heardCmd = null;
  try {
    const handle = {};
    state.handle = handle;
    // waits up to a minute for any speech; after speech, 2.6 s of quiet ends the sentence
    const said = await listenOnDevice({ lang: "hi-IN", handle, firstWaitMs: 60000 });
    if (said) heardCmd = findWake(said);
  } catch (e) { /* recogniser stopped — just restart */ }
  state.handle = null;
  state.running = false;
  if (heardCmd !== null && state.on && !state.paused) {
    state.lastUse = Date.now();
    pauseWake();
    try {
      let cmd = heardCmd.trim();
      if (cmd.split(" ").length < 2) {
        ding();
        await speak("हाँ जी?", { enabled: true });
        const h = {};
        cmd = String(await listenOnDevice({ lang: "hi-IN", handle: h }) || "").trim();
      }
      if (cmd && state.onCommand) await state.onCommand(cmd);
    } finally { resumeWake(); }
    return;
  }
  if (state.on) setTimeout(loop, 300);
}
