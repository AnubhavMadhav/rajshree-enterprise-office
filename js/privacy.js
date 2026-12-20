// Privacy layer: runs only on the phone.
// Before any text goes to the AI, people's names are replaced by short codes (E1, E2 … / P1 …)
// and long numbers (UAN / bank / ESI) are removed. The codes are turned back into people here.

// ---------------------------------------------------------------- Devanagari -> Roman (approximate)
const CONS = {
  "क": "k", "ख": "kh", "ग": "g", "घ": "gh", "ङ": "n", "च": "ch", "छ": "chh", "ज": "j", "झ": "jh", "ञ": "n",
  "ट": "t", "ठ": "th", "ड": "d", "ढ": "dh", "ण": "n", "त": "t", "थ": "th", "द": "d", "ध": "dh", "न": "n",
  "प": "p", "फ": "ph", "ब": "b", "भ": "bh", "म": "m", "य": "y", "र": "r", "ल": "l", "व": "v", "श": "sh",
  "ष": "sh", "स": "s", "ह": "h", "ळ": "l",
};
const NUKTA = { "क": "q", "ख": "kh", "ग": "g", "ज": "z", "फ": "f", "ड": "r", "ढ": "rh" };
const VOW = { "अ": "a", "आ": "aa", "इ": "i", "ई": "ee", "उ": "u", "ऊ": "oo", "ए": "e", "ऐ": "ai", "ओ": "o", "औ": "au", "ऋ": "ri", "ऑ": "o" };
const MATRA = { "ा": "aa", "ि": "i", "ी": "ee", "ु": "u", "ू": "oo", "े": "e", "ै": "ai", "ो": "o", "ौ": "au", "ृ": "ri", "ॉ": "o" };
const DIGIT = { "०": "0", "१": "1", "२": "2", "३": "3", "४": "4", "५": "5", "६": "6", "७": "7", "८": "8", "९": "9" };

export function hasDevanagari(s) { return /[\u0900-\u097F]/.test(s); }

export function toRoman(text) {
  let out = "";
  const ch = [...String(text)];
  for (let i = 0; i < ch.length; i++) {
    const c = ch[i];
    if (CONS[c]) {
      let base = CONS[c];
      if (ch[i + 1] === "\u093C") { base = NUKTA[c] || base; i++; }
      const nx = ch[i + 1];
      if (nx === "\u094D") { out += base; i++; continue; }          // virama: no vowel
      if (MATRA[nx]) { out += base + MATRA[nx]; i++; continue; }
      // inherent "a" — dropped at the end of a word (schwa deletion)
      const after = ch[i + 1];
      const endOfWord = !after || !/[\u0900-\u097F]/.test(after) || after === "\u0902" && !/[\u0900-\u097F]/.test(ch[i + 2] || "");
      out += endOfWord ? base : base + "a";
      continue;
    }
    if (VOW[c]) { out += VOW[c]; continue; }
    if (c === "\u0902" || c === "\u0901") { out += "n"; continue; }   // anusvara / chandrabindu
    if (c === "\u0903") { out += "h"; continue; }
    if (DIGIT[c]) { out += DIGIT[c]; continue; }
    if (c === "\u093C" || c === "\u094D") continue;
    if (c === "।") { out += "."; continue; }
    out += c;
  }
  return out;
}

// ---------------------------------------------------------------- fuzzy name matching
// "shape" of a word that survives different spellings: Ramesh / Rames / रमेश -> same
export function normWord(w) {
  let s = String(w).toLowerCase().replace(/[^a-z]/g, "");
  s = s.replace(/chh/g, "ch").replace(/ph/g, "f").replace(/kh/g, "k").replace(/gh/g, "g").replace(/bh/g, "b")
    .replace(/dh/g, "d").replace(/th/g, "t").replace(/jh/g, "j").replace(/sh/g, "s").replace(/w/g, "v").replace(/z/g, "j")
    .replace(/q/g, "k").replace(/ck/g, "k").replace(/c(?!h)/g, "k");
  s = s.replace(/ee/g, "i").replace(/oo/g, "u").replace(/aa/g, "a").replace(/au/g, "o").replace(/ou/g, "u").replace(/ai/g, "e").replace(/y$/, "i");
  s = s.replace(/(.)\1+/g, "$1");
  return s;
}
function skeleton(n) { return n ? n[0] + n.slice(1).replace(/[aeiou]/g, "") : ""; }
function lev(a, b) {
  const m = a.length, n = b.length;
  if (!m) return n; if (!n) return m;
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const cur = [i];
    for (let j = 1; j <= n; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[n];
}
export function sameName(heard, known) {
  const a = normWord(heard), b = normWord(known);
  if (!a || !b) return false;
  if (a === b) return true;
  const sa = skeleton(a), sb = skeleton(b);
  const L = Math.max(a.length, b.length);
  const sim = 1 - lev(a, b) / L;
  if (sb.length < 3) return false;
  const skelOk = sb.length >= 4 ? lev(sa, sb) <= 1 : sa === sb;
  return skelOk && sim >= 0.7;
}

// words that are never names even if they look close (common Hinglish)
const STOP = new Set(["ka", "ke", "ki", "ko", "se", "me", "mein", "hai", "din", "aur", "sab", "sabke", "sabka", "sabki", "isko", "usko", "kal", "aaj", "karo", "kar", "do", "tak", "liye", "wala", "wale", "naam", "rupaye", "rupees", "advance", "payment", "date", "tarikh", "tareekh"]);
const COMMON_SURNAMES = new Set(["khan", "kumar", "singh", "kumari", "devi", "bhai", "ben"].map((w) => normWord(w)));

// people: [{alias:"E1", names:["Ramesh Kumar","Ramesh Babu Kumar"]}]
export function maskNames(text, people) {
  const roman = hasDevanagari(text) ? toRoman(text) : String(text);
  // remove long numbers (UAN, bank, ESI, phone) — never needed by the AI
  let masked = roman.replace(/\d[\d\s-]{9,}\d/g, (m) => (m.replace(/\D/g, "").length >= 11 ? "[number hataya]" : m));
  const tokens = masked.split(/(\s+|[,.;:!?।"'()]+)/);
  const words = []; // indexes of word tokens
  tokens.forEach((t, i) => { if (t && /[A-Za-z]/.test(t) && !/^\s+$/.test(t)) words.push(i); });
  const variants = people.map((p) => ({ alias: p.alias, seqs: uniq(p.names.flatMap((n) => {
    const w = String(n).split(/\s+/).filter(Boolean);
    const out = [w];
    if (w.length >= 2) out.push(w.slice(0, 2));
    if (w.length >= 3) out.push([w[0], w[w.length - 1]]);
    out.push([w[0]]);
    return out;
  }).map((s) => s.join(" "))).map((s) => s.split(" ")) }));
  const used = new Set();
  const found = [];
  const ambiguous = [];
  for (let wi = 0; wi < words.length; wi++) {
    if (used.has(wi)) continue;
    let best = null;
    for (const len of [3, 2, 1]) {
      if (wi + len > words.length) continue;
      const win = words.slice(wi, wi + len).map((k) => tokens[k]);
      if (len === 1 && (STOP.has(win[0].toLowerCase()) || COMMON_SURNAMES.has(normWord(win[0])))) continue;
      const hits = new Set();
      for (const v of variants) for (const seq of v.seqs) {
        if (seq.length !== len) continue;
        if (len === 1 && COMMON_SURNAMES.has(normWord(seq[0]))) continue;
        if (seq.every((s, k) => sameName(win[k], s))) hits.add(v.alias);
      }
      if (hits.size) { best = { len, hits: [...hits] }; break; }
    }
    if (!best) continue;
    const start = words[wi], end = words[wi + best.len - 1];
    let rep;
    if (best.hits.length === 1) { rep = best.hits[0]; found.push(best.hits[0]); }
    else { rep = `AMBIG${ambiguous.length + 1}`; ambiguous.push({ code: rep, aliases: best.hits, heard: tokens.slice(start, end + 1).join("") }); }
    tokens[start] = rep;
    for (let k = start + 1; k <= end; k++) tokens[k] = "";
    for (let k = 0; k < best.len; k++) used.add(wi + k);
  }
  // a lone common surname ("Khan ke 20 din") — we can't tell who; mark it so the AI asks
  for (let wi = 0; wi < words.length; wi++) {
    if (used.has(wi)) continue;
    const t = tokens[words[wi]];
    if (t && COMMON_SURNAMES.has(normWord(t))) {
      // use the name on the slip only (a register name also carries the father's name)
      const hits = people.filter((p) => String(p.names[0] || "").split(/\s+/).some((x) => normWord(x) === normWord(t))).map((p) => p.alias);
      if (hits.length) { const code = `AMBIG${ambiguous.length + 1}`; ambiguous.push({ code, aliases: uniq(hits), heard: t }); tokens[words[wi]] = code; }
    }
  }
  return { text: tokens.join("").replace(/\s{2,}/g, " ").trim(), roman, found: uniq(found), ambiguous };
}
function uniq(a) { return [...new Set(a)]; }

// Last line of defence before sending: refuse if a known name or a long number is still in the text.
export function leaks(text, people) {
  const t = " " + String(text).toLowerCase() + " ";
  if (/\d{11,}/.test(String(text).replace(/[\s-]/g, ""))) return "long number";
  for (const p of people) for (const n of p.names) {
    const first = String(n).split(/\s+/)[0];
    if (first.length >= 4 && new RegExp(`\\b${first.toLowerCase().replace(/[^a-z]/g, "")}\\b`).test(t)) return "name";
    if (n.length >= 6 && t.includes(String(n).toLowerCase())) return "name";
  }
  return null;
}
