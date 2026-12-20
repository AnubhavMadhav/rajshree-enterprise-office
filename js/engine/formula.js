// Small spreadsheet formula evaluator.
// Supports what Rajshree's sheets use: numbers, cell refs (A1, $A$1, Sheet!A1, 'My Sheet'!A1),
// ranges, + - * / ^ %, unary +/-, parentheses, & (text join), comparisons,
// and SUM, PRODUCT, ROUND, ROUNDUP, ROUNDDOWN, MIN, MAX, ABS, AVERAGE, IF, COUNT, INT.

export function colToNum(col) {
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}
export function numToCol(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
export function parseAddr(a) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a);
  if (!m) throw new Error("Bad cell address " + a);
  return { col: colToNum(m[1]), row: parseInt(m[2], 10) };
}

// ---------------------------------------------------------------- tokenizer
function tokenize(src) {
  const t = [];
  let i = 0;
  const s = src;
  while (i < s.length) {
    const c = s[i];
    if (c === " " || c === "\t" || c === "\n") { i++; continue; }
    if (c === '"') {
      let j = i + 1, out = "";
      while (j < s.length) {
        if (s[j] === '"' && s[j + 1] === '"') { out += '"'; j += 2; continue; }
        if (s[j] === '"') break;
        out += s[j++];
      }
      t.push({ k: "str", v: out }); i = j + 1; continue;
    }
    // sheet-qualified reference: 'Sheet name'!A1 or Sheet!A1 (optionally :B2)
    let m = /^('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_. ]*?)!(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/.exec(s.slice(i));
    if (m && (m[1].startsWith("'") || /^[A-Za-z_][A-Za-z0-9_.]*$/.test(m[1]))) {
      let sheet = m[1];
      if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
      t.push({ k: "ref", sheet, a: m[2], b: m[3] || null }); i += m[0].length; continue;
    }
    m = /^(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![A-Za-z0-9(])/.exec(s.slice(i));
    if (m) { t.push({ k: "ref", sheet: null, a: m[1], b: m[2] || null }); i += m[0].length; continue; }
    m = /^\d+(\.\d+)?([eE][+-]?\d+)?|^\.\d+/.exec(s.slice(i));
    if (m) { t.push({ k: "num", v: parseFloat(m[0]) }); i += m[0].length; continue; }
    m = /^[A-Za-z_][A-Za-z0-9_.]*(?=\s*\()/.exec(s.slice(i));
    if (m) { t.push({ k: "fn", v: m[0].toUpperCase() }); i += m[0].length; continue; }
    m = /^(TRUE|FALSE)\b/i.exec(s.slice(i));
    if (m) { t.push({ k: "bool", v: m[0].toUpperCase() === "TRUE" }); i += m[0].length; continue; }
    m = /^(<=|>=|<>|[-+*/^%&(),=<>])/.exec(s.slice(i));
    if (m) { t.push({ k: "op", v: m[0] }); i += m[0].length; continue; }
    throw new Error("Cannot read formula near: " + s.slice(i, i + 12));
  }
  return t;
}

// ---------------------------------------------------------------- parser (precedence climbing)
function parse(tokens) {
  let p = 0;
  const peek = () => tokens[p];
  const next = () => tokens[p++];
  const isOp = (v) => peek() && peek().k === "op" && peek().v === v;

  function primary() {
    const tk = next();
    if (!tk) throw new Error("Formula ended early");
    if (tk.k === "num") return { t: "num", v: tk.v };
    if (tk.k === "str") return { t: "str", v: tk.v };
    if (tk.k === "bool") return { t: "bool", v: tk.v };
    if (tk.k === "ref") return { t: "ref", sheet: tk.sheet, a: tk.a, b: tk.b };
    if (tk.k === "fn") {
      if (!(next().v === "(")) throw new Error("Expected (");
      const args = [];
      if (!isOp(")")) {
        args.push(expr(0));
        while (isOp(",")) { next(); args.push(expr(0)); }
      }
      const close = next();
      if (!close || close.v !== ")") throw new Error("Expected )");
      return { t: "fn", name: tk.v, args };
    }
    if (tk.k === "op" && tk.v === "(") { const e = expr(0); next(); return e; }
    if (tk.k === "op" && (tk.v === "-" || tk.v === "+")) return { t: "neg", sign: tk.v, e: unaryOperand() };
    throw new Error("Unexpected " + JSON.stringify(tk));
  }
  function unaryOperand() {
    let e = primary();
    while (isOp("%")) { next(); e = { t: "pct", e }; }
    return e;
  }
  const PREC = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };
  function expr(minPrec) {
    let left = unaryOperand();
    for (;;) {
      const tk = peek();
      if (!tk || tk.k !== "op" || !(tk.v in PREC) || PREC[tk.v] < minPrec) break;
      next();
      const prec = PREC[tk.v];
      const right = expr(tk.v === "^" ? prec : prec + 1);
      left = { t: "bin", op: tk.v, l: left, r: right };
    }
    return left;
  }
  const e = expr(0);
  if (p !== tokens.length) throw new Error("Extra text in formula");
  return e;
}

const astCache = new Map();
export function parseFormula(f) {
  const src = f.startsWith("=") ? f.slice(1) : f;
  let ast = astCache.get(src);
  if (!ast) { ast = parse(tokenize(src)); astCache.set(src, ast); }
  return ast;
}

// ---------------------------------------------------------------- evaluation
const toNum = (v) => {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (v instanceof Date) return v.getTime() / 86400000 + 25569;
  const n = parseFloat(String(v).replace(/,/g, ""));
  return isNaN(n) ? 0 : n;
};
const flat = (vals) => vals.flat(Infinity);
const numsOf = (vals) => flat(vals).filter((v) => typeof v === "number");

function excelRound(x, d) {
  const f = Math.pow(10, d);
  const y = Math.abs(x) * f;
  const r = Math.round(y + 1e-9 * Math.max(1, y)); // half away from zero, tolerant of float noise
  return (Math.sign(x) * r) / f;
}

const FN = {
  SUM: (a) => numsOf(a).reduce((s, x) => s + x, 0),
  PRODUCT: (a) => { const n = numsOf(a); return n.length ? n.reduce((s, x) => s * x, 1) : 0; },
  ROUND: ([x, d]) => excelRound(toNum(x), toNum(d)),
  ROUNDUP: ([x, d]) => { const f = 10 ** toNum(d), v = toNum(x); return Math.sign(v) * Math.ceil(Math.abs(v) * f - 1e-9) / f; },
  ROUNDDOWN: ([x, d]) => { const f = 10 ** toNum(d), v = toNum(x); return Math.sign(v) * Math.floor(Math.abs(v) * f + 1e-9) / f; },
  INT: ([x]) => Math.floor(toNum(x)),
  ABS: ([x]) => Math.abs(toNum(x)),
  MIN: (a) => { const n = numsOf(a); return n.length ? Math.min(...n) : 0; },
  MAX: (a) => { const n = numsOf(a); return n.length ? Math.max(...n) : 0; },
  AVERAGE: (a) => { const n = numsOf(a); return n.length ? n.reduce((s, x) => s + x, 0) / n.length : 0; },
  COUNT: (a) => numsOf(a).length,
};

// getCell(sheetName, row, col) -> value (number|string|boolean|null); evaluates nested formulas itself.
export function evaluate(formula, ctx) {
  const ast = parseFormula(formula);
  return ev(ast, ctx);
}

function rangeVals(node, ctx) {
  const sheet = node.sheet || ctx.sheet;
  const a = parseAddr(node.a);
  if (!node.b) return ctx.getCell(sheet, a.row, a.col);
  const b = parseAddr(node.b);
  const out = [];
  for (let r = Math.min(a.row, b.row); r <= Math.max(a.row, b.row); r++)
    for (let c = Math.min(a.col, b.col); c <= Math.max(a.col, b.col); c++) out.push(ctx.getCell(sheet, r, c));
  return out;
}

function ev(n, ctx) {
  switch (n.t) {
    case "num": case "str": case "bool": return n.v;
    case "ref": return rangeVals(n, ctx);
    case "neg": { const v = toNum(scalar(ev(n.e, ctx))); return n.sign === "-" ? -v : v; }
    case "pct": return toNum(scalar(ev(n.e, ctx))) / 100;
    case "fn": {
      if (n.name === "IF") {
        const c = scalar(ev(n.args[0], ctx));
        const truthy = typeof c === "string" ? c !== "" : toNum(c) !== 0;
        return truthy ? scalar(ev(n.args[1], ctx)) : (n.args[2] ? scalar(ev(n.args[2], ctx)) : false);
      }
      const f = FN[n.name];
      if (!f) throw new Error("Function not supported: " + n.name);
      const args = n.args.map((a) => {
        const v = ev(a, ctx);
        // values typed directly (not from ranges) count as numbers even when text-like
        return a.t === "ref" ? v : (Array.isArray(v) ? v : toNum(v));
      });
      return f(args);
    }
    case "bin": {
      const l = scalar(ev(n.l, ctx)), r = scalar(ev(n.r, ctx));
      switch (n.op) {
        case "+": return toNum(l) + toNum(r);
        case "-": return toNum(l) - toNum(r);
        case "*": return toNum(l) * toNum(r);
        case "/": { const d = toNum(r); if (d === 0) return { error: "#DIV/0!" }; return toNum(l) / d; }
        case "^": return Math.pow(toNum(l), toNum(r));
        case "&": return String(l ?? "") + String(r ?? "");
        case "=": return l == r;
        case "<>": return l != r;
        case "<": return toNum(l) < toNum(r);
        case ">": return toNum(l) > toNum(r);
        case "<=": return toNum(l) <= toNum(r);
        case ">=": return toNum(l) >= toNum(r);
      }
    }
  }
  throw new Error("Cannot evaluate node " + n.t);
}
function scalar(v) { return Array.isArray(v) ? v[0] : v; }

// Rewrite references in a formula: fn(sheet, addr) -> newAddr|null (null = leave)
export function mapRefs(formula, fn) {
  const src = formula.startsWith("=") ? formula.slice(1) : formula;
  const toks = tokenize(src);
  let out = "";
  for (const tk of toks) {
    if (tk.k === "ref") {
      const pre = tk.sheet ? (/[^A-Za-z0-9_.]/.test(tk.sheet) ? `'${tk.sheet.replace(/'/g, "''")}'!` : tk.sheet + "!") : "";
      const a = fn(tk.sheet, tk.a) || tk.a;
      const b = tk.b ? (fn(tk.sheet, tk.b) || tk.b) : null;
      out += pre + a + (b ? ":" + b : "");
    } else if (tk.k === "num") out += String(tk.v);
    else if (tk.k === "str") out += '"' + tk.v.replace(/"/g, '""') + '"';
    else if (tk.k === "bool") out += tk.v ? "TRUE" : "FALSE";
    else out += tk.v;
  }
  return "=" + out;
}
