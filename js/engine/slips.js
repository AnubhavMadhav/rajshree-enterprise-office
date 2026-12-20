// Form V wage slips as PDF (pdf-lib). Same content/layout as the October slips made by hand.
import { daysInMonth, fmtDMY, money, plainNum, cmpYmd, ymd } from "./util.js";

let PDFLib = (typeof globalThis !== "undefined" && globalThis.PDFLib) || null;
export function usePdfLib(lib) { PDFLib = lib; }

const A4 = [595.28, 841.89];

// slip data for each employee
export function slipData(model, comp, master, settings) {
  const { y, m } = model.period;
  const period = `${fmtDMY(ymd(y, m, 1))} to ${fmtDMY(ymd(y, m, daysInMonth(y, m)))}`;
  const dates = model.employees.map((e) => e.paidOn).filter(Boolean).sort(cmpYmd);
  const issue = settings.issueDate || (dates.length ? dates[dates.length - 1] : null);
  return model.employees.map((e, i) => {
    const c = comp.rows[i];
    const ms = master[e.uan] || {};
    const otherDed = c.totalDed - c.pf - c.esic;
    return {
      sl: i + 1, issue: issue ? fmtDMY(issue) : "", period,
      name: ms.slipName || e.name, father: ms.father || "", desig: e.desig || "", uan: e.uan, bank: e.bank,
      basic: e.basicRate, da: e.daRate, allow: e.allowRate, days: e.days, ot: c ? (e.otAmt || 0) : 0,
      gross: c.gross, pf: c.pf, esi: c.esic, others: otherDed > 0.005 ? otherDed : 0, net: c.net,
    };
  });
}

export async function makeSlipsPdf(slips, opts) {
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const doc = await PDFDocument.create();
  doc.setTitle(opts.title || "Wage Slips");
  doc.setAuthor(opts.establishment || "");
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  let sig = null;
  if (opts.signaturePng) {
    try { sig = await doc.embedPng(opts.signaturePng); } catch (e) { sig = null; }
  }
  const pages = [];
  for (const s of slips) {
    const page = doc.addPage(A4);
    drawSlip(page, s, { font, bold, rgb, sig, ...opts });
    pages.push(page);
  }
  return await doc.save();
}

// One PDF per employee (returns array of Uint8Array) — for the "individual PDFs" folder.
export async function makeSlipPdfs(slips, opts) {
  const out = [];
  for (const s of slips) out.push(await makeSlipsPdf([s], { ...opts, title: `Wage Slip - ${s.name}` }));
  return out;
}

function drawSlip(page, s, o) {
  const { font, bold, rgb, sig } = o;
  const black = rgb(0, 0, 0);
  const L = 72, R = 595.28 - 72, W = R - L;
  const size = 10.5;
  let y = 841.89 - 80;
  const lineH = 26;

  const box = (top, h, x1 = L, x2 = R) => {
    page.drawRectangle({ x: x1, y: top - h, width: x2 - x1, height: h, borderColor: black, borderWidth: 0.7 });
  };
  // a row = one bordered box with text runs [{t, b(bold), u(underline)}]
  const runsWidth = (runs) => runs.reduce((w, r) => w + (r.b ? bold : font).widthOfTextAtSize(r.t, size), 0);
  const drawRuns = (runs, x, baseline) => {
    for (const r of runs) {
      const f = r.b ? bold : font;
      page.drawText(r.t, { x, y: baseline, size, font: f, color: black });
      const w = f.widthOfTextAtSize(r.t, size);
      if (r.u) page.drawLine({ start: { x, y: baseline - 1.6 }, end: { x: x + w, y: baseline - 1.6 }, thickness: 0.6, color: black });
      x += w;
    }
  };
  const row = (runs, align = "left", h = lineH) => {
    box(y, h);
    const w = runsWidth(runs);
    const x = align === "center" ? L + (W - w) / 2 : align === "right" ? R - 5 - w : L + 5;
    drawRuns(runs, x, y - h + 9);
    y -= h;
  };
  // tab-stop row: segments placed at fixed x offsets
  const tabRow = (segments, h = lineH) => {
    box(y, h);
    for (const [dx, runs] of segments) drawRuns(runs, L + 5 + dx, y - h + 9);
    y -= h;
  };

  row([{ t: "FORM V", b: true }], "center");
  row([{ t: "[See rule 52]", b: true }], "center");
  row([{ t: "WAGE SLIP", b: true }], "center");
  row([{ t: `S.No. ${s.sl}`, b: true }], "center");
  row([{ t: `Date of issue: ${s.issue}` }], "right");

  // establishment block (wraps the address over two lines like the original)
  const addr = o.address || "";
  const first = [{ t: "Name of the Establishment\u2026" }, { t: o.establishment || "", b: true }, { t: "\u2026. Address\u2026" }];
  const firstW = runsWidth(first);
  const words = addr.split(" ");
  let line1 = "", rest = "";
  for (let i = 0; i < words.length; i++) {
    const cand = (line1 ? line1 + " " : "") + words[i];
    if (firstW + font.widthOfTextAtSize(cand, size) > W - 10) { rest = words.slice(i).join(" "); break; }
    line1 = cand;
  }
  const h3 = 54;
  box(y, h3);
  drawRuns([...first, { t: line1, u: true }], L + 5, y - 14);
  drawRuns([{ t: rest, u: true }, { t: "\u2026.." }], L + 5, y - 30);
  drawRuns([{ t: "Period\u2026\u2026" }, { t: s.period, u: true }, { t: "\u2026.." }], L + 5, y - 46);
  y -= h3;

  row([{ t: "1. Name of employee " }, { t: ": " + s.name, b: true }]);
  row([{ t: "2. Father\u2019s /Spouse name " }, { t: ": " + s.father, b: true }]);
  row([{ t: "3. Designation " }, { t: ": " + s.desig, b: true }]);
  row([{ t: "4. UAN" }, { t: ": " + s.uan, b: true }]);
  row([{ t: "5. Bank Account No." }, { t: ": " + s.bank, b: true }]);
  row([{ t: "6. Wage period" }, { t: ": " + s.period, b: true }]);
  tabRow([[0, [{ t: "7. Rate of wages payable:" }]], [145, [{ t: `a.) Basic ${money(s.basic)}` }]], [240, [{ t: `b.)D.A. ${money(s.da)}` }]],
    [330, [{ t: "c.) other allowances" + (s.allow > 0 ? " " + money(s.allow) : "") }]]]);
  row([{ t: `8. Total attendance/unit of work done: ${plainNum(s.days)}` }]);
  row([{ t: `9. Overtime wages: ${s.ot ? money(s.ot) : "0"}` }]);
  row([{ t: `10. Gross wages payable : ${money(s.gross)}` }]);
  tabRow([[0, [{ t: "11. Total deductions :" }]], [160, [{ t: `a.) PF ${money(s.pf)}` }]], [255, [{ t: `b). ESI ${money(s.esi)}` }]],
    [345, [{ t: "c.) Others" + (s.others ? " " + money(s.others) : "") }]]]);
  row([{ t: "12. Net wages paid: " }, { t: money(s.net), b: true }]);

  // signature block on the right
  y -= 14;
  const sx = L + W * 0.55;
  const sigH = 58;
  box(y, sigH, sx, R);
  if (sig) {
    const scale = Math.min((R - sx - 20) / sig.width, (sigH - 10) / sig.height);
    const w = sig.width * scale, h = sig.height * scale;
    page.drawImage(sig, { x: sx + (R - sx - w) / 2, y: y - sigH + (sigH - h) / 2, width: w, height: h });
  }
  y -= sigH;
  box(y, lineH, sx, R);
  const lbl = "Employer / Pay-in-charge signature";
  const lx = R - 8 - font.widthOfTextAtSize(lbl, size);
  page.drawText(o.owner || "", { x: lx, y: y - lineH + 9, size, font, color: black });
  y -= lineH;
  box(y, lineH, sx, R);
  page.drawText(lbl, { x: lx, y: y - lineH + 9, size, font, color: black });
}
