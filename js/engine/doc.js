// A document being edited: base file + model + list of changes, with undo.
import { loadWorkbook, saveWorkbook, recalc } from "./workbook.js";
import { clone } from "./util.js";
import * as wage from "./templates/wage.js";
import * as invoice from "./templates/invoice.js";
import * as material from "./templates/material.js";
import * as measurement from "./templates/measurement.js";

export const TEMPLATES = { wage, invoice, material, measurement };

export async function openDoc(type, buf, extra = {}) {
  const T = TEMPLATES[type];
  if (!T) throw new Error("Unknown template " + type);
  const model = await T.parse(buf, { fileName: extra.fileName });
  const d = new Doc(type, buf, model, extra);
  await d.refresh();
  return d;
}

export class Doc {
  constructor(type, baseBuf, model, extra = {}) {
    this.type = type;
    this.T = TEMPLATES[type];
    this.baseBuf = baseBuf;
    this.model = model;
    this.master = extra.master || {};
    this.changes = [];      // [{id,label,from,to,say,auto?}]
    this.history = [];      // model snapshots for undo
    this.wb = null; this.rc = null; this.comp = null;
  }
  snapshot() { this.history.push({ model: clone(this.model), changes: clone(this.changes) }); if (this.history.length > 60) this.history.shift(); }
  undo() { const h = this.history.pop(); if (!h) return false; this.model = h.model; this.changes = h.changes; return true; }

  // Rebuild the workbook from the original file + current model, then recalculate.
  async refresh() {
    const wb = await loadWorkbook(this.baseBuf);
    this.T.write(wb, this.model, this);
    this.rc = recalc(wb);
    this.wb = wb;
    this.comp = this.T.computed ? this.T.computed(this.model, this.rc, wb, this) : null;
    return this;
  }
  fields() { return this.T.fields(this.model, this.comp, this.master, this); }
  validate() { return this.T.validate(this.model, this.comp, this.master, this); }
  fileName() { return this.T.fileName(this.model, this); }
  record(ch) {
    // one entry per field: a later change to the same field replaces the earlier one (keeps the very first "from")
    const i = this.changes.findIndex((c) => c.id === ch.id);
    if (i >= 0) { ch.from = this.changes[i].from; this.changes.splice(i, 1); }
    if (ch.from !== ch.to) this.changes.push(ch);
  }
  async xlsx() {
    const wb = await loadWorkbook(this.baseBuf);
    this.T.write(wb, this.model, this);
    return new Uint8Array(await saveWorkbook(wb));
  }
  changedIds() { return new Set(this.changes.map((c) => c.id)); }
}
