/*
 * NIF Interim Filler – safe XLSX patcher.
 *
 * Opens the .xlsx (a zip of XML files) with JSZip and edits ONLY the cells it is
 * told to, inside ONLY the target worksheet XML. Every other part of the file
 * (other sheets, styles, colours, merged cells, filters, shared strings…) is kept
 * byte-for-byte. A cell that already has a value or a formula is never touched.
 *
 * deps = { JSZip, DOMParser, XMLSerializer }  (browser globals or Node packages)
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.NIFXlsx = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const XML_NS = 'http://www.w3.org/XML/1998/namespace';
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  // ---------- refs ----------
  function colToNum(col) {
    let n = 0;
    for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function numToCol(n) {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function splitRef(ref) {
    const m = /^([A-Z]+)(\d+)$/i.exec(ref);
    if (!m) throw new Error('Bad cell reference: ' + ref);
    return { col: m[1].toUpperCase(), row: +m[2] };
  }

  // ---------- DOM helpers (work for both browser DOM and xmldom) ----------
  function local(el) { return el.localName || String(el.nodeName).split(':').pop(); }
  function kids(el, name) {
    const out = [];
    for (let n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && (!name || local(n) === name)) out.push(n);
    return out;
  }
  function kid(el, name) {
    for (let n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && local(n) === name) return n;
    return null;
  }
  function text(el) { return el ? (el.textContent || '') : ''; }
  function findFirst(el, name) {
    if (local(el) === name) return el;
    for (const k of kids(el)) { const r = findFirst(k, name); if (r) return r; }
    return null;
  }
  /** text of an <si> / <is>: plain <t> plus rich-text runs, ignoring phonetic <rPh> */
  function stringItemText(el) {
    let s = '';
    for (const k of kids(el)) {
      if (local(k) === 't') s += text(k);
      else if (local(k) === 'r') s += text(kid(k, 't'));
    }
    return s;
  }
  function isBlankValue(v) {
    return v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
  }

  function resolveTarget(target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = ('xl/' + target).split('/');
    const out = [];
    for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); }
    return out.join('/');
  }

  // ---------- Sheet ----------
  class Sheet {
    constructor(doc, sharedStrings, deps, originalXml) {
      this.doc = doc;
      this.deps = deps;
      this.ss = sharedStrings;
      this.originalXml = originalXml;
      this.dirty = false;
      const ws = doc.documentElement;
      this.prefix = ws.prefix || '';
      this.sheetData = findFirst(ws, 'sheetData');
      if (!this.sheetData) throw new Error('Worksheet has no <sheetData>');
      this.rows = new Map(); // rowNum → { el, cells: Map(col → el) }
      for (const rEl of kids(this.sheetData, 'row')) {
        const r = +rEl.getAttribute('r');
        const cells = new Map();
        for (const cEl of kids(rEl, 'c')) {
          const ref = cEl.getAttribute('r');
          if (ref) cells.set(splitRef(ref).col, cEl);
        }
        this.rows.set(r, { el: rEl, cells });
      }
    }

    _cell(row, col) {
      const r = this.rows.get(row);
      return r ? r.cells.get(col) || null : null;
    }

    _value(cEl) {
      if (!cEl) return null;
      const t = cEl.getAttribute('t') || 'n';
      if (t === 'inlineStr') { const is = kid(cEl, 'is'); return is ? stringItemText(is) : null; }
      const vEl = kid(cEl, 'v');
      if (!vEl) return null;
      const v = text(vEl);
      switch (t) {
        case 's': { const s = this.ss[parseInt(v, 10)]; return s === undefined ? null : s; }
        case 'b': return v === '1';
        case 'str': case 'e': case 'd': return v;
        default: { if (v === '') return null; const n = Number(v); return isNaN(n) ? v : n; }
      }
    }

    get(row, col) { return this._value(this._cell(row, col)); }
    hasFormula(row, col) { const c = this._cell(row, col); return !!(c && kid(c, 'f')); }
    isEmpty(row, col) { return !this.hasFormula(row, col) && isBlankValue(this.get(row, col)); }
    rowNumbers() { return [...this.rows.keys()].sort((a, b) => a - b); }
    row(r) {
      const out = {};
      const R = this.rows.get(r);
      if (!R) return out;
      for (const [col, el] of R.cells) { const v = this._value(el); if (v !== null && v !== undefined) out[col] = v; }
      return out;
    }

    _el(name) {
      return this.doc.createElementNS(NS, this.prefix ? this.prefix + ':' + name : name);
    }

    _ensureRow(r) {
      let R = this.rows.get(r);
      if (R) return R;
      const el = this._el('row');
      el.setAttribute('r', String(r));
      const after = this.rowNumbers().find(n => n > r);
      this.sheetData.insertBefore(el, after !== undefined ? this.rows.get(after).el : null);
      R = { el, cells: new Map() };
      this.rows.set(r, R);
      return R;
    }

    _ensureCell(R, row, col) {
      let c = R.cells.get(col);
      if (c) return c;
      c = this._el('c');
      c.setAttribute('r', col + row);
      const n = colToNum(col);
      let before = null;
      for (const [k, el] of R.cells) {
        if (colToNum(k) > n && (!before || colToNum(k) < colToNum(splitRef(before.getAttribute('r')).col))) before = el;
      }
      R.el.insertBefore(c, before);
      R.cells.set(col, c);
      return c;
    }

    /** Writes one value. Returns false (and changes nothing) if the cell is not empty. */
    write(row, col, value, type) {
      if (!this.isEmpty(row, col)) return false;
      const R = this._ensureRow(row);
      const c = this._ensureCell(R, row, col);
      for (const k of kids(c)) if (['v', 'is'].includes(local(k))) c.removeChild(k);
      if (type === 'number') {
        if (typeof value !== 'number' || !isFinite(value)) throw new Error(`Not a number for ${col}${row}: ${value}`);
        if (c.getAttribute('t')) c.removeAttribute('t');
        const v = this._el('v');
        v.appendChild(this.doc.createTextNode(String(value)));
        c.appendChild(v);
      } else {
        c.setAttribute('t', 'inlineStr');
        const is = this._el('is');
        const t = this._el('t');
        t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
        t.appendChild(this.doc.createTextNode(String(value)));
        is.appendChild(t);
        c.appendChild(is);
      }
      this.dirty = true;
      return true;
    }

    serialize() {
      if (!this.dirty) return this.originalXml;
      const s = new this.deps.XMLSerializer().serializeToString(this.doc);
      return XML_DECL + s.replace(/^\s*<\?xml[^?]*\?>\s*/, '');
    }
  }

  // ---------- Workbook ----------
  class Workbook {
    constructor(zip, deps, sheetNames, sheetPaths, ssPath) {
      this.zip = zip;
      this.deps = deps;
      this.sheetNames = sheetNames;
      this.sheetPaths = sheetPaths;
      this.ssPath = ssPath;
      this._ss = null;
      this._sheets = new Map();
    }

    _parse(xml) {
      return new this.deps.DOMParser().parseFromString(xml, 'application/xml');
    }

    async _sharedStrings() {
      if (this._ss) return this._ss;
      this._ss = [];
      if (this.ssPath && this.zip.file(this.ssPath)) {
        const doc = this._parse(await this.zip.file(this.ssPath).async('string'));
        for (const si of kids(doc.documentElement, 'si')) this._ss.push(stringItemText(si));
      }
      return this._ss;
    }

    async readSheet(name) {
      if (this._sheets.has(name)) return this._sheets.get(name);
      const path = this.sheetPaths[name];
      if (!path) throw new Error(`Sheet "${name}" not found in workbook`);
      const xml = await this.zip.file(path).async('string');
      const sheet = new Sheet(this._parse(xml), await this._sharedStrings(), this.deps, xml);
      this._sheets.set(name, sheet);
      return sheet;
    }

    /** writes: [{row, col, value, type: 'string'|'number'}] → { written, refused: [...] } */
    async applyWrites(name, writes) {
      const sheet = await this.readSheet(name);
      let written = 0;
      const refused = [];
      for (const w of writes) {
        if (sheet.write(w.row, w.col, w.value, w.type)) written++;
        else refused.push({ ...w, existing: sheet.get(w.row, w.col) });
      }
      return { written, refused };
    }

    async save() {
      for (const [name, sheet] of this._sheets) {
        if (sheet.dirty) this.zip.file(this.sheetPaths[name], sheet.serialize());
      }
      return this.zip.generateAsync({
        type: 'uint8array',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 },
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
    }
  }

  async function loadWorkbook(bytes, deps) {
    const zip = await deps.JSZip.loadAsync(bytes);
    const wbFile = zip.file('xl/workbook.xml');
    if (!wbFile) throw new Error('Not a valid .xlsx file (xl/workbook.xml missing). Old .xls files must be saved as .xlsx first.');
    const P = xml => new deps.DOMParser().parseFromString(xml, 'application/xml');
    const wbDoc = P(await wbFile.async('string'));
    const relsDoc = P(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
    const rels = {};
    let ssPath = null;
    for (const r of kids(relsDoc.documentElement, 'Relationship')) {
      rels[r.getAttribute('Id')] = resolveTarget(r.getAttribute('Target'));
      if (/\/sharedStrings$/.test(r.getAttribute('Type'))) ssPath = resolveTarget(r.getAttribute('Target'));
    }
    const sheetsEl = findFirst(wbDoc.documentElement, 'sheets');
    const sheetNames = [], sheetPaths = {};
    for (const s of kids(sheetsEl, 'sheet')) {
      let rid = null;
      for (let i = 0; i < s.attributes.length; i++) {
        const a = s.attributes[i];
        if (a.localName === 'id' || /:id$/.test(a.name)) rid = a.value;
      }
      const name = s.getAttribute('name');
      sheetNames.push(name);
      sheetPaths[name] = rels[rid];
    }
    return new Workbook(zip, deps, sheetNames, sheetPaths, ssPath);
  }

  // ---------- separate "new students" workbook ----------
  const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  function relsPathOf(part) { const i = part.lastIndexOf('/'); return part.slice(0, i + 1) + '_rels/' + part.slice(i + 1) + '.rels'; }
  function resolveFrom(part, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = part.split('/').slice(0, -1).concat(target.split('/'));
    const out = [];
    for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.' && p !== '') out.push(p); }
    return out.join('/');
  }
  function refsSheet(textValue, name) {
    const q = "'" + name.replace(/'/g, "''") + "'!";
    if (textValue.includes(q)) return true;
    const esc = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp('(^|[^A-Za-z0-9_.\'])' + esc + '!').test(textValue);
  }
  function rowOfRef(ref) { const m = /(\d+)$/.exec(ref); return m ? +m[1] : 0; }
  function rangeRows(sqref) { return String(sqref).split(/[: ]/).map(rowOfRef); }

  /**
   * Builds a NEW workbook (the input bytes are not changed) that holds only `sheetName`:
   * rows 1..headerRow exactly as they are, every older data row removed, then `rows` written from
   * headerRow+1. Each new cell gets the most common style of its column among `styleRows`.
   * rows: [{ col: { value, type: 'number'|'string' } }]
   */
  async function buildNewStudentsWorkbook(bytes, deps, { sheetName, headerRow, styleRows, rows }) {
    const zip = await deps.JSZip.loadAsync(bytes);
    const P = xml => new deps.DOMParser().parseFromString(xml, 'application/xml');
    const S = doc => XML_DECL + new deps.XMLSerializer().serializeToString(doc).replace(/^\s*<\?xml[^?]*\?>\s*/, '');
    const wbDoc = P(await zip.file('xl/workbook.xml').async('string'));
    const relsDoc = P(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
    const relById = {};
    for (const r of kids(relsDoc.documentElement, 'Relationship')) relById[r.getAttribute('Id')] = r;
    const ridOf = el => { for (let i = 0; i < el.attributes.length; i++) { const a = el.attributes[i]; if (a.localName === 'id' || /:id$/.test(a.name)) return a.value; } return null; };

    const sheetsEl = findFirst(wbDoc.documentElement, 'sheets');
    const sheetEls = kids(sheetsEl, 'sheet');
    const keepIdx = sheetEls.findIndex(e => e.getAttribute('name') === sheetName);
    if (keepIdx < 0) throw new Error(`Sheet "${sheetName}" not found in workbook`);
    const keepEl = sheetEls[keepIdx];
    const keepPath = resolveTarget(relById[ridOf(keepEl)].getAttribute('Target'));
    const deleted = new Set();
    const removedNames = [];

    // 1) the kept sheet
    const doc = P(await zip.file(keepPath).async('string'));
    const ws = doc.documentElement;
    const prefix = ws.prefix || '';
    const mk = name => doc.createElementNS(NS, prefix ? prefix + ':' + name : name);
    const sheetData = findFirst(ws, 'sheetData');
    const styleCount = {}; // col → { s: count }
    let rowAttrs = null;
    const wanted = new Set(styleRows || []);
    let maxCol = 0;
    for (const rEl of kids(sheetData, 'row')) {
      const r = +rEl.getAttribute('r');
      if (wanted.has(r)) {
        if (!rowAttrs) rowAttrs = ['ht', 'customHeight', 's', 'customFormat'].filter(a => rEl.hasAttribute(a)).map(a => [a, rEl.getAttribute(a)]);
        for (const cEl of kids(rEl, 'c')) {
          const col = splitRef(cEl.getAttribute('r')).col;
          const s = cEl.getAttribute('s') || '0';
          styleCount[col] = styleCount[col] || {};
          styleCount[col][s] = (styleCount[col][s] || 0) + 1;
        }
      }
      if (r > headerRow) sheetData.removeChild(rEl);
      else for (const cEl of kids(rEl, 'c')) maxCol = Math.max(maxCol, colToNum(splitRef(cEl.getAttribute('r')).col));
    }
    const styleOf = {};
    for (const [col, counts] of Object.entries(styleCount)) {
      styleOf[col] = Object.entries(counts).sort((a, b) => b[1] - a[1] || colToNum(a[0]) - colToNum(b[0]))[0][0];
    }
    rows.forEach((cells, i) => {
      const r = headerRow + 1 + i;
      const rEl = mk('row');
      rEl.setAttribute('r', String(r));
      for (const [a, v] of rowAttrs || []) rEl.setAttribute(a, v);
      const cols = [...new Set(Object.keys(styleOf).concat(Object.keys(cells)))].sort((a, b) => colToNum(a) - colToNum(b));
      for (const col of cols) {
        const cell = cells[col];
        const hasValue = cell && !isBlankValue(cell.value);
        if (!hasValue && !styleOf[col]) continue;
        const c = mk('c');
        c.setAttribute('r', col + r);
        if (styleOf[col] && styleOf[col] !== '0') c.setAttribute('s', styleOf[col]);
        if (hasValue) {
          if (cell.type === 'number') {
            if (typeof cell.value !== 'number' || !isFinite(cell.value)) throw new Error(`Not a number for ${col}${r}: ${cell.value}`);
            const v = mk('v'); v.appendChild(doc.createTextNode(String(cell.value))); c.appendChild(v);
          } else {
            c.setAttribute('t', 'inlineStr');
            const is = mk('is'), t = mk('t');
            t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
            t.appendChild(doc.createTextNode(String(cell.value)));
            is.appendChild(t); c.appendChild(is);
          }
          maxCol = Math.max(maxCol, colToNum(col));
        }
        rEl.appendChild(c);
      }
      sheetData.appendChild(rEl);
    });
    const lastRow = headerRow + rows.length;
    const dim = kid(ws, 'dimension');
    if (dim) dim.setAttribute('ref', 'A1:' + numToCol(Math.max(maxCol, 1)) + lastRow);
    const af = kid(ws, 'autoFilter');
    if (af && af.getAttribute('ref')) af.setAttribute('ref', af.getAttribute('ref').replace(/\d+$/, String(lastRow)));
    for (const listName of ['mergeCells', 'hyperlinks']) {
      const list = kid(ws, listName);
      if (!list) continue;
      for (const item of kids(list)) if (rangeRows(item.getAttribute('ref')).some(n => n > headerRow)) list.removeChild(item);
      if (!kids(list).length) ws.removeChild(list);
      else if (list.hasAttribute('count')) list.setAttribute('count', String(kids(list).length));
    }
    zip.file(keepPath, S(doc));

    // 2) workbook.xml: only the kept sheet
    sheetEls.forEach((e, i) => {
      if (i === keepIdx) return;
      removedNames.push(e.getAttribute('name'));
      const rel = relById[ridOf(e)];
      if (rel) { deleted.add(resolveTarget(rel.getAttribute('Target'))); relsDoc.documentElement.removeChild(rel); }
      sheetsEl.removeChild(e);
    });
    if (keepEl.hasAttribute('state')) keepEl.removeAttribute('state');
    const view = findFirst(wbDoc.documentElement, 'workbookView');
    if (view) { view.setAttribute('activeTab', '0'); if (view.hasAttribute('firstSheet')) view.removeAttribute('firstSheet'); }
    const names = findFirst(wbDoc.documentElement, 'definedNames');
    if (names) {
      for (const dn of kids(names, 'definedName')) {
        const t = text(dn);
        if (dn.hasAttribute('localSheetId')) {
          if (+dn.getAttribute('localSheetId') !== keepIdx) { names.removeChild(dn); continue; }
          dn.setAttribute('localSheetId', '0');
        }
        if (removedNames.some(n => refsSheet(t, n))) { names.removeChild(dn); continue; }
        if (dn.getAttribute('name') === '_xlnm._FilterDatabase') {
          while (dn.firstChild) dn.removeChild(dn.firstChild);
          dn.appendChild(wbDoc.createTextNode(t.replace(/\d+$/, String(Math.max(lastRow, headerRow)))));
        }
      }
      if (!kids(names).length) names.parentNode.removeChild(names);
    }
    // calc chain describes the old sheets' formulas → drop it (Excel rebuilds it)
    for (const r of kids(relsDoc.documentElement, 'Relationship')) {
      if (/\/calcChain$/.test(r.getAttribute('Type'))) { deleted.add(resolveTarget(r.getAttribute('Target'))); relsDoc.documentElement.removeChild(r); }
    }
    zip.file('xl/workbook.xml', S(wbDoc));
    zip.file('xl/_rels/workbook.xml.rels', S(relsDoc));

    // 3) parts only the removed sheets used (drawings, comments …), followed through their .rels
    const keepRefs = new Set();
    const keepRels = zip.file(relsPathOf(keepPath));
    if (keepRels) for (const r of kids(P(await keepRels.async('string')).documentElement, 'Relationship')) {
      if (r.getAttribute('TargetMode') !== 'External') keepRefs.add(resolveFrom(keepPath, r.getAttribute('Target')));
    }
    const queue = [...deleted];
    while (queue.length) {
      const part = queue.shift();
      const rp = relsPathOf(part);
      const rf = zip.file(rp);
      if (rf) {
        for (const r of kids(P(await rf.async('string')).documentElement, 'Relationship')) {
          if (r.getAttribute('TargetMode') === 'External') continue;
          const t = resolveFrom(part, r.getAttribute('Target'));
          if (!deleted.has(t) && !keepRefs.has(t) && !/^xl\/(styles|sharedStrings|theme\/|workbook)/.test(t)) { deleted.add(t); queue.push(t); }
        }
        deleted.add(rp);
      }
    }
    // app.xml lists the old sheet names → drop it (optional part)
    const rootRels = zip.file('_rels/.rels');
    if (rootRels) {
      const rd = P(await rootRels.async('string'));
      for (const r of kids(rd.documentElement, 'Relationship')) {
        if (/\/extended-properties$/.test(r.getAttribute('Type'))) { deleted.add(resolveTarget('/' + r.getAttribute('Target').replace(/^\//, ''))); rd.documentElement.removeChild(r); }
      }
      zip.file('_rels/.rels', S(rd));
    }
    for (const part of deleted) if (zip.file(part)) zip.remove(part);
    const ctFile = zip.file('[Content_Types].xml');
    if (ctFile) {
      const cd = P(await ctFile.async('string'));
      for (const o of kids(cd.documentElement, 'Override')) {
        if (deleted.has(String(o.getAttribute('PartName')).replace(/^\//, ''))) cd.documentElement.removeChild(o);
      }
      zip.file('[Content_Types].xml', S(cd));
    }
    void REL_NS;
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 },
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  return { loadWorkbook, buildNewStudentsWorkbook, colToNum, numToCol, splitRef, NS };
});
