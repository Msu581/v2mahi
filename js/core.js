/*
 * NIF Interim Filler – core (pure) logic.
 * No DOM, no file I/O: everything here is unit-testable in Node.
 * Works in the browser as window.NIFCore and in Node via require().
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.NIFCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const PROGRAMS = [
    'Bachelor of Design in Fashion Design',
    'Bachelor of Design in Interior Design',
    'Bachelor of Vocation in Fashion Design',
    'Bachelor of Vocation in Interior Design',
    'Master of Design in Fashion Design',
    'Master of Design in Interior Design',
    'Master of Vocation in Fashion Design',
    'Master of Vocation in Interior Design',
  ];

  // Source (Learner file) columns → our field names. Exact header matches only.
  const LEARNER_FIELDS = {
    email: ['CONTACT_EMAIL'],
    contactNo: ['CONTACT_NUMBER', 'CONTACT_NO', 'MOBILE', 'MOBILE_NO', 'MOBILE_NUMBER', 'PHONE', 'PHONE_NO', 'PHONE_NUMBER'],
    abcId: ['ABC_ID', 'ABCID', 'ABC_ID_NO', 'ABC_NO'],
    dob: ['DATE_OF_BIRTH', 'DOB'],
    aadhaar: ['AADHAAR', 'AADHAAR_NO', 'AADHAAR_NUMBER', 'AADHAR', 'AADHAR_NO', 'AADHAR_NUMBER'],
    gender: ['GENDER'],
  };
  const KEY_COLS = ['ENROLLMENT_NO', 'ENROLMENT_NO'];
  const KEY_FALLBACK_COLS = ['REGISTRATION_NO', 'REG_NO'];

  // NIF Interim header text (row 2) → field. Compared after normalizeHeader().
  const TARGET_HEADERS = {
    program: ['currentprogramname', 'programname', 'program'],
    regNo: ['regno', 'registrationno'],
    enrolment: ['enrolmentno', 'enrollmentno'],
    sem: ['sem', 'semester'],
    email: ['personalemailid', 'personalemail'],
    contactNo: ['contactno', 'contactnumber', 'mobileno'],
    aadhaar: ['aadhaarno', 'aadharno', 'aadhaarnumber', 'aadharnumber'],
    gender: ['gender'],
    dob: ['dob', 'dateofbirth'],
    abcId: ['abcid'],
    totCredits: ['totsemcredits', 'totalsemcredits'],
    maxMarks: ['semmaxmarks'],
    obtMarks: ['semobatinedmarks', 'semobtainedmarks'],
    creditPoints: ['creditpointeraned', 'creditpointearned', 'creditpointseraned', 'creditpointsearned'],
    sgpa: ['finalsgpa'],
  };

  // Fields written into the NIF sheet (in sheet order) and their cell type.
  const FILL_FIELDS = [
    { field: 'email', from: 'learner', type: 'string', label: 'Personal Email ID' },
    { field: 'contactNo', from: 'learner', type: 'string', label: 'Contact No' },
    { field: 'aadhaar', from: 'learner', type: 'string', label: 'Aadhaar No' },
    { field: 'gender', from: 'learner', type: 'string', label: 'Gender' },
    { field: 'dob', from: 'learner', type: 'string', label: 'DOB' },
    { field: 'abcId', from: 'learner', type: 'string', label: 'ABC ID' },
    { field: 'totCredits', from: 'marks', type: 'number', label: 'Tot Sem Credits' },
    { field: 'maxMarks', from: 'marks', type: 'number', label: 'Sem Max Marks' },
    { field: 'obtMarks', from: 'marks', type: 'number', label: 'Sem Obtained Marks' },
    { field: 'creditPoints', from: 'marks', type: 'number', label: 'Credit Point Earned' },
    { field: 'sgpa', from: 'marks', type: 'number', label: 'Final SGPA' },
  ];

  // Student groups that can sit in separate folders inside one Sem folder.
  const CATEGORIES = ['NORMAL', 'REMAINING'];
  const CATEGORY_LABEL = { NORMAL: 'Normal', REMAINING: 'Remaining' };

  const ORDINALS = { first: 1, second: 2, third: 3, fourth: 4, fifth: 5, sixth: 6, seventh: 7, eighth: 8, ninth: 9, tenth: 10 };

  // ---------- small helpers ----------
  function isBlank(v) {
    return v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
  }

  function normalizeKey(v) {
    if (isBlank(v)) return '';
    if (typeof v === 'number') {
      if (!isFinite(v)) return '';
      return Number.isInteger(v) ? v.toFixed(0) : String(v);
    }
    let s = String(v).replace(/\s+/g, '').toUpperCase();
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    return s;
  }

  function normalizeHeader(h) {
    return String(h == null ? '' : h).toLowerCase().replace(/[^a-z0-9]/g, '');
  }

  function srcHeader(h) {
    return String(h == null ? '' : h).trim().toUpperCase().replace(/\s+/g, '_');
  }

  function normalizeText(s) {
    return String(s == null ? '' : s).trim().replace(/\s+/g, ' ').toLowerCase();
  }

  function toNumber(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (isBlank(v)) return null;
    const s = String(v).trim();
    if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(s)) return null;
    const n = Number(s);
    return isFinite(n) ? n : null;
  }

  function toText(v) {
    if (isBlank(v)) return null;
    if (typeof v === 'number') return Number.isInteger(v) ? v.toFixed(0) : String(v);
    return String(v).trim();
  }

  /** "Abc Kumar null" (Marks NAME column) → "Abc Kumar" */
  function cleanName(v) {
    const t = toText(v);
    if (!t) return null;
    const s = t.replace(/(\s+(null|undefined))+$/i, '').replace(/\s+/g, ' ').trim();
    return s || null;
  }

  function colNum(col) { let n = 0; for (const ch of String(col).toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }

  /** Digit-only id text (≤15 digits) → number, so it looks like the NIF's own Reg/Enrolment cells. */
  function idValue(v) {
    if (typeof v === 'number') return v;
    const t = toText(v);
    if (!t) return null;
    return /^\d{1,15}$/.test(t) ? Number(t) : t;
  }

  /** Excel ROUND(x, digits): half away from zero, tolerant of binary fp noise. */
  function excelRound(x, digits) {
    const n = toNumber(x);
    if (n === null) return null;
    const p = Math.pow(10, digits || 0);
    const scaled = Number((Math.abs(n) * p).toPrecision(15));
    const r = (Math.sign(n) * Math.round(scaled)) / p;
    return r === 0 ? 0 : r; // avoid -0
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function dmy(d, m, y) { return pad2(d) + '-' + pad2(m) + '-' + y; }

  /** Date of birth → "DD-MM-YYYY" text (null when blank / unparseable). */
  function formatDOB(v) {
    if (isBlank(v)) return null;
    if (v instanceof Date) {
      if (isNaN(v)) return null;
      const localMidnight = v.getHours() === 0 && v.getMinutes() === 0;
      return localMidnight
        ? dmy(v.getDate(), v.getMonth() + 1, v.getFullYear())
        : dmy(v.getUTCDate(), v.getUTCMonth() + 1, v.getUTCFullYear());
    }
    if (typeof v === 'number') {
      // Excel serial date (1900 system)
      const ms = Date.UTC(1899, 11, 30) + Math.round(v) * 86400000;
      const d = new Date(ms);
      return dmy(d.getUTCDate(), d.getUTCMonth() + 1, d.getUTCFullYear());
    }
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return dmy(+m[3], +m[2], m[1]);
    m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
    if (m) return dmy(+m[1], +m[2], m[3]);
    if (/^\d+(\.\d+)?$/.test(s)) return formatDOB(Number(s));
    return s; // unknown format: keep as-is rather than lose it
  }

  // ---------- semester detection ----------
  function parseSemFromText(v) {
    if (isBlank(v)) return null;
    if (typeof v === 'number') return Number.isInteger(v) && v > 0 ? v : null;
    const s = String(v).toLowerCase();
    let m = s.match(/sem(?:ester)?[\s_\-.]*(\d{1,2})/);
    if (m) return +m[1];
    m = s.match(/\b(first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth)\s+sem/);
    if (m) return ORDINALS[m[1]];
    m = s.trim().match(/^(\d{1,2})$/);
    if (m) return +m[1];
    return null;
  }

  /** Sem number from a relative path like "BVoc/Sem 1/Learner/x.xlsx" (folders only, deepest wins). */
  function parseSemFromPath(path) {
    const parts = String(path || '').split(/[\\/]/);
    parts.pop(); // drop the file name
    for (let i = parts.length - 1; i >= 0; i--) {
      const m = parts[i].toLowerCase().match(/^\s*sem(?:ester)?[\s_\-.]*(\d{1,2})\s*$/);
      if (m) return +m[1];
    }
    return null;
  }

  // ---------- category (Normal / Remaining) ----------
  function categoryOfName(name) {
    const tokens = String(name || '').toLowerCase().split(/[^a-z]+/).filter(Boolean);
    // remaining + common misspellings: reamining, remaning, remianing, remainig …
    if (tokens.some(t => /^re(a?m|ma?)(a|i|ia|ai)n/.test(t))) return 'REMAINING';
    return null;
  }

  /**
   * Category from a relative path. Only the folders BELOW the Sem folder are looked at
   * (deepest first), then the file name. → { category, fileNameSays }
   */
  function categoryFromPath(path) {
    const parts = String(path || '').split(/[\\/]/);
    const file = (parts.pop() || '').replace(/\.[^.]+$/, '');
    let start = 0;
    for (let i = parts.length - 1; i >= 0; i--) {
      if (/^\s*sem(?:ester)?[\s_\-.]*\d{1,2}\s*$/i.test(parts[i])) { start = i + 1; break; }
    }
    const fromFile = categoryOfName(file);
    for (let i = parts.length - 1; i >= start; i--) {
      const c = categoryOfName(parts[i]);
      if (c) return { category: c, fileNameSays: fromFile && fromFile !== c ? fromFile : null };
    }
    return { category: fromFile || 'NORMAL', fileNameSays: null };
  }

  function selectSems(available, mode) {
    const list = available.slice().sort((a, b) => a - b);
    if (mode === 'odd') return list.filter(s => s % 2 === 1);
    if (mode === 'even') return list.filter(s => s % 2 === 0);
    return list;
  }

  // ---------- source files ----------
  function headerIndex(headers) {
    const idx = new Map();
    headers.forEach((h, i) => { const k = srcHeader(h); if (k && !idx.has(k)) idx.set(k, i); });
    return idx;
  }

  function findSourceCol(headers, aliases) {
    const idx = headerIndex(headers);
    for (const a of aliases) if (idx.has(a)) return idx.get(a);
    return -1;
  }

  function classifyHeaders(headers) {
    const H = headers.map(srcHeader);
    const has = k => H.includes(k);
    const hasKey = KEY_COLS.concat(KEY_FALLBACK_COLS).some(has);
    if (H.some(h => /^(SUBJ_NAME|NAME)__\d+$/.test(h)) && (has('GRAND_TTL_MARKS') || has('SGPA') || has('TOTAL_OBT_CREDITS'))) return 'marks';
    if (hasKey && (H.some(h => /^SUBJ_NAME__\d+__\d+$/.test(h)) || has('COURSE_NAME__1') ||
        [].concat(...Object.values(LEARNER_FIELDS)).some(has))) return 'learner';
    return null;
  }

  function rowKey(row, keyIdx, fbIdx) {
    let k = keyIdx >= 0 ? normalizeKey(row[keyIdx]) : '';
    if (!k && fbIdx >= 0) k = normalizeKey(row[fbIdx]);
    return k;
  }

  function rowIsEmpty(row) {
    return !row || row.every(isBlank);
  }

  function sameRecord(a, b) { return JSON.stringify(a) === JSON.stringify(b); }

  function addRecord(map, poisoned, key, rec, errors, label) {
    if (poisoned.has(key)) return;
    if (map.has(key)) {
      if (!sameRecord(map.get(key), rec)) {
        errors.push(`${label}: enrollment ${key} appears more than once with different data – skipped, please fix the source file.`);
        map.delete(key);
        poisoned.add(key);
      }
      return;
    }
    map.set(key, rec);
  }

  /** rows: array-of-arrays (first row = headers) from a Learner file. */
  function extractLearner(rows) {
    const headers = rows[0] || [];
    const keyIdx = findSourceCol(headers, KEY_COLS);
    const fbIdx = findSourceCol(headers, KEY_FALLBACK_COLS);
    const colIdx = {};
    const missingColumns = [];
    for (const f of Object.keys(LEARNER_FIELDS)) {
      colIdx[f] = findSourceCol(headers, LEARNER_FIELDS[f]);
      if (colIdx[f] < 0) missingColumns.push(f);
    }
    const records = new Map(), poisoned = new Set(), warnings = [], errors = [];
    const info = new Map();
    const nameCols = { first: findSourceCol(headers, ['FIRST_NAME']), last: findSourceCol(headers, ['LAST_NAME']),
      full: findSourceCol(headers, ['NAME', 'STUDENT_NAME', 'CANDIDATE_NAME', 'FULL_NAME']) };
    if (keyIdx < 0 && fbIdx < 0) errors.push('Learner file has no ENROLLMENT_NO / REGISTRATION_NO column.');
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (rowIsEmpty(row)) continue;
      const key = rowKey(row, keyIdx, fbIdx);
      if (!key) { warnings.push(`Learner row ${i + 1}: no enrollment/registration number – skipped.`); continue; }
      const get = f => (colIdx[f] >= 0 ? row[colIdx[f]] : null);
      const rec = {
        email: toText(get('email')),
        contactNo: toText(get('contactNo')),
        abcId: toText(get('abcId')),
        dob: formatDOB(get('dob')),
        aadhaar: toText(get('aadhaar')),
        gender: toText(get('gender')),
      };
      addRecord(records, poisoned, key, rec, errors, 'Learner');
      if (!info.has(key)) {
        const at = i2 => (i2 >= 0 && !isBlank(row[i2]) ? row[i2] : null);
        const name = [at(nameCols.first), at(nameCols.last)].filter(x => x !== null).map(x => String(x).trim()).join(' ') ||
          (at(nameCols.full) !== null ? cleanName(at(nameCols.full)) : null);
        info.set(key, { name: name || null, enrolment: at(keyIdx), regNo: at(fbIdx) });
      }
    }
    return { records, info, missingColumns, warnings, errors };
  }

  /**
   * rows: array-of-arrays (first row = headers) from a Marks file. Two layouts, decided row by row:
   *  - standard: SUBJ_NAME__NN, OBT_CREDS_TH__NN, CRD_POINT_TH__NN,
   *    TOTAL_OBT_CREDITS, GRAND_TTL_MARKS, SGPA
   *  - alternative export (SUBJ_NAME__NN empty, subjects in name__NN): obtainedScore__NN = marks,
   *    result__NN = credit points, TOTAL_OBT_MARKS = total sem credits, GRADE_LETTER = total (max) marks,
   *    SGPA = SGPA. (EXAM_CENTER holds the percentage and is not needed.)
   */
  function extractMarks(rows) {
    const headers = rows[0] || [];
    const idx = headerIndex(headers);
    const keyIdx = findSourceCol(headers, KEY_COLS);
    const fbIdx = findSourceCol(headers, KEY_FALLBACK_COLS);
    const col = name => (idx.has(name) ? idx.get(name) : -1);
    const stdSlots = [], newSlots = [];
    for (const [h, i] of idx) {
      let m = h.match(/^SUBJ_NAME__(\d+)$/);
      if (m) stdSlots.push({ n: m[1], name: i, obt: col('OBT_CREDS_TH__' + m[1]), cp: col('CRD_POINT_TH__' + m[1]) });
      m = h.match(/^NAME__(\d+)$/);
      if (m) newSlots.push({ n: m[1], name: i, obt: col('OBTAINEDSCORE__' + m[1]), cp: col('RESULT__' + m[1]) });
    }
    const byNum = (a, b) => +a.n - +b.n;
    stdSlots.sort(byNum); newSlots.sort(byNum);
    const records = new Map(), poisoned = new Set(), warnings = [], errors = [];
    const layout = { standard: 0, newLayout: 0 };
    const info = new Map();
    let noSubjects = 0;
    if (keyIdx < 0 && fbIdx < 0) errors.push('Marks file has no ENROLLMENT_NO column.');
    const hasName = (row, slots) => slots.some(sl => !isBlank(row[sl.name]));
    const isNewFile = newSlots.length && rows.slice(1).some(r => r && !hasName(r, stdSlots) && hasName(r, newSlots));
    const needed = isNewFile && !stdSlots.length ? ['TOTAL_OBT_MARKS', 'GRADE_LETTER', 'SGPA'] : ['TOTAL_OBT_CREDITS', 'GRAND_TTL_MARKS', 'SGPA'];
    for (const need of needed) if (col(need) < 0) warnings.push(`Marks file has no ${need} column.`);

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (rowIsEmpty(row)) continue;
      const key = rowKey(row, keyIdx, fbIdx);
      if (!key) { warnings.push(`Marks row ${i + 1}: no enrollment number – skipped.`); continue; }
      const useNew = !hasName(row, stdSlots) && hasName(row, newSlots);
      const slots = useNew ? newSlots : stdSlots;
      layout[useNew ? 'newLayout' : 'standard']++;
      const seen = new Set();
      let obt = null, cp = null;
      for (const sl of slots) {
        const nameRaw = row[sl.name];
        const o = sl.obt >= 0 ? toNumber(row[sl.obt]) : null;
        const c = sl.cp >= 0 ? toNumber(row[sl.cp]) : null;
        if (isBlank(nameRaw)) {
          if (o !== null || c !== null) warnings.push(`Marks row ${i + 1} (${key}): subject slot ${sl.n} has marks but no subject name – ignored.`);
          continue;
        }
        const nk = normalizeText(nameRaw);
        if (seen.has(nk)) { warnings.push(`Marks row ${i + 1} (${key}): duplicate subject "${String(nameRaw).trim()}" counted once.`); continue; }
        seen.add(nk);
        if (o !== null) obt = (obt || 0) + o;
        if (c !== null) cp = (cp || 0) + c;
      }
      if (!seen.size && slots.length) noSubjects++;
      const at = name => (col(name) >= 0 ? row[col(name)] : null);
      const rec = {
        totCredits: toNumber(at(useNew ? 'TOTAL_OBT_MARKS' : 'TOTAL_OBT_CREDITS')),
        maxMarks: toNumber(at(useNew ? 'GRADE_LETTER' : 'GRAND_TTL_MARKS')),
        obtMarks: obt === null ? null : Number(obt.toPrecision(15)),
        creditPoints: cp === null ? null : Number(cp.toPrecision(15)),
        sgpa: excelRound(at('SGPA'), 1),
      };
      addRecord(records, poisoned, key, rec, errors, 'Marks');
      if (!info.has(key)) {
        const nm = col('NAME') >= 0 ? cleanName(row[col('NAME')]) : null;
        info.set(key, { name: nm, enrolment: keyIdx >= 0 && !isBlank(row[keyIdx]) ? row[keyIdx] : null });
      }
    }
    if (noSubjects) {
      warnings.unshift(`${noSubjects} row(s) have no subject names – Sem Obtained Marks and Credit Point Earned stay empty for them. Check the file layout.`);
    }
    const notes = [];
    if (layout.newLayout) {
      notes.push(`${layout.newLayout} row(s) are in the New layout: marks = sum of obtainedScore, credit points = sum of result, Tot Sem Credits = TOTAL_OBT_MARKS, Sem Max Marks = GRADE_LETTER.`);
    }
    return { records, info, warnings, errors, notes, layout };
  }

  function programFromLearner(rows) {
    const h = rows[0] || [];
    const p = findSourceCol(h, ['PROGRAM_NAME']);
    const d = findSourceCol(h, ['DEPARTMENT_NAME']);
    if (p < 0) return null;
    for (let i = 1; i < rows.length; i++) {
      const pn = toText(rows[i][p]);
      if (!pn) continue;
      const dn = d >= 0 ? toText(rows[i][d]) : null;
      return dn ? `${pn} in ${dn}` : pn;
    }
    return null;
  }

  function semFromLearner(rows) {
    const h = rows[0] || [];
    for (const name of ['COURSE_NAME__1', 'COURSE_CODE__1', 'BATCH_CODE__1', 'BATCH_NAME__1']) {
      const i = findSourceCol(h, [name]);
      if (i < 0) continue;
      for (let r = 1; r < rows.length; r++) {
        const s = parseSemFromText(rows[r][i]);
        if (s) return s;
      }
    }
    return null;
  }

  // ---------- NIF target ----------
  /** headerRow: {colLetter: text} of row 2 of the NIF sheet. */
  function findTargetColumns(headerRow) {
    const cols = {}, missing = [];
    const entries = Object.entries(headerRow).map(([c, v]) => [c, normalizeHeader(v)]);
    for (const [field, aliases] of Object.entries(TARGET_HEADERS)) {
      const hit = entries.find(([, v]) => aliases.includes(v));
      if (hit) cols[field] = hit[0]; else missing.push(field);
    }
    return { cols, missing };
  }

  function sameValue(existing, incoming, type) {
    if (type === 'number') {
      const a = toNumber(existing);
      return a !== null && Math.abs(a - incoming) < 1e-9;
    }
    return normalizeText(existing) === normalizeText(incoming);
  }

  /**
   * rows:    [{ r: rowNumber, cells: { colLetter: value } }]  (data rows of the NIF sheet)
   * cols:    result of findTargetColumns().cols
   * program: selected program name
   * sources: { [sem]: { learner: Map(key → rec), marks: Map(key → rec) } }
   * sems:    selected semester numbers
   * → { writes, kept, unmatched, nifRowsWithoutData, warnings, stats }
   */
  function buildFillPlan({ rows, cols, program, sources, sems, pending }) {
    const want = normalizeText(program);
    const semSet = new Set(sems.map(Number));
    const writes = [], kept = [], warnings = [], nifRowsWithoutData = [], pendingRows = [];
    const isPending = (sem, k) => !!(pending && pending[sem] && pending[sem].has(k));
    const matched = {}; // sem → Map(key → [rows])
    let rowsInScope = 0;

    for (const row of rows) {
      const c = row.cells;
      if (normalizeText(c[cols.program]) !== want) continue;
      const sem = parseSemFromText(c[cols.sem]);
      if (!sem || !semSet.has(sem)) continue;
      rowsInScope++;
      const src = sources[sem] || { learner: new Map(), marks: new Map() };
      const keys = [normalizeKey(c[cols.enrolment]), normalizeKey(c[cols.regNo])].filter(Boolean);
      const waiting = keys.find(k => isPending(sem, k));
      if (waiting) { pendingRows.push({ row: row.r, sem, key: waiting }); continue; }
      const key = keys.find(k => src.learner.has(k) || src.marks.has(k));
      if (!key) { nifRowsWithoutData.push({ row: row.r, sem, key: keys[0] || '' }); continue; }
      matched[sem] = matched[sem] || new Map();
      if (!matched[sem].has(key)) matched[sem].set(key, []);
      matched[sem].get(key).push(row.r);

      const recs = { learner: src.learner.get(key), marks: src.marks.get(key) };
      for (const f of FILL_FIELDS) {
        const col = cols[f.field];
        const rec = recs[f.from];
        if (!col || !rec) continue;
        const value = rec[f.field];
        if (value === null || value === undefined || value === '') continue;
        const existing = c[col];
        if (isBlank(existing)) {
          writes.push({ row: row.r, col, value, type: f.type, field: f.field, key, sem });
        } else {
          kept.push({ row: row.r, col, field: f.field, key, sem, existing, incoming: value, same: sameValue(existing, value, f.type) });
        }
      }
    }

    // every row of the sheet by key, to show where an unmatched student does appear
    const rowsByKey = new Map();
    for (const row of rows) {
      const ks = new Set([normalizeKey(row.cells[cols.enrolment]), normalizeKey(row.cells[cols.regNo])].filter(Boolean));
      for (const k of ks) { if (!rowsByKey.has(k)) rowsByKey.set(k, []); rowsByKey.get(k).push(row); }
    }
    const elsewhereOf = k => (rowsByKey.get(k) || []).map(row => ({
      row: row.r,
      sem: parseSemFromText(row.cells[cols.sem]) || row.cells[cols.sem] || null,
      program: String(row.cells[cols.program] == null ? '' : row.cells[cols.program]).trim(),
    }));

    const unmatched = [];
    for (const sem of semSet) {
      const src = sources[sem];
      if (!src) continue;
      const all = new Set([...src.learner.keys(), ...src.marks.keys()]);
      for (const k of all) {
        if (!(matched[sem] && matched[sem].has(k))) {
          unmatched.push({
            key: k, sem, inLearner: src.learner.has(k), inMarks: src.marks.has(k),
            categories: (src.categoryOf && src.categoryOf.get(k)) || [],
            elsewhere: elsewhereOf(k),
          });
        }
      }
      if (matched[sem]) {
        for (const [k, rs] of matched[sem]) {
          if (rs.length > 1) warnings.push(`Sem ${sem}: enrollment ${k} matches ${rs.length} rows (${rs.join(', ')}) – empty cells filled in all of them.`);
        }
      }
    }

    const stats = {
      rowsInScope,
      rowsMatched: Object.values(matched).reduce((n, m) => n + [...m.values()].reduce((a, r) => a + r.length, 0), 0),
      cellsToWrite: writes.length,
      cellsKeptSame: kept.filter(k => k.same).length,
      cellsKeptDifferent: kept.filter(k => !k.same).length,
      unmatchedStudents: unmatched.length,
      rowsPending: pendingRows.length,
    };
    return { writes, kept, unmatched, nifRowsWithoutData, pendingRows, warnings, stats };
  }

  // ---------- students missing from the NIF sheet → rows for a separate workbook ----------
  const SESSION_HEADERS = ['academicsession', 'academicyear', 'session'];
  const NAME_HEADERS = ['candidatename', 'studentname', 'name'];
  function headerCol(headerCells, aliases) {
    const hit = Object.entries(headerCells).find(([, v]) => aliases.includes(normalizeHeader(v)));
    return hit ? hit[0] : null;
  }
  function cellOf(v) { return { value: v, type: typeof v === 'number' ? 'number' : 'string' }; }

  /**
   * unmatched:   buildFillPlan().unmatched
   * sources:     { [sem]: { learner, marks, info } }
   * index:       Map(key → [{ sheet, row, program, sem, cells }])  every row of every sheet of the NIF workbook
   * headerCells: { col: header text } of the selected sheet; cols = findTargetColumns().cols
   * → { rows: [{ key, sem, from: 'nif'|'data', template, name, cells: { col: {value, type} } }],
   *     skipped: [{ key, sem, reason: 'inOtherSheet', where: [{sheet,row,sem}] }] }
   */
  function planNewRows({ unmatched, sources, program, sheetName, headerCells, cols, index }) {
    const want = normalizeText(program);
    const semCol = cols.sem ? colNum(cols.sem) : Infinity;
    const sessionCol = headerCol(headerCells, SESSION_HEADERS);
    const nameCol = headerCol(headerCells, NAME_HEADERS);
    const rows = [], skipped = [];
    const list = unmatched.slice().sort((a, b) => Number(a.sem) - Number(b.sem) || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0));
    for (const u of list) {
      const sem = Number(u.sem);
      const src = sources[sem] || {};
      const seen = new Set();
      const cands = (index.get(u.key) || []).filter(e => { const id = e.sheet + '!' + e.row; if (seen.has(id)) return false; seen.add(id); return true; });
      const sameProg = cands.filter(e => normalizeText(e.program) === want);
      const here = sameProg.filter(e => e.sem === sem);
      if (here.length) { skipped.push({ key: u.key, sem, reason: 'inOtherSheet', where: here.map(e => ({ sheet: e.sheet, row: e.row, sem: e.sem })) }); continue; }

      const rank = e => [normalizeText(e.program) === want ? 0 : 1, e.sheet === sheetName ? 0 : 1, -(e.sem === null ? 0 : Number(e.sem)), -e.row];
      const tpl = cands.slice().sort((a, b) => { const x = rank(a), y = rank(b); for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return x[i] - y[i]; return 0; })[0] || null;

      const cells = {};
      const put = (col, v) => { if (col && !isBlank(v)) cells[col] = cellOf(v); };
      if (tpl) {
        for (const col of Object.keys(headerCells)) {
          if (colNum(col) >= semCol || col === sessionCol) continue;
          const v = tpl.cells[col];
          if (!isBlank(v)) cells[col] = cellOf(typeof v === 'boolean' ? String(v) : v);
        }
      } else {
        const inf = (src.info && src.info.get(u.key)) || {};
        put(nameCol, inf.name);
        put(cols.enrolment, idValue(inf.enrolment) !== null ? idValue(inf.enrolment) : idValue(u.key));
        put(cols.regNo, idValue(inf.regNo));
      }
      put(cols.program, program);
      const learner = src.learner && src.learner.get(u.key);
      const marks = src.marks && src.marks.get(u.key);
      for (const f of FILL_FIELDS) {
        const col = cols[f.field];
        const rec = f.from === 'learner' ? learner : marks;
        if (!col || !rec || cells[col]) continue;
        const v = rec[f.field];
        if (v === null || v === undefined || v === '') continue;
        cells[col] = { value: v, type: f.type };
      }
      if (cols.sem) cells[cols.sem] = cellOf(sem);
      const nm = nameCol && cells[nameCol] ? cells[nameCol].value : ((src.info && src.info.get(u.key)) || {}).name || '';
      rows.push({ key: u.key, sem, from: tpl ? 'nif' : 'data', template: tpl ? { sheet: tpl.sheet, row: tpl.row } : null, name: nm, cells });
    }
    return { rows, skipped };
  }

  return {
    planNewRows, cleanName, idValue, colNum,
    PROGRAMS, LEARNER_FIELDS, TARGET_HEADERS, FILL_FIELDS, CATEGORIES, CATEGORY_LABEL,
    categoryFromPath,
    isBlank, normalizeKey, normalizeHeader, normalizeText, toNumber, toText, excelRound, formatDOB,
    parseSemFromText, parseSemFromPath, selectSems,
    findSourceCol, classifyHeaders, extractLearner, extractMarks, programFromLearner, semFromLearner,
    findTargetColumns, buildFillPlan,
  };
});
