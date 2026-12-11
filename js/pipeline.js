/*
 * NIF Interim Filler – pipeline: source files → fill plan → patched workbook.
 * Shared by the browser UI and the Node tests (same code path).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./core.js'));
  else root.NIFPipeline = factory(root.NIFCore);
})(typeof self !== 'undefined' ? self : this, function (C) {
  'use strict';

  /**
   * files: [{ path, rows }]  rows = array-of-arrays of the first sheet (row 0 = headers)
   * → { sems: { [n]: { learner: [{path, rows}], marks: [{path, rows}] } }, ignored, warnings }
   */
  function groupSourceFiles(files) {
    const sems = {}, ignored = [], warnings = [];
    const folderSem = {}; // folder path → sem detected from data (helps marks files in same folder)
    const pending = [];
    for (let f of files) {
      const kind = C.classifyHeaders((f.rows && f.rows[0]) || []);
      if (!kind) { ignored.push({ path: f.path, reason: 'Not a Learner or Marks file (headers not recognised)' }); continue; }
      const cat = C.categoryFromPath(f.path);
      if (cat.fileNameSays) {
        warnings.push(`${f.path}: the folder says ${C.CATEGORY_LABEL[cat.category]} but the file name says ${C.CATEGORY_LABEL[cat.fileNameSays]}. Using the folder (${C.CATEGORY_LABEL[cat.category]}).`);
      }
      f = { path: f.path, rows: f.rows, category: cat.category };
      let sem = C.parseSemFromPath(f.path);
      const dataSem = kind === 'learner' ? C.semFromLearner(f.rows) : null;
      if (sem && dataSem && sem !== dataSem) {
        warnings.push(`${f.path}: folder says Sem ${sem} but the file content says Sem ${dataSem}. Using the folder (Sem ${sem}).`);
      }
      if (!sem) sem = dataSem;
      const folder = f.path.split(/[\\/]/).slice(0, -1).join('/');
      if (sem && !C.parseSemFromPath(f.path)) folderSem[folder] = sem;
      if (!sem) { pending.push({ f, kind, folder }); continue; }
      add(sems, sem, kind, f);
    }
    for (const p of pending) {
      const sem = folderSem[p.folder];
      if (sem) add(sems, sem, p.kind, p.f);
      else ignored.push({ path: p.f.path, reason: 'Could not tell which semester this file is for – put it in a "Sem N" folder' });
    }
    return { sems, ignored, warnings };
  }

  function add(sems, sem, kind, f) {
    sems[sem] = sems[sem] || { learner: [], marks: [] };
    sems[sem][kind].push({ path: f.path, rows: f.rows, category: f.category || 'NORMAL' });
  }

  /** Categories present in one sem, in the fixed order NORMAL, REMAINING. */
  function categoriesInSem(g) {
    const present = new Set([...g.learner, ...g.marks].map(f => f.category));
    return C.CATEGORIES.filter(c => present.has(c));
  }

  function mergeInto(target, source, poisoned, errors, label) {
    for (const [k, v] of source) {
      if (poisoned.has(k)) continue;
      if (target.has(k) && JSON.stringify(target.get(k)) !== JSON.stringify(v)) {
        errors.push(`${label}: enrollment ${k} is in more than one file with different data – skipped.`);
        target.delete(k); poisoned.add(k);
        continue;
      }
      target.set(k, v);
    }
  }

  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  /** the single value all given records agree on, or undefined when they differ / there are none */
  function agreed(list) {
    const present = list.filter(Boolean);
    if (!present.length) return null;
    return present.every(x => same(x, present[0])) ? present[0] : undefined;
  }

  /**
   * grouped:      result of groupSourceFiles()
   * selectedSems: [1, 2, …]
   * → { sources: {[sem]: {learner, marks, categoryOf}}, pending: {[sem]: Set of held-back enrollments},
   *     duplicates: [students in both Normal and Remaining], report, programs, warnings, errors, notes }
   */
  function buildSources(grouped, selectedSems) {
    const sources = {}, report = {}, pending = {}, warnings = [], errors = [], notes = [];
    const duplicates = [];
    const programs = new Set();
    for (const sem of selectedSems.map(Number)) {
      const g = grouped.sems[sem];
      if (!g) { warnings.push(`Sem ${sem}: no files found.`); continue; }
      const cats = categoriesInSem(g);
      const per = {}; // category → { learner: Map, marks: Map }
      const missing = new Set();
      const catReport = {};
      for (const cat of cats) {
        const learner = new Map(), marks = new Map(), lp = new Set(), mp = new Set(), info = new Map(), marksInfo = [];
        // names / numbers for the new students file: Learner first, Marks only fills gaps
        const addInfo = m => { for (const [k, v] of m) { const cur = info.get(k); if (!cur) info.set(k, { ...v }); else for (const f of Object.keys(v)) if (cur[f] == null && v[f] != null) cur[f] = v[f]; } };
        const lf = g.learner.filter(f => f.category === cat), mf = g.marks.filter(f => f.category === cat);
        const label = C.CATEGORY_LABEL[cat];
        for (const f of lf) {
          const r = C.extractLearner(f.rows);
          r.missingColumns.forEach(c => missing.add(c));
          r.warnings.forEach(w => warnings.push(`Sem ${sem} ${label} – ${f.path}: ${w}`));
          r.errors.forEach(e => errors.push(`Sem ${sem} ${label} – ${f.path}: ${e}`));
          mergeInto(learner, r.records, lp, errors, `Sem ${sem} ${label} Learner`);
          addInfo(r.info);
          const p = C.programFromLearner(f.rows);
          if (p) programs.add(p);
        }
        for (const f of mf) {
          const r = C.extractMarks(f.rows);
          r.warnings.forEach(w => warnings.push(`Sem ${sem} ${label} – ${f.path}: ${w}`));
          r.errors.forEach(e => errors.push(`Sem ${sem} ${label} – ${f.path}: ${e}`));
          (r.notes || []).forEach(n => notes.push(`Sem ${sem} ${label} – ${f.path}: ${n}`));
          mergeInto(marks, r.records, mp, errors, `Sem ${sem} ${label} Marks`);
          marksInfo.push(r.info);
        }
        marksInfo.forEach(addInfo);
        per[cat] = { learner, marks, info };
        catReport[cat] = {
          learnerFiles: lf.map(f => f.path), marksFiles: mf.map(f => f.path),
          learnerStudents: learner.size, marksStudents: marks.size,
        };
      }

      // combine Normal + Remaining. The same enrollment in both (Learner and/or Marks) is an
      // error case: the student is held back (not filled) and listed for checking.
      const learner = new Map(), marks = new Map(), hold = new Set(), categoryOf = new Map(), info = new Map();
      const allKeys = new Set();
      for (const cat of cats) { for (const k of per[cat].learner.keys()) allKeys.add(k); for (const k of per[cat].marks.keys()) allKeys.add(k); }
      for (const key of allKeys) {
        const inCats = cats.filter(c => per[c].learner.has(key) || per[c].marks.has(key));
        categoryOf.set(key, inCats);
        if (inCats.length === 1) {
          const c = inCats[0];
          if (per[c].learner.has(key)) learner.set(key, per[c].learner.get(key));
          if (per[c].marks.has(key)) marks.set(key, per[c].marks.get(key));
          if (per[c].info.has(key)) info.set(key, per[c].info.get(key));
          continue;
        }
        const ls = inCats.map(c => per[c].learner.get(key)), ms = inCats.map(c => per[c].marks.get(key));
        duplicates.push({
          sem, key,
          in: { learner: inCats.filter(c => per[c].learner.has(key)), marks: inCats.filter(c => per[c].marks.has(key)) },
          categories: inCats.map(c => ({ category: c, learner: per[c].learner.get(key) || null, marks: per[c].marks.get(key) || null })),
          differs: { learner: agreed(ls) === undefined, marks: agreed(ms) === undefined },
        });
        errors.push(`Sem ${sem}: enrollment ${key} is in both Normal and Remaining – not filled, please check.`);
        hold.add(key);
      }

      if (!g.learner.length) warnings.push(`Sem ${sem}: no Learner file – contact/DOB/gender columns will not be filled.`);
      if (!g.marks.length) warnings.push(`Sem ${sem}: no Marks file – credit/marks/SGPA columns will not be filled.`);
      sources[sem] = { learner, marks, categoryOf, info };
      pending[sem] = hold;
      report[sem] = {
        categories: catReport,
        learnerFiles: g.learner.map(f => f.path), marksFiles: g.marks.map(f => f.path),
        learnerStudents: learner.size, marksStudents: marks.size,
        missingColumns: g.learner.length ? [...missing] : [],
      };
    }
    return { sources, pending, duplicates, report, programs: [...programs], warnings, errors, notes };
  }

  function findHeaderRow(sheet) {
    for (const r of sheet.rowNumbers().slice(0, 10)) {
      const vals = Object.values(sheet.row(r)).map(C.normalizeHeader);
      if (vals.includes('enrolmentno') || vals.includes('enrollmentno')) return r;
    }
    return null;
  }

  /** Reads the NIF sheet → { headerRow, cols, missing, rows: [{r, cells}] , programs } */
  function readNif(sheet) {
    const headerRow = findHeaderRow(sheet);
    if (!headerRow) throw new Error('Could not find the header row (with "Enrolment No") in this sheet.');
    const { cols, missing } = C.findTargetColumns(sheet.row(headerRow));
    const rows = [];
    const programs = new Set();
    for (const r of sheet.rowNumbers()) {
      if (r <= headerRow) continue;
      const cells = sheet.row(r);
      // keep the full row: emptiness of target cells is decided from these values
      rows.push({ r, cells });
      if (cols.program && cells[cols.program]) programs.add(String(cells[cols.program]).trim());
    }
    return { headerRow, cols, missing, rows, programs: [...programs] };
  }

  /**
   * Full run against an opened workbook (from xlsxPatch.loadWorkbook).
   * Does NOT save; call workbook.save() afterwards.
   */
  /** Every data row of every sheet, by enrollment and reg no → [{ sheet, row, program, sem, cells }] */
  async function buildNifIndex(workbook) {
    const index = new Map();
    for (const name of workbook.sheetNames) {
      let sheet;
      try { sheet = await workbook.readSheet(name); } catch (e) { continue; }
      const headerRow = findHeaderRow(sheet);
      if (!headerRow) continue;
      const { cols } = C.findTargetColumns(sheet.row(headerRow));
      if (!cols.enrolment && !cols.regNo) continue;
      for (const r of sheet.rowNumbers()) {
        if (r <= headerRow) continue;
        const cells = sheet.row(r);
        const keys = new Set([C.normalizeKey(cells[cols.enrolment]), C.normalizeKey(cells[cols.regNo])].filter(Boolean));
        if (!keys.size) continue;
        const entry = { sheet: name, row: r, program: cells[cols.program], sem: C.parseSemFromText(cells[cols.sem]), cells };
        for (const k of keys) { if (!index.has(k)) index.set(k, []); index.get(k).push(entry); }
      }
    }
    return index;
  }

  async function run({ workbook, sheetName, program, sources, sems, dryRun, pending }) {
    const sheet = await workbook.readSheet(sheetName);
    const nif = readNif(sheet);
    const essential = ['program', 'enrolment', 'sem'].filter(f => nif.missing.includes(f));
    if (essential.length) throw new Error('NIF sheet is missing required columns: ' + essential.join(', '));
    const plan = C.buildFillPlan({ rows: nif.rows, cols: nif.cols, program, sources, sems, pending });
    // students with data but no row for that sem in this sheet → rows for the separate "new students" workbook.
    // Students held back (in both Normal and Remaining) are not in sources, so they never get here.
    const index = await buildNifIndex(workbook);
    const extra = C.planNewRows({ unmatched: plan.unmatched, sources, program, sheetName, headerCells: sheet.row(nif.headerRow), cols: nif.cols, index });
    const want = C.normalizeText(program);
    let styleRows = nif.rows.filter(r => C.normalizeText(r.cells[nif.cols.program]) === want).map(r => r.r);
    if (!styleRows.length) styleRows = nif.rows.filter(r => Object.keys(r.cells).length).map(r => r.r);
    const newStudents = { ...extra, headerRow: nif.headerRow, styleRows };
    // double safety: the patcher itself re-checks emptiness on the real XML
    const applied = dryRun ? { written: 0, refused: [] } : await workbook.applyWrites(sheetName, plan.writes);
    return { plan, applied, nif, newStudents };
  }

  /** Reads the first sheet of a Learner/Marks file (xlsx/xls/csv) into array-of-arrays using SheetJS. */
  function readSourceFile(bytes, XLSX) {
    const wb = XLSX.read(bytes, { type: 'array', cellDates: false, raw: false });
    const ws = wb.Sheets[wb.SheetNames[0]];
    if (!ws) return [];
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
  }

  return { groupSourceFiles, categoriesInSem, buildSources, findHeaderRow, readNif, buildNifIndex, run, readSourceFile };
});
