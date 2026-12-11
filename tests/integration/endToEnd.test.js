'use strict';
// Full pipeline on synthetic files: read sources with SheetJS → plan → patch → save,
// then verify the saved workbook with an INDEPENDENT reader (SheetJS) cell by cell.
const test = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const NX = require('../../js/xlsxPatch.js');
const PL = require('../../js/pipeline.js');
const F = require('../helpers/fixtures.js');

const deps = { JSZip, DOMParser, XMLSerializer };
const P = F.PROGRAM;
const TARGET = ['J', 'L', 'M', 'N', 'O', 'Q', 'S', 'AF', 'AG', 'AH', 'AI'];

function nifRows() {
  const rows = [];
  for (let i = 1; i <= 10; i++) {
    for (const sem of [1, 2]) {
      const en = 240710200000 + i;
      const r = { C: '2024-2025', D: P, E: 'Student ' + i, F: 'APP/' + i, G: en, H: en, R: sem, T: "Jun'2025", V: 'Pass', AM: 'WIP' };
      if (i === 2 && sem === 1) { r.J = 'keep@me.com'; r.AI = 9.9; r.S = 23; }
      if (i === 4 && sem === 2) { r.AG = 111; }
      rows.push(r);
    }
  }
  rows.push({ D: 'Bachelor of Design in Fashion Design', G: 240710200001, H: 240710200001, R: 1, E: 'Other program' });
  rows.push({ D: P, G: 240710209999, H: 240710209999, R: 1, E: 'No source data' });
  return rows;
}

function sourceFiles(list) {
  const files = [];
  for (const sem of [1, 2]) {
    const l = F.aoaToXlsx(F.learnerAoA(sem, list), 'Tru_SCHOOL');
    const m = F.aoaToXlsx(F.marksAoA(sem, list), 'SheetJS');
    files.push({ path: `BVoc FD/Sem ${sem}/Learner/learner.xlsx`, rows: PL.readSourceFile(l, XLSX) });
    files.push({ path: `BVoc FD/Sem ${sem}/Marks/Marks_Template.xlsx`, rows: PL.readSourceFile(m, XLSX) });
  }
  return files;
}

function dmyFromSerial(serial) {
  // independent conversion via SheetJS' own date parser
  const d = XLSX.SSF.parse_date_code(serial);
  return `${String(d.d).padStart(2, '0')}-${String(d.m).padStart(2, '0')}-${d.y}`;
}

async function runAll(nifBytes, sems) {
  const list = F.students();
  const grouped = PL.groupSourceFiles(sourceFiles(list));
  const built = PL.buildSources(grouped, sems);
  const wb = await NX.loadWorkbook(nifBytes, deps);
  const res = await PL.run({ workbook: wb, sheetName: '2024-2025', program: P, sources: built.sources, sems });
  const out = await wb.save();
  return { list, built, res, out };
}

function allCells(bytes) {
  const wb = XLSX.read(bytes, { type: 'array' });
  const map = {};
  for (const n of wb.SheetNames) {
    const ws = wb.Sheets[n];
    for (const k of Object.keys(ws)) if (k[0] !== '!') map[n + '!' + k] = ws[k].v;
  }
  return map;
}

test('end-to-end: correct values land in the correct cells', async () => {
  const nifBytes = await F.nifXlsx(nifRows());
  const { list, res, out } = await runAll(nifBytes, [1, 2]);
  assert.deepEqual(res.applied.refused, []);
  const ws = XLSX.read(out, { type: 'array' }).Sheets['2024-2025'];
  const rows = nifRows();
  let checked = 0;
  rows.forEach((row, idx) => {
    const r = idx + 3;
    if (row.D !== P || row.H === 240710209999) return;
    const s = list.find(x => x.en === row.H && x.sem === row.R);
    const exp = {
      J: s.email, L: String(s.phone), M: s.aadhaar, N: s.gender, O: dmyFromSerial(s.dob), Q: s.abc,
      S: s.credits, AF: 600,
      AG: s.marks.reduce((a, b) => a + b, 0),
      AH: s.cps.reduce((a, b) => a + b, 0),
      AI: Math.round(parseFloat(s.sgpa) * 10 + 1e-9) / 10,
    };
    for (const col of TARGET) {
      const pre = row[col];
      const got = ws[col + r] && ws[col + r].v;
      if (pre !== undefined) assert.equal(got, pre, `${col}${r} prefilled value must be kept`);
      else assert.equal(got, exp[col], `${col}${r} (${s.en} sem ${s.sem})`);
      checked++;
    }
  });
  assert.equal(checked, 20 * TARGET.length);
  // the "other program" row and the "no source data" row: target columns still empty
  for (const r of [23, 24]) for (const col of TARGET) assert.equal(ws[col + r], undefined, `${col}${r} must stay empty`);
  // reporting
  assert.deepEqual(res.plan.unmatched.map(u => u.key + '/' + u.sem).sort(),
    ['240710200011/1', '240710200011/2', '240710200012/1', '240710200012/2']);
  assert.ok(res.plan.nifRowsWithoutData.some(x => x.row === 24));
  const conflict = res.plan.kept.find(k => k.row === 5 && k.col === 'J');
  assert.equal(conflict.existing, 'keep@me.com');
  assert.equal(conflict.same, false);
});

test('end-to-end: NOTHING else in the workbook changes (all sheets, all cells, styles, other files)', async () => {
  const nifBytes = await F.nifXlsx(nifRows());
  const { res, out } = await runAll(nifBytes, [1, 2]);
  const before = allCells(nifBytes);
  const after = allCells(out);
  const written = new Set(res.plan.writes.map(w => `2024-2025!${w.col}${w.row}`));
  for (const k of Object.keys(before)) assert.deepEqual(after[k], before[k], `${k} changed`);
  for (const k of Object.keys(after)) if (!(k in before)) assert.ok(written.has(k), `${k} appeared but was not planned`);
  assert.equal(written.size, res.applied.written);

  const a = await JSZip.loadAsync(nifBytes), b = await JSZip.loadAsync(out);
  for (const name of Object.keys(a.files)) {
    if (a.files[name].dir || name === 'xl/worksheets/sheet2.xml') continue;
    assert.equal(await b.file(name).async('string'), await a.file(name).async('string'), name);
  }
  // style index of every pre-existing cell is unchanged
  const sx = s => Object.fromEntries([...s.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)\/?>/g)].map(m => [m[1], (m[2].match(/ s="(\d+)"/) || [])[1] || '0']));
  const s1 = sx(await a.file('xl/worksheets/sheet2.xml').async('string'));
  const s2 = sx(await b.file('xl/worksheets/sheet2.xml').async('string'));
  for (const ref of Object.keys(s1)) assert.equal(s2[ref], s1[ref], 'style changed at ' + ref);
});

test('end-to-end: running twice is idempotent (second run writes nothing)', async () => {
  const nifBytes = await F.nifXlsx(nifRows());
  const first = await runAll(nifBytes, [1, 2]);
  const second = await runAll(first.out, [1, 2]);
  assert.equal(second.res.plan.writes.length, 0);
  assert.equal(second.res.applied.written, 0);
  assert.equal(second.res.plan.stats.cellsKeptDifferent, first.res.plan.stats.cellsKeptDifferent);
});

test('end-to-end: selecting only Sem 1 leaves Sem 2 rows untouched', async () => {
  const nifBytes = await F.nifXlsx(nifRows());
  const { res, out } = await runAll(nifBytes, [1]);
  assert.ok(res.plan.writes.every(w => w.sem === 1));
  const ws = XLSX.read(out, { type: 'array' }).Sheets['2024-2025'];
  nifRows().forEach((row, idx) => {
    if (row.R !== 2) return;
    for (const col of TARGET) if (row[col] === undefined) assert.equal(ws[col + (idx + 3)], undefined);
  });
});

test('end-to-end: odd-only / even-only selection', async () => {
  const nifBytes = await F.nifXlsx(nifRows());
  const even = await runAll(nifBytes, [2]);
  assert.ok(even.res.plan.writes.length > 0 && even.res.plan.writes.every(w => w.sem === 2));
});
