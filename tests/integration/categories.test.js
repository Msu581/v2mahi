'use strict';
// Full pipeline on synthetic Normal + Remaining folders, checked with SheetJS (independent reader).
const test = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const NX = require('../../js/xlsxPatch.js');
const PL = require('../../js/pipeline.js');
const CF = require('../helpers/categoryFixtures.js');

const deps = { JSZip, DOMParser, XMLSerializer };
const TARGET = ['J', 'L', 'M', 'N', 'O', 'Q', 'S', 'AF', 'AG', 'AH', 'AI'];
const LEARNER_COLS = ['J', 'L', 'M', 'N', 'O', 'Q'];
const ROW = n => n + 2; // Sem 1 rows: student n is on row n+2

function dmy(serial) { const d = XLSX.SSF.parse_date_code(serial); return `${String(d.d).padStart(2, '0')}-${String(d.m).padStart(2, '0')}-${d.y}`; }
function expected(s) {
  return {
    J: s.email, L: String(s.phone), M: s.aadhaar, N: s.gender, O: dmy(s.dob), Q: s.abc, S: s.credits, AF: 600,
    AG: s.marks.reduce((a, b) => a + b, 0), AH: s.cps.reduce((a, b) => a + b, 0), AI: Math.round(parseFloat(s.sgpa) * 10 + 1e-9) / 10,
  };
}
async function runAll(nifBytes, sems = [1, 2]) {
  const { files } = CF.dataset();
  const src = Object.entries(files).map(([path, aoa]) => ({ path, rows: PL.readSourceFile(CF.aoaToXlsx(aoa), XLSX) }));
  const built = PL.buildSources(PL.groupSourceFiles(src), sems);
  const wb = await NX.loadWorkbook(nifBytes, deps);
  const res = await PL.run({ workbook: wb, sheetName: '2024-2025', program: CF.PROGRAM, sources: built.sources, sems, pending: built.pending });
  return { built, res, out: await wb.save() };
}
function cellsOf(bytes) {
  const wb = XLSX.read(bytes, { type: 'array' });
  const m = {};
  for (const n of wb.SheetNames) for (const k of Object.keys(wb.Sheets[n])) if (k[0] !== '!') m[n + '!' + k] = wb.Sheets[n][k].v;
  return m;
}

test('Normal and Remaining students land in the right rows with the right values', async () => {
  const { truth } = CF.dataset();
  const { res, out } = await runAll(await CF.nifXlsx(CF.nifRows()));
  assert.deepEqual(res.applied.refused, []);
  const ws = XLSX.read(out, { type: 'array' }).Sheets['2024-2025'];
  for (const n of [1, 2, 3, 6, 7, 8, 9]) { // 7-9 come from Remaining (alternative marks layout)
    const exp = expected(truth[1].get(CF.EN(n)));
    for (const c of TARGET) assert.equal(ws[c + ROW(n)] && ws[c + ROW(n)].v, exp[c], `${c}${ROW(n)} student ${n}`);
  }
  // Sem 2: only Normal Marks → learner columns empty, marks filled, prefilled kept
  const s1 = expected(truth[2].get(CF.EN(1)));
  for (const c of LEARNER_COLS) assert.equal(ws[c + 12], undefined, `${c}12`);
  for (const c of ['S', 'AF', 'AG', 'AH', 'AI']) assert.equal(ws[c + 12].v, s1[c], `${c}12`);
  assert.equal(ws.J13.v, 'prefilled@x.com');
  assert.equal(ws.AI13.v, 1.1);
  for (const c of TARGET) assert.equal(ws[c + 14], undefined, 'other program row');
});

test('same enrollment in Normal and Remaining → error case: nothing written, both listed', async () => {
  const { rem4 } = CF.dataset();
  const { built, res, out } = await runAll(await CF.nifXlsx(CF.nifRows()));
  const ws = XLSX.read(out, { type: 'array' }).Sheets['2024-2025'];
  for (const n of [4, 5]) for (const c of TARGET) assert.equal(ws[c + ROW(n)], undefined, `${c}${ROW(n)} must stay empty`);
  assert.deepEqual(built.duplicates.map(d => d.key).sort(), [String(CF.EN(4)), String(CF.EN(5))]);
  const d4 = built.duplicates.find(d => d.key === String(CF.EN(4)));
  assert.deepEqual(d4.in, { learner: ['NORMAL', 'REMAINING'], marks: ['NORMAL', 'REMAINING'] });
  assert.deepEqual(d4.differs, { learner: true, marks: true });
  assert.equal(d4.categories[1].learner.email, rem4.email);
  const d5 = built.duplicates.find(d => d.key === String(CF.EN(5)));
  assert.deepEqual(d5.in, { learner: ['NORMAL', 'REMAINING'], marks: ['NORMAL'] });
  assert.deepEqual(d5.differs, { learner: false, marks: false });
  assert.deepEqual(res.plan.pendingRows.map(p => p.row).sort((a, b) => a - b), [ROW(4), ROW(5)]);
  assert.equal(built.errors.length, 2);
});

test('the alternative marks layout note is reported', async () => {
  const { built } = await runAll(await CF.nifXlsx(CF.nifRows()));
  assert.ok(built.notes.some(n => /Sem 1 Remaining/.test(n) && /New layout/.test(n)));
});

test('nothing outside the planned cells changes, in any sheet', async () => {
  const nifBytes = await CF.nifXlsx(CF.nifRows());
  const { res, out } = await runAll(nifBytes);
  const before = cellsOf(nifBytes), after = cellsOf(out);
  const planned = new Set(res.plan.writes.map(w => `2024-2025!${w.col}${w.row}`));
  for (const k of Object.keys(before)) assert.deepEqual(after[k], before[k], k);
  for (const k of Object.keys(after)) if (!(k in before)) assert.ok(planned.has(k), k + ' not planned');
  assert.equal(planned.size, res.applied.written);
});

test('running again writes nothing', async () => {
  const first = await runAll(await CF.nifXlsx(CF.nifRows()));
  const second = await runAll(first.out);
  assert.equal(second.res.plan.writes.length, 0);
});

test('Sem 1 only → Sem 2 rows untouched', async () => {
  const { res } = await runAll(await CF.nifXlsx(CF.nifRows()), [1]);
  assert.ok(res.plan.writes.length > 0 && res.plan.writes.every(w => w.sem === 1));
});
