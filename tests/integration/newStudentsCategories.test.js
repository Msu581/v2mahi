'use strict';
// v2 + "new students file": Normal and Remaining folders, both Marks layouts, students in both folders held back.
// Checked on real .xlsx bytes with SheetJS (independent reader).
const test = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const NX = require('../../js/xlsxPatch.js');
const PL = require('../../js/pipeline.js');
const CF = require('../helpers/categoryFixtures.js');
const F = require('../helpers/fixtures.js');
const { makeXlsx } = require('../helpers/makeXlsx.js');

const deps = { JSZip, DOMParser, XMLSerializer };
const EN = CF.EN;
const P = CF.PROGRAM;
const dmy = serial => { const d = XLSX.SSF.parse_date_code(serial); return `${String(d.d).padStart(2, '0')}-${String(d.m).padStart(2, '0')}-${d.y}`; };
const H1 = { S: 'Sem Credits', AF: 'Sem Max Marks', AI: 'SGPA' };
const sheetXml = rows => F.rowXml(1, H1, () => 1) + F.rowXml(2, F.NIF_HEADERS, () => 1) +
  rows.map((r, k) => F.rowXml(k + 3, r, c => (['J', 'S', 'AI'].includes(c) ? 1 : 0))).join('');
const row = (n, sem, extra = {}) => ({ A: 'NIF-G', C: '2024-2025', D: P, E: 'Student ' + EN(n), F: 'APP/' + n, G: EN(n), H: EN(n), R: sem, T: "Jun'2025", ...extra });

async function setup() {
  // 2024-2025 has Sem 1 rows only for students 1, 2, 3, 7. Student 9's Sem 1 row is in 2023-2024.
  const nifBytes = await makeXlsx({ sheets: [
    { name: '2023-2024', xml: sheetXml([row(9, 1, { C: '2023-2024' })]) },
    { name: '2024-2025', xml: sheetXml([row(1, 1), row(2, 1), row(3, 1), row(7, 1)]) },
  ] });
  const { files, truth } = CF.dataset();
  const src = Object.entries(files).map(([path, aoa]) => ({ path, rows: PL.readSourceFile(CF.aoaToXlsx(aoa), XLSX) }));
  const built = PL.buildSources(PL.groupSourceFiles(src), [1, 2]);
  const wb = await NX.loadWorkbook(nifBytes, deps);
  const res = await PL.run({ workbook: wb, sheetName: '2024-2025', program: P, sources: built.sources, sems: [1, 2], pending: built.pending });
  const main = await wb.save();
  const extra = await NX.buildNewStudentsWorkbook(nifBytes, deps, {
    sheetName: '2024-2025', headerRow: res.newStudents.headerRow, styleRows: res.newStudents.styleRows, rows: res.newStudents.rows.map(r => r.cells),
  });
  return { nifBytes, built, res, main, extra, truth };
}

test('v2: Normal + Remaining students without a row → new students file; held-back students never added', async () => {
  const { built, res, extra, truth } = await setup();
  const id = r => [Number(r.key) - 230710100000, r.sem];
  // Sem 1: 6 (Normal), 8 (Remaining, new Marks layout). 4 and 5 are in both folders → held back. 9 is in 2023-2024.
  // Sem 2: 1 and 2 (Normal Marks only, no Learner) → rows built from their Sem 1 NIF rows.
  assert.deepEqual(res.newStudents.rows.map(id), [[6, 1], [8, 1], [1, 2], [2, 2]]);
  assert.deepEqual(res.newStudents.skipped.map(x => [Number(x.key) - 230710100000, x.sem, x.reason, x.where[0].sheet]), [[9, 1, 'inOtherSheet', '2023-2024']]);
  assert.deepEqual(built.duplicates.map(d => Number(d.key) - 230710100000).sort(), [4, 5]);
  for (const k of ['4', '5']) assert.ok(!res.newStudents.rows.some(r => r.key.endsWith('0000' + k)), `held-back student ${k} not in the new file`);

  const ws = XLSX.read(extra, { type: 'array' }).Sheets['2024-2025'];
  const v = a => (ws[a] ? ws[a].v : undefined);
  assert.equal(v('E2'), 'Candidate Name');
  assert.equal(v('A7'), undefined, 'exactly 4 rows');
  res.newStudents.rows.forEach((r, k) => {
    const x = k + 3;
    const [n, sem] = id(r);
    const s = truth[sem].get(EN(n));
    assert.equal(v('C' + x), undefined, 'Academic Session empty');
    assert.equal(v('D' + x), P);
    assert.equal(v('H' + x), EN(n));
    assert.equal(v('G' + x), EN(n));
    assert.equal(v('R' + x), sem);
    assert.equal(v('T' + x), undefined, 'exam month not copied');
    // marks – Normal (standard layout) and Remaining (EXAM_CENTER/GRADE_LETTER layout) give the same truth
    assert.equal(v('S' + x), s.credits);
    assert.equal(v('AF' + x), 600);
    assert.equal(v('AG' + x), s.marks.reduce((a, b) => a + b, 0));
    assert.equal(v('AH' + x), s.cps.reduce((a, b) => a + b, 0));
    assert.equal(v('AI' + x), Math.round(parseFloat(s.sgpa) * 10 + 1e-9) / 10);
    if (sem === 1) {
      // not in the NIF at all → from the Learner file
      assert.equal(r.from, 'data');
      assert.equal(v('E' + x), 'Student ' + EN(n));
      assert.equal(v('J' + x), s.email);
      assert.equal(v('L' + x), String(s.phone));
      assert.equal(v('M' + x), s.aadhaar);
      assert.equal(v('O' + x), dmy(s.dob));
      assert.equal(v('A' + x), undefined);
    } else {
      // has a Sem 1 row → identity copied from it; no Learner file for Sem 2 → no personal details
      assert.equal(r.from, 'nif');
      assert.deepEqual(r.template, { sheet: '2024-2025', row: 2 + n });
      assert.equal(v('A' + x), 'NIF-G');
      assert.equal(v('F' + x), 'APP/' + n);
      assert.equal(v('E' + x), 'Student ' + EN(n));
      assert.equal(v('J' + x), undefined);
    }
  });
});

test('v2: the filled NIF is unchanged by the new feature (no rows added, same cells as before)', async () => {
  const { nifBytes, res, main, truth } = await setup();
  const a = XLSX.read(nifBytes, { type: 'array' }), b = XLSX.read(main, { type: 'array' });
  for (const n of a.SheetNames) assert.equal(b.Sheets[n]['!ref'], a.Sheets[n]['!ref'], `${n}: no rows added`);
  const ws = b.Sheets['2024-2025'];
  for (const [r, n] of [[3, 1], [4, 2], [5, 3], [6, 7]]) {
    const s = truth[1].get(EN(n));
    assert.equal(ws['J' + r].v, s.email, `row ${r}`);
    assert.equal(ws['AG' + r].v, s.marks.reduce((x, y) => x + y, 0));
  }
  assert.deepEqual(res.applied.refused, []);
  assert.equal(res.applied.written, res.plan.writes.length);
});
