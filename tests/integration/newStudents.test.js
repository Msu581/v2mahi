'use strict';
// Full pipeline for the two additions, on real .xlsx bytes, checked with an independent reader (SheetJS):
//  1) students with data but no row for that sem → separate "new students" workbook, same layout, Academic Session empty
//  2) RPL sems ("1 (RPL)") filled only from "Sem 1 (RPL)" folders
const test = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const NX = require('../../js/xlsxPatch.js');
const PL = require('../../js/pipeline.js');
const F = require('../helpers/fixtures.js');
const { makeXlsx } = require('../helpers/makeXlsx.js');

const deps = { JSZip, DOMParser, XMLSerializer };
const P = F.PROGRAM;
const H1 = { S: 'Sem Credits', T: 'Regular Exam', AF: 'Sem Max Marks', AG: 'Sem Obatined Marks', AH: 'Credit Points Eraned', AI: 'SGPA' };
const en = i => 240710200000 + i;
const style = c => (['J', 'O', 'S', 'AI'].includes(c) ? 1 : 0);

function person(i, sem, sess, extra = {}) {
  return { A: 'NIF-G', B: 'School of Design', C: sess, D: P, E: 'Student ' + i, F: 'APP/' + i, G: en(i), H: en(i), K: `s${i}@msu.edu`, P: 'ABC NAME ' + i, R: sem, T: "Jun'2025", V: 'Pass', ...extra };
}

async function nif({ target, older }) {
  const sheet = rows => F.rowXml(1, H1, () => 1) + F.rowXml(2, F.NIF_HEADERS, () => 1) + rows.map((r, k) => F.rowXml(k + 3, r, style)).join('');
  return makeXlsx({ sheets: [{ name: '2023-2024', xml: sheet(older) }, { name: '2024-2025', xml: sheet(target) }] });
}

function files(list, folders) {
  const out = [];
  for (const [sem, folder] of folders) {
    out.push({ path: `BVoc FD/${folder}/Learner/l.xlsx`, rows: PL.readSourceFile(F.aoaToXlsx(F.learnerAoA(sem, list)), XLSX) });
    out.push({ path: `BVoc FD/${folder}/Marks/Marks_Template.xlsx`, rows: PL.readSourceFile(F.aoaToXlsx(F.marksAoA(sem, list)), XLSX) });
  }
  return out;
}

async function runPipeline(nifBytes, srcFiles, sems) {
  const grouped = PL.groupSourceFiles(srcFiles);
  const built = PL.buildSources(grouped, sems);
  const wb = await NX.loadWorkbook(nifBytes, deps);
  const res = await PL.run({ workbook: wb, sheetName: '2024-2025', program: P, sources: built.sources, sems });
  const main = await wb.save();
  const extra = await NX.buildNewStudentsWorkbook(nifBytes, deps, {
    sheetName: '2024-2025', headerRow: res.newStudents.headerRow, styleRows: res.newStudents.styleRows, rows: res.newStudents.rows.map(r => r.cells),
  });
  return { built, res, main, extra };
}

const dmy = serial => { const d = XLSX.SSF.parse_date_code(serial); return `${String(d.d).padStart(2, '0')}-${String(d.m).padStart(2, '0')}-${d.y}`; };

test('missing students → separate workbook with the right rows and values; main file unaffected', async () => {
  const list = F.students(); // students 1..12, sems 1 and 2
  // target sheet 2024-2025: students 1..8 for both sems, student 9 only sem 1 (sem 2 missing)
  const target = [];
  for (let i = 1; i <= 8; i++) for (const s of [1, 2]) target.push(person(i, s, '2024-2025'));
  target.push(person(9, 1, '2024-2025', { J: 'kept9@old.com' }));
  // older sheet: student 10 has Sem 2 row there (→ not "new"), student 11 only has a Sem 1 row there
  const older = [person(10, 2, '2023-2024'), person(10, 1, '2023-2024'), person(11, 1, '2023-2024')];
  const nifBytes = await nif({ target, older });
  const { res, main, extra } = await runPipeline(nifBytes, files(list, [[1, 'Sem 1'], [2, 'Sem 2']]), [1, 2]);

  // who is new / skipped
  const keys = res.newStudents.rows.map(r => r.key.slice(-2) + '/' + r.sem);
  assert.deepEqual(keys, ['12/1', '09/2', '11/2', '12/2']);
  // rows that already exist for that sem in the OTHER sheet are reported, not duplicated
  assert.deepEqual(res.newStudents.skipped.map(s => [s.key.slice(-2), s.sem, s.reason, s.where[0].sheet]),
    [['10', 1, 'inOtherSheet', '2023-2024'], ['11', 1, 'inOtherSheet', '2023-2024'], ['10', 2, 'inOtherSheet', '2023-2024']]);
  const byKey = Object.fromEntries(res.newStudents.rows.map(r => [r.key.slice(-2) + '/' + r.sem, r]));
  assert.equal(byKey['09/2'].from, 'nif');
  assert.deepEqual(byKey['09/2'].template, { sheet: '2024-2025', row: 19 });
  assert.equal(byKey['11/2'].from, 'nif');
  assert.equal(byKey['11/2'].template.sheet, '2023-2024');
  assert.equal(byKey['12/1'].from, 'data');

  // the separate workbook, read independently
  const book = XLSX.read(extra, { type: 'array' });
  assert.deepEqual(book.SheetNames, ['2024-2025']);
  const ws = book.Sheets['2024-2025'];
  const v = a => (ws[a] ? ws[a].v : undefined);
  assert.equal(v('E2'), 'Candidate Name');
  assert.equal(v('S1'), 'Sem Credits');
  assert.equal(ws['!ref'].replace(/^A1:[A-Z]+/, ''), String(2 + res.newStudents.rows.length));
  res.newStudents.rows.forEach((row, k) => {
    const r = k + 3;
    const i = Number(row.key) - 240710200000;
    const s = list.find(x => x.en === en(i) && x.sem === row.sem);
    assert.equal(v('C' + r), undefined, `Academic Session empty (row ${r})`);
    assert.equal(v('D' + r), P);
    assert.equal(v('E' + r), i === 12 ? 'Student 12' : 'Student ' + i);
    assert.equal(v('H' + r), en(i));
    assert.equal(v('G' + r), en(i));
    assert.equal(v('R' + r), row.sem);
    assert.equal(v('J' + r), i === 9 ? 'kept9@old.com' : s.email, 'existing NIF email wins, else Learner');
    assert.equal(v('L' + r), String(s.phone));
    assert.equal(v('M' + r), s.aadhaar);
    assert.equal(v('N' + r), s.gender);
    assert.equal(v('O' + r), dmy(s.dob));
    assert.equal(v('Q' + r), s.abc);
    assert.equal(v('S' + r), s.credits);
    assert.equal(v('AF' + r), 600);
    assert.equal(v('AG' + r), s.marks.reduce((a, b) => a + b, 0));
    assert.equal(v('AH' + r), s.cps.reduce((a, b) => a + b, 0));
    assert.equal(v('AI' + r), Math.round(parseFloat(s.sgpa) * 10 + 1e-9) / 10);
    assert.equal(v('T' + r), undefined, 'exam month is sem-specific → not copied');
    assert.equal(v('V' + r), undefined);
    if (row.from === 'nif') {
      assert.equal(v('A' + r), 'NIF-G');
      assert.equal(v('F' + r), 'APP/' + i);
      assert.equal(v('K' + r), `s${i}@msu.edu`);
      assert.equal(v('P' + r), 'ABC NAME ' + i);
    } else {
      assert.equal(v('A' + r), undefined);
      assert.equal(v('F' + r), undefined);
    }
  });

  // the main filled file is exactly what the old code would produce (no rows added)
  const mainWs = XLSX.read(main, { type: 'array' }).Sheets['2024-2025'];
  const origWs = XLSX.read(nifBytes, { type: 'array' }).Sheets['2024-2025'];
  assert.equal(mainWs['!ref'], origWs['!ref']);
  assert.equal(res.applied.written, res.plan.writes.length);
  assert.deepEqual(res.applied.refused, []);
});

