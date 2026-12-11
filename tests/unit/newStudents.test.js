'use strict';
// Students who have Learner/Marks data for a sem but no row for that sem in the NIF sheet
// → a row for a separate "new students" workbook (same columns, Academic Session left empty).
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../../js/core.js');

const P = 'Bachelor of Vocation in Fashion Design';
const HEADER = { A: 'Partner', B: 'School', C: 'Academic Session', D: 'Current Program Name', E: 'Candidate Name',
  F: 'Application No', G: 'Reg No', H: 'Enrolment No', I: 'Old Reg no', J: 'Personal Email ID', K: 'MSU Email ID',
  L: 'Contact No', M: 'Aadhaar No', N: 'Gender', O: 'DOB', P: 'ABC Name', Q: 'ABC ID', R: 'Sem', S: 'Tot Sem Credits',
  T: 'Regular Exam Month and Year ', V: 'Pass / Fail / Absent in Regular Exam', AF: 'Sem Max Marks',
  AG: 'Sem Obatined Marks', AH: 'Credit Point Eraned', AI: 'Final SGPA', AM: 'Gradesheet Srl No' };
const COLS = C.findTargetColumns(HEADER).cols;

const L = (email, extra = {}) => ({ email, contactNo: '9000000001', abcId: 'ABC1', dob: '01-02-2004', aadhaar: '111122223333', gender: 'F', ...extra });
const M = { totCredits: 20, maxMarks: 600, obtMarks: 512, creditPoints: 176, sgpa: 8.8 };

// existing NIF rows of student 501 in other sheets / sems
function nifRow(sheet, row, cells) { return { sheet, row, cells: { D: P, ...cells } }; }
function indexOf(entries) {
  const idx = new Map();
  for (const e of entries) {
    for (const k of new Set([C.normalizeKey(e.cells.H), C.normalizeKey(e.cells.G)].filter(Boolean))) {
      if (!idx.has(k)) idx.set(k, []);
      idx.get(k).push({ ...e, program: e.cells.D, sem: C.parseSemFromText(e.cells.R), cols: COLS });
    }
  }
  return idx;
}

const OLD_501 = { A: 'NIF-G', B: 'School of Design', C: '2023 - 2024', E: 'Abc Kumar', F: 'MSU/2023/1', G: 501, H: 501, I: 'OLD1',
  J: 'abc@old.com', K: 'abc@msu.edu', L: null, P: 'ABC KUMAR', R: 4, S: 22, T: "Jun'2024", V: 'Pass', AI: 7.7, AM: 'WIP' };

function baseArgs(over = {}) {
  return {
    program: P, sheetName: '2024-2025', headerCells: HEADER, cols: COLS,
    unmatched: [{ key: '501', sem: 5, inLearner: true, inMarks: true, otherRowsHere: [] }],
    sources: { 5: { learner: new Map([['501', L('abc@new.com')]]), marks: new Map([['501', M]]), info: new Map([['501', { name: 'Abc Kumar', enrolment: 501, regNo: 501 }]]) } },
    index: indexOf([nifRow('2023-2024', 40, { ...OLD_501, R: 3, S: 21 }), nifRow('2023-2024', 41, OLD_501)]),
    ...over,
  };
}

test('planNewRows: student found in NIF for other sems → row copied from their existing row, Academic Session empty', () => {
  const out = C.planNewRows(baseArgs());
  assert.equal(out.rows.length, 1);
  assert.equal(out.skipped.length, 0);
  const r = out.rows[0];
  assert.equal(r.key, '501');
  assert.equal(r.sem, 5);
  assert.equal(r.from, 'nif');
  assert.deepEqual(r.template, { sheet: '2023-2024', row: 41 }, 'latest sem row is the template');
  const v = col => (r.cells[col] ? r.cells[col].value : undefined);
  const t = col => (r.cells[col] ? r.cells[col].type : undefined);
  // identity columns copied as-is (numbers stay numbers)
  assert.equal(v('A'), 'NIF-G');
  assert.equal(v('B'), 'School of Design');
  assert.equal(v('D'), P);
  assert.equal(v('E'), 'Abc Kumar');
  assert.equal(v('F'), 'MSU/2023/1');
  assert.equal(v('G'), 501); assert.equal(t('G'), 'number');
  assert.equal(v('H'), 501); assert.equal(t('H'), 'number');
  assert.equal(v('I'), 'OLD1');
  assert.equal(v('K'), 'abc@msu.edu');
  assert.equal(v('P'), 'ABC KUMAR');
  // Academic Session left empty
  assert.equal(r.cells.C, undefined);
  // personal details: existing NIF value kept, empty ones taken from the Learner file
  assert.equal(v('J'), 'abc@old.com');
  assert.equal(v('L'), '9000000001'); assert.equal(t('L'), 'string');
  assert.equal(v('M'), '111122223333');
  assert.equal(v('N'), 'F');
  assert.equal(v('O'), '01-02-2004');
  assert.equal(v('Q'), 'ABC1');
  // sem + marks from the data
  assert.equal(v('R'), 5); assert.equal(t('R'), 'number');
  assert.equal(v('S'), 20);
  assert.equal(v('AF'), 600);
  assert.equal(v('AG'), 512);
  assert.equal(v('AH'), 176);
  assert.equal(v('AI'), 8.8);
  // sem-specific columns of the old row are NOT copied
  assert.equal(r.cells.T, undefined);
  assert.equal(r.cells.V, undefined);
  assert.equal(r.cells.AM, undefined);
});

test('planNewRows: student not in the NIF at all → row built from the Learner file', () => {
  const out = C.planNewRows(baseArgs({ index: new Map() }));
  const r = out.rows[0];
  assert.equal(r.from, 'data');
  assert.equal(r.template, null);
  assert.equal(r.cells.D.value, P);
  assert.equal(r.cells.E.value, 'Abc Kumar');
  assert.equal(r.cells.G.value, 501);
  assert.equal(r.cells.H.value, 501);
  assert.equal(r.cells.J.value, 'abc@new.com');
  assert.equal(r.cells.R.value, 5);
  assert.equal(r.cells.AI.value, 8.8);
  assert.equal(r.cells.A, undefined);
  assert.equal(r.cells.C, undefined);
});

test('planNewRows: long digit-only enrolment text becomes a number like the NIF sheet', () => {
  const a = baseArgs({ index: new Map() });
  a.sources[5].info.set('501', { name: 'X', enrolment: '22071010063003', regNo: '22071010063003' });
  const r = C.planNewRows(a).rows[0];
  assert.equal(r.cells.H.value, 22071010063003);
  assert.equal(r.cells.H.type, 'number');
});

test('planNewRows: already has a row for this program+sem in ANOTHER sheet → not added, reported', () => {
  const a = baseArgs();
  a.index = indexOf([nifRow('2023-2024', 41, OLD_501), nifRow('2025-2026', 9, { ...OLD_501, R: 5 })]);
  const out = C.planNewRows(a);
  assert.equal(out.rows.length, 0);
  assert.deepEqual(out.skipped, [{ key: '501', sem: 5, reason: 'inOtherSheet', where: [{ sheet: '2025-2026', row: 9, sem: 5 }] }]);
});

test('planNewRows: a row of ANOTHER program does not count as "already there", but its identity is still used', () => {
  const a = baseArgs();
  a.index = indexOf([nifRow('2024-2025', 7, { ...OLD_501, D: 'Bachelor of Design in Fashion Design', R: 5 })]);
  const out = C.planNewRows(a);
  assert.equal(out.rows.length, 1);
  assert.equal(out.rows[0].cells.D.value, P, 'program is always the selected program');
  assert.equal(out.rows[0].cells.E.value, 'Abc Kumar');
});

test('planNewRows: same-program template preferred over other-program; selected sheet preferred', () => {
  const a = baseArgs();
  a.index = indexOf([
    nifRow('2024-2025', 7, { ...OLD_501, D: 'Other Program', E: 'From other program', R: 6 }),
    nifRow('2022-2023', 3, { ...OLD_501, E: 'Old sheet', R: 1 }),
    nifRow('2024-2025', 8, { ...OLD_501, E: 'Selected sheet', R: 4 }),
  ]);
  assert.equal(C.planNewRows(a).rows[0].cells.E.value, 'Selected sheet');
});

test('planNewRows: marks-only student (no Learner file) → name from Marks NAME without trailing "null"', () => {
  const a = baseArgs({ index: new Map() });
  a.sources[5].learner = new Map();
  a.sources[5].info = new Map([['501', { name: 'Abc Kumar', enrolment: '501', regNo: null }]]);
  a.unmatched[0].inLearner = false;
  const r = C.planNewRows(a).rows[0];
  assert.equal(r.cells.E.value, 'Abc Kumar');
  assert.equal(r.cells.J, undefined);
  assert.equal(r.cells.G, undefined);
  assert.equal(r.cells.AI.value, 8.8);
});

test('planNewRows: rows sorted by sem then enrollment; one row per student per sem', () => {
  const a = baseArgs({ index: new Map() });
  const info = new Map([['502', { name: 'B' }], ['501', { name: 'A' }]]);
  a.sources = {
    5: { learner: new Map([['502', L('b')], ['501', L('a')]]), marks: new Map(), info },
    6: { learner: new Map([['501', L('a')]]), marks: new Map(), info },
  };
  a.unmatched = [
    { key: '501', sem: 6, inLearner: true, inMarks: false },
    { key: '502', sem: 5, inLearner: true, inMarks: false },
    { key: '501', sem: 5, inLearner: true, inMarks: false },
  ];
  const out = C.planNewRows(a);
  assert.deepEqual(out.rows.map(r => r.key + '/' + r.sem), ['501/5', '502/5', '501/6']);
});

test('extractLearner / extractMarks also return name + numbers for new rows', () => {
  const lr = C.extractLearner([
    ['FIRST_NAME', 'LAST_NAME', 'ENROLLMENT_NO', 'REGISTRATION_NO', 'CONTACT_EMAIL'],
    ['Abc', 'Kumar', 22071010063003, '22071010063003', 'a@x'],
    ['Solo', null, 7, null, 'b@x'],
  ]);
  assert.deepEqual(lr.info.get('22071010063003'), { name: 'Abc Kumar', enrolment: 22071010063003, regNo: '22071010063003' });
  assert.deepEqual(lr.info.get('7'), { name: 'Solo', enrolment: 7, regNo: null });
  assert.deepEqual(lr.records.get('7'), { email: 'b@x', contactNo: null, abcId: null, dob: null, aadhaar: null, gender: null }, 'records unchanged');
  const mr = C.extractMarks([
    ['NAME', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'],
    ['Abc Kumar null', '501', '600', '20', '8.8', 'S1', 80, 40],
  ]);
  assert.deepEqual(mr.info.get('501'), { name: 'Abc Kumar', enrolment: '501' });
});
