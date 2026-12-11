'use strict';
// Normal / Remaining folders inside each Sem, and the alternative marks layout (EXAM_CENTER / GRADE_LETTER / obtainedScore / result).
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../../js/core.js');

test('CATEGORIES: only Normal and Remaining', () => {
  assert.deepEqual(C.CATEGORIES, ['NORMAL', 'REMAINING']);
});

test('categoryFromPath: Learner / Remaining and Marks / Marks Template Remaining folders', () => {
  const cases = {
    'BVoc ID/Sem 1/Learner/Learner Data.xlsx': 'NORMAL',
    'BVoc ID/Sem 1/Learner/Remaining/Learner Data_Remaining.xlsx': 'REMAINING',
    'BVoc ID/Sem 1/Learner Data/Reamining/Learner Data_Remaining.xlsx': 'REMAINING', // typo folder
    'BVoc ID/Sem 1/Marks/Marks_Template.xlsx': 'NORMAL',
    'BVoc ID/Sem 1/Marks/Marks Template Remaining/Marks_Template.xlsx': 'REMAINING',
    'BVoc ID/Sem 1/Marks Template/Remaining/Marks_Template _Remaining.xlsx': 'REMAINING',
    'BVoc ID/Sem 1/Marks_Template.xlsx': 'NORMAL', // old flat layout
  };
  for (const [p, want] of Object.entries(cases)) assert.equal(C.categoryFromPath(p).category, want, p);
});

test('categoryFromPath: spelling variants; LE / New folders are treated as Normal', () => {
  for (const f of ['Remaning', 'Remianing', 'REMAINING STUDENTS', 'remaining-data']) {
    assert.equal(C.categoryFromPath(`P/Sem 3/${f}/a.xlsx`).category, 'REMAINING', f);
  }
  assert.equal(C.categoryFromPath('P/Sem 3/LE/a.xlsx').category, 'NORMAL');
  assert.equal(C.categoryFromPath('P/Sem 3/New/a.xlsx').category, 'NORMAL');
  assert.equal(C.categoryFromPath('P/Sem 3/Marks/Remarks.xlsx').category, 'NORMAL');
  // folders above the Sem folder are ignored
  assert.equal(C.categoryFromPath('Remaining batch/Sem 1/Marks/Marks_Template.xlsx').category, 'NORMAL');
});

test('categoryFromPath: file name decides only when the folders say nothing', () => {
  assert.equal(C.categoryFromPath('Sem 1/Marks_Template _Remaining.xlsx').category, 'REMAINING');
  const r = C.categoryFromPath('Sem 1/Remaining/Marks_Template.xlsx');
  assert.equal(r.category, 'REMAINING');
  assert.equal(r.fileNameSays, null);
});

test('toNumber rejects NaN text', () => {
  assert.equal(C.toNumber('NaN'), null);
  assert.equal(C.toNumber(NaN), null);
});

test('extractMarks: standard layout', () => {
  const h = ['ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01', 'SUBJ_NAME__02', 'OBT_CREDS_TH__02', 'CRD_POINT_TH__02'];
  const r = C.extractMarks([h, ['22071010031008', '600', '18', '7.30', 'Basic Materials - I', 79, 21, 'Construction Techniques - I', 82, 32]]);
  assert.deepEqual(r.records.get('22071010031008'), { totCredits: 18, maxMarks: 600, obtMarks: 161, creditPoints: 53, sgpa: 7.3 });
  assert.deepEqual(r.warnings, []);
  assert.deepEqual(r.layout, { standard: 1, newLayout: 0 });
});

test('extractMarks: rows with no subject names in any layout are flagged', () => {
  const h = ['ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];
  const r = C.extractMarks([h, ['1', 'NaN', '', '7.30', '', '', ''], ['2', 'NaN', '', '8', '', '', '']]);
  assert.match(r.warnings[0], /^2 row\(s\) have no subject names/);
  assert.deepEqual(r.records.get('1'), { totCredits: null, maxMarks: null, obtMarks: null, creditPoints: null, sgpa: 7.3 });
});

// ---------- fill plan: students held back (in both Normal and Remaining) ----------
const COLS = { program: 'D', regNo: 'G', enrolment: 'H', sem: 'R', email: 'J', sgpa: 'AI' };
const P = 'Bachelor of Vocation in Interior Design';

test('buildFillPlan: rows of held-back students are listed, not filled', () => {
  const rows = [
    { r: 3, cells: { D: P, H: 1, R: 1 } },
    { r: 4, cells: { D: P, H: 2, R: 1 } },
  ];
  const sources = { 1: { learner: new Map([['2', { email: 'b@x' }]]), marks: new Map() } };
  const pending = { 1: new Set(['1']) };
  const plan = C.buildFillPlan({ rows, cols: COLS, program: P, sources, sems: [1], pending });
  assert.equal(plan.writes.some(w => w.row === 3), false);
  assert.deepEqual(plan.pendingRows, [{ row: 3, sem: 1, key: '1' }]);
  assert.equal(plan.nifRowsWithoutData.some(x => x.row === 3), false);
  assert.ok(plan.writes.some(w => w.row === 4));
  assert.equal(plan.stats.rowsPending, 1);
});

// ---------- New export layout ----------
// Header list as in the real Marks_Template_New.xlsx (subject block repeated per subject)
function newHeaders(n) {
  const h = ['NAME', 'EMAIL', 'ENROLLMENT_NO', 'HALL_ADMIT_NO', 'EXAM_CENTER', 'GRAND_TTL_MARKS', 'TOTAL_OBT_MARKS',
    'TOTAL_OBT_CREDITS', 'CREDIT_POINT', 'GRADE_LETTER', 'DIVISION', 'SGPA',
    'SUBJ_NAME__01', 'SUBJ_CODE__01', 'MAX_MARKS_TH__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];
  for (let i = 1; i <= n; i++) {
    const k = String(i).padStart(2, '0');
    h.push('moduleId__' + k, 'name__' + k, 'totalScore__' + k, 'obtainedScore__' + k, 'gradeLetter__' + k, 'pointer__' + k, 'result__' + k);
  }
  return h;
}
const NEW_ROW = ['Akshat Vishwakarma null', 'a@x.com', '22071010031008', null, '75.8', 'NaN', '18', null, null, '600', '8-10-0', '7.30',
  '', '', '', '', '',
  'IDL100', 'Basics Of Interior Design - Concept', '3-0-0', 72, 'B+', 7, 21,
  'IDL101', 'Basic Materials - I', '3-0-0', 79, 'B+', 7, 21,
  'IDP102', 'Visual Communication: Technical Drawings', '0-4-0', 82, 'A', 8, 32,
  'IDL103', 'Evolution Of Design: Europe', '2-0-0', 73, 'B+', 7, 14,
  'IDP100', 'Basics Of Interior Design - Applied', '0-2-0', 67, 'B', 6, 12,
  'IDP104', 'Construction Techniques - I', '0-4-0', 82, 'A', 8, 32];

test('New layout: GRADE_LETTER = max marks, TOTAL_OBT_MARKS = credits, obtainedScore/result summed, SGPA rounded', () => {
  const r = C.extractMarks([newHeaders(6), NEW_ROW]);
  assert.deepEqual(r.records.get('22071010031008'), { totCredits: 18, maxMarks: 600, obtMarks: 455, creditPoints: 132, sgpa: 7.3 });
  assert.deepEqual(r.layout, { standard: 0, newLayout: 1 });
  assert.ok(r.notes.some(n => /New layout/.test(n)));
  assert.deepEqual(r.errors, []);
});

test('New layout: EXAM_CENTER (percentage) and GRAND_TTL_MARKS (NaN) are never used', () => {
  const row = NEW_ROW.slice();
  row[4] = '99.9'; row[5] = '12345';
  const r = C.extractMarks([newHeaders(6), row]);
  assert.equal(r.records.get('22071010031008').maxMarks, 600);
});

test('New layout: duplicate subject name counted once, blank slots ignored', () => {
  const h = newHeaders(3);
  const row = ['N', 'e', '2', null, '', 'NaN', '6', null, null, '200', '', '6', '', '', '', '', '',
    'M1', 'Sub A', '3-0-0', 50, 'B', 6, 18, 'M2', ' sub a', '3-0-0', 99, 'O', 10, 30, '', '', '', '', '', '', ''];
  const r = C.extractMarks([h, row]);
  assert.deepEqual(r.records.get('2'), { totCredits: 6, maxMarks: 200, obtMarks: 50, creditPoints: 18, sgpa: 6 });
  assert.ok(r.warnings.some(w => /duplicate subject/i.test(w)));
});

test('New layout: blank GRADE_LETTER / TOTAL_OBT_MARKS stay empty (no guessing)', () => {
  const row = NEW_ROW.slice();
  row[6] = ''; row[9] = '';
  const r = C.extractMarks([newHeaders(6), row]);
  const rec = r.records.get('22071010031008');
  assert.equal(rec.totCredits, null);
  assert.equal(rec.maxMarks, null);
  assert.equal(rec.obtMarks, 455);
});

test('standard rows keep the standard columns even if the file also has name__ columns', () => {
  const h = newHeaders(1);
  const std = ['S', 'e', '10', null, '50', '600', '999', '20', null, 'A+', '', '7', 'Sub X', 'C', 100, 70, 28, 'M', 'ignored', '3-0-0', 1, 'F', 0, 0];
  const r = C.extractMarks([h, std, NEW_ROW.slice(0, 17).concat(NEW_ROW.slice(17, 24))]);
  assert.deepEqual(r.records.get('10'), { totCredits: 20, maxMarks: 600, obtMarks: 70, creditPoints: 28, sgpa: 7 });
  assert.deepEqual(r.records.get('22071010031008'), { totCredits: 18, maxMarks: 600, obtMarks: 72, creditPoints: 21, sgpa: 7.3 });
  assert.deepEqual(r.layout, { standard: 1, newLayout: 1 });
});

test('classifyHeaders: a New-layout file is a marks file', () => {
  assert.equal(C.classifyHeaders(newHeaders(6)), 'marks');
});

// ---------- unmatched students carry their folder ----------
test('buildFillPlan: unmatched students carry their folder(s) and where else they are in the sheet', () => {
  const rows = [
    { r: 3, cells: { D: P, H: 5, R: 3 } },
    { r: 5, cells: { D: P, H: 6, R: 1 } },
  ];
  const sources = { 1: {
    learner: new Map([['5', { email: 'r@x' }], ['6', { email: 'n@x' }]]),
    marks: new Map(),
    categoryOf: new Map([['5', ['REMAINING']], ['6', ['NORMAL']]]),
  } };
  const plan = C.buildFillPlan({ rows, cols: COLS, program: P, sources, sems: [1] });
  const u = plan.unmatched.find(x => x.key === '5');
  assert.deepEqual(u.categories, ['REMAINING']);
  assert.deepEqual(u.elsewhere, [{ row: 3, sem: 3, program: P }]);
  assert.equal(plan.writes.some(w => w.row === 3), false);
});
