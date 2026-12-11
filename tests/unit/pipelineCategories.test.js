'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const PL = require('../../js/pipeline.js');

const LH = ['PROGRAM_NAME', 'DEPARTMENT_NAME', 'CONTACT_EMAIL', 'GENDER', 'ENROLLMENT_NO', 'REGISTRATION_NO', 'COURSE_NAME__1'];
const MH = ['NAME', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];
const L = (en, email = en + '@x.com') => ['Bachelor of Vocation', 'Interior Design', email, 'F', en, en, 'First Semester'];
const M = (en, sgpa = '7', obt = 70) => ['N', String(en), '600', '18', sgpa, 'Sub', obt, 21];

function files(spec) {
  return Object.entries(spec).map(([path, data]) => ({ path, rows: [/Marks/.test(path) ? MH : LH, ...data] }));
}

test('groupSourceFiles tags files as Normal or Remaining', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Learner/l.xlsx': [L(1)],
    'P/Sem 1/Learner/Remaining/r.xlsx': [L(2)],
    'P/Sem 1/Marks/m.xlsx': [M(1)],
    'P/Sem 1/Marks/Marks Template Remaining/r.xlsx': [M(2)],
  }));
  const s = g.sems[1];
  assert.deepEqual(s.learner.map(f => f.category).sort(), ['NORMAL', 'REMAINING']);
  assert.deepEqual(s.marks.map(f => f.category).sort(), ['NORMAL', 'REMAINING']);
  assert.deepEqual(PL.categoriesInSem(s), ['NORMAL', 'REMAINING']);
});

test('buildSources: Normal and Remaining students are combined when they do not overlap', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Learner/l.xlsx': [L(1)],
    'P/Sem 1/Learner/Remaining/r.xlsx': [L(2)],
    'P/Sem 1/Marks/m.xlsx': [M(1)],
    'P/Sem 1/Marks/Remaining/r.xlsx': [M(2)],
  }));
  const s = PL.buildSources(g, [1]);
  assert.deepEqual([...s.sources[1].learner.keys()].sort(), ['1', '2']);
  assert.deepEqual([...s.sources[1].marks.keys()].sort(), ['1', '2']);
  assert.deepEqual(s.duplicates, []);
  assert.equal(s.report[1].categories.REMAINING.learnerStudents, 1);
  assert.deepEqual(s.sources[1].categoryOf.get('2'), ['REMAINING']);
});

test('buildSources: same enrollment in Normal and Remaining (different data) → error case, held back', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Learner/l.xlsx': [L(7, 'normal@x'), L(8)],
    'P/Sem 1/Learner/Remaining/r.xlsx': [L(7, 'rem@x')],
    'P/Sem 1/Marks/m.xlsx': [M(7, '6.5', 60), M(8)],
    'P/Sem 1/Marks/Remaining/r.xlsx': [M(7, '7.4', 74)],
  }));
  const s = PL.buildSources(g, [1]);
  assert.equal(s.duplicates.length, 1);
  const d = s.duplicates[0];
  assert.equal(d.sem, 1);
  assert.equal(d.key, '7');
  assert.deepEqual(d.in, { learner: ['NORMAL', 'REMAINING'], marks: ['NORMAL', 'REMAINING'] });
  assert.deepEqual(d.differs, { learner: true, marks: true });
  assert.equal(d.categories[0].learner.email, 'normal@x');
  assert.equal(d.categories[1].marks.sgpa, 7.4);
  assert.equal(s.sources[1].learner.has('7'), false);
  assert.equal(s.sources[1].marks.has('7'), false);
  assert.ok(s.pending[1].has('7'));
  assert.ok(s.sources[1].learner.has('8'), 'other students unaffected');
  assert.ok(s.errors.some(e => /7/.test(e) && /Normal and Remaining/.test(e)));
});

test('buildSources: same enrollment with IDENTICAL data in both is still an error case', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Learner/l.xlsx': [L(7)],
    'P/Sem 1/Learner/Remaining/r.xlsx': [L(7)],
  }));
  const s = PL.buildSources(g, [1]);
  assert.equal(s.duplicates.length, 1);
  assert.deepEqual(s.duplicates[0].differs, { learner: false, marks: false });
  assert.ok(s.pending[1].has('7'));
  assert.equal(s.sources[1].learner.has('7'), false);
});

test('buildSources: overlap only in Marks (learner only in Normal) → error case', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Learner/l.xlsx': [L(7)],
    'P/Sem 1/Marks/m.xlsx': [M(7)],
    'P/Sem 1/Marks/Remaining/r.xlsx': [M(7, '9')],
  }));
  const s = PL.buildSources(g, [1]);
  assert.deepEqual(s.duplicates[0].in, { learner: ['NORMAL'], marks: ['NORMAL', 'REMAINING'] });
  assert.ok(s.pending[1].has('7'));
});

test('buildSources: learner in Normal, marks in Remaining (each once) → error case too', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Learner/l.xlsx': [L(7)],
    'P/Sem 1/Marks/Remaining/r.xlsx': [M(7)],
  }));
  const s = PL.buildSources(g, [1]);
  assert.equal(s.duplicates.length, 1);
  assert.deepEqual(s.duplicates[0].in, { learner: ['NORMAL'], marks: ['REMAINING'] });
});

test('buildSources: identical duplicate rows inside one file are fine', () => {
  const g = PL.groupSourceFiles(files({ 'P/Sem 1/Learner/Remaining/r.xlsx': [L(7), L(7), L(8), L(8)] }));
  const s = PL.buildSources(g, [1]);
  assert.equal(s.sources[1].learner.size, 2);
  assert.deepEqual(s.errors, []);
  assert.deepEqual(s.duplicates, []);
});

test('buildSources: a Sem may have only Normal, only Remaining, or both', () => {
  const g = PL.groupSourceFiles(files({
    'P/Sem 1/Marks/m.xlsx': [M(1)],
    'P/Sem 2/Learner/Remaining/l.xlsx': [L(2)],
    'P/Sem 2/Marks/Remaining/m.xlsx': [M(2)],
  }));
  const s = PL.buildSources(g, [1, 2]);
  assert.equal(s.sources[1].marks.size, 1);
  assert.ok(s.warnings.some(w => /Sem 1/.test(w) && /no Learner/i.test(w)));
  assert.deepEqual(Object.keys(s.report[2].categories), ['REMAINING']);
  assert.equal(s.sources[2].learner.size, 1);
});

test('buildSources: New-layout marks file in Remaining is read', () => {
  const h = ['ENROLLMENT_NO', 'EXAM_CENTER', 'GRAND_TTL_MARKS', 'TOTAL_OBT_MARKS', 'GRADE_LETTER', 'SGPA', 'SUBJ_NAME__01',
    'name__01', 'obtainedScore__01', 'result__01', 'name__02', 'obtainedScore__02', 'result__02'];
  const g = PL.groupSourceFiles([{ path: 'P/Sem 1/Marks/Remaining/m.xlsx', rows: [h, ['5', '70.5', 'NaN', '6', '200', '7.25', '', 'A', 70, 21, 'B', 71, 24]] }]);
  const s = PL.buildSources(g, [1]);
  assert.deepEqual(s.sources[1].marks.get('5'), { totCredits: 6, maxMarks: 200, obtMarks: 141, creditPoints: 45, sgpa: 7.3 });
  assert.ok(s.notes.some(n => /Sem 1 Remaining/.test(n) && /New layout/.test(n)));
});
