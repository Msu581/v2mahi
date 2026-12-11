'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const PL = require('../../js/pipeline.js');

const LH = ['PROGRAM_NAME', 'DEPARTMENT_NAME', 'CONTACT_EMAIL', 'DATE_OF_BIRTH', 'GENDER', 'ENROLLMENT_NO', 'REGISTRATION_NO', 'COURSE_NAME__1', 'SUBJ_NAME__1__1'];
const MH = ['NAME', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];

function lrow(en, sem = 'First Semester', email = en + '@x.com') {
  return ['Bachelor of Vocation', 'Fashion Design', email, 38842, 'F', en, en, sem, 'S'];
}

test('groupSourceFiles: sem from folder, kind from headers, nested learner/marks folders', () => {
  const g = PL.groupSourceFiles([
    { path: 'BVoc/Sem 1/Learner/l.xlsx', rows: [LH, lrow(1)] },
    { path: 'BVoc/Sem 1/Marks/m.xlsx', rows: [MH, ['A', '1', '600', '23', '7.5', 'S', 80, 40]] },
    { path: 'BVoc/sem-2/x.xlsx', rows: [LH, lrow(2, 'Second Semester')] },
    { path: 'BVoc/sem-2/notes.xlsx', rows: [['foo', 'bar'], [1, 2]] },
    { path: 'BVoc/loose/l.xlsx', rows: [LH, lrow(3, 'Third Semester')] }, // sem from data
  ]);
  assert.deepEqual(Object.keys(g.sems).map(Number).sort(), [1, 2, 3]);
  assert.equal(g.sems[1].learner.length, 1);
  assert.equal(g.sems[1].marks.length, 1);
  assert.equal(g.sems[2].learner.length, 1);
  assert.equal(g.sems[2].marks.length, 0);
  assert.ok(g.ignored.some(i => /notes\.xlsx/.test(i.path)));
});

test('groupSourceFiles warns when folder sem and file content disagree', () => {
  const g = PL.groupSourceFiles([{ path: 'B/Sem 1/l.xlsx', rows: [LH, lrow(1, 'Second Semester')] }]);
  assert.ok(g.warnings.some(w => /Sem 1/.test(w) && /2/.test(w)));
  assert.equal(g.sems[1].learner.length, 1, 'folder name wins');
});

test('buildSources merges several files per sem and detects programs', () => {
  const g = PL.groupSourceFiles([
    { path: 'B/Sem 1/a.xlsx', rows: [LH, lrow(1)] },
    { path: 'B/Sem 1/b.xlsx', rows: [LH, lrow(2)] },
    { path: 'B/Sem 1/m.xlsx', rows: [MH, ['A', '1', '600', '23', '7.5', 'S', 80, 40]] },
  ]);
  const s = PL.buildSources(g, [1]);
  assert.equal(s.sources[1].learner.size, 2);
  assert.equal(s.sources[1].marks.size, 1);
  assert.deepEqual(s.programs, ['Bachelor of Vocation in Fashion Design']);
  assert.ok(s.report[1].missingColumns.includes('aadhaar'));
});

test('buildSources: same student in two learner files with different data → dropped + error', () => {
  const g = PL.groupSourceFiles([
    { path: 'B/Sem 1/a.xlsx', rows: [LH, lrow(1)] },
    { path: 'B/Sem 1/b.xlsx', rows: [LH, lrow(1, 'First Semester', 'other@x.com')] },
  ]);
  const s = PL.buildSources(g, [1]);
  assert.equal(s.sources[1].learner.has('1'), false);
  assert.ok(s.errors.some(e => /\b1\b/.test(e)));
});

test('buildSources only includes selected sems', () => {
  const g = PL.groupSourceFiles([
    { path: 'B/Sem 1/a.xlsx', rows: [LH, lrow(1)] },
    { path: 'B/Sem 2/a.xlsx', rows: [LH, lrow(2, 'Second Semester')] },
  ]);
  const s = PL.buildSources(g, [2]);
  assert.deepEqual(Object.keys(s.sources), ['2']);
});

test('findHeaderRow finds the row containing "Enrolment No"', () => {
  const fake = { rowNumbers: () => [1, 2, 3], row: r => (r === 2 ? { H: 'Enrolment No', D: 'Current Program Name' } : { S: 'Sem Credits' }) };
  assert.equal(PL.findHeaderRow(fake), 2);
});

test('buildSources: names for new rows come from Learner first, Marks only fills gaps', () => {
  const LH2 = ['PROGRAM_NAME', 'FIRST_NAME', 'LAST_NAME', 'CONTACT_EMAIL', 'ENROLLMENT_NO', 'REGISTRATION_NO', 'COURSE_NAME__1', 'SUBJ_NAME__1__1'];
  const g = PL.groupSourceFiles([
    { path: 'B/Sem 1/l.xlsx', rows: [LH2, ['B.Voc', 'Asha', 'Rao', 'a@x', 1, 'R1', 'First Semester', 'S']] },
    { path: 'B/Sem 1/m.xlsx', rows: [MH, ['Asha R null', '1', '600', '23', '7.5', 'S', 80, 40], ['Marks Only null', '2', '600', '23', '7.5', 'S', 80, 40]] },
  ]);
  const s = PL.buildSources(g, [1]);
  assert.deepEqual(s.sources[1].info.get('1'), { name: 'Asha Rao', enrolment: 1, regNo: 'R1' });
  assert.deepEqual(s.sources[1].info.get('2'), { name: 'Marks Only', enrolment: '2' });
});

test('buildSources: names survive the Normal + Remaining merge; students in both folders get none', () => {
  const LH2 = ['PROGRAM_NAME', 'FIRST_NAME', 'CONTACT_EMAIL', 'ENROLLMENT_NO', 'REGISTRATION_NO', 'COURSE_NAME__1', 'SUBJ_NAME__1__1'];
  const g = PL.groupSourceFiles([
    { path: 'B/Sem 1/Learner/l.xlsx', rows: [LH2, ['B.Voc', 'Normal One', 'a@x', 1, 1, 'First Semester', 'S'], ['B.Voc', 'Both', 'c@x', 3, 3, 'First Semester', 'S']] },
    { path: 'B/Sem 1/Learner/Remaining/l.xlsx', rows: [LH2, ['B.Voc', 'Rem Two', 'b@x', 2, 2, 'First Semester', 'S'], ['B.Voc', 'Both', 'c@x', 3, 3, 'First Semester', 'S']] },
  ]);
  const s = PL.buildSources(g, [1]);
  assert.equal(s.sources[1].info.get('1').name, 'Normal One');
  assert.equal(s.sources[1].info.get('2').name, 'Rem Two');
  assert.equal(s.sources[1].info.has('3'), false, 'held back');
});
