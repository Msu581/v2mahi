'use strict';
// Synthetic Sem folders split into Normal and Remaining (fake students only).
const F = require('./fixtures.js');

const PROGRAM = 'Bachelor of Vocation in Interior Design';
const SUBJECTS = ['Basics Of Interior Design', 'Basic Materials - I', 'Evolution Of Design: Europe', 'Construction Techniques - I', 'Visual Communication', 'Employability Skills'];

const LH = ['PROGRAM_NAME', 'DEPARTMENT_NAME', 'FIRST_NAME', 'CONTACT_EMAIL', 'CONTACT_NUMBER', 'DATE_OF_BIRTH', 'AADHAAR_NAME', 'AADHAAR', 'ABC_ID',
  'GENDER', 'ENROLLMENT_NO', 'REGISTRATION_NO', 'COURSE_NAME__1', 'BATCH_CODE__1'];

function student(en, seed, sem = 1) {
  const marks = SUBJECTS.map((_, j) => 40 + ((seed * 13 + j * 7 + sem) % 60));
  const creds = [4, 3, 2, 4, 4, 3];
  const cps = marks.map((m, j) => creds[j] * Math.min(10, Math.floor(m / 10)));
  const cpSum = cps.reduce((a, b) => a + b, 0);
  return {
    en, sem, name: 'Student ' + en, email: `s${seed}@example.com`, phone: 9100000000 + seed, dob: 37500 + seed * 17,
    aadhaar: '55556666' + String(seed).padStart(4, '0'), abc: 'ABC' + (7000 + seed), gender: seed % 2 ? 'F' : 'M',
    marks, cps, credits: 20, sgpa: String(cpSum / 20 + 1e-14),
  };
}

function learnerAoA(list, batch) {
  return [LH, ...list.map(s => ['Bachelor of Vocation', 'Interior Design', s.name, s.email, s.phone, s.dob, 'X', s.aadhaar, s.abc, s.gender,
    s.en, s.en, s.sem === 1 ? 'First Semester' : 'Second Semester', batch])];
}

function marksAoA(list) {
  const h = ['NAME', 'EMAIL', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA'];
  for (let j = 1; j <= 6; j++) {
    const n = String(j).padStart(2, '0');
    h.push('SUBJ_NAME__' + n, 'MAX_MARKS_TH__' + n, 'OBT_CREDS_TH__' + n, 'CRD_POINT_TH__' + n);
  }
  return [h, ...list.map(s => {
    const r = [s.name + ' null', s.email, String(s.en), '600', String(s.credits), s.sgpa];
    for (let j = 0; j < 6; j++) r.push(SUBJECTS[j], 100, s.marks[j], s.cps[j]);
    return r;
  })];
}

/** Same students written in the New export layout (columns as in the real Marks_Template_New.xlsx). */
function newMarksAoA(list) {
  const h = ['NAME', 'EMAIL', 'ENROLLMENT_NO', 'HALL_ADMIT_NO', 'EXAM_CENTER', 'GRAND_TTL_MARKS', 'TOTAL_OBT_MARKS',
    'TOTAL_OBT_CREDITS', 'CREDIT_POINT', 'GRADE_LETTER', 'DIVISION', 'SGPA',
    'SUBJ_NAME__01', 'SUBJ_CODE__01', 'MAX_MARKS_TH__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];
  for (let j = 1; j <= 6; j++) {
    const k = String(j).padStart(2, '0');
    h.push('moduleId__' + k, 'name__' + k, 'totalScore__' + k, 'obtainedScore__' + k, 'gradeLetter__' + k, 'pointer__' + k, 'result__' + k);
  }
  return [h, ...list.map(s => {
    const obt = s.marks.reduce((a, b) => a + b, 0);
    const r = [s.name + ' null', s.email, String(s.en), null, String(Math.round(obt / 6 * 10) / 10), 'NaN', String(s.credits), null, null, '600', '8-10-0', s.sgpa,
      '', '', '', '', ''];
    for (let j = 0; j < 6; j++) r.push('M' + j, SUBJECTS[j], '3-0-0', s.marks[j], 'B', 7, s.cps[j]);
    return r;
  })];
}

const EN = n => 230710100000 + n;

/**
 * Sem 1: Normal 1-6 (standard marks layout), Remaining 7-9 (marks in the alternative EXAM_CENTER/GRADE_LETTER layout).
 *        Student 4 is ALSO in Remaining with different data; student 5 is also in the Remaining
 *        Learner file with identical data → both are error cases (held back).
 * Sem 2: only a Normal Marks file, students 1-2.
 */
function dataset() {
  const s = n => student(EN(n), n);
  const normal = [1, 2, 3, 4, 5, 6].map(s);
  const rem = [7, 8, 9].map(s);
  const rem4 = { ...student(EN(4), 44), email: 'rem4@example.com' };
  const sem2 = [1, 2].map(n => student(EN(n), n, 2));
  const files = {
    'BVoc ID/Sem 1/Learner/Learner Data.xlsx': learnerAoA(normal, 'Sem1'),
    'BVoc ID/Sem 1/Learner/Remaining/Learner Data_Remaining.xlsx': learnerAoA([...rem, ...rem, rem4, s(5)], 'Sem1_Remaining'),
    'BVoc ID/Sem 1/Marks/Marks_Template.xlsx': marksAoA(normal),
    'BVoc ID/Sem 1/Marks/Marks Template Remaining/Marks_Template_Remaining.xlsx': newMarksAoA([...rem, rem4]),
    'BVoc ID/Sem 2/Marks/Marks_Template.xlsx': marksAoA(sem2),
  };
  const truth = { 1: new Map([...normal, ...rem].map(x => [x.en, x])), 2: new Map(sem2.map(x => [x.en, x])) };
  return { files, truth, rem4 };
}

/** NIF rows: every student for Sem 1, students 1-2 for Sem 2, plus one other-program row. */
function nifRows() {
  const rows = [];
  for (let n = 1; n <= 9; n++) rows.push({ C: '2023-2024', D: PROGRAM, E: 'Student ' + EN(n), G: EN(n), H: EN(n), R: 1 });
  rows.push({ D: PROGRAM, E: 'Student ' + EN(1), G: EN(1), H: EN(1), R: 2 });
  rows.push({ D: PROGRAM, E: 'Student ' + EN(2), G: EN(2), H: EN(2), R: 2, J: 'prefilled@x.com', AI: 1.1 });
  rows.push({ D: 'Bachelor of Design in Interior Design', E: 'Other', G: EN(1), H: EN(1), R: 1 });
  return rows;
}

module.exports = { PROGRAM, EN, dataset, nifRows, newMarksAoA, aoaToXlsx: F.aoaToXlsx, nifXlsx: F.nifXlsx };
