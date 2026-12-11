'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../../js/core.js');

test('normalizeKey: numbers, strings, floats, spaces', () => {
  assert.equal(C.normalizeKey(240710200014), '240710200014');
  assert.equal(C.normalizeKey('240710200014'), '240710200014');
  assert.equal(C.normalizeKey(' 2407 10200014 '), '240710200014');
  assert.equal(C.normalizeKey('240710200014.0'), '240710200014');
  assert.equal(C.normalizeKey(21071020016005), '21071020016005');
  assert.equal(C.normalizeKey(null), '');
  assert.equal(C.normalizeKey(undefined), '');
  assert.equal(C.normalizeKey(''), '');
  assert.equal(C.normalizeKey('abc/12'), 'ABC/12');
});

test('parseSemFromPath detects sem number from folder names', () => {
  assert.equal(C.parseSemFromPath('BVoc/Sem 1/Learner/a.xlsx'), 1);
  assert.equal(C.parseSemFromPath('BVoc/sem-6/marks/a.xlsx'), 6);
  assert.equal(C.parseSemFromPath('BVoc/SEM_3/a.xlsx'), 3);
  assert.equal(C.parseSemFromPath('BVoc/Semester 8/a.xlsx'), 8);
  assert.equal(C.parseSemFromPath('BVoc/sem2/a.xlsx'), 2);
  assert.equal(C.parseSemFromPath('BVoc/other/a.xlsx'), null);
  // the deepest sem folder wins, file name ignored when folder has it
  assert.equal(C.parseSemFromPath('Learner Data + Marks Data B.Voc FD/Sem 2/Tru_..._Sem1_x.xlsx'), 2);
});

test('parseSemFromText handles "First Semester", "Sem1", numbers', () => {
  assert.equal(C.parseSemFromText('First Semester'), 1);
  assert.equal(C.parseSemFromText('Second Semester'), 2);
  assert.equal(C.parseSemFromText('Eighth Semester'), 8);
  assert.equal(C.parseSemFromText('BVoc FD Sem1'), 1);
  assert.equal(C.parseSemFromText(4), 4);
  assert.equal(C.parseSemFromText('Sem 5'), 5);
  assert.equal(C.parseSemFromText(''), null);
  assert.equal(C.parseSemFromText(null), null);
});

test('excelRound behaves like Excel ROUND (half away from zero, fp-safe)', () => {
  assert.equal(C.excelRound(8.299999999999999, 1), 8.3);
  assert.equal(C.excelRound('8.299999999999999', 1), 8.3);
  assert.equal(C.excelRound(7.45, 1), 7.5);
  assert.equal(C.excelRound(2.25, 1), 2.3);
  assert.equal(C.excelRound(6.69999999999999, 1), 6.7);
  assert.equal(C.excelRound(1.005, 2), 1.01);
  assert.equal(C.excelRound(-2.25, 1), -2.3);
  assert.equal(C.excelRound(5, 1), 5);
  assert.equal(C.excelRound(0, 1), 0);
  assert.equal(C.excelRound(7.44, 1), 7.4);
});

test('toNumber parses numeric strings, rejects junk/blank', () => {
  assert.equal(C.toNumber('23'), 23);
  assert.equal(C.toNumber(' 82.4 '), 82.4);
  assert.equal(C.toNumber(5), 5);
  assert.equal(C.toNumber(0), 0);
  assert.equal(C.toNumber('0'), 0);
  assert.equal(C.toNumber(''), null);
  assert.equal(C.toNumber(null), null);
  assert.equal(C.toNumber('AB'), null);
  assert.equal(C.toNumber('11-12-0'), null);
});

test('formatDOB → DD-MM-YYYY from Date, Excel serial, ISO and dd/mm strings', () => {
  assert.equal(C.formatDOB(new Date(Date.UTC(2006, 4, 5))), '05-05-2006');
  assert.equal(C.formatDOB(38842), '05-05-2006'); // Excel serial for 2006-05-05
  assert.equal(C.formatDOB('2006-05-05'), '05-05-2006');
  assert.equal(C.formatDOB('2006-05-05T00:00:00.000Z'), '05-05-2006');
  assert.equal(C.formatDOB('05/05/2006'), '05-05-2006');
  assert.equal(C.formatDOB('5-5-2006'), '05-05-2006');
  assert.equal(C.formatDOB(''), null);
  assert.equal(C.formatDOB(null), null);
});

test('classifyHeaders identifies learner vs marks files', () => {
  const learnerH = ['SCHOOL_CODE', 'PROGRAM_NAME', 'CONTACT_EMAIL', 'DATE_OF_BIRTH', 'ENROLLMENT_NO', 'COURSE_NAME__1', 'SUBJ_NAME__1__1', 'SGPA__1'];
  const marksH = ['NAME', 'EMAIL', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];
  assert.equal(C.classifyHeaders(learnerH), 'learner');
  assert.equal(C.classifyHeaders(marksH), 'marks');
  assert.equal(C.classifyHeaders(['A', 'B']), null);
});

test('findSourceCol uses exact aliases only (AADHAAR_NAME is not AADHAAR)', () => {
  const h = ['AADHAAR_NAME', 'CONTACT_EMAIL', 'ABC_ID', 'MOBILE_NO'];
  assert.equal(C.findSourceCol(h, C.LEARNER_FIELDS.aadhaar), -1);
  assert.equal(C.findSourceCol(h, C.LEARNER_FIELDS.abcId), 2);
  assert.equal(C.findSourceCol(h, C.LEARNER_FIELDS.contactNo), 3);
  assert.equal(C.findSourceCol(['aadhaar'], C.LEARNER_FIELDS.aadhaar), 0);
});

test('extractLearner pulls the 6 fields keyed by enrollment (fallback reg no)', () => {
  const rows = [
    ['ENROLLMENT_NO', 'REGISTRATION_NO', 'CONTACT_EMAIL', 'CONTACT_NUMBER', 'ABC_ID', 'DATE_OF_BIRTH', 'AADHAAR', 'GENDER', 'AADHAAR_NAME'],
    [240710200014, 240710200014, 'a@x.com', 9876543210, '123456789012', new Date(Date.UTC(2006, 4, 5)), 123412341234, 'M', 'X'],
    [null, 999, 'b@x.com', '', '', '', '', 'F', ''],
    [null, null, 'nokey@x.com', '', '', '', '', 'F', ''],
  ];
  const r = C.extractLearner(rows);
  assert.equal(r.records.size, 2);
  const a = r.records.get('240710200014');
  assert.deepEqual(a, {
    email: 'a@x.com', contactNo: '9876543210', abcId: '123456789012',
    dob: '05-05-2006', aadhaar: '123412341234', gender: 'M',
  });
  const b = r.records.get('999');
  assert.equal(b.email, 'b@x.com');
  assert.equal(b.contactNo, null);
  assert.equal(b.dob, null);
  assert.equal(r.warnings.some(w => /no enrollment/i.test(w)), true);
});

test('extractLearner reports missing source columns', () => {
  const rows = [['ENROLLMENT_NO', 'CONTACT_EMAIL', 'GENDER', 'DATE_OF_BIRTH'], [1, 'a@x', 'M', '']];
  const r = C.extractLearner(rows);
  assert.deepEqual(r.missingColumns.sort(), ['aadhaar', 'abcId', 'contactNo'].sort());
});

function marksRows() {
  const h = ['NAME', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA',
    'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01',
    'SUBJ_NAME__02', 'OBT_CREDS_TH__02', 'CRD_POINT_TH__02',
    'SUBJ_NAME__03', 'OBT_CREDS_TH__03', 'CRD_POINT_TH__03'];
  return [h,
    ['A', '240710200197', '600', '23', '7.5', 'Basics', 83, 40, 'Health', 88, 24, 'Emp', 89, 24],
    ['B', '240710200206', '600', '23', '8.299999999999999', 'Basics', '87', '40', 'Health', '90', '27', '', '', ''],
    ['C', '240710200300', '600', '20', '0', 'Basics', 0, 0, 'Health', 0, 0, 'Emp', 0, 0],
    // duplicate subject name in same row counted once
    ['D', '240710200400', '600', '20', '6', 'Basics', 50, 10, 'basics ', 60, 20, 'Emp', 70, 30],
  ];
}

test('extractMarks computes totals per student', () => {
  const r = C.extractMarks(marksRows());
  const a = r.records.get('240710200197');
  assert.deepEqual(a, { totCredits: 23, maxMarks: 600, obtMarks: 260, creditPoints: 88, sgpa: 7.5 });
  const b = r.records.get('240710200206');
  assert.deepEqual(b, { totCredits: 23, maxMarks: 600, obtMarks: 177, creditPoints: 67, sgpa: 8.3 });
  const c = r.records.get('240710200300');
  assert.deepEqual(c, { totCredits: 20, maxMarks: 600, obtMarks: 0, creditPoints: 0, sgpa: 0 });
  const d = r.records.get('240710200400');
  assert.equal(d.obtMarks, 120);
  assert.equal(d.creditPoints, 40);
  assert.ok(r.warnings.some(w => /duplicate subject/i.test(w)));
});

test('extractMarks supports any number of subject slots (e.g. 10)', () => {
  const h = ['ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA'];
  const row = ['1', '1000', '40', '9'];
  for (let i = 1; i <= 10; i++) {
    const n = String(i).padStart(2, '0');
    h.push('SUBJ_NAME__' + n, 'OBT_CREDS_TH__' + n, 'CRD_POINT_TH__' + n);
    row.push('S' + i, 10, 2);
  }
  const r = C.extractMarks([h, row]);
  assert.equal(r.records.get('1').obtMarks, 100);
  assert.equal(r.records.get('1').creditPoints, 20);
});

test('extractMarks flags duplicate enrollment with different data and drops it', () => {
  const rows = marksRows();
  rows.push(['A2', '240710200197', '600', '23', '9.9', 'Basics', 1, 1, '', '', '', '', '', '']);
  const r = C.extractMarks(rows);
  assert.equal(r.records.has('240710200197'), false);
  assert.ok(r.errors.some(e => /240710200197/.test(e)));
});

test('extractMarks: all subject marks blank → obtMarks/creditPoints null', () => {
  const h = ['ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'SGPA', 'SUBJ_NAME__01', 'OBT_CREDS_TH__01', 'CRD_POINT_TH__01'];
  const r = C.extractMarks([h, ['5', '', '', '', 'X', '', '']]);
  assert.deepEqual(r.records.get('5'), { totCredits: null, maxMarks: null, obtMarks: null, creditPoints: null, sgpa: null });
});

test('programFromLearner builds "<Program> in <Department>"', () => {
  const rows = [['PROGRAM_NAME', 'DEPARTMENT_NAME', 'ENROLLMENT_NO'], ['Bachelor of Vocation', 'Fashion Design', 1]];
  assert.equal(C.programFromLearner(rows), 'Bachelor of Vocation in Fashion Design');
  assert.equal(C.programFromLearner([['X'], [1]]), null);
});

test('semFromLearner reads COURSE_NAME__1 / BATCH_CODE__1', () => {
  assert.equal(C.semFromLearner([['COURSE_NAME__1'], ['Second Semester']]), 2);
  assert.equal(C.semFromLearner([['COURSE_CODE__1'], ['BVoc FD Sem3']]), 3);
  assert.equal(C.semFromLearner([['X'], ['y']]), null);
});

test('semSelection helpers: all/odd/even', () => {
  assert.deepEqual(C.selectSems([1, 2, 3, 4, 5, 6], 'all'), [1, 2, 3, 4, 5, 6]);
  assert.deepEqual(C.selectSems([1, 2, 3, 4, 5, 6], 'odd'), [1, 3, 5]);
  assert.deepEqual(C.selectSems([1, 2, 3, 4, 5, 6], 'even'), [2, 4, 6]);
});

test('findTargetColumns locates NIF columns by header text in row 2', () => {
  const headerRow = { A: 'Partner', D: 'Current Program Name', G: 'Reg No', H: 'Enrolment No', J: 'Personal Email ID', L: 'Contact No', M: 'Aadhaar No', N: 'Gender', O: 'DOB', Q: 'ABC ID', R: 'Sem', S: 'Tot Sem Credits', AF: 'Sem Max Marks', AG: 'Sem Obatined Marks', AH: 'Credit Point Eraned', AI: 'Final SGPA' };
  const t = C.findTargetColumns(headerRow);
  assert.deepEqual(t.missing, []);
  assert.equal(t.cols.program, 'D');
  assert.equal(t.cols.enrolment, 'H');
  assert.equal(t.cols.regNo, 'G');
  assert.equal(t.cols.sem, 'R');
  assert.equal(t.cols.email, 'J');
  assert.equal(t.cols.contactNo, 'L');
  assert.equal(t.cols.aadhaar, 'M');
  assert.equal(t.cols.gender, 'N');
  assert.equal(t.cols.dob, 'O');
  assert.equal(t.cols.abcId, 'Q');
  assert.equal(t.cols.totCredits, 'S');
  assert.equal(t.cols.maxMarks, 'AF');
  assert.equal(t.cols.obtMarks, 'AG');
  assert.equal(t.cols.creditPoints, 'AH');
  assert.equal(t.cols.sgpa, 'AI');
  const t2 = C.findTargetColumns({ A: 'Partner' });
  assert.ok(t2.missing.includes('sgpa'));
});

// ---------- fill plan ----------
const COLS = { program: 'D', regNo: 'G', enrolment: 'H', sem: 'R', email: 'J', contactNo: 'L', aadhaar: 'M', gender: 'N', dob: 'O', abcId: 'Q', totCredits: 'S', maxMarks: 'AF', obtMarks: 'AG', creditPoints: 'AH', sgpa: 'AI' };
const P = 'Bachelor of Vocation in Fashion Design';
function nifRows() {
  return [
    { r: 3, cells: { D: P, G: 240710200197, H: 240710200197, R: 1 } },
    { r: 4, cells: { D: P, G: 240710200197, H: 240710200197, R: 2 } },
    { r: 5, cells: { D: P, G: 240710200206, H: 240710200206, R: 1, J: 'old@x.com', S: 23, AI: 9.9 } },
    { r: 6, cells: { D: 'Bachelor of Design in Fashion Design', G: 240710200197, H: 240710200197, R: 1 } },
    { r: 7, cells: { D: P, G: 555, H: null, R: 1 } }, // enrolment blank → match on reg no
    { r: 8, cells: { D: P, G: 240710200999, H: 240710200999, R: '1' } }, // no source data
  ];
}
function sources() {
  return {
    1: {
      learner: new Map([
        ['240710200197', { email: 'a@x.com', contactNo: null, abcId: null, dob: '05-05-2006', aadhaar: null, gender: 'M' }],
        ['240710200206', { email: 'b@x.com', contactNo: '99', abcId: null, dob: '01-01-2005', aadhaar: null, gender: 'F' }],
        ['555', { email: 'c@x.com', contactNo: null, abcId: null, dob: null, aadhaar: null, gender: 'F' }],
        ['111111', { email: 'z@x.com', contactNo: null, abcId: null, dob: null, aadhaar: null, gender: 'F' }],
      ]),
      marks: new Map([
        ['240710200197', { totCredits: 23, maxMarks: 600, obtMarks: 494, creditPoints: 172, sgpa: 7.5 }],
        ['240710200206', { totCredits: 23, maxMarks: 600, obtMarks: 516, creditPoints: 191, sgpa: 8.3 }],
      ]),
    },
  };
}

test('buildFillPlan fills only empty cells for matching program+sem+enrolment', () => {
  const plan = C.buildFillPlan({ rows: nifRows(), cols: COLS, program: P, sources: sources(), sems: [1] });
  const at = (r, c) => plan.writes.find(w => w.row === r && w.col === c);
  // row 3: everything available is written
  assert.equal(at(3, 'J').value, 'a@x.com');
  assert.equal(at(3, 'O').value, '05-05-2006');
  assert.equal(at(3, 'N').value, 'M');
  assert.equal(at(3, 'S').value, 23);
  assert.equal(at(3, 'AF').value, 600);
  assert.equal(at(3, 'AG').value, 494);
  assert.equal(at(3, 'AH').value, 172);
  assert.equal(at(3, 'AI').value, 7.5);
  assert.equal(at(3, 'L'), undefined); // null source → no write
  // row 4 is sem 2 and sem 2 not selected → untouched
  assert.equal(plan.writes.some(w => w.row === 4), false);
  // row 6 other program → untouched
  assert.equal(plan.writes.some(w => w.row === 6), false);
  // row 5: J and S and AI already filled → not written
  assert.equal(at(5, 'J'), undefined);
  assert.equal(at(5, 'S'), undefined);
  assert.equal(at(5, 'AI'), undefined);
  assert.equal(at(5, 'L').value, '99');
  const conflict = plan.kept.find(k => k.row === 5 && k.col === 'J');
  assert.equal(conflict.existing, 'old@x.com');
  assert.equal(conflict.incoming, 'b@x.com');
  assert.equal(conflict.same, false);
  const same = plan.kept.find(k => k.row === 5 && k.col === 'S');
  assert.equal(same.same, true);
  // row 7 matched via Reg No
  assert.equal(at(7, 'J').value, 'c@x.com');
  // row 8: no data in sources
  assert.ok(plan.nifRowsWithoutData.some(x => x.row === 8));
  // source student not in NIF
  assert.ok(plan.unmatched.some(u => u.key === '111111' && u.sem === 1));
  // types
  assert.equal(at(3, 'J').type, 'string');
  assert.equal(at(3, 'AI').type, 'number');
});

test('buildFillPlan ignores unselected sems even when their data is loaded', () => {
  const src = sources();
  src[2] = src[1];
  const plan = C.buildFillPlan({ rows: nifRows(), cols: COLS, program: P, sources: src, sems: [1] });
  assert.equal(plan.writes.some(w => w.row === 4), false);
  assert.equal(plan.nifRowsWithoutData.some(x => x.row === 4), false);
  assert.equal(plan.stats.rowsInScope, 4);
});

test('buildFillPlan treats whitespace-only cells as empty', () => {
  const rows = [{ r: 3, cells: { D: P, H: 240710200197, R: 1, J: '   ' } }];
  const plan = C.buildFillPlan({ rows, cols: COLS, program: P, sources: sources(), sems: [1] });
  assert.ok(plan.writes.find(w => w.row === 3 && w.col === 'J'));
});

test('buildFillPlan program match is case/space-insensitive', () => {
  const rows = [{ r: 3, cells: { D: '  bachelor of vocation in  fashion design ', H: 240710200197, R: 1 } }];
  const plan = C.buildFillPlan({ rows, cols: COLS, program: P, sources: sources(), sems: [1] });
  assert.ok(plan.writes.length > 0);
});

test('buildFillPlan warns when one student+sem matches several NIF rows', () => {
  const rows = [
    { r: 3, cells: { D: P, H: 240710200197, R: 1 } },
    { r: 9, cells: { D: P, H: 240710200197, R: 1 } },
  ];
  const plan = C.buildFillPlan({ rows, cols: COLS, program: P, sources: sources(), sems: [1] });
  assert.ok(plan.warnings.some(w => /240710200197/.test(w) && /2 rows/.test(w)));
  assert.ok(plan.writes.some(w => w.row === 9));
});

test('buildFillPlan never produces a write for a non-empty cell (property check)', () => {
  const rows = nifRows();
  const plan = C.buildFillPlan({ rows, cols: COLS, program: P, sources: sources(), sems: [1, 2] });
  for (const w of plan.writes) {
    const row = rows.find(r => r.r === w.row);
    assert.ok(C.isBlank(row.cells[w.col]), `write into non-empty ${w.col}${w.row}`);
  }
  // each cell is written at most once
  const seen = new Set(plan.writes.map(w => w.col + w.row));
  assert.equal(seen.size, plan.writes.length);
});
