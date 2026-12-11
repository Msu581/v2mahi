'use strict';
// Synthetic (fake) data shaped exactly like the real Learner / Marks / NIF Interim files.
// No real student data is stored in the repo.
const XLSX = require('xlsx');
const { makeXlsx } = require('./makeXlsx.js');

const PROGRAM = 'Bachelor of Vocation in Fashion Design';

const LEARNER_HEADERS = ['SCHOOL_CODE', 'PROGRAM_CODE', 'PROGRAM_NAME', 'DEPARTMENT_CODE', 'DEPARTMENT_NAME', 'FIRST_NAME',
  'CONTACT_EMAIL', 'CONTACT_NUMBER', 'DATE_OF_BIRTH', 'AADHAAR_NAME', 'AADHAAR', 'ABC_ID', 'GENDER', 'ENROLLMENT_NO',
  'REGISTRATION_NO', 'COURSE_CODE__1', 'COURSE_NAME__1', 'SGPA__1', 'SUBJ_NAME__1__1', 'OBT_CREDS_TH__1__1'];

function subjects(sem) {
  return sem === 1
    ? ['Basics of Fashion Design', 'Health and Safety', 'Employability Skills', 'Pattern Making', 'Textile Printing', 'Rendering']
    : ['Business of Fashion', 'Business Communication', 'Advance Rendering', 'Fashion Model', 'Fabric Construction', 'Sewing'];
}

// students: [{ en, name, sem, email, phone, dob(serial), aadhaar, abc, gender, marks:[6], cps:[6], credits, sgpa }]
function students() {
  const out = [];
  for (let i = 1; i <= 12; i++) {
    const en = 240710200000 + i;
    for (const sem of [1, 2]) {
      const marks = [0, 1, 2, 3, 4, 5].map(j => (sem === 2 && i === 3 ? 0 : 40 + ((i * 7 + j * 5 + sem) % 60)));
      const cps = marks.map((m, j) => (m === 0 ? 0 : (3 + (j % 3)) * Math.min(10, Math.floor(m / 10))));
      out.push({
        en, sem, name: 'Student ' + i, email: `s${i}@example.com`, phone: 9000000000 + i,
        dob: 37000 + i * 31, aadhaar: '1111222233' + String(i).padStart(2, '0'), abc: 'ABC' + (5000 + i),
        gender: i % 2 ? 'F' : 'M', marks, cps, credits: sem === 1 ? 23 : 20,
        sgpa: String((cps.reduce((a, b) => a + b, 0) / (sem === 1 ? 23 : 20)) + 0.00000000000001),
      });
    }
  }
  return out;
}

function learnerAoA(sem, list) {
  const rows = [LEARNER_HEADERS];
  for (const s of list.filter(x => x.sem === sem)) {
    rows.push(['SOD', 'B.Voc', 'Bachelor of Vocation', 'FD', 'Fashion Design', s.name, s.email, s.phone, s.dob,
      'SHOULD NOT BE USED', s.aadhaar, s.abc, s.gender, s.en, s.en, 'BVoc FD Sem' + sem,
      sem === 1 ? 'First Semester' : 'Second Semester', s.sgpa, subjects(sem)[0], s.marks[0]]);
  }
  return rows;
}

function marksAoA(sem, list) {
  const h = ['NAME', 'EMAIL', 'ENROLLMENT_NO', 'GRAND_TTL_MARKS', 'TOTAL_OBT_CREDITS', 'CREDIT_POINT', 'PERCENTAGE', 'SGPA'];
  for (let j = 1; j <= 6; j++) {
    const n = String(j).padStart(2, '0');
    h.push('SUBJ_NAME__' + n, 'SUBJ_CODE__' + n, 'MAX_MARKS_TH__' + n, 'MAX_CREDS_TH__' + n, 'OBT_CREDS_TH__' + n, 'CRD_POINT_TH__' + n, 'GRD_LETTR_TH__' + n);
  }
  const rows = [h];
  for (const s of list.filter(x => x.sem === sem)) {
    const r = [s.name + ' null', s.email, String(s.en), '600', String(s.credits), '230', '80', s.sgpa];
    for (let j = 0; j < 6; j++) r.push(subjects(sem)[j], 'C' + j, 100, '3-0-0', s.marks[j], s.cps[j], 'A');
    rows.push(r);
  }
  return rows;
}

function aoaToXlsx(aoa, sheetName) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sheetName || 'Sheet1');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}

// ----- NIF Interim (hand-built XML so we control styles exactly) -----
const NIF_HEADERS = { A: 'Partner', B: 'School', C: 'Academic Session', D: 'Current Program Name', E: 'Candidate Name',
  F: 'Application No', G: 'Reg No', H: 'Enrolment No', I: 'Old Reg no', J: 'Personal Email ID', K: 'MSU Email ID',
  L: 'Contact No', M: 'Aadhaar No', N: 'Gender', O: 'DOB', P: 'ABC Name', Q: 'ABC ID', R: 'Sem', S: 'Tot Sem Credits',
  T: 'Regular Exam Month and Year ', V: 'Pass / Fail / Absent in Regular Exam', AF: 'Sem Max Marks',
  AG: 'Sem Obatined Marks', AH: 'Credit Point Eraned', AI: 'Final SGPA', AM: 'Gradesheet Srl No' };

function xesc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function cellXml(ref, v, s) {
  const st = s ? ` s="${s}"` : '';
  if (v === null || v === undefined) return `<c r="${ref}"${st}/>`;
  if (typeof v === 'number') return `<c r="${ref}"${st}><v>${v}</v></c>`;
  return `<c r="${ref}" t="inlineStr"${st}><is><t>${xesc(v)}</t></is></c>`;
}
const ALL_COLS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z',
  'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW'];

function rowXml(r, cells, styleFor) {
  return `<row r="${r}">` + ALL_COLS.map(c => (cells[c] !== undefined || styleFor(c)) ? cellXml(c + r, cells[c] === undefined ? null : cells[c], styleFor(c)) : '').join('') + '</row>';
}

/** nifRows: [{cells}] for data rows (starting at row 3). Some cells in data rows carry style s=1 and are empty. */
async function nifXlsx(nifRows) {
  const header1 = { S: 'Sem Credits', T: 'Regular Exam', AF: 'Sem Max Marks', AG: 'Sem Obatined Marks', AH: 'Credit Points Eraned', AI: 'SGPA' };
  let xml = rowXml(1, header1, () => 1) + rowXml(2, NIF_HEADERS, () => 1);
  nifRows.forEach((row, i) => { xml += rowXml(i + 3, row, c => (['J', 'O', 'S', 'AI'].includes(c) ? 1 : 0)); });
  // trailing blank styled rows like the real sheet
  xml += '<row r="' + (nifRows.length + 3) + '"><c r="A' + (nifRows.length + 3) + '" s="1"/></row>';
  return makeXlsx({
    sheets: [
      { name: '2023-2024', xml: rowXml(1, header1, () => 1) + rowXml(2, NIF_HEADERS, () => 1) + rowXml(3, { D: PROGRAM, H: 240710200001, R: 1 }, () => 0) },
      { name: '2024-2025', xml },
      { name: '2025-2026', xml: rowXml(2, NIF_HEADERS, () => 1) },
    ],
  });
}

module.exports = { PROGRAM, students, learnerAoA, marksAoA, aoaToXlsx, nifXlsx, subjects, rowXml, NIF_HEADERS };
