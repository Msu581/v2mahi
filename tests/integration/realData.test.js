'use strict';
// Runs only when real files are provided (they must NOT be committed):
//   REAL_NIF=/path/NIF_Interim.xlsx REAL_DATA_DIR="/path/BVoc FD" REAL_SHEET=2024-2025 \
//   REAL_PROGRAM="Bachelor of Vocation in Fashion Design" REAL_SEMS=1,2 npm run test:real
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFileSync } = require('child_process');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const NX = require('../../js/xlsxPatch.js');
const PL = require('../../js/pipeline.js');

const { REAL_NIF, REAL_DATA_DIR } = process.env;
const SHEET = process.env.REAL_SHEET || '2024-2025';
const PROGRAM = process.env.REAL_PROGRAM || 'Bachelor of Vocation in Fashion Design';
const SEMS = (process.env.REAL_SEMS || '1,2').split(',').map(Number);
const skip = !(REAL_NIF && REAL_DATA_DIR) && 'set REAL_NIF and REAL_DATA_DIR to run';

function walk(dir, base = dir) {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap(d => {
    const p = path.join(dir, d.name);
    if (d.isDirectory()) return walk(p, base);
    return /\.(xlsx|xls|csv)$/i.test(d.name) ? [{ abs: p, rel: path.relative(path.dirname(base), p) }] : [];
  });
}

test('real data: fills NIF correctly and verifies with independent openpyxl oracle', { skip }, async () => {
  const files = walk(REAL_DATA_DIR).map(f => ({ path: f.rel, rows: PL.readSourceFile(fs.readFileSync(f.abs), XLSX) }));
  const grouped = PL.groupSourceFiles(files);
  const built = PL.buildSources(grouped, SEMS);
  const wb = await NX.loadWorkbook(fs.readFileSync(REAL_NIF), { JSZip, DOMParser, XMLSerializer });
  const res = await PL.run({ workbook: wb, sheetName: SHEET, program: PROGRAM, sources: built.sources, sems: SEMS });
  assert.deepEqual(res.applied.refused, []);
  assert.ok(res.applied.written > 0, 'something should be written');
  const outPath = path.join(os.tmpdir(), 'nif_real_out.xlsx');
  fs.writeFileSync(outPath, await wb.save());
  console.log('stats', res.plan.stats, 'unmatched', res.plan.unmatched.map(u => u.key + '/sem' + u.sem));
  const out = execFileSync('python3', ['-I', path.join(__dirname, '../../tools/verify_with_openpyxl.py'),
    REAL_NIF, outPath, SHEET, PROGRAM, REAL_DATA_DIR, SEMS.join(',')], { encoding: 'utf8', maxBuffer: 1 << 26 });
  console.log(out.trim());
  assert.match(out, /^OK:/m);
});
