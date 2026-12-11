'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const X = require('../../js/xlsxPatch.js');
const { makeXlsx } = require('../helpers/makeXlsx.js');

const deps = { JSZip, DOMParser, XMLSerializer };

const SS = [
  '<t>Partner</t>', // 0
  '<t>Enrolment No</t>', // 1
  '<r><rPr><b/></rPr><t>Rich </t></r><r><t>Text</t></r>', // 2 rich text
  '<t>Bachelor of Vocation in Fashion Design</t>', // 3
  '<t xml:space="preserve"> spaced </t><rPh><t>PHONETIC</t></rPh>', // 4 phonetic must be ignored
];

function sheet1() {
  return (
    '<row r="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>' +
    '<row r="2" spans="1:30"><c r="A2" t="s"><v>3</v></c><c r="C2"><v>240710200014</v></c>' +
    '<c r="D2" s="1"/><c r="E2" t="s" s="1"/><c r="AA2" t="inlineStr"><is><t>inline</t></is></c></row>' +
    '<row r="3"><c r="A3" t="s"><v>2</v></c><c r="B3" t="b"><v>1</v></c><c r="C3" t="str"><f>A1&amp;"x"</f><v>Partnerx</v></c>' +
    '<c r="D3"><f>1+1</f></c><c r="E3" t="s"><v>4</v></c></row>' +
    '<row r="5"><c r="B5"><v>3.5</v></c></row>'
  );
}

async function wbFixture(opts = {}) {
  const bytes = await makeXlsx({
    sheets: [{ name: '2023-2024', xml: '<row r="1"><c r="A1"><v>1</v></c></row>' }, { name: '2024-2025', xml: sheet1() }],
    sharedStrings: SS,
    ...opts,
  });
  return { bytes, wb: await X.loadWorkbook(bytes, deps) };
}

test('column helpers', () => {
  assert.equal(X.colToNum('A'), 1);
  assert.equal(X.colToNum('Z'), 26);
  assert.equal(X.colToNum('AA'), 27);
  assert.equal(X.colToNum('AW'), 49);
  assert.equal(X.numToCol(49), 'AW');
  assert.equal(X.numToCol(27), 'AA');
  assert.deepEqual(X.splitRef('AI123'), { col: 'AI', row: 123 });
});

test('sheetNames in workbook order', async () => {
  const { wb } = await wbFixture();
  assert.deepEqual(wb.sheetNames, ['2023-2024', '2024-2025']);
});

test('readSheet returns typed values (shared, rich, inline, bool, str formula, number)', async () => {
  const { wb } = await wbFixture();
  const s = await wb.readSheet('2024-2025');
  assert.equal(s.get(1, 'A'), 'Partner');
  assert.equal(s.get(1, 'B'), 'Enrolment No');
  assert.equal(s.get(2, 'A'), 'Bachelor of Vocation in Fashion Design');
  assert.equal(s.get(2, 'C'), 240710200014);
  assert.equal(s.get(2, 'D'), null);
  assert.equal(s.get(2, 'E'), null);
  assert.equal(s.get(2, 'AA'), 'inline');
  assert.equal(s.get(3, 'A'), 'Rich Text');
  assert.equal(s.get(3, 'B'), true);
  assert.equal(s.get(3, 'C'), 'Partnerx');
  assert.equal(s.get(3, 'E'), ' spaced ');
  assert.equal(s.get(5, 'B'), 3.5);
  assert.equal(s.get(4, 'A'), null);
  assert.equal(s.hasFormula(3, 'D'), true);
  assert.equal(s.isEmpty(3, 'D'), false, 'a formula cell is never empty');
  assert.equal(s.isEmpty(2, 'D'), true);
  assert.equal(s.isEmpty(2, 'C'), false);
  assert.deepEqual(s.rowNumbers(), [1, 2, 3, 5]);
  assert.deepEqual(s.row(1), { A: 'Partner', B: 'Enrolment No' });
});

test('applyWrites fills empty cells, keeps style, inserts missing cells in order', async () => {
  const { wb } = await wbFixture();
  const res = await wb.applyWrites('2024-2025', [
    { row: 2, col: 'D', value: 23, type: 'number' }, // existing styled empty cell
    { row: 2, col: 'E', value: 'a@x.com', type: 'string' }, // existing t="s" empty cell
    { row: 2, col: 'B', value: 'B-val', type: 'string' }, // missing, between A and C
    { row: 2, col: 'Z', value: 7.5, type: 'number' }, // missing, between E and AA
    { row: 2, col: 'AB', value: '<&> "q"', type: 'string' }, // missing, after AA
    { row: 4, col: 'C', value: 'new row', type: 'string' }, // row 4 does not exist
    { row: 1, col: 'H', value: 'leading ', type: 'string' },
  ]);
  assert.equal(res.written, 7);
  assert.deepEqual(res.refused, []);
  const out = await wb.save();
  const zip = await JSZip.loadAsync(out);
  const xml = await zip.file('xl/worksheets/sheet2.xml').async('string');
  // order of cells in row 2
  const row2 = xml.match(/<row r="2"[^>]*>(.*?)<\/row>/)[1];
  const refs = [...row2.matchAll(/<c r="([A-Z]+)2"/g)].map(m => m[1]);
  assert.deepEqual(refs, ['A', 'B', 'C', 'D', 'E', 'Z', 'AA', 'AB']);
  assert.match(row2, /<c r="D2" s="1"><v>23<\/v><\/c>/);
  assert.match(row2, /<c r="E2" t="inlineStr" s="1"><is><t xml:space="preserve">a@x.com<\/t><\/is><\/c>|<c r="E2" s="1" t="inlineStr"><is><t xml:space="preserve">a@x.com<\/t><\/is><\/c>/);
  // rows stay sorted
  const rows = [...xml.matchAll(/<row r="(\d+)"/g)].map(m => +m[1]);
  assert.deepEqual(rows, [1, 2, 3, 4, 5]);
  assert.ok(xml.startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'));
  assert.ok(!/xmlns=""/.test(xml), 'no empty namespace declarations');

  // independent oracle: SheetJS must read back what we wrote
  const sj = XLSX.read(out, { type: 'array' });
  const ws = sj.Sheets['2024-2025'];
  assert.equal(ws.D2.v, 23);
  assert.equal(ws.E2.v, 'a@x.com');
  assert.equal(ws.B2.v, 'B-val');
  assert.equal(ws.Z2.v, 7.5);
  assert.equal(ws.AB2.v, '<&> "q"');
  assert.equal(ws.C4.v, 'new row');
  assert.equal(ws.H1.v, 'leading ');
  // untouched values intact
  assert.equal(ws.C2.v, 240710200014);
  assert.equal(ws.A3.v, 'Rich Text');
  assert.equal(ws.AA2.v, 'inline');
});

test('applyWrites REFUSES to overwrite non-empty cells (value or formula)', async () => {
  const { wb } = await wbFixture();
  const before = await (await JSZip.loadAsync(await wb.save())).file('xl/worksheets/sheet2.xml').async('string');
  const res = await wb.applyWrites('2024-2025', [
    { row: 2, col: 'C', value: 1, type: 'number' },
    { row: 3, col: 'D', value: 1, type: 'number' },
    { row: 2, col: 'AA', value: 'x', type: 'string' },
    { row: 1, col: 'A', value: 'x', type: 'string' },
  ]);
  assert.equal(res.written, 0);
  assert.equal(res.refused.length, 4);
  const after = await (await JSZip.loadAsync(await wb.save())).file('xl/worksheets/sheet2.xml').async('string');
  assert.equal(after, before);
});

test('every other zip entry is byte-identical after save', async () => {
  const { bytes, wb } = await wbFixture();
  await wb.applyWrites('2024-2025', [{ row: 2, col: 'D', value: 1, type: 'number' }]);
  const out = await wb.save();
  const a = await JSZip.loadAsync(bytes);
  const b = await JSZip.loadAsync(out);
  assert.deepEqual(Object.keys(b.files).sort(), Object.keys(a.files).sort());
  for (const name of Object.keys(a.files)) {
    if (name === 'xl/worksheets/sheet2.xml' || a.files[name].dir) continue;
    const x = await a.file(name).async('uint8array');
    const y = await b.file(name).async('uint8array');
    assert.deepEqual(Buffer.from(y), Buffer.from(x), name + ' changed');
  }
});

test('save without writes leaves the target sheet XML unchanged too', async () => {
  const { bytes, wb } = await wbFixture();
  await wb.readSheet('2024-2025');
  const out = await wb.save();
  const a = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet2.xml').async('string');
  const b = await (await JSZip.loadAsync(out)).file('xl/worksheets/sheet2.xml').async('string');
  assert.equal(b, a);
});

test('works with prefixed namespace (x:worksheet)', async () => {
  const xml = '<x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c></x:row>';
  const bytes = await makeXlsx({ sheets: [{ name: 'S', xml }], sharedStrings: SS, prefix: 'x' });
  const wb = await X.loadWorkbook(bytes, deps);
  const s = await wb.readSheet('S');
  assert.equal(s.get(1, 'A'), 'Partner');
  await wb.applyWrites('S', [{ row: 1, col: 'B', value: 'hi', type: 'string' }, { row: 2, col: 'A', value: 2, type: 'number' }]);
  const out = await wb.save();
  const sx = await (await JSZip.loadAsync(out)).file('xl/worksheets/sheet1.xml').async('string');
  assert.match(sx, /<x:c r="B1" t="inlineStr"><x:is><x:t xml:space="preserve">hi<\/x:t><\/x:is><\/x:c>/);
  assert.match(sx, /<x:row r="2"><x:c r="A2"><x:v>2<\/x:v><\/x:c><\/x:row>/);
  const sj = XLSX.read(out, { type: 'array' });
  assert.equal(sj.Sheets.S.B1.v, 'hi');
  assert.equal(sj.Sheets.S.A2.v, 2);
});

test('unknown sheet name throws a clear error', async () => {
  const { wb } = await wbFixture();
  await assert.rejects(() => wb.readSheet('nope'), /Sheet "nope" not found/);
});

test('writes into the same cell twice: second is refused', async () => {
  const { wb } = await wbFixture();
  const res = await wb.applyWrites('2024-2025', [
    { row: 2, col: 'D', value: 1, type: 'number' },
    { row: 2, col: 'D', value: 2, type: 'number' },
  ]);
  assert.equal(res.written, 1);
  assert.equal(res.refused.length, 1);
});
