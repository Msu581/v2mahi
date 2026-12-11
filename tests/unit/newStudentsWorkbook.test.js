'use strict';
// buildNewStudentsWorkbook: a separate .xlsx with ONLY the chosen sheet, its header rows exactly as in the NIF
// (styles, merged header cells, column widths, filter, frozen panes), old data rows removed and the new
// students' rows written with the data rows' own cell styles.
const test = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const XLSX = require('xlsx');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');
const NX = require('../../js/xlsxPatch.js');
const { makeXlsx } = require('../helpers/makeXlsx.js');

const deps = { JSZip, DOMParser, XMLSerializer };

const HEAD1 = '<row r="1" ht="30" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>Group</t></is></c><c r="B1" s="1"/><c r="C1" s="1" t="inlineStr"><is><t>Marks</t></is></c></row>';
const HEAD2 = '<row r="2"><c r="A2" s="1" t="inlineStr"><is><t>Academic Session</t></is></c><c r="B2" s="1" t="inlineStr"><is><t>Enrolment No</t></is></c><c r="C2" s="1" t="inlineStr"><is><t>Sem</t></is></c><c r="D2" s="1" t="inlineStr"><is><t>Final SGPA</t></is></c></row>';
const dataRow = (r, sA, en, sem) => `<row r="${r}"><c r="A${r}" s="${sA}" t="inlineStr"><is><t>2024-2025</t></is></c><c r="B${r}" s="2"><v>${en}</v></c><c r="C${r}" s="3"><v>${sem}</v></c><c r="D${r}" s="2"/></row>`;

async function fixture() {
  const target = HEAD1 + HEAD2 + dataRow(3, 0, 111, 1) + dataRow(4, 2, 222, 1) + dataRow(5, 2, 333, 2) + '<row r="9"><c r="A9" s="2"/></row>';
  const bytes = await makeXlsx({
    sheets: [
      { name: 'Old', xml: HEAD2 + dataRow(3, 2, 999, 1) },
      { name: '2024-2025', xml: target },
      { name: 'Hidden', xml: HEAD2 },
    ],
  });
  const zip = await JSZip.loadAsync(bytes);
  // sheet extras on the target sheet (sheet2.xml)
  let s2 = await zip.file('xl/worksheets/sheet2.xml').async('string');
  s2 = s2.replace('<sheetData>', '<dimension ref="A1:D9"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="25" customWidth="1"/></cols><sheetData>')
    .replace('</sheetData>', '</sheetData><autoFilter ref="A2:D9"/><mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="C4:D4"/></mergeCells>');
  zip.file('xl/worksheets/sheet2.xml', s2);
  // workbook extras: hidden sheet, defined names, active tab
  let wb = await zip.file('xl/workbook.xml').async('string');
  wb = wb.replace('<sheets>', '<bookViews><workbookView activeTab="2" firstSheet="1"/></bookViews><sheets>')
    .replace('sheetId="3"', 'sheetId="3" state="hidden"')
    .replace('</sheets>', '</sheets><definedNames>' +
      '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Old!$A$2:$D$3</definedName>' +
      '<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">\'2024-2025\'!$A$2:$D$9</definedName>' +
      '<definedName name="OldRange">Old!$A$1:$A$3</definedName>' +
      '<definedName name="LocalOnly" localSheetId="2">$A$1</definedName>' +
      '<definedName name="KeepRange">\'2024-2025\'!$A$1:$A$2</definedName>' +
      '</definedNames>');
  zip.file('xl/workbook.xml', wb);
  // calcChain + app.xml (must not survive: they describe the old sheets)
  zip.file('xl/calcChain.xml', '<?xml version="1.0" encoding="UTF-8"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/></calcChain>');
  let rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  rels = rels.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>');
  zip.file('xl/_rels/workbook.xml.rels', rels);
  zip.file('docProps/app.xml', '<?xml version="1.0"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><TitlesOfParts/></Properties>');
  let root = await zip.file('_rels/.rels').async('string');
  root = root.replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>');
  zip.file('_rels/.rels', root);
  let ct = await zip.file('[Content_Types].xml').async('string');
  ct = ct.replace('</Types>', '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
  zip.file('[Content_Types].xml', ct);
  return zip.generateAsync({ type: 'uint8array' });
}

const NEW_ROWS = [
  { B: { value: 444, type: 'number' }, C: { value: 3, type: 'number' }, D: { value: 8.8, type: 'number' } },
  { B: { value: 555, type: 'number' }, C: { value: '3 (RPL)', type: 'string' }, D: { value: 7.1, type: 'number' }, E: { value: 'beyond header', type: 'string' } },
];

async function build() {
  const orig = await fixture();
  const out = await NX.buildNewStudentsWorkbook(orig, deps, { sheetName: '2024-2025', headerRow: 2, styleRows: [3, 4, 5], rows: NEW_ROWS });
  return { orig, out, zip: await JSZip.loadAsync(out) };
}

test('only the chosen sheet is left; other sheets and stale parts are removed cleanly', async () => {
  const { zip } = await build();
  const wb = await zip.file('xl/workbook.xml').async('string');
  assert.equal((wb.match(/<sheet /g) || []).length, 1);
  assert.match(wb, /<sheet name="2024-2025"/);
  assert.doesNotMatch(wb, /state="hidden"/);
  assert.match(wb, /activeTab="0"/);
  assert.doesNotMatch(wb, /firstSheet=/);
  assert.equal(zip.file('xl/worksheets/sheet1.xml'), null);
  assert.equal(zip.file('xl/worksheets/sheet3.xml'), null);
  assert.ok(zip.file('xl/worksheets/sheet2.xml'));
  assert.equal(zip.file('xl/calcChain.xml'), null);
  assert.equal(zip.file('docProps/app.xml'), null);
  const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  assert.doesNotMatch(rels, /sheet1\.xml|sheet3\.xml|calcChain/);
  assert.match(rels, /styles\.xml/);
  assert.match(rels, /sharedStrings\.xml/);
  const ct = await zip.file('[Content_Types].xml').async('string');
  assert.doesNotMatch(ct, /sheet1\.xml|sheet3\.xml|calcChain|app\.xml/);
  assert.doesNotMatch(await zip.file('_rels/.rels').async('string'), /app\.xml/);
  // defined names: only the kept sheet's, re-indexed, filter range resized to the new rows
  assert.doesNotMatch(wb, /OldRange|Old!/);
  assert.match(wb, /<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'2024-2025'!\$A\$2:\$D\$4<\/definedName>/);
  assert.match(wb, /KeepRange/);
  assert.doesNotMatch(wb, /LocalOnly/, 'a name local to a removed sheet is removed');
  // styles are untouched
  const orig = await JSZip.loadAsync(await fixture());
  assert.equal(await zip.file('xl/styles.xml').async('string'), await orig.file('xl/styles.xml').async('string'));
});

test('header rows kept exactly; old data rows gone; new rows written with values and types', async () => {
  const { out, zip } = await build();
  const xml = await zip.file('xl/worksheets/sheet2.xml').async('string');
  assert.ok(xml.includes('<row r="1" ht="30" customHeight="1">'), 'row 1 attributes kept');
  assert.ok(xml.includes('<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>'));
  assert.ok(xml.includes('<col min="1" max="1" width="25" customWidth="1"/>'));
  assert.match(xml, /<dimension ref="A1:E4"\/>/);
  assert.match(xml, /<autoFilter ref="A2:D4"\/>/);
  assert.match(xml, /<mergeCells count="1"><mergeCell ref="A1:B1"\/><\/mergeCells>/, 'header merge kept, data-row merge dropped');
  assert.doesNotMatch(xml, />111<|>222<|>333<|r="9"/);

  const ws = XLSX.read(out, { type: 'array' }).Sheets['2024-2025'];
  const v = a => (ws[a] ? ws[a].v : undefined);
  assert.equal(v('A1'), 'Group');
  assert.equal(v('C1'), 'Marks');
  assert.equal(v('A2'), 'Academic Session');
  assert.equal(v('D2'), 'Final SGPA');
  assert.equal(v('A3'), undefined, 'Academic Session left empty');
  assert.equal(v('B3'), 444); assert.equal(ws.B3.t, 'n');
  assert.equal(v('C3'), 3);
  assert.equal(v('D3'), 8.8);
  assert.equal(v('B4'), 555);
  assert.equal(v('C4'), '3 (RPL)'); assert.equal(ws.C4.t, 's');
  assert.equal(v('D4'), 7.1);
  assert.equal(v('E4'), 'beyond header');
  assert.equal(ws['!ref'], 'A1:E4');
});

test('new rows use the most common style of each column among the data rows', async () => {
  const { zip } = await build();
  const doc = new DOMParser().parseFromString(await zip.file('xl/worksheets/sheet2.xml').async('string'), 'application/xml');
  const style = ref => {
    const list = doc.getElementsByTagName("c"); let c = null; for (let i = 0; i < list.length; i++) if (list.item(i).getAttribute("r") === ref) c = list.item(i);
    return c && c.hasAttribute("s") ? c.getAttribute("s") : null;
  };
  // column A: rows 3/4/5 had s=0, 2, 2 → 2 wins (even though A3 is empty in the new row, the styled cell exists)
  assert.equal(style('A3'), '2');
  assert.equal(style('A4'), '2');
  assert.equal(style('B3'), '2');
  assert.equal(style('C3'), '3');
  assert.equal(style('C4'), '3');
  assert.equal(style('D4'), '2');
  assert.equal(style('E4'), null, 'no style known for a column the data rows never had');
});

test('original workbook bytes are not modified', async () => {
  const orig = await fixture();
  const copy = orig.slice();
  await NX.buildNewStudentsWorkbook(orig, deps, { sheetName: '2024-2025', headerRow: 2, styleRows: [3], rows: NEW_ROWS });
  assert.deepEqual(orig, copy);
});

test('zero rows → still a valid workbook with just the headers', async () => {
  const orig = await fixture();
  const out = await NX.buildNewStudentsWorkbook(orig, deps, { sheetName: '2024-2025', headerRow: 2, styleRows: [3], rows: [] });
  const ws = XLSX.read(out, { type: 'array' }).Sheets['2024-2025'];
  assert.equal(ws['!ref'], 'A1:D2');
});

test('works when the chosen sheet is the hidden one / has a namespace prefix', async () => {
  const px = x => x.replace(/<(\/?)(row|c|is|t|v)\b/g, '<$1x:$2');
  const bytes = await makeXlsx({ prefix: 'x', sheets: [{ name: 'A', xml: px(HEAD2) }, { name: 'B', xml: px(HEAD2 + dataRow(3, 2, 1, 1)) }] });
  const out = await NX.buildNewStudentsWorkbook(bytes, deps, { sheetName: 'B', headerRow: 2, styleRows: [3], rows: NEW_ROWS });
  const ws = XLSX.read(out, { type: 'array' }).Sheets.B;
  assert.equal(ws.B3.v, 444);
  assert.equal(ws.C4.v, '3 (RPL)');
});
