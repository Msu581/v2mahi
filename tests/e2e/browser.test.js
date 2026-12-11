'use strict';
// Drives the real index.html in headless Chromium, exactly like a user on GitHub Pages:
// pick NIF → pick sheet → pick program → pick folder → choose sems → preview → download,
// then verifies the downloaded workbook.
// Needs a Chromium: set CHROME_PATH, or PLAYWRIGHT_BROWSERS_PATH with an installed chromium.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const http = require('http');
const XLSX = require('xlsx');
const F = require('../helpers/fixtures.js');

let chromium;
try { ({ chromium } = require('playwright-core')); } catch (e) { /* optional */ }
const ROOT = path.join(__dirname, '../..');
const exe = process.env.CHROME_PATH || ['/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser'].find(p => fs.existsSync(p));
const skip = (!chromium || !exe) && 'playwright-core or Chrome not available (set CHROME_PATH)';

function serve() {
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css' };
  const srv = http.createServer((req, res) => {
    const p = path.join(ROOT, decodeURIComponent(req.url.split('?')[0]) === '/' ? 'index.html' : decodeURIComponent(req.url.split('?')[0]));
    if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); return res.end(); }
    res.writeHead(200, { 'Content-Type': types[path.extname(p)] || 'application/octet-stream' });
    fs.createReadStream(p).pipe(res);
  });
  return new Promise(r => srv.listen(0, () => r(srv)));
}

async function writeFixtures(dir) {
  const list = F.students();
  const base = path.join(dir, 'BVoc FD');
  for (const sem of [1, 2]) {
    fs.mkdirSync(path.join(base, `Sem ${sem}`, 'Learner'), { recursive: true });
    fs.mkdirSync(path.join(base, `Sem ${sem}`, 'Marks'), { recursive: true });
    fs.writeFileSync(path.join(base, `Sem ${sem}`, 'Learner', 'learner.xlsx'), F.aoaToXlsx(F.learnerAoA(sem, list)));
    fs.writeFileSync(path.join(base, `Sem ${sem}`, 'Marks', 'Marks_Template.xlsx'), F.aoaToXlsx(F.marksAoA(sem, list)));
  }
  const rows = [];
  for (let i = 1; i <= 10; i++) for (const sem of [1, 2]) rows.push({ D: F.PROGRAM, G: 240710200000 + i, H: 240710200000 + i, R: sem, E: 'Student ' + i });
  rows[0].J = 'keep@me.com';
  const nif = path.join(dir, 'NIF_Interim.xlsx');
  fs.writeFileSync(nif, await F.nifXlsx(rows));
  return { base, nif, list };
}

test('browser: full user flow produces a correct file', { skip, timeout: 120000 }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'nife2e-'));
  const { base, nif, list } = await writeFixtures(dir);
  const srv = await serve();
  const browser = await chromium.launch({ executablePath: exe, headless: true });
  try {
    const page = await browser.newPage({ acceptDownloads: true });
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(`http://localhost:${srv.address().port}/`);

    await page.setInputFiles('#nifFile', nif);
    await page.waitForFunction(() => !document.getElementById('sheetSelect').disabled);
    const sheets = await page.$$eval('#sheetSelect option', o => o.map(x => x.value).filter(Boolean));
    assert.deepEqual(sheets, ['2023-2024', '2024-2025', '2025-2026']);
    await page.selectOption('#sheetSelect', '2024-2025');
    await page.waitForFunction(() => /data rows/.test(document.getElementById('nifInfo').textContent));
    const programs = await page.$$eval('#programSelect option', o => o.map(x => x.value).filter(Boolean));
    assert.equal(programs.length, 8);
    assert.ok(programs.includes("Master of Design in Interior Design"));
    await page.selectOption('#programSelect', F.PROGRAM);

    await page.setInputFiles('#folderInput', base);
    await page.waitForSelector('#semChips input');
    const enabled = await page.$$eval('#semChips input:not([disabled])', i => i.map(x => +x.dataset.sem));
    assert.deepEqual(enabled, [1, 2]);

    // Odd only → just sem 1
    await page.click('.quick button[data-mode="odd"]');
    await page.click('#previewBtn');
    await page.waitForSelector('.stats');
    const oddWrites = await page.$eval('.stat b', b => +b.textContent);
    assert.equal(oddWrites, 10, 'rows in scope for sem 1');

    // All → both sems
    await page.click('.quick button[data-mode="all"]');
    await page.click('#previewBtn');
    await page.waitForSelector('.stats');
    const text = await page.textContent('#results');
    assert.match(text, /Cells that will be filled \(\d+\)/);
    assert.doesNotMatch(text, /has no CONTACT_NUMBER/, 'synthetic learner files include CONTACT_NUMBER');
    assert.match(await page.textContent('#status'), /Preview ready/);

    const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#downloadBtn')]);
    const out = path.join(dir, 'out.xlsx');
    await dl.saveAs(out);
    assert.match(dl.suggestedFilename(), /_2024-2025_filled\.xlsx$/);
    assert.deepEqual(errors, []);

    const ws = XLSX.read(fs.readFileSync(out), { type: 'buffer' }).Sheets['2024-2025'];
    assert.equal(ws.J3.v, 'keep@me.com', 'pre-filled cell kept');
    const s1 = list.find(s => s.en === 240710200001 && s.sem === 2);
    assert.equal(ws.J4.v, s1.email);
    assert.equal(ws.AG4.v, s1.marks.reduce((a, b) => a + b, 0));
    assert.equal(ws.AH4.v, s1.cps.reduce((a, b) => a + b, 0));
    assert.equal(ws.S4.v, 20);
    assert.equal(ws.L4.v, String(s1.phone));
  } finally {
    await browser.close();
    srv.close();
  }
});

// Real files through the real browser (Chrome's own DOMParser/XMLSerializer), verified by openpyxl.
const { REAL_NIF, REAL_DATA_DIR } = process.env;
test('browser: real data verified by openpyxl', { skip: skip || (!(REAL_NIF && REAL_DATA_DIR) && 'set REAL_NIF and REAL_DATA_DIR'), timeout: 300000 }, async () => {
  const { execFileSync } = require('child_process');
  const SHEET = process.env.REAL_SHEET || '2024-2025';
  const PROGRAM = process.env.REAL_PROGRAM || 'Bachelor of Vocation in Fashion Design';
  const srv = await serve();
  const browser = await chromium.launch({ executablePath: exe, headless: true });
  try {
    const page = await browser.newPage({ acceptDownloads: true });
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(`http://localhost:${srv.address().port}/`);
    await page.setInputFiles('#nifFile', REAL_NIF);
    await page.waitForFunction(() => !document.getElementById('sheetSelect').disabled);
    await page.selectOption('#sheetSelect', SHEET);
    await page.waitForFunction(() => /data rows/.test(document.getElementById('nifInfo').textContent), null, { timeout: 120000 });
    await page.selectOption('#programSelect', PROGRAM);
    await page.setInputFiles('#folderInput', REAL_DATA_DIR);
    await page.waitForSelector('#semChips input');
    await page.click('.quick button[data-mode="all"]');
    await page.click('#previewBtn');
    await page.waitForSelector('.stats', { timeout: 120000 });
    console.log(await page.$$eval('.stat', s => s.map(x => x.innerText.replace(/\n/g, ' '))));
    const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 120000 }), page.click('#downloadBtn')]);
    const out = path.join(os.tmpdir(), 'nif_real_browser_out.xlsx');
    await dl.saveAs(out);
    assert.deepEqual(errors, []);
    const sems = await page.$$eval('#semChips input:checked', i => i.map(x => x.dataset.sem).join(','));
    const res = execFileSync('python3', ['-I', path.join(ROOT, 'tools/verify_with_openpyxl.py'), REAL_NIF, out, SHEET, PROGRAM, REAL_DATA_DIR, sems], { encoding: 'utf8', maxBuffer: 1 << 26 });
    console.log(res.trim());
    assert.match(res, /^OK:/m);
  } finally {
    await browser.close();
    srv.close();
  }
});

// Normal + Remaining folders; a student in both is listed as an error case and not filled.
test('browser: Normal + Remaining folders, duplicate student not filled', { skip, timeout: 120000 }, async () => {
  const CF = require('../helpers/categoryFixtures.js');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'nifrem-'));
  const { files, truth } = CF.dataset();
  for (const [rel, aoa] of Object.entries(files)) {
    fs.mkdirSync(path.join(dir, path.dirname(rel)), { recursive: true });
    fs.writeFileSync(path.join(dir, rel), CF.aoaToXlsx(aoa));
  }
  const nif = path.join(dir, 'NIF_Interim.xlsx');
  fs.writeFileSync(nif, await CF.nifXlsx(CF.nifRows()));
  const srv = await serve();
  const browser = await chromium.launch({ executablePath: exe, headless: true });
  try {
    const page = await browser.newPage({ acceptDownloads: true });
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(`http://localhost:${srv.address().port}/`);
    await page.setInputFiles('#nifFile', nif);
    await page.waitForFunction(() => !document.getElementById('sheetSelect').disabled);
    await page.selectOption('#sheetSelect', '2024-2025');
    await page.waitForFunction(() => /data rows/.test(document.getElementById('nifInfo').textContent));
    await page.selectOption('#programSelect', CF.PROGRAM);
    await page.setInputFiles('#folderInput', path.join(dir, 'BVoc ID'));
    await page.waitForSelector('#semChips input');
    assert.match(await page.textContent('#filesInfo'), /Sem 1: Normal \+ Remaining/);

    await page.click('#previewBtn');
    await page.waitForSelector('#duplicates');
    assert.match(await page.textContent('#status'), /2 student\(s\) are in both Normal and Remaining/);
    const dupText = await page.textContent('#duplicates');
    assert.match(dupText, new RegExp(String(CF.EN(4))));
    assert.match(dupText, new RegExp(String(CF.EN(5))));
    assert.ok(await page.$('#duplicates td.diff'), 'differences highlighted');
    assert.equal(await page.$('#duplicates input'), null, 'no choice offered – error case');
    assert.match(await page.textContent('#results'), /New layout/);

    const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#downloadBtn')]);
    const out = path.join(dir, 'out.xlsx');
    await dl.saveAs(out);
    assert.deepEqual(errors, []);
    const ws = XLSX.read(fs.readFileSync(out), { type: 'buffer' }).Sheets['2024-2025'];
    assert.equal(ws.J6, undefined, 'duplicate student 4 not filled');
    assert.equal(ws.AG7, undefined, 'duplicate student 5 not filled');
    const s7 = truth[1].get(CF.EN(7)); // Remaining, alternative marks layout
    assert.equal(ws.J9.v, s7.email);
    assert.equal(ws.AG9.v, s7.marks.reduce((a, b) => a + b, 0));
    assert.equal(ws.AF9.v, 600);
    assert.equal(ws.S9.v, 20);
  } finally {
    await browser.close();
    srv.close();
  }
});

// Normal + Remaining folders and the "new students file" button.
test('browser: new students file from Normal + Remaining folders (held-back students never added)', { skip, timeout: 120000 }, async () => {
  const CF = require('../helpers/categoryFixtures.js');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'nifrem-new-'));
  const { files, truth } = CF.dataset();
  for (const [rel, aoa] of Object.entries(files)) {
    fs.mkdirSync(path.join(dir, path.dirname(rel)), { recursive: true });
    fs.writeFileSync(path.join(dir, rel), CF.aoaToXlsx(aoa));
  }
  // Sem 1 rows only for students 1, 2, 3, 6; no Sem 2 rows at all
  const rows = [1, 2, 3, 6].map(n => ({ C: '2024-2025', D: CF.PROGRAM, E: 'Student ' + CF.EN(n), F: 'APP/' + n, G: CF.EN(n), H: CF.EN(n), R: 1 }));
  const nif = path.join(dir, 'NIF_Interim.xlsx');
  fs.writeFileSync(nif, await CF.nifXlsx(rows));
  const srv = await serve();
  const browser = await chromium.launch({ executablePath: exe, headless: true });
  try {
    const page = await browser.newPage({ acceptDownloads: true });
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(`http://localhost:${srv.address().port}/`);
    await page.setInputFiles('#nifFile', nif);
    await page.waitForFunction(() => !document.getElementById('sheetSelect').disabled);
    await page.selectOption('#sheetSelect', '2024-2025');
    await page.waitForFunction(() => /data rows/.test(document.getElementById('nifInfo').textContent));
    await page.selectOption('#programSelect', CF.PROGRAM);
    await page.setInputFiles('#folderInput', path.join(dir, 'BVoc ID'));
    await page.waitForSelector('#semChips input');
    assert.equal(await page.isDisabled('#newStudentsBtn'), true);
    await page.click('#previewBtn');
    await page.waitForSelector('.stats');
    assert.match(await page.textContent('#status'), /5 student row\(s\) are not in this sheet/);
    assert.match(await page.textContent('#results'), /New students file – .*\(5\)/);

    const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#newStudentsBtn')]);
    const out = path.join(dir, 'new.xlsx');
    await dl.saveAs(out);
    assert.match(dl.suggestedFilename(), /_2024-2025_new_students\.xlsx$/);
    const book = XLSX.read(fs.readFileSync(out), { type: 'buffer' });
    assert.deepEqual(book.SheetNames, ['2024-2025']);
    const ws = book.Sheets['2024-2025'];
    const got = [];
    for (let r = 3; ws['H' + r]; r++) got.push([ws['H' + r].v - 230710100000, ws['R' + r].v, r]);
    assert.deepEqual(got.map(g => [g[0], g[1]]), [[7, 1], [8, 1], [9, 1], [1, 2], [2, 2]], 'students 4 and 5 (in both folders) not added');
    for (const [n, sem, r] of got) {
      const s = truth[sem].get(CF.EN(n));
      assert.equal(ws['C' + r], undefined, 'Academic Session empty');
      assert.equal(ws['AG' + r].v, s.marks.reduce((a, b) => a + b, 0));
      assert.equal(ws['AF' + r].v, 600);
      assert.equal(ws['AI' + r].v, Math.round(parseFloat(s.sgpa) * 10 + 1e-9) / 10);
      if (sem === 1) assert.equal(ws['J' + r].v, s.email);
      else assert.equal(ws['F' + r].v, 'APP/' + n, 'identity copied from their Sem 1 row');
    }
    // the main download still works and adds no rows
    const [dl2] = await Promise.all([page.waitForEvent('download'), page.click('#downloadBtn')]);
    const out2 = path.join(dir, 'filled.xlsx');
    await dl2.saveAs(out2);
    const ws2 = XLSX.read(fs.readFileSync(out2), { type: 'buffer' }).Sheets['2024-2025'];
    assert.equal(ws2.J3.v, truth[1].get(CF.EN(1)).email);
    assert.equal(ws2.H8, undefined);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
    srv.close();
  }
});
