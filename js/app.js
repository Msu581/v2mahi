/* NIF Interim Filler – browser UI. All logic lives in core.js / xlsxPatch.js / pipeline.js. */
(function () {
  'use strict';
  const C = window.NIFCore, NX = window.NIFXlsx, PL = window.NIFPipeline;
  const deps = { JSZip: window.JSZip, DOMParser: window.DOMParser, XMLSerializer: window.XMLSerializer };
  const $ = id => document.getElementById(id);
  const MAX_SEM = 8;
  const FIELD_LABEL = Object.fromEntries(C.FILL_FIELDS.map(f => [f.field, f.label]));
  const CAT = c => C.CATEGORY_LABEL[c] || c;
  const LEARNER_LABEL = { email: 'CONTACT_EMAIL', contactNo: 'CONTACT_NUMBER', abcId: 'ABC_ID', dob: 'DATE_OF_BIRTH', aadhaar: 'AADHAAR', gender: 'GENDER' };

  const state = {
    nifBytes: null, nifName: '', sheetNames: [],
    grouped: null, selectedSems: new Set(),
    lastResult: null,
  };

  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  function setStatus(msg, kind) { const el = $('status'); el.textContent = msg || ''; el.className = 'status ' + (kind || ''); }
  function readAsArrayBuffer(file) { return file.arrayBuffer ? file.arrayBuffer() : new Response(file).arrayBuffer(); }
  const isDataFile = name => /\.(xlsx|xls|csv)$/i.test(name) && !/(^|\/)~\$/.test(name) && !/__MACOSX/.test(name);

  // ---------- Step 1: NIF workbook ----------
  $('nifFile').addEventListener('change', async e => {
    const f = e.target.files[0];
    if (!f) return;
    try {
      setStatus('Opening workbook…');
      state.nifBytes = new Uint8Array(await readAsArrayBuffer(f));
      state.nifName = f.name;
      const wb = await NX.loadWorkbook(state.nifBytes, deps);
      state.sheetNames = wb.sheetNames;
      const sel = $('sheetSelect');
      sel.innerHTML = '<option value="">— choose sheet —</option>' +
        wb.sheetNames.map(n => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
      sel.disabled = false;
      $('nifInfo').textContent = `${f.name} – ${wb.sheetNames.length} sheets`;
      setStatus('');
    } catch (err) {
      state.nifBytes = null;
      setStatus('Could not open the workbook: ' + err.message, 'err');
    }
    refresh();
  });

  $('sheetSelect').addEventListener('change', async () => {
    const name = $('sheetSelect').value;
    fillPrograms([]);
    if (name && state.nifBytes) {
      try {
        const wb = await NX.loadWorkbook(state.nifBytes, deps);
        const nif = PL.readNif(await wb.readSheet(name));
        fillPrograms(nif.programs);
        const missing = nif.missing.map(f => FIELD_LABEL[f] || f);
        $('nifInfo').textContent = `${state.nifName} – sheet "${name}": ${nif.rows.filter(r => Object.keys(r.cells).length).length} data rows` +
          (missing.length ? ` – columns not found: ${missing.join(', ')}` : '');
      } catch (err) { setStatus(err.message, 'err'); }
    }
    refresh();
  });

  // ---------- Step 2: program ----------
  function fillPrograms(fromSheet) {
    const sel = $('programSelect');
    const keep = sel.value;
    const extra = fromSheet.filter(p => !C.PROGRAMS.some(q => C.normalizeText(q) === C.normalizeText(p)));
    sel.innerHTML = '<option value="">— choose program —</option>' +
      C.PROGRAMS.concat(extra).map(p => `<option${p === keep ? ' selected' : ''}>${esc(p)}</option>`).join('');
  }
  fillPrograms([]);
  $('programSelect').addEventListener('change', refresh);

  // ---------- Step 3: source files ----------
  $('folderInput').addEventListener('change', async e => {
    const files = [...e.target.files].filter(f => isDataFile(f.webkitRelativePath || f.name));
    await loadSources(files.map(f => ({ path: f.webkitRelativePath || f.name, read: () => readAsArrayBuffer(f) })));
  });

  $('zipInput').addEventListener('change', async e => {
    const f = e.target.files[0];
    if (!f) return;
    try {
      const zip = await JSZip.loadAsync(await readAsArrayBuffer(f));
      const entries = Object.values(zip.files).filter(z => !z.dir && isDataFile(z.name));
      await loadSources(entries.map(z => ({ path: z.name, read: () => z.async('uint8array') })));
    } catch (err) { setStatus('Could not read the zip: ' + err.message, 'err'); }
  });

  async function loadSources(list) {
    setStatus(`Reading ${list.length} file(s)…`);
    const files = [];
    const unreadable = [];
    for (const item of list) {
      try { files.push({ path: item.path, rows: PL.readSourceFile(new Uint8Array(await item.read()), XLSX) }); }
      catch (err) { unreadable.push({ path: item.path, reason: 'Could not read: ' + err.message }); }
    }
    state.grouped = PL.groupSourceFiles(files);
    state.grouped.ignored.push(...unreadable);
    const sems = Object.keys(state.grouped.sems).map(Number);
    state.selectedSems = new Set(sems);
    renderFiles();
    renderSemChips();
    setStatus(sems.length ? '' : 'No Learner/Marks files found. Check the folder.', sems.length ? '' : 'err');
    refresh();
  }

  function renderFiles() {
    const g = state.grouped;
    let html = '';
    for (const sem of Object.keys(g.sems).map(Number).sort((a, b) => a - b)) {
      const s = g.sems[sem];
      const cats = PL.categoriesInSem(s);
      html += `<details><summary>Sem ${sem}: ${cats.map(CAT).join(' + ')} – ${s.learner.length} learner file(s), ${s.marks.length} marks file(s)</summary><ul class="fileList">` +
        cats.map(c => s.learner.filter(f => f.category === c).map(f => `<li><b>${CAT(c)}</b> Learner – ${esc(f.path)} (${f.rows.length - 1} rows)</li>`).join('') +
          s.marks.filter(f => f.category === c).map(f => `<li><b>${CAT(c)}</b> Marks – ${esc(f.path)} (${f.rows.length - 1} rows)</li>`).join('')).join('') +
        '</ul></details>';
    }
    for (const w of g.warnings) html += `<div class="msg warn">${esc(w)}</div>`;
    if (g.ignored.length) {
      html += `<details><summary>${g.ignored.length} file(s) ignored</summary><ul class="fileList">` +
        g.ignored.map(i => `<li>${esc(i.path)} – ${esc(i.reason)}</li>`).join('') + '</ul></details>';
    }
    $('filesInfo').innerHTML = html;
  }

  function renderSemChips() {
    const avail = Object.keys(state.grouped.sems).map(Number);
    const max = Math.max(MAX_SEM, ...avail);
    let html = '';
    for (let s = 1; s <= max; s++) {
      const has = avail.includes(s);
      html += `<label class="chip${has ? '' : ' missing'}"><input type="checkbox" data-sem="${s}"${has ? '' : ' disabled'}${state.selectedSems.has(s) ? ' checked' : ''}> Sem ${s}${has ? '' : ' <small>(no files)</small>'}</label>`;
    }
    $('semChips').innerHTML = html;
    $('semBox').hidden = false;
  }

  $('semChips').addEventListener('change', e => {
    const s = Number(e.target.dataset.sem);
    if (!s) return;
    if (e.target.checked) state.selectedSems.add(s); else state.selectedSems.delete(s);
    refresh();
  });

  document.querySelector('.quick').addEventListener('click', e => {
    const mode = e.target.dataset.mode;
    if (!mode || !state.grouped) return;
    const avail = Object.keys(state.grouped.sems).map(Number);
    state.selectedSems = new Set(mode === 'none' ? [] : C.selectSems(avail, mode));
    renderSemChips();
    refresh();
  });

  // ---------- Step 4 ----------
  function ready() {
    return state.nifBytes && $('sheetSelect').value && $('programSelect').value && state.grouped && state.selectedSems.size > 0;
  }
  function refresh() {
    state.lastResult = null;
    $('previewBtn').disabled = !ready();
    $('downloadBtn').disabled = true;
    $('newStudentsBtn').disabled = true;
    $('results').innerHTML = '';
  }

  async function execute(dryRun) {
    const sems = [...state.selectedSems].sort((a, b) => a - b);
    const built = PL.buildSources(state.grouped, sems);
    const wb = await NX.loadWorkbook(state.nifBytes, deps); // always a fresh copy of the original
    const res = await PL.run({ workbook: wb, sheetName: $('sheetSelect').value, program: $('programSelect').value, sources: built.sources, sems, dryRun, pending: built.pending });
    return { wb, built, res, sems };
  }

  $('previewBtn').addEventListener('click', async () => {
    try {
      setStatus('Working…');
      const out = await execute(true);
      state.lastResult = out;
      renderResults(out);
      $('downloadBtn').disabled = out.res.plan.writes.length === 0;
      const ns = out.res.newStudents.rows.length;
      $('newStudentsBtn').disabled = ns === 0;
      const nsText = ns ? ` ${ns} student row(s) are not in this sheet – download them with "Download new students file".` : '';
      const dup = out.built.duplicates.length;
      if (!out.res.plan.writes.length) setStatus('Nothing to fill in the NIF: every matching cell is already filled, or no student matched.' + nsText + (dup ? ` ${dup} student(s) are in both Normal and Remaining – see below.` : ''), dup ? 'err' : (ns ? 'ok' : ''));
      else if (dup) setStatus(`Preview ready. ${dup} student(s) are in both Normal and Remaining – they are NOT filled, please check them below.` + nsText, 'err');
      else setStatus('Preview ready. Check it, then download.' + nsText, 'ok');
    } catch (err) {
      console.error(err);
      setStatus('Error: ' + err.message, 'err');
    }
  });

  $('downloadBtn').addEventListener('click', async () => {
    try {
      setStatus('Building file…');
      const { wb, res } = await execute(false);
      if (res.applied.refused.length) throw new Error(`${res.applied.refused.length} cell(s) were not empty at write time – nothing saved.`);
      const bytes = await wb.save();
      const name = state.nifName.replace(/\.xlsx$/i, '') + `_${$('sheetSelect').value}_filled.xlsx`.replace(/[^\w.\-]+/g, '_');
      downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
      setStatus(`Downloaded ${name} – ${res.applied.written} cells filled.`, 'ok');
    } catch (err) {
      console.error(err);
      setStatus('Error: ' + err.message, 'err');
    }
  });

  $('newStudentsBtn').addEventListener('click', async () => {
    try {
      setStatus('Building new students file…');
      const { res } = await execute(true);
      const ns = res.newStudents;
      if (!ns.rows.length) throw new Error('No missing students to write.');
      const bytes = await NX.buildNewStudentsWorkbook(state.nifBytes, deps, {
        sheetName: $('sheetSelect').value, headerRow: ns.headerRow, styleRows: ns.styleRows, rows: ns.rows.map(r => r.cells),
      });
      const name = (state.nifName.replace(/\.xlsx$/i, '') + `_${$('sheetSelect').value}_new_students.xlsx`).replace(/[^\w.\-]+/g, '_');
      downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
      setStatus(`Downloaded ${name} – ${ns.rows.length} student row(s).`, 'ok');
    } catch (err) {
      console.error(err);
      setStatus('Error: ' + err.message, 'err');
    }
  });

  function downloadBlob(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // ---------- results ----------
  function table(headers, rows, limit = 1000) {
    const shown = rows.slice(0, limit);
    return `<div class="tablewrap"><table><thead><tr>${headers.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>` +
      shown.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('') + '</tbody></table></div>' +
      (rows.length > limit ? `<p class="muted">Showing first ${limit} of ${rows.length}.</p>` : '');
  }

  function renderResults({ built, res, sems }) {
    const { plan, nif, newStudents } = res;
    const st = plan.stats;
    const program = $('programSelect').value;
    let html = '<div class="stats">' +
      [[st.rowsInScope, `NIF rows for ${sems.map(s => 'Sem ' + s).join(', ')}`], [st.rowsMatched, 'rows matched to data'],
        [st.cellsToWrite, 'empty cells to fill'], [st.cellsKeptDifferent, 'filled cells kept (different value)'],
        [st.unmatchedStudents, 'students not found in NIF'], [built.duplicates.length, 'in both Normal and Remaining (not filled)'],
        [newStudents.rows.length, 'rows for the new students file']]
        .map(([n, l]) => `<div class="stat"><b>${n}</b><span>${esc(l)}</span></div>`).join('') + '</div>';

    if (built.programs.length && !built.programs.some(p => C.normalizeText(p) === C.normalizeText(program))) {
      html += `<div class="msg err">The Learner files say the program is "${esc(built.programs.join(', '))}" but you selected "${esc(program)}". Check that you picked the right folder and program.</div>`;
    }
    for (const sem of sems) {
      const r = built.report[sem];
      if (r && r.missingColumns.length) {
        html += `<div class="msg warn">Sem ${sem}: the Learner file has no ${r.missingColumns.map(c => LEARNER_LABEL[c]).join(', ')} column – ${r.missingColumns.map(c => FIELD_LABEL[c]).join(', ')} will stay empty.</div>`;
      }
    }
    for (const e of built.errors.filter(e => !/is in both Normal and Remaining/.test(e))) html += `<div class="msg err">${esc(e)}</div>`;
    for (const n of built.notes || []) html += `<div class="msg ok">${esc(n)}</div>`;
    for (const w of plan.warnings) html += `<div class="msg warn">${esc(w)}</div>`;
    if (built.warnings.length) {
      html += `<details><summary>${built.warnings.length} note(s) about the source files</summary>` +
        built.warnings.map(w => `<div class="msg warn">${esc(w)}</div>`).join('') + '</details>';
    }

    const nameOf = r => (nif.rows.find(x => x.r === r) || { cells: {} }).cells.E || '';
    html += duplicateSection(built.duplicates, plan, nameOf);
    html += `<details open><summary>Cells that will be filled (${plan.writes.length})</summary>` +
      table(['Row', 'Candidate', 'Enrolment', 'Sem', 'Column', 'Value'],
        plan.writes.map(w => [w.row, nameOf(w.row), w.key, w.sem, `${FIELD_LABEL[w.field]} (${w.col})`, w.value])) + '</details>';
    const diff = plan.kept.filter(k => !k.same);
    if (diff.length) {
      html += `<details><summary>Already filled with a different value – NOT changed (${diff.length})</summary>` +
        table(['Row', 'Enrolment', 'Sem', 'Column', 'In sheet (kept)', 'From data'],
          diff.map(k => [k.row, k.key, k.sem, `${FIELD_LABEL[k.field]} (${k.col})`, k.existing, k.incoming])) + '</details>';
    }
    if (newStudents.rows.length) {
      html += `<details open class="newst"><summary>New students file – students with data but no row for that sem in this sheet (${newStudents.rows.length})</summary>` +
        '<p class="muted">These go into a separate workbook with the same columns as the NIF sheet. Academic Session is left empty. Use "Download new students file". Students in both Normal and Remaining are never added.</p>' +
        table(['Enrollment', 'Candidate', 'Sem', 'Folder', 'Built from', 'Learner data', 'Marks data'],
          newStudents.rows.map(r => {
            const u = plan.unmatched.find(x => x.key === r.key && x.sem === r.sem) || { categories: [] };
            return [r.key, r.name, r.sem, (u.categories || []).map(CAT).join(', '),
              r.template ? `their NIF row: ${r.template.sheet} row ${r.template.row}` : 'Learner/Marks file (not in NIF at all)', u.inLearner ? 'yes' : 'no', u.inMarks ? 'yes' : 'no'];
          })) + '</details>';
    }
    if (newStudents.skipped.length) {
      html += `<details open><summary>Not in this sheet, and NOT added to the new students file (${newStudents.skipped.length})</summary>` +
        table(['Enrollment', 'Sem', 'Why', 'Where they are'],
          newStudents.skipped.map(x => [x.key, x.sem, 'Already has a row for this sem in another sheet – not added',
            x.where.map(w => `${w.sheet} row ${w.row} (Sem ${w.sem})`).join('; ')])) + '</details>';
    }
    if (plan.unmatched.length) {
      const where = u => u.elsewhere.length
        ? u.elsewhere.map(e => `Sem ${e.sem}` + (C.normalizeText(e.program) === C.normalizeText(program) ? '' : ` (${e.program})`) + ` – row ${e.row}`).join('; ')
        : 'not in this sheet';
      html += `<details><summary>Students in the data but not in this sheet for this program/sem (${plan.unmatched.length})</summary>` +
        table(['Enrollment', 'Sem', 'Folder', 'In Learner file', 'In Marks file', 'Where they are in this sheet'],
          plan.unmatched.map(u => [u.key, u.sem, u.categories.map(CAT).join(', '), u.inLearner ? 'yes' : 'no', u.inMarks ? 'yes' : 'no', where(u)])) + '</details>';
    }
    if (plan.nifRowsWithoutData.length) {
      html += `<details><summary>NIF rows with no matching student in the data (${plan.nifRowsWithoutData.length})</summary>` +
        table(['Row', 'Candidate', 'Enrolment', 'Sem'], plan.nifRowsWithoutData.map(x => [x.row, nameOf(x.row), x.key, x.sem])) + '</details>';
    }
    html += '<button type="button" id="reportBtn">Download report (CSV)</button>';
    $('results').innerHTML = html;
    $('reportBtn').addEventListener('click', () => downloadReport(plan, nameOf, built.duplicates));
  }

  const SHOW = [['email', 'Email', 'learner'], ['contactNo', 'Contact', 'learner'], ['gender', 'Gender', 'learner'], ['dob', 'DOB', 'learner'],
    ['aadhaar', 'Aadhaar', 'learner'], ['abcId', 'ABC ID', 'learner'], ['totCredits', 'Credits', 'marks'], ['maxMarks', 'Max marks', 'marks'],
    ['obtMarks', 'Obtained', 'marks'], ['creditPoints', 'Credit pts', 'marks'], ['sgpa', 'SGPA', 'marks']];

  /** Error case: same enrollment in Normal and Remaining. Shown side by side, never filled. */
  function duplicateSection(dups, plan, nameOf) {
    if (!dups.length) return '';
    let html = `<details open id="duplicates" class="dups"><summary>Same student in both Normal and Remaining – please check (${dups.length})</summary>` +
      '<p class="muted">These students were found in both the Normal and the Remaining files (Learner and/or Marks) for the same semester. ' +
      'They are <b>not filled</b>. Fix the source files so each student is in only one folder, then run again. Values that differ are highlighted.</p>';
    for (const d of dups) {
      const rows = plan.pendingRows.filter(p => p.key === d.key && p.sem === d.sem).map(p => p.row);
      const files = ['learner', 'marks'].map(k => `${k === 'learner' ? 'Learner' : 'Marks'}: ${d.in[k].length ? d.in[k].map(CAT).join(' + ') : '–'}`).join(' · ');
      html += `<div class="dup"><div class="chead"><b>${esc(d.key)}</b> · Sem ${d.sem}` +
        (rows.length ? ` · ${esc(nameOf(rows[0]))} · NIF row ${rows.join(', ')}` : ' · <span class="muted">not in this sheet</span>') +
        ` · <span class="muted">${files}</span></div><table><thead><tr><th>Folder</th>` + SHOW.map(f => `<th>${f[1]}</th>`).join('') + '</tr></thead><tbody>';
      for (const x of d.categories) {
        html += `<tr><td>${CAT(x.category)}</td>` + SHOW.map(([k, , kind]) => {
          const v = x[kind] ? x[kind][k] : null;
          const vals = new Set(d.categories.map(y => JSON.stringify(y[kind] ? y[kind][k] : null)));
          return `<td${vals.size > 1 ? ' class="diff"' : ''}>${esc(v == null ? '–' : v)}</td>`;
        }).join('') + '</tr>';
      }
      html += '</tbody></table></div>';
    }
    return html + '</details>';
  }

  function downloadReport(plan, nameOf, dups) {
    const q = v => `"${String(v == null ? '' : v).replace(/"/g, '""')}"`;
    const lines = [['Type', 'Row', 'Candidate', 'Enrolment', 'Sem', 'Column', 'Value', 'Existing value'].map(q).join(',')];
    plan.writes.forEach(w => lines.push(['FILLED', w.row, nameOf(w.row), w.key, w.sem, FIELD_LABEL[w.field], w.value, ''].map(q).join(',')));
    plan.kept.filter(k => !k.same).forEach(k => lines.push(['KEPT (different)', k.row, nameOf(k.row), k.key, k.sem, FIELD_LABEL[k.field], k.incoming, k.existing].map(q).join(',')));
    plan.unmatched.forEach(u => lines.push(['NOT IN SHEET', '', '', u.key, u.sem, '', '', ''].map(q).join(',')));
    const ns = state.lastResult ? state.lastResult.res.newStudents : { rows: [], skipped: [] };
    ns.rows.forEach(r => lines.push(['NEW STUDENT (separate file)', '', r.name, r.key, r.sem, '', r.template ? `from ${r.template.sheet} row ${r.template.row}` : 'from Learner/Marks file', ''].map(q).join(',')));
    ns.skipped.forEach(x => lines.push(['NOT ADDED – ROW IN OTHER SHEET', '', '', x.key, x.sem, '', '', x.where.map(w => `${w.sheet} row ${w.row}`).join('; ')].map(q).join(',')));
    plan.nifRowsWithoutData.forEach(x => lines.push(['NO DATA', x.row, nameOf(x.row), x.key, x.sem, '', '', ''].map(q).join(',')));
    (dups || []).forEach(d => {
      const rows = plan.pendingRows.filter(p => p.key === d.key && p.sem === d.sem).map(p => p.row);
      lines.push(['IN BOTH NORMAL AND REMAINING – NOT FILLED', rows.join(' '), rows.length ? nameOf(rows[0]) : '', d.key, d.sem,
        `Learner: ${d.in.learner.map(CAT).join('+') || '-'}; Marks: ${d.in.marks.map(CAT).join('+') || '-'}`, '', ''].map(q).join(','));
    });
    downloadBlob(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv' }), 'nif_fill_report.csv');
  }
})();
