// MSCA PF Check: runs scripts/pf_check.py (copied to py/pf_check.py) in the browser with Pyodide.
// The file is read with FileReader and written to Pyodide's in-memory file system. Nothing is sent anywhere.
'use strict';
(function () {
  const $ = (id) => document.getElementById(id);
  const status = (msg, err) => { const s = $('status'); s.textContent = msg; s.classList.toggle('err', !!err); };
  const ORDER = { FORMAT: 0, MISSING: 1, CHECK: 2, WARN: 3, INFO: 4 };
  const LABEL = { FORMAT: 'Format', MISSING: 'Missing', CHECK: 'Check', WARN: 'Warning', INFO: 'Info' };
  let py = null, pdfReady = false, busy = false;
  const t0 = performance.now();

  const ready = (async () => {
    py = await loadPyodide();
    const src = await (await fetch('py/pf_check.py', { cache: 'no-cache' })).text();
    py.FS.mkdirTree('/py'); py.FS.mkdirTree('/work');
    py.FS.writeFile('/py/pf_check.py', src);
    py.runPython(`
import sys, os, json
sys.path.insert(0, '/py')
import pf_check
def _go(mode, name, months):
    os.chdir('/work')
    if mode == 'auto':
        mode = pf_check.guess(name)
    res = pf_check.run_b1(name, months) if mode == 'b1' else pf_check.run_b2(name)
    return json.dumps({'res': res, 'text': pf_check.render(res)}, ensure_ascii=False)
`);
    window.__pfReadyMs = Math.round(performance.now() - t0);
    status('Ready. Drop a file (checker loaded in ' + (window.__pfReadyMs / 1000).toFixed(1) + ' s).');
  })().catch((e) => { status('Could not load the checker: ' + e.message + '. Try reloading the page.', true); throw e; });

  async function check(name, bytes) {
    if (busy) return;
    busy = true;
    try {
      status('Loading the checker…');
      await ready;
      const lower = name.toLowerCase();
      if (lower.endsWith('.pdf') && !pdfReady) {
        status('Loading the PDF engine (about 17 MB, once)…');
        await py.loadPackage('pymupdf');
        pdfReady = true;
      }
      status('Checking ' + name + '…');
      const safe = name.replace(/[\\/]/g, '_');
      for (const f of py.FS.readdir('/work')) if (f !== '.' && f !== '..') py.FS.unlink('/work/' + f);
      py.FS.writeFile('/work/' + safe, bytes);
      const m = parseInt($('months').value, 10);
      const go = py.globals.get('_go');
      const out = JSON.parse(go($('part').value, safe, Number.isFinite(m) ? m : null));
      go.destroy();
      py.FS.unlink('/work/' + safe);
      show(out.res, out.text);
      status('Done. Checked in your browser; the file was not uploaded.');
    } catch (e) {
      const msg = String(e.message || e).split('\n').filter(Boolean).pop();
      status('Could not read this file: ' + msg + '. Is it a .docx or a PDF exported from Word?', true);
    } finally { busy = false; }
  }

  function el(tag, cls, text) { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }

  function show(res, text) {
    $('result').classList.remove('hidden');
    const sum = $('summary'); sum.innerHTML = '';
    const b = (t) => el('b', null, t);
    sum.append('Part ', b(res.part), ' · ');
    if (res.part === 'B-1') {
      sum.append(b(String(res.words)), ' words · ', b(res.pages ? res.pages + ' pages' : '≈' + res.pages_estimate + ' pages (estimate)'),
        ' (limit 10) · duration ', b(res.months + ' months'), ' · sections found: ' + res.sections_found.length + '/12');
    } else {
      sum.append('sections found: ' + res.sections_found.join(', '));
    }
    const issues = res.issues.slice().sort((a, b2) => (ORDER[a.level] ?? 9) - (ORDER[b2.level] ?? 9));
    const counts = $('counts'); counts.innerHTML = '';
    const n = {};
    issues.forEach((i) => { n[i.level] = (n[i.level] || 0) + 1; });
    Object.keys(ORDER).forEach((k) => { if (n[k]) counts.append(el('span', 'pill lv-' + k, LABEL[k] + ': ' + n[k])); });
    if (!issues.length) counts.append(el('span', 'pill lv-INFO', 'No issues found'));
    const ul = $('issues'); ul.innerHTML = '';
    issues.forEach((i) => {
      const li = el('li');
      li.append(el('span', 'pill lv-' + i.level, LABEL[i.level] || i.level));
      const d = el('div');
      d.append(el('span', 'where', '[' + i.where + '] '), i.what);
      if (i.fix) d.append(el('span', 'fix', i.fix));
      li.append(d); ul.append(li);
    });
    $('footnote').textContent = 'Checked against ' + res.template + '. The checker matches words: confirm each "Missing" by reading. ' +
      'A clean report is not an admissibility or eligibility verdict.';
    $('report-text').textContent = text;
    $('result').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function readFile(f) {
    if (f.size > 40 * 1024 * 1024) { status('File too large (over 40 MB).', true); return; }
    const r = new FileReader();
    r.onload = () => check(f.name, new Uint8Array(r.result));
    r.onerror = () => status('Could not read the file.', true);
    r.readAsArrayBuffer(f);
  }

  const drop = $('drop');
  $('file').addEventListener('change', (e) => { if (e.target.files[0]) readFile(e.target.files[0]); e.target.value = ''; });
  ['dragenter', 'dragover'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', (e) => { const f = e.dataTransfer.files[0]; if (f) readFile(f); });
  $('sample').addEventListener('click', async () => {
    const buf = await (await fetch('sample/sample-part-b1.docx')).arrayBuffer();
    check('sample-part-b1.docx', new Uint8Array(buf));
  });
  $('copy').addEventListener('click', async () => {
    try { await navigator.clipboard.writeText($('report-text').textContent); status('Report copied.'); }
    catch (e) { status('Copy failed: open "Plain-text report" and select it.', true); }
  });
  // test hook: lets the headless test feed bytes without a file dialog
  window.__pfCheck = (name, bytes) => check(name, bytes);
  window.__pfReady = ready;
})();
