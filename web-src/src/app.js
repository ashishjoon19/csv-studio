'use strict';
(function () {
  const E = window.CsvEngine, X = window.CsvXlsx;
  const $ = (id) => document.getElementById(id);
  const ROW_H = 24, NUM_W = 56, OVERSCAN = 6;

  const state = { sheets: [], active: -1, opts: { delimiter: 'auto', encoding: 'auto', keepText: false }, nextId: 1 };
  let drag = null;

  const el = {
    scroller: $('scroller'), inner: $('inner'), head: $('head'), rows: $('rows'), empty: $('empty'), loading: $('loading'),
    fcol: $('fcol'), fop: $('fop'), fv1: $('fv1'), fv2: $('fv2'), scol: $('scol'), sdir: $('sdir'), topn: $('topn'), cs: $('cs'),
    sql: $('sql'), sqlerr: $('sqlerr'), cellref: $('cellref'), cellval: $('cellval'), stL: $('stL'), stR: $('stR'),
    tablist: $('tablist'), ctx: $('ctx'), toast: $('toast'), file: $('file'), modal: $('modal'), modalCard: $('modalCard'),
    btnRestore: $('btnRestore'),
  };

  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const active = () => state.sheets[state.active] || null;

  function toast(msg, bad) {
    el.toast.textContent = msg;
    el.toast.className = bad ? 'bad' : '';
    clearTimeout(toast.t);
    toast.t = setTimeout(() => el.toast.classList.add('hide'), bad ? 6000 : 2800);
  }

  // ------------------------------------------------------------ filter-bar plumbing
  E.FILTER_OPS.forEach(([v, l]) => { const o = document.createElement('option'); o.value = v; o.textContent = l; el.fop.appendChild(o); });
  { const o = document.createElement('option'); o.value = 'none'; o.textContent = '(no filter)'; el.fop.insertBefore(o, el.fop.firstChild); el.fop.value = 'none'; }

  function emptyView() { return { sql: '', fcol: '(Any column)', fop: 'none', fv1: '', fv2: '', cs: false, sortCol: '', sortDir: 'asc', top: 0 }; }

  function readControls(sh) {
    const v = sh.view;
    v.sql = el.sql.value;
    v.fcol = el.fcol.value || '(Any column)';
    v.fop = el.fop.value;
    v.fv1 = el.fv1.value;
    v.fv2 = el.fv2.value;
    v.cs = el.cs.checked;
    v.top = Math.max(0, parseInt(el.topn.value, 10) || 0);
    const sc = el.scol.value;
    v.sortCol = sc === '' ? '' : sc;
  }

  function fillSelect(sel, items, current, first) {
    sel.innerHTML = '';
    const all = first ? [first].concat(items) : items.slice();
    if (current && !all.includes(current) && current !== '') all.push(current);
    for (const it of all) { const o = document.createElement('option'); o.value = it === '(No sorting)' ? '' : it; o.textContent = it; sel.appendChild(o); }
    sel.value = current === '' && first === '(No sorting)' ? '' : current;
    if (sel.value !== (current === '' && first === '(No sorting)' ? '' : current)) sel.selectedIndex = 0;
  }

  function syncControls(sh) {
    const v = sh.view;
    const headers = sh.result ? sh.result.headers : sh.table.headers;
    fillSelect(el.fcol, headers, v.fcol, '(Any column)');
    fillSelect(el.scol, headers, v.sortCol, '(No sorting)');
    el.fop.value = v.fop;
    el.fv1.value = v.fv1; el.fv2.value = v.fv2;
    el.fv2.classList.toggle('hide', v.fop !== 'between');
    el.fv1.classList.toggle('hide', v.fop === 'empty' || v.fop === 'notempty');
    el.cs.checked = v.cs;
    el.topn.value = v.top || 0;
    el.sql.value = v.sql;
    el.sdir.innerHTML = v.sortDir === 'desc' ? '&#9660; Z-A' : '&#9650; A-Z';
  }

  // ------------------------------------------------------------ compute + render
  function recompute(sh, keepScroll) {
    sh = sh || active();
    if (!sh) return;
    let err = '';
    try {
      const res = E.applyView(sh.table, sh.view);
      const hkey = res.headers.join('\u0001');
      if (sh.hkey !== hkey) { sh.hkey = hkey; sh.widths = calcWidths(res); sh.sel = null; }
      sh.result = res;
    } catch (e) {
      err = e.message || String(e);
    }
    if (sh === active()) {
      el.sqlerr.textContent = err;
      el.sqlerr.classList.toggle('hide', !err);
      el.sql.classList.toggle('err', !!err);
      if (!err) { syncControls(sh); }
      renderAll(keepScroll);
    }
    sh.error = err;
  }

  function calcWidths(res) {
    const w = res.headers.map((h) => Math.min(320, Math.max(70, 34 + String(h).length * 8)));
    const n = Math.min(res.rows.length, 150);
    for (let r = 0; r < n; r++) {
      const row = res.rows[r];
      for (let c = 0; c < w.length; c++) {
        const v = row[c];
        if (v) { const px = Math.min(320, 18 + Math.min(v.length, 60) * 7.2); if (px > w[c]) w[c] = px; }
      }
    }
    return w.map(Math.round);
  }

  function renderAll(keepScroll) {
    const sh = active();
    el.empty.classList.toggle('hide', !!sh);
    renderTabs();
    el.btnRestore.disabled = !(sh && sh.orig);
    if (!sh || !sh.result) {
      el.head.innerHTML = ''; el.rows.innerHTML = '';
      el.inner.style.width = '0'; el.inner.style.height = '0';
      el.stL.textContent = sh ? '' : '  Ready'; el.stR.textContent = '';
      el.cellref.textContent = '–'; el.cellval.textContent = '';
      return;
    }
    renderHead();
    if (!keepScroll) { el.scroller.scrollTop = 0; el.scroller.scrollLeft = 0; }
    layout();
    renderRows();
    updateStatus();
  }

  function totalWidth(sh) { return NUM_W + sh.widths.reduce((a, b) => a + b, 0); }

  function layout() {
    const sh = active(); if (!sh || !sh.result) return;
    el.inner.style.width = totalWidth(sh) + 'px';
    el.inner.style.height = (30 + sh.result.rows.length * ROW_H) + 'px';
  }

  function renderHead() {
    const sh = active();
    const res = sh.result, v = sh.view;
    let html = '<div class="corner"></div>';
    res.headers.forEach((h, c) => {
      const sorted = v.sortCol === h;
      html += '<div class="h" data-c="' + c + '" style="width:' + sh.widths[c] + 'px" title="' + esc(h) + ' (click to sort)"><span class="cl">' + E.colLetters(c) + '</span><span class="ht">' + esc(h) + '</span>' +
        (sorted ? '<span class="sa">' + (v.sortDir === 'desc' ? '&#9660;' : '&#9650;') + '</span>' : '') + '<i class="rz" data-c="' + c + '"></i></div>';
    });
    el.head.style.width = totalWidth(sh) + 'px';
    el.head.innerHTML = html;
  }

  const NUMLIKE = /^-?\d+(\.\d+)?$/;
  function renderRows() {
    const sh = active();
    if (!sh || !sh.result) return;
    const rows = sh.result.rows, n = rows.length;
    const st = el.scroller.scrollTop, vh = el.scroller.clientHeight;
    const first = Math.max(0, Math.floor((st - 30) / ROW_H) - OVERSCAN);
    const last = Math.min(n - 1, Math.ceil((st + vh) / ROW_H) + OVERSCAN);
    const sel = sh.sel;
    let r1 = -1, r2 = -1, c1 = -1, c2 = -1;
    if (sel) { r1 = Math.min(sel.ar, sel.fr); r2 = Math.max(sel.ar, sel.fr); c1 = Math.min(sel.ac, sel.fc); c2 = Math.max(sel.ac, sel.fc); }
    const w = sh.widths;
    const out = [];
    for (let r = first; r <= last; r++) {
      const row = rows[r];
      let h = '<div class="row' + (r % 2 ? ' odd' : '') + '"><div class="rn" data-r="' + r + '">' + (r + 1) + '</div>';
      for (let c = 0; c < w.length; c++) {
        const v = row[c] === undefined ? '' : row[c];
        let cls = 'c';
        if (v !== '' && NUMLIKE.test(v) && !/^-?0\d/.test(v)) cls += ' num';
        if (sel && r >= r1 && r <= r2 && c >= c1 && c <= c2) cls += ' sel';
        if (sel && r === sel.fr && c === sel.fc) cls += ' focus';
        const shown = v.length > 400 ? v.slice(0, 400) + '…' : v;
        h += '<div class="' + cls + '" data-r="' + r + '" data-c="' + c + '" style="width:' + w[c] + 'px">' + esc(shown.indexOf('\n') >= 0 ? shown.replace(/\r?\n/g, ' ⏎ ') : shown) + '</div>';
      }
      out.push(h + '</div>');
    }
    el.rows.style.top = (30 + first * ROW_H) + 'px';
    el.rows.style.width = totalWidth(sh) + 'px';
    el.rows.innerHTML = out.join('');
  }

  let raf = 0;
  function scheduleRows() { if (!raf) raf = requestAnimationFrame(() => { raf = 0; renderRows(); }); }
  el.scroller.addEventListener('scroll', scheduleRows);
  window.addEventListener('resize', scheduleRows);

  function updateStatus() {
    const sh = active();
    if (!sh || !sh.result) return;
    const r = sh.result;
    const fmt = (n) => n.toLocaleString();
    const bits = ['  Showing ' + fmt(r.rows.length) + ' of ' + fmt(r.total) + ' rows', 'Matched: ' + fmt(r.matched), fmt(r.headers.length) + ' columns'];
    if (sh.table.delimiter) bits.push('delimiter ' + (sh.table.delimiter === '\t' ? 'TAB' : "'" + sh.table.delimiter + "'") + ', ' + sh.table.encoding);
    if (sh.orig) bits.push('cleaned (original kept)');
    el.stL.textContent = bits.join('  |  ');
    // selection stats
    const sel = sh.sel;
    if (!sel) { el.stR.textContent = ''; el.cellref.textContent = '–'; el.cellval.textContent = ''; return; }
    const r1 = Math.min(sel.ar, sel.fr), r2 = Math.max(sel.ar, sel.fr), c1 = Math.min(sel.ac, sel.fc), c2 = Math.max(sel.ac, sel.fc);
    let cnt = 0, nn = 0, sum = 0, min = Infinity, max = -Infinity;
    const limit = 400000;
    let seen = 0;
    outer: for (let rr = r1; rr <= r2; rr++) {
      const row = r.rows[rr];
      for (let cc = c1; cc <= c2; cc++) {
        if (++seen > limit) break outer;
        const v = row[cc];
        if (v === undefined || v === '') continue;
        cnt++;
        const n = E.parseNumber(v);
        if (n !== null) { nn++; sum += n; if (n < min) min = n; if (n > max) max = n; }
      }
    }
    const single = r1 === r2 && c1 === c2;
    el.cellref.textContent = single ? E.colLetters(sel.fc) + (sel.fr + 1) : E.colLetters(c1) + (r1 + 1) + ':' + E.colLetters(c2) + (r2 + 1);
    const fv = r.rows[sel.fr][sel.fc];
    el.cellval.textContent = fv === undefined ? '' : fv;
    if (single) el.stR.textContent = '';
    else {
      let t = 'Count: ' + cnt.toLocaleString();
      if (nn) t += '   Sum: ' + E.fmtNum(sum) + '   Avg: ' + E.fmtNum(sum / nn) + '   Min: ' + E.fmtNum(min) + '   Max: ' + E.fmtNum(max);
      el.stR.textContent = t + '  ';
    }
  }

  function renderTabs() {
    el.tablist.innerHTML = state.sheets.map((s, i) =>
      '<div class="tab' + (i === state.active ? ' active' : '') + '" data-i="' + i + '" title="' + esc(s.name) + '"><span class="n">' + esc(s.name) + '</span><span class="x" data-x="' + i + '">&times;</span></div>').join('');
  }

  // ------------------------------------------------------------ selection / grid mouse
  function cellFromEvent(e) {
    const t = e.target.closest ? e.target.closest('.c') : null;
    if (!t) return null;
    return { r: +t.dataset.r, c: +t.dataset.c };
  }
  el.scroller.addEventListener('mousedown', (e) => {
    const sh = active(); if (!sh || !sh.result) return;
    if (e.button === 2) return;
    const rz = e.target.closest && e.target.closest('.rz');
    if (rz) {
      const c = +rz.dataset.c;
      drag = { type: 'resize', c, x0: e.clientX, w0: sh.widths[c] };
      e.preventDefault();
      return;
    }
    const rn = e.target.closest && e.target.closest('.rn');
    if (rn) {
      const r = +rn.dataset.r;
      sh.sel = { ar: r, ac: 0, fr: r, fc: sh.result.headers.length - 1 };
      renderRows(); updateStatus(); el.scroller.focus();
      return;
    }
    const cell = cellFromEvent(e);
    if (!cell) return;
    if (e.shiftKey && sh.sel) { sh.sel.fr = cell.r; sh.sel.fc = cell.c; }
    else sh.sel = { ar: cell.r, ac: cell.c, fr: cell.r, fc: cell.c };
    drag = { type: 'select' };
    renderRows(); updateStatus(); el.scroller.focus();
  });
  window.addEventListener('mousemove', (e) => {
    if (!drag) return;
    const sh = active(); if (!sh) return;
    if (drag.type === 'resize') {
      sh.widths[drag.c] = Math.max(40, Math.min(900, drag.w0 + e.clientX - drag.x0));
      renderHead(); layout(); scheduleRows();
    } else if (drag.type === 'select') {
      const t = document.elementFromPoint(e.clientX, e.clientY);
      const c = t && t.closest ? t.closest('.c') : null;
      if (c && sh.sel) {
        const r = +c.dataset.r, cc = +c.dataset.c;
        if (r !== sh.sel.fr || cc !== sh.sel.fc) { sh.sel.fr = r; sh.sel.fc = cc; renderRows(); updateStatus(); }
      }
    }
  });
  window.addEventListener('mouseup', () => { drag = null; });

  el.head.addEventListener('click', (e) => {
    const sh = active(); if (!sh || !sh.result) return;
    if (e.target.closest('.rz')) return;
    const h = e.target.closest('.h'); if (!h) return;
    const name = sh.result.headers[+h.dataset.c];
    const v = sh.view;
    if (v.sortCol !== name) { v.sortCol = name; v.sortDir = 'asc'; }
    else if (v.sortDir === 'asc') v.sortDir = 'desc';
    else { v.sortCol = ''; v.sortDir = 'asc'; }
    recompute(sh, true);
  });

  el.scroller.addEventListener('keydown', (e) => {
    const sh = active(); if (!sh || !sh.result || !sh.sel) return;
    const mod = e.ctrlKey || e.metaKey;
    if (mod && (e.key === 'c' || e.key === 'C')) { e.preventDefault(); copyText(selectionText(sh)); toast('Copied'); return; }
    if (mod && (e.key === 'a' || e.key === 'A')) { e.preventDefault(); sh.sel = { ar: 0, ac: 0, fr: sh.result.rows.length - 1, fc: sh.result.headers.length - 1 }; renderRows(); updateStatus(); return; }
    const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], PageUp: [-20, 0], PageDown: [20, 0], Home: [0, -9999], End: [0, 9999] }[e.key];
    if (!d) return;
    e.preventDefault();
    const maxR = sh.result.rows.length - 1, maxC = sh.result.headers.length - 1;
    const s = sh.sel;
    const nr = Math.max(0, Math.min(maxR, s.fr + d[0])), nc = Math.max(0, Math.min(maxC, s.fc + d[1]));
    if (e.shiftKey) { s.fr = nr; s.fc = nc; } else sh.sel = { ar: nr, ac: nc, fr: nr, fc: nc };
    ensureVisible(sh.sel.fr, sh.sel.fc);
    renderRows(); updateStatus();
  });

  function ensureVisible(r, c) {
    const sh = active();
    const sc = el.scroller;
    const top = 30 + r * ROW_H, bottom = top + ROW_H;
    if (top - 30 < sc.scrollTop) sc.scrollTop = top - 30;
    else if (bottom > sc.scrollTop + sc.clientHeight) sc.scrollTop = bottom - sc.clientHeight;
    let left = NUM_W; for (let i = 0; i < c; i++) left += sh.widths[i];
    const right = left + sh.widths[c];
    if (left - NUM_W < sc.scrollLeft) sc.scrollLeft = left - NUM_W;
    else if (right > sc.scrollLeft + sc.clientWidth) sc.scrollLeft = right - sc.clientWidth;
  }

  function selectionText(sh) {
    const s = sh.sel; if (!s) return '';
    const r1 = Math.min(s.ar, s.fr), r2 = Math.max(s.ar, s.fr), c1 = Math.min(s.ac, s.fc), c2 = Math.max(s.ac, s.fc);
    const lines = [];
    for (let r = r1; r <= Math.min(r2, r1 + 200000); r++) lines.push(sh.result.rows[r].slice(c1, c2 + 1).map((v) => (/[\t\n"]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v)).join('\t'));
    return lines.join('\n');
  }
  function copyText(t) {
    if (navigator.clipboard && window.isSecureContext) { navigator.clipboard.writeText(t).catch(() => fallbackCopy(t)); return; }
    fallbackCopy(t);
  }
  function fallbackCopy(t) {
    const ta = document.createElement('textarea');
    ta.value = t; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    try { document.execCommand('copy'); } catch (e) { /* ignore */ }
    document.body.removeChild(ta);
    el.scroller.focus();
  }

  // ------------------------------------------------------------ context menu
  el.scroller.addEventListener('contextmenu', (e) => {
    const sh = active(); if (!sh || !sh.result) return;
    const cell = cellFromEvent(e);
    if (!cell) return;
    e.preventDefault();
    if (!sh.sel || cell.r < Math.min(sh.sel.ar, sh.sel.fr) || cell.r > Math.max(sh.sel.ar, sh.sel.fr) || cell.c < Math.min(sh.sel.ac, sh.sel.fc) || cell.c > Math.max(sh.sel.ac, sh.sel.fc)) {
      sh.sel = { ar: cell.r, ac: cell.c, fr: cell.r, fc: cell.c };
      renderRows(); updateStatus();
    }
    const col = sh.result.headers[cell.c];
    const val = sh.result.rows[cell.r][cell.c] || '';
    const short = val.length > 28 ? val.slice(0, 28) + '…' : val;
    const items = [
      ['lbl', 'Column: ' + col],
      ['f:eq', 'Filter: = "' + short + '"'], ['f:ne', 'Filter: != "' + short + '"'], ['f:contains', 'Filter: contains "' + short + '"'],
      ['f:gt', 'Filter: > "' + short + '"'], ['f:lt', 'Filter: < "' + short + '"'], ['f:empty', 'Filter: is empty'], ['f:notempty', 'Filter: is not empty'],
      ['hr'],
      ['s:asc', 'Sort ascending'], ['s:desc', 'Sort descending'],
      ['hr'],
      ['copycell', 'Copy cell'], ['copyrow', 'Copy row'], ['copysel', 'Copy selection'],
      ['hr'],
      ['unwrap', 'Unwrap ="..." in \'' + col + '\' (1-click)'],
      ['clean', 'Clean / Regex on \'' + col + '\'…'],
      ['hr'],
      ['clear', 'Clear filter / SQL / sort'],
    ];
    el.ctx.innerHTML = items.map((it) => it[0] === 'hr' ? '<hr>' : '<div data-a="' + it[0] + '" class="' + (it[0] === 'lbl' ? 'lbl' : '') + '">' + esc(it[1]) + '</div>').join('');
    el.ctx.classList.remove('hide');
    const x = Math.min(e.clientX, window.innerWidth - 260), y = Math.min(e.clientY, window.innerHeight - el.ctx.offsetHeight - 8);
    el.ctx.style.left = x + 'px'; el.ctx.style.top = Math.max(4, y) + 'px';
    el.ctx.onclick = (ev) => {
      const a = ev.target.dataset.a; if (!a || a === 'lbl') return;
      el.ctx.classList.add('hide');
      const v = sh.view;
      if (a.startsWith('f:')) {
        v.fcol = col; v.fop = a.slice(2); v.fv1 = val; v.fv2 = '';
        recompute(sh);
      } else if (a.startsWith('s:')) { v.sortCol = col; v.sortDir = a.slice(2); recompute(sh, true); }
      else if (a === 'copycell') { copyText(val); toast('Copied'); }
      else if (a === 'copyrow') { copyText(sh.result.rows[cell.r].join('\t')); toast('Row copied'); }
      else if (a === 'copysel') { copyText(selectionText(sh)); toast('Copied'); }
      else if (a === 'unwrap') applyClean(sh, sourceColIndex(sh, col), 'unwrap', {});
      else if (a === 'clean') openClean(col);
      else if (a === 'clear') resetView();
    };
  });
  document.addEventListener('mousedown', (e) => { if (!el.ctx.contains(e.target)) el.ctx.classList.add('hide'); });
  window.addEventListener('blur', () => el.ctx.classList.add('hide'));

  // ------------------------------------------------------------ tabs
  el.tablist.addEventListener('click', (e) => {
    const x = e.target.closest('[data-x]');
    if (x) { closeSheet(+x.dataset.x); return; }
    const t = e.target.closest('.tab');
    if (t) switchSheet(+t.dataset.i);
  });
  function switchSheet(i) {
    const cur = active();
    if (cur) { readControls(cur); cur.scrollTop = el.scroller.scrollTop; cur.scrollLeft = el.scroller.scrollLeft; }
    state.active = i;
    const sh = active();
    if (sh) {
      syncControls(sh);
      el.sqlerr.textContent = sh.error || ''; el.sqlerr.classList.toggle('hide', !sh.error); el.sql.classList.toggle('err', !!sh.error);
      renderAll(true);
      el.scroller.scrollTop = sh.scrollTop || 0; el.scroller.scrollLeft = sh.scrollLeft || 0;
      renderRows();
    } else renderAll();
  }
  function closeSheet(i) {
    state.sheets.splice(i, 1);
    if (state.active >= state.sheets.length) state.active = state.sheets.length - 1;
    if (i < state.active) state.active--;
    const sh = active();
    if (sh) { syncControls(sh); renderAll(); } else { el.sql.value = ''; el.sqlerr.classList.add('hide'); fillSelect(el.fcol, [], '(Any column)', '(Any column)'); fillSelect(el.scol, [], '', '(No sorting)'); renderAll(); }
  }

  // ------------------------------------------------------------ file loading
  function showLoading(on, msg) { el.loading.textContent = msg || 'Loading…'; el.loading.classList.toggle('hide', !on); }
  const tick = () => new Promise((r) => setTimeout(r, 30));

  async function openFiles(fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    let added = 0;
    for (const f of files) {
      if (/\.(xlsx|xls|xlsm|zip|pdf|docx?)$/i.test(f.name)) { toast('"' + f.name + '" is not a CSV/TSV/TXT file.', true); continue; }
      showLoading(true, 'Reading ' + f.name + '…');
      await tick();
      try {
        const buf = await f.arrayBuffer();
        showLoading(true, 'Parsing ' + f.name + '…');
        await tick();
        const table = E.loadCsvBuffer(buf, state.opts);
        if (!table.headers.length) { toast('"' + f.name + '" is empty.', true); continue; }
        const sh = { id: state.nextId++, name: f.name.replace(/\.[^.]+$/, '') || f.name, table, orig: null, view: emptyView(), result: null, widths: [], sel: null, hkey: null, error: '' };
        const cur = active(); if (cur) readControls(cur);
        state.sheets.push(sh);
        state.active = state.sheets.length - 1;
        syncControls(sh);
        recompute(sh);
        added++;
      } catch (e) {
        toast('Could not open "' + f.name + '": ' + e.message, true);
      }
    }
    showLoading(false);
    if (added) toast('Opened ' + added + ' file' + (added > 1 ? 's' : ''));
  }

  $('btnOpen').addEventListener('click', () => el.file.click());
  $('btnAddTab').addEventListener('click', () => el.file.click());
  el.file.addEventListener('change', () => { openFiles(el.file.files).then(() => { el.file.value = ''; }); });
  let dragDepth = 0;
  window.addEventListener('dragenter', (e) => { e.preventDefault(); dragDepth++; document.body.classList.add('dragging'); });
  window.addEventListener('dragleave', () => { dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) document.body.classList.remove('dragging'); });
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => { e.preventDefault(); dragDepth = 0; document.body.classList.remove('dragging'); if (e.dataTransfer && e.dataTransfer.files.length) openFiles(e.dataTransfer.files); });

  // ------------------------------------------------------------ controls wiring
  function applyControls() { const sh = active(); if (!sh) return; readControls(sh); recompute(sh, true); }
  $('btnApply').addEventListener('click', applyControls);
  $('btnRun').addEventListener('click', applyControls);
  [el.fcol, el.fop, el.scol, el.cs].forEach((c) => c.addEventListener('change', () => {
    const sh = active(); if (!sh) return;
    if (c === el.scol) sh.view.sortDir = sh.view.sortDir || 'asc';
    applyControls();
  }));
  el.fop.addEventListener('change', () => {
    el.fv2.classList.toggle('hide', el.fop.value !== 'between');
    el.fv1.classList.toggle('hide', el.fop.value === 'empty' || el.fop.value === 'notempty');
  });
  [el.fv1, el.fv2, el.topn].forEach((i) => i.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); applyControls(); } }));
  el.topn.addEventListener('change', applyControls);
  el.sql.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); applyControls(); } });
  el.sdir.addEventListener('click', () => { const sh = active(); if (!sh) return; readControls(sh); sh.view.sortDir = sh.view.sortDir === 'desc' ? 'asc' : 'desc'; recompute(sh, true); });
  function resetView() {
    const sh = active(); if (!sh) return;
    sh.view = emptyView(); sh.sel = null;
    syncControls(sh); recompute(sh);
  }
  $('btnReset').addEventListener('click', resetView);

  $('btnExamples').addEventListener('click', (e) => {
    const sh = active();
    const h = sh ? sh.table.headers : ['Salary', 'Department', 'City'];
    const c1 = h[0], c2 = h[1] || h[0], num = h.find((x) => /salary|amount|price|total|qty|age|score|marks/i.test(x)) || h[h.length - 1];
    const q = (n) => /^[A-Za-z_][A-Za-z0-9_]*$/.test(n) ? n : '[' + n + ']';
    const ex = [
      'SELECT TOP 100 * FROM data WHERE ' + q(num) + ' > 1000 ORDER BY ' + q(num) + ' DESC',
      'SELECT ' + q(c1) + ', ' + q(c2) + ' FROM data WHERE ' + q(c2) + " LIKE 'A%' LIMIT 50",
      'SELECT ' + q(c2) + ', COUNT(*) AS total, AVG(' + q(num) + ') AS average FROM data GROUP BY ' + q(c2) + ' HAVING COUNT(*) > 1 ORDER BY total DESC',
      'SELECT DISTINCT ' + q(c2) + ' FROM data ORDER BY ' + q(c2),
      'SELECT * FROM data WHERE ' + q(num) + ' BETWEEN 1000 AND 5000 AND (' + q(c2) + " = 'X' OR " + q(c2) + " = 'Y')",
      'SELECT * FROM data WHERE ' + q(c1) + ' IS NULL OR ' + q(c2) + " IN ('A','B')",
      q(num) + ' > 1000 AND ' + q(c2) + ' contains Eng',
      q(c1) + ' regex ^=\"0',
    ];
    el.ctx.innerHTML = '<div class="lbl">Click to insert (the table name after FROM is ignored)</div>' + ex.map((t, i) => '<div data-i="' + i + '" title="' + esc(t) + '">' + esc(t) + '</div>').join('');
    el.ctx.classList.remove('hide');
    const r = e.currentTarget.getBoundingClientRect();
    el.ctx.style.left = Math.max(4, Math.min(r.left, window.innerWidth - 540)) + 'px'; el.ctx.style.top = (r.bottom + 2) + 'px';
    el.ctx.style.maxWidth = '520px';
    el.ctx.onclick = (ev) => {
      const i = ev.target.dataset.i; if (i === undefined) return;
      el.ctx.classList.add('hide'); el.ctx.style.maxWidth = '';
      el.sql.value = ex[+i]; el.sql.focus();
    };
    e.stopPropagation();
  });

  // ------------------------------------------------------------ exports
  function download(parts, name, type) {
    const blob = new Blob(parts, { type });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }
  const safeName = (s) => String(s).replace(/[^\p{L}\p{N} ._-]/gu, '').trim() || 'export';
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  function currentSheetData(sh) {
    if (!sh.result || sh.error) { try { sh.result = E.applyView(sh.table, sh.view); sh.error = ''; } catch (e) { throw new Error('Fix the query error first: ' + e.message); } }
    return { name: sh.name, headers: sh.result.headers, rows: sh.result.rows };
  }
  $('btnExport').addEventListener('click', async () => {
    const sh = active(); if (!sh) return toast('Open a CSV first.', true);
    try {
      readControls(sh);
      showLoading(true, 'Building .xlsx…'); await tick();
      const d = currentSheetData(sh);
      const parts = X.buildWorkbook([d], { keepText: state.opts.keepText });
      download(parts, safeName(sh.name) + '_view.xlsx', XLSX_MIME);
      toast('Exported ' + d.rows.length.toLocaleString() + ' rows to ' + safeName(sh.name) + '_view.xlsx');
    } catch (e) { toast(e.message, true); } finally { showLoading(false); }
  });
  $('btnExportAll').addEventListener('click', async () => {
    if (!state.sheets.length) return toast('Open a CSV first.', true);
    try {
      const cur = active(); if (cur) readControls(cur);
      showLoading(true, 'Building .xlsx…'); await tick();
      const data = state.sheets.map(currentSheetData);
      download(X.buildWorkbook(data, { keepText: state.opts.keepText }), 'CSV_Studio_All_Sheets.xlsx', XLSX_MIME);
      toast('Exported ' + data.length + ' sheet' + (data.length > 1 ? 's' : ''));
    } catch (e) { toast(e.message, true); } finally { showLoading(false); }
  });
  $('btnExportCsv').addEventListener('click', () => {
    const sh = active(); if (!sh) return toast('Open a CSV first.', true);
    try {
      readControls(sh);
      const d = currentSheetData(sh);
      download(['\uFEFF', E.toCsv(d.headers, d.rows)], safeName(sh.name) + '_view.csv', 'text/csv;charset=utf-8');
      toast('Exported ' + d.rows.length.toLocaleString() + ' rows to CSV');
    } catch (e) { toast(e.message, true); }
  });

  // ------------------------------------------------------------ modal helpers
  function openModal(html, onReady) { el.modalCard.innerHTML = html; el.modal.classList.remove('hide'); if (onReady) onReady(); }
  function closeModal() { el.modal.classList.add('hide'); el.modalCard.innerHTML = ''; }
  el.modal.addEventListener('mousedown', (e) => { if (e.target === el.modal) closeModal(); });
  window.addEventListener('keydown', (e) => { if (e.key === 'Escape') { closeModal(); el.ctx.classList.add('hide'); } });

  // ------------------------------------------------------------ clean / regex
  function sourceColIndex(sh, name) { const i = sh.table.headers.indexOf(name); return i; }

  function applyClean(sh, colIdx, mode, o) {
    try {
      const r = E.cleanTable(sh.table, colIdx, mode, o, true);
      if (!r.changed) { toast('Nothing to change.'); return 0; }
      if (!sh.orig) sh.orig = sh.table.rows;
      sh.table = Object.assign({}, sh.table, { rows: r.rows });
      recompute(sh, true);
      toast('Changed ' + r.changed.toLocaleString() + ' cell' + (r.changed > 1 ? 's' : '') + '. Use "Restore Original" to undo.');
      return r.changed;
    } catch (e) { toast(e.message, true); return 0; }
  }

  function openClean(preCol) {
    const sh = active(); if (!sh) return toast('Open a CSV first.', true);
    const heads = sh.table.headers;
    const colOpts = '<option value="-1">(All columns)</option>' + heads.map((h, i) => '<option value="' + i + '">' + esc(h) + '</option>').join('');
    const modeOpts = E.CLEAN_MODES.map(([v, l]) => '<option value="' + v + '">' + esc(l) + '</option>').join('');
    openModal('<h3>Clean / Regex Find &amp; Replace</h3>' +
      '<div class="mrow"><label>Column</label><select id="clCol">' + colOpts + '</select></div>' +
      '<div class="mrow"><label>Mode</label><select id="clMode">' + modeOpts + '</select></div>' +
      '<div class="mrow" id="rowPat"><label id="lblPat">Pattern</label><input id="clPat" type="text" placeholder="e.g. [^0-9]   (regex)"></div>' +
      '<div class="mrow" id="rowRep"><label>Replace with</label><input id="clRep" type="text" placeholder="leave empty to remove; $1 = capture group"></div>' +
      '<div class="mrow"><label></label><label class="chk"><input id="clCs" type="checkbox"> Match case</label></div>' +
      '<div class="muted" id="clInfo"></div><div id="clPv"></div>' +
      '<div class="mfoot"><button id="clClose">Close</button><button id="clApply" class="primary">Apply to table</button></div>',
      () => {
        const g = (id) => $(id);
        if (preCol !== undefined) { const i = heads.indexOf(preCol); if (i >= 0) g('clCol').value = String(i); }
        const params = () => ({ pattern: g('clPat').value, replacement: g('clRep').value, cs: g('clCs').checked });
        const refresh = () => {
          const mode = g('clMode').value;
          g('rowPat').style.display = (mode === 'regex' || mode === 'plain') ? '' : 'none';
          g('rowRep').style.display = (mode === 'regex' || mode === 'plain') ? '' : 'none';
          g('lblPat').textContent = mode === 'plain' ? 'Find text' : 'Regex pattern';
          try {
            const r = E.cleanTable(sh.table, +g('clCol').value, mode, params(), false);
            g('clInfo').textContent = r.changed.toLocaleString() + ' cell(s) would change' + (r.changed ? ' — first ' + r.previews.length + ' shown:' : '.');
            g('clPv').innerHTML = r.previews.length ? '<table class="pv"><tr><th>Row</th><th>Column</th><th>Before</th><th>After</th></tr>' +
              r.previews.map((p) => '<tr><td>' + p.row + '</td><td>' + esc(p.col) + '</td><td>' + esc(p.before) + '</td><td>' + esc(p.after) + '</td></tr>').join('') + '</table>' : '';
            g('clApply').disabled = !r.changed;
          } catch (e) { g('clInfo').textContent = 'Error: ' + e.message; g('clPv').innerHTML = ''; g('clApply').disabled = true; }
        };
        ['clCol', 'clMode', 'clPat', 'clRep', 'clCs'].forEach((id) => { g(id).addEventListener('input', refresh); g(id).addEventListener('change', refresh); });
        g('clClose').onclick = closeModal;
        g('clApply').onclick = () => { applyClean(sh, +g('clCol').value, g('clMode').value, params()); closeModal(); };
        refresh();
      });
  }
  $('btnClean').addEventListener('click', () => openClean());
  el.btnRestore.addEventListener('click', () => {
    const sh = active(); if (!sh || !sh.orig) return;
    sh.table = Object.assign({}, sh.table, { rows: sh.orig }); sh.orig = null;
    recompute(sh, true); toast('Original data restored.');
  });

  // ------------------------------------------------------------ options / help
  $('btnOptions').addEventListener('click', () => {
    const o = state.opts;
    const sel = (id, vals, cur) => '<select id="' + id + '">' + vals.map(([v, l]) => '<option value="' + v + '"' + (v === cur ? ' selected' : '') + '>' + l + '</option>').join('') + '</select>';
    openModal('<h3>Options</h3>' +
      '<div class="mrow"><label>Delimiter</label>' + sel('opD', [['auto', 'Auto-detect'], [',', 'Comma ,'], [';', 'Semicolon ;'], ['tab', 'Tab'], ['|', 'Pipe |']], o.delimiter) + '</div>' +
      '<div class="mrow"><label>Encoding</label>' + sel('opE', [['auto', 'Auto-detect (UTF-8 / UTF-16 / Windows-1252)'], ['utf-8', 'UTF-8'], ['windows-1252', 'Windows-1252'], ['utf-16le', 'UTF-16 LE']], o.encoding) + '</div>' +
      '<div class="muted">Delimiter / encoding apply to files you open <b>after</b> changing them.</div>' +
      '<div class="mrow"><label></label><label class="chk"><input type="checkbox" id="opT"' + (o.keepText ? ' checked' : '') + '> Keep every cell as text in the Excel export (no numeric columns)</label></div>' +
      '<div class="muted">By default a column becomes real Excel numbers only if every value in it is a plain number (no leading zeros, ≤15 digits). Anything else — IDs like 05255072, dates, formula-looking text — stays literal text, so Excel never truncates, flips or executes it.</div>' +
      '<div class="mfoot"><button id="opOk" class="primary">OK</button></div>', () => {
        $('opOk').onclick = () => { o.delimiter = $('opD').value; o.encoding = $('opE').value; o.keepText = $('opT').checked; closeModal(); };
      });
  });
  $('btnHelp').addEventListener('click', () => {
    openModal('<h3>CSV Studio — quick help</h3>' +
      '<p class="muted">Everything runs inside this page. There is no server, no upload and no network access (the page blocks it).</p>' +
      '<b>SQL / Rule bar</b> — the table name after FROM is ignored; it always queries the active sheet.' +
      '<pre>SELECT TOP 100 * FROM data WHERE Salary > 1000 ORDER BY Salary DESC\nSELECT Dept, COUNT(*) AS n, AVG(Salary) FROM data GROUP BY Dept HAVING COUNT(*) > 1 ORDER BY n DESC\nSELECT DISTINCT City FROM data WHERE Name LIKE \'A%\' AND (Age BETWEEN 20 AND 30 OR City IN (\'Delhi\',\'Pune\'))\nSalary > 1000 AND Department contains Eng       -- plain rule, no SELECT needed</pre>' +
      '<ul><li><b>Supported:</b> SELECT / DISTINCT / TOP / AS, COUNT SUM AVG MIN MAX (COUNT(DISTINCT col)), UPPER LOWER TRIM LENGTH, WHERE with AND OR NOT ( ), = != &lt;&gt; &gt; &gt;= &lt; &lt;=, LIKE ILIKE REGEXP BETWEEN IN, IS [NOT] NULL, CONTAINS, STARTS WITH, ENDS WITH, GROUP BY, HAVING, ORDER BY, LIMIT/OFFSET.</li>' +
      '<li><b>Columns with spaces:</b> [First Name] or "First Name".</li>' +
      '<li><b>Numbers &amp; dates:</b> ₹3,450 / $2,100.50 / (1,200) / 50% compare numerically; 2026-01-31 and 31-01-2026 (day first) compare as dates. Original text is kept in the output.</li>' +
      '<li><b>Blank cells</b> count as NULL: ignored by SUM/AVG/MIN/MAX and sorted last. "!=" keeps blank rows, like Excel.</li>' +
      '<li><b>Not supported:</b> JOIN, subqueries, INSERT/UPDATE/DELETE. Your file is never modified.</li></ul>' +
      '<b>Grid</b> — click a header to sort (asc → desc → off). Drag to select cells (Count/Sum/Avg/Min/Max appear at the bottom right). Right-click a cell for quick filters, copy, 1-click unwrap of ="…". Ctrl/Cmd+C copies the selection. Drag a header edge to resize.' +
      '<br><br><b>Export View (.xlsx)</b> saves exactly the rows and columns currently shown (after SQL, filter, sort and Top N).' +
      '<div class="mfoot"><button id="hpOk" class="primary">Close</button></div>', () => { $('hpOk').onclick = closeModal; });
  });

  // ------------------------------------------------------------ init
  renderAll();
  window.__studio = { state, openFiles, recompute, E, X };   // handy for debugging / tests
})();
