(function () {
  'use strict';
  const cfg = window.ECARD_CONFIG, E = window.ECard;
  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const fmt = E.fmt;
  const isTerms = card => card.mode === 'terms' || card.mode === 'terms-g11';
  const isGrade12 = student => /\b12\b/.test(student.grade);
  const upiFormat = 'terms-g12';
  const upiFormatName = '3 Semester - G12 (Upi Only)';
  const sf10Format = 'sf10';
  const sf10FormatName = 'SF-10 (JHS)';
  const elementaryFormat = 'elementary';
  const kindergartenFormat = 'kindergarten';
  const grade1Format = 'grade1';
  const paceFormat = 'pace-g1';
  const grade1Formats = [grade1Format, paceFormat];
  const schoolFormats = { ndp: [elementaryFormat, ...grade1Formats, kindergartenFormat], ndupi: [upiFormat, sf10Format] };
  const wholeCardFormat = format => format === sf10Format || schoolFormats.ndp.includes(format);
  const formatSelect = $('selFormat');
  const standardFormatOptions = formatSelect.innerHTML;
  const workbookFormat = book => schoolId === 'ndupi' && isTerms(book) &&
    (book.upiSemesterSheets || book.card?.upiCardBack || (book.students.length > 0 && book.students.every(isGrade12))) ? upiFormat : book.mode;
  const fmtFinal = n => n == null ? '' : String(Math.round(n));
  const sourceGrade = n => n == null ? '' : String(Math.round(n));
  const averageGrade = n => n == null ? '' : (schoolId === 'nds' ? Number(n).toFixed(2) : String(Math.round(n)));

  let model = null, handle = null, visible = [];   // students in the loaded workbook
  let schoolId = null;
  let pendingWorkspace = null;
  function saveWorkspace() {
    if (!schoolId || $('schoolWorkspace').hidden) return;
    try {
      localStorage.setItem('ecard:last-workspace', JSON.stringify({
        school: schoolId, format: selectedFormat(), view: $('selCardView').value,
        student: $('selStudent').value, settings: !$('signatureSettings').hidden,
        zoom: userZoom
      }));
    } catch (e) { /* The workspace still works when storage is unavailable. */ }
  }
  let signatories = {};
  const attendanceMonths = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const defaultQuarterRanges = () => [[5, 7], [8, 9], [10, 0], [1, 2]];
  let quarterRanges = defaultQuarterRanges();
  const defaultSemesterRanges = () => [[5, 7], [8, 11], [0, 2]];
  let semesterRanges = defaultSemesterRanges();

  function inAttendanceRange(month, range) {
    const index = attendanceMonths.findIndex(name => name.slice(0, 3).toUpperCase() === String(month.name).trim().toUpperCase().slice(0, 3));
    const [from, to] = range;
    return index >= 0 && (from <= to ? index >= from && index <= to : index >= from || index <= to);
  }

  function fillAttendanceSettings() {
    const fields = (ranges, period) => ranges.map((range, i) => {
      const code = (period === 'Quarter' ? 'Q' : 'S') + (i + 1);
      const makeField = (selected, edge) =>
        '<div class="attendance-month-field">' +
        '<select id="attendance-' + period + '-' + i + '-' + edge + '" data-period="' + period + '" data-index="' + i + '" data-edge="' + edge + '" aria-label="' + period + ' ' + (i + 1) + ' month ' + (edge ? 'to' : 'from') + '">' +
        attendanceMonths.map((name, month) => '<option value="' + month + '"' + (month === selected ? ' selected' : '') + '>' + name + '</option>').join('') +
        '</select></div>';
      return '<div class="attendance-range">' +
        '<div class="attendance-period"><span class="attendance-period-tag">' + code + '</span><strong>' + ['1st', '2nd', '3rd', '4th'][i] + ' ' + period + '</strong></div>' +
        makeField(range[0], 0) +
        '<span class="attendance-range-arrow" aria-hidden="true"><svg viewBox="0 0 24 24"><path d="M5 12h14"/><path d="m13 6 6 6-6 6"/></svg></span>' +
        makeField(range[1], 1) +
        '</div>';
    }).join('');
    $('quarterAttendanceRanges').innerHTML = fields(quarterRanges, 'Quarter');
    $('semesterAttendanceRanges').innerHTML = fields(semesterRanges, 'Semester');
    if (window.ECardDropdowns && window.ECardDropdowns.enhanceAttendance) window.ECardDropdowns.enhanceAttendance();
  }
  $('attendanceGroups').addEventListener('change', e => {
    const select = e.target;
    if (!select.matches('select[data-period]')) return;
    const ranges = select.dataset.period === 'Quarter' ? quarterRanges : semesterRanges;
    ranges[Number(select.dataset.index)][Number(select.dataset.edge)] = Number(select.value);
    const key = select.dataset.period === 'Quarter' ? 'quarters' : 'semesters';
    try { localStorage.setItem('ecard:attendance-' + key + ':' + schoolId, JSON.stringify(ranges)); }
    catch (e) { status('Attendance updated for this visit, but browser storage is unavailable.', true); }
    renderOne();
  });
  let loadGeneration = 0, saveQueue = Promise.resolve();

  /* ---------- status & centralized toast ---------- */
  function toast(msg, isErr) {
    const c = $('toastContainer');
    if (!c) return;
    const t = document.createElement('div');
    t.className = 'toast' + (isErr ? ' err' : '');
    t.innerHTML = '<span class="toast-dot"></span><span>' + esc(msg) + '</span>';
    c.innerHTML = '';
    c.appendChild(t);
    requestAnimationFrame(() => t.classList.add('show'));
    setTimeout(() => { t.classList.remove('show'); setTimeout(() => t.remove(), 220); }, 3400);
  }
  function status(msg, isErr) {
    const el = $('status');
    el.textContent = msg;
    el.title = msg;
    el.classList.toggle('err', !!isErr);
    toast(msg, isErr);
  }
  function showSkeleton() {
    $('cards').innerHTML = '<div class="skeleton-page no-print"><div><div class="skel-box" style="height:24px;width:45%"></div><div class="skel-box" style="height:140px"></div><div class="skel-box" style="height:180px"></div></div><div><div class="skel-box" style="height:64px"></div><div class="skel-box" style="height:160px"></div><div class="skel-box" style="height:140px"></div></div></div>';
  }
  const formatNames = {
    [elementaryFormat]: '3 Semester - G2-G6', [grade1Format]: '3 Semester G1', [paceFormat]: 'PACE-G1',
    [kindergartenFormat]: '3 Semester Kindergarten',
    [sf10Format]: sf10FormatName, [upiFormat]: upiFormatName,
    'terms-g11': '3 Semesters - G11', terms: '3 Semesters - G7-10', quarters: '4 Quarters - G12'
  };
  const formatName = mode => formatNames[mode];
  const loadedCount = () => model.mode === sf10Format ? model.students.length + (model.students.length === 1 ? ' learner record' : ' learner records') :
    (model.card || schoolFormats.ndp.includes(model.mode)) && !model.students[0].name ? 'blank card template' :
    model.students.length + (schoolFormats.ndp.includes(model.mode) && model.students.length === 1 ? ' student' : ' students');
  function missingUpiAverageSheet() {
    return model?.upiSemesterSheets && (!model.upiAverages || model.upiAverages.columns.some(col => col < 0));
  }
  function workbookStatus(message) {
    if (missingUpiAverageSheet()) {
      status('This workbook copy needs the Gen Average sheet with 1ST, 2ND, and 3RD columns. Click Reload to select the updated Excel file.', true);
    } else {
      status(message);
    }
  }
  function showWorkbookPrompt(mismatch = false) {
    const prompt = selectedFormat() === sf10Format
      ? 'Open an SF-10 workbook with a Students sheet and Grade 7–10 Grades and Attendance sheets.'
      : selectedFormat() === kindergartenFormat ? 'Open a Kindergarten workbook with Students and Attendance sheets.'
      : grade1Formats.includes(selectedFormat()) ? 'Open a Grade 1 workbook with a Students sheet to use the same learner roster in both Grade 1 formats.'
      : mismatch ? 'Open an Excel workbook to load its report card format automatically.'
      : 'Open your Excel workbook to view student records,<br class="workbook-break"> preview both sides, and print your cards.';
    $('cards').innerHTML = '<section class="workbook-welcome no-print" aria-labelledby="workbookWelcomeTitle">' +
      '<div class="workbook-school"><img src="' + esc(cfg.school.logo) + '" alt=""><div><span>REPORT CARD WORKSPACE</span><strong>' + esc(cfg.school.name) + '</strong></div></div>' +
      '<div class="workbook-welcome-body"><div class="workbook-file-icon" aria-hidden="true"><svg viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h5"/></svg></div>' +
      '<h2 id="workbookWelcomeTitle">' + (mismatch ? 'Open a matching workbook' : 'Ready to prepare your report cards?') + '</h2><p>' +
      prompt + '</p>' +
      (mismatch ? '<div class="workbook-formats"><div><span>LOADED WORKBOOK</span><strong>' + esc(formatName(model.format)) + '</strong></div><div><span>SELECTED FORMAT</span><strong>' + esc(formatName(selectedFormat())) + '</strong></div></div>' : '') +
      '<div class="workbook-actions"><button id="btnEmptyOpen" class="btn primary"><svg class="btn-icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 16V4m-4 4 4-4 4 4M4 16v4h16v-4"/></svg>Open Excel File</button></div>' +
      '<span class="workbook-file-types">Supports .xlsx and .xlsm workbooks</span></div>' +
      '<div class="workbook-privacy"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="10" width="14" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3"/></svg>Your workbook stays on this device.</div></section>';
    $('btnEmptyOpen').onclick = () => $('btnOpen').click();
  }
  function setBtnLoading(btn, loading) {
    if (!btn) return;
    btn.disabled = loading;
    const ico = btn.querySelector('.btn-icon');
    const sp = btn.querySelector('.spinner');
    if (loading) {
      if (ico) ico.style.display = 'none';
      if (!sp) { const s = document.createElement('span'); s.className = 'spinner'; btn.prepend(s); }
    } else {
      if (sp) sp.remove();
      if (ico) ico.style.display = '';
    }
  }

  /* ---------- remember the chosen file between visits (Chrome / Edge) ---------- */
  const DB = { open() { return new Promise((res, rej) => { const r = indexedDB.open('ecard', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); },
    async get(k) { try { const db = await this.open(); return await new Promise(res => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(null); }); } catch (e) { return null; } },
    async set(k, v) { try { const db = await this.open(); return await new Promise(res => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = () => res(true); t.onerror = () => res(false); t.onabort = () => res(false); }); } catch (e) { return false; } } };

  /* ---------- loading ---------- */
  function loadBuffer(buf, label, generation) {
    if (generation !== loadGeneration) return false;
    try {
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      const requestedFormat = /^kindergarten\b/i.test(label) ? kindergartenFormat :
        /^grade[\s_-]*1\b/i.test(label) ? grade1Format : selectedFormat();
      const nextModel = E.parse(XLSX, wb, cfg, requestedFormat);
      if (generation !== loadGeneration) return false;
      const format = nextModel.mode === grade1Format && grade1Formats.includes(selectedFormat())
        ? selectedFormat() : workbookFormat(nextModel);
      if (model && !pendingWorkspace) pendingWorkspace = {
        view: $('selCardView').value, student: $('selStudent').value
      };
      model = { ...nextModel, format };
      fillSignatories();
      formatSelect.value = model.format;
      fillStudents();
      updateNavigation();
      workbookStatus('Loaded "' + label + '" - ' + loadedCount() + '.');
      return true;
    } catch (e) {
      if (generation === loadGeneration) status(e.message || String(e), true);
      return false;
    }
  }

  function rememberWorkbook(buffer, name, chosenHandle) {
    // Keep the bytes and their own handle together, in the same database record.
    const cacheKey = 'workbook:' + schoolId;
    const save = async () => {
      let saved = await DB.set(cacheKey, { buffer, name, handle: chosenHandle || null });
      if (!saved && chosenHandle) saved = await DB.set(cacheKey, { buffer, name, handle: null });
      return saved;
    };
    saveQueue = saveQueue.then(save, save);
    return saveQueue;
  }

  async function loadFile(file, btn, generation, chosenHandle) {
    if (generation !== loadGeneration) return false;
    const button = btn || $('btnOpen');
    setBtnLoading(button, true);
    showSkeleton();
    try {
      const buffer = await file.arrayBuffer();
      if (generation !== loadGeneration) return false;
      if (!loadBuffer(buffer, file.name, generation)) {
        if (generation === loadGeneration) { if (model) renderOne(); else showWorkbookPrompt(); }
        return false;
      }
      handle = chosenHandle || null;
      $('btnReload').hidden = false;
      const saved = await rememberWorkbook(buffer, file.name, handle);
      if (!saved && generation === loadGeneration) status('Workbook loaded, but the browser could not save it for the next visit.', true);
      return true;
    } catch (e) {
      if (generation === loadGeneration) {
        status('Could not read the file: ' + (e.message || e), true);
        if (model) renderOne(); else showWorkbookPrompt();
      }
      return false;
    } finally {
      setBtnLoading(button, false);
    }
  }

  async function readHandle(chosenHandle, generation) {
    if (!chosenHandle) return;
    try {
      let perm = await chosenHandle.queryPermission({ mode: 'read' });
      if (generation !== loadGeneration) return;
      if (perm !== 'granted') perm = await chosenHandle.requestPermission({ mode: 'read' });
      if (generation !== loadGeneration) return;
      if (perm !== 'granted') return status('Permission to read the file was not given.', true);
      const file = await chosenHandle.getFile();
      await loadFile(file, !$('btnReload').hidden ? $('btnReload') : $('btnOpen'), generation, chosenHandle);
    } catch (e) {
      if (generation === loadGeneration) status('Could not read the file: ' + (e.message || e) + ' - save the workbook in Excel, then press Reload.', true);
    }
  }

  $('btnOpen').onclick = async () => {
    const generation = ++loadGeneration;
    if (window.showOpenFilePicker) {
      try {
        const [chosenHandle] = await window.showOpenFilePicker({ types: [{ description: 'Excel workbook', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'] } }] });
        if (generation === loadGeneration) await readHandle(chosenHandle, generation);
        return;
      } catch (e) {
        if (e.name === 'AbortError' || generation !== loadGeneration) return;
      }
    }
    $('fileFallback').click();
  };
  $('fileFallback').onchange = async ev => {
    const file = ev.target.files[0]; if (!file) return;
    const generation = ++loadGeneration;
    await loadFile(file, $('btnOpen'), generation, null);
    ev.target.value = '';
  };
  $('btnReload').onclick = () => {
    if (missingUpiAverageSheet()) return $('btnOpen').onclick();
    const generation = ++loadGeneration;
    if (handle) readHandle(handle, generation); else $('fileFallback').click();
  };

  async function restore() {
    const generation = loadGeneration;
    showSkeleton();
    const [saved, legacy, legacyHandle] = await Promise.all([DB.get('workbook:' + schoolId), schoolId === 'nds' ? DB.get('workbook') : null, schoolId === 'nds' ? DB.get('handle') : null]);
    const cached = saved || legacy;
    if (model || generation !== loadGeneration) return;
    if (!cached) {
      showWorkbookPrompt();
      return;
    }
    // Legacy records stored their handle separately; newly saved records bind it to the bytes.
    const savedHandle = Object.prototype.hasOwnProperty.call(cached, 'handle') ? cached.handle : legacyHandle;
    let originalUnavailable = false;
    if (savedHandle) {
      try {
        const permission = await savedHandle.queryPermission({ mode: 'read' });
        if (generation !== loadGeneration) return;
        if (permission === 'granted') {
          const file = await savedHandle.getFile();
          if (await loadFile(file, $('btnReload'), generation, savedHandle)) return;
          originalUnavailable = true;
        }
      } catch (e) {
        originalUnavailable = true;
      }
    }
    if (generation !== loadGeneration) return;
    if (!loadBuffer(cached.buffer, cached.name, generation)) {
      showWorkbookPrompt();
      return;
    }
    handle = savedHandle || null;
    $('btnReload').hidden = false;
    workbookStatus(originalUnavailable ? 'Showing the saved workbook. The original file is unavailable; open it again to update.' :
      'Restored "' + cached.name + '" - ' + loadedCount() + '. Saved local copy; ' + (savedHandle ? 'use Reload' : 'use Reload and select the file again') + ' after editing Excel.');
  }

  /* ---------- section / student pickers ---------- */
  const secLabel = s => [s.grade, s.section].filter(Boolean).join(' \u2013 ') || '(no section)';
  function fillStudents() {
    visible = model.students;
    const unnamed = model.mode === sf10Format ? 'Unnamed learner' : 'Blank card';
    $('selStudent').innerHTML = visible.map((student, i) => '<option value="' + i + '">' + esc(student.name || unnamed) + '</option>').join('');
    if (pendingWorkspace) {
      applyWorkspaceSelection(pendingWorkspace);
      pendingWorkspace = null;
    }
    renderOne();
  }
  function applyWorkspaceSelection(saved) {
    updateNavigation();
    if (['whole', 'q1', 'q2', 'q3', 'q4', 't1', 't2', 't3'].includes(saved.view) &&
      (saved.view === 'whole' || (!wholeCardFormat(selectedFormat()) && saved.view.startsWith(selectedFormat() === 'quarters' ? 'q' : 't')))) $('selCardView').value = saved.view;
    const index = Number(saved.student);
    if (Number.isInteger(index) && index >= 0 && index < visible.length) $('selStudent').value = String(index);
    window.ECardDropdowns.sync();
  }
  $('selStudent').onchange = renderOne;
  $('selCardView').onchange = renderOne;
  const step = d => { const sel = $('selStudent'); const i = Math.min(Math.max(sel.selectedIndex + d, 0), visible.length - 1); sel.selectedIndex = i; renderOne(); };
  $('btnPrev').onclick = () => step(-1);
  $('btnNext').onclick = () => step(1);
  document.addEventListener('keydown', e => { if (e.target.closest('input, textarea, select, [role=combobox], [role=listbox], .dropdown-panel')) return; if (e.key === 'ArrowLeft') step(-1); if (e.key === 'ArrowRight') step(1); });

  const selectedFormat = () => formatSelect.value;
  const matchesLoadedFormat = () => !!model && (selectedFormat() === model.format ||
    (model.mode === grade1Format && grade1Formats.includes(selectedFormat())));
  formatSelect.addEventListener('change', renderOne);

  function updateNavigation() {
    const format = selectedFormat();
    const view = $('selCardView');
    const viewMode = wholeCardFormat(format) ? 'whole' : format !== 'quarters' ? 'terms' : 'quarters';
    if (view.dataset.mode !== viewMode) {
      const periodOptions = {
        terms: '<option value="t1">Term 1</option><option value="t2">Term 2</option><option value="t3">Term 3</option>',
        quarters: '<option value="q1">1st Quarter</option><option value="q2">2nd Quarter</option><option value="q3">3rd Quarter</option><option value="q4">4th Quarter</option>'
      };
      view.innerHTML = '<option value="whole">Whole Card</option>' + (periodOptions[viewMode] || '');
      view.dataset.mode = viewMode;
    }
    $('cardViewField').hidden = viewMode === 'whole';
    const incompatible = !!model && !matchesLoadedFormat();
    $('btnPrint').disabled = !model || incompatible;
    $('btnPrintAll').disabled = !model || incompatible;
    const index = $('selStudent').selectedIndex;
    $('btnPrev').disabled = !model || incompatible || index <= 0;
    $('btnNext').disabled = !model || incompatible || index < 0 || index >= visible.length - 1;
  }
  updateNavigation();

  function renderOne() {
    updateNavigation();
    window.ECardDropdowns.sync();
    if (!pendingWorkspace) saveWorkspace();
    fitPreview();
    if (!model) {
      showWorkbookPrompt();
      return;
    }
    if (!visible.length) return;
    if (!matchesLoadedFormat()) {
      showWorkbookPrompt(true);
      return;
    }
    const st = visible[+$('selStudent').value || 0];
    $('cards').innerHTML = cardHtml(E.buildCard(model, st, cfg));
    fitCardPages();
    $('cards').scrollTop = 0;
  }
  $('btnPrint').onclick = () => { if (!matchesLoadedFormat()) return; renderOne(); window.print(); };
  $('btnPrintAll').onclick = () => {
    if (!visible.length || !matchesLoadedFormat()) return;
    const selected = visible[+$('selStudent').value || 0];
    const section = secLabel(selected);
    $('cards').innerHTML = visible.filter(student => secLabel(student) === section).map(student => cardHtml(E.buildCard(model, student, cfg))).join('');
    fitCardPages();
    window.print();
  };
  window.addEventListener('beforeprint', fitCardPages);
  window.addEventListener('afterprint', () => { if (model) renderOne(); });

  function fitCardPages() {
    for (const value of $('cards').querySelectorAll('.front-school[data-school="ndupi"] ~ .front-info .section-field > span')) {
      value.style.fontSize = '';
      const style = getComputedStyle(value);
      const width = parseFloat(style.width);
      const padding = parseFloat(style.paddingLeft) + parseFloat(style.paddingRight);
      if (width <= padding || !value.textContent) continue;

      const text = document.createRange();
      text.selectNodeContents(value);
      const textWidth = text.getBoundingClientRect().width;
      // Use the same zoomed coordinates for the text and the space inside the field.
      const scale = value.getBoundingClientRect().width / width;
      const available = width - padding;
      if (textWidth > available * scale) {
        // Leave a small margin for glyph rounding after resizing.
        value.style.fontSize = parseFloat(style.fontSize) * available * scale / (textWidth + scale) + 'px';
      }
    }

    let pages = [...$('cards').querySelectorAll('.sf10-page, .elementary-page')];
    for (const page of pages) page.firstElementChild.style.zoom = '';
    // Browser zoom can round table row heights, so remeasure pages that need scaling.
    for (let pass = 0; pass < 3 && pages.length; pass++) {
      const adjustments = pages.flatMap(page => {
        const content = page.firstElementChild;
        const paper = page.getBoundingClientRect();
        const body = content.getBoundingClientRect();
        const bottomPadding = parseFloat(getComputedStyle(page).paddingBottom) * paper.height / page.offsetHeight;
        const available = paper.bottom - bottomPadding - body.top;
        if (available <= 0 || body.height <= available) return [];
        const zoom = Number(content.style.zoom || 1) * available / body.height * 0.98;
        return [{ page, content, zoom }];
      });
      for (const { content, zoom } of adjustments) content.style.zoom = String(zoom);
      pages = adjustments.map(({ page }) => page);
    }
  }

  /* ---------- card templates ---------- */
  const cell = (v, cls) => '<td class="' + (cls || 'c') + '">' + esc(v) + '</td>';
  const remarkCell = r => '<td class="c ' + (r === 'FAILED' ? 'fail' : '') + '">' + esc(r) + '</td>';
  const field = (label, val) => '<div class="f' + (label === 'Section:' ? ' section-field' : '') + '"><b>' + label + '</b><span>' + esc(val) + '</span></div>';

  function attendanceTable(c, threeTerms) {
    const m = c.months;
    const zero = v => (v == null || (v === 0 && !c.showAttendanceZero) ? '' : v);
    const row = (label, k, blank0) => '<tr><th scope="row">' + label + '</th>' +
      m.map(x => '<td' + (x.attendanceSelected ? ' class="attendance-selected"' : '') + '>' + esc(blank0 ? zero(x[k]) : (x[k] == null ? '' : x[k])) + '</td>').join('') +
      cell(blank0 ? zero(c.total[k]) : (c.total[k] == null ? '' : c.total[k])) + '</tr>';
    return '<table class="front-attendance"><colgroup><col class="attendance-label"><col span="' + (m.length + 1) + '"></colgroup><thead><tr><th></th>' +
      m.map(x => '<th scope="col"><span>' + esc(x.name.toUpperCase()) + '</span></th>').join('') + '<th scope="col"><span>TOTAL</span></th></tr></thead><tbody>' +
      row('No. of Days', 'days', true) + row('No. of Days<br>Present', 'present', true) +
      (threeTerms ? row('No. of Days<br>Absent', 'absent', false) + '<tr class="term-attendance-spacer" aria-hidden="true"><td colspan="' + (m.length + 2) + '"></td></tr>' + row('Tardy', 'tardy', false) : row('Tardy', 'tardy', false) + row('Mass<br>Attendance', 'mass', true)) + '</tbody></table>';
  }

  function frontRecords(c) {
    const threeTerms = selectedFormat() === upiFormat || isTerms(c);
    const blank = '<span class="write-line"></span>';
    return '<div class="col front-records' + (threeTerms ? ' term-records' : '') + '">' +
        '<h3 class="front-heading attendance-heading">ATTENDANCE RECORD</h3>' + attendanceTable(c, threeTerms) +
        '<h3 class="front-heading parent-heading">PARENT&#39;S / GUARDIAN&#39;S SIGNATURE</h3>' +
        '<div class="quarter-signatures">' + (threeTerms ? ['1st Term', '2nd Term', '3rd Term'] : ['1st Quarter', '2nd Quarter', '3rd Quarter', '4th Quarter']).map(label => '<div><span>' + label + '</span>' + blank + '</div>').join('') + '</div>' +
        '<h3 class="front-heading">CERTIFICATE OF TRANSFER</h3>' +
        '<div class="transfer-row"><span>Admitted to Grade:</span>' + blank + '<span>Section:</span>' + blank + '</div>' +
        '<div class="transfer-row"><span>' + (threeTerms ? 'Eligible for Admission to Grade:' : 'Eligible for Transfer to') + '</span>' + blank + '</div>' +
        '<div class="transfer-approval">Approved by:<div class="approval-signatures"><div>' + blank + '<b>School Principal</b></div><div>' + blank + '<b>Class Adviser</b></div></div></div>' +
        '<h3 class="front-heading cancel-heading">CANCELLATION OF ELIGIBILITY TO TRANSFER</h3>' +
        '<div class="cancellation-fields"><div class="transfer-row"><span>Admitted In:</span>' + blank + '</div><div class="transfer-row"><span>Date:</span>' + blank + '</div></div>' +
        '<div class="cancellation-approval"><span>Approved by:</span><div>' + blank + '<b>School Principal</b></div></div>' +
      '</div>';
  }

  function frontPage(c) {
    const s = c.student, upiGrade12 = selectedFormat() === upiFormat;
    const seniorHigh = c.mode !== 'terms' || upiGrade12;
    const strandField = schoolId === 'ndupi' ? '' : field('Strand:', s.strand);
    const sc = Object.assign({}, cfg.school, { adviser: c.adviser || '', principal: c.principal || '' }, isTerms(c) ? { subtitle: seniorHigh ? 'Senior High School' : 'Junior High School', title: "LEARNER'S PROGRESS REPORT CARD", adviser: c.adviser || '', principal: c.principal || '' } : {});
    return '<section class="page front' + (isTerms(c) ? ' term-front' : '') + '">' + frontRecords(c) +
      '<div class="col front-cover">' +
        '<div class="front-school" data-school="' + esc(schoolId) + '"><div class="school-emblem"><span>' + (seniorHigh ? 'SF 9-SHS' : 'SF 9-JHS') + '</span><img src="assets/deped.png" alt="School seal"></div><div class="school-name"><h2>' + esc(sc.name) + '</h2>' +
        (sc.address ? '<div class="report-school-address">' + esc(sc.address) + '</div>' : '') +
        '<div class="school-recognition">' + esc(sc.recognition) + '</div><h3>' + esc(sc.subtitle.toUpperCase()) + '</h3></div><img class="school-seal" src="' + esc(sc.logo) + '" alt="' + esc(sc.name) + ' seal"></div>' +
        '<h1 class="front-card-title">' + esc(sc.title) + (isTerms(c) && s.schoolYear ? '<span class="term-school-year">School Year ' + esc(s.schoolYear) + '</span>' : '') + '</h1>' +
        '<div class="info front-info">' +
          (isTerms(c)
            ? '<div class="row term-name-row">' + field('Name:', s.name) + '</div>' +
              '<div class="row">' + field('Age:', c.age) + field('Sex:', s.sex) + '</div>' +
              '<div class="row">' + field('Grade:', s.grade) + field('Section:', s.section) + '</div>' +
              '<div class="row lrn-row">' + field('LRN:', s.lrn) + (c.mode === 'terms-g11' ? strandField : '') + '</div>' +
              '<div class="row">' + (upiGrade12 ? field('Track/Strand:', s.strand) : field('Curriculum:', s.curriculum)) + '</div>'
            : '<div class="row full-name-row">' + field('Name:', s.name) + '</div>' +
              '<div class="row">' + field('Age:', c.age) + field('Sex:', s.sex) + '</div>' +
              '<div class="row">' + field('Grade:', s.grade) + field('Section:', s.section) + '</div>' +
              '<div class="row">' + field('School Year:', s.schoolYear) + strandField + '</div>' +
              '<div class="row lrn-row">' + field('LRN:', s.lrn) + field('Curriculum:', s.curriculum) + '</div>') +
        '</div>' +
        '<div class="front-parent-message"><p>Dear Parent,</p><p>This Report Card shows the ability and the progress of your child has made in the different learning areas as well as his/her core values.</p><p>The school welcomes you if you desire to know more about the progress of your child.</p></div>' +
        '<div class="cover-signatures"><div class="cover-adviser"><span>' + esc(sc.adviser) + '</span><b>Class Adviser</b></div><div class="cover-principal"><span>' + esc(sc.principal) + '</span><b>School Principal</b></div></div>' +
      '</div></section>';
  }

  function semTable(c, sem, label) {
    const first = label.startsWith('First');
    const gradeCell = (value, cls) => '<td class="' + cls + '"><span class="back-text">' + esc(value) + '</span></td>';
    let h = '<table class="back-grades"><colgroup><col class="grade-subject"><col class="grade-quarter"><col class="grade-quarter"><col class="grade-final"><col class="grade-remark"></colgroup><thead><tr><th rowspan="2">Subjects</th><th colspan="2">QUARTERS</th><th rowspan="2">' + label + '<br>Final Grade</th><th rowspan="2">Remarks</th></tr>' +
            '<tr><th>' + (first ? '1' : '3') + '</th><th>' + (first ? '2' : '4') + '</th></tr></thead><tbody>';
    sem.groups.forEach(g => {
      if (!g.subjects.length) return;
      h += '<tr class="grp"><td colspan="5">' + esc(g.title) + '</td></tr>';
      g.subjects.forEach(s => { h += '<tr>' + gradeCell(s.name, 'l') + gradeCell(sourceGrade(s.q1, s.display?.[0]), 'c') + gradeCell(sourceGrade(s.q2, s.display?.[1]), 'c') + gradeCell(sourceGrade(s.final, s.display?.[2] ?? fmtFinal(s.final)), 'c') + gradeCell(s.remark, 'c ' + (s.remark === 'FAILED' ? 'fail' : '')) + '</tr>'; });
    });
    h += '<tr class="back-average"><td></td><th colspan="2">General Average</th>' + gradeCell(averageGrade(sem.genAvg), 'c') + gradeCell(sem.remark, 'c ' + (sem.remark === 'FAILED' ? 'fail' : '')) + '</tr></tbody></table>';
    return h;
  }

  function valuesTable(c) {
    const count = isTerms(c) ? 3 : 4;
    let h = '<table class="back-values"><colgroup><col class="values-name"><col class="values-statement"><col span="' + count + '" class="values-quarter"></colgroup><thead><tr><th rowspan="2">Core Values</th><th rowspan="2">Behavior Statements</th><th colspan="' + count + '">' + (count === 3 ? 'TERM' : 'Quarter') + '</th></tr><tr>' + Array.from({length: count}, (_, i) => '<th>' + (i + 1) + '</th>').join('') + '</tr></thead><tbody>';
    c.values.forEach(v => { h += '<tr><td class="l"><b class="back-text">' + esc(v.code) + ' &ndash; ' + esc(v.name) + '</b></td><td class="l vtext"><span class="back-text">' + esc(v.statement) + '</span></td>' + v.q.map(x => '<td class="c"><span class="back-text">' + esc(x) + '</span></td>').join('') + '</tr>'; });
    return h + '</tbody></table>';
  }

  const termScale = [['Advancing', '90-100', 'Passed'], ['Benchmarking', '85-89', 'Passed'], ['Connecting', '80-84', 'Passed'], ['Developing', '75-79', 'Passed'], ['Emerging', 'Below 75', 'Failed']];

  function termBackPage(c) {
    const gradeCell = (value, cls) => '<td class="' + cls + '"><span class="back-text">' + esc(value) + '</span></td>';
    const gradeRow = (name, grades, final, remarks, average, activeTerms, display = []) => '<tr' + (average ? ' class="term-average"' : '') + '>' +
      gradeCell(name, 'l ' + (((c.mode === 'terms' && E.isComponent(name)) || /^(effective communication|mabisang k[ou]munikasyon)$/i.test(name)) ? 'term-component' : 'term-learning-area')) + grades.map((n, i) => gradeCell(average ? averageGrade(n) : sourceGrade(n), 'c' + (activeTerms && !activeTerms[i] ? ' unused-term' : ''))).join('') +
      (average && c.mode === 'terms' ? gradeCell('', 'c') + gradeCell('', 'c') : gradeCell(average ? averageGrade(final) : sourceGrade(final), 'c') + gradeCell(remarks, 'c ' + (remarks === 'FAILED' ? 'fail' : ''))) + '</tr>';
    let group = '', groupCount = 0;
    const rows = c.terms.subjects.map(subject => {
      const heading = subject.group && subject.group !== group ? '<tr class="grp"><td colspan="6">' + esc(subject.group) + '</td></tr>' : '';
      if (heading) groupCount++;
      group = subject.group;
      return heading + gradeRow(subject.name, subject.grades, subject.final, subject.remark, false, subject.activeTerms, subject.display);
    }).join('') +
      gradeRow('Average', c.terms.averages.slice(0, 3), c.terms.averages[3], c.terms.remark, true, null, c.terms.averageDisplay) +
      (c.mode === 'terms' ? '<tr class="term-average general-average"><th colspan="4">General Average</th>' + gradeCell(c.terms.generalAverage == null ? '' : Number(c.terms.generalAverage).toFixed(2), 'c') + gradeCell(c.terms.generalAverageRemark, 'c ' + (c.terms.generalAverageRemark === 'FAILED' ? 'fail' : '')) + '</tr>' : '');
    const markings = cfg.markings.map(m => '<tr><td>' + esc(m[0]) + '</td><td>' + esc(m[1]) + '</td></tr>').join('');
    const scale = termScale.map(r => '<tr><td>' + r.map(esc).join('</td><td>') + '</td></tr>').join('');
    return '<section class="page back terms' + (c.mode === 'terms-g11' ? ' g11' : '') + '">' +
      '<div class="col"><h3 class="sec">REPORT ON LEARNING PROGRESS AND ACHIEVEMENT</h3>' +
      '<table class="back-grades term-grades" style="--subject-rows:' + (c.terms.subjects.length + (c.mode === 'terms' ? 2 : 1)) + ';--group-rows:' + groupCount + '"><colgroup><col class="term-subject"><col span="3" class="term-period"><col class="term-final"><col class="term-remark"></colgroup><thead><tr><th rowspan="2">Learning Areas</th><th colspan="3">TERM</th><th rowspan="2">Final Rating</th><th rowspan="2">Remarks</th></tr><tr><th>1</th><th>2</th><th>3</th></tr></thead><tbody>' + rows + '</tbody></table>' +
      '<div class="back-legends"><table class="scale-guide"><thead><tr><th>Descriptors</th><th>Grade Scale</th><th>Remarks</th></tr></thead><tbody>' + scale + '</tbody></table></div></div>' +
      '<div class="col"><h3 class="sec">REPORT ON LEARNER&#39;S OBSERVED VALUES</h3>' + valuesTable(c) +
      '<div class="back-legends"><div class="term-values-legend-title">Observed Values</div><table class="markings-guide"><thead><tr><th>Marking</th><th>Non-numerical Rating</th></tr></thead><tbody>' + markings + '</tbody></table></div></div></section>';
  }

  function upiTermBackPage(c) {
    const termSubjects = [0, 1, 2].map(term => c.terms.subjects.filter(subject => !subject.activeTerms || subject.activeTerms[term]));
    const rowCount = termSubjects.reduce((count, subjects) => count + subjects.length, 0);
    const averageRow = (label, value, display) => '<tr><th scope="row">' + label + '</th><td colspan="2" class="c upi-term-value">' +
      esc(value == null ? '' : display || averageGrade(value)) + '</td></tr>';
    const termTables = termSubjects.map((subjects, term) => {
      const rows = subjects.map(subject => {
        const grade = subject.grades[term];
        const remark = subject.termRemarks?.[term] || E.remark(grade, cfg);
        return '<tr>' + cell(subject.name, 'l') + cell(sourceGrade(grade), 'c upi-term-value') + cell(remark, 'c upi-term-value') + '</tr>';
      }).join('');
      const termAverage = averageRow('Average for the Term', c.terms.averages[term], model.upiSemesterSheets ? c.terms.averageDisplay?.[term] : '');
      const overallAverage = term === 2 && model.upiSemesterSheets ?
        '<tr class="upi-average-gap" aria-hidden="true"><td colspan="3"></td></tr>' +
        averageRow('General Average for All Terms', c.terms.generalAverage, c.terms.generalAverageDisplay) : '';
      return '<table class="upi-term-table upi-term-' + (term + 1) + '"><colgroup><col class="upi-subject"><col class="upi-grade"><col></colgroup>' +
        '<thead><tr><th scope="col">TERM ' + (term + 1) + '</th><th scope="col">Grade</th><th scope="col">Remarks</th></tr></thead><tbody>' + rows + '</tbody>' +
        '<tfoot>' + termAverage + overallAverage + '</tfoot></table>';
    }).join('');
    const marking = ([code, meaning]) => '<td>' + esc(code + ' - ' + meaning) + '</td>';
    const scale = termScale.map(row => '<tr><td>' + row.map(esc).join('</td><td>') + '</td></tr>').join('');
    return '<section class="page back upi-term-back" style="--upi-subject-rows:' + rowCount + '">' +
      '<div class="col upi-learning-progress"><h3 class="sec">REPORT ON LEARNING PROGRESS AND ACHIEVEMENT</h3><div class="upi-term-tables">' + termTables + '</div></div>' +
      '<div class="col"><h3 class="sec">REPORT ON LEARNER&#39;S OBSERVED VALUES</h3>' +
        '<table class="upi-markings"><caption>Observed Values</caption><tbody><tr>' + marking(cfg.markings[0]) + marking(cfg.markings[2]) +
        '</tr><tr>' + marking(cfg.markings[1]) + marking(cfg.markings[3]) + '</tr></tbody></table>' + valuesTable(c) +
        '<table class="upi-scale scale-guide"><thead><tr><th>Descriptors</th><th>Grading Scale</th><th>Remarks</th></tr></thead><tbody>' + scale + '</tbody></table></div></section>';
  }

  function backPage(c) {
    if (selectedFormat() === upiFormat) return upiTermBackPage(c);
    if (isTerms(c)) return termBackPage(c);
    const mk = cfg.markings.map(m => '<tr><td>' + esc(m[0]) + '</td><td>' + esc(m[1]) + '</td></tr>').join('');
    const sc = cfg.scale.map(r => '<tr><td>' + esc(r[0]) + '</td><td>' + esc(r[1]) + '</td><td>' + esc(r[2]) + '</td></tr>').join('');
    return '<section class="page back">' +
      '<div class="col"><h3 class="sec">ACADEMIC TRACK</h3>' + semTable(c, c.sem1, 'First Semester') + '<div class="back-semester-gap"></div>' + semTable(c, c.sem2, 'Second Semester') + '</div>' +
      '<div class="col"><h3 class="sec">REPORT ON LEARNER&#39;S OBSERVED VALUES</h3>' + valuesTable(c) +
        '<div class="back-legends"><table class="markings-guide"><thead><tr><th>Marking</th><th>Non-numerical Rating</th></tr></thead><tbody>' + mk + '</tbody></table>' +
        '<table class="scale-guide"><thead><tr><th>Descriptions</th><th>Grading Scale</th><th>Remarks</th></tr></thead><tbody>' + sc + '</tbody></table></div></div>' +
      '</section>';
  }

  function quarterCard(card, quarter) {
    const visibleMonth = month => inAttendanceRange(month, quarterRanges[quarter - 1]);
    const months = card.months.map(month => visibleMonth(month) ? { ...month, attendanceSelected: true } : {
      ...month, days: null, present: null, absent: null, tardy: null, mass: null
    });
    const maskSemester = (semester, showSelectedQuarter) => ({
      ...semester,
      groups: semester.groups.map(group => ({
        ...group,
        subjects: group.subjects.map(subject => ({
          ...subject, q1: showSelectedQuarter && (quarter === 1 || quarter === 3) ? subject.q1 : null,
          q2: showSelectedQuarter && (quarter === 2 || quarter === 4) ? subject.q2 : null,
          final: showSelectedQuarter && (quarter === 2 || quarter === 4) ? subject.final : null,
          remark: showSelectedQuarter && (quarter === 2 || quarter === 4) ? subject.remark : ''
        }))
      })),
      genAvg: showSelectedQuarter && (quarter === 2 || quarter === 4) ? semester.genAvg : null,
      remark: showSelectedQuarter && (quarter === 2 || quarter === 4) ? semester.remark : ''
    });
    return {
      ...card, months, showAttendanceZero: true,
      total: quarter === 4 ? card.total : { days: null, present: null, absent: null, tardy: null, mass: null },
      sem1: maskSemester(card.sem1, quarter <= 2), sem2: maskSemester(card.sem2, quarter >= 3),
      values: card.values.map(value => ({ ...value, q: value.q.map((mark, index) => index === quarter - 1 ? mark : '') }))
    };
  }

  function termCard(card, term) {
    const maskGrades = grades => grades.map((grade, i) => i === term - 1 ? grade : null);
    return {
      ...card,
      months: card.months.map(month => inAttendanceRange(month, semesterRanges[term - 1]) ? { ...month, attendanceSelected: true } :
        { ...month, days: null, present: null, absent: null, tardy: null, mass: null }),
      total: term === 3 ? card.total : { days: null, present: null, absent: null, tardy: null, mass: null },
      showAttendanceZero: true,
      terms: { ...card.terms,
        subjects: card.terms.subjects.map(subject => ({ ...subject, grades: maskGrades(subject.grades), termRemarks: subject.termRemarks && maskGrades(subject.termRemarks),
          final: term === 3 ? subject.final : null, remark: term === 3 ? subject.remark : '' })),
        averages: [...maskGrades(card.terms.averages.slice(0, 3)), term === 3 ? card.terms.averages[3] : null],
        remark: term === 3 ? card.terms.remark : '',
        generalAverage: term === 3 ? card.terms.generalAverage : null,
        generalAverageRemark: term === 3 ? card.terms.generalAverageRemark : '' },
      values: card.values.map(value => ({ ...value, q: value.q.map((mark, index) => index === term - 1 ? mark : '') }))
    };
  }

  function sf10Pages(card) {
    const p = card.personal;
    const line = (label, value) => '<div class="sf10-field"><b>' + esc(label) + '</b><span>' + esc(value) + '</span></div>';
    const fields = (...items) => '<div class="sf10-fields">' + items.map(([label, value]) => line(label, value)).join('') + '</div>';
    const months = ['Jun', 'July', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Total'];
    const monthlyValues = values => values.length === months.length ? values :
      [...values.slice(0, -1).flatMap(pair => {
        const [first, second] = String(pair ?? '').split(':');
        return [first.trim(), (second ?? '').trim()];
      }), values.at(-1)];
    const ruled = value => '<td class="sf10-ruled"><span>' + esc(value) + '</span></td>';
    const record = r => {
      const hasFourth = r.grade !== 'Grade 10' || !!r.averages[3] || r.subjects.some(s => s.grades.length === 6 && s.grades[3] !== '');
      const periods = hasFourth ? [1, 2, 3, 4] : [1, 2, 3];
      const grades = r.subjects.map(({ name, grades }) => {
        const marks = grades.slice(0, -2);
        const finals = grades.slice(-2);
        const style = /^(?:Music\s*&\s*Arts|P\.?\s*E\.?\s*&\s*Health)$/i.test(name) ? ' class="sf10-component"' : '';
        return '<tr' + style + '><th scope="row">' + esc(name) + '</th>' +
          periods.map((_, j) => ruled(marks[j])).join('') + ruled(finals[0]) + ruled(finals[1]) + '</tr>';
      }).join('');
      const attendance = (label, values) => '<tr><th scope="row">' + label + '</th>' +
        monthlyValues(values).map(value => cell(value)).join('') + '</tr>';
      const averages = periods.map((_, i) => ruled(r.averages[i])).join('');
      return '<section class="sf10-record" aria-label="' + esc(r.grade) + '">' +
        '<div class="sf10-record-head"><div class="sf10-classification"><b>Classified as :</b><span>' + esc(r.classification) + '</span><strong>' + esc(r.grade) + '</strong></div>' +
        '<div class="sf10-school"><b>School :</b><strong>' + esc(r.school) + '</strong><span>School Year :</span>' +
          '<span class="sf10-school-year">' + esc(r.schoolYear) + '</span></div></div>' +
        '<table class="sf10-grades' + (hasFourth ? '' : ' sf10-three-periods') + '"><colgroup><col><col span="' + periods.length + '"><col><col></colgroup>' +
          '<thead><tr><th scope="col">Subjects</th>' + periods.map(period => '<th scope="col">' + period + '</th>').join('') +
          '<th scope="col">Final Rating</th><th scope="col">Remarks</th></tr></thead><tbody>' + grades + '</tbody>' +
          '<tfoot><tr><th scope="row">Average</th>' + averages + ruled('') +
          (r.averageRemark ? ruled(r.averageRemark) : '<td></td>') + '</tr>' +
          '<tr><td colspan="4"></td><th scope="row" class="sf10-general-average" colspan="' + (hasFourth ? 2 : 1) + '">General Average :</th>' +
          ruled(r.generalAverage) + '</tr></tfoot></table>' +
        '<table class="sf10-attendance"><thead><tr><td></td>' +
          months.map(month => '<th scope="col">' + month + '</th>').join('') + '</tr></thead><tbody>' +
          attendance('Total Days of School :', r.days) + attendance('Total Days Present :', r.present) + '</tbody></table>' +
        (r.cumulativeDays ? line('Total no. of days in school to date', r.cumulativeDays) : line('Total No. of Years in School to Date :', r.years)) +
        '</section>';
    };
    const header = '<header class="sf10-heading"><div class="sf10-deped-seal"><span>SF 10-JHS</span><img src="assets/deped.png" alt="Department of Education seal"></div>' +
      '<div><strong>' + esc(cfg.school.name.toUpperCase()) + '</strong><div>' + esc(cfg.school.address) + '</div>' +
      '<h2>Secondary Student&#39;s Permanent Record</h2><div>for Junior High School (SF10-JHS)</div></div>' +
      '<img class="sf10-school-seal" src="' + esc(cfg.school.logo) + '" alt=""></header>';
    const personal = '<section class="sf10-personal" aria-label="Learner information">' +
      '<div class="sf10-fields sf10-identity">' + line('Name:', card.student.name) + '<div class="sf10-birth-date"><span>Date of Birth:</span>' +
      line('Year:', p.birthYear) + line('Month:', p.birthMonth) + line('Day:', p.birthDay) + '</div></div>' +
      fields(['Place of Birth:', p.birthplace], ['Sex:', p.sex]) +
      fields(['Parents/Guardian:', p.guardian], ['Occupation:', p.occupation]) +
      fields(['Address:', p.address], ['LRN:', card.student.lrn]) +
      fields(['Name of Elementary School:', p.elementary], ['School ID:', p.schoolId]) +
      fields(['School Address:', p.schoolAddress]) +
      fields(['Number of Years to Finish Elementary:', p.elementaryYears], ['Average:', p.elementaryAverage]) +
      '</section>';
    const t = card.transfer;
    const transfer = '<section class="sf10-transfer" aria-label="Record transfer"><div class="sf10-transfer-details">' +
      Array.from({ length: 4 }, (_, i) => line(i === 0 ? 'A Copy Of This Record Was Sent To :' : '', t.destination[i])).join('') +
      line('Date :', t.date) + line('Remarks :', t.remarks) +
      line('', t.additionalRemarks) + '</div><div class="sf10-signatures">' +
      line('Registrar', card.registrar ?? t.registrar) + line('Principal', card.principal) + '</div></section>';
    return '<div class="card-spread"><div class="page-view"><section class="page sf10-page sf10-front" aria-label="SF-10 front"><div class="sf10-content">' +
      header + personal + card.records.slice(0, 2).map(record).join('') +
      '</div></section></div><div class="page-view"><section class="page sf10-page sf10-back" aria-label="SF-10 back"><div class="sf10-content">' +
      line('Name:', card.student.name) + card.records.slice(2).map(record).join('') + transfer + '</div></section></div></div>';
  }

  function elementaryPages(card) {
    const { student } = card;
    const school = {
      name: card.school.name || cfg.school.name,
      address: card.school.address || cfg.school.address,
      recognition: card.school.recognition || cfg.school.recognition
    };
    const line = (label, value = '') => '<div class="elementary-line"><span>' + esc(label) + '</span><span>' + esc(value) + '</span></div>';
    const signature = (role, name) => '<div class="elementary-signature"><div>' + esc(name) + '</div>' + esc(role) + '</div>';
    const heading = title => '<h3>' + esc(title) + '</h3>';
    const side = (name, html) => '<div class="page-view"><section class="page elementary-page elementary-' +
      name + '" aria-label="Elementary ' + name + '"><div class="elementary-content">' + html + '</div></section></div>';

    const grades = card.subjects.map(subject => '<tr><th scope="row">' + esc(subject.name) + '</th>' +
      [...subject.terms, subject.final, subject.remark].map(value => cell(value)).join('') + '</tr>').join('');
    const performance = [
      ['90–100', 'Advancing', 'Passed'], ['80–89', 'Benchmarking', 'Passed'], ['75–79', 'Connecting', 'Passed'],
      ['65–74', 'Developing', 'Failed'], ['0–64', 'Emerging', 'Failed']
    ];
    const front = '<header class="elementary-heading"><div class="elementary-form-code">SF 9-Elem</div>' +
      '<div class="elementary-school"><img src="assets/deped.png" alt="Department of Education seal">' +
      '<div><strong>' + esc(school.name.toUpperCase()) + '</strong><div>' + esc(school.address) + '</div>' +
      '<div>' + esc(school.recognition) + '</div><strong>ELEMENTARY DEPARTMENT</strong></div>' +
      '<img src="' + esc(cfg.school.logo) + '" alt="Notre Dame of Parang seal"></div>' +
      '<h2>LEARNER’S PERFORMANCE REPORT</h2><div>School Year ' + esc(card.schoolYear) + '</div></header>' +
      '<div class="elementary-details"><div>' + line('Name', student.name) + line('Age', card.age) + line('Sex', student.sex) + '</div>' +
      '<div>' + line('LRN', student.lrn) + line('Grade', student.grade) + line('Section', student.section) + '</div></div>' +
      '<div class="elementary-letter"><div>Dear Parents,</div>' +
      '<p>This Performance Report shows the ability and progress your child has made in the different learning areas.</p>' +
      '<p>The school welcomes you should you desire to know more about your child’s progress.</p></div>' +
      heading('LEARNING PROGRESS AND ACHIEVEMENT') +
      '<table class="elementary-grades"><thead><tr><th rowspan="2" scope="col">Learning Areas</th>' +
      '<th colspan="3" scope="colgroup">TERM</th><th rowspan="2" scope="col">Final Grade</th><th rowspan="2" scope="col">Remarks</th></tr>' +
      '<tr><th scope="col">1</th><th scope="col">2</th><th scope="col">3</th></tr></thead><tbody>' + grades + '</tbody>' +
      '<tfoot><tr><th scope="row" colspan="4">General Average</th>' + cell(card.generalAverage) + cell(card.generalRemark) + '</tr></tfoot></table>' +
      '<section class="elementary-descriptors">' + heading('PERFORMANCE DESCRIPTORS') +
      '<table><thead><tr><th scope="col">Grading Scale</th><th scope="col">Description</th><th scope="col">Remarks</th></tr></thead><tbody>' +
      performance.map(row => '<tr>' + row.map(value => cell(value)).join('') + '</tr>').join('') + '</tbody></table></section>';

    const attendance = [['No. of Class Days', 'days'], ['No. of Days Present', 'present'], ['No. of Days Absent', 'absent']];
    const back = heading('ATTENDANCE RECORD') +
      '<table class="elementary-attendance"><thead><tr><th scope="col">Month</th>' +
      card.months.map(month => '<th scope="col">' + esc(month.name) + '</th>').join('') + '</tr></thead><tbody>' +
      attendance.map(([label, field]) => '<tr><th scope="row">' + label + '</th>' +
        card.months.map(month => cell(month[field])).join('') + '</tr>').join('') + '</tbody></table>' +
      heading('TEACHER’S COMMENTS/REMARKS') +
      '<div class="elementary-comments" aria-label="Writing space for teacher comments"><div></div><div></div><div></div></div>' +
      '<section class="elementary-guardian">' + heading('PARENTS/GUARDIAN’S SIGNATURE') +
      [1, 2, 3].map(term => line('Term ' + term)).join('') + '</section>' +
      '<section class="elementary-transfer">' + heading('CERTIFICATE OF TRANSFER') +
      '<p>This is to certify that the above-named learner has satisfactorily completed the requirements for the grade level indicated.</p>' +
      '<div class="elementary-admission">' + line('Admitted to Grade:') + line('Eligible for Admission to Grade:') + '</div>' +
      '<div>Approved:</div><div class="elementary-signatories">' + signature('School Head', card.principal) +
      signature('Adviser', card.adviser) + '</div>' +
      '<section class="elementary-cancellation">' + heading('CANCELLATION OF ELIGIBILITY TO TRANSFER') +
      '<div class="elementary-admission">' + line('Admitted in:') + line('Date:') + '</div>' +
      signature('School Head', signatories.principal ?? (card.transferPrincipal || card.principal)) + '</section></section>';

    return '<div class="card-spread">' + side('front', front) + side('back', back) + '</div>';
  }

  const pacePageRules = [];
  function worksheetGridRules(rows, columnCount, styles) {
    const horizontal = new Map(), vertical = new Map();
    function addEdge(edges, track, first, span) {
      if (!edges.has(track)) edges.set(track, new Set());
      const segments = edges.get(track);
      for (let i = first; i < first + span; i++) segments.add(i);
    }
    rows.forEach(([, ...cells], i) => {
      const row = i + 1;
      for (const [column, height, width, style] of cells) {
        const css = styles[style];
        if (css.includes('border-top:')) addEdge(horizontal, row, column, width);
        if (css.includes('border-bottom:')) addEdge(horizontal, row + height, column, width);
        if (css.includes('border-left:')) addEdge(vertical, column, row, height);
        if (css.includes('border-right:')) addEdge(vertical, column + width, row, height);
      }
    });

    // Merge adjacent segments so a shared border is drawn only once, even next to a merged cell.
    function renderEdges(edges, trackCount, isVertical) {
      let html = '';
      for (const [track, segments] of edges) {
        const anchor = Math.min(track, trackCount);
        const direction = isVertical ? 'vertical' : 'horizontal';
        const endClass = track > trackCount ? ' worksheet-rule-end' : '';
        for (const first of segments) {
          if (segments.has(first - 1)) continue;
          let end = first + 1;
          while (segments.has(end)) end++;
          const span = end - first;
          const area = isVertical ? [first, anchor, 'span ' + span, 'span 1'] : [anchor, first, 'span 1', 'span ' + span];
          html += '<div aria-hidden="true" class="worksheet-rule worksheet-rule-' + direction + endClass +
            '" style="grid-area:' + area.join('/') + '"></div>';
        }
      }
      return html;
    }
    return renderEdges(horizontal, rows.length, false) + renderEdges(vertical, columnCount, true);
  }

  const withoutCellBorders = css => css.replace(/border-(?:top|bottom|left|right):[^;]+;?/g, '');
  function worksheetCells(row, sheetRow, gridRow, styles, values) {
    return row.slice(1).map(([column, height, width, style, text]) => {
      const address = XLSX.utils.encode_cell({ r: sheetRow - 1, c: column });
      return '<div class="grade1-cell" style="grid-area:' + gridRow + '/' + column + '/span ' + height + '/span ' + width +
        ';' + styles[style] + '">' + esc(values[address] ?? text) + '</div>';
    }).join('');
  }

  function learnerAges(student, label) {
    const group = (period, [years, months] = []) => '<div class="report-age-group">' +
      '<span>' + label + ' (' + period + ' of SY):</span><span>Years:</span>' +
      '<span class="report-age-value">' + esc(years) + '</span><span>Months:</span>' +
      '<span class="report-age-value">' + esc(months) + '</span></div>';
    return '<div class="report-ages">' + group('Beginning', student.beginningAge) + group('End', student.endAge) + '</div>';
  }

  const kindergartenRules = {};
  function kindergartenPages(card) {
    const { student } = card;
    const layout = window.ECARD_KINDERGARTEN_LAYOUT;
    const styles = layout.styles.map(withoutCellBorders);
    const front = { ...card.ratings, B8: 'School Year ' + card.schoolYear, C11: student.name,
      I11: student.lrn, C12: student.section, I12: student.teacher };
    const attendance = Object.fromEntries(card.attendance.flatMap(({ days, present, absent }, i) =>
      [['N' + (7 + i), days], ['O' + (7 + i), present], ['P' + (7 + i), absent]]));
    const back = { ...attendance, J50: card.principal, M50: signatories.adviser ?? (card.adviser || student.teacher),
      K57: signatories.principal ?? (card.transferPrincipal || card.principal) };
    const logos = '<img class="kindergarten-deped" src="assets/deped.png" alt="Department of Education seal">' +
      '<img class="kindergarten-school" src="' + esc(cfg.school.logo) + '" alt="Notre Dame of Parang seal">';
    const side = (name, values) => {
      const { rows, widths } = layout[name];
      const width = widths.reduce((total, size) => total + size, 0);
      const height = rows.reduce((total, row) => total + row[0], 0);
      const scale = Math.min(768 / width, 1008 / height);
      const rules = kindergartenRules[name] ??= worksheetGridRules(rows, widths.length, layout.styles);
      const cells = rows.map((row, i) => name === 'front' && i === 12 ? learnerAges(student, 'Age of Child') :
        worksheetCells(row, i + 1, i + 1, styles, values)).join('');
      return '<div class="page-view"><section class="page kindergarten-page kindergarten-' + name +
        '" aria-label="Kindergarten ' + name + '"><div class="grade1-grid" style="zoom:' + scale +
        ';grid-template-columns:' + widths.map(value => value + 'px').join(' ') +
        ';grid-template-rows:' + rows.map(row => row[0] + 'px').join(' ') + '">' +
        cells + rules + (name === 'front' ? logos : '') + '</div></section></div>';
    };
    return '<div class="card-spread">' + side('front', front) + side('back', back) + '</div>';
  }

  function grade1Pages(card, pace) {
    const layout = window.ECARD_GRADE1_LAYOUT;
    const styles = layout.styles.map(pace ? withoutCellBorders : css => css.replace('font-size:', '--grade1-cell-size:'));
    const { student } = card;
    const format = pace ? paceFormat : grade1Format;
    const attendance = Object.fromEntries(card.attendance.flatMap(({ days, present, absent }, i) =>
      [['P' + (22 + i), days], ['R' + (22 + i), present], ['T' + (22 + i), absent]]));
    const values = pace ? { ...card.paceEntries, D3: student.lrn, I3: student.name, O3: student.section } :
      { ...card.frontEntries, ...attendance, D12: student.name, O12: student.lrn, D13: student.section,
        I13: student.teacher, O13: student.birthdate,
        M69: signatories.adviser ?? (card.adviser || student.teacher), M72: card.principal,
        M79: signatories.principal ?? (card.frontEntries.M79 || card.principal) };
    const { rows, widths, firstRow = 1 } = pace ? layout.pace : layout.front;
    const ranges = pace ? [[0, 75], [75, 144], [144, 212], [212, 266]] : [[0, rows.length]];
    const pages = ranges.map(([start, end]) =>
      [...(start ? [0, 1, 2] : []), ...Array.from({ length: end - start }, (_, i) => start + i)]);
    const columnWidths = widths.map(width => width + 'px').join(' ');
    const totalWidth = widths.reduce((total, width) => total + width, 0);
    const tallestPage = Math.max(...pages.map(indices => indices.reduce((total, i) => total + rows[i][0], 0)));
    const headerHeight = pace ? 0 : 134;
    const scale = Math.min(pace ? 0.60 : 0.59, 784 / totalWidth, (1024 - headerHeight) / tallestPage);
    const header = pace ? '' : '<header class="grade1-progress-header" style="height:' + headerHeight + 'px">' +
      '<div class="grade1-form-code">SF 9-Elem</div><div class="grade1-school-heading">' +
      '<img src="assets/deped.png" alt="Department of Education seal"><div>' +
      '<strong>' + esc(cfg.school.name.toUpperCase()) + '</strong><div>Mabolo St., Parang, Maguindanao Del Norte</div>' +
      '<div>' + esc(cfg.school.recognition) + '</div><strong>ELEMENTARY DEPARTMENT</strong></div>' +
      '<img src="' + esc(cfg.school.logo) + '" alt="Notre Dame of Parang seal"></div>' +
      '<h2>LEARNER&#39;S PROGRESS REPORT CARD</h2><div>School Year ' + esc(card.schoolYear) + '</div></header>';
    const ages = pace ? '' : learnerAges(student, 'Age of the Child');
    return pages.map((indices, page) => {
      const rowHeights = indices.map(index => rows[index][0] + 'px').join(' ');
      const rules = pace ? (pacePageRules[page] ??= worksheetGridRules(indices.map(index => rows[index]), widths.length, layout.styles)) : '';
      const cells = indices.map((index, i) => ages && index + firstRow === 14 ? ages :
        worksheetCells(rows[index], index + firstRow, i + 1, styles, values)).join('');
      return '<div class="card-spread"><div class="page-view"><section class="page grade1-page ' +
        (pace ? 'grade1-pace' : 'grade1-progress') + '" aria-label="' + formatName(format) + (pace ? ' page ' + (page + 1) : '') +
        '">' + header + '<div class="grade1-grid" style="zoom:' + scale + ';grid-template-columns:' + columnWidths +
        ';grid-template-rows:' + rowHeights + '">' + cells + rules + '</div></section></div></div>';
    }).join('');
  }

  function cardHtml(card) {
    card = { ...card, ...signatories };
    if (card.mode === sf10Format) return sf10Pages(card);
    if (card.mode === elementaryFormat) return elementaryPages(card);
    if (card.mode === kindergartenFormat) return kindergartenPages(card);
    if (card.mode === grade1Format) return grade1Pages(card, selectedFormat() === paceFormat);
    const selectedView = $('selCardView').value;
    const quarter = { q1: 1, q2: 2, q3: 3, q4: 4 }[selectedView];
    const term = { t1: 1, t2: 2, t3: 3 }[selectedView];
    const c = card.mode === 'quarters' && quarter ? quarterCard(card, quarter) : isTerms(card) && term ? termCard(card, term) : card;
    const viewClass = c.mode === 'quarters' && (quarter >= 2 && quarter <= 4)
      ? 'page-view ' + selectedView + '-values-only' : isTerms(c) && term >= 2 ? 'page-view term-' + term + '-values-only' : 'page-view';
    return '<div class="card-spread"><div class="' + viewClass + '">' + frontPage(c) + '</div><div class="' + viewClass + '">' + backPage(c) + '</div></div>';
  }

  const secondarySignatoryRole = () => model?.mode === sf10Format ? 'registrar' : 'adviser';
  function fillSignatories() {
    const role = secondarySignatoryRole();
    const isRegistrar = role === 'registrar';
    const secondary = $('adviserName');
    const workbookName = isRegistrar ? model?.card?.transfer.registrar : model?.adviser;
    $('secondarySignatoryLabel').textContent = isRegistrar ? 'Registrar' : 'Class Adviser';
    secondary.placeholder = isRegistrar ? 'Enter registrar name' : 'Enter class adviser name';
    secondary.value = signatories[role] ?? workbookName ?? '';
    $('principalName').value = signatories.principal ?? model?.principal ?? '';
  }
  function showSignatories(show) {
    $('signatureSettings').hidden = !show;
    $('btnSignatories').setAttribute('aria-expanded', String(show));
    if (show) $('principalName').focus();
    else $('btnSignatories').focus();
    saveWorkspace();
  }
  $('btnSignatories').onclick = () => showSignatories($('signatureSettings').hidden);
  if ($('btnDismissSignatories')) $('btnDismissSignatories').onclick = () => showSignatories(false);
  $('signatureSettings').addEventListener('click', e => { if (e.target === $('signatureSettings')) showSignatories(false); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && !$('signatureSettings').hidden) showSignatories(false); });
  const editSignatories = () => {
    signatories = {
      ...signatories, principal: $('principalName').value.trim(),
      [secondarySignatoryRole()]: $('adviserName').value.trim()
    };
    try { localStorage.setItem('ecard:signatories:' + schoolId, JSON.stringify(signatories)); }
    catch (e) { status('Names updated for this visit, but browser storage is unavailable.', true); }
    renderOne();
  };
  $('principalName').oninput = editSignatories;
  $('adviserName').oninput = editSignatories;
  $('btnCloseSignatories').onclick = () => {
    const btn = $('btnCloseSignatories');
    setBtnLoading(btn, true);
    editSignatories();
    setTimeout(() => {
      setBtnLoading(btn, false);
      showSignatories(false);
      toast('Settings saved for ' + (cfg.school.name || 'this school') + '.');
    }, 220);
  };

  function updateSchoolFormats() {
    const previousFormat = selectedFormat();
    const extraFormats = schoolFormats[schoolId] || [];
    formatSelect.innerHTML = standardFormatOptions + extraFormats.map(format =>
      '<option value="' + format + '">' + formatName(format) + '</option>').join('');
    formatSelect.value = ['quarters', 'terms', 'terms-g11', ...extraFormats].includes(previousFormat)
      ? previousFormat : previousFormat === upiFormat ? 'terms-g11' : 'quarters';
  }

  function chooseSchool(id, savedWorkspace = null) {
    ++loadGeneration;
    schoolId = id;
    cfg.schoolId = id;
    model = null; handle = null; visible = [];
    pendingWorkspace = savedWorkspace;
    quarterRanges = defaultQuarterRanges();
    semesterRanges = defaultSemesterRanges();
    try {
      const saved = JSON.parse(localStorage.getItem('ecard:attendance-semesters:' + id));
      if (Array.isArray(saved) && saved.length === 3 && saved.every(range =>
        Array.isArray(range) && range.length === 2 && range.every(month => Number.isInteger(month) && month >= 0 && month < 12))) semesterRanges = saved;
    } catch (e) { /* Use default semester ranges if storage is unavailable. */ }
    try {
      const savedRanges = JSON.parse(localStorage.getItem('ecard:attendance-quarters:' + id));
      if (Array.isArray(savedRanges) && savedRanges.length === 4 && savedRanges.every(range =>
        Array.isArray(range) && range.length === 2 && range.every(month => Number.isInteger(month) && month >= 0 && month < 12))) quarterRanges = savedRanges;
    } catch (e) { /* Use default attendance ranges if storage is unavailable. */ }
    fillAttendanceSettings();
    signatories = {};
    try {
      const saved = JSON.parse(localStorage.getItem('ecard:signatories:' + id));
      for (const role of ['principal', 'adviser', 'registrar']) {
        if (typeof saved?.[role] === 'string') signatories[role] = saved[role];
      }
    } catch (e) { /* Names remain editable when browser storage is unavailable. */ }
    fillSignatories();
    $('signatureSettings').hidden = true;
    $('btnSignatories').setAttribute('aria-expanded', 'false');
    Object.assign(cfg.school, cfg.templates[id]);
    updateSchoolFormats();
    $('selStudent').innerHTML = '';
    $('btnReload').hidden = true;
    $('status').textContent = 'No file loaded. Open your E-CARD workbook to get started.';
    $('status').classList.toggle('err', false);
    $('workspaceLogo').src = cfg.school.logo;
    $('workspaceLogo').alt = cfg.school.name + ' seal';
    $('workspaceSchool').textContent = cfg.school.name;
    $('schoolFavicon').href = cfg.school.logo;
    document.title = 'E-Card | ' + cfg.school.name;
    $('schoolLanding').hidden = true;
    $('schoolWorkspace').hidden = false;
    updateNavigation();
    window.ECardDropdowns.sync();
    if (savedWorkspace) {
      const format = savedWorkspace.format;
      if (['quarters', 'terms', 'terms-g11', ...(schoolFormats[schoolId] || [])].includes(format)) formatSelect.value = format;
      applyWorkspaceSelection(savedWorkspace);
      if (savedWorkspace.zoom === null || (typeof savedWorkspace.zoom === 'number' && savedWorkspace.zoom >= 0.25 && savedWorkspace.zoom <= 3)) userZoom = savedWorkspace.zoom;
      if (savedWorkspace.settings === true) showSignatories(true);
    }
    fitPreview();
    if (!savedWorkspace) saveWorkspace();
    restore();
  }
  let redrawLanding = () => {};
  $('chooseNdp').onclick = () => chooseSchool('ndp');
  $('chooseNds').onclick = () => chooseSchool('nds');
  $('chooseNdupi').onclick = () => chooseSchool('ndupi');
  $('btnChangeSchool').onclick = () => {
    pendingWorkspace = null;
    try { localStorage.removeItem('ecard:last-workspace'); } catch (e) { /* Storage may be unavailable. */ }
    ++loadGeneration;
    model = null; handle = null; visible = [];
    schoolId = null;
    cfg.schoolId = null;
    $('schoolWorkspace').hidden = true;
    $('schoolLanding').hidden = false;
    updateSchoolFormats();
    window.ECardDropdowns.sync();
    $('schoolFavicon').href = 'assets/deped.png';
    document.title = 'E-Card DepEd SF9';
    redrawLanding();
    $('chooseNdp').focus();
  };

  // Fit the preview to the space below the toolbar; paper dimensions stay fixed.
  const preview = $('cards');
  let userZoom = null; // null = fit whole page; otherwise a scale (1 = 100%)
  const zoomRange = $('zoomRange'), zoomValue = $('zoomValue');
  function fitScale() {
    const format = selectedFormat();
    const singlePage = grade1Formats.includes(format);
    const [width, height] = format === sf10Format ? [816, 1344] : schoolFormats.ndp.includes(format) ? [816, 1056] : [1056, 816];
    return Math.min(1, Math.max(1, preview.clientWidth - 48) / (width * (singlePage ? 1 : 2)), Math.max(1, preview.clientHeight - 32) / height);
  }
  function fitPreview() {
    const scale = userZoom === null ? fitScale() : userZoom;
    const pct = Math.round(scale * 100);
    const singlePage = grade1Formats.includes(selectedFormat());
    $('zoomFit').textContent = singlePage ? 'Fit Page' : 'Fit Both';
    $('zoomFit').title = singlePage ? 'Fit page to window' : 'Fit front and back to window';
    preview.style.setProperty('--preview-scale', scale);
    preview.classList.toggle('zoomed', userZoom !== null);
    zoomRange.value = pct;
    const fillPct = Math.max(0, Math.min(100, ((pct - 25) / (300 - 25)) * 100));
    zoomRange.style.setProperty('--range-pct', fillPct + '%');
    zoomValue.textContent = userZoom === null ? 'Fit' : pct + '%';
    $('zoomFit').classList.toggle('active', userZoom === null);
    $('zoom100').classList.toggle('active', userZoom !== null && pct === 100);
  }
  function setZoom(z) {
    const keep = preview.scrollTop / Math.max(1, preview.scrollHeight);
    userZoom = z === null ? null : Math.min(3, Math.max(0.25, z));
    fitPreview();
    fitCardPages();
    if (userZoom === null) {
      const n = preview.querySelectorAll('.card-spread').length;
      preview.scrollTop = Math.round(keep * n) * preview.clientHeight;
    } else preview.scrollTop = keep * preview.scrollHeight;
  }
  const curScale = () => userZoom === null ? fitScale() : userZoom;
  $('zoomIn').addEventListener('click', () => setZoom(curScale() + 0.1));
  $('zoomOut').addEventListener('click', () => setZoom(curScale() - 0.1));
  $('zoomFit').addEventListener('click', () => setZoom(null));
  $('zoom100').addEventListener('click', () => setZoom(1));
  zoomRange.addEventListener('input', () => setZoom(zoomRange.value / 100));
  let wheelTotal = 0, lastWheel = 0, wheelLockedUntil = 0;
  preview.addEventListener('wheel', event => {
    if (event.ctrlKey) { event.preventDefault(); setZoom(curScale() + (event.deltaY < 0 ? 0.1 : -0.1)); return; }
    if (userZoom !== null) return; // zoomed: normal scrolling
    if (!preview.querySelector('.card-spread') || Math.abs(event.deltaX) > Math.abs(event.deltaY)) return;
    event.preventDefault();
    const now = performance.now();
    if (now < wheelLockedUntil) return;
    if (now - lastWheel > 180 || Math.sign(wheelTotal) !== Math.sign(event.deltaY)) wheelTotal = 0;
    lastWheel = now;
    wheelTotal += event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? preview.clientHeight : 1);
    if (Math.abs(wheelTotal) < 35) return;
    const current = Math.round(preview.scrollTop / preview.clientHeight);
    const next = Math.max(0, Math.min(preview.querySelectorAll('.card-spread').length - 1, current + Math.sign(wheelTotal)));
    wheelTotal = 0;
    wheelLockedUntil = now + 600;
    preview.scrollTo({ top: next * preview.clientHeight, behavior: 'smooth' });
  }, { passive: false });
  new ResizeObserver(() => {
    fitPreview();
    fitCardPages();
  }).observe(preview);
  fitPreview();

  (function initLandingConvexPattern() {
    const landing = $('schoolLanding'), canvas = $('landingPattern');
    if (!landing || !canvas || typeof canvas.getContext !== 'function') return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    let w = 0, h = 0, dpr = 1, raf = 0;
    let tx = -9999, ty = -9999, cx = -9999, cy = -9999, targetStrength = 0, strength = 0;
    const spacing = 34, radius = 210, maxPush = 24;

    function resize() {
      dpr = Math.min(window.devicePixelRatio || 1, 2);
      w = window.innerWidth || landing.clientWidth || 1200;
      h = window.innerHeight || landing.clientHeight || 800;
      canvas.width = Math.round(w * dpr);
      canvas.height = Math.round(h * dpr);
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      draw();
    }

    function project(gx, gy) {
      if (strength <= 0.002) return { x: gx, y: gy, lift: 0 };
      const dx = gx - cx, dy = gy - cy;
      const dist = Math.hypot(dx, dy);
      if (dist >= radius || dist < 0.001) return { x: gx, y: gy, lift: dist < 0.001 ? strength : 0 };
      const t = dist / radius;
      const dome = Math.pow(1 - t * t, 2);
      const push = Math.sin(t * Math.PI) * (1 - t * 0.45) * maxPush * strength;
      return {
        x: gx + (dx / dist) * push,
        y: gy + (dy / dist) * push,
        lift: dome * strength
      };
    }

    function draw() {
      if (landing.hidden || !w || !h) return;
      ctx.clearRect(0, 0, w, h);
      const cols = Math.ceil(w / spacing) + 2;
      const rows = Math.ceil(h / spacing) + 2;
      const ox = ((w - (cols - 1) * spacing) * 0.5);
      const oy = ((h - (rows - 1) * spacing) * 0.5);

      const pts = new Array(rows);
      for (let r = 0; r < rows; r++) {
        const row = new Array(cols);
        const gy = oy + r * spacing;
        for (let c = 0; c < cols; c++) {
          row[c] = project(ox + c * spacing, gy);
        }
        pts[r] = row;
      }

      if (strength > 0.01) {
        const grad = ctx.createRadialGradient(cx, cy, 0, cx, cy, radius * 1.1);
        grad.addColorStop(0, 'rgba(31, 95, 58, ' + (0.09 * strength).toFixed(3) + ')');
        grad.addColorStop(0.55, 'rgba(46, 138, 84, ' + (0.04 * strength).toFixed(3) + ')');
        grad.addColorStop(1, 'rgba(31, 95, 58, 0)');
        ctx.fillStyle = grad;
        ctx.fillRect(0, 0, w, h);
      }

      ctx.lineWidth = 1;
      ctx.strokeStyle = 'rgba(31, 95, 58, 0.065)';
      ctx.beginPath();
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          const p = pts[r][c];
          if (c + 1 < cols) {
            const pr = pts[r][c + 1];
            ctx.moveTo(p.x, p.y);
            ctx.lineTo(pr.x, pr.y);
          }
          if (r + 1 < rows) {
            const pb = pts[r + 1][c];
            ctx.moveTo(p.x, p.y);
            ctx.lineTo(pb.x, pb.y);
          }
        }
      }
      ctx.stroke();

      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          const p = pts[r][c];
          const dotR = 1.35 + p.lift * 2.1;
          const alpha = 0.18 + p.lift * 0.48;
          ctx.fillStyle = 'rgba(31, 95, 58, ' + alpha.toFixed(3) + ')';
          ctx.beginPath();
          ctx.arc(p.x, p.y, dotR, 0, Math.PI * 2);
          ctx.fill();
        }
      }

      ctx.lineWidth = 1;
      ctx.strokeStyle = 'rgba(31, 95, 58, 0.14)';
      ctx.beginPath();
      for (let r = 0; r + 1 < rows; r++) {
        const cyCell = oy + (r + 0.5) * spacing;
        for (let c = 0; c + 1 < cols; c++) {
          const pc = project(ox + (c + 0.5) * spacing, cyCell);
          if (pc.lift > 0.01) continue;
          const arm = 2.5;
          ctx.moveTo(pc.x - arm, pc.y);
          ctx.lineTo(pc.x + arm, pc.y);
          ctx.moveTo(pc.x, pc.y - arm);
          ctx.lineTo(pc.x, pc.y + arm);
        }
      }
      ctx.stroke();

      if (strength > 0.01) {
        for (let r = 0; r + 1 < rows; r++) {
          const cyCell = oy + (r + 0.5) * spacing;
          for (let c = 0; c + 1 < cols; c++) {
            const pc = project(ox + (c + 0.5) * spacing, cyCell);
            if (pc.lift <= 0.01) continue;
            const arm = 2.5 + pc.lift * 2.4;
            const alpha = 0.14 + pc.lift * 0.42;
            ctx.lineWidth = 1 + pc.lift * 0.5;
            ctx.strokeStyle = 'rgba(31, 95, 58, ' + alpha.toFixed(3) + ')';
            ctx.beginPath();
            ctx.moveTo(pc.x - arm, pc.y);
            ctx.lineTo(pc.x + arm, pc.y);
            ctx.moveTo(pc.x, pc.y - arm);
            ctx.lineTo(pc.x, pc.y + arm);
            ctx.stroke();
          }
        }
      }
    }

    function tick() {
      raf = 0;
      if (landing.hidden) return;
      cx += (tx - cx) * 0.18;
      cy += (ty - cy) * 0.18;
      strength += (targetStrength - strength) * 0.14;
      draw();
      if (Math.hypot(tx - cx, ty - cy) > 0.35 || Math.abs(targetStrength - strength) > 0.004) {
        raf = requestAnimationFrame(tick);
      }
    }

    function schedule() {
      if (!raf && !landing.hidden) raf = requestAnimationFrame(tick);
    }

    landing.addEventListener('pointermove', e => {
      if (cx < -1000) { cx = e.clientX; cy = e.clientY; }
      tx = e.clientX;
      ty = e.clientY;
      targetStrength = 1;
      landing.style.setProperty('--mouse-x', ((e.clientX / Math.max(1, w)) * 100).toFixed(1) + '%');
      landing.style.setProperty('--mouse-y', ((e.clientY / Math.max(1, h)) * 100).toFixed(1) + '%');
      schedule();
    });
    landing.addEventListener('pointerleave', () => {
      targetStrength = 0;
      schedule();
    });

    const cards = landing.querySelectorAll('.school-choice');
    cards.forEach(card => {
      card.addEventListener('pointermove', e => {
        const rect = card.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const px = (e.clientX - rect.left) / rect.width;
        const py = (e.clientY - rect.top) / rect.height;
        const rx = ((0.5 - py) * 7).toFixed(2) + 'deg';
        const ry = ((px - 0.5) * 7).toFixed(2) + 'deg';
        card.style.setProperty('--rx', rx);
        card.style.setProperty('--ry', ry);
        card.style.setProperty('--card-x', (px * 100).toFixed(1) + '%');
        card.style.setProperty('--card-y', (py * 100).toFixed(1) + '%');
      });
      card.addEventListener('pointerleave', () => {
        card.style.setProperty('--rx', '0deg');
        card.style.setProperty('--ry', '0deg');
      });
      card.addEventListener('click', e => {
        if (!e.target.closest('button') && card.dataset.school) chooseSchool(card.dataset.school);
      });
    });

    redrawLanding = resize;
    window.addEventListener('resize', resize);
    resize();
  })();

  window.addEventListener('beforeunload', saveWorkspace);
  try {
    const savedWorkspace = JSON.parse(localStorage.getItem('ecard:last-workspace'));
    if (savedWorkspace && Object.prototype.hasOwnProperty.call(cfg.templates, savedWorkspace.school)) chooseSchool(savedWorkspace.school, savedWorkspace);
  } catch (e) { /* Start at school selection if the saved workspace is unavailable. */ }
  document.documentElement.classList.remove('restoring-workspace');
})();
