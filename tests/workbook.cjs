const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const X = require('../vendor/xlsx.full.min.js');
const E = require('../js/core.js');
const context = { window: {} };
vm.runInNewContext(fs.readFileSync(require.resolve('../js/config.js'), 'utf8'), context);
const cfg = context.window.ECARD_CONFIG;
const sheet = rows => X.utils.aoa_to_sheet(rows);
const base = () => ({ Sheets: {
  Students: sheet([[], [], [], [null, 'TEST-1', 'TEST ONLY', '09/11/2009', 'FEMALE', '2026-2027', 'K to 12', 'GRADE 11', 'TEST SECTION']]),
  'CARD FRONT': sheet([[], [], ['TEST ONLY ADVISER', null, 'TEST ONLY PRINCIPAL'], ['Class Adviser', null, 'School Principal']]),
  'Core Values': sheet([[], [], [], [null, 'TEST-1', 'TEST ONLY', 'SO', 'AO', 'RO']]),
  Attendance: sheet([[null, null, null, 'JUNE'], [], [], [null, 'TEST-1', 'TEST ONLY', 20, 19, 1]])
} });
const wb = base();
wb.Sheets.Core_Subjects = sheet([[null, null, null, null, 'Core Test'], [], [null, 1, 'TEST-1', 'TEST ONLY', 90, 0, 80]]);
wb.Sheets.Elective_Subjects = sheet([[null, null, null, null, 'Elective One', 'Elective Two', null, 'Elective Three', 'Elective Four', null, 'Elective Five'], [], [null, 1, 'TEST-1', 'TEST ONLY', 86, 87, null, 88, 89, null, 91]]);
wb.Sheets.Other_Subjects = sheet([[null, null, null, null, 'Conduct', null, null, null, 'Average'], [], [null, 1, 'TEST-1', 'TEST ONLY', 74, 75, 76, null, 85, 87, 89]]);
let model = E.parse(X, wb, cfg), card = E.buildCard(model, model.students[0], cfg);
assert.equal(model.mode, 'terms-g11');
assert.equal(card.student.sex, 'FEMALE');
assert.equal(card.adviser, 'TEST ONLY ADVISER');
assert.equal(card.principal, 'TEST ONLY PRINCIPAL');
assert.deepEqual(card.terms.subjects[0].grades, [90, null, 80]);
assert.equal(card.terms.subjects[0].final, 85);
assert.deepEqual(card.terms.subjects.slice(1, 6).map(s => s.grades), [[86, null, null], [87, null, null], [null, 88, null], [null, 89, null], [null, null, 91]]);
assert.deepEqual(card.terms.averages, [85, 87, 89, 87]);
assert.equal(card.terms.subjects.at(-1).remark, 'PASSED');
assert.deepEqual(card.values[0].q, ['SO', 'AO', 'RO']);
assert.equal(card.months[0].absent, 1);
const missing = E.buildCard(model, { name: 'MISSING', lrn: 'MISSING' }, cfg);
assert.ok(missing.terms.subjects.every(s => s.final === null && s.remark === ''));
// One elective per term, in both compact and spaced workbook templates.
for (const columns of [[4, 5, 6], [4, 7, 10], [4, 5, 7]]) {
  const one = base();
  one.Sheets.Core_Subjects = wb.Sheets.Core_Subjects;
  one.Sheets.Other_Subjects = wb.Sheets.Other_Subjects;
  const headers = [], grades = [null, 1, 'TEST-1', 'TEST ONLY'];
  columns.forEach((col, index) => {
    headers[col] = 'Biology ' + (index + 1);
    grades[col] = 87 - index;
  });
  one.Sheets.Elective_Subjects = sheet([headers, [], grades]);
  const parsed = E.parse(X, one, cfg);
  const electives = E.buildCard(parsed, parsed.students[0], cfg).terms.subjects.filter(s => s.group === 'Elective Subjects');
  assert.equal(electives.length, 3);
  assert.deepEqual(electives.map(s => s.grades), [[87, null, null], [null, 86, null], [null, null, 85]]);
  assert.deepEqual(electives.map(s => s.activeTerms), [[true, false, false], [false, true, false], [false, false, true]]);
  assert.deepEqual(electives.map(s => s.final), [87, 86, 85]);
}
const terms = base();
for (const [i, name] of ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL'].entries()) {
  terms.Sheets[name] = sheet([[null, null, null, null, 'Math', 'Average', 'Remarks'], [], [null, 1, 'TEST-1', 'TEST ONLY', 80 + i, 80 + i, 'PASSED']]);
}
model = E.parse(X, terms, cfg);
assert.equal(model.mode, 'terms');
assert.deepEqual(E.buildCard(model, model.students[0], cfg).terms.subjects[0].grades, [80, 81, 82]);
const quarters = base();
for (const name of ['1st Sem', '2nd Sem']) quarters.Sheets[name] = sheet([[null, null, null, null, null, null, 'Math'], [], [null, 1, 'TEST-1', 'TEST ONLY', null, null, 80, 90]]);
model = E.parse(X, quarters, cfg);
assert.equal(model.mode, 'quarters');
assert.equal(E.buildCard(model, model.students[0], cfg).sem1.groups[0].subjects[0].final, 85);
assert.equal(E.buildCard(model, model.students[0], cfg).principal, 'TEST ONLY PRINCIPAL');

// Optional private workbook validation: never copy its data into the repository.
if (process.argv[2]) {
  const actual = X.read(fs.readFileSync(process.argv[2]), { type: 'buffer', cellDates: true });
  model = E.parse(X, actual, cfg);
  assert.equal(model.mode, 'terms-g11');
  const back = actual.Sheets['CARD BACK'];
  let checked = 0;
  for (const student of model.students) {
    card = E.buildCard(model, student, cfg);
    for (let r = 6; r <= 61; r++) {
      const name = E.norm(back['A' + r]?.v);
      const subject = /^average$/i.test(name) ? { grades: card.terms.averages.slice(0, 3) } : card.terms.subjects.find(s => s.name === name);
      if (!subject) continue;
      for (const [i, col] of ['B', 'C', 'D'].entries()) {
        const formula = back[col + r]?.f;
        if (!formula) { assert.equal(subject.grades[i], null, name + ':' + col + r); continue; }
        const match = formula.match(/XLOOKUP\([^,]+,([^!]+)!\$D\$3:[^,]+,[^!]+!([A-Z]+)3:/);
        assert.ok(match, 'Recognize workbook lookup');
        const source = actual.Sheets[match[1]];
        const range = X.utils.decode_range(source['!ref']);
        range.s = { r: 0, c: 0 };
        const rows = X.utils.sheet_to_json(source, { header: 1, range, defval: null });
        const index = rows.findIndex(row => E.key(row[3]) === E.key(student.name));
        const value = index < 0 ? null : source[match[2] + (index + 1)]?.v;
        assert.equal(subject.grades[i], value === 0 || value == null || value === '' ? null : value);
        checked++;
      }
    }
  }
  const selected = model.students.find(s => E.key(s.name) === E.key(back.H71.v));
  card = E.buildCard(model, selected, cfg);
  for (let r = 6; r <= 61; r++) {
    const subject = card.terms.subjects.find(s => s.name === E.norm(back['A' + r]?.v));
    if (subject && back['E' + r]?.v != null) assert.ok(Math.abs(subject.final - back['E' + r].v) < 1e-8);
  }
  console.log(`Private workbook: ${model.students.length} students, ${checked} source grades matched; cached final ratings matched.`);
}
console.log('G11 mapping, blank grades, electives, averages, attendance, values, G7-10 and G12 regression checks passed.');

// Exercise loading, navigation, term masking and print handlers without a browser.
(async () => {
  const elements = new Map();
  const get = id => {
    if (id === 'toastContainer') return null;
    if (!elements.has(id)) elements.set(id, {
      value: id === 'selFormat' ? 'quarters' : '', selectedIndex: 0, hidden: false,
      dataset: {}, style: { setProperty() {} }, classList: { toggle() {} },
      clientWidth: 1200, clientHeight: 900, scrollHeight: 1800, scrollTop: 0,
      addEventListener(name, fn) { this[name] = fn; },
      setAttribute() {}, focus() {}, prepend() {}, querySelector() { return null; }, querySelectorAll() { return []; },
      set innerHTML(html) { this.html = html; if (id.startsWith('sel')) this.value = html.match(/value="([^"]*)"/)?.[1] || ''; },
      get innerHTML() { return this.html || ''; }
    });
    return elements.get(id);
  };
  let printed = 0;
  const cache = new Map();
  const indexedDB = { open() {
    const request = {};
    request.result = { transaction() {
      const transaction = { objectStore() { return {
        get(key) { const query = {}; queueMicrotask(() => { query.result = cache.get(key); query.onsuccess(); }); return query; },
        put(value, key) { cache.set(key, value); queueMicrotask(() => transaction.oncomplete()); }
      }; } };
      return transaction;
    } };
    queueMicrotask(() => request.onsuccess());
    return request;
  } };
  const browser = { ECARD_CONFIG: cfg, ECard: E, ECardDropdowns: { sync() {} },
    addEventListener() {}, print() { printed++; } };
  const names = new Map();
  const localStorage = { getItem: key => names.get(key) || null, setItem: (key, value) => names.set(key, value) };
  const sandbox = { window: browser, localStorage, document: { documentElement: { classList: { remove() {} } }, getElementById: get, addEventListener() {}, createElement() { return {}; } },
    indexedDB, XLSX: X, requestAnimationFrame() {}, setTimeout(fn) { fn(); }, ResizeObserver: class { observe() {} } };
  const indexHtml = fs.readFileSync(require.resolve('../index.html'), 'utf8');
  get('selFormat').innerHTML = indexHtml.match(/<select id="selFormat"[^>]*>([\s\S]*?)<\/select>/)[1];
  vm.runInNewContext(fs.readFileSync(require.resolve('../js/grade1-layout.js'), 'utf8'), sandbox);
  vm.runInNewContext(fs.readFileSync(require.resolve('../js/kindergarten-layout.js'), 'utf8'), sandbox);
  vm.runInNewContext(fs.readFileSync(require.resolve('../js/app.js'), 'utf8'), sandbox);
  get('chooseNdp').onclick();
  assert.equal(get('schoolWorkspace').hidden, false);
  assert.equal(get('schoolLanding').hidden, true);
  assert.equal(get('schoolFavicon').href, 'assets/ndp.png');
  const bytes = X.write({ ...wb, SheetNames: Object.keys(wb.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY.xlsx', arrayBuffer: async () => bytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g11');
  assert.equal(cache.get('workbook:ndp').name, 'TEST ONLY.xlsx');
  assert.match(get('status').textContent, /loaded/i);
  assert.match(get('cards').innerHTML, /Notre Dame of Parang, Inc./);
  assert.match(get('cards').innerHTML, /Mabolo St\., Poblacion I, Parang, Maguindanao del Norte/);
  assert.match(get('cards').innerHTML, /Government Recognition No. 139 s., 1967/);
  assert.match(get('cards').innerHTML, /assets\/ndp.png/);
  assert.match(get('cards').innerHTML, /TEST ONLY PRINCIPAL/);
  assert.match(get('cards').innerHTML, /TEST ONLY ADVISER/);
  assert.match(get('cards').innerHTML, /SENIOR HIGH SCHOOL/);
  assert.match(get('cards').innerHTML, /^<div class="card-spread">/);
  assert.ok(get('cards').innerHTML.indexOf('page front') < get('cards').innerHTML.indexOf('page back'));
  assert.match(get('cards').innerHTML, /SF 9-SHS/);
  assert.match(get('cards').innerHTML, /Core Subjects/);
  assert.match(get('cards').innerHTML, /Elective Subjects/);
  assert.doesNotMatch(get('cards').innerHTML, /coming soon|NaN|undefined/);
  assert.equal(get('cardViewField').hidden, false);
  assert.equal(get('btnPrint').disabled, false);
  for (const view of ['t1', 't2', 't3', 'whole']) {
    get('selCardView').value = view;
    get('selCardView').onchange();
    if (view === 't2') assert.match(get('cards').innerHTML, /term-2-values-only/);
    if (view === 't3') assert.match(get('cards').innerHTML, /term-3-values-only/);
    get('btnPrint').onclick();
  }
  get('btnPrintAll').onclick();
  assert.equal(printed, 5);
  get('btnSignatories').onclick();
  assert.equal(get('signatureSettings').hidden, false);
  get('principalName').value = 'EDITED NDP PRINCIPAL';
  get('adviserName').value = 'EDITED NDP ADVISER';
  get('principalName').oninput();
  assert.match(get('cards').innerHTML, /EDITED NDP PRINCIPAL/);
  assert.match(get('cards').innerHTML, /EDITED NDP ADVISER/);
  get('btnPrintAll').onclick();
  assert.match(get('cards').innerHTML, /EDITED NDP PRINCIPAL/);
  get('btnCloseSignatories').onclick();
  assert.equal(get('signatureSettings').hidden, true);
  get('selFormat').value = 'quarters';
  get('selFormat').change();
  assert.equal(get('btnPrint').disabled, true);
  assert.match(get('cards').innerHTML, /Open a matching workbook/);
  assert.match(get('cards').innerHTML, /LOADED WORKBOOK/);
  assert.match(get('cards').innerHTML, /SELECTED FORMAT/);
  assert.doesNotMatch(get('cards').innerHTML, /Return to Loaded Cards/);
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY.xlsx', arrayBuffer: async () => bytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g11');
  assert.equal(get('btnPrint').disabled, false);
  assert.match(get('cards').innerHTML, /card-spread/);
  get('btnChangeSchool').onclick();
  assert.equal(get('schoolWorkspace').hidden, true);
  assert.equal(get('schoolLanding').hidden, false);
  get('chooseNds').onclick();
  assert.equal(get('principalName').value, '');
  assert.equal(get('schoolFavicon').href, 'assets/nds.png');
  assert.doesNotMatch(get('cards').innerHTML, /TEST ONLY/);
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY NDS.xlsx', arrayBuffer: async () => bytes }], value: '' } });
  assert.equal(cache.get('workbook:nds').name, 'TEST ONLY NDS.xlsx');
  assert.equal(cache.get('workbook:ndp').name, 'TEST ONLY.xlsx');
  assert.match(get('cards').innerHTML, /Notre Dame of Sarmiento, Inc./);
  assert.match(get('cards').innerHTML, /Government Recognition No. 40 s., 1971/);
  assert.match(get('cards').innerHTML, /assets\/nds.png/);
  assert.match(get('cards').innerHTML, /<b>Strand:<\/b>/);
  assert.doesNotMatch(get('cards').innerHTML, /Notre Dame of Parang/);
  assert.doesNotMatch(get('cards').innerHTML, /EDITED NDP/);
  const quartersBytes = X.write({ ...quarters, SheetNames: Object.keys(quarters.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY QUARTERS.xlsx', arrayBuffer: async () => quartersBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'quarters');
  assert.equal(get('selCardView').value, 'whole');
  assert.equal(get('btnPrint').disabled, false);
  assert.match(get('cards').innerHTML, /ACADEMIC TRACK/);
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY NDS.xlsx', arrayBuffer: async () => bytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g11');
  get('adviserName').value = '';
  get('adviserName').oninput();
  assert.doesNotMatch(get('cards').innerHTML, /TEST ONLY ADVISER/);
  get('chooseNdp').onclick();
  assert.equal(get('principalName').value, 'EDITED NDP PRINCIPAL');
  assert.equal(get('adviserName').value, 'EDITED NDP ADVISER');
  const withoutFront = { ...wb, Sheets: { ...wb.Sheets } };
  delete withoutFront.Sheets['CARD FRONT'];
  const noFrontBytes = X.write({ ...withoutFront, SheetNames: Object.keys(withoutFront.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY NO FRONT.xlsx', arrayBuffer: async () => noFrontBytes }], value: '' } });
  assert.match(get('cards').innerHTML, /EDITED NDP PRINCIPAL/);
  assert.match(get('cards').innerHTML, /EDITED NDP ADVISER/);
  console.log('Editable signatories, saved school isolation, clearing, printing and workbook without CARD FRONT passed.');
  cache.delete('workbook:nds');
  get('chooseNds').onclick();
  await new Promise(resolve => setImmediate(resolve));
  assert.match(get('cards').innerHTML, /workbook-welcome/);
  assert.match(get('cards').innerHTML, /Notre Dame of Sarmiento/);
  let openClicks = 0;
  get('btnOpen').click = () => openClicks++;
  get('btnEmptyOpen').onclick();
  assert.equal(openClicks, 1);
  console.log('Empty workbook state and Open Excel File action passed.');
  const termBytes = X.write({ ...terms, SheetNames: Object.keys(terms.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY G7-G10.xlsx', arrayBuffer: async () => termBytes }], value: '' } });
  const mathRow = get('cards').innerHTML.match(/<tr[^>]*>(?:(?!<\/tr>)[\s\S])*?term-learning-area[^>]*><span class="back-text">Math<\/span>[\s\S]*?<\/tr>/);
  assert.ok(mathRow, 'G7-G10 subject row renders');
  assert.match(get('cards').innerHTML, /<tr class="term-average">(?:(?!<\/tr>)[\s\S])*<td class="c"><span class="back-text"><\/span><\/td><td class="c"><span class="back-text"><\/span><\/td><\/tr>/, 'Term Average keeps separate blank final rating and remarks cells');
  assert.match(mathRow[0], />83<\/span>/, 'Final sheet grade is visible');
  assert.match(mathRow[0], />PASSED<\/span>/, 'Subject remark is visible');
  assert.match(get('cards').innerHTML, /General Average<\/th><td class="c"><span class="back-text">81\.00<\/span>/, 'G7-G10 general average is the mean of term averages with two decimals');
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  assert.equal(get('workspaceSchool').textContent, 'Notre Dame of Upi, Inc.');
  assert.equal(get('schoolFavicon').href, 'assets/ndupi.png');
  assert.equal(JSON.parse(localStorage.getItem('ecard:last-workspace')).school, 'ndupi');
  const reportsWithoutSchoolFields = () => get('cards').innerHTML
    .replace(/<div class="front-school"[^>]*>.*?<\/div>(?=<h1 class="front-card-title">)/gs, '')
    .replace(/<div class="f"><b>Strand:<\/b><span>[^<]*<\/span><\/div>/g, '');
  const renderSchoolReports = async (choose, fileName) => {
    const reports = [];
    get('btnChangeSchool').onclick();
    get(choose).onclick();
    for (const [format, workbook, views] of [
      ['terms', terms, ['whole', 't1', 't2', 't3']],
      ['terms-g11', wb, ['whole', 't1', 't2', 't3']],
      ['quarters', quarters, ['whole', 'q1', 'q2', 'q3', 'q4']]
    ]) {
      const data = X.write({ ...workbook, SheetNames: Object.keys(workbook.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
      await get('fileFallback').onchange({ target: { files: [{ name: fileName, arrayBuffer: async () => data }], value: '' } });
      assert.equal(get('selFormat').value, format);
      for (const view of views) {
        get('selCardView').value = view;
        get('selCardView').onchange();
        assert.match(get('cards').innerHTML, /card-spread/);
        if (choose === 'chooseNdupi') {
          assert.match(get('cards').innerHTML, /<h2>Notre Dame of Upi, Inc\.<\/h2><div class="report-school-address">Nuro, Upi, Maguindanao Del Norte<\/div><div class="school-recognition">School ID: 406074\nGovernment Recognition\nFirst &amp; Second Year No\. 315, s\. 1965\nThird &amp; Fourth Year No\. 206, s\. 1966<\/div>/);
          assert.match(get('cards').innerHTML, /assets\/ndupi\.png/);
        }
        const expectsStrand = choose !== 'chooseNdupi' && format !== 'terms';
        assert.equal(get('cards').innerHTML.includes('<b>Strand:</b>'), expectsStrand);
        reports.push(reportsWithoutSchoolFields());
        for (const printButton of ['btnPrint', 'btnPrintAll']) {
          const before = printed;
          get(printButton).onclick();
          assert.equal(printed, before + 1);
          assert.equal(get('cards').innerHTML.includes('<b>Strand:</b>'), expectsStrand);
          reports.push(reportsWithoutSchoolFields());
        }
      }
    }
    return reports;
  };
  const upiReports = await renderSchoolReports('chooseNdupi', 'TEST ONLY NDUPI.xlsx');
  assert.equal(cache.get('workbook:ndupi').name, 'TEST ONLY NDUPI.xlsx');
  names.delete('ecard:signatories:ndp');
  const parangReports = await renderSchoolReports('chooseNdp', 'TEST ONLY NDP.xlsx');
  assert.deepEqual(upiReports, parangReports, 'Upi and Parang render and print the same report data');
  assert.equal(cache.get('workbook:ndupi').name, 'TEST ONLY NDUPI.xlsx');
  assert.equal(cache.get('workbook:ndp').name, 'TEST ONLY NDP.xlsx');

  const singleCard = X.utils.book_new();
  const front = sheet([]), back = sheet([]);
  for (const [address, value] of Object.entries({ A3: 'TERM 1', A5: 'Subject One', H5: 85, J5: 'Passed', H24: 86,
    A30: 'TERM 2', A32: 'Subject Two', H32: 90, H50: 91, A56: 'TERM 3', A58: 'Subject Three', H58: 92, H75: 93,
    M15: 'N-Noble', N15: 'Test behavior statement', Q15: 'AO' })) {
    X.utils.sheet_add_aoa(back, [[value]], { origin: address });
  }
  X.utils.sheet_add_aoa(front, [['Name:']], { origin: 'N14' });
  X.utils.sheet_add_aoa(front, [['STEM']], { origin: 'P22' });
  X.utils.sheet_add_aoa(front, [['June'], [20], [19], [1]], { origin: 'B4' });
  X.utils.book_append_sheet(singleCard, front, 'CARD FRONT');
  X.utils.book_append_sheet(singleCard, back, 'CARD BACK');
  assert.throws(() => E.parse(X, singleCard, { ...cfg, schoolId: 'nds' }), /no sheet named "Students"/);
  assert.throws(() => E.parse(X, singleCard, { ...cfg, schoolId: 'ndp' }), /no sheet named "Students"/);
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  const singleCardBytes = X.write(singleCard, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY UPI CARD.xlsx', arrayBuffer: async () => singleCardBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g12');
  assert.doesNotMatch(get('cards').innerHTML, /<b>Strand:<\/b>/);
  assert.match(get('cards').innerHTML, /<b>Track\/Strand:<\/b><span>STEM<\/span>/);
  assert.doesNotMatch(get('cards').innerHTML, /<b>Curriculum:<\/b>/);
  assert.match(get('selFormat').innerHTML, /<option value="terms-g12">3 Semester - G12 \(Upi Only\)<\/option>/);
  assert.match(get('status').textContent, /blank card template/);
  assert.match(get('selStudent').innerHTML, /Blank card/);
  get('selCardView').value = 'whole';
  get('selCardView').onchange();
  const frontRecords = () => get('cards').innerHTML.match(/<div class="col front-records[^>]*>[\s\S]+?(?=<div class="col front-cover">)/)[0];
  const upiRecords = frontRecords();
  assert.match(upiRecords, /No\. of Days<br>Absent<\/th><td>1<\/td><td class="c">1<\/td>/);
  assert.match(upiRecords, /1st Term.*2nd Term.*3rd Term.*Eligible for Admission to Grade:/);
  assert.doesNotMatch(upiRecords, /Quarter|Mass<br>Attendance/);
  const upiBack = get('cards').innerHTML.split('page back upi-term-back')[1];
  assert.match(upiBack, /TERM 1.*Subject One.*>85<.*>Passed<.*>86<.*TERM 2.*Subject Two.*>90<.*>91<.*TERM 3.*Subject Three.*>92<.*>93</);
  assert.match(upiBack, /Observed Values.*AO - Always Observed.*Core Values.*Test behavior statement.*>AO<.*Descriptors.*Advancing.*Emerging/);
  get('selCardView').value = 't2';
  get('selCardView').onchange();
  get('btnPrint').onclick();
  const upiTermRecords = frontRecords();
  assert.match(get('cards').innerHTML, /term-2-values-only.*upi-term-1.*Subject One<\/td><td class="c upi-term-value"><\/td>.*upi-term-2.*Subject Two.*>90<.*upi-term-3.*Subject Three<\/td><td class="c upi-term-value"><\/td>/);
  get('selFormat').value = 'terms-g11';
  get('selFormat').change();
  assert.match(get('cards').innerHTML, /3 Semester - G12 \(Upi Only\)/);
  assert.doesNotMatch(get('cards').innerHTML, /Return to Loaded Cards/);
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY UPI CARD.xlsx', arrayBuffer: async () => singleCardBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g12');
  assert.equal(get('btnPrint').disabled, false);

  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY G11.xlsx', arrayBuffer: async () => bytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g11');
  assert.match(get('cards').innerHTML, /<b>Curriculum:<\/b><span>K to 12<\/span>/);
  assert.equal(frontRecords(), upiTermRecords);
  get('selCardView').value = 'whole';
  get('selCardView').onchange();
  assert.equal(frontRecords(), upiRecords);
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY UPI CARD.xlsx', arrayBuffer: async () => singleCardBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'terms-g12');

  get('btnChangeSchool').onclick();
  assert.equal(get('schoolLanding').hidden, false);
  assert.doesNotMatch(get('selFormat').innerHTML, /value="terms-g12"/);
  assert.notEqual(get('selFormat').value, 'terms-g12');

  const grade12 = structuredClone(wb);
  grade12.Sheets.Students.H4.v = 'GRADE 12';
  const grade12Bytes = X.write({ ...grade12, SheetNames: Object.keys(grade12.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
  for (const choose of ['chooseNdupi', 'chooseNdp', 'chooseNds']) {
    get('btnChangeSchool').onclick();
    get(choose).onclick();
    await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY G12 TERMS.xlsx', arrayBuffer: async () => grade12Bytes }], value: '' } });
    assert.equal(get('cards').innerHTML.includes('upi-term-back'), choose === 'chooseNdupi');
    assert.equal(get('selFormat').value, choose === 'chooseNdupi' ? 'terms-g12' : 'terms-g11');
    assert.equal(get('selFormat').innerHTML.includes('Upi Only'), choose === 'chooseNdupi');
  }

  const upiSemesters = base();
  const semesterSheet = (subjects, marks) => sheet([
    [null, null, null, null, ...subjects],
    [null, 'NO.', 'LRN NO.', 'STUDENT NAME', ...subjects.map(() => '1ST')],
    [null, 1, 'OTHER-ID', 'TEST ONLY', ...subjects.map(() => 55)],
    [null, 2, 'TEST-1', 'TEST ONLY', ...marks]
  ]);
  upiSemesters.Sheets['1st Sem'] = semesterSheet(['First Subject', 'Remove Me', 'Homeroom (HGP)', 'Conduct'], [90, 80, 100, 100]);
  upiSemesters.Sheets['2nd Sem'] = semesterSheet(['Second Subject', 'Average'], [77, 81]);
  upiSemesters.Sheets['3rd Sem'] = semesterSheet(['Third Subject'], [0]);
  X.utils.sheet_add_aoa(upiSemesters.Sheets.Students, [['Track/Strand'], ['Academic - HUMSS']], { origin: 'G3' });
  assert.equal(E.parse(X, upiSemesters, { ...cfg, schoolId: 'ndp' }).mode, 'quarters');
  assert.equal(E.parse(X, upiSemesters, { ...cfg, schoolId: 'nds' }).mode, 'quarters');
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  const openUpiSemesters = async () => {
    const data = X.write({ ...upiSemesters, SheetNames: Object.keys(upiSemesters.Sheets) }, { type: 'buffer', bookType: 'xlsx' });
    await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY SEMESTERS.xlsx', arrayBuffer: async () => data }], value: '' } });
  };
  const tableFor = term => get('cards').innerHTML.match(new RegExp('<table class="upi-term-table upi-term-' + term + '">.*?</table>'))[0];
  await openUpiSemesters();
  assert.equal(get('selFormat').value, 'terms-g12');
  assert.match(get('cards').innerHTML, /<b>Track\/Strand:<\/b><span>Academic - HUMSS<\/span>/);
  assert.match(tableFor(1), /First Subject.*>90<.*Remove Me.*>80<.*Homeroom \(HGP\).*Conduct/);
  assert.match(tableFor(2), /Second Subject.*>77</);
  const termAverage = term => tableFor(term).match(/<th scope="row">Average for the Term<\/th><td[^>]+>([^<]*)<\/td>/)[1];
  const overallAverage = () => tableFor(3).match(/General Average for All Terms<\/th><td[^>]+>([^<]*)<\/td>/)[1];
  assert.deepEqual([1, 2, 3].map(termAverage), ['', '', '']);
  assert.equal(overallAverage(), '');
  assert.match(get('status').textContent, /Gen Average sheet.*Reload/);
  const staleUpiWorkbook = cache.get('workbook:ndupi');
  assert.match(tableFor(3), /Third Subject<\/td><td class="c upi-term-value"><\/td>/);

  upiSemesters.Sheets['Gen Average'] = sheet([
    [null, null, null, null, 'General Average'],
    [null, 'NO.', 'LRN NO.', 'STUDENT NAME', '2ND', '1ST', 'Overall', '3RD'],
    [null, 1, 'OTHER-ID', 'TEST ONLY', 58, 59, 60, 61],
    [null, 2, 'TEST-1', 'TEST ONLY', 82.5, 91.25, 99.2, null]
  ]);
  upiSemesters.Sheets['Gen Average'].E4.z = '0.00';
  upiSemesters.Sheets['Gen Average'].F4.z = '0.00';
  upiSemesters.Sheets['Gen Average'].G4.z = '0.00';
  upiSemesters.Sheets['1st Sem'] = semesterSheet(['First Subject', 'Homeroom (HGP)', 'Conduct', null, 'New Subject'], [90, 100, 100, null, 96]);
  upiSemesters.Sheets['2nd Sem'] = semesterSheet(['Renamed Second Subject'], [82]);
  upiSemesters.Sheets['3rd Sem'] = semesterSheet([], []);
  await openUpiSemesters();
  assert.doesNotMatch(get('cards').innerHTML, /Remove Me|Third Subject/);
  assert.match(tableFor(1), /New Subject.*>96</);
  assert.match(tableFor(2), /Renamed Second Subject.*>82</);
  assert.match(tableFor(3), /<tbody><\/tbody>/);
  assert.deepEqual([1, 2, 3].map(termAverage), ['91.25', '82.50', '']);
  assert.equal(overallAverage(), '99.20');
  get('selCardView').value = 't2';
  get('selCardView').onchange();
  assert.deepEqual([1, 2, 3].map(termAverage), ['', '82.50', '']);
  assert.equal(overallAverage(), '');
  get('selCardView').value = 't3';
  get('selCardView').onchange();
  assert.equal(overallAverage(), '99.20');
  const latestUpiWorkbook = cache.get('workbook:ndupi');
  cache.set('workbook:ndupi', staleUpiWorkbook);
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  await new Promise(resolve => setImmediate(resolve));
  assert.match(get('status').textContent, /Gen Average sheet.*Reload/);
  assert.deepEqual([1, 2, 3].map(termAverage), ['', '', '']);

  const savedHandle = {
    queryPermission: async () => 'granted',
    getFile: async () => ({ name: latestUpiWorkbook.name, arrayBuffer: async () => latestUpiWorkbook.buffer })
  };
  cache.set('workbook:ndupi', { ...staleUpiWorkbook, handle: savedHandle });
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  await new Promise(resolve => setImmediate(resolve));
  get('selCardView').value = 'whole';
  get('selCardView').onchange();
  assert.match(get('status').textContent, /^Loaded/);
  assert.deepEqual([1, 2, 3].map(termAverage), ['91.25', '82.50', '']);

  const staleHandle = {
    queryPermission: async () => 'granted',
    getFile: async () => ({ name: staleUpiWorkbook.name, arrayBuffer: async () => staleUpiWorkbook.buffer })
  };
  cache.set('workbook:ndupi', { ...staleUpiWorkbook, handle: staleHandle });
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  await new Promise(resolve => setImmediate(resolve));
  assert.match(get('status').textContent, /Gen Average sheet.*Click Reload/);
  let pickerOpens = 0;
  browser.showOpenFilePicker = async () => { pickerOpens++; return [savedHandle]; };
  await get('btnReload').onclick();
  delete browser.showOpenFilePicker;
  assert.equal(pickerOpens, 1);
  assert.deepEqual([1, 2, 3].map(termAverage), ['91.25', '82.50', '']);
  assert.equal(overallAverage(), '99.20');

  const makeSf10Sheet = (range, cells) => ({
    '!ref': range, ...Object.fromEntries(Object.entries(cells).map(([address, value]) => [
      address, { t: typeof value === 'number' ? 'n' : 's', v: value }
    ]))
  });
  const sf10 = { SheetNames: ['Front', 'Back'], Sheets: {
    Front: makeSf10Sheet('B2:R68', {
      B6: 'for Junior High School (SF10-JHS)', C9: 'Test Learner', L9: 'Year: 2009', O12: '000000123456',
      M17: 'Grade 7', F18: 'NOTRE DAME OF UPI, INC.', P18: 2024, Q18: '-', R18: 2025,
      B22: 'Filipino', F22: 82, H22: 83, J22: 84, L22: 85, N22: 84, P22: 'Passed',
      R36: 84, D38: '21 : 20', P38: 200, M43: 'Grade 8'
    }),
    Back: makeSf10Sheet('B2:AE70', {
      M4: 'Grade  9', M32: 'Grade  10', B36: 'English', F36: 91, L69: 'Test Registrar', Y65: 'Test Principal'
    })
  } };
  assert.throws(() => E.parse(X, sf10, { ...cfg, schoolId: 'nds' }), /no sheet named "Students"/);
  const sf10Bytes = X.write(sf10, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY SF-10.xlsx', arrayBuffer: async () => sf10Bytes }], value: '' } });
  assert.equal(get('selFormat').value, 'sf10');
  assert.equal(get('cardViewField').hidden, true);
  assert.equal(get('secondarySignatoryLabel').textContent, 'Registrar');
  assert.equal(get('adviserName').placeholder, 'Enter registrar name');
  assert.equal(get('adviserName').value, 'Test Registrar');
  const [sf10Front, sf10Back] = get('cards').innerHTML.split('class="page sf10-page sf10-back"');
  assert.match(sf10Front, /Test Learner.*2009.*000000123456.*Grade 7.*2024 - 2025.*Filipino.*82.*83.*84.*85.*84.*Passed.*General Average :<\/th><td class="sf10-ruled"><span>84<\/span>.*>21<.*>20<.*>200<.*Grade 8/);
  assert.match(sf10Front, /SF 10-JHS.*assets\/deped\.png.*assets\/ndupi\.png/);
  assert.match(sf10Back, /Test Learner.*Grade 9.*Grade 10.*English.*>91<.*Test Registrar.*Test Principal/);
  const previousPrints = printed;
  get('btnPrint').onclick();
  get('btnPrintAll').onclick();
  assert.equal(printed, previousPrints + 2);
  get('btnSignatories').onclick();
  get('adviserName').value = 'Edited SF-10 Registrar';
  get('adviserName').oninput();
  assert.match(get('cards').innerHTML, /<b>Registrar<\/b><span>Edited SF-10 Registrar<\/span>/);
  get('btnCloseSignatories').onclick();
  assert.equal(JSON.parse(names.get('ecard:signatories:ndupi')).registrar, 'Edited SF-10 Registrar');

  const revisedSf10 = { SheetNames: ['Front', 'Back'], Sheets: {
    Front: makeSf10Sheet('B2:Y64', {
      B6: 'for Junior High School (SF10-JHS)', C8: 'Revised Learner', P8: 'Year: 2010', U11: '000000123457',
      V16: 'Grade 7', V41: 'Grade 8', B21: 'Filipino', G21: 81, J21: 82, M21: 83, P21: 84, S21: 83, V21: 'Passed',
      D37: 19, E37: 21, V37: 40
    }),
    Back: makeSf10Sheet('B2:Y64', {
      V4: 'Grade 9', V29: 'Grade 10', B34: 'English', G34: 89, J34: 90, M34: 91, P34: 90, V34: 'Passed',
      M55: 'Test destination', M58: 'Last address line', M59: 'December 1', F61: 'Additional remarks', B63: 'Registrar Name', Q63: 'Principal Name'
    })
  } };
  const revised = E.parse(X, revisedSf10, { ...cfg, schoolId: 'ndupi' }).card;
  assert.equal(revised.student.name, 'Revised Learner');
  assert.deepEqual(revised.records[0].subjects[0].grades, ['81', '82', '83', '84', '83', 'Passed']);
  assert.deepEqual(revised.records[3].subjects[0].grades, ['89', '90', '91', '90', 'Passed']);
  assert.deepEqual(revised.records[0].days.slice(0, 2), ['19', '21']);
  assert.equal(revised.transfer.destination[3], 'Last address line');
  assert.equal(revised.transfer.additionalRemarks, 'Additional remarks');
  assert.equal(revised.principal, 'Principal Name');

  const currentSf10 = { Sheets: {
    Front: makeSf10Sheet('B2:Y65', {
      B5: 'for Junior High School (SF10-JHS)', C7: 'Current Learner', Q7: 2011, U10: '000000123458',
      I13: 6, U13: 89, V15: 'Grade 7', V16: '2024–2025', V41: 'Grade 8',
      B18: 'SUBJECTS', B20: 'Filipino', G20: 81, J20: 82, M20: 83, P20: 84, S20: 83, V20: 'Passed',
      B33: 'Average', G33: 81, J33: 82, M33: 83, P33: 84, P34: 'General Average :', V34: 83,
      B37: 'Total Days of School :',
      D63: 19, E63: 21, V63: 40, H65: 8
    }),
    Back: makeSf10Sheet('B2:Y66', {
      V4: 'Grade 9', V30: 'Grade 10', B33: 'SUBJECTS', B35: 'English', G35: 89, J35: 90, M35: 91, P35: 90, V35: 'Passed',
      P49: 'General Average :', B52: 'Total Days of School :', D57: 'A Copy Of This Record Was Sent To :',
      M57: 'Test destination', M61: 'December 1', F62: 'Test remarks', B65: 'Registrar Name', Q65: 'Principal Name'
    })
  } };
  const current = E.parse(X, currentSf10, { ...cfg, schoolId: 'ndupi' }).card;
  assert.deepEqual(current.student, { name: 'Current Learner', lrn: '000000123458' });
  assert.equal(current.personal.birthYear, '2011');
  assert.equal(current.personal.elementaryYears, '6');
  assert.equal(current.personal.elementaryAverage, '89');
  assert.equal(current.records[0].schoolYear, '2024–2025');
  assert.deepEqual(current.records[0].subjects[0].grades, ['81', '82', '83', '84', '83', 'Passed']);
  assert.deepEqual(current.records[0].subjects.map(subject => subject.name), ['Filipino']);
  assert.deepEqual(current.records[0].averages, ['81', '82', '83', '84']);
  assert.equal(current.records[0].generalAverage, '83');
  assert.deepEqual(current.records[1].days.slice(0, 2), ['19', '21']);
  assert.equal(current.records[1].years, '8');
  assert.deepEqual(current.records[3].subjects[0].grades, ['89', '90', '91', '90', 'Passed']);
  assert.equal(current.transfer.destination[0], 'Test destination');
  assert.equal(current.transfer.date, 'December 1');
  assert.equal(current.transfer.remarks, 'Test remarks');
  assert.equal(current.transfer.registrar, 'Registrar Name');
  assert.equal(current.principal, 'Principal Name');

  const insertSf10Subject = (sheet, first, name) => {
    const cells = Object.fromEntries(Object.entries(sheet).flatMap(([address, cell]) => {
      const match = address.match(/^([A-Z]+)(\d+)$/);
      if (!match) return [];
      const row = Number(match[2]);
      return [[match[1] + (row >= first ? row + 1 : row), cell.v]];
    }));
    return makeSf10Sheet('B2:Y67', { ...cells, ['B' + first]: name, ['G' + first]: 92 });
  };
  const expanded = E.parse(X, { Sheets: {
    Front: insertSf10Subject(currentSf10.Sheets.Front, 20, 'Robotics'),
    Back: insertSf10Subject(currentSf10.Sheets.Back, 35, 'Media Studies')
  } }, { ...cfg, schoolId: 'ndupi' }).card;
  assert.deepEqual(expanded.records[0].subjects.map(subject => subject.name), ['Robotics', 'Filipino']);
  assert.deepEqual(expanded.records[1].days, current.records[1].days);
  assert.deepEqual(expanded.records[3].subjects.map(subject => subject.name), ['Media Studies', 'English']);
  assert.deepEqual(expanded.records[3].subjects[1].grades, current.records[3].subjects[0].grades);
  assert.deepEqual(expanded.transfer, current.transfer);
  assert.equal(expanded.principal, current.principal);

  const rosterHeaders = ['LRN NO.', 'NAME', 'DATE OF BIRTH', 'PLACE OF BIRTH', 'SEX', 'PARENTS/GUARDIAN',
    'OCCUPATION', 'ADDRESS', 'GRADE LEVEL', 'NAME OF SCHOOL', 'SCHOOL ID', 'SCHOOL ADDRESS',
    'NO. OF YEARS TO FINISH ELEMENTARY', 'AVERAGE'];
  const rosterBook = { Sheets: {
    Students: sheet([[], [null, ...rosterHeaders],
      [null, '100000000001', 'First Learner', 'November 12, 2014', 'Test Town', 'MALE', 'Guardian', 'Teacher',
        'Test Address', 7, 'Test Elementary', '01234', 'School Address', 6, 88],
      [null, '100000000002', 'Second Learner', 'January 1, 2013', null, 'FEMALE', null, null, null, 7]]),
    'G7 Grades': sheet([[], [null, 'LRN NO.', 'NAME', 'Filipino', null, null, 'Science', null, null, 'Average', null, null, 'General Average'],
      [null, null, null, 1, 2, 3, 1, 2, 3, 1, 2, 3],
      [null, 100000000002, 'Second Learner', 90, 92, 94],
      [null, 100000000001, 'Different name spelling', 80, 81, 84, 77, null, 79, 78, 79, 82, 80]]),
    'G7 Attendance': sheet([[], [null, 'LRN NO.', 'NAME', 'June', null, 'July', null, 'Total'],
      [null, null, null, 'Total Days of School', 'Total Days Present', 'Total Days of School', 'Total Days Present',
        'Total Days of School', 'Total Days Present', 'Total No. of Days in School to Date'],
      [null, 100000000001, 'First Learner', 21, 20, 19, 0, 40, 20, 40]]),
    'G10 Grades': sheet([[], [null, 'LRN NO.', 'NAME', 'Math'], [null, null, null, 1, 2, 3],
      [null, '100000000001', 'First Learner', 70, 71, 72]])
  } };
  rosterBook.SheetNames = Object.keys(rosterBook.Sheets);
  const rosterBytes = X.write(rosterBook, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY SF-10 ROSTER.xlsx', arrayBuffer: async () => rosterBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'sf10');
  assert.match(get('status').textContent, /2 learner records/);
  assert.equal(get('adviserName').value, 'Edited SF-10 Registrar');
  assert.match(get('selStudent').innerHTML, /First Learner.*Second Learner/);
  const firstHtml = get('cards').innerHTML;
  assert.match(firstHtml, /First Learner.*2014.*November.*100000000001.*Test Elementary.*01234/);
  const cellsFor = (html, label) => Array.from(html.match(new RegExp(label + '</th>(.*?)</tr>'))[1]
    .matchAll(/<td class="sf10-ruled"><span>(.*?)<\/span><\/td>/g), match => match[1]);
  assert.deepEqual(cellsFor(firstHtml, 'Filipino'), ['80', '81', '84', '', '82', 'PASSED']);
  assert.deepEqual(cellsFor(firstHtml, 'Science'), ['77', '', '79', '', '', '']);
  assert.doesNotMatch(firstHtml, /TLE\/Computer|Homeroom/);
  assert.deepEqual(cellsFor(firstHtml, 'Average'), ['78', '79', '82', '', '']);
  assert.match(firstHtml, /<td><\/td><\/tr><tr><td colspan="4"><\/td><th scope="row" class="sf10-general-average" colspan="2">General Average :<\/th><td class="sf10-ruled"><span>80<\/span>/);
  assert.match(firstHtml, />Jun<.*>July<.*>21<.*>19<.*>20<.*>0<.*Total no. of days in school to date<\/b><span>40/);
  const gradeTen = firstHtml.split('aria-label="Grade 10"')[1];
  assert.deepEqual(cellsFor(gradeTen, 'Math'), ['70', '71', '72', '71', 'FAILED']);
  assert.deepEqual(cellsFor(gradeTen, 'Average'), ['', '', '', '']);
  assert.match(gradeTen, /<td colspan="4"><\/td><th scope="row" class="sf10-general-average" colspan="1">General Average :<\/th><td class="sf10-ruled"><span><\/span>/);
  assert.doesNotMatch(gradeTen, /scope="col">4</);
  assert.doesNotMatch(firstHtml, /Observed Values|Core Values/);
  get('selStudent').value = '1';
  get('selStudent').onchange();
  assert.match(get('cards').innerHTML, /Second Learner.*Filipino.*>90<.*>94<.*>92<.*PASSED/);
  assert.doesNotMatch(get('cards').innerHTML, /First Learner|>21</);
  get('btnPrintAll').onclick();
  assert.equal((get('cards').innerHTML.match(/aria-label="SF-10 front"/g) || []).length, 2);
  assert.equal((get('cards').innerHTML.match(/<b>Registrar<\/b><span>Edited SF-10 Registrar<\/span>/g) || []).length, 2);

  rosterBook.Sheets['G7 Grades'] = sheet([[],
    [null, 'LRN NO.', 'NAME', 'Earth Science', null, null, 'Robotics', null, null, 'Filipino'],
    [null, null, null, 1, 2, 3, 1, 2, 3, 1, 2, 3],
    [null, 100000000001, 'First Learner', 76, 77, 78, 90, 91, 92, 80, 81, 84]]);
  const updatedRosterBytes = X.write(rosterBook, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY UPDATED ROSTER.xlsx', arrayBuffer: async () => updatedRosterBytes }], value: '' } });
  get('selStudent').value = '0';
  get('selStudent').onchange();
  const updatedHtml = get('cards').innerHTML;
  assert.match(updatedHtml, /Earth Science.*Robotics.*Filipino/);
  assert.deepEqual(cellsFor(updatedHtml, 'Robotics'), ['90', '91', '92', '', '91', 'PASSED']);

  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY G11.xlsx', arrayBuffer: async () => bytes }], value: '' } });
  assert.equal(get('secondarySignatoryLabel').textContent, 'Class Adviser');
  assert.equal(get('adviserName').value, 'TEST ONLY ADVISER');
  get('adviserName').value = 'Edited SF-9 Adviser';
  get('adviserName').oninput();
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY SF-10.xlsx', arrayBuffer: async () => sf10Bytes }], value: '' } });
  assert.equal(get('adviserName').value, 'Edited SF-10 Registrar');
  get('adviserName').value = '';
  get('adviserName').oninput();
  assert.match(get('cards').innerHTML, /<b>Registrar<\/b><span><\/span>/);
  assert.equal(JSON.parse(names.get('ecard:signatories:ndupi')).adviser, 'Edited SF-9 Adviser');
  get('btnChangeSchool').onclick();
  get('chooseNdupi').onclick();
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(get('secondarySignatoryLabel').textContent, 'Registrar');
  assert.equal(get('adviserName').value, '');
  assert.match(get('cards').innerHTML, /<b>Registrar<\/b><span><\/span>/);

  get('btnChangeSchool').onclick();
  get('chooseNdp').onclick();
  assert.doesNotMatch(get('selFormat').innerHTML, /value="sf10"/);
  assert.match(get('selFormat').innerHTML, /value="elementary"/);
  const elementaryBook = { Sheets: {
    Students: sheet([[], [], [null, 'LRN NO.', 'STUDENT NAME', 'BIRTHDATE', 'GENDER', 'SCHOOL YEAR', 'CURRICULUM', 'GRADE LEVEL', 'SECTION'],
      [null, '012345678901', 'Elementary Learner', '09/11/2018', 'FEMALE', '2026-2027', null, 2, 'Test Section'],
      [null, '012345678902', 'Older Learner', null, null, null, null, 6, 'Other Section']]),
    GRADES: sheet([[], [null, null, null, 'English', null, null, null, 'Conduct', null, null, null, 'Reading', null, null, null, 'General Average'],
      [null, 'LRN NO.', 'STUDENT NAME', 1, 2, 3, 'FG', 1, 2, 3, 'FG', 1, 2, 3, 'FG'],
      [null, '012345678902', 'Elementary Learner', 92, 93, 94, 93],
      [null, '012345678901', 'Alternate Name', 86, null, 80, 83, null, 88, null, null, null, null, null, null, 83.25]]),
    Attendance: sheet([[], [null, null, null, 'JUNE', null, null, 'OCTOBER', null, null, 'TOTAL'],
      [null, 'LRN NO.', 'STUDENT NAME', 'Class Days', 'Days Present', 'Days Absent', 'Class Days', 'Days Present', 'Days Absent'],
      [null, '012345678901', 'Alternate Name', 18, 18, 0, 20, 18, 2, 40]]),
    'Front Card': sheet([[], [], [null, 'NOTRE DAME OF PARANG, INC.'], [], [], [null, 'ELEMENTARY DEPARTMENT'], [], [], [null, 'School Year 2025-2026']]),
    'Back Card': sheet([[], [null, 'ATTENDANCE RECORD']])
  } };
  elementaryBook.SheetNames = Object.keys(elementaryBook.Sheets);
  elementaryBook.Sheets.GRADES.P5.z = '0.00';
  elementaryBook.Sheets['Back Card'].B40 = { t: 's', v: 'Elementary School Head' };
  elementaryBook.Sheets['Back Card'].I40 = { t: 's', v: 'Elementary Adviser' };
  elementaryBook.Sheets['Back Card']['!ref'] = 'B2:I40';
  const elementaryCfg = { ...cfg, schoolId: 'ndp' };
  const elementary = E.parse(X, elementaryBook, elementaryCfg);
  const elementaryCard = E.buildCard(elementary, elementary.students[0], elementaryCfg);
  assert.equal(elementary.mode, 'elementary');
  assert.deepEqual(elementaryCard.subjects[0], { name: 'English', terms: ['86', '', '80'], final: '83', remark: 'PASSED' });
  assert.equal(elementaryCard.subjects[1].final, '');
  assert.equal(elementaryCard.generalAverage, '83.25');
  assert.deepEqual(elementaryCard.months[0], { name: 'Jun', days: 18, present: 18, absent: 0 });
  assert.deepEqual(elementaryCard.months[4], { name: 'Oct', days: 20, present: 18, absent: 2 });
  assert.deepEqual(elementaryCard.months.at(-1), { name: 'Total', days: 40, present: 36, absent: 2 });
  assert.equal(E.buildCard(elementary, elementary.students[1], elementaryCfg).schoolYear, '2025-2026');
  assert.throws(() => E.parse(X, elementaryBook, { ...cfg, schoolId: 'nds' }), /Select Notre Dame of Parang/);
  const elementaryBytes = X.write(elementaryBook, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY ELEMENTARY.xlsx', arrayBuffer: async () => elementaryBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'elementary');
  assert.equal(get('cardViewField').hidden, true);
  assert.match(get('cards').innerHTML, /Elementary front.*Elementary Learner.*012345678901.*English.*83\.25.*PERFORMANCE DESCRIPTORS.*Elementary back.*ATTENDANCE RECORD.*CERTIFICATE OF TRANSFER.*CANCELLATION OF ELIGIBILITY TO TRANSFER/);
  get('selStudent').value = '1';
  get('selStudent').onchange();
  assert.match(get('cards').innerHTML, /School Year 2025-2026.*Older Learner.*Other Section.*English.*>93</);
  const beforeElementaryPrint = printed;
  get('btnPrint').onclick();
  get('btnPrintAll').onclick();
  assert.equal(printed, beforeElementaryPrint + 2);
  const elementaryDataOnly = X.utils.book_new();
  for (const name of ['Students', 'Attendance', 'GRADES']) {
    const rows = X.utils.sheet_to_json(elementaryBook.Sheets[name], { header: 1, range: 0 });
    X.utils.book_append_sheet(elementaryDataOnly, sheet(rows.map(row => row.slice(1))), name);
  }
  const dataOnlyBytes = X.write(elementaryDataOnly, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY ELEMENTARY DATA.xlsx', arrayBuffer: async () => dataOnlyBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'elementary');
  assert.equal(get('btnPrint').disabled, false);
  get('selStudent').value = '0';
  get('selStudent').onchange();
  assert.match(get('cards').innerHTML, /Elementary front.*School Year 2026-2027.*Elementary Learner.*012345678901.*Test Section.*English.*83\.25.*Elementary back.*ATTENDANCE RECORD.*>36<.*CERTIFICATE OF TRANSFER/);
  elementaryDataOnly.Sheets.GRADES = sheet([[], [null, null, 'Conduct', null, null, null, 'English Language', null, null, null, null,
    'Robotics', null, null, null, 'General Average'],
    ['LRN NO.', 'STUDENT NAME', 1, 2, 3, 'FG', 1, null, 3, 2, 'Final Grade', 1, 2, 3, 'FG'],
    ['012345678901', 'Alternate Name', 90, 91, 92, 91, 86, null, 80, 82, 83, null, null, null, null, 87]]);
  const changedBytes = X.write(elementaryDataOnly, { type: 'buffer', bookType: 'xlsx' });
  let reloadPickerOpened = false;
  get('fileFallback').click = () => { reloadPickerOpened = true; };
  get('btnReload').onclick();
  assert.equal(reloadPickerOpened, true);
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY ELEMENTARY DATA.xlsx', arrayBuffer: async () => changedBytes }], value: '' } });
  const gradeBody = get('cards').innerHTML.match(/class="elementary-grades".*?<tbody>(.*?)<\/tbody>/)[1];
  assert.deepEqual(Array.from(gradeBody.matchAll(/<th scope="row">(.*?)<\/th>/g), match => match[1]), ['Conduct', 'English Language', 'Robotics']);
  assert.match(gradeBody, /English Language<\/th><td class="c">86<\/td><td class="c">82<\/td><td class="c">80<\/td><td class="c">83<\/td>/);

  const grade1Book = X.utils.book_new();
  X.utils.book_append_sheet(grade1Book, sheet([
    [], [null, null, null, null, null, null, null, null, null, null, 'AGE BEGINNING OF SY', null, null, 'AGE END OF SY'],
    [null, 'LRN NO.', 'STUDENT NAME', 'BIRTHDATE', 'GENDER', 'SCHOOL YEAR', 'CURICULUM', 'GRADE LEVEL', 'SECTION', 'TEACHER',
      'DATE', 'YEARS', 'MONTHS', 'DATE', 'YEARS', 'MONTHS'],
    [null, '100000000001', 'First Grade Learner', '06/20/2020', 'FEMALE', '2026-2027', null, 1, 'Test Section', 'Test Teacher',
      '06/19/2026', null, null, '04/20/2027', 6, 10],
    [null, '100000000002', 'Second Grade Learner', '08/14/2020', 'MALE', '2026-2027', null, 1, 'Test Section']
  ]), 'Students');
  X.utils.book_append_sheet(grade1Book, sheet([
    [null, null, null, 'TERM 1', null, null, 'TERM 2'],
    [null, null, null, 'SEPTEMBER', null, null, 'SEPTEMBER'],
    [null, 'LRN NO.', 'STUDENT NAME', 'Class Days', 'Days Present', 'Days Absent', 'Class Days', 'Days Present', 'Days Absent'],
    [null, '100000000001', 'Different Name', 8, 8, 0, 12, 11, 1]
  ]), 'Attendance');
  const rosterOnly = E.parse(X, grade1Book, elementaryCfg);
  assert.equal(rosterOnly.mode, 'grade1');
  const firstGrade = E.buildCard(rosterOnly, rosterOnly.students[0], elementaryCfg);
  assert.deepEqual(firstGrade.student.beginningAge, ['5', '11']);
  assert.deepEqual(firstGrade.student.endAge, ['6', '10']);
  assert.deepEqual(firstGrade.attendance.slice(3, 5), [{ days: 8, present: 8, absent: 0 }, { days: 12, present: 11, absent: 1 }]);
  assert.deepEqual(firstGrade.attendance.at(-1), { days: 20, present: 19, absent: 1 });
  const grade1Reference = X.utils.book_new();
  X.utils.book_append_sheet(grade1Reference, sheet([
    [], [null, null, null, null, null, null, null, null, 'AGE BEGINNING OF SY', null, null, 'AGE END OF SY'],
    [null, 'LRN NO.', 'STUDENT NAME', 'SCHOOL YEAR', 'CURICULUM', 'GRADE LEVEL', 'SECTION', 'TEACHER',
      'DATE', 'YEARS', 'MONTHS', 'DATE', 'YEARS', 'MONTHS'],
    [null, '100000000001', 'Reference Learner', '2026-2027', null, null, 'Reference Section', null,
      '09/10/2026', 6, 0, null, null, null]
  ]), 'Students');
  const referenceAttendance = structuredClone(grade1Book.Sheets.Attendance);
  delete referenceAttendance.G1;
  X.utils.book_append_sheet(grade1Reference, referenceAttendance, 'Attendance');
  const referenceModel = E.parse(X, grade1Reference, elementaryCfg);
  const referenceCard = E.buildCard(referenceModel, referenceModel.students[0], elementaryCfg);
  assert.deepEqual(referenceCard.student.beginningAge, ['6', '0']);
  assert.deepEqual(referenceCard.student.endAge, ['', '']);
  assert.deepEqual(referenceCard.attendance.slice(3, 5), firstGrade.attendance.slice(3, 5));
  const referenceBytes = X.write(grade1Reference, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY GRADE 1 DATA.xlsx', arrayBuffer: async () => referenceBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'grade1');
  assert.match(get('cards').innerHTML, /Reference Learner.*100000000001.*Reference Section.*ATTENDANCE RECORD/s);
  get('selFormat').value = 'pace-g1';
  get('selFormat').change();
  assert.equal((get('cards').innerHTML.match(/>Reference Learner</g) || []).length, 4);
  get('selFormat').value = 'grade1';
  get('selFormat').change();
  const grade1Front = X.utils.aoa_to_sheet([["LEARNER'S PROGRESS REPORT CARD"]], { origin: 'C8' });
  X.utils.sheet_add_aoa(grade1Front, [['First Grade Learner']], { origin: 'D11' });
  X.utils.sheet_add_aoa(grade1Front, [['100000000001']], { origin: 'O11' });
  X.utils.sheet_add_aoa(grade1Front, [['Sample progress note']], { origin: 'E19' });
  X.utils.book_append_sheet(grade1Book, grade1Front, 'FRONT CARD');
  const grade1Pace = X.utils.aoa_to_sheet([['PERFORMANCE AND COMPETENCY EVALUATION (PACE) FORM']], { origin: 'C1' });
  X.utils.sheet_add_aoa(grade1Pace, [['A']], { origin: 'G16' });
  X.utils.book_append_sheet(grade1Book, grade1Pace, 'PACE - GRADE 1');
  const layoutOnly = E.parse(X, { Sheets: { 'FRONT CARD': grade1Front, 'PACE - GRADE 1': grade1Pace } }, elementaryCfg);
  assert.equal(layoutOnly.students[0].name, '');
  assert.deepEqual(E.buildCard(layoutOnly, layoutOnly.students[0], elementaryCfg).paceEntries, {});
  const grade1Bytes = X.write(grade1Book, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY GRADE 1.xlsx', arrayBuffer: async () => grade1Bytes }], value: '' } });
  assert.equal(get('selFormat').value, 'grade1');
  assert.equal(get('cardViewField').hidden, true);
  const progressHtml = get('cards').innerHTML;
  assert.equal((progressHtml.match(/class="page grade1-page/g) || []).length, 1);
  assert.match(progressHtml, /First Grade Learner.*100000000001.*Test Teacher.*TERM 1.*Sample progress note.*TERM 3.*CANCELLATION OF ELIGIBILITY TO TRANSFER/s);
  get('selFormat').value = 'pace-g1';
  get('selFormat').change();
  assert.equal(get('btnPrint').disabled, false);
  assert.equal(get('cardViewField').hidden, true);
  const paceHtml = get('cards').innerHTML;
  assert.equal((paceHtml.match(/>First Grade Learner</g) || []).length, 4);
  assert.match(paceHtml, /READING AND LITERACY.*>A<.*LANGUAGE.*MATHEMATICS.*GOOD MANNERS AND RIGHT CONDUCT.*MAKABANSA/s);
  get('selStudent').value = '1';
  get('selStudent').onchange();
  assert.equal((get('cards').innerHTML.match(/>Second Grade Learner</g) || []).length, 4);
  assert.doesNotMatch(get('cards').innerHTML, />First Grade Learner<|>A</);
  get('selFormat').value = 'grade1';
  get('selFormat').change();
  assert.match(get('cards').innerHTML, /Second Grade Learner/);
  assert.doesNotMatch(get('cards').innerHTML, /Sample progress note/);
  get('selFormat').value = 'pace-g1';
  get('selFormat').change();
  const beforeGrade1Print = printed;
  get('btnPrintAll').onclick();
  assert.equal(printed, beforeGrade1Print + 1);
  assert.equal((get('cards').innerHTML.match(/class="page grade1-page/g) || []).length, 8);
  const revisedFront = X.utils.aoa_to_sheet([["LEARNER'S PROGRESS REPORT CARD", null]], { origin: 'C9' });
  X.utils.sheet_add_aoa(revisedFront, [['2027-2028']], { origin: 'L10' });
  X.utils.sheet_add_aoa(revisedFront, [['First Grade Learner']], { origin: 'D12' });
  X.utils.sheet_add_aoa(revisedFront, [['100000000001']], { origin: 'O12' });
  X.utils.sheet_add_aoa(revisedFront, [['Revised progress note']], { origin: 'E20' });
  X.utils.sheet_add_aoa(revisedFront, [[2]], { origin: 'O65' });
  X.utils.sheet_add_aoa(revisedFront, [['Revised School Head']], { origin: 'M72' });
  assert.equal(E.parse(X, { Sheets: { 'FRONT CARD': revisedFront } }, elementaryCfg).schoolYear, '2027-2028');
  grade1Book.Sheets['FRONT CARD'] = revisedFront;
  const revisedModel = E.parse(X, grade1Book, elementaryCfg);
  assert.deepEqual(E.buildCard(revisedModel, revisedModel.students[0], elementaryCfg).frontEntries, {
    E20: 'Revised progress note', O65: '2'
  });
  const revisedBytes = X.write(grade1Book, { type: 'buffer', bookType: 'xlsx' });
  await get('fileFallback').onchange({ target: { files: [{ name: 'TEST ONLY GRADE 1 REVISED.xlsx', arrayBuffer: async () => revisedBytes }], value: '' } });
  get('selFormat').value = 'grade1';
  get('selFormat').change();
  get('selStudent').value = '0';
  get('selStudent').onchange();
  assert.match(get('cards').innerHTML, /LEARNER&#39;S PROGRESS REPORT CARD.*Revised progress note.*Admitted to Grade:<\/div><div[^>]*>2<\/div>.*Revised School Head/s);
  assert.match(get('selFormat').innerHTML, /value="kindergarten">3 Semester Kindergarten<\/option>/);
  const kindergartenFront = X.utils.aoa_to_sheet([['KINDERGARTEN PERFORMANCE REPORT'], ['School Year 2027-2028']], { origin: 'B7' });
  const kinderLayout = E.parse(X, { Sheets: { FRONT: kindergartenFront } }, elementaryCfg);
  assert.equal(kinderLayout.mode, 'kindergarten');
  assert.equal(kinderLayout.students[0].name, '');
  assert.equal(kinderLayout.schoolYear, '2027-2028');
  const kindergartenModel = E.parse(X, grade1Reference, elementaryCfg, 'kindergarten');
  const kindergartenCard = E.buildCard(kindergartenModel, kindergartenModel.students[0], elementaryCfg);
  assert.equal(kindergartenCard.student.grade, 'Kindergarten');
  assert.deepEqual(kindergartenCard.student.beginningAge, ['6', '0']);
  assert.deepEqual(kindergartenCard.attendance.slice(3, 5), firstGrade.attendance.slice(3, 5));
  await get('fileFallback').onchange({ target: { files: [{ name: 'Kindergarten.xlsx', arrayBuffer: async () => referenceBytes }], value: '' } });
  assert.equal(get('selFormat').value, 'kindergarten');
  assert.equal(get('cardViewField').hidden, true);
  assert.equal((get('cards').innerHTML.match(/class="page kindergarten-page/g) || []).length, 2);
  assert.match(get('cards').innerHTML, /KINDERGARTEN PERFORMANCE REPORT.*Reference Learner.*100000000001.*Reference Section.*Sensory Perceptual and Motor Development.*Kindergarten back.*TEACHERS'S COMMENTS.*ATTENDANCE RECORD.*>19<.*CERTIFICATE OF TRANSFER/s);
  const beforeKindergartenPrint = printed;
  get('btnPrint').onclick();
  assert.equal(printed, beforeKindergartenPrint + 1);
  get('btnChangeSchool').onclick();
  get('chooseNds').onclick();
  assert.doesNotMatch(get('selFormat').innerHTML, /value="(?:elementary|grade1|pace-g1|kindergarten)"/);
  console.log('Notre Dame of Parang elementary roster, grades, attendance, card selection and printing passed.');
  console.log('School selection, branding, favicon, switching and workbook signatures passed.');
  console.log('App HTML, format selection, term views, print handlers and incompatible format checks passed (no visual browser check).');
})().catch(error => { console.error(error); process.exitCode = 1; });

// Excel number formats survive separately from numeric calculation values.
const formatted = base();
for (const name of ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL']) {
  formatted.Sheets[name] = sheet([[null, null, null, null, 'MAPEH', 'Music and Arts', 'PE and Health', 'Average'], [], [null, 1, 'TEST-1', 'TEST ONLY', 90, 90.5, 91, 90.50]]);
  formatted.Sheets[name].F3.z = '0.0';
  formatted.Sheets[name].H3.z = '0.00';
}
const fm = E.parse(X, formatted, cfg);
const fc = E.buildCard(fm, fm.students[0], cfg);
assert.equal(fc.terms.subjects[1].display[0], '90.5');
assert.equal(fc.terms.subjects[2].display[3], '91');
assert.equal(fc.terms.averageDisplay[3], '90.50');
for (const name of ['Music', 'Arts', 'PE', 'P.E.', 'Health', 'Music and Arts', 'PE and Health']) assert.ok(E.isComponent(name), name);
assert.ok(!E.isComponent('MAPEH'));
assert.ok(!E.isComponent('Mathematics'));

// Remarks follow rounded final ratings, but use unrounded averages in every format.
for (const [value, finalRemark, avgRemark] of [[74.4, 'FAILED', 'FAILED'], [74.5, 'PASSED', 'FAILED'], [74.99, 'PASSED', 'FAILED'], [75, 'PASSED', 'PASSED']]) {
  const boundary = base();
  for (const name of ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL']) {
    boundary.Sheets[name] = sheet([[null, null, null, null, 'Music and Arts', 'Average', 'Remarks'], [], [null, 1, 'TEST-1', 'TEST ONLY', value, value, 'INCORRECT SOURCE REMARK']]);
  }
  let m = E.parse(X, boundary, cfg), c = E.buildCard(m, m.students[0], cfg);
  assert.equal(c.terms.subjects[0].remark, finalRemark);
  assert.equal(c.terms.remark, avgRemark);
  for (const name of ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL']) delete boundary.Sheets[name];
  for (const name of ['Core_Subjects', 'Elective_Subjects', 'Other_Subjects']) {
    boundary.Sheets[name] = sheet([[null, null, null, null, name === 'Other_Subjects' ? 'Average' : 'Test Subject'], [], [null, 1, 'TEST-1', 'TEST ONLY', value, value, value]]);
  }
  m = E.parse(X, boundary, cfg); c = E.buildCard(m, m.students[0], cfg);
  assert.equal(c.terms.subjects[0].remark, finalRemark);
  assert.equal(c.terms.remark, avgRemark);
  for (const name of ['Core_Subjects', 'Elective_Subjects', 'Other_Subjects']) delete boundary.Sheets[name];
  for (const name of ['1st Sem', '2nd Sem']) {
    boundary.Sheets[name] = sheet([[null, null, null, null, null, null, 'Test Subject'], [], [null, 1, 'TEST-1', 'TEST ONLY', null, null, value, value]]);
  }
  m = E.parse(X, boundary, cfg); c = E.buildCard(m, m.students[0], cfg);
  assert.equal(c.sem1.groups[0].subjects[0].remark, finalRemark);
  assert.equal(c.sem1.remark, avgRemark);
}
console.log('Final-rating rounding and unrounded average pass boundaries passed for all formats.');

// Sarmiento final remarks use the source value, even when display rounds to 75.
for (const schoolId of ['nds', 'ndp', 'ndupi']) {
  const schoolCfg = { ...cfg, schoolId };
  for (const value of [74.49, 74.5, 74.99, 75]) {
    const book = base();
    for (const name of ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL']) {
      book.Sheets[name] = sheet([[null, null, null, null, 'Test Subject', 'Average'], [], [null, 1, 'TEST-1', 'TEST ONLY', value, value]]);
    }
    const m = E.parse(X, book, schoolCfg), c = E.buildCard(m, m.students[0], schoolCfg);
    assert.equal(c.terms.subjects[0].remark, (schoolId === 'nds' ? value : Math.round(value)) >= 75 ? 'PASSED' : 'FAILED');
    assert.equal(c.terms.remark, value >= 75 ? 'PASSED' : 'FAILED');
  }
}

const gaModel = E.parse(X, terms, cfg);
assert.equal(E.buildCard(gaModel, gaModel.students[0], cfg).terms.generalAverage, 81);
const incompleteTerms = structuredClone(terms);
delete incompleteTerms.Sheets['TERM 2'].F3;
const gaMissing = E.parse(X, incompleteTerms, cfg);
assert.equal(E.buildCard(gaMissing, gaMissing.students[0], cfg).terms.generalAverage, null);

// G11-G12 strand headers may shift Grade and Section one column to the right.
const strandBook = structuredClone(wb);
strandBook.Sheets.Students = sheet([['NO.', 'LRN NO.', 'STUDENT NAME', 'BIRTHDATE', 'GENDER', 'SCHOOL YEAR', 'CURRICULUM', 'STRAND', 'GRADE', 'SECTION'], [], [], [1, 'TEST-1', 'TEST ONLY', '09/11/2009', 'FEMALE', '2026-2027', 'K to 12', 'HUMSS', 'GRADE 11', 'TEST SECTION']]);
const strandModel = E.parse(X, strandBook, cfg);
assert.equal(strandModel.students[0].strand, 'HUMSS');
assert.equal(strandModel.students[0].grade, 'GRADE 11');
assert.equal(strandModel.students[0].section, 'TEST SECTION');
assert.equal(E.buildCard(strandModel, strandModel.students[0], cfg).student.strand, 'HUMSS');
