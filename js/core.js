/* Reads the Excel workbook and computes everything the card needs.
   No DOM in here, so it can be tested on its own. */
(function (root) {
  'use strict';

  const norm = s => (s == null ? '' : String(s)).replace(/\s+/g, ' ').trim();   // kills the trailing-space problem
  const key = s => norm(s).toUpperCase();
  const num = v => {
    if (v == null || v === '') return null;
    const n = typeof v === 'number' ? v : parseFloat(String(v).trim());
    return Number.isFinite(n) ? n : null;
  };
  const round2 = n => Math.round(n * 100) / 100;

  function sheetRows(XLSX, wb, name) {
    const ws = wb.Sheets[name];
    if (!ws) throw new Error('The Excel file has no sheet named "' + name + '".');
    const r = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    r.s = { r: 0, c: 0 };                       // absolute positions, row 1 = index 0
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, range: r, defval: null, raw: true, blankrows: true });
    rows.forEach((row, ri) => {
      row.display = row.map((value, ci) => {
        const cell = ws[XLSX.utils.encode_cell({ r: ri, c: ci })];
        return cell ? XLSX.utils.format_cell(cell) : '';
      });
    });
    return rows;
  }

  function parseDate(v) {
    if (v instanceof Date && !isNaN(v)) return v;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
    const m = norm(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return new Date(+m[3], +m[1] - 1, +m[2]);
    const textDate = norm(v).match(/^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})$/);
    if (!textDate) return null;
    const parsed = new Date(textDate[1] + ' ' + textDate[2] + ', ' + textDate[3]);
    return isNaN(parsed) ? null : parsed;
  }

  function readStudents(rows, mode, upi) {
    const out = [];
    const headerCol = pattern => {
      for (const row of rows.slice(0, 3)) {
        const col = row.findIndex(value => pattern.test(norm(value)));
        if (col >= 0) return col;
      }
      return -1;
    };
    let strandCol = mode === 'terms-g11' || upi ? headerCol(/^strand(?:\s|:|$)/i) : -1;
    if (upi && strandCol < 0) strandCol = headerCol(/^track(?:\s*[/&]\s*strand)?\s*:?$/i);
    const gradeCol = headerCol(/^grade(?:\s*(?:level|&|and|\/).*)?$/i);
    const sectionCol = headerCol(/^section$/i);
    for (let r = 3; r < rows.length; r++) {
      const row = rows[r] || [];
      const name = norm(row[2]);
      if (!name) continue;
      if (mode !== 'quarters') {
        out.push({ lrn: norm(row[1]), name, birth: parseDate(row[3]), sex: norm(row[4]),
          schoolYear: norm(row[5]), curriculum: norm(row[6]),
          grade: norm(row[gradeCol >= 0 ? gradeCol : strandCol === 7 ? 8 : 7]),
          section: norm(row[sectionCol >= 0 ? sectionCol : strandCol === 7 ? 9 : 8]),
          strand: strandCol >= 0 ? norm(row[strandCol]) : mode === 'terms-g11' ?
            norm(row.slice(7).find(value => /^(HUMSS|STEM|ABM|GAS|TVL|ICT|HE|SMAW|AFA|SPORTS|ARTS AND DESIGN)$/i.test(norm(value)))) : '' });
        continue;
      }
      out.push({
        lrn: norm(row[1]), name, birth: parseDate(row[4]) || parseDate(row[3]),
        sex: norm(row[5]), schoolYear: norm(row[6]), grade: norm(row[7]),
        section: norm(row[8]), curriculum: norm(row[9]), strand: norm(row[10])
      });
    }
    return out;
  }

  function indexRows(rows, startRow, nameCol, lrnCol) {
    const byName = new Map(), byLrn = new Map();
    for (let r = startRow; r < rows.length; r++) {
      const row = rows[r] || [];
      const n = key(row[nameCol]);
      if (n && !byName.has(n)) byName.set(n, row);
      const l = norm(row[lrnCol]);
      if (l && !byLrn.has(l)) byLrn.set(l, row);
    }
    return { byName, byLrn };
  }

  function readSem(rows) {
    const subjects = [];
    // New workbooks put the category above each subject; older ones put
    // the subject directly in the first row above the quarter headings.
    const grouped = norm((rows[1] || [])[6]) && !/^(1ST|2ND|3RD|4TH|Q[1-4])\b/i.test(norm(rows[1][6]));
    for (let c = 6; c < (rows[0] || []).length; c += 4) {
      const nm = norm((rows[grouped ? 1 : 0] || [])[c]);
      if (!nm) continue;
      subjects.push({ name: nm, col: c, group: grouped ? norm(rows[0][c]) : '' });
    }
    return Object.assign({ subjects }, indexRows(rows, 2, 3, 2));
  }

  function readTermValues(wb, cfg) {
    const card = wb.Sheets['CARD BACK'], values = [];
    if (card) for (let r = 1; r <= 69; r++) {
      const title = norm(card['H' + r] && card['H' + r].v);
      const match = title.match(/^([A-Z])\s*[-?]\s*(.+)$/i);
      const statement = norm(card['I' + r] && card['I' + r].v);
      if (match && statement) values.push({ code: match[1].toUpperCase(), name: match[2], statement });
    }
    return values.length === 9 ? values : cfg.values;
  }

  function attendanceTotals(months, fallback = {}) {
    const sum = key => {
      const counts = months.map(month => month[key]).filter(count => count != null);
      return counts.length ? counts.reduce((total, count) => total + count, 0) : (fallback[key] ?? null);
    };
    return { days: sum('days'), present: sum('present'), absent: sum('absent'), tardy: sum('tardy'), mass: sum('mass') };
  }

  function upiTermSubject(name, term, grade, remark = '') {
    const activeTerms = [0, 1, 2].map(i => i === term);
    return { name, activeTerms, grades: activeTerms.map(active => active ? grade : null),
      termRemarks: activeTerms.map(active => active ? remark : '') };
  }

  function readStudentTable(rows) {
    const identityRow = rows.findIndex(row => row.some(value => /^LRN\b/i.test(norm(value))) &&
      row.some(value => /^(?:STUDENT|LEARNER) NAME$/i.test(norm(value))));
    if (identityRow < 0) return null;
    const identity = rows[identityRow];
    const lrnCol = identity.findIndex(value => /^LRN\b/i.test(norm(value)));
    const nameCol = identity.findIndex(value => /^(?:STUDENT|LEARNER) NAME$/i.test(norm(value)));
    return { identityRow, lrnCol, nameCol, ...indexRows(rows, identityRow + 1, nameCol, lrnCol) };
  }

  function findStudentRowByLrn(table, student) {
    const nameMatch = table.byName.get(key(student.name));
    return table.byLrn.get(student.lrn) || ((!student.lrn || !norm(nameMatch?.[table.lrnCol])) ? nameMatch : null);
  }

  function readUpiSemester(rows, sheetName) {
    const table = readStudentTable(rows);
    if (!table || table.identityRow < 1) throw new Error('The Excel sheet "' + sheetName + '" needs subject headers above the LRN and Student Name row.');
    const headers = rows[table.identityRow - 1];
    const subjects = [];
    for (let col = Math.max(table.lrnCol, table.nameCol) + 1; col < headers.length; col++) {
      const name = norm(headers[col]);
      if (name && !/^(?:(?:gen(?:eral)?\s+)?average(?:\s+for\s+the\s+term)?|rank|(?:ga )?remarks)$/i.test(name)) subjects.push({ name, col });
    }
    return { ...table, subjects };
  }

  function readUpiAverages(rows) {
    const table = readStudentTable(rows);
    if (!table) return null;
    const headers = rows[table.identityRow];
    const columns = ['1ST', '2ND', '3RD'].map(term => headers.findIndex(value => key(value) === term));
    const overallColumn = headers.findIndex(value => key(value) === 'OVERALL');
    return { ...table, columns, overallColumn };
  }

  function buildUpiSemesters(model, student) {
    const subjects = model.upiSemesterSheets.flatMap((sheet, term) => {
      const row = findStudentRowByLrn(sheet, student);
      return sheet.subjects.map(({ name, col }) => {
        const grade = num(row?.[col]);
        return upiTermSubject(name, term, grade === 0 ? null : grade);
      });
    });
    const table = model.upiAverages;
    if (!table) return { subjects, averages: [null, null, null] };
    const row = findStudentRowByLrn(table, student);
    const averages = table.columns.map(col => num(row?.[col]));
    return { subjects, averages, averageDisplay: table.columns.map(col => norm(displayGrade(row, col))),
      generalAverage: num(row?.[table.overallColumn]), generalAverageDisplay: norm(displayGrade(row, table.overallColumn)) };
  }

  function readUpiCard(wb, cfg) {
    const front = wb.Sheets['CARD FRONT'], back = wb.Sheets['CARD BACK'];
    if (!front || !back || ![3, 30, 56].every((row, i) => key(back['A' + row]?.v) === 'TERM ' + (i + 1))) return null;
    const value = (sheet, address) => sheet[address]?.t === 'e' ? null : sheet[address]?.v;
    const text = (sheet, address) => norm(value(sheet, address));
    const grade = address => num(value(back, address));
    const termRows = [[5, 8, 10, 12, 14, 16, 18, 20, 22], [32, 34, 36, 38, 40, 42, 44, 46, 48], [58, 60, 62, 65, 67, 69, 71, 73]];
    const subjects = termRows.flatMap((rows, i) => rows.flatMap(row => {
      const name = text(back, 'A' + row);
      if (!name) return [];
      return [upiTermSubject(name, i, grade('H' + row), text(back, 'J' + row))];
    }));
    const averages = [24, 50, 75].map(row => grade('H' + row));
    const values = [15, 21, 27, 34, 40, 47, 53, 60, 66].map((row, i) => {
      const label = text(back, 'M' + row).match(/^([A-Z])\s*-\s*(.+)$/i);
      return { code: label?.[1] || cfg.values[i].code, name: label?.[2] || cfg.values[i].name,
        statement: text(back, 'N' + row) || cfg.values[i].statement, q: ['P', 'Q', 'R'].map(col => text(back, col + row)) };
    });
    const attendance = col => {
      const days = num(value(front, col + '5')), present = num(value(front, col + '6'));
      return { days, present, absent: days == null || present == null ? null : days - present, tardy: num(value(front, col + '7')) };
    };
    const months = Array.from('BCDEFGHIJK', col => ({ name: text(front, col + '4'), ...attendance(col) })).filter(month => month.name);
    const student = { name: text(front, 'O14'), sex: text(front, 'R16'), grade: text(front, 'O18') || 'Grade 12',
      section: text(front, 'R18'), schoolYear: text(front, 'P20'), strand: text(front, 'P22') };
    const card = { mode: 'terms-g11', upiCardBack: true, student, age: text(front, 'O16'), adviser: text(front, 'Q39'), principal: text(front, 'N44'),
      terms: { subjects, averages }, values, months, total: attendanceTotals(months, attendance('L')) };
    return { mode: card.mode, students: [student], adviser: card.adviser, principal: card.principal, card };
  }

  const sf10Grades = [7, 8, 9, 10];
  const sf10Months = ['JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC', 'JAN', 'FEB', 'MAR', 'APR', 'MAY'];
  const sf10Value = (row, col) => row?.[col] == null ? '' : norm(row.display[col] ?? row[col]);

  function readSf10Roster(XLSX, wb, cfg) {
    const names = new Map(Object.keys(wb.Sheets).map(name => [key(name), name]));
    if (!sf10Grades.some(grade => names.has('G' + grade + ' GRADES') || names.has('G' + grade + ' ATTENDANCE'))) return null;

    const table = name => {
      const rows = sheetRows(XLSX, wb, name);
      const header = rows.findIndex(row => row.some(value => /^LRN\b/i.test(norm(value))) &&
        row.some(value => /^(?:NAME|STUDENT NAME|LEARNER NAME)$/i.test(norm(value))));
      if (header < 0) throw new Error('The Excel sheet "' + name + '" needs LRN and Name headers.');
      const headers = rows[header];
      const lrnCol = headers.findIndex(value => /^LRN\b/i.test(norm(value)));
      const nameCol = headers.findIndex(value => /^(?:NAME|STUDENT NAME|LEARNER NAME)$/i.test(norm(value)));
      return { rows, header, headers, lrnCol, nameCol };
    };
    const roster = table(names.get(key(cfg.sheets.students)) || cfg.sheets.students);
    const studentField = (row, label) => sf10Value(row, roster.headers.findIndex(value => key(value) === label));
    const students = roster.rows.slice(roster.header + 1).flatMap(row => {
      const name = norm(row[roster.nameCol]);
      if (!name) return [];
      const field = label => studentField(row, label);
      const birthRaw = row[roster.headers.findIndex(value => key(value) === 'DATE OF BIRTH')];
      const birth = parseDate(birthRaw);
      const utc = typeof birthRaw === 'number';
      const personal = {
        birthYear: birth ? (utc ? birth.getUTCFullYear() : birth.getFullYear()) : '',
        birthMonth: birth ? birth.toLocaleDateString('en-US', { month: 'long', ...(utc && { timeZone: 'UTC' }) }) : '',
        birthDay: birth ? (utc ? birth.getUTCDate() : birth.getDate()) : '',
        birthplace: field('PLACE OF BIRTH'), sex: field('SEX'), guardian: field('PARENTS/GUARDIAN'),
        occupation: field('OCCUPATION'), address: field('ADDRESS'), elementary: field('NAME OF SCHOOL'),
        schoolId: field('SCHOOL ID'), schoolAddress: field('SCHOOL ADDRESS'),
        elementaryYears: field('NO. OF YEARS TO FINISH ELEMENTARY'), elementaryAverage: field('AVERAGE')
      };
      return [{ name, lrn: norm(row[roster.lrnCol]), personal, grade: field('GRADE LEVEL'), section: field('SECTION') }];
    });
    if (!students.length) throw new Error('The SF-10 Students sheet has no learner records.');

    const readGradeTable = (grade, kind) => {
      const name = names.get('G' + grade + ' ' + kind);
      if (!name) return null;
      const data = table(name);
      return { ...data, ...indexRows(data.rows, data.header + 2, data.nameCol, data.lrnCol) };
    };
    const sf10Tables = sf10Grades.map(grade => ({
      grade, grades: readGradeTable(grade, 'GRADES'), attendance: readGradeTable(grade, 'ATTENDANCE')
    }));
    return { mode: 'sf10', students, sf10Tables };
  }

  function buildSf10RosterCard(model, student, cfg) {
    const periods = [1, 2, 3];
    const records = model.sf10Tables.map(({ grade, grades, attendance }) => {
      const gradeRow = grades && findStudentRowByLrn(grades, student);
      const periodHeaders = grades?.rows[grades.header + 1] || [];
      const columns = (grades?.headers || []).flatMap((value, col) =>
        col > Math.max(grades.lrnCol, grades.nameCol) && norm(value) ? [{ name: norm(value), col }] : []);
      const marks = ({ col }, index) => {
        const end = columns[index + 1]?.col ?? periodHeaders.length;
        return periods.map(period => {
          const offset = periodHeaders.slice(col, end).findIndex(value => norm(value) === String(period));
          return offset < 0 ? -1 : col + offset;
        });
      };
      const subjects = [];
      let averages = periods.map(() => ''), generalAverage = '';
      columns.forEach((column, i) => {
        const label = key(column.name);
        if (label === 'GENERAL AVERAGE') {
          generalAverage = sf10Value(gradeRow, column.col);
          return;
        }
        const cols = marks(column, i);
        if (cols.every(col => col < 0)) return;
        const scores = cols.map(col => num(gradeRow?.[col]) || null);
        const display = cols.map((col, j) => scores[j] == null ? '' : sf10Value(gradeRow, col));
        if (label === 'AVERAGE') {
          averages = display;
          return;
        }
        const final = label !== 'RANK' && scores.every(score => score != null)
          ? Math.round(scores.reduce((sum, score) => sum + score, 0) / periods.length) : null;
        subjects.push({ name: column.name, grades: [...display, final, remark(final, cfg)] });
      });

      const attendanceRow = attendance && findStudentRowByLrn(attendance, student);
      const headers = attendance?.headers || [];
      const subheaders = attendance?.rows[attendance.header + 1] || [];
      const monthColumn = month => headers.findIndex(value => key(value).slice(0, 3) === month);
      const attendanceValues = offset => {
        const counts = sf10Months.map(month => {
          const col = monthColumn(month);
          return col < 0 ? '' : sf10Value(attendanceRow, col + offset);
        });
        const totalColumn = headers.findIndex(value => key(value) === 'TOTAL');
        const total = totalColumn < 0 ? '' : sf10Value(attendanceRow, totalColumn + offset);
        return [...counts, total];
      };
      const cumulativeDays = sf10Value(attendanceRow, subheaders.findIndex(value => /\bDAYS IN SCHOOL TO DATE\b/.test(key(value))));
      return {
        grade: 'Grade ' + grade, school: cfg.school.name.toUpperCase(), subjects, averages, generalAverage,
        days: attendanceValues(0), present: attendanceValues(1), cumulativeDays
      };
    });
    return { mode: model.mode, student, personal: student.personal, records, transfer: { destination: ['', '', ''] } };
  }

  function readSf10(wb) {
    const front = wb.Sheets.Front, back = wb.Sheets.Back;
    const title = /\bSF\s*-?\s*10\b/i;
    if (!front || !back || ![front.B5, front.B6].some(cell => title.test(norm(cell?.v)))) return null;
    const gradeRow = (sheet, column, grade) => {
      const label = new RegExp('^Grade\\s+' + grade + '$', 'i');
      const address = Object.keys(sheet).find(address => address.replace(/\d+$/, '') === column && label.test(norm(sheet[address]?.v)));
      return Number(address?.slice(column.length)) || 0;
    };
    const current = title.test(norm(front.B5?.v));
    const revised = current || gradeRow(front, 'V', 7) > 0;
    const defaultBlocks = current
      ? [[front, 15, 20, 34, 36], [front, 41, 46, 60, 62], [back, 4, 9, 23, 25], [back, 30, 35, 49, 51]]
      : revised
      ? [[front, 16, 21, 35, 36], [front, 41, 46, 60, 61], [back, 4, 9, 23, 24], [back, 29, 34, 48, 49]]
      : [[front, 17, 22, 36, 37], [front, 43, 47, 63, 65], [back, 4, 9, 25, 27], [back, 32, 36, 53, 55]];
    const gradeColumn = revised ? 'V' : 'M';
    const headers = defaultBlocks.map(([sheet], i) => gradeRow(sheet, gradeColumn, sf10Grades[i]));
    if (headers.some((row, i) => !row || (i % 2 === 1 && row <= headers[i - 1]))) return null;

    const saved = (sheet, address) => {
      const cell = sheet[address];
      if (cell?.v == null || cell.t === 'e') return '';
      return norm(cell.w ?? cell.v).replace(/^[:\s-]+$/, '');
    };
    const field = (sheet, address, label) => saved(sheet, address).replace(label, '').trim();
    const frontValue = address => saved(front, address);
    const revisedAddress = (col, row) => col + (current ? row - 1 : row);
    const revisedValue = (col, row) => frontValue(revisedAddress(col, row));
    const student = {
      name: (revised ? revisedValue('C', 8) : frontValue('C9')) || saved(back, revised ? 'C2' : 'D2'),
      lrn: revised ? revisedValue('U', 11) : frontValue('O12')
    };
    const personal = revised ? {
      birthYear: field(front, current ? 'O7' : 'P8', /^year\s*:\s*/i) || revisedValue('Q', 8),
      birthMonth: revisedValue('U', 8) || field(front, revisedAddress('S', 8), /^month\s*:\s*/i),
      birthDay: revisedValue('Y', 8) || field(front, revisedAddress('X', 8), /^day\s*:\s*/i),
      birthplace: revisedValue('D', 9), sex: revisedValue('U', 9),
      guardian: revisedValue('D', 10), occupation: revisedValue('U', 10),
      address: revisedValue('D', 11), elementary: revisedValue('F', 12),
      schoolId: revisedValue('U', 12), schoolAddress: revisedValue('D', 13),
      elementaryYears: revisedValue(current ? 'I' : 'J', 14), elementaryAverage: revisedValue(current ? 'U' : 'V', 14)
    } : {
      birthYear: field(front, 'L9', /^year\s*:\s*/i),
      birthMonth: frontValue('O9') || field(front, 'N9', /^month\s*:\s*/i),
      birthDay: frontValue('S9') || field(front, 'R9', /^day\s*:\s*/i),
      birthplace: frontValue('D10'), sex: frontValue('O10'),
      guardian: frontValue('D11'), occupation: frontValue('O11'),
      address: frontValue('D12'), elementary: frontValue('E13'),
      schoolId: frontValue('O13'), schoolAddress: frontValue('D14'),
      elementaryYears: frontValue('H15'), elementaryAverage: frontValue('P15')
    };
    const findRow = (first, end, matches) => {
      for (let row = first; row < end; row++) {
        if (matches(row)) return row;
      }
      return 0;
    };
    const sheetEnd = sheet => Number(sheet['!ref']?.match(/\d+$/)?.[0] || 0) + 1;
    const blocks = defaultBlocks.map(([sheet, defaultHeader, defaultFirst, defaultLast, defaultAttendance], i) => {
      const header = headers[i];
      const end = i % 2 === 0 ? headers[i + 1] : sheetEnd(sheet);
      const shift = header - defaultHeader;
      const subjectHeader = findRow(header + 1, end, row => /^subjects\s*:?$/i.test(saved(sheet, 'B' + row)));
      const attendanceDays = findRow(header + 1, end, row => /^total days of school\s*:?$/i.test(saved(sheet, 'B' + row)));
      const attendance = attendanceDays ? attendanceDays - 1 : defaultAttendance + shift;
      const summary = findRow(header + 1, attendance, row =>
        /^general average\s*:?$/i.test(saved(sheet, (revised ? 'P' : 'N') + row)));
      return { sheet, header, first: subjectHeader ? subjectHeader + 1 : defaultFirst + shift,
        last: summary || defaultLast + shift, attendance };
    });
    const records = blocks.map(({ sheet, header, first, last, attendance }, i) => {
      const read = address => saved(sheet, address);
      const rowValues = (row, cols) => Array.from(cols, col => read(col + row));
      const gradeCols = revised ? (i === 3 ? 'GJMPV' : 'GJMPSV') : 'FHJLNP';
      const months = revised ? 'DEGHJKMNPQSTV' : 'DFHJLNP';
      const averageRow = findRow(first, last, row => /^average\s*:?$/i.test(read('B' + row))) || last;
      const averageCols = revised ? (averageRow < last && i !== 3 ? 'GJMP' : 'GJM') : 'FHJL';
      const subjects = [];
      for (let row = first; row < averageRow; row++) {
        const name = read('B' + row);
        if (name) subjects.push({ name, grades: rowValues(row, gradeCols) });
      }
      const schoolYear = rowValues(header + 1, current ? 'V' : revised ? 'VWX' : 'PQR').filter(Boolean).join(' - ');
      const averageValue = read((revised ? 'V' : 'R') + last);
      const hasAverageRemark = revised && /^(?:passed|failed)$/i.test(averageValue);
      return {
        grade: 'Grade ' + sf10Grades[i], classification: read((revised ? 'D' : 'E') + header),
        school: read((revised ? 'G' : 'F') + (header + 1)), schoolYear,
        subjects, averages: rowValues(averageRow, averageCols),
        generalAverage: hasAverageRemark ? '' : averageValue, averageRemark: hasAverageRemark ? averageValue : '',
        days: rowValues(attendance + 1, months), present: rowValues(attendance + 2, months),
        years: read((current ? 'H' : revised ? 'G' : 'F') + (attendance + 3))
      };
    });
    const defaultTransfer = current ? 57 : revised ? 55 : 62;
    const transferRow = findRow(blocks[3].attendance + 4, sheetEnd(back), row =>
      /^a copy of this record was sent to\s*:?$/i.test(saved(back, 'D' + row))) ||
      defaultTransfer + blocks[3].attendance - defaultBlocks[3][4];
    const transfer = revised ? {
      destination: [0, 1, 2, 3].map(offset => saved(back, 'M' + (transferRow + offset))),
      date: saved(back, 'M' + (transferRow + 4)), remarks: saved(back, 'F' + (transferRow + 5)),
      additionalRemarks: saved(back, 'F' + (transferRow + 6)), registrar: saved(back, 'B' + (transferRow + 8))
    } : {
      destination: [0, 1, 2].map(offset =>
        Array.from('JKLMNOP', col => saved(back, col + (transferRow + offset))).filter(Boolean).join(' ')),
      date: saved(back, 'J' + (transferRow + 3)), remarks: saved(back, 'F' + (transferRow + 4)),
      registrar: saved(back, 'L' + (transferRow + 7))
    };
    const principal = saved(back, revised ? 'Q' + (transferRow + 8) : 'Y' + (transferRow + 3));
    const card = { mode: 'sf10', student, personal, records, transfer, principal };
    return { mode: card.mode, students: [student], principal, card };
  }

  const elementaryMonths = ['Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'Total'];
  const findSheetName = (wb, name) => Object.keys(wb.Sheets).find(sheet => key(sheet) === key(name)) || name;

  function readElementary(XLSX, wb, cfg) {
    const sheetName = name => findSheetName(wb, name);
    const front = wb.Sheets[sheetName('Front Card')];
    const back = wb.Sheets[sheetName('Back Card')];
    const hasCardLayout = key(front?.B6?.v) === 'ELEMENTARY DEPARTMENT' && key(back?.B2?.v) === 'ATTENDANCE RECORD';
    if (!hasCardLayout && !['Students', 'Grades', 'Attendance'].every(name => wb.Sheets[sheetName(name)])) return null;

    const table = name => {
      const rows = sheetRows(XLSX, wb, sheetName(name));
      const roster = readStudentTable(rows);
      if (!roster || roster.identityRow < 1) {
        if (hasCardLayout) throw new Error('The ' + name + ' sheet needs column headings above the LRN and Student Name row.');
        return null;
      }
      return { ...roster, groups: rows[roster.identityRow - 1], headers: rows[roster.identityRow] };
    };
    const grades = table('Grades');
    const attendance = table('Attendance');
    if (!grades || !attendance) return null;
    const groups = grades.groups.flatMap((value, col) => {
      if (col <= Math.max(grades.lrnCol, grades.nameCol) || !norm(value)) return [];
      return [{ name: norm(value), col }];
    });
    const averageCol = groups.find(group => key(group.name) === 'GENERAL AVERAGE')?.col ?? -1;
    const subjects = groups.flatMap(({ name, col }, i) => {
      if (col === averageCol) return [];
      const end = groups[i + 1]?.col ?? grades.headers.length;
      const headings = grades.headers.slice(col, end).map(value => key(value).replace(/^FINAL GRADE$/, 'FG'));
      const columns = ['1', '2', '3', 'FG'].map(label => {
        const offset = headings.indexOf(label);
        return offset < 0 ? -1 : col + offset;
      });
      return columns.some(column => column >= 0) ? [{ name, columns }] : [];
    });
    const months = elementaryMonths.map(name => ({ name, col: attendance.groups.findIndex(value => key(value).slice(0, 3) === key(name).slice(0, 3)) }));
    if (!hasCardLayout) {
      const hasTermGrades = averageCol >= 0 || subjects.some(({ columns }) => columns.every(col => col >= 0));
      const hasMonthlyAttendance = months.slice(0, -1).some(({ col }) => col >= 0 &&
        attendance.headers.slice(col, col + 3).map(key).join(' ') === 'CLASS DAYS DAYS PRESENT DAYS ABSENT');
      if (!hasTermGrades || !hasMonthlyAttendance) return null;
    }
    if (cfg.schoolId !== 'ndp') throw new Error('Select Notre Dame of Parang to open this elementary workbook.');

    const rows = sheetRows(XLSX, wb, sheetName('Students'));
    const roster = readStudentTable(rows);
    if (!roster) throw new Error('The Students sheet needs LRN and Student Name column headings.');
    const headers = rows[roster.identityRow].map(key);
    const birthCol = headers.indexOf('BIRTHDATE'), sexCol = headers.indexOf('GENDER');
    const yearCol = headers.indexOf('SCHOOL YEAR'), gradeCol = headers.indexOf('GRADE LEVEL'), sectionCol = headers.indexOf('SECTION');
    const students = rows.slice(roster.identityRow + 1).flatMap(row => {
      const name = norm(row[roster.nameCol]);
      return name ? [{ name, lrn: norm(row[roster.lrnCol]), birth: parseDate(row[birthCol]), sex: norm(row[sexCol]),
        schoolYear: norm(row[yearCol]), grade: norm(row[gradeCol]), section: norm(row[sectionCol]) }] : [];
    });
    return {
      mode: 'elementary', students: students.length ? students : [{ name: '', lrn: '' }],
      grades, attendance, subjects, averageCol, months,
      school: { name: norm(front?.B3?.v), address: norm(front?.B4?.v), recognition: norm(front?.B5?.v) },
      schoolYear: norm(front?.B9?.v).replace(/^school year\s*:?\s*/i, ''),
      principal: norm(back?.B40?.v), adviser: norm(back?.I40?.v), transferPrincipal: norm(back?.C47?.v)
    };
  }

  function buildElementaryCard(model, student, cfg) {
    const gradeRow = findStudentRowByLrn(model.grades, student);
    const subjects = model.subjects.map(({ name, columns: [term1, term2, term3, finalCol] }) => ({
      name, terms: [term1, term2, term3].map(col => displayGrade(gradeRow, col)),
      final: displayGrade(gradeRow, finalCol), remark: averageRemark(num(gradeRow?.[finalCol]), cfg)
    }));
    const generalAverage = displayGrade(gradeRow, model.averageCol);
    const generalRemark = averageRemark(num(gradeRow?.[model.averageCol]), cfg);
    const attendanceRow = findStudentRowByLrn(model.attendance, student);
    const months = model.months.map(({ name, col }) => {
      const days = col < 0 ? null : num(attendanceRow?.[col]);
      const present = col < 0 ? null : num(attendanceRow?.[col + 1]);
      const absent = col < 0 ? null : num(attendanceRow?.[col + 2]);
      return { name, days, present, absent: absent ?? (days == null || present == null ? null : days - present) };
    });
    const total = months.at(-1);
    const sums = attendanceTotals(months.slice(0, -1));
    for (const field of ['days', 'present', 'absent']) total[field] ??= sums[field];
    const today = new Date(), birth = student.birth;
    const age = birth ? today.getFullYear() - birth.getFullYear() -
      Number(today.getMonth() < birth.getMonth() || (today.getMonth() === birth.getMonth() && today.getDate() < birth.getDate())) : '';
    return { mode: model.mode, student, age, school: model.school, schoolYear: student.schoolYear || model.schoolYear,
      subjects, generalAverage, generalRemark, months, principal: model.principal, adviser: model.adviser,
      transferPrincipal: model.transferPrincipal };
  }

  const earlyGradesMonths = [
    ['JUNE', 'JULY', 'AUGUST', 'SEPTEMBER'],
    ['SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'],
    ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL']
  ];

  function readEarlyGrades(XLSX, wb, cfg, requestedFormat) {
    const studentName = findSheetName(wb, 'Students');
    const attendanceName = findSheetName(wb, 'Attendance');
    const front = wb.Sheets[findSheetName(wb, 'Front Card')];
    const pace = wb.Sheets[findSheetName(wb, 'PACE - GRADE 1')];
    const kindergartenFront = wb.Sheets[findSheetName(wb, 'Front')];
    const kindergartenBack = wb.Sheets[findSheetName(wb, 'Back')];
    const hasKindergarten = key(kindergartenFront?.B7?.v) === 'KINDERGARTEN PERFORMANCE REPORT';
    const progressTitle = "LEARNER'S PROGRESS REPORT CARD";
    const revisedFront = key(front?.C9?.v) === progressTitle;
    const hasFront = revisedFront || key(front?.C8?.v) === progressTitle;
    const hasPace = key(pace?.C1?.v).includes('PERFORMANCE AND COMPETENCY EVALUATION');
    if (!hasFront && !hasPace && !hasKindergarten && (!wb.Sheets[studentName] ||
      Object.keys(wb.Sheets).some(name => name !== studentName && name !== attendanceName))) return null;

    const rows = wb.Sheets[studentName] ? sheetRows(XLSX, wb, studentName) : [];
    const roster = readStudentTable(rows);
    const headers = rows[roster?.identityRow]?.map(key) || [];
    const groups = rows[(roster?.identityRow ?? 0) - 1]?.map(key) || [];
    const beginningCol = groups.indexOf('AGE BEGINNING OF SY');
    const endCol = groups.indexOf('AGE END OF SY');
    const gradeCol = headers.indexOf('GRADE LEVEL');
    const records = roster ? rows.slice(roster.identityRow + 1).filter(row => norm(row[roster.nameCol])) : [];
    const isGrade1 = value => /^(?:GRADE\s*)?0?1$/i.test(norm(value));
    const grades = records.map(row => row[gradeCol]).filter(value => norm(value));
    const kindergarten = hasKindergarten || (!hasFront && !hasPace && (grades.length
      ? grades.every(value => /^(?:K|KINDER(?:GARTEN)?|(?:GRADE\s*)?0)$/i.test(norm(value)))
      : requestedFormat === 'kindergarten' && !!roster));
    if (!kindergarten && !hasFront && !hasPace && (beginningCol < 0 || endCol < 0) &&
      !(grades.length && grades.every(isGrade1))) return null;
    if (cfg.schoolId !== 'ndp') throw new Error('Select Notre Dame of Parang to open this ' + (kindergarten ? 'Kindergarten' : 'Grade 1') + ' workbook.');
    if (rows.length && !roster) throw new Error('The Students sheet needs LRN and Student Name column headings.');

    const birthCol = headers.indexOf('BIRTHDATE');
    const yearCol = headers.indexOf('SCHOOL YEAR');
    const sectionCol = headers.indexOf('SECTION');
    const teacherCol = headers.indexOf('TEACHER');
    const students = records.map(row => {
      const birth = parseDate(row[birthCol]);
      const age = col => {
        if (col < 0) return ['', ''];
        const date = parseDate(row[col]);
        const months = birth && date && date >= birth ? (date.getFullYear() - birth.getFullYear()) * 12 +
          date.getMonth() - birth.getMonth() - Number(date.getDate() < birth.getDate()) : null;
        return [norm(row[col + 1]) || (months == null ? '' : String(Math.floor(months / 12))),
          norm(row[col + 2]) || (months == null ? '' : String(months % 12))];
      };
      return {
        name: norm(row[roster.nameCol]), lrn: norm(row.display[roster.lrnCol] || row[roster.lrnCol]),
        attendanceLrn: norm(row[roster.lrnCol]), grade: norm(row[gradeCol]) || (kindergarten ? 'Kindergarten' : '1'),
        schoolYear: norm(row[yearCol]), section: norm(row[sectionCol]), teacher: norm(row[teacherCol]),
        birthdate: birth ? [birth.getMonth() + 1, birth.getDate(), birth.getFullYear()].join('/') : '',
        beginningAge: age(beginningCol), endAge: age(endCol)
      };
    });

    const attendanceRows = wb.Sheets[attendanceName] ? sheetRows(XLSX, wb, attendanceName) : [];
    const attendance = readStudentTable(attendanceRows);
    const termHeaders = attendanceRows[(attendance?.identityRow ?? 0) - 2] || [];
    const monthHeaders = attendanceRows[(attendance?.identityRow ?? 0) - 1] || [];
    let term = 0;
    const monthGroups = monthHeaders.flatMap((value, col) => {
      term = Number(key(termHeaders[col]).match(/^TERM ([123])$/)?.[1]) || term;
      return norm(value) ? [{ name: key(value), col, term }] : [];
    });
    const attendanceCols = earlyGradesMonths.flatMap((months, index) => months.map(name => {
      const groups = monthGroups.filter(group => group.name === name);
      if (name !== 'SEPTEMBER') return groups[0]?.col ?? -1;
      if (groups.length > 1) return groups[index].col;
      const september = groups[0];
      return september && (september.term === index + 1 || (index === 0 && !september.term)) ? september.col : -1;
    }));
    attendanceCols.push(monthGroups.find(group => group.name === 'TOTAL')?.col ?? -1);

    const formName = key(kindergarten ? kindergartenFront?.C11?.v : front?.[revisedFront ? 'D12' : 'D11']?.v ?? pace?.I3?.v);
    const formLrn = norm(kindergarten ? kindergartenFront?.H11?.v : front?.[revisedFront ? 'O12' : 'O11']?.v ?? pace?.D3?.v);
    const matches = students.filter(student => formName && key(student.name) === formName &&
      (!formLrn || student.attendanceLrn === formLrn));
    const shared = { students: students.length ? students : [{ name: '', lrn: '' }], attendance, attendanceCols,
      formStudent: matches.length === 1 ? matches[0] : null };
    if (kindergarten) return { ...shared, mode: 'kindergarten', front: kindergartenFront,
      schoolYear: norm(kindergartenFront?.B8?.v).replace(/^school year\s*:?\s*/i, ''),
      adviser: norm(kindergartenBack?.M50?.v), principal: norm(kindergartenBack?.J50?.v),
      transferPrincipal: norm(kindergartenBack?.K57?.v) };
    return { ...shared, mode: 'grade1', front, revisedFront, pace,
      schoolYear: norm(front?.[revisedFront ? 'L10' : 'L9']?.v),
      adviser: norm(front?.[revisedFront ? 'M69' : 'M68']?.v), principal: norm(front?.[revisedFront ? 'M72' : 'M71']?.v) };
  }

  function buildEarlyGradesCard(model, student) {
    const row = model.attendance && findStudentRowByLrn(model.attendance, { ...student, lrn: student.attendanceLrn });
    const attendance = model.attendanceCols.map(col => {
      if (col < 0) return { days: null, present: null, absent: null };
      const days = num(row?.[col]), present = num(row?.[col + 1]);
      const absent = num(row?.[col + 2]) ?? (days == null || present == null ? null : days - present);
      return { days, present, absent };
    });
    const total = attendance.at(-1);
    const sums = attendanceTotals(attendance.slice(0, -1));
    for (const field of ['days', 'present', 'absent']) total[field] ??= sums[field];

    const card = { mode: model.mode, student, schoolYear: student.schoolYear || model.schoolYear, attendance,
      adviser: model.adviser, principal: model.principal };
    if (model.mode === 'kindergarten') {
      const ratings = {};
      if (student === model.formStudent) {
        for (const [address, cell] of Object.entries(model.front || {})) {
          const match = address.match(/^[FGHMNO](\d+)$/);
          const value = key(cell.v);
          if (match && +match[1] >= 21 && +match[1] <= 73 && /^(?:BG|DV|CO)$/.test(value)) ratings[address] = value;
        }
      }
      return { ...card, ratings, transferPrincipal: model.transferPrincipal };
    }
    const frontEntries = {}, paceEntries = {};
    if (student === model.formStudent) {
      const frontFields = [
        ['E20', 'E19'], ['E28', 'E27'], ['E40', 'E39'], ['E48', 'E47'], ['E60', 'E59'], ['E68', 'E67'],
        ['O65', 'N64'], ['P66', 'O65'], ['O77', 'O76'], ['R77', 'R76'], ['M79', 'M78']
      ];
      for (const [address, legacyAddress] of frontFields) {
        const cell = model.front?.[model.revisedFront ? address : legacyAddress];
        if (cell?.v != null && cell.t !== 'e') frontEntries[address] = String(cell.w ?? cell.v).trim();
      }
      for (const [address, cell] of Object.entries(model.pace || {})) {
        const match = address.match(/^[GHIPQR](\d+)$/);
        if (match && +match[1] >= 15 && +match[1] <= 266 && /^[A-E]$/.test(key(cell.v))) paceEntries[address] = key(cell.v);
      }
    }
    return { ...card, frontEntries, paceEntries };
  }

  function parse(XLSX, wb, cfg, requestedFormat) {
    const S = cfg.sheets;
    const earlyGrades = readEarlyGrades(XLSX, wb, cfg, requestedFormat);
    if (earlyGrades) return earlyGrades;
    const elementary = readElementary(XLSX, wb, cfg);
    if (elementary) return elementary;
    if (cfg.schoolId === 'ndupi') {
      const sf10 = readSf10Roster(XLSX, wb, cfg) || readSf10(wb);
      if (sf10) return sf10;
    }
    if (cfg.schoolId === 'ndupi' && !wb.Sheets[S.students]) {
      const upi = readUpiCard(wb, cfg);
      if (upi) return upi;
    }
    const g11Sheets = ['Core_Subjects', 'Elective_Subjects', 'Other_Subjects'];
    const semesterNames = [S.sem1, S.sem2, '3rd Sem'];
    const upiSemesterSheets = cfg.schoolId === 'ndupi' && semesterNames.every(name => !!wb.Sheets[name])
      ? semesterNames.map(name => readUpiSemester(sheetRows(XLSX, wb, name), name)) : null;
    const mode = upiSemesterSheets || g11Sheets.every(name => !!wb.Sheets[name]) ? 'terms-g11' :
      ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL'].every(name => !!wb.Sheets[name]) ? 'terms' : 'quarters';
    const students = readStudents(sheetRows(XLSX, wb, S.students), mode, cfg.schoolId === 'ndupi');
    const vRows = sheetRows(XLSX, wb, S.values);
    const aRows = sheetRows(XLSX, wb, S.attendance);
    const months = [];
    const periodCount = mode === 'quarters' ? 4 : 3;
    for (let c = 3; c < (aRows[0] || []).length; c += periodCount) {
      const m = norm(aRows[0][c]);
      if (!m || m.toUpperCase() === 'TOTAL') break;
      months.push({ name: m, col: c });
    }
    const front = wb.Sheets['CARD FRONT'];
    const signature = role => {
      if (!front) return '';
      const labels = Object.keys(front).filter(address => /^[A-Z]+\d+$/.test(address) && role.test(norm(front[address].v)))
        .sort((a, b) => XLSX.utils.decode_cell(b).r - XLSX.utils.decode_cell(a).r);
      for (const address of labels) {
        const pos = XLSX.utils.decode_cell(address);
        // Signature names sit above their role label, including merged signature cells.
        for (let offset = 1; offset <= 3; offset++) {
          if (pos.r < offset) break;
          const value = norm(front[XLSX.utils.encode_cell({ r: pos.r - offset, c: pos.c })]?.v);
          if (value && !/:$/.test(value) && !/^(school principal|class adviser|approved by)$/i.test(value)) return value;
        }
      }
      return '';
    };
    const shared = { mode, students, adviser: signature(/^(class\s+)?advis[eo]r$/i), principal: signature(/^(school\s+)?principal$/i), values: indexRows(vRows, 3, 2, 1),
      attendance: Object.assign({ months }, indexRows(aRows, 3, 2, 1)) };
    if (upiSemesterSheets) {
      const averageSheet = Object.keys(wb.Sheets).find(name => /^GEN(?:ERAL)? AVERAGE$/.test(key(name)));
      const upiAverages = averageSheet ? readUpiAverages(sheetRows(XLSX, wb, averageSheet)) : null;
      return { ...shared, upiSemesterSheets, upiAverages, termValues: readTermValues(wb, cfg) };
    }
    if (mode === 'terms-g11') {
      const gradeSheets = g11Sheets.map((name, i) => {
        const rows = sheetRows(XLSX, wb, name), headers = rows[0] || [];
        const subjects = [];
        const electiveCols = i === 1 ? headers.map((value, col) => col >= 4 && norm(value) ? col : null).filter(col => col != null) : [];
        // Compact templates place one or two electives consecutively per term.
        // Templates with spacer columns retain their three-column term blocks.
        const compactElectives = electiveCols.length > 0 && electiveCols.every((col, index) => col === 4 + index);
        const electivesPerTerm = Math.ceil(electiveCols.length / 3);
        for (let col = 4; col < headers.length; col++) {
          const name = norm(headers[col]);
          if (!name) continue;
          // Electives occupy one term only; the other sheets use three columns per subject.
          const term = i === 1 ? (electiveCols.length === 3 ? electiveCols.indexOf(col) :
            Math.floor((col - 4) / (compactElectives ? electivesPerTerm : 3))) : null;
          subjects.push({ name, cols: term == null ? [col, col + 1, col + 2] :
            [0, 1, 2].map(k => k === term ? col : null) });
        }
        if (i === 0) {
          const combined = subjects.findIndex(s => /Effective Communication\s*\//i.test(s.name));
          if (combined > 0) subjects.unshift(subjects.splice(combined, 1)[0]);
        }
        return Object.assign({ title: ['Core Subjects', 'Elective Subjects', 'Other Subjects'][i], subjects }, indexRows(rows, 2, 3, 2));
      });
      return Object.assign(shared, { gradeSheets, termValues: readTermValues(wb, cfg) });
    }
    if (mode === 'terms') {
      const termSheets = ['TERM 1', 'TERM 2', 'TERM 3', 'FINAL'].map(name => {
        const rows = sheetRows(XLSX, wb, name);
        return Object.assign({ headers: rows[0] || [] }, indexRows(rows, 2, 3, 2));
      });
      const headers = termSheets[0].headers;
      const averageCol = headers.findIndex((header, i) => i >= 4 && /^(general\s+)?average$/i.test(norm(header)));
      const subjects = headers.slice(4, averageCol < 0 ? headers.length : averageCol).map((name, i) => ({
        name: norm(name), col: 4 + i
      })).filter(subject => subject.name && !/^rank$/i.test(subject.name));
      return Object.assign(shared, { termSheets, subjects, averageCol, termValues: readTermValues(wb, cfg) });
    }
    return Object.assign(shared, {
      sem1: readSem(sheetRows(XLSX, wb, S.sem1)),
      sem2: readSem(sheetRows(XLSX, wb, S.sem2))
    });
  }

  const displayGrade = (row, col) => row && col != null && num(row[col]) != null
    ? (row.display?.[col] ?? String(row[col])) : '';
  const isComponent = name => /^(music|arts?|p\.?\s*e\.?|physical education|health)(\s*(and|&|\/|,)\s*(music|arts?|p\.?\s*e\.?|physical education|health))*$/i.test(norm(name));

  const find = (idx, st) => idx.byName.get(key(st.name)) || idx.byLrn.get(st.lrn) || null;

  function buildSem(sem, st, cfg, semNo) {
    const row = find(sem, st);
    const excl = new Set(cfg.excludeFromAverage.map(key));
    const subjects = sem.subjects.map(s => {
      const q1 = row ? num(row[s.col]) : null, q2 = row ? num(row[s.col + 1]) : null;
      const ok = cfg.requireBothQuarters ? (q1 != null && q2 != null) : (q1 != null || q2 != null);
      const vals = [q1, q2].filter(v => v != null);
      const sourceFinal = row ? num(row[s.col + 2]) : null;
      const final = sourceFinal ?? (ok ? vals.reduce((a, b) => a + b, 0) / vals.length : null);
      return { name: s.name, group: s.group, q1, q2, display: [displayGrade(row, s.col), displayGrade(row, s.col + 1), sourceFinal == null ? null : displayGrade(row, s.col + 2)], final, remark: remark(final, cfg), inAverage: !excl.has(key(s.name)) };
    });
    const average = subjects.find(s => /^(general\s+)?average$/i.test(s.name));
    const fin = subjects.filter(s => s !== average && s.inAverage && s.final != null).map(s => s.final);
    const genAvg = average?.final ?? (fin.length ? fin.reduce((a, b) => a + b, 0) / fin.length : null);
    // Keep the standard category order, while taking membership from the file.
    const layout = cfg.layout[semNo];
    const groups = layout.map(([title]) => ({ title, subjects: [] }));
    const categoryKey = value => key(value).replace(/[^A-Z0-9]/g, '');
    let boundary = 0, fallback = 0;
    subjects.forEach((subject, index) => {
      if (subject === average) return;
      while (fallback < layout.length - 1 && index >= boundary + layout[fallback][1]) boundary += layout[fallback++][1];
      let group = subject.group && groups.find(g => categoryKey(g.title) === categoryKey(subject.group));
      if (!group && subject.group) {
        group = { title: subject.group, subjects: [] };
        groups.push(group);
      }
      (group || groups[fallback]).subjects.push(subject);
    });
    return { groups, genAvg, genAvgDisplay: average?.display[2], remark: averageRemark(genAvg, cfg), found: !!row };
  }

  function remark(n, cfg) { return n == null ? '' : ((cfg.schoolId === 'nds' ? n : Math.round(n)) >= cfg.passMark ? 'PASSED' : 'FAILED'); }
  function averageRemark(n, cfg) { return n == null ? '' : (n >= cfg.passMark ? 'PASSED' : 'FAILED'); }

  function buildCard(model, st, cfg) {
    if (model.card) return model.card;
    if (model.mode === 'grade1' || model.mode === 'kindergarten') return buildEarlyGradesCard(model, st);
    if (model.mode === 'elementary') return buildElementaryCard(model, st, cfg);
    if (model.mode === 'sf10') return buildSf10RosterCard(model, st, cfg);
    const threeTerms = model.mode !== 'quarters';
    const vrow = find(model.values, st);
    const values = (threeTerms ? model.termValues : cfg.values).map((v, i) => ({
      ...v, q: Array.from({ length: threeTerms ? 3 : 4 }, (_, k) => vrow ? norm(vrow[3 + i * (threeTerms ? 3 : 4) + k]) : '')
    }));
    const arow = find(model.attendance, st);
    const months = model.attendance.months.map(m => {
      const g = k => (arow ? num(arow[m.col + k]) : null);
      const days = g(0), present = g(1);
      return { name: m.name, days, present, absent: days == null || present == null ? null : days - present,
        tardy: g(2), mass: threeTerms ? null : g(3) };
    });
    const terms = model.upiSemesterSheets ? buildUpiSemesters(model, st) : model.mode === 'terms-g11' ? (() => {
      const subjects = model.gradeSheets.flatMap(sheet => {
        const row = find(sheet, st);
        return sheet.subjects.map(subject => {
          const grades = subject.cols.map(col => { const n = row && col != null ? num(row[col]) : null; return n === 0 ? null : n; });
          const filled = grades.filter(n => n != null);
          const final = filled.length ? filled.reduce((a, b) => a + b, 0) / filled.length : null;
          return { name: subject.name, group: sheet.title, grades, display: subject.cols.map(col => displayGrade(row, col)), final, activeTerms: subject.cols.map(col => col != null),
            remark: remark(final, cfg) };
        });
      });
      const average = subjects.find(s => /^average$/i.test(s.name));
      return { subjects: subjects.filter(s => s !== average),
        averageDisplay: average ? [...average.display, null] : [],
        averages: average ? [...average.grades, average.final] : [null, null, null, null], remark: average ? averageRemark(average.final, cfg) : '' };
    })() : model.mode === 'terms' ? (() => {
      const rows = model.termSheets.map(sheet => find(sheet, st));
      const finalHeaders = model.termSheets[3].headers;
      const finalAverageCol = finalHeaders.findIndex(header => /^(general\s+)?average$/i.test(norm(header)));
      const subjects = model.subjects.map(subject => {
        const grades = rows.map(row => { const n = row ? num(row[subject.col]) : null; return n === 0 ? null : n; });
        const final = grades[3];
        return { name: subject.name, grades: grades.slice(0, 3), display: rows.map(row => displayGrade(row, subject.col)), final, remark: remark(final, cfg) };
      });
      const averages = rows.map((row, i) => { const col = i === 3 ? finalAverageCol : model.averageCol; const n = row && col >= 0 ? num(row[col]) : null; return n === 0 ? null : n; });
      const termAverages = averages.slice(0, 3);
      const generalAverage = termAverages.every(n => n != null) ? termAverages.reduce((sum, n) => sum + n, 0) / 3 : null;
      const finalRemark = averageRemark(averages[3], cfg);
      return { subjects, averages, generalAverage, generalAverageRemark: averageRemark(generalAverage, cfg), averageDisplay: rows.map((row, i) => displayGrade(row, i === 3 ? finalAverageCol : model.averageCol)), remark: finalRemark };
    })() : null;
    return {
      mode: model.mode, terms, adviser: model.adviser, principal: model.principal,
      student: st,
      age: st.birth ? new Date().getFullYear() - st.birth.getFullYear() : '',
      sem1: terms ? null : buildSem(model.sem1, st, cfg, 1),
      sem2: terms ? null : buildSem(model.sem2, st, cfg, 2),
      values, months,
      total: attendanceTotals(months)
    };
  }

  const fmt = n => (n == null ? '' : String(round2(n)));

  root.ECard = { parse, buildCard, fmt, norm, key, isComponent, remark };
  if (typeof module !== 'undefined') module.exports = root.ECard;
})(typeof window !== 'undefined' ? window : globalThis);
