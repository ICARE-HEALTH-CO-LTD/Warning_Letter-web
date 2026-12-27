// Excel export (นำส่ง <BBBB> layout) and Excel import parser (EMP, DED, EVT, LETTER).
// Uses vendored SheetJS community build at web/vendor/xlsx.full.min.js (window.XLSX).
// Dual-mode: browser global (window.WlExcel) and Node CommonJS (module.exports).

(function (globalScope) {
  'use strict';

  var Format =
    (typeof module !== 'undefined' && module.exports ? require('./format.js') : null) ||
    globalScope.WlFormat;

  var THAI_MONTH_SHORT = [
    'ม.ค.',
    'ก.พ.',
    'มี.ค.',
    'เม.ย.',
    'พ.ค.',
    'มิ.ย.',
    'ก.ค.',
    'ส.ค.',
    'ก.ย.',
    'ต.ค.',
    'พ.ย.',
    'ธ.ค.',
  ];

  var RECORD_KIND_LABELS = { DEDUCTION: 'หักคะแนน', EVENT: 'ฉุกเฉินโบนัส' };

  var KNOWN_RULE_CODES = ['R0', 'R1', 'R2', 'R3', 'R4', 'R5', 'R6', 'R7', 'R8A', 'R8B', 'R9'];
  var KNOWN_EMP_TYPES = ['STAFF', 'PHARMACIST', 'PC', 'PROBATION', 'SUPERVISOR'];
  var KNOWN_LETTER_CODES = [
    'IMPROVE',
    'WARN1',
    'WARN2',
    'SUSPEND',
    'END_PC',
    'TERMINATE',
    'FAIL_PROBATION',
    'NO_ALLOWANCE_1M',
    'NO_ALLOWANCE_2M',
    'DEMOTE',
  ];

  /**
   * Builds monthly emergency points (Jan-Dec) for each employee from raw wl_events rows.
   * Uses 2n - 1 per pay cycle (26th -> 25th) inside the CE score year.
   */
  function summarizeMonthlyEmergency(employees, events, year) {
    var range = Format.scoreYearRange(year);
    var cycleCountsByEmp = {};

    for (var i = 0; i < (events || []).length; i++) {
      var e = events[i];
      if (!e || String(e.status || 'ACTIVE') !== 'ACTIVE') continue;
      var sd = String(e.start_date || '').slice(0, 10);
      if (!sd || sd < range.from || sd > range.to) continue;
      var sc = String(e.salary_code || '').trim();
      if (!sc) continue;
      var cy = Format.payCycle(sd);
      if (cy.year !== year) continue;
      if (!cycleCountsByEmp[sc]) cycleCountsByEmp[sc] = {};
      cycleCountsByEmp[sc][cy.month] = (cycleCountsByEmp[sc][cy.month] || 0) + 1;
    }

    return (employees || []).map(function (emp) {
      var sc = String(emp.salary_code || '').trim();
      var byMonth = {};
      var total = 0;
      var counts = cycleCountsByEmp[sc] || {};
      for (var m = 1; m <= 12; m++) {
        var pts = Format.emergencyPoints(counts[m] || 0);
        byMonth[m] = pts;
        total += pts;
      }
      var card = Format.cardFor(emp.start_date || null, total, year);
      return {
        salary_code: sc,
        name: emp.name || [emp.title, emp.first_name, emp.last_name].filter(Boolean).join(' '),
        start_date: emp.start_date || null,
        months: byMonth,
        total: total,
        reductionPct: card.reductionPct,
        card: card.card,
        infoOnly: card.infoOnly,
      };
    });
  }

  /**
   * Builds the worksheet AoA matching sheet "นำส่ง 2568":
   * salary code (text), name, start date (dd/mm/BBBB), Jan-Dec, total, reduction %,
   * plus blank share-table header columns for the manager, and footer row.
   */
  function buildYearExportAoA(rows, meta) {
    var year = Number(meta && meta.year);
    if (!Number.isInteger(year) || year < 2000) {
      throw new Error('meta.year must be a valid CE score year');
    }
    var beYear = year + 543;
    var branchLabel = String((meta && meta.branch) || '').trim();
    var byLabel = String((meta && meta.by) || '').trim();
    var atLabel = Format.formatThaiDateTime(meta && meta.at ? meta.at : Date.now());

    var header = [
      'รหัสพนักงาน',
      'ชื่อ-นามสกุล',
      'วันเริ่มงาน',
    ]
      .concat(THAI_MONTH_SHORT)
      .concat([
        'รวมทั้งปี',
        'หักโบนัส (%)',
        'เกณฑ์การ์ด',
        'ส่วนแบ่งโบนัส (%)',
        'หมายเหตุ',
      ]);

    var aoa = [
      ['นำส่งคะแนนเหตุการณ์ฉุกเฉิน ประจำปี ' + beYear + (branchLabel ? ' สาขา/แผนก ' + branchLabel : '')],
      header,
    ];

    var list = Array.isArray(rows) ? rows : [];
    for (var i = 0; i < list.length; i++) {
      var r = list[i] || {};
      var salaryCode = String(r.salary_code == null ? '' : r.salary_code).trim();
      var startTh = r.start_date ? Format.formatThaiDate(r.start_date) : '';
      var monthObj = r.months || r.byMonth || {};
      var monthVals = [];
      var sum = 0;
      for (var m = 1; m <= 12; m++) {
        var v = Number(Array.isArray(monthObj) ? monthObj[m - 1] : monthObj[m] || 0);
        if (!Number.isFinite(v)) v = 0;
        monthVals.push(v);
        sum += v;
      }
      var total = r.total !== undefined && r.total !== null ? Number(r.total) : sum;
      var cardInfo =
        r.reductionPct !== undefined && r.reductionPct !== null
          ? { reductionPct: Number(r.reductionPct), card: r.card || 'NONE', infoOnly: Boolean(r.infoOnly) }
          : Format.cardFor(r.start_date || null, total, year);
      var cardText = cardInfo.infoOnly
        ? 'ข้อมูลเท่านั้น'
        : cardInfo.card === 'NONE'
          ? ''
          : Format.CARD_LABELS[cardInfo.card] || cardInfo.card;

      var row = [salaryCode, String(r.name || ''), startTh]
        .concat(monthVals)
        .concat([
          total,
          cardInfo.reductionPct,
          cardText,
          '', // Share table column left blank for branch manager
          '', // Remarks left blank for branch manager
        ]);
      aoa.push(row);
    }

    aoa.push([]);
    aoa.push(['ส่งออกโดย ' + byLabel + ' วันที่ ' + atLabel]);

    return {
      sheetName: 'นำส่ง ' + beYear,
      aoa: aoa,
    };
  }

  /**
   * Exports year-end emergency summary as an .xlsx Blob using vendored SheetJS (window.XLSX).
   */
  function exportYearFile(rows, meta, opts) {
    var options = opts || {};
    var XLSX = options.XLSX || globalScope.XLSX;
    if (!XLSX || !XLSX.utils || typeof XLSX.write !== 'function') {
      throw new Error('ยังไม่ได้ติดตั้งไฟล์ vendor/xlsx.full.min.js (SheetJS) สำหรับส่งออก Excel');
    }

    var built = buildYearExportAoA(rows, meta);
    var ws = XLSX.utils.aoa_to_sheet(built.aoa);

    // Keep salary_code column (column A, data rows start at Excel row 3 / 0-index 2) strictly as text.
    var dataEnd = 2 + (Array.isArray(rows) ? rows.length : 0);
    for (var r = 2; r < dataEnd; r++) {
      var addr = 'A' + (r + 1);
      if (ws[addr]) {
        ws[addr].t = 's';
        ws[addr].v = String(ws[addr].v == null ? '' : ws[addr].v);
      }
    }

    ws['!cols'] = [
      { wch: 14 },
      { wch: 24 },
      { wch: 13 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 10 },
      { wch: 13 },
      { wch: 14 },
      { wch: 16 },
      { wch: 18 },
    ];

    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, built.sheetName);

    var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    return new Blob([out], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  /**
   * Discipline score per employee: 100 minus this year's approved deductions, never below 0.
   * rows = dash.branch employees. No deductions means a full 100.
   */
  function buildScoreExportAoA(rows, meta) {
    var beYear = Number(meta.year) + 543;
    var aoa = [
      ['คะแนนพนักงาน ประจำปี ' + beYear + ' สาขา/แผนก ' + meta.branch],
      ['รหัสพนักงาน', 'ชื่อ-นามสกุล', 'ตำแหน่ง', 'วันเริ่มงาน', 'คะแนนที่ถูกหัก', 'คะแนนคงเหลือ (เต็ม 100)'],
    ];
    (rows || []).forEach(function (r) {
      var deducted = Number(r.deductedYear || 0);
      aoa.push([
        String(r.salary_code),
        String(r.name || ''),
        String(r.position || Format.EMP_TYPE_LABELS[r.type] || r.type || ''),
        r.start_date ? Format.formatThaiDate(r.start_date) : '',
        deducted,
        Math.max(0, 100 - deducted),
      ]);
    });
    aoa.push([]);
    aoa.push(['ส่งออกโดย ' + meta.by + ' วันที่ ' + Format.formatThaiDateTime(Date.now())]);
    return { sheetName: 'คะแนนพนักงาน ' + beYear, aoa: aoa };
  }

  /**
   * Merges deductions and emergency events into one list for the record report, newest recording first.
   * names / rules: salary_code -> name, "<year>|<code>" -> rule text.
   */
  function buildRecordRows(deductions, events, names, rules) {
    function base(r, kind, date) {
      return {
        kind: kind,
        id: r.id,
        salary_code: String(r.salary_code),
        name: names[r.salary_code] || '',
        unit_code: String(r.unit_code),
        incident_date: String(date).slice(0, 10),
        recorded_at: r.recorded_at,
        recorded_date: Format.bangkokTodayIso(Date.parse(r.recorded_at)),
        recorded_by: String(r.recorded_by),
        status: r.status,
        imported: r.imported === true,
      };
    }
    var rows = (deductions || []).map(function (d) {
      var o = base(d, 'DEDUCTION', d.incident_date);
      o.rule = d.rule_code + (rules[d.rule_year + '|' + d.rule_code] ? ' ' + rules[d.rule_year + '|' + d.rule_code] : '');
      o.points = Number(d.points);
      o.days = Number(d.days);
      o.detail = String(d.reason || '');
      o.ack = Format.ackStatus(d);
      return o;
    });
    (events || []).forEach(function (e) {
      var o = base(e, 'EVENT', e.start_date);
      o.rule = '';
      o.points = '';
      o.days = Number(e.days);
      o.detail = String(e.cause || '');
      rows.push(o);
    });
    return rows.sort(function (a, b) {
      return Date.parse(b.recorded_at) - Date.parse(a.recorded_at) || b.id - a.id;
    });
  }

  /** f: { unit, salary_code, from, to, dateField, kind, recorded_by }; an empty value means "all". */
  function filterRecords(rows, f) {
    return rows.filter(function (r) {
      var day = r[f.dateField];
      return (
        (!f.unit || r.unit_code === f.unit) &&
        (!f.salary_code || r.salary_code === f.salary_code) &&
        (!f.kind || r.kind === f.kind) &&
        (!f.recorded_by || r.recorded_by === f.recorded_by) &&
        (!f.from || day >= f.from) &&
        (!f.to || day <= f.to)
      );
    });
  }

  function buildRecordExportAoA(rows, meta) {
    var aoa = [
      ['รายงานการบันทึกรายการ ' + meta.filters],
      [
        'วันที่บันทึก', 'ผู้บันทึก', 'ประเภท', 'สาขา/แผนก', 'รหัสพนักงาน', 'ชื่อ-นามสกุล',
        'วันที่เกิดเหตุ', 'กฎที่ผิด', 'คะแนนที่หัก', 'จำนวนวัน', 'รายละเอียด', 'สถานะ', 'หมายเหตุ', 'การรับทราบทาง LINE',
      ],
    ];
    rows.forEach(function (r) {
      aoa.push([
        Format.formatThaiDateTime(r.recorded_at),
        r.recorded_by,
        RECORD_KIND_LABELS[r.kind],
        r.unit_code,
        r.salary_code,
        r.name,
        Format.formatThaiDate(r.incident_date),
        r.rule,
        r.points,
        r.days,
        r.detail,
        Format.STATUS_LABELS[r.status] || r.status,
        r.imported ? 'ยกมาจากระบบเดิม' : '',
        r.ack ? r.ack.text : '',
      ]);
    });
    aoa.push([]);
    aoa.push(['ส่งออกโดย ' + meta.by + ' วันที่ ' + Format.formatThaiDateTime(Date.now())]);
    return { sheetName: 'บันทึกรายการ', aoa: aoa };
  }

  function tableBlob(built, widths, opts) {
    var XLSX = (opts && opts.XLSX) || globalScope.XLSX;
    if (!XLSX || !XLSX.utils || typeof XLSX.write !== 'function') {
      throw new Error('ยังไม่ได้ติดตั้งไฟล์ vendor/xlsx.full.min.js (SheetJS) สำหรับส่งออก Excel');
    }
    var ws = XLSX.utils.aoa_to_sheet(built.aoa);
    ws['!cols'] = widths.map(function (w) {
      return { wch: w };
    });
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, built.sheetName);
    return new Blob([XLSX.write(wb, { bookType: 'xlsx', type: 'array' })], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  function exportScoreFile(rows, meta, opts) {
    return tableBlob(buildScoreExportAoA(rows, meta), [14, 28, 28, 13, 15, 24], opts);
  }

  function exportRecordFile(rows, meta, opts) {
    return tableBlob(
      buildRecordExportAoA(rows, meta),
      [17, 16, 16, 11, 14, 28, 13, 40, 12, 10, 50, 14, 18, 32],
      opts,
    );
  }

  // ---------------------------------------------------------------------------
  // Import parser (EMP, DED, EVT, LETTER)
  // ---------------------------------------------------------------------------

  function pickCell(obj, keys) {
    if (!obj || typeof obj !== 'object') return '';
    var map = {};
    var objKeys = Object.keys(obj);
    for (var i = 0; i < objKeys.length; i++) {
      var k = objKeys[i];
      map[k.trim().toLowerCase()] = obj[k];
    }
    for (var j = 0; j < keys.length; j++) {
      var cand = keys[j].trim().toLowerCase();
      if (map[cand] !== undefined && map[cand] !== null && String(map[cand]).trim() !== '') {
        return map[cand];
      }
    }
    return '';
  }

  function cleanSalaryCode(raw) {
    if (raw === null || raw === undefined) return '';
    return String(raw).trim().replace(/\.0+$/, '');
  }

  function parseImportRows(rawRows, kind, opts) {
    var options = opts || {};
    var k = String(kind || '').trim().toUpperCase();
    var validRules = {};
    var ruleList = Array.isArray(options.validRules) ? options.validRules : KNOWN_RULE_CODES;
    for (var ri = 0; ri < ruleList.length; ri++) {
      validRules[String(ruleList[ri]).trim().toUpperCase()] = true;
    }

    var rows = [];
    var errors = [];
    var src = Array.isArray(rawRows) ? rawRows : [];

    for (var i = 0; i < src.length; i++) {
      var item = src[i];
      var rowNo = i + 2; // Excel row number assuming header row 1
      if (!item || typeof item !== 'object') continue;

      var salaryCode = cleanSalaryCode(
        pickCell(item, ['salary_code', 'รหัสพนักงาน', 'รหัสเงินเดือน', 'code', 'emp_code']),
      );

      // Skip completely empty rows
      var hasAny = Object.keys(item).some(function (key) {
        return String(item[key] == null ? '' : item[key]).trim() !== '';
      });
      if (!hasAny) continue;

      if (!salaryCode) {
        errors.push({ row: rowNo, message: 'ไม่มีรหัสพนักงาน (salary_code)' });
        continue;
      }

      if (k === 'EMP') {
        var title = String(pickCell(item, ['title', 'คำนำหน้า'])).trim();
        var firstName = String(pickCell(item, ['first_name', 'ชื่อ', 'ชื่อจริง'])).trim();
        var lastName = String(pickCell(item, ['last_name', 'นามสกุล'])).trim();
        if (!firstName) {
          var full = String(pickCell(item, ['name', 'ชื่อ-นามสกุล', 'ชื่อพนักงาน'])).trim();
          if (full) {
            var parts = full.split(/\s+/);
            firstName = parts[0] || '';
            lastName = parts.slice(1).join(' ');
          }
        }
        var empType = String(pickCell(item, ['type', 'ประเภท', 'ประเภทพนักงาน']) || 'STAFF')
          .trim()
          .toUpperCase();
        var position = String(pickCell(item, ['position', 'ตำแหน่ง'])).trim();
        var unitCode = String(
          pickCell(item, ['unit_code', 'branch_code', 'สาขา', 'รหัสสาขา', 'แผนก', 'รหัสสาขา/แผนก']),
        )
          .trim()
          .toUpperCase();
        var rawStart = pickCell(item, ['start_date', 'วันเริ่มงาน', 'วันที่เริ่มงาน']);
        var startDate = rawStart !== '' ? Format.parseFlexibleDate(rawStart) : null;

        if (!firstName) {
          errors.push({ row: rowNo, message: 'ไม่มีชื่อพนักงาน' });
          continue;
        }
        if (KNOWN_EMP_TYPES.indexOf(empType) === -1) {
          errors.push({ row: rowNo, message: 'ประเภทพนักงานไม่ถูกต้อง (' + empType + ')' });
          continue;
        }
        if (!unitCode) {
          errors.push({ row: rowNo, message: 'ไม่มีรหัสสาขาหรือแผนก' });
          continue;
        }
        if (rawStart !== '' && !startDate) {
          errors.push({ row: rowNo, message: 'วันที่เริ่มงานไม่ถูกต้อง (' + rawStart + ')' });
          continue;
        }
        rows.push({
          salary_code: salaryCode,
          title: title,
          first_name: firstName,
          last_name: lastName,
          type: empType,
          position: position,
          unit_code: unitCode,
          start_date: startDate,
          active: true,
        });
      } else if (k === 'DED') {
        var rawDate = pickCell(item, ['incident_date', 'วันที่เกิดเหตุ', 'วันที่', 'date']);
        var incidentDate = Format.parseFlexibleDate(rawDate);
        var ruleCode = String(pickCell(item, ['rule_code', 'rule', 'รหัสกฎ', 'ข้อ', 'หัวข้อ']))
          .trim()
          .toUpperCase();
        var rawDays = pickCell(item, ['days', 'จำนวนวัน']);
        var days = rawDays === '' ? 1 : Number(rawDays);
        var rawPts = pickCell(item, ['points', 'คะแนน']);
        var reason = String(pickCell(item, ['reason', 'เหตุผล', 'รายละเอียด'])).trim();
        var unitDed = String(pickCell(item, ['unit_code', 'branch_code', 'สาขา', 'รหัสสาขา']))
          .trim()
          .toUpperCase();

        if (!incidentDate) {
          errors.push({ row: rowNo, message: 'วันที่เกิดเหตุไม่ถูกต้อง (' + rawDate + ')' });
          continue;
        }
        if (!ruleCode || !validRules[ruleCode]) {
          errors.push({ row: rowNo, message: 'ไม่พบรหัสกฎ ' + (ruleCode || '(ว่าง)') });
          continue;
        }
        if (!Number.isInteger(days) || days <= 0) {
          errors.push({ row: rowNo, message: 'จำนวนวันต้องเป็นจำนวนเต็มบวก' });
          continue;
        }
        var rec = {
          salary_code: salaryCode,
          incident_date: incidentDate,
          rule_code: ruleCode,
          days: days,
          reason: reason,
        };
        if (rawPts !== '') {
          var ptsNum = Number(rawPts);
          if (!Number.isInteger(ptsNum) || ptsNum < 0) {
            errors.push({ row: rowNo, message: 'คะแนนไม่ถูกต้อง (' + rawPts + ')' });
            continue;
          }
          rec.points = ptsNum;
        }
        if (unitDed) rec.unit_code = unitDed;
        rows.push(rec);
      } else if (k === 'EVT') {
        var rawStartEvt = pickCell(item, ['start_date', 'วันที่เริ่มต้น', 'วันที่', 'date']);
        var startEvt = Format.parseFlexibleDate(rawStartEvt);
        var rawDaysEvt = pickCell(item, ['days', 'จำนวนวัน']);
        var daysEvt = Number(rawDaysEvt === '' ? 1 : rawDaysEvt);
        var cause = String(pickCell(item, ['cause', 'สาเหตุ', 'เหตุผล', 'รายละเอียด'])).trim();
        var unitEvt = String(pickCell(item, ['unit_code', 'branch_code', 'สาขา', 'รหัสสาขา']))
          .trim()
          .toUpperCase();

        if (!startEvt) {
          errors.push({ row: rowNo, message: 'วันที่เริ่มต้นเหตุการณ์ไม่ถูกต้อง (' + rawStartEvt + ')' });
          continue;
        }
        if (!Number.isFinite(daysEvt) || daysEvt <= 0) {
          errors.push({ row: rowNo, message: 'จำนวนวันต้องมากกว่า 0' });
          continue;
        }
        var evtRec = {
          salary_code: salaryCode,
          start_date: startEvt,
          days: daysEvt,
          cause: cause,
        };
        if (unitEvt) evtRec.unit_code = unitEvt;
        rows.push(evtRec);
      } else if (k === 'LETTER') {
        var lCode = String(pickCell(item, ['code', 'letter_type', 'step_code', 'ประเภทใบเตือน', 'ประเภท']))
          .trim()
          .toUpperCase();
        var memoNo = String(pickCell(item, ['memo_no', 'เลขที่เอกสาร', 'เลขที่'])).trim();
        var rawIssue = pickCell(item, ['issue_date', 'issued_at', 'วันที่ออกเอกสาร', 'วันที่']);
        var issueDate = Format.parseFlexibleDate(rawIssue);
        var unitLet = String(pickCell(item, ['unit_code', 'branch_code', 'สาขา', 'รหัสสาขา']))
          .trim()
          .toUpperCase();

        if (!lCode || KNOWN_LETTER_CODES.indexOf(lCode) === -1) {
          errors.push({ row: rowNo, message: 'ประเภทใบเตือนไม่ถูกต้อง (' + (lCode || '(ว่าง)') + ')' });
          continue;
        }
        if (!memoNo) {
          errors.push({ row: rowNo, message: 'ไม่มีเลขที่เอกสาร (memo_no)' });
          continue;
        }
        if (!issueDate) {
          errors.push({ row: rowNo, message: 'วันที่ออกเอกสารไม่ถูกต้อง (' + rawIssue + ')' });
          continue;
        }
        var letRec = {
          salary_code: salaryCode,
          code: lCode,
          memo_no: memoNo,
          issue_date: issueDate,
        };
        if (unitLet) letRec.unit_code = unitLet;
        rows.push(letRec);
      } else {
        errors.push({ row: rowNo, message: 'ไม่รู้จักประเภทการนำเข้า ' + k });
        break;
      }
    }

    return { rows: rows, errors: errors };
  }

  function extractRawRowsFromWorkbook(wb, XLSX) {
    var sheetName = wb && wb.SheetNames && wb.SheetNames[0];
    if (!sheetName) return [];
    var ws = wb.Sheets[sheetName];
    // raw: false preserves formatted text strings so salary codes like '100101002' stay text.
    return XLSX.utils.sheet_to_json(ws, { raw: false, defval: '' });
  }

  /**
   * Parses an import source (array of objects, SheetJS workbook, ArrayBuffer/Uint8Array, or browser File/Blob).
   * Returns { rows, errors } synchronously for arrays/workbooks/buffers, or a Promise<{ rows, errors }> for File/Blob.
   */
  function parseImport(fileOrInput, kind, opts) {
    var options = opts || {};
    if (Array.isArray(fileOrInput)) {
      return parseImportRows(fileOrInput, kind, options);
    }

    var XLSX = options.XLSX || globalScope.XLSX;

    if (fileOrInput && typeof fileOrInput === 'object' && Array.isArray(fileOrInput.SheetNames)) {
      if (!XLSX || !XLSX.utils) {
        throw new Error('ยังไม่ได้ติดตั้งไฟล์ vendor/xlsx.full.min.js (SheetJS) สำหรับอ่านไฟล์ Excel');
      }
      return parseImportRows(extractRawRowsFromWorkbook(fileOrInput, XLSX), kind, options);
    }

    if (fileOrInput instanceof ArrayBuffer || ArrayBuffer.isView(fileOrInput)) {
      if (!XLSX || typeof XLSX.read !== 'function') {
        throw new Error('ยังไม่ได้ติดตั้งไฟล์ vendor/xlsx.full.min.js (SheetJS) สำหรับอ่านไฟล์ Excel');
      }
      var bytes = fileOrInput instanceof ArrayBuffer ? new Uint8Array(fileOrInput) : fileOrInput;
      var wb = XLSX.read(bytes, { type: 'array', raw: false });
      return parseImportRows(extractRawRowsFromWorkbook(wb, XLSX), kind, options);
    }

    if (fileOrInput && typeof fileOrInput.arrayBuffer === 'function') {
      return fileOrInput.arrayBuffer().then(function (buf) {
        return parseImport(buf, kind, options);
      });
    }

    return { rows: [], errors: [{ row: 1, message: 'รูปแบบไฟล์นำเข้าไม่ถูกต้อง' }] };
  }

  var api = {
    THAI_MONTH_SHORT: THAI_MONTH_SHORT,
    KNOWN_RULE_CODES: KNOWN_RULE_CODES,
    KNOWN_EMP_TYPES: KNOWN_EMP_TYPES,
    KNOWN_LETTER_CODES: KNOWN_LETTER_CODES,
    summarizeMonthlyEmergency: summarizeMonthlyEmergency,
    buildYearExportAoA: buildYearExportAoA,
    exportYearFile: exportYearFile,
    buildScoreExportAoA: buildScoreExportAoA,
    exportScoreFile: exportScoreFile,
    RECORD_KIND_LABELS: RECORD_KIND_LABELS,
    buildRecordRows: buildRecordRows,
    filterRecords: filterRecords,
    buildRecordExportAoA: buildRecordExportAoA,
    exportRecordFile: exportRecordFile,
    parseImportRows: parseImportRows,
    parseImport: parseImport,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (globalScope) {
    globalScope.WlExcel = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
