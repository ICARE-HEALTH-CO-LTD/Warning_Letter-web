// Pure Thai date, score-year, pay-cycle, emergency-card, ladder, and HTML escape helpers.
// Dual-mode: browser global (window.WlFormat) and Node CommonJS (module.exports).
// Display/preview helpers mirror supabase/functions/_shared/rules.ts; server always computes authoritative totals.

(function (globalScope) {
  'use strict';

  var ISO_DATE_RE = /^(\d{4})-(\d{2})-(\d{2})$/;
  var THAI_DMY_RE = /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/;
  var BANGKOK_OFFSET_MS = 7 * 60 * 60 * 1000;

  var EMP_TYPE_LABELS = {
    STAFF: 'พนักงานประจำสาขา',
    PHARMACIST: 'เภสัชกร',
    PC: 'พีซีประจำสาขา',
    PROBATION: 'ทดลองงาน',
    SUPERVISOR: 'หัวหน้างาน / ผู้จัดการสาขา',
  };

  var STEP_LABELS = {
    IMPROVE: 'ใบปรับปรุงพฤติกรรม',
    WARN1: 'ใบเตือนครั้งที่ 1',
    WARN2: 'ใบเตือนครั้งที่ 2',
    SUSPEND: 'แจ้งพักงาน',
    END_PC: 'แจ้งสิ้นสุดการทำงาน (PC)',
    TERMINATE: 'แจ้งเตือน: พิจารณาเลิกจ้าง',
    FAIL_PROBATION: 'แจ้งเตือน: ไม่ผ่านทดลองงาน',
    NO_ALLOWANCE_1M: 'แจ้งเตือน: งดค่าตำแหน่ง 1 เดือน',
    NO_ALLOWANCE_2M: 'แจ้งเตือน: งดค่าตำแหน่งเพิ่ม 2 เดือน',
    DEMOTE: 'แจ้งเตือน: พิจารณาถอดตำแหน่ง',
  };

  var STATUS_LABELS = {
    PENDING_1: 'รอขั้น 1',
    PENDING_2: 'รอขั้น 2',
    APPROVED: 'อนุมัติแล้ว',
    RETURNED: 'ส่งกลับแก้ไข',
    VOID: 'ยกเลิกแล้ว',
    ACTIVE: 'มีผลแล้ว',
    QUEUED: 'รอออกเอกสาร',
    ISSUED: 'ออกเลขแล้ว (รออัปโหลดเซ็น)',
    SIGNED_UPLOADED: 'อัปโหลดฉบับเซ็นแล้ว',
    DISMISSED: 'ปิดรายการแล้ว',
    DROPPED: 'หลุดเกณฑ์แล้ว',
  };

  var CARD_LABELS = {
    NONE: 'ปกติ',
    YELLOW: 'ใบเหลือง',
    ORANGE: 'ใบส้ม',
    RED: 'ใบแดง',
  };

  var BAND_THRESHOLDS = [
    { yellow: 18, orange: 23, red: 27 }, // band 0: before 16 Jan
    { yellow: 16, orange: 21, red: 25 }, // band 1: 16 Jan - 15 Feb
    { yellow: 14, orange: 19, red: 23 }, // band 2: 16 Feb - 15 Mar
    { yellow: 12, orange: 17, red: 21 }, // band 3: 16 Mar - 15 Apr
    { yellow: 10, orange: 15, red: 19 }, // band 4: 16 Apr - 15 May
    { yellow: 8, orange: 13, red: 17 },  // band 5: 16 May - 30 Jun
    { yellow: 8, orange: 13, red: 17 },  // band 6: after 30 Jun (info only)
  ];

  var LADDERS = {
    STAFF: [
      { threshold: 20, kind: 'LETTER', code: 'IMPROVE' },
      { threshold: 40, kind: 'LETTER', code: 'WARN1' },
      { threshold: 60, kind: 'LETTER', code: 'WARN2' },
      { threshold: 80, kind: 'LETTER', code: 'SUSPEND' },
      { threshold: 100, kind: 'ALERT', code: 'TERMINATE' },
    ],
    PHARMACIST: [
      { threshold: 20, kind: 'LETTER', code: 'IMPROVE' },
      { threshold: 40, kind: 'LETTER', code: 'WARN1' },
      { threshold: 60, kind: 'LETTER', code: 'WARN2' },
      { threshold: 80, kind: 'LETTER', code: 'SUSPEND' },
      { threshold: 100, kind: 'ALERT', code: 'TERMINATE' },
    ],
    PC: [
      { threshold: 20, kind: 'LETTER', code: 'IMPROVE' },
      { threshold: 40, kind: 'LETTER', code: 'WARN1' },
      { threshold: 60, kind: 'LETTER', code: 'WARN2' },
      { threshold: 80, kind: 'LETTER', code: 'END_PC' },
    ],
    PROBATION: [
      { threshold: 20, kind: 'LETTER', code: 'IMPROVE' },
      { threshold: 40, kind: 'ALERT', code: 'FAIL_PROBATION' },
    ],
    SUPERVISOR: [
      { threshold: 20, kind: 'LETTER', code: 'IMPROVE' },
      { threshold: 40, kind: 'ALERT', code: 'NO_ALLOWANCE_1M' },
      { threshold: 60, kind: 'ALERT', code: 'NO_ALLOWANCE_2M' },
      { threshold: 80, kind: 'ALERT', code: 'DEMOTE' },
    ],
  };

  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function parseIsoDate(iso) {
    var s = String(iso == null ? '' : iso).trim();
    if (s.length > 10 && s.charAt(10) === 'T') s = s.slice(0, 10);
    var m = ISO_DATE_RE.exec(s);
    if (!m) throw new Error('Invalid ISO date: ' + iso);
    var y = Number(m[1]);
    var mo = Number(m[2]);
    var d = Number(m[3]);
    var dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== mo || dt.getUTCDate() !== d) {
      throw new Error('Invalid calendar date: ' + iso);
    }
    return [y, mo, d];
  }

  function isValidIsoDate(iso) {
    try {
      parseIsoDate(iso);
      return true;
    } catch (_err) {
      return false;
    }
  }

  function formatIsoUtc(dt) {
    return (
      String(dt.getUTCFullYear()).padStart(4, '0') +
      '-' +
      pad2(dt.getUTCMonth() + 1) +
      '-' +
      pad2(dt.getUTCDate())
    );
  }

  function addDays(iso, delta) {
    var p = parseIsoDate(iso);
    return formatIsoUtc(new Date(Date.UTC(p[0], p[1] - 1, p[2] + delta)));
  }

  // Formats CE YYYY-MM-DD to Thai BE dd/mm/BBBB (e.g. '2026-11-25' -> '25/11/2569').
  function formatThaiDate(iso) {
    if (iso === null || iso === undefined || String(iso).trim() === '') return '';
    var p = parseIsoDate(iso);
    return pad2(p[2]) + '/' + pad2(p[1]) + '/' + (p[0] + 543);
  }

  // Formats ISO timestamp or epoch ms to Asia/Bangkok dd/mm/BBBB HH:mm.
  /** LINE acknowledgement of a deduction row: { tone, text }, or null when no card was due. */
  function ackStatus(d) {
    if (d.ack_at) return { tone: 'success', text: 'รับทราบแล้ว ' + formatThaiDateTime(d.ack_at) };
    if (d.status !== 'APPROVED' || d.line_sent === null || d.line_sent === undefined) return null;
    return d.line_sent > 0 ? { tone: 'warning', text: 'รอรับทราบ' } : { tone: 'danger', text: 'ส่ง LINE ไม่ถึง' };
  }

  function formatThaiDateTime(ts) {
    if (ts === null || ts === undefined || ts === '') return '';
    var ms = typeof ts === 'number' ? ts : Date.parse(String(ts));
    if (!Number.isFinite(ms)) throw new Error('Invalid timestamp: ' + ts);
    var dt = new Date(ms + BANGKOK_OFFSET_MS);
    var dd = pad2(dt.getUTCDate());
    var mm = pad2(dt.getUTCMonth() + 1);
    var bbbb = dt.getUTCFullYear() + 543;
    var hh = pad2(dt.getUTCHours());
    var mi = pad2(dt.getUTCMinutes());
    return dd + '/' + mm + '/' + bbbb + ' ' + hh + ':' + mi;
  }

  // Formats CE YYYY-MM-DD to dd/mm/yy (CE 2-digit year, weekly message header).
  function formatShortCeDate(iso) {
    var p = parseIsoDate(iso);
    return pad2(p[2]) + '/' + pad2(p[1]) + '/' + pad2(p[0] % 100);
  }

  function bangkokTodayIso(nowMs) {
    var ms = typeof nowMs === 'number' ? nowMs : Date.now();
    return formatIsoUtc(new Date(ms + BANGKOK_OFFSET_MS));
  }

  function weekStartOf(iso) {
    var p = parseIsoDate(iso);
    var dt = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
    var daysSinceMonday = (dt.getUTCDay() + 6) % 7;
    return addDays(iso, -daysSinceMonday);
  }

  function defaultWeek(todayIso) {
    var mon = weekStartOf(todayIso || bangkokTodayIso());
    return {
      from: addDays(mon, -7),
      to: addDays(mon, -1),
    };
  }

  function scoreYear(iso) {
    var p = parseIsoDate(iso);
    return p[1] === 12 && p[2] >= 26 ? p[0] + 1 : p[0];
  }

  function scoreYearRange(year) {
    return { from: year - 1 + '-12-26', to: year + '-12-25' };
  }

  function payCycle(iso) {
    var p = parseIsoDate(iso);
    if (p[2] <= 25) return { year: p[0], month: p[1] };
    return p[1] === 12 ? { year: p[0] + 1, month: 1 } : { year: p[0], month: p[1] + 1 };
  }

  function deductionPoints(rule, days) {
    var d = Number(days);
    if (!Number.isFinite(d) || d <= 0) return 0;
    return rule && rule.per_day ? Number(rule.points || 0) * d : Number(rule ? rule.points : 0);
  }

  function emergencyPoints(eventsInCycle) {
    var n = Math.floor(Number(eventsInCycle));
    if (!Number.isFinite(n) || n <= 0) return 0;
    return 2 * n - 1;
  }

  function cardFor(startDate, yearTotal, year) {
    var band = 0;
    if (startDate && isValidIsoDate(startDate)) {
      var s = String(startDate).slice(0, 10);
      if (s < year + '-01-16') band = 0;
      else if (s <= year + '-02-15') band = 1;
      else if (s <= year + '-03-15') band = 2;
      else if (s <= year + '-04-15') band = 3;
      else if (s <= year + '-05-15') band = 4;
      else if (s <= year + '-06-30') band = 5;
      else band = 6;
    }
    var infoOnly = band === 6;
    var th = BAND_THRESHOLDS[band];
    var card = 'NONE';
    var pct = 0;
    if (yearTotal >= th.red) {
      card = 'RED';
      pct = 75;
    } else if (yearTotal >= th.orange) {
      card = 'ORANGE';
      pct = 50;
    } else if (yearTotal >= th.yellow) {
      card = 'YELLOW';
      pct = 25;
    }
    return {
      band: band,
      card: card,
      reductionPct: infoOnly ? 0 : pct,
      infoOnly: infoOnly,
    };
  }

  function stepsFor(empType) {
    var list = LADDERS[String(empType || 'STAFF').toUpperCase()] || LADDERS.STAFF;
    return list.map(function (s) {
      return { threshold: s.threshold, kind: s.kind, code: s.code };
    });
  }

  // Parses ISO CE (YYYY-MM-DD), Thai BE (dd/mm/2569), CE (dd/mm/2026), or Excel serial date to YYYY-MM-DD CE.
  function parseFlexibleDate(raw) {
    if (raw === null || raw === undefined) return null;
    if (typeof raw === 'number' && Number.isFinite(raw) && raw > 20000 && raw < 90000) {
      // Excel serial date (epoch 1899-12-30)
      var ms = Date.UTC(1899, 11, 30) + Math.round(raw) * 86400 * 1000;
      return formatIsoUtc(new Date(ms));
    }
    var s = String(raw).trim();
    if (!s) return null;
    if (ISO_DATE_RE.test(s.slice(0, 10))) {
      var cand = s.slice(0, 10);
      return isValidIsoDate(cand) ? cand : null;
    }
    var m = THAI_DMY_RE.exec(s);
    if (m) {
      var d = Number(m[1]);
      var mo = Number(m[2]);
      var y = Number(m[3]);
      if (y > 2400) y -= 543;
      var iso = String(y).padStart(4, '0') + '-' + pad2(mo) + '-' + pad2(d);
      return isValidIsoDate(iso) ? iso : null;
    }
    return null;
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatBytes(bytes) {
    var b = Number(bytes || 0);
    if (b < 1024) return b + ' B';
    if (b < 1024 * 1024) return Math.round(b / 1024) + ' KB';
    return (b / (1024 * 1024)).toFixed(1) + ' MB';
  }

  var api = {
    EMP_TYPE_LABELS: EMP_TYPE_LABELS,
    STEP_LABELS: STEP_LABELS,
    STATUS_LABELS: STATUS_LABELS,
    CARD_LABELS: CARD_LABELS,
    isValidIsoDate: isValidIsoDate,
    formatThaiDate: formatThaiDate,
    formatThaiDateTime: formatThaiDateTime,
    ackStatus: ackStatus,
    formatShortCeDate: formatShortCeDate,
    bangkokTodayIso: bangkokTodayIso,
    weekStartOf: weekStartOf,
    defaultWeek: defaultWeek,
    scoreYear: scoreYear,
    scoreYearRange: scoreYearRange,
    payCycle: payCycle,
    deductionPoints: deductionPoints,
    emergencyPoints: emergencyPoints,
    cardFor: cardFor,
    stepsFor: stepsFor,
    parseFlexibleDate: parseFlexibleDate,
    escapeHtml: escapeHtml,
    formatBytes: formatBytes,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (globalScope) {
    globalScope.WlFormat = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
