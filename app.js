// Warning Letter Hybrid A+B Web Application (Task 9).
// Uses WlFormat, WlTheme, WlApi, WlExcel, and WlLetter; every network request goes through WlApi.
// no native select elements (all dropdowns use PastelSelect ARIA combobox); zero emoji.

(function () {
  'use strict';

  var F = window.WlFormat;
  var Theme = window.WlTheme;
  var Api = window.WlApi;
  var Excel = window.WlExcel;
  var Letter = window.WlLetter;

  var SVG = {
    chevron: '<svg class="wl-icon wl-chevron" viewBox="0 0 24 24"><polyline points="6 9 12 15 18 9"/></svg>',
    check: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"/></svg>',
    alert: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>',
    clock: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15 15"/></svg>',
    paperclip: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><path d="m21.44 11.05-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>',
    x: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>',
    upload: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>',
    file: '<svg class="wl-icon wl-icon-sm" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>',
    spinner: '<svg class="wl-icon wl-icon-sm wl-spinning" viewBox="0 0 24 24"><path d="M21 12a9 9 0 1 1-6.219-8.56"/></svg>',
  };

  var MSG_TOPICS = [
    {
      code: 'EMP_WRONG',
      label: 'ข้อมูลพนักงานไม่ถูกต้อง',
      hint: 'ตัวอย่าง: ชื่อ-นามสกุลที่ถูกต้องคือ ... หรือตำแหน่งจริงคือ ...',
    },
    {
      code: 'EMP_RESIGNED',
      label: 'พนักงานลาออกแล้ว',
      hint: 'ตัวอย่าง: ลาออกวันที่ ... ทำงานวันสุดท้าย ...',
    },
    {
      code: 'EMP_NEW',
      label: 'เพิ่มพนักงานใหม่',
      hint: 'ตัวอย่าง: เริ่มงานวันที่ ... ตำแหน่ง ... ประเภทพนักงาน ...',
    },
    {
      code: 'OTHER',
      label: 'เรื่องอื่น ๆ',
      hint: 'ตัวอย่าง: ระบุรายละเอียดที่ต้องการให้แอดมินตรวจสอบ',
    },
  ];
  var MSG_TOPIC_MAP = {};
  MSG_TOPICS.forEach(function (t) {
    MSG_TOPIC_MAP[t.code] = t;
  });
  var MSG_STATUS_META = {
    OPEN: { label: 'ยังไม่ตอบ', cls: 'wl-badge-warning' },
    ANSWERED: { label: 'ตอบแล้ว', cls: 'wl-badge-success' },
    CLOSED: { label: 'ปิดแล้ว', cls: '' },
  };
  var MSG_SALARY_RE = /^\d{6,10}$/;

  var state = {
    viewer: null,
    shell: 'a',
    screen: 'branch',
    adminTab: 'letters',
    todayIso: F.bangkokTodayIso(),
    scoreYear: F.scoreYear(F.bangkokTodayIso()),
    activeUnit: '',
    units: [],
    zones: [],
    rulesByYear: {},
    branchDash: null,
    zoneDash: null,
    adminDash: null,
    letterQueue: null,
    issuedLetters: [],
    rosterAll: [],
    exportStatus: null,
    report: {
      rows: [],
      filter: { unit: '', salary_code: '', from: '', to: '', dateField: 'recorded_date', kind: '', recorded_by: '' },
    },
    logs: [],
    msgUnread: 0,
    adminMsgFilter: 'OPEN',
    adminMessages: [],
    staffFilter: 'all',
    apprFilter: 'all',
    selectedApprIds: new Set(),
    issuedFilter: { q: '', kind: 'new' },
    chat: {
      open: false,
      view: 'list', // 'list' | 'thread' | 'bot'
      threads: [],
      activeThreadId: null,
      activeThread: null,
      activePosts: [],
      bot: {
        step: 1,
        topic: '',
        salary_code: '',
        emp_name: '',
        body: '',
        matchedEmpText: '',
        submittedThreadId: null,
        error: '',
        opId: Api.makeUuid(),
      },
    },
    rec: {
      mode: 'deduction',
      unitCode: '',
      employees: [],
      salaryCode: '',
      ruleCodes: [], // one incident can break several rules -> one deduction per rule
      files: [],
      opIds: {}, // request content -> op_id: a retry reuses it, changed data gets a new one
    },
    weekly: {
      from: '',
      to: '',
      text: '',
      empty: false,
    },
    pendingSignedStepId: null,
    historyImport: {
      kind: 'DED',
      rows: [],
      parseErrors: [],
      dryRunRes: null,
    },
  };

  var psRegistry = {};
  var desktopMql = window.matchMedia ? window.matchMedia('(min-width: 1024px)') : null;
  var toastTimer = null;
  var msgPollTimer = null;

  function escapeMultiline(text) {
    return F.escapeHtml(text).replace(/\r?\n/g, '<br/>');
  }

  function msgTopicLabel(code) {
    return MSG_TOPIC_MAP[code] ? MSG_TOPIC_MAP[code].label : String(code || '-');
  }

  function msgStatusBadge(status) {
    var m = MSG_STATUS_META[status] || { label: String(status || '-'), cls: '' };
    return '<span class="wl-badge ' + m.cls + '">' + F.escapeHtml(m.label) + '</span>';
  }

  function $(id) {
    return document.getElementById(id);
  }

  function showToast(msg) {
    var el = $('wl-toast');
    if (!el) return;
    el.textContent = String(msg || '');
    el.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () {
      el.classList.remove('is-visible');
    }, 3200);
  }

  function setBtnBusy(btn, busy, busyLabel) {
    if (!btn) return;
    if (busy) {
      if (!btn.dataset.origHtml) btn.dataset.origHtml = btn.innerHTML;
      btn.disabled = true;
      btn.setAttribute('aria-busy', 'true');
      btn.innerHTML = SVG.spinner + '<span>' + F.escapeHtml(busyLabel || 'กำลังดำเนินการ...') + '</span>';
    } else {
      btn.disabled = false;
      btn.removeAttribute('aria-busy');
      if (btn.dataset.origHtml) {
        btn.innerHTML = btn.dataset.origHtml;
      }
    }
  }

  function isDesktopShellB() {
    return state.shell === 'b' && (!desktopMql || desktopMql.matches);
  }

  function resolveShell(viewer) {
    if (!viewer) return 'a';
    if (viewer.jtRole === 'ADMIN' || viewer.jtRole === 'AUDIT') return 'b';
    if (Array.isArray(viewer.zoneIds) && viewer.zoneIds.length > 0) return 'b';
    return 'a';
  }

  function canAccessApproval(viewer) {
    return Boolean(
      viewer &&
        (viewer.jtRole === 'ADMIN' ||
          viewer.jtRole === 'AUDIT' ||
          (viewer.zoneIds && viewer.zoneIds.length > 0)),
    );
  }

  function canAccessAdmin(viewer) {
    return Boolean(viewer && viewer.jtRole === 'ADMIN');
  }

  function roleLabel(viewer) {
    if (!viewer) return '';
    if (viewer.jtRole === 'ADMIN') return 'ผู้ดูแลระบบ (ADMIN)';
    if (viewer.jtRole === 'AUDIT') return 'ทีมตรวจสอบ (AUDIT)';
    if (viewer.zoneIds && viewer.zoneIds.length > 0) return 'ผู้อนุมัติโซน (AP)';
    return 'ผู้ใช้งานสาขา / แผนก';
  }

  function wfSummary(unit) {
    if (!unit) return '-';
    var s = Number(unit.wf_steps || 0);
    if (s === 0) return 'ปิดการอนุมัติ (นับคะแนนทันทีเมื่อบันทึก)';
    if (s === 1) {
      var s1 = Array.isArray(unit.wf_step1) && unit.wf_step1.length ? unit.wf_step1.join(', ') : 'ผู้อนุมัติประจำโซน';
      return 'อนุมัติ 1 ขั้น (ขั้น 1: ' + s1 + ')';
    }
    var a1 = Array.isArray(unit.wf_step1) && unit.wf_step1.length ? unit.wf_step1.join(', ') : 'ผู้อนุมัติประจำโซน';
    var a2 = Array.isArray(unit.wf_step2) && unit.wf_step2.length ? unit.wf_step2.join(', ') : '-';
    return 'อนุมัติ 2 ขั้น (ขั้น 1: ' + a1 + ' -> ขั้น 2: ' + a2 + ' · ห้ามซ้ำคน)';
  }

  function unitLabel(unit) {
    if (!unit) return '-';
    return unit.code + (unit.name ? ' · ' + unit.name : '');
  }

  function findUnit(code) {
    for (var i = 0; i < state.units.length; i++) {
      if (state.units[i].code === code) return state.units[i];
    }
    return null;
  }

  // ---------------------------------------------------------------------------
  // Reusable Custom PastelSelect (ARIA combobox + listbox, no native select element)
  // ---------------------------------------------------------------------------
  function closeAllSelects(exceptId) {
    var keys = Object.keys(psRegistry);
    for (var i = 0; i < keys.length; i++) {
      if (keys[i] !== exceptId && psRegistry[keys[i]]) {
        psRegistry[keys[i]].close();
      }
    }
  }

  document.addEventListener('click', function (ev) {
    if (!ev.target.closest('.wl-select')) closeAllSelects(null);
    // "เพิ่มเติม" row menus: close others, and close this one once an item is chosen
    var keep = ev.target.closest('summary') ? ev.target.closest('.wl-more') : null;
    var open = document.querySelectorAll('details.wl-more[open]');
    for (var i = 0; i < open.length; i++) {
      if (open[i] !== keep) open[i].removeAttribute('open');
    }
  });

  function mountPastelSelect(hostEl, config) {
    if (!hostEl) return null;
    var id = config.id || 'ps-' + Math.random().toString(36).slice(2, 8);
    var options = Array.isArray(config.options) ? config.options : [];
    var value = config.value !== undefined && config.value !== null ? String(config.value) : '';
    var placeholder = config.placeholder || 'เลือกรายการ...';
    var labelId = config.labelId || '';
    var onChange = typeof config.onChange === 'function' ? config.onChange : function () {};

    var selectedOpt = null;
    for (var i = 0; i < options.length; i++) {
      if (String(options[i].value) === value) {
        selectedOpt = options[i];
        break;
      }
    }

    var lbId = 'lb-' + id;
    var optHtml = options
      .map(function (opt, idx) {
        var isSel = String(opt.value) === value;
        return (
          '<button type="button" class="wl-select-option" role="option" data-idx="' +
          idx +
          '" data-val="' +
          F.escapeHtml(opt.value) +
          '" aria-selected="' +
          (isSel ? 'true' : 'false') +
          '">' +
          '<div><span>' +
          F.escapeHtml(opt.label) +
          '</span>' +
          (opt.desc ? '<span class="wl-select-opt-desc tabular">' + F.escapeHtml(opt.desc) + '</span>' : '') +
          '</div>' +
          (isSel ? SVG.check : '') +
          '</button>'
        );
      })
      .join('');

    if (!options.length) {
      optHtml = '<div class="wl-hint" style="padding:10px 12px;">ไม่มีรายการให้เลือก</div>';
    }

    hostEl.innerHTML =
      '<div class="wl-select" data-ps-id="' +
      F.escapeHtml(id) +
      '">' +
      '<button type="button" class="wl-select-trigger" role="combobox" aria-haspopup="listbox" aria-expanded="false" aria-controls="' +
      F.escapeHtml(lbId) +
      '"' +
      (labelId ? ' aria-labelledby="' + F.escapeHtml(labelId) + '"' : '') +
      (config.disabled ? ' disabled' : '') +
      '>' +
      '<span class="wl-select-value">' +
      F.escapeHtml(selectedOpt ? selectedOpt.label : placeholder) +
      '</span>' +
      SVG.chevron +
      '</button>' +
      '<div id="' +
      F.escapeHtml(lbId) +
      '" class="wl-select-listbox" role="listbox">' +
      (config.searchable && options.length
        ? '<input type="search" class="wl-input wl-select-search" placeholder="พิมพ์ค้นหาชื่อหรือรหัส..." aria-label="ค้นหา" autocomplete="off" />' +
          '<div class="wl-hint wl-select-nomatch" hidden>ไม่พบรายการที่ค้นหา</div>'
        : '') +
      optHtml +
      '</div>' +
      '</div>';

    var wrap = hostEl.querySelector('.wl-select');
    var trigger = hostEl.querySelector('.wl-select-trigger');
    var valueSpan = hostEl.querySelector('.wl-select-value');
    var listbox = hostEl.querySelector('.wl-select-listbox');
    var optButtons = Array.prototype.slice.call(hostEl.querySelectorAll('.wl-select-option'));
    var searchEl = hostEl.querySelector('.wl-select-search');
    var noMatchEl = hostEl.querySelector('.wl-select-nomatch');
    var activeIdx = Math.max(
      0,
      options.findIndex(function (o) {
        return String(o.value) === value;
      }),
    );
    var typeBuf = '';
    var typeTimer = null;

    // dir: step direction used to skip options hidden by the search filter.
    function setActive(idx, dir) {
      var n = optButtons.length;
      if (!n) return;
      var step = dir || 1;
      var found = -1;
      for (var t = 0; t < n; t++) {
        var c = (((idx + t * step) % n) + n) % n;
        if (!optButtons[c].hidden) {
          found = c;
          break;
        }
      }
      if (found === -1) return;
      activeIdx = found;
      for (var k = 0; k < optButtons.length; k++) {
        optButtons[k].classList.toggle('is-active', k === activeIdx);
      }
      if (optButtons[activeIdx] && typeof optButtons[activeIdx].scrollIntoView === 'function') {
        optButtons[activeIdx].scrollIntoView({ block: 'nearest' });
      }
    }

    function open() {
      if (trigger.disabled) return;
      closeAllSelects(id);
      var rect = trigger.getBoundingClientRect();
      var spaceBelow = window.innerHeight - rect.bottom;
      wrap.classList.toggle('is-upward', spaceBelow < 250 && rect.top > spaceBelow);
      wrap.classList.add('is-open');
      trigger.setAttribute('aria-expanded', 'true');
      if (searchEl) {
        searchEl.value = '';
        applyFilter();
        searchEl.focus();
      }
      setActive(activeIdx);
    }

    // All typed words must appear in the option label or description (name, salary code, position).
    function applyFilter() {
      if (!searchEl) return;
      var words = searchEl.value.toLowerCase().trim().split(/\s+/).filter(Boolean);
      var shown = 0;
      for (var k = 0; k < options.length; k++) {
        var hay = (String(options[k].label || '') + ' ' + String(options[k].desc || '')).toLowerCase();
        var ok = words.every(function (w) {
          return hay.indexOf(w) !== -1;
        });
        optButtons[k].hidden = !ok;
        if (ok) shown++;
      }
      noMatchEl.hidden = shown > 0;
      if (shown) setActive(optButtons[activeIdx] && !optButtons[activeIdx].hidden ? activeIdx : 0);
    }

    function close() {
      wrap.classList.remove('is-open');
      trigger.setAttribute('aria-expanded', 'false');
    }

    function selectIndex(idx, emit) {
      var opt = options[idx];
      if (!opt) return;
      value = String(opt.value);
      activeIdx = idx;
      valueSpan.textContent = opt.label;
      for (var k = 0; k < optButtons.length; k++) {
        var isSel = k === idx;
        optButtons[k].setAttribute('aria-selected', isSel ? 'true' : 'false');
        var oldIcon = optButtons[k].querySelector('svg');
        if (oldIcon) oldIcon.remove();
        if (isSel) optButtons[k].insertAdjacentHTML('beforeend', SVG.check);
      }
      close();
      if (emit !== false) onChange(value, opt);
    }

    trigger.addEventListener('click', function () {
      if (wrap.classList.contains('is-open')) close();
      else open();
    });

    trigger.addEventListener('keydown', function (ev) {
      var isOpen = wrap.classList.contains('is-open');
      if (ev.key === 'ArrowDown') {
        ev.preventDefault();
        if (!isOpen) open();
        else setActive(activeIdx + 1);
      } else if (ev.key === 'ArrowUp') {
        ev.preventDefault();
        if (!isOpen) open();
        else setActive(activeIdx - 1, -1);
      } else if (ev.key === 'Home') {
        ev.preventDefault();
        if (!isOpen) open();
        setActive(0);
      } else if (ev.key === 'End') {
        ev.preventDefault();
        if (!isOpen) open();
        setActive(optButtons.length - 1, -1);
      } else if (ev.key === 'Enter' || ev.key === ' ') {
        ev.preventDefault();
        if (!isOpen) open();
        else selectIndex(activeIdx, true);
      } else if (ev.key === 'Escape') {
        if (isOpen) {
          ev.preventDefault();
          close();
        }
      } else if (searchEl && ev.key.length === 1 && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {
        // Typing on the closed trigger starts a search with that character.
        ev.preventDefault();
        if (!isOpen) open();
        searchEl.value += ev.key;
        applyFilter();
      } else if (ev.key.length === 1 && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {
        typeBuf += ev.key.toLowerCase();
        clearTimeout(typeTimer);
        typeTimer = setTimeout(function () {
          typeBuf = '';
        }, 550);
        for (var j = 0; j < options.length; j++) {
          if (String(options[j].label || '').toLowerCase().indexOf(typeBuf) !== -1) {
            if (!isOpen) open();
            setActive(j);
            break;
          }
        }
      }
    });

    if (searchEl) {
      searchEl.addEventListener('input', applyFilter);
      searchEl.addEventListener('keydown', function (ev) {
        if (ev.key === 'ArrowDown') {
          ev.preventDefault();
          setActive(activeIdx + 1);
        } else if (ev.key === 'ArrowUp') {
          ev.preventDefault();
          setActive(activeIdx - 1, -1);
        } else if (ev.key === 'Enter') {
          ev.preventDefault();
          if (optButtons[activeIdx] && !optButtons[activeIdx].hidden) {
            selectIndex(activeIdx, true);
            trigger.focus();
          }
        } else if (ev.key === 'Escape' || ev.key === 'Tab') {
          if (ev.key === 'Escape') ev.preventDefault();
          close();
          trigger.focus();
        }
      });
    }

    listbox.addEventListener('click', function (ev) {
      var btn = ev.target.closest('.wl-select-option');
      if (!btn) return;
      selectIndex(Number(btn.getAttribute('data-idx')), true);
      trigger.focus();
    });

    var inst = {
      getValue: function () {
        return value;
      },
      setValue: function (v) {
        var idx = options.findIndex(function (o) {
          return String(o.value) === String(v);
        });
        if (idx !== -1) selectIndex(idx, false);
      },
      open: open,
      close: close,
    };
    psRegistry[id] = inst;
    return inst;
  }

  /** Dropdown that stays open and toggles several options. onChange(values[]) in option order. */
  function mountMultiSelect(hostEl, config) {
    var options = config.options || [];
    var values = (config.values || []).slice();
    var lbId = 'lb-' + config.id;
    hostEl.innerHTML =
      '<div class="wl-select" data-ps-id="' + F.escapeHtml(config.id) + '">' +
      '<button type="button" class="wl-select-trigger" aria-haspopup="listbox" aria-expanded="false" aria-controls="' +
      F.escapeHtml(lbId) + '"' + (config.labelId ? ' aria-labelledby="' + F.escapeHtml(config.labelId) + '"' : '') + '>' +
      '<span class="wl-select-value"></span>' + SVG.chevron + '</button>' +
      '<div id="' + F.escapeHtml(lbId) + '" class="wl-select-listbox" role="listbox" aria-multiselectable="true">' +
      options
        .map(function (opt, idx) {
          return (
            '<button type="button" class="wl-select-option" role="option" data-idx="' + idx + '" aria-selected="false">' +
            '<div><span>' + F.escapeHtml(opt.label) + '</span>' +
            (opt.desc ? '<span class="wl-select-opt-desc tabular">' + F.escapeHtml(opt.desc) + '</span>' : '') +
            '</div><span class="wl-multi-box" aria-hidden="true"></span></button>'
          );
        })
        .join('') +
      '</div></div>';
    var wrap = hostEl.querySelector('.wl-select');
    var trigger = hostEl.querySelector('.wl-select-trigger');
    var valueSpan = hostEl.querySelector('.wl-select-value');
    var optButtons = Array.prototype.slice.call(hostEl.querySelectorAll('.wl-select-option'));
    var activeIdx = 0;

    function paint() {
      values = options
        .map(function (o) {
          return String(o.value);
        })
        .filter(function (v) {
          return values.indexOf(v) !== -1;
        });
      optButtons.forEach(function (b, i) {
        var on = values.indexOf(String(options[i].value)) !== -1;
        b.setAttribute('aria-selected', on ? 'true' : 'false');
        b.querySelector('.wl-multi-box').innerHTML = on ? SVG.check : '';
        b.classList.toggle('is-active', i === activeIdx && wrap.classList.contains('is-open'));
      });
      var one = values.length === 1 && options.find(function (o) {
        return String(o.value) === values[0];
      });
      valueSpan.textContent = one
        ? one.label
        : values.length
          ? values.join(' + ') + ' (' + values.length + ' หัวข้อ)'
          : config.placeholder || 'เลือกรายการ...';
    }
    function toggle(idx) {
      var v = String(options[idx].value);
      var at = values.indexOf(v);
      if (at === -1) values.push(v);
      else values.splice(at, 1);
      activeIdx = idx;
      paint();
      config.onChange(values.slice());
    }
    function open() {
      closeAllSelects(config.id);
      var rect = trigger.getBoundingClientRect();
      var below = window.innerHeight - rect.bottom;
      wrap.classList.toggle('is-upward', below < 250 && rect.top > below);
      wrap.classList.add('is-open');
      trigger.setAttribute('aria-expanded', 'true');
      paint();
    }
    function close() {
      wrap.classList.remove('is-open');
      trigger.setAttribute('aria-expanded', 'false');
      paint();
    }
    trigger.addEventListener('click', function () {
      if (wrap.classList.contains('is-open')) close();
      else open();
    });
    trigger.addEventListener('keydown', function (ev) {
      var isOpen = wrap.classList.contains('is-open');
      if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
        ev.preventDefault();
        if (!isOpen) return open();
        activeIdx = (activeIdx + (ev.key === 'ArrowDown' ? 1 : -1) + options.length) % options.length;
        paint();
        optButtons[activeIdx].scrollIntoView({ block: 'nearest' });
      } else if (ev.key === 'Enter' || ev.key === ' ') {
        ev.preventDefault();
        if (!isOpen) open();
        else toggle(activeIdx);
      } else if (ev.key === 'Escape' && isOpen) {
        ev.preventDefault();
        close();
      }
    });
    hostEl.querySelector('.wl-select-listbox').addEventListener('click', function (ev) {
      var b = ev.target.closest('.wl-select-option');
      if (b) toggle(Number(b.getAttribute('data-idx')));
    });
    psRegistry[config.id] = { close: close };
    paint();
    return {
      getValue: function () {
        return values.slice();
      },
    };
  }

  // ---------------------------------------------------------------------------
  // JT user picker (approvers): pick from JT active users instead of typing usernames
  // ---------------------------------------------------------------------------
  var jtUsersPromise = null;
  function loadJtUsers() {
    if (!jtUsersPromise) {
      jtUsersPromise = Api.callApi('user.options', {}).then(
        function (res) {
          return res.users || [];
        },
        function (err) {
          jtUsersPromise = null; // retry next time the picker opens
          throw err;
        },
      );
    }
    return jtUsersPromise;
  }

  /** Multi-select of JT usernames. Returns { getValue(): string[] }. */
  function mountUserPicker(hostEl, config) {
    var selected = (config.value || []).map(function (u) {
      return String(u).trim().toLowerCase();
    }).filter(Boolean);
    var users = null; // null = still loading or failed
    var loadError = '';

    hostEl.innerHTML =
      '<div class="wl-userpick">' +
      '<div class="wl-userpick-chips"></div>' +
      '<div class="wl-select">' +
      '<input type="search" class="wl-input" autocomplete="off" placeholder="กำลังโหลดรายชื่อจาก Job Tracker..."' +
      (config.labelId ? ' aria-labelledby="' + F.escapeHtml(config.labelId) + '"' : '') +
      ' />' +
      '<div class="wl-select-listbox" role="listbox"></div>' +
      '</div>' +
      '<div class="wl-hint wl-userpick-msg"></div>' +
      '</div>';
    var chipsEl = hostEl.querySelector('.wl-userpick-chips');
    var wrap = hostEl.querySelector('.wl-select');
    var input = wrap.querySelector('input');
    var listbox = wrap.querySelector('.wl-select-listbox');
    var msgEl = hostEl.querySelector('.wl-userpick-msg');
    var matches = [];
    var activeIdx = 0;

    function byName(u) {
      if (!users) return null;
      for (var i = 0; i < users.length; i++) if (users[i].u.toLowerCase() === u) return users[i];
      return null;
    }

    function renderChips() {
      chipsEl.innerHTML = selected.length
        ? selected
            .map(function (u) {
              var info = byName(u);
              var unknown = users && !info;
              return (
                '<span class="wl-userpick-chip' + (unknown ? ' is-unknown' : '') + '"' +
                (unknown ? ' title="ไม่พบชื่อผู้ใช้นี้ใน Job Tracker"' : '') + '>' +
                F.escapeHtml(info && info.n ? info.n + ' (' + u + ')' : u) +
                (unknown ? ' · ไม่พบใน JT' : '') +
                '<button type="button" data-rm="' + F.escapeHtml(u) + '" aria-label="ลบ ' + F.escapeHtml(u) + '">' +
                SVG.x +
                '</button></span>'
              );
            })
            .join('')
        : '<span class="wl-hint">' + F.escapeHtml(config.emptyText || 'ยังไม่ได้เลือก') + '</span>';
    }

    function renderList() {
      var words = input.value.toLowerCase().trim().split(/\s+/).filter(Boolean);
      matches = (users || []).filter(function (x) {
        if (selected.indexOf(x.u.toLowerCase()) !== -1) return false;
        var hay = (x.u + ' ' + x.n + ' ' + x.unit).toLowerCase();
        return words.every(function (w) {
          return hay.indexOf(w) !== -1;
        });
      }).slice(0, 50);
      activeIdx = Math.min(activeIdx, Math.max(0, matches.length - 1));
      listbox.innerHTML = matches.length
        ? matches
            .map(function (x, i) {
              return (
                '<button type="button" class="wl-select-option' + (i === activeIdx ? ' is-active' : '') +
                '" role="option" data-i="' + i + '"><div><span>' + F.escapeHtml(x.n || x.u) +
                '</span><span class="wl-select-opt-desc tabular">' + F.escapeHtml(x.u + (x.unit ? ' · ' + x.unit : '')) +
                '</span></div></button>'
              );
            })
            .join('')
        : '<div class="wl-hint" style="padding:10px 12px;">ไม่พบรายชื่อที่ค้นหา</div>';
    }

    function add(u) {
      if (u && selected.indexOf(u) === -1) selected.push(u);
      input.value = '';
      renderChips();
      renderList();
      input.focus();
    }

    function open() {
      if (!users) return;
      closeAllSelects(null);
      wrap.classList.add('is-open');
      renderList();
    }

    chipsEl.addEventListener('click', function (ev) {
      var b = ev.target.closest('[data-rm]');
      if (!b) return;
      selected = selected.filter(function (u) {
        return u !== b.getAttribute('data-rm');
      });
      renderChips();
      if (wrap.classList.contains('is-open')) renderList();
    });
    input.addEventListener('focus', open);
    input.addEventListener('input', function () {
      activeIdx = 0;
      open();
    });
    input.addEventListener('keydown', function (ev) {
      if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
        ev.preventDefault();
        if (!matches.length) return;
        activeIdx = (activeIdx + (ev.key === 'ArrowDown' ? 1 : -1) + matches.length) % matches.length;
        renderList();
        var a = listbox.querySelector('.is-active');
        if (a) a.scrollIntoView({ block: 'nearest' });
      } else if (ev.key === 'Enter') {
        ev.preventDefault();
        if (matches[activeIdx]) add(matches[activeIdx].u.toLowerCase());
      } else if (ev.key === 'Escape') {
        wrap.classList.remove('is-open');
      }
    });
    listbox.addEventListener('mousedown', function (ev) {
      ev.preventDefault(); // keep focus in the input
    });
    listbox.addEventListener('click', function (ev) {
      var b = ev.target.closest('[data-i]');
      if (b) add(matches[Number(b.getAttribute('data-i'))].u.toLowerCase());
    });
    var regId = 'up-' + Math.random().toString(36).slice(2, 8);
    psRegistry[regId] = {
      close: function () {
        wrap.classList.remove('is-open');
      },
    };

    renderChips();
    loadJtUsers().then(
      function (list) {
        users = list;
        input.placeholder = 'พิมพ์ชื่อ หรือ username เพื่อเพิ่ม...';
        renderChips();
      },
      function (err) {
        loadError = err.message || 'โหลดรายชื่อไม่สำเร็จ';
        input.placeholder = 'โหลดรายชื่อไม่ได้';
        input.disabled = true;
        msgEl.textContent = loadError + ' (ปิดแล้วเปิดหน้าต่างนี้ใหม่เพื่อลองอีกครั้ง)';
      },
    );

    return {
      getValue: function () {
        return selected.slice();
      },
      isReady: function () {
        return users !== null;
      },
    };
  }

  // ---------------------------------------------------------------------------
  // Modal & Drawer Helpers
  // ---------------------------------------------------------------------------
  function openModal(title, sub, bodyHtml, opts) {
    var options = opts || {};
    $('modal-title').textContent = title;
    $('modal-sub').textContent = sub || '';
    var sheet = $('modal-sheet');
    sheet.classList.toggle('wl-sheet-wide', Boolean(options.wide));
    $('modal-body').innerHTML = bodyHtml;
    $('modal-overlay').classList.add('is-open');
    return $('modal-body');
  }

  function closeModal() {
    $('modal-overlay').classList.remove('is-open');
    $('modal-body').innerHTML = '';
  }

  function openDrawer(title, sub, bodyHtml) {
    $('drawer-title').textContent = title;
    $('drawer-sub').textContent = sub || '';
    $('drawer-body').innerHTML = bodyHtml;
    $('staff-drawer-overlay').classList.add('is-open');
    return $('drawer-body');
  }

  function closeDrawer() {
    $('staff-drawer-overlay').classList.remove('is-open');
    $('drawer-body').innerHTML = '';
  }

  function openUploadSheet() {
    $('upload-sheet-overlay').classList.add('is-open');
  }

  function closeUploadSheet() {
    $('upload-sheet-overlay').classList.remove('is-open');
  }

  // ---------------------------------------------------------------------------
  // Data Loading Helpers
  // ---------------------------------------------------------------------------
  async function loadRulesForYear(year) {
    if (state.rulesByYear[year]) return state.rulesByYear[year];
    var res = await Api.callApi('rule.list', { year: year });
    state.rulesByYear[year] = res.items || [];
    return state.rulesByYear[year];
  }

  async function refreshUnits() {
    var res = await Api.callApi('unit.list', { includeInactive: canAccessAdmin(state.viewer) });
    state.units = res.items || [];
    if (!state.activeUnit) {
      if (state.viewer.unit && findUnit(state.viewer.unit)) {
        state.activeUnit = state.viewer.unit;
      } else {
        var firstActive = state.units.find(function (u) {
          return u.active !== false;
        });
        state.activeUnit = firstActive ? firstActive.code : state.viewer.unit || '';
      }
    }
    if (!state.rec.unitCode) {
      state.rec.unitCode = state.activeUnit;
    }
  }

  async function refreshBranchDashboard() {
    if (!state.activeUnit) return;
    var res = await Api.callApi('dash.branch', {
      code: state.activeUnit,
      score_year: state.scoreYear,
    });
    state.branchDash = res;
    renderBranchDashboard();
    updateNavBadges();
  }

  async function refreshZoneDashboard() {
    if (!canAccessApproval(state.viewer)) return;
    var res = await Api.callApi('dash.zone', { score_year: state.scoreYear });
    state.zoneDash = res;
    state.selectedApprIds.clear();
    renderApprovalScreen();
    updateNavBadges();
  }

  async function refreshAdminData() {
    if (!canAccessAdmin(state.viewer)) return;
    var results = await Promise.all([
      Api.callApi('dash.admin', { score_year: state.scoreYear }),
      Api.callApi('letter.queue', {}),
      Api.callApi('letter.list', {}),
      Api.callApi('msg.unread', {}).catch(function () {
        return null;
      }),
    ]);
    state.adminDash = results[0];
    state.letterQueue = results[1];
    state.issuedLetters = (results[2].items || []).filter(function (l) {
      // letters still waiting for the signed copy stay listed after their score year ends
      return (
        l.status === 'SIGNED_UPLOADED' || l.status === 'ISSUED'
      ) && (Number(l.score_year) === state.scoreYear || isWaitingSigned(l));
    });
    if (results[3] && typeof results[3].count === 'number') {
      state.msgUnread = results[3].count;
    }
    renderAdminScreen();
    updateNavBadges();
  }

  async function refreshMsgUnread() {
    if (!state.viewer) return;
    try {
      var res = await Api.callApi('msg.unread', {});
      state.msgUnread = Number(res.count || 0);
      updateNavBadges();
    } catch (_err) {
      // ignore background poll errors
    }
  }

  function startMsgUnreadPolling() {
    if (msgPollTimer) clearInterval(msgPollTimer);
    msgPollTimer = setInterval(function () {
      if (state.viewer && document.visibilityState === 'visible') {
        refreshMsgUnread();
      }
    }, 60000);
  }

  // Returns false when the text could not be loaded, so nothing old gets copied or confirmed.
  async function refreshWeeklyMessage() {
    if (!state.activeUnit) return false;
    var from = $('inp-wk-from').value || state.weekly.from;
    var to = $('inp-wk-to').value || state.weekly.to;
    var freeText = $('inp-wk-free').value || '';
    $('wk-preview').textContent = 'กำลังดึงข้อความประจำสัปดาห์...';
    try {
      var res = await Api.callApi('week.message', {
        branch: state.activeUnit,
        from: from,
        to: to,
        freeText: freeText,
      });
      state.weekly.from = res.from;
      state.weekly.to = res.to;
      state.weekly.text = res.text;
      state.weekly.empty =
        res.text.indexOf('ไม่มีการเปลี่ยนแปลงกะการทำงาน ค่ะ') !== -1 &&
        res.text.indexOf('ไม่มีหักคะแนน ค่ะ') !== -1;
      $('wk-preview').textContent = res.text;
      $('inp-wk-fallback').value = res.text;
      return true;
    } catch (err) {
      state.weekly.text = '';
      state.weekly.empty = false;
      $('inp-wk-fallback').value = '';
      $('wk-preview').textContent = 'ดึงข้อความไม่สำเร็จ: ' + err.message;
      return false;
    }
  }

  var recordLoadSeq = 0;

  async function loadRecordContext() {
    var seq = ++recordLoadSeq;
    var targetUnit = state.rec.unitCode || state.activeUnit;
    var incDate = $('inp-rec-date').value || state.todayIso;
    var yr = F.isValidIsoDate(incDate) ? F.scoreYear(incDate) : state.scoreYear;

    var results = await Promise.all([
      Api.callApi('emp.list', { branch: targetUnit }),
      loadRulesForYear(yr),
      targetUnit === state.activeUnit && state.branchDash && Number(state.branchDash.score_year) === yr
        ? Promise.resolve(state.branchDash)
        : Api.callApi('dash.branch', { code: targetUnit, score_year: yr }).catch(function () {
            return null;
          }),
    ]);

    if (seq !== recordLoadSeq) return; // the date or unit changed again: a newer load fills the form

    var empList = (results[0].items || []).filter(function (e) {
      return e.active !== false;
    });
    var dashMap = {};
    if (results[2] && Array.isArray(results[2].employees)) {
      results[2].employees.forEach(function (row) {
        dashMap[row.salary_code] = row;
      });
    }
    state.rec.employees = empList.map(function (e) {
      var d = dashMap[e.salary_code];
      return {
        salary_code: e.salary_code,
        name: [e.title, e.first_name, e.last_name].filter(Boolean).join(' '),
        type: e.type,
        position: e.position || '',
        deductedYear: d ? Number(d.deductedYear || 0) : 0,
        emergencyThisCycle: d ? Number(d.emergencyThisCycle || 0) : 0,
        emergencyYear: d ? Number(d.emergencyYear || 0) : 0,
      };
    });

    if (
      !state.rec.employees.some(function (e) {
        return e.salary_code === state.rec.salaryCode;
      })
    ) {
      state.rec.salaryCode = state.rec.employees[0] ? state.rec.employees[0].salary_code : '';
    }

    var rules = results[1] || [];
    state.rec.ruleCodes = state.rec.ruleCodes.filter(function (c) {
      return rules.some(function (r) {
        return r.code === c;
      });
    });

    renderRecordFormPickers(rules, results[2] ? results[2].unit : findUnit(targetUnit));
    updateRecordImpact(rules, results[2] ? results[2].unit : findUnit(targetUnit));
  }

  // ---------------------------------------------------------------------------
  // Navigation & Shell Badges
  // ---------------------------------------------------------------------------
  function updateHeaderMeta() {
    var v = state.viewer;
    var u = findUnit(state.activeUnit);
    var beYear = state.scoreYear + 543;
    var range = F.scoreYearRange(state.scoreYear);
    $('top-title').textContent = 'ระบบบันทึกคะแนนวินัยและใบเตือน';
    $('top-sub').textContent =
      (v ? v.n + ' · ' : '') +
      (u ? unitLabel(u) : state.activeUnit) +
      ' · ปีคะแนน ' +
      beYear;
    $('side-role-sub').textContent = roleLabel(v);
    $('side-user-name').textContent = v ? v.n + ' (' + v.u + ')' : '-';
    $('side-unit-meta').textContent = u ? unitLabel(u) : state.activeUnit;
    $('side-year-meta').textContent =
      'ปีคะแนน ' + beYear + ' (' + F.formatThaiDate(range.from) + ' - ' + F.formatThaiDate(range.to) + ')';
  }

  function updateNavBadges() {
    var apprCount = state.zoneDash && Array.isArray(state.zoneDash.approvalQueue)
      ? state.zoneDash.approvalQueue.length
      : 0;
    var queueCount = state.letterQueue && Array.isArray(state.letterQueue.items)
      ? state.letterQueue.items.length
      : 0;
    var msgUnread = Number(state.msgUnread || 0);
    var adminCount = queueCount + msgUnread;
    var weekMissing = Boolean(state.branchDash && !state.branchDash.weeklyCheck);

    $('side-appr-count').textContent = String(apprCount);
    $('tab-appr-count').textContent = String(apprCount);
    $('dock-appr-count').textContent = String(apprCount);
    $('dock-appr-count').hidden = apprCount === 0;

    $('side-admin-count').textContent = String(adminCount);
    $('tab-admin-count').textContent = String(adminCount);
    $('dock-admin-count').textContent = String(adminCount);
    $('dock-admin-count').hidden = adminCount === 0;

    var admMsgBadge = $('adm-msg-tab-badge');
    if (admMsgBadge) {
      admMsgBadge.textContent = String(msgUnread);
      admMsgBadge.hidden = msgUnread === 0;
    }

    var fabBadge = $('wl-chat-fab-badge');
    if (fabBadge) {
      fabBadge.textContent = String(msgUnread);
      fabBadge.hidden = msgUnread === 0;
    }

    $('side-week-badge').hidden = !weekMissing;
  }

  async function switchScreen(target) {
    if (target === 'approval' && !canAccessApproval(state.viewer)) target = 'branch';
    if (target === 'admin' && !canAccessAdmin(state.viewer)) target = 'branch';
    if (target === 'report' && !canAccessApproval(state.viewer)) target = 'branch';
    state.screen = target;

    var screens = document.querySelectorAll('.wl-screen');
    for (var i = 0; i < screens.length; i++) {
      screens[i].classList.toggle('is-active', screens[i].id === 'screen-' + target);
    }

    var navBtns = document.querySelectorAll('[data-nav]');
    for (var j = 0; j < navBtns.length; j++) {
      var isCur = navBtns[j].getAttribute('data-nav') === target;
      if (navBtns[j].classList.contains('wl-side-btn')) {
        if (isCur) navBtns[j].setAttribute('aria-current', 'page');
        else navBtns[j].removeAttribute('aria-current');
      } else {
        navBtns[j].setAttribute('aria-selected', isCur ? 'true' : 'false');
      }
    }

    try {
      if (target === 'branch') {
        await refreshBranchDashboard();
      } else if (target === 'record') {
        await loadRecordContext();
      } else if (target === 'weekly') {
        await refreshBranchDashboard();
        await refreshWeeklyMessage();
      } else if (target === 'approval') {
        await refreshZoneDashboard();
      } else if (target === 'report') {
        await refreshReport();
      } else if (target === 'admin') {
        await refreshAdminData();
      }
    } catch (err) {
      showToast(err.message || 'โหลดข้อมูลไม่สำเร็จ');
    }
  }

  // ---------------------------------------------------------------------------
  // Screen 1: Branch / Department Dashboard
  // ---------------------------------------------------------------------------
  function mountScopePickers() {
    var activeUnits = state.units.filter(function (u) {
      return u.active !== false;
    });
    var showUnitPicker = activeUnits.length > 1;
    $('wrap-active-unit').hidden = !showUnitPicker;

    if (showUnitPicker) {
      mountPastelSelect($('ps-active-unit'), {
        id: 'active-unit',
        searchable: true,
        labelId: 'lbl-active-unit',
        value: state.activeUnit,
        options: activeUnits.map(function (u) {
          return {
            value: u.code,
            label: unitLabel(u),
            desc: (u.kind === 'DEPT' ? 'แผนกสำนักงานใหญ่' : u.brand || 'สาขา') + ' · ' + wfSummary(u),
          };
        }),
        onChange: function (val) {
          state.activeUnit = val;
          state.rec.unitCode = val;
          updateHeaderMeta();
          refreshBranchDashboard().catch(function (e) {
            showToast(e.message);
          });
          if (state.chat.open && state.chat.view === 'list') {
            loadBranchThreads();
          }
        },
      });
    }

    var curYr = F.scoreYear(state.todayIso);
    var yearOpts = [curYr + 1, curYr, curYr - 1].map(function (y) {
      var r = F.scoreYearRange(y);
      return {
        value: String(y),
        label: 'ปีคะแนน ' + (y + 543) + ' (ค.ศ. ' + y + ')',
        desc: F.formatThaiDate(r.from) + ' ถึง ' + F.formatThaiDate(r.to),
      };
    });

    mountPastelSelect($('ps-score-year'), {
      id: 'score-year',
      labelId: 'lbl-score-year',
      value: String(state.scoreYear),
      options: yearOpts,
      onChange: function (val) {
        state.scoreYear = Number(val);
        updateHeaderMeta();
        switchScreen(state.screen);
      },
    });
  }

  function renderCardBadge(card, emergencyYear) {
    if (!card || card.card === 'NONE') {
      return '<span class="wl-badge tabular">แต้มฉุกเฉินปีนี้ ' + emergencyYear + ' · ปกติ</span>';
    }
    if (card.infoOnly) {
      return (
        '<span class="wl-badge wl-card-info tabular">แต้มฉุกเฉินปีนี้ ' +
        emergencyYear +
        ' · ข้อมูลเท่านั้น (ลด 0%)</span>'
      );
    }
    var cls =
      card.card === 'RED'
        ? 'wl-card-red'
        : card.card === 'ORANGE'
          ? 'wl-card-orange'
          : 'wl-card-yellow';
    return (
      '<span class="wl-badge ' +
      cls +
      ' tabular">แต้มฉุกเฉินปีนี้ ' +
      emergencyYear +
      ' · ' +
      F.escapeHtml(F.CARD_LABELS[card.card]) +
      ' (-' +
      card.reductionPct +
      '%)</span>'
    );
  }

  function renderBranchDashboard() {
    var d = state.branchDash;
    if (!d) return;

    var unit = d.unit || {};
    var beYear = d.score_year + 543;
    var range = F.scoreYearRange(d.score_year);
    $('h-branch').textContent =
      (unit.kind === 'DEPT' ? 'แดชบอร์ดแผนก ' : 'แดชบอร์ดสาขา ') + unitLabel(unit);
    $('branch-subtitle').textContent =
      'ปีคะแนน ' +
      beYear +
      ' (' +
      F.formatThaiDate(range.from) +
      ' – ' +
      F.formatThaiDate(range.to) +
      ') · ' +
      wfSummary(unit);

    // Weekly badge
    var wkBadge = $('branch-week-badge');
    var wkStatusBadge = $('wk-status-badge');
    var wkRange = F.formatThaiDate(d.week.from) + ' – ' + F.formatThaiDate(d.week.to);
    if (d.weeklyCheck) {
      var subText = 'ส่งประจำสัปดาห์แล้ว (' + wkRange + ') · โดย ' + d.weeklyCheck.submitted_by;
      wkBadge.className = 'wl-badge wl-badge-success';
      wkBadge.innerHTML = SVG.check + '<span>' + F.escapeHtml(subText) + '</span>';
      wkStatusBadge.className = 'wl-badge wl-badge-success';
      wkStatusBadge.textContent = 'ส่งสัปดาห์นี้แล้ว';
    } else {
      wkBadge.className = 'wl-badge wl-badge-warning';
      wkBadge.innerHTML = SVG.clock + '<span>ยังไม่ได้ส่งประจำสัปดาห์ (' + F.escapeHtml(wkRange) + ')</span>';
      wkStatusBadge.className = 'wl-badge wl-badge-warning';
      wkStatusBadge.textContent = 'ยังไม่ส่งสัปดาห์นี้';
    }

    var emps = d.employees || [];
    var pendingTotal = (d.pendingCounts && d.pendingCounts.total) || 0;
    $('branch-hero-metric').textContent = emps.length + ' คน · ' + pendingTotal + ' รายการรออนุมัติ';

    // Alert strip: letters waiting signed + pending counts
    var alertParts = [];
    var waitingSigned = d.lettersWaitingSigned || [];
    if (waitingSigned.length > 0) {
      var listHtml = waitingSigned
        .map(function (st) {
          var empRow = emps.find(function (e) {
            return e.salary_code === st.salary_code;
          });
          var label =
            (empRow ? empRow.name : st.salary_code) +
            ' · ' +
            (F.STEP_LABELS[st.code] || st.code) +
            (st.memo_no ? ' (' + st.memo_no + ')' : '');
          return (
            '<div style="display:flex; align-items:center; justify-content:space-between; gap:8px; flex-wrap:wrap; margin-top:6px;">' +
            '<span class="wl-hint tabular">' +
            F.escapeHtml(label) +
            '</span>' +
            '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-upload-signed="' +
            st.id +
            '">' +
            SVG.upload +
            '<span>อัปโหลดฉบับเซ็น (รูป/PDF)</span></button>' +
            '</div>'
          );
        })
        .join('');
      alertParts.push(
        '<div class="wl-glass wl-action-card" style="flex-direction:column; align-items:stretch;">' +
          '<div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">' +
          '<strong style="font-size:var(--text-ui);">ใบเตือนรออัปโหลดฉบับเซ็นรับทราบ</strong>' +
          '<span class="wl-badge wl-badge-danger tabular">ค้าง ' +
          waitingSigned.length +
          ' ฉบับ</span>' +
          '</div>' +
          listHtml +
          '</div>',
      );
    } else {
      alertParts.push(
        '<div class="wl-glass wl-action-card">' +
          '<div><div style="font-weight:600; font-size:var(--text-ui);">ใบเตือนรออัปโหลดฉบับเซ็น</div>' +
          '<div class="wl-hint">ไม่มีใบเตือนค้างอัปโหลดในขณะนี้</div></div>' +
          '<span class="wl-badge wl-badge-success">ครบถ้วน</span></div>',
      );
    }

    var pc = d.pendingCounts || { pending1: 0, pending2: 0, returned: 0, total: 0 };
    alertParts.push(
      '<div class="wl-glass wl-action-card">' +
        '<div><div style="font-weight:600; font-size:var(--text-ui);">รายการรออนุมัติ / ส่งกลับ (ยังไม่รวมยอด)</div>' +
        '<div class="wl-hint tabular">รอขั้น 1: ' +
        pc.pending1 +
        ' · รอขั้น 2: ' +
        pc.pending2 +
        ' · ส่งกลับแก้ไข: ' +
        pc.returned +
        '</div></div>' +
        '<span class="wl-badge ' +
        (pc.total > 0 ? 'wl-badge-warning' : 'wl-badge-success') +
        ' tabular">รอดำเนินการ ' +
        pc.total +
        '</span></div>',
    );
    $('branch-alert-strip').innerHTML = alertParts.join('');

    // Filter employees
    var filtered = emps.filter(function (e) {
      if (state.staffFilter === 'risk') {
        return e.pointsToNext !== null && e.pointsToNext <= 10;
      }
      if (state.staffFilter === 'card') {
        return e.card && e.card.card !== 'NONE';
      }
      if (state.staffFilter === 'pending') {
        return Number(e.pendingCount || 0) > 0;
      }
      return true;
    });

    var container = $('branch-staff-container');
    if (!filtered.length) {
      container.innerHTML =
        '<div class="wl-glass wl-empty-state"><div>ไม่พบรายชื่อพนักงานตามเงื่อนไขที่กรอง</div></div>';
      return;
    }

    if (isDesktopShellB()) {
      // Shell B desktop: high-density responsive table
      var rowsHtml = filtered
        .map(function (e) {
          var pct = Math.min(100, Number(e.deductedYear || 0));
          var fillCls = pct >= 60 ? 'is-danger' : pct >= 35 ? 'is-warn' : '';
          var nextTxt = e.nextStep
            ? (F.STEP_LABELS[e.nextStep.code] || e.nextStep.code) + ' (อีก ' + e.pointsToNext + ')'
            : 'ครบทุกขั้นแล้ว';
          return (
            '<div class="wl-table-row">' +
            '<div>' +
            '<div style="font-weight:700;">' +
            F.escapeHtml(e.name) +
            '</div>' +
            '<div class="wl-hint tabular">' +
            F.escapeHtml(e.salary_code) +
            ' · ' +
            F.escapeHtml(e.position || F.EMP_TYPE_LABELS[e.type] || e.type) +
            (e.pendingCount ? ' · รอดำเนินการ ' + e.pendingCount : '') +
            '</div>' +
            '</div>' +
            '<div>' +
            '<div class="tabular"><strong>' +
            e.deductedYear +
            ' / 100</strong> <span class="wl-hint">· ' +
            F.escapeHtml(nextTxt) +
            '</span></div>' +
            '<div class="wl-meter-track" style="max-width:160px; margin-top:4px;"><div class="wl-meter-fill ' +
            fillCls +
            '" style="width:' +
            pct +
            '%;"></div></div>' +
            '</div>' +
            '<div style="display:flex; flex-wrap:wrap; gap:6px; align-items:center;">' +
            renderCardBadge(e.card, e.emergencyYear) +
            '<span class="wl-hint tabular">รอบนี้ ' +
            e.emergencyThisCycle +
            '</span>' +
            '</div>' +
            '<div>' +
            '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-open-staff="' +
            F.escapeHtml(e.salary_code) +
            '">ดูประวัติ / OTP</button>' +
            (canAccessAdmin(state.viewer) ? ' ' + '<button type="button" class="wl-btn wl-btn-danger-soft wl-btn-sm" data-resign-staff="' +
            F.escapeHtml(e.salary_code) +
            '">แจ้งลาออก</button>' : '') +
            '</div>' +
            '</div>'
          );
        })
        .join('');

      container.innerHTML =
        '<div class="wl-glass wl-table-card">' +
        '<div class="wl-table-toolbar">' +
        '<h2 class="wl-h2">ตารางคะแนนพนักงาน (' +
        filtered.length +
        ' คน)</h2>' +
        '<span class="wl-badge wl-badge-primary">คลิก "ดูประวัติ / OTP" เพื่อตรวจรายการและแก้ไข</span>' +
        '</div>' +
        '<div class="wl-table-head" aria-hidden="true">' +
        '<span>พนักงาน / ตำแหน่ง</span>' +
        '<span>วินัยสะสมและขั้นถัดไป</span>' +
        '<span>แต้มฉุกเฉินและการ์ด</span>' +
        '<span>การดำเนินการ</span>' +
        '</div>' +
        rowsHtml +
        '</div>';
    } else {
      // Shell A (all < 1024px + branch/dept desktop): bento glass cards
      var cardsHtml = filtered
        .map(function (e) {
          var pct = Math.min(100, Number(e.deductedYear || 0));
          var fillCls = pct >= 60 ? 'is-danger' : pct >= 35 ? 'is-warn' : '';
          var nextBadge = e.nextStep
            ? '<span class="wl-badge ' +
              (e.pointsToNext <= 5 ? 'wl-badge-danger' : e.pointsToNext <= 15 ? 'wl-badge-warning' : 'wl-badge-primary') +
              ' tabular">ขั้นถัดไป: ' +
              F.escapeHtml(F.STEP_LABELS[e.nextStep.code] || e.nextStep.code) +
              ' (อีก ' +
              e.pointsToNext +
              ' คะแนน)</span>'
            : '<span class="wl-badge wl-badge-danger">ถึงขั้นสูงสุดแล้ว</span>';
          var pendBadge =
            e.pendingCount > 0
              ? '<span class="wl-badge wl-badge-warning tabular">รอดำเนินการ ' + e.pendingCount + ' รายการ</span>'
              : '';
          return (
            '<article class="wl-glass wl-staff-card">' +
            '<div class="wl-staff-top">' +
            '<div>' +
            '<div class="wl-staff-name">' +
            F.escapeHtml(e.name) +
            '</div>' +
            '<div class="wl-staff-meta tabular">รหัส ' +
            F.escapeHtml(e.salary_code) +
            ' · ' +
            F.escapeHtml(e.position || F.EMP_TYPE_LABELS[e.type] || e.type) +
            (e.start_date ? ' · เริ่มงาน ' + F.formatThaiDate(e.start_date) : '') +
            '</div>' +
            '</div>' +
            '<div class="wl-score-pill">' +
            '<div class="wl-score-num tabular">' +
            e.deductedYear +
            ' <span class="wl-hint">/ 100</span></div>' +
            '<div class="wl-hint">หักสะสมปีนี้</div>' +
            '</div>' +
            '</div>' +
            '<div class="wl-meter-track"><div class="wl-meter-fill ' +
            fillCls +
            '" style="width:' +
            pct +
            '%;"></div></div>' +
            '<div style="display:flex; flex-wrap:wrap; gap:6px;">' +
            nextBadge +
            renderCardBadge(e.card, e.emergencyYear) +
            pendBadge +
            '</div>' +
            '<div class="wl-staff-foot">' +
            '<span class="wl-hint tabular">แต้มฉุกเฉินรอบนี้: ' +
            e.emergencyThisCycle +
            ' แต้ม</span>' +
            '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-open-staff="' +
            F.escapeHtml(e.salary_code) +
            '">ดูประวัติ / แก้ไข OTP</button>' +
            (canAccessAdmin(state.viewer) ? '<button type="button" class="wl-btn wl-btn-danger-soft wl-btn-sm" data-resign-staff="' +
            F.escapeHtml(e.salary_code) +
            '">แจ้งลาออก</button>' : '') +
            '</div>' +
            '</article>'
          );
        })
        .join('');
      container.innerHTML = '<div class="wl-staff-grid">' + cardsHtml + '</div>';
    }
  }

  // Admin: mark an employee as resigned (inactive). Scores, history and queued letters stay.
  function openResignModal(salaryCode) {
    var emps = (state.branchDash && state.branchDash.employees) || [];
    var e = emps.find(function (x) {
      return x.salary_code === salaryCode;
    });
    var name = e ? e.name : salaryCode;
    var body = openModal(
      'แจ้งพนักงานลาออก',
      name + ' · รหัส ' + salaryCode,
      '<div class="wl-notice wl-notice-warning">พนักงานจะไม่แสดงในรายชื่อสาขาและบันทึกคะแนนเพิ่มไม่ได้ ' +
        'คะแนนและประวัติเดิมยังเก็บไว้ครบ ใบเตือนที่ขึ้นคิวไว้ยังออกเลขเก็บเป็นประวัติได้</div>' +
        '<div class="wl-field"><label class="wl-label" for="inp-resign-day">วันทำงานวันสุดท้าย</label>' +
        '<input type="date" id="inp-resign-day" class="wl-input" value="' + F.bangkokTodayIso() + '" /></div>' +
        '<div class="wl-field"><label class="wl-label" for="inp-resign-note">หมายเหตุ (ถ้ามี)</label>' +
        '<textarea id="inp-resign-note" class="wl-textarea" maxlength="500"></textarea></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-resign-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-danger" id="btn-resign-ok">ยืนยันลาออก</button>' +
        '</div>',
    );
    body.querySelector('#btn-resign-cancel').addEventListener('click', closeModal);
    var ok = body.querySelector('#btn-resign-ok');
    ok.addEventListener('click', async function () {
      setBtnBusy(ok, true, 'กำลังบันทึก...');
      try {
        await Api.callApi('emp.resign', {
          salary_code: salaryCode,
          last_day: body.querySelector('#inp-resign-day').value || null,
          note: body.querySelector('#inp-resign-note').value,
        });
        closeModal();
        showToast('บันทึกพนักงานลาออกแล้ว: ' + name);
        await refreshBranchDashboard();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
        setBtnBusy(ok, false);
      }
    });
  }

  function downloadBlob(blob, name) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      URL.revokeObjectURL(a.href);
      a.remove();
    }, 1500);
  }

  // Export every employee's remaining score. Not logged as the year-end submission (export.record).
  function handleExportScore() {
    // Unit and year come from the loaded data, so the label cannot disagree with the rows
    var d = state.branchDash;
    if (!d) return;
    try {
      var blob = Excel.exportScoreFile(d.employees, {
        branch: d.unit.code,
        year: d.score_year,
        by: state.viewer.n,
      });
      downloadBlob(blob, 'คะแนนพนักงาน_' + d.unit.code + '_' + (d.score_year + 543) + '.xlsx');
      showToast('ส่งออกคะแนนพนักงาน ' + d.unit.code + ' เรียบร้อย');
    } catch (err) {
      showToast(err.message || 'ส่งออกไฟล์ไม่สำเร็จ');
    }
  }

  // Export year-end Excel file (นำส่ง <BBBB>)
  async function handleExportYear(btn) {
    if (!state.activeUnit || !state.branchDash) return;
    setBtnBusy(btn, true, 'กำลังส่งออก...');
    try {
      var range = F.scoreYearRange(state.scoreYear);
      var results = await Promise.all([
        Api.callApi('evt.list', {
          branch: state.activeUnit,
          from: range.from,
          to: range.to,
          status: 'ACTIVE',
        }),
        Api.callApi('export.record', {
          branch: state.activeUnit,
          score_year: state.scoreYear,
        }),
      ]);
      var summaryRows = Excel.summarizeMonthlyEmergency(
        state.branchDash.employees || [],
        results[0].items || [],
        state.scoreYear,
      );
      var blob = Excel.exportYearFile(summaryRows, {
        branch: state.activeUnit,
        year: state.scoreYear,
        by: results[1].by || state.viewer.n,
        at: results[1].at,
      });
      downloadBlob(blob, 'นำส่ง_' + state.activeUnit + '_' + (state.scoreYear + 543) + '.xlsx');
      showToast('ส่งออกไฟล์นำส่ง ' + (state.scoreYear + 543) + ' เรียบร้อย');
    } catch (err) {
      showToast(err.message || 'ส่งออกไฟล์ไม่สำเร็จ');
    } finally {
      setBtnBusy(btn, false);
    }
  }

  // ---------------------------------------------------------------------------
  // Record report (audit): who recorded what, with filters and Excel export
  // ---------------------------------------------------------------------------
  var REPORT_MAX_ROWS = 200;

  async function refreshReport() {
    $('rp-table').innerHTML = '<div class="wl-empty-state">กำลังโหลดรายการ...</div>';
    $('btn-rp-export').disabled = true;
    // shortcut: loads every record the viewer may see and filters here (the API only filters by
    // incident date), add a recorded_at filter to ded.list / evt.list once this gets slow
    var res = await Promise.all([
      Api.callApi('ded.list', {}),
      Api.callApi('evt.list', {}),
      Api.callApi('emp.list', {}),
    ]);
    var deds = res[0].items || [];
    var names = {};
    (res[2].items || []).forEach(function (e) {
      names[e.salary_code] = [e.title, e.first_name, e.last_name].filter(Boolean).join(' ');
    });
    var years = deds.map(function (d) { return d.rule_year; }).filter(function (y, i, all) {
      return all.indexOf(y) === i;
    });
    var rules = {};
    (await Promise.all(years.map(loadRulesForYear))).forEach(function (items, i) {
      items.forEach(function (r) {
        rules[years[i] + '|' + r.code] = r.text;
      });
    });
    state.report.rows = Excel.buildRecordRows(deds, res[1].items, names, rules);

    var f = state.report.filter;
    if (!f.from && !f.to) {
      f.to = F.bangkokTodayIso();
      f.from = F.bangkokTodayIso(Date.now() - 29 * 86400000);
    }
    $('inp-rp-from').value = f.from;
    $('inp-rp-to').value = f.to;
    mountReportPickers();
    renderReport();
  }

  function mountReportPickers() {
    function distinct(key, label) {
      var seen = {};
      state.report.rows.forEach(function (r) {
        if (!seen[r[key]]) seen[r[key]] = { value: r[key], label: label(r) };
      });
      return Object.keys(seen).sort().map(function (k) { return seen[k]; });
    }
    function mount(key, options, searchable) {
      mountPastelSelect($('ps-rp-' + key), {
        id: 'rp-' + key,
        labelId: 'lbl-rp-' + key,
        searchable: searchable,
        value: state.report.filter[key],
        options: options,
        onChange: function (val) {
          state.report.filter[key] = val;
          renderReport();
        },
      });
    }
    var all = [{ value: '', label: 'ทั้งหมด' }];
    mount('unit', all.concat(state.units.map(function (u) {
      return { value: u.code, label: unitLabel(u) };
    })), true);
    mount('salary_code', all.concat(distinct('salary_code', function (r) {
      return (r.name ? r.name + ' · ' : '') + r.salary_code;
    })), true);
    mount('recorded_by', all.concat(distinct('recorded_by', function (r) { return r.recorded_by; })), true);
    mount('kind', all.concat(Object.keys(Excel.RECORD_KIND_LABELS).map(function (k) {
      return { value: k, label: Excel.RECORD_KIND_LABELS[k] };
    })), false);
    mount('dateField', [
      { value: 'recorded_date', label: 'วันที่บันทึก' },
      { value: 'incident_date', label: 'วันที่เกิดเหตุ' },
    ], false);
  }

  function renderReport() {
    var rows = Excel.filterRecords(state.report.rows, state.report.filter);
    $('btn-rp-export').disabled = !rows.length;
    var html = rows.slice(0, REPORT_MAX_ROWS).map(function (r) {
      var isDed = r.kind === 'DEDUCTION';
      return (
        '<div class="wl-table-row">' +
        '<div><div style="font-weight:700;">' + F.escapeHtml(r.name || r.salary_code) + '</div>' +
        '<div class="wl-hint tabular">' + F.escapeHtml(r.salary_code + ' · ' + r.unit_code) + '</div></div>' +
        '<div><span class="wl-badge ' + (isDed ? 'wl-badge-warning' : 'wl-badge-primary') + '">' +
        Excel.RECORD_KIND_LABELS[r.kind] + '</span>' +
        '<div class="wl-hint tabular" style="margin-top:4px;">เกิดเหตุ ' + F.formatThaiDate(r.incident_date) + ' · ' +
        (isDed ? '-' + r.points + '&nbsp;คะแนน' : r.days + '&nbsp;วัน') + '</div></div>' +
        '<div style="font-size:var(--text-ui); overflow-wrap:anywhere;">' + F.escapeHtml(r.detail || '-') +
        (r.rule ? '<div class="wl-hint">' + F.escapeHtml(r.rule) + '</div>' : '') + '</div>' +
        '<div><div style="font-weight:600;">' + F.escapeHtml(r.recorded_by) + '</div>' +
        '<div class="wl-hint tabular">' + F.formatThaiDateTime(r.recorded_at) + '</div>' +
        '<div class="wl-hint">' + F.escapeHtml(F.STATUS_LABELS[r.status] || r.status) +
        (r.imported ? ' · ยกมาจากระบบเดิม' : '') + '</div>' + ackBadge(r.ack) + '</div>' +
        '</div>'
      );
    }).join('');
    $('rp-table').innerHTML =
      '<div class="wl-table-toolbar"><h2 class="wl-h2 tabular">พบ ' + rows.length + ' รายการ</h2>' +
      (rows.length > REPORT_MAX_ROWS
        ? '<span class="wl-hint">แสดง ' + REPORT_MAX_ROWS + ' รายการแรก · ไฟล์ Excel ได้ครบทุกรายการ</span>'
        : '') +
      '</div>' +
      (rows.length
        ? '<div class="wl-table-head"><span>พนักงาน / สาขา</span><span>ประเภท</span><span>รายละเอียด</span><span>ผู้บันทึก</span></div>' + html
        : '<div class="wl-empty-state">ไม่พบรายการตามตัวกรองที่เลือก</div>');
  }

  function ackBadge(a) {
    return a ? '<div style="margin-top:4px;"><span class="wl-badge wl-badge-' + a.tone + '">' + F.escapeHtml(a.text) + '</span></div>' : '';
  }

  function handleExportReport() {
    var f = state.report.filter;
    try {
      var blob = Excel.exportRecordFile(Excel.filterRecords(state.report.rows, f), {
        by: state.viewer.n,
        filters: [
          (f.dateField === 'incident_date' ? 'วันที่เกิดเหตุ ' : 'วันที่บันทึก ') +
            (f.from ? F.formatThaiDate(f.from) : 'เริ่มต้น') + ' - ' + (f.to ? F.formatThaiDate(f.to) : 'ล่าสุด'),
          'สาขา: ' + (f.unit || 'ทั้งหมด'),
          'พนักงาน: ' + (f.salary_code || 'ทั้งหมด'),
          'ประเภท: ' + (Excel.RECORD_KIND_LABELS[f.kind] || 'ทั้งหมด'),
          'ผู้บันทึก: ' + (f.recorded_by || 'ทั้งหมด'),
        ].join(' | '),
      });
      downloadBlob(blob, 'รายงานบันทึกรายการ_' + (f.from || 'all') + '_' + (f.to || 'all') + '.xlsx');
      showToast('ส่งออกรายงานเรียบร้อย');
    } catch (err) {
      showToast(err.message || 'ส่งออกไฟล์ไม่สำเร็จ');
    }
  }

  // ---------------------------------------------------------------------------
  // Screen 2: Record Deduction / Emergency Event
  // ---------------------------------------------------------------------------
  function renderRecordFormPickers(rules, unitObj) {
    var activeUnits = state.units.filter(function (u) {
      return u.active !== false;
    });
    var showRecUnit = activeUnits.length > 1;
    $('wrap-rec-unit').hidden = !showRecUnit;

    if (showRecUnit) {
      mountPastelSelect($('ps-rec-unit'), {
        id: 'rec-unit',
        searchable: true,
        labelId: 'lbl-rec-unit',
        value: state.rec.unitCode,
        options: activeUnits.map(function (u) {
          return {
            value: u.code,
            label: unitLabel(u),
            desc: u.kind === 'DEPT' ? 'แผนกสำนักงานใหญ่' : u.brand || 'สาขา',
          };
        }),
        onChange: function (val) {
          state.rec.unitCode = val;
          loadRecordContext().catch(function (e) {
            showToast(e.message);
          });
        },
      });
    }

    mountPastelSelect($('ps-rec-emp'), {
      id: 'rec-emp',
      searchable: true,
      labelId: 'lbl-rec-emp',
      value: state.rec.salaryCode,
      placeholder: 'เลือกพนักงาน...',
      options: state.rec.employees.map(function (e) {
        return {
          value: e.salary_code,
          label: e.name + ' (' + e.salary_code + ')',
          desc:
            (e.position || F.EMP_TYPE_LABELS[e.type] || e.type) +
            ' · หักสะสมปีนี้ ' +
            e.deductedYear +
            ' คะแนน',
        };
      }),
      onChange: function (val) {
        state.rec.salaryCode = val;
        $('field-rec-emp').classList.remove('has-error');
        updateRecordImpact(rules, unitObj);
      },
    });

    mountMultiSelect($('ps-rec-rule'), {
      id: 'rec-rule',
      labelId: 'lbl-rec-rule',
      values: state.rec.ruleCodes,
      placeholder: 'เลือกหัวข้อระเบียบ (เลือกได้หลายข้อ)...',
      options: (rules || []).map(function (r) {
        return {
          value: r.code,
          label: r.code + ' · ' + r.text,
          desc: r.points + ' คะแนน' + (r.per_day ? ' / วัน (คำนวณตามจำนวนวัน)' : ' / ครั้ง'),
        };
      }),
      onChange: function (vals) {
        state.rec.ruleCodes = vals;
        $('wrap-rec-rule').classList.remove('has-error');
        updateRecordModeVisibility(rules);
        updateRecordImpact(rules, unitObj);
      },
    });

    updateRecordModeVisibility(rules);
  }

  function updateRecordModeVisibility(rules) {
    var isEmg = state.rec.mode === 'emergency';
    var also = Boolean($('chk-rec-also').checked);
    var curRule = (rules || []).find(function (r) {
      return state.rec.ruleCodes.indexOf(r.code) !== -1 && r.per_day;
    });

    var segs = document.querySelectorAll('[data-rec-mode]');
    for (var i = 0; i < segs.length; i++) {
      segs[i].setAttribute('aria-pressed', segs[i].getAttribute('data-rec-mode') === state.rec.mode ? 'true' : 'false');
    }

    $('wrap-rec-also').hidden = !isEmg;
    $('wrap-rec-rule').hidden = isEmg && !also;
    $('wrap-rec-days').hidden = !isEmg && !(curRule && curRule.per_day);
    $('lbl-rec-date').textContent = isEmg ? 'วันที่เริ่มเหตุการณ์ฉุกเฉิน' : 'วันที่เกิดเหตุ';
    $('lbl-rec-days').textContent = isEmg ? 'จำนวนวันลา / เปลี่ยนกะ' : 'จำนวนวัน (คำนวณคะแนนต่อวัน)';
    $('inp-rec-days').step = isEmg ? '0.5' : '1';
    $('inp-rec-days').min = isEmg ? '0.5' : '1';
    $('lbl-rec-reason').textContent = isEmg
      ? 'สาเหตุเหตุการณ์ฉุกเฉิน (เช่น ลาป่วยมีใบรับรองแพทย์)'
      : 'รายละเอียดเหตุผล (แสดงบนใบเตือนว่า "เนื่องจาก...")';
  }

  function updateRecordImpact(rules, unitObj) {
    var emp = state.rec.employees.find(function (e) {
      return e.salary_code === state.rec.salaryCode;
    });
    var picked = (rules || []).filter(function (r) {
      return state.rec.ruleCodes.indexOf(r.code) !== -1;
    });
    var days = Number($('inp-rec-days').value || 1);
    var isEmg = state.rec.mode === 'emergency';
    var also = Boolean($('chk-rec-also').checked);
    var incDate = $('inp-rec-date').value || state.todayIso;
    var yr = F.isValidIsoDate(incDate) ? F.scoreYear(incDate) : state.scoreYear;

    $('record-subtitle').textContent =
      'หน่วยงาน ' + (state.rec.unitCode || '-') + ' · ปีคะแนน ' + (yr + 543) + ' · ' + wfSummary(unitObj);
    $('impact-wf-desc').textContent = isEmg
      ? 'เหตุการณ์ฉุกเฉินนับแต้มทันทีเมื่อบันทึก' + (also ? ' (รายการหักคะแนนวินัยที่พ่วงจะเดินตาม: ' + wfSummary(unitObj) + ')' : '')
      : wfSummary(unitObj);

    if (!emp) {
      $('impact-pts').textContent = '-';
      $('impact-range').textContent = 'ยังไม่ได้เลือกพนักงาน';
      $('impact-bar').style.width = '0%';
      $('impact-step-wrap').innerHTML = '';
      return;
    }

    if (isEmg && !also) {
      $('impact-label').textContent = 'เหตุการณ์ฉุกเฉิน (สูตร 2n - 1 ต่อรอบเงินเดือน)';
      $('impact-pts').textContent = '+1 เหตุการณ์';
      $('impact-range').textContent =
        'แต้มฉุกเฉินปีนี้ปัจจุบัน ' + emp.emergencyYear + ' แต้ม (รอบนี้ ' + emp.emergencyThisCycle + ' แต้ม)';
      $('impact-bar').style.width = Math.min(100, emp.emergencyYear * 3.5) + '%';
      $('impact-bar').className = 'wl-meter-fill';
      $('impact-step-wrap').innerHTML =
        '<span class="wl-badge wl-badge-primary">ระบบคำนวณแต้มฉุกเฉินและการ์ดโบนัสอัตโนมัติบนเซิร์ฟเวอร์</span>';
      return;
    }

    var pts = picked.reduce(function (sum, r) {
      return sum + F.deductionPoints(r, Math.max(1, Math.ceil(days)));
    }, 0);
    var before = Number(emp.deductedYear || 0);
    var after = before + pts;
    $('impact-label').textContent =
      'คะแนนที่ระบบคำนวณตามระเบียบ ' +
      picked
        .map(function (r) {
          return r.code;
        })
        .join(' + ');
    $('impact-pts').textContent = '-' + pts + ' คะแนน';
    $('impact-range').textContent = 'สะสมปี ' + (yr + 543) + ': ' + before + ' -> ' + after + ' คะแนน';
    $('impact-bar').style.width = Math.min(100, after) + '%';
    $('impact-bar').className = 'wl-meter-fill ' + (after >= 60 ? 'is-danger' : after >= 35 ? 'is-warn' : '');

    var crossed = F.stepsFor(emp.type).filter(function (s) {
      return s.threshold > before && s.threshold <= after;
    });
    if (crossed.length > 0) {
      $('impact-step-wrap').innerHTML = crossed
        .map(function (s) {
          return (
            '<span class="wl-badge wl-badge-danger" style="white-space:normal;">จะเข้าคิวเมื่ออนุมัติครบ: ' +
            F.escapeHtml(F.STEP_LABELS[s.code] || s.code) +
            ' (เกณฑ์ ' +
            s.threshold +
            ')</span>'
          );
        })
        .join(' ');
    } else {
      var next = F.stepsFor(emp.type).find(function (s) {
        return s.threshold > after;
      });
      $('impact-step-wrap').innerHTML = next
        ? '<span class="wl-badge wl-badge-primary tabular">อีก ' +
          (next.threshold - after) +
          ' คะแนน ถึง ' +
          F.escapeHtml(F.STEP_LABELS[next.code] || next.code) +
          '</span>'
        : '<span class="wl-badge wl-badge-warning">ถึงขั้นสูงสุดของประเภทพนักงานนี้แล้ว</span>';
    }
  }

  function renderRecordFileList() {
    var host = $('rec-file-list');
    if (!state.rec.files.length) {
      host.innerHTML = '';
      return;
    }
    host.innerHTML = state.rec.files
      .map(function (f, idx) {
        return (
          '<div class="wl-file-chip">' +
          SVG.paperclip +
          '<span>' +
          F.escapeHtml(f.name) +
          ' (' +
          F.formatBytes(f.size) +
          ')</span>' +
          '<button type="button" class="wl-file-remove" data-rm-file="' +
          idx +
          '" aria-label="ลบไฟล์ ' +
          F.escapeHtml(f.name) +
          '">' +
          SVG.x +
          '</button>' +
          '</div>'
        );
      })
      .join('');
  }

  function addRecordFiles(fileList) {
    for (var i = 0; i < fileList.length; i++) {
      var f = fileList[i];
      if (f.size > Api.MAX_FILE_BYTES) {
        showToast('ไฟล์ ' + f.name + ' มีขนาดเกิน 10 MB');
        continue;
      }
      state.rec.files.push(f);
    }
    renderRecordFileList();
  }

  /** Admin/Audit only: true when a linked LINE account will get the card, else asks first (save again with skipLineCheck). */
  async function confirmLineReach() {
    var linked = null;
    var isBranch = true;
    try {
      var res = await Api.callApi('ded.lineCheck', { salary_code: state.rec.salaryCode });
      linked = res.linked;
      isBranch = res.isBranch;
    } catch (_err) {
      linked = null; // the check must not stop the save; ask as if it could not be verified
    }
    if (linked > 0) return true;
    var body = openModal(
      linked === null
        ? 'ตรวจสอบการผูก LINE ไม่ได้'
        : isBranch
          ? 'สาขานี้ยังไม่มีบัญชีที่ผูก LINE ที่ JT'
          : 'พนักงานท่านนี้ยังไม่ผูก LINE ที่ JT',
      '',
      '<div class="wl-notice wl-notice-warning">' +
        (linked === null
          ? 'เชื่อมต่อ Job Tracker ไม่ได้ในขณะนี้ ถ้าบันทึกตอนนี้ LINE อาจส่งไม่ถึงพนักงาน'
          : 'ถ้าบันทึกตอนนี้ คะแนนมีผลตามปกติ แต่จะไม่มี LINE ให้พนักงานกดยืนยัน') +
        '</div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px; flex-wrap:wrap;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-line-back">กลับไปแก้ไข</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="btn-line-go">' +
        (linked === null ? 'บันทึกต่อ' : 'บันทึกโดยไม่ส่ง LINE') +
        '</button></div>',
    );
    body.querySelector('#btn-line-back').addEventListener('click', closeModal);
    body.querySelector('#btn-line-go').addEventListener('click', function () {
      closeModal();
      submitRecord(true);
    });
    return false;
  }

  /** The same person, date and rule is already on record: save again only if the user says it is a separate incident. */
  function openDuplicateModal(message, onConfirm) {
    var body = openModal(
      'อาจเป็นรายการซ้ำ',
      '',
      '<div class="wl-notice wl-notice-warning">' + F.escapeHtml(message) + '</div>' +
        '<div class="wl-hint">ถ้าเป็นเหตุการณ์เดียวกัน ไม่ต้องบันทึกอีก เพราะคะแนนจะถูกหักสองครั้ง</div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px; flex-wrap:wrap;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-dup-back">กลับไปแก้ไข</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="btn-dup-go">คนละเหตุการณ์ บันทึกต่อ</button></div>',
    );
    body.querySelector('#btn-dup-back').addEventListener('click', closeModal);
    body.querySelector('#btn-dup-go').addEventListener('click', function () {
      closeModal();
      onConfirm();
    });
  }

  /** Uploads each { kind, id, file, opId }; returns the ones that failed. */
  async function uploadEvidence(jobs) {
    var failed = [];
    for (var i = 0; i < jobs.length; i++) {
      try {
        await Api.uploadFile(jobs[i].kind, jobs[i].id, jobs[i].file, { opId: jobs[i].opId });
      } catch (_err) {
        failed.push(jobs[i]);
      }
    }
    return failed;
  }

  /** The record is saved, only its files are missing: retry the files, never the record. */
  function openUploadRetryModal(jobs) {
    var names = jobs.map(function (j) { return j.file.name; }).filter(function (n, i, all) { return all.indexOf(n) === i; });
    var body = openModal(
      'บันทึกคะแนนแล้ว แต่แนบไฟล์ไม่สำเร็จ',
      '',
      '<div class="wl-notice wl-notice-warning">รายการถูกบันทึกเรียบร้อยแล้ว ไม่ต้องบันทึกใหม่ ไฟล์ที่ยังไม่ได้แนบ: ' +
        F.escapeHtml(names.join(', ')) + '</div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px; flex-wrap:wrap;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-up-skip">ปิดโดยไม่แนบ</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="btn-up-retry">ลองแนบอีกครั้ง</button></div>',
    );
    body.querySelector('#btn-up-skip').addEventListener('click', closeModal);
    var retry = body.querySelector('#btn-up-retry');
    retry.addEventListener('click', async function () {
      setBtnBusy(retry, true, 'กำลังแนบไฟล์...');
      jobs = await uploadEvidence(jobs);
      setBtnBusy(retry, false);
      if (jobs.length) {
        showToast('ยังแนบไฟล์ไม่สำเร็จ กรุณาลองอีกครั้ง');
        return;
      }
      closeModal();
      showToast('แนบไฟล์เรียบร้อย');
    });
  }

  function handleRecordSubmit(ev) {
    ev.preventDefault();
    submitRecord(false);
  }

  // allowDup: rule codes the user confirmed as separate incidents
  async function submitRecord(skipLineCheck, allowDup) {
    allowDup = allowDup || [];
    var savingCode = '';
    var empField = $('field-rec-emp');
    var dateField = $('field-rec-date');
    var reasonField = $('field-rec-reason');
    empField.classList.remove('has-error');
    dateField.classList.remove('has-error');
    reasonField.classList.remove('has-error');

    var isEmg = state.rec.mode === 'emergency';
    var also = Boolean($('chk-rec-also').checked);
    var incDate = $('inp-rec-date').value;
    var reason = $('inp-rec-reason').value.trim();
    var days = Number($('inp-rec-days').value || 1);

    var valid = true;
    if (!state.rec.salaryCode) {
      empField.classList.add('has-error');
      valid = false;
    }
    if (!F.isValidIsoDate(incDate)) {
      dateField.classList.add('has-error');
      valid = false;
    }
    if (!reason) {
      reasonField.classList.add('has-error');
      valid = false;
    }
    var codes = state.rec.ruleCodes.slice();
    if ((!isEmg || also) && !codes.length) {
      $('wrap-rec-rule').classList.add('has-error');
      valid = false;
    }
    if (!valid) return;

    var submitBtn = $('btn-rec-submit');
    setBtnBusy(submitBtn, true, 'กำลังบันทึก...');
    try {
      var central = state.viewer.jtRole === 'ADMIN' || state.viewer.jtRole === 'AUDIT';
      if (central && codes.length && (!isEmg || also) && !skipLineCheck && !(await confirmLineReach())) return;
      var owners = []; // every created record gets the same evidence files
      function create(action, payload, code) {
        savingCode = code;
        var key = action + JSON.stringify(payload);
        if (!state.rec.opIds[key]) state.rec.opIds[key] = Api.makeUuid();
        payload.op_id = state.rec.opIds[key];
        if (allowDup.indexOf(code) !== -1) payload.allow_duplicate = true;
        return Api.callApi(action, payload);
      }
      var dedCodes = isEmg ? (also ? codes.slice(1) : []) : codes;

      if (isEmg) {
        var payload = {
          salary_code: state.rec.salaryCode,
          start_date: incDate,
          days: days,
          cause: reason,
        };
        if (also && codes[0]) {
          payload.alsoDeduct = {
            rule_code: codes[0],
            days: Math.max(1, Math.ceil(days)),
            reason: reason,
          };
        }
        var evtRes = await create('evt.create', payload, also ? codes[0] : '');
        owners.push({ kind: 'EVENT', id: evtRes.event.id });
      }
      for (var c = 0; c < dedCodes.length; c++) {
        var dedRes = await create('ded.create', {
          salary_code: state.rec.salaryCode,
          incident_date: incDate,
          rule_code: dedCodes[c],
          days: Math.max(1, Math.round(days)),
          reason: reason,
        }, dedCodes[c]);
        owners.push({ kind: 'DEDUCTION', id: dedRes.deduction.id });
      }

      // Upload attached evidence files to private Storage
      var jobs = [];
      owners.forEach(function (o) {
        state.rec.files.forEach(function (f) {
          jobs.push({ kind: o.kind, id: o.id, file: f, opId: Api.makeUuid() });
        });
      });
      var failed = await uploadEvidence(jobs);

      // The records are saved: always clear the draft, even when a file failed
      state.rec.opIds = {};
      state.rec.ruleCodes = [];
      state.rec.files = [];
      $('inp-rec-reason').value = '';
      $('chk-rec-also').checked = false;
      renderRecordFileList();
      if (failed.length) openUploadRetryModal(failed);
      else showToast(owners.length > 1 ? 'บันทึกเรียบร้อย ' + owners.length + ' รายการ' : 'บันทึกรายการเรียบร้อย');
      await switchScreen('branch');
    } catch (err) {
      if (err && err.code === 'DUPLICATE_RECORD') {
        openDuplicateModal(err.message, function () {
          submitRecord(true, allowDup.concat(savingCode));
        });
        return;
      }
      showToast(err.message || 'บันทึกรายการไม่สำเร็จ');
    } finally {
      setBtnBusy(submitBtn, false);
    }
  }

  // ---------------------------------------------------------------------------
  // Screen 3: Weekly Checklist & Copy for Audit LINE Group
  // ---------------------------------------------------------------------------
  async function handleCopyWeekly(btn) {
    setBtnBusy(btn, true, 'กำลังคัดลอกและยืนยัน...');
    try {
      if (!(await refreshWeeklyMessage())) {
        showToast('ดึงข้อความไม่สำเร็จ ยังไม่ได้ยืนยันส่งประจำสัปดาห์ กรุณาลองใหม่');
        return;
      }
      var text = state.weekly.text || '';
      var copied = false;
      if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
        try {
          await navigator.clipboard.writeText(text);
          copied = true;
        } catch (_clipErr) {
          copied = false;
        }
      }

      if (!copied) {
        $('wk-fallback-wrap').hidden = false;
        var fb = $('inp-wk-fallback');
        fb.value = text;
        fb.focus();
        fb.select();
      } else {
        $('wk-fallback-wrap').hidden = true;
      }

      var rawFrom = state.weekly.from || $('inp-wk-from').value || state.todayIso;
      await Api.callApi('week.submit', {
        branch: state.activeUnit,
        week_start: F.weekStartOf(rawFrom),
        nothing: state.weekly.empty,
      });

      await refreshBranchDashboard();
      showToast(
        copied
          ? 'คัดลอกข้อความและยืนยันส่งประจำสัปดาห์เรียบร้อย'
          : 'ยืนยันส่งประจำสัปดาห์แล้ว กรุณาคัดลอกข้อความจากกล่องด้านล่าง',
      );
    } catch (err) {
      showToast(err.message || 'ส่งประจำสัปดาห์ไม่สำเร็จ');
    } finally {
      setBtnBusy(btn, false);
    }
  }

  async function handleSubmitNothing(btn) {
    setBtnBusy(btn, true, 'กำลังยืนยัน...');
    try {
      var ws = F.weekStartOf($('inp-wk-from').value || state.weekly.from || state.todayIso);
      await Api.callApi('week.submit', {
        branch: state.activeUnit,
        week_start: ws,
        nothing: true,
      });
      await refreshBranchDashboard();
      showToast('ยืนยันสัปดาห์นี้ไม่มีรายการเรียบร้อย');
    } catch (err) {
      showToast(err.message || 'ยืนยันไม่สำเร็จ');
    } finally {
      setBtnBusy(btn, false);
    }
  }

  // ---------------------------------------------------------------------------
  // Screen 4: Approval Inbox & Zone Dashboard
  // ---------------------------------------------------------------------------
  function renderApprovalScreen() {
    var z = state.zoneDash;
    if (!z) return;

    var queue = z.approvalQueue || [];
    var units = z.units || [];
    var missing = z.missingWeek || [];

    $('zone-kpi-grid').innerHTML =
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">รายการรออนุมัติของคุณ</span>' +
      '<div class="wl-kpi-num tabular">' +
      queue.length +
      '</div>' +
      '<span class="wl-hint">คลิกอนุมัติหรือส่งกลับพร้อมเหตุผล</span>' +
      '</article>' +
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">หน่วยงานในความดูแล</span>' +
      '<div class="wl-kpi-num tabular">' +
      units.length +
      '</div>' +
      '<span class="wl-hint">สาขาและแผนกที่เปิดใช้งาน</span>' +
      '</article>' +
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">ยังไม่ส่งประจำสัปดาห์</span>' +
      '<div class="wl-kpi-num tabular" style="color:' +
      (missing.length ? 'var(--color-danger-ink)' : 'var(--color-success-ink)') +
      ';">' +
      missing.length +
      '</div>' +
      '<span class="wl-hint tabular">สัปดาห์ ' +
      F.formatThaiDate(z.week.from) +
      '</span>' +
      '</article>' +
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">ใบเตือนรออัปโหลดฉบับเซ็น</span>' +
      '<div class="wl-kpi-num tabular">' +
      units.reduce(function (s, u) {
        return s + Number(u.lettersWaitingSigned || 0);
      }, 0) +
      '</div>' +
      '<span class="wl-hint">ติดตามสาขาให้ถ่ายรูปอัปโหลด</span>' +
      '</article>';

    $('zone-missing-wrap').innerHTML = missing.length
      ? '<div class="wl-notice wl-notice-danger">' +
        SVG.alert +
        '<div><strong>ยังไม่ส่งประจำสัปดาห์ (' +
        missing.length +
        ' หน่วยงาน):</strong> ' +
        F.escapeHtml(missing.join(', ')) +
        '</div></div>'
      : '<div class="wl-notice wl-notice-success">' +
        SVG.check +
        '<div>ทุกหน่วยงานในความดูแลส่งประจำสัปดาห์เรียบร้อยแล้ว</div></div>';

    var filtered = queue.filter(function (r) {
      return state.apprFilter === 'all' || r.status === state.apprFilter;
    });

    var card = $('appr-queue-card');
    if (!filtered.length) {
      card.innerHTML =
        '<div class="wl-empty-state"><div>ไม่มีรายการรออนุมัติในหมวดนี้</div></div>';
      updateBulkBar();
    } else {
      var rowsHtml = filtered
        .map(function (r) {
          var samePersonLock =
            r.status === 'PENDING_2' &&
            String(r.step1_by || '').toLowerCase() === String(state.viewer.u || '').toLowerCase();
          var checked = state.selectedApprIds.has(Number(r.id));
          return (
            '<div class="wl-table-row">' +
            '<div style="display:flex; gap:10px; align-items:flex-start;">' +
            '<input type="checkbox" class="wl-appr-chk" value="' +
            r.id +
            '"' +
            (samePersonLock ? ' disabled' : '') +
            (checked ? ' checked' : '') +
            ' aria-label="เลือกรายการ #' +
            r.id +
            '" style="width:18px; height:18px; margin-top:3px; accent-color:var(--color-primary);" />' +
            '<div>' +
            '<div style="font-weight:700;">' +
            F.escapeHtml(r.salary_code) +
            ' · ' +
            F.escapeHtml(r.unit_code) +
            '</div>' +
            '<div class="wl-hint tabular">' +
            F.formatThaiDate(r.incident_date) +
            ' · ' +
            F.escapeHtml(r.rule_code) +
            ' (-' +
            r.points +
            ' คะแนน)' +
            (r.late ? ' · บันทึกย้อนหลัง' : '') +
            '</div>' +
            '<div style="font-size:var(--text-ui); margin-top:4px;">' +
            F.escapeHtml(r.reason || '-') +
            '</div>' +
            '</div>' +
            '</div>' +
            '<div>' +
            '<span class="wl-badge ' +
            (r.status === 'PENDING_2' ? 'wl-badge-primary' : 'wl-badge-warning') +
            '">' +
            F.escapeHtml(F.STATUS_LABELS[r.status] || r.status) +
            '</span>' +
            (samePersonLock
              ? '<div class="wl-hint" style="margin-top:4px; color:var(--color-danger-ink);">ล็อก: คุณอนุมัติขั้น 1 แล้ว</div>'
              : '<div class="wl-hint" style="margin-top:4px;">ผู้บันทึก: ' + F.escapeHtml(r.recorded_by) + '</div>') +
            '</div>' +
            '<div>' +
            '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-view-files="DEDUCTION:' +
            r.id +
            '">' +
            SVG.paperclip +
            '<span>ดูหลักฐาน</span></button>' +
            '</div>' +
            '<div style="display:flex; gap:6px; flex-wrap:wrap;">' +
            (samePersonLock
              ? '<button type="button" class="wl-btn wl-btn-success wl-btn-sm" disabled>ห้ามอนุมัติซ้ำ</button>'
              : '<button type="button" class="wl-btn wl-btn-success wl-btn-sm" data-appr-one="' +
                r.id +
                '">อนุมัติ</button>' +
                '<button type="button" class="wl-btn wl-btn-danger-soft wl-btn-sm" data-sendback-one="' +
                r.id +
                '">ส่งกลับ</button>') +
            '</div>' +
            '</div>'
          );
        })
        .join('');

      card.innerHTML =
        '<div class="wl-table-toolbar">' +
        '<label style="display:flex; align-items:center; gap:8px; font-weight:600; font-size:var(--text-ui); cursor:pointer;">' +
        '<input type="checkbox" id="chk-appr-all" style="width:18px; height:18px; accent-color:var(--color-primary);" />' +
        '<span>เลือกทั้งหมดที่อนุมัติได้ (' +
        filtered.length +
        ' รายการ)</span></label>' +
        '<span class="wl-hint">อนุมัติแล้วคะแนนจะคำนวณเข้าสู่ยอดสุทธิอัตโนมัติ</span>' +
        '</div>' +
        rowsHtml;
      updateBulkBar();
    }

    // Zone units table
    $('zone-units-card').innerHTML =
      '<div class="wl-table-head" aria-hidden="true">' +
      '<span>สาขา / แผนก</span><span>พนักงาน / รออนุมัติ</span><span>สถานะประจำสัปดาห์</span><span>ตรวจสอบ</span></div>' +
      units
        .map(function (u) {
          return (
            '<div class="wl-table-row">' +
            '<div><strong>' +
            F.escapeHtml(u.code) +
            '</strong> · ' +
            F.escapeHtml(u.name) +
            '<div class="wl-hint">' +
            (u.kind === 'DEPT' ? 'แผนกสำนักงานใหญ่' : 'สาขา') +
            '</div></div>' +
            '<div class="tabular">พนักงาน ' +
            u.staffCount +
            ' คน · รออนุมัติ ' +
            (u.pendingCounts ? u.pendingCounts.total : 0) +
            ' · รอเซ็น ' +
            u.lettersWaitingSigned +
            '</div>' +
            '<div>' +
            (u.weeklySubmitted
              ? '<span class="wl-badge wl-badge-success">ส่งสัปดาห์นี้แล้ว</span>'
              : '<span class="wl-badge wl-badge-danger">ยังไม่ส่งสัปดาห์นี้</span>') +
            '</div>' +
            '<div><button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-jump-unit="' +
            F.escapeHtml(u.code) +
            '">เปิดแดชบอร์ด</button></div>' +
            '</div>'
          );
        })
        .join('');
  }

  function updateBulkBar() {
    var count = state.selectedApprIds.size;
    $('bulk-count-text').textContent = 'เลือกแล้ว ' + count + ' รายการ';
    $('bulk-action-bar').classList.toggle('is-visible', count > 0);
  }

  async function approveDeductionIds(ids, btn) {
    if (!ids.length) return;
    setBtnBusy(btn, true, 'กำลังอนุมัติ...');
    var okCount = 0;
    var lastErr = null;
    try {
      for (var i = 0; i < ids.length; i++) {
        try {
          await Api.callApi('ded.act', { id: Number(ids[i]), kind: 'APPROVE' });
          okCount++;
        } catch (err) {
          lastErr = err;
        }
      }
      await refreshZoneDashboard();
      if (canAccessAdmin(state.viewer)) await refreshAdminData();
      showToast(
        lastErr
          ? 'อนุมัติสำเร็จ ' + okCount + ' รายการ (มีข้อผิดพลาด: ' + lastErr.message + ')'
          : 'อนุมัติเรียบร้อย ' + okCount + ' รายการ',
      );
    } finally {
      setBtnBusy(btn, false);
    }
  }

  function openSendBackModal(dedId) {
    var body = openModal(
      'ส่งกลับแก้ไขรายการ #' + dedId,
      'กรุณาระบุเหตุผลให้ผู้บันทึกนำไปแก้ไขและส่งอนุมัติใหม่',
      '<div class="wl-field" id="f-sb-reason">' +
        '<label class="wl-label" for="inp-sb-reason">เหตุผลในการส่งกลับ (จำเป็น)</label>' +
        '<textarea id="inp-sb-reason" class="wl-textarea" placeholder="เช่น กรุณาแนบหลักฐานบัตรตอกเวลาเพิ่มเติม"></textarea>' +
        '<span class="wl-error-msg">กรุณาระบุเหตุผลในการส่งกลับ</span>' +
        '</div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-sb-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-danger" id="btn-sb-confirm">ยืนยันส่งกลับแก้ไข</button>' +
        '</div>',
    );
    body.querySelector('#btn-sb-cancel').addEventListener('click', closeModal);
    body.querySelector('#btn-sb-confirm').addEventListener('click', async function () {
      var reason = body.querySelector('#inp-sb-reason').value.trim();
      if (!reason) {
        body.querySelector('#f-sb-reason').classList.add('has-error');
        return;
      }
      var btn = this;
      setBtnBusy(btn, true, 'กำลังส่งกลับ...');
      try {
        await Api.callApi('ded.act', { id: Number(dedId), kind: 'SEND_BACK', reason: reason });
        closeModal();
        await refreshZoneDashboard();
        showToast('ส่งกลับแก้ไขเรียบร้อย');
      } catch (err) {
        showToast(err.message || 'ส่งกลับไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  // ---------------------------------------------------------------------------
  // Evidence File Viewer Modal (file.list + file.url — 5-min signed URLs)
  // ---------------------------------------------------------------------------
  async function openEvidenceModal(ownerKind, ownerId) {
    var body = openModal('ไฟล์หลักฐานประกอบ', ownerKind + ' #' + ownerId, '<div class="wl-hint">กำลังโหลดรายการไฟล์...</div>');
    try {
      var res = await Api.callApi('file.list', { owner_kind: ownerKind, owner_id: Number(ownerId) });
      var items = res.items || [];
      if (!items.length) {
        body.innerHTML = '<div class="wl-empty-state">ไม่มีไฟล์หลักฐานแนบในรายการนี้</div>';
        return;
      }
      body.innerHTML = items
        .map(function (f) {
          return (
            '<div class="wl-history-item" style="flex-direction:row; align-items:center; justify-content:space-between; flex-wrap:wrap;">' +
            '<div><div style="font-weight:600;">' +
            F.escapeHtml(f.mime) +
            ' · ' +
            F.formatBytes(f.size) +
            '</div>' +
            '<div class="wl-hint tabular">อัปโหลดโดย ' +
            F.escapeHtml(f.by_user) +
            ' · ' +
            F.formatThaiDateTime(f.at) +
            '</div></div>' +
            '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-open-file-id="' +
            f.id +
            '">เปิดดูไฟล์ (5 นาที)</button>' +
            '</div>'
          );
        })
        .join('');
    } catch (err) {
      body.innerHTML = '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message) + '</div>';
    }
  }

  /** Opened from the LINE card (?ack=<deduction id>): the employee reads the record and confirms with their own code. */
  async function openAckModal(id) {
    var body = openModal('ยืนยันรับทราบคะแนน', '', '<div class="wl-hint">กำลังโหลดรายการ...</div>');
    try {
      var res = await Promise.all([
        Api.callApi('ded.get', { id: id, detail: true }),
        Api.callApi('file.list', { owner_kind: 'DEDUCTION', owner_id: id }),
      ]);
      var d = res[0].deduction;
      var v = res[0].detail;
      var files = res[1].items || [];
      var ack = F.ackStatus(d);
      var canAck = !d.ack_at && d.status === 'APPROVED' && ack && state.viewer.jtRole === 'USER';
      $('modal-sub').textContent = v.name + ' · ' + v.unit;
      body.innerHTML =
        '<div class="wl-ack-score"><div><div class="wl-hint">หักครั้งนี้</div><strong class="tabular">' + v.points + '</strong></div>' +
        '<div><div class="wl-hint">คงเหลือปี ' + v.year + '</div><b class="tabular">' + v.remaining + ' จาก 100</b></div></div>' +
        '<div><div style="font-weight:700;">' + F.escapeHtml(v.rule) + '</div>' +
        '<div style="overflow-wrap:anywhere;">' + F.escapeHtml(d.reason || '-') + '</div>' +
        '<div class="wl-hint tabular">วันที่เกิดเหตุ ' + F.formatThaiDate(d.incident_date) + '</div></div>' +
        (files.length
          ? '<div style="display:flex; gap:8px; flex-wrap:wrap;">' + files.map(function (f, i) {
              return '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-open-file-id="' + f.id + '">หลักฐาน ' + (i + 1) + '</button>';
            }).join('') + '</div>'
          : '') +
        (canAck
          ? '<form id="ack-form" style="display:flex; flex-direction:column; gap:12px;">' +
            '<div class="wl-field"><label class="wl-label" for="ack-code">รหัสพนักงานของคุณ</label>' +
            '<input id="ack-code" class="wl-input tabular" type="text" inputmode="numeric" autocomplete="off" required placeholder="กรอกรหัสพนักงานเพื่อยืนยันตัวตน" /></div>' +
            '<button type="submit" class="wl-btn wl-btn-primary" id="btn-ack">รับทราบรายการนี้</button>' +
            '<div class="wl-hint">การรับทราบไม่ใช่การยอมรับผิด หากข้อมูลไม่ถูกต้อง กดปุ่มแชท "แจ้งแอดมิน" มุมล่างขวา</div></form>'
          : '<div class="wl-notice">' +
            (d.ack_at
              ? 'รับทราบแล้วเมื่อ ' + F.formatThaiDateTime(d.ack_at)
              : d.status === 'APPROVED' && ack
                ? 'รายการนี้รอพนักงานเจ้าของรายการรับทราบ'
                : 'รายการนี้ไม่ต้องรับทราบ หรือถูกยกเลิกแล้ว') +
            '</div>');
      if (!canAck) return;
      body.querySelector('#ack-form').addEventListener('submit', async function (ev) {
        ev.preventDefault();
        var btn = $('btn-ack');
        setBtnBusy(btn, true, 'กำลังบันทึก...');
        try {
          await Api.callApi('ded.ack', { id: id, salary_code: $('ack-code').value.trim() });
          showToast('บันทึกการรับทราบเรียบร้อย');
          openAckModal(id);
        } catch (err) {
          showToast(err.message || 'บันทึกการรับทราบไม่สำเร็จ');
          setBtnBusy(btn, false);
        }
      });
    } catch (err) {
      body.innerHTML = '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message) + '</div>';
    }
  }

  async function openSignedFileUrl(fileId, btn) {
    setBtnBusy(btn, true, 'กำลังสร้างลิงก์...');
    try {
      var url = await Api.getFileUrl(fileId);
      window.open(url, '_blank', 'noopener,noreferrer');
    } catch (err) {
      showToast(err.message || 'เปิดไฟล์ไม่สำเร็จ');
    } finally {
      setBtnBusy(btn, false);
    }
  }

  // ---------------------------------------------------------------------------
  // Staff History Drawer & OTP Edit / Void Dialog
  // ---------------------------------------------------------------------------
  async function openStaffDrawer(salaryCode) {
    var emp =
      (state.branchDash &&
        (state.branchDash.employees || []).find(function (e) {
          return e.salary_code === salaryCode;
        })) ||
      { salary_code: salaryCode, name: salaryCode, deductedYear: 0, emergencyYear: 0 };

    var body = openDrawer(
      emp.name || salaryCode,
      'รหัส ' + salaryCode + ' · หักสะสม ' + (emp.deductedYear || 0) + ' คะแนน · ฉุกเฉินปีนี้ ' + (emp.emergencyYear || 0),
      '<div class="wl-hint">กำลังโหลดประวัติรายการ...</div>',
    );

    try {
      var range = F.scoreYearRange(state.scoreYear);
      var results = await Promise.all([
        Api.callApi('ded.list', { salary_code: salaryCode, from: range.from, to: range.to }),
        Api.callApi('evt.list', { salary_code: salaryCode, from: range.from, to: range.to }),
      ]);
      var deds = results[0].items || [];
      var evts = results[1].items || [];

      var dedHtml = deds.length
        ? deds
            .map(function (d) {
              var needsOtp = d.status === 'APPROVED';
              var isVoid = d.status === 'VOID';
              var actions = [];
              actions.push(
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-view-files="DEDUCTION:' +
                  d.id +
                  '">หลักฐาน</button>',
              );
              if (d.status === 'RETURNED') {
                actions.push(
                  '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" data-resubmit-ded="' +
                    d.id +
                    '">ส่งอนุมัติใหม่</button>',
                );
              }
              if (!isVoid) {
                actions.push(
                  '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-edit-rec="DEDUCTION:' +
                    d.id +
                    '" data-needs-otp="' +
                    (needsOtp ? '1' : '0') +
                    '">' +
                    (needsOtp ? 'แก้ไข (OTP)' : 'แก้ไข') +
                    '</button>',
                );
                actions.push(
                  '<button type="button" class="wl-btn wl-btn-danger-soft wl-btn-sm" data-void-rec="DEDUCTION:' +
                    d.id +
                    '" data-needs-otp="' +
                    (needsOtp ? '1' : '0') +
                    '">' +
                    (needsOtp ? 'ยกเลิก (OTP)' : 'ยกเลิก') +
                    '</button>',
                );
              }
              return (
                '<div class="wl-history-item" data-ded-json="' +
                F.escapeHtml(JSON.stringify(d)) +
                '">' +
                '<div style="display:flex; justify-content:space-between; gap:8px; flex-wrap:wrap;">' +
                '<strong class="tabular">' +
                F.formatThaiDate(d.incident_date) +
                ' · ' +
                F.escapeHtml(d.rule_code) +
                ' (-' +
                d.points +
                ' คะแนน)</strong>' +
                '<span class="wl-badge ' +
                (d.status === 'APPROVED'
                  ? 'wl-badge-success'
                  : d.status === 'RETURNED' || d.status === 'VOID'
                    ? 'wl-badge-danger'
                    : 'wl-badge-warning') +
                '">' +
                F.escapeHtml(F.STATUS_LABELS[d.status] || d.status) +
                '</span></div>' +
                '<div style="font-size:var(--text-ui);">' +
                F.escapeHtml(d.reason || '-') +
                '</div>' +
                ackBadge(F.ackStatus(d)) +
                (d.return_reason
                  ? '<div class="wl-hint" style="color:var(--color-danger-ink);">หมายเหตุ: ' +
                    F.escapeHtml(d.return_reason) +
                    '</div>'
                  : '') +
                '<div style="display:flex; gap:6px; flex-wrap:wrap; margin-top:4px;">' +
                actions.join('') +
                '</div></div>'
              );
            })
            .join('')
        : '<div class="wl-hint">ยังไม่มีรายการหักคะแนนในปีคะแนนนี้</div>';

      var evtHtml = evts.length
        ? evts
            .map(function (e) {
              var isVoid = e.status === 'VOID';
              return (
                '<div class="wl-history-item" data-evt-json="' +
                F.escapeHtml(JSON.stringify(e)) +
                '">' +
                '<div style="display:flex; justify-content:space-between; gap:8px; flex-wrap:wrap;">' +
                '<strong class="tabular">' +
                F.formatThaiDate(e.start_date) +
                ' · ' +
                e.days +
                ' วัน</strong>' +
                '<span class="wl-badge ' +
                (isVoid ? 'wl-badge-danger' : 'wl-badge-primary') +
                '">' +
                F.escapeHtml(F.STATUS_LABELS[e.status] || e.status) +
                '</span></div>' +
                '<div style="font-size:var(--text-ui);">' +
                F.escapeHtml(e.cause || '-') +
                '</div>' +
                '<div style="display:flex; gap:6px; flex-wrap:wrap; margin-top:4px;">' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-view-files="EVENT:' +
                e.id +
                '">หลักฐาน</button>' +
                (!isVoid
                  ? '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-edit-rec="EVENT:' +
                    e.id +
                    '" data-needs-otp="1">แก้ไข (OTP)</button>' +
                    '<button type="button" class="wl-btn wl-btn-danger-soft wl-btn-sm" data-void-rec="EVENT:' +
                    e.id +
                    '" data-needs-otp="1">ยกเลิก (OTP)</button>'
                  : '') +
                '</div></div>'
              );
            })
            .join('')
        : '<div class="wl-hint">ยังไม่มีเหตุการณ์ฉุกเฉินในปีคะแนนนี้</div>';

      body.innerHTML =
        '<h3 class="wl-h3">รายการหักคะแนนวินัย (' +
        deds.length +
        ')</h3>' +
        dedHtml +
        '<h3 class="wl-h3" style="margin-top:8px;">เหตุการณ์ฉุกเฉิน (' +
        evts.length +
        ')</h3>' +
        evtHtml;

      body.dataset.salaryCode = salaryCode;
    } catch (err) {
      body.innerHTML = '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message) + '</div>';
    }
  }

  function openOtpRecordModal(mode, kind, record, needsOtp) {
    var isVoid = mode === 'void';
    var isDed = kind === 'DEDUCTION';
    var title = (isVoid ? 'ยกเลิกรายการ' : 'แก้ไขรายการ') + (isDed ? 'หักคะแนน #' : 'เหตุการณ์ฉุกเฉิน #') + record.id;
    var sub = needsOtp
      ? 'รายการนี้นับเข้ายอดแล้ว ต้องขอรหัส OTP 6 หลักทาง LINE จากผู้รับ OTP ก่อนยืนยัน'
      : 'รายการยังไม่อนุมัติ สามารถแก้ไขหรือยกเลิกได้โดยไม่ต้องใช้ OTP';

    var editFieldsHtml = '';
    if (!isVoid) {
      if (isDed) {
        editFieldsHtml =
          '<div class="wl-form-row-2">' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-date">วันที่เกิดเหตุ</label>' +
          '<input id="otp-ed-date" class="wl-input tabular" type="date" value="' +
          F.escapeHtml(String(record.incident_date || '').slice(0, 10)) +
          '" /></div>' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-days">จำนวนวัน</label>' +
          '<input id="otp-ed-days" class="wl-input tabular" type="number" min="1" value="' +
          F.escapeHtml(record.days || 1) +
          '" /></div>' +
          '</div>' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-rule">รหัสกฎ (เช่น R1–R9)</label>' +
          '<input id="otp-ed-rule" class="wl-input tabular" type="text" value="' +
          F.escapeHtml(record.rule_code || '') +
          '" /></div>' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-reason">รายละเอียดเหตุผล</label>' +
          '<textarea id="otp-ed-reason" class="wl-textarea">' +
          F.escapeHtml(record.reason || '') +
          '</textarea></div>';
      } else {
        editFieldsHtml =
          '<div class="wl-form-row-2">' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-date">วันที่เริ่มต้น</label>' +
          '<input id="otp-ed-date" class="wl-input tabular" type="date" value="' +
          F.escapeHtml(String(record.start_date || '').slice(0, 10)) +
          '" /></div>' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-days">จำนวนวัน</label>' +
          '<input id="otp-ed-days" class="wl-input tabular" type="number" min="0.5" step="0.5" value="' +
          F.escapeHtml(record.days || 1) +
          '" /></div>' +
          '</div>' +
          '<div class="wl-field"><label class="wl-label" for="otp-ed-reason">สาเหตุเหตุการณ์ฉุกเฉิน</label>' +
          '<textarea id="otp-ed-reason" class="wl-textarea">' +
          F.escapeHtml(record.cause || '') +
          '</textarea></div>';
      }
    }

    var otpSectionHtml = needsOtp
      ? '<div class="wl-field"><label class="wl-label" for="otp-req-reason">เหตุผลในการขอ OTP / การเปลี่ยนแปลง (จำเป็น)</label>' +
        '<input id="otp-req-reason" class="wl-input" type="text" placeholder="ระบุเหตุผลส่งให้ผู้ดูแลพิจารณาอนุมัติ OTP" /></div>' +
        '<div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">' +
        '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" id="btn-request-otp">ขอ OTP ทาง LINE</button>' +
        '<span class="wl-hint" id="otp-req-status">หมดอายุใน 30 นาที · ขอซ้ำได้ทุก 60 วินาที</span>' +
        '</div>' +
        '<div class="wl-field"><label class="wl-label" for="otp-code-inp">รหัส OTP 6 หลัก</label>' +
        '<input id="otp-code-inp" class="wl-input tabular" type="text" inputmode="numeric" maxlength="6" placeholder="กรอกรหัส 6 หลักที่ได้รับจากผู้ดูแล" /></div>'
      : isVoid
        ? '<div class="wl-field"><label class="wl-label" for="otp-req-reason">เหตุผลในการยกเลิก (จำเป็น)</label>' +
          '<input id="otp-req-reason" class="wl-input" type="text" placeholder="ระบุเหตุผลการยกเลิก" /></div>'
        : '';

    var body = openModal(
      title,
      sub,
      editFieldsHtml +
        otpSectionHtml +
        '<div style="display:flex; justify-content:flex-end; gap:8px; margin-top:4px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-otp-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn ' +
        (isVoid ? 'wl-btn-danger' : 'wl-btn-primary') +
        '" id="btn-otp-submit">' +
        (isVoid ? 'ยืนยันยกเลิกรายการ' : 'บันทึกการแก้ไข') +
        '</button></div>',
    );

    body.querySelector('#btn-otp-cancel').addEventListener('click', closeModal);

    var reqBtn = body.querySelector('#btn-request-otp');
    if (reqBtn) {
      reqBtn.addEventListener('click', async function () {
        var reqReason = body.querySelector('#otp-req-reason').value.trim();
        if (!reqReason) {
          showToast('กรุณาระบุเหตุผลก่อนขอ OTP');
          return;
        }
        setBtnBusy(reqBtn, true, 'กำลังส่ง OTP...');
        try {
          await Api.callApi('otp.request', {
            target_kind: kind,
            target_id: Number(record.id),
            reason: reqReason,
          });
          body.querySelector('#otp-req-status').textContent = 'ส่ง OTP ไปยังผู้ดูแลทาง LINE แล้ว (อายุ 30 นาที)';
          showToast('ส่ง OTP ให้ผู้ดูแลทาง LINE เรียบร้อย');
        } catch (err) {
          showToast(err.message || 'ส่ง OTP ไม่สำเร็จ');
        } finally {
          setBtnBusy(reqBtn, false);
        }
      });
    }

    body.querySelector('#btn-otp-submit').addEventListener('click', async function () {
      var btn = this;
      var otpCode = body.querySelector('#otp-code-inp') ? body.querySelector('#otp-code-inp').value.trim() : '';
      var reqReason = body.querySelector('#otp-req-reason') ? body.querySelector('#otp-req-reason').value.trim() : '';

      if (needsOtp && otpCode.length !== 6) {
        showToast('กรุณากรอกรหัส OTP 6 หลัก');
        return;
      }
      if (isVoid && !reqReason) {
        showToast('กรุณาระบุเหตุผลในการยกเลิก');
        return;
      }

      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        if (isDed && isVoid) {
          await Api.callApi('ded.void', { id: Number(record.id), reason: reqReason, otp: otpCode || undefined });
        } else if (isDed && !isVoid) {
          await Api.callApi('ded.edit', {
            id: Number(record.id),
            otp: otpCode || undefined,
            changes: {
              incident_date: body.querySelector('#otp-ed-date').value,
              days: Number(body.querySelector('#otp-ed-days').value || 1),
              rule_code: body.querySelector('#otp-ed-rule').value.trim().toUpperCase(),
              reason: body.querySelector('#otp-ed-reason').value.trim(),
            },
          });
        } else if (!isDed && isVoid) {
          await Api.callApi('evt.void', { id: Number(record.id), reason: reqReason, otp: otpCode });
        } else {
          await Api.callApi('evt.edit', {
            id: Number(record.id),
            otp: otpCode,
            changes: {
              start_date: body.querySelector('#otp-ed-date').value,
              days: Number(body.querySelector('#otp-ed-days').value || 1),
              cause: body.querySelector('#otp-ed-reason').value.trim(),
            },
          });
        }

        closeModal();
        await refreshBranchDashboard();
        await openStaffDrawer(record.salary_code);
        showToast(isVoid ? 'ยกเลิกรายการเรียบร้อย' : 'แก้ไขรายการเรียบร้อย');
      } catch (err) {
        showToast(err.message || 'ดำเนินการไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  // ---------------------------------------------------------------------------
  // Screen 5: Admin Operations Center (8 Tabs)
  // ---------------------------------------------------------------------------
  function renderAdminScreen() {
    var d = state.adminDash;
    var q = state.letterQueue;
    if (!d || !q) return;

    $('admin-kpi-grid').innerHTML =
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">คิวรอออกใบเตือน (DocGen)</span>' +
      '<div class="wl-kpi-num tabular">' +
      (q.letters || []).length +
      '</div><span class="wl-hint">เรียงจากรายการเก่าสุดก่อน</span></article>' +
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">แจ้งเตือนขั้นพิเศษ (Alert-only)</span>' +
      '<div class="wl-kpi-num tabular">' +
      (q.alerts || []).length +
      '</div><span class="wl-hint">ไม่ผ่านทดลองงาน / งดค่าตำแหน่ง / เลิกจ้าง</span></article>' +
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">ยังไม่ส่งประจำสัปดาห์</span>' +
      '<div class="wl-kpi-num tabular" style="color:' +
      ((d.missingWeek || []).length ? 'var(--color-danger-ink)' : 'var(--color-success-ink)') +
      ';">' +
      (d.missingWeek || []).length +
      '</div><span class="wl-hint">จากทั้งหมด ' +
      (d.units || []).length +
      ' หน่วยงาน</span></article>' +
      '<article class="wl-glass wl-kpi-tile">' +
      '<span class="wl-hint">ใบเตือนรออัปโหลดฉบับเซ็น</span>' +
      '<div class="wl-kpi-num tabular">' +
      (d.lettersWaitingSigned || []).length +
      '</div><span class="wl-hint">ออกเลขแล้ว รอสาขาอัปโหลดภาพ</span></article>';

    var tabs = document.querySelectorAll('[data-adm-tab]');
    for (var i = 0; i < tabs.length; i++) {
      tabs[i].setAttribute('aria-selected', tabs[i].getAttribute('data-adm-tab') === state.adminTab ? 'true' : 'false');
    }

    renderAdminTabPanel();
  }

  var CARRIED_MEMO = 'ยกมาจากระบบเดิม';

  function isWaitingSigned(l) {
    return l.kind === 'LETTER' && l.status === 'ISSUED' && l.memo_no !== CARRIED_MEMO && !(l.extra && l.extra.no_signature);
  }

  var ISSUED_FILTERS = [
    { key: 'all', label: 'ทั้งหมด' },
    { key: 'new', label: 'ออกในระบบนี้' },
    { key: 'waiting', label: 'รออัปโหลดฉบับเซ็น' },
    { key: 'carried', label: 'ยกมาจากระบบเดิม' },
  ];

  // Filters the issued-letter rows in place (no re-render, so the search box keeps focus).
  function applyIssuedFilter() {
    var rows = document.querySelectorAll('[data-issued-row]');
    var words = String(state.issuedFilter.q || '').toLowerCase().trim().split(/\s+/).filter(Boolean);
    var kind = state.issuedFilter.kind;
    var shown = 0;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var carried = r.getAttribute('data-carried') === '1';
      var okKind =
        kind === 'all' ||
        (kind === 'new' && !carried) ||
        (kind === 'carried' && carried) ||
        (kind === 'waiting' && !carried && r.getAttribute('data-status') === 'ISSUED');
      var hay = r.getAttribute('data-q');
      var ok =
        okKind &&
        words.every(function (w) {
          return hay.indexOf(w) !== -1;
        });
      r.hidden = !ok;
      if (ok) shown++;
    }
    var cnt = $('issued-count');
    if (cnt) cnt.textContent = shown === rows.length ? String(rows.length) : shown + ' จาก ' + rows.length;
    var none = $('issued-nomatch');
    if (none) none.hidden = shown > 0 || !rows.length;
  }

  async function renderAdminTabPanel() {
    var host = $('admin-panel-host');
    var tab = state.adminTab;

    if (tab === 'letters') {
      var letters = (state.letterQueue && state.letterQueue.letters) || [];
      var issued = state.issuedLetters || [];
      host.innerHTML =
        '<div class="wl-glass wl-table-card" style="margin-bottom:var(--space-4);">' +
        '<div class="wl-table-toolbar"><h2 class="wl-h2">คิวรอออกใบเตือน (' +
        letters.length +
        ')</h2><span class="wl-hint">คลิก "ตรวจสอบ / ออกเลข" เพื่อดูตัวอย่าง A4 ออกเลข MEMO และแนบ PDF</span></div>' +
        (letters.length
          ? '<div class="wl-table-head"><span>พนักงาน / หน่วยงาน</span><span>ประเภทใบเตือน</span><span>เกณฑ์คะแนน</span><span>ดำเนินการ</span></div>' +
            letters
              .map(function (it) {
                return (
                  '<div class="wl-table-row">' +
                  '<div><strong>' +
                  F.escapeHtml(it.employee_name) +
                  '</strong><div class="wl-hint tabular">' +
                  F.escapeHtml(it.salary_code) +
                  ' · ' +
                  F.escapeHtml(it.unit_code) +
                  ' ' +
                  F.escapeHtml(it.unit_name) +
                  '</div></div>' +
                  '<div><span class="wl-badge wl-badge-primary">' +
                  F.escapeHtml(it.subject) +
                  '</span></div>' +
                  '<div class="tabular">เกณฑ์ ' +
                  it.threshold +
                  ' คะแนน (ปี ' +
                  (Number(it.score_year) + 543) +
                  ')</div>' +
                  '<div style="display:flex; gap:6px; flex-wrap:wrap;">' +
                  '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" data-open-letter="' +
                  it.id +
                  '">ตรวจสอบ / ออกเลข</button>' +
                  '<button type="button" class="wl-btn wl-btn-danger-soft wl-btn-sm" data-dismiss-step="' +
                  it.id +
                  '">ปิดรายการ</button>' +
                  '</div></div>'
                );
              })
              .join('')
          : '<div class="wl-empty-state">ไม่มีใบเตือนรอออกในขณะนี้</div>') +
        '</div>' +
        '<div class="wl-glass wl-table-card">' +
        '<div class="wl-table-toolbar"><h2 class="wl-h2">ใบเตือนที่ออกเลขแล้วในปี ' +
        (state.scoreYear + 543) +
        ' (<span id="issued-count">' +
        issued.length +
        '</span>)</h2></div>' +
        (issued.length
          ? '<div class="wl-issued-filter">' +
            '<input type="search" id="inp-issued-q" class="wl-input" autocomplete="off" placeholder="ค้นหา ชื่อ รหัสพนักงาน เลข MEMO หรือสาขา..." aria-label="ค้นหาใบเตือนที่ออกเลขแล้ว" value="' +
            F.escapeHtml(state.issuedFilter.q) +
            '" />' +
            '<div class="wl-pills" id="issued-filter-pills" role="group" aria-label="กรองใบเตือนที่ออกเลขแล้ว">' +
            ISSUED_FILTERS.map(function (f) {
              return (
                '<button type="button" class="wl-pill" data-issued-filter="' + f.key + '" aria-pressed="' +
                (state.issuedFilter.kind === f.key ? 'true' : 'false') + '">' + f.label + '</button>'
              );
            }).join('') +
            '</div></div>' +
            '<div class="wl-empty-state" id="issued-nomatch" hidden>ไม่พบใบเตือนตามที่ค้นหา</div>' +
            issued
              .map(function (it) {
                var extra = it.extra || {};
                return (
                  '<div class="wl-table-row" data-issued-row data-carried="' +
                  (it.memo_no === CARRIED_MEMO ? '1' : '0') +
                  '" data-status="' +
                  F.escapeHtml(extra.no_signature ? 'NO_SIGNATURE' : it.status) +
                  '" data-q="' +
                  F.escapeHtml(
                    [it.employee_name, it.salary_code, it.memo_no, it.unit_code, it.unit_name, it.subject].join(' ').toLowerCase(),
                  ) +
                  '">' +
                  '<div><strong>' +
                  F.escapeHtml(it.employee_name) +
                  '</strong><div class="wl-hint tabular">' +
                  F.escapeHtml(it.memo_no || '-') +
                  ' · ' +
                  F.escapeHtml(it.unit_code) +
                  '</div></div>' +
                  // A letter that needs no signature is not waiting for an upload: one badge, not "รออัปโหลดเซ็น" too
                  '<div>' +
                  (extra.no_signature
                    ? '<span class="wl-badge">ออกเลขแล้ว (ลาออก ไม่ต้องเซ็น)</span>'
                    : '<span class="wl-badge ' +
                      (it.status === 'SIGNED_UPLOADED' ? 'wl-badge-success' : 'wl-badge-warning') +
                      '">' +
                      F.escapeHtml(F.STATUS_LABELS[it.status] || it.status) +
                      '</span>') +
                  '</div>' +
                  '<div class="wl-hint tabular">' +
                  F.escapeHtml(it.subject) +
                  (Number(it.score_year) !== state.scoreYear ? ' · ปีคะแนน ' + (Number(it.score_year) + 543) : '') +
                  (it.issued_at ? ' · ' + F.formatThaiDate(String(it.issued_at).slice(0, 10)) : '') +
                  '</div>' +
                  // One line per letter: main action + "เพิ่มเติม" menu for the rest
                  '<div class="wl-row-actions">' +
                  '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-open-letter="' +
                  it.id +
                  '">ดู A4 / PDF</button>' +
                  '<details class="wl-more"><summary class="wl-btn wl-btn-secondary wl-btn-sm" aria-label="คำสั่งเพิ่มเติม">เพิ่มเติม</summary>' +
                  '<div class="wl-more-menu" role="menu">' +
                  (extra.pdf_file_id
                    ? '<button type="button" role="menuitem" data-open-file-id="' + extra.pdf_file_id + '">เปิดไฟล์ PDF</button>'
                    : '') +
                  (extra.signed_file_id
                    ? '<button type="button" role="menuitem" data-open-file-id="' + extra.signed_file_id + '">เปิดฉบับเซ็น</button>'
                    : '') +
                  (it.status === 'ISSUED' && !extra.no_signature && it.memo_no !== CARRIED_MEMO
                    ? '<button type="button" role="menuitem" data-nosign-step="' + it.id + '">ลาออกแล้ว ไม่ต้องเซ็น</button>'
                    : '') +
                  '<button type="button" role="menuitem" class="is-danger" data-void-letter="' + it.id + '">ยกเลิกเลข</button>' +
                  '</div></details>' +
                  '</div></div>'
                );
              })
              .join('')
          : '<div class="wl-empty-state">ยังไม่มีใบเตือนที่ออกเลขในปีคะแนนนี้</div>') +
        '</div>';
      applyIssuedFilter();
      var qEl = $('inp-issued-q');
      if (qEl) {
        qEl.addEventListener('input', function () {
          state.issuedFilter.q = qEl.value;
          applyIssuedFilter();
        });
        $('issued-filter-pills').addEventListener('click', function (ev) {
          var b = ev.target.closest('[data-issued-filter]');
          if (!b) return;
          state.issuedFilter.kind = b.getAttribute('data-issued-filter');
          var pills = this.querySelectorAll('[data-issued-filter]');
          for (var i = 0; i < pills.length; i++) {
            pills[i].setAttribute('aria-pressed', pills[i] === b ? 'true' : 'false');
          }
          applyIssuedFilter();
        });
      }
      return;
    }

    if (tab === 'alerts') {
      var alerts = (state.letterQueue && state.letterQueue.alerts) || [];
      host.innerHTML =
        '<div class="wl-glass wl-table-card">' +
        '<div class="wl-table-toolbar"><h2 class="wl-h2">แจ้งเตือนขั้นพิเศษ Alert-only (' +
        alerts.length +
        ')</h2><span class="wl-hint">ไม่มีแบบฟอร์มเอกสาร อัปเดตสถานะเมื่อฝ่ายบุคคลดำเนินการแล้ว</span></div>' +
        (alerts.length
          ? alerts
              .map(function (al) {
                return (
                  '<div class="wl-table-row">' +
                  '<div><strong>' +
                  F.escapeHtml(al.employee_name) +
                  '</strong><div class="wl-hint tabular">' +
                  F.escapeHtml(al.salary_code) +
                  ' · ' +
                  F.escapeHtml(al.unit_code) +
                  '</div></div>' +
                  '<div><span class="wl-badge wl-badge-danger">' +
                  F.escapeHtml(al.subject) +
                  '</span></div>' +
                  '<div class="tabular">เกณฑ์ ' +
                  al.threshold +
                  ' คะแนน</div>' +
                  '<div><button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-dismiss-step="' +
                  al.id +
                  '">รับทราบ / ปิดรายการ</button></div>' +
                  '</div>'
                );
              })
              .join('')
          : '<div class="wl-empty-state">ไม่มีรายการแจ้งเตือนค้างอยู่</div>') +
        '</div>';
      return;
    }

    if (tab === 'messages') {
      await loadAdminMessages(host);
      return;
    }

    if (tab === 'roster') {
      host.innerHTML = '<div class="wl-glass wl-empty-state">กำลังโหลดรายชื่อพนักงาน...</div>';
      var empRes = await Api.callApi('emp.list', {});
      state.rosterAll = empRes.items || [];
      renderRosterPanel(host, '');
      return;
    }

    if (tab === 'setup') {
      host.innerHTML = '<div class="wl-glass wl-empty-state">กำลังโหลดข้อมูลสาขาและโซน...</div>';
      var setupRes = await Promise.all([
        Api.callApi('unit.list', { includeInactive: true }),
        Api.callApi('zone.list', {}),
      ]);
      state.units = setupRes[0].items || [];
      state.zones = setupRes[1].items || [];
      renderSetupPanel(host);
      return;
    }

    if (tab === 'rules') {
      host.innerHTML = '<div class="wl-glass wl-empty-state">กำลังโหลดกฎการหักคะแนน...</div>';
      delete state.rulesByYear[state.scoreYear];
      var rules = await loadRulesForYear(state.scoreYear);
      renderRulesPanel(host, rules);
      return;
    }

    if (tab === 'tracking') {
      host.innerHTML = '<div class="wl-glass wl-empty-state">กำลังโหลดสถานะการส่งและ Export...</div>';
      var exRes = await Api.callApi('export.status', { score_year: state.scoreYear });
      state.exportStatus = exRes;
      renderTrackingPanel(host);
      return;
    }

    if (tab === 'import') {
      renderHistoryImportPanel(host);
      return;
    }

    if (tab === 'log') {
      host.innerHTML = '<div class="wl-glass wl-empty-state">กำลังโหลดประวัติการแก้ไข...</div>';
      var logRes = await Api.callApi('log.list', { limit: 100 });
      state.logs = logRes.items || [];
      renderLogPanel(host);
    }
  }

  // ---------------------------------------------------------------------------
  // Admin Tab: Messages from Branches (ข้อความจากสาขา)
  // ---------------------------------------------------------------------------
  var ADMIN_MSG_FILTERS = [
    { key: 'OPEN', label: 'ยังไม่ตอบ' },
    { key: 'ANSWERED', label: 'ตอบแล้ว' },
    { key: 'CLOSED', label: 'ปิดแล้ว' },
    { key: 'ALL', label: 'ทั้งหมด' },
  ];

  async function loadAdminMessages(host) {
    var target = host || $('admin-panel-host');
    if (!target) return;
    target.innerHTML = '<div class="wl-glass wl-empty-state">กำลังโหลดข้อความจากสาขา...</div>';
    try {
      var payload = state.adminMsgFilter === 'ALL' ? {} : { status: state.adminMsgFilter };
      var res = await Api.callApi('msg.list', payload);
      state.adminMessages = res.items || [];
      renderAdminMessagesPanel(target);
    } catch (err) {
      target.innerHTML =
        '<div class="wl-glass wl-empty-state"><div class="wl-notice wl-notice-danger">' +
        F.escapeHtml(err.message || 'โหลดข้อความจากสาขาไม่สำเร็จ') +
        '</div></div>';
    }
  }

  function renderAdminMessagesPanel(host) {
    var list = state.adminMessages || [];
    var pillsHtml = ADMIN_MSG_FILTERS.map(function (f) {
      return (
        '<button type="button" class="wl-pill" data-adm-msg-filter="' +
        f.key +
        '" aria-pressed="' +
        (state.adminMsgFilter === f.key ? 'true' : 'false') +
        '">' +
        F.escapeHtml(f.label) +
        '</button>'
      );
    }).join('');

    var rowsHtml = list.length
      ? '<div class="wl-table-head" aria-hidden="true">' +
        '<span>เรื่อง / สาขา / หัวข้อ</span>' +
        '<span>พนักงาน (รหัส + ชื่อ)</span>' +
        '<span>สถานะ / เวลารายการล่าสุด</span>' +
        '<span>ดำเนินการ</span>' +
        '</div>' +
        list
          .map(function (t) {
            return (
              '<div class="wl-table-row">' +
              '<div>' +
              '<div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">' +
              (t.unread ? '<span class="wl-msg-unread-dot" aria-label="ยังไม่อ่าน"></span>' : '') +
              '<strong class="tabular">#' +
              F.escapeHtml(t.id) +
              '</strong>' +
              '<span class="wl-badge wl-badge-primary">' +
              F.escapeHtml(t.unit_code) +
              '</span>' +
              '<span>' +
              F.escapeHtml(msgTopicLabel(t.topic)) +
              '</span>' +
              '</div>' +
              '</div>' +
              '<div>' +
              '<div class="tabular"><strong>' +
              F.escapeHtml(t.salary_code) +
              '</strong> · ' +
              F.escapeHtml(t.emp_name) +
              '</div>' +
              '<div class="wl-hint">ผู้แจ้ง: ' +
              F.escapeHtml(t.created_by) +
              '</div>' +
              '</div>' +
              '<div style="display:flex; flex-direction:column; gap:4px; align-items:flex-start;">' +
              msgStatusBadge(t.status) +
              '<span class="wl-hint tabular">' +
              F.formatThaiDateTime(t.last_msg_at) +
              '</span>' +
              '</div>' +
              '<div>' +
              '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-adm-msg-open="' +
              t.id +
              '">เปิดดู / ตอบกลับ</button>' +
              '</div>' +
              '</div>'
            );
          })
          .join('')
      : '<div class="wl-empty-state">ไม่มีข้อความจากสาขาในหมวดนี้</div>';

    host.innerHTML =
      '<div class="wl-glass wl-table-card">' +
      '<div class="wl-table-toolbar">' +
      '<h2 class="wl-h2">ข้อความจากสาขา (' +
      list.length +
      ')</h2>' +
      '<div class="wl-pills" id="adm-msg-filter-pills" role="group" aria-label="กรองสถานะข้อความ" style="margin-bottom:0;">' +
      pillsHtml +
      '</div>' +
      '</div>' +
      rowsHtml +
      '</div>';

    var pillsWrap = host.querySelector('#adm-msg-filter-pills');
    if (pillsWrap) {
      pillsWrap.addEventListener('click', function (ev) {
        var btn = ev.target.closest('[data-adm-msg-filter]');
        if (!btn) return;
        state.adminMsgFilter = btn.getAttribute('data-adm-msg-filter');
        loadAdminMessages(host);
      });
    }
  }

  async function openAdminMsgModal(threadId) {
    var body = openModal(
      'ข้อความจากสาขา #' + threadId,
      'กำลังโหลดบทสนทนา...',
      '<div class="wl-hint">กำลังโหลดข้อมูล...</div>',
      { wide: true },
    );

    try {
      var res = await Api.callApi('msg.get', { thread_id: Number(threadId) });
      var t = res.thread;
      var posts = res.posts || [];
      var emp = res.employee || null;

      // Refresh unread badge & clear unread dot in cached admin list
      state.adminMessages.forEach(function (item) {
        if (Number(item.id) === Number(t.id)) item.unread = false;
      });
      if (state.adminTab === 'messages') {
        renderAdminMessagesPanel($('admin-panel-host'));
      }
      refreshMsgUnread();

      $('modal-title').textContent = 'เรื่อง #' + t.id + ' · ' + t.unit_code + ' · ' + msgTopicLabel(t.topic);
      $('modal-sub').textContent = 'รหัส ' + t.salary_code + ' · ' + t.emp_name;

      var resignShortcutHtml = '';
      if (t.topic === 'EMP_RESIGNED' && emp) {
        var empFullName = [emp.title, emp.first_name, emp.last_name].filter(Boolean).join(' ');
        if (emp.active !== false) {
          resignShortcutHtml =
            '<div class="wl-notice wl-notice-warning" style="justify-content:space-between; align-items:center; flex-wrap:wrap;">' +
            '<div><strong>พบพนักงานในระบบ:</strong> ' +
            F.escapeHtml(empFullName) +
            ' (' +
            F.escapeHtml(emp.salary_code) +
            ' · ' +
            F.escapeHtml(emp.unit_code) +
            ') กดปุ่มลัดเพื่อปรับสถานะลาออกและตอบกลับสาขาอัตโนมัติ</div>' +
            '<button type="button" class="wl-btn wl-btn-danger wl-btn-sm" id="btn-adm-msg-resign">แจ้งลาออกในระบบ</button>' +
            '</div>';
        } else {
          resignShortcutHtml =
            '<div class="wl-notice">พนักงานรหัส ' +
            F.escapeHtml(emp.salary_code) +
            ' (' +
            F.escapeHtml(empFullName) +
            ') ถูกปรับสถานะลาออกในระบบแล้ว</div>';
        }
      }

      var streamHtml = posts
        .map(function (p) {
          var isRight = p.side === 'ADMIN';
          var sideLabel = isRight ? 'แอดมิน' : 'สาขา ' + t.unit_code;
          return (
            '<div class="wl-chat-row ' +
            (isRight ? 'is-right' : 'is-left') +
            '">' +
            '<div class="wl-chat-bubble">' +
            escapeMultiline(p.body) +
            '</div>' +
            '<div class="wl-chat-meta tabular">' +
            F.escapeHtml(sideLabel) +
            ' · ' +
            F.escapeHtml(p.author_name || p.author) +
            ' · ' +
            F.formatThaiDateTime(p.created_at) +
            '</div>' +
            '</div>'
          );
        })
        .join('');

      body.innerHTML =
        '<div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">' +
        '<span class="wl-badge wl-badge-primary">' +
        F.escapeHtml(t.unit_code) +
        '</span>' +
        '<span class="wl-badge">' +
        F.escapeHtml(msgTopicLabel(t.topic)) +
        '</span>' +
        msgStatusBadge(t.status) +
        '<span class="wl-hint tabular">สร้างเมื่อ ' +
        F.formatThaiDateTime(t.created_at) +
        '</span>' +
        '</div>' +
        resignShortcutHtml +
        '<div class="wl-adm-msg-stream"><div class="wl-chat-stream" id="adm-msg-stream">' +
        streamHtml +
        '</div></div>' +
        '<div class="wl-field">' +
        '<label class="wl-label" for="inp-adm-msg-reply">ตอบกลับสาขา</label>' +
        '<textarea id="inp-adm-msg-reply" class="wl-textarea" maxlength="2000" placeholder="พิมพ์ข้อความตอบกลับสาขา..."></textarea>' +
        '</div>' +
        '<div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;">' +
        (t.status !== 'CLOSED'
          ? '<button type="button" class="wl-btn wl-btn-secondary" id="btn-adm-msg-close">ปิดเรื่อง</button>'
          : '<span class="wl-hint">เรื่องนี้ปิดแล้ว (สาขาสามารถตอบต่อเพื่อเปิดใหม่ได้)</span>') +
        '<button type="button" class="wl-btn wl-btn-primary" id="btn-adm-msg-send">ส่งคำตอบ</button>' +
        '</div>';

      var streamBox = body.querySelector('.wl-adm-msg-stream');
      if (streamBox) streamBox.scrollTop = streamBox.scrollHeight;

      var resignBtn = body.querySelector('#btn-adm-msg-resign');
      if (resignBtn) {
        resignBtn.addEventListener('click', async function () {
          setBtnBusy(resignBtn, true, 'กำลังบันทึก...');
          try {
            await Api.callApi('emp.resign', {
              salary_code: t.salary_code,
              note: 'แจ้งจากข้อความสาขา #' + t.id,
            });
            await Api.callApi('msg.reply', {
              thread_id: Number(t.id),
              body: 'ปรับสถานะพนักงานเป็นลาออกในระบบแล้ว',
            });
            showToast('ปรับสถานะพนักงานเป็นลาออกและตอบกลับสาขาแล้ว');
            if (state.adminTab === 'messages') await loadAdminMessages($('admin-panel-host'));
            await openAdminMsgModal(t.id);
          } catch (err) {
            showToast(err.message || 'แจ้งลาออกไม่สำเร็จ');
            setBtnBusy(resignBtn, false);
          }
        });
      }

      var sendBtn = body.querySelector('#btn-adm-msg-send');
      if (sendBtn) {
        sendBtn.addEventListener('click', async function () {
          var inp = body.querySelector('#inp-adm-msg-reply');
          var text = inp.value.trim();
          if (!text) {
            showToast('กรุณาพิมพ์ข้อความตอบกลับ');
            inp.focus();
            return;
          }
          setBtnBusy(sendBtn, true, 'กำลังส่งคำตอบ...');
          try {
            var replyRes = await Api.callApi('msg.reply', {
              thread_id: Number(t.id),
              body: text,
            });
            showToast(
              replyRes.notified === false
                ? 'ส่งคำตอบแล้ว (ไม่สามารถส่งแจ้งเตือน LINE ได้)'
                : 'ส่งคำตอบถึงสาขาเรียบร้อย',
            );
            if (state.adminTab === 'messages') await loadAdminMessages($('admin-panel-host'));
            await openAdminMsgModal(t.id);
          } catch (err) {
            showToast(err.message || 'ส่งคำตอบไม่สำเร็จ');
            setBtnBusy(sendBtn, false);
          }
        });
      }

      var closeBtn = body.querySelector('#btn-adm-msg-close');
      if (closeBtn) {
        closeBtn.addEventListener('click', async function () {
          setBtnBusy(closeBtn, true, 'กำลังปิดเรื่อง...');
          try {
            await Api.callApi('msg.close', { thread_id: Number(t.id) });
            showToast('ปิดเรื่อง #' + t.id + ' เรียบร้อย');
            closeModal();
            if (state.adminTab === 'messages') await loadAdminMessages($('admin-panel-host'));
            await refreshMsgUnread();
          } catch (err) {
            showToast(err.message || 'ปิดเรื่องไม่สำเร็จ');
            setBtnBusy(closeBtn, false);
          }
        });
      }
    } catch (err) {
      body.innerHTML = '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message || 'โหลดไม่สำเร็จ') + '</div>';
    }
  }

  // ---------------------------------------------------------------------------
  // Branch-to-Admin Floating Chat Widget (Non-ADMIN only)
  // ---------------------------------------------------------------------------
  function openChatPanel() {
    if (!state.viewer || canAccessAdmin(state.viewer)) return;
    state.chat.open = true;
    $('wl-chat-panel').hidden = false;
    $('wl-chat-fab').setAttribute('aria-expanded', 'true');
    if (state.chat.view === 'list') {
      loadBranchThreads();
    } else {
      renderChatPanel();
    }
  }

  function closeChatPanel() {
    state.chat.open = false;
    var panel = $('wl-chat-panel');
    var fab = $('wl-chat-fab');
    if (panel) panel.hidden = true;
    if (fab) fab.setAttribute('aria-expanded', 'false');
  }

  function toggleChatPanel() {
    if (state.chat.open) closeChatPanel();
    else openChatPanel();
  }

  async function loadBranchThreads() {
    if (!state.viewer || canAccessAdmin(state.viewer)) return;
    state.chat.view = 'list';
    $('wl-chat-title').textContent = 'แจ้งแอดมิน';
    $('wl-chat-sub').textContent = 'เรื่องของฉัน · ' + (state.activeUnit || '-');
    $('btn-chat-back').hidden = true;
    $('wl-chat-foot').hidden = true;
    $('wl-chat-body').innerHTML = '<div class="wl-empty-state">กำลังโหลดรายการเรื่องแจ้ง...</div>';
    try {
      var res = await Api.callApi('msg.list', { unit_code: state.activeUnit });
      state.chat.threads = res.items || [];
      renderChatList();
    } catch (err) {
      $('wl-chat-body').innerHTML =
        '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message || 'โหลดรายการไม่สำเร็จ') + '</div>';
    }
  }

  async function openBranchThread(threadId) {
    state.chat.view = 'thread';
    state.chat.activeThreadId = Number(threadId);
    $('wl-chat-title').textContent = 'เรื่อง #' + threadId;
    $('wl-chat-sub').textContent = 'กำลังโหลดบทสนทนา...';
    $('btn-chat-back').hidden = false;
    $('wl-chat-foot').hidden = true;
    $('wl-chat-body').innerHTML = '<div class="wl-empty-state">กำลังโหลดบทสนทนา...</div>';
    try {
      var res = await Api.callApi('msg.get', { thread_id: Number(threadId) });
      state.chat.activeThread = res.thread;
      state.chat.activePosts = res.posts || [];
      renderChatThread();
      refreshMsgUnread();
    } catch (err) {
      $('wl-chat-body').innerHTML =
        '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message || 'โหลดบทสนทนาไม่สำเร็จ') + '</div>';
    }
  }

  function startChatBot(keepDraft) {
    var b = state.chat.bot;
    state.chat.view = 'bot';
    if (!keepDraft) {
      b.topic = '';
      b.salary_code = '';
      b.emp_name = '';
      b.body = '';
      b.matchedEmpText = '';
      b.submittedThreadId = null;
      b.opId = Api.makeUuid();
    }
    b.step = 1;
    b.error = '';
    renderChatPanel();
  }

  function renderChatPanel() {
    if (state.chat.view === 'list') {
      renderChatList();
    } else if (state.chat.view === 'thread') {
      renderChatThread();
    } else {
      renderChatBot();
    }
  }

  function renderChatList() {
    $('wl-chat-title').textContent = 'แจ้งแอดมิน';
    $('wl-chat-sub').textContent = 'เรื่องของฉัน · ' + (state.activeUnit || '-');
    $('btn-chat-back').hidden = true;
    $('wl-chat-foot').hidden = true;

    var list = state.chat.threads || [];
    var itemsHtml = list.length
      ? list
          .map(function (t) {
            return (
              '<button type="button" class="wl-chat-thread-card" data-chat-open-thread="' +
              t.id +
              '">' +
              '<div class="wl-chat-thread-top">' +
              '<div style="display:flex; align-items:center; gap:6px; min-width:0;">' +
              (t.unread ? '<span class="wl-msg-unread-dot" aria-label="มีข้อความใหม่"></span>' : '') +
              '<strong class="tabular">#' +
              F.escapeHtml(t.id) +
              '</strong>' +
              '<span style="font-weight:600; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">' +
              F.escapeHtml(msgTopicLabel(t.topic)) +
              '</span>' +
              '</div>' +
              msgStatusBadge(t.status) +
              '</div>' +
              '<div class="wl-hint tabular">' +
              F.escapeHtml(t.salary_code) +
              ' · ' +
              F.escapeHtml(t.emp_name) +
              '</div>' +
              '<div class="wl-hint tabular">อัปเดตล่าสุด ' +
              F.formatThaiDateTime(t.last_msg_at) +
              '</div>' +
              '</button>'
            );
          })
          .join('')
      : '<div class="wl-empty-state"><div>ยังไม่มีประวัติเรื่องแจ้งของหน่วยนี้</div><div class="wl-hint">กด "แจ้งเรื่องใหม่" เพื่อส่งข้อความถึงแอดมิน</div></div>';

    var bodyEl = $('wl-chat-body');
    bodyEl.innerHTML =
      '<div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">' +
      '<strong style="font-size:var(--text-ui);">เรื่องของฉัน (' +
      list.length +
      ')</strong>' +
      '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-chat-new">แจ้งเรื่องใหม่</button>' +
      '</div>' +
      itemsHtml;

    bodyEl.querySelector('#btn-chat-new').addEventListener('click', function () {
      startChatBot(false);
    });
    var cards = bodyEl.querySelectorAll('[data-chat-open-thread]');
    for (var i = 0; i < cards.length; i++) {
      cards[i].addEventListener('click', function () {
        openBranchThread(Number(this.getAttribute('data-chat-open-thread')));
      });
    }
  }

  function renderChatThread() {
    var t = state.chat.activeThread;
    var posts = state.chat.activePosts || [];
    if (!t) return;

    $('wl-chat-title').textContent = 'เรื่อง #' + t.id;
    $('wl-chat-sub').textContent = t.unit_code + ' · ' + msgTopicLabel(t.topic);
    $('btn-chat-back').hidden = false;

    var streamHtml = posts
      .map(function (p) {
        var isRight = p.side === 'BRANCH';
        var who = isRight ? 'สาขา' : 'แอดมิน';
        return (
          '<div class="wl-chat-row ' +
          (isRight ? 'is-right' : 'is-left') +
          '">' +
          '<div class="wl-chat-bubble">' +
          escapeMultiline(p.body) +
          '</div>' +
          '<div class="wl-chat-meta tabular">' +
          F.escapeHtml(who) +
          ' · ' +
          F.escapeHtml(p.author_name || p.author) +
          ' · ' +
          F.formatThaiDateTime(p.created_at) +
          '</div>' +
          '</div>'
        );
      })
      .join('');

    var bodyEl = $('wl-chat-body');
    bodyEl.innerHTML =
      '<div class="wl-msg-thread-summary">' +
      '<div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;">' +
      '<strong>' +
      F.escapeHtml(msgTopicLabel(t.topic)) +
      '</strong>' +
      msgStatusBadge(t.status) +
      '</div>' +
      '<div class="tabular">รหัส ' +
      F.escapeHtml(t.salary_code) +
      ' · ' +
      F.escapeHtml(t.emp_name) +
      '</div>' +
      '</div>' +
      '<div class="wl-chat-stream">' +
      streamHtml +
      '</div>';
    bodyEl.scrollTop = bodyEl.scrollHeight;

    var footEl = $('wl-chat-foot');
    footEl.hidden = false;
    footEl.innerHTML =
      (t.status === 'CLOSED'
        ? '<div class="wl-hint">เรื่องนี้ปิดแล้ว หากส่งข้อความเพิ่ม เรื่องจะเปิดใหม่อัตโนมัติ</div>'
        : '') +
      '<div class="wl-chat-foot-row">' +
      '<textarea id="chat-reply-inp" class="wl-textarea" maxlength="2000" placeholder="พิมพ์ข้อความเพิ่มเติมถึงแอดมิน..."></textarea>' +
      '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-chat-reply-send">ส่ง</button>' +
      '</div>';

    var sendBtn = footEl.querySelector('#btn-chat-reply-send');
    sendBtn.addEventListener('click', function () {
      submitBranchReply(sendBtn);
    });
  }

  async function submitBranchReply(btn) {
    var t = state.chat.activeThread;
    var inp = $('chat-reply-inp');
    if (!t || !inp) return;
    var text = inp.value.trim();
    if (!text) {
      showToast('กรุณาพิมพ์ข้อความก่อนส่ง');
      inp.focus();
      return;
    }
    setBtnBusy(btn, true, 'กำลังส่ง...');
    try {
      var res = await Api.callApi('msg.reply', { thread_id: Number(t.id), body: text });
      showToast(
        res.notified === false
          ? 'ส่งข้อความแล้ว (ไม่สามารถส่งแจ้งเตือน LINE ถึงแอดมินได้)'
          : 'ส่งข้อความถึงแอดมินแล้ว',
      );
      await openBranchThread(t.id);
    } catch (err) {
      showToast(err.message || 'ส่งข้อความไม่สำเร็จ');
      setBtnBusy(btn, false);
    }
  }

  function renderChatBot() {
    var b = state.chat.bot;
    $('wl-chat-title').textContent = 'แจ้งเรื่องใหม่';
    $('wl-chat-sub').textContent = 'หน่วย ' + (state.activeUnit || '-') + ' · บอทช่วยรับเรื่อง';
    $('btn-chat-back').hidden = false;

    var rows = [];
    // Step 1: Topic selection
    rows.push(
      '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">สวัสดีครับ ต้องการแจ้งเรื่องอะไรถึงแอดมิน</div></div>',
    );
    if (b.step === 1) {
      rows.push(
        '<div class="wl-chat-choices">' +
          MSG_TOPICS.map(function (t) {
            var isPrev = b.topic === t.code;
            return (
              '<button type="button" class="wl-btn ' +
              (isPrev ? 'wl-btn-primary' : 'wl-btn-secondary') +
              ' wl-chat-choice-btn" data-bot-topic="' +
              t.code +
              '" aria-pressed="' +
              (isPrev ? 'true' : 'false') +
              '">' +
              F.escapeHtml(t.label) +
              '</button>'
            );
          }).join('') +
          '</div>',
      );
    } else {
      rows.push(
        '<div class="wl-chat-row is-right"><div class="wl-chat-bubble">' +
          F.escapeHtml(msgTopicLabel(b.topic)) +
          '</div></div>',
      );
    }

    // Step 2: Salary code
    if (b.step >= 2) {
      rows.push(
        '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">รหัสเงินเดือนของพนักงาน</div></div>',
      );
    }
    if (b.step > 2) {
      rows.push(
        '<div class="wl-chat-row is-right"><div class="wl-chat-bubble tabular">' +
          F.escapeHtml(b.salary_code) +
          '</div></div>',
      );
      if (b.matchedEmpText) {
        rows.push(
          '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">พบในระบบ: <strong>' +
            F.escapeHtml(b.matchedEmpText) +
            '</strong><br/><span class="wl-hint">กรุณาพิมพ์ชื่อ-นามสกุลพนักงานในข้อถัดไปเพื่อยืนยัน</span></div></div>',
        );
      }
    }

    // Step 3: Employee name
    if (b.step >= 3) {
      rows.push(
        '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">ชื่อ-นามสกุลพนักงาน</div></div>',
      );
    }
    if (b.step > 3) {
      rows.push(
        '<div class="wl-chat-row is-right"><div class="wl-chat-bubble">' +
          F.escapeHtml(b.emp_name) +
          '</div></div>',
      );
    }

    // Step 4: Details
    if (b.step >= 4) {
      var topicHint = MSG_TOPIC_MAP[b.topic] ? MSG_TOPIC_MAP[b.topic].hint : '';
      rows.push(
        '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">รายละเอียดที่ต้องการแจ้ง' +
          (topicHint ? '<div class="wl-hint" style="margin-top:4px;">' + F.escapeHtml(topicHint) + '</div>' : '') +
          '</div></div>',
      );
    }
    if (b.step > 4) {
      rows.push(
        '<div class="wl-chat-row is-right"><div class="wl-chat-bubble">' +
          escapeMultiline(b.body) +
          '</div></div>',
      );
    }

    // Step 5: Summary & Confirm
    if (b.step >= 5) {
      rows.push(
        '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">' +
          '<strong>สรุปเรื่องที่จะส่งถึงแอดมิน</strong>' +
          '<div style="margin-top:6px;" class="tabular"><strong>สาขา/แผนก:</strong> ' +
          F.escapeHtml(state.activeUnit) +
          '</div>' +
          '<div><strong>หัวข้อ:</strong> ' +
          F.escapeHtml(msgTopicLabel(b.topic)) +
          '</div>' +
          '<div class="tabular"><strong>รหัสเงินเดือน:</strong> ' +
          F.escapeHtml(b.salary_code) +
          '</div>' +
          '<div><strong>ชื่อ-นามสกุล:</strong> ' +
          F.escapeHtml(b.emp_name) +
          '</div>' +
          '<div><strong>รายละเอียด:</strong><br/>' +
          escapeMultiline(b.body) +
          '</div>' +
          '</div></div>',
      );
    }
    if (b.step === 5) {
      rows.push(
        '<div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:4px;">' +
          '<button type="button" class="wl-btn wl-btn-primary" id="btn-bot-submit" style="flex:1 1 auto;">ส่งเรื่อง</button>' +
          '<button type="button" class="wl-btn wl-btn-secondary" id="btn-bot-edit">แก้ไข</button>' +
          '</div>',
      );
    }

    // Step 6: Submitted confirmation
    if (b.step === 6) {
      rows.push(
        '<div class="wl-chat-row is-left"><div class="wl-chat-bubble">' +
          'รับเรื่องแล้ว เลขที่ #' +
          F.escapeHtml(b.submittedThreadId) +
          ' เดี๋ยวแอดมินจะตอบกลับในช่องแชทนี้ครับ' +
          '</div></div>' +
          '<div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:4px;">' +
          '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-bot-go-list">ดูเรื่องของฉัน</button>' +
          '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" id="btn-bot-again">แจ้งเรื่องใหม่</button>' +
          '</div>',
      );
    }

    var bodyEl = $('wl-chat-body');
    bodyEl.innerHTML = '<div class="wl-chat-stream">' + rows.join('') + '</div>';
    bodyEl.scrollTop = bodyEl.scrollHeight;

    // Bind body actions
    var topicBtns = bodyEl.querySelectorAll('[data-bot-topic]');
    for (var i = 0; i < topicBtns.length; i++) {
      topicBtns[i].addEventListener('click', function () {
        b.topic = this.getAttribute('data-bot-topic');
        b.step = 2;
        b.error = '';
        renderChatBot();
      });
    }
    var submitBtn = bodyEl.querySelector('#btn-bot-submit');
    if (submitBtn) {
      submitBtn.addEventListener('click', function () {
        submitBotCreate(submitBtn);
      });
    }
    var editBtn = bodyEl.querySelector('#btn-bot-edit');
    if (editBtn) {
      editBtn.addEventListener('click', function () {
        startChatBot(true);
      });
    }
    var goListBtn = bodyEl.querySelector('#btn-bot-go-list');
    if (goListBtn) {
      goListBtn.addEventListener('click', function () {
        loadBranchThreads();
      });
    }
    var againBtn = bodyEl.querySelector('#btn-bot-again');
    if (againBtn) {
      againBtn.addEventListener('click', function () {
        startChatBot(false);
      });
    }

    // Footer input for steps 2, 3, 4
    var footEl = $('wl-chat-foot');
    if (b.step === 2 || b.step === 3 || b.step === 4) {
      footEl.hidden = false;
      var errHtml = b.error
        ? '<div class="wl-error-msg" style="display:flex;">' + F.escapeHtml(b.error) + '</div>'
        : '';
      var inputHtml = '';
      if (b.step === 2) {
        inputHtml =
          '<input id="chat-bot-inp" class="wl-input tabular" type="text" inputmode="numeric" maxlength="10" placeholder="ตัวเลข 6-10 หลัก เช่น 100001" value="' +
          F.escapeHtml(b.salary_code) +
          '" />';
      } else if (b.step === 3) {
        inputHtml =
          '<input id="chat-bot-inp" class="wl-input" type="text" maxlength="120" placeholder="พิมพ์ชื่อ-นามสกุลพนักงาน" value="' +
          F.escapeHtml(b.emp_name) +
          '" />';
      } else {
        var ph = MSG_TOPIC_MAP[b.topic] ? MSG_TOPIC_MAP[b.topic].hint : 'พิมพ์รายละเอียดที่ต้องการแจ้ง';
        inputHtml =
          '<textarea id="chat-bot-inp" class="wl-textarea" maxlength="2000" placeholder="' +
          F.escapeHtml(ph) +
          '">' +
          F.escapeHtml(b.body) +
          '</textarea>';
      }
      footEl.innerHTML =
        errHtml +
        '<div class="wl-chat-foot-row">' +
        inputHtml +
        '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-bot-next">ถัดไป</button>' +
        '</div>';

      var inpEl = footEl.querySelector('#chat-bot-inp');
      var nextBtn = footEl.querySelector('#btn-bot-next');
      nextBtn.addEventListener('click', submitBotStep);
      inpEl.addEventListener('keydown', function (ev) {
        if (b.step !== 4 && ev.key === 'Enter') {
          ev.preventDefault();
          submitBotStep();
        }
      });
      inpEl.focus();
    } else {
      footEl.hidden = true;
      footEl.innerHTML = '';
    }
  }

  function submitBotStep() {
    var b = state.chat.bot;
    var inpEl = $('chat-bot-inp');
    if (!inpEl) return;
    var val = inpEl.value.trim();

    if (b.step === 2) {
      if (!MSG_SALARY_RE.test(val)) {
        b.error = 'กรุณากรอกรหัสเงินเดือนเป็นตัวเลข 6-10 หลัก';
        renderChatBot();
        return;
      }
      b.salary_code = val;
      var emps = state.branchDash && Array.isArray(state.branchDash.employees) ? state.branchDash.employees : [];
      var found = emps.find(function (e) {
        return String(e.salary_code) === val;
      });
      b.matchedEmpText = found ? found.name + (found.position ? ' (' + found.position + ')' : '') : '';
      b.error = '';
      b.step = 3;
      renderChatBot();
      return;
    }

    if (b.step === 3) {
      if (val.length < 2 || val.length > 120) {
        b.error = 'กรุณากรอกชื่อ-นามสกุลพนักงาน (2-120 ตัวอักษร)';
        renderChatBot();
        return;
      }
      b.emp_name = val;
      b.error = '';
      b.step = 4;
      renderChatBot();
      return;
    }

    if (b.step === 4) {
      if (val.length < 1 || val.length > 2000) {
        b.error = 'กรุณากรอกรายละเอียดที่ต้องการแจ้ง (1-2000 ตัวอักษร)';
        renderChatBot();
        return;
      }
      b.body = val;
      b.error = '';
      b.step = 5;
      renderChatBot();
    }
  }

  async function submitBotCreate(btn) {
    var b = state.chat.bot;
    setBtnBusy(btn, true, 'กำลังส่งเรื่อง...');
    try {
      var res = await Api.callApi('msg.create', {
        op_id: b.opId,
        unit_code: state.activeUnit,
        topic: b.topic,
        salary_code: b.salary_code,
        emp_name: b.emp_name,
        body: b.body,
      });
      b.submittedThreadId = res.thread.id;
      b.opId = Api.makeUuid();
      b.step = 6;
      renderChatBot();
      refreshMsgUnread();
      if (res.notified === false) {
        showToast('บันทึกเรื่องแล้ว (ส่งแจ้งเตือน LINE ไม่สำเร็จ)');
      } else {
        showToast('ส่งเรื่องถึงแอดมินเรียบร้อย #' + res.thread.id);
      }
    } catch (err) {
      showToast(err.message || 'ส่งเรื่องไม่สำเร็จ');
      setBtnBusy(btn, false);
    }
  }

  function renderRosterPanel(host, query) {
    var q = String(query || '').trim().toLowerCase();
    var list = state.rosterAll.filter(function (e) {
      if (!q) return true;
      var hay = [e.salary_code, e.title, e.first_name, e.last_name, e.unit_code, e.position].join(' ').toLowerCase();
      return hay.indexOf(q) !== -1;
    });

    host.innerHTML =
      '<div class="wl-glass wl-table-card">' +
      '<div class="wl-table-toolbar">' +
      '<div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">' +
      '<input id="inp-roster-search" class="wl-input" style="max-width:260px; min-height:38px;" type="search" placeholder="ค้นหารหัส / ชื่อ / สาขา..." value="' +
      F.escapeHtml(query) +
      '" />' +
      '<span class="wl-hint tabular">' +
      list.length +
      ' คน</span>' +
      '</div>' +
      '<div style="display:flex; gap:8px; flex-wrap:wrap;">' +
      '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" id="btn-roster-import">นำเข้า Excel รายชื่อ</button>' +
      '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-roster-add">เพิ่มพนักงาน</button>' +
      '</div></div>' +
      (list.length
        ? list
            .slice(0, 150)
            .map(function (e) {
              var fullName = [e.title, e.first_name, e.last_name].filter(Boolean).join(' ');
              return (
                '<div class="wl-table-row">' +
                '<div><strong>' +
                F.escapeHtml(fullName) +
                '</strong><div class="wl-hint tabular">' +
                F.escapeHtml(e.salary_code) +
                ' · ' +
                F.escapeHtml(e.position || '-') +
                '</div></div>' +
                '<div><span class="wl-badge wl-badge-primary">' +
                F.escapeHtml(e.unit_code) +
                '</span> <span class="wl-badge">' +
                F.escapeHtml(e.type) +
                '</span></div>' +
                '<div class="wl-hint tabular">' +
                (e.start_date ? 'เริ่มงาน ' + F.formatThaiDate(e.start_date) : 'ไม่ระบุวันเริ่มงาน') +
                (e.active === false ? ' · ปิดใช้งาน' : '') +
                '</div>' +
                '<div style="display:flex; gap:6px; flex-wrap:wrap;">' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-emp-edit="' +
                F.escapeHtml(e.salary_code) +
                '">แก้ไข</button>' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-emp-move="' +
                F.escapeHtml(e.salary_code) +
                '">ย้ายสาขา</button>' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-emp-type="' +
                F.escapeHtml(e.salary_code) +
                '">เปลี่ยนประเภท</button>' +
                '</div></div>'
              );
            })
            .join('')
        : '<div class="wl-empty-state">ไม่พบข้อมูลพนักงาน</div>') +
      '</div>';

    var searchEl = host.querySelector('#inp-roster-search');
    if (searchEl) {
      searchEl.addEventListener('input', function () {
        renderRosterPanel(host, this.value);
      });
    }
    var addBtn = host.querySelector('#btn-roster-add');
    if (addBtn) addBtn.addEventListener('click', function () { openEmpUpsertModal(null); });
    var impBtn = host.querySelector('#btn-roster-import');
    if (impBtn) impBtn.addEventListener('click', openEmpImportModal);
  }

  function renderSetupPanel(host) {
    var zoneMap = {};
    state.zones.forEach(function (z) {
      zoneMap[z.id] = z.name;
    });

    host.innerHTML =
      '<div class="wl-glass wl-table-card" style="margin-bottom:var(--space-4);">' +
      '<div class="wl-table-toolbar"><h2 class="wl-h2">โซนและผู้อนุมัติประจำโซน (' +
      state.zones.length +
      ')</h2>' +
      '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-zone-add">เพิ่มโซน</button></div>' +
      (state.zones.length
        ? state.zones
            .map(function (z) {
              return (
                '<div class="wl-table-row">' +
                '<div><strong>' +
                F.escapeHtml(z.name) +
                '</strong><div class="wl-hint tabular">Zone ID: ' +
                z.id +
                '</div></div>' +
                '<div class="wl-hint" style="grid-column:span 2;">ผู้อนุมัติ (AP): ' +
                F.escapeHtml((z.approvers || []).join(', ') || 'ยังไม่ได้กำหนด') +
                '</div>' +
                '<div style="display:flex; gap:6px; flex-wrap:wrap;">' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-zone-edit="' +
                z.id +
                '">แก้ไขชื่อ</button>' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-zone-ap="' +
                z.id +
                '">กำหนด AP</button>' +
                '</div></div>'
              );
            })
            .join('')
        : '<div class="wl-empty-state">ยังไม่มีโซน</div>') +
      '</div>' +
      '<div class="wl-glass wl-table-card">' +
      '<div class="wl-table-toolbar"><h2 class="wl-h2">สาขาและแผนก / ตั้งค่าการอนุมัติ (' +
      state.units.length +
      ')</h2>' +
      '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-unit-add">เพิ่มสาขา / แผนก</button></div>' +
      (state.units.length
        ? state.units
            .map(function (u) {
              return (
                '<div class="wl-table-row">' +
                '<div><strong>' +
                F.escapeHtml(u.code) +
                '</strong> · ' +
                F.escapeHtml(u.name) +
                '<div class="wl-hint">' +
                (u.kind === 'DEPT'
                  ? 'แผนกสำนักงานใหญ่'
                  : (u.brand || 'ไม่ระบุแบรนด์') + ' · โซน: ' + (zoneMap[u.zone_id] || '-')) +
                (u.active === false ? ' · ปิดใช้งาน' : '') +
                '</div></div>' +
                '<div style="grid-column:span 2;"><span class="wl-badge ' +
                (Number(u.wf_steps) === 0 ? '' : 'wl-badge-primary') +
                '">' +
                F.escapeHtml(wfSummary(u)) +
                '</span></div>' +
                '<div style="display:flex; gap:6px; flex-wrap:wrap;">' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-unit-edit="' +
                F.escapeHtml(u.code) +
                '">แก้ไขหน่วย</button>' +
                '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-unit-wf="' +
                F.escapeHtml(u.code) +
                '">ขั้นอนุมัติ</button>' +
                '</div></div>'
              );
            })
            .join('')
        : '<div class="wl-empty-state">ยังไม่มีข้อมูลสาขาหรือแผนก</div>') +
      '</div>';

    host.querySelector('#btn-zone-add').addEventListener('click', function () {
      openZoneModal(null);
    });
    host.querySelector('#btn-unit-add').addEventListener('click', function () {
      openUnitModal(null);
    });
  }

  function renderRulesPanel(host, rules) {
    host.innerHTML =
      '<div class="wl-glass wl-table-card">' +
      '<div class="wl-table-toolbar"><h2 class="wl-h2">กฎการหักคะแนน ปี ' +
      (state.scoreYear + 543) +
      ' (ค.ศ. ' +
      state.scoreYear +
      ')</h2>' +
      '<button type="button" class="wl-btn wl-btn-primary wl-btn-sm" id="btn-rule-add">เพิ่ม / แก้ไขกฎ</button></div>' +
      (rules.length
        ? rules
            .map(function (r) {
              return (
                '<div class="wl-table-row">' +
                '<div><strong>' +
                F.escapeHtml(r.code) +
                '</strong></div>' +
                '<div style="grid-column:span 2;">' +
                F.escapeHtml(r.text) +
                '<div class="wl-hint tabular">' +
                r.points +
                ' คะแนน ' +
                (r.per_day ? 'ต่อวัน (per_day)' : 'ต่อครั้ง') +
                '</div></div>' +
                '<div><button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-rule-edit="' +
                F.escapeHtml(r.code) +
                '">แก้ไข</button></div>' +
                '</div>'
              );
            })
            .join('')
        : '<div class="wl-empty-state">ยังไม่มีกฎสำหรับปีคะแนนนี้</div>') +
      '</div>';

    host.querySelector('#btn-rule-add').addEventListener('click', function () {
      openRuleModal(null);
    });
  }

  function renderTrackingPanel(host) {
    var d = state.adminDash || {};
    var exMap = {};
    ((state.exportStatus && state.exportStatus.units) || []).forEach(function (u) {
      exMap[u.code] = u.lastExport;
    });
    var units = d.units || [];

    host.innerHTML =
      '<div class="wl-glass wl-table-card">' +
      '<div class="wl-table-toolbar"><h2 class="wl-h2">ติดตามส่งประจำสัปดาห์ และ Export ปลายปี ' +
      (state.scoreYear + 543) +
      '</h2><span class="wl-hint">ครบกำหนด Export ภายใน 5 มกราคม</span></div>' +
      '<div class="wl-table-head"><span>สาขา / แผนก</span><span>สถานะประจำสัปดาห์</span><span>Export ล่าสุด</span><span>ตรวจสอบ</span></div>' +
      units
        .map(function (u) {
          var lastEx = exMap[u.code] || u.lastExport;
          return (
            '<div class="wl-table-row">' +
            '<div><strong>' +
            F.escapeHtml(u.code) +
            '</strong> · ' +
            F.escapeHtml(u.name) +
            '</div>' +
            '<div>' +
            (u.weeklySubmitted
              ? '<span class="wl-badge wl-badge-success">ส่งสัปดาห์นี้แล้ว</span>'
              : '<span class="wl-badge wl-badge-danger">ยังไม่ส่งสัปดาห์นี้</span>') +
            '</div>' +
            '<div class="wl-hint tabular">' +
            (lastEx
              ? '<span class="wl-badge wl-badge-success">ส่งออกแล้ว</span> ' +
                F.formatThaiDateTime(lastEx.at) +
                ' (' +
                F.escapeHtml(lastEx.by_user) +
                ')'
              : '<span class="wl-badge wl-badge-warning">ยังไม่ส่งออก</span>') +
            '</div>' +
            '<div><button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" data-jump-unit="' +
            F.escapeHtml(u.code) +
            '">เปิดสาขา</button></div>' +
            '</div>'
          );
        })
        .join('') +
      '</div>';
  }

  function renderHistoryImportPanel(host) {
    var imp = state.historyImport;
    host.innerHTML =
      '<div class="wl-glass wl-form-card">' +
      '<h2 class="wl-h2">นำเข้าประวัติย้อนหลัง (Dry Run ก่อนบันทึกจริง)</h2>' +
      '<p class="wl-subtitle">รองรับ 3 ประเภท: รายการหักคะแนน (DED), เหตุการณ์ฉุกเฉิน (EVT), และใบเตือนที่ออกไปแล้ว (LETTER)</p>' +
      '<div class="wl-form-row-2">' +
      '<div class="wl-field"><span class="wl-label" id="lbl-imp-kind">ประเภทข้อมูล</span><div id="ps-imp-kind"></div></div>' +
      '<div class="wl-field"><label class="wl-label" for="inp-imp-file">เลือกไฟล์ Excel (.xlsx)</label>' +
      '<input id="inp-imp-file" class="wl-input" type="file" accept=".xlsx,.xls" /></div>' +
      '</div>' +
      '<div style="display:flex; gap:8px; flex-wrap:wrap;">' +
      '<button type="button" class="wl-btn wl-btn-secondary" id="btn-imp-dry"' +
      (!imp.rows.length ? ' disabled' : '') +
      '>ตรวจสอบข้อมูล (Dry Run)</button>' +
      '<button type="button" class="wl-btn wl-btn-primary" id="btn-imp-commit"' +
      (!(imp.dryRunRes && imp.dryRunRes.ok) ? ' disabled' : '') +
      '>ยืนยันนำเข้าจริง (' +
      imp.rows.length +
      ' แถว)</button>' +
      '</div>' +
      '<div id="imp-report-box"></div>' +
      '</div>';

    mountPastelSelect($('ps-imp-kind'), {
      id: 'imp-kind',
      labelId: 'lbl-imp-kind',
      value: imp.kind,
      options: [
        { value: 'DED', label: 'DED · รายการหักคะแนนวินัย', desc: 'salary_code, incident_date, rule_code, days, reason, points' },
        { value: 'EVT', label: 'EVT · เหตุการณ์ฉุกเฉิน', desc: 'salary_code, start_date, days, cause' },
        { value: 'LETTER', label: 'LETTER · ใบเตือนที่ออกแล้ว', desc: 'salary_code, code, memo_no, issue_date' },
      ],
      onChange: function (v) {
        imp.kind = v;
        imp.rows = [];
        imp.parseErrors = [];
        imp.dryRunRes = null;
        renderHistoryImportPanel(host);
      },
    });

    var reportBox = host.querySelector('#imp-report-box');
    var repParts = [];
    if (imp.rows.length || imp.parseErrors.length) {
      repParts.push(
        '<div class="wl-notice">อ่านไฟล์ได้ ' +
          imp.rows.length +
          ' แถวที่ถูกต้อง · พบข้อผิดพลาดจากไฟล์ ' +
          imp.parseErrors.length +
          ' แถว</div>',
      );
    }
    if (imp.parseErrors.length) {
      repParts.push(
        '<div class="wl-notice wl-notice-danger"><div><strong>ข้อผิดพลาดในการอ่านไฟล์:</strong><br/>' +
          imp.parseErrors
            .slice(0, 20)
            .map(function (e) {
              return 'แถว ' + e.row + ': ' + F.escapeHtml(e.message);
            })
            .join('<br/>') +
          '</div></div>',
      );
    }
    if (imp.dryRunRes) {
      var dr = imp.dryRunRes;
      repParts.push(
        '<div class="wl-notice ' +
          (dr.ok ? 'wl-notice-success' : 'wl-notice-danger') +
          '"><div><strong>ผล Dry Run จากเซิร์ฟเวอร์: ' +
          (dr.ok ? 'ผ่านพร้อมนำเข้าจริง' : 'พบข้อผิดพลาด ' + (dr.errors || []).length + ' รายการ') +
          '</strong>' +
          ((dr.skipped || []).length
            ? '<br/>ข้ามรายการที่นำเข้าไปแล้ว ' + dr.skipped.length + ' แถว (ไม่นำเข้าซ้ำ)'
            : '') +
          ((dr.errors || []).length
            ? '<br/>' +
              dr.errors
                .slice(0, 20)
                .map(function (e) {
                  return 'แถว ' + e.row + ': ' + F.escapeHtml(e.message);
                })
                .join('<br/>')
            : '') +
          ((dr.totals || []).length
            ? '<br/>ยอดรวมต่อพนักงาน: ' +
              dr.totals
                .slice(0, 15)
                .map(function (t) {
                  return F.escapeHtml(t.salary_code) + ' = ' + t.points + ' คะแนน';
                })
                .join(', ')
            : '') +
          '</div></div>',
      );
    }
    reportBox.innerHTML = repParts.join('');

    host.querySelector('#inp-imp-file').addEventListener('change', async function () {
      var f = this.files && this.files[0];
      if (!f) return;
      try {
        var parsed = await Excel.parseImport(f, imp.kind);
        imp.rows = parsed.rows || [];
        imp.parseErrors = parsed.errors || [];
        imp.dryRunRes = null;
        renderHistoryImportPanel(host);
      } catch (err) {
        showToast(err.message || 'อ่านไฟล์ Excel ไม่สำเร็จ');
      }
    });

    host.querySelector('#btn-imp-dry').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังตรวจสอบ...');
      try {
        imp.dryRunRes = await Api.callApi('import.history', {
          kind: imp.kind,
          rows: imp.rows,
          dryRun: true,
        });
        renderHistoryImportPanel(host);
      } catch (err) {
        showToast(err.message || 'ตรวจสอบ Dry Run ไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });

    host.querySelector('#btn-imp-commit').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังนำเข้า...');
      // Small batches keep each request well under the server time limit; rows already
      // imported are skipped by the server, so pressing again after a cut-off is safe.
      var BATCH = 40;
      var imported = 0;
      var skipped = 0;
      try {
        for (var b = 0; b < imp.rows.length; b += BATCH) {
          setBtnBusy(btn, true, 'กำลังนำเข้า ' + Math.min(b + BATCH, imp.rows.length) + '/' + imp.rows.length + '...');
          var res = await Api.callApi('import.history', {
            kind: imp.kind,
            rows: imp.rows.slice(b, b + BATCH),
            dryRun: false,
          });
          imported += res.imported || 0;
          skipped += (res.skipped || []).length;
        }
        imp.rows = [];
        imp.dryRunRes = null;
        showToast(
          'นำเข้าเรียบร้อย ' + imported + ' รายการ' + (skipped ? ' · ข้ามรายการที่นำเข้าไปแล้ว ' + skipped + ' รายการ' : ''),
        );
        renderHistoryImportPanel(host);
        await refreshAdminData();
      } catch (err) {
        showToast(
          (err.message || 'นำเข้าข้อมูลไม่สำเร็จ') +
            (imported ? ' (นำเข้าแล้ว ' + imported + ' รายการ กดยืนยันอีกครั้งเพื่อนำเข้าส่วนที่เหลือ)' : ''),
        );
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function renderLogPanel(host) {
    host.innerHTML =
      '<div class="wl-glass wl-table-card">' +
      '<div class="wl-table-toolbar"><h2 class="wl-h2">ประวัติการแก้ไขและกิจกรรมระบบ (ล่าสุด ' +
      state.logs.length +
      ' รายการ)</h2></div>' +
      (state.logs.length
        ? state.logs
            .map(function (lg) {
              return (
                '<div class="wl-table-row">' +
                '<div><strong>' +
                F.escapeHtml(lg.action) +
                '</strong><div class="wl-hint tabular">' +
                F.formatThaiDateTime(lg.at) +
                '</div></div>' +
                '<div class="wl-hint">ผู้ทำรายการ: <strong>' +
                F.escapeHtml(lg.actor) +
                '</strong></div>' +
                '<div class="wl-hint tabular">' +
                F.escapeHtml(lg.table_name) +
                ' #' +
                F.escapeHtml(lg.row_id) +
                '</div>' +
                '<div><details><summary class="wl-hint" style="cursor:pointer;">ดู before / after</summary>' +
                '<pre class="wl-json-pre">' +
                F.escapeHtml(JSON.stringify({ before: lg.before, after: lg.after }, null, 2)) +
                '</pre></details></div>' +
                '</div>'
              );
            })
            .join('')
        : '<div class="wl-empty-state">ยังไม่มีประวัติกิจกรรม</div>') +
      '</div>';
  }

  // ---------------------------------------------------------------------------
  // Admin Letter Issue / A4 Preview / PDF Upload Modal
  // ---------------------------------------------------------------------------
  async function openLetterModal(stepId) {
    var body = openModal(
      'ตรวจสอบและออกใบเตือน (A4)',
      'รายการ #' + stepId,
      '<div class="wl-hint">กำลังเตรียมข้อมูลเอกสาร...</div>',
      { wide: true },
    );

    var issueKey = Api.makeUuid();
    var currentStep = null;
    var currentLetter = null;

    async function loadPrepared(extra) {
      var res = await Api.callApi('letter.prepare', { step_id: Number(stepId), extra: extra });
      currentStep = res.step;
      currentLetter = res.letter;
      renderLetterModalBody();
    }

    function renderLetterModalBody() {
      var isQueued = currentStep.status === 'QUEUED';
      var needsIncentive = currentLetter.code === 'WARN2' || currentLetter.code === 'SUSPEND';
      var extraVal = (currentLetter.extra && currentLetter.extra.incentiveFrom) || '';

      body.innerHTML =
        (needsIncentive && isQueued
          ? '<div class="wl-field"><label class="wl-label" for="inp-let-inc">รอบ/เดือนงดจ่าย Incentive (สำหรับ ' +
            F.escapeHtml(currentLetter.code) +
            ')</label>' +
            '<div style="display:flex; gap:8px; flex-wrap:wrap;">' +
            '<input id="inp-let-inc" class="wl-input" style="max-width:300px;" type="text" value="' +
            F.escapeHtml(extraVal) +
            '" placeholder="เช่น ตุลาคม 2569 หรือ 29 ตุลาคม 2569" />' +
            '<button type="button" class="wl-btn wl-btn-secondary wl-btn-sm" id="btn-let-preview-inc">อัปเดตตัวอย่าง</button>' +
            '</div></div>'
          : '') +
        '<div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">' +
        '<span class="wl-badge ' +
        (isQueued ? 'wl-badge-warning' : 'wl-badge-success') +
        '">' +
        F.escapeHtml(F.STATUS_LABELS[currentStep.status] || currentStep.status) +
        '</span>' +
        (currentLetter.memoNo
          ? '<span class="wl-badge wl-badge-primary tabular">เลขที่: ' + F.escapeHtml(currentLetter.memoNo) + '</span>'
          : '<span class="wl-hint">ยังไม่ออกเลข MEMO (จะขอเลขจาก DocGen เมื่อกดออกใบเตือน)</span>') +
        '</div>' +
        '<div class="wl-letter-viewport"><div id="modal-letter-stage"></div></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px; flex-wrap:wrap;">' +
        (isQueued
          ? '<label style="display:flex; gap:6px; align-items:center; margin-right:auto;">' +
            '<input type="checkbox" id="chk-let-nosign" /> พนักงานลาออกแล้ว ไม่ต้องรับลายเซ็น (ออกเลขเก็บเป็นประวัติ)</label>' +
            '<button type="button" class="wl-btn wl-btn-primary" id="btn-let-issue">ยืนยันออกเลข MEMO (DocGen)</button>'
          : '<button type="button" class="wl-btn wl-btn-primary" id="btn-let-pdf">สร้าง PDF และแนบเข้าระบบ</button>' +
            '<button type="button" class="wl-btn wl-btn-secondary" id="btn-let-print">พิมพ์ A4</button>') +
        '</div>';

      var stage = body.querySelector('#modal-letter-stage');
      Letter.mountLetter(stage, currentLetter, {
        headerBandUrl: 'assets/header-band.png',
        signatureDirectorUrl: 'assets/signature-director.png',
      });

      var updBtn = body.querySelector('#btn-let-preview-inc');
      if (updBtn) {
        updBtn.addEventListener('click', function () {
          var v = body.querySelector('#inp-let-inc').value.trim();
          loadPrepared({ incentiveFrom: v }).catch(function (e) {
            showToast(e.message);
          });
        });
      }

      var issueBtn = body.querySelector('#btn-let-issue');
      if (issueBtn) {
        issueBtn.addEventListener('click', async function () {
          setBtnBusy(issueBtn, true, 'กำลังออกเลขจาก DocGen...');
          try {
            var incInp = body.querySelector('#inp-let-inc');
            var extra = incInp ? { incentiveFrom: incInp.value.trim() } : {};
            var res = await Api.callApi('letter.issue', {
              step_id: Number(stepId),
              issue_key: issueKey,
              extra: extra,
              no_signature: Boolean(body.querySelector('#chk-let-nosign') && body.querySelector('#chk-let-nosign').checked),
            });
            currentStep = res.step;
            currentLetter = res.letter;
            renderLetterModalBody();
            showToast('ออกเลขใบเตือน ' + res.memo_no + ' เรียบร้อย');
            await refreshAdminData();
          } catch (err) {
            showToast(err.message || 'ออกเลขไม่สำเร็จ');
          } finally {
            setBtnBusy(issueBtn, false);
          }
        });
      }

      var pdfBtn = body.querySelector('#btn-let-pdf');
      if (pdfBtn) {
        pdfBtn.addEventListener('click', async function () {
          setBtnBusy(pdfBtn, true, 'กำลังสร้างและอัปโหลด PDF...');
          try {
            var built = await Letter.buildLetterPdf(stage);
            var safeMemo = String(currentLetter.memoNo || 'letter-' + stepId).replace(/[^\w.-]+/g, '_');
            var pdfFile = new File([built.blob], safeMemo + '.pdf', { type: 'application/pdf' });
            var uploaded = await Api.uploadFile('LETTER_PDF', Number(stepId), pdfFile);
            await Api.callApi('letter.attachPdf', { step_id: Number(stepId), file_id: uploaded.id });
            built.pdf.save(safeMemo + '.pdf');
            showToast('สร้างและแนบไฟล์ PDF เรียบร้อย');
            await refreshAdminData();
          } catch (err) {
            showToast(err.message || 'สร้างไฟล์ PDF ไม่สำเร็จ');
          } finally {
            setBtnBusy(pdfBtn, false);
          }
        });
      }

      var printBtn = body.querySelector('#btn-let-print');
      if (printBtn) {
        printBtn.addEventListener('click', function () {
          // Print only the letter: its A4 pages go into an off-screen iframe that holds nothing else.
          Letter.fitLetterPages(stage);
          var old = document.getElementById('wl-print-frame');
          if (old) old.parentNode.removeChild(old);
          var cssLink = document.querySelector('link[href*="letter/letter.css"]');
          var frame = document.createElement('iframe');
          frame.id = 'wl-print-frame';
          frame.setAttribute('aria-hidden', 'true');
          frame.style.cssText = 'position:fixed;left:-10000px;top:0;width:210mm;height:297mm;border:0;';
          frame.srcdoc =
            '<!doctype html><html lang="th"><head><meta charset="utf-8" /><base href="' +
            F.escapeHtml(document.baseURI) +
            '" />' +
            (cssLink ? '<link rel="stylesheet" href="' + F.escapeHtml(cssLink.href) + '" />' : '') +
            '<style>@page{size:A4;margin:0}html,body{margin:0;padding:0;background:#fff}' +
            '.wl-letter-doc{display:block;padding:0;margin:0}.wl-a4-page{margin:0;box-shadow:none}</style>' +
            '</head><body>' +
            stage.innerHTML +
            '</body></html>';
          frame.onload = function () {
            var win = frame.contentWindow;
            var fontsReady = win.document.fonts && win.document.fonts.ready ? win.document.fonts.ready : Promise.resolve();
            fontsReady.then(function () {
              win.focus();
              win.print();
            });
          };
          document.body.appendChild(frame);
        });
      }
    }

    try {
      await loadPrepared(undefined);
    } catch (err) {
      body.innerHTML = '<div class="wl-notice wl-notice-danger">' + F.escapeHtml(err.message) + '</div>';
    }
  }

  async function markLetterNoSignature(stepId, btn) {
    if (!window.confirm('ยืนยันว่าพนักงานลาออกแล้ว ใบเตือนนี้ไม่ต้องรอฉบับเซ็น (เลข MEMO ยังเก็บเป็นประวัติ)')) return;
    setBtnBusy(btn, true, 'กำลังบันทึก...');
    try {
      await Api.callApi('letter.noSignature', { step_id: stepId });
      showToast('บันทึกแล้ว: ไม่ต้องรอฉบับเซ็น');
      await refreshAdminData();
    } catch (err) {
      showToast(err.message || 'บันทึกไม่สำเร็จ');
      setBtnBusy(btn, false);
    }
  }

  function openDismissOrVoidStepModal(stepId, isVoid) {
    var body = openModal(
      isVoid ? 'ยกเลิกใบเตือนที่ออกเลขแล้ว #' + stepId : 'ปิดรายการคิว #' + stepId,
      isVoid ? 'ระบบจะยกเลิกเลขที่เอกสารใน DocGen ด้วย' : 'รายการที่ปิดแล้วจะไม่กลับมาเข้าคิวอีกในปีคะแนนนี้',
      '<div class="wl-field"><label class="wl-label" for="inp-step-reason">เหตุผล (จำเป็น)</label>' +
        '<textarea id="inp-step-reason" class="wl-textarea" placeholder="ระบุเหตุผลอย่างชัดเจน"></textarea></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="btn-st-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-danger" id="btn-st-ok">ยืนยัน</button></div>',
    );
    body.querySelector('#btn-st-cancel').addEventListener('click', closeModal);
    body.querySelector('#btn-st-ok').addEventListener('click', async function () {
      var reason = body.querySelector('#inp-step-reason').value.trim();
      if (reason.length < 3) {
        showToast('กรุณาระบุเหตุผลอย่างน้อย 3 ตัวอักษร');
        return;
      }
      var btn = this;
      setBtnBusy(btn, true, 'กำลังดำเนินการ...');
      try {
        await Api.callApi(isVoid ? 'letter.void' : 'letter.dismiss', { step_id: Number(stepId), reason: reason });
        closeModal();
        showToast(isVoid ? 'ยกเลิกใบเตือนเรียบร้อย' : 'ปิดรายการเรียบร้อย');
        await refreshAdminData();
      } catch (err) {
        showToast(err.message || 'ดำเนินการไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  // ---------------------------------------------------------------------------
  // Admin Setup & Roster Modals (emp.upsert, emp.move, emp.setType, emp.import,
  // unit.upsert, unit.setWorkflow, zone.upsert, zone.setApprovers, rule.upsert)
  // ---------------------------------------------------------------------------
  function openEmpUpsertModal(emp) {
    var isEdit = Boolean(emp);
    var curType = emp ? emp.type : 'STAFF';
    var curUnit = emp ? emp.unit_code : state.activeUnit;
    var body = openModal(
      isEdit ? 'แก้ไขข้อมูลพนักงาน ' + emp.salary_code : 'เพิ่มพนักงานใหม่',
      '',
      '<div class="wl-form-row-2">' +
        '<div class="wl-field"><label class="wl-label" for="m-emp-code">รหัสพนักงาน</label>' +
        '<input id="m-emp-code" class="wl-input tabular" value="' +
        F.escapeHtml(emp ? emp.salary_code : '') +
        '"' +
        (isEdit ? ' disabled' : '') +
        ' /></div>' +
        '<div class="wl-field"><label class="wl-label" for="m-emp-title">คำนำหน้า</label>' +
        '<input id="m-emp-title" class="wl-input" value="' +
        F.escapeHtml(emp ? emp.title : '') +
        '" placeholder="นาย / นาง / นางสาว" /></div>' +
        '</div>' +
        '<div class="wl-form-row-2">' +
        '<div class="wl-field"><label class="wl-label" for="m-emp-fn">ชื่อจริง</label>' +
        '<input id="m-emp-fn" class="wl-input" value="' +
        F.escapeHtml(emp ? emp.first_name : '') +
        '" /></div>' +
        '<div class="wl-field"><label class="wl-label" for="m-emp-ln">นามสกุล</label>' +
        '<input id="m-emp-ln" class="wl-input" value="' +
        F.escapeHtml(emp ? emp.last_name : '') +
        '" /></div>' +
        '</div>' +
        '<div class="wl-form-row-2">' +
        '<div class="wl-field"><span class="wl-label" id="m-lbl-type">ประเภทพนักงาน</span><div id="m-ps-type"></div></div>' +
        '<div class="wl-field"><span class="wl-label" id="m-lbl-unit">สาขา / แผนก</span><div id="m-ps-unit"></div></div>' +
        '</div>' +
        '<div class="wl-form-row-2">' +
        '<div class="wl-field"><label class="wl-label" for="m-emp-pos">ตำแหน่ง</label>' +
        '<input id="m-emp-pos" class="wl-input" value="' +
        F.escapeHtml(emp ? emp.position : '') +
        '" /></div>' +
        '<div class="wl-field"><label class="wl-label" for="m-emp-start">วันเริ่มงาน</label>' +
        '<input id="m-emp-start" class="wl-input tabular" type="date" value="' +
        F.escapeHtml(emp && emp.start_date ? String(emp.start_date).slice(0, 10) : '') +
        '" /></div>' +
        '</div>' +
        '<label class="wl-check-card"><input type="checkbox" id="m-emp-active"' +
        (!emp || emp.active !== false ? ' checked' : '') +
        ' /><span>ยังปฏิบัติงานอยู่ (Active)</span></label>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-emp-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-emp-save">บันทึก</button></div>',
    );

    var psType = mountPastelSelect(body.querySelector('#m-ps-type'), {
      id: 'm-emp-type',
      labelId: 'm-lbl-type',
      value: curType,
      options: Object.keys(F.EMP_TYPE_LABELS).map(function (k) {
        return { value: k, label: k + ' · ' + F.EMP_TYPE_LABELS[k] };
      }),
    });
    var psUnit = mountPastelSelect(body.querySelector('#m-ps-unit'), {
      id: 'm-emp-unit',
      searchable: true,
      labelId: 'm-lbl-unit',
      value: curUnit,
      options: state.units.map(function (u) {
        return { value: u.code, label: unitLabel(u) };
      }),
    });

    body.querySelector('#m-emp-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-emp-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        await Api.callApi('emp.upsert', {
          emp: {
            salary_code: body.querySelector('#m-emp-code').value.trim(),
            title: body.querySelector('#m-emp-title').value.trim(),
            first_name: body.querySelector('#m-emp-fn').value.trim(),
            last_name: body.querySelector('#m-emp-ln').value.trim(),
            type: psType.getValue(),
            unit_code: psUnit.getValue(),
            position: body.querySelector('#m-emp-pos').value.trim(),
            start_date: body.querySelector('#m-emp-start').value || null,
            active: body.querySelector('#m-emp-active').checked,
          },
        });
        closeModal();
        showToast('บันทึกข้อมูลพนักงานเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openEmpMoveModal(emp) {
    var body = openModal(
      'ย้ายสาขา / แผนก: ' + emp.salary_code,
      'สาขาปัจจุบัน: ' + emp.unit_code + ' (ประวัติคะแนนจะตามติดตัวพนักงาน)',
      '<div class="wl-field"><span class="wl-label" id="m-lbl-to">สาขา / แผนกปลายทาง</span><div id="m-ps-to"></div></div>' +
        '<div class="wl-field"><label class="wl-label" for="m-mv-date">วันที่มีผลย้าย</label>' +
        '<input id="m-mv-date" class="wl-input tabular" type="date" value="' +
        state.todayIso +
        '" /></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-mv-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-mv-save">ยืนยันการย้าย</button></div>',
    );
    var opts = state.units
      .filter(function (u) {
        return u.code !== emp.unit_code && u.active !== false;
      })
      .map(function (u) {
        return { value: u.code, label: unitLabel(u) };
      });
    var psTo = mountPastelSelect(body.querySelector('#m-ps-to'), {
      id: 'm-move-to',
      searchable: true,
      labelId: 'm-lbl-to',
      value: opts[0] ? opts[0].value : '',
      options: opts,
    });
    body.querySelector('#m-mv-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-mv-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังย้าย...');
      try {
        await Api.callApi('emp.move', {
          salary_code: emp.salary_code,
          to_branch: psTo.getValue(),
          effective: body.querySelector('#m-mv-date').value,
        });
        closeModal();
        showToast('บันทึกการย้ายสาขาเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'ย้ายสาขาไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openEmpTypeModal(emp) {
    var body = openModal(
      'เปลี่ยนประเภทพนักงาน: ' + emp.salary_code,
      'ประเภทปัจจุบัน: ' + emp.type + ' (มีผลกับบันไดใบเตือนตั้งแต่วันที่มีผล)',
      '<div class="wl-field"><span class="wl-label" id="m-lbl-nt">ประเภทใหม่</span><div id="m-ps-nt"></div></div>' +
        '<div class="wl-field"><label class="wl-label" for="m-nt-date">วันที่มีผล</label>' +
        '<input id="m-nt-date" class="wl-input tabular" type="date" value="' +
        state.todayIso +
        '" /></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-nt-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-nt-save">บันทึก</button></div>',
    );
    var psNt = mountPastelSelect(body.querySelector('#m-ps-nt'), {
      id: 'm-new-type',
      labelId: 'm-lbl-nt',
      value: emp.type,
      options: Object.keys(F.EMP_TYPE_LABELS).map(function (k) {
        return { value: k, label: k + ' · ' + F.EMP_TYPE_LABELS[k] };
      }),
    });
    body.querySelector('#m-nt-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-nt-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        await Api.callApi('emp.setType', {
          salary_code: emp.salary_code,
          type: psNt.getValue(),
          effective: body.querySelector('#m-nt-date').value,
        });
        closeModal();
        showToast('เปลี่ยนประเภทพนักงานเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openEmpImportModal() {
    var parsedRows = [];
    var dryOk = false;
    var body = openModal(
      'นำเข้ารายชื่อพนักงานจาก Excel',
      'คอลัมน์: salary_code, title, first_name, last_name, type, position, unit_code, start_date',
      '<div class="wl-field"><label class="wl-label" for="m-ei-file">ไฟล์ Excel (.xlsx)</label>' +
        '<input id="m-ei-file" class="wl-input" type="file" accept=".xlsx,.xls" /></div>' +
        '<div id="m-ei-status" class="wl-hint"></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-ei-dry" disabled>Dry Run</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-ei-go" disabled>ยืนยันนำเข้า</button></div>',
    );
    var stEl = body.querySelector('#m-ei-status');
    var dryBtn = body.querySelector('#m-ei-dry');
    var goBtn = body.querySelector('#m-ei-go');

    body.querySelector('#m-ei-file').addEventListener('change', async function () {
      var f = this.files && this.files[0];
      if (!f) return;
      try {
        var p = await Excel.parseImport(f, 'EMP');
        parsedRows = p.rows || [];
        dryOk = false;
        dryBtn.disabled = !parsedRows.length;
        goBtn.disabled = true;
        stEl.textContent = 'อ่านได้ ' + parsedRows.length + ' แถว · ข้อผิดพลาดไฟล์ ' + (p.errors || []).length;
      } catch (err) {
        stEl.textContent = err.message;
      }
    });
    dryBtn.addEventListener('click', async function () {
      setBtnBusy(dryBtn, true, 'กำลังตรวจ...');
      try {
        var r = await Api.callApi('emp.import', { rows: parsedRows, dryRun: true });
        dryOk = Boolean(r.ok);
        goBtn.disabled = !dryOk;
        stEl.textContent = dryOk
          ? 'Dry Run ผ่านทั้งหมด ' + r.count + ' คน พร้อมนำเข้าจริง'
          : 'พบข้อผิดพลาด ' + (r.errors || []).length + ' แถว: ' + (r.errors[0] ? r.errors[0].message : '');
      } catch (err) {
        stEl.textContent = err.message;
      } finally {
        setBtnBusy(dryBtn, false);
      }
    });
    goBtn.addEventListener('click', async function () {
      if (!dryOk) return;
      setBtnBusy(goBtn, true, 'กำลังนำเข้า...');
      try {
        var r = await Api.callApi('emp.import', { rows: parsedRows, dryRun: false });
        closeModal();
        showToast('นำเข้าพนักงานเรียบร้อย ' + r.imported + ' คน');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message);
      } finally {
        setBtnBusy(goBtn, false);
      }
    });
  }

  function openUnitModal(unit) {
    var isEdit = Boolean(unit);
    var body = openModal(
      isEdit ? 'แก้ไขหน่วยงาน ' + unit.code : 'เพิ่มสาขา / แผนก',
      'แผนกสำนักงานใหญ่ (DEPT) ไม่มีแบรนด์และไม่มีโซน',
      '<div class="wl-form-row-2">' +
        '<div class="wl-field"><label class="wl-label" for="m-u-code">รหัสหน่วยงาน</label>' +
        '<input id="m-u-code" class="wl-input tabular" value="' +
        F.escapeHtml(unit ? unit.code : '') +
        '"' +
        (isEdit ? ' disabled' : '') +
        ' placeholder="เช่น PM026 หรือ HO-HR" /></div>' +
        '<div class="wl-field"><span class="wl-label" id="m-lbl-ukind">ประเภท</span><div id="m-ps-ukind"></div></div>' +
        '</div>' +
        '<div class="wl-field"><label class="wl-label" for="m-u-name">ชื่อสาขา / แผนก</label>' +
        '<input id="m-u-name" class="wl-input" value="' +
        F.escapeHtml(unit ? unit.name : '') +
        '" /></div>' +
        '<div class="wl-form-row-2" id="m-u-branch-fields">' +
        '<div class="wl-field"><span class="wl-label" id="m-lbl-ubrand">แบรนด์</span><div id="m-ps-ubrand"></div></div>' +
        '<div class="wl-field"><span class="wl-label" id="m-lbl-uzone">โซน</span><div id="m-ps-uzone"></div></div>' +
        '</div>' +
        '<label class="wl-check-card"><input type="checkbox" id="m-u-active"' +
        (!unit || unit.active !== false ? ' checked' : '') +
        ' /><span>เปิดใช้งาน (Active)</span></label>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-u-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-u-save">บันทึก</button></div>',
    );

    var branchFields = body.querySelector('#m-u-branch-fields');
    var psKind = mountPastelSelect(body.querySelector('#m-ps-ukind'), {
      id: 'm-u-kind',
      labelId: 'm-lbl-ukind',
      value: unit ? unit.kind : 'BRANCH',
      options: [
        { value: 'BRANCH', label: 'BRANCH · สาขาหน้าร้าน' },
        { value: 'DEPT', label: 'DEPT · แผนกสำนักงานใหญ่' },
      ],
      onChange: function (v) {
        branchFields.hidden = v === 'DEPT';
      },
    });
    branchFields.hidden = psKind.getValue() === 'DEPT';

    var psBrand = mountPastelSelect(body.querySelector('#m-ps-ubrand'), {
      id: 'm-u-brand',
      labelId: 'm-lbl-ubrand',
      value: unit && unit.brand ? unit.brand : '',
      options: [
        { value: '', label: 'ไม่ระบุแบรนด์' },
        { value: 'ไอแคร์', label: 'ไอแคร์' },
        { value: 'ฟาร์แมกซ์', label: 'ฟาร์แมกซ์' },
        { value: 'ซุปเปอร์ดรัก', label: 'ซุปเปอร์ดรัก' },
      ],
    });

    var zoneOpts = [{ value: '', label: 'ไม่ระบุโซน' }].concat(
      state.zones.map(function (z) {
        return { value: String(z.id), label: z.name };
      }),
    );
    var psZone = mountPastelSelect(body.querySelector('#m-ps-uzone'), {
      id: 'm-u-zone',
      labelId: 'm-lbl-uzone',
      value: unit && unit.zone_id ? String(unit.zone_id) : '',
      options: zoneOpts,
    });

    body.querySelector('#m-u-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-u-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        var kind = psKind.getValue();
        await Api.callApi('unit.upsert', {
          unit: {
            code: body.querySelector('#m-u-code').value.trim().toUpperCase(),
            kind: kind,
            name: body.querySelector('#m-u-name').value.trim(),
            brand: kind === 'DEPT' ? null : psBrand.getValue() || null,
            zone_id: kind === 'DEPT' ? null : psZone.getValue() ? Number(psZone.getValue()) : null,
            wf_steps: unit ? Number(unit.wf_steps || 0) : 0,
            wf_step1: unit ? unit.wf_step1 : null,
            wf_step2: unit ? unit.wf_step2 : null,
            active: body.querySelector('#m-u-active').checked,
          },
        });
        closeModal();
        showToast('บันทึกข้อมูลหน่วยงานเรียบร้อย');
        await refreshUnits();
        mountScopePickers();
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openWorkflowModal(unit) {
    var body = openModal(
      'ตั้งค่าขั้นอนุมัติ: ' + unit.code,
      'มีผลเฉพาะรายการใหม่ที่บันทึกหลังจากนี้ (รายการที่ค้างอยู่ใช้ขั้นเดิม)',
      '<div class="wl-field"><span class="wl-label" id="m-lbl-wf">จำนวนขั้นอนุมัติ</span><div id="m-ps-wf"></div></div>' +
        '<div class="wl-field" id="m-wf-s1-wrap"><span class="wl-label" id="m-lbl-wf-s1">ผู้อนุมัติขั้นที่ 1 (ว่าง = ใช้ AP ประจำโซน)</span><div id="m-wf-s1"></div></div>' +
        '<div class="wl-field" id="m-wf-s2-wrap"><span class="wl-label" id="m-lbl-wf-s2">ผู้อนุมัติขั้นที่ 2 (จำเป็นสำหรับ 2 ขั้น)</span><div id="m-wf-s2"></div></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-wf-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-wf-save">บันทึกขั้นอนุมัติ</button></div>',
    );

    function syncVis(steps) {
      body.querySelector('#m-wf-s1-wrap').hidden = steps === 0;
      body.querySelector('#m-wf-s2-wrap').hidden = steps !== 2;
    }

    var psWf = mountPastelSelect(body.querySelector('#m-ps-wf'), {
      id: 'm-wf-steps',
      labelId: 'm-lbl-wf',
      value: String(unit.wf_steps || 0),
      options: [
        { value: '0', label: '0 · ปิดการอนุมัติ (นับคะแนนทันที)' },
        { value: '1', label: '1 · อนุมัติ 1 ขั้น' },
        { value: '2', label: '2 · อนุมัติ 2 ขั้น (ห้ามซ้ำคน)' },
      ],
      onChange: function (v) {
        syncVis(Number(v));
      },
    });
    syncVis(Number(unit.wf_steps || 0));
    var up1 = mountUserPicker(body.querySelector('#m-wf-s1'), {
      labelId: 'm-lbl-wf-s1',
      value: unit.wf_step1 || [],
      emptyText: 'ยังไม่ได้เลือก (ใช้ AP ประจำโซน)',
    });
    var up2 = mountUserPicker(body.querySelector('#m-wf-s2'), { labelId: 'm-lbl-wf-s2', value: unit.wf_step2 || [] });

    body.querySelector('#m-wf-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-wf-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        var steps = Number(psWf.getValue());
        var v1 = up1.getValue();
        var v2 = up2.getValue();
        var s1 = v1.length ? v1 : null;
        var s2 = v2.length ? v2 : null;
        await Api.callApi('unit.setWorkflow', {
          code: unit.code,
          wf_steps: steps,
          wf_step1: steps === 0 ? null : s1,
          wf_step2: steps === 2 ? s2 : null,
        });
        closeModal();
        showToast('บันทึกขั้นอนุมัติเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openZoneModal(zone) {
    var body = openModal(
      zone ? 'แก้ไขชื่อโซน' : 'เพิ่มโซนใหม่',
      '',
      '<div class="wl-field"><label class="wl-label" for="m-z-name">ชื่อโซน</label>' +
        '<input id="m-z-name" class="wl-input" value="' +
        F.escapeHtml(zone ? zone.name : '') +
        '" placeholder="เช่น โซนกรุงเทพฯ ตะวันตก" /></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-z-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-z-save">บันทึก</button></div>',
    );
    body.querySelector('#m-z-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-z-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        await Api.callApi('zone.upsert', {
          zone: zone ? { id: zone.id, name: body.querySelector('#m-z-name').value.trim() } : { name: body.querySelector('#m-z-name').value.trim() },
        });
        closeModal();
        showToast('บันทึกข้อมูลโซนเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openZoneApproversModal(zone) {
    var body = openModal(
      'กำหนดผู้อนุมัติโซน: ' + zone.name,
      'เลือกจากรายชื่อผู้ใช้ Job Tracker',
      '<div class="wl-field"><span class="wl-label" id="m-lbl-za">ผู้อนุมัติประจำโซน (AP)</span><div id="m-za-users"></div></div>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-za-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-za-save">บันทึก</button></div>',
    );
    var upZ = mountUserPicker(body.querySelector('#m-za-users'), { labelId: 'm-lbl-za', value: zone.approvers || [] });
    body.querySelector('#m-za-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-za-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        var list = upZ.getValue();
        await Api.callApi('zone.setApprovers', { zone_id: zone.id, usernames: list });
        closeModal();
        showToast('บันทึกรายชื่อผู้อนุมัติโซนเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  function openRuleModal(rule) {
    var body = openModal(
      rule ? 'แก้ไขกฎ ' + rule.code : 'เพิ่ม / แก้ไขกฎการหักคะแนน',
      'ปีคะแนน ' + (state.scoreYear + 543) + ' (ค.ศ. ' + state.scoreYear + ')',
      '<div class="wl-form-row-2">' +
        '<div class="wl-field"><label class="wl-label" for="m-r-code">รหัสกฎ</label>' +
        '<input id="m-r-code" class="wl-input tabular" value="' +
        F.escapeHtml(rule ? rule.code : '') +
        '"' +
        (rule ? ' disabled' : '') +
        ' placeholder="เช่น R10" /></div>' +
        '<div class="wl-field"><label class="wl-label" for="m-r-pts">คะแนน</label>' +
        '<input id="m-r-pts" class="wl-input tabular" type="number" min="0" value="' +
        F.escapeHtml(rule ? rule.points : 5) +
        '" /></div>' +
        '</div>' +
        '<div class="wl-field"><label class="wl-label" for="m-r-text">ข้อความระเบียบ</label>' +
        '<textarea id="m-r-text" class="wl-textarea">' +
        F.escapeHtml(rule ? rule.text : '') +
        '</textarea></div>' +
        '<label class="wl-check-card"><input type="checkbox" id="m-r-perday"' +
        (rule && rule.per_day ? ' checked' : '') +
        ' /><span>คิดคะแนนต่อวัน (per_day)</span></label>' +
        '<div style="display:flex; justify-content:flex-end; gap:8px;">' +
        '<button type="button" class="wl-btn wl-btn-secondary" id="m-r-cancel">ยกเลิก</button>' +
        '<button type="button" class="wl-btn wl-btn-primary" id="m-r-save">บันทึกกฎ</button></div>',
    );
    body.querySelector('#m-r-cancel').addEventListener('click', closeModal);
    body.querySelector('#m-r-save').addEventListener('click', async function () {
      var btn = this;
      setBtnBusy(btn, true, 'กำลังบันทึก...');
      try {
        await Api.callApi('rule.upsert', {
          rule: {
            year: state.scoreYear,
            code: body.querySelector('#m-r-code').value.trim().toUpperCase(),
            points: Number(body.querySelector('#m-r-pts').value || 0),
            text: body.querySelector('#m-r-text').value.trim(),
            per_day: body.querySelector('#m-r-perday').checked,
          },
        });
        delete state.rulesByYear[state.scoreYear];
        closeModal();
        showToast('บันทึกกฎการหักคะแนนเรียบร้อย');
        renderAdminTabPanel();
      } catch (err) {
        showToast(err.message || 'บันทึกไม่สำเร็จ');
      } finally {
        setBtnBusy(btn, false);
      }
    });
  }

  // ---------------------------------------------------------------------------
  // Global Event Wiring
  // ---------------------------------------------------------------------------
  function bindEvents() {
    // 4 Pastel Theme Swatches
    var swatches = document.querySelectorAll('[data-set-theme]');
    for (var i = 0; i < swatches.length; i++) {
      swatches[i].addEventListener('click', function () {
        var t = this.getAttribute('data-set-theme');
        if (Theme.setTheme(t, { triggerEl: this })) {
          showToast('เปลี่ยนธีม: ' + (Theme.THEME_LABELS[t] || t));
        }
      });
    }

    // Navigation buttons (sidebar, desktop tabs, mobile dock, quick jump buttons)
    document.addEventListener('click', function (ev) {
      var navBtn = ev.target.closest('[data-nav]');
      if (navBtn) {
        switchScreen(navBtn.getAttribute('data-nav'));
        return;
      }
      var jumpBtn = ev.target.closest('[data-jump]');
      if (jumpBtn) {
        switchScreen(jumpBtn.getAttribute('data-jump'));
        return;
      }
      var jumpUnit = ev.target.closest('[data-jump-unit]');
      if (jumpUnit) {
        state.activeUnit = jumpUnit.getAttribute('data-jump-unit');
        state.rec.unitCode = state.activeUnit;
        updateHeaderMeta();
        mountScopePickers();
        switchScreen('branch');
        if (state.chat.open && state.chat.view === 'list') loadBranchThreads();
        return;
      }
      var resignStaff = ev.target.closest('[data-resign-staff]');
      if (resignStaff) {
        openResignModal(resignStaff.getAttribute('data-resign-staff'));
        return;
      }
      var openStaff = ev.target.closest('[data-open-staff]');
      if (openStaff) {
        openStaffDrawer(openStaff.getAttribute('data-open-staff'));
        return;
      }
      var upSigned = ev.target.closest('[data-upload-signed]');
      if (upSigned) {
        state.pendingSignedStepId = Number(upSigned.getAttribute('data-upload-signed'));
        $('hidden-file-signed').value = '';
        $('hidden-file-signed').click();
        return;
      }
      var rmFile = ev.target.closest('[data-rm-file]');
      if (rmFile) {
        state.rec.files.splice(Number(rmFile.getAttribute('data-rm-file')), 1);
        renderRecordFileList();
        return;
      }
      var viewFiles = ev.target.closest('[data-view-files]');
      if (viewFiles) {
        var parts = viewFiles.getAttribute('data-view-files').split(':');
        openEvidenceModal(parts[0], parts[1]);
        return;
      }
      var openFileBtn = ev.target.closest('[data-open-file-id]');
      if (openFileBtn) {
        openSignedFileUrl(openFileBtn.getAttribute('data-open-file-id'), openFileBtn);
        return;
      }
      var apprOne = ev.target.closest('[data-appr-one]');
      if (apprOne) {
        approveDeductionIds([Number(apprOne.getAttribute('data-appr-one'))], apprOne);
        return;
      }
      var sbOne = ev.target.closest('[data-sendback-one]');
      if (sbOne) {
        openSendBackModal(Number(sbOne.getAttribute('data-sendback-one')));
        return;
      }
      var resubBtn = ev.target.closest('[data-resubmit-ded]');
      if (resubBtn) {
        var did = Number(resubBtn.getAttribute('data-resubmit-ded'));
        var sc = $('drawer-body').dataset.salaryCode;
        setBtnBusy(resubBtn, true, 'กำลังส่งใหม่...');
        Api.callApi('ded.act', { id: did, kind: 'RESUBMIT' })
          .then(function () {
            showToast('ส่งอนุมัติใหม่เรียบร้อย');
            return Promise.all([refreshBranchDashboard(), openStaffDrawer(sc)]);
          })
          .catch(function (err) {
            showToast(err.message);
            setBtnBusy(resubBtn, false);
          });
        return;
      }
      var editRec = ev.target.closest('[data-edit-rec]');
      if (editRec) {
        var eParts = editRec.getAttribute('data-edit-rec').split(':');
        var itemEl = editRec.closest('.wl-history-item');
        var rawJson = itemEl.getAttribute(eParts[0] === 'DEDUCTION' ? 'data-ded-json' : 'data-evt-json');
        openOtpRecordModal('edit', eParts[0], JSON.parse(rawJson), editRec.getAttribute('data-needs-otp') === '1');
        return;
      }
      var voidRec = ev.target.closest('[data-void-rec]');
      if (voidRec) {
        var vParts = voidRec.getAttribute('data-void-rec').split(':');
        var vItem = voidRec.closest('.wl-history-item');
        var vJson = vItem.getAttribute(vParts[0] === 'DEDUCTION' ? 'data-ded-json' : 'data-evt-json');
        openOtpRecordModal('void', vParts[0], JSON.parse(vJson), voidRec.getAttribute('data-needs-otp') === '1');
        return;
      }
      var openLet = ev.target.closest('[data-open-letter]');
      if (openLet) {
        openLetterModal(Number(openLet.getAttribute('data-open-letter')));
        return;
      }
      var disStep = ev.target.closest('[data-dismiss-step]');
      if (disStep) {
        openDismissOrVoidStepModal(Number(disStep.getAttribute('data-dismiss-step')), false);
        return;
      }
      var noSign = ev.target.closest('[data-nosign-step]');
      if (noSign) {
        markLetterNoSignature(Number(noSign.getAttribute('data-nosign-step')), noSign);
        return;
      }
      var voidLet = ev.target.closest('[data-void-letter]');
      if (voidLet) {
        openDismissOrVoidStepModal(Number(voidLet.getAttribute('data-void-letter')), true);
        return;
      }
      var empEdit = ev.target.closest('[data-emp-edit]');
      if (empEdit) {
        var ee = state.rosterAll.find(function (x) { return x.salary_code === empEdit.getAttribute('data-emp-edit'); });
        if (ee) openEmpUpsertModal(ee);
        return;
      }
      var empMove = ev.target.closest('[data-emp-move]');
      if (empMove) {
        var em = state.rosterAll.find(function (x) { return x.salary_code === empMove.getAttribute('data-emp-move'); });
        if (em) openEmpMoveModal(em);
        return;
      }
      var empType = ev.target.closest('[data-emp-type]');
      if (empType) {
        var et = state.rosterAll.find(function (x) { return x.salary_code === empType.getAttribute('data-emp-type'); });
        if (et) openEmpTypeModal(et);
        return;
      }
      var unitEdit = ev.target.closest('[data-unit-edit]');
      if (unitEdit) {
        var ue = findUnit(unitEdit.getAttribute('data-unit-edit'));
        if (ue) openUnitModal(ue);
        return;
      }
      var unitWf = ev.target.closest('[data-unit-wf]');
      if (unitWf) {
        var uw = findUnit(unitWf.getAttribute('data-unit-wf'));
        if (uw) openWorkflowModal(uw);
        return;
      }
      var zoneEdit = ev.target.closest('[data-zone-edit]');
      if (zoneEdit) {
        var ze = state.zones.find(function (z) { return Number(z.id) === Number(zoneEdit.getAttribute('data-zone-edit')); });
        if (ze) openZoneModal(ze);
        return;
      }
      var zoneAp = ev.target.closest('[data-zone-ap]');
      if (zoneAp) {
        var za = state.zones.find(function (z) { return Number(z.id) === Number(zoneAp.getAttribute('data-zone-ap')); });
        if (za) openZoneApproversModal(za);
        return;
      }
      var ruleEdit = ev.target.closest('[data-rule-edit]');
      if (ruleEdit) {
        var re = (state.rulesByYear[state.scoreYear] || []).find(function (r) {
          return r.code === ruleEdit.getAttribute('data-rule-edit');
        });
        if (re) openRuleModal(re);
        return;
      }
      var admMsgOpen = ev.target.closest('[data-adm-msg-open]');
      if (admMsgOpen) {
        openAdminMsgModal(Number(admMsgOpen.getAttribute('data-adm-msg-open')));
      }
    });

    // Staff filter pills
    $('branch-filter-pills').addEventListener('click', function (ev) {
      var btn = ev.target.closest('[data-staff-filter]');
      if (!btn) return;
      state.staffFilter = btn.getAttribute('data-staff-filter');
      var all = this.querySelectorAll('[data-staff-filter]');
      for (var k = 0; k < all.length; k++) {
        all[k].setAttribute('aria-pressed', all[k] === btn ? 'true' : 'false');
      }
      renderBranchDashboard();
    });

    // Approval step filter pills & bulk checkboxes
    $('appr-filter-pills').addEventListener('click', function (ev) {
      var btn = ev.target.closest('[data-appr-filter]');
      if (!btn) return;
      state.apprFilter = btn.getAttribute('data-appr-filter');
      var all = this.querySelectorAll('[data-appr-filter]');
      for (var k = 0; k < all.length; k++) {
        all[k].setAttribute('aria-pressed', all[k] === btn ? 'true' : 'false');
      }
      state.selectedApprIds.clear();
      renderApprovalScreen();
    });

    $('appr-queue-card').addEventListener('change', function (ev) {
      if (ev.target.id === 'chk-appr-all') {
        var boxes = this.querySelectorAll('.wl-appr-chk:not(:disabled)');
        state.selectedApprIds.clear();
        for (var k = 0; k < boxes.length; k++) {
          boxes[k].checked = ev.target.checked;
          if (ev.target.checked) state.selectedApprIds.add(Number(boxes[k].value));
        }
        updateBulkBar();
        return;
      }
      if (ev.target.classList.contains('wl-appr-chk')) {
        var id = Number(ev.target.value);
        if (ev.target.checked) state.selectedApprIds.add(id);
        else state.selectedApprIds.delete(id);
        updateBulkBar();
      }
    });

    $('btn-bulk-clear').addEventListener('click', function () {
      state.selectedApprIds.clear();
      renderApprovalScreen();
    });
    $('btn-bulk-approve').addEventListener('click', function () {
      approveDeductionIds(Array.from(state.selectedApprIds), this);
    });

    // Admin sub-tabs
    $('admin-subtabs').addEventListener('click', function (ev) {
      var btn = ev.target.closest('[data-adm-tab]');
      if (!btn) return;
      state.adminTab = btn.getAttribute('data-adm-tab');
      renderAdminScreen();
    });

    // Record form interactions
    var modeBtns = document.querySelectorAll('[data-rec-mode]');
    for (var m = 0; m < modeBtns.length; m++) {
      modeBtns[m].addEventListener('click', function () {
        state.rec.mode = this.getAttribute('data-rec-mode');
        var yr = F.isValidIsoDate($('inp-rec-date').value) ? F.scoreYear($('inp-rec-date').value) : state.scoreYear;
        var rules = state.rulesByYear[yr] || [];
        updateRecordModeVisibility(rules);
        updateRecordImpact(rules, findUnit(state.rec.unitCode));
      });
    }
    $('chk-rec-also').addEventListener('change', function () {
      var yr = F.isValidIsoDate($('inp-rec-date').value) ? F.scoreYear($('inp-rec-date').value) : state.scoreYear;
      var rules = state.rulesByYear[yr] || [];
      updateRecordModeVisibility(rules);
      updateRecordImpact(rules, findUnit(state.rec.unitCode));
    });
    $('inp-rec-days').addEventListener('input', function () {
      var yr = F.isValidIsoDate($('inp-rec-date').value) ? F.scoreYear($('inp-rec-date').value) : state.scoreYear;
      updateRecordImpact(state.rulesByYear[yr] || [], findUnit(state.rec.unitCode));
    });
    $('inp-rec-date').addEventListener('change', function () {
      loadRecordContext().catch(function (e) {
        showToast(e.message);
      });
    });
    $('record-form').addEventListener('submit', handleRecordSubmit);

    // Upload Bottom Sheet
    $('btn-rec-upload').addEventListener('click', openUploadSheet);
    $('btn-close-upload-sheet').addEventListener('click', closeUploadSheet);
    $('upload-sheet-overlay').addEventListener('click', function (ev) {
      if (ev.target === this) closeUploadSheet();
    });
    $('btn-pick-camera').addEventListener('click', function () {
      closeUploadSheet();
      $('hidden-file-camera').value = '';
      $('hidden-file-camera').click();
    });
    $('btn-pick-library').addEventListener('click', function () {
      closeUploadSheet();
      $('hidden-file-library').value = '';
      $('hidden-file-library').click();
    });
    $('hidden-file-camera').addEventListener('change', function () {
      if (this.files && this.files.length) addRecordFiles(this.files);
    });
    $('hidden-file-library').addEventListener('change', function () {
      if (this.files && this.files.length) addRecordFiles(this.files);
    });

    // Signed letter upload input
    $('hidden-file-signed').addEventListener('change', async function () {
      var file = this.files && this.files[0];
      var stepId = state.pendingSignedStepId;
      state.pendingSignedStepId = null;
      if (!file || !stepId) return;
      showToast('กำลังอัปโหลดภาพฉบับเซ็นรับทราบ...');
      try {
        var uploaded = await Api.uploadFile('LETTER_SIGNED', stepId, file);
        await Api.callApi('letter.uploadSigned', { step_id: stepId, file_id: uploaded.id });
        showToast('อัปโหลดใบเตือนฉบับลงชื่อเรียบร้อย');
        await refreshBranchDashboard();
      } catch (err) {
        showToast(err.message || 'อัปโหลดไม่สำเร็จ');
      }
    });

    // Weekly checklist buttons
    $('btn-wk-refresh').addEventListener('click', refreshWeeklyMessage);
    $('inp-wk-from').addEventListener('change', refreshWeeklyMessage);
    $('inp-wk-to').addEventListener('change', refreshWeeklyMessage);
    $('btn-wk-copy').addEventListener('click', function () {
      handleCopyWeekly(this);
    });
    $('btn-wk-nothing').addEventListener('click', function () {
      handleSubmitNothing(this);
    });

    // Export button & refresh button
    ['from', 'to'].forEach(function (k) {
      $('inp-rp-' + k).addEventListener('change', function () {
        state.report.filter[k] = this.value;
        renderReport();
      });
    });
    $('btn-rp-export').addEventListener('click', handleExportReport);
    $('btn-export-score').addEventListener('click', handleExportScore);
    $('btn-export-year').addEventListener('click', function () {
      handleExportYear(this);
    });
    $('btn-refresh-all').addEventListener('click', function () {
      switchScreen(state.screen);
    });

    // Drawer & Modal close controls + Branch Chat + Escape key
    $('btn-close-drawer').addEventListener('click', closeDrawer);
    $('staff-drawer-overlay').addEventListener('click', function (ev) {
      if (ev.target === this) closeDrawer();
    });
    $('btn-close-modal').addEventListener('click', closeModal);
    $('modal-overlay').addEventListener('click', function (ev) {
      if (ev.target === this) closeModal();
    });
    $('wl-chat-fab').addEventListener('click', toggleChatPanel);
    $('btn-chat-close').addEventListener('click', closeChatPanel);
    $('btn-chat-back').addEventListener('click', function () {
      loadBranchThreads();
    });
    document.addEventListener('keydown', function (ev) {
      if (ev.key === 'Escape') {
        closeAllSelects(null);
        closeUploadSheet();
        closeModal();
        closeDrawer();
        closeChatPanel();
      }
    });

    // Re-render responsive views when crossing 1024px breakpoint
    if (desktopMql && typeof desktopMql.addEventListener === 'function') {
      desktopMql.addEventListener('change', function () {
        if (state.screen === 'branch') renderBranchDashboard();
      });
    }

    // Gate API base save button
    $('btn-save-api-base').addEventListener('click', function () {
      var val = $('inp-api-base').value.trim();
      if (!val) {
        showToast('กรุณากรอก URL ของ Edge Functions');
        return;
      }
      Api.setApiBase(val);
      boot();
    });
  }

  // ---------------------------------------------------------------------------
  // Application Bootstrap
  // ---------------------------------------------------------------------------
  async function boot() {
    var qs = new URLSearchParams(window.location.search);
    Theme.initTheme({ queryTheme: qs.get('theme') });

    $('wl-gate').hidden = false;
    $('wl-app').hidden = true;
    $('wl-mobile-dock').hidden = true;
    $('wl-chat-fab').hidden = true;
    $('wl-chat-panel').hidden = true;
    $('gate-message').className = 'wl-notice';
    $('gate-message').textContent = 'กำลังตรวจสอบสิทธิ์จาก Job Tracker...';

    try {
      var sess = await Api.initSession();
      if (!sess.ok) {
        $('gate-message').className = 'wl-notice wl-notice-warning';
        $('gate-message').textContent = sess.message || 'กรุณาเข้าใช้งานผ่าน Job Tracker';
        $('gate-config-wrap').hidden = sess.reason !== 'NO_API_BASE';
        return;
      }

      state.viewer = sess.viewer;
      state.shell = resolveShell(state.viewer);
      document.documentElement.setAttribute('data-shell', state.shell);

      var showAppr = canAccessApproval(state.viewer);
      var showAdmin = canAccessAdmin(state.viewer);
      $('side-ops-group').hidden = !showAppr && !showAdmin;
      $('side-nav-approval').hidden = !showAppr;
      $('side-nav-report').hidden = !showAppr;
      $('tab-nav-approval').hidden = !showAppr;
      $('dock-nav-approval').hidden = !showAppr;
      $('side-nav-admin').hidden = !showAdmin;
      $('tab-nav-admin').hidden = !showAdmin;
      $('dock-nav-admin').hidden = !showAdmin;

      // Default form dates
      $('inp-rec-date').value = state.todayIso;
      $('inp-rec-date').max = state.todayIso;
      var defWk = F.defaultWeek(state.todayIso);
      state.weekly.from = defWk.from;
      state.weekly.to = defWk.to;
      $('inp-wk-from').value = defWk.from;
      $('inp-wk-to').value = defWk.to;

      await refreshUnits();
      updateHeaderMeta();
      mountScopePickers();

      $('wl-gate').hidden = true;
      $('wl-app').hidden = false;
      $('wl-mobile-dock').hidden = false;
      $('wl-chat-fab').hidden = showAdmin;
      $('wl-chat-panel').hidden = true;

      // Load initial badges in background for approvers / admin + unread chat count
      if (showAppr) refreshZoneDashboard().catch(function () {});
      if (showAdmin) refreshAdminData().catch(function () {});
      refreshMsgUnread().catch(function () {});
      startMsgUnreadPolling();

      var startScreen = qs.get('screen') || 'branch';
      await switchScreen(startScreen);

      // ?ack= / ?msg= from a LINE card, once: a reload must not open it again
      var ackId = Number(qs.get('ack'));
      var msgId = Number(qs.get('msg'));
      if (ackId > 0 || msgId > 0) {
        var clean = new URL(window.location.href);
        clean.searchParams.delete('ack');
        clean.searchParams.delete('msg');
        window.history.replaceState(null, '', clean.pathname + clean.search + clean.hash);
      }
      if (ackId > 0) {
        openAckModal(ackId);
      } else if (msgId > 0 && showAdmin) {
        state.adminTab = 'messages';
        await switchScreen('admin');
        openAdminMsgModal(msgId);
      }
    } catch (err) {
      $('gate-message').className = 'wl-notice wl-notice-danger';
      $('gate-message').textContent = (err && err.message) || 'ไม่สามารถตรวจสอบสิทธิ์ได้ กรุณาเข้าผ่าน Job Tracker ใหม่';
      $('gate-config-wrap').hidden = !Api.getApiBase() ? false : true;
    }
  }

  bindEvents();
  boot();
})();
