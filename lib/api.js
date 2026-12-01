// Single network gateway for Warning Letter web app.
// Every fetch() call in web/ lives here: wl-session exchange/resume, wl-api actions, and signed Storage uploads.
// Never hardcodes a Supabase project ref; apiBase comes from runtime config (window.WL_CONFIG, meta tag, ?api=, or storage).

(function (globalScope) {
  'use strict';

  var SESSION_KEY = 'wl.session';
  var VIEWER_KEY = 'wl.viewer';
  var EXP_KEY = 'wl.exp';
  var API_BASE_KEY = 'wl.apiBase';

  var MAX_FILE_BYTES = 10 * 1024 * 1024;
  var ALLOWED_MIMES = [
    'image/jpeg',
    'image/png',
    'image/webp',
    'image/gif',
    'image/heic',
    'image/heif',
    'application/pdf',
  ];

  // Actions that require an op_id UUID for server-side idempotency.
  var MUTATING_ACTIONS = {
    'emp.upsert': true,
    'emp.move': true,
    'emp.setType': true,
    'emp.resign': true,
    'unit.upsert': true,
    'zone.upsert': true,
    'zone.setApprovers': true,
    'unit.setWorkflow': true,
    'rule.upsert': true,
    'ded.create': true,
    'ded.act': true,
    'ded.edit': true,
    'ded.void': true,
    'evt.create': true,
    'evt.edit': true,
    'evt.void': true,
    'file.uploadUrl': true,
    'week.submit': true,
    'export.record': true,
    'otp.request': true,
    'letter.attachPdf': true,
    'letter.uploadSigned': true,
    'letter.dismiss': true,
    'letter.void': true,
    'letter.noSignature': true,
    'msg.create': true,
    'msg.reply': true,
    'msg.close': true,
  };

  function WlApiError(code, message, status) {
    this.name = 'WlApiError';
    this.code = code || 'API_ERROR';
    this.message = message || 'เกิดข้อผิดพลาดในการเชื่อมต่อระบบ';
    this.status = status || 0;
  }
  WlApiError.prototype = Object.create(Error.prototype);
  WlApiError.prototype.constructor = WlApiError;

  function makeUuid() {
    if (globalScope.crypto && typeof globalScope.crypto.randomUUID === 'function') {
      return globalScope.crypto.randomUUID();
    }
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (ch) {
      var r = (Math.random() * 16) | 0;
      var v = ch === 'x' ? r : (r & 0x3) | 0x8;
      return v.toString(16);
    });
  }

  function safeSessionStorage() {
    try {
      return globalScope.sessionStorage || null;
    } catch (_err) {
      return null;
    }
  }

  function safeLocalStorage() {
    try {
      return globalScope.localStorage || null;
    } catch (_err) {
      return null;
    }
  }

  function normalizeBase(url) {
    return String(url || '').trim().replace(/\/+$/, '');
  }

  function getApiBase() {
    var cfg = globalScope.WL_CONFIG || {};
    if (cfg.apiBase) return normalizeBase(cfg.apiBase);

    if (globalScope.location && globalScope.location.search) {
      var qs = new URLSearchParams(globalScope.location.search);
      var qApi = qs.get('api');
      if (qApi) {
        var cleaned = normalizeBase(qApi);
        var ss = safeSessionStorage();
        if (ss && cleaned) {
          try {
            ss.setItem(API_BASE_KEY, cleaned);
          } catch (_err) {
            // ignore
          }
        }
        return cleaned;
      }
    }

    if (globalScope.document && typeof globalScope.document.querySelector === 'function') {
      var meta = globalScope.document.querySelector('meta[name="wl-api-base"]');
      if (meta && meta.getAttribute('content')) {
        return normalizeBase(meta.getAttribute('content'));
      }
    }

    var ss2 = safeSessionStorage();
    if (ss2) {
      try {
        var savedSs = ss2.getItem(API_BASE_KEY);
        if (savedSs) return normalizeBase(savedSs);
      } catch (_err) {
        // ignore
      }
    }

    var ls = safeLocalStorage();
    if (ls) {
      try {
        var savedLs = ls.getItem(API_BASE_KEY);
        if (savedLs) return normalizeBase(savedLs);
      } catch (_err) {
        // ignore
      }
    }

    return '';
  }

  function setApiBase(url) {
    var cleaned = normalizeBase(url);
    var ss = safeSessionStorage();
    if (ss) {
      try {
        ss.setItem(API_BASE_KEY, cleaned);
      } catch (_err) {
        // ignore
      }
    }
    var ls = safeLocalStorage();
    if (ls) {
      try {
        ls.setItem(API_BASE_KEY, cleaned);
      } catch (_err) {
        // ignore
      }
    }
    return cleaned;
  }

  function getSessionState() {
    var ss = safeSessionStorage();
    if (!ss) return { session: null, viewer: null, exp: 0 };
    try {
      var session = ss.getItem(SESSION_KEY) || null;
      var viewerRaw = ss.getItem(VIEWER_KEY);
      var exp = Number(ss.getItem(EXP_KEY) || 0);
      var viewer = viewerRaw ? JSON.parse(viewerRaw) : null;
      return { session: session, viewer: viewer, exp: exp };
    } catch (_err) {
      return { session: null, viewer: null, exp: 0 };
    }
  }

  function saveSessionState(session, viewer, exp) {
    var ss = safeSessionStorage();
    if (!ss) return;
    try {
      if (session) ss.setItem(SESSION_KEY, session);
      if (viewer) ss.setItem(VIEWER_KEY, JSON.stringify(viewer));
      if (exp) ss.setItem(EXP_KEY, String(exp));
    } catch (_err) {
      // ignore
    }
  }

  function clearSession() {
    var ss = safeSessionStorage();
    if (!ss) return;
    try {
      ss.removeItem(SESSION_KEY);
      ss.removeItem(VIEWER_KEY);
      ss.removeItem(EXP_KEY);
    } catch (_err) {
      // ignore
    }
  }

  function extractLinkToken(loc) {
    var l = loc || globalScope.location;
    if (!l) return '';
    if (l.hash && l.hash.length > 1) {
      var h = l.hash.slice(1);
      var hp = new URLSearchParams(h);
      var ht = hp.get('sso') || hp.get('t') || hp.get('token') || '';
      if (ht) return ht.trim();
    }
    if (l.search && l.search.length > 1) {
      var sp = new URLSearchParams(l.search);
      var st = sp.get('sso') || sp.get('t') || sp.get('token') || '';
      if (st) return st.trim();
    }
    return '';
  }

  function stripTokenFromUrl() {
    if (!globalScope.history || typeof globalScope.history.replaceState !== 'function' || !globalScope.location) {
      return;
    }
    try {
      var url = new URL(globalScope.location.href);
      url.searchParams.delete('t');
      url.searchParams.delete('token');
      url.searchParams.delete('sso'); // Job Tracker ssoUrl_ sends ?sso=
      if (url.hash && /(^|[#&])(sso|t|token)=/.test(url.hash)) {
        url.hash = '';
      }
      globalScope.history.replaceState(null, '', url.pathname + url.search + url.hash);
    } catch (_err) {
      // ignore
    }
  }

  async function postJson(url, body, headers, fetchImpl) {
    var fn = fetchImpl || globalScope.fetch;
    if (typeof fn !== 'function') {
      throw new WlApiError('NO_FETCH', 'ไม่พบฟังก์ชัน fetch ในเบราว์เซอร์นี้', 0);
    }
    var res;
    try {
      res = await fn(url, {
        method: 'POST',
        headers: headers,
        body: JSON.stringify(body || {}),
      });
    } catch (_netErr) {
      throw new WlApiError('NETWORK', 'ไม่สามารถเชื่อมต่อเซิร์ฟเวอร์ได้ กรุณาตรวจสอบอินเทอร์เน็ต', 0);
    }
    var data = null;
    try {
      data = await res.json();
    } catch (_jsonErr) {
      data = null;
    }
    if (!res.ok || !data || data.ok === false) {
      // wl-session / wl-api errors are { error: '<Thai message>', code }
      var code = (data && data.code) || 'HTTP_' + res.status;
      var msg = (data && (data.message || data.error)) || 'เกิดข้อผิดพลาด (' + res.status + ')';
      throw new WlApiError(code, msg, res.status);
    }
    return data;
  }

  /**
   * Initializes session from a Job Tracker signed link (#t= / ?t=) or resumes sessionStorage.
   */
  async function initSession(opts) {
    var options = opts || {};
    var base = normalizeBase(options.apiBase || getApiBase());
    if (!base) {
      return { ok: false, reason: 'NO_API_BASE', message: 'ยังไม่ได้ตั้งค่า URL ของ Edge Functions (apiBase)' };
    }

    var linkToken = options.token !== undefined ? String(options.token || '').trim() : extractLinkToken();
    if (linkToken) {
      stripTokenFromUrl();
      var exchanged = await postJson(
        base + '/wl-session',
        { token: linkToken },
        { 'Content-Type': 'application/json' },
        options.fetchFn,
      );
      saveSessionState(exchanged.session, exchanged.viewer, exchanged.exp);
      return { ok: true, viewer: exchanged.viewer, session: exchanged.session, exp: exchanged.exp };
    }

    var saved = getSessionState();
    if (saved.session) {
      try {
        var resumed = await postJson(
          base + '/wl-session',
          {},
          {
            'Content-Type': 'application/json',
            'x-wl-session': saved.session,
          },
          options.fetchFn,
        );
        saveSessionState(saved.session, resumed.viewer, saved.exp);
        return { ok: true, viewer: resumed.viewer, session: saved.session, exp: saved.exp };
      } catch (err) {
        if (err && err.status === 401) clearSession();
        return { ok: false, reason: (err && err.code) || 'SESSION_EXPIRED', message: err.message };
      }
    }

    return {
      ok: false,
      reason: 'NO_SESSION',
      message: 'กรุณาเข้าใช้งานผ่านเมนู บันทึกคะแนน ในระบบ Job Tracker',
    };
  }

  /**
   * Calls wl-api with `{ action, ...payload }`. Automatically attaches x-wl-session and op_id for mutations.
   */
  async function callApi(action, payload, opts) {
    var options = opts || {};
    var base = normalizeBase(options.apiBase || getApiBase());
    if (!base) {
      throw new WlApiError('NO_API_BASE', 'ยังไม่ได้ตั้งค่า URL ของระบบ', 0);
    }
    var state = getSessionState();
    var sess = options.session || state.session;
    if (!sess) {
      throw new WlApiError('NO_SESSION', 'เซสชันหมดอายุ กรุณาเข้าผ่าน Job Tracker ใหม่อีกครั้ง', 401);
    }

    var body = Object.assign({ action: action }, payload || {});
    var needsOpId =
      MUTATING_ACTIONS[action] ||
      ((action === 'emp.import' || action === 'import.history') && !body.dryRun);
    if (needsOpId && !body.op_id) {
      body.op_id = options.opId || makeUuid();
    }

    try {
      return await postJson(
        base + '/wl-api',
        body,
        {
          'Content-Type': 'application/json',
          'x-wl-session': sess,
        },
        options.fetchFn,
      );
    } catch (err) {
      if (err && err.status === 401) clearSession();
      throw err;
    }
  }

  /**
   * Requests a signed Storage upload URL from wl-api and uploads the Blob/File directly via PUT.
   */
  async function uploadFile(ownerKind, ownerId, file, opts) {
    var options = opts || {};
    if (!file) throw new WlApiError('BAD_REQUEST', 'ไม่พบไฟล์ที่จะอัปโหลด', 400);

    var mime = String(file.type || '').toLowerCase();
    if (!mime && file.name && /\.pdf$/i.test(file.name)) mime = 'application/pdf';
    if (!mime && file.name && /\.jpe?g$/i.test(file.name)) mime = 'image/jpeg';
    if (!mime && file.name && /\.png$/i.test(file.name)) mime = 'image/png';

    if (ALLOWED_MIMES.indexOf(mime) === -1) {
      throw new WlApiError('BAD_FILE_TYPE', 'รองรับเฉพาะไฟล์รูปภาพหรือ PDF เท่านั้น', 400);
    }
    if (!file.size || file.size > MAX_FILE_BYTES) {
      throw new WlApiError('FILE_TOO_LARGE', 'ขนาดไฟล์ต้องไม่เกิน 10 MB', 400);
    }

    var signed = await callApi(
      'file.uploadUrl',
      {
        owner_kind: ownerKind,
        owner_id: Number(ownerId),
        mime: mime,
        size: Number(file.size),
        op_id: options.opId || makeUuid(),
      },
      options,
    );

    var fn = options.fetchFn || globalScope.fetch;
    var putHeaders = { 'Content-Type': mime };
    if (signed.token) putHeaders['x-upsert'] = 'false';

    var putRes = await fn(signed.uploadUrl, {
      method: 'PUT',
      headers: putHeaders,
      body: file,
    });
    if (!putRes.ok) {
      throw new WlApiError('UPLOAD_FAILED', 'อัปโหลดไฟล์ไปยังพื้นที่จัดเก็บไม่สำเร็จ', putRes.status);
    }
    return signed.file;
  }

  async function getFileUrl(fileId, opts) {
    var res = await callApi('file.url', { id: Number(fileId) }, opts);
    return res.url;
  }

  var api = {
    WlApiError: WlApiError,
    MAX_FILE_BYTES: MAX_FILE_BYTES,
    ALLOWED_MIMES: ALLOWED_MIMES,
    makeUuid: makeUuid,
    getApiBase: getApiBase,
    setApiBase: setApiBase,
    getSessionState: getSessionState,
    clearSession: clearSession,
    extractLinkToken: extractLinkToken,
    initSession: initSession,
    callApi: callApi,
    uploadFile: uploadFile,
    getFileUrl: getFileUrl,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (globalScope) {
    globalScope.WlApi = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
