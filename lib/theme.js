// Theme manager for the 4 pastel themes defined in docs/design-system/MASTER.md.
// Persists to localStorage['wl.theme']; supports circular View Transitions with reduced-motion fallback.
// Dual-mode: browser global (window.WlTheme) and Node CommonJS (module.exports).

(function (globalScope) {
  'use strict';

  var STORAGE_KEY = 'wl.theme';
  var DEFAULT_THEME = 'cloud-mint';
  var THEMES = ['cloud-mint', 'lavender-mist', 'peach-blossom', 'sky-porcelain'];
  var THEME_LABELS = {
    'cloud-mint': 'มิ้นต์เวชภัณฑ์',
    'lavender-mist': 'ลาเวนเดอร์อ่อน',
    'peach-blossom': 'พีชละมุน',
    'sky-porcelain': 'ฟ้าพอร์ซเลน',
  };

  function isValidTheme(name) {
    return typeof name === 'string' && THEMES.indexOf(name) !== -1;
  }

  function resolveStorage(opts) {
    if (opts && opts.storage !== undefined) return opts.storage;
    try {
      return globalScope && globalScope.localStorage ? globalScope.localStorage : null;
    } catch (_err) {
      return null;
    }
  }

  function resolveDocument(opts) {
    if (opts && opts.doc !== undefined) return opts.doc;
    return globalScope && globalScope.document ? globalScope.document : null;
  }

  function resolveWindow(opts) {
    if (opts && opts.win !== undefined) return opts.win;
    return globalScope && typeof globalScope.matchMedia === 'function' ? globalScope : null;
  }

  function prefersReducedMotion(win) {
    if (!win || typeof win.matchMedia !== 'function') return false;
    try {
      return Boolean(win.matchMedia('(prefers-reduced-motion: reduce)').matches);
    } catch (_err) {
      return false;
    }
  }

  function getSavedTheme(opts) {
    var storage = resolveStorage(opts);
    if (!storage) return DEFAULT_THEME;
    try {
      var val = storage.getItem(STORAGE_KEY);
      return isValidTheme(val) ? val : DEFAULT_THEME;
    } catch (_err) {
      return DEFAULT_THEME;
    }
  }

  function applyThemeDom(doc, name) {
    if (!doc || !doc.documentElement) return;
    doc.documentElement.setAttribute('data-theme', name);
    if (typeof doc.querySelectorAll === 'function') {
      var buttons = doc.querySelectorAll('[data-set-theme]');
      for (var i = 0; i < buttons.length; i++) {
        var btn = buttons[i];
        var isCurrent = btn.getAttribute('data-set-theme') === name;
        btn.setAttribute('aria-pressed', isCurrent ? 'true' : 'false');
      }
    }
  }

  /**
   * Switches active theme if valid, persists to localStorage['wl.theme'], and animates
   * via circular View Transition unless prefers-reduced-motion is active.
   * Unknown theme names are silently ignored (returns false).
   */
  function setTheme(name, opts) {
    if (!isValidTheme(name)) return false;

    var options = opts || {};
    var doc = resolveDocument(options);
    var win = resolveWindow(options);
    var storage = resolveStorage(options);

    if (storage) {
      try {
        storage.setItem(STORAGE_KEY, name);
      } catch (_err) {
        // Ignore storage quota / private mode errors.
      }
    }

    if (!doc || !doc.documentElement) return true;

    var shouldAnimate = options.animate !== false && !prefersReducedMotion(win);
    var root = doc.documentElement;

    if (!shouldAnimate) {
      applyThemeDom(doc, name);
      return true;
    }

    var vw = (win && win.innerWidth) || 1024;
    var vh = (win && win.innerHeight) || 768;
    var x = vw / 2;
    var y = 0;
    if (options.triggerEl && typeof options.triggerEl.getBoundingClientRect === 'function') {
      var rect = options.triggerEl.getBoundingClientRect();
      x = rect.left + rect.width / 2;
      y = rect.top + rect.height / 2;
    }
    var r = Math.hypot(Math.max(x, vw - x), Math.max(y, vh - y));

    if (typeof doc.startViewTransition === 'function') {
      root.style.setProperty('--theme-x', Math.round(x) + 'px');
      root.style.setProperty('--theme-y', Math.round(y) + 'px');
      root.style.setProperty('--theme-r', Math.ceil(r) + 'px');
      root.classList.add('is-theme-switching');
      var vt = doc.startViewTransition(function () {
        applyThemeDom(doc, name);
      });
      if (vt && vt.finished && typeof vt.finished.finally === 'function') {
        vt.finished.finally(function () {
          root.classList.remove('is-theme-switching');
        });
      } else {
        root.classList.remove('is-theme-switching');
      }
      return true;
    }

    // Fallback fade for browsers without View Transitions API
    root.classList.add('wl-theme-fading');
    applyThemeDom(doc, name);
    if (typeof setTimeout === 'function') {
      setTimeout(function () {
        root.classList.remove('wl-theme-fading');
      }, 290);
    }
    return true;
  }

  function initTheme(opts) {
    var options = opts || {};
    var theme = getSavedTheme(options);
    if (options.queryTheme && isValidTheme(options.queryTheme)) {
      theme = options.queryTheme;
    }
    setTheme(theme, {
      doc: options.doc,
      win: options.win,
      storage: options.storage,
      animate: false,
    });
    return theme;
  }

  var api = {
    STORAGE_KEY: STORAGE_KEY,
    DEFAULT_THEME: DEFAULT_THEME,
    THEMES: THEMES,
    THEME_LABELS: THEME_LABELS,
    isValidTheme: isValidTheme,
    getSavedTheme: getSavedTheme,
    setTheme: setTheme,
    initTheme: initTheme,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (globalScope) {
    globalScope.WlTheme = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
