// Warning Letter A4 HTML renderer and client-side PDF builder (Task 7).
// Works both in browser (window.WlLetter) and via ES/Node import for unit tests.
// Matches paper samples in reference/source-png/ (f1, f2, f5, f11, f15).

(function (globalScope) {
  'use strict';

  var LETTER_INTRO =
    'ตามมาตรการควบคุมการทำงานที่บริษัทฯประกาศ ท่านได้กระทำความผิดตามมาตรการควบคุมการทำงาน ดังนี้';

  var LETTER_COOPERATION =
    'ทั้งนี้ทางบริษัท หวังเป็นอย่างยิ่งว่า คงจะได้รับความร่วมมือจากท่าน ในการปรับปรุงตนเองให้ปฏิบัติตามกฎระเบียบของบริษัทฯอย่างเคร่งครัด';

  var LETTER_FOOTER = 'F-MEMO MEMORADUM V.000-11-2024';

  var DEFAULT_ASSETS = {
    headerBandUrl: '../assets/header-band.png',
    signatureDirectorUrl: '../assets/signature-director.png',
  };

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function letterTexts(code) {
    switch (code) {
      case 'IMPROVE':
        return {
          subject: 'แจ้งการปรับปรุงพฤติกรรมพนักงาน',
          enclosure: 'ระเบียบปฏิบัติของพนักงาน',
          closing: function (total) {
            return (
              'รวมคะแนนที่ถูกหัก ทั้งหมด ' +
              total +
              ' คะแนน  บริษัท ไอแคร์ เฮลท์ จำกัด  จึงออกหนังสือแจ้งการปรับปรุงพฤติกรรมพนักงาน\n' +
              LETTER_COOPERATION
            );
          },
        };
      case 'WARN1':
        return {
          subject: 'ใบเตือนครั้งที่ 1',
          enclosure: 'ระเบียบปฏิบัติของพนักงาน',
          closing: function (total) {
            return (
              'รวมคะแนนที่ถูกหัก ทั้งหมด ' +
              total +
              ' คะแนน  บริษัท ไอแคร์ เฮลท์ จำกัด  จึงออกใบเตือนครั้งที่ 1\n' +
              LETTER_COOPERATION
            );
          },
        };
      case 'WARN2':
        return {
          subject: 'ใบเตือนครั้งที่ 2',
          enclosure: 'ระเบียบปฏิบัติของพนักงานหน้าร้าน',
          closing: function (total, extra) {
            var incentiveFrom = extra && extra.incentiveFrom ? String(extra.incentiveFrom).trim() : '';
            var middle = incentiveFrom
              ? 'จึงออกหนังสือใบเตือนครั้งที่ 2 และงดจ่าย Incentive รอบเงินเดือนที่ ' +
                incentiveFrom +
                ' เป็นเวลา 1 เดือน'
              : 'จึงออกหนังสือใบเตือนครั้งที่ 2';
            return (
              'รวมคะแนนที่ถูกหัก ทั้งหมด ' +
              total +
              ' คะแนน  บริษัท ไอแคร์ เฮลท์ จำกัด  ' +
              middle +
              ' หากพนักงานมีการกระทำผิดแบบเดิมซ้ำอีกจะถูกพักงานตามระเบียบต่อไป\n' +
              LETTER_COOPERATION
            );
          },
        };
      case 'SUSPEND':
        return {
          subject: 'แจ้งพักงาน',
          enclosure: 'ระเบียบปฏิบัติของพนักงานหน้าร้าน',
          closing: function (total, extra) {
            var incentiveFrom =
              extra && extra.incentiveFrom && String(extra.incentiveFrom).trim()
                ? String(extra.incentiveFrom).trim()
                : '....................';
            return (
              'รวมคะแนนที่ถูกหัก ทั้งหมด ' +
              total +
              ' คะแนน  บริษัท ไอแคร์ เฮลท์ จำกัด  งดจ่ายค่า Incentive ตั้งแต่เดือน ' +
              incentiveFrom +
              ' และจะมีหนังสือแจ้งพักงานจากทางฝ่ายบุคคล\n' +
              LETTER_COOPERATION
            );
          },
        };
      case 'END_PC':
        return {
          subject: 'แจ้งสิ้นสุดการทำงาน',
          enclosure: 'ระเบียบปฏิบัติของพนักงานหน้าร้าน',
          closing: function (total) {
            return (
              'รวมคะแนนที่ถูกหัก ทั้งหมด ' +
              total +
              ' คะแนน  บริษัท ไอแคร์ เฮลท์ จำกัด  จึงแจ้งสิ้นสุดการทำงาน โดยจะมีหนังสือแจ้งจากทางฝ่ายบุคคลอีกครั้ง'
            );
          },
        };
      default:
        return {
          subject: String(code || ''),
          enclosure: 'ระเบียบปฏิบัติของพนักงาน',
          closing: function () {
            return '';
          },
        };
    }
  }

  function formatReasonText(reason) {
    var r = String(reason == null ? '' : reason).trim();
    if (!r) return 'เนื่องจากไม่ระบุรายละเอียด';
    return r.indexOf('เนื่องจาก') === 0 ? r : 'เนื่องจาก' + r;
  }

  function estimateItemLines(item) {
    var text = formatReasonText(item.reason);
    var parts = text.split(/\r?\n/);
    var lines = 0;
    for (var i = 0; i < parts.length; i++) {
      var len = parts[i].length;
      lines += Math.max(1, Math.ceil(len / 60));
    }
    return Math.max(1, lines);
  }

  // Deterministic A4 page splitter calibrated to the sample letters:
  // - Page 1 has ~21.5 line-units below the intro sentence (fits 17 items alone, or 12 items + closing, or 9 items + closing + signature).
  // - Continuation pages have ~32 line-units below the repeated header band.
  function paginateLetter(d) {
    var items = Array.isArray(d.items) ? d.items : [];
    var spec = letterTexts(d.code);
    var closingText = spec.closing(Number(d.total || 0), d.extra || {});
    var closingLines = closingText
      ? closingText.split('\n').reduce(function (sum, p) {
          return sum + Math.max(1, Math.ceil(p.length / 72)) + 0.5;
        }, 1.5)
      : 0;
    var sigLines = 7.5;

    var PAGE1_CAP = 21.5;
    var CONT_CAP = 32;

    var pages = [];
    var cur = { isFirst: true, items: [], showClosing: false, showSignatures: false };
    var used = 0;
    var cap = PAGE1_CAP;

    for (var i = 0; i < items.length; i++) {
      var need = estimateItemLines(items[i]);
      if (cur.items.length > 0 && used + need > cap) {
        pages.push(cur);
        cur = { isFirst: false, items: [], showClosing: false, showSignatures: false };
        used = 0;
        cap = CONT_CAP;
      }
      cur.items.push(items[i]);
      used += need;
    }

    // Place closing block (keep closing with signatures on the next page if it would crowd the bottom margin)
    if (closingLines > 0) {
      var fitsBoth = used + closingLines + sigLines <= cap;
      var fitsClosingComfortably = used + closingLines <= cap - 2;
      if (!fitsBoth && !fitsClosingComfortably) {
        pages.push(cur);
        cur = { isFirst: false, items: [], showClosing: false, showSignatures: false };
        used = 0;
        cap = CONT_CAP;
      }
      cur.showClosing = true;
      used += closingLines;
    }

    // Place signature block
    if (used + sigLines > cap) {
      pages.push(cur);
      cur = { isFirst: false, items: [], showClosing: false, showSignatures: false };
      used = 0;
      cap = CONT_CAP;
    }
    cur.showSignatures = true;
    pages.push(cur);

    return pages;
  }

  function renderHeaderBand(headerBandUrl) {
    return (
      '<div class="wl-letter-header-band" data-wl-asset="header">' +
      '<img class="wl-letter-header-img" src="' +
      escapeHtml(headerBandUrl) +
      '" alt="ICARE HEALTH" />' +
      '<div class="wl-letter-header-placeholder" aria-hidden="true"></div>' +
      '</div>'
    );
  }

  function renderItemsHtml(items) {
    if (!items.length) return '';
    var rows = items.map(function (it) {
      var reasonHtml = escapeHtml(formatReasonText(it.reason)).replace(/\r?\n/g, '<br />');
      return (
        '<div class="wl-letter-item">' +
        '<span class="wl-letter-item-no">ครั้งที่ ' +
        escapeHtml(it.n) +
        '</span>' +
        '<span class="wl-letter-item-date">' +
        escapeHtml(it.dateTh) +
        '</span>' +
        '<span class="wl-letter-item-pts">หัก ' +
        escapeHtml(it.points) +
        ' คะแนน</span>' +
        '<span class="wl-letter-item-reason">' +
        reasonHtml +
        '</span>' +
        '</div>'
      );
    });
    return '<div class="wl-letter-items">' + rows.join('') + '</div>';
  }

  function renderClosingHtml(closingText) {
    if (!closingText) return '';
    var paras = closingText.split('\n').map(function (p) {
      return '<p class="wl-letter-closing-p">' + escapeHtml(p) + '</p>';
    });
    return '<div class="wl-letter-closing">' + paras.join('') + '</div>';
  }

  function renderSignaturesHtml(d, signatureDirectorUrl) {
    return (
      '<div class="wl-letter-sigs">' +
      '<div class="wl-sig-col">' +
      '<p class="wl-sig-heading">พนักงานรับทราบ</p>' +
      '<div class="wl-sig-space"></div>' +
      '<p class="wl-sig-line">( ' +
      escapeHtml(d.fullName) +
      ' )</p>' +
      '<p class="wl-sig-line">' +
      escapeHtml(d.position) +
      '</p>' +
      '<p class="wl-sig-line">' +
      escapeHtml(d.branchLine) +
      '</p>' +
      '</div>' +
      '<div class="wl-sig-col">' +
      '<p class="wl-sig-heading">จึงแจ้งมาเพื่อทราบ</p>' +
      // Director signs the printed paper by hand (user, 2026-11-30): blank space, no signature image.
      '<div class="wl-sig-space" aria-hidden="true"></div>' +
      '<p class="wl-sig-line">( นายภณธัท ทองสุกมาก )</p>' +
      '<p class="wl-sig-line">ผู้อำนวยการฝ่ายปฏิบัติการ</p>' +
      '<p class="wl-sig-line">บริษัท ไอแคร์ เฮลท์ จำกัด</p>' +
      '</div>' +
      '</div>'
    );
  }

  /**
   * Renders a complete A4 HTML document string for the given LetterData.
   * Memo number has NO "ที่" prefix and uses 2-digit CE year supplied by DocGen.
   */
  function renderLetter(d, opts) {
    var options = opts || {};
    var headerBandUrl = options.headerBandUrl || DEFAULT_ASSETS.headerBandUrl;
    var signatureDirectorUrl = options.signatureDirectorUrl || DEFAULT_ASSETS.signatureDirectorUrl;
    var spec = letterTexts(d.code);
    var enclosure = d.enclosure || spec.enclosure;
    var closingText = spec.closing(Number(d.total || 0), d.extra || {});
    var recipient = [d.title, d.fullName]
      .map(function (s) {
        return String(s == null ? '' : s).trim();
      })
      .filter(Boolean)
      .join(' ');
    var pages = paginateLetter(d);

    var htmlPages = pages.map(function (pg, idx) {
      var bodyClass = pg.isFirst ? 'wl-letter-body' : 'wl-letter-body wl-letter-body--cont';
      var parts = [];
      if (pg.isFirst) {
        parts.push('<p class="wl-letter-memo">' + escapeHtml(d.memoNo || '') + '</p>');
        parts.push('<p class="wl-letter-date">' + escapeHtml(d.dateTh || '') + '</p>');
        parts.push(
          '<div class="wl-letter-meta">' +
            '<div class="wl-letter-meta-row">' +
            '<span class="wl-letter-meta-label">เรื่อง</span>' +
            '<span>' +
            escapeHtml(spec.subject) +
            '</span>' +
            '</div>' +
            '<div class="wl-letter-meta-row">' +
            '<span class="wl-letter-meta-label">เรียน</span>' +
            '<span>' +
            escapeHtml(recipient) +
            '</span>' +
            '</div>' +
            '<div class="wl-letter-meta-row wl-letter-meta-row--enclosure">' +
            '<span class="wl-letter-meta-label">สิ่งที่ส่งมาด้วย</span>' +
            '<span>' +
            escapeHtml(enclosure) +
            '</span>' +
            '</div>' +
            '</div>',
        );
        parts.push('<p class="wl-letter-intro">' + escapeHtml(LETTER_INTRO) + '</p>');
      }
      if (pg.items.length) {
        parts.push(renderItemsHtml(pg.items));
      }
      if (pg.showClosing) {
        parts.push(renderClosingHtml(closingText));
      }
      if (pg.showSignatures) {
        parts.push(renderSignaturesHtml(d, signatureDirectorUrl));
      }

      return (
        '<section class="wl-a4-page" data-page="' +
        (idx + 1) +
        '">' +
        renderHeaderBand(headerBandUrl) +
        '<div class="' +
        bodyClass +
        '">' +
        parts.join('') +
        '</div>' +
        '<div class="wl-letter-footer">' +
        escapeHtml(LETTER_FOOTER) +
        '</div>' +
        '</section>'
      );
    });

    return '<div class="wl-letter-doc">' + htmlPages.join('') + '</div>';
  }

  /**
   * Binds error fallbacks on asset <img> tags so missing header-band.png or
   * signature-director.png cleanly renders an empty placeholder frame.
   */
  function attachAssetFallbacks(rootEl) {
    if (!rootEl || typeof rootEl.querySelectorAll !== 'function') return;
    var containers = rootEl.querySelectorAll('[data-wl-asset]');
    for (var i = 0; i < containers.length; i++) {
      (function (box) {
        var img = box.querySelector('img');
        if (!img) {
          box.classList.add('is-missing');
          return;
        }
        var markMissing = function () {
          box.classList.add('is-missing');
        };
        img.addEventListener('error', markMissing);
        if (img.complete && img.naturalWidth === 0) {
          markMissing();
        }
      })(containers[i]);
    }
  }

  /**
   * paginateLetter only estimates line counts, so a page can end with lots of empty paper while the
   * signatures sit alone on the next page. Once laid out, pull blocks (and single items) back onto the
   * previous page while they still end above its footer. Safe to call more than once.
   */
  function fitLetterPages(rootEl) {
    if (!rootEl || typeof rootEl.querySelectorAll !== 'function') return;
    var pages = rootEl.querySelectorAll('.wl-a4-page');
    if (pages.length < 2 || !pages[0].offsetHeight) return; // not laid out (hidden): keep the estimate
    var GAP = 8; // px of air above the footer

    function fits(page) {
      var body = page.querySelector('.wl-letter-body');
      var last = body.lastElementChild;
      if (!last) return true;
      var limit = page.querySelector('.wl-letter-footer').getBoundingClientRect().top - GAP;
      return last.getBoundingClientRect().bottom <= limit;
    }

    for (var i = pages.length - 1; i >= 1; i--) {
      var prev = pages[i - 1];
      var prevBody = prev.querySelector('.wl-letter-body');
      var body = pages[i].querySelector('.wl-letter-body');
      while (body.firstElementChild) {
        var block = body.firstElementChild;
        if (block.classList.contains('wl-letter-items')) {
          // items move one by one into the previous page's item list
          var target = prevBody.lastElementChild;
          if (!target || !target.classList.contains('wl-letter-items')) break;
          var moved = false;
          while (block.firstElementChild) {
            var item = block.firstElementChild;
            target.appendChild(item);
            if (!fits(prev)) {
              block.insertBefore(item, block.firstElementChild);
              break;
            }
            moved = true;
          }
          if (block.firstElementChild) break;
          body.removeChild(block);
          if (!moved) break;
          continue;
        }
        prevBody.appendChild(block);
        if (!fits(prev)) {
          body.insertBefore(block, body.firstElementChild);
          break;
        }
      }
      if (!body.firstElementChild) pages[i].parentNode.removeChild(pages[i]);
    }
  }

  function mountLetter(container, data, opts) {
    container.innerHTML = renderLetter(data, opts);
    attachAssetFallbacks(container);
    fitLetterPages(container);
    var fonts = globalScope.document && globalScope.document.fonts;
    if (fonts && fonts.ready) {
      fonts.ready.then(function () {
        fitLetterPages(container);
      });
    }
  }

  /**
   * Rasterizes each .wl-a4-page with html2canvas (scale 2) and builds a multi-page A4 PDF with jsPDF.
   * Requires vendored web/vendor/html2canvas.min.js and web/vendor/jspdf.umd.min.js.
   */
  async function buildLetterPdf(rootEl, opts) {
    var h2c = (opts && opts.html2canvas) || globalScope.html2canvas;
    var jsPDFCtor =
      (opts && opts.jsPDF) ||
      (globalScope.jspdf && globalScope.jspdf.jsPDF) ||
      globalScope.jsPDF;

    if (typeof h2c !== 'function' || typeof jsPDFCtor !== 'function') {
      throw new Error('ยังไม่ได้ติดตั้งไฟล์ vendor สำหรับสร้าง PDF (html2canvas.min.js และ jspdf.umd.min.js)');
    }

    var pages = rootEl.querySelectorAll('.wl-a4-page');
    if (!pages.length) {
      throw new Error('ไม่พบหน้าเอกสารสำหรับสร้าง PDF');
    }

    if (globalScope.document && globalScope.document.fonts && globalScope.document.fonts.ready) {
      await globalScope.document.fonts.ready;
    }
    fitLetterPages(rootEl);
    pages = rootEl.querySelectorAll('.wl-a4-page');

    var pdf = new jsPDFCtor({ orientation: 'portrait', unit: 'mm', format: 'a4' });
    for (var i = 0; i < pages.length; i++) {
      var canvas = await h2c(pages[i], {
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        logging: false,
      });
      var imgData = canvas.toDataURL('image/png');
      if (i > 0) pdf.addPage('a4', 'portrait');
      pdf.addImage(imgData, 'PNG', 0, 0, 210, 297, undefined, 'FAST');
    }

    var blob = pdf.output('blob');
    return { pdf: pdf, blob: blob };
  }

  var api = {
    LETTER_INTRO: LETTER_INTRO,
    LETTER_COOPERATION: LETTER_COOPERATION,
    LETTER_FOOTER: LETTER_FOOTER,
    letterTexts: letterTexts,
    paginateLetter: paginateLetter,
    renderLetter: renderLetter,
    attachAssetFallbacks: attachAssetFallbacks,
    mountLetter: mountLetter,
    buildLetterPdf: buildLetterPdf,
    fitLetterPages: fitLetterPages,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
  if (globalScope) {
    globalScope.WlLetter = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : window);
