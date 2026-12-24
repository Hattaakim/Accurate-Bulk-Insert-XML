/* global XLSX */
/*
 * AkuratXML — main-thread UI controller.
 * Heavy work (Excel parsing, validation, XML assembly, ZIP packaging) runs in js/worker.js.
 * This file only handles configuration, summaries, limited previews, logs and downloads.
 */
(function () {
  'use strict';

  var Core = window.AccurateCore;

  function $(id) { return document.getElementById(id); }

  var dom = {
    guideBtn: $('guideBtn'), guideDialog: $('guideDialog'), errorDialog: $('errorDialog'),
    toast: $('toast'), srAnnounce: $('srAnnounce'),

    branchCode: $('branchCode'), eximId: $('eximId'), startingId: $('startingId'), maxJv: $('maxJv'),
    resetConfigBtn: $('resetConfigBtn'), branchCodeError: $('branchCodeError'), eximIdError: $('eximIdError'),
    startingIdError: $('startingIdError'), rootPreview: $('rootPreview'),

    uploadCard: $('uploadCard'), dropzone: $('dropzone'), fileInput: $('fileInput'),
    downloadTemplateBtn: $('downloadTemplateBtn'), fileCard: $('fileCard'), fileTypeIcon: $('fileTypeIcon'),
    fileName: $('fileName'), fileMeta: $('fileMeta'), fileStatus: $('fileStatus'),
    replaceFileBtn: $('replaceFileBtn'), removeFileBtn: $('removeFileBtn'),
    fatalAlert: $('fatalAlert'), fatalMessage: $('fatalMessage'), uploadFoot: $('uploadFoot'), loadDemoBtn: $('loadDemoBtn'),

    summaryPill: $('summaryPill'), statRows: $('statRows'), statRowsSub: $('statRowsSub'),
    statJvs: $('statJvs'), statJvsSub: $('statJvsSub'), statDebit: $('statDebit'), statCredit: $('statCredit'),
    summaryEmpty: $('summaryEmpty'), balanceStrip: $('balanceStrip'), balanceStripTitle: $('balanceStripTitle'),
    balanceStripText: $('balanceStripText'), errorBox: $('errorBox'), errorTitle: $('errorTitle'),
    errorDesc: $('errorDesc'), errorPreview: $('errorPreview'), skipInvalid: $('skipInvalid'),
    skipValidCount: $('skipValidCount'), openErrorsBtn: $('openErrorsBtn'), downloadErrorsBtn: $('downloadErrorsBtn'),

    tabData: $('tabData'), tabXml: $('tabXml'), previewData: $('previewData'), previewXml: $('previewXml'),
    previewDataEmpty: $('previewDataEmpty'), previewDataWrap: $('previewDataWrap'), previewDataBody: $('previewDataBody'),
    xmlPreview: $('xmlPreview'), xmlPreviewMeta: $('xmlPreviewMeta'), previewNote: $('previewNote'),

    outputPlanPill: $('outputPlanPill'), exportPlanTitle: $('exportPlanTitle'), exportPlanDesc: $('exportPlanDesc'),
    exportPlanId: $('exportPlanId'), generateBtn: $('generateBtn'), generateBtnLabel: $('generateBtnLabel'),
    cancelBtn: $('cancelBtn'), exportHint: $('exportHint'), progressWrap: $('progressWrap'),
    progressLabel: $('progressLabel'), progressPercent: $('progressPercent'), progressTrack: $('progressTrack'),
    progressFill: $('progressFill'), clearLogBtn: $('clearLogBtn'), logBody: $('logBody'),
    resultBox: $('resultBox'), resultMeta: $('resultMeta'), downloadResultBtn: $('downloadResultBtn'),

    errorDialogPill: $('errorDialogPill'), errorDialogNote: $('errorDialogNote'), errorTableBody: $('errorTableBody'),
    errorPageInfo: $('errorPageInfo'), errorPrevBtn: $('errorPrevBtn'), errorNextBtn: $('errorNextBtn'),
    downloadErrorsDialogBtn: $('downloadErrorsDialogBtn')
  };

  var state = {
    worker: null,
    phase: 'idle', // idle | parsing | ready | generating | done
    busy: false,
    summary: null,
    meta: null,
    errors: [],
    previewRows: [],
    skipInvalid: false,
    previewXml: '',
    previewTab: 'data',
    previewReqId: 0,
    previewTimer: null,
    configValid: true,
    zip: null,
    lastPercent: 0,
    errorPage: 0,
    toastTimer: null
  };

  var MAX_LOG_LINES = 250;
  var ERROR_PAGE_SIZE = 50;

  /* ------------------------------------------------------------------ */
  /* Small utilities                                                     */
  /* ------------------------------------------------------------------ */
  function pad2(n) { return n < 10 ? '0' + n : String(n); }

  function formatBytes(bytes) {
    if (!Number.isFinite(bytes) || bytes < 0) return '0 B';
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1).replace('.', ',') + ' KB';
    if (bytes < 1024 * 1024 * 1024) return (bytes / (1024 * 1024)).toFixed(1).replace('.', ',') + ' MB';
    return (bytes / (1024 * 1024 * 1024)).toFixed(2).replace('.', ',') + ' GB';
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function showToast(message) {
    dom.toast.textContent = message;
    dom.toast.hidden = false;
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(function () { dom.toast.hidden = true; }, 3200);
  }

  function announce(message) {
    dom.srAnnounce.textContent = '';
    setTimeout(function () { dom.srAnnounce.textContent = message; }, 30);
  }

  function triggerDownload(url, filename) {
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    a.remove();
  }

  function nowStamp(date) {
    var d = date || new Date();
    return d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()) + '-' + pad2(d.getHours()) + pad2(d.getMinutes()) + pad2(d.getSeconds());
  }

  /* ------------------------------------------------------------------ */
  /* Console log                                                         */
  /* ------------------------------------------------------------------ */
  function timeLabel() {
    var d = new Date();
    return pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
  }

  function addLog(tag, message, tone) {
    var empty = dom.logBody.querySelector('.log-empty');
    if (empty) empty.remove();
    var line = document.createElement('div');
    line.className = 'log-line';
    line.dataset.tone = tone || 'info';
    var time = document.createElement('span');
    time.className = 'log-time';
    time.textContent = timeLabel();
    var tagEl = document.createElement('span');
    tagEl.className = 'log-tag';
    tagEl.dataset.tone = tone || 'info';
    tagEl.textContent = tag;
    var msgEl = document.createElement('span');
    msgEl.className = 'log-msg';
    msgEl.textContent = message;
    line.appendChild(time);
    line.appendChild(tagEl);
    line.appendChild(msgEl);
    dom.logBody.appendChild(line);
    while (dom.logBody.children.length > MAX_LOG_LINES) dom.logBody.removeChild(dom.logBody.firstElementChild);
    dom.logBody.scrollTop = dom.logBody.scrollHeight;
  }

  function resetLogs(withWelcome) {
    dom.logBody.innerHTML = '';
    if (withWelcome) {
      addLog('SISTEM', 'Aplikasi siap. Semua pemrosesan berjalan lokal di browser.', 'info');
      addLog('SISTEM', 'Unggah file XLSX/CSV atau muat data contoh untuk memulai.', 'info');
    }
  }

  function clearLogView() {
    dom.logBody.innerHTML = '';
    var empty = document.createElement('div');
    empty.className = 'log-empty';
    empty.textContent = 'Log dibersihkan. Proses berikutnya akan tercatat di sini.';
    dom.logBody.appendChild(empty);
  }

  /* ------------------------------------------------------------------ */
  /* Progress                                                            */
  /* ------------------------------------------------------------------ */
  function setProgress(percent, label, mode) {
    var clamped = Math.max(0, Math.min(100, Number(percent) || 0));
    var rounded = Math.round(clamped);
    state.lastPercent = clamped;
    dom.progressFill.style.width = clamped + '%';
    dom.progressPercent.textContent = rounded + '%';
    dom.progressTrack.setAttribute('aria-valuenow', String(rounded));
    dom.progressLabel.textContent = label || 'Siap';
    dom.progressWrap.dataset.state = mode || 'busy';
  }

  function resetProgress(label, mode) {
    setProgress(0, label || 'Siap', mode || 'idle');
  }

  /* ------------------------------------------------------------------ */
  /* Worker plumbing                                                     */
  /* ------------------------------------------------------------------ */
  function createWorker() {
    if (typeof Worker === 'undefined') {
      dom.fatalAlert.hidden = false;
      dom.fatalMessage.textContent = 'Browser ini tidak mendukung Web Worker. Gunakan versi terbaru Chrome, Edge, Firefox, atau Safari.';
      dom.dropzone.classList.add('is-disabled');
      return;
    }
    var worker;
    try {
      worker = new Worker('js/worker.js');
    } catch (error) {
      dom.fatalAlert.hidden = false;
      dom.fatalMessage.textContent = 'Worker tidak dapat dijalankan: ' + (error && error.message ? error.message : String(error));
      return;
    }
    worker.onmessage = handleWorkerMessage;
    worker.onerror = function (event) {
      if (event && typeof event.preventDefault === 'function') event.preventDefault();
      handleWorkerCrash(event && event.message ? event.message : 'Kesalahan tidak diketahui pada worker.');
    };
    state.worker = worker;
  }

  function restartWorker() {
    if (state.worker) {
      try { state.worker.terminate(); } catch (error) { /* ignore */ }
      state.worker = null;
    }
    createWorker();
  }

  function postToWorker(message) {
    if (!state.worker) {
      showToast('Worker belum siap. Muat ulang halaman.');
      return false;
    }
    state.worker.postMessage(message);
    return true;
  }

  function handleWorkerMessage(event) {
    var msg = event.data || {};
    if (msg.type === 'progress') {
      if (msg.log) addLog(msg.log.tag, msg.log.message, msg.log.tone);
      if (typeof msg.percent === 'number') {
        setProgress(msg.percent, msg.label || 'Memproses…', msg.percent >= 100 ? 'done' : 'busy');
      }
    } else if (msg.type === 'parsed') {
      handleParsed(msg);
    } else if (msg.type === 'preview') {
      if (msg.reqId === state.previewReqId) {
        state.previewXml = msg.xml || '';
        renderXmlPreview();
      }
    } else if (msg.type === 'generated') {
      handleGenerated(msg);
    } else if (msg.type === 'cancelled') {
      handleCancelled();
    } else if (msg.type === 'error') {
      handleWorkerError(msg);
    }
  }

  function handleWorkerCrash(message) {
    var phase = state.phase;
    restartWorker();
    if (phase === 'parsing' || phase === 'generating') {
      // The worker state is gone after a crash, so the session must be restarted from the file.
      applyParseFailure('Terjadi kesalahan pada worker: ' + message + ' Muat ulang file untuk melanjutkan.');
    } else {
      showToast('Terjadi kesalahan pada worker. Coba muat ulang halaman.');
    }
  }

  /* ------------------------------------------------------------------ */
  /* Config                                                              */
  /* ------------------------------------------------------------------ */
  function setFieldError(input, errorEl, message) {
    errorEl.hidden = !message;
    errorEl.textContent = message || '';
    input.setAttribute('aria-invalid', message ? 'true' : 'false');
  }

  function validateConfig() {
    var errors = {};
    var branch = dom.branchCode.value.trim();
    if (!branch) errors.branch = 'BranchCode wajib diisi.';
    else if (branch.length > 40) errors.branch = 'Maksimal 40 karakter.';
    else if (!/^[A-Za-z0-9._-]+$/.test(branch)) errors.branch = 'Gunakan huruf, angka, titik, _ atau -.';

    var exim = dom.eximId.value.trim();
    if (!/^\d{1,6}$/.test(exim)) errors.exim = 'Harus angka bulat, maks. 6 digit.';

    var startRaw = dom.startingId.value.trim();
    var start = Number(startRaw);
    if (!startRaw || !/^\d+$/.test(startRaw) || !Number.isSafeInteger(start) || start < 1 || start > 900000000) {
      errors.start = 'Bilangan bulat 1–900.000.000.';
    }

    setFieldError(dom.branchCode, dom.branchCodeError, errors.branch);
    setFieldError(dom.eximId, dom.eximIdError, errors.exim);
    setFieldError(dom.startingId, dom.startingIdError, errors.start);

    state.configValid = Object.keys(errors).length === 0;
    dom.rootPreview.textContent = '<NMEXML EximID="' + (exim || '…') + '" BranchCode="' + (branch || '…') + '" ACCOUNTANTCOPYID="">';
    return state.configValid;
  }

  function readConfig() {
    return {
      branchCode: dom.branchCode.value.trim(),
      eximId: dom.eximId.value.trim(),
      startingId: Number(dom.startingId.value),
      maxJv: Number(dom.maxJv.value),
      skipInvalid: !!state.skipInvalid
    };
  }

  function previewConfig() {
    var branch = dom.branchCode.value.trim();
    if (!/^[A-Za-z0-9._-]{1,40}$/.test(branch)) branch = Core.DEFAULTS.branchCode;
    var exim = dom.eximId.value.trim();
    if (!/^\d{1,6}$/.test(exim)) exim = Core.DEFAULTS.eximId;
    var start = Number(dom.startingId.value);
    if (!Number.isInteger(start) || start < 1 || start > 900000000) start = Core.DEFAULTS.startingId;
    return { branchCode: branch, eximId: exim, startingId: start, maxJv: Number(dom.maxJv.value) || 1000 };
  }

  function schedulePreview() {
    clearTimeout(state.previewTimer);
    if (!state.summary || state.busy || !state.worker) return;
    state.previewTimer = setTimeout(requestPreview, 120);
  }

  function requestPreview() {
    if (!state.summary || !state.worker || state.phase === 'parsing' || state.phase === 'generating') return;
    var reqId = ++state.previewReqId;
    state.worker.postMessage({ type: 'preview', reqId: reqId, config: previewConfig() });
  }

  function onConfigChanged() {
    validateConfig();
    if (state.phase === 'done') invalidateResult();
    updateSummaryStatus();
    updatePlan();
    updateGenerateState();
    updateStepper();
    schedulePreview();
  }

  function resetConfig() {
    dom.branchCode.value = Core.DEFAULTS.branchCode;
    dom.eximId.value = Core.DEFAULTS.eximId;
    dom.startingId.value = String(Core.DEFAULTS.startingId);
    dom.maxJv.value = String(Core.DEFAULTS.maxJv);
    onConfigChanged();
    showToast('Konfigurasi dikembalikan ke nilai default.');
  }

  /* ------------------------------------------------------------------ */
  /* Summary + plan rendering                                            */
  /* ------------------------------------------------------------------ */
  function setMoneyClass(el, text) {
    el.classList.remove('is-medium', 'is-long');
    if (text.length > 23) el.classList.add('is-long');
    else if (text.length > 17) el.classList.add('is-medium');
  }

  function resetSummaryUI() {
    dom.summaryPill.className = 'pill pill--muted';
    dom.summaryPill.textContent = 'Menunggu data';
    dom.statRows.textContent = '—';
    dom.statJvs.textContent = '—';
    dom.statDebit.textContent = '—';
    dom.statCredit.textContent = '—';
    dom.statRowsSub.textContent = 'baris akun non-kosong';
    dom.statJvsSub.textContent = 'grup JV_NUMBER unik';
    [dom.statDebit, dom.statCredit].forEach(function (el) { el.classList.remove('is-medium', 'is-long'); el.removeAttribute('title'); });
    dom.summaryEmpty.hidden = false;
    dom.balanceStrip.hidden = true;
    dom.errorBox.hidden = true;
    dom.errorPreview.innerHTML = '';
    dom.skipInvalid.checked = false;
    state.skipInvalid = false;
    dom.skipInvalid.disabled = true;
    dom.skipValidCount.textContent = '0 JV valid';
  }

  function updateSummaryStatus() {
    var s = state.summary;
    if (!s) return;
    var pill = dom.summaryPill;
    if (s.errorCount === 0) {
      pill.className = 'pill pill--ok';
      pill.textContent = 'Siap diekspor';
    } else if (s.validJvs === 0) {
      pill.className = 'pill pill--danger';
      pill.textContent = 'Tidak ada JV valid';
    } else if (state.skipInvalid) {
      pill.className = 'pill pill--warn';
      pill.textContent = 'Siap · ' + Core.formatInteger(s.validJvs) + ' JV valid';
    } else {
      pill.className = 'pill pill--danger';
      pill.textContent = Core.formatInteger(s.errorCount) + ' error';
    }

    dom.skipValidCount.textContent = Core.formatInteger(s.validJvs) + ' JV valid';
    dom.skipInvalid.disabled = state.busy || s.validJvs === 0;
    if (s.validJvs === 0) {
      dom.skipInvalid.checked = false;
      state.skipInvalid = false;
    }

    if (s.errorCount === 0) {
      dom.balanceStrip.hidden = false;
      dom.balanceStripTitle.textContent = 'Semua JV seimbang';
      dom.balanceStripText.textContent = Core.formatInteger(s.totalJvs) + ' JV · Debit = Kredit = ' + Core.formatMoneyIdr(s.totalDebit);
    } else {
      dom.balanceStrip.hidden = true;
    }
  }

  function renderSummary() {
    var s = state.summary;
    if (!s) {
      resetSummaryUI();
      return;
    }

    dom.summaryEmpty.hidden = true;

    var rowCount = Core.formatInteger(s.totalRows);
    var jvCount = Core.formatInteger(s.totalJvs);
    var validCount = Core.formatInteger(s.validJvs);
    var invalidCount = Core.formatInteger(s.invalidJvs);

    dom.statRows.textContent = rowCount;
    dom.statRowsSub.textContent = s.skippedRows > 0
      ? Core.formatInteger(s.skippedRows) + ' baris kosong dilewati'
      : 'baris akun non-kosong';

    dom.statJvs.textContent = jvCount;
    dom.statJvsSub.textContent = s.errorCount === 0
      ? validCount + ' valid · semua seimbang'
      : validCount + ' valid · ' + invalidCount + ' bermasalah';

    var debitText = Core.formatMoneyIdr(s.totalDebit);
    var creditText = Core.formatMoneyIdr(s.totalCredit);
    dom.statDebit.textContent = debitText;
    dom.statCredit.textContent = creditText;
    setMoneyClass(dom.statDebit, debitText);
    setMoneyClass(dom.statCredit, creditText);
    dom.statDebit.title = debitText;
    dom.statCredit.title = creditText;

    // Error box
    if (s.errorCount > 0) {
      dom.errorBox.hidden = false;
      dom.errorTitle.textContent = Core.formatInteger(s.errorCount) + ' error pada ' + invalidCount + ' JV';
      dom.errorDesc.textContent = s.validJvs === 0
        ? 'Tidak ada JV valid yang dapat diekspor. Perbaiki file lalu unggah ulang.'
        : 'Perbaiki file lalu unggah ulang, atau lewati JV bermasalah untuk tetap mengekspor ' + validCount + ' JV valid.';
      dom.errorPreview.innerHTML = '';
      var previewErrors = state.errors.slice(0, 2);
      previewErrors.forEach(function (err) {
        var li = document.createElement('li');
        var meta = document.createElement('span');
        meta.className = 'err-meta';
        meta.textContent = 'Baris ' + err.row + (err.jv ? ' · ' + err.jv : '');
        li.appendChild(meta);
        li.appendChild(document.createTextNode(' — ' + err.message));
        dom.errorPreview.appendChild(li);
      });
      if (s.errorCount > previewErrors.length) {
        var more = document.createElement('li');
        more.textContent = '+ ' + Core.formatInteger(s.errorCount - previewErrors.length) + ' error lainnya. Buka laporan untuk melihat rinciannya.';
        dom.errorPreview.appendChild(more);
      }
      dom.skipInvalid.checked = state.skipInvalid && s.validJvs > 0;
    } else {
      dom.errorBox.hidden = true;
      dom.errorPreview.innerHTML = '';
      dom.skipInvalid.checked = false;
      state.skipInvalid = false;
    }

    updateSummaryStatus();
  }

  function updatePlan() {
    var s = state.summary;
    var pill = dom.outputPlanPill;
    pill.className = 'pill pill--muted';

    if (!s) {
      pill.textContent = 'Belum ada data';
      dom.exportPlanTitle.textContent = 'Arsip ZIP berisi batch XML';
      dom.exportPlanDesc.textContent = 'Unggah data untuk melihat rencana batch dan penomoran.';
      dom.exportPlanId.hidden = true;
      return;
    }

    var errors = s.errorCount;
    var maxJv = Number(dom.maxJv.value) || 1000;
    if (errors > 0 && !state.skipInvalid) {
      pill.className = 'pill pill--danger';
      pill.textContent = 'Perlu perbaikan';
      dom.exportPlanTitle.textContent = 'Ekspor tertunda';
      dom.exportPlanDesc.textContent = Core.formatInteger(errors) + ' error harus diperbaiki, atau centang opsi lewati JV bermasalah.';
      dom.exportPlanId.hidden = true;
      return;
    }

    var include = s.validJvs;
    if (include === 0) {
      pill.className = 'pill pill--danger';
      pill.textContent = 'Tidak ada JV valid';
      dom.exportPlanTitle.textContent = 'Tidak ada JV yang bisa diekspor';
      dom.exportPlanDesc.textContent = 'Perbaiki error pada file lalu unggah ulang.';
      dom.exportPlanId.hidden = true;
      return;
    }

    var batches = Math.ceil(include / maxJv);
    var width = Math.max(3, String(batches).length);
    var lastBatch = 'batch_' + String(batches).padStart(width, '0') + '.xml';
    var startId = Number(dom.startingId.value);
    var validStart = state.configValid && Number.isInteger(startId) && startId >= 1;
    var skipped = errors > 0 && state.skipInvalid ? s.totalJvs - s.validJvs : 0;

    pill.className = 'pill pill--teal';
    pill.textContent = batches === 1 ? '1 file XML' : Core.formatInteger(batches) + ' file XML';
    dom.exportPlanTitle.textContent = batches === 1
      ? 'batch_001.xml dalam 1 arsip ZIP'
      : 'batch_001.xml – ' + lastBatch + ' dalam 1 arsip ZIP';
    dom.exportPlanDesc.textContent = Core.formatInteger(include) + ' JV · maks. ' + Core.formatInteger(maxJv) + ' JV per file' +
      (validStart ? ' · ID ' + Core.formatInteger(startId) + '–' + Core.formatInteger(startId + include - 1) : '') +
      (skipped > 0 ? ' · ' + Core.formatInteger(skipped) + ' JV dilewati' : '');

    if (validStart) {
      dom.exportPlanId.hidden = false;
      dom.exportPlanId.textContent = include === 1
        ? 'ID ' + Core.formatInteger(startId)
        : 'ID ' + Core.formatInteger(startId) + ' – ' + Core.formatInteger(startId + include - 1);
    } else {
      dom.exportPlanId.hidden = true;
    }
  }

  function updateGenerateState() {
    var s = state.summary;
    var can = false;
    var hint = '';
    var tone = '';

    if (!s) {
      hint = 'Unggah file untuk mengaktifkan tombol ekspor.';
    } else if (!state.configValid) {
      hint = 'Perbaiki konfigurasi yang ditandai sebelum mengekspor.';
      tone = 'warn';
    } else if (state.phase === 'generating') {
      hint = 'Menyusun XML dan mengompresi arsip di background worker…';
    } else if (s.validJvs === 0) {
      hint = 'Tidak ada JV valid. Perbaiki error pada file lalu unggah ulang.';
      tone = 'warn';
    } else if (s.errorCount > 0 && !state.skipInvalid) {
      hint = 'Selesaikan ' + Core.formatInteger(s.errorCount) + ' error, atau centang “Lewati JV bermasalah” untuk mengekspor ' + Core.formatInteger(s.validJvs) + ' JV valid.';
      tone = 'warn';
    } else if (s.errorCount > 0 && state.skipInvalid) {
      can = true;
      hint = 'Siap mengekspor ' + Core.formatInteger(s.validJvs) + ' JV valid; ' + Core.formatInteger(s.totalJvs - s.validJvs) + ' JV bermasalah akan dilewati.';
      tone = 'warn';
    } else {
      can = true;
      var batches = Math.ceil(s.validJvs / (Number(dom.maxJv.value) || 1000));
      hint = 'Siap. ' + Core.formatInteger(s.validJvs) + ' JV valid akan dipecah menjadi ' + Core.formatInteger(batches) + ' file XML dan dikemas ke 1 arsip ZIP.';
      tone = 'ok';
    }

    if (state.phase === 'done' && can) {
      hint = 'Arsip ZIP sudah dibuat dan diunduh otomatis. Gunakan tombol “Unduh ZIP” bila unduhan terblokir.';
      tone = 'ok';
    }

    dom.generateBtn.disabled = state.busy || !can;
    dom.generateBtnLabel.textContent = state.phase === 'done' ? 'Proses Ulang & Unduh ZIP XML' : 'Proses & Unduh ZIP XML';
    dom.exportHint.textContent = hint;
    dom.exportHint.className = 'export-hint' + (tone ? ' is-' + tone : '');
  }

  /* ------------------------------------------------------------------ */
  /* File card / upload state                                            */
  /* ------------------------------------------------------------------ */
  function fileKind(name) {
    if (/\.(csv|tsv|txt)$/i.test(name || '')) return 'CSV';
    if (/\.xlsx$/i.test(name || '')) return 'XLSX';
    if (/\.xlsm$/i.test(name || '')) return 'XLSM';
    if (/\.xls$/i.test(name || '')) return 'XLS';
    return 'XLS';
  }

  function showFilePending(name, size, kind) {
    dom.dropzone.hidden = true;
    dom.fileCard.hidden = false;
    dom.uploadFoot.hidden = true;
    dom.fatalAlert.hidden = true;
    dom.fileTypeIcon.textContent = kind || fileKind(name);
    dom.fileName.textContent = name || 'File';
    dom.fileMeta.textContent = size > 0 ? formatBytes(size) + ' · membaca & memvalidasi…' : 'Menyiapkan data contoh…';
    dom.fileStatus.className = 'pill pill--muted';
    dom.fileStatus.innerHTML = '<span class="spinner" aria-hidden="true"></span>Memproses…';
  }

  function showFileReady() {
    var s = state.summary;
    var src = (s && s.source) || {};
    dom.dropzone.hidden = true;
    dom.fileCard.hidden = false;
    dom.uploadFoot.hidden = true;
    dom.fatalAlert.hidden = true;
    dom.fileTypeIcon.textContent = src.type === 'demo' ? 'DEMO' : fileKind(src.name);
    dom.fileName.textContent = src.type === 'demo' ? 'contoh_jurnal_2026.csv' : (src.name || 'File');
    var parts = [];
    if (src.type === 'demo') {
      parts.push('Data contoh');
    } else {
      if (src.type === 'excel' && src.sheetName) parts.push('Sheet "' + src.sheetName + '"');
      if (src.size > 0) parts.push(formatBytes(src.size));
    }
    parts.push(Core.formatInteger(s.totalRows) + ' baris');
    parts.push(Core.formatInteger(s.totalJvs) + ' JV');
    dom.fileMeta.textContent = parts.join(' · ');

    if (s.errorCount === 0) {
      dom.fileStatus.className = 'pill pill--ok';
      dom.fileStatus.textContent = 'Valid';
    } else if (s.validJvs > 0) {
      dom.fileStatus.className = 'pill pill--warn';
      dom.fileStatus.textContent = Core.formatInteger(s.errorCount) + ' error';
    } else {
      dom.fileStatus.className = 'pill pill--danger';
      dom.fileStatus.textContent = 'Tidak valid';
    }
  }

  function showUploadIdle() {
    dom.dropzone.hidden = false;
    dom.fileCard.hidden = true;
    dom.uploadFoot.hidden = false;
    dom.fileStatus.className = 'pill pill--muted';
    dom.fileStatus.textContent = 'Menunggu file';
    dom.fileInput.value = '';
  }

  function setBusy(busy) {
    state.busy = busy;
    var controls = [dom.branchCode, dom.eximId, dom.startingId, dom.maxJv, dom.resetConfigBtn, dom.skipInvalid,
      dom.downloadTemplateBtn, dom.loadDemoBtn, dom.replaceFileBtn, dom.removeFileBtn, dom.fileInput];
    controls.forEach(function (el) { el.disabled = busy; });
    dom.dropzone.classList.toggle('is-disabled', busy);
    dom.dropzone.setAttribute('aria-disabled', busy ? 'true' : 'false');
    dom.dropzone.tabIndex = busy ? -1 : 0;
    dom.cancelBtn.hidden = !busy;
    dom.cancelBtn.disabled = false;
    dom.cancelBtn.textContent = 'Batalkan';
    if (busy) {
      dom.generateBtn.disabled = true;
    } else {
      updateGenerateState();
    }
  }

  /* ------------------------------------------------------------------ */
  /* Preview rendering                                                   */
  /* ------------------------------------------------------------------ */
  function resetPreviewIdle() {
    state.previewRows = [];
    state.previewXml = '';
    dom.previewDataBody.innerHTML = '';
    dom.previewDataWrap.hidden = true;
    dom.previewDataEmpty.hidden = false;
    renderXmlPreview();
    updatePreviewNote();
  }

  function renderPreviewData() {
    var rows = state.previewRows || [];
    dom.previewDataBody.innerHTML = '';
    if (!rows.length) {
      dom.previewDataEmpty.hidden = false;
      dom.previewDataWrap.hidden = true;
      return;
    }
    dom.previewDataEmpty.hidden = true;
    dom.previewDataWrap.hidden = false;

    var frag = document.createDocumentFragment();
    rows.forEach(function (row) {
      var tr = document.createElement('tr');
      function cell(text, className) {
        var td = document.createElement('td');
        td.textContent = text;
        if (className) td.className = className;
        tr.appendChild(td);
      }
      cell(row.jv, 'mono cell-strong');
      cell(row.date, 'mono');
      cell(row.account, 'mono');
      cell(row.debit ? Core.formatMoneyIdr(row.debit) : '0', 'num mono' + (row.debit ? '' : ' cell-zero'));
      cell(row.credit ? Core.formatMoneyIdr(row.credit) : '0', 'num mono' + (row.credit ? '' : ' cell-zero'));
      cell(row.vendor || '—', 'mono' + (row.vendor ? '' : ' cell-zero'));
      cell(row.currency, 'mono');
      cell(row.rate, 'num mono');
      frag.appendChild(tr);
    });
    dom.previewDataBody.appendChild(frag);
  }

  function highlightTag(tag) {
    if (tag.indexOf('<?') === 0) return '<span class="xml-decl">' + escapeHtml(tag) + '</span>';
    var match = /^<(\/?)([A-Za-z0-9_:-]+)([\s\S]*?)(\/?)>$/.exec(tag);
    if (!match) return '<span class="xml-tag">' + escapeHtml(tag) + '</span>';
    var attrs = match[3];
    var attrHtml = '';
    if (attrs) {
      attrHtml = escapeHtml(attrs).replace(/([A-Za-z0-9_:-]+)=(&quot;[\s\S]*?&quot;)/g, '<span class="xml-attr">$1</span>=<span class="xml-value">$2</span>');
    }
    return '<span class="xml-tag">&lt;' + match[1] + escapeHtml(match[2]) + '</span>' + attrHtml + '<span class="xml-tag">' + match[4] + '&gt;</span>';
  }

  function highlightXml(xml) {
    var out = '';
    var index = 0;
    while (index < xml.length) {
      var lt = xml.indexOf('<', index);
      if (lt < 0) {
        out += '<span class="xml-text">' + escapeHtml(xml.slice(index)) + '</span>';
        break;
      }
      if (lt > index) out += '<span class="xml-text">' + escapeHtml(xml.slice(index, lt)) + '</span>';
      var gt = xml.indexOf('>', lt);
      if (gt < 0) {
        out += '<span class="xml-tag">' + escapeHtml(xml.slice(lt)) + '</span>';
        break;
      }
      out += highlightTag(xml.slice(lt, gt + 1));
      index = gt + 1;
    }
    return out;
  }

  function renderXmlPreview() {
    if (!state.previewXml) {
      dom.xmlPreview.innerHTML = '';
      var span = document.createElement('span');
      span.className = 'code-placeholder';
      span.textContent = state.summary
        ? 'Tidak ada JV valid untuk dipratinjau.'
        : 'Unggah data untuk melihat contoh XML yang akan dihasilkan.';
      dom.xmlPreview.appendChild(span);
      dom.xmlPreviewMeta.textContent = '—';
      updatePreviewNote();
      return;
    }
    var jvCount = (state.previewXml.match(/<JV operation="Add"/g) || []).length;
    dom.xmlPreview.innerHTML = highlightXml(state.previewXml);
    dom.xmlPreviewMeta.textContent = jvCount + ' JV pertama';
    updatePreviewNote();
  }

  function updatePreviewNote() {
    if (!state.previewNote) return;
    var span = dom.previewNote.querySelector('span');
    if (!span) return;
    if (!state.summary) {
      span.textContent = 'Hanya sampel terbatas yang dirender ke halaman. Data lengkap tetap diproses di memori worker.';
    } else if (state.previewTab === 'data') {
      span.textContent = 'Menampilkan ' + state.previewRows.length + ' dari ' + Core.formatInteger(state.summary.totalRows) +
        ' baris pertama. Data lengkap tidak pernah dirender ke DOM.';
    } else {
      span.textContent = 'Contoh ' + ((state.previewXml.match(/<JV operation="Add"/g) || []).length || 0) +
        ' JV valid pertama. File batch final ditulis minified dengan urutan tag yang sama.';
    }
  }

  function setPreviewTab(tabName, focusTab) {
    state.previewTab = tabName === 'xml' ? 'xml' : 'data';
    var isData = state.previewTab === 'data';
    dom.tabData.classList.toggle('is-active', isData);
    dom.tabXml.classList.toggle('is-active', !isData);
    dom.tabData.setAttribute('aria-selected', isData ? 'true' : 'false');
    dom.tabXml.setAttribute('aria-selected', isData ? 'false' : 'true');
    dom.tabData.tabIndex = isData ? 0 : -1;
    dom.tabXml.tabIndex = isData ? -1 : 0;
    dom.previewData.hidden = !isData;
    dom.previewXml.hidden = isData;
    if (focusTab) (isData ? dom.tabData : dom.tabXml).focus();
    updatePreviewNote();
  }

  /* ------------------------------------------------------------------ */
  /* Stepper                                                             */
  /* ------------------------------------------------------------------ */
  function updateStepper() {
    var done = {};
    var active = 1;
    if (state.phase === 'parsing') {
      done = { 1: true }; active = 2;
    } else if (state.phase === 'ready' || state.phase === 'generating') {
      done = { 1: true, 2: true, 3: true }; active = 4;
    } else if (state.phase === 'done') {
      done = { 1: true, 2: true, 3: true, 4: true }; active = 0;
    } else if (!dom.fatalAlert.hidden) {
      done = { 1: true }; active = 2;
    }
    var items = document.querySelectorAll('#stepper .step');
    for (var i = 0; i < items.length; i++) {
      var step = Number(items[i].getAttribute('data-step'));
      items[i].classList.toggle('is-done', !!done[step] && step !== active);
      items[i].classList.toggle('is-active', step === active);
      if (step === active) items[i].setAttribute('aria-current', 'step');
      else items[i].removeAttribute('aria-current');
    }
  }

  /* ------------------------------------------------------------------ */
  /* Session flows                                                       */
  /* ------------------------------------------------------------------ */
  function clearResult() {
    if (state.zip && state.zip.url) {
      try { URL.revokeObjectURL(state.zip.url); } catch (error) { /* ignore */ }
    }
    state.zip = null;
    dom.resultBox.hidden = true;
  }

  function invalidateResult() {
    clearResult();
    if (state.phase === 'done') {
      state.phase = 'ready';
      setProgress(0, 'Siap diproses ulang', 'idle');
    }
  }

  function resetSummaryState() {
    state.summary = null;
    state.meta = null;
    state.errors = [];
    state.previewRows = [];
    state.previewXml = '';
    state.skipInvalid = false;
    state.previewReqId++;
    resetSummaryUI();
    renderPreviewData();
    renderXmlPreview();
    updatePreviewNote();
  }

  function resetSession(opts) {
    opts = opts || {};
    clearTimeout(state.previewTimer);
    clearResult();
    if (state.worker) {
      try { state.worker.postMessage({ type: 'clear' }); } catch (error) { /* ignore */ }
    }
    state.phase = 'idle';
    resetSummaryState();
    showUploadIdle();
    dom.fatalAlert.hidden = true;
    dom.fatalMessage.textContent = '';
    resetProgress('Siap', 'idle');
    setBusy(false);
    updatePlan();
    updateGenerateState();
    updateStepper();
    if (!opts.keepLogs) resetLogs(true);
    if (opts.message) addLog('SESI', opts.message, 'info');
  }

  function removeFile() {
    if (state.busy) return;
    resetSession({ message: 'File dihapus dari sesi. Data di memori worker sudah dibersihkan.' });
    showToast('File dihapus. Sesi siap untuk data baru.');
  }

  function handleFiles(fileList) {
    if (state.busy) return;
    var file = fileList && fileList[0];
    if (!file) return;

    clearTimeout(state.previewTimer);
    clearResult();
    state.summary = null;
    state.errors = [];
    state.previewRows = [];
    state.previewXml = '';
    state.skipInvalid = false;
    dom.skipInvalid.checked = false;
    resetSummaryUI();
    renderPreviewData();
    renderXmlPreview();
    updatePreviewNote();

    state.phase = 'parsing';
    showFilePending(file.name, file.size, fileKind(file.name));
    setBusy(true);
    resetLogs(false);
    resetProgress(0, 'Membaca file…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();
    dom.fileInput.value = '';

    var sent = postToWorker({ type: 'parseFile', file: file });
    if (!sent) {
      applyParseFailure('Worker tidak tersedia.');
    }
  }

  function loadDemo() {
    if (state.busy) return;
    clearTimeout(state.previewTimer);
    clearResult();
    state.summary = null;
    state.errors = [];
    state.previewRows = [];
    state.previewXml = '';
    state.skipInvalid = false;
    dom.skipInvalid.checked = false;
    resetSummaryUI();
    renderPreviewData();
    renderXmlPreview();
    updatePreviewNote();

    state.phase = 'parsing';
    showFilePending('contoh_jurnal_2026.csv', 0, 'DEMO');
    setBusy(true);
    resetLogs(false);
    resetProgress(0, 'Menyiapkan data contoh…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();

    var sent = postToWorker({ type: 'loadDemo' });
    if (!sent) applyParseFailure('Worker tidak tersedia.');
  }

  function handleParsed(msg) {
    clearTimeout(state.previewTimer);
    state.summary = msg.summary;
    state.meta = msg.summary.source || null;
    state.errors = msg.errors || [];
    state.previewRows = msg.previewRows || [];
    state.skipInvalid = false;
    dom.skipInvalid.checked = false;
    state.phase = 'ready';
    state.previewXml = '';
    state.previewReqId++;
    showFileReady();
    setBusy(false);
    renderSummary();
    renderPreviewData();
    renderXmlPreview();
    updatePlan();
    updateGenerateState();
    updateStepper();
    requestPreview();
    if (state.meta && state.meta.type === 'demo') showToast('Data contoh dimuat: 7 JV valid siap diekspor.');
    announce('Validasi selesai. ' + state.summary.validJvs + ' JV valid, ' + state.summary.errorCount + ' error.');
  }

  function applyParseFailure(message) {
    state.phase = 'idle';
    clearResult();
    resetSummaryState();
    showUploadIdle();
    dom.fatalAlert.hidden = false;
    dom.fatalMessage.textContent = message;
    setBusy(false);
    addLog('ERROR', message, 'error');
    setProgress(state.lastPercent, 'Gagal memproses file', 'error');
    updatePlan();
    updateGenerateState();
    updateStepper();
    showToast('File gagal diproses. Periksa pesan error.');
  }

  function applyGenerateFailure(message) {
    state.phase = 'ready';
    clearResult();
    setBusy(false);
    addLog('ERROR', message, 'error');
    setProgress(state.lastPercent, 'Ekspor gagal', 'error');
    updateGenerateState();
    updateStepper();
    showToast('Ekspor gagal. Lihat log proses untuk detail.');
  }

  function handleWorkerError(msg) {
    if (msg.phase === 'generate') applyGenerateFailure(msg.message || 'Ekspor gagal.');
    else applyParseFailure(msg.message || 'File gagal diproses.');
  }

  function startGenerate() {
    if (state.busy) return;
    validateConfig();
    if (dom.generateBtn.disabled) return;
    if (!state.summary || state.summary.validJvs === 0) return;

    clearResult();
    state.phase = 'generating';
    setBusy(true);
    resetProgress(1, 'Menyiapkan batch XML…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();
    var sent = postToWorker({ type: 'generate', config: readConfig() });
    if (!sent) applyGenerateFailure('Worker tidak tersedia.');
  }

  function handleGenerated(msg) {
    state.phase = 'done';
    state.zip = {
      blob: msg.blob,
      url: URL.createObjectURL(msg.blob),
      filename: msg.filename,
      meta: msg
    };
    setBusy(false);
    dom.resultMeta.textContent = Core.formatInteger(msg.jvCount) + ' JV · ' + Core.formatInteger(msg.batchCount) + ' file XML · ' +
      formatBytes(msg.zipBytes) + (msg.skippedJvs ? ' · ' + Core.formatInteger(msg.skippedJvs) + ' JV dilewati' : '');
    dom.resultBox.hidden = false;
    setProgress(100, 'Arsip ZIP siap diunduh.', 'done');
    updatePlan();
    updateGenerateState();
    updateStepper();

    // Auto-download. If the browser blocks it, the result box keeps a manual button available.
    triggerDownload(state.zip.url, state.zip.filename);
    showToast('ZIP berhasil dibuat: ' + Core.formatInteger(msg.batchCount) + ' file XML, ' + formatBytes(msg.zipBytes) + '.');
    announce('Arsip ZIP siap diunduh.');
  }

  function handleCancelled() {
    if (state.phase !== 'generating') return;
    state.phase = 'ready';
    clearResult();
    setBusy(false);
    addLog('BATAL', 'Ekspor dibatalkan oleh pengguna. Tidak ada arsip yang dibuat; data tetap siap diproses ulang.', 'warn');
    setProgress(state.lastPercent, 'Dibatalkan', 'error');
    updatePlan();
    updateGenerateState();
    updateStepper();
    showToast('Ekspor dibatalkan. Data tetap tersimpan di memori sesi.');
  }

  function cancelOperation() {
    if (!state.busy) return;
    if (state.phase === 'generating') {
      dom.cancelBtn.disabled = true;
      dom.cancelBtn.textContent = 'Membatalkan…';
      dom.progressLabel.textContent = 'Membatalkan…';
      postToWorker({ type: 'cancel' });
      return;
    }
    // Parsing happens synchronously inside the worker, so terminate and recreate it.
    restartWorker();
    state.phase = 'idle';
    resetSummaryState();
    showUploadIdle();
    dom.fatalAlert.hidden = true;
    dom.fatalMessage.textContent = '';
    setBusy(false);
    resetProgress(0, 'Dibatalkan', 'error');
    addLog('BATAL', 'Pembacaan file dibatalkan oleh pengguna. Tidak ada data yang disimpan.', 'warn');
    updatePlan();
    updateGenerateState();
    updateStepper();
    showToast('Pembacaan file dibatalkan.');
  }

  /* ------------------------------------------------------------------ */
  /* Template Excel                                                      */
  /* ------------------------------------------------------------------ */
  function buildTemplateWorkbook() {
    var headers = Core.COLUMNS.slice();
    var ws = XLSX.utils.aoa_to_sheet([headers]);
    ws['!cols'] = [
      { wch: 25 }, { wch: 14 }, { wch: 54 }, { wch: 17 }, { wch: 17 }, { wch: 17 },
      { wch: 14 }, { wch: 36 }, { wch: 12 }, { wch: 10 }
    ];
    ws['!autofilter'] = { ref: 'A1:J1' };
    // Mark the visible header row as text so codes/numbers are less likely to be coerced.
    for (var c = 0; c < headers.length; c++) {
      var addr = XLSX.utils.encode_cell({ r: 0, c: c });
      if (ws[addr]) ws[addr].z = '@';
    }

    var guide = [
      ['PETUNJUK PENGISIAN TEMPLATE AKURATXML'],
      ['Sheet JURNAL diisi mulai baris 2. Satu baris = satu <ACCOUNTLINE>; baris dengan JV_NUMBER sama digabung menjadi satu <JV>.'],
      [],
      ['Nama Kolom', 'Wajib', 'Tipe', 'Keterangan / Contoh'],
      ['JV_NUMBER', 'Wajib', 'Teks', 'BM/BCA-713/26/11099 — satu nomor mewakili satu blok JV.'],
      ['TRANS_DATE', 'Wajib', 'Tanggal', 'YYYY-MM-DD (2026-11-28). Serial Excel seperti 46354 juga dikonversi otomatis.'],
      ['TRANS_DESCRIPTION', 'Wajib', 'Teks', 'Pembayaran Inv 2169 PCM Kabel — harus sama untuk semua baris dalam satu JV.'],
      ['GL_ACCOUNT', 'Wajib', 'Teks', '1000.03.02 — kode akun perkiraan sesuai database Accurate 5.'],
      ['DEBIT', 'Wajib jika sisi debit', 'Angka', '43944900 — isi angka positif. Hanya salah satu DEBIT atau CREDIT yang boleh > 0.'],
      ['CREDIT', 'Wajib jika sisi kredit', 'Angka', '43944900 — isi angka positif; akan menjadi GLAMOUNT negatif di XML.'],
      ['VENDOR_NO', 'Opsional', 'Teks', '1000 — jika terisi, <VENDORNO> dicetak tepat setelah <GLAMOUNT>.'],
      ['LINE_DESCRIPTION', 'Opsional', 'Teks', 'Keterangan khusus per baris akun. Jika kosong, dicetak <DESCRIPTION/>.'],
      ['CURRENCY', 'Opsional', 'Teks', 'IDR (default), USD, SGD, dll.'],
      ['RATE', 'Opsional', 'Angka', '1 (default). Valas: PRIMEAMOUNT = GLAMOUNT / RATE.'],
      [],
      ['Aturan wajib', '', '', 'Total DEBIT = total CREDIT untuk setiap JV_NUMBER, minimal 2 baris akun (1 debit dan 1 kredit).'],
      ['Kolom opsional', '', '', 'CUSTOMER_NO boleh ditambahkan manual di kolom K; jika terisi, dicetak sebagai <CUSTOMERNO> setelah <GLAMOUNT>/<VENDORNO>.'],
      ['Data contoh', '', '', 'Gunakan tombol "Muat data contoh" di aplikasi untuk melihat 7 JV yang valid dan contoh XML-nya.']
    ];
    var wsGuide = XLSX.utils.aoa_to_sheet(guide);
    wsGuide['!cols'] = [{ wch: 25 }, { wch: 21 }, { wch: 12 }, { wch: 92 }];

    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'JURNAL');
    XLSX.utils.book_append_sheet(wb, wsGuide, 'PETUNJUK');
    return wb;
  }

  function downloadTemplate() {
    if (typeof XLSX === 'undefined') {
      addLog('ERROR', 'Library Excel (SheetJS) gagal dimuat. Periksa koneksi atau file vendor.', 'error');
      showToast('Library Excel belum termuat. Coba muat ulang halaman.');
      return;
    }
    try {
      var wb = buildTemplateWorkbook();
      var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
      var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var url = URL.createObjectURL(blob);
      triggerDownload(url, 'Template_JV_Accurate5.xlsx');
      setTimeout(function () { try { URL.revokeObjectURL(url); } catch (error) { /* ignore */ } }, 10000);
      addLog('TEMPLATE', 'Template Excel diunduh: Template_JV_Accurate5.xlsx (sheet JURNAL + PETUNJUK).', 'ok');
      showToast('Template Excel diunduh: Template_JV_Accurate5.xlsx');
    } catch (error) {
      addLog('ERROR', 'Gagal membuat template Excel: ' + (error && error.message ? error.message : String(error)), 'error');
      showToast('Gagal membuat template Excel.');
    }
  }

  /* ------------------------------------------------------------------ */
  /* Error report + CSV                                                  */
  /* ------------------------------------------------------------------ */
  function renderErrorPage() {
    var s = state.summary;
    if (!s) return;
    var errors = state.errors || [];
    var total = s.errorCount;
    var stored = errors.length;
    var pages = Math.max(1, Math.ceil(stored / ERROR_PAGE_SIZE));
    if (state.errorPage >= pages) state.errorPage = pages - 1;
    if (state.errorPage < 0) state.errorPage = 0;
    var start = state.errorPage * ERROR_PAGE_SIZE;
    var end = Math.min(stored, start + ERROR_PAGE_SIZE);

    dom.errorTableBody.innerHTML = '';
    var frag = document.createDocumentFragment();
    for (var i = start; i < end; i++) {
      var err = errors[i];
      var tr = document.createElement('tr');
      var cells = [err.row, err.jv || '—', err.field || '—', err.message];
      for (var c = 0; c < cells.length; c++) {
        var td = document.createElement('td');
        td.textContent = cells[c];
        tr.appendChild(td);
      }
      frag.appendChild(tr);
    }
    dom.errorTableBody.appendChild(frag);

    dom.errorDialogPill.textContent = Core.formatInteger(total) + ' error';
    var note = Core.formatInteger(s.invalidJvs) + ' JV bermasalah · ' + Core.formatInteger(s.validJvs) + ' JV valid';
    if (s.errorsTruncated || total > stored) {
      note += ' · menampilkan ' + Core.formatInteger(stored) + ' error pertama dari ' + Core.formatInteger(total) + ' (laporan CSV berisi ' + Core.formatInteger(stored) + ' error pertama)';
    }
    dom.errorDialogNote.textContent = note;
    dom.errorPageInfo.textContent = stored
      ? 'Baris ' + Core.formatInteger(start + 1) + '–' + Core.formatInteger(end) + ' dari ' + Core.formatInteger(stored) + ' error'
      : 'Tidak ada error';
    dom.errorPrevBtn.disabled = state.errorPage <= 0;
    dom.errorNextBtn.disabled = state.errorPage >= pages - 1;
    dom.errorPageInfo.dataset.pages = String(pages);
  }

  function openErrorDialog() {
    if (!state.summary || !state.errors.length) return;
    state.errorPage = 0;
    renderErrorPage();
    if (typeof dom.errorDialog.showModal === 'function') dom.errorDialog.showModal();
    else dom.errorDialog.setAttribute('open', '');
  }

  function csvCell(value) {
    var s = String(value == null ? '' : value);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }

  function downloadErrorsCsv() {
    if (!state.summary || !state.errors.length) return;
    var lines = ['Baris,JV_NUMBER,Kolom,Pesan'];
    state.errors.forEach(function (err) {
      lines.push([err.row, err.jv || '', err.field || '', err.message || ''].map(csvCell).join(','));
    });
    var blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var filename = 'Laporan_Error_JV_' + nowStamp() + '.csv';
    triggerDownload(url, filename);
    setTimeout(function () { try { URL.revokeObjectURL(url); } catch (error) { /* ignore */ } }, 10000);
    addLog('LAPORAN', 'Laporan error diunduh: ' + filename + ' (' + Core.formatInteger(state.errors.length) + ' baris' +
      (state.summary.errorCount > state.errors.length ? ' dari total ' + Core.formatInteger(state.summary.errorCount) + ' error' : '') + ').', 'info');
    showToast('Laporan error diunduh (CSV).');
  }

  /* ------------------------------------------------------------------ */
  /* Event wiring                                                        */
  /* ------------------------------------------------------------------ */
  function openDialog(dialog) {
    if (typeof dialog.showModal === 'function') dialog.showModal();
    else dialog.setAttribute('open', '');
  }

  function wireEvents() {
    // All dialogs: close buttons and backdrop clicks.
    document.querySelectorAll('dialog').forEach(function (dialog) {
      dialog.addEventListener('click', function (event) {
        if (event.target === dialog) dialog.close();
      });
      dialog.querySelectorAll('[data-close-dialog]').forEach(function (btn) {
        btn.addEventListener('click', function () { dialog.close(); });
      });
    });
    dom.guideBtn.addEventListener('click', function () { openDialog(dom.guideDialog); });

    // Config inputs.
    [dom.branchCode, dom.eximId, dom.startingId, dom.maxJv].forEach(function (input) {
      input.addEventListener('input', onConfigChanged);
      input.addEventListener('change', onConfigChanged);
    });
    dom.resetConfigBtn.addEventListener('click', resetConfig);

    // Upload interactions.
    dom.dropzone.addEventListener('click', function () { if (!state.busy) dom.fileInput.click(); });
    dom.dropzone.addEventListener('keydown', function (event) {
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        if (!state.busy) dom.fileInput.click();
      }
    });
    dom.fileInput.addEventListener('change', function () {
      if (dom.fileInput.files && dom.fileInput.files.length) handleFiles(dom.fileInput.files);
    });
    dom.replaceFileBtn.addEventListener('click', function () { if (!state.busy) dom.fileInput.click(); });
    dom.removeFileBtn.addEventListener('click', removeFile);
    dom.loadDemoBtn.addEventListener('click', loadDemo);
    dom.downloadTemplateBtn.addEventListener('click', downloadTemplate);

    // Drag & drop over the entire upload card (works for the dropzone and the file card).
    var dragDepth = 0;
    function hasFiles(event) {
      if (!event.dataTransfer) return false;
      var types = event.dataTransfer.types;
      if (!types) return false;
      for (var i = 0; i < types.length; i++) if (types[i] === 'Files') return true;
      return false;
    }
    dom.uploadCard.addEventListener('dragenter', function (event) {
      if (!hasFiles(event) || state.busy) return;
      event.preventDefault();
      dragDepth++;
      dom.uploadCard.classList.add('is-dragover');
      if (!dom.dropzone.hidden) dom.dropzone.classList.add('is-dragover');
    });
    dom.uploadCard.addEventListener('dragover', function (event) {
      if (!hasFiles(event) || state.busy) return;
      event.preventDefault();
      event.dataTransfer.dropEffect = 'copy';
    });
    dom.uploadCard.addEventListener('dragleave', function (event) {
      if (!hasFiles(event) || state.busy) return;
      dragDepth = Math.max(0, dragDepth - 1);
      if (dragDepth === 0 || !dom.uploadCard.contains(event.relatedTarget)) {
        dragDepth = 0;
        dom.uploadCard.classList.remove('is-dragover');
        dom.dropzone.classList.remove('is-dragover');
      }
    });
    dom.uploadCard.addEventListener('drop', function (event) {
      if (!hasFiles(event) || state.busy) return;
      event.preventDefault();
      dragDepth = 0;
      dom.uploadCard.classList.remove('is-dragover');
      dom.dropzone.classList.remove('is-dragover');
      if (event.dataTransfer.files && event.dataTransfer.files.length) handleFiles(event.dataTransfer.files);
    });

    // Summary error controls.
    dom.skipInvalid.addEventListener('change', function () {
      state.skipInvalid = dom.skipInvalid.checked && !!state.summary && state.summary.validJvs > 0;
      if (state.phase === 'done') invalidateResult();
      updateSummaryStatus();
      updatePlan();
      updateGenerateState();
      updateStepper();
      if (state.summary) {
        addLog('OPSI', state.skipInvalid
          ? 'Opsi aktif: ' + Core.formatInteger(state.summary.totalJvs - state.summary.validJvs) + ' JV bermasalah akan dilewati; hanya ' + Core.formatInteger(state.summary.validJvs) + ' JV valid yang diekspor.'
          : 'Opsi dilewati: ekspor hanya dapat dijalankan bila seluruh JV valid.', state.skipInvalid ? 'warn' : 'info');
      }
      requestPreview();
    });
    dom.openErrorsBtn.addEventListener('click', openErrorDialog);
    dom.downloadErrorsBtn.addEventListener('click', downloadErrorsCsv);
    dom.downloadErrorsDialogBtn.addEventListener('click', downloadErrorsCsv);
    dom.errorPrevBtn.addEventListener('click', function () { state.errorPage--; renderErrorPage(); });
    dom.errorNextBtn.addEventListener('click', function () { state.errorPage++; renderErrorPage(); });

    // Preview tabs.
    dom.tabData.addEventListener('click', function () { setPreviewTab('data'); });
    dom.tabXml.addEventListener('click', function () { setPreviewTab('xml'); });
    [dom.tabData, dom.tabXml].forEach(function (tab) {
      tab.addEventListener('keydown', function (event) {
        if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
          event.preventDefault();
          setPreviewTab(state.previewTab === 'data' ? 'xml' : 'data', true);
        }
      });
    });

    // Export controls.
    dom.generateBtn.addEventListener('click', startGenerate);
    dom.cancelBtn.addEventListener('click', cancelOperation);
    dom.downloadResultBtn.addEventListener('click', function () {
      if (!state.zip) return;
      triggerDownload(state.zip.url, state.zip.filename);
      addLog('UNDUH', 'Mengunduh ulang arsip ' + state.zip.filename + '.', 'info');
      showToast('Mengunduh ' + state.zip.filename + '…');
    });
    dom.clearLogBtn.addEventListener('click', clearLogView);

    // Global shortcuts: Escape closes native dialogs automatically.
    window.addEventListener('beforeunload', function () {
      if (state.zip && state.zip.url) {
        try { URL.revokeObjectURL(state.zip.url); } catch (error) { /* ignore */ }
      }
      if (state.worker) {
        try { state.worker.terminate(); } catch (error) { /* ignore */ }
      }
    });
  }

  /* ------------------------------------------------------------------ */
  /* Init                                                                */
  /* ------------------------------------------------------------------ */
  function init() {
    if (!Core) {
      dom.fatalAlert.hidden = false;
      dom.fatalMessage.textContent = 'Modul inti (js/core.js) gagal dimuat. Muat ulang halaman.';
      return;
    }
    wireEvents();
    resetLogs(true);
    resetSummaryUI();
    resetPreviewIdle();
    resetProgress('Siap', 'idle');
    validateConfig();
    updatePlan();
    updateGenerateState();
    updateStepper();
    setPreviewTab('data');
    createWorker();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
