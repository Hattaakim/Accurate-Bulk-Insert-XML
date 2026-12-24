/* global XLSX */
/*
 * AkuratXML — main-thread UI controller.
 * Heavy work (Excel parsing, validation, XML assembly, ZIP packaging) runs in js/worker.js.
 * This file only handles configuration, summaries, limited previews, logs and downloads.
 */
(function () {
  'use strict';

  var Core = window.AccurateCore;
  var Storage = window.AccurateStorage || null;

  function $(id) { return document.getElementById(id); }

  var dom = {
    appLoader: $('appLoader'), appLoaderFill: $('appLoaderFill'), appLoaderText: $('appLoaderText'),
    guideBtn: $('guideBtn'), guideDialog: $('guideDialog'), errorDialog: $('errorDialog'),
    toast: $('toast'), srAnnounce: $('srAnnounce'),

    branchCode: $('branchCode'), eximId: $('eximId'), startingId: $('startingId'), maxJv: $('maxJv'),
    resetConfigBtn: $('resetConfigBtn'), branchCodeError: $('branchCodeError'), eximIdError: $('eximIdError'),
    startingIdError: $('startingIdError'), rootPreview: $('rootPreview'),

    stepper: $('stepper'), pageViews: document.querySelectorAll('.page-view'),
    configNextBtn: $('configNextBtn'), uploadPrevBtn: $('uploadPrevBtn'), uploadNextBtn: $('uploadNextBtn'),
    previewPrevBtn: $('previewPrevBtn'), previewNextBtn: $('previewNextBtn'), exportPrevBtn: $('exportPrevBtn'),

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
    previewPager: $('previewPager'), previewLoadedCount: $('previewLoadedCount'), previewTotalCount: $('previewTotalCount'),
    previewPagerActions: $('previewPagerActions'), loadMoreBtn: $('loadMoreBtn'), loadAllBtn: $('loadAllBtn'),
    previewAllDone: $('previewAllDone'),
    xmlPreview: $('xmlPreview'), xmlPreviewMeta: $('xmlPreviewMeta'), previewNote: $('previewNote'),

    outputPlanPill: $('outputPlanPill'), exportPlanTitle: $('exportPlanTitle'), exportPlanDesc: $('exportPlanDesc'),
    exportPlanId: $('exportPlanId'), generateBtn: $('generateBtn'), generateBtnLabel: $('generateBtnLabel'),
    generateBtnFill: $('generateBtnFill'),
    cancelBtn: $('cancelBtn'), exportHint: $('exportHint'), progressWrap: $('progressWrap'),
    progressLabel: $('progressLabel'), progressPercent: $('progressPercent'), progressTrack: $('progressTrack'),
    progressFill: $('progressFill'),
    resultBox: $('resultBox'), resultMeta: $('resultMeta'), downloadResultBtn: $('downloadResultBtn'),

    logWidget: $('logWidget'), logBtn: $('logBtn'), logBadge: $('logBadge'), logPanel: $('logPanel'),
    logCount: $('logCount'), clearLogBtn: $('clearLogBtn'), logBody: $('logBody'),

    settingsBtn: $('settingsBtn'), settingsDialog: $('settingsDialog'),
    settingBranchCode: $('settingBranchCode'), settingBranchName: $('settingBranchName'),
    settingBranchCodeError: $('settingBranchCodeError'), settingBranchPreview: $('settingBranchPreview'),
    accentSwatches: $('accentSwatches'), accentCurrentDot: $('accentCurrentDot'), accentCurrentHex: $('accentCurrentHex'),
    settingAccentColor: $('settingAccentColor'), settingSkyAccent: $('settingSkyAccent'), skyDescription: $('skyDescription'),
    themeRadios: document.querySelectorAll('input[name="themeMode"]'),
    refreshIdbBtn: $('refreshIdbBtn'), idbMeta: $('idbMeta'), idbTree: $('idbTree'),
    resetAppearanceBtn: $('resetAppearanceBtn'), saveSettingsBtn: $('saveSettingsBtn'),

    errorDialogPill: $('errorDialogPill'), errorDialogNote: $('errorDialogNote'), errorTableBody: $('errorTableBody'),
    errorPageInfo: $('errorPageInfo'), errorPrevBtn: $('errorPrevBtn'), errorNextBtn: $('errorNextBtn'),
    downloadErrorsDialogBtn: $('downloadErrorsDialogBtn')
  };

  // Applied before init finishes; keeps the UI predictable until IndexedDB answers.
  var earlyMedia = (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) ? 'dark' : 'light';
  if (document.documentElement) document.documentElement.dataset.theme = earlyMedia;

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
    toastTimer: null,

    currentPage: 1,
    previewTotal: 0,
    previewLoaded: 0,
    previewLoading: false,
    previewRowsReqId: 0,

    previewPagerVisible: false,

    unreadLogs: 0,
    logRingingTimer: null,
    logCount: 0,
    logPanelOpen: false,
    logWriteChain: Promise.resolve(),
    logsRestored: false,
    idbRefreshTimer: null,

    loaderStartedAt: Date.now(),
    loaderDone: false,

    settings: { themeMode: 'auto', accent: '#0F766E', skyAccent: false, branchCode: Core ? Core.DEFAULTS.branchCode : '257511105', branchName: '' },
    savedSettings: null,
    draftSettings: null,
    settingsSaving: false,
    settingsLiveTheme: false,
    skyTimer: null,
    storageReady: false,
    storageError: ''
  };

  var MAX_LOG_LINES = 250;
  var ERROR_PAGE_SIZE = 50;
  var PREVIEW_PAGE_SIZE = 8;
  var DEFAULT_SETTINGS = { themeMode: 'auto', accent: '#0F766E', skyAccent: false, branchCode: Core ? Core.DEFAULTS.branchCode : '257511105', branchName: '' };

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
  /* Log widget (bell + dynamic panel)                                   */
  /* ------------------------------------------------------------------ */
  function timeLabel(timestamp) {
    var d = new Date(timestamp || Date.now());
    return pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
  }

  function updateLogCount() {
    var count = dom.logBody.querySelectorAll('.log-line').length;
    state.logCount = count;
    if (dom.logCount) dom.logCount.textContent = Core ? Core.formatInteger(count) : String(count);
  }

  function updateLogBadge() {
    if (!dom.logBadge) return;
    if (state.unreadLogs > 0) {
      dom.logBadge.hidden = false;
      dom.logBadge.textContent = state.unreadLogs > 99 ? '99+' : String(state.unreadLogs);
    } else {
      dom.logBadge.hidden = true;
      dom.logBadge.textContent = '0';
    }
  }

  function ringBell() {
    if (!dom.logBtn) return;
    dom.logBtn.classList.remove('is-ringing');
    // Force a reflow so repeated notifications restart the short shake animation.
    void dom.logBtn.offsetWidth;
    dom.logBtn.classList.add('is-ringing');
    clearTimeout(state.logRingingTimer);
    state.logRingingTimer = setTimeout(function () {
      dom.logBtn.classList.remove('is-ringing');
    }, 760);
  }

  function appendLogLine(entry, scroll) {
    var empty = dom.logBody.querySelector('.log-empty');
    if (empty) empty.remove();
    var line = document.createElement('div');
    line.className = 'log-line';
    line.dataset.tone = entry.tone || 'info';
    var time = document.createElement('span');
    time.className = 'log-time';
    time.textContent = timeLabel(entry.ts);
    var tagEl = document.createElement('span');
    tagEl.className = 'log-tag';
    tagEl.dataset.tone = entry.tone || 'info';
    tagEl.textContent = entry.tag || 'INFO';
    var msgEl = document.createElement('span');
    msgEl.className = 'log-msg';
    msgEl.textContent = entry.message || '';
    line.appendChild(time);
    line.appendChild(tagEl);
    line.appendChild(msgEl);
    dom.logBody.appendChild(line);
    while (dom.logBody.children.length > MAX_LOG_LINES) dom.logBody.removeChild(dom.logBody.firstElementChild);
    updateLogCount();
    if (scroll !== false) dom.logBody.scrollTop = dom.logBody.scrollHeight;
  }

  function persistLog(entry) {
    if (!Storage || !Storage.supported()) return;
    state.logWriteChain = state.logWriteChain.then(function () {
      return Storage.addLog(entry);
    }).then(function () {
      if (isSettingsOpen()) scheduleIdbRefresh();
    }).catch(function () { /* storage unavailable or quota exceeded: UI log still works */ });
  }

  function addLog(tag, message, tone, opts) {
    opts = opts || {};
    var entry = { ts: opts.ts || Date.now(), tag: tag || 'INFO', message: message || '', tone: tone || 'info' };
    appendLogLine(entry);
    if (!opts.quiet) {
      if (!state.logPanelOpen) {
        state.unreadLogs++;
        updateLogBadge();
        ringBell();
      }
    }
    if (opts.persist !== false) persistLog(entry);
    return entry;
  }

  function resetLogs(withWelcome) {
    dom.logBody.innerHTML = '';
    updateLogCount();
    if (withWelcome) {
      addLog('SISTEM', 'Aplikasi siap. Semua pemrosesan berjalan lokal di browser.', 'info', { quiet: true });
      addLog('SISTEM', 'Unggah file XLSX/CSV atau muat data contoh untuk memulai.', 'info', { quiet: true });
    }
  }

  function restoreLogs(records) {
    dom.logBody.innerHTML = '';
    var list = (records || []).slice(-MAX_LOG_LINES);
    list.forEach(function (rec) { appendLogLine(rec, false); });
    if (!list.length) {
      resetLogs(true);
    } else {
      updateLogCount();
      dom.logBody.scrollTop = dom.logBody.scrollHeight;
    }
    state.logsRestored = true;
  }

  function setLogPanelOpen(open) {
    state.logPanelOpen = !!open;
    dom.logPanel.hidden = !state.logPanelOpen;
    dom.logBtn.setAttribute('aria-expanded', state.logPanelOpen ? 'true' : 'false');
    dom.logWidget.classList.toggle('is-open', state.logPanelOpen);
    if (state.logPanelOpen) {
      state.unreadLogs = 0;
      updateLogBadge();
      dom.logBtn.classList.remove('is-ringing');
      requestAnimationFrame(function () { dom.logBody.scrollTop = dom.logBody.scrollHeight; });
    }
  }

  function clearLogView() {
    dom.logBody.innerHTML = '';
    var empty = document.createElement('div');
    empty.className = 'log-empty';
    empty.textContent = 'Log dibersihkan. Proses berikutnya akan tercatat di sini.';
    dom.logBody.appendChild(empty);
    updateLogCount();
    state.unreadLogs = 0;
    updateLogBadge();
    if (Storage && Storage.supported()) {
      state.logWriteChain = state.logWriteChain.then(function () {
        return Storage.clearLogs();
      }).then(function () {
        if (isSettingsOpen()) scheduleIdbRefresh();
      }).catch(function () { /* ignore */ });
    }
    showToast('Log proses dibersihkan.');
  }

  /* ------------------------------------------------------------------ */
  /* Progress + progress-fill export button                              */
  /* ------------------------------------------------------------------ */
  function syncGenerateProgress() {
    if (!dom.generateBtn) return;
    var generating = state.phase === 'generating';
    var done = state.phase === 'done';
    var pct = generating ? Math.max(0, Math.min(100, state.lastPercent)) : (done ? 100 : 0);
    if (dom.generateBtnFill) dom.generateBtnFill.style.width = pct + '%';
    dom.generateBtn.style.setProperty('--generate-progress', pct + '%');
    dom.generateBtn.dataset.state = generating ? 'loading' : (done ? 'done' : 'idle');
    dom.generateBtn.setAttribute('aria-busy', generating ? 'true' : 'false');
    if (generating) {
      dom.generateBtnLabel.textContent = 'Memproses ' + Math.round(pct) + '%…';
    } else if (done) {
      dom.generateBtnLabel.textContent = 'Proses Ulang & Unduh ZIP XML';
    } else {
      dom.generateBtnLabel.textContent = 'Proses & Unduh ZIP XML';
    }
  }

  function setProgress(percent, label, mode) {
    var clamped = Math.max(0, Math.min(100, Number(percent) || 0));
    var rounded = Math.round(clamped);
    state.lastPercent = clamped;
    dom.progressFill.style.width = clamped + '%';
    dom.progressPercent.textContent = rounded + '%';
    dom.progressTrack.setAttribute('aria-valuenow', String(rounded));
    dom.progressLabel.textContent = label || 'Siap';
    dom.progressWrap.dataset.state = mode || 'busy';
    syncGenerateProgress();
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
    } else if (msg.type === 'previewRows') {
      handlePreviewRows(msg);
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
    updatePageNav();
    updateStepper();
    schedulePreview();
  }

  function resetConfig() {
    var saved = state.settings || DEFAULT_SETTINGS;
    dom.branchCode.value = saved.branchCode || Core.DEFAULTS.branchCode;
    dom.eximId.value = Core.DEFAULTS.eximId;
    dom.startingId.value = String(Core.DEFAULTS.startingId);
    dom.maxJv.value = String(Core.DEFAULTS.maxJv);
    onConfigChanged();
    showToast('Konfigurasi dikembalikan ke nilai default' + (saved.branchCode ? ' (BranchCode: ' + saved.branchCode + ')' : '') + '.');
    addLog('KONFIG', 'Konfigurasi dikembalikan ke default' + (saved.branchCode ? ' dengan BranchCode ' + saved.branchCode : '') + '.', 'info', { quiet: true });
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
    syncGenerateProgress();
    dom.exportHint.textContent = hint;
    dom.exportHint.className = 'export-hint' + (tone ? ' is-' + tone : '');
    updatePageNav();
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
      updatePageNav();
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
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.previewRowsReqId++;
    dom.previewDataBody.innerHTML = '';
    dom.previewDataWrap.hidden = true;
    dom.previewDataEmpty.hidden = false;
    if (dom.previewPager) dom.previewPager.hidden = true;
    renderXmlPreview();
    updatePreviewNote();
  }

  function createPreviewRow(row) {
    var tr = document.createElement('tr');
    function cell(text, className) {
      var td = document.createElement('td');
      td.textContent = text;
      if (className) td.className = className;
      tr.appendChild(td);
    }
    cell(row.jv || '—', 'mono cell-strong');
    cell(row.date || '—', 'mono');
    cell(row.account || '—', 'mono');
    cell(row.debit ? Core.formatMoneyIdr(row.debit) : '0', 'num mono' + (row.debit ? '' : ' cell-zero'));
    cell(row.credit ? Core.formatMoneyIdr(row.credit) : '0', 'num mono' + (row.credit ? '' : ' cell-zero'));
    cell(row.vendor || '—', 'mono' + (row.vendor ? '' : ' cell-zero'));
    cell(row.currency || '—', 'mono');
    cell(row.rate == null || row.rate === '' ? '—' : row.rate, 'num mono');
    return tr;
  }

  function appendPreviewRows(rows) {
    if (!rows || !rows.length) return;
    dom.previewDataEmpty.hidden = true;
    dom.previewDataWrap.hidden = false;
    var frag = document.createDocumentFragment();
    for (var i = 0; i < rows.length; i++) frag.appendChild(createPreviewRow(rows[i]));
    dom.previewDataBody.appendChild(frag);
  }

  function renderPreviewData() {
    var rows = state.previewRows || [];
    dom.previewDataBody.innerHTML = '';
    if (!rows.length) {
      dom.previewDataEmpty.hidden = false;
      dom.previewDataWrap.hidden = true;
      updatePreviewPager();
      return;
    }
    appendPreviewRows(rows);
    updatePreviewPager();
  }

  function updatePreviewPager() {
    if (!dom.previewPager) return;
    var has = !!state.summary && state.previewTotal > 0;
    if (!has) {
      dom.previewPager.hidden = true;
      return;
    }
    var loaded = Math.min(state.previewLoaded, state.previewTotal);
    var remaining = Math.max(0, state.previewTotal - loaded);
    var loading = !!state.previewLoading;
    var loadingMode = state.previewLoading;
    dom.previewPager.hidden = false;
    dom.previewLoadedCount.textContent = Core.formatInteger(loaded);
    dom.previewTotalCount.textContent = Core.formatInteger(state.previewTotal);
    dom.loadMoreBtn.hidden = remaining <= 0;
    dom.loadAllBtn.hidden = remaining <= 0;
    dom.loadMoreBtn.disabled = loading;
    dom.loadAllBtn.disabled = loading;
    dom.loadMoreBtn.textContent = loadingMode === 'more'
      ? 'Memuat…'
      : 'Muat ' + Core.formatInteger(Math.min(PREVIEW_PAGE_SIZE, remaining)) + ' baris lagi';
    dom.loadAllBtn.textContent = loadingMode === 'all'
      ? 'Memuat semua…'
      : 'Muat semua baris';
    dom.previewPagerActions.hidden = remaining <= 0;
    dom.previewAllDone.hidden = !(remaining === 0 && loaded > 0);
  }

  function requestPreviewRows(loadAll) {
    if (state.previewLoading || !state.summary || !state.worker) return;
    if (state.phase === 'parsing' || state.phase === 'generating') return;
    var remaining = state.previewTotal - state.previewLoaded;
    if (remaining <= 0) return;
    var limit = loadAll ? remaining : Math.min(PREVIEW_PAGE_SIZE, remaining);
    state.previewLoading = loadAll ? 'all' : 'more';
    var reqId = ++state.previewRowsReqId;
    updatePreviewPager();
    updatePreviewNote();
    var sent = postToWorker({ type: 'previewRows', reqId: reqId, offset: state.previewLoaded, limit: limit });
    if (!sent) {
      state.previewLoading = false;
      updatePreviewPager();
      updatePreviewNote();
    }
  }

  function handlePreviewRows(msg) {
    if (msg.reqId !== state.previewRowsReqId || !state.previewLoading) return;
    var rows = msg.rows || [];
    state.previewLoading = false;
    if (state.summary && typeof msg.total === 'number' && msg.total >= 0) {
      state.previewTotal = msg.total;
    }
    var offset = Number(msg.offset) || 0;
    // Guard against stale offsets if the file changed while a batch was in flight.
    if (offset === state.previewLoaded && rows.length) {
      state.previewRows = state.previewRows.concat(rows);
      state.previewLoaded = Math.min(state.previewTotal, offset + rows.length);
      appendPreviewRows(rows);
    } else if (offset === state.previewLoaded) {
      state.previewLoaded = Math.min(state.previewTotal, state.previewTotal);
    }
    updatePreviewPager();
    updatePreviewNote();
    if (rows.length && offset + rows.length < state.previewTotal) {
      announce('Menampilkan ' + state.previewLoaded + ' dari ' + state.previewTotal + ' baris pratinjau.');
    } else if (rows.length) {
      announce('Semua ' + state.previewTotal + ' baris pratinjau ditampilkan.');
    }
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
      span.textContent = 'Awalnya hanya 8 baris pertama yang dirender. Data lengkap tetap diproses di memori worker dan dapat dimuat bertahap.';
    } else if (state.previewTab === 'data') {
      var total = state.previewTotal;
      var loaded = Math.min(state.previewLoaded, total);
      if (state.previewLoading) {
        span.textContent = state.previewLoading === 'all'
          ? 'Memuat seluruh ' + Core.formatInteger(total) + ' baris ke halaman…'
          : 'Memuat ' + Math.min(PREVIEW_PAGE_SIZE, total - loaded) + ' baris berikutnya…';
      } else if (loaded >= total && total > 0) {
        span.textContent = 'Semua ' + Core.formatInteger(total) + ' baris ditampilkan. Data lengkap tetap diproses di memori worker.';
      } else {
        span.textContent = 'Menampilkan ' + Core.formatInteger(loaded) + ' dari ' + Core.formatInteger(total) +
          ' baris. Gunakan “Muat ' + PREVIEW_PAGE_SIZE + ' baris lagi” untuk memuat bertahap atau “Muat semua baris” untuk merender semuanya sekaligus.';
      }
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
  /* Paged navigation + stepper                                          */
  /* ------------------------------------------------------------------ */
  function canOpenPage(page) {
    if (page < 1 || page > 4) return false;
    if (page >= 3 && !state.summary) return false;
    return true;
  }

  function goToPage(page, opts) {
    opts = opts || {};
    page = Math.max(1, Math.min(4, Number(page) || 1));
    if (!opts.force) {
      if (state.phase === 'generating' && page !== 4) {
        showToast('Proses ekspor sedang berjalan. Tunggu selesai atau batalkan terlebih dahulu.');
        return false;
      }
      if (state.phase === 'parsing' && page !== 2) {
        showToast('File sedang dibaca dan divalidasi. Tunggu proses selesai.');
        return false;
      }
      if (page === 2 && !validateConfig()) {
        showToast('Perbaiki konfigurasi yang ditandai sebelum melanjutkan.');
        var firstInvalid = dom.branchCode.getAttribute('aria-invalid') === 'true' ? dom.branchCode : dom.eximId;
        if (firstInvalid) firstInvalid.focus();
        return false;
      }
      if (!canOpenPage(page)) {
        showToast('Unggah dan validasi file terlebih dahulu untuk membuka halaman ini.');
        return false;
      }
    }
    state.currentPage = page;
    dom.pageViews.forEach(function (section) {
      var isCurrent = Number(section.getAttribute('data-page')) === page;
      section.hidden = !isCurrent;
      section.classList.toggle('is-active', isCurrent);
    });
    updateStepper();
    updatePageNav();
    if (page === 3) {
      updatePreviewPager();
      updatePreviewNote();
      if (state.summary) schedulePreview();
    }
    if (!opts.noScroll) {
      var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
      var top = dom.stepper ? dom.stepper.getBoundingClientRect().top + window.scrollY - 76 : 0;
      window.scrollTo({ top: Math.max(0, top), behavior: reduce ? 'auto' : 'smooth' });
    }
    announce('Halaman ' + page + ' dari 4: ' + ['Konfigurasi', 'Unggah dan Validasi', 'Pratinjau', 'Ekspor'][page - 1] + '.');
    return true;
  }

  function updatePageNav() {
    var busyLock = state.busy || state.phase === 'generating' || state.phase === 'parsing';
    if (dom.configNextBtn) dom.configNextBtn.disabled = state.busy || state.phase === 'generating';
    if (dom.uploadPrevBtn) dom.uploadPrevBtn.disabled = busyLock && state.phase === 'parsing' ? true : state.phase === 'generating';
    if (dom.uploadNextBtn) {
      dom.uploadNextBtn.disabled = !state.summary || state.busy || state.phase === 'generating';
      dom.uploadNextBtn.title = !state.summary ? 'Unggah file terlebih dahulu' : '';
    }
    if (dom.previewPrevBtn) dom.previewPrevBtn.disabled = state.phase === 'generating';
    if (dom.previewNextBtn) dom.previewNextBtn.disabled = !state.summary || state.phase === 'generating';
    if (dom.exportPrevBtn) dom.exportPrevBtn.disabled = state.phase === 'generating';
  }

  function updateStepper() {
    var active = state.currentPage;
    var done = {};
    if (active > 1) done[1] = true;
    if (state.summary && active > 2) done[2] = true;
    if (state.summary && active > 3) done[3] = true;
    if (state.phase === 'done' && active === 4) done[4] = true;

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
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.skipInvalid = false;
    state.previewReqId++;
    state.previewRowsReqId++;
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
    updatePageNav();
    updateStepper();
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
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.previewRowsReqId++;
    state.skipInvalid = false;
    dom.skipInvalid.checked = false;
    resetSummaryUI();
    renderPreviewData();
    renderXmlPreview();
    updatePreviewNote();

    state.phase = 'parsing';
    showFilePending(file.name, file.size, fileKind(file.name));
    setBusy(true);
    addLog('SESI', 'Mulai membaca dan memvalidasi "' + file.name + '".', 'info');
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
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.previewRowsReqId++;
    state.skipInvalid = false;
    dom.skipInvalid.checked = false;
    resetSummaryUI();
    renderPreviewData();
    renderXmlPreview();
    updatePreviewNote();

    state.phase = 'parsing';
    showFilePending('contoh_jurnal_2026.csv', 0, 'DEMO');
    setBusy(true);
    addLog('SESI', 'Memuat data contoh jurnal (7 JV / 15 baris akun).', 'info');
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
    state.previewTotal = msg.summary.previewTotal || msg.summary.totalRows || state.previewRows.length;
    state.previewLoaded = state.previewRows.length;
    state.previewLoading = false;
    state.previewRowsReqId++;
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
    saveSessionMeta();
    if (state.meta && state.meta.type === 'demo') showToast('Data contoh dimuat: 7 JV valid siap diekspor.');
    announce('Validasi selesai. ' + state.summary.validJvs + ' JV valid, ' + state.summary.errorCount + ' error.');
  }

  function saveSessionMeta() {
    if (!Storage || !Storage.supported() || !state.summary) return;
    var s = state.summary;
    var record = {
      fileName: (state.meta && state.meta.name) || '',
      sourceType: (state.meta && state.meta.type) || '',
      totalRows: s.totalRows,
      totalJvs: s.totalJvs,
      validJvs: s.validJvs,
      errorCount: s.errorCount,
      previewTotal: state.previewTotal,
      phase: 'validated'
    };
    state.logWriteChain = state.logWriteChain.then(function () {
      return Storage.saveSession(record);
    }).then(function () {
      if (isSettingsOpen()) scheduleIdbRefresh();
    }).catch(function () { /* ignore */ });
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
    saveResultMeta(msg);

    // Auto-download. If the browser blocks it, the result box keeps a manual button available.
    triggerDownload(state.zip.url, state.zip.filename);
    showToast('ZIP berhasil dibuat: ' + Core.formatInteger(msg.batchCount) + ' file XML, ' + formatBytes(msg.zipBytes) + '.');
    announce('Arsip ZIP siap diunduh.');
  }

  function saveResultMeta(msg) {
    if (!Storage || !Storage.supported() || !state.summary) return;
    var s = state.summary;
    var record = {
      fileName: (state.meta && state.meta.name) || '',
      sourceType: (state.meta && state.meta.type) || '',
      totalRows: s.totalRows,
      totalJvs: s.totalJvs,
      validJvs: s.validJvs,
      errorCount: s.errorCount,
      previewTotal: state.previewTotal,
      phase: 'exported',
      zipName: msg.filename,
      zipBytes: msg.zipBytes,
      batchCount: msg.batchCount,
      exportedJvs: msg.jvCount,
      skippedJvs: msg.skippedJvs || 0
    };
    state.logWriteChain = state.logWriteChain.then(function () {
      return Storage.saveSession(record);
    }).then(function () {
      if (isSettingsOpen()) scheduleIdbRefresh();
    }).catch(function () { /* ignore */ });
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
  /* Theme engine (accent, sky clock, dark/light/auto)                   */
  /* ------------------------------------------------------------------ */
  function clampByte(n) {
    n = Math.round(Number(n) || 0);
    return Math.max(0, Math.min(255, n));
  }

  function normalizeHex(value, fallback) {
    var raw = String(value || '').trim();
    if (/^#[0-9a-fA-F]{3}$/.test(raw)) {
      raw = '#' + raw.charAt(1) + raw.charAt(1) + raw.charAt(2) + raw.charAt(2) + raw.charAt(3) + raw.charAt(3);
    }
    if (/^#[0-9a-fA-F]{6}$/.test(raw)) return raw.toUpperCase();
    return (fallback || '#0F766E').toUpperCase();
  }

  function hexToRgb(hex) {
    var h = normalizeHex(hex);
    return {
      r: parseInt(h.slice(1, 3), 16),
      g: parseInt(h.slice(3, 5), 16),
      b: parseInt(h.slice(5, 7), 16)
    };
  }

  function rgbToHex(r, g, b) {
    function part(n) {
      var s = clampByte(n).toString(16).toUpperCase();
      return s.length < 2 ? '0' + s : s;
    }
    return '#' + part(r) + part(g) + part(b);
  }

  // shareA = how much of color A to keep (0..1); remaining is color B.
  function mixHex(a, b, shareA) {
    var ca = hexToRgb(a);
    var cb = hexToRgb(b);
    var t = Math.max(0, Math.min(1, shareA));
    return rgbToHex(
      ca.r * t + cb.r * (1 - t),
      ca.g * t + cb.g * (1 - t),
      ca.b * t + cb.b * (1 - t)
    );
  }

  function contrastText(hex) {
    var c = hexToRgb(hex);
    function channel(v) {
      var s = v / 255;
      return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
    }
    var lum = 0.2126 * channel(c.r) + 0.7152 * channel(c.g) + 0.0722 * channel(c.b);
    return lum > 0.19 ? '#0B1220' : '#FFFFFF';
  }

  function computeSkyAccent(date) {
    var d = date || new Date();
    var minutes = d.getHours() * 60 + d.getMinutes();
    var bands = [
      { from: 0, to: 270, color: '#312E81', name: 'Langit malam', desc: 'Indigo gelap dini hari' },
      { from: 270, to: 390, color: '#7C3AED', name: 'Fajar', desc: 'Ungu lembut menjelang matahari terbit' },
      { from: 390, to: 480, color: '#C2410C', name: 'Matahari terbit', desc: 'Jingga hangat pagi hari' },
      { from: 480, to: 660, color: '#0369A1', name: 'Pagi', desc: 'Biru langit pagi yang tenang' },
      { from: 660, to: 900, color: '#0284C7', name: 'Siang', desc: 'Biru langit cerah' },
      { from: 900, to: 1020, color: '#B45309', name: 'Sore', desc: 'Keemasan cahaya sore' },
      { from: 1020, to: 1200, color: '#BE185D', name: 'Senja', desc: 'Merah jambu senja' },
      { from: 1200, to: 1260, color: '#4338CA', name: 'Malam', desc: 'Biru indigo awal malam' },
      { from: 1260, to: 1440, color: '#312E81', name: 'Malam', desc: 'Indigo gelap malam' }
    ];
    var band = bands[0];
    for (var i = 0; i < bands.length; i++) {
      if (minutes >= bands[i].from && minutes < bands[i].to) { band = bands[i]; break; }
    }
    return {
      color: band.color,
      name: band.name,
      desc: band.desc,
      period: band.name,
      time: pad2(d.getHours()) + ':' + pad2(d.getMinutes())
    };
  }

  function normalizeSettings(raw) {
    raw = raw || {};
    var mode = raw.themeMode === 'dark' || raw.themeMode === 'light' || raw.themeMode === 'auto' ? raw.themeMode : 'auto';
    return {
      themeMode: mode,
      accent: normalizeHex(raw.accent, DEFAULT_SETTINGS.accent),
      skyAccent: !!raw.skyAccent,
      branchCode: String(raw.branchCode || DEFAULT_SETTINGS.branchCode).trim(),
      branchName: String(raw.branchName || '').trim()
    };
  }

  function cloneSettings(settings) {
    return normalizeSettings(settings);
  }

  function effectiveTheme(mode) {
    if (mode === 'dark') return 'dark';
    if (mode === 'light') return 'light';
    return (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) ? 'dark' : 'light';
  }

  function applyAccent(accent, theme) {
    var root = document.documentElement;
    var dark = theme === 'dark';
    var surface = dark ? '#111A2B' : '#FFFFFF';
    var hover = dark ? mixHex(accent, '#FFFFFF', 0.86) : mixHex(accent, '#000000', 0.84);
    var darkTone = dark ? mixHex(accent, '#FFFFFF', 0.68) : mixHex(accent, '#000000', 0.80);
    var soft = mixHex(accent, surface, dark ? 0.20 : 0.08);
    var border = mixHex(accent, surface, dark ? 0.46 : 0.32);
    var rgb = hexToRgb(accent);
    root.style.setProperty('--primary', accent);
    root.style.setProperty('--primary-hover', hover);
    root.style.setProperty('--primary-dark', darkTone);
    root.style.setProperty('--primary-soft', soft);
    root.style.setProperty('--primary-border', border);
    root.style.setProperty('--primary-contrast', contrastText(accent));
    root.style.setProperty('--primary-rgb', rgb.r + ', ' + rgb.g + ', ' + rgb.b);
    return accent;
  }

  function updateAccentIndicators(settings, accent, sky) {
    if (dom.accentCurrentDot) dom.accentCurrentDot.style.background = accent;
    if (dom.accentCurrentHex) dom.accentCurrentHex.textContent = accent;
    if (dom.settingAccentColor) dom.settingAccentColor.value = accent;
    if (dom.skyDescription) {
      if (settings.skyAccent) {
        dom.skyDescription.textContent = 'Aktif · ' + sky.name + ' (' + sky.time + ') — ' + sky.desc + '. Diperbarui mengikuti jam internal.';
      } else {
        dom.skyDescription.textContent = 'Warna aksen berubah mengikuti jam perangkat Anda saat diaktifkan.';
      }
    }
    if (dom.accentSwatches) {
      var swatches = dom.accentSwatches.querySelectorAll('.swatch');
      for (var i = 0; i < swatches.length; i++) {
        var active = !settings.skyAccent && normalizeHex(swatches[i].getAttribute('data-color')) === accent;
        swatches[i].setAttribute('aria-pressed', active ? 'true' : 'false');
      }
    }
  }

  function ensureSkyTimer(enabled) {
    if (enabled && !state.skyTimer) {
      state.skyTimer = setInterval(function () {
        if (state.activeThemeSettings && state.activeThemeSettings.skyAccent) applyTheme(state.activeThemeSettings, { keepTimer: true });
      }, 60000);
    } else if (!enabled && state.skyTimer) {
      clearInterval(state.skyTimer);
      state.skyTimer = null;
    }
  }

  function applyTheme(settings, opts) {
    opts = opts || {};
    var normalized = normalizeSettings(settings);
    state.activeThemeSettings = settings || normalized;
    var theme = effectiveTheme(normalized.themeMode);
    var root = document.documentElement;
    root.dataset.themeMode = normalized.themeMode;
    root.dataset.theme = theme;
    root.style.colorScheme = theme;
    var now = new Date();
    var sky = computeSkyAccent(now);
    var accent = normalized.skyAccent ? sky.color : normalized.accent;
    accent = applyAccent(accent, theme);
    updateAccentIndicators(normalized, accent, sky);
    var meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', theme === 'dark' ? '#0B1220' : accent);
    if (!opts.keepTimer) ensureSkyTimer(normalized.skyAccent);
  }

  /* ------------------------------------------------------------------ */
  /* Settings dialog + IndexedDB transparency tree                       */
  /* ------------------------------------------------------------------ */
  function isSettingsOpen() {
    return !!(dom.settingsDialog && (dom.settingsDialog.open || dom.settingsDialog.hasAttribute('open')));
  }

  function updateBranchPreview() {
    if (!dom.settingBranchPreview) return;
    var code = dom.settingBranchCode ? dom.settingBranchCode.value.trim() : '';
    var name = dom.settingBranchName ? dom.settingBranchName.value.trim() : '';
    dom.settingBranchPreview.textContent = '[' + (code || '…') + ', ' + (name || '-') + ']';
  }

  function syncSettingsForm(settings) {
    var s = normalizeSettings(settings);
    if (dom.settingBranchCode) dom.settingBranchCode.value = s.branchCode;
    if (dom.settingBranchName) dom.settingBranchName.value = s.branchName;
    if (dom.settingBranchCodeError) {
      dom.settingBranchCodeError.hidden = true;
      dom.settingBranchCodeError.textContent = '';
      dom.settingBranchCode.removeAttribute('aria-invalid');
    }
    if (dom.settingSkyAccent) dom.settingSkyAccent.checked = s.skyAccent;
    if (dom.settingAccentColor) dom.settingAccentColor.value = s.accent;
    if (dom.themeRadios) {
      for (var i = 0; i < dom.themeRadios.length; i++) dom.themeRadios[i].checked = dom.themeRadios[i].value === s.themeMode;
    }
    updateBranchPreview();
    var active = s.skyAccent ? computeSkyAccent(new Date()).color : s.accent;
    updateAccentIndicators(s, active, computeSkyAccent(new Date()));
  }

  function openSettings() {
    setLogPanelOpen(false);
    state.draftSettings = cloneSettings(state.savedSettings || state.settings || DEFAULT_SETTINGS);
    syncSettingsForm(state.draftSettings);
    applyTheme(state.draftSettings);
    refreshIdbTree();
    openDialog(dom.settingsDialog);
  }

  function readDraftAppearance() {
    var draft = state.draftSettings || cloneSettings(state.savedSettings || state.settings);
    if (dom.themeRadios) {
      for (var i = 0; i < dom.themeRadios.length; i++) if (dom.themeRadios[i].checked) draft.themeMode = dom.themeRadios[i].value;
    }
    draft.skyAccent = !!(dom.settingSkyAccent && dom.settingSkyAccent.checked);
    return draft;
  }

  function previewDraftAppearance() {
    if (!state.draftSettings) state.draftSettings = cloneSettings(state.savedSettings || state.settings);
    var draft = readDraftAppearance();
    state.draftSettings = draft;
    applyTheme(draft);
  }

  function chooseAccent(color) {
    if (!state.draftSettings) state.draftSettings = cloneSettings(state.savedSettings || state.settings);
    state.draftSettings.accent = normalizeHex(color, DEFAULT_SETTINGS.accent);
    state.draftSettings.skyAccent = false;
    if (dom.settingSkyAccent) dom.settingSkyAccent.checked = false;
    applyTheme(state.draftSettings);
  }

  function resetAppearanceDraft() {
    if (!state.draftSettings) state.draftSettings = cloneSettings(state.savedSettings || state.settings);
    state.draftSettings.themeMode = 'auto';
    state.draftSettings.accent = '#0F766E';
    state.draftSettings.skyAccent = false;
    syncSettingsForm(state.draftSettings);
    applyTheme(state.draftSettings);
    showToast('Tampilan dikembalikan ke default (belum disimpan).');
  }

  async function commitSettings() {
    var codeInput = dom.settingBranchCode;
    var code = codeInput ? codeInput.value.trim() : '';
    var name = dom.settingBranchName ? dom.settingBranchName.value.trim() : '';
    var error = '';
    if (!code) error = 'Kode cabang wajib diisi.';
    else if (code.length > 40) error = 'Maksimal 40 karakter.';
    else if (!/^[A-Za-z0-9._-]+$/.test(code)) error = 'Gunakan huruf, angka, titik, _ atau -.';
    if (error) {
      if (dom.settingBranchCodeError) {
        dom.settingBranchCodeError.hidden = false;
        dom.settingBranchCodeError.textContent = error;
      }
      codeInput.setAttribute('aria-invalid', 'true');
      codeInput.focus();
      return;
    }
    var draft = readDraftAppearance();
    draft.branchCode = code;
    draft.branchName = name;
    var next = normalizeSettings(draft);
    var previous = state.savedSettings || cloneSettings(state.settings);
    if (dom.saveSettingsBtn) dom.saveSettingsBtn.disabled = true;
    var persisted = false;
    var persistError = '';
    if (Storage && Storage.supported()) {
      try {
        await Storage.saveSettings(next);
        persisted = true;
        state.storageReady = true;
        state.storageError = '';
      } catch (err) {
        persistError = err && err.message ? err.message : String(err);
        state.storageError = persistError;
      }
    } else {
      persistError = state.storageError || 'IndexedDB tidak tersedia';
    }
    state.settings = cloneSettings(next);
    state.savedSettings = cloneSettings(next);
    applyTheme(state.settings);
    if (next.branchCode !== previous.branchCode || !dom.branchCode.value.trim()) {
      dom.branchCode.value = next.branchCode;
      onConfigChanged();
    }
    addLog('PENGATURAN',
      'Pengaturan disimpan: BranchCode default [' + next.branchCode + ', ' + (next.branchName || '-') + '], tema ' + next.themeMode +
      (next.skyAccent ? ' (aksen langit)' : ' (aksen ' + next.accent + ')') + '.',
      persisted ? 'ok' : 'warn');
    dom.settingsDialog._saving = true;
    state.draftSettings = null;
    if (dom.settingsDialog.open) dom.settingsDialog.close();
    else dom.settingsDialog.removeAttribute('open');
    if (dom.saveSettingsBtn) dom.saveSettingsBtn.disabled = false;
    refreshIdbTree();
    showToast(persisted ? 'Pengaturan disimpan di IndexedDB perangkat ini.' : 'Pengaturan diterapkan untuk sesi ini' + (persistError ? ' (' + persistError + ')' : '') + '.');
  }

  function scheduleIdbRefresh() {
    clearTimeout(state.idbRefreshTimer);
    state.idbRefreshTimer = setTimeout(function () {
      if (isSettingsOpen()) refreshIdbTree();
    }, 320);
  }

  function formatTimeShort(ts) {
    if (!ts) return '';
    var d = new Date(ts);
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
  }

  function makeTreeToggle(label, badgeText, expanded, iconId) {
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'tree-toggle';
    btn.setAttribute('aria-expanded', expanded ? 'true' : 'false');
    var chev = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    chev.setAttribute('class', 'icon icon--sm tree-chevron');
    chev.setAttribute('aria-hidden', 'true');
    var use = document.createElementNS('http://www.w3.org/2000/svg', 'use');
    use.setAttribute('href', '#i-chevron-right');
    chev.appendChild(use);
    btn.appendChild(chev);
    if (iconId) {
      var icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      icon.setAttribute('class', 'icon icon--sm tree-icon');
      icon.setAttribute('aria-hidden', 'true');
      var iconUse = document.createElementNS('http://www.w3.org/2000/svg', 'use');
      iconUse.setAttribute('href', '#' + iconId);
      icon.appendChild(iconUse);
      btn.appendChild(icon);
    }
    var labelEl = document.createElement('span');
    labelEl.className = 'tree-label';
    labelEl.textContent = label;
    btn.appendChild(labelEl);
    if (badgeText !== '' && badgeText != null) {
      var badge = document.createElement('span');
      badge.className = 'tree-badge';
      badge.textContent = badgeText;
      btn.appendChild(badge);
    }
    return btn;
  }

  function makeTreeChildren(expanded) {
    var children = document.createElement('div');
    children.className = 'tree-children';
    if (!expanded) children.hidden = true;
    return children;
  }

  function renderIdbMeta(data, extra) {
    dom.idbMeta.innerHTML = '';
    function pill(text, tone) {
      var span = document.createElement('span');
      span.className = 'pill pill--xs ' + (tone || 'pill--muted');
      span.textContent = text;
      dom.idbMeta.appendChild(span);
    }
    var records = 0;
    (data.stores || []).forEach(function (st) { records += st.count || 0; });
    pill('Database: ' + data.name + ' v' + data.version, 'pill--teal');
    pill((data.stores || []).length + ' object store', 'pill--muted');
    pill(Core.formatInteger(records) + ' record tersimpan', records ? 'pill--ok' : 'pill--muted');
    if (extra) pill(extra, 'pill--muted');
  }

  function renderIdbTree(data) {
    var tree = dom.idbTree;
    tree.innerHTML = '';
    if (!data) return;
    var rootNode = document.createElement('div');
    rootNode.className = 'tree-node tree-node--root';
    var rootToggle = makeTreeToggle(data.name, 'v' + data.version, true, 'i-database');
    var rootChildren = makeTreeChildren(true);
    rootNode.appendChild(rootToggle);
    rootNode.appendChild(rootChildren);

    (data.stores || []).forEach(function (store) {
      var storeNode = document.createElement('div');
      storeNode.className = 'tree-node tree-node--store';
      var expanded = store.name === 'settings' || store.name === 'sessions';
      var storeToggle = makeTreeToggle(store.name, store.count + ' record', expanded, 'i-sheet');
      var storeChildren = makeTreeChildren(expanded);
      if (!store.records || !store.records.length) {
        var empty = document.createElement('p');
        empty.className = 'tree-empty';
        empty.textContent = '(kosong)';
        storeChildren.appendChild(empty);
      } else {
        store.records.forEach(function (rec) {
          var recNode = document.createElement('div');
          recNode.className = 'tree-node tree-node--record';
          var value = rec.value || {};
          var hint = '';
          if (store.name === 'logs') {
            hint = (value.tag || 'LOG') + ' · ' + formatTimeShort(value.ts) + ' · ' + String(value.message || '').slice(0, 52) + (String(value.message || '').length > 52 ? '…' : '');
          } else if (store.name === 'sessions') {
            hint = (value.fileName || 'sesi') + ' · ' + (value.phase || '') + ' · ' + formatTimeShort(value.updatedAt);
          } else if (store.name === 'settings' && value.branchCode !== undefined) {
            hint = '[' + value.branchCode + ', ' + (value.branchName || '-') + ']';
          } else if (value.themeMode) {
            hint = value.themeMode + (value.skyAccent ? ' · langit' : ' · ' + (value.accent || ''));
          }
          var recToggle = makeTreeToggle(rec.key || '(key)', '', false, null);
          if (hint) {
            var meta = document.createElement('span');
            meta.className = 'tree-meta';
            meta.textContent = hint;
            recToggle.appendChild(meta);
          }
          var recChildren = makeTreeChildren(false);
          var pre = document.createElement('pre');
          pre.className = 'tree-json';
          try { pre.textContent = JSON.stringify(rec.value, null, 2); }
          catch (err) { pre.textContent = String(rec.value); }
          recChildren.appendChild(pre);
          recNode.appendChild(recToggle);
          recNode.appendChild(recChildren);
          storeChildren.appendChild(recNode);
        });
      }
      storeNode.appendChild(storeToggle);
      storeNode.appendChild(storeChildren);
      rootChildren.appendChild(storeNode);
    });
    tree.appendChild(rootNode);
  }

  async function refreshIdbTree() {
    if (!dom.idbTree || !dom.idbMeta) return;
    if (!Storage || !Storage.supported()) {
      dom.idbMeta.innerHTML = '';
      var p = document.createElement('span');
      p.className = 'pill pill--warn pill--xs';
      p.textContent = 'IndexedDB tidak tersedia di browser ini';
      dom.idbMeta.appendChild(p);
      dom.idbTree.innerHTML = '';
      var empty = document.createElement('p');
      empty.className = 'tree-empty';
      empty.textContent = 'Pengaturan dan log hanya berlaku untuk sesi ini.';
      dom.idbTree.appendChild(empty);
      return;
    }
    dom.idbMeta.innerHTML = '';
    var loading = document.createElement('span');
    loading.className = 'pill pill--muted pill--xs';
    loading.textContent = 'Memuat isi IndexedDB…';
    dom.idbMeta.appendChild(loading);
    try {
      var data = await Storage.dump();
      var extra = '';
      if (navigator.storage && typeof navigator.storage.estimate === 'function') {
        try {
          var est = await navigator.storage.estimate();
          if (est && Number.isFinite(est.usage)) extra = 'Perkiraan pemakaian: ' + formatBytes(est.usage);
        } catch (err) { /* ignore estimate failure */ }
      }
      renderIdbMeta(data, extra);
      renderIdbTree(data);
    } catch (error) {
      dom.idbMeta.innerHTML = '';
      var errPill = document.createElement('span');
      errPill.className = 'pill pill--danger pill--xs';
      errPill.textContent = 'Gagal membaca IndexedDB';
      dom.idbMeta.appendChild(errPill);
      dom.idbTree.innerHTML = '';
      var msg = document.createElement('p');
      msg.className = 'tree-empty';
      msg.textContent = error && error.message ? error.message : String(error);
      dom.idbTree.appendChild(msg);
    }
  }

  /* ------------------------------------------------------------------ */
  /* App loading animation + IndexedDB bootstrap                         */
  /* ------------------------------------------------------------------ */
  function setLoader(percent, text) {
    if (dom.appLoaderFill) dom.appLoaderFill.style.width = Math.max(0, Math.min(100, Number(percent) || 0)) + '%';
    if (text && dom.appLoaderText) dom.appLoaderText.textContent = text;
  }

  function finishLoader() {
    if (!dom.appLoader || state.loaderDone) return;
    state.loaderDone = true;
    var minDuration = 780;
    var elapsed = Date.now() - state.loaderStartedAt;
    setTimeout(function () {
      setLoader(100, 'Siap.');
      dom.appLoader.classList.add('is-hiding');
      setTimeout(function () {
        if (dom.appLoader) {
          dom.appLoader.hidden = true;
          if (dom.appLoader.parentNode) dom.appLoader.parentNode.removeChild(dom.appLoader);
        }
        dom.appLoader = null;
      }, 420);
    }, Math.max(0, minDuration - elapsed));
  }

  async function initStorageAndTheme() {
    applyTheme(state.settings);
    setLoader(32, 'Memuat preferensi lokal…');
    var storageAvailable = !!(Storage && Storage.supported());
    if (storageAvailable) {
      try {
        await Storage.open();
        var saved = await Storage.readSettings();
        if (saved) state.settings = normalizeSettings(saved);
        state.savedSettings = cloneSettings(state.settings);
        state.storageReady = true;
        state.storageError = '';
        applyTheme(state.settings);
        if (saved && saved.branchCode && saved.branchCode !== dom.branchCode.value.trim()) {
          dom.branchCode.value = state.settings.branchCode;
          onConfigChanged();
        }
        setLoader(58, 'Memulihkan riwayat log…');
        var logs = await Storage.getLogs();
        restoreLogs(logs);
      } catch (error) {
        state.storageError = error && error.message ? error.message : String(error);
        state.savedSettings = cloneSettings(state.settings);
        applyTheme(state.settings);
        restoreLogs([]);
      }
    } else {
      state.storageError = 'IndexedDB tidak tersedia di browser ini.';
      state.savedSettings = cloneSettings(state.settings);
      restoreLogs([]);
    }
    setLoader(88, 'Menyiapkan antarmuka…');
    updatePageNav();
    updateStepper();
    finishLoader();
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
    dom.guideBtn.addEventListener('click', function () {
      setLogPanelOpen(false);
      openDialog(dom.guideDialog);
    });

    // Paged workflow navigation.
    if (dom.stepper) {
      dom.stepper.addEventListener('click', function (event) {
        var step = event.target.closest ? event.target.closest('.step') : null;
        if (!step) return;
        goToPage(Number(step.getAttribute('data-step')));
      });
    }
    if (dom.configNextBtn) dom.configNextBtn.addEventListener('click', function () { goToPage(2); });
    if (dom.uploadPrevBtn) dom.uploadPrevBtn.addEventListener('click', function () { goToPage(1); });
    if (dom.uploadNextBtn) dom.uploadNextBtn.addEventListener('click', function () { goToPage(3); });
    if (dom.previewPrevBtn) dom.previewPrevBtn.addEventListener('click', function () { goToPage(2); });
    if (dom.previewNextBtn) dom.previewNextBtn.addEventListener('click', function () { goToPage(4); });
    if (dom.exportPrevBtn) dom.exportPrevBtn.addEventListener('click', function () { goToPage(3); });

    // Log notification widget.
    dom.logBtn.addEventListener('click', function (event) {
      event.stopPropagation();
      setLogPanelOpen(!state.logPanelOpen);
    });
    dom.logPanel.addEventListener('click', function (event) { event.stopPropagation(); });
    document.addEventListener('click', function (event) {
      if (!state.logPanelOpen) return;
      if (dom.logWidget && !dom.logWidget.contains(event.target)) setLogPanelOpen(false);
    });
    document.addEventListener('keydown', function (event) {
      if (event.key !== 'Escape' || !state.logPanelOpen) return;
      if (isSettingsOpen() || (dom.guideDialog && dom.guideDialog.open) || (dom.errorDialog && dom.errorDialog.open)) return;
      setLogPanelOpen(false);
    });

    // Settings dialog + theme controls.
    if (dom.settingsBtn) dom.settingsBtn.addEventListener('click', openSettings);
    if (dom.settingsDialog) {
      dom.settingsDialog.addEventListener('close', function () {
        if (dom.settingsDialog._saving) {
          dom.settingsDialog._saving = false;
          return;
        }
        applyTheme(state.savedSettings || state.settings);
        state.draftSettings = null;
      });
    }
    if (dom.refreshIdbBtn) dom.refreshIdbBtn.addEventListener('click', refreshIdbTree);
    if (dom.idbTree) {
      dom.idbTree.addEventListener('click', function (event) {
        var toggle = event.target.closest ? event.target.closest('.tree-toggle') : null;
        if (!toggle || !dom.idbTree.contains(toggle)) return;
        var expanded = toggle.getAttribute('aria-expanded') === 'true';
        toggle.setAttribute('aria-expanded', expanded ? 'false' : 'true');
        var children = toggle.nextElementSibling;
        if (children && children.classList.contains('tree-children')) children.hidden = expanded;
      });
    }
    if (dom.saveSettingsBtn) dom.saveSettingsBtn.addEventListener('click', commitSettings);
    if (dom.resetAppearanceBtn) dom.resetAppearanceBtn.addEventListener('click', resetAppearanceDraft);
    if (dom.accentSwatches) {
      dom.accentSwatches.addEventListener('click', function (event) {
        var swatch = event.target.closest ? event.target.closest('.swatch') : null;
        if (!swatch) return;
        chooseAccent(swatch.getAttribute('data-color'));
      });
    }
    if (dom.settingAccentColor) {
      dom.settingAccentColor.addEventListener('input', function () { chooseAccent(dom.settingAccentColor.value); });
      dom.settingAccentColor.addEventListener('change', function () { chooseAccent(dom.settingAccentColor.value); });
    }
    if (dom.settingSkyAccent) {
      dom.settingSkyAccent.addEventListener('change', function () {
        if (!state.draftSettings) state.draftSettings = cloneSettings(state.savedSettings || state.settings);
        state.draftSettings.skyAccent = dom.settingSkyAccent.checked;
        applyTheme(state.draftSettings);
      });
    }
    dom.themeRadios.forEach(function (radio) {
      radio.addEventListener('change', function () {
        if (!radio.checked) return;
        if (!state.draftSettings) state.draftSettings = cloneSettings(state.savedSettings || state.settings);
        state.draftSettings.themeMode = radio.value;
        applyTheme(state.draftSettings);
      });
    });
    if (dom.settingBranchCode) {
      dom.settingBranchCode.addEventListener('input', function () {
        if (dom.settingBranchCodeError) {
          dom.settingBranchCodeError.hidden = true;
          dom.settingBranchCodeError.textContent = '';
        }
        dom.settingBranchCode.removeAttribute('aria-invalid');
        updateBranchPreview();
      });
    }
    if (dom.settingBranchName) dom.settingBranchName.addEventListener('input', updateBranchPreview);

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

    // Preview tabs + lazy loading controls.
    dom.tabData.addEventListener('click', function () { setPreviewTab('data'); });
    dom.tabXml.addEventListener('click', function () { setPreviewTab('xml'); });
    if (dom.loadMoreBtn) dom.loadMoreBtn.addEventListener('click', function () { requestPreviewRows(false); });
    if (dom.loadAllBtn) dom.loadAllBtn.addEventListener('click', function () { requestPreviewRows(true); });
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
      clearTimeout(state.skyTimer);
      clearTimeout(state.idbRefreshTimer);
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
      finishLoader();
      return;
    }
    state.loaderStartedAt = Date.now();
    wireEvents();
    applyTheme(state.settings);
    resetSummaryUI();
    resetPreviewIdle();
    resetProgress('Siap', 'idle');
    validateConfig();
    updatePlan();
    updateGenerateState();
    updatePageNav();
    updateStepper();
    setPreviewTab('data');
    setLoader(18, 'Memuat modul aplikasi…');
    createWorker();

    if (window.matchMedia) {
      var mq = window.matchMedia('(prefers-color-scheme: dark)');
      var onSchemeChange = function () {
        var current = (isSettingsOpen() && state.draftSettings) ? state.draftSettings : (state.savedSettings || state.settings);
        if (current && current.themeMode === 'auto') applyTheme(current);
      };
      if (typeof mq.addEventListener === 'function') mq.addEventListener('change', onSchemeChange);
      else if (typeof mq.addListener === 'function') mq.addListener(onSchemeChange);
    }

    initStorageAndTheme();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
