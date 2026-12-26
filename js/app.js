/* global XLSX */
/*
 * AkuratXML — main-thread UI controller.
 * Heavy work (Excel parsing, verification, XML assembly, ZIP packaging) runs in js/worker.js.
 * This file handles configuration, direct input, verification progress, previews, logs and downloads.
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
    newIdentityBtn: $('newIdentityBtn'), identityForm: $('identityForm'), identityCode: $('identityCode'),
    identityName: $('identityName'), identitySaveBtn: $('identitySaveBtn'), identityCancelBtn: $('identityCancelBtn'),
    identityError: $('identityError'), identitySelectedMeta: $('identitySelectedMeta'),

    xmlImportBtn: $('xmlImportBtn'), xmlFileInput: $('xmlFileInput'),
    xmlImportFeedback: $('xmlImportFeedback'), xmlImportTitle: $('xmlImportTitle'),
    xmlImportPill: $('xmlImportPill'), xmlImportSummary: $('xmlImportSummary'),
    xmlImportErrorList: $('xmlImportErrorList'), xmlImportWarningList: $('xmlImportWarningList'),
    maxJvRecommendation: $('maxJvRecommendation'), maxJvRecommendationText: $('maxJvRecommendationText'),

    stepper: $('stepper'), sections: document.querySelectorAll('.flow-section'),

    uploadCard: $('uploadCard'), dropzone: $('dropzone'), fileInput: $('fileInput'),
    downloadTemplateBtn: $('downloadTemplateBtn'), fileCard: $('fileCard'), fileTypeIcon: $('fileTypeIcon'),
    fileName: $('fileName'), fileMeta: $('fileMeta'), fileStatus: $('fileStatus'),
    replaceFileBtn: $('replaceFileBtn'), removeFileBtn: $('removeFileBtn'),
    fatalAlert: $('fatalAlert'), fatalTitle: $('fatalTitle'), fatalMessage: $('fatalMessage'),
    fatalDebug: $('fatalDebug'), fatalDebugBody: $('fatalDebugBody'),
    uploadFoot: $('uploadFoot'), loadDemoBtn: $('loadDemoBtn'),

    sourceExcelTab: $('sourceExcelTab'), sourceDirectTab: $('sourceDirectTab'),
    sourceExcelPane: $('sourceExcelPane'), sourceDirectPane: $('sourceDirectPane'),
    directAddRowBtn: $('directAddRowBtn'), directSampleBtn: $('directSampleBtn'), directClearBtn: $('directClearBtn'),
    directTableBody: $('directTableBody'), directTableWrap: $('directTableWrap'), directFoot: $('directFoot'),
    sourceStatusPill: $('sourceStatusPill'), sourceStatusText: $('sourceStatusText'), validateBtn: $('validateBtn'),

    validationPanel: $('validationPanel'), validationRing: $('validationRing'),
    validationPercent: $('validationPercent'), validationTitle: $('validationTitle'),
    validationLabel: $('validationLabel'), validationFill: $('validationFill'),
    validationChecklist: $('validationChecklist'),

    summaryCard: $('summaryCard'), summaryPill: $('summaryPill'), statRows: $('statRows'), statRowsSub: $('statRowsSub'),
    statJvs: $('statJvs'), statJvsSub: $('statJvsSub'), statDebit: $('statDebit'), statCredit: $('statCredit'),
    summaryEmpty: $('summaryEmpty'), balanceStrip: $('balanceStrip'), balanceStripTitle: $('balanceStripTitle'),
    balanceStripText: $('balanceStripText'), errorBox: $('errorBox'), errorTitle: $('errorTitle'),
    errorDesc: $('errorDesc'), errorPreview: $('errorPreview'),
    openErrorsBtn: $('openErrorsBtn'), downloadErrorsBtn: $('downloadErrorsBtn'),

    previewCard: $('previewCard'), tabData: $('tabData'), tabXml: $('tabXml'),
    previewData: $('previewData'), previewXml: $('previewXml'),
    previewDataEmpty: $('previewDataEmpty'), previewDataWrap: $('previewDataWrap'), previewDataBody: $('previewDataBody'),
    previewPager: $('previewPager'), previewLoadedCount: $('previewLoadedCount'), previewTotalCount: $('previewTotalCount'),
    previewPagerActions: $('previewPagerActions'), loadMoreBtn: $('loadMoreBtn'), loadAllBtn: $('loadAllBtn'),
    previewAllDone: $('previewAllDone'),
    xmlPreview: $('xmlPreview'), xmlPreviewMeta: $('xmlPreviewMeta'), xmlPreviewMode: $('xmlPreviewMode'),
    xmlPager: $('xmlPager'), xmlLoadedCount: $('xmlLoadedCount'), xmlTotalCount: $('xmlTotalCount'),
    xmlPagerActions: $('xmlPagerActions'), xmlLoadMoreBtn: $('xmlLoadMoreBtn'), xmlLoadAllBtn: $('xmlLoadAllBtn'),
    xmlAllDone: $('xmlAllDone'),
    prettyPrintToggle: $('prettyPrintToggle'), previewNote: $('previewNote'),

    outputPlanPill: $('outputPlanPill'), exportPlanTitle: $('exportPlanTitle'), exportPlanDesc: $('exportPlanDesc'),
    exportPlanId: $('exportPlanId'), generateBtn: $('generateBtn'), generateBtnLabel: $('generateBtnLabel'),
    generateBtnFill: $('generateBtnFill'),
    cancelBtn: $('cancelBtn'), exportHint: $('exportHint'), progressWrap: $('progressWrap'),
    progressLabel: $('progressLabel'), progressPercent: $('progressPercent'), progressTrack: $('progressTrack'),
    progressFill: $('progressFill'),
    resultBox: $('resultBox'), resultMeta: $('resultMeta'), downloadZipBtn: $('downloadZipBtn'),

    zipNameDialog: $('zipNameDialog'), zipNameForm: $('zipNameForm'), zipFileName: $('zipFileName'),
    zipNameError: $('zipNameError'), zipNameMeta: $('zipNameMeta'), zipNamePreview: $('zipNamePreview'),
    zipDownloadConfirm: $('zipDownloadConfirm'), zipTokenButtons: document.querySelectorAll('[data-zip-token]'),

    logWidget: $('logWidget'), logBtn: $('logBtn'), logBadge: $('logBadge'), logPanel: $('logPanel'),
    logCount: $('logCount'), clearLogBtn: $('clearLogBtn'), logBody: $('logBody'),

    settingsBtn: $('settingsBtn'), settingsDialog: $('mainWindow') || $('settingsDialog'),
    settingsBody: $('settingsBody'), settingsNavBranchCount: $('settingsNavBranchCount'),
    settingsAutoStatus: $('settingsAutoStatus'),
    settingsNavItems: document.querySelectorAll('[data-settings-cat]'),
    settingsPanes: document.querySelectorAll('[data-settings-pane]'),
    branchTableBody: $('branchTableBody'), branchEmpty: $('branchEmpty'), branchCountPill: $('branchCountPill'),
    branchForm: $('branchForm'), branchFormTitle: $('branchFormTitle'), branchFormCode: $('branchFormCode'),
    branchFormName: $('branchFormName'), branchSaveBtn: $('branchSaveBtn'), branchCancelEditBtn: $('branchCancelEditBtn'),
    branchFormError: $('branchFormError'), settingBranchPreview: $('settingBranchPreview'),
    accentSwatches: $('accentSwatches'), accentCurrentDot: $('accentCurrentDot'), accentCurrentHex: $('accentCurrentHex'),
    palettePreview: $('palettePreview'),
    settingAccentColor: $('settingAccentColor'), settingSkyAccent: $('settingSkyAccent'), skyDescription: $('skyDescription'),
    themeRadios: document.querySelectorAll('input[name="themeMode"]'), themeModeGroup: $('themeModeGroup'),
    themeModeLock: $('themeModeLock'), themeModeHint: $('themeModeHint'),
    refreshIdbBtn: $('refreshIdbBtn'), idbMeta: $('idbMeta'), idbSummary: $('idbSummary'), idbTree: $('idbTree'),
    idbExpandAllBtn: $('idbExpandAllBtn'), idbCollapseAllBtn: $('idbCollapseAllBtn'),
    resetAppearanceBtn: $('resetAppearanceBtn'),
    hardResetBtn: $('hardResetBtn'), resetConfirm: $('resetConfirm'), resetConfirmCancel: $('resetConfirmCancel'),
    resetConfirmOk: $('resetConfirmOk'), settingsLoading: $('settingsLoading'),
    settingsLoadingText: $('settingsLoadingText'), settingsLoadingFill: $('settingsLoadingFill'),

    errorDialogPill: $('errorDialogPill'), errorDialogNote: $('errorDialogNote'), errorTableBody: $('errorTableBody'),
    errorPageInfo: $('errorPageInfo'), errorPrevBtn: $('errorPrevBtn'), errorNextBtn: $('errorNextBtn'),
    downloadErrorsDialogBtn: $('downloadErrorsDialogBtn')
  };

  // Applied before init finishes; keeps the UI predictable until IndexedDB answers.
  var earlyMedia = (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) ? 'dark' : 'light';
  if (document.documentElement) document.documentElement.dataset.theme = earlyMedia;

  var ACCENT_PALETTE = [
    { color: '#0F766E', name: 'Teal' },
    { color: '#2563EB', name: 'Biru' },
    { color: '#4F46E5', name: 'Indigo' },
    { color: '#7C3AED', name: 'Ungu' },
    { color: '#DB2777', name: 'Pink' },
    { color: '#EA580C', name: 'Oranye' },
    { color: '#CA8A04', name: 'Emas' },
    { color: '#15803D', name: 'Hijau' }
  ];
  var PALETTE_WIDGET_LABELS = ['Konfigurasi', 'Unggah', 'Ringkasan', 'Pratinjau', 'Ekspor', 'Log', 'Pengaturan', 'Cabang'];
  var DEFAULT_BRANCH_ID = 'branch-default';
  var DEFAULT_BRANCH_CODE = Core ? Core.DEFAULTS.branchCode : '257511105';

  var DIRECT_FIELDS = ['JV_NUMBER', 'TRANS_DATE', 'TRANS_DESCRIPTION', 'GL_ACCOUNT', 'DEBIT', 'CREDIT', 'VENDOR_NO', 'LINE_DESCRIPTION', 'CURRENCY', 'RATE', 'CUSTOMER_NO'];

  var DEMO_ROWS = [
    ['BM/BCA-713/26/11099', '2026-11-28', '2811/FTSCY/WS95051 43944900.00 2169/INV/SIJM/VIII 2026 PCM KABEL INDONESI', '1000.03.02', 43944900, 0, '', '', 'IDR', 1, ''],
    ['BM/BCA-713/26/11099', '2026-11-28', '2811/FTSCY/WS95051 43944900.00 2169/INV/SIJM/VIII 2026 PCM KABEL INDONESI', '2000.02', 0, 43944900, '1000', '', 'IDR', 1, ''],
    ['BM/BCA-713/26/11102', '2026-11-30', 'SETORAN TUNAI', '1000.03.02', 100000000, 0, '', '', 'IDR', 1, ''],
    ['BM/BCA-713/26/11102', '2026-11-30', 'SETORAN TUNAI', '3000', 0, 100000000, '', '', '', 1, ''],
    ['BKK/2026/1105', 46357, 'Biaya operasional & internet <Desember> "Kantor"', '6100.01', 1250000, 0, '', 'Tagihan internet & telepon', 'IDR', 1, ''],
    ['BKK/2026/1105', 46357, 'Biaya operasional & internet <Desember> "Kantor"', '6200.02', 375000, 0, '', 'ATK & perlengkapan kantor', 'IDR', 1, ''],
    ['BKK/2026/1105', 46357, 'Biaya operasional & internet <Desember> "Kantor"', '1000.01', 0, 1625000, '', '', 'IDR', 1, ''],
    ['INV/2026/11/0042', '2026-12-01', 'Penjualan jasa konsultasi - PT Nusantara', '1200.01', 25500000, 0, '', 'Piutang usaha PT Nusantara', 'IDR', 1, ''],
    ['INV/2026/11/0042', '2026-12-01', 'Penjualan jasa konsultasi - PT Nusantara', '4000.01', 0, 25500000, '', '', 'IDR', 1, ''],
    ['BM/USD/26/0087', '2026-12-02', 'Pembayaran vendor luar negeri (USD)', '2000.03', 201250000, 0, 'VND-007', 'Pelunasan invoice USD', 'USD', 16100, ''],
    ['BM/USD/26/0087', '2026-12-02', 'Pembayaran vendor luar negeri (USD)', '1000.04', 0, 201250000, '', '', 'USD', 16100, ''],
    ['BKM/2026/12/0031', '2026-12-03', 'Penerimaan pelunasan piutang', '1000.01', 18750000, 0, '', 'Pelunasan invoice INV/2026/11/0042', 'IDR', 1, ''],
    ['BKM/2026/12/0031', '2026-12-03', 'Penerimaan pelunasan piutang', '1200.02', 0, 18750000, '', '', 'IDR', 1, ''],
    ['JV/2026/12/0007', '2026-12-04', 'Reklasifikasi biaya dibayar di muka', '6300.01', 4500000, 0, '', 'Asuransi dibayar di muka', 'IDR', 1, ''],
    ['JV/2026/12/0007', '2026-12-04', 'Reklasifikasi biaya dibayar di muka', '1100.05', 0, 4500000, '', '', 'IDR', 1, '']
  ];

  function makeDefaultBranch() {
    return { id: DEFAULT_BRANCH_ID, code: DEFAULT_BRANCH_CODE, name: '' };
  }

  function makeDefaultSettings() {
    return {
      themeMode: 'auto',
      accent: '#0F766E',
      skyAccent: false,
      accentBag: [],
      lastAccent: '#0F766E',
      branches: [makeDefaultBranch()],
      defaultBranchId: DEFAULT_BRANCH_ID,
      branchCode: DEFAULT_BRANCH_CODE,
      branchName: ''
    };
  }

  var DEFAULT_SETTINGS = makeDefaultSettings();

  var state = {
    worker: null,
    phase: 'idle', // idle | parsing | staged | validating | ready | generating | done
    busy: false,
    summary: null,
    meta: null,
    errors: [],
    previewRows: [],
    previewXmlHeader: '',
    previewXmlFooter: '',
    previewXmlJvs: [],
    previewXmlTotal: 0,
    previewXmlLoaded: 0,
    previewXmlLoading: false,
    previewXmlReqId: 0,
    previewTab: 'data',
    previewTimer: null,
    configValid: true,
    zip: null,
    lastPercent: 0,
    errorPage: 0,
    toastTimer: null,

    activeSection: 1,
    previewTotal: 0,
    previewLoaded: 0,
    previewLoading: false,
    previewRowsReqId: 0,
    previewPagerVisible: false,

    source: 'excel',
    stagedFile: null,
    validationRunId: 0,
    directRows: [],
    statAnim: {},

    unreadLogs: 0,
    logRingingTimer: null,
    logCount: 0,
    logPanelOpen: false,
    logWriteChain: Promise.resolve(),
    logsRestored: false,
    idbRefreshTimer: null,

    loaderStartedAt: Date.now(),
    loaderDone: false,

    settings: makeDefaultSettings(),
    savedSettings: null,
    draftSettings: null,
    settingsSaving: false,
    settingsSaveTimer: null,
    settingsSavePromise: Promise.resolve(),
    settingsSaveSeq: 0,
    settingsSaveFailed: false,
    maxJvRecommendation: null,
    settingsLiveTheme: false,
    skyTimer: null,
    skyPrevMode: 'auto',
    activeThemeSettings: null,
    editingBranchId: null,
    confirmOpen: false,
    storageReady: false,
    storageError: ''
  };

  var MAX_LOG_LINES = 250;
  var ERROR_PAGE_SIZE = 50;
  var PREVIEW_PAGE_SIZE = 8;
  var XML_PAGE_SIZE = 8;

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

  function resetLogs(withWelcome, opts) {
    opts = opts || {};
    dom.logBody.innerHTML = '';
    updateLogCount();
    if (withWelcome) {
      var logOpts = { quiet: true, persist: opts.persist !== false };
      addLog('SISTEM', 'Aplikasi siap. Semua pemrosesan berjalan lokal di browser.', 'info', logOpts);
      addLog('SISTEM', 'Unggah file Excel template (.xlsx) atau gunakan input langsung untuk memulai.', 'info', logOpts);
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
      dom.generateBtnLabel.textContent = 'Proses Ulang ZIP XML';
    } else {
      dom.generateBtnLabel.textContent = 'Proses ZIP XML';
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
      showFatalError('Browser tidak mendukung Web Worker', 'Gunakan versi terbaru Chrome, Edge, Firefox, atau Safari.', null);
      dom.dropzone.classList.add('is-disabled');
      return;
    }
    var worker;
    try {
      worker = new Worker('js/worker.js');
    } catch (error) {
      showFatalError('Worker tidak dapat dijalankan', error && error.message ? error.message : String(error), null);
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
    } else if (msg.type === 'staged') {
      handleStaged(msg);
    } else if (msg.type === 'validationProgress') {
      if (msg.runId === state.validationRunId) updateValidationProgress(msg.percent, msg.label);
    } else if (msg.type === 'validated') {
      handleValidated(msg);
    } else if (msg.type === 'preview') {
      handlePreviewXml(msg);
    } else if (msg.type === 'previewRows') {
      handlePreviewRows(msg);
    } else if (msg.type === 'generated') {
      handleGenerated(msg);
    } else if (msg.type === 'cancelled') {
      handleCancelled(msg);
    } else if (msg.type === 'error') {
      handleWorkerError(msg);
    }
  }

  function handleWorkerCrash(message) {
    var phase = state.phase;
    restartWorker();
    if (phase === 'generating') {
      applyGenerateFailure('Terjadi kesalahan pada worker: ' + message + ' Data tetap siap diproses ulang.');
    } else if (phase === 'validating') {
      handleValidationError({ runId: state.validationRunId, message: 'Terjadi kesalahan pada worker saat verifikasi: ' + message });
    } else if (phase === 'parsing') {
      applyParseFailure('Terjadi kesalahan pada worker: ' + message + ' Muat ulang file untuk melanjutkan.');
    } else {
      showToast('Terjadi kesalahan pada worker. Coba muat ulang halaman.');
    }
  }

  /* ------------------------------------------------------------------ */
  /* Config + branch identities                                          */
  /* ------------------------------------------------------------------ */
  function setFieldError(input, errorEl, message) {
    if (!errorEl) return;
    errorEl.hidden = !message;
    errorEl.textContent = message || '';
    if (input) input.setAttribute('aria-invalid', message ? 'true' : 'false');
  }

  function updateIdentityMeta() {
    if (!dom.identitySelectedMeta) return;
    var branches = (state.settings && state.settings.branches) || [];
    var code = dom.branchCode ? dom.branchCode.value.trim() : '';
    var active = branches.filter(function (b) { return b.code === code; })[0];
    if (!active) {
      dom.identitySelectedMeta.textContent = '';
      return;
    }
    dom.identitySelectedMeta.textContent = active.name ? active.name + ' · ' + active.code : 'Kode cabang ' + active.code;
  }

  function populateBranchSelect(preferredCode) {
    if (!dom.branchCode) return;
    var branches = (state.settings && state.settings.branches) || [];
    if (!branches.length) branches = [makeDefaultBranch()];
    var current = preferredCode || dom.branchCode.value || state.settings.branchCode || branches[0].code;
    dom.branchCode.innerHTML = '';
    branches.forEach(function (b) {
      var opt = document.createElement('option');
      opt.value = b.code;
      opt.textContent = b.code + (b.name ? ' — ' + b.name : '');
      dom.branchCode.appendChild(opt);
    });
    var exists = branches.some(function (b) { return b.code === current; });
    if (!exists) current = branches[0].code;
    dom.branchCode.value = current;
    var active = branches.filter(function (b) { return b.code === current; })[0] || branches[0];
    state.settings.branchCode = active.code;
    state.settings.branchName = active.name || '';
    updateIdentityMeta();
  }

  function validateConfig() {
    var errors = {};
    var branch = dom.branchCode.value.trim();
    if (!branch) errors.branch = 'Pilih atau daftarkan identitas Accurate terlebih dahulu.';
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
    updateIdentityMeta();
    return state.configValid;
  }

  function readConfig() {
    return {
      branchCode: dom.branchCode.value.trim(),
      eximId: dom.eximId.value.trim(),
      startingId: Number(dom.startingId.value),
      maxJv: Number(dom.maxJv.value)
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
    state.previewTimer = null;
    if (!state.summary || state.busy || !state.worker) return;
    state.previewTimer = setTimeout(requestPreview, 120);
  }

  function requestPreview() {
    state.previewTimer = null;
    if (!state.summary || !state.worker || state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating') return;
    resetPreviewXml();
    requestPreviewXml(false);
  }

  function onConfigChanged() {
    validateConfig();
    if (state.phase === 'done') invalidateResult();
    updateSummaryStatus();
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateMaxJvRecommendation();
    schedulePreview();
  }

  /* ------------------------------------------------------------------ */
  /* Accurate 5 XML import → global parameters (atomic)                  */
  /* ------------------------------------------------------------------ */
  function renderXmlImportList(el, items) {
    if (!el) return;
    el.innerHTML = '';
    var list = items || [];
    el.hidden = list.length === 0;
    list.forEach(function (text) {
      var li = document.createElement('li');
      li.textContent = text;
      el.appendChild(li);
    });
  }

  function showXmlImportFeedback(kind, title, summary, errors, warnings) {
    if (!dom.xmlImportFeedback) return;
    dom.xmlImportFeedback.hidden = false;
    dom.xmlImportFeedback.dataset.kind = kind;
    if (dom.xmlImportTitle) dom.xmlImportTitle.textContent = title || '—';
    if (dom.xmlImportPill) {
      if (kind === 'ok') {
        var hasWarnings = warnings && warnings.length > 0;
        dom.xmlImportPill.className = 'pill pill--xs ' + (hasWarnings ? 'pill--warn' : 'pill--ok');
        dom.xmlImportPill.textContent = hasWarnings ? 'Diterapkan + peringatan' : 'Diterapkan';
      } else {
        dom.xmlImportPill.className = 'pill pill--danger pill--xs';
        dom.xmlImportPill.textContent = 'Ditolak';
      }
    }
    if (dom.xmlImportSummary) dom.xmlImportSummary.textContent = summary || '';
    renderXmlImportList(dom.xmlImportErrorList, errors);
    renderXmlImportList(dom.xmlImportWarningList, warnings);
  }

  function readFileText(file) {
    if (file && typeof file.text === 'function') return file.text();
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(String(reader.result || '')); };
      reader.onerror = function () { reject(reader.error || new Error('File tidak dapat dibaca.')); };
      reader.readAsText(file);
    });
  }

  async function handleXmlImportFile(file) {
    if (!file || state.busy) {
      if (state.busy) showToast('Tunggu proses yang sedang berjalan sebelum mengunggah XML.');
      return;
    }
    var fileName = file.name || 'transaksi.xml';
    if (!/\.xml$/i.test(fileName)) {
      showXmlImportFeedback('error', fileName, 'File ditolak. Parameter global tidak diubah.', ['Hanya file XML Accurate 5 (.xml) yang dapat diunggah.'], []);
      showToast('File harus berekstensi .xml.');
      return;
    }
    if (dom.xmlImportBtn) {
      dom.xmlImportBtn.disabled = true;
      dom.xmlImportBtn.classList.add('is-loading');
    }
    try {
      var text = await readFileText(file);
      var result = Core.parseAccurateXml(text);
      if (!result || !result.ok || !result.data) {
        var errors = (result && result.errors && result.errors.length) ? result.errors : ['Struktur XML tidak dikenali.'];
        var warnings = (result && result.warnings) || [];
        showXmlImportFeedback('error', fileName, 'File ditolak secara atomik. Identitas, EximID, Starting ID, dan Maks. JV/File tidak diubah.', errors, warnings);
        addLog('XML', 'Impor XML "' + fileName + '" ditolak: ' + errors[0], 'error', { quiet: true });
        showToast('XML tidak valid. Tidak ada parameter yang diubah.');
        announce('Impor XML ditolak. ' + errors[0]);
        return;
      }

      var data = result.data;
      var branches = (state.settings.branches || []).slice();
      var active = branches.filter(function (b) { return b.code.toLowerCase() === data.branchCode.toLowerCase(); })[0];
      var isNewIdentity = false;
      if (!active) {
        active = {
          id: 'br-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7),
          code: data.branchCode,
          name: 'PT. Tanpa Nama'
        };
        branches.push(active);
        isNewIdentity = true;
      }
      state.settings.branches = branches;
      state.settings.branchCode = active.code;
      state.settings.branchName = active.name || '';
      state.settings.defaultBranchId = active.id;
      state.savedSettings = cloneSettings(state.settings);

      var persisted = false;
      var persistError = '';
      if (Storage && Storage.supported()) {
        try {
          await Storage.saveSettings(state.settings);
          persisted = true;
          state.storageReady = true;
          state.storageError = '';
        } catch (err) {
          persistError = err && err.message ? err.message : String(err);
          state.storageError = persistError;
        }
      } else {
        persistError = 'IndexedDB tidak tersedia';
      }

      populateBranchSelect(active.code);
      dom.eximId.value = data.eximId;
      dom.startingId.value = String(data.startingId);
      onConfigChanged();
      updateMaxJvRecommendation();

      var summary = Core.formatInteger(data.jvCount) + ' JV · ' + Core.formatInteger(data.accountLineCount) + ' baris akun · ' +
        'TRANSACTIONID maks. ' + Core.formatInteger(data.maxTransactionId) + ' → Starting ID ' + Core.formatInteger(data.startingId) +
        ' · EximID ' + data.eximId + ' · BranchCode ' + data.branchCode + '. ';
      if (isNewIdentity) {
        summary += 'Identitas baru "' + active.name + '" (' + active.code + ') ' + (persisted ? 'disimpan ke IndexedDB.' : 'diterapkan untuk sesi ini.');
      } else {
        summary += 'Identitas tersimpan "' + (active.name || 'Tanpa nama') + '" (' + active.code + ') dipilih.';
      }
      var feedbackWarnings = (result.warnings || []).slice();
      if (!persisted) feedbackWarnings.push('Identitas tidak dapat disimpan ke IndexedDB (' + persistError + '); parameter tetap diterapkan pada sesi ini.');

      showXmlImportFeedback('ok', fileName, summary, [], feedbackWarnings);
      addLog('XML', 'XML transaksi "' + fileName + '" diterapkan: ' + Core.formatInteger(data.jvCount) + ' JV, EximID ' + data.eximId +
        ', BranchCode ' + data.branchCode + ', Starting ID ' + Core.formatInteger(data.startingId) +
        (isNewIdentity ? ' · identitas baru [' + active.code + ', ' + active.name + '] ' + (persisted ? 'disimpan' : 'tidak tersimpan') : '') + '.',
        persisted ? 'ok' : 'warn', { quiet: true });
      if (isSettingsOpen()) scheduleIdbRefresh();
      showToast('Parameter global diterapkan dari XML: ' + data.branchCode + ' · EximID ' + data.eximId + ' · Starting ID ' + Core.formatInteger(data.startingId) + '.');
      announce('XML diterapkan. Starting ID ' + data.startingId + '.');
    } catch (error) {
      var message = error && error.message ? error.message : String(error);
      showXmlImportFeedback('error', fileName, 'File tidak dapat dibaca. Tidak ada parameter yang diubah.', [message], []);
      addLog('XML', 'Gagal membaca XML "' + fileName + '": ' + message, 'error', { quiet: true });
      showToast('XML gagal dibaca. Tidak ada parameter yang diubah.');
    } finally {
      if (dom.xmlImportBtn) {
        dom.xmlImportBtn.disabled = false;
        dom.xmlImportBtn.classList.remove('is-loading');
      }
      if (dom.xmlFileInput) dom.xmlFileInput.value = '';
    }
  }

  /* ------------------------------------------------------------------ */
  /* Maks. JV/File recommendation                                        */
  /* ------------------------------------------------------------------ */
  function computeMaxJvRecommendation() {
    var s = state.summary;
    if (!s) return Core.recommendMaxJv(0, 0, Core.MAX_JV_OPTIONS);
    var jvs = s.errorCount === 0 ? s.validJvs : (s.totalJvs || s.validJvs || 0);
    return Core.recommendMaxJv(jvs, s.totalRows || 0, Core.MAX_JV_OPTIONS);
  }

  function updateMaxJvRecommendation() {
    if (!dom.maxJvRecommendationText || !dom.maxJv) return;
    var rec = computeMaxJvRecommendation();
    state.maxJvRecommendation = rec;
    var current = Number(dom.maxJv.value) || 1000;
    var applied = current === rec.value;
    var batches = rec.totalJvs > 0 ? ' · ' + Core.formatInteger(rec.batches) + ' file XML' : '';
    dom.maxJvRecommendation.classList.toggle('is-applied', applied);
    if (dom.maxJvRecommendation) {
      dom.maxJvRecommendation.setAttribute('aria-label',
        'Rekomendasi Maksimal JV per file: ' + Core.formatInteger(rec.value) + '. ' + rec.reason + (applied ? ' Rekomendasi sudah diterapkan.' : ' Klik untuk menerapkan.'));
      dom.maxJvRecommendation.title = rec.reason + (applied ? ' Rekomendasi sudah diterapkan.' : ' Klik untuk menerapkan.');
    }
    dom.maxJvRecommendationText.textContent = applied
      ? 'Rekomendasi diterapkan: ' + Core.formatInteger(rec.value) + ' JV/file' + batches
      : 'Rekomendasi: ' + Core.formatInteger(rec.value) + ' JV/file' + batches + ' · klik untuk terapkan';
  }

  function applyMaxJvRecommendation() {
    var rec = state.maxJvRecommendation || computeMaxJvRecommendation();
    if (!dom.maxJv) return;
    var exists = false;
    for (var i = 0; i < dom.maxJv.options.length; i++) {
      if (Number(dom.maxJv.options[i].value) === rec.value) { exists = true; break; }
    }
    if (!exists) {
      var opt = document.createElement('option');
      opt.value = String(rec.value);
      opt.textContent = Core.formatInteger(rec.value);
      dom.maxJv.appendChild(opt);
    }
    if (Number(dom.maxJv.value) === rec.value) {
      updateMaxJvRecommendation();
      showToast('Rekomendasi ' + Core.formatInteger(rec.value) + ' JV/file sudah diterapkan.');
      return;
    }
    dom.maxJv.value = String(rec.value);
    onConfigChanged();
    updateMaxJvRecommendation();
    addLog('REKOMENDASI', 'Maks. JV/File diatur ke ' + Core.formatInteger(rec.value) + ' JV/file (' +
      (rec.totalJvs > 0 ? Core.formatInteger(rec.batches) + ' file XML' : 'default aman') + '). ' + rec.reason, 'info', { quiet: true });
    showToast('Maks. JV/File diterapkan: ' + Core.formatInteger(rec.value) + ' JV/file' + (rec.totalJvs > 0 ? ' (' + rec.batches + ' file XML)' : '') + '.');
  }

  function handleBranchSelectChange() {
    var code = dom.branchCode.value.trim();
    var branches = (state.settings && state.settings.branches) || [];
    var active = branches.filter(function (b) { return b.code === code; })[0];
    if (active) {
      state.settings.branchCode = active.code;
      state.settings.branchName = active.name || '';
      state.settings.defaultBranchId = active.id;
      persistSettingsSilently(state.settings);
    }
    updateIdentityMeta();
    onConfigChanged();
  }

  function toggleIdentityForm(show) {
    if (!dom.identityForm) return;
    var next = show === undefined ? dom.identityForm.hidden : !!show;
    dom.identityForm.hidden = !next;
    if (dom.identityError) dom.identityError.hidden = true;
    if (dom.identityCode) dom.identityCode.removeAttribute('aria-invalid');
    if (next && dom.identityCode) dom.identityCode.focus();
  }

  function handleIdentityFormSubmit(event) {
    if (event) event.preventDefault();
    var code = dom.identityCode ? dom.identityCode.value.trim() : '';
    var name = dom.identityName ? dom.identityName.value.trim() : '';
    function showErr(msg) {
      if (dom.identityError) {
        dom.identityError.hidden = !msg;
        dom.identityError.textContent = msg || '';
      }
      if (dom.identityCode) dom.identityCode.setAttribute('aria-invalid', msg ? 'true' : 'false');
    }
    if (!code) { showErr('BranchCode wajib diisi.'); if (dom.identityCode) dom.identityCode.focus(); return; }
    if (code.length > 40) { showErr('BranchCode maksimal 40 karakter.'); return; }
    if (!/^[A-Za-z0-9._-]+$/.test(code)) { showErr('Gunakan huruf, angka, titik, _ atau -.'); return; }
    if (name.length > 80) { showErr('Nama perusahaan cabang maksimal 80 karakter.'); return; }
    var branches = state.settings.branches || [];
    if (branches.some(function (b) { return b.code.toLowerCase() === code.toLowerCase(); })) {
      showErr('BranchCode sudah ada dalam daftar identitas.');
      return;
    }
    var id = 'br-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7);
    branches.push({ id: id, code: code, name: name });
    state.settings.branches = branches;
    state.settings.branchCode = code;
    state.settings.branchName = name;
    state.settings.defaultBranchId = id;
    state.savedSettings = cloneSettings(state.settings);
    persistSettingsSilently(state.settings);
    populateBranchSelect(code);
    dom.identityForm.hidden = true;
    if (dom.identityCode) dom.identityCode.value = '';
    if (dom.identityName) dom.identityName.value = '';
    showErr('');
    onConfigChanged();
    addLog('IDENTITAS', 'Identitas Accurate baru ditambahkan: [' + code + ', ' + (name || '-') + '].', 'ok', { quiet: true });
    showToast('Identitas ' + code + ' ditambahkan dan dipilih.');
  }

  function resetConfig() {
    var saved = state.settings || DEFAULT_SETTINGS;
    var branches = saved.branches || [];
    var def = branches.filter(function (b) { return b.id === saved.defaultBranchId; })[0] || branches[0];
    if (def) dom.branchCode.value = def.code;
    dom.eximId.value = Core.DEFAULTS.eximId;
    dom.startingId.value = String(Core.DEFAULTS.startingId);
    dom.maxJv.value = String(Core.DEFAULTS.maxJv);
    if (def) {
      state.settings.branchCode = def.code;
      state.settings.branchName = def.name || '';
      persistSettingsSilently(state.settings);
    }
    onConfigChanged();
    showToast('Konfigurasi dikembalikan ke nilai default' + (def ? ' (BranchCode: ' + def.code + ')' : '') + '.');
    addLog('KONFIG', 'Konfigurasi dikembalikan ke default' + (def ? ' dengan BranchCode ' + def.code : '') + '.', 'info', { quiet: true });
  }

  /* ------------------------------------------------------------------ */
  /* Summary + plan rendering                                            */
  /* ------------------------------------------------------------------ */
  function setMoneyClass(el, text) {
    el.classList.remove('is-medium', 'is-long');
    if (text.length > 23) el.classList.add('is-long');
    else if (text.length > 17) el.classList.add('is-medium');
  }

  function cancelStatAnimations() {
    if (!state.statAnim) return;
    Object.keys(state.statAnim).forEach(function (key) {
      try { cancelAnimationFrame(state.statAnim[key]); } catch (error) { /* ignore */ }
    });
    state.statAnim = {};
  }

  function animateStat(el, target, formatter, duration) {
    if (!el) return;
    var key = el.id;
    if (state.statAnim && state.statAnim[key]) {
      try { cancelAnimationFrame(state.statAnim[key]); } catch (error) { /* ignore */ }
    }
    state.statAnim = state.statAnim || {};
    var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (reduce || !duration) {
      el.textContent = formatter(target);
      return;
    }
    var start = (window.performance && performance.now) ? performance.now() : Date.now();
    function frame(now) {
      var t = Math.min(1, (now - start) / duration);
      var eased = 1 - Math.pow(1 - t, 3);
      el.textContent = formatter(target * eased);
      if (t < 1) {
        state.statAnim[key] = requestAnimationFrame(frame);
      } else {
        el.textContent = formatter(target);
        delete state.statAnim[key];
      }
    }
    state.statAnim[key] = requestAnimationFrame(frame);
  }

  function resetSummaryUI() {
    cancelStatAnimations();
    dom.summaryPill.className = 'pill pill--muted';
    dom.summaryPill.textContent = 'Menunggu verifikasi';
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
    updateMaxJvRecommendation();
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
    } else {
      pill.className = 'pill pill--danger';
      pill.textContent = Core.formatInteger(s.errorCount) + ' error';
    }

    if (s.errorCount === 0) {
      dom.balanceStrip.hidden = false;
      dom.balanceStripTitle.textContent = 'Semua JV seimbang';
      dom.balanceStripText.textContent = Core.formatInteger(s.totalJvs) + ' JV · Debit = Kredit = ' + Core.formatMoneyIdr(s.totalDebit);
    } else {
      dom.balanceStrip.hidden = true;
    }
  }

  function renderSummary(animate) {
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

    var duration = animate ? 720 : 0;
    animateStat(dom.statRows, s.totalRows, function (v) { return Core.formatInteger(Math.round(v)); }, duration);
    animateStat(dom.statJvs, s.totalJvs, function (v) { return Core.formatInteger(Math.round(v)); }, duration);
    animateStat(dom.statDebit, s.totalDebit, function (v) { return Core.formatMoneyIdr(Math.round(v)); }, duration);
    animateStat(dom.statCredit, s.totalCredit, function (v) { return Core.formatMoneyIdr(Math.round(v)); }, duration);

    dom.statRowsSub.textContent = s.skippedRows > 0
      ? Core.formatInteger(s.skippedRows) + ' baris kosong dilewati'
      : 'baris akun non-kosong';

    dom.statJvsSub.textContent = s.errorCount === 0
      ? validCount + ' valid · semua seimbang'
      : validCount + ' valid · ' + invalidCount + ' bermasalah';

    var debitText = Core.formatMoneyIdr(s.totalDebit);
    var creditText = Core.formatMoneyIdr(s.totalCredit);
    setMoneyClass(dom.statDebit, debitText);
    setMoneyClass(dom.statCredit, creditText);
    dom.statDebit.title = debitText;
    dom.statCredit.title = creditText;

    if (s.errorCount > 0) {
      dom.errorBox.hidden = false;
      dom.errorTitle.textContent = Core.formatInteger(s.errorCount) + ' error pada ' + invalidCount + ' JV';
      dom.errorDesc.textContent = s.validJvs === 0
        ? 'Tidak ada JV valid yang dapat diekspor. Perbaiki data lalu verifikasi ulang.'
        : 'Perbaiki seluruh data bermasalah lalu verifikasi ulang. Ekspor tetap terkunci sampai tidak ada error.';
      dom.errorPreview.innerHTML = '';
      var previewErrors = state.errors.slice(0, 2);
      previewErrors.forEach(function (err) {
        var li = document.createElement('li');
        var meta = document.createElement('span');
        meta.className = 'err-meta';
        meta.textContent = 'Baris ' + err.row + (err.jv ? ' · ' + err.jv : '') + (err.cell ? ' · ' + err.cell : '');
        li.appendChild(meta);
        li.appendChild(document.createTextNode(' — ' + err.message));
        dom.errorPreview.appendChild(li);
      });
      if (s.errorCount > previewErrors.length) {
        var more = document.createElement('li');
        more.textContent = '+ ' + Core.formatInteger(s.errorCount - previewErrors.length) + ' error lainnya. Buka laporan untuk melihat rinciannya.';
        dom.errorPreview.appendChild(more);
      }
    } else {
      dom.errorBox.hidden = true;
      dom.errorPreview.innerHTML = '';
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
      dom.exportPlanDesc.textContent = 'Verifikasi data untuk melihat rencana batch dan penomoran.';
      dom.exportPlanId.hidden = true;
      return;
    }

    var errors = s.errorCount;
    var maxJv = Number(dom.maxJv.value) || 1000;
    if (errors > 0) {
      pill.className = 'pill pill--danger';
      pill.textContent = 'Perlu perbaikan';
      dom.exportPlanTitle.textContent = 'Ekspor terkunci';
      dom.exportPlanDesc.textContent = Core.formatInteger(errors) + ' error harus diperbaiki. Perbaiki seluruh data lalu verifikasi ulang sebelum mengekspor.';
      dom.exportPlanId.hidden = true;
      return;
    }

    var include = s.validJvs;
    if (include === 0) {
      pill.className = 'pill pill--danger';
      pill.textContent = 'Tidak ada JV valid';
      dom.exportPlanTitle.textContent = 'Tidak ada JV yang bisa diekspor';
      dom.exportPlanDesc.textContent = 'Perbaiki error pada data lalu verifikasi ulang.';
      dom.exportPlanId.hidden = true;
      return;
    }

    var batches = Math.ceil(include / maxJv);
    var width = Math.max(3, String(batches).length);
    var lastBatch = 'batch_' + String(batches).padStart(width, '0') + '.xml';
    var startId = Number(dom.startingId.value);
    var validStart = state.configValid && Number.isInteger(startId) && startId >= 1;

    pill.className = 'pill pill--teal';
    pill.textContent = batches === 1 ? '1 file XML' : Core.formatInteger(batches) + ' file XML';
    dom.exportPlanTitle.textContent = batches === 1
      ? 'batch_001.xml dalam 1 arsip ZIP'
      : 'batch_001.xml – ' + lastBatch + ' dalam 1 arsip ZIP';
    dom.exportPlanDesc.textContent = Core.formatInteger(include) + ' JV · maks. ' + Core.formatInteger(maxJv) + ' JV per file' +
      (validStart ? ' · ID ' + Core.formatInteger(startId) + '–' + Core.formatInteger(startId + include - 1) : '');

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
      hint = 'Verifikasi data untuk mengaktifkan tombol ekspor.';
    } else if (!state.configValid) {
      hint = 'Perbaiki konfigurasi yang ditandai sebelum mengekspor.';
      tone = 'warn';
    } else if (state.phase === 'generating') {
      hint = 'Menyusun XML dan mengompresi arsip di background worker…';
    } else if (s.errorCount > 0) {
      hint = s.validJvs === 0
        ? 'Tidak ada JV valid. Perbaiki error pada data lalu verifikasi ulang.'
        : 'Selesaikan ' + Core.formatInteger(s.errorCount) + ' error lalu verifikasi ulang. Ekspor dikunci sampai seluruh data valid.';
      tone = 'warn';
    } else if (s.validJvs === 0) {
      hint = 'Tidak ada JV valid. Perbaiki error pada data lalu verifikasi ulang.';
      tone = 'warn';
    } else {
      can = true;
      var batches = Math.ceil(s.validJvs / (Number(dom.maxJv.value) || 1000));
      hint = 'Siap. ' + Core.formatInteger(s.validJvs) + ' JV valid akan dipecah menjadi ' + Core.formatInteger(batches) + ' file XML dan dikemas ke 1 arsip ZIP.';
      tone = 'ok';
    }

    var zipReady = state.phase === 'done' && !!state.zip && can;
    if (zipReady) {
      hint = 'Arsip ZIP selesai dibuat (' + (state.zip.filename || 'ZIP') + '). Tekan Download untuk menentukan nama file lalu menyimpan.';
      tone = 'ok';
    }

    dom.generateBtn.disabled = state.busy || !can;
    if (dom.downloadZipBtn) {
      dom.downloadZipBtn.hidden = !zipReady;
      dom.downloadZipBtn.disabled = !zipReady || state.busy;
      dom.downloadZipBtn.classList.toggle('is-ready', zipReady);
    }
    syncGenerateProgress();
    dom.exportHint.textContent = hint;
    dom.exportHint.className = 'export-hint' + (tone ? ' is-' + tone : '');
  }

  /* ------------------------------------------------------------------ */
  /* Verification progress panel                                         */
  /* ------------------------------------------------------------------ */
  function resetValidationPanel() {
    if (!dom.validationPanel) return;
    dom.validationPanel.hidden = true;
    dom.validationPanel.classList.remove('is-error', 'is-done');
    dom.validationPanel.dataset.state = 'idle';
    if (dom.validationPercent) dom.validationPercent.textContent = '0%';
    if (dom.validationFill) dom.validationFill.style.width = '0%';
    if (dom.validationTitle) dom.validationTitle.textContent = 'Memverifikasi data…';
    if (dom.validationLabel) dom.validationLabel.textContent = 'Menyiapkan pemeriksaan…';
    var track = dom.validationPanel.querySelector('.validation-track');
    if (track) track.setAttribute('aria-valuenow', '0');
    var items = dom.validationChecklist ? dom.validationChecklist.querySelectorAll('li') : [];
    for (var i = 0; i < items.length; i++) {
      items[i].classList.remove('is-done', 'is-error');
      if (items[i].getAttribute('data-check') === 'ready') {
        var span = items[i].querySelector('span:last-child');
        if (span) span.textContent = 'Siap diekspor ke XML Accurate 5';
      }
    }
  }

  function showValidationPanel() {
    resetValidationPanel();
    if (!dom.validationPanel) return;
    dom.validationPanel.hidden = false;
    dom.validationPanel.dataset.state = 'busy';
    dom.validationTitle.textContent = 'Memverifikasi data…';
    dom.validationLabel.textContent = 'Menyiapkan pemeriksaan…';
  }

  function updateValidationProgress(percent, label) {
    if (!dom.validationPanel) return;
    var pct = Math.max(0, Math.min(100, Number(percent) || 0));
    var rounded = Math.round(pct);
    if (dom.validationPercent) dom.validationPercent.textContent = rounded + '%';
    if (dom.validationFill) dom.validationFill.style.width = pct + '%';
    var track = dom.validationPanel.querySelector('.validation-track');
    if (track) track.setAttribute('aria-valuenow', String(rounded));
    if (label && dom.validationLabel) dom.validationLabel.textContent = label;
    var thresholds = { template: 6, rows: 22, format: 50, balance: 82, ready: 100 };
    var items = dom.validationChecklist ? dom.validationChecklist.querySelectorAll('li') : [];
    for (var i = 0; i < items.length; i++) {
      var key = items[i].getAttribute('data-check');
      if (pct >= (thresholds[key] || 100)) items[i].classList.add('is-done');
    }
  }

  function finishValidationPanel(summary) {
    if (!dom.validationPanel) return;
    updateValidationProgress(100, summary.errorCount === 0 ? 'Semua pemeriksaan lolos.' : 'Verifikasi selesai dengan catatan.');
    dom.validationPanel.dataset.state = summary.errorCount === 0 ? 'done' : 'warn';
    dom.validationTitle.textContent = summary.errorCount === 0 ? 'Verifikasi selesai' : 'Verifikasi selesai · perlu perbaikan';
    var errors = state.errors || [];
    var hasFormatError = errors.some(function (err) { return err.field !== 'JV'; });
    var hasBalanceError = errors.some(function (err) { return err.field === 'JV'; });
    var items = dom.validationChecklist ? dom.validationChecklist.querySelectorAll('li') : [];
    for (var i = 0; i < items.length; i++) {
      var key = items[i].getAttribute('data-check');
      var failed = (key === 'format' && hasFormatError) ||
        (key === 'balance' && hasBalanceError) ||
        (key === 'ready' && summary.errorCount > 0);
      items[i].classList.toggle('is-error', failed);
      items[i].classList.toggle('is-done', !failed);
      if (key === 'ready') {
        var span = items[i].querySelector('span:last-child');
        if (span) span.textContent = summary.errorCount > 0 ? 'Perbaiki error sebelum ekspor' : 'Siap diekspor ke XML Accurate 5';
      }
    }
  }

  function failValidationPanel(message) {
    if (!dom.validationPanel) return;
    dom.validationPanel.hidden = false;
    dom.validationPanel.dataset.state = 'error';
    dom.validationPanel.classList.add('is-error');
    if (dom.validationTitle) dom.validationTitle.textContent = 'Verifikasi gagal';
    if (dom.validationLabel) dom.validationLabel.textContent = message || 'Terjadi kesalahan saat verifikasi.';
    var items = dom.validationChecklist ? dom.validationChecklist.querySelectorAll('li') : [];
    for (var i = 0; i < items.length; i++) items[i].classList.remove('is-done');
  }

  /* ------------------------------------------------------------------ */
  /* Source tabs, upload state, direct input                             */
  /* ------------------------------------------------------------------ */
  function emptyDirectRow() { return ['', '', '', '', '', '', '', '', '', '', '']; }

  function countDirectRows() {
    var n = 0;
    for (var i = 0; i < state.directRows.length; i++) {
      if (!Core.isBlankRow(state.directRows[i])) n++;
    }
    return n;
  }

  function hasDirectData() { return countDirectRows() > 0; }

  function updateDirectFoot() {
    if (!dom.directFoot) return;
    var n = countDirectRows();
    dom.directFoot.textContent = n + ' baris siap diverifikasi. Tip: tempel data TSV dari Excel langsung ke sel tabel.';
  }

  function createDirectRow(index) {
    var tr = document.createElement('tr');
    tr.setAttribute('data-row-index', String(index));
    var tdNum = document.createElement('td');
    tdNum.className = 'direct-col-num mono';
    tdNum.textContent = String(index + 1);
    tr.appendChild(tdNum);
    for (var c = 0; c < DIRECT_FIELDS.length; c++) {
      var field = DIRECT_FIELDS[c];
      var td = document.createElement('td');
      var input = document.createElement('input');
      input.type = 'text';
      input.className = 'direct-input' + (field === 'DEBIT' || field === 'CREDIT' || field === 'RATE' ? ' num' : '');
      input.setAttribute('data-field', field);
      input.setAttribute('data-col', String(c));
      input.setAttribute('aria-label', field + ' baris ' + (index + 1));
      input.autocomplete = 'off';
      input.spellcheck = false;
      input.value = state.directRows[index][c] == null ? '' : String(state.directRows[index][c]);
      if (state.busy) input.disabled = true;
      td.appendChild(input);
      tr.appendChild(td);
    }
    var tdAct = document.createElement('td');
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'icon-btn direct-remove-btn';
    btn.setAttribute('data-action', 'remove-direct-row');
    btn.setAttribute('aria-label', 'Hapus baris ' + (index + 1));
    btn.title = 'Hapus baris';
    btn.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-x"/></svg>';
    tdAct.appendChild(btn);
    tr.appendChild(tdAct);
    return tr;
  }

  function renderDirectTable() {
    if (!dom.directTableBody) return;
    dom.directTableBody.innerHTML = '';
    var frag = document.createDocumentFragment();
    for (var i = 0; i < state.directRows.length; i++) frag.appendChild(createDirectRow(i));
    dom.directTableBody.appendChild(frag);
    updateDirectFoot();
    updateValidateState();
  }

  function clearDirectMarks() {
    if (!dom.directTableBody) return;
    var rows = dom.directTableBody.querySelectorAll('tr');
    for (var i = 0; i < rows.length; i++) rows[i].classList.remove('is-invalid');
    var inputs = dom.directTableBody.querySelectorAll('input');
    for (var j = 0; j < inputs.length; j++) {
      inputs[j].classList.remove('is-invalid');
      inputs[j].removeAttribute('title');
      inputs[j].removeAttribute('aria-invalid');
    }
    var headers = document.querySelectorAll('.direct-table thead th[data-field]');
    for (var k = 0; k < headers.length; k++) headers[k].classList.remove('is-invalid-col');
  }

  function markDirectErrors() {
    clearDirectMarks();
    if (!dom.directTableBody || !state.errors.length) return;
    var headers = document.querySelectorAll('.direct-table thead th[data-field]');
    state.errors.forEach(function (err) {
      var rowNums = (err.rows && err.rows.length) ? err.rows : [err.row];
      var cols = (err.columns && err.columns.length) ? err.columns.slice() : [];
      if (err.field === 'JV') {
        cols = ['JV_NUMBER', 'DEBIT', 'CREDIT'];
      }
      rowNums.forEach(function (rowNum) {
        var idx = Number(rowNum) - 1;
        var tr = dom.directTableBody.querySelector('tr[data-row-index="' + idx + '"]');
        if (!tr) return;
        tr.classList.add('is-invalid');
        cols.forEach(function (col) {
          var input = tr.querySelector('input[data-field="' + col + '"]');
          if (input) {
            input.classList.add('is-invalid');
            input.setAttribute('aria-invalid', 'true');
            input.title = err.message || '';
          }
        });
      });
      cols.forEach(function (col) {
        for (var h = 0; h < headers.length; h++) {
          if (headers[h].getAttribute('data-field') === col) headers[h].classList.add('is-invalid-col');
        }
      });
    });
  }

  function updateSourceStatus() {
    var pill = dom.sourceStatusPill;
    var text = dom.sourceStatusText;
    if (!pill || !text) return;
    var s = state.summary;
    if (s) {
      if (s.errorCount === 0) {
        pill.className = 'pill pill--ok';
        pill.textContent = 'Valid';
        text.textContent = Core.formatInteger(s.validJvs) + ' JV valid · siap diekspor.';
      } else if (s.validJvs > 0) {
        pill.className = 'pill pill--warn';
        pill.textContent = Core.formatInteger(s.errorCount) + ' error';
        text.textContent = Core.formatInteger(s.validJvs) + ' JV valid · ' + Core.formatInteger(s.invalidJvs) + ' JV bermasalah.';
      } else {
        pill.className = 'pill pill--danger';
        pill.textContent = 'Tidak valid';
        text.textContent = Core.formatInteger(s.errorCount) + ' error · tidak ada JV valid.';
      }
      return;
    }
    if (state.source === 'direct') {
      var n = countDirectRows();
      if (n > 0) {
        pill.className = 'pill pill--teal';
        pill.textContent = Core.formatInteger(n) + ' baris';
        text.textContent = 'Data input langsung siap diverifikasi. Tekan Verifikasi Data.';
      } else {
        pill.className = 'pill pill--muted';
        pill.textContent = 'Belum ada data';
        text.textContent = 'Isi tabel input langsung lalu tekan Verifikasi Data.';
      }
      return;
    }
    if (state.stagedFile) {
      pill.className = 'pill pill--teal';
      pill.textContent = 'Siap diverifikasi';
      text.textContent = 'File siap diverifikasi (' + Core.formatInteger(state.stagedFile.rowCount) + ' baris). Tekan Verifikasi Data.';
      return;
    }
    pill.className = 'pill pill--muted';
    pill.textContent = 'Belum ada data';
    text.textContent = 'Unggah file Excel template atau isi input langsung.';
  }

  function updateValidateState() {
    if (!dom.validateBtn) return;
    var busy = state.busy || state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating';
    var ready = state.source === 'direct' ? hasDirectData() : !!state.stagedFile;
    dom.validateBtn.disabled = busy || !ready;
    dom.validateBtn.setAttribute('aria-busy', state.phase === 'validating' ? 'true' : 'false');
    var label = dom.validateBtn.querySelector('span');
    if (label) label.textContent = state.phase === 'validating' ? 'Memverifikasi…' : 'Verifikasi Data';
    updateSourceStatus();
  }

  function setSource(source, silent) {
    var next = source === 'direct' ? 'direct' : 'excel';
    if (state.busy && !silent) return;
    var changed = state.source !== next;
    state.source = next;
    var isExcel = next === 'excel';
    if (dom.sourceExcelTab) {
      dom.sourceExcelTab.classList.toggle('is-active', isExcel);
      dom.sourceExcelTab.setAttribute('aria-selected', isExcel ? 'true' : 'false');
      dom.sourceExcelTab.tabIndex = isExcel ? 0 : -1;
    }
    if (dom.sourceDirectTab) {
      dom.sourceDirectTab.classList.toggle('is-active', !isExcel);
      dom.sourceDirectTab.setAttribute('aria-selected', !isExcel ? 'true' : 'false');
      dom.sourceDirectTab.tabIndex = isExcel ? -1 : 0;
    }
    if (dom.sourceExcelPane) dom.sourceExcelPane.hidden = !isExcel;
    if (dom.sourceDirectPane) dom.sourceDirectPane.hidden = isExcel;
    if (changed && !silent && state.summary) {
      invalidateValidatedForEdit();
    }
    if (changed && !silent) clearDirectMarks();
    updateValidateState();
  }

  function fileKind(name) {
    if (/\.xlsx$/i.test(name || '')) return 'XLSX';
    if (/\.xlsm$/i.test(name || '')) return 'XLSM';
    if (/\.xls$/i.test(name || '')) return 'XLS';
    if (/\.(csv|tsv|txt)$/i.test(name || '')) return 'CSV';
    return 'XLS';
  }

  function showFilePending(name, size, kind) {
    dom.dropzone.hidden = true;
    dom.fileCard.hidden = false;
    dom.uploadFoot.hidden = true;
    dom.fatalAlert.hidden = true;
    dom.fatalDebug.hidden = true;
    dom.fileTypeIcon.textContent = kind || fileKind(name);
    dom.fileName.textContent = name || 'File';
    dom.fileMeta.textContent = size > 0 ? formatBytes(size) + ' · membaca template…' : 'Menyiapkan data contoh…';
    dom.fileStatus.className = 'pill pill--muted';
    dom.fileStatus.innerHTML = '<span class="spinner" aria-hidden="true"></span>Membaca…';
  }

  function showFileStaged(msg) {
    var meta = msg.meta || {};
    dom.dropzone.hidden = true;
    dom.fileCard.hidden = false;
    dom.uploadFoot.hidden = true;
    dom.fatalAlert.hidden = true;
    dom.fatalDebug.hidden = true;
    dom.fileTypeIcon.textContent = meta.type === 'demo' ? 'DEMO' : fileKind(meta.name);
    dom.fileName.textContent = meta.type === 'demo' ? 'Contoh data AkuratXML' : (meta.name || 'File');
    var parts = [];
    if (meta.type === 'demo') parts.push('Data contoh');
    else {
      if (meta.sheetName) parts.push('Sheet "' + meta.sheetName + '"');
      if (meta.size > 0) parts.push(formatBytes(meta.size));
    }
    parts.push(Core.formatInteger(msg.rowCount || 0) + ' baris');
    if (msg.skippedRows > 0) parts.push(Core.formatInteger(msg.skippedRows) + ' baris kosong dilewati');
    dom.fileMeta.textContent = parts.join(' · ');
    dom.fileStatus.className = 'pill pill--teal';
    dom.fileStatus.textContent = 'Siap diverifikasi';
  }

  function showFileReady() {
    var s = state.summary;
    var src = (s && s.source) || {};
    dom.dropzone.hidden = true;
    dom.fileCard.hidden = false;
    dom.uploadFoot.hidden = true;
    dom.fatalAlert.hidden = true;
    dom.fileTypeIcon.textContent = src.type === 'demo' ? 'DEMO' : fileKind(src.name);
    dom.fileName.textContent = src.type === 'demo' ? 'Contoh data AkuratXML' : (src.name || 'File');
    var parts = [];
    if (src.type === 'demo') parts.push('Data contoh');
    else {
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
    dom.fatalAlert.hidden = true;
    dom.fatalDebug.hidden = true;
    dom.fileStatus.className = 'pill pill--muted';
    dom.fileStatus.textContent = 'Menunggu file';
    dom.fileInput.value = '';
  }

  function showFatalError(title, message, debug) {
    if (!dom.fatalAlert) return;
    dom.fatalAlert.hidden = false;
    if (dom.fatalTitle) dom.fatalTitle.textContent = title || 'File Excel tidak dapat diproses';
    if (dom.fatalMessage) dom.fatalMessage.textContent = message || '';
    if (debug && dom.fatalDebug && dom.fatalDebugBody) {
      dom.fatalDebug.hidden = false;
      dom.fatalDebugBody.textContent = formatDebug(debug);
    } else if (dom.fatalDebug) {
      dom.fatalDebug.hidden = true;
      if (dom.fatalDebugBody) dom.fatalDebugBody.textContent = '';
    }
  }

  function formatDebug(debug) {
    if (!debug) return '';
    var lines = [];
    function add(label, value) {
      if (value === undefined || value === null || value === '') return;
      lines.push(label + ': ' + value);
    }
    add('File', debug.fileName);
    if (debug.size !== undefined && debug.size !== null) add('Ukuran', formatBytes(debug.size) + ' (' + debug.size + ' byte)');
    add('Tahap', debug.stage);
    add('Sheet ditemukan', Array.isArray(debug.sheetNames) ? debug.sheetNames.join(', ') : debug.sheetNames);
    add('Sheet target', debug.sheetName);
    add('Header terbaca', Array.isArray(debug.headers) ? debug.headers.join(' | ') : debug.headers);
    add('Kolom hilang', Array.isArray(debug.missing) ? debug.missing.join(', ') : debug.missing);
    add('Kolom tidak dikenal', Array.isArray(debug.unknown) ? debug.unknown.join(', ') : debug.unknown);
    add('Kolom ganda', Array.isArray(debug.duplicates) ? debug.duplicates.join(', ') : debug.duplicates);
    add('Kolom diharapkan', Array.isArray(debug.expected) ? debug.expected.join(', ') : debug.expected);
    add('Ekstensi', debug.extension);
    add('Signature', Array.isArray(debug.signature) ? debug.signature.join(' ') : debug.signature);
    add('Alasan teknis', debug.reason);
    return lines.join('\n');
  }

  function setBusy(busy) {
    state.busy = busy;
    var controls = [dom.branchCode, dom.eximId, dom.startingId, dom.maxJv, dom.resetConfigBtn,
      dom.downloadTemplateBtn, dom.loadDemoBtn, dom.replaceFileBtn, dom.removeFileBtn, dom.fileInput,
      dom.validateBtn, dom.directAddRowBtn, dom.directSampleBtn, dom.directClearBtn,
      dom.newIdentityBtn, dom.identityCode, dom.identityName, dom.identitySaveBtn, dom.identityCancelBtn,
      dom.sourceExcelTab, dom.sourceDirectTab];
    controls.forEach(function (el) { if (el) el.disabled = busy; });
    var directInputs = dom.directTableBody ? dom.directTableBody.querySelectorAll('input, button') : [];
    for (var i = 0; i < directInputs.length; i++) directInputs[i].disabled = busy;
    dom.dropzone.classList.toggle('is-disabled', busy);
    dom.dropzone.setAttribute('aria-disabled', busy ? 'true' : 'false');
    dom.dropzone.tabIndex = busy ? -1 : 0;
    if (dom.cancelBtn) {
      dom.cancelBtn.hidden = !busy;
      dom.cancelBtn.disabled = false;
      dom.cancelBtn.textContent = 'Batalkan';
    }
    if (busy) {
      dom.generateBtn.disabled = true;
    } else {
      updateGenerateState();
    }
    updateValidateState();
  }

  function handleDirectInput(event) {
    var input = event.target;
    if (!input || !input.matches || !input.matches('input[data-field]')) return;
    var tr = input.closest('tr[data-row-index]');
    if (!tr) return;
    var rowIdx = Number(tr.getAttribute('data-row-index'));
    var colIdx = Number(input.getAttribute('data-col'));
    if (!state.directRows[rowIdx]) return;
    state.directRows[rowIdx][colIdx] = input.value;
    input.classList.remove('is-invalid');
    input.removeAttribute('aria-invalid');
    input.removeAttribute('title');
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    updateDirectFoot();
    updateValidateState();
  }

  function handleDirectClick(event) {
    var btn = event.target.closest ? event.target.closest('button[data-action="remove-direct-row"]') : null;
    if (!btn) return;
    var tr = btn.closest('tr[data-row-index]');
    if (!tr) return;
    var idx = Number(tr.getAttribute('data-row-index'));
    state.directRows.splice(idx, 1);
    if (!state.directRows.length) state.directRows.push(emptyDirectRow());
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
  }

  function handleDirectPaste(event) {
    var text = event.clipboardData ? event.clipboardData.getData('text/plain') : '';
    if (!text || (!/\t/.test(text) && !/\r?\n/.test(text))) return;
    var input = event.target;
    if (!input || !input.matches || !input.matches('input[data-field]')) return;
    var tr = input.closest('tr[data-row-index]');
    if (!tr) return;
    event.preventDefault();
    var startRow = Number(tr.getAttribute('data-row-index'));
    var startCol = Number(input.getAttribute('data-col'));
    var lines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
    if (lines.length && lines[lines.length - 1] === '') lines.pop();
    for (var r = 0; r < lines.length; r++) {
      var cells = lines[r].split('\t');
      var targetRow = startRow + r;
      while (state.directRows.length <= targetRow) state.directRows.push(emptyDirectRow());
      for (var c = 0; c < cells.length; c++) {
        var targetCol = startCol + c;
        if (targetCol >= DIRECT_FIELDS.length) break;
        state.directRows[targetRow][targetCol] = cells[c];
      }
    }
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
    showToast('Data ditempel ke tabel input langsung.');
  }

  function addDirectRow() {
    if (state.busy) return;
    state.directRows.push(emptyDirectRow());
    renderDirectTable();
    var rows = dom.directTableBody.querySelectorAll('tr');
    var last = rows[rows.length - 1];
    if (last) {
      var firstInput = last.querySelector('input');
      if (firstInput) firstInput.focus();
    }
  }

  function fillDirectSample() {
    if (state.busy) return;
    state.directRows = DEMO_ROWS.map(function (row) { return row.slice(); });
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
    addLog('DEMO', 'Contoh data diisi ke input langsung (7 JV / 15 baris). Tekan "Verifikasi Data" untuk memeriksa.', 'info', { quiet: true });
    showToast('Contoh data diisi. Tekan Verifikasi Data.');
  }

  function clearDirectInput() {
    if (state.busy) return;
    state.directRows = [emptyDirectRow(), emptyDirectRow(), emptyDirectRow()];
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
    showToast('Input langsung dikosongkan.');
  }

  /* ------------------------------------------------------------------ */
  /* Preview rendering                                                   */
  /* ------------------------------------------------------------------ */
  function hidePreviewCard() {
    if (dom.previewCard) dom.previewCard.hidden = true;
  }

  function showPreviewCard() {
    if (dom.previewCard) dom.previewCard.hidden = false;
  }

  function resetPreviewXml() {
    state.previewXmlHeader = '';
    state.previewXmlFooter = '';
    state.previewXmlJvs = [];
    state.previewXmlTotal = state.summary ? (state.summary.validJvs || 0) : 0;
    state.previewXmlLoaded = 0;
    state.previewXmlLoading = false;
    state.previewXmlReqId++;
    if (dom.xmlPreview) dom.xmlPreview.scrollTop = 0;
    updateXmlPager();
  }

  function resetPreviewIdle() {
    state.previewRows = [];
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.previewRowsReqId++;
    if (dom.previewDataBody) dom.previewDataBody.innerHTML = '';
    if (dom.previewDataWrap) dom.previewDataWrap.hidden = true;
    if (dom.previewDataEmpty) dom.previewDataEmpty.hidden = false;
    if (dom.previewPager) dom.previewPager.hidden = true;
    resetPreviewXml();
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
    if (state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating') return;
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

  function onPreviewScroll() {
    if (!dom.previewDataWrap || dom.previewDataWrap.hidden) return;
    if (state.previewLoading || !state.summary) return;
    if (state.previewLoaded >= state.previewTotal) return;
    var el = dom.previewDataWrap;
    if (el.scrollTop + el.clientHeight >= el.scrollHeight - 90) {
      requestPreviewRows(false);
    }
  }

  function updateXmlPager() {
    if (!dom.xmlPager) return;
    var has = !!state.summary && state.previewXmlTotal > 0;
    if (!has) {
      dom.xmlPager.hidden = true;
      return;
    }
    var loaded = Math.min(state.previewXmlLoaded, state.previewXmlTotal);
    var remaining = Math.max(0, state.previewXmlTotal - loaded);
    var loading = !!state.previewXmlLoading;
    var loadingMode = state.previewXmlLoading;
    dom.xmlPager.hidden = false;
    if (dom.xmlLoadedCount) dom.xmlLoadedCount.textContent = Core.formatInteger(loaded);
    if (dom.xmlTotalCount) dom.xmlTotalCount.textContent = Core.formatInteger(state.previewXmlTotal);
    if (dom.xmlLoadMoreBtn) {
      dom.xmlLoadMoreBtn.hidden = remaining <= 0;
      dom.xmlLoadMoreBtn.disabled = loading;
      dom.xmlLoadMoreBtn.textContent = loadingMode === 'more'
        ? 'Memuat…'
        : 'Muat ' + Core.formatInteger(Math.min(XML_PAGE_SIZE, remaining)) + ' JV lagi';
    }
    if (dom.xmlLoadAllBtn) {
      dom.xmlLoadAllBtn.hidden = remaining <= 0;
      dom.xmlLoadAllBtn.disabled = loading;
      dom.xmlLoadAllBtn.textContent = loadingMode === 'all' ? 'Memuat semua…' : 'Muat semua XML';
    }
    if (dom.xmlPagerActions) dom.xmlPagerActions.hidden = remaining <= 0;
    if (dom.xmlAllDone) dom.xmlAllDone.hidden = !(remaining === 0 && loaded > 0);
  }

  function requestPreviewXml(loadAll) {
    if (state.previewXmlLoading || !state.summary || !state.worker) return;
    if (state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating') return;
    var total = state.previewXmlTotal;
    if (!total || total <= 0) {
      updateXmlPager();
      return;
    }
    var remaining = total - state.previewXmlLoaded;
    if (remaining <= 0) return;
    var limit = loadAll ? remaining : Math.min(XML_PAGE_SIZE, remaining);
    state.previewXmlLoading = loadAll ? 'all' : 'more';
    var reqId = ++state.previewXmlReqId;
    updateXmlPager();
    renderXmlPreview();
    updatePreviewNote();
    var sent = postToWorker({
      type: 'preview',
      reqId: reqId,
      config: previewConfig(),
      offset: state.previewXmlLoaded,
      limit: limit
    });
    if (!sent) {
      state.previewXmlLoading = false;
      updateXmlPager();
      renderXmlPreview();
      updatePreviewNote();
    }
  }

  function handlePreviewXml(msg) {
    if (msg.reqId !== state.previewXmlReqId || !state.previewXmlLoading) return;
    var jvs = Array.isArray(msg.jvs) ? msg.jvs : [];
    var offset = Number(msg.offset) || 0;
    state.previewXmlLoading = false;
    if (typeof msg.total === 'number' && msg.total >= 0) {
      state.previewXmlTotal = msg.total;
    }
    if (offset === state.previewXmlLoaded) {
      if (offset === 0) {
        state.previewXmlHeader = msg.header || '';
        state.previewXmlFooter = msg.footer || Core.XML_FOOTER;
        state.previewXmlJvs = jvs.slice();
      } else {
        if (msg.header) state.previewXmlHeader = msg.header;
        if (msg.footer) state.previewXmlFooter = msg.footer;
        state.previewXmlJvs = state.previewXmlJvs.concat(jvs);
      }
      state.previewXmlLoaded = Math.min(state.previewXmlTotal, offset + jvs.length);
    }
    renderXmlPreview();
    updateXmlPager();
    updatePreviewNote();
    if (jvs.length && state.previewXmlLoaded < state.previewXmlTotal) {
      announce('Menampilkan ' + state.previewXmlLoaded + ' dari ' + state.previewXmlTotal + ' JV pada pratinjau XML.');
    } else if (jvs.length) {
      announce('Semua ' + state.previewXmlTotal + ' JV ditampilkan pada pratinjau XML.');
    }
  }

  function onXmlScroll() {
    if (state.previewTab !== 'xml' || !dom.xmlPreview) return;
    if (state.previewXmlLoading || !state.summary) return;
    if (state.previewXmlLoaded >= state.previewXmlTotal) return;
    var el = dom.xmlPreview;
    if (el.scrollTop + el.clientHeight >= el.scrollHeight - 90) {
      requestPreviewXml(false);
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
    if (!dom.xmlPreview) return;
    var pretty = !dom.prettyPrintToggle || dom.prettyPrintToggle.checked;
    if (dom.xmlPreviewMode) dom.xmlPreviewMode.textContent = pretty ? 'pretty print' : 'minified';
    var hasSummary = !!state.summary;
    var total = state.previewXmlTotal;
    if (!hasSummary || total <= 0) {
      dom.xmlPreview.innerHTML = '';
      var span = document.createElement('span');
      span.className = 'code-placeholder';
      span.textContent = hasSummary
        ? 'Tidak ada JV valid untuk dipratinjau.'
        : 'Verifikasi data untuk melihat pratinjau XML yang akan dihasilkan.';
      dom.xmlPreview.appendChild(span);
      if (dom.xmlPreviewMeta) dom.xmlPreviewMeta.textContent = '—';
      updatePreviewNote();
      return;
    }
    if (!state.previewXmlJvs.length) {
      dom.xmlPreview.innerHTML = '';
      var loadingSpan = document.createElement('span');
      loadingSpan.className = 'code-placeholder';
      loadingSpan.textContent = state.previewXmlLoading
        ? 'Memuat pratinjau XML…'
        : 'Belum ada JV valid untuk dipratinjau.';
      dom.xmlPreview.appendChild(loadingSpan);
      if (dom.xmlPreviewMeta) dom.xmlPreviewMeta.textContent = state.previewXmlLoading ? 'Memuat…' : '—';
      updatePreviewNote();
      return;
    }
    var xml = (state.previewXmlHeader || '') + state.previewXmlJvs.join('') + (state.previewXmlFooter || Core.XML_FOOTER);
    var display = pretty ? Core.prettyXml(xml) : xml;
    dom.xmlPreview.innerHTML = highlightXml(display);
    if (dom.xmlPreviewMeta) {
      dom.xmlPreviewMeta.textContent = state.previewXmlLoaded >= total
        ? Core.formatInteger(total) + ' JV · seluruh pratinjau'
        : Core.formatInteger(state.previewXmlLoaded) + ' dari ' + Core.formatInteger(total) + ' JV ditampilkan';
    }
    updatePreviewNote();
  }

  function updatePreviewNote() {
    if (!dom.previewNote) return;
    var span = dom.previewNote.querySelector('span');
    if (!span) return;
    if (!state.summary) {
      span.textContent = 'Pratinjau 8 baris dan 8 JV pertama tampil otomatis setelah verifikasi. Scroll area pratinjau untuk memuat data berikutnya.';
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
          ' baris. Scroll tabel untuk memuat otomatis, atau gunakan tombol muat bertahap / muat semua.';
      }
    } else {
      var xmlTotal = state.previewXmlTotal;
      var xmlLoaded = Math.min(state.previewXmlLoaded, xmlTotal);
      if (state.previewXmlLoading) {
        span.textContent = state.previewXmlLoading === 'all'
          ? 'Memuat seluruh ' + Core.formatInteger(xmlTotal) + ' JV ke pratinjau XML…'
          : 'Memuat ' + Math.min(XML_PAGE_SIZE, xmlTotal - xmlLoaded) + ' JV berikutnya ke pratinjau XML…';
      } else if (xmlLoaded >= xmlTotal && xmlTotal > 0) {
        span.textContent = 'Semua ' + Core.formatInteger(xmlTotal) + ' JV ditampilkan dalam pratinjau XML. File batch final ditulis minified dengan urutan tag identik.';
      } else if (xmlTotal > 0) {
        span.textContent = 'Menampilkan ' + Core.formatInteger(xmlLoaded) + ' dari ' + Core.formatInteger(xmlTotal) +
          ' JV pada pratinjau XML. Scroll area XML untuk memuat otomatis, atau gunakan tombol muat bertahap / muat semua.';
      } else {
        span.textContent = 'Tidak ada JV valid yang dapat dipratinjau.';
      }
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
    if (!isData && state.summary && state.previewXmlTotal > 0 &&
        state.previewXmlLoaded === 0 && !state.previewXmlLoading && !state.previewXmlJvs.length) {
      requestPreviewXml(false);
    } else {
      updateXmlPager();
      updatePreviewNote();
    }
  }

  /* ------------------------------------------------------------------ */
  /* Single-page section navigation + stepper                            */
  /* ------------------------------------------------------------------ */
  function sectionOffset() {
    var topbar = document.querySelector('.topbar');
    var topbarHeight = topbar ? topbar.offsetHeight : 62;
    var stepperWrap = document.querySelector('.stepper-wrap');
    var stepperHeight = stepperWrap
      ? stepperWrap.getBoundingClientRect().height
      : (dom.stepper ? dom.stepper.getBoundingClientRect().height : 0);
    return topbarHeight + stepperHeight + 18;
  }

  function scrollToSection(target, opts) {
    opts = opts || {};
    var number = typeof target === 'number' ? target : Number(target) || 1;
    number = Math.max(1, Math.min(3, number));
    var section = document.getElementById('page-' + number);
    if (!section) return;
    if (!opts.noScroll) {
      var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
      var top = section.getBoundingClientRect().top + window.scrollY - sectionOffset();
      window.scrollTo({ top: Math.max(0, top), behavior: reduce ? 'auto' : 'smooth' });
    }
    state.activeSection = number;
    updateStepper();
    if (number === 2) {
      updatePreviewPager();
      updateXmlPager();
      updatePreviewNote();
      updateValidateState();
    } else if (number === 3) {
      updatePlan();
      updateGenerateState();
    }
    if (!opts.silent) {
      announce('Bagian ' + number + ' dari 3: ' + ['Konfigurasi', 'Unggah dan Verifikasi', 'Ekspor'][number - 1] + '.');
    }
  }

  function updateActiveSectionFromScroll() {
    if (!dom.sections || !dom.sections.length) return;
    var marker = sectionOffset() + 6;
    var active = 1;
    for (var i = 0; i < dom.sections.length; i++) {
      var top = dom.sections[i].getBoundingClientRect().top;
      if (top <= marker) active = Number(dom.sections[i].getAttribute('data-section')) || (i + 1);
    }
    var doc = document.documentElement;
    if (window.innerHeight + window.scrollY >= (doc.scrollHeight || 0) - 2) {
      active = dom.sections.length;
    }
    if (active !== state.activeSection) {
      state.activeSection = active;
      updateStepper();
    }
  }

  function updateStepper() {
    var active = state.activeSection || 1;
    var done = {};
    if (active > 1) done[1] = true;
    if (state.summary && active > 2) done[2] = true;
    if (state.phase === 'done' && active === 3) done[3] = true;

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
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.previewRowsReqId++;
    resetSummaryUI();
    resetPreviewIdle();
    hidePreviewCard();
  }

  function invalidateValidatedForEdit() {
    if (!state.summary) return;
    clearTimeout(state.previewTimer);
    clearResult();
    resetSummaryState();
    resetValidationPanel();
    if (state.phase === 'ready' || state.phase === 'done') {
      state.phase = (state.source === 'direct' ? hasDirectData() : !!state.stagedFile) ? 'staged' : 'idle';
    }
    if (state.source === 'excel' && state.stagedFile) {
      showFileStaged({
        meta: state.stagedFile.meta,
        rowCount: state.stagedFile.rowCount,
        skippedRows: state.stagedFile.skippedRows
      });
    }
    if (state.source === 'direct') clearDirectMarks();
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
  }

  function resetSession(opts) {
    opts = opts || {};
    clearTimeout(state.previewTimer);
    clearResult();
    if (state.worker) {
      try { state.worker.postMessage({ type: 'clear' }); } catch (error) { /* ignore */ }
    }
    state.phase = 'idle';
    state.stagedFile = null;
    resetSummaryState();
    resetValidationPanel();
    if (state.source === 'excel') showUploadIdle();
    if (opts.clearDirect) {
      state.directRows = [emptyDirectRow(), emptyDirectRow(), emptyDirectRow()];
      renderDirectTable();
    }
    clearDirectMarks();
    resetProgress('Siap', 'idle');
    setBusy(false);
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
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
    state.stagedFile = null;
    resetSummaryState();
    resetValidationPanel();

    state.phase = 'parsing';
    showFilePending(file.name, file.size, fileKind(file.name));
    setBusy(true);
    addLog('SESI', 'Mulai membaca file template "' + file.name + '".', 'info');
    resetProgress(0, 'Membaca file…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    dom.fileInput.value = '';

    var sent = postToWorker({ type: 'parseFile', file: file });
    if (!sent) applyParseFailure('Worker tidak tersedia.', null);
  }

  function loadDemo() {
    if (state.busy) return;
    clearTimeout(state.previewTimer);
    clearResult();
    state.stagedFile = null;
    resetSummaryState();
    resetValidationPanel();

    state.phase = 'parsing';
    showFilePending('Contoh data AkuratXML', 0, 'DEMO');
    setBusy(true);
    addLog('SESI', 'Memuat data contoh jurnal (7 JV / 15 baris akun).', 'info');
    resetProgress(0, 'Menyiapkan data contoh…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();

    var sent = postToWorker({ type: 'loadDemo' });
    if (!sent) applyParseFailure('Worker tidak tersedia.', null);
  }

  function handleStaged(msg) {
    state.stagedFile = {
      meta: msg.meta || {},
      rowCount: msg.rowCount || 0,
      skippedRows: msg.skippedRows || 0
    };
    state.phase = 'staged';
    setBusy(false);
    showFileStaged(msg);
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    showToast('File siap diverifikasi. Tekan Verifikasi Data.');
    announce('File siap diverifikasi. Tekan tombol Verifikasi Data.');
  }

  function startValidation() {
    if (state.busy) return;
    if (!validateConfig()) {
      showToast('Perbaiki konfigurasi yang ditandai sebelum memverifikasi.');
      scrollToSection(1);
      return;
    }
    var runId = ++state.validationRunId;
    clearTimeout(state.previewTimer);
    clearResult();
    resetSummaryState();
    showValidationPanel();
    state.phase = 'validating';
    setBusy(true);
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();

    var sent;
    if (state.source === 'direct') {
      var rows = state.directRows.map(function (row) { return row.slice(); });
      var rowNumbers = [];
      for (var i = 0; i < rows.length; i++) rowNumbers.push(i + 1);
      addLog('VERIFIKASI', 'Memverifikasi ' + Core.formatInteger(countDirectRows()) + ' baris input langsung...', 'info');
      sent = postToWorker({
        type: 'validateDirect',
        runId: runId,
        rows: rows,
        rowNumbers: rowNumbers,
        meta: { name: 'Input langsung', type: 'direct', size: 0, sheetName: '' }
      });
    } else {
      if (!state.stagedFile) {
        showToast('Unggah file Excel template terlebih dahulu.');
        return;
      }
      addLog('VERIFIKASI', 'Memverifikasi file template "' + (state.stagedFile.meta.name || '') + '"...', 'info');
      sent = postToWorker({ type: 'validateFile', runId: runId });
    }
    if (!sent) {
      handleValidationError({ runId: runId, message: 'Worker tidak tersedia.' });
    }
  }

  function handleValidated(msg) {
    if (msg.runId !== state.validationRunId) return;
    clearTimeout(state.previewTimer);
    state.summary = msg.summary;
    state.meta = msg.summary.source || null;
    state.errors = msg.errors || [];
    state.previewRows = msg.previewRows || [];
    state.previewTotal = msg.summary.previewTotal || msg.summary.totalRows || state.previewRows.length;
    state.previewLoaded = state.previewRows.length;
    state.previewLoading = false;
    state.previewRowsReqId++;
    state.phase = 'ready';
    resetPreviewXml();
    setBusy(false);
    finishValidationPanel(msg.summary);
    renderSummary(true);
    renderPreviewData();
    showPreviewCard();
    renderXmlPreview();
    updatePlan();
    updateGenerateState();
    updateMaxJvRecommendation();
    updateStepper();
    updateValidateState();
    if (state.source === 'excel') showFileReady();
    else markDirectErrors();
    requestPreviewXml(false);
    saveSessionMeta();
    if (msg.log) addLog(msg.log.tag, msg.log.message, msg.log.tone);
    if (msg.summary.errorCount === 0) {
      showToast('Verifikasi selesai: ' + Core.formatInteger(msg.summary.validJvs) + ' JV valid.');
    } else {
      showToast('Verifikasi selesai: ' + Core.formatInteger(msg.summary.errorCount) + ' error ditemukan.');
    }
    announce('Verifikasi selesai. ' + msg.summary.validJvs + ' JV valid, ' + msg.summary.errorCount + ' error.');
  }

  function handleValidationError(msg) {
    if (msg.runId && msg.runId !== state.validationRunId) return;
    state.phase = (state.source === 'direct' ? hasDirectData() : !!state.stagedFile) ? 'staged' : 'idle';
    setBusy(false);
    failValidationPanel(msg.message || 'Verifikasi gagal.');
    if (state.source === 'excel') showFatalError('Verifikasi gagal', msg.message || 'Verifikasi gagal.', msg.debug || null);
    addLog('ERROR', msg.message || 'Verifikasi gagal.', 'error');
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    showToast('Verifikasi gagal. Periksa pesan error.');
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

  function applyParseFailure(message, debug) {
    state.phase = 'idle';
    state.stagedFile = null;
    clearResult();
    resetSummaryState();
    resetValidationPanel();
    showUploadIdle();
    showFatalError('File Excel tidak dapat diproses', message, debug || null);
    setBusy(false);
    addLog('ERROR', message, 'error');
    setProgress(state.lastPercent, 'Gagal memproses file', 'error');
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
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
    else if (msg.phase === 'validate') handleValidationError(msg);
    else applyParseFailure(msg.message || 'File gagal diproses.', msg.debug || null);
  }

  function startGenerate() {
    if (state.busy) return;
    if (!validateConfig()) {
      updateGenerateState();
      showToast('Perbaiki konfigurasi yang ditandai sebelum mengekspor.');
      scrollToSection(1);
      return;
    }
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
      filenameTemplate: 'Accurate5_JV_{tanggal}_{waktu}',
      meta: msg
    };
    setBusy(false);
    dom.resultMeta.textContent = Core.formatInteger(msg.jvCount) + ' JV · ' + Core.formatInteger(msg.batchCount) + ' file XML · ' +
      formatBytes(msg.zipBytes) + ' · siap diunduh';
    dom.resultBox.hidden = false;
    setProgress(100, 'Arsip ZIP selesai. Tekan Download untuk menyimpan.', 'done');
    updatePlan();
    updateGenerateState();
    updateStepper();
    saveResultMeta(msg);

    showToast('ZIP selesai dibuat: ' + Core.formatInteger(msg.batchCount) + ' file XML, ' + formatBytes(msg.zipBytes) + '. Tekan Download untuk menyimpan.');
    announce('Arsip ZIP selesai dibuat dan siap diunduh setelah menekan tombol Download.');
  }

  /* ------------------------------------------------------------------ */
  /* ZIP filename dialog + manual download                               */
  /* ------------------------------------------------------------------ */
  function zipNameContext() {
    var msg = state.zip && state.zip.meta ? state.zip.meta : {};
    return { jvCount: msg.jvCount || 0, batchCount: msg.batchCount || 0 };
  }

  function stripZipExtension(name) {
    return String(name == null ? '' : name).replace(/\.zip$/i, '');
  }

  function validateZipNameInput() {
    if (!dom.zipFileName) return null;
    var result = Core.validateZipFileName(dom.zipFileName.value, zipNameContext());
    if (dom.zipNameError) {
      dom.zipNameError.hidden = !!(result.ok);
      dom.zipNameError.textContent = result.ok ? '' : result.error;
    }
    if (dom.zipFileName) dom.zipFileName.setAttribute('aria-invalid', result.ok ? 'false' : 'true');
    if (dom.zipNamePreview) {
      dom.zipNamePreview.textContent = result.ok ? 'Nama file: ' + result.filename : 'Nama file belum valid.';
      dom.zipNamePreview.classList.toggle('is-invalid', !result.ok);
    }
    if (dom.zipDownloadConfirm) {
      dom.zipDownloadConfirm.disabled = !result.ok;
      dom.zipDownloadConfirm.hidden = !result.ok;
    }
    return result;
  }

  function openZipDownloadDialog() {
    if (!state.zip) return;
    if (!dom.zipNameDialog) {
      triggerDownload(state.zip.url, state.zip.filename);
      return;
    }
    if (dom.zipFileName) {
      dom.zipFileName.value = state.zip.filenameTemplate || stripZipExtension(state.zip.filename || 'Accurate5_JV_{tanggal}_{waktu}');
    }
    if (dom.zipNameMeta) {
      var msg = state.zip.meta || {};
      dom.zipNameMeta.textContent = Core.formatInteger(msg.jvCount || 0) + ' JV · ' + Core.formatInteger(msg.batchCount || 0) +
        ' file XML · ' + formatBytes(msg.zipBytes || (state.zip.blob && state.zip.blob.size) || 0);
    }
    validateZipNameInput();
    openDialog(dom.zipNameDialog);
    setTimeout(function () {
      if (dom.zipFileName) {
        dom.zipFileName.focus();
        dom.zipFileName.select();
      }
    }, 30);
  }

  function confirmZipDownload(event) {
    if (event) event.preventDefault();
    if (!state.zip) return;
    var check = validateZipNameInput();
    if (!check || !check.ok) {
      showToast('Perbaiki nama file ZIP terlebih dahulu.');
      if (dom.zipFileName) dom.zipFileName.focus();
      return;
    }
    var filename = check.filename;
    triggerDownload(state.zip.url, filename);
    state.zip.filename = filename;
    state.zip.filenameTemplate = stripZipExtension(dom.zipFileName ? dom.zipFileName.value : filename);
    dom.resultMeta.textContent = Core.formatInteger((state.zip.meta && state.zip.meta.jvCount) || 0) + ' JV · ' +
      Core.formatInteger((state.zip.meta && state.zip.meta.batchCount) || 0) + ' file XML · ' +
      formatBytes((state.zip.meta && state.zip.meta.zipBytes) || 0) + ' · diunduh sebagai ' + filename;
    addLog('UNDUH', 'Arsip ' + filename + ' diunduh dari ZIP yang sudah dibuat (' + formatBytes((state.zip.blob && state.zip.blob.size) || 0) + ').', 'ok', { quiet: true });
    saveResultMeta(Object.assign({}, state.zip.meta || {}, { filename: filename }));
    if (dom.zipNameDialog && dom.zipNameDialog.open) dom.zipNameDialog.close();
    else if (dom.zipNameDialog) dom.zipNameDialog.removeAttribute('open');
    showToast('Mengunduh ' + filename + '…');
    announce('Mengunduh ' + filename);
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
      exportedJvs: msg.jvCount
    };
    state.logWriteChain = state.logWriteChain.then(function () {
      return Storage.saveSession(record);
    }).then(function () {
      if (isSettingsOpen()) scheduleIdbRefresh();
    }).catch(function () { /* ignore */ });
  }

  function handleCancelled(msg) {
    if (state.phase === 'generating') {
      state.phase = 'ready';
      clearResult();
      setBusy(false);
      addLog('BATAL', 'Ekspor dibatalkan oleh pengguna. Tidak ada arsip yang dibuat; data tetap siap diproses ulang.', 'warn');
      setProgress(state.lastPercent, 'Dibatalkan', 'error');
      updatePlan();
      updateGenerateState();
      updateStepper();
      showToast('Ekspor dibatalkan. Data tetap tersimpan di memori sesi.');
      return;
    }
    if (state.phase === 'validating') {
      if (msg && msg.runId && msg.runId !== state.validationRunId) return;
      state.phase = (state.source === 'direct' ? hasDirectData() : !!state.stagedFile) ? 'staged' : 'idle';
      setBusy(false);
      failValidationPanel('Verifikasi dibatalkan oleh pengguna.');
      addLog('BATAL', 'Verifikasi dibatalkan oleh pengguna.', 'warn');
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      showToast('Verifikasi dibatalkan.');
      return;
    }
    if (state.phase === 'parsing') {
      state.phase = 'idle';
      state.stagedFile = null;
      resetSummaryState();
      resetValidationPanel();
      showUploadIdle();
      setBusy(false);
      resetProgress(0, 'Dibatalkan', 'error');
      addLog('BATAL', 'Pembacaan file dibatalkan oleh pengguna.', 'warn');
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      showToast('Pembacaan file dibatalkan.');
    }
  }

  function cancelOperation() {
    if (!state.busy) return;
    if (state.phase === 'generating' || state.phase === 'validating') {
      dom.cancelBtn.disabled = true;
      dom.cancelBtn.textContent = 'Membatalkan…';
      if (state.phase === 'generating') dom.progressLabel.textContent = 'Membatalkan…';
      postToWorker({ type: 'cancel' });
      return;
    }
    if (state.phase === 'parsing') {
      restartWorker();
      state.phase = 'idle';
      state.stagedFile = null;
      resetSummaryState();
      resetValidationPanel();
      showUploadIdle();
      setBusy(false);
      resetProgress(0, 'Dibatalkan', 'error');
      addLog('BATAL', 'Pembacaan file dibatalkan oleh pengguna. Tidak ada data yang disimpan.', 'warn');
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      showToast('Pembacaan file dibatalkan.');
    }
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
      ['CURRENCY', 'Opsional', 'Teks', 'IDR, USD, dll (3 huruf kapital). Kosongkan untuk <CURRENCYNAME/>.'],
      ['RATE', 'Opsional', 'Angka', '1 (default). Valas: PRIMEAMOUNT = GLAMOUNT / RATE.'],
      ['CUSTOMER_NO', 'Opsional', 'Teks', 'Boleh ditambahkan manual di kolom K; jika terisi dicetak <CUSTOMERNO>.'],
      [],
      ['Aturan wajib', '', '', 'Total DEBIT = total CREDIT untuk setiap JV_NUMBER, minimal 2 baris akun (1 debit dan 1 kredit).'],
      ['Data contoh', '', '', 'Gunakan tombol "Muat data contoh (7 JV)" di aplikasi untuk melihat contoh XML yang valid.']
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
  /* Error report + PDF                                                  */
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
      var affectedRows = (err.rows && err.rows.length > 1) ? err.rows.join(', ') : err.row;
      var cells = [affectedRows, err.jv || '—', err.field || '—', err.cell || '—', err.message];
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
      note += ' · menampilkan ' + Core.formatInteger(stored) + ' error pertama dari ' + Core.formatInteger(total) + ' (laporan PDF berisi ' + Core.formatInteger(stored) + ' error pertama)';
    } else {
      note += ' · laporan PDF berisi ' + Core.formatInteger(stored) + ' error';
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

  /** Convert arbitrary UI text into PDF-safe ASCII using Helvetica/WinAnsi. */
  function pdfAscii(value) {
    var s = String(value == null ? '' : value);
    s = s.replace(/\r\n?/g, '\n')
      .replace(/[\u2013\u2014]/g, '-')
      .replace(/[\u2018\u2019\u201A\u201B]/g, "'")
      .replace(/[\u201C\u201D\u201E\u201F]/g, '"')
      .replace(/\u2026/g, '...')
      .replace(/[\u2022\u25CF]/g, '-')
      .replace(/\u00A0/g, ' ')
      .replace(/\u2192/g, '->')
      .replace(/\u2265/g, '>=')
      .replace(/\u2264/g, '<=')
      .replace(/\u00D7/g, 'x')
      .replace(/\u00F7/g, '/')
      .replace(/\u00B1/g, '+/-');
    var out = '';
    for (var i = 0; i < s.length; i++) {
      var code = s.charCodeAt(i);
      if (code >= 32 && code <= 126) out += s.charAt(i);
      else if (code === 10) out += '\n';
      else if (code === 9) out += ' ';
      else out += '?';
    }
    return out;
  }

  function pdfEscape(value) {
    return pdfAscii(value)
      .replace(/\\/g, '\\\\')
      .replace(/\(/g, '\\(')
      .replace(/\)/g, '\\)');
  }

  function pdfCharWidth(ch) {
    var code = ch.charCodeAt(0);
    if (ch === ' ') return 0.278;
    if ('ilI.,:;!|\''.indexOf(ch) >= 0) return 0.26;
    if ('mwMW'.indexOf(ch) >= 0) return 0.86;
    if (code >= 65 && code <= 90) return 0.68;
    if (code >= 48 && code <= 57) return 0.556;
    if (code >= 97 && code <= 122) return 0.52;
    return 0.36;
  }

  function pdfMeasure(text, size, bold) {
    var s = pdfAscii(text);
    var width = 0;
    for (var i = 0; i < s.length; i++) width += pdfCharWidth(s.charAt(i));
    return width * size * (bold ? 1.06 : 1);
  }

  function pdfSplitLongWord(word, maxWidth, size, bold) {
    var pieces = [];
    var current = '';
    for (var i = 0; i < word.length; i++) {
      var ch = word.charAt(i);
      if (current && pdfMeasure(current + ch, size, bold) > maxWidth) {
        pieces.push(current);
        current = ch;
      } else {
        current += ch;
      }
    }
    if (current) pieces.push(current);
    return pieces.length ? pieces : [''];
  }

  function pdfWrap(value, maxWidth, size, bold) {
    var text = pdfAscii(value).replace(/\s+/g, ' ').trim();
    if (!text) return [''];
    var words = text.split(' ');
    var lines = [];
    var current = '';
    for (var i = 0; i < words.length; i++) {
      var word = words[i];
      var parts = pdfMeasure(word, size, bold) > maxWidth
        ? pdfSplitLongWord(word, maxWidth, size, bold)
        : [word];
      for (var p = 0; p < parts.length; p++) {
        var part = parts[p];
        if (!current) current = part;
        else if (pdfMeasure(current + ' ' + part, size, bold) <= maxWidth) current += ' ' + part;
        else {
          lines.push(current);
          current = part;
        }
      }
    }
    if (current) lines.push(current);
    return lines.length ? lines : [''];
  }

  function pdfDateTime(date) {
    var d = date || new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) + ' ' +
      pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
  }

  /**
   * Build a self-contained, multi-page A4 landscape PDF error report.
   * Each row includes row numbers, JV_NUMBER, column, cell, and the full message.
   */
  function buildErrorReportPdf() {
    var s = state.summary;
    var errors = state.errors || [];
    if (!s) return null;

    var PAGE_W = 842;
    var PAGE_H = 595;
    var MARGIN = 32;
    var CONTENT_W = PAGE_W - MARGIN * 2;
    var FOOTER_LINE_TOP = PAGE_H - 30;
    var CONTENT_BOTTOM = FOOTER_LINE_TOP - 10;
    var COLORS = {
      ink: [0.059, 0.090, 0.165],
      muted: [0.392, 0.455, 0.545],
      line: [0.886, 0.910, 0.941],
      soft: [0.973, 0.980, 0.988],
      white: [1, 1, 1],
      danger: [0.863, 0.149, 0.149]
    };
    var pages = [];
    var page = null;
    var generatedAt = new Date();

    function newPage() {
      page = { cmds: [] };
      pages.push(page);
      return page;
    }

    function add(cmd) { page.cmds.push(cmd); }

    function setFill(kind) {
      var c = COLORS[kind] || COLORS.ink;
      add(c[0].toFixed(3) + ' ' + c[1].toFixed(3) + ' ' + c[2].toFixed(3) + ' rg');
    }

    function setStroke(kind) {
      var c = COLORS[kind] || COLORS.line;
      add(c[0].toFixed(3) + ' ' + c[1].toFixed(3) + ' ' + c[2].toFixed(3) + ' RG');
    }

    function addRect(x, top, w, h, kind) {
      setFill(kind);
      add(x.toFixed(2) + ' ' + (PAGE_H - top - h).toFixed(2) + ' ' + w.toFixed(2) + ' ' + h.toFixed(2) + ' re f');
    }

    function addLine(x1, top1, x2, top2, kind, width) {
      setStroke(kind);
      add((width || 0.5).toFixed(2) + ' w ' +
        x1.toFixed(2) + ' ' + (PAGE_H - top1).toFixed(2) + ' m ' +
        x2.toFixed(2) + ' ' + (PAGE_H - top2).toFixed(2) + ' l S');
    }

    function addText(text, x, top, size, bold, kind) {
      var str = pdfEscape(text);
      if (!str) return;
      setFill(kind || 'ink');
      var baseline = PAGE_H - (top + size * 0.85);
      add('BT /' + (bold ? 'F2' : 'F1') + ' ' + size.toFixed(2) + ' Tf 1 0 0 1 ' +
        x.toFixed(2) + ' ' + baseline.toFixed(2) + ' Tm (' + str + ') Tj ET');
    }

    function addTextRight(text, rightX, top, size, bold, kind) {
      addText(text, rightX - pdfMeasure(text, size, bold), top, size, bold, kind);
    }

    var columns = [
      { label: 'No', width: 28 },
      { label: 'Baris', width: 62 },
      { label: 'JV_NUMBER', width: 112 },
      { label: 'Kolom', width: 92 },
      { label: 'Sel', width: 60 },
      { label: 'Pesan', width: 0 }
    ];
    var fixedWidth = 0;
    for (var ci = 0; ci < columns.length - 1; ci++) fixedWidth += columns[ci].width;
    columns[columns.length - 1].width = CONTENT_W - fixedWidth;

    function drawTableHeader(atTop) {
      var h = 22;
      addRect(MARGIN, atTop, CONTENT_W, h, 'ink');
      var x = MARGIN;
      for (var i = 0; i < columns.length; i++) {
        addText(columns[i].label, x + 4, atTop + 6, 8.2, true, 'white');
        x += columns[i].width;
      }
      return atTop + h;
    }

    function startContinuationPage() {
      newPage();
      addText('Laporan Error Verifikasi JV - lanjutan', MARGIN, 26, 10, true, 'ink');
      addTextRight('Dibuat: ' + pdfDateTime(generatedAt), PAGE_W - MARGIN, 28, 8, false, 'muted');
      return drawTableHeader(44);
    }

    newPage();
    addText('Laporan Error Verifikasi JV', MARGIN, 28, 16, true, 'ink');
    addText('AkuratXML - Accurate 5 Exim Builder', MARGIN, 49, 9, false, 'muted');
    addTextRight('Dibuat: ' + pdfDateTime(generatedAt), PAGE_W - MARGIN, 31, 8.5, false, 'muted');
    addLine(MARGIN, 66, PAGE_W - MARGIN, 66, 'line', 1);

    var meta = state.meta || s.source || {};
    var sourceLabel = meta.name || (meta.type === 'direct' ? 'Input langsung' : 'Tidak diketahui');
    if (meta.type === 'excel' && meta.sheetName) sourceLabel += ' (sheet ' + meta.sheetName + ')';
    var summaryTexts = [
      'Sumber data: ' + sourceLabel,
      'Ringkasan: ' + Core.formatInteger(s.totalRows) + ' baris | ' + Core.formatInteger(s.totalJvs) + ' JV | ' +
        Core.formatInteger(s.validJvs) + ' JV valid | ' + Core.formatInteger(s.invalidJvs) + ' JV bermasalah | ' +
        Core.formatInteger(s.errorCount) + ' error',
      'Tindakan: perbaiki seluruh data bermasalah lalu jalankan Verifikasi Data ulang. Ekspor dikunci sampai tidak ada error.'
    ];
    if (s.errorCount > errors.length) {
      summaryTexts.push('Catatan: laporan ini memuat ' + Core.formatInteger(errors.length) + ' error pertama dari total ' +
        Core.formatInteger(s.errorCount) + ' error.');
    }
    var summaryLines = [];
    for (var st = 0; st < summaryTexts.length; st++) {
      summaryLines = summaryLines.concat(pdfWrap(summaryTexts[st], CONTENT_W - 20, 8.5, false));
    }
    var summaryTop = 78;
    var summaryH = summaryLines.length * 11.5 + 16;
    addRect(MARGIN, summaryTop, CONTENT_W, summaryH, 'soft');
    setStroke('line');
    add((MARGIN).toFixed(2) + ' ' + (PAGE_H - summaryTop - summaryH).toFixed(2) + ' ' +
      CONTENT_W.toFixed(2) + ' ' + summaryH.toFixed(2) + ' re S');
    for (var sl = 0; sl < summaryLines.length; sl++) {
      addText(summaryLines[sl], MARGIN + 10, summaryTop + 8 + sl * 11.5, 8.5, false, 'ink');
    }

    var topY = summaryTop + summaryH + 12;
    topY = drawTableHeader(topY);

    var ROW_FONT = 8.2;
    var LINE_H = 10.4;
    var PAD = 4;
    var ROW_PAD_Y = 4;

    for (var ei = 0; ei < errors.length; ei++) {
      var err = errors[ei] || {};
      var affectedRows = (err.rows && err.rows.length > 1) ? err.rows.join(', ') : String(err.row == null ? '' : err.row);
      var values = [
        String(ei + 1),
        affectedRows || '-',
        err.jv || '-',
        err.field || '-',
        err.cell || '-',
        err.message || ''
      ];
      var wrapped = [];
      for (var wk = 0; wk < columns.length; wk++) {
        wrapped.push(pdfWrap(values[wk], columns[wk].width - PAD * 2, ROW_FONT, false));
      }
      var maxLines = 1;
      for (var ml = 0; ml < wrapped.length; ml++) maxLines = Math.max(maxLines, wrapped[ml].length);
      var lineOffset = 0;
      var shaded = (ei % 2 === 1);
      while (lineOffset < maxLines) {
        var available = CONTENT_BOTTOM - topY;
        var fit = Math.floor((available - ROW_PAD_Y * 2) / LINE_H);
        if (fit < 1) {
          topY = startContinuationPage();
          continue;
        }
        var drawCount = Math.min(maxLines - lineOffset, fit);
        var rowH = drawCount * LINE_H + ROW_PAD_Y * 2;
        if (shaded) addRect(MARGIN, topY, CONTENT_W, rowH, 'soft');
        addLine(MARGIN, topY + rowH, PAGE_W - MARGIN, topY + rowH, 'line', 0.5);
        var x = MARGIN;
        for (var col = 0; col < columns.length; col++) {
          var lines = wrapped[col];
          if (lineOffset > 0 && col < columns.length - 1) {
            if (lines[0]) addText(lines[0], x + PAD, topY + ROW_PAD_Y, ROW_FONT, false, 'ink');
          } else {
            for (var li = 0; li < drawCount; li++) {
              var lineText = lines[lineOffset + li] || '';
              if (lineText) addText(lineText, x + PAD, topY + ROW_PAD_Y + li * LINE_H, ROW_FONT, false, 'ink');
            }
          }
          x += columns[col].width;
        }
        topY += rowH;
        lineOffset += drawCount;
        if (lineOffset < maxLines) topY = startContinuationPage();
      }
    }

    var totalPages = pages.length;
    for (var pi = 0; pi < totalPages; pi++) {
      page = pages[pi];
      addLine(MARGIN, FOOTER_LINE_TOP, PAGE_W - MARGIN, FOOTER_LINE_TOP, 'line', 0.5);
      addText('AkuratXML | Laporan Error Verifikasi JV | ' + pdfDateTime(generatedAt), MARGIN, PAGE_H - 24, 8, false, 'muted');
      addTextRight('Halaman ' + (pi + 1) + ' dari ' + totalPages, PAGE_W - MARGIN, PAGE_H - 24, 8, false, 'muted');
    }

    var objects = [];
    var kids = [];
    for (var k = 0; k < totalPages; k++) kids.push((5 + k * 2) + ' 0 R');
    objects.push('<< /Type /Catalog /Pages 2 0 R >>');
    objects.push('<< /Type /Pages /Kids [' + kids.join(' ') + '] /Count ' + totalPages + ' >>');
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
    for (var p = 0; p < totalPages; p++) {
      var contentObj = 6 + p * 2;
      var streamData = pages[p].cmds.join('\n') + '\n';
      objects.push('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' + PAGE_W + ' ' + PAGE_H +
        '] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ' + contentObj + ' 0 R >>');
      objects.push('<< /Length ' + streamData.length + ' >>\nstream\n' + streamData + 'endstream');
    }

    var pdf = '%PDF-1.4\n';
    var offsets = [];
    for (var oi = 0; oi < objects.length; oi++) {
      offsets.push(pdf.length);
      pdf += (oi + 1) + ' 0 obj\n' + objects[oi] + '\nendobj\n';
    }
    var xrefPos = pdf.length;
    pdf += 'xref\n0 ' + (objects.length + 1) + '\n0000000000 65535 f \n';
    for (var xi = 0; xi < offsets.length; xi++) {
      pdf += ('0000000000' + offsets[xi]).slice(-10) + ' 00000 n \n';
    }
    pdf += 'trailer\n<< /Size ' + (objects.length + 1) + ' /Root 1 0 R >>\nstartxref\n' + xrefPos + '\n%%EOF\n';
    return new Blob([pdf], { type: 'application/pdf' });
  }

  function downloadErrorsPdf() {
    if (!state.summary || !state.errors.length) return;
    try {
      var blob = buildErrorReportPdf();
      var url = URL.createObjectURL(blob);
      var filename = 'Laporan_Error_JV_' + nowStamp() + '.pdf';
      triggerDownload(url, filename);
      setTimeout(function () { try { URL.revokeObjectURL(url); } catch (error) { /* ignore */ } }, 10000);
      addLog('LAPORAN', 'Laporan error diunduh: ' + filename + ' (' + Core.formatInteger(state.errors.length) + ' baris' +
        (state.summary.errorCount > state.errors.length ? ' dari total ' + Core.formatInteger(state.summary.errorCount) + ' error' : '') + ').', 'info');
      showToast('Laporan error diunduh (PDF).');
    } catch (error) {
      addLog('ERROR', 'Gagal membuat laporan error PDF: ' + (error && error.message ? error.message : String(error)), 'error');
      showToast('Gagal membuat laporan error PDF.');
    }
  }
  /* ------------------------------------------------------------------ */
  /* Theme engine (accent shuffle, sky clock, palette, dark/light/auto)  */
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
    var fb = fallback === undefined ? '#0F766E' : fallback;
    return String(fb || '').toUpperCase();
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

  function hexToHsl(hex) {
    var c = hexToRgb(hex);
    var r = c.r / 255;
    var g = c.g / 255;
    var b = c.b / 255;
    var max = Math.max(r, g, b);
    var min = Math.min(r, g, b);
    var h = 0;
    var s = 0;
    var l = (max + min) / 2;
    if (max !== min) {
      var d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    return { h: h * 360, s: s * 100, l: l * 100 };
  }

  function hslToHex(h, s, l) {
    h = ((h % 360) + 360) % 360;
    s = Math.max(0, Math.min(100, s)) / 100;
    l = Math.max(0, Math.min(100, l)) / 100;
    var c = (1 - Math.abs(2 * l - 1)) * s;
    var x = c * (1 - Math.abs((h / 60) % 2 - 1));
    var m = l - c / 2;
    var r = 0;
    var g = 0;
    var b = 0;
    if (h < 60) { r = c; g = x; }
    else if (h < 120) { r = x; g = c; }
    else if (h < 180) { g = c; b = x; }
    else if (h < 240) { g = x; b = c; }
    else if (h < 300) { r = x; b = c; }
    else { r = c; b = x; }
    return rgbToHex((r + m) * 255, (g + m) * 255, (b + m) * 255);
  }

  function buildPalette(accent, theme) {
    var base = hexToHsl(accent);
    var offsets = [0, 32, -32, 64, -64, 110, -110, 160];
    var satOffsets = [0, 4, -4, 2, -2, 6, -6, 0];
    var lightOffsets = theme === 'dark' ? [0, 6, 4, 8, 2, 10, 6, 4] : [0, 4, -2, 6, -4, 8, -6, 2];
    return offsets.map(function (offset, i) {
      if (i === 0) return accent;
      var h = base.h + offset;
      var s = Math.max(35, Math.min(82, base.s + satOffsets[i]));
      var l = Math.max(theme === 'dark' ? 42 : 30, Math.min(theme === 'dark' ? 72 : 58, base.l + lightOffsets[i]));
      return hslToHex(h, s, l);
    });
  }

  function computeSkyAccent(date) {
    var d = date || new Date();
    var minutes = d.getHours() * 60 + d.getMinutes();
    var bands = [
      { from: 0, to: 270, color: '#312E81', name: 'Langit malam', desc: 'Indigo gelap dini hari', theme: 'dark' },
      { from: 270, to: 390, color: '#7C3AED', name: 'Fajar', desc: 'Ungu lembut menjelang matahari terbit', theme: 'dark' },
      { from: 390, to: 480, color: '#C2410C', name: 'Matahari terbit', desc: 'Jingga hangat pagi hari', theme: 'light' },
      { from: 480, to: 660, color: '#0369A1', name: 'Pagi', desc: 'Biru langit pagi yang tenang', theme: 'light' },
      { from: 660, to: 900, color: '#0284C7', name: 'Siang', desc: 'Biru langit cerah', theme: 'light' },
      { from: 900, to: 1020, color: '#B45309', name: 'Sore', desc: 'Keemasan cahaya sore', theme: 'light' },
      { from: 1020, to: 1200, color: '#BE185D', name: 'Senja', desc: 'Merah jambu senja', theme: 'dark' },
      { from: 1200, to: 1260, color: '#4338CA', name: 'Malam', desc: 'Biru indigo awal malam', theme: 'dark' },
      { from: 1260, to: 1440, color: '#312E81', name: 'Malam', desc: 'Indigo gelap malam', theme: 'dark' }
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
      theme: band.theme,
      themeLabel: band.theme === 'dark' ? 'Gelap' : 'Terang',
      time: pad2(d.getHours()) + ':' + pad2(d.getMinutes())
    };
  }

  function normalizeBranch(raw, index) {
    raw = raw || {};
    var code = String(raw.code != null ? raw.code : (raw.branchCode || '')).trim();
    var name = String(raw.name != null ? raw.name : (raw.branchName || '')).trim();
    return {
      id: String(raw.id || 'branch-' + (index + 1)),
      code: code,
      name: name
    };
  }

  function normalizeSettings(raw) {
    raw = raw || {};
    var mode = raw.themeMode === 'dark' || raw.themeMode === 'light' || raw.themeMode === 'auto' ? raw.themeMode : 'auto';
    var branches = Array.isArray(raw.branches) ? raw.branches.map(normalizeBranch).filter(function (b) { return b.code; }) : [];
    if (!branches.length) {
      var fallbackCode = String(raw.branchCode || DEFAULT_BRANCH_CODE).trim() || DEFAULT_BRANCH_CODE;
      branches = [{ id: DEFAULT_BRANCH_ID, code: fallbackCode, name: String(raw.branchName || '').trim() }];
    }
    var seen = {};
    branches.forEach(function (b, i) {
      if (!b.id || seen[b.id]) {
        var n = i + 1;
        while (seen['branch-' + n]) n++;
        b.id = 'branch-' + n;
      }
      seen[b.id] = true;
    });
    var defaultId = String(raw.defaultBranchId || '');
    var def = branches.filter(function (b) { return b.id === defaultId; })[0] || branches[0];
    defaultId = def.id;
    var accent = normalizeHex(raw.accent, DEFAULT_SETTINGS.accent);
    var bag = Array.isArray(raw.accentBag) ? raw.accentBag.map(function (c) { return normalizeHex(c, ''); }).filter(Boolean) : [];
    var lastAccent = raw.lastAccent ? normalizeHex(raw.lastAccent, accent) : accent;
    return {
      themeMode: mode,
      accent: accent,
      skyAccent: !!raw.skyAccent,
      accentBag: bag,
      lastAccent: lastAccent,
      branches: branches,
      defaultBranchId: defaultId,
      branchCode: def.code,
      branchName: def.name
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

    var palette = buildPalette(accent, theme);
    palette.forEach(function (color, i) {
      var n = i + 1;
      var ink = dark ? mixHex(color, '#FFFFFF', 0.72) : mixHex(color, '#000000', 0.78);
      var pSoft = mixHex(color, surface, dark ? 0.20 : 0.08);
      var pBorder = mixHex(color, surface, dark ? 0.46 : 0.32);
      root.style.setProperty('--palette-' + n, color);
      root.style.setProperty('--palette-' + n + '-ink', ink);
      root.style.setProperty('--palette-' + n + '-soft', pSoft);
      root.style.setProperty('--palette-' + n + '-border', pBorder);
    });
    return accent;
  }

  function renderPalettePreview(accent, theme) {
    if (!dom.palettePreview) return;
    var palette = buildPalette(accent, theme);
    dom.palettePreview.innerHTML = '';
    palette.forEach(function (color, i) {
      var chip = document.createElement('span');
      chip.className = 'palette-chip';
      chip.title = PALETTE_WIDGET_LABELS[i] + ' · ' + color;
      var dot = document.createElement('i');
      dot.style.background = color;
      var label = document.createElement('span');
      label.textContent = PALETTE_WIDGET_LABELS[i];
      chip.appendChild(dot);
      chip.appendChild(label);
      dom.palettePreview.appendChild(chip);
    });
  }

  function updateAccentIndicators(settings, accent, sky) {
    if (dom.accentCurrentDot) dom.accentCurrentDot.style.background = accent;
    if (dom.accentCurrentHex) dom.accentCurrentHex.textContent = accent;
    if (dom.settingAccentColor) dom.settingAccentColor.value = accent;
    if (dom.skyDescription) {
      if (settings.skyAccent) {
        dom.skyDescription.textContent = 'Aktif · ' + sky.name + ' (' + sky.time + ') — ' + sky.desc + '. Mode ' + sky.themeLabel + ' dan palet widget mengikuti langit.';
      } else {
        dom.skyDescription.textContent = 'Warna aksen dan mode aplikasi mengikuti jam perangkat Anda saat diaktifkan.';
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

  function updateSkyModeUI(settings) {
    var sky = computeSkyAccent(new Date());
    var locked = !!settings.skyAccent;
    var mode = locked ? sky.theme : settings.themeMode;
    if (dom.themeRadios) {
      for (var i = 0; i < dom.themeRadios.length; i++) {
        dom.themeRadios[i].disabled = locked;
        dom.themeRadios[i].checked = dom.themeRadios[i].value === mode;
      }
    }
    if (dom.themeModeGroup) dom.themeModeGroup.classList.toggle('is-locked', locked);
    if (dom.themeModeLock) dom.themeModeLock.hidden = !locked;
    if (dom.themeModeHint) {
      if (locked) {
        dom.themeModeHint.innerHTML = 'Mode dikunci mengikuti warna langit saat ini: <strong>' + sky.themeLabel + '</strong> (' + sky.name + ', ' + sky.time + ').';
      } else if (mode === 'dark') {
        dom.themeModeHint.innerHTML = 'Mode <strong>Gelap</strong> aktif. Tampilan gelap digunakan di semua halaman.';
      } else if (mode === 'light') {
        dom.themeModeHint.innerHTML = 'Mode <strong>Terang</strong> aktif. Tampilan terang digunakan di semua halaman.';
      } else {
        dom.themeModeHint.innerHTML = 'Mode <strong>Otomatis</strong> mengikuti preferensi tema sistem operasi Anda.';
      }
    }
  }

  function persistSettingsSilently(settings) {
    if (!Storage || !Storage.supported()) return;
    Storage.saveSettings(settings).catch(function () { /* keep the live theme even if storage is unavailable */ });
  }

  function handleSkyTick() {
    var current = (isSettingsOpen() && state.draftSettings) ? state.draftSettings : (state.savedSettings || state.settings);
    if (!current || !current.skyAccent) return;
    var sky = computeSkyAccent(new Date());
    if (current.themeMode !== sky.theme) {
      current.themeMode = sky.theme;
      if (!isSettingsOpen()) {
        state.settings.themeMode = sky.theme;
        if (state.savedSettings) state.savedSettings.themeMode = sky.theme;
        persistSettingsSilently(state.settings);
      }
    }
    applyTheme(current, { keepTimer: true });
  }

  function ensureSkyTimer(enabled) {
    if (enabled && !state.skyTimer) {
      state.skyTimer = setInterval(handleSkyTick, 60000);
    } else if (!enabled && state.skyTimer) {
      clearInterval(state.skyTimer);
      state.skyTimer = null;
    }
  }

  function applyTheme(settings, opts) {
    opts = opts || {};
    var normalized = normalizeSettings(settings);
    state.activeThemeSettings = settings || normalized;
    var now = new Date();
    var sky = computeSkyAccent(now);
    var mode = normalized.skyAccent ? sky.theme : normalized.themeMode;
    var theme = effectiveTheme(mode);
    var root = document.documentElement;
    root.dataset.themeMode = mode;
    root.dataset.skyAccent = normalized.skyAccent ? 'true' : 'false';
    root.dataset.theme = theme;
    root.style.colorScheme = theme;
    var accent = normalized.skyAccent ? sky.color : normalized.accent;
    accent = applyAccent(accent, theme);
    updateAccentIndicators(normalized, accent, sky);
    renderPalettePreview(accent, theme);
    updateSkyModeUI(normalized);
    var meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', theme === 'dark' ? '#0B1220' : accent);
    if (!opts.keepTimer) ensureSkyTimer(normalized.skyAccent);
  }

  function shuffleArray(list) {
    var arr = list.slice();
    for (var i = arr.length - 1; i > 0; i--) {
      var j = Math.floor(Math.random() * (i + 1));
      var tmp = arr[i];
      arr[i] = arr[j];
      arr[j] = tmp;
    }
    return arr;
  }

  function nextShuffledAccent(settings) {
    var palette = ACCENT_PALETTE.map(function (p) { return p.color; });
    var bag = (settings.accentBag || []).map(function (c) { return normalizeHex(c, ''); }).filter(function (c, i, arr) {
      return c && palette.indexOf(c) !== -1 && arr.indexOf(c) === i;
    });
    var last = normalizeHex(settings.lastAccent || settings.accent, '');
    if (!bag.length) bag = shuffleArray(palette);
    var pick = bag.shift();
    if (last && pick === last && bag.length) {
      var alt = bag.shift();
      bag.push(pick);
      pick = alt;
    }
    return { accent: pick, accentBag: bag, lastAccent: pick };
  }

  function applyShuffledAccentOnOpen(settings) {
    var next = cloneSettings(settings);
    var shuffled = nextShuffledAccent(next);
    next.accent = shuffled.accent;
    next.accentBag = shuffled.accentBag;
    next.lastAccent = shuffled.lastAccent;
    if (next.skyAccent) next.themeMode = computeSkyAccent(new Date()).theme;
    return next;
  }

  function renderAccentSwatches() {
    if (!dom.accentSwatches) return;
    dom.accentSwatches.innerHTML = '';
    ACCENT_PALETTE.forEach(function (item) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'swatch';
      btn.setAttribute('data-color', item.color);
      btn.style.setProperty('--swatch', item.color);
      btn.setAttribute('aria-label', item.name);
      btn.setAttribute('title', item.name + ' · ' + item.color);
      btn.setAttribute('aria-pressed', 'false');
      dom.accentSwatches.appendChild(btn);
    });
  }

  /* ------------------------------------------------------------------ */
  /* Settings dialog, branch identities, IndexedDB summary & reset       */
  /* ------------------------------------------------------------------ */
  function isSettingsOpen() {
    return !!(dom.settingsDialog && (dom.settingsDialog.open || dom.settingsDialog.hasAttribute('open')));
  }

  function getDraftSettings() {
    if (!state.draftSettings) state.draftSettings = cloneSettings(state.savedSettings || state.settings || DEFAULT_SETTINGS);
    return state.draftSettings;
  }

  function setSettingsCategory(category) {
    var target = category || 'branch';
    if (dom.settingsNavItems) {
      dom.settingsNavItems.forEach(function (btn) {
        var active = btn.getAttribute('data-settings-cat') === target;
        btn.classList.toggle('is-active', active);
        btn.setAttribute('aria-selected', active ? 'true' : 'false');
        btn.tabIndex = active ? 0 : -1;
      });
    }
    if (dom.settingsPanes) {
      dom.settingsPanes.forEach(function (pane) {
        var active = pane.getAttribute('data-settings-pane') === target;
        pane.classList.toggle('is-active', active);
        pane.hidden = !active;
      });
    }
    if (dom.settingsDialog) dom.settingsDialog.setAttribute('data-active-category', target);
    if (dom.settingsBody) dom.settingsBody.scrollTop = 0;
  }

  function updateSettingsAutoStatus(text, tone) {
    if (!dom.settingsAutoStatus) return;
    dom.settingsAutoStatus.dataset.tone = tone || 'saved';
    var label = dom.settingsAutoStatus.querySelector('span');
    if (label) label.textContent = text || 'Tersimpan otomatis';
    else dom.settingsAutoStatus.textContent = text || 'Tersimpan otomatis';
  }

  function scheduleSettingsSave(opts) {
    opts = opts || {};
    if (!isSettingsOpen()) return;
    clearTimeout(state.settingsSaveTimer);
    updateSettingsAutoStatus('Menyimpan perubahan…', 'saving');
    state.settingsSaveTimer = setTimeout(function () {
      state.settingsSaveTimer = null;
      saveDraftSettings(opts).catch(function () { /* status is updated inside saveDraftSettings */ });
    }, opts.immediate ? 0 : 220);
  }

  function applySavedSettingsToWorkspace(next) {
    var previous = state.savedSettings || state.settings || DEFAULT_SETTINGS;
    state.settings = cloneSettings(next);
    state.savedSettings = cloneSettings(next);
    applyTheme(state.settings);

    var currentCode = dom.branchCode ? dom.branchCode.value.trim() : '';
    var currentBranch = (next.branches || []).filter(function (b) { return b.code === currentCode; })[0];
    var defaultChanged = next.defaultBranchId !== previous.defaultBranchId || next.branchCode !== previous.branchCode;
    var branchChanged = defaultChanged || !currentBranch;
    if (branchChanged) {
      populateBranchSelect(next.branchCode);
      onConfigChanged();
    } else {
      populateBranchSelect(currentCode);
      state.settings.branchCode = currentBranch.code;
      state.settings.branchName = currentBranch.name || '';
      validateConfig();
      updateIdentityMeta();
      updatePlan();
      updateGenerateState();
    }
    updateBranchPreview();
  }

  async function saveDraftSettings(opts) {
    opts = opts || {};
    if (!state.draftSettings) return { persisted: false, error: '' };
    var next = normalizeSettings(readDraftAppearance());
    state.draftSettings = next;
    var seq = ++state.settingsSaveSeq;
    var run = async function () {
      var persisted = false;
      var error = '';
      if (Storage && Storage.supported()) {
        try {
          await Storage.saveSettings(next);
          persisted = true;
          state.storageReady = true;
          state.storageError = '';
        } catch (err) {
          error = err && err.message ? err.message : String(err);
          state.storageError = error;
        }
      } else {
        error = state.storageError || 'IndexedDB tidak tersedia';
      }
      if (seq === state.settingsSaveSeq) {
        state.settingsSaveFailed = !persisted;
        applySavedSettingsToWorkspace(next);
        updateSettingsAutoStatus(persisted ? 'Tersimpan otomatis' : 'Hanya sesi ini', persisted ? 'saved' : 'warn');
        if (opts.log) {
          addLog('PENGATURAN',
            'Pengaturan otomatis disimpan: ' + next.branches.length + ' identitas cabang (default [' + next.branchCode + ', ' + (next.branchName || '-') + ']), tema ' + next.themeMode +
            (next.skyAccent ? ' (aksen langit)' : ' (aksen ' + next.accent + ')') + '.',
            persisted ? 'ok' : 'warn', { quiet: true });
        }
        if (isSettingsOpen() && opts.refreshIdb !== false) scheduleIdbRefresh();
      }
      return { persisted: persisted, error: error };
    };
    state.settingsSavePromise = state.settingsSavePromise.then(run, run);
    return state.settingsSavePromise;
  }

  function bumpElement(el) {
    if (!el) return;
    el.classList.remove('is-bumped');
    void el.offsetWidth;
    el.classList.add('is-bumped');
    setTimeout(function () { el.classList.remove('is-bumped'); }, 560);
  }

  function updateBranchPreview() {
    if (!dom.settingBranchPreview) return;
    var draft = state.draftSettings || state.savedSettings || state.settings;
    var branches = (draft && draft.branches) || [];
    var def = branches.filter(function (b) { return b.id === draft.defaultBranchId; })[0] || branches[0];
    dom.settingBranchPreview.textContent = '[' + (def ? def.code : '…') + ', ' + (def && def.name ? def.name : '-') + ']';
  }

  function showBranchFormError(message) {
    if (!dom.branchFormError) return;
    dom.branchFormError.hidden = !message;
    dom.branchFormError.textContent = message || '';
    if (message && dom.branchFormCode) dom.branchFormCode.setAttribute('aria-invalid', 'true');
  }

  function resetBranchForm() {
    state.editingBranchId = null;
    if (dom.branchFormCode) dom.branchFormCode.value = '';
    if (dom.branchFormName) dom.branchFormName.value = '';
    if (dom.branchFormCode) dom.branchFormCode.removeAttribute('aria-invalid');
    showBranchFormError('');
    if (dom.branchFormTitle) dom.branchFormTitle.textContent = 'Tambah Identitas Cabang';
    if (dom.branchSaveBtn) dom.branchSaveBtn.innerHTML = '<svg class="icon" aria-hidden="true"><use href="#i-plus"/></svg><span>Tambah</span>';
    if (dom.branchCancelEditBtn) dom.branchCancelEditBtn.hidden = true;
  }

  function renderBranchTable() {
    if (!dom.branchTableBody) return;
    var draft = getDraftSettings();
    var branches = draft.branches || [];
    dom.branchTableBody.innerHTML = '';
    var table = dom.branchTableBody.closest('table');
    if (table) table.hidden = !branches.length;
    if (dom.branchEmpty) dom.branchEmpty.hidden = branches.length > 0;
    if (dom.branchCountPill) dom.branchCountPill.textContent = branches.length + ' identitas';
    if (dom.settingsNavBranchCount) dom.settingsNavBranchCount.textContent = String(branches.length);

    branches.forEach(function (b) {
      var tr = document.createElement('tr');
      tr.setAttribute('data-id', b.id);
      if (b.id === draft.defaultBranchId) tr.className = 'is-default';

      var tdDefault = document.createElement('td');
      var defaultBtn = document.createElement('button');
      defaultBtn.type = 'button';
      defaultBtn.className = 'branch-default-btn';
      defaultBtn.setAttribute('data-action', 'default');
      defaultBtn.setAttribute('data-id', b.id);
      var isDefault = b.id === draft.defaultBranchId;
      defaultBtn.setAttribute('aria-pressed', isDefault ? 'true' : 'false');
      defaultBtn.title = isDefault ? 'Identitas default aktif' : 'Jadikan identitas default';
      defaultBtn.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-star"/></svg><span>' + (isDefault ? 'Default' : 'Pilih') + '</span>';
      tdDefault.appendChild(defaultBtn);
      tr.appendChild(tdDefault);

      var tdCode = document.createElement('td');
      tdCode.className = 'mono cell-strong';
      tdCode.textContent = b.code;
      tr.appendChild(tdCode);

      var tdName = document.createElement('td');
      tdName.textContent = b.name || '—';
      if (!b.name) tdName.className = 'cell-zero';
      tr.appendChild(tdName);

      var tdActions = document.createElement('td');
      tdActions.className = 'num branch-actions';
      var editBtn = document.createElement('button');
      editBtn.type = 'button';
      editBtn.className = 'icon-btn branch-action-btn';
      editBtn.setAttribute('data-action', 'edit');
      editBtn.setAttribute('data-id', b.id);
      editBtn.title = 'Edit identitas';
      editBtn.setAttribute('aria-label', 'Edit cabang ' + b.code);
      editBtn.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-edit"/></svg>';
      var deleteBtn = document.createElement('button');
      deleteBtn.type = 'button';
      deleteBtn.className = 'icon-btn branch-action-btn branch-action-btn--danger';
      deleteBtn.setAttribute('data-action', 'delete');
      deleteBtn.setAttribute('data-id', b.id);
      deleteBtn.title = 'Hapus identitas';
      deleteBtn.setAttribute('aria-label', 'Hapus cabang ' + b.code);
      deleteBtn.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-trash"/></svg>';
      tdActions.appendChild(editBtn);
      tdActions.appendChild(deleteBtn);
      tr.appendChild(tdActions);

      dom.branchTableBody.appendChild(tr);
    });
    updateBranchPreview();
  }

  function startEditBranch(id) {
    var draft = getDraftSettings();
    var branch = draft.branches.filter(function (b) { return b.id === id; })[0];
    if (!branch) return;
    state.editingBranchId = id;
    if (dom.branchFormCode) dom.branchFormCode.value = branch.code;
    if (dom.branchFormName) dom.branchFormName.value = branch.name || '';
    if (dom.branchFormTitle) dom.branchFormTitle.textContent = 'Edit Identitas Cabang';
    if (dom.branchSaveBtn) dom.branchSaveBtn.innerHTML = '<svg class="icon" aria-hidden="true"><use href="#i-check"/></svg><span>Simpan Perubahan</span>';
    if (dom.branchCancelEditBtn) dom.branchCancelEditBtn.hidden = false;
    showBranchFormError('');
    if (dom.branchFormCode) {
      dom.branchFormCode.removeAttribute('aria-invalid');
      dom.branchFormCode.focus();
    }
  }

  function handleBranchFormSubmit(event) {
    if (event) event.preventDefault();
    var draft = getDraftSettings();
    var code = dom.branchFormCode ? dom.branchFormCode.value.trim() : '';
    var name = dom.branchFormName ? dom.branchFormName.value.trim() : '';
    if (!code) { showBranchFormError('Kode cabang wajib diisi.'); if (dom.branchFormCode) dom.branchFormCode.focus(); return; }
    if (code.length > 40) { showBranchFormError('Kode cabang maksimal 40 karakter.'); return; }
    if (!/^[A-Za-z0-9._-]+$/.test(code)) { showBranchFormError('Gunakan huruf, angka, titik, _ atau -.'); return; }
    if (name.length > 80) { showBranchFormError('Nama perusahaan cabang maksimal 80 karakter.'); return; }
    var duplicate = draft.branches.some(function (b) {
      return b.id !== state.editingBranchId && b.code.toLowerCase() === code.toLowerCase();
    });
    if (duplicate) { showBranchFormError('Kode cabang sudah ada dalam daftar.'); return; }

    if (state.editingBranchId) {
      var target = draft.branches.filter(function (b) { return b.id === state.editingBranchId; })[0];
      if (target) {
        target.code = code;
        target.name = name;
      }
      showToast('Identitas cabang diperbarui.');
    } else {
      var id = 'br-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7);
      draft.branches.push({ id: id, code: code, name: name });
      if (!draft.defaultBranchId || !draft.branches.some(function (b) { return b.id === draft.defaultBranchId; })) {
        draft.defaultBranchId = id;
      }
      showToast('Identitas cabang ditambahkan.');
    }
    draft.branchCode = (draft.branches.filter(function (b) { return b.id === draft.defaultBranchId; })[0] || draft.branches[0]).code;
    draft.branchName = (draft.branches.filter(function (b) { return b.id === draft.defaultBranchId; })[0] || draft.branches[0]).name;
    resetBranchForm();
    renderBranchTable();
    bumpElement(dom.branchTableBody ? dom.branchTableBody.closest('.settings-section') : null);
    scheduleSettingsSave({ log: true });
  }

  function deleteBranch(id) {
    var draft = getDraftSettings();
    if (draft.branches.length <= 1) {
      showBranchFormError('Minimal satu identitas cabang harus tersimpan.');
      showToast('Minimal satu identitas cabang harus tersimpan.');
      return;
    }
    var target = draft.branches.filter(function (b) { return b.id === id; })[0];
    if (!target) return;
    draft.branches = draft.branches.filter(function (b) { return b.id !== id; });
    if (draft.defaultBranchId === id) draft.defaultBranchId = draft.branches[0].id;
    if (state.editingBranchId === id) resetBranchForm();
    renderBranchTable();
    bumpElement(dom.branchTableBody ? dom.branchTableBody.closest('.settings-section') : null);
    scheduleSettingsSave({ log: true });
    showToast('Identitas cabang ' + target.code + ' dihapus.');
  }

  function setDefaultBranch(id) {
    var draft = getDraftSettings();
    if (!draft.branches.some(function (b) { return b.id === id; })) return;
    draft.defaultBranchId = id;
    renderBranchTable();
    bumpElement(dom.branchTableBody ? dom.branchTableBody.closest('.settings-section') : null);
    scheduleSettingsSave({ log: true });
    showToast('Identitas default diperbarui.');
  }

  function syncSettingsForm(settings) {
    var s = normalizeSettings(settings);
    resetBranchForm();
    renderBranchTable();
    if (dom.settingSkyAccent) dom.settingSkyAccent.checked = s.skyAccent;
    if (dom.settingAccentColor) dom.settingAccentColor.value = s.accent;
    if (dom.themeRadios) {
      for (var i = 0; i < dom.themeRadios.length; i++) dom.themeRadios[i].checked = dom.themeRadios[i].value === s.themeMode;
    }
    updateSkyModeUI(s);
    var active = s.skyAccent ? computeSkyAccent(new Date()).color : s.accent;
    updateAccentIndicators(s, active, computeSkyAccent(new Date()));
    renderPalettePreview(active, effectiveTheme(s.skyAccent ? computeSkyAccent(new Date()).theme : s.themeMode));
  }

  function openSettings() {
    setLogPanelOpen(false);
    var draft = cloneSettings(state.savedSettings || state.settings || DEFAULT_SETTINGS);
    if (draft.skyAccent) draft.themeMode = computeSkyAccent(new Date()).theme;
    state.skyPrevMode = draft.themeMode;
    state.draftSettings = draft;
    state.settingsSaveFailed = false;
    clearTimeout(state.settingsSaveTimer);
    state.settingsSaveTimer = null;
    syncSettingsForm(draft);
    applyTheme(draft);
    setSettingsCategory('branch');
    updateSettingsAutoStatus('Tersimpan otomatis', 'saved');
    refreshIdbTree();
    openDialog(dom.settingsDialog);
    if (dom.settingsBody) dom.settingsBody.scrollTop = 0;
  }

  function readDraftAppearance() {
    var draft = getDraftSettings();
    if (!draft.skyAccent && dom.themeRadios) {
      for (var i = 0; i < dom.themeRadios.length; i++) if (dom.themeRadios[i].checked) draft.themeMode = dom.themeRadios[i].value;
    }
    draft.skyAccent = !!(dom.settingSkyAccent && dom.settingSkyAccent.checked);
    if (draft.skyAccent) draft.themeMode = computeSkyAccent(new Date()).theme;
    return draft;
  }

  function chooseAccent(color) {
    var draft = getDraftSettings();
    var accent = normalizeHex(color, DEFAULT_SETTINGS.accent);
    draft.accent = accent;
    draft.lastAccent = accent;
    draft.accentBag = shuffleArray(ACCENT_PALETTE.map(function (p) { return p.color; }));
    draft.skyAccent = false;
    if (dom.settingSkyAccent) dom.settingSkyAccent.checked = false;
    applyTheme(draft);
    updateSkyModeUI(draft);
    bumpElement(dom.palettePreview);
    scheduleSettingsSave();
  }

  function toggleSkyMode(checked) {
    var draft = getDraftSettings();
    if (checked) {
      state.skyPrevMode = draft.themeMode || 'auto';
      draft.skyAccent = true;
      draft.themeMode = computeSkyAccent(new Date()).theme;
    } else {
      draft.skyAccent = false;
      draft.themeMode = state.skyPrevMode || draft.themeMode || 'auto';
    }
    applyTheme(draft);
    updateSkyModeUI(draft);
    bumpElement(dom.skyDescription ? dom.skyDescription.closest('.sky-toggle') : null);
    scheduleSettingsSave();
  }

  function resetAppearanceDraft() {
    var draft = getDraftSettings();
    draft.themeMode = 'auto';
    draft.accent = '#0F766E';
    draft.lastAccent = '#0F766E';
    draft.accentBag = shuffleArray(ACCENT_PALETTE.map(function (p) { return p.color; }));
    draft.skyAccent = false;
    state.skyPrevMode = 'auto';
    syncSettingsForm(draft);
    applyTheme(draft);
    bumpElement(dom.settingsDialog ? dom.settingsDialog.querySelector('.settings-section--theme') : null);
    scheduleSettingsSave({ log: true });
    showToast('Tema dikembalikan ke default dan disimpan otomatis.');
  }

  function wait(ms) {
    return new Promise(function (resolve) { setTimeout(resolve, ms); });
  }

  function nextFrame() {
    return new Promise(function (resolve) {
      if (typeof requestAnimationFrame === 'function') requestAnimationFrame(function () { resolve(); });
      else setTimeout(resolve, 16);
    });
  }

  function showSettingsLoading(text, percent) {
    if (!dom.settingsLoading) return;
    dom.settingsLoading.hidden = false;
    if (dom.settingsLoadingText) dom.settingsLoadingText.textContent = text || 'Memuat tema terbaru…';
    if (dom.settingsLoadingFill) dom.settingsLoadingFill.style.width = Math.max(0, Math.min(100, Number(percent) || 0)) + '%';
  }

  function hideSettingsLoading() {
    if (dom.settingsLoading) dom.settingsLoading.hidden = true;
  }

  async function applyAndCloseSettings() {
    if (!isSettingsOpen() || state.settingsSaving || state.confirmOpen) return;
    state.settingsSaving = true;
    clearTimeout(state.settingsSaveTimer);
    state.settingsSaveTimer = null;
    showSettingsLoading('Meninjau perubahan terbaru…', 18);
    await nextFrame();
    showSettingsLoading('Menerapkan pengaturan…', 48);
    applyTheme(getDraftSettings());
    await wait(140);
    showSettingsLoading('Menyimpan preferensi ke IndexedDB…', 74);
    var result = await saveDraftSettings({ log: true, refreshIdb: false });
    showSettingsLoading('Menyelesaikan…', 94);
    await wait(140);
    hideSettingsLoading();
    state.settingsSaving = false;
    state.draftSettings = null;
    state.editingBranchId = null;
    state.confirmOpen = false;
    if (dom.resetConfirm) dom.resetConfirm.hidden = true;
    dom.settingsDialog._saving = true;
    if (dom.settingsDialog.open) dom.settingsDialog.close();
    else dom.settingsDialog.removeAttribute('open');
    refreshIdbTree();
    showToast(result && result.persisted
      ? 'Pengaturan diterapkan dan tersimpan otomatis di IndexedDB.'
      : 'Pengaturan diterapkan untuk sesi ini' + (result && result.error ? ' (' + result.error + ')' : '') + '.');
  }

  function openResetConfirm() {
    if (!isSettingsOpen()) return;
    state.confirmOpen = true;
    if (dom.resetConfirm) dom.resetConfirm.hidden = false;
    setTimeout(function () { if (dom.resetConfirmCancel) dom.resetConfirmCancel.focus(); }, 30);
  }

  function closeResetConfirm() {
    state.confirmOpen = false;
    if (dom.resetConfirm) dom.resetConfirm.hidden = true;
    if (dom.hardResetBtn) dom.hardResetBtn.focus();
  }

  async function performHardReset() {
    if (!state.confirmOpen || state.settingsSaving) return;
    state.settingsSaving = true;
    clearTimeout(state.settingsSaveTimer);
    state.settingsSaveTimer = null;
    state.settingsSaveSeq++;
    if (dom.resetConfirmOk) dom.resetConfirmOk.disabled = true;
    if (dom.resetConfirmCancel) dom.resetConfirmCancel.disabled = true;
    showSettingsLoading('Menghapus seluruh data lokal…', 25);
    await nextFrame();
    var resetError = '';
    if (Storage && Storage.supported()) {
      try {
        await Storage.resetAll();
      } catch (err) {
        resetError = err && err.message ? err.message : String(err);
      }
    }
    await wait(260);
    state.settings = makeDefaultSettings();
    state.savedSettings = cloneSettings(state.settings);
    state.draftSettings = null;
    state.skyPrevMode = 'auto';
    state.editingBranchId = null;
    state.settingsSaveFailed = false;
    applyTheme(state.settings);
    populateBranchSelect(state.settings.branchCode);
    dom.eximId.value = Core.DEFAULTS.eximId;
    dom.startingId.value = String(Core.DEFAULTS.startingId);
    dom.maxJv.value = String(Core.DEFAULTS.maxJv);
    onConfigChanged();
    if (state.busy) restartWorker();
    resetSession({ keepLogs: true, clearDirect: true });
    resetLogs(true, { persist: false });
    addLog('RESET', 'Seluruh pengaturan dan data lokal berhasil direset.', 'warn', { quiet: true, persist: false });
    hideSettingsLoading();
    if (dom.resetConfirmOk) dom.resetConfirmOk.disabled = false;
    if (dom.resetConfirmCancel) dom.resetConfirmCancel.disabled = false;
    state.confirmOpen = false;
    if (dom.resetConfirm) dom.resetConfirm.hidden = true;
    state.settingsSaving = false;
    updateSettingsAutoStatus('Semua data direset', 'saved');
    dom.settingsDialog._saving = true;
    if (dom.settingsDialog.open) dom.settingsDialog.close();
    else dom.settingsDialog.removeAttribute('open');
    scrollToSection(1, { noScroll: true, silent: true });
    showToast(resetError ? 'Data lokal direset untuk sesi ini (' + resetError + ').' : 'Seluruh pengaturan dan data lokal berhasil direset.');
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
    if (!dom.idbMeta) return;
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

  function renderIdbSummary(data, extra) {
    if (!dom.idbSummary) return;
    dom.idbSummary.innerHTML = '';
    var settingsMap = {};
    var stores = data.stores || [];
    stores.forEach(function (st) {
      if (st.name === 'settings') {
        (st.records || []).forEach(function (rec) { settingsMap[rec.key] = rec.value || {}; });
      }
    });
    var app = settingsMap['app-settings'] || {};
    var branchIdentities = settingsMap['branch-identities'] || {};
    var branchDefault = settingsMap['branch-default'] || {};
    var branches = Array.isArray(branchIdentities.identities) ? branchIdentities.identities : (branchDefault.branchCode ? [{ code: branchDefault.branchCode, name: branchDefault.branchName }] : []);
    var defaultBranch = branches.filter(function (b) { return b.id === branchIdentities.defaultId; })[0] || branches[0] || null;
    var logsStore = stores.filter(function (s) { return s.name === 'logs'; })[0] || { count: 0 };
    var sessionsStore = stores.filter(function (s) { return s.name === 'sessions'; })[0] || { count: 0, records: [] };
    var lastSession = sessionsStore.records && sessionsStore.records[0] ? sessionsStore.records[0].value : null;
    var sky = computeSkyAccent(new Date());
    var themeLabel;
    if (app.skyAccent) themeLabel = sky.themeLabel + ' (langit)';
    else if (app.themeMode === 'dark') themeLabel = 'Gelap';
    else if (app.themeMode === 'light') themeLabel = 'Terang';
    else themeLabel = (effectiveTheme('auto') === 'dark' ? 'Gelap' : 'Terang') + ' (otomatis)';
    var accentLabel = app.skyAccent ? 'Langit · ' + sky.color : (app.accent || '-');
    var items = [
      { label: 'Tema', value: themeLabel, tone: 'theme' },
      { label: 'Warna Aksen', value: accentLabel, tone: 'accent' },
      { label: 'Mode Langit', value: app.skyAccent ? 'Aktif' : 'Nonaktif', tone: app.skyAccent ? 'sky' : 'muted' },
      { label: 'Cabang Tersimpan', value: branches.length + ' identitas', tone: 'branch' },
      { label: 'Cabang Default', value: defaultBranch ? '[' + defaultBranch.code + ', ' + (defaultBranch.name || '-') + ']' : '-', tone: 'branch' },
      { label: 'Log Tersimpan', value: Core.formatInteger(logsStore.count || 0) + ' entri', tone: 'log' },
      { label: 'Sesi Terakhir', value: lastSession ? (lastSession.fileName || 'Sesi') + ' · ' + (lastSession.phase || '-') : 'Belum ada', tone: 'session' },
      { label: 'Database', value: data.name + ' v' + data.version + (extra ? ' · ' + extra : ''), tone: 'db' }
    ];
    items.forEach(function (item) {
      var div = document.createElement('div');
      div.className = 'idb-summary__item';
      div.setAttribute('data-tone', item.tone);
      var label = document.createElement('span');
      label.className = 'idb-summary__label';
      label.textContent = item.label;
      var value = document.createElement('strong');
      value.className = 'idb-summary__value';
      value.textContent = item.value;
      div.appendChild(label);
      div.appendChild(value);
      dom.idbSummary.appendChild(div);
    });
  }

  function renderIdbTree(data) {
    var tree = dom.idbTree;
    if (!tree) return;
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
      var expanded = false;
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
          } else if (store.name === 'settings' && value.identities) {
            var def = value.identities.filter(function (b) { return b.id === value.defaultId; })[0] || value.identities[0];
            hint = value.identities.length + ' identitas · default ' + (def ? def.code : '-');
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

  function setAllTreeExpanded(expanded) {
    if (!dom.idbTree) return;
    var toggles = dom.idbTree.querySelectorAll('.tree-toggle');
    for (var i = 0; i < toggles.length; i++) {
      toggles[i].setAttribute('aria-expanded', expanded ? 'true' : 'false');
      var children = toggles[i].nextElementSibling;
      if (children && children.classList.contains('tree-children')) children.hidden = !expanded;
    }
  }

  async function refreshIdbTree() {
    if (!dom.idbTree || !dom.idbMeta) return;
    if (!Storage || !Storage.supported()) {
      dom.idbMeta.innerHTML = '';
      var p = document.createElement('span');
      p.className = 'pill pill--warn pill--xs';
      p.textContent = 'IndexedDB tidak tersedia di browser ini';
      dom.idbMeta.appendChild(p);
      if (dom.idbSummary) dom.idbSummary.innerHTML = '';
      dom.idbTree.innerHTML = '';
      var empty = document.createElement('p');
      empty.className = 'tree-empty';
      empty.textContent = 'Pengaturan dan log hanya berlaku untuk sesi ini.';
      dom.idbTree.appendChild(empty);
      return;
    }
    dom.idbMeta.innerHTML = '';
    if (dom.idbSummary) dom.idbSummary.innerHTML = '';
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
      renderIdbSummary(data, extra);
      renderIdbTree(data);
    } catch (error) {
      dom.idbMeta.innerHTML = '';
      var errPill = document.createElement('span');
      errPill.className = 'pill pill--danger pill--xs';
      errPill.textContent = 'Gagal membaca IndexedDB';
      dom.idbMeta.appendChild(errPill);
      if (dom.idbSummary) dom.idbSummary.innerHTML = '';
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
        state.settings = applyShuffledAccentOnOpen(state.settings);
        state.savedSettings = cloneSettings(state.settings);
        state.storageReady = true;
        state.storageError = '';
        applyTheme(state.settings);
        populateBranchSelect(state.settings.branchCode);
        onConfigChanged();
        try {
          await Storage.saveSettings(state.settings);
        } catch (saveErr) {
          state.storageError = saveErr && saveErr.message ? saveErr.message : String(saveErr);
        }
        setLoader(58, 'Memulihkan riwayat log…');
        var logs = await Storage.getLogs();
        restoreLogs(logs);
      } catch (error) {
        state.storageError = error && error.message ? error.message : String(error);
        state.settings = applyShuffledAccentOnOpen(state.settings);
        state.savedSettings = cloneSettings(state.settings);
        applyTheme(state.settings);
        populateBranchSelect(state.settings.branchCode);
        onConfigChanged();
        restoreLogs([]);
      }
    } else {
      state.storageError = 'IndexedDB tidak tersedia di browser ini.';
      state.settings = applyShuffledAccentOnOpen(state.settings);
      state.savedSettings = cloneSettings(state.settings);
      applyTheme(state.settings);
      populateBranchSelect(state.settings.branchCode);
      onConfigChanged();
      restoreLogs([]);
    }
    setLoader(88, 'Menyiapkan antarmuka…');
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

  /* ------------------------------------------------------------------ */
  /* Dynamic glass spotlight + hover / leave / press / click motion      */
  /* ------------------------------------------------------------------ */
  function wireDynamicMotion() {
    var INTERACTIVE = 'button, .btn, [role="tab"]';
    var GLASS = '.card, .stepper, .xml-import, .export-plan, .dropzone, .stat, .file-card, .preview-pager, .result-box, .settings-section, .settings-side, .settings-loading__card, .settings-footer, .zip-name-field, dialog.modal';
    var hovered = null;
    var pressed = null;
    var glassEl = null;
    var glassEvent = null;
    var glassFrame = 0;

    function findInteractive(target) {
      if (!target || typeof target.closest !== 'function') return null;
      var host = target.closest(INTERACTIVE);
      if (!host) return null;
      if (host.disabled || host.getAttribute('aria-disabled') === 'true') return null;
      if (host.closest('[hidden]')) return null;
      return host;
    }

    function findGlass(target) {
      if (!target || typeof target.closest !== 'function') return null;
      return target.closest(GLASS);
    }

    function leaveHost(host) {
      if (!host) return;
      host.classList.remove('is-hovered', 'is-pressed');
      host.classList.add('is-leaving');
      setTimeout(function () { host.classList.remove('is-leaving'); }, 320);
    }

    function spawnRipple(host, event) {
      if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
      var rect = host.getBoundingClientRect();
      if (!rect.width || !rect.height) return;
      var size = Math.max(rect.width, rect.height) * 2.1;
      var ink = document.createElement('span');
      ink.className = 'ripple-ink';
      ink.setAttribute('aria-hidden', 'true');
      ink.style.width = size + 'px';
      ink.style.height = size + 'px';
      var clientX = typeof event.clientX === 'number' ? event.clientX : rect.left + rect.width / 2;
      var clientY = typeof event.clientY === 'number' ? event.clientY : rect.top + rect.height / 2;
      ink.style.left = (clientX - rect.left - size / 2) + 'px';
      ink.style.top = (clientY - rect.top - size / 2) + 'px';
      host.classList.add('has-ripple');
      host.appendChild(ink);
      var remove = function () { if (ink.parentNode) ink.parentNode.removeChild(ink); };
      ink.addEventListener('animationend', remove, { once: true });
      setTimeout(remove, 900);
    }

    document.addEventListener('pointerover', function (event) {
      var host = findInteractive(event.target);
      if (!host) return;
      if (event.relatedTarget && host.contains(event.relatedTarget)) return;
      if (hovered && hovered !== host) leaveHost(hovered);
      hovered = host;
      host.classList.remove('is-leaving');
      host.classList.add('is-hovered');
    });

    document.addEventListener('pointerout', function (event) {
      var host = findInteractive(event.target);
      if (!host) return;
      if (event.relatedTarget && host.contains(event.relatedTarget)) return;
      leaveHost(host);
      if (hovered === host) hovered = null;
    });

    document.addEventListener('pointerdown', function (event) {
      if (event.button !== undefined && event.button !== 0 && event.pointerType === 'mouse') return;
      var host = findInteractive(event.target);
      if (!host) return;
      host.classList.remove('is-leaving');
      host.classList.add('is-hovered', 'is-pressed');
      pressed = host;
    });

    function releasePress() {
      if (!pressed) return;
      pressed.classList.remove('is-pressed');
      pressed = null;
    }
    document.addEventListener('pointerup', releasePress);
    document.addEventListener('pointercancel', releasePress);
    window.addEventListener('blur', releasePress);

    document.addEventListener('click', function (event) {
      var host = findInteractive(event.target);
      if (!host) return;
      host.classList.add('is-clicked');
      setTimeout(function () { host.classList.remove('is-clicked'); }, 340);
      spawnRipple(host, event);
    });

    document.addEventListener('pointermove', function (event) {
      var host = findGlass(event.target);
      if (!host) return;
      glassEl = host;
      glassEvent = event;
      if (glassFrame) return;
      glassFrame = requestAnimationFrame(function () {
        glassFrame = 0;
        if (!glassEl || !glassEvent) return;
        var rect = glassEl.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        var x = ((glassEvent.clientX - rect.left) / rect.width) * 100;
        var y = ((glassEvent.clientY - rect.top) / rect.height) * 100;
        glassEl.style.setProperty('--glass-x', Math.max(0, Math.min(100, x)).toFixed(1) + '%');
        glassEl.style.setProperty('--glass-y', Math.max(0, Math.min(100, y)).toFixed(1) + '%');
      });
    }, { passive: true });

    document.addEventListener('pointerout', function (event) {
      var host = findGlass(event.target);
      if (!host) return;
      if (event.relatedTarget && host.contains(event.relatedTarget)) return;
      host.style.removeProperty('--glass-x');
      host.style.removeProperty('--glass-y');
    });
  }

  function wireEvents() {
    // All dialogs: close buttons and backdrop clicks.
    document.querySelectorAll('dialog').forEach(function (dialog) {
      dialog.addEventListener('click', function (event) {
        if (event.target !== dialog) return;
        if (dialog === dom.settingsDialog) {
          applyAndCloseSettings();
          return;
        }
        if (dialog === dom.zipNameDialog) {
          dialog.close();
          return;
        }
        dialog.close();
      });
      dialog.querySelectorAll('[data-close-dialog]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          if (dialog === dom.settingsDialog) {
            applyAndCloseSettings();
            return;
          }
          dialog.close();
        });
      });
    });
    dom.guideBtn.addEventListener('click', function () {
      setLogPanelOpen(false);
      openDialog(dom.guideDialog);
    });

    // Single-page section navigation.
    if (dom.stepper) {
      dom.stepper.addEventListener('click', function (event) {
        var step = event.target.closest ? event.target.closest('.step') : null;
        if (!step) return;
        scrollToSection(Number(step.getAttribute('data-step')));
      });
    }
    var scrollTicking = false;
    window.addEventListener('scroll', function () {
      if (scrollTicking) return;
      scrollTicking = true;
      requestAnimationFrame(function () {
        scrollTicking = false;
        updateActiveSectionFromScroll();
      });
    }, { passive: true });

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
      dom.settingsDialog.addEventListener('cancel', function (event) {
        event.preventDefault();
        if (state.settingsSaving) return;
        if (state.confirmOpen) {
          closeResetConfirm();
          return;
        }
        applyAndCloseSettings();
      });
      dom.settingsDialog.addEventListener('close', function () {
        clearTimeout(state.settingsSaveTimer);
        state.settingsSaveTimer = null;
        if (dom.settingsDialog._saving) {
          dom.settingsDialog._saving = false;
          return;
        }
        applyTheme(state.savedSettings || state.settings);
        state.draftSettings = null;
        state.editingBranchId = null;
        state.confirmOpen = false;
        if (dom.resetConfirm) dom.resetConfirm.hidden = true;
        hideSettingsLoading();
      });
    }
    if (dom.settingsNavItems) {
      dom.settingsNavItems.forEach(function (btn) {
        btn.addEventListener('click', function () {
          setSettingsCategory(btn.getAttribute('data-settings-cat'));
        });
        btn.addEventListener('keydown', function (event) {
          if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
          event.preventDefault();
          var items = Array.prototype.slice.call(dom.settingsNavItems);
          var idx = items.indexOf(btn);
          var next = event.key === 'ArrowDown' ? (idx + 1) % items.length : (idx - 1 + items.length) % items.length;
          items[next].focus();
          setSettingsCategory(items[next].getAttribute('data-settings-cat'));
        });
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
    if (dom.idbExpandAllBtn) dom.idbExpandAllBtn.addEventListener('click', function () { setAllTreeExpanded(true); });
    if (dom.idbCollapseAllBtn) dom.idbCollapseAllBtn.addEventListener('click', function () { setAllTreeExpanded(false); });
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
      dom.settingSkyAccent.addEventListener('change', function () { toggleSkyMode(dom.settingSkyAccent.checked); });
    }
    dom.themeRadios.forEach(function (radio) {
      radio.addEventListener('change', function () {
        if (!radio.checked) return;
        var draft = getDraftSettings();
        if (draft.skyAccent) return;
        draft.themeMode = radio.value;
        applyTheme(draft);
        updateSkyModeUI(draft);
        bumpElement(dom.themeModeGroup);
        scheduleSettingsSave();
      });
    });

    // Branch identity table + add/edit form (settings dialog).
    if (dom.branchTableBody) {
      dom.branchTableBody.addEventListener('click', function (event) {
        var btn = event.target.closest ? event.target.closest('button[data-action]') : null;
        if (!btn || !dom.branchTableBody.contains(btn)) return;
        var action = btn.getAttribute('data-action');
        var id = btn.getAttribute('data-id');
        if (action === 'default') setDefaultBranch(id);
        else if (action === 'edit') startEditBranch(id);
        else if (action === 'delete') deleteBranch(id);
      });
    }
    if (dom.branchForm) dom.branchForm.addEventListener('submit', handleBranchFormSubmit);
    if (dom.branchFormCode) {
      dom.branchFormCode.addEventListener('input', function () {
        dom.branchFormCode.removeAttribute('aria-invalid');
        showBranchFormError('');
      });
    }
    if (dom.branchFormName) {
      dom.branchFormName.addEventListener('input', function () { showBranchFormError(''); });
    }
    if (dom.branchCancelEditBtn) dom.branchCancelEditBtn.addEventListener('click', resetBranchForm);

    // Hard reset confirmation.
    if (dom.hardResetBtn) dom.hardResetBtn.addEventListener('click', openResetConfirm);
    if (dom.resetConfirmCancel) dom.resetConfirmCancel.addEventListener('click', closeResetConfirm);
    if (dom.resetConfirmOk) dom.resetConfirmOk.addEventListener('click', performHardReset);
    if (dom.resetConfirm) {
      dom.resetConfirm.addEventListener('click', function (event) {
        if (event.target === dom.resetConfirm) closeResetConfirm();
      });
    }
    document.addEventListener('keydown', function (event) {
      if (event.key !== 'Escape' || !state.confirmOpen) return;
      event.preventDefault();
      event.stopPropagation();
      closeResetConfirm();
    });

    // Config inputs + identity form.
    if (dom.xmlImportBtn && dom.xmlFileInput) {
      dom.xmlImportBtn.addEventListener('click', function () { dom.xmlFileInput.click(); });
      dom.xmlFileInput.addEventListener('change', function () {
        var file = dom.xmlFileInput.files && dom.xmlFileInput.files[0];
        if (file) handleXmlImportFile(file);
      });
    }
    if (dom.maxJvRecommendation) dom.maxJvRecommendation.addEventListener('click', applyMaxJvRecommendation);
    if (dom.branchCode) dom.branchCode.addEventListener('change', handleBranchSelectChange);
    [dom.eximId, dom.startingId, dom.maxJv].forEach(function (input) {
      input.addEventListener('input', onConfigChanged);
      input.addEventListener('change', onConfigChanged);
    });
    dom.resetConfigBtn.addEventListener('click', resetConfig);
    if (dom.newIdentityBtn) dom.newIdentityBtn.addEventListener('click', function () { toggleIdentityForm(); });
    if (dom.identityCancelBtn) dom.identityCancelBtn.addEventListener('click', function () { toggleIdentityForm(false); });
    if (dom.identityForm) dom.identityForm.addEventListener('submit', handleIdentityFormSubmit);
    if (dom.identityCode) {
      dom.identityCode.addEventListener('input', function () {
        dom.identityCode.removeAttribute('aria-invalid');
        if (dom.identityError) dom.identityError.hidden = true;
      });
    }
    if (dom.identityName) {
      dom.identityName.addEventListener('input', function () { if (dom.identityError) dom.identityError.hidden = true; });
    }

    // Source tabs.
    if (dom.sourceExcelTab) dom.sourceExcelTab.addEventListener('click', function () { setSource('excel'); });
    if (dom.sourceDirectTab) dom.sourceDirectTab.addEventListener('click', function () { setSource('direct'); });
    [dom.sourceExcelTab, dom.sourceDirectTab].forEach(function (tab) {
      if (!tab) return;
      tab.addEventListener('keydown', function (event) {
        if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
          event.preventDefault();
          var next = state.source === 'excel' ? 'direct' : 'excel';
          setSource(next);
          (next === 'excel' ? dom.sourceExcelTab : dom.sourceDirectTab).focus();
        }
      });
    });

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

    // Direct input toolbar + table.
    if (dom.directAddRowBtn) dom.directAddRowBtn.addEventListener('click', addDirectRow);
    if (dom.directSampleBtn) dom.directSampleBtn.addEventListener('click', fillDirectSample);
    if (dom.directClearBtn) dom.directClearBtn.addEventListener('click', clearDirectInput);
    if (dom.directTableBody) {
      dom.directTableBody.addEventListener('input', handleDirectInput);
      dom.directTableBody.addEventListener('click', handleDirectClick);
      dom.directTableBody.addEventListener('paste', handleDirectPaste);
    }
    if (dom.validateBtn) dom.validateBtn.addEventListener('click', startValidation);

    // Drag & drop over the entire upload card.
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
    dom.openErrorsBtn.addEventListener('click', openErrorDialog);
    dom.downloadErrorsBtn.addEventListener('click', downloadErrorsPdf);
    dom.downloadErrorsDialogBtn.addEventListener('click', downloadErrorsPdf);
    dom.errorPrevBtn.addEventListener('click', function () { state.errorPage--; renderErrorPage(); });
    dom.errorNextBtn.addEventListener('click', function () { state.errorPage++; renderErrorPage(); });

    // Preview tabs + pretty print + lazy loading controls.
    dom.tabData.addEventListener('click', function () { setPreviewTab('data'); });
    dom.tabXml.addEventListener('click', function () { setPreviewTab('xml'); });
    if (dom.prettyPrintToggle) dom.prettyPrintToggle.addEventListener('change', renderXmlPreview);
    if (dom.loadMoreBtn) dom.loadMoreBtn.addEventListener('click', function () { requestPreviewRows(false); });
    if (dom.loadAllBtn) dom.loadAllBtn.addEventListener('click', function () { requestPreviewRows(true); });
    if (dom.previewDataWrap) dom.previewDataWrap.addEventListener('scroll', onPreviewScroll, { passive: true });
    if (dom.xmlLoadMoreBtn) dom.xmlLoadMoreBtn.addEventListener('click', function () { requestPreviewXml(false); });
    if (dom.xmlLoadAllBtn) dom.xmlLoadAllBtn.addEventListener('click', function () { requestPreviewXml(true); });
    if (dom.xmlPreview) dom.xmlPreview.addEventListener('scroll', onXmlScroll, { passive: true });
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
    if (dom.downloadZipBtn) dom.downloadZipBtn.addEventListener('click', openZipDownloadDialog);
    if (dom.zipNameForm) dom.zipNameForm.addEventListener('submit', confirmZipDownload);
    if (dom.zipFileName) {
      dom.zipFileName.addEventListener('input', validateZipNameInput);
      dom.zipFileName.addEventListener('blur', validateZipNameInput);
    }
    if (dom.zipTokenButtons) {
      dom.zipTokenButtons.forEach(function (btn) {
        btn.addEventListener('click', function () {
          if (!dom.zipFileName) return;
          var token = btn.getAttribute('data-zip-token') || '';
          var start = dom.zipFileName.selectionStart == null ? dom.zipFileName.value.length : dom.zipFileName.selectionStart;
          var end = dom.zipFileName.selectionEnd == null ? start : dom.zipFileName.selectionEnd;
          var value = dom.zipFileName.value;
          dom.zipFileName.value = value.slice(0, start) + token + value.slice(end);
          dom.zipFileName.focus();
          var caret = start + token.length;
          if (typeof dom.zipFileName.setSelectionRange === 'function') dom.zipFileName.setSelectionRange(caret, caret);
          validateZipNameInput();
        });
      });
    }
    if (dom.zipNameDialog) {
      dom.zipNameDialog.addEventListener('close', function () {
        if (dom.zipNameError) { dom.zipNameError.hidden = true; dom.zipNameError.textContent = ''; }
        if (dom.zipFileName) dom.zipFileName.removeAttribute('aria-invalid');
      });
    }
    dom.clearLogBtn.addEventListener('click', clearLogView);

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
      showFatalError('Modul inti gagal dimuat', 'Modul inti (js/core.js) gagal dimuat. Muat ulang halaman.', null);
      finishLoader();
      return;
    }
    state.loaderStartedAt = Date.now();
    state.directRows = [emptyDirectRow(), emptyDirectRow(), emptyDirectRow()];
    wireEvents();
    wireDynamicMotion();
    renderAccentSwatches();
    applyTheme(state.settings);
    populateBranchSelect(state.settings.branchCode);
    resetSummaryUI();
    resetPreviewIdle();
    resetValidationPanel();
    resetProgress('Siap', 'idle');
    renderDirectTable();
    setSource('excel', true);
    validateConfig();
    updatePlan();
    updateGenerateState();
    updateMaxJvRecommendation();
    updateStepper();
    updateValidateState();
    setPreviewTab('data');
    setLoader(18, 'Memuat modul aplikasi…');
    createWorker();

    if (window.matchMedia) {
      var mq = window.matchMedia('(prefers-color-scheme: dark)');
      var onSchemeChange = function () {
        var current = (isSettingsOpen() && state.draftSettings) ? state.draftSettings : (state.savedSettings || state.settings);
        if (current && (current.skyAccent || current.themeMode === 'auto')) applyTheme(current);
      };
      if (typeof mq.addEventListener === 'function') mq.addEventListener('change', onSchemeChange);
      else if (typeof mq.addListener === 'function') mq.addListener(onSchemeChange);
    }

    initStorageAndTheme();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
