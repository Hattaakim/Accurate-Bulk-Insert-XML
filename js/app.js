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
  var History = window.AccurateHistory || null;

  function $(id) { return document.getElementById(id); }

  var dom = {
    appLoader: $('appLoader'), appLoaderFill: $('appLoaderFill'), appLoaderText: $('appLoaderText'),
    guideBtn: $('guideBtn'), guideDialog: $('guideDialog'), errorDialog: $('errorDialog'),
    toast: $('toast'), srAnnounce: $('srAnnounce'),

    branchCode: $('branchCode'), eximId: $('eximId'), startingId: $('startingId'), maxJv: $('maxJv'),
    resetConfigBtn: $('resetConfigBtn'), branchCodeError: $('branchCodeError'), eximIdError: $('eximIdError'),
    startingIdError: $('startingIdError'), rootPreview: $('rootPreview'), copyRootBtn: $('copyRootBtn'),
    identityCode: $('identityCode'), identityName: $('identityName'), identityError: $('identityError'),
    manualConfigOpenBtn: $('manualConfigOpenBtn'), manualConfigDialog: $('manualConfigDialog'),
    manualConfigForm: $('manualConfigForm'), manualConfigCancelBtn: $('manualConfigCancelBtn'),
    manualConfigSaveBtn: $('manualConfigSaveBtn'),
    configSummaryIdentityName: $('summaryIdentityName'), configSummaryIdentityCode: $('summaryIdentityCode'),
    configSummaryEximId: $('summaryEximId'), configSummaryStartingId: $('summaryStartingId'),

    xmlImportPanel: $('xmlImportPanel'), xmlImportBtn: $('xmlImportBtn'), xmlFileInput: $('xmlFileInput'),
    xmlImportFeedback: $('xmlImportFeedback'), xmlImportTitle: $('xmlImportTitle'),
    xmlImportPill: $('xmlImportPill'), xmlImportSummary: $('xmlImportSummary'),
    xmlImportErrorList: $('xmlImportErrorList'), xmlImportWarningList: $('xmlImportWarningList'),
    maxJvRecommendation: $('maxJvRecommendation'), maxJvRecommendationText: $('maxJvRecommendationText'),

    stepper: $('stepper'), sections: document.querySelectorAll('.flow-section'),

    uploadCard: $('uploadCard'), dropzone: $('dropzone'), fileInput: $('fileInput'),
    downloadTemplateBtn: $('downloadTemplateBtn'), fileCard: $('fileCard'), fileTypeIcon: $('fileTypeIcon'),
    fileName: $('fileName'), fileMeta: $('fileMeta'), fileStatus: $('fileStatus'),
    replaceFileBtn: $('replaceFileBtn'), removeFileBtn: $('removeFileBtn'),
    fileListPanel: $('fileListPanel'), fileListMeta: $('fileListMeta'), fileList: $('fileList'),
    uploadLimitPill: $('uploadLimitPill'),
    definitionFilePanel: $('definitionFilePanel'), definitionFileSelect: $('definitionFileSelect'),
    definitionFileHint: $('definitionFileHint'), definitionFileInline: $('definitionFileInline'),
    definitionFileSelectCard: $('definitionFileSelectCard'), definitionFileInlineStatus: $('definitionFileInlineStatus'),
    fatalAlert: $('fatalAlert'), fatalTitle: $('fatalTitle'), fatalMessage: $('fatalMessage'),
    fatalDebug: $('fatalDebug'), fatalDebugBody: $('fatalDebugBody'),
    uploadFoot: $('uploadFoot'), loadDemoBtn: $('loadDemoBtn'),

    sourceExcelTab: $('sourceExcelTab'), sourceDirectTab: $('sourceDirectTab'),
    sourceExcelPane: $('sourceExcelPane'), sourceDirectPane: $('sourceDirectPane'),
    directAddRowBtn: $('directAddRowBtn'), directSampleBtn: $('directSampleBtn'), directClearBtn: $('directClearBtn'),
    directTableBody: $('directTableBody'), directTableWrap: $('directTableWrap'), directFoot: $('directFoot'),
    sourceStatusPill: $('sourceStatusPill'), sourceStatusText: $('sourceStatusText'), validateBtn: $('validateBtn'),

    applyBar: $('applyBar'), applyStatusPill: $('applyStatusPill'), applyStatusText: $('applyStatusText'),
    applyDataBtn: $('applyDataBtn'),
    accountCard: $('accountCard'), accountBalanceBtn: $('accountBalanceBtn'),
    downloadAccountReportBtn: $('downloadAccountReportBtn'), accountSourceInfo: $('accountSourceInfo'),
    accountSourceSelect: $('accountSourceSelect'), accountFileInput: $('accountFileInput'),
    accountUploadBtn: $('accountUploadBtn'), accountFeedback: $('accountFeedback'),
    definitionStatus: $('definitionStatus'), definitionStatusTitle: $('definitionStatusTitle'),
    definitionStatusText: $('definitionStatusText'), definitionStatusPill: $('definitionStatusPill'),
    definitionErrors: $('definitionErrors'), accountLivePanel: $('accountLivePanel'),
    definitionTotals: $('definitionTotals'), definitionTotalDebit: $('definitionTotalDebit'),
    definitionTotalDebitSub: $('definitionTotalDebitSub'), definitionTotalCredit: $('definitionTotalCredit'),
    definitionTotalCreditSub: $('definitionTotalCreditSub'), definitionTotalDiff: $('definitionTotalDiff'),
    definitionTotalStatus: $('definitionTotalStatus'), definitionTotalStatusCard: $('definitionTotalStatusCard'),
    accountLiveMeta: $('accountLiveMeta'), accountLiveBody: $('accountLiveBody'),
    accountLiveSummary: $('accountLiveSummary'), accountLiveCoverage: $('accountLiveCoverage'),
    accountLiveTotalDebit: $('accountLiveTotalDebit'), accountLiveTotalDebitSub: $('accountLiveTotalDebitSub'),
    accountLiveTotalCredit: $('accountLiveTotalCredit'), accountLiveTotalCreditSub: $('accountLiveTotalCreditSub'),
    accountLiveTotalDiff: $('accountLiveTotalDiff'), accountLiveStatusText: $('accountLiveStatusText'),
    accountLiveStatusCard: $('accountLiveStatusCard'), accountLiveTotalBalance: $('accountLiveTotalBalance'),
    accountLiveTotalBalanceSub: $('accountLiveTotalBalanceSub'),
    accountLiveDialog: $('accountLiveDialog'), accountLiveError: $('accountLiveError'),
    accountReportDialog: $('accountReportDialog'), accountReportMeta: $('accountReportMeta'),
    accountReportMetaTitle: $('accountReportMetaTitle'), accountReportMetaDetail: $('accountReportMetaDetail'),
    accountReportStatusPill: $('accountReportStatusPill'),
    accountReportFeedback: $('accountReportFeedback'), accountReportError: $('accountReportError'),
    downloadAccountReportExcelBtn: $('downloadAccountReportExcelBtn'),
    downloadAccountReportPdfBtn: $('downloadAccountReportPdfBtn'),
    bulkSetLauncher: $('bulkSetLauncher'), bulkSetOpenBtn: $('bulkSetOpenBtn'),
    bulkSetDialog: $('bulkSetDialog'), bulkSetBody: $('bulkSetBody'),
    bulkDebitInput: $('bulkDebitInput'), bulkCreditInput: $('bulkCreditInput'),
    bulkDebitDec: $('bulkDebitDec'), bulkDebitInc: $('bulkDebitInc'),
    bulkCreditDec: $('bulkCreditDec'), bulkCreditInc: $('bulkCreditInc'),
    bulkCompositionPill: $('bulkCompositionPill'), bulkCompositionError: $('bulkCompositionError'),
    bulkPreviewMeta: $('bulkPreviewMeta'), bulkPreviewWrap: $('bulkPreviewWrap'),
    bulkPreviewHead: $('bulkPreviewHead'), bulkPreviewBody: $('bulkPreviewBody'),
    bulkPreviewEmpty: $('bulkPreviewEmpty'), bulkPreviewEmptyText: $('bulkPreviewEmptyText'),
    bulkSetSlots: $('bulkSetSlots'), bulkSetSummary: $('bulkSetSummary'), bulkApplyBtn: $('bulkApplyBtn'),
    accountPickerList: $('accountPickerList'),
    bulkConfirmDialog: $('bulkConfirmDialog'), bulkConfirmComposition: $('bulkConfirmComposition'),
    bulkConfirmCount: $('bulkConfirmCount'), bulkConfirmRows: $('bulkConfirmRows'),
    bulkConfirmMapping: $('bulkConfirmMapping'), bulkConfirmCancel: $('bulkConfirmCancel'),
    bulkConfirmApply: $('bulkConfirmApply'), bulkConfirmFiles: $('bulkConfirmFiles'),
    bulkScopePanel: $('bulkScopePanel'), bulkScopeModePill: $('bulkScopeModePill'),
    bulkScopeFileList: $('bulkScopeFileList'), bulkScopeSummary: $('bulkScopeSummary'),
    bulkScopeModeRadios: document.querySelectorAll('input[name="bulkScopeMode"]'),
    definitionGroupsMeta: $('definitionGroupsMeta'), definitionGroups: $('definitionGroups'),
    definitionEmpty: $('definitionEmpty'), definitionPager: $('definitionPager'),
    definitionPageInfo: $('definitionPageInfo'), definitionPagerNav: $('definitionPagerNav'),
    definitionPrevBtn: $('definitionPrevBtn'), definitionNextBtn: $('definitionNextBtn'),
    definitionPageIndicator: $('definitionPageIndicator'),
    accountNameOptions: $('accountNameOptions'),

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
    exportPlanId: $('exportPlanId'), exportModePanel: $('exportModePanel'), exportModeHint: $('exportModeHint'),
    exportModeRadios: document.querySelectorAll('input[name="exportMode"]'),
    generateBtn: $('generateBtn'), generateBtnLabel: $('generateBtnLabel'),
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
    settingTransactionsPerPage: $('settingTransactionsPerPage'), settingPageSizePill: $('settingPageSizePill'),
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
    downloadErrorsDialogBtn: $('downloadErrorsDialogBtn'),

    installAppBtn: $('installAppBtn'),
    aboutLogo: $('aboutLogo'), aboutTagline: $('aboutTagline'), aboutName: $('aboutName'),
    aboutDescription: $('aboutDescription'), aboutVersion: $('aboutVersion'), aboutBuild: $('aboutBuild'),
    aboutLicense: $('aboutLicense'), aboutPwaPill: $('aboutPwaPill'), aboutPwaStatus: $('aboutPwaStatus'),
    aboutCacheNote: $('aboutCacheNote'), aboutInstallBtn: $('aboutInstallBtn'), aboutAuthor: $('aboutAuthor'),
    aboutRepoLink: $('aboutRepoLink'), aboutFeatures: $('aboutFeatures'), aboutTech: $('aboutTech'),
    aboutMetaSource: $('aboutMetaSource'),

    settingsNavHistoryCount: $('settingsNavHistoryCount'), historyRefreshBtn: $('historyRefreshBtn'),
    historyClearBtn: $('historyClearBtn'), historyMetaPills: $('historyMetaPills'),
    historyPolicyInfo: $('historyPolicyInfo'),
    historySessions: $('historySessions'), historyEmpty: $('historyEmpty'),
    historyDetailDialog: $('historyDetailDialog'), historyDetailTitle: $('historyDetailTitle'),
    historyDetailAccurateTitle: $('historyDetailAccurateTitle'), historyDetailInputTitle: $('historyDetailInputTitle'),
    historyDetailVerificationTitle: $('historyDetailVerificationTitle'), historyDetailXmlTitle: $('historyDetailXmlTitle'),
    historyDetailPills: $('historyDetailPills'), historyDetailLoading: $('historyDetailLoading'),
    historyDetailContent: $('historyDetailContent'), historyDetailStatuses: $('historyDetailStatuses'),
    historyDetailAccurate: $('historyDetailAccurate'), historyDetailInput: $('historyDetailInput'),
    historyDetailRekening: $('historyDetailRekening'), historyDetailVerification: $('historyDetailVerification'),
    historyDetailXml: $('historyDetailXml'), historyDetailNote: $('historyDetailNote'),
    historyDetailDeleteBtn: $('historyDetailDeleteBtn'), historyDetailRestoreBtn: $('historyDetailRestoreBtn'),
    historyDeleteDialog: $('historyDeleteDialog'), historyDeleteKicker: $('historyDeleteKicker'),
    historyDeleteTitle: $('historyDeleteTitle'), historyDeleteObject: $('historyDeleteObject'),
    historyDeleteObjectSub: $('historyDeleteObjectSub'), historyDeleteDetails: $('historyDeleteDetails'),
    historyDeleteWarning: $('historyDeleteWarning'), historyDeleteCancel: $('historyDeleteCancel'),
    historyDeleteOk: $('historyDeleteOk')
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
  var TRANSACTIONS_PER_PAGE_OPTIONS = [5, 10, 20, 50];
  var DEFAULT_TRANSACTIONS_PER_PAGE = 5;

  // Internal direct-input rows keep 11 slots for worker/XML compatibility;
  // slot 3 (GL_ACCOUNT) is hidden and filled from the account definition UI.
  var DIRECT_FIELDS = ['JV_NUMBER', 'TRANS_DATE', 'TRANS_DESCRIPTION', 'GL_ACCOUNT', 'DEBIT', 'CREDIT', 'VENDOR_NO', 'LINE_DESCRIPTION', 'CURRENCY', 'RATE', 'CUSTOMER_NO'];
  var DIRECT_VISIBLE_FIELDS = [
    { field: 'JV_NUMBER', col: 0 },
    { field: 'TRANS_DATE', col: 1 },
    { field: 'TRANS_DESCRIPTION', col: 2 },
    { field: 'DEBIT', col: 4 },
    { field: 'CREDIT', col: 5 },
    { field: 'VENDOR_NO', col: 6 },
    { field: 'LINE_DESCRIPTION', col: 7 },
    { field: 'CURRENCY', col: 8 },
    { field: 'RATE', col: 9 },
    { field: 'CUSTOMER_NO', col: 10 }
  ];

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

  function makeEmptyCatalog() {
    return {
      defaultAccounts: [],
      defaultMeta: { source: 'Default Akun Ind.xls', sheetName: 'Lembar1' },
      userAccounts: [],
      userFileName: '',
      uploadedAt: 0,
      activeSource: 'default',
      loaded: false
    };
  }

  function makeEmptyDefinitions() {
    return {
      applied: false,
      data: null,
      assignments: {},
      entryText: {},
      lineByRow: {},
      page: 1,
      bulkComposition: { debit: 1, credit: 1 },
      bulkSlots: {},
      staleSummary: false
    };
  }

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
      branchName: '',
      transactionsPerPage: DEFAULT_TRANSACTIONS_PER_PAGE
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
    files: [],
    activeFileId: null,
    fileSeq: 0,
    parseQueue: [],
    parsingFileId: null,
    uploadMaxBytes: 100 * 1024 * 1024,
    exportMode: 'separate',
    bulkScopeMode: 'specific',
    bulkScopeSpecificId: null,
    bulkScopeSelected: {},
    bulkScopeOpen: false,
    validationRunId: 0,
    validationQueue: [],
    validationTotal: 0,
    validationDone: 0,
    validationCurrentId: null,
    validationResults: {},
    pendingStagedRequests: {},
    stagedRowsReqId: 0,
    accountReportBusy: false,
    accountCatalog: makeEmptyCatalog(),
    accountPicker: { input: null, targetType: 'bulk', slotKey: '', rowKey: '', results: [], activeIndex: 0, totalMatches: 0, open: false },
    definitions: makeEmptyDefinitions(),
    directRows: [],
    excelIsSample: false,
    excelSampleEdited: false,
    directIsSample: false,
    directSampleEdited: false,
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
    storageError: '',

    history: {
      debounceTimer: null,
      periodicTimer: null,
      queue: Promise.resolve(),
      editSeq: 0,
      dirty: false,
      lastResult: '',
      currentId: null,
      currentDetail: null,
      sessionId: null,
      sessions: [],
      snapshots: [],
      sessionToggles: {},
      deleteTarget: null,
      deleteBusy: false,
      listLoading: false,
      autoPrune: null,
      stats: null
    },
    snapshotReqId: 0,
    pendingSnapshotRequests: {},
    generatedXmlExcerpt: '',
    generatedXmlTruncated: false,
    appMeta: null,
    deferredInstallPrompt: null,
    swRegistration: null,
    swCacheName: '',
    swStatus: 'checking',
    initialized: false,
    pwaInstalled: false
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
      if (msg.runId === state.validationRunId) {
        var denom = Math.max(1, state.validationTotal || 1);
        var overall = ((state.validationDone || 0) * 100 + (Number(msg.percent) || 0)) / denom;
        var progressLabel = msg.label;
        if (denom > 1) {
          var curIndex = Math.min(denom, (state.validationDone || 0) + 1);
          progressLabel = 'File ' + curIndex + '/' + denom + ' · ' + (msg.label || 'Memverifikasi data…');
        }
        updateValidationProgress(overall, progressLabel);
      }
    } else if (msg.type === 'validated') {
      handleValidated(msg);
    } else if (msg.type === 'preview') {
      handlePreviewXml(msg);
    } else if (msg.type === 'previewRows') {
      handlePreviewRows(msg);
    } else if (msg.type === 'snapshotSource') {
      handleSnapshotSource(msg);
    } else if (msg.type === 'stagedRows') {
      handleStagedRowsMessage(msg);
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
      handleParseQueueFailure('Terjadi kesalahan pada worker: ' + message + ' Muat ulang file untuk melanjutkan.');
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

  function getActiveBranch() {
    var branches = (state.settings && state.settings.branches) || [];
    var code = state.settings ? state.settings.branchCode : '';
    return branches.filter(function (b) { return b.code === code; })[0] || branches[0] || makeDefaultBranch();
  }

  function renderConfigSummary() {
    var active = getActiveBranch();
    var exim = dom.eximId ? dom.eximId.value.trim() : '';
    var start = dom.startingId ? dom.startingId.value.trim() : '';
    if (dom.configSummaryIdentityName) {
      dom.configSummaryIdentityName.textContent = active.name || 'Tanpa nama';
    }
    if (dom.configSummaryIdentityCode) {
      dom.configSummaryIdentityCode.textContent = active.code || '—';
    }
    if (dom.configSummaryEximId) dom.configSummaryEximId.textContent = exim || '—';
    if (dom.configSummaryStartingId) dom.configSummaryStartingId.textContent = start || '—';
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
    renderConfigSummary();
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
    renderConfigSummary();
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
    if (state.initialized) scheduleHistorySnapshot('config', 'Parameter Accurate berubah');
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
      scheduleHistorySnapshot('config', 'Impor XML Accurate: parameter global diterapkan');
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

  var manualConfigSnapshot = null;

  function clearManualConfigErrors() {
    setFieldError(dom.branchCode, dom.branchCodeError, '');
    setFieldError(dom.eximId, dom.eximIdError, '');
    setFieldError(dom.startingId, dom.startingIdError, '');
    if (dom.identityError) {
      dom.identityError.hidden = true;
      dom.identityError.textContent = '';
    }
    if (dom.identityCode) dom.identityCode.removeAttribute('aria-invalid');
    if (dom.identityName) dom.identityName.removeAttribute('aria-invalid');
  }

  function openManualConfigDialog() {
    if (!dom.manualConfigDialog || state.busy) return;
    var branch = getActiveBranch();
    manualConfigSnapshot = {
      branchCode: branch.code,
      eximId: dom.eximId ? dom.eximId.value : Core.DEFAULTS.eximId,
      startingId: dom.startingId ? dom.startingId.value : String(Core.DEFAULTS.startingId)
    };
    populateBranchSelect(branch.code);
    if (dom.branchCode) dom.branchCode.value = branch.code;
    if (dom.eximId) dom.eximId.value = manualConfigSnapshot.eximId;
    if (dom.startingId) dom.startingId.value = manualConfigSnapshot.startingId;
    if (dom.identityCode) dom.identityCode.value = '';
    if (dom.identityName) dom.identityName.value = '';
    clearManualConfigErrors();
    openDialog(dom.manualConfigDialog);
    if (dom.manualConfigOpenBtn) dom.manualConfigOpenBtn.setAttribute('aria-expanded', 'true');
    if (dom.branchCode) {
      try { dom.branchCode.focus(); } catch (error) { /* ignore */ }
    }
  }

  function restoreManualConfigSnapshot() {
    if (!manualConfigSnapshot) return;
    var snapshot = manualConfigSnapshot;
    manualConfigSnapshot = null;
    var branches = (state.settings && state.settings.branches) || [];
    if (dom.branchCode && branches.some(function (b) { return b.code === snapshot.branchCode; })) {
      dom.branchCode.value = snapshot.branchCode;
    }
    if (dom.eximId) dom.eximId.value = snapshot.eximId;
    if (dom.startingId) dom.startingId.value = snapshot.startingId;
    if (dom.identityCode) dom.identityCode.value = '';
    if (dom.identityName) dom.identityName.value = '';
    clearManualConfigErrors();
    validateConfig();
  }

  async function handleManualConfigSubmit(event) {
    if (event) event.preventDefault();
    if (!dom.manualConfigDialog) return;
    clearManualConfigErrors();
    var branches = (state.settings.branches || []).slice();
    var selectedCode = dom.branchCode ? dom.branchCode.value.trim() : '';
    var newCode = dom.identityCode ? dom.identityCode.value.trim() : '';
    var newName = dom.identityName ? dom.identityName.value.trim() : '';
    var errors = {};
    if (newCode || newName) {
      if (!newCode) errors.identity = 'BranchCode wajib diisi untuk menambah identitas baru.';
      else if (newCode.length > 40) errors.identity = 'BranchCode maksimal 40 karakter.';
      else if (!/^[A-Za-z0-9._-]+$/.test(newCode)) errors.identity = 'Gunakan huruf, angka, titik, _ atau -.';
      else if (newName.length > 80) errors.identity = 'Nama perusahaan cabang maksimal 80 karakter.';
      else if (branches.some(function (b) { return b.code.toLowerCase() === newCode.toLowerCase(); })) {
        errors.identity = 'BranchCode sudah ada dalam daftar identitas.';
      }
    }
    if (!errors.identity) {
      if (!selectedCode) errors.branch = 'Pilih atau daftarkan identitas Accurate terlebih dahulu.';
      else if (selectedCode.length > 40) errors.branch = 'Maksimal 40 karakter.';
      else if (!/^[A-Za-z0-9._-]+$/.test(selectedCode)) errors.branch = 'Gunakan huruf, angka, titik, _ atau -.';
      else if (!branches.some(function (b) { return b.code === selectedCode; })) errors.branch = 'Pilih identitas yang tersimpan.';
    }
    var exim = dom.eximId ? dom.eximId.value.trim() : '';
    if (!/^\d{1,6}$/.test(exim)) errors.exim = 'Harus angka bulat, maks. 6 digit.';
    var startRaw = dom.startingId ? dom.startingId.value.trim() : '';
    var start = Number(startRaw);
    if (!startRaw || !/^\d+$/.test(startRaw) || !Number.isSafeInteger(start) || start < 1 || start > 900000000) {
      errors.start = 'Bilangan bulat 1–900.000.000.';
    }
    if (errors.identity) {
      setFieldError(dom.identityCode, dom.identityError, errors.identity);
      if (dom.identityName) dom.identityName.setAttribute('aria-invalid', 'true');
    }
    setFieldError(dom.branchCode, dom.branchCodeError, errors.branch || '');
    setFieldError(dom.eximId, dom.eximIdError, errors.exim || '');
    setFieldError(dom.startingId, dom.startingIdError, errors.start || '');
    if (Object.keys(errors).length) {
      var focusEl = errors.identity
        ? (newCode || !dom.identityName ? dom.identityCode : dom.identityName)
        : errors.branch ? dom.branchCode : errors.exim ? dom.eximId : dom.startingId;
      if (focusEl) {
        try { focusEl.focus(); } catch (error) { /* ignore */ }
      }
      return;
    }

    var active;
    var createdNew = !!newCode;
    if (createdNew) {
      active = {
        id: 'br-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7),
        code: newCode,
        name: newName
      };
      branches.push(active);
    } else {
      active = branches.filter(function (b) { return b.code === selectedCode; })[0];
    }
    state.settings.branches = branches;
    state.settings.branchCode = active.code;
    state.settings.branchName = active.name || '';
    state.settings.defaultBranchId = active.id;
    dom.eximId.value = exim;
    dom.startingId.value = String(start);
    state.savedSettings = cloneSettings(state.settings);
    populateBranchSelect(active.code);

    var persisted = false;
    var persistError = '';
    if (dom.manualConfigSaveBtn) dom.manualConfigSaveBtn.disabled = true;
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
    if (dom.manualConfigSaveBtn) dom.manualConfigSaveBtn.disabled = false;
    manualConfigSnapshot = null;
    if (dom.manualConfigDialog && dom.manualConfigDialog.open) dom.manualConfigDialog.close();
    onConfigChanged();
    if (createdNew) {
      addLog('IDENTITAS', 'Identitas Accurate baru ditambahkan manual: [' + active.code + ', ' + (active.name || '-') + '].', persisted ? 'ok' : 'warn', { quiet: true });
    }
    addLog('KONFIG', 'Parameter global diterapkan manual: BranchCode ' + active.code + ', EximID ' + exim + ', Starting ID ' + Core.formatInteger(start) + '.', 'info', { quiet: true });
    if (!persisted) {
      addLog('KONFIG', 'Pengaturan tidak dapat disimpan ke IndexedDB (' + persistError + '); parameter tetap diterapkan pada sesi ini.', 'warn', { quiet: true });
    }
    if (createdNew) {
      showToast('Identitas ' + active.code + ' ditambahkan' + (persisted ? ' dan disimpan.' : ' untuk sesi ini.'));
    } else {
      showToast('Parameter global diterapkan: ' + active.code + ' · EximID ' + exim + ' · Starting ID ' + Core.formatInteger(start) + '.');
    }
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
    dom.statJvsSub.textContent = 'grup Voucher No. unik';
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
      var previewErrors = state.errors.slice(0, 3);
      previewErrors.forEach(function (err) {
        var li = document.createElement('li');
        var meta = document.createElement('span');
        meta.className = 'err-meta';
        var filePrefix = err.fileName ? err.fileName + ' · ' : '';
        var locText = err.location && err.location !== '—'
          ? err.location
          : ('Baris ' + (err.row != null ? err.row : '—'));
        meta.textContent = filePrefix + locText + (err.jv ? ' · ' + err.jv : '') + (err.cell ? ' · ' + err.cell : '');
        li.appendChild(meta);
        li.appendChild(document.createTextNode(' — ' + err.message + (err.hint ? ' Saran: ' + err.hint : '')));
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

  function effectiveExportMode() {
    if (state.source !== 'excel' || state.files.length <= 1) return 'combined';
    return state.exportMode === 'separate' ? 'separate' : 'combined';
  }

  function updateExportModeUI() {
    var multi = state.source === 'excel' && state.files.length > 1;
    if (dom.exportModePanel) dom.exportModePanel.hidden = !multi;
    for (var i = 0; i < dom.exportModeRadios.length; i++) {
      dom.exportModeRadios[i].checked = dom.exportModeRadios[i].value === state.exportMode;
    }
    if (dom.exportModeHint) {
      var mode = effectiveExportMode();
      dom.exportModeHint.textContent = mode === 'separate'
        ? 'Mode terpisah: ZIP utama berisi satu sub ZIP per file sumber. Nama sub ZIP dinormalisasi dari nama file; bentrok nama mendapat akhiran _2, _3, dst. Penomoran ID dimulai ulang dari Starting ID untuk tiap file.'
        : 'Mode disatukan: seluruh XML diletakkan langsung di root ZIP utama dengan nama batch diawali nama file sumber yang dinormalisasi. Penomoran ID berlanjut lintas file.';
    }
  }

  function allSourceDefinitionsComplete() {
    if (state.source === 'direct') return !!(state.definitions.applied && definitionsComplete(state.definitions));
    if (!state.files.length) return false;
    for (var i = 0; i < state.files.length; i++) {
      var rec = state.files[i];
      if (rec.parseState !== 'ready' || !rec.definitions || !rec.definitions.applied || !definitionsComplete(rec.definitions)) return false;
    }
    return true;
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

    var multi = state.source === 'excel' && state.files.length > 1 && state.files.some(function (r) { return !!r.summary; });
    var batches = Math.ceil(include / maxJv);
    var width = Math.max(3, String(batches).length);
    var lastBatch = 'batch_' + String(batches).padStart(width, '0') + '.xml';
    var startId = Number(dom.startingId.value);
    var validStart = state.configValid && Number.isInteger(startId) && startId >= 1;
    var mode = effectiveExportMode();

    if (multi) {
      var validatedRecords = state.files.filter(function (r) { return !!r.summary; });
      var totalBatches = 0;
      var sourceFiles = 0;
      var names = [];
      for (var pi = 0; pi < validatedRecords.length; pi++) {
        var recPlan = validatedRecords[pi];
        var jvN = (recPlan.summary && recPlan.summary.validJvs) || 0;
        if (!jvN) continue;
        sourceFiles++;
        totalBatches += Math.ceil(jvN / maxJv);
        names.push((recPlan.meta && recPlan.meta.name) || 'File');
      }
      pill.className = 'pill pill--teal';
      pill.textContent = Core.formatInteger(totalBatches) + ' file XML · ' + Core.formatInteger(sourceFiles) + ' sumber';
      dom.exportPlanTitle.textContent = mode === 'separate'
        ? Core.formatInteger(totalBatches) + ' XML dalam ' + Core.formatInteger(sourceFiles) + ' sub ZIP terpisah'
        : Core.formatInteger(totalBatches) + ' XML disatukan dalam 1 arsip ZIP';
      dom.exportPlanDesc.textContent = Core.formatInteger(include) + ' JV · maks. ' + Core.formatInteger(maxJv) + ' JV per XML · ' +
        (mode === 'separate'
          ? 'tiap sub ZIP mulai ID ' + (validStart ? Core.formatInteger(startId) : '—')
          : (validStart ? 'ID ' + Core.formatInteger(startId) + '–' + Core.formatInteger(startId + include - 1) : 'ID mengikuti Starting ID'));
      if (validStart) {
        dom.exportPlanId.hidden = false;
        dom.exportPlanId.textContent = sourceFiles + ' file';
      } else {
        dom.exportPlanId.hidden = true;
      }
      updateExportModeUI();
      return;
    }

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
    updateExportModeUI();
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
    } else if (!allSourceDefinitionsComplete()) {
      hint = state.source === 'excel' && state.files.length > 1
        ? 'Lengkapi Definisi Nama & Nomor Akun untuk seluruh file sebelum memproses XML.'
        : 'Lengkapi Definisi Nama & Nomor Akun untuk seluruh transaksi sebelum memproses XML.';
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
    } else if (state.source === 'excel' && state.files.some(function (r) { return !r.summary; })) {
      var pendingCount = state.files.filter(function (r) { return !r.summary; }).length;
      hint = 'Masih ada ' + Core.formatInteger(pendingCount) + ' file yang belum diverifikasi. Jalankan Verifikasi Data untuk seluruh file sebelum ekspor.';
      tone = 'warn';
    } else {
      can = true;
      var maxJvNow = Number(dom.maxJv.value) || 1000;
      var batches = state.source === 'excel'
        ? state.files.reduce(function (sum, r) { return sum + Math.ceil(((r.summary && r.summary.validJvs) || 0) / maxJvNow); }, 0)
        : Math.ceil(s.validJvs / maxJvNow);
      if (state.source === 'excel' && state.files.length > 1) {
        var modeNow = effectiveExportMode();
        var sourceCount = state.files.filter(function (r) { return r.summary && r.summary.validJvs > 0; }).length;
        hint = 'Siap. ' + Core.formatInteger(s.validJvs) + ' JV valid dari ' + Core.formatInteger(sourceCount) +
          ' file akan dipecah menjadi ' + Core.formatInteger(batches) + ' file XML dan dikemas ' +
          (modeNow === 'separate' ? 'ke sub ZIP terpisah di dalam 1 arsip ZIP utama.' : 'langsung ke dalam 1 arsip ZIP utama.');
      } else {
        hint = 'Siap. ' + Core.formatInteger(s.validJvs) + ' JV valid akan dipecah menjadi ' + Core.formatInteger(batches) + ' file XML dan dikemas ke 1 arsip ZIP.';
      }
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
    updateExportModeUI();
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
    for (var vi = 0; vi < DIRECT_VISIBLE_FIELDS.length; vi++) {
      var field = DIRECT_VISIBLE_FIELDS[vi].field;
      var c = DIRECT_VISIBLE_FIELDS[vi].col;
      var td = document.createElement('td');
      var input = document.createElement('input');
      input.type = 'text';
      input.className = 'direct-input' + (field === 'DEBIT' || field === 'CREDIT' || field === 'RATE' ? ' num' : '');
      input.setAttribute('data-field', field);
      input.setAttribute('data-col', String(c));
      input.setAttribute('aria-label', Core.fieldLabel(field) + ' baris ' + (index + 1));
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

  function appendDirectRowElement(index) {
    if (!dom.directTableBody) return null;
    var rowEl = createDirectRow(index);
    dom.directTableBody.appendChild(rowEl);
    return rowEl;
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

  /* ------------------------------------------------------------------ */
  /* Account catalog, definitions, live balance, bulk set & report      */
  /* ------------------------------------------------------------------ */
  function sanitizeAccountRecord(raw, forceZeroBalance) {
    if (!raw) return null;
    var no = Core.normalizeAccountNumber(raw.no != null ? raw.no : raw.accountNo);
    var name = String(raw.name != null ? raw.name : '').trim();
    if (!no || !name) return null;
    var opening = forceZeroBalance ? 0 : (Number(raw.openingBalanceCents) || 0);
    var ending = forceZeroBalance ? 0 : (Number(raw.endingBalanceCents) || opening);
    return {
      no: no,
      name: name,
      type: String(raw.type || 'Tanpa Tipe').trim() || 'Tanpa Tipe',
      level: Core && Core.resolveAccountLevel ? Core.resolveAccountLevel(raw) : Math.max(1, Number(raw.level) || 1),
      openingBalanceCents: opening,
      endingBalanceCents: ending
    };
  }

  function activeAccounts() {
    var cat = state.accountCatalog;
    if (cat.activeSource === 'user' && cat.userAccounts.length) return cat.userAccounts;
    return cat.defaultAccounts;
  }

  function activeAccountLabel() {
    var cat = state.accountCatalog;
    if (cat.activeSource === 'user' && cat.userAccounts.length) return 'Daftar unggahan "' + (cat.userFileName || 'file') + '"';
    return 'Default Accurate 5 (' + (cat.defaultMeta.source || 'Default Akun Ind.xls') + ')';
  }

  function loadEmbeddedDefaultAccounts() {
    var cat = state.accountCatalog;
    var embedded = window.ACCURATE_DEFAULT_ACCOUNTS;
    cat.defaultAccounts = [];
    if (embedded && Array.isArray(embedded.accounts)) {
      cat.defaultMeta = {
        source: embedded.source || 'Default Akun Ind.xls',
        sheetName: embedded.sheetName || 'Lembar1'
      };
      for (var i = 0; i < embedded.accounts.length; i++) {
        var acc = sanitizeAccountRecord(embedded.accounts[i], true);
        if (acc) cat.defaultAccounts.push(acc);
      }
    }
    if (!cat.defaultAccounts.length) {
      cat.defaultAccounts = [];
    }
    cat.loaded = true;
    refreshAccountCatalogUI();
  }

  async function restoreSavedAccountList() {
    if (!Storage || !Storage.supported() || !Storage.readAccountList) return;
    try {
      var saved = await Storage.readAccountList();
      if (!saved) return;
      var cat = state.accountCatalog;
      if (Array.isArray(saved.userAccounts) && saved.userAccounts.length) {
        cat.userAccounts = [];
        for (var i = 0; i < saved.userAccounts.length; i++) {
          var acc = sanitizeAccountRecord(saved.userAccounts[i], false);
          if (acc) cat.userAccounts.push(acc);
        }
        cat.userFileName = String(saved.userFileName || 'Daftar Akun.xls');
        cat.uploadedAt = Number(saved.uploadedAt) || 0;
        cat.activeSource = saved.activeSource === 'user' && cat.userAccounts.length ? 'user' : 'default';
        refreshAccountCatalogUI();
        if (state.definitions.applied) handleCatalogChanged({ silent: true });
      }
    } catch (error) {
      /* riwayat daftar akun gagal dipulihkan; default tetap tersedia */
    }
  }

  function refreshAccountCatalogUI() {
    var cat = state.accountCatalog;
    var accounts = activeAccounts();
    if (dom.accountNameOptions) {
      dom.accountNameOptions.innerHTML = '';
      var frag = document.createDocumentFragment();
      for (var i = 0; i < accounts.length; i++) {
        var opt = document.createElement('option');
        opt.value = accounts[i].name;
        opt.label = accounts[i].no + ' · ' + accounts[i].type;
        frag.appendChild(opt);
      }
      dom.accountNameOptions.appendChild(frag);
    }
    if (dom.accountSourceSelect) {
      var userOpt = dom.accountSourceSelect.querySelector('option[value="user"]');
      if (userOpt) {
        userOpt.disabled = !cat.userAccounts.length;
        userOpt.textContent = cat.userAccounts.length
          ? 'Daftar Unggahan Saya (' + Core.formatInteger(cat.userAccounts.length) + ')'
          : 'Daftar Unggahan Saya';
      }
      var active = cat.activeSource === 'user' && cat.userAccounts.length ? 'user' : 'default';
      cat.activeSource = active;
      dom.accountSourceSelect.value = active;
    }
    if (dom.accountSourceInfo) {
      if (cat.activeSource === 'user' && cat.userAccounts.length) {
        var uploadedLabel = cat.uploadedAt ? ' · diunggah ' + formatDateTime(cat.uploadedAt) : '';
        dom.accountSourceInfo.textContent = 'Aktif: ' + cat.userFileName + ' · ' + Core.formatInteger(cat.userAccounts.length) +
          ' akun · saldo akhir dibaca dari file' + uploadedLabel;
      } else if (cat.defaultAccounts.length) {
        dom.accountSourceInfo.textContent = 'Aktif: Default ' + cat.defaultMeta.source + ' (' + cat.defaultMeta.sheetName + ') · ' +
          Core.formatInteger(cat.defaultAccounts.length) + ' akun · seluruh saldo default Rp 0';
      } else {
        dom.accountSourceInfo.textContent = 'Daftar akun default tidak termuat. Unggah daftar akun Accurate 5.';
      }
    }
  }

  function resolveAccountName(value) {
    return resolveAccountReference(value);
  }

  function resolveAccountReference(value) {
    return Core.resolveAccountReference(value, activeAccounts());
  }

  function applyAssignmentFromText(line, text, defsArg) {
    var defs = defsArg || state.definitions;
    var rowKey = String(line.rowNumber);
    var res = resolveAccountReference(text);
    if (res.ok) {
      defs.assignments[rowKey] = { accountNo: res.accountNo, name: res.account.name };
      defs.entryText[rowKey] = res.account.name;
      line.accountNo = res.accountNo;
      line.accountName = res.account.name;
      return {
        ok: true, account: res.account, formatted: !!res.formatted,
        original: res.original || String(text == null ? '' : text).trim(), error: ''
      };
    }
    delete defs.assignments[rowKey];
    if (String(text == null ? '' : text).trim()) defs.entryText[rowKey] = String(text);
    else delete defs.entryText[rowKey];
    line.accountNo = '';
    line.accountName = '';
    return { ok: false, error: res.error || '', empty: !!res.empty };
  }

  function revalidateDefinitionsAssignments(defs) {
    if (!defs || !defs.applied || !defs.data) return false;
    var changed = false;
    var groups = defs.data.groups || [];
    for (var g = 0; g < groups.length; g++) {
      for (var i = 0; i < groups[g].rows.length; i++) {
        var line = groups[g].rows[i];
        var rowKey = String(line.rowNumber);
        var text = defs.entryText[rowKey];
        if (text === undefined) text = '';
        var prev = defs.assignments[rowKey];
        var res = applyAssignmentFromText(line, text, defs);
        var next = defs.assignments[rowKey];
        if ((prev && prev.accountNo) !== (next && next.accountNo) || (prev && prev.name) !== (next && next.name)) changed = true;
        if (!res.ok && text) changed = true;
      }
    }
    return changed;
  }

  function revalidateAssignmentsAgainstCatalog() {
    var changed = false;
    if (state.source === 'direct') {
      changed = revalidateDefinitionsAssignments(state.definitions);
      syncAssignmentsToTargetsFor(state.definitions, null);
      return changed;
    }
    for (var i = 0; i < state.files.length; i++) {
      var rec = state.files[i];
      if (!rec.definitions || !rec.definitions.applied) continue;
      if (revalidateDefinitionsAssignments(rec.definitions)) changed = true;
      syncAssignmentsToTargetsFor(rec.definitions, rec);
    }
    return changed;
  }

  function syncAssignmentsToTargetsFor(defs, rec) {
    if (!defs || !defs.applied || !defs.data) return;
    var groups = defs.data.groups || [];
    var isDirect = !rec && state.source === 'direct';
    if (isDirect) {
      for (var g = 0; g < groups.length; g++) {
        for (var i = 0; i < groups[g].rows.length; i++) {
          var line = groups[g].rows[i];
          var row = state.directRows[line.rowIndex];
          if (!row) continue;
          var assignment = defs.assignments[String(line.rowNumber)];
          row[3] = assignment ? assignment.accountNo : '';
        }
      }
      return;
    }
    var mapping = [];
    for (var gg = 0; gg < groups.length; gg++) {
      for (var li = 0; li < groups[gg].rows.length; li++) {
        var ln = groups[gg].rows[li];
        var asg = defs.assignments[String(ln.rowNumber)];
        mapping.push({ rowNumber: ln.rowNumber, accountNo: asg ? asg.accountNo : '' });
      }
    }
    postToWorker({
      type: 'applyStagedAccounts',
      fileId: (rec && rec.id) || state.activeFileId,
      mapping: mapping
    });
  }

  function syncAssignmentsToTargets() {
    if (!state.definitions.applied || !state.definitions.data) return;
    if (state.source === 'direct') {
      syncAssignmentsToTargetsFor(state.definitions, null);
      return;
    }
    syncAssignmentsToTargetsFor(state.definitions, activeFileRecord());
  }

  function getDefinitionStats(defsArg) {
    var defs = defsArg || state.definitions;
    if (!defs || !defs.applied || !defs.data) {
      return { applied: false, total: 0, assigned: 0, missing: 0, invalid: 0, complete: false,
        groupCount: 0, balancedCount: 0, unbalancedCount: 0, errors: [] };
    }
    var groups = defs.data.groups || [];
    var total = 0, assigned = 0, invalid = 0;
    var errors = [];
    var balancedCount = 0;
    for (var g = 0; g < groups.length; g++) {
      var grp = groups[g];
      if (grp.balanced) balancedCount++;
      for (var i = 0; i < grp.rows.length; i++) {
        var line = grp.rows[i];
        total++;
        var rowKey = String(line.rowNumber);
        if (defs.assignments[rowKey]) assigned++;
        var text = defs.entryText[rowKey];
        if (text && !defs.assignments[rowKey]) {
          invalid++;
          if (errors.length < 12) {
            var res = resolveAccountReference(text);
            errors.push('Baris ' + line.rowNumber + ': ' + (res.error || ('Nama atau No. Akun "' + text + '" belum valid.')));
          }
        }
      }
      if (grp.errors && grp.errors.length) {
        for (var ge = 0; ge < grp.errors.length; ge++) {
          if (errors.length < 12) errors.push('Transaksi ' + (grp.voucher || '(tanpa Voucher No.)') + ': ' + grp.errors[ge]);
        }
      }
      for (var lr = 0; lr < grp.rows.length; lr++) {
        var lne = grp.rows[lr];
        if (lne.errors && lne.errors.length) {
          for (var le = 0; le < lne.errors.length; le++) {
            if (errors.length < 12) errors.push('Baris ' + lne.rowNumber + ': ' + lne.errors[le]);
          }
        }
      }
    }
    var missing = total - assigned;
    if (missing > 0 && !invalid) {
      errors.unshift(Core.formatInteger(missing) + ' baris belum memiliki Nama Akun yang valid.');
    }
    return {
      applied: true,
      total: total,
      assigned: assigned,
      missing: missing,
      invalid: invalid,
      complete: total > 0 && assigned === total,
      groupCount: groups.length,
      balancedCount: balancedCount,
      unbalancedCount: groups.length - balancedCount,
      errors: errors
    };
  }

  function definitionsComplete(defsArg) {
    return getDefinitionStats(defsArg).complete;
  }

  function updateApplyState() {
    if (!dom.applyDataBtn) return;
    var rec = state.source === 'excel' ? activeFileRecord() : null;
    var hasData = state.source === 'direct' ? hasDirectData() : !!(rec && rec.parseState === 'ready');
    var busy = state.busy || state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating' || !!state.applyingData;
    var pill = dom.applyStatusPill;
    var text = dom.applyStatusText;
    var label = dom.applyDataBtn.querySelector('span');
    if (state.definitions.applied) {
      if (pill) { pill.className = 'pill pill--ok'; pill.textContent = 'Data diterapkan'; }
      if (text) text.textContent = 'Data sudah disetujui. Tabel Definisi Nama & Nomor Akun aktif di bawah.';
      dom.applyDataBtn.disabled = true;
      if (label) label.textContent = 'Data Diterapkan';
      return;
    }
    if (state.applyingData) {
      if (pill) { pill.className = 'pill pill--muted'; pill.textContent = 'Menyiapkan…'; }
      if (text) text.textContent = 'Membaca baris data untuk tabel definisi…';
      dom.applyDataBtn.disabled = true;
      if (label) label.textContent = 'Menyiapkan…';
      return;
    }
    if (hasData) {
      var n = state.source === 'direct' ? countDirectRows() : (rec.rowCount || 0);
      if (pill) { pill.className = 'pill pill--teal'; pill.textContent = Core.formatInteger(n) + ' baris siap'; }
      if (text) text.textContent = 'Tekan Pakai Data untuk menampilkan tabel Definisi Nama & Nomor Akun.';
      dom.applyDataBtn.disabled = busy;
      if (label) label.textContent = 'Pakai Data';
      return;
    }
    if (state.source === 'excel' && rec && rec.parseState === 'error') {
      if (pill) { pill.className = 'pill pill--danger'; pill.textContent = 'File gagal diproses'; }
      if (text) text.textContent = rec.parseError || 'Hapus file bermasalah atau unggah ulang file template yang benar.';
      dom.applyDataBtn.disabled = true;
      if (label) label.textContent = 'Pakai Data';
      return;
    }
    if (pill) { pill.className = 'pill pill--muted'; pill.textContent = (state.phase === 'parsing' || state.files.some(function (f) { return f.parseState === 'parsing'; })) ? 'Membaca…' : 'Belum ada data'; }
    if (text) text.textContent = state.phase === 'parsing'
      ? 'Membaca file Excel…'
      : 'Unggah file Excel template atau isi input langsung, lalu tekan Pakai Data.';
    dom.applyDataBtn.disabled = true;
    if (label) label.textContent = 'Pakai Data';
  }

  function clearDefinitionState() {
    if (!state.definitions.applied) {
      updateApplyState();
      return;
    }
    state.definitions = makeEmptyDefinitions();
    if (state.source === 'direct') {
      for (var dr = 0; dr < state.directRows.length; dr++) {
        if (state.directRows[dr]) state.directRows[dr][3] = '';
      }
    }
    if (dom.accountCard) dom.accountCard.hidden = true;
    if (dom.definitionGroups) dom.definitionGroups.innerHTML = '';
    if (dom.definitionEmpty) dom.definitionEmpty.hidden = true;
    if (dom.definitionPager) dom.definitionPager.hidden = true;
    if (dom.definitionErrors) { dom.definitionErrors.hidden = true; dom.definitionErrors.innerHTML = ''; }
    updateDefinitionTotals();
    if (dom.accountLiveBody) dom.accountLiveBody.innerHTML = '';
    if (dom.accountLiveDialog && dom.accountLiveDialog.open) dom.accountLiveDialog.close();
    if (dom.accountReportDialog && dom.accountReportDialog.open) dom.accountReportDialog.close();
    if (dom.bulkSetSlots) dom.bulkSetSlots.innerHTML = '';
    if (dom.bulkConfirmDialog && dom.bulkConfirmDialog.open) dom.bulkConfirmDialog.close();
    if (dom.bulkSetDialog && dom.bulkSetDialog.open) dom.bulkSetDialog.close();
    closeAccountPicker();
    updateApplyState();
  }

  function requestStagedRows() {
    return new Promise(function (resolve) {
      if (!state.worker) { resolve(null); return; }
      var reqId = ++state.stagedRowsReqId;
      var settled = false;
      var finish = function (payload) {
        if (settled) return;
        settled = true;
        delete state.pendingStagedRequests[reqId];
        resolve(payload || null);
      };
      state.pendingStagedRequests[reqId] = finish;
      setTimeout(function () { finish(null); }, 5000);
      try {
        state.worker.postMessage({ type: 'getStagedRows', reqId: reqId, fileId: state.activeFileId || '__direct__' });
      } catch (error) {
        finish(null);
      }
    });
  }

  function handleStagedRowsMessage(msg) {
    var pending = state.pendingStagedRequests[msg.reqId];
    if (!pending) return;
    pending({
      fileId: msg.fileId || null,
      rows: msg.rows || null,
      rowNumbers: msg.rowNumbers || [],
      meta: msg.meta || null,
      date1904: !!msg.date1904,
      sheetName: msg.sheetName || '',
      skippedRows: msg.skippedRows || 0
    });
  }

  async function applyDataToDefinitions() {
    if (state.busy || state.applyingData || state.definitions.applied) return;
    var activeRec = state.source === 'excel' ? activeFileRecord() : null;
    var activeKey = activeRec ? activeRec.id : '__direct__';
    var hasData = state.source === 'direct' ? hasDirectData() : !!(activeRec && activeRec.parseState === 'ready');
    if (!hasData) {
      showToast('Unggah file Excel template atau isi input langsung terlebih dahulu.');
      return;
    }
    state.applyingData = true;
    updateApplyState();
    try {
      var rows = [];
      var rowNumbers = [];
      var date1904 = false;
      var meta = {};
      if (state.source === 'direct') {
        for (var i = 0; i < state.directRows.length; i++) {
          rows.push(state.directRows[i].slice());
          rowNumbers.push(i + 1);
        }
        meta = { name: 'Input langsung', type: 'direct', size: 0, sheetName: '' };
      } else {
        var staged = await requestStagedRows();
        if (state.source !== 'excel' || state.activeFileId !== activeKey) return;
        if (!staged || !Array.isArray(staged.rows) || !staged.rows.length) {
          throw new Error('Baris file belum tersedia. Unggah ulang file template lalu coba lagi.');
        }
        rows = staged.rows;
        rowNumbers = (staged.rowNumbers && staged.rowNumbers.length) ? staged.rowNumbers : rows.map(function (_, idx) { return idx + 1; });
        date1904 = !!staged.date1904;
        meta = staged.meta || (state.stagedFile && state.stagedFile.meta) || {};
      }
      var data = Core.buildTransactionDefinitions(rows, rowNumbers, { date1904: date1904 });
      if (!data.groups.length) throw new Error('Tidak ada baris transaksi yang dapat didefinisikan.');
      state.definitions = makeEmptyDefinitions();
      state.definitions.applied = true;
      state.definitions.data = data;
      state.definitions.page = 1;
      for (var g = 0; g < data.groups.length; g++) {
        for (var r = 0; r < data.groups[g].rows.length; r++) {
          var line = data.groups[g].rows[r];
          state.definitions.lineByRow[String(line.rowNumber)] = line;
          line.accountNo = '';
          line.accountName = '';
        }
      }
      if (state.source === 'excel' && activeRec) {
        activeRec.definitions = state.definitions;
        activeRec.meta = meta || activeRec.meta;
      }
      if (state.summary || state.files.some(function (f) { return !!f.summary; })) invalidateValidatedForEdit();
      if (dom.accountCard) dom.accountCard.hidden = false;
      if (dom.accountFeedback) { dom.accountFeedback.hidden = true; dom.accountFeedback.textContent = ''; }
      refreshAccountCatalogUI();
      renderDefinitionGroups();
      renderBulkSet();
      updateDefinitionsUI();
      syncAssignmentsToTargets();
      renderFileList();
      renderFileSelectors();
      renderActiveFileCard();
      updateValidateState();
      addLog('DEFINISI', 'Data diterapkan' + (state.source === 'excel' && activeRec && activeRec.meta ? ' untuk "' + activeRec.meta.name + '"' : '') + ': ' +
        Core.formatInteger(data.groups.length) + ' transaksi / ' +
        Core.formatInteger(data.rowCount) + ' baris siap didefinisikan Nama Akunnya.', 'info');
      showToast('Data diterapkan. Lengkapi Definisi Nama & Nomor Akun.');
      var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
      if (dom.accountCard) {
        var top = dom.accountCard.getBoundingClientRect().top + window.scrollY - sectionOffset();
        window.scrollTo({ top: Math.max(0, top), behavior: reduce ? 'auto' : 'smooth' });
      }
      scheduleHistorySnapshot('definition', 'Data disetujui untuk definisi Nama Akun');
    } catch (error) {
      addLog('ERROR', 'Gagal menyiapkan definisi akun: ' + (error && error.message ? error.message : String(error)), 'error');
      showToast('Gagal menyiapkan definisi akun: ' + (error && error.message ? error.message : String(error)));
    } finally {
      state.applyingData = false;
      updateApplyState();
      updateValidateState();
    }
  }

  var BULK_MIN_SLOTS = 1;
  var BULK_MAX_SLOTS = 10;
  var BULK_PREVIEW_LIMIT = 100;
  var BULK_ACCOUNT_LIMIT = 80;

  function bulkClampCount(value) {
    var n = Math.round(Number(value));
    if (!Number.isFinite(n)) n = BULK_MIN_SLOTS;
    return Math.min(BULK_MAX_SLOTS, Math.max(BULK_MIN_SLOTS, n));
  }

  function getBulkComposition() {
    var defs = state.definitions;
    if (!defs.bulkComposition) defs.bulkComposition = { debit: 1, credit: 1 };
    defs.bulkComposition.debit = bulkClampCount(defs.bulkComposition.debit);
    defs.bulkComposition.credit = bulkClampCount(defs.bulkComposition.credit);
    return defs.bulkComposition;
  }

  function bulkRecordLabel(rec) {
    if (!rec) return 'Input langsung';
    return (rec.meta && rec.meta.type === 'demo') ? 'Contoh data AkuratXML' : ((rec.meta && rec.meta.name) || 'File');
  }

  function bulkRawTargetRecords() {
    if (state.source !== 'excel' || !state.files.length) return [];
    if (state.bulkScopeMode === 'all') return state.files.slice();
    if (state.bulkScopeMode === 'selected') {
      return state.files.filter(function (rec) { return !!state.bulkScopeSelected[rec.id]; });
    }
    var specific = findFileRecord(state.bulkScopeSpecificId) || activeFileRecord();
    return specific ? [specific] : [];
  }

  function bulkTargetEntries() {
    if (state.source === 'direct') {
      return state.definitions.applied && state.definitions.data
        ? [{ rec: null, defs: state.definitions }]
        : [];
    }
    return bulkRawTargetRecords()
      .filter(function (rec) { return rec.parseState === 'ready' && rec.definitions && rec.definitions.applied && rec.definitions.data; })
      .map(function (rec) { return { rec: rec, defs: rec.definitions }; });
  }

  function bulkTargetRecords() {
    return bulkTargetEntries().map(function (entry) { return entry.rec; }).filter(Boolean);
  }

  function bulkGroupsForEntries(entries, debit, credit) {
    var out = [];
    var multi = entries.length > 1;
    for (var i = 0; i < entries.length; i++) {
      var entry = entries[i];
      var defs = entry.defs;
      var groups = defs && defs.applied && defs.data
        ? Core.findCompositionGroups(defs.data.groups || [], debit, credit)
        : [];
      for (var g = 0; g < groups.length; g++) {
        if (multi) groups[g].__sourceFile = bulkRecordLabel(entry.rec);
        out.push(groups[g]);
      }
    }
    return out;
  }

  function bulkMatchingGroups(debit, credit) {
    return bulkGroupsForEntries(bulkTargetEntries(), debit, credit);
  }

  function updateBulkScopeUI() {
    var multi = state.source === 'excel' && state.files.length > 1;
    var raw = state.source === 'excel' ? bulkRawTargetRecords() : [];
    var entries = bulkTargetEntries();
    var readyCount = entries.length;
    for (var r = 0; r < dom.bulkScopeModeRadios.length; r++) {
      dom.bulkScopeModeRadios[r].checked = dom.bulkScopeModeRadios[r].value === state.bulkScopeMode;
    }
    var mode = state.bulkScopeMode;
    var pillLabel = mode === 'all' ? 'Semua file' : (mode === 'selected' ? 'Beberapa file' : 'File spesifik');
    if (dom.bulkScopeModePill) dom.bulkScopeModePill.textContent = pillLabel;
    if (dom.bulkScopeFileList) {
      dom.bulkScopeFileList.hidden = !multi || mode === 'all';
      dom.bulkScopeFileList.innerHTML = '';
      if (multi && mode !== 'all') {
        var specificId = state.bulkScopeSpecificId || state.activeFileId;
        for (var i = 0; i < state.files.length; i++) {
          var rec = state.files[i];
          var label = document.createElement('label');
          label.className = 'bulk-scope__file';
          var input = document.createElement('input');
          if (mode === 'selected') {
            input.type = 'checkbox';
            input.setAttribute('data-bulk-scope-file', rec.id);
            input.checked = !!state.bulkScopeSelected[rec.id];
          } else {
            input.type = 'radio';
            input.name = 'bulkScopeSpecificFile';
            input.setAttribute('data-bulk-scope-file', rec.id);
            input.checked = rec.id === specificId;
          }
          var name = document.createElement('span');
          name.className = 'bulk-scope__file-name';
          name.textContent = bulkRecordLabel(rec);
          var statePill = document.createElement('span');
          var ready = !!(rec.definitions && rec.definitions.applied && rec.definitions.data && rec.parseState === 'ready');
          statePill.className = 'pill pill--xs pill--' + (ready ? 'teal' : 'muted');
          statePill.textContent = ready ? 'Siap' : 'Belum diterapkan';
          label.appendChild(input);
          label.appendChild(name);
          label.appendChild(statePill);
          dom.bulkScopeFileList.appendChild(label);
        }
      }
    }
    if (dom.bulkScopeSummary) {
      if (state.source === 'direct') {
        dom.bulkScopeSummary.textContent = 'Target: Input langsung (file aktif).';
      } else if (!readyCount) {
        dom.bulkScopeSummary.textContent = raw.length
          ? 'Target: ' + raw.length + ' file dipilih, tetapi belum ada file yang menerapkan definisi.'
          : 'Target: belum ada file dipilih.';
      } else {
        var names = entries.map(function (e) { return bulkRecordLabel(e.rec); });
        var composition = getBulkComposition();
        var groups = bulkGroupsForEntries(entries, composition.debit, composition.credit);
        var skipped = raw.length - readyCount;
        dom.bulkScopeSummary.textContent = 'Target: ' + Core.formatInteger(readyCount) + ' file (' +
          names.slice(0, 3).join(', ') + (names.length > 3 ? ', +' + (names.length - 3) + ' lainnya' : '') + ') · ' +
          Core.formatInteger(groups.length) + ' transaksi cocok' +
          (skipped > 0 ? ' · ' + skipped + ' file belum menerapkan definisi akan dilewati' : '') + '.';
      }
    }
  }

  function setBulkCompositionError(message) {
    state.definitions.bulkCompositionError = message || '';
    if (!dom.bulkCompositionError) return;
    dom.bulkCompositionError.hidden = !message;
    dom.bulkCompositionError.textContent = message || '';
  }

  function closeAccountPicker() {
    var picker = state.accountPicker;
    if (!picker) return;
    if (dom.accountPickerList) {
      dom.accountPickerList.hidden = true;
      dom.accountPickerList.innerHTML = '';
    }
    if (picker.input) {
      picker.input.setAttribute('aria-expanded', 'false');
      picker.input.removeAttribute('aria-activedescendant');
    }
    picker.input = null;
    picker.targetType = 'bulk';
    picker.slotKey = '';
    picker.rowKey = '';
    picker.results = [];
    picker.activeIndex = 0;
    picker.totalMatches = 0;
    picker.open = false;
  }

  function accountPickerHost(input) {
    if (!input) return document.body;
    var dialog = typeof input.closest === 'function' ? input.closest('dialog[open]') : null;
    return dialog || document.body;
  }

  function positionAccountPicker(input) {
    if (!dom.accountPickerList || !input || !state.accountPicker.open) return;
    var host = accountPickerHost(input);
    var rect = input.getBoundingClientRect();
    if (!rect.width && !rect.height && !input.isConnected) return;
    if (dom.accountPickerList.parentNode !== host) host.appendChild(dom.accountPickerList);
    var floating = host === document.body;
    dom.accountPickerList.classList.toggle('is-floating', floating);
    var pad = 8;
    if (floating) {
      var vw = Math.max(240, window.innerWidth || document.documentElement.clientWidth || 320);
      var vh = Math.max(320, window.innerHeight || document.documentElement.clientHeight || 480);
      var width = Math.min(Math.max(rect.width, 280), Math.max(220, vw - pad * 2));
      var left = Math.max(pad, Math.min(rect.left, vw - width - pad));
      var spaceBelow = vh - rect.bottom - 10;
      var spaceAbove = rect.top - 10;
      var placeAbove = spaceBelow < 200 && spaceAbove > spaceBelow;
      var height = Math.max(110, Math.min(300, placeAbove ? spaceAbove : spaceBelow));
      var top = placeAbove
        ? Math.max(pad, rect.top - height - 6)
        : Math.min(vh - height - pad, rect.bottom + 6);
      dom.accountPickerList.style.left = left + 'px';
      dom.accountPickerList.style.top = Math.max(pad, top) + 'px';
      dom.accountPickerList.style.width = width + 'px';
      dom.accountPickerList.style.maxHeight = height + 'px';
      return;
    }
    var dr = host.getBoundingClientRect();
    var dialogWidth = Math.min(Math.max(dr.width, 200), Math.max(240, dr.width));
    var pickerWidth = Math.min(Math.max(rect.width, 260), Math.max(200, dialogWidth - pad * 2));
    var pickerLeft = Math.max(pad, Math.min(rect.left - dr.left, dialogWidth - pickerWidth - pad));
    var below = dr.bottom - rect.bottom - 12;
    var above = rect.top - dr.top - 12;
    var openAbove = below < 190 && above > below;
    var pickerHeight = Math.max(96, Math.min(280, openAbove ? above : below));
    var pickerTop = openAbove
      ? Math.max(pad, rect.top - dr.top - pickerHeight - 4)
      : Math.min(dr.height - pickerHeight - pad, rect.bottom - dr.top + 4);
    dom.accountPickerList.style.left = pickerLeft + 'px';
    dom.accountPickerList.style.top = Math.max(pad, pickerTop) + 'px';
    dom.accountPickerList.style.width = pickerWidth + 'px';
    dom.accountPickerList.style.maxHeight = pickerHeight + 'px';
  }

  function renderAccountPickerList() {
    var picker = state.accountPicker;
    var list = dom.accountPickerList;
    if (!list || !picker.open) return;
    list.innerHTML = '';
    if (!picker.results.length) {
      var empty = document.createElement('div');
      empty.className = 'account-picker-empty';
      empty.textContent = 'Tidak ada akun yang cocok dengan pencarian.';
      list.appendChild(empty);
      return;
    }
    var selectedAccountNo = '';
    if (picker.targetType === 'definition') {
      var definitionAssignment = state.definitions.assignments[picker.rowKey];
      if (definitionAssignment) selectedAccountNo = definitionAssignment.accountNo;
    } else {
      var selectedSlot = state.definitions.bulkSlots[picker.slotKey] || {};
      if (selectedSlot.valid) selectedAccountNo = selectedSlot.accountNo;
    }
    picker.results.forEach(function (acc, idx) {
      var opt = document.createElement('div');
      opt.className = 'account-picker-option' + (idx === picker.activeIndex ? ' is-active' : '');
      opt.id = 'account-picker-opt-' + idx;
      opt.setAttribute('role', 'option');
      opt.setAttribute('data-picker-index', String(idx));
      opt.setAttribute('aria-selected', idx === picker.activeIndex ? 'true' : 'false');
      var level = Core.resolveAccountLevel ? Core.resolveAccountLevel(acc) : 1;
      opt.style.setProperty('--acct-depth', String(Math.max(0, Math.min(7, level - 1))));
      var copy = document.createElement('span');
      copy.className = 'account-picker-option__copy';
      var name = document.createElement('strong');
      name.textContent = acc.name;
      var meta = document.createElement('span');
      meta.className = 'mono';
      meta.textContent = acc.no + ' · ' + acc.type;
      copy.appendChild(name);
      copy.appendChild(meta);
      opt.appendChild(copy);
      if (selectedAccountNo && selectedAccountNo === acc.no) {
        var check = document.createElement('span');
        check.className = 'account-picker-option__selected';
        check.textContent = 'Dipilih';
        opt.appendChild(check);
      }
      list.appendChild(opt);
    });
    if (picker.totalMatches > picker.results.length) {
      var more = document.createElement('div');
      more.className = 'account-picker-more';
      more.textContent = 'Menampilkan ' + picker.results.length + ' dari ' + Core.formatInteger(picker.totalMatches) + ' akun. Ketik untuk mempersempit.';
      list.appendChild(more);
    }
    var active = list.querySelector('.account-picker-option.is-active');
    if (active && typeof active.scrollIntoView === 'function') {
      active.scrollIntoView({ block: 'nearest' });
    }
    if (picker.input) {
      picker.input.setAttribute('aria-expanded', 'true');
      if (picker.results.length) picker.input.setAttribute('aria-activedescendant', 'account-picker-opt-' + picker.activeIndex);
      else picker.input.removeAttribute('aria-activedescendant');
    }
  }

  function openAccountPicker(input, slotKey) {
    if (!input || !dom.accountPickerList) return;
    var picker = state.accountPicker;
    var isDefinition = !!(input.matches && input.matches('.def-name-input'));
    var sameInput = picker.input === input && picker.open;
    if (picker.input && picker.input !== input) {
      picker.input.setAttribute('aria-expanded', 'false');
      picker.input.removeAttribute('aria-activedescendant');
    }
    picker.input = input;
    picker.targetType = isDefinition ? 'definition' : 'bulk';
    picker.slotKey = isDefinition ? '' : String(slotKey || input.getAttribute('data-slot-key') || '');
    picker.rowKey = isDefinition ? String(input.getAttribute('data-row-number') || '') : '';
    if (!sameInput) picker.activeIndex = 0;
    var query = String(input.value || '').trim().toLowerCase();
    var compactQuery = query.replace(/[.,]/g, '');
    var tokens = query ? query.split(/\s+/) : [];
    var accounts = activeAccounts();
    var results = [];
    var total = 0;
    for (var i = 0; i < accounts.length; i++) {
      var acc = accounts[i];
      var nameLower = String(acc.name || '').toLowerCase();
      var noLower = String(acc.no || '').toLowerCase();
      var noCompact = noLower.replace(/[.,]/g, '');
      var match = !query || nameLower.indexOf(query) >= 0 || noLower.indexOf(query) >= 0 ||
        (!!compactQuery && noCompact.indexOf(compactQuery) >= 0);
      if (!match && tokens.length > 1) {
        var hay = nameLower + ' ' + noLower + ' ' + String(acc.type || '').toLowerCase();
        match = tokens.every(function (token) { return hay.indexOf(token) >= 0; });
      }
      if (!match) continue;
      total++;
      if (results.length < BULK_ACCOUNT_LIMIT) results.push(acc);
    }
    picker.results = results;
    picker.totalMatches = total;
    if (picker.activeIndex >= results.length) picker.activeIndex = 0;
    if (picker.activeIndex < 0) picker.activeIndex = 0;
    picker.open = true;
    dom.accountPickerList.hidden = false;
    renderAccountPickerList();
    positionAccountPicker(input);
  }

  function findBulkSlotInput(slotKey) {
    if (!dom.bulkSetSlots) return null;
    var inputs = dom.bulkSetSlots.querySelectorAll('.bulk-account-input');
    for (var i = 0; i < inputs.length; i++) {
      if (inputs[i].getAttribute('data-slot-key') === slotKey) return inputs[i];
    }
    return null;
  }

  function findBulkSlotWrap(slotKey) {
    if (!dom.bulkSetSlots) return null;
    var wraps = dom.bulkSetSlots.querySelectorAll('.bulk-slot');
    for (var i = 0; i < wraps.length; i++) {
      if (wraps[i].getAttribute('data-slot-key') === slotKey) return wraps[i];
    }
    return null;
  }

  function updateBulkSlotUI(slotKey) {
    var defs = state.definitions;
    var slot = defs.bulkSlots[slotKey] || { text: '', accountNo: '', name: '', valid: false, error: '' };
    var wrap = findBulkSlotWrap(slotKey);
    var input = findBulkSlotInput(slotKey);
    if (input) {
      var hasText = !!String(input.value || '').trim();
      input.classList.toggle('is-invalid', !slot.valid && hasText);
      input.classList.toggle('is-valid', !!slot.valid);
      if (!slot.valid && hasText) input.setAttribute('aria-invalid', 'true');
      else input.removeAttribute('aria-invalid');
      if (slot.error) input.title = slot.error; else input.removeAttribute('title');
    }
    if (!wrap) return;
    var meta = wrap.querySelector('.bulk-slot__account');
    if (meta) meta.textContent = slot.valid ? 'No. Akun ' + slot.accountNo : 'Belum dipilih';
    var err = wrap.querySelector('.bulk-slot__error');
    if (err) {
      err.textContent = slot.error || '';
      err.hidden = !slot.error;
    }
    var clear = wrap.querySelector('.bulk-slot__clear');
    if (clear) clear.hidden = !(input && String(input.value || '').trim());
  }

  function selectAccountForSlot(slotKey, account) {
    if (!account || !account.no || !account.name) return;
    var defs = state.definitions;
    if (!defs.bulkSlots) defs.bulkSlots = {};
    defs.bulkSlots[slotKey] = {
      text: account.name,
      name: account.name,
      accountNo: account.no,
      valid: true,
      error: ''
    };
    var input = findBulkSlotInput(slotKey);
    if (input) input.value = account.name;
    updateBulkSlotUI(slotKey);
    closeAccountPicker();
    updateBulkSummary();
  }

  function updateDefinitionRowUI(input, res, text) {
    if (!input) return;
    var trimmed = String(text == null ? input.value : text).trim();
    input.classList.toggle('is-invalid', !!trimmed && !res.ok);
    input.classList.toggle('is-valid', !!res.ok);
    if (trimmed && !res.ok) {
      input.setAttribute('aria-invalid', 'true');
      input.title = res.error || '';
    } else {
      input.removeAttribute('aria-invalid');
      input.removeAttribute('title');
    }
    var tr = input.closest('tr');
    if (!tr) return;
    var noCell = tr.querySelector('.def-line-no');
    if (noCell) noCell.textContent = res.ok ? res.account.no : '—';
    var statusEl = tr.querySelector('.def-line-status');
    if (statusEl) {
      statusEl.className = 'def-line-status ' + (res.ok ? 'is-ok' : (trimmed ? 'is-danger' : 'is-pending'));
      statusEl.textContent = res.ok ? 'Terpetakan' : (trimmed ? 'Tidak valid' : 'Belum diisi');
    }
    var errEl = tr.querySelector('.def-line-error');
    if (errEl) {
      errEl.textContent = res.error || '';
      errEl.hidden = !(!res.ok && trimmed);
    }
  }

  function selectAccountForDefinitionRow(rowKey, account) {
    if (!account || !account.no || !account.name) return;
    var defs = state.definitions;
    var key = String(rowKey);
    var line = defs.lineByRow[key];
    if (!line) return;
    defs.assignments[key] = { accountNo: account.no, name: account.name };
    defs.entryText[key] = account.name;
    line.accountNo = account.no;
    line.accountName = account.name;
    var input = state.accountPicker.input;
    if (!input || input.getAttribute('data-row-number') !== key) {
      input = dom.definitionGroups ? dom.definitionGroups.querySelector('.def-name-input[data-row-number="' + key + '"]') : null;
    }
    if (input) input.value = account.name;
    closeAccountPicker();
    updateDefinitionRowUI(input, { ok: true, account: account, error: '' }, account.name);
    syncAssignmentsToTargets();
    if (state.summary) invalidateValidatedForEdit();
    updateDefinitionsUI();
    updateValidateState();
    scheduleHistorySnapshot('definition', 'Nama Akun baris ' + key + ' dipilih: ' + account.no);
  }

  function clearBulkSlot(slotKey) {
    var defs = state.definitions;
    if (!defs.bulkSlots) defs.bulkSlots = {};
    defs.bulkSlots[slotKey] = { text: '', accountNo: '', name: '', valid: false, error: '' };
    var input = findBulkSlotInput(slotKey);
    if (input) {
      input.value = '';
      input.classList.remove('is-invalid', 'is-valid');
      input.removeAttribute('aria-invalid');
      input.removeAttribute('title');
    }
    updateBulkSlotUI(slotKey);
    closeAccountPicker();
    updateBulkSummary();
    if (input) input.focus();
  }

  function renderBulkSlots(slots) {
    if (!dom.bulkSetSlots) return;
    var defs = state.definitions;
    if (!defs.bulkSlots) defs.bulkSlots = {};
    dom.bulkSetSlots.innerHTML = '';
    for (var s = 0; s < slots.length; s++) {
      var slot = slots[s];
      if (!defs.bulkSlots[slot.key]) {
        defs.bulkSlots[slot.key] = { text: '', accountNo: '', name: '', valid: false, error: '' };
      }
      var current = defs.bulkSlots[slot.key];
      var wrap = document.createElement('div');
      wrap.className = 'bulk-slot bulk-slot--' + slot.side;
      wrap.setAttribute('data-slot-key', slot.key);

      var label = document.createElement('label');
      label.className = 'bulk-slot__label';
      label.setAttribute('for', 'bulk-slot-' + slot.key);
      label.textContent = slot.label;

      var control = document.createElement('div');
      control.className = 'bulk-slot__control';
      var input = document.createElement('input');
      input.type = 'text';
      input.className = 'input input--sm bulk-account-input';
      input.id = 'bulk-slot-' + slot.key;
      input.setAttribute('data-slot-key', slot.key);
      input.setAttribute('autocomplete', 'off');
      input.setAttribute('role', 'combobox');
      input.setAttribute('aria-autocomplete', 'list');
      input.setAttribute('aria-haspopup', 'listbox');
      input.setAttribute('aria-expanded', 'false');
      input.setAttribute('aria-controls', 'accountPickerList');
      input.setAttribute('placeholder', 'Cari nama atau nomor akun…');
      input.setAttribute('aria-label', 'Nama Akun untuk ' + slot.label + ' — cari nama atau nomor akun');
      input.value = current.valid ? current.name : (current.text || '');
      var clear = document.createElement('button');
      clear.type = 'button';
      clear.className = 'bulk-slot__clear';
      clear.setAttribute('data-clear-slot', slot.key);
      clear.setAttribute('aria-label', 'Hapus pilihan akun untuk ' + slot.label);
      clear.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-x"/></svg>';
      clear.hidden = !input.value;
      control.appendChild(input);
      control.appendChild(clear);

      var meta = document.createElement('span');
      meta.className = 'bulk-slot__account mono';
      meta.setAttribute('data-account-for', slot.key);
      meta.textContent = current.valid ? 'No. Akun ' + current.accountNo : 'Belum dipilih';
      var err = document.createElement('span');
      err.className = 'bulk-slot__error';
      err.setAttribute('data-error-for', slot.key);
      err.hidden = true;

      wrap.appendChild(label);
      wrap.appendChild(control);
      wrap.appendChild(meta);
      wrap.appendChild(err);
      dom.bulkSetSlots.appendChild(wrap);
      updateBulkSlotUI(slot.key);
    }
  }

  function findGroupSlotLine(group, slot) {
    for (var i = 0; i < group.rows.length; i++) {
      var line = group.rows[i];
      if (line.side === slot.side && line.slot === slot.slot) return line;
    }
    return null;
  }

  function renderBulkPreview(composition, groups, slots) {
    if (!dom.bulkPreviewHead || !dom.bulkPreviewBody) return;
    dom.bulkPreviewHead.innerHTML = '';
    dom.bulkPreviewBody.innerHTML = '';
    var hasGroups = groups && groups.length > 0;
    if (dom.bulkPreviewWrap) dom.bulkPreviewWrap.hidden = !hasGroups;
    if (dom.bulkPreviewEmpty) dom.bulkPreviewEmpty.hidden = hasGroups;
    if (dom.bulkPreviewEmptyText) {
      dom.bulkPreviewEmptyText.textContent = 'Tidak ada transaksi seimbang dengan komposisi ' +
        composition.debit + ' Debit dan ' + composition.credit + ' Kredit. Ubah komposisi untuk melihat transaksi lain.';
    }
    if (dom.bulkPreviewMeta) {
      dom.bulkPreviewMeta.textContent = hasGroups
        ? Core.formatInteger(groups.length) + ' transaksi cocok · ' + Core.formatInteger(groups.length * slots.length) + ' baris akun' +
          (groups.length > BULK_PREVIEW_LIMIT ? ' · menampilkan ' + BULK_PREVIEW_LIMIT + ' teratas' : '')
        : '0 transaksi cocok untuk komposisi ini.';
    }
    if (!hasGroups) return;

    var hasFileColumn = groups.some(function (grp) { return !!grp.__sourceFile; });
    var headRow = document.createElement('tr');
    (hasFileColumn ? ['File', 'Voucher No.', 'Tanggal', 'Deskripsi'] : ['Voucher No.', 'Tanggal', 'Deskripsi']).forEach(function (title) {
      var th = document.createElement('th');
      th.textContent = title;
      headRow.appendChild(th);
    });
    slots.forEach(function (slot) {
      var th = document.createElement('th');
      th.className = 'num bulk-preview-side bulk-preview-side--' + slot.side;
      th.textContent = slot.label;
      headRow.appendChild(th);
    });
    dom.bulkPreviewHead.appendChild(headRow);

    var limit = Math.min(groups.length, BULK_PREVIEW_LIMIT);
    for (var g = 0; g < limit; g++) {
      var grp = groups[g];
      var tr = document.createElement('tr');
      if (hasFileColumn) {
        var tdFile = document.createElement('td');
        tdFile.textContent = grp.__sourceFile || '—';
        tr.appendChild(tdFile);
      }
      var tdVoucher = document.createElement('td');
      tdVoucher.className = 'mono';
      tdVoucher.textContent = grp.voucher || '(tanpa Voucher No.)';
      tr.appendChild(tdVoucher);
      var tdDate = document.createElement('td');
      tdDate.className = 'mono';
      tdDate.textContent = grp.date || '—';
      tr.appendChild(tdDate);
      var tdDesc = document.createElement('td');
      tdDesc.className = 'cell-wrap';
      tdDesc.textContent = grp.description || '—';
      tr.appendChild(tdDesc);
      for (var s = 0; s < slots.length; s++) {
        var slot = slots[s];
        var line = findGroupSlotLine(grp, slot);
        var td = document.createElement('td');
        td.className = 'num mono';
        if (line) {
          td.textContent = Core.formatMoneyIdr(line.amountCents || 0);
          if (line.accountName) {
            var assigned = document.createElement('span');
            assigned.className = 'bulk-preview-assigned';
            assigned.textContent = line.accountName;
            td.appendChild(assigned);
          }
        } else {
          td.textContent = '—';
        }
        tr.appendChild(td);
      }
      dom.bulkPreviewBody.appendChild(tr);
    }
  }

  function renderBulkSet() {
    if (!dom.bulkSetSlots) return;
    var defs = state.definitions;
    var composition = getBulkComposition();
    if (dom.bulkDebitInput && document.activeElement !== dom.bulkDebitInput) dom.bulkDebitInput.value = String(composition.debit);
    if (dom.bulkCreditInput && document.activeElement !== dom.bulkCreditInput) dom.bulkCreditInput.value = String(composition.credit);
    if (dom.bulkCompositionPill) dom.bulkCompositionPill.textContent = composition.debit + ' Debit · ' + composition.credit + ' Kredit';
    if (!defs.applied || !defs.data) {
      if (dom.bulkPreviewHead) dom.bulkPreviewHead.innerHTML = '';
      if (dom.bulkPreviewBody) dom.bulkPreviewBody.innerHTML = '';
      if (dom.bulkPreviewWrap) dom.bulkPreviewWrap.hidden = true;
      if (dom.bulkPreviewEmpty) dom.bulkPreviewEmpty.hidden = false;
      if (dom.bulkPreviewMeta) dom.bulkPreviewMeta.textContent = 'Terapkan data terlebih dahulu untuk melihat transaksi.';
      if (dom.bulkSetSlots) dom.bulkSetSlots.innerHTML = '';
      updateBulkSummary();
      return;
    }
    var slots = Core.buildBulkSlotKeys(composition.debit, composition.credit);
    if (!defs.bulkSlots) defs.bulkSlots = {};
    var accounts = activeAccounts();
    var accountMap = {};
    accounts.forEach(function (acc) { accountMap[acc.no] = acc; });
    slots.forEach(function (slot) {
      var prev = defs.bulkSlots[slot.key];
      if (prev && prev.valid) {
        var live = prev.accountNo ? accountMap[prev.accountNo] : null;
        if (!live || live.name !== prev.name) {
          defs.bulkSlots[slot.key] = { text: '', accountNo: '', name: '', valid: false, error: '' };
        }
      }
    });
    var groups = bulkMatchingGroups(composition.debit, composition.credit);
    renderBulkPreview(composition, groups, slots);
    renderBulkSlots(slots);
    updateBulkScopeUI();
    updateBulkSummary();
  }

  function setBulkComposition(debit, credit) {
    var d = Number(debit);
    var c = Number(credit);
    if (!Number.isInteger(d) || !Number.isInteger(c) || d < BULK_MIN_SLOTS || d > BULK_MAX_SLOTS || c < BULK_MIN_SLOTS || c > BULK_MAX_SLOTS) return false;
    var current = getBulkComposition();
    if (current.debit === d && current.credit === c) {
      if (dom.bulkDebitInput) dom.bulkDebitInput.value = String(d);
      if (dom.bulkCreditInput) dom.bulkCreditInput.value = String(c);
      setBulkCompositionError('');
      return true;
    }
    state.definitions.bulkComposition = { debit: d, credit: c };
    state.definitions.bulkSlots = {};
    if (dom.bulkDebitInput) dom.bulkDebitInput.value = String(d);
    if (dom.bulkCreditInput) dom.bulkCreditInput.value = String(c);
    setBulkCompositionError('');
    closeAccountPicker();
    renderBulkSet();
    return true;
  }

  function handleBulkCompositionInput() {
    var dText = dom.bulkDebitInput ? String(dom.bulkDebitInput.value || '').trim() : '';
    var cText = dom.bulkCreditInput ? String(dom.bulkCreditInput.value || '').trim() : '';
    var d = /^\d+$/.test(dText) ? Number(dText) : NaN;
    var c = /^\d+$/.test(cText) ? Number(cText) : NaN;
    if (!Number.isInteger(d) || !Number.isInteger(c) || d < BULK_MIN_SLOTS || d > BULK_MAX_SLOTS || c < BULK_MIN_SLOTS || c > BULK_MAX_SLOTS) {
      setBulkCompositionError('Jumlah baris Debit dan Kredit wajib bilangan bulat positif antara 1 sampai 10.');
      if (dom.bulkApplyBtn) dom.bulkApplyBtn.disabled = true;
      return;
    }
    setBulkCompositionError('');
    setBulkComposition(d, c);
  }

  function normalizeBulkCompositionInputs() {
    var current = getBulkComposition();
    var d = bulkClampCount(dom.bulkDebitInput ? dom.bulkDebitInput.value : current.debit);
    var c = bulkClampCount(dom.bulkCreditInput ? dom.bulkCreditInput.value : current.credit);
    setBulkCompositionError('');
    setBulkComposition(d, c);
    if (dom.bulkDebitInput) dom.bulkDebitInput.value = String(d);
    if (dom.bulkCreditInput) dom.bulkCreditInput.value = String(c);
    updateBulkSummary();
  }

  function adjustBulkStepper(side, delta) {
    var current = getBulkComposition();
    var next = bulkClampCount((side === 'debit' ? current.debit : current.credit) + delta);
    setBulkCompositionError('');
    if (side === 'debit') setBulkComposition(next, current.credit);
    else setBulkComposition(current.debit, next);
    updateBulkSummary();
  }

  function updateBulkSummary() {
    if (!dom.bulkSetSummary || !dom.bulkApplyBtn) return;
    var defs = state.definitions;
    var composition = getBulkComposition();
    var slots = Core.buildBulkSlotKeys(composition.debit, composition.credit);
    var groups = defs.applied && defs.data ? bulkMatchingGroups(composition.debit, composition.credit) : [];
    var filled = 0;
    for (var s = 0; s < slots.length; s++) {
      var slot = defs.bulkSlots && defs.bulkSlots[slots[s].key];
      if (slot && slot.valid && slot.accountNo) filled++;
    }
    var ready = !!defs.applied && groups.length > 0 && slots.length > 0 && filled === slots.length && !defs.bulkCompositionError;
    var label = dom.bulkApplyBtn.querySelector('span');
    if (!defs.applied || !defs.data) {
      dom.bulkSetSummary.textContent = 'Terapkan data terlebih dahulu untuk menggunakan Bulk Set.';
      dom.bulkApplyBtn.disabled = true;
      if (label) label.textContent = 'Terapkan Bulk Set';
      return;
    }
    var entriesNow = bulkTargetEntries();
    var fileSuffix = state.source === 'excel' && entriesNow.length > 1 ? ' pada ' + Core.formatInteger(entriesNow.length) + ' file' : '';
    dom.bulkSetSummary.textContent = filled + ' / ' + slots.length + ' slot terisi · ' +
      (groups.length
        ? 'akan diterapkan ke ' + Core.formatInteger(groups.length) + ' transaksi seimbang (' + Core.formatInteger(groups.length * slots.length) + ' baris)' + fileSuffix + '.'
        : 'belum ada transaksi seimbang yang cocok dengan komposisi ini' + fileSuffix + '.');
    dom.bulkApplyBtn.disabled = state.busy || !ready;
    if (label) label.textContent = groups.length ? 'Terapkan ke ' + Core.formatInteger(groups.length) + ' Transaksi' : 'Terapkan Bulk Set';
  }

  function buildBulkPlan() {
    var defs = state.definitions;
    if (!defs.applied || !defs.data) return null;
    var composition = getBulkComposition();
    if (!Number.isInteger(composition.debit) || !Number.isInteger(composition.credit) ||
        composition.debit < BULK_MIN_SLOTS || composition.debit > BULK_MAX_SLOTS ||
        composition.credit < BULK_MIN_SLOTS || composition.credit > BULK_MAX_SLOTS) return null;
    var slots = Core.buildBulkSlotKeys(composition.debit, composition.credit);
    var entries = bulkTargetEntries();
    if (!entries.length) return null;
    var targets = [];
    var allGroups = [];
    for (var t = 0; t < entries.length; t++) {
      var entry = entries[t];
      var tGroups = Core.findCompositionGroups(entry.defs.data.groups || [], composition.debit, composition.credit);
      if (!tGroups.length) continue;
      targets.push({ rec: entry.rec, defs: entry.defs, groups: tGroups });
      allGroups = allGroups.concat(tGroups);
    }
    if (!allGroups.length) return null;
    var slotsData = {};
    for (var s = 0; s < slots.length; s++) {
      var key = slots[s].key;
      var slot = defs.bulkSlots ? defs.bulkSlots[key] : null;
      if (!slot || !slot.valid || !slot.accountNo || !slot.name) return null;
      slotsData[key] = slot;
    }
    return {
      composition: { debit: composition.debit, credit: composition.credit },
      slots: slots,
      slotsData: slotsData,
      groups: allGroups,
      targets: targets
    };
  }

  function openBulkSetDialog() {
    if (!state.definitions.applied) {
      showToast('Terapkan data terlebih dahulu sebelum menggunakan Bulk Set.');
      return;
    }
    if (!dom.bulkSetDialog) return;
    if (state.source === 'excel') {
      if (state.bulkScopeMode === 'specific' || !findFileRecord(state.bulkScopeSpecificId)) {
        state.bulkScopeSpecificId = state.activeFileId;
      }
    }
    var composition = getBulkComposition();
    if (dom.bulkDebitInput) dom.bulkDebitInput.value = String(composition.debit);
    if (dom.bulkCreditInput) dom.bulkCreditInput.value = String(composition.credit);
    setBulkCompositionError('');
    closeAccountPicker();
    state.bulkScopeOpen = true;
    updateBulkScopeUI();
    renderBulkSet();
    openDialog(dom.bulkSetDialog);
    setTimeout(function () {
      if (dom.bulkSetBody) dom.bulkSetBody.scrollTop = 0;
      if (dom.bulkSetDialog && dom.bulkSetDialog.open) {
        var firstInput = dom.bulkSetSlots ? dom.bulkSetSlots.querySelector('.bulk-account-input') : null;
        if (firstInput) firstInput.focus();
        else if (dom.bulkDebitInput) dom.bulkDebitInput.focus();
      }
    }, 40);
  }

  function openBulkConfirmDialog() {
    if (state.busy) return;
    var plan = buildBulkPlan();
    if (!plan) {
      showToast('Lengkapi komposisi dan seluruh slot Nama Akun sebelum menerapkan Bulk Set.');
      updateBulkSummary();
      return;
    }
    if (!dom.bulkConfirmDialog) return;
    if (dom.bulkConfirmComposition) {
      dom.bulkConfirmComposition.textContent = plan.composition.debit + ' Debit · ' + plan.composition.credit + ' Kredit';
    }
    if (dom.bulkConfirmCount) dom.bulkConfirmCount.textContent = Core.formatInteger(plan.groups.length);
    if (dom.bulkConfirmRows) dom.bulkConfirmRows.textContent = Core.formatInteger(plan.groups.length * plan.slots.length);
    if (dom.bulkConfirmFiles) {
      dom.bulkConfirmFiles.innerHTML = '';
      if (plan.targets.length > 1) {
        plan.targets.forEach(function (target) {
          var chip = document.createElement('span');
          chip.className = 'bulk-confirm__file';
          chip.textContent = bulkRecordLabel(target.rec) + ' · ' + Core.formatInteger(target.groups.length) + ' transaksi';
          dom.bulkConfirmFiles.appendChild(chip);
        });
      }
    }
    if (dom.bulkConfirmMapping) {
      dom.bulkConfirmMapping.innerHTML = '';
      plan.slots.forEach(function (slot) {
        var chosen = plan.slotsData[slot.key];
        appendKv(dom.bulkConfirmMapping, slot.label, chosen.name + ' · No. Akun ' + chosen.accountNo);
      });
    }
    openDialog(dom.bulkConfirmDialog);
    setTimeout(function () {
      if (dom.bulkConfirmDialog && dom.bulkConfirmDialog.open && dom.bulkConfirmCancel) dom.bulkConfirmCancel.focus();
    }, 30);
  }

  function applyBulkSet() {
    if (state.busy || !state.definitions.applied) return false;
    var plan = buildBulkPlan();
    if (!plan) {
      showToast('Lengkapi seluruh slot Nama Akun pada Bulk Set terlebih dahulu.');
      updateBulkSummary();
      return false;
    }
    var defs = state.definitions;
    var updates = [];
    for (var t = 0; t < plan.targets.length; t++) {
      var target = plan.targets[t];
      for (var g = 0; g < target.groups.length; g++) {
        var grp = target.groups[g];
        for (var r = 0; r < grp.rows.length; r++) {
          var line = grp.rows[r];
          var key = line.side + '-' + line.slot;
          var chosen = plan.slotsData[key];
          if (!chosen) continue;
          updates.push({ target: target, line: line, rowKey: String(line.rowNumber), chosen: chosen });
        }
      }
    }
    var snapshots = plan.targets.map(function (entry) {
      return {
        defs: entry.defs,
        prevAssignments: Object.assign({}, entry.defs.assignments),
        prevEntryText: Object.assign({}, entry.defs.entryText)
      };
    });
    var prevLines = updates.map(function (u) {
      return { line: u.line, accountNo: u.line.accountNo, accountName: u.line.accountName };
    });
    try {
      for (var i = 0; i < updates.length; i++) {
        var u = updates[i];
        u.target.defs.assignments[u.rowKey] = { accountNo: u.chosen.accountNo, name: u.chosen.name };
        u.target.defs.entryText[u.rowKey] = u.chosen.name;
        u.line.accountNo = u.chosen.accountNo;
        u.line.accountName = u.chosen.name;
      }
      for (var ts = 0; ts < plan.targets.length; ts++) {
        var targetEntry = plan.targets[ts];
        if (state.source === 'direct') syncAssignmentsToTargetsFor(targetEntry.defs, null);
        else syncAssignmentsToTargetsFor(targetEntry.defs, targetEntry.rec);
      }
    } catch (error) {
      snapshots.forEach(function (snap) {
        snap.defs.assignments = snap.prevAssignments;
        snap.defs.entryText = snap.prevEntryText;
      });
      prevLines.forEach(function (item) {
        item.line.accountNo = item.accountNo;
        item.line.accountName = item.accountName;
      });
      try {
        plan.targets.forEach(function (targetEntry) {
          if (state.source === 'direct') syncAssignmentsToTargetsFor(targetEntry.defs, null);
          else syncAssignmentsToTargetsFor(targetEntry.defs, targetEntry.rec);
        });
      } catch (syncErr) { /* ignore rollback sync failure */ }
      addLog('ERROR', 'Bulk Set gagal diterapkan, perubahan dibatalkan: ' + (error && error.message ? error.message : String(error)), 'error');
      showToast('Bulk Set gagal diterapkan. Tidak ada perubahan yang disimpan.');
      return false;
    }

    if (dom.bulkConfirmDialog && dom.bulkConfirmDialog.open) dom.bulkConfirmDialog.close();
    if (dom.bulkSetDialog && dom.bulkSetDialog.open) dom.bulkSetDialog.close();
    state.bulkScopeOpen = false;
    closeAccountPicker();
    defs = state.definitions;
    defs.bulkSlots = {};
    defs.bulkComposition = { debit: 1, credit: 1 };
    setBulkCompositionError('');
    if (dom.bulkDebitInput) dom.bulkDebitInput.value = '1';
    if (dom.bulkCreditInput) dom.bulkCreditInput.value = '1';

    var affectedSummaries = state.source === 'direct'
      ? !!state.summary
      : plan.targets.some(function (targetEntry) { return !!(targetEntry.rec && targetEntry.rec.summary); });
    if (affectedSummaries) {
      if (state.source === 'direct') {
        invalidateValidatedForEdit();
      } else {
        clearTimeout(state.previewTimer);
        plan.targets.forEach(function (targetEntry) {
          if (targetEntry.rec) clearRecordValidation(targetEntry.rec);
        });
        clearResult();
        rebuildAggregateFromFiles();
        persistActiveFileRecord();
        renderActiveFileCard();
        renderFileList();
        renderFileSelectors();
        if (state.summary) renderSummary(false);
        else resetSummaryUI();
        var active = activeFileRecord();
        if (active && active.summary) renderActivePreviewFromRecord();
        else {
          hidePreviewCard();
          resetPreviewIdle();
        }
        resetValidationPanel();
        updatePhaseFromState();
        updatePlan();
        updateGenerateState();
        updateMaxJvRecommendation();
        updateStepper();
        updateValidateState();
      }
    }
    renderBulkSet();
    renderDefinitionGroups();
    updateDefinitionsUI();
    updateValidateState();

    var transactionCount = plan.groups.length;
    var rowCount = updates.length;
    var fileCount = plan.targets.length;
    addLog('DEFINISI', 'Bulk Set diterapkan ke ' + Core.formatInteger(transactionCount) + ' transaksi seimbang / ' +
      Core.formatInteger(rowCount) + ' baris (' + plan.composition.debit + 'D/' + plan.composition.credit + 'K)' +
      (state.source === 'excel' && fileCount > 1 ? ' pada ' + Core.formatInteger(fileCount) + ' file' : '') + '.', 'ok');
    showToast('Bulk Set diterapkan ke ' + Core.formatInteger(transactionCount) + ' transaksi seimbang' +
      (state.source === 'excel' && fileCount > 1 ? ' pada ' + Core.formatInteger(fileCount) + ' file' : '') + '.');
    scheduleHistorySnapshot('definition', 'Bulk Set Nama Akun diterapkan (' + plan.composition.debit + 'D/' + plan.composition.credit + 'K)');
    return true;
  }

  function handleBulkSlotInput(event) {
    var input = event.target;
    if (!input || !input.matches || !input.matches('.bulk-account-input')) return;
    var key = input.getAttribute('data-slot-key');
    var defs = state.definitions;
    if (!defs.bulkSlots) defs.bulkSlots = {};
    var text = input.value;
    var slot = defs.bulkSlots[key] || { text: '', accountNo: '', name: '', valid: false, error: '' };
    slot.text = text;
    slot.valid = false;
    slot.accountNo = '';
    slot.name = '';
    slot.error = String(text || '').trim() ? 'Pilih akun dari daftar hasil pencarian.' : '';
    defs.bulkSlots[key] = slot;
    updateBulkSlotUI(key);
    updateBulkSummary();
    state.accountPicker.activeIndex = 0;
    openAccountPicker(input, key);
  }

  function moveAccountPickerActive(delta) {
    var picker = state.accountPicker;
    if (!picker.open || !picker.results.length) return;
    var len = picker.results.length;
    picker.activeIndex = (picker.activeIndex + delta + len) % len;
    renderAccountPickerList();
  }

  function handleAccountComboboxKeydown(event) {
    var input = event.target;
    if (!input || !input.matches) return;
    var isBulk = input.matches('.bulk-account-input');
    var isDefinition = input.matches('.def-name-input');
    if (!isBulk && !isDefinition) return;
    var picker = state.accountPicker;
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      if (!picker.open || picker.input !== input) openAccountPicker(input, isBulk ? input.getAttribute('data-slot-key') : null);
      else moveAccountPickerActive(event.key === 'ArrowDown' ? 1 : -1);
      return;
    }
    if (event.key === 'Enter') {
      if (picker.open && picker.input === input && picker.results.length) {
        event.preventDefault();
        var chosen = picker.results[picker.activeIndex] || picker.results[0];
        if (chosen) {
          if (isDefinition) selectAccountForDefinitionRow(input.getAttribute('data-row-number'), chosen);
          else selectAccountForSlot(input.getAttribute('data-slot-key'), chosen);
        }
      }
      return;
    }
    if (event.key === 'Escape') {
      if (picker.open && picker.input === input) {
        event.preventDefault();
        event.stopPropagation();
        closeAccountPicker();
      }
      return;
    }
    if (event.key === 'Tab') closeAccountPicker();
  }

  function handleBulkSlotKeydown(event) {
    handleAccountComboboxKeydown(event);
  }

  function updateDefinitionTotals() {
    if (!dom.definitionTotals) return;
    var defs = state.definitions;
    var groups = defs.applied && defs.data ? (defs.data.groups || []) : [];
    if (!groups.length) {
      dom.definitionTotals.hidden = true;
      if (dom.definitionTotalDebit) dom.definitionTotalDebit.textContent = '—';
      if (dom.definitionTotalCredit) dom.definitionTotalCredit.textContent = '—';
      if (dom.definitionTotalDiff) dom.definitionTotalDiff.textContent = '—';
      if (dom.definitionTotalStatus) dom.definitionTotalStatus.textContent = 'Belum ada transaksi';
      if (dom.definitionTotalStatusCard) dom.definitionTotalStatusCard.dataset.tone = 'pending';
      return;
    }
    dom.definitionTotals.hidden = false;
    var totals = Core.computeDefinitionTotals(groups);
    var rowLabel = Core.formatInteger(totals.rowCount) + ' baris transaksi';
    if (dom.definitionTotalDebit) dom.definitionTotalDebit.textContent = Core.formatMoneyIdr(totals.debitCents);
    if (dom.definitionTotalCredit) dom.definitionTotalCredit.textContent = Core.formatMoneyIdr(totals.creditCents);
    if (dom.definitionTotalDebitSub) dom.definitionTotalDebitSub.textContent = 'semua ' + rowLabel;
    if (dom.definitionTotalCreditSub) dom.definitionTotalCreditSub.textContent = 'semua ' + rowLabel;
    if (dom.definitionTotalDiff) dom.definitionTotalDiff.textContent = Core.formatSignedMoneyIdr(totals.diffCents);
    if (dom.definitionTotalStatus) {
      dom.definitionTotalStatus.textContent = totals.balanced
        ? 'Seimbang · seluruh baris dihitung'
        : 'Tidak seimbang · D ≠ K';
    }
    if (dom.definitionTotalStatusCard) dom.definitionTotalStatusCard.dataset.tone = totals.balanced ? 'ok' : 'warn';
  }

  function updateDefinitionsUI() {
    if (!state.definitions.applied) return;
    updateDefinitionTotals();
    var stats = getDefinitionStats();
    var status = dom.definitionStatus;
    if (status) {
      var tone = 'pending';
      var title = 'Lengkapi Nama Akun…';
      var text = 'Pilih Nama Akun untuk setiap baris debit dan kredit.';
      if (stats.complete) {
        if (stats.unbalancedCount > 0 || stats.errors.length > 0) {
          tone = 'warn';
          title = 'Nama Akun lengkap · perlu pemeriksaan';
          text = 'Semua baris memiliki Nama Akun, tetapi masih ada transaksi belum seimbang atau error data.';
        } else {
          tone = 'ok';
          title = 'Definisi Nama Akun lengkap';
          text = 'Semua baris transaksi memiliki Nama Akun. Verifikasi Data siap dijalankan.';
        }
      } else if (stats.invalid > 0) {
        tone = 'danger';
        title = 'Ada Nama Akun tidak valid';
        text = Core.formatInteger(stats.invalid) + ' entri tidak ditemukan pada daftar akun aktif. Perbaiki sel yang ditandai.';
      } else {
        tone = 'pending';
        title = 'Lengkapi Nama Akun…';
        text = Core.formatInteger(stats.missing) + ' dari ' + Core.formatInteger(stats.total) + ' baris belum memiliki Nama Akun.';
      }
      status.dataset.tone = tone;
      if (dom.definitionStatusTitle) dom.definitionStatusTitle.textContent = title;
      if (dom.definitionStatusText) dom.definitionStatusText.textContent = text;
      if (dom.definitionStatusPill) {
        dom.definitionStatusPill.className = 'pill pill--' + (stats.complete ? (tone === 'ok' ? 'ok' : 'warn') : (tone === 'danger' ? 'danger' : 'muted'));
        dom.definitionStatusPill.textContent = Core.formatInteger(stats.assigned) + ' / ' + Core.formatInteger(stats.total) + ' baris';
      }
    }
    if (dom.definitionErrors) {
      dom.definitionErrors.innerHTML = '';
      var errors = stats.errors || [];
      if (!errors.length) {
        dom.definitionErrors.hidden = true;
      } else {
        dom.definitionErrors.hidden = false;
        for (var e = 0; e < errors.length; e++) {
          var li = document.createElement('li');
          li.textContent = errors[e];
          dom.definitionErrors.appendChild(li);
        }
      }
    }
    if (dom.definitionGroupsMeta) {
      dom.definitionGroupsMeta.textContent = Core.formatInteger(stats.groupCount) + ' transaksi · ' +
        Core.formatInteger(stats.balancedCount) + ' seimbang · ' +
        Core.formatInteger(stats.unbalancedCount) + ' tidak seimbang · ' +
        Core.formatInteger(stats.total) + ' baris akun.';
    }
    renderAccountLive();
    updateBulkSummary();
  }

  function effectiveTransactionsPerPage() {
    var raw = state.settings ? Number(state.settings.transactionsPerPage) : NaN;
    return TRANSACTIONS_PER_PAGE_OPTIONS.indexOf(raw) !== -1 ? raw : DEFAULT_TRANSACTIONS_PER_PAGE;
  }

  function definitionPageCount() {
    var groups = state.definitions.applied && state.definitions.data ? (state.definitions.data.groups || []) : [];
    return Math.max(1, Math.ceil(groups.length / effectiveTransactionsPerPage()));
  }

  function updateDefinitionPagerButtons() {
    var page = Math.min(Math.max(1, Number(state.definitions.page) || 1), definitionPageCount());
    if (dom.definitionPrevBtn) dom.definitionPrevBtn.disabled = state.busy || page <= 1;
    if (dom.definitionNextBtn) dom.definitionNextBtn.disabled = state.busy || page >= definitionPageCount();
  }

  function renderDefinitionGroups() {
    if (!dom.definitionGroups) return;
    if (state.accountPicker && state.accountPicker.open && state.accountPicker.targetType === 'definition') {
      closeAccountPicker();
    }
    dom.definitionGroups.innerHTML = '';
    updateDefinitionTotals();
    if (!state.definitions.applied || !state.definitions.data) {
      if (dom.definitionEmpty) dom.definitionEmpty.hidden = true;
      if (dom.definitionPager) dom.definitionPager.hidden = true;
      updateDefinitionPagerButtons();
      return;
    }
    var groups = state.definitions.data.groups || [];
    var total = groups.length;
    if (!total) {
      if (dom.definitionEmpty) dom.definitionEmpty.hidden = false;
      if (dom.definitionPager) dom.definitionPager.hidden = true;
      updateDefinitionPagerButtons();
      return;
    }
    if (dom.definitionEmpty) dom.definitionEmpty.hidden = true;
    if (dom.definitionPager) dom.definitionPager.hidden = false;

    var pageSize = effectiveTransactionsPerPage();
    var pages = Math.max(1, Math.ceil(total / pageSize));
    var page = Math.min(Math.max(1, Number(state.definitions.page) || 1), pages);
    state.definitions.page = page;
    var startIndex = (page - 1) * pageSize;
    var endIndex = Math.min(total, startIndex + pageSize);
    var defs = state.definitions;
    var frag = document.createDocumentFragment();
    for (var gi = startIndex; gi < endIndex; gi++) {
      var grp = groups[gi];
      var card = document.createElement('section');
      card.className = 'definition-group' + (grp.balanced ? '' : ' is-unbalanced');
      card.setAttribute('data-group-id', grp.id);

      var head = document.createElement('div');
      head.className = 'definition-group__head';
      var titleWrap = document.createElement('div');
      titleWrap.className = 'definition-group__title';
      var voucher = document.createElement('strong');
      voucher.className = 'mono';
      voucher.textContent = grp.voucher || '(Tanpa Voucher No.)';
      var dateEl = document.createElement('span');
      dateEl.className = 'mono';
      dateEl.textContent = grp.date || '—';
      var descEl = document.createElement('span');
      descEl.className = 'definition-group__desc';
      descEl.textContent = grp.description || '—';
      titleWrap.appendChild(voucher);
      titleWrap.appendChild(dateEl);
      titleWrap.appendChild(descEl);
      var pill = document.createElement('span');
      pill.className = 'pill pill--xs ' + (grp.balanced ? 'pill--ok' : 'pill--danger');
      pill.textContent = grp.balanced
        ? 'Seimbang · ' + Core.formatMoneyIdr(grp.debitTotalCents)
        : 'Tidak seimbang · D ' + Core.formatMoneyIdr(grp.debitTotalCents) + ' / K ' + Core.formatMoneyIdr(grp.creditTotalCents);
      head.appendChild(titleWrap);
      head.appendChild(pill);
      card.appendChild(head);

      var tableWrap = document.createElement('div');
      tableWrap.className = 'table-scroll definition-table-wrap';
      var table = document.createElement('table');
      table.className = 'data-table definition-table';
      var thead = document.createElement('thead');
      var headRow = document.createElement('tr');
      ['Sisi', 'Nominal', 'Nama Akun', 'No. Akun', 'Status'].forEach(function (label, idx) {
        var th = document.createElement('th');
        th.textContent = label;
        if (idx === 1) th.className = 'num';
        headRow.appendChild(th);
      });
      thead.appendChild(headRow);
      table.appendChild(thead);
      var tbody = document.createElement('tbody');
      for (var li = 0; li < grp.rows.length; li++) {
        var line = grp.rows[li];
        var rowKey = String(line.rowNumber);
        var assignment = defs.assignments[rowKey];
        var typed = defs.entryText[rowKey] !== undefined ? defs.entryText[rowKey] : (assignment ? assignment.name : '');
        var invalid = !!typed && !assignment;
        var invalidMsg = invalid ? (resolveAccountReference(typed).error || 'Nama atau No. Akun tidak valid.') : '';
        var tr = document.createElement('tr');
        tr.className = 'definition-line definition-line--' + (line.side || 'unknown');
        tr.setAttribute('data-row-number', rowKey);
        tr.setAttribute('data-side', line.side);

        var tdSide = document.createElement('td');
        var sidePill = document.createElement('span');
        sidePill.className = 'def-side def-side--' + (line.side || 'unknown');
        sidePill.textContent = line.slotLabel || 'Baris';
        tdSide.appendChild(sidePill);
        var rowMeta = document.createElement('span');
        rowMeta.className = 'def-row-meta';
        rowMeta.textContent = 'Baris ' + line.rowNumber;
        tdSide.appendChild(rowMeta);
        tr.appendChild(tdSide);

        var tdAmount = document.createElement('td');
        tdAmount.className = 'num mono';
        tdAmount.textContent = Core.formatMoneyIdr(line.amountCents || 0);
        tr.appendChild(tdAmount);

        var tdName = document.createElement('td');
        tdName.className = 'def-name-cell';
        var input = document.createElement('input');
        input.type = 'text';
        input.className = 'input input--sm def-name-input' + (invalid ? ' is-invalid' : '') + (assignment ? ' is-valid' : '');
        input.setAttribute('data-row-number', rowKey);
        input.setAttribute('data-field', 'ACCOUNT_NAME');
        input.setAttribute('role', 'combobox');
        input.setAttribute('aria-autocomplete', 'list');
        input.setAttribute('aria-haspopup', 'listbox');
        input.setAttribute('aria-expanded', 'false');
        input.setAttribute('aria-controls', 'accountPickerList');
        input.setAttribute('autocomplete', 'off');
        input.setAttribute('spellcheck', 'false');
        input.setAttribute('placeholder', 'Ketik / pilih Nama atau No. Akun…');
        input.setAttribute('aria-label', 'Nama atau No. Akun baris ' + line.rowNumber + ' (' + (line.slotLabel || '') + ')');
        input.value = typed;
        if (invalid) {
          input.setAttribute('aria-invalid', 'true');
          input.title = invalidMsg;
        }
        tdName.appendChild(input);
        var inlineError = document.createElement('span');
        inlineError.className = 'def-line-error';
        inlineError.setAttribute('data-error-for', rowKey);
        inlineError.hidden = !invalid;
        inlineError.textContent = invalidMsg;
        tdName.appendChild(inlineError);
        tr.appendChild(tdName);

        var tdNo = document.createElement('td');
        tdNo.className = 'mono def-line-no';
        tdNo.textContent = assignment ? assignment.accountNo : '—';
        tr.appendChild(tdNo);

        var tdStatus = document.createElement('td');
        var statusSpan = document.createElement('span');
        statusSpan.className = 'def-line-status ' + (assignment ? 'is-ok' : (invalid ? 'is-danger' : 'is-pending'));
        statusSpan.textContent = assignment ? 'Terpetakan' : (invalid ? 'Tidak valid' : 'Belum diisi');
        tdStatus.appendChild(statusSpan);
        tr.appendChild(tdStatus);

        tbody.appendChild(tr);
      }
      table.appendChild(tbody);
      tableWrap.appendChild(table);
      card.appendChild(tableWrap);

      if (grp.errors && grp.errors.length) {
        var groupErr = document.createElement('ul');
        groupErr.className = 'def-group-errors';
        grp.errors.forEach(function (message) {
          var liErr = document.createElement('li');
          liErr.textContent = message;
          groupErr.appendChild(liErr);
        });
        card.appendChild(groupErr);
      }
      frag.appendChild(card);
    }
    dom.definitionGroups.appendChild(frag);

    if (dom.definitionPageInfo) {
      dom.definitionPageInfo.textContent = 'Menampilkan ' + Core.formatInteger(startIndex + 1) + '–' +
        Core.formatInteger(endIndex) + ' dari ' + Core.formatInteger(total) + ' transaksi';
    }
    if (dom.definitionPagerNav) dom.definitionPagerNav.hidden = false;
    if (dom.definitionPageIndicator) dom.definitionPageIndicator.textContent = 'Halaman ' + page + ' / ' + pages;
    if (dom.definitionPrevBtn) dom.definitionPrevBtn.hidden = total <= pageSize;
    if (dom.definitionNextBtn) dom.definitionNextBtn.hidden = total <= pageSize;
    updateDefinitionPagerButtons();
  }

  function handleDefinitionInput(event) {
    var input = event.target;
    if (!input || !input.matches || !input.matches('.def-name-input')) return;
    if (!state.definitions.applied) return;
    var rowKey = input.getAttribute('data-row-number');
    var line = state.definitions.lineByRow[rowKey];
    if (!line) return;
    var text = input.value;
    state.definitions.entryText[rowKey] = text;
    var res = applyAssignmentFromText(line, text);
    if (res.ok && res.formatted) {
      input.value = res.account.name;
      showToast('Nomor Akun ' + res.original + ' diformat menjadi ' + res.account.no + '.');
    }
    updateDefinitionRowUI(input, res, text);
    state.accountPicker.activeIndex = 0;
    openAccountPicker(input, null);
    syncAssignmentsToTargets();
    if (state.summary) invalidateValidatedForEdit();
    updateDefinitionsUI();
    updateValidateState();
    scheduleHistorySnapshot('definition', 'Nama Akun baris ' + rowKey + ' diubah');
  }

  function renderAccountLive() {
    if (!dom.accountLivePanel || !dom.accountLiveBody) return;
    if (!dom.accountLiveDialog || !dom.accountLiveDialog.open) return;
    if (dom.accountLiveError) { dom.accountLiveError.hidden = true; dom.accountLiveError.textContent = ''; }
    if (!state.definitions.applied) {
      dom.accountLiveBody.innerHTML = '';
      return;
    }
    try {
      var defs = state.definitions;
      var accounts = activeAccounts();
      var entries = [];
      var groups = defs.data ? (defs.data.groups || []) : [];
      var definitionTotals = Core.computeDefinitionTotals(groups);
      for (var g = 0; g < groups.length; g++) {
        for (var i = 0; i < groups[g].rows.length; i++) {
          var line = groups[g].rows[i];
          var asg = defs.assignments[String(line.rowNumber)];
          if (!asg) continue;
          entries.push({
            accountNo: asg.accountNo,
            debitCents: line.debitCents || 0,
            creditCents: line.creditCents || 0
          });
        }
      }
      var balances = Core.computeAccountBalances(accounts, entries);
      var unmappedRows = Math.max(0, definitionTotals.rowCount - entries.length);
      var statusText = definitionTotals.balanced ? 'Seimbang' : 'Tidak seimbang';
      if (dom.accountLiveMeta) {
        dom.accountLiveMeta.textContent = activeAccountLabel() + ' · ' + Core.formatInteger(accounts.length) + ' akun · ' +
          Core.formatInteger(entries.length) + ' baris terpetakan';
      }
      if (dom.accountLiveTotalDebit) dom.accountLiveTotalDebit.textContent = Core.formatMoneyIdr(definitionTotals.debitCents);
      if (dom.accountLiveTotalCredit) dom.accountLiveTotalCredit.textContent = Core.formatMoneyIdr(definitionTotals.creditCents);
      if (dom.accountLiveTotalDebitSub) dom.accountLiveTotalDebitSub.textContent = 'semua ' + Core.formatInteger(definitionTotals.rowCount) + ' baris transaksi';
      if (dom.accountLiveTotalCreditSub) dom.accountLiveTotalCreditSub.textContent = 'semua ' + Core.formatInteger(definitionTotals.rowCount) + ' baris transaksi';
      if (dom.accountLiveTotalDiff) dom.accountLiveTotalDiff.textContent = Core.formatSignedMoneyIdr(definitionTotals.diffCents);
      if (dom.accountLiveStatusText) {
        dom.accountLiveStatusText.textContent = definitionTotals.balanced
          ? 'Seimbang · D = K'
          : 'Tidak seimbang · periksa nominal';
      }
      if (dom.accountLiveStatusCard) dom.accountLiveStatusCard.dataset.tone = definitionTotals.balanced ? 'ok' : 'warn';
      if (dom.accountLiveTotalBalance) dom.accountLiveTotalBalance.textContent = Core.formatSignedMoneyIdr(balances.totals.balanceCents);
      if (dom.accountLiveTotalBalanceSub) {
        dom.accountLiveTotalBalanceSub.textContent = 'Saldo Awal ' + Core.formatMoneyIdr(balances.totals.openingBalanceCents) +
          ' + Debit − Kredit terpetakan';
      }
      if (dom.accountLiveCoverage) {
        var coverage = Core.formatInteger(definitionTotals.rowCount) + ' baris transaksi dihitung pada Total Debit/Kredit';
        coverage += ' · ' + Core.formatInteger(entries.length) + ' baris terpetakan ke ' + Core.formatInteger(balances.accounts.length) + ' akun';
        if (unmappedRows > 0) coverage += ' · ' + Core.formatInteger(unmappedRows) + ' baris belum memiliki Nama Akun valid (tetap dihitung pada total)';
        if (balances.unmatched.count > 0) {
          coverage += ' · ' + Core.formatInteger(balances.unmatched.count) + ' nomor akun tidak ditemukan pada daftar aktif';
        }
        dom.accountLiveCoverage.textContent = coverage;
      }
      dom.accountLiveBody.innerHTML = '';
      var frag = document.createDocumentFragment();
      if (!balances.groups.length) {
        var emptyRow = document.createElement('tr');
        var emptyCell = document.createElement('td');
        emptyCell.colSpan = 6;
        emptyCell.className = 'account-live-empty';
        emptyCell.textContent = 'Belum ada akun aktif untuk ditampilkan.';
        emptyRow.appendChild(emptyCell);
        frag.appendChild(emptyRow);
      }
      for (var gi = 0; gi < balances.groups.length; gi++) {
        var grp = balances.groups[gi];
        var typeRow = document.createElement('tr');
        typeRow.className = 'account-live-type';
        var typeCell = document.createElement('td');
        typeCell.colSpan = 6;
        typeCell.textContent = grp.type + ' · ' + Core.formatInteger(grp.accounts.length) + ' akun';
        typeRow.appendChild(typeCell);
        frag.appendChild(typeRow);
        for (var ai = 0; ai < grp.accounts.length; ai++) {
          var acc = grp.accounts[ai];
          var tr = document.createElement('tr');
          if (acc.lines > 0) tr.className = 'is-used';
          var level = Core.resolveAccountLevel ? Core.resolveAccountLevel(acc) : (acc.level || 1);
          tr.setAttribute('data-account-level', String(level));
          var cells = [
            acc.no,
            acc.name,
            Core.formatMoneyIdr(acc.openingBalanceCents),
            Core.formatMoneyIdr(acc.debitCents),
            Core.formatMoneyIdr(acc.creditCents),
            Core.formatSignedMoneyIdr(acc.balanceCents)
          ];
          for (var ci = 0; ci < cells.length; ci++) {
            var td = document.createElement('td');
            td.textContent = cells[ci];
            if (ci === 0) td.className = 'mono';
            if (ci === 1) {
              td.className = 'account-live-name';
              td.style.paddingLeft = (12 + (Math.min(level, 8) - 1) * 16) + 'px';
              td.title = 'Level hierarki ' + level;
            }
            if (ci >= 2) td.className = (td.className ? td.className + ' ' : '') + 'num mono';
            if ((ci === 2 && !acc.openingBalanceCents) || (ci === 3 && !acc.debitCents) || (ci === 4 && !acc.creditCents)) {
              td.classList.add('cell-zero');
            }
            tr.appendChild(td);
          }
          frag.appendChild(tr);
        }
      }
      dom.accountLiveBody.appendChild(frag);
    } catch (error) {
      var message = error && error.message ? error.message : String(error);
      if (dom.accountLiveBody) dom.accountLiveBody.innerHTML = '';
      if (dom.accountLiveError) {
        dom.accountLiveError.hidden = false;
        dom.accountLiveError.textContent = 'Gagal menghitung saldo live: ' + message;
      }
    }
  }

  function openAccountLiveDialog() {
    if (!state.definitions.applied) {
      showToast('Terapkan data terlebih dahulu untuk melihat saldo live.');
      return;
    }
    if (!dom.accountLiveDialog) return;
    closeAccountPicker();
    if (dom.accountLiveError) { dom.accountLiveError.hidden = true; dom.accountLiveError.textContent = ''; }
    openDialog(dom.accountLiveDialog);
    if (dom.accountBalanceBtn) dom.accountBalanceBtn.setAttribute('aria-expanded', 'true');
    renderAccountLive();
  }

  function accountReportData() {
    var defs = state.definitions;
    var accounts = activeAccounts();
    var entries = [];
    if (defs.applied && defs.data) {
      var groups = defs.data.groups || [];
      for (var g = 0; g < groups.length; g++) {
        for (var i = 0; i < groups[g].rows.length; i++) {
          var line = groups[g].rows[i];
          var asg = defs.assignments[String(line.rowNumber)];
          if (!asg) continue;
          entries.push({ accountNo: asg.accountNo, debitCents: line.debitCents || 0, creditCents: line.creditCents || 0 });
        }
      }
    }
    return {
      accounts: accounts,
      entries: entries,
      balances: Core.computeAccountBalances(accounts, entries),
      stats: getDefinitionStats()
    };
  }

  function updateAccountReportMeta() {
    if (!dom.accountReportMeta) return;
    var data = accountReportData();
    var stats = data.stats;
    if (dom.accountReportMetaTitle) dom.accountReportMetaTitle.textContent = activeAccountLabel();
    if (dom.accountReportMetaDetail) {
      var detail = Core.formatInteger(data.accounts.length) + ' akun · ' +
        Core.formatInteger(data.entries.length) + ' baris terpakai';
      if (stats.applied) {
        detail += ' · Saldo akhir ' + Core.formatSignedMoneyIdr(data.balances.totals.balanceCents);
      }
      dom.accountReportMetaDetail.textContent = detail;
    }
    if (dom.accountReportStatusPill) {
      if (!stats.applied) {
        dom.accountReportStatusPill.className = 'pill pill--muted pill--xs';
        dom.accountReportStatusPill.textContent = 'Belum ada transaksi';
      } else if (stats.complete) {
        dom.accountReportStatusPill.className = 'pill pill--ok pill--xs';
        dom.accountReportStatusPill.textContent = 'Definisi lengkap';
      } else {
        dom.accountReportStatusPill.className = 'pill pill--warn pill--xs';
        dom.accountReportStatusPill.textContent = Core.formatInteger(stats.assigned) + ' / ' + Core.formatInteger(stats.total) + ' baris';
      }
    }
  }

  function clearAccountReportMessages() {
    if (dom.accountReportFeedback) { dom.accountReportFeedback.hidden = true; dom.accountReportFeedback.textContent = ''; }
    if (dom.accountReportError) { dom.accountReportError.hidden = true; dom.accountReportError.textContent = ''; }
  }

  function updateAccountReportBusyUI() {
    var busy = state.accountReportBusy || '';
    var buttons = [
      { el: dom.downloadAccountReportExcelBtn, kind: 'excel' },
      { el: dom.downloadAccountReportPdfBtn, kind: 'pdf' }
    ];
    buttons.forEach(function (item) {
      if (!item.el) return;
      var active = busy === item.kind;
      item.el.disabled = !!busy;
      item.el.classList.toggle('is-busy', active);
      item.el.setAttribute('aria-busy', active ? 'true' : 'false');
      var spinner = item.el.querySelector('.account-report-option__spinner');
      if (spinner) spinner.hidden = !active;
    });
    if (dom.accountReportDialog) dom.accountReportDialog.setAttribute('aria-busy', busy ? 'true' : 'false');
  }

  function openAccountReportDialog() {
    if (!dom.accountReportDialog) return;
    closeAccountPicker();
    updateAccountReportMeta();
    clearAccountReportMessages();
    updateAccountReportBusyUI();
    openDialog(dom.accountReportDialog);
  }

  function buildAccountReportExcelBlob(data) {
    var accounts = data.accounts;
    var entries = data.entries;
    var balances = data.balances;
    var stats = data.stats;
    var rows = [['No. Akun', 'Nama Akun', 'Tipe Induk', 'Saldo Awal', 'Debit', 'Kredit', 'Saldo Akhir', 'Baris Terpetakan', 'Sumber']];
    var sourceLabel = activeAccountLabel();
    for (var a = 0; a < balances.accounts.length; a++) {
      var acc = balances.accounts[a];
      rows.push([
        acc.no,
        acc.name,
        acc.type,
        acc.openingBalanceCents / 100,
        acc.debitCents / 100,
        acc.creditCents / 100,
        acc.balanceCents / 100,
        acc.lines,
        sourceLabel
      ]);
    }
    rows.push([
      'TOTAL', '', '', balances.totals.openingBalanceCents / 100,
      balances.totals.debitCents / 100, balances.totals.creditCents / 100,
      balances.totals.balanceCents / 100, entries.length, ''
    ]);
    var ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [{ wch: 14 }, { wch: 34 }, { wch: 28 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 18 }, { wch: 15 }, { wch: 42 }];
    for (var r = 1; r < rows.length; r++) {
      for (var c = 3; c <= 6; c++) {
        var addr = XLSX.utils.encode_cell({ r: r, c: c });
        if (ws[addr] && ws[addr].t === 'n') ws[addr].z = '#,##0.00';
      }
    }
    var summary = [
      ['LAPORAN DAFTAR AKUN & SALDO AKHIR'],
      ['Sumber daftar akun', activeAccountLabel()],
      ['Nama file unggahan', state.accountCatalog.activeSource === 'user' ? state.accountCatalog.userFileName : 'Default Akun Ind.xls'],
      ['Waktu laporan', new Date().toLocaleString('id-ID')],
      ['Jumlah akun aktif', accounts.length],
      ['Status definisi', stats.complete ? 'Lengkap' : (stats.assigned + ' / ' + stats.total + ' baris')],
      ['Total Debit', balances.totals.debitCents / 100],
      ['Total Kredit', balances.totals.creditCents / 100],
      ['Total Saldo Akhir', balances.totals.balanceCents / 100],
      [],
      ['Catatan', 'Saldo default selalu 0. Saldo upload dibaca dari kolom Saldo/Saldo Akhir file ekspor Accurate 5. Saldo Akhir = Saldo Awal + Debit - Kredit.']
    ];
    var wsSummary = XLSX.utils.aoa_to_sheet(summary);
    wsSummary['!cols'] = [{ wch: 28 }, { wch: 80 }];
    [6, 7, 8].forEach(function (rowIdx) {
      var cellAddr = XLSX.utils.encode_cell({ r: rowIdx, c: 1 });
      if (wsSummary[cellAddr] && wsSummary[cellAddr].t === 'n') wsSummary[cellAddr].z = '#,##0.00';
    });
    var typeRows = [['Tipe Induk', 'Jumlah Akun', 'Saldo Awal', 'Debit', 'Kredit', 'Saldo Akhir']];
    var typeOpening = 0;
    for (var gi = 0; gi < balances.groups.length; gi++) {
      var grp = balances.groups[gi];
      var groupOpening = 0;
      for (var ga = 0; ga < grp.accounts.length; ga++) {
        groupOpening += grp.accounts[ga].openingBalanceCents;
      }
      typeOpening += groupOpening;
      typeRows.push([
        grp.type || 'Tanpa Tipe', grp.accounts.length,
        groupOpening / 100, grp.debitCents / 100, grp.creditCents / 100, grp.balanceCents / 100
      ]);
    }
    typeRows.push([
      'TOTAL', accounts.length, typeOpening / 100,
      balances.totals.debitCents / 100, balances.totals.creditCents / 100, balances.totals.balanceCents / 100
    ]);
    var wsType = XLSX.utils.aoa_to_sheet(typeRows);
    wsType['!cols'] = [{ wch: 34 }, { wch: 13 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 18 }];
    for (var trIdx = 1; trIdx < typeRows.length; trIdx++) {
      for (var tcIdx = 2; tcIdx <= 5; tcIdx++) {
        var tAddr = XLSX.utils.encode_cell({ r: trIdx, c: tcIdx });
        if (wsType[tAddr] && wsType[tAddr].t === 'n') wsType[tAddr].z = '#,##0.00';
      }
    }
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Daftar Akun');
    XLSX.utils.book_append_sheet(wb, wsType, 'Per Tipe Induk');
    XLSX.utils.book_append_sheet(wb, wsSummary, 'Ringkasan');
    var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
    return {
      blob: new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      filename: 'Laporan_Daftar_Akun_' + nowStamp() + '.xlsx'
    };
  }

  function buildAccountReportPdfBlob(data) {
    var balances = data.balances;
    var accounts = data.accounts;
    var entries = data.entries;
    var stats = data.stats;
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
      white: [1, 1, 1]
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
      { label: 'No. Akun', width: 72, align: 'left' },
      { label: 'Nama Akun', width: 220, align: 'left' },
      { label: 'Tipe Induk', width: 146, align: 'left' },
      { label: 'Saldo Awal', width: 86, align: 'right' },
      { label: 'Debit', width: 84, align: 'right' },
      { label: 'Kredit', width: 84, align: 'right' },
      { label: 'Saldo Akhir', width: 86, align: 'right' }
    ];

    function drawTableHeader(atTop) {
      var h = 22;
      addRect(MARGIN, atTop, CONTENT_W, h, 'ink');
      var x = MARGIN;
      for (var i = 0; i < columns.length; i++) {
        if (columns[i].align === 'right') addTextRight(columns[i].label, x + columns[i].width - 4, atTop + 6, 8.2, true, 'white');
        else addText(columns[i].label, x + 4, atTop + 6, 8.2, true, 'white');
        x += columns[i].width;
      }
      return atTop + h;
    }

    function startContinuationPage() {
      newPage();
      addText('Laporan Daftar Akun & Saldo Akhir - lanjutan', MARGIN, 26, 10, true, 'ink');
      addTextRight('Dibuat: ' + pdfDateTime(generatedAt), PAGE_W - MARGIN, 28, 8, false, 'muted');
      return drawTableHeader(44);
    }

    newPage();
    addText('Laporan Daftar Akun & Saldo Akhir', MARGIN, 28, 16, true, 'ink');
    addText('AkuratXML - Accurate 5 Exim Builder', MARGIN, 49, 9, false, 'muted');
    addTextRight('Dibuat: ' + pdfDateTime(generatedAt), PAGE_W - MARGIN, 31, 8.5, false, 'muted');
    addLine(MARGIN, 66, PAGE_W - MARGIN, 66, 'line', 1);

    var statusText = stats.complete
      ? 'Lengkap'
      : Core.formatInteger(stats.assigned) + ' / ' + Core.formatInteger(stats.total) + ' baris terpetakan';
    var metaLines = [
      'Sumber daftar akun: ' + activeAccountLabel(),
      'Ringkasan: ' + Core.formatInteger(accounts.length) + ' akun | ' + Core.formatInteger(entries.length) + ' baris terpakai | Status definisi: ' + statusText,
      'Total Saldo Awal: ' + Core.formatMoneyIdr(balances.totals.openingBalanceCents) +
        ' | Total Debit: ' + Core.formatMoneyIdr(balances.totals.debitCents) +
        ' | Total Kredit: ' + Core.formatMoneyIdr(balances.totals.creditCents) +
        ' | Total Saldo Akhir: ' + Core.formatSignedMoneyIdr(balances.totals.balanceCents)
    ];
    var wrappedMeta = [];
    for (var mi = 0; mi < metaLines.length; mi++) {
      wrappedMeta = wrappedMeta.concat(pdfWrap(metaLines[mi], CONTENT_W - 20, 8.5, false));
    }
    var metaTop = 78;
    var metaH = wrappedMeta.length * 11.5 + 16;
    addRect(MARGIN, metaTop, CONTENT_W, metaH, 'soft');
    setStroke('line');
    add(MARGIN.toFixed(2) + ' ' + (PAGE_H - metaTop - metaH).toFixed(2) + ' ' +
      CONTENT_W.toFixed(2) + ' ' + metaH.toFixed(2) + ' re S');
    for (var ml = 0; ml < wrappedMeta.length; ml++) {
      addText(wrappedMeta[ml], MARGIN + 10, metaTop + 8 + ml * 11.5, 8.5, false, 'ink');
    }

    var tableRows = [];
    for (var gi = 0; gi < balances.groups.length; gi++) {
      var grp = balances.groups[gi];
      var groupOpening = 0;
      for (var ga = 0; ga < grp.accounts.length; ga++) groupOpening += grp.accounts[ga].openingBalanceCents;
      for (var ai = 0; ai < grp.accounts.length; ai++) {
        var acc = grp.accounts[ai];
        tableRows.push({
          kind: 'account',
          values: [
            acc.no, acc.name, acc.type,
            Core.formatMoneyIdr(acc.openingBalanceCents),
            Core.formatMoneyIdr(acc.debitCents),
            Core.formatMoneyIdr(acc.creditCents),
            Core.formatSignedMoneyIdr(acc.balanceCents)
          ]
        });
      }
      tableRows.push({
        kind: 'subtotal',
        values: [
          '', 'Subtotal ' + (grp.type || 'Tanpa Tipe'), '',
          Core.formatMoneyIdr(groupOpening),
          Core.formatMoneyIdr(grp.debitCents),
          Core.formatMoneyIdr(grp.creditCents),
          Core.formatSignedMoneyIdr(grp.balanceCents)
        ]
      });
    }
    tableRows.push({
      kind: 'total',
      values: [
        '', 'TOTAL', '',
        Core.formatMoneyIdr(balances.totals.openingBalanceCents),
        Core.formatMoneyIdr(balances.totals.debitCents),
        Core.formatMoneyIdr(balances.totals.creditCents),
        Core.formatSignedMoneyIdr(balances.totals.balanceCents)
      ]
    });

    var topY = drawTableHeader(metaTop + metaH + 12);
    var ROW_FONT = 8.2;
    var LINE_H = 10.4;
    var PAD = 4;
    var ROW_PAD_Y = 4;

    for (var ri = 0; ri < tableRows.length; ri++) {
      var row = tableRows[ri];
      var wrapped = [];
      var maxLines = 1;
      for (var ci = 0; ci < columns.length; ci++) {
        var cellLines = pdfWrap(row.values[ci], columns[ci].width - PAD * 2, ROW_FONT, row.kind === 'total');
        wrapped.push(cellLines);
        maxLines = Math.max(maxLines, cellLines.length);
      }
      var lineOffset = 0;
      while (lineOffset < maxLines) {
        var available = CONTENT_BOTTOM - topY;
        var fit = Math.floor((available - ROW_PAD_Y * 2) / LINE_H);
        if (fit < 1) {
          topY = startContinuationPage();
          continue;
        }
        var drawCount = Math.min(maxLines - lineOffset, fit);
        var rowH = drawCount * LINE_H + ROW_PAD_Y * 2;
        if (row.kind === 'subtotal' || row.kind === 'total') addRect(MARGIN, topY, CONTENT_W, rowH, 'soft');
        else if (ri % 2 === 1) addRect(MARGIN, topY, CONTENT_W, rowH, 'soft');
        addLine(MARGIN, topY + rowH, PAGE_W - MARGIN, topY + rowH, 'line', 0.5);
        var x = MARGIN;
        for (var col = 0; col < columns.length; col++) {
          var lines = wrapped[col];
          var bold = row.kind === 'subtotal' || row.kind === 'total';
          if (lineOffset > 0 && col < 2) {
            if (lines[0]) {
              if (columns[col].align === 'right') addTextRight(lines[0], x + columns[col].width - PAD, topY + ROW_PAD_Y, ROW_FONT, bold, 'ink');
              else addText(lines[0], x + PAD, topY + ROW_PAD_Y, ROW_FONT, bold, 'ink');
            }
          } else {
            for (var li = 0; li < drawCount; li++) {
              var lineText = lines[lineOffset + li] || '';
              if (!lineText) continue;
              if (columns[col].align === 'right') addTextRight(lineText, x + columns[col].width - PAD, topY + ROW_PAD_Y + li * LINE_H, ROW_FONT, bold, 'ink');
              else addText(lineText, x + PAD, topY + ROW_PAD_Y + li * LINE_H, ROW_FONT, bold, 'ink');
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
      addText('AkuratXML | Laporan Daftar Akun | ' + pdfDateTime(generatedAt), MARGIN, PAGE_H - 24, 8, false, 'muted');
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
    return {
      blob: new Blob([pdf], { type: 'application/pdf' }),
      filename: 'Laporan_Daftar_Akun_' + nowStamp() + '.pdf'
    };
  }

  async function downloadAccountReportFormat(kind) {
    if (state.accountReportBusy) return;
    clearAccountReportMessages();
    var isExcel = kind === 'excel';
    if (isExcel && typeof XLSX === 'undefined') {
      var libMsg = 'Library Excel belum termuat. Coba muat ulang halaman.';
      if (dom.accountReportError) { dom.accountReportError.hidden = false; dom.accountReportError.textContent = libMsg; }
      showToast(libMsg);
      return;
    }
    state.accountReportBusy = kind;
    updateAccountReportBusyUI();
    if (dom.accountReportFeedback) {
      dom.accountReportFeedback.hidden = false;
      dom.accountReportFeedback.textContent = isExcel ? 'Menyiapkan laporan Excel…' : 'Menyiapkan laporan PDF…';
    }
    try {
      await nextFrame();
      var data = accountReportData();
      var result = isExcel ? buildAccountReportExcelBlob(data) : buildAccountReportPdfBlob(data);
      var url = URL.createObjectURL(result.blob);
      triggerDownload(url, result.filename);
      setTimeout(function () { try { URL.revokeObjectURL(url); } catch (error) { /* ignore */ } }, 10000);
      addLog('AKUN', 'Laporan daftar akun diunduh: ' + result.filename + ' (' + Core.formatInteger(data.accounts.length) + ' akun, ' +
        Core.formatInteger(data.entries.length) + ' baris terpetakan).', 'ok');
      showToast('Laporan daftar akun diunduh: ' + result.filename);
      if (dom.accountReportFeedback) {
        dom.accountReportFeedback.hidden = false;
        dom.accountReportFeedback.textContent = 'Berhasil diunduh: ' + result.filename;
      }
    } catch (error) {
      var errMsg = error && error.message ? error.message : String(error);
      addLog('ERROR', 'Gagal membuat laporan daftar akun: ' + errMsg, 'error');
      if (dom.accountReportFeedback) { dom.accountReportFeedback.hidden = true; dom.accountReportFeedback.textContent = ''; }
      if (dom.accountReportError) {
        dom.accountReportError.hidden = false;
        dom.accountReportError.textContent = 'Gagal membuat laporan ' + (isExcel ? 'Excel' : 'PDF') + ': ' + errMsg;
      }
      showToast('Gagal membuat laporan daftar akun.');
    } finally {
      state.accountReportBusy = '';
      updateAccountReportBusyUI();
    }
  }

  function showAccountFeedback(kind, message) {
    if (!dom.accountFeedback) return;
    dom.accountFeedback.hidden = !message;
    dom.accountFeedback.textContent = message || '';
    dom.accountFeedback.className = 'account-feedback' + (kind ? ' is-' + kind : '');
  }

  function accountGridFromSheet(ws) {
    if (!ws || !ws['!ref']) return [];
    var range = XLSX.utils.decode_range(ws['!ref']);
    var grid = [];
    for (var r = range.s.r; r <= range.e.r; r++) {
      var row = [];
      for (var c = range.s.c; c <= range.e.c; c++) {
        var cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
        var value = '';
        if (cell && cell.t !== 'z' && cell.t !== 'e') {
          if (cell.t === 'n' && typeof cell.v === 'number' && cell.z && /^0+(\.0+)?$/.test(String(cell.z).trim())) {
            try { value = XLSX.SSF.format(cell.z, cell.v); } catch (error) { value = cell.v; }
          } else if (cell.v !== undefined && cell.v !== null) {
            value = cell.v;
          }
        }
        row.push(value);
      }
      grid.push(row);
    }
    // Replicate merged-cell values across their range, matching what the
    // report displays so headers/account bands spanning columns stay readable.
    var merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
    for (var mi = 0; mi < merges.length; mi++) {
      var merge = merges[mi];
      if (!merge || !merge.s || !merge.e) continue;
      var sr = merge.s.r - range.s.r;
      var sc = merge.s.c - range.s.c;
      var er = Math.min(grid.length - 1, merge.e.r - range.s.r);
      var ec = Math.min((grid[sr] ? grid[sr].length : 0) - 1, merge.e.c - range.s.c);
      if (sr < 0 || sc < 0 || er < sr || ec < sc) continue;
      var topLeft = grid[sr] ? grid[sr][sc] : '';
      if (topLeft === '' || topLeft === null || topLeft === undefined) continue;
      for (var mr = sr; mr <= er; mr++) {
        if (!grid[mr]) continue;
        for (var mc = sc; mc <= ec; mc++) {
          var current = grid[mr][mc];
          if (current === '' || current === null || current === undefined) grid[mr][mc] = topLeft;
        }
      }
    }
    return grid;
  }

  function persistAccountCatalog() {
    if (!Storage || !Storage.supported() || !Storage.saveAccountList) return;
    var cat = state.accountCatalog;
    Storage.saveAccountList({
      activeSource: cat.activeSource,
      userAccounts: cat.userAccounts,
      userFileName: cat.userFileName,
      uploadedAt: cat.uploadedAt
    }).catch(function () { /* daftar tetap aktif untuk sesi ini */ });
  }

  function handleCatalogChanged(opts) {
    opts = opts || {};
    refreshAccountCatalogUI();
    var anyApplied = state.source === 'direct'
      ? !!state.definitions.applied
      : state.files.some(function (rec) { return !!(rec.definitions && rec.definitions.applied); });
    if (!anyApplied) {
      if (!opts.silent) updateValidateState();
      return;
    }
    revalidateAssignmentsAgainstCatalog();
    renderDefinitionGroups();
    state.definitions.bulkSlots = {};
    setBulkCompositionError('');
    closeAccountPicker();
    renderBulkSet();
    updateDefinitionsUI();
    if (state.source === 'excel') {
      var validated = state.files.filter(function (rec) { return !!rec.summary; });
      if (validated.length) {
        validated.forEach(clearRecordValidation);
        invalidateValidatedForFile(activeFileRecord() || validated[0]);
      } else {
        renderFileList();
        renderFileSelectors();
        renderActiveFileCard();
        updateValidateState();
      }
    } else if (state.summary) {
      invalidateValidatedForEdit();
    }
    if (!opts.silent) {
      updateValidateState();
      scheduleHistorySnapshot('definition', 'Sumber daftar akun diubah');
    }
  }

  async function saveAccountListHistorySnapshot(file, parsed, parseResult) {
    if (!History || !Storage || !Storage.supported() || !History.saveSnapshot) {
      return { saved: false, reason: 'unavailable' };
    }
    var cat = state.accountCatalog;
    var meta = parseResult.meta || {};
    var uploadedAt = cat.uploadedAt || Date.now();
    var warnings = parseResult.warnings || [];
    var payload = {
      schema: 3,
      kind: 'account-list',
      accountList: {
        fileName: file.name,
        fileSize: Number(file.size) || 0,
        uploadedAt: uploadedAt,
        accountCount: parsed.length,
        accounts: parsed,
        sheetName: meta.sheetName || '',
        sheetCount: meta.sheetCount || 0,
        parsedSheetCount: meta.parsedSheetCount || 0,
        warningCount: warnings.length,
        warnings: warnings.slice(0, 100),
        parseMeta: {
          headerRow: meta.headerRow || 0,
          columns: meta.columns || {},
          rawCount: meta.rawCount || 0,
          skippedRows: meta.skippedRows || 0,
          skippedHeaderRows: meta.skippedHeaderRows || 0,
          skippedNonDataRows: meta.skippedNonDataRows || 0,
          duplicateCount: meta.duplicateCount || 0,
          sheetCount: meta.sheetCount || 0,
          parsedSheetCount: meta.parsedSheetCount || 0,
          sheets: (meta.sheets || []).map(function (sh) {
            return {
              sheetName: sh.sheetName,
              headerFound: !!sh.headerFound,
              count: sh.count || 0,
              rawCount: sh.rawCount || 0,
              skippedRows: sh.skippedRows || 0,
              skippedHeaderRows: sh.skippedHeaderRows || 0,
              skippedNonDataRows: sh.skippedNonDataRows || 0,
              duplicateCount: sh.duplicateCount || 0,
              warnings: sh.warnings || 0
            };
          })
        }
      }
    };
    var result = await History.saveSnapshot({
      kind: 'account-list',
      payload: payload,
      force: true,
      trigger: 'account-upload',
      triggerLabel: 'Unggah daftar akun',
      source: {
        type: 'account-list',
        kind: 'account-list',
        name: file.name,
        rowCount: parsed.length,
        accountCount: parsed.length,
        sheetName: meta.sheetName || ''
      },
      accountList: {
        fileName: file.name,
        uploadedAt: uploadedAt,
        accountCount: parsed.length,
        sheetName: meta.sheetName || ''
      },
      summary: { accountCount: parsed.length },
      verification: { done: false, errorCount: 0, validJvs: 0, totalJvs: 0 },
      xmlMeta: { created: false },
      accurate: {}
    });
    if (result && result.saved) {
      state.history.lastResult = 'Snapshot daftar akun disimpan · ' + formatBytes(result.record.compressedSize) +
        (result.pruned > 0 ? ' · ' + result.pruned + ' snapshot lama dipangkas' : '');
      if (result.pruned > 0) {
        addLog('HISTORI', 'Prune otomatis: ' + result.pruned + ' snapshot tertua dipangkas setelah menyimpan histori daftar akun.', 'warn', { quiet: true });
      }
      if (isSettingsOpen()) refreshHistoryList();
    }
    return result;
  }

  async function handleAccountFile(file) {
    if (!file || state.busy) return;
    if (typeof XLSX === 'undefined') {
      showAccountFeedback('danger', 'Library Excel belum termuat. Muat ulang halaman lalu coba lagi.');
      return;
    }
    if (!/\.(xls|xlsx)$/i.test(file.name || '')) {
      showAccountFeedback('danger', 'Format tidak didukung. Unggah file daftar akun ekspor Accurate 5 (.xls atau .xlsx).');
      showToast('Gunakan file .xls atau .xlsx daftar akun Accurate 5.');
      return;
    }
    showAccountFeedback('info', 'Membaca ' + file.name + '…');
    try {
      var buffer = await file.arrayBuffer();
      var wb = XLSX.read(new Uint8Array(buffer), {
        type: 'array', raw: true, cellNF: true, cellDates: false, cellStyles: false, bookVBA: false
      });
      var sheets = [];
      for (var s = 0; s < wb.SheetNames.length; s++) {
        var sheetName = wb.SheetNames[s];
        sheets.push({ name: sheetName, grid: accountGridFromSheet(wb.Sheets[sheetName]) });
      }
      var parseResult = Core.parseAccountWorkbook(sheets);
      if (!parseResult || !parseResult.accounts.length) {
        var firstError = parseResult && parseResult.errors && parseResult.errors.length
          ? parseResult.errors[0]
          : 'Daftar akun tidak ditemukan pada file.';
        throw new Error(firstError + ' Pastikan file adalah ekspor Accurate 5 dengan kolom No. Akun, Nama Akun, Tipe Akun, dan Saldo.');
      }
      var parsed = [];
      for (var a = 0; a < parseResult.accounts.length; a++) {
        var acc = sanitizeAccountRecord(parseResult.accounts[a], false);
        if (acc) parsed.push(acc);
      }
      if (!parsed.length) throw new Error('Tidak ada akun valid pada file.');
      var cat = state.accountCatalog;
      cat.userAccounts = parsed;
      cat.userFileName = file.name;
      cat.uploadedAt = Date.now();
      cat.activeSource = 'user';
      persistAccountCatalog();
      handleCatalogChanged({ silent: true });

      var snapshotResult = null;
      var snapshotError = '';
      if (History && Storage && Storage.supported()) {
        try {
          snapshotResult = await saveAccountListHistorySnapshot(file, parsed, parseResult);
          if (snapshotResult && !snapshotResult.saved && snapshotResult.reason && snapshotResult.reason !== 'unavailable') {
            snapshotError = snapshotResult.reason;
          }
        } catch (historyErr) {
          snapshotError = historyErr && historyErr.message ? historyErr.message : String(historyErr);
        }
      }
      if (snapshotError) {
        addLog('HISTORI', 'Daftar akun berhasil dimuat, tetapi snapshot histori gagal disimpan: ' + snapshotError, 'warn', { quiet: true });
      }

      var warnings = parseResult.warnings || [];
      var meta = parseResult.meta || {};
      var msg = 'Daftar akun "' + file.name + '" dimuat: ' + Core.formatInteger(parsed.length) + ' akun' +
        (meta.sheetCount > 1 ? ' dari ' + (meta.parsedSheetCount || 1) + ' sheet' : '') +
        (warnings.length ? ' · ' + warnings.length + ' peringatan' : '') +
        (snapshotResult && snapshotResult.saved ? ' · tersimpan di Histori Backup' : '') +
        (snapshotError ? ' · histori gagal disimpan' : '') + '.';
      var badTone = warnings.length || snapshotError;
      showAccountFeedback(badTone ? 'warn' : 'ok', msg +
        (warnings.length ? ' ' + warnings[0] : (snapshotError ? ' ' + snapshotError : '')));
      addLog('AKUN', msg, badTone ? 'warn' : 'ok');
      showToast('Daftar akun dimuat: ' + Core.formatInteger(parsed.length) + ' akun.');
      updateValidateState();
    } catch (error) {
      var errMsg = error && error.message ? error.message : String(error);
      showAccountFeedback('danger', 'Daftar akun gagal dibaca: ' + errMsg);
      addLog('ERROR', 'Daftar akun gagal dibaca: ' + errMsg, 'error');
      showToast('Daftar akun gagal dibaca. Periksa format file.');
    } finally {
      if (dom.accountFileInput) dom.accountFileInput.value = '';
    }
  }

  function handleAccountSourceChange() {
    if (!dom.accountSourceSelect) return;
    var next = dom.accountSourceSelect.value === 'user' && state.accountCatalog.userAccounts.length ? 'user' : 'default';
    if (next === state.accountCatalog.activeSource) return;
    state.accountCatalog.activeSource = next;
    persistAccountCatalog();
    handleCatalogChanged({ silent: true });
    showAccountFeedback('ok', 'Sumber daftar akun aktif: ' + activeAccountLabel() + '.');
    addLog('AKUN', 'Sumber daftar akun diubah ke ' + activeAccountLabel() + '.', 'info');
    updateValidateState();
  }

  function activeFileRecord() {
    for (var i = 0; i < state.files.length; i++) {
      if (state.files[i].id === state.activeFileId) return state.files[i];
    }
    return null;
  }

  function findFileRecord(id) {
    if (id === undefined || id === null) return null;
    var key = String(id);
    for (var i = 0; i < state.files.length; i++) {
      if (state.files[i].id === key) return state.files[i];
    }
    return null;
  }

  function makeFileRecord(meta) {
    state.fileSeq++;
    return {
      id: 'f' + Date.now().toString(36) + '_' + state.fileSeq,
      meta: meta || { name: 'File', size: 0, type: 'excel', sheetName: 'JURNAL' },
      rowCount: 0,
      skippedRows: 0,
      parseState: 'queued',
      parseError: '',
      debug: null,
      definitions: makeEmptyDefinitions(),
      summary: null,
      errors: [],
      previewRows: [],
      addedAt: Date.now()
    };
  }

  function persistActiveFileRecord() {
    if (state.source !== 'excel') return;
    var rec = activeFileRecord();
    if (!rec) return;
    rec.definitions = state.definitions;
    if (state.meta) rec.meta = state.meta;
    if (state.stagedFile) {
      rec.rowCount = state.stagedFile.rowCount || 0;
      rec.skippedRows = state.stagedFile.skippedRows || 0;
    }
  }

  function currentFileKey() {
    if (state.source === 'direct') return '__direct__';
    return state.activeFileId || '__legacy__';
  }

  function totalUploadBytes() {
    var total = 0;
    for (var i = 0; i < state.files.length; i++) {
      var rec = state.files[i];
      total += Number(rec.meta && rec.meta.size) || 0;
    }
    return total;
  }

  function errorLocationLabel(err, meta) {
    var bits = [];
    if (meta && meta.type === 'excel' && meta.sheetName) bits.push('Sheet "' + meta.sheetName + '"');
    var rows = (err.rows && err.rows.length > 1) ? err.rows.join(', ') : err.row;
    if (rows !== undefined && rows !== null && rows !== '') bits.push('Baris ' + rows);
    if (err.cell) bits.push('Sel ' + err.cell);
    if (!bits.length && meta && meta.type === 'demo') bits.push('Data contoh');
    return bits.join(' · ') || '—';
  }

  function decorateErrorWithFile(err, record) {
    var copy = Object.assign({}, err || {});
    var meta = (record && record.meta) || { name: 'Input langsung', type: 'direct', sheetName: '' };
    copy.fileId = (record && record.id) || '__direct__';
    copy.fileName = meta.name || 'File';
    copy.fileType = meta.type || 'excel';
    copy.sheetName = meta.sheetName || '';
    copy.location = errorLocationLabel(copy, meta);
    if (!copy.hint) copy.hint = Core.errorSuggestion ? Core.errorSuggestion(copy.field, copy.message) : '';
    return copy;
  }

  function describeRecordStatus(rec) {
    if (!rec) return { label: 'Menunggu file', tone: 'muted', busy: false };
    if (rec.parseState === 'queued') return { label: 'Antre', tone: 'muted', busy: false };
    if (rec.parseState === 'parsing') return { label: 'Membaca…', tone: 'muted', busy: true };
    if (rec.parseState === 'error') return { label: 'Gagal diproses', tone: 'danger', busy: false };
    if (rec.summary) {
      if (rec.summary.errorCount === 0) return { label: 'Valid', tone: 'ok', busy: false };
      if (rec.summary.validJvs > 0) return { label: Core.formatInteger(rec.summary.errorCount) + ' error', tone: 'warn', busy: false };
      return { label: 'Tidak valid', tone: 'danger', busy: false };
    }
    if (rec.definitions && rec.definitions.applied) {
      var stats = getDefinitionStats(rec.definitions);
      if (stats.complete) {
        if (stats.unbalancedCount > 0 || stats.errors.length) return { label: 'Perlu pemeriksaan', tone: 'warn', busy: false };
        return { label: 'Siap diverifikasi', tone: 'teal', busy: false };
      }
      if (stats.invalid > 0) return { label: 'Nama Akun tidak valid', tone: 'danger', busy: false };
      return { label: 'Lengkapi Nama Akun', tone: 'warn', busy: false };
    }
    return { label: 'Belum didefinisikan', tone: 'teal', busy: false };
  }

  function describeRecordMeta(rec) {
    if (!rec) return '—';
    if (rec.parseState === 'error') return rec.parseError || 'File gagal diproses.';
    if (rec.parseState === 'queued') return 'Menunggu antrean baca…';
    if (rec.parseState === 'parsing') {
      return (rec.meta && rec.meta.size > 0 ? formatBytes(rec.meta.size) + ' · ' : '') + 'membaca template…';
    }
    var meta = rec.meta || {};
    var parts = [];
    if (meta.type === 'demo') parts.push('Data contoh');
    else {
      if (meta.sheetName) parts.push('Sheet "' + meta.sheetName + '"');
      if (meta.size > 0) parts.push(formatBytes(meta.size));
    }
    parts.push(Core.formatInteger(rec.rowCount || 0) + ' baris');
    if (rec.skippedRows > 0) parts.push(Core.formatInteger(rec.skippedRows) + ' baris kosong dilewati');
    if (rec.summary) {
      parts.push(Core.formatInteger(rec.summary.totalJvs) + ' JV');
      if (rec.summary.errorCount > 0) parts.push(Core.formatInteger(rec.summary.errorCount) + ' error');
    } else if (rec.definitions && rec.definitions.applied) {
      var stats = getDefinitionStats(rec.definitions);
      parts.push(stats.assigned + ' / ' + stats.total + ' baris didefinisikan');
    }
    return parts.join(' · ');
  }

  function rebuildAggregateFromFiles() {
    var validated = [];
    for (var i = 0; i < state.files.length; i++) {
      if (state.files[i].summary) validated.push(state.files[i]);
    }
    if (!validated.length) {
      state.summary = null;
      state.errors = [];
      var act = activeFileRecord();
      state.meta = act ? act.meta : null;
      return;
    }
    var combined = Core.combineVerificationSummaries(validated.map(function (r) { return r.summary; }));
    combined.source = {
      name: validated.length === 1
        ? ((validated[0].meta && validated[0].meta.name) || 'File')
        : validated.length + ' file Excel',
      type: 'excel',
      sheetName: validated.length === 1 ? ((validated[0].meta && validated[0].meta.sheetName) || '') : '',
      fileCount: state.files.length
    };
    combined.fileCount = validated.length;
    combined.totalFileCount = state.files.length;
    combined.errorsTruncated = combined.errorsTruncated || false;
    var allErrors = [];
    for (var v = 0; v < validated.length; v++) {
      var rec = validated[v];
      var list = rec.errors || [];
      for (var e = 0; e < list.length; e++) allErrors.push(decorateErrorWithFile(list[e], rec));
    }
    state.summary = combined;
    state.errors = allErrors;
    var active = activeFileRecord();
    state.meta = active && active.meta ? active.meta : combined.source;
  }

  function allFilesValidatedClean() {
    if (!state.files.length) return false;
    for (var i = 0; i < state.files.length; i++) {
      var rec = state.files[i];
      if (!rec.summary || rec.parseState === 'error' || rec.summary.errorCount > 0) return false;
    }
    return true;
  }

  function updatePhaseFromState() {
    if (state.busy) return;
    if (state.source === 'direct') {
      state.phase = state.summary ? 'ready' : (hasDirectData() ? 'staged' : 'idle');
      return;
    }
    if (!state.files.length) {
      state.phase = 'idle';
      return;
    }
    state.phase = allFilesValidatedClean() ? 'ready' : 'staged';
  }

  function renderActiveFileCard() {
    if (state.source !== 'excel') return;
    var rec = activeFileRecord();
    if (!rec) {
      showUploadIdle();
      return;
    }
    dom.dropzone.hidden = true;
    dom.fileCard.hidden = false;
    dom.uploadFoot.hidden = true;
    var meta = rec.meta || {};
    dom.fileTypeIcon.textContent = meta.type === 'demo' ? 'DEMO' : fileKind(meta.name);
    dom.fileName.textContent = meta.type === 'demo' ? 'Contoh data AkuratXML' : (meta.name || 'File');
    dom.fileMeta.textContent = describeRecordMeta(rec);
    var status = describeRecordStatus(rec);
    dom.fileStatus.className = 'pill pill--' + status.tone;
    if (status.busy) {
      dom.fileStatus.innerHTML = '<span class="spinner" aria-hidden="true"></span>' + escapeHtml(status.label);
    } else {
      dom.fileStatus.textContent = status.label;
    }
    if (rec.parseState === 'error') {
      showFatalError('File Excel tidak dapat diproses', rec.parseError || 'File gagal diproses.', rec.debug || null);
    } else {
      dom.fatalAlert.hidden = true;
      dom.fatalDebug.hidden = true;
    }
  }

  function renderFileList() {
    var count = state.files.length;
    var totalBytes = totalUploadBytes();
    if (dom.uploadLimitPill) {
      dom.uploadLimitPill.textContent = formatBytes(totalBytes) + ' / 100 MB';
      var ratio = state.uploadMaxBytes ? totalBytes / state.uploadMaxBytes : 0;
      dom.uploadLimitPill.className = 'pill pill--xs ' + (ratio >= 0.9 ? 'pill--warn' : 'pill--muted');
    }
    if (dom.fileListMeta) {
      dom.fileListMeta.textContent = count
        ? Core.formatInteger(count) + ' file · total ' + formatBytes(totalBytes)
        : 'Belum ada file';
    }
    if (dom.fileListPanel) dom.fileListPanel.hidden = count <= 1;
    if (!dom.fileList) return;
    dom.fileList.innerHTML = '';
    if (count <= 1) return;
    var frag = document.createDocumentFragment();
    for (var i = 0; i < count; i++) {
      var rec = state.files[i];
      var item = document.createElement('div');
      item.className = 'file-item' + (rec.id === state.activeFileId ? ' is-active' : '') + (rec.parseState === 'error' ? ' is-error' : '');
      item.setAttribute('role', 'listitem');
      item.setAttribute('data-file-id', rec.id);

      var selectBtn = document.createElement('button');
      selectBtn.type = 'button';
      selectBtn.className = 'file-item__select';
      selectBtn.setAttribute('data-file-select', rec.id);
      selectBtn.setAttribute('aria-pressed', rec.id === state.activeFileId ? 'true' : 'false');
      selectBtn.setAttribute('aria-label', 'Jadikan file aktif: ' + ((rec.meta && rec.meta.name) || 'File'));
      var icon = document.createElement('span');
      icon.className = 'file-item__icon';
      icon.setAttribute('aria-hidden', 'true');
      icon.textContent = rec.meta && rec.meta.type === 'demo' ? 'DEMO' : fileKind(rec.meta && rec.meta.name);
      var body = document.createElement('span');
      body.className = 'file-item__body';
      var nameEl = document.createElement('span');
      nameEl.className = 'file-item__name';
      nameEl.textContent = (rec.meta && rec.meta.type === 'demo') ? 'Contoh data AkuratXML' : ((rec.meta && rec.meta.name) || 'File');
      var metaEl = document.createElement('span');
      metaEl.className = 'file-item__meta';
      metaEl.textContent = describeRecordMeta(rec);
      body.appendChild(nameEl);
      body.appendChild(metaEl);
      selectBtn.appendChild(icon);
      selectBtn.appendChild(body);

      var status = describeRecordStatus(rec);
      var pill = document.createElement('span');
      pill.className = 'pill pill--xs pill--' + status.tone;
      if (status.busy) {
        pill.innerHTML = '<span class="spinner" aria-hidden="true"></span>' + escapeHtml(status.label);
      } else {
        pill.textContent = status.label;
      }

      var removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'icon-btn file-item__remove';
      removeBtn.setAttribute('data-file-remove', rec.id);
      removeBtn.setAttribute('aria-label', 'Hapus file ' + nameEl.textContent + ' dari sesi');
      removeBtn.title = 'Hapus file dari sesi';
      removeBtn.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-x"/></svg>';

      item.appendChild(selectBtn);
      item.appendChild(pill);
      item.appendChild(removeBtn);
      frag.appendChild(item);
    }
    dom.fileList.appendChild(frag);
  }

  function renderFileSelectors() {
    var multi = state.files.length > 1;
    if (dom.definitionFilePanel) dom.definitionFilePanel.hidden = !multi;
    if (dom.definitionFileInline) dom.definitionFileInline.hidden = !multi;
    var selects = [dom.definitionFileSelect, dom.definitionFileSelectCard];
    selects.forEach(function (select) {
      if (!select) return;
      select.innerHTML = '';
      if (!state.files.length) return;
      state.files.forEach(function (rec) {
        var opt = document.createElement('option');
        opt.value = rec.id;
        var status = describeRecordStatus(rec);
        var label = (rec.meta && rec.meta.type === 'demo') ? 'Contoh data AkuratXML' : ((rec.meta && rec.meta.name) || 'File');
        opt.textContent = label + ' · ' + status.label;
        select.appendChild(opt);
      });
      if (state.activeFileId && findFileRecord(state.activeFileId)) select.value = state.activeFileId;
    });
    if (dom.definitionFileHint) {
      dom.definitionFileHint.textContent = multi
        ? Core.formatInteger(state.files.length) + ' file dalam sesi. Definisi akun, verifikasi, dan hasil tiap file disimpan terpisah.'
        : 'Pilih file yang ingin didefinisikan. Perubahan tiap file disimpan terpisah.';
    }
    if (dom.definitionFileInlineStatus) {
      var rec = activeFileRecord();
      var status = describeRecordStatus(rec);
      dom.definitionFileInlineStatus.className = 'pill pill--xs pill--' + status.tone;
      dom.definitionFileInlineStatus.textContent = status.label;
    }
  }

  function renderActiveDefinitionsUI() {
    if (state.source !== 'excel') return;
    if (!state.definitions || !state.definitions.applied) {
      if (dom.accountCard) dom.accountCard.hidden = true;
      if (dom.definitionGroups) dom.definitionGroups.innerHTML = '';
      if (dom.definitionEmpty) dom.definitionEmpty.hidden = true;
      if (dom.definitionPager) dom.definitionPager.hidden = true;
      if (dom.definitionErrors) { dom.definitionErrors.hidden = true; dom.definitionErrors.innerHTML = ''; }
      updateDefinitionTotals();
      if (dom.accountLiveBody) dom.accountLiveBody.innerHTML = '';
      if (dom.accountLiveDialog && dom.accountLiveDialog.open) dom.accountLiveDialog.close();
      if (dom.accountReportDialog && dom.accountReportDialog.open) dom.accountReportDialog.close();
      if (dom.bulkSetSlots) dom.bulkSetSlots.innerHTML = '';
      if (dom.bulkConfirmDialog && dom.bulkConfirmDialog.open) dom.bulkConfirmDialog.close();
      if (dom.bulkSetDialog && dom.bulkSetDialog.open) dom.bulkSetDialog.close();
      closeAccountPicker();
      updateBulkSummary();
      updateApplyState();
      return;
    }
    if (dom.accountCard) dom.accountCard.hidden = false;
    if (dom.accountFeedback) { dom.accountFeedback.hidden = true; dom.accountFeedback.textContent = ''; }
    refreshAccountCatalogUI();
    renderDefinitionGroups();
    renderBulkSet();
    updateDefinitionsUI();
    updateApplyState();
  }

  function renderActivePreviewFromRecord() {
    clearTimeout(state.previewTimer);
    if (state.source !== 'excel') return;
    var rec = activeFileRecord();
    state.previewXmlReqId++;
    state.previewXmlJvs = [];
    state.previewXmlHeader = '';
    state.previewXmlFooter = '';
    state.previewXmlLoaded = 0;
    state.previewXmlLoading = false;
    state.previewXmlTotal = rec && rec.summary ? (rec.summary.validJvs || 0) : 0;
    state.previewRowsReqId++;
    state.previewRows = rec && rec.summary ? (rec.previewRows || []).slice() : [];
    state.previewTotal = rec && rec.summary ? (rec.summary.previewTotal || rec.summary.totalRows || state.previewRows.length) : 0;
    state.previewLoaded = state.previewRows.length;
    state.previewLoading = false;
    if (!rec || !rec.summary) {
      hidePreviewCard();
      resetPreviewIdle();
      return;
    }
    resetPreviewXml();
    state.previewXmlTotal = rec.summary.validJvs || 0;
    renderPreviewData();
    showPreviewCard();
    renderXmlPreview();
    updateXmlPager();
    updatePreviewNote();
    requestPreviewXml(false);
  }

  function loadActiveRecordContext(opts) {
    opts = opts || {};
    if (state.source !== 'excel') return;
    var rec = activeFileRecord();
    if (!rec) {
      state.definitions = makeEmptyDefinitions();
      state.stagedFile = null;
      state.meta = null;
      state.activeFileId = null;
    } else {
      state.activeFileId = rec.id;
      state.definitions = rec.definitions || (rec.definitions = makeEmptyDefinitions());
      rec.definitions = state.definitions;
      state.meta = rec.meta || null;
      state.stagedFile = rec.meta ? { meta: rec.meta, rowCount: rec.rowCount || 0, skippedRows: rec.skippedRows || 0 } : null;
    }
    rebuildAggregateFromFiles();
    renderActiveDefinitionsUI();
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
    renderActivePreviewFromRecord();
    if (state.summary) renderSummary(false);
    else {
      resetSummaryUI();
      hidePreviewCard();
      resetPreviewIdle();
    }
    resetValidationPanel();
    updatePhaseFromState();
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
  }

  function switchActiveFile(id) {
    if ((state.busy && state.phase === 'validating') || state.applyingData) return;
    if (!id || id === state.activeFileId) return;
    var rec = findFileRecord(id);
    if (!rec) return;
    if (state.source !== 'excel') {
      setSource('excel');
      var target = findFileRecord(id);
      if (!target) return;
      state.activeFileId = target.id;
    } else {
      persistActiveFileRecord();
      state.activeFileId = rec.id;
    }
    clearResult();
    if (state.phase === 'done') state.phase = 'ready';
    loadActiveRecordContext();
    addLog('FILE', 'File aktif diubah ke "' + describeRecordMeta(rec) + '".', 'info', { quiet: true });
  }

  function updateSourceStatus() {
    var pill = dom.sourceStatusPill;
    var text = dom.sourceStatusText;
    if (!pill || !text) return;
    var s = state.summary;
    var multiPrefix = '';
    if (state.source === 'excel' && state.files.length > 1) {
      multiPrefix = Core.formatInteger(state.files.length) + ' file · ';
    }
    if (s) {
      if (s.errorCount === 0) {
        pill.className = 'pill pill--ok';
        pill.textContent = 'Valid';
        text.textContent = multiPrefix + Core.formatInteger(s.validJvs) + ' JV valid · siap diekspor.';
      } else if (s.validJvs > 0) {
        pill.className = 'pill pill--warn';
        pill.textContent = Core.formatInteger(s.errorCount) + ' error';
        text.textContent = multiPrefix + Core.formatInteger(s.validJvs) + ' JV valid · ' + Core.formatInteger(s.invalidJvs) + ' JV bermasalah.';
      } else {
        pill.className = 'pill pill--danger';
        pill.textContent = 'Tidak valid';
        text.textContent = multiPrefix + Core.formatInteger(s.errorCount) + ' error · tidak ada JV valid.';
      }
      return;
    }
    var rec = state.source === 'excel' ? activeFileRecord() : null;
    var hasData = state.source === 'direct' ? hasDirectData() : !!(rec && rec.parseState === 'ready');
    if (state.definitions.applied) {
      var stats = getDefinitionStats();
      if (stats.complete && stats.unbalancedCount === 0 && !stats.errors.length) {
        pill.className = 'pill pill--ok';
        pill.textContent = 'Definisi lengkap';
        text.textContent = multiPrefix + Core.formatInteger(stats.assigned) + ' / ' + Core.formatInteger(stats.total) + ' baris memiliki Nama Akun. Tekan Verifikasi Data.';
      } else if (stats.complete) {
        pill.className = 'pill pill--warn';
        pill.textContent = 'Perlu pemeriksaan';
        text.textContent = 'Nama Akun lengkap, tetapi ada ' + Core.formatInteger(stats.unbalancedCount) + ' transaksi belum seimbang/error data.';
      } else if (stats.invalid > 0) {
        pill.className = 'pill pill--danger';
        pill.textContent = 'Nama Akun tidak valid';
        text.textContent = Core.formatInteger(stats.invalid) + ' entri tidak ditemukan. Perbaiki sel yang ditandai sebelum verifikasi.';
      } else {
        pill.className = 'pill pill--warn';
        pill.textContent = 'Lengkapi Nama Akun';
        text.textContent = multiPrefix + Core.formatInteger(stats.missing) + ' baris belum memiliki Nama Akun.';
      }
      return;
    }
    if (rec && rec.parseState === 'error') {
      pill.className = 'pill pill--danger';
      pill.textContent = 'File gagal diproses';
      text.textContent = rec.parseError || 'Hapus file bermasalah atau unggah ulang file template yang benar.';
      return;
    }
    if (hasData) {
      var count = state.source === 'direct' ? countDirectRows() : (rec.rowCount || 0);
      pill.className = 'pill pill--teal';
      pill.textContent = 'Belum didefinisikan';
      text.textContent = multiPrefix + Core.formatInteger(count) + ' baris siap. Tekan Pakai Data lalu lengkapi Definisi Nama & Nomor Akun.';
      return;
    }
    pill.className = 'pill pill--muted';
    pill.textContent = state.files.length ? 'Menunggu file' : 'Belum ada data';
    text.textContent = 'Unggah file Excel template atau isi input langsung.';
  }

  function updateValidateState() {
    updateApplyState();
    if (!dom.validateBtn) return;
    var busy = state.busy || state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating' || !!state.applyingData;
    var ready = false;
    var reason = '';
    if (state.source === 'direct') {
      var hasDirect = hasDirectData();
      var defsAppliedD = state.definitions.applied;
      var defsCompleteD = defsAppliedD && definitionsComplete();
      ready = hasDirect && defsAppliedD && defsCompleteD;
      if (!ready) reason = !hasDirect
        ? 'Unggah file Excel atau isi input langsung terlebih dahulu.'
        : (!defsAppliedD ? 'Tekan Pakai Data untuk menampilkan Definisi Nama & Nomor Akun.' : 'Lengkapi Nama Akun untuk semua transaksi sebelum verifikasi.');
    } else if (!state.files.length) {
      reason = 'Unggah file Excel template terlebih dahulu.';
    } else {
      var parsing = state.files.some(function (r) { return r.parseState === 'queued' || r.parseState === 'parsing'; });
      var failed = state.files.filter(function (r) { return r.parseState === 'error'; })[0];
      var notApplied = state.files.filter(function (r) { return !r.definitions || !r.definitions.applied; })[0];
      var incomplete = state.files.filter(function (r) { return r.definitions && r.definitions.applied && !definitionsComplete(r.definitions); })[0];
      if (parsing) reason = 'Selesaikan pembacaan seluruh file terlebih dahulu.';
      else if (failed) reason = 'File "' + ((failed.meta && failed.meta.name) || '') + '" gagal diproses. Hapus file tersebut atau unggah ulang file yang benar.';
      else if (notApplied) reason = 'Tekan Pakai Data untuk file "' + ((notApplied.meta && notApplied.meta.name) || '') + '" terlebih dahulu.';
      else if (incomplete) reason = 'Lengkapi Nama Akun untuk semua transaksi pada file "' + ((incomplete.meta && incomplete.meta.name) || '') + '" sebelum verifikasi.';
      else ready = true;
    }
    dom.validateBtn.disabled = busy || !ready;
    dom.validateBtn.setAttribute('aria-busy', state.phase === 'validating' ? 'true' : 'false');
    if (!ready && !busy) dom.validateBtn.title = reason;
    else dom.validateBtn.removeAttribute('title');
    var label = dom.validateBtn.querySelector('span');
    if (label) {
      label.textContent = state.phase === 'validating'
        ? (state.validationTotal > 1 ? 'Memverifikasi ' + Math.min(state.validationDone + 1, state.validationTotal) + '/' + state.validationTotal + '…' : 'Memverifikasi…')
        : 'Verifikasi Data';
    }
    updateSourceStatus();
  }

  function setSource(source, silent) {
    var next = source === 'direct' ? 'direct' : 'excel';
    if (state.busy && !silent) return;
    var changed = state.source !== next;
    var previous = state.source;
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
    if (changed && !silent) {
      closeAccountPicker();
      if (dom.bulkSetDialog && dom.bulkSetDialog.open) dom.bulkSetDialog.close();
      if (dom.bulkConfirmDialog && dom.bulkConfirmDialog.open) dom.bulkConfirmDialog.close();
      if (previous === 'excel' && next === 'direct') {
        persistActiveFileRecord();
        clearResult();
        state.definitions = makeEmptyDefinitions();
        clearDefinitionState();
        state.stagedFile = null;
        state.meta = null;
        resetSummaryState();
        resetValidationPanel();
        clearDirectMarks();
        updatePhaseFromState();
        updatePlan();
        updateGenerateState();
        updateStepper();
        updateValidateState();
        renderFileList();
      } else if (previous === 'direct' && next === 'excel') {
        clearDirectMarks();
        clearResult();
        state.definitions = makeEmptyDefinitions();
        clearDefinitionState();
        resetSummaryState();
        resetValidationPanel();
        loadActiveRecordContext();
      }
    }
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
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
  }

  function showFileReady() {
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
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
    renderFileList();
    renderFileSelectors();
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
      dom.identityCode, dom.identityName, dom.manualConfigOpenBtn, dom.manualConfigSaveBtn, dom.manualConfigCancelBtn,
      dom.xmlImportBtn, dom.sourceExcelTab, dom.sourceDirectTab,
      dom.accountSourceSelect, dom.accountUploadBtn, dom.accountBalanceBtn, dom.downloadAccountReportBtn,
      dom.bulkSetOpenBtn, dom.bulkDebitInput, dom.bulkCreditInput, dom.bulkDebitDec, dom.bulkDebitInc,
      dom.bulkCreditDec, dom.bulkCreditInc];
    controls.forEach(function (el) { if (el && el !== dom.applyDataBtn) el.disabled = busy; });
    if (dom.definitionPrevBtn) dom.definitionPrevBtn.disabled = busy || (Number(state.definitions.page) || 1) <= 1;
    if (dom.definitionNextBtn) dom.definitionNextBtn.disabled = busy || (Number(state.definitions.page) || 1) >= definitionPageCount();
    var directInputs = dom.directTableBody ? dom.directTableBody.querySelectorAll('input, button') : [];
    for (var i = 0; i < directInputs.length; i++) directInputs[i].disabled = busy;
    var defInputs = document.querySelectorAll('#accountCard .def-name-input, #bulkSetDialog .bulk-account-input');
    for (var di = 0; di < defInputs.length; di++) defInputs[di].disabled = busy;
    if (busy) {
      if (dom.accountSourceSelect) dom.accountSourceSelect.disabled = true;
      if (dom.bulkApplyBtn) dom.bulkApplyBtn.disabled = true;
    } else {
      updateBulkSummary();
      updateDefinitionPagerButtons();
    }
    dom.dropzone.classList.toggle('is-disabled', busy);
    dom.dropzone.setAttribute('aria-disabled', busy ? 'true' : 'false');
    dom.dropzone.tabIndex = busy ? -1 : 0;
    if (dom.xmlImportPanel) {
      dom.xmlImportPanel.setAttribute('aria-disabled', busy ? 'true' : 'false');
      dom.xmlImportPanel.tabIndex = busy ? -1 : 0;
    }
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

  function activeSampleState() {
    if (state.source === 'direct') {
      return { sample: !!state.directIsSample, edited: !!state.directSampleEdited };
    }
    return { sample: !!state.excelIsSample, edited: !!state.excelSampleEdited };
  }

  function isActiveSampleUnedited() {
    var sample = activeSampleState();
    return sample.sample && !sample.edited;
  }

  function markDirectSampleEditedIfNeeded() {
    if (state.directIsSample && !state.directSampleEdited) state.directSampleEdited = true;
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
    markDirectSampleEditedIfNeeded();
    input.classList.remove('is-invalid');
    input.removeAttribute('aria-invalid');
    input.removeAttribute('title');
    clearDefinitionState();
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    updateDirectFoot();
    updateValidateState();
    scheduleHistorySnapshot('input', 'Input langsung diubah');
  }

  function handleDirectClick(event) {
    var btn = event.target.closest ? event.target.closest('button[data-action="remove-direct-row"]') : null;
    if (!btn) return;
    var tr = btn.closest('tr[data-row-index]');
    if (!tr) return;
    var idx = Number(tr.getAttribute('data-row-index'));
    markDirectSampleEditedIfNeeded();
    state.directRows.splice(idx, 1);
    if (!state.directRows.length) state.directRows.push(emptyDirectRow());
    clearDefinitionState();
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
    scheduleHistorySnapshot('input', 'Baris input langsung dihapus');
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
    var startVisibleIdx = 0;
    for (var vf = 0; vf < DIRECT_VISIBLE_FIELDS.length; vf++) {
      if (DIRECT_VISIBLE_FIELDS[vf].col === startCol) { startVisibleIdx = vf; break; }
    }
    var previousCount = state.directRows.length;
    for (var r = 0; r < lines.length; r++) {
      var cells = lines[r].split('\t');
      var targetRow = startRow + r;
      while (state.directRows.length <= targetRow) state.directRows.push(emptyDirectRow());
      for (var c = 0; c < cells.length; c++) {
        var visIdx = startVisibleIdx + c;
        if (visIdx >= DIRECT_VISIBLE_FIELDS.length) break;
        var targetCol = DIRECT_VISIBLE_FIELDS[visIdx].col;
        state.directRows[targetRow][targetCol] = cells[c];
      }
    }
    // Grow the table incrementally and sync only touched rows instead of rebuilding every row.
    if (dom.directTableBody) {
      for (var newIdx = previousCount; newIdx < state.directRows.length; newIdx++) {
        appendDirectRowElement(newIdx);
      }
      var rowEls = dom.directTableBody.children;
      var firstTouched = Math.min(startRow, state.directRows.length);
      var lastTouched = Math.min(startRow + lines.length, state.directRows.length);
      for (var rr = firstTouched; rr < lastTouched; rr++) {
        var trEl = rowEls[rr];
        if (!trEl) continue;
        var inputs = trEl.querySelectorAll('input[data-col]');
        for (var ii = 0; ii < inputs.length; ii++) {
          var colIdx = Number(inputs[ii].getAttribute('data-col'));
          var nextVal = state.directRows[rr][colIdx] == null ? '' : String(state.directRows[rr][colIdx]);
          if (inputs[ii].value !== nextVal) inputs[ii].value = nextVal;
          inputs[ii].classList.remove('is-invalid');
          inputs[ii].removeAttribute('aria-invalid');
          inputs[ii].removeAttribute('title');
        }
      }
    }
    markDirectSampleEditedIfNeeded();
    clearDefinitionState();
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    updateDirectFoot();
    updateValidateState();
    scheduleHistorySnapshot('input', 'Data ditempel ke Input Langsung');
    showToast('Data ditempel ke tabel input langsung.');
  }

  function addDirectRow() {
    if (state.busy) return;
    markDirectSampleEditedIfNeeded();
    var index = state.directRows.length;
    state.directRows.push(emptyDirectRow());
    clearDefinitionState();
    var rowEl = appendDirectRowElement(index);
    updateDirectFoot();
    updateValidateState();
    scheduleHistorySnapshot('input', 'Baris input langsung ditambah');
    if (rowEl) {
      var firstInput = rowEl.querySelector('input');
      if (firstInput) firstInput.focus();
    }
  }

  function fillDirectSample() {
    if (state.busy) return;
    state.directIsSample = true;
    state.directSampleEdited = false;
    state.directRows = DEMO_ROWS.map(function (row) { return row.slice(); });
    clearDefinitionState();
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
    scheduleHistorySnapshot('input', 'Contoh data diisi ke Input Langsung');
    addLog('DEMO', 'Contoh data diisi ke input langsung (7 JV / 15 baris). Tekan "Pakai Data" lalu lengkapi Nama Akun.', 'info', { quiet: true });
    showToast('Contoh data diisi. Tekan Pakai Data.');
  }

  function clearDirectInput() {
    if (state.busy) return;
    state.directRows = [emptyDirectRow(), emptyDirectRow(), emptyDirectRow()];
    markDirectSampleEditedIfNeeded();
    clearDefinitionState();
    if (state.summary && state.source === 'direct') invalidateValidatedForEdit();
    renderDirectTable();
    scheduleHistorySnapshot('input', 'Input langsung dikosongkan');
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
    var sent = postToWorker({ type: 'previewRows', reqId: reqId, fileId: currentFileKey(), offset: state.previewLoaded, limit: limit });
    if (!sent) {
      state.previewLoading = false;
      updatePreviewPager();
      updatePreviewNote();
    }
  }

  function handlePreviewRows(msg) {
    if (msg.reqId !== state.previewRowsReqId || !state.previewLoading) return;
    if (msg.fileId !== undefined && msg.fileId !== null && String(msg.fileId) !== String(currentFileKey())) return;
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
      fileId: currentFileKey(),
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
    if (msg.fileId !== undefined && msg.fileId !== null && String(msg.fileId) !== String(currentFileKey())) return;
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
    state.generatedXmlExcerpt = '';
    state.generatedXmlTruncated = false;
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

  function clearRecordValidation(rec) {
    if (!rec) return;
    rec.summary = null;
    rec.errors = [];
    rec.previewRows = [];
  }

  function invalidateValidatedForFile(rec) {
    if (!rec) return;
    clearTimeout(state.previewTimer);
    clearRecordValidation(rec);
    clearResult();
    rebuildAggregateFromFiles();
    if (state.source === 'excel') {
      var active = activeFileRecord();
      if (active) {
        state.definitions = active.definitions || (active.definitions = makeEmptyDefinitions());
        state.meta = active.meta || null;
        state.stagedFile = active.meta ? { meta: active.meta, rowCount: active.rowCount || 0, skippedRows: active.skippedRows || 0 } : null;
      }
      renderActiveFileCard();
      renderFileList();
      renderFileSelectors();
      renderActivePreviewFromRecord();
      resetValidationPanel();
    }
    if (state.summary) {
      renderSummary(false);
    } else {
      resetSummaryUI();
      hidePreviewCard();
      resetPreviewIdle();
    }
    updatePhaseFromState();
    updatePlan();
    updateGenerateState();
    updateMaxJvRecommendation();
    updateStepper();
    updateValidateState();
  }

  function invalidateValidatedForEdit() {
    if (state.source === 'excel') {
      var activeRec = activeFileRecord();
      if (!activeRec) return;
      persistActiveFileRecord();
      if (activeRec.summary) {
        invalidateValidatedForFile(activeRec);
        return;
      }
      clearResult();
      updatePhaseFromState();
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      return;
    }
    if (!state.summary) return;
    clearTimeout(state.previewTimer);
    clearResult();
    resetSummaryState();
    resetValidationPanel();
    if (state.phase === 'ready' || state.phase === 'done') {
      state.phase = hasDirectData() ? 'staged' : 'idle';
    }
    clearDirectMarks();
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
    state.files = [];
    state.activeFileId = null;
    state.parseQueue = [];
    state.parsingFileId = null;
    state.validationQueue = [];
    state.validationTotal = 0;
    state.validationDone = 0;
    state.validationCurrentId = null;
    state.validationResults = {};
    state.exportMode = 'separate';
    state.bulkScopeMode = 'specific';
    state.bulkScopeSpecificId = null;
    state.bulkScopeSelected = {};
    state.bulkScopeOpen = false;
    clearDefinitionState();
    if (dom.accountFeedback) { dom.accountFeedback.hidden = true; dom.accountFeedback.textContent = ''; }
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

  function canAddFiles() {
    return state.phase !== 'validating' && state.phase !== 'generating' && !state.applyingData && !state.busy;
  }

  function pruneUploadOverLimit() {
    var removed = [];
    var total = totalUploadBytes();
    while (total > state.uploadMaxBytes && state.files.length > 1) {
      var victim = null;
      for (var i = 0; i < state.files.length; i++) {
        var candidate = state.files[i];
        if (candidate.id === state.parsingFileId) continue;
        victim = candidate;
        break;
      }
      if (!victim) break;
      total -= Number(victim.meta && victim.meta.size) || 0;
      removed.push(victim);
      removeFileRecord(victim, { quiet: true, fromPrune: true });
    }
    if (removed.length) {
      addLog('UNGGAH', 'Batas total 100 MB terlampaui. ' + removed.length + ' file tertua dipangkas otomatis: ' +
        removed.map(function (r) { return '"' + ((r.meta && r.meta.name) || 'File') + '"'; }).join(', ') + '.', 'warn');
    }
    return removed;
  }

  function removeFileRecord(rec, opts) {
    opts = opts || {};
    if (!rec) return false;
    var idx = state.files.indexOf(rec);
    if (idx < 0) return false;
    var wasActive = state.activeFileId === rec.id;
    state.files.splice(idx, 1);
    for (var qi = state.parseQueue.length - 1; qi >= 0; qi--) {
      if (state.parseQueue[qi] === rec.id) state.parseQueue.splice(qi, 1);
    }
    if (state.validationQueue && state.validationQueue.length) {
      state.validationQueue = state.validationQueue.filter(function (id) { return id !== rec.id; });
    }
    delete state.bulkScopeSelected[rec.id];
    if (state.bulkScopeSpecificId === rec.id) state.bulkScopeSpecificId = null;
    if (state.parsingFileId === rec.id) state.parsingFileId = null;
    try { postToWorker({ type: 'removeFile', fileId: rec.id }); } catch (error) { /* ignore */ }
    clearResult();
    rebuildAggregateFromFiles();
    if (state.source === 'excel') {
      if (wasActive) {
        if (state.files.length) {
          state.activeFileId = state.files[Math.min(idx, state.files.length - 1)].id;
          loadActiveRecordContext();
        } else {
          state.activeFileId = null;
          state.definitions = makeEmptyDefinitions();
          state.meta = null;
          state.stagedFile = null;
          renderActiveDefinitionsUI();
          renderActivePreviewFromRecord();
          resetSummaryUI();
          resetValidationPanel();
          showUploadIdle();
          updatePhaseFromState();
          updatePlan();
          updateGenerateState();
          updateStepper();
          updateValidateState();
        }
      } else {
        renderFileList();
        renderFileSelectors();
        renderActiveFileCard();
        if (state.summary) renderSummary(false);
        else resetSummaryUI();
        updatePhaseFromState();
        updatePlan();
        updateGenerateState();
        updateStepper();
        updateValidateState();
      }
    }
    if (!opts.quiet) {
      addLog('FILE', 'File "' + ((rec.meta && rec.meta.name) || 'File') + '" dihapus dari sesi kerja.', 'info', { quiet: true });
    }
    return true;
  }

  function removeFile() {
    if (state.busy) return;
    if (state.source !== 'excel') return;
    var rec = activeFileRecord();
    if (!rec) return;
    var wasUneditedSample = state.excelIsSample && !state.excelSampleEdited;
    var name = (rec.meta && rec.meta.name) || 'File';
    removeFileRecord(rec, { quiet: false });
    state.excelIsSample = false;
    state.excelSampleEdited = false;
    if (!wasUneditedSample) scheduleHistorySnapshot('source', 'Sumber data dihapus dari sesi');
    if (state.files.length) {
      showToast('File "' + name + '" dihapus. ' + state.files.length + ' file tersisa di sesi.');
    } else {
      showToast('File dihapus. Sesi siap untuk data baru.');
    }
  }

  function processParseQueue() {
    if (state.parsingFileId) return;
    var next = null;
    while (state.parseQueue.length) {
      var nextId = state.parseQueue.shift();
      var candidate = findFileRecord(nextId);
      if (candidate && candidate.parseState === 'queued') { next = candidate; break; }
    }
    if (!next) {
      state.parsingFileId = null;
      if (state.source === 'excel' && state.files.length) {
        state.phase = state.summary ? 'ready' : 'staged';
        setBusy(false);
        loadActiveRecordContext();
        scheduleHistorySnapshot('source', 'Sumber data dimuat');
        showToast(state.files.length > 1
          ? Core.formatInteger(state.files.length) + ' file siap di sesi. Pilih file aktif lalu tekan Pakai Data.'
          : 'File diterima. Tekan Pakai Data untuk menampilkan definisi Nama Akun.');
        announce(state.files.length > 1
          ? Core.formatInteger(state.files.length) + ' file siap didefinisikan.'
          : 'File diterima. Tekan tombol Pakai Data untuk menampilkan Definisi Nama dan Nomor Akun.');
      } else {
        state.phase = 'idle';
        setBusy(false);
        showUploadIdle();
        updatePlan();
        updateGenerateState();
        updateStepper();
        updateValidateState();
      }
      return;
    }
    next.parseState = 'parsing';
    state.parsingFileId = next.id;
    state.phase = 'parsing';
    setBusy(true);
    addLog('SESI', 'Mulai membaca file template "' + ((next.meta && next.meta.name) || 'File') + '".', 'info');
    resetProgress(0, 'Membaca file…', 'busy');
    renderFileList();
    renderFileSelectors();
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    if (state.activeFileId === next.id) renderActiveFileCard();
    var sent = postToWorker({ type: 'parseFile', fileId: next.id, file: next._file });
    if (!sent) handleParseError({ fileId: next.id, message: 'Worker tidak tersedia.' });
  }

  function handleFiles(fileList) {
    if (!canAddFiles()) return;
    var incoming = [];
    var rejected = [];
    if (fileList) {
      for (var i = 0; i < fileList.length; i++) {
        if (!fileList[i]) continue;
        if ((Number(fileList[i].size) || 0) > state.uploadMaxBytes) rejected.push(fileList[i]);
        else incoming.push(fileList[i]);
      }
    }
    if (rejected.length) {
      var rejection = 'File melebihi batas total unggahan 100 MB dan dilewati: ' +
        rejected.map(function (f) { return '"' + (f.name || 'File') + '" (' + formatBytes(Number(f.size) || 0) + ')'; }).join(', ') + '.';
      addLog('UNGGAH', rejection, 'warn');
      showToast(rejection);
    }
    if (!incoming.length) {
      dom.fileInput.value = '';
      return;
    }
    persistActiveFileRecord();
    clearTimeout(state.previewTimer);
    clearResult();
    resetValidationPanel();
    state.excelIsSample = false;
    state.excelSampleEdited = false;
    var newRecords = [];
    for (var n = 0; n < incoming.length; n++) {
      var file = incoming[n];
      var rec = makeFileRecord({
        name: file.name || 'File',
        size: Number(file.size) || 0,
        type: 'excel',
        sheetName: 'JURNAL'
      });
      rec._file = file;
      state.files.push(rec);
      state.parseQueue.push(rec.id);
      newRecords.push(rec);
    }
    addLog('UNGGAH', 'Menambahkan ' + Core.formatInteger(incoming.length) + ' file: ' +
      incoming.map(function (f) { return '"' + (f.name || 'File') + '"'; }).join(', ') + '.', 'info');
    pruneUploadOverLimit();
    if (!newRecords.length || state.files.indexOf(newRecords[0]) < 0) {
      state.activeFileId = state.files.length ? state.files[state.files.length - 1].id : null;
    } else {
      state.activeFileId = newRecords[0].id;
    }
    var active = activeFileRecord();
    if (active) {
      state.definitions = active.definitions || (active.definitions = makeEmptyDefinitions());
      state.meta = active.meta || null;
      state.stagedFile = active.meta ? { meta: active.meta, rowCount: active.rowCount || 0, skippedRows: active.skippedRows || 0 } : null;
    }
    dom.fileInput.value = '';
    rebuildAggregateFromFiles();
    renderActiveDefinitionsUI();
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
    renderActivePreviewFromRecord();
    if (state.files.some(function (r) { return r.parseState === 'queued' || r.parseState === 'parsing'; })) state.phase = 'parsing';
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    processParseQueue();
  }

  function loadDemo() {
    if (!canAddFiles()) return;
    persistActiveFileRecord();
    clearTimeout(state.previewTimer);
    clearResult();
    resetValidationPanel();
    state.excelIsSample = true;
    state.excelSampleEdited = false;
    var rec = makeFileRecord({
      name: 'Contoh data AkuratXML',
      size: 0,
      type: 'demo',
      sheetName: 'Contoh'
    });
    rec.parseState = 'parsing';
    state.files.push(rec);
    state.activeFileId = rec.id;
    state.parsingFileId = rec.id;
    state.definitions = rec.definitions;
    state.meta = rec.meta;
    state.stagedFile = { meta: rec.meta, rowCount: 0, skippedRows: 0 };
    state.phase = 'parsing';
    rebuildAggregateFromFiles();
    renderActiveDefinitionsUI();
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
    renderActivePreviewFromRecord();
    setBusy(true);
    addLog('SESI', 'Memuat data contoh jurnal (7 JV / 15 baris akun).', 'info');
    resetProgress(0, 'Menyiapkan data contoh…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    var sent = postToWorker({ type: 'loadDemo', fileId: rec.id });
    if (!sent) handleParseError({ fileId: rec.id, message: 'Worker tidak tersedia.' });
  }

  function handleStaged(msg) {
    var rec = findFileRecord(msg.fileId) || (state.parsingFileId ? findFileRecord(state.parsingFileId) : null);
    if (!rec) return;
    delete rec._file;
    rec.meta = msg.meta || rec.meta;
    rec.rowCount = msg.rowCount || 0;
    rec.skippedRows = msg.skippedRows || 0;
    rec.parseState = 'ready';
    rec.parseError = '';
    rec.debug = null;
    if (state.parsingFileId === rec.id) state.parsingFileId = null;
    if (!state.activeFileId || !findFileRecord(state.activeFileId)) state.activeFileId = rec.id;
    if (state.activeFileId === rec.id) {
      state.meta = rec.meta;
      state.stagedFile = { meta: rec.meta, rowCount: rec.rowCount, skippedRows: rec.skippedRows };
    }
    state.phase = state.parseQueue.length ? 'parsing' : 'staged';
    addLog('BACA', 'File "' + ((rec.meta && rec.meta.name) || 'File') + '" siap: ' +
      Core.formatInteger(rec.rowCount) + ' baris' + (rec.skippedRows ? ' · ' + Core.formatInteger(rec.skippedRows) + ' baris kosong dilewati' : '') + '.',
      'ok', { quiet: true });
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    if (state.parseQueue.length) processParseQueue();
    else processParseQueue();
  }

  function handleParseError(msg) {
    var rec = findFileRecord(msg.fileId) || (state.parsingFileId ? findFileRecord(state.parsingFileId) : null);
    if (!rec) {
      applyParseFailure(msg.message || 'File gagal diproses.', msg.debug || null);
      return;
    }
    delete rec._file;
    rec.parseState = 'error';
    rec.parseError = msg.message || 'File gagal diproses.';
    rec.debug = msg.debug || null;
    rec.rowCount = 0;
    rec.skippedRows = 0;
    if (state.parsingFileId === rec.id) state.parsingFileId = null;
    addLog('ERROR', '"' + ((rec.meta && rec.meta.name) || 'File') + '": ' + rec.parseError, 'error');
    setProgress(state.lastPercent, 'Gagal memproses file', 'error');
    if (state.parseQueue.length) {
      renderActiveFileCard();
      renderFileList();
      renderFileSelectors();
      updateValidateState();
      processParseQueue();
    } else {
      state.phase = state.files.length ? 'staged' : 'idle';
      setBusy(false);
      if (state.activeFileId === rec.id) {
        renderActiveFileCard();
      } else {
        renderFileList();
        renderFileSelectors();
      }
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      showToast('File "' + ((rec.meta && rec.meta.name) || 'File') + '" gagal diproses. Periksa daftar file.');
    }
  }

  function handleParseQueueFailure(message) {
    var error = message || 'Terjadi kesalahan pada worker.';
    for (var i = 0; i < state.files.length; i++) {
      var rec = state.files[i];
      if (rec.parseState === 'parsing' || rec.parseState === 'queued') {
        delete rec._file;
        rec.parseState = 'error';
        rec.parseError = error;
        rec.debug = null;
      }
    }
    state.parseQueue = [];
    state.parsingFileId = null;
    state.phase = state.files.length ? 'staged' : 'idle';
    setBusy(false);
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
    addLog('ERROR', error, 'error');
    setProgress(state.lastPercent, 'Gagal memproses file', 'error');
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    showToast('File gagal diproses. Periksa pesan error.');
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
    if (state.source === 'direct') {
      if (!state.definitions.applied) {
        showToast('Tekan Pakai Data terlebih dahulu untuk menampilkan Definisi Nama & Nomor Akun.');
        if (dom.applyDataBtn) dom.applyDataBtn.focus();
        return;
      }
      if (!definitionsComplete()) {
        showToast('Lengkapi Nama Akun untuk seluruh transaksi sebelum verifikasi.');
        if (dom.accountCard) {
          var topErr = dom.accountCard.getBoundingClientRect().top + window.scrollY - sectionOffset();
          window.scrollTo({ top: Math.max(0, topErr), behavior: 'smooth' });
        }
        return;
      }
      syncAssignmentsToTargets();
      resetSummaryState();
      showValidationPanel();
      state.phase = 'validating';
      state.validationQueue = [];
      state.validationTotal = 1;
      state.validationDone = 0;
      state.validationCurrentId = '__direct__';
      setBusy(true);
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      var rows = state.directRows.map(function (row) { return row.slice(); });
      var rowNumbers = [];
      for (var i = 0; i < rows.length; i++) rowNumbers.push(i + 1);
      addLog('VERIFIKASI', 'Memverifikasi ' + Core.formatInteger(countDirectRows()) + ' baris input langsung...', 'info');
      var sent = postToWorker({
        type: 'validateDirect',
        runId: runId,
        fileId: '__direct__',
        rows: rows,
        rowNumbers: rowNumbers,
        accounts: activeAccounts().map(function (acc) { return { no: acc.no, name: acc.name }; }),
        meta: { name: 'Input langsung', type: 'direct', size: 0, sheetName: '' }
      });
      if (!sent) handleValidationError({ runId: runId, message: 'Worker tidak tersedia.' });
      return;
    }
    if (!state.files.length) {
      showToast('Unggah file Excel template terlebih dahulu.');
      return;
    }
    var parsing = state.files.some(function (r) { return r.parseState === 'queued' || r.parseState === 'parsing'; });
    if (parsing) {
      showToast('Selesaikan pembacaan seluruh file terlebih dahulu.');
      return;
    }
    var failed = state.files.filter(function (r) { return r.parseState === 'error'; })[0];
    if (failed) {
      showToast('File "' + ((failed.meta && failed.meta.name) || '') + '" gagal diproses. Hapus file tersebut terlebih dahulu.');
      return;
    }
    var notApplied = state.files.filter(function (r) { return !r.definitions || !r.definitions.applied; })[0];
    if (notApplied) {
      showToast('Tekan Pakai Data untuk file "' + ((notApplied.meta && notApplied.meta.name) || '') + '" terlebih dahulu.');
      if (notApplied.id !== state.activeFileId) switchActiveFile(notApplied.id);
      if (dom.applyDataBtn) dom.applyDataBtn.focus();
      return;
    }
    var incomplete = state.files.filter(function (r) { return !definitionsComplete(r.definitions); })[0];
    if (incomplete) {
      showToast('Lengkapi Nama Akun untuk semua transaksi pada file "' + ((incomplete.meta && incomplete.meta.name) || '') + '" sebelum verifikasi.');
      if (incomplete.id !== state.activeFileId) switchActiveFile(incomplete.id);
      if (dom.accountCard) {
        var topIncomplete = dom.accountCard.getBoundingClientRect().top + window.scrollY - sectionOffset();
        window.scrollTo({ top: Math.max(0, topIncomplete), behavior: 'smooth' });
      }
      return;
    }
    persistActiveFileRecord();
    state.files.forEach(function (r) {
      syncAssignmentsToTargetsFor(r.definitions, r);
      clearRecordValidation(r);
    });
    rebuildAggregateFromFiles();
    state.previewRows = [];
    state.previewTotal = 0;
    state.previewLoaded = 0;
    state.previewLoading = false;
    state.previewRowsReqId++;
    resetSummaryUI();
    resetPreviewIdle();
    hidePreviewCard();
    showValidationPanel();
    state.phase = 'validating';
    state.validationQueue = state.files.map(function (r) { return r.id; });
    state.validationTotal = state.files.length;
    state.validationDone = 0;
    state.validationCurrentId = null;
    state.validationResults = {};
    setBusy(true);
    updatePlan();
    updateGenerateState();
    updateStepper();
    updateValidateState();
    addLog('VERIFIKASI', 'Memverifikasi ' + Core.formatInteger(state.files.length) + ' file (' +
      Core.formatInteger(state.files.length) + ' sumber terpisah)...', 'info');
    runNextFileValidation();
  }

  function runNextFileValidation() {
    if (!state.validationQueue.length) {
      finishMultiValidation();
      return;
    }
    var nextId = state.validationQueue.shift();
    var rec = findFileRecord(nextId);
    if (!rec || rec.parseState !== 'ready') {
      handleValidationError({ runId: state.validationRunId, message: 'File "' + ((rec && rec.meta && rec.meta.name) || '') + '" belum siap diverifikasi.' });
      return;
    }
    state.validationCurrentId = rec.id;
    syncAssignmentsToTargetsFor(rec.definitions, rec);
    updateValidateState();
    var sent = postToWorker({
      type: 'validateFile',
      runId: state.validationRunId,
      fileId: rec.id,
      accounts: activeAccounts().map(function (acc) { return { no: acc.no, name: acc.name }; })
    });
    if (!sent) {
      handleValidationError({ runId: state.validationRunId, fileId: rec.id, message: 'Worker tidak tersedia.' });
    }
  }

  function finishMultiValidation() {
    clearTimeout(state.previewTimer);
    persistActiveFileRecord();
    var active = activeFileRecord();
    rebuildAggregateFromFiles();
    state.phase = allFilesValidatedClean() ? 'ready' : 'staged';
    state.previewRows = active && active.summary ? (active.previewRows || []).slice() : [];
    state.previewTotal = active && active.summary ? (active.summary.previewTotal || active.summary.totalRows || state.previewRows.length) : 0;
    state.previewLoaded = state.previewRows.length;
    state.previewLoading = false;
    state.previewRowsReqId++;
    state.previewXmlReqId++;
    state.previewXmlJvs = [];
    state.previewXmlHeader = '';
    state.previewXmlFooter = '';
    state.previewXmlLoaded = 0;
    state.previewXmlLoading = false;
    state.previewXmlTotal = active && active.summary ? (active.summary.validJvs || 0) : 0;
    setBusy(false);
    if (state.summary) {
      finishValidationPanel(state.summary);
      renderSummary(true);
    } else {
      resetSummaryUI();
    }
    if (active && active.summary) {
      renderPreviewData();
      showPreviewCard();
      renderXmlPreview();
      requestPreviewXml(false);
    } else {
      hidePreviewCard();
      resetPreviewIdle();
    }
    renderActiveFileCard();
    renderFileList();
    renderFileSelectors();
    updatePlan();
    updateGenerateState();
    updateMaxJvRecommendation();
    updateStepper();
    updateValidateState();
    if (!state.summary) return;
    saveSessionMeta();
    scheduleHistorySnapshot('validation', 'Hasil verifikasi data disimpan');
    if (msgLogLastValidation) {
      var lastLog = msgLogLastValidation;
      msgLogLastValidation = null;
      addLog(lastLog.tag, lastLog.message, lastLog.tone);
    }
    var fileCount = state.summary.fileCount || state.files.length;
    if (state.summary.errorCount === 0) {
      showToast('Verifikasi selesai: ' + Core.formatInteger(state.summary.validJvs) + ' JV valid' +
        (fileCount > 1 ? ' dari ' + Core.formatInteger(fileCount) + ' file.' : '.'));
    } else {
      showToast('Verifikasi selesai: ' + Core.formatInteger(state.summary.errorCount) + ' error ditemukan.');
    }
    announce('Verifikasi selesai. ' + state.summary.validJvs + ' JV valid, ' + state.summary.errorCount + ' error.');
  }

  var msgLogLastValidation = null;

  function handleValidated(msg) {
    if (msg.runId !== state.validationRunId) return;
    if (state.source === 'direct') {
      clearTimeout(state.previewTimer);
      state.summary = msg.summary;
      state.meta = msg.summary.source || null;
      state.errors = (msg.errors || []).map(function (err) { return decorateErrorWithFile(err, null); });
      state.previewRows = msg.previewRows || [];
      state.previewTotal = msg.summary.previewTotal || msg.summary.totalRows || state.previewRows.length;
      state.previewLoaded = state.previewRows.length;
      state.previewLoading = false;
      state.previewRowsReqId++;
      state.validationDone = 1;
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
      markDirectErrors();
      requestPreviewXml(false);
      saveSessionMeta();
      scheduleHistorySnapshot('validation', 'Hasil verifikasi data disimpan');
      if (msg.log) addLog(msg.log.tag, msg.log.message, msg.log.tone);
      if (msg.summary.errorCount === 0) {
        showToast('Verifikasi selesai: ' + Core.formatInteger(msg.summary.validJvs) + ' JV valid.');
      } else {
        showToast('Verifikasi selesai: ' + Core.formatInteger(msg.summary.errorCount) + ' error ditemukan.');
      }
      announce('Verifikasi selesai. ' + msg.summary.validJvs + ' JV valid, ' + msg.summary.errorCount + ' error.');
      return;
    }
    var rec = findFileRecord(msg.fileId) || (state.validationCurrentId ? findFileRecord(state.validationCurrentId) : null);
    if (!rec) return;
    clearTimeout(state.previewTimer);
    rec.summary = msg.summary;
    rec.errors = msg.errors || [];
    rec.previewRows = msg.previewRows || [];
    rec.meta = msg.summary.source || rec.meta;
    state.validationResults[rec.id] = msg.summary;
    state.validationDone = (state.validationDone || 0) + 1;
    if (msg.log) {
      addLog(msg.log.tag, msg.log.message, msg.log.tone);
      msgLogLastValidation = msg.log;
    }
    renderFileList();
    renderFileSelectors();
    if (state.activeFileId === rec.id) renderActiveFileCard();
    runNextFileValidation();
  }

  function handleValidationError(msg) {
    if (msg.runId && msg.runId !== state.validationRunId) return;
    state.validationQueue = [];
    state.validationCurrentId = null;
    state.phase = state.source === 'direct'
      ? (hasDirectData() ? 'staged' : 'idle')
      : (state.files.length ? 'staged' : 'idle');
    setBusy(false);
    if (state.source === 'excel') {
      var hadSummary = state.files.some(function (rec) { return !!rec.summary; });
      if (hadSummary) {
        state.files.forEach(clearRecordValidation);
        clearResult();
        rebuildAggregateFromFiles();
        renderActivePreviewFromRecord();
        if (state.summary) renderSummary(false);
        else resetSummaryUI();
        renderFileList();
        renderFileSelectors();
        renderActiveFileCard();
      }
    }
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
    state.excelIsSample = false;
    state.excelSampleEdited = false;
    clearResult();
    clearDefinitionState();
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

  async function startGenerate() {
    if (state.busy) return;
    if (!validateConfig()) {
      updateGenerateState();
      showToast('Perbaiki konfigurasi yang ditandai sebelum mengekspor.');
      scrollToSection(1);
      return;
    }
    if (dom.generateBtn.disabled) return;
    if (!allSourceDefinitionsComplete()) {
      showToast(state.source === 'excel' && state.files.length > 1
        ? 'Lengkapi Definisi Nama & Nomor Akun untuk seluruh file sebelum memproses XML.'
        : 'Lengkapi Definisi Nama & Nomor Akun sebelum memproses XML.');
      updateGenerateState();
      return;
    }
    if (!state.summary || state.summary.validJvs === 0) return;
    if (state.source === 'excel' && state.files.some(function (r) { return !r.summary; })) {
      showToast('Verifikasi seluruh file terlebih dahulu sebelum mengekspor XML.');
      updateGenerateState();
      return;
    }

    clearResult();
    clearTimeout(state.history.debounceTimer);
    state.history.debounceTimer = null;
    state.busy = true;
    setBusy(true);
    try {
      await enqueueHistorySnapshot('before-xml', 'Sebelum proses pembuatan XML');
    } catch (error) { /* snapshot failure never blocks export */ }
    state.phase = 'generating';
    resetProgress(1, 'Menyiapkan batch XML…', 'busy');
    updatePlan();
    updateGenerateState();
    updateStepper();
    var exportRecords = state.source === 'excel'
      ? state.files.filter(function (r) { return r.summary && r.summary.validJvs > 0; })
      : [];
    var exportFiles = state.source === 'excel'
      ? exportRecords.map(function (r) { return { fileId: r.id, name: (r.meta && r.meta.name) || 'data.xlsx' }; })
      : [{ fileId: '__direct__', name: 'Input langsung' }];
    var sent = postToWorker({
      type: 'generate',
      fileId: currentFileKey(),
      config: readConfig(),
      mode: state.source === 'excel' && state.files.length > 1 ? effectiveExportMode() : 'combined',
      files: exportFiles
    });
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
    state.generatedXmlExcerpt = msg.xmlExcerpt || '';
    state.generatedXmlTruncated = !!(msg.xmlExcerpt && msg.xmlExcerptLimit && msg.xmlExcerpt.length >= msg.xmlExcerptLimit);
    setBusy(false);
    dom.resultMeta.textContent = Core.formatInteger(msg.jvCount) + ' JV · ' + Core.formatInteger(msg.batchCount) + ' file XML' +
      (msg.fileCount > 1 ? ' · ' + Core.formatInteger(msg.fileCount) + ' file sumber (' + (msg.exportMode === 'separate' ? 'sub ZIP terpisah' : 'XML disatukan') + ')' : '') +
      ' · ' + formatBytes(msg.zipBytes) + ' · siap diunduh';
    dom.resultBox.hidden = false;
    setProgress(100, 'Arsip ZIP selesai. Tekan Download untuk menyimpan.', 'done');
    updatePlan();
    updateGenerateState();
    updateStepper();
    saveResultMeta(msg);
    scheduleHistorySnapshot('after-xml', 'Sesudah proses pembuatan XML', { delay: 0 });

    showToast('ZIP selesai dibuat: ' + Core.formatInteger(msg.batchCount) + ' file XML' +
      (msg.fileCount > 1 ? ' dari ' + Core.formatInteger(msg.fileCount) + ' file' : '') + ', ' + formatBytes(msg.zipBytes) + '. Tekan Download untuk menyimpan.');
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
      state.phase = (state.source === 'direct' ? hasDirectData() : state.files.length > 0) ? 'staged' : 'idle';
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
      restartWorker();
      resetSession({ message: 'Pembacaan file dibatalkan oleh pengguna. Tidak ada data yang disimpan.' });
      resetProgress(0, 'Dibatalkan', 'error');
      addLog('BATAL', 'Pembacaan file dibatalkan oleh pengguna.', 'warn');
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
      resetSession({ message: 'Pembacaan file dibatalkan oleh pengguna. Tidak ada data yang disimpan.' });
      resetProgress(0, 'Dibatalkan', 'error');
      addLog('BATAL', 'Pembacaan file dibatalkan oleh pengguna. Tidak ada data yang disimpan.', 'warn');
      updateValidateState();
      showToast('Pembacaan file dibatalkan.');
    }
  }

  /* ------------------------------------------------------------------ */
  /* Template Excel                                                      */
  /* ------------------------------------------------------------------ */
  function buildTemplateWorkbook() {
    var headers = Core.TEMPLATE_HEADERS.slice();
    var ws = XLSX.utils.aoa_to_sheet([headers]);
    var TEXT_ROWS = 5000;
    // Keep all text-oriented input columns (Voucher No., Date, Description,
    // optional CUSTOMER_NO) as Text (@) so leading zeros and dates stay exact.
    var textCols = [0, 1, 2];
    for (var r = 1; r <= TEXT_ROWS; r++) {
      for (var tc = 0; tc < textCols.length; tc++) {
        var textAddr = XLSX.utils.encode_cell({ r: r, c: textCols[tc] });
        ws[textAddr] = { t: 's', v: '', z: '@' };
      }
    }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: TEXT_ROWS, c: headers.length + 1 } });
    ws['!cols'] = [
      { wch: 25 }, { wch: 14 }, { wch: 54 }, { wch: 17 }, { wch: 17 },
      { wch: 14 }, { wch: 36 }, { wch: 12 }, { wch: 12 }, { wch: 14 }
    ];
    ws['!autofilter'] = { ref: 'A1:I1' };
    for (var c = 0; c < headers.length; c++) {
      var addr = XLSX.utils.encode_cell({ r: 0, c: c });
      if (ws[addr]) ws[addr].z = '@';
    }

    var guide = [
      ['PETUNJUK PENGISIAN TEMPLATE AKURATXML'],
      ['Sheet JURNAL diisi mulai baris 2. Satu baris = satu <ACCOUNTLINE>; baris dengan Voucher No. sama digabung menjadi satu <JV>.'],
      ['Akun No. TIDAK diisi di Excel. Setelah unggah, tekan "Pakai Data" lalu pilih Nama Akun pada tabel Definisi Nama & Nomor Akun.'],
      [],
      ['Nama Kolom', 'Wajib', 'Tipe', 'Keterangan / Contoh'],
      ['Voucher No.', 'Wajib', 'Teks', 'BM/BCA-713/26/11099 — satu nomor mewakili satu blok JV.'],
      ['Date', 'Wajib', 'Tanggal', 'YYYY-MM-DD (2026-11-28). Serial Excel seperti 46354 juga dikonversi otomatis.'],
      ['Description', 'Wajib', 'Teks', 'Pembayaran Inv 2169 PCM Kabel — harus sama untuk semua baris dalam satu JV.'],
      ['DEBIT', 'Wajib jika sisi debit', 'Angka', '43944900 — isi angka positif. Hanya salah satu DEBIT atau CREDIT yang boleh > 0.'],
      ['CREDIT', 'Wajib jika sisi kredit', 'Angka', '43944900 — isi angka positif; akan menjadi GLAMOUNT negatif di XML.'],
      ['VENDOR_NO', 'Opsional', 'Teks', '1000 — jika terisi, <VENDORNO> dicetak tepat setelah <GLAMOUNT>.'],
      ['Memo', 'Opsional', 'Teks', 'Keterangan khusus per baris akun. Jika kosong, dicetak <DESCRIPTION/>.'],
      ['CURRENCY', 'Opsional', 'Teks', 'IDR, USD, dll (3 huruf kapital). Kosongkan untuk <CURRENCYNAME/>.'],
      ['Nilai Tukar', 'Opsional', 'Angka', '1 (default). Valas: PRIMEAMOUNT = GLAMOUNT / RATE.'],
      ['CUSTOMER_NO', 'Opsional', 'Teks', 'Boleh ditambahkan manual di kolom J; jika terisi dicetak <CUSTOMERNO>.'],
      [],
      ['Aturan wajib', '', '', 'Total DEBIT = total CREDIT untuk setiap Voucher No., minimal 2 baris akun (1 debit dan 1 kredit).'],
      ['Definisi akun', '', '', 'Definisi Nama & Nomor Akun muncul setelah tombol "Pakai Data" ditekan. Pilih Nama Akun dari daftar default Accurate 5 atau unggah daftar akun ekspor Accurate 5 (.xls/.xlsx).'],
      ['Header lama', '', '', 'Alias kompatibilitas yang tetap dikenali saat upload: JV_NUMBER, TRANS_DATE, TRANS_DESCRIPTION, GL_ACCOUNT (diabaikan), LINE_DESCRIPTION, RATE.'],
      ['Data contoh', '', '', 'Gunakan tombol "Muat data contoh (7 JV)" di aplikasi lalu tekan "Pakai Data" untuk mencoba alur definisi akun dan XML.']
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
      var cells = [
        err.fileName || '—',
        err.location || '—',
        err.jv || '—',
        Core.fieldLabel(err.field) || '—',
        (err.message || '') + (err.hint ? ' Saran: ' + err.hint : '')
      ];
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
      { label: 'No', width: 22 },
      { label: 'File', width: 74 },
      { label: 'Lokasi', width: 74 },
      { label: 'Voucher No.', width: 82 },
      { label: 'Kolom', width: 60 },
      { label: 'Masalah & saran', width: 0 }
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
    if (s.fileCount > 1) sourceLabel = Core.formatInteger(s.fileCount) + ' file Excel (lihat kolom File pada tabel)';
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
      var values = [
        String(ei + 1),
        err.fileName || '-',
        err.location || '-',
        err.jv || '-',
        Core.fieldLabel(err.field) || '-',
        (err.message || '') + (err.hint ? ' Saran: ' + err.hint : '')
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
    var pageSize = Number(raw.transactionsPerPage);
    if (TRANSACTIONS_PER_PAGE_OPTIONS.indexOf(pageSize) === -1) pageSize = DEFAULT_TRANSACTIONS_PER_PAGE;
    return {
      themeMode: mode,
      accent: accent,
      skyAccent: !!raw.skyAccent,
      accentBag: bag,
      lastAccent: lastAccent,
      branches: branches,
      defaultBranchId: defaultId,
      branchCode: def.code,
      branchName: def.name,
      transactionsPerPage: pageSize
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
    if (target === 'history') refreshHistoryList();
    if (target === 'idb') refreshIdbTree();
    if (target === 'about') updatePwaStatus();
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
    if (next.transactionsPerPage !== previous.transactionsPerPage) {
      updateSettingsPageSizeUI(next.transactionsPerPage);
      state.definitions.page = 1;
      if (state.definitions.applied) renderDefinitionGroups();
    }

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
            (next.skyAccent ? ' (aksen langit)' : ' (aksen ' + next.accent + ')') + ', ' + next.transactionsPerPage + ' transaksi/halaman.',
            persisted ? 'ok' : 'warn', { quiet: true });
        }
        if (isSettingsOpen() && opts.refreshIdb !== false) scheduleIdbRefresh();
        if (state.initialized && persisted) scheduleHistorySnapshot('settings', 'Pengaturan dan identitas cabang disimpan');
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

  function updateSettingsPageSizeUI(value) {
    var raw = Number(value);
    var size = TRANSACTIONS_PER_PAGE_OPTIONS.indexOf(raw) !== -1 ? raw : DEFAULT_TRANSACTIONS_PER_PAGE;
    if (dom.settingTransactionsPerPage) dom.settingTransactionsPerPage.value = String(size);
    if (dom.settingPageSizePill) dom.settingPageSizePill.textContent = size + ' transaksi';
  }

  function syncSettingsForm(settings) {
    var s = normalizeSettings(settings);
    resetBranchForm();
    renderBranchTable();
    updateSettingsPageSizeUI(s.transactionsPerPage);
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
    state.excelIsSample = false;
    state.excelSampleEdited = false;
    state.directIsSample = false;
    state.directSampleEdited = false;
    state.accountCatalog.userAccounts = [];
    state.accountCatalog.userFileName = '';
    state.accountCatalog.uploadedAt = 0;
    state.accountCatalog.activeSource = 'default';
    refreshAccountCatalogUI();
    resetLogs(true, { persist: false });
    addLog('RESET', 'Seluruh pengaturan dan data lokal berhasil direset.', 'warn', { quiet: true, persist: false });
    hideSettingsLoading();
    if (dom.resetConfirmOk) dom.resetConfirmOk.disabled = false;
    if (dom.resetConfirmCancel) dom.resetConfirmCancel.disabled = false;
    state.confirmOpen = false;
    if (dom.resetConfirm) dom.resetConfirm.hidden = true;
    state.settingsSaving = false;
    clearTimeout(state.history.debounceTimer);
    state.history.debounceTimer = null;
    state.history.editSeq++;
    state.history.dirty = false;
    state.history.lastResult = '';
    state.history.currentId = null;
    state.history.currentDetail = null;
    if (History && History.resetHash) History.resetHash();
    if (History && History.startSession) {
      try { await History.startSession(); } catch (sessionError) { /* ignore */ }
    }
    if (History && History.seedLastHash) {
      try { await History.seedLastHash(); } catch (seedError) { /* ignore */ }
    }
    state.history.sessionId = History && History.getActiveSessionId ? History.getActiveSessionId() : null;
    state.history.sessions = [];
    state.history.snapshots = [];
    state.history.sessionToggles = {};
    await refreshHistoryList();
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
    var historyStore = stores.filter(function (s) { return s.name === 'history'; })[0] || { count: 0, records: [] };
    var historyBytes = 0;
    (historyStore.records || []).forEach(function (rec) { historyBytes += Number(rec.value && rec.value.compressedSize) || 0; });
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
      { label: 'Histori Backup', value: Core.formatInteger(historyStore.count || 0) + ' snapshot · ' + formatBytes(historyBytes), tone: 'session' },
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
          } else if (store.name === 'history') {
            hint = triggerShortLabel(value.trigger) + ' · ' + formatDateTime(value.createdAt) + ' · ' + formatBytes(value.compressedSize || 0);
          } else if (store.name === 'historyData') {
            hint = 'Payload terkompresi (tidak dimuat)';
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
  /* Compressed history snapshots + recovery                             */
  /* ------------------------------------------------------------------ */
  function formatDateTime(ts) {
    if (!ts) return '—';
    var d = new Date(ts);
    return pad2(d.getDate()) + '/' + pad2(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
  }

  function triggerShortLabel(trigger) {
    var map = {
      init: 'Awal sesi',
      auto: 'Perubahan data',
      config: 'Parameter Accurate',
      settings: 'Pengaturan',
      input: 'Input langsung',
      source: 'Sumber data',
      validation: 'Verifikasi',
      'before-xml': 'Sebelum XML',
      'after-xml': 'Sesudah XML',
      periodic: 'Berkala',
      restore: 'Pemulihan',
      manual: 'Manual',
      'account-upload': 'Unggah daftar akun'
    };
    return map[trigger] || String(trigger || 'Snapshot');
  }

  function sourceKindLabel(kind) {
    if (kind === 'excel') return 'Excel template';
    if (kind === 'demo') return 'Data contoh';
    if (kind === 'direct') return 'Input langsung';
    if (kind === 'account-list') return 'Daftar Akun';
    return kind ? String(kind) : 'Tidak diketahui';
  }

  function historyPolicyReasonLabel(reason) {
    var map = {
      'initial-default': 'Ambang awal default',
      'frequently-opened': 'Sering dibuka (≤1 hari)',
      'recently-opened': 'Baru dibuka (≤7 hari)',
      'regularly-opened': 'Pola buka teratur',
      'less-frequent': 'Jarang dibuka (≤30 hari)',
      'infrequent': 'Tidak dibuka >30 hari',
      'long-inactive': 'Lama tidak aktif (>90 hari)',
      'quota-pressure': 'Tekanan kuota tinggi',
      'quota-watch': 'Kuota mulai tinggi',
      steady: 'Stabil'
    };
    return map[reason] || (reason ? String(reason) : '—');
  }

  function isAccountListSnapshot(rec) {
    if (!rec) return false;
    return rec.kind === 'account-list' || (rec.source && rec.source.kind === 'account-list');
  }

  function clipSnapshotText(text, max) {
    var value = String(text == null ? '' : text);
    if (value.length <= max) return { text: value, truncated: false };
    return { text: value.slice(0, max), truncated: true };
  }

  function currentPreviewXmlText() {
    if (!state.summary || !state.previewXmlJvs || !state.previewXmlJvs.length) return '';
    return (state.previewXmlHeader || '') + state.previewXmlJvs.join('') + (state.previewXmlFooter || Core.XML_FOOTER);
  }

  function pickVerificationSummary(summary) {
    if (!summary) return null;
    return {
      totalRows: summary.totalRows || 0,
      skippedRows: summary.skippedRows || 0,
      totalJvs: summary.totalJvs || 0,
      validJvs: summary.validJvs || 0,
      invalidJvs: summary.invalidJvs || 0,
      errorCount: summary.errorCount || 0,
      errorStored: summary.errorStored || 0,
      errorsTruncated: !!summary.errorsTruncated,
      totalDebit: summary.totalDebit || 0,
      totalCredit: summary.totalCredit || 0,
      totalDiff: summary.totalDiff || 0
    };
  }

  function requestSnapshotSource() {
    return new Promise(function (resolve) {
      if (!state.worker) { resolve(null); return; }
      var reqId = ++state.snapshotReqId;
      var settled = false;
      var finish = function (payload) {
        if (settled) return;
        settled = true;
        delete state.pendingSnapshotRequests[reqId];
        resolve(payload || null);
      };
      state.pendingSnapshotRequests[reqId] = finish;
      setTimeout(function () { finish(null); }, 4000);
      try {
        state.worker.postMessage({ type: 'getSnapshotSource', reqId: reqId, fileId: currentFileKey() });
      } catch (error) {
        finish(null);
      }
    });
  }

  function handleSnapshotSource(msg) {
    var pending = state.pendingSnapshotRequests[msg.reqId];
    if (!pending) return;
    pending({
      rows: msg.rows || null,
      rowNumbers: msg.rowNumbers || null,
      meta: msg.meta || null,
      date1904: !!msg.date1904,
      sheetName: msg.sheetName || ''
    });
  }

  async function collectSnapshotPayload() {
    var accurateSettings = cloneSettings(state.settings || DEFAULT_SETTINGS);
    var accurate = {
      branchCode: dom.branchCode ? dom.branchCode.value.trim() : '',
      branchName: state.settings.branchName || '',
      eximId: dom.eximId ? dom.eximId.value.trim() : '',
      startingId: dom.startingId ? dom.startingId.value.trim() : '',
      maxJv: dom.maxJv ? String(dom.maxJv.value || '') : '',
      settings: accurateSettings
    };

    var rows = [];
    var rowNumbers = [];
    var sourceType = state.source;
    var meta = {};
    if (state.source === 'direct') {
      for (var i = 0; i < state.directRows.length; i++) {
        var row = state.directRows[i];
        if (!row || Core.isBlankRow(row)) continue;
        var tuple = [];
        for (var c = 0; c < DIRECT_FIELDS.length; c++) {
          var v = row[c] == null ? '' : row[c];
          tuple.push(typeof v === 'number' ? v : String(v));
        }
        rows.push(tuple);
        rowNumbers.push(i + 1);
      }
      meta = { name: 'Input langsung', type: 'direct', size: 0, sheetName: '' };
      if (state.meta && state.meta.type && state.meta.type !== 'direct') meta = state.meta;
    } else if (state.stagedFile || state.summary || state.phase === 'done') {
      var workerSource = await requestSnapshotSource();
      if (workerSource && Array.isArray(workerSource.rows) && workerSource.rows.length) {
        for (var r = 0; r < workerSource.rows.length; r++) {
          var wr = workerSource.rows[r] || [];
          var out = [];
          for (var col = 0; col < DIRECT_FIELDS.length; col++) {
            var cell = wr[col] == null ? '' : wr[col];
            out.push(typeof cell === 'number' ? cell : String(cell));
          }
          if (Core.isBlankRow(out)) continue;
          rows.push(out);
          rowNumbers.push(workerSource.rowNumbers && workerSource.rowNumbers[r] ? workerSource.rowNumbers[r] : r + 1);
        }
        meta = workerSource.meta || (state.stagedFile && state.stagedFile.meta) || state.meta || {};
      } else {
        meta = (state.stagedFile && state.stagedFile.meta) || state.meta || {};
      }
    }

    var verification = {
      done: !!state.summary,
      summary: pickVerificationSummary(state.summary),
      errors: (state.errors || []).slice(0, 300).map(function (err) {
        return {
          row: err.row,
          rows: Array.isArray(err.rows) ? err.rows.slice(0, 20) : [],
          jv: err.jv || '',
          field: err.field || '',
          columns: Array.isArray(err.columns) ? err.columns.slice() : [],
          cell: err.cell || '',
          message: err.message || ''
        };
      }),
      errorsTruncated: !!(state.summary && state.summary.errorCount > Math.min(300, (state.errors || []).length))
    };

    var xml = { created: false, previewOnly: false, content: '', contentTruncated: false };
    if (state.phase === 'done' && state.zip) {
      var gm = state.zip.meta || {};
      var generatedText = state.generatedXmlExcerpt || currentPreviewXmlText();
      var clipped = clipSnapshotText(generatedText, 180000);
      if (state.generatedXmlTruncated && clipped.text.length >= 180000) clipped.truncated = true;
      xml = {
        created: true,
        previewOnly: false,
        filename: state.zip.filename || gm.filename || '',
        originalFilename: gm.filename || '',
        zipBytes: gm.zipBytes || 0,
        xmlBytes: gm.xmlBytes || 0,
        compressedPayloadBytes: gm.compressedPayloadBytes || 0,
        batchCount: gm.batchCount || 0,
        jvCount: gm.jvCount || 0,
        startingId: gm.startingId || 0,
        endingId: gm.endingId || 0,
        elapsedMs: gm.elapsedMs || 0,
        generatedAt: gm.generatedAt || Date.now(),
        content: clipped.text,
        contentTruncated: clipped.truncated
      };
    } else if (state.summary) {
      var previewText = currentPreviewXmlText();
      if (previewText) {
        var previewClip = clipSnapshotText(previewText, 120000);
        xml = {
          created: false,
          previewOnly: true,
          batchCount: Math.ceil((state.summary.validJvs || 0) / Math.max(1, Number(dom.maxJv && dom.maxJv.value) || 1000)),
          jvCount: state.previewXmlTotal || state.summary.validJvs || 0,
          loadedJvs: state.previewXmlLoaded || 0,
          totalJvs: state.summary.validJvs || 0,
          startingId: Number(dom.startingId && dom.startingId.value) || 0,
          content: previewClip.text,
          contentTruncated: previewClip.truncated
        };
      }
    }

    return {
      schema: 2,
      dataState: (function () {
        var sample = activeSampleState();
        return { sample: sample.sample, sampleEdited: sample.edited };
      })(),
      accurate: accurate,
      source: {
        type: sourceType,
        kind: (meta && meta.type) ? meta.type : (sourceType === 'direct' ? 'direct' : 'excel'),
        name: (meta && meta.name) || (sourceType === 'direct' ? 'Input langsung' : ''),
        size: (meta && meta.size) || 0,
        sheetName: (meta && meta.sheetName) || '',
        skippedRows: (state.stagedFile && state.stagedFile.skippedRows) || 0,
        rowCount: rows.length,
        rows: rows,
        rowNumbers: rowNumbers
      },
      verification: verification,
      xml: xml,
      rekeningKoran: {
        available: false,
        reason: 'Versi ini belum memiliki modul atau format impor rekening koran. Snapshot tidak memuat data rekening koran.'
      }
    };
  }

  function shouldSuppressHistoryTrigger() {
    return isActiveSampleUnedited();
  }

  async function captureAndSaveSnapshot(trigger, label) {
    if (!History || !Storage || !Storage.supported()) return { saved: false, reason: 'unavailable' };
    if (shouldSuppressHistoryTrigger(trigger)) return { saved: false, reason: 'sample-unchanged' };
    if (state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating') {
      return { saved: false, reason: 'busy' };
    }
    var seqAtStart = state.history.editSeq;
    try {
      var payload = await collectSnapshotPayload();
      var acc = payload.accurate;
      var result = await History.saveSnapshot({
        payload: payload,
        trigger: trigger || 'auto',
        triggerLabel: label || triggerShortLabel(trigger),
        source: {
          type: payload.source.type,
          kind: payload.source.kind,
          name: payload.source.name,
          rowCount: payload.source.rowCount,
          sheetName: payload.source.sheetName,
          sample: !!payload.dataState.sample,
          sampleEdited: !!payload.dataState.sampleEdited
        },
        summary: payload.verification.summary || {},
        verification: {
          done: payload.verification.done,
          errorCount: payload.verification.summary ? payload.verification.summary.errorCount : 0,
          validJvs: payload.verification.summary ? payload.verification.summary.validJvs : 0,
          totalJvs: payload.verification.summary ? payload.verification.summary.totalJvs : 0
        },
        xmlMeta: {
          created: !!payload.xml.created,
          previewOnly: !!payload.xml.previewOnly,
          filename: payload.xml.filename || '',
          batchCount: payload.xml.batchCount || 0,
          jvCount: payload.xml.jvCount || 0,
          zipBytes: payload.xml.zipBytes || 0
        },
        accurate: {
          branchCode: acc.branchCode,
          branchName: acc.branchName,
          eximId: acc.eximId,
          startingId: acc.startingId,
          maxJv: acc.maxJv
        }
      });
      if (result && result.saved) {
        state.history.lastResult = 'Snapshot ' + triggerShortLabel(trigger) + ' disimpan · ' + formatBytes(result.record.compressedSize) +
          (result.pruned > 0 ? ' · ' + result.pruned + ' snapshot lama dipangkas' : '');
        if (seqAtStart === state.history.editSeq) state.history.dirty = false;
        if (result.pruned > 0) {
          var pruneThreshold = result.threshold || (result.lastPrune && result.lastPrune.threshold) || ((Storage && Storage.HISTORY_DEFAULT_PRUNE_THRESHOLD) || 500);
          var pruneBytes = result.maxBytes || (result.lastPrune && result.lastPrune.maxBytes) || ((Storage && Storage.HISTORY_MAX_BYTES) || 512 * 1024 * 1024);
          addLog('HISTORI', 'Prune otomatis: ' + result.pruned + ' snapshot tertua dipangkas (ambang ' + Core.formatInteger(pruneThreshold) +
            ' snapshot / ' + formatBytes(pruneBytes) + ').', 'warn', { quiet: true });
        }
        if (trigger === 'before-xml' || trigger === 'after-xml' || trigger === 'restore') {
          addLog('HISTORI', 'Snapshot "' + (label || triggerShortLabel(trigger)) + '" disimpan (' + formatBytes(result.record.compressedSize) + ', ' +
            (result.record.encoding === 'gzip' ? 'gzip' : 'raw/fallback') + ').', 'ok', { quiet: true });
        }
        if (isSettingsOpen()) refreshHistoryList();
      } else if (result && result.reason === 'identical') {
        if (seqAtStart === state.history.editSeq) state.history.dirty = false;
      }
      return result;
    } catch (error) {
      var historyError = error && error.message ? error.message : String(error);
      addLog('HISTORI', 'Gagal menyimpan snapshot: ' + historyError, 'warn', { quiet: true });
      if (error && (error.name === 'QuotaExceededError' || error.code === 'QUOTA_EXCEEDED')) {
        showToast('Penyimpanan browser penuh. Kosongkan sebagian ruang atau hapus beberapa snapshot histori.');
      }
      return { saved: false, error: historyError };
    }
  }

  function enqueueHistorySnapshot(trigger, label) {
    var run = function () { return captureAndSaveSnapshot(trigger, label); };
    state.history.queue = state.history.queue.then(run, run).catch(function () { return { saved: false }; });
    return state.history.queue;
  }

  function scheduleHistorySnapshot(trigger, label, opts) {
    if (!History || !History.saveSnapshot) return;
    var effectiveTrigger = trigger || 'auto';
    if (History.touchSession) {
      try { History.touchSession(); } catch (error) { /* ignore */ }
    }
    if (shouldSuppressHistoryTrigger(effectiveTrigger)) return;
    opts = opts || {};
    state.history.editSeq++;
    state.history.dirty = true;
    clearTimeout(state.history.debounceTimer);
    var delay = typeof opts.delay === 'number' ? opts.delay : 800;
    state.history.debounceTimer = setTimeout(function () {
      state.history.debounceTimer = null;
      enqueueHistorySnapshot(effectiveTrigger, label || triggerShortLabel(effectiveTrigger));
    }, delay);
  }

  function startHistoryPeriodic() {
    if (state.history.periodicTimer) return;
    state.history.periodicTimer = setInterval(function () {
      if (!state.history.dirty || state.busy) return;
      if (state.phase === 'parsing' || state.phase === 'validating' || state.phase === 'generating') return;
      clearTimeout(state.history.debounceTimer);
      state.history.debounceTimer = null;
      enqueueHistorySnapshot('periodic', 'Snapshot berkala selama perubahan aktif');
    }, 15000);
  }

  function updateHistoryNavCount(count) {
    if (dom.settingsNavHistoryCount) dom.settingsNavHistoryCount.textContent = String(count || 0);
  }

  function renderHistoryMeta(stats, list, sessions) {
    stats = stats || {};
    var count = typeof stats.count === 'number' ? stats.count : (list ? list.length : 0);
    var sessionCount = typeof stats.sessionCount === 'number' ? stats.sessionCount : (sessions ? sessions.length : 0);
    var bytes = stats.totalBytes || 0;
    var hardLimit = stats.hardLimit || stats.limit || (Storage && Storage.HISTORY_LIMIT) || 1000;
    var threshold = stats.threshold || stats.defaultThreshold || (Storage && Storage.HISTORY_DEFAULT_PRUNE_THRESHOLD) || 500;
    var defaultThreshold = stats.defaultThreshold || (Storage && Storage.HISTORY_DEFAULT_PRUNE_THRESHOLD) || 500;
    var minThreshold = stats.minThreshold || (Storage && Storage.HISTORY_MIN_PRUNE_THRESHOLD) || 250;
    var maxBytes = stats.maxBytes || (Storage && Storage.HISTORY_MAX_BYTES) || 512 * 1024 * 1024;
    var hardMaxBytes = stats.hardMaxBytes || (Storage && Storage.HISTORY_MAX_BYTES) || 512 * 1024 * 1024;
    var quota = stats.quota || null;
    var quotaRatio = quota && quota.quota > 0 ? (Number(quota.ratio) || 0) : 0;
    var policy = stats.policy || {};
    var lastPrune = stats.lastPrune || null;

    if (dom.historyMetaPills) {
      dom.historyMetaPills.innerHTML = '';
      var addPill = function (text, tone) {
        var span = document.createElement('span');
        span.className = 'pill pill--xs ' + (tone || 'pill--muted');
        span.textContent = text;
        dom.historyMetaPills.appendChild(span);
      };
      addPill(sessionCount + ' sesi', sessionCount ? 'pill--teal' : 'pill--muted');
      addPill(count + ' / ' + Core.formatInteger(threshold) + ' snapshot', count ? 'pill--teal' : 'pill--muted');
      addPill(formatBytes(bytes) + ' / ' + formatBytes(maxBytes) + ' terkompresi',
        bytes > maxBytes * 0.85 ? 'pill--warn' : 'pill--ok');
      addPill('Auto ±800 ms · berkala 15 dtk', 'pill--muted');
      addPill('Prune adaptif · default ' + Core.formatInteger(defaultThreshold) + ' · maks ' + Core.formatInteger(hardLimit), 'pill--muted');
      if (lastPrune) {
        addPill('Prune terakhir ' + formatDateTime(lastPrune.at) + ' · ' + Core.formatInteger(lastPrune.pruned || 0) + ' dihapus',
          (lastPrune.pruned || 0) > 0 ? 'pill--warn' : 'pill--muted');
      }
      if (quota) {
        addPill('Kuota browser ' + Math.round(quotaRatio * 100) + '% · ' + formatBytes(quota.usage || 0) + ' / ' + formatBytes(quota.quota || 0),
          quotaRatio >= 0.8 ? 'pill--warn' : 'pill--muted');
      }
      if (stats.quotaWarning) {
        addPill('Penyimpanan browser hampir penuh — kurangi snapshot lama', 'pill--warn');
      }
      if (state.history.lastResult) {
        var status = document.createElement('span');
        status.className = 'history-last-status';
        status.textContent = state.history.lastResult;
        dom.historyMetaPills.appendChild(status);
      }
    }

    if (dom.historyPolicyInfo) {
      dom.historyPolicyInfo.innerHTML = '';
      var grid = document.createElement('div');
      grid.className = 'history-policy__grid';
      function addItem(label, value, tone) {
        var item = document.createElement('div');
        item.className = 'history-policy__item' + (tone ? ' is-' + tone : '');
        var span = document.createElement('span');
        span.textContent = label;
        var strong = document.createElement('strong');
        strong.textContent = value;
        item.appendChild(span);
        item.appendChild(strong);
        grid.appendChild(item);
      }
      addItem('Kapasitas snapshot', Core.formatInteger(count) + ' / ' + Core.formatInteger(hardLimit) + ' snapshot (hard cap)',
        count >= hardLimit ? 'warn' : '');
      addItem('Ambang prune adaptif', Core.formatInteger(threshold) + ' snapshot (default ' + Core.formatInteger(defaultThreshold) +
        ' · range ' + Core.formatInteger(minThreshold) + '–' + Core.formatInteger(hardLimit) + ')' +
        (policy.thresholdReason ? ' · ' + historyPolicyReasonLabel(policy.thresholdReason) : ''));
      addItem('Batas ukuran terkompresi', formatBytes(bytes) + ' / ' + formatBytes(maxBytes) +
        ' · hard cap ' + formatBytes(hardMaxBytes), bytes > maxBytes * 0.85 ? 'warn' : '');
      addItem('Prune terakhir', lastPrune
        ? formatDateTime(lastPrune.at) + ' · ' + Core.formatInteger(lastPrune.pruned || 0) + ' dihapus · sisa ' +
          Core.formatInteger(lastPrune.remaining || 0) + ' snapshot' + (lastPrune.trigger ? ' · ' + lastPrune.trigger : '')
        : 'Belum ada catatan prune otomatis/manual.');
      addItem('Kuota penyimpanan browser', quota
        ? formatBytes(quota.usage || 0) + ' / ' + formatBytes(quota.quota || 0) + ' (' + Math.round(quotaRatio * 100) + '%)' +
          (stats.quotaWarning ? ' · peringatan: hampir penuh' : '')
        : 'Estimasi kuota (navigator.storage.estimate) tidak tersedia di browser ini.', stats.quotaWarning ? 'warn' : '');
      addItem('Jadwal auto-prune', 'Dievaluasi saat aplikasi dibuka' +
        (policy.lastOpenAt ? ' · terakhir ' + formatDateTime(policy.lastOpenAt) : '') +
        (policy.openCount ? ' · ' + Core.formatInteger(policy.openCount) + 'x dibuka' : ''));
      dom.historyPolicyInfo.appendChild(grid);
    }
  }

  function makeHistoryActionButton(label, action, id, tone) {
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'btn btn--sm history-row-btn' + (tone === 'danger' ? ' history-row-btn--danger' : ' btn--ghost');
    btn.setAttribute('data-history-action', action);
    btn.setAttribute('data-history-id', id);
    btn.textContent = label;
    return btn;
  }

  function historySessionLabel(session) {
    if (!session) return 'Sesi';
    if (session.legacy) return session.label || 'Sesi lama (sebelum pembaruan)';
    if (History && History.getActiveSessionId && session.id === History.getActiveSessionId()) return 'Sesi aktif saat ini';
    return 'Sesi aplikasi';
  }

  function buildHistoryRow(rec) {
    var tr = document.createElement('tr');
    tr.setAttribute('data-history-id', rec.id || '');

    var tdTime = document.createElement('td');
    tdTime.className = 'history-cell-time';
    tdTime.setAttribute('data-label', 'Waktu backup');
    var strong = document.createElement('strong');
    strong.textContent = formatDateTime(rec.createdAt);
    tdTime.appendChild(strong);
    var sub = document.createElement('div');
    sub.className = 'history-cell-sub';
    sub.textContent = triggerShortLabel(rec.trigger);
    tdTime.appendChild(sub);
    var badges = document.createElement('div');
    badges.className = 'history-cell-badges';
    var triggerPill = document.createElement('span');
    triggerPill.className = 'pill pill--xs pill--muted';
    triggerPill.textContent = rec.triggerLabel || triggerShortLabel(rec.trigger);
    badges.appendChild(triggerPill);
    var compressionPill = document.createElement('span');
    if (rec.compressionFallback) {
      compressionPill.className = 'pill pill--xs pill--warn';
      compressionPill.textContent = 'Fallback raw (non-gzip)';
    } else if (rec.encoding === 'gzip') {
      compressionPill.className = 'pill pill--xs pill--ok';
      var pct = rec.originalSize > 0 ? Math.max(0, Math.round((1 - rec.compressedSize / rec.originalSize) * 100)) : 0;
      compressionPill.textContent = 'gzip · -' + pct + '%';
    } else {
      compressionPill.className = 'pill pill--xs pill--muted';
      compressionPill.textContent = 'raw';
    }
    badges.appendChild(compressionPill);
    tdTime.appendChild(badges);
    tr.appendChild(tdTime);

    var tdSource = document.createElement('td');
    tdSource.className = 'cell-wrap history-cell-source';
    tdSource.setAttribute('data-label', 'Sumber & ringkasan');
    var srcStrong = document.createElement('strong');
    srcStrong.textContent = (rec.source && rec.source.name) || 'Tanpa nama';
    tdSource.appendChild(srcStrong);
    var srcLine = document.createElement('div');
    srcLine.className = 'history-cell-sub';
    var summary = rec.summary || {};
    var accountSnap = isAccountListSnapshot(rec);
    var parts;
    if (accountSnap) {
      var accountCount = (rec.source && rec.source.accountCount) || (rec.source && rec.source.rowCount) || summary.accountCount || 0;
      parts = [sourceKindLabel('account-list'), Core.formatInteger(accountCount) + ' akun'];
      if (rec.source && rec.source.sheetName) parts.push('sheet "' + rec.source.sheetName + '"');
    } else {
      parts = [sourceKindLabel(rec.source && rec.source.kind), Core.formatInteger(rec.source && rec.source.rowCount ? rec.source.rowCount : 0) + ' baris'];
      if (rec.source && rec.source.sample) parts.push(rec.source.sampleEdited ? 'contoh diedit' : 'data contoh');
      if (summary.totalJvs) parts.push(Core.formatInteger(summary.totalJvs) + ' JV');
    }
    srcLine.textContent = parts.join(' · ');
    tdSource.appendChild(srcLine);
    var accLine = document.createElement('div');
    accLine.className = 'history-cell-sub mono';
    var acc = rec.accurate || {};
    if (accountSnap) {
      var acMeta = rec.accountList || {};
      accLine.textContent = 'Daftar akun lokal · ' + Core.formatInteger(acMeta.accountCount || (rec.source && rec.source.rowCount) || 0) +
        ' akun · ' + (acMeta.fileName || (rec.source && rec.source.name) || '—');
    } else {
      accLine.textContent = 'Cabang ' + (acc.branchCode || '—') + ' · EximID ' + (acc.eximId || '—') + ' · Start ' + (acc.startingId || '—');
    }
    tdSource.appendChild(accLine);
    var sizeLine = document.createElement('div');
    sizeLine.className = 'history-cell-sub';
    sizeLine.textContent = formatBytes(rec.compressedSize || 0) + ' dari ' + formatBytes(rec.originalSize || 0) + ' (' + (rec.encoding || 'raw') + ')';
    tdSource.appendChild(sizeLine);
    tr.appendChild(tdSource);

    var tdVer = document.createElement('td');
    tdVer.setAttribute('data-label', 'Verifikasi');
    var v = rec.verification || {};
    if (accountSnap) {
      var pa = document.createElement('span');
      pa.className = 'pill pill--xs pill--ok';
      pa.textContent = Core.formatInteger((rec.source && rec.source.accountCount) || (rec.source && rec.source.rowCount) || 0) + ' akun terbaca';
      tdVer.appendChild(pa);
      var av = document.createElement('div');
      av.className = 'history-cell-sub';
      av.textContent = 'Snapshot daftar akun (bukan transaksi)';
      tdVer.appendChild(av);
    } else if (!v.done) {
      var pv = document.createElement('span');
      pv.className = 'pill pill--xs pill--muted';
      pv.textContent = 'Belum diverifikasi';
      tdVer.appendChild(pv);
    } else if ((v.errorCount || 0) > 0) {
      var pe = document.createElement('span');
      pe.className = 'pill pill--xs pill--danger';
      pe.textContent = Core.formatInteger(v.errorCount) + ' error';
      tdVer.appendChild(pe);
      var ev = document.createElement('div');
      ev.className = 'history-cell-sub';
      ev.textContent = Core.formatInteger(v.validJvs || 0) + ' JV valid dari ' + Core.formatInteger(v.totalJvs || 0);
      tdVer.appendChild(ev);
    } else {
      var po = document.createElement('span');
      po.className = 'pill pill--xs pill--ok';
      po.textContent = Core.formatInteger(v.validJvs || 0) + ' JV valid';
      tdVer.appendChild(po);
      var vo = document.createElement('div');
      vo.className = 'history-cell-sub';
      vo.textContent = 'Keseimbangan & sanitasi lolos';
      tdVer.appendChild(vo);
    }
    tr.appendChild(tdVer);

    var tdXml = document.createElement('td');
    tdXml.setAttribute('data-label', 'XML');
    var x = rec.xml || {};
    if (accountSnap) {
      var pna = document.createElement('span');
      pna.className = 'pill pill--xs pill--muted';
      pna.textContent = 'Tidak berlaku';
      tdXml.appendChild(pna);
      var xna = document.createElement('div');
      xna.className = 'history-cell-sub';
      xna.textContent = 'Khusus pemulihan daftar akun';
      tdXml.appendChild(xna);
    } else if (x.created) {
      var px = document.createElement('span');
      px.className = 'pill pill--xs pill--ok';
      px.textContent = 'ZIP XML dibuat';
      tdXml.appendChild(px);
      var xs = document.createElement('div');
      xs.className = 'history-cell-sub';
      xs.textContent = (x.batchCount || 0) + ' batch · ' + Core.formatInteger(x.jvCount || 0) + ' JV · ' + formatBytes(x.zipBytes || 0);
      tdXml.appendChild(xs);
      if (x.filename) {
        var xf = document.createElement('div');
        xf.className = 'history-cell-sub mono';
        xf.textContent = x.filename;
        tdXml.appendChild(xf);
      }
    } else if (x.previewOnly) {
      var pp = document.createElement('span');
      pp.className = 'pill pill--xs pill--teal';
      pp.textContent = 'Pratinjau XML';
      tdXml.appendChild(pp);
      var ps = document.createElement('div');
      ps.className = 'history-cell-sub';
      ps.textContent = 'Belum diekspor ke ZIP';
      tdXml.appendChild(ps);
    } else {
      var pn = document.createElement('span');
      pn.className = 'pill pill--xs pill--muted';
      pn.textContent = 'Belum ada XML';
      tdXml.appendChild(pn);
    }
    tr.appendChild(tdXml);

    var tdAct = document.createElement('td');
    tdAct.className = 'history-cell-actions';
    tdAct.setAttribute('data-label', 'Aksi');
    var wrap = document.createElement('div');
    wrap.className = 'history-actions';
    wrap.appendChild(makeHistoryActionButton('Lihat', 'view', rec.id));
    wrap.appendChild(makeHistoryActionButton(accountSnap ? 'Pulihkan Akun' : 'Pulihkan', 'restore', rec.id));
    wrap.appendChild(makeHistoryActionButton('Hapus', 'delete', rec.id, 'danger'));
    tdAct.appendChild(wrap);
    tr.appendChild(tdAct);
    return tr;
  }

  function renderHistorySessions(sessions, list) {
    if (!dom.historySessions) return;
    dom.historySessions.innerHTML = '';
    var grouped = {};
    list.forEach(function (rec) {
      var sid = rec.sessionId || (Storage && Storage.LEGACY_SESSION_ID) || 'sesi-lama-sebelum-pembaruan';
      if (!grouped[sid]) grouped[sid] = [];
      grouped[sid].push(rec);
    });
    var ordered = (sessions || []).slice();
    var known = {};
    ordered.forEach(function (session) { known[session.id] = true; });
    Object.keys(grouped).forEach(function (sid) {
      if (known[sid]) return;
      var records = grouped[sid];
      var times = records.map(function (rec) { return rec.createdAt || 0; });
      ordered.push({
        id: sid,
        label: sid === ((Storage && Storage.LEGACY_SESSION_ID) || 'sesi-lama-sebelum-pembaruan') ? 'Sesi lama (sebelum pembaruan)' : 'Sesi tidak dikenal',
        legacy: true,
        startedAt: Math.min.apply(null, times),
        endedAt: Math.max.apply(null, times),
        lastUpdatedAt: Math.max.apply(null, times)
      });
    });
    var hasSessions = ordered.length > 0;
    if (dom.historyEmpty) dom.historyEmpty.hidden = hasSessions;
    if (!hasSessions) return;

    var activeId = History && History.getActiveSessionId ? History.getActiveSessionId() : null;
    ordered.forEach(function (session, index) {
      var activities = grouped[session.id] || [];
      var totalSize = 0;
      activities.forEach(function (rec) { totalSize += Number(rec.compressedSize) || 0; });
      var expanded = Object.prototype.hasOwnProperty.call(state.history.sessionToggles, session.id)
        ? !!state.history.sessionToggles[session.id]
        : (index < 2 || session.id === activeId);
      var article = document.createElement('article');
      article.className = 'history-session';
      article.setAttribute('data-history-session-id', session.id || '');

      var head = document.createElement('div');
      head.className = 'history-session__head';

      var title = document.createElement('div');
      title.className = 'history-session__title';
      var headingRow = document.createElement('div');
      headingRow.className = 'history-session__heading';
      var toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.className = 'history-session__toggle';
      toggle.setAttribute('data-history-action', 'toggle-session');
      toggle.setAttribute('data-history-session-id', session.id || '');
      toggle.setAttribute('aria-expanded', expanded ? 'true' : 'false');
      toggle.setAttribute('aria-controls', 'history-session-body-' + index);
      toggle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-chevron-right"/></svg>';
      var label = document.createElement('span');
      label.className = 'history-session__label';
      label.textContent = historySessionLabel(session);
      toggle.appendChild(label);
      headingRow.appendChild(toggle);
      var kindPill = document.createElement('span');
      kindPill.className = 'pill pill--xs ' + (session.legacy ? 'pill--muted' : (session.id === activeId ? 'pill--teal' : 'pill--muted'));
      kindPill.textContent = session.legacy ? 'Arsip lama' : (session.id === activeId ? 'Aktif' : 'Sesi');
      headingRow.appendChild(kindPill);
      title.appendChild(headingRow);
      var idCode = document.createElement('code');
      idCode.className = 'history-session__id mono';
      idCode.textContent = 'ID sesi: ' + (session.id || '—');
      title.appendChild(idCode);
      head.appendChild(title);

      var times = document.createElement('div');
      times.className = 'history-session__times';
      var startWrap = document.createElement('div');
      startWrap.className = 'history-session__time';
      var startSmall = document.createElement('small');
      startSmall.textContent = 'Mulai sesi';
      var startStrong = document.createElement('strong');
      startStrong.textContent = formatDateTime(session.startedAt);
      startWrap.appendChild(startSmall);
      startWrap.appendChild(startStrong);
      times.appendChild(startWrap);
      var endWrap = document.createElement('div');
      endWrap.className = 'history-session__time';
      var endSmall = document.createElement('small');
      endSmall.textContent = 'Berakhir / aktivitas terakhir';
      var endStrong = document.createElement('strong');
      endStrong.textContent = formatDateTime(session.endedAt || session.lastUpdatedAt || session.startedAt);
      endWrap.appendChild(endSmall);
      endWrap.appendChild(endStrong);
      times.appendChild(endWrap);
      head.appendChild(times);

      var side = document.createElement('div');
      side.className = 'history-session__side';
      var sideSummary = document.createElement('span');
      sideSummary.className = 'history-session__summary';
      sideSummary.textContent = activities.length + ' backup · ' + formatBytes(totalSize);
      side.appendChild(sideSummary);
      var delSessionBtn = document.createElement('button');
      delSessionBtn.type = 'button';
      delSessionBtn.className = 'btn btn--danger btn--sm history-session__delete';
      delSessionBtn.setAttribute('data-history-action', 'delete-session');
      delSessionBtn.setAttribute('data-history-session-id', session.id || '');
      delSessionBtn.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-trash"/></svg><span>Hapus Sesi</span>';
      side.appendChild(delSessionBtn);
      head.appendChild(side);
      article.appendChild(head);

      var body = document.createElement('div');
      body.className = 'history-session__body';
      body.id = 'history-session-body-' + index;
      body.hidden = !expanded;
      if (activities.length) {
        var tableWrap = document.createElement('div');
        tableWrap.className = 'history-table-wrap table-scroll';
        var table = document.createElement('table');
        table.className = 'data-table history-table';
        var thead = document.createElement('thead');
        thead.innerHTML = '<tr><th>Waktu Backup</th><th>Sumber &amp; Ringkasan</th><th>Verifikasi</th><th>XML</th><th class="num">Aksi</th></tr>';
        table.appendChild(thead);
        var tbody = document.createElement('tbody');
        activities.forEach(function (rec) { tbody.appendChild(buildHistoryRow(rec)); });
        table.appendChild(tbody);
        tableWrap.appendChild(table);
        body.appendChild(tableWrap);
      } else {
        var empty = document.createElement('p');
        empty.className = 'history-session__empty';
        empty.textContent = 'Belum ada backup pada sesi ini. Perubahan data yang nyata akan tercatat otomatis di sini.';
        body.appendChild(empty);
      }
      article.appendChild(body);
      dom.historySessions.appendChild(article);
    });
  }

  async function refreshHistoryList() {
    if (!dom.historySessions) return;
    if (!History || !Storage || !Storage.supported()) {
      updateHistoryNavCount(0);
      if (dom.historyMetaPills) {
        dom.historyMetaPills.innerHTML = '<span class="pill pill--warn pill--xs">Histori tidak tersedia tanpa IndexedDB</span>';
      }
      if (dom.historyEmpty) {
        dom.historyEmpty.hidden = false;
        dom.historyEmpty.textContent = 'IndexedDB tidak tersedia di browser ini, sehingga snapshot histori tidak dapat disimpan.';
      }
      dom.historySessions.innerHTML = '';
      return;
    }
    if (state.history.listLoading) return;
    state.history.listLoading = true;
    try {
      var list = await History.listSnapshots();
      var sessions = History.listSessions ? await History.listSessions() : [];
      var stats = await History.stats();
      state.history.snapshots = list;
      state.history.sessions = sessions;
      state.history.sessionId = History.getActiveSessionId ? History.getActiveSessionId() : state.history.sessionId;
      updateHistoryNavCount(list.length);
      renderHistoryMeta(stats, list, sessions);
      renderHistorySessions(sessions, list);
    } catch (error) {
      if (dom.historyMetaPills) {
        dom.historyMetaPills.innerHTML = '';
        var errPill = document.createElement('span');
        errPill.className = 'pill pill--danger pill--xs';
        errPill.textContent = 'Gagal membaca histori: ' + (error && error.message ? error.message : String(error));
        dom.historyMetaPills.appendChild(errPill);
      }
      if (dom.historyEmpty) {
        dom.historyEmpty.hidden = false;
        dom.historyEmpty.textContent = 'Histori tidak dapat dimuat: ' + (error && error.message ? error.message : String(error));
      }
    } finally {
      state.history.listLoading = false;
    }
  }

  function appendKv(dl, label, value) {
    if (!dl) return;
    var dt = document.createElement('dt');
    dt.textContent = label;
    var dd = document.createElement('dd');
    dd.textContent = value == null || value === '' ? '—' : String(value);
    dl.appendChild(dt);
    dl.appendChild(dd);
  }

  function extractAccountSnapshotInfo(meta, payload) {
    meta = meta || {};
    payload = payload || {};
    var al = payload.accountList && typeof payload.accountList === 'object' ? payload.accountList : null;
    if (!al && payload.account_list && typeof payload.account_list === 'object') al = payload.account_list;
    if (!al && Array.isArray(payload.accounts)) al = payload;
    if (!al && payload.data && typeof payload.data === 'object' && Array.isArray(payload.data.accounts)) al = payload.data;
    al = al || {};
    var accounts = Array.isArray(al.accounts) ? al.accounts : (Array.isArray(meta.accounts) ? meta.accounts : []);
    var metaAl = meta.accountList && typeof meta.accountList === 'object' ? meta.accountList : {};
    var source = payload.source && typeof payload.source === 'object' ? payload.source : (meta.source || {});
    var parseMeta = al.parseMeta && typeof al.parseMeta === 'object' ? al.parseMeta : {};
    return {
      accounts: accounts,
      fileName: al.fileName || metaAl.fileName || source.name || 'Daftar Akun',
      fileSize: Number(al.fileSize) || 0,
      uploadedAt: Number(al.uploadedAt) || Number(metaAl.uploadedAt) || Number(meta.createdAt) || 0,
      accountCount: Number(al.accountCount) || accounts.length || Number(metaAl.accountCount) || 0,
      sheetName: al.sheetName || parseMeta.sheetName || metaAl.sheetName || source.sheetName || '',
      sheetCount: Number(al.sheetCount) || Number(parseMeta.sheetCount) || 0,
      parsedSheetCount: Number(al.parsedSheetCount) || Number(parseMeta.parsedSheetCount) || 0,
      warningCount: Number(al.warningCount) || (Array.isArray(al.warnings) ? al.warnings.length : 0),
      warnings: Array.isArray(al.warnings) ? al.warnings : [],
      parseMeta: parseMeta
    };
  }

  function renderAccountListSnapshotDetail(meta, payload) {
    var info = extractAccountSnapshotInfo(meta, payload);
    if (dom.historyDetailTitle) dom.historyDetailTitle.textContent = 'Snapshot Daftar Akun · ' + formatDateTime(meta.createdAt);

    if (dom.historyDetailPills) {
      dom.historyDetailPills.innerHTML = '';
      var addPill = function (text, tone) {
        var span = document.createElement('span');
        span.className = 'pill pill--xs ' + (tone || 'pill--muted');
        span.textContent = text;
        dom.historyDetailPills.appendChild(span);
      };
      addPill('Daftar Akun', 'pill--teal');
      addPill(triggerShortLabel(meta.trigger), 'pill--muted');
      addPill('Sesi: ' + (meta.sessionId || '—'), 'pill--muted');
      addPill(Core.formatInteger(info.accountCount) + ' akun', 'pill--ok');
      if (meta.compressionFallback) addPill('Fallback raw — CompressionStream tidak tersedia', 'pill--warn');
      else if (meta.encoding === 'gzip') {
        var ratio = meta.originalSize > 0 ? Math.max(0, Math.round((1 - meta.compressedSize / meta.originalSize) * 100)) : 0;
        addPill('gzip · -' + ratio + '%', 'pill--ok');
      } else addPill('raw', 'pill--muted');
      addPill(formatBytes(meta.compressedSize || 0) + ' / ' + formatBytes(meta.originalSize || 0), 'pill--muted');
      if (meta.hash) addPill('Hash ' + String(meta.hash).slice(0, 14), 'pill--muted');
    }

    if (dom.historyDetailStatuses) {
      dom.historyDetailStatuses.innerHTML = '';
      var addChip = function (label, value, tone) {
        var div = document.createElement('div');
        div.className = 'history-status-chip';
        var span = document.createElement('span');
        span.textContent = label;
        var strong = document.createElement('strong');
        strong.textContent = value;
        if (tone === 'ok') strong.className = 'is-ok';
        if (tone === 'danger') strong.className = 'is-danger';
        if (tone === 'warn') strong.className = 'is-warn';
        div.appendChild(span);
        div.appendChild(strong);
        dom.historyDetailStatuses.appendChild(div);
      };
      addChip('Snapshot', formatDateTime(meta.createdAt), '');
      addChip('Jenis', 'Daftar Akun (bukan transaksi)', 'ok');
      addChip('Akun Terbaca', Core.formatInteger(info.accountCount), info.accountCount ? 'ok' : 'danger');
      addChip('Peringatan', info.warningCount ? info.warningCount + ' peringatan' : 'Tidak ada', info.warningCount ? 'warn' : 'ok');
    }

    if (dom.historyDetailAccurateTitle) {
      dom.historyDetailAccurateTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-database"/></svg>Metadata Daftar Akun';
    }
    if (dom.historyDetailAccurate) {
      dom.historyDetailAccurate.innerHTML = '';
      appendKv(dom.historyDetailAccurate, 'Nama File', info.fileName);
      appendKv(dom.historyDetailAccurate, 'Waktu Unggah', formatDateTime(info.uploadedAt));
      appendKv(dom.historyDetailAccurate, 'Jumlah Akun', Core.formatInteger(info.accountCount) + ' akun');
      appendKv(dom.historyDetailAccurate, 'Sheet Utama', info.sheetName || '—');
      appendKv(dom.historyDetailAccurate, 'Sheet Terbaca', info.sheetCount
        ? (info.parsedSheetCount || 0) + ' dari ' + info.sheetCount + ' sheet'
        : '—');
      if (info.fileSize) appendKv(dom.historyDetailAccurate, 'Ukuran File', formatBytes(info.fileSize));
      appendKv(dom.historyDetailAccurate, 'Duplikat Digabung', Core.formatInteger(info.parseMeta.duplicateCount || 0));
      appendKv(dom.historyDetailAccurate, 'Baris Non-Data Dilewati', Core.formatInteger((info.parseMeta.skippedRows || 0)));
      appendKv(dom.historyDetailAccurate, 'Baris Header Berulang', Core.formatInteger(info.parseMeta.skippedHeaderRows || 0));
    }

    if (dom.historyDetailInputTitle) {
      dom.historyDetailInputTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-table"/></svg>Akun Tersimpan di Snapshot';
    }
    var accounts = info.accounts;
    if (dom.historyDetailInput) {
      dom.historyDetailInput.innerHTML = '';
      var infoLine = document.createElement('p');
      infoLine.className = 'history-detail__info';
      infoLine.textContent = 'Daftar akun "' + info.fileName + '" · ' + Core.formatInteger(info.accountCount) +
        ' akun tersimpan' + (info.sheetName ? ' · sheet "' + info.sheetName + '"' : '') +
        '. Seluruh akun disimpan terkompresi dan dapat dipulihkan sebagai sumber aktif.';
      dom.historyDetailInput.appendChild(infoLine);
      if (accounts.length) {
        var aWrap = document.createElement('div');
        aWrap.className = 'table-scroll history-detail__table-wrap';
        var aTable = document.createElement('table');
        aTable.className = 'data-table history-accounts-table';
        var aHead = document.createElement('thead');
        aHead.innerHTML = '<tr><th>No. Akun</th><th>Nama Akun</th><th>Tipe</th><th class="num">Saldo Awal</th><th class="num">Saldo Akhir</th></tr>';
        aTable.appendChild(aHead);
        var aBody = document.createElement('tbody');
        var aLimit = Math.min(100, accounts.length);
        for (var ai = 0; ai < aLimit; ai++) {
          var rawAcc = accounts[ai] || {};
          var tr = document.createElement('tr');
          var values = [
            [Core.normalizeAccountNumber(rawAcc.no != null ? rawAcc.no : rawAcc.accountNo) || '—', 'mono'],
            [String(rawAcc.name || '—'), ''],
            [String(rawAcc.type || 'Tanpa Tipe'), ''],
            [Core.formatMoneyIdr(Number(rawAcc.openingBalanceCents) || 0), 'num mono'],
            [Core.formatMoneyIdr(Number(rawAcc.endingBalanceCents != null ? rawAcc.endingBalanceCents : rawAcc.openingBalanceCents) || 0), 'num mono']
          ];
          values.forEach(function (cell) {
            var td = document.createElement('td');
            td.textContent = cell[0];
            if (cell[1]) td.className = cell[1];
            tr.appendChild(td);
          });
          aBody.appendChild(tr);
        }
        aTable.appendChild(aBody);
        aWrap.appendChild(aTable);
        dom.historyDetailInput.appendChild(aWrap);
        if (accounts.length > aLimit) {
          var aMore = document.createElement('p');
          aMore.className = 'history-detail__info history-detail__muted';
          aMore.textContent = 'Menampilkan ' + aLimit + ' dari ' + Core.formatInteger(accounts.length) + ' akun. Seluruh akun tetap ikut dipulihkan.';
          dom.historyDetailInput.appendChild(aMore);
        }
      } else {
        var aEmpty = document.createElement('p');
        aEmpty.className = 'history-detail__empty';
        aEmpty.textContent = 'Snapshot daftar akun ini tidak memuat daftar akun yang dapat dipulihkan.';
        dom.historyDetailInput.appendChild(aEmpty);
      }
    }

    if (dom.historyDetailRekening) {
      dom.historyDetailRekening.innerHTML = '';
      dom.historyDetailRekening.hidden = true;
    }

    if (dom.historyDetailVerificationTitle) {
      dom.historyDetailVerificationTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-check-circle"/></svg>Ringkasan Parsing Daftar Akun';
    }
    if (dom.historyDetailVerification) {
      dom.historyDetailVerification.innerHTML = '';
      var vGrid = document.createElement('div');
      vGrid.className = 'history-verify-grid';
      var addStat = function (label, value, tone) {
        var div = document.createElement('div');
        div.className = 'history-verify-item';
        var span = document.createElement('span');
        span.textContent = label;
        var strong = document.createElement('strong');
        strong.textContent = value;
        if (tone) strong.className = tone;
        div.appendChild(span);
        div.appendChild(strong);
        vGrid.appendChild(div);
      };
      addStat('Akun Valid', Core.formatInteger(info.accountCount), 'is-ok');
      addStat('Peringatan', Core.formatInteger(info.warningCount), info.warningCount ? 'is-warn' : 'is-ok');
      addStat('Duplikat Digabung', Core.formatInteger(info.parseMeta.duplicateCount || 0));
      addStat('Header Berulang', Core.formatInteger(info.parseMeta.skippedHeaderRows || 0));
      addStat('Baris Non-Data', Core.formatInteger(info.parseMeta.skippedNonDataRows || 0));
      addStat('Sheet Diparse', Core.formatInteger(info.parsedSheetCount || (info.sheetCount ? 1 : 0)) + (info.sheetCount ? ' / ' + info.sheetCount : ''));
      dom.historyDetailVerification.appendChild(vGrid);
      if (info.warnings.length) {
        var wList = document.createElement('ul');
        wList.className = 'history-warning-list';
        info.warnings.slice(0, 12).forEach(function (warning) {
          var li = document.createElement('li');
          li.textContent = typeof warning === 'string' ? warning : (warning.message || JSON.stringify(warning));
          wList.appendChild(li);
        });
        dom.historyDetailVerification.appendChild(wList);
        if (info.warningCount > 12) {
          var wMore = document.createElement('p');
          wMore.className = 'history-detail__info history-detail__muted';
          wMore.textContent = 'Menampilkan 12 dari ' + Core.formatInteger(info.warningCount) + ' peringatan parsing.';
          dom.historyDetailVerification.appendChild(wMore);
        }
      } else {
        var wOk = document.createElement('p');
        wOk.className = 'history-detail__info';
        wOk.textContent = 'Parser tidak menghasilkan peringatan untuk daftar akun ini.';
        dom.historyDetailVerification.appendChild(wOk);
      }
    }

    if (dom.historyDetailXmlTitle) {
      dom.historyDetailXmlTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-code"/></svg>Status XML';
    }
    if (dom.historyDetailXml) {
      dom.historyDetailXml.innerHTML = '';
      var noXml = document.createElement('p');
      noXml.className = 'history-detail__empty';
      noXml.textContent = 'Snapshot ini adalah histori daftar akun, bukan snapshot transaksi. Status XML dan verifikasi JV tidak berlaku.';
      dom.historyDetailXml.appendChild(noXml);
    }

    if (dom.historyDetailRestoreBtn) {
      var rLabel = dom.historyDetailRestoreBtn.querySelector('span');
      if (rLabel) rLabel.textContent = 'Pulihkan Akun';
      dom.historyDetailRestoreBtn.title = 'Jadikan daftar akun pada snapshot ini sebagai sumber aktif';
    }
    if (dom.historyDetailNote) {
      dom.historyDetailNote.textContent = 'Payload ' + (meta.encoding === 'gzip' ? 'gzip ' : 'raw/fallback ') + formatBytes(meta.compressedSize || 0) +
        ' di IndexedDB lokal · Pulihkan Akun menyalin daftar akun ke sumber aktif tanpa mengubah data transaksi.';
    }
  }

  function renderHistoryDetail(detail) {
    var meta = detail.meta || {};
    var payload = detail.payload || {};
    if (isAccountListSnapshot(meta)) {
      renderAccountListSnapshotDetail(meta, payload);
      return;
    }
    if (dom.historyDetailAccurateTitle) dom.historyDetailAccurateTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-database"/></svg>Data Accurate';
    if (dom.historyDetailInputTitle) dom.historyDetailInputTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-table"/></svg>Data Input Pengguna &amp; Rekening Koran';
    if (dom.historyDetailVerificationTitle) dom.historyDetailVerificationTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-check-circle"/></svg>Status Verifikasi';
    if (dom.historyDetailXmlTitle) dom.historyDetailXmlTitle.innerHTML = '<svg class="icon icon--sm" aria-hidden="true"><use href="#i-code"/></svg>Status &amp; Konten XML';
    if (dom.historyDetailRekening) dom.historyDetailRekening.hidden = false;
    if (dom.historyDetailRestoreBtn) {
      var restoreLabel = dom.historyDetailRestoreBtn.querySelector('span');
      if (restoreLabel) restoreLabel.textContent = 'Pulihkan Data';
      dom.historyDetailRestoreBtn.removeAttribute('title');
    }
    var meta = detail.meta || {};
    var payload = detail.payload || {};
    var acc = payload.accurate || {};
    var source = payload.source || {};
    var verification = payload.verification || {};
    var summary = verification.summary || null;
    var xml = payload.xml || {};
    if (dom.historyDetailTitle) dom.historyDetailTitle.textContent = 'Snapshot · ' + formatDateTime(meta.createdAt);

    if (dom.historyDetailPills) {
      dom.historyDetailPills.innerHTML = '';
      function pill(text, tone) {
        var span = document.createElement('span');
        span.className = 'pill pill--xs ' + (tone || 'pill--muted');
        span.textContent = text;
        dom.historyDetailPills.appendChild(span);
      }
      pill(triggerShortLabel(meta.trigger), 'pill--teal');
      pill(meta.triggerLabel || triggerShortLabel(meta.trigger), 'pill--muted');
      pill('Sesi: ' + (meta.sessionId || '—'), 'pill--muted');
      if (meta.compressionFallback) pill('Fallback raw — CompressionStream tidak tersedia', 'pill--warn');
      else if (meta.encoding === 'gzip') {
        var ratio = meta.originalSize > 0 ? Math.max(0, Math.round((1 - meta.compressedSize / meta.originalSize) * 100)) : 0;
        pill('gzip · -' + ratio + '%', 'pill--ok');
      } else pill('raw', 'pill--muted');
      pill(formatBytes(meta.compressedSize || 0) + ' / ' + formatBytes(meta.originalSize || 0), 'pill--muted');
      if (meta.hash) pill('Hash ' + String(meta.hash).slice(0, 14), 'pill--muted');
    }

    if (dom.historyDetailStatuses) {
      dom.historyDetailStatuses.innerHTML = '';
      function statusChip(label, value, tone) {
        var div = document.createElement('div');
        div.className = 'history-status-chip';
        var span = document.createElement('span');
        span.textContent = label;
        var strong = document.createElement('strong');
        strong.textContent = value;
        if (tone === 'ok') strong.className = 'is-ok';
        if (tone === 'danger') strong.className = 'is-danger';
        if (tone === 'warn') strong.className = 'is-warn';
        div.appendChild(span);
        div.appendChild(strong);
        dom.historyDetailStatuses.appendChild(div);
      }
      statusChip('Snapshot', formatDateTime(meta.createdAt), '');
      statusChip('Verifikasi', verification.done ? (summary && summary.errorCount ? summary.errorCount + ' error' : 'Valid') : 'Belum diverifikasi', verification.done ? (summary && summary.errorCount ? 'danger' : 'ok') : 'warn');
      statusChip('XML', xml.created ? 'ZIP dibuat' : (xml.previewOnly ? 'Pratinjau' : 'Belum ada'), xml.created ? 'ok' : (xml.previewOnly ? 'warn' : ''));
      statusChip('Rekening Koran', 'Belum tersedia', 'warn');
    }

    if (dom.historyDetailAccurate) {
      dom.historyDetailAccurate.innerHTML = '';
      appendKv(dom.historyDetailAccurate, 'Kode Cabang', acc.branchCode);
      appendKv(dom.historyDetailAccurate, 'Nama Perusahaan Cabang', acc.branchName || '-');
      appendKv(dom.historyDetailAccurate, 'EximID', acc.eximId);
      appendKv(dom.historyDetailAccurate, 'Starting ID', acc.startingId);
      appendKv(dom.historyDetailAccurate, 'Maks. JV / File', acc.maxJv);
      var branchCount = acc.settings && Array.isArray(acc.settings.branches) ? acc.settings.branches.length : 1;
      appendKv(dom.historyDetailAccurate, 'Identitas Tersimpan', branchCount + ' cabang');
      appendKv(dom.historyDetailAccurate, 'Tema Tersimpan', (acc.settings && acc.settings.themeMode ? acc.settings.themeMode : 'auto') +
        (acc.settings && acc.settings.skyAccent ? ' · langit' : ' · aksen ' + ((acc.settings && acc.settings.accent) || '#0F766E')));
    }

    if (dom.historyDetailInput) {
      dom.historyDetailInput.innerHTML = '';
      var info = document.createElement('p');
      info.className = 'history-detail__info';
      var rowCount = Array.isArray(source.rows) ? source.rows.length : 0;
      info.textContent = 'Sumber: ' + sourceKindLabel(source.kind) + (source.name ? ' — "' + source.name + '"' : '') +
        ' · ' + Core.formatInteger(rowCount) + ' baris data tersimpan' +
        (source.sheetName ? ' · sheet "' + source.sheetName + '"' : '') +
        (source.skippedRows ? ' · ' + Core.formatInteger(source.skippedRows) + ' baris kosong dilewati' : '') + '.';
      dom.historyDetailInput.appendChild(info);
      if (rowCount) {
        var wrap = document.createElement('div');
        wrap.className = 'table-scroll history-detail__table-wrap';
        var table = document.createElement('table');
        table.className = 'data-table history-rows-table';
        var thead = document.createElement('thead');
        var headRow = document.createElement('tr');
        DIRECT_FIELDS.forEach(function (field) {
          var th = document.createElement('th');
          th.textContent = Core.fieldLabel(field);
          headRow.appendChild(th);
        });
        thead.appendChild(headRow);
        table.appendChild(thead);
        var tbody = document.createElement('tbody');
        var limit = Math.min(50, source.rows.length);
        for (var i = 0; i < limit; i++) {
          var srcRow = source.rows[i] || [];
          var tr = document.createElement('tr');
          for (var c = 0; c < DIRECT_FIELDS.length; c++) {
            var td = document.createElement('td');
            var val = srcRow[c] == null ? '' : String(srcRow[c]);
            td.textContent = val === '' ? '—' : val;
            if (fieldClass(c)) td.className = fieldClass(c);
            tr.appendChild(td);
          }
          tbody.appendChild(tr);
        }
        table.appendChild(tbody);
        wrap.appendChild(table);
        dom.historyDetailInput.appendChild(wrap);
        if (rowCount > limit) {
          var more = document.createElement('p');
          more.className = 'history-detail__info history-detail__muted';
          more.textContent = 'Menampilkan ' + limit + ' dari ' + Core.formatInteger(rowCount) + ' baris. Seluruh baris tersimpan di snapshot dan ikut dipulihkan.';
          dom.historyDetailInput.appendChild(more);
        }
      } else {
        var emptyInput = document.createElement('p');
        emptyInput.className = 'history-detail__empty';
        emptyInput.textContent = 'Snapshot ini tidak memuat baris input (dibuat sebelum data diisi atau file belum dimuat).';
        dom.historyDetailInput.appendChild(emptyInput);
      }
    }

    if (dom.historyDetailRekening) {
      dom.historyDetailRekening.innerHTML = '';
      var rkTitle = document.createElement('strong');
      rkTitle.textContent = 'Rekening Koran belum tersedia';
      var rkText = document.createElement('p');
      rkText.textContent = (payload.rekeningKoran && payload.rekeningKoran.reason) ||
        'Versi ini belum memiliki modul atau format impor rekening koran. Snapshot tidak memuat data rekening koran.';
      dom.historyDetailRekening.appendChild(rkTitle);
      dom.historyDetailRekening.appendChild(rkText);
    }

    if (dom.historyDetailVerification) {
      dom.historyDetailVerification.innerHTML = '';
      if (!verification.done || !summary) {
        var unv = document.createElement('p');
        unv.className = 'history-detail__empty';
        unv.textContent = 'Snapshot dibuat sebelum verifikasi dijalankan. Tidak ada ringkasan verifikasi yang tersimpan.';
        dom.historyDetailVerification.appendChild(unv);
      } else {
        var grid = document.createElement('div');
        grid.className = 'history-verify-grid';
        function stat(label, value, tone) {
          var div = document.createElement('div');
          div.className = 'history-verify-item';
          var span = document.createElement('span');
          span.textContent = label;
          var strong = document.createElement('strong');
          strong.textContent = value;
          if (tone) strong.className = tone;
          div.appendChild(span);
          div.appendChild(strong);
          grid.appendChild(div);
        }
        stat('Baris', Core.formatInteger(summary.totalRows || 0));
        stat('Total JV', Core.formatInteger(summary.totalJvs || 0));
        stat('JV Valid', Core.formatInteger(summary.validJvs || 0), 'is-ok');
        stat('Error', Core.formatInteger(summary.errorCount || 0), summary.errorCount ? 'is-danger' : 'is-ok');
        stat('Total Debit', Core.formatMoneyIdr(summary.totalDebit || 0));
        stat('Total Kredit', Core.formatMoneyIdr(summary.totalCredit || 0));
        stat('Selisih', Core.formatMoneyIdr(summary.totalDiff || 0), summary.totalDiff ? 'is-danger' : 'is-ok');
        dom.historyDetailVerification.appendChild(grid);
        var errs = verification.errors || [];
        if (summary.errorCount > 0) {
          if (errs.length) {
            var ewrap = document.createElement('div');
            ewrap.className = 'table-scroll history-detail__table-wrap';
            var etable = document.createElement('table');
            etable.className = 'data-table history-errors-table';
            var ethead = document.createElement('thead');
            ethead.innerHTML = '<tr><th>Baris</th><th>Voucher No.</th><th>Kolom</th><th>Pesan</th></tr>';
            etable.appendChild(ethead);
            var etbody = document.createElement('tbody');
            errs.slice(0, 50).forEach(function (err) {
              var tr = document.createElement('tr');
              var cells = [String(err.row || '—'), err.jv || '—', Core.fieldLabel(err.field) || '—', err.message || ''];
              cells.forEach(function (text, idx) {
                var td = document.createElement('td');
                td.textContent = text;
                if (idx === 0 || idx === 1 || idx === 2) td.className = 'mono';
                if (idx === 3) td.className = 'cell-wrap';
                tr.appendChild(td);
              });
              etbody.appendChild(tr);
            });
            etable.appendChild(etbody);
            ewrap.appendChild(etable);
            dom.historyDetailVerification.appendChild(ewrap);
          }
          var errNote = document.createElement('p');
          errNote.className = 'history-detail__info';
          errNote.textContent = verification.errorsTruncated
            ? 'Snapshot menyimpan ' + errs.length + ' dari ' + Core.formatInteger(summary.errorCount) + ' error (daftar dipotong untuk ukuran snapshot).'
            : 'Total ' + Core.formatInteger(summary.errorCount) + ' error tercatat pada verifikasi snapshot ini.';
          dom.historyDetailVerification.appendChild(errNote);
        } else {
          var okNote = document.createElement('p');
          okNote.className = 'history-detail__info';
          okNote.textContent = 'Semua JV seimbang, tanggal/nominal valid, dan teks lolos sanitasi XML.';
          dom.historyDetailVerification.appendChild(okNote);
        }
      }
    }

    if (dom.historyDetailXml) {
      dom.historyDetailXml.innerHTML = '';
      if (xml.created || xml.previewOnly) {
        var xdl = document.createElement('dl');
        xdl.className = 'history-kv';
        if (xml.created) {
          appendKv(xdl, 'Status', 'Arsip ZIP XML sudah dibuat');
          appendKv(xdl, 'Nama ZIP', xml.filename);
          appendKv(xdl, 'Jumlah Batch XML', String(xml.batchCount || 0));
          appendKv(xdl, 'Jumlah JV', Core.formatInteger(xml.jvCount || 0));
          appendKv(xdl, 'Rentang TRANSACTIONID', (xml.startingId || 0) + ' – ' + (xml.endingId || 0));
          appendKv(xdl, 'Ukuran ZIP', formatBytes(xml.zipBytes || 0));
          appendKv(xdl, 'Ukuran XML mentah', formatBytes(xml.xmlBytes || 0));
          appendKv(xdl, 'Payload terkompresi', formatBytes(xml.compressedPayloadBytes || 0));
          appendKv(xdl, 'Waktu proses', ((xml.elapsedMs || 0) / 1000).toFixed(2).replace('.', ',') + ' dtk');
          appendKv(xdl, 'Dibuat', formatDateTime(xml.generatedAt));
        } else {
          appendKv(xdl, 'Status', 'Pratinjau XML sebelum ekspor (belum dibuat arsip ZIP)');
          appendKv(xdl, 'Rencana Batch', String(xml.batchCount || 0));
          appendKv(xdl, 'JV dalam pratinjau', Core.formatInteger(xml.loadedJvs || 0) + ' dari ' + Core.formatInteger(xml.totalJvs || xml.jvCount || 0));
          appendKv(xdl, 'Starting ID', String(xml.startingId || 0));
        }
        dom.historyDetailXml.appendChild(xdl);

        if (xml.content) {
          var xmlHead = document.createElement('div');
          xmlHead.className = 'history-xml-head';
          var xmlNote = document.createElement('span');
          xmlNote.className = 'history-detail__info';
          xmlNote.textContent = xml.created
            ? 'Konten batch XML pertama yang tersimpan di snapshot.' + (xml.contentTruncated ? ' Dipotong agar snapshot tetap ringan.' : '')
            : 'Pratinjau XML yang tampil saat snapshot dibuat.' + (xml.contentTruncated ? ' Dipotong agar snapshot tetap ringan.' : '');
          xmlHead.appendChild(xmlNote);
          var dlBtn = document.createElement('button');
          dlBtn.type = 'button';
          dlBtn.className = 'btn btn--secondary btn--sm';
          dlBtn.innerHTML = '<svg class="icon" aria-hidden="true"><use href="#i-download"/></svg><span>Unduh XML</span>';
          dlBtn.addEventListener('click', function () {
            var base = 'snapshot-akuratxml';
            if (xml.created && xml.filename) base = xml.filename.replace(/\.zip$/i, '') + '_snapshot';
            if (!xml.created) base = 'pratinjau-akuratxml';
            var blob = new Blob([xml.content], { type: 'application/xml' });
            var url = URL.createObjectURL(blob);
            triggerDownload(url, base + '.xml');
            setTimeout(function () { try { URL.revokeObjectURL(url); } catch (error) { /* ignore */ } }, 4000);
            addLog('HISTORI', 'Konten XML snapshot ' + formatDateTime(meta.createdAt) + ' diunduh.', 'ok', { quiet: true });
          });
          xmlHead.appendChild(dlBtn);
          dom.historyDetailXml.appendChild(xmlHead);
          var pre = document.createElement('pre');
          pre.className = 'history-xml-preview';
          pre.textContent = xml.content;
          dom.historyDetailXml.appendChild(pre);
          if (xml.previewOnly && xml.totalJvs && xml.loadedJvs < xml.totalJvs) {
            var partial = document.createElement('p');
            partial.className = 'history-detail__info history-detail__muted';
            partial.textContent = 'Pratinjau berisi ' + Core.formatInteger(xml.loadedJvs) + ' dari ' + Core.formatInteger(xml.totalJvs) + ' JV. Ekspor ulang data untuk mendapatkan arsip XML lengkap.';
            dom.historyDetailXml.appendChild(partial);
          }
        } else {
          var noContent = document.createElement('p');
          noContent.className = 'history-detail__empty';
          noContent.textContent = 'Snapshot menyimpan metadata XML, tetapi tidak memuat konten XML (dibuat sebelum pratinjau selesai dimuat).';
          dom.historyDetailXml.appendChild(noContent);
        }
      } else {
        var noXml = document.createElement('p');
        noXml.className = 'history-detail__empty';
        noXml.textContent = 'Belum ada XML pada snapshot ini. Verifikasi data lalu buka pratinjau XML atau proses ekspor untuk menyimpan konten XML.';
        dom.historyDetailXml.appendChild(noXml);
      }
    }

    if (dom.historyDetailNote) {
      dom.historyDetailNote.textContent = 'Payload ' + (meta.encoding === 'gzip' ? 'gzip ' : 'raw/fallback ') + formatBytes(meta.compressedSize || 0) +
        ' di IndexedDB lokal · pulihkan menyalin baris ke Input Langsung + parameter Accurate.';
    }
  }

  function fieldClass(col) {
    if (col === 4 || col === 5 || col === 9) return 'num mono';
    if (col === 1 || col === 3 || col === 10) return 'mono';
    return '';
  }

  async function openHistoryDetail(id) {
    if (!dom.historyDetailDialog || !History) return;
    state.history.currentId = id;
    state.history.currentDetail = null;
    if (dom.historyDetailTitle) dom.historyDetailTitle.textContent = 'Snapshot Histori';
    if (dom.historyDetailPills) dom.historyDetailPills.innerHTML = '';
    if (dom.historyDetailLoading) dom.historyDetailLoading.hidden = false;
    if (dom.historyDetailContent) dom.historyDetailContent.hidden = true;
    if (dom.historyDetailDeleteBtn) dom.historyDetailDeleteBtn.disabled = true;
    if (dom.historyDetailRestoreBtn) dom.historyDetailRestoreBtn.disabled = true;
    if (dom.historyDetailNote) dom.historyDetailNote.textContent = 'Mendekompresi snapshot…';
    openDialog(dom.historyDetailDialog);
    try {
      var detail = await History.getSnapshotDetail(id);
      if (state.history.currentId !== id) return;
      state.history.currentDetail = detail;
      if (dom.historyDetailLoading) dom.historyDetailLoading.hidden = true;
      if (dom.historyDetailContent) dom.historyDetailContent.hidden = false;
      renderHistoryDetail(detail);
      if (dom.historyDetailDeleteBtn) dom.historyDetailDeleteBtn.disabled = false;
      if (dom.historyDetailRestoreBtn) dom.historyDetailRestoreBtn.disabled = false;
    } catch (error) {
      if (dom.historyDetailLoading) dom.historyDetailLoading.hidden = true;
      if (dom.historyDetailContent) {
        dom.historyDetailContent.hidden = false;
        dom.historyDetailContent.innerHTML = '';
        var p = document.createElement('p');
        p.className = 'history-detail__empty';
        p.textContent = 'Gagal membuka snapshot: ' + (error && error.message ? error.message : String(error));
        dom.historyDetailContent.appendChild(p);
      }
      if (dom.historyDetailNote) dom.historyDetailNote.textContent = 'Snapshot tidak dapat didekompresi.';
    }
  }

  function closeSettingsSafely() {
    clearTimeout(state.settingsSaveTimer);
    state.settingsSaveTimer = null;
    state.settingsSaveSeq++;
    state.draftSettings = null;
    state.editingBranchId = null;
    state.confirmOpen = false;
    if (dom.resetConfirm) dom.resetConfirm.hidden = true;
    if (dom.settingsDialog) {
      dom.settingsDialog._saving = true;
      if (dom.settingsDialog.open) dom.settingsDialog.close();
      else dom.settingsDialog.removeAttribute('open');
    }
    hideSettingsLoading();
  }

  async function restoreAccountListSnapshot(detail) {
    var meta = detail.meta || {};
    var payload = detail.payload || {};
    var info = extractAccountSnapshotInfo(meta, payload);
    if (!info.accounts.length) {
      throw new Error('Snapshot daftar akun tidak memuat akun yang dapat dipulihkan.');
    }
    var parsed = [];
    for (var i = 0; i < info.accounts.length; i++) {
      var acc = sanitizeAccountRecord(info.accounts[i], false);
      if (acc) parsed.push(acc);
    }
    if (!parsed.length) throw new Error('Tidak ada akun valid pada snapshot daftar akun.');

    var cat = state.accountCatalog;
    cat.userAccounts = parsed;
    cat.userFileName = info.fileName || 'Daftar Akun.xls';
    cat.uploadedAt = info.uploadedAt || Date.now();
    cat.activeSource = 'user';
    persistAccountCatalog();
    handleCatalogChanged({ silent: true });
    updateValidateState();

    if (dom.historyDetailDialog && dom.historyDetailDialog.open) dom.historyDetailDialog.close();
    if (isSettingsOpen()) closeSettingsSafely();
    addLog('HISTORI', 'Snapshot daftar akun ' + formatDateTime(meta.createdAt) + ' dipulihkan: "' + cat.userFileName +
      '" · ' + Core.formatInteger(parsed.length) + ' akun aktif sebagai sumber daftar akun.', 'ok');
    showToast('Daftar akun dipulihkan: ' + Core.formatInteger(parsed.length) + ' akun dari "' + cat.userFileName + '".');
    announce('Daftar akun dipulihkan dari histori. ' + Core.formatInteger(parsed.length) + ' akun aktif.');
    return true;
  }

  async function restoreHistorySnapshot(id) {
    if (!History) return;
    try {
      var detail = await History.getSnapshotDetail(id);
      var payload = detail.payload || {};
      if (isAccountListSnapshot(detail.meta || {})) {
        await restoreAccountListSnapshot(detail);
        return;
      }
      var acc = payload.accurate || {};
      var settings = normalizeSettings(acc.settings || state.savedSettings || state.settings || DEFAULT_SETTINGS);
      if (acc.branchCode) {
        settings.branchCode = acc.branchCode;
        if (!settings.branches.some(function (b) { return b.code === acc.branchCode; })) {
          settings.branches.push({
            id: 'br-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7),
            code: acc.branchCode,
            name: acc.branchName || ''
          });
        }
        var activeBranch = settings.branches.filter(function (b) { return b.code === acc.branchCode; })[0];
        if (activeBranch) {
          if (acc.branchName != null && !activeBranch.name) activeBranch.name = acc.branchName;
          settings.defaultBranchId = activeBranch.id;
          settings.branchCode = activeBranch.code;
          settings.branchName = activeBranch.name || '';
        }
      }
      state.settings = cloneSettings(settings);
      state.savedSettings = cloneSettings(settings);
      state.draftSettings = null;
      applyTheme(state.settings);
      populateBranchSelect(state.settings.branchCode);
      if (dom.eximId) dom.eximId.value = acc.eximId != null && acc.eximId !== '' ? String(acc.eximId) : Core.DEFAULTS.eximId;
      if (dom.startingId) dom.startingId.value = acc.startingId != null && acc.startingId !== '' ? String(acc.startingId) : String(Core.DEFAULTS.startingId);
      if (dom.maxJv) {
        var maxValue = String(acc.maxJv != null && acc.maxJv !== '' ? acc.maxJv : Core.DEFAULTS.maxJv);
        var hasOption = false;
        for (var oi = 0; oi < dom.maxJv.options.length; oi++) {
          if (String(dom.maxJv.options[oi].value) === maxValue) { hasOption = true; break; }
        }
        if (!hasOption) {
          var opt = document.createElement('option');
          opt.value = maxValue;
          opt.textContent = Core.formatInteger(Number(maxValue) || maxValue);
          dom.maxJv.appendChild(opt);
        }
        dom.maxJv.value = maxValue;
      }
      if (Storage && Storage.supported()) {
        try { await Storage.saveSettings(state.settings); } catch (saveErr) { /* keep restored session in memory */ }
      }
      if (dom.historyDetailDialog && dom.historyDetailDialog.open) dom.historyDetailDialog.close();
      if (isSettingsOpen()) closeSettingsSafely();

      resetSession({ keepLogs: true });
      state.excelIsSample = false;
      state.excelSampleEdited = false;
      state.directIsSample = false;
      state.directSampleEdited = false;
      var restoredRows = [];
      var srcRows = payload.source && Array.isArray(payload.source.rows) ? payload.source.rows : [];
      for (var i = 0; i < srcRows.length; i++) {
        var row = srcRows[i] || [];
        var out = [];
        for (var c = 0; c < DIRECT_FIELDS.length; c++) {
          out.push(row[c] == null ? '' : String(row[c]));
        }
        if (!Core.isBlankRow(out)) restoredRows.push(out);
      }
      state.directRows = restoredRows.length ? restoredRows : [emptyDirectRow(), emptyDirectRow(), emptyDirectRow()];
      setSource('direct', true);
      renderDirectTable();
      state.phase = restoredRows.length ? 'staged' : 'idle';
      clearDirectMarks();
      onConfigChanged();
      updatePlan();
      updateGenerateState();
      updateStepper();
      updateValidateState();
      scrollToSection(2, { noScroll: false, silent: true });
      addLog('HISTORI', 'Snapshot ' + formatDateTime(detail.meta.createdAt) + ' dipulihkan ke Input Langsung: ' + restoredRows.length +
        ' baris, cabang ' + (acc.branchCode || '-') + ', EximID ' + (acc.eximId || '-') + ', Starting ID ' + (acc.startingId || '-') + '.', 'ok');
      showToast('Snapshot dipulihkan: ' + restoredRows.length + ' baris ke Input Langsung. Tekan Verifikasi Data untuk memproses ulang.');
      announce('Snapshot dipulihkan. ' + restoredRows.length + ' baris siap diverifikasi.');
      scheduleHistorySnapshot('restore', 'Setelah pemulihan snapshot', { delay: 0 });
    } catch (error) {
      showToast('Gagal memulihkan snapshot: ' + (error && error.message ? error.message : String(error)));
      addLog('HISTORI', 'Gagal memulihkan snapshot: ' + (error && error.message ? error.message : String(error)), 'error');
    }
  }

  function findHistorySnapshot(id) {
    var list = state.history.snapshots || [];
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    if (state.history.currentDetail && state.history.currentDetail.meta && state.history.currentDetail.meta.id === id) {
      return state.history.currentDetail.meta;
    }
    return null;
  }

  function findHistorySession(id) {
    var list = state.history.sessions || [];
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    return null;
  }

  function summarizeSnapshotTriggers(records) {
    var counts = {};
    (records || []).forEach(function (rec) {
      var label = rec.triggerLabel || triggerShortLabel(rec.trigger);
      counts[label] = (counts[label] || 0) + 1;
    });
    var entries = Object.keys(counts).map(function (label) { return label + ' (' + counts[label] + ')'; });
    return entries.slice(0, 6).join(', ') + (entries.length > 6 ? ', …' : '');
  }

  function latestSnapshotSource(records) {
    if (!records || !records.length) return '';
    var rec = records[0];
    var src = rec.source || {};
    return sourceKindLabel(src.kind) + (src.name ? ' — ' + src.name : '') + ' · ' + Core.formatInteger(src.rowCount || 0) + ' baris';
  }

  function resetHistoryDeleteDialogState() {
    state.history.deleteTarget = null;
    state.history.deleteBusy = false;
    if (dom.historyDeleteCancel) dom.historyDeleteCancel.disabled = false;
    if (dom.historyDeleteOk) {
      dom.historyDeleteOk.disabled = false;
      var label = dom.historyDeleteOk.querySelector('span');
      if (label) label.textContent = 'Hapus';
    }
  }

  function latestSnapshotTime(records) {
    var max = 0;
    (records || []).forEach(function (rec) { if ((rec.createdAt || 0) > max) max = rec.createdAt || 0; });
    return max;
  }

  function earliestSnapshotTime(records) {
    var min = 0;
    (records || []).forEach(function (rec) {
      var ts = rec.createdAt || 0;
      if (ts && (!min || ts < min)) min = ts;
    });
    return min;
  }

  function renderHistoryDeleteDialog(target) {
    if (!target || !dom.historyDeleteDetails) return;
    dom.historyDeleteDetails.innerHTML = '';
    if (dom.historyDeleteKicker) dom.historyDeleteKicker.textContent = 'Konfirmasi hapus permanen';
    if (target.type === 'snapshot') {
      var meta = target.meta || {};
      var src = meta.source || {};
      var ver = meta.verification || {};
      var xml = meta.xml || {};
      if (dom.historyDeleteKicker) dom.historyDeleteKicker.textContent = 'Konfirmasi hapus snapshot';
      if (dom.historyDeleteTitle) dom.historyDeleteTitle.textContent = 'Hapus snapshot backup?';
      if (dom.historyDeleteObject) dom.historyDeleteObject.textContent = 'Snapshot · ' + (meta.triggerLabel || triggerShortLabel(meta.trigger));
      if (dom.historyDeleteObjectSub) dom.historyDeleteObjectSub.textContent = 'ID snapshot: ' + (meta.id || target.id) + ' · Sesi: ' + (meta.sessionId || '—');
      appendKv(dom.historyDeleteDetails, 'Waktu backup', formatDateTime(meta.createdAt));
      appendKv(dom.historyDeleteDetails, 'Sumber data', sourceKindLabel(src.kind) + (src.name ? ' — ' + src.name : '') + ' · ' + Core.formatInteger(src.rowCount || 0) + ' baris' +
        ((meta.summary && meta.summary.totalJvs) ? ' · ' + Core.formatInteger(meta.summary.totalJvs) + ' JV' : ''));
      var verificationText = ver.done ? ((ver.errorCount || 0) > 0 ? Core.formatInteger(ver.errorCount) + ' error' : Core.formatInteger(ver.validJvs || 0) + ' JV valid') : 'Belum diverifikasi';
      var xmlText = xml.created ? 'ZIP XML dibuat' : (xml.previewOnly ? 'Pratinjau XML' : 'Belum ada XML');
      appendKv(dom.historyDeleteDetails, 'Status', verificationText + ' · ' + xmlText);
      appendKv(dom.historyDeleteDetails, 'Ukuran snapshot', formatBytes(meta.compressedSize || 0) + ' terkompresi dari ' + formatBytes(meta.originalSize || 0));
      appendKv(dom.historyDeleteDetails, 'Dampak', '1 snapshot dihapus permanen. Snapshot lain di sesi ini tidak terpengaruh.');
      return;
    }
    if (target.type === 'session') {
      var session = target.session || {};
      var activities = target.activities || [];
      var totalSize = 0;
      activities.forEach(function (rec) { totalSize += Number(rec.compressedSize) || 0; });
      if (dom.historyDeleteKicker) dom.historyDeleteKicker.textContent = 'Konfirmasi hapus sesi';
      if (dom.historyDeleteTitle) dom.historyDeleteTitle.textContent = 'Hapus seluruh sesi backup?';
      if (dom.historyDeleteObject) dom.historyDeleteObject.textContent = 'Sesi · ' + historySessionLabel(session);
      if (dom.historyDeleteObjectSub) dom.historyDeleteObjectSub.textContent = 'ID sesi: ' + (session.id || target.id || '—');
      appendKv(dom.historyDeleteDetails, 'Waktu mulai sesi', formatDateTime(session.startedAt));
      appendKv(dom.historyDeleteDetails, 'Berakhir / aktivitas terakhir', formatDateTime(session.endedAt || session.lastUpdatedAt || session.startedAt));
      appendKv(dom.historyDeleteDetails, 'Jumlah backup terdampak', activities.length + ' snapshot');
      appendKv(dom.historyDeleteDetails, 'Ringkasan isi', summarizeSnapshotTriggers(activities) || 'Tidak ada snapshot di sesi ini');
      appendKv(dom.historyDeleteDetails, 'Sumber data terakhir', latestSnapshotSource(activities) || '—');
      appendKv(dom.historyDeleteDetails, 'Total ukuran terkompresi', formatBytes(totalSize));
      appendKv(dom.historyDeleteDetails, 'Dampak', activities.length
        ? activities.length + ' snapshot pada sesi ini dihapus permanen. Sesi lain tidak terpengaruh.'
        : 'Sesi kosong ini dihapus permanen. Tidak ada snapshot yang terdampak.');
      return;
    }
    var snapshots = state.history.snapshots || [];
    var sessions = state.history.sessions || [];
    var totalAll = 0;
    snapshots.forEach(function (rec) { totalAll += Number(rec.compressedSize) || 0; });
    if (dom.historyDeleteTitle) dom.historyDeleteTitle.textContent = 'Hapus seluruh histori backup?';
    if (dom.historyDeleteObject) dom.historyDeleteObject.textContent = 'Seluruh histori backup';
    if (dom.historyDeleteObjectSub) dom.historyDeleteObjectSub.textContent = sessions.length + ' sesi · ' + snapshots.length + ' snapshot';
    var firstAt = earliestSnapshotTime(snapshots);
    var lastAt = latestSnapshotTime(snapshots);
    appendKv(dom.historyDeleteDetails, 'Rentang waktu backup', snapshots.length ? formatDateTime(firstAt) + ' — ' + formatDateTime(lastAt) : 'Belum ada snapshot');
    appendKv(dom.historyDeleteDetails, 'Sesi terdampak', sessions.length + ' sesi');
    appendKv(dom.historyDeleteDetails, 'Snapshot terdampak', snapshots.length + ' snapshot');
    appendKv(dom.historyDeleteDetails, 'Ringkasan isi', summarizeSnapshotTriggers(snapshots) || 'Belum ada snapshot backup');
    appendKv(dom.historyDeleteDetails, 'Sumber data terakhir', latestSnapshotSource(snapshots) || '—');
    appendKv(dom.historyDeleteDetails, 'Total ukuran terkompresi', formatBytes(totalAll));
    appendKv(dom.historyDeleteDetails, 'Dampak', sessions.length + ' sesi dan ' + snapshots.length + ' snapshot dihapus permanen. Sesi aktif dipertahankan sebagai sesi kosong.');
  }

  function openHistoryDeleteDialog(target) {
    if (!dom.historyDeleteDialog || !target) return;
    state.history.deleteTarget = target;
    state.history.deleteBusy = false;
    if (dom.historyDeleteCancel) dom.historyDeleteCancel.disabled = false;
    if (dom.historyDeleteOk) {
      dom.historyDeleteOk.disabled = false;
      var label = dom.historyDeleteOk.querySelector('span');
      if (label) label.textContent = 'Hapus';
    }
    renderHistoryDeleteDialog(target);
    openDialog(dom.historyDeleteDialog);
    setTimeout(function () {
      if (dom.historyDeleteDialog && dom.historyDeleteDialog.open && dom.historyDeleteCancel) dom.historyDeleteCancel.focus();
    }, 30);
  }

  function openHistoryDeleteForSnapshot(id) {
    var rec = findHistorySnapshot(id);
    if (!rec) return;
    openHistoryDeleteDialog({ type: 'snapshot', id: id, meta: rec });
  }

  function openHistoryDeleteForSession(id) {
    var session = findHistorySession(id);
    if (!session) return;
    var legacyId = (Storage && Storage.LEGACY_SESSION_ID) || 'sesi-lama-sebelum-pembaruan';
    var activities = (state.history.snapshots || []).filter(function (rec) {
      return (rec.sessionId || legacyId) === id;
    });
    openHistoryDeleteDialog({ type: 'session', id: id, session: session, activities: activities });
  }

  function openHistoryDeleteForAll() {
    openHistoryDeleteDialog({ type: 'all' });
  }

  async function deleteHistorySnapshot(id, quiet) {
    if (!History) return false;
    try {
      await History.deleteSnapshot(id);
      if (state.history.currentId === id) {
        state.history.currentId = null;
        state.history.currentDetail = null;
      }
      await refreshHistoryList();
      if (isSettingsOpen()) refreshIdbTree();
      addLog('HISTORI', 'Satu snapshot histori dihapus.', 'warn', { quiet: true });
      if (!quiet) showToast('Snapshot histori dihapus.');
      return true;
    } catch (error) {
      showToast('Gagal menghapus snapshot: ' + (error && error.message ? error.message : String(error)));
      return false;
    }
  }

  async function deleteHistorySession(id, quiet) {
    if (!History || !History.deleteSession) return false;
    try {
      var result = await History.deleteSession(id);
      delete state.history.sessionToggles[id];
      if (state.history.currentDetail && state.history.currentDetail.meta && state.history.currentDetail.meta.sessionId === id) {
        state.history.currentId = null;
        state.history.currentDetail = null;
        if (dom.historyDetailDialog && dom.historyDetailDialog.open) dom.historyDetailDialog.close();
      }
      state.history.sessionId = History.getActiveSessionId ? History.getActiveSessionId() : null;
      await refreshHistoryList();
      if (isSettingsOpen()) refreshIdbTree();
      addLog('HISTORI', 'Satu sesi histori backup dihapus (' + ((result && result.deletedSnapshots) || 0) + ' snapshot).', 'warn', { quiet: true });
      if (!quiet) showToast('Sesi histori backup dihapus.');
      return true;
    } catch (error) {
      showToast('Gagal menghapus sesi histori: ' + (error && error.message ? error.message : String(error)));
      return false;
    }
  }

  async function clearAllHistory() {
    if (!History) return false;
    try {
      await History.clearSnapshots();
      state.history.currentId = null;
      state.history.currentDetail = null;
      state.history.dirty = false;
      state.history.lastResult = '';
      state.history.sessionToggles = {};
      state.history.sessionId = History.getActiveSessionId ? History.getActiveSessionId() : state.history.sessionId;
      if (dom.historyDetailDialog && dom.historyDetailDialog.open) dom.historyDetailDialog.close();
      await refreshHistoryList();
      if (isSettingsOpen()) refreshIdbTree();
      addLog('HISTORI', 'Seluruh snapshot histori backup dihapus.', 'warn', { quiet: true });
      showToast('Semua snapshot histori berhasil dihapus.');
      return true;
    } catch (error) {
      showToast('Gagal membersihkan histori: ' + (error && error.message ? error.message : String(error)));
      return false;
    }
  }

  async function performHistoryDelete() {
    var target = state.history.deleteTarget;
    if (!target || state.history.deleteBusy) return;
    var closeDetailAfter = target.type === 'snapshot' && dom.historyDetailDialog && dom.historyDetailDialog.open &&
      state.history.currentId === target.id;
    state.history.deleteBusy = true;
    if (dom.historyDeleteCancel) dom.historyDeleteCancel.disabled = true;
    if (dom.historyDeleteOk) {
      dom.historyDeleteOk.disabled = true;
      var okLabel = dom.historyDeleteOk.querySelector('span');
      if (okLabel) okLabel.textContent = 'Menghapus…';
    }
    var success = false;
    try {
      if (target.type === 'snapshot') {
        success = await deleteHistorySnapshot(target.id, true);
        if (success) showToast('Snapshot histori dihapus.');
      } else if (target.type === 'session') {
        success = await deleteHistorySession(target.id, true);
        if (success) showToast('Sesi histori backup dihapus.');
      } else if (target.type === 'all') {
        success = await clearAllHistory();
      }
    } finally {
      state.history.deleteBusy = false;
      if (dom.historyDeleteCancel) dom.historyDeleteCancel.disabled = false;
      if (dom.historyDeleteOk) {
        dom.historyDeleteOk.disabled = false;
        var resetLabel = dom.historyDeleteOk.querySelector('span');
        if (resetLabel) resetLabel.textContent = 'Hapus';
      }
    }
    if (success && closeDetailAfter && dom.historyDetailDialog && dom.historyDetailDialog.open) dom.historyDetailDialog.close();
    if (success && dom.historyDeleteDialog && dom.historyDeleteDialog.open) dom.historyDeleteDialog.close();
  }

  function handleHistoryAction(event) {
    var btn = event.target.closest ? event.target.closest('[data-history-action]') : null;
    if (!btn) return;
    var action = btn.getAttribute('data-history-action');
    if (action === 'toggle-session') {
      var sid = btn.getAttribute('data-history-session-id');
      if (!sid) return;
      var expanded = btn.getAttribute('aria-expanded') === 'true';
      state.history.sessionToggles[sid] = !expanded;
      renderHistorySessions(state.history.sessions, state.history.snapshots);
      return;
    }
    if (action === 'delete-session') {
      var sessionId = btn.getAttribute('data-history-session-id');
      if (sessionId) openHistoryDeleteForSession(sessionId);
      return;
    }
    var id = btn.getAttribute('data-history-id');
    if (!id) return;
    if (action === 'view') openHistoryDetail(id);
    else if (action === 'restore') restoreHistorySnapshot(id);
    else if (action === 'delete') openHistoryDeleteForSnapshot(id);
  }

  /* ------------------------------------------------------------------ */
  /* PWA lifecycle, install prompt + dynamic About metadata              */
  /* ------------------------------------------------------------------ */
  function fallbackAppMeta() {
    return {
      name: 'AkuratXML',
      shortName: 'AkuratXML',
      tagline: 'Accurate 5 Exim Builder',
      version: '1.0.0',
      build: '2026.12.26',
      description: 'Alat bantu lokal untuk mengubah jurnal Excel template atau input langsung menjadi batch XML Accurate 5 siap impor.',
      features: [
        'Impor XML transaksi terakhir Accurate 5 untuk parameter global secara atomik',
        'Verifikasi keseimbangan debit–kredit, tanggal, nominal, kurs, dan sanitasi XML',
        'Pemecahan batch XML dan pengemasan ZIP dengan penamaan tervalidasi',
        'Histori backup terkompresi otomatis di IndexedDB dengan pemulihan data',
        'Progressive Web App installable dan siap digunakan secara offline'
      ],
      technologies: ['HTML5', 'CSS Glassmorphism', 'Vanilla JavaScript', 'Web Worker', 'IndexedDB', 'Compression Streams (gzip)', 'Service Worker & Web App Manifest', 'SheetJS (vendor lokal)'],
      author: 'Hattaakim',
      repository: 'https://github.com/Hattaakim/Accurate-Bulk-Insert-XML',
      license: 'Open source'
    };
  }

  function renderAboutMeta(meta) {
    var info = meta || fallbackAppMeta();
    state.appMeta = info;
    if (dom.aboutTagline) dom.aboutTagline.textContent = info.tagline || '';
    if (dom.aboutName) dom.aboutName.textContent = info.name || 'AkuratXML';
    if (dom.aboutDescription) dom.aboutDescription.textContent = info.description || '';
    if (dom.aboutVersion) dom.aboutVersion.textContent = info.version || '—';
    if (dom.aboutBuild) dom.aboutBuild.textContent = info.build || '—';
    if (dom.aboutLicense) dom.aboutLicense.textContent = info.license || '—';
    if (dom.aboutAuthor) dom.aboutAuthor.textContent = (info.author || '—') + (info.shortName ? ' · ' + (info.name || info.shortName) : '');
    if (dom.aboutRepoLink) {
      dom.aboutRepoLink.href = info.repository || '#';
      dom.aboutRepoLink.textContent = info.repository ? info.repository.replace(/^https?:\/\//, '') : 'Repositori proyek';
    }
    if (dom.aboutMetaSource) dom.aboutMetaSource.textContent = info._fallback ? 'app-meta.json (fallback lokal)' : 'app-meta.json';
    if (dom.aboutFeatures) {
      dom.aboutFeatures.innerHTML = '';
      (info.features || []).forEach(function (feature) {
        var li = document.createElement('li');
        li.textContent = feature;
        dom.aboutFeatures.appendChild(li);
      });
    }
    if (dom.aboutTech) {
      dom.aboutTech.innerHTML = '';
      (info.technologies || []).forEach(function (tech) {
        var span = document.createElement('span');
        span.className = 'about-tech__chip';
        span.textContent = tech;
        dom.aboutTech.appendChild(span);
      });
    }
    document.title = (info.name || 'AkuratXML') + ' — Excel JV ke XML Accurate 5';
    updatePwaStatus();
  }

  function loadAppMeta() {
    return fetch('app-meta.json', { cache: 'no-store' })
      .then(function (response) {
        if (!response.ok) throw new Error('Metadata tidak tersedia (' + response.status + ')');
        return response.json();
      })
      .then(function (meta) {
        renderAboutMeta(meta);
        return meta;
      })
      .catch(function () {
        var fallback = fallbackAppMeta();
        fallback._fallback = true;
        renderAboutMeta(fallback);
        return fallback;
      });
  }

  function isStandalonePwa() {
    if (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) return true;
    return !!navigator.standalone;
  }

  function updatePwaStatus() {
    var standalone = isStandalonePwa() || state.pwaInstalled;
    var statusText = '';
    var tone = 'pill--teal';
    if (!('serviceWorker' in navigator)) {
      statusText = 'Browser tidak mendukung Service Worker; aplikasi tetap berjalan online.';
      tone = 'pill--warn';
      state.swStatus = 'unsupported';
    } else if (navigator.serviceWorker.controller) {
      statusText = 'Aktif — Service Worker mengontrol halaman ini dan app shell siap offline.';
      tone = 'pill--ok';
      state.swStatus = 'active';
    } else if (state.swRegistration) {
      statusText = 'Service Worker terdaftar; menunggu aktivasi otomatis…';
      state.swStatus = 'registered';
    } else {
      statusText = 'Service Worker belum terdaftar.';
      tone = 'pill--muted';
      state.swStatus = 'none';
    }
    if (standalone) statusText += ' Aplikasi berjalan dalam mode terpasang (standalone).';
    if (dom.aboutPwaStatus) dom.aboutPwaStatus.textContent = statusText;
    if (dom.aboutPwaPill) {
      dom.aboutPwaPill.className = 'pill pill--xs ' + tone;
      dom.aboutPwaPill.textContent = standalone ? 'Terpasang' : (state.swStatus === 'active' ? 'PWA Offline' : 'PWA');
    }
    if (dom.aboutCacheNote) {
      dom.aboutCacheNote.textContent = state.swCacheName
        ? 'Cache aktif: ' + state.swCacheName + ' (versi otomatis dari app-meta.json).'
        : (state.swRegistration ? 'Cache versioned dibuat saat instalasi Service Worker.' : 'Cache aplikasi belum terdaftar.');
    }
    var canInstall = !!state.deferredInstallPrompt && !standalone;
    if (dom.installAppBtn) dom.installAppBtn.hidden = !canInstall;
    if (dom.aboutInstallBtn) dom.aboutInstallBtn.hidden = !canInstall;
  }

  async function promptPwaInstall() {
    if (!state.deferredInstallPrompt) return;
    var promptEvent = state.deferredInstallPrompt;
    state.deferredInstallPrompt = null;
    try {
      promptEvent.prompt();
      var choice = await promptEvent.userChoice;
      if (choice && choice.outcome === 'accepted') {
        addLog('PWA', 'Aplikasi dipasang melalui dialog instalasi browser.', 'ok', { quiet: true });
        showToast('AkuratXML sedang dipasang sebagai aplikasi.');
      } else {
        addLog('PWA', 'Instalasi aplikasi ditunda oleh pengguna.', 'info', { quiet: true });
      }
    } catch (error) {
      showToast('Instalasi aplikasi tidak dapat dilakukan saat ini.');
    }
    updatePwaStatus();
  }

  function setupPwa() {
    window.addEventListener('beforeinstallprompt', function (event) {
      event.preventDefault();
      state.deferredInstallPrompt = event;
      updatePwaStatus();
    });
    window.addEventListener('appinstalled', function () {
      state.deferredInstallPrompt = null;
      state.pwaInstalled = true;
      updatePwaStatus();
      showToast('AkuratXML berhasil dipasang sebagai aplikasi.');
      addLog('PWA', 'Aplikasi berhasil dipasang (appinstalled).', 'ok', { quiet: true });
    });
    if (dom.installAppBtn) dom.installAppBtn.addEventListener('click', promptPwaInstall);
    if (dom.aboutInstallBtn) dom.aboutInstallBtn.addEventListener('click', promptPwaInstall);

    loadAppMeta().then(function (meta) {
      if (!('serviceWorker' in navigator)) {
        updatePwaStatus();
        return;
      }
      var token = encodeURIComponent(String(meta.version || '1.0.0') + '-' + String(meta.build || '0'));
      navigator.serviceWorker.register('service-worker.js?v=' + token, { scope: './' })
        .then(function (registration) {
          state.swRegistration = registration;
          updatePwaStatus();
          var activateWaiting = function () {
            if (registration.waiting) {
              try { registration.waiting.postMessage({ type: 'SKIP_WAITING' }); } catch (error) { /* ignore */ }
            }
          };
          activateWaiting();
          registration.addEventListener('updatefound', function () {
            var installing = registration.installing;
            if (!installing) return;
            installing.addEventListener('statechange', function () {
              if (installing.state === 'installed') activateWaiting();
              updatePwaStatus();
            });
          });
          if (navigator.serviceWorker.ready) {
            navigator.serviceWorker.ready.then(function (readyReg) {
              state.swRegistration = readyReg;
              if (readyReg.waiting) {
                try { readyReg.waiting.postMessage({ type: 'SKIP_WAITING' }); } catch (error) { /* ignore */ }
              }
              var worker = navigator.serviceWorker.controller || readyReg.active;
              if (worker) {
                try { worker.postMessage({ type: 'GET_CACHE_NAME' }); } catch (error) { /* ignore */ }
              }
              updatePwaStatus();
            }).catch(function () { /* ignore */ });
          }
          if (typeof registration.update === 'function') registration.update().catch(function () { /* offline first load */ });
        })
        .catch(function (error) {
          state.swStatus = 'error';
          if (dom.aboutPwaStatus) dom.aboutPwaStatus.textContent = 'Registrasi Service Worker gagal: ' + (error && error.message ? error.message : String(error));
          if (dom.aboutPwaPill) {
            dom.aboutPwaPill.className = 'pill pill--xs pill--warn';
            dom.aboutPwaPill.textContent = 'PWA terbatas';
          }
        });

      if (navigator.serviceWorker.addEventListener) {
        navigator.serviceWorker.addEventListener('message', function (event) {
          var data = event.data || {};
          if (data.type === 'CACHE_NAME' && data.cacheName) {
            state.swCacheName = data.cacheName;
            updatePwaStatus();
          }
        });
        navigator.serviceWorker.addEventListener('controllerchange', function () {
          state.swCacheName = '';
          var worker = navigator.serviceWorker.controller;
          if (worker) {
            try { worker.postMessage({ type: 'GET_CACHE_NAME' }); } catch (error) { /* ignore */ }
          }
          updatePwaStatus();
        });
      }
    });
    document.addEventListener('visibilitychange', function () {
      if (document.visibilityState !== 'visible') return;
      if (state.swRegistration && typeof state.swRegistration.update === 'function') {
        state.swRegistration.update().catch(function () { /* ignore offline */ });
      }
    });
    updatePwaStatus();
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

  async function runHistoryAutoPruneOnOpen() {
    if (!Storage || !Storage.supported() || !Storage.runAutoPrune) return null;
    try {
      var keepSessionId = History && History.getActiveSessionId ? History.getActiveSessionId() : null;
      var result = await Storage.runAutoPrune({ keepSessionId: keepSessionId, trigger: 'startup-open' });
      state.history.autoPrune = result;
      var quota = result.quotaInfo || null;
      var quotaWarning = !!(quota && Number(quota.quota) > 0 && (Number(quota.ratio) || 0) >= 0.8);
      if (result.pruned > 0) {
        addLog('HISTORI', 'Auto-prune saat aplikasi dibuka: ' + Core.formatInteger(result.pruned) + ' snapshot tertua dipangkas · ambang adaptif ' +
          Core.formatInteger(result.threshold) + ' snapshot (' + historyPolicyReasonLabel(result.thresholdReason) + ') · sisa ' +
          Core.formatInteger(result.remaining || 0) + ' snapshot / ' + formatBytes(result.totalBytes || 0) + '.', 'warn', { quiet: true });
      } else if (result.previousThreshold && result.threshold !== result.previousThreshold) {
        addLog('HISTORI', 'Ambang auto-prune adaptif disesuaikan menjadi ' + Core.formatInteger(result.threshold) +
          ' snapshot (' + historyPolicyReasonLabel(result.thresholdReason) + '); tidak ada snapshot yang perlu dipangkas.', 'info', { quiet: true });
      }
      if (quotaWarning) {
        addLog('HISTORI', 'Peringatan kuota penyimpanan browser: terpakai ' + Math.round((Number(quota.ratio) || 0) * 100) +
          '% (' + formatBytes(quota.usage || 0) + ' / ' + formatBytes(quota.quota || 0) + '). Snapshot lama akan dipangkas lebih agresif.', 'warn', { quiet: true });
      }
      return result;
    } catch (error) {
      addLog('HISTORI', 'Auto-prune saat aplikasi dibuka gagal dijalankan: ' + (error && error.message ? error.message : String(error)), 'warn', { quiet: true });
      return null;
    }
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
        await restoreSavedAccountList();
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
    state.initialized = true;
    startHistoryPeriodic();
    if (History) {
      try {
        if (History.startSession) await History.startSession();
        if (History.seedLastHash) await History.seedLastHash();
      } catch (seedError) { /* ignore */ }
      state.history.sessionId = History.getActiveSessionId ? History.getActiveSessionId() : null;
      if (storageAvailable) await runHistoryAutoPruneOnOpen();
    }
    finishLoader();
  }

  /* ------------------------------------------------------------------ */
  /* Event wiring                                                        */
  /* ------------------------------------------------------------------ */
  function openDialog(dialog) {
    if (typeof dialog.showModal === 'function') dialog.showModal();
    else dialog.setAttribute('open', '');
  }

  function copyTextToClipboard(text) {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
      return navigator.clipboard.writeText(text).catch(function () { return copyTextFallback(text); });
    }
    return copyTextFallback(text);
  }

  function copyTextFallback(text) {
    return new Promise(function (resolve, reject) {
      try {
        var area = document.createElement('textarea');
        area.value = text;
        area.setAttribute('readonly', 'readonly');
        area.style.position = 'fixed';
        area.style.opacity = '0';
        document.body.appendChild(area);
        area.select();
        var ok = document.execCommand && document.execCommand('copy');
        area.remove();
        if (ok) resolve();
        else reject(new Error('Copy tidak tersedia di browser ini.'));
      } catch (error) {
        reject(error);
      }
    });
  }

  function copyRootTag() {
    var text = dom.rootPreview ? String(dom.rootPreview.textContent || '') : '';
    if (!text) return;
    var btn = dom.copyRootBtn;
    copyTextToClipboard(text).then(function () {
      showToast('Root tag XML disalin ke clipboard.');
      if (btn) {
        var original = btn.getAttribute('data-label') || btn.textContent || 'Salin';
        btn.setAttribute('data-label', original);
        btn.textContent = 'Tersalin';
        clearTimeout(btn._copyTimer);
        btn._copyTimer = setTimeout(function () { btn.textContent = original; }, 1600);
      }
    }).catch(function () {
      showToast('Gagal menyalin otomatis. Pilih teks root tag secara manual.');
    });
  }

  function handleAccountPickerSelect(account) {
    var picker = state.accountPicker;
    if (!picker || !picker.open || !account) return;
    if (picker.targetType === 'definition') selectAccountForDefinitionRow(picker.rowKey, account);
    else selectAccountForSlot(picker.slotKey, account);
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
        if (dialog === dom.historyDeleteDialog && state.history.deleteBusy) return;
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
          if (dialog === dom.historyDeleteDialog && state.history.deleteBusy) return;
          if (dialog === dom.settingsDialog) {
            applyAndCloseSettings();
            return;
          }
          dialog.close();
        });
      });
    });
    if (dom.accountLiveDialog) {
      dom.accountLiveDialog.addEventListener('close', function () {
        if (dom.accountBalanceBtn) dom.accountBalanceBtn.setAttribute('aria-expanded', 'false');
      });
    }
    if (dom.accountReportDialog) {
      dom.accountReportDialog.addEventListener('close', function () {
        clearAccountReportMessages();
      });
    }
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
    if (dom.settingTransactionsPerPage) {
      dom.settingTransactionsPerPage.addEventListener('change', function () {
        var raw = Number(dom.settingTransactionsPerPage.value);
        var size = TRANSACTIONS_PER_PAGE_OPTIONS.indexOf(raw) !== -1 ? raw : DEFAULT_TRANSACTIONS_PER_PAGE;
        var draft = getDraftSettings();
        draft.transactionsPerPage = size;
        state.settings.transactionsPerPage = size;
        updateSettingsPageSizeUI(size);
        state.definitions.page = 1;
        if (state.definitions.applied) renderDefinitionGroups();
        bumpElement(dom.settingTransactionsPerPage.closest('.settings-section'));
        scheduleSettingsSave({ log: true, immediate: true });
        showToast('Jumlah transaksi per halaman: ' + size + '.');
      });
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

    // Compressed history controls.
    if (dom.historyRefreshBtn) dom.historyRefreshBtn.addEventListener('click', function () { refreshHistoryList(); showToast('Daftar histori disegarkan.'); });
    if (dom.historyClearBtn) {
      dom.historyClearBtn.addEventListener('click', function () {
        openHistoryDeleteForAll();
      });
    }
    if (dom.historySessions) dom.historySessions.addEventListener('click', handleHistoryAction);
    if (dom.historyDetailDeleteBtn) {
      dom.historyDetailDeleteBtn.addEventListener('click', function () {
        var id = state.history.currentId;
        if (id) openHistoryDeleteForSnapshot(id);
      });
    }
    if (dom.historyDeleteCancel) {
      dom.historyDeleteCancel.addEventListener('click', function () {
        if (state.history.deleteBusy) return;
        if (dom.historyDeleteDialog && dom.historyDeleteDialog.open) dom.historyDeleteDialog.close();
      });
    }
    if (dom.historyDeleteOk) {
      dom.historyDeleteOk.addEventListener('click', performHistoryDelete);
    }
    if (dom.historyDeleteDialog) {
      dom.historyDeleteDialog.addEventListener('cancel', function (event) {
        if (state.history.deleteBusy) {
          event.preventDefault();
          return;
        }
        resetHistoryDeleteDialogState();
      });
      dom.historyDeleteDialog.addEventListener('close', function () {
        resetHistoryDeleteDialogState();
      });
    }
    if (dom.historyDetailRestoreBtn) {
      dom.historyDetailRestoreBtn.addEventListener('click', function () {
        var id = state.history.currentId;
        if (id) restoreHistorySnapshot(id);
      });
    }
    if (dom.historyDetailDialog) {
      dom.historyDetailDialog.addEventListener('close', function () {
        state.history.currentId = null;
        state.history.currentDetail = null;
      });
    }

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

    // XML import panel: klik, keyboard, dan drag-and-drop.
    if (dom.xmlImportPanel && dom.xmlImportBtn && dom.xmlFileInput) {
      dom.xmlImportBtn.addEventListener('click', function (event) {
        event.stopPropagation();
        if (!state.busy) dom.xmlFileInput.click();
      });
      dom.xmlImportPanel.addEventListener('click', function (event) {
        if (state.busy) return;
        if (event.target && event.target.closest && event.target.closest('button, #xmlImportFeedback')) return;
        dom.xmlFileInput.click();
      });
      dom.xmlImportPanel.addEventListener('keydown', function (event) {
        if (event.target !== dom.xmlImportPanel) return;
        if (event.key !== 'Enter' && event.key !== ' ') return;
        event.preventDefault();
        if (!state.busy) dom.xmlFileInput.click();
      });
      var xmlDragDepth = 0;
      dom.xmlImportPanel.addEventListener('dragenter', function (event) {
        if (!hasFiles(event) || state.busy) return;
        event.preventDefault();
        xmlDragDepth++;
        dom.xmlImportPanel.classList.add('is-dragover');
      });
      dom.xmlImportPanel.addEventListener('dragover', function (event) {
        if (!hasFiles(event) || state.busy) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = 'copy';
      });
      dom.xmlImportPanel.addEventListener('dragleave', function (event) {
        if (!hasFiles(event) || state.busy) return;
        xmlDragDepth = Math.max(0, xmlDragDepth - 1);
        if (xmlDragDepth === 0 || !dom.xmlImportPanel.contains(event.relatedTarget)) {
          xmlDragDepth = 0;
          dom.xmlImportPanel.classList.remove('is-dragover');
        }
      });
      dom.xmlImportPanel.addEventListener('drop', function (event) {
        if (!hasFiles(event) || state.busy) return;
        event.preventDefault();
        xmlDragDepth = 0;
        dom.xmlImportPanel.classList.remove('is-dragover');
        var dropped = event.dataTransfer.files && event.dataTransfer.files[0];
        if (dropped) handleXmlImportFile(dropped);
      });
      dom.xmlFileInput.addEventListener('change', function () {
        var file = dom.xmlFileInput.files && dom.xmlFileInput.files[0];
        if (file) handleXmlImportFile(file);
      });
    }
    if (dom.copyRootBtn) dom.copyRootBtn.addEventListener('click', copyRootTag);
    if (dom.maxJvRecommendation) dom.maxJvRecommendation.addEventListener('click', applyMaxJvRecommendation);
    if (dom.maxJv) {
      dom.maxJv.addEventListener('input', onConfigChanged);
      dom.maxJv.addEventListener('change', onConfigChanged);
    }
    if (dom.branchCode) {
      dom.branchCode.addEventListener('change', function () {
        setFieldError(dom.branchCode, dom.branchCodeError, '');
      });
    }
    [dom.eximId, dom.startingId].forEach(function (input) {
      if (!input) return;
      input.addEventListener('input', function () {
        if (input === dom.eximId) setFieldError(dom.eximId, dom.eximIdError, '');
        else setFieldError(dom.startingId, dom.startingIdError, '');
      });
    });
    if (dom.identityCode) {
      dom.identityCode.addEventListener('input', function () {
        dom.identityCode.removeAttribute('aria-invalid');
        if (dom.identityError) {
          dom.identityError.hidden = true;
          dom.identityError.textContent = '';
        }
      });
    }
    if (dom.identityName) {
      dom.identityName.addEventListener('input', function () {
        dom.identityName.removeAttribute('aria-invalid');
        if (dom.identityError) {
          dom.identityError.hidden = true;
          dom.identityError.textContent = '';
        }
      });
    }
    if (dom.manualConfigOpenBtn) dom.manualConfigOpenBtn.addEventListener('click', openManualConfigDialog);
    if (dom.manualConfigForm) dom.manualConfigForm.addEventListener('submit', handleManualConfigSubmit);
    if (dom.manualConfigDialog) {
      dom.manualConfigDialog.addEventListener('close', function () {
        restoreManualConfigSnapshot();
        if (dom.manualConfigOpenBtn) dom.manualConfigOpenBtn.setAttribute('aria-expanded', 'false');
        if (dom.manualConfigSaveBtn) dom.manualConfigSaveBtn.disabled = false;
      });
    }
    dom.resetConfigBtn.addEventListener('click', resetConfig);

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
    if (dom.fileList) {
      dom.fileList.addEventListener('click', function (event) {
        var target = event.target && event.target.closest ? event.target.closest('[data-file-remove], [data-file-select]') : null;
        if (!target || state.busy) return;
        var removeId = target.getAttribute('data-file-remove');
        if (removeId) {
          event.preventDefault();
          var rec = findFileRecord(removeId);
          if (!rec) return;
          var name = (rec.meta && rec.meta.name) || 'File';
          var hadSummary = !!rec.summary;
          removeFileRecord(rec, { quiet: false });
          if (hadSummary) scheduleHistorySnapshot('source', 'Sumber data dihapus dari sesi');
          if (state.files.length) {
            showToast('File "' + name + '" dihapus. ' + state.files.length + ' file tersisa di sesi.');
          } else {
            showToast('File dihapus. Sesi siap untuk data baru.');
          }
          return;
        }
        var selectId = target.getAttribute('data-file-select');
        if (selectId) {
          event.preventDefault();
          switchActiveFile(selectId);
        }
      });
    }
    [dom.definitionFileSelect, dom.definitionFileSelectCard].forEach(function (select) {
      if (!select) return;
      select.addEventListener('change', function () {
        if (select.value) switchActiveFile(select.value);
      });
    });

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

    // Apply Data + account definition controls.
    if (dom.applyDataBtn) dom.applyDataBtn.addEventListener('click', applyDataToDefinitions);
    if (dom.accountBalanceBtn) dom.accountBalanceBtn.addEventListener('click', openAccountLiveDialog);
    if (dom.downloadAccountReportBtn) dom.downloadAccountReportBtn.addEventListener('click', openAccountReportDialog);
    if (dom.downloadAccountReportExcelBtn) {
      dom.downloadAccountReportExcelBtn.addEventListener('click', function () { downloadAccountReportFormat('excel'); });
    }
    if (dom.downloadAccountReportPdfBtn) {
      dom.downloadAccountReportPdfBtn.addEventListener('click', function () { downloadAccountReportFormat('pdf'); });
    }
    if (dom.accountUploadBtn && dom.accountFileInput) {
      dom.accountUploadBtn.addEventListener('click', function () {
        if (!state.busy) dom.accountFileInput.click();
      });
      dom.accountFileInput.addEventListener('change', function () {
        var file = dom.accountFileInput.files && dom.accountFileInput.files[0];
        if (file) handleAccountFile(file);
      });
    }
    if (dom.accountSourceSelect) dom.accountSourceSelect.addEventListener('change', handleAccountSourceChange);
    if (dom.definitionGroups) {
      dom.definitionGroups.addEventListener('input', handleDefinitionInput);
      dom.definitionGroups.addEventListener('focusin', function (event) {
        var input = event.target;
        if (!input || !input.matches || !input.matches('.def-name-input')) return;
        if (!state.definitions.applied) return;
        openAccountPicker(input, null);
      });
      dom.definitionGroups.addEventListener('keydown', handleAccountComboboxKeydown);
    }
    if (dom.definitionPrevBtn) {
      dom.definitionPrevBtn.addEventListener('click', function () {
        var page = Number(state.definitions.page) || 1;
        if (page <= 1) return;
        state.definitions.page = page - 1;
        renderDefinitionGroups();
      });
    }
    if (dom.definitionNextBtn) {
      dom.definitionNextBtn.addEventListener('click', function () {
        var page = Number(state.definitions.page) || 1;
        if (page >= definitionPageCount()) return;
        state.definitions.page = page + 1;
        renderDefinitionGroups();
      });
    }
    if (dom.bulkSetOpenBtn) dom.bulkSetOpenBtn.addEventListener('click', openBulkSetDialog);
    if (dom.bulkSetDialog) {
      dom.bulkSetDialog.addEventListener('close', function () {
        closeAccountPicker();
      });
      dom.bulkSetDialog.addEventListener('cancel', function (event) {
        if (state.accountPicker && state.accountPicker.open) {
          event.preventDefault();
          closeAccountPicker();
        }
      });
    }
    if (dom.bulkDebitDec) dom.bulkDebitDec.addEventListener('click', function () { adjustBulkStepper('debit', -1); });
    if (dom.bulkDebitInc) dom.bulkDebitInc.addEventListener('click', function () { adjustBulkStepper('debit', 1); });
    if (dom.bulkCreditDec) dom.bulkCreditDec.addEventListener('click', function () { adjustBulkStepper('credit', -1); });
    if (dom.bulkCreditInc) dom.bulkCreditInc.addEventListener('click', function () { adjustBulkStepper('credit', 1); });
    if (dom.bulkDebitInput) {
      dom.bulkDebitInput.addEventListener('input', handleBulkCompositionInput);
      dom.bulkDebitInput.addEventListener('change', normalizeBulkCompositionInputs);
    }
    if (dom.bulkCreditInput) {
      dom.bulkCreditInput.addEventListener('input', handleBulkCompositionInput);
      dom.bulkCreditInput.addEventListener('change', normalizeBulkCompositionInputs);
    }
    if (dom.bulkSetSlots) {
      dom.bulkSetSlots.addEventListener('input', handleBulkSlotInput);
      dom.bulkSetSlots.addEventListener('focusin', function (event) {
        var input = event.target;
        if (!input || !input.matches || !input.matches('.bulk-account-input')) return;
        openAccountPicker(input, input.getAttribute('data-slot-key'));
      });
      dom.bulkSetSlots.addEventListener('keydown', handleBulkSlotKeydown);
      dom.bulkSetSlots.addEventListener('click', function (event) {
        var clear = event.target.closest ? event.target.closest('[data-clear-slot]') : null;
        if (!clear) return;
        event.preventDefault();
        clearBulkSlot(clear.getAttribute('data-clear-slot'));
      });
    }
    if (dom.accountPickerList) {
      dom.accountPickerList.addEventListener('pointerdown', function (event) {
        var opt = event.target.closest ? event.target.closest('.account-picker-option') : null;
        if (!opt) return;
        event.preventDefault();
        var idx = Number(opt.getAttribute('data-picker-index'));
        var picker = state.accountPicker;
        if (!picker.open) return;
        var account = picker.results[idx];
        if (account) handleAccountPickerSelect(account);
      });
      dom.accountPickerList.addEventListener('pointermove', function (event) {
        var opt = event.target.closest ? event.target.closest('.account-picker-option') : null;
        if (!opt) return;
        var idx = Number(opt.getAttribute('data-picker-index'));
        var picker = state.accountPicker;
        if (!picker.open || idx === picker.activeIndex) return;
        picker.activeIndex = idx;
        var options = dom.accountPickerList.querySelectorAll('.account-picker-option');
        for (var mi = 0; mi < options.length; mi++) {
          var active = mi === idx;
          options[mi].classList.toggle('is-active', active);
          options[mi].setAttribute('aria-selected', active ? 'true' : 'false');
        }
        if (picker.input && options[idx]) picker.input.setAttribute('aria-activedescendant', options[idx].id);
      });
    }
    document.addEventListener('pointerdown', function (event) {
      var picker = state.accountPicker;
      if (!picker || !picker.open) return;
      if (dom.accountPickerList && dom.accountPickerList.contains(event.target)) return;
      if (picker.input && picker.input === event.target) return;
      closeAccountPicker();
    });
    window.addEventListener('resize', function () {
      if (state.accountPicker && state.accountPicker.open) positionAccountPicker(state.accountPicker.input);
    });
    document.addEventListener('scroll', function () {
      if (state.accountPicker && state.accountPicker.open) positionAccountPicker(state.accountPicker.input);
    }, true);
    if (dom.bulkScopeModeRadios && dom.bulkScopeModeRadios.length) {
      dom.bulkScopeModeRadios.forEach(function (radio) {
        radio.addEventListener('change', function () {
          if (!radio.checked) return;
          state.bulkScopeMode = radio.value === 'all' ? 'all' : (radio.value === 'selected' ? 'selected' : 'specific');
          if (state.bulkScopeMode === 'specific' && !findFileRecord(state.bulkScopeSpecificId)) {
            state.bulkScopeSpecificId = state.activeFileId;
          }
          updateBulkScopeUI();
          renderBulkSet();
        });
      });
    }
    if (dom.bulkScopeFileList) {
      dom.bulkScopeFileList.addEventListener('change', function (event) {
        var input = event.target;
        if (!input || !input.getAttribute) return;
        var id = input.getAttribute('data-bulk-scope-file');
        if (!id) return;
        if (input.type === 'radio' && input.checked) {
          state.bulkScopeSpecificId = id;
        } else if (input.type === 'checkbox') {
          if (input.checked) state.bulkScopeSelected[id] = true;
          else delete state.bulkScopeSelected[id];
        }
        updateBulkScopeUI();
        renderBulkSet();
      });
    }
    if (dom.bulkApplyBtn) dom.bulkApplyBtn.addEventListener('click', openBulkConfirmDialog);
    if (dom.bulkConfirmCancel) {
      dom.bulkConfirmCancel.addEventListener('click', function () {
        if (dom.bulkConfirmDialog && dom.bulkConfirmDialog.open) dom.bulkConfirmDialog.close();
      });
    }
    if (dom.bulkConfirmApply) {
      dom.bulkConfirmApply.addEventListener('click', function () {
        applyBulkSet();
      });
    }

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
    if (dom.exportModeRadios && dom.exportModeRadios.length) {
      dom.exportModeRadios.forEach(function (radio) {
        radio.addEventListener('change', function () {
          if (!radio.checked) return;
          state.exportMode = radio.value === 'combined' ? 'combined' : 'separate';
          if (state.phase === 'done') {
            clearResult();
            state.phase = 'ready';
            setProgress(0, 'Siap diproses ulang', 'idle');
          }
          updatePlan();
          updateGenerateState();
          updateStepper();
        });
      });
    }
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

    function flushHistoryActivity() {
      if (!History || !History.touchSession) return;
      try { History.touchSession(Date.now(), { immediate: true }); } catch (error) { /* ignore */ }
    }
    ['pointerdown', 'keydown'].forEach(function (eventName) {
      document.addEventListener(eventName, function () {
        if (!History || !History.touchSession) return;
        try { History.touchSession(); } catch (error) { /* ignore */ }
      }, { passive: true });
    });
    document.addEventListener('visibilitychange', function () {
      if (document.visibilityState === 'hidden') flushHistoryActivity();
    });
    window.addEventListener('pagehide', flushHistoryActivity);

    window.addEventListener('beforeunload', function () {
      clearTimeout(state.skyTimer);
      clearTimeout(state.idbRefreshTimer);
      clearTimeout(state.history.debounceTimer);
      clearTimeout(state.history.clearTimer);
      if (state.history.periodicTimer) clearInterval(state.history.periodicTimer);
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
    loadEmbeddedDefaultAccounts();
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
    setupPwa();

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
