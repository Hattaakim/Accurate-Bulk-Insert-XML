/*
 * AkuratXML local storage layer (IndexedDB).
 * Stores only local preferences, log history, and last-session metadata — never uploads anything.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.AccurateStorage = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var DB_NAME = 'akuratxml';
  var DB_VERSION = 4;
  var LOG_LIMIT = 250;
  var HISTORY_LIMIT = 1000; // hard snapshot cap
  var HISTORY_DEFAULT_PRUNE_THRESHOLD = 500;
  var HISTORY_MIN_PRUNE_THRESHOLD = 250;
  var HISTORY_MAX_BYTES = 512 * 1024 * 1024; // hard compressed-size cap
  var HISTORY_POLICY_KEY = 'policy';
  var HISTORY_LAST_PRUNE_KEY = 'last-prune';
  var DAY_MS = 24 * 60 * 60 * 1000;
  var LEGACY_SESSION_ID = 'sesi-lama-sebelum-pembaruan';
  var EMPTY_SESSION_LIMIT = 50;
  var dbPromise = null;

  function supported() {
    return typeof indexedDB !== 'undefined';
  }

  function open() {
    if (!supported()) return Promise.reject(new Error('IndexedDB tidak tersedia di browser ini.'));
    if (dbPromise) return dbPromise;
    dbPromise = new Promise(function (resolve, reject) {
      var request;
      try {
        request = indexedDB.open(DB_NAME, DB_VERSION);
      } catch (error) {
        reject(error);
        return;
      }
      request.onupgradeneeded = function () {
        var db = request.result;
        if (!db.objectStoreNames.contains('settings')) {
          db.createObjectStore('settings', { keyPath: 'key' });
        }
        if (!db.objectStoreNames.contains('logs')) {
          db.createObjectStore('logs', { keyPath: 'id', autoIncrement: true });
        }
        if (!db.objectStoreNames.contains('sessions')) {
          db.createObjectStore('sessions', { keyPath: 'key' });
        }
        if (!db.objectStoreNames.contains('history')) {
          db.createObjectStore('history', { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains('historyData')) {
          db.createObjectStore('historyData', { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains('historySessions')) {
          db.createObjectStore('historySessions', { keyPath: 'id' });
        }
        if (!db.objectStoreNames.contains('historyMeta')) {
          db.createObjectStore('historyMeta', { keyPath: 'key' });
        }
      };
      request.onsuccess = function () { resolve(request.result); };
      request.onerror = function () { reject(request.error || new Error('Gagal membuka IndexedDB.')); };
      request.onblocked = function () { reject(new Error('IndexedDB diblokir oleh tab lain.')); };
    }).then(async function (db) {
      try {
        await migrateLegacyHistory(db);
      } catch (error) {
        /* Migration is idempotent; keep the database usable and retry next open. */
      }
      return db;
    }).catch(function (error) {
      dbPromise = null;
      throw error;
    });
    return dbPromise;
  }

  function dbGetAll(db, storeName) {
    var tx = db.transaction(storeName, 'readonly');
    return requestResult(tx.objectStore(storeName).getAll()).then(function (records) { return records || []; });
  }

  async function migrateLegacyHistory(db) {
    var records = await dbGetAll(db, 'history');
    var missing = records.filter(function (rec) { return !rec.sessionId; });
    if (!missing.length) return;
    var sessions = await dbGetAll(db, 'historySessions');
    var legacy = sessions.filter(function (sess) { return sess.id === LEGACY_SESSION_ID; })[0];
    missing.sort(function (a, b) { return (a.createdAt || 0) - (b.createdAt || 0); });
    var firstAt = missing[0].createdAt || Date.now();
    var lastAt = missing[missing.length - 1].createdAt || firstAt;
    if (!legacy) {
      legacy = {
        id: LEGACY_SESSION_ID,
        label: 'Sesi lama (sebelum pembaruan)',
        legacy: true,
        startedAt: firstAt,
        endedAt: lastAt,
        lastUpdatedAt: lastAt,
        createdAt: firstAt,
        updatedAt: lastAt
      };
    } else {
      legacy.startedAt = Math.min(Number(legacy.startedAt) || firstAt, firstAt);
      legacy.endedAt = Math.max(Number(legacy.endedAt) || lastAt, lastAt);
      legacy.lastUpdatedAt = Math.max(Number(legacy.lastUpdatedAt) || lastAt, lastAt);
      legacy.updatedAt = Date.now();
    }
    var tx = db.transaction(['history', 'historySessions'], 'readwrite');
    var historyStore = tx.objectStore('history');
    missing.forEach(function (rec) {
      historyStore.put(Object.assign({}, rec, { sessionId: legacy.id }));
    });
    tx.objectStore('historySessions').put(legacy);
    await transactionDone(tx);
  }

  function requestResult(request) {
    return new Promise(function (resolve, reject) {
      request.onsuccess = function () { resolve(request.result); };
      request.onerror = function () { reject(request.error || new Error('Transaksi IndexedDB gagal.')); };
    });
  }

  function transactionDone(tx) {
    return new Promise(function (resolve, reject) {
      tx.oncomplete = function () { resolve(); };
      tx.onerror = function () { reject(tx.error || new Error('Transaksi IndexedDB gagal.')); };
      tx.onabort = function () { reject(tx.error || new Error('Transaksi IndexedDB dibatalkan.')); };
    });
  }

  async function getAll(storeName) {
    var db = await open();
    var tx = db.transaction(storeName, 'readonly');
    var result = await requestResult(tx.objectStore(storeName).getAll());
    return result || [];
  }

  async function putRecord(storeName, record) {
    var db = await open();
    var tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).put(record);
    await transactionDone(tx);
    return record;
  }

  async function clearStore(storeName) {
    var db = await open();
    var tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).clear();
    await transactionDone(tx);
  }

  /* ------------------------------------------------------------------ */
  /* Settings                                                            */
  /* ------------------------------------------------------------------ */
  function cleanBranch(item, index) {
    item = item || {};
    return {
      id: String(item.id || 'branch-' + (index + 1)),
      code: String(item.code != null ? item.code : (item.branchCode || '')).trim(),
      name: String(item.name != null ? item.name : (item.branchName || '')).trim()
    };
  }

  async function saveSettings(settings) {
    var updatedAt = Date.now();
    var branches = Array.isArray(settings.branches) ? settings.branches.map(cleanBranch) : [];
    if (!branches.length) {
      branches = [{
        id: 'branch-default',
        code: String(settings.branchCode || '257511105').trim(),
        name: String(settings.branchName || '').trim()
      }];
    }
    var defaultId = String(settings.defaultBranchId || branches[0].id);
    var defaultBranch = branches.filter(function (b) { return b.id === defaultId; })[0] || branches[0];
    defaultId = defaultBranch.id;
    var accent = settings.accent || '#0F766E';
    var accentBag = Array.isArray(settings.accentBag) ? settings.accentBag.slice() : [];
    var db = await open();
    var tx = db.transaction('settings', 'readwrite');
    var store = tx.objectStore('settings');
    store.put({
      key: 'app-settings',
      value: {
        themeMode: settings.themeMode || 'auto',
        accent: accent,
        skyAccent: !!settings.skyAccent,
        accentBag: accentBag,
        lastAccent: settings.lastAccent || accent,
        transactionsPerPage: Number(settings.transactionsPerPage) || 5,
        updatedAt: updatedAt
      },
      updatedAt: updatedAt
    });
    store.put({
      key: 'branch-identities',
      value: {
        identities: branches,
        defaultId: defaultId,
        updatedAt: updatedAt
      },
      updatedAt: updatedAt
    });
    // Keep the legacy single-branch record in sync for older builds.
    store.put({
      key: 'branch-default',
      value: {
        branchCode: defaultBranch.code,
        branchName: defaultBranch.name,
        display: '[' + defaultBranch.code + ', ' + (defaultBranch.name || '-') + ']',
        updatedAt: updatedAt
      },
      updatedAt: updatedAt
    });
    await transactionDone(tx);
    return readSettings();
  }

  async function readSettings() {
    var records = await getAll('settings');
    var app = null;
    var branch = null;
    var identities = null;
    for (var i = 0; i < records.length; i++) {
      if (records[i].key === 'app-settings') app = records[i].value || {};
      if (records[i].key === 'branch-default') branch = records[i].value || {};
      if (records[i].key === 'branch-identities') identities = records[i].value || {};
    }
    if (!app && !branch && !identities) return null;
    app = app || {};
    branch = branch || {};
    identities = identities || {};

    var branches = [];
    if (Array.isArray(identities.identities)) {
      branches = identities.identities.map(cleanBranch).filter(function (b) { return b.code; });
    }
    if (!branches.length && (branch.branchCode || branch.branchName)) {
      branches = [{
        id: 'branch-default',
        code: String(branch.branchCode || '257511105').trim(),
        name: String(branch.branchName || '').trim()
      }];
    }
    if (!branches.length) {
      branches = [{ id: 'branch-default', code: '257511105', name: '' }];
    }
    var defaultId = String(identities.defaultId || '');
    var defaultBranch = branches.filter(function (b) { return b.id === defaultId; })[0] || branches[0];
    defaultId = defaultBranch.id;

    return {
      themeMode: app.themeMode || 'auto',
      accent: app.accent || '#0F766E',
      skyAccent: !!app.skyAccent,
      accentBag: Array.isArray(app.accentBag) ? app.accentBag.slice() : [],
      lastAccent: app.lastAccent || app.accent || '#0F766E',
      branches: branches,
      defaultBranchId: defaultId,
      branchCode: defaultBranch.code,
      branchName: defaultBranch.name,
      transactionsPerPage: Number(app.transactionsPerPage) || 5,
      updatedAt: Math.max(app.updatedAt || 0, branch.updatedAt || 0, identities.updatedAt || 0)
    };
  }

  async function saveAccountList(accountList) {
    var updatedAt = Date.now();
    var value = {
      activeSource: accountList && accountList.activeSource === 'user' ? 'user' : 'default',
      userAccounts: Array.isArray(accountList && accountList.userAccounts) ? accountList.userAccounts : [],
      userFileName: String((accountList && accountList.userFileName) || ''),
      uploadedAt: Number(accountList && accountList.uploadedAt) || updatedAt,
      updatedAt: updatedAt
    };
    var db = await open();
    var tx = db.transaction('settings', 'readwrite');
    tx.objectStore('settings').put({ key: 'account-list', value: value, updatedAt: updatedAt });
    await transactionDone(tx);
    return value;
  }

  async function readAccountList() {
    var records = await getAll('settings');
    for (var i = 0; i < records.length; i++) {
      if (records[i].key === 'account-list') return records[i].value || null;
    }
    return null;
  }

  async function resetAll() {
    var db = await open();
    var tx = db.transaction(['settings', 'logs', 'sessions', 'history', 'historyData', 'historySessions', 'historyMeta'], 'readwrite');
    tx.objectStore('settings').clear();
    tx.objectStore('logs').clear();
    tx.objectStore('sessions').clear();
    tx.objectStore('history').clear();
    tx.objectStore('historyData').clear();
    tx.objectStore('historySessions').clear();
    tx.objectStore('historyMeta').clear();
    await transactionDone(tx);
  }

  /* ------------------------------------------------------------------ */
  /* Compressed backup history                                           */
  /* ------------------------------------------------------------------ */
  function byteSize(value) {
    if (!value) return 0;
    if (typeof value.byteLength === 'number') return value.byteLength;
    if (typeof value.length === 'number') return value.length;
    return 0;
  }

  function clampInt(value, min, max) {
    var n = Math.round(Number(value));
    if (!Number.isFinite(n)) n = min;
    return Math.min(max, Math.max(min, n));
  }

  function isQuotaError(error) {
    if (!error) return false;
    var name = String(error.name || '');
    var code = Number(error.code);
    var message = String(error.message || '');
    return name === 'QuotaExceededError' || name === 'NS_ERROR_DOM_QUOTA_REACHED' ||
      code === 22 || code === 1014 || /quota/i.test(message);
  }

  function quotaError(cause) {
    var error = new Error('Penyimpanan browser penuh (QuotaExceededError). Snapshot lama dipangkas otomatis, tetapi ruang IndexedDB masih tidak cukup. Kosongkan sebagian ruang penyimpanan atau bersihkan histori lalu coba lagi.');
    error.name = 'QuotaExceededError';
    error.code = 'QUOTA_EXCEEDED';
    if (cause) error.cause = cause;
    return error;
  }

  /**
   * Pure, deterministic snapshot-prune planner. Oldest records are removed
   * first until both limits are satisfied; the newest record is always kept.
   */
  function planHistoryPrune(records, limits) {
    var list = Array.isArray(records) ? records.filter(Boolean) : [];
    var maxEntries = Number(limits && limits.maxEntries);
    if (!Number.isFinite(maxEntries) || maxEntries <= 0) maxEntries = HISTORY_LIMIT;
    maxEntries = Math.min(HISTORY_LIMIT, Math.max(1, Math.floor(maxEntries)));
    var maxBytes = Number(limits && limits.maxBytes);
    if (!Number.isFinite(maxBytes) || maxBytes <= 0) maxBytes = HISTORY_MAX_BYTES;
    maxBytes = Math.min(HISTORY_MAX_BYTES, Math.max(1, Math.floor(maxBytes)));

    var sorted = list.map(function (rec, index) {
      return { rec: rec, index: index };
    }).sort(function (a, b) {
      var diff = (Number(a.rec.createdAt) || 0) - (Number(b.rec.createdAt) || 0);
      if (diff) return diff;
      var ia = String(a.rec.id || '');
      var ib = String(b.rec.id || '');
      if (ia !== ib) return ia < ib ? -1 : 1;
      return a.index - b.index;
    });

    var totalBytes = 0;
    for (var i = 0; i < sorted.length; i++) totalBytes += Number(sorted[i].rec.compressedSize) || 0;
    var remaining = sorted.length;
    var removedIds = [];
    var protectedIndex = sorted.length - 1; // newest snapshot is never pruned

    for (var idx = 0; idx < sorted.length && (remaining > maxEntries || totalBytes > maxBytes); idx++) {
      if (idx === protectedIndex) break;
      var victim = sorted[idx].rec;
      removedIds.push(victim.id);
      remaining--;
      totalBytes -= Number(victim.compressedSize) || 0;
    }

    var removed = {};
    removedIds.forEach(function (id) { removed[id] = true; });
    var keepIds = [];
    for (var k = 0; k < sorted.length; k++) {
      if (!removed[sorted[k].rec.id]) keepIds.push(sorted[k].rec.id);
    }
    return {
      removedIds: removedIds,
      keepIds: keepIds,
      pruned: removedIds.length,
      remaining: remaining,
      totalBytes: Math.max(0, totalBytes),
      maxEntries: maxEntries,
      maxBytes: maxBytes
    };
  }

  /**
   * Pure adaptive-threshold calculator. The default threshold starts at 500
   * and adjusts between 250 and 1000 based on how recently the app was opened
   * and IndexedDB quota pressure. More frequent use allows longer retention;
   * long inactivity or quota pressure lowers it.
   */
  function computeAdaptiveThreshold(prevPolicy, now, stats, quotaInfo) {
    now = Number(now) > 0 ? Number(now) : Date.now();
    prevPolicy = prevPolicy || {};
    var previous = Number(prevPolicy.threshold);
    if (!Number.isFinite(previous) || previous <= 0) previous = HISTORY_DEFAULT_PRUNE_THRESHOLD;
    previous = clampInt(previous, HISTORY_MIN_PRUNE_THRESHOLD, HISTORY_LIMIT);
    var lastOpenAt = Number(prevPolicy.lastOpenAt) || 0;
    var usageRatio = 0;
    if (quotaInfo && Number(quotaInfo.quota) > 0) {
      usageRatio = Math.max(0, Math.min(1, (Number(quotaInfo.usage) || 0) / Number(quotaInfo.quota)));
    }
    if (!lastOpenAt) {
      return {
        threshold: HISTORY_DEFAULT_PRUNE_THRESHOLD,
        previousThreshold: previous,
        delta: HISTORY_DEFAULT_PRUNE_THRESHOLD - previous,
        reason: 'initial-default',
        gapDays: null,
        usageRatio: usageRatio
      };
    }
    var gapDays = Math.max(0, (now - lastOpenAt) / DAY_MS);
    var delta = 0;
    var reason = 'steady';
    if (gapDays <= 1) { delta = 50; reason = 'frequently-opened'; }
    else if (gapDays <= 7) { delta = 25; reason = 'recently-opened'; }
    else if (gapDays <= 14) { delta = 0; reason = 'regularly-opened'; }
    else if (gapDays <= 30) { delta = -25; reason = 'less-frequent'; }
    else if (gapDays <= 90) { delta = -50; reason = 'infrequent'; }
    else { delta = -100; reason = 'long-inactive'; }

    if (usageRatio >= 0.85) {
      delta = Math.min(delta, -150);
      reason = 'quota-pressure';
    } else if (usageRatio >= 0.7) {
      delta = Math.min(delta, -75);
      reason = 'quota-watch';
    }
    var next = clampInt(previous + delta, HISTORY_MIN_PRUNE_THRESHOLD, HISTORY_LIMIT);
    return {
      threshold: next,
      previousThreshold: previous,
      delta: next - previous,
      reason: reason,
      gapDays: gapDays,
      usageRatio: usageRatio
    };
  }

  async function estimateStorageQuota() {
    try {
      if (typeof navigator !== 'undefined' && navigator.storage && typeof navigator.storage.estimate === 'function') {
        var est = await navigator.storage.estimate();
        if (est && Number(est.quota) > 0) {
          return {
            usage: Number(est.usage) || 0,
            quota: Number(est.quota) || 0,
            ratio: (Number(est.usage) || 0) / Number(est.quota)
          };
        }
      }
    } catch (error) { /* quota estimate is optional */ }
    return null;
  }

  async function readHistoryMetaValue(key) {
    var db = await open();
    var tx = db.transaction('historyMeta', 'readonly');
    var rec = await requestResult(tx.objectStore('historyMeta').get(key));
    return rec && rec.value !== undefined ? rec.value : null;
  }

  async function writeHistoryMetaValue(key, value) {
    return putRecord('historyMeta', { key: key, value: value, updatedAt: Date.now() });
  }

  function defaultHistoryPolicy() {
    return {
      threshold: HISTORY_DEFAULT_PRUNE_THRESHOLD,
      defaultThreshold: HISTORY_DEFAULT_PRUNE_THRESHOLD,
      minThreshold: HISTORY_MIN_PRUNE_THRESHOLD,
      maxThreshold: HISTORY_LIMIT,
      maxBytes: HISTORY_MAX_BYTES,
      hardMaxBytes: HISTORY_MAX_BYTES,
      lastOpenAt: 0,
      openCount: 0
    };
  }

  async function getHistoryPolicy() {
    var saved = null;
    try { saved = await readHistoryMetaValue(HISTORY_POLICY_KEY); } catch (error) { saved = null; }
    var policy = defaultHistoryPolicy();
    if (saved && typeof saved === 'object') {
      Object.keys(saved).forEach(function (key) { policy[key] = saved[key]; });
    }
    policy.threshold = clampInt(policy.threshold, HISTORY_MIN_PRUNE_THRESHOLD, HISTORY_LIMIT);
    if (!(Number(policy.maxBytes) > 0)) policy.maxBytes = HISTORY_MAX_BYTES;
    policy.maxBytes = Math.min(HISTORY_MAX_BYTES, Number(policy.maxBytes));
    return policy;
  }

  async function getHistoryLastPrune() {
    try {
      var saved = await readHistoryMetaValue(HISTORY_LAST_PRUNE_KEY);
      return saved && typeof saved === 'object' ? saved : null;
    } catch (error) {
      return null;
    }
  }

  async function resolveHistoryLimits(limits) {
    limits = limits || {};
    var policy = null;
    if (!(Number(limits.maxEntries) > 0)) {
      try { policy = await getHistoryPolicy(); } catch (error) { policy = null; }
    }
    var maxEntries = Number(limits.maxEntries) > 0
      ? clampInt(limits.maxEntries, 1, HISTORY_LIMIT)
      : (policy ? clampInt(policy.threshold, HISTORY_MIN_PRUNE_THRESHOLD, HISTORY_LIMIT) : HISTORY_DEFAULT_PRUNE_THRESHOLD);
    var maxBytes = Number(limits.maxBytes) > 0
      ? Math.max(1, Math.floor(Number(limits.maxBytes)))
      : HISTORY_MAX_BYTES;
    return {
      maxEntries: maxEntries,
      maxBytes: maxBytes,
      keepSessionId: limits.keepSessionId || null,
      trigger: limits.trigger || 'manual',
      reason: limits.reason || ''
    };
  }

  async function pruneHistory(db, limits) {
    limits = await resolveHistoryLimits(limits);
    var tx = db.transaction(['history', 'historyData', 'historySessions', 'historyMeta'], 'readwrite');
    var metaStore = tx.objectStore('history');
    var dataStore = tx.objectStore('historyData');
    var sessionStore = tx.objectStore('historySessions');
    var policyStore = tx.objectStore('historyMeta');
    var records = await requestResult(metaStore.getAll()) || [];
    var plan = planHistoryPrune(records, limits);
    var removedSet = {};
    plan.removedIds.forEach(function (id) { removedSet[id] = true; });
    var touchedSessions = {};
    var removedBySession = {};
    records.forEach(function (rec) {
      if (!removedSet[rec.id]) return;
      metaStore.delete(rec.id);
      dataStore.delete(rec.id);
      if (rec.sessionId) {
        touchedSessions[rec.sessionId] = true;
        removedBySession[rec.sessionId] = (removedBySession[rec.sessionId] || 0) + 1;
      }
    });

    // Remove orphaned payloads and metadata left behind by older builds.
    var keepSet = {};
    plan.keepIds.forEach(function (id) { keepSet[id] = true; });
    var dataKeys = await requestResult(dataStore.getAllKeys()) || [];
    dataKeys.forEach(function (key) {
      if (!keepSet[key]) dataStore.delete(key);
    });

    if (plan.pruned > 0) {
      var remainingSessions = {};
      records.forEach(function (rec) {
        if (keepSet[rec.id] && rec.sessionId) remainingSessions[rec.sessionId] = true;
      });
      Object.keys(touchedSessions).forEach(function (sessionId) {
        if (sessionId !== limits.keepSessionId && !remainingSessions[sessionId]) sessionStore.delete(sessionId);
      });
    }

    var summary = {
      at: Date.now(),
      trigger: limits.trigger || 'manual',
      reason: limits.reason || '',
      pruned: plan.pruned,
      deleted: plan.pruned,
      remaining: plan.remaining,
      totalBytes: plan.totalBytes,
      threshold: plan.maxEntries,
      maxBytes: plan.maxBytes,
      keepSessionId: limits.keepSessionId || null
    };
    if (limits.recordPrune !== false) {
      policyStore.put({ key: HISTORY_LAST_PRUNE_KEY, value: summary, updatedAt: summary.at });
    }
    await transactionDone(tx);
    return {
      pruned: summary.pruned,
      totalBytes: summary.totalBytes,
      remaining: summary.remaining,
      threshold: summary.threshold,
      maxBytes: summary.maxBytes,
      lastPrune: summary
    };
  }

  async function runAutoPrune(options) {
    options = options || {};
    var now = Number(options.now) > 0 ? Number(options.now) : Date.now();
    var db = await open();
    var prevPolicy = await getHistoryPolicy();
    var quotas = options.quotaInfo !== undefined ? options.quotaInfo : await estimateStorageQuota();
    var records = await dbGetAll(db, 'history');
    var stats = { count: records.length };
    var decision = computeAdaptiveThreshold(prevPolicy, now, stats, quotas);
    var maxBytes = HISTORY_MAX_BYTES;
    if (quotas && Number(quotas.quota) > 0) {
      // Keep history within a modest fraction of the origin quota so other
      // local data still has room; never exceed the 512 MB hard cap.
      var quotaBudget = Math.max(32 * 1024 * 1024, Math.floor(Number(quotas.quota) * 0.15));
      maxBytes = Math.min(HISTORY_MAX_BYTES, quotaBudget);
    }
    var policy = Object.assign({}, defaultHistoryPolicy(), prevPolicy, {
      threshold: decision.threshold,
      previousThreshold: decision.previousThreshold,
      thresholdDelta: decision.delta,
      thresholdReason: decision.reason,
      maxBytes: maxBytes,
      hardMaxBytes: HISTORY_MAX_BYTES,
      previousOpenAt: Number(prevPolicy.lastOpenAt) || 0,
      lastOpenAt: now,
      openCount: (Number(prevPolicy.openCount) || 0) + 1,
      updatedAt: now
    });
    await writeHistoryMetaValue(HISTORY_POLICY_KEY, policy);
    var prune = await pruneHistory(db, {
      maxEntries: policy.threshold,
      maxBytes: maxBytes,
      keepSessionId: options.keepSessionId || null,
      trigger: options.trigger || 'startup-open',
      reason: decision.reason
    });
    policy.lastPruneAt = prune.lastPrune.at;
    policy.lastPruned = prune.pruned;
    await writeHistoryMetaValue(HISTORY_POLICY_KEY, policy);
    return {
      pruned: prune.pruned,
      remaining: prune.remaining,
      totalBytes: prune.totalBytes,
      threshold: policy.threshold,
      previousThreshold: decision.previousThreshold,
      thresholdDelta: decision.delta,
      thresholdReason: decision.reason,
      gapDays: decision.gapDays,
      maxBytes: maxBytes,
      hardLimit: HISTORY_LIMIT,
      policy: policy,
      lastPrune: prune.lastPrune,
      quotaInfo: quotas || null
    };
  }

  async function putHistorySession(session) {
    var now = Date.now();
    var record = Object.assign({
      id: String(session && session.id ? session.id : ''),
      startedAt: now,
      endedAt: now,
      lastUpdatedAt: now,
      createdAt: now,
      updatedAt: now,
      legacy: false
    }, session || {});
    if (!record.id) throw new Error('ID sesi histori wajib diisi.');
    await putRecord('historySessions', record);
    return record;
  }

  async function getHistorySession(id) {
    var db = await open();
    var tx = db.transaction('historySessions', 'readonly');
    var record = await requestResult(tx.objectStore('historySessions').get(id));
    return record || null;
  }

  async function listHistorySessions() {
    var records = await getAll('historySessions');
    records.sort(function (a, b) {
      var diff = (b.startedAt || 0) - (a.startedAt || 0);
      if (diff) return diff;
      return String(b.id || '').localeCompare(String(a.id || ''));
    });
    return records;
  }

  async function touchHistorySession(id, ts) {
    var when = Number(ts) > 0 ? Number(ts) : Date.now();
    var db = await open();
    var tx = db.transaction('historySessions', 'readwrite');
    var store = tx.objectStore('historySessions');
    var session = await requestResult(store.get(id));
    if (!session) {
      await transactionDone(tx);
      return null;
    }
    session.endedAt = Math.max(Number(session.endedAt) || 0, when);
    session.lastUpdatedAt = Math.max(Number(session.lastUpdatedAt) || 0, when);
    session.updatedAt = Date.now();
    store.put(session);
    await transactionDone(tx);
    return session;
  }

  async function deleteHistorySession(id) {
    var db = await open();
    var tx = db.transaction(['history', 'historyData', 'historySessions'], 'readwrite');
    var metaStore = tx.objectStore('history');
    var dataStore = tx.objectStore('historyData');
    var records = await requestResult(metaStore.getAll());
    var removed = 0;
    records.forEach(function (rec) {
      if (rec.sessionId !== id) return;
      metaStore.delete(rec.id);
      dataStore.delete(rec.id);
      removed++;
    });
    tx.objectStore('historySessions').delete(id);
    await transactionDone(tx);
    return { deletedSnapshots: removed };
  }

  async function pruneEmptyHistorySessions(keepId, maxEmpty) {
    var limit = Number(maxEmpty) > 0 ? Number(maxEmpty) : EMPTY_SESSION_LIMIT;
    var db = await open();
    var records = await dbGetAll(db, 'history');
    var sessions = await dbGetAll(db, 'historySessions');
    var counts = {};
    records.forEach(function (rec) {
      if (rec.sessionId) counts[rec.sessionId] = (counts[rec.sessionId] || 0) + 1;
    });
    var empties = sessions.filter(function (sess) {
      return sess.id !== keepId && !counts[sess.id];
    }).sort(function (a, b) { return (a.startedAt || 0) - (b.startedAt || 0); });
    if (empties.length <= limit) return 0;
    var victims = empties.slice(0, empties.length - limit);
    var tx = db.transaction('historySessions', 'readwrite');
    var store = tx.objectStore('historySessions');
    victims.forEach(function (sess) { store.delete(sess.id); });
    await transactionDone(tx);
    return victims.length;
  }

  async function addHistory(meta, data, limits) {
    var db = await open();
    var buffer = data;
    if (data && !(data instanceof ArrayBuffer)) {
      if (ArrayBuffer.isView(data)) buffer = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
      else buffer = new ArrayBuffer(0);
    }
    var storedBytes = byteSize(buffer);
    var record = Object.assign({}, meta, {
      compressedSize: Number(meta.compressedSize != null ? meta.compressedSize : storedBytes) || storedBytes,
      storedBytes: storedBytes
    });
    var resolved = await resolveHistoryLimits(limits);

    async function writeSnapshot() {
      var tx = db.transaction(['history', 'historyData'], 'readwrite');
      tx.objectStore('history').put(record);
      tx.objectStore('historyData').put({ id: record.id, data: buffer });
      await transactionDone(tx);
    }

    try {
      await writeSnapshot();
    } catch (error) {
      if (!isQuotaError(error)) throw error;
      // Emergency prune then retry once; quota errors get an actionable message.
      await pruneHistory(db, {
        maxEntries: Math.max(1, Math.floor(resolved.maxEntries / 2)),
        maxBytes: Math.max(1024, Math.floor(resolved.maxBytes * 0.75)),
        keepSessionId: resolved.keepSessionId,
        trigger: 'emergency-quota',
        reason: 'QuotaExceededError'
      });
      try {
        await writeSnapshot();
      } catch (retryError) {
        if (isQuotaError(retryError)) throw quotaError(retryError);
        throw retryError;
      }
    }

    var prune = await pruneHistory(db, Object.assign({}, resolved, { trigger: (limits && limits.trigger) || 'add-snapshot' }));
    return {
      record: record,
      pruned: prune.pruned,
      totalBytes: prune.totalBytes,
      remaining: prune.remaining,
      threshold: prune.threshold,
      maxBytes: prune.maxBytes,
      lastPrune: prune.lastPrune
    };
  }

  async function listHistory() {
    var records = await getAll('history');
    records.sort(function (a, b) { return (b.createdAt || 0) - (a.createdAt || 0); });
    return records;
  }

  async function getHistoryRecord(id) {
    var db = await open();
    var tx = db.transaction(['history', 'historyData'], 'readonly');
    var metaReq = tx.objectStore('history').get(id);
    var dataReq = tx.objectStore('historyData').get(id);
    var meta = await requestResult(metaReq);
    var payload = await requestResult(dataReq);
    if (!meta) return null;
    return { meta: meta, data: payload ? payload.data : null };
  }

  async function deleteHistory(id) {
    var db = await open();
    var tx = db.transaction(['history', 'historyData'], 'readwrite');
    tx.objectStore('history').delete(id);
    tx.objectStore('historyData').delete(id);
    await transactionDone(tx);
  }

  async function clearHistory(keepSessionId) {
    var db = await open();
    var tx = db.transaction(['history', 'historyData', 'historySessions'], 'readwrite');
    var metaStore = tx.objectStore('history');
    var dataStore = tx.objectStore('historyData');
    var sessionStore = tx.objectStore('historySessions');
    var records = await requestResult(metaStore.getAll());
    records.forEach(function (rec) {
      metaStore.delete(rec.id);
      dataStore.delete(rec.id);
    });
    var sessions = await requestResult(sessionStore.getAll());
    sessions.forEach(function (sess) {
      if (!keepSessionId || sess.id !== keepSessionId) sessionStore.delete(sess.id);
    });
    await transactionDone(tx);
  }

  async function getHistoryStats() {
    var records = await listHistory();
    var sessions = await listHistorySessions();
    var policy = await getHistoryPolicy();
    var lastPrune = await getHistoryLastPrune();
    var quotaInfo = await estimateStorageQuota();
    var total = 0;
    for (var i = 0; i < records.length; i++) total += Number(records[i].compressedSize) || 0;
    var maxBytes = Math.min(HISTORY_MAX_BYTES, Number(policy.maxBytes) > 0 ? Number(policy.maxBytes) : HISTORY_MAX_BYTES);
    return {
      count: records.length,
      sessionCount: sessions.length,
      totalBytes: total,
      limit: HISTORY_LIMIT,
      hardLimit: HISTORY_LIMIT,
      maxBytes: maxBytes,
      hardMaxBytes: HISTORY_MAX_BYTES,
      defaultThreshold: HISTORY_DEFAULT_PRUNE_THRESHOLD,
      minThreshold: HISTORY_MIN_PRUNE_THRESHOLD,
      threshold: policy.threshold,
      policy: policy,
      lastPrune: lastPrune,
      quota: quotaInfo ? { usage: quotaInfo.usage, quota: quotaInfo.quota, ratio: quotaInfo.ratio } : null,
      quotaWarning: !!(quotaInfo && quotaInfo.quota > 0 && quotaInfo.ratio >= 0.8)
    };
  }

  /* ------------------------------------------------------------------ */
  /* Logs                                                                */
  /* ------------------------------------------------------------------ */
  async function addLog(entry) {
    var db = await open();
    var tx = db.transaction('logs', 'readwrite');
    var store = tx.objectStore('logs');
    var record = {
      ts: entry.ts || Date.now(),
      tag: String(entry.tag || 'INFO'),
      message: String(entry.message || ''),
      tone: entry.tone || 'info'
    };
    var addRequest = store.add(record);
    var id = await requestResult(addRequest);
    record.id = id;
    await transactionDone(tx);
    await pruneLogs(db);
    return record;
  }

  async function pruneLogs(db) {
    var tx = db.transaction('logs', 'readwrite');
    var store = tx.objectStore('logs');
    var keys = await requestResult(store.getAllKeys());
    if (keys && keys.length > LOG_LIMIT) {
      var removeCount = keys.length - LOG_LIMIT;
      for (var i = 0; i < removeCount; i++) store.delete(keys[i]);
    }
    await transactionDone(tx);
  }

  async function getLogs() {
    var records = await getAll('logs');
    records.sort(function (a, b) { return (a.id || 0) - (b.id || 0); });
    return records;
  }

  async function clearLogs() {
    await clearStore('logs');
  }

  /* ------------------------------------------------------------------ */
  /* Session metadata                                                    */
  /* ------------------------------------------------------------------ */
  async function saveSession(record) {
    var data = Object.assign({ key: 'last-import', updatedAt: Date.now() }, record);
    await putRecord('sessions', data);
    return data;
  }

  async function clearSessions() {
    await clearStore('sessions');
  }

  /* ------------------------------------------------------------------ */
  /* Transparency dump for the settings TreeView                         */
  /* ------------------------------------------------------------------ */
  async function dump() {
    var db = await open();
    var names = ['settings', 'logs', 'sessions', 'historySessions', 'history', 'historyData', 'historyMeta'];
    var stores = [];
    for (var i = 0; i < names.length; i++) {
      var name = names[i];
      if (name === 'historyData') {
        // Only keys are needed for the TreeView; never load compressed ArrayBuffers here.
        var db2 = await open();
        var keyTx = db2.transaction('historyData', 'readonly');
        var keys = await requestResult(keyTx.objectStore('historyData').getAllKeys());
        keys.sort();
        stores.push({
          name: name,
          count: keys.length,
          records: keys.map(function (key) {
            return {
              key: String(key),
              value: {
                id: key,
                note: 'Payload snapshot terkompresi tidak dimuat di TreeView.'
              }
            };
          })
        });
        continue;
      }
      var records = await getAll(name);
      records.sort(function (a, b) {
        if (name === 'logs') return (b.id || 0) - (a.id || 0);
        if (name === 'historySessions') return (b.startedAt || 0) - (a.startedAt || 0);
        var ka = name === 'history' || name === 'historyData' ? (a.id || '') : (a.key || '');
        var kb = name === 'history' || name === 'historyData' ? (b.id || '') : (b.key || '');
        if (name === 'history' || name === 'historyData') return kb < ka ? -1 : kb > ka ? 1 : 0;
        return ka < kb ? -1 : ka > kb ? 1 : 0;
      });
      stores.push({
        name: name,
        count: records.length,
        records: records.map(function (rec) {
          if (name === 'historyData') {
            return {
              key: String(rec.id || ''),
              value: {
                id: rec.id,
                storedBytes: rec.data ? byteSize(rec.data) : 0,
                note: 'Payload snapshot terkompresi tidak ditampilkan di TreeView.'
              }
            };
          }
          if (name === 'history' || name === 'historySessions') {
            return { key: String(rec.id || ''), value: rec };
          }
          return {
            key: name === 'logs' ? '#' + rec.id : String(rec.key),
            value: name === 'logs' ? rec : (rec.value || {})
          };
        })
      });
    }
    return {
      name: DB_NAME,
      version: db.version,
      stores: stores
    };
  }

  return {
    DB_NAME: DB_NAME,
    DB_VERSION: DB_VERSION,
    LOG_LIMIT: LOG_LIMIT,
    HISTORY_LIMIT: HISTORY_LIMIT,
    HISTORY_DEFAULT_PRUNE_THRESHOLD: HISTORY_DEFAULT_PRUNE_THRESHOLD,
    HISTORY_MIN_PRUNE_THRESHOLD: HISTORY_MIN_PRUNE_THRESHOLD,
    HISTORY_MAX_BYTES: HISTORY_MAX_BYTES,
    HISTORY_DEFAULT_PRUNE: HISTORY_DEFAULT_PRUNE_THRESHOLD,
    supported: supported,
    open: open,
    readSettings: readSettings,
    saveSettings: saveSettings,
    readAccountList: readAccountList,
    saveAccountList: saveAccountList,
    resetAll: resetAll,
    addLog: addLog,
    getLogs: getLogs,
    clearLogs: clearLogs,
    saveSession: saveSession,
    clearSessions: clearSessions,
    addHistory: addHistory,
    listHistory: listHistory,
    getHistoryRecord: getHistoryRecord,
    deleteHistory: deleteHistory,
    clearHistory: clearHistory,
    getHistoryStats: getHistoryStats,
    pruneHistory: pruneHistory,
    planHistoryPrune: planHistoryPrune,
    computeAdaptiveThreshold: computeAdaptiveThreshold,
    estimateStorageQuota: estimateStorageQuota,
    getHistoryPolicy: getHistoryPolicy,
    getHistoryLastPrune: getHistoryLastPrune,
    runAutoPrune: runAutoPrune,
    putHistorySession: putHistorySession,
    getHistorySession: getHistorySession,
    listHistorySessions: listHistorySessions,
    touchHistorySession: touchHistorySession,
    deleteHistorySession: deleteHistorySession,
    pruneEmptyHistorySessions: pruneEmptyHistorySessions,
    LEGACY_SESSION_ID: LEGACY_SESSION_ID,
    dump: dump
  };
});
