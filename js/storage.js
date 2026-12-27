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
  var DB_VERSION = 3;
  var LOG_LIMIT = 250;
  var HISTORY_LIMIT = 50;
  var HISTORY_MAX_BYTES = 100 * 1024 * 1024;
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
    var tx = db.transaction(['settings', 'logs', 'sessions', 'history', 'historyData', 'historySessions'], 'readwrite');
    tx.objectStore('settings').clear();
    tx.objectStore('logs').clear();
    tx.objectStore('sessions').clear();
    tx.objectStore('history').clear();
    tx.objectStore('historyData').clear();
    tx.objectStore('historySessions').clear();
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

  async function pruneHistory(db, limits) {
    var maxEntries = (limits && limits.maxEntries) || HISTORY_LIMIT;
    var maxBytes = (limits && limits.maxBytes) || HISTORY_MAX_BYTES;
    var tx = db.transaction(['history', 'historyData', 'historySessions'], 'readwrite');
    var metaStore = tx.objectStore('history');
    var dataStore = tx.objectStore('historyData');
    var sessionStore = tx.objectStore('historySessions');
    var records = await requestResult(metaStore.getAll());
    records.sort(function (a, b) { return (a.createdAt || 0) - (b.createdAt || 0); });
    var total = 0;
    for (var i = 0; i < records.length; i++) total += Number(records[i].compressedSize) || 0;
    var pruned = 0;
    var idx = 0;
    var touchedSessions = {};
    while (idx < records.length && (records.length - idx > maxEntries || total > maxBytes)) {
      var victim = records[idx];
      metaStore.delete(victim.id);
      dataStore.delete(victim.id);
      if (victim.sessionId) touchedSessions[victim.sessionId] = true;
      total -= Number(victim.compressedSize) || 0;
      pruned++;
      idx++;
    }
    if (pruned > 0) {
      var keepSessionId = limits && limits.keepSessionId;
      var remainingSessions = {};
      for (var r = idx; r < records.length; r++) {
        if (records[r].sessionId) remainingSessions[records[r].sessionId] = true;
      }
      Object.keys(touchedSessions).forEach(function (sessionId) {
        if (sessionId !== keepSessionId && !remainingSessions[sessionId]) sessionStore.delete(sessionId);
      });
    }
    await transactionDone(tx);
    return { pruned: pruned, totalBytes: total, remaining: records.length - pruned };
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
    var tx = db.transaction(['history', 'historyData'], 'readwrite');
    tx.objectStore('history').put(record);
    tx.objectStore('historyData').put({ id: record.id, data: buffer });
    await transactionDone(tx);
    var prune = await pruneHistory(db, limits);
    return { record: record, pruned: prune.pruned, totalBytes: prune.totalBytes, remaining: prune.remaining };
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
    var total = 0;
    for (var i = 0; i < records.length; i++) total += Number(records[i].compressedSize) || 0;
    return {
      count: records.length,
      sessionCount: sessions.length,
      totalBytes: total,
      limit: HISTORY_LIMIT,
      maxBytes: HISTORY_MAX_BYTES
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
    var names = ['settings', 'logs', 'sessions', 'historySessions', 'history', 'historyData'];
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
    HISTORY_MAX_BYTES: HISTORY_MAX_BYTES,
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
