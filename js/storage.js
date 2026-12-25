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
  var DB_VERSION = 1;
  var LOG_LIMIT = 250;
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
      };
      request.onsuccess = function () { resolve(request.result); };
      request.onerror = function () { reject(request.error || new Error('Gagal membuka IndexedDB.')); };
      request.onblocked = function () { reject(new Error('IndexedDB diblokir oleh tab lain.')); };
    }).catch(function (error) {
      dbPromise = null;
      throw error;
    });
    return dbPromise;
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
      updatedAt: Math.max(app.updatedAt || 0, branch.updatedAt || 0, identities.updatedAt || 0)
    };
  }

  async function resetAll() {
    var db = await open();
    var tx = db.transaction(['settings', 'logs', 'sessions'], 'readwrite');
    tx.objectStore('settings').clear();
    tx.objectStore('logs').clear();
    tx.objectStore('sessions').clear();
    await transactionDone(tx);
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
    var names = ['settings', 'logs', 'sessions'];
    var stores = [];
    for (var i = 0; i < names.length; i++) {
      var name = names[i];
      var records = await getAll(name);
      records.sort(function (a, b) {
        if (name === 'logs') return (b.id || 0) - (a.id || 0);
        var ka = a.key || '';
        var kb = b.key || '';
        return ka < kb ? -1 : ka > kb ? 1 : 0;
      });
      stores.push({
        name: name,
        count: records.length,
        records: records.map(function (rec) {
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
    supported: supported,
    open: open,
    readSettings: readSettings,
    saveSettings: saveSettings,
    resetAll: resetAll,
    addLog: addLog,
    getLogs: getLogs,
    clearLogs: clearLogs,
    saveSession: saveSession,
    clearSessions: clearSessions,
    dump: dump
  };
});
