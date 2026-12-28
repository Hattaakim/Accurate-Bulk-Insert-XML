/*
 * AkuratXML compressed backup history coordinator.
 * - Serializes, hashes and gzip-compresses snapshots inside js/history-worker.js.
 * - Stores compressed blobs in IndexedDB via AccurateStorage.
 * - Handles adaptive pruning (up to 1000 snapshots / 512 MB compressed, oldest removed first).
 */
(function (root) {
  'use strict';

  var Storage = root.AccurateStorage || null;
  var worker = null;
  var pending = {};
  var nextId = 1;
  var lastHashByKind = {};
  var lastHash = null;
  var activeSessionId = null;
  var touchTimer = null;
  var touchQueuedAt = 0;
  var lastTouchWriteAt = 0;
  var TOUCH_THROTTLE_MS = 1500;

  function makeId() {
    return 'hist-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
  }

  function makeSessionId() {
    var now = new Date();
    var stamp = now.getFullYear() + ('0' + (now.getMonth() + 1)).slice(-2) + ('0' + now.getDate()).slice(-2) +
      '-' + ('0' + now.getHours()).slice(-2) + ('0' + now.getMinutes()).slice(-2) + ('0' + now.getSeconds()).slice(-2);
    return 'sesi-' + stamp + '-' + Math.random().toString(36).slice(2, 8);
  }

  async function startSession() {
    if (!Storage || !Storage.supported() || !Storage.putHistorySession) return null;
    var now = Date.now();
    var record = {
      id: makeSessionId(),
      startedAt: now,
      endedAt: now,
      lastUpdatedAt: now,
      label: '',
      legacy: false,
      createdAt: now,
      updatedAt: now
    };
    await Storage.putHistorySession(record);
    activeSessionId = record.id;
    clearTimeout(touchTimer);
    touchTimer = null;
    touchQueuedAt = 0;
    lastTouchWriteAt = now;
    if (Storage.pruneEmptyHistorySessions) {
      try { await Storage.pruneEmptyHistorySessions(record.id); } catch (error) { /* ignore */ }
    }
    return record;
  }

  function getActiveSessionId() {
    return activeSessionId;
  }

  function writeSessionTouch(sessionId, timestamp) {
    if (!sessionId || !Storage || !Storage.supported() || !Storage.touchHistorySession) return Promise.resolve(null);
    return Storage.touchHistorySession(sessionId, timestamp).catch(function () { return null; });
  }

  function touchSession(ts, opts) {
    opts = opts || {};
    if (!activeSessionId || !Storage || !Storage.supported() || !Storage.touchHistorySession) return Promise.resolve(null);
    var when = Number(ts) > 0 ? Number(ts) : Date.now();
    if (when > touchQueuedAt) touchQueuedAt = when;
    var sessionId = activeSessionId;
    if (opts.immediate) {
      clearTimeout(touchTimer);
      touchTimer = null;
      var queued = touchQueuedAt;
      touchQueuedAt = 0;
      lastTouchWriteAt = Date.now();
      return writeSessionTouch(sessionId, queued);
    }
    var now = Date.now();
    if (now - lastTouchWriteAt >= TOUCH_THROTTLE_MS) {
      var immediateAt = touchQueuedAt;
      touchQueuedAt = 0;
      lastTouchWriteAt = now;
      return writeSessionTouch(sessionId, immediateAt);
    }
    if (!touchTimer) {
      var delay = Math.max(50, TOUCH_THROTTLE_MS - (now - lastTouchWriteAt));
      touchTimer = setTimeout(function () {
        touchTimer = null;
        var pendingAt = touchQueuedAt;
        touchQueuedAt = 0;
        lastTouchWriteAt = Date.now();
        writeSessionTouch(sessionId, pendingAt);
      }, delay);
    }
    return Promise.resolve(null);
  }

  function ensureWorker() {
    if (worker || typeof Worker === 'undefined') return worker;
    try {
      worker = new Worker('js/history-worker.js');
      worker.onmessage = function (event) {
        var msg = event.data || {};
        var entry = pending[msg.id];
        if (!entry) return;
        delete pending[msg.id];
        if (msg.ok) entry.resolve(msg);
        else entry.reject(new Error(msg.error || 'Pemrosesan histori gagal.'));
      };
      worker.onerror = function (event) {
        if (event && typeof event.preventDefault === 'function') event.preventDefault();
        var keys = Object.keys(pending);
        keys.forEach(function (key) {
          var entry = pending[key];
          delete pending[key];
          entry.reject(new Error('Worker histori mengalami kesalahan.'));
        });
        try { worker.terminate(); } catch (error) { /* ignore */ }
        worker = null;
      };
    } catch (error) {
      worker = null;
    }
    return worker;
  }

  function callWorker(message, transfer) {
    var w = ensureWorker();
    if (!w) {
      return Promise.reject(new Error('Web Worker histori tidak tersedia.'));
    }
    var id = nextId++;
    message.id = id;
    return new Promise(function (resolve, reject) {
      pending[id] = { resolve: resolve, reject: reject };
      try {
        if (transfer && transfer.length) w.postMessage(message, transfer);
        else w.postMessage(message);
      } catch (error) {
        delete pending[id];
        reject(error);
      }
    });
  }

  function hashStringFallback(text) {
    var h1 = 0x811c9dc5;
    var h2 = 0x01000193;
    for (var i = 0; i < text.length; i++) {
      var c = text.charCodeAt(i);
      h1 ^= c;
      h1 = Math.imul(h1, 0x01000193) >>> 0;
      h2 = Math.imul(h2 ^ c, 0x85ebca6b) >>> 0;
    }
    return ('00000000' + h1.toString(16)).slice(-8) + ('00000000' + h2.toString(16)).slice(-8) + '-' + text.length.toString(36);
  }

  async function compressFallback(payload) {
    var json = JSON.stringify(payload);
    var hash = hashStringFallback(json);
    var bytes = new TextEncoder().encode(json);
    var encoding = 'raw';
    var gzipAvailable = typeof CompressionStream !== 'undefined';
    var compressionFallback = !gzipAvailable;
    var data = bytes;
    if (bytes.byteLength >= 64 && gzipAvailable) {
      try {
        var stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream('gzip'));
        var buffer = await new Response(stream).arrayBuffer();
        var compressed = new Uint8Array(buffer);
        if (compressed.byteLength < bytes.byteLength) {
          data = compressed;
          encoding = 'gzip';
          compressionFallback = false;
        }
      } catch (error) { /* stay raw */ }
    }
    var out = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
    return { encoding: encoding, compressionFallback: compressionFallback, data: out, originalSize: bytes.byteLength, compressedSize: out.byteLength, hash: hash };
  }

  async function compressPayload(payload) {
    try {
      var result = await callWorker({ type: 'compress', payload: payload });
      return {
        encoding: result.encoding,
        compressionFallback: !!result.compressionFallback,
        data: result.data,
        originalSize: result.originalSize,
        compressedSize: result.compressedSize,
        hash: result.hash
      };
    } catch (error) {
      return compressFallback(payload);
    }
  }

  async function decompressPayload(encoding, data) {
    if (!data) throw new Error('Data snapshot tidak ditemukan.');
    try {
      // Do not transfer `data`: if the worker fails mid-flight the buffer would be
      // detached and the main-thread fallback below could not read it anymore.
      var result = await callWorker({ type: 'decompress', encoding: encoding || 'raw', data: data });
      return result.payload;
    } catch (error) {
      var bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
      var json;
      if ((encoding || 'raw') === 'gzip') {
        if (typeof DecompressionStream === 'undefined') {
          throw new Error('Browser tidak mendukung dekompresi gzip untuk memulihkan histori.');
        }
        var stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
        var buffer = await new Response(stream).arrayBuffer();
        json = new TextDecoder().decode(buffer);
      } else {
        json = new TextDecoder().decode(bytes);
      }
      return JSON.parse(json);
    }
  }

  function normalizeLimits(limits) {
    limits = limits || {};
    return {
      maxEntries: Number(limits.maxEntries) > 0 ? Number(limits.maxEntries) : (Storage && Storage.HISTORY_LIMIT) || 50,
      maxBytes: Number(limits.maxBytes) > 0 ? Number(limits.maxBytes) : (Storage && Storage.HISTORY_MAX_BYTES) || 100 * 1024 * 1024,
      keepSessionId: limits.keepSessionId || activeSessionId || null
    };
  }

  async function saveSnapshot(options) {
    options = options || {};
    if (!Storage || !Storage.supported()) {
      return { saved: false, reason: 'unavailable' };
    }
    var kind = options.kind || 'data';
    var payload = options.payload || {};
    var compressed = await compressPayload(payload);
    if (!options.force && lastHashByKind[kind] === compressed.hash) {
      return { saved: false, reason: 'identical', hash: compressed.hash };
    }
    var sessionId = options.sessionId || activeSessionId;
    if (!sessionId) {
      var session = await startSession();
      sessionId = session && session.id ? session.id : null;
    }
    var createdAt = options.createdAt || Date.now();
    var id = makeId();
    var meta = Object.assign({
      id: id,
      sessionId: sessionId,
      createdAt: createdAt,
      kind: kind,
      trigger: options.trigger || 'auto',
      triggerLabel: options.triggerLabel || '',
      hash: compressed.hash,
      encoding: compressed.encoding,
      compressionFallback: !!compressed.compressionFallback,
      originalSize: compressed.originalSize,
      compressedSize: compressed.compressedSize,
      source: options.source || { type: 'none', name: '', rowCount: 0 },
      summary: options.summary || {},
      verification: options.verification || {},
      xml: options.xmlMeta || { created: false },
      accurate: options.accurate || {}
    });
    if (options.accountList) meta.accountList = options.accountList;
    var result = await Storage.addHistory(meta, compressed.data, normalizeLimits(options.limits));
    lastHashByKind[kind] = compressed.hash;
    if (kind === 'data') lastHash = compressed.hash;
    if (sessionId && Storage.touchHistorySession) {
      try { await Storage.touchHistorySession(sessionId, createdAt); } catch (error) { /* ignore */ }
    }
    return {
      saved: true,
      record: result.record,
      pruned: result.pruned,
      totalBytes: result.totalBytes,
      remaining: result.remaining,
      threshold: result.threshold,
      maxBytes: result.maxBytes,
      lastPrune: result.lastPrune
    };
  }

  async function listSnapshots() {
    if (!Storage || !Storage.supported()) return [];
    return Storage.listHistory();
  }

  async function listSessions() {
    if (!Storage || !Storage.supported() || !Storage.listHistorySessions) return [];
    return Storage.listHistorySessions();
  }

  async function getSnapshotDetail(id) {
    if (!Storage || !Storage.supported()) throw new Error('IndexedDB tidak tersedia.');
    var record = await Storage.getHistoryRecord(id);
    if (!record) throw new Error('Snapshot histori tidak ditemukan.');
    var payload = await decompressPayload(record.meta.encoding, record.data);
    return { meta: record.meta, payload: payload };
  }

  async function deleteSnapshot(id) {
    if (!Storage || !Storage.supported()) return;
    await Storage.deleteHistory(id);
    await seedLastHash();
  }

  async function deleteSession(id) {
    if (!Storage || !Storage.supported() || !Storage.deleteHistorySession) return { deletedSnapshots: 0 };
    var result = await Storage.deleteHistorySession(id);
    if (id === activeSessionId) {
      activeSessionId = null;
      await startSession();
    }
    await seedLastHash();
    return result;
  }

  async function clearSnapshots(keepSessionId) {
    if (!Storage || !Storage.supported()) return;
    var keep = keepSessionId === undefined ? activeSessionId : keepSessionId;
    await Storage.clearHistory(keep);
    lastHash = null;
    lastHashByKind = {};
  }

  async function stats() {
    if (!Storage || !Storage.supported()) {
      return {
        count: 0, sessionCount: 0, totalBytes: 0, limit: 1000, hardLimit: 1000,
        maxBytes: 512 * 1024 * 1024, defaultThreshold: 500, threshold: 500
      };
    }
    return Storage.getHistoryStats();
  }

  async function seedLastHash() {
    try {
      var list = await listSnapshots();
      lastHashByKind = {};
      lastHash = null;
      for (var i = 0; i < (list || []).length; i++) {
        var rec = list[i];
        if (!rec || !rec.hash) continue;
        var kind = rec.kind || 'data';
        if (!Object.prototype.hasOwnProperty.call(lastHashByKind, kind)) lastHashByKind[kind] = rec.hash;
        if (kind === 'data' && !lastHash) lastHash = rec.hash;
      }
    } catch (error) { /* ignore */ }
  }

  function resetHash() {
    lastHash = null;
    lastHashByKind = {};
  }

  root.AccurateHistory = {
    LIMITS: {
      maxEntries: (Storage && Storage.HISTORY_LIMIT) || 1000,
      maxBytes: (Storage && Storage.HISTORY_MAX_BYTES) || 512 * 1024 * 1024
    },
    saveSnapshot: saveSnapshot,
    listSnapshots: listSnapshots,
    listSessions: listSessions,
    startSession: startSession,
    getActiveSessionId: getActiveSessionId,
    touchSession: touchSession,
    getSnapshotDetail: getSnapshotDetail,
    deleteSnapshot: deleteSnapshot,
    deleteSession: deleteSession,
    clearSnapshots: clearSnapshots,
    stats: stats,
    seedLastHash: seedLastHash,
    resetHash: resetHash,
    _compressPayload: compressPayload,
    _decompressPayload: decompressPayload
  };
})(typeof window !== 'undefined' ? window : self);
