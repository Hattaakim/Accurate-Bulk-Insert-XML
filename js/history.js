/*
 * AkuratXML compressed backup history coordinator.
 * - Serializes, hashes and gzip-compresses snapshots inside js/history-worker.js.
 * - Stores compressed blobs in IndexedDB via AccurateStorage.
 * - Handles pruning (max 50 snapshots and 100 MB total compressed size, oldest removed first).
 */
(function (root) {
  'use strict';

  var Storage = root.AccurateStorage || null;
  var worker = null;
  var pending = {};
  var nextId = 1;
  var lastHash = null;

  function makeId() {
    return 'hist-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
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
      maxBytes: Number(limits.maxBytes) > 0 ? Number(limits.maxBytes) : (Storage && Storage.HISTORY_MAX_BYTES) || 100 * 1024 * 1024
    };
  }

  async function saveSnapshot(options) {
    options = options || {};
    if (!Storage || !Storage.supported()) {
      return { saved: false, reason: 'unavailable' };
    }
    var payload = options.payload || {};
    var compressed = await compressPayload(payload);
    if (!options.force && lastHash === compressed.hash) {
      return { saved: false, reason: 'identical', hash: compressed.hash };
    }
    var createdAt = options.createdAt || Date.now();
    var id = makeId();
    var meta = Object.assign({
      id: id,
      createdAt: createdAt,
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
    var result = await Storage.addHistory(meta, compressed.data, normalizeLimits(options.limits));
    lastHash = compressed.hash;
    return {
      saved: true,
      record: result.record,
      pruned: result.pruned,
      totalBytes: result.totalBytes,
      remaining: result.remaining
    };
  }

  async function listSnapshots() {
    if (!Storage || !Storage.supported()) return [];
    return Storage.listHistory();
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
  }

  async function clearSnapshots() {
    if (!Storage || !Storage.supported()) return;
    await Storage.clearHistory();
    lastHash = null;
  }

  async function stats() {
    if (!Storage || !Storage.supported()) return { count: 0, totalBytes: 0, limit: 50, maxBytes: 100 * 1024 * 1024 };
    return Storage.getHistoryStats();
  }

  async function seedLastHash() {
    try {
      var list = await listSnapshots();
      if (list && list.length) lastHash = list[0].hash || null;
    } catch (error) { /* ignore */ }
  }

  function resetHash() {
    lastHash = null;
  }

  root.AccurateHistory = {
    LIMITS: {
      maxEntries: (Storage && Storage.HISTORY_LIMIT) || 50,
      maxBytes: (Storage && Storage.HISTORY_MAX_BYTES) || 100 * 1024 * 1024
    },
    saveSnapshot: saveSnapshot,
    listSnapshots: listSnapshots,
    getSnapshotDetail: getSnapshotDetail,
    deleteSnapshot: deleteSnapshot,
    clearSnapshots: clearSnapshots,
    stats: stats,
    seedLastHash: seedLastHash,
    resetHash: resetHash,
    _compressPayload: compressPayload,
    _decompressPayload: decompressPayload
  };
})(typeof window !== 'undefined' ? window : self);
