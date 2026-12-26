/*
 * AkuratXML History Worker
 * Offloads snapshot JSON serialization, hashing, gzip compression and decompression
 * from the main thread so large backups never freeze the UI.
 */
'use strict';

function toBytes(value) {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  return new Uint8Array(0);
}

async function gzipBytes(bytes) {
  if (typeof CompressionStream === 'undefined') return null;
  try {
    var stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream('gzip'));
    var buffer = await new Response(stream).arrayBuffer();
    return new Uint8Array(buffer);
  } catch (error) {
    return null;
  }
}

async function gunzipBytes(bytes) {
  if (typeof DecompressionStream === 'undefined') {
    throw new Error('Browser tidak mendukung Dekompresi gzip untuk memulihkan histori.');
  }
  var stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
  var buffer = await new Response(stream).arrayBuffer();
  return new Uint8Array(buffer);
}

function hashString(text) {
  var h1 = 0x811c9dc5;
  var h2 = 0x01000193;
  var len = text.length;
  for (var i = 0; i < len; i++) {
    var c = text.charCodeAt(i);
    h1 ^= c;
    h1 = Math.imul(h1, 0x01000193) >>> 0;
    h2 = Math.imul(h2 ^ c, 0x85ebca6b) >>> 0;
  }
  return ('00000000' + h1.toString(16)).slice(-8) + ('00000000' + h2.toString(16)).slice(-8) + '-' + len.toString(36);
}

async function handleCompress(msg) {
  var json;
  try {
    json = JSON.stringify(msg.payload);
  } catch (error) {
    throw new Error('Snapshot tidak dapat diserialisasi: ' + (error && error.message ? error.message : String(error)));
  }
  if (json === undefined) json = 'null';
  var hash = msg.hashSource ? hashString(msg.hashSource) : hashString(json);
  var bytes = new TextEncoder().encode(json);
  var originalSize = bytes.length;
  var gzipAvailable = typeof CompressionStream !== 'undefined';
  var compressed = await gzipBytes(bytes);
  var encoding = 'raw';
  var compressionFallback = !gzipAvailable;
  var data = bytes;
  if (compressed && compressed.byteLength < bytes.byteLength) {
    data = compressed;
    encoding = 'gzip';
    compressionFallback = false;
  }
  var out = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
  self.postMessage({
    id: msg.id,
    ok: true,
    encoding: encoding,
    compressionFallback: compressionFallback,
    gzipAvailable: gzipAvailable,
    data: out,
    originalSize: originalSize,
    compressedSize: out.byteLength,
    hash: hash,
    jsonSize: json.length
  }, [out]);
}

async function handleDecompress(msg) {
  var bytes = toBytes(msg.data);
  var json;
  if (msg.encoding === 'gzip') {
    var inflated = await gunzipBytes(bytes);
    json = new TextDecoder().decode(inflated);
  } else {
    json = new TextDecoder().decode(bytes);
  }
  var payload = JSON.parse(json);
  self.postMessage({ id: msg.id, ok: true, payload: payload });
}

self.onmessage = function (event) {
  var msg = event.data || {};
  var task = msg.type === 'compress' ? handleCompress(msg) : (msg.type === 'decompress' ? handleDecompress(msg) : Promise.resolve());
  task.catch(function (error) {
    self.postMessage({
      id: msg.id,
      ok: false,
      error: error && error.message ? error.message : String(error)
    });
  });
};
