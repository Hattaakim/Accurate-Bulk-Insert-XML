/*
 * AkuratXML Web Worker
 * - Reads XLSX/XLS (SheetJS, dense mode) and CSV/TSV (custom parser) entirely in the browser.
 * - Validates rows and groups them by JV_NUMBER using AccurateCore.
 * - Generates batched Accurate 5 XML and packages it into a ZIP with built-in streams.
 * The main thread only receives small status messages, sample rows, and the finished Blob.
 */
'use strict';

importScripts('../vendor/xlsx.full.min.js', './core.js');

var Core = self.AccurateCore;
var encoder = new TextEncoder();
var dataset = null;
var sourceMeta = null;
var cancelRequested = false;

function cancelledError() {
  var error = new Error('Proses dibatalkan oleh pengguna.');
  error.code = 'CANCELLED';
  return error;
}

function yieldToEventLoop() {
  return new Promise(function (resolve) { setTimeout(resolve, 0); });
}

/* ------------------------------------------------------------------ */
/* Demo data                                                           */
/* ------------------------------------------------------------------ */
var DEMO_ROWS = [
  ['BM/BCA-713/26/11099', '2026-11-28', '2811/FTSCY/WS95051 43944900.00 2169/INV/SIJM/VIII 2026 PCM KABEL INDONESI', '1000.03.02', 43944900, 0, '', '', 'IDR', 1],
  ['BM/BCA-713/26/11099', '2026-11-28', '2811/FTSCY/WS95051 43944900.00 2169/INV/SIJM/VIII 2026 PCM KABEL INDONESI', '2000.02', 0, 43944900, '1000', '', 'IDR', 1],
  ['BM/BCA-713/26/11102', '2026-11-30', 'SETORAN TUNAI', '1000.03.02', 100000000, 0, '', '', 'IDR', 1],
  ['BM/BCA-713/26/11102', '2026-11-30', 'SETORAN TUNAI', '3000', 0, 100000000, '', '', 'IDR', 1],
  ['BKK/2026/1105', 46357, 'Biaya operasional & internet <Desember> "Kantor"', '6100.01', 1250000, 0, '', 'Tagihan internet & telepon', 'IDR', 1],
  ['BKK/2026/1105', 46357, 'Biaya operasional & internet <Desember> "Kantor"', '6200.02', 375000, 0, '', 'ATK & perlengkapan kantor', 'IDR', 1],
  ['BKK/2026/1105', 46357, 'Biaya operasional & internet <Desember> "Kantor"', '1000.01', 0, 1625000, '', '', 'IDR', 1],
  ['INV/2026/11/0042', '2026-12-01', 'Penjualan jasa konsultasi - PT Nusantara', '1200.01', 25500000, 0, '', 'Piutang usaha PT Nusantara', 'IDR', 1],
  ['INV/2026/11/0042', '2026-12-01', 'Penjualan jasa konsultasi - PT Nusantara', '4000.01', 0, 25500000, '', '', 'IDR', 1],
  ['BM/USD/26/0087', '2026-12-02', 'Pembayaran vendor luar negeri (USD)', '2000.03', 201250000, 0, 'VND-007', 'Pelunasan invoice USD', 'USD', 16100],
  ['BM/USD/26/0087', '2026-12-02', 'Pembayaran vendor luar negeri (USD)', '1000.04', 0, 201250000, '', '', 'USD', 16100],
  ['BKM/2026/12/0031', '2026-12-03', 'Penerimaan pelunasan piutang', '1000.01', 18750000, 0, '', 'Pelunasan invoice INV/2026/11/0042', 'IDR', 1],
  ['BKM/2026/12/0031', '2026-12-03', 'Penerimaan pelunasan piutang', '1200.02', 0, 18750000, '', '', 'IDR', 1],
  ['JV/2026/12/0007', '2026-12-04', 'Reklasifikasi biaya dibayar di muka', '6300.01', 4500000, 0, '', 'Asuransi dibayar di muka', 'IDR', 1],
  ['JV/2026/12/0007', '2026-12-04', 'Reklasifikasi biaya dibayar di muka', '1100.05', 0, 4500000, '', '', 'IDR', 1]
];

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */
function post(message) {
  self.postMessage(message);
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes < 0) return '0 B';
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1).replace('.', ',') + ' KB';
  if (bytes < 1024 * 1024 * 1024) return (bytes / (1024 * 1024)).toFixed(1).replace('.', ',') + ' MB';
  return (bytes / (1024 * 1024 * 1024)).toFixed(2).replace('.', ',') + ' GB';
}

function progress(stage, percent, label, log) {
  var msg = {
    type: 'progress',
    stage: stage,
    percent: Math.max(0, Math.min(100, percent)),
    label: label
  };
  if (log) msg.log = log;
  post(msg);
}

function log(tag, message, tone) {
  return { tag: tag, message: message, tone: tone || 'info' };
}

function isCsvName(name) {
  return /\.(csv|tsv|txt)$/i.test(name || '');
}

function readFileBytes(file, onProgress) {
  if (!file || file.size === 0) return Promise.resolve(new Uint8Array(0));
  if (typeof file.stream !== 'function') {
    return file.arrayBuffer().then(function (buffer) {
      onProgress(1);
      return new Uint8Array(buffer);
    });
  }
  var reader = file.stream().getReader();
  var chunks = [];
  var loaded = 0;
  var lastTick = 0;
  return (function pump() {
    return reader.read().then(function (step) {
      if (step.done) {
        var out = new Uint8Array(loaded);
        var offset = 0;
        for (var i = 0; i < chunks.length; i++) {
          out.set(chunks[i], offset);
          offset += chunks[i].byteLength;
        }
        return out;
      }
      var chunk = step.value instanceof Uint8Array ? step.value : new Uint8Array(step.value);
      chunks.push(chunk);
      loaded += chunk.byteLength;
      var now = Date.now();
      if (now - lastTick >= 80) {
        lastTick = now;
        onProgress(Math.min(1, loaded / file.size));
      }
      return pump();
    });
  })();
}

function decodeText(bytes) {
  if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch (error) {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

function missingColumnsMessage(missing) {
  return 'Kolom wajib tidak ditemukan: ' + missing.join(', ') + '. Gunakan template Excel dari aplikasi ini agar nama kolom sesuai.';
}

/* ------------------------------------------------------------------ */
/* Reading: CSV                                                        */
/* ------------------------------------------------------------------ */
async function parseCsvBytes(bytes, meta) {
  progress('parse', 13, 'Mendekode & membaca CSV...', log('CSV', 'Mendekode file teks dan mendeteksi pemisah kolom...', 'info'));
  var text = decodeText(bytes);
  var ds = Core.createDataset();
  var headerFound = false;
  var headerMap = null;
  var delimiterName = ',';

  progress('validate', 16, 'Membaca & memvalidasi baris...', log('CSV', 'Membaca baris demi baris dan memvalidasi setiap sel...', 'info'));

  var result = Core.parseCsv(
    text,
    function (row, recordNumber) {
      if (!headerFound) {
        var hasContent = false;
        for (var c = 0; c < row.length; c++) {
          if (String(row[c] == null ? '' : row[c]).trim() !== '') { hasContent = true; break; }
        }
        if (!hasContent) return;
        var mapped = Core.mapHeaders(row);
        if (mapped.missing.length) throw new Error(missingColumnsMessage(mapped.missing));
        headerMap = mapped;
        headerFound = true;
        var d = Core.detectDelimiter(text);
        delimiterName = d.delimiter === ';' ? 'titik koma (;)' : d.delimiter === '\t' ? 'tab' : d.delimiter === '|' ? 'pipa (|)' : 'koma (,)';
        return;
      }
      var customerIndex = headerMap.map.CUSTOMER_NO;
      var values = [
        pick(row, headerMap.map.JV_NUMBER),
        pick(row, headerMap.map.TRANS_DATE),
        pick(row, headerMap.map.TRANS_DESCRIPTION),
        pick(row, headerMap.map.GL_ACCOUNT),
        pick(row, headerMap.map.DEBIT),
        pick(row, headerMap.map.CREDIT),
        headerMap.map.VENDOR_NO !== undefined ? pick(row, headerMap.map.VENDOR_NO) : '',
        headerMap.map.LINE_DESCRIPTION !== undefined ? pick(row, headerMap.map.LINE_DESCRIPTION) : '',
        headerMap.map.CURRENCY !== undefined ? pick(row, headerMap.map.CURRENCY) : '',
        headerMap.map.RATE !== undefined ? pick(row, headerMap.map.RATE) : '',
        customerIndex !== undefined ? pick(row, customerIndex) : ''
      ];
      Core.addRow(ds, values, recordNumber);
    },
    function (fraction) {
      // Keep the last few percent for finalization.
      progress('validate', 16 + Math.max(0, Math.min(1, fraction)) * 81, 'Memvalidasi baris CSV...');
    }
  );

  text = null;
  bytes = null;
  if (!headerFound) throw new Error('Baris header tidak ditemukan. File CSV kosong atau tidak memiliki header kolom.');
  if (ds.totalRows === 0) throw new Error('File CSV tidak memiliki baris data di bawah header.');
  progress('validate', 98.5, 'Merapikan hasil validasi...');
  log('CSV', 'Pemisah kolom: ' + delimiterName + ' · ' + Core.formatInteger(ds.totalRows) + ' baris data dibaca.', 'info');
  return { ds: ds, meta: meta, extra: { sheetName: '', delimiter: result.delimiter } };
}

function pick(row, index) {
  var value = row[index];
  return value === undefined || value === null ? '' : value;
}

/* ------------------------------------------------------------------ */
/* Reading: XLSX / XLS                                                 */
/* ------------------------------------------------------------------ */
function cellValue(cell) {
  if (!cell || cell.t === 'z') return '';
  if (cell.t === 'e') return '';
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
  return cell.v === undefined || cell.v === null ? '' : cell.v;
}

function rawRowHasContent(row) {
  if (!row) return false;
  for (var c = 0; c < row.length; c++) {
    var cell = row[c];
    if (!cell || cell.t === 'z') continue;
    var v = cellValue(cell);
    if (typeof v === 'number') return true;
    if (v instanceof Date) return true;
    if (String(v).trim() !== '') return true;
  }
  return false;
}

async function parseXlsxBytes(bytes, meta) {
  progress('parse', 14, 'Membaca struktur workbook Excel...', log('EXCEL', 'Membaca workbook Excel (mode dense) di background worker...', 'info'));
  var wb;
  try {
    wb = XLSX.read(bytes, {
      type: 'array',
      dense: true,
      raw: true,
      cellText: false,
      cellNF: false,
      cellDates: false,
      cellStyles: false,
      sheetStubs: false,
      bookVBA: false,
      WTF: false
    });
  } catch (error) {
    throw new Error('File Excel tidak dapat dibaca. Pastikan file tidak rusak atau terenkripsi kata sandi.');
  }

  var sheet = null;
  var sheetName = '';
  for (var s = 0; s < wb.SheetNames.length; s++) {
    var candidate = wb.Sheets[wb.SheetNames[s]];
    if (candidate && candidate['!data'] && candidate['!data'].length) {
      sheet = candidate;
      sheetName = wb.SheetNames[s];
      break;
    }
  }
  if (!sheet) throw new Error('Workbook tidak memiliki sheet berisi data.');

  var rows = sheet['!data'];
  var date1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
  var headerIndex = -1;
  for (var r = 0; r < rows.length; r++) {
    if (rawRowHasContent(rows[r])) { headerIndex = r; break; }
  }
  if (headerIndex < 0) throw new Error('Sheet "' + sheetName + '" kosong.');

  var headerRow = rows[headerIndex];
  var rawHeaders = [];
  for (var hc = 0; hc < headerRow.length; hc++) rawHeaders.push(Core.toText(cellValue(headerRow[hc])));
  var mapped = Core.mapHeaders(rawHeaders);
  if (mapped.missing.length) throw new Error(missingColumnsMessage(mapped.missing));

  var ds = Core.createDataset({ date1904: date1904 });
  var firstData = headerIndex + 1;
  var span = Math.max(1, rows.length - firstData);
  var step = Math.max(1, Math.floor(span / 120));
  var colMap = mapped.map;
  var customerIndex = colMap.CUSTOMER_NO;
  var jvCol = colMap.JV_NUMBER;
  var dateCol = colMap.TRANS_DATE;
  var descCol = colMap.TRANS_DESCRIPTION;
  var accCol = colMap.GL_ACCOUNT;
  var debitCol = colMap.DEBIT;
  var creditCol = colMap.CREDIT;
  var vendorCol = colMap.VENDOR_NO;
  var lineDescCol = colMap.LINE_DESCRIPTION;
  var currCol = colMap.CURRENCY;
  var rateCol = colMap.RATE;

  progress('validate', 36, 'Memvalidasi ' + Core.formatInteger(span) + ' baris...', log('EXCEL', 'Sheet "' + sheetName + '" · ' + Core.formatInteger(span) + ' baris kandidat. Memvalidasi...', 'info'));

  for (var i = firstData; i < rows.length; i++) {
    var row = rows[i];
    if (row) {
      var values = [
        cellValue(row[jvCol]),
        cellValue(row[dateCol]),
        cellValue(row[descCol]),
        cellValue(row[accCol]),
        cellValue(row[debitCol]),
        cellValue(row[creditCol]),
        vendorCol !== undefined ? cellValue(row[vendorCol]) : '',
        lineDescCol !== undefined ? cellValue(row[lineDescCol]) : '',
        currCol !== undefined ? cellValue(row[currCol]) : '',
        rateCol !== undefined ? cellValue(row[rateCol]) : '',
        customerIndex !== undefined ? cellValue(row[customerIndex]) : ''
      ];
      Core.addRow(ds, values, i + 1);
    } else {
      ds.skippedRows++;
    }
    var processed = i - firstData + 1;
    if (processed % step === 0 || processed === span) {
      progress('validate', 36 + (processed / span) * 62, 'Memvalidasi baris ' + Core.formatInteger(processed) + ' / ' + Core.formatInteger(span) + '...');
    }
  }

  // Release the (potentially very large) workbook references before finalizing.
  rows = null;
  sheet = null;
  wb = null;
  bytes = null;

  if (ds.totalRows === 0) throw new Error('Sheet "' + sheetName + '" tidak memiliki baris data di bawah header.');
  progress('validate', 98.5, 'Merapikan hasil validasi...');
  return { ds: ds, meta: meta, extra: { sheetName: sheetName, date1904: date1904 } };
}

/* ------------------------------------------------------------------ */
/* Message handlers                                                    */
/* ------------------------------------------------------------------ */
async function handleParseFile(msg) {
  cancelRequested = false;
  dataset = null;
  sourceMeta = null;
  var file = msg.file;
  if (!file) throw new Error('File tidak ditemukan.');
  if (file.size === 0) throw new Error('File kosong (0 byte).');
  var name = file.name || 'data';
  var size = file.size;
  progress('read', 0, 'Membaca file...', log('BACA', 'Membaca "' + name + '" (' + formatBytes(size) + ')...', 'info'));

  var bytes = await readFileBytes(file, function (fraction) {
    progress('read', Math.max(0.5, fraction * 11), 'Membaca file ' + Math.round(fraction * 100) + '%...');
  });
  progress('read', 12, 'File selesai dibaca.', log('BACA', 'File selesai dibaca (' + formatBytes(size) + ').', 'info'));

  var csv = isCsvName(name) || msg.forceCsv;
  if (!csv && bytes.length >= 2) {
    // Sniff text files even when the extension is unusual.
    var isZip = bytes[0] === 0x50 && bytes[1] === 0x4B;
    var isOle = bytes[0] === 0xD0 && bytes[1] === 0xCF;
    if (!isZip && !isOle && !/\.(xlsx|xlsm|xlsb|xls)$/i.test(name)) {
      var sample = '';
      try { sample = decodeText(bytes.subarray(0, Math.min(bytes.length, 2048))); } catch (e) { sample = ''; }
      if (sample.indexOf('\u0000') === -1) csv = true;
    }
  }

  var meta = { name: name, size: size, type: csv ? 'csv' : 'excel', sheetName: '', delimiter: '' };
  var result;
  if (csv) {
    result = await parseCsvBytes(bytes, meta);
  } else if (/\.xls$/i.test(name) && bytes[0] !== 0xD0 && bytes[1] !== 0xCF) {
    // .xls can also be an XML/HTML spreadsheet exported by some systems; SheetJS handles those too.
    result = await parseXlsxBytes(bytes, meta);
  } else {
    result = await parseXlsxBytes(bytes, meta);
  }

  dataset = result.ds;
  sourceMeta = result.meta;
  if (result.extra.sheetName) sourceMeta.sheetName = result.extra.sheetName;
  if (result.extra.delimiter) sourceMeta.delimiter = result.extra.delimiter;

  var summary = Core.finalizeDataset(dataset);
  summary.source = sourceMeta;
  summary.date1904 = dataset.date1904;
  summary.previewTotal = dataset.allRows.length;

  var validationTone = summary.errorCount === 0 ? 'ok' : (summary.validJvs > 0 ? 'warn' : 'error');
  var validationMessage = Core.formatInteger(summary.totalRows) + ' baris · ' + Core.formatInteger(summary.totalJvs) + ' JV · ' +
    (summary.errorCount === 0
      ? 'semua JV seimbang dan valid.'
      : Core.formatInteger(summary.errorCount) + ' error ditemukan' + (summary.validJvs > 0 ? ' (' + Core.formatInteger(summary.validJvs) + ' JV tetap valid).' : '.'));
  progress('validate', 100, 'Validasi selesai.', log('VALIDASI', validationMessage, validationTone));

  post({
    type: 'parsed',
    summary: summary,
    previewRows: dataset.sampleRows,
    errors: dataset.errors
  });
}

async function handleLoadDemo() {
  cancelRequested = false;
  dataset = null;
  sourceMeta = null;
  progress('read', 25, 'Menyiapkan data contoh...', log('DEMO', 'Memuat data contoh: 7 JV / 15 baris akun.', 'info'));
  var ds = Core.createDataset();
  for (var i = 0; i < DEMO_ROWS.length; i++) Core.addRow(ds, DEMO_ROWS[i], i + 2);
  var meta = { name: 'contoh_jurnal_2026.csv', size: 0, type: 'demo', sheetName: '', delimiter: ';' };
  progress('validate', 70, 'Memvalidasi data contoh...');
  dataset = ds;
  sourceMeta = meta;
  var summary = Core.finalizeDataset(ds);
  summary.source = meta;
  summary.date1904 = ds.date1904;
  summary.previewTotal = ds.allRows.length;
  progress('validate', 100, 'Validasi selesai.', log('VALIDASI', Core.formatInteger(summary.totalRows) + ' baris · ' + Core.formatInteger(summary.totalJvs) + ' JV · semua seimbang dan valid.', 'ok'));
  post({
    type: 'parsed',
    summary: summary,
    previewRows: ds.sampleRows,
    errors: ds.errors
  });
}

function handlePreview(msg) {
  var xml = '';
  if (dataset) {
    try { xml = Core.buildPreviewXml(dataset, msg.config, 2); } catch (error) { xml = ''; }
  }
  post({ type: 'preview', reqId: msg.reqId, xml: xml });
}

function handlePreviewRows(msg) {
  var total = dataset && dataset.allRows ? dataset.allRows.length : 0;
  var rows = dataset ? Core.previewRowsSlice(dataset, msg.offset, msg.limit) : [];
  post({ type: 'previewRows', reqId: msg.reqId, offset: Number(msg.offset) || 0, rows: rows, total: total });
}

/* ------------------------------------------------------------------ */
/* ZIP helpers (STORE + optional raw DEFLATE per file)                 */
/* ------------------------------------------------------------------ */
var CRC_TABLE = (function () {
  var table = new Uint32Array(256);
  for (var n = 0; n < 256; n++) {
    var c = n;
    for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  var crc = 0xFFFFFFFF;
  for (var i = 0; i < bytes.length; i++) {
    crc = (crc >>> 8) ^ CRC_TABLE[(crc ^ bytes[i]) & 0xFF];
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

async function compressBytes(bytes) {
  if (bytes.byteLength < 64 || typeof CompressionStream === 'undefined' || typeof Blob === 'undefined' || typeof Blob.prototype.stream !== 'function') {
    return { data: bytes, method: 0 };
  }
  try {
    var stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream('deflate-raw'));
    var buffer = await new Response(stream).arrayBuffer();
    var compressed = new Uint8Array(buffer);
    if (compressed.byteLength < bytes.byteLength) return { data: compressed, method: 8 };
  } catch (error) {
    // Fall back to STORE when deflate-raw is unavailable.
  }
  return { data: bytes, method: 0 };
}

function zipLocalHeader(nameBytes, method, time, date, crc, compSize, uncompSize) {
  var header = new Uint8Array(30 + nameBytes.length);
  var v = new DataView(header.buffer);
  v.setUint32(0, 0x04034B50, true);
  v.setUint16(4, 20, true);
  v.setUint16(6, 0x0800, true); // UTF-8 file names
  v.setUint16(8, method, true);
  v.setUint16(10, time, true);
  v.setUint16(12, date, true);
  v.setUint32(14, crc, true);
  v.setUint32(18, compSize, true);
  v.setUint32(22, uncompSize, true);
  v.setUint16(26, nameBytes.length, true);
  v.setUint16(28, 0, true);
  header.set(nameBytes, 30);
  return header;
}

function zipCentralHeader(nameBytes, method, time, date, crc, compSize, uncompSize, offset) {
  var header = new Uint8Array(46 + nameBytes.length);
  var v = new DataView(header.buffer);
  v.setUint32(0, 0x02014B50, true);
  v.setUint16(4, 20, true);
  v.setUint16(6, 20, true);
  v.setUint16(8, 0x0800, true);
  v.setUint16(10, method, true);
  v.setUint16(12, time, true);
  v.setUint16(14, date, true);
  v.setUint32(16, crc, true);
  v.setUint32(20, compSize, true);
  v.setUint32(24, uncompSize, true);
  v.setUint16(28, nameBytes.length, true);
  v.setUint16(30, 0, true);
  v.setUint16(32, 0, true);
  v.setUint16(34, 0, true);
  v.setUint16(36, 0, true);
  v.setUint32(38, 0, true);
  v.setUint32(42, offset, true);
  header.set(nameBytes, 46);
  return header;
}

function dosDateTime(date) {
  var year = Math.max(1980, date.getFullYear());
  return {
    time: (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2),
    date: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate()
  };
}

function timestampName(date) {
  function p(n) { return n < 10 ? '0' + n : String(n); }
  return date.getFullYear() + p(date.getMonth() + 1) + p(date.getDate()) + '-' + p(date.getHours()) + p(date.getMinutes()) + p(date.getSeconds());
}

async function handleGenerate(msg) {
  cancelRequested = false;
  if (!dataset) throw new Error('Belum ada data yang dimuat.');
  var startedAt = Date.now();
  var cfg = Core.sanitizeConfig(msg.config);

  if (dataset.errorCount > 0 && !cfg.skipInvalid) {
    throw new Error('Masih ada ' + Core.formatInteger(dataset.errorCount) + ' error. Perbaiki file atau aktifkan opsi "Lewati JV bermasalah" sebelum ekspor.');
  }
  var valid = Core.getValidGroups(dataset, cfg.skipInvalid);
  if (!valid.length) throw new Error('Tidak ada JV valid yang dapat diekspor.');
  var skipped = dataset.groups.length - valid.length;
  var batchCount = Math.ceil(valid.length / cfg.maxJv);
  if (batchCount > 65535) {
    throw new Error('Jumlah file XML (' + Core.formatInteger(batchCount) + ' batch) melebihi batas arsip ZIP. Naikkan "Maksimal JV per File".');
  }
  var width = Math.max(3, String(batchCount).length);
  var now = new Date();
  var stamp = dosDateTime(now);
  var headerXml = Core.buildXmlHeader(cfg);

  progress('xml', 1, 'Menyiapkan batch XML...', log('MULAI', 'Mengekspor ' + Core.formatInteger(valid.length) + ' JV ke ' + Core.formatInteger(batchCount) + ' file XML' +
    (skipped ? ' (' + Core.formatInteger(skipped) + ' JV bermasalah dilewati)' : '') + '.', 'info'));

  var zipParts = [];
  var centralParts = [];
  var offset = 0;
  var totalXmlBytes = 0;
  var totalArchiveBytes = 0;
  var lastTick = 0;

  for (var b = 0; b < batchCount; b++) {
    // Yield between batches so a "cancel" message can be handled promptly.
    await yieldToEventLoop();
    if (cancelRequested) throw cancelledError();

    var start = b * cfg.maxJv;
    var end = Math.min(valid.length, start + cfg.maxJv);
    var batchSize = end - start;
    var xmlChunks = [headerXml];

    for (var j = start; j < end; j++) {
      xmlChunks.push(Core.buildJvXml(valid[j], cfg.startingId + j));
      var doneInBatch = j - start + 1;
      if (doneInBatch % 512 === 0) {
        await yieldToEventLoop();
        if (cancelRequested) throw cancelledError();
      }
      var current = Date.now();
      if (current - lastTick >= 90 || doneInBatch === batchSize) {
        lastTick = current;
        var frac = doneInBatch / batchSize;
        var pct = 1 + 92 * ((b + frac * 0.86) / batchCount);
        progress('xml', pct, 'Menyusun XML batch ' + (b + 1) + '/' + batchCount + ' · ' + Core.formatInteger(doneInBatch) + '/' + Core.formatInteger(batchSize) + ' JV');
      }
    }
    xmlChunks.push(Core.XML_FOOTER);
    var xmlName = 'batch_' + String(b + 1).padStart(width, '0') + '.xml';
    var bytes = encoder.encode(xmlChunks.join(''));
    xmlChunks = null;

    progress('archive', 1 + 92 * ((b + 0.9) / batchCount), 'Mengompresi ' + xmlName + '...');
    var compressed = await compressBytes(bytes);
    if (cancelRequested) throw cancelledError();
    var checksum = crc32(bytes);

    if (offset + 30 + xmlName.length * 3 + compressed.data.byteLength > 0xFFFFFFFF) {
      throw new Error('Arsip ZIP melebihi batas 4 GB. Kurangi jumlah data atau perkecil "Maksimal JV per File".');
    }

    var nameBytes = encoder.encode(xmlName);
    zipParts.push(
      zipLocalHeader(nameBytes, compressed.method, stamp.time, stamp.date, checksum, compressed.data.byteLength, bytes.byteLength),
      compressed.data
    );
    centralParts.push(
      zipCentralHeader(nameBytes, compressed.method, stamp.time, stamp.date, checksum, compressed.data.byteLength, bytes.byteLength, offset)
    );
    offset += 30 + nameBytes.length + compressed.data.byteLength;
    totalXmlBytes += bytes.byteLength;
    totalArchiveBytes += compressed.data.byteLength;

    progress(
      'archive',
      1 + 92 * ((b + 1) / batchCount),
      'Batch ' + (b + 1) + ' dari ' + batchCount + ' selesai',
      log('BATCH', xmlName + ' · ' + Core.formatInteger(batchSize) + ' JV · ' + formatBytes(bytes.byteLength) + ' → ' + formatBytes(compressed.data.byteLength) + (compressed.method === 8 ? ' (deflate)' : ' (store)'), 'info')
    );

    bytes = null;
    compressed = null;
  }

  progress('finalize', 95, 'Menyusun direktori & arsip ZIP...', log('ZIP', 'Menyusun central directory untuk ' + batchCount + ' file XML...', 'info'));

  var centralSize = 0;
  for (var c = 0; c < centralParts.length; c++) centralSize += centralParts[c].byteLength;
  if (offset + centralSize + 22 > 0xFFFFFFFF) {
    throw new Error('Arsip ZIP melebihi batas 4 GB. Kurangi jumlah data atau perkecil "Maksimal JV per File".');
  }
  var eocd = new Uint8Array(22);
  var ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054B50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, batchCount, true);
  ev.setUint16(10, batchCount, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  var allParts = zipParts.concat(centralParts, [eocd]);
  var blob = new Blob(allParts, { type: 'application/zip' });
  var elapsedMs = Date.now() - startedAt;
  var filename = 'Accurate5_JV_' + timestampName(now) + '.zip';

  progress('finalize', 100, 'Arsip ZIP siap diunduh.', log('SELESAI', 'Arsip ' + filename + ' siap · ' + formatBytes(blob.size) + ' (' + batchCount + ' XML, ' + Core.formatInteger(valid.length) + ' JV) dalam ' + (elapsedMs / 1000).toFixed(2).replace('.', ',') + ' dtk.', 'ok'));

  // Let the final log/progress message reach the main thread before the Blob.
  await new Promise(function (resolve) { setTimeout(resolve, 0); });

  post({
    type: 'generated',
    blob: blob,
    filename: filename,
    zipBytes: blob.size,
    xmlBytes: totalXmlBytes,
    compressedPayloadBytes: totalArchiveBytes,
    batchCount: batchCount,
    jvCount: valid.length,
    skippedJvs: skipped,
    startingId: cfg.startingId,
    endingId: cfg.startingId + valid.length - 1,
    elapsedMs: elapsedMs,
    generatedAt: now.getTime()
  });
}

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */
self.onmessage = function (event) {
  var msg = event.data || {};
  if (msg.type === 'cancel') {
    cancelRequested = true;
    return;
  }
  if (msg.type === 'clear') {
    cancelRequested = false;
    dataset = null;
    sourceMeta = null;
    return;
  }
  if (msg.type === 'parseFile') {
    handleParseFile(msg).catch(function (error) {
      dataset = null;
      post({ type: 'error', phase: 'parse', message: error && error.message ? error.message : String(error) });
    });
  } else if (msg.type === 'loadDemo') {
    handleLoadDemo().catch(function (error) {
      dataset = null;
      post({ type: 'error', phase: 'parse', message: error && error.message ? error.message : String(error) });
    });
  } else if (msg.type === 'preview') {
    handlePreview(msg);
  } else if (msg.type === 'previewRows') {
    handlePreviewRows(msg);
  } else if (msg.type === 'generate') {
    handleGenerate(msg).catch(function (error) {
      if (error && error.code === 'CANCELLED') {
        post({ type: 'cancelled', phase: 'generate' });
      } else {
        post({ type: 'error', phase: 'generate', message: error && error.message ? error.message : String(error) });
      }
    });
  }
};
