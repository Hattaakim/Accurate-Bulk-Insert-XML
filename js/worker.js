/*
 * AkuratXML Web Worker
 * - Reads the official AkuratXML Excel template (.xlsx) entirely in the browser.
 * - Stages parsed rows and validates them only when the user presses "Verifikasi Data".
 * - Generates batched Accurate 5 XML and packages it into a ZIP with built-in streams.
 * The main thread only receives small status messages, preview rows, and the finished Blob.
 */
'use strict';

importScripts('../vendor/xlsx.full.min.js', './core.js');

var Core = self.AccurateCore;
var encoder = new TextEncoder();
var dataset = null;
var pendingFile = null;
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
/* Demo data — mirrors the reference XML attachment                    */
/* ------------------------------------------------------------------ */
var DEMO_ROWS = [
  ['BM/BCA-713/26/11099', '2026-11-28', '2811/FTSCY/WS95051 43944900.00 2169/INV/SIJM/VIII 2026 PCM KABEL INDONESI', '1000.03.02', 43944900, 0, '', '', 'IDR', 1],
  ['BM/BCA-713/26/11099', '2026-11-28', '2811/FTSCY/WS95051 43944900.00 2169/INV/SIJM/VIII 2026 PCM KABEL INDONESI', '2000.02', 0, 43944900, '1000', '', 'IDR', 1],
  ['BM/BCA-713/26/11102', '2026-11-30', 'SETORAN TUNAI', '1000.03.02', 100000000, 0, '', '', 'IDR', 1],
  ['BM/BCA-713/26/11102', '2026-11-30', 'SETORAN TUNAI', '3000', 0, 100000000, '', '', '', 1],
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

function validationProgress(runId, percent, label) {
  post({
    type: 'validationProgress',
    runId: runId,
    percent: Math.max(0, Math.min(100, percent)),
    label: label || 'Memverifikasi data…'
  });
}

function log(tag, message, tone) {
  return { tag: tag, message: message, tone: tone || 'info' };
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

function cellValue(cell) {
  if (!cell || cell.t === 'z') return '';
  if (cell.t === 'e') return '';
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
  return cell.v === undefined || cell.v === null ? '' : cell.v;
}

/**
 * Read Account No. cells defensively. Text cells keep their exact value.
 * Numeric cells are recovered using their Excel number format when possible
 * (for example format "0000" restores 0101), while cells accidentally turned
 * into dates are surfaced in a readable slash format so validation catches them
 * instead of silently treating the date serial as an account code.
 */
function accountCellValue(cell, date1904) {
  if (!cell || cell.t === 'z' || cell.t === 'e') return '';
  if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
    var format = cell.z;
    if (format && format !== 'General' && format !== '@' && XLSX.SSF) {
      if (XLSX.SSF.is_date && XLSX.SSF.is_date(format)) {
        try {
          return XLSX.SSF.format('dd/mm/yyyy', cell.v, { date1904: !!date1904 });
        } catch (error) {
          return String(cell.v);
        }
      }
      try {
        var formatted = XLSX.SSF.format(format, cell.v, { date1904: !!date1904 });
        if (formatted && formatted.charAt(0) !== '#' && !/[Ee][+-]/.test(formatted)) {
          return String(formatted).trim();
        }
      } catch (error) {
        /* fall through to the plain numeric string */
      }
    }
    var plain = String(cell.v);
    if (/[Ee][+-]/.test(plain) && Number.isInteger(cell.v)) {
      try { plain = cell.v.toLocaleString('en-US', { useGrouping: false, maximumFractionDigits: 0 }); } catch (error) { /* keep String(value) */ }
    }
    return plain;
  }
  return Core.toText(cellValue(cell));
}

function pick(row, index) {
  if (index === undefined || index === null) return '';
  var value = row[index];
  return value === undefined || value === null ? '' : value;
}

function templateHeaderError(check) {
  var parts = [];
  if (check.missing.length) parts.push('kolom wajib belum ada: ' + check.missing.join(', '));
  if (check.unknown.length) parts.push('kolom tidak dikenal: ' + check.unknown.join(', '));
  if (check.duplicates.length) parts.push('kolom ganda: ' + check.duplicates.join(', '));
  return 'Format template tidak sesuai (' + parts.join('; ') + '). Gunakan template resmi AkuratXML: sheet "JURNAL" dengan kolom transaksi di baris 1 (Voucher No., Date, Description, DEBIT, CREDIT, VENDOR_NO, Memo, CURRENCY, Nilai Tukar). Account No. kini didefinisikan pada bagian Definisi Nama & Nomor Akun.';
}

function templateError(message, debug) {
  var error = new Error(message);
  error.debug = debug || null;
  return error;
}

/* ------------------------------------------------------------------ */
/* Reading: official Excel template only                               */
/* ------------------------------------------------------------------ */
async function parseTemplateWorkbook(bytes, meta) {
  progress('parse', 14, 'Memeriksa struktur template Excel...', log('EXCEL', 'Membaca workbook Excel (mode dense) dan memeriksa template...', 'info'));
  var wb;
  try {
    wb = XLSX.read(bytes, {
      type: 'array',
      dense: true,
      raw: true,
      cellText: false,
      cellNF: true,
      cellDates: false,
      cellStyles: false,
      sheetStubs: false,
      bookVBA: false,
      WTF: false
    });
  } catch (error) {
    throw templateError('File Excel tidak dapat dibaca. Pastikan file .xlsx tidak rusak atau terenkripsi kata sandi.', {
      fileName: meta.name, size: meta.size, stage: 'read-workbook', reason: error && error.message ? error.message : String(error)
    });
  }

  var sheetName = '';
  var sheet = null;
  for (var s = 0; s < wb.SheetNames.length; s++) {
    if (String(wb.SheetNames[s] || '').trim().toUpperCase() === 'JURNAL') {
      sheetName = wb.SheetNames[s];
      sheet = wb.Sheets[sheetName];
      break;
    }
  }
  if (!sheet) {
    throw templateError('Sheet "JURNAL" tidak ditemukan. Gunakan template resmi AkuratXML dan isi sheet JURNAL tanpa mengganti namanya.', {
      fileName: meta.name, size: meta.size, stage: 'find-sheet', sheetNames: wb.SheetNames.slice()
    });
  }

  var rows = sheet['!data'];
  if (!rows || !rows.length) {
    throw templateError('Sheet "JURNAL" kosong. Isi data mulai baris 2 lalu unggah kembali.', {
      fileName: meta.name, size: meta.size, stage: 'read-rows', sheetName: sheetName
    });
  }
  var headerRow = rows[0];
  if (!headerRow || !headerRow.length) {
    throw templateError('Baris header template di sheet "JURNAL" tidak ditemukan. Gunakan template resmi AkuratXML.', {
      fileName: meta.name, size: meta.size, stage: 'read-header', sheetName: sheetName
    });
  }

  var rawHeaders = [];
  for (var hc = 0; hc < headerRow.length; hc++) rawHeaders.push(Core.toText(cellValue(headerRow[hc])));
  var check = Core.validateTemplateHeaders(rawHeaders);
  if (!check.ok) {
    throw templateError(templateHeaderError(check), {
      fileName: meta.name, size: meta.size, stage: 'validate-header', sheetName: sheetName,
      headers: rawHeaders, missing: check.missing, unknown: check.unknown, duplicates: check.duplicates,
      expected: Core.TEMPLATE_HEADERS
    });
  }

  var date1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
  var colMap = check.map;
  var customerIndex = colMap.CUSTOMER_NO;
  var jvCol = colMap.JV_NUMBER;
  var dateCol = colMap.TRANS_DATE;
  var descCol = colMap.TRANS_DESCRIPTION;
  // Account No. is intentionally not read from the input template anymore;
  // the main thread injects it from the Nama Akun definition before validation.
  var debitCol = colMap.DEBIT;
  var creditCol = colMap.CREDIT;
  var vendorCol = colMap.VENDOR_NO;
  var lineDescCol = colMap.LINE_DESCRIPTION;
  var currCol = colMap.CURRENCY;
  var rateCol = colMap.RATE;

  var dataRows = [];
  var rowNumbers = [];
  var skippedRows = 0;
  var pendingBlankRows = 0;
  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    var values = row ? [
      cellValue(row[jvCol]),
      cellValue(row[dateCol]),
      cellValue(row[descCol]),
      '',
      cellValue(row[debitCol]),
      cellValue(row[creditCol]),
      cellValue(row[vendorCol]),
      cellValue(row[lineDescCol]),
      cellValue(row[currCol]),
      cellValue(row[rateCol]),
      customerIndex !== undefined ? cellValue(row[customerIndex]) : ''
    ] : [];
    if (Core.isBlankRow(values)) {
      pendingBlankRows++;
      continue;
    }
    // Ignore trailing blank rows (including preformatted Account No. cells in
    // the downloaded template); only blank rows between data count as skipped.
    skippedRows += pendingBlankRows;
    pendingBlankRows = 0;
    dataRows.push(values);
    rowNumbers.push(i + 1);
  }

  rows = null;
  sheet = null;
  wb = null;
  bytes = null;

  if (!dataRows.length) {
    throw templateError('Sheet "JURNAL" belum berisi data. Isi mulai baris 2 lalu unggah kembali.', {
      fileName: meta.name, size: meta.size, stage: 'read-data', sheetName: sheetName, headers: rawHeaders
    });
  }
  progress('parse', 30, 'Template valid · ' + Core.formatInteger(dataRows.length) + ' baris siap diverifikasi.', log('EXCEL', 'Template valid: sheet "' + sheetName + '" · ' + Core.formatInteger(dataRows.length) + ' baris data ditemukan.', 'ok'));
  return {
    rows: dataRows,
    rowNumbers: rowNumbers,
    skippedRows: skippedRows,
    date1904: date1904,
    sheetName: sheetName,
    meta: meta
  };
}

async function handleParseFile(msg) {
  cancelRequested = false;
  dataset = null;
  pendingFile = null;
  sourceMeta = null;
  var file = msg.file;
  if (!file) throw templateError('File tidak ditemukan.', { stage: 'read-file' });
  var name = file.name || 'data.xlsx';
  var size = file.size;
  if (size === 0) throw templateError('File kosong (0 byte).', { fileName: name, size: size, stage: 'read-file' });

  if (!/\.xlsx$/i.test(name)) {
    throw templateError('Hanya file Excel template (.xlsx) yang dapat diunggah. Unduh template AkuratXML, isi sheet JURNAL, lalu unggah kembali file .xlsx tersebut.', {
      fileName: name, size: size, stage: 'check-extension', extension: (name.match(/\.[^.]+$/) || [''])[0]
    });
  }

  progress('read', 0, 'Membaca file...', log('BACA', 'Membaca "' + name + '" (' + formatBytes(size) + ')...', 'info'));
  var bytes = await readFileBytes(file, function (fraction) {
    progress('read', Math.max(0.5, fraction * 11), 'Membaca file ' + Math.round(fraction * 100) + '%...');
  });
  if (cancelRequested) throw cancelledError();
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4B) {
    throw templateError('File bukan workbook Excel (.xlsx) yang valid. Unduh ulang template AkuratXML lalu isi tanpa mengubah format.', {
      fileName: name, size: size, stage: 'check-signature', signature: Array.prototype.slice.call(bytes.slice(0, 4))
    });
  }
  progress('read', 12, 'File selesai dibaca.', log('BACA', 'File selesai dibaca (' + formatBytes(size) + ').', 'info'));

  var meta = { name: name, size: size, type: 'excel', sheetName: 'JURNAL' };
  var staged;
  try {
    staged = await parseTemplateWorkbook(bytes, meta);
  } catch (error) {
    if (error && !error.debug) {
      error.debug = { fileName: name, size: size, stage: 'parse-workbook', reason: error.message || String(error) };
    }
    throw error;
  }
  if (cancelRequested) throw cancelledError();
  pendingFile = staged;
  sourceMeta = meta;
  post({
    type: 'staged',
    meta: meta,
    rowCount: staged.rows.length,
    skippedRows: staged.skippedRows
  });
}

async function handleLoadDemo() {
  cancelRequested = false;
  dataset = null;
  pendingFile = null;
  sourceMeta = null;
  var meta = { name: 'Contoh data AkuratXML', size: 0, type: 'demo', sheetName: 'Contoh' };
  var rowNumbers = [];
  for (var i = 0; i < DEMO_ROWS.length; i++) rowNumbers.push(i + 2);
  pendingFile = {
    rows: DEMO_ROWS.map(function (row) { return row.slice(); }),
    rowNumbers: rowNumbers,
    skippedRows: 0,
    date1904: false,
    sheetName: 'Contoh',
    meta: meta
  };
  sourceMeta = meta;
  progress('parse', 30, 'Data contoh siap diverifikasi.', log('DEMO', 'Data contoh dimuat: 7 JV / 15 baris. Tekan "Verifikasi Data" untuk memeriksa.', 'info'));
  post({ type: 'staged', meta: meta, rowCount: DEMO_ROWS.length, skippedRows: 0 });
}

function handleGetStagedRows(msg) {
  var payload = {
    type: 'stagedRows',
    reqId: msg.reqId,
    rows: null,
    rowNumbers: [],
    meta: sourceMeta || (pendingFile && pendingFile.meta) || null,
    date1904: false,
    skippedRows: 0,
    sheetName: ''
  };
  if (pendingFile && pendingFile.rows) {
    payload.rows = pendingFile.rows;
    payload.rowNumbers = pendingFile.rowNumbers || [];
    payload.date1904 = !!pendingFile.date1904;
    payload.skippedRows = pendingFile.skippedRows || 0;
    payload.sheetName = pendingFile.sheetName || '';
    payload.meta = pendingFile.meta || sourceMeta || null;
  }
  post(payload);
}

function handleApplyStagedAccounts(msg) {
  if (!pendingFile || !pendingFile.rows) return;
  var mapping = Array.isArray(msg.mapping) ? msg.mapping : [];
  var byRow = {};
  for (var i = 0; i < mapping.length; i++) {
    var item = mapping[i];
    if (!item) continue;
    byRow[String(item.rowNumber)] = String(item.accountNo == null ? '' : item.accountNo);
  }
  for (var r = 0; r < pendingFile.rows.length; r++) {
    var rowNumber = pendingFile.rowNumbers && pendingFile.rowNumbers[r] ? pendingFile.rowNumbers[r] : r + 1;
    var accountNo = byRow[String(rowNumber)];
    if (!pendingFile.rows[r]) pendingFile.rows[r] = [];
    pendingFile.rows[r][3] = accountNo === undefined ? '' : accountNo;
  }
}

/* ------------------------------------------------------------------ */
/* Validation (runs only after the user presses "Verifikasi Data")       */
/* ------------------------------------------------------------------ */
async function validateRows(rows, rowNumbers, meta, date1904, runId, accounts) {
  cancelRequested = false;
  if (!rows || !rows.length) throw new Error('Belum ada data untuk diverifikasi.');
  var startedAt = Date.now();
  validationProgress(runId, 4, 'Menyiapkan pemeriksaan...');
  var ds = Core.createDataset({ date1904: !!date1904, accounts: accounts });
  var span = rows.length;
  var step = Math.max(1, Math.floor(span / 80));
  var lastYield = Date.now();

  for (var i = 0; i < span; i++) {
    if (cancelRequested) throw cancelledError();
    Core.addRow(ds, rows[i], rowNumbers && rowNumbers[i] ? rowNumbers[i] : i + 1);
    var processed = i + 1;
    if (processed % step === 0 || processed === span) {
      validationProgress(runId, 4 + (processed / span) * 88, 'Memeriksa baris ' + Core.formatInteger(processed) + ' / ' + Core.formatInteger(span) + '...');
    }
    if (processed % 4000 === 0 && Date.now() - lastYield > 30) {
      await yieldToEventLoop();
      lastYield = Date.now();
      if (cancelRequested) throw cancelledError();
    }
  }

  if (ds.totalRows === 0) throw new Error('Tidak ada baris berisi data yang dapat diverifikasi. Isi minimal satu baris jurnal.');

  validationProgress(runId, 96, 'Memeriksa keseimbangan debit–kredit...');
  var summary = Core.finalizeDataset(ds);
  summary.source = meta || { name: 'Input langsung', type: 'direct', size: 0, sheetName: '' };
  summary.date1904 = ds.date1904;
  summary.previewTotal = ds.allRows.length;

  dataset = ds;
  sourceMeta = summary.source;

  var elapsed = ((Date.now() - startedAt) / 1000).toFixed(2).replace('.', ',');
  var tone = summary.errorCount === 0 ? 'ok' : (summary.validJvs > 0 ? 'warn' : 'error');
  var message = Core.formatInteger(summary.totalRows) + ' baris · ' + Core.formatInteger(summary.totalJvs) + ' JV · ' +
    (summary.errorCount === 0
      ? 'semua JV seimbang dan valid.'
      : Core.formatInteger(summary.errorCount) + ' error ditemukan' + (summary.validJvs > 0 ? ' (' + Core.formatInteger(summary.validJvs) + ' JV tetap valid).' : '.'));
  validationProgress(runId, 100, 'Verifikasi selesai.');
  post({
    type: 'validated',
    runId: runId,
    summary: summary,
    previewRows: ds.sampleRows,
    errors: ds.errors,
    log: log('VERIFIKASI', message + ' (' + elapsed + ' dtk)', tone)
  });
}

async function handleValidateFile(msg) {
  if (!pendingFile) throw new Error('File belum siap diverifikasi. Unggah ulang file template.');
  return validateRows(pendingFile.rows, pendingFile.rowNumbers, pendingFile.meta, pendingFile.date1904, msg.runId, msg.accounts);
}

async function handleValidateDirect(msg) {
  var rows = msg.rows || [];
  var rowNumbers = msg.rowNumbers || [];
  var meta = msg.meta || { name: 'Input langsung', type: 'direct', size: 0, sheetName: '' };
  return validateRows(rows, rowNumbers, meta, false, msg.runId, msg.accounts);
}

function handlePreview(msg) {
  var header = '';
  var footer = Core.XML_FOOTER;
  var jvs = [];
  var total = 0;
  var offset = Number(msg.offset) || 0;
  if (dataset) {
    try {
      var slice = Core.buildPreviewXmlSlice(dataset, msg.config, offset, msg.limit);
      header = slice.header;
      footer = slice.footer;
      jvs = slice.jvs;
      total = slice.total;
      offset = slice.offset;
    } catch (error) {
      header = '';
      jvs = [];
      total = 0;
      offset = 0;
    }
  }
  post({
    type: 'preview',
    reqId: msg.reqId,
    offset: offset,
    total: total,
    header: header,
    footer: footer,
    jvs: jvs
  });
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
  return date.getFullYear() + p(date.getMonth() + 1) + p(date.getDate()) + '_' + p(date.getHours()) + p(date.getMinutes()) + p(date.getSeconds());
}

async function handleGenerate(msg) {
  cancelRequested = false;
  if (!dataset) throw new Error('Belum ada data yang dimuat.');
  var startedAt = Date.now();
  var cfg = Core.sanitizeConfig(msg.config);

  if (dataset.errorCount > 0) {
    throw new Error('Masih ada ' + Core.formatInteger(dataset.errorCount) + ' error. Perbaiki seluruh data bermasalah lalu verifikasi ulang sebelum ekspor.');
  }
  var valid = Core.getValidGroups(dataset);
  if (!valid.length) throw new Error('Tidak ada JV valid yang dapat diekspor.');
  var batchCount = Math.ceil(valid.length / cfg.maxJv);
  if (batchCount > 65535) {
    throw new Error('Jumlah file XML (' + Core.formatInteger(batchCount) + ' batch) melebihi batas arsip ZIP. Naikkan "Maksimal JV per File".');
  }
  var width = Math.max(3, String(batchCount).length);
  var now = new Date();
  var stamp = dosDateTime(now);
  var headerXml = Core.buildXmlHeader(cfg);

  progress('xml', 1, 'Menyiapkan batch XML...', log('MULAI', 'Mengekspor ' + Core.formatInteger(valid.length) + ' JV ke ' + Core.formatInteger(batchCount) + ' file XML.', 'info'));

  var zipParts = [];
  var centralParts = [];
  var offset = 0;
  var totalXmlBytes = 0;
  var totalArchiveBytes = 0;
  var lastTick = 0;
  var xmlExcerpt = '';
  var xmlExcerptLimit = 180000;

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
    var xmlText = xmlChunks.join('');
    if (b === 0) xmlExcerpt = xmlText.slice(0, xmlExcerptLimit);
    var bytes = encoder.encode(xmlText);
    xmlText = null;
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
  var filename = Core.validateZipFileName('Accurate5_JV_{tanggal}_{waktu}', { now: now, jvCount: valid.length, batchCount: batchCount }).filename;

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
    startingId: cfg.startingId,
    endingId: cfg.startingId + valid.length - 1,
    elapsedMs: elapsedMs,
    generatedAt: now.getTime(),
    xmlExcerpt: xmlExcerpt,
    xmlExcerptLimit: xmlExcerptLimit
  });
}

function handleSnapshotSource(msg) {
  var reqId = msg.reqId;
  var payload = { type: 'snapshotSource', reqId: reqId, rows: null, rowNumbers: null, meta: null, date1904: false, sheetName: '' };
  if (pendingFile && pendingFile.rows) {
    payload.rows = pendingFile.rows;
    payload.rowNumbers = pendingFile.rowNumbers || [];
    payload.meta = pendingFile.meta || sourceMeta || null;
    payload.date1904 = !!pendingFile.date1904;
    payload.sheetName = pendingFile.sheetName || '';
  } else if (dataset) {
    payload.rows = [];
    payload.meta = sourceMeta || null;
  }
  post(payload);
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
    pendingFile = null;
    sourceMeta = null;
    return;
  }
  if (msg.type === 'parseFile') {
    handleParseFile(msg).catch(function (error) {
      if (error && error.code === 'CANCELLED') {
        post({ type: 'cancelled', phase: 'parse' });
      } else {
        pendingFile = null;
        post({ type: 'error', phase: 'parse', message: error && error.message ? error.message : String(error), debug: error && error.debug ? error.debug : null });
      }
    });
  } else if (msg.type === 'loadDemo') {
    handleLoadDemo().catch(function (error) {
      post({ type: 'error', phase: 'parse', message: error && error.message ? error.message : String(error), debug: error && error.debug ? error.debug : null });
    });
  } else if (msg.type === 'validateFile') {
    handleValidateFile(msg).catch(function (error) {
      if (error && error.code === 'CANCELLED') {
        post({ type: 'cancelled', phase: 'validate', runId: msg.runId });
      } else {
        post({ type: 'error', phase: 'validate', runId: msg.runId, message: error && error.message ? error.message : String(error), debug: error && error.debug ? error.debug : null });
      }
    });
  } else if (msg.type === 'validateDirect') {
    handleValidateDirect(msg).catch(function (error) {
      if (error && error.code === 'CANCELLED') {
        post({ type: 'cancelled', phase: 'validate', runId: msg.runId });
      } else {
        post({ type: 'error', phase: 'validate', runId: msg.runId, message: error && error.message ? error.message : String(error), debug: error && error.debug ? error.debug : null });
      }
    });
  } else if (msg.type === 'preview') {
    handlePreview(msg);
  } else if (msg.type === 'previewRows') {
    handlePreviewRows(msg);
  } else if (msg.type === 'getSnapshotSource') {
    handleSnapshotSource(msg);
  } else if (msg.type === 'getStagedRows') {
    handleGetStagedRows(msg);
  } else if (msg.type === 'applyStagedAccounts') {
    handleApplyStagedAccounts(msg);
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
