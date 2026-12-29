/*
 * AkuratXML core engine
 * Pure validation + XML generation helpers shared by the Web Worker and unit tests.
 * No DOM, no network, no third-party dependencies.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.AccurateCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var COLUMNS = [
    'JV_NUMBER',
    'TRANS_DATE',
    'TRANS_DESCRIPTION',
    'GL_ACCOUNT',
    'DEBIT',
    'CREDIT',
    'VENDOR_NO',
    'LINE_DESCRIPTION',
    'CURRENCY',
    'RATE'
  ];

  // Input template columns: Account No. is intentionally absent from the
  // input workbook and direct table. It is injected later from the account
  // definition section (Nama Akun -> No. Akun) before validation/XML export.
  var TEMPLATE_COLUMNS = [
    'JV_NUMBER',
    'TRANS_DATE',
    'TRANS_DESCRIPTION',
    'DEBIT',
    'CREDIT',
    'VENDOR_NO',
    'LINE_DESCRIPTION',
    'CURRENCY',
    'RATE'
  ];

  var REQUIRED_COLUMNS = TEMPLATE_COLUMNS.slice();

  // Legacy templates with an Account No. column are still readable; the
  // column is accepted as an ignored compatibility column because the UI no
  // longer asks users to type Account No. manually.
  var LEGACY_IGNORED_COLUMNS = ['GL_ACCOUNT'];

  var OPTIONAL_COLUMNS = ['VENDOR_NO', 'CUSTOMER_NO', 'LINE_DESCRIPTION', 'CURRENCY', 'RATE'];

  // Canonical internal slots used by direct input grids. Slot 3 (GL_ACCOUNT)
  // is kept internally for worker/XML compatibility but is never rendered as
  // an input field in the UI.
  var DIRECT_INPUT_COLUMNS = [
    'JV_NUMBER',
    'TRANS_DATE',
    'TRANS_DESCRIPTION',
    'DEBIT',
    'CREDIT',
    'VENDOR_NO',
    'LINE_DESCRIPTION',
    'CURRENCY',
    'RATE',
    'CUSTOMER_NO'
  ];

  // Accurate-style labels used by the UI, validation messages, and Excel template.
  // Internal field keys stay stable so XML generation and legacy templates keep working.
  var COLUMN_LABELS = Object.freeze({
    JV_NUMBER: 'Voucher No.',
    TRANS_DATE: 'Date',
    TRANS_DESCRIPTION: 'Description',
    GL_ACCOUNT: 'Account No.',
    DEBIT: 'DEBIT',
    CREDIT: 'CREDIT',
    VENDOR_NO: 'VENDOR_NO',
    LINE_DESCRIPTION: 'Memo',
    CURRENCY: 'CURRENCY',
    RATE: 'Nilai Tukar',
    CUSTOMER_NO: 'CUSTOMER_NO'
  });

  var TEMPLATE_HEADERS = TEMPLATE_COLUMNS.map(function (name) { return COLUMN_LABELS[name]; });

  // Accepted normalized header tokens. New Accurate labels are canonical; old
  // AkuratXML template headers remain accepted for backward compatibility.
  var HEADER_ALIASES = {
    JV_NUMBER: ['VOUCHER_NO', 'JV_NUMBER'],
    TRANS_DATE: ['DATE', 'TRANS_DATE'],
    TRANS_DESCRIPTION: ['DESCRIPTION', 'TRANS_DESCRIPTION'],
    GL_ACCOUNT: ['ACCOUNT_NO', 'GL_ACCOUNT'],
    DEBIT: ['DEBIT'],
    CREDIT: ['CREDIT'],
    VENDOR_NO: ['VENDOR_NO'],
    LINE_DESCRIPTION: ['MEMO', 'LINE_DESCRIPTION'],
    CURRENCY: ['CURRENCY'],
    RATE: ['NILAI_TUKAR', 'RATE'],
    CUSTOMER_NO: ['CUSTOMER_NO']
  };

  var DEFAULTS = Object.freeze({
    branchCode: '257511105',
    eximId: '3',
    startingId: 1,
    maxJv: 1000,
    accountCopyId: ''
  });

  var MAX_CENTS = 9007199254740000; // safe integer cents (~90 trillion IDR)
  var ERROR_LIMIT = 5000;
  var XML_DECLARATION = '<?xml version="1.0"?>';
  var ILLEGAL_XML_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/;

  var FIELD_COLUMNS = {
    JV_NUMBER: ['JV_NUMBER'],
    TRANS_DATE: ['TRANS_DATE'],
    TRANS_DESCRIPTION: ['TRANS_DESCRIPTION'],
    GL_ACCOUNT: ['GL_ACCOUNT'],
    DEBIT: ['DEBIT'],
    CREDIT: ['CREDIT'],
    'DEBIT/CREDIT': ['DEBIT', 'CREDIT'],
    VENDOR_NO: ['VENDOR_NO'],
    LINE_DESCRIPTION: ['LINE_DESCRIPTION'],
    CURRENCY: ['CURRENCY'],
    RATE: ['RATE'],
    CUSTOMER_NO: ['CUSTOMER_NO'],
    JV: ['JV_NUMBER']
  };

  function columnLetter(index) {
    var n = Math.max(0, Number(index) || 0);
    var out = '';
    n += 1;
    while (n > 0) {
      var rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function columnIndexFor(name) {
    var idx = COLUMNS.indexOf(name);
    if (idx >= 0) return idx;
    if (name === 'CUSTOMER_NO') return 10;
    return -1;
  }

  /* ------------------------------------------------------------------ */
  /* Text + escaping                                                     */
  /* ------------------------------------------------------------------ */

  function hasIllegalXmlChars(value) {
    return ILLEGAL_XML_RE.test(String(value == null ? '' : value));
  }

  function normalizeHeader(value) {
    return String(value == null ? '' : value)
      .replace(/^\uFEFF/, '')
      .trim()
      .toUpperCase()
      .replace(/[\s\-]+/g, '_')
      .replace(/[^A-Z0-9_]/g, '');
  }

  function fieldLabel(field) {
    if (field === 'JV') return COLUMN_LABELS.JV_NUMBER;
    if (field === 'DEBIT/CREDIT') return 'DEBIT / CREDIT';
    return COLUMN_LABELS[field] || String(field == null ? '' : field);
  }

  function matchHeaderField(normalized) {
    if (!normalized) return null;
    var fields = Object.keys(HEADER_ALIASES);
    for (var i = 0; i < fields.length; i++) {
      var field = fields[i];
      if (HEADER_ALIASES[field].indexOf(normalized) >= 0) return field;
    }
    return null;
  }

  /**
   * Strict template header validation. A valid AkuratXML input template has
   * all required transaction columns (without Account No.), no duplicate
   * canonical fields, and only optional CUSTOMER_NO plus the legacy Account
   * No. compatibility column.
   */
  function validateTemplateHeaders(rawHeaders) {
    var raw = rawHeaders || [];
    var mapped = mapHeaders(raw);
    var missing = TEMPLATE_COLUMNS.filter(function (name) { return mapped.map[name] === undefined; });
    var unknown = [];
    for (var i = 0; i < raw.length; i++) {
      var rawText = String(raw[i] == null ? '' : raw[i]).replace(/^\uFEFF/, '').trim();
      var normalized = normalizeHeader(raw[i]);
      if (!normalized) continue;
      if (!matchHeaderField(normalized) && unknown.indexOf(rawText || normalized) === -1) {
        unknown.push(rawText || normalized);
      }
    }
    return {
      ok: missing.length === 0 && mapped.duplicates.length === 0 && unknown.length === 0,
      missing: missing.map(fieldLabel),
      missingFields: missing,
      duplicates: mapped.duplicates.map(fieldLabel),
      duplicateFields: mapped.duplicates,
      unknown: unknown,
      map: mapped.map
    };
  }

  /**
   * Map a raw header row to internal field positions.
   * Returns { map, missing, duplicates, headerNames }.
   */
  function mapHeaders(rawHeaders) {
    var normalized = [];
    var map = {};
    var duplicates = [];
    for (var i = 0; i < rawHeaders.length; i++) {
      var token = normalizeHeader(rawHeaders[i]);
      normalized.push(token);
      var field = matchHeaderField(token);
      if (!field) continue;
      if (map[field] === undefined) map[field] = i;
      else if (duplicates.indexOf(field) === -1) duplicates.push(field);
    }
    var missing = REQUIRED_COLUMNS.filter(function (name) { return map[name] === undefined; });
    return { map: map, missing: missing, duplicates: duplicates, headerNames: normalized };
  }

  function toText(value) {
    if (value === null || value === undefined) return '';
    if (typeof value === 'string') return value.trim();
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return '';
      return String(value);
    }
    if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
    if (value instanceof Date) {
      if (isNaN(value.getTime())) return '';
      return value.toISOString();
    }
    return String(value).trim();
  }

  /**
   * Escape a text/attribute value for XML 1.0.
   * Also drops code points that are illegal in XML 1.0.
   */
  function escapeXml(value) {
    return String(value == null ? '' : value)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  /* ------------------------------------------------------------------ */
  /* Number parsing / formatting                                         */
  /* ------------------------------------------------------------------ */

  function normalizeDecimalString(input) {
    var s = String(input).trim().replace(/\s+/g, '');
    if (!s) return null;
    if (/^\(.*\)$/.test(s)) return { negative: true, value: null };
    s = s.replace(/^(rp\.?|idr)\s*/i, '');
    if (s.charAt(0) === '-') return { negative: true, value: null };
    if (s.charAt(0) === '+') s = s.slice(1);
    if (!s) return null;

    var lastDot = s.lastIndexOf('.');
    var lastComma = s.lastIndexOf(',');
    var normalized;
    if (lastDot >= 0 && lastComma >= 0) {
      // Whichever separator comes last is the decimal separator.
      normalized = lastComma > lastDot
        ? s.replace(/\./g, '').replace(/,/g, '.')
        : s.replace(/,/g, '');
    } else if (lastComma >= 0) {
      // "43,944,900" is grouped thousands; "1,5" is a decimal comma.
      normalized = /^\d{1,3}(,\d{3})+$/.test(s) ? s.replace(/,/g, '') : s.replace(/,/g, '.');
    } else if (lastDot >= 0) {
      // "43.944.900" or "1.234" (Indonesian grouped thousands) vs "12.50".
      normalized = /^[1-9]\d{0,2}(\.\d{3})+$/.test(s) ? s.replace(/\./g, '') : s;
    } else {
      normalized = s;
    }

    if (!/^\d+(\.\d+)?$/.test(normalized)) return null;
    return { negative: false, value: normalized };
  }

  function decimalToCents(normalized) {
    var parts = normalized.split('.');
    var whole = parts[0];
    var frac = parts[1] || '';
    if (whole.length > 14) return null;
    var cents = Number(whole) * 100 + Number((frac + '00').slice(0, 2));
    if (frac.length > 2 && Number(frac.charAt(2)) >= 5) cents += 1;
    if (!Number.isSafeInteger(cents) || cents > MAX_CENTS) return null;
    return cents;
  }

  /**
   * Parse a DEBIT / CREDIT cell. Values must be zero or positive.
   * Returns { empty, value (cents), error }.
   */
  function parseAmountValue(raw) {
    if (raw === null || raw === undefined) return { empty: true, value: 0, error: null };
    if (typeof raw === 'number') {
      if (!Number.isFinite(raw)) return { empty: false, value: 0, error: 'Nominal bukan angka yang valid.' };
      if (raw < 0) return { empty: false, value: 0, error: 'Nominal tidak boleh negatif. Isi DEBIT atau CREDIT dengan angka positif.' };
      var cents = Math.round(raw * 100);
      if (!Number.isSafeInteger(cents) || cents > MAX_CENTS) return { empty: false, value: 0, error: 'Nominal terlalu besar untuk diproses.' };
      return { empty: raw === 0, value: cents, error: null };
    }
    if (typeof raw === 'boolean') return { empty: false, value: 0, error: 'Nominal harus berupa angka.' };
    var text = String(raw).trim();
    if (!text) return { empty: true, value: 0, error: null };
    var normalized = normalizeDecimalString(text);
    if (!normalized) return { empty: false, value: 0, error: 'Format nominal tidak dikenali. Gunakan angka positif tanpa simbol mata uang.' };
    if (normalized.negative) return { empty: false, value: 0, error: 'Nominal tidak boleh negatif. Isi DEBIT atau CREDIT dengan angka positif.' };
    var value = decimalToCents(normalized.value);
    if (value === null) return { empty: false, value: 0, error: 'Nominal terlalu besar untuk diproses.' };
    return { empty: value === 0, value: value, error: null };
  }

  function formatDecimalText(numberValue) {
    if (!Number.isFinite(numberValue)) return '1';
    if (Number.isInteger(numberValue)) return String(numberValue);
    var fixed = numberValue.toFixed(10).replace(/0+$/, '').replace(/\.$/, '');
    return fixed || '0';
  }

  /**
   * Parse RATE. Empty defaults to 1. Must be > 0.
   * Returns { rate (number), text (canonical), error }.
   */
  function parseRateValue(raw) {
    if (raw === null || raw === undefined) return { rate: 1, text: '1', error: null };
    if (typeof raw === 'number') {
      if (!Number.isFinite(raw) || raw <= 0) return { rate: 1, text: '1', error: 'Nilai Tukar harus berupa angka lebih besar dari 0.' };
      return { rate: raw, text: formatDecimalText(raw), error: null };
    }
    var s = String(raw).trim();
    if (!s) return { rate: 1, text: '1', error: null };
    var normalized = normalizeDecimalString(s);
    if (!normalized || normalized.negative) return { rate: 1, text: '1', error: 'Nilai Tukar harus berupa angka lebih besar dari 0.' };
    var rawValue = normalized.value;
    var parts = rawValue.split('.');
    var whole = parts[0].replace(/^0+(?=\d)/, '');
    var frac = (parts[1] || '').replace(/0+$/, '');
    var text = frac ? whole + '.' + frac : whole;
    var rate = Number(text);
    if (!Number.isFinite(rate) || rate <= 0) return { rate: 1, text: '1', error: 'Nilai Tukar harus berupa angka lebih besar dari 0.' };
    return { rate: rate, text: text, error: null };
  }

  /** Signed integer cents -> plain XML number (no grouping separators). */
  function formatCents(cents) {
    if (!cents) return '0';
    var negative = cents < 0;
    var abs = Math.abs(cents);
    var whole = Math.floor(abs / 100);
    var frac = abs % 100;
    var out = String(whole);
    if (frac !== 0) out += '.' + (frac < 10 ? '0' + frac : String(frac));
    return (negative ? '-' : '') + out;
  }

  function formatMoneyIdr(cents) {
    var negative = cents < 0;
    var abs = Math.abs(cents);
    var whole = Math.floor(abs / 100);
    var frac = abs % 100;
    var grouped = String(whole).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    var out = 'Rp ' + grouped;
    if (frac !== 0) out += ',' + (frac < 10 ? '0' + frac : String(frac));
    return (negative ? '- ' : '') + out;
  }

  function formatInteger(value) {
    return String(value).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  }

  /* ------------------------------------------------------------------ */
  /* Date parsing                                                        */
  /* ------------------------------------------------------------------ */

  function pad2(n) { return n < 10 ? '0' + n : String(n); }

  function makeIso(year, month, day) {
    if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return null;
    var d = new Date(Date.UTC(year, month - 1, day));
    if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) return null;
    return year + '-' + pad2(month) + '-' + pad2(day);
  }

  function serialToIso(serial, date1904) {
    if (!Number.isFinite(serial)) return null;
    var days = Math.floor(serial);
    if (days < 1 || days > 2958465) return null;
    var base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    var d = new Date(base + days * 86400000);
    if (isNaN(d.getTime())) return null;
    var year = d.getUTCFullYear();
    if (year < 1900 || year > 9999) return null;
    return year + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
  }

  /**
   * Accepts ISO text (YYYY-MM-DD), day-first text (DD/MM/YYYY), YYYYMMDD,
   * Excel serial numbers (e.g. 46354), and Date objects.
   * Returns { iso, error }.
   */
  function parseDateValue(raw, date1904) {
    if (raw === null || raw === undefined || raw === '') return { iso: null, error: 'Date wajib diisi.' };
    if (raw instanceof Date) {
      if (isNaN(raw.getTime())) return { iso: null, error: 'Date tidak valid.' };
      return { iso: raw.getUTCFullYear() + '-' + pad2(raw.getUTCMonth() + 1) + '-' + pad2(raw.getUTCDate()), error: null };
    }
    if (typeof raw === 'number') {
      if (!Number.isFinite(raw)) return { iso: null, error: 'Date tidak valid.' };
      // 20261201 typed as a number is treated as YYYYMMDD, otherwise Excel serial.
      if (Number.isInteger(raw) && raw >= 19000101 && raw <= 99991231) {
        var isoNum = makeIso(Math.floor(raw / 10000), Math.floor((raw % 10000) / 100), raw % 100);
        if (isoNum) return { iso: isoNum, error: null };
      }
      var serialIso = serialToIso(raw, date1904);
      if (serialIso) return { iso: serialIso, error: null };
      return { iso: null, error: 'Date tidak valid. Gunakan format YYYY-MM-DD atau serial date Excel.' };
    }
    var s = String(raw).trim();
    if (!s) return { iso: null, error: 'Date wajib diisi.' };

    var m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$/.exec(s);
    if (m) {
      var iso = makeIso(Number(m[1]), Number(m[2]), Number(m[3]));
      if (iso) return { iso: iso, error: null };
      return { iso: null, error: 'Date tidak valid: "' + s + '".' };
    }
    m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(s);
    if (m) {
      // Day-first (Indonesian convention): 28/11/2026 -> 2026-11-28.
      var isoDmy = makeIso(Number(m[3]), Number(m[2]), Number(m[1]));
      if (isoDmy) return { iso: isoDmy, error: null };
      return { iso: null, error: 'Date tidak valid: "' + s + '".' };
    }
    if (/^\d{8}$/.test(s)) {
      var isoCompact = makeIso(Number(s.slice(0, 4)), Number(s.slice(4, 6)), Number(s.slice(6, 8)));
      if (isoCompact) return { iso: isoCompact, error: null };
      return { iso: null, error: 'Date tidak valid: "' + s + '".' };
    }
    if (/^\d+(\.\d+)?$/.test(s)) {
      var numericIso = serialToIso(Number(s), date1904);
      if (numericIso) return { iso: numericIso, error: null };
    }
    return { iso: null, error: 'Format Date tidak dikenali: "' + s + '". Gunakan YYYY-MM-DD atau serial date Excel.' };
  }

  /* ------------------------------------------------------------------ */
  /* Dataset validation                                                  */
  /* ------------------------------------------------------------------ */

  function createDataset(options) {
    options = options || {};
    return {
      groups: [],
      groupMap: new Map(),
      errorCount: 0,
      errors: [],
      errorLimit: options.errorLimit || ERROR_LIMIT,
      totalRows: 0,
      skippedRows: 0,
      totalDebit: 0,
      totalCredit: 0,
      date1904: !!options.date1904,
      accounts: Array.isArray(options.accounts) ? options.accounts.slice() : null,
      sampleRows: [],
      allRows: [],
      sampleLimit: options.sampleLimit || 8
    };
  }

  function errorSuggestion(field, message) {
    var text = String(message || '');
    if (field === 'JV_NUMBER') return 'Isi Voucher No. di sel kolom A dan pastikan panjangnya maksimal 200 karakter tanpa karakter kontrol.';
    if (field === 'TRANS_DATE') {
      if (/berbeda/i.test(text)) return 'Samakan Date untuk semua baris dengan Voucher No. yang sama.';
      return 'Gunakan format tanggal YYYY-MM-DD (contoh 2026-12-31) atau serial date Excel yang valid.';
    }
    if (field === 'TRANS_DESCRIPTION') return 'Isi Description di kolom C dan samakan untuk semua baris dengan Voucher No. yang sama.';
    if (field === 'GL_ACCOUNT') return 'Pilih Nama Akun yang terdaftar pada daftar akun aktif di tabel Definisi Nama & Nomor Akun.';
    if (field === 'DEBIT' || field === 'CREDIT' || field === 'DEBIT/CREDIT') return 'Isi tepat satu sisi (DEBIT atau CREDIT) dengan angka lebih dari 0 dan maksimal 2 desimal.';
    if (field === 'VENDOR_NO') return 'Periksa VENDOR_NO: maksimal 100 karakter tanpa karakter kontrol XML.';
    if (field === 'CUSTOMER_NO') return 'Periksa CUSTOMER_NO: maksimal 100 karakter tanpa karakter kontrol XML.';
    if (field === 'LINE_DESCRIPTION') return 'Periksa Memo: maksimal 500 karakter tanpa karakter kontrol XML.';
    if (field === 'CURRENCY') return 'Gunakan kode mata uang 3 huruf kapital (contoh IDR atau USD) atau kosongkan sel.';
    if (field === 'RATE') return 'Isi Nilai Tukar dengan angka positif, atau kosongkan bila kurs 1.';
    if (field === 'JV') return 'Lengkapi minimal 1 baris debit dan 1 baris kredit dengan total yang seimbang untuk Voucher No. ini.';
    return 'Periksa kembali baris dan kolom terkait, lalu verifikasi ulang.';
  }

  function recordError(ds, group, row, jv, field, message, rows) {
    ds.errorCount++;
    if (ds.errors.length < ds.errorLimit) {
      var columns = FIELD_COLUMNS[field] || [];
      var firstCol = columns.length ? columnIndexFor(columns[0]) : -1;
      var cell = firstCol >= 0 ? columnLetter(firstCol) + row : '';
      ds.errors.push({
        row: row,
        rows: Array.isArray(rows) && rows.length ? rows.slice() : [row],
        jv: jv || '',
        field: field,
        columns: columns.slice(),
        cell: cell,
        message: message,
        hint: errorSuggestion(field, message)
      });
    }
    if (group) group.err = true;
  }

  function isBlankRow(values) {
    for (var i = 0; i < values.length; i++) {
      var v = values[i];
      if (typeof v === 'number') return false;
      if (v instanceof Date) return false;
      if (v !== null && v !== undefined && String(v).trim() !== '') return false;
    }
    return true;
  }

  /**
   * Add one flat-table row (canonical column order) to the dataset.
   * values: [JV_NUMBER, TRANS_DATE, TRANS_DESCRIPTION, GL_ACCOUNT, DEBIT, CREDIT,
   *          VENDOR_NO, LINE_DESCRIPTION, CURRENCY, RATE, (optional CUSTOMER_NO)]
   */
  function addRow(ds, values, rowNumber) {
    if (isBlankRow(values)) {
      ds.skippedRows++;
      return;
    }
    ds.totalRows++;

    var jv = toText(values[0]);
    var dateRaw = values[1];
    var desc = toText(values[2]);
    var accountRaw = values[3];
    var account = normalizeAccountNumber(accountRaw);
    var debitRaw = values[4];
    var creditRaw = values[5];
    var vendor = toText(values[6]);
    var lineDesc = toText(values[7]);
    var currencyRaw = toText(values[8]);
    var rateRaw = values[9];
    var customer = toText(values[10]);

    var rowErrors = [];
    function addErr(field, message) { rowErrors.push([field, message]); }

    if (!jv) addErr('JV_NUMBER', 'Voucher No. wajib diisi.');
    else {
      if (hasIllegalXmlChars(jv)) addErr('JV_NUMBER', 'Voucher No. mengandung karakter kontrol yang tidak diizinkan XML.');
      if (jv.length > 200) addErr('JV_NUMBER', 'Voucher No. terlalu panjang (maksimal 200 karakter).');
    }

    var dateRes = parseDateValue(dateRaw, ds.date1904);
    if (dateRes.error) addErr('TRANS_DATE', dateRes.error);

    if (!desc) addErr('TRANS_DESCRIPTION', 'Description wajib diisi.');
    else {
      if (hasIllegalXmlChars(desc)) addErr('TRANS_DESCRIPTION', 'Description mengandung karakter kontrol yang tidak diizinkan XML.');
      if (desc.length > 1000) addErr('TRANS_DESCRIPTION', 'Description terlalu panjang (maksimal 1.000 karakter).');
    }

    var accountRes = resolveAccountNumber(accountRaw, ds.accounts);
    if (accountRes.ok) {
      account = accountRes.accountNo;
    } else if (accountRes.empty) {
      account = '';
      addErr('GL_ACCOUNT', 'Account No. wajib diisi.');
    } else if (hasIllegalXmlChars(account)) {
      addErr('GL_ACCOUNT', 'Account No. mengandung karakter kontrol yang tidak diizinkan XML.');
    } else {
      account = accountRes.accountNo || '';
      addErr('GL_ACCOUNT', accountRes.error || 'Account No. tidak valid.');
    }

    var debitRes = parseAmountValue(debitRaw);
    if (debitRes.error) addErr('DEBIT', debitRes.error);
    var creditRes = parseAmountValue(creditRaw);
    if (creditRes.error) addErr('CREDIT', creditRes.error);

    var amount = 0;
    var side = 0; // 1 = debit, -1 = credit
    if (!debitRes.error && !creditRes.error) {
      var debit = debitRes.value || 0;
      var credit = creditRes.value || 0;
      if (debit > 0 && credit > 0) {
        addErr('DEBIT/CREDIT', 'Isi hanya salah satu dari DEBIT atau CREDIT untuk setiap baris akun.');
      } else if (debit === 0 && credit === 0) {
        addErr('DEBIT/CREDIT', 'Salah satu dari DEBIT atau CREDIT harus lebih dari 0.');
      } else if (debit > 0) {
        amount = debit;
        side = 1;
      } else {
        amount = -credit;
        side = -1;
      }
    }

    var textChecks = [
      ['VENDOR_NO', vendor, 100, 'VENDOR_NO'],
      ['CUSTOMER_NO', customer, 100, 'CUSTOMER_NO'],
      ['LINE_DESCRIPTION', lineDesc, 500, 'Memo']
    ];
    for (var t = 0; t < textChecks.length; t++) {
      var check = textChecks[t];
      if (!check[1]) continue;
      if (hasIllegalXmlChars(check[1])) addErr(check[0], check[3] + ' mengandung karakter kontrol yang tidak diizinkan XML.');
      if (check[1].length > check[2]) addErr(check[0], check[3] + ' terlalu panjang (maksimal ' + check[2] + ' karakter).');
    }

    // CURRENCY is optional. When filled it must be a 3-letter uppercase code;
    // when empty the XML reference writes an empty <CURRENCYNAME/> tag.
    var currency = currencyRaw;
    if (currency && !/^[A-Z]{3}$/.test(currency)) {
      addErr('CURRENCY', 'CURRENCY harus berupa 3 huruf kapital (contoh IDR atau USD), atau kosongkan bila tidak diperlukan.');
    }

    var rateRes = parseRateValue(rateRaw);
    if (rateRes.error) addErr('RATE', rateRes.error);
    // Keep internal field keys stable; user-facing messages use Accurate labels.

    // Totals always reflect parsed numeric cells, even when another column is invalid.
    if (amount > 0) ds.totalDebit += amount;
    else if (amount < 0) ds.totalCredit += -amount;

    var previewRow = {
      row: rowNumber,
      jv: jv,
      date: dateRes.iso || toText(dateRaw),
      description: desc,
      account: account,
      debit: (side === 1 ? amount : 0),
      credit: (side === -1 ? -amount : 0),
      vendor: vendor,
      lineDescription: lineDesc,
      currency: currency,
      rate: rateRes.text
    };
    if (ds.sampleRows.length < ds.sampleLimit) ds.sampleRows.push(previewRow);
    // Compact tuple kept for on-demand lazy preview pagination (see worker previewRows).
    ds.allRows.push([
      previewRow.jv,
      previewRow.date,
      previewRow.account,
      previewRow.debit,
      previewRow.credit,
      previewRow.vendor,
      previewRow.currency,
      previewRow.rate
    ]);

    // Find or create the JV group.
    var group = jv ? ds.groupMap.get(jv) : null;
    if (jv && !group) {
      group = {
        n: jv,
        firstRow: rowNumber,
        rowNumbers: [],
        date: null,
        dateSet: false,
        desc: null,
        descSet: false,
        lines: [],
        err: false,
        hasDebit: false,
        hasCredit: false,
        debit: 0,
        credit: 0
      };
      ds.groupMap.set(jv, group);
      ds.groups.push(group);
    }

    if (group) {
      group.rowNumbers.push(rowNumber);
      if (side === 1) {
        group.hasDebit = true;
        group.debit += amount;
        // Keep per-group totals consistent with global totals.
      } else if (side === -1) {
        group.hasCredit = true;
        group.credit += -amount;
      }

      if (dateRes.iso) {
        if (!group.dateSet) {
          group.date = dateRes.iso;
          group.dateSet = true;
        } else if (group.date !== dateRes.iso) {
          addErr('TRANS_DATE', 'Date berbeda dengan baris lain pada Voucher No. ' + jv + ' (seharusnya ' + group.date + ').');
        }
      }
      if (desc) {
        if (!group.descSet) {
          group.desc = desc;
          group.descSet = true;
        } else if (group.desc !== desc) {
          addErr('TRANS_DESCRIPTION', 'Description berbeda dengan baris lain pada Voucher No. ' + jv + '.');
        }
      }
    }

    if (rowErrors.length) {
      for (var e = 0; e < rowErrors.length; e++) {
        recordError(ds, group, rowNumber, jv, rowErrors[e][0], rowErrors[e][1]);
      }
      return;
    }

    // Only fully valid rows are stored as account lines.
    group.lines.push({
      account: account,
      amount: amount,
      vendor: vendor,
      customer: customer,
      description: lineDesc,
      currency: currency,
      rate: rateRes.rate,
      rateText: rateRes.text
    });
  }

  function addGroupError(ds, group, field, message) {
    recordError(ds, group, group.firstRow, group.n, field, message, group.rowNumbers);
  }

  /** Run per-JV checks after every row has been added. */
  function finalizeDataset(ds) {
    for (var i = 0; i < ds.groups.length; i++) {
      var g = ds.groups[i];
      if (g.err) continue; // row-level errors already explain the problem
      if (g.lines.length < 2) {
        addGroupError(ds, g, 'JV', 'JV ' + g.n + ' hanya memiliki ' + g.lines.length + ' baris akun. Minimal 2 baris (1 debit dan 1 kredit).');
      } else if (!g.hasDebit || !g.hasCredit) {
        addGroupError(ds, g, 'JV', 'JV ' + g.n + ' harus memiliki minimal satu baris debit dan satu baris kredit.');
      } else if (g.debit !== g.credit) {
        var diff = g.debit - g.credit;
        addGroupError(
          ds,
          g,
          'JV',
          'JV ' + g.n + ' tidak seimbang. Total debit ' + formatMoneyIdr(g.debit) +
            ', total kredit ' + formatMoneyIdr(g.credit) + ' (selisih ' + formatMoneyIdr(diff) + ').'
        );
      }
    }

    var valid = 0;
    for (var k = 0; k < ds.groups.length; k++) if (!ds.groups[k].err) valid++;
    return {
      totalRows: ds.totalRows,
      skippedRows: ds.skippedRows,
      totalJvs: ds.groups.length,
      validJvs: valid,
      invalidJvs: ds.groups.length - valid,
      errorCount: ds.errorCount,
      errorStored: ds.errors.length,
      errorsTruncated: ds.errorCount > ds.errors.length,
      totalDebit: ds.totalDebit,
      totalCredit: ds.totalCredit,
      totalDiff: ds.totalDebit - ds.totalCredit
    };
  }

  function getValidGroups(ds) {
    return ds.groups.filter(function (g) { return !g.err; });
  }

  /** Convert compact preview tuples into row objects for the UI table. */
  function previewRowsSlice(ds, offset, limit) {
    if (!ds || !ds.allRows) return [];
    var total = ds.allRows.length;
    var start = Math.max(0, Math.min(total, Number(offset) || 0));
    var end = Math.min(total, start + Math.max(0, Number(limit) || 0));
    var out = [];
    for (var i = start; i < end; i++) {
      var r = ds.allRows[i];
      out.push({
        row: i + 1,
        jv: r[0],
        date: r[1],
        account: r[2],
        debit: r[3],
        credit: r[4],
        vendor: r[5],
        currency: r[6],
        rate: r[7]
      });
    }
    return out;
  }

  /* ------------------------------------------------------------------ */
  /* XML generation                                                      */
  /* ------------------------------------------------------------------ */

  function sanitizeConfig(config) {
    config = config || {};
    var branchCode = String(config.branchCode == null ? DEFAULTS.branchCode : config.branchCode).trim();
    var eximId = String(config.eximId == null ? DEFAULTS.eximId : config.eximId).trim();
    var startingId = Number(config.startingId);
    var maxJv = Number(config.maxJv);
    if (!branchCode) throw new Error('BranchCode wajib diisi.');
    if (branchCode.length > 40) throw new Error('BranchCode terlalu panjang (maksimal 40 karakter).');
    if (!/^[A-Za-z0-9._-]+$/.test(branchCode)) throw new Error('BranchCode hanya boleh berisi huruf, angka, titik, garis bawah, atau tanda hubung.');
    if (!/^\d{1,6}$/.test(eximId)) throw new Error('EximID harus berupa angka bulat 1–6 digit.');
    if (!Number.isInteger(startingId) || startingId < 1 || startingId > 900000000) throw new Error('Starting TRANSACTIONID harus bilangan bulat minimal 1.');
    if (!Number.isInteger(maxJv) || maxJv < 1 || maxJv > 50000) throw new Error('Maksimal JV per file harus antara 1 dan 50.000.');
    return {
      branchCode: branchCode,
      eximId: eximId,
      startingId: startingId,
      maxJv: maxJv,
      accountCopyId: ''
    };
  }

  function buildXmlHeader(config) {
    return XML_DECLARATION + '\n<NMEXML EximID="' + escapeXml(config.eximId) +
      '" BranchCode="' + escapeXml(config.branchCode) +
      '" ACCOUNTANTCOPYID="' + escapeXml(config.accountCopyId || '') + '">' +
      '<TRANSACTIONS OnError="CONTINUE">';
  }

  var XML_FOOTER = '</TRANSACTIONS></NMEXML>';

  function primeAmountCents(amountCents, rate) {
    if (!rate || rate === 1) return amountCents;
    var abs = Math.abs(amountCents) / rate;
    var rounded = Math.round(abs);
    return amountCents < 0 ? -rounded : rounded;
  }

  function buildJvXml(group, transactionId) {
    var out = '<JV operation="Add" REQUESTID="1"><TRANSACTIONID>' + transactionId + '</TRANSACTIONID>';
    for (var i = 0; i < group.lines.length; i++) {
      var line = group.lines[i];
      out += '<ACCOUNTLINE operation="Add">';
      out += '<KeyID>' + i + '</KeyID>';
      out += '<GLACCOUNT>' + escapeXml(normalizeAccountNumber(line.account)) + '</GLACCOUNT>';
      out += '<GLAMOUNT>' + formatCents(line.amount) + '</GLAMOUNT>';
      if (line.vendor) out += '<VENDORNO>' + escapeXml(line.vendor) + '</VENDORNO>';
      if (line.customer) out += '<CUSTOMERNO>' + escapeXml(line.customer) + '</CUSTOMERNO>';
      out += line.description
        ? '<DESCRIPTION>' + escapeXml(line.description) + '</DESCRIPTION>'
        : '<DESCRIPTION/>';
      out += '<RATE>' + line.rateText + '</RATE>';
      out += '<PRIMEAMOUNT>' + formatCents(primeAmountCents(line.amount, line.rate)) + '</PRIMEAMOUNT>';
      out += '<TXDATE/><POSTED/>';
      out += line.currency
        ? '<CURRENCYNAME>' + escapeXml(line.currency) + '</CURRENCYNAME>'
        : '<CURRENCYNAME/>';
      out += '</ACCOUNTLINE>';
    }
    out += '<JVNUMBER>' + escapeXml(group.n) + '</JVNUMBER>';
    out += '<TRANSDATE>' + group.date + '</TRANSDATE>';
    out += '<SOURCE>GL</SOURCE>';
    out += '<TRANSTYPE>journal voucher</TRANSTYPE>';
    out += '<TRANSDESCRIPTION>' + escapeXml(group.desc) + '</TRANSDESCRIPTION>';
    out += '<JVAMOUNT>' + formatCents(group.debit) + '</JVAMOUNT>';
    out += '</JV>';
    return out;
  }

  /**
   * Build one lazy-load slice of the XML preview.
   * The preview always wraps the requested JV slice in the real XML header and
   * footer so the rendered result matches the generated batch structure.
   */
  function buildPreviewXmlSlice(ds, config, offset, limit) {
    var valid = getValidGroups(ds);
    var total = valid.length;
    var start = Math.max(0, Math.min(total, Number(offset) || 0));
    var count = Math.max(0, Number(limit) || 0);
    var end = Math.min(total, start + count);
    var cfg = sanitizeConfig(config);
    var jvs = [];
    for (var i = start; i < end; i++) jvs.push(buildJvXml(valid[i], cfg.startingId + i));
    return {
      header: buildXmlHeader(cfg),
      footer: XML_FOOTER,
      jvs: jvs,
      offset: start,
      total: total
    };
  }

  /* ------------------------------------------------------------------ */
  /* Accurate 5 XML import (last transaction XML → global parameters)    */
  /* ------------------------------------------------------------------ */

  function directChildElements(parent, tagName) {
    if (!parent) return [];
    var wanted = String(tagName).toUpperCase();
    var out = [];
    var children = parent.children || parent.childNodes || [];
    for (var i = 0; i < children.length; i++) {
      var node = children[i];
      if (!node || node.nodeType !== 1) continue;
      var name = String(node.localName || node.nodeName || node.tagName || '').toUpperCase();
      if (name === wanted) out.push(node);
    }
    return out;
  }

  function directChildText(parent, tagName) {
    var nodes = directChildElements(parent, tagName);
    if (!nodes.length) return '';
    var text = '';
    for (var i = 0; i < nodes[0].childNodes.length; i++) {
      var child = nodes[0].childNodes[i];
      if (child.nodeType === 3 || child.nodeType === 4) text += child.nodeValue || '';
    }
    return text.trim();
  }

  function parseAccurateXml(xmlText) {
    var errors = [];
    var warnings = [];
    var source = String(xmlText == null ? '' : xmlText).replace(/^\uFEFF/, '').trim();
    if (!source) {
      return { ok: false, errors: ['File XML kosong atau tidak berisi data.'], warnings: warnings, data: null };
    }
    if (typeof DOMParser === 'undefined') {
      return { ok: false, errors: ['Browser tidak mendukung pembacaan XML (DOMParser tidak tersedia).'], warnings: warnings, data: null };
    }
    var doc;
    try {
      doc = new DOMParser().parseFromString(source, 'application/xml');
    } catch (error) {
      return { ok: false, errors: ['File XML tidak dapat dibaca: ' + (error && error.message ? error.message : String(error))], warnings: warnings, data: null };
    }
    var parserErrors = doc.getElementsByTagName('parsererror');
    if (parserErrors && parserErrors.length) {
      var detail = String(parserErrors[0].textContent || '').replace(/\s+/g, ' ').trim();
      errors.push('Struktur XML tidak valid (tidak well-formed)' + (detail ? ': ' + detail.slice(0, 240) : '.'));
      return { ok: false, errors: errors, warnings: warnings, data: null };
    }
    var root = doc.documentElement;
    var rootName = root ? String(root.localName || root.nodeName || root.tagName || '') : '';
    if (!root || rootName.toUpperCase() !== 'NMEXML') {
      errors.push('Root tag harus <NMEXML>, ditemukan ' + (rootName ? '<' + rootName + '>' : 'tidak ada root') + '. Pastikan file berasal dari fitur Export-Import (Exim) Accurate 5.');
    }

    var eximRaw = root ? String(root.getAttribute('EximID') == null ? '' : root.getAttribute('EximID')).trim() : '';
    var branchRaw = root ? String(root.getAttribute('BranchCode') == null ? '' : root.getAttribute('BranchCode')).trim() : '';
    if (!eximRaw) errors.push('Atribut EximID tidak ditemukan pada root <NMEXML>.');
    else if (!/^\d{1,6}$/.test(eximRaw)) errors.push('Atribut EximID tidak valid ("' + eximRaw + '"). Harus berupa angka bulat 1–6 digit.');
    if (!branchRaw) errors.push('Atribut BranchCode tidak ditemukan pada root <NMEXML>.');
    else if (branchRaw.length > 40) errors.push('Atribut BranchCode terlalu panjang (maksimal 40 karakter).');
    else if (!/^[A-Za-z0-9._-]+$/.test(branchRaw)) errors.push('Atribut BranchCode tidak valid ("' + branchRaw + '"). Gunakan huruf, angka, titik, garis bawah, atau tanda hubung.');

    var transactionNodes = directChildElements(root, 'TRANSACTIONS');
    var transactionRoot = transactionNodes.length ? transactionNodes[0] : null;
    if (!transactionRoot) errors.push('Elemen <TRANSACTIONS> tidak ditemukan di dalam <NMEXML>.');

    var jvNodes = transactionRoot ? directChildElements(transactionRoot, 'JV') : [];
    if (transactionRoot && !jvNodes.length) errors.push('Tidak ada blok transaksi <JV> di dalam <TRANSACTIONS>.');

    var ids = [];
    var invalidIdCount = 0;
    var missingJvNumber = 0;
    var missingTransDate = 0;
    var missingAccountLine = 0;
    var accountLineCount = 0;
    var jvNumberCount = 0;

    for (var j = 0; j < jvNodes.length; j++) {
      var jv = jvNodes[j];
      var idx = j + 1;
      var idRaw = directChildText(jv, 'TRANSACTIONID');
      var jvNumber = directChildText(jv, 'JVNUMBER');
      var transDate = directChildText(jv, 'TRANSDATE');
      var accountLines = directChildElements(jv, 'ACCOUNTLINE');
      accountLineCount += accountLines.length;

      if (jvNumber) jvNumberCount++; else missingJvNumber++;
      if (transDate) { /* present */ } else missingTransDate++;
      if (!accountLines.length) missingAccountLine++;

      if (!idRaw) {
        invalidIdCount++;
        continue;
      }
      if (!/^\d+$/.test(idRaw)) {
        invalidIdCount++;
        continue;
      }
      var idNum = Number(idRaw);
      if (!Number.isSafeInteger(idNum) || idNum < 1 || idNum > 900000000) {
        if (idNum > 900000000) {
          errors.push('TRANSACTIONID ' + idRaw + ' pada JV #' + idx + ' melebihi batas 900.000.000.');
        } else {
          invalidIdCount++;
        }
        continue;
      }
      ids.push({ id: idNum, index: idx });
    }

    if (jvNodes.length && !ids.length) {
      errors.push('Tidak ada TRANSACTIONID numerik yang valid. Starting ID tidak dapat dihitung.');
    } else if (invalidIdCount > 0) {
      warnings.push(invalidIdCount + ' JV tidak memiliki TRANSACTIONID numerik valid; ID tersebut diabaikan saat menghitung Starting ID.');
    }
    if (missingJvNumber > 0) warnings.push(missingJvNumber + ' JV tidak memiliki <JVNUMBER>.');
    if (missingTransDate > 0) warnings.push(missingTransDate + ' JV tidak memiliki <TRANSDATE>.');
    if (missingAccountLine > 0) warnings.push(missingAccountLine + ' JV tidak memiliki <ACCOUNTLINE>.');
    if (jvNodes.length && missingJvNumber === jvNodes.length) warnings.push('Semua JV tidak memiliki <JVNUMBER>; struktur XML mungkin bukan hasil ekspor Accurate 5 yang lengkap.');
    if (jvNodes.length && missingAccountLine === jvNodes.length) warnings.push('Semua JV tidak memiliki <ACCOUNTLINE>; struktur XML mungkin tidak lengkap.');

    var duplicateMap = {};
    ids.forEach(function (item) {
      duplicateMap[item.id] = (duplicateMap[item.id] || 0) + 1;
    });
    var duplicates = Object.keys(duplicateMap).filter(function (key) { return duplicateMap[key] > 1; }).map(Number).sort(function (a, b) { return a - b; });
    if (duplicates.length) {
      var dupPreview = duplicates.slice(0, 8).map(function (id) { return id + ' (' + duplicateMap[id] + '×)'; }).join(', ');
      warnings.push('TRANSACTIONID duplikat ditemukan: ' + dupPreview + (duplicates.length > 8 ? ', dan ' + (duplicates.length - 8) + ' lainnya' : '') + '.');
    }

    var orderingIssues = 0;
    var firstOrderingExample = '';
    for (var k = 1; k < ids.length; k++) {
      if (ids[k].id < ids[k - 1].id) {
        orderingIssues++;
        if (!firstOrderingExample) firstOrderingExample = 'ID ' + ids[k - 1].id + ' (JV #' + ids[k - 1].index + ') diikuti ID ' + ids[k].id + ' (JV #' + ids[k].index + ')';
      }
    }
    if (orderingIssues > 0) {
      warnings.push('TRANSACTIONID tidak berurutan menaik (' + orderingIssues + ' titik' + (firstOrderingExample ? ', contoh: ' + firstOrderingExample : '') + '). Starting ID tetap dihitung dari nilai maksimum.');
    }

    if (errors.length) {
      return { ok: false, errors: errors, warnings: warnings, data: null };
    }

    var maxTransactionId = ids.reduce(function (max, item) { return Math.max(max, item.id); }, 0);
    var startingId = maxTransactionId + 1;
    if (startingId > 900000000) {
      errors.push('Starting ID hasil perhitungan (' + startingId + ') melebihi batas 900.000.000.');
      return { ok: false, errors: errors, warnings: warnings, data: null };
    }

    return {
      ok: true,
      errors: [],
      warnings: warnings,
      data: {
        branchCode: branchRaw,
        eximId: eximRaw,
        startingId: startingId,
        maxTransactionId: maxTransactionId,
        jvCount: jvNodes.length,
        transactionIdCount: ids.length,
        accountLineCount: accountLineCount,
        jvNumberCount: jvNumberCount,
        duplicateIds: duplicates,
        orderingIssues: orderingIssues,
        accountantCopyId: root ? String(root.getAttribute('ACCOUNTANTCOPYID') || '') : ''
      }
    };
  }

  /* ------------------------------------------------------------------ */
  /* Maks. JV/File recommendation                                        */
  /* ------------------------------------------------------------------ */

  var MAX_JV_OPTIONS = [100, 250, 500, 1000, 2500, 5000, 10000];

  function recommendMaxJv(totalJvs, totalRows, options) {
    var allowed = (options && options.length ? options : MAX_JV_OPTIONS)
      .map(function (v) { return Number(v); })
      .filter(function (v) { return Number.isFinite(v) && v > 0; })
      .sort(function (a, b) { return a - b; });
    if (!allowed.length) allowed = MAX_JV_OPTIONS.slice();
    var jvs = Math.max(0, Math.floor(Number(totalJvs) || 0));
    var rows = Math.max(0, Number(totalRows) || 0);
    var fallback = allowed.indexOf(1000) >= 0 ? 1000 : allowed[0];
    if (!jvs) {
      return {
        value: fallback,
        batches: 0,
        totalJvs: 0,
        avgLines: 0,
        safeRange: [1000, 2500],
        reason: 'Belum ada data terverifikasi; 1.000 JV/file adalah titik aman umum untuk impor Accurate 5.'
      };
    }
    var avgLines = rows > 0 ? rows / jvs : 2;
    var best = null;
    for (var i = 0; i < allowed.length; i++) {
      var opt = allowed[i];
      var batches = Math.ceil(jvs / opt);
      var risk = Math.max(0, (opt - 2500) / 2500);
      if (avgLines >= 8 && opt > 1000) risk += ((opt - 1000) / 1500) * 0.75;
      var score = batches * 0.18 + risk * 2.2 + Math.abs(Math.log(opt / 1000)) * 0.03;
      if (!best || score < best.score - 1e-9) {
        best = { value: opt, batches: batches, score: score };
      }
    }
    var reason;
    if (avgLines >= 8) reason = 'JV dengan rata-rata ' + (Math.round(avgLines * 10) / 10) + ' baris akun lebih aman dipecah lebih kecil.';
    else if (jvs <= 1000) reason = 'Seluruh ' + formatInteger(jvs) + ' JV muat dalam 1 file XML dengan ukuran aman.';
    else if (best.batches <= 2) reason = formatInteger(jvs) + ' JV seimbang dalam ' + best.batches + ' file XML tanpa file terlalu besar.';
    else reason = formatInteger(jvs) + ' JV dipecah menjadi ' + best.batches + ' file XML agar impor tetap stabil dan tidak membebani Accurate.';
    return {
      value: best.value,
      batches: best.batches,
      totalJvs: jvs,
      avgLines: avgLines,
      safeRange: [1000, 2500],
      reason: reason
    };
  }

  /* ------------------------------------------------------------------ */
  /* ZIP filename tokens + Windows/illegal-character validation         */
  /* ------------------------------------------------------------------ */

  function expandZipTokens(template, context) {
    context = context || {};
    var now = context.now instanceof Date ? context.now : new Date();
    var tokens = {
      tanggal: now.getFullYear() + pad2(now.getMonth() + 1) + pad2(now.getDate()),
      waktu: pad2(now.getHours()) + pad2(now.getMinutes()) + pad2(now.getSeconds()),
      jumlah_jv: String(context.jvCount == null ? 0 : context.jvCount),
      jumlah_file: String(context.batchCount == null ? 0 : context.batchCount)
    };
    return String(template == null ? '' : template).replace(/\{(tanggal|waktu|jumlah_jv|jumlah_file)\}/gi, function (match, token) {
      return tokens[String(token).toLowerCase()] || match;
    });
  }

  function validateZipFileName(input, context) {
    var raw = String(input == null ? '' : input);
    var base = raw.replace(/\.zip$/i, '');
    function fail(message, filename) {
      return { ok: false, error: message, raw: raw, base: base, filename: filename || '' };
    }
    if (!base.trim()) return fail('Nama file ZIP wajib diisi.');
    if (/[\u0000-\u001F\u007F]/.test(base)) return fail('Nama file mengandung karakter kontrol yang tidak diizinkan.');
    var illegalMatches = base.match(/[<>:"/\\|?*]/g);
    if (illegalMatches) {
      var unique = illegalMatches.filter(function (ch, i, arr) { return arr.indexOf(ch) === i; }).join(' ');
      return fail('Nama file mengandung karakter ilegal: ' + unique + '. Hindari < > : " / \\ | ? *.');
    }
    if (/[ .]$/.test(base)) return fail('Nama file tidak boleh diakhiri spasi atau titik.');
    var rootSegment = base.split('.')[0].trim().toUpperCase();
    if (/^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$/.test(rootSegment)) {
      return fail('Nama "' + rootSegment + '" adalah nama reserved Windows dan tidak dapat digunakan.');
    }
    var expanded = expandZipTokens(base, context);
    if (!expanded || !expanded.trim()) return fail('Nama file ZIP wajib diisi.');
    if (/[\u0000-\u001F\u007F]/.test(expanded)) return fail('Nama file setelah token diperluas mengandung karakter kontrol.');
    if (/[<>:"/\\|?*]/.test(expanded)) return fail('Nama file setelah token diperluas mengandung karakter ilegal.');
    if (/[ .]$/.test(expanded)) return fail('Nama file setelah token diperluas tidak boleh diakhiri spasi atau titik.');
    var expandedRoot = expanded.split('.')[0].trim().toUpperCase();
    if (/^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$/.test(expandedRoot)) {
      return fail('Nama "' + expandedRoot + '" adalah nama reserved Windows dan tidak dapat digunakan.');
    }
    var filename = expanded + '.zip';
    if (filename.length > 255) return fail('Nama file terlalu panjang (maksimal 255 karakter termasuk .zip).', filename);
    return { ok: true, error: '', raw: raw, base: base, expanded: expanded, filename: filename };
  }

  /* ------------------------------------------------------------------ */
  /* CSV parser (supports quoted fields, embedded delimiters/newlines)   */
  /* ------------------------------------------------------------------ */

  function detectDelimiter(text) {
    var len = Math.min(text.length, 200000);
    var pos = 0;
    while (pos < len) {
      var end = pos;
      while (end < len && text.charAt(end) !== '\n' && text.charAt(end) !== '\r') end++;
      var line = text.slice(pos, end);
      if (line.replace(/^\uFEFF/, '').trim() !== '') {
        var counts = { ';': 0, ',': 0, '\t': 0, '|': 0 };
        var inQuotes = false;
        for (var i = 0; i < line.length; i++) {
          var ch = line.charAt(i);
          if (ch === '"') inQuotes = !inQuotes;
          else if (!inQuotes && counts[ch] !== undefined) counts[ch]++;
        }
        var best = ',';
        var bestCount = -1;
        [';', ',', '\t', '|'].forEach(function (candidate) {
          if (counts[candidate] > bestCount) {
            best = candidate;
            bestCount = counts[candidate];
          }
        });
        return { delimiter: best, skipChars: pos };
      }
      pos = end + 1;
    }
    return { delimiter: ',', skipChars: 0 };
  }

  /**
   * Parse CSV text and invoke onRow(fields, recordNumber) for each record.
   * onProgress(fraction) is called periodically. recordNumber starts at 1.
   */
  function parseCsv(text, onRow, onProgress) {
    if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
    var detected = detectDelimiter(text);
    var delimCode = detected.delimiter.charCodeAt(0);
    var len = text.length;
    var i = 0;
    var row = [];
    var field = '';
    var fieldStart = 0;
    var inQuotes = false;
    var recordNumber = 0;
    var lastProgress = 0;

    var emit = function (endIndex) {
      var value = field + text.slice(fieldStart, endIndex);
      row.push(value);
      recordNumber++;
      onRow(row, recordNumber);
      row = [];
      field = '';
    };

    for (; i < len; i++) {
      var code = text.charCodeAt(i);
      if (inQuotes) {
        if (code === 34) {
          if (text.charCodeAt(i + 1) === 34) {
            field += text.slice(fieldStart, i) + '"';
            i++;
            fieldStart = i + 1;
          } else {
            field += text.slice(fieldStart, i);
            inQuotes = false;
            fieldStart = i + 1;
          }
        }
      } else if (code === 34 && field === '' && fieldStart === i) {
        inQuotes = true;
        fieldStart = i + 1;
      } else if (code === delimCode) {
        row.push(field + text.slice(fieldStart, i));
        field = '';
        fieldStart = i + 1;
      } else if (code === 10 || code === 13) {
        emit(i);
        fieldStart = i + 1;
        if (code === 13 && text.charCodeAt(i + 1) === 10) {
          i++;
          fieldStart = i + 1;
        }
        if (onProgress && recordNumber - lastProgress >= 2048) {
          lastProgress = recordNumber;
          onProgress(len ? i / len : 1);
        }
      }
    }
    if (fieldStart < len || row.length > 0 || field.length > 0) {
      emit(len);
    }
    if (onProgress) onProgress(1);
    return { delimiter: detected.delimiter, records: recordNumber };
  }

  /**
   * Pretty-print the generated Accurate XML for human-readable previews.
   * The output remains valid XML with two-space indentation.
   */
  function prettyXml(xml, indentUnit) {
    if (!xml) return '';
    var indent = indentUnit == null ? '  ' : String(indentUnit);
    var rawTokens = String(xml).match(/<[^>]+>|[^<]+/g) || [];
    var tokens = [];
    for (var t = 0; t < rawTokens.length; t++) {
      var raw = rawTokens[t];
      if (raw.charAt(0) !== '<' && !raw.trim()) continue;
      tokens.push(raw);
    }
    var lines = [];
    var depth = 0;
    function pad(level) {
      var out = '';
      for (var i = 0; i < level; i++) out += indent;
      return out;
    }
    for (var i = 0; i < tokens.length; i++) {
      var token = tokens[i];
      if (token.charAt(0) !== '<') {
        // Mixed-content text: keep it attached to the opening tag line.
        if (lines.length) lines[lines.length - 1] += token;
        else lines.push(token);
        continue;
      }
      if (token.indexOf('<?') === 0 || token.indexOf('<!') === 0) {
        lines.push(pad(depth) + token);
      } else if (token.indexOf('</') === 0) {
        depth = Math.max(0, depth - 1);
        lines.push(pad(depth) + token);
      } else if (/\/>$/.test(token)) {
        lines.push(pad(depth) + token);
      } else {
        var tagMatch = /^<([A-Za-z0-9_:-]+)/.exec(token);
        var next = tokens[i + 1];
        var after = tokens[i + 2];
        if (tagMatch && next && next.charAt(0) !== '<' && after === '</' + tagMatch[1] + '>') {
          lines.push(pad(depth) + token + next + after);
          i += 2;
        } else {
          lines.push(pad(depth) + token);
          depth++;
        }
      }
    }
    return lines.join('\n');
  }

  /* ------------------------------------------------------------------ */
  /* Account list parser (Accurate 5 export) + account definitions       */
  /* ------------------------------------------------------------------ */

  var ACCOUNT_NO_HEADERS = [
    'NO_AKUN', 'NOAKUN', 'NOMOR_AKUN', 'KODE_AKUN', 'KODE', 'NO_PERKIRAAN',
    'NOMOR_PERKIRAAN', 'ACCOUNT_NO', 'ACCOUNT_NUMBER', 'ACCOUNT', 'ACC_NO'
  ];
  var ACCOUNT_NAME_HEADERS = ['NAMA_AKUN', 'NAMA_PERKIRAAN', 'NAMA_REKENING', 'ACCOUNT_NAME', 'NAMA'];
  var ACCOUNT_TYPE_HEADERS = [
    'TIPE_AKUN', 'TIPE_INDUK', 'TIPE_INDUK_AKUN', 'KELOMPOK_AKUN', 'KATEGORI_AKUN',
    'ACCOUNT_TYPE', 'PARENT_TYPE', 'GROUP', 'KELOMPOK', 'TIPE'
  ];
  var ACCOUNT_BALANCE_HEADERS = ['SALDO', 'SALDO_AKHIR', 'SALDO_AWAL', 'BALANCE', 'ENDING_BALANCE', 'AMOUNT'];
  var ACCOUNT_NO_RE = /^[A-Za-z0-9][A-Za-z0-9._/-]*$/;
  var ACCOUNT_MAX_ROWS = 200000;
  var ACCOUNT_HEADER_SCAN_LIMIT = 250;
  var ACCOUNT_BALANCE_MARKERS = {
    D: 'debit', DR: 'debit', DEBIT: 'debit', DB: 'debit',
    K: 'credit', KR: 'credit', KREDIT: 'credit', CR: 'credit', CREDIT: 'credit'
  };

  /**
   * Normalize an Accurate account number while preserving meaningful
   * separators. Accurate exports in Indonesian locale store sub-account
   * separators as commas ("1000,01"); the app displays/canonicalizes them as
   * dots ("1000.01"). Numeric cells are returned without thousands grouping.
   */
  function normalizeAccountNumber(value) {
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return '';
      if (Number.isInteger(value)) return String(value);
      // Avoid scientific notation for normal account numbers while keeping
      // meaningful decimal separators (e.g. 1000.03 / 100001).
      var numText = String(value);
      if (/e/i.test(numText)) {
        try { numText = value.toFixed(8).replace(/0+$/, '').replace(/\.$/, ''); }
        catch (error) { numText = String(value); }
      }
      return numText.replace(/,/g, '.').trim();
    }
    var raw = toText(value).replace(/^\uFEFF/, '').replace(/^\s*'/, '').trim();
    if (!raw) return '';
    // Spreadsheet exports occasionally wrap account numbers in stray quotes.
    if (/^".*"$/.test(raw)) raw = raw.slice(1, -1).trim();
    if (!raw) return '';
    // Accurate stores sub-account levels with commas ("1000,03,01"); the app
    // canonicalizes them to dots. Leading zeros and other characters are kept.
    return raw.replace(/[,\uFF0C]/g, '.').replace(/\s+/g, '');
  }

  function accountNoOf(account) {
    if (!account) return '';
    return normalizeAccountNumber(account.no != null ? account.no : account.accountNo);
  }

  function compactAccountNo(value) {
    return normalizeAccountNumber(value).replace(/\./g, '').toUpperCase();
  }

  /**
   * Insert the standard Accurate sub-account dots for plain numeric codes when
   * no account catalog is available (XXXXXX -> XXXX.XX, XXXXXXXX -> XXXX.XX.XX).
   * Four-digit parent accounts (e.g. 1000) are valid without a dot. Returns null
   * when the undotted length cannot be mapped safely.
   */
  function insertDefaultAccountDots(value) {
    if (!/^\d+$/.test(value)) return value;
    if (value.length === 4) return value;
    if (value.length === 6) return value.slice(0, 4) + '.' + value.slice(4);
    if (value.length === 8) return value.slice(0, 4) + '.' + value.slice(4, 6) + '.' + value.slice(6);
    return null;
  }

  /**
   * Validate and canonicalize an account number for XML. When an active
   * account catalog is supplied it is authoritative: exact catalog codes are
   * preserved (including legitimate undotted codes such as 110302), while
   * undotted input that uniquely matches a dotted catalog code is formatted to
   * the catalog representation (100003 -> 1000.03). Unknown codes are rejected
   * with a clear message instead of emitting an invalid <GLACCOUNT>.
   */
  function resolveAccountNumber(value, accounts) {
    var normalized = normalizeAccountNumber(value);
    var original = String(value == null ? '' : value).trim();
    if (!normalized) {
      return { ok: false, empty: true, accountNo: '', formatted: false, original: original, error: '' };
    }
    if (hasIllegalXmlChars(normalized)) {
      return {
        ok: false,
        empty: false,
        accountNo: '',
        formatted: false,
        original: original,
        error: 'Account No. mengandung karakter kontrol yang tidak diizinkan XML.'
      };
    }
    if (!ACCOUNT_NO_RE.test(normalized)) {
      return {
        ok: false,
        empty: false,
        accountNo: '',
        formatted: false,
        original: original,
        error: 'Account No. tidak valid. Gunakan huruf, angka, titik, garis bawah, atau tanda hubung (contoh 0101, 1-1001, atau 1000.03.02).'
      };
    }

    var list = Array.isArray(accounts) ? accounts : [];
    if (list.length) {
      var compact = compactAccountNo(normalized);
      var exact = null;
      var compactMatches = [];
      for (var i = 0; i < list.length; i++) {
        var accNo = accountNoOf(list[i]);
        if (!accNo) continue;
        if (accNo === normalized) exact = list[i];
        if (compactAccountNo(accNo) === compact) compactMatches.push(list[i]);
      }
      if (exact) {
        var exactNo = accountNoOf(exact);
        return {
          ok: true, empty: false, accountNo: exactNo,
          formatted: exactNo !== original, account: exact, original: original, error: ''
        };
      }
      if (compactMatches.length === 1) {
        var matched = compactMatches[0];
        var matchedNo = accountNoOf(matched);
        return {
          ok: true, empty: false, accountNo: matchedNo,
          formatted: matchedNo !== original, account: matched, original: original, error: ''
        };
      }
      if (compactMatches.length > 1) {
        return {
          ok: false, empty: false, accountNo: '', formatted: false, original: original,
          error: 'Account No. "' + normalized + '" cocok dengan lebih dari satu akun pada daftar akun aktif. Gunakan nomor akun bertitik lengkap.'
        };
      }
      return {
        ok: false, empty: false, accountNo: '', formatted: false, original: original,
        error: 'Account No. "' + normalized + '" tidak ditemukan pada daftar akun aktif. Gunakan nomor akun bertitik sesuai daftar (contoh 1000.03).'
      };
    }

    // Without catalog context, keep already dotted codes and format plain
    // numeric sub-account codes into the conventional dotted representation.
    var canonical = normalized;
    if (normalized.indexOf('.') < 0 && /^\d+$/.test(normalized)) {
      var dotted = insertDefaultAccountDots(normalized);
      if (dotted === null) {
        return {
          ok: false, empty: false, accountNo: '', formatted: false, original: original,
          error: 'Account No. "' + normalized + '" harus menggunakan pemisah titik sesuai format daftar akun (contoh 1000.03 atau 1000.03.02).'
        };
      }
      canonical = dotted;
    }
    return {
      ok: true, empty: false, accountNo: canonical,
      formatted: canonical !== original, original: original, error: ''
    };
  }

  function resolveAccountReference(value, accounts) {
    var text = String(value == null ? '' : value).trim();
    if (!text) {
      return { ok: false, empty: true, account: null, accountNo: '', formatted: false, original: '', matchedBy: '', error: '' };
    }
    var list = Array.isArray(accounts) ? accounts : [];
    var normalized = normalizeAccountNumber(text);
    var numericError = '';
    if (!/\s/.test(text) && /\d/.test(normalized) && ACCOUNT_NO_RE.test(normalized)) {
      var numRes = resolveAccountNumber(text, list);
      if (numRes.ok) {
        var matchedAccount = numRes.account || null;
        if (!matchedAccount) {
          for (var n = 0; n < list.length; n++) {
            if (accountNoOf(list[n]) === numRes.accountNo) { matchedAccount = list[n]; break; }
          }
        }
        return {
          ok: true, empty: false, account: matchedAccount, accountNo: numRes.accountNo,
          formatted: !!numRes.formatted, original: numRes.original, matchedBy: 'number', error: ''
        };
      }
      numericError = numRes.error || '';
    }

    var lower = text.toLowerCase();
    var matches = [];
    for (var i = 0; i < list.length; i++) {
      var name = String(list[i] && list[i].name != null ? list[i].name : '').trim();
      if (name.toLowerCase() === lower) matches.push(list[i]);
    }
    if (matches.length === 1) {
      return {
        ok: true, empty: false, account: matches[0], accountNo: accountNoOf(matches[0]),
        formatted: false, original: text, matchedBy: 'name', error: ''
      };
    }
    if (matches.length > 1) {
      var exactName = matches.filter(function (acc) { return String(acc.name || '').trim() === text; });
      if (exactName.length === 1) {
        return {
          ok: true, empty: false, account: exactName[0], accountNo: accountNoOf(exactName[0]),
          formatted: false, original: text, matchedBy: 'name', error: ''
        };
      }
      return {
        ok: false, empty: false, account: null, accountNo: '', formatted: false, original: text, matchedBy: '',
        error: 'Nama atau No. Akun "' + text + '" ganda pada daftar akun aktif. Gunakan nama yang unik.'
      };
    }
    if (numericError) {
      return {
        ok: false, empty: false, account: null, accountNo: '', formatted: false, original: text, matchedBy: '',
        error: numericError
      };
    }
    return {
      ok: false, empty: false, account: null, accountNo: '', formatted: false, original: text, matchedBy: '',
      error: 'Nama atau No. Akun "' + text + '" tidak ditemukan pada daftar akun aktif.'
    };
  }

  function headerMatches(token, list) {
    return !!token && list.indexOf(token) >= 0;
  }

  function cellTextForParser(value) {
    if (value === null || value === undefined) return '';
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return '';
      return Number.isInteger(value) ? String(value) : String(value);
    }
    if (value instanceof Date) return isNaN(value.getTime()) ? '' : value.toISOString().slice(0, 10);
    return String(value).replace(/^\uFEFF/, '').trim();
  }

  function parseAccountBalanceCents(value) {
    if (value === null || value === undefined || value === '') return { cents: 0, error: null };
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return { cents: 0, error: 'Saldo bukan angka yang valid.' };
      var numCents = Math.round(value * 100);
      if (!Number.isSafeInteger(numCents) || Math.abs(numCents) > MAX_CENTS) return { cents: 0, error: 'Saldo terlalu besar.' };
      return { cents: numCents, error: null };
    }
    var rawText = String(value).replace(/\u00A0/g, ' ').trim();
    if (!rawText || /^(-|--|—|–)$/.test(rawText)) return { cents: 0, error: null };
    var text = rawText;
    var negative = false;

    // Accounting parentheses: (100.000) or (Rp 100.000,00).
    if (/^\(.*\)$/.test(text)) {
      negative = true;
      text = text.slice(1, -1).trim();
    }

    // D/K (Debit/Kredit) markers may appear before or after the amount.
    var marker = null;
    var tokens = text.split(/\s+/).filter(Boolean);
    if (tokens.length > 1) {
      var firstKey = tokens[0].replace(/\.$/, '').toUpperCase();
      var lastKey = tokens[tokens.length - 1].replace(/\.$/, '').toUpperCase();
      if (ACCOUNT_BALANCE_MARKERS[firstKey]) {
        marker = ACCOUNT_BALANCE_MARKERS[firstKey];
        text = tokens.slice(1).join(' ').trim();
      } else if (ACCOUNT_BALANCE_MARKERS[lastKey]) {
        marker = ACCOUNT_BALANCE_MARKERS[lastKey];
        text = tokens.slice(0, -1).join(' ').trim();
      }
    }
    if (!marker) {
      var attached = /^([+-]?\s*(?:\(?\s*(?:rp\.?|idr)?\s*[\d.,]+\s*\)?))\s*(DB|DR|DEBIT|CR|KR|KREDIT|D|K)\.?$/i.exec(text);
      if (attached) {
        marker = ACCOUNT_BALANCE_MARKERS[attached[2].toUpperCase()];
        text = attached[1].trim();
      }
    }
    if (marker === 'credit') negative = !negative;

    // Trailing minus (e.g. "100.000,00-") and leading minus/plus.
    if (/\s*-$/.test(text)) {
      negative = !negative;
      text = text.replace(/\s*-$/, '').trim();
    }
    if (/^-/.test(text)) {
      negative = !negative;
      text = text.slice(1).trim();
    } else if (/^\+/.test(text)) {
      text = text.slice(1).trim();
    }
    if (/^\(.*\)$/.test(text)) {
      negative = !negative;
      text = text.slice(1, -1).trim();
    }
    if (!text) return { cents: 0, error: 'Format saldo tidak dikenali: "' + String(value) + '".' };
    text = text.replace(/^(rp|idr|usd)\.?\s*/i, '').replace(/\b(rp|idr)\.?\s*/ig, '').trim();
    if (!text) return { cents: 0, error: 'Format saldo tidak dikenali: "' + String(value) + '".' };

    var normalized = normalizeDecimalString(text);
    if (!normalized || !normalized.value) return { cents: 0, error: 'Format saldo tidak dikenali: "' + String(value) + '".' };
    if (normalized.negative) negative = !negative;
    var cents = decimalToCents(normalized.value);
    if (cents === null) return { cents: 0, error: 'Saldo terlalu besar.' };
    return { cents: negative ? -cents : cents, error: null };
  }

  function detectAccountHeaderColumns(row) {
    if (!row || !row.length) return null;
    var found = { accountNo: -1, name: -1, type: -1, balance: -1 };
    for (var c = 0; c < row.length; c++) {
      var token = normalizeHeader(row[c]);
      if (!token) continue;
      if (found.accountNo < 0 && headerMatches(token, ACCOUNT_NO_HEADERS)) found.accountNo = c;
      else if (found.name < 0 && headerMatches(token, ACCOUNT_NAME_HEADERS)) found.name = c;
      else if (found.type < 0 && headerMatches(token, ACCOUNT_TYPE_HEADERS)) found.type = c;
      else if (found.balance < 0 && headerMatches(token, ACCOUNT_BALANCE_HEADERS)) found.balance = c;
    }
    if (found.accountNo >= 0 && found.name >= 0) return found;
    return null;
  }

  function accountColumnBounds(columns) {
    var nameEnd = columns.type > columns.name
      ? columns.type
      : (columns.balance > columns.name ? columns.balance : Number.MAX_SAFE_INTEGER);
    var typeEnd = columns.type >= 0
      ? (columns.balance > columns.type ? columns.balance : Number.MAX_SAFE_INTEGER)
      : -1;
    return { nameEnd: nameEnd, typeEnd: typeEnd };
  }

  function rowCellTexts(row) {
    var out = [];
    if (!row || !row.length) return out;
    for (var c = 0; c < row.length; c++) {
      var t = cellTextForParser(row[c]);
      if (t) out.push({ col: c, text: t });
    }
    return out;
  }

  function isSeparatorRow(row) {
    var cells = rowCellTexts(row);
    if (!cells.length) return true;
    var joined = cells.map(function (cell) { return cell.text; }).join(' ');
    return /^[\s\-–—=_.,:*|\\/]+$/.test(joined) && !/[A-Za-z0-9]/.test(joined);
  }

  /**
   * Non-data rows are titles, report metadata, printed timestamps, page
   * numbers and repeated headers. Detect them structurally so genuine data
   * rows with a missing/broken account number can still be reported clearly.
   */
  function isKnownNonDataRow(row, columns) {
    var cells = rowCellTexts(row);
    if (!cells.length) return true;
    if (isSeparatorRow(row)) return true;
    var joined = cells.map(function (cell) { return cell.text; }).join(' ').replace(/\s+/g, ' ').trim();
    if (!joined) return true;
    if (/^ACCURATE\b/i.test(joined) || /^PT\.?\s+/i.test(joined)) return true;
    if (/^Cetak\s+di\b/i.test(joined) || /^Dicetak\b/i.test(joined)) return true;
    if (/^Daftar\s+Akun\b/i.test(joined) || /^Daftar\s+Perkiraan\b/i.test(joined)) return true;
    if (/^Per\s+(Tgl|Tanggal)\b/i.test(joined)) return true;
    if (/^Filter\s+berdasarkan\b/i.test(joined)) return true;
    if (/^(Halaman|Page)\s+\d+/i.test(joined)) return true;
    if (/^Printed\b/i.test(joined) || /^Tanggal\s+Cetak\b/i.test(joined)) return true;
    if (/^Laporan\b/i.test(joined)) return true;
    if (/^(Sub\s*Total|Grand\s*Total|Total|Jumlah|Jml)\b/i.test(joined)) return true;
    if (/^[-–—]?\s*\d+\s*[-–—]?$/.test(joined) && cells.length === 1 &&
        (cells[0].col < columns.accountNo || (columns.balance >= 0 && cells[0].col > columns.balance))) return true;
    // Anything living only in the preface/footer columns outside the
    // account-name/type/balance bands is also report furniture.
    var hasDataBandContent = false;
    for (var i = 0; i < cells.length; i++) {
      var col = cells[i].col;
      if (col >= columns.name && col < (columns.balance > columns.name ? columns.balance : Number.MAX_SAFE_INTEGER)) {
        hasDataBandContent = true;
        break;
      }
      if (columns.balance >= 0 && col >= columns.balance) {
        hasDataBandContent = true;
        break;
      }
      if (columns.type >= 0 && col >= columns.type && (columns.balance < 0 || col < columns.balance)) {
        hasDataBandContent = true;
        break;
      }
    }
    return !hasDataBandContent;
  }

  /**
   * Parse a 2D grid of an Accurate 5 "Daftar Akun" export (including .xls).
   * Detects the header row, flexible columns (No. Akun, Nama Akun, Tipe Akun,
   * Saldo), indented account number columns (B/C/D), merged cells, repeated
   * headers on later pages, and footer metadata. Always sets openingBalanceCents
   * to 0 for a clean starting point.
   */
  function parseAccountSheet(rows, options) {
    options = options || {};
    var sheetName = String(options.sheetName || '').trim();
    var grid = Array.isArray(rows) ? rows : [];
    var warnings = [];
    var errors = [];
    var headerRow = -1;
    var columns = { accountNo: -1, name: -1, type: -1, balance: -1 };
    var scanLimit = Math.min(grid.length, options.headerScanLimit || ACCOUNT_HEADER_SCAN_LIMIT);

    for (var r = 0; r < scanLimit; r++) {
      var found = detectAccountHeaderColumns(grid[r]);
      if (found) {
        headerRow = r;
        columns = found;
        break;
      }
    }

    if (headerRow < 0) {
      return {
        ok: false,
        accounts: [],
        errors: ['Header daftar akun tidak ditemukan. Gunakan file ekspor Accurate 5 yang memiliki kolom "No. Akun", "Nama Akun", "Tipe Akun", dan "Saldo".'],
        warnings: warnings,
        meta: {
          headerRow: 0, columns: columns, rawCount: 0, skippedRows: 0, count: 0,
          skippedHeaderRows: 0, skippedNonDataRows: 0, duplicateCount: 0,
          sheetName: sheetName
        }
      };
    }

    var bounds = accountColumnBounds(columns);
    var rawCount = 0;
    var skipped = 0;
    var skippedHeaderRows = 0;
    var skippedNonDataRows = 0;
    var duplicateCount = 0;
    var seen = new Map();
    var accounts = [];

    function rowLabel(rowIndex) {
      return 'Baris ' + (rowIndex + 1) + (sheetName ? ' (sheet "' + sheetName + '")' : '');
    }

    for (var rr = headerRow + 1; rr < grid.length && rr < headerRow + 1 + ACCOUNT_MAX_ROWS; rr++) {
      var dataRow = grid[rr];
      if (!dataRow || !dataRow.length) continue;
      if (isSeparatorRow(dataRow)) { skippedNonDataRows++; continue; }

      // Repeated header on page 2+ (e.g. "No. Akun | Nama Akun | ... | Saldo").
      // Treat it as a structural header, not as an account/balance error, and
      // adopt its column layout in case the next page moves columns.
      var repeatedHeader = detectAccountHeaderColumns(dataRow);
      if (repeatedHeader) {
        columns = repeatedHeader;
        bounds = accountColumnBounds(columns);
        skippedHeaderRows++;
        continue;
      }

      // Titles, footers, subtotals and page markers are structural, even when
      // their label sits in the account-number column band.
      if (isKnownNonDataRow(dataRow, columns)) {
        skippedNonDataRows++;
        continue;
      }

      var accountNo = '';
      var accountCol = -1;
      var noEnd = columns.name > columns.accountNo ? columns.name : dataRow.length;
      for (var nc = columns.accountNo; nc < noEnd && nc < dataRow.length; nc++) {
        var nv = dataRow[nc];
        if (nv === null || nv === undefined || String(nv).trim() === '') continue;
        var candidate = normalizeAccountNumber(nv);
        if (!candidate) continue;
        accountNo = candidate;
        accountCol = nc;
        break;
      }
      if (!accountNo) {
        skipped++;
        warnings.push(rowLabel(rr) + ': No. Akun kosong pada baris data yang memiliki Nama/Tipe/Saldo dan dilewati.');
        continue;
      }
      rawCount++;

      var accountName = '';
      for (var mc = columns.name; mc < bounds.nameEnd && mc < dataRow.length; mc++) {
        var nameText = cellTextForParser(dataRow[mc]);
        if (nameText) { accountName = nameText.trim(); break; }
      }
      var accountType = '';
      if (columns.type >= 0) {
        for (var tc = columns.type; tc < bounds.typeEnd && tc < dataRow.length; tc++) {
          var typeText = cellTextForParser(dataRow[tc]);
          if (typeText) { accountType = typeText.trim(); break; }
        }
      }

      if (!accountName) {
        skipped++;
        warnings.push(rowLabel(rr) + ': No. Akun "' + accountNo + '" tidak memiliki Nama Akun dan dilewati.');
        continue;
      }
      if (!ACCOUNT_NO_RE.test(accountNo)) {
        skipped++;
        warnings.push(rowLabel(rr) + ': No. Akun "' + accountNo + '" memiliki format tidak valid dan dilewati.');
        continue;
      }
      if (seen.has(accountNo)) {
        skipped++;
        duplicateCount++;
        var existing = seen.get(accountNo);
        if (existing.name !== accountName) {
          warnings.push(rowLabel(rr) + ': No. Akun ganda ' + accountNo + ' ("' + existing.name + '" vs "' + accountName + '") dilewati.');
        } else {
          warnings.push(rowLabel(rr) + ': No. Akun ganda ' + accountNo + ' ("' + accountName + '") dilewati.');
        }
        continue;
      }

      var balanceCents = 0;
      if (columns.balance >= 0) {
        for (var bc = columns.balance; bc < dataRow.length; bc++) {
          var rawBalance = dataRow[bc];
          if (rawBalance === null || rawBalance === undefined || String(rawBalance).trim() === '') continue;
          var parsedBalance = parseAccountBalanceCents(rawBalance);
          if (parsedBalance.error) {
            warnings.push(rowLabel(rr) + ': ' + parsedBalance.error + ' Saldo dianggap 0.');
          } else {
            balanceCents = parsedBalance.cents;
          }
          break;
        }
      }

      // Compute hierarchy level from the indented account-number band. Merged
      // cells may have filled the band, so use the first non-empty column.
      var level = Math.max(1, accountCol - columns.accountNo + 1);
      var account = {
        no: accountNo,
        name: accountName,
        type: accountType || 'Tanpa Tipe',
        level: level,
        openingBalanceCents: balanceCents,
        endingBalanceCents: balanceCents
      };
      seen.set(accountNo, account);
      accounts.push(account);
    }

    if (!accounts.length) {
      errors.push('Tidak ada akun valid yang ditemukan pada file. Pastikan file berisi daftar akun ekspor Accurate 5.');
    }

    return {
      ok: accounts.length > 0 && errors.length === 0,
      accounts: accounts,
      errors: errors,
      warnings: warnings,
      meta: {
        headerRow: headerRow + 1,
        columns: {
          accountNo: columns.accountNo,
          name: columns.name,
          type: columns.type,
          balance: columns.balance
        },
        rawCount: rawCount,
        skippedRows: skipped,
        skippedHeaderRows: skippedHeaderRows,
        skippedNonDataRows: skippedNonDataRows,
        duplicateCount: duplicateCount,
        count: accounts.length,
        sheetName: sheetName
      }
    };
  }

  /**
   * Parse every sheet of an account workbook and merge the results. Sheets
   * without an account-list header (instructions, empty pages) are ignored;
   * every sheet containing a header contributes its accounts, and duplicate
   * account numbers across sheets are reported instead of silently dropped.
   */
  function parseAccountWorkbook(sheets, options) {
    options = options || {};
    var list = Array.isArray(sheets) ? sheets : [];
    var warnings = [];
    var errors = [];
    var accounts = [];
    var seen = new Map();
    var sheetResults = [];
    var rawCount = 0;
    var skippedRows = 0;
    var skippedHeaderRows = 0;
    var skippedNonDataRows = 0;
    var duplicateCount = 0;
    var firstHeaderRow = 0;
    var firstColumns = { accountNo: -1, name: -1, type: -1, balance: -1 };
    var firstSheetName = '';

    for (var i = 0; i < list.length; i++) {
      var entry = list[i];
      var sheetName = '';
      var grid = [];
      if (Array.isArray(entry)) {
        sheetName = (options.sheetNames && options.sheetNames[i]) || ('Sheet' + (i + 1));
        grid = entry;
      } else if (entry && typeof entry === 'object') {
        sheetName = String(entry.name || entry.sheetName || entry.sheet || '').trim() || ('Sheet' + (i + 1));
        grid = Array.isArray(entry.rows) ? entry.rows : (Array.isArray(entry.grid) ? entry.grid : []);
      }
      if (!grid.length) {
        sheetResults.push({ sheetName: sheetName, ok: false, headerFound: false, count: 0, rawCount: 0, skippedRows: 0, skippedHeaderRows: 0, skippedNonDataRows: 0, duplicateCount: 0, warnings: 0 });
        continue;
      }
      var result = parseAccountSheet(grid, Object.assign({}, options, { sheetName: sheetName }));
      var hasHeader = result.meta && result.meta.headerRow > 0;
      if (!hasHeader) {
        sheetResults.push({
          sheetName: sheetName, ok: false, headerFound: false, count: 0, rawCount: 0,
          skippedRows: 0, skippedHeaderRows: 0, skippedNonDataRows: 0, duplicateCount: 0, warnings: 0
        });
        continue;
      }
      if (!firstHeaderRow) {
        firstHeaderRow = result.meta.headerRow;
        firstColumns = result.meta.columns;
        firstSheetName = sheetName;
      }
      rawCount += result.meta.rawCount || 0;
      skippedRows += result.meta.skippedRows || 0;
      skippedHeaderRows += result.meta.skippedHeaderRows || 0;
      skippedNonDataRows += result.meta.skippedNonDataRows || 0;
      duplicateCount += result.meta.duplicateCount || 0;
      if (result.warnings && result.warnings.length) {
        for (var w = 0; w < result.warnings.length; w++) warnings.push(result.warnings[w]);
      }
      var addedForSheet = 0;
      for (var a = 0; a < result.accounts.length; a++) {
        var acc = result.accounts[a];
        if (seen.has(acc.no)) {
          duplicateCount++;
          skippedRows++;
          warnings.push('Sheet "' + sheetName + '": No. Akun ganda ' + acc.no + ' ("' + seen.get(acc.no).name + '" vs "' + acc.name + '") dilewati.');
          continue;
        }
        seen.set(acc.no, acc);
        accounts.push(acc);
        addedForSheet++;
      }
      sheetResults.push({
        sheetName: sheetName,
        ok: result.ok,
        headerFound: true,
        headerRow: result.meta.headerRow,
        columns: result.meta.columns,
        count: addedForSheet,
        rawCount: result.meta.rawCount || 0,
        skippedRows: result.meta.skippedRows || 0,
        skippedHeaderRows: result.meta.skippedHeaderRows || 0,
        skippedNonDataRows: result.meta.skippedNonDataRows || 0,
        duplicateCount: result.meta.duplicateCount || 0,
        warnings: (result.warnings || []).length,
        errors: (result.errors || []).slice()
      });
    }

    if (!accounts.length) {
      errors.push('Tidak ada akun valid yang ditemukan pada semua sheet file. Pastikan file berisi daftar akun ekspor Accurate 5 dengan kolom "No. Akun", "Nama Akun", "Tipe Akun", dan "Saldo".');
    }

    return {
      ok: accounts.length > 0 && errors.length === 0,
      accounts: accounts,
      errors: errors,
      warnings: warnings,
      meta: {
        headerRow: firstHeaderRow,
        columns: firstColumns,
        rawCount: rawCount,
        skippedRows: skippedRows,
        skippedHeaderRows: skippedHeaderRows,
        skippedNonDataRows: skippedNonDataRows,
        duplicateCount: duplicateCount,
        count: accounts.length,
        sheetName: firstSheetName,
        sheetCount: list.length,
        parsedSheetCount: sheetResults.filter(function (sheet) { return sheet.headerFound; }).length,
        sheets: sheetResults
      }
    };
  }

  function buildBulkSlotKeys(debitCount, creditCount) {
    var d = Number(debitCount);
    var c = Number(creditCount);
    if (!Number.isInteger(d) || !Number.isInteger(c) || d < 1 || c < 1) return [];
    var keys = [];
    for (var i = 1; i <= d; i++) keys.push({ key: 'debit-' + i, label: 'Debit ' + i, side: 'debit', slot: i });
    for (var j = 1; j <= c; j++) keys.push({ key: 'credit-' + j, label: 'Kredit ' + j, side: 'credit', slot: j });
    return keys;
  }

  function findCompositionGroups(groups, debitCount, creditCount) {
    var d = Number(debitCount);
    var c = Number(creditCount);
    if (!Number.isInteger(d) || !Number.isInteger(c) || d < 1 || c < 1) return [];
    return (Array.isArray(groups) ? groups : []).filter(function (grp) {
      return !!grp && grp.balanced === true && grp.debitCount === d && grp.creditCount === c;
    });
  }

  function groupAccountsByType(accounts) {
    var groups = [];
    var map = {};
    var list = Array.isArray(accounts) ? accounts : [];
    for (var i = 0; i < list.length; i++) {
      var acc = list[i];
      if (!acc || !acc.no) continue;
      var type = acc.type || 'Tanpa Tipe';
      if (!map[type]) {
        map[type] = { type: type, accounts: [] };
        groups.push(map[type]);
      }
      map[type].accounts.push(acc);
    }
    return groups;
  }

  function formatSignedMoneyIdr(cents) {
    var n = Number(cents) || 0;
    if (n > 0) return '+ ' + formatMoneyIdr(n);
    return formatMoneyIdr(n);
  }

  /**
   * Derive a display depth for an account row from available metadata
   * (account.level) and/or hierarchy separators in the account number.
   * No account numbers are hardcoded: explicit metadata establishes the
   * minimum depth, while dotted/comma codes still communicate nesting when a
   * source file has shallow or missing level information.
   */
  function resolveAccountLevel(account) {
    var code = '';
    var explicit = 0;
    if (account && typeof account === 'object') {
      code = account.no != null ? account.no : account.accountNo;
      explicit = Math.floor(Number(account.level));
      if (!Number.isFinite(explicit) || explicit < 1) explicit = 0;
    } else {
      code = account;
    }
    var text = String(code == null ? '' : code).trim();
    var clean = text.replace(/^[^0-9A-Za-z]+|[^0-9A-Za-z]+$/g, '');
    var segments = clean ? clean.split(/[.,:/\\-]+/).filter(Boolean) : [];
    var inferred = Math.max(1, segments.length);
    return Math.min(8, Math.max(explicit || 1, inferred));
  }

  /**
   * Sum Debit/Kredit over every transaction row, independently of whether an
   * account has been assigned yet. Used by the live totals in the definition
   * table and the live balance summary so pagination never changes the scope.
   */
  function computeDefinitionTotals(groups) {
    var list = Array.isArray(groups) ? groups : [];
    var totals = {
      debitCents: 0,
      creditCents: 0,
      diffCents: 0,
      rowCount: 0,
      groupCount: list.length,
      balancedGroupCount: 0,
      unbalancedGroupCount: 0,
      balanced: true
    };
    for (var g = 0; g < list.length; g++) {
      var grp = list[g];
      if (!grp) continue;
      if (grp.balanced) totals.balancedGroupCount++;
      var rows = Array.isArray(grp.rows) ? grp.rows : [];
      for (var i = 0; i < rows.length; i++) {
        var row = rows[i];
        if (!row) continue;
        totals.rowCount++;
        totals.debitCents += Number(row.debitCents) || 0;
        totals.creditCents += Number(row.creditCents) || 0;
      }
    }
    totals.diffCents = totals.debitCents - totals.creditCents;
    totals.balanced = totals.diffCents === 0;
    totals.unbalancedGroupCount = totals.groupCount - totals.balancedGroupCount;
    return totals;
  }

  /**
   * Analyze transaction input rows into balanced/unbalanced JV groups for the
   * "Definisi Nama & Nomor Akun" panel. Account No. is intentionally ignored
   * here; each line starts without a Nama Akun selection.
   */
  function buildTransactionDefinitions(rows, rowNumbers, options) {
    options = options || {};
    var list = Array.isArray(rows) ? rows : [];
    var date1904 = !!options.date1904;
    var groups = [];
    var groupMap = {};
    var rowCount = 0;
    var totalDebitCents = 0;
    var totalCreditCents = 0;

    function addGroupError(group, message) {
      if (group.errors.indexOf(message) < 0) group.errors.push(message);
    }

    for (var i = 0; i < list.length; i++) {
      var row = list[i];
      if (!row || isBlankRow(row)) continue;
      rowCount++;
      var rowNumber = rowNumbers && rowNumbers[i] ? rowNumbers[i] : i + 1;
      var jv = toText(row[0]);
      var dateRes = parseDateValue(row[1], date1904);
      var desc = toText(row[2]);
      var debitRes = parseAmountValue(row[4]);
      var creditRes = parseAmountValue(row[5]);
      var rowErrors = [];
      if (!jv) rowErrors.push('Voucher No. wajib diisi.');
      if (dateRes.error) rowErrors.push(dateRes.error);
      if (!desc) rowErrors.push('Description wajib diisi.');
      if (debitRes.error) rowErrors.push(debitRes.error);
      if (creditRes.error) rowErrors.push(creditRes.error);

      var debitCents = debitRes.error ? 0 : (debitRes.value || 0);
      var creditCents = creditRes.error ? 0 : (creditRes.value || 0);
      var side = 'unknown';
      if (!debitRes.error && !creditRes.error) {
        if (debitCents > 0 && creditCents > 0) {
          rowErrors.push('Isi hanya salah satu dari DEBIT atau CREDIT untuk setiap baris akun.');
        } else if (debitCents <= 0 && creditCents <= 0) {
          rowErrors.push('Salah satu dari DEBIT atau CREDIT harus lebih dari 0.');
        } else if (debitCents > 0) {
          side = 'debit';
        } else {
          side = 'credit';
        }
      }

      var key = jv || ('__row_' + rowNumber);
      var group = groupMap[key];
      if (!group) {
        group = {
          id: 'def-g-' + groups.length,
          voucher: jv,
          date: dateRes.iso || toText(row[1]),
          description: desc,
          rows: [],
          debitTotalCents: 0,
          creditTotalCents: 0,
          debitCount: 0,
          creditCount: 0,
          unknownCount: 0,
          balanced: false,
          compositionKey: '',
          errors: []
        };
        groupMap[key] = group;
        groups.push(group);
      }
      if (!group.date && dateRes.iso) group.date = dateRes.iso;
      if (!group.description && desc) group.description = desc;

      var line = {
        rowIndex: i,
        rowNumber: rowNumber,
        voucher: jv,
        date: dateRes.iso || toText(row[1]),
        description: desc,
        side: side,
        slot: 0,
        slotLabel: '',
        debitCents: debitCents,
        creditCents: creditCents,
        amountCents: side === 'credit' ? creditCents : debitCents,
        accountNo: '',
        accountName: '',
        errors: rowErrors
      };
      group.rows.push(line);
      group.debitTotalCents += debitCents;
      group.creditTotalCents += creditCents;
      totalDebitCents += debitCents;
      totalCreditCents += creditCents;
    }

    for (var g = 0; g < groups.length; g++) {
      var grp = groups[g];
      var dc = 0, cc = 0, uc = 0;
      for (var li = 0; li < grp.rows.length; li++) {
        var current = grp.rows[li];
        if (current.side === 'debit') {
          dc++;
          current.slot = dc;
          current.slotLabel = 'Debit ' + dc;
        } else if (current.side === 'credit') {
          cc++;
          current.slot = cc;
          current.slotLabel = 'Kredit ' + cc;
        } else {
          uc++;
          current.slot = uc;
          current.slotLabel = 'Baris ' + uc;
        }
      }
      grp.debitCount = dc;
      grp.creditCount = cc;
      grp.unknownCount = uc;
      grp.balanced = grp.debitTotalCents > 0 && grp.creditTotalCents > 0 &&
        grp.debitTotalCents === grp.creditTotalCents && uc === 0;
      grp.compositionKey = dc + 'd-' + cc + 'c' + (uc ? '-u' + uc : '');
      if (grp.debitTotalCents !== grp.creditTotalCents) {
        addGroupError(grp, 'Transaksi tidak seimbang: total debit ' + formatMoneyIdr(grp.debitTotalCents) +
          ', total kredit ' + formatMoneyIdr(grp.creditTotalCents) + '.');
      }
      if (grp.rows.length < 2) {
        addGroupError(grp, 'Minimal 2 baris akun (1 debit dan 1 kredit) diperlukan untuk satu transaksi.');
      } else if (!grp.debitCount || !grp.creditCount) {
        addGroupError(grp, 'Transaksi harus memiliki minimal satu baris debit dan satu baris kredit.');
      }
      if (uc > 0) addGroupError(grp, uc + ' baris belum memiliki nominal DEBIT atau CREDIT yang valid.');
    }

    return {
      ok: groups.length > 0,
      groups: groups,
      rowCount: rowCount,
      totalDebitCents: totalDebitCents,
      totalCreditCents: totalCreditCents
    };
  }

  /**
   * Compute live debit/credit/ending balances per account grouped by Tipe
   * Induk. entries: [{ accountNo, debitCents, creditCents }].
   */
  function computeAccountBalances(accounts, entries) {
    var list = Array.isArray(accounts) ? accounts : [];
    var movement = {};
    var listEntries = Array.isArray(entries) ? entries : [];
    for (var i = 0; i < listEntries.length; i++) {
      var e = listEntries[i];
      if (!e || !e.accountNo) continue;
      if (!movement[e.accountNo]) movement[e.accountNo] = { debitCents: 0, creditCents: 0, lines: 0 };
      movement[e.accountNo].debitCents += Number(e.debitCents) || 0;
      movement[e.accountNo].creditCents += Number(e.creditCents) || 0;
      movement[e.accountNo].lines++;
    }

    var out = [];
    var known = {};
    var totals = { debitCents: 0, creditCents: 0, balanceCents: 0, openingBalanceCents: 0 };
    for (var a = 0; a < list.length; a++) {
      var acc = list[a];
      if (!acc || !acc.no) continue;
      known[acc.no] = true;
      var mv = movement[acc.no] || { debitCents: 0, creditCents: 0, lines: 0 };
      var opening = Number(acc.openingBalanceCents) || 0;
      var balance = opening + mv.debitCents - mv.creditCents;
      out.push({
        no: acc.no,
        name: acc.name || '',
        type: acc.type || 'Tanpa Tipe',
        level: resolveAccountLevel(acc),
        openingBalanceCents: opening,
        debitCents: mv.debitCents,
        creditCents: mv.creditCents,
        balanceCents: balance,
        lines: mv.lines
      });
      totals.debitCents += mv.debitCents;
      totals.creditCents += mv.creditCents;
      totals.balanceCents += balance;
      totals.openingBalanceCents += opening;
    }

    var unmatched = { count: 0, debitCents: 0, creditCents: 0 };
    Object.keys(movement).forEach(function (key) {
      if (known[key]) return;
      unmatched.count++;
      unmatched.debitCents += movement[key].debitCents;
      unmatched.creditCents += movement[key].creditCents;
    });

    var grouped = groupAccountsByType(out).map(function (grp) {
      var g = { type: grp.type, accounts: grp.accounts, debitCents: 0, creditCents: 0, balanceCents: 0 };
      for (var j = 0; j < grp.accounts.length; j++) {
        g.debitCents += grp.accounts[j].debitCents;
        g.creditCents += grp.accounts[j].creditCents;
        g.balanceCents += grp.accounts[j].balanceCents;
      }
      return g;
    });

    return { accounts: out, groups: grouped, totals: totals, unmatched: unmatched };
  }

  /**
   * Normalize a source workbook filename into a safe ZIP base name.
   * Rules: strip extension, replace unsafe filename characters, trim
   * surrounding spaces/dots/underscores. Internal underscores and hyphens are
   * preserved (template2_one.xlsx -> template2_one, tplt1_.xlsx -> tplt1).
   */
  function sanitizeOutputBaseName(name, fallback) {
    var raw = String(name == null ? '' : name).trim();
    raw = raw.replace(/\.(xlsx|xlsm|xls|csv|tsv|txt)$/i, '');
    raw = raw.replace(/[\\/:*?"<>|\u0000-\u001F]+/g, '_');
    raw = raw.replace(/\s+/g, ' ').replace(/^[\s._-]+|[\s._-]+$/g, '');
    if (!raw) raw = String(fallback || 'file');
    if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(raw)) raw = '_' + raw;
    return raw.slice(0, 120) || 'file';
  }

  /**
   * Build collision-free output base names for a list of workbooks. Duplicate
   * names (including names that collide after normalization) receive _2, _3…
   */
  function buildUniqueOutputBaseNames(names, fallback) {
    var used = {};
    var out = [];
    for (var i = 0; i < (names || []).length; i++) {
      var base = sanitizeOutputBaseName(names[i], fallback);
      var candidate = base;
      var n = 2;
      while (used[candidate.toLowerCase()]) {
        candidate = base + '_' + n;
        n++;
      }
      used[candidate.toLowerCase()] = true;
      out.push(candidate);
    }
    return out;
  }

  /** Combine per-file verification summaries into one aggregate summary. */
  function combineVerificationSummaries(list) {
    var out = {
      totalRows: 0, skippedRows: 0, totalJvs: 0, validJvs: 0, invalidJvs: 0,
      errorCount: 0, errorStored: 0, errorsTruncated: false,
      totalDebit: 0, totalCredit: 0, totalDiff: 0, fileCount: 0
    };
    var items = Array.isArray(list) ? list : [];
    for (var i = 0; i < items.length; i++) {
      var s = items[i];
      if (!s) continue;
      out.fileCount++;
      out.totalRows += Number(s.totalRows) || 0;
      out.skippedRows += Number(s.skippedRows) || 0;
      out.totalJvs += Number(s.totalJvs) || 0;
      out.validJvs += Number(s.validJvs) || 0;
      out.invalidJvs += Number(s.invalidJvs) || 0;
      out.errorCount += Number(s.errorCount) || 0;
      out.errorStored += Number(s.errorStored) || 0;
      out.errorsTruncated = out.errorsTruncated || !!s.errorsTruncated;
      out.totalDebit += Number(s.totalDebit) || 0;
      out.totalCredit += Number(s.totalCredit) || 0;
    }
    out.totalDiff = out.totalDebit - out.totalCredit;
    return out;
  }

  return {
    COLUMNS: COLUMNS,
    TEMPLATE_COLUMNS: TEMPLATE_COLUMNS,
    REQUIRED_COLUMNS: REQUIRED_COLUMNS,
    LEGACY_IGNORED_COLUMNS: LEGACY_IGNORED_COLUMNS,
    OPTIONAL_COLUMNS: OPTIONAL_COLUMNS,
    DIRECT_INPUT_COLUMNS: DIRECT_INPUT_COLUMNS,
    COLUMN_LABELS: COLUMN_LABELS,
    TEMPLATE_HEADERS: TEMPLATE_HEADERS,
    HEADER_ALIASES: HEADER_ALIASES,
    DEFAULTS: DEFAULTS,
    ERROR_LIMIT: ERROR_LIMIT,
    XML_DECLARATION: XML_DECLARATION,
    XML_FOOTER: XML_FOOTER,
    normalizeHeader: normalizeHeader,
    fieldLabel: fieldLabel,
    matchHeaderField: matchHeaderField,
    validateTemplateHeaders: validateTemplateHeaders,
    hasIllegalXmlChars: hasIllegalXmlChars,
    isBlankRow: isBlankRow,
    columnLetter: columnLetter,
    mapHeaders: mapHeaders,
    toText: toText,
    escapeXml: escapeXml,
    parseAmountValue: parseAmountValue,
    parseRateValue: parseRateValue,
    formatCents: formatCents,
    formatMoneyIdr: formatMoneyIdr,
    formatInteger: formatInteger,
    parseDateValue: parseDateValue,
    serialToIso: serialToIso,
    createDataset: createDataset,
    addRow: addRow,
    finalizeDataset: finalizeDataset,
    getValidGroups: getValidGroups,
    previewRowsSlice: previewRowsSlice,
    sanitizeConfig: sanitizeConfig,
    buildXmlHeader: buildXmlHeader,
    buildJvXml: buildJvXml,
    buildPreviewXmlSlice: buildPreviewXmlSlice,
    prettyXml: prettyXml,
    primeAmountCents: primeAmountCents,
    parseAccurateXml: parseAccurateXml,
    MAX_JV_OPTIONS: MAX_JV_OPTIONS,
    recommendMaxJv: recommendMaxJv,
    expandZipTokens: expandZipTokens,
    validateZipFileName: validateZipFileName,
    detectDelimiter: detectDelimiter,
    parseCsv: parseCsv,
    normalizeAccountNumber: normalizeAccountNumber,
    resolveAccountNumber: resolveAccountNumber,
    resolveAccountReference: resolveAccountReference,
    parseAccountBalanceCents: parseAccountBalanceCents,
    parseAccountSheet: parseAccountSheet,
    parseAccountWorkbook: parseAccountWorkbook,
    buildBulkSlotKeys: buildBulkSlotKeys,
    findCompositionGroups: findCompositionGroups,
    groupAccountsByType: groupAccountsByType,
    buildTransactionDefinitions: buildTransactionDefinitions,
    computeDefinitionTotals: computeDefinitionTotals,
    resolveAccountLevel: resolveAccountLevel,
    computeAccountBalances: computeAccountBalances,
    formatSignedMoneyIdr: formatSignedMoneyIdr,
    errorSuggestion: errorSuggestion,
    sanitizeOutputBaseName: sanitizeOutputBaseName,
    buildUniqueOutputBaseNames: buildUniqueOutputBaseNames,
    combineVerificationSummaries: combineVerificationSummaries
  };
});
