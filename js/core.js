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

  var REQUIRED_COLUMNS = [
    'JV_NUMBER',
    'TRANS_DATE',
    'TRANS_DESCRIPTION',
    'GL_ACCOUNT',
    'DEBIT',
    'CREDIT'
  ];

  var OPTIONAL_COLUMNS = ['VENDOR_NO', 'CUSTOMER_NO', 'LINE_DESCRIPTION', 'CURRENCY', 'RATE'];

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

  var TEMPLATE_HEADERS = COLUMNS.map(function (name) { return COLUMN_LABELS[name]; });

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
   * Strict template header validation. A valid AkuratXML template has all ten
   * canonical columns (new Accurate labels or legacy headers), no duplicate
   * canonical fields, and only the optional CUSTOMER_NO extra.
   */
  function validateTemplateHeaders(rawHeaders) {
    var raw = rawHeaders || [];
    var mapped = mapHeaders(raw);
    var missing = COLUMNS.filter(function (name) { return mapped.map[name] === undefined; });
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
      sampleRows: [],
      allRows: [],
      sampleLimit: options.sampleLimit || 8
    };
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
        message: message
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
    var account = toText(values[3]);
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

    if (!account) addErr('GL_ACCOUNT', 'Account No. wajib diisi.');
    else if (hasIllegalXmlChars(account)) addErr('GL_ACCOUNT', 'Account No. mengandung karakter kontrol yang tidak diizinkan XML.');
    else if (!/^[A-Za-z0-9][A-Za-z0-9._-]*$/.test(account)) {
      addErr('GL_ACCOUNT', 'Account No. tidak valid. Gunakan huruf, angka, titik, garis bawah, atau tanda hubung (contoh 0101, 1-1001, atau 1000.03.02).');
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
      out += '<GLACCOUNT>' + escapeXml(line.account) + '</GLACCOUNT>';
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

  return {
    COLUMNS: COLUMNS,
    REQUIRED_COLUMNS: REQUIRED_COLUMNS,
    OPTIONAL_COLUMNS: OPTIONAL_COLUMNS,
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
    parseCsv: parseCsv
  };
});
