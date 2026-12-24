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

  /* ------------------------------------------------------------------ */
  /* Text + escaping                                                     */
  /* ------------------------------------------------------------------ */

  function normalizeHeader(value) {
    return String(value == null ? '' : value)
      .replace(/^\uFEFF/, '')
      .trim()
      .toUpperCase()
      .replace(/[\s\-]+/g, '_')
      .replace(/[^A-Z0-9_]/g, '');
  }

  /**
   * Map a raw header row to canonical column positions.
   * Returns { map, missing, present, headerNames }.
   */
  function mapHeaders(rawHeaders) {
    var normalized = [];
    for (var i = 0; i < rawHeaders.length; i++) normalized.push(normalizeHeader(rawHeaders[i]));
    var map = {};
    for (var c = 0; c < COLUMNS.length; c++) {
      var idx = normalized.indexOf(COLUMNS[c]);
      if (idx >= 0) map[COLUMNS[c]] = idx;
    }
    // Optional customer column (not part of the default template, but accepted if added manually).
    var customerIdx = normalized.indexOf('CUSTOMER_NO');
    if (customerIdx >= 0) map.CUSTOMER_NO = customerIdx;
    var missing = REQUIRED_COLUMNS.filter(function (name) { return map[name] === undefined; });
    return { map: map, missing: missing, headerNames: normalized };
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
      if (!Number.isFinite(raw) || raw <= 0) return { rate: 1, text: '1', error: 'RATE harus berupa angka lebih besar dari 0.' };
      return { rate: raw, text: formatDecimalText(raw), error: null };
    }
    var s = String(raw).trim();
    if (!s) return { rate: 1, text: '1', error: null };
    var normalized = normalizeDecimalString(s);
    if (!normalized || normalized.negative) return { rate: 1, text: '1', error: 'RATE harus berupa angka lebih besar dari 0.' };
    var rawValue = normalized.value;
    var parts = rawValue.split('.');
    var whole = parts[0].replace(/^0+(?=\d)/, '');
    var frac = (parts[1] || '').replace(/0+$/, '');
    var text = frac ? whole + '.' + frac : whole;
    var rate = Number(text);
    if (!Number.isFinite(rate) || rate <= 0) return { rate: 1, text: '1', error: 'RATE harus berupa angka lebih besar dari 0.' };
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
    if (raw === null || raw === undefined || raw === '') return { iso: null, error: 'TRANS_DATE wajib diisi.' };
    if (raw instanceof Date) {
      if (isNaN(raw.getTime())) return { iso: null, error: 'Tanggal tidak valid.' };
      return { iso: raw.getUTCFullYear() + '-' + pad2(raw.getUTCMonth() + 1) + '-' + pad2(raw.getUTCDate()), error: null };
    }
    if (typeof raw === 'number') {
      if (!Number.isFinite(raw)) return { iso: null, error: 'Tanggal tidak valid.' };
      // 20261201 typed as a number is treated as YYYYMMDD, otherwise Excel serial.
      if (Number.isInteger(raw) && raw >= 19000101 && raw <= 99991231) {
        var isoNum = makeIso(Math.floor(raw / 10000), Math.floor((raw % 10000) / 100), raw % 100);
        if (isoNum) return { iso: isoNum, error: null };
      }
      var serialIso = serialToIso(raw, date1904);
      if (serialIso) return { iso: serialIso, error: null };
      return { iso: null, error: 'Tanggal tidak valid. Gunakan format YYYY-MM-DD atau serial date Excel.' };
    }
    var s = String(raw).trim();
    if (!s) return { iso: null, error: 'TRANS_DATE wajib diisi.' };

    var m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$/.exec(s);
    if (m) {
      var iso = makeIso(Number(m[1]), Number(m[2]), Number(m[3]));
      if (iso) return { iso: iso, error: null };
      return { iso: null, error: 'Tanggal tidak valid: "' + s + '".' };
    }
    m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(s);
    if (m) {
      // Day-first (Indonesian convention): 28/11/2026 -> 2026-11-28.
      var isoDmy = makeIso(Number(m[3]), Number(m[2]), Number(m[1]));
      if (isoDmy) return { iso: isoDmy, error: null };
      return { iso: null, error: 'Tanggal tidak valid: "' + s + '".' };
    }
    if (/^\d{8}$/.test(s)) {
      var isoCompact = makeIso(Number(s.slice(0, 4)), Number(s.slice(4, 6)), Number(s.slice(6, 8)));
      if (isoCompact) return { iso: isoCompact, error: null };
      return { iso: null, error: 'Tanggal tidak valid: "' + s + '".' };
    }
    if (/^\d+(\.\d+)?$/.test(s)) {
      var numericIso = serialToIso(Number(s), date1904);
      if (numericIso) return { iso: numericIso, error: null };
    }
    return { iso: null, error: 'Format tanggal tidak dikenali: "' + s + '". Gunakan YYYY-MM-DD atau serial date Excel.' };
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

  function recordError(ds, group, row, jv, field, message) {
    ds.errorCount++;
    if (ds.errors.length < ds.errorLimit) {
      ds.errors.push({ row: row, jv: jv || '', field: field, message: message });
    }
    if (group) group.err = true;
  }

  function isBlankRow(values) {
    for (var i = 0; i < COLUMNS.length; i++) {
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
    if (!jv) rowErrors.push(['JV_NUMBER', 'JV_NUMBER wajib diisi.']);

    var dateRes = parseDateValue(dateRaw, ds.date1904);
    if (dateRes.error) rowErrors.push(['TRANS_DATE', dateRes.error]);

    if (!desc) rowErrors.push(['TRANS_DESCRIPTION', 'TRANS_DESCRIPTION wajib diisi.']);
    if (!account) rowErrors.push(['GL_ACCOUNT', 'GL_ACCOUNT wajib diisi.']);

    var debitRes = parseAmountValue(debitRaw);
    if (debitRes.error) rowErrors.push(['DEBIT', debitRes.error]);
    var creditRes = parseAmountValue(creditRaw);
    if (creditRes.error) rowErrors.push(['CREDIT', creditRes.error]);

    var amount = 0;
    var side = 0; // 1 = debit, -1 = credit
    if (!debitRes.error && !creditRes.error) {
      var debit = debitRes.value || 0;
      var credit = creditRes.value || 0;
      if (debit > 0 && credit > 0) {
        rowErrors.push(['DEBIT/CREDIT', 'Isi hanya salah satu dari DEBIT atau CREDIT untuk setiap baris akun.']);
      } else if (debit === 0 && credit === 0) {
        rowErrors.push(['DEBIT/CREDIT', 'Salah satu dari DEBIT atau CREDIT harus lebih dari 0.']);
      } else if (debit > 0) {
        amount = debit;
        side = 1;
      } else {
        amount = -credit;
        side = -1;
      }
    }

    var currency = (currencyRaw || 'IDR').toUpperCase();
    if (!/^[A-Z0-9.]{1,12}$/.test(currency)) {
      rowErrors.push(['CURRENCY', 'Kode CURRENCY tidak valid. Gunakan kode 3 huruf seperti IDR atau USD.']);
    }

    var rateRes = parseRateValue(rateRaw);
    if (rateRes.error) rowErrors.push(['RATE', rateRes.error]);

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
          rowErrors.push(['TRANS_DATE', 'Tanggal berbeda dengan baris lain pada JV ' + jv + ' (seharusnya ' + group.date + ').']);
        }
      }
      if (desc) {
        if (!group.descSet) {
          group.desc = desc;
          group.descSet = true;
        } else if (group.desc !== desc) {
          rowErrors.push(['TRANS_DESCRIPTION', 'TRANS_DESCRIPTION berbeda dengan baris lain pada JV ' + jv + '.']);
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
    recordError(ds, group, group.firstRow, group.n, field, message);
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

  function getValidGroups(ds, skipInvalid) {
    if (!skipInvalid) return ds.groups.filter(function (g) { return !g.err; });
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
      accountCopyId: '',
      skipInvalid: !!config.skipInvalid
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
      out += '<CURRENCYNAME>' + escapeXml(line.currency) + '</CURRENCYNAME>';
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

  function buildPreviewXml(ds, config, maxJvs) {
    var valid = [];
    for (var i = 0; i < ds.groups.length && valid.length < (maxJvs || 2); i++) {
      if (!ds.groups[i].err) valid.push(ds.groups[i]);
    }
    if (!valid.length) return '';
    var cfg = sanitizeConfig(config);
    var out = buildXmlHeader(cfg);
    for (var j = 0; j < valid.length; j++) out += buildJvXml(valid[j], cfg.startingId + j);
    return out + XML_FOOTER;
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

  return {
    COLUMNS: COLUMNS,
    REQUIRED_COLUMNS: REQUIRED_COLUMNS,
    OPTIONAL_COLUMNS: OPTIONAL_COLUMNS,
    DEFAULTS: DEFAULTS,
    ERROR_LIMIT: ERROR_LIMIT,
    XML_DECLARATION: XML_DECLARATION,
    XML_FOOTER: XML_FOOTER,
    normalizeHeader: normalizeHeader,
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
    buildPreviewXml: buildPreviewXml,
    primeAmountCents: primeAmountCents,
    detectDelimiter: detectDelimiter,
    parseCsv: parseCsv
  };
});
