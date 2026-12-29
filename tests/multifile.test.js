'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../js/core.js');

test('sanitizeOutputBaseName normalizes template filenames for folder and ZIP names', () => {
  assert.equal(Core.sanitizeOutputBaseName('tplt1_.xlsx'), 'tplt1');
  assert.equal(Core.sanitizeOutputBaseName('template2_one.xlsx'), 'template2_one');
  assert.equal(Core.sanitizeOutputBaseName('  Laporan JV 2026 .XLSX '), 'Laporan JV 2026');
  assert.equal(Core.sanitizeOutputBaseName('a/b:c?.xlsx'), 'a_b_c');
  assert.equal(Core.sanitizeOutputBaseName('CON.xlsx'), '_CON');
  assert.equal(Core.sanitizeOutputBaseName('   ', 'fallback'), 'fallback');
});

test('buildUniqueOutputBaseNames suffixes duplicate and normalized-colliding names', () => {
  assert.deepEqual(Core.buildUniqueOutputBaseNames([
    'tplt1_.xlsx',
    'tplt1.xlsx',
    'template2_one.xlsx',
    'TPLT1.xlsx'
  ]), ['tplt1', 'tplt1_2', 'template2_one', 'TPLT1_3']);
});

test('combineVerificationSummaries aggregates rows, JVs, balances, and error flags', () => {
  const combined = Core.combineVerificationSummaries([
    {
      totalRows: 10, skippedRows: 2, totalJvs: 4, validJvs: 4, invalidJvs: 0,
      errorCount: 0, errorStored: 0, errorsTruncated: false,
      totalDebit: 120000, totalCredit: 120000
    },
    {
      totalRows: 7, skippedRows: 1, totalJvs: 3, validJvs: 2, invalidJvs: 1,
      errorCount: 2, errorStored: 1, errorsTruncated: true,
      totalDebit: 50000, totalCredit: 45000
    }
  ]);
  assert.deepEqual(combined, {
    totalRows: 17,
    skippedRows: 3,
    totalJvs: 7,
    validJvs: 6,
    invalidJvs: 1,
    errorCount: 2,
    errorStored: 1,
    errorsTruncated: true,
    totalDebit: 170000,
    totalCredit: 165000,
    totalDiff: 5000,
    fileCount: 2
  });
});

test('combineVerificationSummaries ignores empty entries and supports an empty input', () => {
  assert.equal(Core.combineVerificationSummaries([null, undefined]).fileCount, 0);
  assert.equal(Core.combineVerificationSummaries(null).totalRows, 0);
});

test('errorSuggestion returns field-specific actionable guidance', () => {
  assert.match(Core.errorSuggestion('JV_NUMBER', 'wajib diisi'), /Voucher No\./);
  assert.match(Core.errorSuggestion('TRANS_DATE', 'tanggal tidak konsisten berbeda'), /Samakan Date/);
  assert.match(Core.errorSuggestion('TRANS_DATE', 'format tidak dikenali'), /YYYY-MM-DD/);
  assert.match(Core.errorSuggestion('GL_ACCOUNT', 'tidak ditemukan'), /daftar akun aktif/i);
  assert.match(Core.errorSuggestion('DEBIT', 'negatif'), /tepat satu sisi/);
  assert.match(Core.errorSuggestion('RATE', 'tidak valid'), /Nilai Tukar/);
  assert.match(Core.errorSuggestion('UNKNOWN_FIELD', 'apa saja'), /Periksa kembali/);
});
