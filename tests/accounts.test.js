'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../js/core.js');

test('parseAccountWorkbook reads every sheet, repeated headers, merged labels, leading zeros and balances', () => {
  const sheet1 = [
    ['Laporan Daftar Akun', '', '', '', ''],
    ['No. Akun', '', 'Nama Akun', 'Tipe Akun', 'Saldo'],
    ['00100', '', 'Kas Kecil', 'Kas/Bank', 'Rp 1.234.567,89'],
    ['', '00100.01', 'Sub Kas', 'Kas/Bank', '(2.000)'],
    ['1000,01', '', 'Sub Akun Koma', 'Kas/Bank', '1,234,567.89 K'],
    ['Daftar Akun', '', '', '', ''],
    ['', '', '', '', ''],
    ['No. Akun', '', 'Nama Akun', 'Tipe Akun', 'Saldo'],
    ['00200', '', 'Pendapatan', 'Pendapatan', 'D 500.000'],
    ['00300', '', 'Beban Gaji', 'Beban', '- 100.000'],
    ['Total', '', '', '', '99.000'],
    ['Halaman 2 dari 2', '', '', '', ''],
    ['00400', '', 'Akun Rusak', 'Aset', 'saldo'],
    ['00100', '', 'Kas Kecil Duplikat', 'Kas/Bank', '1']
  ];
  const sheet2 = [
    ['Daftar Perkiraan', '', '', '', ''],
    ['No. Akun', '', 'Nama Akun', 'Tipe Akun', 'Saldo'],
    ['00500', '', 'Modal Awal', 'Modal', 'Rp 10.000,00'],
    ['00600', '', 'Akun Ganda Lintas Sheet', 'Aset', '0'],
    ['00100', '', 'Kas Kecil', 'Kas/Bank', '1']
  ];
  const sheet3 = [
    ['Petunjuk', 'Isi kolom sesuai format Accurate']
  ];

  const result = Core.parseAccountWorkbook([
    { name: 'Halaman 1', grid: sheet1 },
    { name: 'Halaman 2', grid: sheet2 },
    { name: 'Petunjuk', grid: sheet3 }
  ]);

  assert.equal(result.ok, true);
  assert.equal(result.accounts.length, 8);
  assert.deepEqual(result.accounts.map((account) => account.no), [
    '00100', '00100.01', '1000.01', '00200',
    '00300', '00400', '00500', '00600'
  ]);

  const byNo = Object.fromEntries(result.accounts.map((account) => [account.no, account]));
  assert.equal(byNo['00100'].name, 'Kas Kecil');
  assert.equal(byNo['00100'].openingBalanceCents, 123456789);
  assert.equal(byNo['00100'].level, 1);
  assert.equal(byNo['00100.01'].name, 'Sub Kas');
  assert.equal(byNo['00100.01'].level, 2);
  assert.equal(byNo['00100.01'].openingBalanceCents, -200000);
  assert.equal(byNo['1000.01'].openingBalanceCents, -123456789);
  assert.equal(byNo['00200'].openingBalanceCents, 50000000);
  assert.equal(byNo['00300'].openingBalanceCents, -10000000);
  assert.equal(byNo['00400'].openingBalanceCents, 0);
  assert.equal(byNo['00500'].openingBalanceCents, 1000000);
  assert.equal(byNo['00500'].name, 'Modal Awal');

  // Repeated "Saldo" headers must be silently treated as structure.
  assert.equal(result.warnings.some((warning) => /Baris 8\b.*saldo/i.test(warning)), false);
  // Genuine malformed balance data still reports the real Excel row number.
  assert.equal(
    result.warnings.some((warning) => /Baris 13 \(sheet "Halaman 1"\).*Format saldo tidak dikenali: "saldo"/.test(warning)),
    true,
    result.warnings.join('\n')
  );
  // Duplicates are reported and skipped rather than overwriting existing accounts.
  assert.equal(result.warnings.some((warning) => /No\. Akun ganda 00100/.test(warning)), true);
  assert.equal(result.warnings.some((warning) => /Sheet "Halaman 2": No\. Akun ganda 00100/.test(warning)), true);

  assert.equal(result.meta.sheetCount, 3);
  assert.equal(result.meta.parsedSheetCount, 2);
  assert.equal(result.meta.skippedHeaderRows, 1);
  assert.equal(result.meta.duplicateCount, 2);
  assert.equal(result.meta.sheets[2].headerFound, false);
  assert.equal(result.meta.sheets[2].count, 0);
});

test('parseAccountBalanceCents normalizes local and international formats', () => {
  const cases = [
    ['Rp 1.234.567,89', 123456789],
    ['1,234,567.89', 123456789],
    ['(100.000)', -10000000],
    ['100.000,00-', -10000000],
    ['K 250.000', -25000000],
    ['D 250.000', 25000000],
    [1234.56, 123456],
    ['', 0],
    ['-', 0]
  ];
  for (const [input, expected] of cases) {
    const parsed = Core.parseAccountBalanceCents(input);
    assert.equal(parsed.error, null, `input ${JSON.stringify(input)}`);
    assert.equal(parsed.cents, expected, `input ${JSON.stringify(input)}`);
  }
  assert.match(Core.parseAccountBalanceCents('saldo').error, /Format saldo tidak dikenali/);
});
