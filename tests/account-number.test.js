'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const Core = require('../js/core.js');

const ACCOUNTS = [
  { no: '1000', name: 'Kas & Bank', type: 'Kas/Bank' },
  { no: '1000.03', name: 'Bank', type: 'Kas/Bank' },
  { no: '1000.03.02', name: 'Bank USD', type: 'Kas/Bank' },
  { no: '1000.04', name: 'Kas Transfer', type: 'Kas/Bank' },
  { no: '110302', name: 'Account Receivable IDR', type: 'Akun Piutang' },
  { no: '6100', name: 'Biaya Pemasaran', type: 'Beban' }
];

function loadDefaultAccounts() {
  const code = fs.readFileSync(path.join(__dirname, '..', 'js', 'default-accounts.js'), 'utf8');
  const box = { window: {} };
  vm.runInNewContext(code, box);
  return box.window.ACCURATE_DEFAULT_ACCOUNTS.accounts;
}

function row(account, debit, credit, rowNumber) {
  return {
    values: ['JV-DOT-1', '2026-12-01', 'Uji format akun', account, debit, credit, '', '', 'IDR', 1],
    rowNumber: rowNumber || 1
  };
}

function datasetWith(rows, accounts) {
  const ds = Core.createDataset({ accounts: accounts || ACCOUNTS });
  rows.forEach((item, index) => Core.addRow(ds, item.values, item.rowNumber || index + 1));
  const summary = Core.finalizeDataset(ds);
  return { ds, summary };
}

test('dotted account numbers stay valid and are emitted in XML as dotted GLACCOUNT', () => {
  const dotted = Core.resolveAccountNumber('1000.03', ACCOUNTS);
  assert.equal(dotted.ok, true);
  assert.equal(dotted.accountNo, '1000.03');
  assert.equal(dotted.formatted, false);

  const { ds, summary } = datasetWith([
    row('1000.03', 125000, 0, 1),
    row('1000.04', 0, 125000, 2)
  ]);
  assert.equal(summary.errorCount, 0);
  const groups = Core.getValidGroups(ds);
  assert.equal(groups.length, 1);
  const xml = Core.buildJvXml(groups[0], 1);
  assert.match(xml, /<GLACCOUNT>1000\.03<\/GLACCOUNT>/);
  assert.match(xml, /<GLACCOUNT>1000\.04<\/GLACCOUNT>/);
  assert.doesNotMatch(xml, /<GLACCOUNT>100003<\/GLACCOUNT>/);
});

test('undotted input is formatted to the matching active catalog account for XML', () => {
  const formatted = Core.resolveAccountNumber('100003', ACCOUNTS);
  assert.equal(formatted.ok, true);
  assert.equal(formatted.accountNo, '1000.03');
  assert.equal(formatted.formatted, true);

  const deep = Core.resolveAccountNumber('10000302', ACCOUNTS);
  assert.equal(deep.ok, true);
  assert.equal(deep.accountNo, '1000.03.02');
  assert.equal(deep.formatted, true);

  const { ds, summary } = datasetWith([
    row('100003', 500000, 0, 1),
    row('100004', 0, 500000, 2)
  ]);
  assert.equal(summary.errorCount, 0);
  const groups = Core.getValidGroups(ds);
  assert.equal(groups.length, 1);
  const xml = Core.buildJvXml(groups[0], 1);
  assert.match(xml, /<GLACCOUNT>1000\.03<\/GLACCOUNT>/);
  assert.match(xml, /<GLACCOUNT>1000\.04<\/GLACCOUNT>/);
  assert.equal(ds.sampleRows[0].account, '1000.03');
});

test('legitimate undotted catalog accounts remain valid without forced dots', () => {
  const defaults = loadDefaultAccounts();
  for (const code of ['1000', '110302', '6100', '6101']) {
    const res = Core.resolveAccountNumber(code, defaults);
    assert.equal(res.ok, true, `default account ${code}`);
    assert.equal(res.accountNo, code);
    assert.equal(res.formatted, false);
  }

  const { ds, summary } = datasetWith([
    row('110302', 75000, 0, 1),
    row('6100', 0, 75000, 2)
  ], defaults);
  assert.equal(summary.errorCount, 0);
  const xml = Core.buildJvXml(Core.getValidGroups(ds)[0], 1);
  assert.match(xml, /<GLACCOUNT>110302<\/GLACCOUNT>/);
  assert.match(xml, /<GLACCOUNT>6100<\/GLACCOUNT>/);
});

test('unknown undotted input is rejected with a dotted-account validation message', () => {
  const res = Core.resolveAccountNumber('999999', ACCOUNTS);
  assert.equal(res.ok, false);
  assert.match(res.error, /tidak ditemukan pada daftar akun aktif/);
  assert.match(res.error, /bertitik/);

  const { ds, summary } = datasetWith([
    row('999999', 10000, 0, 1),
    row('1000.03', 0, 10000, 2)
  ]);
  assert.ok(summary.errorCount > 0);
  assert.equal(ds.errors[0].field, 'GL_ACCOUNT');
  assert.match(ds.errors[0].message, /daftar akun aktif|bertitik/);
  assert.equal(Core.getValidGroups(ds).length, 0);
});

test('fallback formatting handles undotted sub-account codes when no catalog is supplied', () => {
  assert.equal(Core.resolveAccountNumber('100003').accountNo, '1000.03');
  assert.equal(Core.resolveAccountNumber('10000302').accountNo, '1000.03.02');
  assert.equal(Core.resolveAccountNumber('1000').accountNo, '1000');
  const invalid = Core.resolveAccountNumber('12345');
  assert.equal(invalid.ok, false);
  assert.match(invalid.error, /pemisah titik/);

  const { ds, summary } = datasetWith([
    row('100003', 20000, 0, 1),
    row('100004', 0, 20000, 2)
  ], null);
  assert.equal(summary.errorCount, 0);
  const xml = Core.buildJvXml(Core.getValidGroups(ds)[0], 1);
  assert.match(xml, /<GLACCOUNT>1000\.03<\/GLACCOUNT>/);
  assert.match(xml, /<GLACCOUNT>1000\.04<\/GLACCOUNT>/);
});

test('account reference resolves names, dotted numbers, comma input and undotted numbers', () => {
  const byName = Core.resolveAccountReference('Bank', ACCOUNTS);
  assert.equal(byName.ok, true);
  assert.equal(byName.accountNo, '1000.03');
  assert.equal(byName.matchedBy, 'name');
  assert.equal(byName.formatted, false);

  const byNumber = Core.resolveAccountReference('100003', ACCOUNTS);
  assert.equal(byNumber.ok, true);
  assert.equal(byNumber.matchedBy, 'number');
  assert.equal(byNumber.account.name, 'Bank');
  assert.equal(byNumber.accountNo, '1000.03');
  assert.equal(byNumber.formatted, true);

  const byComma = Core.resolveAccountReference('1000,03', ACCOUNTS);
  assert.equal(byComma.ok, true);
  assert.equal(byComma.accountNo, '1000.03');

  const missingNumber = Core.resolveAccountReference('999999', ACCOUNTS);
  assert.equal(missingNumber.ok, false);
  assert.match(missingNumber.error, /daftar akun aktif/);

  const missingName = Core.resolveAccountReference('Akun Tidak Ada', ACCOUNTS);
  assert.equal(missingName.ok, false);
  assert.match(missingName.error, /Nama atau No\. Akun/);
});
