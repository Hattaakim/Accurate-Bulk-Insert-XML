'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../js/core.js');

test('buildBulkSlotKeys creates dynamic debit and credit slots in order', () => {
  assert.deepEqual(Core.buildBulkSlotKeys(1, 1), [
    { key: 'debit-1', label: 'Debit 1', side: 'debit', slot: 1 },
    { key: 'credit-1', label: 'Kredit 1', side: 'credit', slot: 1 }
  ]);

  const keys = Core.buildBulkSlotKeys(3, 2);
  assert.equal(keys.length, 5);
  assert.deepEqual(keys.map((slot) => slot.key), [
    'debit-1', 'debit-2', 'debit-3', 'credit-1', 'credit-2'
  ]);
  assert.deepEqual(keys.map((slot) => slot.side), [
    'debit', 'debit', 'debit', 'credit', 'credit'
  ]);
  assert.equal(keys[4].label, 'Kredit 2');
});

test('buildBulkSlotKeys rejects non-positive and non-integer compositions', () => {
  for (const pair of [[0, 1], [1, 0], [-1, 2], [1.5, 1], [NaN, 1], ['abc', 1]]) {
    assert.deepEqual(Core.buildBulkSlotKeys(pair[0], pair[1]), [], `pair ${pair.join('/')}`);
  }
});

test('findCompositionGroups filters balanced groups by exact composition', () => {
  const groups = [
    { voucher: 'A', balanced: true, debitCount: 3, creditCount: 2 },
    { voucher: 'B', balanced: true, debitCount: 2, creditCount: 1 },
    { voucher: 'C', balanced: false, debitCount: 3, creditCount: 2 },
    { voucher: 'D', balanced: true, debitCount: 3, creditCount: 1 },
    { voucher: 'E', balanced: true, debitCount: 3, creditCount: 2 }
  ];

  assert.deepEqual(
    Core.findCompositionGroups(groups, 3, 2).map((group) => group.voucher),
    ['A', 'E']
  );
  assert.deepEqual(
    Core.findCompositionGroups(groups, 2, 1).map((group) => group.voucher),
    ['B']
  );
  assert.deepEqual(Core.findCompositionGroups(groups, 1, 1), []);
  assert.deepEqual(Core.findCompositionGroups(groups, 0, 0), []);
  assert.deepEqual(Core.findCompositionGroups(null, 1, 1), []);
});

test('symbolic JV definitions feed findCompositionGroups correctly', () => {
  // buildTransactionDefinitions consumes row arrays where index 0 = voucher,
  // 1 = date, 2 = description, 4 = debit, 5 = credit.
  const rows = [
    ['JV-3D2K', '2026-01-15', 'Tiga debit dua kredit', '', 100, 0],
    ['JV-3D2K', '2026-01-15', 'Tiga debit dua kredit', '', 200, 0],
    ['JV-3D2K', '2026-01-15', 'Tiga debit dua kredit', '', 300, 0],
    ['JV-3D2K', '2026-01-15', 'Tiga debit dua kredit', '', 0, 250],
    ['JV-3D2K', '2026-01-15', 'Tiga debit dua kredit', '', 0, 350],
    ['JV-2D1K', '2026-01-15', 'Dua debit satu kredit', '', 100, 0],
    ['JV-2D1K', '2026-01-15', 'Dua debit satu kredit', '', 200, 0],
    ['JV-2D1K', '2026-01-15', 'Dua debit satu kredit', '', 0, 300],
    ['JV-RUSAK', '2026-01-15', 'Tidak seimbang', '', 100, 0],
    ['JV-RUSAK', '2026-01-15', 'Tidak seimbang', '', 200, 0],
    ['JV-RUSAK', '2026-01-15', 'Tidak seimbang', '', 300, 0],
    ['JV-RUSAK', '2026-01-15', 'Tidak seimbang', '', 0, 100],
    ['JV-RUSAK', '2026-01-15', 'Tidak seimbang', '', 0, 100]
  ];
  const result = Core.buildTransactionDefinitions(rows);
  assert.equal(result.ok, true);
  assert.equal(result.groups.length, 3);

  const threeTwo = Core.findCompositionGroups(result.groups, 3, 2);
  assert.deepEqual(threeTwo.map((group) => group.voucher), ['JV-3D2K']);
  assert.equal(threeTwo[0].balanced, true);

  const twoOne = Core.findCompositionGroups(result.groups, 2, 1);
  assert.deepEqual(twoOne.map((group) => group.voucher), ['JV-2D1K']);

  const oneOne = Core.findCompositionGroups(result.groups, 1, 1);
  assert.deepEqual(oneOne, []);
  assert.equal(result.groups.find((group) => group.voucher === 'JV-RUSAK').balanced, false);
});
