'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../js/core.js');

test('resolveAccountLevel uses explicit level metadata and code separators dynamically', () => {
  assert.equal(Core.resolveAccountLevel({ no: '110302', level: 1 }), 1);
  assert.equal(Core.resolveAccountLevel({ no: '1000.01', level: 2 }), 2);
  assert.equal(Core.resolveAccountLevel({ no: '1000.03.02', level: 4 }), 4);

  // No explicit metadata: derive nesting from supported separators.
  assert.equal(Core.resolveAccountLevel({ no: '1000' }), 1);
  assert.equal(Core.resolveAccountLevel({ no: '1000.01' }), 2);
  assert.equal(Core.resolveAccountLevel({ no: '1000,03,01' }), 3);
  assert.equal(Core.resolveAccountLevel({ no: '1000/03/01/02' }), 4);
  assert.equal(Core.resolveAccountLevel({ accountNo: '.1000.01.' }), 2);
  assert.equal(Core.resolveAccountLevel('1000.03.02'), 3);

  // Shallow metadata on a dotted code still communicates nesting, capped for display.
  assert.equal(Core.resolveAccountLevel({ no: '1000.03', level: 1 }), 2);
  assert.equal(Core.resolveAccountLevel({ no: '1.2.3.4.5.6.7.8.9.10' }), 8);
  assert.equal(Core.resolveAccountLevel(null), 1);
  assert.equal(Core.resolveAccountLevel({ no: '' }), 1);
});

test('computeDefinitionTotals sums every transaction row regardless of account assignment', () => {
  const groups = [
    {
      voucher: 'JV-1',
      balanced: true,
      rows: [
        { rowNumber: 1, debitCents: 125000, creditCents: 0, accountNo: '' },
        { rowNumber: 2, debitCents: 0, creditCents: 125000, accountNo: '1000.01' }
      ]
    },
    {
      voucher: 'JV-2',
      balanced: false,
      rows: [
        { rowNumber: 3, debitCents: 50000, creditCents: 0, errors: ['Akun belum dipilih'] },
        { rowNumber: 4, debitCents: 0, creditCents: 40000 },
        { rowNumber: 5, debitCents: 15000, creditCents: 0 }
      ]
    }
  ];

  const totals = Core.computeDefinitionTotals(groups);
  assert.equal(totals.debitCents, 190000);
  assert.equal(totals.creditCents, 165000);
  assert.equal(totals.diffCents, 25000);
  assert.equal(totals.rowCount, 5);
  assert.equal(totals.groupCount, 2);
  assert.equal(totals.balancedGroupCount, 1);
  assert.equal(totals.unbalancedGroupCount, 1);
  assert.equal(totals.balanced, false);

  // Account-balance totals only include mapped entries, while definition totals keep all rows.
  const accounts = [
    { no: '1000.01', name: 'Kas kecil', type: 'Kas/Bank', level: 2, openingBalanceCents: 0, endingBalanceCents: 0 }
  ];
  const entries = [
    { accountNo: '1000.01', debitCents: 0, creditCents: 125000 }
  ];
  const balances = Core.computeAccountBalances(accounts, entries);
  assert.equal(balances.totals.creditCents, 125000);
  assert.equal(totals.creditCents, 165000);
});

test('computeDefinitionTotals handles empty and unbalanced inputs safely', () => {
  const empty = Core.computeDefinitionTotals([]);
  assert.deepEqual(empty, {
    debitCents: 0,
    creditCents: 0,
    diffCents: 0,
    rowCount: 0,
    groupCount: 0,
    balancedGroupCount: 0,
    unbalancedGroupCount: 0,
    balanced: true
  });

  const malformed = Core.computeDefinitionTotals([
    null,
    { balanced: true, rows: null },
    { rows: [null, { debitCents: '1000', creditCents: 500 }] }
  ]);
  assert.equal(malformed.rowCount, 1);
  assert.equal(malformed.debitCents, 1000);
  assert.equal(malformed.creditCents, 500);
  assert.equal(malformed.diffCents, 500);
  assert.equal(malformed.balanced, false);
});
