'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Storage = require('../js/storage.js');

const DAY = 24 * 60 * 60 * 1000;

function makeRecords(count, size) {
  const records = [];
  for (let i = 0; i < count; i++) {
    records.push({
      id: 'snap-' + String(i).padStart(4, '0'),
      createdAt: 1700000000000 + i * 1000,
      compressedSize: size
    });
  }
  return records;
}

test('storage constants define the 1000 snapshot and 512 MB hard caps', () => {
  assert.equal(Storage.DB_VERSION, 4);
  assert.equal(Storage.HISTORY_LIMIT, 1000);
  assert.equal(Storage.HISTORY_DEFAULT_PRUNE_THRESHOLD, 500);
  assert.equal(Storage.HISTORY_MIN_PRUNE_THRESHOLD, 250);
  assert.equal(Storage.HISTORY_MAX_BYTES, 512 * 1024 * 1024);
});

test('planHistoryPrune removes the oldest snapshots down to the 1000 cap', () => {
  const records = makeRecords(1205, 10);
  const plan = Storage.planHistoryPrune(records, {
    maxEntries: 1000,
    maxBytes: Storage.HISTORY_MAX_BYTES
  });

  assert.equal(plan.pruned, 205);
  assert.equal(plan.remaining, 1000);
  assert.equal(plan.removedIds.length, 205);
  assert.equal(plan.removedIds[0], 'snap-0000');
  assert.equal(plan.removedIds[204], 'snap-0204');
  assert.equal(plan.keepIds.length, 1000);
  assert.equal(plan.keepIds[0], 'snap-0205');
  assert.equal(plan.keepIds[plan.keepIds.length - 1], 'snap-1204');
  assert.equal(plan.totalBytes, 10000);
});

test('planHistoryPrune never allows a configured cap above the 1000 hard limit', () => {
  const records = makeRecords(1100, 1);
  const plan = Storage.planHistoryPrune(records, { maxEntries: 5000 });
  assert.equal(plan.maxEntries, 1000);
  assert.equal(plan.remaining, 1000);
  assert.equal(plan.pruned, 100);
  assert.equal(plan.keepIds[0], 'snap-0100');
  assert.equal(plan.keepIds[plan.keepIds.length - 1], 'snap-1099');
});

test('planHistoryPrune defaults to 1000 snapshots and removes oldest first', () => {
  const records = makeRecords(1003, 5);
  const plan = Storage.planHistoryPrune(records);
  assert.equal(plan.maxEntries, 1000);
  assert.equal(plan.pruned, 3);
  assert.deepEqual(plan.removedIds, ['snap-0000', 'snap-0001', 'snap-0002']);
  assert.equal(plan.remaining, 1000);
});

test('planHistoryPrune enforces compressed byte limit and protects the newest snapshot', () => {
  const records = makeRecords(5, 100);
  const plan = Storage.planHistoryPrune(records, { maxEntries: 1000, maxBytes: 250 });
  assert.deepEqual(plan.removedIds, ['snap-0000', 'snap-0001', 'snap-0002']);
  assert.equal(plan.remaining, 2);
  assert.equal(plan.totalBytes, 200);
  assert.deepEqual(plan.keepIds, ['snap-0003', 'snap-0004']);

  const single = makeRecords(1, 1000);
  const protectedPlan = Storage.planHistoryPrune(single, { maxEntries: 1, maxBytes: 1 });
  assert.deepEqual(protectedPlan.removedIds, []);
  assert.deepEqual(protectedPlan.keepIds, ['snap-0000']);
  assert.equal(protectedPlan.remaining, 1);
});

test('computeAdaptiveThreshold starts at 500 and adjusts between 250 and 1000', () => {
  const initial = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: 0 }, 1000000, {}, null);
  assert.equal(initial.threshold, 500);
  assert.equal(initial.reason, 'initial-default');

  const now = 100 * DAY;
  const frequent = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: now - 0.5 * DAY }, now, {}, null);
  assert.equal(frequent.threshold, 550);
  assert.equal(frequent.reason, 'frequently-opened');

  const recent = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: now - 3 * DAY }, now, {}, null);
  assert.equal(recent.threshold, 525);
  assert.equal(recent.reason, 'recently-opened');

  const regular = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: now - 10 * DAY }, now, {}, null);
  assert.equal(regular.threshold, 500);
  assert.equal(regular.reason, 'regularly-opened');

  const lessFrequent = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: now - 20 * DAY }, now, {}, null);
  assert.equal(lessFrequent.threshold, 475);
  assert.equal(lessFrequent.reason, 'less-frequent');

  const infrequent = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: now - 45 * DAY }, now, {}, null);
  assert.equal(infrequent.threshold, 450);
  assert.equal(infrequent.reason, 'infrequent');

  const inactive = Storage.computeAdaptiveThreshold({ threshold: 500, lastOpenAt: now - 120 * DAY }, now, {}, null);
  assert.equal(inactive.threshold, 400);
  assert.equal(inactive.reason, 'long-inactive');

  const cappedHigh = Storage.computeAdaptiveThreshold({ threshold: 990, lastOpenAt: now - 0.5 * DAY }, now, {}, null);
  assert.equal(cappedHigh.threshold, 1000);

  const cappedLow = Storage.computeAdaptiveThreshold({ threshold: 300, lastOpenAt: now - 120 * DAY }, now, {}, null);
  assert.equal(cappedLow.threshold, 250);
});

test('computeAdaptiveThreshold accounts for IndexedDB quota pressure', () => {
  const now = 10 * DAY;
  const watch = Storage.computeAdaptiveThreshold(
    { threshold: 500, lastOpenAt: now - 0.5 * DAY }, now, {}, { usage: 750, quota: 1000 }
  );
  assert.equal(watch.threshold, 425);
  assert.equal(watch.reason, 'quota-watch');
  assert.equal(watch.usageRatio, 0.75);

  const pressure = Storage.computeAdaptiveThreshold(
    { threshold: 500, lastOpenAt: now - 0.5 * DAY }, now, {}, { usage: 900, quota: 1000 }
  );
  assert.equal(pressure.threshold, 350);
  assert.equal(pressure.reason, 'quota-pressure');

  const pressureLow = Storage.computeAdaptiveThreshold(
    { threshold: 300, lastOpenAt: now - 0.5 * DAY }, now, {}, { usage: 950, quota: 1000 }
  );
  assert.equal(pressureLow.threshold, 250);
});

test('adaptive threshold stays bounded across repeated opens', () => {
  let now = 100 * DAY;
  let policy = { threshold: 500, lastOpenAt: 0 };
  for (let i = 0; i < 40; i++) {
    const decision = Storage.computeAdaptiveThreshold(policy, now, {}, null);
    assert(decision.threshold >= 250 && decision.threshold <= 1000);
    policy = { threshold: decision.threshold, lastOpenAt: now };
    now += 0.25 * DAY;
  }
  assert.equal(policy.threshold, 1000);

  for (let i = 0; i < 40; i++) {
    const decision = Storage.computeAdaptiveThreshold(policy, now, {}, { usage: 99, quota: 100 });
    assert(decision.threshold >= 250 && decision.threshold <= 1000);
    policy = { threshold: decision.threshold, lastOpenAt: now };
    now += 100 * DAY;
  }
  assert.equal(policy.threshold, 250);
});
