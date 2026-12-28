'use strict';
const path = require('path');
const { chromium } = require('/home/runner/.local/share/omgithub-playwright/node_modules/playwright-core');

const BASE = process.env.BASE_URL || 'http://127.0.0.1:4180/index.html';
const SHOTS = '.tmp/screenshots/after';
const failures = [];
function check(cond, msg) {
  if (!cond) failures.push(msg);
  console.log((cond ? 'PASS' : 'FAIL') + ' ' + msg);
}
function attachErrors(page, bucket) {
  page.on('console', m => { if (m.type() === 'error') bucket.console.push(m.text()); });
  page.on('pageerror', e => bucket.page.push(String(e)));
  page.on('response', r => { if (r.status() >= 400 && r.url().startsWith('http://127.0.0.1:4180')) bucket.http.push(r.status() + ' ' + r.url()); });
}
async function waitReady(page) {
  await page.waitForFunction(() => {
    const loader = document.getElementById('appLoader');
    return !loader || loader.hidden || getComputedStyle(loader).opacity === '0' || loader.offsetParent === null;
  }, { timeout: 15000 }).catch(() => {});
  await page.waitForTimeout(900);
}
async function setupDemo(page) {
  await page.click('#loadDemoBtn');
  await page.waitForTimeout(900);
  await page.click('#applyDataBtn');
  await page.waitForFunction(() => !document.getElementById('accountCard').hidden, { timeout: 8000 });
  await page.waitForTimeout(450);
}

(async () => {
  const browser = await chromium.launch({ executablePath: '/usr/bin/chromium', headless: true, args: ['--no-sandbox'] });

  // ------------------------------------------------------------------
  // A. Unbalanced direct input: all-row totals, warn status, live sync
  // ------------------------------------------------------------------
  {
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();
    const errors = { console: [], page: [], http: [] };
    attachErrors(page, errors);
    await page.goto(BASE, { waitUntil: 'networkidle' });
    await waitReady(page);
    await page.click('#sourceDirectTab');
    await page.waitForTimeout(250);
    const fillRow = async (idx, values) => {
      for (const [field, value] of Object.entries(values)) {
        await page.locator(`#directTableBody tr[data-row-index="${idx}"] input[data-field="${field}"]`).fill(String(value));
      }
    };
    await fillRow(0, {
      JV_NUMBER: 'JV-UNBAL', TRANS_DATE: '2026-12-28', TRANS_DESCRIPTION: 'Uji tidak seimbang',
      DEBIT: '1000', CREDIT: '0', CURRENCY: 'IDR', RATE: '1'
    });
    await fillRow(1, {
      JV_NUMBER: 'JV-UNBAL', TRANS_DATE: '2026-12-28', TRANS_DESCRIPTION: 'Uji tidak seimbang',
      DEBIT: '0', CREDIT: '900', CURRENCY: 'IDR', RATE: '1'
    });
    await page.waitForTimeout(250);
    check(!(await page.locator('#applyDataBtn').isDisabled()), 'direct input with 2 unbalanced rows enables apply');
    await page.click('#applyDataBtn');
    await page.waitForFunction(() => !document.getElementById('accountCard').hidden, { timeout: 8000 });
    await page.waitForTimeout(400);
    const defTotals = await page.evaluate(() => ({
      debit: document.getElementById('definitionTotalDebit').textContent,
      credit: document.getElementById('definitionTotalCredit').textContent,
      diff: document.getElementById('definitionTotalDiff').textContent,
      status: document.getElementById('definitionTotalStatus').textContent,
      tone: document.getElementById('definitionTotalStatusCard').dataset.tone,
      debitSub: document.getElementById('definitionTotalDebitSub').textContent,
      groups: document.querySelectorAll('.definition-group').length
    }));
    check(defTotals.debit === 'Rp 1.000' && defTotals.credit === 'Rp 900' && defTotals.groups === 1, 'unbalanced direct input totals sum every row across the group');
    check(defTotals.diff === '+ Rp 100' && defTotals.tone === 'warn' && /Tidak seimbang/.test(defTotals.status), 'definition totals show positive difference and warn status for unbalanced data');
    check(defTotals.debitSub === 'semua 2 baris transaksi', 'definition totals row-count subtitle counts all rows');

    await page.click('#accountBalanceBtn');
    await page.waitForTimeout(350);
    const liveBefore = await page.evaluate(() => ({
      debit: document.getElementById('accountLiveTotalDebit').textContent,
      credit: document.getElementById('accountLiveTotalCredit').textContent,
      diff: document.getElementById('accountLiveTotalDiff').textContent,
      statusText: document.getElementById('accountLiveStatusText').textContent,
      tone: document.getElementById('accountLiveStatusCard').dataset.tone,
      coverage: document.getElementById('accountLiveCoverage').textContent,
      meta: document.getElementById('accountLiveMeta').textContent
    }));
    check(liveBefore.debit === 'Rp 1.000' && liveBefore.credit === 'Rp 900' && liveBefore.diff === '+ Rp 100', 'live balance repeats all-row debit/credit/difference even with zero mapped rows');
    check(liveBefore.tone === 'warn' && /Tidak seimbang/.test(liveBefore.statusText), 'live balance shows warn status for unbalanced data');
    check(/2 baris transaksi dihitung pada Total Debit\/Kredit/.test(liveBefore.coverage) && /0 baris terpetakan/.test(liveBefore.coverage) && /2 baris belum memiliki Nama Akun valid/.test(liveBefore.coverage), 'live balance coverage explains unmapped rows');
    const liveHierarchy = await page.evaluate(() => {
      const rows = [...document.querySelectorAll('#accountLiveBody tr:not(.account-live-type)')];
      const pick = no => rows.find(r => r.children[0].textContent.trim() === no);
      const a = pick('1000'), b = pick('1000.03');
      return {
        a: a ? { level: a.getAttribute('data-account-level'), pad: parseFloat(getComputedStyle(a.children[1]).paddingLeft) } : null,
        b: b ? { level: b.getAttribute('data-account-level'), pad: parseFloat(getComputedStyle(b.children[1]).paddingLeft) } : null
      };
    });
    check(liveHierarchy.a && liveHierarchy.b && liveHierarchy.a.level === '1' && liveHierarchy.a.pad === 12 &&
      liveHierarchy.b.level === '2' && liveHierarchy.b.pad === 28, 'default catalog hierarchy indentation derives level from metadata/code');
    await page.click('#accountLiveDialog [data-close-dialog]');
    await page.waitForTimeout(200);

    // Assign one row from picker and re-check live sync
    const input = page.locator('.def-name-input').first();
    await input.focus();
    await input.fill('kas kecil');
    await page.waitForTimeout(180);
    await input.press('Enter');
    await page.waitForTimeout(250);
    const defAfter = await page.evaluate(() => ({
      debit: document.getElementById('definitionTotalDebit').textContent,
      credit: document.getElementById('definitionTotalCredit').textContent,
      diff: document.getElementById('definitionTotalDiff').textContent
    }));
    check(defAfter.debit === 'Rp 1.000' && defAfter.credit === 'Rp 900' && defAfter.diff === '+ Rp 100', 'assigning or editing an account never changes transaction totals');
    await page.click('#accountBalanceBtn');
    await page.waitForTimeout(300);
    const liveAfter = await page.evaluate(() => ({
      coverage: document.getElementById('accountLiveCoverage').textContent,
      debit: document.getElementById('accountLiveTotalDebit').textContent,
      credit: document.getElementById('accountLiveTotalCredit').textContent,
      diff: document.getElementById('accountLiveTotalDiff').textContent
    }));
    check(/1 baris terpetakan/.test(liveAfter.coverage) && /1 baris belum memiliki Nama Akun valid/.test(liveAfter.coverage), 'live balance mapped/unmapped coverage updates live after edit');
    check(liveAfter.debit === 'Rp 1.000' && liveAfter.credit === 'Rp 900' && liveAfter.diff === '+ Rp 100', 'live balance totals stay complete after edit');
    await page.click('#accountLiveDialog [data-close-dialog]');
    await page.waitForTimeout(150);
    check(errors.console.length === 0 && errors.page.length === 0 && errors.http.length === 0,
      'unbalanced scenario has no console/page/HTTP errors' + (errors.console.length || errors.page.length || errors.http.length ? ': ' + JSON.stringify(errors) : ''));
    await context.close();
  }

  // ------------------------------------------------------------------
  // B. Offline PWA reload from precache after online install
  // ------------------------------------------------------------------
  {
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();
    const errors = { console: [], page: [], http: [] };
    attachErrors(page, errors);
    await page.goto(BASE, { waitUntil: 'networkidle' });
    await waitReady(page);
    const sw = await page.evaluate(async () => {
      const reg = await Promise.race([
        navigator.serviceWorker.ready,
        new Promise(resolve => setTimeout(() => resolve(null), 6000))
      ]);
      if (!reg) return { ready: false };
      return { ready: true, scope: reg.scope, active: reg.active && reg.active.state, controller: !!navigator.serviceWorker.controller };
    });
    check(sw.ready && sw.active === 'activated', 'service worker installed and activated');
    if (!sw.controller) {
      await page.reload({ waitUntil: 'networkidle' });
      await waitReady(page);
    }
    check(await page.evaluate(() => !!navigator.serviceWorker.controller), 'page is controlled by service worker before offline test');
    await context.setOffline(true);
    let offlineOk = true;
    try {
      await page.reload({ waitUntil: 'load', timeout: 15000 });
      await waitReady(page);
    } catch (error) {
      offlineOk = false;
      console.log('offline reload error', error.message);
    }
    const offlineState = offlineOk ? await page.evaluate(() => ({
      title: document.title,
      build: document.getElementById('aboutBuild') ? document.getElementById('aboutBuild').textContent.trim() : '',
      hasTotals: !!document.getElementById('definitionTotals'),
      cssLoaded: getComputedStyle(document.querySelector('.card')).borderRadius !== '0px',
      controller: !!navigator.serviceWorker.controller
    })) : null;
    check(offlineOk && offlineState && offlineState.hasTotals && offlineState.cssLoaded && offlineState.build === '2026.12.28.1' && offlineState.controller,
      'offline reload serves cached app shell, CSS, metadata and build label' + (offlineState ? ': ' + JSON.stringify(offlineState) : ''));
    await context.setOffline(false);
    check(errors.page.length === 0, 'offline reload has no uncaught page errors' + (errors.page.length ? ': ' + errors.page.join(' | ') : ''));
    await context.close();
  }

  // ------------------------------------------------------------------
  // C. Desktop + mobile layout, clipping, picker bounds and screenshots
  // ------------------------------------------------------------------
  for (const [tag, width, height] of [['desktop', 1440, 900], ['mobile', 390, 844]]) {
    const context = await browser.newContext({ viewport: { width, height }, permissions: ['clipboard-read', 'clipboard-write'] });
    const page = await context.newPage();
    const errors = { console: [], page: [], http: [] };
    attachErrors(page, errors);
    await page.goto(BASE, { waitUntil: 'networkidle' });
    await waitReady(page);

    // Global params / root tag copy action
    await page.locator('#page-1').scrollIntoViewIfNeeded();
    await page.waitForTimeout(250);
    if (await page.locator('.root-details').evaluate(el => !el.open)) await page.locator('.root-details summary').click();
    await page.waitForTimeout(200);
    const rootLayout = await page.evaluate(() => {
      const btn = document.getElementById('copyRootBtn');
      const preview = document.getElementById('rootPreview');
      const br = btn.getBoundingClientRect();
      const pr = preview.getBoundingClientRect();
      return {
        btnInViewport: br.width > 0 && br.left >= 0 && br.right <= innerWidth && br.top >= 0,
        previewInViewport: pr.left >= 0 && pr.right <= innerWidth + 1,
        docOverflow: document.documentElement.scrollWidth > innerWidth + 1,
        previewText: preview.textContent
      };
    });
    check(rootLayout.btnInViewport && rootLayout.previewInViewport && !rootLayout.docOverflow, `${tag}: root tag preview + copy button fit viewport without overflow`);
    await page.screenshot({ path: path.join(SHOTS, `${tag}-global-params.png`) });

    await setupDemo(page);
    await page.waitForFunction(() => document.getElementById('toast').hidden, { timeout: 5000 }).catch(() => {});
    await page.locator('#definitionTotals').scrollIntoViewIfNeeded();
    await page.waitForTimeout(250);

    // Definition totals grid bounds
    const totalsLayout = await page.evaluate(() => {
      const totals = document.getElementById('definitionTotals');
      const cards = [...totals.children];
      const docOverflow = document.documentElement.scrollWidth > innerWidth + 1;
      const cardRect = totals.getBoundingClientRect();
      const inBounds = cards.every(c => {
        const r = c.getBoundingClientRect();
        return r.left >= -1 && r.right <= innerWidth + 1 && r.width > 80 && r.height > 40;
      });
      const cols = new Set(cards.map(c => Math.round(c.getBoundingClientRect().left))).size;
      return {
        hidden: totals.hidden,
        inBounds,
        docOverflow,
        cols,
        cardWidth: cardRect.width,
        debit: document.getElementById('definitionTotalDebit').textContent,
        credit: document.getElementById('definitionTotalCredit').textContent,
        status: document.getElementById('definitionTotalStatus').textContent
      };
    });
    check(!totalsLayout.hidden && totalsLayout.inBounds && !totalsLayout.docOverflow, `${tag}: definition totals cards fit viewport without clipping`);
    check(totalsLayout.debit === 'Rp 395.569.900' && totalsLayout.credit === 'Rp 395.569.900' && /Seimbang/.test(totalsLayout.status), `${tag}: definition totals content correct`);
    if (tag === 'mobile') check(totalsLayout.cols === 2, `mobile: definition totals use compact 2-column layout (got ${totalsLayout.cols} columns)`);
    else check(totalsLayout.cols === 3, `desktop: definition totals use 3-column layout (got ${totalsLayout.cols} columns)`);
    await page.screenshot({ path: path.join(SHOTS, `${tag}-transactions.png`) });

    // Definition picker near the bottom of the visible table
    const lastInput = page.locator('.def-name-input').last();
    await lastInput.scrollIntoViewIfNeeded();
    await lastInput.focus();
    await lastInput.fill('kas');
    await page.waitForTimeout(250);
    const pickerLayout = await page.evaluate(() => {
      const list = document.getElementById('accountPickerList');
      const r = list.getBoundingClientRect();
      return {
        hidden: list.hidden,
        floating: list.classList.contains('is-floating'),
        parent: list.parentNode && list.parentNode.tagName,
        left: r.left, top: r.top, right: r.right, bottom: r.bottom,
        width: r.width, height: r.height,
        vw: innerWidth, vh: innerHeight,
        options: list.querySelectorAll('.account-picker-option').length,
        docOverflow: document.documentElement.scrollWidth > innerWidth + 1
      };
    });
    check(!pickerLayout.hidden && pickerLayout.floating && pickerLayout.parent === 'BODY' && pickerLayout.options > 0, `${tag}: definition picker opens as shared floating list`);
    check(pickerLayout.left >= -1 && pickerLayout.top >= -1 && pickerLayout.right <= pickerLayout.vw + 1 && pickerLayout.bottom <= pickerLayout.vh + 1 && pickerLayout.height >= 100,
      `${tag}: definition picker near table bottom stays fully inside viewport (${JSON.stringify([pickerLayout.left, pickerLayout.top, pickerLayout.right, pickerLayout.bottom])})`);
    check(!pickerLayout.docOverflow, `${tag}: open definition picker causes no document horizontal overflow`);
    await page.screenshot({ path: path.join(SHOTS, `${tag}-definition-picker.png`) });
    await page.keyboard.press('Escape');
    await page.waitForTimeout(120);

    // Bulk Set picker inside modal bounds
    await page.click('#bulkSetOpenBtn');
    await page.waitForTimeout(350);
    const bulkInput = page.locator('.bulk-account-input').first();
    await bulkInput.focus();
    await bulkInput.fill('kas');
    await page.waitForTimeout(250);
    const bulkLayout = await page.evaluate(() => {
      const list = document.getElementById('accountPickerList');
      const dialog = document.getElementById('bulkSetDialog');
      const lr = list.getBoundingClientRect();
      const dr = dialog.getBoundingClientRect();
      return {
        hidden: list.hidden,
        inDialog: list.parentNode === dialog,
        floating: list.classList.contains('is-floating'),
        lr: [lr.left, lr.top, lr.right, lr.bottom],
        dr: [dr.left, dr.top, dr.right, dr.bottom],
        vw: innerWidth, vh: innerHeight,
        options: list.querySelectorAll('.account-picker-option').length
      };
    });
    check(!bulkLayout.hidden && bulkLayout.inDialog && !bulkLayout.floating && bulkLayout.options > 0, `${tag}: bulk picker reuses shared list inside its dialog`);
    check(bulkLayout.lr[0] >= bulkLayout.dr[0] - 2 && bulkLayout.lr[2] <= bulkLayout.dr[2] + 2 &&
      bulkLayout.lr[1] >= bulkLayout.dr[1] - 2 && bulkLayout.lr[3] <= bulkLayout.dr[3] + 2,
      `${tag}: bulk picker stays within dialog bounds`);
    await page.screenshot({ path: path.join(SHOTS, `${tag}-bulk-picker.png`) });
    await page.keyboard.press('Escape');
    await page.locator('#bulkSetDialog [data-close-dialog]').first().click();
    await page.waitForTimeout(250);

    // Live balance dialog responsive layout + screenshot
    await page.click('#accountBalanceBtn');
    await page.waitForTimeout(400);
    const liveLayout = await page.evaluate(() => {
      const dialog = document.getElementById('accountLiveDialog');
      const dr = dialog.getBoundingClientRect();
      const stats = [...document.querySelectorAll('.account-live-stat')];
      const sr = stats.map(s => s.getBoundingClientRect());
      const wrap = dialog.querySelector('.account-live-table-wrap');
      const footerBtn = dialog.querySelector('.modal__foot-actions .btn');
      const fr = footerBtn.getBoundingClientRect();
      const rows = [...document.querySelectorAll('#accountLiveBody tr:not(.account-live-type)')];
      const a = rows.find(r => r.children[0].textContent.trim() === '1000');
      const b = rows.find(r => r.children[0].textContent.trim() === '1000.03');
      return {
        open: dialog.open,
        dialogInViewport: dr.left >= -1 && dr.right <= innerWidth + 1 && dr.top >= -1 && dr.bottom <= innerHeight + 1,
        statsInDialog: sr.every(r => r.left >= dr.left - 1 && r.right <= dr.right + 1 && r.width > 60),
        statCols: new Set(sr.map(r => Math.round(r.left))).size,
        footerBtnVisible: fr.width > 0 && fr.left >= dr.left - 1 && fr.right <= dr.right + 1 && fr.bottom <= innerHeight + 1,
        tableScrollable: wrap.scrollWidth > wrap.clientWidth,
        tableClippedByWrapper: getComputedStyle(wrap).overflowX,
        parentPad: a ? parseFloat(getComputedStyle(a.children[1]).paddingLeft) : null,
        childPad: b ? parseFloat(getComputedStyle(b.children[1]).paddingLeft) : null,
        docOverflow: document.documentElement.scrollWidth > innerWidth + 1,
        debit: document.getElementById('accountLiveTotalDebit').textContent,
        credit: document.getElementById('accountLiveTotalCredit').textContent,
        status: document.getElementById('accountLiveStatusText').textContent,
        coverage: document.getElementById('accountLiveCoverage').textContent
      };
    });
    check(liveLayout.open && liveLayout.dialogInViewport && liveLayout.statsInDialog && liveLayout.footerBtnVisible, `${tag}: live balance dialog, summary, and footer fit viewport`);
    check(liveLayout.parentPad === 12 && liveLayout.childPad === 28, `${tag}: live balance hierarchy indentation visible`);
    check(liveLayout.debit === 'Rp 395.569.900' && liveLayout.credit === 'Rp 395.569.900' && /Seimbang/.test(liveLayout.status), `${tag}: live balance totals and balanced status match definition totals`);
    check(/15 baris transaksi dihitung/.test(liveLayout.coverage), `${tag}: live balance coverage explains all rows`);
    if (tag === 'mobile') {
      check(liveLayout.statCols === 2 && liveLayout.tableScrollable && liveLayout.tableClippedByWrapper === 'auto' && !liveLayout.docOverflow,
        `mobile: live balance stats wrap 2x2 and table scrolls inside panel without page overflow (cols=${liveLayout.statCols}, scroll=${liveLayout.tableScrollable}, overflowX=${liveLayout.tableClippedByWrapper})`);
    } else {
      check(liveLayout.statCols === 4 && !liveLayout.docOverflow, `desktop: live balance summary uses 4 cards and no page overflow (cols=${liveLayout.statCols})`);
    }
    await page.screenshot({ path: path.join(SHOTS, `${tag}-live-balance.png`) });
    await page.click('#accountLiveDialog [data-close-dialog]');
    await page.waitForTimeout(200);

    // Report dialog responsive layout + screenshot
    await page.click('#downloadAccountReportBtn');
    await page.waitForTimeout(350);
    const reportLayout = await page.evaluate(() => {
      const dialog = document.getElementById('accountReportDialog');
      const dr = dialog.getBoundingClientRect();
      const pill = document.getElementById('accountReportStatusPill').getBoundingClientRect();
      const meta = document.getElementById('accountReportMeta').getBoundingClientRect();
      const options = [...document.querySelectorAll('.account-report-option')].map(el => el.getBoundingClientRect());
      return {
        open: dialog.open,
        dialogInViewport: dr.left >= -1 && dr.right <= innerWidth + 1 && dr.top >= -1 && dr.bottom <= innerHeight + 1,
        pillInViewport: pill.width > 0 && pill.left >= dr.left - 1 && pill.right <= dr.right + 1,
        metaInViewport: meta.left >= dr.left - 1 && meta.right <= dr.right + 1,
        optionsInViewport: options.every(r => r.left >= dr.left - 1 && r.right <= dr.right + 1),
        docOverflow: document.documentElement.scrollWidth > innerWidth + 1,
        pill: document.getElementById('accountReportStatusPill').textContent,
        title: document.getElementById('accountReportMetaTitle').textContent
      };
    });
    check(reportLayout.open && reportLayout.dialogInViewport && reportLayout.pillInViewport && reportLayout.metaInViewport && reportLayout.optionsInViewport && !reportLayout.docOverflow,
      `${tag}: report dialog metadata, status pill, and options fit viewport without overflow`);
    check(/Default Accurate 5/.test(reportLayout.title) && /0 \/ 15 baris/.test(reportLayout.pill), `${tag}: report dialog shows source and definition status`);
    await page.screenshot({ path: path.join(SHOTS, `${tag}-report-dialog.png`) });
    await page.click('#accountReportDialog [data-close-dialog]');
    await page.waitForTimeout(150);

    check(errors.console.length === 0 && errors.page.length === 0 && errors.http.length === 0,
      `${tag}: no console/page/HTTP errors` + (errors.console.length || errors.page.length || errors.http.length ? ': ' + JSON.stringify(errors) : ''));
    await context.close();
  }

  await browser.close();
  if (failures.length) {
    console.error('\nFAILURES (' + failures.length + '):\n' + failures.join('\n'));
    process.exit(1);
  }
  console.log('\nALL DEEP EXTRA CHECKS PASSED');
})().catch(e => { console.error(e); process.exit(1); });
