'use strict';
const fs = require('fs');
const path = require('path');
const { chromium } = require('/home/runner/.local/share/omgithub-playwright/node_modules/playwright-core');
const XLSX = require('../vendor/xlsx.full.min.js');

const BASE = process.env.BASE_URL || 'http://127.0.0.1:4180/index.html';
const failures = [];
function check(cond, msg) {
  if (!cond) failures.push(msg);
  console.log((cond ? 'PASS' : 'FAIL') + ' ' + msg);
}

async function waitReady(page) {
  await page.waitForFunction(() => {
    const loader = document.getElementById('appLoader');
    return !loader || loader.hidden || getComputedStyle(loader).opacity === '0' || loader.offsetParent === null;
  }, { timeout: 15000 }).catch(() => {});
  await page.waitForTimeout(700);
}

(async () => {
  const browser = await chromium.launch({ executablePath: '/usr/bin/chromium', headless: true, args: ['--no-sandbox'] });
  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    permissions: ['clipboard-read', 'clipboard-write'],
    acceptDownloads: true
  });
  const page = await context.newPage();
  const consoleErrors = [];
  const pageErrors = [];
  const httpErrors = [];
  page.on('console', m => { if (m.type() === 'error') consoleErrors.push(m.text()); });
  page.on('pageerror', e => pageErrors.push(String(e)));
  page.on('response', r => { if (r.status() >= 400 && r.url().startsWith('http://127.0.0.1:4180')) httpErrors.push(r.status() + ' ' + r.url()); });

  await page.goto(BASE, { waitUntil: 'networkidle' });
  await waitReady(page);

  // 1. Boot / metadata / service worker / settings
  check(await page.evaluate(() => !!window.AccurateCore && !!window.AccurateStorage && !!window.AccurateHistory && !!document.getElementById('rootPreview') && !!document.getElementById('accountCard')), 'core, storage, history modules and app shell loaded');
  const meta = await page.evaluate(() => fetch('app-meta.json', { cache: 'no-store' }).then(r => r.json()));
  check(meta.version === '1.0.0' && meta.build === '2026.12.28.1', 'dist app-meta version/build updated');
  await page.waitForFunction(() => document.getElementById('aboutBuild').textContent === '2026.12.28.1', { timeout: 5000 }).catch(() => {});
  check((await page.textContent('#aboutBuild')).trim() === '2026.12.28.1', 'About build label rendered from app-meta');

  const swInfo = await page.evaluate(async () => {
    if (!('serviceWorker' in navigator)) return { supported: false };
    const reg = await Promise.race([
      navigator.serviceWorker.ready,
      new Promise(resolve => setTimeout(() => resolve(null), 5000))
    ]);
    if (!reg) return { supported: true, ready: false };
    await new Promise(r => setTimeout(r, 500));
    const keys = await caches.keys();
    const expected = 'akuratxml-1.0.0-2026.12.28.1';
    const cache = keys.includes(expected) ? await caches.open(expected) : null;
    const entries = cache ? (await cache.keys()).map(req => new URL(req.url).pathname) : [];
    let cssHasNew = false;
    if (cache) {
      const cssRes = await cache.match('./css/styles.css');
      if (cssRes) cssHasNew = (await cssRes.text()).includes('.definition-totals');
    }
    return { supported: true, ready: true, scriptURL: reg.active && reg.active.scriptURL, keys, expected, entryCount: entries.length, cssHasNew };
  });
  check(swInfo.supported && swInfo.ready, 'service worker ready');
  check(swInfo.scriptURL && swInfo.scriptURL.includes('service-worker.js?v=1.0.0-2026.12.28.1'), 'service worker registered with new build token');
  check(swInfo.keys && swInfo.keys.includes('akuratxml-1.0.0-2026.12.28.1'), 'service worker cache uses new versioned name');
  check(swInfo.entryCount >= 21 && swInfo.cssHasNew, 'new build assets precached and CSS contains new styles');

  await page.click('#settingsBtn');
  await page.waitForTimeout(300);
  await page.click('[data-settings-cat="display"]');
  await page.waitForTimeout(200);
  check((await page.inputValue('#settingTransactionsPerPage')) === '5', 'default transactions/page is 5');
  await page.click('#mainWindow [data-close-dialog]');
  await page.waitForTimeout(300);

  // 2. Root tag preview + copy
  await page.locator('#page-1').scrollIntoViewIfNeeded();
  await page.locator('.root-details summary').click();
  const rootInfo = await page.evaluate(() => {
    const preview = document.getElementById('rootPreview');
    return { editable: preview.isContentEditable, tag: preview.textContent, hasCopy: !!document.getElementById('copyRootBtn') };
  });
  check(!rootInfo.editable && rootInfo.hasCopy && rootInfo.tag.startsWith('<NMEXML'), 'root preview remains read-only with copy action');
  await page.fill('#eximId', '5');
  await page.waitForTimeout(300);
  const updatedRoot = (await page.textContent('#rootPreview')).trim();
  check(updatedRoot.includes('EximID="5"'), 'root preview updates when EximID changes');
  await page.click('#copyRootBtn');
  await page.waitForTimeout(250);
  const copied = await page.evaluate(() => navigator.clipboard.readText());
  check(copied === updatedRoot, 'copy button writes exact current root tag to clipboard');
  check((await page.textContent('#copyRootBtn')).trim() === 'Tersalin', 'copy button shows Tersalin feedback');
  await page.waitForTimeout(1800);
  check((await page.textContent('#copyRootBtn')).trim() === 'Salin', 'copy button label resets');

  // 3. XML import regression
  await page.setInputFiles('#xmlFileInput', '.tmp/test-import.xml');
  await page.waitForFunction(() => {
    const f = document.getElementById('xmlImportFeedback');
    return f && !f.hidden;
  }, { timeout: 5000 });
  const xmlImport = await page.evaluate(() => ({
    title: document.getElementById('xmlImportTitle').textContent,
    pill: document.getElementById('xmlImportPill').textContent,
    eximId: document.getElementById('eximId').value,
    startingId: document.getElementById('startingId').value,
    branch: document.getElementById('branchCode').value,
    root: document.getElementById('rootPreview').textContent
  }));
  check(xmlImport.pill === 'Diterapkan' && xmlImport.eximId === '9' && xmlImport.startingId === '106' && xmlImport.branch === '999888777', 'XML import applies EximID, BranchCode, Starting ID atomically');
  check(xmlImport.root.includes('EximID="9"') && xmlImport.root.includes('BranchCode="999888777"'), 'root preview reflects imported XML parameters');

  // 4. Demo data, totals, picker, pagination
  await page.click('#loadDemoBtn');
  await page.waitForTimeout(900);
  await page.click('#applyDataBtn');
  await page.waitForFunction(() => !document.getElementById('accountCard').hidden, { timeout: 8000 });
  await page.waitForTimeout(500);
  await page.locator('#accountCard').scrollIntoViewIfNeeded();

  const baseline = await page.evaluate(() => ({
    debit: document.getElementById('definitionTotalDebit').textContent,
    credit: document.getElementById('definitionTotalCredit').textContent,
    diff: document.getElementById('definitionTotalDiff').textContent,
    status: document.getElementById('definitionTotalStatus').textContent,
    tone: document.getElementById('definitionTotalStatusCard').dataset.tone,
    debitSub: document.getElementById('definitionTotalDebitSub').textContent,
    page: document.getElementById('definitionPageIndicator').textContent,
    rows: document.querySelectorAll('.definition-group .def-line-input, #definitionGroups tbody tr').length
  }));
  check(baseline.debit === 'Rp 395.569.900' && baseline.credit === 'Rp 395.569.900', 'definition totals show all-row Debit/Credit for demo');
  check(baseline.diff === 'Rp 0' && baseline.tone === 'ok' && /Seimbang/.test(baseline.status), 'definition totals show balanced status');
  check(/Halaman 1 \/ 2/.test(baseline.page), 'demo pagination shows 2 pages at size 5');

  // Picker behavior + edit flows
  const firstInput = page.locator('.def-name-input').first();
  await firstInput.focus();
  await page.waitForTimeout(200);
  let picker = await page.evaluate(() => {
    const list = document.getElementById('accountPickerList');
    const input = document.querySelector('.def-name-input');
    const r = list.getBoundingClientRect();
    return {
      hidden: list.hidden,
      floating: list.classList.contains('is-floating'),
      parent: list.parentNode.tagName,
      options: list.querySelectorAll('.account-picker-option').length,
      expanded: input.getAttribute('aria-expanded'),
      activeDesc: input.getAttribute('aria-activedescendant'),
      rect: [r.left, r.top, r.right, r.bottom],
      vw: innerWidth, vh: innerHeight
    };
  });
  check(!picker.hidden && picker.options > 0, 'definition input focus opens shared account picker');
  check(picker.floating && picker.parent === 'BODY', 'definition picker uses fixed body positioning');
  check(picker.expanded === 'true' && /account-picker-opt-\d+/.test(picker.activeDesc || ''), 'combobox aria-expanded and activedescendant wired');
  check(picker.rect[0] >= 0 && picker.rect[1] >= 0 && picker.rect[2] <= picker.vw && picker.rect[3] <= picker.vh, 'definition picker stays inside viewport');
  await firstInput.fill('kas');
  await page.waitForTimeout(200);
  const beforeActive = await firstInput.getAttribute('aria-activedescendant');
  await firstInput.press('ArrowDown');
  const afterActive = await firstInput.getAttribute('aria-activedescendant');
  check(beforeActive !== afterActive && afterActive !== null, 'ArrowDown moves active picker option');
  await firstInput.press('ArrowUp');
  await firstInput.press('Enter');
  await page.waitForTimeout(200);
  const selected = await page.evaluate(() => {
    const input = document.querySelector('.def-name-input');
    const tr = input.closest('tr');
    return {
      value: input.value,
      valid: input.classList.contains('is-valid'),
      status: tr.querySelector('.def-line-status').textContent,
      errHidden: tr.querySelector('.def-line-error').hidden,
      pickerHidden: document.getElementById('accountPickerList').hidden,
      expanded: input.getAttribute('aria-expanded')
    };
  });
  check(selected.valid && selected.status === 'Terpetakan' && selected.pickerHidden && selected.expanded === 'false', 'keyboard Enter selects account and closes picker');

  // Reopen by typing after escape, invalid then formatted code
  const secondInput = page.locator('.def-name-input').nth(1);
  await secondInput.focus();
  await page.waitForTimeout(150);
  await secondInput.fill('tidak-ada-akun-xyz');
  await page.waitForTimeout(200);
  let invalidState = await page.evaluate(() => {
    const input = document.querySelectorAll('.def-name-input')[1];
    const tr = input.closest('tr');
    return { invalid: input.classList.contains('is-invalid'), status: tr.querySelector('.def-line-status').textContent, errHidden: tr.querySelector('.def-line-error').hidden };
  });
  check(invalidState.invalid && invalidState.status === 'Tidak valid' && !invalidState.errHidden, 'invalid account text is flagged inline');
  let totalsAfterInvalid = await page.evaluate(() => [document.getElementById('definitionTotalDebit').textContent, document.getElementById('definitionTotalCredit').textContent]);
  check(totalsAfterInvalid[0] === baseline.debit && totalsAfterInvalid[1] === baseline.credit, 'totals unchanged by invalid account text');
  await secondInput.fill('100003');
  await page.waitForTimeout(250);
  let formatted = await page.evaluate(() => {
    const input = document.querySelectorAll('.def-name-input')[1];
    const tr = input.closest('tr');
    return { value: input.value, status: tr.querySelector('.def-line-status').textContent, no: tr.querySelector('.def-line-no').textContent };
  });
  check(formatted.value === 'Bank' && formatted.no === '1000.03' && formatted.status === 'Terpetakan', 'undotted account number still formats to dotted catalog account');

  // Escape and Tab close; typing reopens
  const thirdInput = page.locator('.def-name-input').nth(2);
  await thirdInput.focus();
  await thirdInput.fill('bank');
  await page.waitForTimeout(150);
  check(!(await page.evaluate(() => document.getElementById('accountPickerList').hidden)), 'typing reopens picker');
  await thirdInput.press('Escape');
  await page.waitForTimeout(100);
  check(await page.evaluate(() => document.getElementById('accountPickerList').hidden), 'Escape closes picker');
  await thirdInput.fill('kas kecil');
  await page.waitForTimeout(150);
  await thirdInput.press('Tab');
  await page.waitForTimeout(150);
  const tabState = await page.evaluate(() => {
    const inputs = [...document.querySelectorAll('.def-name-input')];
    return {
      activeIsDefinitionInput: document.activeElement.classList.contains('def-name-input'),
      activeIndex: inputs.indexOf(document.activeElement),
      oldExpanded: inputs[2].getAttribute('aria-expanded'),
      activeExpanded: document.activeElement.getAttribute('aria-expanded'),
      expandedCount: inputs.filter(i => i.getAttribute('aria-expanded') === 'true').length,
      pickerHidden: document.getElementById('accountPickerList').hidden
    };
  });
  check(tabState.activeIsDefinitionInput && tabState.activeIndex === 3 && tabState.oldExpanded === 'false', 'Tab closes picker on prior row and moves focus to next row');
  check(!tabState.pickerHidden && tabState.activeExpanded === 'true' && tabState.expandedCount === 1, 'next row becomes sole combobox owning the open picker');
  await page.keyboard.press('Escape');
  await page.waitForTimeout(100);
  check(await page.evaluate(() => document.getElementById('accountPickerList').hidden && document.querySelectorAll('.def-name-input[aria-expanded="true"]').length === 0), 'Escape closes transferred picker and clears all aria-expanded states');

  // Pagination does not change totals
  await page.click('#definitionNextBtn');
  await page.waitForTimeout(300);
  const page2 = await page.evaluate(() => ({
    indicator: document.getElementById('definitionPageIndicator').textContent,
    debit: document.getElementById('definitionTotalDebit').textContent,
    credit: document.getElementById('definitionTotalCredit').textContent
  }));
  check(/Halaman 2 \/ 2/.test(page2.indicator) && page2.debit === baseline.debit && page2.credit === baseline.credit, 'totals stay global after pagination');
  // Assign row on page 2 and check totals unchanged
  const p2Input = page.locator('.def-name-input').first();
  await p2Input.focus();
  await p2Input.fill('kas');
  await page.waitForTimeout(150);
  await p2Input.press('Enter');
  await page.waitForTimeout(200);
  const page2Totals = await page.evaluate(() => [document.getElementById('definitionTotalDebit').textContent, document.getElementById('definitionTotalCredit').textContent]);
  check(page2Totals[0] === baseline.debit && page2Totals[1] === baseline.credit, 'totals unchanged after editing on page 2');
  await page.click('#definitionPrevBtn');
  await page.waitForTimeout(200);
  await page.click('#definitionNextBtn');
  await page.waitForTimeout(200);
  check(/Halaman 2 \/ 2/.test(await page.textContent('#definitionPageIndicator')), 'navigating to page 2 before changing page size');

  // Settings page size change resets page to 1 and keeps totals
  await page.click('#settingsBtn');
  await page.waitForTimeout(250);
  await page.click('[data-settings-cat="display"]');
  await page.selectOption('#settingTransactionsPerPage', '10');
  await page.waitForTimeout(250);
  await page.click('#mainWindow [data-close-dialog]');
  await page.waitForTimeout(350);
  const afterSize = await page.evaluate(() => ({
    hidden: document.getElementById('definitionPager').hidden,
    indicator: document.getElementById('definitionPageIndicator').textContent,
    info: document.getElementById('definitionPageInfo').textContent,
    navHidden: document.getElementById('definitionPagerNav').hidden,
    prevHidden: document.getElementById('definitionPrevBtn').hidden,
    nextHidden: document.getElementById('definitionNextBtn').hidden,
    groups: document.querySelectorAll('.definition-group').length,
    debit: document.getElementById('definitionTotalDebit').textContent,
    credit: document.getElementById('definitionTotalCredit').textContent,
    sub: document.getElementById('definitionTotalDebitSub').textContent
  }));
  check(!afterSize.hidden && /Halaman 1 \/ 1/.test(afterSize.indicator) && afterSize.groups === 7 && afterSize.prevHidden && afterSize.nextHidden, 'changing page size resets pagination to page 1 and shows all 7 transactions at 10/page');
  check(/Menampilkan 1–7 dari 7 transaksi/.test(afterSize.info) && afterSize.debit === baseline.debit && afterSize.credit === baseline.credit && afterSize.sub === baseline.debitSub, 'changing page size keeps all-row totals and row count');
  // reset page size back to 5 for responsive/screenshot consistency
  await page.click('#settingsBtn');
  await page.waitForTimeout(200);
  await page.click('[data-settings-cat="display"]');
  await page.selectOption('#settingTransactionsPerPage', '5');
  await page.waitForTimeout(200);
  await page.click('#mainWindow [data-close-dialog]');
  await page.waitForTimeout(250);

  // 5. Upload custom account list with dynamic hierarchy
  await page.setInputFiles('#accountFileInput', '.tmp/test-accounts.xlsx');
  await page.waitForFunction(() => {
    const f = document.getElementById('accountFeedback');
    return f && !f.hidden && /dimuat/.test(f.textContent);
  }, { timeout: 8000 });
  const catalog = await page.evaluate(() => ({
    source: document.getElementById('accountSourceSelect').value,
    info: document.getElementById('accountSourceInfo').textContent,
    feedback: document.getElementById('accountFeedback').textContent,
    debit: document.getElementById('definitionTotalDebit').textContent,
    credit: document.getElementById('definitionTotalCredit').textContent,
    status: document.getElementById('definitionStatusPill').textContent
  }));
  check(catalog.source === 'user' && /test-accounts\.xlsx/.test(catalog.info) && /5 akun/.test(catalog.feedback), 'custom account workbook uploads and activates');
  check(/5 akun/.test(catalog.feedback) && catalog.debit === baseline.debit && catalog.credit === baseline.credit, 'catalog change preserves all-row totals');

  await page.click('#accountBalanceBtn');
  await page.waitForTimeout(400);
  const live = await page.evaluate(() => {
    const rows = {};
    document.querySelectorAll('#accountLiveBody tr:not(.account-live-type)').forEach(tr => {
      const cells = [...tr.children].map(td => td.textContent.trim());
      rows[cells[0]] = {
        name: cells[1],
        opening: cells[2],
        debit: cells[3],
        credit: cells[4],
        balance: cells[5],
        indent: parseFloat(getComputedStyle(tr.children[1]).paddingLeft),
        level: tr.getAttribute('data-account-level')
      };
    });
    return {
      open: document.getElementById('accountLiveDialog').open,
      debt: document.getElementById('accountLiveTotalDebit').textContent,
      credit: document.getElementById('accountLiveTotalCredit').textContent,
      diff: document.getElementById('accountLiveTotalDiff').textContent,
      status: document.getElementById('accountLiveStatusText').textContent,
      statusTone: document.getElementById('accountLiveStatusCard').dataset.tone,
      balance: document.getElementById('accountLiveTotalBalance').textContent,
      coverage: document.getElementById('accountLiveCoverage').textContent,
      meta: document.getElementById('accountLiveMeta').textContent,
      headerCols: document.querySelectorAll('.account-live-table thead th').length,
      rows
    };
  });
  check(live.open && live.debt === baseline.debit && live.credit === baseline.credit, 'live balance shows all-row totals');
  check(live.diff === 'Rp 0' && live.statusTone === 'ok' && /Seimbang/.test(live.status), 'live balance status reflects balanced totals');
  check(live.headerCols === 6 && /Saldo Awal/.test(await page.textContent('.account-live-table thead')), 'live balance table includes Saldo Awal column');
  check(live.rows['7000'] && live.rows['7000'].indent === 12 && live.rows['7000'].level === '1', 'top-level account indentation is 12px');
  check(live.rows['7000.01'] && live.rows['7000.01'].indent === 28 && live.rows['7000.01'].level === '2', 'dotted sub-account indents from code separators');
  check(live.rows['7000.01.02'] && live.rows['7000.01.02'].indent === 44 && live.rows['7000.01.02'].level === '3', 'nested dotted sub-account indents deeper');
  check(live.rows['7000.02'] && live.rows['7000.02'].indent === 28, 'comma account code normalized and indented');
  check(live.rows['7000'].opening === 'Rp 1.000.000' && live.rows['7000.01'].opening === 'Rp 250.000' && live.rows['700001'].opening === 'Rp 50.000', 'opening balances from uploaded list render in live balance');
  check(/5 akun/.test(live.meta) && /baris transaksi dihitung pada Total Debit\/Kredit/.test(live.coverage), 'live balance metadata and coverage explain transaction scope');
  await page.screenshot({ path: '.tmp/screenshots/deep-live-custom-hierarchy.png' });
  await page.click('#accountLiveDialog [data-close-dialog]');
  await page.waitForTimeout(250);

  // 6. Assign 1 row in custom catalog -> report metadata, Excel/PDF downloads
  const rowInput = page.locator('.def-name-input').first();
  await rowInput.focus();
  await rowInput.fill('sub satu');
  await page.waitForTimeout(150);
  await rowInput.press('Enter');
  await page.waitForTimeout(250);
  await page.click('#downloadAccountReportBtn');
  await page.waitForTimeout(300);
  const reportInfo = await page.evaluate(() => ({
    open: document.getElementById('accountReportDialog').open,
    title: document.getElementById('accountReportMetaTitle').textContent,
    detail: document.getElementById('accountReportMetaDetail').textContent,
    pill: document.getElementById('accountReportStatusPill').textContent,
    pillClass: document.getElementById('accountReportStatusPill').className
  }));
  check(reportInfo.open && /test-accounts\.xlsx/.test(reportInfo.title), 'report dialog shows active uploaded account source');
  check(/5 akun/.test(reportInfo.detail) && /1 baris terpakai/.test(reportInfo.detail) && /Saldo akhir/.test(reportInfo.detail), 'report metadata shows account, mapped-row and balance summary');
  check(/1 \/ 15 baris/.test(reportInfo.pill) && /pill--warn/.test(reportInfo.pillClass), 'report status pill shows partial definition state');

  const [xlsxDownload] = await Promise.all([
    page.waitForEvent('download'),
    page.click('#downloadAccountReportExcelBtn')
  ]);
  const xlsxPath = '.tmp/report-download.xlsx';
  await xlsxDownload.saveAs(xlsxPath);
  const wb = XLSX.read(fs.readFileSync(xlsxPath), { type: 'buffer' });
  check(JSON.stringify(wb.SheetNames) === JSON.stringify(['Daftar Akun', 'Per Tipe Induk', 'Ringkasan']), 'Excel report has 3 expected sheets');
  const summaryRows = XLSX.utils.sheet_to_json(wb.Sheets['Ringkasan'], { header: 1 });
  const summaryText = JSON.stringify(summaryRows);
  check(/Default|test-accounts\.xlsx/.test(summaryText) && /Total Debit/.test(summaryText), 'Excel summary sheet contains source and totals');
  const accountRows = XLSX.utils.sheet_to_json(wb.Sheets['Daftar Akun'], { header: 1 });
  check(accountRows.some(r => r[0] === '7000.01' && /Sub Satu/.test(String(r[1]))) && accountRows.some(r => r[0] === 'TOTAL'), 'Excel account sheet includes uploaded accounts and TOTAL row');

  const [pdfDownload] = await Promise.all([
    page.waitForEvent('download'),
    page.click('#downloadAccountReportPdfBtn')
  ]);
  const pdfPath = '.tmp/report-download.pdf';
  await pdfDownload.saveAs(pdfPath);
  const pdfHead = fs.readFileSync(pdfPath).slice(0, 5).toString('latin1');
  check(pdfHead === '%PDF-' && fs.statSync(pdfPath).size > 1000, 'PDF report downloads as valid non-empty PDF');
  await page.click('#accountReportDialog [data-close-dialog]');
  await page.waitForTimeout(250);

  // 7. Bulk Set reuses picker and preserves totals
  await page.click('#bulkSetOpenBtn');
  await page.waitForTimeout(400);
  const bulkSummaryBefore = (await page.textContent('#bulkSetSummary')).trim();
  check(/akan diterapkan ke \d+ transaksi seimbang/.test(bulkSummaryBefore), 'bulk set previews matching balanced transactions');
  const bulkDebit = page.locator('.bulk-account-input[data-slot-key="debit-1"]');
  await bulkDebit.focus();
  await bulkDebit.fill('7000.01');
  await page.waitForTimeout(200);
  const bulkPicker = await page.evaluate(() => {
    const list = document.getElementById('accountPickerList');
    const dialog = document.getElementById('bulkSetDialog');
    const lr = list.getBoundingClientRect();
    const dr = dialog.getBoundingClientRect();
    return {
      inDialog: list.parentNode === dialog,
      inBounds: lr.left >= dr.left - 2 && lr.right <= dr.right + 2 && lr.top >= dr.top - 2 && lr.bottom <= dr.bottom + 2,
      floating: list.classList.contains('is-floating'),
      options: list.querySelectorAll('.account-picker-option').length
    };
  });
  check(!bulkPicker.floating && bulkPicker.inDialog && bulkPicker.inBounds && bulkPicker.options > 0, 'bulk picker stays positioned inside its dialog');
  await bulkDebit.press('Enter');
  await page.waitForTimeout(200);
  const bulkCredit = page.locator('.bulk-account-input[data-slot-key="credit-1"]');
  await bulkCredit.focus();
  await bulkCredit.fill('7000');
  await page.waitForTimeout(150);
  await bulkCredit.press('Enter');
  await page.waitForTimeout(250);
  const bulkReady = await page.evaluate(() => ({
    disabled: document.getElementById('bulkApplyBtn').disabled,
    summary: document.getElementById('bulkSetSummary').textContent,
    metas: [...document.querySelectorAll('.bulk-slot__account')].map(e => e.textContent)
  }));
  check(!bulkReady.disabled && bulkReady.metas.every(t => /No\. Akun/.test(t)), 'bulk set enables apply after both slots selected');
  await page.click('#bulkApplyBtn');
  await page.waitForTimeout(300);
  check(await page.evaluate(() => document.getElementById('bulkConfirmDialog').open), 'bulk set opens confirmation dialog');
  await page.click('#bulkConfirmApply');
  await page.waitForTimeout(600);
  const afterBulk = await page.evaluate(() => ({
    debit: document.getElementById('definitionTotalDebit').textContent,
    credit: document.getElementById('definitionTotalCredit').textContent,
    statusPill: document.getElementById('definitionStatusPill').textContent,
    bulkOpen: document.getElementById('bulkSetDialog').open
  }));
  check(!afterBulk.bulkOpen && /12 \/ 15 baris/.test(afterBulk.statusPill), 'bulk set applies to matching 6 balanced transactions');
  check(afterBulk.debit === baseline.debit && afterBulk.credit === baseline.credit, 'bulk set application preserves all-row totals');

  // Live balance after bulk
  await page.click('#accountBalanceBtn');
  await page.waitForTimeout(300);
  const liveAfterBulk = await page.evaluate(() => ({
    coverage: document.getElementById('accountLiveCoverage').textContent,
    meta: document.getElementById('accountLiveMeta').textContent,
    debit: document.getElementById('accountLiveTotalDebit').textContent,
    credit: document.getElementById('accountLiveTotalCredit').textContent
  }));
  check(/12 baris terpetakan/.test(liveAfterBulk.coverage) && /3 baris belum memiliki Nama Akun valid/.test(liveAfterBulk.coverage), 'live balance coverage updates after bulk assignment');
  check(liveAfterBulk.debit === baseline.debit && liveAfterBulk.credit === baseline.credit, 'live balance totals remain complete after bulk');
  await page.click('#accountLiveDialog [data-close-dialog]');
  await page.waitForTimeout(200);

  // final error checks
  check(consoleErrors.length === 0, 'no console errors: ' + consoleErrors.join(' | '));
  check(pageErrors.length === 0, 'no page errors: ' + pageErrors.join(' | '));
  check(httpErrors.length === 0, 'no same-origin HTTP errors: ' + httpErrors.join(' | '));
  await context.close();
  await browser.close();
  if (failures.length) {
    console.error('\nFAILURES (' + failures.length + '):\n' + failures.join('\n'));
    process.exit(1);
  }
  console.log('\nALL DEEP BASIC CHECKS PASSED');
})().catch(e => { console.error(e); process.exit(1); });
