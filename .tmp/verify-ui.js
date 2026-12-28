const { chromium } = require('/home/runner/.local/share/omgithub-playwright/node_modules/playwright-core');

async function waitReady(page) {
  await page.waitForFunction(() => {
    const loader = document.getElementById('appLoader');
    return !loader || loader.hidden || getComputedStyle(loader).opacity === '0' || loader.offsetParent === null;
  }, { timeout: 15000 }).catch(() => {});
  await page.waitForTimeout(800);
}

async function setupData(page) {
  await page.click('#loadDemoBtn');
  await page.waitForTimeout(1000);
  await page.click('#applyDataBtn');
  await page.waitForTimeout(1000);
}

(async () => {
  const browser = await chromium.launch({ executablePath: '/usr/bin/chromium', headless: true, args: ['--no-sandbox'] });
  const failures = [];
  for (const [tag, w, h] of [['desktop', 1440, 900], ['mobile', 390, 844]]) {
    const context = await browser.newContext({ viewport: { width: w, height: h }, permissions: ['clipboard-read', 'clipboard-write'] });
    const page = await context.newPage();
    const consoleErrors = [];
    const pageErrors = [];
    const failedRequests = [];
    page.on('console', (m) => { if (m.type() === 'error') consoleErrors.push(m.text()); });
    page.on('pageerror', (e) => pageErrors.push(String(e)));
    page.on('requestfailed', (r) => failedRequests.push(r.url() + ' ' + (r.failure() && r.failure().errorText)));
    await page.goto('http://127.0.0.1:4173/index.html', { waitUntil: 'networkidle' });
    await waitReady(page);

    // Root copy button
    const expectToast = page.evaluate(() => {
      const preview = document.getElementById('rootPreview').textContent;
      return { preview };
    });
    await page.locator('#page-1').scrollIntoViewIfNeeded();
    await page.locator('.root-details summary').click();
    await page.click('#copyRootBtn');
    await page.waitForTimeout(200);
    const copyInfo = await page.evaluate(async ({ preview }) => {
      let clip = '';
      try { clip = await navigator.clipboard.readText(); } catch (e) { clip = 'ERR:' + e.message; }
      const btn = document.getElementById('copyRootBtn');
      return { preview, clip, label: btn ? btn.textContent : '' };
    }, await expectToast);
    if (copyInfo.clip !== copyInfo.preview) failures.push(`${tag}: root copy clipboard mismatch (${copyInfo.clip} vs ${copyInfo.preview})`);
    if (!/Tersalin|Salin/.test(copyInfo.label)) failures.push(`${tag}: copy button label unexpected (${copyInfo.label})`);

    await setupData(page);
    await page.locator('#accountCard').scrollIntoViewIfNeeded();
    await page.waitForTimeout(300);

    // Definition totals shown
    const totalsBefore = await page.evaluate(() => ({
      hidden: document.getElementById('definitionTotals').hidden,
      debit: document.getElementById('definitionTotalDebit').textContent,
      credit: document.getElementById('definitionTotalCredit').textContent,
      status: document.getElementById('definitionTotalStatus').textContent
    }));
    if (totalsBefore.hidden) failures.push(`${tag}: definition totals hidden after apply`);
    if (!/^Rp /.test(totalsBefore.debit) || !/^Rp /.test(totalsBefore.credit)) failures.push(`${tag}: definition totals not formatted: ${JSON.stringify(totalsBefore)}`);

    // Definition account picker via focus/typing + keyboard
    const firstInput = page.locator('.def-name-input').first();
    await firstInput.focus();
    await page.waitForTimeout(150);
    let pickerInfo = await page.evaluate(() => {
      const list = document.getElementById('accountPickerList');
      const r = list.getBoundingClientRect();
      return {
        hidden: list.hidden,
        parent: list.parentNode && list.parentNode.tagName,
        floating: list.classList.contains('is-floating'),
        rect: { left: r.left, top: r.top, right: r.right, bottom: r.bottom, width: r.width, height: r.height },
        vw: window.innerWidth, vh: window.innerHeight,
        options: list.querySelectorAll('.account-picker-option').length
      };
    });
    if (pickerInfo.hidden || !pickerInfo.options) failures.push(`${tag}: definition picker did not open on focus: ${JSON.stringify(pickerInfo)}`);
    if (pickerInfo.rect.left < -1 || pickerInfo.rect.top < -1 || pickerInfo.rect.right > pickerInfo.vw + 1 || pickerInfo.rect.bottom > pickerInfo.vh + 1) {
      failures.push(`${tag}: definition picker clipped/out of viewport: ${JSON.stringify(pickerInfo)}`);
    }
    await firstInput.fill('kas');
    await page.waitForTimeout(200);
    await firstInput.press('ArrowDown');
    await firstInput.press('Enter');
    await page.waitForTimeout(250);
    const afterSelect = await page.evaluate(() => {
      const input = document.querySelector('.def-name-input');
      const tr = input.closest('tr');
      const list = document.getElementById('accountPickerList');
      return {
        value: input.value,
        valid: input.classList.contains('is-valid'),
        status: tr.querySelector('.def-line-status').textContent,
        pickerHidden: list.hidden,
        debit: document.getElementById('definitionTotalDebit').textContent,
        credit: document.getElementById('definitionTotalCredit').textContent
      };
    });
    if (!afterSelect.valid || afterSelect.status !== 'Terpetakan' || !afterSelect.pickerHidden) {
      failures.push(`${tag}: definition picker selection failed: ${JSON.stringify(afterSelect)}`);
    }
    if (afterSelect.debit !== totalsBefore.debit || afterSelect.credit !== totalsBefore.credit) {
      failures.push(`${tag}: totals changed after assignment: ${JSON.stringify({ before: totalsBefore, after: afterSelect })}`);
    }
    // View screenshot of picker open state for manual review
    await firstInput.focus();
    await firstInput.fill('bank');
    await page.waitForTimeout(200);
    const reopened = await page.evaluate(() => {
      const list = document.getElementById('accountPickerList');
      return { hidden: list.hidden, options: list.querySelectorAll('.account-picker-option').length };
    });
    if (reopened.hidden || !reopened.options) failures.push(`${tag}: definition picker did not reopen on typing: ${JSON.stringify(reopened)}`);
    await page.screenshot({ path: `.tmp/screenshots/after/${tag}-definition-picker.png` });
    await page.keyboard.press('Escape');

    // Bulk Set picker positioning in dialog
    await page.click('#bulkSetOpenBtn');
    await page.waitForTimeout(400);
    const bulkInput = page.locator('.bulk-account-input').first();
    await bulkInput.focus();
    await bulkInput.fill('kas');
    await page.waitForTimeout(200);
    const bulkPicker = await page.evaluate(() => {
      const list = document.getElementById('accountPickerList');
      const dialog = document.getElementById('bulkSetDialog');
      const r = list.getBoundingClientRect();
      const d = dialog.getBoundingClientRect();
      return {
        hidden: list.hidden,
        inDialog: list.parentNode === dialog,
        rect: { left: r.left, top: r.top, right: r.right, bottom: r.bottom },
        drect: { left: d.left, top: d.top, right: d.right, bottom: d.bottom },
        vw: window.innerWidth, vh: window.innerHeight
      };
    });
    if (bulkPicker.hidden || !bulkPicker.inDialog) failures.push(`${tag}: bulk picker not in dialog: ${JSON.stringify(bulkPicker)}`);
    if (bulkPicker.rect.left < bulkPicker.drect.left - 2 || bulkPicker.rect.right > bulkPicker.drect.right + 2 ||
        bulkPicker.rect.top < bulkPicker.drect.top - 2 || bulkPicker.rect.bottom > bulkPicker.drect.bottom + 2) {
      failures.push(`${tag}: bulk picker outside dialog bounds: ${JSON.stringify(bulkPicker)}`);
    }
    await page.screenshot({ path: `.tmp/screenshots/after/${tag}-bulk-picker.png` });
    await bulkInput.press('Escape');
    await page.locator('#bulkSetDialog [data-close-dialog]').first().click();
    await page.waitForTimeout(300);

    // Live balance summary + dynamic hierarchy indentation
    await page.click('#accountBalanceBtn');
    await page.waitForTimeout(400);
    const liveInfo = await page.evaluate(() => {
      const dialog = document.getElementById('accountLiveDialog');
      const rows = [...document.querySelectorAll('#accountLiveBody tr')].filter(r => !r.classList.contains('account-live-type'));
      const parent = rows.find(r => r.children[0].textContent === '1000');
      const child = rows.find(r => r.children[0].textContent === '1000.01');
      const overflow = dialog.querySelector('.account-live-table-wrap');
      return {
        open: dialog.open,
        debit: document.getElementById('accountLiveTotalDebit').textContent,
        credit: document.getElementById('accountLiveTotalCredit').textContent,
        diff: document.getElementById('accountLiveTotalDiff').textContent,
        coverage: document.getElementById('accountLiveCoverage').textContent,
        parentPad: parent ? parseFloat(getComputedStyle(parent.children[1]).paddingLeft) : null,
        childPad: child ? parseFloat(getComputedStyle(child.children[1]).paddingLeft) : null,
        tableScrollable: overflow ? overflow.scrollWidth > overflow.clientWidth : false,
        docOverflow: document.documentElement.scrollWidth > window.innerWidth + 1
      };
    });
    if (!liveInfo.open) failures.push(`${tag}: live balance dialog did not open`);
    if (liveInfo.debit !== totalsBefore.debit || liveInfo.credit !== totalsBefore.credit) {
      failures.push(`${tag}: live totals mismatch: ${JSON.stringify(liveInfo)} vs ${JSON.stringify(totalsBefore)}`);
    }
    if (!liveInfo.coverage.includes('baris transaksi dihitung pada Total Debit/Kredit')) failures.push(`${tag}: live coverage missing: ${liveInfo.coverage}`);
    if (liveInfo.parentPad == null || liveInfo.childPad == null || !(liveInfo.childPad > liveInfo.parentPad)) {
      failures.push(`${tag}: hierarchy indentation missing: ${JSON.stringify(liveInfo)}`);
    }
    await page.screenshot({ path: `.tmp/screenshots/after/${tag}-live-balance-check.png` });
    await page.locator('#accountLiveDialog [data-close-dialog]').first().click();
    await page.waitForTimeout(250);

    // Report dialog metadata + status pill
    await page.click('#downloadAccountReportBtn');
    await page.waitForTimeout(300);
    const reportInfo = await page.evaluate(() => ({
      open: document.getElementById('accountReportDialog').open,
      title: document.getElementById('accountReportMetaTitle').textContent,
      detail: document.getElementById('accountReportMetaDetail').textContent,
      pill: document.getElementById('accountReportStatusPill').textContent,
      pillClass: document.getElementById('accountReportStatusPill').className
    }));
    if (!reportInfo.open || !reportInfo.title || !reportInfo.detail || !reportInfo.pill) {
      failures.push(`${tag}: report metadata incomplete: ${JSON.stringify(reportInfo)}`);
    }
    await page.locator('#accountReportDialog [data-close-dialog]').first().click();
    await page.waitForTimeout(200);

    // Page overflow check
    const pageOverflow = await page.evaluate(() => ({ sw: document.documentElement.scrollWidth, vw: window.innerWidth }));
    if (pageOverflow.sw > pageOverflow.vw + 1) failures.push(`${tag}: page horizontal overflow ${pageOverflow.sw} > ${pageOverflow.vw}`);

    if (consoleErrors.length) failures.push(`${tag}: console errors: ${consoleErrors.join(' | ')}`);
    if (pageErrors.length) failures.push(`${tag}: page errors: ${pageErrors.join(' | ')}`);
    if (failedRequests.length) failures.push(`${tag}: failed requests: ${failedRequests.join(' | ')}`);

    console.log(tag, JSON.stringify({
      copyInfo: { label: copyInfo.label, copied: copyInfo.clip === copyInfo.preview },
      totalsBefore, afterSelect: { value: afterSelect.value, status: afterSelect.status },
      liveInfo, reportInfo, pageOverflow, consoleErrors, pageErrors, failedRequests
    }, null, 2));
    await context.close();
  }
  await browser.close();
  if (failures.length) {
    console.error('FAILURES:\n' + failures.join('\n'));
    process.exit(1);
  }
  console.log('ALL UI CHECKS PASSED');
})();
