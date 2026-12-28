const { chromium } = require('/home/runner/.local/share/omgithub-playwright/node_modules/playwright-core');
const path = require('path');
const OUT = '.tmp/screenshots/before';
async function waitReady(page) {
  await page.waitForFunction(() => {
    const loader = document.getElementById('appLoader');
    return !loader || loader.hidden || getComputedStyle(loader).opacity === '0' || loader.offsetParent === null;
  }, { timeout: 15000 }).catch(() => {});
  await page.waitForTimeout(1000);
}
async function setupData(page) {
  await page.click('#loadDemoBtn');
  await page.waitForTimeout(1200);
  await page.click('#applyDataBtn');
  await page.waitForTimeout(1200);
}
async function captureViewport(browser, name, width, height, fn) {
  const page = await browser.newPage({ viewport: { width, height } });
  await page.goto('http://127.0.0.1:4173/index.html', { waitUntil: 'networkidle' });
  await waitReady(page);
  await fn(page);
  await page.screenshot({ path: path.join(OUT, name + '.png') });
  await page.close();
}
(async () => {
  const browser = await chromium.launch({ executablePath: '/usr/bin/chromium', headless: true, args: ['--no-sandbox'] });
  for (const [tag, w, h] of [['desktop', 1440, 900], ['mobile', 390, 844]]) {
    // Parameter Global
    await captureViewport(browser, `${tag}-global-params`, w, h, async (page) => {
      await page.locator('#page-1').scrollIntoViewIfNeeded();
      await page.waitForTimeout(300);
    });
    // Transactions & definitions with live balance + report
    await captureViewport(browser, `${tag}-transactions`, w, h, async (page) => {
      await setupData(page);
      await page.locator('#accountCard').scrollIntoViewIfNeeded();
      await page.waitForTimeout(400);
    });
    await captureViewport(browser, `${tag}-live-balance`, w, h, async (page) => {
      await setupData(page);
      await page.click('#accountBalanceBtn');
      await page.waitForTimeout(500);
    });
    await captureViewport(browser, `${tag}-report-dialog`, w, h, async (page) => {
      await setupData(page);
      await page.click('#downloadAccountReportBtn');
      await page.waitForTimeout(500);
    });
  }
  await browser.close();
  console.log('done');
})();
