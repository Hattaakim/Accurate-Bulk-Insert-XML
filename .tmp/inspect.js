const { chromium } = require('/home/runner/.local/share/omgithub-playwright/node_modules/playwright-core');
(async () => {
  const browser = await chromium.launch({ executablePath: '/usr/bin/chromium', headless: true, args: ['--no-sandbox'] });
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
  await page.goto('http://127.0.0.1:4173/index.html', { waitUntil: 'networkidle' });
  await page.waitForTimeout(1500);
  console.log('title', await page.title());
  console.log(await page.evaluate(() => ({
    loader: document.getElementById('appLoader')?.hidden,
    buttons: [...document.querySelectorAll('button')].filter(b => b.offsetParent !== null).map(b => (b.id || '') + ':' + b.textContent.trim().replace(/\s+/g,' ').slice(0,40)).slice(0,80),
    dialogs: [...document.querySelectorAll('dialog[open]')].map(d => d.id)
  })));
  await page.screenshot({ path: '.tmp/screenshots/before/desktop-global-params.png', fullPage: false });
  await browser.close();
})();
