#!/usr/bin/env bash
set -euo pipefail

timed() {
  /usr/bin/time -p "$@"
}

: "${CAPTURE_URL:?CAPTURE_URL is required}"
: "${CAPTURE_DIR:?CAPTURE_DIR is required}"

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd -P)"
PROJECT_DIR="$(cd "${PROJECT_DIR:-$SCRIPT_DIR}" && pwd -P)"
CAPTURE_DIR_ABS="$(timed realpath -m -- "$CAPTURE_DIR")"
case "$CAPTURE_DIR_ABS" in
  "$PROJECT_DIR"|"$PROJECT_DIR"/*)
    echo "CAPTURE_DIR must be outside the project source directory: $CAPTURE_DIR_ABS" >&2
    exit 1
    ;;
esac

timed mkdir -p "$CAPTURE_DIR_ABS"
export CAPTURE_URL CAPTURE_DIR_ABS

timed node - <<'NODE'
'use strict';

const fs = require('fs');
const os = require('os');
const path = require('path');
const { createRequire } = require('module');

const url = process.env.CAPTURE_URL;
const outputDir = process.env.CAPTURE_DIR_ABS;
const runtime = process.env.OMGITHUB_PLAYWRIGHT_ROOT || path.join(os.homedir(), '.local/share/omgithub-playwright');

function elapsed(start) {
  return `${Math.round(performance.now() - start)}ms`;
}

async function step(name, fn) {
  const start = performance.now();
  try {
    const result = await fn();
    console.error(`[capture] ${name}: ${elapsed(start)}`);
    return result;
  } catch (error) {
    console.error(`[capture] ${name} failed after ${elapsed(start)}`);
    throw error;
  }
}

function transientError(message, cause) {
  const error = new Error(message);
  error.exitCode = 75;
  if (cause) error.cause = cause;
  return error;
}

function isTransientNavigation(error) {
  const message = `${error && error.name || ''} ${error && error.message || ''}`;
  if (/Invalid URL|ERR_INVALID_URL/i.test(message)) return false;
  return /Timeout|timeout|net::ERR_|ERR_CONNECTION|ERR_NAME|ERR_TIMED|ECONN|ENOTFOUND|EAI_AGAIN|socket hang up|Target closed|browser has been closed/i.test(message);
}

async function launchBrowser(chromium) {
  let config = {};
  try {
    config = JSON.parse(fs.readFileSync(path.join(runtime, process.platform === 'darwin' ? 'metal.json' : 'linux.json'), 'utf8'));
  } catch { /* use defaults */ }
  if (process.platform === 'linux' && !process.env.DISPLAY) {
    try {
      const display = fs.readFileSync(path.join(runtime, 'display'), 'utf8').trim();
      if (display) process.env.DISPLAY = ':' + display;
    } catch { /* ignore */ }
  }
  const configured = config && config.browser && config.browser.launchOptions;
  if (configured) {
    try {
      return await chromium.launch({ ...configured, timeout: 30000 });
    } catch (error) {
      console.error(`[capture] configured browser launch failed: ${error.message}`);
    }
  }
  try {
    const fallback = { headless: true, timeout: 30000, args: ['--no-sandbox', '--disable-dev-shm-usage'] };
    if (fs.existsSync('/usr/bin/chromium')) fallback.executablePath = '/usr/bin/chromium';
    return await chromium.launch(fallback);
  } catch (error) {
    throw transientError(`Browser launch failed: ${error.message}`, error);
  }
}

async function waitForRender(page) {
  await page.locator('body').waitFor({ state: 'visible', timeout: 30000 }).catch((error) => {
    throw Object.assign(new Error(`Rendered body did not become visible: ${error.message}`), { exitCode: 1 });
  });
  await page.waitForFunction(() => {
    const loader = document.querySelector('#appLoader');
    if (loader) {
      const style = window.getComputedStyle(loader);
      if (!loader.hidden && style.display !== 'none' && style.visibility !== 'hidden') return false;
    }
    return document.body && document.body.innerText.trim().length > 20;
  }, null, { timeout: 30000 }).catch((error) => {
    throw Object.assign(new Error(`Application did not finish rendering: ${error.message}`), { exitCode: 1 });
  });
  await page.waitForFunction(() => document.fonts && document.fonts.status === 'loaded', null, { timeout: 10000 }).catch(() => {});
  await page.waitForTimeout(600);
}

(async () => {
  if (!url || !outputDir) {
    console.error('Set CAPTURE_URL and CAPTURE_DIR.');
    process.exitCode = 1;
    return;
  }
  let chromium;
  try {
    const requireRuntime = createRequire(path.join(runtime, 'package.json'));
    ({ chromium } = requireRuntime('playwright'));
  } catch (primaryError) {
    try {
      const requireRuntime = createRequire(path.join(runtime, 'package.json'));
      ({ chromium } = requireRuntime('playwright-core'));
    } catch (fallbackError) {
      console.error(`Playwright is unavailable: ${primaryError.message}; ${fallbackError.message}`);
      process.exitCode = 75;
      return;
    }
  }

  let browser = null;
  let activeContext = null;
  try {
    browser = await step('launch browser', () => launchBrowser(chromium));
    const failures = [];
    for (const [name, width, height] of [['desktop', 1440, 900], ['mobile', 390, 844]]) {
      const pageStart = performance.now();
      const context = await step(`${name}: new context`, () => browser.newContext({
        viewport: { width, height },
        deviceScaleFactor: 1
      })).catch((error) => { throw transientError(`Could not create ${name} browser context: ${error.message}`, error); });
      activeContext = context;
      const page = await step(`${name}: new page`, () => context.newPage()).catch((error) => {
        throw transientError(`Could not create ${name} page: ${error.message}`, error);
      });
      page.setDefaultTimeout(30000);
      page.on('pageerror', (error) => {
        failures.push(`${name} pageerror: ${error.message}`);
        console.error(`[capture] ${name} pageerror: ${error.message}`);
      });
      page.on('console', (message) => {
        if (message.type() === 'error') {
          failures.push(`${name} console: ${message.text()}`);
          console.error(`[capture] ${name} console error: ${message.text()}`);
        }
      });
      page.on('response', (response) => {
        if (response.status() >= 400) {
          let sameOrigin = false;
          try { sameOrigin = new URL(response.url()).origin === new URL(url).origin; } catch { /* ignore */ }
          if (sameOrigin) failures.push(`${name} HTTP ${response.status()}: ${response.url()}`);
        }
      });
      let response;
      try {
        response = await step(`${name}: navigate`, () => page.goto(url, { waitUntil: 'load', timeout: 45000 }));
      } catch (error) {
        if (isTransientNavigation(error)) throw transientError(`Navigation to ${url} failed: ${error.message}`, error);
        throw Object.assign(new Error(`Invalid navigation to ${url}: ${error.message}`), { exitCode: 1, cause: error });
      }
      if (!response || !response.ok()) {
        const status = response ? response.status() : 0;
        const transient = !response || [408, 425, 429, 500, 502, 503, 504].includes(status);
        const error = new Error(`HTTP ${status || 'no response'} loading ${url}`);
        error.exitCode = transient ? 75 : 1;
        throw error;
      }
      await step(`${name}: wait for render`, () => waitForRender(page));
      if (failures.length) {
        throw Object.assign(new Error(`Rendering defects detected: ${failures.join('; ')}`), { exitCode: 1 });
      }
      await step(`${name}: screenshot`, () => page.screenshot({
        path: path.join(outputDir, `final-${name}.png`),
        fullPage: false,
        timeout: 30000
      })).catch((error) => {
        if (/Timeout|Target closed|browser has been closed/i.test(`${error.name} ${error.message}`)) {
          throw transientError(`Screenshot failed for ${name}: ${error.message}`, error);
        }
        throw error;
      });
      await step(`${name}: close page`, () => context.close()).catch(() => {});
      activeContext = null;
      console.error(`[capture] ${name}: total ${Math.round(performance.now() - pageStart)}ms`);
    }
  } catch (error) {
    console.error(error && error.stack ? error.stack : String(error));
    process.exitCode = error && error.exitCode ? error.exitCode : 1;
  } finally {
    if (activeContext) await activeContext.close().catch(() => {});
    if (browser) {
      await step('close browser', () => browser.close()).catch((error) => {
        console.error(error.message);
        if (!process.exitCode) process.exitCode = 75;
      });
    }
  }
})();
NODE
