// Service Worker 實機流程（Playwright + Chromium）。執行：npm run test:sw
// 第一次要先執行：npx playwright install chromium
const test = require('node:test');
const assert = require('node:assert/strict');
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const { chromium } = require('playwright');

const ROOT = path.join(__dirname, '..');
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.json': 'application/json', '.svg': 'image/svg+xml' };
const API = 'https://script.google.com/**';

async function start(t) {
  const state = { hang: false, offline: false };
  const server = http.createServer((req, res) => {
    if (state.hang) return; // 連得上但不回應：模擬很差的網路
    const name = new URL(req.url, 'http://x').pathname.replace(/^\/$/, '/index.html');
    const file = path.join(ROOT, name);
    if (!fs.existsSync(file)) { res.writeHead(404).end(); return; }
    res.writeHead(200, { 'Content-Type': TYPES[path.extname(file)] || 'text/plain' }).end(fs.readFileSync(file));
  });
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  const browser = await chromium.launch();
  const context = await browser.newContext();
  t.after(async () => { await browser.close(); server.closeAllConnections(); server.close(); });

  const posts = [];
  await context.route(API, route => {
    if (state.offline) return route.abort('internetdisconnected'); // route 不受 setOffline 影響，要自己擋
    const req = route.request();
    if (req.method() === 'POST') posts.push(JSON.parse(req.postData()));
    return route.fulfill({
      headers: { 'Access-Control-Allow-Origin': '*' }, contentType: 'application/json',
      body: JSON.stringify(req.method() === 'POST' ? { ok: true, rows: 1 }
        : { ok: true, options: { spec: ['503A'], color: ['A170'], area: ['2F-1'], staff: [] } })
    });
  });
  const page = await context.newPage();
  await page.goto(`http://127.0.0.1:${server.address().port}/`);
  await page.evaluate(() => navigator.serviceWorker.ready);
  await page.waitForFunction(() => navigator.serviceWorker.controller && localStorage.getItem('inv_opts'));
  return { state, context, page, posts };
}

async function fillAndSubmit(page) {
  await page.fill('#area', '2F-1');
  await page.fill('#staff', 'Uyen');
  await page.fill('#cards .spec', '503A');
  await page.fill('#cards .color', 'A170');
  await page.fill('#cards .pcs', '12');
  await page.fill('#cards .pallet', '3');
  await page.click('#btnSubmit');
}
const queued = page => page.evaluate(() => JSON.parse(localStorage.getItem('inv_queue') || '[]').length);

test('載入 → 離線 → 重新整理 → 能開、能輸入、能提交 → 恢復連線後上傳一次', async t => {
  const { state, context, page, posts } = await start(t);
  state.offline = true;
  await context.setOffline(true);
  await page.reload();
  assert.match(await page.textContent('h1'), /盤點系統/);
  assert.ok(await page.isVisible('.offline-banner'));
  await fillAndSubmit(page);
  assert.equal(await queued(page), 1);
  assert.equal(posts.length, 0);
  await page.reload();
  assert.equal(await queued(page), 1);
  state.offline = false;
  await context.setOffline(false);
  await page.waitForFunction(() => localStorage.getItem('inv_queue') === '[]');
  assert.equal(posts.length, 1);
});

test('網路連著但沒回應：約 4 秒後改用快取開頁面', async t => {
  const { state, page } = await start(t);
  state.hang = true;
  const begin = Date.now();
  await page.reload({ waitUntil: 'domcontentloaded' });
  const ms = Date.now() - begin;
  assert.match(await page.textContent('h1'), /盤點系統/);
  assert.ok(ms >= 3500 && ms < 10000, `花了 ${ms} ms`);
});

test('快取裡只有自己網站的檔案，沒有 Apps Script 的回應', async t => {
  const { page } = await start(t);
  const urls = await page.evaluate(async () => {
    const out = [];
    for (const k of await caches.keys()) for (const r of await (await caches.open(k)).keys()) out.push(r.url);
    return out;
  });
  assert.ok(urls.length >= 4);
  assert.deepEqual(urls.filter(u => u.includes('google')), []);
});
