// 前端離線流程測試（jsdom）。執行：npm test
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { JSDOM } = require('jsdom');

const HTML = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const OPTIONS = { spec: ['503A', '255B'], color: ['A170', 'A990'], area: ['2F-1', '2F-2'], staff: ['Uyen'] };
const CJK = /[\u4e00-\u9fff]/;
const tick = (ms = 30) => new Promise(r => setTimeout(r, ms));
const reply = obj => ({ json: async () => obj });

/**
 * 開一個頁面。storage 可傳入上一頁的內容，模擬重新整理。
 * server(body, opts) 決定 POST 的回應；計時器由測試手動觸發。
 */
async function open(t, { online = true, storage = {}, server = async () => reply({ ok: true, rows: 1 }), options = OPTIONS, brokenStorage = false } = {}) {
  const p = { posts: [], alerts: [], confirms: [], confirmAnswer: true, online, server, intervals: [], timeouts: [], exports: [], files: [] };
  const dom = new JSDOM(HTML, {
    url: 'https://example.test/', runScripts: 'dangerously', pretendToBeVisual: true,
    beforeParse(w) {
      Object.defineProperty(w.navigator, 'onLine', { get: () => p.online });
      for (const [k, v] of Object.entries(storage)) w.localStorage.setItem(k, v);
      if (brokenStorage) w.Storage.prototype.setItem = () => { throw new Error('QuotaExceeded'); };
      w.alert = m => p.alerts.push(m);
      w.confirm = m => { p.confirms.push(m); return p.confirmAnswer; };
      w.URL.createObjectURL = blob => { p.files.push({ blob }); return 'blob:x'; };
      w.URL.revokeObjectURL = () => {};
      w.HTMLAnchorElement.prototype.click = function () { p.files.at(-1).name = this.download; };
      w.scrollTo = () => {};
      w.Element.prototype.scrollIntoView = () => {};
      w.setInterval = (fn, ms) => { p.intervals.push({ fn, ms }); return p.intervals.length; };
      const realSetTimeout = w.setTimeout.bind(w);
      // 15 秒以上的是 fetch 逾時，收起來由測試觸發
      w.setTimeout = (fn, ms) => {
        if (ms < 15000) return realSetTimeout(fn, ms);
        p.timeouts.push({ fn, ms }); return -p.timeouts.length;
      };
      w.fetch = async (url, opts = {}) => {
        if (!p.online) throw new TypeError('Failed to fetch');
        if (opts.method === 'POST') {
          p.posts.push({ url, opts, body: JSON.parse(opts.body) });
          return p.server(p.posts.at(-1).body, opts);
        }
        if (String(url).includes('action=export')) { p.exports.push(String(url)); return p.exportServer(); }
        return reply({ ok: true, options });
      };
    }
  });
  const w = dom.window, d = w.document;
  t.after(() => w.close());
  Object.assign(p, {
    w, d,
    $: s => d.querySelector(s),
    queue: () => JSON.parse(w.localStorage.getItem('inv_queue') || '[]'),
    storage: () => Object.fromEntries(Object.keys(w.localStorage).map(k => [k, w.localStorage.getItem(k)])),
    type(el, v) { el.value = v; el.dispatchEvent(new w.Event('input', { bubbles: true })); },
    fill({ area = '2F-1', staff = 'Uyen', spec = '503A', color = 'A170', pcs = '12', pallet = '3', rem = '' } = {}) {
      p.type(p.$('#area'), area); p.type(p.$('#staff'), staff);
      for (const [c, v] of Object.entries({ spec, color, pcs, pallet, rem })) p.type(p.$('#cards .' + c), v);
    },
    submit() { p.$('#btnSubmit').click(); },
    setOnline(v) { p.online = v; w.dispatchEvent(new w.Event(v ? 'online' : 'offline')); },
    toast: () => p.$('#toast').textContent
  });
  await tick();
  return p;
}

test('1. 離線提交 → 佇列 1 筆 → 恢復連線 → 佇列歸零、只 POST 1 次', async t => {
  const p = await open(t, { online: false });
  assert.match(p.$('#syncPill').className, /offline/);
  assert.ok(p.d.body.classList.contains('is-offline'));
  p.fill(); p.submit(); await tick();
  assert.equal(p.queue().length, 1);
  assert.equal(p.posts.length, 0);
  assert.equal(p.$('#area').value, '');
  assert.equal(p.$('#staff').value, 'Uyen');   // 輸入框保留原字，畫面用 CSS 顯示成大寫
  p.setOnline(true); await tick();
  assert.equal(p.queue().length, 0);
  assert.equal(p.posts.length, 1);
  assert.equal(p.$('#syncPill').className, 'sync');
});

test('POST 的格式：text/plain、內容與後端約定一致', async t => {
  const p = await open(t);
  p.fill({ rem: '5' }); p.submit(); await tick();
  const { opts, body } = p.posts[0];
  assert.match(opts.headers['Content-Type'], /^text\/plain/);
  assert.ok(body.id && body.createdAt);
  assert.deepEqual(body.main, { area: '2F-1', staff: 'UYEN' });
  assert.deepEqual(body.details, [{ spec: '503A', color: 'A170', pcsPerPallet: 12, palletQty: 3, remQty: 5 }]);
});

test('2. POST 30 秒逾時 → 留在佇列 → 20 秒定時重試成功，用同一個 ID', async t => {
  const p = await open(t, {
    server: (_, { signal }) => new Promise((_, rej) => signal.addEventListener('abort', () => rej(new Error('aborted'))))
  });
  p.fill(); p.submit(); await tick();
  const timer = p.timeouts.find(x => x.ms === 30000);
  assert.ok(timer, '應該設 30 秒逾時');
  timer.fn(); await tick();
  assert.equal(p.queue().length, 1);
  assert.match(p.$('#syncPill').className, /offline/);

  const written = new Set();
  p.server = async b => { written.add(b.id); return reply({ ok: true }); };
  p.intervals.find(x => x.ms === 20000).fn(); await tick();
  assert.equal(p.queue().length, 0);
  assert.equal(p.posts.length, 2);
  assert.equal(p.posts[0].body.id, p.posts[1].body.id);
  assert.equal(written.size, 1);
  p.intervals.find(x => x.ms === 20000).fn(); await tick();
  assert.equal(p.posts.length, 2, '成功後不再重送');
});

test('3. 伺服器回 ok:false → 資料不刪除、顯示錯誤', async t => {
  const p = await open(t, { server: async () => reply({ ok: false, code: 'BAD_DATA', error: '缺少規格' }) });
  p.fill(); p.submit(); await tick();
  assert.equal(p.queue().length, 1);
  assert.match(p.toast(), /缺少規格/);
  assert.match(p.$('#syncPill').className, /pending/);
});

test('某一筆被伺服器拒收，不會擋住後面的資料', async t => {
  const p = await open(t, { online: false });
  p.fill({ area: '2F-1' }); p.submit();
  p.fill({ area: '2F-2' }); p.submit(); await tick();
  p.server = async b => reply(b.main.area === '2F-1' ? { ok: false, code: 'BAD_DATA', error: 'x' } : { ok: true });
  p.setOnline(true); await tick();
  assert.deepEqual(p.queue().map(q => q.main.area), ['2F-1']);
  assert.equal(p.posts.length, 2);
});

test('伺服器回的不是 JSON（網址填錯、權限沒開）→ 保留資料並顯示錯誤，不誤報離線', async t => {
  const p = await open(t, { server: async () => ({ status: 404, json: async () => { throw new SyntaxError('Unexpected token <'); } }) });
  p.fill(); p.submit(); await tick();
  assert.equal(p.queue().length, 1);
  assert.doesNotMatch(p.$('#syncPill').className, /offline/);
  assert.match(p.toast(), /404/);
});

test('切回前景、點狀態鈕都會補傳', async t => {
  for (const trigger of [
    p => p.d.dispatchEvent(new p.w.Event('visibilitychange')),
    p => p.$('#syncPill').click()
  ]) {
    const p = await open(t, { online: false });
    p.fill(); p.submit(); await tick();
    p.online = true; // 沒有觸發 online 事件
    trigger(p); await tick();
    assert.equal(p.queue().length, 0);
    assert.equal(p.posts.length, 1);
  }
});

test('離線提交後關掉頁面，重開有網路會自動上傳', async t => {
  const a = await open(t, { online: false });
  a.fill(); a.submit(); await tick();
  const b = await open(t, { storage: a.storage() });
  assert.equal(b.posts.length, 1);
  assert.equal(b.queue().length, 0);
});

test('4. 重新整理後草稿還原', async t => {
  const a = await open(t);
  a.fill({ rem: '7' });
  a.$('#btnAdd').click();
  a.type(a.d.querySelectorAll('#cards .spec')[1], '255B');
  await tick(450);
  const b = await open(t, { storage: a.storage() });
  assert.equal(b.$('#area').value, '2F-1');
  assert.equal(b.d.querySelectorAll('#cards .card').length, 2);
  assert.equal(b.$('#cards .rem').value, '7');
  assert.equal(b.$('#cards .sum').textContent, '43');
  assert.equal(b.d.querySelectorAll('#cards .spec')[1].value, '255B');
});

test('切到背景時立刻存草稿，不等 0.4 秒', async t => {
  const a = await open(t);
  a.type(a.$('#area'), '2F-2');
  Object.defineProperty(a.d, 'hidden', { value: true });
  a.d.dispatchEvent(new a.w.Event('visibilitychange'));
  assert.equal(JSON.parse(a.storage().inv_draft).area, '2F-2');
});

test('離線重開時，下拉選單用快取的清單', async t => {
  const a = await open(t);
  const b = await open(t, { online: false, storage: a.storage() });
  b.type(b.$('#cards .spec'), '503');
  assert.equal(b.$('#cards .dropdown').textContent, '503A');
});

test('localStorage 不能用 → 存記憶體、警告不要關頁面，仍能上傳', async t => {
  const p = await open(t, { online: false, brokenStorage: true });
  p.fill(); p.submit(); await tick();
  assert.match(p.alerts.join(), /請勿關閉頁面/);
  p.setOnline(true); await tick();
  assert.equal(p.posts.length, 1);
  assert.equal(p.$('#syncPill').className, 'sync');
});

test('規格、顏色、儲區、盤點員不在清單 → 跳確認，取消就不送', async t => {
  const p = await open(t);
  p.confirmAnswer = false;
  p.fill({ area: 'Cm', staff: 'U', spec: '999Z', color: 'D000' }); p.submit(); await tick();
  for (const v of ['CM', 'U', '999Z', 'D000']) assert.ok(p.confirms[0].includes(v), v);
  assert.equal(p.queue().length + p.posts.length, 0);
  assert.equal(p.$('#area').value, 'Cm');
  p.confirmAnswer = true;
  p.submit(); await tick();
  assert.equal(p.posts.length, 1);
});

test('小寫自動轉大寫，大小寫不同不算不在清單', async t => {
  const p = await open(t);
  p.fill({ area: '2f-1', staff: 'uyen', spec: '503a', color: 'a170' }); p.submit(); await tick();
  assert.deepEqual(p.confirms, []);
  assert.deepEqual(p.posts[0].body.main, { area: '2F-1', staff: 'UYEN' });
  assert.equal(p.posts[0].body.details[0].spec, '503A');
  assert.equal(p.posts[0].body.details[0].color, 'A170');
});

test('必填與數量檢查；餘數可空白，0 可以', async t => {
  const p = await open(t);
  for (const bad of [{ area: '' }, { staff: '' }, { spec: '' }, { color: '' }, { pcs: '' }, { pallet: '' }]) {
    p.fill(bad); p.submit();
  }
  assert.equal(p.alerts.length, 6);
  for (const [bad, msg] of [
    [{ pallet: '1.5' }, /棧板數.*整數/], [{ pallet: '-1' }, /整數/],
    [{ pcs: '-1' }, /小數/], [{ pcs: '1.234' }, /小數/], [{ rem: '1.200,5' }, /小數/], [{ rem: 'abc' }, /小數/]
  ]) {
    p.alerts.length = 0;
    p.fill(bad); p.submit();
    assert.match(p.alerts[0], msg, JSON.stringify(bad));
  }
  await tick();
  assert.equal(p.posts.length, 0);
  p.fill({ pcs: '0', pallet: '0', rem: '' }); p.submit(); await tick();
  assert.equal(p.posts[0].body.details[0].remQty, 0);
});

test('小數用點或逗號都可以，總卷數沒有浮點誤差', async t => {
  const p = await open(t);
  p.fill({ pcs: '7.9', pallet: '3', rem: '0,6' });
  assert.equal(p.$('#cards .sum').textContent, '24.3');
  p.$('#btnAdd').click();
  const second = p.d.querySelectorAll('#cards .card')[1];
  for (const [c, v] of [['spec', '255B'], ['color', 'A990'], ['pcs', '0.1'], ['pallet', '1'], ['rem', '0.1']]) p.type(second.querySelector('.' + c), v);
  assert.equal(p.$('#statRolls').textContent, '24.5');
  p.submit(); await tick();
  const { pcsPerPallet, palletQty, remQty } = p.posts[0].body.details[0];
  assert.deepEqual([pcsPerPallet, palletQty, remQty], [7.9, 3, 0.6]);
});

test('棧板數打了瀏覽器讀不懂的內容 → 擋下，不當成空白', async t => {
  const p = await open(t);
  p.fill();
  Object.defineProperty(p.$('#cards .pallet'), 'validity', { value: { badInput: true } });
  p.submit(); await tick();
  assert.equal(p.posts.length, 0);
  assert.match(p.alerts[0], /整數/);
});

test('數量欄叫出數字鍵盤', async t => {
  const p = await open(t);
  const mode = c => p.$('#cards ' + c).getAttribute('inputmode');
  assert.deepEqual(['.pcs', '.pallet', '.rem'].map(mode), ['decimal', 'numeric', 'decimal']);
  // number 欄位遇到逗號會讀成空字串，所以可填小數的欄位要用 text
  assert.equal(p.$('#cards .pcs').type, 'text');
});

test('5. 越南文介面沒有任何中文字（畫面、標題、placeholder、alert、confirm、toast）', async t => {
  const p = await open(t);
  p.$('#langBtn').click();
  const seen = [];
  const snap = () => {
    const body = p.d.body.cloneNode(true);
    body.querySelectorAll('script,template').forEach(e => e.remove());
    seen.push(body.textContent, p.d.title, p.toast());
    p.d.querySelectorAll('*').forEach(e => ['placeholder', 'title', 'aria-label', 'alt'].forEach(a => seen.push(e.getAttribute(a) || '')));
  };
  snap();
  p.$('#btnAdd').click(); snap();
  p.$('#cards .btn-del').click();
  p.$('#cards .btn-del').click();                    // 只剩一項
  p.submit();                                        // 沒填儲區
  p.fill({ spec: '' }); p.submit();                  // 缺欄位
  p.fill({ rem: 'x', pallet: '0.5' }); p.submit();   // 數量不對
  p.fill({ area: 'Cm' }); p.submit(); snap(); await tick(); snap();   // 確認 → 上傳成功
  for (const res of [{ ok: false, code: 'BAD_DATA', error: '資料格式錯誤' }, { ok: false, code: 'BUSY', error: '鎖定逾時' }, { ok: false, error: '未知錯誤' }]) {
    p.server = async () => reply(res);
    p.fill(); p.submit(); await tick(); snap();
  }
  p.setOnline(false); p.fill(); p.submit(); await tick(); snap();
  const all = [...seen, ...p.alerts, ...p.confirms];
  assert.ok(p.alerts.length >= 4 && p.confirms.length >= 1);
  assert.deepEqual(all.filter(s => CJK.test(s)), []);
});

test('越南文翻譯沒有漏掉任何一個 key', async t => {
  const p = await open(t);
  const { zh, vi } = p.w.eval('T');
  assert.deepEqual(Object.keys(vi).sort(), Object.keys(zh).sort());
});

const EXPORT_ROWS = [
  ['503A', 'A170', 'CM', 'U', 7.9, 3, 0.6, 24.3, '', '2026/09/30 08:01'],
  ['503a', 'A170', '2F', 'U', 0.1, 1, 0, 0.1, 'a<b&c', '2026/09/30 09:00'],
  ['255B', 'D000', 'GN', 'U', 5, 1, 0, 5, '', '2026/10/01 09:00']
];
async function runExport(p, from, to) {
  p.$('#btnOpenExport').click();
  if (from !== undefined) { p.$('#expFrom').value = from; p.$('#expTo').value = to; }
  p.$('#btnExport').click(); await tick(30);
}
const readBlob = (p, blob) => new Promise(r => { const f = new p.w.FileReader(); f.onload = () => r(Buffer.from(f.result).toString('utf8')); f.readAsArrayBuffer(blob); });

test('匯出：帶著日期去要資料，下載 Excel，有明細和依規格＋顏色的彙總', async t => {
  const p = await open(t);
  p.exportServer = async () => reply({ ok: true, rows: EXPORT_ROWS, unreadable: 0 });
  await runExport(p, '2026-09-30', '2026-10-01');
  assert.match(p.exports[0], /from=2026-09-30&to=2026-10-01/);
  assert.equal(p.files.length, 1);
  assert.match(p.files[0].name, /2026-09-30_2026-10-01\.xlsx$/);
  const x = await readBlob(p, p.files[0].blob);
  const [detail, summary] = x.match(/<sheetData>.*?<\/sheetData>/gs);
  const cells = s => [...s.matchAll(/<row[^>]*>(.*?)<\/row>/gs)].map(r => [...r[1].matchAll(/<(?:v|t)[^>]*>(.*?)<\/(?:v|t)>/g)].map(c => c[1]));
  assert.equal(cells(detail).length, 4);
  assert.ok(detail.includes('a&lt;b&amp;c'));
  assert.deepEqual(cells(summary), [['規格', '顏色', '總卷數'], ['255B', 'D000', '5'], ['503A', 'A170', '24.4'], ['合計', '29.4']]);
  assert.match(p.$('#expMsg').textContent, /3 筆.*2026\/09\/30.*2026\/10\/01/s);
});

test('匯出：沒資料、日期不對、離線、伺服器錯誤都有說明，不下載空檔', async t => {
  const p = await open(t);
  p.exportServer = async () => reply({ ok: true, rows: [], unreadable: 0 });
  await runExport(p, '2026-01-01', '2026-01-02');
  assert.match(p.$('#expMsg').textContent, /沒有/);
  await runExport(p, '2026-01-03', '2026-01-02');
  assert.match(p.$('#expMsg').textContent, /日期/);
  assert.equal(p.exports.length, 1);
  p.exportServer = async () => reply({ ok: false, code: 'SERVER', error: '壞了' });
  await runExport(p, '2026-01-01', '2026-01-02');
  assert.match(p.$('#expMsg').textContent, /壞了/);
  p.setOnline(false);
  await runExport(p, '2026-01-01', '2026-01-02');
  assert.match(p.$('#expMsg').textContent, /網路/);
  assert.equal(p.files.length, 0);
  assert.equal(p.$('#btnExport').disabled, false);
});

test('匯出：有看不懂時間的資料要提醒，不默默漏掉', async t => {
  const p = await open(t);
  p.exportServer = async () => reply({ ok: true, rows: EXPORT_ROWS, unreadable: 2 });
  await runExport(p, '2026-09-30', '2026-10-01');
  assert.match(p.$('#expMsg').textContent, /2 筆.*時間/);
});

test('匯出：越南文介面和檔案都沒有中文', async t => {
  const p = await open(t);
  p.$('#langBtn').click();
  p.exportServer = async () => reply({ ok: true, rows: EXPORT_ROWS, unreadable: 1 });
  await runExport(p, '2026-09-30', '2026-10-01');
  const seen = [p.$('#expMsg').textContent, p.files[0].name, await readBlob(p, p.files[0].blob)];
  p.exportServer = async () => reply({ ok: false, error: '壞了' });
  await runExport(p, '2026-09-30', '2026-10-01');
  seen.push(p.$('#expMsg').textContent, p.$('#exportBox').textContent);
  assert.deepEqual(seen.filter(s => CJK.test(s)), []);
});
