// 在 node 裡用假的 SpreadsheetApp / LockService 測 Code.gs
// 執行：npm test
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const CODE = fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8');
const HEADERS = ['規格', '顏色', '儲區', '盤點員', '每棧板卷數', '棧板數', '餘數', '總卷數', '備註', '盤點時間', '上傳時間', '提交ID'];
const OLD_HEADERS = ['D: 規格', 'E: 顏色', 'C: 盤點區域', 'B: 盤點員', 'F: 數量/棧板', 'G: 棧板數量', 'H: 餘數', 'I: 自動計算總數 (公式: =F*G+H)', '第 1 欄', 'A: 時間戳記'];
const OLD_ROW = ['252102ATN', 'A170', '2F-1', 'Uyen', 12, 30, 0, 360, '', '2026/4/29 上午8:58:03'];

// 假工作表：格線大小固定，超出範圍會像真的試算表一樣丟錯
class Sheet {
  constructor(rows = [], maxRows = 1000) {
    this.rows = rows.map(r => [...r]);
    this.maxRows = maxRows;
    this.formats = {};
    this.typedCols = [];
    this.setValuesCalls = 0;
  }
  getLastRow() {
    for (let i = this.rows.length; i > 0; i--) if (this.rows[i - 1].some(v => v !== '' && v != null)) return i;
    return 0;
  }
  getLastColumn() {
    return Math.max(0, ...this.rows.map(r => r.reduce((m, v, i) => (v !== '' && v != null ? i + 1 : m), 0)));
  }
  getMaxRows() { return this.maxRows; }
  insertRowsAfter(after, n) { this.maxRows += n; }
  setFrozenRows() {}
  getRange(row, col, nr = 1, nc = 1) {
    if (row < 1 || col < 1 || nr < 1 || row + nr - 1 > this.maxRows) throw new Error('範圍的座標超出工作表的維度。');
    const sh = this;
    const read = () => Array.from({ length: nr }, (_, i) =>
      Array.from({ length: nc }, (_, j) => (sh.rows[row - 1 + i] || [])[col - 1 + j] ?? ''));
    const range = {
      getValues: read,
      getDisplayValues: () => read().map(r => r.map(String)),
      setValues(v) {
        assert.equal(v.length, nr); v.forEach(r => assert.equal(r.length, nc));
        sh.setValuesCalls++;
        v.forEach((r, i) => {
          const t = (sh.rows[row - 1 + i] ||= []);
          r.forEach((x, j) => { t[col - 1 + j] = x; });
        });
        return range;
      },
      setNumberFormat(f) {
        // Google 表格（Table）裡有指定類型的欄，真的試算表不准改數字格式
        for (let j = 0; j < nc; j++) if (sh.typedCols.includes(col + j)) throw new Error('無法設定類型欄的數字格式');
        for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) sh.formats[`${row + i},${col + j}`] = f;
        return range;
      },
      createTextFinder(text) {
        let entire = false;
        const finder = {
          matchEntireCell(b) { entire = b; return finder; },
          findNext: () => (read().flat().some(v => (entire ? String(v) === text : String(v).includes(text))) ? {} : null)
        };
        return finder;
      }
    };
    return range;
  }
}

function load(sheets, { lockFails = false, brokenSpreadsheet = false } = {}) {
  const lock = { held: false, released: 0 };
  const ctx = vm.createContext({ console: { warn() {} },
    SpreadsheetApp: {
      getActiveSpreadsheet() {
        if (brokenSpreadsheet) throw new Error('服務無法使用');
        return {
          getSheetByName: n => sheets[n] || null,
          insertSheet: n => (sheets[n] = new Sheet()),
          getSpreadsheetTimeZone: () => 'Asia/Ho_Chi_Minh'
        };
      },
      flush() {}
    },
    Utilities: {
      // 只支援程式用到的 yyyy/MM/dd HH:mm
      formatDate: (d, tz) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz, dateStyle: 'short', timeStyle: 'short' }).format(d).replace(/-/g, '/')
    },
    LockService: {
      getScriptLock: () => ({
        waitLock() { if (lockFails) throw new Error('鎖定逾時'); lock.held = true; },
        releaseLock() { lock.held = false; lock.released++; }
      })
    },
    ContentService: {
      MimeType: { JSON: 'json' },
      createTextOutput: s => ({ s, setMimeType() { return this; } })
    }
  });
  vm.runInContext(CODE, ctx);
  return {
    lock,
    get: e => JSON.parse(ctx.doGet(e).s),
    post: body => JSON.parse(ctx.doPost({ postData: { contents: typeof body === 'string' ? body : JSON.stringify(body) } }).s)
  };
}

const payload = (over = {}) => ({
  id: 'id-1', createdAt: '2026-12-17T01:00:00.000Z',
  main: { area: '2F-1', staff: 'Uyen' },
  details: [
    { spec: '503A', color: 'A170', pcsPerPallet: 12, palletQty: 3, remQty: 5 },
    { spec: '255B', color: 'A990', pcsPerPallet: 8, palletQty: 1, remQty: 0 }
  ],
  ...over
});
const detail = over => ({ ...payload().details[0], ...over });

test('正常寫入：一次 setValues 寫完，總卷數與時間正確', () => {
  const sh = new Sheet([HEADERS]);
  const api = load({ 盤點紀錄: sh });
  assert.deepEqual(api.post(payload()), { ok: true, rows: 2 });
  assert.equal(sh.setValuesCalls, 1);
  assert.equal(sh.rows.length, 3);
  assert.deepEqual(sh.rows[1].slice(0, 9), ['503A', 'A170', '2F-1', 'Uyen', 12, 3, 5, 41, '']);
  assert.equal(sh.rows[1][9].toISOString(), '2026-12-17T01:00:00.000Z');
  assert.equal(sh.rows[2][11], 'id-1');
  assert.equal(api.lock.released, 1);
});

test('同一個 ID 送兩次只寫一次', () => {
  const sh = new Sheet([HEADERS]);
  const api = load({ 盤點紀錄: sh });
  api.post(payload());
  assert.deepEqual(api.post(payload()), { ok: true, duplicate: true });
  assert.equal(sh.rows.length, 3);
});

test('缺欄位或數量不對：回 ok:false，而且一列都不寫', () => {
  const cases = {
    缺id: payload({ id: '' }),
    缺main: payload({ main: undefined }),
    缺儲區: payload({ main: { area: '', staff: 'Uyen' } }),
    缺盤點員: payload({ main: { area: '2F-1' } }),
    明細是空的: payload({ details: [] }),
    明細是null: payload({ details: [null] }),
    缺規格: payload({ details: [detail({ spec: undefined })] }),
    第二項缺顏色: payload({ details: [detail(), detail({ color: ' ' })] }),
    缺每棧板卷數: payload({ details: [detail({ pcsPerPallet: undefined })] }),
    棧板數空白: payload({ details: [detail({ palletQty: '' })] }),
    棧板數是小數: payload({ details: [detail({ palletQty: 1.5 })] }),
    小數超過兩位: payload({ details: [detail({ pcsPerPallet: '1.234' })] }),
    負數: payload({ details: [detail({ remQty: -1 })] }),
    不是JSON: '{壞掉'
  };
  for (const [name, body] of Object.entries(cases)) {
    const sh = new Sheet([HEADERS]);
    const res = load({ 盤點紀錄: sh }).post(body);
    assert.equal(res.ok, false, name);
    assert.ok(res.error, name);
    assert.equal(res.code, 'BAD_DATA', name);
    assert.equal(sh.rows.length, 1, name);
  }
});

test('每棧板卷數、餘數可以是小數，總卷數沒有浮點誤差', () => {
  const sh = new Sheet([HEADERS]);
  const details = [detail({ pcsPerPallet: 7.9, palletQty: 3, remQty: 0.6 }), detail({ pcsPerPallet: '4,2', palletQty: 1, remQty: '0,1' })];
  assert.equal(load({ 盤點紀錄: sh }).post(payload({ details })).ok, true);
  assert.deepEqual(sh.rows[1].slice(4, 8), [7.9, 3, 0.6, 24.3]);
  assert.deepEqual(sh.rows[2].slice(4, 8), [4.2, 1, 0.1, 4.3]);
});

test('餘數空白視為 0', () => {
  const sh = new Sheet([HEADERS]);
  assert.equal(load({ 盤點紀錄: sh }).post(payload({ details: [detail({ remQty: '' })] })).ok, true);
  assert.equal(sh.rows[1][6], 0);
});

test('舊表 10 欄：補成 12 欄標題，舊資料不動', () => {
  const sh = new Sheet([OLD_HEADERS, OLD_ROW]);
  assert.equal(load({ 盤點紀錄: sh }).post(payload()).ok, true);
  assert.deepEqual(sh.rows[0], HEADERS);
  assert.deepEqual(sh.rows[1], OLD_ROW);
  assert.equal(sh.rows.length, 4);
});

test('格線剛好用滿（實際的表就是這樣）：自動加列後寫入', () => {
  const sh = new Sheet([OLD_HEADERS, OLD_ROW], 2);
  assert.deepEqual(load({ 盤點紀錄: sh }).post(payload()), { ok: true, rows: 2 });
  assert.equal(sh.rows[3][0], '255B');
});

test('文字欄設成純文字，避免儲區 1-2 被試算表改成日期', () => {
  const sh = new Sheet([HEADERS]);
  load({ 盤點紀錄: sh }).post(payload());
  for (const c of [1, 2, 3, 4]) assert.equal(sh.formats[`2,${c}`], '@');
});

test('正式表的盤點時間是表格的類型欄，不能改格式：照樣要寫得進去', () => {
  for (const typed of [[10], [1, 2, 3, 4, 10, 11]]) {
    const sh = new Sheet([OLD_HEADERS, OLD_ROW], 2);
    sh.typedCols = typed;
    assert.deepEqual(load({ 盤點紀錄: sh }).post(payload()), { ok: true, rows: 2 });
    assert.equal(sh.rows[2][9].toISOString(), '2026-12-17T01:00:00.000Z');
    assert.equal(sh.rows[3][11], 'id-1');
  }
});

test('options 回傳四份清單，去空白、去重複、不含標題列', () => {
  const api = load({
    規格清單: new Sheet([['1012A'], ['1210A'], [''], ['1012A']]),
    顏色清單: new Sheet([['顏色'], ['A170']]),
    儲區清單: new Sheet([['區域 (A)'], ['2F-1']]),
    盤點員清單: new Sheet([])
  });
  assert.deepEqual(api.get({ parameter: { action: 'options' } }), {
    ok: true, options: { spec: ['1012A', '1210A'], color: ['A170'], area: ['2F-1'], staff: [] }
  });
});

test('讀清單出錯、鎖定逾時、沒有參數：都回 ok:false，不丟例外', () => {
  const broken = load({}, { brokenSpreadsheet: true }).get({ parameter: { action: 'options' } });
  assert.equal(broken.ok, false);
  assert.ok(broken.error);
  const busy = load({ 盤點紀錄: new Sheet([HEADERS]) }, { lockFails: true }).post(payload());
  assert.equal(busy.ok, false);
  assert.equal(busy.code, 'BUSY');
  assert.equal(load({}).get(undefined).ok, false);
});

test('匯出：依盤點日期篩選（含頭尾兩天），舊的中文時間文字和新的日期格式都認得', () => {
  const row = (spec, time) => [spec, 'A170', 'CM', 'U', 4.2, 2, 0, 8.4, '', time];
  const sh = new Sheet([HEADERS,
    row('早一天', '2026/9/29 下午 11:59:59'),
    row('舊上午', '2026/9/30 上午 12:05:00'),
    row('舊下午', '2026/9/30\u2009下午3:06:57'),
    row('新格式', new Date('2026-09-30T17:30:00Z')),   // 越南時間 10/1 00:30
    row('晚一天', '2026/10/2 上午 8:00:00'),
    row('看不懂', '???')
  ]);
  const res = load({ 盤點紀錄: sh }).get({ parameter: { action: 'export', from: '2026-09-30', to: '2026-10-01' } });
  assert.equal(res.ok, true);
  assert.deepEqual(res.rows.map(r => [r[0], r[9]]), [['舊上午', '2026/09/30 00:05'], ['舊下午', '2026/09/30 15:06'], ['新格式', '2026/10/01 00:30']]);
  assert.deepEqual(res.rows[0].slice(1, 9), ['A170', 'CM', 'U', 4.2, 2, 0, 8.4, '']);
  assert.equal(res.unreadable, 1);
});

test('匯出：日期不對回 ok:false；空表或沒有表回 0 筆，也不會新建工作表', () => {
  const get = (api, from, to) => api.get({ parameter: { action: 'export', from, to } });
  const empty = {};
  for (const [f, t] of [['', ''], ['2026-9-1', '2026-09-30'], ['2026-10-01', '2026-09-30']]) {
    assert.equal(get(load({ 盤點紀錄: new Sheet([HEADERS]) }), f, t).code, 'BAD_DATA');
  }
  assert.deepEqual(get(load({ 盤點紀錄: new Sheet([HEADERS]) }), '2026-09-01', '2026-09-30'), { ok: true, rows: [], unreadable: 0 });
  assert.deepEqual(get(load(empty), '2026-09-01', '2026-09-30').rows, []);
  assert.deepEqual(Object.keys(empty), []);
});
