/**
 * 盤點系統 - 後端（Apps Script，只當 API 用；前端放 GitHub Pages）
 *
 * GET  ?action=options  → 回傳 規格/顏色/儲區/盤點員 清單
 * GET  ?action=export&from=2026-09-30&to=2026-10-01 → 回傳該段期間的盤點紀錄（含頭尾兩天）
 * POST body(JSON 字串)  → 寫入盤點紀錄
 *
 * 重點：
 *  1. 批次寫入（setValues）取代逐筆 appendRow
 *  2. LockService：多人同時提交不會互相覆蓋
 *  3. 提交ID 去重：手機離線補傳 / 逾時重送，不會重複寫入
 *  4. 分開記錄「盤點時間」（手機按提交）與「上傳時間」（實際寫入）
 *
 * 部署：部署 → 管理部署 → 網頁應用程式
 *       執行身分：我　／　存取權：任何人
 */

const SHEET_RECORD = '盤點紀錄';
const HEADERS = ['規格', '顏色', '儲區', '盤點員', '每棧板卷數', '棧板數', '餘數', '總卷數', '備註', '盤點時間', '上傳時間', '提交ID'];
// 清單第一列如果是這些字，就是標題，不放進下拉選單
const LIST_TITLES = ['規格', '顏色', '區域 (A)', '儲區', '盤點員'];
const ID_COL = HEADERS.indexOf('提交ID') + 1; // 12

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  try {
    if (action === 'options') return json_({ ok: true, options: getOptions_() });
    if (action === 'export') return json_(exportRecords_(e.parameter.from, e.parameter.to));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return fail_(err);
  }
}

function doPost(e) {
  try {
    return json_(saveRecords_(parse_(e)));
  } catch (err) {
    return fail_(err);
  }
}

function getOptions_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    spec: readList_(ss, '規格清單'),
    color: readList_(ss, '顏色清單'),
    area: readList_(ss, '儲區清單'),
    staff: readList_(ss, '盤點員清單')
  };
}

function readList_(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() === 0) return [];
  const values = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(r => String(r[0]).trim());
  if (LIST_TITLES.includes(values[0])) values.shift();
  return [...new Set(values.filter(Boolean))];
}

function exportRecords_(from, to) {
  const ymd = /^\d{4}-\d{2}-\d{2}$/;
  if (!ymd.test(from) || !ymd.test(to) || from > to) throw coded_('BAD_DATA', '日期區間不對');
  const first = from.replace(/-/g, '/'), last = to.replace(/-/g, '/');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_RECORD);
  if (!sh || sh.getLastRow() < 2) return { ok: true, rows: [], unreadable: 0 };

  const tz = ss.getSpreadsheetTimeZone();
  let unreadable = 0;
  const rows = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(r => {
    if (r.every(v => v === '')) return;
    const time = timeText_(r[9], tz);
    if (!time) { unreadable++; return; }
    const day = time.slice(0, 10);
    if (day >= first && day <= last) rows.push([...r.slice(0, 9), time]);
  });
  return { ok: true, rows, unreadable };
}

// 統一成 yyyy/MM/dd HH:mm。新資料是日期格式；舊資料是文字，如「2026/9/30 下午 3:06:57」
function timeText_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'yyyy/MM/dd HH:mm');
  const m = String(v).match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})\s*(上午|下午)?\s*(\d{1,2}):(\d{2})/);
  if (!m) return '';
  let hour = Number(m[5]);
  if (m[4]) hour = hour % 12 + (m[4] === '下午' ? 12 : 0);
  const two = n => String(n).padStart(2, '0');
  return `${m[1]}/${two(m[2])}/${two(m[3])} ${two(hour)}:${m[6]}`;
}

function saveRecords_(payload) {
  checkPayload_(payload);

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    throw coded_('BUSY', '太多人同時上傳，稍後會自動重試');
  }
  try {
    const sh = getRecordSheet_();

    // 上次其實寫成功了、只是手機沒收到回應 → 直接回成功，不重複寫
    if (isDuplicate_(sh, payload.id)) return { ok: true, duplicate: true };

    const countedAt = payload.createdAt ? new Date(payload.createdAt) : new Date();
    const uploadedAt = new Date();

    const rows = payload.details.map(d => {
      const pcs = toQty_(d.pcsPerPallet);
      const pallet = toInt_(d.palletQty);
      const rem = toQty_(d.remQty || 0);
      return [
        String(d.spec).trim(), String(d.color).trim(),
        String(payload.main.area).trim(), String(payload.main.staff).trim(),
        pcs, pallet, rem, Math.round((pcs * pallet + rem) * 100) / 100,
        String(d.note || ''),
        countedAt, uploadedAt, String(payload.id)
      ];
    });

    const first = sh.getLastRow() + 1;
    // 格線不夠就先加列，否則 getRange 會丟「超出工作表的維度」
    const lack = first + rows.length - 1 - sh.getMaxRows();
    if (lack > 0) sh.insertRowsAfter(sh.getMaxRows(), lack);
    // 規格/顏色/儲區/盤點員固定為純文字，否則像「1-2」會被改成日期
    tryFormat_(sh.getRange(first, 1, rows.length, 4), '@');
    // 盤點時間（第 10 欄）在正式表是「表格」的日期類型欄，改格式會出錯，所以不碰
    tryFormat_(sh.getRange(first, 11, rows.length, 1), 'yyyy/m/d hh:mm:ss');
    sh.getRange(first, 1, rows.length, HEADERS.length).setValues(rows);
    SpreadsheetApp.flush();
    return { ok: true, rows: rows.length };
  } finally {
    lock.releaseLock();
  }
}

// 格式只影響顯示：設不了就算了，不能因此讓資料寫不進去
function tryFormat_(range, format) {
  try {
    range.setNumberFormat(format);
    SpreadsheetApp.flush();   // 讓錯誤在這裡就發生，不要拖到寫資料時
  } catch (err) {
    console.warn('設定格式失敗：' + err.message);
  }
}

function getRecordSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_RECORD) || ss.insertSheet(SHEET_RECORD);
  // 新表，或舊版 10 欄的表 → 補上完整標題列（原「時間」欄會改名為「盤點時間」）
  if (sh.getLastRow() === 0 || sh.getLastColumn() < HEADERS.length) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function isDuplicate_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return false;
  return !!sh.getRange(2, ID_COL, last - 1, 1)
    .createTextFinder(String(id)).matchEntireCell(true).findNext();
}

function parse_(e) {
  try {
    return JSON.parse(e.postData.contents);
  } catch (err) {
    throw coded_('BAD_DATA', '資料格式錯誤');
  }
}

// 有任何一項不對就整筆拒收：寧可留在手機上，也不要寫進不完整的資料
function checkPayload_(p) {
  const bad = msg => coded_('BAD_DATA', msg);
  const empty = v => v === undefined || v === null || String(v).trim() === '';
  if (!p || empty(p.id) || !p.main || !Array.isArray(p.details) || p.details.length === 0) throw bad('資料格式錯誤');
  if (p.details.length > 200) throw bad('單次項目過多（上限 200 項）');
  if (empty(p.main.area)) throw bad('缺少儲區');
  if (empty(p.main.staff)) throw bad('缺少盤點員');
  p.details.forEach((d, i) => {
    const no = '第 ' + (i + 1) + ' 項';
    if (!d || empty(d.spec)) throw bad(no + '缺少規格');
    if (empty(d.color)) throw bad(no + '缺少顏色');
    if (isNaN(toQty_(d.pcsPerPallet))) throw bad(no + '每棧板卷數不對');
    if (isNaN(toInt_(d.palletQty))) throw bad(no + '棧板數不對');
    if (!empty(d.remQty) && isNaN(toQty_(d.remQty))) throw bad(no + '餘數不對');
  });
}

// 每棧板卷數、餘數：0 以上，最多兩位小數，小數點可用「.」或「,」；其他一律 NaN
function toQty_(v) {
  return /^\d+([.,]\d{1,2})?$/.test(String(v)) ? Number(String(v).replace(',', '.')) : NaN;
}

// 棧板數：只接受 0 以上的整數，其他一律 NaN
function toInt_(v) {
  return /^\d+$/.test(String(v)) ? Number(v) : NaN;
}

function coded_(code, message) {
  const err = new Error(message);
  err.code = code;
  return err;
}

// code 給前端挑對應語言的訊息；error 是中文細節，給管理的人看
function fail_(err) {
  return json_({ ok: false, code: err.code || 'SERVER', error: String(err.message || err) });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
