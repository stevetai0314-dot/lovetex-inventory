/**
 * 盤點系統 - 後端（Apps Script，只當 API 用；前端放 GitHub Pages）
 *
 * GET  ?action=options  → 回傳 規格/顏色/儲區/盤點員 清單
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
const ID_COL = HEADERS.indexOf('提交ID') + 1; // 12

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'options') return json_({ ok: true, options: getOptions_() });
  return json_({ ok: false, error: 'unknown action' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    return json_(saveRecords_(payload));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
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
  const values = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues();
  return [...new Set(values.map(r => String(r[0]).trim()).filter(Boolean))];
}

function saveRecords_(payload) {
  if (!payload || !payload.id || !payload.main || !Array.isArray(payload.details) || payload.details.length === 0) {
    throw new Error('資料格式錯誤 / Dữ liệu không hợp lệ');
  }
  if (payload.details.length > 200) throw new Error('單次項目過多 / Quá nhiều mục');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getRecordSheet_();

    // 上次其實寫成功了、只是手機沒收到回應 → 直接回成功，不重複寫
    if (isDuplicate_(sh, payload.id)) return { ok: true, duplicate: true };

    const countedAt = payload.createdAt ? new Date(payload.createdAt) : new Date();
    const uploadedAt = new Date();

    const rows = payload.details.map(d => {
      const pcs = toInt_(d.pcsPerPallet);
      const pallet = toInt_(d.palletQty);
      const rem = toInt_(d.remQty);
      return [
        String(d.spec || ''), String(d.color || ''),
        String(payload.main.area || ''), String(payload.main.staff || ''),
        pcs, pallet, rem, pcs * pallet + rem,
        String(d.note || ''),
        countedAt, uploadedAt, String(payload.id)
      ];
    });

    sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    SpreadsheetApp.flush();
    return { ok: true, rows: rows.length };
  } finally {
    lock.releaseLock();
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

function toInt_(v) {
  const n = parseInt(v, 10);
  return isNaN(n) || n < 0 ? 0 : n;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
