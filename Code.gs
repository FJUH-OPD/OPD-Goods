/**
 * 輔大醫院門診請貨系統 — 對接既有試算表
 * 「FJUH OPD貨物申請單(ver.2) (回覆)」
 * https://docs.google.com/spreadsheets/d/1U8HVc-BLsns6FPSrnf1Ry2g_b4V6bdkOnXSjSaJvQ4c/
 * ------------------------------------------------------------
 * 這份程式碼會直接讀寫你現有的「表單回覆 1」工作表，
 * 完全保留原本 Google 表單寫入的 A–I 欄位與現有資料，
 * 只在右側新增 J–P 欄位供本系統記錄追蹤碼、處理狀態與歷程，
 * 不會覆蓋或搬動任何既有欄位/資料。
 *
 * 欄位對應：
 *   A 時間戳記            （表單既有，本系統新增申請時也會寫入）
 *   B 申請人姓名          （表單既有）
 *   C 申請日期            （表單既有）
 *   D 科別                （表單既有）
 *   E 送至＿＿診間/科別    （表單既有）
 *   F 貨名(含尺寸/內容物)/數量（表單既有，維持原本「一大段文字」格式）
 *   G 備註                （表單既有，維持原本人工填寫方式，本系統不覆寫）
 *   H 申請人點收          （表單既有欄位；本系統「確認已收到貨物」會寫入時間戳記到此欄）
 *   I 已領取              （表單既有欄位，維持人工管理，本系統不寫入）
 *   J 追蹤碼              （新增，本系統自動產生；既有舊資料首次讀取時會自動補上）
 *   K 狀態                （新增：received/processing/shipped/completed）
 *   L 取消                （新增：TRUE/FALSE）
 *   M 回報問題            （新增：TRUE/FALSE，申請人回報「尚未收到」）
 *   N 回報說明            （新增）
 *   O 回報時間            （新增）
 *   P 狀態歷程(JSON)      （新增）
 *
 * 部署方式：
 * 1. 打開這份試算表 → 「擴充功能」→「Apps Script」
 * 2. 清空編輯器內容，整份貼上這個檔案
 * 3. 「部署」→「新增部署作業」→ 類型「網頁應用程式」
 *    執行身分「我」、存取權限「所有人」→ 部署（第一次會要求授權，同意即可）
 * 4. 複製產生的網址，貼到 App 的 index.html 裡的 SCRIPT_URL
 * 5. 之後修改程式碼記得「管理部署作業」→ 編輯 → 更新版本
 */

const SPREADSHEET_ID = '1U8HVc-BLsns6FPSrnf1Ry2g_b4V6bdkOnXSjSaJvQ4c';
const SHEET_GID = 2074311459; // 「表單回覆 1」分頁
const SHEET_NAME_FALLBACK = '表單回覆 1';

// 1-indexed 欄位對照
const COL = {
  timestamp: 1, applicant: 2, applyDate: 3, dept: 4, deliver: 5,
  itemsText: 6, note: 7, applicantSign: 8, received: 9,
  trackId: 10, status: 11, cancelled: 12,
  issueFlag: 13, issueNote: 14, issueAt: 15, history: 16
};
const LAST_COL = 16;

function doGet(e) {
  try {
    const action = e.parameter.action;
    if (action === 'list') {
      return jsonOutput({ ok: true, data: getAllRequests() });
    }
    return jsonOutput({ ok: false, error: 'unknown action: ' + action });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}

// ⚠️ 請務必修改成你自己的管理員帳號密碼，不要使用預設值
const ADMIN_USERNAME = 'admin';
const ADMIN_PASSWORD = 'changeme123';

function checkAuth(auth) {
  return !!auth && auth.username === ADMIN_USERNAME && auth.password === ADMIN_PASSWORD;
}

// 一般申請人可自行更新的欄位（送出「確認已收到貨物」／「回報尚未收到」／「已領取」時使用，不需要管理員登入）
const SELF_SERVICE_FIELDS = ['confirmedByApplicant', 'confirmedAt', 'issueFlag', 'issueNote', 'issueAt', 'received'];

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'login') {
      return jsonOutput({ ok: checkAuth(body) });
    }
    if (action === 'create') {
      createRequest(body.data);
      return jsonOutput({ ok: true });
    }
    if (action === 'selfUpdate') {
      // 申請人自行簽收／回報問題，僅允許更新白名單內的欄位，不需要管理員登入
      const patch = {};
      Object.keys(body.patch || {}).forEach(function (k) {
        if (SELF_SERVICE_FIELDS.indexOf(k) > -1) patch[k] = body.patch[k];
      });
      updateRequest(body.id, patch);
      return jsonOutput({ ok: true });
    }
    if (action === 'update') {
      if (!checkAuth(body.auth)) return jsonOutput({ ok: false, error: 'unauthorized' });
      updateRequest(body.id, body.patch);
      return jsonOutput({ ok: true });
    }
    if (action === 'delete') {
      if (!checkAuth(body.auth)) return jsonOutput({ ok: false, error: 'unauthorized' });
      deleteRequest(body.id);
      return jsonOutput({ ok: true });
    }
    return jsonOutput({ ok: false, error: 'unknown action: ' + action });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheets().filter(function (s) { return s.getSheetId() === SHEET_GID; })[0];
  if (!sheet) sheet = ss.getSheetByName(SHEET_NAME_FALLBACK);
  if (!sheet) throw new Error('找不到「表單回覆 1」工作表，請確認試算表是否正確');
  ensureHeaders(sheet);
  return sheet;
}

function ensureHeaders(sheet) {
  const headerRow = sheet.getRange(1, 1, 1, LAST_COL).getValues()[0];
  const NEW_HEADERS = { 10: '追蹤碼', 11: '狀態', 12: '取消', 13: '回報問題', 14: '回報說明', 15: '回報時間', 16: '狀態歷程' };
  Object.keys(NEW_HEADERS).forEach(function (colStr) {
    const col = Number(colStr);
    if (!headerRow[col - 1]) {
      sheet.getRange(1, col).setValue(NEW_HEADERS[col]);
    }
  });
}

function getAllRequests() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const range = sheet.getRange(2, 1, lastRow - 1, LAST_COL);
  const values = range.getValues();

  const results = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[COL.applicant - 1] && !row[COL.itemsText - 1]) continue; // 跳過空白列
    if (!row[COL.trackId - 1]) {
      row[COL.trackId - 1] = generateTrackId();
      sheet.getRange(2 + i, COL.trackId).setValue(row[COL.trackId - 1]);
    }
    results.push(rowToObject(row));
  }
  return results;
}

function generateTrackId() {
  const now = new Date();
  const ds = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd');
  const rand = Math.random().toString(36).slice(2, 6).toUpperCase();
  return 'OPD-' + ds + '-' + rand;
}

function fmtDateCell(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return v || '';
}
function fmtTimeCell(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
  }
  return v || '';
}

function rowToObject(row) {
  const confirmedAtRaw = row[COL.applicantSign - 1];
  return {
    id: row[COL.trackId - 1],
    applicant: row[COL.applicant - 1] || '',
    applyDate: fmtDateCell(row[COL.applyDate - 1]),
    dept: row[COL.dept - 1] || '',
    deliver: row[COL.deliver - 1] || '',
    itemsText: row[COL.itemsText - 1] || '',
    note: row[COL.note - 1] || '',
    received: row[COL.received - 1] || '',
    status: row[COL.status - 1] || 'received',
    cancelled: row[COL.cancelled - 1] === true || row[COL.cancelled - 1] === 'TRUE',
    confirmedByApplicant: !!confirmedAtRaw,
    confirmedAt: fmtTimeCell(confirmedAtRaw),
    issueFlag: row[COL.issueFlag - 1] === true || row[COL.issueFlag - 1] === 'TRUE',
    issueNote: row[COL.issueNote - 1] || '',
    issueAt: fmtTimeCell(row[COL.issueAt - 1]),
    createdAt: fmtTimeCell(row[COL.timestamp - 1]),
    history: safeParse(row[COL.history - 1], [])
  };
}

function safeParse(str, fallback) {
  try { return str ? JSON.parse(str) : fallback; } catch (e) { return fallback; }
}

function createRequest(data) {
  const sheet = getSheet();
  const trackId = generateTrackId();
  const now = new Date();
  const row = [];
  row[COL.timestamp - 1] = now;
  row[COL.applicant - 1] = data.applicant || '';
  row[COL.applyDate - 1] = data.applyDate || '';
  row[COL.dept - 1] = data.dept || '';
  row[COL.deliver - 1] = data.deliver || '';
  row[COL.itemsText - 1] = data.itemsText || '';
  row[COL.note - 1] = data.note || '';
  row[COL.applicantSign - 1] = '';
  row[COL.received - 1] = '';
  row[COL.trackId - 1] = trackId;
  row[COL.status - 1] = 'received';
  row[COL.cancelled - 1] = false;
  row[COL.issueFlag - 1] = false;
  row[COL.issueNote - 1] = '';
  row[COL.issueAt - 1] = '';
  row[COL.history - 1] = JSON.stringify(data.history || [{ status: 'received', at: now.toISOString() }]);
  sheet.appendRow(row);
  return trackId;
}

function findRowIndexById(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, COL.trackId, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function updateRequest(id, patch) {
  const sheet = getSheet();
  const rowIdx = findRowIndexById(sheet, id);
  if (rowIdx === -1) throw new Error('Request not found: ' + id);

  Object.keys(patch).forEach(function (key) {
    const value = patch[key];
    if (key === 'confirmedByApplicant') {
      // 寫入「申請人點收」欄位（H），內容為確認時間戳記；取消確認則清空
      if (value) {
        sheet.getRange(rowIdx, COL.applicantSign).setValue(patch.confirmedAt || new Date().toISOString());
      } else {
        sheet.getRange(rowIdx, COL.applicantSign).setValue('');
      }
      return;
    }
    if (key === 'confirmedAt') return; // 已隨 confirmedByApplicant 一併處理
    if (key === 'history') {
      sheet.getRange(rowIdx, COL.history).setValue(JSON.stringify(value));
      return;
    }
    const colMap = {
      status: COL.status, cancelled: COL.cancelled,
      issueFlag: COL.issueFlag, issueNote: COL.issueNote, issueAt: COL.issueAt,
      received: COL.received
    };
    const colIdx = colMap[key];
    if (colIdx) sheet.getRange(rowIdx, colIdx).setValue(value);
  });
}

function deleteRequest(id) {
  const sheet = getSheet();
  const rowIdx = findRowIndexById(sheet, id);
  if (rowIdx > -1) sheet.deleteRow(rowIdx);
}

/**
 * 一次性批次工具：依現有「備註」「已領取」欄位內容，
 * 為尚未設定狀態的舊資料填入合理的預設狀態。
 * 規則（僅套用在「狀態」欄目前是空白的列，不會覆蓋已設定過的資料）：
 *   - 「已領取」欄有內容 → completed（已送達）
 *   - 「備註」欄有內容（代表已經出單/出貨） → shipped（配送中）
 *   - 兩者皆空 → received（已受理，維持預設）
 *
 * 使用方式：在 Apps Script 編輯器上方函式下拉選單選擇
 * 「backfillLegacyStatus」，點「執行」，執行一次即可。
 * 建議先在試算表另存一份備份再執行。
 * 執行完畢後，可以到 App 後台管理逐筆檢查、視需要再手動調整。
 */
function backfillLegacyStatus() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('沒有資料列'); return; }
  const range = sheet.getRange(2, 1, lastRow - 1, LAST_COL);
  const values = range.getValues();
  let updated = 0;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const hasContent = row[COL.applicant - 1] || row[COL.itemsText - 1];
    if (!hasContent) continue;

    const currentStatus = row[COL.status - 1];
    if (currentStatus) continue; // 已經有狀態就不動它

    const note = String(row[COL.note - 1] || '').trim();
    const received = String(row[COL.received - 1] || '').trim();

    let newStatus = 'received';
    if (note) newStatus = 'shipped';
    if (received) newStatus = 'completed';

    sheet.getRange(2 + i, COL.status).setValue(newStatus);
    updated++;
  }
  Logger.log('已補上 ' + updated + ' 筆舊資料的狀態。');
}
