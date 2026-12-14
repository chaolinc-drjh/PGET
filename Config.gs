/**
 * 補助款請購與核銷管理系統 - 系統設定檔
 *
 * 【首次部署設定步驟】
 * 1. 建立一個 Google 試算表，將網址列 `/d/` 與 `/edit` 之間的字串填入 `SPREADSHEET_ID`。
 * 2. 建立三個 Google 文件範本（支出憑證黏存單、支出明細表、收支結報表），分別填入對應的 `TEMPLATE_*_ID`。
 * 3. 在 Google 雲端硬碟建立一個輸出歸檔資料夾，將資料夾 ID 填入 `OUTPUT_FOLDER_ID`。
 * 4. 在 GAS 編輯器執行一次 `initSheetsIfNotExist()`，系統將自動建立並驗證三張工作表與標題列。
 */
const CONFIG = {
  // 資料儲存 Google 試算表 ID（留空時若為容器綁定腳本將自動使用 SpreadsheetApp.getActiveSpreadsheet()）
  SPREADSHEET_ID: '',

  // Google 文件合併列印範本 ID
  TEMPLATE_VOUCHER_ID: '1eMtSdlBM-9Zf0QQFZt9-OSR1E86FXLixbIh8_4kKjik',   // 文件 1：支出憑證黏存單
  TEMPLATE_DETAIL_ID: '1HwBx9Cz85WieEVVbpq4w8DCQk-VhofFFxLhV0ZO1W5Q',    // 文件 2：支出明細表
  TEMPLATE_STATEMENT_ID: '1RwXHLDSATFRnYJs_K2kqvLAauG4gcKwW_i8YWYOsAHw', // 文件 3：收支結報表

  // 合併列印輸出歸檔資料夾 ID（系統會在此資料夾下自動建立年度子資料夾）
  OUTPUT_FOLDER_ID: '1fR0pFWdv5nHaic6kBAwK96cUr-PobcFS',

  // Web App 瀏覽器分頁圖示（Favicon）Google Drive 檔案 ID
  FAVICON_FILE_ID: '1H5RX_kM3U9JlYKxPZ7RimlaEeJXovS59',

  // 單筆請購單與單頁報表明細列上限
  MAX_ITEMS_PER_PAGE: 7,

  // 財產/非消耗品登記單價標準門檻（超過此單價者需財產登記，未超過則黏存單財產欄畫對角線）
  PROPERTY_THRESHOLD: 3000,

  // 工作表名稱常數
  SHEETS: {
    BUDGET: '年度補助經費',
    REQUISITION: '請購單主檔',
    ITEM: '採購明細',
    ACCOUNT_SUBJECTS: '會計科目'
  },

  ACCOUNT_SUBJECT_COLUMN: '會計科目',

  // 各工作表標準標題列定義（順序不可任意更動）
  HEADERS: {
    BUDGET: ['專案索引', '年度', '年度制別', '補助經費', '計畫簡稱', '核定函日期文號', '校長', '工作計畫', '建立者', '共編者', '可觀看名單', '待轉移對象', '專案狀態'],
    REQUISITION: ['請購單編號', '專案索引', '請購日期', '單據建立者', '工作計畫', '計劃名稱', '用途摘要', '代墊與否', '狀態'],
    ITEM: ['請購單編號', '名稱', '物品規格', '單位', '數量', '估價', '詢價結果', '備註', '註解', '圖檔連結']
  }
};

/**
 * 取得系統主試算表實例（內部共用輔助函式）
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getSpreadsheet_() {
  const id = (CONFIG.SPREADSHEET_ID || '').trim();
  if (!id || id.indexOf('請填入') === 0) {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      return active;
    }
    throw new Error('尚未設定 CONFIG.SPREADSHEET_ID，請先至 Config.gs 填入正確的 Google 試算表 ID。');
  }
  try {
    return SpreadsheetApp.openById(id);
  } catch (err) {
    throw new Error('無法開啟試算表（ID: ' + id + '），請確認 ID 是否正確且具備存取權限。原始錯誤：' + err.message);
  }
}

/**
 * 檢查設定值是否已填入（非預設佔位文字）
 * @param {string} value
 * @param {string} label
 */
function assertConfiguredId_(value, label) {
  const trimmed = (value || '').trim();
  if (!trimmed || trimmed.indexOf('請填入') === 0) {
    throw new Error('尚未設定 ' + label + '，請先至 Config.gs 填入對應的 Google 檔案或資料夾 ID。');
  }
  return trimmed;
}

/**
 * 初始化並驗證三張工作表與標題列
 * 若工作表不存在則自動建立；若標題列為空則寫入標準標題列；若已存在則驗證欄位是否完整。
 * @returns {{ initialized: string[], verified: string[] }}
 */
function initSheetsIfNotExist() {
  const ss = getSpreadsheet_();
  const sheetSpecs = [
    { name: CONFIG.SHEETS.BUDGET, headers: CONFIG.HEADERS.BUDGET },
    { name: CONFIG.SHEETS.REQUISITION, headers: CONFIG.HEADERS.REQUISITION },
    { name: CONFIG.SHEETS.ITEM, headers: CONFIG.HEADERS.ITEM }
  ];

  const initialized = [];
  const verified = [];

  sheetSpecs.forEach(function (spec) {
    let sheet = ss.getSheetByName(spec.name);
    if (!sheet) {
      sheet = ss.insertSheet(spec.name);
      sheet.getRange(1, 1, 1, spec.headers.length).setValues([spec.headers]);
      formatHeaderRow_(sheet, spec.headers.length);
      initialized.push(spec.name);
      return;
    }

    const lastCol = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    if (lastRow === 0 || lastCol === 0) {
      sheet.getRange(1, 1, 1, spec.headers.length).setValues([spec.headers]);
      formatHeaderRow_(sheet, spec.headers.length);
      initialized.push(spec.name);
      return;
    }

    let existingHeaders = sheet.getRange(1, 1, 1, Math.max(lastCol, spec.headers.length))
      .getValues()[0]
      .map(function (h) { return String(h).trim(); });

    // 舊版「年度補助經費」自動遷移：補齊「專案索引」與「計畫簡稱」欄位
    if (spec.name === CONFIG.SHEETS.BUDGET && existingHeaders[0] !== '專案索引') {
      migrateLegacyBudgetSheet_(sheet);
      existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), spec.headers.length))
        .getValues()[0]
        .map(function (h) { return String(h).trim(); });
    }

    // 舊版「年度補助經費」自動遷移：於第 6 欄（工作計畫前）插入「核定函日期文號」
    if (spec.name === CONFIG.SHEETS.BUDGET && existingHeaders[5] === '工作計畫') {
      sheet.insertColumnBefore(6);
      sheet.getRange(1, 6).setValue('核定函日期文號');
      formatHeaderRow_(sheet, Math.max(sheet.getLastColumn(), spec.headers.length));
      existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), spec.headers.length))
        .getValues()[0]
        .map(function (h) { return String(h).trim(); });
    }

    // 舊版「年度補助經費」自動遷移：於第 7 欄（工作計畫前）插入「校長」
    if (spec.name === CONFIG.SHEETS.BUDGET && existingHeaders[6] === '工作計畫') {
      sheet.insertColumnBefore(7);
      sheet.getRange(1, 7).setValue('校長');
      formatHeaderRow_(sheet, Math.max(sheet.getLastColumn(), spec.headers.length));
      existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), spec.headers.length))
        .getValues()[0]
        .map(function (h) { return String(h).trim(); });
    }

    // 舊版「年度補助經費」自動遷移：於「建立者」後方插入「共編者」
    if (spec.name === CONFIG.SHEETS.BUDGET && existingHeaders.indexOf('共編者') === -1) {
      const creatorIdx = existingHeaders.indexOf('建立者');
      if (creatorIdx !== -1) {
        sheet.insertColumnAfter(creatorIdx + 1);
        sheet.getRange(1, creatorIdx + 2).setValue('共編者');
        formatHeaderRow_(sheet, Math.max(sheet.getLastColumn(), spec.headers.length));
        existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), spec.headers.length))
          .getValues()[0]
          .map(function (h) { return String(h).trim(); });
      }
    }

    // 舊版「請購單主檔」自動遷移：第 2 欄「所屬年度」更名為「專案索引」並對應預設專案
    if (spec.name === CONFIG.SHEETS.REQUISITION && existingHeaders[1] === '所屬年度') {
      sheet.getRange(1, 2).setValue('專案索引');
      existingHeaders[1] = '專案索引';
      migrateLegacyRequisitionProjectIds_(ss, sheet);
    }

    // 舊版「請購單主檔」自動遷移：於「請購日期」後方插入「單據建立者」
    if (spec.name === CONFIG.SHEETS.REQUISITION && existingHeaders.indexOf('單據建立者') === -1) {
      const dateIdx = existingHeaders.indexOf('請購日期');
      if (dateIdx !== -1) {
        sheet.insertColumnAfter(dateIdx + 1);
        sheet.getRange(1, dateIdx + 2).setValue('單據建立者');
        formatHeaderRow_(sheet, Math.max(sheet.getLastColumn(), spec.headers.length));
        existingHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), spec.headers.length))
          .getValues()[0]
          .map(function (h) { return String(h).trim(); });
      }
    }

    // 向下相容：若既有工作表尾端缺少新增欄位（如「狀態」、「註解」），或舊標題「用途別」需升級為「計劃名稱」，自動更新標題列
    let updatedTrailing = false;
    spec.headers.forEach(function (expected, idx) {
      if (!existingHeaders[idx] || (spec.name === CONFIG.SHEETS.REQUISITION && expected === '計劃名稱' && existingHeaders[idx] === '用途別')) {
        sheet.getRange(1, idx + 1).setValue(expected);
        existingHeaders[idx] = expected;
        updatedTrailing = true;
      }
    });
    if (updatedTrailing) {
      formatHeaderRow_(sheet, spec.headers.length);
    }

    const missing = spec.headers.filter(function (expected, idx) {
      return existingHeaders[idx] !== expected;
    });

    if (missing.length > 0) {
      throw new Error(
        '工作表「' + spec.name + '」標題列與規格不符。預期：[' +
        spec.headers.join(', ') + ']，實際：[' + existingHeaders.slice(0, spec.headers.length).join(', ') + ']'
      );
    }
    verified.push(spec.name);
  });

  return { initialized: initialized, verified: verified };
}

/**
 * 舊版「年度補助經費」工作表結構遷移輔助
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function migrateLegacyBudgetSheet_(sheet) {
  sheet.insertColumnBefore(1);
  sheet.getRange(1, 1).setValue('專案索引');

  let headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 6)).getValues()[0]
    .map(function (h) { return String(h).trim(); });

  if (headers[2] === '補助經費') {
    sheet.insertColumnBefore(3);
    sheet.getRange(1, 3).setValue('年度制別');
    if (sheet.getLastRow() > 1) {
      const nRows = sheet.getLastRow() - 1;
      const defaultTypes = Array.from({ length: nRows }, function () { return ['學年度']; });
      sheet.getRange(2, 3, nRows, 1).setValues(defaultTypes);
    }
    headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 6)).getValues()[0]
      .map(function (h) { return String(h).trim(); });
  }

  if (headers[4] !== '計畫簡稱') {
    sheet.insertColumnBefore(5);
    sheet.getRange(1, 5).setValue('計畫簡稱');
  }

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    const seqByYear = {};
    for (let i = 0; i < rows.length; i++) {
      const yr = String(rows[i][1] || '').trim() || '115';
      if (!String(rows[i][0] || '').trim()) {
        seqByYear[yr] = (seqByYear[yr] || 0) + 1;
        const seqStr = String(seqByYear[yr]).padStart(2, '0');
        rows[i][0] = 'PRJ-' + yr + '-' + seqStr;
      }
      if (!String(rows[i][4] || '').trim()) {
        const plan = String(rows[i][5] || '').trim();
        rows[i][4] = plan ? plan.substring(0, 12) : (yr + '補助計畫');
      }
    }
    sheet.getRange(2, 1, lastRow - 1, 6).setValues(rows);
  }
  formatHeaderRow_(sheet, 6);
}

/**
 * 將舊版請購單第 2 欄的純年度字串對應為該年度第一個專案索引
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {GoogleAppsScript.Spreadsheet.Sheet} reqSheet
 */
function migrateLegacyRequisitionProjectIds_(ss, reqSheet) {
  const budgetSheet = ss.getSheetByName(CONFIG.SHEETS.BUDGET);
  if (!budgetSheet || budgetSheet.getLastRow() <= 1 || reqSheet.getLastRow() <= 1) {
    return;
  }
  const yearToProjectId = {};
  const budgetRows = budgetSheet.getRange(2, 1, budgetSheet.getLastRow() - 1, 2).getValues();
  budgetRows.forEach(function (r) {
    const pid = String(r[0] || '').trim();
    const yr = String(r[1] || '').trim();
    if (pid && yr && !yearToProjectId[yr]) {
      yearToProjectId[yr] = pid;
    }
  });

  const reqRows = reqSheet.getRange(2, 2, reqSheet.getLastRow() - 1, 1).getValues();
  let changed = false;
  for (let i = 0; i < reqRows.length; i++) {
    const val = String(reqRows[i][0] || '').trim();
    if (val && val.indexOf('PRJ-') !== 0 && yearToProjectId[val]) {
      reqRows[i][0] = yearToProjectId[val];
      changed = true;
    }
  }
  if (changed) {
    reqSheet.getRange(2, 2, reqRows.length, 1).setValues(reqRows);
  }
}

/**
 * 套用標題列基本格式（內部輔助）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} colCount
 */
function formatHeaderRow_(sheet, colCount) {
  sheet.setFrozenRows(1);
  const range = sheet.getRange(1, 1, 1, colCount);
  range.setFontWeight('bold');
  range.setBackground('#f1f5f9');
}
