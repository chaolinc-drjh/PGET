/**
 * 補助款請購與核銷管理系統 - 試算表資料層與預算計算引擎
 */

/**
 * 取得指定工作表；若不存在則自動初始化工作表結構
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getSheetOrInit_(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    initSheetsIfNotExist();
    sheet = ss.getSheetByName(sheetName);
  }
  if (!sheet) {
    throw new Error('找不到工作表：' + sheetName);
  }
  return sheet;
}

/**
 * 安全轉換為數值（支援千分位字串，空值或非數字回傳 0）
 * @param {*} val
 * @returns {number}
 */
function toNumber_(val) {
  if (typeof val === 'number') {
    return isNaN(val) ? 0 : val;
  }
  if (val === null || val === undefined || val === '') {
    return 0;
  }
  const cleaned = String(val).replace(/,/g, '').trim();
  if (!cleaned) {
    return 0;
  }
  const num = Number(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * 格式化日期為 yyyy-MM-dd
 * @param {*} val
 * @returns {string}
 */
function formatDateStr_(val) {
  if (!val) {
    return '';
  }
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
    return str;
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  return str;
}

/**
 * 正規化年度制別（僅允許「學年度」或「會計年度」，預設「學年度」）
 * @param {string} val
 * @returns {'學年度'|'會計年度'}
 */
function normalizeFiscalType_(val) {
  return String(val || '').trim() === '會計年度' ? '會計年度' : '學年度';
}

/**
 * 依年度與制別計算執行起訖區間
 * - 學年度：民國 N 年 8 月 1 日 ~ N+1 年 7 月 31 日
 * - 會計年度：民國 N 年 1 月 1 日 ~ N 年 12 月 31 日
 * @param {string|number} year
 * @param {string} fiscalType
 */
function getFiscalPeriodInfo_(year, fiscalType) {
  const type = normalizeFiscalType_(fiscalType);
  const n = parseInt(String(year || '').trim(), 10);
  if (isNaN(n)) {
    return { periodLabel: type, startDate: '', endDate: '' };
  }
  if (type === '會計年度') {
    const adYear = n + 1911;
    return {
      periodLabel: '會計年度：' + n + '年1月1日 ~ ' + n + '年12月31日',
      startDate: adYear + '-01-01',
      endDate: adYear + '-12-31'
    };
  }
  const startAd = n + 1911;
  const endAd = n + 1 + 1911;
  return {
    periodLabel: '學年度：' + n + '年8月1日 ~ ' + (n + 1) + '年7月31日',
    startDate: startAd + '-08-01',
    endDate: endAd + '-07-31'
  };
}

/**
 * 產生指定年度的下一個唯一專案索引（例如 PRJ-115-01）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} budgetSheet
 * @param {string} year
 * @returns {string}
 */
function generateNextProjectId_(budgetSheet, year) {
  const prefix = 'PRJ-' + year + '-';
  let maxSeq = 0;
  const lastRow = budgetSheet.getLastRow();

  if (lastRow > 1) {
    const ids = budgetSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    ids.forEach(function (row) {
      const id = String(row[0] || '').trim();
      if (id.indexOf(prefix) === 0) {
        const seqPart = parseInt(id.substring(prefix.length), 10);
        if (!isNaN(seqPart) && seqPart > maxSeq) {
          maxSeq = seqPart;
        }
      }
    });
  }

  const nextSeq = String(maxSeq + 1);
  const padded = nextSeq.length >= 2 ? nextSeq : ('00' + nextSeq).slice(-2);
  return prefix + padded;
}

/**
 * 取得當前登入使用者的機關帳號 ID（@ 之前字串，小寫、不含網域）
 * @returns {string}
 */
function getCurrentUserId() {
  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
  return email ? email.split('@')[0].trim().toLowerCase() : '';
}

/**
 * 解析可觀看名單字串（支援半形逗號 `,` 與全形逗號 `，`、自動去除 @網域 與重複）
 * @param {string} rawStr
 * @returns {string[]}
 */
function parseViewerList(rawStr) {
  if (rawStr === null || rawStr === undefined) {
    return [];
  }
  const seen = {};
  const result = [];
  String(rawStr)
    .split(/[,，]/)
    .forEach(function (part) {
      let token = part.trim();
      if (!token) return;
      if (token.indexOf('@') !== -1) {
        token = token.split('@')[0].trim();
      }
      token = token.toLowerCase();
      if (token && !seen[token]) {
        seen[token] = true;
        result.push(token);
      }
    });
  return result;
}

function formatViewerList_(rawStr) {
  return parseViewerList(rawStr).join(', ');
}

function normalizeCreatorId_(rawCreator) {
  let c = String(rawCreator || '').trim();
  if (c.indexOf('@') !== -1) {
    c = c.split('@')[0].trim();
  }
  return c.toLowerCase();
}

function resolveProjectUserRole_(creatorRaw, coEditorList, viewerList, currentUserId) {
  const creator = normalizeCreatorId_(creatorRaw);
  if (!creator) {
    // 舊資料相容：建立者為空時暫視為 owner 以便原使用者進入認領與補填授權名單
    return 'owner';
  }
  if (currentUserId && creator === currentUserId) {
    return 'owner';
  }
  if (currentUserId && Array.isArray(coEditorList) && coEditorList.indexOf(currentUserId) !== -1) {
    return 'editor';
  }
  if (currentUserId && Array.isArray(viewerList) && viewerList.indexOf(currentUserId) !== -1) {
    return 'viewer';
  }
  return '';
}

function normalizeProjectStatus_(val) {
  return String(val || '').trim() === '已結案' ? '已結案' : '開啟';
}

function ensureBudgetPermissionHeaders_(budgetSheet) {
  if (!budgetSheet || budgetSheet.getLastRow() === 0) return;
  let lastCol = budgetSheet.getLastColumn();
  if (lastCol >= 6) {
    const h6 = String(budgetSheet.getRange(1, 6).getValue() || '').trim();
    if (h6 === '工作計畫') {
      budgetSheet.insertColumnBefore(6);
      budgetSheet.getRange(1, 6).setValue('核定函日期文號');
      lastCol = budgetSheet.getLastColumn();
      formatHeaderRow_(budgetSheet, Math.max(lastCol, 13));
    }
  }
  if (lastCol >= 7) {
    const h7 = String(budgetSheet.getRange(1, 7).getValue() || '').trim();
    if (h7 === '工作計畫') {
      budgetSheet.insertColumnBefore(7);
      budgetSheet.getRange(1, 7).setValue('校長');
      lastCol = budgetSheet.getLastColumn();
      formatHeaderRow_(budgetSheet, Math.max(lastCol, 13));
    }
  }
  const headersNow = budgetSheet.getRange(1, 1, 1, Math.max(lastCol, 13)).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });
  if (headersNow.indexOf('共編者') === -1) {
    const creatorIdx = headersNow.indexOf('建立者');
    if (creatorIdx !== -1) {
      budgetSheet.insertColumnAfter(creatorIdx + 1);
      budgetSheet.getRange(1, creatorIdx + 2).setValue('共編者');
      lastCol = budgetSheet.getLastColumn();
      formatHeaderRow_(budgetSheet, Math.max(lastCol, 13));
    }
  }
  if (lastCol < 13) {
    const h6 = lastCol >= 6 ? String(budgetSheet.getRange(1, 6).getValue() || '').trim() : '';
    const h7 = lastCol >= 7 ? String(budgetSheet.getRange(1, 7).getValue() || '').trim() : '';
    const h9 = lastCol >= 9 ? String(budgetSheet.getRange(1, 9).getValue() || '').trim() : '';
    const h10 = lastCol >= 10 ? String(budgetSheet.getRange(1, 10).getValue() || '').trim() : '';
    const h11 = lastCol >= 11 ? String(budgetSheet.getRange(1, 11).getValue() || '').trim() : '';
    const h12 = lastCol >= 12 ? String(budgetSheet.getRange(1, 12).getValue() || '').trim() : '';
    const h13 = lastCol >= 13 ? String(budgetSheet.getRange(1, 13).getValue() || '').trim() : '';
    if (!h6) budgetSheet.getRange(1, 6).setValue('核定函日期文號');
    if (!h7) budgetSheet.getRange(1, 7).setValue('校長');
    if (!h9) budgetSheet.getRange(1, 9).setValue('建立者');
    if (!h10) budgetSheet.getRange(1, 10).setValue('共編者');
    if (!h11) budgetSheet.getRange(1, 11).setValue('可觀看名單');
    if (!h12) budgetSheet.getRange(1, 12).setValue('待轉移對象');
    if (!h13) budgetSheet.getRange(1, 13).setValue('專案狀態');
    formatHeaderRow_(budgetSheet, 13);
  }
}

function ensureRequisitionCreatorHeader_(reqSheet) {
  if (!reqSheet || reqSheet.getLastRow() === 0) return;
  const lastCol = Math.max(reqSheet.getLastColumn(), 9);
  const headers = reqSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });
  if (headers.indexOf('單據建立者') === -1) {
    const dateIdx = headers.indexOf('請購日期');
    if (dateIdx !== -1) {
      reqSheet.insertColumnAfter(dateIdx + 1);
      reqSheet.getRange(1, dateIdx + 2).setValue('單據建立者');
      formatHeaderRow_(reqSheet, Math.max(reqSheet.getLastColumn(), 9));
    }
  }
}

/**
 * 取得「年度補助經費」工作表中最後一筆非空的「校長」姓名
 * @returns {string}
 */
function getDefaultPrincipal_() {
  const ss = getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  ensureBudgetPermissionHeaders_(budgetSheet);
  const lastRow = budgetSheet.getLastRow();
  if (lastRow <= 1) return '';
  const values = budgetSheet.getRange(2, 7, lastRow - 1, 1).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    const p = String(values[i][0] || '').trim();
    if (p) return p;
  }
  return '';
}

/**
 * 驗證當前使用者是否為指定專案的建立者（擁有者），並檢查專案是否已結案鎖定
 * @param {string} projectId
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ssOpt]
 * @param {boolean} [allowClosed=false]
 */
function assertProjectOwner(projectId, ssOpt, allowClosed) {
  const pid = String(projectId || '').trim();
  if (!pid) {
    throw new Error('缺少專案索引（projectId）。');
  }
  const ss = ssOpt || getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  const projectConfig = getProjectConfig_(budgetSheet, pid);
  if (!projectConfig.year) {
    throw new Error('找不到指定的補助專案：' + pid);
  }
  if (projectConfig.userRole !== 'owner') {
    throw new Error('權限不足：您僅具備此專案的檢視與報表匯出權限');
  }
  if (!allowClosed && projectConfig.projectStatus === '已結案') {
    throw new Error('此專案已結案鎖定，無法異動資料；如需修改請先將專案狀態切換為「開啟」。');
  }
  return projectConfig;
}

/**
 * 驗證當前使用者是否具備指定專案的存取權限（建立者或可觀看名單）
 * @param {string} projectId
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ssOpt]
 */
function assertProjectAccess_(projectId, ssOpt) {
  const pid = String(projectId || '').trim();
  if (!pid) {
    throw new Error('缺少專案索引（projectId）。');
  }
  const ss = ssOpt || getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  const projectConfig = getProjectConfig_(budgetSheet, pid);
  if (!projectConfig.year) {
    throw new Error('找不到指定的補助專案：' + pid);
  }
  if (projectConfig.userRole !== 'owner' && projectConfig.userRole !== 'editor' && projectConfig.userRole !== 'viewer') {
    throw new Error('權限不足：您不具備此專案的存取權限');
  }
  return projectConfig;
}

/**
 * 驗證當前使用者是否具備指定專案的「建立者」或「共編者」權限，且專案未結案
 * @param {string} projectId
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ssOpt]
 */
function assertProjectEditorOrOwner_(projectId, ssOpt) {
  const pid = String(projectId || '').trim();
  if (!pid) {
    throw new Error('缺少專案索引（projectId）。');
  }
  const ss = ssOpt || getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  const projectConfig = getProjectConfig_(budgetSheet, pid);
  if (!projectConfig.year) {
    throw new Error('找不到指定的補助專案：' + pid);
  }
  if (projectConfig.userRole !== 'owner' && projectConfig.userRole !== 'editor') {
    throw new Error('權限不足：您僅具備此專案的檢視與報表匯出權限');
  }
  if (projectConfig.projectStatus === '已結案') {
    throw new Error('此專案已結案鎖定，無法異動資料；如需修改請先將專案狀態切換為「開啟」。');
  }
  return projectConfig;
}

/**
 * 單據層級權限守衛：驗證專案未結案，且使用者為專案建立者或該請購單建立者（共編者）
 * @param {string} projectId
 * @param {string} requisitionId
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ssOpt]
 * @param {string} [reqCreatorRaw]
 */
function assertRequisitionEditable(projectId, requisitionId, ssOpt, reqCreatorRaw) {
  const projectConfig = assertProjectEditorOrOwner_(projectId, ssOpt);
  if (projectConfig.userRole === 'owner') {
    return projectConfig;
  }
  const currentUserId = getCurrentUserId();
  const docCreator = normalizeCreatorId_(reqCreatorRaw) || projectConfig.creator;
  if (!currentUserId || docCreator !== currentUserId) {
    throw new Error('權限不足：共編者僅可編輯、刪除或封存自己建立的請購單。');
  }
  return projectConfig;
}

/**
 * 取得當前使用者有權限檢視或管理的年度補助專案清單（依年度降冪、專案索引升冪排序）
 */
function getProjects() {
  const ss = getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  ensureBudgetPermissionHeaders_(budgetSheet);
  const currentUserId = getCurrentUserId();
  const projects = [];

  const budgetLastRow = budgetSheet.getLastRow();
  if (budgetLastRow > 1) {
    const budgetValues = budgetSheet.getRange(2, 1, budgetLastRow - 1, 13).getValues();
    budgetValues.forEach(function (row) {
      const projectId = String(row[0] || '').trim();
      const yr = String(row[1] || '').trim();
      if (!projectId || !yr) {
        return;
      }
      const approvalDocNumber = String(row[5] || '').trim();
      const principal = String(row[6] || '').trim();
      const workPlan = String(row[7] || '').trim();
      const creator = normalizeCreatorId_(row[8]);
      const coEditorList = parseViewerList(row[9]);
      const viewerList = parseViewerList(row[10]);
      const pendingTransferTo = normalizeCreatorId_(row[11]);
      const projectStatus = normalizeProjectStatus_(row[12]);
      const userRole = resolveProjectUserRole_(creator, coEditorList, viewerList, currentUserId);
      if (!userRole) {
        return;
      }

      const yearType = normalizeFiscalType_(row[2]);
      const budget = toNumber_(row[3]);
      const shortName = String(row[4] || '').trim();
      const period = getFiscalPeriodInfo_(yr, yearType);

      projects.push({
        projectId: projectId,
        year: yr,
        yearType: yearType,
        fiscalType: yearType,
        budget: budget,
        budgetAmount: budget,
        shortName: shortName,
        approvalDocNumber: approvalDocNumber,
        principal: principal,
        workPlan: workPlan,
        creator: creator,
        coEditorList: coEditorList,
        coEditorsText: coEditorList.join(', '),
        coEditors: coEditorList.join(', '),
        viewerList: viewerList,
        viewersText: viewerList.join(', '),
        pendingTransferTo: pendingTransferTo,
        projectStatus: projectStatus,
        userRole: userRole,
        displayLabel: yr + yearType + (shortName || workPlan || projectId),
        periodLabel: period.periodLabel,
        startDate: period.startDate,
        endDate: period.endDate
      });
    });
  }

  projects.sort(function (a, b) {
    const aClosed = a.projectStatus === '已結案' ? 1 : 0;
    const bClosed = b.projectStatus === '已結案' ? 1 : 0;
    if (aClosed !== bClosed) return aClosed - bClosed;
    return (Number(b.year) - Number(a.year)) || b.year.localeCompare(a.year) || a.projectId.localeCompare(b.projectId);
  });

  return projects;
}

function getFiscalYears() {
  return getProjects();
}

function getAvailableYears() {
  return getProjects();
}

/**
 * 讀取指定專案索引（projectId）的設定資訊（內部共用）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} budgetSheet
 * @param {string} projectId
 */
function getProjectConfig_(budgetSheet, projectId) {
  ensureBudgetPermissionHeaders_(budgetSheet);
  const pid = String(projectId || '').trim();
  const currentUserId = getCurrentUserId();
  let yr = '';
  let yearType = '學年度';
  let totalBudget = 0;
  let shortName = '';
  let approvalDocNumber = '';
  let principal = '';
  let workPlan = '';
  let creator = '';
  let coEditorList = [];
  let viewerList = [];
  let pendingTransferTo = '';
  let projectStatus = '開啟';
  let userRole = '';

  if (budgetSheet.getLastRow() > 1) {
    const budgetRows = budgetSheet.getRange(2, 1, budgetSheet.getLastRow() - 1, 13).getValues();
    for (let i = 0; i < budgetRows.length; i++) {
      if (String(budgetRows[i][0] || '').trim() === pid) {
        yr = String(budgetRows[i][1] || '').trim();
        yearType = normalizeFiscalType_(budgetRows[i][2]);
        totalBudget = toNumber_(budgetRows[i][3]);
        shortName = String(budgetRows[i][4] || '').trim();
        approvalDocNumber = String(budgetRows[i][5] || '').trim();
        principal = String(budgetRows[i][6] || '').trim();
        workPlan = String(budgetRows[i][7] || '').trim();
        creator = normalizeCreatorId_(budgetRows[i][8]);
        coEditorList = parseViewerList(budgetRows[i][9]);
        viewerList = parseViewerList(budgetRows[i][10]);
        pendingTransferTo = normalizeCreatorId_(budgetRows[i][11]);
        projectStatus = normalizeProjectStatus_(budgetRows[i][12]);
        userRole = resolveProjectUserRole_(creator, coEditorList, viewerList, currentUserId);
        break;
      }
    }
  }

  const period = getFiscalPeriodInfo_(yr, yearType);
  return {
    projectId: pid,
    year: yr,
    yearType: yearType,
    fiscalType: yearType,
    totalBudget: totalBudget,
    shortName: shortName,
    approvalDocNumber: approvalDocNumber,
    principal: principal,
    workPlan: workPlan,
    creator: creator,
    coEditorList: coEditorList,
    coEditorsText: coEditorList.join(', '),
    coEditors: coEditorList.join(', '),
    viewerList: viewerList,
    viewersText: viewerList.join(', '),
    pendingTransferTo: pendingTransferTo,
    projectStatus: projectStatus,
    userRole: userRole,
    displayLabel: yr ? (yr + yearType + (shortName || workPlan || pid)) : pid,
    periodLabel: period.periodLabel,
    startDate: period.startDate,
    endDate: period.endDate
  };
}

function getYearBudgetConfig_(budgetSheet, projectId) {
  return getProjectConfig_(budgetSheet, projectId);
}

/**
 * 新增或更新年度補助專案（使用 LockService 產生唯一專案索引 PRJ-{年度}-{流水號}）
 * @param {{ projectId?: string, year: string|number, yearType?: string, fiscalType?: string, budget?: number, budgetAmount?: number, shortName?: string, workPlan?: string }} payload
 */
function saveProject(payload) {
  if (!payload) {
    throw new Error('專案設定資料不可為空。');
  }
  const yr = String(payload.year || '').trim();
  if (!yr) {
    throw new Error('請輸入年度（例如 115）。');
  }
  const yearType = normalizeFiscalType_(payload.yearType || payload.fiscalType);
  const amount = toNumber_(payload.budget !== undefined ? payload.budget : payload.budgetAmount);
  if (amount < 0) {
    throw new Error('補助經費不可為負數。');
  }
  const shortName = String(payload.shortName || '').trim();
  if (!shortName) {
    throw new Error('請輸入「計畫簡稱」（供選單與資料夾識別）。');
  }
  const plan = String(payload.workPlan || '').trim();
  if (!plan) {
    throw new Error('請輸入「工作計畫」。');
  }

  const requestedProjectId = String(payload.projectId || '').trim();
  const approvalDocNumber = String((payload.approvalDocNumber !== undefined ? payload.approvalDocNumber : payload.approvalDoc) || '').trim();
  const principal = String(payload.principal || '').trim();
  const currentUserId = getCurrentUserId();
  const coEditorsText = formatViewerList_(
    payload.coEditors !== undefined ? payload.coEditors : (payload.coEditorsText !== undefined ? payload.coEditorsText : payload.coEditorList)
  );
  const viewersText = formatViewerList_(
    payload.viewers !== undefined ? payload.viewers : (payload.viewersText !== undefined ? payload.viewersText : payload.viewerList)
  );

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    ensureBudgetPermissionHeaders_(budgetSheet);
    const lastRow = budgetSheet.getLastRow();

    if (requestedProjectId && lastRow > 1) {
      const rows = budgetSheet.getRange(2, 1, lastRow - 1, 13).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === requestedProjectId) {
          const existingCreator = normalizeCreatorId_(rows[i][8]);
          if (existingCreator && existingCreator !== currentUserId) {
            throw new Error('權限不足：僅專案建立者（' + existingCreator + '）可編輯此專案設定與授權名單。');
          }
          const existingStatus = normalizeProjectStatus_(rows[i][12]);
          if (existingStatus === '已結案') {
            throw new Error('此專案已結案鎖定，無法異動資料；如需修改請先將專案狀態切換為「開啟」。');
          }
          const finalCreator = existingCreator || currentUserId;
          const existingPending = normalizeCreatorId_(rows[i][11]);
          budgetSheet.getRange(i + 2, 2, 1, 12).setValues([[yr, yearType, amount, shortName, approvalDocNumber, principal, plan, finalCreator, coEditorsText, viewersText, existingPending, existingStatus]]);
          SpreadsheetApp.flush();
          return {
            projectId: requestedProjectId,
            year: yr,
            yearType: yearType,
            budget: amount,
            shortName: shortName,
            approvalDocNumber: approvalDocNumber,
            principal: principal,
            workPlan: plan,
            creator: finalCreator,
            coEditorsText: coEditorsText,
            viewersText: viewersText,
            pendingTransferTo: existingPending,
            projectStatus: existingStatus
          };
        }
      }
    }

    const newProjectId = generateNextProjectId_(budgetSheet, yr);
    budgetSheet.appendRow([newProjectId, yr, yearType, amount, shortName, approvalDocNumber, principal, plan, currentUserId, coEditorsText, viewersText, '', '開啟']);
    SpreadsheetApp.flush();
    return {
      projectId: newProjectId,
      year: yr,
      yearType: yearType,
      budget: amount,
      shortName: shortName,
      approvalDocNumber: approvalDocNumber,
      principal: principal,
      workPlan: plan,
      creator: currentUserId,
      coEditorsText: coEditorsText,
      viewersText: viewersText,
      pendingTransferTo: '',
      projectStatus: '開啟'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 切換專案「開啟」／「已結案」狀態（僅專案建立者可執行）
 * @param {string} projectId
 * @param {string} targetStatus '已結案' | '開啟'
 */
function toggleProjectCloseStatus(projectId, targetStatus) {
  const pid = String(projectId || '').trim();
  const nextStatus = String(targetStatus || '').trim();
  if (nextStatus !== '已結案' && nextStatus !== '開啟') {
    throw new Error('無效的專案狀態：僅允許「開啟」或「已結案」。');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    assertProjectOwner(pid, ss, true);

    const lastRow = budgetSheet.getLastRow();
    const rows = budgetSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === pid) {
        budgetSheet.getRange(i + 2, 13).setValue(nextStatus);
        SpreadsheetApp.flush();
        return {
          projectId: pid,
          projectStatus: nextStatus
        };
      }
    }
    throw new Error('找不到指定的補助專案：' + pid);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 取得指定給當前登入者待同意接收的擁有權轉移專案清單
 */
function getPendingTransfers() {
  const currentUserId = getCurrentUserId();
  if (!currentUserId) return [];
  const ss = getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  ensureBudgetPermissionHeaders_(budgetSheet);
  const lastRow = budgetSheet.getLastRow();
  if (lastRow <= 1) return [];

  const rows = budgetSheet.getRange(2, 1, lastRow - 1, 13).getValues();
  const pending = [];
  rows.forEach(function (row) {
    const projectId = String(row[0] || '').trim();
    const yr = String(row[1] || '').trim();
    const pendingTo = normalizeCreatorId_(row[11]);
    if (projectId && yr && pendingTo === currentUserId) {
      pending.push({
        projectId: projectId,
        year: yr,
        yearType: normalizeFiscalType_(row[2]),
        shortName: String(row[4] || '').trim(),
        workPlan: String(row[7] || '').trim(),
        creator: normalizeCreatorId_(row[8])
      });
    }
  });
  return pending;
}

/**
 * 更新專案可觀看名單（僅專案建立者可執行）
 * @param {string} projectId
 * @param {string[]|string} viewerIds
 */
function updateProjectViewers(projectId, viewerIds) {
  const pid = String(projectId || '').trim();
  const rawStr = Array.isArray(viewerIds) ? viewerIds.join(',') : String(viewerIds || '');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    const projectConfig = assertProjectOwner(pid, ss);
    const cleaned = parseViewerList(rawStr).filter(function (id) {
      return id && id !== projectConfig.creator;
    });
    const viewersText = cleaned.join(', ');

    const lastRow = budgetSheet.getLastRow();
    const rows = budgetSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === pid) {
        budgetSheet.getRange(i + 2, 11).setValue(viewersText);
        SpreadsheetApp.flush();
        return {
          projectId: pid,
          viewerList: cleaned,
          viewersText: viewersText
        };
      }
    }
    throw new Error('找不到指定的補助專案：' + pid);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 發起（或傳空字串撤回）專案擁有權轉移邀請，須待對方同意後方才生效
 * @param {string} projectId
 * @param {string} targetUserId
 */
function requestOwnershipTransfer(projectId, targetUserId) {
  const pid = String(projectId || '').trim();
  const target = normalizeCreatorId_(targetUserId);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    const projectConfig = assertProjectOwner(pid, ss);
    const currentUserId = getCurrentUserId();

    if (!target) {
      throw new Error('請輸入接收者的機關帳號 ID（不含網域）。');
    }
    if (target === currentUserId || target === projectConfig.creator) {
      throw new Error('無法將專案擁有權轉移給自己。');
    }

    const lastRow = budgetSheet.getLastRow();
    const rows = budgetSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === pid) {
        budgetSheet.getRange(i + 2, 12).setValue(target);
        SpreadsheetApp.flush();
        return {
          projectId: pid,
          pendingTransferTo: target
        };
      }
    }
    throw new Error('找不到指定的補助專案：' + pid);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 撤回專案擁有權轉移邀請
 * @param {string} projectId
 */
function cancelOwnershipTransfer(projectId) {
  const pid = String(projectId || '').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    assertProjectOwner(pid, ss);

    const lastRow = budgetSheet.getLastRow();
    const rows = budgetSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === pid) {
        budgetSheet.getRange(i + 2, 12).setValue('');
        SpreadsheetApp.flush();
        return { projectId: pid, pendingTransferTo: '' };
      }
    }
    throw new Error('找不到指定的補助專案：' + pid);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 被轉移人同意或婉拒專案擁有權轉移
 * @param {string} projectId
 * @param {boolean} accept
 */
function respondOwnershipTransfer(projectId, accept) {
  const pid = String(projectId || '').trim();
  const currentUserId = getCurrentUserId();
  if (!pid) {
    throw new Error('缺少專案索引（projectId）。');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    ensureBudgetPermissionHeaders_(budgetSheet);
    const lastRow = budgetSheet.getLastRow();
    if (lastRow <= 1) {
      throw new Error('找不到指定的補助專案：' + pid);
    }

    const rows = budgetSheet.getRange(2, 1, lastRow - 1, 12).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === pid) {
        const pendingTo = normalizeCreatorId_(rows[i][11]);
        if (!currentUserId || pendingTo !== currentUserId) {
          throw new Error('權限驗證失敗：您並非此專案的指定接收人');
        }

        if (accept) {
          const oldCreator = normalizeCreatorId_(rows[i][8]);
          const coEditorList = parseViewerList(rows[i][9]).filter(function (id) {
            return id !== currentUserId && id !== oldCreator;
          });
          const viewerList = parseViewerList(rows[i][10]).filter(function (id) {
            return id !== currentUserId;
          });
          if (oldCreator && oldCreator !== currentUserId && viewerList.indexOf(oldCreator) === -1) {
            viewerList.push(oldCreator);
          }
          const newCoEditorsText = coEditorList.join(', ');
          const newViewersText = viewerList.join(', ');
          budgetSheet.getRange(i + 2, 9, 1, 4).setValues([[currentUserId, newCoEditorsText, newViewersText, '']]);
          SpreadsheetApp.flush();
          return {
            projectId: pid,
            accepted: true,
            newCreator: currentUserId,
            oldCreator: oldCreator,
            coEditorsText: newCoEditorsText,
            viewersText: newViewersText
          };
        } else {
          budgetSheet.getRange(i + 2, 12).setValue('');
          SpreadsheetApp.flush();
          return {
            projectId: pid,
            accepted: false
          };
        }
      }
    }
    throw new Error('找不到指定的補助專案：' + pid);
  } finally {
    lock.releaseLock();
  }
}

function saveFiscalYear(payload) {
  return saveProject(payload);
}

function upsertYearBudget(year, budgetAmount, workPlan, fiscalType) {
  return saveProject({
    year: year,
    yearType: fiscalType,
    budget: budgetAmount,
    shortName: String(workPlan || '').substring(0, 12),
    workPlan: workPlan
  });
}

/**
 * 產生指定專案的下一個請購單流水號（例如 PRJ-115-01-001）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} reqSheet
 * @param {string} projectId
 * @returns {string}
 */
function generateNextRequisitionId_(reqSheet, projectId) {
  const prefix = projectId + '-';
  let maxSeq = 0;
  const lastRow = reqSheet.getLastRow();

  if (lastRow > 1) {
    const ids = reqSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    ids.forEach(function (row) {
      const id = String(row[0]).trim();
      if (id.indexOf(prefix) === 0) {
        const seqPart = parseInt(id.substring(prefix.length), 10);
        if (!isNaN(seqPart) && seqPart > maxSeq) {
          maxSeq = seqPart;
        }
      }
    });
  }

  const nextSeq = String(maxSeq + 1);
  const padded = nextSeq.length >= 3 ? nextSeq : ('000' + nextSeq).slice(-3);
  return prefix + padded;
}

/**
 * 判斷是否已填寫有效數字（支援 0 與負數，排除空字串/null/undefined/NaN）
 * @param {*} val
 * @returns {boolean}
 */
function hasValidNumericValue_(val) {
  if (val === null || val === undefined) {
    return false;
  }
  if (typeof val === 'number') {
    return !isNaN(val);
  }
  const cleaned = String(val).replace(/,/g, '').trim();
  return cleaned !== '' && !isNaN(Number(cleaned));
}

/**
 * 將單筆採購明細試算表列轉為標準資料物件
 * 預算規則（單價 × 數量）：若已填寫有效「詢價結果」（含 0 與負數折扣），計入 詢價結果 × 數量；
 * 否則暫計入 估價 × 數量。
 */
function buildItemRecord_(row, reqId) {
  const quantity = toNumber_(row[4]);
  const estimate = toNumber_(row[5]);
  const hasActual = hasValidNumericValue_(row[6]);
  const actual = hasActual ? toNumber_(row[6]) : '';
  const estimateSubtotal = estimate * quantity;
  const actualSubtotal = hasActual ? actual * quantity : 0;
  const effectiveAmount = hasActual ? actualSubtotal : estimateSubtotal;

  return {
    requisitionId: reqId,
    name: String(row[1] || '').trim(),
    spec: String(row[2] || '').trim(),
    unit: String(row[3] || '').trim(),
    quantity: quantity,
    estimate: estimate,
    actual: actual,
    hasActual: hasActual,
    estimateSubtotal: estimateSubtotal,
    actualSubtotal: actualSubtotal,
    effectiveAmount: effectiveAmount,
    note: String(row[7] || '').trim(),
    internalNote: String(row[8] || '').trim(),
    imageUrl: String(row[9] || '').trim()
  };
}

/**
 * 驗證並將前端傳入的採購明細轉為 10 欄試算表列（共用於新增與更新）
 */
function sanitizeItemToRow_(item, idx, requisitionId) {
  const name = String(item.name || '').trim();
  if (!name) {
    throw new Error('第 ' + (idx + 1) + ' 筆明細的「名稱」不可為空。');
  }
  const estimate = toNumber_(item.estimate);
  const actualVal = hasValidNumericValue_(item.actual) ? toNumber_(item.actual) : '';
  return [
    requisitionId,
    name,
    String(item.spec || '').trim(),
    String(item.unit || '').trim(),
    toNumber_(item.quantity) || 1,
    estimate,
    actualVal,
    String(item.note || '').trim(),
    String(item.internalNote || '').trim(),
    String(item.imageUrl || '').trim()
  ];
}

function getProjectDashboardData(projectId) {
  const pid = String(projectId || '').trim();
  const ss = getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
  ensureRequisitionCreatorHeader_(reqSheet);
  const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

  const projectConfig = getProjectConfig_(budgetSheet, pid);
  if (pid && !projectConfig.userRole) {
    throw new Error('權限不足：您不具備此專案的存取權限');
  }
  const totalBudget = projectConfig.totalBudget;
  const workPlan = projectConfig.workPlan;

  // 讀取該專案的所有請購單主檔（以第 2 欄 專案索引 關聯）
  const requisitions = [];
  const reqIdSet = {};
  if (pid && reqSheet.getLastRow() > 1) {
    const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
    reqRows.forEach(function (row) {
      const reqId = String(row[0]).trim();
      const rowProjectId = String(row[1]).trim();
      if (reqId && rowProjectId === pid) {
        const status = String(row[8] || '').trim() || '正常';
        const creatorId = normalizeCreatorId_(row[3]) || projectConfig.creator;
        reqIdSet[reqId] = true;
        requisitions.push({
          requisitionId: reqId,
          projectId: rowProjectId,
          year: projectConfig.year,
          date: formatDateStr_(row[2]),
          creatorId: creatorId,
          workPlan: String(row[4] || '').trim(),
          planName: String(row[5] || '').trim(),
          summary: String(row[6] || '').trim(),
          isAdvancePayment: String(row[7] || '').trim(),
          status: status,
          isArchived: status === '已封存',
          items: [],
          estimateTotal: 0,
          actualTotal: 0,
          effectiveTotal: 0,
          settledItemCount: 0,
          itemCount: 0,
          isFullySettled: false
        });
      }
    });
  }

  // 讀取並分組採購明細
  const itemsByReqId = {};
  if (itemSheet.getLastRow() > 1) {
    const itemRows = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 10).getValues();
    itemRows.forEach(function (row) {
      const reqId = String(row[0]).trim();
      if (!reqId || !reqIdSet[reqId]) {
        return;
      }
      if (!itemsByReqId[reqId]) {
        itemsByReqId[reqId] = [];
      }
      itemsByReqId[reqId].push(buildItemRecord_(row, reqId));
    });
  }

  let actualSpent = 0;
  let estimatedReserved = 0;

  requisitions.forEach(function (req) {
    const items = itemsByReqId[req.requisitionId] || [];
    req.items = items;
    req.itemCount = items.length;

    items.forEach(function (item) {
      req.estimateTotal += item.estimateSubtotal;
      req.actualTotal += item.actualSubtotal;
      req.effectiveTotal += item.effectiveAmount;

      if (item.hasActual) {
        req.settledItemCount += 1;
        actualSpent += item.actualSubtotal;
      } else {
        estimatedReserved += item.estimateSubtotal;
      }
    });

    req.isFullySettled = req.itemCount > 0 && req.settledItemCount === req.itemCount;
  });

  // 依請購單編號新到舊排序
  requisitions.sort(function (a, b) {
    return b.requisitionId.localeCompare(a.requisitionId);
  });

  const totalCommitted = actualSpent + estimatedReserved;
  const remainingBalance = totalBudget - totalCommitted;

  return {
    projectId: pid,
    year: projectConfig.year,
    yearType: projectConfig.yearType,
    fiscalType: projectConfig.fiscalType,
    shortName: projectConfig.shortName,
    approvalDocNumber: projectConfig.approvalDocNumber,
    principal: projectConfig.principal,
    displayLabel: projectConfig.displayLabel,
    periodLabel: projectConfig.periodLabel,
    startDate: projectConfig.startDate,
    endDate: projectConfig.endDate,
    workPlan: workPlan,
    creator: projectConfig.creator,
    coEditorList: projectConfig.coEditorList,
    coEditorsText: projectConfig.coEditorsText,
    coEditors: projectConfig.coEditors,
    viewerList: projectConfig.viewerList,
    viewersText: projectConfig.viewersText,
    pendingTransferTo: projectConfig.pendingTransferTo,
    projectStatus: projectConfig.projectStatus,
    userRole: projectConfig.userRole,
    currentUserId: getCurrentUserId(),
    summary: {
      totalBudget: totalBudget,
      actualSpent: actualSpent,
      estimatedReserved: estimatedReserved,
      totalCommitted: totalCommitted,
      remainingBalance: remainingBalance
    },
    requisitions: requisitions
  };
}

function getYearDashboardData(projectId) {
  return getProjectDashboardData(projectId);
}

/**
 * 取得單筆請購單主檔與明細（供編輯與文件套版使用）
 * @param {string} requisitionId
 */
function getRequisitionById(requisitionId) {
  const targetId = String(requisitionId || '').trim();
  if (!targetId) {
    throw new Error('請提供請購單編號。');
  }

  const ss = getSpreadsheet_();
  const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
  ensureRequisitionCreatorHeader_(reqSheet);
  const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

  let requisition = null;
  if (reqSheet.getLastRow() > 1) {
    const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < reqRows.length; i++) {
      const row = reqRows[i];
      if (String(row[0]).trim() === targetId) {
        requisition = {
          requisitionId: targetId,
          projectId: String(row[1]).trim(),
          date: formatDateStr_(row[2]),
          creatorId: normalizeCreatorId_(row[3]),
          workPlan: String(row[4] || '').trim(),
          planName: String(row[5] || '').trim(),
          summary: String(row[6] || '').trim(),
          isAdvancePayment: String(row[7] || '').trim()
        };
        break;
      }
    }
  }

  if (!requisition) {
    throw new Error('找不到請購單編號：' + targetId);
  }

  const items = [];
  let estimateTotal = 0;
  let actualTotal = 0;
  let effectiveTotal = 0;

  if (itemSheet.getLastRow() > 1) {
    const itemRows = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 10).getValues();
    itemRows.forEach(function (row) {
      if (String(row[0]).trim() === targetId) {
        const record = buildItemRecord_(row, targetId);
        estimateTotal += record.estimateSubtotal;
        actualTotal += record.actualSubtotal;
        effectiveTotal += record.effectiveAmount;
        items.push(record);
      }
    });
  }

  return {
    requisition: requisition,
    items: items,
    totals: {
      estimateTotal: estimateTotal,
      actualTotal: actualTotal,
      effectiveTotal: effectiveTotal
    }
  };
}

/**
 * 新增請購單（同時寫入主檔與多筆採購明細）
 * @param {Object} payload
 * @returns {{ requisitionId: string, itemCount: number }}
 */
function createRequisition(payload) {
  if (!payload) {
    throw new Error('請購單資料不可為空。');
  }
  const projectId = String(payload.projectId || payload.year || '').trim();
  const date = formatDateStr_(payload.date) || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  const workPlan = String(payload.workPlan || '').trim();
  const planName = String((payload.planName !== undefined ? payload.planName : payload.expenseCategory) || '').trim();
  const summary = String(payload.summary || '').trim();
  const isAdvancePayment = String(payload.isAdvancePayment || '否').trim();
  const items = Array.isArray(payload.items) ? payload.items : [];

  if (!projectId) {
    throw new Error('請選擇所屬年度補助專案。');
  }
  if (!summary) {
    throw new Error('「用途摘要」為必填欄位。');
  }
  if (items.length === 0) {
    throw new Error('請至少新增一筆採購明細。');
  }
  if (items.length > CONFIG.MAX_ITEMS_PER_PAGE) {
    throw new Error('單筆請購單明細上限為 ' + CONFIG.MAX_ITEMS_PER_PAGE + ' 筆，如需採購更多品項請另開新請購單。');
  }

  const sanitizedRowsWithoutId = items.map(function (item, idx) {
    return sanitizeItemToRow_(item, idx, '');
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

    const projectConfig = assertProjectEditorOrOwner_(projectId, ss);
    const resolvedWorkPlan = projectConfig.workPlan || workPlan;
    if (!resolvedWorkPlan) {
      throw new Error('「工作計畫」不可為空，請先新增或設定該補助專案的工作計畫。');
    }

    const requisitionId = generateNextRequisitionId_(reqSheet, projectId);
    const creatorId = getCurrentUserId();

    reqSheet.appendRow([
      requisitionId,
      projectId,
      date,
      creatorId,
      resolvedWorkPlan,
      planName,
      summary,
      isAdvancePayment,
      '正常'
    ]);

    const itemRows = sanitizedRowsWithoutId.map(function (row) {
      row[0] = requisitionId;
      return row;
    });

    const startRow = itemSheet.getLastRow() + 1;
    itemSheet.getRange(startRow, 1, itemRows.length, 10).setValues(itemRows);
    SpreadsheetApp.flush();

    return {
      requisitionId: requisitionId,
      itemCount: itemRows.length
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 更新請購單的詢價結果與明細（支援補填詢價、修改估價/備註或增減明細）
 * @param {Object} payload
 * @returns {{ requisitionId: string, updatedCount: number }}
 */
function updateRequisitionInquiries(payload) {
  if (!payload || !payload.requisitionId) {
    throw new Error('請提供要更新的請購單編號。');
  }
  const targetId = String(payload.requisitionId).trim();
  const items = Array.isArray(payload.items) ? payload.items : [];
  if (items.length === 0) {
    throw new Error('採購明細不可為空。');
  }
  if (items.length > CONFIG.MAX_ITEMS_PER_PAGE) {
    throw new Error('單筆請購單明細上限為 ' + CONFIG.MAX_ITEMS_PER_PAGE + ' 筆，如需採購更多品項請另開新請購單。');
  }

  const sanitizedRows = items.map(function (item, idx) {
    return sanitizeItemToRow_(item, idx, targetId);
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

    // 檢查請購單是否存在、單據編輯權限及是否已封存鎖定
    let reqRowIndex = -1;
    if (reqSheet.getLastRow() > 1) {
      const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
      for (let i = 0; i < reqRows.length; i++) {
        if (String(reqRows[i][0]).trim() === targetId) {
          assertRequisitionEditable(String(reqRows[i][1] || '').trim(), targetId, ss, reqRows[i][3]);
          const status = String(reqRows[i][8] || '').trim() || '正常';
          if (status === '已封存') {
            throw new Error('此請購單已封存（送會計開票），無法刪除或修改；如需異動請先解除封存');
          }
          reqRowIndex = i + 2;
          break;
        }
      }
    }

    // 若有傳入主檔異動欄位，一併更新主檔
    if (payload.requisition && reqRowIndex !== -1) {
      const r = payload.requisition;
      reqSheet.getRange(reqRowIndex, 3, 1, 1).setValue(formatDateStr_(r.date));
      reqSheet.getRange(reqRowIndex, 5, 1, 4).setValues([[
        String(r.workPlan || '').trim(),
        String((r.planName !== undefined ? r.planName : r.expenseCategory) || '').trim(),
        String(r.summary || '').trim(),
        String(r.isAdvancePayment || '否').trim()
      ]]);
    }

    // 找出目前試算表中屬於該請購單的所有列號
    const matchingRowIndices = [];
    if (itemSheet.getLastRow() > 1) {
      const allIds = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 1).getValues();
      allIds.forEach(function (row, idx) {
        if (String(row[0]).trim() === targetId) {
          matchingRowIndices.push(idx + 2);
        }
      });
    }

    const commonCount = Math.min(matchingRowIndices.length, sanitizedRows.length);
    for (let i = 0; i < commonCount; i++) {
      itemSheet.getRange(matchingRowIndices[i], 1, 1, 10).setValues([sanitizedRows[i]]);
    }

    // 若新明細較少，由下往上刪除多餘列
    if (matchingRowIndices.length > sanitizedRows.length) {
      for (let i = matchingRowIndices.length - 1; i >= sanitizedRows.length; i--) {
        itemSheet.deleteRow(matchingRowIndices[i]);
      }
    }

    // 若新明細較多，批次附加於工作表尾端
    if (sanitizedRows.length > matchingRowIndices.length) {
      const extraRows = sanitizedRows.slice(matchingRowIndices.length);
      const startRow = itemSheet.getLastRow() + 1;
      itemSheet.getRange(startRow, 1, extraRows.length, 10).setValues(extraRows);
    }

    SpreadsheetApp.flush();
    return {
      requisitionId: targetId,
      updatedCount: sanitizedRows.length
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 讀取「採購明細」工作表中既有不重複「單位」清單，並與預設常用單位合併去重
 * @returns {string[]}
 */
function getDistinctUnits() {
  const defaultUnits = ['個', '組', '台', '套', '式', '批', '條', '張'];
  const unitSet = new Set(defaultUnits);
  const ss = getSpreadsheet_();
  const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);
  const lastRow = itemSheet.getLastRow();

  if (lastRow > 1) {
    const unitValues = itemSheet.getRange(2, 4, lastRow - 1, 1).getValues();
    unitValues.forEach(function (row) {
      const unit = String(row[0] || '').trim();
      if (unit) {
        unitSet.add(unit);
      }
    });
  }

  return Array.from(unitSet);
}

/**
 * 讀取「會計科目」工作表中的「會計科目」清單（去空值、去重複）
 * 若工作表不存在或無資料，安全回傳空陣列 []
 * @returns {string[]}
 */
function getAccountSubjects() {
  try {
    const ss = getSpreadsheet_();
    const sheetName = (CONFIG.SHEETS && CONFIG.SHEETS.ACCOUNT_SUBJECTS) || '會計科目';
    const colName = CONFIG.ACCOUNT_SUBJECT_COLUMN || '會計科目';
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return [];
    }
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow <= 1 || lastCol < 1) {
      return [];
    }

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
      return String(h || '').trim();
    });
    let colIdx = headers.indexOf(colName);
    if (colIdx === -1) {
      colIdx = 0;
    }

    const values = sheet.getRange(2, colIdx + 1, lastRow - 1, 1).getValues();
    const seen = {};
    const result = [];
    values.forEach(function (row) {
      const val = String(row[0] || '').trim();
      if (val && !seen[val]) {
        seen[val] = true;
        result.push(val);
      }
    });
    return result;
  } catch (err) {
    console.warn('讀取會計科目清單略過：', err && err.message ? err.message : err);
    return [];
  }
}

/**
 * 設定請購單封存狀態（'已封存' 或 '正常'）
 * @param {string} requisitionId
 * @param {boolean} archive
 * @returns {{ requisitionId: string, year: string, status: string }}
 */
function setRequisitionArchiveStatus(requisitionId, archive) {
  const targetId = String(requisitionId || '').trim();
  if (!targetId) {
    throw new Error('請提供請購單編號。');
  }
  const newStatus = archive ? '已封存' : '正常';

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const lastRow = reqSheet.getLastRow();
    if (lastRow > 1) {
      const rows = reqSheet.getRange(2, 1, lastRow - 1, 4).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === targetId) {
          const projectId = String(rows[i][1] || '').trim();
          assertRequisitionEditable(projectId, targetId, ss, rows[i][3]);
          reqSheet.getRange(i + 2, 9).setValue(newStatus);
          SpreadsheetApp.flush();
          return { requisitionId: targetId, projectId: projectId, status: newStatus };
        }
      }
    }
    throw new Error('找不到請購單編號：' + targetId);
  } finally {
    lock.releaseLock();
  }
}

function archiveRequisition(requisitionId, isArchived) {
  return setRequisitionArchiveStatus(requisitionId, isArchived);
}

/**
 * 永久刪除請購單（級聯刪除「請購單主檔」與「採購明細」所有關聯列）
 * @param {string} requisitionId
 * @returns {{ requisitionId: string, year: string, deletedItems: number }}
 */
function deleteRequisition(requisitionId) {
  const targetId = String(requisitionId || '').trim();
  if (!targetId) {
    throw new Error('請提供要刪除的請購單編號。');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

    let foundProjectId = '';
    let foundCreatorRaw = '';
    let reqRowIndex = -1;
    if (reqSheet.getLastRow() > 1) {
      const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
      for (let i = 0; i < reqRows.length; i++) {
        if (String(reqRows[i][0]).trim() === targetId) {
          const status = String(reqRows[i][8] || '').trim() || '正常';
          if (status === '已封存') {
            throw new Error('此請購單已封存（送會計開票），無法刪除或修改；如需異動請先解除封存');
          }
          reqRowIndex = i + 2;
          foundProjectId = String(reqRows[i][1] || '').trim();
          foundCreatorRaw = reqRows[i][3];
          break;
        }
      }
    }

    if (reqRowIndex === -1) {
      throw new Error('找不到請購單編號：' + targetId);
    }
    assertRequisitionEditable(foundProjectId, targetId, ss, foundCreatorRaw);

    // 由下往上刪除採購明細中所有關聯列
    let deletedItems = 0;
    if (itemSheet.getLastRow() > 1) {
      const itemIds = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 1).getValues();
      for (let i = itemIds.length - 1; i >= 0; i--) {
        if (String(itemIds[i][0]).trim() === targetId) {
          itemSheet.deleteRow(i + 2);
          deletedItems += 1;
        }
      }
    }

    reqSheet.deleteRow(reqRowIndex);
    SpreadsheetApp.flush();

    return {
      requisitionId: targetId,
      projectId: foundProjectId,
      deletedItems: deletedItems
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 複製既有請購單（無論正常或已封存皆可複製為新的未送會計「正常」請購單）
 * - 自動產生同專案索引下的新流水號
 * - 原「計劃名稱」後方加上「（複製）」；若原為空則設為「（複製）」
 * - 支援同專案或跨專案（本人擁有編輯權限之目標專案）複製為新的「未送會計（狀態 = '正常'）」請購單
 * - 自動產生目標專案下新的請購單編號
 * - 完整複製所有採購明細（含估價、詢價結果、備註、註解、圖檔連結）
 * @param {string} requisitionId
 * @param {string} [targetProjectId]
 * @returns {{ requisitionId: string, newRequisitionId: string, projectId: string, sourceProjectId: string, targetProjectId: string, isCrossProject: boolean, itemCount: number }}
 */
function duplicateRequisition(requisitionId, targetProjectId) {
  const targetId = String(requisitionId || '').trim();
  if (!targetId) {
    throw new Error('請提供要複製的請購單編號。');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

    let sourceRow = null;
    if (reqSheet.getLastRow() > 1) {
      const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
      for (let i = 0; i < reqRows.length; i++) {
        if (String(reqRows[i][0]).trim() === targetId) {
          sourceRow = reqRows[i];
          break;
        }
      }
    }

    if (!sourceRow) {
      throw new Error('找不到請購單編號：' + targetId);
    }

    const sourceProjectId = String(sourceRow[1] || '').trim();
    const destProjectId = String(targetProjectId || '').trim() || sourceProjectId;
    const isCrossProject = destProjectId !== sourceProjectId;

    assertProjectAccess_(sourceProjectId, ss);
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    const targetProjectConfig = getProjectConfig_(budgetSheet, destProjectId);
    if (!targetProjectConfig.year) {
      throw new Error('找不到指定的目標補助專案：' + destProjectId);
    }
    if (targetProjectConfig.userRole !== 'owner' && targetProjectConfig.userRole !== 'editor') {
      throw new Error('權限不足：您只能將請購單複製到自己擁有編輯權限的專案');
    }
    if (targetProjectConfig.projectStatus === '已結案') {
      throw new Error('無法將請購單複製進入已結案的專案');
    }

    const origDate = formatDateStr_(sourceRow[2]) || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    const workPlan = isCrossProject
      ? (targetProjectConfig.workPlan || String(sourceRow[4] || '').trim())
      : String(sourceRow[4] || '').trim();
    const origPlanName = String(sourceRow[5] || '').trim();
    const newPlanName = origPlanName ? (origPlanName + '（複製）') : '（複製）';
    const summary = String(sourceRow[6] || '').trim();
    const isAdvancePayment = String(sourceRow[7] || '否').trim();

    const newRequisitionId = generateNextRequisitionId_(reqSheet, destProjectId);
    const creatorId = getCurrentUserId();

    reqSheet.appendRow([
      newRequisitionId,
      destProjectId,
      origDate,
      creatorId,
      workPlan,
      newPlanName,
      summary,
      isAdvancePayment,
      '正常'
    ]);

    const newItemRows = [];
    if (itemSheet.getLastRow() > 1) {
      const itemRows = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 10).getValues();
      itemRows.forEach(function (row) {
        if (String(row[0] || '').trim() === targetId && newItemRows.length < CONFIG.MAX_ITEMS_PER_PAGE) {
          newItemRows.push([
            newRequisitionId,
            row[1],
            row[2],
            row[3],
            row[4],
            row[5],
            row[6],
            row[7],
            row[8],
            row[9]
          ]);
        }
      });
    }

    if (newItemRows.length > 0) {
      const startRow = itemSheet.getLastRow() + 1;
      itemSheet.getRange(startRow, 1, newItemRows.length, 10).setValues(newItemRows);
    }

    SpreadsheetApp.flush();
    return {
      requisitionId: newRequisitionId,
      newRequisitionId: newRequisitionId,
      projectId: destProjectId,
      sourceProjectId: sourceProjectId,
      targetProjectId: destProjectId,
      isCrossProject: isCrossProject,
      itemCount: newItemRows.length
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 在專案歸檔資料夾下取得或建立指定「請購單編號」子資料夾（{OUTPUT_FOLDER_ID}/{專案資料夾}/{請購單編號}/）
 * @param {Object} projectConfig
 * @param {string} requisitionId
 * @returns {GoogleAppsScript.Drive.Folder}
 */
function getOrCreateRequisitionFolder_(projectConfig, requisitionId) {
  const projectFolder = getOrCreateProjectOutputFolder_(
    projectConfig.year,
    projectConfig.yearType,
    projectConfig.shortName,
    projectConfig.projectId
  );
  const reqFolderName = String(requisitionId || '').trim().replace(/[\\/:*?"<>|]/g, '_');
  const existing = projectFolder.getFoldersByName(reqFolderName);
  if (existing.hasNext()) {
    return existing.next();
  }
  return projectFolder.createFolder(reqFolderName);
}

/**
 * 上傳採購明細品項圖檔至雲端硬碟 {專案資料夾}/{請購單編號}/ 並更新採購明細第 10 欄「圖檔連結」
 * @param {Object} payload
 */
function uploadItemImage(payload) {
  if (!payload) {
    throw new Error('上傳資料不可為空。');
  }
  const requisitionId = String(payload.requisitionId || '').trim();
  const projectId = String(payload.projectId || '').trim();
  const itemIndex = Number(payload.itemIndex);
  const itemName = String(payload.itemName || '品項').trim();
  const origFileName = String(payload.fileName || 'image.jpg').trim();
  const mimeType = String(payload.mimeType || 'image/jpeg').trim();
  let base64Data = String(payload.base64Data || '').trim();

  if (!requisitionId) {
    throw new Error('缺少請購單編號。');
  }
  if (!base64Data) {
    throw new Error('缺少圖片內容。');
  }

  const commaIdx = base64Data.indexOf(',');
  if (commaIdx !== -1) {
    base64Data = base64Data.substring(commaIdx + 1);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

    // 確認請購單存在且未封存
    let resolvedProjectId = projectId;
    let foundCreatorRaw = '';
    let foundReq = false;
    if (reqSheet.getLastRow() > 1) {
      const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
      for (let i = 0; i < reqRows.length; i++) {
        if (String(reqRows[i][0]).trim() === requisitionId) {
          foundReq = true;
          const status = String(reqRows[i][8] || '').trim() || '正常';
          if (status === '已封存') {
            throw new Error('此請購單已封存（送會計開票），無法上傳或更換圖檔');
          }
          if (!resolvedProjectId) {
            resolvedProjectId = String(reqRows[i][1] || '').trim();
          }
          foundCreatorRaw = reqRows[i][3];
          break;
        }
      }
    }
    if (!foundReq) {
      throw new Error('找不到請購單編號：' + requisitionId);
    }

    const projectConfig = assertRequisitionEditable(resolvedProjectId, requisitionId, ss, foundCreatorRaw);
    const reqFolder = getOrCreateRequisitionFolder_(projectConfig, requisitionId);

    const extMatch = origFileName.match(/\.([a-zA-Z0-9]+)$/);
    const ext = extMatch ? extMatch[1].toLowerCase() : (mimeType.indexOf('png') !== -1 ? 'png' : 'jpg');
    const safeItemName = itemName.replace(/[\\/:*?"<>|\s]+/g, '_').substring(0, 20) || '品項';
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmmss');
    const finalFileName = requisitionId + '_' + safeItemName + '_' + timestamp + '.' + ext;

    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, mimeType, finalFileName);
    const file = reqFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const fileId = file.getId();
    const viewUrl = 'https://drive.google.com/file/d/' + fileId + '/view';
    const thumbnailUrl = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000';

    // 同步更新採購明細第 10 欄「圖檔連結」
    if (!isNaN(itemIndex) && itemIndex >= 0 && itemSheet.getLastRow() > 1) {
      const allIds = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 1).getValues();
      let matchedCount = 0;
      for (let i = 0; i < allIds.length; i++) {
        if (String(allIds[i][0]).trim() === requisitionId) {
          if (matchedCount === itemIndex) {
            itemSheet.getRange(i + 2, 10).setValue(viewUrl);
            break;
          }
          matchedCount += 1;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      fileId: fileId,
      fileName: finalFileName,
      viewUrl: viewUrl,
      thumbnailUrl: thumbnailUrl,
      requisitionId: requisitionId,
      projectId: resolvedProjectId,
      itemIndex: itemIndex
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 重新排序指定請購單的採購明細（已封存請購單禁止變更）
 * @param {string} requisitionId
 * @param {Array<Object>} orderedItems
 * @returns {{ requisitionId: string, projectId: string, count: number }}
 */
function reorderRequisitionItems(requisitionId, orderedItems) {
  const targetId = String(requisitionId || '').trim();
  if (!targetId) {
    throw new Error('請提供請購單編號。');
  }
  const items = Array.isArray(orderedItems) ? orderedItems : [];
  if (items.length === 0) {
    throw new Error('明細清單不可為空。');
  }

  const sanitizedRows = items.map(function (item, idx) {
    return sanitizeItemToRow_(item, idx, targetId);
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const reqSheet = getSheetOrInit_(ss, CONFIG.SHEETS.REQUISITION);
    ensureRequisitionCreatorHeader_(reqSheet);
    const itemSheet = getSheetOrInit_(ss, CONFIG.SHEETS.ITEM);

    let projectId = '';
    let foundCreatorRaw = '';
    let foundReq = false;
    if (reqSheet.getLastRow() > 1) {
      const reqRows = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 9).getValues();
      for (let i = 0; i < reqRows.length; i++) {
        if (String(reqRows[i][0]).trim() === targetId) {
          foundReq = true;
          const status = String(reqRows[i][8] || '').trim() || '正常';
          if (status === '已封存') {
            throw new Error('此請購單已封存，無法變更品項順序');
          }
          projectId = String(reqRows[i][1] || '').trim();
          foundCreatorRaw = reqRows[i][3];
          break;
        }
      }
    }
    if (!foundReq) {
      throw new Error('找不到請購單編號：' + targetId);
    }
    assertRequisitionEditable(projectId, targetId, ss, foundCreatorRaw);

    const matchingRowIndices = [];
    if (itemSheet.getLastRow() > 1) {
      const allIds = itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, 1).getValues();
      allIds.forEach(function (row, idx) {
        if (String(row[0]).trim() === targetId) {
          matchingRowIndices.push(idx + 2);
        }
      });
    }

    if (matchingRowIndices.length !== sanitizedRows.length) {
      throw new Error('明細筆數與試算表不一致（預期 ' + matchingRowIndices.length + ' 筆，傳入 ' + sanitizedRows.length + ' 筆），請重新整理後再試。');
    }

    for (let i = 0; i < matchingRowIndices.length; i++) {
      itemSheet.getRange(matchingRowIndices[i], 1, 1, 10).setValues([sanitizedRows[i]]);
    }

    SpreadsheetApp.flush();
    return {
      requisitionId: targetId,
      projectId: projectId,
      count: sanitizedRows.length
    };
  } finally {
    lock.releaseLock();
  }
}
