/**
 * 補助款請購與核銷管理系統 - Web App 進入點與 API 路由
 */

/**
 * Web App GET 進入點
 * @param {GoogleAppsScript.Events.DoGet} e
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  const htmlOutput = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('補助款請購與核銷管理系統')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');

  if (CONFIG.FAVICON_FILE_ID) {
    try {
      const faviconUrl = 'https://lh3.googleusercontent.com/d/' + CONFIG.FAVICON_FILE_ID + '=s64?.png';
      htmlOutput.setFaviconUrl(faviconUrl);
    } catch (err) {
      console.warn('Favicon 設定略過（請確認圖檔為 PNG/JPG 格式且已公開檢視）：', err.message);
    }
  }
  return htmlOutput;
}

/**
 * 供 HTML 範本引入子檔案（如 JavaScript.html）
 * @param {string} filename
 * @returns {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * 統一 API 回傳格式包裝器
 * @param {Function} fn
 * @param {string} successMsg
 * @returns {{ success: boolean, data: *, message: string }}
 */
function apiWrap_(fn, successMsg) {
  try {
    const data = fn();
    return {
      success: true,
      data: data,
      message: successMsg || '操作成功'
    };
  } catch (err) {
    return {
      success: false,
      data: null,
      message: err && err.message ? err.message : String(err)
    };
  }
}

/**
 * 取得系統初始化資料（專案清單 + 預設專案儀表板 + 單位清單）
 * @param {string} [preferredProjectId]
 */
function apiGetInitData(preferredProjectId) {
  return apiWrap_(function () {
    initSheetsIfNotExist();
    const projects = getProjects();
    const activeProjectId = preferredProjectId && projects.some(function (p) { return p.projectId === preferredProjectId; })
      ? String(preferredProjectId).trim()
      : (projects.length > 0 ? projects[0].projectId : '');
    const dashboard = getProjectDashboardData(activeProjectId);
    const units = getDistinctUnits();
    const accountSubjects = getAccountSubjects();
    return {
      currentUserId: getCurrentUserId(),
      defaultPrincipal: getDefaultPrincipal_(),
      projects: projects,
      pendingTransfers: getPendingTransfers(),
      activeProjectId: activeProjectId,
      dashboard: dashboard,
      units: units,
      accountSubjects: accountSubjects
    };
  }, '資料載入完成');
}

/**
 * 取得目前登入使用者資訊
 */
function apiGetCurrentUser() {
  return apiWrap_(function () {
    return {
      currentUserId: getCurrentUserId(),
      pendingTransfers: getPendingTransfers()
    };
  }, '已取得使用者資訊');
}

/**
 * 更新專案可觀看名單（僅專案建立者可執行）
 * @param {string} projectId
 * @param {string[]|string} viewerIds
 */
function apiUpdateProjectViewers(projectId, viewerIds) {
  return apiWrap_(function () {
    const result = updateProjectViewers(projectId, viewerIds);
    const projects = getProjects();
    return {
      result: result,
      projects: projects,
      pendingTransfers: getPendingTransfers()
    };
  }, '可觀看名單已更新');
}

/**
 * 發起專案擁有權轉移邀請（須待對方登入同意後方才生效）
 * @param {string} projectId
 * @param {string} targetUserId
 */
function apiRequestOwnershipTransfer(projectId, targetUserId) {
  return apiWrap_(function () {
    const result = requestOwnershipTransfer(projectId, targetUserId);
    const projects = getProjects();
    return {
      result: result,
      projects: projects,
      pendingTransfers: getPendingTransfers()
    };
  }, '已送出轉移邀請，須待對方登入點擊同意後方才生效');
}

/**
 * 撤回專案擁有權轉移邀請
 * @param {string} projectId
 */
function apiCancelOwnershipTransfer(projectId) {
  return apiWrap_(function () {
    const result = cancelOwnershipTransfer(projectId);
    const projects = getProjects();
    return {
      result: result,
      projects: projects,
      pendingTransfers: getPendingTransfers()
    };
  }, '已取消擁有權轉移邀請');
}

/**
 * 被轉移人同意或婉拒專案擁有權轉移
 * @param {string} projectId
 * @param {boolean} accept
 */
function apiRespondOwnershipTransfer(projectId, accept) {
  return apiWrap_(function () {
    const result = respondOwnershipTransfer(projectId, accept);
    const projects = getProjects();
    const pendingTransfers = getPendingTransfers();
    return {
      result: result,
      projects: projects,
      pendingTransfers: pendingTransfers
    };
  }, accept ? '已同意接收專案擁有權，原建立者已自動保留於可觀看名單' : '已婉拒專案擁有權轉移邀請');
}

/**
 * 切換專案「開啟」／「已結案」狀態（僅專案建立者可執行）
 * @param {string} projectId
 * @param {string} targetStatus
 */
function apiToggleProjectCloseStatus(projectId, targetStatus) {
  return apiWrap_(function () {
    const result = toggleProjectCloseStatus(projectId, targetStatus);
    const projects = getProjects();
    const dashboard = getProjectDashboardData(projectId);
    return {
      result: result,
      projects: projects,
      dashboard: dashboard
    };
  }, targetStatus === '已結案' ? '專案已結案，所有單據與經費已鎖定為唯讀' : '專案已重新開啟，恢復編輯權限');
}

/**
 * 取得指定專案儀表板與請購單清單
 * @param {string} projectId
 */
function apiGetProjectDashboard(projectId) {
  return apiWrap_(function () {
    return getProjectDashboardData(projectId);
  }, '專案資料已更新');
}

function apiGetYearDashboard(projectId) {
  return apiGetProjectDashboard(projectId);
}

/**
 * 新增或更新年度補助專案
 * @param {Object} payload
 */
function apiSaveProject(payload) {
  return apiWrap_(function () {
    const saved = saveProject(payload);
    const projects = getProjects();
    const dashboard = getProjectDashboardData(saved.projectId);
    return {
      saved: saved,
      defaultPrincipal: getDefaultPrincipal_(),
      projects: projects,
      dashboard: dashboard
    };
  }, '補助專案設定已儲存');
}

function apiSaveFiscalYear(payload) {
  return apiSaveProject(payload);
}

function apiUpsertYearBudget(year, budgetAmount, workPlan, fiscalType) {
  return apiSaveFiscalYear({
    year: year,
    fiscalType: fiscalType,
    budgetAmount: budgetAmount,
    workPlan: workPlan
  });
}

/**
 * 取得所有不重複單位清單
 */
function apiGetDistinctUnits() {
  return apiWrap_(function () {
    return getDistinctUnits();
  }, '單位清單已更新');
}

/**
 * 取得會計科目清單
 */
function apiGetAccountSubjects() {
  return apiWrap_(function () {
    return getAccountSubjects();
  }, '會計科目清單已更新');
}

/**
 * 新增請購單與多筆採購明細
 * @param {Object} payload
 */
function apiCreateRequisition(payload) {
  return apiWrap_(function () {
    const created = createRequisition(payload);
    const dashboard = getProjectDashboardData(payload.projectId);
    const units = getDistinctUnits();
    return {
      created: created,
      dashboard: dashboard,
      units: units
    };
  }, '請購單已建立');
}

/**
 * 更新請購單詢價結果與明細
 * @param {Object} payload
 */
function apiUpdateRequisitionInquiries(payload) {
  return apiWrap_(function () {
    const updated = updateRequisitionInquiries(payload);
    const dashboard = getProjectDashboardData(payload.projectId);
    const units = getDistinctUnits();
    return {
      updated: updated,
      dashboard: dashboard,
      units: units
    };
  }, '詢價結果與明細已更新');
}

/**
 * 切換請購單封存狀態（封存 / 取消封存）
 * @param {string} requisitionId
 * @param {boolean} archive
 */
function apiToggleArchiveRequisition(requisitionId, archive) {
  return apiWrap_(function () {
    const updated = setRequisitionArchiveStatus(requisitionId, archive);
    const dashboard = getProjectDashboardData(updated.projectId);
    return {
      updated: updated,
      dashboard: dashboard
    };
  }, archive ? '請購單已封存（已送會計開票鎖定）' : '請購單已解除封存');
}

function archiveRequisitionApi(requisitionId, isArchived) {
  return apiToggleArchiveRequisition(requisitionId, isArchived);
}

/**
 * 永久刪除請購單（含主檔與明細）
 * @param {string} requisitionId
 */
function apiDeleteRequisition(requisitionId) {
  return apiWrap_(function () {
    const deleted = deleteRequisition(requisitionId);
    const dashboard = getProjectDashboardData(deleted.projectId);
    const units = getDistinctUnits();
    return {
      deleted: deleted,
      dashboard: dashboard,
      units: units
    };
  }, '請購單與明細已永久刪除');
}

/**
 * 複製請購單為新的未送會計請購單（支援同專案或跨專案複製）
 * @param {string} requisitionId
 * @param {string} [targetProjectId]
 */
function apiDuplicateRequisition(requisitionId, targetProjectId) {
  return apiWrap_(function () {
    const duplicated = duplicateRequisition(requisitionId, targetProjectId);
    const dashboard = getProjectDashboardData(duplicated.sourceProjectId);
    const units = getDistinctUnits();
    return {
      duplicated: duplicated,
      dashboard: dashboard,
      units: units
    };
  }, '已複製為新請購單，計劃名稱已標註「（複製）」');
}

/**
 * 上傳採購明細品項圖檔至雲端硬碟請購單資料夾
 * @param {Object} payload
 */
function apiUploadItemImage(payload) {
  return apiWrap_(function () {
    const uploaded = uploadItemImage(payload);
    const dashboard = getProjectDashboardData(uploaded.projectId);
    return {
      uploaded: uploaded,
      dashboard: dashboard
    };
  }, '品項圖檔已上傳並儲存至雲端硬碟');
}

/**
 * 重新排序請購單採購明細
 * @param {string} requisitionId
 * @param {Array<Object>} orderedItems
 */
function apiReorderRequisitionItems(requisitionId, orderedItems) {
  return apiWrap_(function () {
    const reordered = reorderRequisitionItems(requisitionId, orderedItems);
    const dashboard = getProjectDashboardData(reordered.projectId);
    return {
      reordered: reordered,
      dashboard: dashboard
    };
  }, '品項順序已更新');
}

/**
 * 產出文件 1：支出憑證黏存單
 * @param {string} requisitionId
 */
function apiExportVoucherDoc(requisitionId) {
  return apiWrap_(function () {
    const req = getRequisitionById(requisitionId);
    if (req && req.projectId) {
      assertProjectAccess_(req.projectId);
    }
    return exportVoucherDoc(requisitionId);
  }, '支出憑證黏存單已產出');
}

/**
 * 產出文件 2：支出明細表
 * @param {string} projectId
 */
function apiExportDetailReportDoc(projectId) {
  return apiWrap_(function () {
    assertProjectAccess_(projectId);
    return exportDetailReportDoc(projectId);
  }, '支出明細表已產出');
}

function apiExportDetailReport(projectId) {
  return apiExportDetailReportDoc(projectId);
}

/**
 * 產出文件 3：收支結報表
 * @param {string} projectId
 */
function apiExportStatementReportDoc(projectId) {
  return apiWrap_(function () {
    assertProjectAccess_(projectId);
    return exportStatementReportDoc(projectId);
  }, '收支結報表已產出');
}

function apiExportSettlementReportDoc(projectId) {
  return apiExportStatementReportDoc(projectId);
}
