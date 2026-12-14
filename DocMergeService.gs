/**
 * 補助款請購與核銷管理系統 - Google 文件合併列印與套版引擎
 */

/**
 * 將阿拉伯數字轉換為新臺幣國字大寫金額
 * @param {number|string} num
 * @returns {string}
 */
function numberToChineseCurrency(num) {
  const n = Math.round(toNumber_(num));
  if (n === 0) {
    return '零元整';
  }
  const isNegative = n < 0;
  let absVal = Math.abs(n);

  const digits = ['零', '壹', '貳', '參', '肆', '伍', '陸', '柒', '捌', '玖'];
  const smallUnits = ['', '拾', '佰', '仟'];
  const bigUnits = ['', '萬', '億', '兆'];

  const str = String(absVal);
  const groups = [];
  for (let i = str.length; i > 0; i -= 4) {
    groups.unshift(str.substring(Math.max(0, i - 4), i));
  }

  let result = '';
  let needZero = false;

  for (let g = 0; g < groups.length; g++) {
    const groupStr = groups[g];
    const bigUnitIdx = groups.length - 1 - g;
    let groupResult = '';
    let groupHasNonZero = false;

    for (let j = 0; j < groupStr.length; j++) {
      const digit = parseInt(groupStr.charAt(j), 10);
      const smallUnitIdx = groupStr.length - 1 - j;

      if (digit === 0) {
        if (groupHasNonZero) {
          needZero = true;
        }
      } else {
        if (needZero || (result && !groupHasNonZero && j > 0)) {
          groupResult += '零';
        }
        needZero = false;
        groupHasNonZero = true;
        groupResult += digits[digit] + smallUnits[smallUnitIdx];
      }
    }

    if (groupHasNonZero) {
      if (needZero && result) {
        result += '零';
        needZero = false;
      }
      result += groupResult + bigUnits[bigUnitIdx];
    } else if (result) {
      needZero = true;
    }
  }

  return (isNegative ? '負' : '') + result + '元整';
}

/**
 * 格式化千分位金額字串（內部輔助）
 * @param {number} num
 * @returns {string}
 */
function formatCurrency_(num) {
  const n = Math.round(toNumber_(num));
  return n.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

/**
 * 將西元日期轉為民國年中文格式（例：2026-12-11 -> 115年12月11日）
 * @param {Date|string} val
 * @returns {string}
 */
function formatRocDate_(val) {
  if (!val) {
    return '';
  }
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    const rocYear = val.getFullYear() - 1911;
    return rocYear + '年' + (val.getMonth() + 1) + '月' + val.getDate() + '日';
  }
  const str = String(val).trim();
  const match = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (match) {
    const rocYear = parseInt(match[1], 10) - 1911;
    return rocYear + '年' + parseInt(match[2], 10) + '月' + parseInt(match[3], 10) + '日';
  }
  return str;
}

/**
 * 轉換「代墊與否」為合併列印專用簽名欄文字
 * @param {string} val
 * @returns {string}
 */
function formatAdvancePaymentText_(val) {
  return String(val || '').trim() === '是'
    ? '本案經費由            代墊(請簽全名或蓋章)'
    : '';
}

/**
 * 計算字串視覺寬度（中文字/全形計 2 單位，英數計 1 單位）
 * @param {string} str
 * @returns {number}
 */
function getVisualTextWidth_(str) {
  let width = 0;
  const s = String(str || '');
  for (let i = 0; i < s.length; i++) {
    width += s.charCodeAt(i) > 255 ? 2 : 1;
  }
  return width;
}

/**
 * 依「物品規格」視覺長度動態縮小字體，防止長字串撐高列高導致單頁溢位
 * @param {GoogleAppsScript.Document.TableRow} row
 * @param {number[]} specCellIndices
 * @param {string} specText
 */
function applySpecFontSize_(row, specCellIndices, specText) {
  if (!specCellIndices || specCellIndices.length === 0 || !specText) {
    return;
  }
  const visualWidth = getVisualTextWidth_(specText);
  let fontSize = 0;
  if (visualWidth > 50) {
    fontSize = 6.5;
  } else if (visualWidth > 36) {
    fontSize = 7.5;
  } else if (visualWidth > 24) {
    fontSize = 8.5;
  }
  if (fontSize > 0) {
    specCellIndices.forEach(function (cellIdx) {
      const textEl = row.getCell(cellIdx).editAsText();
      if (textEl.getText().length > 0) {
        textEl.setFontSize(fontSize);
      }
    });
  }
}

/**
 * 產生透明背景細黑對角線 PNG Blob（純 JS 無外部依賴實作）
 * @param {number} widthPx
 * @param {number} heightPx
 * @returns {GoogleAppsScript.Base.Blob}
 */
function createDiagonalLinePngBlob_(widthPx, heightPx) {
  const w = Math.max(16, Math.min(200, Math.round(widthPx)));
  const h = Math.max(16, Math.min(80, Math.round(heightPx)));
  const rowStride = 1 + w * 4;
  const raw = [];

  for (let y = 0; y < h; y++) {
    raw.push(0); // PNG filter type 0 (None)
    const targetX = (y / (h - 1)) * (w - 1);
    for (let x = 0; x < w; x++) {
      const dist = Math.abs(x - targetX) * (h / Math.sqrt(w * w + h * h));
      if (dist <= 0.9) {
        const alpha = dist <= 0.4 ? 255 : Math.round(255 * (1 - (dist - 0.4) / 0.5));
        raw.push(30, 30, 30, alpha);
      } else {
        raw.push(0, 0, 0, 0);
      }
    }
  }

  function writeUInt32BE(arr, val) {
    arr.push((val >>> 24) & 0xff, (val >>> 16) & 0xff, (val >>> 8) & 0xff, val & 0xff);
  }

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc ^= bytes[i];
      for (let b = 0; b < 8; b++) {
        crc = (crc & 1) ? ((crc >>> 1) ^ 0xedb88320) : (crc >>> 1);
      }
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function adler32(bytes) {
    let s1 = 1;
    let s2 = 0;
    for (let i = 0; i < bytes.length; i++) {
      s1 = (s1 + bytes[i]) % 65521;
      s2 = (s2 + s1) % 65521;
    }
    return ((s2 << 16) | s1) >>> 0;
  }

  function makeChunk(typeStr, dataBytes) {
    const chunk = [];
    const typeAndData = [
      typeStr.charCodeAt(0),
      typeStr.charCodeAt(1),
      typeStr.charCodeAt(2),
      typeStr.charCodeAt(3)
    ].concat(dataBytes);
    writeUInt32BE(chunk, dataBytes.length);
    for (let i = 0; i < typeAndData.length; i++) {
      chunk.push(typeAndData[i]);
    }
    writeUInt32BE(chunk, crc32(typeAndData));
    return chunk;
  }

  const ihdr = [];
  writeUInt32BE(ihdr, w);
  writeUInt32BE(ihdr, h);
  ihdr.push(8, 6, 0, 0, 0); // 8-bit RGBA

  // Uncompressed zlib DEFLATE stream (max raw <= 200*80*4 + 80 = 64080 <= 65535)
  const len = raw.length;
  const nlen = (~len) & 0xffff;
  const zlibData = [
    0x78, 0x01,
    0x01,
    len & 0xff, (len >>> 8) & 0xff,
    nlen & 0xff, (nlen >>> 8) & 0xff
  ].concat(raw);
  writeUInt32BE(zlibData, adler32(raw));

  const pngBytes = [137, 80, 78, 71, 13, 10, 26, 10]
    .concat(makeChunk('IHDR', ihdr))
    .concat(makeChunk('IDAT', zlibData))
    .concat(makeChunk('IEND', []));

  // Convert unsigned byte array to signed bytes for GAS Blob
  const signedBytes = pngBytes.map(function (b) {
    return b > 127 ? b - 256 : b;
  });
  return Utilities.newBlob(signedBytes, 'image/png', 'property_diagonal.png');
}

/**
 * 處理範本中的 {{財產}} 儲存格：
 * 若請購單無任何品項單價超過 CONFIG.PROPERTY_THRESHOLD，則清除佔位符並繪製對角斜線；
 * 若有超過門檻之品項，則僅清除佔位符留白供財產登記填寫。
 * @param {GoogleAppsScript.Document.Body} body
 * @param {boolean} hasPropertyItem
 */
function drawDiagonalLineInPropertyCell_(body, hasPropertyItem) {
  const tables = body.getTables();
  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    for (let r = 0; r < table.getNumRows(); r++) {
      const row = table.getRow(r);
      for (let c = 0; c < row.getNumCells(); c++) {
        const cell = row.getCell(c);
        if (cell.getText().indexOf('{{財產}}') !== -1) {
          cell.replaceText('\\{\\{財產\\}\\}', '');
          if (!hasPropertyItem) {
            cell.setPaddingTop(0);
            cell.setPaddingBottom(0);
            cell.setPaddingLeft(0);
            cell.setPaddingRight(0);

            // 固定對角線尺寸：寬度 3 cm (≈ 85 pt / 113 px)、高度 0.5 cm (≈ 14 pt / 19 px)
            const widthPt = 120;
            const heightPt = 30;
            const blob = createDiagonalLinePngBlob_(113, 19);

            const para = cell.getNumChildren() > 0
              ? cell.getChild(0).asParagraph()
              : cell.appendParagraph('');
            para.clear();
            const img = para.appendInlineImage(blob);
            img.setWidth(widthPt);
            img.setHeight(heightPt);
          }
        }
      }
    }
  }
}

/**
 * 取得或建立指定專案的輸出歸檔子資料夾（如 115學年度_資訊設備更新）
 * @param {string|number} year
 * @param {string} [fiscalType]
 * @param {string} [shortName]
 * @param {string} [projectId]
 * @returns {GoogleAppsScript.Drive.Folder}
 */
function getOrCreateProjectOutputFolder_(year, fiscalType, shortName, projectId) {
  const rootFolderId = assertConfiguredId_(CONFIG.OUTPUT_FOLDER_ID, 'CONFIG.OUTPUT_FOLDER_ID（輸出歸檔資料夾）');
  const rootFolder = DriveApp.getFolderById(rootFolderId);
  const typeLabel = normalizeFiscalType_(fiscalType);
  const suffix = String(shortName || projectId || '').trim().replace(/[\\/:*?"<>|]/g, '_');
  const folderName = String(year || '').trim() + typeLabel + (suffix ? '_' + suffix : '');

  const existing = rootFolder.getFoldersByName(folderName);
  if (existing.hasNext()) {
    return existing.next();
  }
  return rootFolder.createFolder(folderName);
}

/**
 * 複製範本文件至目標資料夾並開啟 Document 實例
 * @param {string} templateId
 * @param {string} fileName
 * @param {GoogleAppsScript.Drive.Folder} folder
 */
function copyTemplateToFolder_(templateId, fileName, folder) {
  const templateFile = DriveApp.getFileById(templateId);
  const copiedFile = templateFile.makeCopy(fileName, folder);
  const doc = DocumentApp.openById(copiedFile.getId());
  return { file: copiedFile, doc: doc };
}

/**
 * 儲存文件並組裝回傳結果物件
 * @param {GoogleAppsScript.Drive.File} file
 * @param {GoogleAppsScript.Document.Document} doc
 */
function finalizeDocOutput_(file, doc) {
  doc.saveAndClose();
  const fileId = file.getId();
  const url = file.getUrl();
  return {
    fileId: fileId,
    fileName: file.getName(),
    url: url,
    docUrl: url,
    pdfUrl: 'https://docs.google.com/document/d/' + fileId + '/export?format=pdf'
  };
}

/**
 * 跳脫正規表達式特殊字元
 * @param {string} str
 * @returns {string}
 */
function escapeRegExp_(str) {
  return String(str).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * 替換指定容器元素（Body / Header / Footer / TableRow）內的佔位符
 * @param {GoogleAppsScript.Document.Element} element
 * @param {Object} placeholderMap
 */
function replaceElementPlaceholders_(element, placeholderMap) {
  if (!element) {
    return;
  }
  Object.keys(placeholderMap).forEach(function (key) {
    const val = placeholderMap[key] === null || placeholderMap[key] === undefined
      ? ''
      : String(placeholderMap[key]);
    const pattern = escapeRegExp_('{{' + key + '}}');
    element.replaceText(pattern, val);
  });
}

/**
 * 替換整份文件（Body、Header、Footer）的佔位符
 * @param {GoogleAppsScript.Document.Document} doc
 * @param {Object} placeholderMap
 */
function replaceAllPlaceholders_(doc, placeholderMap) {
  replaceElementPlaceholders_(doc.getBody(), placeholderMap);
  replaceElementPlaceholders_(doc.getHeader(), placeholderMap);
  replaceElementPlaceholders_(doc.getFooter(), placeholderMap);
}

/**
 * 尋找範本中的明細列並依資料筆數動態展開 TableRow，支援依指定倍數補齊空白列
 * @param {GoogleAppsScript.Document.Body} body
 * @param {string[]} markerPlaceholders 用於識別明細範本列的佔位符（例如 ['{{名稱}}']）
 * @param {Array<Object>} rowsData
 * @param {number} [padToMultipleOf] 若大於 0，不足該倍數時補齊空白列（例如 6 列維持單頁版面）
 */
function expandTableRows_(body, markerPlaceholders, rowsData, padToMultipleOf) {
  const tables = body.getTables();
  let targetTable = null;
  let templateRowIndex = -1;

  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    for (let r = 0; r < table.getNumRows(); r++) {
      const rowText = table.getRow(r).getText();
      const matched = markerPlaceholders.some(function (marker) {
        return rowText.indexOf(marker) !== -1;
      });
      if (matched) {
        targetTable = table;
        templateRowIndex = r;
        break;
      }
    }
    if (targetTable) {
      break;
    }
  }

  if (!targetTable || templateRowIndex === -1) {
    return false;
  }

  const templateRow = targetTable.getRow(templateRowIndex);
  const specCellIndices = [];
  for (let c = 0; c < templateRow.getNumCells(); c++) {
    if (templateRow.getCell(c).getText().indexOf('{{物品規格}}') !== -1) {
      specCellIndices.push(c);
    }
  }

  const dataCount = rowsData ? rowsData.length : 0;
  const pageSize = padToMultipleOf && padToMultipleOf > 0 ? padToMultipleOf : 0;
  const totalRowCount = pageSize > 0
    ? (dataCount === 0 ? pageSize : Math.ceil(dataCount / pageSize) * pageSize)
    : dataCount;

  if (totalRowCount === 0) {
    templateRow.replaceText('\\{\\{[^}]+\\}\\}', '');
    return true;
  }

  for (let i = 0; i < totalRowCount; i++) {
    const clonedRow = templateRow.copy();
    const insertedRow = targetTable.insertTableRow(templateRowIndex + i, clonedRow);
    if (i < dataCount) {
      replaceElementPlaceholders_(insertedRow, rowsData[i]);
      applySpecFontSize_(insertedRow, specCellIndices, rowsData[i]['物品規格']);
    } else {
      // 補齊空白列：清除所有佔位符文字，保留框線與列高
      insertedRow.replaceText('\\{\\{[^}]+\\}\\}', '');
    }
  }

  // 移除原本的空白範本列
  targetTable.removeRow(templateRowIndex + totalRowCount);
  return true;
}

/**
 * 組裝明細列的標準佔位符映射（含單價與單項複價小計；僅輸出對外「備註」，絕不輸出內部「註解」）
 * @param {Object} item
 * @param {number} seq
 * @param {Object} [extraFields]
 * @returns {Object}
 */
function buildItemDocRowMap_(item, seq, extraFields) {
  const rowMap = {
    '項次': seq,
    '名稱': item.name,
    '物品規格': item.spec,
    '單位': item.unit,
    '數量': item.quantity,
    '單價': formatCurrency_(item.hasActual ? item.actual : item.estimate),
    '估價': formatCurrency_(item.estimate),
    '估價小計': formatCurrency_(item.estimateSubtotal),
    '詢價結果': item.hasActual ? formatCurrency_(item.actual) : '',
    '詢價小計': item.hasActual ? formatCurrency_(item.actualSubtotal) : '',
    '小計': formatCurrency_(item.effectiveAmount),
    '實支小計': formatCurrency_(item.effectiveAmount),
    '實支金額': formatCurrency_(item.effectiveAmount),
    '備註': item.note
  };
  if (extraFields) {
    Object.keys(extraFields).forEach(function (k) {
      rowMap[k] = extraFields[k];
    });
  }
  return rowMap;
}

/**
 * 文件 1：合併列印「支出憑證黏存單」
 * @param {string} requisitionId
 */
function exportVoucherDoc(requisitionId) {
  const templateId = assertConfiguredId_(CONFIG.TEMPLATE_VOUCHER_ID, 'CONFIG.TEMPLATE_VOUCHER_ID（支出憑證黏存單範本）');
  const detail = getRequisitionById(requisitionId);
  const req = detail.requisition;
  const items = detail.items;
  const totals = detail.totals;

  const ss = getSpreadsheet_();
  const budgetSheet = getSheetOrInit_(ss, CONFIG.SHEETS.BUDGET);
  const projectConfig = getProjectConfig_(budgetSheet, req.projectId);

  const folder = getOrCreateRequisitionFolder_(projectConfig, req.requisitionId);
  const timestamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmmss');
  const fileName = '憑證_' + req.requisitionId + '_' + timestamp;

  const copied = copyTemplateToFolder_(templateId, fileName, folder);
  const body = copied.doc.getBody();

  // 判定是否有任一品項有效單價超過財產登記門檻，並處理 {{財產}} 儲存格
  const hasPropertyItem = items.some(function (item) {
    const unitPrice = item.hasActual ? item.actual : item.estimate;
    return unitPrice > CONFIG.PROPERTY_THRESHOLD;
  });
  drawDiagonalLineInPropertyCell_(body, hasPropertyItem);

  // 先展開明細表格列
  const rowMaps = items.map(function (item, idx) {
    return buildItemDocRowMap_(item, idx + 1);
  });
  expandTableRows_(body, ['{{名稱}}', '{{物品規格}}'], rowMaps, CONFIG.MAX_ITEMS_PER_PAGE);

  // 再替換主檔與總計佔位符
  const effectiveTotal = totals.effectiveTotal;
  replaceAllPlaceholders_(copied.doc, {
    '請購單編號': req.requisitionId,
    '專案索引': projectConfig.projectId,
    '計畫簡稱': projectConfig.shortName,
    '所屬年度': projectConfig.year,
    '年度': projectConfig.year,
    '年度制別': projectConfig.yearType,
    '請購日期': formatRocDate_(req.date),
    '工作計畫': req.workPlan,
    '計劃名稱': req.planName || req.expenseCategory || '',
    '用途別': req.planName || req.expenseCategory || '',
    '用途摘要': req.summary,
    '代墊與否': formatAdvancePaymentText_(req.isAdvancePayment),
    '估價總計': formatCurrency_(totals.estimateTotal),
    '詢價總計': formatCurrency_(totals.actualTotal),
    '總金額': formatCurrency_(effectiveTotal),
    '國字大寫': numberToChineseCurrency(effectiveTotal),
    '產出日期': Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd')
  });

  return finalizeDocOutput_(copied.file, copied.doc);
}

/**
 * 將西元日期轉為民國年點分格式（例：2026-12-11 -> 115.12.11）
 * @param {Date|string} val
 * @returns {string}
 */
function formatRocDotDate_(val) {
  if (!val) {
    return '';
  }
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    const rocYear = val.getFullYear() - 1911;
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return rocYear + '.' + m + '.' + d;
  }
  const str = String(val).trim();
  const match = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (match) {
    const rocYear = parseInt(match[1], 10) - 1911;
    const m = String(parseInt(match[2], 10)).padStart(2, '0');
    const d = String(parseInt(match[3], 10)).padStart(2, '0');
    return rocYear + '.' + m + '.' + d;
  }
  return str;
}

/**
 * 安全將多行文字寫入儲存格（空行以單一空白 ' ' 佔位，避免 GAS appendParagraph('') 報錯）
 * 統一 0pt 段落間距、1.15 行距與基準字型字級確保各欄水平對齊，支援首行粗體與分別設定對齊方式
 * @param {GoogleAppsScript.Document.TableCell} cell
 * @param {string[]} lines
 * @param {Object|boolean} [opts]
 */
function writeAlignedLinesToCell(cell, lines, opts) {
  if (!cell) {
    return;
  }
  const options = typeof opts === 'boolean' ? { boldFirstLine: opts } : (opts || {});
  const boldFirstLine = options.boldFirstLine;
  const safeLines = (lines && lines.length > 0) ? lines : ['\u3000'];

  // 擷取範本儲存格原有段落對齊與字體樣式，並以傳入的基準字型/字級鎖定行高一致性
  let templateFontFamily = options.baseFontFamily || '標楷體';
  let templateFontSize = options.baseFontSize || 10;
  let templateColor = null;
  let templateAlignment = null;
  if (cell.getNumChildren() > 0) {
    const firstPara = cell.getChild(0).asParagraph();
    templateAlignment = firstPara.getAlignment();
    const firstText = firstPara.editAsText();
    if (firstText.getText().length > 0) {
      if (!options.baseFontFamily && firstText.getFontFamily(0)) {
        templateFontFamily = firstText.getFontFamily(0);
      }
      if (!options.baseFontSize && firstText.getFontSize(0)) {
        templateFontSize = firstText.getFontSize(0);
      }
      templateColor = firstText.getForegroundColor(0);
    }
  }

  cell.clear();
  cell.setPaddingTop(4);
  cell.setPaddingBottom(4);

  for (let i = 0; i < safeLines.length; i++) {
    const raw = safeLines[i];
    const safeText = (raw !== null && raw !== undefined && String(raw).trim() !== '')
      ? String(raw)
      : '\u3000';

    let para;
    if (i === 0) {
      para = cell.getNumChildren() > 0
        ? cell.getChild(0).asParagraph()
        : cell.appendParagraph(safeText);
      para.setText(safeText);
    } else {
      para = cell.appendParagraph(safeText);
    }

    para.setSpacingBefore(0);
    para.setSpacingAfter(0);
    para.setLineSpacing(1.15);
    if (options.indentOtherLines) {
      const indentPt = typeof options.indentOtherLines === 'number' ? options.indentOtherLines : 14;
      para.setIndentStart(i > 0 ? indentPt : 0);
    } else {
      para.setIndentStart(0);
    }

    if (i === 0 && options.firstLineAlign) {
      para.setAlignment(options.firstLineAlign);
    } else if (i > 0 && options.otherLinesAlign) {
      para.setAlignment(options.otherLinesAlign);
    } else if (templateAlignment) {
      para.setAlignment(templateAlignment);
    }

    const textEl = para.editAsText();
    textEl.setFontFamily(templateFontFamily);
    textEl.setFontSize(templateFontSize);
    if (templateColor) textEl.setForegroundColor(templateColor);
    if (boldFirstLine !== undefined) {
      textEl.setBold(!!(boldFirstLine && i === 0));
    }
  }
}

/**
 * 定位「支出明細表」範本中的主要明細表格與樣板資料列索引
 * @param {GoogleAppsScript.Document.Body} body
 * @returns {{ table: GoogleAppsScript.Document.Table, templateRowIndex: number }}
 */
function findDetailTableAndTemplateRow_(body) {
  const markers = ['{{項目明細}}', '{{計劃名稱}}', '{{名稱1}}', '{{單筆領據總和}}', '{{名稱}}', '{{請購單編號}}'];
  const tables = body.getTables();

  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    for (let r = 0; r < table.getNumRows(); r++) {
      const rowText = table.getRow(r).getText();
      if (markers.some(function (m) { return rowText.indexOf(m) !== -1; })) {
        return { table: table, templateRowIndex: r };
      }
    }
  }

  for (let t = 0; t < tables.length; t++) {
    const table = tables[t];
    if (table.getNumRows() >= 2 && table.getRow(0).getNumCells() >= 8) {
      return { table: table, templateRowIndex: 1 };
    }
  }

  return { table: null, templateRowIndex: -1 };
}

/**
 * 文件 2：合併列印指定專案「支出明細表」
 * @param {string} projectId
 */
function exportDetailReportDoc(projectId) {
  const templateId = assertConfiguredId_(
    CONFIG.TEMPLATE_DETAIL_ID,
    'CONFIG.TEMPLATE_DETAIL_ID（支出明細表範本）'
  );
  const pid = String(projectId || '').trim();
  if (!pid) {
    throw new Error('請指定要產出支出明細表的補助專案。');
  }

  const dashboard = getProjectDashboardData(pid);
  const summary = dashboard.summary;
  const reqs = dashboard.requisitions || [];
  if (reqs.length === 0) {
    throw new Error('該補助專案尚無任何請購單資料，無法產出支出明細表。');
  }

  // 包含正常與已封存單據，依「請購日期」由舊到新升冪排序（同日依請購單編號排序）
  const sortedReqs = reqs.slice().sort(function (a, b) {
    return String(a.date || '').localeCompare(String(b.date || '')) ||
      String(a.requisitionId || '').localeCompare(String(b.requisitionId || ''));
  });

  const folder = getOrCreateProjectOutputFolder_(
    dashboard.year,
    dashboard.yearType,
    dashboard.shortName,
    pid
  );
  const dateStamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
  const fileName = dashboard.year + dashboard.yearType + '_' + (dashboard.shortName || pid) + '_支出明細表_' + dateStamp;

  const copied = copyTemplateToFolder_(templateId, fileName, folder);
  const body = copied.doc.getBody();

  // 先替換全域表頭與表尾佔位符
  replaceAllPlaceholders_(copied.doc, {
    '專案索引': pid,
    '計畫簡稱': dashboard.shortName || '',
    '年度': dashboard.year || '',
    '所屬年度': dashboard.year || '',
    '年度制別': dashboard.fiscalType || '',
    '執行期間': dashboard.periodLabel || '',
    '工作計畫': dashboard.workPlan || '',
    '產出日期': formatRocDate_(new Date()),
    '所有領據總和': formatCurrency_(summary.totalCommitted),
    '核定補助經費': formatCurrency_(summary.totalBudget),
    '補助經費': formatCurrency_(summary.totalBudget),
    '已實支金額': formatCurrency_(summary.actualSpent),
    '預估圈存金額': formatCurrency_(summary.estimatedReserved),
    '總支出金額': formatCurrency_(summary.totalCommitted),
    '總金額': formatCurrency_(summary.totalCommitted),
    '剩餘可用款項': formatCurrency_(summary.remainingBalance),
    '結餘金額': formatCurrency_(summary.remainingBalance),
    '國字大寫': numberToChineseCurrency(summary.totalCommitted)
  });

  // 定位明細表格與樣板列，逐張請購單複製插入並多行對齊填入
  const located = findDetailTableAndTemplateRow_(body);
  if (located.table && located.templateRowIndex !== -1) {
    const table = located.table;
    const tplIdx = located.templateRowIndex;
    const templateRow = table.getRow(tplIdx);

    // 從樣板列第 3 欄（項目欄）擷取基準字型與字級，統一套用至同列 8 欄消除行高落差
    let baseFontFamily = '標楷體';
    let baseFontSize = 10;
    if (templateRow.getNumCells() > 2 && templateRow.getCell(2).getNumChildren() > 0) {
      const refText = templateRow.getCell(2).getChild(0).asParagraph().editAsText();
      if (refText.getText().length > 0) {
        if (refText.getFontFamily(0)) baseFontFamily = refText.getFontFamily(0);
        if (refText.getFontSize(0)) baseFontSize = refText.getFontSize(0);
      }
    }

    sortedReqs.forEach(function (req, idx) {
      const clonedRow = templateRow.copy();
      const insertedRow = table.insertTableRow(tplIdx + idx, clonedRow);
      const items = req.items || [];

      const itemLines = [req.planName || req.summary || ''];
      const qtyLines = [''];
      const unitLines = [''];
      const priceLines = [''];
      const subtotalLines = [formatCurrency_(req.effectiveTotal)];
      const noteLines = [req.isAdvancePayment === '是' ? '代墊' : ''];

      items.forEach(function (item) {
        const specSuffix = item.spec ? ('（' + item.spec + '）') : '';
        itemLines.push('\u3000' + (item.name || '') + specSuffix);
        qtyLines.push(String(item.quantity !== undefined ? item.quantity : ''));
        unitLines.push(item.unit || '');
        const effUnit = item.hasActual ? item.actual : item.estimate;
        priceLines.push(formatCurrency_(effUnit));
        subtotalLines.push(formatCurrency_(item.effectiveAmount));
        noteLines.push(item.note || ''); // 嚴格只輸出對外「備註」，絕不輸出內部「註解」
      });

      const baseOpts = { boldFirstLine: false, baseFontFamily: baseFontFamily, baseFontSize: baseFontSize };
      const numCells = insertedRow.getNumCells();
      if (numCells > 0) writeAlignedLinesToCell(insertedRow.getCell(0), [String(idx + 1)], baseOpts);
      if (numCells > 1) writeAlignedLinesToCell(insertedRow.getCell(1), [formatRocDotDate_(req.date)], baseOpts);
      if (numCells > 2) writeAlignedLinesToCell(insertedRow.getCell(2), itemLines, { boldFirstLine: true, baseFontFamily: baseFontFamily, baseFontSize: baseFontSize, indentOtherLines: 14 });
      if (numCells > 3) writeAlignedLinesToCell(insertedRow.getCell(3), qtyLines, baseOpts);
      if (numCells > 4) writeAlignedLinesToCell(insertedRow.getCell(4), unitLines, baseOpts);
      if (numCells > 5) writeAlignedLinesToCell(insertedRow.getCell(5), priceLines, baseOpts);
      if (numCells > 6) writeAlignedLinesToCell(insertedRow.getCell(6), subtotalLines, {
        boldFirstLine: true,
        baseFontFamily: baseFontFamily,
        baseFontSize: baseFontSize,
        firstLineAlign: DocumentApp.HorizontalAlignment.RIGHT,
        otherLinesAlign: DocumentApp.HorizontalAlignment.LEFT
      });
      if (numCells > 7) writeAlignedLinesToCell(insertedRow.getCell(7), noteLines, baseOpts);
    });

    // 移除原始樣板列
    table.removeRow(tplIdx + sortedReqs.length);
  }

  return finalizeDocOutput_(copied.file, copied.doc);
}

/**
 * 保留儲存格原有段落對齊與字體樣式並更新文字
 * @param {GoogleAppsScript.Document.TableCell} cell
 * @param {string} newText
 */
function updateTableCellTextPreservingStyle_(cell, newText) {
  if (!cell) return;
  const safeText = (newText !== null && newText !== undefined && String(newText) !== '') ? String(newText) : ' ';
  if (cell.getNumChildren() > 0) {
    const para = cell.getChild(0).asParagraph();
    const origAlign = para.getAlignment();
    const origText = para.editAsText();
    const hasChars = origText.getText().length > 0;
    const fontFamily = hasChars ? origText.getFontFamily(0) : null;
    const fontSize = hasChars ? origText.getFontSize(0) : null;
    const isBold = hasChars ? origText.isBold(0) : null;
    const color = hasChars ? origText.getForegroundColor(0) : null;

    para.setText(safeText);
    if (origAlign) para.setAlignment(origAlign);
    const updatedText = para.editAsText();
    if (fontFamily) updatedText.setFontFamily(fontFamily);
    if (fontSize) updatedText.setFontSize(fontSize);
    if (isBold !== null) updatedText.setBold(isBold);
    if (color) updatedText.setForegroundColor(color);
  } else {
    cell.setText(safeText);
  }
}

/**
 * 文件 3：合併列印指定專案「收支結報表」
 * @param {string} projectId
 */
function exportStatementReportDoc(projectId) {
  const templateId = assertConfiguredId_(CONFIG.TEMPLATE_STATEMENT_ID, 'CONFIG.TEMPLATE_STATEMENT_ID（收支結報表範本）');
  const pid = String(projectId || '').trim();
  if (!pid) {
    throw new Error('請指定要產出收支結報表的補助專案。');
  }

  const dashboard = getProjectDashboardData(pid);
  const summary = dashboard.summary;
  const approvedBudget = Number(summary.totalBudget || 0);
  const actualSpent = Number(summary.actualSpent || 0);
  const balance = approvedBudget - actualSpent;

  const rawPeriodType = String(dashboard.yearType || dashboard.fiscalType || '').trim();
  const displayPeriodType = (rawPeriodType === '會計年度') ? '年度' : rawPeriodType;
  const y = parseInt(dashboard.year, 10);
  let scheduleText = dashboard.periodLabel || '';
  if (!isNaN(y)) {
    if (rawPeriodType === '會計年度') {
      scheduleText = y + '年01月01日至' + y + '年12月31日止';
    } else if (rawPeriodType === '學年度') {
      scheduleText = y + '年08月01日至' + (y + 1) + '年07月31日止';
    } else {
      scheduleText = y + '年01月01日至' + y + '年12月31日止';
    }
  }

  const folder = getOrCreateProjectOutputFolder_(
    dashboard.year,
    dashboard.yearType,
    dashboard.shortName,
    pid
  );
  const dateStamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
  const fileName = dashboard.year + '_' + (dashboard.shortName || pid) + '_收支結報表_' + dateStamp;

  const copied = copyTemplateToFolder_(templateId, fileName, folder);

  replaceAllPlaceholders_(copied.doc, {
    '專案索引': pid,
    '計畫簡稱': dashboard.shortName || '',
    '年度': dashboard.year || '',
    '所屬年度': dashboard.year || '',
    '年度制別': displayPeriodType,
    '核定函日期文號': dashboard.approvalDocNumber || '',
    '校長': dashboard.principal || '',
    '計畫期程': scheduleText,
    '執行期間': dashboard.periodLabel || '',
    '工作計畫': dashboard.workPlan || '',
    '產出日期': Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'),
    '請購單筆數': dashboard.requisitions.length,
    '補助總額': formatCurrency_(approvedBudget),
    '核定補助經費': formatCurrency_(approvedBudget),
    '補助經費': formatCurrency_(approvedBudget),
    '補助總額國字大寫': numberToChineseCurrency(approvedBudget),
    '實際支出金額': formatCurrency_(actualSpent),
    '實支總額': formatCurrency_(actualSpent),
    '已實支金額': formatCurrency_(actualSpent),
    '實支總額國字大寫': numberToChineseCurrency(actualSpent),
    '預估圈存金額': formatCurrency_(summary.estimatedReserved),
    '總支出金額': formatCurrency_(summary.totalCommitted),
    '核定補助經費 - 實支金額': formatCurrency_(balance),
    '結餘款項': formatCurrency_(balance),
    '剩餘可用款項': formatCurrency_(summary.remainingBalance),
    '結餘國字大寫': numberToChineseCurrency(balance),
    '國字大寫': numberToChineseCurrency(balance)
  });

  // 同步更新表格「合計」列第 1~5 格金額（核定金額 A、撥付金額 B、實支金額 C、結餘款 D、繳回金額 E）
  const body = copied.doc.getBody();
  const tables = body.getTables();
  const totalValues = [
    formatCurrency_(approvedBudget),
    formatCurrency_(approvedBudget),
    formatCurrency_(actualSpent),
    formatCurrency_(balance),
    formatCurrency_(balance)
  ];
  tables.forEach(function (table) {
    for (let r = 0; r < table.getNumRows(); r++) {
      const row = table.getRow(r);
      if (row.getNumCells() >= 6 && row.getCell(0).getText().trim() === '合計') {
        for (let c = 1; c <= 5; c++) {
          updateTableCellTextPreservingStyle_(row.getCell(c), totalValues[c - 1]);
        }
      }
    }
  });

  return finalizeDocOutput_(copied.file, copied.doc);
}

function exportSettlementReportDoc(projectId) {
  return exportStatementReportDoc(projectId);
}
