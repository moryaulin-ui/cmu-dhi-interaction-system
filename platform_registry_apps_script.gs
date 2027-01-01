/**
 * 旗山醫院-藥劑科教學組｜中藥局資料庫平台 — 試算表雙向維護 Apps Script
 * 適用分頁名稱：「平台網站登錄表」
 * 欄位順序（10 欄）：id | 名稱 | 網址 | 分類 | 簡介 | 圖示 | 排序 | 啟用 | 更新時間 | 維護者
 *
 * 安全設計：
 * - 讀取（doGet）：公開唯讀 JSON，供 portal.html 載入卡片牆。
 * - 寫回（doPost）：必須驗證管理碼（ADMIN_CODE），請於「專案設定 → 指令碼屬性」設定 ADMIN_CODE，
 *   切勿寫死於前端程式碼。
 */

const SHEET_NAME = '平台網站登錄表';
const HEADERS = ['id', '名稱', '網址', '分類', '簡介', '圖示', '排序', '啟用', '更新時間', '維護者'];
const BUILTIN_IDS = {
  builtin_dhi: true,
  builtin_pharmacopoeia: true,
  builtin_herb_atlas: true,
  builtin_yibian: true
};

/**
 * 試算表開啟時加入初始化選單
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏥 中藥局資料庫平台')
    .addItem('初始化「平台網站登錄表」與 4 個內建站', 'initRegistrySheet')
    .addToUi();
}

/**
 * 建立分頁、標題列與 4 個預設核心網站（防重複）
 */
function initRegistrySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#d1fae5');
    sh.setFrozenRows(1);
  }
  const existingIds = getExistingIdMap_(sh);
  const ts = formatNow_();
  const seeds = [
    ['builtin_dhi', '中西藥交互作用查詢', './index.html', '交互作用', 'v10.59 五庫整合 5,163 配對、機轉簡述與標籤、分類下拉、26 項工具箱與協作儀表板。', '💊', 1, true, ts, '藥劑科教學組'],
    ['builtin_pharmacopoeia', '臺灣中藥典第五版', './pharmacopoeia.html', '典籍法規', '885 筆完整收錄：各論 412、濃縮製劑 24、基準方 200、名稱基原更新 169、毒劇 24 與 56 項鑑定通則。', '📖', 2, true, ts, '藥劑科教學組'],
    ['builtin_herb_atlas', '中藥材外觀與圖鑑資料庫', './herb_atlas.html', '圖鑑辨識', '408 筆藥材與 1,253 張高解析飲片實拍圖，支援多來源與七維度篩選。', '🌿', 3, true, ts, '藥劑科教學組'],
    ['builtin_yibian', '醫砭中醫資料庫查詢系統', './yibian_db.html', '中醫文獻', '9 大分類 12,819 筆詞條與 2,350 條禁忌症評估規則，支援收藏與僅看有圖。', '📜', 4, true, ts, '藥劑科教學組']
  ];
  seeds.forEach(function(row) {
    if (!existingIds[row[0]]) sh.appendRow(row);
  });
}

/**
 * 公開唯讀讀取：GET ?action=list
 */
function doGet(e) {
  try {
    const sh = ensureSheet_();
    const values = sh.getDataRange().getValues();
    const sites = [];
    for (let i = 1; i < values.length; i++) {
      const r = values[i];
      if (!r[0] || !r[1]) continue;
      sites.push({
        id: String(r[0]).trim(),
        name: String(r[1]).trim(),
        url: String(r[2] || '').trim(),
        category: String(r[3] || '外部資源').trim(),
        desc: String(r[4] || '').trim(),
        icon: String(r[5] || '🌐').trim(),
        order: Number(r[6]) || 50,
        enabled: r[7] === true || String(r[7]).toUpperCase() === 'TRUE' || String(r[7]) === '啟用',
        updatedAt: formatCellTime_(r[8]),
        maintainer: String(r[9] || '').trim()
      });
    }
    return jsonResponse_({ ok: true, count: sites.length, updatedAt: formatNow_(), sites: sites });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

/**
 * 寫回維護：POST JSON { action: 'upsert'|'toggle'|'delete', adminCode, site }
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expectedCode = PropertiesService.getScriptProperties().getProperty('ADMIN_CODE');
    if (!expectedCode) {
      return jsonResponse_({ ok: false, error: '尚未於指令碼屬性設定 ADMIN_CODE' });
    }
    if (!body.adminCode || String(body.adminCode).trim() !== String(expectedCode).trim()) {
      return jsonResponse_({ ok: false, error: '管理碼錯誤，拒絕寫入' });
    }

    const action = String(body.action || '').trim();
    const site = body.site || {};
    const sh = ensureSheet_();
    const values = sh.getDataRange().getValues();
    const ts = formatNow_();

    if (action === 'delete') {
      const id = String(site.id || '').trim();
      if (!id) return jsonResponse_({ ok: false, error: '缺少網站 id' });
      if (BUILTIN_IDS[id]) return jsonResponse_({ ok: false, error: '內建 4 站不可刪除，僅可停用' });
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]).trim() === id) {
          sh.deleteRow(i + 1);
          return jsonResponse_({ ok: true, action: 'delete', id: id, updatedAt: ts });
        }
      }
      return jsonResponse_({ ok: false, error: '找不到指定網站 id' });
    }

    if (action === 'toggle') {
      const id = String(site.id || '').trim();
      if (!id) return jsonResponse_({ ok: false, error: '缺少網站 id' });
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]).trim() === id) {
          const nextEnabled = Boolean(site.enabled);
          sh.getRange(i + 1, 8, 1, 2).setValues([[nextEnabled, ts]]);
          return jsonResponse_({ ok: true, action: 'toggle', id: id, enabled: nextEnabled, updatedAt: ts });
        }
      }
      return jsonResponse_({ ok: false, error: '找不到指定網站 id' });
    }

    if (action === 'upsert') {
      const name = String(site.name || '').trim();
      const url = String(site.url || '').trim();
      if (!name || !url) return jsonResponse_({ ok: false, error: '名稱與網址為必填' });
      if (!/^(?:https?:\/\/|\.\/|\/)/i.test(url)) {
        return jsonResponse_({ ok: false, error: '網址格式不合法，僅允許 https://、http:// 或 ./ 相對路徑' });
      }
      const id = String(site.id || ('custom_' + Date.now())).trim();
      const rowData = [
        id,
        name,
        url,
        String(site.category || '外部資源').trim(),
        String(site.desc || '').trim(),
        String(site.icon || '🌐').trim(),
        Number(site.order) || 50,
        site.enabled !== false,
        ts,
        String(site.maintainer || '藥劑科教學組').trim()
      ];

      let targetRow = -1;
      for (let i = 1; i < values.length; i++) {
        const rowId = String(values[i][0]).trim();
        const rowUrl = String(values[i][2] || '').trim().toLowerCase();
        if (rowId === id) {
          targetRow = i + 1;
          break;
        }
        if (rowUrl === url.toLowerCase() && rowId !== id) {
          return jsonResponse_({ ok: false, error: '重複網址：該網址已存在於登錄表' });
        }
      }

      if (targetRow !== -1) {
        sh.getRange(targetRow, 1, 1, HEADERS.length).setValues([rowData]);
      } else {
        sh.appendRow(rowData);
      }
      return jsonResponse_({ ok: true, action: 'upsert', id: id, updatedAt: ts });
    }

    return jsonResponse_({ ok: false, error: '不支援的操作類型：' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function ensureSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    initRegistrySheet();
    sh = ss.getSheetByName(SHEET_NAME);
  }
  return sh;
}

function getExistingIdMap_(sh) {
  const map = {};
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0]) map[String(vals[i][0]).trim()] = true;
  }
  return map;
}

function formatNow_() {
  return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
}

function formatCellTime_(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  return String(val);
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
