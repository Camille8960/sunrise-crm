// 昇揚CRM 同步後端（Apps Script，綁定在「昇揚CRM」試算表）
// 2026-12-07 修正：
//  1. 同時同步時不會再產生重複列（加鎖＋一次寫入）
//  2. 電話開頭是 + 不會再變成 #ERROR!（整張表用純文字格式寫入）
//  3. 手機上改的資料以「更新時間」較新的為準，不會被舊資料蓋掉
//  4. 刪除的客戶會真的從表格移除，不會再被加回來
//  5. 建檔時間保留原本的，不會每次同步都被改掉
//  7. 刪除紀錄存在後端，手機與電腦都會跟著刪，不會被加回來
//  8. 同步完自動把新客戶加進 Brevo（BrevoAuto.gs）
//  6. 保留 O 欄（BrevoSync.gs 寫的 Brevo 同步狀態），同步時不會被清掉

const SHEET_NAME = '工作表1';
const EDM_SHEET_NAME = 'EDM版本';
const HEADER = ['id','姓名','職稱','公司','Email','電話','國家','產品','展覽來源','狀態','已發EDM','備註','建檔時間','更新時間'];

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function str_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return fmtTime_(v);
  return String(v);
}

// 把日期統一成「2026/12/7 下午 1:53:08」這種台灣格式
function fmtTime_(d) {
  return d.toLocaleString('zh-TW', { timeZone: 'Asia/Taipei' });
}

// 修正之前被存成英文長格式的建檔時間（Mon Dec 07 2026 13:53:08 GMT+0800 ...）
function fixCreated_(v) {
  const s = str_(v);
  if (/GMT[+-]\d{4}/.test(s)) {
    const d = new Date(s.replace(/\s*\(.*\)\s*$/, ''));
    if (!isNaN(d.getTime())) return fmtTime_(d);
  }
  return s;
}

function getDeletedIds_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('DELETED_IDS') || '[]'); } catch (e) { return []; }
}
function saveDeletedIds_(ids) {
  PropertiesService.getScriptProperties().setProperty('DELETED_IDS', JSON.stringify(ids.slice(-3000)));
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ===== 同步客戶資料 =====
  if (data.action === 'sync') {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const sheet = ss.getSheetByName(SHEET_NAME);
      const rows = sheet.getDataRange().getValues();
      const syncHeader = rows.length ? str_(rows[0][14]) : '';
      const syncCol = {};    // id -> O 欄 Brevo 同步狀態
      const existing = {};   // id -> row（同一個 id 只留一筆，順便清掉舊的重複列）
      const order = [];
      rows.slice(1).forEach(function (r) {
        const id = str_(r[0]).trim();
        if (!id) return;
        const row = HEADER.map(function (_, i) { return str_(r[i]); });
        row[0] = id;
        row[12] = fixCreated_(r[12]);
        if (!existing[id]) order.push(id);
        if (str_(r[14])) syncCol[id] = str_(r[14]);
        const old = existing[id];
        if (!old || Number(row[13] || 0) >= Number(old[13] || 0)) existing[id] = row;
      });

      // 刪除：記在後端，之後任何一台裝置再送上來都不會被加回去
      const deleted = {};
      getDeletedIds_().concat(data.deletedIds || []).forEach(function (id) { deleted[str_(id)] = true; delete existing[str_(id)]; });
      saveDeletedIds_(Object.keys(deleted));

      // 新增／更新：較新的（更新時間較大）才覆蓋
      (data.contacts || []).forEach(function (c) {
        const id = str_(c.id).trim();
        if (!id || deleted[id]) return;
        const old = existing[id];
        const upd = Number(c.updated || 0);
        if (old && Number(old[13] || 0) > upd) return;
        const created = old && old[12] ? fixCreated_(old[12])
          : (c.created ? new Date(Number(c.created)).toLocaleString('zh-TW', { timeZone: 'Asia/Taipei' }) : '');
        existing[id] = [id, str_(c.name), str_(c.title), str_(c.company), str_(c.email), str_(c.phone), str_(c.country),
          str_(c.product), str_(c.expo), str_(c.status || 'new'), c.edmSent ? '是' : '否', str_(c.notes), created, String(upd || (old ? old[13] : '') || '')];
        if (!old) order.push(id);
      });

      const out = [HEADER.concat([syncHeader])];
      order.forEach(function (id) { if (existing[id]) out.push(existing[id].concat([syncCol[id] || ''])); });

      sheet.clearContents();
      const range = sheet.getRange(1, 1, out.length, HEADER.length + 1);
      range.setNumberFormat('@');   // 純文字，+886… 不會被當成公式
      range.setValues(out);
      SpreadsheetApp.flush();
      var syncCount = out.length - 1;
    } finally {
      lock.releaseLock();
    }
    // 新客戶自動加進 Brevo「CRM-展覽名稱」名單（BrevoAuto.gs）
    let brevo = '';
    try { brevo = syncNewContactsToBrevo(); } catch (err) { brevo = '失敗：' + err.message; }
    return json_({ ok: true, count: syncCount, brevo: brevo });
  }

  // ===== 同步 EDM 版本 =====
  if (data.action === 'syncEdm') {
    let edmSheet = ss.getSheetByName(EDM_SHEET_NAME);
    if (!edmSheet) edmSheet = ss.insertSheet(EDM_SHEET_NAME);
    const out = [['id','name','desc','html','updated']];
    (data.templates || []).forEach(function (t) {
      out.push([str_(t.id), str_(t.name), str_(t.desc), str_(t.html), str_(t.updated)]);
    });
    edmSheet.clearContents();
    const range = edmSheet.getRange(1, 1, out.length, 5);
    range.setNumberFormat('@');
    range.setValues(out);
    return json_({ ok: true });
  }

  // ===== 載入 EDM 版本 =====
  if (data.action === 'loadEdm') {
    const edmSheet = ss.getSheetByName(EDM_SHEET_NAME);
    if (!edmSheet) return json_({ ok: true, templates: [] });
    const rows = edmSheet.getDataRange().getValues();
    if (rows.length < 2) return json_({ ok: true, templates: [] });
    const templates = rows.slice(1).filter(function (r) { return r[0]; }).map(function (r) {
      return { id: str_(r[0]), name: r[1], desc: r[2], html: r[3], updated: r[4] };
    });
    return json_({ ok: true, templates: templates });
  }

  return json_({ ok: false, error: 'unknown action' });
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  const rows = sheet.getDataRange().getDisplayValues();   // 一律回傳文字，id 不會變成數字
  return json_({ ok: true, rows: rows, deletedIds: getDeletedIds_() });
}
