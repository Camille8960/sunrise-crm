// CRM → Brevo 自動補名單（2026-12-07）
// 每次 CRM 同步後自動執行：工作表1 裡還沒進過 Brevo 的 email，
// 依「展覽來源」加進 Brevo 的「CRM-展覽名稱」名單（沒有就自動建立）。
// 已經在 Brevo 的聯絡人：只加進名單，不改他原本的資料，也不會解除封鎖／退訂。
// 使用 BrevoSync.gs 裡的 BREVO_API_KEY。

const BREVO_AUTO_DONE_KEY = 'BREVO_AUTO_DONE';     // 已處理過的 email
const BREVO_AUTO_LISTS_KEY = 'BREVO_AUTO_LISTS';   // 名單名稱 -> 名單 id
const BREVO_AUTO_FOLDER = 'CRM 名片';
const BREVO_AUTO_MAX_PER_RUN = 60;                 // 每次最多處理幾筆，避免同步太久
// 特定展覽用自己的 Brevo 資料夾（名單名稱＝資料夾名稱）
const BREVO_AUTO_SPECIAL = { 'Meet Taipei 新創展': 'Meet Taipei 新創展', '花博新創展': 'Meet Taipei 新創展', 'Meet Taipei': 'Meet Taipei 新創展' };

function brevoAutoListName_(expo) {
  let e = String(expo || '').trim();
  if (BREVO_AUTO_SPECIAL[e]) return BREVO_AUTO_SPECIAL[e];
  if (!e || e === '-') e = '未分類';
  if (e === 'AI wave') e = 'AI wave Taiwan';
  if (e === '公會') e = 'Association';
  return 'CRM-' + e;
}

function brevoApi_(path, method, body) {
  const opt = {
    method: method || 'get',
    muteHttpExceptions: true,
    headers: { 'api-key': BREVO_API_KEY, 'accept': 'application/json' }
  };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch('https://api.brevo.com/v3/' + path, opt);
  const txt = res.getContentText();
  let data = null;
  try { data = txt ? JSON.parse(txt) : null; } catch (e) {}
  return { code: res.getResponseCode(), data: data };
}

function brevoAutoListId_(name, lists, props) {
  if (lists[name]) return lists[name];
  // 先找 Brevo 裡有沒有同名名單
  for (let off = 0; off < 1000; off += 50) {
    const r = brevoApi_('contacts/lists?limit=50&offset=' + off);
    const ls = (r.data && r.data.lists) || [];
    for (let i = 0; i < ls.length; i++) if (ls[i].name === name) { lists[name] = ls[i].id; break; }
    if (lists[name] || ls.length < 50) break;
  }
  if (!lists[name]) {
    const special = Object.keys(BREVO_AUTO_SPECIAL).some(function (k) { return BREVO_AUTO_SPECIAL[k] === name; });
    const fname = special ? name : BREVO_AUTO_FOLDER;
    const fkey = special ? '__folder__' + fname : '__folder__';
    let folderId = lists[fkey];
    if (!folderId) {
      for (let off = 0; off < 500 && !folderId; off += 50) {
        const f = brevoApi_('contacts/folders?limit=50&offset=' + off);
        const fs = (f.data && f.data.folders) || [];
        for (let i = 0; i < fs.length; i++) if (fs[i].name === fname) folderId = fs[i].id;
        if (fs.length < 50) break;
      }
      if (!folderId) folderId = brevoApi_('contacts/folders', 'post', { name: fname }).data.id;
      lists[fkey] = folderId;
    }
    const c = brevoApi_('contacts/lists', 'post', { name: name, folderId: folderId });
    if (!c.data || !c.data.id) throw new Error('建立名單失敗：' + name + ' ' + JSON.stringify(c.data));
    lists[name] = c.data.id;
  }
  props.setProperty(BREVO_AUTO_LISTS_KEY, JSON.stringify(lists));
  return lists[name];
}

// 主程式：可以在編輯器手動執行，也會在每次 CRM 同步後自動執行
function syncNewContactsToBrevo(maxPerRun) {
  const max = Number(maxPerRun) || BREVO_AUTO_MAX_PER_RUN;
  const t0 = Date.now();
  const props = PropertiesService.getScriptProperties();
  const done = JSON.parse(props.getProperty(BREVO_AUTO_DONE_KEY) || '{}');
  const lists = JSON.parse(props.getProperty(BREVO_AUTO_LISTS_KEY) || '{}');
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('工作表1').getDataRange().getDisplayValues();
  const h = rows[0];
  const iEmail = h.indexOf('Email'), iName = h.indexOf('姓名'), iCo = h.indexOf('公司'), iExpo = h.indexOf('展覽來源');
  let n = 0, added = 0, created = 0, failed = 0;
  for (let r = 1; r < rows.length && n < max && Date.now() - t0 < 300000; r++) {
    const email = String(rows[r][iEmail] || '').trim().toLowerCase();
    if (!email || email.indexOf('@') < 1) continue;
    const listName = brevoAutoListName_(rows[r][iExpo]);
    const key = email + '|' + listName;
    if (done[key]) continue;
    n++;
    try {
      const listId = brevoAutoListId_(listName, lists, props);
      const attrs = {};
      // 沒有人名就用公司名，Brevo 清單才看得出是哪家公司
      if (rows[r][iName]) attrs.FIRSTNAME = rows[r][iName];
      else if (rows[r][iCo]) attrs.FIRSTNAME = rows[r][iCo];
      if (rows[r][iCo]) attrs.COMPANY_NAME = rows[r][iCo];
      let res = brevoApi_('contacts', 'post', { email: email, attributes: attrs, listIds: [listId] });
      if (res.code === 201 || res.code === 204) { created++; }
      else if (res.code === 400 && res.data && res.data.code === 'duplicate_parameter') {
        res = brevoApi_('contacts/lists/' + listId + '/contacts/add', 'post', { emails: [email] });
        if (res.code >= 300 && !(res.data && /already/i.test(JSON.stringify(res.data)))) throw new Error(JSON.stringify(res.data));
        added++;
      } else { throw new Error(res.code + ' ' + JSON.stringify(res.data)); }
      done[key] = new Date().toISOString().slice(0, 10);
    } catch (e) {
      failed++;
      console.log('Brevo 失敗 ' + email + '：' + e.message);
    }
  }
  props.setProperty(BREVO_AUTO_DONE_KEY, JSON.stringify(done));
  const msg = '新建聯絡人 ' + created + '，加入名單 ' + added + '，失敗 ' + failed;
  console.log(msg);
  return msg;
}

// 大量補匯（例如一次匯入整份展商名單）：在編輯器選這個執行，最多跑 5 分鐘，沒跑完再按一次
function brevoBackfillAll() {
  return syncNewContactsToBrevo(5000);
}

// 一次性修正：Brevo 裡姓名空白的聯絡人，用 CRM 的公司名補上（只補空白的，不蓋掉已有姓名）
// 在編輯器選這個執行，最多跑 5 分鐘，沒跑完再按一次
function brevoFillNamesFromCompany() {
  const props = PropertiesService.getScriptProperties();
  const doneKey = 'BREVO_FILLNAME_DONE';
  const done = JSON.parse(props.getProperty(doneKey) || '{}');
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('工作表1').getDataRange().getDisplayValues();
  const h = rows[0];
  const iEmail = h.indexOf('Email'), iName = h.indexOf('姓名'), iCo = h.indexOf('公司');
  const t0 = Date.now();
  let fixed = 0, skipped = 0, failed = 0, left = 0;
  for (let r = 1; r < rows.length; r++) {
    const email = String(rows[r][iEmail] || '').trim().toLowerCase();
    const co = String(rows[r][iCo] || '').trim();
    if (!email || email.indexOf('@') < 1 || !co || rows[r][iName] || done[email]) continue;
    if (Date.now() - t0 > 300000) { left++; continue; }
    try {
      const g = brevoApi_('contacts/' + encodeURIComponent(email));
      if (g.code === 404) { skipped++; done[email] = 1; continue; }
      const a = (g.data && g.data.attributes) || {};
      if (a.FIRSTNAME || a.LASTNAME) { skipped++; done[email] = 1; continue; }
      const u = brevoApi_('contacts/' + encodeURIComponent(email), 'put', { attributes: { FIRSTNAME: co } });
      if (u.code >= 300) throw new Error(u.code + ' ' + JSON.stringify(u.data));
      fixed++; done[email] = 1;
    } catch (e) { failed++; console.log('補名失敗 ' + email + '：' + e.message); }
  }
  props.setProperty(doneKey, JSON.stringify(done));
  const msg = '補上公司名 ' + fixed + '，原本已有姓名略過 ' + skipped + '，失敗 ' + failed + '，還沒跑到 ' + left;
  console.log(msg);
  return msg;
}
