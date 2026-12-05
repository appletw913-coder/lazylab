/**
 * AI 偷懶研究所｜會員站後端（Google Apps Script）
 *
 * 安裝：
 * 1. 新建一個 Google 試算表 → 擴充功能 → Apps Script，貼上本檔全部內容。
 * 2. 執行一次 setup()（第一次會要求授權）。它會建立所有工作表，並在「設定」表產生管理密碼。
 * 3. 部署 → 新增部署 → 類型「網頁應用程式」→ 執行身分：我 → 存取權：所有人 → 部署。
 * 4. 把網址（.../exec）貼到 index.html 與 admin.html 最上方的 API_URL。
 */

const SHEETS = {
  Leads: ['時間', '姓名', 'Email', 'IG', '想要的系統', '來源'],
  Consults: ['時間', '姓名', '公司', 'Email', 'LINE 或電話', '系統', '需求說明', '預算', '狀態', '備註'],
  CourseSignups: ['時間', '課程', '姓名', 'Email', 'LINE 或電話', '人數', '狀態'],
  Members: ['Email', '姓名', '密碼雜湊', '鹽', '到期日', '狀態', '建立時間', '備註'],
  Sessions: ['Token', 'Email', '到期'],
  Content: ['ID', '標題', '分類', '摘要', '內容', '連結', '僅會員', '排序', '更新時間'],
  Freebies: ['關鍵字', '標題', '內容'],
  Products: ['ID', '名稱', '解決的痛點', '方案', '價格文字', '排序', '上架'],
  Courses: ['ID', '課程名稱', '日期', '地點', '價格文字', '名額', '說明', '開放報名'],
  Settings: ['鍵', '值', '說明']
};

const DEFAULT_SETTINGS = [
  ['ADMIN_PASSWORD', '', '後台登入密碼（setup 時自動產生，可自行修改）'],
  ['ADMIN_EMAIL', '', '有新諮詢、報名時通知這個信箱（留空就用部署者信箱）'],
  ['SITE_URL', '', '前台網址，寫進寄出的信裡'],
  ['PLAN_NAME', '偷懶會員', '月訂閱方案名稱'],
  ['PLAN_PRICE', 'NT$299 / 月', '月訂閱價格文字'],
  ['PLAN_PAY_URL', '', '付款連結（綠界定期定額等），留空則顯示「私訊開通」'],
  ['BRAND', 'AI 偷懶研究所', '寄信署名']
];

/* ---------------- 安裝 ---------------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(name => {
    let sh = findSheet_(ss, name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SHEETS[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold').setBackground('#FFD84D');
    }
  });
  const st = findSheet_(ss, 'Settings');
  if (st.getLastRow() === 1) {
    DEFAULT_SETTINGS.forEach(r => st.appendRow(r));
    const pw = randomString_(12);
    setSetting_('ADMIN_PASSWORD', pw);
    setSetting_('ADMIN_EMAIL', Session.getEffectiveUser().getEmail());
    Logger.log('後台管理密碼：' + pw);
  }
  const fb = findSheet_(ss, 'Freebies');
  if (fb.getLastRow() === 1) {
    [['打卡', '打卡系統提示詞', '把你的打卡系統需求寫在這裡，由後台修改。'],
     ['會議', '會議記錄提示詞', '由後台修改。'],
     ['客服', 'LINE AI 客服提示詞', '由後台修改。'],
     ['庫存', '庫存盤點提示詞', '由後台修改。'],
     ['履歷', '履歷篩選提示詞', '由後台修改。'],
     ['提醒', '到期提醒提示詞', '由後台修改。']].forEach(r => fb.appendRow(r));
  }
  const d = findSheet_(ss, 'Sheet1') || findSheet_(ss, '工作表1');
  if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
}

/* ---------------- 入口 ---------------- */
function doGet() {
  return json_({ ok: true, msg: 'AI 偷懶研究所 API 運作中' });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: '格式錯誤' }); }
  const a = String(body.action || '');
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      switch (a) {
        case 'public': return json_(publicData_());
        case 'lead': return json_(lead_(body));
        case 'consult': return json_(consult_(body));
        case 'course': return json_(courseSignup_(body));
        case 'login': return json_(login_(body));
        case 'content': return json_(memberContent_(body));
        case 'logout': return json_(logout_(body));
        default:
          if (a.indexOf('admin_') === 0) return json_(admin_(a, body));
          return json_({ ok: false, error: '未知的動作' });
      }
    } finally { lock.releaseLock(); }
  } catch (err) {
    return json_({ ok: false, error: '系統忙碌，請稍後再試' });
  }
}

/* ---------------- 前台 ---------------- */
function publicData_() {
  const products = rows_('Products').filter(r => String(r['上架']).toUpperCase() !== 'FALSE' && r['上架'] !== '否')
    .sort((x, y) => (+x['排序'] || 99) - (+y['排序'] || 99))
    .map(r => ({ id: r['ID'], name: r['名稱'], pain: r['解決的痛點'], plan: r['方案'], price: r['價格文字'] }));
  const courses = rows_('Courses').filter(r => String(r['開放報名']).toUpperCase() !== 'FALSE' && r['開放報名'] !== '否')
    .map(r => ({ id: r['ID'], name: r['課程名稱'], date: fmtDate_(r['日期']), place: r['地點'], price: r['價格文字'], seats: r['名額'], desc: r['說明'] }));
  const preview = rows_('Content').filter(r => String(r['僅會員']).toUpperCase() !== 'FALSE' && r['僅會員'] !== '否')
    .sort((x, y) => (+x['排序'] || 99) - (+y['排序'] || 99)).slice(0, 6)
    .map(r => ({ title: r['標題'], cat: r['分類'], summary: r['摘要'] }));
  return {
    ok: true, products, courses, preview,
    plan: { name: getSetting_('PLAN_NAME'), price: getSetting_('PLAN_PRICE'), payUrl: getSetting_('PLAN_PAY_URL') }
  };
}

function lead_(b) {
  const name = clean_(b.name, 40), email = cleanEmail_(b.email);
  if (!name || !email) return { ok: false, error: '請填姓名和正確的 Email' };
  if (tooMany_('lead:' + email)) return { ok: false, error: '剛剛已經送出過了，請到信箱收信' };
  const key = clean_(b.key, 10);
  sheet_('Leads').appendRow([new Date(), name, email, clean_(b.ig, 40), key, clean_(b.src, 40)]);
  const fb = rows_('Freebies').find(r => r['關鍵字'] === key) || rows_('Freebies')[0];
  if (fb) {
    const brand = getSetting_('BRAND') || 'AI 偷懶研究所';
    MailApp.sendEmail({
      to: email,
      subject: '【' + brand + '】' + fb['標題'],
      body: name + ' 你好：\n\n這是你要的「' + fb['標題'] + '」。\n\n' + fb['內容'] +
        '\n\n想直接請我們幫你做一套？回覆這封信，或到 ' + (getSetting_('SITE_URL') || '我們的網站') + ' 填寫諮詢。\n\n' + brand,
      name: brand
    });
  }
  return { ok: true };
}

function consult_(b) {
  const name = clean_(b.name, 40), email = cleanEmail_(b.email), contact = clean_(b.contact, 60);
  if (!name || (!email && !contact)) return { ok: false, error: '請留姓名，以及 Email 或 LINE／電話' };
  if (tooMany_('consult:' + (email || contact))) return { ok: false, error: '剛剛已經送出過了，我們會盡快聯絡你' };
  const row = [new Date(), name, clean_(b.company, 60), email, contact, clean_(b.system, 30), clean_(b.need, 1000), clean_(b.budget, 30), '新諮詢', ''];
  sheet_('Consults').appendRow(row);
  notifyAdmin_('新的接案諮詢：' + name, row.join('\n'));
  return { ok: true };
}

function courseSignup_(b) {
  const name = clean_(b.name, 40), email = cleanEmail_(b.email);
  if (!name || !email) return { ok: false, error: '請填姓名和正確的 Email' };
  const course = rows_('Courses').find(r => String(r['ID']) === String(b.courseId));
  if (!course) return { ok: false, error: '找不到這堂課' };
  const row = [new Date(), course['課程名稱'], name, email, clean_(b.contact, 60), Math.max(1, Math.min(20, +b.qty || 1)), '待確認'];
  sheet_('CourseSignups').appendRow(row);
  notifyAdmin_('新的課程報名：' + course['課程名稱'], row.join('\n'));
  return { ok: true };
}

function login_(b) {
  const email = cleanEmail_(b.email), pw = String(b.password || '');
  if (!email || !pw) return { ok: false, error: '請輸入 Email 和密碼' };
  if (tooMany_('login:' + email, 8)) return { ok: false, error: '嘗試太多次，請 10 分鐘後再試' };
  const m = rows_('Members').find(r => String(r['Email']).toLowerCase() === email);
  if (!m || hash_(pw, m['鹽']) !== m['密碼雜湊']) return { ok: false, error: 'Email 或密碼不正確' };
  if (m['狀態'] === '停用') return { ok: false, error: '帳號已停用，請聯絡我們' };
  if (m['到期日'] && new Date(m['到期日']) < startOfToday_()) return { ok: false, error: '會員已到期（' + fmtDate_(m['到期日']) + '），續訂後即可登入' };
  const token = Utilities.getUuid();
  const exp = new Date(Date.now() + 30 * 864e5);
  sheet_('Sessions').appendRow([token, email, exp]);
  return { ok: true, token, name: m['姓名'], expires: fmtDate_(m['到期日']) };
}

function memberContent_(b) {
  const s = session_(b.token);
  if (!s) return { ok: false, error: '請重新登入', relogin: true };
  const items = rows_('Content').sort((x, y) => (+x['排序'] || 99) - (+y['排序'] || 99))
    .map(r => ({ id: r['ID'], title: r['標題'], cat: r['分類'], summary: r['摘要'], body: r['內容'], link: r['連結'], updated: fmtDate_(r['更新時間']) }));
  return { ok: true, items };
}

function logout_(b) {
  const sh = sheet_('Sessions'), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === b.token) sh.deleteRow(i + 1);
  return { ok: true };
}

/* ---------------- 後台 ---------------- */
function admin_(a, b) {
  if (a === 'admin_login') {
    if (tooMany_('adminlogin', 6)) return { ok: false, error: '嘗試太多次，請 10 分鐘後再試' };
    if (!b.password || b.password !== getSetting_('ADMIN_PASSWORD')) return { ok: false, error: '密碼不正確' };
    const t = Utilities.getUuid();
    CacheService.getScriptCache().put('adm:' + t, '1', 21600);
    return { ok: true, token: t };
  }
  if (!CacheService.getScriptCache().get('adm:' + b.token)) return { ok: false, error: '請重新登入', relogin: true };

  switch (a) {
    case 'admin_list': {
      const name = String(b.sheet);
      if (!SHEETS[name] || name === 'Sessions') return { ok: false, error: '沒有這張表' };
      let data = rows_(name);
      if (name === 'Members') data = data.map(r => { delete r['密碼雜湊']; delete r['鹽']; return r; });
      if (name === 'Settings') data = data.map(r => r['鍵'] === 'ADMIN_PASSWORD' ? Object.assign({}, r, { '值': '••••••' }) : r);
      return { ok: true, headers: SHEETS[name].filter(h => h !== '密碼雜湊' && h !== '鹽'), rows: data.reverse() };
    }
    case 'admin_add_member': {
      const email = cleanEmail_(b.email), name = clean_(b.name, 40), months = Math.max(1, Math.min(24, +b.months || 1));
      if (!email) return { ok: false, error: 'Email 不正確' };
      const sh = sheet_('Members'), v = sh.getDataRange().getValues();
      const pw = randomString_(8), salt = randomString_(12);
      let idx = -1;
      for (let i = 1; i < v.length; i++) if (String(v[i][0]).toLowerCase() === email) idx = i;
      const base = idx > 0 && v[idx][4] && new Date(v[idx][4]) > new Date() ? new Date(v[idx][4]) : startOfToday_();
      const exp = new Date(base); exp.setMonth(exp.getMonth() + months);
      if (idx > 0) {
        sh.getRange(idx + 1, 2, 1, 6).setValues([[name || v[idx][1], hash_(pw, salt), salt, exp, '啟用', v[idx][6]]]);
      } else {
        sh.appendRow([email, name, hash_(pw, salt), salt, exp, '啟用', new Date(), clean_(b.note, 100)]);
      }
      const brand = getSetting_('BRAND') || 'AI 偷懶研究所';
      MailApp.sendEmail({
        to: email, name: brand,
        subject: '【' + brand + '】會員開通通知',
        body: (name || '') + ' 你好：\n\n你的會員已開通，到期日 ' + fmtDate_(exp) + '。\n\n登入網址：' + (getSetting_('SITE_URL') || '') +
          '#member\n帳號：' + email + '\n密碼：' + pw + '\n\n請妥善保存，忘記密碼請回信給我們重設。\n\n' + brand
      });
      return { ok: true, expires: fmtDate_(exp) };
    }
    case 'admin_member_status': {
      const sh = sheet_('Members'), v = sh.getDataRange().getValues();
      for (let i = 1; i < v.length; i++) if (String(v[i][0]).toLowerCase() === cleanEmail_(b.email)) {
        sh.getRange(i + 1, 6).setValue(b.status === '停用' ? '停用' : '啟用');
        return { ok: true };
      }
      return { ok: false, error: '找不到會員' };
    }
    case 'admin_save': {
      const name = String(b.sheet);
      if (['Content', 'Products', 'Courses', 'Freebies', 'Settings', 'Consults', 'CourseSignups'].indexOf(name) < 0) return { ok: false, error: '這張表不能從後台改' };
      const headers = SHEETS[name], sh = sheet_(name), row = b.row || {};
      const keyCol = headers[0];
      if (name === 'Content') row['更新時間'] = new Date();
      if ((name === 'Content' || name === 'Products' || name === 'Courses') && !row[keyCol]) row[keyCol] = 'x' + Date.now().toString(36);
      if (name === 'Settings' && row['鍵'] === 'ADMIN_PASSWORD' && row['值'] === '••••••') return { ok: true };
      const v = sh.getDataRange().getValues();
      const values = headers.map(h => row[h] === undefined ? '' : row[h]);
      for (let i = 1; i < v.length; i++) {
        const same = (name === 'Consults' || name === 'CourseSignups')
          ? new Date(v[i][0]).getTime() === new Date(row[keyCol]).getTime()
          : String(v[i][0]) === String(row[keyCol]);
        if (same) {
          if (name === 'Consults' || name === 'CourseSignups') values[0] = v[i][0];
          sh.getRange(i + 1, 1, 1, headers.length).setValues([values]);
          return { ok: true };
        }
      }
      if (name === 'Consults' || name === 'CourseSignups') return { ok: false, error: '找不到這筆資料' };
      sh.appendRow(values);
      return { ok: true };
    }
    case 'admin_delete': {
      const name = String(b.sheet);
      if (['Content', 'Products', 'Courses', 'Freebies'].indexOf(name) < 0) return { ok: false, error: '這張表不能刪除' };
      const sh = sheet_(name), v = sh.getDataRange().getValues();
      for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(b.key)) { sh.deleteRow(i + 1); return { ok: true }; }
      return { ok: false, error: '找不到這筆資料' };
    }
  }
  return { ok: false, error: '未知的後台動作' };
}

/* ---------------- 工具 ---------------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findSheet_(ss, n) { return ss.getSheets().filter(function (x) { return x.getName() === n; })[0] || null; }
function sheet_(n) { return findSheet_(SpreadsheetApp.getActive(), n); }
function rows_(n) {
  const sh = sheet_(n); if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(), h = v.shift();
  return v.filter(r => r.join('') !== '').map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i] instanceof Date ? r[i].toISOString() : r[i]); return o; });
}
function getSetting_(k) { const r = rows_('Settings').find(x => x['鍵'] === k); return r ? String(r['值']) : ''; }
function setSetting_(k, val) {
  const sh = sheet_('Settings'), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === k) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.appendRow([k, val, '']);
}
function session_(t) {
  if (!t) return null;
  const s = rows_('Sessions').find(r => r['Token'] === t);
  if (!s || new Date(s['到期']) < new Date()) return null;
  const m = rows_('Members').find(r => String(r['Email']).toLowerCase() === String(s['Email']).toLowerCase());
  if (!m || m['狀態'] === '停用' || (m['到期日'] && new Date(m['到期日']) < startOfToday_())) return null;
  return s;
}
function clean_(s, n) { return String(s || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 200); }
function cleanEmail_(s) { const e = String(s || '').trim().toLowerCase(); return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e) ? e.slice(0, 120) : ''; }
function hash_(pw, salt) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8);
  return raw.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function randomString_(n) {
  const c = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789'; let s = '';
  for (let i = 0; i < n; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}
function tooMany_(key, limit) {
  const c = CacheService.getScriptCache(), n = +(c.get('rl:' + key) || 0);
  if (n >= (limit || 3)) return true;
  c.put('rl:' + key, String(n + 1), 600);
  return false;
}
function notifyAdmin_(subject, body) {
  const to = getSetting_('ADMIN_EMAIL') || Session.getEffectiveUser().getEmail();
  if (to) MailApp.sendEmail(to, '【' + (getSetting_('BRAND') || 'AI 偷懶研究所') + '】' + subject, body);
}
function startOfToday_() { const d = new Date(); d.setHours(0, 0, 0, 0); return d; }
function fmtDate_(d) { if (!d) return ''; const x = new Date(d); return isNaN(x) ? String(d) : Utilities.formatDate(x, 'Asia/Taipei', 'yyyy/MM/dd'); }
