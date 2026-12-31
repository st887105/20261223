/**
 * 車城國小｜Canva 有溫度的卡片 — GAS 後端（智慧路由：GET=JSONP、POST=text/plain）
 * 版本：v1.2（2026-12-31）教師主控台「檢查重點」
 * 　上一版：v1.1（2026-12-28）全班同時登入、存檔不再排隊等同一把鎖
 * 　上一版：v1.0（2026-12-20）
 *
 * 安裝步驟：
 *  1. 建立 Google 試算表，命名「車城國小｜Canva 有溫度的卡片」
 *  2. 擴充功能 → Apps Script，專案也命名「車城國小｜Canva 有溫度的卡片」，貼上本檔全部內容
 *  3. 執行 setupDatabase()（第一次會要求授權）→ 建好 Students、Config 兩個工作表
 *  4. 到 Config 工作表確認：teacherPwd（教師密碼，建表時隨機產生）、canvaClassUrl（Canva 班級邀請連結）、kpUrl（因材網課程包）、galleryFolder（畫廊資料夾名稱）
 *  5. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
 *  6. 把 Web App 網址貼到 index.html 的 DEFAULT_GAS_URL
 *  ⚠️ 之後改了程式：管理部署作業 → 編輯 → 版本選「新版本」→ 部署（網址不變）
 *
 * 個資：只存「班級＋座號」，不存姓名。
 */

const SYSTEM_NAME = '車城國小｜Canva 有溫度的卡片';
const TOTAL_STEPS = 6;
const XP_PER_STEP = 100;
const MAX_FIELD_LEN = 5000;
const TZ = 'Asia/Taipei';
const BACKEND_VERSION = 'v1.2';
const SAVE_DEADLINE_MS = 60000; // 一次存檔卡超過這個時間就放棄寫入，避免很久以前的內容蓋掉新的

const STUDENT_HEADERS = ['account', 'name', 'step', 'xp', 'completed',
  'photoType', 'sigChoice', 'sigDone', 'toWho', 'cardType', 'line1', 'line2', 'line3', 'galleryDone', 'sendWay', 'q1', 'q2', 'q3', 'q4', 'rubric', 'reflect1', 'reflect2',
  'createdAt', 'updatedAt'];

// 學生可以用 saveProgress 寫入的欄位
const EDITABLE_FIELDS = ['photoType', 'sigChoice', 'sigDone', 'toWho', 'cardType', 'line1', 'line2', 'line3', 'galleryDone', 'sendWay', 'q1', 'q2', 'q3', 'q4', 'rubric', 'reflect1', 'reflect2'];

const CONFIG_DEFAULTS = [
  ['teacherPwd', '', '教師主控台密碼（建表時隨機產生，可修改）'],
  ['minReflectChars', '10', '心得每題最少字數'],
  ['canvaClassUrl', 'https://www.canva.com/', 'Canva 教育版班級邀請連結'],
  ['kpUrl', 'https://adl.edu.tw/', '因材網課程包網址'],
  ['galleryFolder', '老師說的資料夾', '學生作品畫廊要選的資料夾名稱']
];
const PUBLIC_CONFIG_KEYS = ['minReflectChars', 'canvaClassUrl', 'kpUrl', 'galleryFolder']; // teacherPwd 絕不回傳

/* ===================== 路由 ===================== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let result;
  try { result = route(p); } catch (err) { result = errorResult(err); }
  const json = JSON.stringify(result);
  const cb = p.callback;
  if (cb && /^[A-Za-z0-9_]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let result;
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    result = route(data);
  } catch (err) { result = errorResult(err); }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

// 系統忙碌（鎖定逾時、試算表服務逾時）時回 busy，前端會自己等一下再試，不把原始錯誤丟給學生看
function errorResult(err) {
  const msg = String(err && err.message || err);
  if (/鎖定|逾時|lock|timed? ?out|timeout|server error|internal error|內部錯誤|伺服器錯誤|Service (Spreadsheets|error)|服務/i.test(msg)) {
    return { ok: false, busy: true, error: '系統現在比較忙，請稍等一下', detail: msg.slice(0, 200) };
  }
  return { ok: false, error: msg };
}

function route(p) {
  switch (p.action) {
    case 'ping': return { ok: true, version: BACKEND_VERSION };
    case 'getConfig': return { ok: true, config: publicConfig() };
    case 'login': return login(p.cls, p.seat);
    case 'saveProgress': return saveProgress(p);
    case 'getStudents':
      if (!checkPwd(p.pwd)) return { ok: false, error: '教師密碼錯誤' };
      return withChecks(allStudents());
    case 'requestCheck':
      if (!checkPwd(p.pwd)) return { ok: false, error: '教師密碼錯誤' };
      return ckRequest_(getSS(), p.className);
    case 'resetStudent':
      if (!checkPwd(p.pwd)) return { ok: false, error: '教師密碼錯誤' };
      return resetStudent(p.account);
    default: return { ok: false, error: '未知的動作：' + p.action };
  }
}

/* ===================== 試算表工具 ===================== */
function getSS() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('找不到試算表，請先在試算表中執行 setupDatabase()');
  return ss;
}
function studentSheet() {
  const sh = getSS().getSheetByName('Students');
  if (!sh) throw new Error('找不到 Students 工作表，請先執行 setupDatabase()');
  return sh;
}
function headerMap(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const m = {};
  h.forEach((k, i) => { if (k) m[String(k).trim()] = i; });
  return { list: h, map: m };
}
function fmtDate(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v);
}
function now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function rowToStudent(row, hm) {
  const s = {};
  STUDENT_HEADERS.forEach(k => {
    const i = hm.map[k];
    s[k] = i === undefined ? '' : row[i];
  });
  s.account = String(s.account || '');
  s.name = String(s.name || '');
  s.step = Math.max(1, Number(s.step) || 1);
  s.xp = Number(s.xp) || 0;
  s.completed = s.completed === true || String(s.completed).toUpperCase() === 'TRUE';
  STUDENT_HEADERS.forEach(k => { if (['step', 'xp', 'completed'].indexOf(k) < 0 && typeof s[k] !== 'string') s[k] = fmtDate(s[k]); });
  return s;
}
function findRow(sh, hm, account) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const vals = sh.getRange(2, hm.map.account + 1, last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === account) return i + 2;
  return -1;
}
function readStudent(sh, hm, rowNo) {
  return rowToStudent(sh.getRange(rowNo, 1, 1, hm.list.length).getValues()[0], hm);
}
function writeStudent(sh, hm, rowNo, s) {
  const row = hm.list.map(k => {
    if (!k) return '';
    const v = s[k];
    return v === undefined || v === null ? '' : v;
  });
  sh.getRange(rowNo, 1, 1, row.length).setValues([row]);
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* 班級三碼（例：401＝四年一班）＋座號 1～40 → 帳號 401-07 */
function normClass(c) { c = String(c || '').trim(); return /^[1-6][0-9]{2}$/.test(c) ? c : ''; }
function normSeat(s) { const n = Number(String(s || '').trim()); return (n >= 1 && n <= 40 && Math.floor(n) === n) ? n : 0; }
function makeAccount(c, n) { return c + '-' + (n < 10 ? '0' + n : String(n)); }
function makeName(c, n) { return c.charAt(0) + '年' + Number(c.slice(1)) + '班 ' + n + '號'; }
function normAccount(a) { a = String(a || '').trim(); return /^[1-6][0-9]{2}-[0-9]{2}$/.test(a) ? a : ''; }

/* ===================== 設定 ===================== */
function readConfig() {
  const sh = getSS().getSheetByName('Config');
  const cfg = {};
  CONFIG_DEFAULTS.forEach(r => cfg[r[0]] = r[1]);
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) cfg[String(r[0]).trim()] = String(r[1]); });
  return cfg;
}
function publicConfig() {
  const c = readConfig(), out = {};
  PUBLIC_CONFIG_KEYS.forEach(k => out[k] = c[k]);
  return out;
}
function checkPwd(pwd) { return !!pwd && String(pwd) === String(readConfig().teacherPwd); }

/* ===================== 學生 =====================
 * 登入與存檔都「不」使用整個系統共用的鎖。
 * 原因：2026-12-28 拒菸拒檳課堂上，一次存檔卡住 369 秒，因為全班共用一把鎖，後面 160 次登入、存檔全部失敗。
 * 為什麼不用鎖也安全：
 *  1. 每位學生一列，各寫各的列。
 *  2. 新學生先用 appendRow 佔一列（Google 保證不會兩個人佔到同一列），再填入資料；同一帳號同時登入兩次時，以最上面那一列為準。
 *  3. 存檔帶有順序號碼（sid + seq），晚到的舊存檔不會蓋掉新的。
 */
function login(cls, seat) {
  const c = normClass(cls), n = normSeat(seat);
  if (!c) return { ok: false, error: '班級請填三個數字，例如 401（四年一班）' };
  if (!n) return { ok: false, error: '座號請填 1～40' };
  const account = makeAccount(c, n);
  const sh = studentSheet(), hm = headerMap(sh);
  let rowNo = findRow(sh, hm, account);
  if (rowNo < 0) rowNo = createStudent(sh, hm, account, makeName(c, n));
  if (rowNo < 0) return { ok: false, busy: true, error: '系統現在比較忙，請稍等一下' };
  return { ok: true, student: readStudent(sh, hm, rowNo) };
}

function createStudent(sh, hm, account, name) {
  if (sh.getMaxRows() - sh.getLastRow() < 5) addSpareRows(sh);
  // 先用暫時代號佔一列，再把整列設成純文字後填入資料，避免 401-07 這類帳號被當成日期
  const token = 'new_' + Utilities.getUuid();
  sh.appendRow(hm.list.map((k, i) => i === hm.map.account ? token : ''));
  SpreadsheetApp.flush();
  const mine = findRows(sh, hm, token)[0];
  if (!mine) return -1;
  const t = now();
  sh.getRange(mine, 1, 1, hm.list.length).setNumberFormat('@');
  writeStudent(sh, hm, mine, { account: account, name: name, step: 1, xp: 0, completed: false, createdAt: t, updatedAt: t });
  SpreadsheetApp.flush();
  // 同一帳號同時登入兩次：保留最上面那一列，把後面多出來的空白新列清掉（不刪列，避免其他人的列號跑掉）
  const rows = findRows(sh, hm, account);
  for (let i = 1; i < rows.length; i++) {
    const d = readStudent(sh, hm, rows[i]);
    if (d.account.trim().toLowerCase() === account && d.step === 1 && d.xp === 0 && !EDITABLE_FIELDS.some(k => d[k])) {
      sh.getRange(rows[i], 1, 1, hm.list.length).clearContent();
    }
  }
  return rows.length ? rows[0] : -1;
}
function findRows(sh, hm, account) {
  const last = sh.getLastRow(), out = [];
  if (last < 2) return out;
  sh.getRange(2, hm.map.account + 1, last - 1, 1).getValues().forEach((r, i) => {
    if (String(r[0]).trim().toLowerCase() === account) out.push(i + 2);
  });
  return out;
}
function addSpareRows(sh) {
  withLock(() => {
    if (sh.getMaxRows() - sh.getLastRow() >= 5) return;
    const from = sh.getMaxRows();
    sh.insertRowsAfter(from, 100);
    sh.getRange(from + 1, 1, 100, sh.getMaxColumns()).setNumberFormat('@');
  });
}


/* 存檔順序：同一個分頁（sid）每次存檔號碼（seq）+1，記在快取。看過更新的號碼，就不寫舊的。 */
function seqKey(account, p) { return p.sid ? 'seq_' + account + '_' + String(p.sid).slice(0, 40) : ''; }
function newestSeq(key) { try { return Number(CacheService.getScriptCache().get(key)) || 0; } catch (e) { return 0; } }
function noteSeq(key, seq) {
  if (!key || !seq) return;
  try { if (newestSeq(key) < seq) CacheService.getScriptCache().put(key, String(seq), 21600); } catch (e) {}
}

function saveProgress(p) {
  const account = normAccount(p.account);
  if (!account) return { ok: false, error: '帳號格式不對，請重新登入' };
  const started = Date.now();
  const key = seqKey(account, p), seq = Number(p.seq) || 0;
  noteSeq(key, seq);
  const sh = studentSheet(), hm = headerMap(sh);
  const rowNo = findRow(sh, hm, account);
  if (rowNo < 0) return { ok: false, noRow: true, error: '找不到這個班級座號，請重新登入' };
  const s = readStudent(sh, hm, rowNo);
  if (s.account.trim().toLowerCase() !== account) return { ok: false, busy: true, error: '系統現在比較忙，請稍等一下' };
  if (key && seq && newestSeq(key) > seq) return { ok: true, stale: true, student: s }; // 已經有更新的存檔
  if (Date.now() - started > SAVE_DEADLINE_MS) return { ok: false, busy: true, error: '系統現在比較忙，請稍等一下' };
  const step = Math.min(TOTAL_STEPS + 1, Math.max(s.step, Number(p.step) || 1));
  s.step = step;
  s.xp = Math.min(TOTAL_STEPS * XP_PER_STEP, Math.max(s.xp, Number(p.xp) || 0)); // 只升不降，保護既有分數
  s.completed = step > TOTAL_STEPS;
  const f = p.fields || {};
  EDITABLE_FIELDS.forEach(k => {
    if (f[k] === undefined || f[k] === null) return;
    s[k] = String(f[k]).slice(0, MAX_FIELD_LEN);
  });
  s.updatedAt = now();
  writeStudent(sh, hm, rowNo, s);
  SpreadsheetApp.flush(); // 確定寫進試算表才回報成功
  return { ok: true, student: s };
}


function allStudents() {
  const sh = studentSheet(), hm = headerMap(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, hm.list.length).getValues()
    .filter(r => r[hm.map.account] && !/^new_/.test(String(r[hm.map.account])))
    .map(r => rowToStudent(r, hm))
    .filter((s, i, a) => a.findIndex(x => x.account.trim().toLowerCase() === s.account.trim().toLowerCase()) === i);
}

function resetStudent(account) {
  account = normAccount(account);
  if (!account) return { ok: false, error: '帳號格式不對' };
  return withLock(() => {
    const sh = studentSheet(), hm = headerMap(sh);
    const rowNo = findRow(sh, hm, account);
    if (rowNo < 0) return { ok: false, error: '找不到這個班級座號' };
    const old = readStudent(sh, hm, rowNo);
    writeStudent(sh, hm, rowNo, { account: old.account, name: old.name, step: 1, xp: 0, completed: false, createdAt: old.createdAt, updatedAt: now() });
    return { ok: true, student: readStudent(sh, hm, rowNo) };
  });
}

/* ===================== 一鍵建表 ===================== */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());

  let st = ss.getSheetByName('Students');
  if (!st) st = ss.insertSheet('Students');
  if (st.getLastColumn() === 0) {
    st.getRange(1, 1, 1, STUDENT_HEADERS.length).setValues([STUDENT_HEADERS]);
  } else {
    const have = st.getRange(1, 1, 1, st.getLastColumn()).getValues()[0].map(String);
    const missing = STUDENT_HEADERS.filter(h => have.indexOf(h) < 0);
    if (missing.length) st.getRange(1, have.length + 1, 1, missing.length).setValues([missing]);
  }
  st.setFrozenRows(1);
  // 全部設為純文字，避免「401-07」或「3/4」被試算表自動轉成日期
  st.getRange(1, 1, st.getMaxRows(), st.getMaxColumns()).setNumberFormat('@');

  let cf = ss.getSheetByName('Config');
  if (!cf) cf = ss.insertSheet('Config');
  cf.getRange(1, 1, 1, 3).setValues([['key', 'value', 'note']]);
  const keys = cf.getLastRow() > 1 ? cf.getRange(2, 1, cf.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
  // 教師密碼第一次建表時隨機產生 6 位數，之後可直接在 Config 修改
  const add = CONFIG_DEFAULTS.filter(r => keys.indexOf(r[0]) < 0)
    .map(r => r[0] === 'teacherPwd' ? [r[0], String(Math.floor(100000 + Math.random() * 900000)), r[2]] : r);
  if (add.length) cf.getRange(cf.getLastRow() + 1, 1, add.length, 3).setValues(add);
  cf.setFrozenRows(1);

  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(def);

  const msg = '✅ 資料庫建置完成！\n\n1. 到 Config 工作表確認 teacherPwd（教師密碼，已隨機產生）、canvaClassUrl（Canva 班級邀請連結）、kpUrl（因材網課程包）、galleryFolder（畫廊資料夾名稱）\n2. 接著部署為網頁應用程式（執行身分：我／存取權：所有人）';
  Logger.log(msg);
  try { ss.toast('資料庫建置完成，請看 Config 工作表', SYSTEM_NAME, 8); } catch (e) {}
}

/* ===================== 檢查重點 v1.0（2026-12-31）=====================
 * 三個分頁：學習單檢查（Claude 或老師寫的重點）、檢查申請（請 Claude 細看）、檢查規則（老師可以自己改的提醒）
 * 只有帶教師密碼的 getStudents、requestCheck 會用到，學生登入、存檔都不經過這裡，也不使用學生存檔的鎖。
 */
const CK_REVIEW = '學習單檢查', CK_REQUEST = '檢查申請', CK_RULES = '檢查規則';
const CK_REVIEW_HEADERS = ['帳號', '姓名', '班級', '分類', '重點', '要補寫', '依據存檔時間', '檢查日期', '寫的人', '作答指紋'];
const CK_REQUEST_HEADERS = ['申請時間', '班級', '狀態', '完成時間', '檢查人數', '說明'];
function ckRows_(ss, name) { // 分頁還沒建立時回空的，不影響主控台
  try {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    const v = sh.getDataRange().getDisplayValues(), h = v[0].map(x => x.trim());
    return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => { if (k) o[k] = r[j]; }); return o; });
  } catch (e) { return []; }
}
function ckSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name, ss.getNumSheets());
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function ckFp_(s, fields) { // 作答內容的指紋：只重新存檔、內容沒變時不會變
  const t = fields.map(k => String(s[k] === undefined || s[k] === null ? '' : typeof s[k] === 'object' ? JSON.stringify(s[k]) : s[k]).replace(/"_(updated|complete)":[^,}]*,?/g, '')).join('\u001f');
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, t, Utilities.Charset.UTF_8).slice(0, 6).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function ckTime_(t) { // 9:08 和 09:08 視為同一時間
  const m = String(t || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})(?:\D+(\d{1,2}):(\d{2}))?/);
  return m ? m.slice(1).map(x => ('0' + (x || 0)).slice(-2)).join('') : '';
}
function ckState_(ss) {
  const out = { waiting: [], last: null };
  ckRows_(ss, CK_REQUEST).forEach(r => {
    if (r['狀態'] === '等待中') out.waiting.push({ at: r['申請時間'], className: r['班級'] });
    else if (r['狀態'] === '已完成') out.last = { at: r['完成時間'], className: r['班級'], note: r['檢查人數'] ? '看了 ' + r['檢查人數'] + ' 人' : '' };
  });
  return out;
}
/* getStudents 多回傳的內容；students 每一筆會加上 fp */
function ckExtras_(ss, students, keyName, timeName, fields) {
  const by = {};
  students.forEach(s => { s.fp = ckFp_(s, fields); by[String(s[keyName]).trim().toLowerCase()] = s; });
  const reviews = ckRows_(ss, CK_REVIEW);
  reviews.forEach(r => { // 新寫的重點還沒有指紋：存檔時間對得上就補上去
    const s = by[String(r['帳號'] || '').trim().toLowerCase()];
    if (!s || r['作答指紋'] || !r['依據存檔時間'] || ckTime_(r['依據存檔時間']) !== ckTime_(s[timeName])) return;
    r['作答指紋'] = s.fp;
    try { ss.getSheetByName(CK_REVIEW).getRange(r._row, CK_REVIEW_HEADERS.length).setNumberFormat('@').setValue(s.fp); } catch (e) {}
  });
  return { reviews: reviews, checkRequest: ckState_(ss), checkRules: ckRows_(ss, CK_RULES) };
}
/* 請 Claude 細看：只記一筆，不會自動開始 */
function ckRequest_(ss, className) {
  const cls = String(className || '').trim();
  if (!/^[\w\u4E00-\u9FFF-]{0,10}$/.test(cls)) return { ok: false, success: false, error: '班級格式錯誤', message: '班級格式錯誤' };
  const lock = LockService.getDocumentLock(); // 和學生存檔的鎖分開
  if (lock && !lock.tryLock(5000)) return { ok: false, success: false, error: '系統忙碌，請再按一次', message: '系統忙碌，請再按一次' };
  try {
    if (!ckState_(ss).waiting.some(w => !w.className || w.className === cls)) {
      const sh = ckSheet_(ss, CK_REQUEST, CK_REQUEST_HEADERS), row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, CK_REQUEST_HEADERS.length).setNumberFormat('@').setValues([[Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm'), cls, '等待中', '', '', '']]);
      SpreadsheetApp.flush();
    }
    return { ok: true, success: true, checkRequest: ckState_(ss) };
  } finally { if (lock) lock.releaseLock(); }
}
/* 老師直接在「學習單檢查」改分類、重點、要補寫時，記下是老師寫的；指紋清空，下次打開主控台再補 */
function ckOnEdit_(e, sheetName, keyName, timeName) {
  try {
    const rg = e.range, sh = rg.getSheet();
    if (sh.getName() !== CK_REVIEW || rg.getColumn() > 6 || rg.getLastColumn() < 4) return;
    const v = e.source.getSheetByName(sheetName).getDataRange().getDisplayValues(), k = v[0].indexOf(keyName), t = v[0].indexOf(timeName), saved = {};
    v.slice(1).forEach(r => { const a = String(r[k]).trim().toLowerCase(); if (a && !(a in saved)) saved[a] = r[t]; });
    for (let i = Math.max(rg.getRow(), 2); i <= rg.getLastRow(); i++) {
      const acc = String(sh.getRange(i, 1).getDisplayValue()).trim().toLowerCase();
      if (acc) sh.getRange(i, 7, 1, 4).setNumberFormat('@').setValues([[saved[acc] || '', Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'), '老師', '']]);
    }
  } catch (err) { console.error(err); }
}
function withChecks(list) { return Object.assign({ ok: true, data: list }, ckExtras_(getSS(), list, 'account', 'updatedAt', EDITABLE_FIELDS)); }
function onEdit(e) { ckOnEdit_(e, 'Students', 'account', 'updatedAt'); }
