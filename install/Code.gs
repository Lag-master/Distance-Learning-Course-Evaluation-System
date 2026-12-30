/**
 * 公開版(通用安裝版)
 * 遠距教學評核查詢系統(Google Apps Script)— 單一資料總表版
 * 放在「控制檔」的 擴充功能 → Apps Script。控制檔的連結不要給任何人,權限不可設為「編輯者」;
 * 學院人員只用網頁網址 + 帳密查詢,管理員用管理員帳號在網頁上傳評核表。
 */

/* =====================================================================
 * ★★ 學校設定區:換成自己學校時,只需要改這一區 ★★
 *    改完按上方「儲存」(磁碟圖示),再到「部署 → 管理部署作業」更新版本即可生效。
 *    其他設定(網站標題、公告、輪播、學期日期、帳號)都在試算表裡改,不用改程式。
 * ===================================================================== */

// 學院(單位)清單與排列順序:篩選選單與查詢結果依此排序;「初始化帳號表」會替每個學院建立一個帳號
// 名稱要和評核資料裡「學院名稱」欄的寫法一致(不一致的可在「學院對照」表補上)
const COLLEGE_ORDER = ['文學院', '理學院', '工學院', '管理學院', '社會科學院', '教育學院', '通識教育中心'];

// 學院名稱對照的預設內容(第一次建立「學院對照」表時寫入;之後直接改試算表)
// 每列:[資料中的學院名稱, 歸屬學院, 歸屬方式(直接/依系所), 備註]
const COLLEGE_MAP_SEED = [
  ['不分院', '', '依系所', '依「系所對照」歸屬,例如跨領域學程 → 指定的學院']
];
// 內建的學院別名:{ '舊名稱': '帳號表上的學院名稱' }(「學院對照」表沒寫到時才使用)
const BUILTIN_COLLEGE_ALIAS = {};
// 系所歸屬的預設內容(第一次建立「系所對照」表時寫入):[系所名稱, 歸屬學院, 備註]
const DEPT_MAP_SEED = [];
// 系所更名的預設內容(第一次建立「系所更名對照」表時寫入):[舊系所名稱, 新系所名稱, 備註]
const DEPT_RENAME_SEED = [];

// 課程代碼長度(最短, 最長):上傳檢查會提醒長度不符的代碼
const CODE_LEN = [10, 11];
// 可追溯的最早學年(早於此視為可疑)
const YEAR_MIN = 107;
// 評核結果自此學年學期起才必填;更早的學期空白只列為「可疑」
const RESULT_FROM = { y: 107, t: '2' };
// 優良獎勵條件:評核結果、校評量分數下限、填答率下限、連續符合次數
const AWARD_RULE = { result: 'A+', score: 4.3, rate: 0.5, times: 2 };

/* ============================ 設定區結束 ============================ */

const ADMIN_ROLE = '管理員';      // 「帳號」表 A 欄填此值 = 管理員帳號(可上傳資料、可看全部)

const ACCOUNT_SHEET = '帳號';
const DATA_SHEET = '資料總表';
const STAGING_SHEET = '匯入區';
const COLLEGE_MAP_SHEET = '學院對照';
const DEPT_MAP_SHEET = '系所對照';
const DEPT_RENAME_SHEET = '系所更名對照';   // 同一開課單位更名(舊名稱 → 新名稱),優良獎勵判斷「開課單位是否變動」時視為相同
const DATA_HEADERS = ['學年','學期','教學型態','課程名稱','課程代碼','歸屬學院','原學院名稱','系所名稱','授課教師','評核結果','評核備註','審查意見','匯入時間','手動修改欄位','同課序號','校評量','填答率'];
const COL = { year:0, term:1, mode:2, name:3, code:4, college:5, orig:6, dept:7, teacher:8, result:9, rnote:10, comment:11, at:12, manual:13, seq:14, score:15, rate:16 };
// 管理員可在網頁上編輯的欄位(欄名 → 欄位位置)。被手動改過的欄位,之後重傳評核表也不會被覆蓋
const EDITABLE = { '教學型態':2, '課程名稱':3, '系所名稱':7, '授課教師':8, '評核結果':9, '評核備註':10, '審查意見':11, '歸屬學院':5 };
const RESULT_ORDER = ['A+','A','B','免評','未繳交'];
const TERM_ORDER = { '1':1, '2':2, '暑1':3, '暑2':4 };
const MAX_FAILS = 5;
const LOCK_SECONDS = 900;
const SESSION_SECONDS = 6 * 3600;
const IDLE_SECONDS = 3600 + 600;   // 學院帳號沒有操作時,登入保留的時間(網頁在 1 小時就會先登出)
const MAX_ROWS = 2000;

/* ============ 管理員選單(在控制檔使用) ============ */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('評核系統')
    .addSubMenu(ui.createMenu('👤 帳號管理')
      .addItem('新增學院帳號', 'addCollege')
      .addItem('新增管理員帳號', 'addAdmin')
      .addItem('設定/重設「選取列」的密碼', 'setPasswordForSelectedRow')
      .addSeparator()
      .addItem('⚠ 初始化「帳號」表(只在第一次使用,會清空!)', 'initAccountSheet'))
    .addSubMenu(ui.createMenu('📂 資料管理')
      .addItem('建立「資料總表」與對照表(可重複執行)', 'initDataSheets')
      .addItem('匯入「匯入區」資料(備用:貼上方式)', 'importStagingMenu')
      .addItem('重新計算歸屬學院', 'rerouteAll')
      .addSeparator()
      .addItem('⚠ 刪除某學年/學期資料', 'deleteTerm'))
    .addSubMenu(ui.createMenu('🌐 網站設定')
      .addItem('建立「設定」「公告」「輪播」「學期日期」表(也可補上新欄位)', 'initSiteSheets')
      .addItem('記錄部署版本(每次部署後執行)', 'recordDeployVersion'))
    .addSeparator()
    .addItem('✅ 檢查設定', 'checkSetup')
    .addItem('🎨 美化所有工作表/更新使用說明', 'beautifySheets')
    .addToUi();
}

/** 只允許從試算表選單執行:網頁(google.script.run)呼叫時,getUi() 會丟出錯誤而中止,避免外部人士觸發管理功能 */
function menuGuard_() { SpreadsheetApp.getUi(); bumpRev_(); }

/* ============ 加速:同一次請求內的重複讀取共用、跨請求的結果暫存 ============
 * MEMO_  :同一次執行內,同一張對照表只讀一次
 * 結果暫存:查詢、優良獎勵、課程對照的結果暫存 10 分鐘;任何寫入(網頁操作、選單、管理員直接改試算表)都會讓暫存失效 */
let MEMO_ = {};
function memo_(k, f) { if (!(k in MEMO_)) MEMO_[k] = f(); return MEMO_[k]; }
function bumpRev_() {
  MEMO_ = {};
  try { PropertiesService.getScriptProperties().setProperty('DATA_REV', String(Date.now()) + Math.random().toString(36).slice(2, 6)); } catch (e) {}
}
function dataRev_() { try { return PropertiesService.getScriptProperties().getProperty('DATA_REV') || '0'; } catch (e) { return '0'; } }
/** 管理員直接在試算表修改內容時(簡易觸發器),讓網頁的暫存失效 */
function onEdit(e) { if (e && e.range && typeof e.range.getSheet === 'function') bumpRev_(); }   // 網頁無法傳入真正的 Range,避免被外部呼叫來清暫存
function cacheKey_(parts) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, parts.join('\u0001'), Utilities.Charset.UTF_8);
  return 'r:' + d.map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}
/** CacheService 單筆上限約 100KB,大結果切塊存放 */
function cacheGetBig_(k) {
  try {
    const c = CacheService.getScriptCache(), h = c.get(k);
    if (!h || !/^\d+$/.test(String(h))) return null;
    const n = Number(h), ks = [];
    for (let i = 0; i < n; i++) ks.push(k + '#' + i);
    const m = c.getAll(ks);
    let str = '';
    for (let i = 0; i < n; i++) { const part = m[k + '#' + i]; if (part == null) return null; str += part; }
    return JSON.parse(str);
  } catch (e) { return null; }
}
function cachePutBig_(k, obj, ttl) {
  try {
    const str = JSON.stringify(obj);
    if (str.length > 600000) return false;          // 太大的結果寫入暫存反而慢,直接不存
    const size = 30000, parts = {};
    let n = 0;
    for (let i = 0; i < str.length; i += size) parts[k + '#' + (n++)] = str.slice(i, i + size);
    const c = CacheService.getScriptCache();
    c.putAll(parts, ttl || 600);
    c.put(k, String(n), ttl || 600);
    return true;
  } catch (e) { return false; }
}
function cached_(parts, fn) {
  const k = cacheKey_([dataRev_(), APP_VERSION].concat(parts));
  const hit = cacheGetBig_(k);
  if (hit) return hit;
  const r = fn();
  cachePutBig_(k, r);
  return r;
}

/** 寫入試算表前的防護:以 = + - @ 開頭的文字會被當成公式,加上「'」強制為純文字(數字不受影響) */
function safeCell_(v) {
  return typeof v === 'string' && /^[=+\-@]/.test(v) && !/^[+\-]?\d+(\.\d+)?$/.test(v) ? "'" + v : v;
}
function safeRow_(r) { return r.map(safeCell_); }

let SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.getActiveSpreadsheet()); }   // 同一次執行只取一次

function accountSheet_() {
  const sh = ss_().getSheetByName(ACCOUNT_SHEET);
  if (!sh) throw new Error('找不到「帳號」工作表,請先執行「初始化帳號表」');
  return sh;
}

function initAccountSheet() {
  menuGuard_();
  const ui = SpreadsheetApp.getUi();
  const ss = ss_();
  const old = ss.getSheetByName(ACCOUNT_SHEET);
  if (old && old.getLastRow() > 1) {
    const r = ui.alert('⚠ 「帳號」表已有資料', '重新初始化會清空所有帳號與密碼,無法復原。確定要繼續嗎?', ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
  }
  const sh = old || ss.insertSheet(ACCOUNT_SHEET);
  sh.clear();
  sh.getRange(1, 1, 1, 5).setValues([['學院','帳號','密碼雜湊(勿動)','鹽(勿動)','備註']]).setFontWeight('bold');
  const names = COLLEGE_ORDER.concat([ADMIN_ROLE]);
  sh.getRange(2, 1, names.length, 1).setValues(names.map(c => [c]));
  sh.setFrozenRows(1);
  try { applySheetStyles_(); } catch (e) {}
  ui.alert('已建立。請在 B 欄為每一列填寫「帳號」(自訂、不可重複),再逐列「設定密碼」。\n「管理員」那一列的帳號,用來登入網頁上傳資料。');
}

function addAccountRow_(name, user, isAdmin) {
  const ui = SpreadsheetApp.getUi();
  const sh = accountSheet_();
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
  if (!isAdmin && rows.some(x => String(x[0]).trim() === name)) { ui.alert('「' + name + '」已經存在'); return false; }
  if (rows.some(x => String(x[1]).trim().toLowerCase() === user.toLowerCase())) { ui.alert('帳號「' + user + '」已被使用'); return false; }
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 2).setValues([[name, user]]);
  sh.setActiveRange(sh.getRange(r, 1));
  return true;
}

function prompt_(msg) {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt(msg, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? r.getResponseText().trim() : null;
}

/** 新增學院帳號:名稱須與資料來源的「學院名稱」一致(或在「學院對照」加別名) */
function addCollege() {
  menuGuard_();
  const name = prompt_('新學院/單位名稱(例如:通識教育中心)');
  if (!name) return;
  if (name === ADMIN_ROLE) { SpreadsheetApp.getUi().alert('請改用「新增管理員帳號」'); return; }
  const user = prompt_('登入帳號(英文小寫,不可與現有帳號重複)');
  if (!user) return;
  if (addAccountRow_(name, user, false))
    SpreadsheetApp.getUi().alert('已新增「' + name + '」。最後一步:此列已被選取,請執行「設定/重設「選取列」的密碼」。');
}

function addAdmin() {
  menuGuard_();
  const user = prompt_('管理員登入帳號(英文小寫)');
  if (!user) return;
  if (addAccountRow_(ADMIN_ROLE, user, true))
    SpreadsheetApp.getUi().alert('已新增管理員帳號。請執行「設定/重設「選取列」的密碼」。');
}

function setPasswordForSelectedRow() {
  menuGuard_();
  const ui = SpreadsheetApp.getUi();
  const sh = accountSheet_();
  const r = sh.getActiveRange().getRow();
  if (r < 2 || sh.getSheetName() !== ACCOUNT_SHEET) { ui.alert('請在「帳號」表中先點選某一列'); return; }
  if (!String(sh.getRange(r, 2).getValue()).trim()) { ui.alert('請先在 B 欄填寫此列的帳號'); return; }
  const pw = prompt_('設定「' + sh.getRange(r, 1).getValue() + '」的密碼(至少 ' + PW_MIN + ' 碼,可以全部用數字)');
  if (pw === null) return;
  if (pw.length < PW_MIN) { ui.alert('密碼至少 ' + PW_MIN + ' 碼'); return; }
  const salt = Utilities.getUuid();
  sh.getRange(r, 3).setValue(hash_(salt, pw));
  sh.getRange(r, 4).setValue(salt);
  unlock_(String(sh.getRange(r, 2).getValue()).trim());   // 重設密碼時一起解除鎖定
  ui.alert('已設定。密碼只存雜湊值,之後無法查看,只能重設;請自行把帳密交給對方。');
}

function checkSetup() {
  menuGuard_();
  const msgs = [], seen = {};
  const sh = accountSheet_();
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
  const accts = {};
  let admins = 0;
  rows.forEach((x, i) => {
    if (!x[0]) return;
    const tag = '第' + (i + 2) + '列(' + x[0] + ')';
    if (String(x[0]).trim() === ADMIN_ROLE) admins++; else accts[String(x[0]).trim()] = 1;
    if (!x[1]) msgs.push(tag + ':未填帳號');
    else if (seen[String(x[1]).toLowerCase()]) msgs.push(tag + ':帳號重複');
    seen[String(x[1]).toLowerCase()] = 1;
    if (!x[2]) msgs.push(tag + ':未設定密碼');
  });
  if (!admins) msgs.push('沒有管理員帳號(「帳號」表 A 欄填「管理員」),將無法在網頁上傳資料');
  const d = ss_().getSheetByName(DATA_SHEET);
  if (!d) msgs.push('尚未建立「資料總表」,請執行「建立資料總表與對照表」');
  else {
    ensureDataSheet_();
    if (d.getRange(1, 1, 1, DATA_HEADERS.length).getValues()[0].join() !== DATA_HEADERS.join()) msgs.push('「資料總表」第 1 列標題與標準格式不同');
    const data = readData_(d);
    const un = data.filter(r => String(r[COL.code]).trim() && !String(r[COL.college]).trim()).length;
    if (un) msgs.push('有 ' + un + ' 筆資料尚未歸屬任何學院(只有管理員看得到),請看「學院對照/系所對照」後執行「重新計算歸屬學院」');
    const noAcct = {};
    data.forEach(r => { const c = String(r[COL.college]).trim(); if (c && !accts[c]) noAcct[c] = 1; });
    Object.keys(noAcct).forEach(c => msgs.push('「' + c + '」有資料但沒有帳號,該單位無法登入查詢'));
  }
  const tsh = ss_().getSheetByName(TERM_SHEET);
  if (!tsh) msgs.push('尚未建立「學期日期」表(目前依常見學期制自動推算:8/1 與 2/1 開學),可執行「建立「設定」「公告」「輪播」「學期日期」表」');
  else {
    const now = Date.now(), T = termTable_();
    if (!T.some(x => x.s <= now && now < x.e)) msgs.push('「學期日期」表沒有任何一列涵蓋今天,請補上本學期的起訖日期');
    tsh.getRange(2, 1, Math.max(1, tsh.getLastRow() - 1), 4).getValues().forEach((r, i) => {
      const s = toDate_(r[2]), e = toDate_(r[3]);
      if (s && e && e < s) msgs.push('「學期日期」第 ' + (i + 2) + ' 列:結束日早於開始日');
      if ((r[2] || r[3]) && !normTermCell_(r[1])) msgs.push('「學期日期」第 ' + (i + 2) + ' 列:學期請填 1、2、暑1 或 暑2');
    });
  }
  const ctNow = currentTerm_();
  SpreadsheetApp.getUi().alert((msgs.length ? msgs.join('\n') : '全部正常 ✔') + '\n\nℹ 目前學期判斷為:' + termLabel_(ctNow.y, ctNow.t));
}

/* ============ 資料表初始化 ============ */

function styleHeader_(sh, n) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function ensureDataSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.getRange(1, 1, 1, DATA_HEADERS.length).setValues([DATA_HEADERS]);
    styleHeader_(sh, DATA_HEADERS.length);
  } else {
    // 舊版資料總表欄數較少:補上缺少的標題(「手動修改欄位」「同課序號」),既有資料不受影響
    const cur = sh.getRange(1, 1, 1, DATA_HEADERS.length).getValues()[0];
    DATA_HEADERS.forEach((t, j) => {
      if (String(cur[j]).trim() !== t && String(cur[j]).trim() === '') { const c = sh.getRange(1, j + 1); c.setValue(t); c.setFontWeight('bold'); }
    });
  }
  return sh;
}

/** 讀取資料總表所有資料列(一律補齊成 DATA_HEADERS.length 欄) */
function readData_(sh) {
  if (sh && sh.getName && sh.getName() === DATA_SHEET) return memo_('data', () => readDataRaw_(sh));
  return readDataRaw_(sh);
}
function readDataRaw_(sh) {
  const n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1) return [];
  const nc = Math.min(sh.getLastColumn(), DATA_HEADERS.length);
  return sh.getRange(2, 1, n, nc).getValues().map(r => { while (r.length < DATA_HEADERS.length) r.push(''); return r; });
}

/** 資料識別:學年|學期|課程代碼;同一學期同一代碼開第 2 次以上時加上「#序號」(第 1 筆不加,與舊資料相容) */
function seqOf_(r) { const n = Number(String(r[COL.seq] == null ? '' : r[COL.seq]).trim()); return n > 1 ? n : 1; }
function recKey_(r) { const n = seqOf_(r); return String(r[COL.year]).trim() + '|' + String(r[COL.term]).trim() + '|' + String(r[COL.code]).trim() + (n > 1 ? '#' + n : ''); }

/** 寫入時加鎖,避免兩個人同時匯入/編輯而互相覆蓋 */
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('系統忙碌中(可能有其他人正在匯入或編輯資料),請稍候 30 秒再試一次');
  MEMO_ = {};
  try { return fn(); } finally { bumpRev_(); lock.releaseLock(); }   // 寫入後讓暫存失效(只寫一次設定值,省時間)
}

/* ============ 復原(像 Gmail 的「復原」) ============
 * 網頁上的編輯動作執行前,先記下會被改到的設定表(課程銜接/對照排除/教師變動確認/課程停開)與那一筆資料。
 * 動作完成後回傳 undo 代號,10 秒內按「復原」即還原成動作前的樣子。
 * 若這段時間有人又改了同樣的地方,為避免蓋掉別人的修改,會拒絕復原。 */
const UNDO_TTL = 300;
function undoSheets_() { return [LINK_SHEET, NOLINK_SHEET, TCHG_SHEET, STOP_SHEET]; }
function snapCell_(x) { return x instanceof Date ? Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : x; }
function snapSheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) return null;
  const n = sh.getLastRow(), c = sh.getLastColumn();
  if (n <= 1 || !c) return null;                 // 只有標題列 = 沒有資料,與不存在視為相同
  return { n: n, c: c, v: n && c ? sh.getRange(1, 1, n, c).getValues().map(r => r.map(snapCell_)) : [] };
}
function snapState_(rn, names) {
  const o = { s: {} };
  (names || undoSheets_()).forEach(n => { o.s[n] = snapSheet_(n); });
  if (rn) o.d = { rn: rn, row: ss_().getSheetByName(DATA_SHEET).getRange(rn, 1, 1, DATA_HEADERS.length).getValues()[0].map(snapCell_) };
  return o;
}
function snapSig_(o) { return cacheKey_([JSON.stringify(o)]); }
/** names = 這個動作會改到的設定表(只記這幾張,減少讀取);key = 會改到的那筆資料 */
function withUndo_(key, names, fn) {
  return withLock_(() => {
    let rn = 0;
    if (key) { const h = findRow_(ss_().getSheetByName(DATA_SHEET), key); if (h) { rn = h.rn; HIT_ = { key: key, hit: h }; } }
    const before = snapState_(rn, names);
    let r;
    try { r = fn(); } finally { HIT_ = null; }
    try {
      if (r && typeof r === 'object' && !Array.isArray(r)) {
        const id = 'u:' + Utilities.getUuid();
        if (cachePutBig_(id, { b: before, sig: snapSig_(snapState_(rn, names)), at: Date.now() }, UNDO_TTL)) r.undo = id;
      }
    } catch (e) {}
    return r;
  });
}
function restoreSheet_(name, snap) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { if (!snap) return; sh = ss_().insertSheet(name); }
  const n = sh.getLastRow(), c = sh.getLastColumn();
  if (!snap) { if (n > 1 && c) sh.getRange(2, 1, n - 1, c).clearContent(); return; }
  if (n && c) sh.getRange(1, 1, n, c).clearContent();
  if (snap.v.length) sh.getRange(1, 1, snap.n, snap.c).setValues(snap.v.map(safeRow_));   // 還原時文字不會被當成公式
}
/** 管理員專用:復原剛才的動作。ids 可一次給多個(依序由最後一個往前還原) */
function undoAction(token, ids) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  ids = [].concat(ids || []).filter(x => /^u:[\w-]+$/.test(String(x)));
  if (!ids.length) throw new Error('沒有可復原的動作');
  return withLock_(() => {
    const L = ids.map(cacheGetBig_);
    if (L.some(u => !u)) throw new Error('已超過可復原的時間,請手動修改');
    for (let i = L.length - 1; i >= 0; i--) {
      const u = L[i], rn = u.b.d ? u.b.d.rn : 0, names = Object.keys(u.b.s);
      if (snapSig_(snapState_(rn, names)) !== u.sig) throw new Error('這段時間資料已被其他人或其他動作修改,為避免蓋掉別人的修改,無法自動復原,請手動調整');
      names.forEach(n => restoreSheet_(n, u.b.s[n]));
      if (u.b.d) ss_().getSheetByName(DATA_SHEET).getRange(rn, 1, 1, DATA_HEADERS.length).setValues([safeRow_(u.b.d.row)]);
      MEMO_ = {};
    }
    const c = CacheService.getScriptCache();
    ids.forEach(id => { try { c.remove(id); } catch (e) {} });
    return { ok: true, n: ids.length };
  });
}

function initDataSheets() {
  menuGuard_();
  const ss = ss_();
  ensureDataSheet_();
  if (!ss.getSheetByName(STAGING_SHEET)) ss.insertSheet(STAGING_SHEET);
  let m = ss.getSheetByName(COLLEGE_MAP_SHEET);
  if (!m) {
    m = ss.insertSheet(COLLEGE_MAP_SHEET);
    m.getRange(1, 1, 1, 4).setValues([['資料中的學院名稱','歸屬學院(帳號表的名稱)','歸屬方式(直接/依系所)','備註']]);
    styleHeader_(m, 4);
    if (COLLEGE_MAP_SEED.length) m.getRange(2, 1, COLLEGE_MAP_SEED.length, 4).setValues(COLLEGE_MAP_SEED);
  }
  let d = ss.getSheetByName(DEPT_MAP_SHEET);
  if (!d) {
    d = ss.insertSheet(DEPT_MAP_SHEET);
    d.getRange(1, 1, 1, 3).setValues([['系所名稱','歸屬學院','備註']]);
    styleHeader_(d, 3);
    if (DEPT_MAP_SEED.length) d.getRange(2, 1, DEPT_MAP_SEED.length, 3).setValues(DEPT_MAP_SEED);
  }
  let rn = ss.getSheetByName(DEPT_RENAME_SHEET);
  if (!rn) {
    rn = ss.insertSheet(DEPT_RENAME_SHEET);
    rn.getRange(1, 1, 1, 3).setValues([['舊系所名稱', '新系所名稱(同一單位)', '備註']]);
    styleHeader_(rn, 3);
    if (DEPT_RENAME_SEED.length) rn.getRange(2, 1, DEPT_RENAME_SEED.length, 3).setValues(DEPT_RENAME_SEED);
  }
  try { applySheetStyles_(); } catch (e) {}
  SpreadsheetApp.getUi().alert('已準備好「資料總表」「匯入區」「學院對照」「系所對照」「系所更名對照」(已有的不會被覆蓋)。\n之後請用管理員帳號開啟網頁,在「上傳資料」頁上傳評核表。');
}

/* ============ 自動整理:欄位辨識 + 內容正規化 ============ */
const ALIASES = {
  year: ['學年度','學年'], term: ['學期'], mode: ['教學型態','授課型態','型態'],
  name: ['課程名稱','科目名稱'], code: ['課程代碼','課程代號','科目代碼'],
  college: ['學院名稱','開課學院','學院'], dept: ['系所名稱','開課系所','系所'],
  teacher: ['授課教師','任課教師','教師'], result: ['評核結果','成效報告','成效等第','成效顯示','等第'],
  comment: ['審查意見','意見'], score: ['校評量','校評量平均'], rate: ['填答率','校評量填答率']
};

function clean_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return '';
  return String(v).replace(/\s*[\r\n]+\s*/g, ' ').trim();
}
function nfkc_(s) { return s.normalize ? s.normalize('NFKC') : s; }

/** 目前學期與其前幾個學期視為「可能尚未審查」,評核結果空白只列為可疑(例:目前 115-1 → 114暑1、114暑2、115-1) */
const PENDING_TERMS = 2;

/** 目前學年(民國):學年自每年 8 月 1 日起算。例如 2026 年 10 月 → 115 學年 */
function currentAcademicYear_(d) {
  d = d || new Date();
  const y = d.getFullYear() - 1911;
  return d.getMonth() + 1 >= 8 ? y : y - 1;
}

/** 學年必須是 3 位數字(民國年)。回傳 {ok, v, raw, why, blank} */
function normYear_(v) {
  const raw = clean_(v);
  if (raw === '') return { ok: false, blank: true, raw: '', why: '' };
  const s = nfkc_(raw).replace(/\s/g, '').replace(/\.0+$/, '');
  if (!/^\d+$/.test(s)) return { ok: false, raw: raw, why: '學年必須是 3 位數字(民國年),但含有非數字的字元' };
  if (s.length !== 3)
    return { ok: false, raw: raw, why: '學年必須是 3 位數字(民國年),目前是 ' + s.length + ' 位' + (s.length === 4 ? '(若為西元年,請改為民國年,例如 2025 → 114)' : '') };
  return { ok: true, v: Number(s) };
}

/** 學期只有 1(上)、2(下)、暑1(7 月)、暑2(8 月)。可辨識的其他寫法會轉換並提醒(auto) */
function normTerm_(v) {
  const raw = clean_(v);
  if (raw === '') return { ok: false, blank: true, raw: '', why: '' };
  const s = nfkc_(raw).replace(/\s/g, '').replace(/\.0+$/, '');
  if (s === '1' || s === '2' || s === '暑1' || s === '暑2') return { ok: true, v: s, auto: false };
  const NUM = { '1': '1', '2': '2', '一': '1', '二': '2' };
  let m = s.match(/^暑[期假]?([12一二])$/);
  if (m) return { ok: true, v: '暑' + NUM[m[1]], auto: true, raw: raw };
  m = s.match(/^第?([12一二])學期$/);
  if (m) return { ok: true, v: NUM[m[1]], auto: true, raw: raw };
  if (/^上(學期)?$/.test(s)) return { ok: true, v: '1', auto: true, raw: raw };
  if (/^下(學期)?$/.test(s)) return { ok: true, v: '2', auto: true, raw: raw };
  return { ok: false, raw: raw, why: '學期只能是 1(上學期)、2(下學期)、暑1(7 月)、暑2(8 月)' };
}

/** 課程代碼格式:大寫英數字,長度依 CODE_LEN。回傳不符的原因(符合則回傳空字串) */
function codeFormatWhy_(code) {
  if (!/^[A-Z0-9]+$/.test(code)) return '含有小寫字母、符號或其他字元(通常為大寫英文字母與數字)';
  if (code.length < CODE_LEN[0] || code.length > CODE_LEN[1]) return '長度為 ' + code.length + ' 碼(通常為 ' + (CODE_LEN[0] === CODE_LEN[1] ? CODE_LEN[0] : CODE_LEN[0] + '–' + CODE_LEN[1]) + ' 碼)';
  return '';
}

function lev_(a, b) {
  const m = a.length, n = b.length;
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const cur = [i];
    for (let j = 1; j <= n; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[n];
}
/** 在 list 中找最接近 v 的(差異很小時才建議),找不到回傳 null */
function closest_(v, list) {
  let best = null, bd = 99;
  list.forEach(x => { const d = lev_(v, x); if (d < bd) { bd = d; best = x; } });
  return best !== null && bd < v.length && bd <= Math.max(1, Math.floor(v.length / 3)) ? best : null;
}
function topKey_(counts) {
  let best = null;
  Object.keys(counts).forEach(k => { if (best === null || counts[k] > counts[best]) best = k; });
  return best;
}
/** 某值佔 90% 以上(且至少 10 筆)才視為「本檔的一致值」 */
function dominant_(counts) {
  const ks = Object.keys(counts), total = ks.reduce((a, k) => a + counts[k], 0);
  if (total < 10) return null;
  const t = topKey_(counts);
  return counts[t] / total >= 0.9 ? t : null;
}

/** 只分「同步」「非同步」;兩者並存或無法判斷時回傳 ok:false,讓管理員決定 */
function normMode_(v) {
  const s = nfkc_(clean_(v)).replace(/\s/g, '');
  if (!s) return { v: '', ok: true };                 // 沒填(例如舊資料):不當成錯誤,報告中會顯示「未填」
  const rest = s.replace(/非同步/g, '');
  const hasAsync = rest !== s || /async/i.test(s);
  const hasSync = rest.indexOf('同步') >= 0 || /(^|[^a])sync/i.test(s);
  if (hasAsync && hasSync) return { v: '', ok: false, raw: s };
  if (hasAsync) return { v: '非同步', ok: true };
  if (hasSync) return { v: '同步', ok: true };
  return { v: '', ok: false, raw: s };
}

function normResult_(v) {
  const s = nfkc_(clean_(v)).replace(/\s/g, '');
  if (!s) return { v: '', note: '', ok: false, raw: '' };
  if (s.indexOf('免評') >= 0) return { v: '免評', note: s === '免評' ? '' : s, ok: true };
  const u = s.toUpperCase();
  if (u === 'A+' || u === 'A' || u === 'B') return { v: u, note: '', ok: true };
  if (/^未(繳交|交)$/.test(s)) return { v: '未繳交', note: '', ok: true };
  const late = u.match(/^未(?:繳交|交)(A\+|A|B)$/);
  if (late) return { v: late[1], note: s, ok: true, auto: true };   // 例:「未交B」→ B(原文留在評核備註)
  return { v: s, note: '', ok: false, raw: s };
}

/** 授課教師:「、」「,」「,」(全形)、空格(含換行)都視為人名分隔,統一轉為「、」 */
const TEACHER_SEP_RE = /[\s,、;\/]+/g;
function normTeacher_(v) { return nfkc_(clean_(v)).replace(/\u3000/g, ' ').trim().replace(TEACHER_SEP_RE, '、').replace(/^、+|、+$/g, ''); }
/** 校評量:保留原始精確值(最多 6 位小數,顯示時才取 2 位);「NA」保留;無法辨識的留空 */
function fix6_(n) { return String(Math.round(n * 1e6) / 1e6); }
function normScore_(v) {
  if (typeof v === 'number') return isFinite(v) ? fix6_(v) : '';
  const s = nfkc_(clean_(v)).replace(/\s/g, '');
  if (!s) return '';
  if (/^n\/?a$/i.test(s)) return 'NA';
  const n = Number(s);
  return isFinite(n) ? fix6_(n) : '';
}
/** 填答率:統一存成比例(0.6316);63.16%、63.16 也會轉成 0.6316;「NA」保留 */
function normRate_(v) {
  let n;
  if (typeof v === 'number') n = v;
  else {
    const s = nfkc_(clean_(v)).replace(/\s/g, '');
    if (!s) return '';
    if (/^n\/?a$/i.test(s)) return 'NA';
    const m = s.match(/^(-?\d+(?:\.\d+)?)%$/);
    if (m) return fix6_(Number(m[1]) / 100);
    n = Number(s);
  }
  if (!isFinite(n)) return '';
  return fix6_(n <= 1 ? n : n / 100);
}
/** 顯示格式與來源評核表一致:校評量 = 小數 2 位(4.51);填答率 = 百分比、小數 2 位(97.30%)
 *  來源可能是 0.973(Excel 百分比格式讀成小數)、'97.3%'、'97.30%' 或 97.3,一律統一 */
function showScore_(v) { const s = String(v == null ? '' : v).trim(), n = Number(s); return s !== '' && s !== 'NA' && isFinite(n) ? n.toFixed(2) : s; }
function showRate_(v) {
  const s = String(v == null ? '' : v).trim();
  if (s === '' || s === 'NA') return s;
  const pct = /%$/.test(s), n = Number(s.replace(/%$/, '').trim());
  if (!isFinite(n)) return s;
  return (pct || n > 1 ? n : n * 100).toFixed(2) + '%';
}
/** 是否用了「、」以外的分隔方式(用來在報告中彙總提醒) */
function teacherAltSep_(v) { const s = nfkc_(clean_(v)).trim(); return /[,;\/]|\S\s+\S/.test(s); }
/** 姓名中可疑的字元:缺字符號、數字、或中英文姓名以外的符號(例如「>」) */
function teacherOddChars_(t) { const m = String(t).replace(/、/g, '').match(/[?？□�\d]|[^\u3400-\u9fff\uf900-\ufaffA-Za-z·．.\-'’]/g); return m ? Array.from(new Set(m)) : []; }

/* ---- 歸屬學院 ---- */
function loadMaps_() {
  const ss = ss_(), cm = {}, dm = {}, dn = {};
  const a = ss.getSheetByName(COLLEGE_MAP_SHEET);
  if (a && a.getLastRow() > 1) a.getRange(2, 1, a.getLastRow() - 1, 4).getValues().forEach(r => {
    const k = clean_(r[0]);
    if (k) cm[k] = { college: clean_(r[1]), byDept: clean_(r[2]) === '依系所', note: clean_(r[3]) };
  });
  const b = ss.getSheetByName(DEPT_MAP_SHEET);
  if (b && b.getLastRow() > 1) b.getRange(2, 1, b.getLastRow() - 1, 3).getValues().forEach(r => {
    const k = clean_(r[0]);
    if (k) { dm[k] = clean_(r[1]); dn[k] = clean_(r[2]); }
  });
  return { cm: cm, dm: dm, dn: dn };
}

/** 學院名稱有被轉換時,說明原始名稱與轉換依據(管理員查詢畫面的提示用);沒有轉換則回傳空字串 */
function collegeWhy_(r, maps) {
  const orig = String(r[COL.orig] || '').trim(), dept = String(r[COL.dept] || '').trim();
  let col = String(r[COL.college] || '').trim(); if (col === '(未歸屬)') col = '';
  const manual = String(r[COL.manual] || '').split('、').indexOf('歸屬學院') >= 0;
  if (manual) return '管理員手動指定為「' + (col || '(未歸屬)') + '」' + (orig ? '\n原始資料:' + orig : '');
  if (!orig || orig === col) return '';
  const L = ['原始資料:' + orig];
  const m = maps.cm[orig];
  if (m && m.byDept) {
    L.push('依「系所對照」以系所「' + dept + '」歸屬為:' + (col || '(查無對照,未歸屬)'));
    if (maps.dn[dept]) L.push('備註:' + maps.dn[dept]);
  } else if (m && m.college) {
    L.push('依「學院對照」歸屬為:' + col);
    if (m.note) L.push('備註:' + m.note);
  } else if (BUILTIN_COLLEGE_ALIAS[orig]) {
    L.push('依系統內建別名歸屬為:' + col);
  } else {
    L.push(col ? '歸屬為:' + col : '查無對照,尚未歸屬(請在「學院對照」設定後執行「重新計算歸屬學院」)');
  }
  return L.join('\n');
}

function accountColleges_() {
  const sh = ss_().getSheetByName(ACCOUNT_SHEET), set = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => {
    const c = clean_(r[0]);
    if (c && c !== ADMIN_ROLE) set[c] = 1;
  });
  return set;
}

function resolveCollege_(orig, dept, maps, accts) {
  const m = maps.cm[orig];
  if (m) {
    if (m.byDept) return maps.dm[dept] || '';
    if (m.college) return m.college;
  }
  if (accts[orig]) return orig;
  const b = BUILTIN_COLLEGE_ALIAS[orig];
  return b && accts[b] ? b : '';
}

function colLetter_(n) {   // 0 起算的欄位位置 → A、B、…、AA
  let s = '';
  n = n + 1;
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

const SEV_RANK = { '錯誤': 0, '可疑': 1, '提醒': 2 };

/**
 * 匯入核心。values:二維陣列(原樣的工作表內容);merges:[[r1,c1,r2,c2],...](0 起算)
 * off:{r,c} 資料起點相對 A1 的位移(用來還原成 Excel 儲存格位置)
 * commit=false:只檢查。commit=true:寫入;但若有「錯誤」或「可疑」項目,必須 force=true 才會寫入
 * 嚴重程度:錯誤(缺漏/格式錯誤)、可疑(有值但看起來不對,含合併儲存格)、提醒(不影響匯入)
 */
function runImport_(values, merges, commit, off, force, accept) {
  off = off || {};
  const ro = off.r || 0, co = off.c || 0;
  const cell = (r, c) => colLetter_(c + co) + (r + ro + 1);
  const rep = { ok: false, error: '', total: 0, newN: 0, updN: 0, sameN: 0, skipped: 0, kept: 0, blocking: 0, blocked: false,
                byCollege: {}, byMode: {}, unusedCols: [], notes: [], issues: [], issuesMore: 0, sevCounts: {} };
  const grid = (values || []).map(r => (r || []).slice());
  let h = -1;
  for (let i = 0; i < grid.length && h < 0; i++)
    if (grid[i].some(x => ALIASES.code.indexOf(nfkc_(clean_(x)).replace(/\s/g, '')) >= 0)) h = i;
  if (h < 0) { rep.error = '找不到標題列(需要有「課程代碼」欄)'; return rep; }

  const heads = grid[h].map(x => nfkc_(clean_(x)).replace(/\s/g, ''));
  const idx = {}, used = {};
  Object.keys(ALIASES).forEach(k => {
    for (let j = 0; j < heads.length; j++)
      if (!used[j] && ALIASES[k].indexOf(heads[j]) >= 0) { idx[k] = j; used[j] = 1; break; }
  });
  const missing = ['year', 'term', 'code', 'college'].filter(k => idx[k] === undefined);
  if (missing.length) {
    const label = { year: '學年度', term: '學期', code: '課程代碼', college: '學院名稱' };
    rep.error = '缺少必要欄位:' + missing.map(k => label[k]).join('、') + '(偵測到的欄位:' + heads.filter(Boolean).join('、') + ')';
    return rep;
  }
  heads.forEach((t, j) => { if (t && !used[j]) rep.unusedCols.push(t); });

  const issues = [], groups = {};
  const addIssue = (sev, kind, field, r, c, value, course, action, tip, locOverride) =>
    issues.push({ sev: sev, kind: kind, loc: locOverride || cell(r, c), row: r + ro + 1, field: field || '', value: String(value == null ? '' : value),
                  course: course || '', action: action, tip: tip || '', ri: r });
  // 同類問題也逐列列出(每一列一行,含課程),方便對照 Excel 修正
  let curCourse = '';
  const addGroup = (sev, kind, field, key, r, c, value, action, tip) => addIssue(sev, kind, field, r, c, value, curCourse, action, tip);

  const maps = loadMaps_(), accts = accountColleges_();
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const curAY = currentAcademicYear_();
  const ctNow = currentTerm_(), pendingOrd = termOrd_(ctNow.y, ctNow.t) - PENDING_TERMS;   // 目前學期與前 N 個學期:評核結果可能尚未審查
  const get = (r, k) => (idx[k] === undefined ? '' : r[idx[k]]);

  // ---- 審查意見欄的合併儲存格:視為這幾門課共用同一則意見,先把內容補到合併範圍的每一列(仍會列為可疑) ----
  const commentMerges = [];
  if (idx.comment !== undefined) (merges || []).forEach(m => {
    const r1 = Math.max(m[0], h + 1), r2 = m[2], c1 = m[1], c2 = m[3];
    if (r2 <= h || c1 > idx.comment || c2 < idx.comment || r2 <= r1) return;
    const top = (grid[m[0]] || [])[idx.comment];
    for (let r = r1; r <= r2; r++) { grid[r] = grid[r] || []; grid[r][idx.comment] = top; }
    commentMerges.push(m);
  });
  const inCommentMerge = m => commentMerges.indexOf(m) >= 0;

  // ---- 收集資料列(任一已知欄位有內容就算一列,所以「只有代碼空白」的列也不會被悄悄略過) ----
  const D = [];
  for (let i = h + 1; i < grid.length; i++) {
    const v = {};
    let any = false;
    Object.keys(ALIASES).forEach(k => { v[k] = get(grid[i], k); if (clean_(v[k]) !== '') any = true; });
    if (any) D.push({ i: i, v: v });
  }
  const colEmpty = k => idx[k] === undefined || D.every(d => clean_(d.v[k]) === '');

  // ---- 第一遍:學年/學期與參考資料(用來產生「建議」與找出不一致) ----
  const yc = {}, tc = {}, deptCollege = {}, nameDept = {}, nameByCode = {}, teachers = {};
  const bump = (o, k, s) => { if (!k) return; (o[k] = o[k] || {})[s] = ((o[k] || {})[s] || 0) + 1; };
  D.forEach(d => {
    d.y = normYear_(d.v.year); d.t = normTerm_(d.v.term);
    if (d.y.ok) yc[d.y.v] = (yc[d.y.v] || 0) + 1;
    if (d.t.ok) tc[d.t.v] = (tc[d.t.v] || 0) + 1;
    const dept = clean_(d.v.dept), col = clean_(d.v.college), nm = clean_(d.v.name), cd = clean_(d.v.code);
    if (dept && col) bump(deptCollege, dept, col);
    if (nm && dept) bump(nameDept, nm, dept);
    if (cd && nm) bump(nameByCode, cd, nm);
    normTeacher_(d.v.teacher).split('、').forEach(t => { if (t && !/[?？□�]/.test(t)) teachers[t] = 1; });
  });
  readData_(ss_().getSheetByName(DATA_SHEET)).forEach(r => String(r[COL.teacher] || '').split('、').forEach(t => { t = t.trim(); if (t && !/[?？□�]/.test(t)) teachers[t] = 1; }));
  const topYear = topKey_(yc), topTerm = topKey_(tc), domYear = dominant_(yc), domTerm = dominant_(tc);
  const topOf = o => { const k = o && topKey_(o); return k || null; };

  // ---- 第二遍:逐列檢查 ----
  const batch = {}, rowOf = {}, seqN = {}, rowKey = {};
  let nRows = 0, altSep = 0;
  D.forEach(d => {
    const i = d.i, v = d.v;
    const code = nfkc_(clean_(v.code)).replace(/\s/g, '');
    const name = clean_(v.name);
    const course = (code || '(無課程代碼)') + (name ? ' ' + name : '');
    curCourse = course;
    let bad = false;

    // 學年(識別欄位:有問題的列無法匯入)
    if (!d.y.ok) {
      bad = true;
      const sug = topYear ? '本檔其他列多為 ' + topYear + (d.y.raw && d.y.raw.indexOf(topYear) === 0 ? ',是否多打了字元?' : ',是否應為 ' + topYear + '?') : '';
      if (d.y.blank) addIssue('錯誤', '學年缺漏', heads[idx.year], i, idx.year, '(空白)', course, '此列無法匯入(學年是這筆資料的識別)', '請補上學年(3 位數的民國年)' + (sug ? ';' + sug : ''));
      else addIssue('錯誤', '學年格式錯誤', heads[idx.year], i, idx.year, d.y.raw, course, '此列無法匯入(學年是這筆資料的識別)', d.y.why + (sug ? ';' + sug : ''));
    } else if (d.y.v < YEAR_MIN || d.y.v > curAY) {
      addIssue('可疑', '學年超出合理範圍', heads[idx.year], i, idx.year, d.y.v, course, '照原樣匯入', '遠距教學評核的學年應在 ' + YEAR_MIN + ' 至 ' + curAY + '(目前學年)之間;請確認是否打錯');
    } else if (domYear && String(d.y.v) !== domYear) {
      addIssue('可疑', '學年與本檔其他列不一致', heads[idx.year], i, idx.year, d.y.v, course, '照原樣匯入', '本檔其他列幾乎都是 ' + domYear + ';請確認是否打錯');
    }
    // 學期
    if (!d.t.ok) {
      bad = true;
      const sug = topTerm ? ';本檔其他列多為「' + topTerm + '」' : '';
      if (d.t.blank) addIssue('錯誤', '學期缺漏', heads[idx.term], i, idx.term, '(空白)', course, '此列無法匯入(學期是這筆資料的識別)', '請填 1、2、暑1 或 暑2' + sug);
      else addIssue('錯誤', '學期格式錯誤', heads[idx.term], i, idx.term, d.t.raw, course, '此列無法匯入(學期是這筆資料的識別)', d.t.why + sug);
    } else if (d.t.auto) {
      addIssue('提醒', '學期寫法不標準', heads[idx.term], i, idx.term, d.t.raw, course, '已轉換為「' + d.t.v + '」', '建議統一寫成 1、2、暑1、暑2');
    } else if (domTerm && d.t.v !== domTerm) {
      addIssue('可疑', '學期與本檔其他列不一致', heads[idx.term], i, idx.term, d.t.v, course, '照原樣匯入', '本檔其他列幾乎都是「' + domTerm + '」;請確認是否打錯');
    }
    // 課程代碼
    if (!code) {
      bad = true;
      const cn = name ? '(此列課程名稱為「' + name + '」)' : '';
      addIssue('錯誤', '課程代碼缺漏', heads[idx.code], i, idx.code, '(空白)', course, '此列無法匯入(課程代碼是這筆資料的識別)', '請補上課程代碼' + cn);
    } else {
      const why = codeFormatWhy_(code);
      if (why) addIssue('可疑', '課程代碼格式可疑', heads[idx.code], i, idx.code, code, course, '照原樣匯入', '課程代碼' + why + ';請確認是否打錯');
    }
    // 教學型態
    const mode = normMode_(v.mode);
    if (!colEmpty('mode')) {
      if (!mode.ok) {
        const raw = mode.raw || '(空白)';
        const both = raw.replace(/非同步/g, '').indexOf('同步') >= 0 && raw.indexOf('非同步') >= 0;
        addIssue('錯誤', '教學型態無法判斷', heads[idx.mode], i, idx.mode, raw, course, '教學型態留空', (both ? '同時出現「同步」與「非同步」,' : '') + '請改為「同步」或「非同步」');
      } else if (mode.v === '') addIssue('錯誤', '教學型態缺漏', heads[idx.mode], i, idx.mode, '(空白)', course, '教學型態留空', '請填「同步」或「非同步」');
    }
    // 課程名稱
    if (!colEmpty('name') && name === '') {
      const sg = topOf(nameByCode[code]);
      addIssue('錯誤', '課程名稱缺漏', heads[idx.name], i, idx.name, '(空白)', course, '課程名稱留空', '請補上課程名稱' + (sg ? ';本檔其他列同一課程代碼的名稱為「' + sg + '」' : ''));
    }
    // 學院
    const orig = clean_(v.college), dept = clean_(v.dept);
    const college = orig ? resolveCollege_(orig, dept, maps, accts) : '';
    if (orig === '') {
      const sg = topOf(deptCollege[dept]);
      addIssue('錯誤', '學院缺漏', heads[idx.college], i, idx.college, '(空白)', course, '學院留空(目前只有管理員看得到)', '請補上學院名稱' + (sg ? ';本檔其他列系所「' + dept + '」多屬於「' + sg + '」' : ''));
    } else if (!college) {
      const k = orig + (dept ? '／' + dept : '');
      const byDept = maps.cm[orig] && maps.cm[orig].byDept;
      if (byDept) addGroup('錯誤', '學院需依系所歸屬但查無對照', heads[idx.college], k, i, idx.college, k, '學院留空(目前只有管理員看得到)',
                           '「' + orig + '」的課程要依系所歸屬,請在控制檔「系所對照」加上此系所;或在 Excel 填入正確學院。完成後執行「重新計算歸屬學院」');
      else {
        const known = Object.keys(accts).concat(Object.keys(maps.cm).filter(x => !maps.cm[x].byDept));
        const sg = closest_(orig, known);
        addGroup('錯誤', '學院名稱不在已知名單', heads[idx.college], orig, i, idx.college, orig, '學院留空(目前只有管理員看得到)',
                 (sg ? '是否應為「' + sg + '」?' : '請確認是否打錯。') + '若是新學院,請先「新增學院帳號」,或在「學院對照」加別名,再執行「重新計算歸屬學院」');
      }
    } else if (!accts[college]) {
      addGroup('提醒', '學院尚無帳號', heads[idx.college], college, i, idx.college, college, '已匯入,建立帳號後即可查看', '請用選單「新增學院帳號」建立');
    }
    // 系所
    if (!colEmpty('dept') && dept === '') {
      const sg = topOf(nameDept[name]);
      addIssue('錯誤', '系所缺漏', heads[idx.dept], i, idx.dept, '(空白)', course, '系所留空', '請補上系所名稱' + (sg ? ';本檔其他列同名課程的系所為「' + sg + '」' : ''));
    }
    // 授課教師
    const teacher = normTeacher_(v.teacher);
    if (!colEmpty('teacher')) {
      if (teacherAltSep_(v.teacher)) altSep++;
      const odd = teacher === '' ? [] : teacherOddChars_(teacher);
      if (teacher === '') addIssue('錯誤', '授課教師缺漏', heads[idx.teacher], i, idx.teacher, '(空白)', course, '授課教師留空', '請補上授課教師');
      else if (odd.length) {
        const sugs = [];
        teacher.split('、').forEach(tk => {
          if (!/[?？□�]/.test(tk)) return;
          const re = new RegExp('^' + tk.replace(/[.*+()|[\]\\^$]/g, '\\$&').replace(/[?？□�]/g, '[\\u3400-\\u9fff]') + '$');
          const hit = Object.keys(teachers).filter(t => re.test(t));
          if (hit.length === 1) sugs.push('「' + tk + '」可能是「' + hit[0] + '」(本檔或既有資料中有此姓名)');
        });
        const miss = odd.filter(ch => /[?？□�]/.test(ch)).length > 0, dig = odd.filter(ch => /\d/.test(ch)).length > 0;
        const sym = odd.filter(ch => !/[?？□�\d]/.test(ch));
        const why = [miss ? '含「?」等符號,疑似缺字' : '', dig ? '含數字' : '', sym.length ? '含符號「' + sym.join('」「') + '」(人名分隔請用「、」「,」或空格)' : ''].filter(Boolean).join(';');
        addIssue('可疑', '授課教師姓名可疑', heads[idx.teacher], i, idx.teacher, teacher, course, '照原樣匯入(之後可在網頁編輯)',
                 why + (sugs.length ? ';' + sugs.join(';') : ''));
      }
    }
    // 評核結果
    const res = normResult_(v.result);
    if (idx.result !== undefined && !colEmpty('result') && !res.ok) {
      const raw = res.raw || '(空白)';
      const early = d.y.ok && d.t.ok && termOrd_(d.y.v, d.t.v) < termOrd_(RESULT_FROM.y, RESULT_FROM.t);
      if (!res.raw && early) addIssue('可疑', '評核結果空白(' + RESULT_FROM.y + '-' + RESULT_FROM.t + ' 以前)', heads[idx.result], i, idx.result, '(空白)', course, '評核結果留空',
                                      RESULT_FROM.y + ' 學年第 ' + RESULT_FROM.t + ' 學期起才有評核結果,這之前空白屬正常;若確實有結果請補上');
      else if (!res.raw && pendingOrd !== null && d.y.ok && d.t.ok && termOrd_(d.y.v, d.t.v) >= pendingOrd) {
        const tl = d.y.v + '-' + d.t.v;
        addGroup('可疑', '評核結果尚未審查(' + tl + ')', heads[idx.result], tl, i, idx.result, '(空白)', '評核結果留空;之後重新上傳有結果的檔案即會更新',
                 tl + ' 是目前學期或前 ' + PENDING_TERMS + ' 個學期,可能尚未審查,空白屬正常。審查完成後重新上傳同一份資料,評核結果就會補上(不會重複)');
      }
      else if (!res.raw) addIssue('錯誤', '評核結果缺漏', heads[idx.result], i, idx.result, '(空白)', course, '評核結果留空', '請補填 A+、A、B、免評 或 未繳交');
      else addIssue('錯誤', '評核結果無法辨識', heads[idx.result], i, idx.result, res.raw, course, '評核結果留空,原文放在「評核備註」', '評核結果只能是 A+、A、B、免評、未繳交');
    } else if (res.ok && res.auto) {
      addIssue('提醒', '評核結果已轉換', heads[idx.result], i, idx.result, res.note, course, '視為「' + res.v + '」,原文保留在「評核備註」', '若不是這個意思,請修正 Excel 或匯入後在網頁編輯');
    }

    if (bad) { rep.skipped++; return; }
    nRows++;
    const base = d.y.v + '|' + d.t.v + '|' + code;
    const seq = (seqN[base] = (seqN[base] || 0) + 1);
    const rec = [d.y.v, d.t.v, mode.v, name, code, college, orig, dept, teacher,
                 res.ok ? res.v : '', res.ok ? res.note : (res.raw || ''), clean_(v.comment), now, '', seq > 1 ? seq : '',
                 normScore_(v.score), normRate_(v.rate)];
    const key = base + (seq > 1 ? '#' + seq : '');
    if (seq > 1) {
      const first = batch[base], same = first && first[COL.name] === name && first[COL.dept] === dept && first[COL.teacher] === teacher;
      addIssue('可疑', '同一學期相同課程代碼', heads[idx.code], i, idx.code, code, course, '仍要匯入時:視為同一學期開第 ' + seq + ' 次,兩筆都會匯入',
               '與 ' + cell(rowOf[base], idx.code) + ' 的學年、學期、課程代碼相同' + (same ? '(課名、系所、教師也相同)' : '(課名、系所或教師不同)') +
               '。若是同一學期開兩次,可略過此項;若是重複貼上,請刪除其中一列後重傳');
      issues[issues.length - 1].rel = [rowOf[base]];
    }
    batch[key] = rec;
    rowKey[i] = key;
    if (seq === 1) rowOf[base] = i;
  });

  // ---- 合併儲存格:不自動補內容,明確指出位置 ----
  commentMerges.forEach(m => {
    const r1 = Math.max(m[0], h + 1), r2 = m[2], rng = cell(m[0], m[1]) + ':' + cell(m[2], m[3]);
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      const g = grid[r] || [], cd = nfkc_(clean_(g[idx.code])).replace(/\s/g, '');
      rows.push({ r: r, code: cd, course: (cd || '(無課程代碼)') + (clean_(g[idx.name]) ? ' ' + clean_(g[idx.name]) : '') });
    }
    const diff = new Set(rows.map(x => x.code)).size > 1;
    const top = clean_((grid[m[0]] || [])[idx.comment]);
    rows.forEach(x => {
      addIssue('可疑', diff ? '合併儲存格:不同課程共用審查意見' : '合併儲存格:審查意見', heads[idx.comment] || '', x.r, idx.comment,
               top.length > 24 ? top.slice(0, 24) + '…' : (top || '(空白)'), x.course,
               '仍要匯入時:合併範圍內的 ' + rows.length + ' 門課都會補上這則審查意見',
               '此格屬於合併範圍 ' + rng + '(共 ' + rows.length + ' 列' + (diff ? ',課程代碼不同' : '') + ')。若這幾門課的意見確實相同,可略過此項;若不同,請取消合併並分別填寫後重傳');
      issues[issues.length - 1].rel = rows.map(y => y.r);
    });
  });
  (merges || []).forEach(m => {
    if (inCommentMerge(m)) return;
    const r1 = m[0], c1 = m[1], r2 = m[2], c2 = m[3];
    if (r2 <= h || !grid[r1] && r1 > h) return;
    const top = clean_((grid[r1] || [])[c1]);
    const codes = [];
    for (let r = Math.max(r1, h + 1); r <= r2; r++) { const cd = nfkc_(clean_((grid[r] || [])[idx.code])).replace(/\s/g, ''); if (cd) codes.push(cd); }
    addIssue('可疑', '合併儲存格', heads[c1] || '', r1, c1, top.length > 24 ? top.slice(0, 24) + '…' : (top || '(空白)'),
             codes.length ? codes.slice(0, 4).join('、') + (codes.length > 4 ? '…' : '') : '', '不會補到其他列;被合併的其他列此欄為空白',
             '合併範圍 ' + cell(r1, c1) + ':' + cell(r2, c2) + '(共 ' + (r2 - r1 + 1) + ' 列)。合併可能造成內容錯位或遺失,請取消合併並把內容填入每一列後重新上傳',
             cell(r1, c1) + ':' + cell(r2, c2));
    const rr = [];
    for (let r = Math.max(r1, h + 1); r <= r2; r++) rr.push(r);
    issues[issues.length - 1].rel = rr;
  });

  Object.keys(groups).forEach(k => {
    const g = groups[k], n = g.rows.length;
    issues.push({ sev: g.sev, kind: g.kind, loc: n === 1 ? g.rows[0] : n <= 8 ? g.rows.join('、') + '(共 ' + n + ' 列)' : g.rows.slice(0, 8).join('、') + '… 共 ' + n + ' 列',
                  row: g.first + ro + 1, field: g.field, value: g.value, course: '', action: g.action, tip: g.tip });
  });
  if (D.length && idx.mode === undefined) rep.notes.push('來源檔沒有「教學型態」欄,教學型態已留空;匯入後可在網頁逐筆「編輯」補上');
  else if (D.length && colEmpty('mode')) rep.notes.push('「教學型態」整欄都是空白(例如舊資料),已留空;匯入後可在網頁逐筆「編輯」補上');
  if (D.length && idx.result === undefined) rep.notes.push('來源檔沒有「評核結果」欄,評核結果已留空');
  if (D.length && idx.dept !== undefined && colEmpty('dept')) rep.notes.push('「系所名稱」整欄都是空白(例如舊資料),已留空');
  if (D.length && idx.teacher !== undefined && colEmpty('teacher')) rep.notes.push('「授課教師」整欄都是空白(例如舊資料),已留空');
  if (altSep) rep.notes.push(altSep + ' 列的授課教師以「,」「,」或空格分隔,已自動統一為「、」');
  // 來源檔沒有(或整欄空白)的欄位:更新既有資料時保留原本的內容,不會被清空
  const KEEP_FIELDS = { mode: [COL.mode], name: [COL.name], dept: [COL.dept], teacher: [COL.teacher], result: [COL.result, COL.rnote], comment: [COL.comment], score: [COL.score], rate: [COL.rate] };
  const keepCols = [], keepLabel = { mode: '教學型態', name: '課程名稱', dept: '系所名稱', teacher: '授課教師', result: '評核結果', comment: '審查意見', score: '校評量', rate: '填答率' };
  Object.keys(KEEP_FIELDS).forEach(k => { if (colEmpty(k)) { KEEP_FIELDS[k].forEach(c => keepCols.push(c)); } });
  const keptNames = Object.keys(KEEP_FIELDS).filter(k => colEmpty(k)).map(k => keepLabel[k]);
  if (D.length && keptNames.length) rep.notes.push('來源檔沒有(或整欄空白)的欄位:' + keptNames.join('、') + ';已存在的課程會保留原本的內容,不會被清空');


  const keys = Object.keys(batch);
  rep.total = keys.length;
  keys.forEach(k => {
    const rec = batch[k], cl = rec[COL.college] || '(未歸屬)', md = rec[COL.mode] || '(未填/無法判斷)';
    rep.byCollege[cl] = (rep.byCollege[cl] || 0) + 1;
    rep.byMode[md] = (rep.byMode[md] || 0) + 1;
  });

  const sh = ensureDataSheet_();
  const existing = readData_(sh);
  const pos = {};
  existing.forEach((r, i) => { pos[recKey_(r)] = i; });
  const out = existing.map(r => r.slice()), status = {};
  keys.forEach(k => {
    const rec = batch[k];
    if (pos[k] === undefined) { out.push(rec); rep.newN++; status[k] = 'new'; return; }
    const old = out[pos[k]];
    keepCols.forEach(c => { rec[c] = old[c]; });
    // 保留管理員手動修改過的欄位(來源檔的內容不覆蓋它們)
    const man = String(old[COL.manual] || '').split('、').filter(Boolean);
    let kept = false;
    man.forEach(f => {
      const ci = EDITABLE[f];
      if (ci === undefined) return;
      if (String(rec[ci]).trim() !== String(old[ci]).trim()) kept = true;
      rec[ci] = old[ci];
    });
    rec[COL.manual] = old[COL.manual] || '';
    if (kept) rep.kept++;
    let same = true;
    for (let c = 0; c < DATA_HEADERS.length; c++) if (c !== COL.at && c !== COL.manual && String(old[c]).trim() !== String(rec[c]).trim()) { same = false; break; }
    if (same) { rep.sameN++; status[k] = 'same'; } else { out[pos[k]] = rec; rep.updN++; status[k] = 'upd'; }
  });
  // 問題清單只列「與這次匯入有關」的:新增、內容與現有資料不同、或無法匯入的列;
  // 與現有資料完全相同的列(重複上傳的舊資料)不再提醒,除非該問題牽涉到新增/變動的列(例如與新資料同代碼)
  const relevant = ri => { if (ri === undefined || ri === null) return true; const k = rowKey[ri]; return !k || status[k] !== 'same'; };
  const shown = issues.filter(x => relevant(x.ri) || (x.rel || []).some(relevant));
  rep.hiddenIssues = issues.length - shown.length;
  if (rep.hiddenIssues) rep.notes.push('已略過 ' + rep.hiddenIssues + ' 項與現有資料完全相同之列的提醒(這些資料先前已匯入,這次沒有變動)');
  shown.sort((x, y) => (SEV_RANK[x.sev] - SEV_RANK[y.sev]) || x.row - y.row);
  shown.forEach(x => { rep.sevCounts[x.sev] = (rep.sevCounts[x.sev] || 0) + 1; delete x.ri; delete x.rel; });
  rep.blocking = shown.filter(x => x.sev !== '提醒').length;
  rep.issues = shown.slice(0, 1500);
  rep.issuesMore = Math.max(0, shown.length - 1500);
  const relBatch = {};
  keys.forEach(k => { if (status[k] !== 'same') relBatch[k] = batch[k]; });
  try { rep.links = linkSuggest_(relBatch, existing); } catch (e) { rep.links = []; }
  try { rep.tchg = teacherChangesIn_(relBatch, existing); } catch (e) { rep.tchg = []; }
  rep.ok = true;
  if (commit && rep.blocking > 0 && !force) { rep.blocked = true; return rep; }   // 有問題時,必須明確選擇「仍要匯入」才會寫入
  if (commit && (rep.newN || rep.updN)) {
    sh.getRange(2, 2, out.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, out.length, DATA_HEADERS.length).setValues(out.map(safeRow_));
  }
  if (commit) {   // 只寫入管理員勾選、且本次檢查確實建議的銜接
    const ok = new Set([].concat(accept || []).map(String));
    rep.linked = writeLinks_(rep.links.filter(L => ok.has(L.id)));
  }
  return rep;
}

function reportText_(rep, label) {
  if (!rep.ok) return (label ? label + '\n' : '') + '❌ ' + rep.error;
  const L = [];
  if (label) L.push(label);
  L.push('共 ' + rep.total + ' 筆可匯入:新增 ' + rep.newN + '、更新 ' + rep.updN + '、無變動 ' + rep.sameN + (rep.skipped ? '、無法匯入 ' + rep.skipped + ' 列' : ''));
  const list = o => Object.keys(o).map(k => k + '(' + o[k] + ')').join('、');
  L.push('學院:' + list(rep.byCollege));
  L.push('教學型態:' + list(rep.byMode));
  if (rep.kept) L.push('已保留手動修改的內容:' + rep.kept + ' 筆(不會被來源檔覆蓋)');
  (rep.notes || []).forEach(n => L.push('ℹ ' + n));
  if (rep.unusedCols.length) L.push('未使用的欄位:' + rep.unusedCols.join('、'));
  if (rep.issues.length) {
    L.push('');
    L.push('需要留意的內容(位置為來源 Excel 的儲存格;❌錯誤 ' + (rep.sevCounts['錯誤'] || 0) + '、⚠可疑 ' + (rep.sevCounts['可疑'] || 0) + '、提醒 ' + (rep.sevCounts['提醒'] || 0) + '):');
    rep.issues.slice(0, 25).forEach(x => L.push(' ' + (x.sev === '錯誤' ? '❌' : x.sev === '可疑' ? '⚠' : '·') + ' ' + x.loc + '【' + x.kind + '】' + x.value + (x.course ? '(' + x.course + ')' : '') + ' → ' + x.action));
    if (rep.issues.length > 25) L.push(' …其餘請在網頁「上傳資料」頁查看完整清單');
  }
  return L.join('\n');
}

/* ---- 備用:從「匯入區」貼上的內容匯入 ---- */
function importStagingMenu() {
  menuGuard_();
  const ui = SpreadsheetApp.getUi();
  const st = ss_().getSheetByName(STAGING_SHEET);
  if (!st || st.getLastRow() < 2) { ui.alert('「匯入區」沒有資料。請把整張評核表(含標題列)貼到 A1 開始。'); return; }
  const rng = st.getDataRange();
  const merges = rng.getMergedRanges().map(m => [m.getRow() - 1, m.getColumn() - 1, m.getRow() + m.getNumRows() - 2, m.getColumn() + m.getNumColumns() - 2]);
  const dry = runImport_(rng.getValues(), merges, false);
  if (!dry.ok) { ui.alert(reportText_(dry)); return; }
  const force = dry.blocking > 0;
  const msg = reportText_(dry) + (force
    ? '\n\n⚠ 有 ' + dry.blocking + ' 項錯誤/可疑內容。建議先修正來源再匯入。\n若仍要匯入:有問題的欄位會留空,學年/學期/課程代碼有問題的列無法匯入。\n\n是否仍要匯入?'
    : '\n\n確定要匯入嗎?');
  if (ui.alert('匯入前檢查', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  withLock_(() => runImport_(rng.getValues(), merges, true, {}, force));
  ui.alert('已匯入。確認無誤後,可把「匯入區」的內容刪除。');
}

function rerouteAll() {
  menuGuard_();
  const ui = SpreadsheetApp.getUi();
  const sh = ss_().getSheetByName(DATA_SHEET);
  const data = readData_(sh);
  const n = data.length;
  if (n < 1) { ui.alert('資料總表沒有資料'); return; }
  const maps = loadMaps_(), accts = accountColleges_();
  let changed = 0, un = 0;
  const col = data.map(r => {
    if (String(r[COL.manual] || '').split('、').indexOf('歸屬學院') >= 0) {   // 手動指定的歸屬不重算
      const cur = String(r[COL.college]).trim();
      if (!cur) un++;
      return [cur];
    }
    const c = resolveCollege_(clean_(r[COL.orig]), clean_(r[COL.dept]), maps, accts);
    if (c !== String(r[COL.college]).trim()) changed++;
    if (!c) un++;
    return [c];
  });
  sh.getRange(2, COL.college + 1, n, 1).setValues(col);
  ui.alert('已重新計算:' + changed + ' 筆歸屬有變動;仍無法歸屬的有 ' + un + ' 筆。\n(在網頁「編輯」指定過的歸屬學院會保留;直接在資料總表改的會重新計算)');
}

function deleteTerm() {
  menuGuard_();
  const ui = SpreadsheetApp.getUi();
  const year = prompt_('要刪除的學年(例如 114)');
  if (!year) return;
  const term = prompt_('學期(1、2、暑1、暑2;留空 = 該學年全部)');
  if (term === null) return;
  const sh = ss_().getSheetByName(DATA_SHEET);
  const data = readData_(sh);
  const n = data.length;
  if (n < 1) { ui.alert('資料總表沒有資料'); return; }
  const hit = r => String(r[COL.year]).trim() === year && (!term || String(r[COL.term]).trim() === term);
  const keep = data.filter(r => !hit(r));
  const cnt = data.length - keep.length;
  if (!cnt) { ui.alert('沒有符合的資料'); return; }
  if (ui.alert('確認刪除', '將刪除 ' + year + ' 學年' + (term ? ' 第 ' + term + ' 學期' : '全部') + '共 ' + cnt + ' 筆,無法復原。確定嗎?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  sh.getRange(2, 1, n, DATA_HEADERS.length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, DATA_HEADERS.length).setValues(keep.map(safeRow_));
  ui.alert('已刪除 ' + cnt + ' 筆。');
}

/* ============ 網頁 ============ */
function doGet() {
  let title = '遠距教學評核查詢';
  try { title = settings_()['網站標題'] || title; } catch (e) {}
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function hash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function keyOf_(prefix, s) {
  return prefix + hash_('k', String(s).toLowerCase());
}

const LOCK_MSG = '錯誤次數過多,這個帳號已暫時鎖定。請 15 分鐘後再試,或請管理員重設密碼';
function login(username, password) {
  username = nfkc_(String(username || '')).trim();
  password = String(password || '');
  const cache = CacheService.getScriptCache();
  const failKey = keyOf_('fail_', username);
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILS) return { ok: false, msg: LOCK_MSG };

  const all0 = accountSheet_().getDataRange().getValues(), sc = all0[0].map(x => String(x).trim()).indexOf(ACC_STATE);
  const open = all0.slice(1).filter(x => String(x[1]).trim() && x[2] && !(sc >= 0 && String(x[sc]).trim() === ACC_OFF)), low = x => nfkc_(String(x[1])).trim().toLowerCase();
  const acc = username && (open.find(x => String(x[1]).trim() === username) || open.find(x => low(x) === username.toLowerCase()));
  if (acc && (hash_(String(acc[3]), password) === acc[2] || (nfkc_(password) !== password && hash_(String(acc[3]), nfkc_(password)) === acc[2]))) {
    cache.remove(failKey);
    const college = String(acc[0]).trim();
    const admin = college === ADMIN_ROLE;
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put('tok_' + token, JSON.stringify({ college: college, admin: admin, at: Date.now(), u: String(acc[1]).trim().toLowerCase(), in: Date.now() }), admin ? SESSION_SECONDS : IDLE_SECONDS);
    return { ok: true, token: token, college: college, admin: admin };
  }
  cache.put(failKey, String(fails + 1), LOCK_SECONDS);
  // 全站失敗次數過多(可能有人換帳號亂猜密碼)時,每次失敗多等一下,拖慢猜測速度;不影響正常登入
  let all = 0;
  try { all = Number(cache.get('fail_all') || 0) + 1; cache.put('fail_all', String(all), LOCK_SECONDS); } catch (e) {}
  Utilities.sleep(all > 30 ? 3000 : 800);
  const left = MAX_FAILS - fails - 1;
  return { ok: false, msg: left <= 0 ? LOCK_MSG : '帳號或密碼錯誤' + (left <= 2 ? '。再錯 ' + left + ' 次,這個帳號會鎖定 15 分鐘' : '') };
}

/** 網頁還在使用時,定時延長登入 */
function keepAlive(token) { session_(token); return true; }
function logout(token) {
  CacheService.getScriptCache().remove('tok_' + token);
}

function session_(token) {
  const c = CacheService.getScriptCache(), v = token && c.get('tok_' + token);
  if (!v) throw new Error('登入已逾時,請重新登入');
  const o = JSON.parse(v), now = Date.now();
  if (!o.admin && o.u && (kicked_()[o.u] || 0) >= o.in) { c.remove('tok_' + token); throw new Error('帳號設定已變更,請重新登入'); }   // 帳號被停用或改了密碼
  // 持續使用就自動延長登入(每 30 分鐘最多更新一次),避免編輯到一半被登出
  if (!o.at || now - o.at > (o.admin ? 1800000 : 300000)) { o.at = now; try { c.put('tok_' + token, JSON.stringify(o), o.admin ? SESSION_SECONDS : IDLE_SECONDS); } catch (e) {} }
  return o;
}

/** 管理員專用:上傳一張工作表的內容。commit=false 只檢查 */
function importRows(token, payload, commit, force, links) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  payload = payload || {};
  if (!Array.isArray(payload.rows)) throw new Error('檔案內容格式錯誤');
  if (payload.rows.length > 20000) throw new Error('單一工作表超過 20000 列,請分成多個檔案上傳');
  const off = { r: Number(payload.rowOffset) || 0, c: Number(payload.colOffset) || 0 };
  return commit ? withLock_(() => runImport_(payload.rows, payload.merges, true, off, !!force, links)) : runImport_(payload.rows, payload.merges, false, off);
}

/** 依識別碼找出資料總表中的那一列:先用「課程代碼」欄搜尋(只讀相符的幾列),找不到才整張讀取 */
let HIT_ = null;   // withUndo_ 剛找過的那一筆,動作本身不必再找一次
function findRow_(sh, key) {
  if (HIT_ && HIT_.key === key && sh && sh.getName && sh.getName() === DATA_SHEET) { const h = HIT_; HIT_ = null; return h.hit; }
  const n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1) return null;
  const code = String(key).split('|').slice(2).join('|').replace(/#\d+$/, '');
  const nc = DATA_HEADERS.length;
  if (code) {
    const hits = sh.getRange(2, COL.code + 1, n, 1).createTextFinder(code).matchEntireCell(true).findAll();
    for (let k = 0; k < hits.length; k++) {
      const rn = hits[k].getRow();
      const r = sh.getRange(rn, 1, 1, nc).getValues()[0];
      if (recKey_(r) === key) return { rn: rn, row: r };
    }
  }
  const all = readData_(sh), i = all.findIndex(x => recKey_(x) === key);
  return i < 0 ? null : { rn: i + 2, row: all[i] };
}

/** 查詢結果中每一列的顯示內容(queryData 與 updateRecord 共用) */
function showRow_(r, admin) {
  const v = r.map(x => String(x === null || x === undefined ? '' : x).trim());
  const out = [v[COL.year], v[COL.term], v[COL.mode], v[COL.code] + (seqOf_(r) > 1 ? ' #' + seqOf_(r) : ''), v[COL.name], v[COL.dept], v[COL.teacher],
               v[COL.result] + (v[COL.rnote] ? '(' + v[COL.rnote] + ')' : ''), v[COL.comment]];
  return admin ? [v[COL.college] || '(未歸屬)'].concat(out) : out;
}
/** 編輯視窗需要、但畫面上看不到的原始值:[評核結果, 評核備註, 原學院名稱, 手動修改欄位] */
function editExtra_(r) {
  const v = i => String(r[i] === null || r[i] === undefined ? '' : r[i]).trim();
  return [v(COL.result), v(COL.rnote), v(COL.orig), v(COL.manual)];
}

/** 管理員專用:讀取單筆資料的可編輯內容 */
function getRecord(token, key) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const hit = findRow_(ss_().getSheetByName(DATA_SHEET), key), r = hit && hit.row;
  if (!r) throw new Error('找不到這筆資料(可能已被刪除或更動),請重新查詢');
  const f = {};
  Object.keys(EDITABLE).forEach(k => { f[k] = String(r[EDITABLE[k]] == null ? '' : r[EDITABLE[k]]).trim(); });
  return { key: key, year: String(r[COL.year]).trim(), term: String(r[COL.term]).trim(), code: String(r[COL.code]).trim(), seq: seqOf_(r),
           orig: String(r[COL.orig]).trim(), fields: f,
           manual: String(r[COL.manual] || '').split('、').filter(Boolean), colleges: Object.keys(accountColleges_()),
           stop: (st => (st ? st.y + '|' + st.t : ''))(loadStops_()[String(r[COL.code]).trim()]),
           canStop: !!(exemptSpan_(r) || loadLinks_().byNew[String(r[COL.code]).trim()]) };
}

/** 管理員專用:修改單筆資料。被改過的欄位會記錄在「手動修改欄位」,之後重傳評核表不會覆蓋 */
function updateRecord(token, key, changes, clearManual) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  return withUndo_(key, [], () => {
    const sh = ensureDataSheet_();
    const hit = findRow_(sh, key);
    if (!hit) throw new Error('找不到這筆資料(可能已被刪除或更動),請重新查詢');
    const row = hit.row, accts = accountColleges_();
    const man = {};
    String(row[COL.manual] || '').split('、').filter(Boolean).forEach(k => { man[k] = 1; });
    const changed = [];
    Object.keys(changes || {}).forEach(k => {
      const ci = EDITABLE[k];
      if (ci === undefined) throw new Error('不能修改的欄位:' + k);
      let v = String(changes[k] == null ? '' : changes[k]).trim();
      if (k === '授課教師') v = normTeacher_(v);
      const cur = String(row[ci] == null ? '' : row[ci]).trim();
      if (v.length > 3000) throw new Error(k + ' 內容過長');
      if (k === '教學型態' && ['同步', '非同步', ''].indexOf(v) < 0) throw new Error('教學型態只能是「同步」或「非同步」');
      if (k === '評核結果' && v !== cur && RESULT_ORDER.indexOf(v) < 0) throw new Error('評核結果須為:' + RESULT_ORDER.join('、'));
      if (k === '歸屬學院' && v !== cur && v && !accts[v]) throw new Error('歸屬學院必須是有帳號的單位');
      if (v !== cur) { row[ci] = v; man[k] = 1; changed.push(k); }
    });
    if (clearManual) Object.keys(man).forEach(k => { delete man[k]; });
    row[COL.manual] = Object.keys(man).join('、');
    sh.getRange(hit.rn, 1, 1, DATA_HEADERS.length).setValues([safeRow_(row)]);
    // 回傳更新後的這一列,網頁直接替換,不必重新查詢整張表
    return { ok: true, changed: changed, row: showRow_(row, true), ex: editExtra_(row), manual: row[COL.manual] !== '',
             cwhy: collegeWhy_(row.map(x => String(x === null || x === undefined ? '' : x).trim()), loadMaps_()) };
  });
}

/** 學院範圍完全由 token 決定,前端無法指定要看哪個學院(管理員除外,可看全部) */
function queryData(token, f) {
  const s = session_(token), ct = currentTerm_();
  return cached_(['q', s.admin ? '#admin' : s.college, ct.y + '-' + ct.t, JSON.stringify(f || {})], () => queryDataRaw_(token, f));
}
/** 一筆資料是否符合所有關鍵字(words 已轉成半形小寫) */
function hit_(r, words, more) {
  const s = i => nfkc_(String(r[i] === null || r[i] === undefined ? '' : r[i])).trim().toLowerCase();
  const text = [s(COL.code), s(COL.name), s(COL.dept), s(COL.teacher), nfkc_(String(more || '')).toLowerCase()];
  const y = s(COL.year), t = s(COL.term), res = s(COL.result), note = s(COL.rnote), mode = s(COL.mode);
  return words.every(w => {
    if (text.some(c => c.indexOf(w) >= 0)) return true;
    let m = w.match(/^(\d{2,3})(?:-|學年度?第?)(1|2|暑1|暑2)(?:學期)?$/);
    if (m) return y === m[1] && t === m[2];
    m = w.match(/^(\d{2,3})(?:學年度?)?$/);
    if (m) return y === m[1];
    m = w.match(/^第?(1|2)學期$/);
    if (m) return t === m[1];
    if (w === '尚無結果') return res === '';
    if (w === res || w === mode) return true;
    if (w.length > 1 && /[\u4e00-\u9fff]/.test(w) && (res + ' ' + note).indexOf(w) >= 0) return true;
    const p = w.replace(/(老師|教授|講師)$/, '');
    return p !== w && p.length > 1 && s(COL.teacher).indexOf(p) >= 0;
  });
}
function queryDataRaw_(token, f) {
  const s = session_(token);
  f = f || {};
  const raw = readData_(ss_().getSheetByName(DATA_SHEET));
  const all = raw.map(r => r.map(v => String(v === null || v === undefined ? '' : v).trim()))
    .filter(r => r[COL.code] !== '' && (s.admin || r[COL.college] === s.college));
  all.forEach(r => { if (!r[COL.college]) r[COL.college] = '(未歸屬)'; });
  let SJ = { label: () => '', stops: {} };
  try { SJ = stopJudge_(raw, loadLinks_()); } catch (e) {}
  const cx = carryExempt_(raw, all);
  if (cx.replace.size) for (let i = 0; i < all.length; i++) all[i] = cx.replace.get(all[i]) || all[i];   // 已銜接的新代碼課程:顯示為免評延續
  cx.forEach(r => all.push(r));
  const BLANK = '(空白)';
  const disp = (r, i) => (r[i] === '' ? BLANK : r[i]);
  const uniqD = i => {
    const set = new Set(all.map(r => disp(r, i)));
    const vals = Array.from(set).filter(v => v !== BLANK);
    return { vals: vals, blank: set.has(BLANK) };
  };
  const byOrder = (a, b) => (TERM_ORDER[a] || 9) - (TERM_ORDER[b] || 9);
  const cOrd = x => { const i = COLLEGE_ORDER.indexOf(x); return i < 0 ? (x === '(未歸屬)' ? 999 : 500) : i; };
  const withBlank = u => u.vals.concat(u.blank ? [BLANK] : []);
  const mu = uniqD(COL.mode), du = uniqD(COL.dept), ru = uniqD(COL.result);
  const opts = {
    year: Array.from(new Set(all.map(r => r[COL.year]).filter(Boolean))).sort((a, b) => b - a),
    term: Array.from(new Set(all.map(r => r[COL.term]).filter(Boolean))).sort(byOrder),
    mode: withBlank({ vals: mu.vals.sort((a, b) => (a === '同步' ? 0 : 1) - (b === '同步' ? 0 : 1) || a.localeCompare(b)), blank: mu.blank }),
    dept: withBlank({ vals: du.vals.sort(), blank: du.blank }),
    result: withBlank({ vals: ru.vals.sort((a, b) => (RESULT_ORDER.indexOf(a) + 1 || 99) - (RESULT_ORDER.indexOf(b) + 1 || 99)), blank: ru.blank })
  };
  if (s.admin) opts.college = Array.from(new Set(all.map(r => r[COL.college]))).sort((a, b) => cOrd(a) - cOrd(b) || a.localeCompare(b));

  const has = (a, v) => { a = [].concat(a == null || a === '' ? [] : a).map(String); return a.length === 0 || a.indexOf(v) >= 0; };
  const words = nfkc_(String(f.q || '')).trim().split(/\s+/).filter(Boolean).map(w => w.toLowerCase());
  const rows = all.filter(r =>
    (!s.admin || has(f.college, r[COL.college])) &&
    has(f.year, r[COL.year]) && has(f.term, r[COL.term]) && has(f.mode, disp(r, COL.mode)) &&
    has(f.dept, disp(r, COL.dept)) && has(f.result, disp(r, COL.result)) &&
    (!f.hasComment || r[COL.comment] !== '') &&
    (!f.hideFuture || !r._future) &&
    (!words.length || hit_(r, words, r[COL.comment])));
  rows.sort((a, b) => (b[COL.year] - a[COL.year]) || byOrder(a[COL.term], b[COL.term]) ||
                      cOrd(a[COL.college]) - cOrd(b[COL.college]) || a[COL.code].localeCompare(b[COL.code]) || seqOf_(a) - seqOf_(b));
  const headers = ['學年', '學期', '教學型態', '課程代碼', '課程名稱', '開課系所', '授課教師', '評核結果', '審查意見'];
  const out = rows.map(r => showRow_(r, s.admin));
  const res = { college: s.college, admin: s.admin, headers: s.admin ? ['學院'].concat(headers) : headers,
                rows: out.slice(0, MAX_ROWS), total: rows.length, opts: opts,
                carry: rows.slice(0, MAX_ROWS).map(r => r._carry || ''),    // 非空 = 免評延續顯示的列
                future: rows.slice(0, MAX_ROWS).map(r => !!r._future),       // true = 尚未開課(晚於目前學期)
                stop: rows.slice(0, MAX_ROWS).map(r => (r._carry && !r._linked) ? '' : SJ.label(r[COL.code])),   // 停開標示
                // 歷史紀錄用的識別碼(免評延續列 = 原本那筆免評資料)
                hk: rows.slice(0, MAX_ROWS).map(r => (r._carry && !r._linked) ? (r._src || '') :
                      recKey_(r._linked ? r._orig : r)),
                term: termLabel_(currentTerm_().y, currentTerm_().t) };
  if (s.admin) {   // 管理員才有:每列的識別碼與「是否手動修改過」,供網頁編輯用(延續列不是真正的資料,不能編輯)
    const base = r => (r._linked ? r._orig : r);   // 銜接列是正式資料,可編輯(以原始內容編輯)
    res.keys = rows.slice(0, MAX_ROWS).map(r => r._carry && !r._linked ? null : recKey_(base(r)));
    res.manual = rows.slice(0, MAX_ROWS).map(r => !(r._carry && !r._linked) && base(r)[COL.manual] !== '');
    res.ex = rows.slice(0, MAX_ROWS).map(r => {
      if (r._carry && !r._linked) return null;
      const st = SJ.stops[r[COL.code]];
      // [評核結果, 評核備註, 原學院, 手動欄位, 停開起算(學年|學期), 是否為免評延續來源]
      return editExtra_(base(r)).concat([st ? st.y + '|' + st.t : '', !!(r._linked || exemptSpan_(base(r)))]);
    });   // 編輯視窗可立即開啟,不必再向伺服器讀取
    res.colleges = Object.keys(accountColleges_());
    const maps = loadMaps_();
    res.cwhy = rows.slice(0, MAX_ROWS).map(r => collegeWhy_(r, maps));   // 學院名稱有轉換時的說明
  }
  return res;
}

/* ============ 免評延續顯示 ============
 * 只在查詢時產生,不寫入資料總表;一旦上傳了該學年該學期的正式資料,就以正式資料為準。
 * 兩種免評會延續到後續學年的「同一學期」:
 *  1. 年度區間免評:評核備註寫「114-115免評」→ 免評到 115 學年。
 *  2. 通過認證免評:評核備註含「認證」或「通過」→ 自通過的學期起連續 5 學年免評。
 *     通過的學期:備註寫了梯次(例如「通過1132梯次」= 113 學年第 2 學期)就以梯次為準,否則以該筆資料的學年學期為準。
 *     例:113-2 通過 → 免評至 118-2。
 * 顯示範圍:只顯示「目前學期」到「下學年同一學期」之間(例如目前 115-1 → 顯示到 116-1);
 *          已過去的學期不補顯示,更遠的未來先不顯示。晚於目前學期的列標示為「尚未開課」,可在網頁一鍵隱藏。 */
const EXEMPT_RANGE_RE = /(\d{3})\s*[-–—~～至到]\s*(\d{3})\s*免評/;
const CERT_YEARS = 5;
/** 免評年度:「114-115免評」= 114 到 115;「110、114免評」= 只有 110 與 114 這幾個學年 */
const EXEMPT_LIST_RE = /((?:\d{3}\s*[、,]\s*)+\d{3})\s*免評/;
function exemptRange_(note) {
  const s = nfkc_(String(note || ''));
  let m = s.match(EXEMPT_RANGE_RE);
  if (m) {
    const a = Number(m[1]), b = Number(m[2]);
    return b >= a ? { from: a, to: b, text: a + '-' + b + '免評' } : null;
  }
  m = s.match(EXEMPT_LIST_RE);
  if (m) {
    const ys = m[1].split(/[、,]/).map(x => Number(x.trim())).filter(Boolean).sort((x, y) => x - y);
    return { from: ys[0], to: ys[ys.length - 1], list: ys, text: ys.join('、') + '免評' };
  }
  return null;
}
function isCertNote_(note) { return /認證|通過/.test(nfkc_(String(note || ''))); }
/** 備註中的通過梯次,例如「通過1132梯次」→ {y:113, t:'2'};沒有則回傳 null */
function certBatch_(note) {
  const m = nfkc_(String(note || '')).match(/(\d{3})\s*([12])\s*梯次/);
  return m ? { y: Number(m[1]), t: m[2] } : null;
}
/** 學年學期的先後順序值(同一學年內:1 → 2 → 暑1 → 暑2) */
function termOrd_(y, t) { return Number(y) * 4 + ((TERM_ORDER[String(t)] || 1) - 1); }
/** 「學期日期」表:管理者自訂各學期起訖,系統依今天落在哪一列判斷「目前學期」。
 *  預設依常見學期制:第 1 學期 8/1 ~ 隔年 1/31、第 2 學期 2/1 ~ 7/31;暑修(暑1/暑2)依當年公告填寫。
 *  多列同時涵蓋今天時(例如暑修跨在第 2 學期與下學年第 1 學期之間)→ 取期間最短的那一列(也就是暑修)。 */
const TERM_SHEET = '學期日期';
const TERM_HEADERS = ['學年', '學期', '開始日', '結束日', '備註'];
let TERM_CACHE_ = null;
function termTable_() {
  if (TERM_CACHE_) return TERM_CACHE_;
  const out = [];
  try {
    const sh = ss_().getSheetByName(TERM_SHEET);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach((r, i) => {
        const y = String(r[0]).trim(), t = normTermCell_(r[1]), s = toDate_(r[2]), e = toDate_(r[3]);
        if (!/^\d{2,3}$/.test(y) || !t || !s || !e || e < s) return;
        out.push({ y: Number(y), t: t, s: s.getTime(), e: e.getTime() + 864e5, row: i + 2 });   // 結束日當天也算
      });
    }
  } catch (err) {}
  return (TERM_CACHE_ = out);
}
function normTermCell_(v) {
  const t = String(v === null || v === undefined ? '' : v).trim().replace(/^第\s*/, '').replace(/\s*學期$/, '');
  if (/^暑/.test(t)) return /[一1]/.test(t) ? '暑1' : /[二2]/.test(t) ? '暑2' : '';
  return /^[1一上]$/.test(t) ? '1' : /^[2二下]$/.test(t) ? '2' : '';
}
/** 目前學期:先查「學期日期」表;表中沒有涵蓋今天的列時,依常見學期制推算(8–1 月 = 第 1 學期,2–7 月 = 第 2 學期) */
function currentTerm_(d) {
  d = d || new Date();
  const now = d.getTime(), T = termTable_();
  let hit = T.filter(x => x.s <= now && now < x.e);
  if (!hit.length) {   // 學期之間的空檔:沿用最近一個已開始的學期(但不超過 200 天前結束的)
    const past = T.filter(x => x.s <= now && now - x.e < 200 * 864e5);
    const last = past.reduce((m, x) => (!m || x.s > m.s ? x : m), null);
    if (last) hit = [last];
  }
  if (hit.length) {
    hit.sort((a, b) => ((a.e - a.s) - (b.e - b.s)) || (b.s - a.s));
    return { y: hit[0].y, t: hit[0].t };
  }
  const m = d.getMonth() + 1, roc = d.getFullYear() - 1911;
  if (m >= 8) return { y: roc, t: '1' };
  return { y: roc - 1, t: m === 1 ? '1' : '2' };
}
function termLabel_(y, t) { return y + ' 學年' + (/^\d$/.test(String(t)) ? '第 ' + t + ' 學期' : String(t)); }
/** 一筆免評資料的延續範圍:{ endOrd, why, kind, list } 或 null(不是會延續的免評) */
function exemptSpan_(r) {
  if (String(r[COL.result]).trim() !== '免評') return null;
  const y0 = Number(r[COL.year]), t0 = String(r[COL.term]).trim();
  if (!y0 || !TERM_ORDER[t0]) return null;
  const note = String(r[COL.rnote] || '');
  const rg = exemptRange_(note);
  if (rg) return { endOrd: termOrd_(rg.to, t0), why: rg.text, kind: 'range', list: rg.list || null };
  if (isCertNote_(note)) {
    const b = certBatch_(note) || { y: y0, t: t0 };
    return { endOrd: termOrd_(b.y + CERT_YEARS, b.t), kind: 'cert', list: null,
             why: '通過認證:' + termLabel_(b.y, b.t) + '起 ' + CERT_YEARS + ' 學年免評,至 ' + termLabel_(b.y + CERT_YEARS, b.t) };
  }
  return null;
}
/** 這筆免評是否延續到 (y, t) 這個學期(同一種學期、晚於原學期、在範圍內) */
function exemptCovers_(r, y, t) {
  const sp = exemptSpan_(r);
  if (!sp || String(t) !== String(r[COL.term]).trim() || Number(y) <= Number(r[COL.year])) return null;
  if (termOrd_(y, t) > sp.endOrd || (sp.list && sp.list.indexOf(Number(y)) < 0)) return null;
  return sp;
}

/* ============ 課程銜接 ============
 * 課程換開課單位後代碼會改變。管理員在匯入檢查時確認「新代碼 = 原課程的延續」後記錄在此表:
 * 原課程的免評延續會改套用到新代碼那一筆(新課程尚無評核結果時顯示為「免評延續」),不再另外顯示一列舊代碼。
 * 兩筆原始資料都保留,不會互相取代。 */
const LINK_SHEET = '課程銜接';
const LINK_HEADERS = ['新學年', '新學期', '新課程代碼', '新課程名稱', '原課程代碼', '原課程名稱', '授課教師', '建立時間', '備註'];
function loadLinks_() { return memo_('loadLinks_', loadLinks_Raw_); }
function loadLinks_Raw_() {
  const sh = ss_().getSheetByName(LINK_SHEET), byOld = {}, byNew = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(r => {
    const y = String(r[0]).trim(), t = normTermCell_(r[1]) || String(r[1]).trim(), nc = String(r[2]).trim(), oc = String(r[4]).trim();
    if (!/^\d{2,3}$/.test(y) || !TERM_ORDER[t] || !nc || !oc || nc === oc) return;
    const L = { y: Number(y), t: t, from: termOrd_(y, t), newCode: nc, oldCode: oc };
    (byOld[oc] = byOld[oc] || []).push(L);
    byNew[nc] = L;
  });
  return { byOld: byOld, byNew: byNew };
}
function ensureLinkSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(LINK_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LINK_SHEET);
    sh.getRange(1, 1, 1, LINK_HEADERS.length).setValues([LINK_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 5).setNumberFormat('@');
  }
  return sh;
}
/** 匯入檢查:找出「代碼是新的,但與先前某門課的課名相同/相似、授課教師相同」的資料,請管理員確認是否延續計算
 *  (原課程免評延續到本學期、或課名有變動但要接續優良資格) */
function linkSuggest_(batch, existing) {
  const links = loadLinks_(), idx = courseIndex_(existing), no = loadNoLinks_();
  const T = r => String(r == null ? '' : r).trim();
  const out = [], seen = {};
  Object.keys(batch).forEach(key => {
    const rec = batch[key], y = T(rec[COL.year]), t = T(rec[COL.term]), code = T(rec[COL.code]);
    if (!code || seqOf_(rec) > 1 || links.byNew[code] || !TERM_ORDER[t]) return;
    const own = idx[code];
    if (own && Array.from(own.ords).some(o => o !== termOrd_(y, t))) return;     // 這個代碼以前就有開過,不是新代碼
    if (!awardName_(rec[COL.name]) || !awardTeacher_(rec[COL.teacher])) return;
    let best = null;
    sameTeacherCodes_(idx, rec[COL.teacher]).forEach(oc => {
      if (oc === code || no.has(code + '>' + oc)) return;
      const m = matchOld_(rec[COL.name], rec[COL.teacher], y, t, idx[oc], rec[COL.dept]);
      if (m && (!best || m.score > best.m.score)) best = { oc: oc, m: m };
    });
    if (!best) return;
    const sg = suggestRow_(rec, idx[best.oc].latest, best.m);
    if (seen[sg.id]) return;
    seen[sg.id] = 1;
    out.push(sg);
  });
  return out.sort((a, b) => b.score - a.score);
}

/* ---------- 相似課程判斷(上傳檢查與「課程對照」頁共用) ---------- */
function simName_(n) { return awardName_(n).replace(/[()（）【】\[\]「」『』《》〈〉:：,，.、\-－_—\s]/g, ''); }
/** 課名中的級別(一、二、上、下、I、II、1、2…):兩邊都有且不同 → 視為不同課程(例如「英文寫作(一)」與「英文寫作(二)」) */
function levelTok_(n) {
  const s = nfkc_(String(n || ''));
  const m = s.match(/[(（]\s*([一二三四五六上下]|[IVX]{1,4}|[ⅠⅡⅢⅣ]|\d{1,2})\s*[)）]\s*(?:[-－]?網)?\s*$/) || s.match(/([一二三四上下]|[IVX]{1,4}|\d{1,2})\s*(?:[-－]?網)?\s*$/);
  if (!m) return '';
  return ({ '一': '1', '二': '2', '三': '3', '四': '4', '五': '5', '六': '6', '上': '1', '下': '2', 'I': '1', 'II': '2', 'III': '3', 'IV': '4', 'Ⅰ': '1', 'Ⅱ': '2', 'Ⅲ': '3', 'Ⅳ': '4' })[m[1]] || m[1];
}
/** 課名相似度(0~1):字元二元組 Dice 係數;一方包含另一方時至少 0.8 */
function nameSim_(a, b) {
  a = simName_(a); b = simName_(b);
  if (!a || !b) return 0;
  if (a === b) return 1;
  const bg = s => { const o = {}; for (let i = 0; i < s.length - 1; i++) { const k = s.substr(i, 2); o[k] = (o[k] || 0) + 1; } return o; };
  const A = bg(a), B = bg(b);
  let inter = 0, na = 0, nb = 0;
  Object.keys(A).forEach(k => { na += A[k]; if (B[k]) inter += Math.min(A[k], B[k]); });
  Object.keys(B).forEach(k => { nb += B[k]; });
  let d = na + nb ? 2 * inter / (na + nb) : 0;
  if ((a.length >= 3 && b.indexOf(a) >= 0) || (b.length >= 3 && a.indexOf(b) >= 0)) d = Math.max(d, 0.8);
  return d;
}
/** 依代碼彙整課程:{ code: { code, first, last, ords:Set, latest(row), teachers:Set, rows } } */
function courseIndex_(raw) {
  const T = v => String(v == null ? '' : v).trim(), idx = {};
  raw.forEach(r => {
    const c = T(r[COL.code]), t = T(r[COL.term]);
    if (!c || !TERM_ORDER[t] || !/^\d+$/.test(T(r[COL.year]))) return;
    const o = termOrd_(r[COL.year], t);
    const x = idx[c] = idx[c] || { code: c, first: o, last: o, ords: new Set(), latest: r, teachers: new Set(), rows: [] };
    x.ords.add(o); x.rows.push(r);
    if (o < x.first) x.first = o;
    if (o >= x.last) { x.last = o; x.latest = r; }
    awardTeacher_(r[COL.teacher]).split('、').filter(Boolean).forEach(n => x.teachers.add(n));
  });
  const byT = {};
  Object.keys(idx).forEach(c => idx[c].teachers.forEach(n => { (byT[n] = byT[n] || new Set()).add(c); }));
  Object.defineProperty(idx, '_byT', { value: byT, enumerable: false });
  return idx;
}
/** 與 teacher 有共同授課教師的課程代碼(縮小比對範圍) */
function sameTeacherCodes_(idx, teacher) {
  const o = new Set();
  awardTeacher_(teacher).split('、').filter(Boolean).forEach(n => (idx._byT[n] || new Set()).forEach(c => o.add(c)));
  return Array.from(o);
}
/** 新課程(代碼第一次出現於 ord,課名 name、教師 teacher)與舊課程 old 的相似評估;不像就回傳 null */
function matchOld_(name, teacher, y, t, old, dept) {
  const ord = termOrd_(y, t);
  if (old.last >= ord || ord - old.last > 16) return null;          // 舊代碼要在新學期之前結束,且 4 學年內有開過
  const tn = awardTeacher_(teacher).split('、').filter(Boolean);
  if (!tn.length || !tn.some(n => old.teachers.has(n))) return null;   // 至少一位授課教師相同
  const on = old.latest[COL.name], la = levelTok_(name), lb = levelTok_(on);
  if (la && lb && la !== lb) return null;                           // (一) vs (二) 之類 → 不同課
  const sim = nameSim_(name, on);
  const ex = old.rows.filter(r => exemptCovers_(r, y, t)).sort((a, b) => termOrd_(b[COL.year], b[COL.term]) - termOrd_(a[COL.year], a[COL.term]))[0];
  const same = sim === 1 && awardTeacher_(teacher) === awardTeacher_(old.latest[COL.teacher]);
  // 課名+教師完全相同時,優良獎勵本來就會合併計算,只有「免評延續」需要銜接
  if (same ? !ex : sim < 0.6) return null;
  const aplus = old.rows.filter(awardOk_).length;
  const why = [sim === 1 ? '課名相同' : '課名相似 ' + Math.round(sim * 100) + '%', '授課教師相同'];
  if (ex) why.push('原課程免評延續到本學期');
  if (aplus) why.push('原課程有 ' + aplus + ' 次符合優良條件');
  const sameDept = !!String(dept || '').trim() && old.rows.some(r => String(r[COL.dept] || '').trim() === String(dept).trim());
  if (sameDept) why.splice(2, 0, '開課單位相同');   // 放在「授課教師相同」後面
  return { sim: sim, ex: ex || null, score: sim + (ex ? 0.3 : 0) + (aplus ? 0.1 : 0) + (sameDept ? 0.05 : 0) + 0.15 * (1 - (ord - old.last) / 16), why: why };   // 越近期結束的舊代碼越可能是前身
}
/** 全部資料中「新代碼可能是舊課程延續」的建議(課程對照頁) */
function linkScan_(raw, links) {
  const idx = courseIndex_(raw), out = [], no = loadNoLinks_();
  const T = v => String(v == null ? '' : v).trim();
  const codes = Object.keys(idx), C = currentTerm_(), lim = termOrd_(C.y, C.t) - 16;
  codes.forEach(nc => {
    const n = idx[nc];
    if (links.byNew[nc] || n.first < lim) return;
    const fr = n.rows.filter(r => termOrd_(r[COL.year], r[COL.term]) === n.first)[0];
    let best = null;
    sameTeacherCodes_(idx, fr[COL.teacher]).forEach(oc => {
      if (oc === nc || (links.byOld[oc] || []).length || no.has(nc + '>' + oc)) return;
      const m = matchOld_(fr[COL.name], fr[COL.teacher], T(fr[COL.year]), T(fr[COL.term]), idx[oc], fr[COL.dept]);
      if (m && (!best || m.score > best.m.score)) best = { oc: oc, m: m };
    });
    if (best) out.push(suggestRow_(fr, idx[best.oc].latest, best.m));
  });
  return out.sort((a, b) => b.score - a.score).slice(0, 80);
}
function suggestRow_(rec, old, m) {
  const T = v => String(v == null ? '' : v).trim();
  const y = T(rec[COL.year]), t = T(rec[COL.term]), code = T(rec[COL.code]), x = m.ex || old;
  return { id: y + '|' + t + '|' + code + '>' + T(old[COL.code]), y: y, t: t, code: code, name: T(rec[COL.name]), teacher: T(rec[COL.teacher]),
           dept: T(rec[COL.dept]), college: T(rec[COL.college]), score: Math.round(m.score * 100) / 100, sim: Math.round(m.sim * 100), why: m.why,
           from: { code: T(old[COL.code]), y: T(x[COL.year]), t: T(x[COL.term]), name: T(old[COL.name]), dept: T(old[COL.dept]), college: T(old[COL.college]),
                   note: m.ex ? T(m.ex[COL.rnote]) : '', why: m.ex ? (exemptSpan_(m.ex) || {}).why || '' : '', lastY: T(old[COL.year]), lastT: T(old[COL.term]) } };
}

/** 管理員:課程對照頁資料(既有對照、智慧建議、課程搜尋) */
function getLinkAdmin(token, q) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const ct = currentTerm_();
  return cached_(['l', ct.y + '-' + ct.t, String(q || '')], () => getLinkAdminRaw_(token, q));
}
function getLinkAdminRaw_(token, q) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const raw = readData_(ss_().getSheetByName(DATA_SHEET)), links = loadLinks_(), idx = courseIndex_(raw);
  const T = v => String(v == null ? '' : v).trim();
  const info = c => { const x = idx[c]; if (!x) return null; const r = x.latest;
    return { code: c, name: T(r[COL.name]), teacher: T(r[COL.teacher]), dept: T(r[COL.dept]), college: T(r[COL.college]),
             first: termLabelOrd_(x.first), last: termLabelOrd_(x.last), n: x.rows.length }; };
  const sh = ss_().getSheetByName(LINK_SHEET), list = [];
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, LINK_HEADERS.length).getValues().forEach((r, i) => {
    const nc = T(r[2]), oc = T(r[4]);
    if (!nc && !oc) return;
    list.push({ row: i + 2, y: T(r[0]), t: T(r[1]), newCode: nc, oldCode: oc, newInfo: info(nc), oldInfo: info(oc),
                newName: T(r[3]), oldName: T(r[5]), at: r[7] instanceof Date ? Utilities.formatDate(r[7], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : T(r[7]), note: T(r[8]) });
  });
  let found = [];
  q = T(q);
  if (q) {
    const w = q.toLowerCase().split(/\s+/).filter(Boolean);
    found = Object.keys(idx).map(info).filter(x => { const h = (x.code + ' ' + x.name + ' ' + x.teacher + ' ' + x.dept).toLowerCase(); return w.every(k => h.indexOf(k) >= 0); })
      .sort((a, b) => idx[b.code].last - idx[a.code].last).slice(0, 60);
  }
  const nsh = ss_().getSheetByName(NOLINK_SHEET), dism = [];
  if (nsh && nsh.getLastRow() > 1) nsh.getRange(2, 1, nsh.getLastRow() - 1, 5).getValues().forEach(r => {
    if (T(r[0]) && T(r[1])) dism.push({ newCode: T(r[0]), oldCode: T(r[1]), newInfo: info(T(r[0])), oldInfo: info(T(r[1])), newName: T(r[2]), oldName: T(r[3]),
      at: r[4] instanceof Date ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : T(r[4]) });
  });
  let tchg = [];
  try { tchg = teacherChanges_(raw); } catch (e) {}
  return { links: list.reverse(), suggest: linkScan_(raw, links), found: found, dismissed: dism.reverse(), tchg: tchg };
}
function termLabelOrd_(o) { return Math.floor(o / 4) + '-' + ['1', '2', '暑1', '暑2'][o % 4]; }
/** 管理員:手動建立對照(新代碼延續舊代碼),起算學期預設為新代碼第一次出現的學期 */
function addLink(token, oldCode, newCode, y, t) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  oldCode = String(oldCode || '').trim(); newCode = String(newCode || '').trim();
  if (!oldCode || !newCode || oldCode === newCode) throw new Error('請選擇兩門不同的課程');
  return withUndo_(null, [LINK_SHEET, NOLINK_SHEET], () => {
    const raw = readData_(ss_().getSheetByName(DATA_SHEET)), idx = courseIndex_(raw), links = loadLinks_();
    if (!idx[oldCode] || !idx[newCode]) throw new Error('找不到課程代碼,請重新搜尋');
    if (links.byNew[newCode]) throw new Error(newCode + ' 已經對照到 ' + links.byNew[newCode].oldCode + ',請先刪除原本的對照');
    for (let c = oldCode, k = 0; c && k < 20; k++) { if (c === newCode) throw new Error('這樣會形成循環對照'); c = links.byNew[c] && links.byNew[c].oldCode; }
    if (!y || !t) { const o = idx[newCode].first; y = Math.floor(o / 4); t = ['1', '2', '暑1', '暑2'][o % 4]; }
    t = normTermCell_(t) || String(t);
    if (!/^\d{2,3}$/.test(String(y)) || !TERM_ORDER[t]) throw new Error('起算學期格式錯誤');
    const nr = idx[newCode].latest, or = idx[oldCode].latest;
    writeLinks_([{ y: String(y), t: t, code: newCode, name: String(nr[COL.name]).trim(), teacher: String(nr[COL.teacher]).trim(),
                   from: { code: oldCode, name: String(or[COL.name]).trim(), y: String(or[COL.year]).trim(), t: String(or[COL.term]).trim(), dept: String(or[COL.dept]).trim() } }], '課程對照頁手動建立');
    return { ok: true, codes: [newCode] };
  });
}
/** 管理員:一次建立多筆系統建議(只接受本次重新計算後仍在建議清單中的項目) */
function addLinksBulk(token, ids) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  return withUndo_(null, [LINK_SHEET, NOLINK_SHEET], () => {
    const raw = readData_(ss_().getSheetByName(DATA_SHEET));
    const want = new Set([].concat(ids || []).map(String));
    const pick = linkScan_(raw, loadLinks_()).filter(x => want.has(x.id));
    return { ok: true, n: writeLinks_(pick, '課程對照頁批次建立'), codes: pick.map(x => x.code) };
  });
}
function delLink(token, row, newCode) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  return withUndo_(null, [LINK_SHEET, NOLINK_SHEET], () => {
    const sh = ss_().getSheetByName(LINK_SHEET);
    row = Number(row);
    if (!sh || !(row >= 2) || row > sh.getLastRow() || String(sh.getRange(row, 3).getValue()).trim() !== String(newCode).trim())
      throw new Error('對照表已被修改,請重新整理後再試');
    sh.deleteRow(row);
    return { ok: true };
  });
}

/* 排除清單:管理員確認「不是同一門」的建議,之後不再出現 */
const NOLINK_SHEET = '對照排除';
const NOLINK_HEADERS = ['新課程代碼', '原課程代碼', '新課程名稱', '原課程名稱', '設定時間'];
function loadNoLinks_() { return memo_('loadNoLinks_', loadNoLinks_Raw_); }
function loadNoLinks_Raw_() {
  const sh = ss_().getSheetByName(NOLINK_SHEET), o = new Set();
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { const a = String(r[0]).trim(), b = String(r[1]).trim(); if (a && b) o.add(a + '>' + b); });
  return o;
}
/** 管理員:排除/還原一組建議(on=true 排除) */
function dismissLink(token, oldCode, newCode, on) { return dismissLinks(token, [[oldCode, newCode]], on); }
/** 管理員:一次把多組建議標為(或取消)「不是同一門」;pairs = [[原代碼, 新代碼], ...]。一次讀寫,不再逐筆呼叫 */
function dismissLinks(token, pairs, on) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const P = [].concat(pairs || []).map(p => [String(p && p[0] || '').trim(), String(p && p[1] || '').trim()]).filter(p => p[0] && p[1]);
  if (!P.length) throw new Error('缺少課程代碼');
  if (P.length > 500) throw new Error('一次最多 500 筆');
  const want = new Set(P.map(p => p[1] + '>' + p[0]));
  return withUndo_(null, [LINK_SHEET, NOLINK_SHEET], () => {
    let sh = ss_().getSheetByName(NOLINK_SHEET);
    if (!sh) {
      sh = ss_().insertSheet(NOLINK_SHEET);
      sh.getRange(1, 1, 1, NOLINK_HEADERS.length).setValues([NOLINK_HEADERS]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 2).setNumberFormat('@');
    }
    let add = [];
    if (on) {
      const idx = courseIndex_(readData_(ss_().getSheetByName(DATA_SHEET)));
      const nm = c => (idx[c] ? String(idx[c].latest[COL.name]).trim() : '');
      const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      add = P.map(p => safeRow_([p[1], p[0], nm(p[1]), nm(p[0]), now]));
    }
    rewriteRows_(sh, NOLINK_HEADERS.length, r => !want.has(String(r[0]).trim() + '>' + String(r[1]).trim()), add);
    return { ok: true, n: P.length };
  });
}
/** 管理員:依新課程代碼取消對照(可一次多筆,用於「取消對照」與「復原」) */
function delLinksByNew(token, codes) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const want = new Set([].concat(codes || []).map(c => String(c).trim()).filter(Boolean));
  if (!want.size) return { ok: true, n: 0 };
  return withUndo_(null, [LINK_SHEET, NOLINK_SHEET], () => {
    const sh = ss_().getSheetByName(LINK_SHEET);
    if (!sh || sh.getLastRow() < 2) return { ok: true, n: 0 };
    const n = rewriteRows_(sh, LINK_HEADERS.length, r => !want.has(String(r[2]).trim()), []);
    return { ok: true, n: n };
  });
}
/** 管理員:核對小窗,兩門課的歷年完整資料 */
function getLinkCompare(token, oldCode, newCode) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const T = v => String(v == null ? '' : v).trim();
  const raw = readData_(ss_().getSheetByName(DATA_SHEET)), idx = courseIndex_(raw), links = loadLinks_();
  let SJ = { label: () => '' };
  try { SJ = stopJudge_(raw, links); } catch (e) {}
  const side = c => {
    const x = idx[c];
    if (!x) return { code: c, missing: true, rows: [] };
    const rows = x.rows.slice().sort((a, b) => termOrd_(b[COL.year], b[COL.term]) - termOrd_(a[COL.year], a[COL.term]) || seqOf_(a) - seqOf_(b));
    const r = x.latest;
    return { code: c, name: T(r[COL.name]), teacher: T(r[COL.teacher]), dept: T(r[COL.dept]), college: T(r[COL.college]),
             first: termLabelOrd_(x.first), last: termLabelOrd_(x.last), stop: SJ.label(c), aplus: x.rows.filter(awardOk_).length,
             rows: rows.map(q => { const sp = exemptSpan_(q);
               return { yt: T(q[COL.year]) + '-' + T(q[COL.term]) + (seqOf_(q) > 1 ? ' #' + seqOf_(q) : ''), mode: T(q[COL.mode]), name: T(q[COL.name]), teacher: T(q[COL.teacher]),
                        dept: T(q[COL.dept]), college: T(q[COL.college]), result: T(q[COL.result]), rnote: T(q[COL.rnote]), comment: T(q[COL.comment]),
                        score: showScore_(q[COL.score]), rate: showRate_(q[COL.rate]), ok: awardOk_(q), span: sp ? sp.why : '' }; }) };
  };
  const o = side(T(oldCode)), n = side(T(newCode));
  const L = links.byNew[T(newCode)];
  const info = [];
  if (!o.missing && !n.missing) {
    const sim = nameSim_(o.name, n.name);
    info.push(sim === 1 ? '課名相同' : '課名相似 ' + Math.round(sim * 100) + '%');
    const to = new Set(awardTeacher_(o.teacher).split('、')), tn = awardTeacher_(n.teacher).split('、').filter(Boolean);
    info.push(tn.some(x => to.has(x)) ? (awardTeacher_(o.teacher) === awardTeacher_(n.teacher) ? '授課教師相同' : '部分授課教師相同') : '授課教師不同');
    const la = levelTok_(o.name), lb = levelTok_(n.name);
    if (la && lb && la !== lb) info.push('⚠ 課名級別不同(' + la + ' / ' + lb + ')');
    const xo = idx[T(oldCode)], xn = idx[T(newCode)];
    const both = Array.from(xo.ords).filter(q => xn.ords.has(q));
    info.push(both.length ? '⚠ 有 ' + both.length + ' 個學期兩個代碼同時開課' : '兩個代碼沒有同時開課');
    if (o.dept !== n.dept) info.push('開課系所:' + o.dept + ' → ' + n.dept);
  }
  return { old: o, nw: n, info: info, linked: L ? { oldCode: L.oldCode, y: L.y, t: L.t, mine: L.oldCode === T(oldCode) } : null,
           dismissed: loadNoLinks_().has(T(newCode) + '>' + T(oldCode)) };
}

/** 一次改寫整張表的資料列(取代逐列 deleteRow,Google 試算表逐列刪除很慢):保留 keep() 為真的列,再接上 add */
function rewriteRows_(sh, width, keep, add) {
  const n = sh.getLastRow(), v = n > 1 ? sh.getRange(2, 1, n - 1, width).getValues() : [];
  const out = v.filter(keep).concat(add || []);
  if (n > 1) sh.getRange(2, 1, n - 1, width).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, width).setValues(out.map(safeRow_));   // 重寫時文字不會被當成公式
  return v.length - (out.length - (add || []).length);   // 移除的列數
}

/* ============ 授課教師變動確認 ============
 * 同一課程代碼、與上次開課相比授課教師不同時提醒管理員確認:
 *   同一門 → 只是確認,不影響計算(同代碼本來就視為同一門)
 *   分開   → 優良獎勵從該學期起重新計算(視為另一門課) */
const TCHG_SHEET = '教師變動確認';
const TCHG_HEADERS = ['課程代碼', '學年', '學期', '處理', '原授課教師', '新授課教師', '課程名稱', '設定時間'];
function loadTchg_() { return memo_('loadTchg_', loadTchg_Raw_); }
function loadTchg_Raw_() {
  const sh = ss_().getSheetByName(TCHG_SHEET), m = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
    const c = String(r[0]).trim(), y = String(r[1]).trim(), t = normTermCell_(r[2]) || String(r[2]).trim(), md = String(r[3]).trim();
    if (c && /^\d{2,3}$/.test(y) && TERM_ORDER[t] && (md === '同一門' || md === '分開')) m[c + '|' + termOrd_(y, t)] = md;
  });
  return m;
}
function tchgSplits_() {
  const m = loadTchg_(), o = {};
  Object.keys(m).forEach(k => { if (m[k] !== '分開') return; const p = k.split('|'); (o[p[0]] = o[p[0]] || []).push(Number(p[1])); });
  return o;
}
/** 全部資料中「同代碼、與上次開課授課教師不同」的紀錄(新到舊) */
function teacherChanges_(raw) {
  const T = v => String(v == null ? '' : v).trim(), by = {};
  raw.forEach(r => {
    const c = T(r[COL.code]), t = T(r[COL.term]);
    if (!c || !TERM_ORDER[t] || !/^\d+$/.test(T(r[COL.year]))) return;
    const o = termOrd_(r[COL.year], t), x = (by[c] = by[c] || {})[o] = (by[c] || {})[o] || { set: new Set(), r: r };
    awardTeacher_(r[COL.teacher]).split('、').filter(Boolean).forEach(n => x.set.add(n));
    if (seqOf_(r) < seqOf_(x.r)) x.r = r;
  });
  const st = loadTchg_(), out = [];
  Object.keys(by).forEach(c => {
    const ords = Object.keys(by[c]).map(Number).sort((a, b) => a - b);
    for (let i = 1; i < ords.length; i++) {
      const A = by[c][ords[i - 1]], B = by[c][ords[i]];
      const a = Array.from(A.set).sort().join('、'), b = Array.from(B.set).sort().join('、');
      if (!a || !b || a === b) continue;
      const r = B.r;
      out.push({ code: c, ord: ords[i], y: T(r[COL.year]), t: T(r[COL.term]), name: T(r[COL.name]), dept: T(r[COL.dept]), college: T(r[COL.college]),
                 fromYT: termLabelOrd_(ords[i - 1]), fromT: T(A.r[COL.teacher]), toT: T(r[COL.teacher]), key: recKey_(r),
                 added: Array.from(B.set).filter(n => !A.set.has(n)), removed: Array.from(A.set).filter(n => !B.set.has(n)),
                 mode: st[c + '|' + ords[i]] || '' });
    }
  });
  return out.sort((a, b) => b.ord - a.ord || a.code.localeCompare(b.code));
}
/** 上傳檢查:本次資料中與上次開課授課教師不同的課程 */
function teacherChangesIn_(batch, existing) {
  const T = v => String(v == null ? '' : v).trim(), last = {}, st = loadTchg_(), out = [], seen = {};
  existing.forEach(r => { const c = T(r[COL.code]), t = T(r[COL.term]); if (!c || !TERM_ORDER[t]) return; (last[c] = last[c] || []).push(r); });
  Object.keys(batch).forEach(k => {
    const rec = batch[k], c = T(rec[COL.code]), t = T(rec[COL.term]);
    if (!c || !TERM_ORDER[t] || seqOf_(rec) > 1 || seen[c]) return;
    const o = termOrd_(rec[COL.year], t);
    const prev = (last[c] || []).filter(r => termOrd_(r[COL.year], r[COL.term]) < o).sort((a, b) => termOrd_(b[COL.year], b[COL.term]) - termOrd_(a[COL.year], a[COL.term]))[0];
    if (!prev) return;
    const a = awardTeacher_(prev[COL.teacher]), b = awardTeacher_(rec[COL.teacher]);
    if (!a || !b || a === b) return;
    seen[c] = 1;
    out.push({ code: c, y: T(rec[COL.year]), t: t, name: T(rec[COL.name]), fromYT: T(prev[COL.year]) + '-' + T(prev[COL.term]), fromT: T(prev[COL.teacher]), toT: T(rec[COL.teacher]),
               prevKey: recKey_(prev), mode: st[c + '|' + o] || '' });
  });
  return out;
}
/** 管理員:確認授課教師變動(mode = 同一門 / 分開 / '' 取消確認);list = [{code, y, t, fromT, toT, name}],可一次多筆
 *  (上傳檢查時新資料尚未匯入,教師與課名由畫面帶入) */
function setTeacherChanges(token, list, mode) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  mode = String(mode || '').trim();
  if (mode && mode !== '同一門' && mode !== '分開') throw new Error('處理方式錯誤');
  const items = [].concat(list || []).map(x => ({ code: String(x.code || '').trim(), y: String(x.y || '').trim(), t: normTermCell_(x.t) || String(x.t || '').trim(),
    fromT: String(x.fromT || ''), toT: String(x.toT || ''), name: String(x.name || '') })).filter(x => x.code && /^\d{2,3}$/.test(x.y) && TERM_ORDER[x.t]);
  if (!items.length) throw new Error('資料不完整');
  if (items.length > 500) throw new Error('一次最多 500 筆');
  return withUndo_(null, [TCHG_SHEET], () => {
    let sh = ss_().getSheetByName(TCHG_SHEET);
    if (!sh) {
      sh = ss_().insertSheet(TCHG_SHEET);
      sh.getRange(1, 1, 1, TCHG_HEADERS.length).setValues([TCHG_HEADERS]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 3).setNumberFormat('@');
    }
    const want = new Set(items.map(x => x.code + '|' + termOrd_(x.y, x.t)));
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    rewriteRows_(sh, TCHG_HEADERS.length, r => {
      const y = String(r[1]).trim(), t = normTermCell_(r[2]) || String(r[2]).trim();
      return !(/^\d{2,3}$/.test(y) && TERM_ORDER[t] && want.has(String(r[0]).trim() + '|' + termOrd_(y, t)));
    }, mode ? items.map(x => safeRow_([x.code, x.y, x.t, mode, x.fromT, x.toT, x.name, now])) : []);
    return { ok: true, n: items.length };
  });
}
function setTeacherChange(token, code, y, t, mode) {
  if (!session_(token).admin) throw new Error('沒有權限');   // 先檢查權限,再讀資料
  const raw = readData_(ss_().getSheetByName(DATA_SHEET));
  const ch = teacherChanges_(raw).find(x => x.code === String(code).trim() && x.ord === termOrd_(y, normTermCell_(t) || t)) || {};
  return setTeacherChanges(token, [{ code: code, y: y, t: t, fromT: ch.fromT, toT: ch.toT, name: ch.name }], mode);
}

function writeLinks_(list, how) {
  if (!list.length) return 0;
  const sh = ensureLinkSheet_(), have = loadLinks_().byNew;
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const rows = list.filter(L => !have[L.code]).map(L => [L.y, L.t, L.code, L.name, L.from.code, L.from.name, L.teacher, now,
    (how || '匯入時確認銜接') + '(原課程 ' + termLabel_(L.from.y, L.from.t) + ' ' + (L.from.dept || '') + ')']);
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, LINK_HEADERS.length).setValues(rows.map(safeRow_));
  return rows.length;
}

/* ============ 課程停開 ============
 * 免評延續中的課程停開時,管理員在「編輯」裡設定停開起算學期:該學期起不再顯示免評延續。
 * 之後只要這門課(同代碼,或已銜接的新代碼)又有正式資料,就視為復開,從復開學期起恢復原本的延續計算。
 * 優良獎勵本來就略過沒開課的學期,停開期間不會中斷連續紀錄。 */
const STOP_SHEET = '課程停開';
const STOP_HEADERS = ['課程代碼', '課程名稱', '授課教師', '停開起算學年', '停開起算學期', '設定時間', '備註'];
function loadStops_() { return memo_('loadStops_', loadStops_Raw_); }
function loadStops_Raw_() {
  const sh = ss_().getSheetByName(STOP_SHEET), m = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach((r, i) => {
    const c = String(r[0]).trim(), y = String(r[3]).trim(), t = normTermCell_(r[4]) || String(r[4]).trim();
    if (c && /^\d{2,3}$/.test(y) && TERM_ORDER[t]) m[c] = { y: Number(y), t: t, from: termOrd_(y, t), row: i + 2 };
  });
  return m;
}
/** 停開判斷器:stopped(code, ord) = 該學期是否在停開期間(起算學期 ≤ ord < 復開學期) */
function stopJudge_(raw, links) {
  const stops = loadStops_(), ords = {};
  if (!Object.keys(stops).length) return { stops: stops, stopped: () => false, label: () => '' };
  raw.forEach(r => { const c = String(r[COL.code]).trim(); if (c && TERM_ORDER[String(r[COL.term]).trim()]) (ords[c] = ords[c] || []).push(termOrd_(r[COL.year], r[COL.term])); });
  const partners = c => {   // 同一門課的其他代碼(課程銜接)
    const o = [c];
    ((links && links.byOld[c]) || []).forEach(L => o.push(L.newCode));
    if (links && links.byNew[c]) o.push(links.byNew[c].oldCode);
    return o;
  };
  const until = {};
  const reopen = c => {
    if (until[c] !== undefined) return until[c];
    const s = stops[c];
    let u = null;
    partners(c).forEach(pc => (ords[pc] || []).forEach(o => { if (o >= s.from && (u === null || o < u)) u = o; }));
    return (until[c] = u);
  };
  const one = (c, o) => { const s = stops[c]; if (!s || o < s.from) return false; const u = reopen(c); return u === null || o < u; };
  const ordLabel = o => termLabel_(Math.floor(o / 4), ['1', '2', '暑1', '暑2'][o % 4]);
  return {
    stops: stops,
    stopped: (c, o) => partners(c).some(pc => one(pc, o)),
    label: c => { const s = stops[c]; if (!s) return ''; const u = reopen(c);
      return '自 ' + termLabel_(s.y, s.t) + ' 起停開' + (u === null ? '' : ',' + ordLabel(u) + ' 已復開'); }
  };
}
/** 某門課的歷年紀錄(免評延續相關課程的「歷史紀錄」):同代碼、已銜接的代碼,以及課名 + 授課教師相同的資料。
 *  學院帳號只會拿到自己學院的資料。 */
function getCourseHistory(token, key) {
  const s = session_(token);
  const raw = readData_(ss_().getSheetByName(DATA_SHEET));
  const T = v => String(v == null ? '' : v).trim();
  const me = raw.find(r => recKey_(r) === key);
  // 學院帳號只能查自己學院的資料(避免用別的學院的識別碼查到課名、教師)
  if (!me || (!s.admin && T(me[COL.college]) !== s.college)) throw new Error('找不到這筆資料(可能已被刪除或更動),請重新查詢');
  const links = loadLinks_(), codes = new Set([T(me[COL.code])]);
  for (let pass = 0; pass < 4; pass++) Array.from(codes).forEach(c => {
    (links.byOld[c] || []).forEach(L => codes.add(L.newCode));
    if (links.byNew[c]) codes.add(links.byNew[c].oldCode);
  });
  const nt = awardName_(me[COL.name]) + '|' + awardTeacher_(me[COL.teacher]);
  let rows = raw.filter(r => T(r[COL.code]) && (codes.has(T(r[COL.code])) || awardName_(r[COL.name]) + '|' + awardTeacher_(r[COL.teacher]) === nt));
  if (!s.admin) rows = rows.filter(r => T(r[COL.college]) === s.college);
  if (!rows.length) throw new Error('沒有可查看的紀錄');
  rows.sort((a, b) => termOrd_(b[COL.year], b[COL.term]) - termOrd_(a[COL.year], a[COL.term]) || seqOf_(a) - seqOf_(b));
  let SJ = { label: () => '' };
  try { SJ = stopJudge_(raw, links); } catch (e) {}
  const stops = Array.from(codes).map(c => (SJ.label(c) ? c + ' ' + SJ.label(c) : '')).filter(Boolean);
  const lk = Array.from(codes).filter(c => links.byNew[c]).map(c => { const L = links.byNew[c]; return L.newCode + ' 延續自 ' + L.oldCode + '(' + termLabel_(L.y, L.t) + ' 起)'; });
  return {
    name: T(me[COL.name]), teacher: T(me[COL.teacher]), stops: stops, links: lk,
    items: rows.map(r => { const sp = exemptSpan_(r);
      return { y: T(r[COL.year]), t: T(r[COL.term]), code: T(r[COL.code]) + (seqOf_(r) > 1 ? ' #' + seqOf_(r) : ''), dept: T(r[COL.dept]),
               college: T(r[COL.college]), teacher: T(r[COL.teacher]), name: T(r[COL.name]), result: T(r[COL.result]), rnote: T(r[COL.rnote]),
               comment: T(r[COL.comment]), score: showScore_(r[COL.score]), rate: showRate_(r[COL.rate]), span: sp ? sp.why : '',
               key: s.admin ? recKey_(r) : '', self: recKey_(r) === key }; })
  };
}

/** 管理員專用:設定/取消某門課的停開。key = 該筆資料的識別碼;on=false 為取消 */
function setStop(token, key, on, y, t) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  return withUndo_(key, [STOP_SHEET], () => {
    const hit = findRow_(ss_().getSheetByName(DATA_SHEET), key);
    if (!hit) throw new Error('找不到這筆資料(可能已被刪除或更動),請重新查詢');
    const r = hit.row, code = String(r[COL.code]).trim();
    let sh = ss_().getSheetByName(STOP_SHEET);
    const cur = loadStops_()[code];
    if (!on) {
      if (cur && sh) sh.deleteRow(cur.row);
      return { ok: true, label: '' };
    }
    y = String(y).trim(); t = normTermCell_(t) || String(t).trim();
    if (!/^\d{2,3}$/.test(y) || !TERM_ORDER[t]) throw new Error('請選擇停開起算學期');
    if (termOrd_(y, t) <= termOrd_(r[COL.year], r[COL.term])) throw new Error('停開起算學期必須晚於這筆資料的學期(' + termLabel_(r[COL.year], r[COL.term]) + ')');
    if (!sh) {
      sh = ss_().insertSheet(STOP_SHEET);
      sh.getRange(1, 1, 1, STOP_HEADERS.length).setValues([STOP_HEADERS]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 5).setNumberFormat('@');
    }
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const vals = [[code, String(r[COL.name]).trim(), String(r[COL.teacher]).trim(), y, t, now, '網頁編輯設定']].map(safeRow_);
    if (cur) sh.getRange(cur.row, 1, 1, STOP_HEADERS.length).setValues(vals);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, STOP_HEADERS.length).setValues(vals);
    return { ok: true, label: '自 ' + termLabel_(y, t) + ' 起停開' };
  });
}

function carryExempt_(raw, scoped, now) {
  const ct = currentTerm_(now), C = termOrd_(ct.y, ct.t), H = C + 4;   // H = 下學年同一學期
  const T = v => String(v == null ? '' : v).trim();
  const real = new Set(raw.map(r => recKey_(r)));          // 所有正式資料(不分學院),避免與正式資料重複
  const made = new Set(), out = [], replace = new Map();
  let links = { byOld: {}, byNew: {} };
  try { links = loadLinks_(); } catch (e) {}
  let SJ = { stopped: () => false };
  try { SJ = stopJudge_(raw, links); } catch (e) {}
  const scopedByKey = {};
  scoped.forEach(r => { if (!r._carry && seqOf_(r) <= 1) scopedByKey[T(r[COL.year]) + '|' + T(r[COL.term]) + '|' + T(r[COL.code])] = r; });
  // 來源:可查看範圍內的免評;另外加上「已銜接到範圍內課程」的原課程(可能屬於別的學院),只用來標示銜接,不另外顯示舊代碼列
  const inScope = new Set(scoped);
  const extra = raw.filter(r => T(r[COL.result]) === '免評' && links.byOld[T(r[COL.code])] &&
    links.byOld[T(r[COL.code])].some(L => Object.keys(scopedByKey).some(k => k.split('|')[2] === L.newCode)))
    .map(r => r.map(T)).filter(r => !scoped.some(x => recKey_(x) === recKey_(r)));
  const src = scoped.filter(r => r[COL.result] === '免評').concat(extra)
    .sort((a, b) => termOrd_(b[COL.year], b[COL.term]) - termOrd_(a[COL.year], a[COL.term]));
  src.forEach(r => {
    const y0 = Number(r[COL.year]), t0 = String(r[COL.term]);
    const sp = exemptSpan_(r);
    if (!sp) return;
    for (let y = y0 + 1; termOrd_(y, t0) <= Math.min(sp.endOrd, H); y++) {
      const o = termOrd_(y, t0);
      if (o < C) continue;                                   // 已過去的學期不補顯示
      if (sp.list && sp.list.indexOf(y) < 0) continue;       // 「110、114免評」只延續到列出的學年
      const k = y + '|' + t0 + '|' + r[COL.code];
      if (real.has(k) || made.has(k)) continue;
      if (SJ.stopped(T(r[COL.code]), o)) continue;              // 停開期間不顯示延續(復開後恢復)
      // 已銜接:新代碼在這學期有正式資料 → 延續改標在新代碼那一筆
      const L = (links.byOld[T(r[COL.code])] || []).find(x => x.from <= o);
      if (L) {
        made.add(k);
        const nk = y + '|' + t0 + '|' + L.newCode;
        if (!real.has(nk)) {   // 新代碼這學期還沒有資料:以新代碼(新開課單位)顯示延續
          const yb = scopedByKey[L.y + '|' + L.t + '|' + L.newCode];
          if (yb && !made.has(nk)) {
            made.add(nk);
            const c = yb.slice();
            c[COL.year] = String(y); c[COL.term] = t0; c[COL.result] = '免評'; c[COL.rnote] = T(r[COL.rnote]);
            c[COL.comment] = ''; c[COL.score] = ''; c[COL.rate] = ''; c[COL.manual] = ''; c[COL.seq] = '';
            c._carry = '延續自 ' + termLabel_(y0, t0) + ' ' + r[COL.code] + ' ' + r[COL.name] + '(已銜接到 ' + L.newCode + ';' + sp.why + ')';
            c._src = recKey_(r);
            c._future = o > C;
            c._kind = sp.kind;
            out.push(c);
          }
          continue;
        }
        const yr = scopedByKey[nk];
        if (yr && T(yr[COL.result]) === '' && !replace.has(yr)) {
          const c = yr.slice();
          c[COL.result] = '免評';
          c[COL.rnote] = T(r[COL.rnote]);
          c._carry = '延續自 ' + termLabel_(y0, t0) + ' ' + r[COL.code] + ' ' + r[COL.name] + '(已銜接;' + sp.why + ')';
          c._future = o > C;
          c._kind = sp.kind;
          c._linked = true;
          c._orig = yr;
          replace.set(yr, c);
        }
        continue;
      }
      if (!inScope.has(r)) continue;
      made.add(k);
      const c = r.slice();
      c[COL.year] = String(y);
      c[COL.manual] = '';
      c[COL.seq] = '';
      c._carry = '延續自 ' + termLabel_(y0, t0) + '(' + sp.why + ')';
      c._src = recKey_(r);
      c._future = o > C;
      c._kind = sp.kind;
      out.push(c);
    }
  });
  out.replace = replace;
  return out;
}

/* ============ 優良獎勵(僅管理員) ============
 * 只看數值,不看檔案裡既有的「優良」註記。
 *  單次符合:評核結果 A+、校評量 ≥ 4.3、填答率 ≥ 50%(NA 或空白視為不符合)
 *  同一門課:課程名稱 + 授課教師相同(名稱忽略結尾「-網」、全半形;教師不計順序)。開課單位或課程代碼變動不影響;課名或教師變動就視為不同課程,重新起算
 *  連續:依學期先後排列該課程的開課紀錄,沒開課的學期略過(停開再復開可接續);
 *        免評或尚未有評核結果的學期不列入、也不中斷;其他未符合(A、B、未繳交、分數不足)會中斷
 *  同一學期開多班時,全部班級都符合才算該學期符合
 *  符合優良獎勵申請:連續符合 ≥ 2 次,且這段連續紀錄跨越 2 個以上不同學年 */
function awardName_(n) { return nfkc_(String(n || '')).replace(/\s/g, '').replace(/[-－]?網$/, ''); }
function awardTeacher_(t) { return normTeacher_(t).split('、').filter(Boolean).sort().join('、'); }
/** 系所更名對照:內建 + 「系所更名對照」表(表中有寫的以表為準)。回傳 { 舊名稱(正規化): 新名稱(正規化) } */
function normDeptKey_(d) { return nfkc_(String(d || '')).replace(/\s/g, ''); }
function loadDeptRename_() {
  const m = {};
  DEPT_RENAME_SEED.forEach(r => { m[normDeptKey_(r[0])] = normDeptKey_(r[1]); });
  const sh = ss_().getSheetByName(DEPT_RENAME_SHEET);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
    const a = normDeptKey_(r[0]), b = normDeptKey_(r[1]);
    if (a && b) m[a] = b;
  });
  return m;
}
let DEPT_RENAME_ = null;
function awardDept_(d) {
  let k = normDeptKey_(d);
  const m = DEPT_RENAME_ || {};
  for (let i = 0; i < 5 && m[k]; i++) k = m[k];   // 可連續更名(A→B→C)
  return k;
}
function rateNum_(s) { s = String(s || ''); const m = s.match(/^(-?\d+(?:\.\d+)?)%$/); return m ? Number(m[1]) / 100 : (s === '' || s === 'NA' ? NaN : Number(s)); }
function awardOk_(r) {
  const sc = Number(r[COL.score]), rt = rateNum_(r[COL.rate]);
  return r[COL.result] === AWARD_RULE.result && r[COL.score] !== '' && r[COL.score] !== 'NA' && isFinite(sc) && sc >= AWARD_RULE.score && isFinite(rt) && rt >= AWARD_RULE.rate;
}
/** 計算每門課的連續符合狀況。
 * 回傳 { rows:[{r, ok, streak, qualified}](所有單次符合的資料列), courses:Set(符合申請的課程), groups:[每門課的彙整] } */
function awardEval_(all) {
  try { DEPT_RENAME_ = loadDeptRename_(); } catch (e) { DEPT_RENAME_ = {}; DEPT_RENAME_SEED.forEach(r => { DEPT_RENAME_[normDeptKey_(r[0])] = normDeptKey_(r[1]); }); }
  // 同一門課的判定(以課程代碼為主):
  //  1. 同一個課程代碼 = 同一門課(授課教師增減、開課系所更名都不影響)
  //  2. 「課程對照」表連起來的代碼 = 同一門課(課名、教師、單位改變也可接續)
  //  3. 課名 + 授課教師相同、且從未同時開課的不同代碼自動接續(標為「不是同一門」的組合除外)
  //  同名同師、但同時開課的不同代碼(例如不同系所各開一班)分開計算
  const groups = {}, T = v => String(v == null ? '' : v).trim();
  const keyOf = r => awardName_(r[COL.name]) + '|' + awardTeacher_(r[COL.teacher]);
  const par = {}, find = k => { while (par[k] && par[k] !== k) { par[k] = par[par[k]] || par[k]; k = par[k]; } return k; };
  const uni = (a, b) => { a = find(a); b = find(b); if (a !== b) par[b] = a; };
  const ci = {};
  // 授課教師變動被管理員標為「視為不同課」時:同一代碼從該學期起當成另一門課(代碼@學期序)
  let splits = {};
  try { splits = tchgSplits_(); } catch (e) {}
  const segOf = (c, o) => { const L = splits[c]; if (!L) return c; let s = 0; L.forEach(x => { if (x <= o && x > s) s = x; }); return s ? c + '@' + s : c; };
  const baseOf = c => c.split('@')[0];
  all.forEach(r => {
    const t = T(r[COL.term]);
    if (!T(r[COL.code]) || !TERM_ORDER[t]) return;
    const c = segOf(T(r[COL.code]), termOrd_(r[COL.year], t));
    const o = termOrd_(r[COL.year], t), x = ci[c] = ci[c] || { first: o, last: o, ords: new Set(), keys: new Set() };
    x.ords.add(o); x.keys.add(keyOf(r)); x.first = Math.min(x.first, o); x.last = Math.max(x.last, o);
    if (!par[c]) par[c] = c;
  });
  let links = { byNew: {} }, no = new Set();
  try { links = loadLinks_(); } catch (e) {}
  try { no = loadNoLinks_(); } catch (e) {}
  const segs = c => Object.keys(ci).filter(k => baseOf(k) === c).sort((a, b) => ci[a].first - ci[b].first);
  Object.keys(links.byNew).forEach(nc => { const o = segs(links.byNew[nc].oldCode), n = segs(nc); if (o.length && n.length) uni(o[o.length - 1], n[0]); });   // 管理員設定的對照優先
  // 自動接續:課名 + 授課教師相同、而且從未在同一學期同時開課的代碼視為同一門(每學年換代碼、不同學制輪流開課)
  //  同一學期同時開課的同名同師代碼(不同系所/班別)不合併;可能接到兩個以上不同課程時也不合併,請用「課程對照」設定
  const gOrds = {};
  Object.keys(ci).forEach(c => { const r = find(c); gOrds[r] = gOrds[r] || new Set(); ci[c].ords.forEach(o => gOrds[r].add(o)); });
  const merge = (a, b) => { a = find(a); b = find(b); if (a === b) return; par[b] = a; gOrds[b].forEach(o => gOrds[a].add(o)); delete gOrds[b]; };
  const overlap = (A, B) => { for (const o of A) if (B.has(o)) return true; return false; };
  const bucket = {};
  Object.keys(ci).forEach(c => ci[c].keys.forEach(k => { (bucket[k] = bucket[k] || new Set()).add(c); }));
  Object.keys(ci).sort((a, b) => ci[a].first - ci[b].first || a.localeCompare(b)).forEach(c => {
    const rc = find(c), roots = new Set();
    ci[c].keys.forEach(k => bucket[k].forEach(p => {
      const rp = find(p);
      if (rp === rc || baseOf(p) === baseOf(c) || no.has(baseOf(c) + '>' + baseOf(p)) || no.has(baseOf(p) + '>' + baseOf(c))) return;
      if (!overlap(gOrds[rc], gOrds[rp])) roots.add(rp); else roots.add('!' + rp);   // ! = 有同時開課,不能合併
    }));
    const ok = Array.from(roots).filter(x => x[0] !== '!');
    if (ok.length === 1 && !roots.has('!' + ok[0])) merge(ok[0], rc);
  });
  all.forEach(r => {
    if (r[COL.code] === '' || r[COL.term] === '' || !TERM_ORDER[r[COL.term]]) return;
    const k = find(segOf(T(r[COL.code]), termOrd_(r[COL.year], r[COL.term])));
    (groups[k] = groups[k] || []).push(r);
  });
  const out = [], courses = new Set(), gl = [];
  Object.keys(groups).forEach(k => {
    const byTerm = {};
    groups[k].forEach(r => { const o = termOrd_(r[COL.year], r[COL.term]); (byTerm[o] = byTerm[o] || []).push(r); });
    const ords = Object.keys(byTerm).map(Number).sort((a, b) => a - b);
    const info = new Map();   // 資料列 → { ok, streak, qualified }
    let streak = [], best = 0, bestQ = 0;
    const flush = () => {
      const years = new Set(streak.map(t => t[0][COL.year]));
      const q = streak.length >= AWARD_RULE.times && years.size >= 2;
      streak.forEach(t => t.forEach(r => { info.set(r, { ok: true, streak: streak.length, qualified: q }); out.push({ r: r, ok: true, streak: streak.length, qualified: q }); }));
      if (q) { courses.add(k); bestQ = Math.max(bestQ, streak.length); }
      best = Math.max(best, streak.length);
      streak = [];
    };
    ords.forEach(o => {
      const rs = byTerm[o];
      if (rs.every(r => r[COL.result] === '' || r[COL.result] === '免評')) return;   // 免評/尚未審查:不列入、不中斷
      if (rs.every(awardOk_)) streak.push(rs);
      else {
        flush();
        rs.filter(awardOk_).forEach(r => { info.set(r, { ok: true, streak: 0, qualified: false }); out.push({ r: r, ok: true, streak: 0, qualified: false }); });
      }
    });
    flush();
    const recent = (a, b) => termOrd_(b[COL.year], b[COL.term]) - termOrd_(a[COL.year], a[COL.term]) || a[COL.code].localeCompare(b[COL.code]);
    const hist = groups[k].slice().sort(recent);
    const qualified = bestQ > 0;
    // 代表列:符合申請的課程取「最近一次符合申請的開課」,否則取最近一次單次符合的開課
    const rep = hist.find(r => { const x = info.get(r); return x && (qualified ? x.qualified : true); });
    if (rep) gl.push({ key: k, rep: rep, qualified: qualified, streak: qualified ? bestQ : best, hist: hist, info: info });
  });
  return { rows: out, courses: courses, groups: gl };
}
function getAwards(token, f) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  const ct = currentTerm_();
  return cached_(['a', ct.y + '-' + ct.t, JSON.stringify(f || {})], () => getAwardsRaw_(token, f));
}
function getAwardsRaw_(token, f) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  f = f || {};
  const all = readData_(ss_().getSheetByName(DATA_SHEET)).map(r => r.map(v => String(v === null || v === undefined ? '' : v).trim()))
    .filter(r => r[COL.code] !== '');
  const ev = awardEval_(all);
  // 優良獎勵依「前一學年的同一學期」申請:目前 115-1 → 依 114-1 申請;並可預估下學期(115-2 → 依 114-2)
  const cur = currentTerm_();
  const nextOf = (y, t) => t === '1' ? { y: y, t: '2' } : { y: y + 1, t: '1' };   // 暑修之後接下學年第 1 學期
  const apply = f.view === 'next' ? nextOf(cur.y, cur.t) : { y: cur.y, t: cur.t };   // 要申請的學期
  const basis = { y: apply.y - 1, t: apply.t };                                        // 依據的學期
  const tOrd = termOrd_(basis.y, basis.t);
  const hasRes = all.some(r => ['A+', 'A', 'B', '未繳交'].indexOf(r[COL.result]) >= 0 && termOrd_(r[COL.year], r[COL.term]) === tOrd);
  const curNext = nextOf(cur.y, cur.t);
  const tRow = g => g.hist.find(r => termOrd_(r[COL.year], r[COL.term]) === tOrd && (g.info.get(r) || {}).qualified);
  const qual = ev.groups.filter(g => g.qualified);
  const now = qual.filter(g => tRow(g));
  const base = f.all ? qual : now.map(g => Object.assign({}, g, { rep: tRow(g) }));
  const tY = Math.floor(tOrd / 4), tT = ['1', '2', '暑1', '暑2'][tOrd % 4];
  const colOf = r => r[COL.college] || '(未歸屬)';
  const cOrd = x => { const i = COLLEGE_ORDER.indexOf(x); return i < 0 ? (x === '(未歸屬)' ? 999 : 500) : i; };
  const byOrder = (a, b) => (TERM_ORDER[a] || 9) - (TERM_ORDER[b] || 9);
  const BLANK = '(空白)';
  const opts = {
    college: Array.from(new Set(base.map(g => colOf(g.rep)))).sort((a, b) => cOrd(a) - cOrd(b) || a.localeCompare(b)),
    year: Array.from(new Set(base.map(g => g.rep[COL.year]))).sort((a, b) => b - a),
    term: Array.from(new Set(base.map(g => g.rep[COL.term]))).sort(byOrder),
    dept: (function () { const set = new Set(base.map(g => g.rep[COL.dept] || BLANK)); const v = Array.from(set).filter(x => x !== BLANK).sort(); return set.has(BLANK) ? v.concat([BLANK]) : v; })()
  };
  const has = (a, v) => { a = [].concat(a == null || a === '' ? [] : a).map(String); return a.length === 0 || a.indexOf(v) >= 0; };
  const words = nfkc_(String(f.q || '')).trim().split(/\s+/).filter(Boolean).map(w => w.toLowerCase());
  const list = base.filter(g => {
    const r = g.rep;
    return has(f.college, colOf(r)) && has(f.year, r[COL.year]) && has(f.term, r[COL.term]) && has(f.dept, r[COL.dept] || BLANK) &&
      (!words.length || hit_(r, words, colOf(r)));
  });
  // 排序與一般查詢相同:由近到遠,同學期依學院順序
  list.sort((a, b) => (b.rep[COL.year] - a.rep[COL.year]) || byOrder(a.rep[COL.term], b.rep[COL.term]) ||
                      cOrd(colOf(a.rep)) - cOrd(colOf(b.rep)) || a.rep[COL.code].localeCompare(b.rep[COL.code]));
  const top = list.slice(0, MAX_ROWS);
  const row = r => [colOf(r), r[COL.year], r[COL.term], r[COL.code] + (seqOf_(r) > 1 ? ' #' + seqOf_(r) : ''), r[COL.name],
                    r[COL.dept], r[COL.teacher], r[COL.result], showScore_(r[COL.score]), showRate_(r[COL.rate])];
  return {
    headers: ['學院', '學年', '學期', '課程代碼', '課程名稱', '開課系所', '授課教師', '評核結果', '校評量', '填答率'],
    rows: top.map(g => row(g.rep)),
    streak: top.map(g => g.streak), qualified: top.map(g => g.qualified),
    // 該門課的所有開課紀錄(由近到遠);st:符合申請的連續紀錄=Q、單次符合=1、免評或尚未審查=P、未符合=空白
    hist: top.map(g => g.hist.map(r => {
      const x = g.info.get(r);
      const st = x ? (x.qualified ? 'Q' : '1') : (r[COL.result] === '' || r[COL.result] === '免評' ? 'P' : '');
      return [r[COL.year], r[COL.term], r[COL.code] + (seqOf_(r) > 1 ? ' #' + seqOf_(r) : ''), r[COL.result] + (r[COL.rnote] ? '(' + r[COL.rnote] + ')' : ''),
              showScore_(r[COL.score]), showRate_(r[COL.rate]), st,
              // 小窗顯示用:該次開課的完整資訊
              { 學院: r[COL.college] || '(未歸屬)', 原學院名稱: r[COL.orig], 教學型態: r[COL.mode], 課程名稱: r[COL.name], 開課系所: r[COL.dept],
                授課教師: r[COL.teacher], 審查意見: r[COL.comment], 匯入時間: r[COL.at] }];
    })),
    opts: opts, total: list.length, qualifiedCourses: ev.courses.size, nowCourses: now.length,
    target: termLabel_(tY, tT), hasRes: hasRes, view: f.view === 'next' ? 'next' : 'now',
    thisTerm: termLabel_(cur.y, cur.t), applyTerm: termLabel_(apply.y, apply.t),
    tabs: { now: { apply: termLabel_(cur.y, cur.t), basis: termLabel_(cur.y - 1, cur.t) },
            next: { apply: termLabel_(curNext.y, curNext.t), basis: termLabel_(curNext.y - 1, curNext.t) } },
    rule: '評核結果 ' + AWARD_RULE.result + '、校評量 ≥ ' + AWARD_RULE.score + '、填答率 ≥ ' + Math.round(AWARD_RULE.rate * 100) +
          '%;同一課程(同一課程代碼,授課教師變動被標為「視為不同課」者除外;代碼改變時以課名+授課教師自動接續,或依「課程對照」設定)連續 ' + AWARD_RULE.times + ' 次以上符合,且不在同一學年(停開、免評、尚未審查的學期略過,不中斷)'
  };
}

/* ============ 網站外觀設定與公告 ============ */
const SETTINGS_SHEET = '設定';
const NOTICE_SHEET = '公告';
const SETTING_DEFAULTS = [
  ['網站標題', '遠距教學評核查詢', '登入頁與查詢頁最上方的標題'],
  ['副標題', '', '標題下方的小字,可空白'],
  ['Logo網址', '', '圖片網址(https://…)或 Google 雲端硬碟「分享連結」;可空白'],
  ['Logo網址(深色模式)', '', '使用者的電腦/手機是深色模式時,登入頁改顯示這張;空白則沿用「Logo網址」'],
  ['查詢頁Logo網址', '', '登入後查詢頁左上角的 Logo;空白則沿用「Logo網址」,填「無」則不顯示'],
  ['查詢頁Logo網址(深色模式)', '', '深色模式時查詢頁改顯示這張;空白則沿用上一列(若上一列也空白,沿用「Logo網址(深色模式)」)'],
  ['主色', '#1d4ed8', '按鈕與強調色,格式 #RRGGBB'],
  ['登入背景圖', '', '圖片網址或雲端硬碟「分享連結」(該圖片需設為知道連結者可檢視);可空白'],
  ['背景遮罩深度', '35', '0–80,數字越大背景越暗,讓登入框更清楚'],
  ['登入頁說明', '', '登入框下方的說明文字。⚠ 未登入的人也看得到,請勿放敏感內容'],
  ['登入後歡迎訊息', '', '查詢頁上方一行文字,可用 {學院} 代入學院名稱'],
  ['頁尾文字', '', '登入頁與查詢頁最下方的文字,例如聯絡窗口、分機(可換行)']
];
const NOTICE_HEADERS = ['啟用', '標題', '內容', '類型', '對象學院', '顯示位置', '開始日', '結束日', '置頂', '附件'];
const SLIDE_SHEET = '輪播';
const SLIDE_HEADERS = ['啟用', '順序', '圖片網址', '標題', '說明', '連結網址', '開始日', '結束日'];

function initSiteSheets() {
  menuGuard_();
  const ss = ss_();
  let st = ss.getSheetByName(SETTINGS_SHEET);
  if (!st) {
    st = ss.insertSheet(SETTINGS_SHEET);
    st.getRange(1, 1, 1, 3).setValues([['項目', '內容', '說明']]).setFontWeight('bold');
    st.setFrozenRows(1);
    st.setColumnWidth(1, 140); st.setColumnWidth(2, 380); st.setColumnWidth(3, 460);
  }
  const have = {};
  st.getDataRange().getValues().slice(1).forEach(r => { have[String(r[0]).trim()] = 1; });
  const add = SETTING_DEFAULTS.filter(d => !have[d[0]]);
  if (add.length) st.getRange(st.getLastRow() + 1, 1, add.length, 3).setValues(add);

  let nt = ss.getSheetByName(NOTICE_SHEET);
  if (!nt) {
    nt = ss.insertSheet(NOTICE_SHEET);
    nt.getRange(1, 1, 1, NOTICE_HEADERS.length).setValues([NOTICE_HEADERS]).setFontWeight('bold');
    nt.setFrozenRows(1);
    const N = 200;
    nt.getRange(2, 1, N, 1).insertCheckboxes();
    nt.getRange(2, 9, N, 1).insertCheckboxes();
    nt.getRange(2, 4, N, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['一般', '重要'], true).build());
    nt.getRange(2, 6, N, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['登入後', '登入頁', '皆可'], true).build());
    nt.getRange(2, 7, N, 2).setNumberFormat('yyyy-mm-dd');
    nt.setColumnWidth(2, 200); nt.setColumnWidth(3, 420); nt.setColumnWidth(5, 200);
    nt.getRange(2, 2, 1, 5).setValues([['範例公告(未啟用)', '這裡填公告內容。可換行。', '一般', '', '登入後']]);
  } else {   // 舊版公告表:補上「附件」欄
    const h = nt.getRange(1, 1, 1, Math.max(1, nt.getLastColumn())).getValues()[0].map(x => String(x).trim());
    if (h.indexOf('附件') < 0) nt.getRange(1, h.filter(String).length + 1).setValue('附件').setFontWeight('bold');
  }

  let sl = ss.getSheetByName(SLIDE_SHEET);
  if (!sl) {
    sl = ss.insertSheet(SLIDE_SHEET);
    sl.getRange(1, 1, 1, SLIDE_HEADERS.length).setValues([SLIDE_HEADERS]).setFontWeight('bold');
    sl.setFrozenRows(1);
    sl.getRange(2, 1, 50, 1).insertCheckboxes();
    sl.getRange(2, 7, 50, 2).setNumberFormat('yyyy-mm-dd');
    sl.getRange(2, 2, 1, 4).setValues([[1, '', '範例輪播(未啟用)', '圖片請用 16:9(例如 1600×900)']]);
  }
  initTermSheet_(ss);
  try { applySheetStyles_(); } catch (e) {}
  SpreadsheetApp.getUi().alert('已準備好「設定」「公告」「輪播」「學期日期」四張表(舊的公告表已補上「附件」欄)。直接修改內容即可,重新整理網頁即生效,不需重新部署。');
}

function settings_() {
  const map = {};
  SETTING_DEFAULTS.forEach(d => { map[d[0]] = d[1]; });
  const sh = ss_().getSheetByName(SETTINGS_SHEET);
  if (sh && sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(r => {
      const k = String(r[0]).trim();
      if (k && k in map && String(r[1]).trim() !== '') map[k] = String(r[1]).trim();
    });
  }
  return map;
}

const IMG_ID = /^img:[0-9a-f]{16}$/;
/** Google 雲端硬碟分享連結 → 可直接顯示的圖片網址;僅接受 https,並擋掉可能破壞 CSS 的字元 */
function imgUrl_(u) {
  u = String(u || '').trim();
  if (!u) return '';
  if (IMG_ID.test(u)) return u;   // 從網頁「設定」上傳的圖片,由 getImage 讀取
  const m = u.match(/(?:drive|docs)\.google\.com.*?(?:\/d\/|[?&]id=)([\w-]{10,})/);
  if (m) return 'https://lh3.googleusercontent.com/d/' + m[1];
  if (!/^https:\/\//i.test(u) || /["'()\\\s<>]/.test(u)) return '';
  return u;
}

function toDate_(v) {
  if (v instanceof Date) return v;
  if (!v) return null;
  const d = new Date(v);
  return isNaN(d) ? null : d;
}

/** 附件欄:一行一個,格式「名稱|連結」或只放連結。只接受 https。
 *  Google 雲端硬碟檔案 → 直接下載網址;Google 文件/試算表/簡報 → 匯出成 Word/Excel/PowerPoint。
 *  (檔案需設為「知道連結的任何人都能檢視」,系統不需要額外的雲端硬碟權限) */
function noticeFiles_(cell) {
  const out = [];
  String(cell || '').split(/\r?\n/).forEach(line => {
    line = line.trim();
    if (!line) return;
    let name = '', url = line;
    const bar = line.lastIndexOf('|');
    if (bar > 0) { name = line.slice(0, bar).trim(); url = line.slice(bar + 1).trim(); }
    if (!/^https:\/\/[^\s"'<>\\]+$/i.test(url)) return;
    let dl = url, ext = '';
    let m = url.match(/docs\.google\.com\/(document|spreadsheets|presentation)\/d\/([\w-]{10,})/);
    if (m) {
      ext = { document: 'docx', spreadsheets: 'xlsx', presentation: 'pptx' }[m[1]];
      dl = 'https://docs.google.com/' + m[1] + '/d/' + m[2] + '/export?format=' + ext;
    } else if ((m = url.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:.*&)?id=)([\w-]{10,})/))) {
      dl = 'https://drive.google.com/uc?export=download&id=' + m[1];
    }
    const em = (name || url.split(/[?#]/)[0]).match(/\.([A-Za-z0-9]{1,5})$/);
    if (em) ext = em[1].toLowerCase();
    out.push({ name: (name || ('附件 ' + (out.length + 1) + (ext && !em ? '.' + ext : ''))).slice(0, 120), url: dl, view: url, ext: ext });
  });
  return out.slice(0, 20);
}

function noticeId_(title, start) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, title + '\u0001' + start, Utilities.Charset.UTF_8);
  return d.slice(0, 6).map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

/** where:'登入頁' 或 '登入後'。登入頁公告所有人都看得到,所以有指定對象學院的公告一律不會出現在登入頁。
 *  admin=true:登入後列出所有「登入後/皆可」公告(含指定學院的),並標出對象 */
function notices_(where, college, admin) {
  const sh = ss_().getSheetByName(NOTICE_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).trim());
  const ix = n => h.indexOf(n);
  const now = new Date(), tz = Session.getScriptTimeZone();
  const fmt = d => (d ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '');
  const list = [];
  v.slice(1).forEach(r => {
    const g = n => (ix(n) < 0 ? '' : r[ix(n)]);
    const on = g('啟用') === true || String(g('啟用')).toUpperCase() === 'TRUE';
    const title = String(g('標題')).trim(), body = String(g('內容')).trim();
    if (!on || (!title && !body)) return;
    const pos = String(g('顯示位置')).trim() || '登入後';
    if (pos !== '皆可' && pos !== where) return;
    const targets = String(g('對象學院')).split(/[,,、;;\s]+/).filter(Boolean);
    if (where === '登入頁' ? targets.length > 0 : (!admin && targets.length > 0 && targets.indexOf(college) < 0)) return;
    const s = toDate_(g('開始日')), e = toDate_(g('結束日'));
    if (s && now < s) return;
    if (e && now >= new Date(e.getTime() + 24 * 3600 * 1000)) return;
    list.push({ id: noticeId_(title, fmt(s)), title: title, body: body, type: String(g('類型')).trim() === '重要' ? '重要' : '一般',
                pin: g('置頂') === true || String(g('置頂')).toUpperCase() === 'TRUE', start: s ? s.getTime() : 0,
                date: fmt(s), end: fmt(e), to: targets.length ? targets.join('、') : '全部單位', files: noticeFiles_(g('附件')) });
  });
  list.sort((a, b) => (b.pin - a.pin) || ((b.type === '重要') - (a.type === '重要')) || (b.start - a.start));
  list.forEach(n => { delete n.start; });
  return list;
}

/** 輪播圖(登入頁,所有人看得到):勾「啟用」、在上下架日期內、圖片網址有效才會顯示 */
function slides_() {
  const sh = ss_().getSheetByName(SLIDE_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).trim());
  const ix = n => h.indexOf(n);
  const now = new Date(), out = [];
  v.slice(1).forEach((r, k) => {
    const g = n => (ix(n) < 0 ? '' : r[ix(n)]);
    const on = g('啟用') === true || String(g('啟用')).toUpperCase() === 'TRUE';
    const img = imgUrl_(g('圖片網址'));
    if (!on || !img) return;
    const s = toDate_(g('開始日')), e = toDate_(g('結束日'));
    if (s && now < s) return;
    if (e && now >= new Date(e.getTime() + 24 * 3600 * 1000)) return;
    const link = String(g('連結網址')).trim();
    out.push({ o: Number(g('順序')) || 999, k: k, img: img, title: String(g('標題')).trim().slice(0, 80),
               desc: String(g('說明')).trim().slice(0, 200), link: /^https:\/\/[^\s"'<>\\]+$/i.test(link) ? link : '' });
  });
  out.sort((a, b) => a.o - b.o || a.k - b.k);
  return out.slice(0, 12).map(x => ({ img: x.img, title: x.title, desc: x.desc, link: x.link }));
}

/** 未登入即可呼叫:只回傳白名單內的外觀設定與「登入頁」公告 */
/** 程式版本:必須與 index.html 的 WEB_VERSION 相同;不同時網頁會顯示紅字警告(代表 Code.gs 或 index 其中一個沒更新) */
const APP_VERSION = 'ver45';   // 程式版本:每次更新程式加 1(ver1、ver2…);index.html 的 WEB_VERSION 必須相同
/* ============ 版本顯示:版本_{部署版本}_{記錄時間} ============
 * 例:版本_27_2026/10/27 16:55。(程式版本 APP_VERSION 不顯示,只用來檢查 Code.gs 與 index 是否同一版)
 * 部署版本由管理員在每次部署後,用選單「記錄部署版本」輸入 Apps Script「管理部署作業」顯示的版本號(例如 27 版 → 27);
 * 時間為按下記錄的時間。不需要任何 API 或額外權限。 */
const DEPLOY_PROP = 'deployVersion';
function deployInfo_() {
  try {
    const v = PropertiesService.getScriptProperties().getProperty(DEPLOY_PROP);
    if (!v) return { ok: false };
    const o = JSON.parse(v);
    return { ok: true, ver: o.ver, time: o.time, label: '版本_' + o.ver + '_' + o.time };
  } catch (e) { return { ok: false }; }
}
function recordDeployVersion() {
  menuGuard_();
  const ui = SpreadsheetApp.getUi();
  const cur = deployInfo_();
  const r = ui.prompt('記錄部署版本', '請輸入剛部署的版本號(Apps Script「部署 → 管理部署作業」顯示的「○○ 版」,只填數字)' +
                      (cur.ok ? '\n目前記錄:' + cur.label : ''), ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const v = r.getResponseText().trim().replace(/版$/, '').trim();
  if (!/^\d{1,4}$/.test(v)) { ui.alert('請只輸入數字,例如 27'); return; }
  const t = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm');
  PropertiesService.getScriptProperties().setProperty(DEPLOY_PROP, JSON.stringify({ ver: Number(v), time: t }));
  ui.alert('已記錄。登入頁會顯示:\n' + deployInfo_().label);
}

function getPublicConfig() {
  // 未登入也能呼叫:結果暫存 10 分鐘(修改設定/公告/輪播表會立即失效),避免每次開網頁都讀 4 張表
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return cached_(['pub', day], getPublicConfigRaw_);
}
function getPublicConfigRaw_() {
  const s = settings_();
  const mask = Math.max(0, Math.min(80, Number(s['背景遮罩深度']) || 0));
  return {
    title: s['網站標題'], subtitle: s['副標題'], logo: imgUrl_(s['Logo網址']),
    color: /^#[0-9a-fA-F]{6}$/.test(s['主色']) ? s['主色'] : '#1d4ed8',
    bg: imgUrl_(s['登入背景圖']), mask: mask, loginNote: s['登入頁說明'],
    notices: notices_('登入頁', null), slides: slides_(), version: APP_VERSION,
    verLabel: (function () { const i = deployInfo_(); return i.ok ? i.label : ''; })(),
    footer: s['頁尾文字'],
    appLogo: s['查詢頁Logo網址'] === '無' ? '' : imgUrl_(s['查詢頁Logo網址'] || s['Logo網址']),
    // 深色模式用的 Logo(空白時依序沿用:同頁淺色 → 登入頁深色 → 登入頁淺色)
    logoDark: imgUrl_(s['Logo網址(深色模式)'] || s['Logo網址']),
    appLogoDark: s['查詢頁Logo網址'] === '無' ? '' :
      imgUrl_(s['查詢頁Logo網址(深色模式)'] || s['查詢頁Logo網址'] || s['Logo網址(深色模式)'] || s['Logo網址'])
  };
}

/** 需登入:歡迎訊息、頁尾、此學院看得到的公告 */
function getSiteInfo(token) {
  const sess = session_(token);
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return cached_(['site', sess.admin ? '#admin' : sess.college, day], () => getSiteInfoRaw_(sess));
}
function getSiteInfoRaw_(sess) {
  const s = settings_();
  return {
    welcome: s['登入後歡迎訊息'].split('{學院}').join(sess.college),
    footer: s['頁尾文字'],
    notices: notices_('登入後', sess.college, !!sess.admin)
  };
}


/* ============ 網頁「設定」頁(只有管理員):公告、輪播、學院帳號、網站外觀 ============
 * 資料仍存在原本的「公告」「輪播」「帳號」「設定」工作表,直接改試算表也可以。
 * 管理員帳號不能從網頁新增、改密碼或停用,只能在試算表處理。 */
const ACC_STATE = '狀態', ACC_OFF = '停用';
const PW_MIN = 4;   // 密碼最少幾碼(可以全部用數字)

function admin_(token) {
  const s = session_(token);
  if (!s.admin) throw new Error('沒有權限');
  return s;
}
function isOn_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function txt_(v, max, name) {   // 一律以純文字寫入:不會被當成公式,也不會被轉成日期或去掉開頭的 0
  v = String(v == null ? '' : v).replace(/\r\n?/g, '\n').trim();
  if (v.length > max) throw new Error('「' + name + '」太長,最多 ' + max + ' 個字');
  return v === '' ? '' : "'" + v;
}
function day_(v, name) {
  v = String(v || '').trim();
  if (v && !(/^\d{4}-\d{2}-\d{2}$/.test(v) && !isNaN(new Date(v)))) throw new Error('「' + name + '」的日期格式不對');
  return v;
}
function link_(v, name) {
  v = String(v || '').trim();
  if (v && !/^https:\/\/[^\s"'<>\\]+$/i.test(v)) throw new Error('「' + name + '」要用 https:// 開頭的網址');
  return v;
}
function img_(v, name) {
  if (IMG_ID.test(String(v || '').trim())) { if (!imgRow_(String(v).trim())) throw new Error('「' + name + '」的圖片不見了,請重新上傳'); return String(v).trim(); }
  v = link_(v, name);
  if (v && !imgUrl_(v)) throw new Error('「' + name + '」不是可以使用的圖片網址');
  return v;
}
/** 讀一張有標題列的表 → 標題位置與有內容的列;sig 用來確認存檔前沒有被別人改過 */
function siteTable_(name, need) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('找不到「' + name + '」工作表。請先在試算表的「評核系統 → 網站設定」建立');
  const v = sh.getDataRange().getValues(), h = v[0].map(x => String(x).trim());
  need.forEach(n => { if (h.indexOf(n) < 0) { h.push(n); sh.getRange(1, h.length).setValue(n); } });
  const rows = v.slice(1).map((r, i) => { r = h.map((_, k) => (r[k] === undefined ? '' : r[k])); return { rn: i + 2, r: r, sig: rowSig_(r) }; });
  return { sh: sh, h: h, rows: rows, g: (r, n) => r[h.indexOf(n)] };
}
function rowSig_(r) { return cacheKey_([JSON.stringify(r.map(snapCell_))]); }
function siteRow_(t, rn, sig) {
  const x = t.rows.find(o => o.rn === Number(rn));
  if (!x || x.sig !== sig) throw new Error('這筆資料剛剛被改過,已重新載入最新內容,請再試一次');
  return x;
}
function putRow_(t, rn, r, set) {
  Object.keys(set).forEach(n => { r[t.h.indexOf(n)] = set[n]; });
  // 只寫有改的欄位,其他欄位(例如自己加的備註)不動
  Object.keys(set).forEach(n => t.sh.getRange(rn, t.h.indexOf(n) + 1).setValue(set[n]));
}
/** 核取方塊會讓空白列也算「有內容」,所以新增時找第一個真正空白的列 */
function freeRow_(t, keys) {
  const b = t.rows.find(o => keys.every(k => String(t.g(o.r, k)).trim() === ''));
  return b ? { rn: b.rn, r: b.r } : { rn: t.rows.length + 2, r: t.h.map(() => '') };
}
function dayOf_(v) { const d = toDate_(v); return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : ''; }

function getSiteAdmin(token) {
  admin_(token);
  const n = siteTable_(NOTICE_SHEET, NOTICE_HEADERS), s = siteTable_(SLIDE_SHEET, SLIDE_HEADERS), a = accTable_();
  const S = x => String(x == null ? '' : x).trim();
  return {
    today: dayOf_(new Date()),
    colleges: Object.keys(accountColleges_()),
    notices: n.rows.filter(o => S(n.g(o.r, '標題')) || S(n.g(o.r, '內容'))).map(o => ({
      rn: o.rn, sig: o.sig, on: isOn_(n.g(o.r, '啟用')), title: S(n.g(o.r, '標題')), body: S(n.g(o.r, '內容')),
      type: S(n.g(o.r, '類型')) === '重要' ? '重要' : '一般', to: S(n.g(o.r, '對象學院')).split(/[,,、;;\s]+/).filter(Boolean),
      pos: S(n.g(o.r, '顯示位置')) || '登入後', start: dayOf_(n.g(o.r, '開始日')), end: dayOf_(n.g(o.r, '結束日')),
      pin: isOn_(n.g(o.r, '置頂')), att: S(n.g(o.r, '附件')), files: noticeFiles_(n.g(o.r, '附件')) })),
    slides: s.rows.filter(o => ['圖片網址', '標題', '說明'].some(k => S(s.g(o.r, k)))).map(o => ({
      rn: o.rn, sig: o.sig, on: isOn_(s.g(o.r, '啟用')), order: Number(s.g(o.r, '順序')) || 999, src: S(s.g(o.r, '圖片網址')), img: imgUrl_(s.g(o.r, '圖片網址')),
      title: S(s.g(o.r, '標題')), desc: S(s.g(o.r, '說明')), link: S(s.g(o.r, '連結網址')), start: dayOf_(s.g(o.r, '開始日')), end: dayOf_(s.g(o.r, '結束日'))
    })).sort((x, y) => x.order - y.order || x.rn - y.rn),
    accounts: a.rows.filter(o => S(o.r[0]) && S(o.r[0]) !== ADMIN_ROLE).map(o => ({ rn: o.rn, sig: o.sig, name: S(o.r[0]), user: S(o.r[1]), pw: !!S(o.r[2]), off: S(a.g(o.r, ACC_STATE)) === ACC_OFF })),
    admins: a.rows.filter(o => S(o.r[0]) === ADMIN_ROLE).length,
    site: settings_()
  };
}

function saveNotice(token, d) {
  admin_(token); d = d || {};
  const title = txt_(d.title, 100, '標題'), body = txt_(d.body, 5000, '內容');
  if (!title) throw new Error('請填標題');
  if (['登入後', '登入頁', '皆可'].indexOf(d.pos) < 0) throw new Error('請選擇顯示位置');
  const start = day_(d.start, '開始日'), end = day_(d.end, '結束日');
  if (start && end && end < start) throw new Error('結束日不能早於開始日');
  const ok = accountColleges_(), to = [].concat(d.to || []).map(String);
  const files = [].concat(d.files || []).map(f => ({ n: String(f.name || '').replace(/[|\n]/g, ' ').trim(), u: link_(f.url, '附件') })).filter(f => f.u).slice(0, 20);
  return withUndo_('', [NOTICE_SHEET], () => {
    const t = siteTable_(NOTICE_SHEET, NOTICE_HEADERS), x = d.rn ? siteRow_(t, d.rn, d.sig) : freeRow_(t, ['標題', '內容']);
    const old = d.rn ? String(t.g(x.r, '對象學院')).split(/[,,、;;\s]+/) : [];
    to.forEach(c => { if (!ok[c] && old.indexOf(c) < 0) throw new Error('找不到學院:' + c); });
    if (to.length && d.pos === '登入頁') throw new Error('登入頁任何人都看得到,不能只給部分學院。請改成「登入後」');
    putRow_(t, x.rn, x.r, { 啟用: !!d.on, 標題: title, 內容: body, 類型: d.type === '重要' ? '重要' : '一般', 對象學院: txt_(to.join('、'), 1000, '對象學院'),
      顯示位置: d.pos, 開始日: start, 結束日: end, 置頂: !!d.pin, 附件: txt_(files.map(f => (f.n ? f.n + '|' : '') + f.u).join('\n'), 8000, '附件') });
    return { ok: true };
  });
}
function delNotice(token, rn, sig) { return delSite_(token, NOTICE_SHEET, NOTICE_HEADERS, rn, sig); }
function delSlide(token, rn, sig) { return delSite_(token, SLIDE_SHEET, SLIDE_HEADERS, rn, sig); }
function delSite_(token, name, need, rn, sig) {
  admin_(token);
  return withUndo_('', [name], () => { const t = siteTable_(name, need); t.sh.deleteRow(siteRow_(t, rn, sig).rn); return { ok: true }; });
}

function saveSlide(token, d) {
  admin_(token); d = d || {};
  const src = img_(d.src, '圖片網址');
  if (!src) throw new Error('請選擇圖片');
  const start = day_(d.start, '開始日'), end = day_(d.end, '結束日');
  if (start && end && end < start) throw new Error('結束日不能早於開始日');
  const title = txt_(d.title, 80, '標題'), desc = txt_(d.desc, 200, '說明'), link = link_(d.link, '點圖片後打開的網址');
  return withUndo_('', [SLIDE_SHEET], () => {
    const t = siteTable_(SLIDE_SHEET, SLIDE_HEADERS), x = d.rn ? siteRow_(t, d.rn, d.sig) : freeRow_(t, ['圖片網址', '標題', '說明']);
    const set = { 啟用: !!d.on, 圖片網址: txt_(src, 2000, '圖片網址'), 標題: title, 說明: desc, 連結網址: txt_(link, 2000, '連結網址'), 開始日: start, 結束日: end };
    if (!d.rn) set['順序'] = t.rows.reduce((m, o) => Math.max(m, Number(t.g(o.r, '順序')) || 0), 0) + 1;
    putRow_(t, x.rn, x.r, set);
    return { ok: true };
  });
}
/** list:依新順序排列的 [列號, sig] */
function moveSlides(token, list) {
  admin_(token);
  return withUndo_('', [SLIDE_SHEET], () => {
    const t = siteTable_(SLIDE_SHEET, SLIDE_HEADERS), L = [].concat(list || []).map(p => siteRow_(t, p[0], p[1]));
    L.forEach((x, i) => putRow_(t, x.rn, x.r, { 順序: i + 1 }));
    return { ok: true };
  });
}

function saveSite(token, changes) {
  admin_(token); changes = changes || {};
  const KEY = {}; SETTING_DEFAULTS.forEach(d => { KEY[d[0]] = d; });
  const set = {};
  Object.keys(changes).forEach(k => {
    if (!KEY[k]) throw new Error('沒有這個設定:' + k);
    let v = String(changes[k] == null ? '' : changes[k]).trim();
    if (/Logo網址|背景圖/.test(k) && !(k === '查詢頁Logo網址' && v === '無')) v = img_(v, k);
    if (k === '主色' && !/^#[0-9a-f]{6}$/i.test(v)) throw new Error('主色請用 # 加 6 碼,例如 #1d4ed8');
    if (k === '背景遮罩深度' && !(/^\d{1,2}$/.test(v) && Number(v) <= 80)) throw new Error('背景變暗的程度請填 0 到 80');
    if (k === '網站標題' && !v) throw new Error('請填網站標題');
    set[k] = txt_(v, 2000, k);
  });
  return withUndo_('', [SETTINGS_SHEET], () => {
    const t = siteTable_(SETTINGS_SHEET, ['項目', '內容', '說明']);
    Object.keys(set).forEach(k => {
      const x = t.rows.find(o => String(o.r[0]).trim() === k);
      if (x) t.sh.getRange(x.rn, 2).setValue(set[k]);
      else { const n = t.sh.getLastRow() + 1; t.sh.getRange(n, 1, 1, 3).setValues([[k, set[k], KEY[k][2]]]); }
    });
    return { ok: true };
  });
}

/* ---------- 上傳的圖片 ----------
 * 存在隱藏的「圖片」工作表(一列一張,內容分段放),不需要雲端硬碟權限。
 * 「輪播」「設定」表裡會寫成 img:代號;沒有用到的圖片,超過一天後下次上傳時會自動清掉。 */
const IMG_SHEET = '圖片', IMG_PART = 45000, IMG_MAX = 800000;
function imgRow_(id) {
  const sh = ss_().getSheetByName(IMG_SHEET), n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1) return 0;
  const i = sh.getRange(2, 1, n, 1).getValues().findIndex(r => String(r[0]) === id);
  return i < 0 ? 0 : i + 2;
}
/** 未登入也能呼叫:登入頁的輪播、Logo、背景圖要用 */
function getImage(id) {
  id = String(id || '');
  if (!IMG_ID.test(id)) throw new Error('找不到圖片');
  const hit = cacheGetBig_(id);
  if (hit) return hit;
  const rn = imgRow_(id);
  if (!rn) throw new Error('找不到圖片');
  const sh = ss_().getSheetByName(IMG_SHEET), n = Number(sh.getRange(rn, 3).getValue());
  const s = sh.getRange(rn, 4, 1, n).getValues()[0].join('');
  cachePutBig_(id, s, 21600);
  return s;
}
function saveImage(token, data) {
  admin_(token);
  data = String(data || '');
  if (data.length > IMG_MAX) throw new Error('圖片太大,請換一張小一點的');
  if (!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/]+={0,2}$/.test(data)) throw new Error('只能上傳 JPG、PNG 或 WebP 圖片');
  return withLock_(() => {
    let sh = ss_().getSheetByName(IMG_SHEET);
    if (!sh) {
      sh = ss_().insertSheet(IMG_SHEET);
      sh.getRange(1, 1, 1, 4).setValues([['代號', '上傳時間', '段數', '圖片內容(系統使用,請勿修改)']]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.hideSheet();
    }
    cleanImages_(sh);
    const id = 'img:' + Utilities.getUuid().replace(/-/g, '').slice(0, 16), p = [];
    for (let i = 0; i < data.length; i += IMG_PART) p.push("'" + data.slice(i, i + IMG_PART));
    sh.getRange(sh.getLastRow() + 1, 1, 1, 3 + p.length).setValues([[id, Date.now(), p.length].concat(p)]);
    return id;
  });
}
function cleanImages_(sh) {
  const n = sh.getLastRow() - 1, used = {};
  if (n < 1) return;
  [SLIDE_SHEET, SETTINGS_SHEET].forEach(name => {
    const t = ss_().getSheetByName(name);
    if (t) t.getDataRange().getValues().forEach(r => r.forEach(v => { const k = String(v).trim(); if (IMG_ID.test(k)) used[k] = 1; }));
  });
  const v = sh.getRange(2, 1, n, 2).getValues();
  for (let i = n - 1; i >= 0; i--) if (!used[String(v[i][0])] && Date.now() - Number(v[i][1]) > 86400000) sh.deleteRow(i + 2);
}

/* ---------- 學院帳號 ---------- */
function accTable_() {
  const sh = accountSheet_(), v = sh.getDataRange().getValues(), h = v[0].map(x => String(x).trim());
  while (h.length < 5) h.push('');
  const rows = v.slice(1).map((r, i) => { r = h.map((_, k) => (r[k] === undefined ? '' : r[k])); return { rn: i + 2, r: r, sig: rowSig_(r) }; });
  return { sh: sh, h: h, rows: rows, g: (r, n) => (h.indexOf(n) < 0 ? '' : r[h.indexOf(n)]) };
}
function accUser_(t, user, rn) {
  user = String(user || '').trim();
  if (!/^[A-Za-z0-9._-]{2,30}$/.test(user)) throw new Error('登入帳號請用 2 到 30 個英文字母或數字');
  if (t.rows.some(o => o.rn !== rn && String(o.r[1]).trim().toLowerCase() === user.toLowerCase())) throw new Error('帳號「' + user + '」已經有人用了');
  return user;
}
function accPw_(sh, rn, pw) {
  pw = String(pw || '');
  if (pw.length < PW_MIN) throw new Error('密碼至少 ' + PW_MIN + ' 碼');
  if (pw.length > 100) throw new Error('密碼太長');
  const salt = Utilities.getUuid();
  sh.getRange(rn, 3, 1, 2).setValues([[hash_(salt, pw), salt]]);
}
function accRow_(t, rn, sig) {
  const x = siteRow_(t, rn, sig);
  if (String(x.r[0]).trim() === ADMIN_ROLE) throw new Error('管理員帳號只能在試算表修改');
  return x;
}
function addAccount(token, name, user, pw) {
  admin_(token);
  return withLock_(() => {
    const t = accTable_();
    name = String(name || '').trim();
    if (!name) throw new Error('請填學院名稱');
    if (name === ADMIN_ROLE) throw new Error('管理員帳號只能在試算表新增');
    if (name.length > 40 || /[,,、;;\s'"<>=]/.test(name)) throw new Error('學院名稱不能有空格、頓號或特殊符號');
    if (t.rows.some(o => String(o.r[0]).trim() === name)) throw new Error('「' + name + '」已經有帳號了');
    user = accUser_(t, user, 0);
    if (String(pw || '').length < PW_MIN) throw new Error('密碼至少 ' + PW_MIN + ' 碼');
    const b = t.rows.find(o => !String(o.r[0]).trim() && !String(o.r[1]).trim()), rn = b ? b.rn : t.rows.length + 2;
    t.sh.getRange(rn, 1, 1, 2).setValues([[txt_(name, 40, '學院名稱'), txt_(user, 30, '登入帳號')]]);
    accPw_(t.sh, rn, pw);
    return { ok: true };
  });
}
function setAccountUser(token, rn, sig, user) {
  admin_(token);
  return withLock_(() => {
    const t = accTable_(), x = accRow_(t, rn, sig), old = String(x.r[1]).trim();
    user = accUser_(t, user, x.rn);
    t.sh.getRange(x.rn, 2).setValue(txt_(user, 30, '登入帳號'));
    if (old && old !== user) kick_(old);
    return { ok: true };
  });
}
function setAccountPw(token, rn, sig, pw) {
  admin_(token);
  return withLock_(() => {
    const t = accTable_(), x = accRow_(t, rn, sig), user = String(x.r[1]).trim();
    if (!user) throw new Error('請先設定登入帳號');
    accPw_(t.sh, x.rn, pw);
    unlock_(user);
    kick_(user);
    return { ok: true };
  });
}
function setAccountOff(token, rn, sig, off) {
  admin_(token);
  return withLock_(() => {
    const t = accTable_(), x = accRow_(t, rn, sig);
    let c = t.h.indexOf(ACC_STATE);
    if (c < 0) { c = t.h.length; t.sh.getRange(1, c + 1).setValue(ACC_STATE); }
    t.sh.getRange(x.rn, c + 1).setValue(off ? ACC_OFF : '');
    if (off) kick_(String(x.r[1]).trim()); else unlock_(String(x.r[1]).trim());
    return { ok: true };
  });
}
/** 重設密碼或恢復使用後,解除「打錯太多次」的鎖定 */
function unlock_(user) {
  CacheService.getScriptCache().remove(keyOf_('fail_', nfkc_(String(user)).trim()));
}
/** 停用、改帳號或重設密碼後,讓這個帳號目前的登入立即失效(超過登入時效的紀錄會自動清掉) */
function kick_(user) {
  const now = Date.now(), m = kicked_(), o = {};
  Object.keys(m).forEach(k => { if (now - m[k] < SESSION_SECONDS * 1000 + 600000) o[k] = m[k]; });
  o[String(user).toLowerCase()] = now;
  PropertiesService.getScriptProperties().setProperty('KICK', JSON.stringify(o));
}
function kicked_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('KICK') || '{}'); } catch (e) { return {}; } }

/* ============ 試算表外觀(只改格式,不動資料) ============
 * 選單「🎨 美化所有工作表/更新使用說明」或各「建立…表」完成後自動套用。可重複執行。 */
const GUIDE_SHEET = '使用說明';
const STY = { head: '#1e3a5f', headFont: '#ffffff', band: '#f4f7fb', line: '#d6dde6', soft: '#8a94a3' };
const TAB = { 帳號: '#c0392b', 設定: '#16a085', 公告: '#27ae60', 輪播: '#27ae60', 學期日期: '#27ae60', 課程銜接: '#8e44ad', 課程停開: '#8e44ad', 對照排除: '#8e44ad', 教師變動確認: '#8e44ad', 資料總表: '#2c6fbb', 匯入區: '#e67e22', 學院對照: '#7f8c8d', 系所對照: '#7f8c8d', 系所更名對照: '#7f8c8d', 使用說明: '#8e44ad' };

function beautifySheets() {
  menuGuard_();
  const errs = applySheetStyles_();
  SpreadsheetApp.getUi().alert(errs.length
    ? '🎨 大部分工作表已套用外觀,但以下項目沒有完成(資料不受影響):\n' + errs.join('\n')
    : '🎨 已套用外觀並更新「使用說明」頁。\n(只調整格式,資料內容沒有任何變動;之後可隨時重新執行)');
}

/** 共用:標題列、欄寬、斑馬紋、凍結、頁籤顏色、標題註解 */
function styleTable_(sh, widths, notes) {
  const n = widths.length, rows = Math.max(sh.getMaxRows(), 2);
  sh.getBandings().forEach(b => b.remove());
  const head = sh.getRange(1, 1, 1, n);
  head.setBackground(STY.head).setFontColor(STY.headFont).setFontWeight('bold').setFontSize(11)
      .setVerticalAlignment('middle').setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(1, 34);
  sh.setFrozenRows(1);
  const band = sh.getRange(1, 1, rows, n).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
  band.setHeaderRowColor(STY.head).setFirstRowColor('#ffffff').setSecondRowColor(STY.band);
  sh.getRange(2, 1, rows - 1, n).setFontSize(10).setVerticalAlignment('middle');
  head.setBorder(true, true, true, true, true, true, STY.head, SpreadsheetApp.BorderStyle.SOLID);
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  if (TAB[sh.getName()]) sh.setTabColor(TAB[sh.getName()]);
  if (notes) Object.keys(notes).forEach(i => sh.getRange(1, Number(i) + 1).setNote(notes[i]));
}
function cf_(range, kind, val, bg, fg, bold) {
  let b = SpreadsheetApp.newConditionalFormatRule();
  b = kind === 'eq' ? b.whenTextEqualTo(val) : b.whenFormulaSatisfied(val);
  if (bg) b = b.setBackground(bg);
  if (fg) b = b.setFontColor(fg);
  if (bold) b = b.setBold(true);
  return b.setRanges([range]).build();
}
function protectWarn_(sh, range, desc) {
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => { if (p.getDescription() === desc) p.remove(); });
  range.protect().setDescription(desc).setWarningOnly(true);
}

function applySheetStyles_() {
  const ss = ss_();
  const get = n => ss.getSheetByName(n);
  const errs = [];
  const safe = (name, fn) => { try { fn(); } catch (e) { errs.push('・' + name + ':' + e.message); } };
  let sh;

  if ((sh = get(ACCOUNT_SHEET))) safe('帳號', () => {
    styleTable_(sh, [150, 110, 150, 150, 260], {
      0: '單位名稱:必須與資料中的學院名稱一致;填「管理員」= 管理員帳號',
      1: '登入帳號:自訂,建議小寫英數,不可重複',
      2: '密碼雜湊:請用選單「設定/重設選取列的密碼」,不要手動修改',
      3: '鹽:與密碼雜湊一起產生,不要手動修改' });
    const rows = sh.getMaxRows() - 1;
    sh.getRange(2, 3, rows, 2).setFontColor(STY.soft).setFontSize(8).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    sh.getRange(2, 1, rows, 1).setFontWeight('bold');
    protectWarn_(sh, sh.getRange(2, 3, rows, 2), '密碼雜湊與鹽(請用選單設定密碼,勿手動修改)');
    const body = sh.getRange(2, 1, rows, 5);
    sh.setConditionalFormatRules([
      cf_(body, 'f', '=AND($A2="' + ADMIN_ROLE + '")', '#fff4d6', null, true),
      cf_(body, 'f', '=AND($A2<>"",OR($B2="",$C2=""))', '#fde2e1', '#b71939', false)
    ]);
    sh.getRange(1, 5).setNote('列底色:金色=管理員;紅色=尚未填帳號或尚未設定密碼');
  });

  if ((sh = get(DATA_SHEET))) safe('資料總表', () => {
    styleTable_(sh, [56, 50, 70, 210, 110, 120, 120, 180, 140, 80, 170, 320, 120, 110, 70, 70, 76], {
      [COL.college]: '歸屬學院:依「學院對照」「系所對照」自動決定;網頁上手動改過會記在「手動修改欄位」',
      [COL.orig]: '原學院名稱:上傳檔案裡寫的學院名稱(原樣保留)',
      [COL.result]: '評核結果:A+、A、B、免評、未繳交',
      [COL.rnote]: '評核備註:例如「114-115免評」「通過1132梯次免評」,免評延續與認證規則依此判斷',
      [COL.manual]: '手動修改欄位:在網頁「編輯」改過的欄位,重新上傳時不會被覆蓋',
      [COL.seq]: '同課序號:同一學期同一課程代碼的第 2 筆以上才會有數字',
      [COL.score]: '校評量(優良獎勵判斷用)',
      [COL.rate]: '填答率(優良獎勵判斷用)' });
    const rows = sh.getMaxRows() - 1;
    sh.getRange(2, COL.year + 1, rows, 2).setHorizontalAlignment('center');
    sh.getRange(2, COL.result + 1, rows, 1).setHorizontalAlignment('center');
    sh.getRange(2, COL.comment + 1, rows, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    sh.getRange(2, COL.score + 1, rows, 1).setNumberFormat('0.00').setHorizontalAlignment('right');
    sh.getRange(2, COL.rate + 1, rows, 1).setNumberFormat('0.00%').setHorizontalAlignment('right');
    sh.getRange(2, COL.at + 1, rows, 1).setFontColor(STY.soft);
    const res = sh.getRange(2, COL.result + 1, rows, 1), all = sh.getRange(2, 1, rows, DATA_HEADERS.length);
    sh.setConditionalFormatRules([
      cf_(res, 'eq', 'A+', '#fff3c4', '#8a6100', true),
      cf_(res, 'eq', 'A', '#e3efff', '#004a72', true),
      cf_(res, 'eq', 'B', '#fde2e1', '#b71939', true),
      cf_(res, 'eq', '免評', '#eef1f4', '#5b6472', false),
      cf_(res, 'eq', '未繳交', '#ffe7d1', '#a64b00', true),
      cf_(all, 'f', '=$' + colLetter_(COL.manual) + '2<>""', '#f1eafc', null, false)
    ]);
  });

  if ((sh = get(SETTINGS_SHEET))) safe('設定', () => {
    styleTable_(sh, [180, 420, 520], { 1: '在這一欄填內容;改完重新整理網頁即生效,不需重新部署' });
    const rows = sh.getMaxRows() - 1;
    sh.getRange(2, 1, rows, 1).setFontWeight('bold').setBackground('#eaf6f2');
    sh.getRange(2, 2, rows, 1).setWrap(true).setVerticalAlignment('top');
    sh.getRange(2, 3, rows, 1).setFontColor(STY.soft).setFontStyle('italic').setWrap(true).setVerticalAlignment('top');
  });

  if ((sh = get(NOTICE_SHEET))) safe('公告', () => {
    styleTable_(sh, [56, 200, 420, 70, 200, 90, 100, 100, 56, 380], {
      0: '勾選才會顯示', 3: '一般/重要(重要會有紅色邊框)', 4: '留空=全部單位;可填多個,用「、」分隔(有指定學院的公告不會出現在登入頁)',
      5: '登入頁/登入後/皆可', 6: '留空=立即', 7: '留空=不下架', 8: '勾選=置頂',
      9: '一行一個檔案,格式「檔名.副檔名|雲端硬碟分享連結」(檔名可省略)。檔案需設為「知道連結的任何人都能檢視」' });
    sh.getRange(2, 10, rows0_(sh), 1).setWrap(true);
    const rows = sh.getMaxRows() - 1;
    sh.getRange(2, 1, rows, 1).setHorizontalAlignment('center');
    sh.getRange(2, 9, rows, 1).setHorizontalAlignment('center');
    sh.getRange(2, 3, rows, 1).setWrap(true);
    const body = sh.getRange(2, 1, rows, NOTICE_HEADERS.length);
    sh.setConditionalFormatRules([
      cf_(body, 'f', '=AND($B2<>"",$A2<>TRUE)', '#f2f2f2', '#9aa0a6', false),
      cf_(body, 'f', '=AND($A2=TRUE,$D2="重要")', '#fde2e1', null, false),
      cf_(body, 'f', '=AND($A2=TRUE,$I2=TRUE)', '#fff4d6', null, false)
    ]);
    sh.getRange(1, 2).setNote('列底色:灰=未啟用;紅=重要;金=置頂');
  });

  if ((sh = get(STOP_SHEET))) safe('課程停開', () => {
    styleTable_(sh, [110, 220, 160, 100, 100, 140, 200], {
      0: '停開課程的代碼', 3: '這學期起不再顯示免評延續', 4: '1、2、暑1、暑2', 5: '系統自動填入',
      6: '之後同代碼(或已銜接的新代碼)再有正式資料即視為復開;刪除這一列即取消停開' });
    sh.getRange(2, 1, rows0_(sh), 1).setHorizontalAlignment('center');
    sh.getRange(2, 4, rows0_(sh), 2).setHorizontalAlignment('center');
  });
  if ((sh = get(LINK_SHEET))) safe('課程銜接', () => {
    styleTable_(sh, [70, 70, 110, 220, 110, 220, 160, 140, 320], {
      0: '新代碼開始的學年', 1: '1、2、暑1、暑2', 2: '換單位後的新課程代碼', 4: '原本的課程代碼(有免評延續的那門課)',
      7: '系統自動填入', 8: '刪除這一列即取消銜接' });
    sh.getRange(2, 1, rows0_(sh), 3).setHorizontalAlignment('center');
  });
  if ((sh = get(TERM_SHEET))) safe('學期日期', () => {
    styleTable_(sh, [70, 70, 120, 120, 300], {
      1: '1、2、暑1、暑2', 2: '這天起算為該學期', 3: '這天(含)以前仍算該學期',
      4: '今天落在哪一列的期間,網站就以那一列為「目前學期」;多列重疊時取期間最短的(暑修期間會顯示暑1/暑2)' });
    const rows = rows0_(sh);
    sh.getRange(2, 1, rows, 4).setHorizontalAlignment('center');
    sh.getRange(2, 3, rows, 2).setNumberFormat('yyyy-mm-dd');
    const ct = currentTerm_();
    sh.setConditionalFormatRules([
      cf_(sh.getRange(2, 1, rows, TERM_HEADERS.length), 'f', '=AND($A2=' + ct.y + ',$B2="' + ct.t + '")', '#e6f4ea', '#137333', true),
      cf_(sh.getRange(2, 3, rows, 2), 'f', '=AND($C2<>"",$D2<>"",$D2<$C2)', '#fce8e6', '#c5221f', true)]);
  });
  if ((sh = get(SLIDE_SHEET))) safe('輪播', () => {
    styleTable_(sh, [56, 56, 380, 200, 320, 300, 100, 100], {
      0: '勾選才會顯示', 1: '數字小的先播', 2: '圖片網址或雲端硬碟分享連結(建議 16:9,例如 1600×900;需設為知道連結者可檢視)',
      3: '可空白;有填會疊在圖片下方', 4: '可空白', 5: '可空白;點圖片會開新分頁(需 https)', 6: '留空=立即', 7: '留空=不下架' });
    const rows = rows0_(sh);
    sh.getRange(2, 1, rows, 2).setHorizontalAlignment('center');
    sh.getRange(2, 3, rows, 1).setWrap(true);
    sh.setConditionalFormatRules([cf_(sh.getRange(2, 1, rows, SLIDE_HEADERS.length), 'f', '=AND($C2<>"",$A2<>TRUE)', '#f2f2f2', '#9aa0a6', false)]);
  });
  if ((sh = get(COLLEGE_MAP_SHEET))) safe('學院對照', () => styleTable_(sh, [200, 200, 150, 360], { 2: '直接=依 B 欄;依系所=改看「系所對照」' }));
  if ((sh = get(DEPT_MAP_SHEET))) safe('系所對照', () => styleTable_(sh, [240, 180, 300]));
  if ((sh = get(DEPT_RENAME_SHEET))) safe('系所更名對照', () => styleTable_(sh, [240, 240, 300], { 0: '同一開課單位更名時,舊名稱填這裡;優良獎勵判斷時新舊名稱視為同一單位' }));
  if ((sh = get(STAGING_SHEET))) safe('匯入區', () => {
    sh.setTabColor(TAB['匯入區']);
    sh.getRange(1, 1).setNote('備用匯入:把整張評核表(含標題列)貼在 A1 開始,再執行選單「📂 資料管理 → 匯入「匯入區」資料」');
  });
  safe('使用說明', buildGuide_);
  return errs;
}

/** 「使用說明」頁:每次重建(只放說明文字,不放資料) */
/** 建立「學期日期」表,預填 107~116 學年依常見學期制的起訖(第 1 學期 8/1~1/31、第 2 學期 2/1~7/31);
 *  暑1/暑2 列日期留空,請依當年暑修公告填寫。已存在的表不會被覆蓋,只補上缺少的學年。 */
function initTermSheet_(ss) {
  let sh = ss.getSheetByName(TERM_SHEET);
  if (!sh) {
    sh = ss.insertSheet(TERM_SHEET);
    sh.getRange(1, 1, 1, TERM_HEADERS.length).setValues([TERM_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const have = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { have[String(r[0]).trim() + '|' + normTermCell_(r[1])] = 1; });
  const rows = [];
  const lastY = Math.max(116, currentAcademicYear_() + 1);
  for (let y = 107; y <= lastY; y++) {
    const g = y + 1911;
    if (!have[y + '|1']) rows.push([y, '1', new Date(g, 7, 1), new Date(g + 1, 0, 31), '常見學期制:8/1 ~ 隔年 1/31']);
    if (!have[y + '|2']) rows.push([y, '2', new Date(g + 1, 1, 1), new Date(g + 1, 6, 31), '常見學期制:2/1 ~ 7/31']);
    if (!have[y + '|暑1']) rows.push([y, '暑1', '', '', '請依當年暑修第一期公告填寫']);
    if (!have[y + '|暑2']) rows.push([y, '暑2', '', '', '請依當年暑修第二期公告填寫']);
  }
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, TERM_HEADERS.length).setValues(rows);
  sh.getRange(2, 2, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('@');
  sh.getRange(2, 3, Math.max(1, sh.getMaxRows() - 1), 2).setNumberFormat('yyyy-mm-dd');
  return sh;
}

function rows0_(sh) { return Math.max(1, sh.getMaxRows() - 1); }

function buildGuide_() {
  const ss = ss_();
  let sh = ss.getSheetByName(GUIDE_SHEET);
  if (!sh) sh = ss.insertSheet(GUIDE_SHEET, 0);
  const all = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  all.breakApart();
  sh.showColumns(1, sh.getMaxColumns());
  sh.clear();
  sh.getBandings().forEach(b => b.remove());
  const R = [];
  const add = (a, b, kind) => R.push({ a: a, b: b || '', kind: kind || '' });
  add('📘 遠距教學評核查詢系統 — 控制檔使用說明', '', 'title');
  add('此頁由選單「🎨 美化所有工作表/更新使用說明」自動產生,可隨時重新產生。', '', 'sub');
  add('一、工作表說明', '', 'sec');
  add('帳號', '各單位與管理員的登入帳號。密碼只存雜湊值,請用選單設定;紅底=尚未設定密碼。');
  add('資料總表', '所有評核資料(由網頁「上傳資料」寫入)。可直接修改內容,但不要改第 1 列標題或欄位順序。');
  add('設定', '網站標題、Logo(含深色模式)、主色、登入背景、說明文字、頁尾。改完重新整理網頁即生效。');
  add('公告', '網頁公告:勾「啟用」才顯示;可設對象學院、顯示位置、上下架日期、置頂。「附件」欄一行一個檔案(檔名|雲端硬碟分享連結),使用者點公告即可下載。');
  add('課程停開', '免評延續中的課程停開時,在網頁「編輯」設定停開起算學期即寫入此表;之後再有正式資料即自動視為復開。刪除一列即取消停開。');
  add('課程銜接 / 對照排除', '課程改代碼後是不是同一門課:在網頁「課程對照」頁確認後自動寫入(是→課程銜接,不是→對照排除);刪除一列即取消。');
  add('教師變動確認', '同一代碼換老師時,在網頁「課程對照」頁選「同一門」或「視為不同課」的結果;刪除一列即取消。');
  add('學期日期', '網站「目前學期」的依據:今天落在哪一列的開始日~結束日之間,就以那一列為目前學期;暑修日期請每年補上。');
  add('輪播', '登入頁左側的 16:9 輪播圖:勾「啟用」、填圖片網址,依「順序」播放;可加標題、說明與點擊連結。');
  add('學院對照 / 系所對照', '資料中的學院名稱 → 歸屬單位(例如舊名稱、依系所歸屬)。改完執行「重新計算歸屬學院」。');
  add('系所更名對照', '同一開課單位更名(舊名稱 → 新名稱),優良獎勵判斷「開課單位是否變動」時視為相同。');
  add('匯入區', '備用:網頁無法上傳時,把評核表貼在這裡,再用選單匯入。');
  add('二、每學期常用操作', '', 'sec');
  add('上傳評核表', '用管理員帳號登入網頁 →「上傳資料」→ 選檔 →「檢查」看報告 → 確認後「確認匯入」(有問題時需勾「仍要匯入」)。');
  add('補審查意見', '上傳含「審查意見」欄的評核表即可,已存在的課程會更新、不會重複。');
  add('新增學院', '選單「👤 帳號管理 → 新增學院帳號」,再對該列「設定/重設選取列的密碼」。');
  add('更新程式後', 'Apps Script 部署新版本 → 選單「🌐 網站設定 → 記錄部署版本」輸入版本號(登入頁會顯示)。');
  add('檢查', '選單「✅ 檢查設定」:列出缺少的密碼、未歸屬的資料等問題。');
  add('三、注意事項', '', 'sec');
  add('共用設定', '一般存取權設為「知道連結的任何人」+「檢視者」。改成「限制」時,登入多個 Google 帳號的人可能打不開網站;絕對不要設成「編輯者」,否則別人能改資料和程式。');
  add('連結不要外流', '拿到這份控制檔連結的人,看得到全部學院的資料。連結不要傳給任何人,也不要貼在群組或信件;使用者只給網站網址。');
  add('圖片與附件', 'Logo、背景圖、輪播圖、公告附件的檔案要設為「知道連結的任何人都能檢視」,而且不要和控制檔放在同一個共用資料夾。');
  add('不要手動改', '「帳號」表的密碼雜湊與鹽、「資料總表」第 1 列標題。');
  add('外觀', '格式跑掉時,重新執行選單「🎨 美化所有工作表」即可,不會動到資料。');
  add('四、換人或換 Google 帳號', '', 'sec');
  add('只換人', 'Google 帳號不變時不用重新部署,網址也不變。請更換 Google 帳號的密碼、驗證手機與備援信箱,再更換網站的管理員密碼。');
  add('換 Google 帳號', '用新帳號把這份控制檔「檔案 → 建立副本」,再從副本的 Apps Script「新增部署作業」。資料、登入帳號與密碼都會保留,但網址會變,要重新通知各學院。');
  add('換帳號要自己搬', 'Logo、背景圖、輪播圖、公告附件的檔案仍在舊帳號的雲端硬碟,請先搬到新帳號並換掉連結,再停用舊帳號。');
  add('建立副本之後', '只使用新的控制檔與新網站,舊的不要再修改;確認各學院都改用新網址後,再封存舊的部署。');
  sh.getRange(1, 1, R.length, 2).setValues(R.map(x => [x.a, x.b]));
  sh.setColumnWidth(1, 200); sh.setColumnWidth(2, 760);
  sh.getRange(1, 1, R.length, 2).setVerticalAlignment('middle').setWrap(true).setFontSize(10);
  R.forEach((x, i) => {
    const row = i + 1, rg = sh.getRange(row, 1, 1, 2);
    if (x.kind === 'title') { rg.merge().setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setBackground(STY.head); sh.setRowHeight(row, 44); }
    else if (x.kind === 'sub') { rg.merge().setFontColor(STY.soft).setFontStyle('italic'); }
    else if (x.kind === 'sec') { rg.merge().setFontSize(12).setFontWeight('bold').setFontColor('#1e3a5f').setBackground('#e8eef7'); sh.setRowHeight(row, 30); }
    else { sh.getRange(row, 1).setFontWeight('bold').setFontColor('#1e3a5f'); sh.setRowHeight(row, 26); }
  });
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(0);
  sh.setTabColor(TAB['使用說明']);
  if (sh.getMaxColumns() > 2) sh.hideColumns(3, sh.getMaxColumns() - 2);
}
