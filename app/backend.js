/* 由 install/code.gs 產生：包成函式，每次呼叫都重新執行一次，和 Apps Script 相同 */
window.makeGAS=function(G){const{SpreadsheetApp,CacheService,PropertiesService,LockService,Utilities,MailApp,UrlFetchApp,LanguageApp,HtmlService,ScriptApp,Session,Date}=G;
/**
 * 舉手｜空間協助系統 v1.3
 * 使用方式：貼到試算表的「擴充功能 → Apps Script」，存檔後重新整理試算表，
 * 從選單「舉手 → 1. 初始化」開始。
 */

const TZ = 'Asia/Taipei';
const SH = { SET: '設定', ROOM: '房間', LOG: '系統紀錄', CASE: '求助紀錄', CHG: '設定紀錄', USER: '帳號', STAT: '統計', TR: '翻譯', TIPS: '自行排錯' };
const TIPS_HEAD = ['地點', '問題類型', '排錯提示'];
const MODES = ['無密碼', '全手動', '半自動', '全自動'];
const SEC_DEF = { '錯誤上限': 5, '鎖定分鐘': 5, '冷卻秒數': 30, '等候過久分鐘': 30, '再次提醒分鐘': 5 };
const SEC_RANGE = { '錯誤上限': [3, 20], '鎖定分鐘': [1, 120], '冷卻秒數': [0, 600], '等候過久分鐘': [5, 180], '再次提醒分鐘': [0, 60] };

/* ===================== 試算表選單 ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('舉手')
    .addItem('1. 初始化', 'setup')
    .addItem('2. 整理版面', 'tidySheets')
    .addSeparator()
    .addItem('新增帳號', 'addAccount')
    .addItem('重設帳號密碼', 'resetAccountPw')
    .addToUi();
}

// 「房間」分頁的欄位（依名稱讀取，欄位順序可以調整，也可以刪除不用的欄）
const ROOM_HEAD = ['代碼', '名稱', '空間類型', '位置說明', '啟用', '歡迎提示', '問題選項（用頓號分隔）', '密碼模式', '密碼', '密碼日期'];

function setup() {
  const ui = SpreadsheetApp.getUi(); // 從網頁呼叫時會在這裡中止，保護設定
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SSID')) {
    const ans = ui.alert('已經初始化過', '再執行一次只會補上缺少的項目，不會刪除現有資料。要繼續嗎？', ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return;
  }
  const book = SpreadsheetApp.getActive();
  props.setProperty('SSID', book.getId());
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  try { CacheService.getScriptCache().removeAll(['p_SSID', 'p_SECRET']); } catch (e) {}

  // 設定
  const s = book.getSheetByName(SH.SET) || book.insertSheet(SH.SET);
  s.getRange('B:B').setNumberFormat('@');
  if (s.getLastRow() === 0) s.appendRow(['項目', '值', '說明']);
  const have = s.getDataRange().getValues().map(function (r) { return r[0]; });
  const defs = [
    ['網頁網址', '', '部署後，把網頁應用程式網址（/exec 結尾）貼在這裡'],
    ['通知信箱', Session.getEffectiveUser().getEmail(), '有人求助時寄信到這裡，交接時改成接手者的信箱'],
    ['自行排錯', '關', '開：送出求助前，先顯示「自行排錯」分頁的提示；關：直接送出（可在辦公頁的設定切換）'],
    ['Teams 通知', '關', '開：有人求助時發訊息到 Teams 頻道；關：不發（網址與開關都在辦公頁的設定）'],
    ['Email 通知', '開', '開：有人求助時寄信到「通知信箱」；關：不寄信，只在辦公頁顯示（可在辦公頁的設定切換）'],
    ['密碼連動', '是', '是：所有地點共用一組密碼；否：各自設定（在「房間」分頁）'],
    ['共用密碼模式', '全手動', '無密碼／全手動／半自動／全自動'],
    ['共用密碼', genPw_(), '4 位數字'],
    ['共用密碼日期', '', '系統使用，請勿修改'],
    ['錯誤上限', '5', '3～20 次'],
    ['鎖定分鐘', '5', '1～120 分鐘'],
    ['冷卻秒數', '30', '0～600 秒'],
    ['等候過久分鐘', '30', '5～180 分鐘'],
    ['再次提醒分鐘', '5', '0～60 分鐘，0 代表不提醒'],
    ['服務時間', '', '例如：週一至週五 08:00-17:00；留白代表不限時間'],
    ['休息日期', '', '例如：2027-01-01、2027-02-05~2027-02-10']
  ];
  defs.forEach(function (d) { if (have.indexOf(d[0]) < 0) s.appendRow(d); });

  // 房間
  const r = book.getSheetByName(SH.ROOM) || book.insertSheet(SH.ROOM);
  if (r.getLastRow() === 0) {
    r.appendRow(ROOM_HEAD);
    r.getRange('A:I').setNumberFormat('@');
    appendRoom_(r, '攝影棚', '歡迎使用攝影棚，遇到問題請按下方按鈕', '燈光、相機、提詞機、其他', '攝影棚');
    appendRoom_(r, '錄音間', '歡迎使用錄音間，錄音中請先暫停再求助', '麥克風、耳機、錄音軟體、其他', '錄音間');
  }

  // 紀錄、帳號、統計（舊版的「紀錄」「狀態」分頁會自動搬移）
  ensureTips_(book);
  migrate_();

  book.toast('正在建立分頁並整理格式，大約需要 30 秒。', '舉手：初始化中…', -1);
  tidy_();
  clearCache_();
  book.toast('初始化完成。', '舉手：完成', 5);
  ui.alert('初始化完成',
    '下一步：\n1. 按右上角「部署 → 新增部署作業」，類型選「網頁應用程式」，執行身分選「我」，存取權選「所有人」。\n' +
    '2. 把得到的網址貼到「設定」分頁的「網頁網址」。\n' +
    '3. 執行選單「舉手 → 新增帳號」建立管理者帳號，登入辦公頁後在「分享」取得各地點的 QR code。', ui.ButtonSet.OK);
}



function tidySheets() {
  const ui = SpreadsheetApp.getUi(); // 從網頁呼叫時會在這裡中止
  const book = SpreadsheetApp.getActive();
  book.toast('正在整理各分頁的格式，大約需要 30 秒，完成前請先不要編輯。', '舉手：整理中…', -1);
  tidy_();
  clearCache_();
  book.toast('各分頁的格式已整理好。', '舉手：完成', 5);
  ui.alert('整理完成', '已統一各分頁的格式，並移除不再使用的欄位。', ui.ButtonSet.OK);
}

// 依欄位名稱新增一個地點
function appendRoom_(sh, name, welcome, cats, type) {
  ensureRoomCol_(sh, '空間類型');
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const val = { '代碼': rand_(10), '名稱': name, '空間類型': type || '', '位置說明': '', '啟用': '是', '歡迎提示': welcome, '問題選項': cats, '密碼模式': '全手動', '密碼': genPw_(), '密碼日期': '' };
  const row = head.map(function (h) { return val[headKey_(h)] != null ? val[headKey_(h)] : ''; });
  sh.appendRow(row);
  try { roomRules_(sh); } catch (e) {}
}
// 舊試算表少了某個欄位時，補在最後一欄
function ensureRoomCol_(sh, name) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (headMap_(head)[name] == null) sh.getRange(1, head.length + 1).setValue(name);
}
function headKey_(h) { h = String(h || '').trim(); return h.indexOf('問題選項') === 0 ? '問題選項' : h; }
function headMap_(head) { const m = {}; head.forEach(function (h, i) { const k = headKey_(h); if (k && m[k] == null) m[k] = i; }); return m; }

/* ===================== 版面整理 ===================== */
// 墨黑表頭、細線分隔、統一欄寬；移除不再使用的欄位；保護系統欄位（只提醒，不鎖死）

function tidy_() {
  const book = book_();
  try { if (/^未命名/.test(book.getName())) book.rename('舉手｜空間協助系統'); } catch (e) {}
  try { if (book.getSpreadsheetTimeZone() !== TZ) book.setSpreadsheetTimeZone(TZ); } catch (e) {} // 時區不是台北時，統計的日期會差一天
  clearCache_();

  // 房間：移除不用的欄位、補齊新欄位、依順序排列
  const r = book.getSheetByName(SH.ROOM);
  if (r && r.getLastRow() > 0) {
    let head = r.getRange(1, 1, 1, r.getLastColumn()).getValues()[0];
    for (let i = head.length - 1; i >= 0; i--) {
      if (['主題色', '圖示', '手機預覽'].indexOf(String(head[i]).trim()) >= 0 || (!String(head[i]).trim() && i >= ROOM_HEAD.length)) r.deleteColumn(i + 1);
    }
    head = r.getRange(1, 1, 1, r.getLastColumn()).getValues()[0];
    ROOM_HEAD.forEach(function (h) {
      if (headMap_(head)[headKey_(h)] == null) { r.getRange(1, head.length + 1).setValue(h); head.push(h); }
    });
    ROOM_HEAD.forEach(function (h, i) {
      head = r.getRange(1, 1, 1, r.getLastColumn()).getValues()[0];
      const cur = headMap_(head)[headKey_(h)];
      if (cur != null && cur > i) r.moveColumns(r.getRange(1, cur + 1, r.getMaxRows(), 1), i + 1);
    });
    const m = headMap_(r.getRange(1, 1, 1, r.getLastColumn()).getValues()[0]);
    for (let row = 2; row <= r.getLastRow(); row++) {
      const nm = r.getRange(row, m['名稱'] + 1).getValue();
      if (!nm) continue;
      if (!r.getRange(row, m['啟用'] + 1).getValue()) r.getRange(row, m['啟用'] + 1).setValue('是');
      const tc = r.getRange(row, m['空間類型'] + 1);
      if (!tc.getValue() && guessType_(nm)) tc.setValue(guessType_(nm));
    }
    r.getRange(1, m['代碼'] + 1, r.getMaxRows(), 1).setNumberFormat('@');
    r.getRange(1, m['密碼'] + 1, r.getMaxRows(), 2).setNumberFormat('@');
    r.getRange(1, 1, r.getMaxRows(), r.getMaxColumns()).clearDataValidations();
    roomRules_(r);
    styleSheet_(r, { '代碼': 110, '名稱': 150, '空間類型': 90, '位置說明': 120, '啟用': 64, '歡迎提示': 340, '問題選項': 280, '密碼模式': 96, '密碼': 72, '密碼日期': 100 },
      ['代碼'], ['歡迎提示', '問題選項']);
    try { r.hideColumns(m['密碼日期'] + 1); } catch (e) {}
    r.getRange(1, m['代碼'] + 1).setNote('系統自動產生，QR code 依代碼連到這個地點，請勿修改。');
    r.getRange(1, m['問題選項'] + 1).setNote('用頓號「、」分隔，最多 10 個；建議在辦公頁「設定 → 地點」修改。');
    protectCols_(r, m, ['代碼', '密碼日期']);
    trimRows_(r, 20);
  }

  // 設定：依用途分組，移除不再使用的項目
  const s = book.getSheetByName(SH.SET);
  if (s && s.getLastRow() > 0) tidySettings_(s);

  // 自行排錯
  const tp = ensureTips_(book);
  styleSheet_(tp, { '地點': 140, '問題類型': 140, '排錯提示': 520 }, [], ['排錯提示']);
  tp.getRange(1, 3).setNote('每一行是一個步驟（儲存格內換行：Alt＋Enter，Mac 為 Option＋Enter）。\n地點、問題類型填「全部」代表通用。\n各空間類型已內建建議提示，建議在辦公頁「設定 → 地點 → 排錯提示」逐一調整，會自動寫到這裡。');
  trimRows_(tp, 20);

  // 帳號
  const us = book.getSheetByName(SH.USER);
  if (us && us.getLastRow() > 0) { tidyUsers_(us); trimRows_(us, 20); }

  // 翻譯
  tidyTr_(book);

  // 求助紀錄
  const cs = book.getSheetByName(SH.CASE);
  if (cs && cs.getLastRow() > 0) {
    cs.getRange('A:B').setNumberFormat('@');
    cs.getRange('F:G').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    cs.getRange('H:H').setNumberFormat('0.0');
    const gc = goCols_(cs);
    cs.getRange(1, gc, cs.getMaxRows(), 1).setNumberFormat('yyyy-mm-dd hh:mm:ss'); cs.getRange(1, gc + 1, cs.getMaxRows(), 1).setNumberFormat('0.0');
    styleSheet_(cs, { '編號': 120, '月份': 76, '地點': 140, '空間類型': 84, '問題類型': 96, '開始時間': 156, '結束時間': 156, '處理時長（分）': 104, '處理時長': 96, '結果': 84, '處理人': 96, '等候過久': 72, '看過排錯提示': 96, '通知': 170, '處理說明': 280, '接手時間': 156, '回應時長（分）': 104 },
      ['編號', '月份', '開始時間', '結束時間', '通知', '接手時間'], ['處理說明']);
    try {
      const n = cs.getMaxRows() - 1;
      cs.setConditionalFormatRules([
        SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$J2="處理中"').setFontColor('#c8102e').setBold(true).setRanges([cs.getRange(2, 1, n, 17)]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$J2="自行排除"').setFontColor('#8a8a85').setRanges([cs.getRange(2, 3, n, 15)]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('是').setFontColor('#c8102e').setBold(true).setRanges([cs.getRange(2, 12, n, 1)]).build()]);
    } catch (e) {}
    cs.getRange(1, 15).setNote('可以自由填寫，例如問題原因與處理方式；其他欄由系統自動記錄。');
    protectCols_(cs, headMap_(cs.getRange(1, 1, 1, cs.getLastColumn()).getValues()[0]), ['編號', '月份', '開始時間', '結束時間', '處理時長（分）', '處理時長', '接手時間', '回應時長（分）']);
  }

  // 設定紀錄、系統紀錄
  const ch = book.getSheetByName(SH.CHG);
  if (ch && ch.getLastRow() > 0) styleSheet_(ch, { '時間': 156, '範圍': 120, '項目': 150, '變更前': 200, '變更後': 260, '來源': 84, '操作人': 120 }, ['時間', '來源'], ['變更前', '變更後']);
  try { migrateLog_(); } catch (e) {} // 舊的「系統紀錄」分頁：異常搬到辦公頁「統計」後移除

  // 統計（依地點數重新排版）
  ensureStats_(true);

  // 移除不再使用的「連結」「狀態」分頁（QR code 改在辦公頁「分享」）
  ['連結', '狀態'].forEach(function (n) { const x = book.getSheetByName(n); if (x) try { book.deleteSheet(x); } catch (e) {} });

  // 分頁順序與顏色：紀錄類紅、設定類黑、系統類灰
  const order = [[SH.CASE, '#c8102e'], [SH.STAT, '#c8102e'], [SH.ROOM, '#111111'], [SH.TIPS, '#111111'], [SH.SET, '#111111'], [SH.USER, '#111111'], [SH.TR, '#111111'], [SH.CHG, '#8a8a85']];
  order.forEach(function (o, i) {
    const sh = book.getSheetByName(o[0]);
    if (!sh) return;
    try { sh.setTabColor(o[1]); sh.setHiddenGridlines(false); book.setActiveSheet(sh); book.moveActiveSheet(i + 1); } catch (e) {}
  });
  try { book.setActiveSheet(book.getSheetByName(SH.CASE)); } catch (e) {}
  clearCache_();
}

// 「房間」的下拉選單只套用在有資料的列，空白列不會出現一排箭頭
function roomRules_(r) {
  const m = headMap_(r.getRange(1, 1, 1, r.getLastColumn()).getValues()[0]);
  const n = Math.max(r.getLastRow() - 1, 1);
  const dv = function (list, allow) { return SpreadsheetApp.newDataValidation().requireValueInList(list).setAllowInvalid(!!allow).build(); };
  if (m['啟用'] != null) r.getRange(2, m['啟用'] + 1, n, 1).setDataValidation(dv(['是', '否']));
  if (m['密碼模式'] != null) r.getRange(2, m['密碼模式'] + 1, n, 1).setDataValidation(dv(MODES));
  if (m['空間類型'] != null) r.getRange(2, m['空間類型'] + 1, n, 1).setDataValidation(dv(ROOM_TYPES, true));
}

// 只保留資料下方 extra 列空白，畫面比較乾淨
function trimRows_(sh, extra) {
  try {
    const keep = Math.max(sh.getLastRow(), 1) + extra, max = sh.getMaxRows();
    if (max > keep) sh.deleteRows(keep + 1, max - keep);
  } catch (e) {}
}

// 設定分頁：依用途分組排列；空白列與分組標題列不影響讀取
const SET_GROUPS = [
  ['基本', ['網頁網址', '通知信箱']],
  ['通知', ['Email 通知', 'Teams 通知']],
  ['密碼（建議在辦公頁設定）', ['密碼連動', '共用密碼模式', '共用密碼', '共用密碼日期']],
  ['安全與時間', ['服務時間', '休息日期', '錯誤上限', '鎖定分鐘', '冷卻秒數', '等候過久分鐘', '再次提醒分鐘']],
  ['自行排錯', ['自行排錯']],
  ['外觀（建議在辦公頁設定）', ['頁首 Logo', '頁首 Logo（深色）', 'Logo 連結', '頁首文字', '頁尾內容', '深色模式', '背景色', '背景色（深色）']]
];
const SET_GONE = ['備用聯絡方式', '辦公頁金鑰'];
const SET_BASE_DESC = {
  '網頁網址': '部署後的網頁應用程式網址（/exec 結尾），QR code 會用這個網址',
  '通知信箱': '有人求助時寄信到這裡，多個請用逗號分隔，最多 5 個',
  '密碼連動': '是：所有地點共用一組密碼；否：各自設定（在「房間」分頁）',
  '共用密碼模式': '無密碼／全手動／半自動／全自動',
  '共用密碼': '4 位數字',
  '共用密碼日期': '系統使用，請勿修改',
  '錯誤上限': '密碼連續錯幾次就鎖定，3～20 次',
  '鎖定分鐘': '鎖定多久，1～120 分鐘',
  '冷卻秒數': '處理完後多久才能再次求助，0～600 秒',
  '等候過久分鐘': '求助超過這個時間標示為「等候過久」，5～180 分鐘'
};
function tidySettings_(s) {
  const v = s.getRange(1, 1, s.getLastRow(), Math.max(3, Math.min(s.getLastColumn(), 3))).getDisplayValues();
  const raw = s.getRange(1, 2, s.getLastRow(), 1).getValues();
  const have = {}, order = [];
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][0]).trim();
    if (!k || k.charAt(0) === '▍' || SET_GONE.indexOf(k) >= 0 || have[k]) continue;
    const val = raw[i][0] instanceof Date ? dateStr_(raw[i][0]) : v[i][1];
    have[k] = [k, val, v[i][2]]; order.push(k);
  }
  const rows = [['項目', '值', '說明']], kind = ['head'];
  const placed = {};
  SET_GROUPS.forEach(function (g) {
    const items = g[1].filter(function (k) { return have[k]; });
    if (!items.length) return;
    rows.push(['▍' + g[0], '', '']); kind.push('group');
    items.forEach(function (k) { placed[k] = 1; rows.push(have[k]); kind.push(k); });
  });
  const rest = order.filter(function (k) { return !placed[k]; });
  if (rest.length) { rows.push(['▍其他', '', '']); kind.push('group'); rest.forEach(function (k) { rows.push(have[k]); kind.push(k); }); }
  const desc = Object.assign({}, SET_BASE_DESC, SET_DESC);
  rows.forEach(function (row, i) { if (kind[i] !== 'head' && kind[i] !== 'group' && desc[row[0]]) row[2] = desc[row[0]]; });
  // 先清掉舊的保護，重寫後再加回
  try { s.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) { if (/^系統欄位/.test(p.getDescription())) p.remove(); }); } catch (e) {}
  s.clear(); s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).clearDataValidations();
  try { s.showRows(1, s.getMaxRows()); } catch (e) {}
  if (s.getMaxColumns() > 3) s.deleteColumns(4, s.getMaxColumns() - 3);
  s.getRange(1, 2, Math.max(s.getMaxRows(), rows.length), 1).setNumberFormat('@');
  s.getRange(1, 1, rows.length, 3).setValues(rows);
  styleSheet_(s, { '項目': 170, '值': 320, '說明': 460 }, ['說明'], ['值', '說明']);
  s.getRange(2, 2, rows.length - 1, 1).setHorizontalAlignment('left');
  const dv = function (list) { return SpreadsheetApp.newDataValidation().requireValueInList(list).build(); };
  const lists = { '深色模式': ['自動', '淺色', '深色'], 'Teams 通知': ['開', '關'], '自行排錯': ['開', '關'], 'Email 通知': ['開', '關'], '密碼連動': ['是', '否'], '共用密碼模式': MODES };
  kind.forEach(function (k, i) {
    const row = i + 1;
    if (k === 'group') {
      s.getRange(row, 1, 1, 3).setBackground('#ffffff').setFontWeight('bold').setFontColor('#c8102e').setFontSize(10)
        .setBorder(true, null, true, null, null, null, '#111111', SpreadsheetApp.BorderStyle.SOLID);
      s.setRowHeight(row, 30);
    } else if (lists[k]) s.getRange(row, 2).setDataValidation(dv(lists[k]));
    if (k === '共用密碼日期') {
      try { s.getRange(row, 2).protect().setDescription('系統欄位：共用密碼日期').setWarningOnly(true); s.hideRows(row); } catch (e) {}
    }
  });
  trimRows_(s, 10);
}

// 統一樣式：表頭墨黑粗體＋下框線，內文細灰線；muted 欄位灰字，wrap 欄位自動換行
function styleSheet_(sh, widths, muted, wrap) {
  const lastCol = Math.max(sh.getLastColumn(), 1), lastRow = Math.max(sh.getLastRow(), 1);
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const all = sh.getRange(1, 1, lastRow, lastCol);
  all.setFontFamily('Noto Sans TC').setFontSize(11).setFontColor('#111111').setVerticalAlignment('middle').setBackground(null)
    .setBorder(false, false, false, false, false, false);
  if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, lastCol).setBorder(null, null, true, null, null, true, '#d6d6d0', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1, 1, 1, lastCol).setFontWeight('bold').setFontColor('#111111').setBackground('#f1f1ec')
    .setBorder(null, null, true, null, null, null, '#111111', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 32);
  head.forEach(function (h, i) {
    const k = headKey_(h);
    if (widths[k]) sh.setColumnWidth(i + 1, widths[k]);
    if (lastRow > 1 && muted.indexOf(k) >= 0) sh.getRange(2, i + 1, lastRow - 1, 1).setFontColor('#8a8a85');
    if (lastRow > 1) sh.getRange(2, i + 1, lastRow - 1, 1).setWrap(wrap.indexOf(k) >= 0);
  });
  // 刪除表格右側多餘的空白欄，畫面比較乾淨
  const extra = sh.getMaxColumns() - lastCol;
  if (extra > 0) sh.deleteColumns(lastCol + 1, extra);
}

function protectCols_(sh, m, names, lastRow) {
  try {
    const have = sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).map(function (p) { return p.getDescription(); });
    names.forEach(function (n) {
      if (m[n] == null || have.indexOf('系統欄位：' + n) >= 0) return;
      sh.getRange(1, m[n] + 1, sh.getMaxRows(), 1).protect().setDescription('系統欄位：' + n).setWarningOnly(true);
    });
  } catch (e) {}
}

/* ===================== 網頁入口 ===================== */

// 網頁內容放在同一個專案的 room.html（手機求助頁）與 office.html（辦公頁）
function pageHtml_(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }

function doGet(e) {
  const p = (e && e.parameter) || {};
  let html, title;
  try { migrate_(); } catch (err) {}
  try { migrateLog_(); } catch (err) {}
  if (p.view === 'office') {
    html = pageHtml_('office').replace('__BRAND__', function () { return jsonSafe_(brand_()); });
    title = '舉手・辦公端';
  } else {
    const room = findRoom_(p.r);
    if (!room) return msgPage_('找不到這個地點，請重新掃描 QR&nbsp;code，或直接聯絡工作人員。<br><small>Location not found. Please scan again or contact the staff.</small>');
    if (!room.enabled) return msgPage_('「' + escHtml_(room.name) + '」目前暫停使用，請洽工作人員。<br><small>This location is temporarily unavailable. Please contact the staff.</small>');
    sweep_(room.code, true);
    const info = { name: room.name };
    try { info.v = roomView_(room.code, ''); } catch (err) {} // 第一個畫面直接帶在網頁裡，少等一次連線
    try { info.nameEn = info.v && info.v.en ? info.v.en.name : en_(room.name); } catch (err) {}
    const b = brand_();
    try { b.en = brandEn_(b); } catch (err) {}
    // 只留這個地點用到的待機插圖，手機少下載約四成
    const sc = typeDef_(room.type).scene;
    html = pageHtml_('room').replace(/<template id="sc-(idle-[a-z]+)">[\s\S]*?<\/template>\n?/g, function (all, id) { return id === sc ? all : ''; }).replace('__ROOM__', JSON.stringify(room.code)).replace('__INFO__', function () { return jsonSafe_(info); }).replace('__BRAND__', function () { return jsonSafe_(b); });
    title = room.name + '・舉手';
  }
  return HtmlService.createHtmlOutput(html).setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function jsonSafe_(o) { return JSON.stringify(o).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029'); }

function escHtml_(t) { return String(t).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
// 頁尾內容（聯絡方式）；讀不到設定時就不顯示
function msgFoot_() {
  let f = '';
  try { f = brand_().foot; } catch (e) {}
  return f ? '<aside><b>聯絡工作人員</b>' + f.split('\n').filter(function (x) { return x.trim(); }).map(function (x) { return '<p>' + escHtml_(x) + '</p>'; }).join('') + '</aside>' : '';
}
function msgPage_(t) {
  return HtmlService.createHtmlOutput('<style>body{margin:0;background:linear-gradient(#dde8ef,#f5f9fb 340px) no-repeat #f5f9fb;color:#163f4e;font:500 21px/1.6 "Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif}div{box-sizing:border-box;max-width:480px;min-height:90vh;margin:auto;padding:32px 28px;display:flex;flex-direction:column;justify-content:center}svg{width:150px;margin:0 0 20px -8px}section{word-break:keep-all;overflow-wrap:anywhere}small{display:block;margin-top:12px;font-size:16px;color:#4b6773}aside{margin-top:28px;padding:16px 18px;border:1px solid #dce6eb;border-radius:18px;background:#fff;font-size:17px;overflow-wrap:anywhere}aside b{display:block;font-size:19px}aside p{margin:2px 0 0}</style><div><svg viewBox="0 0 160 132" aria-hidden="true"><circle cx="80" cy="66" r="58" fill="#c3e3f1"/><path d="M42 60 80 18l38 42" fill="none" stroke="#1f5265" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/><circle cx="80" cy="17" r="6" fill="#2f9fc9"/><rect x="20" y="56" width="120" height="52" rx="12" fill="#153c4a"/><rect x="20" y="56" width="120" height="46" rx="12" fill="#1f5265"/><rect x="28" y="63" width="104" height="32" rx="7" fill="#fff"/><rect x="66" y="70" width="8" height="18" rx="3" fill="#e0405f"/><rect x="86" y="70" width="8" height="18" rx="3" fill="#e0405f"/></svg><section>' + t + '</section>' + msgFoot_() + '</div>')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* ===================== 現場頁 API ===================== */

function apiRoom(code, token, dev) { sweep_(code); return roomView_(code, token, dev); }

/* ===================== 沒人接手再提醒、隔天自動結案 ===================== */
// 不需要另外的服務：房間頁和辦公頁每次查詢狀態時順便檢查。
// 想在兩邊都沒開的時候也能提醒，可在 Apps Script「觸發條件」加一個每 5 分鐘執行 checkWaiting 的時間觸發器（免費）
const LATE = '逾時未結案';
function checkWaiting() {
  try {
    const c = CacheService.getScriptCache();
    if (c.get('sweepat')) return; // 20 秒內只做一次
    c.put('sweepat', '1', 20);
    sweepAll_();
  } catch (e) {}
}
function sweepAll_() {
  const all = getRooms_();
  propPrefetch_(all.map(function (r) { return 'S_' + r.code; }));
  all.forEach(function (r) { sweep_(r.code); });
}
// 該做什麼：close＝隔天自動結案（換日且已超過 6 小時，避免半夜求助馬上被結掉）；remind＝再提醒一次（每隔「再次提醒分鐘」一次，直到有人接手；不在服務時間不提醒）
function sweepNeed_(st) {
  if (st.status !== '求助中' || !st.start) return '';
  const now = Date.now();
  if (now - st.start >= 6 * 36e5 && fastTime_(new Date(st.start)).slice(0, 10) !== fastTime_(new Date(now)).slice(0, 10)) return 'close';
  const mins = getSec_()['再次提醒分鐘'];
  const last = Math.max(st.start, st.free || 0, st.rem || 0); // 上一次通知的時間；少算 15 秒，每 5 分鐘的定時檢查才不會剛好差一點
  return mins > 0 && !st.go && now - last >= mins * 60000 - 15000 && hours_().open ? 'remind' : '';
}
function sweep_(code, closeOnly) {
  try {
    const n0 = sweepNeed_(getState_(code));
    if (!n0 || (closeOnly && n0 !== 'close')) return;
    let again = null;
    withLock_(function () { // 鎖內重讀一次，很多人同時查詢也只會提醒一次
      delete _pc['S_' + code];
      const st = getState_(code), need = sweepNeed_(st), room = findRoom_(code);
      if (!need || !room) return;
      if (need === 'close') {
        const id = st.id, start = st.start, cat = st.cat;
        st.status = '待機'; st.end = 0; st.endBy = LATE; st.go = 0; st.goBy = ''; st.goId = '';
        putState_(code, st);
        try { caseEnd_(id, start, 0, LATE, '（系統自動）'); } catch (e) {}
        log_(room.name, LATE, cat, '', fastTime_(new Date(start)) + ' 的求助沒有按「已處理」，隔天自動結案');
        return;
      }
      st.rem = Date.now();
      putState_(code, st);
      again = { name: room.name, cat: st.cat, min: Math.max(1, Math.round((Date.now() - st.start) / 60000)) };
    });
    if (again) { notifyTeams_(again.name, again.cat, again.min); notify_(again.name, again.cat, again.min); }
  } catch (e) {}
}

function apiVerify(code, pw) {
  return withLock_(function () {
    const room = findRoom_(code);
    if (!room) return { error: '找不到房間' };
    const cfg = currentPw_(room);
    if (cfg.mode === '無密碼') return { ok: true, token: '' };
    const lk = lockInfo_(code);
    if (lk.until > Date.now()) return { ok: false, lockRemain: secLeft_(lk.until) };
    if (cfg.pw && normPw_(pw) === cfg.pw) {
      saveLock_(code, { fails: 0, until: 0 });
      return { ok: true, token: makeToken_(code, cfg) };
    }
    const sec = getSec_();
    lk.fails = (lk.fails || 0) + 1;
    if (lk.fails >= sec['錯誤上限']) {
      lk.until = Date.now() + sec['鎖定分鐘'] * 60000;
      lk.fails = 0;
      log_(room.name, '鎖定', '', '', '連續錯誤 ' + sec['錯誤上限'] + ' 次，鎖定 ' + sec['鎖定分鐘'] + ' 分鐘');
      saveLock_(code, lk);
      return { ok: false, lockRemain: secLeft_(lk.until) };
    }
    log_(room.name, '密碼錯誤', '', '', '第 ' + lk.fails + ' 次');
    saveLock_(code, lk);
    return { ok: false, left: sec['錯誤上限'] - lk.fails };
  });
}

function apiHelp(code, token, cat, tipSeen, dev) {
  sweep_(code, true);
  let sent = null;
  const v = withLock_(function () {
    const v = roomView_(code, token, dev);
    if (!v.auth || v.status === '求助中' || v.closed || v.cooldownRemain > 0) return v;
    const c = CacheService.getScriptCache(), hk = 'helph_' + code + '_' + fmt_(new Date(), 'yyyyMMddHH'), nh = Number(c.get(hk) || 0);
    if (nh >= 20) {
      if (nh === 20) log_(findRoom_(code).name, '求助略過', '', '', '同一地點一小時內已送出 20 次，暫停受理');
      try { c.put(hk, String(nh + 1), 3700); } catch (e) {}
      v.error = '這個地點這一小時內求助次數太多，請直接聯絡工作人員。';
      v.errorEn = 'Too many requests from here. Please contact the staff.';
      return v;
    }
    try { c.put(hk, String(nh + 1), 3700); } catch (e) {}
    const room = findRoom_(code);
    cat = room.cats.indexOf(cat) >= 0 ? cat : '';
    const st = { status: '求助中', start: Date.now(), cat: cat, end: 0, endBy: '', id: caseId_(), dev: devId_(dev) };
    putState_(code, st);
    sent = { room: room, name: room.name, cat: cat, id: st.id, start: st.start };
    return roomView_(code, token, dev);
  });
  if (sent) { // 鎖外再寫紀錄、寄信，不拖慢其他人
    let n = '';
    try { n = [notifyTeams_(sent.name, sent.cat), notify_(sent.name, sent.cat)].filter(String).join('；'); } catch (e) {} // 通知最急，先發
    try { caseAdd_(sent.id, sent.room, sent.cat, sent.start, !!tipSeen, n); } catch (e) {}
  }
  return v;
}

// 送出後更改問題類型：只有送出求助的那支手機可以改；改超過 5 次就不再另外通知
function apiRecat(code, token, cat, dev) {
  let sent = null;
  const v = withLock_(function () {
    const v = roomView_(code, token, dev);
    if (!v.auth || v.status !== '求助中') return v;
    const st = getState_(code), room = findRoom_(code);
    if (!st.dev || st.dev !== String(dev || '') || room.cats.indexOf(cat) < 0 || st.cat === cat) return v;
    const was = st.cat;
    st.cat = cat; st.rc = (st.rc || 0) + 1;
    putState_(code, st);
    sent = { id: st.id, name: room.name, cat: cat, was: was, n: st.rc };
    return roomView_(code, token, dev);
  });
  if (sent) {
    if (sent.n <= 5) { try { notifyTeams_(sent.name, sent.cat, 0, sent.was); notify_(sent.name, sent.cat, 0, sent.was); } catch (e) {} }
    try { withLock_(function () { caseCat_(sent.id, sent.cat); }); } catch (e) {}
  }
  return v;
}

function apiSolved(code, token, cat) {
  const v = roomView_(code, token);
  if (!v.auth || v.status === '求助中') return v;
  const room = findRoom_(code);
  const c = CacheService.getScriptCache();
  if (c.get('solved_' + code)) return v; // 20 秒內重複按，只記一次
  const hk = 'solvedh_' + code + '_' + fmt_(new Date(), 'yyyyMMddHH'), nh = Number(c.get(hk) || 0);
  if (nh >= 30) return v; // 每個地點每小時最多記 30 筆，避免被惡意灌資料
  try { c.put('solved_' + code, '1', 20); c.put(hk, String(nh + 1), 3700); } catch (e) {}
  const now = Date.now();
  const id = withLock_(caseId_); // 編號要在鎖內取，兩人同時按才不會重複
  sheetOf_(SH.CASE, CASE_HEAD).appendRow([id, fmt_(new Date(now), 'yyyy-MM'), cell_(room.name), room.type || '', room.cats.indexOf(cat) >= 0 ? cell_(cat) : '',
    fmt_(new Date(now), 'yyyy-MM-dd HH:mm:ss'), '', '', '', '自行排除', '', '', '是', '', '']);
  return v;
}

function apiCancel(code, token, dev) {
  let goNote = null;
  const r = withLock_(function () {
    const v = roomView_(code, token, dev);
    if (!v.auth || v.status !== '求助中') return v;
    const st = getState_(code);
    if (st.go) goNote = { by: st.goBy, name: findRoom_(code).name, cat: st.cat };
    endHelp_(code, '使用者取消', '（使用者）');
    return roomView_(code, token, dev);
  });
  if (goNote) goTeams_('使用者已取消求助（' + goNote.by + ' 可以不用前往）', goNote.name, goNote.cat, false);
  return r;
}

function devId_(dev) { return String(dev || '').replace(/[^\w-]/g, '').slice(0, 24); }
// dev：這支手機的代號。自己送出的求助還沒結束時，就算換了門口密碼也不用再輸入一次
function roomView_(code, token, dev) {
  const room = findRoom_(code);
  if (!room) return { error: '找不到房間', errorEn: 'Location not found.' };
  if (!room.enabled) return { error: '此地點目前暫停使用', errorEn: 'This location is temporarily unavailable.' };
  const s = getSettings_().o;
  const cfg = currentPw_(room);
  const v = {
    room: { name: room.name, welcome: room.welcome, cats: room.cats, scene: typeDef_(room.type).scene }
  };
  const st = getState_(code), own = !!(st.dev && st.dev === devId_(dev));
  if (cfg.mode !== '無密碼' && !(own && st.status === '求助中') && !(token && token === makeToken_(code, cfg))) {
    const lk = lockInfo_(code);
    v.auth = false;
    if (own && st.end && Date.now() - st.end < 6e5) v.over = st.endBy; // 剛結束的是自己的求助：密碼畫面上說一聲
    v.lockRemain = lk.until > Date.now() ? secLeft_(lk.until) : 0;
    try { v.en = roomEn_(room, null); } catch (e) {}
    v.closed = closedInfo_();
    return v;
  }
  const sec = getSec_();
  v.auth = true;
  v.status = st.status; v.start = st.start; v.cat = st.cat; v.end = st.end; v.endBy = st.endBy;
  v.now = Date.now();
  if (st.status === '求助中') { v.eta = etaFor_(room.name); v.going = !!st.go; v.dev = !st.dev ? '' : own || cfg.mode === '無密碼' ? st.dev : '-'; } // 別支手機的代號不送出去
  v.closed = closedInfo_();
  if (selfOn_(s)) {
    v.tips = {};
    room.cats.concat(['']).forEach(function (c) { const t = tipFor_(room, c); if (t) v.tips[c] = t; });
  }
  v.cooldownRemain = (st.status !== '求助中' && st.end) ? Math.max(0, Math.ceil((st.end + sec['冷卻秒數'] * 1000 - Date.now()) / 1000)) : 0;
  try { v.en = roomEn_(room, v.tips); } catch (e) {} // 英文版用
  return v;
}

// ── 服務時間 ──
// 設定寫法：「週一至週五 08:00-17:00」或「週一、週三 09:00-12:00」；留白、看不懂時一律當成不限時間，求助不會被擋掉
const DAYC = '日一二三四五六';
function parseHours_(t) {
  t = String(t == null ? '' : t).trim();
  const m = t.match(/(\d{1,2})[:：](\d{2})\s*[-–—~～至到]\s*(\d{1,2})[:：](\d{2})/);
  if (!m) return null;
  const a = Number(m[1]) * 60 + Number(m[2]), b = Number(m[3]) * 60 + Number(m[4]);
  if (Number(m[2]) > 59 || Number(m[4]) > 59 || b > 1440 || a >= b) return null;
  const days = [false, false, false, false, false, false, false];
  const head = t.slice(0, m.index).replace(/星期|禮拜|[週周]/g, '').replace(/天/g, '日')
    .replace(/([日一二三四五六])\s*[-–—~～至到]\s*([日一二三四五六])/g, function (x, p, q) {
      let i = DAYC.indexOf(p), o = '';
      for (let n = 0; n < 7; n++) { o += DAYC.charAt(i); if (DAYC.charAt(i) === q) break; i = (i + 1) % 7; }
      return o;
    });
  for (let i = 0; i < head.length; i++) { const d = DAYC.indexOf(head.charAt(i)); if (d >= 0) days[d] = true; }
  if (days.indexOf(true) < 0) { if (head.trim()) return null; for (let i = 0; i < 7; i++) days[i] = true; }
  return { days: days, from: a, to: b };
}
function hm_(n) { return ('0' + Math.floor(n / 60)).slice(-2) + ':' + ('0' + n % 60).slice(-2); }
function hoursStr_(h) { // 存進設定的統一寫法
  if (!h) return '';
  return [1, 2, 3, 4, 5, 6, 0].filter(function (d) { return h.days[d]; }).map(function (d) { return '週' + DAYC.charAt(d); }).join('、') + ' ' + hm_(h.from) + '-' + hm_(h.to);
}
// 休息日期：「2027-01-01、2027-02-05~2027-02-10」→ [[開始, 結束], …]；看不懂的部分略過
function parseOff_(t) {
  const out = [], re = /(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})(?:\s*[~～至到]\s*(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2}))?/g;
  const ymd = function (y, m, d) { const s = y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2), x = new Date(s + 'T00:00:00Z'); return isNaN(x.getTime()) || x.toISOString().slice(0, 10) !== s ? '' : s; };
  let m;
  while ((m = re.exec(String(t == null ? '' : t)))) { const a = ymd(m[1], m[2], m[3]), b = m[4] ? ymd(m[4], m[5], m[6]) : a; if (a && b && a <= b) out.push([a, b]); }
  return out.sort(function (x, y) { return x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : 0; });
}
function offStr_(L) { return L.map(function (x) { return x[0] === x[1] ? x[0] : x[0] + '~' + x[1]; }).join('、'); }
function isOff_(L, s) { return L.some(function (x) { return s >= x[0] && s <= x[1]; }); }
function hours_() {
  const h = parseHours_(getSettings_().o['服務時間']);
  if (!h) return { open: true };
  const d = new Date(Date.now() + 288e5), day = d.getUTCDay(), m = d.getUTCHours() * 60 + d.getUTCMinutes();
  const L = parseOff_(getSettings_().o['休息日期']), off = isOff_(L, d.toISOString().slice(0, 10));
  return { open: !off && h.days[day] && m >= h.from && m < h.to, h: h, day: day, m: m, L: L, off: off, t: d.getTime() };
}
// 不在服務時間：回傳手機頁要顯示的服務時間和下一次開始的時間；服務時間內回傳 null
function closedInfo_() {
  const x = hours_();
  if (x.open) return null;
  const E = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], h = x.h, run = [];
  [1, 2, 3, 4, 5, 6, 0].forEach(function (d, i) { if (!h.days[d]) return; const l = run[run.length - 1]; if (l && l.i === i - 1) { l.b = d; l.i = i; l.n++; } else run.push({ a: d, b: d, i: i, n: 1 }); });
  const zh = [], en = [];
  run.forEach(function (r) {
    const one = r.n === 1, two = r.n === 2;
    zh.push('週' + DAYC.charAt(r.a) + (one ? '' : (two ? '、' : '至') + '週' + DAYC.charAt(r.b)));
    en.push(E[r.a] + (one ? '' : (two ? ', ' : '–') + E[r.b]));
  });
  let k = 0;
  const at = function (n) { return new Date(x.t + n * 864e5).toISOString().slice(0, 10); };
  while (k < 90 && !(h.days[(x.day + k) % 7] && (k > 0 || x.m < h.from) && !isOff_(x.L, at(k)))) k++;
  const nd = (x.day + k) % 7, t = hm_(h.from), all = run.length === 1 && run[0].n === 7, md = Number(at(k).slice(5, 7)) + '/' + Number(at(k).slice(8, 10));
  return {
    zh: (all ? '每天' : zh.join('、')) + ' ' + t + '–' + hm_(h.to), en: (all ? 'Daily' : en.join(', ')) + ' ' + t + '–' + hm_(h.to),
    off: x.off,
    nextZh: k >= 90 ? '' : (k === 0 ? '今天' : k === 1 ? '明天' : md + '（' + DAYC.charAt(nd) + '）') + ' ' + t,
    nextEn: k >= 90 ? '' : (k === 0 ? 'Today' : k === 1 ? 'Tomorrow' : E[nd] + ' ' + md) + ' ' + t
  };
}

// 預估抵達時間：取「求助紀錄」分頁最近 30 次「已處理」的等待分鐘，給出中間一半的範圍（快取 10 分鐘）
function etaFor_(name) {
  const cache = CacheService.getScriptCache();
  let m = null;
  try { m = JSON.parse(cache.get('eta_v1') || 'null'); } catch (e) {}
  if (!m) {
    m = {};
    try {
      const sh = book_().getSheetByName(SH.CASE);
      const n = sh ? Math.min(sh.getLastRow() - 1, 600) : 0;
      if (n > 0) {
        const by = {};
        sh.getRange(sh.getLastRow() - n + 1, 1, n, 10).getValues().forEach(function (r) {
          const w = Number(r[7]);
          if (r[9] !== '已處理' || r[7] === '' || !isFinite(w)) return;
          (by[r[2]] = by[r[2]] || []).push(w);
          (by['*'] = by['*'] || []).push(w);
        });
        Object.keys(by).forEach(function (k) {
          const a = by[k].slice(-30).sort(function (x, y) { return x - y; });
          if (a.length < 3) return;
          const q = function (p) { return a[Math.round(p * (a.length - 1))]; };
          const lo = Math.max(1, Math.round(q(0.25))), hi = Math.max(lo, Math.round(q(0.75)));
          m[k] = [lo, hi];
        });
      }
    } catch (e) {}
    try { cache.put('eta_v1', JSON.stringify(m), 600); } catch (e) {}
  }
  return m[name] || m['*'] || null;
}

function endHelp_(code, by, who) {
  const st = getState_(code);
  if (st.status !== '求助中') return;
  const end = Date.now();
  st.status = '待機'; st.end = end; st.endBy = by; st.go = 0; st.goBy = ''; st.goId = '';
  putState_(code, st);
  try { caseEnd_(st.id, st.start, end, by === '使用者取消' ? '使用者取消' : '已處理', who || ''); } catch (e) {}
}

/* ===================== 辦公頁 API ===================== */

function apiOffice(key) { checkKey_(key); sweepAll_(); return officeData_(); }

// start：畫面上那一件的開始時間。畫面太久沒更新時，避免按到後來才送出的另一件
const STALE = '這件已經結束，現在是新的求助。沒有幫你按掉，請看最新狀況';
function sameCase_(st, start) { return !start || Number(start) === Number(st.start); }
function apiResolve(key, code, start) {
  return withLock_(function () {
    const u = checkKey_(key), st = getState_(code);
    if (st.status === '求助中' && !sameCase_(st, start)) return withErr_(STALE);
    endHelp_(code, '工作人員處理', u.name);
    return officeData_();
  });
}

// 我去處理：房間頁改成「工作人員正在前往」，辦公頁標示誰前往中，Teams 通知其他同事
// take：改由我去。帶著畫面上看到的前往時間；如果剛好又換了人，就不會再搶過來
function apiGo(key, code, start, take) {
  let sent = null;
  const d = withLock_(function () {
    const u = checkKey_(key), st = getState_(code), room = findRoom_(code);
    if (!room || st.status !== '求助中') return withErr_('這個求助已經結束');
    if (!sameCase_(st, start)) return withErr_(STALE);
    if (st.go && st.goId === u.id) return officeData_();
    if (st.go && Number(take) !== Number(st.go)) return withErr_((st.goBy || '其他同事') + ' 已經在前往');
    const from = st.go ? st.goBy || '其他同事' : '';
    st.go1 = from ? st.go1 || st.go : 0; // 換人時，回應時長仍從第一個人接手算
    st.go = Date.now(); st.goBy = u.name || '工作人員'; st.goId = u.id;
    putState_(code, st);
    sent = { id: st.id, start: st.start, t: st.go1 || st.go, name: room.name, by: st.goBy, cat: st.cat, from: from };
    return officeData_();
  });
  if (sent) {
    goTeams_(sent.by + (sent.from ? ' 改由自己前往（原本是 ' + sent.from + '）' : ' 已前往'), sent.name, sent.cat, false);
    try { withLock_(function () { goLog_(code, sent); if (sent.from) caseNote_(sent.id, '改由 ' + sent.by + ' 前往（原本是 ' + sent.from + '）'); }); } catch (e) {}
  }
  return d;
}
function apiUngo(key, code) {
  let sent = null;
  const d = withLock_(function () {
    const u = checkKey_(key), st = getState_(code), room = findRoom_(code);
    if (!room || st.status !== '求助中' || !st.go) return officeData_();
    if (st.goId !== u.id) return withErr_('只有 ' + (st.goBy || '前往的同事') + ' 本人可以取消前往');
    sent = { id: st.id, start: st.start, name: room.name, by: u.name || st.goBy, cat: st.cat };
    st.go = 0; st.go1 = 0; st.goBy = ''; st.goId = ''; st.free = Date.now(); st.rem = 0; // 重新開始計算「沒人接手」的時間
    putState_(code, st);
    return officeData_();
  });
  if (sent) {
    goTeams_(sent.by + ' 取消前往', sent.name, sent.cat, true);
    try { withLock_(function () { goLog_(code, sent); }); } catch (e) {}
  }
  return d;
}
// 把接手時間寫進紀錄；以目前狀態為準，連續按「我去處理」「取消前往」時也不會寫反
function goLog_(code, sent) {
  delete _pc['S_' + code];
  const st = getState_(code);
  caseGo_(sent.id, sent.start, st.id === sent.id && st.status === '求助中' ? st.go1 || st.go || 0 : sent.t || 0);
}
function goTeams_(what, name, cat, urgent) {
  try {
    if (!teamsOn_(getSettings_().o)) return;
    const c = CacheService.getScriptCache(), hk = 'teamg_' + name + '_' + fmt_(new Date(), 'yyyyMMddHH'), n = Number(c.get(hk) || 0);
    if (n >= 20) return;
    try { c.put(hk, String(n + 1), 3700); } catch (e) {}
    const r = postTeams_(teamsCard_(name, [what + (cat ? '　問題類型：' + cat : '') + '　' + fmt_(new Date(), 'HH:mm'), urgent ? '目前沒有人前往，請其他同事協助。' : /取消求助/.test(what) ? '這個求助已結束。' : '其他同事不用再前往。'], urgent));
    if (!r.ok) log_(name, '通知失敗', cat, '', 'Teams：' + r.msg);
  } catch (e) {}
}

function apiSetLinked(key, linked, keepCode) {
  return withLock_(function () {
    checkAdmin_(key);
    if (linked) {
      const room = findRoom_(keepCode) || getRooms_()[0];
      writeTarget_('shared', targetCfg_(room.code));
      setSetting_('密碼連動', '是');
      chg_('全部', '密碼連動', '否', '是（沿用' + room.name + '的密碼）');
    } else {
      const c = targetCfg_('shared');
      getRooms_().forEach(function (r) { writeTarget_(r.code, c); });
      setSetting_('密碼連動', '否');
      chg_('全部', '密碼連動', '是', '否（各地點先沿用目前密碼）');
    }
    return officeData_();
  });
}

function apiSetMode(key, target, mode) {
  return withLock_(function () {
    checkAdmin_(key);
    if (MODES.indexOf(mode) < 0) return withErr_('模式不正確');
    const c = targetCfg_(target);
    if (!c) return withErr_('找不到設定對象');
    const was = c.mode;
    c.mode = mode; c.date = '';
    if (mode === '全自動') { c.pw = genPw_(); c.date = today_(); }
    else if (mode === '半自動') { c.pw = genPw_(); }
    else if (mode === '全手動' && !/^\d{4}$/.test(c.pw)) { c.pw = genPw_(); }
    writeTarget_(target, c);
    chg_(labelOf_(target), '密碼模式', was, mode);
    return officeData_();
  });
}

function apiSetManual(key, target, pw) {
  return withLock_(function () {
    checkAdmin_(key);
    pw = String(pw || '').trim();
    if (!/^\d{4}$/.test(pw)) return withErr_('請輸入 4 位數字，原密碼未變更');
    const c = targetCfg_(target);
    if (!c || c.mode !== '全手動') return withErr_('只有全手動模式可以自訂密碼');
    c.pw = pw;
    writeTarget_(target, c);
    chg_(labelOf_(target), '密碼', '', '手動設定新密碼');
    return officeData_();
  });
}

function apiGenerate(key, target) {
  return withLock_(function () {
    checkAdmin_(key);
    const c = targetCfg_(target);
    if (!c || c.mode === '無密碼') return withErr_('無密碼模式不需要產生密碼');
    c.pw = genPw_();
    if (c.mode === '全自動') c.date = today_();
    writeTarget_(target, c);
    chg_(labelOf_(target), '密碼', '', '重新產生（' + c.mode + '）');
    return officeData_();
  });
}

function apiSetSec(key, obj) {
  return withLock_(function () {
    checkAdmin_(key);
    const err = setSec_(obj);
    return err ? withErr_(err) : officeData_();
  });
}
// 沒送來的項目維持原值；欄位清空視為沒填，不當成 0
function secVal_(obj, k, old) { const v = obj ? obj[k] : null; return v == null ? old[k] : String(v).trim() === '' ? NaN : Number(v); }
function setSec_(obj, base) {
  {
    const old = getSec_();
    if (base) {
      const s = getSettings_().o, names = { '服務時間': '服務時間', '休息日期': '休息日期' }, td = today_();
      const now = Object.assign({}, old, { '服務時間': hoursStr_(parseHours_(s['服務時間'])), '休息日期': offStr_(parseOff_(s['休息日期']).filter(function (x) { return x[1] >= td; })) });
      Object.keys(SEC_DEF).forEach(function (k) { names[k] = k; });
      clash_('全部', base, now, names);
    }
    const errs = [];
    Object.keys(SEC_DEF).forEach(function (k) {
      const n = secVal_(obj, k, old);
      const a = SEC_RANGE[k][0], b = SEC_RANGE[k][1];
      if (!Number.isInteger(n) || n < a || n > b) errs.push(k + '請填 ' + a + '～' + b);
    });
    let hr = null; // 服務時間：沒送來就不動；空白＝不限時間
    if (obj && obj['服務時間'] != null) {
      const raw = String(obj['服務時間']).trim();
      hr = raw ? parseHours_(raw) : false;
      if (raw && !hr) errs.push('服務時間請至少選一天，結束時間要晚於開始時間');
    }
    let of = null; // 休息日期：沒送來就不動
    if (obj && obj['休息日期'] != null) {
      const raw = String(obj['休息日期']).trim();
      of = parseOff_(raw);
      if (of.length !== raw.split(/[、,，\s]+/).filter(String).length) errs.push('休息日期的結束日不能早於開始日');
      if (of.length > 60) errs.push('休息日期最多 60 筆');
    }
    if (errs.length) return errs.join('；') + '。設定未儲存。';
    const vals = {};
    if (of) {
      const was = offStr_(parseOff_(getSettings_().o['休息日期'])), now = offStr_(of);
      if (was !== now) { vals['休息日期'] = now; chg_('全部', '休息日期', was || '沒有', now || '沒有'); }
    }
    Object.keys(SEC_DEF).forEach(function (k) {
      const n = secVal_(obj, k, old);
      if (n !== old[k]) { vals[k] = String(n); chg_('全部', k, old[k], n); }
    });
    if (hr != null) {
      const was = hoursStr_(parseHours_(getSettings_().o['服務時間'])), now = hoursStr_(hr);
      if (was !== now) { vals['服務時間'] = now; chg_('全部', '服務時間', was || '不限時間', now || '不限時間'); }
    }
    setSettings_(vals);
    return '';
  }
}

function baseUrl_() {
  let url = String(getSettings_().o['網頁網址'] || '').trim();
  if (!url) { try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {} }
  return url.split('?')[0];
}

function apiShare(key) {
  checkKey_(key);
  const url = baseUrl_();
  return {
    base: url,
    rooms: getRooms_().filter(function (r) { return r.enabled; }).map(function (r) {
      return { name: r.name, place: r.place, url: url ? url + '?r=' + r.code : '' };
    })
  };
}

function apiSetSelf(key, on) {
  return withLock_(function () {
    checkAdmin_(key);
    ensureTips_();
    const was = selfOn_(getSettings_().o);
    if (was !== !!on) {
      setSetting_('自行排錯', on ? '開' : '關');
      chg_('全部', '自行排錯', on ? '關' : '開', on ? '開' : '關');
    }
    return officeData_();
  });
}

function apiSetMail(key, on) {
  return withLock_(function () {
    checkAdmin_(key);
    const was = mailOn_(getSettings_().o);
    if (was !== !!on) {
      setSetting_('Email 通知', on ? '開' : '關');
      chg_('全部', 'Email 通知', on ? '關' : '開', on ? '開' : '關');
    }
    return officeData_();
  });
}

function apiResetSec(key) {
  return apiSetSec(key, SEC_DEF);
}

function officeData_() {
  const s = getSettings_().o;
  const linked = isLinked_(s);
  const all = getRooms_(), active = all.filter(function (r) { return r.enabled; });
  propPrefetch_(all.map(function (r) { return 'S_' + r.code; }).concat(['TEAMS_URL', 'MIG']));
  // 在試算表被停用、但還在求助中的地點也要列出，不然沒有人能結案
  const rooms = all.filter(function (r) { return r.enabled || getState_(r.code).status === '求助中'; }).map(function (r) {
    const st = getState_(r.code);
    return { code: r.code, name: r.name, place: r.place, status: st.status, start: st.start, cat: st.cat, go: st.status === '求助中' ? st.go || 0 : 0, goBy: st.status === '求助中' ? st.goBy || '' : '', mine: !!(st.status === '求助中' && st.go && _user && st.goId === _user.id) };
  });
  const tlist = linked ? ['shared'] : active.map(function (r) { return r.code; });
  const targets = tlist.map(function (t) {
    ensureAuto_(t);
    const c = targetCfg_(t);
    return { target: t, label: labelOf_(t), mode: c.mode, pw: c.mode === '無密碼' ? '' : c.pw };
  });
  const me = _user || { name: '', role: '管理者' };
  const cl = closedInfo_();
  if (me.role !== '管理者') return { now: Date.now(), me: me, sec: getSec_(), closed: cl ? cl.nextZh || '未定' : '', rooms: rooms, roomList: active.map(function (r) { return { code: r.code, name: r.name }; }) };
  return {
    now: Date.now(), me: me, linked: linked, rooms: rooms, targets: targets, closed: cl ? cl.nextZh || '未定' : '',
    sec: Object.assign(getSec_(), { '服務時間': hoursStr_(parseHours_(s['服務時間'])), '休息日期': offStr_(parseOff_(s['休息日期'])) }),
    mail: { on: mailOn_(s), to: String(s['通知信箱'] || '').trim() },
    teams: teamsView_(),
    self: { on: selfOn_(s), count: (getSettings_().tips || []).filter(function (t) { return t.room !== '全部'; }).length },
    roomList: active.map(function (r) { return { code: r.code, name: r.name }; })
  };
}

function withErr_(msg) { const d = officeData_(); d.error = msg; return d; }

/* ===================== 密碼與驗證 ===================== */

function isLinked_(s) { return String(s['密碼連動'] || '是').trim() !== '否'; }

function currentPw_(room) {
  const t = isLinked_(getSettings_().o) ? 'shared' : room.code;
  ensureAuto_(t);
  return targetCfg_(t);
}

function targetCfg_(t) {
  if (t === 'shared') {
    const s = getSettings_().o;
    return { mode: MODES.indexOf(s['共用密碼模式']) >= 0 ? s['共用密碼模式'] : '全手動', pw: normPw_(s['共用密碼']), date: dateStr_(s['共用密碼日期']) };
  }
  const r = findRoom_(t);
  return r ? { mode: r.mode, pw: r.pw, date: r.pwDate } : null;
}

function writeTarget_(t, c) {
  if (t === 'shared') {
    setSettings_({ '共用密碼模式': c.mode, '共用密碼': c.pw, '共用密碼日期': c.date || '' });
    return;
  }
  const r = findRoom_(t);
  if (!r) return;
  const sh = book_().getSheetByName(SH.ROOM);
  const m = headMap_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  sh.getRange(r.row, m['密碼模式'] + 1).setValue(c.mode);
  sh.getRange(r.row, m['密碼'] + 1).setNumberFormat('@').setValue(c.pw);
  sh.getRange(r.row, m['密碼日期'] + 1).setNumberFormat('@').setValue(c.date || '');
  clearCache_();
}

function ensureAuto_(t) {
  const c0 = targetCfg_(t);
  if (!(c0 && c0.mode === '全自動' && c0.date !== today_())) return;
  withLock_(function () {
    clearCache_(); // 取得鎖後重讀，避免兩人同時換密碼
    const c = targetCfg_(t);
    if (c && c.mode === '全自動' && c.date !== today_()) {
      c.pw = genPw_(); c.date = today_();
      writeTarget_(t, c);
      chg_(labelOf_(t), '密碼', '', '全自動每日更新', '系統自動', '');
    }
  });
}

function labelOf_(t) {
  if (t === 'shared') return '全部';
  const r = findRoom_(t);
  return r ? r.name : t;
}

// 簽章用的金鑰：只存在指令碼屬性；萬一沒有（沒跑過 setup），第一次用到時自動產生
function secret_() {
  let k = propGet_('SECRET');
  if (k) return k;
  withLock_(function () {
    const p = PropertiesService.getScriptProperties();
    k = p.getProperty('SECRET');
    if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRET', k); }
    delete _pc.SECRET;
    try { CacheService.getScriptCache().remove('p_SECRET'); } catch (e) {}
  });
  return k;
}
function makeToken_(code, cfg) {
  const raw = code + '|' + cfg.mode + '|' + cfg.pw + '|' + today_();
  const sig = Utilities.computeHmacSha256Signature(raw, secret_());
  return Utilities.base64EncodeWebSafe(sig);
}

function lockInfo_(code) {
  try { return JSON.parse(propGet_('L_' + code) || '{}'); }
  catch (e) { return {}; }
}
function saveLock_(code, o) { propSet_('L_' + code, JSON.stringify(o)); }
function secLeft_(until) { return Math.max(1, Math.ceil((until - Date.now()) / 1000)); }

function genPw_() {
  while (true) {
    const p = String(randInt_(10000)).padStart(4, '0');
    if (!weakPw_(p)) return p;
  }
}
function weakPw_(p) {
  if (/^(\d)\1{3}$/.test(p)) return true;
  const d = p.split('').map(Number);
  let up = true, down = true;
  for (let i = 1; i < 4; i++) {
    if (d[i] !== d[i - 1] + 1) up = false;
    if (d[i] !== d[i - 1] - 1) down = false;
  }
  return up || down;
}

function getSec_() {
  const s = getSettings_().o;
  const o = {};
  Object.keys(SEC_DEF).forEach(function (k) {
    let n = Number(s[k]);
    if (!Number.isFinite(n) || n < SEC_RANGE[k][0] || n > SEC_RANGE[k][1]) n = SEC_DEF[k];
    o[k] = n;
  });
  return o;
}


/* ===================== 帳號與登入（辦公頁） ===================== */
// 密碼只存「加鹽雜湊」在指令碼屬性（U_帳號），試算表上看不到；登入後發一組 30 天有效的登入憑證（T_憑證）
const USER_HEAD = ['帳號', '名稱', '權限', '啟用', '最後登入', '建立時間'];
const ROLES = ['管理者', '值班人員'];
const SESSION_DAYS = 30;
let _user = null; // 這次呼叫是誰（給紀錄用）

function users_() {
  const c = CacheService.getScriptCache();
  try { const hit = c.get('usr_v1'); if (hit) return JSON.parse(hit); } catch (e) {}
  const ver = cfgVer_(), list = readUsers_();
  cfgPut_('usr_v1', list, ver);
  return list;
}
function readUsers_() {
  const sh = book_().getSheetByName(SH.USER);
  if (!sh || sh.getLastRow() < 2) return [];
  const m = headMap_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().map(function (r, i) {
    return {
      row: i + 2, id: String(r[m['帳號']] || '').trim().toLowerCase(), name: String(r[m['名稱']] || '').trim(),
      role: ROLES.indexOf(String(r[m['權限']]).trim()) >= 0 ? String(r[m['權限']]).trim() : '值班人員',
      enabled: String(r[m['啟用']] || '是').trim() !== '否'
    };
  }).filter(function (u) { return u.id; });
}
function findUser_(id) { id = String(id || '').trim().toLowerCase(); return users_().filter(function (u) { return u.id === id; })[0] || null; }
function pwHash_(pw, salt, old) {
  const key = salt + secret_();
  if (!old) return Utilities.base64Encode(Utilities.computeHmacSha256Signature(String(pw) + salt, key));
  let h = String(pw); // 第 24 版的舊格式（較慢），只用來驗證既有帳號
  for (let i = 0; i < 200; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + salt, key));
  return h;
}
function pwOk_(rec, pw) { return !!rec && sameStr_(pwHash_(pw, rec.s, rec.a !== 2), rec.h); }
function setUserPw_(id, pw) {
  const old = JSON.parse(propGet_('U_' + id) || 'null');
  const salt = rand_(16);
  propSet_('U_' + id, JSON.stringify({ s: salt, h: pwHash_(pw, salt), a: 2, v: (old && old.v || 0) + 1 })); // v 增加 = 舊的登入全部失效
}
function sameStr_(a, b) { a = String(a); b = String(b); let d = a.length ^ b.length; for (let i = 0; i < Math.min(a.length, b.length); i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; }

function apiLogin(id, pw) {
  id = String(id || '').trim().toLowerCase().slice(0, 40);
  pw = String(pw == null ? '' : pw);
  if (!users_().length) return { error: '還沒有任何帳號。請到試算表選單「舉手 → 新增帳號」建立第一個管理者帳號。' };
  const c = CacheService.getScriptCache(), ik = id.replace(/[^a-z0-9._-]/g, '_'), fk = 'lf_' + ik;
  const gk = 'lfg_' + fmt_(new Date(), 'yyyyMMddHH');
  if (Number(c.get(gk) || 0) >= 200) return { error: '登入失敗次數異常，系統暫停登入，請稍後再試。' };
  // 鎖定：連錯 5 次鎖 15 分鐘；同一天再被鎖，時間加倍（30、60…最長 24 小時）
  const lock = JSON.parse(propGet_('LK_' + ik) || 'null');
  if (lock && lock.until > Date.now()) return { error: '錯誤次數太多，請 ' + Math.ceil((lock.until - Date.now()) / 60000) + ' 分鐘後再試。' };
  const fails = Number(c.get(fk) || 0);
  const u = findUser_(id), rec = u && JSON.parse(propGet_('U_' + u.id) || 'null');
  try { c.put(fk, String(fails + 1), 900); } catch (e) {} // 先計次再驗證，同時送出大量猜測也會被算到
  const good = rec ? pwOk_(rec, pw) : (pwHash_(pw, 'x'), false); // 帳號不存在也做一次計算，回應時間一樣，猜不出帳號是否存在
  if (!u || !good || !u.enabled) {
    let note = '', mins = 0;
    if (fails + 1 >= 5) {
      const n = lock && lock.day === today_() ? lock.n + 1 : 1;
      mins = Math.min(15 * Math.pow(2, n - 1), 1440);
      propSet_('LK_' + ik, JSON.stringify({ until: Date.now() + mins * 60000, n: n, day: today_() }));
      try { c.remove(fk); } catch (e) {}
      note = '（連錯 5 次，鎖定 ' + mins + ' 分鐘）';
    }
    try { c.put(gk, String(Number(c.get(gk) || 0) + 1), 3700); } catch (e) {}
    // 失敗紀錄每小時最多 30 筆，避免被灌爆
    const lk = 'lfl_' + fmt_(new Date(), 'yyyyMMddHH'), ln = Number(c.get(lk) || 0);
    if (ln < 30) { try { c.put(lk, String(ln + 1), 3700); } catch (e) {} log_('全部', '登入失敗', '', '', '帳號：' + id + note); }
    if (mins) return { error: '錯誤次數太多，請 ' + mins + ' 分鐘後再試。' };
    return { error: u && good && !u.enabled ? '這個帳號已停用，請洽管理者。' : '帳號或密碼不正確。' };
  }
  try { c.remove(fk); } catch (e) {}
  if (rec.a !== 2) { const salt = rand_(16); rec.s = salt; rec.h = pwHash_(pw, salt); rec.a = 2; propSet_('U_' + u.id, JSON.stringify(rec)); }
  const token = rand_(40);
  propSet_('T_' + token, JSON.stringify({ u: u.id, v: rec.v, e: Date.now() + SESSION_DAYS * 864e5 }));
  try { book_().getSheetByName(SH.USER).getRange(u.row, headMap_(USER_HEAD)['最後登入'] + 1).setValue(fmt_(new Date(), 'yyyy-MM-dd HH:mm')); } catch (e) {}
  if (randInt_(10) === 0) cleanSessions_(); // 偶爾清一次過期的登入，不拖慢每次登入
  _user = { id: u.id, name: u.name || u.id, role: u.role };
  let data = null;
  try { data = officeData_(); } catch (e) {} // 一起帶回辦公頁資料，登入後不用再等一次
  return { ok: true, token: token, me: _user, data: data };
}
function apiLogout(token) {
  if (/^[A-Za-z0-9]{40}$/.test(String(token || ''))) {
    propDel_('T_' + token);
  }
  return { ok: true };
}
function cleanSessions_() {
  try {
    const p = PropertiesService.getScriptProperties(), all = p.getProperties(), now = Date.now();
    Object.keys(all).forEach(function (k) {
      if (k.indexOf('T_') !== 0) return;
      let s = null; try { s = JSON.parse(all[k]); } catch (e) {}
      if (!s || s.e < now) { p.deleteProperty(k); delete _pc[k]; }
    });
  } catch (e) {}
}
// 檢查登入；錯誤訊息開頭的 AUTH: 讓辦公頁知道要回到登入畫面
function checkKey_(token) {
  token = String(token || '');
  const bad = function () { throw new Error('AUTH:請重新登入'); };
  if (!/^[A-Za-z0-9]{40}$/.test(token)) bad();
  let s = null; try { s = JSON.parse(propGet_('T_' + token) || 'null'); } catch (e) {}
  if (!s || s.e < Date.now()) bad();
  const u = findUser_(s.u);
  const rec = u && JSON.parse(propGet_('U_' + u.id) || 'null');
  if (!u || !u.enabled || !rec || rec.v !== s.v) bad();
  _user = { id: u.id, name: u.name || u.id, role: u.role };
  return _user;
}
function checkAdmin_(token) {
  const u = checkKey_(token);
  if (u.role !== '管理者') throw new Error('你的帳號是「值班人員」，不能修改設定。');
  return u;
}

// ── 試算表選單：新增帳號、重設密碼（對話框輸入，密碼不會寫進試算表） ──
function addAccount() { accountDialog_('add'); }
function resetAccountPw() { accountDialog_('reset'); }
function accountDialog_(mode) {
  const ui = SpreadsheetApp.getUi(); // 從網頁呼叫時會在這裡中止
  ensureUserSheet_();
  const list = users_(), first = !list.length;
  if (mode === 'reset' && first) { ui.alert('還沒有任何帳號，請先「新增帳號」。'); return; }
  const opts = list.map(function (u) { return '<option value="' + u.id + '">' + u.id + (u.name ? '（' + u.name.replace(/[<>&"]/g, '') + '）' : '') + '</option>'; }).join('');
  const html = '<style>body{font:14px/1.6 "Noto Sans TC",sans-serif;color:#111;margin:0;padding:4px 2px}label{display:block;margin:10px 0 2px;color:#555}' +
    'input,select{width:100%;box-sizing:border-box;font:15px sans-serif;padding:7px 8px;border:1px solid #bbb}button{margin-top:16px;font:700 15px sans-serif;background:#111;color:#fff;border:0;padding:10px 22px;cursor:pointer}' +
    '#err{color:#c8102e;margin-top:10px;min-height:1.4em}.hint{font-size:12px;color:#777}</style>' +
    (mode === 'add'
      ? '<label>帳號（英文小寫、數字、. _ -，3～30 字）</label><input id="id" autocomplete="off">' +
        '<label>名稱（顯示在紀錄上，例如：王小明）</label><input id="name" maxlength="20">' +
        '<label>權限</label><select id="role"' + (first ? ' disabled' : '') + '><option>管理者</option>' + (first ? '' : '<option>值班人員</option>') + '</select>' +
        (first ? '<div class="hint">第一個帳號必須是管理者。</div>' : '<div class="hint">值班人員只能看監看、分享與標記處理完成，不能改設定。</div>')
      : '<label>帳號</label><select id="id">' + opts + '</select><div class="hint">重設後，這個帳號在所有電腦上都要重新登入。</div>') +
    '<label>密碼（4～12 個字）</label><input id="pw" type="password" maxlength="12" autocomplete="new-password">' +
    '<label>再輸入一次</label><input id="pw2" type="password" maxlength="12" autocomplete="new-password">' +
    '<button id="ok">' + (mode === 'add' ? '建立帳號' : '重設密碼') + '</button><div id="err"></div>' +
    '<script>document.getElementById("ok").onclick=function(){var g=function(i){var e=document.getElementById(i);return e?e.value:""};' +
    'var b=this,er=document.getElementById("err");if(g("pw")!==g("pw2")){er.textContent="兩次輸入的密碼不一樣";return}b.disabled=true;er.textContent="處理中…";' +
    'google.script.run.withSuccessHandler(function(m){er.style.color="#111";er.textContent=m;setTimeout(function(){google.script.host.close()},1400)})' +
    '.withFailureHandler(function(e){b.disabled=false;er.textContent=e.message||e}).menuSaveAccount({mode:"' + mode + '",id:g("id"),name:g("name"),role:g("role"),pw:g("pw")})}</script>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(380).setHeight(mode === 'add' ? 470 : 330), mode === 'add' ? '新增帳號' : '重設帳號密碼');
}
function menuSaveAccount(o) {
  SpreadsheetApp.getUi(); // 只能從試算表對話框呼叫；從網頁呼叫會在這裡中止
  return withLock_(function () {
    o = o || {};
    const id = String(o.id || '').trim().toLowerCase(), pw = String(o.pw || '');
    if (pw.length < 4) throw new Error('密碼至少 4 個字');
    if (pw.length > 12) throw new Error('密碼最多 12 個字');
    const sh = ensureUserSheet_(), list = users_();
    if (o.mode === 'reset') {
      const u = findUser_(id);
      if (!u) throw new Error('找不到這個帳號');
      setUserPw_(u.id, pw);
      chg_('全部', '帳號密碼', '', u.id + ' 已重設', '試算表');
      return '已重設「' + u.id + '」的密碼。';
    }
    if (!/^[a-z0-9._-]{3,30}$/.test(id)) throw new Error('帳號只能用英文小寫、數字與 . _ -，3～30 字');
    if (list.some(function (u) { return u.id === id; })) throw new Error('已經有「' + id + '」這個帳號');
    if (list.length >= 50) throw new Error('帳號最多 50 個');
    const role = !list.length ? '管理者' : (ROLES.indexOf(o.role) >= 0 ? o.role : '值班人員');
    const name = txt_(o.name, 20, '名稱') || id;
    setUserPw_(id, pw);
    sh.appendRow([id, name, role, '是', '', fmt_(new Date(), 'yyyy-MM-dd HH:mm')]);
    clearCache_();
    tidyUsers_(sh);
    chg_('全部', '帳號', '', '新增 ' + id + '（' + role + '）', '試算表');
    return '已建立帳號「' + id + '」（' + role + '）。';
  });
}
function ensureUserSheet_() {
  const book = book_();
  let sh = book.getSheetByName(SH.USER);
  if (!sh) { sh = book.insertSheet(SH.USER); sh.appendRow(USER_HEAD); tidyUsers_(sh); }
  return sh;
}
function tidyUsers_(sh) {
  try {
    styleSheet_(sh, { '帳號': 140, '名稱': 120, '權限': 100, '啟用': 70, '最後登入': 150, '建立時間': 150 }, ['最後登入', '建立時間'], []);
    const n = Math.max(sh.getMaxRows() - 1, 1);
    sh.getRange(2, 3, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES).build());
    sh.getRange(2, 4, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['是', '否']).build());
    sh.getRange(2, 1, n, 1).setNumberFormat('@');
    if (/^$|選單「求助系統」/.test(String(sh.getRange(1, 8).getValue()))) sh.getRange(1, 8).setValue('新增帳號、重設密碼請用選單「舉手」；停用請把「啟用」改成「否」').setFontColor('#8a8a85').setFontWeight('normal');
  } catch (e) {}
}

/* ===================== 紀錄分頁 ===================== */
// 求助紀錄：一件一列，結束時回填；設定紀錄：誰在何時改了什麼；系統紀錄：密碼錯誤、通知失敗等
const CASE_HEAD = ['編號', '月份', '地點', '空間類型', '問題類型', '開始時間', '結束時間', '處理時長（分）', '處理時長', '結果', '處理人', '等候過久', '看過排錯提示', '通知', '處理說明', '接手時間', '回應時長（分）'];
const CHG_HEAD = ['時間', '範圍', '項目', '變更前', '變更後', '來源', '操作人'];
const LOG_HEAD = ['時間', '地點', '事件', '問題類型', '等待分鐘', '備註'];

function sheetOf_(name, head) {
  const book = book_();
  let sh = book.getSheetByName(name);
  if (!sh) {
    sh = book.insertSheet(name);
    if (name === SH.CASE) sh.getRange('A:B').setNumberFormat('@'); // 編號、月份保持文字，統計才不會被當成日期
    sh.appendRow(head);
  }
  return sh;
}
// 寫進試算表的文字，開頭是 = + - @ 時加上 '，避免被當成公式
function cell_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }
// ── 異常紀錄（密碼錯誤、鎖定、登入失敗、通知失敗或略過）──
// 不寫試算表：存在指令碼屬性，每天一組（EV_yyyyMMdd），同一天、同一地點的同類事件合併成一筆並計次，只留近 30 天
const EV_DAYS = 30, EV_MAX = 8000;
function log_(room, ev, cat, wait, note) {
  try { evAdd_(room, ev, (cat ? '問題類型：' + cat + '；' : '') + (note || ''), new Date()); } catch (e) {}
}
function evAdd_(room, ev, note, when) {
  const day = fmt_(when, 'yyyyMMdd'), key = 'EV_' + day;
  const raw = propGet_(key);
  let o = {};
  try { o = JSON.parse(raw || '{}') || {}; } catch (e) { o = {}; }
  if (!raw) evClean_(day);
  const k = String(room || '') + '|' + ev;
  const t = fmt_(when, 'HH:mm');
  const e = o[k] || { r: String(room || '').slice(0, 40), e: ev, n: 0, f: t };
  e.n++; e.l = t; e.m = String(note || '').slice(0, 120);
  o[k] = e;
  let js = JSON.stringify(o);
  if (js.length > EV_MAX) { // 太多種事件時，只計次不再新增（不會超過屬性大小上限）
    if (!raw || raw.indexOf('"' + k.replace(/"/g, '') + '"') < 0) { delete o[k]; o._x = (o._x || 0) + 1; }
    else e.m = '';
    js = JSON.stringify(o);
    if (js.length > EV_MAX) return;
  }
  propSet_(key, js);
}
function evClean_(today) {
  try {
    const p = PropertiesService.getScriptProperties(), d = new Date();
    d.setDate(d.getDate() - EV_DAYS);
    const min = fmt_(d, 'yyyyMMdd');
    p.getKeys().forEach(function (k) { if (/^EV_\d{8}$/.test(k) && k.slice(3) < min) { p.deleteProperty(k); delete _pc[k]; try { CacheService.getScriptCache().remove('p_' + k); } catch (e) {} } });
  } catch (e) {}
}
// 近 days 天的異常，新的在前
function events_(days, loc) {
  const out = [], d = new Date(), keys = [];
  for (let i = 0; i < days; i++) { keys.push(fmt_(d, 'yyyyMMdd')); d.setDate(d.getDate() - 1); }
  propPrefetch_(keys.map(function (k) { return 'EV_' + k; }));
  keys.forEach(function (day) {
    let o = null;
    try { o = JSON.parse(propGet_('EV_' + day) || 'null'); } catch (e) {}
    if (!o) return;
    const date = day.slice(0, 4) + '-' + day.slice(4, 6) + '-' + day.slice(6);
    Object.keys(o).forEach(function (k) {
      if (k === '_x') { out.push({ d: date, t: '', r: '', e: '其他', n: o._x, m: '當天事件太多，部分只計次' }); return; }
      const e = o[k];
      if (loc && e.r !== loc && e.r !== '全部') return;
      out.push({ d: date, t: e.n > 1 && e.f !== e.l ? e.f + '～' + e.l : e.l, r: e.r, e: e.e, n: e.n, m: e.m || '' });
    });
  });
  out.sort(function (a, b) { return (b.d + (b.t.slice(-5))) < (a.d + (a.t.slice(-5))) ? -1 : 1; });
  return out.slice(0, 300);
}
// 一次性：舊的「系統紀錄」分頁 → 近 30 天的異常搬到新的紀錄，其餘（已處理、取消等，求助紀錄裡都有）刪除，再移除分頁
function migrateLog_() {
  if (propGet_('MIG_LOG') === '1') return;
  withLock_(function () {
    if (PropertiesService.getScriptProperties().getProperty('MIG_LOG') === '1') return;
    const book = book_(), lg = book.getSheetByName(SH.LOG);
    if (lg) {
      try {
        const n = lg.getLastRow() - 1;
        if (n > 0) {
          const min = Date.now() - EV_DAYS * 864e5;
          const keep = ['密碼錯誤', '鎖定', '登入失敗', '通知失敗', '通知略過', '求助略過'];
          lg.getRange(2, 1, n, 6).getValues().forEach(function (r) {
            const ev = String(r[2]).trim(), t = r[0] instanceof Date ? r[0] : parseTime_(String(r[0]));
            const when = t instanceof Date ? t : (t ? new Date(t) : null);
            if (keep.indexOf(ev) < 0 || !when || when.getTime() < min) return;
            evAdd_(String(r[1] || ''), ev, (r[3] ? '問題類型：' + r[3] + '；' : '') + String(r[5] || ''), when);
          });
        }
      } catch (e) {}
      try { if (book.getSheets().length > 1) book.deleteSheet(lg); } catch (e) {}
    }
    propSet_('MIG_LOG', '1');
  });
}
// 設定變動；src 不給時：有登入者＝辦公頁，否則＝系統自動
let _chgBuf = null;
function chg_(scope, item, before, after, src, who) {
  try {
    const t = function (x) { return x == null ? '' : cell_(String(x).replace(/^'/, '')); };
    const row = [fmt_(new Date(), 'yyyy-MM-dd HH:mm:ss'), t(scope), t(item), t(before), t(after),
      src || (_user ? '辦公頁' : '系統自動'), t(who != null ? who : (_user ? _user.name : ''))];
    if (_chgBuf) { _chgBuf.push(row); return; }
    sheetOf_(SH.CHG, CHG_HEAD).appendRow(row);
  } catch (e) {}
}
function chgFlush_() {
  const rows = _chgBuf; _chgBuf = null;
  if (!rows || !rows.length) return;
  try { const sh = sheetOf_(SH.CHG, CHG_HEAD); sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows); } catch (e) {}
}
function caseId_() {
  const d = fmt_(new Date(), 'yyyyMMdd'), p = PropertiesService.getScriptProperties();
  const cur = String(p.getProperty('CASEN') || '').split(':');
  const n = cur[0] === d ? Number(cur[1] || 0) + 1 : 1;
  p.setProperty('CASEN', d + ':' + n);
  return d + '-' + ('00' + n).slice(-3);
}
function durTxt_(ms) { const s = Math.max(0, Math.round(ms / 1000)); return Math.floor(s / 60) + ' 分 ' + (s % 60) + ' 秒'; }
function caseAdd_(id, room, cat, start, tipSeen, notice) {
  sheetOf_(SH.CASE, CASE_HEAD).appendRow([id, fmt_(new Date(start), 'yyyy-MM'), cell_(room.name), room.type || '', cell_(cat || ''),
    fmt_(new Date(start), 'yyyy-MM-dd HH:mm:ss'), '', '', '', '處理中', '', '', tipSeen ? '是' : '', notice || '', '']);
  flush_();
  // 還沒寫進紀錄就已經有人接手、處理完或取消：把先記下的結果補上
  const go = later_(id, 'go'), end = later_(id, 'end'), ct = later_(id, 'cat'), nt = later_(id, 'note');
  if (nt) withLock_(function () { caseNote_(id, nt); });
  if (ct) withLock_(function () { caseCat_(id, ct); });
  if (go) withLock_(function () { caseGo_(id, go[0], go[1]); });
  if (end) withLock_(function () { caseEnd_(id, end[0], end[1], end[2], end[3]); });
}
// 紀錄那一列還沒出現時，先把要寫的內容放著（10 分鐘），等 caseAdd_ 寫好後補上
function later_(id, kind, val) {
  const c = CacheService.getScriptCache(), k = 'late_' + kind + '_' + id;
  try { if (val) { c.put(k, JSON.stringify(val), 600); return val; } return JSON.parse(c.get(k) || 'null'); } catch (e) { return null; }
}
function caseRowOr_(id, kind, val) {
  let row = caseRow_(id);
  if (row || !id) return row;
  later_(id, kind, val);
  return caseRow_(id); // 放好之後再找一次，避免剛好錯過
}
function caseRow_(id) {
  const sh = book_().getSheetByName(SH.CASE);
  if (!sh || !id) return 0;
  const last = sh.getLastRow(), n = Math.min(last - 1, 1000);
  if (n < 1) return 0;
  const v = sh.getRange(last - n + 1, 1, n, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === id) return last - n + 1 + i;
  return 0;
}
function caseEnd_(id, start, end, result, by) {
  const row = caseRowOr_(id, 'end', [start, end, result, by]);
  if (!row) return;
  if (result === LATE) { // 不知道實際何時處理完，時間留白，才不會影響平均
    book_().getSheetByName(SH.CASE).getRange(row, 7, 1, 6).setValues([['', '', '', LATE, by, '']]);
    return;
  }
  const min = Math.round((end - start) / 6000) / 10;
  const over = min >= getSec_()['等候過久分鐘'];
  book_().getSheetByName(SH.CASE).getRange(row, 7, 1, 6).setValues([[fmt_(new Date(end), 'yyyy-MM-dd HH:mm:ss'), min, durTxt_(end - start), result, cell_(by || ''), over && result === '已處理' ? '是' : '']]);
}
// 送出後更改問題類型：更新紀錄的「問題類型」欄
function caseCat_(id, cat) {
  const row = caseRowOr_(id, 'cat', cat);
  if (row) book_().getSheetByName(SH.CASE).getRange(row, 5).setValue(cell_(cat));
}
// 接手（我去處理）：記下接手時間與回應時長；t 為 0 代表取消前往，清空兩欄
function caseGo_(id, start, t) {
  const row = caseRowOr_(id, 'go', [start, t]);
  if (!row) return;
  const sh = book_().getSheetByName(SH.CASE), col = goCols_(sh);
  sh.getRange(row, col, 1, 2).setValues([t ? [fmt_(new Date(t), 'yyyy-MM-dd HH:mm:ss'), Math.round((t - start) / 6000) / 10] : ['', '']]);
}
// 在「處理說明」欄補一句（例如換人前往）；已經寫過的內容保留在前面
function caseNote_(id, text) {
  const row = caseRowOr_(id, 'note', text);
  if (!row) return;
  const c = book_().getSheetByName(SH.CASE).getRange(row, 15), was = String(c.getValue() || '').trim();
  if (was.indexOf(text) < 0) c.setValue(cell_(was ? was + '；' + text : text));
}
// 改名時，近 30 天的異常紀錄也一起改
function evRename_(was, now) {
  const keys = []; for (let i = 0; i <= EV_DAYS; i++) keys.push('EV_' + fmt_(new Date(Date.now() - i * 864e5), 'yyyyMMdd'));
  propPrefetch_(keys);
  keys.forEach(function (key) {
    let o = null, hit = false;
    try { o = JSON.parse(propGet_(key) || 'null'); } catch (e) {}
    if (!o) return;
    Object.keys(o).forEach(function (k) {
      const e = o[k]; if (!e || e.r !== was) return;
      const k2 = now + '|' + e.e;
      if (o[k2]) return; // 新名稱同一天已經有同一種事件，保留原樣
      e.r = now; delete o[k]; o[k2] = e; hit = true;
    });
    if (hit) propSet_(key, JSON.stringify(o));
  });
}
// 地點改名：舊的求助紀錄一起改成新名稱，統計才不會分成兩個。回傳改了幾筆
function caseRename_(was, now) {
  const sh = book_().getSheetByName(SH.CASE), n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1 || was === now) return 0;
  const rg = sh.getRange(2, 3, n, 1);
  let hit = 0;
  const v = rg.getValues().map(function (r) {
    if (String(r[0]).trim() !== was) return [cell_(r[0])];
    hit++;
    return [cell_(now)];
  });
  if (!hit) return 0;
  rg.setNumberFormat('@').setValues(v);
  propSet_('STV', String(Date.now())); // 統計快取作廢
  try { CacheService.getScriptCache().remove('eta_v1'); } catch (e) {}
  return hit;
}
// 找「接手時間」欄；舊試算表沒有時加在最後面（不覆蓋使用者自己加的欄位）
function goCols_(sh) {
  const last = Math.max(sh.getLastColumn(), 1), head = sh.getRange(1, 1, 1, last).getValues()[0], i = head.indexOf('接手時間');
  if (i >= 0) return i + 1;
  sh.getRange(1, last + 1, 1, 2).setValues([['接手時間', '回應時長（分）']]);
  return last + 1;
}

/* ===================== 統計（公式，依求助紀錄自動更新） ===================== */
function ensureStats_(force) {
  const book = book_();
  let sh = book.getSheetByName(SH.STAT);
  if (sh && !force && sh.getRange(1, 1).getValue() === '求助統計' && sh.getRange(2, 1).getValue() === STAT_NOTE) return sh;
  if (!sh) sh = book.insertSheet(SH.STAT);
  sh.clear();
  try { sh.getCharts().forEach(function (c) { sh.removeChart(c); }); } catch (e) {}
  const C = "'" + SH.CASE + "'!";
  sh.getRange(1, 1).setValue('求助統計').setFontSize(16).setFontWeight('bold');
  sh.getRange(2, 1).setValue(STAT_NOTE).setFontColor('#6e6e6a');
  const kpi = [
    ['總求助件數', '=COUNTIFS(' + C + 'J2:J,"<>自行排除",' + C + 'A2:A,"<>")'],
    ['已處理', '=COUNTIF(' + C + 'J2:J,"已處理")'],
    ['平均處理時長（分）', '=IFERROR(ROUND(AVERAGEIF(' + C + 'J2:J,"已處理",' + C + 'H2:H),1),"—")'],
    ['等候過久', '=COUNTIF(' + C + 'L2:L,"是")'],
    ['自行排除', '=COUNTIF(' + C + 'J2:J,"自行排除")'],
    ['本月求助件數', '=COUNTIFS(' + C + 'B2:B,TEXT(TODAY(),"yyyy-mm"),' + C + 'J2:J,"<>自行排除")']
  ];
  kpi.forEach(function (k, i) {
    sh.getRange(4 + i, 1).setValue(k[0]);
    sh.getRange(4 + i, 2).setFormula(k[1]).setHorizontalAlignment('left').setFontWeight('bold');
  });
  sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 120);
  try { sh.setHiddenGridlines(false); sh.setTabColor('#c8102e'); } catch (e) {}
  trimRows_(sh, 5);
  return sh;
}
const STAT_NOTE = '依「求助紀錄」自動計算。每月趨勢、各地點比較、問題類型排行請到辦公頁「統計」查看。';

/* ===================== 統計（辦公頁「統計」用） ===================== */
// range：m1 本月、m3 近 3 個月、m12 近 12 個月、all 全部；loc：地點名稱，空白＝全部
// range：m1 本月、m3 近 3 個月、m12 近 12 個月、all 全部、custom 自訂（from、to 為 yyyy-MM-dd）；loc：地點名稱，空白＝全部
function apiStats(key, range, loc, from, to) {
  checkKey_(key);
  const q = statsArgs_(range, loc, from, to);
  const ck = 'st3_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(q) + '|' + (propGet_('STV') || '0')));
  try { const hit = CacheService.getScriptCache().get(ck); if (hit) return JSON.parse(hit); } catch (e) {}
  const out = statsCalc_(q);
  try { CacheService.getScriptCache().put(ck, JSON.stringify(out), 60); } catch (e) {}
  return out;
}
// ── 清除過往求助紀錄（管理者）：刪除「開始時間」在指定日期（含）以前的列，處理中的求助一律保留 ──
function clearPlan_(before) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(before || ''))) throw new Error('請選擇日期');
  if (before > fmt_(new Date(), 'yyyy-MM-dd')) throw new Error('日期不能晚於今天');
  const sh = book_().getSheetByName(SH.CASE);
  const n = sh ? sh.getLastRow() - 1 : 0;
  const out = { sh: sh, total: Math.max(n, 0), del: 0, runs: [], first: '', last: '', open: 0 };
  if (n < 1) return out;
  // 真的還在求助中的編號才保留；其他「處理中」是沒有結案的舊紀錄，可以清除
  const live = {};
  getRooms_().forEach(function (r) { const st = getState_(r.code); if (st.status === '求助中' && st.id) live[st.id] = 1; });
  // runs：要刪除的連續列 [起始列, 列數]，之後直接刪列，不必重寫整張表
  sh.getRange(2, 1, n, 10).getValues().forEach(function (r, i) {
    const st = r[5] && typeof r[5].getTime === 'function' ? fastTime_(r[5]).slice(0, 10) : String(r[5] || '').slice(0, 10);
    const day = /^\d{4}-\d{2}-\d{2}$/.test(st) ? st : (/^\d{4}-\d{2}$/.test(String(r[1])) ? String(r[1]) + '-01' : '');
    if (!day || day > before) return;
    if (r[9] === '處理中' && live[String(r[0])]) { out.open++; return; }
    out.del++;
    if (!out.first || day < out.first) out.first = day;
    if (!out.last || day > out.last) out.last = day;
    const g = out.runs[out.runs.length - 1], row = i + 2;
    if (g && g[0] + g[1] === row) g[1]++; else out.runs.push([row, 1]);
  });
  return out;
}
function apiClearPreview(key, before) {
  checkAdmin_(key);
  const p = clearPlan_(before);
  return { del: p.del, first: p.first, last: p.last, open: p.open, total: p.total };
}
function apiClearCases(key, before, confirm) {
  const u = checkAdmin_(key);
  if (String(confirm || '').trim() !== '確認清除') throw new Error('請輸入「確認清除」');
  const res = withLock_(function () {
    const p = clearPlan_(before);
    if (!p.del) return { del: 0 };
    if (p.del === p.total) p.sh.insertRowAfter(p.sh.getMaxRows()); // 試算表不允許刪光標題以外的所有列
    for (let i = p.runs.length - 1; i >= 0; i--) p.sh.deleteRows(p.runs[i][0], p.runs[i][1]); // 由下往上刪，列號才不會跑掉
    chg_('全部', '清除求助紀錄', '', before + '（含）以前，共 ' + p.del + ' 筆（' + p.first + ' ～ ' + p.last + '）', '辦公頁', u.name);
    propSet_('STV', String(Date.now())); // 統計快取作廢
    try { CacheService.getScriptCache().remove('eta_v1'); } catch (e) {}
    return { del: p.del, first: p.first, last: p.last };
  });
  return res;
}

// 匯出 Excel 用：區間內的逐筆紀錄（最多 5000 筆）
function apiStatsRows(key, range, loc, from, to) {
  checkKey_(key);
  const q = statsArgs_(range, loc, from, to), recs = statsRecs_(), w = statsWin_(q, recs);
  const out = recs.filter(function (r) { return r.day >= w.from && r.day <= w.to && (!q.loc || r.place === q.loc); }).slice(-5000);
  return {
    head: ['編號', '日期時間', '地點', '空間類型', '問題類型', '結果', '處理時長（分）', '處理人', '等候過久', '看過排錯提示', '處理說明'],
    rows: out.map(function (r) { return [r.id, r.time, r.place, r.type, r.cat0, r.res, r.dur === '' ? '' : r.dur, r.by, r.over ? '是' : '', r.tip ? '是' : '', r.note]; }),
    more: recs.length > 5000
  };
}
function statsArgs_(range, loc, from, to) {
  if (range === 'all') range = 'year'; // 舊版的「全部」改成「年度」
  range = ['m1', 'm3', 'm12', 'year', 'custom'].indexOf(range) >= 0 ? range : 'm3';
  const okd = function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(String(d || '')) ? String(d) : ''; };
  let f = okd(from), t = okd(to);
  if (range === 'custom') {
    if (!f || !t) throw new Error('請選擇開始與結束日期');
    if (f > t) { const x = f; f = t; t = x; }
    if (f < yearBack_(t)) throw new Error('一次最多一年（結束日往前推一年），請分段查詢');
  } else if (range === 'year') {
    const y = /^\d{4}$/.test(String(from || '')) ? +from : +fmt_(new Date(), 'yyyy');
    const cy = +fmt_(new Date(), 'yyyy');
    if (y < 2000 || y > cy) throw new Error('年度不正確');
    f = String(y); t = '';
  } else { f = ''; t = ''; }
  return { range: range, loc: String(loc || '').trim().slice(0, 40), from: f, to: t };
}
// 讀「求助紀錄」並整理成統一格式（日期用台北時間）
function statsRecs_() {
  const sh = book_().getSheetByName(SH.CASE);
  const n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1) return [];
  const all = sh.getRange(1, 1, n + 1, Math.max(15, sh.getLastColumn())).getValues(), ri = all.shift().indexOf('回應時長（分）');
  return all.map(function (r) {
    if (!r[0]) return null;
    const time = r[5] && typeof r[5].getTime === 'function' ? fastTime_(r[5]) : String(r[5] || '').slice(0, 16);
    let day = /^\d{4}-\d{2}-\d{2}/.test(time) ? time.slice(0, 10) : '';
    if (!day && /^\d{4}-\d{2}$/.test(String(r[1]).trim())) day = String(r[1]).trim() + '-01';
    if (!day) return null;
    const res = String(r[9] || '').trim();
    return {
      id: String(r[0]), time: time || day, day: day, place: String(r[2] || '').trim() || '（未知）', type: String(r[3] || ''),
      cat0: String(r[4] || '').trim(), cat: String(r[4] || '').trim() || '未選類型', res: res, self: res === '自行排除',
      dur: r[7] === '' || !isFinite(Number(r[7])) ? '' : Number(r[7]), by: String(r[10] || ''), over: String(r[11]).trim() === '是',
      tip: String(r[12]).trim() === '是', note: String(r[14] || ''),
      resp: ri < 0 || r[ri] === '' || !isFinite(Number(r[ri])) ? '' : Number(r[ri])
    };
  }).filter(Boolean).sort(function (a, b) { return a.time < b.time ? -1 : a.time > b.time ? 1 : 0; });
}
// 統計區間（含頭尾兩天）
function statsWin_(q, recs) {
  const now = new Date(), today = fmt_(now, 'yyyy-MM-dd');
  const mStart = function (back) { return fmt_(new Date(now.getFullYear(), now.getMonth() - back, 1), 'yyyy-MM-dd'); };
  if (q.range === 'custom') return { from: q.from, to: q.to };
  if (q.range === 'm1') return { from: mStart(0), to: today };
  if (q.range === 'm3') return { from: mStart(2), to: today };
  if (q.range === 'm12') return { from: mStart(11), to: today };
  const y = q.from || today.slice(0, 4), end = y + '-12-31';
  return { from: y + '-01-01', to: end < today ? end : today };
}
// 往前推一年的隔天（例：2027-03-14 → 2026-03-15）＝自訂區間最早的開始日
function yearBack_(d) {
  const p = d.split('-');
  let md = p[1] + '-' + p[2]; if (md === '02-29') md = '02-28';
  return dayAdd_((+p[0] - 1) + '-' + md, 1);
}
function dayAdd_(d, n) { const p = d.split('-'); return fmt_(new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n, 4)), 'yyyy-MM-dd'); }
function statsCalc_(q) {
  const recs = statsRecs_(), w = statsWin_(q, recs), now = new Date();
  // 趨勢：兩個月內逐日，否則逐月（最多 24 個月）
  const p0 = w.from.split('-'), p1 = w.to.split('-');
  const days = Math.round((Date.UTC(+p1[0], +p1[1] - 1, +p1[2]) - Date.UTC(+p0[0], +p0[1] - 1, +p0[2])) / 864e5) + 1;
  const unit = days <= 62 ? 'day' : 'month';
  const trend = [], tIdx = {};
  if (unit === 'day') { for (let d = w.from, i = 0; d <= w.to && i < 62; d = dayAdd_(d, 1), i++) trend.push({ k: d, n: 0, done: 0, self: 0 }); }
  else {
    let y = +p0[0], m = +p0[1];
    while (y * 12 + m <= +p1[0] * 12 + +p1[1]) {
      const it = { k: y + '-' + ('0' + m).slice(-2), n: 0, done: 0, self: 0 }, last = new Date(y, m, 0).getDate();
      // 頭尾不滿一個月：記下實際起訖日
      if (it.k === w.from.slice(0, 7) && +p0[2] > 1) it.s = +p0[2];
      if (it.k === w.to.slice(0, 7) && +p1[2] < last) it.e = +p1[2];
      trend.push(it); m++; if (m > 12) { m = 1; y++; }
    }
  }
  const cut = trend.length > 24; if (cut) trend.splice(0, trend.length - 24);
  trend.forEach(function (t, i) { tIdx[t.k] = i; });
  const k = { total: 0, done: 0, durSum: 0, durN: 0, over: 0, self: 0, cancel: 0, open: 0, late: 0, respSum: 0, respN: 0 };
  const byLoc = {}, byCat = {}, catBy = {};
  const L0 = function (n) { return { name: n, n: 0, done: 0, durSum: 0, durN: 0, over: 0, self: 0, respSum: 0, respN: 0 }; };
  getRooms_().forEach(function (r) { byLoc[r.name] = L0(r.name); });
  recs.forEach(function (r) {
    if (q.loc && r.place !== q.loc) return;
    if (r.day < w.from || r.day > w.to) return;
    const tk = unit === 'day' ? r.day : r.day.slice(0, 7);
    if (tIdx[tk] != null) { const t = trend[tIdx[tk]]; if (r.self) t.self++; else { t.n++; if (r.res === '已處理') t.done++; } }
    const L = byLoc[r.place] || (byLoc[r.place] = L0(r.place));
    const c = byCat[r.cat] || (byCat[r.cat] = { name: r.cat, n: 0, self: 0 });
    const cb = catBy[r.place] || (catBy[r.place] = {}), c2 = cb[r.cat] || (cb[r.cat] = { name: r.cat, n: 0, self: 0 });
    if (r.self) { k.self++; L.self++; c.self++; c2.self++; return; }
    k.total++; L.n++; c.n++; c2.n++;
    if (r.resp !== '' && r.resp >= 0) { k.respSum += r.resp; k.respN++; L.respSum += r.resp; L.respN++; }
    if (r.res === '已處理') { k.done++; L.done++; if (r.dur !== '' && r.dur >= 0) { k.durSum += r.dur; k.durN++; L.durSum += r.dur; L.durN++; } }
    else if (r.res === '使用者取消') k.cancel++;
    else if (r.res === LATE) k.late++;
    else if (r.res === '處理中' || !r.res) k.open++;
    if (r.over) { k.over++; L.over++; }
  });
  const avg = function (s, n) { return n ? Math.round(s / n * 10) / 10 : null; };
  const rank = function (o) { return Object.keys(o).map(function (n) { return o[n]; }).sort(function (a, b) { return b.n - a.n || b.self - a.self; }).slice(0, 60); }; // 全部列出（圓餅圖的「其他」才會算對）
  const locs = Object.keys(byLoc).map(function (n) { const L = byLoc[n]; return { name: L.name, n: L.n, done: L.done, avg: avg(L.durSum, L.durN), resp: avg(L.respSum, L.respN), over: L.over, self: L.self }; })
    .filter(function (L) { return !q.loc || L.name === q.loc; })
    .sort(function (a, b) { return b.n - a.n || b.self - a.self; });
  const catsBy = {}; Object.keys(catBy).forEach(function (n) { catsBy[n] = rank(catBy[n]); });
  // 可選的年度：最早一筆紀錄的年份到今年（新的在前）
  const years = [], cy = +fmt_(now, 'yyyy'), y0 = recs.length ? Math.min(+recs[0].day.slice(0, 4), cy) : cy;
  for (let y = cy; y >= Math.max(y0, cy - 30); y--) years.push(y);
  return {
    range: q.range, loc: q.loc, from: w.from, to: w.to, days: days, at: fmt_(now, 'HH:mm'), unit: unit, cut: cut,
    kpi: { total: k.total, done: k.done, avg: avg(k.durSum, k.durN), resp: avg(k.respSum, k.respN), respN: k.respN, late: k.late, over: k.over, self: k.self, cancel: k.cancel, open: k.open, overMin: getSec_()['等候過久分鐘'] },
    trend: trend, locs: locs, cats: rank(byCat), catsBy: catsBy, events: events_(EV_DAYS, q.loc), years: years,
    rooms: getRooms_().map(function (r) { return r.name; })
  };
}

/* ===================== 一次性搬移（從舊版的「紀錄」「狀態」分頁） ===================== */
const MIG_VER = '24';
function migrate_() {
  if (propGet_('MIG') === MIG_VER) return;
  withLock_(function () {
    if (PropertiesService.getScriptProperties().getProperty('MIG') === MIG_VER) return;
    const book = book_();
    const old = book.getSheetByName('紀錄');
    if (old && !book.getSheetByName(SH.LOG)) old.setName(SH.LOG);
    const lg = book.getSheetByName(SH.LOG);
    if (lg && lg.getLastRow() > 1) {
      const vals = lg.getRange(2, 1, lg.getLastRow() - 1, 6).getValues();
      const keep = [], cases = [], chgs = [], rooms = {};
      getRooms_().forEach(function (r) { rooms[r.name] = r.type || ''; });
      let seq = {};
      vals.forEach(function (r) {
        const t = String(r[0]), ev = String(r[2]);
        if (ev === '已處理' || ev === '取消' || ev === '自行排除') {
          const end = parseTime_(t);
          if (!end) { keep.push(r); return; }
          const w = Number(r[4]), start = ev === '自行排除' || !isFinite(w) ? end : end - w * 60000;
          const d = fmt_(new Date(start), 'yyyyMMdd');
          seq[d] = (seq[d] || 0) + 1;
          const id = 'M' + d + '-' + ('00' + seq[d]).slice(-3);
          const res = ev === '取消' ? '使用者取消' : ev;
          const min = ev === '自行排除' ? '' : Math.round((end - start) / 6000) / 10;
          cases.push([id, fmt_(new Date(start), 'yyyy-MM'), r[1], rooms[r[1]] || '', r[3], fmt_(new Date(start), 'yyyy-MM-dd HH:mm:ss'),
            ev === '自行排除' ? '' : t, min, ev === '自行排除' ? '' : durTxt_(end - start), res,
            ev === '取消' ? '（使用者）' : (ev === '已處理' ? '（舊紀錄）' : ''), '', ev === '自行排除' ? '是' : '', '', '從舊「紀錄」搬移', '', '']);
        } else if (ev === '設定變更' || ev === '密碼變更' || ev === '密碼連動') {
          chgs.push([t, r[1], ev === '設定變更' ? '設定' : ev, '', r[5], '舊紀錄', '']);
        } else if (ev !== '求助') keep.push(r);
      });
      if (cases.length) { const cs = sheetOf_(SH.CASE, CASE_HEAD); cs.getRange(cs.getLastRow() + 1, 1, cases.length, CASE_HEAD.length).setValues(cases); }
      if (chgs.length) { const ch = sheetOf_(SH.CHG, CHG_HEAD); ch.getRange(ch.getLastRow() + 1, 1, chgs.length, CHG_HEAD.length).setValues(chgs); }
      lg.getRange(2, 1, lg.getLastRow() - 1, 6).clearContent();
      if (keep.length) lg.getRange(2, 1, keep.length, 6).setValues(keep);
    }
    sheetOf_(SH.CASE, CASE_HEAD); sheetOf_(SH.CHG, CHG_HEAD);
    ensureUserSheet_();
    ensureStats_();
    const st = book.getSheetByName('狀態');
    if (st) book.deleteSheet(st);
    // 舊的辦公頁金鑰已改成帳號登入，刪掉這列
    const set = book.getSheetByName(SH.SET);
    if (set && set.getLastRow() > 1) {
      const a = set.getRange(1, 1, set.getLastRow(), 1).getValues();
      for (let i = a.length - 1; i >= 1; i--) if (String(a[i][0]).trim() === '辦公頁金鑰') set.deleteRow(i + 1);
    }
    clearCache_();
    propSet_('MIG', MIG_VER);
  });
}
function parseTime_(t) {
  const m = String(t).match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
  if (!m) return 0;
  // 紀錄裡的時間是台北時間
  return Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4] - 8, +m[5], +m[6]);
}

/* ===================== 通知 ===================== */

function mailOn_(o) { return String(o['Email 通知'] || '開').trim() !== '關'; }

// again：等了幾分鐘還沒人接手（再次提醒）；was：更改前的問題類型（更正通知）。第一次通知時都不給
// 再次提醒沒有次數上限，也不佔用新求助的每小時額度；當日寄信額度剩 20 封以下時，留給新的求助
function notify_(name, cat, again, was) {
  const o = getSettings_().o;
  if (!mailOn_(o)) return '';
  const to = String(o['通知信箱'] || '').trim();
  if (!to) return 'Email 未設定信箱';
  // 防濫用：同一地點每小時最多 10 封；當日額度剩 5 封以下時保留不寄
  const cache = CacheService.getScriptCache(), hk = (was != null ? 'mailx_' : 'mailc_') + name + '_' + fmt_(new Date(), 'yyyyMMddHH');
  const sentHr = Number(cache.get(hk) || 0);
  if (!again && sentHr >= 10) { log_(name, '通知略過', cat, '', '同一地點一小時內已寄出 10 封，暫停寄信'); return 'Email 略過（每小時上限）'; }
  let left = 100;
  try { left = MailApp.getRemainingDailyQuota(); } catch (e) {}
  if (again && left <= 20) {
    if (!cache.get('mailkeep')) { try { cache.put('mailkeep', '1', 21600); } catch (e) {} log_(name, '通知略過', cat, '', '今日寄信額度僅剩 ' + left + ' 封，再次提醒暫停寄信，留給新的求助'); }
    return 'Email 略過（保留額度）';
  }
  if (left <= 5) { log_(name, '通知略過', cat, '', '今日寄信額度僅剩 ' + left + ' 封，暫停寄信'); return 'Email 略過（今日額度不足）'; }
  if (!again) { try { cache.put(hk, String(sentHr + 1), 3700); } catch (e) {} }
  const now = new Date();
  const subject = (again ? '【再次提醒】' : was != null ? '【更正】' : '【求助】') + name + (cat ? '・' + cat : '') + ' ' + fmt_(now, 'HH:mm');
  const body = again ? name + ' 已等待 ' + again + ' 分鐘，還沒有人按「我去處理」' + (cat ? '，問題類型：' + cat : '') + '。' : was != null ? name + ' 的求助，問題類型改成「' + cat + '」' + (was ? '（原本是「' + was + '」）' : '') + '。' : name + ' 於 ' + fmt_(now, 'yyyy-MM-dd HH:mm') + ' 送出求助' + (cat ? '，問題類型：' + cat : '') + '。';
  try { MailApp.sendEmail({ to: to, subject: subject, body: body + '\n\n此信由「舉手」空間協助系統自動寄出。' }); return 'Email 已寄出'; }
  catch (e) { log_(name, '通知失敗', cat, '', String(e && e.message || e)); return 'Email 失敗'; }
}

// ── Teams（工作流程 webhook）──
// 網址等同鑰匙，存在指令碼屬性（不放試算表），辦公頁只顯示末幾碼
function teamsOn_(o) { return String(o['Teams 通知'] || '關').trim() === '開'; }
function teamsUrlOk_(u) {
  return /^https:\/\/[A-Za-z0-9.-]+\.(logic\.azure\.com|powerplatform\.com)(:443)?\//.test(String(u || ''));
}
function teamsCard_(title, lines, urgent) {
  const body = [
    { type: 'TextBlock', text: urgent ? '求助通知' : '舉手｜空間協助系統', size: 'Small', weight: 'Bolder', color: urgent ? 'Attention' : 'Default' },
    { type: 'TextBlock', text: title, size: 'ExtraLarge', weight: 'Bolder', wrap: true, spacing: 'Small' }
  ].concat(lines.map(function (t) { return { type: 'TextBlock', text: t, wrap: true, spacing: 'Small', isSubtle: true }; }));
  return { type: 'message', attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', contentUrl: null,
    content: { $schema: 'http://adaptivecards.io/schemas/adaptive-card.json', type: 'AdaptiveCard', version: '1.4', msteams: { width: 'Full' }, body: body } }] };
}
function postTeams_(payload) {
  const url = propGet_('TEAMS_URL');
  if (!url || !teamsUrlOk_(url)) return { ok: false, msg: '尚未設定網址' };
  try {
    const r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true, followRedirects: false });
    const c = r.getResponseCode();
    return c >= 200 && c < 300 ? { ok: true } : { ok: false, msg: 'Teams 回應代碼 ' + c };
  } catch (e) { return { ok: false, msg: String(e && e.message || e).slice(0, 120) }; }
}
function notifyTeams_(name, cat, again, was) {
  if (!teamsOn_(getSettings_().o)) return '';
  const cache = CacheService.getScriptCache(), hk = (was != null ? 'teamx_' : 'teamc_') + name + '_' + fmt_(new Date(), 'yyyyMMddHH');
  const n = Number(cache.get(hk) || 0);
  if (!again && n >= 10) { log_(name, '通知略過', cat, '', 'Teams：同一地點一小時內已發 10 則，暫停發送'); return 'Teams 略過（每小時上限）'; }
  if (!again) { try { cache.put(hk, String(n + 1), 3700); } catch (e) {} }
  const r = postTeams_(teamsCard_(name, was != null ? ['問題類型改成「' + cat + '」' + (was ? '（原本是「' + was + '」）' : '') + '。'] : again
    ? ['再次提醒：已等待 ' + again + ' 分鐘，還沒有人按「我去處理」。', (cat ? '問題類型：' + cat + '　' : '') + '請盡快前往協助。']
    : [(cat ? '問題類型：' + cat + '　' : '') + '送出時間：' + fmt_(new Date(), 'HH:mm'), '請盡快前往協助，處理完記得在辦公頁按「已處理」。'], true));
  if (!r.ok) { log_(name, '通知失敗', cat, '', 'Teams：' + r.msg); return 'Teams 失敗'; }
  return 'Teams 已發送';
}
function teamsView_() {
  const u = propGet_('TEAMS_URL') || '';
  return { on: teamsOn_(getSettings_().o), set: !!u, tail: u ? u.slice(-6) : '' };
}
/* ===================== 空間類型（決定待機動畫、預設問題選項與建議排錯提示） ===================== */
const ROOM_TYPES = ['攝影棚', '錄音間', '自製室', '教室', '自學空間'];
const TIP_PC = '確認螢幕與主機電源都已開啟\n移動滑鼠或按任意鍵喚醒螢幕\n仍沒有反應，請直接送出求助，不要強制關機';
const TIP_NET = '確認已連上校園網路並完成登入\n開啟其他網站，確認是不是只有單一網站有問題\n關閉再開啟無線網路後重試';
const TIP_ANY = '確認設備電源已開啟、連接線已插緊\n關機十秒後重新開機，再試一次';
const TYPE_DEF = {
  '攝影棚': {
    scene: 'idle-shoot', welcome: '歡迎使用攝影棚，遇到燈光、相機或錄影的問題，請按下方按鈕。',
    cats: ['燈光', '相機', '提詞機', '錄影軟體', '其他'],
    tips: {
      '燈光': '確認燈具的電源線、延長線都已插好，開關已開啟\n確認調光器的亮度沒有轉到最低\n燈具使用後溫度很高，請勿觸碰燈罩或自行拆裝',
      '相機': '確認電池有電，記憶卡已插入且還有空間\n確認鏡頭蓋已經取下\n關機十秒後重新開機，再試一次',
      '提詞機': '確認提詞機螢幕與控制用的電腦或平板都已開機\n確認連接線兩端都插緊\n在提詞軟體中重新開啟講稿',
      '錄影軟體': '確認相機或擷取盒已連接電腦，並在軟體中選對影像來源\n先存檔，再關閉軟體重新開啟',
      '': TIP_ANY
    }
  },
  '錄音間': {
    scene: 'idle-rec', welcome: '歡迎使用錄音間，遇到麥克風、耳機或錄音軟體的問題，請按下方按鈕。',
    cats: ['麥克風', '耳機', '錄音軟體', '電腦', '其他'],
    tips: {
      '麥克風': '確認錄音介面已開機，麥克風線插在正確的輸入孔\n電容式麥克風需要開啟 48V 幻象電源\n確認增益旋鈕沒有轉到最低，並在錄音軟體選對輸入裝置',
      '耳機': '確認耳機插在錄音介面的耳機孔\n把耳機音量旋鈕轉大\n在錄音軟體確認輸出裝置是錄音介面',
      '錄音軟體': '先存檔，再關閉軟體重新開啟\n確認軟體的輸入、輸出裝置設定正確\n重新插拔錄音介面的 USB 線，再開啟軟體',
      '電腦': TIP_PC,
      '': TIP_ANY
    }
  },
  '自製室': {
    scene: 'idle-data', welcome: '歡迎使用自製室，遇到電腦、軟體或設備的問題，請按下方按鈕。',
    cats: ['電腦', '軟體', '螢幕', '網路', '其他'],
    tips: {
      '電腦': TIP_PC,
      '軟體': '先存檔，再關閉軟體重新開啟\n需要登入的軟體，請確認帳號已登入\n重新開機前請先存好所有檔案',
      '螢幕': '確認螢幕電源已開啟，訊號線兩端都插緊\n按螢幕上的輸入來源鍵，切換到正確的訊號',
      '網路': TIP_NET,
      '': TIP_ANY
    }
  },
  '教室': {
    scene: 'idle-class', welcome: '歡迎使用教室，遇到投影、音響或電腦的問題，請按下方按鈕。',
    cats: ['投影機', '麥克風', '電腦', '網路', '其他'],
    tips: {
      '投影機': '用遙控器或牆面面板開啟投影機，等待約一分鐘暖機\n把訊號來源切換到 HDMI 或電腦\n筆電請按 Win＋P，選擇「同步顯示」',
      '麥克風': '確認無線麥克風的開關已打開、電池有電\n確認擴大機電源已開啟，音量旋鈕沒有轉到最低',
      '電腦': TIP_PC,
      '網路': TIP_NET,
      '': TIP_ANY
    }
  },
  '自學空間': {
    scene: 'idle-study', welcome: '歡迎使用自學空間，遇到電腦、耳機或網路的問題，請按下方按鈕。',
    cats: ['電腦', '耳機', '網路', '座位設備', '其他'],
    tips: {
      '電腦': TIP_PC,
      '耳機': '確認耳機插在電腦的耳機孔，或已連上藍牙\n點電腦右下角的喇叭圖示，調大音量並選對輸出裝置',
      '網路': TIP_NET,
      '座位設備': '確認插座或延長線的開關已開啟\n座位的燈具或設備損壞時，請勿自行拆修',
      '': TIP_ANY
    }
  }
};
// 舊資料沒填類型時，依名稱推測
function guessType_(name) {
  const n = String(name || '');
  return /錄音/.test(n) ? '錄音間' : /攝影/.test(n) ? '攝影棚' : /自製|教材/.test(n) ? '自製室' : /教室/.test(n) ? '教室' : /自學|自習/.test(n) ? '自學空間' : '';
}
function typeDef_(t) { return TYPE_DEF[t] || { scene: '', cats: [], tips: {} }; }
// 試算表「自行排錯」裡地點為「全部」的列
function globalTips_() {
  const g = {};
  (getSettings_().tips || []).forEach(function (t) { if (t.room === '全部') g[t.cat === '全部' ? '' : t.cat] = t.text; });
  return g;
}
// 某個空間類型、某個問題類型的建議提示（還沒算進這個地點的自訂）
function sugFor_(type, cat, g) {
  g = g || globalTips_();
  const tp = typeDef_(type).tips;
  return cat ? (g[cat] || tp[cat] || '') : (tp[''] || g[''] || '');
}
// 這個地點自訂的提示：{ 問題類型: 內容 }，「全部」記為 ''
function ownTips_(roomName) {
  const o = {};
  (getSettings_().tips || []).forEach(function (t) { if (t.room === roomName) o[t.cat === '全部' ? '' : t.cat] = t.text; });
  return o;
}

/* ===================== 英文翻譯（手機求助頁） ===================== */
// 查詢順序：「翻譯」分頁的手動英文 > 內建英文（空間類型的預設內容）> 自動翻譯（Google 翻譯，存進「翻譯」分頁）
const TR_HEAD = ['中文', '英文', '來源'];
const EN_TIP_PC = 'Check that the monitor and computer are on\nMove the mouse or press a key to wake the screen\nStill stuck? Send a request. Please don\'t force a shutdown';
const EN_TIP_NET = 'Check that you are signed in to the campus network\nSee if other websites open\nTurn Wi-Fi off and on, then retry';
const EN_TIP_ANY = 'Check the power and all cables\nTurn it off for 10 seconds, then try again';
const EN_BUILTIN = {
  '攝影棚': 'Studio', '錄音間': 'Recording booth', '自製室': 'Media lab', '教室': 'Classroom', '自學空間': 'Self-study area',
  '燈光': 'Lighting', '相機': 'Camera', '提詞機': 'Teleprompter', '錄影軟體': 'Recording software', '其他': 'Other',
  '麥克風': 'Microphone', '耳機': 'Headphones', '錄音軟體': 'Audio software', '電腦': 'Computer', '軟體': 'Software',
  '螢幕': 'Monitor', '網路': 'Network', '投影機': 'Projector', '座位設備': 'Desk equipment', '設備': 'Equipment'
};
EN_BUILTIN[TIP_PC] = EN_TIP_PC;
EN_BUILTIN[TIP_NET] = EN_TIP_NET;
EN_BUILTIN[TIP_ANY] = EN_TIP_ANY;
(function () {
  const t = {
    '攝影棚': {
      welcome: 'Trouble with the lights, camera or recording? Tap the button below.',
      '燈光': 'Check that the power cords are plugged in and switched on\nTurn up the dimmer\nLights get very hot. Don\'t touch or open them',
      '相機': 'Check the battery, memory card and free space\nTake off the lens cap\nTurn the camera off for 10 seconds, then try again',
      '提詞機': 'Check that the screen and its computer or tablet are on\nCheck both ends of the cable\nReopen the script in the software',
      '錄影軟體': 'Check that the camera is connected and selected as the video source\nSave your work, then reopen the software'
    },
    '錄音間': {
      welcome: 'Trouble with the mic, headphones or software? Tap the button below.',
      '麥克風': 'Check that the audio interface is on and the mic cable is in the right input\nCondenser mics need 48V phantom power\nTurn up the gain and select the right input in the software',
      '耳機': 'Plug the headphones into the audio interface\nTurn up the headphone volume\nIn the software, set the output to the audio interface',
      '錄音軟體': 'Save your work, then reopen the software\nCheck the input and output settings\nReconnect the audio interface\'s USB cable, then reopen the software'
    },
    '自製室': {
      welcome: 'Trouble with the computer, software or equipment? Tap the button below.',
      '軟體': 'Save your work, then reopen the software\nIf it needs an account, check that you are signed in\nSave all files before restarting the computer',
      '螢幕': 'Check that the monitor is on and the video cable is firmly connected\nPress the input button to switch to the right source'
    },
    '教室': {
      welcome: 'Trouble with the projector, sound or computer? Tap the button below.',
      '投影機': 'Turn on the projector and wait about a minute\nSwitch the source to HDMI or Computer\nOn a laptop, press Win+P and choose "Duplicate"',
      '麥克風': 'Check that the wireless mic is on and charged\nCheck that the amplifier is on, then turn up the volume'
    },
    '自學空間': {
      welcome: 'Trouble with the computer, headphones or network? Tap the button below.',
      '耳機': 'Plug the headphones into the computer, or connect by Bluetooth\nClick the speaker icon, turn up the volume and choose the right output',
      '座位設備': 'Check that the outlet or extension cord is switched on\nPlease don\'t try to repair broken lights or devices'
    }
  };
  Object.keys(t).forEach(function (type) {
    const d = TYPE_DEF[type], e = t[type];
    if (!d) return;
    if (e.welcome) EN_BUILTIN[d.welcome] = e.welcome;
    Object.keys(e).forEach(function (k) { if (k !== 'welcome' && d.tips[k]) EN_BUILTIN[d.tips[k]] = e[k]; });
  });
})();

let _tr = null, _trNew = [], _trNoSave = false, _trNoNet = false, _trCnt = 0, _trErr = '', _trMiss = false;
function trSheet_() {
  const book = book_();
  let sh = book.getSheetByName(SH.TR);
  if (!sh) { sh = book.insertSheet(SH.TR); sh.appendRow(TR_HEAD); try { sh.getRange('A:B').setNumberFormat('@'); } catch (e) {} }
  return sh;
}
// 讀「翻譯」分頁成 { 中文: { en, src } }（快取 6 小時；改試算表或存檔時清除）
function trDict_() {
  if (_tr) return _tr;
  const c = CacheService.getScriptCache();
  try { const hit = c.get('tr_v1'); if (hit) return (_tr = JSON.parse(hit)); } catch (e) {}
  const d = {}, ver = cfgVer_();
  try {
    const sh = book_().getSheetByName(SH.TR);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
      const zh = String(r[0]), en = String(r[1]).trim();
      if (!zh || !en) return;
      const src = String(r[2]).trim() === '手動' ? '手動' : '自動';
      if (!d[zh] || src === '手動') d[zh] = { en: en, src: src };
    });
  } catch (e) {}
  _tr = d;
  cfgPut_('tr_v1', d, ver);
  return d;
}
function trClear_() { clearCache_(); }
// 中文 → 英文。沒有翻譯時自動翻（每次呼叫最多翻 12 段，其餘下次再補，避免拖慢）
function en_(zh) {
  zh = String(zh == null ? '' : zh);
  if (!zh.trim() || !/[㐀-鿿]/.test(zh)) return zh; // 沒有中文就不用翻
  const sp = zh.match(/^(\s*)([\s\S]*?)(\s*)$/);
  if (sp[1] || sp[3]) return sp[1] + en_(sp[2]) + sp[3]; // 前後空白保留
  const d = trDict_(), hit = d[zh];
  if (hit && hit.src === '手動') return hit.en;
  if (EN_BUILTIN[zh]) return EN_BUILTIN[zh];
  if (hit) return hit.en;
  // 預覽用（辦公頁邊打邊看）只放快取，不寫進試算表
  const ck = 'tx_' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, zh));
  let en = '';
  try { en = CacheService.getScriptCache().get(ck) || ''; } catch (e) {}
  if (!en) {
    if (_trNoNet || _trCnt >= (_trNoSave ? 30 : 12)) { _trMiss = true; return zh; }
    _trCnt++;
    try { en = LanguageApp.translate(zh, 'zh-TW', 'en'); } catch (e) { _trErr = String(e && e.message || e); return zh; }
    en = String(en || '').trim();
    if (!en) return zh;
    try { CacheService.getScriptCache().put(ck, en, 21600); } catch (e) {}
  }
  if (_trNoSave) return en;
  d[zh] = { en: en, src: '自動' };
  _trNew.push([cell_(zh), cell_(en), '自動']);
  return en;
}
// 辦公頁即時預覽自動翻譯：[{ zh, rich }]，rich＝頁尾（逐行、保留網址）
function apiTranslate(key, items) {
  checkAdmin_(key);
  if (!Array.isArray(items)) throw new Error('資料格式不正確');
  _trNoSave = true; _trErr = ''; _trCnt = 0;
  try {
    const out = {}, d = trDict_();
    items.slice(0, 30).forEach(function (it) {
      const zh = String(it && it.zh || '').replace(/\r/g, '').trim().slice(0, 1500);
      if (!zh || out[zh]) return;
      const hit = d[zh];
      if (hit && hit.src === '手動') { out[zh] = { en: hit.en, src: '手動' }; return; }
      if (EN_BUILTIN[zh]) { out[zh] = { en: EN_BUILTIN[zh], src: '內建' }; return; }
      const en = it.rich ? enRich_(zh) : en_(zh);
      out[zh] = en && en !== zh ? { en: en, src: '自動' } : { en: '', src: '', fail: true };
    });
    return { tr: out, err: _trErr ? '自動翻譯無法使用：' + _trErr : '' };
  } finally { _trNoSave = false; }
}
// 把這次新翻的寫進「翻譯」分頁
function trFlush_() {
  if (!_trNew.length) { _trCnt = 0; return; }
  _trCnt = 0;
  const rows = _trNew, ver = cfgVer_(); _trNew = [];
  try {
    const sh = trSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
    cfgPut_('tr_v1', _tr, ver);
  } catch (e) {}
}
// 頁尾：逐行翻；網址、Email 不翻，[文字](網址) 只翻文字
function enRich_(text) {
  return String(text || '').split('\n').map(function (line) {
    const re = /\[([^\]\n]{1,60})\]\(([^)\s]+)\)|(https?:\/\/\S+)|([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})/g;
    let out = '', last = 0, m;
    while ((m = re.exec(line))) {
      out += en_(line.slice(last, m.index));
      out += m[1] ? '[' + en_(m[1]) + '](' + m[2] + ')' : m[0];
      last = re.lastIndex;
    }
    return out + en_(line.slice(last));
  }).join('\n');
}
// 手機頁要用的英文：地點名稱、位置、歡迎提示、問題選項、排錯提示
function roomEn_(room, tips) {
  const cats = {};
  room.cats.forEach(function (c) { cats[c] = en_(c); });
  const t = {};
  if (tips) Object.keys(tips).forEach(function (k) { t[k] = en_(tips[k]); });
  const o = { name: en_(room.name), place: en_(room.place || ''), welcome: en_(room.welcome), cats: cats, tips: t };
  trFlush_();
  return o;
}
function brandEn_(b) {
  const o = { head: en_(b.head || ''), foot: b.foot ? footEn_(b.foot) : '' };
  trFlush_();
  return o;
}

// ── 辦公頁：英文翻譯管理 ──
// 列出手機頁目前會用到的中文，以及對應英文與來源
function trUsed_() {
  const used = [], seen = {};
  const add = function (zh, where) {
    zh = String(zh || '');
    if (!zh.trim() || !/[㐀-鿿]/.test(zh) || seen[zh]) { if (seen[zh] && seen[zh].where.indexOf(where) < 0) seen[zh].where.push(where); return; }
    seen[zh] = { zh: zh, where: [where] }; used.push(seen[zh]);
  };
  const b = brand_();
  add(b.head, '頁首');
  String(b.foot || '').split('\n').forEach(function (line) {
    const re = /\[([^\]\n]{1,60})\]\(([^)\s]+)\)|(https?:\/\/\S+)|([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})/g;
    let last = 0, m;
    while ((m = re.exec(line))) { add(line.slice(last, m.index), '頁尾'); if (m[1]) add(m[1], '頁尾'); last = re.lastIndex; }
    add(line.slice(last), '頁尾');
  });
  const self = selfOn_(getSettings_().o);
  getRooms_().filter(function (r) { return r.enabled; }).forEach(function (r) {
    add(r.name, r.name + '・名稱'); add(r.place, r.name + '・位置'); add(r.welcome, r.name + '・歡迎提示');
    r.cats.forEach(function (c) { add(c, r.name + '・問題選項'); });
    if (self) r.cats.concat(['']).forEach(function (c) { const t = tipFor_(r, c); if (t) add(t, r.name + '・排錯提示（' + (c || '通用') + '）'); });
  });
  return used;
}
function trList_() {
  const used = trUsed_(), d = trDict_();
  used.forEach(function (u) { en_(u.zh); }); // 還沒翻的先補翻（每次最多 12 段）
  trFlush_();
  return used.map(function (u) {
    const hit = d[u.zh];
    const src = hit && hit.src === '手動' ? '手動' : EN_BUILTIN[u.zh] ? '內建' : hit ? '自動' : '未翻譯';
    return { zh: u.zh, en: src === '內建' ? EN_BUILTIN[u.zh] : hit ? hit.en : '', src: src, where: u.where.join('、') };
  });
}
function apiTr(key) { checkAdmin_(key); return { items: trList_() }; }
// 儲存修改：英文有內容＝手動翻譯；清空＝恢復自動或內建
// 寫入手動翻譯：[{ zh, en }]，en 有內容＝手動；空白＝刪掉手動，恢復自動或內建。回傳改了幾項
function setTrPairs_(items) {
    const sh = trSheet_();
    const n = sh.getLastRow();
    const rows = n > 1 ? sh.getRange(2, 1, n - 1, 3).getValues() : [];
    const idx = {};
    rows.forEach(function (r, i) { if (r[0] !== '' && String(r[2]).trim() === '手動') idx[String(r[0])] = i; });
    let changed = 0;
    items.forEach(function (it) {
      const zh = String(it && it.zh || '').replace(/\r/g, '').trim().slice(0, 1000);
      const en = String(it && it.en || '').replace(/\r/g, '').trim();
      if (!zh) return;
      if (en.length > 1500) throw new Error('英文翻譯最多 1500 個字');
      if (idx[zh] != null) {
        if (!en) rows[idx[zh]] = ['', '', ''];
        else if (String(rows[idx[zh]][1]).trim() !== en) rows[idx[zh]][1] = cell_(en);
        else return;
      } else if (en) { rows.push([cell_(zh), cell_(en), '手動']); idx[zh] = rows.length - 1; }
      else return;
      changed++;
    });
    if (!changed) return 0;
    const keep = rows.filter(function (r) { return String(r.join('')).trim(); });
    if (n > 1) sh.getRange(2, 1, n - 1, 3).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, 3).setValues(keep);
    trClear_();
    return changed;
}
function apiSaveTr(key, items) {
  return withLock_(function () {
    checkAdmin_(key);
    if (!Array.isArray(items) || items.length > 300) throw new Error('資料格式不正確');
    const changed = setTrPairs_(items);
    if (changed) chg_('全部', '英文翻譯', '', '修改 ' + changed + ' 項');
    return { items: trList_() };
  });
}
// 設定頁用：每段中文目前的英文與來源（手動／內建／自動），還沒翻的先補翻
function trInfo_(list) {
  const out = {}, d = trDict_();
  _trNoNet = true;
  try {
  list.forEach(function (zh) {
    zh = String(zh == null ? '' : zh);
    if (!zh.trim() || out[zh] || !/[㐀-鿿]/.test(zh)) return;
    const hit = d[zh];
    if (hit && hit.src === '手動') out[zh] = { en: hit.en, src: '手動' };
    else if (EN_BUILTIN[zh]) out[zh] = { en: EN_BUILTIN[zh], src: '內建' };
    else { const en = en_(zh); if (en !== zh) out[zh] = { en: en, src: '自動' }; } // 沒翻到的留給辦公頁即時補翻
  });
  } finally { _trNoNet = false; }
  return out;
}
// 頁尾整段的英文：有整段手動翻譯就用，否則逐行自動
function footEn_(foot) {
  const hit = trDict_()[foot];
  return hit && hit.src === '手動' ? hit.en : enRich_(foot);
}
// 整理版面時：刪掉已經用不到的自動翻譯，手動的保留
function tidyTr_(book) {
  const sh = book.getSheetByName(SH.TR);
  if (!sh || sh.getLastRow() < 1) return;
  try {
    if (sh.getLastRow() > 1) {
      const used = {}; trUsed_().forEach(function (u) { used[u.zh] = 1; });
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      const keep = rows.filter(function (r) { return r[0] !== '' && (String(r[2]).trim() === '手動' || used[String(r[0])]); });
      if (keep.length !== rows.length) {
        sh.getRange(2, 1, rows.length, 3).clearContent();
        if (keep.length) sh.getRange(2, 1, keep.length, 3).setValues(keep);
      }
    }
    styleSheet_(sh, { '中文': 360, '英文': 420, '來源': 70 }, ['來源'], ['中文', '英文']);
    sh.getRange(1, 2).setNote('可以直接修改英文，並把「來源」改成「手動」，之後就不會被自動翻譯取代。建議在辦公頁「設定」各欄位下方的 EN 欄修改。');
    trClear_();
  } catch (e) {}
}

/* ===================== 外觀（頁首、頁尾、深色模式） ===================== */

// Google 雲端硬碟分享連結轉成可直接顯示的圖片網址；只接受 https
function imgUrl_(u) {
  u = String(u || '').trim();
  if (!u) return '';
  const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:[^#]*&)?id=|thumbnail\?(?:[^#]*&)?id=)([\w-]{20,})/) || u.match(/docs\.google\.com\/[^#]*\/d\/([\w-]{20,})/);
  if (m) return 'https://lh3.googleusercontent.com/d/' + m[1];
  return /^https:\/\/[^\s"'<>()\\]+$/.test(u) ? u : '';
}
function color_(c, dflt) { c = String(c || '').trim(); return /^#[0-9a-fA-F]{6}$/.test(c) ? c.toLowerCase() : dflt; }
function brand_() {
  const o = getSettings_().o;
  const t = String(o['深色模式'] || '').trim();
  const link = String(o['Logo 連結'] || '').trim();
  return {
    logo: imgUrl_(o['頁首 Logo']), logoDark: imgUrl_(o['頁首 Logo（深色）']),
    link: /^https:\/\/[^\s"'<>]+$/.test(link) ? link : '',
    head: String(o['頁首文字'] || '').trim().slice(0, 60),
    foot: String(o['頁尾內容'] || '').replace(/\r/g, '').trim().slice(0, 600),
    theme: ['自動', '淺色', '深色'].indexOf(t) >= 0 ? t : '自動',
    bg: color_(o['背景色'], '#fafaf7'), bgDark: color_(o['背景色（深色）'], '#121212')
  };
}

function adminData_() {
  const o = getSettings_().o;
  const a = adminBase_(o);
  try { a.tr = adminTr_(a); } catch (e) { a.tr = {}; }
  return a;
}
function adminTr_(a) {
  const list = [a.brand.head];
  a.rooms.forEach(function (r) {
    list.push(r.name, r.place, r.welcome);
    String(r.cats).split('、').forEach(function (c) { list.push(c); });
    Object.keys(r.tips || {}).forEach(function (c) { list.push(r.tips[c]); });
  });
  Object.keys(a.gtips || {}).forEach(function (c) { list.push(a.gtips[c]); });
  ROOM_TYPES.forEach(function (t) { const d = TYPE_DEF[t]; list.push(d.welcome); d.cats.forEach(function (c) { list.push(c); }); Object.keys(d.tips).forEach(function (c) { list.push(d.tips[c]); }); });
  const tr = trInfo_(list);
  if (a.brand.foot) {
    const hit = trDict_()[a.brand.foot];
    if (hit && hit.src === '手動') tr[a.brand.foot] = { en: hit.en, src: '手動' };
    else { _trNoNet = true; _trMiss = false; try { const fe = enRich_(a.brand.foot); if (fe !== a.brand.foot && !_trMiss) tr[a.brand.foot] = { en: fe, src: '自動' }; } finally { _trNoNet = false; _trMiss = false; } }
  }
  return tr;
}
function adminBase_(o) {
  return {
    brand: brand_(),
    raw: { logo: String(o['頁首 Logo'] || ''), logoDark: String(o['頁首 Logo（深色）'] || ''), link: String(o['Logo 連結'] || '') },
    contact: { to: String(o['通知信箱'] || '').trim() },
    rooms: getRooms_().map(function (r) { return { code: r.code, name: r.name, type: r.type, place: r.place, enabled: r.enabled, welcome: r.welcome, cats: r.cats.join('、'), tips: ownTips_(r.name) }; }),
    typeList: ROOM_TYPES, gtips: globalTips_(),
    types: ROOM_TYPES.reduce(function (o, t) { o[t] = { cats: TYPE_DEF[t].cats, tips: TYPE_DEF[t].tips }; return o; }, {})
  };
}
function apiAdmin(key) { checkAdmin_(key); return adminData_(); }

function txt_(v, max, label, required) {
  v = String(v == null ? '' : v).replace(/\r/g, '').trim();
  if (required && !v) throw new Error(label + '不能空白');
  if (v.length > max) throw new Error(label + '最多 ' + max + ' 個字');
  if (/^[=+\-@]/.test(v)) v = "'" + v; // 避免被試算表當成公式（開頭的撇號只讓儲存格存成文字，不會顯示）
  return v;
}
function link_(v, label) {
  v = String(v || '').trim();
  if (v && !/^https:\/\/[^\s"'<>]+$/.test(v)) throw new Error(label + '必須是 https:// 開頭的網址');
  if (v.length > 500) throw new Error(label + '太長');
  return v;
}

function apiSaveBrand(key, b) {
  return withLock_(function () { checkAdmin_(key); saveBrand_(b); return adminData_(); });
}
function saveBrand_(b, base) {
  {
    b = b || {};
    const o = getSettings_().o, put = {}, cur = brand_();
    const names = { logo: '頁首 Logo', logoDark: '頁首 Logo（深色）', link: 'Logo 連結', head: '頁首文字', foot: '頁尾內容', theme: '深色模式', bg: '背景色', bgDark: '背景色（深色）' };
    const now = { logo: o['頁首 Logo'] || '', logoDark: o['頁首 Logo（深色）'] || '', link: o['Logo 連結'] || '', head: cur.head, foot: cur.foot, theme: cur.theme, bg: cur.bg, bgDark: cur.bgDark };
    clash_('全部', base, now, names);
    const vals = {}, to = {
      logo: function (v) { return link_(v, 'Logo'); }, logoDark: function (v) { return link_(v, '深色 Logo'); }, link: function (v) { return link_(v, 'Logo 連結'); },
      head: function (v) { return txt_(v, 60, '頁首文字'); }, foot: function (v) { return txt_(v, 600, '頁尾內容'); },
      theme: function (v) { return ['自動', '淺色', '深色'].indexOf(v) >= 0 ? v : '自動'; },
      bg: function (v) { return color_(v, '#fafaf7'); }, bgDark: function (v) { return color_(v, '#121212'); }
    };
    Object.keys(names).forEach(function (k) { if (b[k] != null) vals[names[k]] = to[k](b[k]); }); // 沒有送來的欄位維持原樣
    Object.keys(vals).forEach(function (k) {
      const was = String(o[k] == null ? '' : o[k]);
      if (was !== vals[k]) { put[k] = vals[k]; chg_('全部', k, was.length > 60 ? was.slice(0, 60) + '…' : was, vals[k].length > 60 ? vals[k].slice(0, 60) + '…' : vals[k]); }
    });
    setSettings_(put);
    if (b.en && typeof b.en === 'object') {
      const n = setTrPairs_(['head', 'foot'].filter(function (k) { return b.en[k] != null; }).map(function (k) { return { zh: plain_(b[k] != null ? b[k] : now[k]), en: b.en[k] }; }));
      if (n) chg_('全部', '英文（頁首頁尾）', '', '修改 ' + n + ' 項');
    }
    clearCache_();
  }
}

function apiSaveContact(key, to) {
  return withLock_(function () { checkAdmin_(key); saveContact_(to); return adminData_(); });
}
function saveContact_(to, base) {
  {
    if (base != null) clash_('全部', { to: base }, { to: getSettings_().o['通知信箱'] || '' }, { to: '通知信箱' });
    const list = String(to || '').split(/[,，;；\s]+/).map(function (x) { return x.trim(); }).filter(String);
    if (list.length > 5) throw new Error('通知信箱最多 5 個');
    list.forEach(function (x) { if (!/^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/.test(x)) throw new Error('信箱格式不正確：' + x); });
    const wasTo = String(getSettings_().o['通知信箱'] || '');
    setSetting_('通知信箱', list.join(', '));
    clearCache_();
    if (wasTo !== list.join(', ')) chg_('全部', '通知信箱', wasTo, list.join(', '));
  }
}

function writeRoom_(code, f) {
  const r = findRoom_(code);
  if (!r) throw new Error('找不到這個地點');
  const sh = book_().getSheetByName(SH.ROOM);
  if ('空間類型' in f) ensureRoomCol_(sh, '空間類型');
  const m = headMap_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  Object.keys(f).forEach(function (k) { if (m[k] != null) sh.getRange(r.row, m[k] + 1).setValue(f[k]); });
  clearCache_();
  return r;
}
function cats_(v) {
  const a = String(v || '').split(/[、,，\n]/).map(function (x) { return x.trim(); }).filter(String);
  if (a.length > 10) throw new Error('問題選項最多 10 個');
  a.forEach(function (x) { if (x.length > 12) throw new Error('每個問題選項最多 12 個字：' + x); });
  return a.join('、');
}

// 檢查並整理從辦公頁送來的提示：{ 問題類型: 內容 }，'' 代表通用
function cleanTips_(t) {
  const o = {};
  Object.keys(t).slice(0, 12).forEach(function (k) {
    const c = String(k).trim();
    if (c.length > 12) throw new Error('問題類型太長：' + c);
    o[c] = String(t[k] == null ? '' : t[k]).replace(/\r/g, '').split('\n').map(function (x) { return x.trim(); }).filter(String).join('\n');
    if (o[c].length > 600) throw new Error('「' + (c || '通用') + '」的提示最多 600 個字');
  });
  return o;
}
// 寫入這個地點的自訂提示；和建議相同或空白的不寫（等於沿用建議）。改名時一併搬移
function saveRoomTips_(oldName, name, type, cats, tips) {
  const sh = ensureTips_();
  const n = sh.getLastRow();
  const rows = n > 1 ? sh.getRange(2, 1, n - 1, 3).getValues() : [];
  const isMine = function (x) { const k = String(x[0]).trim(); return k === oldName || k === name; };
  let add;
  if (!tips) {
    if (oldName === name) return;
    add = rows.filter(isMine).map(function (x) { return [name, x[1], x[2]]; });
  } else {
    const g = globalTips_();
    add = [];
    Object.keys(tips).forEach(function (c) {
      if (c && cats.indexOf(c) < 0) return;
      const t = tips[c];
      if (!t || t === sugFor_(type, c, g).trim()) return;
      add.push([name, c || '全部', /^[=+\-@]/.test(t) ? "'" + t : t]);
    });
  }
  const all = rows.filter(function (x) { return !isMine(x) && String(x.join('')).trim(); }).concat(add);
  if (n > 1) sh.getRange(2, 1, n - 1, 3).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, 3).setValues(all);
}

/* 兩個人同時改設定：網頁只送真的改過的欄位（f），並附上他打開時看到的原值（base）。
   原值和現在的內容不一樣，代表這一欄剛剛被別人改過，先不存，告訴他是誰改的、改成什麼。 */
function plain_(v) { return String(v == null ? '' : v).replace(/\r/g, '').trim(); }
function clash_(scope, base, now, names, items) {
  if (!base) return;
  const hit = Object.keys(names).filter(function (k) { return base[k] != null && now[k] != null && plain_(base[k]) !== plain_(now[k]); });
  const d = trDict_(), en = (base.tr || []).slice(0, 60).some(function (p) { const h = d[plain_(p[0])]; return plain_(p[0]) && plain_(p[1]) !== (h && h.src === '手動' ? plain_(h.en) : ''); });
  if (!hit.length && !en) return;
  const who = lastBy_(scope, items || hit.map(function (k) { return names[k]; }).concat(['英文（頁首頁尾）'])) || '其他人';
  const lab = hit.map(function (k) { return names[k]; }).concat(en ? ['英文'] : []), v = hit.length === 1 && !en ? plain_(now[hit[0]]).replace(/\s*\n\s*/g, ' ') : null;
  throw new Error('「' + lab.join('、') + '」剛剛被' + who + '改過' + (v == null ? '' : v ? '，現在是「' + (v.length > 30 ? v.slice(0, 30) + '…' : v) + '」' : '，現在是空白') + '。要用你的內容，請再按一次儲存；要保留對方的，請按「放棄變更」');
}
// 從「設定紀錄」往回找，最後是誰改的
function lastBy_(scope, items) {
  try {
    const sh = book_().getSheetByName(SH.CHG), last = sh ? sh.getLastRow() : 0, n = Math.min(last - 1, 300);
    if (n < 1) return '';
    const v = sh.getRange(last - n + 1, 1, n, 7).getValues();
    for (let i = v.length - 1; i >= 0; i--) if (String(v[i][1]) === scope && items.indexOf(String(v[i][2])) >= 0) return String(v[i][6] || '').trim();
  } catch (e) {}
  return '';
}
function apiSaveRoom(key, code, f) {
  return withLock_(function () { checkAdmin_(key); saveRoom_(code, f); return adminData_(); });
}
function saveRoom_(code, f, base) {
  {
    f = f || {};
    const old = findRoom_(code);
    if (!old) throw new Error('找不到這個地點');
    const own = ownTips_(old.name), g = globalTips_();
    const tipNow = function (c) { return own[c] != null ? own[c] : sugFor_(old.type, c, g); };
    const now = { name: old.name, type: old.type, place: old.place, welcome: old.welcome, cats: old.cats.join('、') };
    const names = { name: '名稱', type: '空間類型', place: '位置說明', welcome: '歡迎提示', cats: '問題選項' };
    if (base && base.tips) Object.keys(base.tips).slice(0, 12).forEach(function (c) { base['tip:' + c] = base.tips[c]; now['tip:' + c] = tipNow(c); names['tip:' + c] = (c || '共用') + '的排錯步驟'; });
    clash_(old.name, base, now, names, ['地點資料', '英文', '名稱']);
    // 沒有送來的欄位維持原樣
    const sent = Object.keys(now).filter(function (k) { return f[k] != null; });
    ['name', 'type', 'place', 'welcome', 'cats'].forEach(function (k) { if (f[k] == null) f[k] = now[k]; });
    const name = txt_(f.name, 20, '名稱', true);
    if (getRooms_().some(function (r) { return r.code !== code && r.name === name; })) throw new Error('已經有叫「' + name + '」的地點');
    const type = String(f.type || '').trim();
    if (type && ROOM_TYPES.indexOf(type) < 0) throw new Error('空間類型不正確');
    const cats = cats_(f.cats);
    if (f.tips && typeof f.tips !== 'object') throw new Error('提示格式不正確');
    const tipIn = f.tips ? cleanTips_(f.tips) : null; // 先檢查完再寫入
    const tips = tipIn || sent.indexOf('type') >= 0 || sent.indexOf('cats') >= 0 ? Object.assign({}, own, tipIn || {}) : null;
    if (f.en && typeof f.en === 'object') {
      const n0 = cats ? cats.split('、').length : 0;
      const ec0 = String(f.en.cats || '').split(/[、,，\n]/).map(function (x) { return x.trim(); }).filter(String);
      if (ec0.length && ec0.length !== n0) throw new Error('英文問題選項要和中文一樣是 ' + n0 + ' 個（目前 ' + ec0.length + ' 個），請用頓號「、」或逗號分隔');
      ['name', 'place', 'welcome', 'cats'].forEach(function (k) { if (String(f.en[k] || '').length > 600) throw new Error('英文內容太長'); });
    }
    const all = { '名稱': name, '空間類型': type, '位置說明': txt_(f.place, 40, '位置說明'), '歡迎提示': txt_(f.welcome, 120, '歡迎提示'), '問題選項': cats }, put = {};
    sent.forEach(function (k) { put[names[k]] = all[names[k]]; });
    const r = writeRoom_(code, put);
    const moved = r.name !== name ? caseRename_(r.name, plain_(f.name)) : 0;
    if (r.name !== name) { try { evRename_(r.name, plain_(f.name)); } catch (e) {} }
    saveRoomTips_(old.name, name, type, cats ? cats.split('、') : [], tips);
    if (f.en && typeof f.en === 'object') {
      const e = f.en, pairs = [];
      const plain = plain_;
      ['name', 'place', 'welcome'].forEach(function (k) { if (e[k] != null) pairs.push({ zh: plain(f[k]), en: e[k] }); });
      const zc = cats ? cats.split('、') : [];
      const ec = plain(e.cats) ? plain(e.cats).split(/[、,，\n]/).map(function (x) { return x.trim(); }).filter(String) : [];
      if (e.cats != null) zc.forEach(function (c, i) { pairs.push({ zh: c, en: ec[i] || '' }); });
      if (e.tips && typeof e.tips === 'object') Object.keys(e.tips).slice(0, 12).forEach(function (c) { const zh = tipIn && tipIn[c] != null ? tipIn[c] : tips ? tips[c] || sugFor_(type, c, g) : tipNow(c); if (zh) pairs.push({ zh: zh, en: e.tips[c] }); });
      const n = setTrPairs_(pairs);
      if (n) chg_(name, '英文', '', '修改 ' + n + ' 項');
    }
    clearCache_();
    const what = sent.filter(function (k) { return k !== 'name' && plain_(f[k]) !== plain_(now[k]); }).map(function (k) { return names[k]; }).concat(tipIn ? ['排錯步驟'] : []);
    if (sent.length || tipIn) chg_(name, '地點資料', r.name !== name ? '名稱：' + r.name : '', '已更新' + (what.length ? '：' + what.join('、') : '') + (r.name !== name ? '（新名稱：' + name + (moved ? '；' + moved + ' 筆舊紀錄一起改名' : '') + '）' : ''));
  }
}

// 設定頁「儲存」：一次送來所有改過的區塊，在同一次執行裡存完，回傳最新資料與各區塊的錯誤
function apiSaveSettings(key, p) {
  return withLock_(function () {
    checkAdmin_(key);
    p = p || {};
    const errors = {}, was = p.base || {}, wasR = was.rooms || {};
    _chgBuf = [];
    try {
      const run = function (k, fn) { try { const e = fn(); if (e) errors[k] = e; } catch (x) { errors[k] = String(x && x.message || x); } };
      if (p.look) run('look', function () { saveBrand_(p.look, was.look); });
      if (p.contact != null) run('contact', function () { saveContact_(p.contact, was.contact); });
      if (p.sec) run('sec', function () { return setSec_(p.sec, was.sec); });
      Object.keys(p.rooms || {}).slice(0, 40).forEach(function (code) { run('room:' + code, function () { saveRoom_(code, p.rooms[code], wasR[code]); }); });
    } finally { chgFlush_(); }
    clearCache_();
    return { admin: adminData_(), office: officeData_(), errors: errors };
  });
}

function apiSetRoomOn(key, code, on) {
  return withLock_(function () {
    checkAdmin_(key);
    if (!on && getState_(code).status === '求助中') throw new Error('這個地點正在求助中，請先處理完再停用');
    const r = writeRoom_(code, { '啟用': on ? '是' : '否' });
    chg_(r.name, '啟用', on ? '否' : '是', on ? '是' : '否');
    return adminData_();
  });
}

function apiAddRoom(key, name, type) {
  return withLock_(function () {
    checkAdmin_(key);
    name = txt_(name, 20, '名稱', true);
    type = String(type || '').trim();
    if (ROOM_TYPES.indexOf(type) < 0) throw new Error('請選擇空間類型');
    if (getRooms_().some(function (r) { return r.name === name; })) throw new Error('已經有叫「' + name + '」的地點');
    if (getRooms_().length >= 30) throw new Error('地點最多 30 個');
    const td = typeDef_(type);
    appendRoom_(book_().getSheetByName(SH.ROOM), name, td.welcome.replace(/^歡迎使用[^，]*/, '歡迎使用' + name), td.cats.join('、'), type);
    clearCache_();
    chg_(name, '新增地點', '', type);
    try { ensureStats_(true); } catch (e) {}
    return adminData_();
  });
}

function apiSetTeamsUrl(key, url) {
  return withLock_(function () {
    checkAdmin_(key);
    url = String(url || '').trim();
    if (url && !teamsUrlOk_(url)) throw new Error('這不是 Teams 工作流程的網址（應以 https:// 開頭，網域為 logic.azure.com 或 powerplatform.com）');
    if (url) propSet_('TEAMS_URL', url);
    else propDel_('TEAMS_URL');
    if (!url && teamsOn_(getSettings_().o)) setSetting_('Teams 通知', '關');
    chg_('全部', 'Teams 網址', '', url ? '已更新（…' + url.slice(-6) + '）' : '已移除');
    return officeData_();
  });
}
function apiSetTeams(key, on) {
  return withLock_(function () {
    checkAdmin_(key);
    if (on && !propGet_('TEAMS_URL')) throw new Error('請先貼上 Teams 工作流程的網址');
    const was = teamsOn_(getSettings_().o);
    if (was !== !!on) {
      setSetting_('Teams 通知', on ? '開' : '關');
      chg_('全部', 'Teams 通知', on ? '關' : '開', on ? '開' : '關');
    }
    return officeData_();
  });
}
function apiTestTeams(key) {
  checkAdmin_(key);
  const c = CacheService.getScriptCache();
  if (c.get('teamstest')) throw new Error('剛剛才測試過，請 10 秒後再試');
  try { c.put('teamstest', '1', 10); } catch (e) {}
  const r = postTeams_(teamsCard_('測試訊息', ['看到這則訊息，代表 Teams 通知設定成功。', '傳送時間：' + fmt_(new Date(), 'HH:mm')], false));
  if (!r.ok) throw new Error('傳送失敗：' + r.msg);
  return '已送出，請到 Teams 頻道確認';
}
// 在 Apps Script 編輯器執行一次，即可授權「連線到外部服務」（Teams 通知需要）
function authorize() { return MailApp.getRemainingDailyQuota() >= 0 && !!UrlFetchApp; }


/* ===================== 資料存取 ===================== */
// 速度重點：同一次執行只開一次試算表；設定與房間放快取（改試算表時自動清除）；狀態存在程式內部。

let _set = null, _rooms = null, _book = null, _locked = false;
const CACHE_KEY = 'cfg_v2', CACHE_SEC = 21600; // 6 小時；任何修改（辦公頁、試算表編輯）都會立刻清除

function book_() {
  if (_book) return _book;
  const id = propGet_('SSID');
  _book = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
  return _book;
}

// 直接修改試算表時，讓新設定立刻生效；在「房間」分頁新增一列只填名稱，會自動補上代碼與密碼
// 在試算表直接改「設定」「房間」「帳號」時，記到設定紀錄（密碼類只記有變更，不記內容）
function logSheetEdit_(e, sh) {
  try {
    const n = sh.getName();
    if ([SH.SET, SH.ROOM, SH.USER].indexOf(n) < 0 || e.range.getRow() < 2) return;
    let who = '';
    try { who = e.user && e.user.getEmail ? e.user.getEmail() : ''; } catch (x) {}
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const one = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
    const row = e.range.getRow(), col = e.range.getColumn();
    let scope, item;
    if (n === SH.SET) { scope = '全部'; item = String(sh.getRange(row, 1).getValue()); if (col !== 2) item += '（' + headKey_(head[col - 1]) + '）'; }
    else { scope = String(sh.getRange(row, n === SH.ROOM ? headMap_(head)['名稱'] + 1 : 1).getValue() || '第 ' + row + ' 列'); item = (n === SH.USER ? '帳號：' : '') + headKey_(head[col - 1] || ''); }
    if (!one) { chg_(scope, item + ' 等多格', '', '已修改 ' + e.range.getA1Notation(), '試算表', who); return; }
    const secret = /密碼|金鑰/.test(item);
    chg_(scope, item, secret ? '' : (e.oldValue == null ? '' : e.oldValue), secret ? '已變更' : (e.value == null ? '（清除）' : e.value), '試算表', who);
  } catch (x) {}
}

function onEdit(e) {
  // 只處理試算表真正的編輯事件；從網頁呼叫時 e 是普通物件，直接忽略
  if (!e || !e.range || typeof e.range.getSheet !== 'function') return;
  try { if (e.source) _book = e.source; } catch (x) {}
  try {
    const sh = e && e.range && e.range.getSheet();
    if (!sh) return;
    // 只有會影響網頁的分頁才清快取；在「求助紀錄」填處理說明之類的編輯，不用讓網頁重讀整份試算表
    if ([SH.SET, SH.ROOM, SH.USER, SH.TIPS, SH.TR].indexOf(sh.getName()) < 0) return;
    clearCache_();
    logSheetEdit_(e, sh);
    if (sh.getName() === SH.SET) return;
    if (sh.getName() !== SH.ROOM) return;
    const r0 = Math.max(2, e.range.getRow()), n = e.range.getLastRow() - r0 + 1;
    if (n < 1) return;
    const m = headMap_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
    const v = sh.getRange(r0, 1, n, sh.getLastColumn()).getValues();
    v.forEach(function (row, i) {
      if (!row[m['名稱']] || row[m['代碼']]) return;
      const at = function (k) { return sh.getRange(r0 + i, m[k] + 1); };
      at('代碼').setNumberFormat('@').setValue(rand_(10));
      if (m['啟用'] != null && !row[m['啟用']]) at('啟用').setValue('是');
      if (m['密碼模式'] != null && !row[m['密碼模式']]) at('密碼模式').setValue('全手動');
      if (m['密碼'] != null && !row[m['密碼']]) at('密碼').setNumberFormat('@').setValue(genPw_());
    });
  } catch (err) {}
}

/* ===================== 設定與快取 ===================== */

// 先把還沒寫出去的修改寫進試算表，再換版本號、清快取：別人正讀到一半的舊內容，版本號對不上就不會被存起來
function clearCache_() {
  _set = null; _rooms = null; _tr = null;
  flush_();
  try {
    const c = CacheService.getScriptCache();
    c.put('cfg_ver', Utilities.getUuid(), CACHE_SEC);
    c.removeAll([CACHE_KEY, 'usr_v1', 'tr_v1']);
  } catch (e) {}
}
function flush_() { if (_book) try { SpreadsheetApp.flush(); } catch (e) {} }
function cfgVer_() { try { return CacheService.getScriptCache().get('cfg_ver') || ''; } catch (e) { return ''; } }
function cfgPut_(key, val, ver) { if (cfgVer_() === ver) try { CacheService.getScriptCache().put(key, JSON.stringify(val), CACHE_SEC); } catch (e) {} }

function loadCfg_() {
  if (_set && _rooms) return;
  try {
    const hit = CacheService.getScriptCache().get(CACHE_KEY);
    if (hit) { const c = JSON.parse(hit); _set = c.set; _rooms = c.rooms; return; }
  } catch (e) {}
  const ver = cfgVer_(), b = book_();
  const v = b.getSheetByName(SH.SET).getDataRange().getValues();
  const o = {}, row = {};
  v.forEach(function (r, i) { if (r[0]) { o[r[0]] = r[1] instanceof Date ? dateStr_(r[1]) : r[1]; row[r[0]] = i + 1; } });
  _set = { o: o, row: row };
  const rv = b.getSheetByName(SH.ROOM).getDataRange().getValues();
  const m = headMap_(rv[0] || []);
  const g = function (r, k) { return m[k] == null ? '' : r[m[k]]; };
  const out = [];
  for (let i = 1; i < rv.length; i++) {
    const r = rv[i];
    const code = String(g(r, '代碼') || '').trim();
    if (!code) continue;
    out.push({
      code: code, name: String(g(r, '名稱') || '房間'), place: String(g(r, '位置說明') || ''),
      type: ROOM_TYPES.indexOf(String(g(r, '空間類型') || '').trim()) >= 0 ? String(g(r, '空間類型')).trim() : guessType_(g(r, '名稱')),
      enabled: String(g(r, '啟用') || '').trim() !== '否', welcome: String(g(r, '歡迎提示') || ''),
      cats: String(g(r, '問題選項') || '').split(/[、,，]/).map(function (x) { return x.trim(); }).filter(String),
      mode: MODES.indexOf(g(r, '密碼模式')) >= 0 ? g(r, '密碼模式') : '全手動', pw: normPw_(g(r, '密碼')), pwDate: dateStr_(g(r, '密碼日期')), row: i + 1
    });
  }
  _rooms = out;
  const tsh = b.getSheetByName(SH.TIPS);
  const tips = [];
  if (tsh && tsh.getLastRow() > 1) {
    tsh.getRange(2, 1, tsh.getLastRow() - 1, 3).getValues().forEach(function (r) {
      const text = String(r[2] || '').trim();
      if (text) tips.push({ room: String(r[0] || '').trim() || '全部', cat: String(r[1] || '').trim() || '全部', text: text });
    });
  }
  _set.tips = tips;
  cfgPut_(CACHE_KEY, { set: _set, rooms: _rooms }, ver);
}

function ensureTips_(book) {
  book = book || book_();
  let t = book.getSheetByName(SH.TIPS);
  if (!t) t = book.insertSheet(SH.TIPS);
  if (t.getLastRow() === 0) {
    t.appendRow(TIPS_HEAD);
    t.appendRow(['全部', '全部', '（範例，請改成實際內容）\n確認設備電源已開啟\n重新插拔連接線\n關機十秒後重新開機，再試一次']);
  }
  return t;
}

function selfOn_(o) { return String(o['自行排錯'] || '關').trim() === '開'; }

// 找最適合的提示：這個地點自訂的這類問題 > 試算表「全部」地點的這類問題 > 空間類型的建議
// > 這個地點自訂的通用提示 > 空間類型的通用建議 > 試算表「全部／全部」
function tipFor_(room, cat) {
  const own = ownTips_(room.name), g = globalTips_(), c = cat || '';
  const generic = own[''] || sugFor_(room.type, '', g);
  return c ? (own[c] || sugFor_(room.type, c, g) || generic) : generic;
}

function getSettings_() { loadCfg_(); return _set; }
function getRooms_() { loadCfg_(); return _rooms; }

// 系統後來新增的設定列，補列時一併寫入說明
const SET_DESC = {
  '再次提醒分鐘': '求助送出後，還沒有人按「我去處理」時，每隔這個時間再通知一次，直到有人接手；0～60 分鐘，0 代表不提醒',
  '休息日期': '國定假日、停止服務的日子，例如：2027-01-01、2027-02-05~2027-02-10。這些日子整天都不是服務時間；要先設定「服務時間」才有作用',
  '服務時間': '例如：週一至週五 08:00-17:00。不在服務時間時，手機頁改成顯示聯絡方式，不能送出求助；留白代表不限時間',
  'Teams 通知': '開：有人求助時發訊息到 Teams 頻道；關：不發（網址與開關都在辦公頁的設定）',
  '自行排錯': '開：送出求助前，先顯示「自行排錯」分頁的提示；關：直接送出（可在辦公頁的設定切換）',
  'Email 通知': '開：有人求助時寄信到「通知信箱」；關：不寄信，只在辦公頁顯示（可在辦公頁的設定切換）',
  '頁首 Logo': '頁首的中心 logo（淺色背景用）。可貼 Google 雲端硬碟分享連結（需設為知道連結的人可檢視）或圖片網址',
  '頁首 Logo（深色）': '深色模式用的 logo，留白則沿用淺色 logo',
  'Logo 連結': '點 logo 前往的網址，留白則不可點',
  '頁首文字': '顯示在 logo 旁的文字，例如中心名稱，可留白',
  '頁尾內容': '每行一段；網址與 Email 會自動變成連結，也可寫成 [顯示文字](網址)',
  '深色模式': '自動：跟隨手機或電腦設定；淺色、深色：固定使用',
  '背景色': '淺色模式的背景色，例如 #fafaf7',
  '背景色（深色）': '深色模式的背景色，例如 #121212'
};

// 一次寫入多個設定：只清一次快取，不會每寫一格就重讀整張表
function setSettings_(vals) {
  const keys = Object.keys(vals); if (!keys.length) return;
  const s = getSettings_();
  const sh = book_().getSheetByName(SH.SET);
  keys.forEach(function (k) {
    if (s.row[k]) sh.getRange(s.row[k], 2).setNumberFormat('@').setValue(vals[k]);
    else sh.appendRow([k, vals[k], SET_DESC[k] || '']);
  });
  clearCache_();
}
function setSetting_(k, val) {
  const s = getSettings_();
  const sh = book_().getSheetByName(SH.SET);
  if (s.row[k]) { sh.getRange(s.row[k], 2).setNumberFormat('@').setValue(val); }
  else { sh.appendRow([k, val, SET_DESC[k] || '']); }
  clearCache_();
}

function findRoom_(code) {
  if (!code) return null;
  return getRooms_().filter(function (r) { return r.code === String(code); })[0] || null;
}

// Properties 每日讀寫有額度（個人帳號 5 萬次），讀取一律先走快取；寫入時兩邊同步
const PC_SEC = 21600, PC_NULL = '\u0000';
let _pc = {}; // 同一次執行內讀過的值，不重複查快取
function propGet_(k) {
  if (Object.prototype.hasOwnProperty.call(_pc, k)) return _pc[k];
  const c = CacheService.getScriptCache();
  let v = null;
  try { v = c.get('p_' + k); } catch (e) {}
  if (v !== null) return (_pc[k] = v === PC_NULL ? null : v);
  v = PropertiesService.getScriptProperties().getProperty(k);
  try { c.put('p_' + k, v === null ? PC_NULL : v, PC_SEC); } catch (e) {}
  // 剛好有人在這一瞬間寫入時，上一行會用舊值蓋掉新值：再核對一次（登入憑證 T_ 只寫一次，不用核對）
  if (k.indexOf('T_') !== 0) {
    const v2 = PropertiesService.getScriptProperties().getProperty(k);
    if (v2 !== v) { v = v2; try { c.put('p_' + k, v === null ? PC_NULL : v, PC_SEC); } catch (e) {} }
  }
  return (_pc[k] = v);
}
// 一次從快取讀多個（每個地點的狀態），比逐一讀快
function propPrefetch_(keys) {
  const need = keys.filter(function (k) { return !Object.prototype.hasOwnProperty.call(_pc, k); });
  if (!need.length) return;
  try {
    const got = CacheService.getScriptCache().getAll(need.map(function (k) { return 'p_' + k; }));
    need.forEach(function (k) { const v = got['p_' + k]; if (v != null) _pc[k] = v === PC_NULL ? null : v; });
  } catch (e) {}
}
function propDel_(k) {
  _pc[k] = null;
  PropertiesService.getScriptProperties().deleteProperty(k);
  try { CacheService.getScriptCache().remove('p_' + k); } catch (e) {}
}
function propSet_(k, v) {
  _pc[k] = v;
  PropertiesService.getScriptProperties().setProperty(k, v);
  const c = CacheService.getScriptCache();
  try { c.put('p_' + k, v, PC_SEC); } catch (e) { try { c.remove('p_' + k); } catch (e2) {} } // 寫快取失敗就清掉，避免讀到舊值
}

function getState_(code) {
  try {
    const s = JSON.parse(propGet_('S_' + code) || 'null');
    if (s) return s;
  } catch (e) {}
  return { status: '待機', start: 0, cat: '', end: 0, endBy: '' };
}

function putState_(code, st) {
  propSet_('S_' + code, JSON.stringify(st));
}

function withLock_(fn) {
  if (_locked) return fn();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  _locked = true;
  try { return fn(); } finally { flush_(); _locked = false; lock.releaseLock(); } // 先把試算表寫完再放行，下一個人才不會讀到舊資料
}

/* ===================== 小工具 ===================== */

function normPw_(v) {
  let s = String(v == null ? '' : v).trim();
  if (/^\d{1,4}$/.test(s)) s = s.padStart(4, '0');
  return s;
}
function dateStr_(v) { return v instanceof Date ? fmt_(v, 'yyyy-MM-dd') : String(v || ''); }
function today_() { return fmt_(new Date(), 'yyyy-MM-dd'); }
// 大量資料用的快速版（台灣固定 UTC+8，不必每筆呼叫 Google 的日期服務）：回傳 yyyy-MM-dd HH:mm
function fastTime_(d) { return isNaN(d.getTime()) ? '' : new Date(d.getTime() + 288e5).toISOString().slice(0, 16).replace('T', ' '); }
function fmt_(d, f) { return Utilities.formatDate(d, TZ, f); }
// 密碼學等級亂數：取 UUID（Google 端的安全亂數）再做 SHA-256，逐位元組取用並去除偏差
function randBytes_() {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid()).map(function (b) { return b & 255; });
}
function randInt_(max) { // 0 ～ max-1，max ≤ 65536
  const lim = Math.floor(65536 / max) * max;
  while (true) {
    const b = randBytes_();
    for (let i = 0; i + 1 < b.length; i += 2) { const x = b[i] * 256 + b[i + 1]; if (x < lim) return x % max; }
  }
}
function rand_(n) {
  const c = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789'; // 56 字
  let s = '';
  while (s.length < n) {
    const b = randBytes_();
    for (let i = 0; i < b.length && s.length < n; i++) if (b[i] < 224) s += c.charAt(b[i] % 56);
  }
  return s;
}

return{onOpen,setup,tidySheets,appendRoom_,ensureRoomCol_,headKey_,headMap_,tidy_,roomRules_,trimRows_,tidySettings_,styleSheet_,protectCols_,pageHtml_,doGet,jsonSafe_,escHtml_,msgFoot_,msgPage_,apiRoom,checkWaiting,sweepAll_,sweepNeed_,sweep_,apiVerify,apiHelp,apiRecat,apiSolved,apiCancel,devId_,roomView_,parseHours_,hm_,hoursStr_,parseOff_,offStr_,isOff_,hours_,closedInfo_,etaFor_,endHelp_,apiOffice,sameCase_,apiResolve,apiGo,apiUngo,goLog_,goTeams_,apiSetLinked,apiSetMode,apiSetManual,apiGenerate,apiSetSec,secVal_,setSec_,baseUrl_,apiShare,apiSetSelf,apiSetMail,apiResetSec,officeData_,withErr_,isLinked_,currentPw_,targetCfg_,writeTarget_,ensureAuto_,labelOf_,secret_,makeToken_,lockInfo_,saveLock_,secLeft_,genPw_,weakPw_,getSec_,users_,readUsers_,findUser_,pwHash_,pwOk_,setUserPw_,sameStr_,apiLogin,apiLogout,cleanSessions_,checkKey_,checkAdmin_,addAccount,resetAccountPw,accountDialog_,menuSaveAccount,ensureUserSheet_,tidyUsers_,sheetOf_,cell_,log_,evAdd_,evClean_,events_,migrateLog_,chg_,chgFlush_,caseId_,durTxt_,caseAdd_,later_,caseRowOr_,caseRow_,caseEnd_,caseCat_,caseGo_,caseNote_,evRename_,caseRename_,goCols_,ensureStats_,apiStats,clearPlan_,apiClearPreview,apiClearCases,apiStatsRows,statsArgs_,statsRecs_,statsWin_,yearBack_,dayAdd_,statsCalc_,migrate_,parseTime_,mailOn_,notify_,teamsOn_,teamsUrlOk_,teamsCard_,postTeams_,notifyTeams_,teamsView_,guessType_,typeDef_,globalTips_,sugFor_,ownTips_,trSheet_,trDict_,trClear_,en_,apiTranslate,trFlush_,enRich_,roomEn_,brandEn_,trUsed_,trList_,apiTr,setTrPairs_,apiSaveTr,trInfo_,footEn_,tidyTr_,imgUrl_,color_,brand_,adminData_,adminTr_,adminBase_,apiAdmin,txt_,link_,apiSaveBrand,saveBrand_,apiSaveContact,saveContact_,writeRoom_,cats_,cleanTips_,saveRoomTips_,plain_,clash_,lastBy_,apiSaveRoom,saveRoom_,apiSaveSettings,apiSetRoomOn,apiAddRoom,apiSetTeamsUrl,apiSetTeams,apiTestTeams,authorize,book_,logSheetEdit_,onEdit,clearCache_,flush_,cfgVer_,cfgPut_,loadCfg_,ensureTips_,selfOn_,tipFor_,getSettings_,getRooms_,setSettings_,setSetting_,findRoom_,propGet_,propPrefetch_,propDel_,propSet_,getState_,putState_,withLock_,normPw_,dateStr_,today_,fastTime_,fmt_,randBytes_,randInt_,rand_}};
