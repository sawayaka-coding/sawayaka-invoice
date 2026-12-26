/**
 * さわやか請求書 Webシステム（Google Apps Script）
 *
 * データはすべて Google Drive 上のスプレッドシート「さわやか請求書データ」に保存します。
 * 初回は Apps Script エディタで setup() を1回実行してください（README参照）。
 */

// ===== 定数 =====
var APP_NAME = 'さわやか請求書';
var DATA_FILE_NAME = 'さわやか請求書データ';
var PDF_FOLDER_NAME = 'さわやか請求書PDF';
var PROP_SS_ID = 'SPREADSHEET_ID';
var PROP_PDF_FOLDER_ID = 'PDF_FOLDER_ID';

var STATUS = {
  DRAFT: '入力中',
  ISSUED: '発行済み',
  PAID: '入金済み',
  CANCELED: '取消'
};
var STATUS_LIST = [STATUS.DRAFT, STATUS.ISSUED, STATUS.PAID, STATUS.CANCELED];

// シート定義（列の順番＝見出し）
var SHEETS = {
  settings: {
    name: '自社情報',
    headers: ['項目', '値', '説明']
  },
  customers: {
    name: '顧客マスタ',
    key: '顧客コード',
    headers: ['顧客コード', '顧客名', '敬称', '既定件名', '郵便番号', '住所1', '住所2', '部署', '担当者', '電話', 'FAX', 'メール', '締日', '支払条件', '備考', '有効', '税区分']
  },
  items: {
    name: '品目マスタ',
    key: '品目コード',
    headers: ['品目コード', '品名', '規格', '単位', '単価', '税率', '分類', '備考', '有効']
  },
  invoices: {
    name: '請求書',
    key: '請求番号',
    headers: ['請求番号', '請求日', '顧客コード', '顧客名', '敬称', '件名', '支払期限', '状況', '税抜合計', '消費税', '請求金額', '備考', 'コピー元', 'PDFファイルID', '作成日時', '更新日時', '更新者', '送信日時', '送信先']
  },
  lines: {
    name: '請求明細',
    headers: ['請求番号', '行', '日付', '品目コード', '品名', '規格', '数量', '単位', '単価', '金額', '税率', '備考', '税区分']
  }
};

// 税区分：単価・金額が税抜か税込か。空欄（以前からの顧客・明細）は税抜として扱う
var TAX_EXCL = '税抜';
var TAX_INCL = '税込';

var DEFAULT_SETTINGS = [
  ['会社名', '', '請求書の発行元として表紙に表示'],
  ['郵便番号', '', ''],
  ['住所', '', '1行目'],
  ['住所2', '', '2行目（ビル名など）'],
  ['電話', '', ''],
  ['FAX', '', ''],
  ['メール', '', ''],
  ['登録番号', '', '適格請求書発行事業者の登録番号（T＋13桁）'],
  ['振込案内文', 'お支払いは、下記口座にお振込いただきますようお願い申し上げます。', ''],
  ['振込先', '', '銀行名・口座番号・口座名義（改行して複数行で入力）'],
  ['標準税率', '10', '品目に税率がない場合に使用（%）'],
  ['端数処理', '四捨五入', '消費税の端数：四捨五入／切り捨て／切り上げ（これまでのExcelは四捨五入表示）'],
  ['開始請求番号', '1001', '最初の請求書の番号。以降は1ずつ増えます'],
  ['請求番号接頭辞', '', '請求番号の先頭につける文字（通常は空欄）'],
  ['支払期限日数', '', '空欄なら支払期限を入れない。数字なら請求日からの日数、「翌月末」も可'],
  ['請求書タイトル', '請求書', ''],
  ['挨拶文', '下記の通りご請求申し上げます', ''],
  ['メール送信元', '', '送信元アドレス。空欄なら setup したGmailから送信。別アドレスはGmailの「他のメールアドレスを追加」で登録が必要'],
  ['メール送信者名', '', 'メールの差出人に表示する名前（空欄なら会社名）'],
  ['メール返信先', '', '返信を受け取るアドレス（空欄なら送信したGmail）'],
  ['メールCC', '', '控えとして毎回CCに入れるアドレス（複数はカンマ区切り）'],
  ['メール件名', '請求書送付のご案内（{件名}／請求番号 {請求番号}）【{会社名}】', '使える差し込み：{顧客名}{担当者}{件名}{請求番号}{請求日}{請求金額}{支払期限}{会社名}{会社住所}{会社連絡先}'],
  ['メール本文', '{顧客名}\n{担当者}様\n\nいつも大変お世話になっております。\n{会社名}でございます。\n\n{件名}の請求書をお送りいたします。\n添付のPDFファイルをご確認くださいますよう、お願い申し上げます。\n\n・請求番号：{請求番号}\n・請求日：{請求日}\n・ご請求金額：{請求金額}円（税込）\n\nご不明な点がございましたら、お気軽にお問い合わせください。\n今後ともよろしくお願い申し上げます。\n\n――――――――――――――――\n{会社名}\n{会社住所}\n{会社連絡先}\n――――――――――――――――', '差し込みは件名と同じ。値が空になる行（担当者・支払期限など）は自動で省きます'],
];

// ===== Web画面 =====
function doGet(e) {
  var params = (e && e.parameter) || {};
  if (params.view === 'print' && params.id) {
    try {
      requireLogin_(params.t);
    } catch (err) {
      return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">ログインの有効期限が切れています。請求書の画面に戻って、もう一度ログインしてください。</p>')
        .setTitle(APP_NAME).addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    var t = HtmlService.createTemplateFromFile('Print');
    t.data = buildPrintData_(params.id);
    t.autoPrint = params.autoprint === '1';
    t.forPdf = false;
    t.standalone = false;
    t.appUrl = ScriptApp.getService().getUrl();
    return t.evaluate()
      .setTitle('請求書 ' + params.id)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  var tpl = HtmlService.createTemplateFromFile('Index');
  tpl.appUrl = ScriptApp.getService().getUrl();
  return tpl.evaluate()
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ===== 初期設定 =====
/** 初回に1回だけ実行：データ用スプレッドシートとPDFフォルダを作成します。 */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var ss = null;
  var id = props.getProperty(PROP_SS_ID);
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create(DATA_FILE_NAME);
    props.setProperty(PROP_SS_ID, ss.getId());
  }
  Object.keys(SHEETS).forEach(function (k) { ensureSheet_(ss, SHEETS[k]); });
  var def = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  // 自社情報：足りない項目だけ追加（入力済みの値は変えない）
  var st = ss.getSheetByName(SHEETS.settings.name);
  var have = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
  var add = DEFAULT_SETTINGS.filter(function (r) { return have.indexOf(r[0]) < 0; });
  if (add.length) st.getRange(st.getLastRow() + 1, 1, add.length, 3).setValues(add);
  getPdfFolder_();
  Logger.log('データファイル: ' + ss.getUrl());
  return ss.getUrl();
}

function ensureSheet_(ss, def) {
  var sh = ss.getSheetByName(def.name);
  if (!sh) sh = ss.insertSheet(def.name);
  var cur = sh.getLastColumn() > 0 ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  // 足りない列を右に追加（既存データは壊さない）
  def.headers.forEach(function (h) {
    if (cur.indexOf(h) < 0) {
      cur.push(h);
      sh.getRange(1, cur.length).setValue(h);
    }
  });
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cur.length).setFontWeight('bold').setBackground('#e8f4ea');
  return sh;
}

/** 見出しが足りないときだけ、右端に列を追加する（setup をやり直さなくても新しい項目を保存できるように） */
function ensureColumns_(def) {
  var cur = headers_(sheet_(def));
  if (def.headers.some(function (h) { return cur.indexOf(h) < 0; })) ensureSheet_(getSs_(), def);
}

function getSs_() {
  var id = PropertiesService.getScriptProperties().getProperty(PROP_SS_ID);
  if (!id) throw new Error('初期設定がまだです。Apps Scriptエディタで setup を実行してください。');
  return SpreadsheetApp.openById(id);
}

function getPdfFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP_PDF_FOLDER_ID);
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) { /* 作り直す */ }
  }
  var it = DriveApp.getFoldersByName(PDF_FOLDER_NAME);
  var f = it.hasNext() ? it.next() : DriveApp.createFolder(PDF_FOLDER_NAME);
  props.setProperty(PROP_PDF_FOLDER_ID, f.getId());
  return f;
}

// ===== ログイン（アプリ内パスワード） =====
/*
 * Webアプリは「自分（データの持ち主）として実行／全員がアクセス可」で公開し、
 * 画面を開いた人には共通パスワードを入力してもらいます。
 * パスワードは Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」に
 *   プロパティ：PASSWORD　値：好きなパスワード
 * を追加すると設定・変更できます（次のアクセス時に暗号化して保存し、元の文字は消します）。
 */
var PROP_PW_PLAIN = 'PASSWORD';
var PROP_PW_HASH = 'PASSWORD_HASH';
var PROP_PW_SALT = 'PASSWORD_SALT';
var PROP_PW_VER = 'PASSWORD_VERSION';
var PROP_TOKENS = 'LOGIN_TOKENS';
var LOGIN_DAYS = 30;          // ログインを保持する日数
var MAX_FAILS = 10;           // 連続失敗の上限
var LOCK_MINUTES = 15;        // 上限を超えたら待つ時間

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

/** スクリプトプロパティに PASSWORD があれば、ハッシュにして保存し直す（パスワード変更時は全員ログアウト） */
function migratePassword_() {
  var props = PropertiesService.getScriptProperties();
  var plain = props.getProperty(PROP_PW_PLAIN);
  if (plain === null || plain === '') return;
  var salt = Utilities.getUuid();
  props.setProperty(PROP_PW_SALT, salt);
  props.setProperty(PROP_PW_HASH, sha256_(salt + ':' + plain));
  props.setProperty(PROP_PW_VER, String(Date.now()));
  props.deleteProperty(PROP_TOKENS);
  props.deleteProperty(PROP_PW_PLAIN);
}

function loadTokens_() {
  var raw = PropertiesService.getScriptProperties().getProperty(PROP_TOKENS);
  var map = raw ? JSON.parse(raw) : {};
  var now = Date.now(), changed = false;
  Object.keys(map).forEach(function (k) { if (map[k] < now) { delete map[k]; changed = true; } });
  return { map: map, changed: changed };
}

function saveTokens_(map) {
  PropertiesService.getScriptProperties().setProperty(PROP_TOKENS, JSON.stringify(map));
}

/** ログイン：正しければトークン（合言葉）を返す */
function login(password) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    migratePassword_();
    var props = PropertiesService.getScriptProperties();
    var hash = props.getProperty(PROP_PW_HASH), salt = props.getProperty(PROP_PW_SALT);
    if (!hash) throw new Error('パスワードがまだ設定されていません。管理者に設定を依頼してください。');
    var cache = CacheService.getScriptCache();
    var fails = Number(cache.get('LOGIN_FAILS') || 0);
    if (fails >= MAX_FAILS) throw new Error('パスワードの間違いが続いたため、しばらく（' + LOCK_MINUTES + '分）ログインできません。');
    if (sha256_(salt + ':' + String(password || '')) !== hash) {
      cache.put('LOGIN_FAILS', String(fails + 1), LOCK_MINUTES * 60);
      Utilities.sleep(800);
      throw new Error('パスワードが違います。');
    }
    cache.remove('LOGIN_FAILS');
    var t = loadTokens_();
    var token = Utilities.getUuid() + Utilities.getUuid();
    t.map[token] = Date.now() + LOGIN_DAYS * 24 * 3600 * 1000;
    saveTokens_(t.map);
    return token;
  } finally {
    lock.releaseLock();
  }
}

function logout(token) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var t = loadTokens_();
    delete t.map[token];
    saveTokens_(t.map);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** トークンの確認（すべてのデータ操作の前に呼ぶ） */
function requireLogin_(token) {
  migratePassword_();
  var t = loadTokens_();
  if (t.changed) saveTokens_(t.map);
  if (!token || !t.map[token]) {
    var e = new Error('LOGIN_REQUIRED');
    throw e;
  }
}

/** 画面から呼べる処理の一覧 */
var API_ = {
  bootstrap: function () { return apiBootstrap_(); },
  getSettings: function () { return apiGetSettings_(); },
  saveSettings: function (rows) { return apiSaveSettings_(rows); },
  listMaster: function (kind) { return apiListMaster_(kind); },
  saveMaster: function (kind, obj) { return apiSaveMaster_(kind, obj); },
  deleteMaster: function (kind, key) { return apiDeleteMaster_(kind, key); },
  importMaster: function (kind, rows) { return apiImportMaster_(kind, rows); },
  listInvoices: function (f) { return apiListInvoices_(f); },
  getInvoice: function (no) { return apiGetInvoice_(no); },
  saveInvoice: function (inv) { return apiSaveInvoice_(inv); },
  setStatus: function (no, st) { return apiSetStatus_(no, st); },
  copyInvoice: function (no) { return apiCopyInvoice_(no); },
  deleteInvoice: function (no) { return apiDeleteInvoice_(no); },
  makePdf: function (no) { return apiMakePdf_(no); },
  mailDraft: function (no) { return apiMailDraft_(no); },
  sendMail: function (no, m) { return apiSendMail_(no, m); },
  calcDueDate: function (d) { return apiCalcDueDate_(d); },
  printHtml: function (no) { return apiPrintHtml_(no); },
  exportLines: function (f) { return apiExportLines_(f); }
};

/** 画面からの呼び出し口：api(トークン, 処理名, 引数の配列) */
function api(token, name, args) {
  requireLogin_(token);
  var fn = API_[name];
  if (!fn) throw new Error('不明な処理: ' + name);
  return fn.apply(null, args || []);
}

/**
 * GitHub Pages など外部に置いた画面からの呼び出し口（POST、本文はJSON文字列）
 * { action: 'login', password } / { action: 'logout', token } / { action: 'api', token, name, args }
 * 返り値： { ok: true, result } または { ok: false, error }
 */
function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var result;
    if (req.action === 'login') result = login(req.password);
    else if (req.action === 'logout') result = logout(req.token);
    else if (req.action === 'api') result = api(req.token, req.name, req.args);
    else throw new Error('不明な要求です。');
    out = { ok: true, result: result };
  } catch (err) {
    out = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function userLabel_() {
  try { return userLabel_() || ''; } catch (err) { return ''; }
}

// ===== シート読み書きの共通処理 =====
function sheet_(def) {
  var sh = getSs_().getSheetByName(def.name);
  if (!sh) throw new Error('シート「' + def.name + '」がありません。setup を実行してください。');
  return sh;
}

function readAll_(def) {
  var sh = sheet_(def);
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2) return [];
  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var head = values.shift();
  return values
    .filter(function (r) { return r.join('') !== ''; })
    .map(function (r) {
      var o = {};
      head.forEach(function (h, i) { if (h) o[h] = normalizeCell_(r[i]); });
      return o;
    });
}

function normalizeCell_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  return v;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
}

var TEXT_COLS = ['顧客コード', '品目コード', '請求番号', 'コピー元', '郵便番号', '電話', 'FAX', '登録番号', '作成日時', '更新日時'];

function toRow_(head, obj) {
  return head.map(function (h) {
    var v = obj[h];
    if (v === undefined || v === null) return '';
    // 先頭の0が消えたり日付に変換されたりしないよう、文字列として書き込む
    if (TEXT_COLS.indexOf(h) >= 0 && String(v) !== '') return "'" + String(v).replace(/^'/, '');
    return v;
  });
}

/** key 列で行を探して上書き、無ければ追加 */
function upsert_(def, obj) {
  var sh = sheet_(def);
  var head = headers_(sh);
  var keyCol = head.indexOf(def.key);
  var key = String(obj[def.key] || '').trim();
  if (!key) throw new Error(def.key + 'を入力してください。');
  var rowIdx = findRow_(sh, keyCol, key);
  var row = toRow_(head, obj);
  if (rowIdx > 0) sh.getRange(rowIdx, 1, 1, head.length).setValues([row]);
  else sh.appendRow(row);
}

function findRow_(sh, keyCol, key) {
  var n = sh.getLastRow();
  if (n < 2) return -1;
  var col = sh.getRange(2, keyCol + 1, n - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) {
    if (String(col[i][0]) === String(key)) return i + 2;
  }
  return -1;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function isActive_(v) {
  return !(v === false || v === 'FALSE' || v === '無効' || v === '×' || v === 0 || v === '0');
}

// ===== 自社情報 =====
function getSettingsMap_() {
  var id = PropertiesService.getScriptProperties().getProperty(PROP_SS_ID);
  if (!id) return {};
  var rows = readAll_(SHEETS.settings);
  var m = {};
  rows.forEach(function (r) { m[r['項目']] = r['値']; });
  return m;
}

function apiGetSettings_() {
  ensureSettings_();
  return readAll_(SHEETS.settings);
}

/** 自社情報に新しく増えた項目（メール設定など）を追加する。入力済みの値は変えない */
function ensureSettings_() {
  var st = sheet_(SHEETS.settings);
  var have = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
  var add = DEFAULT_SETTINGS.filter(function (r) { return have.indexOf(r[0]) < 0; });
  if (add.length) st.getRange(st.getLastRow() + 1, 1, add.length, 3).setValues(add);
  // メールの定型文が空欄なら、ひな形を入れる
  var n = st.getLastRow();
  if (n > 1) {
    var vals = st.getRange(2, 1, n - 1, 2).getValues();
    vals.forEach(function (r, i) {
      if ((r[0] === 'メール件名' || r[0] === 'メール本文') && (String(r[1]).trim() === '' || OLD_MAIL_TEMPLATES_.indexOf(String(r[1])) >= 0)) {
        st.getRange(i + 2, 2).setValue(MAIL_DEFAULTS_[r[0]]);
      }
    });
  }
}

function apiSaveSettings_(rows) {
  return withLock_(function () {
    var sh = sheet_(SHEETS.settings);
    var n = sh.getLastRow();
    if (n > 1) sh.getRange(2, 1, n - 1, 3).clearContent();
    var vals = rows.map(function (r) { return [r['項目'], r['値'], r['説明'] || '']; });
    if (vals.length) sh.getRange(2, 1, vals.length, 3).setValues(vals);
    return true;
  });
}

// ===== 起動時にまとめて読む =====
function apiBootstrap_() {
  return {
    user: userLabel_(),
    statuses: STATUS_LIST,
    settings: getSettingsMap_(),
    customers: readAll_(SHEETS.customers),
    items: readAll_(SHEETS.items),
    dataUrl: getSs_().getUrl(),
    features: { taxIncl: printSupportsTaxIncl_() }
  };
}

/**
 * 税込入力を画面に出してよいか。Print.html の貼り替えを忘れたまま使うと、
 * 税込の金額が「税抜」と印刷されてしまうため、対応版の Print.html があるときだけ有効にする。
 */
function printSupportsTaxIncl_() {
  try {
    return HtmlService.createTemplateFromFile('Print').getRawContent().indexOf('calc.mode') >= 0;
  } catch (err) { return false; }
}

// ===== 顧客マスタ・品目マスタ =====
function apiListMaster_(kind) {
  return readAll_(masterDef_(kind));
}

function apiSaveMaster_(kind, obj) {
  var def = masterDef_(kind);
  return withLock_(function () {
    if (!String(obj[def.key] || '').trim()) obj[def.key] = nextCode_(def, kind === 'customers' ? 'C' : 'I');
    if (kind === 'items') {
      if (!String(obj['品名'] || '').trim()) throw new Error('品名を入力してください。');
      obj['単価'] = toNum_(obj['単価']);
    } else if (!String(obj['顧客名'] || '').trim()) {
      throw new Error('顧客名を入力してください。');
    }
    if (obj['有効'] === undefined || obj['有効'] === '') obj['有効'] = '有効';
    if (kind === 'customers') prepareCustomerTax_(obj, readAll_(def));
    upsert_(def, obj);
    return readAll_(def);
  });
}

/** 顧客の税区分：項目ごと送られてこないとき（古い画面・列のない貼り付け）は登録済みの値を残す */
function prepareCustomerTax_(obj, existing) {
  if (obj['税区分'] === undefined) {
    var old = existing.filter(function (r) { return String(r['顧客コード']) === String(obj['顧客コード']); })[0];
    obj['税区分'] = (old && old['税区分']) || '';
  }
  if (obj['税区分'] !== '') obj['税区分'] = taxClass_(obj['税区分']);
  if (obj['税区分'] === TAX_INCL) ensureColumns_(SHEETS.customers);
}

function apiDeleteMaster_(kind, key) {
  var def = masterDef_(kind);
  return withLock_(function () {
    var sh = sheet_(def);
    var r = findRow_(sh, headers_(sh).indexOf(def.key), key);
    if (r > 0) sh.deleteRow(r);
    return readAll_(def);
  });
}

function nameKey_(kind, r) {
  if (kind === 'items') return String(r['品名'] || '').trim() + '|' + String(r['規格'] || '').trim();
  return String(r['顧客名'] || '').trim() + '|' + String(r['既定件名'] || '').trim();
}

function masterDef_(kind) {
  if (kind === 'customers') return SHEETS.customers;
  if (kind === 'items') return SHEETS.items;
  throw new Error('不明なマスタ: ' + kind);
}

function nextCode_(def, prefix) {
  var max = 0;
  readAll_(def).forEach(function (r) {
    var m = String(r[def.key]).match(/(\d+)$/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return prefix + ('0000' + (max + 1)).slice(-4);
}

// ===== 請求書 =====
function apiListInvoices_(filter) {
  filter = filter || {};
  var list = readAll_(SHEETS.invoices);
  if (filter.status) list = list.filter(function (r) { return r['状況'] === filter.status; });
  if (filter.customer) list = list.filter(function (r) { return r['顧客コード'] === filter.customer; });
  if (filter.from) list = list.filter(function (r) { return String(r['請求日']) >= filter.from; });
  if (filter.to) list = list.filter(function (r) { return String(r['請求日']) <= filter.to; });
  if (filter.q) {
    var q = String(filter.q).toLowerCase();
    list = list.filter(function (r) {
      return [r['請求番号'], r['顧客名'], r['件名'], r['備考']].join(' ').toLowerCase().indexOf(q) >= 0;
    });
  }
  list.sort(function (a, b) {
    return String(b['請求日']).localeCompare(String(a['請求日'])) ||
      String(b['請求番号']).localeCompare(String(a['請求番号']));
  });
  return list;
}

function apiGetInvoice_(no) {
  var inv = readAll_(SHEETS.invoices).filter(function (r) { return String(r['請求番号']) === String(no); })[0];
  if (!inv) throw new Error('請求書 ' + no + ' が見つかりません。');
  inv.lines = readLines_(no);
  return inv;
}

function readLines_(no) {
  return readAll_(SHEETS.lines)
    .filter(function (r) { return String(r['請求番号']) === String(no); })
    .sort(function (a, b) { return toNum_(a['行']) - toNum_(b['行']); });
}

/**
 * 請求書の保存（新規・更新）。
 * inv: { 請求番号?, 請求日, 顧客コード, 件名, 支払期限, 状況, 備考, lines:[{日付,品目コード,品名,規格,数量,単位,単価,税率,税区分,備考}] }
 */
function apiSaveInvoice_(inv) {
  return withLock_(function () {
    var isNew = !inv['請求番号'];
    var old = null;
    if (!isNew) {
      old = readAll_(SHEETS.invoices).filter(function (r) { return String(r['請求番号']) === String(inv['請求番号']); })[0];
      if (old && old['状況'] !== STATUS.DRAFT && inv._force !== true) {
        throw new Error('「' + old['状況'] + '」の請求書は編集できません。状況を「入力中」に戻してから編集してください。');
      }
    }
    if (!inv['請求日']) throw new Error('請求日を入力してください。');
    if (!inv['顧客コード']) throw new Error('顧客を選んでください。');

    var cust = readAll_(SHEETS.customers).filter(function (c) { return c['顧客コード'] === inv['顧客コード']; })[0];
    if (!cust) throw new Error('顧客コード ' + inv['顧客コード'] + ' がマスタにありません。');

    var settings = getSettingsMap_();
    var lines = (inv.lines || []).filter(function (l) {
      return String(l['品名'] || '').trim() !== '' || toNum_(l['金額']) !== 0 || toNum_(l['単価']) !== 0;
    });
    // 税区分を知らない古い画面から保存すると、税込の明細が税抜に変わってしまうので止める
    if (old && lines.some(function (l) { return l['税区分'] === undefined; }) && readLines_(inv['請求番号']).some(isIncl_)) {
      throw new Error('画面が古いため保存できません。ページを再読み込みしてから、もう一度入力してください。');
    }
    var calc = calcTotals_(lines, settings);
    if (calc.lines.some(isIncl_)) ensureColumns_(SHEETS.lines);

    if (isNew) inv['請求番号'] = nextInvoiceNo_(inv['請求日'], settings);
    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
    var rec = {
      '請求番号': inv['請求番号'],
      '請求日': inv['請求日'],
      '顧客コード': cust['顧客コード'],
      '顧客名': cust['顧客名'],
      '敬称': cust['敬称'] || '御中',
      '件名': inv['件名'] || '',
      '支払期限': inv['支払期限'] || '',
      '状況': inv['状況'] || STATUS.DRAFT,
      '税抜合計': calc.subtotal,
      '消費税': calc.tax,
      '請求金額': calc.total,
      '備考': inv['備考'] || '',
      'コピー元': inv['コピー元'] || (old ? old['コピー元'] : ''),
      'PDFファイルID': old ? old['PDFファイルID'] : '',
      '作成日時': old ? old['作成日時'] : now,
      '更新日時': now,
      '更新者': userLabel_(),
      '送信日時': old ? old['送信日時'] : '',
      '送信先': old ? old['送信先'] : ''
    };
    upsert_(SHEETS.invoices, rec);
    writeLines_(rec['請求番号'], calc.lines);
    var saved = apiGetInvoice_(rec['請求番号']);
    return saved;
  });
}

function writeLines_(no, lines) {
  var sh = sheet_(SHEETS.lines);
  var head = headers_(sh);
  var keyCol = head.indexOf('請求番号');
  // 既存行を下から削除
  var n = sh.getLastRow();
  if (n >= 2) {
    var keys = sh.getRange(2, keyCol + 1, n - 1, 1).getValues();
    for (var i = keys.length - 1; i >= 0; i--) {
      if (String(keys[i][0]) === String(no)) sh.deleteRow(i + 2);
    }
  }
  if (!lines.length) return;
  var rows = lines.map(function (l, i) {
    var o = {};
    Object.keys(l).forEach(function (k) { o[k] = l[k]; });
    o['請求番号'] = no;
    o['行'] = i + 1;
    return toRow_(head, o);
  });
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, head.length).setValues(rows);
}

function taxClass_(v) { return String(v || '').trim() === TAX_INCL ? TAX_INCL : TAX_EXCL; }
function isIncl_(l) { return taxClass_(l['税区分']) === TAX_INCL; }

/** 税抜金額を税込に換算（円未満四捨五入。値引きなどのマイナスも同じ幅で丸める） */
function toIncl_(amount, rate) {
  var v = Math.round(Math.abs(amount) * (100 + rate) / 100);
  return amount < 0 ? -v : v;
}

/**
 * 金額・消費税の計算（適格請求書：税率ごとに合計して1回だけ端数処理）
 * - 税抜の行だけ：税抜合計 × 税率 で消費税を計算する（mode: 'excl'）
 * - 税込の行がある：税抜の行を税込に換算して全行を税込にそろえ、税率ごとの税込合計から
 *   消費税を逆算する。請求金額は税込合計のまま（mode: 全行税込 'incl'／混在 'mixed'）
 * 画面側（Index.html の calcTotals）と同じ計算にすること。
 */
function calcTotals_(lines, settings) {
  var defRate = toNum_(settings['標準税率'] || 10);
  var byRate = {};
  var inclCount = lines.filter(isIncl_).length;
  var mode = !inclCount ? 'excl' : inclCount === lines.length ? 'incl' : 'mixed';
  var out = lines.map(function (l) {
    var qty = toNum_(l['数量']);
    var price = toNum_(l['単価']);
    var rateRaw = l['税率'];
    var rate = (rateRaw === '' || rateRaw === undefined || rateRaw === null) ? defRate : toNum_(rateRaw);
    var amount = (String(l['数量']).trim() === '' && String(l['単価']).trim() === '')
      ? toNum_(l['金額'])
      : Math.round(qty * price);
    var incl = isIncl_(l) ? amount : toIncl_(amount, rate);
    byRate[rate] = (byRate[rate] || 0) + (mode === 'excl' ? amount : incl);
    return {
      '日付': l['日付'] || '',
      '品目コード': l['品目コード'] || '',
      '品名': l['品名'] || '',
      '規格': l['規格'] || '',
      '数量': l['数量'] === '' ? '' : qty,
      '単位': l['単位'] || '',
      '単価': l['単価'] === '' ? '' : price,
      '金額': amount,
      '税率': rate,
      '備考': l['備考'] || '',
      '税区分': taxClass_(l['税区分']),
      '税込金額': incl
    };
  });
  var subtotal = 0, tax = 0, breakdown = [];
  Object.keys(byRate).sort(function (a, b) { return b - a; }).forEach(function (r) {
    var rate = toNum_(r), sum = byRate[r];
    var t = roundTax_(mode === 'excl' ? sum * rate / 100 : sum * rate / (100 + rate), settings['端数処理']);
    var base = mode === 'excl' ? sum : sum - t;
    subtotal += base;
    tax += t;
    breakdown.push({ rate: rate, base: base, tax: t, incl: base + t });
  });
  return { mode: mode, lines: out, subtotal: subtotal, tax: tax, total: subtotal + tax, breakdown: breakdown };
}

function roundTax_(v, mode) {
  if (mode === '四捨五入') return Math.round(v);
  if (mode === '切り上げ') return Math.ceil(v - 1e-9);
  return Math.floor(v + 1e-9);
}

function toNum_(v) {
  if (v === null || v === undefined || v === '') return 0;
  var n = Number(String(v).replace(/[,，¥￥円\s]/g, ''));
  return isNaN(n) ? 0 : n;
}

/** 請求番号：接頭辞＋通し番号（自社情報の「開始請求番号」から1ずつ増える） */
function nextInvoiceNo_(dateStr, settings) {
  var prefix = String(settings['請求番号接頭辞'] || '');
  var max = toNum_(settings['開始請求番号'] || 1001) - 1;
  readAll_(SHEETS.invoices).forEach(function (r) {
    var no = String(r['請求番号']);
    if (no.indexOf(prefix) !== 0) return;
    var rest = no.slice(prefix.length);
    if (/^\d+$/.test(rest)) max = Math.max(max, parseInt(rest, 10));
  });
  return prefix + String(max + 1);
}

/** 状況の変更（入力中／発行済み／入金済み／取消） */
function apiSetStatus_(no, status) {
  if (STATUS_LIST.indexOf(status) < 0) throw new Error('不明な状況: ' + status);
  return withLock_(function () {
    var sh = sheet_(SHEETS.invoices);
    var head = headers_(sh);
    var r = findRow_(sh, head.indexOf('請求番号'), no);
    if (r < 0) throw new Error('請求書 ' + no + ' が見つかりません。');
    sh.getRange(r, head.indexOf('状況') + 1).setValue(status);
    sh.getRange(r, head.indexOf('更新日時') + 1).setValue(Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'));
    sh.getRange(r, head.indexOf('更新者') + 1).setValue(userLabel_());
    return apiGetInvoice_(no);
  });
}

/** 過去の請求書をコピーして新規作成（入力中、今日の日付） */
function apiCopyInvoice_(no) {
  var src = apiGetInvoice_(no);
  var settings = getSettingsMap_();
  var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  var copy = {
    '請求日': today,
    '顧客コード': src['顧客コード'],
    '件名': src['件名'],
    '支払期限': calcDueDate_(today, settings['支払期限日数']),
    '状況': STATUS.DRAFT,
    '備考': src['備考'],
    'コピー元': src['請求番号'],
    lines: src.lines.map(function (l) {
      return {
        '日付': '', '品目コード': l['品目コード'], '品名': l['品名'], '規格': l['規格'],
        '数量': l['数量'], '単位': l['単位'], '単価': l['単価'], '金額': l['金額'], '税率': l['税率'], '備考': l['備考'], '税区分': taxClass_(l['税区分'])
      };
    })
  };
  return apiSaveInvoice_(copy);
}

function calcDueDate_(dateStr, rule) {
  rule = String(rule || '').trim();
  if (!rule || !dateStr) return '';
  var d = new Date(dateStr + 'T00:00:00+09:00');
  if (rule.indexOf('翌月末') >= 0) {
    d = new Date(d.getFullYear(), d.getMonth() + 2, 0);
  } else {
    d.setDate(d.getDate() + (parseInt(rule, 10) || 30));
  }
  return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
}

function apiCalcDueDate_(dateStr) {
  return calcDueDate_(dateStr, getSettingsMap_()['支払期限日数']);
}

function apiDeleteInvoice_(no) {
  return withLock_(function () {
    var inv = apiGetInvoice_(no);
    if (inv['状況'] !== STATUS.DRAFT) throw new Error('削除できるのは「入力中」の請求書だけです。発行済みは「取消」にしてください。');
    var sh = sheet_(SHEETS.invoices);
    var r = findRow_(sh, headers_(sh).indexOf('請求番号'), no);
    if (r > 0) sh.deleteRow(r);
    writeLines_(no, []);
    return true;
  });
}

// ===== 印刷・PDF =====
function buildPrintData_(no) {
  var inv = apiGetInvoice_(no);
  var settings = getSettingsMap_();
  var cust = readAll_(SHEETS.customers).filter(function (c) { return c['顧客コード'] === inv['顧客コード']; })[0] || {};
  var calc = calcTotals_(inv.lines, settings);
  return { inv: inv, lines: calc.lines, calc: calc, company: settings, customer: cust };
}

/** PDFを作成して Drive の「さわやか請求書PDF」フォルダに保存し、URLを返す */
function apiMakePdf_(no) {
  var r = createPdf_(no);
  return {
    url: r.file.getUrl(),
    name: r.name,
    download: 'https://drive.google.com/uc?export=download&id=' + r.file.getId(),
    base64: Utilities.base64Encode(r.blob.getBytes())
  };
}

function createPdf_(no) {
  var t = HtmlService.createTemplateFromFile('Print');
  t.data = buildPrintData_(no);
  t.autoPrint = false;
  t.forPdf = true;
  t.standalone = false;
  t.appUrl = '';
  var html = t.evaluate().getContent();
  var d = t.data;
  var name = '請求書_' + no + '_' + (d.inv['顧客名'] || '') + '.pdf';
  var blob = Utilities.newBlob(html, 'text/html', 'invoice.html').getAs('application/pdf').setName(name);
  var folder = getPdfFolder_();
  // 同じ請求番号の古いPDFはゴミ箱へ
  if (d.inv['PDFファイルID']) {
    try { DriveApp.getFileById(d.inv['PDFファイルID']).setTrashed(true); } catch (err) { /* 無視 */ }
  }
  var file = folder.createFile(blob);
  withLock_(function () {
    var sh = sheet_(SHEETS.invoices);
    var head = headers_(sh);
    var r = findRow_(sh, head.indexOf('請求番号'), no);
    if (r > 0) sh.getRange(r, head.indexOf('PDFファイルID') + 1).setValue(file.getId());
  });
  return { file: file, blob: blob, name: name };
}

// ===== メール送信 =====
// 以前のひな形（そのまま残っていれば新しい定型文に置き換える）
var OLD_MAIL_TEMPLATES_ = [
  '{顧客名}\n{担当者}様\n\nいつも大変お世話になっております。\n{会社名}でございます。\n\n{件名}の請求書をお送りいたします。\n添付のPDFファイルをご確認くださいますよう、お願い申し上げます。\n\n・請求番号：{請求番号}\n・請求日：{請求日}\n・ご請求金額：{請求金額}円（税込）\n{支払期限行}\n\nご不明な点がございましたら、お気軽にお問い合わせください。\n今後ともよろしくお願い申し上げます。\n\n――――――――――――――――\n{会社名}\n{会社住所}\n{会社連絡先}\n――――――――――――――――',
  '【{会社名}】請求書送付のご案内（請求番号 {請求番号}）',
  '{顧客名}\n{担当者}様\n\nいつもお世話になっております。{会社名}です。\n{件名}の請求書（請求番号 {請求番号}）をお送りいたします。\n添付のPDFをご確認くださいますようお願い申し上げます。\n\nご請求金額：{請求金額}円（税込）\n{支払期限文}\n今後ともよろしくお願い申し上げます。\n\n{会社名}'
];
var MAIL_DEFAULTS_ = {};
DEFAULT_SETTINGS.forEach(function (r) { MAIL_DEFAULTS_[r[0]] = r[1]; });

function fillTemplate_(tpl, vars) {
  var text = String(tpl || '').replace(/\\n/g, '\n');
  return text.split('\n')
    .filter(function (line) {
      // 差し込む値が空になる行（例：担当者が未登録の「{担当者}様」）は省く
      var keys = line.match(/\{[^{}]+\}/g);
      if (!keys) return true;
      var stripped = line.replace(/\{[^{}]+\}/g, '').replace(/[\s様殿御中]/g, '');
      var allEmpty = keys.every(function (k) { return !vars[k.slice(1, -1)]; });
      return !(allEmpty && stripped === '');
    })
    .map(function (line) {
      return line.replace(/\{([^{}]+)\}/g, function (m, k) { return vars[k] !== undefined ? vars[k] : m; });
    }).join('\n');
}

function yen_(n) { return String(Math.round(toNum_(n))).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

function jpDate_(s) {
  var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[1] + '年' + Number(m[2]) + '月' + Number(m[3]) + '日' : String(s || '');
}

/** 送信画面の初期値（宛先・件名・本文）を作る */
function apiMailDraft_(no) {
  ensureSettings_();
  var inv = apiGetInvoice_(no);
  var s = getSettingsMap_();
  var cust = readAll_(SHEETS.customers).filter(function (c) { return c['顧客コード'] === inv['顧客コード']; })[0] || {};
  var custName = (inv['顧客名'] || cust['顧客名'] || '') + (cust['部署'] ? '\n' + cust['部署'] : '');
  var vars = {
    '顧客名': custName + ' ' + (inv['敬称'] || '御中'),
    '件名': inv['件名'] || '',
    '請求番号': inv['請求番号'],
    '請求日': jpDate_(inv['請求日']),
    '請求金額': yen_(inv['請求金額']),
    '支払期限': jpDate_(inv['支払期限']),
    '支払期限行': inv['支払期限'] ? '・お支払期限：' + jpDate_(inv['支払期限']) : '',
    '支払期限文': inv['支払期限'] ? 'お支払期限：' + jpDate_(inv['支払期限']) : '',
    '会社住所': [s['郵便番号'] ? '〒' + s['郵便番号'] : '', s['住所'], s['住所2']].filter(function (x) { return String(x || '').trim(); }).join(' '),
    '会社連絡先': [s['電話'] ? 'TEL：' + s['電話'] : '', s['FAX'] ? 'FAX：' + s['FAX'] : '', s['メール'] ? 'Mail：' + s['メール'] : ''].filter(String).join('　'),
    '会社名': s['会社名'] || '',
    '担当者': cust['担当者'] || ''
  };
  var subj = s['メール件名'] || MAIL_DEFAULTS_['メール件名'];
  var body = s['メール本文'] || MAIL_DEFAULTS_['メール本文'];
  return {
    to: String(cust['メール'] || '').trim(),
    cc: String(s['メールCC'] || '').trim(),
    subject: fillTemplate_(subj, vars).replace(/\n/g, ' '),
    body: fillTemplate_(body, vars).replace(/\n{3,}/g, '\n\n'),
    status: inv['状況'],
    sentAt: inv['送信日時'] || '',
    sentTo: inv['送信先'] || '',
    sender: mailFrom_(s, false)
  };
}

function cleanAddrs_(s) {
  var list = String(s || '').split(/[,、，;；\s]+/).map(function (x) { return x.trim(); }).filter(String);
  list.forEach(function (a) {
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a)) throw new Error('メールアドレスの形が正しくありません：' + a);
  });
  return list.join(',');
}

/** 送信元アドレスを決める。check=true なら Gmail に送信元として登録済みか確かめる */
function mailFrom_(s, check) {
  var me = Session.getEffectiveUser().getEmail();
  var from = String(s['メール送信元'] || '').trim();
  if (!from || from.toLowerCase() === String(me).toLowerCase()) return me;
  if (check) {
    var ok = GmailApp.getAliases().some(function (a) { return a.toLowerCase() === from.toLowerCase(); });
    if (!ok) {
      throw new Error('送信元 ' + from + ' が ' + me + ' のGmailに登録されていません。Gmailの「設定」→「アカウントとインポート」→「名前」の「他のメールアドレスを追加」で登録してください（確認が済むまでは送信できません）。');
    }
  }
  return from;
}

/** 請求書PDFを作ってメールで送る。m: { to, cc, bcc, subject, body, issue } */
function apiSendMail_(no, m) {
  m = m || {};
  var to = cleanAddrs_(m.to);
  if (!to) throw new Error('宛先を入力してください。');
  var cc = cleanAddrs_(m.cc), bcc = cleanAddrs_(m.bcc);
  var subject = String(m.subject || '').trim();
  if (!subject) throw new Error('件名を入力してください。');
  var inv = apiGetInvoice_(no);
  if (inv['状況'] === STATUS.CANCELED) throw new Error('取消の請求書は送信できません。');

  var s = getSettingsMap_();
  var from = mailFrom_(s, true);
  var pdf = createPdf_(no);
  var opt = { attachments: [pdf.blob], name: s['メール送信者名'] || s['会社名'] || APP_NAME };
  if (from !== Session.getEffectiveUser().getEmail()) opt.from = from;
  if (cc) opt.cc = cc;
  if (bcc) opt.bcc = bcc;
  if (String(s['メール返信先'] || '').trim()) opt.replyTo = cleanAddrs_(s['メール返信先']);
  GmailApp.sendEmail(to, subject, String(m.body || ''), opt);
  if (m.issue && inv['状況'] === STATUS.DRAFT) apiSetStatus_(no, STATUS.ISSUED);

  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm');
  withLock_(function () {
    ensureSheet_(getSs_(), SHEETS.invoices);
    var sh = sheet_(SHEETS.invoices);
    var head = headers_(sh);
    var r = findRow_(sh, head.indexOf('請求番号'), no);
    if (r > 0) {
      sh.getRange(r, head.indexOf('送信日時') + 1).setValue(now);
      sh.getRange(r, head.indexOf('送信先') + 1).setValue(to + (cc ? '（CC ' + cc + '）' : ''));
    }
  });
  return { invoice: apiGetInvoice_(no), sentAt: now, to: to, from: from };
}

/**
 * Excel出力用：条件に合う請求書と、その明細をまとめて返す
 * filter: { q, customer, status, from, to }（apiListInvoices_ と同じ）
 */
function apiExportLines_(filter) {
  var invs = apiListInvoices_(filter || {});
  if (filter && filter.status) invs = invs.filter(function (r) { return r['状況'] === filter.status; });
  invs.sort(function (a, b) {
    return String(a['請求日']).localeCompare(String(b['請求日'])) ||
      (parseInt(a['請求番号'], 10) || 0) - (parseInt(b['請求番号'], 10) || 0);
  });
  var want = {};
  invs.forEach(function (r) { want[String(r['請求番号'])] = r; });
  var lines = readAll_(SHEETS.lines).filter(function (l) { return want[String(l['請求番号'])]; });
  var byNo = {};
  lines.forEach(function (l) { (byNo[String(l['請求番号'])] = byNo[String(l['請求番号'])] || []).push(l); });
  var rows = [];
  var settings = getSettingsMap_();
  invs.forEach(function (inv) {
    var ls = (byNo[String(inv['請求番号'])] || []).sort(function (a, b) { return toNum_(a['行']) - toNum_(b['行']); });
    // 税込の行がある請求書は、請求金額のもとになった税込金額（換算後）も出す
    var calc = calcTotals_(ls, settings);
    ls.forEach(function (l, i) {
      rows.push({
        '請求番号': inv['請求番号'], '請求日': inv['請求日'], '状況': inv['状況'],
        '顧客コード': inv['顧客コード'], '顧客名': inv['顧客名'], '件名': inv['件名'],
        '行': toNum_(l['行']), '品目コード': l['品目コード'], '品名': l['品名'],
        '数量': l['数量'] === '' ? '' : toNum_(l['数量']), '単価': l['単価'] === '' ? '' : toNum_(l['単価']),
        '税区分': taxClass_(l['税区分']),
        '金額（税抜）': isIncl_(l) ? '' : toNum_(l['金額']),
        '金額（税込）': calc.mode === 'excl' ? '' : calc.lines[i]['税込金額'], '税率(%)': l['税率'] === '' ? '' : toNum_(l['税率']), '摘要': l['備考']
      });
    });
  });
  var heads = invs.map(function (r) {
    return {
      '請求番号': r['請求番号'], '請求日': r['請求日'], '状況': r['状況'], '顧客コード': r['顧客コード'],
      '顧客名': r['顧客名'], '件名': r['件名'], '明細数': (byNo[String(r['請求番号'])] || []).length,
      '税抜合計': toNum_(r['税抜合計']), '消費税': toNum_(r['消費税']), '請求金額': toNum_(r['請求金額']), '備考': r['備考']
    };
  });
  return { lines: rows, invoices: heads };
}

/** 印刷用のHTML（画面側で新しいタブに表示して印刷する） */
function apiPrintHtml_(no) {
  var t = HtmlService.createTemplateFromFile('Print');
  t.data = buildPrintData_(no);
  t.autoPrint = true;
  t.forPdf = false;
  t.standalone = true;
  t.appUrl = '';
  return t.evaluate().getContent();
}

// ===== Excelからの取り込み補助 =====
/**
 * 品目マスタ／顧客マスタへ、貼り付けた表（1行目見出し）をまとめて取り込みます。
 * rows: 2次元配列。見出し名がマスタの列名と一致する列だけ取り込みます。
 */
function apiImportMaster_(kind, rows) {
  var def = masterDef_(kind);
  if (!rows || rows.length < 2) throw new Error('取り込むデータがありません（1行目は見出し）。');
  return withLock_(function () {
    var head = rows[0].map(function (h) { return String(h).trim(); });
    var count = 0;
    var existing = readAll_(def);
    var prefix = kind === 'customers' ? 'C' : 'I';
    var max = 0;
    existing.forEach(function (r) {
      var m = String(r[def.key]).match(/(\d+)$/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
    // コードが無い行は、品名（＋規格）または顧客名が同じ既存データを上書きする（再取り込みで重複させない）
    var byName = {};
    existing.forEach(function (r) { byName[nameKey_(kind, r)] = r[def.key]; });
    rows.slice(1).forEach(function (r) {
      if (r.join('').trim() === '') return;
      var o = {};
      head.forEach(function (h, i) { if (h) o[h] = typeof r[i] === 'string' ? r[i].trim() : r[i]; });
      if (!String(o[def.key] || '').trim() && byName[nameKey_(kind, o)]) o[def.key] = byName[nameKey_(kind, o)];
      if (kind === 'items' && !String(o['品名'] || '').trim()) return;
      if (kind === 'customers' && !String(o['顧客名'] || '').trim()) return;
      if (!String(o[def.key] || '').trim()) {
        max++;
        o[def.key] = prefix + ('0000' + max).slice(-4);
      }
      if (kind === 'items') o['単価'] = toNum_(o['単価']);
      if (!o['有効']) o['有効'] = '有効';
      if (kind === 'customers') prepareCustomerTax_(o, existing);
      upsert_(def, o);
      byName[nameKey_(kind, o)] = o[def.key];
      count++;
    });
    return { count: count, list: readAll_(def) };
  });
}
