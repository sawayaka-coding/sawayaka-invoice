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
    headers: ['顧客コード', '顧客名', '敬称', '既定件名', '郵便番号', '住所1', '住所2', '部署', '担当者', '電話', 'FAX', 'メール', '締日', '支払条件', '備考', '有効']
  },
  items: {
    name: '品目マスタ',
    key: '品目コード',
    headers: ['品目コード', '品名', '規格', '単位', '単価', '税率', '分類', '備考', '有効']
  },
  invoices: {
    name: '請求書',
    key: '請求番号',
    headers: ['請求番号', '請求日', '顧客コード', '顧客名', '敬称', '件名', '支払期限', '状況', '税抜合計', '消費税', '請求金額', '備考', 'コピー元', 'PDFファイルID', '作成日時', '更新日時', '更新者']
  },
  lines: {
    name: '請求明細',
    headers: ['請求番号', '行', '日付', '品目コード', '品名', '規格', '数量', '単位', '単価', '金額', '税率', '備考']
  }
};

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
  ['利用者メール', '', '使ってよいGoogleアカウント（カンマ区切り）。保存すると、この人たちにデータが自動で共有されます']
];

// ===== Web画面 =====
function doGet(e) {
  try {
    checkAccess_();
  } catch (err) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;line-height:1.7">' +
      '<h2>' + APP_NAME + '</h2><p>' + String(err.message).replace(/</g, '&lt;') + '</p>' +
      '<p>ログイン中のアカウント：' + (Session.getActiveUser().getEmail() || '不明') + '</p></div>')
      .setTitle(APP_NAME)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  var params = (e && e.parameter) || {};
  if (params.view === 'print' && params.id) {
    var t = HtmlService.createTemplateFromFile('Print');
    t.data = buildPrintData_(params.id);
    t.autoPrint = params.autoprint === '1';
    t.forPdf = false;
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
  shareWithUsers_();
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

/**
 * 利用者のチェック。
 * Webアプリは「アクセスしているユーザーとして実行」するので、
 * ①データのスプレッドシートが共有されていない人はそもそも読めない
 * ②さらに自社情報の「利用者メール」に載っている人だけ通す（二重のチェック）
 */
function checkAccess_() {
  var map;
  try {
    map = getSettingsMap_();
  } catch (err) {
    throw new Error('このアカウントにはデータへのアクセス権がありません。管理者に共有を依頼してください。');
  }
  var list = parseEmails_(map['利用者メール']);
  if (!list.length) return;
  var me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!me || list.indexOf(me) < 0) {
    throw new Error('このアカウント（' + (me || '不明') + '）には利用権限がありません。');
  }
}

function parseEmails_(text) {
  return String(text || '').toLowerCase().split(/[,\s、，;；]+/).filter(function (x) { return x.indexOf('@') > 0; });
}

/** 利用者メールの人に、データのスプレッドシートとPDFフォルダを「編集者」として共有する */
function shareWithUsers_() {
  var list = parseEmails_(getSettingsMap_()['利用者メール']);
  if (!list.length) return [];
  var done = [];
  var file = DriveApp.getFileById(getSs_().getId());
  var folder = getPdfFolder_();
  var have = file.getEditors().concat(file.getOwner() ? [file.getOwner()] : [])
    .map(function (u) { return String(u.getEmail()).toLowerCase(); });
  list.forEach(function (email) {
    if (have.indexOf(email) >= 0) return;
    try {
      file.addEditor(email);
      folder.addEditor(email);
      done.push(email);
    } catch (err) {
      Logger.log('共有できませんでした: ' + email + ' ' + err);
    }
  });
  return done;
}

/** 手動実行用：利用者メールの人に共有する（setup後や利用者を追加したときに実行） */
function shareData() {
  var done = shareWithUsers_();
  Logger.log(done.length ? '共有しました: ' + done.join(', ') : '新しく共有する人はいません');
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

function apiGetSettings() {
  checkAccess_();
  return readAll_(SHEETS.settings);
}

function apiSaveSettings(rows) {
  checkAccess_();
  return withLock_(function () {
    var sh = sheet_(SHEETS.settings);
    var n = sh.getLastRow();
    if (n > 1) sh.getRange(2, 1, n - 1, 3).clearContent();
    var vals = rows.map(function (r) { return [r['項目'], r['値'], r['説明'] || '']; });
    if (vals.length) sh.getRange(2, 1, vals.length, 3).setValues(vals);
    var shared = [];
    try { shared = shareWithUsers_(); } catch (err) { Logger.log(err); }
    return { shared: shared };
  });
}

// ===== 起動時にまとめて読む =====
function apiBootstrap() {
  checkAccess_();
  return {
    user: Session.getActiveUser().getEmail(),
    statuses: STATUS_LIST,
    settings: getSettingsMap_(),
    customers: readAll_(SHEETS.customers),
    items: readAll_(SHEETS.items),
    dataUrl: getSs_().getUrl()
  };
}

// ===== 顧客マスタ・品目マスタ =====
function apiListMaster(kind) {
  checkAccess_();
  return readAll_(masterDef_(kind));
}

function apiSaveMaster(kind, obj) {
  checkAccess_();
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
    upsert_(def, obj);
    return readAll_(def);
  });
}

function apiDeleteMaster(kind, key) {
  checkAccess_();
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
function apiListInvoices(filter) {
  checkAccess_();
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

function apiGetInvoice(no) {
  checkAccess_();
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
 * inv: { 請求番号?, 請求日, 顧客コード, 件名, 支払期限, 状況, 備考, lines:[{日付,品目コード,品名,規格,数量,単位,単価,税率,備考}] }
 */
function apiSaveInvoice(inv) {
  checkAccess_();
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
    var calc = calcTotals_(lines, settings);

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
      '更新者': Session.getActiveUser().getEmail()
    };
    upsert_(SHEETS.invoices, rec);
    writeLines_(rec['請求番号'], calc.lines);
    var saved = apiGetInvoice(rec['請求番号']);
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

/** 金額・消費税の計算（適格請求書：税率ごとに合計して1回だけ端数処理） */
function calcTotals_(lines, settings) {
  var defRate = toNum_(settings['標準税率'] || 10);
  var byRate = {};
  var out = lines.map(function (l) {
    var qty = toNum_(l['数量']);
    var price = toNum_(l['単価']);
    var rateRaw = l['税率'];
    var rate = (rateRaw === '' || rateRaw === undefined || rateRaw === null) ? defRate : toNum_(rateRaw);
    var amount = (String(l['数量']).trim() === '' && String(l['単価']).trim() === '')
      ? toNum_(l['金額'])
      : Math.round(qty * price);
    byRate[rate] = (byRate[rate] || 0) + amount;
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
      '備考': l['備考'] || ''
    };
  });
  var subtotal = 0, tax = 0, breakdown = [];
  Object.keys(byRate).sort(function (a, b) { return b - a; }).forEach(function (r) {
    var base = byRate[r];
    var t = roundTax_(base * toNum_(r) / 100, settings['端数処理']);
    subtotal += base;
    tax += t;
    breakdown.push({ rate: toNum_(r), base: base, tax: t });
  });
  return { lines: out, subtotal: subtotal, tax: tax, total: subtotal + tax, breakdown: breakdown };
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
function apiSetStatus(no, status) {
  checkAccess_();
  if (STATUS_LIST.indexOf(status) < 0) throw new Error('不明な状況: ' + status);
  return withLock_(function () {
    var sh = sheet_(SHEETS.invoices);
    var head = headers_(sh);
    var r = findRow_(sh, head.indexOf('請求番号'), no);
    if (r < 0) throw new Error('請求書 ' + no + ' が見つかりません。');
    sh.getRange(r, head.indexOf('状況') + 1).setValue(status);
    sh.getRange(r, head.indexOf('更新日時') + 1).setValue(Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'));
    sh.getRange(r, head.indexOf('更新者') + 1).setValue(Session.getActiveUser().getEmail());
    return apiGetInvoice(no);
  });
}

/** 過去の請求書をコピーして新規作成（入力中、今日の日付） */
function apiCopyInvoice(no) {
  checkAccess_();
  var src = apiGetInvoice(no);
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
        '数量': l['数量'], '単位': l['単位'], '単価': l['単価'], '金額': l['金額'], '税率': l['税率'], '備考': l['備考']
      };
    })
  };
  return apiSaveInvoice(copy);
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

function apiCalcDueDate(dateStr) {
  return calcDueDate_(dateStr, getSettingsMap_()['支払期限日数']);
}

function apiDeleteInvoice(no) {
  checkAccess_();
  return withLock_(function () {
    var inv = apiGetInvoice(no);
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
  var inv = apiGetInvoice(no);
  var settings = getSettingsMap_();
  var cust = readAll_(SHEETS.customers).filter(function (c) { return c['顧客コード'] === inv['顧客コード']; })[0] || {};
  var calc = calcTotals_(inv.lines, settings);
  return { inv: inv, lines: calc.lines, calc: calc, company: settings, customer: cust };
}

/** PDFを作成して Drive の「さわやか請求書PDF」フォルダに保存し、URLを返す */
function apiMakePdf(no) {
  checkAccess_();
  var t = HtmlService.createTemplateFromFile('Print');
  t.data = buildPrintData_(no);
  t.autoPrint = false;
  t.forPdf = true;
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
  return { url: file.getUrl(), name: name, download: 'https://drive.google.com/uc?export=download&id=' + file.getId() };
}

// ===== Excelからの取り込み補助 =====
/**
 * 品目マスタ／顧客マスタへ、貼り付けた表（1行目見出し）をまとめて取り込みます。
 * rows: 2次元配列。見出し名がマスタの列名と一致する列だけ取り込みます。
 */
function apiImportMaster(kind, rows) {
  checkAccess_();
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
      upsert_(def, o);
      byName[nameKey_(kind, o)] = o[def.key];
      count++;
    });
    return { count: count, list: readAll_(def) };
  });
}
