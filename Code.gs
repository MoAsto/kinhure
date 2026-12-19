/**
 * 金のフレーズ 番号管理アプリ - バックエンド (Google Apps Script)
 * 使い方: スプレッドシートの「拡張機能 → Apps Script」に貼り付け、
 * 「プロジェクトの設定 → スクリプト プロパティ」に TOKEN（合言葉）を追加してウェブアプリとしてデプロイ。
 */

var DEFAULTS = { daily_new: 10, daily_review_limit: 50, total_words: 1000 };
var HEADS = {
  cards: ['number', 'status', 'stage', 'next_review', 'fail_count', 'last_reviewed'],
  log: ['date', 'number', 'result'],
  settings: ['key', 'value']
};
var STATUSES = ['未学習', '学習中', 'マスター済み'];

// ---- 初回セットアップ: エディタから1回実行すると権限承認とシート作成ができる ----
function initialize() {
  var s = readSettings_();
  ensureCards_(s.total_words);
  return 'OK';
}

// ---- 読み込み ----
function doGet(e) {
  try {
    if (!auth_(e.parameter && e.parameter.token)) return out_({ ok: false, error: '合言葉が違います' });
    var s = readSettings_();
    return out_({ ok: true, settings: s, cards: readCards_(s.total_words), log: readLog_(60) });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

// ---- 書き込み（まとめて1回）----
// 受け取る形: { token, id, reset?, settings?, cards:[[n,status,stage,next,fail,last]], logs:[[date,n,result]] }
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var p = JSON.parse(e.postData.contents);
    if (!auth_(p.token)) return out_({ ok: false, error: '合言葉が違います' });

    // 同じ送信の二重適用を防ぐ（通信が切れて再送された場合）
    var cache = CacheService.getScriptCache();
    if (p.id && cache.get('id_' + p.id)) return out_({ ok: true, dup: true });

    if (p.reset) resetAll_();
    if (p.settings) writeSettings_(p.settings);
    var s = readSettings_();
    if (p.cards && p.cards.length) writeCards_(p.cards, s.total_words);
    if (p.logs && p.logs.length) appendLog_(p.logs);

    if (p.id) cache.put('id_' + p.id, '1', 21600);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// ---- 共通 ----
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function auth_(t) {
  var real = PropertiesService.getScriptProperties().getProperty('TOKEN');
  return !!real && t === real;
}
function tz_() { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); }
function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  v = String(v || '');
  return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : '';
}
function int_(v, def, min, max) {
  var n = parseInt(v, 10);
  if (isNaN(n)) n = def;
  return Math.max(min, Math.min(max, n));
}

// シートを取得（なければ作成）。日付列は文字列書式にして自動変換を防ぐ
function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADS[name].length).setValues([HEADS[name]]);
    sh.setFrozenRows(1);
    if (name === 'cards') { sh.getRange('D:D').setNumberFormat('@'); sh.getRange('F:F').setNumberFormat('@'); }
    if (name === 'log') sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

// ---- 設定 ----
function readSettings_() {
  var sh = sheet_('settings');
  if (sh.getLastRow() < 2) {
    var rows = Object.keys(DEFAULTS).map(function (k) { return [k, DEFAULTS[k]]; });
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
  }
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  var m = {};
  v.forEach(function (r) { m[String(r[0])] = r[1]; });
  // 手で編集されても壊れないよう検証・補正
  return {
    daily_new: int_(m.daily_new, DEFAULTS.daily_new, 0, 200),
    daily_review_limit: int_(m.daily_review_limit, DEFAULTS.daily_review_limit, 1, 1000),
    total_words: int_(m.total_words, DEFAULTS.total_words, 1, 5000)
  };
}
function writeSettings_(inc) {
  var cur = readSettings_();
  Object.keys(DEFAULTS).forEach(function (k) { if (inc[k] !== undefined) cur[k] = inc[k]; });
  var sh = sheet_('settings');
  var rows = Object.keys(DEFAULTS).map(function (k) { return [k, cur[k]]; });
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  ensureCards_(readSettings_().total_words);
}

// ---- cards ----
function ensureCards_(total) {
  var sh = sheet_('cards');
  var have = sh.getLastRow() - 1;
  if (have >= total) return;
  var rows = [];
  for (var i = have + 1; i <= total; i++) rows.push([i, '未学習', 0, '', 0, '']);
  sh.getRange(have + 2, 1, rows.length, 6).setValues(rows);
}
function fixCard_(r) {
  var status = STATUSES.indexOf(String(r[1])) >= 0 ? String(r[1]) : '未学習';
  var next = fmtDate_(r[3]);
  if (status === '学習中' && !next) next = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  return [Number(r[0]), status, int_(r[2], 0, 0, 6), next, int_(r[4], 0, 0, 9999), fmtDate_(r[5])];
}
function readCards_(total) {
  ensureCards_(total);
  var v = sheet_('cards').getRange(2, 1, total, 6).getValues();
  return v.map(fixCard_);
}
function writeCards_(cards, total) {
  var maxN = cards.reduce(function (m, c) { return Math.max(m, Number(c[0]) || 0); }, total);
  ensureCards_(maxN);
  var sh = sheet_('cards');
  var last = sh.getLastRow() - 1;
  var range = sh.getRange(2, 1, last, 6);
  var v = range.getValues();
  cards.forEach(function (c) {
    var n = Number(c[0]);
    if (n >= 1 && n <= last) v[n - 1] = fixCard_(c);
  });
  range.setValues(v);
}

// ---- log ----
function appendLog_(logs) {
  var rows = logs.map(function (l) {
    return [fmtDate_(l[0]), Number(l[1]), l[2] === 'ng' ? 'ng' : (l[2] === 'new' ? 'new' : 'ok')];
  }).filter(function (r) { return r[0] && r[1] >= 1; });
  if (!rows.length) return;
  var sh = sheet_('log');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
}
function readLog_(days) {
  var sh = sheet_('log');
  if (sh.getLastRow() < 2) return [];
  var cutoff = Utilities.formatDate(new Date(Date.now() - days * 86400000), tz_(), 'yyyy-MM-dd');
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  var res = [];
  v.forEach(function (r) {
    var d = fmtDate_(r[0]);
    if (d && d >= cutoff) res.push([d, Number(r[1]), String(r[2])]);
  });
  return res;
}

// ---- リセット ----
function resetAll_() {
  ['cards', 'log'].forEach(function (name) {
    var sh = sheet_(name);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, HEADS[name].length).clearContent();
  });
  ensureCards_(readSettings_().total_words);
}
