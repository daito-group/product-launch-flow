/**
 * 新商品導入フロー 進捗管理アプリ ― 共有用バックエンド（Google Apps Script）
 *
 * ▼設置手順は「共有版セットアップ手順.md」を参照。
 * ▼このスクリプトは、アプリのデータ（JSON）をこのスプレッドシートに保存/読み出しします。
 *   データは "DATA" シートのA列に分割保存されます。
 *   添付ファイル（製造原価表など）は、このスクリプトの持ち主のGoogleドライブの
 *   「新商品導入_添付ファイル」フォルダに保存されます。
 *
 * ★★ 必ず TOKEN を、あなただけが知る「合言葉」に書き換えてください ★★
 *    （英数字で20文字程度を推奨。例をそのまま使わないこと）
 */
var TOKEN = 'donyu-2026-CHANGE-THIS';   // ← ここを必ず変更

var SHEET_NAME = 'DATA';
var CHUNK = 40000;   // 1セルあたりの最大文字数（Sheetsの上限5万に対する余裕）
var FOLDER_NAME = '新商品導入_添付ファイル';
var MAX_FILE_BYTES = 10 * 1024 * 1024;   // 添付ファイル1件の上限（10MB）

// 添付ファイルの保存先フォルダ（初回に作成し、以後は同じフォルダを使う）
function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FOLDER_ID');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) { return f; } } catch (err) {} }
  var folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

// 保存先フォルダの中のファイルだけを返す（合言葉で他のドライブのファイルに触れられないように）
function attachedFile_(id) {
  if (!id) { return null; }
  var file;
  try { file = DriveApp.getFileById(String(id)); } catch (err) { return null; }
  var fid = folder_().getId(), parents = file.getParents();
  while (parents.hasNext()) { if (parents.next().getId() === fid) { return file; } }
  return null;
}

// 添付ファイルの保存・取り出し・削除（共有データとは別に扱うのでロック不要）
function fileAction_(body) {
  if (body.action === 'upload') {
    var bytes = Utilities.base64Decode(String(body.data || ''));
    if (!bytes.length) { return { ok: false, error: 'empty' }; }
    if (bytes.length > MAX_FILE_BYTES) { return { ok: false, error: 'toolarge' }; }
    var name = String(body.name || 'file').slice(0, 200);
    var blob = Utilities.newBlob(bytes, String(body.mime || 'application/octet-stream'), name);
    var file = folder_().createFile(blob);
    file.setDescription('商品ID: ' + String(body.productId || '') + (body.productName ? ' / ' + String(body.productName) : ''));
    return { ok: true, id: file.getId(), name: file.getName(), size: bytes.length };
  }
  var f = attachedFile_(body.id);
  if (!f) { return { ok: false, error: 'notfound' }; }
  if (body.action === 'download') {
    var b = f.getBlob();
    return { ok: true, name: f.getName(), mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
  }
  // 削除はゴミ箱へ（30日以内ならドライブから戻せる）
  f.setTrashed(true);
  return { ok: true };
}

// 初回だけエディタから実行して、ドライブの利用を許可する（フォルダも作られる）
function setupFolder() {
  Logger.log('添付ファイルの保存先: ' + folder_().getUrl());
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); }
  return sh;
}

function readAll_() {
  var sh = sheet_();
  var version = Number(sh.getRange('B1').getValue()) || 0;
  var last = sh.getLastRow();
  if (last < 1) { return { version: version, data: '' }; }
  var vals = sh.getRange(1, 1, last, 1).getValues();
  var s = '';
  for (var i = 0; i < vals.length; i++) { s += (vals[i][0] == null ? '' : vals[i][0]); }
  return { version: version, data: s };
}

function writeAll_(dataStr, version) {
  var sh = sheet_();
  sh.clearContents();
  dataStr = String(dataStr || '');
  var rows = [];
  for (var i = 0; i < dataStr.length; i += CHUNK) { rows.push([dataStr.substr(i, CHUNK)]); }
  if (rows.length) { sh.getRange(1, 1, rows.length, 1).setValues(rows); }
  sh.getRange('B1').setValue(version);
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 読み出し（GETでも簡易確認できる）
function doGet(e) {
  var token = (e && e.parameter && e.parameter.token) || '';
  if (token !== TOKEN) { return out_({ ok: false, error: 'token' }); }
  var r = readAll_();
  return out_({ ok: true, version: r.version, data: r.data });
}

// 読み書き（アプリはこちらを使用）
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'badjson' }); }
  if ((body.token || '') !== TOKEN) { return out_({ ok: false, error: 'token' }); }
  if (body.action === 'upload' || body.action === 'download' || body.action === 'trash') {
    try { return out_(fileAction_(body)); } catch (err) { return out_({ ok: false, error: 'file', message: String(err) }); }
  }

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return out_({ ok: false, error: 'busy' }); }
  try {
    if (body.action === 'load') {
      var r = readAll_();
      return out_({ ok: true, version: r.version, data: r.data });
    }
    if (body.action === 'save') {
      var cur = readAll_();
      // 楽観ロック：読み込み以降に他の人が保存していたら上書きしない
      if (typeof body.baseVersion === 'number' && body.baseVersion !== cur.version) {
        return out_({ ok: false, error: 'conflict', version: cur.version });
      }
      var nv = cur.version + 1;
      writeAll_(body.data, nv);
      return out_({ ok: true, version: nv });
    }
    return out_({ ok: false, error: 'action' });
  } finally {
    lock.releaseLock();
  }
}
