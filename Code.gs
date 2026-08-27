/**
 * 選手データ登録フォーム - バックエンド (Google Apps Script)
 *
 * このスクリプトは、フォームからの登録（氏名・写真・一言）を
 * Googleスプレッドシート + Googleドライブに保存します。
 * GitHub Pages などの静的サイトからは fetch() でこのWebアプリを呼び出します。
 *
 * ── セットアップ手順 ──
 * 1. 新しいGoogleスプレッドシートを作成する。
 * 2. 「拡張機能」→「Apps Script」を開く。
 * 3. デフォルトの Code.gs の中身を全て消して、このファイルの内容を貼り付ける。
 * 4. 上部の関数選択で `setup` を選び、一度「実行」する（初回は権限の承認が必要）。
 *    → これでシートの見出し行と、写真保存用のGoogleドライブフォルダが作られます。
 * 5. （任意）既存の登録データを引き継ぎたい場合は `seedExistingEntries` を実行する。
 * 6. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」を選択。
 *      - 実行するユーザー: 自分
 *      - アクセスできるユーザー: 全員
 *    「デプロイ」をクリックし、発行された「ウェブアプリのURL」をコピーする。
 * 7. そのURLを index.html 内の `ENDPOINT_URL` に貼り付ける。
 */

var SHEET_NAME = "Entries";
var FOLDER_NAME = "選手データ登録フォーム_写真";

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["employeeId", "photoUrl", "comment", "updatedAt"]);
  }
  getOrCreateFolder_();
}

function getOrCreateFolder_() {
  var props = PropertiesService.getScriptProperties();
  var folderId = props.getProperty("FOLDER_ID");
  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (e) {}
  }
  var folders = DriveApp.getFoldersByName(FOLDER_NAME);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty("FOLDER_ID", folder.getId());
  return folder;
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(["employeeId", "photoUrl", "comment", "updatedAt"]);
  }
  return sheet;
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === "list") {
    var entries = readEntries_();
    return jsonResponse_({ ok: true, entries: entries });
  }
  return jsonResponse_({ ok: true, message: "選手データ登録フォーム backend is running." });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.kind !== "submitEntry") {
      return jsonResponse_({ ok: false, error: "unsupported action" });
    }
    var employeeId = String(body.employeeId || "");
    var comment = String(body.comment || "");
    var updatedAt = body.updatedAt || new Date().toISOString();
    var photoDataUrl = body.photo || "";

    if (!employeeId || !comment || !photoDataUrl) {
      return jsonResponse_({ ok: false, error: "missing fields" });
    }

    var photoUrl = savePhoto_(employeeId, photoDataUrl);
    upsertRow_(employeeId, photoUrl, comment, updatedAt);

    return jsonResponse_({ ok: true, photoUrl: photoUrl });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function savePhoto_(employeeId, dataUrl) {
  var match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.*)$/);
  if (!match) throw new Error("invalid photo data");
  var mimeType = match[1];
  var base64 = match[2];
  var bytes = Utilities.base64Decode(base64);
  var ext = mimeType.indexOf("png") !== -1 ? "png" : "jpg";
  var blob = Utilities.newBlob(bytes, mimeType, employeeId + "." + ext);

  var folder = getOrCreateFolder_();

  // 同じ社員の古い写真があれば削除してから新規保存（フォルダが肥大化しないように）
  var existing = folder.getFilesByName(employeeId + ".jpg");
  while (existing.hasNext()) { existing.next().setTrashed(true); }
  existing = folder.getFilesByName(employeeId + ".png");
  while (existing.hasNext()) { existing.next().setTrashed(true); }

  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1000";
}

function upsertRow_(employeeId, photoUrl, comment, updatedAt) {
  var sheet = getSheet_();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === employeeId) {
      sheet.getRange(i + 1, 1, 1, 4).setValues([[employeeId, photoUrl, comment, updatedAt]]);
      return;
    }
  }
  sheet.appendRow([employeeId, photoUrl, comment, updatedAt]);
}

function readEntries_() {
  var sheet = getSheet_();
  var data = sheet.getDataRange().getValues();
  var entries = {};
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    entries[row[0]] = { photo: row[1], comment: row[2], updatedAt: row[3] };
  }
  return entries;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 現在Claudeアーティファクトに登録済みの2件を、そのままバックエンドへ引き継ぐための
 * 一回限りのシード関数。Apps Scriptエディタから手動で一度だけ実行してください。
 * （base64の写真データが大きいため、このファイルとは別に seed_data.gs として
 *   同梱しています。同じプロジェクトに追加してから実行してください。）
 */
function seedExistingEntries() {
  if (typeof SEED_ENTRIES === "undefined") {
    throw new Error("seed_data.gs が見つかりません。README.md の手順を確認してください。");
  }
  setup();
  SEED_ENTRIES.forEach(function (entry) {
    var photoUrl = savePhoto_(entry.employeeId, entry.photo);
    upsertRow_(entry.employeeId, photoUrl, entry.comment, entry.updatedAt);
  });
  Logger.log("seeded " + SEED_ENTRIES.length + " entries");
}
