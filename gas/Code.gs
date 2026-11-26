/**
 * ===== Webアプリ エントリポイント (doGet / doPost) =====
 *
 * フロントエンドはGitHub Pages（usx-app/index.html）に統一済み。
 * このGASはAPI専用（doPostのみ）として動作する。
 * doGetはヘルスチェック用に簡易メッセージを返すのみで、HTML描画は行わない。
 *
 * デプロイ方法：
 *   Apps Scriptエディタ右上「デプロイ」→「新しいデプロイ」→
 *   種類「ウェブアプリ」→ 実行ユーザー「自分」、アクセスできるユーザーは
 *   運用方針に応じて選択（社内のみなら「Google Workspace内の全員」等）
 */

function doGet(e) {
  const __g = authGuard_(e); if (__g) return __g;
  return ContentService.createTextOutput('USX API is running. Frontend: https://uchiyamazion.github.io/usx-app/')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  const __g = authGuard_(e); if (__g) return __g;
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOutput_({ error: 'リクエストの解析に失敗しました: ' + err.message });
  }

  var action = body.action;
  var payload = body.payload || {};

  try {
    switch (action) {
      case 'getRecords':
        return jsonOutput_(getRecords());

      case 'getRecord':
        return jsonOutput_(getRecord(payload.id));

      case 'saveRecord': {
        var id = saveRecord({ id: payload.id, name: payload.name, data: payload.data });
        return jsonOutput_({ id: id });
      }

      case 'deleteRecord':
        deleteRecord(payload.id);
        return jsonOutput_({ ok: true });

      case 'getPhotos':
        return jsonOutput_(getPhotos(payload.recordId));

      case 'uploadPhoto': {
        var blob = dataUrlToBlob_(payload.image);
        var photoId = savePhoto(payload.recordId, blob, 'photo_' + Date.now() + '.jpg', payload.caption);
        return jsonOutput_({ id: photoId });
      }

      case 'deletePhoto':
        deletePhoto(payload.id);
        return jsonOutput_({ ok: true });

      case 'getPhotoFile': {
        var fileBlob = getPhotoFile(payload.id);
        if (!fileBlob) return jsonOutput_({ error: '写真が見つかりません' });
        return jsonOutput_({
          base64: Utilities.base64Encode(fileBlob.getBytes()),
          mimeType: fileBlob.getContentType()
        });
      }

      case 'generateExcel':
        return jsonOutput_(generateOperationExcel_(payload.data, null, payload.withReport));

      case 'generateExcelWithPhotos':
        return jsonOutput_(generateOperationExcel_(payload.data, payload.recordId, payload.withReport));

      default:
        return jsonOutput_({ error: '不明なactionです: ' + action });
    }
  } catch (err) {
    return jsonOutput_({ error: err.message });
  }
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** data:image/jpeg;base64,xxxx 形式の文字列をGASのBlobに変換する */
function dataUrlToBlob_(dataUrl) {
  var m = String(dataUrl).match(/^data:([^;]+);base64,(.*)$/);
  var mime = m ? m[1] : 'image/jpeg';
  var b64 = m ? m[2] : dataUrl;
  return Utilities.newBlob(Utilities.base64Decode(b64), mime);
}

/**
 * 運転記録表（本体＋必要なら写真台帳シートを結合）をxlsxとして生成し、
 * base64文字列で返す。Flask版 make_excel() のGAS版相当。
 * recordId が渡された場合のみ、DBに紐づく写真を取得してシートを追加する
 * （server.pyのgenerate_with_photosと同じ「同一ファイルに結合」方式）。
 */
function generateOperationExcel_(data, recordId, withReport) {
  var props = PropertiesService.getScriptProperties();
  var opTemplateId = props.getProperty('OPERATION_TEMPLATE_SHEET_ID');
  var photoTemplateId = props.getProperty('PHOTO_TEMPLATE_SHEET_ID');
  var outputFolderId = props.getProperty('OUTPUT_FOLDER_ID') || props.getProperty('PHOTOS_FOLDER_ID');

  if (!opTemplateId) throw new Error('OPERATION_TEMPLATE_SHEET_ID が未設定です（スクリプトプロパティを確認してください）');

  var folder = outputFolderId ? DriveApp.getFolderById(outputFolderId) : DriveApp.getRootFolder();
  var ts = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  var siteName = String(data && data['現場名'] || '').replace(/[\/\s]/g, '_').slice(0, 20);
  var baseName = '運転記録表_' + (siteName || '現場') + '_' + ts;

  var copyFile = DriveApp.getFileById(opTemplateId).makeCopy(baseName, folder);
  var ss = SpreadsheetApp.openById(copyFile.getId());
  var sheets = ss.getSheets();

  [[0, 4], [4, 8], [8, 12]].forEach(function (range, idx) {
    if (idx < sheets.length) writeOperationRecordSheet(sheets[idx], data || {}, range[0], range[1]);
  });

  // データが1台も入らないシートは出力から外す（例: 6台なら 9-12号機）。1枚目は必ず残す
  var unitCount = ((data && data['熱源機']) || []).length;
  [[0, 4], [4, 8], [8, 12]].forEach(function (range, idx) {
    if (idx > 0 && idx < sheets.length && unitCount <= range[0]) ss.deleteSheet(sheets[idx]);
  });

  // 表紙・報告書シートを先頭に追加する（フロントで「表紙・報告書も付ける」が選ばれている場合のみ）
  var warning = '';
  if (withReport) {
    var reportTemplateId = props.getProperty('REPORT_TEMPLATE_SHEET_ID');
    if (reportTemplateId) {
      addReportSheets_(ss, data || {}, reportTemplateId);
    } else {
      warning = '表紙・報告書は付いていません: REPORT_TEMPLATE_SHEET_ID が未設定です';
    }
  }

  // 写真台帳シートを同じファイルに追加結合する（recordIdがあり、写真が存在する場合のみ）
  if (recordId && photoTemplateId) {
    var photos = getPhotos(recordId);
    if (photos.length > 0) {
      var sheetsNeeded = Math.ceil(photos.length / 3);
      var photoTemplateSS = SpreadsheetApp.openById(photoTemplateId);
      var photoSourceSheets = photoTemplateSS.getSheets();
      var addedSheets = [];

      for (var s = 0; s < sheetsNeeded && s < photoSourceSheets.length; s++) {
        var newSheet = photoSourceSheets[s].copyTo(ss);
        newSheet.setName('写真台帳' + (s + 1));
        addedSheets.push(newSheet);
      }

      var sheetIdx = 0;
      for (var i = 0; i < photos.length; i++) {
        var slotIdx = i % 3;
        if (slotIdx === 0 && i > 0) sheetIdx++;
        if (sheetIdx >= addedSheets.length) break;

        var sheet = addedSheets[sheetIdx];
        var range2 = PHOTO_SLOT_RANGES[slotIdx];
        var info = PHOTO_INFO_ROWS[slotIdx];
        var fileBlob = getPhotoFile(photos[i].id);
        if (fileBlob) {
          insertPhotoFitToRange(sheet, fileBlob, range2[0], range2[1], PHOTO_COL_START, PHOTO_COL_END);
        }
        sheet.getRange(info.date, CAPTION_COL).setValue(String(photos[i].created_at || '').slice(0, 10));
        sheet.getRange(info.content, CAPTION_COL).setValue(photos[i].caption || '');
      }
    }
  }

  SpreadsheetApp.flush();

  var xlsxBlob = exportSpreadsheetAsXlsx(copyFile.getId());
  return {
    base64: Utilities.base64Encode(xlsxBlob.getBytes()),
    filename: baseName + '.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    warning: warning
  };
}

// ════════════════════════════════════════════════
// AuthGuard.gs ― Googleログインの本人確認（GAS側）
// 画面から送られたGoogleのIDトークンを確認し、許可リストにあるアカウントだけを通す。
//
// 【設定】Apps Scriptの「プロジェクトの設定 → スクリプト プロパティ」に
//   ALLOWED_EMAILS = a@gmail.com,b@gmail.com（カンマ区切り）を登録する。未設定のときは全員を拒否する。
// 【使い方】doGet(e) と doPost(e) の先頭に、次の2行を入れる。
//   const g = authGuard_(e); if (g) return g;
// ════════════════════════════════════════════════

const GOOGLE_CLIENT_ID = '782190614995-5d4fur401smd1gpnnvs43h3m2q2q2ar3.apps.googleusercontent.com';

function allowedEmails_() {
  const v = PropertiesService.getScriptProperties().getProperty('ALLOWED_EMAILS') || '';
  return v.split(/[\s,;]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
}

// 戻り値：{ ok:true, email } または { ok:false, reason:'unauthorized' | 'forbidden' }
function verifyIdToken_(idToken) {
  if (!idToken) return { ok: false, reason: 'unauthorized' };
  const cache = CacheService.getScriptCache();
  const key = 'idt_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken)).slice(0, 40);
  let info = null;
  const hit = cache.get(key);
  if (hit) { try { info = JSON.parse(hit); } catch (e) { info = null; } }
  if (!info) {
    const res = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
      { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return { ok: false, reason: 'unauthorized' };
    const r = JSON.parse(res.getContentText());
    info = { aud: r.aud, iss: r.iss, email: r.email, email_verified: r.email_verified, exp: r.exp };
    const ttl = Math.min(300, Number(info.exp) - Math.floor(Date.now() / 1000));
    if (ttl > 0) cache.put(key, JSON.stringify(info), ttl);
  }
  const now = Math.floor(Date.now() / 1000);
  const iss = String(info.iss || '');
  if (info.aud !== GOOGLE_CLIENT_ID) return { ok: false, reason: 'unauthorized' };
  if (iss !== 'accounts.google.com' && iss !== 'https://accounts.google.com') return { ok: false, reason: 'unauthorized' };
  if (Number(info.exp) <= now) return { ok: false, reason: 'unauthorized' };
  if (String(info.email_verified) !== 'true') return { ok: false, reason: 'unauthorized' };
  const email = String(info.email || '').toLowerCase();
  if (allowedEmails_().indexOf(email) < 0) return { ok: false, reason: 'forbidden' };
  return { ok: true, email: email };
}

// 許可されていれば null、そうでなければエラー応答（JSON）を返す
function authGuard_(e) {
  let token = (e && e.parameter && e.parameter.idToken) || '';
  if (!token && e && e.postData && e.postData.contents) {
    try { token = (JSON.parse(e.postData.contents) || {}).idToken || ''; } catch (err) { /* JSON以外は無視 */ }
  }
  const a = verifyIdToken_(token);
  if (a.ok) return null;
  return ContentService.createTextOutput(JSON.stringify({
    status: 'error', success: false, ok: false, error: a.reason, data: a.reason, message: a.reason
  })).setMimeType(ContentService.MimeType.JSON);
}
