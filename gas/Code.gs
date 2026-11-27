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
// AuthGuard.gs ― Googleログインの本人確認（GAS側）  v3
//
// ■ 許可リスト
//   ・共通の「アクセス許可」スプレッドシート（シート名「許可アカウント」）を、管理画面から編集します。
//     スクリプト プロパティ ACL_SHEET_ID にそのスプレッドシートのIDを登録してください。
//   ・予備として、スクリプト プロパティ ALLOWED_EMAILS（カンマ区切り）も有効です。
//   ・管理者：シートの「権限」列が「管理者」の人、またはスクリプト プロパティ ADMIN_EMAILS の人。
//   ・許可リストが空のときは全員を拒否します。
//   ・許可のない人は、画面の「利用を申請する」から申請できます。申請はシート「申請中」に入り、
//     管理画面で承認すると、許可アカウントに移ります（管理者にはメールで通知されます）。
//
// ■ 初回だけ：エディタで関数 authorizeOnce を選んで「実行」し、権限を承認してください。
//   （名前の末尾が _ の関数は、実行メニューに表示されません）
//
// ■ doGet(e) と doPost(e) の先頭に、次の2行を入れる
//   const g = authGuard_(e); if (g) return g;
// ════════════════════════════════════════════════

const GOOGLE_CLIENT_ID = '782190614995-5d4fur401smd1gpnnvs43h3m2q2q2ar3.apps.googleusercontent.com';
const ACL_SHEET_NAME = '許可アカウント';
const REQ_SHEET_NAME = '申請中';
const ADMIN_PAGE_URL = 'https://uchiyamazion.github.io/sion-portal/access/';

// 初回だけ実行する関数：外部通信とスプレッドシートの権限の承認画面を出す
function authorizeOnce() {
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=test', { muteHttpExceptions: true });
  CacheService.getScriptCache().put('authorize_test', '1', 5);
  MailApp.getRemainingDailyQuota();   // 管理者へのメール通知の権限の承認用
  const id = PropertiesService.getScriptProperties().getProperty('ACL_SHEET_ID');
  if (id) { const sh = aclSheet_(); Logger.log('許可シート: ' + sh.getParent().getName() + ' / 登録 ' + Math.max(0, sh.getLastRow() - 1) + ' 件'); }
  Logger.log('承認OK。ACL_SHEET_ID=' + (id ? '設定あり' : '未設定（ALLOWED_EMAILSだけで動作）'));
}

// ---------- 許可リスト ----------
function listProp_(name) {
  const v = PropertiesService.getScriptProperties().getProperty(name) || '';
  return v.split(/[\s,;]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
}
function aclSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('ACL_SHEET_ID');
  if (!id) return null;
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(ACL_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ACL_SHEET_NAME);
    sh.getRange(1, 1, 1, 4).setValues([['メールアドレス', '名前', '権限', '登録日時']]);
  }
  return sh;
}
function reqSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('ACL_SHEET_ID');
  if (!id) return null;
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(REQ_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(REQ_SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['メールアドレス', '名前', '申請日時']]);
  }
  return sh;
}
function reqRows_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .map(r => ({ email: String(r[0]).trim().toLowerCase(), name: String(r[1] || ''), at: r[2] instanceof Date ? r[2].getTime() : 0 }))
    .filter(r => r.email);
}

function aclRows_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('acl_rows');
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* 再取得 */ } }
  let rows = [];
  try {
    const sh = aclSheet_();
    if (sh && sh.getLastRow() > 1) {
      rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
        .map(r => ({ email: String(r[0]).trim().toLowerCase(), name: String(r[1] || ''), role: String(r[2] || '') }))
        .filter(r => r.email);
    }
  } catch (err) { rows = []; }
  cache.put('acl_rows', JSON.stringify(rows), 60);
  return rows;
}
function allowedEmails_() { return listProp_('ALLOWED_EMAILS').concat(aclRows_().map(r => r.email)); }
function adminEmails_() { return listProp_('ADMIN_EMAILS').concat(aclRows_().filter(r => r.role === '管理者').map(r => r.email)); }

// ---------- IDトークンの確認 ----------
// 戻り値：{ ok:true, email } | { ok:false, reason:'unauthorized' } | { ok:false, reason:'forbidden', email }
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
  if (allowedEmails_().indexOf(email) < 0) return { ok: false, reason: 'forbidden', email: email };
  return { ok: true, email: email };
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- 利用申請（許可のない人も、Googleにログインしていれば申請できる） ----------
function aclRequestHandle_(p, a) {
  if (!a.email) return jsonOut_({ status: 'error', success: false, error: a.reason, data: a.reason, message: a.reason });
  if (a.ok) return jsonOut_({ status: 'success', success: true, data: { state: 'already_allowed' } });
  const sh = reqSheet_();
  if (!sh) return jsonOut_({ status: 'error', success: false, error: 'no_sheet', data: 'no_sheet', message: '申請を受け付けられません。管理者に直接連絡してください' });
  const cache = CacheService.getScriptCache();
  const rk = 'req_' + a.email;
  if (cache.get(rk)) return jsonOut_({ status: 'success', success: true, data: { state: 'already_requested' } });
  cache.put(rk, '1', 60);
  const name = String(p.name || '').slice(0, 60);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let isNew = false;
  try {
    const rows = reqRows_(sh);
    if (rows.some(r => r.email === a.email)) return jsonOut_({ status: 'success', success: true, data: { state: 'already_requested' } });
    if (rows.length >= 200) return jsonOut_({ status: 'error', success: false, error: 'full', data: 'full', message: '申請が多すぎます。管理者に直接連絡してください' });
    sh.appendRow([a.email, name, new Date()]);
    isNew = true;
  } finally { lock.releaseLock(); }
  if (isNew) notifyAdmins_(a.email, name);
  return jsonOut_({ status: 'success', success: true, data: { state: 'requested' } });
}
function notifyAdmins_(email, name) {
  try {
    const to = adminEmails_().filter((v, i, arr) => arr.indexOf(v) === i);
    if (!to.length) return;
    MailApp.sendEmail({
      to: to.join(','),
      subject: '【アクセス申請】' + email,
      body: '利用の申請がありました。\n\nメールアドレス：' + email + '\n名前：' + (name || '（未入力）') +
            '\n\n承認・却下は、次の管理画面で行ってください。\n' + ADMIN_PAGE_URL
    });
  } catch (err) { /* メール送信に失敗しても申請自体は有効 */ }
}

// ---------- 管理画面用の操作（acl_list / acl_add / acl_remove / acl_approve / acl_reject）。管理者だけが使える ----------
function aclHandle_(action, p, a) {
  const bad = (code, msg) => jsonOut_({ status: 'error', success: false, error: code, data: code, message: msg });
  if (!a.email) return bad(a.reason, a.reason);
  if (adminEmails_().indexOf(a.email) < 0) return bad('not_admin', '管理者のみ操作できます');
  const props = { me: a.email };
  const sheetId = PropertiesService.getScriptProperties().getProperty('ACL_SHEET_ID');
  const result = () => {
    CacheService.getScriptCache().remove('acl_rows');
    props.rows = aclRows_();
    props.pending = reqRows_(reqSheet_());
    props.propEmails = listProp_('ALLOWED_EMAILS');
    props.propAdmins = listProp_('ADMIN_EMAILS');
    props.sheetReady = !!sheetId;
    return jsonOut_({ status: 'success', success: true, data: props });
  };
  if (action === 'acl_list') {
    if (!sheetId) { props.rows = []; props.pending = []; props.propEmails = listProp_('ALLOWED_EMAILS'); props.propAdmins = listProp_('ADMIN_EMAILS'); props.sheetReady = false; return jsonOut_({ status: 'success', success: true, data: props }); }
    return result();
  }
  const sh = aclSheet_();
  if (!sh) return bad('no_sheet', 'スクリプト プロパティ ACL_SHEET_ID が未設定です');
  const email = String(p.email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return bad('bad_email', 'メールアドレスの形式が正しくありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const last = sh.getLastRow();
    const emails = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).trim().toLowerCase()) : [];
    const idx = emails.indexOf(email);
    const psh = reqSheet_();
    const pend = reqRows_(psh);
    const pidx = pend.findIndex(r => r.email === email);
    const dropPending = () => { if (pidx >= 0) psh.deleteRow(pidx + 2); };
    if (action === 'acl_add' || action === 'acl_approve') {
      const name = String(p.name || (pidx >= 0 ? pend[pidx].name : '') || '').slice(0, 60);
      const role = p.role === '管理者' ? '管理者' : '';
      if (idx >= 0) sh.getRange(idx + 2, 1, 1, 3).setValues([[email, name, role]]);
      else sh.appendRow([email, name, role, new Date()]);
      dropPending();
    } else if (action === 'acl_reject') {
      dropPending();
    } else if (action === 'acl_remove') {
      if (email === a.email) return bad('self', '自分自身は削除できません');
      if (idx >= 0) sh.deleteRow(idx + 2);
    } else {
      return bad('bad_action', '不明な操作です');
    }
  } finally { lock.releaseLock(); }
  return result();
}

// 許可されていれば null、そうでなければエラー応答（JSON）を返す
function authGuard_(e) {
  const p = (e && e.parameter) || {};
  let token = p.idToken || '';
  if (!token && e && e.postData && e.postData.contents) {
    try { token = (JSON.parse(e.postData.contents) || {}).idToken || ''; } catch (err) { /* JSON以外は無視 */ }
  }
  const a = verifyIdToken_(token);
  if (p.action === 'acl_request') return aclRequestHandle_(p, a);
  if (/^acl_/.test(p.action || '')) return aclHandle_(p.action, p, a);
  if (a.ok) return null;
  return jsonOut_({ status: 'error', success: false, ok: false, error: a.reason, data: a.reason, message: a.reason });
}
