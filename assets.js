// === BNI 素材フォルダ（共有Drive）の共通基盤 ===
// 共有フォルダのIDを1つ登録すると、その直下に素材用サブフォルダを自動作成し、
// テンプレート(pptx)・メンバー写真・生成物をすべてそこに保存する。

var ASSET_ROOT_KEY_ = 'BNI_ASSET_ROOT_FOLDER_ID';
var ASSET_SUB_ = { template: '01_テンプレート', photo: '02_メンバー写真', output: '03_生成物' };

// PowerPointテンプレートの種類と、slide1.xml に必須のシェイプID
var TEMPLATE_KINDS_ = {
  presen: { prop: 'BNI_TPL_PRESEN_ID', label: 'ビジタープレゼン（1人1枚）', ids: ['25', '27', '29'] },
  intro:  { prop: 'BNI_TPL_INTRO_ID',  label: 'ビジター紹介（3人1枚）',   ids: ['19','20','21','25','26','28','31','32','33'] },
  guest:  { prop: 'BNI_TPL_GUEST_ID',  label: 'ゲスト紹介（3人1枚）',     ids: ['19','20','21','25','26','28','31','32','33'] },
  dairi:  { prop: 'BNI_TPL_DAIRI_ID',  label: '代理紹介（3人1枚）',       ids: ['19','20','21','25','26','28','31','32','33'] }
};

// 共有リンク or ファイル/フォルダID から ID を取り出す（既存 processMemberListFromDrive と同じ流儀）
function extractDriveId_(s) {
  if (!s) return '';
  s = String(s).trim();
  var m = s.match(/\/folders\/([-\w]{15,})/) || s.match(/\/d\/([-\w]{15,})/) || s.match(/[?&]id=([-\w]{15,})/);
  if (m) return m[1];
  return /^[-\w]{15,}$/.test(s) ? s : '';
}

function getAssetSettings() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(ASSET_ROOT_KEY_) || '';
  var res = { ok: true, folderId: id, folderName: '', folderUrl: '', reachable: false, subFolders: [], message: '' };
  if (!id) { res.message = '未設定です。フォルダIDまたは共有リンクを入力して保存してください。'; return res; }
  try {
    var f = DriveApp.getFolderById(id);
    res.folderName = f.getName();
    res.folderUrl = f.getUrl();
    res.reachable = true;
    for (var k in ASSET_SUB_) {
      var sub = findChildFolder_(f, ASSET_SUB_[k]);
      res.subFolders.push({ kind: k, name: ASSET_SUB_[k], exists: !!sub, url: sub ? sub.getUrl() : '' });
    }
  } catch (e) {
    res.message = 'このIDのフォルダを開けません。IDが正しいか、あなたがアクセスできる共有フォルダかをご確認ください。';
  }
  return res;
}

function saveAssetSettings(linkOrId) {
  try {
    requireSheetAccess_();
    var id = extractDriveId_(linkOrId);
    if (!id) return { ok: false, message: 'フォルダIDを認識できませんでした。共有リンク（.../folders/xxxx）またはIDを入力してください。' };
    var folder;
    try { folder = DriveApp.getFolderById(id); }
    catch (e) { return { ok: false, message: 'このIDのフォルダを開けませんでした。IDが正しいか、アクセス権があるかをご確認ください。' }; }
    PropertiesService.getScriptProperties().setProperty(ASSET_ROOT_KEY_, id);
    // サブフォルダを用意
    for (var k in ASSET_SUB_) ensureChildFolder_(folder, ASSET_SUB_[k]);
    return { ok: true, message: '「' + folder.getName() + '」を素材フォルダに設定し、サブフォルダを用意しました。', status: getAssetSettings() };
  } catch (e) {
    console.error('[ASSET] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '保存中にエラーが発生しました: ' + (e && e.message ? e.message : e) };
  }
}

// ゴミ箱のフォルダは使わない（DriveApp はゴミ箱に入れたフォルダも名前で返す。前に消した同じ名前のフォルダを使うと、
// アップロードした写真がゴミ箱の中に入り、ドライブで見ている写真のフォルダは読まれなかった）
function findChildFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  while (it.hasNext()) {
    var f = it.next();
    if (!isTrashed_(f)) return f;
  }
  return null;
}
function isTrashed_(x) { try { return !!(x && x.isTrashed && x.isTrashed()); } catch (e) { return false; } }
function ensureChildFolder_(parent, name) {
  return findChildFolder_(parent, name) || parent.createFolder(name);
}

// 素材ルート。未設定ならスプレッドシートの親フォルダにフォールバック（設定しなくても動く）
function getAssetRootFolder_() {
  var id = PropertiesService.getScriptProperties().getProperty(ASSET_ROOT_KEY_);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var file = DriveApp.getFileById(getSS_().getId());
  return file.getParents().hasNext() ? file.getParents().next() : DriveApp.getRootFolder();
}
// 設定した素材フォルダを、この方のアカウントで開けないか（開けないときは、その理由の文。開ける・未設定なら空）。
// 開けないと上の getAssetRootFolder_ は別のフォルダを使うので、みんなで使う写真の索引などを作り直すときは止める
function assetRootUnreachable_() {
  var id = PropertiesService.getScriptProperties().getProperty(ASSET_ROOT_KEY_);
  if (!id) return '';
  try { DriveApp.getFolderById(id); return ''; }
  catch (e) {
    return '設定した「BNI 素材フォルダ」を、このアカウントでは開けません（共有されていない可能性があります）。'
      + '素材フォルダを編集者で共有してもらってから、もう一度お試しください。（' + (e && e.message ? e.message : e) + '）';
  }
}
// kind: 'template' | 'photo' | 'output'
function getAssetFolder_(kind) {
  return ensureChildFolder_(getAssetRootFolder_(), ASSET_SUB_[kind] || ASSET_SUB_.output);
}

// Driveの権限エラーは原因が分かりにくいので、次にやることを添えて返す。
// 「DriveApp.getFileById を呼び出す権限がありません」… 許可の画面で、Googleドライブの項目のチェックを外して許可したときに出る
function driveHelpHint_(e) {
  var msg = (e && e.message) ? e.message : String(e);
  if (/アクセスが拒否|Access denied|権限|permission|Authorization|承認/i.test(msg)) {
    return msg + '\n\nこのアカウントでは、Googleドライブへの許可が取れていない可能性があります'
      + '（はじめの許可の画面で、ドライブの項目にチェックが入っていなかった、など）。次のどちらかで許可し直してください。\n'
      + '・ウェブアプリで使っているとき … ページの上に出る赤い「Googleの許可をやり直す」を押し、'
      + '開いた画面で「すべて選択」にチェックを入れてから「続行」を押します。\n'
      + '・スプレッドシートのメニューから使っているとき … この画面をいったん閉じて、メニューの「🔧 動作確認」＞'
      + '「Googleの権限を確認・許可する」を実行し、表示される画面で「すべて選択」にチェックを入れて「続行」を押します'
      + '（許可を求める画面は、小窓（ダイアログ）の中には出せないため）。\n'
      + 'そのあと、もう一度お試しください。';
  }
  return msg;
}

// 作ったスライドのファイル名。「定例会20260930_（前半）09301412.pptx」のように、
// 頭に「定例会」と開催日、（ ）の中に種類、うしろに作った日時（月日時分）を付ける。
// 作るたびに別のファイルになるので、前に作ったものを上書きしない。同じ開催日のファイルがドライブで並ぶ
//   date … 開催日（Date）。分からなければ付けない
//   part … 「前半」「ビジタープレゼン」など
function slideFileName_(date, part, now) {
  var ymd = date ? Utilities.formatDate(date, 'Asia/Tokyo', 'yyyyMMdd') : '';
  return '定例会' + ymd + '_' + (part ? '（' + part + '）' : '')
       + Utilities.formatDate(now || new Date(), 'Asia/Tokyo', 'MMddHHmm') + '.pptx';
}

// 生成物を 03_生成物 に保存し、リンク共有を付けてURLを返す
function saveOutputFile_(blob, fileName) {
  var folder;
  try {
    folder = getAssetFolder_('output');
  } catch (e) {
    throw new Error('保存先フォルダを開けませんでした。' + driveHelpHint_(e));
  }
  // 同名ファイルがあれば置き換えではなく更新（URLを変えない）
  // ゴミ箱のファイルは使わない（DriveApp はゴミ箱に入れた同じ名前のファイルも返す）
  var it = folder.getFilesByName(fileName), file = null;
  while (it.hasNext() && !file) { var g = it.next(); if (!isTrashed_(g)) file = g; }
  try {
    if (file) {
      try { Drive.Files.update({}, file.getId(), blob); }
      catch (e) { file.setTrashed(true); file = folder.createFile(blob.setName(fileName)); }
    } else {
      file = folder.createFile(blob.setName(fileName));
    }
  } catch (e) {
    // 大きすぎて書き込めない（DriveApp で書けるのは50MBまで）ときは、ドライブに少しずつ送る（再開可能なアップロード）
    if (!SIZE_LIMIT_RE_.test(String(e && e.message ? e.message : e))) {
      throw new Error('「' + folder.getName() + '」にファイルを書き込めませんでした。' + driveHelpHint_(e));
    }
    try {
      if (file && !isTrashed_(file)) { try { file.setTrashed(true); } catch (e2) {} }
      file = DriveApp.getFileById(uploadLargeFile_(blob, fileName, folder.getId()));
      console.log('[DRIVE] 大きなファイルを分けて送りました: ' + fileName + ' ' + blob.getBytes().length + 'バイト');
    } catch (e3) {
      throw new Error('「' + folder.getName() + '」にファイルを書き込めませんでした（ファイルが大きすぎます。分けて送るのにも失敗しました: '
        + (e3 && e3.message ? e3.message : e3) + '）。ひな形の写真を圧縮する・使っていない動画や音を外すなどで、ひな形を小さくしてください（マニュアル「ひな形を小さくする」）。');
    }
  }
  // リンク共有は組織の設定で禁止されていることがある。
  // 共有できなくてもファイル自体は保存できているので、ここでは止めない。
  // ほかの方が作った同じ名前のファイルを更新したときは、共有を変えられないことがある（フォルダに「リンクを知っている全員」で
  // 入っている方は、ほかの方のファイルの共有を変えられない）。もうリンクで見られるようになっていれば、それで良い
  // フォルダが「リンクを知っている全員」で共有されていれば、中のファイルもそのままリンクで見られるので、共有は変えない
  var shared = true, shareError = '';
  if (!sharedWithLink_(file)) try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    shareError = String(e && e.message ? e.message : e);
    shared = sharedWithLink_(file);
    console.warn('[DRIVE] リンク共有を設定できませんでした: ' + shareError + (shared ? '（もうリンクで見られます）' : ''));
  }
  // getUrl() はドライブのプレビュー画面。pptxだとGoogleスライドで開かれてしまうので、
  // そのままダウンロードできるURLも返す。
  return { id: file.getId(), url: file.getUrl(), name: fileName, shared: shared, shareError: shared ? '' : shareError,
           downloadUrl: 'https://drive.google.com/uc?export=download&id=' + file.getId() };
}

// DriveApp・Drive.Files で書き込めない大きさのときのエラー（「ファイル サイズの上限を超えています」など）
var SIZE_LIMIT_RE_ = /サイズの上限|上限を超え|too large|exceeds the maximum|maximum (file )?size|size limit/i;
// 再開可能なアップロード（Drive API v3）で、少しずつ送って新しいファイルを作る。戻り値 ファイルのID
// 1回に送るのは 256KB の倍数（最後だけ端数）。Apps Script の1回の通信の上限（50MB）より小さく
var UPLOAD_CHUNK_ = 256 * 1024 * 40;                  // 10MB
function uploadLargeFile_(blob, fileName, folderId) {
  var bytes = blob.getBytes(), total = bytes.length, type = blob.getContentType() || 'application/octet-stream';
  var auth = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var start = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: Object.assign({ 'X-Upload-Content-Type': type, 'X-Upload-Content-Length': String(total) }, auth),
    payload: JSON.stringify({ name: fileName, parents: [folderId], mimeType: type })
  });
  var hs = start.getAllHeaders ? start.getAllHeaders() : start.getHeaders();
  var url = hs.Location || hs.location;
  if (start.getResponseCode() !== 200 || !url) throw new Error('アップロードを始められませんでした（' + start.getResponseCode() + ' ' + start.getContentText().slice(0, 200) + '）');
  for (var from = 0; from < total; from += UPLOAD_CHUNK_) {
    var to = Math.min(total, from + UPLOAD_CHUNK_);
    var res = UrlFetchApp.fetch(url, { method: 'put', muteHttpExceptions: true, contentType: type,
      headers: { 'Content-Range': 'bytes ' + from + '-' + (to - 1) + '/' + total }, payload: bytes.slice(from, to) });
    var code = res.getResponseCode();
    if (to < total ? code !== 308 : (code !== 200 && code !== 201)) {
      throw new Error('アップロードの途中で失敗しました（' + code + ' ' + res.getContentText().slice(0, 200) + '）');
    }
    if (to === total) return JSON.parse(res.getContentText()).id;
  }
  throw new Error('アップロードできませんでした（空のファイル）');
}

// === PowerPointテンプレートの登録 ===

function getTemplateStatus() {
  var props = PropertiesService.getScriptProperties(), list = [];
  for (var k in TEMPLATE_KINDS_) {
    var def = TEMPLATE_KINDS_[k], id = props.getProperty(def.prop) || '', row = {
      kind: k, label: def.label, requiredIds: def.ids.join(', '), registered: false, fileName: '', url: '', unreadable: ''
    };
    if (id) {
      // 登録してあるのに、この方のアカウントで開けない（共有されていない・ドライブの許可が無い・消した）ときは、
      // 「未登録」ではなくその理由を出す（未登録と思って登録し直すと、チャプター全体のテンプレートを差し替えてしまうため）
      try { var f = DriveApp.getFileById(id); row.registered = true; row.fileName = f.getName(); row.url = f.getUrl(); }
      catch (e) { row.unreadable = driveHelpHint_(e); }
    }
    list.push(row);
  }
  return { ok: true, templates: list, assets: getAssetSettings() };
}

// テンプレートpptxを検証して 01_テンプレート に保存する
function saveTemplateBase64(kind, base64, fileName) {
  try {
    var def = TEMPLATE_KINDS_[kind];
    if (!def) return { ok: false, message: 'テンプレートの種類が不正です。' };
    if (!base64) return { ok: false, message: 'ファイルデータが空です。' };
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), 'application/zip', fileName || (kind + '.pptx'));
    var check = validateTemplate_(blob, def.ids);
    if (!check.ok) return check;
    // 素材フォルダを開けない方が登録すると、ほかの方の開けない別のフォルダに置いて、チャプター全体のテンプレートを差し替えてしまう
    var unreachable = assetRootUnreachable_();
    if (unreachable) return { ok: false, message: unreachable };

    var folder = getAssetFolder_('template');
    var saveName = kind + '_' + (fileName || 'template.pptx');
    var it = folder.getFilesByName(saveName), file;
    var pptBlob = Utilities.newBlob(Utilities.base64Decode(base64),
      'application/vnd.openxmlformats-officedocument.presentationml.presentation', saveName);
    if (it.hasNext()) { file = it.next(); try { Drive.Files.update({}, file.getId(), pptBlob); } catch (e) { file.setTrashed(true); file = folder.createFile(pptBlob); } }
    else { file = folder.createFile(pptBlob); }
    PropertiesService.getScriptProperties().setProperty(def.prop, file.getId());
    console.log('[TPL] saved ' + kind + ' -> ' + file.getId());
    return { ok: true, message: '「' + def.label + '」のテンプレートを登録しました。'
               + (check.pages > 1 ? '（' + check.pages + 'ページありますが、使うのは1ページ目だけです。1ページ目を人数ぶん写して作ります）' : ''),
             status: getTemplateStatus() };
  } catch (e) {
    console.error('[TPL] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '登録中にエラーが発生しました: ' + driveHelpHint_(e) };
  }
}

// pptxの必須パーツと、slide1.xml 内の必須シェイプIDを確認する
function validateTemplate_(zipBlob, requiredIds) {
  var map;
  try { map = unzipToMap_(zipBlob); }
  catch (e) { return { ok: false, message: 'pptxファイルとして開けませんでした。PowerPointの .pptx をお選びください。' }; }
  var need = ['ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels', '[Content_Types].xml',
              'ppt/slides/slide1.xml', 'ppt/slides/_rels/slide1.xml.rels'];
  for (var i = 0; i < need.length; i++) {
    if (!map[need[i]]) return { ok: false, message: '対応するテンプレートではありません（' + need[i] + ' が見つかりません）。' };
  }
  var xml = map['ppt/slides/slide1.xml'].getDataAsString('UTF-8');
  var found = {}, text = {}, m, re = /<p:cNvPr[^>]*\sid="(\d+)"/g;
  while ((m = re.exec(xml)) !== null) found[m[1]] = true;
  // 文字を入れる枠（p:sp で、文字の入れ物 p:txBody があるもの）。写真・動画の番号が合っているだけでは足りない
  // （以前は、ビジター紹介のテンプレートをビジタープレゼンの欄で登録できてしまい、お名前が別の枠に入っていた）
  findSpRanges_(xml).forEach(function (r) {
    var sp = xml.substring(r.start, r.end), id = sp.match(/<p:cNvPr[^>]*\sid="(\d+)"/);
    if (id && /<p:txBody\b/.test(sp)) text[id[1]] = true;
  });
  var missing = [], notText = [];
  for (var j = 0; j < requiredIds.length; j++) {
    if (!found[requiredIds[j]]) missing.push(requiredIds[j]);
    else if (!text[requiredIds[j]]) notText.push(requiredIds[j]);
  }
  if (missing.length) {
    return { ok: false, message: '選んだ種類とテンプレートのレイアウトが一致しません（シェイプID ' + missing.join(', ') + ' が見つかりません）。' };
  }
  if (notText.length) {
    return { ok: false, message: '選んだ種類とテンプレートのレイアウトが一致しません（シェイプID ' + notText.join(', ')
      + ' が文字の枠ではありません）。別の種類のテンプレートを選んでいないか確かめてください。' };
  }
  return { ok: true, hasNotes: !!map['ppt/notesSlides/notesSlide1.xml'], pages: slideEntries_(map).length };
}

function getTemplateBlob_(kind) {
  var def = TEMPLATE_KINDS_[kind];
  if (!def) return null;
  var id = PropertiesService.getScriptProperties().getProperty(def.prop);
  if (!id) return null;
  try { return DriveApp.getFileById(id).getBlob(); } catch (e) { return null; }
}

// === メンバー写真の管理 ===

// 氏名の正規化（全角/半角・空白を吸収して照合しやすくする）
function normName_(x) {
  return String(x || '').normalize('NFKC').replace(/[\s　]/g, '').trim();
}

// 写真と名簿の照合に使う形（normName_ に加えて、よくある異体字を同じ字にする。ファイル名を
// 「高橋」、名簿を「髙橋」と書いても合うように）。名簿のお名前・ファイル名の両方をこの形にして比べる
var PHOTO_VARIANTS_ = { '髙': '高', '﨑': '崎', '嵜': '崎', '邉': '辺', '邊': '辺', '濵': '浜', '濱': '浜', '齋': '斎', '齊': '斉',
                        '德': '徳', '槇': '槙', '櫻': '桜', '澤': '沢', '廣': '広', '國': '国', '眞': '真',
                        '惠': '恵', '曻': '昇', '瀨': '瀬', '藪': '薮', '桒': '桑' };
function photoKey_(x) {
  var k = normName_(x).replace(/(さん|様|さま)$/, '');
  return k.replace(/[\s\S]/g, function (c) { return PHOTO_VARIANTS_[c] || c; });
}
// ファイル名 → 照合に使うお名前の形。「氏名.jpg」「氏名__識別子.png」のほか、「氏名_261029.jpg」のように
// _ が1つ・お名前のうしろに日付の数字のものも、お名前の部分だけで照合する（お名前に _ や数字は入らないため）
function photoFileKey_(fn) {
  var base = String(fn || '').replace(/\.[^.]+$/, '');
  return photoKey_(base.split('_')[0].replace(/[\s　]*[-－‐]?[0-9０-９]+$/, ''));
}
// アップロードの前の確かめ：ファイル名ごとに、名簿のどなたの写真か（合わなければ ''）と、名簿のお名前の一覧
function matchPhotoFileNames(fileNames) {
  var members = [];
  try { members = (getMemberMaster({ membersOnly: true }).members || []).map(function (m) { return m.name; }); } catch (e) {}
  members = members.concat(superSupporterNames_());                    // スーパーサポーター（他チャプターの方）の写真も入れられる
  var byKey = {};
  members.forEach(function (n) { byKey[photoKey_(n)] = n; });
  return { ok: true, members: members,
           items: (fileNames || []).map(function (f) { return { file: f, member: byKey[photoFileKey_(f)] || '' }; }) };
}

// 写真を探すフォルダ：02_メンバー写真（素材フォルダの中に同じ名前のフォルダがいくつもあれば全部）と、その中のフォルダ
// （アップロード用のリンク・フォームから入れた写真は、中に作られたフォルダに入ることがある）
function photoFolders_() {
  var main = getAssetFolder_('photo'), out = [main], seen = {};
  var idOf = function (f) { try { return f.getId(); } catch (e) { return String(out.length); } };
  seen[idOf(main)] = true;
  try {
    var it = getAssetRootFolder_().getFoldersByName(ASSET_SUB_.photo);
    while (it.hasNext()) { var f = it.next(); if (!isTrashed_(f) && !seen[idOf(f)]) { seen[idOf(f)] = true; out.push(f); } }
  } catch (e) {}
  for (var i = 0, n = out.length; i < n; i++) {
    try {
      var sub = out[i].getFolders();
      while (sub.hasNext()) { var g = sub.next(); if (!isTrashed_(g) && !seen[idOf(g)]) { seen[idOf(g)] = true; out.push(g); } }
    } catch (e) {}
  }
  return out;
}

// 写真を 02_メンバー写真 に保存。items = [{name, base64, mimeType}]
function uploadMemberPhotosBase64(items) {
  try {
    if (!items || !items.length) return { ok: false, message: '写真が選択されていません。' };
    var unreachable = assetRootUnreachable_();   // 開けないと、みんなの見えない別のフォルダに入れてしまうため
    if (unreachable) return { ok: false, message: unreachable };
    var folder = getAssetFolder_('photo'), saved = 0, names = [], rejected = [], stray = [];
    var known = {};
    try { (getMemberMaster({ membersOnly: true }).members || []).forEach(function (m) { known[photoKey_(m.name)] = true; }); } catch (e) { known = null; }
    if (known) superSupporterNames_().forEach(function (n) { known[photoKey_(n)] = true; });
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      if (!it || !it.base64) continue;
      var fname = it.name || ('photo' + i + '.jpg');
      // HEIC等、ブラウザで表示できない形式は受け付けない（保存しても表示されないため）
      if (!PHOTO_EXT_.test(fname)) { rejected.push(fname); continue; }
      var blob = Utilities.newBlob(Utilities.base64Decode(it.base64), it.mimeType || 'image/jpeg', fname);
      var ex = folder.getFilesByName(blob.getName()), f = null;
      while (ex.hasNext() && !f) { var g = ex.next(); if (!isTrashed_(g)) f = g; }   // ゴミ箱の同じ名前のファイルは差し替えない
      if (f) { try { Drive.Files.update({}, f.getId(), blob); } catch (e) { f.setTrashed(true); folder.createFile(blob); } }
      else folder.createFile(blob);
      saved++; names.push(blob.getName());
      if (known && !known[photoFileKey_(blob.getName())]) stray.push(blob.getName());
    }
    console.log('[PHOTO] saved=' + saved + ' rejected=' + rejected.length);
    var m = saved + '枚の写真を保存しました。';
    if (rejected.length) m += '\n⚠ 表示できない形式のため保存しませんでした（' + rejected.length + '件: ' + rejected.slice(0, 5).join('、') + '）。JPEG・PNG・GIF・WebP のいずれかに変換してください。';
    if (stray.length) m += '\n⚠ 名簿のどなたとも合わないファイル名でした（' + stray.length + '件: ' + stray.slice(0, 5).join('、')
      + '）。このままでは使われません。ファイル名を名簿と同じお名前にしてください。';
    // 保存した写真をすぐ使えるように、写真索引も作り直す（写真は索引から探すので、作り直すまでは「写真が見つからない方」のままだった）
    var index = null;
    if (saved) {
      index = rebuildPhotoIndex();
      m += '\n' + (index.ok ? index.message : '⚠ 写真索引を作り直せませんでした（' + index.message + '）。「索引を作り直す」を押してください。');
    }
    return { ok: true, message: m, saved: saved, names: names, rejected: rejected, stray: stray, index: index };
  } catch (e) {
    console.error('[PHOTO] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '写真の保存中にエラーが発生しました: ' + (e && e.message ? e.message : e) };
  }
}

// ブラウザで表示できる画像形式（JPEG・PNG・GIF・WebP）
var PHOTO_EXT_ = /\.(jpe?g|png|gif|webp)$/i;
// 画像ではあるがブラウザで表示できない形式。iPhoneのHEICが代表例
var NON_DISPLAY_IMAGE_EXT_ = /\.(heic|heif|bmp|tiff?|avif|raw|cr2|nef|arw|psd)$/i;

// 写真フォルダを走査して「写真索引」シートを作り直す。
// 同じ人に複数の写真がある場合は、新しいものを採用する（毎回同じ結果になるように）。
// 新しさは「フォルダに入れた日時」と「更新日時」の新しい方で比べる。ドライブの画面やアップロード用のリンクから入れた写真は、
// 更新日時が手元のファイルの日時（撮った日など）のままになり、前からある写真より古く見えることがあるため。
// 4列目の「版」（更新日時）は、画面の写真の控え（キャッシュ）の見分けに使う（同じファイル名で入れ直すとファイルIDが変わらないため）
function rebuildPhotoIndex() {
  try {
    // 素材フォルダを開けない方が作り直すと、別のフォルダ（写真の無いフォルダ）を調べて、みんなの索引を空にしてしまう
    var unreachable = assetRootUnreachable_();
    if (unreachable) return { ok: false, message: unreachable };
    var folders = photoFolders_(), cand = [], unsupported = [], trashed = 0;
    for (var fi = 0; fi < folders.length; fi++) {
    var it = folders[fi].getFiles();
    while (it.hasNext()) {
      var f = it.next(), fn = f.getName();
      if (isTrashed_(f)) { trashed++; continue; }        // ゴミ箱に入れた写真は使わない（DriveApp はフォルダの中のゴミ箱のファイルも返す）
      if (!PHOTO_EXT_.test(fn)) {
        // 画像として置かれたのに表示できない形式（HEIC等）だけを知らせる。
        // 説明書などの画像以外のファイルが混ざっていても警告は出さない。
        if (NON_DISPLAY_IMAGE_EXT_.test(fn) || /^image\//i.test(f.getMimeType() || '')) unsupported.push(fn);
        continue;
      }
      // 「氏名__ハッシュ.png」「氏名.jpg」どちらにも対応。__ 以降とスペースを落として氏名とする
      var base = fn.replace(/\.[^.]+$/, '');
      var nm = photoFileKey_(fn);
      if (!nm) continue;
      var upd = f.getLastUpdated().getTime(), made = 0;
      try { made = f.getDateCreated().getTime(); } catch (e) {}
      cand.push({ name: fn, key: nm, id: f.getId(), updated: Math.max(upd, made || 0), stamp: upd });
    }
    }

    // 同一人物の重複は「更新日時が新しい順」に並べ、先頭を採用する
    cand.sort(function (a, b) {
      if (a.key !== b.key) return a.key < b.key ? -1 : 1;
      return b.updated - a.updated;
    });
    var rows = [], dups = [], seen = {};
    for (var i = 0; i < cand.length; i++) {
      var c = cand[i];
      if (seen[c.key]) { dups.push(c.name); continue; }   // 2枚目以降は索引に入れない
      seen[c.key] = true;
      rows.push([c.name, c.key, c.id, String(c.stamp)]);
    }

    var ss = getSS_(), sh = ss.getSheetByName('写真索引');
    if (!sh) { sh = ss.insertSheet('写真索引'); sh.hideSheet(); }
    sh.clear();
    sh.appendRow(['ファイル名', '氏名(正規化)', 'ファイルID', '版']);
    if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);

    var msg = '写真索引を作り直しました（' + rows.length + '件）。';
    if (folders.length > 1) msg += '\n（写真のフォルダ ' + folders.length + 'か所から探しました：「' + ASSET_SUB_.photo + '」とその中のフォルダ・同じ名前のフォルダ）';
    if (dups.length) msg += '\n同じ人に複数の写真がありました。新しい方を採用しています（未使用 ' + dups.length + '件: ' + dups.slice(0, 5).join('、') + '）。';
    if (unsupported.length) msg += '\n⚠ 表示できない形式のため除外しました（' + unsupported.length + '件: ' + unsupported.slice(0, 5).join('、') + '）。JPEG・PNG・GIF・WebP のいずれかに変換してください。';
    console.log('[PHOTO] index rebuilt: ' + rows.length + ' dup=' + dups.length + ' unsupported=' + unsupported.length);
    return { ok: true, message: msg, total: rows.length, duplicated: dups, unsupported: unsupported };
  } catch (e) {
    console.error('[PHOTO] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '索引の作成中にエラーが発生しました: ' + (e && e.message ? e.message : e) };
  }
}

// 氏名から写真のファイルIDを引く（索引優先、無ければフォルダ走査）
function findPhotoIdForName_(name) {
  var e = photoIndexEntry_(name);
  return e ? e.id : '';
}
// 写真索引のその方の行 → { id, stamp（版。無い前の索引は ''）}。無ければ null
function photoIndexEntry_(name) {
  var key = photoKey_(name);
  if (!key) return null;
  var ss = getSS_(), sh = ss.getSheetByName('写真索引');
  if (sh) {
    var data = sh.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) if (photoKey_(data[i][1]) === key) return { id: String(data[i][2]), stamp: String(data[i][3] == null ? '' : data[i][3]) };
  }
  return null;
}

// 氏名配列 → {氏名: dataURI} のマップ（重いのでクライアントから20件ずつ呼ぶ）
// 一覧表示用のサムネイル。Driveのサムネイル（220px程度）をbase64で返す。
// 写真の実体は1人あたり数MBあり、49名分を送ると数十MBになって非常に遅い。
// サムネイルなら1人あたり10〜20KB程度で済む。
//
// 画面から drive.google.com のサムネイルURLを直接読み込む方法も試したが、
// ダイアログのiframeからの画像リクエストにはGoogleのログイン情報が付かず
// （第三者Cookieが送られない）、写真が1枚も出なかった。
// そのためサーバー側で取得して渡している。
function getMemberPhotoThumbs(names) {
  try {
    var cache = CacheService.getScriptCache(), map = {}, miss = [];
    for (var i = 0; i < (names || []).length; i++) {
      var name = names[i], ent = photoIndexEntry_(name), id = ent ? ent.id : '';
      if (!id) { miss.push(name); continue; }
      // 控えは写真の版ごと（同じファイル名で入れ直すと、ファイルIDは同じまま中身が変わる。版を入れないと前の写真の控えが6時間出ていた）
      var key = 'thumb_' + id + (ent.stamp ? '_' + ent.stamp : ''), hit = null;
      try { hit = cache.get(key); } catch (e) {}
      if (hit) { map[name] = hit; continue; }
      try {
        var f = DriveApp.getFileById(id), b = null;
        try { b = f.getThumbnail(); } catch (e) {}   // 形式によっては作られない
        if (!b) b = f.getBlob();
        var data = 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,'
                 + Utilities.base64Encode(b.getBytes());
        map[name] = data;
        // CacheService は1件100KBまで。入らないものは諦めて毎回取りに行く
        if (data.length < 99000) { try { cache.put(key, data, 21600); } catch (e) {} }
      } catch (e) { miss.push(name); }
    }
    return { ok: true, map: map, missing: miss };
  } catch (e) {
    return { ok: false, message: '写真の取得に失敗しました: ' + (e && e.message ? e.message : e), map: {} };
  }
}

// 実体が必要な場面（PDFへの埋め込みなど）や、サムネイルが表示できなかったときの控え
// missing … 写真を登録していない方。
// gone … 写真の一覧（写真索引）にあるのに、ファイルが見つからない（削除した・見る権限が無い）方。
// failed … 写真はあるのに、ほかの理由（一時的なエラーなど）で読めなかった方（メンバーブックのPDFでは、欠けたまま出さずに止める）
function getMemberPhotosBase64(names) {
  try {
    var map = {}, miss = [], gone = [], failed = [];
    for (var i = 0; i < (names || []).length; i++) {
      var id = findPhotoIdForName_(names[i]);
      if (!id) { miss.push(names[i]); continue; }
      try {
        var b = DriveApp.getFileById(id).getBlob();
        map[names[i]] = 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
      } catch (e) {
        if (/No item with the given ID|not found|見つか/i.test(String(e && e.message ? e.message : e))) gone.push(names[i]);
        else failed.push(names[i]);
      }
    }
    return { ok: true, map: map, missing: miss, gone: gone, failed: failed };
  } catch (e) {
    return { ok: false, message: '写真の取得に失敗しました: ' + (e && e.message ? e.message : e), map: {} };
  }
}

function getPhotoOverview() {
  var idx = { total: 0 };
  try {
    var sh = getSS_().getSheetByName('写真索引');
    idx.total = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
  } catch (e) {}
  var members = [], unmatched = [];
  try {
    members = getMemberMaster().members || [];
    for (var i = 0; i < members.length; i++) if (!findPhotoIdForName_(members[i].name)) unmatched.push(members[i].name);
  } catch (e) {}
  // 名簿のどなたとも合わない写真（ファイル名のお名前が名簿と違う。これがあると「写真が見つからない」になる）
  var strays = [], folderUrl = '';
  try {
    var keys = {};
    members.forEach(function (m) { keys[photoKey_(m.name)] = true; });
    superSupporterNames_().forEach(function (n) { keys[photoKey_(n)] = true; });   // スーパーサポーターの写真は「合わない写真」にしない
    var sh2 = getSS_().getSheetByName('写真索引');
    var rows = sh2 ? sh2.getDataRange().getValues().slice(1) : [];
    rows.forEach(function (r) { if (r[0] && !keys[photoKey_(r[1])]) strays.push(String(r[0])); });
  } catch (e) {}
  try { folderUrl = getAssetFolder_('photo').getUrl(); } catch (e) {}
  var supportersNoPhoto = superSupporterNames_().filter(function (n) { return !findPhotoIdForName_(n); });
  return { ok: true, indexed: idx.total, memberCount: members.length, unmatched: unmatched, strays: strays, supportersNoPhoto: supportersNoPhoto,
           folderUrl: folderUrl, assets: getAssetSettings() };
}
