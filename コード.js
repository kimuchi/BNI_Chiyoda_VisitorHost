// Copyright Mitsunori KIMURA

// 反映されたか確かめるための版。変更したら日付を更新する。
// clasp push / デプロイが効いているかは、これを画面で見れば分かる。
var SYSTEM_VERSION_ = '2026-12-15a';

function getSystemVersion() { return SYSTEM_VERSION_; }

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  // ウェブアプリには「開いているスプレッドシート」が無いので、
  // ここでIDを控えておく。これを忘れるとウェブアプリ側が何も出来ない。
  try { getSS_(); } catch (e) {}
  // メニューは項目が増えすぎると探しづらくなるため、毎週使うものだけを第1階層に置き、
  // それ以外は用途ごとのサブメニューにまとめている。全機能は「メニュー画面」からも開ける。
  ui.createMenu('名簿システム')
    .addItem('🏠 メニュー画面をひらく', 'openHomeDialog')
    .addSeparator()
    .addItem('1. CSVから名簿・PDF作成', 'openCsvDialog')
    .addItem('2. メールの確認・一括送信', 'openEmailDialog')
    .addItem('3. ルーム・オリエン割り振り表', 'openAllocationDialog')
    .addItem('4. 作成済みPDFの確認', 'openPdfLinksDialog')
    .addItem('5. ビジター情報の投稿文', 'openVisitorPostDialog')
    .addSubMenu(ui.createMenu('📝 役職ごとの入力（定例会の準備）')
      .addItem('入力状況の一覧・事前MTGのパワポ', 'openRoleStatusDialog')
      .addItem('スピーカーローテーション（書記兼会計）', 'openSpeakerRotationDialog')
      .addSeparator()
      .addItem('プレジデント', 'openRoleInputPresident')
      .addItem('バイスプレジデント', 'openRoleInputVice')
      .addItem('書記兼会計', 'openRoleInputSecretary')
      .addItem('ビジターホストコーディネーター', 'openRoleInputVhc')
      .addItem('メンターコーディネーター', 'openRoleInputMentor')
      .addItem('エデュケーションコーディネーター', 'openRoleInputEc')
      .addItem('webマスター', 'openRoleInputWeb')
      .addItem('メンバーサポート委員', 'openRoleInputSupport')
      .addItem('トレーニング委員', 'openRoleInputTraining')
      .addItem('イベント委員＆1to1促進委員', 'openRoleInputEvent')
      .addItem('BCP委員', 'openRoleInputBcp')
      .addItem('スプレディング委員', 'openRoleInputSpreading')
      .addItem('グローバルビジネスコーディネーター', 'openRoleInputGbc'))
    .addSeparator()
    .addSubMenu(ui.createMenu('📊 スライド・冊子をつくる')
      .addItem('ビジター・代理スライド作成', 'openVisitorSlideDialog')
      .addItem('定例会スライド（前半）', 'openMeetingFirstDialog')
      .addItem('定例会スライド（後半）', 'openMeetingSecondDialog')
      .addItem('トークスクリプト（台本）', 'openTalkScriptDialog')
      .addItem('チャプターサクセスミーティング', 'openSuccessMeetingDialog')
      .addItem('メンバーブックの編集・PDF出力', 'openMemberBookEditorDialog')
      .addItem('Zoom入室案内の作成', 'openZoomGuideDialog'))
    .addSubMenu(ui.createMenu('🎯 抽選ルーレット')
      .addItem('ビジター招待数をH列に入れる', 'menuFillRouletteVisitorCounts')
      .addItem('シートにボタンを置く', 'setupRouletteButton'))
    .addSubMenu(ui.createMenu('🗂 シートの整理')
      .addItem('アーカイブして整理する', 'openArchiveDialog')
      .addItem('アーカイブを全て表示に戻す', 'menuUnarchiveAll'))
    .addSubMenu(ui.createMenu('⚙️ 設定')
      .addItem('チャプター（名前・期・定例会の回数・プレゼンの秒数）', 'openChapterSettingsDialog')
      .addItem('BNI統計情報（月次更新）', 'openBniStatsDialog')
      .addItem('足りないシートを作る（ルーティンチェックシートなど）', 'menuCreateMissingSheets')
      .addSeparator()
      .addItem('BNI 素材フォルダ', 'openAssetSettingsDialog')
      .addItem('メンバー名簿', 'openMemberMasterDialog')
      .addItem('メンバー写真', 'openMemberPhotoDialog')
      .addItem('スーパーサポーター', 'openSuperSupportersDialog')
      .addItem('パワーチーム', 'openPowerTeamDialog')
      .addSeparator()
      .addItem('PowerPointテンプレート（ビジター用）', 'openTemplateFileDialog')
      .addItem('大きなスライド（定例会など）', 'openBigTemplateDialog')
      .addSeparator()
      .addItem('Spreadingから名簿を更新', 'openSpreadingDialog')
      .addItem('メンバーリスト(OCR)の更新', 'openPdfDialog')
      .addItem('メンバーリスト(OCR)の更新（ダイアログなし）', 'importMemberListSimple')
      .addItem('メンバーブック(PDF)の更新', 'openMemberBookDialog')
      .addItem('AI参考資料', 'openAiDocsDialog')
      .addSeparator()
      .addItem('休会日', 'openHolidayDialog')
      .addItem('メールテンプレート', 'openTemplateDialog')
      .addItem('割り振り表の特記事項', 'openAllocationNoteDialog')
      .addItem('ビジターホスト・優先順位', 'openVisitorHostDialog')
      .addItem('Gemini API・モデル', 'openApiSettingsDialog'))
    .addSubMenu(ui.createMenu('🔧 動作確認')
      .addItem('メール送信のテスト（代理送信の Web App）', 'menuTestMailSending')
      .addItem('Gemini接続テスト', 'testGeminiConnection')
      .addItem('Googleの権限を確認・許可する', 'authorizeDriveAccess')
      .addItem('準備状況と実行アカウントを確認', 'diagnoseHomeStatus')
      .addItem('ダイアログが真っ白なときの確認', 'diagnoseDialogFiles'))
    .addSeparator()
    .addItem('❓ 使い方（ヘルプ）', 'openManualDialog')
    .addToUi();
  // 空のスプレッドシートで初めて開いたときは、使うシートを作る（初回の準備。setup_srv.js）
  try { setupOnOpen_(); } catch (e) { console.error('[SETUP] ' + (e && e.stack ? e.stack : e)); }
}

function openCsvDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createTemplateFromFile('dialog').evaluate().setWidth(1000).setHeight(700), 'データの確認・PDF作成'); }
function openHolidayDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('holiday').setWidth(450).setHeight(400), '休会日の管理'); }
function openPdfDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('pdf').setWidth(620).setHeight(700), 'メンバーリスト(OCR)の読み取り'); }

// === ダイアログを使わないメンバーリスト(OCR)取り込み ===
// ダイアログの中身は googleusercontent.com という別ドメインのiframeで表示されるため、
// ブラウザの設定や拡張機能の影響で真っ白になることがある。
// ui.prompt / ui.alert はスプレッドシート自身が描くのでiframeを使わず、その影響を受けない。
// （権限確認の画面が出ているのに、ダイアログだけ真っ白、という状況で使う）
function importMemberListSimple() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('メンバーリスト(OCR)の取り込み',
    'PDFの共有リンク、またはファイルIDを貼り付けてOKを押してください。\n\n'
    + '空のままOKを押すと、BNI素材フォルダに置かれている一番新しいPDFを読み取ります。',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  var target = String(res.getResponseText() || '').trim(), usedName = '';
  if (!target) {
    var found = findNewestPdfInAssetFolder_();
    if (!found) {
      ui.alert('メンバーリスト(OCR)の取り込み',
        '❌ BNI素材フォルダにPDFが見つかりませんでした。\n\n'
        + 'PDFをそのフォルダに置くか、共有リンクを貼り付けてもう一度お試しください。',
        ui.ButtonSet.OK);
      return;
    }
    target = found.getId();
    usedName = found.getName();
  }

  var r;
  try { r = processMemberListFromDrive(target); }
  catch (e) { r = { ok: false, message: '取り込み中に例外が発生しました: ' + (e && e.message ? e.message : e) }; }
  var head = usedName ? '読み取ったファイル: ' + usedName + '\n\n' : '';
  if (!r || !r.ok || !r.preview) {
    ui.alert('メンバーリスト(OCR)の取り込み', (r && r.ok ? '✅ ' : '❌ ') + head + ((r && r.message) || '結果を取得できませんでした。'), ui.ButtonSet.OK);
    return;
  }
  // 読み取った内容を見せて、確かめてから名簿に反映する
  var ans = ui.alert('メンバーリスト(OCR)の取り込み（確認）',
    head + ocrSummaryText_(r.summary, false) + '\n\nこの内容で「メンバー名簿」に反映しますか？（名簿の行は氏名で探します）',
    ui.ButtonSet.OK_CANCEL);
  if (ans !== ui.Button.OK) { ui.alert('メンバーリスト(OCR)の取り込み', '名簿は変えていません。', ui.ButtonSet.OK); return; }
  // PDFに無い方（退会された方）を名簿から消すか
  var sm = r.summary, rm = [];
  if (sm.missing.length) {
    var why = sm.gaps.length ? '\n\n※ PDFの番号に抜けがあります（No ' + sm.gaps.slice(0, 8).join('・') + (sm.gaps.length > 8 ? ' ほか' : '')
                              + '）。読み取れなかった方かもしれません。'
            : sm.adds.length ? '\n\n※ 新しく足す方がいます。氏名の書き方が違うだけの同じ方なら、消さないでください。' : '';
    var a2 = ui.alert('メンバーリスト(OCR)の取り込み（PDFに無い方）',
      'PDFに無い方が ' + sm.missing.length + '名います：\n'
      + sm.missing.map(function (x) { return (x.no ? 'No' + x.no + ' ' : '') + x.name; }).join('\n')
      + '\n\n退会された方なら、名簿から消しますか？\n「はい」… 名簿から消します（「取り込む前に戻す」で戻せます）\n「いいえ」… 名簿に残します' + why,
      ui.ButtonSet.YES_NO_CANCEL);
    if (a2 !== ui.Button.YES && a2 !== ui.Button.NO) { ui.alert('メンバーリスト(OCR)の取り込み', '名簿は変えていません。', ui.ButtonSet.OK); return; }
    if (a2 === ui.Button.YES) rm = sm.missing.map(function (x) { return x.name; });
  }
  var done = applyMemberListOcr(r.extracted, rm);
  ui.alert('メンバーリスト(OCR)の取り込み', (done && done.ok ? '✅ ' : '❌ ') + ((done && done.message) || '結果を取得できませんでした。'), ui.ButtonSet.OK);
}

// BNI素材フォルダ直下にある、一番新しいPDFを探す
function findNewestPdfInAssetFolder_() {
  try {
    var it = getAssetRootFolder_().getFilesByType(MimeType.PDF), best = null;
    while (it.hasNext()) {
      var f = it.next();
      if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f;
    }
    return best;
  } catch (e) {
    console.warn('[OCR] 素材フォルダを参照できません: ' + (e && e.message ? e.message : e));
    return null;
  }
}

// ダイアログが真っ白になるときの切り分け。
// サーバー側（GAS）にHTMLの中身があるかどうかを実際に読み出して確かめる。
// ここで「中身がある」なら原因はブラウザ側にある。
// ダイアログの中身は googleusercontent.com という別ドメインから読み込まれるため、
// ブラウザが第三者Cookieを止めていると、枠と題名だけが出て中身が真っ白になる。
function diagnoseDialogFiles() {
  var ui = SpreadsheetApp.getUi();
  var files = ['pdf', 'dialog', 'allocation', 'email', 'pdf_links', 'member_master',
               'memberbook_editor', 'memberbook_render', 'slides_visitor', 'slides_meeting_first', 'slides_meeting_second',
               'menu_home', 'manual', 'spreading', 'zoom_guide', 'archive', 'role_input', 'premtg_template'];
  var lines = [], ng = 0;
  for (var i = 0; i < files.length; i++) {
    try {
      var c = HtmlService.createHtmlOutputFromFile(files[i]).getContent();
      var n = c ? c.length : 0;
      if (n < 50) { ng++; lines.push('❌ ' + files[i] + ' … ' + n + '文字（空）'); }
      else lines.push('✅ ' + files[i] + ' … ' + n + '文字');
    } catch (e) {
      ng++;
      lines.push('❌ ' + files[i] + ' … 読めません: ' + (e && e.message ? e.message : e));
    }
  }
  var head = '今のコードの版: ' + SYSTEM_VERSION_ + '\n'
           + '（clasp push やデプロイが効いていれば、ここが最新の日付になります）\n\n';
  if (ng) {
    head += '❌ ' + ng + '件のHTMLに中身がありません。\n'
         + 'clasp push が正しく反映されていない可能性があります。\n'
         + 'もう一度 clasp push を実行してから、この確認をやり直してください。\n\n';
  } else {
    head += '✅ サーバー側は正常です（全ファイルに中身があります）。\n\n'
         + 'それでもダイアログが真っ白なら、原因はブラウザ側です。\n'
         + 'ダイアログの中身は googleusercontent.com という別ドメインから\n'
         + '読み込まれるため、ブラウザが「第三者Cookie」を止めていると\n'
         + '枠と題名だけが出て中身が表示されません。\n\n'
         + '・アドレスバーの目のアイコン（Cookieがブロックされた印）から許可する\n'
         + '・またはブラウザの設定で googleusercontent.com のCookieを許可する\n'
         + '・シークレットウィンドウや別のブラウザでも試してみてください\n\n';
  }
  ui.alert('ダイアログの中身の確認', head + lines.join('\n'), ui.ButtonSet.OK);
}
function openMemberBookDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('memberbook').setWidth(450).setHeight(250), 'メンバーブックの登録・更新'); }
function openTemplateDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('template').setWidth(600).setHeight(750), 'メールテンプレート設定'); }
function openAllocationNoteDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('allocation_note').setWidth(500).setHeight(400), '割り振り表の特記事項設定'); }
function openEmailDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('email').setWidth(800).setHeight(650), 'メールの確認・送信'); }
function openAllocationDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('allocation').setWidth(1000).setHeight(750), '割り振り表の作成'); }
function openVisitorHostDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('visitor_host').setWidth(400).setHeight(500), 'ビジターホストの設定'); }
function openApiSettingsDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('api_settings').setWidth(450).setHeight(350), 'Gemini API・モデル設定'); }
function openPdfLinksDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('pdf_links').setWidth(450).setHeight(400), '作成済みPDFの確認'); }
function openManualDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('manual').setWidth(900).setHeight(720), '名簿システム 使い方ガイド'); }
function openAssetSettingsDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('asset_settings').setWidth(620).setHeight(560), 'BNI 素材フォルダの設定'); }
function openTemplateFileDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('template_files').setWidth(620).setHeight(640), 'PowerPointテンプレートの登録'); }
function openSuccessMeetingDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('success_meeting').setWidth(1100).setHeight(760), 'チャプターサクセスミーティング'); }
function openPowerTeamDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('powerteam_settings').setWidth(860).setHeight(680), 'パワーチーム'); }
function openSuperSupportersDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('super_supporters').setWidth(720).setHeight(560), 'スーパーサポーター'); }
function openMemberPhotoDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('member_photos').setWidth(620).setHeight(620), 'メンバー写真の管理'); }
function openArchiveDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('archive').setWidth(560).setHeight(620), 'シートの整理（アーカイブ）'); }
function openAiDocsDialog() { SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('ai_documents').setWidth(550).setHeight(500), 'AI参考資料の管理'); }

// AI参考資料の一覧（開けるものだけ）。開けない登録は消さない
// （以前は、そのファイルを見る権限の無い方が一覧を開いたり、割り振りのAIを使ったりしただけで、全員ぶんの登録を消していた）
function getAiDocuments() {
  var json = PropertiesService.getScriptProperties().getProperty('AI_REF_DOCS');
  if (!json) return [];
  var docs = JSON.parse(json), result = [];
  for (var i = 0; i < docs.length; i++) {
    try { DriveApp.getFileById(docs[i].id); result.push(docs[i]); } catch(e) {}
  }
  return result;
}

function uploadAiDocumentBlob_(blob) {
  requireSheetAccess_();
  var ss = getSS_(), file = DriveApp.getFileById(ss.getId());
  var folder = file.getParents().hasNext() ? file.getParents().next() : DriveApp.getRootFolder();
  var uploaded = folder.createFile(blob);
  var docs = JSON.parse(PropertiesService.getScriptProperties().getProperty('AI_REF_DOCS') || '[]');   // 開けない登録も残す
  docs.push({ id: uploaded.getId(), name: uploaded.getName(), uploadedAt: new Date().toISOString().slice(0, 10) });
  PropertiesService.getScriptProperties().setProperty('AI_REF_DOCS', JSON.stringify(docs));
  return { msg: "「" + uploaded.getName() + "」を登録しました。", docs: getAiDocuments() };
}

// ダイアログからは base64 文字列で受け取る（フォーム＋ファイル送信は環境により
// サーバー関数に到達せず「サーバーエラー」になるため使用しない）
function uploadAiDocumentBase64(base64, name, mimeType) {
  try {
    console.log("[AIDOC] upload start name=" + name + " mime=" + mimeType + " b64len=" + (base64 ? base64.length : 0));
    if (!base64) return { error: "ファイルデータが空です。もう一度お試しください。" };
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType || "application/octet-stream", name || "document");
    return uploadAiDocumentBlob_(blob);
  } catch (e) {
    console.error("[AIDOC] exception: " + (e && e.stack ? e.stack : e));
    return { error: "登録中にエラーが発生しました: " + (e && e.message ? e.message : e) };
  }
}

// 旧方式（フォーム送信）互換用
function uploadAiDocument(formObject) {
  return uploadAiDocumentBlob_(formObject.docFile);
}

function deleteAiDocument(fileId) {
  requireSheetAccess_();
  var docs = JSON.parse(PropertiesService.getScriptProperties().getProperty('AI_REF_DOCS') || '[]'), newDocs = [];
  for (var i = 0; i < docs.length; i++) {
    if (docs[i].id === fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch(e) {} }
    else newDocs.push(docs[i]);
  }
  PropertiesService.getScriptProperties().setProperty('AI_REF_DOCS', JSON.stringify(newDocs));
  return getAiDocuments();
}

// 作成済みPDFの確認。メールと同じく「次回の定例会」（無ければ直近）の開催日のPDFを出す。
// 以前は「最後に作ったPDF」をそれぞれ出していたため、前の回を作り直したあとなどに、
// 名簿と割り振り表で別の開催日のリンクが並ぶことがあった
function getPdfLinks() {
  var props = PropertiesService.getScriptProperties(), ctx = getEmailContext();
  var pick = null;
  if (ctx.ok) for (var i = 0; i < ctx.sheets.length; i++) if (ctx.sheets[i].sheet === ctx.defaultSheet) pick = ctx.sheets[i];
  return {
    visitorList: pick ? visitorPdfUrlOf_(pick.sheet) : "",
    allocation: pick && pick.key ? allocationPdfUrlOf_(pick.key) : "",
    memberBook: props.getProperty('MEMBER_BOOK_URL') || "",
    date: pick ? pick.label : "未設定"
  };
}

function getApiSettings() {
  requireSheetAccess_();
  var props = PropertiesService.getScriptProperties();
  return { apiKey: props.getProperty('GEMINI_API_KEY') || "", modelName: props.getProperty('GEMINI_MODEL_NAME') || "gemini-2.5-flash" };
}
function saveApiSettings(data) {
  requireSheetAccess_();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('GEMINI_API_KEY', data.apiKey.trim()); props.setProperty('GEMINI_MODEL_NAME', data.modelName.trim());
  return "APIキーとモデルを保存しました。";
}

function getAllocationNote() {
  var props = PropertiesService.getScriptProperties();
  var note = props.getProperty('ALLOCATION_NOTE');
  if (note === null) {
    note = "※ビジターホストの皆様へ（当日の動き）\n① 6:45〜 メインルームにて招待者へ本日のルーム分けをお伝えします。\n② 6:55〜 順次ブレイクアウトルームへご案内します。\n③ ミーティング終了後、オリエンテーションルームを作成します。";
  }
  return note;
}
function saveAllocationNote(text) {
  requireSheetAccess_();
  PropertiesService.getScriptProperties().setProperty('ALLOCATION_NOTE', text);
  return "保存しました。";
}

function holidayDate_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return isNaN(value.getTime()) ? '' : Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy/MM/dd');
  }
  var s = String(value == null ? '' : value).normalize('NFKC').trim();
  var m = s.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})$/);
  if (!m) return '';
  var y = +m[1], mo = +m[2], day = +m[3], d = new Date(Date.UTC(y, mo - 1, day));
  if (d.getUTCFullYear() !== y || d.getUTCMonth() + 1 !== mo || d.getUTCDate() !== day) return '';
  return m[1] + '/' + ('0' + mo).slice(-2) + '/' + ('0' + day).slice(-2);
}
function getHolidays() {
  var sheet = getSS_().getSheetByName("休会日");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues(), holidays = [];
  for (var i = 0; i < data.length; i++) {
    var date = holidayDate_(data[i][0]);
    if (date && holidays.indexOf(date) < 0) holidays.push(date);
  }
  return holidays.sort();
}
function saveHolidays(holidaysArray) {
  if (!Array.isArray(holidaysArray)) throw new Error('休会日の一覧を読み取れませんでした。画面を開き直してください。');
  var dates = [];
  holidaysArray.forEach(function (h) {
    var date = holidayDate_(h);
    if (!date) throw new Error('休会日に正しくない日付があります。日付を選び直してください。');
    if (dates.indexOf(date) < 0) dates.push(date);
  });
  dates.sort();
  var ss = getSS_(), sheet = ss.getSheetByName("休会日");
  if (!sheet) { sheet = ss.insertSheet("休会日"); sheet.hideSheet(); }
  // 日付の文字列として保存し、削除した古い日付も同じ書き込みで空にする。
  var rows = Math.max(sheet.getLastRow(), dates.length);
  if (rows) sheet.getRange(1, 1, rows, 1).setNumberFormat('@').setValues(
    Array.from({ length: rows }, function (_, i) { return [dates[i] || '']; }));
  SpreadsheetApp.flush();
  var saved = getHolidays();
  if (JSON.stringify(saved) !== JSON.stringify(dates)) throw new Error('保存内容を確認できませんでした。休会日の画面を開き直してください。');
  return { ok: true, holidays: saved, count: saved.length, message: '休会日を保存しました' };
}
// 開催回の数え方の基準は、チャプターの設定（chapter_srv.js）にある
// （Activeチャプターは 2026/3/18(水) が第509回。その曜日に毎週開催として数え、休会日の週は数えない）
function getMeetingCandidates() {
  var base = chapterMeetingBase_(), holidays = getHolidays(), candidates = [], today = new Date(); today.setHours(0,0,0,0);
  var currDate = new Date(base.date.getTime()), currCount = base.count, found = 0, limit = 0;
  // 基準が前の日なら、1週ずつ数えて今日まで進める（休会日の週は数えない。日付の字は chapter_srv.js の道具で作る）
  while (found < 4 && limit < 3000) {
    var dateStr = chapterFmt_(currDate);
    if (currDate >= today && holidays.indexOf(dateStr) === -1) { candidates.push({ dateValue: dateStr, display: Utilities.formatDate(currDate, "Asia/Tokyo", "yyyy/M/d") + "(" + CHAPTER_WEEK_[currDate.getDay()] + ") 第" + currCount + "回" }); found++; }
    if (holidays.indexOf(dateStr) === -1) currCount++;
    currDate.setDate(currDate.getDate() + 7); limit++;
  }
  return candidates;
}

// 指定の開催日が第何回か（getMeetingCandidates と同じ数え方）。休会日や基準より前なら 0
function meetingCountOf_(dateObj) {
  var target = new Date(dateObj.getTime()); target.setHours(0,0,0,0);
  var base = chapterMeetingBase_(), cur = base.date, count = base.count, holidays = getHolidays();
  for (var i = 0; i < 3000 && cur.getTime() <= target.getTime(); i++) {
    var ds = chapterFmt_(cur);
    if (cur.getTime() === target.getTime()) return holidays.indexOf(ds) === -1 ? count : 0;
    if (holidays.indexOf(ds) === -1) count++;
    cur.setDate(cur.getDate() + 7);
  }
  return 0;
}

function zenkakuToHankaku(str) { return str ? str.toString().replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); }).replace(/　/g, ' ') : ""; }
function needsSpaceReview(str) {
  if (!str) return false;
  var trimmed = str.toString().trim();
  if (/[\s]/.test(trimmed) || /[a-zA-Z]/.test(trimmed) || trimmed.length < 2) return false;
  return true; 
}
function formatNameSuggest(str) {
  if (!str) return "";
  var trimmed = str.toString().trim();
  if (/[\s]/.test(trimmed)) return trimmed.replace(/[\s]+/g, ' ');
  if (/[a-zA-Z]/.test(trimmed)) return trimmed;
  var len = trimmed.length;
  if (len === 3 || len === 4 || len === 5) return trimmed.slice(0, 2) + " " + trimmed.slice(2);
  return trimmed;
}
function normalizeSpace(str) { return str ? str.toString().replace(/[\s]+/g, ' ').trim() : ""; }

// 割り振り表・ビジターホスト設定などが使う「番号と氏名」の一覧。
// 正本は「メンバー名簿」。旧「メンバーリスト」シートしか無い環境ではそちらを読む。
// opts.withoutNo … 番号（No）がまだ無い方も入れる（no は ''）。招待者・代理・ルーティンチェックシートの名前の照合で使う
//   （以前は番号の無い方＝Spreadingから足したばかりの新メンバーなどが照合から漏れ、招待者が名簿に合わず、
//    その方の代理は、みんなに共有するビジターリストに「代理??」と出ていた）。
//   番号で引くもの（割り振り表・ビジターホスト）は、これまでどおり番号のある方だけ
function getMembersList(opts) {
  var withoutNo = !!(opts && opts.withoutNo);
  var ss = getSS_();
  var sh = ss.getSheetByName('メンバー名簿');
  if (sh && sh.getLastRow() > 1) {
    var d = sh.getDataRange().getValues(), out = [];
    // 見出しの名前で列を引く（シートに列を足した・動かしても、別の列を氏名として読まない）
    var head = d[0].map(function (x) { return String(x == null ? '' : x).trim(); });
    var noCol = head.indexOf('No'), nmCol = head.indexOf('氏名');
    if (noCol < 0) noCol = 0;
    if (nmCol < 0) nmCol = 2;
    for (var i = 1; i < d.length; i++) {
      var no = String(d[i][noCol] == null ? '' : d[i][noCol]).trim();
      var nm = String(d[i][nmCol] == null ? '' : d[i][nmCol]).trim();
      if (!nm || (!no && !withoutNo)) continue;
      out.push({ no: no, name: normalizeSpace(nm) });
    }
    if (out.length) return out;
  }
  var old = ss.getSheetByName('メンバーリスト');
  if (!old) return [];
  var data = old.getDataRange().getValues(), list = [];
  for (var j = 1; j < data.length; j++) { if (data[j][0]) list.push({ no: data[j][0].toString(), name: normalizeSpace(data[j][1].toString()) }); }
  return list;
}

function fuzzyNameMatch(searchStr, memberStr) {
  if (searchStr === memberStr) return true;
  if (searchStr.indexOf(memberStr) !== -1 || memberStr.indexOf(searchStr) !== -1) return true;
  // 同じ長さで1文字だけ異なる場合を許容（異体字対応）
  if (searchStr.length === memberStr.length && searchStr.length >= 2) {
    var diff = 0;
    for (var i = 0; i < searchStr.length; i++) { if (searchStr[i] !== memberStr[i]) diff++; }
    if (diff <= 1) return true;
  }
  return false;
}

function matchInviterToMember(inviterName, membersList) {
  if (!inviterName) return "";
  var searchInv = String(inviterName).replace(/[\s\u3000さん]/g, "");
  if (searchInv === "") return "";
  for (var k = 0; k < membersList.length; k++) {
    var mNameSearch = membersList[k].name.replace(/[\s]/g, "");
    if (fuzzyNameMatch(searchInv, mNameSearch)) return membersList[k].name;
  }
  return String(inviterName);
}

// 招待者の欄 → 照合に使う字（空白を除き、最後の「さん」「様」を落とす）。
// 以前は「さ」「ん」の字をすべて消していたため、名前に「さ」「ん」がある方（「みさき」など）が当たらなかった
function inviterKey_(s) {
  return String(s == null ? '' : s).replace(/[\s\u3000]/g, '').replace(/(さん|さま|様|氏)$/, '');
}
// 招待者の欄から名簿のメンバーを探す。同じ字の方がいればその方、いなければ一部が重なる方。
// 当たる方が2人以上（姓だけで同じ姓の方がいるなど）のときは ambiguous（確かめてもらう）
function findInviterMember_(inviter, membersList) {
  var key = inviterKey_(inviter), exact = [], partial = [];
  if (!key) return { member: null, ambiguous: false };
  for (var k = 0; k < membersList.length; k++) {
    var m = String(membersList[k].name || '').replace(/[\s\u3000]/g, '');
    if (!m) continue;
    if (m === key) exact.push(membersList[k]);
    else if (key.indexOf(m) !== -1 || m.indexOf(key) !== -1) partial.push(membersList[k]);
  }
  var hits = exact.length ? exact : partial;
  return { member: hits[0] || null, ambiguous: hits.length > 1 };
}

// 参加者シートの招待者を名簿の氏名にそろえる（割り振り表）。同じ字の方を先に探し（findInviterMember_）、2人以上に当たるときはシートの字のまま。
// どなたにも当たらないときだけ、異体字などの1字違いで1人に決まる方に合わせる
// （以前は名簿で最初に「似ている」方を選んでいたため、「見本 甲」「見本 乙」のような方がいると別の方になっていた）
function resolveInviterName_(inviter, membersList) {
  var raw = inviter == null ? '' : String(inviter).trim();
  if (!raw) return '';
  var hit = findInviterMember_(raw, membersList);
  if (hit.member) return hit.ambiguous ? raw : hit.member.name;
  var key = inviterKey_(raw), cands = membersList.filter(function (m) {
    var n = String(m.name || '').replace(/[\s\u3000]/g, '');
    return n && fuzzyNameMatch(key, n);
  });
  return cands.length === 1 ? cands[0].name : raw;
}

// 参加者シートの列（ビジターの確度・メモなど）。Spreadingの列名と、シートに書いた列名のどちらでも読む
var VISITOR_DETAIL_KEYS_ = {
  kakudo: ['メンバーになる確度', '入会見込み'],
  shincho: ['慎重・即決など', '決裁スピード'],
  memoMember: ['メモ（非表示）', 'メモ（メンバー向け）'],
  memoList: ['メモ（ビジターリストに表示）', '備考']
};
function visitorDetail_(details, kind) {
  var keys = VISITOR_DETAIL_KEYS_[kind] || [];
  for (var i = 0; i < keys.length; i++) {
    var v = details ? details[keys[i]] : '';
    if (v !== undefined && v !== null && String(v).trim() !== '') return String(v);
  }
  return '';
}

// 入会確度（☆1〜3）。割り振り表の画面で決める（まだ決めていない方は、参加者シートの「入会見込み」が 1〜3 ならその数の☆にしておく）。
// 画面とサーバーでは数（1〜3。決めていなければ無し）で持ち、割り振り表のシート・PDF・事前MTGのパワポには ☆ の数で書く
var ALLOC_STAR_HEAD_ = '入会確度';
// 数・「☆☆」「★★☆」（★があれば★の数）・「2」「２」 → 0〜3（0 は決めていない）
function allocStarsOf_(v) {
  var s = String(v == null ? '' : v).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).trim(), n = 0;
  if (/★/.test(s)) n = s.match(/★/g).length;
  else if (/☆/.test(s)) n = s.match(/☆/g).length;
  else if (/^\d+(\.0+)?$/.test(s)) n = parseInt(s, 10);
  return n >= 1 && n <= 3 ? n : 0;
}
function allocStarsText_(v) { var n = allocStarsOf_(v); return n ? new Array(n + 1).join('☆') : ''; }
// 割り振り表の入会確度の「－」… CSVに確度がある方を、画面で「－」（決めない）にしたしるし（読み込み直しても、CSVの☆に戻さない）
var ALLOC_STAR_NONE_ = '－';
function allocStarsNone_(v) { return /^[－\-‐ー―]$/.test(String(v == null ? '' : v).trim()); }
// CSV（参加者シート）の確度（入会見込み・メンバーになる確度）→ ☆の数。1〜3 のときだけ（「２」「3（高い）」も）。ほかは 0
function allocStarsOfCsv_(v) {
  var n = allocStarsOf_(v);
  if (n) return n;
  var m = String(v == null ? '' : v).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).trim().match(/^([1-3])(?![\d.])/);
  return m ? parseInt(m[1], 10) : 0;
}

function analyzeCsvData(csvText) {
  var data = Utilities.parseCsv(csvText);
  if (data.length < 2) throw new Error("データがありません");
  var header = data[0];
  for(var h = 0; h < header.length; h++) header[h] = zenkakuToHankaku(header[h]).trim();
  var enToJa = {
    "Name": "参加者氏名", "Furigana": "ふりがな", "Company Name": "会社名", "Job Title": "役職",
    "Website": "ウェブサイト", "Inviter": "招待者", "Relationship With Inviter": "招待者との関係",
    "Business Category": "カテゴリー", "Description Of Category": "カテゴリー詳細",
    "Email": "メール", "Tel": "電話番号",
    "Invitee Want To Orientation": "オリエンテーション希望",
    "Participant Has Right Of Settlement": "決裁権",
    "Speed Of Decision Making": "決裁スピード",
    "Prospect Of Becoming A Member": "入会見込み",
    "Memo For Printing": "メモ（ビジターリストに表示）", "Memo For Member": "メモ（メンバー向け）",
    "Status": "ステータス", "Support Status": "サポートステータス",
    "Payment Status": "支払いステータス", "Fee": "費用", "Paid Fee": "支払い済み",
    "Type": "種別", "Supporters": "サポーター", "Support History": "サポート履歴"
  };
  for(var h = 0; h < header.length; h++) { if (enToJa[header[h]]) header[h] = enToJa[header[h]]; }
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i].join('').trim() === '') continue;
    var obj = {};
    for (var j = 0; j < header.length; j++) obj[header[j]] = zenkakuToHankaku(data[i][j]);
    rows.push(obj);
  }
  var typeOrder = { "Visitor": 1, "Guest": 2, "Substitute": 3 };
  rows.sort(function(a, b) {
    var tA = typeOrder[a["種別"]] || 99, tB = typeOrder[b["種別"]] || 99;
    if (tA !== tB) return tA - tB;
    return (a["ふりがな"] || "").localeCompare((b["ふりがな"] || ""), 'ja');
  });
  var membersList = getMembersList({ withoutNo: true }), vCount = 1, gCount = 1, results = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i], origName = r["参加者氏名"] || "", origKana = r["ふりがな"] || "";
    r._needsNameReview = needsSpaceReview(origName) || needsSpaceReview(origKana);
    r["参加者氏名"] = formatNameSuggest(origName); r["ふりがな"] = formatNameSuggest(origKana);
    r._needsInviterReview = false;
    var originalInviter = r["招待者"] || "", hit = findInviterMember_(originalInviter, membersList), matchedMember = hit.member;
    if (matchedMember) {
      r["招待者"] = matchedMember.name;
      if (hit.ambiguous) r._needsInviterReview = true;   // 同じ姓の方が2人以上など。黄色にして確かめてもらう
    } else if (originalInviter !== "") { r._needsInviterReview = true; r["招待者"] = formatNameSuggest(originalInviter); }
    if (r["種別"] === "Visitor") { r._No = "V" + ("0" + vCount).slice(-2); vCount++; } 
    else if (r["種別"] === "Guest") { r._No = "G" + ("0" + gCount).slice(-2); gCount++; } 
    else if (r["種別"] === "Substitute") { r._No = matchedMember ? "代理" + matchedMember.no : "代理??"; } 
    else { r._No = ""; }
    results.push(r);
  }
  return { rows: results, header: header, membersList: membersList };
}

function getExistingVisitorSheets() {
  var ss = getSS_(), sheets = ss.getSheets(), result = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    if (/^\d{8}参加者$/.test(name) || /^\d{4}参加者$/.test(name)) result.push(name);
  }
  result.sort(); result.reverse();
  return result;
}

// === シートの整理（アーカイブ）===
// アーカイブ＝シートを非表示にする方式。データは消えず、再編集・PDF再作成・
// 割り振りは getSheetByName で引き続き動作する（タブ表示だけ減る）。
// 開催日は yyyyMMdd。移行前の MMdd（4桁）も読めるようにしてある。
var ARCHIVE_SHEET_PATTERN_ = /^(\d{8}|\d{4})(参加者_印刷用|参加者|割り振り表|オリエン|オープンネット|トークスクリプト)$/;

// 「20260930」→「2026/09/30」、移行前の「0930」→「09/30」
function archiveLabel_(key) {
  if (/^\d{8}$/.test(key)) return key.slice(0,4) + "/" + key.slice(4,6) + "/" + key.slice(6);
  return key.slice(0,2) + "/" + key.slice(2);
}

function getSheetArchiveStatus() {
  var ss = getSS_(), sheets = ss.getSheets();
  var groups = {}, totalCount = 0, visibleCount = 0, otherVisible = 0;
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i], name = sh.getName(), hidden = sh.isSheetHidden();
    totalCount++;
    if (!hidden) visibleCount++;
    var m = name.match(ARCHIVE_SHEET_PATTERN_);
    if (!m) { if (!hidden) otherVisible++; continue; }
    var key = m[1];
    if (!groups[key]) groups[key] = { key: key, label: archiveLabel_(key), sheets: [], visibleCount: 0 };
    groups[key].sheets.push({ name: name, hidden: hidden, kind: m[2] });
    if (!hidden) groups[key].visibleCount++;
  }
  var list = [];
  for (var k in groups) {
    var g = groups[k];
    g.archived = (g.visibleCount === 0);
    list.push(g);
  }
  list.sort(function(a, b) { return a.key < b.key ? 1 : (a.key > b.key ? -1 : 0); }); // 新しい日付が上
  return { totalCount: totalCount, visibleCount: visibleCount, otherVisibleCount: otherVisible, groups: list };
}

// 対象シートを集める（keys は "0318" などの配列）
function collectSheetsForKeys_(ss, keys) {
  var want = {}, i;
  for (i = 0; i < keys.length; i++) want[String(keys[i])] = true;
  var sheets = ss.getSheets(), targets = [];
  for (i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName(), m = name.match(ARCHIVE_SHEET_PATTERN_);
    if (m && want[m[1]]) targets.push(sheets[i]);
  }
  return targets;
}

function archiveSheetGroups(keys) {
  try {
    if (!keys || !keys.length) return { ok: false, message: "対象の開催日が選択されていません。" };
    var ss = getSS_();
    var targets = collectSheetsForKeys_(ss, keys);
    if (!targets.length) return { ok: false, message: "対象のシートが見つかりませんでした。" };

    // 非表示にするシートを除いた「表示され続けるシート」を把握する
    var hideNames = {}, i;
    for (i = 0; i < targets.length; i++) hideNames[targets[i].getName()] = true;
    var all = ss.getSheets(), remainVisible = [];
    for (i = 0; i < all.length; i++) {
      if (!all[i].isSheetHidden() && !hideNames[all[i].getName()]) remainVisible.push(all[i]);
    }
    if (remainVisible.length === 0) {
      return { ok: false, message: "全てのシートを非表示にはできません。1枚以上は表示されている必要があります（メンバーリスト等を残すか、選択を減らしてください）。" };
    }
    // アクティブシートを非表示にはできないため、残るシートへ移動しておく
    var active = ss.getActiveSheet();
    if (active && hideNames[active.getName()]) remainVisible[0].activate();

    var done = 0;
    for (i = 0; i < targets.length; i++) {
      if (!targets[i].isSheetHidden()) { targets[i].hideSheet(); done++; }
    }
    console.log("[ARCHIVE] hidden=" + done);
    return { ok: true, message: done + "枚のシートをアーカイブ（非表示）しました。", status: getSheetArchiveStatus() };
  } catch (e) {
    console.error("[ARCHIVE] " + (e && e.stack ? e.stack : e));
    return { ok: false, message: "アーカイブ中にエラーが発生しました: " + (e && e.message ? e.message : e) };
  }
}

function unarchiveSheetGroups(keys) {
  try {
    if (!keys || !keys.length) return { ok: false, message: "対象の開催日が選択されていません。" };
    var ss = getSS_();
    var targets = collectSheetsForKeys_(ss, keys), done = 0;
    for (var i = 0; i < targets.length; i++) {
      if (targets[i].isSheetHidden()) { targets[i].showSheet(); done++; }
    }
    console.log("[ARCHIVE] shown=" + done);
    return { ok: true, message: done + "枚のシートを再表示しました。", status: getSheetArchiveStatus() };
  } catch (e) {
    console.error("[ARCHIVE] " + (e && e.stack ? e.stack : e));
    return { ok: false, message: "再表示中にエラーが発生しました: " + (e && e.message ? e.message : e) };
  }
}

// 自動アーカイブ設定（既定: 有効）。新しい開催日のシートを作ったとき、
// それ以外の開催日のシートを自動で非表示にする。
function isAutoArchiveEnabled() {
  var v = PropertiesService.getScriptProperties().getProperty('AUTO_ARCHIVE_ENABLED');
  return (v === null || v === "") ? true : (v === 'true');
}
function setAutoArchiveEnabled(enabled) {
  PropertiesService.getScriptProperties().setProperty('AUTO_ARCHIVE_ENABLED', enabled ? 'true' : 'false');
  return { ok: true, message: enabled ? "自動アーカイブを有効にしました。新しい開催日を作成すると、前の開催日は自動で非表示になります。" : "自動アーカイブを無効にしました。", status: getSheetArchiveStatus() };
}

// currentKey（"20260930"など）以外の、過ぎた開催日のシートを自動で非表示にする。
// シート作成の本処理を妨げないよう、失敗しても例外は投げない。
// 開催日の形（yyyyMMdd か移行前の MMdd）でないキーのときは何もしない
// （以前、作成直後に年だけの「2026」を渡してしまい、作ったばかりの開催日まで隠れていたため）。
function autoArchiveOtherDates_(currentKey) {
  try {
    if (!isAutoArchiveEnabled()) return;
    if (!isMeetingKey_(currentKey)) { console.warn("[ARCHIVE] auto-archive skipped: bad key " + currentKey); return; }
    var status = getSheetArchiveStatus(), keys = [], today = new Date();
    today.setHours(0, 0, 0, 0);
    for (var i = 0; i < status.groups.length; i++) {
      var g = status.groups[i];
      if (g.key === String(currentKey) || g.archived) continue;
      // これからの定例会（今日以降）は隠さない。翌週分を先に作っても、次回のシートが見えなくならないように
      var d = meetingDateFromKey_(g.key);
      if (d && d.getTime() >= today.getTime()) continue;
      keys.push(g.key);
    }
    if (!keys.length) return;
    var res = archiveSheetGroups(keys);
    console.log("[ARCHIVE] auto-archive for " + currentKey + " -> " + (res && res.message));
  } catch (e) {
    console.error("[ARCHIVE] auto-archive failed: " + (e && e.stack ? e.stack : e));
  }
}

// 開催日のキーか（"20260930" か 移行前の "0930"）。年だけの "2026" は月が20になるので外れる
function isMeetingKey_(key) {
  var m = String(key == null ? '' : key).match(/^(?:\d{4})?(\d\d)(\d\d)$/);
  return !!m && +m[1] >= 1 && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31;
}

// その開催日のシートを全て表示に戻す（作り直す・PDFを作る開催日は、隠れたままにしない）。
// 隠れたシートは、書き込めても画面に出ず、PDFにすると真っ白になるため。失敗しても本処理は止めない
function showDateSheets_(ss, key) {
  try {
    if (!isMeetingKey_(key)) return 0;
    var targets = collectSheetsForKeys_(ss, [key]), done = 0;
    for (var i = 0; i < targets.length; i++) {
      if (targets[i].isSheetHidden()) { targets[i].showSheet(); done++; }
    }
    if (done) console.log("[ARCHIVE] shown for " + key + ": " + done);
    return done;
  } catch (e) {
    console.error("[ARCHIVE] show failed: " + (e && e.stack ? e.stack : e));
    return 0;
  }
}

// アーカイブ済みの開催日シートを全て再表示する
function unarchiveAllSheets() {
  var status = getSheetArchiveStatus(), keys = [];
  for (var i = 0; i < status.groups.length; i++) {
    if (status.groups[i].archived) keys.push(status.groups[i].key);
  }
  if (!keys.length) return { ok: false, message: "アーカイブされているシートはありません。", status: status };
  return unarchiveSheetGroups(keys);
}

// メニューから直接実行する用
function menuUnarchiveAll() {
  var ui = SpreadsheetApp.getUi();
  var res = unarchiveAllSheets();
  ui.alert("アーカイブの復元", res.message, ui.ButtonSet.OK);
}

// 新しい順に keepCount 件だけ残して、それより古い開催日をまとめてアーカイブ
function archiveAllButLatest(keepCount) {
  var status = getSheetArchiveStatus(), keys = [];
  var keep = parseInt(keepCount, 10); if (isNaN(keep) || keep < 0) keep = 3;
  for (var i = keep; i < status.groups.length; i++) {
    if (!status.groups[i].archived) keys.push(status.groups[i].key);
  }
  if (!keys.length) return { ok: false, message: "アーカイブ対象がありませんでした（すでに整理済みです）。", status: status };
  return archiveSheetGroups(keys);
}

function loadSheetData(sheetName) {
  var ss = getSS_(), sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error("シート '" + sheetName + "' が見つかりません");
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) throw new Error("データがありません");
  var sheetHeaders = data[0];
  var reverseMap = { "No.": "_No", "備考": "メモ（ビジターリストに表示）" };
  var header = [], internalKeys = [];
  for (var h = 0; h < sheetHeaders.length; h++) {
    var raw = sheetHeaders[h].toString().trim();
    var key = reverseMap[raw] || raw;
    internalKeys.push(key);
    if (key !== "_No") header.push(key);
  }
  var membersList = getMembersList({ withoutNo: true }), rows = [], vCount = 1, gCount = 1;
  for (var i = 1; i < data.length; i++) {
    if (data[i].join('').trim() === '') continue;
    var obj = {};
    for (var j = 0; j < internalKeys.length; j++) obj[internalKeys[j]] = data[i][j] != null ? data[i][j].toString() : "";
    obj._needsNameReview = false;
    obj._needsInviterReview = false;
    if (obj["種別"] === "Visitor") { obj._No = "V" + ("0" + vCount).slice(-2); vCount++; }
    else if (obj["種別"] === "Guest") { obj._No = "G" + ("0" + gCount).slice(-2); gCount++; }
    else if (obj["種別"] === "Substitute") {
      // 招待者が空・だれか決まらないときは、シートの番号のまま（以前は空だと名簿の最初の方の代理になっていた）
      var sub = findInviterMember_(obj["招待者"], membersList);
      obj._No = (sub.member && !sub.ambiguous) ? "代理" + sub.member.no : (obj._No || "代理??");
    }
    rows.push(obj);
  }
  // 読み込んだシートの開催日。再編集して「作成する」を押したら、この日に書き戻す
  // （上の「定例会を選択」の日ではなく。開催日が過ぎた回は候補に出ないため、翌週の名簿を上書きしてしまっていた）
  var km = String(sheetName).match(/^(\d{8}|\d{4})参加者$/), md = km ? meetingDateFromKey_(km[1]) : null;
  return { rows: rows, header: header, membersList: membersList,
           meeting: md ? { dateValue: chapterFmt_(md), display: meetingDisplayOf_(md) } : null };
}

// 開催日の表示（「2026/9/30(水) 第535回」。getMeetingCandidates と同じ形）。回数の無い日（休会日など）は回数を付けない
function meetingDisplayOf_(d) {
  var n = meetingCountOf_(d);
  return Utilities.formatDate(d, "Asia/Tokyo", "yyyy/M/d") + "(" + CHAPTER_WEEK_[d.getDay()] + ")" + (n ? " 第" + n + "回" : "");
}

// ビジター様リスト（印刷用シート → PDF）の会社名の欄の行の分け方。
// シートの折り返しに任せると「株式会社見本コン／サルティング」のように語の途中で折れ、スライドやメンバーブックとも切れ目が違ったため、
// company_break.js（CB_）で切れ目を決めて、改行（\n）で分けて入れる（折り返しありのセルは、改行をそのまま行の切れ目にする）。
// 欄の内側の幅：列の幅 160px ＝ 120pt（1px＝0.75pt）から、セルの左右の余白（約3pxずつ）と罫線（1px）を除いて約115pt。
// 字の大きさはシートの既定の 10pt（このシートでは変えていない）。PDFは幅に合わせて縮めるが、列も字も同じ割合なので切れ目は変わらない。
// 字の幅の見積もりには余裕がある（CB_.MARGIN。全角は1行10字まで。実際は11字ほど入る）ので、シートの側でさらに折り返すことはない。
// 小さくはしない（ほかの欄と同じ大きさ）。行の高さは中身に合わせて伸びる（下の setRowHeight は、中身が多ければ伸びる。
// 高さを固定する setRowHeightsForced ではない）ので、4行まで使う
var VISITOR_COMPANY_BOX_ = { width: 115, pt: 10, minPt: 10, maxLines: 4 };
function visitorListCompany_(company) {
  var s = CB_.normalize(company);
  return s ? CB_.layout(s, VISITOR_COMPANY_BOX_).lines.join('\n') : '';
}

function createFinalSheet(meetingDateVal, meetingDisplay, finalRows, originalHeader) {
  var ss = getSS_(), dateObj = new Date(meetingDateVal), dateKey = sheetKeyOf_(dateObj), baseSheetName = dateKey + "参加者";
  // 前にアーカイブ（非表示）した開催日を作り直すときは、その開催日のシートを表示に戻す
  // （隠れたシートは画面に出ず、PDFにすると真っ白になる）
  showDateSheets_(ss, dateKey);
  var dataSheetName = baseSheetName, dataSheet = ss.getSheetByName(dataSheetName);
  if (!dataSheet) dataSheet = ss.insertSheet(dataSheetName); else dataSheet.clear();
  var printSheetName = baseSheetName + "_印刷用", printSheet = ss.getSheetByName(printSheetName);
  if (!printSheet) printSheet = ss.insertSheet(printSheetName); else printSheet.clear();
  var fixedHeaders = ["No.", "参加者氏名", "ふりがな", "カテゴリー", "会社名", "招待者", "備考"], mapKeys = ["_No", "参加者氏名", "ふりがな", "カテゴリー", "会社名", "招待者", "メモ（ビジターリストに表示）"];
  var dataHeaders = fixedHeaders.slice(), otherKeys = [];
  for (var i = 0; i < originalHeader.length; i++) { if (mapKeys.indexOf(originalHeader[i]) === -1) { dataHeaders.push(originalHeader[i]); otherKeys.push(originalHeader[i]); } }
  if (dataHeaders.indexOf("種別") === -1) { dataHeaders.push("種別"); otherKeys.push("種別"); }
  if (dataHeaders.indexOf("メール") === -1) { dataHeaders.push("メール"); otherKeys.push("メール"); }
  // 代理の番号は、編集画面で直した招待者の欄から付け直す（画面の番号は取り込んだときのまま動かないため）
  var subMembers = getMembersList({ withoutNo: true });   // 番号の無い方の代理は「代理」（「代理??」にしない）
  for (var s = 0; s < finalRows.length; s++) {
    if (finalRows[s]["種別"] !== "Substitute") continue;
    var sub = findInviterMember_(finalRows[s]["招待者"], subMembers);
    if (sub.member && !sub.ambiguous) finalRows[s]["_No"] = "代理" + sub.member.no;
  }
  var dataOutput = [dataHeaders], printOutput = [
    [chapterLabel_() + "の定例会へようこそ", "", "", "", "", "", ""], ["", "", "", "", "", "", ""], [meetingDisplay, "", "", "", "", "", ""], ["", "", "", "", "", "", ""], fixedHeaders
  ];
  for (var i = 0; i < finalRows.length; i++) {
    var r = finalRows[i], baseRow = [ r["_No"]||"", r["参加者氏名"]||"", r["ふりがな"]||"", r["カテゴリー"]||"", r["会社名"]||"", r["招待者"]||"", r["メモ（ビジターリストに表示）"]||"" ];
    // 印刷用は会社名だけ、決めた切れ目で行を分けたものにする（名簿のシートは元の書き方のまま。再編集で読み戻すため）
    var printRow = baseRow.slice();
    printRow[4] = visitorListCompany_(baseRow[4]);
    printOutput.push(printRow);
    var fullRow = baseRow.slice();
    for (var k = 0; k < otherKeys.length; k++) fullRow.push(r[otherKeys[k]] || "");
    dataOutput.push(fullRow);
  }
  dataSheet.getRange(1, 1, dataOutput.length, dataOutput[0].length).setValues(dataOutput);
  printSheet.getRange(1, 1, printOutput.length, printOutput[0].length).setValues(printOutput);
  printSheet.getRange("A1").setFontSize(16).setFontWeight("bold"); printSheet.getRange("A3").setFontSize(12).setFontWeight("bold");
  var lastPrintRow = printOutput.length;
  var printDataRange = printSheet.getRange(5, 1, lastPrintRow - 4, 7);
  printDataRange.setWrap(true).setVerticalAlignment("middle").setBorder(true, true, true, true, true, true);
  printSheet.getRange(5, 1, 1, 7).setBackground("#f3f3f3").setFontWeight("bold").setHorizontalAlignment("center");
  if (lastPrintRow > 5) {
    printSheet.getRange(6, 1, lastPrintRow - 5, 7).setHorizontalAlignment("left"); 
    printSheet.getRange(6, 1, lastPrintRow - 5, 3).setHorizontalAlignment("center");
    printSheet.getRange(6, 6, lastPrintRow - 5, 1).setHorizontalAlignment("center");
  }
  // 列幅(px)。No./氏名/ふりがな/カテゴリー/会社名/招待者/備考
  // ふりがなは全角10文字が1行に収まる幅(150px)を確保し、その分を備考から回している。
  // 合計850pxは変えていないため、PDF全体の見え方は従来どおり。
  var widths = [40, 100, 150, 160, 160, 100, 140];
  for(var w=0; w<widths.length; w++) printSheet.setColumnWidth(w+1, widths[w]);
  for(var row = 6; row <= lastPrintRow; row++) printSheet.setRowHeight(row, 30);
  SpreadsheetApp.flush();
  var pdfFileIdKey = 'VISITOR_PDF_ID_' + baseSheetName, pdfInfo = {}, pdfUrl;
  try { pdfUrl = exportSheetToPdf(printSheet, meetingDisplay + " ビジター様リスト.pdf", pdfFileIdKey, pdfInfo); }
  catch (e) {
    // 名簿のシートはもうできている。編集し直さなくても、PDFだけを作り直せることを添える
    throw new Error((e && e.message ? e.message : e) + '\n\n名簿のシート「' + baseSheetName + '」は作成済みです。'
      + 'PDFだけを作り直すときは、この画面の「作成済みデータを再編集」で「' + baseSheetName + '」を選び、「PDFのみ再作成」を押してください。');
  }
  PropertiesService.getScriptProperties().setProperty('VISITOR_PDF_URL_' + baseSheetName, pdfUrl);   // メールに入れるリンク（開催日ごと）
  PropertiesService.getScriptProperties().setProperty('LATEST_VISITOR_LIST_URL', pdfUrl);
  PropertiesService.getScriptProperties().setProperty('LATEST_MEETING_DATE', meetingDateVal); 
  ss.setActiveSheet(dataSheet);
  autoArchiveOtherDates_(dateKey);
  return "<h3>処理が完了しました🎉</h3><p>PDFを作成し、全員が閲覧できるよう権限を付与しました。</p>" + pdfRecreatedNote_(pdfInfo) + "<br><a href='" + pdfUrl + "' target='_blank' style='background:#0055ff; color:#fff; padding:10px 20px; text-decoration:none; border-radius:5px; font-weight:bold;'>📄 作成されたPDFを開く</a>";
}

function regeneratePdfOnly(dataSheetName) {
  if (!dataSheetName) throw new Error("対象シートを選択してください");
  var ss = getSS_();
  var printSheetName = dataSheetName + "_印刷用";
  var printSheet = ss.getSheetByName(printSheetName);
  if (!printSheet) throw new Error("印刷用シート '" + printSheetName + "' が見つかりません。先に「再編集」で印刷用シートを作成してください。");
  // アーカイブ（非表示）した開催日なら、その開催日のシートを表示に戻す（隠れたシートはPDFが真っ白になる）
  var keyMatch = String(dataSheetName).match(ARCHIVE_SHEET_PATTERN_);
  if (keyMatch) showDateSheets_(ss, keyMatch[1]);
  var meetingDisplay = printSheet.getRange("A3").getValue();
  if (!meetingDisplay) meetingDisplay = dataSheetName;
  SpreadsheetApp.flush();
  var pdfFileIdKey = 'VISITOR_PDF_ID_' + dataSheetName, pdfInfo = {};
  var pdfUrl = exportSheetToPdf(printSheet, meetingDisplay + " ビジター様リスト.pdf", pdfFileIdKey, pdfInfo);
  PropertiesService.getScriptProperties().setProperty('VISITOR_PDF_URL_' + dataSheetName, pdfUrl);
  PropertiesService.getScriptProperties().setProperty('LATEST_VISITOR_LIST_URL', pdfUrl);
  return "<h3>PDFを再作成しました🎉</h3><p>「" + printSheetName + "」の現在の内容でPDFを上書きしました。</p>" + pdfRecreatedNote_(pdfInfo) + "<br><a href='" + pdfUrl + "' target='_blank' style='background:#0055ff; color:#fff; padding:10px 20px; text-decoration:none; border-radius:5px; font-weight:bold;'>📄 PDFを開く</a>";
}

// シートをPDFにして Blob で返す（ビジターリスト・割り振り表）。
// 隠れた（アーカイブした）シートは、その間だけ表示に戻す。隠れたままだと真っ白のPDFになるため。
// PDFが返ってこないとき（混み合い・権限など）は、真っ白や壊れたファイルでドライブのPDFを上書きしないよう、ここで止める
function fetchSheetPdf_(sheet, url, fileName) {
  var wasHidden = sheet.isSheetHidden();
  if (wasHidden) { sheet.showSheet(); SpreadsheetApp.flush(); }
  try {
    var token = ScriptApp.getOAuthToken(), response = null, code = 0;
    for (var attempt = 0; attempt < 3; attempt++) {
      if (attempt) Utilities.sleep(3000 * attempt);
      response = UrlFetchApp.fetch(url, { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true });
      code = response.getResponseCode();
      if (code !== 429 && code < 500) break;   // 混み合い（429）・一時的な不調（5xx）だけ、少し待ってやり直す
    }
    var blob = response.getBlob(), head = blob.getBytes().slice(0, 5).map(function (b) { return String.fromCharCode(b & 255); }).join('');
    if (code !== 200 || head !== '%PDF-') {
      console.error('[PDF] export failed: code=' + code + ' head=' + JSON.stringify(head) + ' ' + fileName);
      throw new Error('PDFを作れませんでした（' + (code === 429 ? '混み合っています' : '応答 ' + code) + '）。'
        + '1〜2分おいてから、もう一度お試しください。ドライブの前のPDFはそのままです。');
    }
    return blob.setName(fileName);
  } finally {
    if (wasHidden) { try { sheet.hideSheet(); } catch (e) {} }
  }
}

// 新しいPDFを作り、「リンクを知っている全員が閲覧可」にする。
// 作る場所：スプレッドシートと同じフォルダ → 素材フォルダの 03_生成物 → 作った方のマイドライブ（書き込めるところ）。
// 以前は、スプレッドシートのフォルダが閲覧だけの共有の方は作れずに止まり、リンクの共有が組織で禁止されている方は
// 共有できないPDFを作っては残していた（作り直すたびに増える）。リンクで共有できないときは、ビジターの方が開けないので、
// そのPDFはゴミ箱に入れて、分かる言葉で止める（登録しない）
function createSharedPdf_(spreadsheetId, blob) {
  var places = [
    function () { var ps = DriveApp.getFileById(spreadsheetId).getParents(); return ps.hasNext() ? ps.next() : null; },
    function () { return assetRootUnreachable_() ? null : getAssetFolder_('output'); },
    function () { return DriveApp.getRootFolder(); }
  ], pdfFile = null, lastErr = null;
  for (var i = 0; i < places.length && !pdfFile; i++) {
    try { var folder = places[i](); if (folder) pdfFile = folder.createFile(blob); }
    catch (e) { lastErr = e; console.warn('[PDF] ここには作れないので、次の場所に作ります: ' + (e && e.message ? e.message : e)); }
  }
  if (!pdfFile) throw new Error('PDFを保存できる場所がありませんでした: ' + driveHelpHint_(lastErr));
  var why = shareWithLink_(pdfFile);
  if (why) {
    try { pdfFile.setTrashed(true); } catch (x) {}
    throw new Error(linkShareProblem_(why));
  }
  return pdfFile;
}

// ファイルを「リンクを知っている全員が閲覧可」にする。できたら ''、できなければ Google の返事（断られた理由）。
// 作った直後は、ドライブの側でまだ共有を変えられずに断られることがある（少し待つと通る）ので、待って3回まで。
// 断られても共有は付いていることがあるので、確かめてから次へ。DriveApp で通らなければ Drive API でも試す
function shareWithLink_(file) {
  var why = '';
  if (sharedWithLink_(file)) return '';            // もうリンクで見られる（フォルダの共有を受け継いでいる など）：変えない
  for (var attempt = 0; attempt < 3; attempt++) {
    if (attempt) Utilities.sleep(2000 * attempt);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); return ''; }
    catch (e) { why = String(e && e.message ? e.message : e); }
    if (sharedWithLink_(file)) return '';
  }
  try {
    Drive.Permissions.create({ type: 'anyone', role: 'reader', allowFileDiscovery: false }, file.getId(), { supportsAllDrives: true });
    return '';
  } catch (e) { why += ' / ' + String(e && e.message ? e.message : e); }
  console.error('[PDF] リンクで共有できません: ' + why);
  return why;
}
function sharedWithLink_(file) {
  try {
    var a = file.getSharingAccess();
    return !!a && (a == DriveApp.Access.ANYONE_WITH_LINK || a == DriveApp.Access.ANYONE);
  } catch (e) { return false; }
}

// リンクで共有できなかったときの知らせ：動かしたGoogleアカウントと、考えられること・どうするか。
// 会社などの組織のアカウント（Google Workspace）は、組織の設定でリンクの共有が禁止されていることがある（Gmailのアカウントには無い）。
// ブラウザで複数のアカウントにログインしていると、ふだんと違うアカウントで動くことがある
function linkShareProblem_(why) {
  var user = '';
  try { user = Session.getEffectiveUser().getEmail() || ''; } catch (e) {}
  return 'PDFを「リンクを知っている全員が閲覧可」にできませんでした（少し待って3回やり直しました）。'
    + 'リンクを受け取った方が開けないため、PDFは登録していません。\n'
    + '動かしたGoogleアカウント: ' + (user || '（分かりませんでした）') + '\n'
    + '考えられること:\n'
    + (/@(gmail|googlemail)\.com$/i.test(user) ? ''
      : '・このアカウントが会社などの組織のアカウント（Google Workspace）で、組織の設定でリンクの共有が禁止されている'
        + ' → リンクの共有ができるアカウント（ふだんチャプターで使っているアカウント・スプレッドシートの持ち主など）で作り直してください。\n')
    + '・上のアカウントが、ふだん使っているものと違う（ブラウザで複数のGoogleアカウントにログインしていると起こります）'
    + ' → ふだんのアカウントだけでログインした画面（Chromeの別のプロファイル・シークレットウィンドウ）で作り直してください。\n'
    + '・Googleドライブの一時的な不調 → 数分おいて、もう一度お試しください。\n'
    + '（Googleの返事: ' + why + '）';
}

// 前のPDFを差し替えられずに新しく作ったとき（URLが変わった）の知らせ。送ったリンクは古い中身のままなので、送り直してもらう
function pdfRecreatedNote_(info) {
  return info && info.recreated
    ? "<p style='color:#c00; font-weight:bold;'>⚠ 前のPDFを差し替えられなかったため（消した・権限が無いなど）、新しいPDFを作りました。URLが変わっています。"
      + "すでにリンクを送った方には、新しいリンクを送り直してください。</p>"
    : "";
}

// 前に作ったPDFの中身を差し替える（URL・共有はそのまま）。ゴミ箱にあれば戻してから（ゴミ箱のままだとリンクが開けない）。
// 差し替えられない（消した・権限が無いなど）ときは false（呼び出し側で新しく作る）
function replacePdfFile_(id, blob, fileName) {
  try {
    var meta = Drive.Files.get(id, { fields: 'id,trashed', supportsAllDrives: true });
    if (meta && meta.trashed) Drive.Files.update({ trashed: false }, id, null, { supportsAllDrives: true });
    Drive.Files.update({ name: fileName }, id, blob, { supportsAllDrives: true });
    return true;
  } catch (e) {
    console.warn('[PDF] 前のPDFを差し替えられないので、新しく作ります: ' + (e && e.message ? e.message : e));
    return false;
  }
}

function exportSheetToPdf(sheet, fileName, fileIdPropKey, out) {
  var ss = getSS_(), spreadsheetId = ss.getId(), sheetId = sheet.getSheetId(), lastRow = sheet.getLastRow();
  var url = "https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?exportFormat=pdf&format=pdf&size=A4&portrait=true&fitw=true&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&gid=" + sheetId + "&r1=0&c1=0&r2=" + lastRow + "&c2=7";
  var blob = fetchSheetPdf_(sheet, url, fileName), props = PropertiesService.getScriptProperties();
  var existingId = fileIdPropKey ? props.getProperty(fileIdPropKey) : null;
  if (existingId && replacePdfFile_(existingId, blob, fileName)) return DriveApp.getFileById(existingId).getUrl();
  if (existingId && out) out.recreated = true;   // 前のPDFを差し替えられず、新しいURLになった
  var pdfFile = createSharedPdf_(spreadsheetId, blob);
  if (fileIdPropKey) props.setProperty(fileIdPropKey, pdfFile.getId());
  return pdfFile.getUrl();
}

// 差し替えは中身だけ（URLはそのまま）。登録してあるファイルが見つからない（削除した）ときだけ新しく作る（URLが変わる）。
// 権限が無いなど、ほかの理由で差し替えられないときは新しく作らない（勝手にURLが変わり、送ったメールのリンクが古いままになるため）
function uploadMemberBookBlob_(blob) {
  var props = PropertiesService.getScriptProperties(), fileId = memberBookTargetId_();
  if (fileId) {
    var before = (memberBookFileInfo_(fileId) || {}).modifiedMs || 0;
    var r = memberBookReplace_(fileId, blob);
    if (r.ok) {
      props.setProperty('MEMBER_BOOK_UPDATED', new Date().toISOString());
      var chk = memberBookAfterReplace_(fileId, before);
      return { msg: "更新しました（URLはそのままです）。\n" + chk.note, url: props.getProperty('MEMBER_BOOK_URL') || chk.info.url };
    }
    if (!r.notFound) return { error: r.message };
  }
  var made = memberBookCreate_(blob);
  props.setProperty('MEMBER_BOOK_UPDATED', new Date().toISOString());
  return { msg: (fileId ? "登録してあったファイルが見つからないため、新しく作って登録しました（URLが変わりました。これからのメールには新しいURLが入ります）。"
                        : "新規登録しました。")
               + (made.shared ? "" : "\n※ リンクの共有を設定できませんでした（組織の設定など）。ドライブで共有を確かめてください。"), url: made.url };
}
// 登録してあるメンバーブックのファイルの様子（ドライブに聞く）→ { id, name, url, modified: 'yyyy/MM/dd HH:mm', modifiedMs, owner, size }
// 名前が同じ「MemberBook.pdf」がドライブにいくつもあると、見ているファイルと登録してあるファイルが違うことがあるので、画面に出す
function memberBookFileInfo_(id) {
  if (!id) return null;
  try {
    var f = Drive.Files.get(id, { fields: 'id,name,webViewLink,modifiedTime,size,trashed,owners(displayName,emailAddress)', supportsAllDrives: true });
    var t = f.modifiedTime ? new Date(f.modifiedTime) : null;
    return { id: id, name: f.name || '', url: f.webViewLink || ('https://drive.google.com/file/d/' + id + '/view'), trashed: !!f.trashed,
             modified: t ? Utilities.formatDate(t, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') : '', modifiedMs: t ? t.getTime() : 0,
             owner: (f.owners && f.owners[0]) ? (f.owners[0].displayName || f.owners[0].emailAddress || '') : '',
             size: f.size ? Math.round(Number(f.size) / 104857.6) / 10 : 0 };
  } catch (e) {
    return { id: id, error: String(e && e.message ? e.message : e) };
  }
}
// 差し替えるファイル：リンク集・案内メールに出しているリンク（MEMBER_BOOK_URL）のファイル。
// 覚えているファイルID（MEMBER_BOOK_ID）がそれと違っていたら、リンクの方にそろえる
// （前は ID の方を差し替えていたので、リンク集・メールのリンクで見るファイルが替わらないことがあった）
function memberBookTargetId_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('MEMBER_BOOK_ID') || '', fromUrl = extractDriveId_(props.getProperty('MEMBER_BOOK_URL') || '');
  if (fromUrl && fromUrl !== id) {
    console.warn('[MBOOK] 覚えているファイルID（' + id + '）がリンクのファイル（' + fromUrl + '）と違うので、リンクの方にそろえます');
    props.setProperty('MEMBER_BOOK_ID', fromUrl);
    id = fromUrl;
  }
  return id;
}
// 画面用：登録してあるメンバーブックのファイル
function getMemberBookFileInfo() {
  try {
    var id = memberBookTargetId_();
    return { ok: true, file: memberBookFileInfo_(id) };
  } catch (e) {
    return { ok: false, message: String(e && e.message ? e.message : e) };
  }
}
// 差し替えたあと、ドライブのファイルの更新日時が新しくなったかを確かめ、URL を実際のファイルのものにそろえる。
// 戻り値 { info, note }（note … 知らせる文。更新日時が変わっていなければ ⚠）
function memberBookAfterReplace_(id, beforeMs) {
  var props = PropertiesService.getScriptProperties(), info = memberBookFileInfo_(id) || {}, note = '';
  if (info.url && !info.error && !props.getProperty('MEMBER_BOOK_URL')) props.setProperty('MEMBER_BOOK_URL', info.url);
  if (info.error) note = '（差し替えたファイルの様子を確かめられませんでした: ' + info.error + '）';
  else {
    note = '差し替えたファイル：「' + info.name + '」' + (info.owner ? '（持ち主 ' + info.owner + '）' : '') + '　ドライブの更新日時 ' + info.modified
      + '。ドライブの「版を管理」に新しい版が入っています。';
    if (beforeMs && info.modifiedMs && info.modifiedMs <= beforeMs) {
      note = '⚠ 差し替えたはずですが、ドライブのファイルの更新日時が変わっていません（' + info.modified + '）。少し待ってから、もう一度お試しください。\n' + note;
    }
  }
  return { info: info, note: note };
}

// 登録してあるメンバーブックの中身だけを差し替える（ゴミ箱にあれば戻してから）。
// 戻り値 { ok } か { ok: false, notFound: 見つからない（削除した）, message: 知らせ }
function memberBookReplace_(id, blob) {
  var trashed = false;
  try {
    var meta = Drive.Files.get(id, { fields: 'id,trashed', supportsAllDrives: true });
    trashed = !!(meta && meta.trashed);
    if (trashed) Drive.Files.update({ trashed: false }, id, null, { supportsAllDrives: true });
    Drive.Files.update({}, id, blob, { supportsAllDrives: true });   // 中身だけ（名前・共有はそのまま）
    return { ok: true };
  } catch (e) {
    var msg = String(e && e.message ? e.message : e);
    console.error('[MBOOK] 差し替え: ' + msg);
    if (/not ?found|見つか/i.test(msg)) {
      return { ok: false, notFound: true, message: '登録してあるメンバーブック（メールで送るPDF）のファイルが見つかりませんでした（削除した・ゴミ箱を空にした など）。' };
    }
    // このアプリへのGoogleドライブの許可（認可）が足りない：許可し直してもらう（ファイルの権限の話ではない）
    if (/authentication scopes|permission to call|authorization is required|認可|承認/i.test(msg)) {
      return { ok: false, message: driveHelpHint_(new Error('Googleドライブへの許可が足りません（' + msg + '）')) };
    }
    // 持ち主がゴミ箱に入れた：戻せるのは持ち主だけ
    if (trashed && /permission|権限|forbidden/i.test(msg)) {
      return { ok: false, message: 'メンバーブック（メールで送るPDF）のファイルが、持ち主のゴミ箱に入っています。持ち主に、ゴミ箱から戻してもらってください。\n（' + msg + '）' };
    }
    if (/permission|権限|forbidden|access denied|アクセスが拒否/i.test(msg)) {
      var owner = '';
      try {
        var o = Drive.Files.get(id, { fields: 'owners(displayName,emailAddress)', supportsAllDrives: true });
        owner = (o && o.owners && o.owners[0]) ? (o.owners[0].displayName || o.owners[0].emailAddress || '') : '';
      } catch (x) {}
      return { ok: false, message: 'メンバーブック（メールで送るPDF）のファイルを差し替える権限がありません。\n'
        + 'ファイルの持ち主' + (owner ? '（' + owner + ' さん）' : '') + 'に、このファイルの「編集者」にしてもらってから、もう一度お試しください。\n'
        + '（新しく作り直すとURLが変わり、送ったメールのリンクが古いままになるので、作り直さないでください）\n（' + msg + '）' };
    }
    return { ok: false, message: 'メンバーブック（メールで送るPDF）を差し替えられませんでした（' + msg + '）。少し待ってから、もう一度お試しください。' };
  }
}
// メンバーブック（メールで送るPDF）のファイルを新しく作り、リンクを知っている全員が見られるようにして登録する。
// 置き場所は素材フォルダの「03_生成物」（共有フォルダなら、ほかの役員も差し替えられる）。素材フォルダが無ければマイドライブ
function memberBookCreate_(blob) {
  var props = PropertiesService.getScriptProperties(), res = { name: 'MemberBook.pdf', mimeType: 'application/pdf' }, file;
  try { res.parents = [getAssetFolder_('output').getId()]; } catch (e) {}
  try { file = Drive.Files.create(res, blob, { supportsAllDrives: true }); }
  catch (e) {
    if (!res.parents) throw e;                          // 03_生成物 に書けない（見るだけの共有など）：マイドライブに作る
    console.warn('[MBOOK] 03_生成物に作れません: ' + (e && e.message ? e.message : e));
    delete res.parents;
    file = Drive.Files.create(res, blob, { supportsAllDrives: true });
  }
  var f = DriveApp.getFileById(file.id), shared = !shareWithLink_(f);
  var url = f.getUrl();
  props.setProperty('MEMBER_BOOK_ID', file.id);
  props.setProperty('MEMBER_BOOK_URL', url);
  return { id: file.id, url: url, shared: shared };
}

// ダイアログからは base64 文字列で受け取る（フォーム＋ファイル送信は環境により
// サーバー関数に到達せず「サーバーエラー」になるため使用しない）
function uploadMemberBookBase64(base64, name) {
  try {
    console.log("[MEMBERBOOK] upload start name=" + name + " b64len=" + (base64 ? base64.length : 0));
    if (!base64) return { error: "ファイルデータが空です。もう一度お試しください。" };
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), "application/pdf", name || "MemberBook.pdf");
    return uploadMemberBookBlob_(blob);
  } catch (e) {
    console.error("[MEMBERBOOK] exception: " + (e && e.stack ? e.stack : e));
    return { error: "登録中にエラーが発生しました: " + (e && e.message ? e.message : e) };
  }
}

// 旧方式（フォーム送信）互換用
function uploadMemberBook(formObject) {
  return uploadMemberBookBlob_(formObject.pdfFile);
}

// PDF/画像 blob から Gemini でメンバーを読み取る（共通処理）。名簿にはまだ書かない：
// 読み取った内容と、名簿に当てはめた結果（変わる方・足す方・PDFに無い方・番号の重なり）を返し、
// 画面で確かめてから applyMemberListOcr で反映する（member_master_srv.js）
function extractMembersFromPdfBlob_(blob) {
  console.log("[OCR] extract start");
  if (!blob) return { ok: false, message: "ファイルを取得できませんでした。" };
  var bytes = blob.getBytes();
  var sizeMB = bytes.length / 1048576;
  var mime = blob.getContentType() || "application/pdf";
  console.log("[OCR] size=" + sizeMB.toFixed(2) + "MB type=" + mime);

  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('GEMINI_API_KEY');
  var modelName = props.getProperty('GEMINI_MODEL_NAME') || "gemini-2.5-flash";
  if (!apiKey) return { ok: false, message: "Gemini APIキーが設定されていません。メニュー「⚙️ Gemini API・モデル設定」から設定してください。" };
  if (sizeMB > 15) return { ok: false, message: "PDFが大きすぎます（" + sizeMB.toFixed(1) + "MB）。Geminiに送れるのは約15MBまでです。ページ数を減らす／画質を下げてください。" };

  var promptText =
    "添付のファイルはBNIチャプターの「メンバーリスト」です。表形式で、列は\n" +
    "「No / 氏名(ふりがな) / カテゴリー / 会社名（屋号） / 役職 / メモ」です。\n" +
    "また、表の途中に『企業サポート』『研修・教育』『不動産関連』のような\n" +
    "業種区分の見出し行があり、それ以降のメンバーはその区分に属します。\n\n" +
    "全メンバーを漏れなく、次の項目で抽出してください。\n" +
    "・no      … 番号。表記どおりの文字列（例: 1, 12）\n" +
    "・name    … 氏名のみ。ふりがなの括弧書きは含めない\n" +
    "・kana    … 氏名の括弧内のふりがな。無ければ空文字\n" +
    "・block   … そのメンバーが属する業種区分の見出し（例: 企業サポート）\n" +
    "・title   … カテゴリー列の内容（例: 生命保険(法人)）\n" +
    "・company … 会社名（屋号）。ふりがなが併記されていれば除き、社名のみ\n" +
    "・role    … 役職列の内容。無ければ空文字\n" +
    "・memo    … メモ列の内容（例: ビジターホスト、メンター、〇〇委員）。無ければ空文字\n" +
    "・改行で折り返されている項目は1つにつなげてください。\n" +
    "・出力は必ず次のJSONのみ（前後に説明文やコードブロック記号を付けない）:\n" +
    "{ \"members\": [ { \"no\": \"1\", \"name\": \"山田 太郎\", \"kana\": \"やまだ たろう\"," +
    " \"block\": \"企業サポート\", \"title\": \"生命保険(法人)\", \"company\": \"○○株式会社\"," +
    " \"role\": \"\", \"memo\": \"ビジターホスト\" } ] }";

  var payload = {
    "contents": [{ "parts": [
      { "text": promptText },
      { "inlineData": { "mimeType": mime, "data": Utilities.base64Encode(bytes) } }
    ]}],
    "generationConfig": { "responseMimeType": "application/json" }
  };

  console.log("[OCR] calling Gemini model=" + modelName);
  var response = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + modelName + ":generateContent?key=" + apiKey, {
    method: "post", contentType: "application/json", payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  var httpCode = response.getResponseCode();
  var respText = response.getContentText();
  console.log("[OCR] http=" + httpCode + " body(head)=" + respText.slice(0, 300));
  if (httpCode !== 200) return { ok: false, message: "Gemini APIがエラーを返しました (HTTP " + httpCode + ")。\n" + respText.slice(0, 500) };

  var resData = JSON.parse(respText);
  if (resData.error) return { ok: false, message: "Gemini APIエラー: " + resData.error.message };
  if (!resData.candidates || !resData.candidates[0] || !resData.candidates[0].content) {
    return { ok: false, message: "Geminiから有効な応答が得られませんでした（安全性ブロック等の可能性）。\n" + respText.slice(0, 500) };
  }
  var text = resData.candidates[0].content.parts[0].text;
  var mm = text.match(/\{[\s\S]*\}/);
  if (!mm) return { ok: false, message: "解析結果(JSON)を取得できませんでした。応答: " + String(text).slice(0, 300) };
  var parsed = JSON.parse(mm[0]);
  var rawMembers = parsed.members || [];

  // 読み取った内容は、確かめてから「メンバー名簿」へ統合する（氏名で突き合わせる。写真・一言コメント・日付など
  // PDFに無い項目は既存の値を残す）。
  var extracted = [];
  for (var k = 0; k < rawMembers.length; k++) {
    var item = rawMembers[k] || {};
    var no = item.no != null ? String(item.no).trim() : "";
    var name = item.name != null ? normalizeSpace(String(item.name)) : "";
    if (no === "" && name === "") continue;
    extracted.push({
      no: no, name: name,
      kana: item.kana != null ? normalizeSpace(String(item.kana)) : "",
      cat: item.block != null ? String(item.block).trim() : "",
      title: item.title != null ? String(item.title).trim() : "",
      company: item.company != null ? String(item.company).trim() : "",
      role: item.role != null ? String(item.role).trim() : "",
      memo: item.memo != null ? String(item.memo).trim() : ""
    });
  }
  console.log("[OCR] extracted=" + extracted.length);
  if (extracted.length === 0) return { ok: false, message: "メンバー情報を抽出できませんでした。PDF内容やモデル設定をご確認ください。" };
  var mm = getMemberMaster();
  if (!mm.ok) return mm;
  var summary = ocrPlanSummary_(extracted, mm.members || []);
  return { ok: true, preview: true, extracted: extracted, summary: summary,
           message: ocrSummaryText_(summary, false) + "\n\nまだ名簿は変えていません。内容を確かめて「名簿に反映」を押してください。" };
}

// 方式1: ダイアログから直接アップロード（小さめPDF向け）
function processPdfForm(formObject) {
  try {
    console.log("[OCR] processPdfForm start");
    if (!formObject || !formObject.pdfFile) return { ok: false, message: "PDFファイルが選択されていません。" };
    return extractMembersFromPdfBlob_(formObject.pdfFile);
  } catch (e) {
    console.error("[OCR] processPdfForm exception: " + (e && e.stack ? e.stack : e));
    return { ok: false, message: "取り込み中に例外が発生しました: " + (e && e.message ? e.message : e) };
  }
}

// 方式2: Googleドライブに置いたPDFをリンク/IDで指定（大きいPDFでも送信上限を回避）
function processMemberListFromDrive(linkOrId) {
  try {
    console.log("[OCR] processMemberListFromDrive input=" + linkOrId);
    if (!linkOrId) return { ok: false, message: "ドライブの共有リンクまたはファイルIDを入力してください。" };
    var s = String(linkOrId).trim();
    var m = s.match(/\/d\/([-\w]{25,})/) || s.match(/[?&]id=([-\w]{25,})/);
    var id = m ? m[1] : (/^[-\w]{25,}$/.test(s) ? s : "");
    if (!id) return { ok: false, message: "ファイルIDを認識できませんでした。共有リンク（.../d/xxxx/...）またはIDをご確認ください。" };
    var file;
    try { file = DriveApp.getFileById(id); } catch (e) {
      return { ok: false, message: "ドライブのファイルを開けませんでした（ID: " + id + "）。ファイルの存在や権限をご確認ください。" };
    }
    console.log("[OCR] drive file=" + file.getName());
    return extractMembersFromPdfBlob_(file.getBlob());
  } catch (e) {
    console.error("[OCR] processMemberListFromDrive exception: " + (e && e.stack ? e.stack : e));
    return { ok: false, message: "取り込み中に例外が発生しました: " + (e && e.message ? e.message : e) };
  }
}

// 方式A: ダイアログで選んだファイルをbase64文字列として送る
// （フォーム＋ファイル入力の google.script.run 送信が失敗する環境を回避する）
function processMemberListBase64(base64, name) {
  try {
    console.log("[OCR] processMemberListBase64 start name=" + name + " b64len=" + (base64 ? base64.length : 0));
    if (!base64) return { ok: false, message: "ファイルデータが空です。もう一度お試しください。" };
    var bytes = Utilities.base64Decode(base64);
    var blob = Utilities.newBlob(bytes, "application/pdf", name || "memberlist.pdf");
    return extractMembersFromPdfBlob_(blob);
  } catch (e) {
    console.error("[OCR] processMemberListBase64 exception: " + (e && e.stack ? e.stack : e));
    return { ok: false, message: "取り込み中に例外が発生しました: " + (e && e.message ? e.message : e) };
  }
}


function testGeminiConnection() {
  var ui = SpreadsheetApp.getUi();
  try {
    var props = PropertiesService.getScriptProperties();
    var apiKey = props.getProperty('GEMINI_API_KEY');
    var modelName = props.getProperty('GEMINI_MODEL_NAME') || "gemini-2.5-flash";
    if (!apiKey) { ui.alert("Gemini接続テスト", "APIキーが未設定です。メニュー「⚙️ Gemini API・モデル設定」から設定してください。", ui.ButtonSet.OK); return; }
    var payload = { "contents": [{ "parts": [{ "text": "「OK」とだけ返答してください。" }] }] };
    var response = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + modelName + ":generateContent?key=" + apiKey, {
      method: "post", contentType: "application/json", payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    var httpCode = response.getResponseCode();
    var body = response.getContentText();
    var msg;
    if (httpCode === 200) {
      var d = JSON.parse(body);
      var t = (d.candidates && d.candidates[0] && d.candidates[0].content) ? d.candidates[0].content.parts[0].text : "(応答本文なし)";
      msg = "✅ 成功 (HTTP 200)\nモデル: " + modelName + "\n応答: " + String(t).slice(0, 100) + "\n\nGeminiとの通信は正常です。OCRが失敗する場合はPDFのサイズ・内容が原因の可能性があります。";
    } else {
      msg = "❌ 失敗 (HTTP " + httpCode + ")\nモデル: " + modelName + "\n\n" + body.slice(0, 500);
    }
    ui.alert("Gemini接続テスト", msg, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert("Gemini接続テスト", "例外が発生しました:\n" + (e && e.message ? e.message : e), ui.ButtonSet.OK);
  }
}

// === メール関連処理 ===
var WEB_APP_URL = "";
var SECRET_TOKEN = "ActiveChapterSecret2026";

function getMailWebAppSettings() {
  requireSheetAccess_();
  var props = PropertiesService.getScriptProperties();
  return {
    webAppUrl: props.getProperty('MAIL_WEB_APP_URL') || "",
    webAppToken: props.getProperty('MAIL_WEB_APP_TOKEN') || ""
  };
}
function saveMailWebAppSettings(data) {
  requireSheetAccess_();
  var props = PropertiesService.getScriptProperties(), url = (data.webAppUrl || "").trim();
  props.setProperty('MAIL_WEB_APP_URL', url);
  props.setProperty('MAIL_WEB_APP_TOKEN', (data.webAppToken || "").trim());
  var warn = mailWebAppUrlWarning_(url);
  return "メール送信用のWeb App設定を保存しました。" + (warn ? "\n⚠ " + warn : "")
    + (url ? "\n「代理送信を確かめる」で、送れるかどうかを確かめられます（メールは送りません）。" : "");
}

// 代理送信の Web App のURLとして使えない形なら、その理由（使えそうなら ''）
function mailWebAppUrlWarning_(url) {
  if (!url) return '';
  if (/\/dev(\?|$)/.test(url)) return 'URLの最後が「/dev」です。/dev のURLは持ち主の方しか使えないため、送れません。「デプロイを管理」に出ている「/exec」で終わるURLを入れてください。';
  if (!/^https:\/\/script\.google\.com\/(a\/[^\/]+\/)?macros\/s\/[^\/]+\/exec(\?.*)?$/.test(url)) {
    return '「https://script.google.com/macros/s/…/exec」の形のURLではありません。代理送信用にデプロイした Web App のURLか確かめてください。';
  }
  var mine = '';
  try { mine = getWebAppUrl_(); } catch (e) { mine = ''; }
  if (mine && mine.replace(/\?.*$/, '') === url.replace(/\?.*$/, '')) {
    return 'このURLは、名簿システムのウェブアプリ（メンバーが開く画面）のURLです。ログインが要るため、代理送信には使えません。';
  }
  return '';
}

// 代理送信の Web App の返事が、送った結果（JSON）でなかったとき：何が返ってきたかを、直し方つきの文にする。
// （以前は「SyntaxError: Unexpected token '<'」とだけ出て、送れていないことも、直し方も分からなかった）
// ctx … 'send'（送る画面。「自分のGmailから送る」を案内する）／'test'（確かめるとき。メールの話はしない）
var MAIL_RELAY_FIX_ = '\n今すぐ送るには：この画面の「自分のGmailから送る」を押すか、⚙️ 設定 ＞ メールテンプレート の'
  + '「代理送信 Web App URL」を空欄にして保存してから送ってください（その画面を開いている方のGmailから送ります）。';
var MAIL_RELAY_FIX_TEST_ = '\n代理送信を使わないなら、「代理送信 Web App URL」を空欄にして保存してください（送る画面を開いている方のGmailから送ります）。';
function relayProblem_(code, text, ctx) {
  var t = String(text || ''), title = ((t.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1] || '').replace(/\s+/g, ' ').trim();
  var test = ctx === 'test', head = test ? '' : 'このメールは送られていません。', fix = test ? MAIL_RELAY_FIX_TEST_ : MAIL_RELAY_FIX_;
  if (/accounts\.google\.com|ServiceLogin|signin|ログイン|Sign in/i.test(t)) {
    return head + '代理送信の Web App が、Googleにログインしないと使えない設定になっています（ログインの画面が返ってきました）。'
      + '代理送信用の Apps Script の「デプロイを管理」で「次のユーザーとして実行：自分」「アクセスできるユーザー：全員」にして、'
      + 'デプロイし直してください（URLの最後が /dev のもの、名簿システムのウェブアプリ（メンバーが開く画面）のURLは使えません）。' + fix;
  }
  // 「Script function not found: doPost」（doPost の無いスクリプト）。「見つかりません」より先に見る
  if (/(not found|見つかりません)[^<]{0,40}doPost/i.test(t)) {
    return head + 'そのURLの Web App には、メールを送る仕組み（doPost）がありません。代理送信用にデプロイした Web App のURLか確かめてください。' + fix;
  }
  if (code === 404 || /見つかりません|not found|ファイルを開くことができません|unable to open the file/i.test(t)) {
    return head + '代理送信の Web App のURLが見つかりません（デプロイを削除した・URLが違う）。設定のURLを確かめてください。' + fix;
  }
  if (/承認|Authorization is required|requires authorization/i.test(t)) {
    return head + '代理送信の Web App の持ち主の方が、Googleの許可をしていません。持ち主の方が Apps Script の画面で一度実行して、許可してください。' + fix;
  }
  return head + '代理送信の Web App から、送った結果ではなく別のページが返ってきました（HTTP ' + code + (title ? '・「' + title + '」' : '') + '）。' + fix;
}
// JSONでない返事が、「doPost は動いていない（送られていない）」と言い切れるページか：
// ログインの画面・見つからない（doPost が無い も）・持ち主の許可が無い。それ以外（Google側のエラーのページなど）は、送れたか分からない
function relayNotSent_(code, text) {
  var t = String(text || '');
  return code === 401 || code === 403 || code === 404
    || /accounts\.google\.com|ServiceLogin|signin|ログイン|Sign in/i.test(t)
    || /見つかりません|not found|ファイルを開くことができません|unable to open the file/i.test(t)
    || /承認|Authorization is required|requires authorization/i.test(t);
}
// 送れたか分からないときの知らせ（二重に送らないよう、確かめてもらう）
function relayUnsure_(code, text) {
  var t = String(text || ''), title = ((t.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1] || '').replace(/\s+/g, ' ').trim();
  return 'この方に送れたかどうか分かりません（代理送信の Web App から、送った結果ではなく別のページが返ってきました（HTTP ' + code
    + (title ? '・「' + title + '」' : '') + '））。代理送信の Web App の持ち主（管理者）のGmailの「送信済み」で、この方に送れているか確かめてください。'
    + '2通届かないよう、この方は「自分のGmailから送る」には入れていません。';
}

// 代理送信の Web App に送る（POST）。Web App は doPost を動かしたあと、返事を置いた別のURL（script.googleusercontent.com の
// macros/echo）を「そちらを見て」と返し（302）、そこを読みに行くと返事（JSON）が来る。この読みに行くところが、まれに
// Google側で失敗して、返事ではないページが返ることがある。そのときメールはもう送られている（doPost は動いた）ので、
// 「送られていません」とは言わずに、返事だけを読み直す（読み直してもメールは送られない）。
// 以前は転送をまかせていたため、送れていたのに「動いていない」と止め、その方も「自分のGmailから送る」に入れていた（2通届く）。
// → { json: 返事（JSON）か null, code, text, ran: doPost が動いた（true）・動いていない（false）・分からない（null） }
function callMailRelay_(url, payload) {
  var res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload),
                                     muteHttpExceptions: true, followRedirects: false });
  var code = res.getResponseCode(), loc = responseHeader_(res, 'Location');
  if (code >= 300 && code < 400 && loc) {
    if (/^https:\/\/script\.googleusercontent\.com\//.test(loc)) {
      var c = 0, t = '', out = null;
      for (var attempt = 0; attempt < 3 && !out; attempt++) {
        if (attempt) Utilities.sleep(2000 * attempt);
        try {
          var r = UrlFetchApp.fetch(loc, { muteHttpExceptions: true, followRedirects: true });
          c = r.getResponseCode(); t = r.getContentText(); out = relayJson_(t);
        } catch (e) { c = 0; t = String(e && e.message ? e.message : e); }
      }
      if (!out) console.error('[MAIL] 代理送信の返事を受け取れません（doPost は動いた）: HTTP ' + c + ' ' + t.slice(0, 300));
      return { json: out, code: c, text: t, ran: true };
    }
    // ログインの画面へ（doPost は動いていない）・そのほかの行き先（分からない）
    return { json: null, code: code, text: 'Location: ' + loc, ran: /accounts\.google\.com/.test(loc) ? false : null };
  }
  var text = res.getContentText(), json = relayJson_(text);
  if (!json) console.error('[MAIL] 代理送信の Web App の返事が JSON ではありません: HTTP ' + code + ' ' + text.slice(0, 300));
  return { json: json, code: code, text: text, ran: null };
}
function relayJson_(t) {
  try { var o = JSON.parse(t); return o && typeof o === 'object' ? o : null; } catch (e) { return null; }
}
function responseHeader_(res, name) {
  var h = {};
  try { h = (res.getAllHeaders ? res.getAllHeaders() : res.getHeaders()) || {}; } catch (e) { h = {}; }
  for (var k in h) if (String(k).toLowerCase() === String(name).toLowerCase()) return String(Array.isArray(h[k]) ? h[k][0] : h[k]);
  return '';
}
function relayTokenProblem_(ctx) {
  var test = ctx === 'test';
  return (test ? '' : 'このメールは送られていません。') + '代理送信の合言葉（シークレットトークン）が、代理送信の Web App と合っていません。'
    + '⚙️ 設定 ＞ メールテンプレート の「代理送信用 シークレットトークン」を確かめてください。' + (test ? MAIL_RELAY_FIX_TEST_ : MAIL_RELAY_FIX_);
}
// 送る方（この画面を開いている方）のメールアドレス。分からなければ ''
function mailSenderAddress_() {
  try { return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || ''; } catch (e) { return ''; }
}

// === Web App（メールの代理送信）が動いているかを確かめる ===
// 代理送信の Web App に、メールを送らずに返事だけをもらう（doPost の ping）。確かめること：
//   ・届くか（ログインの画面・見つからないページが返らないか）・合言葉が合っているか
//   ・その Web App の持ち主のGmailで送れるか（Gmailの許可。新しい版の Web App だけが答える）・送信元のアドレスと版
// → { ok, reachable, sender, version, old（確かめる仕組みの無い古い版）, message }
function pingMailWebApp_(url, token) {
  var warn = mailWebAppUrlWarning_(url), tail = warn ? '\n⚠ ' + warn : '';
  try {
    var call = callMailRelay_(url, { token: token, ping: true }), r = call.json;
    if (!r && call.ran === true) {
      // 届いて動いたが、返事を受け取れなかった（Google側の一時的な不調）。止めずに送ってみてもらう
      return { ok: true, reachable: true, unconfirmed: true,
               message: '代理送信の Web App には届きましたが、返事を受け取れませんでした（Google側の一時的な不調）。送れるかは、送ってみると分かります。' };
    }
    if (!r) return { ok: false, reachable: false, message: relayProblem_(call.code, call.text, 'test') + tail };
    if (/アクセス権限がありません/.test(String(r.error || ''))) return { ok: false, reachable: true, message: relayTokenProblem_('test') };
    if (r.success && r.ping) {
      var who = (r.sender ? '送信元：' + r.sender : '') + (r.version ? (r.sender ? '・' : '') + 'Web App の版：' + r.version : '');
      if (r.gmail === false) {
        return { ok: false, reachable: true, sender: r.sender || '', version: r.version || '',
                 message: '代理送信の Web App には届きましたが、その Web App の持ち主の方（' + (r.sender || '持ち主') + '）が Gmail の許可をしていないため、送れません'
                   + (r.gmailError ? '（' + r.gmailError + '）' : '') + '。持ち主の方が Apps Script の画面で一度実行して、Gmail を許可してください。' + MAIL_RELAY_FIX_TEST_ };
      }
      return { ok: true, reachable: true, sender: r.sender || '', version: r.version || '',
               message: '代理送信の Web App は動いています。送れます' + (who ? '（' + who + '）' : '') + '。' };
    }
    // 古い版の代理送信（確かめる仕組みの無いもの）：返事は来ているので、届いてはいる。Gmailで送れるかは、テストメールで確かめる
    return { ok: true, reachable: true, old: true,
             message: '代理送信の Web App から返事がありました。ただし古い版のため、Gmail で送れるかまでは確かめられません。'
               + '「テストメールを送る」で確かめてください（代理送信の Web App を新しい版にすると、ここで確かめられます）。' };
  } catch (e) {
    return { ok: false, reachable: false, message: '代理送信の Web App に届きませんでした: ' + (e && e.message ? e.message : e) + tail };
  }
}
// 画面に入っている値（保存していなくてもよい）か、保存してある設定か → { url, token }
function mailRouteOf_(data) {
  if (data && data.webAppUrl != null) {
    return { url: String(data.webAppUrl).trim(), token: String(data.webAppToken == null ? '' : data.webAppToken).trim() || SECRET_TOKEN };
  }
  return getActiveMailWebApp_();
}

// 設定の画面の「代理送信を確かめる」（メールは送らない）。data … 画面に入っている URL・合言葉（無ければ保存してある設定）
function testMailWebApp(data) {
  requireSheetAccess_();
  var route = mailRouteOf_(data), me = mailSenderAddress_();
  if (!route.url) return { ok: true, route: 'direct', me: me, message: '代理送信は使いません。メールは、送る画面を開いている方のGmailから送ります' + (me ? '（いまは ' + me + '）' : '') + '。' };
  var p = pingMailWebApp_(route.url, route.token);
  p.route = 'relay'; p.me = me;
  return p;
}

// 「メールの確認・一括送信」を開いたとき：どこから送るか・送れる状態か（代理送信なら、送る前に確かめておく）
function getMailSendStatus() {
  var me = mailSenderAddress_(), cfg = getActiveMailWebApp_();
  if (!cfg.url) return { ok: true, route: 'direct', me: me, message: '送信元：この画面を開いている方のGmail' + (me ? '（' + me + '）' : '') + '。' };
  var p = pingMailWebApp_(cfg.url, cfg.token);
  p.route = 'relay'; p.me = me;
  return p;
}

// テストメールを1通、本当に送る（件名・本文は決まった文。どこから送るかは、案内メールと同じ）。
// data.to … 送り先（無ければ操作した方のアドレス）。data.webAppUrl・webAppToken … 設定の画面に入っている値（無ければ保存してある設定）
function sendMailTest(data) {
  requireSheetAccess_();
  data = data || {};
  var me = mailSenderAddress_(), to = String(data.to || '').normalize('NFKC').trim() || me;
  if (!to || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) return { ok: false, message: 'テストメールの送り先のメールアドレスを入れてください。' };
  var route = mailRouteOf_(data), when = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  var subject = '【' + chapterLabel_() + '】メール送信のテスト（' + when + '）';
  var body = 'これは、名簿システムの「テストメールを送る」で送った、確かめのためのメールです（返信はいりません）。\n\n'
    + '送った日時：' + when + '\n送り方：' + (route.url ? '代理送信の Web App' : (me ? me + ' の' : '操作した方の') + 'Gmail') + '\n\n'
    + 'このメールが届いていれば、ビジターへの案内メールも同じように送れます。';
  var options = { name: chapterLabel_() };
  try {
    if (!route.url) {
      GmailApp.sendEmail(to, subject, body, options);
      return { ok: true, message: to + ' に、' + (me ? me + ' の' : 'あなたの') + 'Gmailからテストメールを送りました。届いたか確かめてください。' };
    }
    var call = callMailRelay_(route.url, { token: route.token, to: to, subject: subject, body: body, options: options }), r = call.json;
    if (!r && call.ran === true) {
      return { ok: true, message: to + ' に、代理送信の Web App からテストメールを送りました。ただし「送れました」の返事を受け取れませんでした'
        + '（Google側の一時的な不調）。届いたか確かめてください（届かないときは、迷惑メールのフォルダも）。' };
    }
    if (!r) {
      return { ok: false, message: relayNotSent_(call.code, call.text) ? 'テストメールは送られていません。' + relayProblem_(call.code, call.text, 'test')
        : 'テストメールが送れたかどうか分かりません（代理送信の Web App から、送った結果ではなく別のページが返ってきました（HTTP ' + call.code + '））。届いたか確かめてください。' };
    }
    if (!r.success) {
      return { ok: false, message: 'テストメールは送られていません。' + (/アクセス権限がありません/.test(String(r.error || ''))
        ? relayTokenProblem_('test') : '代理送信の Web App がエラーを返しました: ' + r.error) };
    }
    return { ok: true, message: to + ' に、代理送信の Web App からテストメールを送りました。届いたか確かめてください（届かないときは、迷惑メールのフォルダも）。' };
  } catch (e) {
    return { ok: false, message: 'テストメールを送れませんでした: ' + (e && e.message ? e.message : e) };
  }
}

// メニュー「🔧 動作確認 > メール送信のテスト（代理送信の Web App）」：送れる状態かを確かめ、よければ自分あてにテストメールを1通送る
function menuTestMailSending() {
  var ui = SpreadsheetApp.getUi(), title = 'メール送信のテスト';
  try {
    var st = getMailSendStatus(), head = (st.ok ? '✅ ' : '❌ ') + st.message, me = st.me || mailSenderAddress_();
    if (!st.ok) { ui.alert(title, head, ui.ButtonSet.OK); return st; }
    if (!me) {
      ui.alert(title, head + '\n\n（テストメールの送り先が分からないため、送るテストは ⚙️ 設定 ＞ メールテンプレート の「テストメールを送る」で行ってください）', ui.ButtonSet.OK);
      return st;
    }
    if (ui.alert(title, head + '\n\n確かめのため、' + me + ' にテストメールを1通送りますか？', ui.ButtonSet.YES_NO) !== ui.Button.YES) return st;
    var r = sendMailTest({ to: me });
    ui.alert(title, (r.ok ? '✅ ' : '❌ ') + r.message, ui.ButtonSet.OK);
    return r;
  } catch (e) {
    ui.alert(title, '確かめられませんでした: ' + (e && e.message ? e.message : e), ui.ButtonSet.OK);
    return { ok: false, message: String(e && e.message ? e.message : e) };
  }
}

function getActiveMailWebApp_() {
  var props = PropertiesService.getScriptProperties();
  var url = props.getProperty('MAIL_WEB_APP_URL');
  if (url === null || url === "") url = WEB_APP_URL;
  var token = props.getProperty('MAIL_WEB_APP_TOKEN');
  if (token === null || token === "") token = SECRET_TOKEN;
  return { url: url || "", token: token };
}

function getTemplates() {
  requireSheetAccess_();   // CC・BCC（メールアドレス）が入っているため
  var props = PropertiesService.getScriptProperties();
  return {
    cc: props.getProperty('MAIL_TPL_CC') || "", bcc: props.getProperty('MAIL_TPL_BCC') || "",
    visitorSubj: props.getProperty('MAIL_TPL_VISITOR_SUBJ') || "【" + chapterLabel_() + "】{{date}} 定例会のご案内",
    visitorBody: props.getProperty('MAIL_TPL_VISITOR_BODY') || "{{name}} 様\n\nご参加ありがとうございます。\n\n定例会開催日: {{date}}\n\nビジターリスト:\n{{visitorlist}}\n\nメンバーブック:\n{{memberbook}}",
    guestSubj: props.getProperty('MAIL_TPL_GUEST_SUBJ') || "【" + chapterLabel_() + "】{{date}} ゲスト様へのご案内",
    guestBody: props.getProperty('MAIL_TPL_GUEST_BODY') || "{{name}} 様\n\nご参加ありがとうございます。\n\n...",
    substituteSubj: props.getProperty('MAIL_TPL_SUBSTITUTE_SUBJ') || "【" + chapterLabel_() + "】{{date}} 代理参加のご案内",
    substituteBody: props.getProperty('MAIL_TPL_SUBSTITUTE_BODY') || "{{name}} 様\n\n代理でのご参加ありがとうございます。\n\n..."
  };
}

function saveTemplates(data) {
  requireSheetAccess_();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('MAIL_TPL_CC', data.cc); props.setProperty('MAIL_TPL_BCC', data.bcc);
  props.setProperty('MAIL_TPL_VISITOR_SUBJ', data.visitorSubj); props.setProperty('MAIL_TPL_VISITOR_BODY', data.visitorBody);
  props.setProperty('MAIL_TPL_GUEST_SUBJ', data.guestSubj); props.setProperty('MAIL_TPL_GUEST_BODY', data.guestBody);
  props.setProperty('MAIL_TPL_SUBSTITUTE_SUBJ', data.substituteSubj); props.setProperty('MAIL_TPL_SUBSTITUTE_BODY', data.substituteBody);
  return "テンプレートを保存しました。";
}

// === 開催日ごとのシート名 ===
// 「20260930参加者」のように yyyyMMdd を頭に付ける。
// 以前は MMdd（4桁）だったが、年が分からないため「3/25」が翌年と判定されて
// 次回の候補に出てしまうなどの誤りが起きていた。
// 既存シートの移行漏れに備えて、読み取りは4桁も受け付ける。
function sheetKeyOf_(dateObj) {
  return Utilities.formatDate(dateObj, "Asia/Tokyo", "yyyyMMdd");
}

// シート名の先頭（8桁または4桁）から開催日を求める
function meetingDateFromKey_(key) {
  key = String(key || '');
  if (/^\d{8}$/.test(key)) {
    var d = new Date(parseInt(key.substring(0, 4), 10),
                     parseInt(key.substring(4, 6), 10) - 1,
                     parseInt(key.substring(6, 8), 10));
    return isNaN(d.getTime()) ? null : d;
  }
  if (!/^\d{4}$/.test(key)) return null;
  // 以下は移行前の4桁名のための推定。作成時に控えた値があればそれを優先する。
  var saved = PropertiesService.getScriptProperties().getProperty('MEETING_DATE_' + key);
  if (saved) { var sd = new Date(saved); if (!isNaN(sd.getTime())) return sd; }
  var mm = parseInt(key.substring(0, 2), 10), dd = parseInt(key.substring(2, 4), 10);
  if (!mm || !dd) return null;
  // 4桁の名前は、年を付ける前（2026年9月まで）に作ったもの。開催日は作った日から先でもせいぜい1か月半なので、
  // 「今日から45日先まで」かつ「2026/11/30 まで」の中で、いちばん新しい年の日とみなす。
  // 以前は今日にいちばん近い年にしていたため、半年より前の回（3/25 など）が来年の回とみなされ、
  // メールの画面の既定になったり、再編集で来年の日付のシートとPDFを作ったりしていた
  var today = new Date(), limit = new Date(today.getTime());
  limit.setDate(limit.getDate() + 45);
  var cap = new Date(2026, 10, 30);
  if (limit.getTime() > cap.getTime()) limit = cap;
  for (var y = today.getFullYear() + 1; y >= today.getFullYear() - 5; y--) {
    var cand = new Date(y, mm - 1, dd);
    if (cand.getMonth() === mm - 1 && cand.getTime() <= limit.getTime()) return cand;
  }
  return null;
}

// メール画面の初期表示。対象にできる参加者シートと、既定の開催日を返す。
// 既定は「今日以降でいちばん近い開催日」＝次回の定例会。
// 次回のシートがまだ無ければ、直近の最新（いちばん新しい過去）を選ぶ。
function getEmailContext() {
  try {
    var names = getExistingVisitorSheets();
    var list = [];
    for (var i = 0; i < names.length; i++) {
      var key = (names[i].match(/^(\d{8}|\d{4})/) || [''])[0];
      var d = meetingDateFromKey_(key);
      list.push({ sheet: names[i], key: key,
                  label: d ? (d.getFullYear() + '年' + (d.getMonth() + 1) + '月' + d.getDate() + '日')
                           : names[i],
                  time: d ? d.getTime() : 0 });
    }
    // 開催日の新しい順に並べる。同じ開催日なら、年の付いた名前（20260930参加者）を先に
    list.sort(function (a, b) { return (b.time - a.time) || (b.key.length - a.key.length); });

    var today = new Date(); today.setHours(0, 0, 0, 0);
    list.forEach(function (x) { x.past = x.time > 0 && x.time < today.getTime(); });   // 過ぎた回（画面で知らせる）
    var future = list.filter(function (x) { return x.time >= today.getTime(); });
    // 今日以降でいちばん近いもの。無ければ直近の過去。同じ開催日に移行前の4桁の名前のシートもあるときは、年の付いた方
    // （以前は4桁の方＝古い回のシートが既定になり、その宛先とPDFのリンクで下書きを作っていた）
    var def = null;
    if (future.length) {
      var soon = future[future.length - 1].time;
      def = future.filter(function (x) { return x.time === soon; })[0];
    } else if (list.length) def = list[0];
    return { ok: true, sheets: list, defaultSheet: def ? def.sheet : '' };
  } catch (e) {
    console.error('[MAIL] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '開催日の一覧を取得できませんでした: ' + (e && e.message ? e.message : e), sheets: [] };
  }
}

// メールのひな形の {{name}} などを、1回でまとめて差し込む。置き換える文字は関数で返す
// （お名前・会社名の「$&」「$1」を置き換えの記号として読まない。差し込んだ文字の中の {{…}} も、もう一度は置き換えない）
function fillMailTemplate_(tpl, vals) {
  return String(tpl == null ? '' : tpl).replace(/{{(name|inviter|invitee|date|visitorlist|memberbook)}}/g, function (all, k) {
    var v = vals[k];
    return v == null ? '' : String(v);
  });
}

// sheetName を省略した場合は、開いているシート（メニューから使う従来の動き）
function generateEmailDrafts(sheetName) {
  var ss = getSS_(), sheet;
  if (sheetName) {
    sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error("シート「" + sheetName + "」が見つかりません。");
  } else {
    sheet = ss.getActiveSheet();
  }
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) throw new Error("「" + sheet.getName() + "」にデータがありません。開催日の選択をご確認ください。");
  var headers = data[0];
  var nameIdx = headers.indexOf("参加者氏名"), emailIdx = headers.indexOf("メール"), typeIdx = headers.indexOf("種別"), inviterIdx = headers.indexOf("招待者");
  var statusIdx = headers.indexOf("ステータス"); if (statusIdx === -1) statusIdx = headers.indexOf("出席ステータス");
  if (nameIdx === -1 || emailIdx === -1 || typeIdx === -1) throw new Error("「" + sheet.getName() + "」に必須列（参加者氏名・メール・種別）が見つかりません。");

  var tpls = getTemplates(), props = PropertiesService.getScriptProperties();
  // ビジターリストは、選んだ開催日のPDF（作ったときに控えたID）のURL。
  // 以前は「最後に作ったPDF」を入れていたため、翌週の名簿を先に作った・前の回のPDFを作り直したあとだと、
  // 別の開催日のビジターリストのリンクが送られてしまっていた。見つからないときは別の回で代わりにせず「【未生成】」にする
  var listUrl = visitorPdfUrlOf_(sheet.getName()), bookUrl = props.getProperty('MEMBER_BOOK_URL') || "";
  var visitorListUrl = listUrl || "【未生成】", memberBookUrl = bookUrl || "【未生成】";
  // 日付は選ばれたシートから求める（以前は最後に作った開催日を使っていたため、
  // 過去の回を選んでも最新の日付が入ってしまっていた）
  var dateFormatted = "";
  var m = sheet.getName().match(/^(\d{8}|\d{4})参加者$/);
  var d = m ? meetingDateFromKey_(m[1]) : null;
  if (!d) { var raw = props.getProperty('LATEST_MEETING_DATE') || ""; if (raw) d = new Date(raw); }
  if (d && !isNaN(d.getTime())) dateFormatted = d.getFullYear() + "年" + (d.getMonth() + 1) + "月" + d.getDate() + "日";
  
  var drafts = [], noEmail = [], sent = mailSentMap_(sheet.getName()), unsure = mailUnsureMap_(sheet.getName());
  for (var i = 1; i < data.length; i++) {
    var name = data[i][nameIdx], email = data[i][emailIdx], type = data[i][typeIdx];
    var inviter = inviterIdx !== -1 ? data[i][inviterIdx] : "";
    
    email = String(email == null ? "" : email).normalize('NFKC').trim();   // 全角の「＠」「．」も半角に
    if (email === "") { if (name) noEmail.push(String(name)); continue; }
    var tplSubj = "", tplBody = "";
    if (type === "Visitor") { tplSubj = tpls.visitorSubj; tplBody = tpls.visitorBody; }
    else if (type === "Guest") { tplSubj = tpls.guestSubj; tplBody = tpls.guestBody; }
    else if (type === "Substitute") { tplSubj = tpls.substituteSubj; tplBody = tpls.substituteBody; }
    else continue;
    
    // {{inviter}} と、念のための {{invitee}} 両方で置換対応
    var vals = { name: name, inviter: inviter, invitee: inviter, date: dateFormatted, visitorlist: visitorListUrl, memberbook: memberBookUrl };
    var subject = fillMailTemplate_(tplSubj, vals), body = fillMailTemplate_(tplBody, vals);
    // Spreadingでキャンセルになった方・すでに送った方・代理送信で送れたか分からなかった方は、はじめからチェックを外す（二重に送らないように）
    var status = statusIdx !== -1 ? String(data[i][statusIdx] == null ? "" : data[i][statusIdx]).trim() : "";
    var key = String(email).trim().toLowerCase(), cancelled = /キャンセル|cancel/i.test(status), sentAt = sent[key] || "";
    var unsureAt = sentAt ? "" : (unsure[key] || "");
    drafts.push({ name: name, email: email, type: type, subject: subject, body: body, send: !cancelled && !sentAt && !unsureAt,
                  cancelled: cancelled, status: status, sentAt: sentAt, unsureAt: unsureAt, sheet: sheet.getName() });
  }
  return { drafts: drafts, cc: tpls.cc, bcc: tpls.bcc, sheet: sheet.getName(), date: dateFormatted,
           visitorList: listUrl, memberBook: bookUrl, noEmail: noEmail };
}

// その参加者シート（開催日）のビジターリストPDFのURL。作ったときに控えたID（VISITOR_PDF_ID_＋シート名）から求める。
// 無い・ゴミ箱のときは空（別の開催日のPDFで代わりにしない）
function visitorPdfUrlOf_(sheetName) {
  return pdfUrlOfProp_('VISITOR_PDF_ID_' + sheetName, 'VISITOR_PDF_URL_' + sheetName);
}
// 割り振り表のPDF（ALLOC_PDF_ID_＋開催日＋「割り振り」）
function allocationPdfUrlOf_(key) {
  return pdfUrlOfProp_('ALLOC_PDF_ID_' + key + '割り振り', 'ALLOC_PDF_URL_' + key + '割り振り');
}
// ファイルを開けない（PDFを作った方以外で、そのファイルの権限が無い）ときは、作ったときに控えたその開催日のURLを使う
function pdfUrlOfProp_(idKey, urlKey) {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty(idKey);
  if (!id) return '';
  try {
    var f = DriveApp.getFileById(id);
    return f.isTrashed() ? '' : f.getUrl();
  } catch (e) {
    console.warn('[PDF] ' + idKey + ' が開けません: ' + (e && e.message ? e.message : e));
    return props.getProperty(urlKey) || '';
  }
}

// opt.direct … 代理送信を使わず、この方のGmailから送る（代理送信の Web App が動いていないときの画面の「自分のGmailから送る」）
function sendSingleEmail(e, cc, bcc, opt) {
  try {
    var options = { name: chapterLabel_() };
    if (cc && cc.trim() !== "") options.cc = cc.trim();
    if (bcc && bcc.trim() !== "") options.bcc = bcc.trim();
    var toEmail = e.email ? e.email.toString().normalize('NFKC').trim() : "";
    if (!toEmail || toEmail.indexOf('@') === -1) return { success: false, error: "無効なメールアドレス形式 (" + toEmail + ")" };

    var cfg = getActiveMailWebApp_(), direct = !!(opt && opt.direct);
    if (!cfg.url || direct) {
      GmailApp.sendEmail(toEmail, e.subject, e.body, options);
    } else {
      var payload = { token: cfg.token, to: toEmail, subject: e.subject, body: e.body, options: options };
      var call = callMailRelay_(cfg.url, payload), resData = call.json;
      if (!resData) {
        // doPost は動いた（メールは送られている）が、返事を受け取れなかった：送ったものとして印を付け、念のため確かめてもらう
        if (call.ran === true) {
          return { success: true, unconfirmed: true, sentAt: markMailSent_(e.sheet, toEmail), direct: false,
                   warning: '送れているはずですが、代理送信の Web App から「送れました」の返事を受け取れませんでした（Google側の一時的な不調）。'
                     + '念のため、代理送信の Web App の持ち主（管理者）のGmailの「送信済み」で確かめてください。' };
        }
        // 送られていないと言い切れる（ログインの画面・見つからない・doPost が無い・許可が無い）：
        // ほかの方にも同じく送れないので、画面はここで止めて「自分のGmailから送る」を出す（relayBroken）
        if (call.ran === false || relayNotSent_(call.code, call.text)) {
          return { success: false, relayBroken: true, me: mailSenderAddress_(), error: relayProblem_(call.code, call.text) };
        }
        // それ以外は、送れたか分からない：止めて、この方は「自分のGmailから送る」に入れない（2通届かないように）。
        // 開き直したときもチェックを外しておく（送れたか分からない、と出す）
        markMailUnsure_(e.sheet, toEmail);
        return { success: false, relayBroken: true, unsure: true, me: mailSenderAddress_(), error: relayUnsure_(call.code, call.text) };
      }
      if (!resData.success) {
        if (/アクセス権限がありません/.test(String(resData.error || ''))) return { success: false, relayBroken: true, me: mailSenderAddress_(), error: relayTokenProblem_() };
        throw new Error(resData.error);
      }
    }
    var at = markMailSent_(e.sheet, toEmail);
    return { success: true, sentAt: at, direct: direct || !cfg.url };
  } catch (error) { return { success: false, error: error.toString() }; }
}

// 案内メールを送った記録（開催日の参加者シートごと。{ メールアドレス（小文字）: 送った日時 }）。
// 画面を開き直したときに、送った方のチェックを外しておくため（二重に送らないように）
function mailSentMap_(sheetName) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('MAIL_SENT_' + sheetName) || '{}') || {}; }
  catch (e) { return {}; }
}
function markMailSent_(sheetName, email) {
  return markMailMap_('MAIL_SENT_', sheetName, email);
}
// 代理送信で、送れたかどうか分からなかった方の記録（同じ形）。開き直したときにチェックを外して知らせる（2通届かないように）
function mailUnsureMap_(sheetName) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('MAIL_UNSURE_' + sheetName) || '{}') || {}; }
  catch (e) { return {}; }
}
function markMailUnsure_(sheetName, email) {
  return markMailMap_('MAIL_UNSURE_', sheetName, email);
}
function markMailMap_(prefix, sheetName, email) {
  var at = new Date().toISOString();
  if (!sheetName) return at;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var props = PropertiesService.getScriptProperties(), m = {};
    try { m = JSON.parse(props.getProperty(prefix + sheetName) || '{}') || {}; } catch (pe) { m = {}; }
    m[String(email).trim().toLowerCase()] = at;
    props.setProperty(prefix + sheetName, JSON.stringify(m));
  } catch (err) {
    console.warn('[MAIL] 送った記録を残せませんでした: ' + (err && err.message ? err.message : err));
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
  return at;
}

function doPost(e) {
  try {
    var params = JSON.parse(e.postData.contents);
    var cfg = getActiveMailWebApp_();
    if (params.token !== cfg.token) throw new Error("アクセス権限がありません");
    // 設定の画面の「代理送信を確かめる」：送らずに、送る方（この Web App の持ち主）だけを返す
    // Gmail の許可があるかも確かめる（送らない。許可が無いと、ここで止まる）・この Web App の版
    if (params.ping) {
      var sender = '', gmail = true, gmailError = '';
      try { sender = Session.getEffectiveUser().getEmail() || ''; } catch (pe) {}
      try { GmailApp.getAliases(); } catch (ge) { gmail = false; gmailError = String(ge && ge.message ? ge.message : ge); }
      return ContentService.createTextOutput(JSON.stringify({ success: true, ping: true, sender: sender, gmail: gmail, gmailError: gmailError,
        version: typeof SYSTEM_VERSION_ === 'string' ? SYSTEM_VERSION_ : '' })).setMimeType(ContentService.MimeType.JSON);
    }
    GmailApp.sendEmail(params.to, params.subject, params.body, params.options);
    return ContentService.createTextOutput(JSON.stringify({success: true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({success: false, error: err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}

// === ビジターホスト・優先順位 ===
// 番号と氏名の組で覚え、読むときに、いまの名簿でその氏名の方の番号に直す（同じ番号のままならそのまま。名簿に居なくなった方は外す）。
// 以前は番号だけで覚えていたため、メンバーリスト(OCR)・Spreadingの取り込みで番号がずれると、
// 別の方（入ったばかりの新メンバーなど）がビジターホストになり、AIの割り振りでファシリテーターにされていた
function hostRosterMap_() {
  var byNo = {}, byName = {};
  getMembersList().forEach(function (m) {
    var no = String(m.no), k = normalizeSpace(m.name).replace(/\s/g, '');
    byNo[no] = k; (byName[k] = byName[k] || []).push(no);
  });
  return {
    nameOf: function (no) { return byNo[String(no)] || ''; },
    noOf: function (no, name) {
      if (!name) return byNo[String(no)] !== undefined ? String(no) : '';
      var c = byName[name] || [];
      return c.indexOf(String(no)) >= 0 ? String(no) : (c[0] || '');
    }
  };
}
function getVisitorHosts() {
  var props = PropertiesService.getScriptProperties(), named = props.getProperty('VISITOR_HOSTS_N');
  if (!named) {
    var hosts = props.getProperty('VISITOR_HOSTS'), list = hosts ? JSON.parse(hosts).map(String) : [];
    // 前の版で番号だけで保存したもの：いまの名簿の氏名を付けて控える（これから番号がずれても、同じ方のままになる）
    if (list.length) { try { saveVisitorHosts(list); } catch (e) { console.warn('[HOST] ' + (e && e.message ? e.message : e)); } }
    return list;
  }
  var m = hostRosterMap_(), out = [];
  JSON.parse(named).forEach(function (h) { var no = m.noOf(h.no, h.name); if (no && out.indexOf(no) < 0) out.push(no); });
  return out;
}
function saveVisitorHosts(hostIds) {
  var m = hostRosterMap_(), props = PropertiesService.getScriptProperties(), list = (hostIds || []).map(String);
  props.setProperty('VISITOR_HOSTS', JSON.stringify(list));
  props.setProperty('VISITOR_HOSTS_N', JSON.stringify(list.map(function (no) { return { no: no, name: m.nameOf(no) }; })));
  return "保存しました。";
}

function getMemberPriorities() {
  var props = PropertiesService.getScriptProperties(), named = props.getProperty('MEMBER_PRIORITIES_N');
  if (!named) {
    var data = props.getProperty('MEMBER_PRIORITIES'), obj = data ? JSON.parse(data) : {};
    if (Object.keys(obj).length) { try { saveMemberPriorities(obj); } catch (e) { console.warn('[HOST] ' + (e && e.message ? e.message : e)); } }
    return obj;
  }
  var m = hostRosterMap_(), out = {};
  JSON.parse(named).forEach(function (x) { var no = m.noOf(x.no, x.name); if (no) out[no] = x.p; });
  return out;
}

function saveMemberPriorities(priorities) {
  var m = hostRosterMap_(), props = PropertiesService.getScriptProperties(), list = [], obj = priorities || {};
  for (var no in obj) list.push({ no: String(no), name: m.nameOf(no), p: obj[no] });
  props.setProperty('MEMBER_PRIORITIES', JSON.stringify(obj));
  props.setProperty('MEMBER_PRIORITIES_N', JSON.stringify(list));
  return "保存しました。";
}

function getAllocationData(meetingDateVal) {
  var ss = getSS_(), dateObj = new Date(meetingDateVal), key = sheetKeyOf_(dateObj);
  var sheetName = key + "参加者", allocSheetName = key + "割り振り表", dataSheet = ss.getSheetByName(sheetName);
  // 移行前の4桁名しか無い場合はそちらを使う
  if (!dataSheet) {
    var old = Utilities.formatDate(dateObj, "Asia/Tokyo", "MMdd");
    if (ss.getSheetByName(old + "参加者")) { key = old; sheetName = old + "参加者"; allocSheetName = old + "割り振り表"; dataSheet = ss.getSheetByName(sheetName); }
  }
  if(!dataSheet) throw new Error("対象のデータシートがありません。");
  var data = dataSheet.getDataRange().getValues(), headerRowIdx = -1;
  for(var i=0; i<Math.min(10, data.length); i++){ if(data[i].indexOf("No.") !== -1) { headerRowIdx = i; break; } }
  if(headerRowIdx === -1) throw new Error("シート形式が不正です。");
  var headers = data[headerRowIdx], noIdx = headers.indexOf("No."), nameIdx = headers.indexOf("参加者氏名"), catIdx = headers.indexOf("カテゴリー"), invIdx = headers.indexOf("招待者");

  var membersList = getMembersList();

  var visitors = [], inviters = {};
  for(var i = headerRowIdx + 1; i < data.length; i++) {
    var row = data[i];
    if(!row[noIdx]) continue;
    var detailsObj = {};
    for(var j=0; j<headers.length; j++) detailsObj[headers[j]] = row[j];
    // 招待者名をメンバーリストと照合して正規化（異体字対応: 邊/邉 等）
    var rawInviter = resolveInviterName_(row[invIdx], membersList);
    visitors.push({ no: String(row[noIdx]), name: row[nameIdx], cat: row[catIdx], inviter: rawInviter, details: detailsObj });
    if(rawInviter) inviters[normalizeSpace(rawInviter)] = true;
  }

  var pool = [];
  for(var i = 0; i < membersList.length; i++) {
     if(!inviters[normalizeSpace(membersList[i].name)]) pool.push(membersList[i]);
  }
  // メンバー以外の方（アンバサダー・ディレクター・スーパーサポーター・画面で足した方）も、待機リストに入れる（手で割り振る。AIは使わない）。
  // 番号は「X1」から。割り振り表に書いてある、名簿に居ない方も、読み直したときにここへ入る（画面で足した方が消えないように）
  var rosterNames = {};
  membersList.forEach(function (m) { rosterNames[normalizeSpace(m.name)] = true; });
  var extraNo = 0;
  var addExtra = function (name, kind, o) {
    var nm = String(name == null ? '' : name).trim(), k = normalizeSpace(nm);
    if (!k || rosterNames[k]) return null;
    var had = pool.filter(function (x) { return x.extra && normalizeSpace(x.name) === k; })[0];
    if (had) return had;
    // manual … 画面で足した方（割り振り表から読み戻した方）。どこにも入っていなければ、画面の × で一覧から外せる
    var p = { no: 'X' + (++extraNo), name: nm, extra: true, kind: kind || 'ゲスト', manual: !kind, title: (o && o.title) || '', company: (o && o.company) || '' };
    pool.push(p);
    return p;
  };
  allocationExtraPeople_().forEach(function (x) { addExtra(x.name, x.kind, x); });
  // 割り振り表のお名前 → 待機リストの方（名簿の方。名簿に居ない方は、メンバー以外の方として足す。招待者など名簿の方は足さない）
  var personOf = function (name) {
    var k = normalizeSpace(name);
    return pool.filter(function (x) { return normalizeSpace(x.name) === k; })[0] || addExtra(name, '');
  };

  var facilAlloc = {}, orienAlloc = {}, roomAlloc = {}, connectReq = {}, mergedWith = {}, stars = {}, starNone = {}, starsFromCsv = {};
  var allocSheet = ss.getSheetByName(allocSheetName);
  
  if(allocSheet) {
     var aData = allocSheet.getDataRange().getValues(), aHeaderIdx = -1;
     for(var i=0; i<Math.min(10, aData.length); i++){ if(aData[i].indexOf("No.") !== -1) { aHeaderIdx = i; break; } }
     if(aHeaderIdx !== -1) {
         var aHeaders = aData[aHeaderIdx];
         var nameColIdx = aHeaders.indexOf("お名前") !== -1 ? aHeaders.indexOf("お名前") : 1;
         var facilIdx = aHeaders.indexOf("ファシリテーター"), roomIdx = aHeaders.indexOf("ルームメンバー"), orienIdx = aHeaders.indexOf("オリエンテーション"), connIdx = aHeaders.indexOf("つなげたいメンバー");
         var starIdx = aHeaders.indexOf(ALLOC_STAR_HEAD_);   // 入会確度の列が無い（前の版で作った）割り振り表は -1
         var bare = function (s) { return String(s == null ? '' : s).replace(/[\s\u3000\u00A0]+/g, ''); };

         // 割り振り表の行 → 参加者シートのビジター。行ごとに先に決めてから読む（あとの行が、もう決まった方の割り振りを空にしないように）。
         //   1. 番号と名前がそろう方（同じ名前の方が2人いても取り違えない）
         //   2. 名前が同じ方（CSVを取り込み直して番号がずれた方）
         //   3. 空白を除いた名前が同じ方（1人だけのとき。取り込み直して空白の位置が変わった方）
         // どの段でも、ほかの行にもう決まった方は選ばない
         var aRows = [];
         for(var i = aHeaderIdx + 1; i < aData.length; i++) {
             if(!aData[i][0] || String(aData[i][0]).indexOf("※")===0) break;
             aRows.push(aData[i]);
         }
         var rowVisitor = [], taken = [];
         [function (row, v) { return String(v.no) === String(row[0]).trim() && normalizeSpace(v.name) === normalizeSpace(row[nameColIdx]); },
          function (row, v) { return normalizeSpace(v.name) === normalizeSpace(row[nameColIdx]); },
          function (row, v) { return bare(row[nameColIdx]) !== '' && bare(v.name) === bare(row[nameColIdx]); }].forEach(function (same, step) {
             aRows.forEach(function (row, k) {
                 if (rowVisitor[k]) return;
                 var hit = [];
                 visitors.forEach(function (v, vi) { if (!taken[vi] && same(row, v)) hit.push(vi); });
                 if (hit.length && (step < 2 || hit.length === 1)) { rowVisitor[k] = visitors[hit[0]]; taken[hit[0]] = true; }
             });
         });
         // 【合同】の合同先：その方の行が決まった方。無ければ名前が同じ方・空白を除いた名前が同じ方（1人だけのとき）
         var visitorOfRowName = {};
         aRows.forEach(function (row, k) { if (rowVisitor[k]) visitorOfRowName[normalizeSpace(row[nameColIdx])] = rowVisitor[k]; });
         var mergeTarget = function (name) {
             if (visitorOfRowName[name]) return visitorOfRowName[name];
             var same = visitors.filter(function (v) { return normalizeSpace(v.name) === name; });
             if (same.length) return same[0];
             var sameBare = bare(name) ? visitors.filter(function (v) { return bare(v.name) === bare(name); }) : [];
             return sameBare.length === 1 ? sameBare[0] : null;
         };

         for(var k = 0; k < aRows.length; k++) {
             var row = aRows[k], matchedVisitor = rowVisitor[k];
             if (!matchedVisitor) continue; 
             
             var vNo = String(matchedVisitor.no);
             connectReq[vNo] = connIdx !== -1 ? row[connIdx] : "";
             if (starIdx !== -1 && allocStarsOf_(row[starIdx])) stars[vNo] = allocStarsOf_(row[starIdx]);
             else if (starIdx !== -1 && allocStarsNone_(row[starIdx])) starNone[vNo] = true;
             var fName = facilIdx !== -1 ? row[facilIdx] : ""; 
             
             if (fName && String(fName).indexOf("【合同】") === 0) {
                 var targetV = mergeTarget(normalizeSpace(String(fName).replace("【合同】", "").replace("と同室", "")));
                 if(targetV && String(targetV.no) !== vNo) mergedWith[vNo] = String(targetV.no);
             } else if(fName) { 
                 var fm = personOf(fName); 
                 if(fm) facilAlloc[vNo] = String(fm.no); 
             }
             
             roomAlloc[vNo] = [];
             if (!mergedWith[vNo]) {
                 var rNamesStr = roomIdx !== -1 ? (row[roomIdx] ? row[roomIdx].toString() : "") : "";
                 if(rNamesStr) {
                     var rNames = rNamesStr.split("\n");
                     for(var j=0; j<rNames.length; j++) { 
                       var rmName = normalizeSpace(rNames[j]);
                       if(!rmName || rmName === "（同上）") continue;
                       var rm = personOf(rNames[j]); 
                       if(rm) roomAlloc[vNo].push(String(rm.no)); 
                     }
                 }
             }
             
             // ファシリがルームメンバーに重複していたら除去
             if (facilAlloc[vNo] && roomAlloc[vNo]) {
                 roomAlloc[vNo] = roomAlloc[vNo].filter(function(id) { return String(id) !== String(facilAlloc[vNo]); });
             }

             orienAlloc[vNo] = [];
             var oNamesStr = orienIdx !== -1 ? (row[orienIdx] ? row[orienIdx].toString() : "") : "";
             if(oNamesStr) {
                 var oNames = oNamesStr.split("\n");
                 for(var j=0; j<oNames.length; j++) {
                   var omName = normalizeSpace(oNames[j]);
                   if(!omName) continue;
                   var om = personOf(oNames[j]);
                   if(om) orienAlloc[vNo].push(String(om.no));
                 }
             }
         }
     }
  }
  // 入会確度をまだ決めていない方（割り振り表に☆が無い・「－」でもない）は、CSVの確度が 1〜3 なら、その数の☆にしておく。
  // 同じ番号の方が2人以上いて（「代理??」など）CSVの確度が違う（片方だけ・別の値）ときは付けない（☆は番号ごとなので、2人とも同じになる）
  var csvStarOfNo = {};
  visitors.forEach(function (v) {
    var no = String(v.no), n = allocStarsOfCsv_(visitorDetail_(v.details, 'kakudo'));
    csvStarOfNo[no] = (no in csvStarOfNo && csvStarOfNo[no] !== n) ? -1 : n;
  });
  Object.keys(csvStarOfNo).forEach(function (no) {
    var n = csvStarOfNo[no];
    if (n > 0 && !stars[no] && !starNone[no]) { stars[no] = n; starsFromCsv[no] = true; }
  });
  return { visitors: visitors, pool: pool, facilAlloc: facilAlloc, orienAlloc: orienAlloc, roomAlloc: roomAlloc, connectReq: connectReq, hosts: getVisitorHosts(), mergedWith: mergedWith, priorities: getMemberPriorities(), stars: stars, starsFromCsv: starsFromCsv };
}

// 割り振り表で手で割り振れる、メンバー以外の方：前半テンプレートのアンバサダー・ディレクター（ウィークリープレゼンのページ）と、
// 登録したスーパーサポーター（他チャプターの方）。[{ name, kind, title, company }]。読めなければ、ある分だけ
function allocationExtraPeople_() {
  var out = [];
  try {
    var g = typeof getWeeklyGuests === 'function' ? getWeeklyGuests() : null;
    ((g && g.ok && g.guests) || []).forEach(function (x) {
      var role = String(x.role || ''), kind = /ディレクター/.test(role) ? 'ディレクター' : /アンバサダー/.test(role) ? 'アンバサダー' : 'アンバサダー・ディレクター';
      out.push({ name: x.name, kind: kind, title: role, company: x.company || '' });
    });
  } catch (e) { console.warn('[ALLOC] アンバサダー・ディレクターを読めませんでした: ' + (e && e.message ? e.message : e)); }
  try {
    (typeof superSupporters_ === 'function' ? superSupporters_() : []).forEach(function (x) {
      out.push({ name: x.name, kind: 'スーパーサポーター', title: [x.category || '', x.chapter || ''].filter(Boolean).join('・'), company: x.company || '' });
    });
  } catch (e) { console.warn('[ALLOC] スーパーサポーターを読めませんでした: ' + (e && e.message ? e.message : e)); }
  return out;
}

// 割り振り表のシートの列の数（No.・お名前・カテゴリー・入会確度・招待者・つなげたいメンバー・ファシリテーター・ルームメンバー・オリエンテーション）
var ALLOC_SHEET_COLS_ = 9;
// stars … 入会確度（{ ビジターの番号: 1〜3 }。画面で決めたもの）。前の版の呼び方（stars なし）でも作れる
function saveAllocationSheet(meetingDateVal, displayVal, visitors, pool, facilAlloc, orienAlloc, roomAlloc, connectReq, mergedWith, stars) {
  var ss = getSS_(), dateObj = new Date(meetingDateVal), mmdd = sheetKeyOf_(dateObj);
  var COLS = ALLOC_SHEET_COLS_, pad = function (row) { while (row.length < COLS) row.push(""); return row; };
  connectReq = connectReq || {}; mergedWith = mergedWith || {};
  var starsGiven = stars != null; stars = stars || {};   // stars なし（前の版の画面）のときは、「－」を書かない
  showDateSheets_(ss, mmdd);   // アーカイブ（非表示）した開催日を作り直すときは、表示に戻す（隠れたままだとPDFが真っ白になる）
  var sheetName = mmdd + "割り振り表", sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName); else sheet.clear();
  
  var visCount = 0, guestCount = 0, subCount = 0;
  visitors.forEach(function(v) {
    if (v.no.indexOf("V") === 0) visCount++;
    else if (v.no.indexOf("G") === 0) guestCount++;
    else subCount++; 
  });
  
  var activeRooms = new Set();
  visitors.forEach(function(v){
    if(!mergedWith[v.no]) {
      if(facilAlloc[v.no] || (roomAlloc[v.no] && roomAlloc[v.no].length > 0)) activeRooms.add(v.no);
    }
  });
  var roomCount = activeRooms.size;
  
  var totalMembersInRooms = 0;
  activeRooms.forEach(function(vNo){
    if (facilAlloc[vNo]) totalMembersInRooms++;
    if (roomAlloc[vNo]) totalMembersInRooms += roomAlloc[vNo].length;
  });
  
  var totalPeopleInRooms = totalMembersInRooms;
  visitors.forEach(function(v){
     totalPeopleInRooms += 1; 
     if(v.inviter) totalPeopleInRooms += 1;
  });
  
  var avgMembers = roomCount > 0 ? (totalPeopleInRooms / roomCount).toFixed(1) : "0.0";

  var outputData = [
    pad([chapterLabel_() + " " + displayVal + " 定例会 ビジター・見学者・代理様 割り振り表"]),
    pad(["【ダッシュボード】 ビジター: " + visCount + "名 / ゲスト: " + guestCount + "名 / 代理: " + subCount + "名 / ルーム数: " + roomCount + " / 1ルーム平均総人数: " + avgMembers + "名"]),
    pad([]),
    ["No.", "お名前", "カテゴリー", ALLOC_STAR_HEAD_, "招待者", "つなげたいメンバー", "ファシリテーター", "ルームメンバー", "オリエンテーション"]
  ];
  
  var borRows = [];   // ブレイクアウトルーム表(BOR)の元データ
  for (var i = 0; i < visitors.length; i++) {
    var v = visitors[i], fName = "", rNames = [], oNames = [];
    
    if (mergedWith[v.no]) {
       var targetV = visitors.filter(function(x){ return x.no === mergedWith[v.no]; })[0];
       var targetName = targetV ? targetV.name : mergedWith[v.no];
       fName = "【合同】" + targetName + " と同室";
       rNames = ["（同上）"];
    } else {
       if(facilAlloc[v.no]) { var fm = pool.filter(function(m){ return String(m.no) === String(facilAlloc[v.no]); })[0]; if(fm) fName = fm.name; }
       if(roomAlloc[v.no]) { for(var j=0; j<roomAlloc[v.no].length; j++) { var rm = pool.filter(function(m){ return String(m.no) === String(roomAlloc[v.no][j]); })[0]; if(rm) rNames.push(rm.name); } }
    }
    
    if(orienAlloc[v.no]) { for(var j=0; j<orienAlloc[v.no].length; j++) { var om = pool.filter(function(m){ return String(m.no) === String(orienAlloc[v.no][j]); })[0]; if(om) oNames.push(om.name); } }
    
    // BOR表はルーム単位。割り振り表と同じ割り当てを、ルーム名を軸に並べ直して使う
    borRows.push({ room: v.no + v.name + "(" + v.cat + ")様ルーム",
                   inviter: v.inviter || "", facil: fName,
                   members: rNames.join("\n"), orien: oNames.join("\n") });
    // CSVに確度（1〜3）がある方を「－」にしたときは「－」と書く（読み込み直しても、CSVの☆に戻さない）
    var starCell = allocStarsText_(stars[v.no]) || (starsGiven && allocStarsOfCsv_(visitorDetail_(v.details, 'kakudo')) ? ALLOC_STAR_NONE_ : "");
    outputData.push([ v.no, v.name, v.cat, starCell, v.inviter, connectReq[v.no] || "", fName, rNames.join("\n"), oNames.join("\n") ]);
  }
  var lastDataRow = outputData.length;
  
  outputData.push(pad([]));
  
  var noteText = getAllocationNote();
  var noteLines = noteText.split('\n');
  for (var n = 0; n < noteLines.length; n++) {
     outputData.push(pad([noteLines[n]]));
  }

  outputData.push(pad([]));
  
  var fullMembersList = getMembersList();
  var allMemberRoles = [];
  fullMembersList.forEach(function(m) {
    var roles = [];
    var mNoStr = String(m.no);
    visitors.forEach(function(v) {
      if (v.inviter === m.name) roles.push(v.name + " 様 (招待者)");
      
      var primaryNo = mergedWith[v.no] ? mergedWith[v.no] : v.no;
      if (String(facilAlloc[primaryNo]) === mNoStr) roles.push(v.name + " 様 (ファシリ)");
      if (roomAlloc[primaryNo] && roomAlloc[primaryNo].map(String).indexOf(mNoStr) !== -1) roles.push(v.name + " 様 (ルーム)");
      if (orienAlloc[v.no] && orienAlloc[v.no].map(String).indexOf(mNoStr) !== -1) roles.push(v.name + " 様 (オリエン)");
    });
    if (roles.length > 0) {
      allMemberRoles.push(pad([m.no, m.name, roles.join("\n")]));
    }
  });

  // メンバー以外の方（アンバサダー・スーパーサポーターなど）で割り振った方も、担当表に入れる（番号の欄は種類）
  (pool || []).forEach(function (m) {
    if (!m || !m.extra) return;
    var roles = [], mNoStr = String(m.no);
    visitors.forEach(function (v) {
      var primaryNo = mergedWith[v.no] ? mergedWith[v.no] : v.no;
      if (String(facilAlloc[primaryNo]) === mNoStr) roles.push(v.name + " 様 (ファシリ)");
      if (roomAlloc[primaryNo] && roomAlloc[primaryNo].map(String).indexOf(mNoStr) !== -1) roles.push(v.name + " 様 (ルーム)");
      if (orienAlloc[v.no] && orienAlloc[v.no].map(String).indexOf(mNoStr) !== -1) roles.push(v.name + " 様 (オリエン)");
    });
    if (roles.length > 0) allMemberRoles.push(pad([m.kind || 'ゲスト', m.name, roles.join("\n")]));
  });

  outputData.push(pad(["【メンバー別 ルーム・オリエン担当表】"]));
  outputData.push(pad(["No.", "メンバー名", "担当ビジター・役割"]));
  var reverseTableStart = outputData.length;
  allMemberRoles.forEach(function(row) { outputData.push(row); });

  sheet.getRange(1, 1, outputData.length, COLS).setValues(outputData);
  sheet.getRange("A1").setFontSize(14).setFontWeight("bold");
  sheet.getRange(2, 1, 1, COLS).mergeAcross().setFontSize(11).setFontColor("#333").setFontWeight("bold");
  
  // 列：A No.・B お名前・C カテゴリー・D 入会確度・E 招待者・F つなげたいメンバー・G ファシリテーター・H ルームメンバー・I オリエンテーション
  sheet.getRange(4, 1, lastDataRow - 3, COLS).setWrap(true).setVerticalAlignment("middle").setBorder(true, true, true, true, true, true);
  sheet.getRange("A4:F4").setBackground("#f3f3f3").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("D4").setFontSize(9);   // 「入会確度」を1行に（細い列）
  sheet.getRange("G4").setBackground("#fff2cc").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("H4").setBackground("#e6f2ff").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("I4").setBackground("#d9ead3").setFontWeight("bold").setHorizontalAlignment("center");
  
  if(lastDataRow > 4) {
    sheet.getRange(5, 1, lastDataRow - 4, 1).setHorizontalAlignment("center"); 
    sheet.getRange(5, 2, lastDataRow - 4, 2).setHorizontalAlignment("left"); 
    sheet.getRange(5, 4, lastDataRow - 4, 1).setHorizontalAlignment("center").setFontColor("#d35400"); 
    sheet.getRange(5, 5, lastDataRow - 4, 2).setHorizontalAlignment("left"); 
    sheet.getRange(5, 7, lastDataRow - 4, 3).setHorizontalAlignment("center"); 
  }
  
  var noteStartRow = lastDataRow + 2;
  if (noteLines.length > 0) {
    for (var n = 0; n < noteLines.length; n++) {
      // A〜I列を結合したうえで折り返す。結合しないと長い行が用紙の右端で切れてしまう
      var row = sheet.getRange(noteStartRow + n, 1, 1, COLS);
      row.mergeAcross();
      var cell = sheet.getRange(noteStartRow + n, 1);
      cell.setWrap(true).setVerticalAlignment("top").setFontSize(11);
      // 以前は「※」で始まる行だけ太字＋オレンジで、改行すると2行目から
      // 見た目が変わってしまっていた。全行を同じ書式（太字＋オレンジ）にそろえる。
      cell.setFontColor("#d35400").setFontWeight("bold");
      // 結合したセルは折り返しても行の高さが自動で広がらないため、
      // 折り返し後の行数から高さを見積もって明示する（下の行が切れるのを防ぐ）。
      sheet.setRowHeight(noteStartRow + n, estimateRowHeight_(noteLines[n], 42, 19));
    }
  }
  
  if (allMemberRoles.length > 0) {
    sheet.getRange(reverseTableStart, 1, 1, COLS).setBackground("#f3f3f3").setFontWeight("bold");
    sheet.getRange(reverseTableStart + 1, 1, allMemberRoles.length, COLS).setBorder(true, true, true, true, true, true).setWrap(true).setVerticalAlignment("middle");
    for (var i = 0; i <= allMemberRoles.length; i++) {
       sheet.getRange(reverseTableStart + i, 3, 1, COLS - 2).mergeAcross();
    }
    // C〜I列を結合しているため自動調整が効かない。役割の行数から高さを明示する。
    for (var i = 0; i < allMemberRoles.length; i++) {
       sheet.setRowHeight(reverseTableStart + 1 + i, estimateRowHeight_(allMemberRoles[i][2], 40, 17));
    }
  }

  // 列幅(px)。A4縦・余白0.25インチの印字幅(約197mm=746px)に収まるようにしてある（合わせて740px）。
  // 幅が収まっていれば文字を縮小せずに出力できる（収まらないと全体が縮小されて読みにくくなる）。
  // 入会確度（D）は ☆☆☆ と見出しが1行に入る幅。A・B は前と同じ（C〜I の結合の幅も前と同じ 615px。上の行の高さの見積もりがそのまま使える）
  var widths = [36, 89, 92, 60, 76, 92, 95, 100, 100];
  for(var w=0; w<widths.length; w++) sheet.setColumnWidth(w+1, widths[w]);
  var borSheets = saveBreakoutRoomSheets_(ss, mmdd, borRows);   // PDFを作れなかったときも、ルームの表は最新にしておく
  SpreadsheetApp.flush();
  
  var allocPdfIdKey = 'ALLOC_PDF_ID_' + mmdd + '割り振り', pdfInfo = {};
  var pdfUrl = exportAllocationSheetToPdf(sheet, displayVal + " 割り振り表.pdf", allocPdfIdKey, pdfInfo);
  PropertiesService.getScriptProperties().setProperty('ALLOC_PDF_URL_' + mmdd + '割り振り', pdfUrl);
  PropertiesService.getScriptProperties().setProperty('LATEST_ALLOCATION_URL', pdfUrl); 
  autoArchiveOtherDates_(mmdd);
  return "<h3>作成完了しました🎉</h3><p>割り振り表と、ブレイクアウトルームの表（" + borSheets.join("／") + "）を作成しました。</p>" + pdfRecreatedNote_(pdfInfo) + "<br><a href='" + pdfUrl + "' target='_blank' style='background:#0055ff; color:#fff; padding:10px 20px; text-decoration:none; border-radius:5px; font-weight:bold;'>📄 作成されたPDFを開く</a>";
}

// === ブレイクアウトルーム(BOR)の表 ===
// 定例会ごとに「MMDDオリエン」「MMDDオープンネット」の2枚を作る。
// 列の位置は現行の運用ファイルに合わせてある（A列は空けて、B列がルーム名）。
// 貼り付け先の列位置が変わると困るため、空のA列もそのまま残している。
function saveBreakoutRoomSheets_(ss, mmdd, borRows) {
  var orien = writeBorSheet_(ss, mmdd + "オリエン",
    ["", "ルーム", "オリエンテーション"],
    borRows.map(function (r) { return ["", r.room, r.orien]; }),
    [24, 492, 157]);
  var openNet = writeBorSheet_(ss, mmdd + "オープンネット",
    ["", "ルーム", "招待者", "ファシリテーター", "ルームメンバー"],
    borRows.map(function (r) { return ["", r.room, r.inviter, r.facil, r.members]; }),
    [24, 492, 135, 140, 125]);
  return [orien, openNet];
}

function writeBorSheet_(ss, sheetName, header, rows, widths) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName); else sheet.clear();
  var cols = header.length;
  var data = [header].concat(rows);
  sheet.getRange(1, 1, data.length, cols).setValues(data);
  sheet.getRange(1, 1, 1, cols).setFontWeight("bold").setBackground("#f3f3f3");
  sheet.setFrozenRows(1);
  if (rows.length) {
    // 結合していないセルなので、折り返せば行の高さは自動で広がる
    sheet.getRange(2, 1, rows.length, cols)
         .setWrap(true).setVerticalAlignment("middle")
         .setBorder(true, true, true, true, true, true);
  }
  for (var w = 0; w < widths.length; w++) sheet.setColumnWidth(w + 1, widths[w]);
  return sheetName;
}

// 折り返しを考慮した行の高さ(px)の見積もり。
// 結合セルは折り返しても高さが自動調整されないため、明示指定して文字切れを防ぐ。
// charsPerLine=全角換算で1行に入る文字数、lineHeight=1行あたりの高さ(px)。
// 実際の収容文字数より少なめに見積もり、高さに余裕を持たせている。
function estimateRowHeight_(text, charsPerLine, lineHeight) {
  var lines = String(text == null ? "" : text).split("\n");
  var totalLines = 0;
  for (var i = 0; i < lines.length; i++) {
    var width = 0;
    for (var j = 0; j < lines[i].length; j++) {
      // 半角(ASCII)は0.5文字分、全角(日本語など)は1文字分として数える
      width += lines[i].charCodeAt(j) < 128 ? 0.5 : 1;
    }
    totalLines += Math.max(1, Math.ceil(width / charsPerLine));
  }
  return Math.max(21, totalLines * lineHeight + 6);
}

function exportAllocationSheetToPdf(sheet, fileName, fileIdPropKey, out) {
  var ss = getSS_(), spreadsheetId = ss.getId(), sheetId = sheet.getSheetId(), lastRow = sheet.getLastRow();
  // A4縦。fitw=true（幅を1ページに合わせる）は必須。
  // これを外すと、幅が印字領域をわずかでも超えたときに表が左右に分断され、
  // 「A〜H列のページ」と「I列だけのページ」に分かれてしまう。書き出す列は A〜I（ALLOC_SHEET_COLS_）
  // 縮小率を小さく保つため、余白を詰めて印字幅を広げ、列幅の合計も抑えてある。
  // 縦に入りきらない分は2ページ目以降へ流す（1ページに詰め込む指定はしない）。
  var url = "https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?exportFormat=pdf&format=pdf&size=A4&portrait=true&fitw=true"
          + "&top_margin=0.30&bottom_margin=0.30&left_margin=0.25&right_margin=0.25"
          + "&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&gid=" + sheetId
          + "&r1=0&c1=0&r2=" + lastRow + "&c2=" + ALLOC_SHEET_COLS_;
  var blob = fetchSheetPdf_(sheet, url, fileName), props = PropertiesService.getScriptProperties();
  var existingId = fileIdPropKey ? props.getProperty(fileIdPropKey) : null;
  if (existingId && replacePdfFile_(existingId, blob, fileName)) return DriveApp.getFileById(existingId).getUrl();
  if (existingId && out) out.recreated = true;   // 前のPDFを差し替えられず、新しいURLになった
  var pdfFile = createSharedPdf_(spreadsheetId, blob);
  if (fileIdPropKey) props.setProperty(fileIdPropKey, pdfFile.getId());
  return pdfFile.getUrl();
}

// AI自動割り振りに渡す待機メンバーのプロフィール。メンバー名簿（メンバーブックと同じ中身）から作る。
// 空の項目は入れない（送る量を減らす）。ふりがな・メモ・日付・写真は送らない。名簿に居ない方は番号と氏名だけ
function allocationMemberProfiles_(pool) {
  var master = [], labels = {}, byBoth = {}, byName = {}, byNo = {};
  try { master = getMemberMaster({ membersOnly: true }).members || []; } catch (e) { master = []; }
  try { (getCategoryMaster() || []).forEach(function (c) { labels[c.key] = c.label || c.key; }); } catch (e) {}
  master.forEach(function (m) {
    if (m.no && m.name) byBoth[String(m.no).trim() + '|' + normName_(m.name)] = m;
    if (m.name) byName[normName_(m.name)] = m;
    if (m.no) byNo[String(m.no).trim()] = m;
  });
  return (pool || []).map(function (p) {
    var out = { no: String(p.no), name: p.name };
    // 番号と氏名の組で探す（同じ氏名の方が2人いても取り違えない）。無ければ氏名、それも無ければ番号
    var m = byBoth[String(p.no).trim() + '|' + normName_(p.name)] || byName[normName_(p.name)] || byNo[String(p.no).trim()] || null;
    if (!m) return out;
    var put = function (k, v) { v = String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); if (v) out[k] = v; };
    put('業種区分', labels[m.cat] || m.cat);
    put('カテゴリー', m.title);
    put('会社名', m.company);
    put('会社での役職', m.position);
    put('BNIの役職', m.role);
    put('一言', m.comment);
    put('紹介してほしい人', m.refer);
    put('協業したい人', m.collab);
    return out;
  });
}

function callGeminiAutoAllocation(currentState, maxRoomSize) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('GEMINI_API_KEY');
  var modelName = props.getProperty('GEMINI_MODEL_NAME') || "gemini-2.5-flash"; 
  
  if (!apiKey) throw new Error("Gemini APIキーが設定されていません。");

  var usedInRooms = new Set();
  for (var vNo in currentState.facilAlloc) { 
    if (currentState.facilAlloc[vNo]) usedInRooms.add(String(currentState.facilAlloc[vNo])); 
  }

  var memberPriorities = getMemberPriorities();
  // 待機リストに居ない方（今週の招待者・代理を出して欠席の方・名簿に居ない方）は、ファシリ・オリエンにしない
  // メンバー以外の方（アンバサダー・スーパーサポーターなど。番号が X…）は AI に割り振らせない（手で入れたところはそのまま残す）
  var poolNos = {}, extraNos = {};
  (currentState.pool || []).forEach(function (m) { if (m && m.extra) extraNos[String(m.no)] = true; else poolNos[String(m.no)] = true; });
  var availableHosts = currentState.hosts.map(String).filter(function(h) { return poolNos[h] && !usedInRooms.has(h); });
  availableHosts.sort(function(a, b) {
    var pA = memberPriorities[a] !== undefined ? memberPriorities[a] : Infinity;
    var pB = memberPriorities[b] !== undefined ? memberPriorities[b] : Infinity;
    return pA - pB;
  });

  // ビジターホストを付ける順番：画面で決めた入会確度（☆）の高い方から（合同のルームは、いちばん高い方の☆）。
  // ☆が同じなら、参加者シートの「入会見込み」（CSVにあるとき）、次にビジター・ゲスト・代理の順
  var stars = currentState.stars || {};
  if (!currentState.mergedWith) currentState.mergedWith = {};
  if (!currentState.connectReq) currentState.connectReq = {};
  var roomStars = function (v) {
    var n = allocStarsOf_(stars[v.no]);
    currentState.visitors.forEach(function (c) { if (currentState.mergedWith[c.no] === v.no) n = Math.max(n, allocStarsOf_(stars[c.no])); });
    return n;
  };
  var sortedVisitors = currentState.visitors.filter(function(v) { return !currentState.mergedWith[v.no]; }).sort(function(a, b) {
    var sA = roomStars(a), sB = roomStars(b);
    if (sA !== sB) return sB - sA;
    var kA = parseInt(String(visitorDetail_(a.details, 'kakudo') || "0").replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(s) { return String.fromCharCode(s.charCodeAt(0) - 0xFEE0); })) || 0;
    var kB = parseInt(String(visitorDetail_(b.details, 'kakudo') || "0").replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(s) { return String.fromCharCode(s.charCodeAt(0) - 0xFEE0); })) || 0;
    if (kA !== kB) return kB - kA; 
    
    var typePriority = { "Visitor": 3, "Guest": 2, "Substitute": 1 };
    var tA = typePriority[(a.details || {})['種別']] || 0;
    var tB = typePriority[(b.details || {})['種別']] || 0;
    return tB - tA; 
  });

  sortedVisitors.forEach(function(v) {
    if (!currentState.facilAlloc[v.no] && availableHosts.length > 0) {
      var h = availableHosts.shift();
      currentState.facilAlloc[v.no] = h;
      usedInRooms.add(h);
    }
    if (currentState.facilAlloc[v.no]) {
      currentState.orienAlloc[v.no] = [currentState.facilAlloc[v.no]];
    }
  });

  var keepExtras = {};
  Object.keys(currentState.roomAlloc || {}).forEach(function (vNo) {
    var xs = (currentState.roomAlloc[vNo] || []).map(String).filter(function (id) { return extraNos[id]; });
    if (xs.length) keepExtras[vNo] = xs;
  });
  currentState.roomAlloc = {};
  Object.keys(keepExtras).forEach(function (vNo) { currentState.roomAlloc[vNo] = keepExtras[vNo].slice(); });

  // 待機メンバーの情報は、メンバー名簿（メンバーブックと同じ中身）から文字のまま渡す。
  // 以前はメンバーブックのPDFをGeminiに読ませていたが、名簿の文字なら読み違いが無く、いつも最新で、送る量も小さい。
  // 名簿に一言・紹介・協業がまったく入っていない（メンバーブックの内容を名簿で持っていない）ときだけ、これまでどおりPDFも渡す
  var profiles = allocationMemberProfiles_((currentState.pool || []).filter(function (m) { return !(m && m.extra); }));
  var docParts = [], usedPdf = false;
  if (!profiles.some(function (x) { return x['一言'] || x['紹介してほしい人'] || x['協業したい人']; })) {
    var memberBookId = memberBookTargetId_();
    if (memberBookId) {
      try {
        var mbBlob = DriveApp.getFileById(memberBookId).getBlob();
        docParts.push({ "inlineData": { "mimeType": "application/pdf", "data": Utilities.base64Encode(mbBlob.getBytes()) } });
        usedPdf = true;
      } catch(e) {}
    }
  }
  var aiDocs = getAiDocuments(), usedDocs = 0;
  for (var d = 0; d < aiDocs.length; d++) {
    try {
      var docBlob = DriveApp.getFileById(aiDocs[d].id).getBlob();
      var mime = docBlob.getContentType() || "application/pdf";
      docParts.push({ "inlineData": { "mimeType": mime, "data": Utilities.base64Encode(docBlob.getBytes()) } });
      usedDocs++;
    } catch(e) {}
  }
  var sources = ['待機メンバーのプロフィール（メンバー名簿の内容）'];
  if (usedPdf) sources.push('添付されたメンバーブックPDF');
  if (usedDocs) sources.push('添付された参考資料');

  var maskedVisitors = currentState.visitors.map(function(v) {
    return {
      no: String(v.no), name: v.name, category: v.cat, inviter: v.inviter,
      // 合同のルームは、合同先のビジターに、いちばん高い☆でまとめて渡す（ビジターホストの順番と同じ数え方）
      "入会確度": currentState.mergedWith[v.no] ? allocStarsOf_(stars[v.no]) : roomStars(v),
      connectReq: currentState.connectReq[v.no] || "",
      memos: (visitorDetail_(v.details, 'memoMember') + " " + visitorDetail_(v.details, 'memoList')).trim(),
      mergedWith: currentState.mergedWith[v.no] || ""
    };
  });

  var promptText = "あなたはプロのビジネス交流会コーディネーターです。\n" +
    "以下のビジター情報と、" + sources.join("・") + "を総合的に参考にして、最適な「ルームメンバー」を決定してください。\n\n" +
    "【つながりの考え方】ビジターのカテゴリー・メモと、メンバーの「カテゴリー」「会社名」「一言」「紹介してほしい人」「協業したい人」を見比べ、" +
    "ビジターを紹介し合えそう・協業できそうなメンバーを、そのビジターのルームに入れてください。" +
    "ビジターの「入会確度」（1〜3。3がいちばん入会しそうな方。0は未設定）が高いビジターのルームほど、つながりの合うメンバーを優先して入れてください" +
    "（合同ルームは、合同先のビジターの入会確度に、いちばん高いものでまとめてあります。下の人数の条件は守ること）。\n\n" +
    "【制約条件（厳格に守ること）】\n" +
    "1. 「ファシリテーター」と「オリエンテーション」はシステムで決定済みです。出力には「room」の配列のみを含めてください。\n" +
    "2. 各ルームの総人数がなるべく同じになるよう、各ルームの人数を【厳格に平均化】して「ルームメンバー(room)」を割り振ってください。\n" +
    "3. 1つのルームの総人数は最大「" + maxRoomSize + "名」以下とします。\n" +
    "4. 1人のメンバーが複数のルームに重複して配置されることは【絶対に禁止】です。1人1枠のみです。また、「既存のファシリ配置」にいるメンバーも使えません。\n" +
    "5. 「つなげたいメンバー(connectReq)」に名前がある人を【最優先】で同室に配置してください。\n" +
    "6. 合同ルームになっているビジター（mergedWithに値がある）の room には何も割り当てないでください。\n" +
    "7. 出力する値（room）は、必ず待機メンバーリストにある【メンバーNo（例: 05, 12 など）】のみを出力してください。\n\n" +
    "【データ】\n" +
    "ビジター: " + JSON.stringify(maskedVisitors) + "\n" +
    "待機メンバー（プロフィール）: " + JSON.stringify(profiles) + "\n" +
    "既存のファシリ配置（この人達はroomに使えません）: " + JSON.stringify(currentState.facilAlloc) + "\n\n" +
    "出力は必ず以下のJSONフォーマットのみを返してください。\n" +
    "{\n" +
    "  \"allocations\": [\n" +
    "    { \"visitorNo\": \"V01\", \"room\": [\"メンバーNo\", \"メンバーNo\"] }\n" +
    "  ]\n" +
    "}";

  var parts = [{ "text": promptText }];
  for (var p = 0; p < docParts.length; p++) parts.push(docParts[p]);

  var payload = { "contents": [{ "parts": parts }] };
  
  var response = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + modelName + ":generateContent?key=" + apiKey, {
    method: "post", contentType: "application/json", payload: JSON.stringify(payload), muteHttpExceptions: true
  });

  var resData = JSON.parse(response.getContentText());
  if(resData.error) throw new Error(resData.error.message);
  
  // 返事の形が違う（途中で切れた・JSONでない）ときは、分かる言葉で止める
  var text = (((resData.candidates || [])[0] || {}).content || {}).parts ? resData.candidates[0].content.parts[0].text : '';
  var jsonMatch = String(text || '').match(/\{[\s\S]*\}/), aiResult = null;
  try { aiResult = jsonMatch ? JSON.parse(jsonMatch[0]) : null; } catch (e) { aiResult = null; }
  if (!aiResult || !Array.isArray(aiResult.allocations)) throw new Error("AIの返事を読み取れませんでした。もう一度「AIに提案させる」を押してください。");

  // 画面にあるビジター・待機メンバーの番号だけを使う（知らない番号は捨てる）
  var visitorNos = {};
  currentState.visitors.forEach(function (v) { visitorNos[String(v.no)] = true; });
  aiResult.allocations.forEach(function(alloc) {
    var vNo = String(alloc.visitorNo);
    if (!visitorNos[vNo]) return;
    if(!currentState.roomAlloc[vNo] && !currentState.mergedWith[vNo]) currentState.roomAlloc[vNo] = [];
    if(Array.isArray(alloc.room) && !currentState.mergedWith[vNo]) {
      alloc.room.forEach(function(r){
        var rStr = r ? String(r).trim() : "";
        if(rStr !== "" && poolNos[rStr] && !usedInRooms.has(rStr)) { 
          currentState.roomAlloc[vNo].push(rStr); 
          usedInRooms.add(rStr); 
        }
      });
    }
  });

  return currentState;
}