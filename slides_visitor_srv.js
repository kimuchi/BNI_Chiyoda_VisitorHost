// === ビジター・代理スライド作成（BNI SLIDE GENERATOR の移植）===
// 入力は「yyyyMMdd参加者」シートそのもの。Excelのアップロードは不要。
// テンプレートpptxは ⚙️PowerPointテンプレートの登録 で Drive に常設したものを使う。

// 紹介／代理紹介スライド（3人1枚）のシェイプID。※2人目の氏名は 27 ではなく 28
// labels は左側の見出し（「氏名」と「専門分野／招待者」）。
// 人数が3の倍数でないとき、空き枠にこの見出しだけが残ってしまうため、
// 値と一緒に空にする。運用で手作業で消していたのと同じ扱い。
var SLIDE_BLOCKS_ = [
  { category: 19, inviter: 20, name: 21, labels: [17, 18] },
  { category: 25, inviter: 26, name: 28, labels: [23, 24] },
  { category: 31, inviter: 32, name: 33, labels: [29, 30] }
];

function openVisitorSlideDialog() {
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutputFromFile('slides_visitor').setWidth(720).setHeight(660),
    'ビジター・代理スライド作成');
}

// 参加者シートを読み、ビジター／代理に振り分ける
function parseParticipantSheet_(sheetName) {
  var sh = getSS_().getSheetByName(sheetName);
  if (!sh) return null;
  var data = sh.getDataRange().getValues(), visitors = [], guests = [], dairi = [], cancelled = [], statusIdx = -1;
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var no   = String(row[0] == null ? '' : row[0]).trim();
    var name = String(row[1] == null ? '' : row[1]).trim();
    if (no === 'No.') {                                  // 見出しの行：Spreadingのステータスの列を探す
      statusIdx = row.map(function (h) { return String(h).trim(); }).indexOf('ステータス');
      if (statusIdx < 0) statusIdx = row.map(function (h) { return String(h).trim(); }).indexOf('出席ステータス');
    }
    // ヘッダー行・空行は値で判定して飛ばす（元ツールと同じ方式）
    if (!no || no === 'No.' || !name || name === '参加者氏名') continue;
    // Spreadingでキャンセルになった方は、スライドに入れない（ようこそのページ・プレゼンのページに出さない）
    if (statusIdx >= 0 && /キャンセル|cancel/i.test(String(row[statusIdx] == null ? '' : row[statusIdx]))) { cancelled.push(name); continue; }
    // セルの中の改行は外す（残っていると、スライドの行が増えて枠の外にはみ出し、見えなくなることがある）
    var item = {
      no: no,
      name: slideOneLine_(name),
      kana:     slideOneLine_(row[2]),
      category: slideOneLine_(row[3]),
      company:  slideOneLine_(row[4]),
      inviter:  slideOneLine_(row[5])
    };
    // No. は V01 / G01 / 代理28 の形。ゲストはビジターと別に数える
    if (/^代理/.test(no)) dairi.push(item);
    else if (/^G/i.test(no)) guests.push(item);
    else visitors.push(item);
  }
  return { visitors: visitors, guests: guests, dairi: dairi, cancelled: cancelled };   // 並び順はシートのまま（ソートしない）
}

function getVisitorSlideContext() {
  try {
    var sheets = getExistingVisitorSheets();          // 既存関数。新しい順
    var tpl = getTemplateStatus().templates, ready = {};
    for (var i = 0; i < tpl.length; i++) ready[tpl[i].kind] = tpl[i].registered;
    // 既定はメールと同じ「次回の定例会」（無ければ直近）。いちばん新しいシートだと、翌週の名簿を先に作ったときに翌週になってしまう
    var ctx = getEmailContext(), def = (ctx && ctx.ok && ctx.defaultSheet) ? ctx.defaultSheet : (sheets.length ? sheets[0] : '');
    return { ok: true, sheets: sheets, defaultSheet: def, templates: ready };
  } catch (e) {
    console.error('[VSLIDE] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '初期表示の取得に失敗しました: ' + (e && e.message ? e.message : e), sheets: [], templates: {} };
  }
}

function previewVisitorSlideData(sheetName) {
  try {
    if (!sheetName) return { ok: false, message: 'シートが選択されていません。' };
    var r = parseParticipantSheet_(sheetName);
    if (!r) return { ok: false, message: 'シート「' + sheetName + '」が見つかりません。' };
    return { ok: true, visitors: r.visitors, guests: r.guests, dairi: r.dairi, cancelled: r.cancelled,
             message: 'ビジター' + r.visitors.length + '名・ゲスト' + r.guests.length
                    + '名・代理' + r.dairi.length + '名を読み込みました。'
                    + (r.cancelled.length ? '\nSpreadingでキャンセルの方（スライドに入れません）: ' + r.cancelled.join('、') : '') };
  } catch (e) {
    console.error('[VSLIDE] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '読み込みに失敗しました: ' + (e && e.message ? e.message : e) };
  }
}

// 定例会に同梱された「ビジターの紹介（お名前・会社名・事業内容）」。
// 専用の紹介テンプレートを登録しなくても、その日の参加者から人数ぶん作る。
function expandNativeVisitorPages_(parts, date) {
  if (!date) return null;
  var model = slideOrder_(parts).filter(function (p) {
    var t = slideText_(xmlOf_(parts, p) || '').replace(/[\s　]/g, '');
    return t.indexOf('ビジターの紹介') >= 0 && t.indexOf('お名前') >= 0
      && t.indexOf('会社名') >= 0 && t.indexOf('事業内容') >= 0;
  })[0];
  if (!model) return null;
  var ss = getSS_(), key = Utilities.formatDate(date, 'Asia/Tokyo', 'yyyyMMdd');
  var name = key + '参加者';
  if (!ss.getSheetByName(name)) name = key.slice(4) + '参加者';
  var data = parseParticipantSheet_(name), list = [];
  if (data) {
    [['visitors', 'ビジター'], ['guests', 'ゲスト'], ['dairi', '代理出席']].forEach(function (pair) {
      (data[pair[0]] || []).forEach(function (p) { list.push({ person: p, label: pair[1] }); });
    });
  }
  if (!list.length) {
    putXml_(parts, model, setSlideShow_(xmlOf_(parts, model), false));
    return { message: data ? '参加者がいないため、ビジター紹介は非表示にしました。'
      : '開催日の参加者シートがないため、ビジター紹介は非表示にしました。' };
  }
  var xml = xmlOf_(parts, model), paths = [model].concat(fpClonePages_(parts, model, list.length - 1, model, xml));
  paths.forEach(function (p, i) {
    var x = xml, person = list[i].person;
    offShapes_(x).forEach(function (s) {
      if (s.tag !== 'p:sp') return;
      var t = s.text.replace(/[\s　]/g, '');
      if (t === 'お名前会社名') x = setParagraphsInShape_(x, s.id, [person.name + ' 様', person.company]);
      else if (t === 'お名前') x = setParagraphsInShape_(x, s.id, [person.name + ' 様']);
      else if (t === '会社名') x = setParagraphsInShape_(x, s.id, [person.company]);
      else if (t === '事業内容') x = setParagraphsInShape_(x, s.id, [person.category]);
    });
    if (list[i].label !== 'ビジター') x = offReplaceText_(x, 'ビジターの紹介', list[i].label + 'の紹介');
    putXml_(parts, p, setSlideShow_(x, true));
  });
  syncSections_(parts);
  return { message: '定例会に同梱の紹介ページを使い、ビジター・ゲスト・代理を ' + list.length + '名ぶん生成しました。', paths: paths };
}

// 長い文字を枠に収めるときの下限（pt）。これ以上は小さくせず、折り返す。
var FIT_MIN_ = { presenName: 40, presenCompany: 16, presenCategory: 14,
                 groupName: 16, groupValue: 10 };
// ビジタープレゼンの会社名・【カテゴリー】の大きさ。メンバーのページ（slides_layout.html）と同じ、会社名44pt・カテゴリー32pt
var PRESEN_PT_ = { company: 44, category: 32 };

// プレゼンスライド1枚分（ID25=氏名+様 / ID27=会社名 / ID29=【カテゴリー】）
// 会社名・【カテゴリー】は、1人ずつ小さくすると大きさがバラバラになるので、決まった大きさ（PRESEN_PT_）で入れる。
// 1行に入らなければ同じ大きさで2行にし、増えた高さのぶん【カテゴリー】を下げる。
// 下の図形（カウントダウンなど）まで余地が足りないときだけ、足りる大きさまで小さくする。枠の幅はテンプレートから読む。
// 会社名は、名簿の書き方にそろえ（CB_.normalize：セルの中の改行を外す・㈱を「株式会社」に。メンバーのページと同じ）、
// 2行にするときの切れ目は、メンバーのページ・リファーラル発表などと同じ決め方（company_break.js。ooxml.js の fitStackFixed_）
// sec … カウントダウンの秒数（チャプターの設定のビジタープレゼン）。テンプレートと違うときだけ作り直す
//       （始め方はテンプレートのまま。最後に鳴るベルの音も残る）
// カウントダウンが終わっても、次の方のページへは自動で進めない（クリックで次へ）。
// テンプレートに「○秒後に次へ」が入っていても外す
function buildPresenXml_(xml, v, sec) {
  var nm = v.name + ' 様', cat = '【' + v.category + '】', co = CB_.normalize(v.company);
  xml = setTextInShape_(xml, 25, nm);
  xml = setTextInShape_(xml, 27, co);
  xml = setCategoryInShape_(xml, 29, v.category);
  xml = fitFontToShape_(xml, 25, nm, FIT_MIN_.presenName);
  // 【カテゴリー】はできるだけ1行に：1行に入る大きさ（32ptまで・下限 FIT_MIN_.presenCategory）で入れ、折り返させない。
  // 下限でも1行に入らないとても長いものだけ、これまでどおり32ptの2行（入らなければ小さく）
  var catOne = oneLinePt_(xml, 29, cat);
  // 32ptで1行に入らないときは、まず枠を左右に広げる（まん中はそのまま。左は写真の右端の少し手前まで）
  if (catOne < PRESEN_PT_.category && widenPresenCategory_(xml, 29)) {
    xml = widenPresenCategory_(xml, 29);
    catOne = oneLinePt_(xml, 29, cat);
  }
  var oneLine = catOne >= FIT_MIN_.presenCategory;
  var catPt = oneLine ? Math.min(PRESEN_PT_.category, catOne) : PRESEN_PT_.category;
  xml = fitStackFixed_(xml, { id: 27, text: co, pt: PRESEN_PT_.company, minPt: FIT_MIN_.presenCompany, split: true },
                            { id: 29, text: cat, pt: catPt, minPt: Math.min(catPt, FIT_MIN_.presenCategory) });
  if (oneLine) xml = setNoWrapInShape_(xml, 29);
  var now = sec ? mpCountdownSeconds_(xml) : 0;
  if (now && sec !== now) xml = mpSetCountdown_(xml, sec);
  return mpNoAutoAdvance_(xml);
}

// ビジタープレゼンの【カテゴリー】の枠を、まん中の位置を変えずに左右へ広げる。
// 左は、枠より左にある写真の右端から PRESEN_CAT_GAP_ 離れたところまで（右も同じだけ広げる）。
// 写真が無い・広がらないときは null
var PRESEN_CAT_GAP_ = 228600;                         // 18pt
function widenPresenCategory_(xml, id) {
  var g = readShapeGeomEmu_(xml, id);
  if (!g) return null;
  var c = g.x + g.cx / 2, right = -1, m, re = /<p:pic>[\s\S]*?<\/p:pic>/g;
  while ((m = re.exec(xml)) !== null) {
    var off = m[0].match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"\s*\/>/), ext = m[0].match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"\s*\/>/);
    if (!off || !ext) continue;
    var r = parseInt(off[1], 10) + parseInt(ext[1], 10);
    if (r <= g.x + 1 && r > right) right = r;
  }
  if (right < 0) return null;
  var half = Math.floor(Math.min(c - right - PRESEN_CAT_GAP_, c));
  if (half * 2 <= g.cx) return null;
  return setShapeGeomEmu_(xml, id, { x: Math.round(c - half), cx: half * 2 });
}

// 紹介／代理紹介スライド1枚分（3人）。空き枠は空文字で上書きしてダミー文字を消す。
// ビジターのスライドは、どのページも自動では次へ進めない（プレゼンのページは buildPresenXml_）
// 公式ファイルから作った雛形のように「専門分野：」「招待者：」の見出しが値と同じ枠に入っているときは、
// 見出しを残して後ろに値を入れる（空き枠は見出しごと消す）
function buildGroupXml_(xml, trio) {
  for (var i = 0; i < 3; i++) {
    var v = trio[i], b = SLIDE_BLOCKS_[i];
    var cp = groupLabelOf_(xml, b.category), ip = groupLabelOf_(xml, b.inviter);
    var cat = v ? cp + v.category : '', inv = v ? ip + v.inviter : '';
    xml = setTextInShape_(xml, b.category, cat);
    xml = setTextInShape_(xml, b.inviter,  inv);
    xml = setTextInShape_(xml, b.name,     v ? v.name + ' 様' : '');
    // 長い専門分野・会社名は枠からあふれるので、文字数に応じて小さくする
    if (v) {
      xml = fitFontToShape_(xml, b.category, cat, FIT_MIN_.groupValue);
      if (oneLinePt_(xml, b.category, cat) >= FIT_MIN_.groupValue) xml = setNoWrapInShape_(xml, b.category);   // 1行に入るなら折り返させない
      xml = fitFontToShape_(xml, b.inviter,  inv, FIT_MIN_.groupValue);
      xml = fitFontToShape_(xml, b.name,     v.name + ' 様', FIT_MIN_.groupName);
    }
    // 空き枠は左の見出しも消す。値だけ空にすると「氏名」「専門分野」「招待者」が残る
    if (!v && b.labels) {
      for (var L = 0; L < b.labels.length; L++) xml = setTextInShape_(xml, b.labels[L], '');
    }
  }
  // ビジター・ゲスト・代理の紹介のページも、自動で次へ進めない（テンプレートに「○秒後に次へ」が入っていても外す）
  return mpNoAutoAdvance_(xml);
}

// 枠の文字の頭にある見出し（「専門分野：」「招待者：」）。無ければ空
function groupLabelOf_(xml, shapeId) {
  var r = findShapeRange_(xml, shapeId);
  if (!r) return '';
  var t = slideText_(xml.substring(r.start, r.end)).replace(/^[\s　]+/, '');
  var m = t.match(/^([^：:\s　]{1,8}[：:])/);
  return m ? m[1] : '';
}

// 「定例会20260930_（ビジタープレゼン）09301412.pptx」。開催日は参加者シートの名前（20260930参加者）から
function visitorSlideFileName_(sheetName, part) {
  var key = (String(sheetName || '').match(/^\d{8}|^\d{4}/) || [''])[0];
  return slideFileName_(key ? meetingDateFromKey_(key) : null, part);
}

function makeGroups_(list) {
  var groups = [];
  for (var i = 0; i < list.length; i += 3) groups.push([list[i], list[i + 1] || null, list[i + 2] || null]);
  return groups;
}

// 紹介スライドの見出し（シェイプID15）。
// ビジター・ゲスト・代理で同じレイアウトを使い、見出しの文字だけ変える。
var INTRO_TITLE_SHAPE_ID_ = 15;
var INTRO_SECTIONS_ = [
  { key: 'visitors', title: '歓迎 本日のビジター', label: 'ビジター' },
  { key: 'guests',   title: '歓迎 本日のゲスト',   label: 'ゲスト' },
  { key: 'dairi',    title: '代理出席の方々',       label: '代理' }
];

// 紹介スライド（ビジター・ゲスト・代理の3人1枚）を、展開した pptx（parts）で作る。
// 共通の「ビジター紹介」ひな形があれば、それ1つで見出し（シェイプID15）を節ごとに差し替える。
// 無ければ、登録してある節（ゲスト・代理）のひな形だけでまとめる。
//   戻り値 { parts（作れなければ null）, total（枚数）, counts, skipped（ひな形の無い節）, noTitle }
function buildIntroParts_(parsed, outName) {
  var baseBlob = getTemplateBlob_('intro'), counts = [], skipped = [], total = 0, i, sec, list, groups;
  if (baseBlob) {
    var slides = [];
    for (i = 0; i < INTRO_SECTIONS_.length; i++) {
      sec = INTRO_SECTIONS_[i]; list = parsed[sec.key] || [];
      if (!list.length) continue;
      groups = makeGroups_(list);
      for (var g = 0; g < groups.length; g++) slides.push({ trio: groups[g], title: sec.title });
      counts.push(sec.label + ' ' + list.length + '名（' + groups.length + '枚）');
    }
    if (!slides.length) return { parts: null, total: 0, counts: counts, skipped: skipped, noTitle: false };
    var noTitle = false;
    var blob = buildPptxFromTemplate_(baseBlob, slides, function (xml, item) {
      if (!findShapeRange_(xml, INTRO_TITLE_SHAPE_ID_)) noTitle = true;
      xml = setTextInShape_(xml, INTRO_TITLE_SHAPE_ID_, item.title);
      return buildGroupXml_(xml, item.trio);
    }, outName);
    return { parts: unzipToMap_(blob), total: slides.length, counts: counts, skipped: skipped,
             noTitle: noTitle && (counts.length > 1 || !parsed.visitors.length) };
  }
  var parts = null;
  for (i = 0; i < INTRO_SECTIONS_.length; i++) {
    sec = INTRO_SECTIONS_[i]; list = parsed[sec.key] || [];
    if (!list.length) continue;
    var kind = sec.key === 'visitors' ? 'intro' : sec.key === 'guests' ? 'guest' : 'dairi';
    var tpl = getTemplateBlob_(kind);
    if (!tpl) { skipped.push(sec.label); continue; }
    groups = makeGroups_(list);
    var src = unzipToMap_(buildPptxFromTemplate_(tpl, groups, buildGroupXml_, outName));
    if (!parts) parts = src;
    else {
      fitSourceToTargetSize_(parts, src);
      var entries = slideEntries_(parts), order = slideOrder_(src), shared = {};
      for (var j = 0; j < order.length; j++) {
        entries = entries.concat(importSlideCopies_(parts, src, order[j], 1, shared).slides);
      }
      setSlideEntries_(parts, entries);
    }
    total += groups.length;
    counts.push(sec.label + ' ' + list.length + '名（' + groups.length + '枚）');
  }
  if (parts) syncSections_(parts);
  return { parts: parts, total: total, counts: counts, skipped: skipped, noTitle: false };
}

// ビジター紹介・ゲスト紹介・代理紹介を1つのpptxにまとめて作る（buildIntroParts_）。
// 節ごとに別のテンプレートを使いたい場合は、単体の作成ボタンをお使いください。
function generateAllIntroSlides(sheetName) {
  try {
    if (!sheetName) return { ok: false, message: 'シートが選択されていません。' };
    var parsed = parseParticipantSheet_(sheetName);
    if (!parsed) return { ok: false, message: 'シート「' + sheetName + '」が見つかりません。' };
    var outName = visitorSlideFileName_(sheetName, '紹介スライド・まとめて');
    var hasBase = !!getTemplateBlob_('intro');
    var b = buildIntroParts_(parsed, outName);
    var note = b.skipped.length ? '\nテンプレートが未登録、または開けないため省略しました: ' + b.skipped.join('、') + '。' : '';
    if (!b.parts) {
      if (hasBase || !b.skipped.length) return { ok: false, message: 'このシートにビジター・ゲスト・代理のいずれもいません。' };
      return { ok: true, skipped: true, slideCount: 0, message: '生成できる紹介スライドがないため、ファイルは作成しませんでした。' + note };
    }
    // 見出しの枠が無いテンプレートでは、ゲスト・代理のページも「本日のビジター」の見出しのままになる。黙っていない
    var titleNote = b.noTitle ? '\nテンプレートに見出しの枠（図形の番号15）が無いため、ゲスト・代理のページの見出しはテンプレートのままです。' : '';
    var saved = saveOutputFile_(zipFromMap_(b.parts, outName), outName);
    console.log('[VSLIDE] all-intro ' + outName + ' slides=' + b.total);
    return { ok: true, url: saved.url, downloadUrl: saved.downloadUrl, fileName: outName, slideCount: b.total,
             message: '紹介スライドをまとめて作成しました（' + b.counts.join(' / ') + '　合計' + b.total + '枚）。' + titleNote + note
               + (parsed.cancelled.length ? '\nSpreadingでキャンセルの方は入れていません: ' + parsed.cancelled.join('、') : '') };
  } catch (e) {
    console.error('[VSLIDE] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: 'スライドの作成に失敗しました: ' + (e && e.message ? e.message : e) };
  }
}

// === 前半スライドに、ビジター・代理スライドを入れる ===
// 前半スライドを作るときに、開催日の参加者シートから
//   ・紹介ページ（ビジター・ゲスト・代理の3人1枚） … 「ビジターご紹介」のページのすぐあと
//   ・ビジタープレゼンのページ（1人1枚）           … 「ビジターによるプレゼンテーション（20秒）」のページのすぐあと
// に入れる（ひな形は「ビジター・代理スライド作成」と同じ。別のファイルで作るボタンもそのまま使える）。
// 前半のひな形の中に「ビジターの紹介」（お名前・会社名・事業内容）のページがあるときは、そちら（expandNativeVisitorPages_）を使う。
function participantSheetOfDate_(date) {
  var ss = getSS_(), key = Utilities.formatDate(date, 'Asia/Tokyo', 'yyyyMMdd');
  if (ss.getSheetByName(key + '参加者')) return key + '参加者';
  if (ss.getSheetByName(key.slice(4) + '参加者')) return key.slice(4) + '参加者';
  return '';
}
// ひな形を開いて、2つの pptx を作っておく（Driveを読むので、pptxを書き換える前に呼ぶ）
//   戻り値 { intro, presen（どちらも parts か null）, message（作れなかった・いないときの知らせ）, counts, cancelled }
function visitorDecksForDate_(date) {
  if (!date) return null;
  var sheetName = participantSheetOfDate_(date);
  if (!sheetName) return { message: '開催日の参加者シートが無いため、ビジター・代理スライドは入れていません。' };
  var parsed = parseParticipantSheet_(sheetName);
  if (!parsed) return { message: '開催日の参加者シートが無いため、ビジター・代理スライドは入れていません。' };
  var out = { intro: null, presen: null, counts: [], notes: [], cancelled: parsed.cancelled || [] };
  if (!parsed.visitors.length && !parsed.guests.length && !parsed.dairi.length) {
    out.message = '参加者シート（' + sheetName + '）にビジター・ゲスト・代理がいないため、ビジター・代理スライドは入れていません。';
    return out;
  }
  var b = buildIntroParts_(parsed, 'intro.pptx');
  if (b.parts) { out.intro = b.parts; out.introCount = b.total; out.counts = b.counts; }
  if (b.skipped.length) out.notes.push('紹介ページのひな形が未登録のため省略: ' + b.skipped.join('、'));
  else if (!b.parts) out.notes.push('紹介ページのひな形（ビジター紹介）が未登録のため、紹介ページは入れていません');
  if (parsed.visitors.length) {
    var tpl = getTemplateBlob_('presen');
    if (tpl) {
      var sec = chapterPresenSeconds_().visitor;
      out.presen = unzipToMap_(buildPptxFromTemplate_(tpl, parsed.visitors, function (xml, v) { return buildPresenXml_(xml, v, sec); }, 'presen.pptx'));
      out.presenCount = parsed.visitors.length;
    } else out.notes.push('ビジタープレゼンのひな形が未登録のため、ビジタープレゼンのページは入れていません');
  }
  return out;
}
// 差し込む場所（そのページのパス）。見つからなければ ''
function visitorIntroAnchor_(parts) {
  return slideOrder_(parts).filter(function (p) {
    var t = slideText_(xmlOf_(parts, p) || '').replace(/[\s　]/g, '');
    return t.indexOf('ビジターご紹介') >= 0 || t.indexOf('ビジター紹介') >= 0 && t.indexOf('お名前') >= 0;
  })[0] || '';
}
function visitorPresenAnchor_(parts) {
  var cands = slideOrder_(parts).filter(function (p) {
    return slideText_(xmlOf_(parts, p) || '').replace(/[\s　]/g, '').indexOf('ビジターによるプレゼンテーション') >= 0;
  });
  return cands.filter(function (p) {
    var t = slideText_(xmlOf_(parts, p) || '').replace(/[\s　]/g, '');
    return t.indexOf('20秒') >= 0 || t.indexOf('事業内容') >= 0;
  })[0] || cands[0] || '';
}
// src の全ページを、parts の after のページのすぐあとに入れる。戻り値 入れたページのパス
function insertDeckAfter_(parts, src, after) {
  fitSourceToTargetSize_(parts, src);
  var made = [], order = slideOrder_(src), shared = {};          // マスター・画像は1回だけ写す
  for (var i = 0; i < order.length; i++) made = made.concat(importSlideCopies_(parts, src, order[i], 1, shared).slides);
  var paths = made.map(function (s) { return s.path; });
  var rest = slideEntries_(parts).filter(function (e) { return paths.indexOf(e.path) < 0; }), out = [];
  for (var j = 0; j < rest.length; j++) {
    out.push(rest[j]);
    if (rest[j].path === after) out = out.concat(made);
  }
  setSlideEntries_(parts, out);
  return paths;
}
function insertVisitorDecks_(parts, decks) {
  if (!decks) return null;
  if (!decks.intro && !decks.presen) {
    var m0 = decks.message || '';
    if (decks.notes && decks.notes.length) m0 += (m0 ? '\n' : '') + '⚠ ' + decks.notes.join('。');
    return m0 ? { message: m0 } : null;
  }
  var msgs = [], paths = [];
  if (decks.intro) {
    var a = visitorIntroAnchor_(parts);
    if (a) {
      paths = paths.concat(insertDeckAfter_(parts, decks.intro, a));
      msgs.push('ビジター・ゲスト・代理の紹介ページを「ビジターご紹介」のあとに入れました（' + decks.counts.join(' / ') + '）。');
    } else msgs.push('⚠ 「ビジターご紹介」のページが見つからないため、紹介ページは入れていません。');
  }
  if (decks.presen) {
    var b = visitorPresenAnchor_(parts);
    if (b) {
      paths = paths.concat(insertDeckAfter_(parts, decks.presen, b));
      msgs.push('ビジタープレゼンのページを「ビジターによるプレゼンテーション」のあとに入れました（' + decks.presenCount + '名）。');
    } else msgs.push('⚠ 「ビジターによるプレゼンテーション」のページが見つからないため、ビジタープレゼンのページは入れていません。');
  }
  if (paths.length) syncSections_(parts);
  if (decks.notes && decks.notes.length) msgs.push('⚠ ' + decks.notes.join('。') + '。');
  if (decks.cancelled && decks.cancelled.length) msgs.push('Spreadingでキャンセルの方は入れていません: ' + decks.cancelled.join('、'));
  return { message: msgs.join('\n'), paths: paths };
}

// type: 'presen' | 'intro' | 'guest' | 'dairi'
function generateVisitorSlides(sheetName, type) {
  try {
    console.log('[VSLIDE] generate type=' + type + ' sheet=' + sheetName);
    if (!sheetName) return { ok: false, message: 'シートが選択されていません。' };
    var def = TEMPLATE_KINDS_[type];
    if (!def) return { ok: false, message: 'スライドの種類が不正です。' };

    var tplBlob = getTemplateBlob_(type);
    if (!tplBlob) return { ok: true, skipped: true, slideCount: 0, message: '「' + def.label + '」のテンプレートが未登録、または開けないため、この部分は生成しませんでした。' };

    var parsed = parseParticipantSheet_(sheetName);
    if (!parsed) return { ok: false, message: 'シート「' + sheetName + '」が見つかりません。' };

    var dataList, builder, outName, countLabel;
    if (type === 'presen') {
      if (!parsed.visitors.length) return { ok: false, message: 'このシートにビジターがいません。' };
      dataList = parsed.visitors;
      var vsec = chapterPresenSeconds_().visitor;
      builder = function (xml, v) { return buildPresenXml_(xml, v, vsec); };
      outName = visitorSlideFileName_(sheetName, 'ビジタープレゼン');
      countLabel = parsed.visitors.length + '名・' + dataList.length + '枚・カウントダウン' + chapterSecondsLabel_(vsec);
    } else if (type === 'intro') {
      if (!parsed.visitors.length) return { ok: false, message: 'このシートにビジターがいません。' };
      dataList = makeGroups_(parsed.visitors);
      builder = buildGroupXml_;
      outName = visitorSlideFileName_(sheetName, 'ビジター紹介');
      countLabel = parsed.visitors.length + '名・' + dataList.length + '枚';
    } else if (type === 'guest') {
      if (!parsed.guests.length) return { ok: false, message: 'このシートにゲストがいません。' };
      dataList = makeGroups_(parsed.guests);
      builder = buildGroupXml_;
      outName = visitorSlideFileName_(sheetName, 'ゲスト紹介');
      countLabel = parsed.guests.length + '名・' + dataList.length + '枚';
    } else {
      if (!parsed.dairi.length) return { ok: false, message: 'このシートに代理の方がいません。' };
      dataList = makeGroups_(parsed.dairi);
      builder = buildGroupXml_;
      outName = visitorSlideFileName_(sheetName, '代理紹介');
      countLabel = parsed.dairi.length + '名・' + dataList.length + '枚';
    }

    var blob = buildPptxFromTemplate_(tplBlob, dataList, builder, outName);
    var saved = saveOutputFile_(blob, outName);
    console.log('[VSLIDE] saved ' + outName + ' -> ' + saved.url);
    return { ok: true, message: '「' + def.label + '」を作成しました（' + countLabel + '）。'
               + (parsed.cancelled.length ? '\nSpreadingでキャンセルの方は入れていません: ' + parsed.cancelled.join('、') : ''),
             url: saved.url, downloadUrl: saved.downloadUrl, fileName: outName, slideCount: dataList.length };
  } catch (e) {
    console.error('[VSLIDE] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: 'スライドの作成に失敗しました: ' + (e && e.message ? e.message : e) };
  }
}
