// === メンバープレゼン（ウィークリープレゼンのページ）の生成 ===
//
// もとは「メンバープレゼンスライド 自動生成ツール」という単体のHTMLで、
// メンバーリストHTMLを読ませて pptx を作るものだった。それを名簿システムに取り込み、
// 「メンバー名簿」と「メンバー写真」から直接作れるようにしたもの。
// 出来上がりの見た目は元ツールと同じになるようにしてある。
//
// 単独の画面は持たず、定例会スライド（前半）の画面から作る。作ったページは
// 前半スライドの「ウィークリープレゼンテーション」の見出しの直後に差し込む
// （meeting_slides_srv.js の insertMemberPresen_）。
//
// 【役割を2つに分けている理由】
//  ・カテゴリーの折り返しや文字の縮小には文字幅の実測が要るが、GASには文字を測る手段が無い。
//    そこで組版はブラウザ側（canvasで実測）で行い、決まった結果だけを送ってもらう。
//    会社名の行の分け方も画面で決める（company_break.js の CB_。PCの書体によらない見積もりで、ほかの出力と同じ切れ目）。
//  ・テンプレートは15MB近くある。画面に送ると重いので、サーバーがDriveから直接読む。
//    → 画面とサーバーの間を行き来するのは小さなJSONだけになる。
//
// テンプレートは「⚙️ 設定 ＞ 大きなスライド」の「メンバープレゼン」に登録する。

var MP_TEMPLATE_KIND_ = 'memberPresen';

// テンプレート内の図形ID（<p:cNvPr id="…">）。
// 元ツールは座標の範囲で図形を探していたが、同じテンプレートを使う前提なので
// IDで指定している。テンプレートが差し替わって見つからないときは、その場で止める。
var MP_OVERVIEW_ = {
  name: '業種区分の扉ページ',
  title: 11,        // 業種区分名
  nextName: 31,     // Next Presenter の氏名
  photo: 2,         // 先頭メンバーの写真
  table: 6,         // 専門分野／メンバーの表
  photoRid: 'rId3'
};
var MP_INDIVIDUAL_ = {
  name: '個人ページ',
  photo: 3, nameBox: 56, company: 2, category: 12,
  nextName: 14,     // NEXT➡ の氏名
  nextLabel: 6,     // NEXT➡ の文字
  photoRid: 'rId2'
};
var MP_ROWS_PER_OVERVIEW_ = 7;     // 一覧の表は7行。8人以上いるとページが増える
var MP_OVERVIEW_ADVANCE_MS_ = 1000; // 業種区分の扉ページは1秒で次へ（個人ページの「自動で次へ」を選ばなかったときも）

// 会社名・カテゴリーの枠（EMU）。元ツールが実物のスライドから採った値。
var MP_COMPANY_DEFAULT_ = { x: 4830858, y: 2849608, cx: 7461517, cy: 769441 };
var MP_COMPANY_TALL_    = { x: 5087424, y: 2776058, cx: 6893161, cy: 1446550 };
var MP_CATEGORY_X_ = 4830481, MP_CATEGORY_CX_ = 7311519;
var MP_CATEGORY_TOP_ = 3456634;        // 会社名が1行のとき
var MP_CATEGORY_TOP_LOW_ = 4071101;    // 会社名が2行のとき（そのぶん下げる）

// 巡回の基準。この週が「プロモーション」始まりで、以降1週ごとに1つずつずれる。
var MP_BASE_DATE_ = '2026/08/19';
var MP_BASE_BLOCK_ = 'プロモーション';

// 業種区分の照合キー。「美容と健康」「美容・健康」のような表記ゆれを吸収する
function mpCatKey_(s) {
  return String(s == null ? '' : s).normalize('NFKC').replace(/[\s・･＆&と]/g, '');
}

// 業種区分マスタ → 巡回の並び。
// マスタには昔の区分や表記ゆれの行が残っていることがあるので、
// 「ブロック表示名が同じもの」は1つにまとめる（画面に同じ名前が2つ並ぶのを防ぐ）。
// まとめた行の巡回順が違うときは、今の既定のキー（DEFAULT_CATEGORIES_）の行の巡回順を使う
// （昔の行の巡回順を使うと、建築＆住まいが不動産関連の前に来るなど順番がずれる）。
function mpCycle_() {
  var cats = getCategoryMaster(), seen = {}, out = [], cur = {}, d;
  for (d = 0; d < DEFAULT_CATEGORIES_.length; d++) cur[DEFAULT_CATEGORIES_[d][0]] = true;
  for (var i = 0; i < cats.length; i++) {
    var c = cats[i];
    if (!c.key) continue;
    var block = c.block || c.label || c.key, g = mpCatKey_(block);
    if (seen[g]) {
      seen[g].keys.push(c.key);
      if (cur[c.key] && !seen[g].current && c.order) { seen[g].order = c.order; seen[g].current = true; }
      continue;
    }
    seen[g] = { gkey: g, block: block, order: c.order || (i + 1), keys: [c.key], count: 0, known: true, current: !!cur[c.key] };
    out.push(seen[g]);
  }
  out.sort(function (a, b) { return a.order - b.order; });
  return out;
}

// 巡回の並びに、名簿の人数を乗せる。
// マスタに無い業種区分の人も落とさず、末尾に足して人数を見せる。
function mpBlocks_(members) {
  var cycle = mpCycle_(), byKey = {}, i, j;
  for (i = 0; i < cycle.length; i++) {
    for (j = 0; j < cycle[i].keys.length; j++) byKey[mpCatKey_(cycle[i].keys[j])] = cycle[i];
  }
  var extra = {};
  for (i = 0; i < members.length; i++) {
    var raw = members[i].cat;
    if (!raw) continue;                                  // 業種区分が空の人は数えない
    var nk = mpCatKey_(raw), hit = byKey[nk];
    if (!hit) {
      hit = extra[nk] || (extra[nk] = { gkey: nk, block: raw, order: 9999, keys: [raw], count: 0, known: false });
      if (cycle.indexOf(hit) < 0) cycle.push(hit);
      byKey[nk] = hit;
    }
    hit.count++;
    members[i].blockKey = hit.gkey;
  }
  return cycle;
}

// 指定の開催日に、どの業種区分から始めるか。基準日からの週数で1つずつずらす。
// 人数が0の区分に当たったときは、次の「人がいる区分」まで進める。
function mpStartFor_(cycle, dateStr) {
  var n = cycle.length;
  if (!n) return '';
  var base = new Date(MP_BASE_DATE_ + ' 00:00:00'), target = new Date(dateStr.replace(/-/g, '/') + ' 00:00:00');
  var weeks = Math.round((target.getTime() - base.getTime()) / (7 * 86400000));
  var baseIdx = 0, i;
  for (i = 0; i < n; i++) if (cycle[i].gkey === mpCatKey_(MP_BASE_BLOCK_)) { baseIdx = i; break; }
  var start = ((baseIdx + weeks) % n + n) % n;
  for (i = 0; i < n; i++) {
    var c = cycle[(start + i) % n];
    if (c.count > 0) return c.gkey;
  }
  return cycle[start].gkey;
}

// --- 始まりの業種区分をルーティンチェックシートから決める ---
// 「ウィークリープレゼン」の欄に「建築　住まい　22番　熊田さん」のように書いてある。
// チャプターの運用は「開催した回ごとに1つ進み、誰もいない区分は飛ばす」なので、
//   1) その日の記載があれば、その区分
//   2) 無ければ、前回までの記載から、開催した回数ぶん進めた区分
//   3) どちらも無ければ、従来の計算（mpStartFor_）
// の順で決める。

// 書いてある文から区分を探す。書き方が揺れる（「建築 住まい」「美容 健康」）ので、
// 空白や「・」を除いて比べ、いちばん前に出てくる区分を採る。
// 区分名が無ければ、書かれている方の氏名から、その方の区分を引く。
function mpBlockFromText_(cycle, members, raw) {
  var t = mpCatKey_(raw), best = null, bestAt = Infinity, i, k;
  if (!t) return '';
  for (i = 0; i < cycle.length; i++) {
    var names = [cycle[i].block].concat(cycle[i].keys || []);
    for (k = 0; k < names.length; k++) {
      var key = mpCatKey_(names[k]);
      var at = key ? t.indexOf(key) : -1;
      if (at >= 0 && at < bestAt) { best = cycle[i]; bestAt = at; }
    }
  }
  if (best) return best.gkey;
  var who = routineMemberName_(raw);
  for (i = 0; who.name && i < members.length; i++) {
    if (members[i].name === who.name && members[i].blockKey) return members[i].blockKey;
  }
  return '';
}

// fromKey の区分から、人がいる区分だけを数えて steps 回進める。
// fromKey に今は誰もいないときは、その次の「人がいる区分」が1回目になる。
function mpAdvance_(cycle, fromKey, steps) {
  var n = cycle.length, at = -1, live = 0, i;
  for (i = 0; i < n; i++) {
    if (cycle[i].gkey === fromKey) at = i;
    if (cycle[i].count > 0) live++;
  }
  if (at < 0 || !live) return '';
  if (cycle[at].count > 0 && steps <= 0) return fromKey;
  var left = steps <= 0 ? 1 : ((steps - 1) % live) + 1;
  for (i = 1; i <= n * 2; i++) {
    var c = cycle[(at + i) % n];
    if (c.count > 0 && --left === 0) return c.gkey;
  }
  return '';
}

// a の次の週から b まで（b を含む）に、休会日を除いて何回開催したか
function mpMeetingsBetween_(a, b, holidays) {
  var cur = new Date(a.getTime()), n = 0;
  for (var i = 0; i < 520; i++) {
    cur.setDate(cur.getDate() + 7);
    if (cur.getTime() > b.getTime()) break;
    if (holidays.indexOf(fmtDate_(cur)) === -1) n++;
  }
  return n;
}

// rows … routineRowValues_(ROUTINE_WEEKLY_LABELS_) の結果
function mpStartFromRoutine_(cycle, members, rows, dateStr, holidays) {
  var target = parseDate_(dateStr);
  if (!target || !rows) return null;
  var key = fmtDate_(target), k;
  if (rows[key]) {
    k = mpBlockFromText_(cycle, members, rows[key]);
    if (k) return { key: mpAdvance_(cycle, k, 0), from: 'routine', raw: rows[key], date: key, steps: 0 };
  }
  var dates = Object.keys(rows).filter(function (d) { return d < key; }).sort().reverse();
  for (var i = 0; i < dates.length && i < 6; i++) {
    k = mpBlockFromText_(cycle, members, rows[dates[i]]);
    if (!k) continue;
    var steps = mpMeetingsBetween_(parseDate_(dates[i]), target, holidays);
    return { key: mpAdvance_(cycle, k, steps), from: 'previous', raw: rows[dates[i]], date: dates[i], steps: steps };
  }
  return null;
}

// 画面が必要とする情報を一度に返す
function getMemberPresenContext() {
  try {
    var master = getMemberMaster(), members = [];
    for (var i = 0; i < (master.members || []).length; i++) {
      var m = master.members[i];
      members.push({ name: m.name, company: m.company, title: m.title,
                     cat: m.cat, blockKey: '', hasPhoto: !!findPhotoIdForName_(m.name) });
    }
    var cycle = mpBlocks_(members);          // members[].blockKey がここで決まる

    var cands = getMeetingCandidates(), weeklyRows = null, holidays = [];
    try { weeklyRows = routineRowValues_(ROUTINE_WEEKLY_LABELS_); holidays = getHolidays(); } catch (e) {
      console.warn('[MPRESEN] ルーティンチェックシートのウィークリープレゼンを読めませんでした: ' + e.message);
    }
    for (var c = 0; c < cands.length; c++) {
      // 始まりの業種区分（ルーティンチェックシート → 前回の記載から数える → 従来の計算）
      var st = null;
      try { st = mpStartFromRoutine_(cycle, members, weeklyRows, cands[c].dateValue, holidays); } catch (e) {}
      cands[c].start = (st && st.key) || mpStartFor_(cycle, cands[c].dateValue);
      cands[c].startFrom = (st && st.key) ? st.from : 'calc';
      cands[c].startRaw = (st && st.key) ? st.raw : '';
      cands[c].startRawDate = (st && st.key) ? st.date : '';
      cands[c].startSteps = (st && st.key) ? st.steps : 0;
      // スタートアッププレゼンの方は、ルーティンチェックシートに書いてある
      var ri = null;
      try { ri = getRoutineInfo(cands[c].dateValue); } catch (e) {}
      cands[c].longPresenter = (ri && ri.found) ? ri.longPresenter : '';
      cands[c].longPresenterRaw = (ri && ri.found) ? ri.longPresenterRaw : '';
      cands[c].longUnmatched = !!(ri && ri.longPresenterUnmatched);
      cands[c].routineSheet = (ri && ri.found) ? ri.sheetName : '';
    }

    var tpl = null, st = getBigTemplateStatus();
    for (var t = 0; t < st.templates.length; t++) if (st.templates[t].kind === MP_TEMPLATE_KIND_) tpl = st.templates[t];

    // カウントダウンの秒数（チャプターの設定）。ウィークリーとスタートアッププレゼンで使う
    var sec = chapterPresenSeconds_();
    // 公式ファイルから作った雛形など、枠の寸法が違うテンプレートでは、その寸法で会社名を組む
    var boxes = null;
    if (tpl && tpl.registered) {
      try { boxes = templateMemo_(MP_TEMPLATE_KIND_, 'mpLayout', mpLayoutBoxes_); } catch (e) { boxes = null; }
    } else {
      try { boxes = templateMemo_('meetingFirst', 'mpLayout', mpLayoutBoxes_); } catch (e) { boxes = null; }
    }
    return { ok: true, members: members, blocks: cycle, candidates: cands,
             template: tpl, rowsPerPage: MP_ROWS_PER_OVERVIEW_,
             seconds: { weekly: sec.weekly, startup: sec.startup }, layoutBoxes: boxes,
             unusedCategories: unusedCategoryRows_(members).map(function (r) { return r.block; }) };
  } catch (e) {
    console.error('[MPRESEN] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '読み込みに失敗しました: ' + (e && e.message ? e.message : e) };
  }
}

// 誰も使っていない業種区分マスタの行。
// 昔の区分が残っていると、順番の一覧に人数0の行が並んで分かりにくくなる。
function unusedCategoryRows_(members) {
  var used = {}, i;
  for (i = 0; i < members.length; i++) if (members[i].cat) used[mpCatKey_(members[i].cat)] = true;
  var cats = getCategoryMaster(), out = [];
  for (i = 0; i < cats.length; i++) {
    if (!cats[i].key) continue;
    if (used[mpCatKey_(cats[i].key)]) continue;
    out.push({ key: cats[i].key, block: cats[i].block || cats[i].label || cats[i].key });
  }
  return out;
}

// 誰も使っていない業種区分をマスタから消す。
// apply が false のときは「何を消すか」を返すだけ（画面で確認してもらうため）。
function tidyCategoryMaster(apply) {
  try {
    var master = getMemberMaster(), members = master.members || [];
    var drop = unusedCategoryRows_(members);
    if (!drop.length) return { ok: true, message: '使われていない業種区分はありません。', removed: [] };
    var names = drop.map(function (r) { return r.block + (r.block === r.key ? '' : '（' + r.key + '）'); });
    if (!apply) {
      return { ok: true, preview: true, removed: names,
               message: '次の ' + drop.length + ' 件を消します:\n' + names.join('\n') };
    }
    var dropKey = {};
    for (var d = 0; d < drop.length; d++) dropKey[drop[d].key] = true;
    var cats = getCategoryMaster(), keep = [];
    for (var i = 0; i < cats.length; i++) if (!dropKey[cats[i].key]) keep.push(cats[i]);
    var res = saveCategoryMaster(keep);
    if (!res.ok) return res;
    console.log('[MPRESEN] 業種区分を整理: ' + names.join(' / '));
    return { ok: true, removed: names,
             message: '✅ 使われていない業種区分を ' + drop.length + ' 件消しました:\n' + names.join('\n') };
  } catch (e) {
    console.error('[MPRESEN] ' + (e && e.stack ? e.stack : e));
    return { ok: false, message: '整理に失敗しました: ' + (e && e.message ? e.message : e) };
  }
}

// 写真をテンプレートの中に入れて、そのパスと大きさを返す。
// 同じ人は扉ページと個人ページの2回出てくるので、1枚だけ入れて使い回す。
function mpAddPhoto_(map, cache, name) {
  var key = normName_(name);
  if (key in cache.by) return cache.by[key];
  var id = key ? findPhotoIdForName_(name) : '';
  if (!id) { cache.by[key] = null; return null; }
  // 写真の索引にあるのにファイルを開けない（ドライブで消した・入れ替えた・その写真を見る権限が無い）ときは、
  // その方だけ写真なしにする（以前は1枚開けないだけで、スライド全体が作れなくなっていた）
  var blob, stamp = '';
  try {
    var file = DriveApp.getFileById(id);
    blob = file.getBlob();
    try { stamp = String(file.getLastUpdated().getTime()); } catch (e) {}
  }
  catch (e) {
    console.warn('[MPRESEN] 写真のファイルを開けませんでした: ' + name + ' ' + (e && e.message ? e.message : e));
    cache.gone = cache.gone || [];
    if (cache.gone.indexOf(String(name)) < 0) cache.gone.push(String(name));
    cache.by[key] = null;
    return null;
  }
  cache.opened = (cache.opened || 0) + 1;
  var ext = String(blob.getContentType() || '').toLowerCase().indexOf('png') >= 0 ? 'png' : 'jpeg';

  // 写真の縦横比は、切り抜き（srcRect）を決めるのに要る。
  // 大きさはファイル先頭のヘッダーだけで分かるが、それを読むには一度バイト列に
  // 展開することになる。何十人ぶんも抱えるとメモリが足りなくなるので、
  //  ・読み終えたバイト列はすぐ捨て、zipには元のBlobをそのまま入れる
  //  ・一度測った大きさは覚えておき、次からはバイト列を触らない
  // 控えは写真の版ごと（同じファイル名で入れ直すとファイルIDは同じまま中身が変わる。版を入れないと、
  // 縦横比の違う写真に入れ替えたとき、前の写真の大きさで最大6時間切り抜いていた）
  var size = null, ck = 'mpsize_' + id + (stamp ? '_' + stamp : ''), cs = null;
  try { cs = CacheService.getScriptCache(); } catch (e) {}
  if (cs) { try { var hit = cs.get(ck); if (hit) size = JSON.parse(hit); } catch (e) {} }
  if (!size) {
    try { size = imageSizeOf_(blob.getBytes()); } catch (e) {}
    if (size && cs) { try { cs.put(ck, JSON.stringify(size), 21600); } catch (e) {} }
  }
  // 画像の名前は、すでにある画像と重ならないものにする。
  // 重なると後から入れた写真で上書きされ、別の方のページの写真が入れ替わってしまう。
  cache.seq++;
  var n = cache.seq, path = 'ppt/media/mpphoto' + n + '.' + ext;
  while (map[path]) path = 'ppt/media/mpphoto' + (++n) + '.' + ext;
  cache.seq = n;
  map[path] = blob.setName(path);
  cache.by[key] = { path: path, width: size ? size.width : 0, height: size ? size.height : 0 };
  return cache.by[key];
}

// 関係ファイルから1件消す
function mpRemoveRel_(relsXml, rId) {
  return relsXml.replace(new RegExp('<Relationship\\b[^>]*\\bId="' + rId + '"[^>]*/>'), '');
}

// 写真を差し替える（無い人は写真の枠ごと消す）
function mpApplyPhoto_(xml, rels, def, photo) {
  if (!photo) return { xml: removeShape_(xml, def.photo), rels: mpRemoveRel_(rels, def.photoRid) };
  var box = readShapeGeomEmu_(xml, def.photo);
  if (box && photo.width && photo.height) {
    xml = setSrcRectInPic_(xml, def.photo, coverCrop_(photo.width, photo.height, box.cx, box.cy));
  }
  return { xml: xml, rels: retargetRel_(rels, def.photoRid, '../media/' + photo.path.replace('ppt/media/', '')) };
}

// 業種区分の扉ページ（一覧の表つき）。1秒で次のページへ進む（MP_OVERVIEW_ADVANCE_MS_）。
// ただし、ウィークリープレゼンの最初の扉ページ（item.first）は自動で進めない（クリックで最初の方のページへ）
function mpOverviewSlide_(tplXml, tplRels, item, photo) {
  // 最初の扉ページも、一覧の出る動きはすぐ始める（1回のクリックで最初の方のページへ進むように）
  var xml = item.first ? mpNoAutoAdvance_(mpStartAnimNow_(tplXml)) : mpAutoAdvance_(tplXml, MP_OVERVIEW_ADVANCE_MS_);
  xml = setParagraphsInShape_(xml, MP_OVERVIEW_.title, [item.block]);
  xml = setParagraphsInShape_(xml, MP_OVERVIEW_.nextName, [item.nextName || '']);
  for (var r = 0; r < MP_ROWS_PER_OVERVIEW_; r++) {
    var row = (item.rows || [])[r] || { title: '', name: '' };
    xml = setTableCellText_(xml, MP_OVERVIEW_.table, r + 1, 0, row.title || '');
    xml = setTableCellText_(xml, MP_OVERVIEW_.table, r + 1, 1, row.name || '');
  }
  return mpApplyPhoto_(xml, tplRels, MP_OVERVIEW_, photo);
}

// 個人ページ
function mpIndividualSlide_(tplXml, tplRels, item, photo, size) {
  var xml = tplXml;
  item = presenterOneLine_(item);
  xml = setParagraphsInShape_(xml, MP_INDIVIDUAL_.nameBox, [item.name || '']);

  // 会社名：行の分け方・文字の大きさ・枠の大きさは、すべて画面側で決めてある
  // （slides_layout.html の layoutCompany。行の分け方は company_break.js の CB_ で、ほかの出力と同じ切れ目）。
  // 1行を1段落にして、そのまま入れる。
  // 自動調整は切る：雛形に「はみ出すときは縮小」（normAutofit の fontScale）が残っていると、PowerPoint はその割合で
  // 決めた大きさをさらに縮め、LibreOffice などは自分で縮め直す。枠の高さは画面が行数から出しているので、切っても文字は収まる。
  // 折り返し（wrap）は雛形のまま：行の幅は少し広めに見積もってあるので折り返さない。万一ほかの書体で入りきらなくても、
  // 枠の外へ字が出るより、折り返して見える方がよいため
  xml = setParagraphsInShape_(xml, MP_INDIVIDUAL_.company, item.companyLines || ['']);
  xml = setShapeGeomEmu_(xml, MP_INDIVIDUAL_.company,
    item.companyGeom || (item.companyTall ? MP_COMPANY_TALL_ : MP_COMPANY_DEFAULT_));
  xml = noAutofitInShape_(xml, MP_INDIVIDUAL_.company);
  if (item.companyPt) xml = setFontSizeInShape_(xml, MP_INDIVIDUAL_.company, item.companyPt);

  // カテゴリー：会社名の枠の真下に置く。
  // 会社名が3行になると、2行ぶんの決め打ちでは文字が重なってしまうため、
  // 画面側が実際の行数と文字の大きさから出した位置を使う。
  var own = mpOwnLayout_(tplXml), cg = own ? readShapeGeomEmu_(tplXml, MP_INDIVIDUAL_.category) : null;
  xml = setShapeGeomEmu_(xml, MP_INDIVIDUAL_.category,
    { x: cg ? cg.x : MP_CATEGORY_X_, cx: cg ? cg.cx : MP_CATEGORY_CX_,
      y: item.categoryTop || (cg ? cg.y : (item.companyTall ? MP_CATEGORY_TOP_LOW_ : MP_CATEGORY_TOP_)) });
  xml = setBodyAnchorInShape_(xml, MP_INDIVIDUAL_.category, 't');
  xml = noAutofitInShape_(xml, MP_INDIVIDUAL_.category);
  // 画面で広げた幅で組んだときは、枠もその幅に（左右に広げて、長いカテゴリーも1行に入りやすく）
  if (item.categoryWide && item.categoryWide.cx) xml = setShapeGeomEmu_(xml, MP_INDIVIDUAL_.category, { x: item.categoryWide.x, cx: item.categoryWide.cx });
  xml = setParagraphsInShape_(xml, MP_INDIVIDUAL_.category, item.categoryLines || ['']);
  if (item.categoryPt) xml = setFontSizeInShape_(xml, MP_INDIVIDUAL_.category, item.categoryPt);
  if (item.categoryTight) xml = setLineSpacingInShape_(xml, MP_INDIVIDUAL_.category, 85);
  // 1行に収めたカテゴリーは、PowerPoint が折り返さないようにする
  if (item.categoryNoWrap) xml = setNoWrapInShape_(xml, MP_INDIVIDUAL_.category);

  // 秒数（チャプターの設定。スタートアッププレゼンの方は長い）がテンプレートと違うときは、
  // カウントダウンごと作り直す。同じならテンプレートのまま使う（カウントダウンの無いテンプレートも、そのまま）
  var nowSec = item.countdownSec ? mpCountdownSeconds_(xml) : 0;
  if (nowSec && item.countdownSec !== nowSec) xml = mpSetCountdown_(xml, item.countdownSec);
  if (item.auto) xml = mpAdvanceAfterCountdown_(xml, item.countdownSec);
  // 2行になったカテゴリーが、カウントダウンの白い箱の陰に隠れないように（カウントダウンを作り直したあとで）
  xml = fitPresenterCategory_(xml, MP_INDIVIDUAL_.category, size && size.W, size && size.H);

  if (item.nextName) {
    xml = setParagraphsInShape_(xml, MP_INDIVIDUAL_.nextName, [item.nextName]);
  } else {
    xml = removeShape_(xml, MP_INDIVIDUAL_.nextName);
    xml = removeShape_(xml, MP_INDIVIDUAL_.nextLabel);
  }
  return mpApplyPhoto_(xml, tplRels, MP_INDIVIDUAL_, photo);
}

// 枠の寸法をテンプレートから採るか。公式ファイルから作った雛形は、会社名の図形の名前が
// 「Member Company」（official_build_srv.js）。それ以外（Activeチャプターの雛形）は、元ツールの寸法で組む
function mpOwnLayout_(xml) {
  var r = findShapeRange_(xml, MP_INDIVIDUAL_.company);
  return !!r && /<p:cNvPr\b[^>]*\sname="Member Company"/.test(xml.substring(r.start, r.end));
}

// テンプレートの個人ページの、会社名・カテゴリーの枠と文字の大きさ（画面の組版に渡す）。
// 元ツールの寸法で組むテンプレートなら null
function mpLayoutBoxes_(map) {
  var iv = mpFindModelSlide_(map, [MP_INDIVIDUAL_.photo, MP_INDIVIDUAL_.nameBox, MP_INDIVIDUAL_.company,
                                   MP_INDIVIDUAL_.category, MP_INDIVIDUAL_.nextName, MP_INDIVIDUAL_.nextLabel]);
  if (!iv || !mpOwnLayout_(iv.xml)) return null;
  var szm = (xmlOf_(map, 'ppt/presentation.xml') || '').match(/<p:sldSz\s+cx="(\d+)"/);
  return presenterBoxesOf_(iv.xml, MP_INDIVIDUAL_.company, MP_INDIVIDUAL_.category, szm ? parseInt(szm[1], 10) : 12192000);
}

// ページに入れる氏名・会社名・カテゴリーの行から、名簿の改行などを外す（画面の古い版から来たときのため）
function presenterOneLine_(item) {
  var o = {}, k;
  for (k in item) o[k] = item[k];
  o.name = slideOneLine_(item.name);
  ['companyLines', 'categoryLines'].forEach(function (key) {
    if (item[key]) o[key] = item[key].map(slideOneLine_);
  });
  return o;
}
// 名簿の文字の中の改行・タブなどを外して1行にする（英数字どうしのあいだの改行だけ空白に）。
// 改行がそのままスライドに入ると、画面で決めた行数より増え、枠の外にはみ出して見えなくなることがあった
function slideOneLine_(s) {
  var t = String(s == null ? '' : s);
  return t.replace(/[ \t\u3000]*[\r\n\u000B\u000C\u0085\u2028\u2029]+[ \t\u3000]*/g, function (m, at) {
    return /[A-Za-z0-9]/.test(t.charAt(at - 1)) && /[A-Za-z0-9]/.test(t.charAt(at + m.length)) ? ' ' : '';
  }).replace(/\t/g, ' ').trim();
}

// === カテゴリーの枠を、行数に合わせて見えるところに収める（メンバーのページ・リファーラル発表）===
// 1行のカテゴリーは雛形どおり（32pt。下のカウントダウンの数字の箱に枠が少しかかっても、数字には重ならず見えていた）。
// 2行のときだけ、2行目が見えるようにする：
//   ・カテゴリーを前面に出す（カウントダウンの白い箱が上に重なると、2行目が隠れて見えなかった）。
//     前面に出すので、白い箱の上の余白にはかかってよい。かかってはいけないのは数字の字そのもの（pcDigitTop_）
//   ・数字にかかるなら、そのぶんカウントダウンを下げる（その下の「次の発表者」の帯・ページの下端まで）
//   ・まだかかるなら、数字の箱の上側を縮めて、数字をもう少し下げる（箱の下端はそのまま。箱は数字の字が隠れる高さより低くしない）
//   ・それでも足りないとき・色の帯の下端や下の文字に届くときだけ、少し小さくする（24ptまで。それより小さくなるなら1行に）
// 以前（2026-10-06c）は、カウントダウンの箱を「下の図形」と見て、1行のカテゴリーまで小さくしていた。
// 2026-10-06d〜e は、白い箱の上端より下へ出さないようにしていたため、会社名も2行の方（カテゴリーが下がる）は 24pt 前後まで小さくなっていた
var PC_LINE_EMU_ = 12700 * 1.213, PC_PAD_EMU_ = 91440, PC_GAP_EMU_ = 25400, PC_MIN_TWO_PT_ = 24;
// 数字の字の上端・下端は、文字の大きさ（1em）に対する割合で多めに見積もる（真ん中寄せの1行の箱の、行の真ん中から）。
// 書体によって違う（Arial 上 0.37・下 0.35／メイリオ系 上 0.31・下 0.42／Impact 上 0.39）ので、どれよりも外側に。
// 数字の箱を縮めるときは、上下 0.45em ずつ（0.9em）より低くしない（上の箱の白で、下の箱の数字を隠しきるため）
var PC_DIGIT_UP_ = 0.42, PC_DIGIT_BOX_ = 0.9;
function fitPresenterCategory_(xml, catId, W, H) {
  var g = readShapeGeomEmu_(xml, catId), r = findShapeRange_(xml, catId);
  if (!g || !r) return xml;
  W = W || 12192000; H = H || 6858000;
  var seg = xml.substring(r.start, r.end);
  var lines = findTagRanges_(seg, 'a:p').map(function (p) { return pcText_(seg.substring(p.start, p.end)); })
    .filter(function (t) { return t.trim(); });
  if (!lines.length) return xml;
  var pt = 0, m, re = /<a:(?:rPr|endParaRPr)\b[^>]*\ssz="(\d+)"/g;
  while ((m = re.exec(seg)) !== null) pt = Math.max(pt, +m[1] / 100);
  pt = pt || 32;
  var spc = /<a:lnSpc>\s*<a:spcPct val="(\d+)"/.exec(seg), sp = spc ? +spc[1] / 100000 : 1;
  var need = function (n, p) { return PC_PAD_EMU_ + n * p * PC_LINE_EMU_ * (n > 1 ? sp : 1); };
  var n = lines.length;
  xml = pcNoClip_(xml, catId);
  if (n === 1) return need(1, pt) > g.cy ? setShapeGeomEmu_(xml, catId, { cy: Math.round(need(1, pt)) }) : xml;

  xml = pcToFront_(xml, catId);
  // カウントダウンの数字の箱（カテゴリーと横に重なるもの）。カテゴリーの下端は、数字の字の上端（の少し上）まで。
  // 1行のときの下端までは、いつでもかかっていてよい（雛形どおり）
  var cds = pcCountdowns_(xml), cdIds = {}, bottomN = g.y + need(n, pt), allowed = Infinity;
  cds.forEach(function (c) { cdIds[c.id] = true; c.text = pcDigitText_(xml, c.id); });
  var cdOver = cds.filter(function (c) { return pcOverlapX_(c, g) > 0.2; });
  if (cdOver.length) {
    // 雛形の1行のカテゴリーは数字にかかっていない（見えていた）ので、1行のときの下端までは、いつでもよい
    var top = Math.min.apply(null, cdOver.map(function (c) { return pcDigitTop_(c); }));
    allowed = Math.max(top - PC_GAP_EMU_, g.y + need(1, pt));
    var dy = bottomN - allowed;
    if (dy > 0) {
      // ① カウントダウン（全部の箱）を下げる。数字も同じだけ下がる
      var cdBottom = Math.max.apply(null, cds.map(function (c) { return c.y + c.cy; }));
      var room = pcRoomBelow_(xml, cds, cdIds, catId, W, H) - cdBottom;
      var move = Math.max(0, Math.min(dy, room));
      if (move > 0) cds.forEach(function (c) { c.y += move; xml = setShapeGeomEmu_(xml, c.id, { y: Math.round(c.y) }); });
      // ② まだかかるなら、箱の上側を縮める（下端はそのまま）。真ん中寄せの数字は縮めた半分、上寄せの数字は縮めたぶん下がる
      //    （下寄せの数字は下がらないので縮めない）。重ねた箱は同じ形のまま。字が小さくならないよう、自動で縮める設定は外す
      var t0 = cdOver[0].text, per = t0.anchor === 'ctr' ? 2 : (t0.anchor === 'b' ? 0 : 1), cut = 0;
      if (dy > move && per) {
        cut = Math.min.apply(null, cds.map(function (c) {
          return c.cy - (c.text.anchor === 'ctr' ? PC_DIGIT_BOX_ * c.text.em : c.text.tIns + 1.15 * c.text.em);
        }));
        cut = Math.max(0, Math.min((dy - move) * per, cut));
        if (cut > 0) cds.forEach(function (c) {
          c.y += cut; c.cy -= cut;
          xml = noAutofitInShape_(setShapeGeomEmu_(xml, c.id, { y: Math.round(c.y), cy: Math.round(c.cy) }), c.id);
        });
      }
      allowed += move + (per ? cut / per : 0);
    }
  }
  var other = presenterLimitBelow_(xml, catId, g, W, H, cdIds), limit = Math.min(allowed, other);
  if (bottomN <= limit) return setShapeGeomEmu_(xml, catId, { cy: Math.round(need(n, pt)) });
  // 入らない：同じ行のまま少し小さく（24ptまで）。それより小さくなるなら、1行にして入る大きさ（大きい方）。
  // 1行なら、カウントダウンの箱にはかかってよい（1行のときと同じ）。ほかの図形・帯には届かない大きさに
  var even = function (v) { return Math.floor(v / 2) * 2; };
  var ptA = Math.min(pt, even((limit - g.y - PC_PAD_EMU_) / (n * PC_LINE_EMU_ * sp)));
  var one = lines.join(''), wPt = Math.max(1, g.cx - 2 * 91440) / 12700;
  var ptB = Math.min(pt, even(wPt / (pcTextEm_(one) * 1.1)), even((other - g.y - PC_PAD_EMU_) / PC_LINE_EMU_));
  var useOne = ptA < PC_MIN_TWO_PT_ && ptB > ptA, to = Math.max(10, useOne ? ptB : ptA);
  if (useOne) {
    xml = setParagraphsInShape_(xml, catId, [one]);
    xml = setLineSpacingInShape_(xml, catId, 100);
  }
  xml = setFontSizeInShape_(xml, catId, to);
  return setShapeGeomEmu_(xml, catId, { cy: Math.round(need(useOne ? 1 : n, to)) });
}
// カウントダウンの数字の箱の文字の置き方（字の大きさ em・上下の余白・寄せ方。EMU）
function pcDigitText_(xml, id) {
  var r = findShapeRange_(xml, id), seg = r ? xml.substring(r.start, r.end) : '';
  var bp = (seg.match(/<a:bodyPr\b[^>]*>/) || [''])[0];
  var ins = function (k) { var m = bp.match(new RegExp('\\s' + k + '="(\\d+)"')); return m ? +m[1] : 45720; };
  var sz = 0, m, re = /<a:(?:rPr|endParaRPr|defRPr)\b[^>]*\ssz="(\d+)"/g;
  while ((m = re.exec(seg)) !== null) sz = Math.max(sz, +m[1]);
  return { anchor: (bp.match(/\sanchor="(\w+)"/) || [])[1] || 't', tIns: ins('tIns'), bIns: ins('bIns'), em: (sz ? sz / 100 : 18) * 12700 };
}
// 数字の字の上端（EMU。多めに＝高めに見積もる）。c … { y, cy, text: pcDigitText_ }
function pcDigitTop_(c) {
  var t = c.text;
  if (t.anchor === 'ctr') return c.y + t.tIns + (c.cy - t.tIns - t.bIns) / 2 - PC_DIGIT_UP_ * t.em;
  if (t.anchor === 'b') return c.y + c.cy - t.bIns - 1.3 * t.em;
  return c.y + t.tIns;
}
// カテゴリーの枠の下で、文字が届いてはいけないところ（EMU）：横に重なる下の図形の上端・カテゴリーが載っている
// 色の帯の下端・ページの下端のうち、いちばん上（少しすき間をあける）。skip の図形（カウントダウン）は見ない
function presenterLimitBelow_(xml, catId, g, W, H, skip) {
  var limit = H;
  pcShapes_(xml).forEach(function (s) {
    if (String(s.id) === String(catId) || s.tag === 'p:grpSp' || (skip && skip[s.id])) return;
    var seg = xml.substring(s.start, s.end);
    if (/<p:cNvPr\b[^>]*\shidden="1"/.test(seg)) return;
    if (s.acx >= W * 0.9 && s.acy >= H * 0.9) return;                                   // 背景いっぱいの図形
    if (pcOverlapX_({ x: s.ax, cx: s.acx }, g) <= 0.2) return;                          // 横に重ならない
    var text = s.tag === 'p:sp' && String(s.text || '').trim(), filled = s.tag === 'p:sp' && pcFilled_(seg);
    if (!(s.tag === 'p:pic' || s.tag === 'p:graphicFrame' || text || filled)) return;   // 見えない枠
    if (s.ay > g.y + PC_GAP_EMU_) limit = Math.min(limit, s.ay);
    else if ((s.tag === 'p:pic' || (!text && filled)) && s.ay + s.acy > g.y + PC_GAP_EMU_) {
      limit = Math.min(limit, s.ay + s.acy);                                            // 載っている色の帯・帯の絵
    }
  });
  return limit - PC_GAP_EMU_;
}
// 横の重なり（狭い方の幅に対する割合）
function pcOverlapX_(a, b) {
  var w = Math.min(a.x + a.cx, b.x + b.cx) - Math.max(a.x, b.x);
  return w > 0 ? w / Math.max(1, Math.min(a.cx, b.cx)) : 0;
}
// カウントダウンの数字の箱の位置 [{ id, x, y, cx, cy }]
function pcCountdowns_(xml) {
  return mpCountdownShapes_(xml).map(function (b) {
    var g = readShapeGeomEmu_(xml, b.id);
    return g ? { id: b.id, x: g.x, y: g.y, cx: g.cx, cy: g.cy } : null;
  }).filter(Boolean);
}
// カウントダウンを下げられるところ（EMU）：カウントダウンの下にある図形（「次の発表者」の帯など）の上端・ページの下端
function pcRoomBelow_(xml, cds, cdIds, catId, W, H) {
  var box = { x: Math.min.apply(null, cds.map(function (c) { return c.x; })), cx: 0 };
  box.cx = Math.max.apply(null, cds.map(function (c) { return c.x + c.cx; })) - box.x;
  var bottom = Math.max.apply(null, cds.map(function (c) { return c.y + c.cy; })), limit = H;
  pcShapes_(xml).forEach(function (s) {
    if (cdIds[s.id] || String(s.id) === String(catId) || s.tag === 'p:grpSp') return;
    if (/<p:cNvPr\b[^>]*\shidden="1"/.test(xml.substring(s.start, s.end))) return;
    if (s.acx >= W * 0.9 && s.acy >= H * 0.9) return;
    if (pcOverlapX_({ x: s.ax, cx: s.acx }, box) <= 0.2) return;
    if (s.ay >= bottom - PC_GAP_EMU_) limit = Math.min(limit, s.ay);
  });
  return limit - PC_GAP_EMU_;
}
// 図形を前面へ（ページの図形の並びのいちばん最後へ）。グループの中の図形は動かさない
function pcToFront_(xml, id) {
  var r = findShapeRange_(xml, id);
  if (!r) return xml;
  var depth = 0, re = /<(\/?)p:grpSp\b[^>]*>/g, m;
  while ((m = re.exec(xml)) !== null && m.index < r.start) depth += m[1] ? -1 : 1;
  if (depth > 0) return xml;
  var seg = xml.substring(r.start, r.end), rest = xml.substring(0, r.start) + xml.substring(r.end);
  var end = rest.lastIndexOf('</p:spTree>'), at = -1;
  if (end < 0) return xml;
  ['</p:sp>', '</p:pic>', '</p:grpSp>', '</p:graphicFrame>', '</p:cxnSp>', '</p:contentPart>', '</mc:AlternateContent>'].forEach(function (t) {
    var i = rest.lastIndexOf(t, end);
    if (i >= 0 && i + t.length > at) at = i + t.length;
  });
  return at < 0 ? xml : rest.substring(0, at) + seg + rest.substring(at);
}
// 図形に色が塗ってあるか（枠線だけ・塗りなしは塗っていない）。塗りの指定が無ければ、図形の書式（fillRef）で
function pcFilled_(seg) {
  var sp = (seg.match(/<p:spPr\b[\s\S]*?<\/p:spPr>/) || [''])[0].replace(/<a:ln\b[\s\S]*?<\/a:ln>/g, '');
  if (/<a:noFill\s*\/>/.test(sp)) return false;
  if (/<a:(solidFill|gradFill|blipFill|pattFill)\b/.test(sp)) return true;
  return /<a:fillRef\b[^>]*\sidx="[1-9]/.test(seg);
}
// ページの図形の一覧（グループの中は、ページの座標に直したもの）。役職のメンバー紹介の読み方を使う
function pcShapes_(xml) {
  if (typeof riShapes_ === 'function') return riShapes_(xml);
  var out = [];
  ['p:sp', 'p:pic', 'p:graphicFrame'].forEach(function (tag) {
    findTagRanges_(xml, tag).forEach(function (rg) {
      var seg = xml.substring(rg.start, rg.end), id = (seg.match(/<p:cNvPr\b[^>]*\sid="(\d+)"/) || [])[1];
      var off = seg.match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"\s*\/>/), ext = seg.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"\s*\/>/);
      if (!id || !off || !ext) return;
      out.push({ tag: tag, id: id, start: rg.start, end: rg.end, ax: +off[1], ay: +off[2], acx: +ext[1], acy: +ext[2],
                 text: tag === 'p:sp' ? pcText_(seg) : '' });
    });
  });
  return out;
}
// 文字（<a:t> をつないだもの）
function pcText_(xml) {
  var t = '', m, re = /<a:t(?=[\s>])[^>]*>([\s\S]*?)<\/a:t>/g;
  while ((m = re.exec(xml)) !== null) t += unescapeXml_(m[1]);
  return t;
}
function pcTextEm_(t) {
  var w = 0, s = String(t == null ? '' : t);
  for (var i = 0; i < s.length; i++) w += s.charAt(i) === ' ' ? 0.3 : (s.charCodeAt(i) < 0x2000 ? 0.55 : 1);
  return w;
}
// はみ出した文字を切る設定（vertOverflow="clip" など）を外す
function pcNoClip_(xml, id) {
  var r = findShapeRange_(xml, id);
  if (!r) return xml;
  var seg = xml.substring(r.start, r.end).replace(/<a:bodyPr\b[^>]*>/, function (tag) {
    return tag.replace(/\s(?:vertOverflow|horzOverflow)="[^"]*"/g, '');
  });
  return xml.substring(0, r.start) + seg + xml.substring(r.end);
}

// 会社名・カテゴリーの枠（EMU）と文字の大きさ（pt）→ 画面の setLayoutBoxes() に渡す形。
// 画面は枠の位置だけを使う（文字の大きさは、会社名44pt・カテゴリー32ptにそろえる。slides_layout.html）
// W … ページの幅（EMU）。渡したときは、【カテゴリー】を広げられる幅（categoryWide。presenterCategoryWide_）も返す
function presenterBoxesOf_(xml, companyId, categoryId, W) {
  var co = readShapeGeomEmu_(xml, companyId), ca = readShapeGeomEmu_(xml, categoryId);
  if (!co || !ca) return null;
  var wide = W ? presenterCategoryWide_(xml, categoryId, W) : null;
  var ptOf = function (id) {
    var r = findShapeRange_(xml, id), seg = r ? xml.substring(r.start, r.end) : '';
    var m = seg.match(/<a:rPr\b[^>]*\ssz="(\d+)"/) || seg.match(/<a:endParaRPr\b[^>]*\ssz="(\d+)"/);
    return m ? parseInt(m[1], 10) / 100 : 0;
  };
  return { companyDefault: co, categoryTop: ca.y, categoryWidth: ca.cx, companyPt: ptOf(companyId) || 44,
           categoryPt: ptOf(categoryId) || 44, categoryWide: wide };
}

// 【カテゴリー】の枠を、左右にどこまで広げられるか（{ x, cx } EMU。広げられなければ null）。
// 同じ高さにある図形（写真・写真の飾り・カウントダウンなど）の手前 PRESENTER_CAT_GAP_ まで、ページの端からも同じだけ離す。
// 文字がまん中寄せの枠は、まん中の位置を変えずに左右同じだけ。左寄せの枠は、左端はそのままで右へ（5%以上広がるときだけ）
var PRESENTER_CAT_GAP_ = 182880;                     // 0.2インチ
function presenterCategoryWide_(xml, categoryId, W) {
  var ca = readShapeGeomEmu_(xml, categoryId), r = findShapeRange_(xml, categoryId);
  if (!ca || !r || !W) return null;
  var seg = xml.substring(r.start, r.end), algn = ((seg.match(/<a:pPr\b[^>]*\salgn="(\w+)"/) || seg.match(/<a:lvl1pPr\b[^>]*\salgn="(\w+)"/) || [])[1]) || 'l';
  var c = ca.x + ca.cx / 2, left = PRESENTER_CAT_GAP_, right = W - PRESENTER_CAT_GAP_, m;
  var re = /<p:(sp|pic|grpSp)>[\s\S]*?<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"\s*\/>\s*<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/g;
  while ((m = re.exec(xml)) !== null) {
    if (m.index >= r.start && m.index < r.end) continue;          // カテゴリーの枠そのもの
    var x = +m[2], y = +m[3], cx = +m[4], cy = +m[5];
    if (y >= ca.y + ca.cy || y + cy <= ca.y) continue;            // 高さが重ならない
    if (x < c && x + cx > c) continue;                            // カテゴリーの後ろの大きな図形（背景など）
    if (x + cx <= c) left = Math.max(left, x + cx + PRESENTER_CAT_GAP_);
    else right = Math.min(right, x - PRESENTER_CAT_GAP_);
  }
  left = Math.min(left, ca.x); right = Math.max(right, ca.x + ca.cx);   // もとの枠より狭くはしない
  if (algn === 'ctr') {
    var half = Math.floor(Math.min(c - left, right - c));
    return half * 2 > ca.cx * 1.05 ? { x: Math.round(c - half), cx: half * 2 } : null;
  }
  if (algn === 'l' || algn === 'just' || algn === 'dist') return right - ca.x > ca.cx * 1.05 ? { x: ca.x, cx: right - ca.x } : null;
  return null;
}

// === カウントダウンと自動送り ===
//
// テンプレートのカウントダウンは、数字を書いた白い箱を重ねておき、
// 1秒ごとに上から1枚ずつ消して下の数字を見せる、という仕掛け。
//
// 自動で次のスライドへ進ませるには、次の3つが揃っている必要がある。
//   (1) カウントダウンがスライド表示と同時に始まること  … <p:cond delay="0"/>
//   (2) スライドに「○秒で次へ」が入っていること         … <p:transition advTm="…">
//   (3) スライドショーが保存済みのタイミングを使う設定   … <p:showPr useTimings="1">
// 元のテンプレートは3つとも噛み合っておらず（クリック待ち・0.4秒・タイミング無視）、
// とくに(3)が0のままだと(1)(2)を直しても絶対に自動で進まない。

// 「スライドショーの設定 ＞ 保存済みのタイミングを使用」を有効にする。
// プレゼンテーション全体の設定なので、スライドごとではなくここで1回だけ。
function mpUseTimingsOnly_(map, ours) {
  var mine = {}, i, p, n = 0;
  for (i = 0; i < (ours || []).length; i++) mine[ours[i]] = true;
  for (p in map) {
    if (!/^ppt\/slides\/slide\d+\.xml$/.test(p) || mine[p]) continue;
    var xml = xmlOf_(map, p);
    if (!xml || xml.indexOf('advTm="') < 0) continue;
    putXml_(map, p, mpNoAutoAdvance_(xml));
    n++;
  }
  mpUseTimings_(map);
  return n;
}

function mpUseTimings_(map) {
  var path = 'ppt/presProps.xml', xml = xmlOf_(map, path);
  if (!xml) return false;
  if (/<p:showPr\b[^>]*\buseTimings="1"/.test(xml)) return true;
  if (/<p:showPr\b[^>]*\buseTimings="0"/.test(xml)) {
    putXml_(map, path, xml.replace(/(<p:showPr\b[^>]*\buseTimings=")0(")/, '$11$2'));
    return true;
  }
  if (/<p:showPr\b/.test(xml)) {
    putXml_(map, path, xml.replace(/<p:showPr\b/, '<p:showPr useTimings="1"'));
    return true;
  }
  return false;
}

// 自動送りを外す（クリックで次へ進む）。
// 「保存済みのタイミングを使用」がファイル全体で有効になっていても、このページは止まる。
// 「クリック時」を外してある（advClick="0"）ページは、それも戻す（時間で進むのを外すと、クリックでも進めなくなるため）
function mpNoAutoAdvance_(xml) {
  return xml.replace(/\sadvTm="\d+"/g, '').replace(/(<p:transition\b[^>]*?)\sadvClick="(?:0|false)"/g, '$1');
}

// 開始条件（クリック待ち → すぐ開始）。直すのはメインの順番の最初のまとまりだけ。
// 動画・音声の登録（p:video・p:audio）も delay="indefinite" を持つが、そちらに触ると再生の仕方が変わる。
function mpStartAnimNow_(xml) {
  var main = xml.indexOf('nodeType="mainSeq"');
  if (main >= 0) {
    var cs = xml.indexOf('<p:stCondLst>', main), ce = cs < 0 ? -1 : xml.indexOf('</p:stCondLst>', cs);
    if (ce > cs && /delay="indefinite"/.test(xml.substring(cs, ce))) {
      xml = xml.substring(0, cs) + '<p:stCondLst><p:cond delay="0"/>' + xml.substring(ce);
    }
  }
  return xml;
}

function mpAutoAdvance_(xml, ms) {
  xml = mpStartAnimNow_(xml);

  // 自動で次へ進む時間
  if (/advTm="\d+"/.test(xml)) {
    xml = xml.replace(/advTm="\d+"/g, 'advTm="' + ms + '"');
  } else if (/<p:transition\b/.test(xml)) {
    xml = xml.replace(/<p:transition\b([^>]*?)(\/?)>/g, '<p:transition$1 advTm="' + ms + '"$2>');
  } else {
    // 画面切り替えの無いページには、自動で進むだけの切り替えを足す。
    // 置き場所は決まっていて、<p:clrMapOvr>（無ければ <p:cSld>）の直後、<p:timing> より前。
    var tr = '<p:transition advTm="' + ms + '"/>';
    if (xml.indexOf('</p:clrMapOvr>') >= 0) xml = xml.replace('</p:clrMapOvr>', '</p:clrMapOvr>' + tr);
    else xml = xml.replace('</p:cSld>', '</p:cSld>' + tr);
  }
  return xml;
}

// カウントダウンが終わって1秒おいたら、次のスライドへ進むようにする。
// 終わる時刻は秒数からではなく、アニメーションの指示から読む
// （卵時計の動画が流れてからカウントダウンが始まる雛形もあるため）。読めなければ sec 秒で終わるとみなす
function mpAdvanceAfterCountdown_(xml, sec) {
  var end = mpCountdownEndMs_(xml);
  return mpAutoAdvance_(xml, (end || (sec || 30) * 1000) + 1000);
}

// --- 長さの違うカウントダウンを作る（スタートアッププレゼンなど）---
// テンプレートに入っている秒数と違うときは、数字の箱とアニメーションを作り直す。
// 書式は見本の箱からそのまま引き継ぐ。

// 表示する文字。60秒以上なら「2:30」のような分:秒にする。
function mpCountdownLabels_(sec) {
  var out = [];
  for (var t = sec; t >= 0; t--) {
    out.push(sec >= 60 ? (Math.floor(t / 60) + ':' + (t % 60 < 10 ? '0' : '') + (t % 60)) : String(t));
  }
  return out;
}

// Arial Black での文字の幅（全角を1とした目安）。箱に収まる大きさを決めるのに使う。
function mpTextEm_(s) {
  var w = 0;
  for (var i = 0; i < s.length; i++) w += (s.charAt(i) === ':') ? 0.3335 : 0.6665;
  return w;
}

// スライド上の「カウントダウンの数字の箱」を集める。
// アニメーションの対象になっている図形と、それと同じ大きさの図形（最後に残る0）が対象。
function mpCountdownShapes_(xml) {
  var anim = {}, m, re = /<p:spTgt spid="(\d+)"\/>/g;
  while ((m = re.exec(xml)) !== null) anim[m[1]] = true;
  var ranges = findTagRanges_(xml, 'p:sp'), all = [], sizes = {}, i;
  for (i = 0; i < ranges.length; i++) {
    var seg = xml.substring(ranges[i].start, ranges[i].end);
    var id = (seg.match(/<p:cNvPr[^>]*\sid="(\d+)"/) || [])[1];
    var num = mpCountdownNum_((seg.match(/<a:t>[^<]*<\/a:t>/g) || []).join('').replace(/<[^>]+>/g, ''));
    var ext = seg.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"\s*\/>/);
    if (!id || isNaN(num) || !ext) continue;
    var key = ext[1] + 'x' + ext[2];
    all.push({ id: id, num: num, start: ranges[i].start, end: ranges[i].end,
               xml: seg, key: key, cx: parseInt(ext[1], 10), animated: !!anim[id] });
    if (anim[id]) sizes[key] = true;
  }
  var out = [];
  for (i = 0; i < all.length; i++) if (all[i].animated || sizes[all[i].key]) out.push(all[i]);
  return out;
}

// 数字の箱の文字 → 残りの秒数。「30」→ 30、「2:30」→ 150（60秒以上は分:秒で書いてある）。数字でなければ NaN
function mpCountdownNum_(t) {
  var m = /^\s*(\d+)(?::([0-5]\d))?\s*$/.exec(t || '');
  if (!m) return NaN;
  return m[2] === undefined ? parseInt(m[1], 10) : parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
}

// 数字の箱を1枚作る。見本の書式をそのまま使い、文字・色・大きさだけ変える。
function mpNumberBox_(model, id, text, color, sizePt) {
  return model
    .replace(/<p:cNvPr id="\d+" name="[^"]*"/, '<p:cNvPr id="' + id + '" name="Count ' + id + '"')
    .replace(/<a:extLst>[\s\S]*?<\/a:extLst>/, '')                 // 図形固有の識別子は引き継がない
    .replace(/<a:srgbClr val="[0-9A-Fa-f]{6}"\/>/, '<a:srgbClr val="' + color + '"/>')
    .replace(/(<a:rPr\b[^>]*?)\ssz="\d+"/, '$1 sz="' + Math.round(sizePt * 100) + '"')
    .replace(/<a:t>[^<]*<\/a:t>/, function () { return '<a:t>' + escapeXml_(text) + '</a:t>'; });
}

// 1秒ごとに1枚ずつ消していくアニメーション。テンプレートと同じ形で組み立てる。
// clickStart が true なら、カウントダウンはクリックで始まる（元のテンプレートと同じ動き）。
function mpCountdownTiming_(spids, clickStart) {
  var steps = '', id = 4, i;
  for (i = 0; i < spids.length; i++) {
    var a = id++, b = id++, c = id++;
    steps += '<p:par><p:cTn id="' + a + '" fill="hold"><p:stCondLst><p:cond delay="' + (i * 1000)
           + '"/></p:stCondLst><p:childTnLst>'
           + '<p:par><p:cTn id="' + b + '" presetID="1" presetClass="exit" presetSubtype="0"'
           + ' fill="hold" grpId="0" nodeType="afterEffect">'
           + '<p:stCondLst><p:cond delay="1000"/></p:stCondLst><p:childTnLst>'
           + '<p:set><p:cBhvr><p:cTn id="' + c + '" dur="1" fill="hold">'
           + '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
           + '<p:tgtEl><p:spTgt spid="' + spids[i] + '"/></p:tgtEl>'
           + '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
           + '<p:to><p:strVal val="hidden"/></p:to></p:set>'
           + '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>';
  }
  var bld = '';
  for (i = 0; i < spids.length; i++) bld += '<p:bldP spid="' + spids[i] + '" grpId="0" animBg="1"/>';
  return '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
       + '<p:childTnLst><p:seq concurrent="1" nextAc="seek">'
       + '<p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
       + '<p:par><p:cTn id="3" fill="hold"><p:stCondLst>'
       + (clickStart ? '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>'
                     : '<p:cond delay="0"/>')
       + '</p:stCondLst>'
       + '<p:childTnLst>' + steps + '</p:childTnLst></p:cTn></p:par>'
       + '</p:childTnLst></p:cTn>'
       + '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
       + '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
       + '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
       + '<p:bldLst>' + bld + '</p:bldLst></p:timing>';
}

// カウントダウンを指定の秒数で作り直す
function mpSetCountdown_(xml, sec, clickStart) {
  var boxes = mpCountdownShapes_(xml);
  if (boxes.length < 5) {
    throw new Error('テンプレートにカウントダウンの数字が見つかりません（' + boxes.length + '枚）。');
  }
  boxes.sort(function (a, b) { return a.num - b.num; });
  var model = boxes[boxes.length - 1], base = model.xml;

  var labels = mpCountdownLabels_(sec), n = labels.length;
  // 文字数が増えるぶん、箱に収まる大きさまで小さくする（「2:30」は4文字）
  var pt = 96, m = base.match(/<a:rPr\b[^>]*?\ssz="(\d+)"/);
  if (m) pt = parseInt(m[1], 10) / 100;
  var usable = (model.cx - 91440 * 2) / 12700;                 // 左右の余白を引いた幅(pt)
  var fit = Math.floor(usable / mpTextEm_(labels[0]) * 0.95);
  if (fit < pt) pt = Math.max(fit, 24);

  // 色は見本から拾う。すべて同じ色のテンプレート（リファーラル発表など）では
  // その色をそのまま使い、30秒のように色分けされていれば残り10秒から赤にする。
  var colors = {}, ci;
  for (ci = 0; ci < boxes.length; ci++) {
    var cm = boxes[ci].xml.match(/<a:srgbClr val="([0-9A-Fa-f]{6})"\/>/);
    if (cm) colors[cm[1].toUpperCase()] = true;
  }
  var only = null, cn = 0;
  for (var ck in colors) { only = ck; cn++; }
  var COL_NEAR = (cn === 1) ? only : 'CF2030', COL_FAR = (cn === 1) ? only : '64666A';

  var maxId = 0, mm, reId = /<p:cNvPr[^>]*\sid="(\d+)"/g;
  while ((mm = reId.exec(xml)) !== null) maxId = Math.max(maxId, parseInt(mm[1], 10));

  // 文書順は「残り0秒」が一番奥、「残り最大」が一番手前。手前から順に消していく。
  var ids = [], shapes = '';
  for (var d = 0; d < n; d++) {
    var id = ++maxId;
    ids[d] = id;
    shapes += mpNumberBox_(base, id, labels[n - 1 - d], d <= 10 ? COL_NEAR : COL_FAR, pt);
  }
  var spids = [];
  for (var r = sec; r >= 1; r--) spids.push(ids[r]);

  boxes.sort(function (a, b) { return a.start - b.start; });
  var at = boxes[0].start, out = xml;
  for (var i = boxes.length - 1; i >= 0; i--) out = out.substring(0, boxes[i].start) + out.substring(boxes[i].end);
  out = out.substring(0, at) + shapes + out.substring(at);

  // 数字の箱を消す指示だけを作り直す。ほかの指示（ベルの音・卵時計の動画など）は残す
  var olds = boxes.map(function (b) { return b.id; });
  var timing = mpRebuildTiming_(out, olds, spids, clickStart);
  if (/<p:timing>/.test(out)) out = out.replace(/<p:timing>[\s\S]*?<\/p:timing>/, timing);
  else out = out.replace('</p:sld>', timing + '</p:sld>');
  return out;
}

// いまのカウントダウンの秒数（数字の箱の最大の数）。見つからなければ 0
function mpCountdownSeconds_(xml) {
  var boxes = mpCountdownShapes_(xml), max = 0;
  if (boxes.length < 5) return 0;
  for (var i = 0; i < boxes.length; i++) max = Math.max(max, boxes[i].num);
  return max;
}

// カウントダウンの最後の数字が消える時刻（カウントダウンのまとまりが始まってから ms）。見つからなければ 0
function mpCountdownEndMs_(xml) {
  var boxes = mpCountdownShapes_(xml), ts = xml.indexOf('<p:timing>');
  if (boxes.length < 5 || ts < 0) return 0;
  var p = mpParseTiming_(xml.substring(ts, xml.indexOf('</p:timing>', ts) + 11), boxes.map(function (b) { return b.id; }));
  return p && p.cd ? p.cd.end : 0;
}

// === アニメーションの指示（p:timing）を、音を残したまま作り直す ===
// カウントダウンの秒数を変えるとき、消すのは「数字の箱を1枚ずつ消す指示」だけ。
// それ以外（最後に鳴るベル・最初に流れる卵時計の動画・動画のクリックでの一時停止・
// 動画と音声の登録 p:video / p:audio など）は残す。残さないと音が鳴らなくなる。
//   ・カウントダウンより前の指示 … 同じ時刻のまま（卵時計の動画のあとにカウントダウンが始まる）
//   ・カウントダウンより後の指示 … 新しいカウントダウンの最後から、元と同じ間隔
//   ・カウントダウンの途中の指示 … 同じ時刻のまま
// olds … 消した数字の箱のID、spids … 新しい数字の箱を消す順のID
// clickStart … true: クリックで始める、false: すぐ始める、undefined: 元の雛形のまま
function mpRebuildTiming_(slideXml, olds, spids, clickStart) {
  var ts = slideXml.indexOf('<p:timing>');
  var parsed = ts < 0 ? null : mpParseTiming_(slideXml.substring(ts, slideXml.indexOf('</p:timing>', ts) + 11), olds);
  if (!parsed || !parsed.cd) {
    // 元の指示が読めない・カウントダウンの指示が無い … 新しく作る（動画・音声の登録だけは残す）
    var fresh = mpCountdownTiming_(spids, clickStart === undefined ? false : clickStart);
    if (parsed && parsed.others.length) {
      fresh = fresh.replace('</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>',
        '</p:seq>' + parsed.others.map(mpTokenIds_).join('') + '</p:childTnLst></p:cTn></p:par></p:tnLst>');
      fresh = mpRenumberTiming_(fresh, {});
    }
    return fresh;
  }
  var cd = parsed.cd, first = cd.first, last = cd.last, n = spids.length;
  var newLast = first + (n - 1) * 1000, steps = [], k = 3;          // N1〜N3 は下の root・mainSeq・まとまりで使う
  var tok = function () { return 'N' + (++k); };
  for (var i = 0; i < cd.keep.length; i++) {
    var e = cd.keep[i], d = e.delay;
    if (d > last) d = newLast + (d - last);
    steps.push({ delay: d, order: i, xml: '<p:par><p:cTn id="' + tok() + '" fill="hold"><p:stCondLst><p:cond delay="' + d
      + '"/></p:stCondLst><p:childTnLst>' + mpTokenIds_(e.xml) + '</p:childTnLst></p:cTn></p:par>' });
  }
  for (var j = 0; j < n; j++) {
    var a = tok(), b = tok(), c = tok();
    steps.push({ delay: first + j * 1000, order: 100000 + j, xml:
      '<p:par><p:cTn id="' + a + '" fill="hold"><p:stCondLst><p:cond delay="' + (first + j * 1000) + '"/></p:stCondLst><p:childTnLst>'
      + '<p:par><p:cTn id="' + b + '" presetID="1" presetClass="exit" presetSubtype="0" fill="hold" grpId="0" nodeType="afterEffect">'
      + '<p:stCondLst><p:cond delay="1000"/></p:stCondLst><p:childTnLst>'
      + '<p:set><p:cBhvr><p:cTn id="' + c + '" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
      + '<p:tgtEl><p:spTgt spid="' + spids[j] + '"/></p:tgtEl>'
      + '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
      + '<p:to><p:strVal val="hidden"/></p:to></p:set>'
      + '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>' });
  }
  steps.sort(function (x, y) { return x.delay - y.delay || x.order - y.order; });
  var start = clickStart === true ? '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="N2"/></p:cond>'
            : clickStart === false ? '<p:cond delay="0"/>'
            : mpTokenIds_(cd.startCond).replace('val="O' + parsed.mainId + '"', 'val="N2"');
  var group = '<p:par><p:cTn id="N3" fill="hold"><p:stCondLst>' + start + '</p:stCondLst><p:childTnLst>'
            + steps.map(function (x) { return x.xml; }).join('') + '</p:childTnLst></p:cTn></p:par>';
  var groups = parsed.groups.map(function (g) { return g.cd ? group : mpTokenIds_(g.xml); }).join('');
  var mainSeq = '<p:seq concurrent="1" nextAc="seek"><p:cTn id="N2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
              + groups + '</p:childTnLst></p:cTn>' + mpTokenIds_(parsed.seqTail) + '</p:seq>';
  var bld = parsed.bld.replace(/<p:bldP\b[^>]*\bspid="(\d+)"[^>]*\/>/g, function (m0, id) {
    return olds.indexOf(id) >= 0 ? '' : m0;
  });
  for (var q = 0; q < n; q++) bld += '<p:bldP spid="' + spids[q] + '" grpId="0" animBg="1"/>';
  var timing = '<p:timing><p:tnLst><p:par><p:cTn id="N1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
             + mainSeq + parsed.others.map(mpTokenIds_).join('') + '</p:childTnLst></p:cTn></p:par></p:tnLst>'
             + (bld ? '<p:bldLst>' + bld + '</p:bldLst>' : '') + '</p:timing>';
  var alias = {};
  alias['O' + parsed.mainId] = 'N2';
  return mpRenumberTiming_(timing, alias);
}

// 残す指示のIDを、作り直した指示と重ならない目印にする（最後に通し番号へ振り直す）
function mpTokenIds_(frag) {
  return String(frag || '').replace(/<p:cTn id="(\d+)"/g, '<p:cTn id="O$1"').replace(/<p:tn val="(\d+)"\/>/g, '<p:tn val="O$1"/>');
}
// <p:cTn id> を出てくる順に 1 から振り直し、<p:tn val>（ほかの指示を指すもの）も合わせる
function mpRenumberTiming_(timing, alias) {
  var map = {}, n = 0;
  timing = timing.replace(/<p:cTn id="([A-Z]?\d+)"/g, function (m0, t) { map[t] = String(++n); return '<p:cTn id="' + n + '"'; });
  return timing.replace(/<p:tn val="([A-Z]?\d+)"\/>/g, function (m0, t) {
    var to = map[t] || map[alias[t]] || '';
    return to ? '<p:tn val="' + to + '"/>' : m0;
  });
}

// 要素の終わり（入れ子を数える）。start は '<' の位置
function mpElemEnd_(xml, start) {
  var tag = (/^<([\w:]+)/.exec(xml.substring(start, start + 80)) || [])[1], gt = xml.indexOf('>', start);
  if (!tag || gt < 0) return xml.length;
  if (xml.charAt(gt - 1) === '/') return gt + 1;
  var re = new RegExp('<(\\/?)' + tag.replace(':', '\\:') + '(?=[\\s>/])', 'g'), depth = 1, m;
  re.lastIndex = gt + 1;
  while ((m = re.exec(xml)) !== null) {
    var g = xml.indexOf('>', m.index);
    if (m[1] === '/') { if (--depth === 0) return g + 1; }
    else if (xml.charAt(g - 1) !== '/') depth++;
    re.lastIndex = g + 1;
  }
  return xml.length;
}
// from〜to の間の、いちばん外側の要素の並び
function mpChildren_(xml, from, to) {
  var out = [], i = from;
  while (i < to) {
    var lt = xml.indexOf('<', i);
    if (lt < 0 || lt >= to || xml.charAt(lt + 1) === '/') break;
    var end = mpElemEnd_(xml, lt);
    out.push(xml.substring(lt, end));
    i = end;
  }
  return out;
}
// 要素 el の最初の <tag>…</tag> の中身の範囲（el の中での位置）
function mpInnerOf_(el, tag) {
  var s = el.indexOf('<' + tag + '>');
  if (s < 0) return null;
  var end = mpElemEnd_(el, s);
  return { from: s + tag.length + 2, to: end - tag.length - 3 };
}

// p:timing を読む → { mainId, groups: [{ xml, cd }], seqTail, others: [xml], bld, cd }
//   groups … メインの順番の、クリックごとのまとまり。cd はカウントダウンが入っているまとまりの中身
//            { startCond, first（最初の消す指示の時刻）, last, end（最後の数字が消える時刻）,
//              keep: [{ xml, delay }]（残す指示）}
//   others … メインの順番以外（動画・音声の登録、クリックで動く指示など）
function mpParseTiming_(t, olds) {
  var root = t.indexOf('nodeType="tmRoot"');
  if (root < 0) return null;
  var rootCtn = t.lastIndexOf('<p:cTn', root), rootIn = mpInnerOf_(t.substring(rootCtn, mpElemEnd_(t, rootCtn)), 'p:childTnLst');
  if (!rootIn) return null;
  var kids = mpChildren_(t, rootCtn + rootIn.from, rootCtn + rootIn.to);
  var main = null, others = [];
  for (var i = 0; i < kids.length; i++) {
    if (!main && /^<p:seq\b/.test(kids[i]) && /nodeType="mainSeq"/.test(kids[i].substring(0, 400))) main = kids[i];
    else others.push(kids[i]);
  }
  var bldM = t.match(/<p:bldLst>([\s\S]*?)<\/p:bldLst>/);
  var out = { mainId: '', groups: [], seqTail: '', others: others, bld: bldM ? bldM[1] : '', cd: null };
  if (!main) return out;
  out.mainId = (main.match(/<p:cTn id="(\d+)"/) || [])[1] || '';
  var mcS = main.indexOf('<p:cTn'), mcE = mpElemEnd_(main, mcS), mc = main.substring(mcS, mcE);
  out.seqTail = main.substring(mcE, main.length - '</p:seq>'.length);
  var gIn = mpInnerOf_(mc, 'p:childTnLst');
  var groups = gIn ? mpChildren_(mc, gIn.from, gIn.to) : [];
  var isCd = function (effect) {
    if (!/presetClass="exit"/.test(effect.substring(0, 300))) return false;
    var ids = effect.match(/<p:spTgt spid="\d+"\/>/g) || [];
    for (var z = 0; z < ids.length; z++) if (olds.indexOf(ids[z].replace(/\D/g, '')) >= 0) return true;
    return false;
  };
  for (var g = 0; g < groups.length; g++) {
    var gx = groups[g], gc = gx.substring(gx.indexOf('<p:cTn'), mpElemEnd_(gx, gx.indexOf('<p:cTn')));
    var cond = mpInnerOf_(gc, 'p:stCondLst'), steps = mpInnerOf_(gc, 'p:childTnLst');
    var entry = { xml: gx, cd: null };
    if (steps) {
      var keep = [], first = null, last = null, end = 0;
      var delayOf = function (x) {
        var dm = (x.match(/^<p:cTn\b[^>]*>\s*<p:stCondLst>\s*<p:cond delay="(\d+)"\/>/) || [])[1];
        return dm === undefined ? 0 : parseInt(dm, 10);
      };
      mpChildren_(gc, steps.from, steps.to).forEach(function (step) {
        var sc = step.substring(step.indexOf('<p:cTn'), mpElemEnd_(step, step.indexOf('<p:cTn')));
        var d = delayOf(sc), inner = mpInnerOf_(sc, 'p:childTnLst');
        (inner ? mpChildren_(sc, inner.from, inner.to) : []).forEach(function (effect) {
          if (isCd(effect)) {
            first = first === null ? d : Math.min(first, d);
            last = last === null ? d : Math.max(last, d);
            end = Math.max(end, d + delayOf(effect.substring(effect.indexOf('<p:cTn'))));
          } else {
            keep.push({ xml: effect, delay: d });
          }
        });
      });
      if (first !== null) {
        entry.cd = { startCond: cond ? gc.substring(cond.from, cond.to) : '<p:cond delay="0"/>', first: first, last: last,
                     end: end, keep: keep };
        if (!out.cd) out.cd = entry.cd;
      }
    }
    out.groups.push(entry);
  }
  // カウントダウンの入ったまとまりは1つだけ作り直す（2つ目以降はそのまま残す）
  var seen = false;
  out.groups.forEach(function (e) { if (e.cd) { if (seen) e.cd = null; seen = true; } });
  return out;
}

// テンプレートの中身を、指示どおりのスライドの並びに置き換える
// ひな形にする2枚を、スライド番号ではなく「載っている図形」で見つける。
// テンプレートを作り直すと何枚目かが変わるため、番号を決め打ちにしない。
function mpFindModelSlide_(map, ids) {
  var nums = [], p;
  for (p in map) {
    var m = p.match(/^ppt\/slides\/slide(\d+)\.xml$/);
    if (m) nums.push(parseInt(m[1], 10));
  }
  nums.sort(function (a, b) { return a - b; });
  for (var i = 0; i < nums.length; i++) {
    var path = 'ppt/slides/slide' + nums[i] + '.xml', xml = xmlOf_(map, path);
    if (!xml || missingShapeIds_(xml, ids).length) continue;
    var rels = xmlOf_(map, 'ppt/slides/_rels/slide' + nums[i] + '.xml.rels');
    if (rels) return { path: path, xml: xml, rels: rels };
  }
  return null;
}

function buildMemberPresenSlides_(map, items) {
  // 個人ページから先に探す。扉ページとIDが一部重なるため、
  // 個人ページにしか無いID（氏名・カテゴリー・NEXT）を先に当てる。
  var iv = mpFindModelSlide_(map, [MP_INDIVIDUAL_.photo, MP_INDIVIDUAL_.nameBox, MP_INDIVIDUAL_.company,
                                   MP_INDIVIDUAL_.category, MP_INDIVIDUAL_.nextName, MP_INDIVIDUAL_.nextLabel]);
  var ov = mpFindModelSlide_(map, [MP_OVERVIEW_.title, MP_OVERVIEW_.nextName,
                                   MP_OVERVIEW_.photo, MP_OVERVIEW_.table]);
  var lack = [];
  if (!ov) lack.push(MP_OVERVIEW_.name);
  if (!iv) lack.push(MP_INDIVIDUAL_.name);
  if (lack.length) {
    throw new Error('テンプレートに「' + lack.join('」「') + '」のひな形が見つかりません。'
      + '「⚙️ 設定 ＞ 大きなスライド」に登録したファイルをご確認ください。'
      + '（図形の並びが変わると見つけられなくなります）');
  }
  var ovXml = ov.xml, ovRels = ov.rels, ivXml = iv.xml, ivRels = iv.rels;

  // 元のスライドとノートを全部外す（ひな形2枚の内容はもう読み終えている）
  var paths = [], p;
  for (p in map) paths.push(p);
  for (var d = 0; d < paths.length; d++) {
    if (/^ppt\/slides\/(_rels\/)?slide\d+\.xml(\.rels)?$/.test(paths[d])
     || /^ppt\/notesSlides\//.test(paths[d])) delete map[paths[d]];
  }

  var prs = xmlOf_(map, 'ppt/presentation.xml');
  var sldSz = prs.match(/<p:sldSz\s+cx="(\d+)"\s+cy="(\d+)"/), size = sldSz ? { W: +sldSz[1], H: +sldSz[2] } : null;
  var prsRels = xmlOf_(map, 'ppt/_rels/presentation.xml.rels');
  var ct = xmlOf_(map, '[Content_Types].xml');

  // スライドの関係だけ外し、残った中で一番大きい rId の続きから振る
  prsRels = prsRels.replace(/<Relationship\b[^>]*relationships\/slide"[^>]*\/>/g, '');
  var maxRid = 0, m, reR = /Id="rId(\d+)"/g;
  while ((m = reR.exec(prsRels)) !== null) maxRid = Math.max(maxRid, parseInt(m[1], 10));

  var timings = mpUseTimings_(map);      // 自動送りが効くようにしておく

  var cache = { by: {}, seq: 0 }, sldIds = '', relAdd = '', ctAdd = '', noPhoto = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i], n = i + 1, rid = 'rId' + (maxRid + n);
    var photo = mpAddPhoto_(map, cache, it.photoName);
    if (!photo && it.photoName && noPhoto.indexOf(it.photoName) === -1) noPhoto.push(it.photoName);

    var built = (it.kind === 'overview')
      ? mpOverviewSlide_(ovXml, ovRels, i === 0 ? Object.assign({}, it, { first: true }) : it, photo)
      : mpIndividualSlide_(ivXml, ivRels, it, photo, size);

    putXml_(map, 'ppt/slides/slide' + n + '.xml', built.xml);
    putXml_(map, 'ppt/slides/_rels/slide' + n + '.xml.rels', built.rels);
    sldIds += '<p:sldId id="' + (255 + n) + '" r:id="' + rid + '"/>';
    relAdd += '<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"'
            + ' Target="slides/slide' + n + '.xml"/>';
    ctAdd  += '<Override PartName="/ppt/slides/slide' + n + '.xml"'
            + ' ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
  }

  prs = prs.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, '<p:sldIdLst>' + sldIds + '</p:sldIdLst>');
  prsRels = prsRels.replace('</Relationships>', relAdd + '</Relationships>');
  ct = ct.replace(/<Override\b[^>]*PartName="\/ppt\/(slides\/slide|notesSlides\/notesSlide)\d+\.xml"[^>]*\/>/g, '');
  ct = ct.replace('</Types>', ctAdd + '</Types>');
  putXml_(map, 'ppt/presentation.xml', prs);
  putXml_(map, 'ppt/_rels/presentation.xml.rels', prsRels);
  putXml_(map, '[Content_Types].xml', ct);

  var pruned = mpPruneMedia_(map);
  return { slides: items.length, photos: cache.seq, noPhoto: noPhoto, gone: cache.gone || [], opened: cache.opened || 0,
           prunedMedia: pruned, useTimings: timings };
}

// どこからも使われなくなった画像を捨てる。
// 元の61枚ぶんの写真が残ったままだと、出来上がりが無駄に十数MBになる。
function mpPruneMedia_(map) {
  var used = {}, p, m;
  for (p in map) {
    if (!/\.rels$/.test(p)) continue;
    var re = /Target="[^"]*media\/([^"\/]+)"/g, xml = xmlOf_(map, p);
    while ((m = re.exec(xml)) !== null) used[m[1]] = true;
  }
  var drop = [];
  for (p in map) {
    if (p.indexOf('ppt/media/') !== 0) continue;
    if (!used[p.substring('ppt/media/'.length)]) drop.push(p);
  }
  for (var i = 0; i < drop.length; i++) delete map[drop[i]];
  return drop.length;
}
