// 欠席の方（ルーティンチェックシートの「代理・欠席」の「欠席」「医療欠席」の欄）の、
// ウィークリープレゼン（前半のメンバーのページ）・リファーラル発表（後半）のページを作らないことを、実データなしで確かめる。
// サーバーは本番の *.js を見せかけのスプレッドシート（lib_sheet_fake.js）の上で動かし、画面は簡易DOM（lib_minidom.js）で動かす。
// 名前はすべて架空。
//
//   node tools/check_absent_skip.js
//
// 確かめること
//   ・欄の読み方：かっこの中（当欠など）・「遅刻：」・「○○さん遅刻」・「代理：」「→」・「復帰」・「なし」・「○時時点でなし」・
//     敬称ごとに1人・うしろの書き足し。敬称なしで名字を空白で並べた書き方（「試験　架空」）は1人ずつ（氏名の「名字 名前」は1人のまま）。
//     名簿の方に合わせる（同じ名字の方が2人なら決めず、画面で選んでもらう。名簿に無い書き方は黙って落とさず、画面に出す）
//   ・代理を立てた方（「代理」の欄）は外さない（代理の方が発表する）。医療欠席の方は外す
//   ・前半：欠席の方の個人ページを作らない。扉ページの表には残す（欠席でも外さない）。扉ページの写真・NEXT（最初の発表者）と
//     個人ページの NEXT は出席の方（業種区分の最初の方が欠席なら、次の出席の方）。
//     チェックを外せば作る・「欠席の方を足す」で選べば外す。その日の列が無い日は、前の日の欠席の方を残さない
//   ・後半：欠席の方のリファーラル発表のページを作らない。「次の発表者」も出席の方
//   ・トークスクリプトの {名簿の先頭}（貢献発表の表紙の「それでは○○さんから」）も、名簿のNo.順で欠席の方（医療欠席も）を飛ばす

process.env.TZ = 'Asia/Tokyo';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { makeEnv } = require('./lib_sheet_fake');
const { loadPage } = require('./lib_minidom');

const ROOT = path.join(__dirname, '..');
const fails = [];
let checks = 0;
function ck(ok, msg) { checks++; if (!ok) fails.push(msg); }
const J = (x) => JSON.stringify(x);

// ---- 架空の名簿（見本さんは2人いる）・ルーティンチェックシート ----
const HEAD = ['No', '業種区分', '氏名', 'ふりがな', 'カテゴリー', '会社名', '役職', 'メモ', '写真ファイル名', '一言コメント',
  '紹介してほしい人', '協業したい人', '入会日', '更新日', '更新期限日', '会社での役職'];
const NAMES = ['見本 一郎', '試験 花子', '架空 三郎', '仮名 四郎', '例示 五月', '模擬 六助', '空想 七海', '見本 みさき'];
const CATS = ['企業サポート', '不動産関連'];
const rosterRows = [HEAD].concat(NAMES.map((n, i) => HEAD.map((h) => (h === 'No' ? String(i + 1) : h === '氏名' ? n
  : h === '業種区分' ? CATS[i % 2] : h === 'カテゴリー' ? 'カテゴリー' + (i + 1) : h === '会社名' ? '見本会社' + (i + 1) : ''))));
const DATE = '2026/10/07', NEXT = '2026/10/14';
const row = (c, d, vals) => ['', '', c, d, '', d || c ? 'バイス' : '', '', '', '', (vals || [])[0] || '', '', (vals || [])[1] || ''];
const ROUTINE = [
  ['', '', '開催日', '', '', '', '', '', '', DATE, '', NEXT],
  ['', '', '定例会回数', '', '', '', '', '', '', '536', '', '537'],
  ['', 'No', '内容', '', '', '担当', '期日', '曜日目安', '備考', '', '', ''],
  ['', '1', '遅刻・欠席担当(7:00開始)', '', '', 'バイス', '', '', '', '見本の担当', '', ''],
  ['', '2', '代理・欠席', '', '', '', '', '', '', '', '', ''],
  row('', '代理', ['例示さん代理：外部 太郎さん']),
  row('', '欠席', ['試験さん（当欠）、架空 三郎さん／遅刻：模擬さん', 'なし（10/13 8時時点）']),
  row('', '医療欠席', ['仮名さん']),
];
const env = makeEnv({ now: new Date(2026, 9, 5, 10, 0, 0) });
const F = Object.assign({}, env.globals);
vm.createContext(F);
for (const f of fs.readdirSync(ROOT).filter((x) => /\.js$/.test(x)).sort()) {
  vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), F, { filename: f });
}
env.reset([
  ['メンバー名簿', false, rosterRows],
  ['休会日', true, [['2026/12/30']]],
  ['【24期】ルーティンチェックシート', false, ROUTINE],
], { BNI_CHAPTER: J({ name: '見本', termBase: 23, meetingBaseDate: '2026/03/18', meetingBaseCount: 509 }) });

// ===== 1) 欄の読み方（routineAbsentTokens_）=====
[
  ['試験さん、架空さん', ['試験', '架空']],
  ['試験さん（当欠）／遅刻：仮名さん', ['試験']],
  ['なし', []], ['ー', []], ['', []], ['24日21時時点でなし', []], ['なし（10/1火曜8時時点）', []], ['休会', []],
  ['例示さん代理：外部 太郎さん', ['例示']],
  ['模擬さん→外部 次郎さん(8/20時点)', ['模擬']],
  ['空想さん復帰につきプレゼン・リファーラルスライド変更', []],
  ['試験 花子さん　架空さん', ['試験 花子', '架空']],
  ['仮名さん休会中', ['仮名']],
  ['※模擬さん遅刻', []],
  ['当欠：空想さん', ['空想']],
  ['見本さん、試験さん、架空さん(当欠)、※仮名さん遅刻', ['見本', '試験', '架空']],
  ['例示ED', ['例示ED']],
].forEach(([raw, want]) => {
  const got = F.routineAbsentTokens_(raw);
  ck(J(got) === J(want), `1) 「${raw}」→ ${J(got)}（${J(want)} のはず）`);
});
// 名簿の方に合わせる（同じ名字の方が2人＝見本さんは決めない）。敬称のある書き方が混ざっていれば、敬称の無いもの（「例示ED」）は読まない
{
  const r = F.routineAbsentees_('試験さん（当欠）、見本さん、例示ED', '仮名さん');
  ck(J(r.names) === J(['試験 花子', '仮名 四郎']) && J(r.unknown) === J(['見本']),
     '1) 名簿の方に合わせる: ' + J(r));
  ck(r.raw === '欠席：試験さん（当欠）、見本さん、例示ED　／　医療欠席：仮名さん', '1) 欄の文字: ' + J(r.raw));
  const r2 = F.routineAbsentees_('空想 七海、例示ED', '');
  ck(J(r2.names) === J(['空想 七海']) && J(r2.unknown) === J(['例示ED']), '1) 敬称の無い書き方: ' + J(r2));
  // 敬称なしで名字を空白で並べた書き方（いただいた画面の件：2人なのに、うしろの方だけになっていた）
  const r3 = F.routineAbsentees_('試験　架空', '');
  ck(J(r3.names) === J(['試験 花子', '架空 三郎']) && r3.unknown.length === 0, '1) 名字を空白で並べた書き方が2人にならない: ' + J(r3));
  const r4 = F.routineAbsentees_('試験 仮名 模擬', 'なし');
  ck(J(r4.names) === J(['試験 花子', '仮名 四郎', '模擬 六助']), '1) 名字を3人並べた書き方: ' + J(r4));
  // 名簿の方の氏名（名字 名前）は1人のまま。名前の頭だけの書き方も
  const r5 = F.routineAbsentees_('試験 花子　架空 三', '');
  ck(J(r5.names) === J(['試験 花子', '架空 三郎']) && r5.unknown.length === 0, '1) 氏名を空白で並べた書き方: ' + J(r5));
  // 敬称のある方のうしろに、敬称なしのフルネームを続けた書き方（「医療欠席：試験さん 空想 七海」）は2人とも
  const r8 = F.routineAbsentees_('', '試験さん 空想 七海');
  ck(J(r8.names) === J(['試験 花子', '空想 七海']) && r8.unknown.length === 0, '1) 「○○さん ×× ××」のうしろの方を読まない: ' + J(r8));
  const r9 = F.routineAbsentees_('試験さん 復帰につき変更', '');
  ck(J(r9.names) === J([]) && r9.unknown.length === 0, '1) うしろの書き足しを名前にした: ' + J(r9));
  const r6 = F.routineAbsentees_('例示 五月', '');
  ck(J(r6.names) === J(['例示 五月']) && r6.unknown.length === 0, '1) 氏名1人を分けてしまった: ' + J(r6));
  // 並べた名字のうち、名簿に無い方は黙って落とさず「名簿の方と結びつかなかった書き方」に出す
  const r7 = F.routineAbsentees_('外部　試験', '');
  ck(J(r7.names) === J(['試験 花子']) && J(r7.unknown) === J(['外部']), '1) 名簿に無い名字を黙って落とした: ' + J(r7));
}
// 事前MTGのパワポの人数（premtgCountNames_）と、役職ごとの入力の画面の人数（role_input.html の countNames）も同じ数え方
{
  const html = fs.readFileSync(path.join(ROOT, 'role_input.html'), 'utf8');
  const grab = (re) => (html.match(re) || [''])[0];
  const code = [/ function isNone\(s\)\{[\s\S]*?\n \}/, / function countNames\(v\)\{[\s\S]*?\n \}/, / var NAME_VARIANTS=\{[\s\S]*?\};/,
                / function foldName\(s\)\{[\s\S]*?\n \}/, / function spacedNames\(it\)\{[\s\S]*?\n \}/].map(grab);
  const S = { ctx: { members: NAMES } };
  vm.createContext(S);
  ck(code.every((c) => c), '1) 役職ごとの入力の画面の数え方（countNames など）が見つからない');
  vm.runInContext(code.join('\n'), S);
  [['試験　架空', 2], ['試験 仮名 模擬', 3], ['試験 花子', 1], ['試験 花子　架空 三', 2], ['外部　試験', 2],
   ['試験さん　架空さん', 2], ['例示ED', 1], ['なし', 0], ['試験さん（当欠）、架空 三郎さん／遅刻：模擬さん', 2]].forEach(([t, n]) => {
    const a = F.premtgCountNames_(t), b = S.countNames(t);
    ck(a === n && b === n, `1) 人数の数え方「${t}」→ パワポ ${a}・画面 ${b}（${n} のはず）`);
  });
}

// ===== 2) ルーティンチェックシートから（getRoutineInfo）=====
const R = F.getRoutineInfo(DATE, { firstHalf: true });
ck(R.ok && R.found && R.absentees, '2) getRoutineInfo に欠席の方が無い: ' + J({ ok: R.ok, found: R.found, message: R.message }));
const ABSENT = ['試験 花子', '架空 三郎', '仮名 四郎'];
ck(R.absentees && J(R.absentees.names) === J(ABSENT) && R.absentees.unknown.length === 0,
   '2) 欠席・医療欠席の方（遅刻の方・代理を立てた方は入れない）: ' + J(R.absentees));
const R2 = F.getRoutineInfo(NEXT);
ck(R2.absentees && R2.absentees.names.length === 0 && /^欠席：なし/.test(R2.absentees.raw), '2) 「なし」の日: ' + J(R2.absentees));

// 名簿の方と結びつかなかった書き方を直す欄（getAbsentSource）と保存（saveAbsentSource）
{
  const src = F.getAbsentSource(DATE);
  const ab = src.items.find((x) => x.title === '欠席');
  ck(src.ok && ab && src.items.some((x) => x.title === '医療欠席') && /試験さん/.test(ab.value), '2) 欠席の欄: ' + J(src));
  const sv = F.saveAbsentSource(DATE, [{ id: ab.id, value: '模擬さん、' + ab.value, orig: ab.value }]);
  ck(sv.ok && sv.absentees && sv.absentees.names.indexOf('模擬 六助') >= 0, '2) 欠席の欄を保存して読み直す: ' + J(sv));
  const sv2 = F.saveAbsentSource(DATE, [{ id: ab.id, value: 'ちがう', orig: ab.value }]);
  ck(sv2.ok && sv2.skipped.length === 1, '2) 画面を開いたあとに変わった欄を上書きした: ' + J(sv2));
  F.saveAbsentSource(DATE, [{ id: ab.id, value: ab.value, orig: '模擬さん、' + ab.value }]);   // 元に戻す
}

// 後半：リファーラル発表の前の表紙の「最初の発表者」（名簿の先頭の方）を、欠席の方を飛ばした先頭にする
{
  const { readZip } = require('./lib_zip');
  const z = readZip(fs.readFileSync(path.join(ROOT, 'docs', 'templates', 'BNI_テンプレート_事前MTG.pptx'))), parts = {};
  Object.keys(z).forEach((k) => { parts[k] = new env.FakeBlob(z[k], '', k); });
  const order = F.slideOrder_(parts);
  F.putXml_(parts, order[1], F.xmlOf_(parts, order[1]).replace(/<a:t>[^<]*<\/a:t>/, '<a:t>最初の発表者：見本　一郎さん</a:t>'));
  F.putXml_(parts, order[0], F.xmlOf_(parts, order[0]).replace(/<a:t>[^<]*<\/a:t>/, '<a:t>{{最初の発表者}}</a:t>'));
  const msg = F.referralCoverFirst_(parts, order[2], '試験 花子');
  ck(/最初の発表者：試験 花子さん/.test(F.slideText_(F.xmlOf_(parts, order[1]))) && /試験 花子/.test(F.slideText_(F.xmlOf_(parts, order[0])))
     && /試験 花子さんにしました（名簿の先頭の見本 一郎さんは欠席のため）/.test(msg), '2) 後半の表紙の最初の発表者: ' + msg + ' / ' + F.slideText_(F.xmlOf_(parts, order[1])).slice(0, 80));
  ck(F.referralCoverFirst_(parts, order[2], '見本 一郎') === '', '2) 先頭の方が出席なのに変えた');
  // 表紙の写真も、その方の写真にする
  {
    const pic = '<p:pic><p:nvPicPr><p:cNvPr id="77" name="写真"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
      + '<p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="3000000" cy="4000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
    F.putXml_(parts, order[1], F.xmlOf_(parts, order[1]).replace(/<a:t>[^<]*<\/a:t>/, '<a:t>最初の発表者：見本 一郎さん</a:t>').replace('</p:spTree>', pic + '</p:spTree>'));
    const rp = F.relsPathOf_(order[1]);
    F.putXml_(parts, rp, F.xmlOf_(parts, rp).replace('</Relationships>', '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/old.png"/></Relationships>'));
    const keep = F.mpAddPhoto_;
    F.mpAddPhoto_ = (p, c, n) => { p['ppt/media/mpphoto9.png'] = new env.FakeBlob(Buffer.from('x'), 'image/png', 'x.png'); return { path: 'ppt/media/mpphoto9.png', width: 300, height: 400, who: n }; };
    F.referralCoverFirst_(parts, order[2], '試験 花子', { by: {}, seq: 0 });
    F.mpAddPhoto_ = keep;
    const x = F.xmlOf_(parts, order[1]), rels = F.xmlOf_(parts, F.relsPathOf_(order[1]));
    const rid = (x.match(/<p:cNvPr id="77"[\s\S]*?<a:blip r:embed="([^"]+)"/) || [])[1];
    ck(rid && new RegExp('Id="' + rid + '"[^>]*Target="../media/mpphoto9.png"').test(rels) && /<a:srcRect\b/.test(x), '2) 表紙の写真が替わらない: ' + rid);
  }
}

// ===== 3) 前半の画面：欠席の方のメンバーのページを作らない =====
const gk = (x) => String(x || '').normalize('NFKC').replace(/[\s・･＆&と]/g, '');
const MEMBERS = NAMES.map((n, i) => ({ no: String(i + 1), name: n, company: '見本会社' + (i + 1), title: 'カテゴリー' + (i + 1), hasPhoto: true }));
const mm = NAMES.map((n, i) => ({ name: n, company: '見本会社' + (i + 1), title: 'カテゴリー' + (i + 1), cat: CATS[i % 2], blockKey: gk(CATS[i % 2]), hasPhoto: true }));
const blocks = CATS.map((b, i) => ({ gkey: gk(b), block: b, order: i + 1, known: true, count: mm.filter((m) => m.blockKey === gk(b)).length }));
let routine = R;
const sent = [];
const SERVER = {
  getSystemVersion: () => 'test',
  getMeetingSlideContext: () => ({
    ok: true, meetings: [{ dateValue: DATE, display: '第536回 2026/10/07' }], defaultMeeting: { dateValue: DATE, display: '第536回 2026/10/07' },
    lists: { ok: true, text: { newMembers: '該当者なし', renewMembers: '該当者なし', d90: '該当者なし', d60: '該当者なし', d30: '該当者なし', overdue: '該当者なし' },
             newMembers: [], renewMembers: [], d90: [], d60: [], d30: [], overdue: [], noDate: [], done: [], leaving: [] },
    templates: { meetingFirst: true, meetingSecond: true, memberPresen: true }, routine,
    seconds: { weekly: 30, startup: 150, visitor: 20, referral: 7 }, coreValues: [], memberCount: MEMBERS.length, members: MEMBERS,
  }),
  getRoutineInfo: () => routine,
  getWeeklyGuests: () => ({ ok: true, guests: [] }),
  getSuperSupporters: () => ({ ok: true, supporters: [] }),
  getPowerTeamsForDate: () => ({ ok: true, teams: [] }),
  getPassportChoices: () => ({ ok: true, selected: [], recent: [], all: [] }),
  getMemberPresenContext: () => ({ ok: true, members: mm, blocks, rowsPerPage: 7, unusedCategories: [], seconds: { weekly: 30, startup: 150 },
    candidates: [{ dateValue: DATE, start: gk(CATS[0]), longPresenter: '', longPresenterRaw: '', startFrom: 'routine', startRaw: '企業サポート', startRawDate: DATE, startSteps: 0 }] }),
  getSpeakerRotationWeeks: () => ({ ok: true, header: '', notes: [], weeks: [] }),
  getRoleIntroPreview: () => ({ ok: true, term: 24, label: '', holdersOk: true, holders: [], teams: [] }),
  getMeetingTemplateInfo: () => ({ ok: true, message: '', list: [],
    referralBoxes: { companyTall: { x: 5087424, y: 2849608, cx: 6893161, cy: 1446550 }, categoryLow: 4071101, categoryWidth: 6893161, hasNext: true, slides: 1 } }),
  computeRenewalLists: () => SERVER.getMeetingSlideContext().lists,
  getMeetingMusicFiles: () => ({ ok: true, files: [] }),
  getRecommendationSlides: () => ({ ok: true, slides: [] }),          // 受け取った推薦のことばのスライド（無し）
  // 名簿の方と結びつかなかった書き方を直す：ルーティンチェックシートの「欠席」の欄
  getAbsentSource: () => ({ ok: true, items: [{ id: 'A1', title: '欠席', value: '見本ｘ、試験さん' }] }),
  saveAbsentSource: (d, entries) => { sent.push(['saveAbsentSource', d, entries]); return { ok: true, message: '保存しました（1項目）。', skipped: [],
    absentees: { names: ['見本 一郎', '試験 花子'], unknown: [], raw: '欠席：' + entries[0].value } }; },
  generateMeetingSlides: (...args) => { sent.push(args); return { ok: true, message: '作成しました', url: 'u' }; },
};
const lastOpts = () => (sent.length ? sent[sent.length - 1][3] || {} : {});
{
  const page = loadPage('slides_meeting_first.html', { server: SERVER, fails });
  const { els, window, run, step } = page;
  const html = (id) => String(els[id] ? els[id].innerHTML : '');
  page.flush();
  step('前半を開く', () => window.onload());
  const boxes = () => NAMES.map((n, i) => [els['ab_' + i] && els['ab_' + i].checked, n]);
  ck(ABSENT.every((n, i) => els['ab_' + i] && els['ab_' + i].checked && html('abBox').includes(n)),
     '3) 前半：欠席の方のチェックが出ていない: ' + html('abBox').replace(/<[^>]+>/g, ' ').slice(0, 300));
  ck(/欠席：試験さん（当欠）/.test(html('abBox')) && /代理を立てた方/.test(html('abBox')), '3) 前半：欄の記載・代理の方の案内が無い');
  ck(/欠席 2名/.test(html('mpOrder')) && /欠席の方 3名のページは作りません/.test(html('mpNote2')),
     '3) 前半：順番の表・枚数の案内に欠席の方が出ていない: ' + html('mpOrder').replace(/<[^>]+>/g, ' ') + ' / ' + html('mpNote2'));
  step('前半を作る', () => run('gen()'));
  const pages = () => lastOpts().memberPresen || [];
  const ind = () => pages().filter((x) => x.kind === 'individual');
  const ov = () => pages().filter((x) => x.kind === 'overview');
  ck(J(ind().map((x) => x.name)) === J(['見本 一郎', '例示 五月', '空想 七海', '模擬 六助', '見本 みさき']),
     '3) 前半：個人ページ（欠席の方を除く）: ' + J(ind().map((x) => x.name)));
  ck(J(ov().map((x) => [x.block, x.photoName, x.nextName, x.rows.map((r) => r.name)])) === J([['企業サポート', '見本 一郎', '見本 一郎', ['見本 一郎', '架空 三郎', '例示 五月', '空想 七海']],
     ['不動産関連', '模擬 六助', '模擬 六助', ['試験 花子', '仮名 四郎', '模擬 六助', '見本 みさき']]]), '3) 前半：扉ページの表（欠席の方も残す）・最初の発表者（欠席なら次の方）: ' + J(ov().map((x) => [x.block, x.photoName, x.rows.map((r) => r.name)])));
  ck(J(ind().map((x) => x.nextName)) === J(['例示 五月', '空想 七海', '', '見本 みさき', '']), '3) 前半：NEXT に欠席の方が出る: ' + J(ind().map((x) => x.nextName)));
  // チェックを外せば作る・足せば外す
  step('試験さんのチェックを外す', () => { els.ab_0.checked = false; run('absentToggle(0)'); run('gen()'); });
  ck(ind().some((x) => x.name === '試験 花子') && ind().find((x) => x.name === '試験 花子').nextName === '模擬 六助',
     '3) 前半：チェックを外しても作らない: ' + J(ind().map((x) => [x.name, x.nextName])));
  step('模擬さんを足す', () => { els.abAdd.value = '模擬 六助'; run('absentAdd()'); run('gen()'); });
  ck(!ind().some((x) => x.name === '模擬 六助') && html('abBox').includes('模擬 六助'),
     '3) 前半：「欠席の方を足す」で選んだ方のページを作る: ' + J(ind().map((x) => x.name)));
  // 名簿の方と結びつかなかった書き方：目立つように出し、その場でルーティンチェックシートの欄を直せる
  routine = Object.assign({}, R, { absentees: { names: ['試験 花子'], unknown: ['見本ｘ'], raw: '欠席：見本ｘ、試験さん' } });
  step('結びつかない書き方の日に選び直す', () => run('reload()'));
  ck(/⚠ 名簿の方と結びつかなかった書き方があります：見本ｘ/.test(html('abBox')) && els.abs_0 && els.abs_0.value === '見本ｘ、試験さん',
     '3) 結びつかない書き方の知らせ・直す欄: ' + html('abBox').replace(/<[^>]+>/g, ' ').slice(0, 300));
  step('欄を直して保存する', () => { els.abs_0.value = '見本、試験さん'; run('absentSaveSource()'); });
  const sv = sent.filter((x) => x[0] === 'saveAbsentSource');
  ck(sv.length === 1 && J(sv[0][2]) === J([{ id: 'A1', value: '見本、試験さん', orig: '見本ｘ、試験さん' }]), '3) シートに保存で送るもの: ' + J(sv));
  ck(!/⚠ 名簿の方と結びつかなかった/.test(html('abBox')) && els.ab_0 && els.ab_0.checked && html('abBox').includes('見本 一郎'),
     '3) 直したあと、欠席の方を選び直さない: ' + html('abBox').replace(/<[^>]+>/g, ' ').slice(0, 300));
  // その日の列が無い日に選び直す：前の日の欠席の方を残さない
  routine = { ok: true, found: false, message: 'ルーティンチェックシートに、この開催日の列が見つかりませんでした。' };
  step('列の無い日に選び直す', () => run('reload()'));
  step('列の無い日で作る', () => run('gen()'));
  ck(ind().length === NAMES.length && /いません/.test(html('abBox')), '3) 前半：列の無い日に、前の日の欠席の方が残った: ' + J(ind().map((x) => x.name)));
  routine = R;
}

// ===== 4) 後半の画面：欠席の方のリファーラル発表のページを作らない =====
{
  const page = loadPage('slides_meeting_second.html', { server: SERVER, fails });
  const { els, window, run, step } = page;
  const html = (id) => String(els[id] ? els[id].innerHTML : '');
  page.flush();
  step('後半を開く', () => window.onload());
  ck(ABSENT.every((n, i) => els['ab_' + i] && els['ab_' + i].checked), '4) 後半：欠席の方のチェックが出ていない: ' + html('abBox').slice(0, 200));
  ck(/<b>5名ぶん<\/b>/.test(html('rfNote')) && /欠席の方 3名のページは作りません/.test(html('rfNote')), '4) 後半：人数の案内: ' + html('rfNote'));
  step('後半を作る', () => run('gen()'));
  const rf = () => lastOpts().referral || [];
  ck(J(rf().map((x) => x.name)) === J(['見本 一郎', '例示 五月', '模擬 六助', '空想 七海', '見本 みさき']),
     '4) 後半：リファーラル発表のページ（名簿のNo.順・欠席の方を除く）: ' + J(rf().map((x) => x.name)));
  ck(J(rf().map((x) => x.nextName)) === J(['例示 五月', '模擬 六助', '空想 七海', '見本 みさき', '']), '4) 後半：次の発表者に欠席の方が出る: ' + J(rf().map((x) => x.nextName)));
  step('架空さんのチェックを外す', () => { els.ab_1.checked = false; run('absentToggle(1)'); run('gen()'); });
  ck(J(rf().map((x) => x.name)) === J(['見本 一郎', '架空 三郎', '例示 五月', '模擬 六助', '空想 七海', '見本 みさき']),
     '4) 後半：チェックを外しても作らない: ' + J(rf().map((x) => x.name)));
}

// ===== 5) トークスクリプトの {名簿の先頭}（貢献発表のコーナーの表紙の「それでは○○さんから」）=====
// 名簿のNo.順（No.の無い方はうしろ）で、その日の欠席の方を飛ばす（以前は名簿のいちばん上の方のままで、欠席の方の名前が出た）
{
  const ms = [{ no: '3', name: '架空 三郎' }, { no: '', name: '外部 次郎' }, { no: '1', name: '見本 一郎' }, { no: '2', name: '試験 花子' }];
  const envOf = (away) => ({ members: () => ms, routine: () => ({ absentees: { names: away } }), stats: () => null });
  const first = (away) => F.talkValue_('名簿の先頭', envOf(away));
  ck(first(['見本 一郎']).value === '試験', '5) 名簿のNo.1の方が欠席の日の {名簿の先頭}: ' + J(first(['見本 一郎'])));
  ck(first([]).value === '見本', '5) 欠席の方がいない日の {名簿の先頭}（No.順のいちばん初め）: ' + J(first([])));
  ck(first(['見本　一郎', '試験 花子']).value === '架空', '5) 欠席の方が2人・空白の違う書き方: ' + J(first(['見本　一郎', '試験 花子'])));
  ck(first(['見本 一郎', '試験 花子', '架空 三郎']).value === '外部', '5) No.の無い方はうしろ: ' + J(first(['見本 一郎', '試験 花子', '架空 三郎'])));
  // 医療欠席の方も飛ばす（ルーティンチェックシートの「医療欠席」の欄。この日は仮名さん）
  const R5 = F.getRoutineInfo(DATE);
  const med = { members: () => [{ no: '1', name: '仮名 四郎' }, { no: '2', name: '例示 五月' }], routine: () => R5, stats: () => null };
  ck(R5.absentees.names.includes('仮名 四郎') && F.talkValue_('名簿の先頭', med).value === '例示',
     '5) 医療欠席の方が {名簿の先頭} に出た: ' + J([R5.absentees.names, F.talkValue_('名簿の先頭', med)]));
  const none = { members: () => ms, routine: () => null, stats: () => null };
  ck(F.talkValue_('名簿の先頭', none).value === '見本', '5) ルーティンチェックシートの列が無い日: ' + J(F.talkValue_('名簿の先頭', none)));
}

if (fails.length) {
  console.log('NG ' + fails.length + '件 / ' + checks + '件の検査');
  fails.forEach((f) => console.log('  - ' + f));
  process.exit(1);
}
console.log('欠席の方のページ: 検査 ' + checks + ' 件 OK: 欄の読み方（当欠・遅刻・代理・復帰・なし）・名簿の方に合わせる・'
  + '前半のメンバーのページ（扉ページ・NEXT）・後半のリファーラル発表（次の発表者）・チェックを外す・足す・列の無い日・トークスクリプトの名簿の先頭');
