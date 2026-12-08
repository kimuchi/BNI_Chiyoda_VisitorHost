// 前半スライドに、ビジター・代理スライド（紹介ページ・ビジタープレゼン）を入れる（slides_visitor_srv.js の
// visitorDecksForDate_ / insertVisitorDecks_）を、同梱のひな形から作った作り物で確かめる。名前はすべて架空。
//
//   node tools/check_visitor_in_first.js
//
// 確かめること
//   ・紹介ページは「ビジターご紹介」のすぐあと、ビジタープレゼンは「ビジターによるプレゼンテーション（20秒）」のすぐあと
//   ・人数ぶん（紹介は3人1枚・ビジター→ゲスト→代理、プレゼンはビジター1人1枚）。キャンセルの方は入れない
//   ・セクションも並びに合わせる・pptxとして壊れていない
//   ・参加者シートが無い・参加者がいない・ひな形が未登録・差し込む場所が無いときは、黙らずに知らせる
process.env.TZ = 'Asia/Tokyo';
const fs = require('fs');
const os = require('os');
const path = require('path');
const vm = require('vm');
const { spawnSync } = require('child_process');
const { makeEnv } = require('./lib_sheet_fake');
const { readZip, writeZip } = require('./lib_zip');

const ROOT = path.join(__dirname, '..');
const fails = [];
let checks = 0;
const ck = (ok, msg) => { checks++; if (!ok) fails.push(msg); };
const J = (x) => JSON.stringify(x);

const env = makeEnv({ now: new Date(2026, 11, 8, 10, 0, 0) });
const F = Object.assign({}, env.globals);
vm.createContext(F);
for (const f of fs.readdirSync(ROOT).filter((x) => /\.js$/.test(x)).sort()) vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), F, { filename: f });

const tpl = (f) => fs.readFileSync(path.join(ROOT, 'docs', 'templates', f));
const HEAD = ['No.', '参加者氏名', 'ふりがな', 'カテゴリー', '会社名', '招待者', '備考', '種別', 'メール', 'ステータス'];
const sheet = (rows) => [['20261209参加者', false, [HEAD].concat(rows)]];
const ROWS = [
  ['V01', '見本 来人', '', '税理士', '見本商事', '試験 一郎', '', 'Visitor', '', ''],
  ['V02', '試験 来子', '', '印刷', '試験印刷', '試験 一郎', '', 'Visitor', '', ''],
  ['V03', '取消 来男', '', '保険', '取消会社', '試験 一郎', '', 'Visitor', '', 'キャンセル'],
  ['G01', '架空 客人', '', '保険', '架空保険', '試験 二郎', '', 'Guest', '', ''],
  ['代理05', '代理 太郎', '', '測量', '代理測量', '', '', '', '', '']
];
// ひな形（紹介・プレゼン）は、熱烈歓迎のひな形の1枚目をそのまま使う（枠の番号が無くても作れること）
const welcome = tpl('BNI_テンプレート_熱烈歓迎.pptx');
const TPLS = { BNI_TPL_INTRO_ID: 'TINTRO', BNI_TPL_PRESEN_ID: 'TPRESEN' };
function reset(rows, props) {
  env.reset(sheet(rows), Object.assign({}, props === undefined ? TPLS : props));
  env.addFile('TINTRO', new env.FakeBlob(welcome, 'application/vnd.openxmlformats-officedocument.presentationml.presentation', 'intro.pptx'), 'intro.pptx');
  env.addFile('TPRESEN', new env.FakeBlob(welcome, 'application/vnd.openxmlformats-officedocument.presentationml.presentation', 'presen.pptx'), 'presen.pptx');
}
// 前半：事前MTGのひな形（3枚）。1枚目「ビジターご紹介」、3枚目「ビジターによるプレゼンテーション(20秒)」、セクション2つ
function firstHalf({ intro = true, presen = true } = {}) {
  const z = readZip(tpl('BNI_テンプレート_事前MTG.pptx')), get = (p) => z[p].toString('utf8'), put = (p, s) => { z[p] = Buffer.from(s, 'utf8'); };
  let prs = get('ppt/presentation.xml');
  const ids = [...prs.matchAll(/<p:sldId id="(\d+)"/g)].map((m) => m[1]);
  const sec = '<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
    + `<p14:section name="はじめ" id="{00000000-0000-0000-0000-000000000001}"><p14:sldIdLst><p14:sldId id="${ids[0]}"/><p14:sldId id="${ids[1]}"/></p14:sldIdLst></p14:section>`
    + `<p14:section name="あと" id="{00000000-0000-0000-0000-000000000002}"><p14:sldIdLst><p14:sldId id="${ids[2]}"/></p14:sldIdLst></p14:section>`
    + '</p14:sectionLst></p:ext>';
  prs = /<p:extLst>/.test(prs) ? prs.replace('<p:extLst>', '<p:extLst>' + sec) : prs.replace('</p:presentation>', '<p:extLst>' + sec + '</p:extLst></p:presentation>');
  put('ppt/presentation.xml', prs);
  if (intro) put('ppt/slides/slide1.xml', get('ppt/slides/slide1.xml').replace(/<a:t>[^<]*<\/a:t>/, '<a:t>ビジターご紹介</a:t>'));
  if (presen) put('ppt/slides/slide3.xml', get('ppt/slides/slide3.xml').replace(/<a:t>[^<]*<\/a:t>/, '<a:t>ビジターによるプレゼンテーション(20秒) ・お名前 ・事業内容</a:t>'));
  return writeZip(z);
}
const partsOf = (buf) => { const z = readZip(buf), m = {}; Object.keys(z).forEach((k) => { m[k] = new env.FakeBlob(z[k], '', k); }); return m; };
const zipOf = (parts) => { const o = {}; Object.keys(parts).forEach((k) => { o[k] = parts[k]._buf || Buffer.from(parts[k].getDataAsString(), 'utf8'); }); return o; };
const integrity = (z, label) => {
  const f = path.join(os.tmpdir(), 'check_visitor_in_first_' + process.pid + '_' + label + '.pptx');
  fs.writeFileSync(f, writeZip(z));
  const r = spawnSync('python3', [path.join(ROOT, 'tools', 'pptx_integrity.py'), f], { encoding: 'utf8' });
  fs.unlinkSync(f);
  return { ok: r.status === 0, out: (r.stdout || '') + (r.stderr || '') };
};
const DATE = new Date(2026, 11, 9);
const sectionIds = (parts) => [...(F.xmlOf_(parts, 'ppt/presentation.xml').match(/<p14:sectionLst[\s\S]*?<\/p14:sectionLst>/) || [''])[0]
  .matchAll(/<p14:sldId id="(\d+)"/g)].map((m) => m[1]);

// ===== 1) 両方入れる =====
{
  reset(ROWS);
  const decks = F.visitorDecksForDate_(DATE);
  ck(decks && decks.intro && decks.presen && decks.introCount === 3 && decks.presenCount === 2,
     '1) 紹介3枚（ビジター2名・ゲスト1名・代理1名）とプレゼン2枚を作る: ' + J({ intro: decks && decks.introCount, presen: decks && decks.presenCount, msg: decks && decks.message }));
  const parts = partsOf(firstHalf()), before = F.slideEntries_(parts).map((e) => e.path);
  const r = F.insertVisitorDecks_(parts, decks), order = F.slideEntries_(parts).map((e) => e.path);
  ck(order.length === 8 && order[0] === before[0] && order[4] === before[1] && order[5] === before[2] && J(order.slice(1, 4).concat(order.slice(6))) === J(r.paths),
     '1) 紹介は「ビジターご紹介」のすぐあと、プレゼンは「ビジターによるプレゼンテーション」のすぐあと: ' + J({ order, paths: r.paths }));
  ck(/紹介ページ/.test(r.message) && /ビジター 2名/.test(r.message) && /ゲスト 1名/.test(r.message) && /代理 1名/.test(r.message)
     && /ビジタープレゼンのページ/.test(r.message) && /2名/.test(r.message) && /取消 来男/.test(r.message), '1) 知らせ: ' + r.message);
  const entries = F.slideEntries_(parts).map((e) => String(e.id));
  ck(J(sectionIds(parts).slice().sort()) === J(entries.slice().sort()), '1) セクションに足したページが入っていない: ' + J({ sec: sectionIds(parts), entries }));
  const it = integrity(zipOf(parts), 'both');
  ck(it.ok, '1) pptxが壊れている: ' + it.out);
  // マスター・画像は1回だけ写す（ページごとに写し直すと、ファイルがとても大きくなり、ドライブに書き込めなくなる）
  const media = (ps) => Object.keys(ps).filter((k) => /^ppt\/media\//.test(k)).length;
  const masters = (ps) => Object.keys(ps).filter((k) => /^ppt\/slideMasters\/[^/]+\.xml$/.test(k)).length;
  const base = partsOf(firstHalf());
  if (process.env.SHOWCOUNTS) console.log(J({ media: [media(base), media(parts), media(decks.intro), media(decks.presen)], masters: [masters(base), masters(parts)] }));
  ck(media(parts) - media(base) <= media(decks.intro) + media(decks.presen) && masters(parts) - masters(base) <= 2,
     '1) ページごとにマスター・画像を写し直している: ' + J({ media: [media(base), media(parts), media(decks.intro), media(decks.presen)], masters: [masters(base), masters(parts)] }));
}
// ===== 1b) 同じ中身の画像を1つにまとめる（dedupeMedia_）=====
{
  const parts = partsOf(firstHalf()), imgs = Object.keys(parts).filter((k) => /^ppt\/media\//.test(k));
  const relsOf = Object.keys(parts).filter((k) => /\.rels$/.test(k) && imgs.some((m) => F.xmlOf_(parts, k).includes(m.replace(/^ppt\//, '../'))));
  if (imgs.length && relsOf.length) {
    const src = imgs[0], copy = src.replace(/(\.[^.]+)$/, 'dup$1'), rp = relsOf[0];
    parts[copy] = new env.FakeBlob(Buffer.from(parts[src]._buf), '', copy);
    F.putXml_(parts, rp, F.xmlOf_(parts, rp).replace('../' + src.replace(/^ppt\//, ''), '../' + copy.replace(/^ppt\//, '')));
    const r = F.dedupeMedia_(parts);
    ck(r.removed === 1 && !parts[copy] && F.xmlOf_(parts, rp).includes('../' + src.replace(/^ppt\//, '')) && !F.xmlOf_(parts, rp).includes('dup'),
       '1b) 同じ画像をまとめていない: ' + J({ r, rels: F.xmlOf_(parts, rp).slice(0, 400) }));
    const it = integrity(zipOf(parts), 'dedupe');
    ck(it.ok, '1b) まとめたあとのpptxが壊れている: ' + it.out);
    ck(F.dedupeMedia_(parts).removed === 0, '1b) まとめ直しで消した');
  } else ck(false, '1b) 確かめに使う画像がひな形に無い');
}
// ===== 2) 知らせ：参加者シートが無い・誰もいない・ひな形が未登録・場所が無い =====
{
  env.reset([], TPLS);
  let d = F.visitorDecksForDate_(DATE), r = F.insertVisitorDecks_(partsOf(firstHalf()), d);
  ck(r && /参加者シートが無い/.test(r.message), '2) 参加者シートが無いことを知らせない: ' + J(r));
  reset([ROWS[2]]);
  d = F.visitorDecksForDate_(DATE); r = F.insertVisitorDecks_(partsOf(firstHalf()), d);
  ck(r && /いないため/.test(r.message), '2) 参加者がいないことを知らせない: ' + J(r));
  reset(ROWS, {});
  d = F.visitorDecksForDate_(DATE); r = F.insertVisitorDecks_(partsOf(firstHalf()), d);
  ck(r && /紹介ページのひな形/.test(r.message) && /ビジタープレゼンのひな形が未登録/.test(r.message), '2) ひな形が未登録のことを知らせない: ' + J(r));
  reset(ROWS);
  const parts = partsOf(firstHalf({ intro: false, presen: false }));
  r = F.insertVisitorDecks_(parts, F.visitorDecksForDate_(DATE));
  ck(/「ビジターご紹介」のページが見つからない/.test(r.message) && /「ビジターによるプレゼンテーション」のページが見つからない/.test(r.message)
     && F.slideEntries_(parts).length === 3, '2) 差し込む場所が無いことを知らせない・ページを足した: ' + r.message);
  // ゲスト・代理だけ（ビジターがいない）ときは、紹介ページだけ
  reset([ROWS[3], ROWS[4]]);
  d = F.visitorDecksForDate_(DATE);
  ck(d.intro && !d.presen && d.introCount === 2, '2) ゲスト・代理だけのとき: ' + J({ intro: d.introCount, presen: !!d.presen }));
}

console.log((fails.length ? 'NG' : 'OK') + '  前半にビジター・代理スライド: 検査 ' + checks + ' 件' + (fails.length ? '\n  - ' + fails.join('\n  - ') : ''));
process.exit(fails.length ? 1 : 0);
