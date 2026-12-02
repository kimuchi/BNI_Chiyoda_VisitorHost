// 更新状況一覧（meeting_slides_srv.js の computeRenewalLists）を、架空の名簿で確かめる。名前はすべて架空。
//
//   node tools/check_renewal_lists.js
//
// 確かめること
//   ・更新期限日の月で分ける（ルーティンチェックシートの「更新対象者」と同じ）：
//     30日前 … 今月（開催日より後）・翌月／60日前 … 翌々月／90日前 … その次の月／期限超過 … 開催日より前
//     （前は残り日数で分けていて、翌々月の初めの方が「90日以内」に入るなど、シートとずれていた）
//   ・更新した印（done）の方は出さない
process.env.TZ = 'Asia/Tokyo';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { makeEnv } = require('./lib_sheet_fake');

const ROOT = path.join(__dirname, '..');
const fails = [];
let checks = 0;
const ck = (ok, msg) => { checks++; if (!ok) fails.push(msg); };
const J = (x) => JSON.stringify(x);

const HEAD = ['No', '業種区分', '氏名', 'ふりがな', 'カテゴリー', '会社名', '役職', 'メモ', '写真ファイル名', '一言コメント',
  '紹介してほしい人', '協業したい人', '入会日', '更新日', '更新期限日', '会社での役職'];
const R = [['過去 一', '2026/11/30'], ['今月 二', '2026/12/20'], ['翌月 三', '2027/01/31'], ['翌々月初 四', '2027/02/01'],
           ['翌々月末 五', '2027/02/28'], ['三か月 六', '2027/03/15'], ['四か月 七', '2027/04/01'], ['空 八', '']];
const rows = [HEAD].concat(R.map(([n, x], i) => HEAD.map((h) => ({ No: String(i + 1), 氏名: n, 更新期限日: x }[h] || ''))));
const env = makeEnv({ now: new Date(2026, 11, 2, 10, 0, 0) });
const F = Object.assign({}, env.globals);
vm.createContext(F);
for (const f of fs.readdirSync(ROOT).filter((x) => /\.js$/.test(x)).sort()) vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), F, { filename: f });
env.reset([['メンバー名簿', false, rows]], {});

const r = F.computeRenewalLists('2026/12/02');
const names = (k) => r[k].map((x) => x.name);
ck(r.ok && J(names('overdue')) === J(['過去 一']), '期限超過: ' + J(names('overdue')));
ck(J(names('d30')) === J(['今月 二', '翌月 三']), '30日前（今月・翌月）: ' + J(names('d30')));
ck(J(names('d60')) === J(['翌々月初 四', '翌々月末 五']), '60日前（翌々月）: ' + J(names('d60')));
ck(J(names('d90')) === J(['三か月 六']), '90日前（その次の月）: ' + J(names('d90')));
ck(J(r.noDate) === J(['空 八']), '更新期限日が空の方: ' + J(r.noDate));

if (fails.length) { console.log('NG ' + fails.length + '件 / ' + checks + '件の検査'); fails.forEach((f) => console.log('  - ' + f)); process.exit(1); }
console.log('更新状況一覧: 検査 ' + checks + ' 件 OK');
