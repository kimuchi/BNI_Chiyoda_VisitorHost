// メインプレゼンの案内の画像（役職ごとの入力の画面 role_input.html の mpCats）：
// 名簿の「協業したい人」を、ご紹介して欲しいカテゴリー（3つまで）に分ける。かっこの中の「・」などでは分けない。
//
//   node tools/check_mp_cats.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const html = fs.readFileSync(path.join(__dirname, '..', 'role_input.html'), 'utf8');
const m = html.match(/function mpCats\(collab\)\{[\s\S]*?\n \}/);
const fails = [];
let checks = 0;
const ck = (ok, msg) => { checks++; if (!ok) fails.push(msg); };
ck(!!m, 'role_input.html に mpCats が見つからない');
const sb = {};
vm.createContext(sb);
if (m) vm.runInContext(m[0], sb);
const J = (x) => JSON.stringify(x);
const cats = (t) => (sb.mpCats ? sb.mpCats(t) : null);
ck(J(cats('弁護士・不動産（売買・賃貸）')) === J(['弁護士', '不動産（売買・賃貸）']), 'かっこの中で分けた: ' + J(cats('弁護士・不動産（売買・賃貸）')));
ck(J(cats('賃貸管理会社、建築系の会社')) === J(['賃貸管理会社', '建築系の会社']), '「、」で分けない: ' + J(cats('賃貸管理会社、建築系の会社')));
ck(J(cats('会計士・税理士（相続）・不動産売買仲介・弁護士（相続）')) === J(['会計士', '税理士（相続）', '不動産売買仲介・弁護士（相続）']),
   '4つ以上を3つ目にまとめない: ' + J(cats('会計士・税理士（相続）・不動産売買仲介・弁護士（相続）')));
ck(J(cats('飲食店(焼肉/寿司)／宴会幹事')) === J(['飲食店(焼肉/寿司)', '宴会幹事']), '半角かっこ: ' + J(cats('飲食店(焼肉/寿司)／宴会幹事')));
ck(J(cats('')) === J([]) && J(cats(null)) === J([]), '空のとき');
ck(J(cats('閉じないかっこ（売買・賃貸')) === J(['閉じないかっこ（売買・賃貸']), '閉じないかっこ: ' + J(cats('閉じないかっこ（売買・賃貸')));
console.log((fails.length ? 'NG' : 'OK') + '  ご紹介して欲しいカテゴリーの分け方: 検査 ' + checks + ' 件' + (fails.length ? '\n  - ' + fails.join('\n  - ') : ''));
process.exit(fails.length ? 1 : 0);
