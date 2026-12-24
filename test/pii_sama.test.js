// 氏名チェック：「〜のような」の意味の「様」（食物残渣様・犬吠様など）を氏名と誤検出しないこと、
// 敬称の「様」（田中様など）はこれまでどおり指摘すること。
// 例は ReportChecker の tests/test_pii_masked.py・slack_gas/tests/pii.test.js と同じ。
// 使い方: node --test test/pii_sama.test.js
'use strict';
const test = require('node:test');
const assert = require('node:assert');
const Checker = require('../js/checker.js');

function names(text) {
  const found = [];
  Checker.checkPii(text, { add: (f) => { if (f.message.startsWith('氏名')) found.push(f.match_text); } });
  return found;
}

const LIKE_SAMA_TEXTS = [
  '胃内に食物残渣様の内容物を認めた。', '食物残残渣様の内容物。', 'コーヒー残渣様の嘔吐があった。',
  '粘液様便を認めた。', '頻回水様便が続いた。', '犬吠様咳嗽が出現した。', '犬吠様の咳があった。',
  '膿性鼻汁様の分泌物。', '米のとぎ汁様の下痢。', '胆汁様嘔吐を繰り返した。', '腫瘤様陰影を認めた。',
  '仮面様顔貌であった。', '満月様の顔貌。', '苺舌様の所見。', '結核様の病変。', '嚢胞様の構造。',
  '腸重積様の症状。', '喘鳴様の呼吸音。', '泥状様の便。', '痙攣様の動きがあった。', '異物様の陰影。',
  '腸内細菌様の菌が検出された。', '川崎病様の症状。', '発症様式は急性。',
];
const NAME_SAMA_TEXTS = [
  ['田中様に説明した。', '田中様'], ['山田様の同意を得た。', '山田様'], ['佐藤様より連絡あり。', '佐藤様'],
  ['阿部様が来院した。', '阿部様'], ['清水様、', '清水様'], ['一色様に説明。', '一色様'],
  ['山田太郎様。', '山田太郎様'], ['母の鈴木様が同席した。', '鈴木様'], ['山田潤様に説明。', '山田潤様'],
];

for (const t of LIKE_SAMA_TEXTS) {
  test('「〜のような」の様は氏名にしない: ' + t, () => assert.deepStrictEqual(names(t), []));
}
for (const [t, n] of NAME_SAMA_TEXTS) {
  test('敬称の様は指摘する: ' + t, () => assert.ok(names(t).includes(n), JSON.stringify(names(t))));
}
