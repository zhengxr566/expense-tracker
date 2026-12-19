// tools/raw.json → data/my-data.json
// 用同一个计算引擎重新计算；与 Excel 余额不一致的月份，写入「余额实绩」覆盖值，
// 保证网页上的数字与 Excel 完全一致。最后校验所有月份。
// 用法: node tools/build_data.js [实绩截止月 YYYY-MM，默认=当前月]
const fs = require('fs');
const path = require('path');
const E = require('../js/engine.js');

const root = path.resolve(__dirname, '..');
const raw = JSON.parse(fs.readFileSync(path.join(root, 'tools', 'raw.json'), 'utf8'));
const now = new Date();
const cutoff = process.argv[2] || `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;

const data = {
  app: 'expense-tracker', version: 1,
  settings: {
    startRemain: raw.startRemain, startMizuho: 0, startNisaP: 0, startNisaV: 0, startHu: 0,
    monthlyReturn: 0.015,
    targets: { remain: 1000000, mizuho: 1000000, nisaV: 2800000 },
  },
  months: {},
};
const yms = Object.keys(raw.months).sort();
for (const ym of yms) {
  data.months[ym] = { status: ym <= cutoff ? 'actual' : 'forecast', v: { ...raw.months[ym].v }, notes: raw.months[ym].notes };
}
E.migrate(data); // v1 项目 → 支付方式 × 分类

const pairs = [['remain', 'ov_remain'], ['mizuhoBal', 'ov_mizuho'], ['nisaP', 'ov_nisaP'], ['nisaV', 'ov_nisaV'], ['huBal', 'ov_hu']];
const close = (a, b) => Math.abs(a - b) < 0.5;
let added = 0;
// 逐月：先算，不一致则加覆盖值（覆盖后下个月从 Excel 值继续）
for (const ym of yms) {
  if (data.months[ym].status !== 'actual') continue; // 预测月不覆盖：按统一公式计算
  const ex = raw.months[ym].excel;
  for (const [ck, ok] of pairs) {
    if (ex[ck] == null) continue;
    const res = E.computeAll(data).res[ym];
    if (!close(res[ck], ex[ck])) { data.months[ym].v[ok] = Math.round(ex[ck] * 100) / 100; added++; }
  }
}
// 校验
const { res } = E.computeAll(data);
let bad = 0;
let fdiff = [];
for (const ym of yms) for (const [ck] of pairs) {
  const ex = raw.months[ym].excel[ck];
  if (ex == null || close(res[ym][ck], ex)) continue;
  if (data.months[ym].status === 'actual') { bad++; console.log('MISMATCH', ym, ck, res[ym][ck], ex); }
  else if (ck === 'remain' || ck === 'nisaV') fdiff.push([ym, ck, Math.round(res[ym][ck] - ex)]);
}
if (fdiff.length) console.log('forecast diffs vs Excel (first/last):', fdiff.slice(0, 4), fdiff.slice(-2));
const ovByMonth = yms.filter((ym) => E.OVERRIDES.some((k) => k in data.months[ym].v));
fs.mkdirSync(path.join(root, 'data'), { recursive: true });
fs.writeFileSync(path.join(root, 'data', 'my-data.json'), JSON.stringify(data, null, 1));
console.log(`months=${yms.length} 实绩<=${cutoff} overrides=${added} (in ${ovByMonth.length} months: ${ovByMonth.join(',')}) mismatches=${bad}`);
const last = yms[yms.length - 1];
console.log('last', last, 'total', Math.round(res[last].total), 'excel remain', raw.months[last].excel.remain);
