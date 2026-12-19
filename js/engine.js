/* 记账 计算引擎 — 与 记账.xlsx 的公式逻辑对应
 * 浏览器中挂到 window.Engine；Node 中 module.exports。
 */
(function (root) {
  'use strict';

  // ---- 输入项目 (kind: 'in' = 收入方向, 'out' = 支出方向, 'bal' = 余额实绩调整) ----
  // auto: 留空时自动计算的项目
  const INPUTS = {
    // 收入（ゆうちょ）
    age: '年齢給', edu: '学歴給', duty: '職務給', skill: '職能給', base_other: '基本給（一括）',
    overtime: '超勤手当', adjust_in: '支出調整', bonus: '賞金', perf: '業績給',
    tax: '所得税', social: '社保合計', union: '職員会費', commute: '通勤',
    // イオンVISA
    aeon_total: 'イオンVISA 請求額', aeon_mobile: '楽天モバイル', aeon_youtube: 'Youtube',
    aeon_electric: '電気代（HTB)', aeon_gas: 'ガス（東急）', aeon_internet: 'インターネット',
    aeon_fit365: 'fit365', aeon_amazon: 'Amazon会費', aeon_sub: 'サブスク（Gimmy/Preply等）',
    aeon_car: '車関連',
    // セブンVISA
    seven_total: 'セブンVISA 請求額', seven_internet: 'インターネット', seven_electric: '電気代（HTB)', seven_gas: 'ガス（東急）',
    // 固定費（口座）
    rent: '家賃', water: '水道代', bank_sub: 'fit365/サブスク（口座）',
    // 生活費
    master: 'Master_あお（スーパー）', vpass: 'Vpass', paypay: 'Paypay', cash: '現金',
    living_adjust: '支出調整', jcb: 'JCB_MIZUHO', hu: '胡 (711)',
    car: '車', other: 'その他',
    // 貯蓄・投資
    mizuho_in: 'Mizuho入金', mizuho: 'Mizuho貯金（振替）', nisa_t: 'NISA（積立）', nisa_g: 'NISA（成長）',
    nisa_adj: 'NISA支出調整金入金', profit: 'NISA月利益',
    // 余额实绩（任意，填写后覆盖计算值，之后的月份从此值继续）
    ov_remain: '今月残り', ov_mizuho: 'Mizuho貯金残高', ov_nisaP: 'NISA元金', ov_nisaV: 'NISA運用資産', ov_hu: '胡 (711) 残高',
  };

  const AEON_FIXED = ['aeon_mobile', 'aeon_youtube', 'aeon_electric', 'aeon_gas', 'aeon_internet', 'aeon_fit365', 'aeon_amazon', 'aeon_sub'];
  const SEVEN_FIXED = ['seven_internet', 'seven_electric', 'seven_gas'];
  const OVERRIDES = ['ov_remain', 'ov_mizuho', 'ov_nisaP', 'ov_nisaV', 'ov_hu'];

  // ---- 表格布局（行 = 项目），c: 计算行；i: 输入行；lvl: 缩进 ----
  const LAYOUT = [
    { c: 'prevRemain', l: '先月残り', cls: 'bal' },
    { h: '収入（ゆうちょ）' },
    { c: 'takehome', l: 'IBS 手取り', cls: 'sum strong' },
    { c: 'gross', l: '収入（総支給）', cls: 'sum', lvl: 1 },
    { c: 'base', l: '基本給', cls: 'sum', lvl: 2 },
    { i: 'age', lvl: 3 }, { i: 'edu', lvl: 3 }, { i: 'duty', lvl: 3 }, { i: 'skill', lvl: 3 }, { i: 'base_other', lvl: 3 },
    { i: 'overtime', lvl: 2 }, { i: 'adjust_in', lvl: 2 }, { i: 'bonus', lvl: 2 }, { i: 'perf', lvl: 2 },
    { i: 'tax', lvl: 1, neg: true }, { i: 'social', lvl: 1, neg: true }, { i: 'union', lvl: 1, neg: true }, { i: 'commute', lvl: 1 },
    { h: 'クレジットカード' },
    { i: 'aeon_total', cls: 'card' },
    { i: 'aeon_mobile', lvl: 1 }, { i: 'aeon_youtube', lvl: 1 }, { i: 'aeon_electric', lvl: 1 }, { i: 'aeon_gas', lvl: 1 },
    { i: 'aeon_internet', lvl: 1 }, { i: 'aeon_fit365', lvl: 1 }, { i: 'aeon_amazon', lvl: 1 }, { i: 'aeon_sub', lvl: 1 }, { i: 'aeon_car', lvl: 1 },
    { c: 'aeonLiving', l: 'イオン 生活費', cls: 'sum', lvl: 1 },
    { i: 'seven_total', cls: 'card' },
    { i: 'seven_internet', lvl: 1 }, { i: 'seven_electric', lvl: 1 }, { i: 'seven_gas', lvl: 1 },
    { c: 'sevenLiving', l: 'セブン 生活費', cls: 'sum', lvl: 1 },
    { h: '支出' },
    { c: 'fixed', l: '固定費', cls: 'sum strong' },
    { i: 'rent', lvl: 1 }, { i: 'water', lvl: 1 }, { i: 'bank_sub', lvl: 1 },
    { c: 'fixedCard', l: 'カード払い固定費', cls: 'sum', lvl: 1 },
    { c: 'living', l: '生活費', cls: 'sum strong' },
    { i: 'master', lvl: 1 }, { c: 'aeonLiving', l: 'VISA_イオン', lvl: 1 }, { c: 'sevenLiving', l: 'VISA_セブン', lvl: 1 },
    { i: 'vpass', lvl: 1 }, { i: 'paypay', lvl: 1 }, { i: 'cash', lvl: 1 }, { i: 'living_adjust', lvl: 1 }, { i: 'jcb', lvl: 1 }, { i: 'hu', lvl: 1 },
    { c: 'carTotal', l: '車（カード分含む）', cls: 'sum strong' }, { i: 'car', lvl: 1 },
    { i: 'other', cls: 'strong' },
    { c: 'spend', l: '支出合計', cls: 'sum strong total' },
    { h: '貯蓄・投資' },
    { i: 'mizuho_in' }, { i: 'mizuho' }, { i: 'nisa_t' }, { i: 'nisa_g' },
    { i: 'nisa_adj', auto: 'nisaAdj', hint: '空欄なら −(JCB+胡)' },
    { h: '残高' },
    { c: 'remain', l: '今月残り', ov: 'ov_remain', cls: 'bal strong' },
    { c: 'mizuhoBal', l: 'Mizuho貯金', ov: 'ov_mizuho', cls: 'bal' },
    { c: 'nisaP', l: 'NISA元金', ov: 'ov_nisaP', cls: 'bal' },
    { c: 'nisaV', l: 'NISA運用資産', ov: 'ov_nisaV', cls: 'bal' },
    { i: 'profit', auto: 'profitCalc', hint: '空欄なら 運用資産×月利' },
    { c: 'total', l: 'SUM（残り+貯金+NISA元金）', cls: 'bal strong total' },
    { c: 'delta', l: '増減', cls: 'sum' },
    { c: 'huBal', l: '胡 (711) 残高', ov: 'ov_hu', cls: 'bal' },
  ];

  const n = (x) => (typeof x === 'number' && isFinite(x) ? x : 0);
  const has = (v, k) => v && typeof v[k] === 'number' && isFinite(v[k]);

  // "2025-10" ⇄ 序号
  function ymAdd(ym, d) {
    const [y, m] = ym.split('-').map(Number);
    const t = y * 12 + (m - 1) + d;
    return `${Math.floor(t / 12)}-${String((t % 12) + 1).padStart(2, '0')}`;
  }
  function ymRange(a, b) { const r = []; for (let x = a; x <= b; x = ymAdd(x, 1)) r.push(x); return r; }
  // 年度 (4月始まり)
  function fiscalYear(ym) { const [y, m] = ym.split('-').map(Number); return m >= 4 ? y : y - 1; }

  function computeMonth(v, prev, settings) {
    const g = (k) => n(v[k]);
    const r = {};
    r.prevRemain = prev.remain;
    r.base = g('age') + g('edu') + g('duty') + g('skill') + g('base_other');
    r.gross = r.base + g('overtime') + g('adjust_in') + g('bonus') + g('perf');
    r.takehome = r.gross - g('tax') - g('social') - g('union') + g('commute');

    const aeonFixed = AEON_FIXED.reduce((s, k) => s + g(k), 0);
    const sevenFixed = SEVEN_FIXED.reduce((s, k) => s + g(k), 0);
    r.aeonLiving = g('aeon_total') - aeonFixed - g('aeon_car');
    r.sevenLiving = g('seven_total') - sevenFixed;
    r.fixedCard = aeonFixed + sevenFixed;
    r.fixed = g('rent') + g('water') + g('bank_sub') + r.fixedCard;
    r.living = g('master') + r.aeonLiving + r.sevenLiving + g('vpass') + g('paypay') + g('cash') + g('living_adjust') + g('jcb') + g('hu');
    r.carTotal = g('car') + g('aeon_car');
    r.spend = r.fixed + r.living + r.carTotal + g('other');
    r.saving = g('mizuho') + g('nisa_t') + g('nisa_g');

    r.remain = has(v, 'ov_remain') ? v.ov_remain
      : prev.remain + r.takehome - r.spend - r.saving;

    r.mizuhoBal = has(v, 'ov_mizuho') ? v.ov_mizuho : prev.mizuhoBal + g('mizuho') + g('mizuho_in');

    r.nisaAdj = -(g('jcb') + g('hu'));
    const adj = has(v, 'nisa_adj') ? v.nisa_adj : r.nisaAdj;
    r.nisaAdjUsed = adj;
    const contrib = g('nisa_t') + g('nisa_g') + adj;
    r.nisaP = has(v, 'ov_nisaP') ? v.ov_nisaP : prev.nisaP + contrib;
    r.nisaV = has(v, 'ov_nisaV') ? v.ov_nisaV : prev.nisaV + prev.profit + contrib;
    r.profitCalc = r.nisaV * n(settings.monthlyReturn);
    r.profit = has(v, 'profit') ? v.profit : r.profitCalc;

    r.huBal = has(v, 'ov_hu') ? v.ov_hu : prev.huBal + g('hu');
    r.total = r.remain + r.mizuhoBal + r.nisaP;
    r.totalValue = r.remain + r.mizuhoBal + r.nisaV;
    r.delta = r.total - prev.total;
    return r;
  }

  // data: { settings, months: { ym: {status, v, notes, plan} } }
  function computeAll(data) {
    const s = data.settings || {};
    const keys = Object.keys(data.months || {}).sort();
    const out = {};
    if (!keys.length) return { months: [], res: out };
    const months = ymRange(keys[0], keys[keys.length - 1]);
    let prev = {
      remain: n(s.startRemain), mizuhoBal: n(s.startMizuho), nisaP: n(s.startNisaP),
      nisaV: n(s.startNisaV), profit: 0, huBal: n(s.startHu),
    };
    prev.total = prev.remain + prev.mizuhoBal + prev.nisaP;
    for (const ym of months) {
      const m = data.months[ym] || { v: {} };
      const r = computeMonth(m.v || {}, prev, s);
      out[ym] = r;
      if (m.plan) out[ym].planRes = computeMonth(m.plan, prev, s);
      prev = r;
    }
    return { months, res: out };
  }

  const api = { INPUTS, LAYOUT, OVERRIDES, computeAll, computeMonth, ymAdd, ymRange, fiscalYear };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Engine = api;
})(typeof window !== 'undefined' ? window : globalThis);
