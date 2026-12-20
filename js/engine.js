/* 记账 计算引擎 v2 — 支付方式 × 支出分类
 * 浏览器中挂到 window.Engine；Node 中 module.exports。
 *
 * 支出 = 各支付方式的合计（クレジットカード = 請求額）
 *   - 每个支付方式的金额可以分配到「支出分类」(二级：大分類 > 小分類)
 *   - kind 'total'：输入合计（如カード請求額），未分配的余额自动归入默认分类
 *   - kind 'items'：合计 = 各分类明细之和（如口座引落）
 * 分类合计 = 所有支付方式分配到该分类的金额之和 → 自动反映到支出
 *
 * 月度值 key：收入等固定 key（age, tax …），
 *   't:<方式>' = 支付方式合计，'a:<方式>:<分类>' = 分配额，'ov_*' = 余额实绩
 */
(function (root) {
  'use strict';

  const INPUTS = {
    age: '年齢給', edu: '学歴給', duty: '職務給', skill: '職能給', base_other: '基本給（一括）',
    overtime: '超勤手当', adjust_in: '支出調整', bonus: '賞金', perf: '業績給',
    tax: '所得税', social: '社保合計', union: '職員会費', commute: '通勤',
    mizuho_in: 'Mizuho入金', mizuho: 'Mizuho貯金（振替）', nisa_t: 'NISA（積立）', nisa_g: 'NISA（成長）',
    nisa_adj: 'NISA支出調整金入金', profit: 'NISA月利益',
    ov_remain: '今月残り', ov_mizuho: 'Mizuho貯金残高', ov_nisaP: 'NISA元金', ov_nisaV: 'NISA運用資産', ov_hu: '胡 (711) 残高',
  };
  const OVERRIDES = ['ov_remain', 'ov_mizuho', 'ov_nisaP', 'ov_nisaV', 'ov_hu'];
  const BAL_OV = { remain: 'ov_remain', mizuhoBal: 'ov_mizuho', nisaP: 'ov_nisaP', nisaV: 'ov_nisaV', huBal: 'ov_hu' };

  // ---- 计算行的公式（可在设置 settings.formulas 中修改）----
  // 每一项：'+键' 加 / '-键' 减；'prev:键' = 上个月该行的值；'*methods' = 所有支付方式合计之和
  const DEFAULT_FORMULAS = {
    prevRemain: ['+prev:remain'],
    base: ['+age', '+edu', '+duty', '+skill', '+base_other'],
    gross: ['+base', '+overtime', '+adjust_in', '+bonus', '+perf'],
    takehome: ['+gross', '-tax', '-social', '-union', '+commute'],
    spend: ['+*methods'],
    remain: ['+prevRemain', '+takehome', '-spend', '-mizuho', '-nisa_t', '-nisa_g'],
    mizuhoBal: ['+prev:mizuhoBal', '+mizuho', '+mizuho_in'],
    nisaP: ['+prev:nisaP', '+nisa_t', '+nisa_g', '+nisa_adj'],
    nisaV: ['+prev:nisaV', '+prev:profit', '+nisa_t', '+nisa_g', '+nisa_adj'],
    total: ['+remain', '+mizuhoBal', '+nisaP'],
    delta: ['+total', '-prev:total'],
    huBal: ['+prev:huBal', '+m:hu'],
  };
  function formulasOf(s) {
    const out = {}; const cus = (s && s.formulas) || {};
    for (const k in DEFAULT_FORMULAS) out[k] = Array.isArray(cus[k]) ? cus[k] : DEFAULT_FORMULAS[k];
    return out;
  }
  function parseTerm(t) {
    const sign = t[0] === '-' ? -1 : 1; let key = t.replace(/^[+-]/, ''); let prev = false;
    if (key.startsWith('prev:')) { prev = true; key = key.slice(5); }
    return { sign, key, prev };
  }
  // 公式 key 使用 terms 后，是否会形成循环引用（同一个月内互相依赖）；返回循环路径或 null
  function formulaCycle(s, key, terms) {
    const F = formulasOf(s); F[key] = terms;
    const seen = new Set();
    const walk = (k, path) => {
      if (path.includes(k)) return [...path, k];
      if (!F[k] || seen.has(k)) return null;
      seen.add(k);
      for (const t of F[k]) { const p = parseTerm(t); if (p.prev) continue; const c = walk(p.key, [...path, k]); if (c) return c; }
      return null;
    };
    for (const t of terms) { const p = parseTerm(t); if (p.prev) continue; const c = walk(p.key, [key]); if (c) return c; }
    return null;
  }

  // ---- 默认分类与支付方式 ----
  const DEFAULT_CATS = [
    { id: 'fixed', name: '固定費', parent: null },
    { id: 'rent', name: '家賃', parent: 'fixed' },
    { id: 'water', name: '水道代', parent: 'fixed' },
    { id: 'electric', name: '電気代', parent: 'fixed' },
    { id: 'gas', name: 'ガス代', parent: 'fixed' },
    { id: 'internet', name: 'インターネット', parent: 'fixed' },
    { id: 'mobile', name: '携帯（楽天モバイル）', parent: 'fixed' },
    { id: 'fit365', name: 'fit365', parent: 'fixed' },
    { id: 'youtube', name: 'Youtube', parent: 'fixed' },
    { id: 'amazon', name: 'Amazon会費', parent: 'fixed' },
    { id: 'sub_other', name: 'サブスク（その他）', parent: 'fixed' },
    { id: 'living', name: '生活費', parent: null },
    { id: 'living_other', name: '生活費（未分類）', parent: 'living' },
    { id: 'food', name: '食費', parent: 'living' },
    { id: 'daily', name: '日用品', parent: 'living' },
    { id: 'beauty', name: '美容費', parent: 'living' },
    { id: 'carcat', name: '車', parent: null },
    { id: 'car', name: '車関連', parent: 'carcat' },
    { id: 'othercat', name: 'その他', parent: null },
    { id: 'other', name: 'その他', parent: 'othercat' },
  ];
  const DEFAULT_METHODS = [
    { id: 'aeon', name: 'イオンVISA', kind: 'total', def: 'living_other', items: [] },
    { id: 'seven', name: 'セブンVISA', kind: 'total', def: 'living_other', items: [] },
    { id: 'master', name: 'Master_あお', kind: 'total', def: 'living_other', items: [] },
    { id: 'vpass', name: 'Vpass', kind: 'total', def: 'living_other', items: [] },
    { id: 'paypay', name: 'Paypay', kind: 'total', def: 'living_other', items: [] },
    { id: 'cash', name: '現金', kind: 'total', def: 'living_other', items: [] },
    { id: 'jcb', name: 'JCB_MIZUHO', kind: 'total', def: 'living_other', items: [] },
    { id: 'hu', name: '胡 (711)', kind: 'total', def: 'living_other', items: [] },
    { id: 'bank', name: '口座引落・その他', kind: 'items', def: 'living_other', items: [] },
  ];
  const clone = (x) => JSON.parse(JSON.stringify(x));

  const n = (x) => (typeof x === 'number' && isFinite(x) ? x : 0);
  const has = (v, k) => v && typeof v[k] === 'number' && isFinite(v[k]);

  function ymAdd(ym, d) {
    const [y, m] = ym.split('-').map(Number);
    const t = y * 12 + (m - 1) + d;
    return `${Math.floor(t / 12)}-${String((t % 12) + 1).padStart(2, '0')}`;
  }
  function ymRange(a, b) { const r = []; for (let x = a; x <= b; x = ymAdd(x, 1)) r.push(x); return r; }
  function fiscalYear(ym) { const [y, m] = ym.split('-').map(Number); return m >= 4 ? y : y - 1; }

  // ---- 分类树工具（任意层级；同级顺序 = cats 数组中的顺序）----
  function catTree(cats) {
    const ids = new Set(cats.map((c) => c.id));
    const kids = {};
    cats.forEach((c) => { const p = c.parent && c.parent !== c.id && ids.has(c.parent) ? c.parent : ''; (kids[p] = kids[p] || []).push(c); });
    const seen = new Set();
    const build = (c, depth) => {
      seen.add(c.id);
      return { ...c, depth, children: (kids[c.id] || []).filter((x) => !seen.has(x.id)).map((x) => build(x, depth + 1)) };
    };
    const roots = (kids[''] || []).map((c) => build(c, 0));
    cats.forEach((c) => { if (!seen.has(c.id)) roots.push(build({ ...c, parent: null }, 0)); });   // 循环引用 → 当作顶级
    return roots;
  }
  // 深度优先展开：[{...cat, depth, children}]
  function catFlat(cats) {
    const out = [];
    const walk = (n) => { out.push(n); n.children.forEach(walk); };
    catTree(cats).forEach(walk);
    return out;
  }
  // 可分配的分类 = 没有下级的分类
  function leafCats(cats) { return catFlat(cats).filter((n) => !n.children.length); }
  function catNode(cats, id) { return catFlat(cats).find((n) => n.id === id) || null; }
  // 自身 + 所有下级的 id
  function catDesc(cats, id) {
    const n = catNode(cats, id); if (!n) return [id];
    const out = []; const walk = (x) => { out.push(x.id); x.children.forEach(walk); }; walk(n); return out;
  }
  function firstLeaf(cats, id) {
    let n = catNode(cats, id); if (!n) return null;
    while (n.children.length) n = n.children[0];
    return n.id;
  }
  // 支出项目：每个支付方式下的一行（如 イオンVISA → fit365），有自己的名称，归入任意一级分类
  function itemOf(s, mid, id) { const m = (s.methods || []).find((x) => x.id === mid); return m ? (m.items || []).find((i) => i.id === id) || null : null; }
  // 从顶级到自身的祖先链（含自身）
  function catPath(cats, id) {
    const by = Object.fromEntries(cats.map((c) => [c.id, c]));
    const out = []; const seen = new Set();
    let c = by[id];
    while (c && !seen.has(c.id)) { seen.add(c.id); out.unshift(c); c = c.parent ? by[c.parent] : null; }
    return out;
  }
  function catTop(cats, id) { const p = catPath(cats, id); return p.length ? p[0].id : null; }

  function computeMonth(v, prev, s) {
    const g = (k) => n(v[k]);
    const cats = s.cats, methods = s.methods;
    const catIds = new Set(cats.map((c) => c.id));
    const roots = catTree(cats);
    const fallback = roots[0] ? roots[0].id : null;
    const r = {};
    // 计算格也可以手动填写：'ov:<计算键>' 有数值时覆盖公式（后面依赖它的合计也跟着用这个值）
    const o = (key, calc) => (has(v, `ov:${key}`) ? v[`ov:${key}`] : calc);

    // 支付方式 → 项目 → 分类（金额只挂在项目上；分类合计 = 其下所有项目 + 卡的余额）
    const direct = {}; const byCat = {};
    const add = (cid, mid, amt) => {
      if (!amt) return;
      if (!catIds.has(cid)) cid = fallback;   // 分类已不存在 → 第一个顶级分类
      if (cid == null) return;
      direct[cid] = (direct[cid] || 0) + amt;
      (byCat[cid] = byCat[cid] || {})[mid] = (byCat[cid][mid] || 0) + amt;
    };
    let spend = 0;
    for (const m of methods) {
      const pre = `a:${m.id}:`;
      const its = Object.fromEntries((m.items || []).map((i) => [i.id, i]));
      let alloc = 0;
      for (const k in v) {
        if (k.startsWith(pre) && has(v, k)) { const x = k.slice(pre.length); alloc += v[k]; add(its[x] ? its[x].cat : x, m.id, v[k]); }
      }
      const total = m.kind === 'total' && has(v, `t:${m.id}`) ? v[`t:${m.id}`] : o(`m:${m.id}`, alloc);
      const rem = total - alloc;
      if (rem) add(m.def, m.id, rem);
      r[`m:${m.id}`] = total; r[`rem:${m.id}`] = m.kind === 'total' ? rem : 0;   // 手填合计与项目之差也计入「其余」分类
      spend += total;
    }
    const tot = (nd) => (r[`c:${nd.id}`] = o(`c:${nd.id}`, (direct[nd.id] || 0) + nd.children.reduce((a, c) => a + tot(c), 0)));
    roots.forEach(tot);
    r.byCat = byCat;
    r['*methods'] = spend;
    r.saving = g('mizuho') + g('nisa_t') + g('nisa_g');
    r.nisaAdj = -(n(r['m:jcb']) + n(r['m:hu']));   // JCB / 胡 的立替回收 → NISA（与 Excel 相同）

    // 按公式计算各行（顺序由依赖关系自动决定；循环引用的项按 0 计并记在 r.cycle）
    const F = formulasOf(s), state = {};
    const get = (key) => {
      if (state[key] === 2) return r[key];
      if (F[key]) {
        if (state[key] === 1) { r.cycle = key; return 0; }
        state[key] = 1;
        let x;
        if (BAL_OV[key] && has(v, BAL_OV[key])) x = v[BAL_OV[key]];
        else if (has(v, `ov:${key}`)) x = v[`ov:${key}`];
        else x = F[key].reduce((a, t) => { const p = parseTerm(t); return a + p.sign * (p.prev ? n(prev[p.key]) : get(p.key)); }, 0);
        r[key] = x; state[key] = 2; return x;
      }
      if (key === 'nisa_adj') return has(v, 'nisa_adj') ? v.nisa_adj : r.nisaAdj;
      if (key === 'profit') { if (!('profitCalc' in r)) r.profitCalc = get('nisaV') * n(s.monthlyReturn); return has(v, 'profit') ? v.profit : r.profitCalc; }
      if (key in r) return n(r[key]);
      return g(key);
    };
    Object.keys(F).forEach(get);
    r.profitCalc = get('nisaV') * n(s.monthlyReturn);
    r.profit = has(v, 'profit') ? v.profit : r.profitCalc;
    r.totalValue = r.remain + r.mizuhoBal + r.nisaV;
    return r;
  }

  function computeAll(data) {
    const s = data.settings || {};
    const keys = Object.keys(data.months || {}).sort();
    const out = {};
    if (!keys.length) return { months: [], res: out };
    const months = ymRange(keys[0], keys[keys.length - 1]);
    let prev = { remain: n(s.startRemain), mizuhoBal: n(s.startMizuho), nisaP: n(s.startNisaP), nisaV: n(s.startNisaV), profit: 0, huBal: n(s.startHu) };
    prev.total = prev.remain + prev.mizuhoBal + prev.nisaP;
    for (const ym of months) {
      const m = data.months[ym] || { v: {} };
      const r = computeMonth(m.v || {}, prev, s);
      out[ym] = r;
      if (m.plan) out[ym].planRes = computeMonth({ ...(m.v || {}), ...m.plan }, prev, s);   // 计划可能只记录了部分格（逐格确认实绩时），其余格用实际值
      prev = r;
    }
    return { months, res: out };
  }

  // ---- 表格布局（由设置动态生成）----
  function buildLayout(s) {
    const L = [];
    L.push({ c: 'prevRemain', l: '先月残り', cls: 'bal' });
    L.push({ h: '収入（ゆうちょ）' });
    L.push({ c: 'takehome', l: 'IBS 手取り', cls: 'sum strong' });
    L.push({ c: 'gross', l: '収入（総支給）', cls: 'sum', lvl: 1 });
    L.push({ c: 'base', l: '基本給', cls: 'sum', lvl: 2 });
    ['age', 'edu', 'duty', 'skill', 'base_other'].forEach((i) => L.push({ i, lvl: 3 }));
    ['overtime', 'adjust_in', 'bonus', 'perf'].forEach((i) => L.push({ i, lvl: 2 }));
    ['tax', 'social', 'union'].forEach((i) => L.push({ i, lvl: 1, neg: true }));
    L.push({ i: 'commute', lvl: 1 });

    L.push({ h: '支出（分類別・自動集計）' });
    L.push({ c: 'spend', l: '支出合計', cls: 'sum strong total' });
    // 每个分类下列出计入它的项目（只读镜像，金额在支付方式下输入）；分类已不存在的项目按计算规则归入第一个顶级分类
    const catIdSet = new Set(s.cats.map((c) => c.id));
    const rootId = (catTree(s.cats)[0] || {}).id;
    const eff = (cid) => (catIdSet.has(cid) ? cid : rootId);
    catFlat(s.cats).forEach((nd) => {
      L.push({ c: `c:${nd.id}`, l: nd.name, cls: nd.depth ? 'sum' : 'sum strong', lvl: nd.depth, cat: nd.id });
      s.methods.forEach((m) => {
        (m.items || []).forEach((it) => {
          if (eff(it.cat) === nd.id) L.push({ mir: `a:${m.id}:${it.id}`, l: it.name, via: m.name, lvl: nd.depth + 1, cat: nd.id, method: m.id, item: it.id, cls: 'mirror', lost: !catIdSet.has(it.cat) });
        });
        if (m.kind === 'total' && eff(m.def) === nd.id) L.push({ mir: `rem:${m.id}`, l: '其余（未分配）', via: m.name, lvl: nd.depth + 1, cat: nd.id, remOf: m.id, cls: 'mirror' });
      });
    });
    L.push({ addCat: true });

    L.push({ h: '支払方法別（入力）' });
    s.methods.forEach((m) => {
      if (m.kind === 'total') L.push({ i: `t:${m.id}`, l: `${m.name}（合計・請求額）`, cls: 'card strong', method: m.id });
      else L.push({ c: `m:${m.id}`, l: `${m.name}（合計）`, cls: 'card strong sum', method: m.id });
      (m.items || []).forEach((it) => L.push({ i: `a:${m.id}:${it.id}`, l: `→ ${it.name}`, lvl: 1, method: m.id, cat: it.cat, rid: it.id, item: it.id }));
      if (m.kind === 'total') L.push({ c: `rem:${m.id}`, l: '→ 未分配（余额自动）', lvl: 1, cls: 'rem', method: m.id, cat: m.def, remOf: m.id });
      L.push({ addRow: m.id, lvl: 1 });
    });
    L.push({ addMethod: true });

    L.push({ h: '貯蓄・投資' });
    ['mizuho_in', 'mizuho', 'nisa_t', 'nisa_g'].forEach((i) => L.push({ i }));
    L.push({ i: 'nisa_adj', auto: 'nisaAdj', hint: '空欄なら −(JCB+胡)' });
    L.push({ h: '残高' });
    L.push({ c: 'remain', l: '今月残り', ov: 'ov_remain', cls: 'bal strong' });
    L.push({ c: 'mizuhoBal', l: 'Mizuho貯金', ov: 'ov_mizuho', cls: 'bal' });
    L.push({ c: 'nisaP', l: 'NISA元金', ov: 'ov_nisaP', cls: 'bal' });
    L.push({ c: 'nisaV', l: 'NISA運用資産', ov: 'ov_nisaV', cls: 'bal' });
    L.push({ i: 'profit', auto: 'profitCalc', hint: '空欄なら 運用資産×月利' });
    L.push({ c: 'total', l: 'SUM（残り+貯金+NISA元金）', cls: 'bal strong total' });
    L.push({ c: 'delta', l: '増減', cls: 'sum' });
    L.push({ c: 'huBal', l: '胡 (711) 残高', ov: 'ov_hu', cls: 'bal' });
    L.forEach((row) => { if (row.i && !row.l) row.l = INPUTS[row.i]; });
    // 其余计算行也可手动覆盖（「未分配」由合计减项目得出，不单独覆盖）
    L.forEach((row) => { if (row.c && !row.ov && !row.remOf) row.ov = `ov:${row.c}`; });
    // 自定义项目名（settings.labels）：区块标题 + 收入 / 储蓄 / 余额等固定行
    // （分类与支付方式的行名来自分类、支付方式本身的名称，不在这里改）
    const lab = s.labels || {};
    L.forEach((row) => {
      if (row.h) { row.lk = 'h:' + row.h; row.dl = row.h; row.hl = lab[row.lk] || row.h; }
      else if ((row.i || row.c) && !row.method && !row.cat) { row.lk = row.i || row.c; row.dl = row.l; if (lab[row.lk]) row.l = lab[row.lk]; }
    });
    return L;
  }

  // ---- v1 → v2 迁移（保持所有合计不变）----
  const V1_MAP = {
    aeon_total: 't:aeon', seven_total: 't:seven', master: 't:master', vpass: 't:vpass', paypay: 't:paypay',
    cash: 't:cash', jcb: 't:jcb', hu: 't:hu',
    aeon_mobile: 'a:aeon:mobile', aeon_youtube: 'a:aeon:youtube', aeon_electric: 'a:aeon:electric', aeon_gas: 'a:aeon:gas',
    aeon_internet: 'a:aeon:internet', aeon_fit365: 'a:aeon:fit365', aeon_amazon: 'a:aeon:amazon', aeon_sub: 'a:aeon:sub_other', aeon_car: 'a:aeon:car',
    seven_internet: 'a:seven:internet', seven_electric: 'a:seven:electric', seven_gas: 'a:seven:gas',
    rent: 'a:bank:rent', water: 'a:bank:water', bank_sub: 'a:bank:sub_other', living_adjust: 'a:bank:living_other',
    car: 'a:bank:car', other: 'a:bank:other',
  };
  function migrateValues(v) {
    const out = {};
    for (const k in v) out[V1_MAP[k] || k] = v[k];
    // 有明细却没填合计的卡：v1 视合计为 0 → 明确写 0 以保持合计不变
    ['aeon', 'seven'].forEach((mid) => {
      if (!(`t:${mid}` in out) && Object.keys(out).some((k) => k.startsWith(`a:${mid}:`))) out[`t:${mid}`] = 0;
    });
    return out;
  }
  function migrate(d) {
    if (!(d.version >= 2)) migrate2(d);
    if (d.version < 3) migrate3(d);
    return d;
  }
  // v2 → v3：支付方式下的行全部变成「项目」（id 不变，金额 key 不变）；
  // 旧规则「有下级的分类 → 第一个最下级分类」在这里一次性落实，保证所有合计不变
  function migrate3(d) {
    const s = d.settings = d.settings || {};
    const cats = s.cats = s.cats || clone(DEFAULT_CATS);
    const exists = new Set(cats.map((c) => c.id));
    const leaf0 = (leafCats(cats)[0] || {}).id;
    const fixCat = (id) => (exists.has(id) ? firstLeaf(cats, id) || id : leaf0);
    const global = Object.fromEntries((s.items || []).map((i) => [i.id, i]));
    (s.methods = s.methods || clone(DEFAULT_METHODS)).forEach((m) => {
      const ids = [...(m.rows || [])];
      const pre = `a:${m.id}:`;
      for (const ym in d.months || {}) {
        const mo = d.months[ym];
        [mo.v, mo.plan].forEach((v) => { if (v) for (const k in v) if (k.startsWith(pre) && !ids.includes(k.slice(pre.length))) ids.push(k.slice(pre.length)); });
      }
      m.items = ids.map((id) => {
        if (global[id]) return { id, name: global[id].name, cat: fixCat(global[id].cat) };
        const c = cats.find((x) => x.id === id);
        return { id, name: c ? c.name : id, cat: fixCat(id) };
      });
      delete m.rows;
      if (m.kind === 'total' || m.def) m.def = fixCat(m.def);
    });
    delete s.items;
    d.version = 3;
    return d;
  }
  function migrate2(d) {
    d.settings = d.settings || {};
    d.settings.cats = clone(DEFAULT_CATS);
    d.settings.methods = clone(DEFAULT_METHODS);
    const used = {};
    for (const ym in d.months || {}) {
      const m = d.months[ym];
      m.v = migrateValues(m.v || {});
      if (m.plan) m.plan = migrateValues(m.plan);
      const notes = {};
      for (const k in m.notes || {}) notes[V1_MAP[k] || k] = m.notes[k];
      m.notes = notes;
      for (const k in m.v) if (k.startsWith('a:')) used[k] = true;
    }
    // 各支付方式显示用过的分类行（按分类顺序）
    const order = d.settings.cats.map((c) => c.id);
    d.settings.methods.forEach((m) => {
      m.rows = order.filter((cid) => used[`a:${m.id}:${cid}`]);
      delete m.items;
    });
    d.version = 2;
    return d;
  }
  function defaultSettings() {
    return { startRemain: 0, startMizuho: 0, startNisaP: 0, startNisaV: 0, startHu: 0, monthlyReturn: 0.015,
      targets: { remain: 1000000, mizuho: 1000000, nisaV: 2800000 }, cats: clone(DEFAULT_CATS), methods: clone(DEFAULT_METHODS) };
  }

  const api = { INPUTS, OVERRIDES, DEFAULT_FORMULAS, formulasOf, parseTerm, formulaCycle, DEFAULT_CATS, DEFAULT_METHODS, computeAll, computeMonth, buildLayout, catTree, leafCats, catTop, catFlat, catNode, catDesc, firstLeaf, catPath, itemOf,
    migrate, defaultSettings, ymAdd, ymRange, fiscalYear };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Engine = api;
})(typeof window !== 'undefined' ? window : globalThis);
