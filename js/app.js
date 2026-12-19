/* 记账 App — 数据只保存在本浏览器 (localStorage)，可导出/导入 JSON */
(function () {
  'use strict';
  const E = window.Engine, C = window.Charts;
  const KEY = 'expense-tracker-v1';
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const yen = (x) => (x < 0 ? '−' : '') + '¥' + Math.abs(Math.round(x)).toLocaleString('ja-JP');
  const plain = (x) => (x < 0 ? '−' : '') + Math.abs(Math.round(x)).toLocaleString('ja-JP');
  const thisYm = (() => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; })();
  const ymLabel = (ym) => `${ym.slice(0, 4)}年${+ym.slice(5)}月`;

  let data = load();
  let calc = E.computeAll(data);
  const view = { tab: 'dash', fy: null, scroll: null };
  // 界面偏好（折叠状态等）只保存在本机，不同步
  const UIKEY = 'expense-tracker-ui';
  const ui = (() => { try { return { collapsed: { 'r:base': true }, hideEmpty: false, ...(JSON.parse(localStorage.getItem(UIKEY)) || {}) }; } catch (e) { return { collapsed: { 'r:base': true }, hideEmpty: false }; } })();
  const saveUi = () => localStorage.setItem(UIKEY, JSON.stringify(ui));

  function defaults() {
    return { app: 'expense-tracker', version: 2, settings: E.defaultSettings(), months: {} };
  }
  function load() {
    try { const d = JSON.parse(localStorage.getItem(KEY)); if (d && d.months) return normalize(d); } catch (e) { /* ignore */ }
    return defaults();
  }
  function normalize(d) {
    E.migrate(d);   // v1（Excel 行结构）→ v2（支付方式 × 分类）
    const base = defaults();
    d.settings = { ...base.settings, ...(d.settings || {}), targets: { ...base.settings.targets, ...((d.settings || {}).targets || {}) } };
    d.settings.methods.forEach((m) => { m.rows = m.rows || []; });
    for (const ym in d.months) {
      const m = d.months[ym];
      m.v = m.v || {}; m.notes = m.notes || {};
      if (m.status !== 'actual' && m.status !== 'forecast') m.status = ym <= thisYm ? 'actual' : 'forecast';
    }
    return d;
  }
  // 撤销 / 重做：保存每次修改前的快照（只在本次打开页面期间有效）
  let lastJson = JSON.stringify(data);
  const undoStack = [], redoStack = [];
  function save(msg, opts = {}) {
    const json = JSON.stringify(data);
    if (!opts.noHistory && json !== lastJson) {
      undoStack.push(lastJson); if (undoStack.length > 50) undoStack.shift();
      redoStack.length = 0;
    }
    lastJson = json;
    localStorage.setItem(KEY, json);
    calc = E.computeAll(data);
    render();
    if (msg) toast(msg, opts.undoable ? { label: '撤销', fn: undo } : null);
    if (!opts.noSync && window.Sync) Sync.markDirty();
  }
  function restore(json, msg) {
    data = normalize(JSON.parse(json));
    lastJson = json;
    localStorage.setItem(KEY, json);
    calc = E.computeAll(data);
    render(); toast(msg);
    if (window.Sync) Sync.markDirty();
  }
  function undo() { if (!undoStack.length) { toast('没有可撤销的操作'); return; } redoStack.push(lastJson); restore(undoStack.pop(), '已撤销'); }
  function redo() { if (!redoStack.length) { toast('没有可重做的操作'); return; } undoStack.push(lastJson); restore(redoStack.pop(), '已重做'); }
  // 云端数据到达（来自其他设备）
  function setDataFromSync(d) {
    closePop();
    data = normalize(d); view.fy = null;
    undoStack.length = 0; redoStack.length = 0;
    save('已载入云端最新账本', { noSync: true, noHistory: true });
  }
  function toast(msg, action) {
    document.querySelectorAll('.toast').forEach((x) => x.remove());
    const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg;
    if (action) { const b = document.createElement('button'); b.textContent = action.label; b.onclick = () => { t.remove(); action.fn(); }; t.appendChild(b); }
    document.body.appendChild(t); setTimeout(() => t.remove(), action ? 5000 : 2200);
  }
  const isFc = (ym) => (data.months[ym] || {}).status === 'forecast';
  const monthsList = () => calc.months;
  const lastActual = () => { const a = monthsList().filter((ym) => !isFc(ym)); return a[a.length - 1] || monthsList()[0]; };
  const ensureMonth = (ym) => (data.months[ym] = data.months[ym] || { status: ym <= thisYm ? 'actual' : 'forecast', v: {}, notes: {} });

  // ---------------------------------------------------------------- tabs
  document.querySelectorAll('[data-tab]').forEach((b) => b.addEventListener('click', () => { view.tab = b.dataset.tab; render(); window.scrollTo(0, 0); }));
  document.querySelectorAll('[data-qa]').forEach((b) => b.addEventListener('click', () => openQuickAdd()));
  document.addEventListener('click', (e) => { const g = e.target.closest('[data-go]'); if (g) { view.tab = g.dataset.go; render(); window.scrollTo(0, 0); } });
  const isNarrow = () => window.matchMedia('(max-width: 700px)').matches;
  const pageHead = (title, sub, actions = '') => `<div class="pagehead"><div><h1>${title}</h1>${sub ? `<div class="sub">${sub}</div>` : ''}</div>${actions ? `<div class="actions">${actions}</div>` : ''}</div>`;

  function render() {
    closePop();
    inlineEd = null;
    const sy = window.scrollY;
    document.querySelectorAll('[data-tab]').forEach((b) => b.classList.toggle('on', b.dataset.tab === view.tab));
    renderBanner();
    const app = $('#app');
    if (!monthsList().length && view.tab !== 'data') { app.innerHTML = emptyHtml(); bindEmpty(); return; }
    ({ dash: renderDash, table: renderTable, plan: renderPlan, data: renderData })[view.tab](app);
    window.scrollTo(0, sy);
  }

  // 已到来但仍是「预测」的月份 → 提示转为实绩
  function renderBanner() {
    const due = monthsList().filter((ym) => ym <= thisYm && isFc(ym));
    const b = $('#banner');
    if (!due.length) { b.innerHTML = ''; return; }
    b.innerHTML = `<div class="note-bar"><span>${due.map(ymLabel).join('、')} 已经到来，但仍是<b>预测</b>。转为实绩后，当前预测值会保存为「计划」，用于预实对比。</span>
      <button class="btn small primary" id="toActual">转为实绩</button></div>`;
    $('#toActual').onclick = () => { due.forEach((ym) => setStatus(ym, 'actual')); save(`${due.length} 个月已转为实绩`); };
  }

  function setStatus(ym, st) {
    const m = ensureMonth(ym);
    if (m.status === st) return;
    if (st === 'actual') m.plan = { ...m.v };
    else delete m.plan;
    m.status = st;
  }

  // ---------------------------------------------------------------- empty
  function emptyHtml() {
    return `${pageHead('欢迎', '')}<div class="card empty"><h2>还没有数据</h2>
      <p>导入由 <code>tools/build_data.js</code> 从 记账.xlsx 生成的 <code>my-data.json</code>，或从当前月开始一份空白账本。数据只保存在本浏览器中，不会上传。</p>
      <div class="row" style="justify-content:center">
        <button class="btn primary" id="eImport">导入 JSON</button>
        <button class="btn" id="eBlank">从 ${ymLabel(thisYm)} 开始（含 12 个月预测）</button>
        <button class="btn" id="eDemo">载入演示数据</button>
      </div></div>`;
  }
  function bindEmpty() {
    $('#eImport').onclick = () => $('#fileIn').click();
    $('#eBlank').onclick = () => { data = defaults(); E.ymRange(thisYm, E.ymAdd(thisYm, 12)).forEach(ensureMonth); save('已创建空白账本'); view.tab = 'table'; render(); };
    $('#eDemo').onclick = () => { data = demo(); save('已载入演示数据（虚构数字）'); };
  }

  // ---------------------------------------------------------------- dashboard
  function renderDash(app) {
    const months = monthsList();
    const cur = lastActual();
    const r = calc.res[cur];
    const prevYm = E.ymAdd(cur, -1);
    const pr = calc.res[prevYm];
    const t = data.settings.targets;
    const kpi = (label, val, target, d) => {
      const pct = target ? Math.max(0, Math.min(100, (val / target) * 100)) : null;
      return `<div class="card kpi"><div class="label">${label}</div><div class="value">${yen(val)}</div>
        <div class="meta">${d != null ? `<span class="${d >= 0 ? 'up' : 'down'}">${d >= 0 ? '▲' : '▼'} ${yen(Math.abs(d))}</span> 较上月` : '&nbsp;'}
        ${target ? ` · 目标 ${yen(target)}（${pct.toFixed(0)}%）` : ''}</div>
        ${target ? `<div class="bar"><i style="width:${pct}%"></i></div>` : ''}</div>`;
    };
    // 年度汇总
    const fys = [...new Set(months.map(E.fiscalYear))];
    const fyRows = fys.map((fy) => {
      const ms = months.filter((ym) => E.fiscalYear(ym) === fy);
      const s = (k) => ms.reduce((a, ym) => a + calc.res[ym][k], 0);
      const nf = ms.filter(isFc).length;
      const end = calc.res[ms[ms.length - 1]];
      const cls = nf === ms.length ? 'fc' : nf ? 'mixed' : '';
      return `<tr class="${cls}"><td>${fy}年度</td><td class="small muted">${nf === 0 ? '实绩' : nf === ms.length ? '预测' : `实绩 ${ms.length - nf} / 预测 ${nf}`}</td>
        <td class="num">${plain(s('takehome'))}</td><td class="num">${plain(s('spend'))}</td><td class="num">${plain(s('saving'))}</td>
        <td class="num">${plain(end.total)}</td><td class="num">${plain(end.nisaV)}</td></tr>`;
    }).join('');

    // 柱状图范围：当前月前 12 个月 ~ 后 6 个月
    const ci = months.indexOf(cur);
    const bm = months.slice(Math.max(0, ci - 11), ci + 7);

    app.innerHTML = `
      ${pageHead('概览', `最新实绩月：${ymLabel(cur)}`, '<button class="btn" data-go="table">打开月度表 →</button>')}
      <div class="grid kpis">
        ${kpi(esc(lbl('total', 'SUM（残り＋貯金＋NISA元金）')), r.total, null, pr ? r.total - pr.total : null)}
        ${kpi(esc(lbl('remain', '今月残り（ゆうちょ）')), r.remain, t.remain, pr ? r.remain - pr.remain : null)}
        ${kpi(esc(lbl('mizuhoBal', 'Mizuho貯金')), r.mizuhoBal, t.mizuho, pr ? r.mizuhoBal - pr.mizuhoBal : null)}
        ${kpi(esc(lbl('nisaV', 'NISA運用資産')), r.nisaV, t.nisaV, pr ? r.nisaV - pr.nisaV : null)}
      </div>
      <div class="grid two">
        <div class="card"><h3>资产推移 — 实线=实绩，虚线=预测</h3>
          <div class="chart-legend"><span><i class="sw" style="background:var(--series-1)"></i>SUM（元金ベース）</span><span><i class="sw" style="background:var(--series-2)"></i>NISA運用資産を含む評価額</span><span><i class="sw dash"></i>预测</span></div>
          <div id="chAssets"></div></div>
        <div class="card"><h3>每月 ${esc(lbl('takehome', '手取り'))} vs ${esc(lbl('spend', '支出'))}（含前后月份）</h3>
          <div class="chart-legend"><span><i class="sw box" style="background:var(--series-1)"></i>${esc(lbl('takehome', 'IBS 手取り'))}</span><span><i class="sw box" style="background:var(--series-2)"></i>${esc(lbl('spend', '支出合計'))}</span><span><i class="sw box" style="background:repeating-linear-gradient(45deg,var(--text-3) 0 2px,transparent 2px 5px)"></i>预测</span></div>
          <div id="chFlow"></div></div>
      </div>
      <div class="card" style="margin-top:16px"><h3>${E.fiscalYear(cur)}年度 支出分类（实色=实绩，斜纹=预测）</h3>
        <div class="catbars">${catBars(E.fiscalYear(cur))}</div></div>
      <div class="card" style="margin-top:16px"><h3>年度汇总（4月〜3月）</h3>
        <table class="list"><thead><tr><th>年度</th><th>区分</th><th class="num">手取り合計</th><th class="num">支出合計</th><th class="num">貯蓄・投資</th><th class="num">年度末 SUM</th><th class="num">年度末 NISA運用資産</th></tr></thead>
        <tbody>${fyRows}</tbody></table>
        <p class="small muted">紫色底 = 全部为预测的年度；左侧紫条 = 实绩与预测混合的年度。</p></div>`;

    const css = (v) => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
    C.line($('#chAssets'), {
      months, isForecast: isFc, nowYm: cur, height: 320,
      series: [
        { name: 'SUM', color: css('--series-1'), values: months.map((ym) => calc.res[ym].total) },
        { name: '評価額', color: css('--series-2'), values: months.map((ym) => calc.res[ym].totalValue) },
      ],
    });
    C.bars($('#chFlow'), {
      months: bm, isForecast: isFc, height: 320,
      groups: [
        { name: lbl('takehome', 'IBS 手取り'), color: css('--series-1'), values: bm.map((ym) => calc.res[ym].takehome) },
        { name: lbl('spend', '支出合計'), color: css('--series-2'), values: bm.map((ym) => calc.res[ym].spend) },
      ],
      extraTip: (i) => { const x = calc.res[bm[i]]; return `<div class="r"><span class="k">貯蓄・投資</span><span class="num">${yen(x.saving)}</span></div><div class="r"><span class="k">今月残り</span><span class="num">${yen(x.remain)}</span></div>`; },
    });
  }

  function catBars(fy) {
    const ms = E.ymRange(`${fy}-04`, `${fy + 1}-03`).filter((ym) => calc.res[ym]);
    const sum = (key, fc) => ms.filter((ym) => isFc(ym) === fc).reduce((a, ym) => a + (calc.res[ym][key] || 0), 0);
    const rows = [];
    // 顶级分类 + 下级（只有一个下级时不重复显示）
    E.catFlat(data.settings.cats).forEach((nd) => {
      if (nd.depth && nd.parent) { const p = E.catNode(data.settings.cats, nd.parent); if (p && p.children.length < 2 && !nd.children.length) return; }
      rows.push({ name: nd.name, a: sum(`c:${nd.id}`, false), f: sum(`c:${nd.id}`, true), top: !nd.depth, depth: nd.depth });
    });
    const max = Math.max(1, ...rows.map((r) => Math.max(0, r.a) + Math.max(0, r.f)));
    return rows.filter((r) => r.top || r.a || r.f).map((r) => `<div class="cb ${r.top ? 'top' : ''}" title="实绩 ${yen(r.a)} / 预测 ${yen(r.f)}">
      <span style="${r.top ? '' : `padding-left:${r.depth * 14}px`}">${esc(r.name)}</span>
      <span class="track">${r.a > 0 ? `<i class="a" style="width:${(r.a / max) * 100}%"></i>` : ''}${r.f > 0 ? `<i class="f" style="width:${(r.f / max) * 100}%"></i>` : ''}</span>
      <span class="num">${plain(r.a + r.f)}</span></div>`).join('');
  }

  // ---------------------------------------------------------------- month table
  function renderTable(app) {
    const months = monthsList();
    const fys = [...new Set(months.map(E.fiscalYear))];
    if (view.fy == null || !fys.includes(view.fy)) view.fy = E.fiscalYear(lastActual());
    const fy = view.fy;
    const cols = E.ymRange(`${fy}-04`, `${fy + 1}-03`);
    const res = calc.res;
    const layout = E.buildLayout(data.settings);

    const head = cols.map((ym) => {
      const m = data.months[ym];
      if (!m) return `<th class="colhead"><span class="m">${+ym.slice(5)}月</span><span class="pill" style="opacity:.4">—</span></th>`;
      const fc = m.status === 'forecast';
      return `<th class="colhead ${fc ? 'fc' : ''}${ym === thisYm ? ' now' : ''}" data-ym="${ym}" title="点击切换 实绩/预测"><span class="m">${+ym.slice(5)}月</span><span class="pill ${fc ? 'forecast' : 'actual'}">${fc ? '预测' : '实绩'}</span></th>`;
    }).join('');

    const sumable = (row) => !(row.cls || '').includes('bal') && !row.ov && row.i !== 'profit' && !(row.i || '').startsWith('ov_');
    const S = data.settings;
    const catName = (id) => (S.cats.find((c) => c.id === id) || {}).name || id;
    const methodName = (id) => (S.methods.find((m) => m.id === id) || {}).name || id;
    // 分类单元格提示：来自哪些支付方式
    const catTip = (r, catId) => {
      const ids = E.catDesc(S.cats, catId);
      const agg = {};
      ids.forEach((cid) => Object.entries(r.byCat[cid] || {}).forEach(([mid, v]) => { agg[mid] = (agg[mid] || 0) + v; }));
      return Object.entries(agg).map(([mid, v]) => `${methodName(mid)} ${plain(v)}`).join(' / ');
    };
    const rowKey = (row) => 'r:' + (row.i || row.c || row.addRow || '');
    const nowCls = (ym) => (ym === thisYm ? ' now' : '');
    let secCollapsed = false, hideBelow = null;
    const body = layout.map((row, idx) => {
      if (row.h) {
        const key = 's:' + row.h;
        secCollapsed = !!ui.collapsed[key]; hideBelow = null;
        return `<tr class="h"><td class="lab tg" data-tg="${esc(key)}"><span class="tri">${secCollapsed ? '▸' : '▾'}</span>${esc(row.hl)}<button class="mng" data-mng="${esc('label:' + row.lk)}" title="改名">✎</button></td>${cols.map((ym) => `<td class="${nowCls(ym)}"></td>`).join('')}<td class="yr"></td></tr>`;
      }
      if (secCollapsed) return '';
      const lv = row.lvl || 0;
      if (hideBelow !== null) { if (lv > hideBelow) return ''; hideBelow = null; }
      const next = layout[idx + 1];
      const isParent = !!(next && !next.h && (next.lvl || 0) > lv);
      const collapsed = isParent && !!ui.collapsed[rowKey(row)];
      if (collapsed) hideBelow = lv;
      if (row.addCat || row.addMethod) {
        return `<tr class="add"><td class="lab"><button class="link addbtn" data-new="${row.addCat ? 'cat' : 'method'}">＋ ${row.addCat ? '新建顶级分类' : '新建支付方式'}</button></td>${cols.map((ym) => `<td class="${nowCls(ym)}"></td>`).join('')}<td class="yr"></td></tr>`;
      }
      if (row.addRow) {
        const m = S.methods.find((x) => x.id === row.addRow);
        return `<tr class="add"><td class="lab lvl1"><select class="addSel" data-m="${m.id}"><option value="">＋ 添加支出项目…</option>
          <option value="__item">＋ 新建支出项目（如 fit365）…</option>${itemOptions('', m.rows)}${
          leafOptions('', m.rows)}<option value="__new">＋ 新建分类…</option></select></td>${cols.map(() => '<td></td>').join('')}<td class="yr"></td></tr>`;
      }
      const label = row.l;
      const cls = `${row.cls || ''}`;
      let yr = 0;
      const cells = cols.map((ym) => {
        const m = data.months[ym];
        const r = res[ym];
        if (!m || !r) return '<td></td>';
        const fc = (m.status === 'forecast' ? 'fc' : '') + nowCls(ym);
        let val, kls = 'v num ' + fc, attrs = '', note = '';
        if (row.i) {
          const has = typeof m.v[row.i] === 'number';
          val = has ? m.v[row.i] : row.auto ? r[row.auto] : 0;
          if (!has && row.auto) kls += ' auto';
          if (m.plan && has && m.plan[row.i] === m.v[row.i] && m.v[row.i] !== 0 && m.status === 'actual') kls += ' from-plan';
          note = m.notes[row.i];
          attrs = `data-ym="${ym}" data-k="${row.i}" data-raw="${has ? m.v[row.i] : ''}"`;
        } else {
          val = r[row.c];
          const isCatRow = row.c && row.c.startsWith('c:');
          if (isCatRow) { const tip = catTip(r, row.cat); if (tip) note = tip; }
          if (row.ov) {
            kls += ' ovable';
            attrs = `data-ym="${ym}" data-k="${row.ov}" data-calc="${row.c}" data-raw="${Math.round(val * 100) / 100}"`;
            if (typeof m.v[row.ov] === 'number') kls += ' ov';
            note = m.notes[row.ov];
          } else { kls += ' calc'; attrs = `data-ym="${ym}" data-raw="${Math.round(val * 100) / 100}"`; }
        }
        if (note && !(row.c && row.c.startsWith('c:'))) kls += ' has-note';
        if (val < 0) kls += ' neg';
        if (!val) kls += ' zero';
        yr += val;
        const title = [note, kls.includes(' ov') ? '余额实绩值（覆盖计算值）' : '', kls.includes('auto') ? row.hint : '', kls.includes('from-plan') ? '仍是预测时的计划值' : ''].filter(Boolean).join(' · ');
        return `<td class="${kls}" ${attrs} ${title ? `title="${esc(title)}"` : ''}>${val ? plain(val) : '–'}</td>`;
      }).join('');
      // 隐藏空行：全年度为 0 的叶子行（余额与合计行除外）
      if (ui.hideEmpty && !isParent && !row.ov && !/bal|total/.test(cls) && cols.every((ym) => {
        const m = data.months[ym], r = res[ym]; if (!m || !r) return true;
        return !(row.i ? (typeof m.v[row.i] === 'number' ? m.v[row.i] : row.auto ? r[row.auto] : 0) : r[row.c]);
      })) return '';
      const yrCell = sumable(row) ? `<td class="num yr">${plain(yr)}</td>` : '<td class="yr"></td>';
      const lvl = row.lvl ? `lvl${Math.min(row.lvl, 5)}` : '';
      const tri = isParent ? `<span class="tri">${collapsed ? '▸' : '▾'}</span>` : '<span class="tri"></span>';
      // 支付方式下的行：标出所属大分類
      let badge = '';
      if (row.method && row.cat && (row.i || row.remOf)) {
        const anc = E.catPath(S.cats, row.cat).slice(0, row.item ? undefined : -1);
        if (anc.length) badge = `<span class="catbadge" title="${esc(anc.map((x) => x.name).join(' › '))}">${esc(anc.map((x) => x.name).join(' › '))}</span>`;
      }
      const mng = manageSpec(row);
      const mbtn = mng ? `<button class="mng" data-mng="${esc(mng)}" title="编辑 / 移动 / 删除">✎</button>` : '';
      const shown = row.method && row.i && row.i.startsWith('a:') ? esc(label.replace(/^→ /, '')) : esc(label);
      const dnd = dragSpecOf(row);
      const grip = dnd ? `<span class="grip" data-drag="${esc(dnd)}" title="拖动调整顺序${dnd.startsWith('cat:') ? '（拖到另一分类的中间 = 放到它下面）' : ''}">⠿</span>` : '';
      return `<tr class="${cls}" data-rk="${esc(rowKey(row))}" ${dnd ? `data-drop="${esc(dnd)}"` : ''}><td class="lab ${lvl} ${row.neg ? 'neg-lab' : ''} ${isParent ? 'tg' : ''}" ${isParent ? `data-tg="${esc(rowKey(row))}"` : ''} title="${esc(label)}${isParent ? '（点击折叠/展开）' : ''}">${grip}${tri}${row.method && row.i && row.i.startsWith('a:') ? '<span class="arrow">→</span>' : ''}${shown}${badge}${mbtn}</td>${cells}${yrCell}</tr>`;
    }).join('');

    app.innerHTML = `
      <div class="desk-only">
      ${pageHead('月度表', '单击选中 · 直接输入数字修改 · 双击查看详情与备注', `
        <button class="btn icon" id="undoBtn" title="撤销 (Ctrl+Z)" ${undoStack.length ? '' : 'disabled'}>↶</button>
        <button class="btn icon" id="redoBtn" title="重做 (Ctrl+Y)" ${redoStack.length ? '' : 'disabled'}>↷</button>
        <button class="btn" id="addFc">＋ 延长预测 12 个月</button>`)}
      <div class="toolbar">
        <button class="btn icon" id="fyPrev" ${fys.indexOf(fy) <= 0 ? 'disabled' : ''}>‹</button>
        <select id="fySel" class="btn">${fys.map((y) => `<option value="${y}" ${y === fy ? 'selected' : ''}>${y}年度（${y}.4〜${y + 1}.3）</option>`).join('')}</select>
        <button class="btn icon" id="fyNext" ${fys.indexOf(fy) >= fys.length - 1 ? 'disabled' : ''}>›</button>
        <span class="seg" style="margin-left:8px"><button id="expAll">全部展开</button><button id="colAll">全部折叠</button></span>
        <label class="chk"><input type="checkbox" id="hideEmpty" ${ui.hideEmpty ? 'checked' : ''}> 隐藏空行</label>
        <span id="selInfo" class="muted small" style="margin-left:auto"></span>
        <div class="help"><kbd>↑↓←→</kbd> 移动 · <kbd>Shift</kbd>+方向 多选 · 输入数字直接改 · <kbd>Enter</kbd>/<kbd>F2</kbd> 编辑 · <kbd>Del</kbd> 清除 · <kbd>Ctrl+C/V</kbd> 复制粘贴 · <kbd>Ctrl+Z</kbd> 撤销 · 双击/<kbd>Alt+Enter</kbd> 详情和备注 · 点击月份切换实绩/预测 · <span style="color:var(--ov)">●</span> 余额实绩 · <i>斜体</i> 自动计算</div>
      </div>
      <div class="tbl-wrap"><table class="sheet" style="--labw:${ui.labW || 260}px">
        <thead><tr><th class="lab">项目<span class="colresize" title="拖动调整宽度 · 双击自动适应"></span></th>${head}<th class="yr">年度合计</th></tr></thead>
        <tbody>${body}</tbody></table></div>
      </div>
      ${monthCards(layout)}`;
    $('#undoBtn').onclick = undo; $('#redoBtn').onclick = redo;
    bindDrag(app.querySelector('table.sheet'));
    bindLabResize(app.querySelector('table.sheet'));
    bindMonthCards();

    $('#fyPrev').onclick = () => { view.fy = fys[fys.indexOf(fy) - 1]; render(); };
    $('#fyNext').onclick = () => { view.fy = fys[fys.indexOf(fy) + 1]; render(); };
    $('#fySel').onchange = (e) => { view.fy = +e.target.value; render(); };
    $('#addFc').onclick = extendForecast;
    // 折叠
    app.querySelectorAll('[data-tg]').forEach((td) => td.addEventListener('click', (e) => {
      if (e.target.closest('button,select')) return;
      const k = td.dataset.tg; if (ui.collapsed[k]) delete ui.collapsed[k]; else ui.collapsed[k] = true;
      saveUi(); render();
    }));
    $('#expAll').onclick = () => { ui.collapsed = {}; saveUi(); render(); };
    $('#colAll').onclick = () => {
      layout.forEach((row, i) => { const nx = layout[i + 1]; if (!row.h && nx && !nx.h && (nx.lvl || 0) > (row.lvl || 0)) ui.collapsed[rowKey(row)] = true; });
      saveUi(); render();
    };
    $('#hideEmpty').onchange = (e) => { ui.hideEmpty = e.target.checked; saveUi(); render(); };
    // 保持表格滚动位置（编辑、折叠后不跳回顶部）
    const wrap = $('.tbl-wrap');
    if (view.scroll && view.scroll.fy === fy) { wrap.scrollTop = view.scroll.top; wrap.scrollLeft = view.scroll.left; }
    else {
      view.scroll = null;
      const nowTh = app.querySelector('th.now');   // 首次打开：横向滚到当前月
      if (nowTh) wrap.scrollLeft = Math.max(0, nowTh.offsetLeft - wrap.querySelector('thead .lab').offsetWidth - 92 * 2);
    }
    wrap.addEventListener('scroll', () => { view.scroll = { fy, top: wrap.scrollTop, left: wrap.scrollLeft }; if (editing) positionPop(); });
    app.querySelectorAll('th.colhead[data-ym]').forEach((th) => th.addEventListener('click', () => toggleStatus(th.dataset.ym)));
    // Excel 式：单击选中，双击打开详情编辑
    app.querySelectorAll('.sheet td.v').forEach((td) => {
      td.addEventListener('mousedown', (e) => { if (e.target.closest('input')) return; e.preventDefault(); selectCell(td, e.shiftKey); });
      td.addEventListener('dblclick', () => { if (td.dataset.k) openEditor(td); });
    });
    paintSel();
    app.querySelectorAll('select.addSel').forEach((sel) => sel.addEventListener('change', () => {
      if (!sel.value) return;
      const m = data.settings.methods.find((x) => x.id === sel.dataset.m);
      if (sel.value === '__new') { sel.value = ''; openManage(sel, 'newcat:' + m.id); return; }
      if (sel.value === '__item') { sel.value = ''; openManage(sel, 'newitem:' + m.id); return; }
      m.rows = [...m.rows, sel.value];
      save(`已添加：${m.name} → ${refName(sel.value)}`, { undoable: true });
    }));
    app.querySelectorAll('button.mng').forEach((b) => b.addEventListener('click', (e) => { e.stopPropagation(); openManage(b, b.dataset.mng); }));
    app.querySelectorAll('button[data-new]').forEach((b) => b.addEventListener('click', (e) => { e.stopPropagation(); openManage(b, b.dataset.new === 'cat' ? 'newcat' : 'newmethod'); }));
  }

  // 「项目」列宽度：拖动调整，双击自动适应最长的项目名；按设备保存
  function bindLabResize(table) {
    const h = table && table.querySelector('.colresize'); if (!h) return;
    const clamp = (w) => Math.round(Math.max(120, Math.min(640, w)));
    const setW = (w) => table.style.setProperty('--labw', clamp(w) + 'px');
    h.addEventListener('pointerdown', (e) => {
      e.preventDefault(); e.stopPropagation();
      h.setPointerCapture(e.pointerId);
      const x0 = e.clientX, w0 = table.querySelector('thead .lab').getBoundingClientRect().width;
      table.classList.add('resizing');
      const move = (ev) => setW(w0 + ev.clientX - x0);
      const up = (ev) => {
        h.removeEventListener('pointermove', move); h.removeEventListener('pointerup', up); h.removeEventListener('pointercancel', up);
        table.classList.remove('resizing');
        ui.labW = clamp(w0 + ev.clientX - x0); saveUi();
      };
      h.addEventListener('pointermove', move); h.addEventListener('pointerup', up); h.addEventListener('pointercancel', up);
    });
    h.addEventListener('dblclick', (e) => {
      e.stopPropagation();
      // 先缩到最窄，让每个项目名都溢出，scrollWidth 即为完整宽度（含缩进和按钮）
      setW(0);
      table.querySelectorAll('tbody td.lab .mng').forEach((b) => { b.style.opacity = 1; });
      let max = 0;
      table.querySelectorAll('tbody td.lab').forEach((td) => { max = Math.max(max, td.scrollWidth); });
      table.querySelectorAll('tbody td.lab .mng').forEach((b) => { b.style.opacity = ''; });
      max += 4;
      ui.labW = clamp(max); saveUi(); setW(ui.labW);
      toast(`项目栏宽度：${ui.labW}px`);
    });
  }

  function toggleStatus(ym) {
    const m = data.months[ym];
    if (m.status === 'forecast') {
      if (!confirm(`将 ${ymLabel(ym)} 转为「实绩」？\n当前的预测值会保存为「计划」，可在「预实对比」中查看差异。`)) return;
      setStatus(ym, 'actual');
    } else {
      if (!confirm(`将 ${ymLabel(ym)} 改回「预测」？\n（已保存的计划值会被丢弃）`)) return;
      setStatus(ym, 'forecast');
    }
    save();
  }

  function extendForecast() {
    const months = monthsList();
    const last = months[months.length - 1];
    const src = data.months[last];
    const copy = { ...src.v };
    E.OVERRIDES.forEach((k) => delete copy[k]);
    for (let i = 1; i <= 12; i++) {
      const ym = E.ymAdd(last, i);
      data.months[ym] = { status: 'forecast', v: { ...copy }, notes: {} };
    }
    save(`已按 ${ymLabel(last)} 的数值追加 12 个月预测`);
  }

  // ---------------------------------------------------------------- 在月度表中管理分类 / 支付方式 / 支出项目
  // 可拖动的行：分类、支付方式（合计行）、支付方式下的分类行
  function dragSpecOf(row) {
    if (row.c && row.c.startsWith('c:')) return 'cat:' + row.cat;
    if (row.method && ((row.i || '').startsWith('t:') || (row.c || '').startsWith('m:'))) return 'method:' + row.method;
    if (row.i && row.i.startsWith('a:')) return 'alloc:' + row.method + ':' + row.rid;
    return '';
  }
  function manageSpec(row) {
    if (row.c && row.c.startsWith('c:')) return 'cat:' + row.cat;
    if (row.i && row.i.startsWith('a:')) return 'alloc:' + row.i;
    if (row.method && ((row.i || '').startsWith('t:') || (row.c || '').startsWith('m:'))) return 'method:' + row.method;
    if (row.remOf) return 'method:' + row.remOf;
    if (row.lk) return 'label:' + row.lk;
    return '';
  }
  const S_ = () => data.settings;
  const catName = (id) => (S_().cats.find((c) => c.id === id) || {}).name || id;
  const monthsUsing = (pred) => Object.values(data.months).filter((m) => [m.v, m.plan || {}].some((v) => Object.keys(v).some((k) => pred(k) && v[k]))).length;
  const catIdsUnder = (id) => E.catDesc(S_().cats, id);
  const refName = (id) => E.refName(S_(), id);
  const itemsOf = () => (S_().items = S_().items || []);
  // 支出项目的 <option>（显示归入的分类）
  function itemOptions(sel, exclude = []) {
    const its = itemsOf().filter((i) => !exclude.includes(i.id));
    if (!its.length) return '';
    return `<optgroup label="支出项目">${its.map((i) => `<option value="${i.id}" ${i.id === sel ? 'selected' : ''}>${esc(i.name)}（${esc(E.catPath(S_().cats, i.cat).map((x) => x.name).join(' › '))}）</option>`).join('')}</optgroup>`;
  }
  // 分类不再被引用（没有金额、没有下级、不是余额归入、没有行或项目指向）
  function catUnused(id) {
    const S = S_();
    return !catUseCount(id) && !E.catNode(S.cats, id)?.children.length && !S.methods.some((m) => m.def === id || m.rows.includes(id)) && !itemsOf().some((i) => i.cat === id);
  }
  // 有金额的月份数（该分类及其下级，包括归入这些分类的支出项目）
  const catUseCount = (id) => { const ids = catIdsUnder(id); return monthsUsing((k) => k.startsWith('a:') && ids.includes(E.refCat(S_(), k.split(':')[2]))); };
  // 最下级分类的 <option>，按顶级分组，名称显示相对路径（食費 › 外食）
  function leafOptions(sel, exclude = []) {
    const cats = S_().cats;
    return E.catTree(cats).map((t) => {
      const ls = E.leafCats(cats).filter((c) => E.catTop(cats, c.id) === t.id && !exclude.includes(c.id));
      if (!ls.length) return '';
      return `<optgroup label="${esc(t.name)}">${ls.map((c) => {
        const rel = E.catPath(cats, c.id).slice(1).map((x) => x.name).join(' › ') || c.name;
        return `<option value="${c.id}" ${c.id === sel ? 'selected' : ''}>${esc(rel)}</option>`; }).join('')}</optgroup>`;
    }).join('');
  }
  // 上级分类选择：所有分类（排除自身及下级），缩进显示
  const parentSelect = (id, sel, selfId, topLabel = '（顶级分类）') => `<select id="${id}" class="in"><option value="">${topLabel}</option>${
    E.catFlat(S_().cats).filter((n) => !selfId || !E.catDesc(S_().cats, selfId).includes(n.id))
      .map((n) => `<option value="${n.id}" ${n.id === sel ? 'selected' : ''}>${'　'.repeat(n.depth)}${esc(n.name)}</option>`).join('')}</select>`;
  // 结构变化后：支付方式下指向「有下级的分类」的行/金额 → 移到其第一个最下级分类；余额归入同理
  function fixCatRefs() {
    const S = S_();
    const leaves = new Set(E.leafCats(S.cats).map((c) => c.id));
    const exists = new Set(S.cats.map((c) => c.id));
    itemsOf().forEach((it) => { if (!leaves.has(it.cat)) it.cat = (exists.has(it.cat) && E.firstLeaf(S.cats, it.cat)) || [...leaves][0]; });
    S.methods.forEach((m) => {
      const pre = `a:${m.id}:`;
      const used = new Set(m.rows);
      for (const ym in data.months) { const mm = data.months[ym]; [mm.v, mm.plan].forEach((v) => { if (v) for (const k in v) if (k.startsWith(pre)) used.add(k.slice(pre.length)); }); }
      used.forEach((cid) => { if (exists.has(cid) && !leaves.has(cid)) moveAlloc(m.id, cid, E.firstLeaf(S.cats, cid)); });
      if (!leaves.has(m.def)) m.def = (exists.has(m.def) && E.firstLeaf(S.cats, m.def)) || [...leaves][0];
    });
  }
  // 分类 c 将变为有下级的分类，且已有金额 → 询问
  const confirmNest = (pid, childName) => {
    const S = S_();
    if (!pid || E.catNode(S.cats, pid)?.children.length) return true;
    const n = monthsUsing((k) => k.startsWith('a:') && k.split(':')[2] === pid);
    const isDef = S.methods.some((m) => m.def === pid);
    if (!n && !isDef) return true;
    return confirm(`「${catName(pid)}」${n ? `在 ${n} 个月份有金额` : '是余额归入分类'}。加入下级分类后，这些金额会归入「${childName}」。继续？`);
  };
  // 拖动排序：分类（前/后/放入里面）、支付方式（前/后）、支付方式下的行（前/后）
  function moveCat(id, targetId, pos) {
    const S = S_();
    if (id === targetId || E.catDesc(S.cats, id).includes(targetId)) { toast('不能放到自己的下级里'); return false; }
    const c = S.cats.find((x) => x.id === id), t = S.cats.find((x) => x.id === targetId);
    if (!c || !t) return false;
    const np = pos === 'inside' ? t.id : (t.parent || null);
    if (pos === 'inside' && !confirmNest(t.id, c.name)) return false;
    const cats = S.cats.filter((x) => x.id !== id);
    c.parent = np;
    if (pos === 'inside') cats.push(c);
    else cats.splice(cats.indexOf(t) + (pos === 'after' ? 1 : 0), 0, c);
    S.cats = cats;
    fixCatRefs();
    return true;
  }
  function moveListItem(list, id, targetId, pos, key = (x) => x) {
    const item = list.find((x) => key(x) === id), tgt = list.find((x) => key(x) === targetId);
    if (!item || !tgt || item === tgt) return list;
    const out = list.filter((x) => x !== item);
    out.splice(out.indexOf(tgt) + (pos === 'after' ? 1 : 0), 0, item);
    return out;
  }
  function applyDrop(drag, drop, pos) {
    const [dt, ...da] = drag.split(':'), [pt, ...pa] = drop.split(':');
    const S = S_();
    if (dt === 'cat' && pt === 'cat') { if (moveCat(da[0], pa[0], pos)) save(pos === 'inside' ? `「${catName(da[0])}」已放到「${catName(pa[0])}」下` : '分类顺序已更新', { undoable: true }); }
    else if (dt === 'method' && pt === 'method') { S.methods = moveListItem(S.methods, da[0], pa[0], pos, (m) => m.id); save('支付方式顺序已更新', { undoable: true }); }
    else if (dt === 'alloc' && pt === 'alloc' && da[0] === pa[0]) {
      const m = S.methods.find((x) => x.id === da[0]); m.rows = moveListItem(m.rows, da[1], pa[1], pos); save('顺序已更新', { undoable: true });
    }
  }
  const dropOk = (drag, drop) => {
    if (!drag || !drop || drag === drop) return false;
    const [dt, d1] = drag.split(':'), [pt, p1] = drop.split(':');
    if (dt !== pt) return false;
    if (dt === 'cat') return !E.catDesc(S_().cats, d1).includes(p1);
    if (dt === 'alloc') return d1 === p1;
    return true;
  };
  // 通用拖动（指针事件：鼠标和触屏都可用）：[data-drag] 是把手，[data-drop] 是目标
  let dragSpec = null;
  function bindDrag(root) {
    if (!root) return;
    const clear = () => root.querySelectorAll('.dragging,.drop-before,.drop-after,.drop-inside').forEach((x) => x.classList.remove('dragging', 'drop-before', 'drop-after', 'drop-inside'));
    const posOf = (el, y0) => {
      const r = el.getBoundingClientRect(), y = (y0 - r.top) / r.height;
      if (dragSpec && dragSpec.startsWith('cat:')) return y < 0.28 ? 'before' : y > 0.72 ? 'after' : 'inside';
      return y < 0.5 ? 'before' : 'after';
    };
    const scroller = root.closest('.tbl-wrap');
    root.querySelectorAll('[data-drag]').forEach((g) => {
      g.addEventListener('click', (e) => e.stopPropagation());
      g.addEventListener('pointerdown', (e) => {
        if (e.button !== 0) return;
        e.preventDefault(); e.stopPropagation();
        g.setPointerCapture(e.pointerId);
        dragSpec = g.dataset.drag;
        const src = g.closest('[data-drop]');
        let target = null, pos = null, moved = false, timer = null, lastY = e.clientY;
        const x0 = e.clientX, y0 = e.clientY;
        const autoScroll = () => {   // 靠近边缘时自动滚动
          const box = scroller ? scroller.getBoundingClientRect() : { top: 0, bottom: window.innerHeight };
          const dy = lastY < box.top + 40 ? -12 : lastY > box.bottom - 40 ? 12 : 0;
          if (dy) { if (scroller) scroller.scrollTop += dy; else window.scrollBy(0, dy); }
        };
        const move = (ev) => {
          lastY = ev.clientY;
          if (!moved && Math.hypot(ev.clientX - x0, ev.clientY - y0) < 4) return;
          if (!moved) { moved = true; if (src) src.classList.add('dragging'); timer = setInterval(autoScroll, 30); }
          clear(); if (src) src.classList.add('dragging');
          const el = document.elementFromPoint(ev.clientX, ev.clientY);
          const t = el && el.closest('[data-drop]');
          target = t && root.contains(t) && dropOk(dragSpec, t.dataset.drop) ? t : null;
          pos = target ? posOf(target, ev.clientY) : null;
          if (target) target.classList.add('drop-' + pos);
        };
        const up = () => {
          g.removeEventListener('pointermove', move); g.removeEventListener('pointerup', up); g.removeEventListener('pointercancel', up);
          clearInterval(timer); clear();
          const d = dragSpec; dragSpec = null;
          if (moved && target) applyDrop(d, target.dataset.drop, pos);
        };
        g.addEventListener('pointermove', move); g.addEventListener('pointerup', up); g.addEventListener('pointercancel', up);
      });
    });
  }
  // 把某支付方式下的行 from → to（分类或项目 id；金额相加，备注合并；保持行的位置）
  function moveAlloc(mid, from, to) {
    const a = `a:${mid}:${from}`, b = `a:${mid}:${to}`;
    for (const ym in data.months) {
      const m = data.months[ym];
      [m.v, m.plan].forEach((v) => { if (v && typeof v[a] === 'number') { v[b] = (typeof v[b] === 'number' ? v[b] : 0) + v[a]; delete v[a]; } });
      if (m.notes[a]) { m.notes[b] = [m.notes[b], m.notes[a]].filter(Boolean).join(' / '); delete m.notes[a]; }
    }
    const meth = S_().methods.find((x) => x.id === mid);
    meth.rows = [...new Set(meth.rows.includes(from) ? meth.rows.map((r) => (r === from ? to : r)) : [...meth.rows, to])];
  }
  // 原来直接有金额的分类加了第一个下级 → 金额移到这个新下级（fixCatRefs）
  function addCat(name, parent) {
    const id = newId();
    S_().cats.push({ id, name, parent: parent || null });   // 同级顺序 = 数组顺序 → 放在最后
    fixCatRefs();
    return id;
  }
  const catSelect = (id, sel, opts = {}) => `<select id="${id}" class="in">${leafOptions(sel, opts.exclude || [])}${opts.allowNew ? '<option value="__new">＋ 新建分类…</option>' : ''}</select>`;

  function showPop(anchor, html) {
    const p = $('#pop'); p.innerHTML = html; p.hidden = false; editing = null;
    const r = anchor.getBoundingClientRect();
    p.style.left = Math.max(8, Math.min(r.left + window.scrollX, window.scrollX + document.documentElement.clientWidth - 320)) + 'px';
    p.style.top = r.bottom + window.scrollY + 4 + 'px';
    const f = p.querySelector('input,select'); if (f) { f.focus({ preventScroll: true }); if (f.select) f.select(); }
    p.querySelectorAll('input').forEach((i) => i.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); const b = p.querySelector('.btn.primary'); if (b) b.click(); } }));
    return p;
  }

  // 自定义名称：优先 settings.labels，否则默认名
  const lbl = (key, def) => ((data.settings.labels || {})[key] || def);
  function setLabel(key, name) {
    const S = S_(); S.labels = { ...(S.labels || {}) };
    if (name) S.labels[key] = name; else delete S.labels[key];
  }
  function openManage(anchor, spec) {
    const [type, ...rest] = spec.split(':');
    const S = S_();
    if (type === 'label') {
      const key = rest.join(':');
      const row = E.buildLayout(S).find((r) => r.lk === key); if (!row) return;
      const cur = row.h ? row.hl : row.l;
      const custom = !!(S.labels || {})[key];
      showPop(anchor, `<h4>${row.h ? '区块标题' : '项目名'}</h4>
        <div class="sub">默认名称：${esc(row.dl)}</div>
        <label>名称</label><input type="text" id="mName" value="${esc(cur)}" autocomplete="off">
        <div class="row">
          <button class="btn small" id="mDefault" ${custom ? '' : 'disabled'}>恢复默认</button>
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">保存</button></div>
        <div class="hint">只改显示名称，金额和计算不变；名称会随同步保存到其他设备。</div>`);
      const inp = $('#mName'); inp.focus(); inp.select();
      const ok = () => { const name = inp.value.trim(); setLabel(key, name && name !== row.dl ? name : ''); save('名称已更新', { undoable: true }); };
      $('#mOk').onclick = ok;
      inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ok(); } });
      $('#mCancel').onclick = closePop;
      $('#mDefault').onclick = () => { setLabel(key, ''); save('已恢复默认名称', { undoable: true }); };
      return;
    }
    if (type === 'cat') {
      const c = S.cats.find((x) => x.id === rest[0]); if (!c) return;
      const nd = E.catNode(S.cats, c.id), used = catUseCount(c.id);
      const isTop = !nd.depth, hasKids = nd.children.length > 0;
      const defUsers = [...S.methods.filter((m) => catIdsUnder(c.id).includes(m.def)).map((m) => m.name + '（余额归入）'),
        ...itemsOf().filter((i) => catIdsUnder(c.id).includes(i.cat)).map((i) => '项目 ' + i.name)];
      const path = E.catPath(S.cats, c.id).slice(0, -1).map((x) => x.name).join(' › ');
      const p = showPop(anchor, `<h4>分类：${esc(c.name)}</h4>
        <div class="sub">${path ? esc(path) + ' › ' : '顶级 · '}${hasKids ? `${nd.children.length} 个下级 · ` : ''}${used ? `${used} 个月份有金额` : '尚无金额'}</div>
        <label>名称</label><input type="text" id="mName" value="${esc(c.name)}">
        <label>上级分类</label>${parentSelect('mParent', c.parent || '', c.id)}
        <div class="row">
          <button class="btn small" id="mAddChild">＋ 下级分类</button>
          <button class="btn small danger" id="mDel" ${used || defUsers.length ? 'disabled' : ''} title="${used ? '有金额的分类不能删除（可先把支付方式下的行移到其他分类）' : defUsers.length ? '被使用：' + esc(defUsers.join('、')) : ''}">删除</button>
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">保存</button></div>
        ${used || defUsers.length ? `<div class="hint">${used ? '有金额，不能删除。' : ''}${defUsers.length ? `是 ${esc(defUsers.join('、'))} 的余额归入分类。` : ''}</div>` : ''}`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        const np = $('#mParent').value || null;
        if (np !== (c.parent || null)) {
          if (np && !confirmNest(np, name)) return;
          c.parent = np; S.cats = [...S.cats.filter((x) => x.id !== c.id), c];   // 放到新上级的最后
        }
        c.name = name;
        fixCatRefs();
        save('分类已更新', { undoable: true });
      };
      if ($('#mAddChild')) $('#mAddChild').onclick = () => openManage(anchor, 'newcat::' + c.id);
      $('#mDel').onclick = () => {
        if (!confirm(`删除分类「${c.name}」${hasKids ? '及其所有下级分类' : ''}？`)) return;
        const ids = catIdsUnder(c.id);
        S.cats = S.cats.filter((x) => !ids.includes(x.id));
        S.methods.forEach((m) => { m.rows = m.rows.filter((r) => !ids.includes(r)); });
        fixCatRefs();
        save('已删除分类', { undoable: true });
      };
    } else if (type === 'newcat') {
      // newcat:<methodId?>:<parent?>
      const mid = rest[0] || '', parent = rest[1] || (S.cats.find((c) => c.id === 'living') ? 'living' : '');
      const forTop = spec === 'newcat';
      const p = showPop(anchor, `<h4>${forTop ? '新建顶级分类' : '新建分类'}</h4>
        ${mid ? `<div class="sub">并添加到「${esc(S.methods.find((m) => m.id === mid).name)}」下</div>` : ''}
        <label>名称</label><input type="text" id="mName" placeholder="${forTop ? '例：教育費' : '例：美容費'}">
        ${forTop ? '' : `<label>上级分类</label>${parentSelect('mParent', parent)}`}
        <div class="row"><span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">创建</button></div>`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        const par = forTop ? null : ($('#mParent').value || null);
        if (par && !confirmNest(par, name)) return;
        const id = addCat(name, par);
        if (mid) { const m = S.methods.find((x) => x.id === mid); if (!m.rows.includes(id)) m.rows = [...m.rows, id]; }
        save(`已创建分类「${name}」`, { undoable: true });
      };
    } else if (type === 'alloc') {
      const key = rest.join(':'); const [, mid, cid] = key.split(':');
      const m = S.methods.find((x) => x.id === mid);
      const item = itemsOf().find((i) => i.id === cid);
      const curCat = item ? item.cat : cid;
      const used = monthsUsing((k) => k === key);
      const others = item ? S.methods.filter((x) => x.id !== mid && x.rows.includes(cid)).map((x) => x.name) : [];
      showPop(anchor, `<h4>${esc(m.name)} → ${esc(refName(cid))}</h4>
        <div class="sub">${item ? '支出项目' : '分类行'} · ${used ? `${used} 个月份有金额` : '尚无金额'}${others.length ? ` · 也用于 ${esc(others.join('、'))}` : ''}</div>
        <label>项目名称</label><input type="text" id="mName" value="${esc(refName(cid))}" autocomplete="off">
        <label>归入的分类（支出汇总里计入这个分类）</label>${catSelect('mCat', curCat, { allowNew: false })}
        <label class="chk" id="mDropWrap" style="display:none;margin-top:8px"><input type="checkbox" id="mDropCat" checked> <span id="mDropLbl"></span></label>
        <div class="row"><button class="btn small danger" id="mDel">${used ? '删除行（金额归入余额）' : '删除此行'}</button>
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">保存</button></div>
        <div class="hint">${item ? '名称只出现在支付方式下；支出汇总里只显示分类。' : '改分类或改名后，这一行会变成<b>支出项目</b>：保留这里的名称（只出现在支付方式下），金额计入所选分类。'}${used && m.kind === 'items' ? ' 该支付方式是明细合计型，删除行会让合计减少。' : ''}</div>`);
      // 分类行变成项目后，原分类可能不再使用：提供一起删除
      const upd = () => {
        const name = $('#mName').value.trim(), to = $('#mCat').value;
        const becomesItem = !item && !(to === cid && name === catName(cid)) && name !== catName(to);
        const canDrop = becomesItem && to !== cid && S.methods.every((x) => x.id === mid || !x.rows.includes(cid)) && !S.methods.some((x) => x.def === cid)
          && !E.catNode(S.cats, cid)?.children.length && !itemsOf().some((i) => i.cat === cid) && monthsUsing((k) => k.startsWith('a:') && k !== key && k.split(':')[2] === cid) === 0;
        $('#mDropWrap').style.display = canDrop ? '' : 'none';
        $('#mDropLbl').textContent = `同时删除分类「${catName(cid)}」（之后支出汇总里不再出现）`;
      };
      $('#mName').addEventListener('input', upd); $('#mCat').addEventListener('change', upd); upd();
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim() || refName(cid), to = $('#mCat').value;
        if (item) {
          if (name === item.name && to === item.cat) { closePop(); return; }
          item.name = name; item.cat = to;
          save(others.length ? `已更新项目（${others.length + 1} 个支付方式共用）` : '项目已更新', { undoable: true });
        } else if (to === cid && name === catName(cid)) {
          closePop();
        } else if (name === catName(to)) {
          // 名称 = 目标分类名 → 直接作为该分类的行
          moveAlloc(mid, cid, to); save(`已移到「${catName(to)}」`, { undoable: true });
        } else {
          // 分类行 → 支出项目（新 id，所有月份的金额和备注一起移过去）
          const dropCat = $('#mDropWrap').style.display !== 'none' && $('#mDropCat').checked;
          const id = newId();
          itemsOf().push({ id, name, cat: to });
          moveAlloc(mid, cid, id);
          const dropped = dropCat && catUnused(cid);
          if (dropped) S.cats = S.cats.filter((x) => x.id !== cid);
          save(`「${name}」已成为支出项目，计入「${catName(to)}」${dropped ? `；已删除分类「${catName(cid)}」` : ''}`, { undoable: true });
        }
      };
      $('#mDel').onclick = () => {
        if (used && !confirm(`删除「${m.name} → ${refName(cid)}」行？\n${used} 个月份的金额会${m.kind === 'total' ? '自动归入余额（' + catName(m.def) + '）' : '被删除'}。`)) return;
        for (const ym in data.months) { const mm = data.months[ym]; [mm.v, mm.plan].forEach((v) => { if (v) delete v[key]; }); delete mm.notes[key]; }
        m.rows = m.rows.filter((r) => r !== cid);
        // 不再被任何支付方式使用的项目一起删除
        if (item && !S.methods.some((x) => x.rows.includes(cid)) && !monthsUsing((k) => k.startsWith('a:') && k.split(':')[2] === cid)) S.items = itemsOf().filter((i) => i.id !== cid);
        save('已删除行', { undoable: true });
      };
    } else if (type === 'newitem') {
      const mid = rest[0]; const m = S.methods.find((x) => x.id === mid);
      showPop(anchor, `<h4>新建支出项目</h4><div class="sub">添加到「${esc(m.name)}」下</div>
        <label>项目名称</label><input type="text" id="mName" placeholder="例：fit365" autocomplete="off">
        <label>归入的分类</label>${catSelect('mCat', m.def)}
        <div class="row"><span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">创建</button></div>
        <div class="hint">项目名称只出现在支付方式下；支出汇总里金额计入所选分类。</div>`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        const id = newId(), to = $('#mCat').value; itemsOf().push({ id, name, cat: to });
        m.rows = [...m.rows, id];
        save(`已添加项目「${name}」→ ${catName(to)}`, { undoable: true });
      };
    } else if (type === 'method' || type === 'newmethod') {
      const isNew = type === 'newmethod';
      const m = isNew ? { id: newId(), name: '', kind: 'total', def: S.methods[0] ? S.methods[0].def : E.leafCats(S.cats)[0].id, rows: [] } : S.methods.find((x) => x.id === rest[0]);
      const used = isNew ? 0 : monthsUsing((k) => k === 't:' + m.id || k.startsWith(`a:${m.id}:`));
      showPop(anchor, `<h4>${isNew ? '新建支付方式' : esc(m.name)}</h4>
        <label>名称</label><input type="text" id="mName" value="${esc(m.name)}" placeholder="例：楽天カード">
        <label>类型</label><select id="mKind" class="in"><option value="total" ${m.kind === 'total' ? 'selected' : ''}>合计输入（卡的請求額等），余额自动归入分类</option><option value="items" ${m.kind === 'items' ? 'selected' : ''}>明细合计（合计 = 各分类之和）</option></select>
        <label>余额归入</label>${catSelect('mDef', m.def)}
        <div class="row">${isNew ? '' : `<button class="btn small danger" id="mDel" ${used ? 'disabled title="有金额的支付方式不能删除"' : ''}>删除</button>`}
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">${isNew ? '创建' : '保存'}</button></div>
        ${used ? `<div class="hint">${used} 个月份有金额，不能删除（可以改名）。</div>` : ''}`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        Object.assign(m, { name, kind: $('#mKind').value, def: $('#mDef').value });
        if (isNew) S.methods.push(m);
        save(isNew ? `已创建支付方式「${name}」` : '支付方式已更新');
      };
      if ($('#mDel')) $('#mDel').onclick = () => { if (!confirm(`删除支付方式「${m.name}」？`)) return; S.methods = S.methods.filter((x) => x.id !== m.id); save('已删除支付方式'); };
    }
  }

  // ---------------------------------------------------------------- popover editor
  let editing = null;   // { ym, k }
  function closePop() { const p = $('#pop'); p.hidden = true; p.innerHTML = ''; editing = null; }
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closePop(); });
  document.addEventListener('mousedown', (e) => { const p = $('#pop'); if (!p.hidden && !p.contains(e.target) && !e.target.closest('td.v,button.mng,button[data-new],select.addSel')) closePop(); });
  const cellOf = (ym, k) => document.querySelector(`td.v[data-ym="${ym}"][data-k="${CSS.escape(k)}"]`);

  // 让单元格完整可见（避开固定的表头和左侧项目列）
  function ensureVisible(td) {
    const wrap = td.closest('.tbl-wrap'); if (!wrap) return;
    const w = wrap.getBoundingClientRect(), r = td.getBoundingClientRect();
    const headH = wrap.querySelector('thead').getBoundingClientRect().height;
    const labW = wrap.querySelector('thead .lab').getBoundingClientRect().width;
    if (r.top < w.top + headH) wrap.scrollTop -= w.top + headH - r.top + 4;
    else if (r.bottom > w.bottom - 14) wrap.scrollTop += r.bottom - w.bottom + 18;
    if (r.left < w.left + labW) wrap.scrollLeft -= w.left + labW - r.left + 4;
    else if (r.right > w.right - 14) wrap.scrollLeft += r.right - w.right + 18;
    const pr = td.getBoundingClientRect();   // 页面方向
    if (pr.bottom + 260 > window.innerHeight) window.scrollBy(0, Math.min(pr.bottom + 260 - window.innerHeight, pr.top - 120));
  }
  function positionPop() {
    if (!editing) return;
    const td = cellOf(editing.ym, editing.k); const p = $('#pop');
    if (!td) return;
    const r = td.getBoundingClientRect();
    const pw = p.offsetWidth || 300;
    let left = r.left + window.scrollX;
    if (left + pw > window.scrollX + document.documentElement.clientWidth - 10) left = r.right + window.scrollX - pw;
    p.style.left = Math.max(8, left) + 'px';
    p.style.top = r.bottom + window.scrollY + 4 + 'px';
  }
  function flash(ym, k) { const td = cellOf(ym, k); if (td) { td.classList.add('flash'); setTimeout(() => td.classList.remove('flash'), 900); } }

  function openEditor(td) {
    const ym = td.dataset.ym, k = td.dataset.k, calcKey = td.dataset.calc;
    const m = data.months[ym];
    const isOv = k.startsWith('ov_');
    const row = E.buildLayout(data.settings).find((r) => r.i === k || r.ov === k) || {};
    const label = row.l || E.INPUTS[k] || k;
    const cur = typeof m.v[k] === 'number' ? m.v[k] : '';
    const later = monthsList().filter((x) => x > ym && isFc(x));
    const prevM = data.months[E.ymAdd(ym, -1)];
    const prevV = prevM && typeof prevM.v[k] === 'number' ? prevM.v[k] : null;
    const p = $('#pop');
    const autoInfo = isOv ? `计算值：${yen(calc.res[ym][calcKey])}。填写实际余额后，以后各月从该值继续计算；留空 = 按公式计算。`
      : row.auto ? `留空 = 自动（${row.hint}），当前 ${yen(calc.res[ym][row.auto])}` : '';
    // 分配行：显示所属分类
    let catInfo = '';
    if (k.startsWith('a:')) {
      const [, mid, cid] = k.split(':');
      const path = E.catPath(data.settings.cats, cid).map((x) => x.name).join(' › ') || cid;
      const mm = data.settings.methods.find((x) => x.id === mid);
      catInfo = `<div class="sub">${esc(mm ? mm.name : mid)} → <span class="catbadge">${esc(path)}</span></div>`;
    }
    p.innerHTML = `
      <h4>${esc(label.replace(/^→ /, ''))}</h4>
      <div class="sub">${ymLabel(ym)} · <span class="pill ${m.status === 'forecast' ? 'forecast' : 'actual'}">${m.status === 'forecast' ? '预测' : '实绩'}</span>
        ${m.plan && typeof m.plan[k] === 'number' ? ` · 计划 ${yen(m.plan[k])}` : ''}</div>
      ${catInfo}
      <label>${isOv ? '实际余额' : '金额（円）'}${prevV !== null ? ` <button class="link" id="pPrev" title="使用上个月的数值">上月 ${plain(prevV)} ↵</button>` : ''}</label>
      <input type="text" inputmode="decimal" class="big" id="pVal" value="${cur === '' ? '' : cur}" placeholder="${row.auto || isOv ? '自动' : '0'}" autocomplete="off">
      <div class="hint">可输入算式，如 <code>12000+3480</code>。${autoInfo}</div>
      <label>备注</label>
      <input type="text" id="pNote" value="${esc(m.notes[k] || '')}" placeholder="例：仙台现地调查4万">
      <div class="row">
        ${!isOv && later.length ? `<button class="btn small" id="pFill" title="把此数值写入之后所有预测月">向后填充到预测月（${later.length}）</button>` : ''}
        <span style="flex:1"></span>
        <button class="btn small" id="pCancel">取消</button>
        <button class="btn small primary" id="pSave">保存</button>
      </div>
      <div class="hint keys"><kbd>Enter</kbd> 保存↓ <kbd>Shift+Enter</kbd> ↑ <kbd>Tab</kbd> 下月 <kbd>Shift+Tab</kbd> 上月 <kbd>Esc</kbd> 关闭</div>`;
    p.hidden = false;
    editing = { ym, k };
    positionPop();
    const inp = $('#pVal'); inp.focus({ preventScroll: true }); inp.select();

    const parse = () => parseNum(inp.value);
    // 下一个要编辑的单元格（在保存、重绘之前从当前表格算出）
    const target = (dir) => {
      if (!dir) return null;
      if (dir === 'down' || dir === 'up') {
        const list = [...document.querySelectorAll(`td.v[data-k][data-ym="${ym}"]`)];
        const i = list.indexOf(cellOf(ym, k));
        const t = list[i + (dir === 'down' ? 1 : -1)];
        return t ? { ym, k: t.dataset.k } : null;
      }
      const ny = E.ymAdd(ym, dir === 'right' ? 1 : -1);
      return data.months[ny] ? { ym: ny, k } : null;
    };
    const apply = (fill, dir) => {
      const v = parse();
      if (Number.isNaN(v)) { inp.style.borderColor = 'var(--neg)'; inp.focus(); return; }
      const tgt = target(dir);
      const old = m.v[k], oldNote = m.notes[k] || '';
      const set = (mm) => { if (v === null) delete mm.v[k]; else mm.v[k] = v; };
      set(m);
      const note = $('#pNote').value.trim();
      if (note) m.notes[k] = note; else delete m.notes[k];
      if (fill) later.forEach((x) => set(data.months[x]));
      const changed = fill || old !== m.v[k] || oldNote !== note;
      if (changed) save(fill ? `已填充到之后 ${later.length} 个预测月` : null); else closePop();
      flash(ym, k);
      if (tgt) {
        if (E.fiscalYear(tgt.ym) !== view.fy) { view.fy = E.fiscalYear(tgt.ym); render(); }
        const t = cellOf(tgt.ym, tgt.k);
        if (t) { ensureVisible(t); openEditor(t); }
      }
    };
    $('#pSave').onclick = () => apply(false);
    $('#pCancel').onclick = closePop;
    if ($('#pFill')) $('#pFill').onclick = () => apply(true);
    if ($('#pPrev')) $('#pPrev').onclick = (e) => { e.preventDefault(); inp.value = prevV; inp.focus(); };
    p.querySelectorAll('input').forEach((i) => i.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); apply(false, e.shiftKey ? 'up' : 'down'); }
      else if (e.key === 'Tab' && i.id === 'pVal') { e.preventDefault(); apply(false, e.shiftKey ? 'left' : 'right'); }
    }));
  }

  // ---------------------------------------------------------------- plan vs actual
  // ================================================================ Excel 式表格操作
  const parseNum = (str) => {
    const s = String(str).replace(/^=/, '').replace(/[,，¥円\s]/g, '').replace(/[−ー－]/g, '-').replace(/[０-９]/g, (d) => String.fromCharCode(d.charCodeAt(0) - 0xFEE0));
    if (s === '') return null;
    if (!/^[-+*/().\d]+$/.test(s)) return NaN;
    try { const v = Function(`"use strict";return (${s})`)(); return isFinite(v) ? Math.round(v * 100) / 100 : NaN; } catch (e) { return NaN; }
  };
  let sel = null;   // { a:{rk,ym}, f:{rk,ym} } — 以行键 + 月份记录，重绘后仍然有效
  let inlineEd = null;
  const gridRows = () => [...document.querySelectorAll('.sheet tbody tr[data-rk]')].filter((tr) => tr.querySelector('td.v'));
  const gridCols = () => [...document.querySelectorAll('.sheet thead th.colhead[data-ym]')].map((th) => th.dataset.ym);
  const cellAt = (rk, ym) => document.querySelector(`.sheet tr[data-rk="${CSS.escape(rk)}"] td.v[data-ym="${ym}"]`);
  const posOf = (td) => ({ rk: td.closest('tr').dataset.rk, ym: td.dataset.ym });
  function selRange() {
    if (!sel) return null;
    const rows = gridRows().map((tr) => tr.dataset.rk), cols = gridCols();
    const r1 = rows.indexOf(sel.a.rk), r2 = rows.indexOf(sel.f.rk), c1 = cols.indexOf(sel.a.ym), c2 = cols.indexOf(sel.f.ym);
    if (r2 < 0 || c2 < 0) return null;
    const ra = r1 < 0 ? r2 : r1, ca = c1 < 0 ? c2 : c1;
    return { rows: rows.slice(Math.min(ra, r2), Math.max(ra, r2) + 1), cols: cols.slice(Math.min(ca, c2), Math.max(ca, c2) + 1) };
  }
  function selCells() { const g = selRange(); if (!g) return []; const out = []; g.rows.forEach((rk) => g.cols.forEach((ym) => { const td = cellAt(rk, ym); if (td) out.push(td); })); return out; }
  function paintSel() {
    document.querySelectorAll('.sheet td.sel, .sheet td.insel').forEach((td) => td.classList.remove('sel', 'insel'));
    const info = $('#selInfo');
    if (!sel) { if (info) info.textContent = ''; return; }
    const cells = selCells();
    cells.forEach((td) => td.classList.add('insel'));
    const f = cellAt(sel.f.rk, sel.f.ym); if (f) f.classList.add('sel');
    if (info) {
      const nums = cells.map((td) => parseFloat(td.dataset.raw)).filter((x) => isFinite(x));
      info.innerHTML = cells.length > 1 ? `已选 ${cells.length} 格 · 合计 <b class="num">${plain(nums.reduce((a, b) => a + b, 0))}</b>` : '';
    }
  }
  function selectCell(td, extend) {
    if (inlineEd) commitInline();
    const p = posOf(td);
    sel = extend && sel ? { a: sel.a, f: p } : { a: p, f: p };
    paintSel();
    const wrap = $('.tbl-wrap'); if (wrap) wrap.focus({ preventScroll: true });
  }
  function moveSel(dr, dc, extend, jump) {
    if (!sel) return;
    const rows = gridRows().map((tr) => tr.dataset.rk), cols = gridCols();
    let r = rows.indexOf(sel.f.rk), c = cols.indexOf(sel.f.ym);
    if (r < 0) r = 0; if (c < 0) c = 0;
    if (jump) { r = dr > 0 ? rows.length - 1 : dr < 0 ? 0 : r; c = dc > 0 ? cols.length - 1 : dc < 0 ? 0 : c; }
    else { r += dr; c += dc; }
    // 横向越过年度边界 → 切换年度
    if (!extend && (c >= cols.length || c < 0)) {
      const ny = E.ymAdd(sel.f.ym, dc > 0 ? 1 : -1);
      if (!data.months[ny]) return;
      sel = { a: { rk: sel.f.rk, ym: ny }, f: { rk: sel.f.rk, ym: ny } };
      view.fy = E.fiscalYear(ny); view.scroll = null; render();
      const t = cellAt(sel.f.rk, ny); if (t) ensureVisible(t);
      return;
    }
    r = Math.max(0, Math.min(rows.length - 1, r)); c = Math.max(0, Math.min(cols.length - 1, c));
    const p = { rk: rows[r], ym: cols[c] };
    sel = extend ? { a: sel.a, f: p } : { a: p, f: p };
    paintSel();
    const t = cellAt(p.rk, p.ym); if (t) ensureVisible(t);
  }
  const editableKey = (td) => td && td.dataset.k;
  function writeCells(list, msg) {   // list: [{ym,k,v}]  v=null → 清除
    let n = 0;
    list.forEach(({ ym, k, v }) => {
      const m = data.months[ym]; if (!m || !k) return;
      if (v === null) { if (k in m.v) { delete m.v[k]; n++; } }
      else if (m.v[k] !== v) { m.v[k] = v; n++; }
    });
    if (n) save(msg ? msg.replace('{n}', n) : null, { undoable: n > 1 });
    return n;
  }
  function startInline(td, initial) {
    if (!editableKey(td)) { toast(td.dataset.calc === undefined ? '这是自动计算的格子' : ''); return; }
    closePop();
    const ym = td.dataset.ym, k = td.dataset.k;
    const m = data.months[ym];
    const inp = document.createElement('input');
    inp.className = 'cell-ed'; inp.inputMode = 'decimal'; inp.autocomplete = 'off';
    inp.value = initial !== undefined ? initial : (typeof m.v[k] === 'number' ? m.v[k] : '');
    td.appendChild(inp);
    inlineEd = { td, inp, ym, k, rk: posOf(td).rk };
    inp.focus({ preventScroll: true });
    if (initial === undefined) inp.select(); else inp.setSelectionRange(inp.value.length, inp.value.length);
    inp.addEventListener('keydown', (e) => {
      const go = { Enter: [e.shiftKey ? -1 : 1, 0], Tab: [0, e.shiftKey ? -1 : 1] }[e.key];
      if (go) { e.preventDefault(); e.stopPropagation(); if (commitInline()) moveSel(go[0], go[1], false); }
      else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cancelInline(); }
      else if ((e.key === 'ArrowUp' || e.key === 'ArrowDown') && initial !== undefined) { e.preventDefault(); e.stopPropagation(); if (commitInline()) moveSel(e.key === 'ArrowUp' ? -1 : 1, 0, false); }
    });
    inp.addEventListener('blur', () => { if (inlineEd && inlineEd.inp === inp) commitInline(); });
  }
  function cancelInline() { if (!inlineEd) return; const { inp } = inlineEd; inlineEd = null; inp.remove(); const w = $('.tbl-wrap'); if (w) w.focus({ preventScroll: true }); }
  function commitInline() {
    if (!inlineEd) return true;
    const { inp, ym, k } = inlineEd;
    const v = parseNum(inp.value);
    if (Number.isNaN(v)) { inp.style.borderColor = 'var(--neg)'; toast('无法识别的数字或算式'); inp.focus(); return false; }
    inlineEd = null;
    const n = writeCells([{ ym, k, v }]);
    if (!n) inp.remove();
    flash(ym, k);
    const w = $('.tbl-wrap'); if (w) w.focus({ preventScroll: true });
    return true;
  }
  function copySel(e) {
    const g = selRange(); if (!g) return false;
    const tsv = g.rows.map((rk) => g.cols.map((ym) => { const td = cellAt(rk, ym); return td ? (td.dataset.raw ?? '') : ''; }).join('\t')).join('\n');
    if (e && e.clipboardData) { e.clipboardData.setData('text/plain', tsv); e.preventDefault(); }
    else if (navigator.clipboard) navigator.clipboard.writeText(tsv);
    toast(`已复制 ${g.rows.length * g.cols.length} 格`);
    return true;
  }
  function pasteText(text) {
    if (!sel) return;
    const g = selRange();
    const grid = text.replace(/\r/g, '').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
    const rows = gridRows().map((tr) => tr.dataset.rk), cols = gridCols();
    const r0 = rows.indexOf(g.rows[0]), c0 = cols.indexOf(g.cols[0]);
    // 单个值 + 多格选区 → 填满选区
    const fill = grid.length === 1 && grid[0].length === 1 && (g.rows.length > 1 || g.cols.length > 1);
    const list = []; let bad = 0;
    const put = (rk, ym, raw) => {
      const td = cellAt(rk, ym); if (!td || !td.dataset.k) return;
      const v = parseNum(raw); if (Number.isNaN(v)) { bad++; return; }
      list.push({ ym, k: td.dataset.k, v });
    };
    if (fill) g.rows.forEach((rk) => g.cols.forEach((ym) => put(rk, ym, grid[0][0])));
    else grid.forEach((line, i) => line.forEach((raw, j) => { if (rows[r0 + i] && cols[c0 + j]) put(rows[r0 + i], cols[c0 + j], raw); }));
    const n = writeCells(list, '已粘贴 {n} 格');
    if (!n) toast(bad ? '粘贴内容不是数字' : '没有可写入的格子（自动计算的格子不能粘贴）');
  }
  document.addEventListener('copy', (e) => { if (view.tab === 'table' && sel && !e.target.closest('input,textarea') && !isNarrow()) copySel(e); });
  document.addEventListener('paste', (e) => {
    if (view.tab !== 'table' || !sel || e.target.closest('input,textarea') || isNarrow() || !$('#pop').hidden) return;
    e.preventDefault(); pasteText(e.clipboardData.getData('text/plain'));
  });
  document.addEventListener('keydown', (e) => {
    const inField = e.target.closest('input,textarea,select');
    const mod = e.ctrlKey || e.metaKey;
    // 全局：撤销 / 重做 / 快速记账
    if (!inField && mod && !e.altKey && (e.key === 'z' || e.key === 'Z')) { e.preventDefault(); if (e.shiftKey) redo(); else undo(); return; }
    if (!inField && mod && (e.key === 'y' || e.key === 'Y')) { e.preventDefault(); redo(); return; }
    if (!inField && !mod && !e.altKey && (e.key === 'n' || e.key === 'N') && $('#modal').hidden && $('#pop').hidden) { e.preventDefault(); openQuickAdd(); return; }
    if (view.tab !== 'table' || isNarrow() || !sel || inField || inlineEd || !$('#pop').hidden || !$('#modal').hidden) return;
    const f = cellAt(sel.f.rk, sel.f.ym);
    const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (arrows[e.key]) { e.preventDefault(); moveSel(...arrows[e.key], e.shiftKey, mod); return; }
    if (e.key === 'Tab') { e.preventDefault(); moveSel(0, e.shiftKey ? -1 : 1, false); return; }
    if (e.key === 'Enter' && e.altKey) { e.preventDefault(); if (f && f.dataset.k) { ensureVisible(f); openEditor(f); } return; }
    if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); if (f) startInline(f); return; }
    if (e.key === 'Escape') { sel = null; paintSel(); return; }
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      const list = selCells().filter((td) => td.dataset.k).map((td) => ({ ym: td.dataset.ym, k: td.dataset.k, v: null }));
      if (!writeCells(list, '已清除 {n} 格')) toast('没有可清除的内容');
      return;
    }
    if (mod && (e.key === 'a' || e.key === 'A')) {   // 全选当前年度
      e.preventDefault(); const rows = gridRows(), cols = gridCols();
      if (rows.length) { sel = { a: { rk: rows[0].dataset.rk, ym: cols[0] }, f: { rk: rows[rows.length - 1].dataset.rk, ym: cols[cols.length - 1] } }; paintSel(); }
      return;
    }
    if (!mod && !e.altKey && e.key.length === 1 && /[0-9.\-+=０-９]/.test(e.key)) { e.preventDefault(); if (f) startInline(f, e.key); }
  });

  // ================================================================ 手机：按月卡片
  function monthCards(layout) {
    const months = monthsList();
    let ym = view.mym && data.months[view.mym] ? view.mym : (data.months[thisYm] ? thisYm : lastActual());
    if (E.fiscalYear(ym) !== view.fy) ym = months.find((x) => E.fiscalYear(x) === view.fy) || ym;
    view.mym = ym;
    const m = data.months[ym], r = calc.res[ym];
    if (!m || !r) return '<div class="mmonth"></div>';
    const fc = m.status === 'forecast';
    const i = months.indexOf(ym);
    const rowKey = (row) => 'r:' + (row.i || row.c || row.addRow || '');
    let html = `<div class="mmonth">
      <div class="mhead">
        <button class="btn icon" data-mm="-1" ${i <= 0 ? 'disabled' : ''}>‹</button>
        <div class="t"><b>${ymLabel(ym)}</b><span class="pill ${fc ? 'forecast' : 'actual'}" id="mStatus">${fc ? '预测' : '实绩'} ⇄</span></div>
        <button class="btn icon" data-mm="1" ${i >= months.length - 1 ? 'disabled' : ''}>›</button>
      </div>`;
    let open = false, secCollapsed = false, hideBelow = null;
    layout.forEach((row, idx) => {
      if (row.h) {
        if (open) html += '</div>';
        const key = 's:' + row.h; secCollapsed = !!ui.collapsed[key]; hideBelow = null; open = true;
        html += `<div class="msec"><div class="mh" data-tg="${esc(key)}"><span class="tri">${secCollapsed ? '▸' : '▾'}</span>${esc(row.hl)}</div>`;
        return;
      }
      if (secCollapsed || row.addRow || row.addCat || row.addMethod) return;
      if (!open) { html += '<div class="msec">'; open = true; }
      const lv = row.lvl || 0;
      if (hideBelow !== null) { if (lv > hideBelow) return; hideBelow = null; }
      const next = layout[idx + 1];
      const isParent = !!(next && !next.h && !next.addRow && (next.lvl || 0) > lv);
      const collapsed = isParent && !!ui.collapsed[rowKey(row)];
      if (collapsed) hideBelow = lv;
      let val, k = null;
      if (row.i) { k = row.i; val = typeof m.v[k] === 'number' ? m.v[k] : row.auto ? r[row.auto] : 0; }
      else { val = r[row.c]; if (row.ov) k = row.ov; }
      if (ui.hideEmpty && !val && !isParent && !row.ov && !/bal|total/.test(row.cls || '')) return;
      const label = esc((row.l || '').replace(/^→ /, '→ '));
      const cls = ['mrow', lv ? 'l' + Math.min(lv, 5) : '', k ? 'v' : '', !val ? 'zero' : '', /strong|total|sum/.test(row.cls || '') ? 'strong' : '', isParent ? 'tgr' : '', collapsed ? 'closed' : ''].join(' ');
      html += `<div class="${cls}" ${k ? `data-mk="${esc(k)}"` : ''} ${isParent ? `data-tg="${esc(rowKey(row))}"` : ''}><span class="ml">${label}</span><span class="mv ${val < 0 ? 'down' : ''}">${val ? plain(val) : '–'}</span></div>`;
    });
    if (open) html += '</div>';
    return html + `<label class="chk" style="margin:4px 4px 12px"><input type="checkbox" id="mHide" ${ui.hideEmpty ? 'checked' : ''}> 隐藏为 0 的项目</label>
      <p class="muted small" style="margin:0 4px">新增/移动支出项目请在电脑上操作，或在「设置」中管理分类。</p></div>`;
  }
  function bindMonthCards() {
    const root = $('.mmonth'); if (!root) return;
    root.querySelectorAll('[data-mm]').forEach((b) => b.addEventListener('click', () => {
      const months = monthsList(); const ny = months[months.indexOf(view.mym) + +b.dataset.mm];
      if (!ny) return; view.mym = ny; view.fy = E.fiscalYear(ny); render(); window.scrollTo(0, 0);
    }));
    const st = $('#mStatus'); if (st) st.addEventListener('click', () => toggleStatus(view.mym));
    root.querySelectorAll('[data-tg]').forEach((el) => el.addEventListener('click', () => {
      const k = el.dataset.tg; if (ui.collapsed[k]) delete ui.collapsed[k]; else ui.collapsed[k] = true; saveUi(); render();
    }));
    root.querySelectorAll('[data-mk]').forEach((el) => el.addEventListener('click', (e) => {
      e.stopPropagation();
      const td = cellOf(view.mym, el.dataset.mk); if (td) openEditor(td);
    }));
    const h = $('#mHide'); if (h) h.onchange = () => { ui.hideEmpty = h.checked; saveUi(); render(); };
  }

  // ================================================================ 快速记账
  function openQuickAdd() {
    if (!monthsList().length) { toast('请先创建或导入账本'); return; }
    closePop();
    const S = data.settings;
    const months = monthsList();
    const defYm = data.months[thisYm] ? thisYm : lastActual();
    const st = { ym: defYm, mid: (S.methods.find((x) => x.id === ui.qaMethod) || S.methods[0]).id, cid: ui.qaCat && (S.cats.some((c) => c.id === ui.qaCat) || itemsOf().some((i) => i.id === ui.qaCat)) ? ui.qaCat : (E.leafCats(S.cats)[0] || {}).id, addTotal: false };
    const md = $('#modal');
    const leafOpts = itemOptions() + leafOptions();
    md.innerHTML = `<div class="box" role="dialog" aria-label="记一笔">
      <h3>＋ 记一笔支出</h3>
      <div class="two-col">
        <div><label>月份</label><select id="qYm">${months.map((x) => `<option value="${x}" ${x === st.ym ? 'selected' : ''}>${ymLabel(x)}${isFc(x) ? '（预测）' : ''}</option>`).join('')}</select></div>
        <div><label>项目 / 分类</label><select id="qCat">${leafOpts}</select></div>
      </div>
      <label>支付方式</label>
      <div class="chips" id="qM">${S.methods.map((m) => `<button type="button" class="chip" data-id="${m.id}">${esc(m.name)}</button>`).join('')}</div>
      <label>金额（円，可输入算式）</label>
      <input type="text" inputmode="decimal" class="big" id="qAmt" placeholder="0" autocomplete="off">
      <label>备注（可选）</label>
      <input type="text" id="qNote" placeholder="例：美容院" autocomplete="off">
      <label class="chk" id="qTotWrap" style="margin-top:10px"><input type="checkbox" id="qTot"> <span id="qTotLbl"></span></label>
      <div class="preview" id="qPrev"></div>
      <div class="row"><button class="btn" id="qCancel">取消</button><button class="btn primary" id="qOk">记录 <kbd style="background:transparent;color:#fff;border-color:rgba(255,255,255,.4)">Enter</kbd></button></div>
    </div>`;
    md.hidden = false;
    $('#qCat').value = st.cid;
    const amt = $('#qAmt');
    const upd = () => {
      const m = S.methods.find((x) => x.id === st.mid);
      md.querySelectorAll('.chip').forEach((c) => c.classList.toggle('on', c.dataset.id === st.mid));
      const mo = data.months[st.ym], r = calc.res[st.ym];
      const v = parseNum(amt.value);
      const hasT = m.kind === 'total' && typeof mo.v['t:' + m.id] === 'number';
      $('#qTotWrap').style.display = hasT ? '' : 'none';
      $('#qTotLbl').textContent = `同时把账单总额加上这笔（当前 ${plain(mo.v['t:' + m.id] || 0)}）`;
      const ak = `a:${m.id}:${st.cid}`;
      const cur = mo.v[ak] || 0;
      const cn = refName(st.cid) + (itemsOf().some((i) => i.id === st.cid) ? `（${catName(E.refCat(S, st.cid))}）` : '');
      let txt = `<b>${esc(m.name)} → ${esc(cn)}</b>：${plain(cur)} → <b>${v && !Number.isNaN(v) ? plain(cur + v) : '…'}</b>`;
      if (m.kind === 'total') {
        txt += hasT ? (st.addTotal ? `<br>账单总额 ${plain(mo.v['t:' + m.id])} → <b>${v ? plain(mo.v['t:' + m.id] + v) : '…'}</b>（支出增加）`
          : `<br>账单总额不变，「${esc(catName(m.def))}」减少这笔（只是重新分类，总支出不变）`)
          : '<br>账单总额 = 各分类合计（支出增加）';
      } else txt += '<br>支出增加';
      txt += `<br><span class="small">当前月支出合计 ${plain(r.spend)}</span>`;
      $('#qPrev').innerHTML = txt;
      amt.style.borderColor = Number.isNaN(v) ? 'var(--neg)' : '';
    };
    const close = () => { md.hidden = true; md.innerHTML = ''; };
    md.querySelectorAll('.chip').forEach((c) => c.addEventListener('click', () => { st.mid = c.dataset.id; upd(); amt.focus(); }));
    $('#qYm').onchange = (e) => { st.ym = e.target.value; upd(); };
    $('#qCat').onchange = (e) => { st.cid = e.target.value; upd(); };
    $('#qTot').onchange = (e) => { st.addTotal = e.target.checked; upd(); };
    amt.addEventListener('input', upd);
    $('#qCancel').onclick = close;
    md.onmousedown = (e) => { if (e.target === md) close(); };
    const submit = () => {
      const v = parseNum(amt.value);
      if (v === null || Number.isNaN(v) || !v) { amt.style.borderColor = 'var(--neg)'; amt.focus(); return; }
      const m = S.methods.find((x) => x.id === st.mid);
      const mo = ensureMonth(st.ym);
      const ak = `a:${m.id}:${st.cid}`;
      if (!m.rows.includes(st.cid)) m.rows = [...m.rows, st.cid];
      mo.v[ak] = Math.round(((mo.v[ak] || 0) + v) * 100) / 100;
      if (st.addTotal && typeof mo.v['t:' + m.id] === 'number') mo.v['t:' + m.id] += v;
      const note = $('#qNote').value.trim();
      if (note) mo.notes[ak] = [mo.notes[ak], `${note} ${plain(v)}`].filter(Boolean).join('；');
      ui.qaMethod = m.id; ui.qaCat = st.cid; saveUi();
      close();
      save(`已记录：${ymLabel(st.ym)} ${m.name} → ${refName(st.cid)} ${plain(v)}`, { undoable: true });
      if (view.tab === 'table') flash(st.ym, ak);
    };
    $('#qOk').onclick = submit;
    md.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.stopPropagation(); close(); }
      else if (e.key === 'Enter' && e.target.tagName === 'INPUT') { e.preventDefault(); submit(); }
    });
    upd();
    setTimeout(() => amt.focus(), 30);
  }

  function renderPlan(app) {
    const ms = monthsList().filter((ym) => !isFc(ym) && data.months[ym].plan);
    const keys = [['takehome', lbl('takehome', 'IBS 手取り'), 1], ...E.catTree(data.settings.cats).map((t) => [`c:${t.id}`, t.name, -1]), ['spend', lbl('spend', '支出合計'), -1], ['saving', '貯蓄・投資', 0], ['remain', lbl('remain', '今月残り') + '（月末）', 1]];
    let html = `${pageHead('预实对比', '计划（转为实绩时的预测值） vs 实际录入')}<p class="muted small">月份从「预测」转为「实绩」时，系统会把当时的预测值保存为「计划」。这里对比计划与实际录入值。差额：<span class="up">绿色</span> = 对资金有利，<span class="down">红色</span> = 不利。</p>`;
    if (!ms.length) {
      html += `<div class="card empty"><p>还没有带计划值的实绩月。<br>在「月度表」里点击某个<b>预测</b>月的表头把它转为实绩（或在月份到来时点击顶部提示），再录入实际金额即可在此对比。</p></div>`;
      app.innerHTML = html; return;
    }
    const rows = ms.slice().reverse().map((ym) => {
      const a = calc.res[ym], p = a.planRes;
      const cells = keys.map(([k, , sign]) => {
        const av = n0(a[k]);
        const pv = n0(p[k]);
        const d = av - pv;
        const good = sign === 0 ? null : d * sign >= 0;
        return `<td class="num">${plain(pv)}</td><td class="num">${plain(av)}</td><td class="num ${d === 0 || good === null ? 'muted' : good ? 'up' : 'down'}">${d > 0 ? '+' : ''}${plain(d)}</td>`;
      }).join('');
      return `<tr><td>${ymLabel(ym)}</td>${cells}</tr>`;
    }).join('');
    html += `<div class="card" style="overflow:auto"><table class="list"><thead>
      <tr><th rowspan="2">月份</th>${keys.map(([, l]) => `<th colspan="3" style="text-align:center">${l}</th>`).join('')}</tr>
      <tr>${keys.map(() => '<th class="num">计划</th><th class="num">实绩</th><th class="num">差额</th>').join('')}</tr></thead>
      <tbody>${rows}</tbody></table></div>`;
    app.innerHTML = html;
  }
  const n0 = (x) => (typeof x === 'number' ? x : 0);

  // ---------------------------------------------------------------- data & settings
  function renderData(app) {
    const s = data.settings;
    const months = monthsList();
    const nA = months.filter((ym) => !isFc(ym)).length;
    const field = (id, label, val, step) => `<div><label for="${id}">${label}</label><input id="${id}" type="number" step="${step || 1}" value="${val}"></div>`;
    app.innerHTML = `${pageHead('数据与设置', '导入导出、同步、分类与支付方式、目标')}
      <div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(min(340px,100%),1fr))">
        <div class="card"><h2>数据</h2>
          <p class="muted">${months.length ? `${ymLabel(months[0])} 〜 ${ymLabel(months[months.length - 1])}，共 ${months.length} 个月（实绩 ${nA} / 预测 ${months.length - nA}）。` : '暂无数据。'}
          数据只保存在<b>本浏览器</b>的 localStorage 中，不会上传到 GitHub 或任何服务器。换电脑/浏览器时请用导出/导入。</p>
          <div class="row">
            <button class="btn primary" id="dExport">导出 JSON</button>
            <button class="btn" id="dImport">导入 JSON</button>
            <button class="btn" id="dCsv">导出 CSV（Excel 可打开）</button>
            <button class="btn danger" id="dReset">清空全部数据</button>
          </div>
          <h3 style="margin-top:20px">从 记账.xlsx 导入</h3>
          <ol class="small muted" style="line-height:1.7;padding-left:18px">
            <li>在本地仓库目录运行 <code>python tools/extract_excel.py 记账.xlsx</code></li>
            <li>运行 <code>node tools/build_data.js</code>（可加参数如 <code>2026-12</code> 指定实绩截止月）</li>
            <li>点「导入 JSON」，选择生成的 <code>data/my-data.json</code></li>
          </ol>
        </div>
        <div class="card" id="syncCard"></div>
        <div class="card" id="catCard" style="grid-column:1/-1"></div>
        <div class="card" id="labCard" style="grid-column:1/-1"></div>
        <div class="card"><h2>设置</h2>
          <div class="form-grid">
            ${field('sRet', 'NISA 预期月利率（%）', (s.monthlyReturn * 100).toFixed(2), 0.01)}
            ${field('tRemain', '目标：今月残り', s.targets.remain)}
            ${field('tMizuho', '目标：Mizuho貯金', s.targets.mizuho)}
            ${field('tNisa', '目标：NISA運用資産', s.targets.nisaV)}
            ${field('sRemain', '起始：先月残り', s.startRemain)}
            ${field('sMizuho', '起始：Mizuho貯金', s.startMizuho)}
            ${field('sNisaP', '起始：NISA元金', s.startNisaP)}
            ${field('sNisaV', '起始：NISA運用資産', s.startNisaV)}
          </div>
          <p class="small muted">月利率用于没有填写「NISA月利益」的月份（Excel 原设定 1.5%）。</p>
          <div class="row" style="margin-top:12px"><button class="btn primary" id="sSave">保存设置</button></div>
        </div>
      </div>`;
    renderSyncCard();
    renderCatCard();
    renderLabCard();
    $('#dExport').onclick = exportJson;
    $('#dImport').onclick = () => $('#fileIn').click();
    $('#dCsv').onclick = exportCsv;
    $('#dReset').onclick = () => {
      if (!confirm('确定清空本浏览器中的全部记账数据？此操作无法撤销（建议先导出 JSON）。\n（若已连接 GitHub 同步，会先断开连接，云端的账本不会被删除。）')) return;
      Sync.disconnect();
      localStorage.removeItem(KEY); data = defaults(); save('已清空', { noSync: true });
    };
    $('#sSave').onclick = () => {
      const g = (id) => parseFloat($('#' + id).value) || 0;
      Object.assign(s, { monthlyReturn: g('sRet') / 100, startRemain: g('sRemain'), startMizuho: g('sMizuho'), startNisaP: g('sNisaP'), startNisaV: g('sNisaV') });
      Object.assign(s.targets, { remain: g('tRemain'), mizuho: g('tMizuho'), nisaV: g('tNisa') });
      save('设置已保存');
    };
  }

  // ---------------------------------------------------------------- 分类与支付方式的编辑
  const newId = () => 'k' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
  // 项目名称：收入 / 储蓄 / 余额等固定项目和区块标题
  function renderLabCard() {
    const card = $('#labCard'); if (!card) return;
    const rows = E.buildLayout(data.settings).filter((r) => r.lk);
    const cur = (r) => (r.h ? r.hl : r.l);
    card.innerHTML = `<h2>项目名称</h2>
      <p class="muted small">修改收入、储蓄、余额等项目和区块标题的显示名称（只改名字，不影响计算）。留空 = 默认名称。分类和支付方式的名称在上面的「支出分类与支付方式」中修改，也可以点月度表行名旁的 ✎。</p>
      <table class="list"><thead><tr><th>默认名称</th><th>显示名称</th></tr></thead><tbody>
      ${rows.map((r) => `<tr${r.h ? ' style="background:var(--surface-2)"' : ''}><td class="${r.h ? '' : 'muted'}" style="padding-left:${r.h ? 10 : 10 + (r.lvl || 0) * 14}px">${r.h ? '<b>' + esc(r.dl) + '</b>' : esc(r.dl)}</td>
        <td><input class="in${r.h ? ' strong' : ''}" data-lk="${esc(r.lk)}" value="${cur(r) === r.dl ? '' : esc(cur(r))}" placeholder="${esc(r.dl)}"></td></tr>`).join('')}
      </tbody></table>
      <div class="row" style="margin-top:10px"><button class="btn small" id="labReset" ${Object.keys(data.settings.labels || {}).length ? '' : 'disabled'}>全部恢复默认</button></div>`;
    card.querySelectorAll('input[data-lk]').forEach((i) => i.addEventListener('change', () => {
      const r = rows.find((x) => x.lk === i.dataset.lk); const v = i.value.trim();
      setLabel(i.dataset.lk, v && v !== r.dl ? v : ''); save('名称已更新', { undoable: true });
    }));
    $('#labReset').onclick = () => { if (!confirm('把所有项目名称恢复为默认？')) return; data.settings.labels = {}; save('已恢复默认名称', { undoable: true }); };
  }

  // 分类树 + 支付方式：直接修改（可撤销），拖动 ⠿ 调整顺序 / 层级
  function renderCatCard(focusId) {
    const card = $('#catCard'); if (!card) return;
    const S = data.settings;
    const flat = E.catFlat(S.cats);
    card.innerHTML = `<h2>支出分类与支付方式</h2>
      <p class="muted small" style="line-height:1.6">支出按<b>分类</b>自动汇总，分类可以有任意多级（例：生活費 › 食費 › 外食），上级 = 所有下级之和。每个<b>支付方式</b>（クレジットカード、Paypay、現金…）的金额可以在「月度表」里分配到最下级分类。
      拖动 <b>⠿</b> 调整顺序：拖到另一行的上沿/下沿 = 放在它前/后；拖到分类行<b>中间</b> = 放到它下面成为下级。修改立即保存，可 <kbd>Ctrl+Z</kbd> 撤销。</p>
      <div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(min(380px,100%),1fr))">
        <div><h3>支出分类</h3><div class="cat-ed">
          ${flat.map((n) => `<div class="catnode" data-drop="cat:${n.id}" style="padding-left:${n.depth * 22}px">
            <div class="row"><span class="grip" data-drag="cat:${n.id}" title="拖动">⠿</span>
              ${n.depth ? '<span class="muted">└</span>' : ''}
              <input data-cat="${n.id}" value="${esc(n.name)}" class="in catname${n.depth ? '' : ' strong'}">
              <button class="btn small" data-addchild="${n.id}" title="添加下级分类">＋ 下级</button>
              <button class="btn small danger" data-delcat="${n.id}" title="删除">×</button></div></div>`).join('')}
          <button class="btn small" id="addTop" style="margin-top:6px">＋ 顶级分类</button></div>
          <h3 style="margin-top:18px">支出项目</h3>
          <p class="small muted" style="margin-top:-4px">项目只出现在支付方式下（如 イオンVISA → fit365），金额计入所选分类；支出汇总里只显示分类。新建项目：月度表支付方式下的「＋ 添加支出项目」。</p>
          ${itemsOf().length ? `<div class="meth-ed">${itemsOf().map((it) => `<div class="methnode"><div class="row">
            <input data-iname="${it.id}" value="${esc(it.name)}" class="in">
            <select data-icat="${it.id}" class="in">${leafOptions(it.cat)}</select>
            <span class="small muted" style="white-space:nowrap">${esc(S.methods.filter((m) => m.rows.includes(it.id)).map((m) => m.name).join('、') || '未使用')}</span>
            <button class="btn small danger" data-deli="${it.id}" title="删除">×</button></div></div>`).join('')}</div>` : '<p class="small muted">还没有支出项目。</p>'}
        </div>
        <div><h3>支付方式</h3>
          <div class="meth-ed">
          ${S.methods.map((m) => `<div class="methnode" data-drop="method:${m.id}"><div class="row">
            <span class="grip" data-drag="method:${m.id}" title="拖动">⠿</span>
            <input data-mname="${m.id}" value="${esc(m.name)}" class="in">
            <select data-mkind="${m.id}" class="in" style="flex:0 1 120px"><option value="total" ${m.kind === 'total' ? 'selected' : ''}>合计输入</option><option value="items" ${m.kind === 'items' ? 'selected' : ''}>明细合计</option></select>
            <button class="btn small danger" data-delm="${m.id}" title="删除">×</button></div>
            ${m.kind === 'total' ? `<div class="row small muted" style="padding-left:22px">余额归入 <select data-mdef="${m.id}" class="in">${leafOptions(m.def)}</select></div>` : ''}</div>`).join('')}
          </div>
          <button class="btn small" id="addM" style="margin-top:8px">＋ 支付方式</button>
          <p class="small muted">合计输入：填写卡的請求額，没分配的余额自动归入「余额归入」分类。明细合计：合计 = 各分类金额之和。</p></div>
      </div>`;
    const done = (msg) => save(msg, { undoable: true });
    card.querySelectorAll('input[data-cat]').forEach((i) => i.addEventListener('change', () => {
      const c = S.cats.find((x) => x.id === i.dataset.cat), v = i.value.trim();
      if (!v) { i.value = c.name; return; }
      if (v !== c.name) { c.name = v; done('分类已改名'); }
    }));
    card.querySelectorAll('[data-addchild]').forEach((b) => b.onclick = () => {
      const pid = b.dataset.addchild;
      if (!confirmNest(pid, '新分類')) return;
      const id = addCat('新分類', pid);
      done(`已在「${catName(pid)}」下添加分类`);
      renderCatCard(id);
    });
    $('#addTop').onclick = () => { const id = addCat('新分類', null); done('已添加顶级分类'); renderCatCard(id); };
    card.querySelectorAll('[data-delcat]').forEach((b) => b.onclick = () => {
      const id = b.dataset.delcat, ids = catIdsUnder(id);
      const n = catUseCount(id);
      if (n) { alert(`该分类（或其下级）在 ${n} 个月份中有金额，不能删除。可以改名，或先在月度表中把金额移到其他分类。`); return; }
      const users = S.methods.filter((m) => ids.includes(m.def)).map((m) => m.name);
      if (users.length) { alert(`以下支付方式的「余额归入」是该分类，请先修改：${users.join('、')}`); return; }
      const its = itemsOf().filter((i) => ids.includes(i.cat)).map((i) => i.name);
      if (its.length) { alert(`以下支出项目归入该分类，请先把它们改到其他分类：${its.join('、')}`); return; }
      if (ids.length > 1 && !confirm(`删除「${catName(id)}」及其 ${ids.length - 1} 个下级分类？`)) return;
      S.cats = S.cats.filter((c) => !ids.includes(c.id));
      S.methods.forEach((m) => { m.rows = m.rows.filter((r) => !ids.includes(r)); });
      fixCatRefs();
      done('已删除分类');
    });
    card.querySelectorAll('input[data-mname]').forEach((i) => i.addEventListener('change', () => {
      const m = S.methods.find((x) => x.id === i.dataset.mname), v = i.value.trim();
      if (!v) { i.value = m.name; return; }
      if (v !== m.name) { m.name = v; done('支付方式已改名'); }
    }));
    card.querySelectorAll('select[data-mkind]').forEach((i) => i.onchange = () => { S.methods.find((m) => m.id === i.dataset.mkind).kind = i.value; done('支付方式类型已更新'); });
    card.querySelectorAll('select[data-mdef]').forEach((i) => i.onchange = () => { S.methods.find((m) => m.id === i.dataset.mdef).def = i.value; done('余额归入已更新'); });
    $('#addM').onclick = () => {
      const id = newId();
      S.methods.push({ id, name: '新しい支払方法', kind: 'total', def: (E.leafCats(S.cats)[0] || {}).id, rows: [] });
      done('已添加支付方式');
      const i = $(`input[data-mname="${id}"]`); if (i) { i.focus(); i.select(); }
    };
    card.querySelectorAll('[data-delm]').forEach((b) => b.onclick = () => {
      const id = b.dataset.delm;
      const n = monthsUsing((k) => k === 't:' + id || k.startsWith(`a:${id}:`));
      if (n) { alert(`该支付方式在 ${n} 个月份中有金额，不能删除（可以改名）。`); return; }
      S.methods = S.methods.filter((m) => m.id !== id); done('已删除支付方式');
    });
    card.querySelectorAll('input[data-iname]').forEach((i) => i.addEventListener('change', () => {
      const it = itemsOf().find((x) => x.id === i.dataset.iname), v = i.value.trim();
      if (!v) { i.value = it.name; return; }
      if (v !== it.name) { it.name = v; done('项目已改名'); }
    }));
    card.querySelectorAll('select[data-icat]').forEach((i) => i.onchange = () => { itemsOf().find((x) => x.id === i.dataset.icat).cat = i.value; done(`已改为计入「${catName(i.value)}」`); });
    card.querySelectorAll('[data-deli]').forEach((b) => b.onclick = () => {
      const id = b.dataset.deli;
      const n = monthsUsing((k) => k.startsWith('a:') && k.split(':')[2] === id);
      if (n) { alert(`该项目在 ${n} 个月份中有金额，不能删除（可以改名或改分类）。`); return; }
      S.items = itemsOf().filter((x) => x.id !== id);
      S.methods.forEach((m) => { m.rows = m.rows.filter((r) => r !== id); });
      done('已删除项目');
    });
    bindDrag(card);
    if (focusId) { const i = $(`input[data-cat="${focusId}"]`); if (i) { i.scrollIntoView({ block: 'center' }); i.focus(); i.select(); } }
  }

  function download(name, text, type) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([text], { type }));
    a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
  function exportJson() { download(`kakeibo-${new Date().toISOString().slice(0, 10)}.json`, JSON.stringify(data, null, 1), 'application/json'); }
  function exportCsv() {
    const months = monthsList();
    const lines = [['项目', ...months].join(','), ['区分', ...months.map((ym) => (isFc(ym) ? '预测' : '实绩'))].join(',')];
    E.buildLayout(data.settings).forEach((row) => {
      if (row.addRow) return;
      if (row.h) { lines.push(`【${row.hl}】`); return; }
      const label = row.l.replace(/,/g, ' ');
      lines.push([label, ...months.map((ym) => {
        const m = data.months[ym], r = calc.res[ym];
        if (row.i) return typeof m.v[row.i] === 'number' ? m.v[row.i] : row.auto ? Math.round(r[row.auto]) : '';
        return Math.round(r[row.c]);
      })].join(','));
    });
    download('kakeibo.csv', '\ufeff' + lines.join('\n'), 'text/csv');
  }
  $('#fileIn').addEventListener('change', async (e) => {
    const f = e.target.files[0]; e.target.value = '';
    if (!f) return;
    try {
      const d = JSON.parse(await f.text());
      if (!d.months) throw new Error('格式不对：缺少 months');
      if (Object.keys(data.months).length && !confirm('导入会覆盖本浏览器中的现有数据，继续？')) return;
      data = normalize(d); view.fy = null; save(`已导入 ${Object.keys(d.months).length} 个月`);
    } catch (err) { alert('导入失败：' + err.message); }
  });

  // ---------------------------------------------------------------- demo (虚构数字)
  function demo() {
    const d = { app: 'expense-tracker', version: 1, settings: { startRemain: 300000, monthlyReturn: 0.005 }, months: {} };
    const start = E.ymAdd(thisYm, -8);
    E.ymRange(start, E.ymAdd(thisYm, 24)).forEach((ym, i) => {
      const fc = ym > thisYm, mo = +ym.slice(5);
      const jitter = (b, p) => (fc ? b : Math.round(b * (1 + (((i * 37) % 11) - 5) / 50 * p)));
      d.months[ym] = { status: fc ? 'forecast' : 'actual', notes: {}, v: {
        age: 150000, edu: 15000, duty: 50000, skill: 40000, overtime: jitter(30000, 3),
        bonus: mo === 6 || mo === 12 ? 400000 : 0, tax: 6000, social: 42000, union: 900,
        aeon_total: jitter(45000, 2), aeon_mobile: 2500, aeon_electric: jitter(7000, 2), aeon_gas: 1400, aeon_internet: 4200,
        rent: 70000, water: 1500, master: jitter(60000, 2), paypay: jitter(10000, 3), cash: 10000, car: 10000,
        nisa_t: 50000, nisa_g: mo === 6 || mo === 12 ? 200000 : 0,
      } };
    });
    d.months[E.ymAdd(thisYm, -2)].notes.master = '演示：旅行';
    normalize(d);
    for (const ym in d.months) Object.assign(d.months[ym].v, { 'a:aeon:food': 18000, 'a:aeon:beauty': 6000, 'a:paypay:daily': 4000 });
    d.settings.methods.find((m) => m.id === 'aeon').rows.push('food', 'beauty');
    d.settings.methods.find((m) => m.id === 'paypay').rows.push('daily');
    return d;
  }

  // ---------------------------------------------------------------- GitHub 同步
  function renderSyncState(st) {
    const el = $('#syncState');
    const icon = { off: '○', ok: '●', busy: '◌', pending: '◐', err: '✕' }[st.state] || '○';
    el.className = 'sync-state ' + st.state;
    el.textContent = `${icon} ${st.state === 'off' ? '未同步（仅本机）' : st.msg}`;
    el.title = st.msg;
    if (view.tab === 'data' && $('#syncCard')) renderSyncCard();
  }
  function renderSyncCard() {
    const card = $('#syncCard'); if (!card) return;
    const c = Sync.cfg(), st = Sync.status(), on = Sync.enabled();
    card.innerHTML = `<h2>GitHub 同步（多设备）</h2>
      <p class="muted small" style="line-height:1.6">账本保存为私有仓库中的一个 JSON 文件，各设备打开页面、切回页面时自动拉取，修改后自动上传。
      仓库必须是 <b>Private</b>（公开仓库会被拒绝）。令牌只保存在本浏览器，只发送给 api.github.com。</p>
      ${on ? `<p>状态：<span class="sync-state ${st.state}">${esc(st.msg)}</span><br><span class="small muted">${esc(c.owner)}/${esc(c.repo)} · ${esc(c.path)} · 令牌 ${esc(c.token)}${c.lastSync ? ` · 上次同步 ${new Date(c.lastSync).toLocaleString()}` : ''}</span></p>
        <div class="row"><button class="btn primary" id="syNow">立即同步</button><button class="btn danger" id="syOff">断开（本机）</button></div>`
      : `<div class="form-grid">
          <div><label for="syOwner">用户名</label><input id="syOwner" value="${esc(c.owner)}"></div>
          <div><label for="syRepo">仓库</label><input id="syRepo" value="${esc(c.repo)}"></div>
          <div><label for="syPath">文件</label><input id="syPath" value="${esc(c.path)}"></div>
          <div><label for="syBranch">分支</label><input id="syBranch" value="${esc(c.branch)}"></div>
        </div>
        <label class="small muted" for="syToken" style="display:block;margin:10px 0 3px">令牌（Fine-grained personal access token，仅该仓库，Contents: Read and write）</label>
        <input id="syToken" type="password" autocomplete="off" style="width:100%;padding:6px 9px;border:1px solid var(--line);border-radius:8px;background:var(--surface)">
        <p class="small muted">在 GitHub → Settings → Developer settings → Fine-grained tokens 生成。</p>
        ${st.state === 'err' ? `<p class="down small">${esc(st.msg)}</p>` : ''}
        <div class="row"><button class="btn primary" id="syOn">连接并同步</button></div>`}`;
    if (on) {
      $('#syNow').onclick = () => Sync.pull({ force: false });
      $('#syOff').onclick = () => { if (confirm('断开后本机不再同步（云端数据保留，其他设备不受影响）。继续？')) Sync.disconnect(); };
    } else {
      $('#syOn').onclick = async () => {
        const v = (id) => $('#' + id).value.trim();
        if (!v('syToken')) { alert('请填写令牌'); return; }
        try { await Sync.connect({ owner: v('syOwner'), repo: v('syRepo'), path: v('syPath') || 'data.json', branch: v('syBranch') || 'main', token: v('syToken') }); toast('已连接 GitHub 同步'); }
        catch (e) { alert('连接失败：' + e.message); }
      };
    }
  }
  Sync.init({ getData: () => data, setData: setDataFromSync, onStatus: renderSyncState });

  let rt; window.addEventListener('resize', () => { clearTimeout(rt); rt = setTimeout(() => { if (view.tab === 'dash') render(); }, 150); });
  render();
})();
