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
    return { app: 'expense-tracker', version: 3, settings: E.defaultSettings(), months: {} };
  }
  function load() {
    try { const d = JSON.parse(localStorage.getItem(KEY)); if (d && d.months) return normalize(d); } catch (e) { /* ignore */ }
    return defaults();
  }
  function normalize(d) {
    E.migrate(d);   // v1（Excel 行结构）→ v2（支付方式 × 分类）
    const base = defaults();
    d.settings = { ...base.settings, ...(d.settings || {}), targets: { ...base.settings.targets, ...((d.settings || {}).targets || {}) } };
    d.settings.methods.forEach((m) => { m.items = m.items || []; });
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
  document.addEventListener('click', (e) => { const g = e.target.closest('[data-go]'); if (g) { view.tab = g.dataset.go; render(); window.scrollTo(0, 0); const t = g.dataset.scroll && document.getElementById(g.dataset.scroll); if (t) t.scrollIntoView({ block: 'start' }); } });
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
    document.body.classList.toggle('wide', view.tab === 'table');   // 月度表：用满整个窗口宽度
    ({ dash: renderDash, table: renderTable, plan: renderPlan, data: renderData })[view.tab](app);
    window.scrollTo(0, sy);
    fitTable();
  }
  // 月度表的高度 = 从表格顶端到窗口底部（说明文字换行多少都刚好填满，不出现整页滚动）
  function fitTable() {
    const w = $('.tbl-wrap'); if (!w || isNarrow()) return;
    const top = w.getBoundingClientRect().top + window.scrollY;
    w.style.maxHeight = Math.max(320, window.innerHeight - top - 16) + 'px';
    const pr = $('#props'); if (pr) pr.style.maxHeight = w.style.maxHeight;
  }
  window.addEventListener('resize', () => { if (view.tab === 'table') fitTable(); });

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
    if (m.status === st && !m.cs) return;
    if (st === 'actual') m.plan = { ...m.v, ...(m.plan || {}) };   // 已单独确认过的格子保留它们当时的预测值
    else delete m.plan;
    m.status = st;
    delete m.cs;
  }
  // ---- 每个输入格单独的 实绩 / 预测（m.cs[key]；没有记录 = 跟随月份）----
  const cellSt = (m, k) => (m && m.cs && m.cs[k]) || (m ? m.status : 'actual');
  const inputKeysOf = (m) => E.buildLayout(S_()).filter((r) => r.i && !r.i.startsWith('ov_')).map((r) => r.i).filter((k) => typeof m.v[k] === 'number');
  // 把一个月的若干格设为 st；全部输入格都是实绩时整月自动转为实绩，有格改回预测时整月转为预测。返回提示文字
  function setCellStatus(ym, keys, st, oldVals) {
    const m = data.months[ym]; if (!m) return '';
    m.cs = m.cs || {};
    let n = 0;
    keys.forEach((k) => {
      if (cellSt(m, k) === st) return;
      if (st === 'actual') {   // 记下转为实绩前的值，作为这一格的「计划」（预实对比用）
        m.plan = m.plan || {};
        const ov = oldVals && k in oldVals ? oldVals[k] : m.v[k];
        if (!(k in m.plan) && typeof ov === 'number') m.plan[k] = ov;
      } else if (m.plan) delete m.plan[k];
      m.cs[k] = st; n++;
    });
    let msg = n ? `${n} 格已设为${st === 'actual' ? '实绩' : '预测'}` : '';
    const all = inputKeysOf(m);
    if (m.status === 'forecast' && all.length && all.every((k) => cellSt(m, k) === 'actual')) {
      m.status = 'actual'; m.plan = m.plan || {}; msg = `${ymLabel(ym)} 的项目已全部是实绩，整月自动转为实绩`;
    } else if (m.status === 'actual' && all.some((k) => cellSt(m, k) === 'forecast')) {
      all.forEach((k) => { if (!m.cs[k]) m.cs[k] = 'actual'; });
      m.status = 'forecast'; msg = `${ymLabel(ym)} 有项目改为预测，整月转为预测（已是实绩的格子保持不变）`;
    }
    for (const k in m.cs) if (m.cs[k] === m.status) delete m.cs[k];
    if (!Object.keys(m.cs).length) delete m.cs;
    return msg;
  }
  // 这个月已确认为实绩的输入格数 / 全部
  function monthProgress(m) { const all = inputKeysOf(m); return { done: all.filter((k) => cellSt(m, k) === 'actual').length, all: all.length }; }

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
    const kpi = (label, val, target, d, key) => {
      const gt = key ? goalTarget(key, cur) : null;
      const gy = gt !== null ? goalYearOf(data.settings.goals, cur) : null;
      if (gt !== null) target = gt;
      const pct = target ? Math.max(0, Math.min(100, (val / target) * 100)) : null;
      return `<div class="card kpi ${key === 'total' ? 'hero' : ''}"><div class="label">${label}</div><div class="value">${yen(val)}</div>
        <div class="meta">${d != null ? `<span class="chip ${d >= 0 ? 'up' : 'down'}">${d >= 0 ? '▲' : '▼'} ${yen(Math.abs(d))}</span> 较上月` : '&nbsp;'}
        ${target ? ` · ${gy !== null ? `${gy}${data.settings.goals.at === 'cy' ? '年' : '年度'}目标` : '目标'} ${yen(target)}（${pct.toFixed(0)}%）` : ''}</div>
        ${target ? `<div class="bar"><i style="width:${pct}%"></i></div>` : ''}</div>`;
    };
    // 年度汇总
    const fys = [...new Set(months.map(E.fiscalYear))];
    const fyRows = fys.map((fy) => {
      const ms = months.filter((ym) => E.fiscalYear(ym) === fy);
      const s = (k) => Math.round(ms.reduce((a, ym) => a + calc.res[ym][k], 0) / (ui.dashAvg ? ms.length || 1 : 1));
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

    app.innerHTML = `<div class="dash">
      ${pageHead('概览', `最新实绩月：${ymLabel(cur)}`, `<span class="seg" title="支出分类、年度汇总按合计或月平均显示"><button data-avg="0" class="${ui.dashAvg ? '' : 'on'}">合计</button><button data-avg="1" class="${ui.dashAvg ? 'on' : ''}">月平均</button></span><button class="btn" data-go="table">打开月度表 →</button>`)}
      <div class="grid kpis">
        ${kpi(esc(lbl('total', 'SUM（残り＋貯金＋NISA元金）')), r.total, null, pr ? r.total - pr.total : null, 'total')}
        ${kpi(esc(lbl('remain', '今月残り（ゆうちょ）')), r.remain, t.remain, pr ? r.remain - pr.remain : null, 'remain')}
        ${kpi(esc(lbl('mizuhoBal', 'Mizuho貯金')), r.mizuhoBal, t.mizuho, pr ? r.mizuhoBal - pr.mizuhoBal : null, 'mizuhoBal')}
        ${kpi(esc(lbl('nisaV', 'NISA運用資産')), r.nisaV, t.nisaV, pr ? r.nisaV - pr.nisaV : null, 'nisaV')}
      </div>
      <div class="grid two">
        <div class="card"><h3>资产推移 — 实线=实绩，虚线=预测</h3>
          <div class="chart-legend"><span><i class="sw" style="background:var(--series-1)"></i>SUM（元金ベース）</span><span><i class="sw" style="background:var(--series-2)"></i>NISA運用資産を含む評価額</span><span><i class="sw dash"></i>预测</span></div>
          <div id="chAssets"></div></div>
        <div class="card"><h3>每月 ${esc(lbl('takehome', '手取り'))} vs ${esc(lbl('spend', '支出'))}（含前后月份）</h3>
          <div class="chart-legend"><span><i class="sw box" style="background:var(--series-1)"></i>${esc(lbl('takehome', 'IBS 手取り'))}</span><span><i class="sw box" style="background:var(--series-2)"></i>${esc(lbl('spend', '支出合計'))}</span><span><i class="sw box" style="background:repeating-linear-gradient(45deg,var(--text-3) 0 2px,transparent 2px 5px)"></i>预测</span></div>
          <div id="chFlow"></div></div>
      </div>
      <div class="grid dashpair">
        ${goalCardHtml(cur)}
        <div class="card" id="catCard"></div>
      </div>
      <div class="card" style="margin-top:16px"><h3>年度汇总（4月〜3月）</h3>
        <div style="overflow-x:auto"><table class="list"><thead><tr><th>年度</th><th>区分</th><th class="num">手取り${ui.dashAvg ? '（月平均）' : '合計'}</th><th class="num">支出${ui.dashAvg ? '（月平均）' : '合計'}</th><th class="num">貯蓄・投資${ui.dashAvg ? '（月平均）' : ''}</th><th class="num">年度末 SUM</th><th class="num">年度末 NISA運用資産</th></tr></thead>
        <tbody>${fyRows}</tbody></table></div>
        <p class="small muted">紫色底 = 全部为预测的年度；左侧紫条 = 实绩与预测混合的年度。</p></div></div>`;

    // 支出分类卡：可切换年度（‹ 年度 ›）
    if (view.dashFy == null || !fys.includes(view.dashFy)) view.dashFy = E.fiscalYear(cur);
    const drawCat = () => {
      const fy = view.dashFy, i = fys.indexOf(fy);
      const n = E.ymRange(`${fy}-04`, `${fy + 1}-03`).filter((ym) => calc.res[ym]).length;
      $('#catCard').innerHTML = `<div class="cardhead"><h3>支出分类 ${ui.dashAvg ? `· 月平均（${n} 个月）` : '· 年度合计'}<span class="muted small">（实色=实绩，斜纹=预测）</span></h3>
        <span class="fysw"><button class="btn icon small" id="cfPrev" ${i <= 0 ? 'disabled' : ''} title="上一年度">‹</button>
        <select id="cfSel" class="btn small">${fys.map((y) => `<option value="${y}" ${y === fy ? 'selected' : ''}>${y}年度</option>`).join('')}</select>
        <button class="btn icon small" id="cfNext" ${i >= fys.length - 1 ? 'disabled' : ''} title="下一年度">›</button></span></div>
        <div class="catbars">${catBars(fy, !!ui.dashAvg)}</div>`;
      $('#cfPrev').onclick = () => { view.dashFy = fys[i - 1]; drawCat(); };
      $('#cfNext').onclick = () => { view.dashFy = fys[i + 1]; drawCat(); };
      $('#cfSel').onchange = (e) => { view.dashFy = +e.target.value; drawCat(); };
    };
    drawCat();
    const gn = app.querySelector('.goaltbl tr.gnow'), gw = app.querySelector('.goalwrap');
    if (gn && gw) gw.scrollTop = Math.max(0, gn.offsetTop - 60);
    if ($('#goalAll')) $('#goalAll').onchange = (e) => { ui.goalAll = e.target.checked; saveUi(); render(); };
    app.querySelectorAll('[data-avg]').forEach((b) => b.onclick = () => { ui.dashAvg = b.dataset.avg === '1'; saveUi(); render(); });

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

  function goalCardHtml(cur) {
    const g = data.settings.goals;
    if (!g || !g.rows || !g.rows.length) return `<div class="card goalcard"><div class="cardhead"><h3>长期目标</h3><button class="btn small" data-go="data" data-scroll="goalSet">添加年度目标 →</button></div>
      <p class="small muted">在「数据与设置 → 长期目标」粘贴 Excel 里的年度目标表，这里会逐年对比实绩和预测。</p></div>`;
    const u = g.unit, uName = (GOAL_UNITS.find((x) => x[0] === u) || [0, ''])[1];
    const f = (v) => (v === null || v === undefined ? '' : plain(Math.round(v * 10) / 10));
    const curY = goalYearOf(g, cur);
    const refN = g.cols.filter((c) => !c.link).length;
    const show = g.cols.map((c, i) => [c, i]).filter(([c]) => c.link || ui.goalAll);
    // 元金：括号里显示计划比上一年增加了多少
    const incOf = (ri, i) => { const p = g.rows[ri - 1], t = g.rows[ri].v[i]; return p && p.y === g.rows[ri].y - 1 && p.v[i] !== null && t !== null ? t - p.v[i] : null; };
    const incHtml = (ri, i) => { const d = incOf(ri, i); return d === null ? '' : `<span class="ginc">（${d >= 0 ? '+' : '−'}${f(Math.abs(d))}）</span>`; };
    const body = g.rows.map((row, ri) => {
      const ym = goalYm(g, row.y), res = calc.res[ym];
      const tds = show.map(([c, i]) => {
        const t = row.v[i];
        if (!c.link) return `<td class="num muted">${f(t)}</td>`;
        if (t === null) return '<td></td>';
        const inc = c.link === 'nisaP' ? incHtml(ri, i) : '';
        if (!res) return `<td class="num gl"><b>${f(t)}${inc}</b><span class="gsub muted">无数据</span></td>`;
        const a = res[c.link] / u, pct = t ? (a / t) * 100 : null, ok = a >= t;
        return `<td class="num gl ${isFc(ym) ? 'gfc' : ''}" title="${ymLabel(ym)} ${isFc(ym) ? '预测' : '实绩'}：${yen(res[c.link])}"><b>${f(t)}${inc}</b>
          <span class="gsub ${ok ? 'up' : 'down'}">${isFc(ym) ? '预' : '实'} ${f(Math.round(a))}${pct !== null ? ` · ${pct.toFixed(0)}%` : ''}</span>
          ${pct !== null ? `<i class="gbar ${ok ? 'ok' : 'ng'} ${isFc(ym) ? 'f' : ''}"><b style="width:${Math.max(2, Math.min(100, pct)).toFixed(0)}%"></b></i>` : ''}</td>`;
      }).join('');
      return `<tr class="${row.y === curY ? 'gnow' : ''}"><td>${row.y}</td>${tds}</tr>`;
    }).join('');
    return `<div class="card goalcard"><div class="cardhead"><h3>长期目标</h3><span class="row">${refN ? `<label class="small muted gref"><input type="checkbox" id="goalAll" ${ui.goalAll ? 'checked' : ''}> 参考列（${refN}）</label>` : ''}<button class="btn small" data-go="data" data-scroll="goalSet">编辑</button></span></div>
      <p class="small muted gnote">单位：${uName} · 对比${g.at === 'cy' ? '每年 12 月' : '年度末 3 月'}的余额 · <span class="up">绿</span> = 达到目标，<span class="down">红</span> = 未达到</p>
      <div class="goalwrap"><table class="list goaltbl"><thead><tr><th>${esc(g.yearName || '年度')}</th>${show.map(([c]) => `<th class="num">${esc(c.name)}${c.link ? `<small>↔ ${esc((GOAL_LINKS().find((x) => x[0] === c.link) || ['', ''])[1])}</small>` : ''}</th>`).join('')}</tr></thead>
      <tbody>${body}</tbody></table></div></div>`;
  }
  function catBars(fy, avg) {
    const ms = E.ymRange(`${fy}-04`, `${fy + 1}-03`).filter((ym) => calc.res[ym]);
    const dv = avg ? Math.max(1, ms.length) : 1;   // 月平均 = 年度内有数据的月份平均
    const sum = (key, fc) => ms.filter((ym) => isFc(ym) === fc).reduce((a, ym) => a + (calc.res[ym][key] || 0), 0) / dv;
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
      <span class="num">${plain(Math.round(r.a + r.f))}</span></div>`).join('') || '<div class="muted small">这个年度没有支出数据</div>';
  }

  // ---------------------------------------------------------------- month table
  function renderTable(app) {
    const months = monthsList();
    const fys = [...new Set(months.map(E.fiscalYear))];
    if (view.fy == null || !fys.includes(view.fy)) view.fy = E.fiscalYear(lastActual());
    const fy = view.fy;
    const cols = E.ymRange(`${fy}-04`, `${fy + 1}-03`);
    const res = calc.res;
    const layout = E.buildLayout(data.settings).filter((r) => !r.mir || ui.showItems !== false);

    const head = cols.map((ym) => {
      const m = data.months[ym];
      if (!m) return `<th class="colhead"><span class="m">${+ym.slice(5)}月</span><span class="pill" style="opacity:.4">—</span></th>`;
      const fc = m.status === 'forecast';
      const pg = fc && m.cs ? monthProgress(m) : null;
      return `<th class="colhead ${fc ? 'fc' : ''}${ym === thisYm ? ' now' : ''}" data-ym="${ym}" title="点击切换整月的 实绩/预测${pg ? `（已确认 ${pg.done}/${pg.all} 项）` : ''}"><span class="m">${+ym.slice(5)}月</span><span class="pill ${fc ? 'forecast' : 'actual'}">${fc ? '预测' : '实绩'}${pg ? ` <small>${pg.done}/${pg.all}</small>` : ''}</span></th>`;
    }).join('');

    const sumable = (row) => !(row.cls || '').includes('bal') && !(row.ov || '').startsWith('ov_') && row.i !== 'profit' && !(row.i || '').startsWith('ov_');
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
    const rowKey = rowKeyOf;
    const nowCls = (ym) => (ym === thisYm ? ' now' : '');
    let secCollapsed = false, hideBelow = null;
    const body = layout.map((row, idx) => {
      if (row.h) {
        const key = 's:' + row.h;
        secCollapsed = !!ui.collapsed[key]; hideBelow = null;
        return `<tr class="h"><td class="lab tg" data-tg="${esc(key)}"><div class="lw">${triHtml(secCollapsed)}<span class="lt">${esc(row.hl)}</span>${hidHtml(secCollapsed, hiddenCount(layout, idx))}<button class="mng" data-mng="${esc('label:' + row.lk)}" title="改名">✎</button></div></td>${cols.map((ym) => `<td class="${nowCls(ym)}"></td>`).join('')}<td class="yr"></td></tr>`;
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
        return `<tr class="add"><td class="lab lvl1"><button class="link addbtn" data-newitem="${m.id}">＋ 添加项目</button></td>${cols.map(() => '<td></td>').join('')}<td class="yr"></td></tr>`;
      }
      const label = row.l;
      const cls = `${row.cls || ''}`;
      let yr = 0, yn = 0;
      const cells = cols.map((ym) => {
        const m = data.months[ym];
        const r = res[ym];
        if (!m || !r) return '<td></td>';
        const ck = row.i || (row.mir && row.mir.startsWith('a:') ? row.mir : '');
        const fc = ((ck ? cellSt(m, ck) : m.status) === 'forecast' ? 'fc' : '') + nowCls(ym) + (ck && m.cs && m.cs[ck] ? ' cst' : '');
        let val, kls = 'v num ' + fc, attrs = '', note = '';
        if (row.mir) {   // 分类下的项目（只读，金额来自支付方式下的那一行）
          val = row.mir.startsWith('rem:') ? (r[row.mir] || 0) : (typeof m.v[row.mir] === 'number' ? m.v[row.mir] : 0);
          kls += ' calc mirror'; attrs = `data-ym="${ym}" data-raw="${Math.round(val * 100) / 100}" data-src="${esc(row.mir)}"`;
          note = row.mir.startsWith('a:') ? m.notes[row.mir] : '';
        } else if (row.i) {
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
            else if (row.ov.startsWith('ov:')) kls += ' calc';
            note = m.notes[row.ov];
          } else { kls += ' calc'; attrs = `data-ym="${ym}" data-raw="${Math.round(val * 100) / 100}"`; }
        }
        if (note && !(row.c && row.c.startsWith('c:'))) kls += ' has-note';
        if (val < 0) kls += ' neg';
        if (!val) kls += ' zero';
        yr += val; yn++;
        const title = [note, kls.includes(' ov') ? (row.ov.startsWith('ov_') ? '余额实绩值（覆盖计算值）' : '手动填写（覆盖计算值，清空恢复自动）') : '', kls.includes('auto') ? row.hint : '', kls.includes('from-plan') ? '仍是预测时的计划值' : ''].filter(Boolean).join(' · ');
        return `<td class="${kls}" ${attrs} ${title ? `title="${esc(title)}"` : ''}>${val ? plain(val) : '–'}</td>`;
      }).join('');
      // 隐藏空行：全年度为 0 的叶子行（余额与合计行除外）
      if (ui.hideEmpty && !isParent && !row.ov && !/bal|total/.test(cls) && cols.every((ym) => {
        const m = data.months[ym], r = res[ym]; if (!m || !r) return true;
        return !(row.i ? (typeof m.v[row.i] === 'number' ? m.v[row.i] : row.auto ? r[row.auto] : 0) : r[row.c]);
      })) return '';
      const yrCell = sumable(row) ? `<td class="num yr" data-raw="${ui.yrAvg ? Math.round(yr / (yn || 1)) : yr}">${plain(ui.yrAvg ? Math.round(yr / (yn || 1)) : yr)}</td>` : '<td class="yr"></td>';
      const lvl = row.lvl ? `lvl${Math.min(row.lvl, 5)}` : '';
      const tri = isParent ? triHtml(collapsed) : '<span class="tri"></span>';
      const hid = isParent ? hidHtml(collapsed, hiddenCount(layout, idx)) : '';
      // 支付方式下的行：标出所属大分類
      let badge = '';
      if (row.mir) badge = `<span class="via" title="金额在「${esc(row.via)}」下输入">${esc(row.via)}</span>${row.lost ? '<span class="lostmark" title="原来的分类已被删除，按规则计入这里；点 ✎ 重新选择分类">分类已删除</span>' : ''}`;
      else if (row.method && row.cat && (row.i || row.remOf)) {
        const anc = E.catPath(S.cats, row.cat);
        if (anc.length) badge = `<span class="catbadge" title="${esc(anc.map((x) => x.name).join(' › '))}">${esc(anc.map((x) => x.name).join(' › '))}</span>`;
      }
      const mng = manageSpec(row);
      const mbtn = mng ? `<button class="mng" data-mng="${esc(mng)}" title="编辑 / 移动 / 删除">✎</button>` : '';
      const shown = row.method && row.i && row.i.startsWith('a:') ? esc(label.replace(/^→ /, '')) : esc(label);
      const dnd = dragSpecOf(row);
      const grip = dnd ? `<span class="grip" data-drag="${esc(dnd)}" title="拖动调整顺序${dnd.startsWith('cat:') ? '（拖到另一分类的中间 = 放到它下面）' : ''}">⠿</span>` : '';
      return `<tr class="${cls}" data-rk="${esc(rowKey(row))}" ${dnd ? `data-drop="${esc(dnd)}"` : ''}><td class="lab ${lvl} ${row.neg ? 'neg-lab' : ''} ${isParent ? 'tg' : ''}" ${isParent ? `data-tg="${esc(rowKey(row))}"` : ''} title="${esc(label)}${isParent ? '（点击折叠/展开）' : ''}"><div class="lw">${grip}${tri}${row.method && row.i && row.i.startsWith('a:') ? '<span class="arrow">→</span>' : ''}<span class="lt">${shown}</span>${hid}${badge}${mbtn}</div></td>${cells}${yrCell}</tr>`;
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
        <label class="chk" title="在每个分类下列出计入它的项目（只读，金额在支付方式下输入）"><input type="checkbox" id="showItems" ${ui.showItems !== false ? 'checked' : ''}> 分类下显示项目</label>
        <span id="selInfo" class="muted small" style="margin-left:auto"></span>
        <button class="btn small ${ui.props === false ? '' : 'on'}" id="propsBtn" title="显示 / 隐藏右侧属性栏">▤ 属性栏</button>
        <div class="help"><kbd>↑↓←→</kbd> 移动 · <kbd>Shift</kbd>+方向 多选 · 输入数字直接改 · <kbd>Enter</kbd>/<kbd>F2</kbd> 编辑 · <kbd>Del</kbd> 清除 · <kbd>Ctrl+C/V</kbd> 复制粘贴 · <kbd>Ctrl+Z</kbd> 撤销 · 双击/<kbd>Alt+Enter</kbd> 详情和备注 · 点击月份切换实绩/预测 · <span class="legend-swatch in"></span>输入 · <span class="legend-swatch calc"></span>自动计算（也可填写覆盖） · <span style="color:var(--ov)">●</span> 已手动覆盖（<kbd>Del</kbd> 恢复自动） · <i>斜体</i> 自动计算</div>
      </div>
      <div class="tbl-area"><div class="tbl-wrap"><table class="sheet${(ui.labW || 260) < 200 ? ' narrowlab' : ''}" style="--labw:${ui.labW || 260}px">
        <thead><tr><th class="lab">项目<span class="colresize" title="拖动调整宽度 · 双击自动适应"></span></th>${head}<th class="yr yrhead" id="yrHead" title="点击切换：年度合计 ⇄ 月平均（按有数据的月份平均）">${ui.yrAvg ? '月平均' : '年度合计'} <span class="sw">⇄</span><small>${ui.yrAvg ? `${cols.filter((ym) => data.months[ym] && res[ym]).length} 个月` : ''}</small></th></tr></thead>
        <tbody>${body}</tbody></table></div>
        <aside class="props" id="props"></aside></div>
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
    app.querySelectorAll('.sheet [data-tg]').forEach((td) => td.addEventListener('click', (e) => {   // 手机月卡片另有处理
      if (e.target.closest('button,select')) return;
      const k = td.dataset.tg; if (ui.collapsed[k]) delete ui.collapsed[k]; else ui.collapsed[k] = true;
      saveUi(); render();
    }));
    $('#expAll').onclick = () => { ui.collapsed = {}; saveUi(); render(); };
    $('#colAll').onclick = () => {
      layout.forEach((row, i) => { const nx = layout[i + 1]; if (!row.h && nx && !nx.h && (nx.lvl || 0) > (row.lvl || 0)) ui.collapsed[rowKey(row)] = true; });
      saveUi(); render();
    };
    $('#yrHead').onclick = () => { ui.yrAvg = !ui.yrAvg; saveUi(); render(); };
    $('#hideEmpty').onchange = (e) => { ui.hideEmpty = e.target.checked; saveUi(); render(); };
    $('#showItems').onchange = (e) => { ui.showItems = e.target.checked; saveUi(); render(); };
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
      td.addEventListener('mousedown', (e) => { if (e.target.closest('input,.fillh')) return; e.preventDefault(); selectCell(td, e.shiftKey); });
      td.addEventListener('dblclick', () => { if (td.dataset.k) openEditor(td); else if (td.dataset.src) jumpToSource(td); });
    });
    $('#propsBtn').onclick = () => { ui.props = ui.props === false; saveUi(); render(); };
    if (!window.__propsRz) { window.__propsRz = true; window.addEventListener('resize', () => { const b = $('#props'); if (b && !isNarrow()) propsFrame(b); }); }
    paintSel();
    app.querySelectorAll('button[data-newitem]').forEach((b) => b.addEventListener('click', (e) => { e.stopPropagation(); openManage(b, 'newitem:' + b.dataset.newitem); }));
    app.querySelectorAll('button.mng').forEach((b) => b.addEventListener('click', (e) => { e.stopPropagation(); openManage(b, b.dataset.mng); }));
    app.querySelectorAll('button[data-new]').forEach((b) => b.addEventListener('click', (e) => { e.stopPropagation(); openManage(b, b.dataset.new === 'cat' ? 'newcat' : 'newmethod'); }));
  }

  // 「项目」列宽度：拖动调整，双击自动适应最长的项目名；按设备保存
  function bindLabResize(table) {
    const h = table && table.querySelector('.colresize'); if (!h) return;
    const clamp = (w) => Math.round(Math.max(120, Math.min(640, w)));
    const setW = (w) => { table.style.setProperty('--labw', clamp(w) + 'px'); table.classList.toggle('narrowlab', clamp(w) < 200); };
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
      table.classList.add('measuring');   // 内容不收缩，按完整宽度测量
      let max = 0;
      table.querySelectorAll('tbody td.lab').forEach((td) => { max = Math.max(max, td.scrollWidth); });
      table.classList.remove('measuring');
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

  // ---------------------------------------------------------------- 分类 / 支付方式 / 项目 的管理
  // 结构：金额只记在「支付方式 → 项目」上（如 イオンVISA → fit365）；每个项目归入一个分类。
  // 分类只是汇总用的分组：任意多级、任何一级都可以被项目归入；上级合计 = 自己 + 所有下级。
  // 所以改分类（改名、移动、合并、删除）永远不会移动或丢失金额。
  function dragSpecOf(row) {
    if (row.mir) return '';
    if (row.c && row.c.startsWith('c:')) return 'cat:' + row.cat;
    if (row.method && ((row.i || '').startsWith('t:') || (row.c || '').startsWith('m:'))) return 'method:' + row.method;
    if (row.item) return 'item:' + row.method + ':' + row.item;
    return '';
  }
  function manageSpec(row) {
    if (row.c && row.c.startsWith('c:')) return 'cat:' + row.cat;
    if (row.item) return 'item:' + row.method + ':' + row.item;
    if (row.method && ((row.i || '').startsWith('t:') || (row.c || '').startsWith('m:'))) return 'method:' + row.method;
    if (row.remOf) return 'method:' + row.remOf;
    if (row.lk) return 'label:' + row.lk;
    return '';
  }
  const S_ = () => data.settings;
  // 表格行的键（选区、折叠用）；分类下的项目镜像行用 x: 前缀，和支付方式下的原行区分
  // 折叠后被隐藏的行数：区块 = 到下一个区块标题为止；行 = 之后层级更深的连续行
  function hiddenCount(layout, idx) {
    const row = layout[idx]; let n = 0;
    for (let j = idx + 1; j < layout.length; j++) {
      const x = layout[j]; if (x.h) break;
      if (x.addRow || x.addCat || x.addMethod) continue;
      if (!row.h && (x.lvl || 0) <= (row.lvl || 0)) break;
      n++;
    }
    return n;
  }
  const triHtml = (shut, n) => `<span class="tri ${shut ? 'shut' : ''}" aria-label="${shut ? '展开' : '折叠'}">${shut ? '+' : '−'}</span>`;
  const hidHtml = (shut, n) => (shut && n ? `<span class="hidn" title="已折叠 ${n} 行">+${n}</span>` : '');
  function rowKeyOf(row) { return row.mir ? 'x:' + row.mir : 'r:' + (row.i || row.c || row.addRow || ''); }
  const catName = (id) => (S_().cats.find((c) => c.id === id) || {}).name || '（已删除的分类）';
  const catPathName = (id) => E.catPath(S_().cats, id).map((x) => x.name).join(' › ') || '（已删除的分类）';
  const methOf = (mid) => S_().methods.find((x) => x.id === mid);
  const itemOf = (mid, id) => E.itemOf(S_(), mid, id);
  const monthsUsing = (pred) => Object.values(data.months).filter((m) => [m.v, m.plan || {}].some((v) => Object.keys(v).some((k) => pred(k) && v[k]))).length;
  const catIdsUnder = (id) => E.catDesc(S_().cats, id);
  // 归入某分类（含下级）的项目 / 余额
  const catItems = (id) => { const ids = catIdsUnder(id); return S_().methods.flatMap((m) => (m.items || []).filter((it) => ids.includes(it.cat)).map((it) => ({ m, it }))); };
  const catDefs = (id) => { const ids = catIdsUnder(id); return S_().methods.filter((m) => m.kind === 'total' && ids.includes(m.def)); };
  // 分类选择：所有分类按层级缩进，任何一级都可以选
  const catOptions = (sel, excludeIds = []) => E.catFlat(S_().cats).filter((n) => !excludeIds.includes(n.id))
    .map((n) => `<option value="${n.id}" ${n.id === sel ? 'selected' : ''}>${'　'.repeat(n.depth)}${esc(n.name)}</option>`).join('');
  const catSelect = (id, sel, opts = {}) => `<select id="${id}" class="in">${catOptions(sel, opts.exclude || [])}${opts.allowNew ? '<option value="__new">＋ 新建分类…</option>' : ''}</select>`;
  const parentSelect = (id, sel, selfId, topLabel = '（顶级分类）') => `<select id="${id}" class="in"><option value="">${topLabel}</option>${
    catOptions(sel, selfId ? catIdsUnder(selfId) : [])}</select>`;
  // 「新建分类」嵌在分类选择里：选 ＋ 新建分类… 时显示名称和上级
  const newCatFields = (p) => `<div id="${p}Box" class="newcat" hidden><input type="text" id="${p}Name" placeholder="新分类名称，例：健身美容" autocomplete="off">
      <span class="small muted">放在</span>${parentSelect(p + 'Par', '', null)}</div>`;
  function bindNewCat(selId, p, defParent) {
    const sel = $('#' + selId);
    sel.addEventListener('change', () => {
      const on = sel.value === '__new'; $('#' + p + 'Box').hidden = !on;
      if (on) { if (defParent) $('#' + p + 'Par').value = defParent(); $('#' + p + 'Name').focus(); }
    });
    // 保存时：需要的话先建分类，返回分类 id（名称为空则返回 null）
    return () => {
      if (sel.value !== '__new') return sel.value;
      const name = $('#' + p + 'Name').value.trim();
      if (!name) { $('#' + p + 'Name').focus(); return null; }
      return addCat(name, $('#' + p + 'Par').value || null);
    };
  }
  function addCat(name, parent) {
    const id = newId();
    S_().cats.push({ id, name, parent: parent || null });   // 同级顺序 = 数组顺序 → 放在最后
    return id;
  }
  // 删除分类（及其下级）：里面的项目和余额改为归入 to
  function deleteCat(id, to) {
    const S = S_(), ids = catIdsUnder(id);
    S.cats = S.cats.filter((c) => !ids.includes(c.id));
    S.methods.forEach((m) => { (m.items || []).forEach((it) => { if (ids.includes(it.cat)) it.cat = to; }); if (ids.includes(m.def)) m.def = to; });
  }
  // 删除后的默认去处：上级，否则第一个其他顶级分类
  const catFallback = (id) => { const c = S_().cats.find((x) => x.id === id); return (c && c.parent) || (E.catTree(S_().cats).find((t) => t.id !== id) || {}).id || null; };
  function addItem(mid, name, cat) { const id = newId(); methOf(mid).items.push({ id, name, cat }); return id; }
  function deleteItem(mid, id) {
    const key = `a:${mid}:${id}`;
    for (const ym in data.months) { const mm = data.months[ym]; [mm.v, mm.plan].forEach((v) => { if (v) delete v[key]; }); delete mm.notes[key]; }
    const m = methOf(mid); m.items = m.items.filter((x) => x.id !== id);
  }
  // 拖动排序：分类（前/后/放入里面）、支付方式（前/后）、同一支付方式下的项目（前/后）
  function moveCat(id, targetId, pos) {
    const S = S_();
    if (id === targetId || catIdsUnder(id).includes(targetId)) { toast('不能放到自己的下级里'); return false; }
    const c = S.cats.find((x) => x.id === id), t = S.cats.find((x) => x.id === targetId);
    if (!c || !t) return false;
    const cats = S.cats.filter((x) => x.id !== id);
    c.parent = pos === 'inside' ? t.id : (t.parent || null);
    if (pos === 'inside') cats.push(c);
    else cats.splice(cats.indexOf(t) + (pos === 'after' ? 1 : 0), 0, c);
    S.cats = cats;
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
    else if (dt === 'item' && pt === 'item' && da[0] === pa[0]) {
      const m = methOf(da[0]); m.items = moveListItem(m.items, da[1], pa[1], pos, (x) => x.id); save('顺序已更新', { undoable: true });
    }
  }
  const dropOk = (drag, drop) => {
    if (!drag || !drop || drag === drop) return false;
    const [dt, d1] = drag.split(':'), [pt, p1] = drop.split(':');
    if (dt !== pt) return false;
    if (dt === 'cat') return !catIdsUnder(d1).includes(p1);
    if (dt === 'item') return d1 === p1;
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

  // 弹出框始终完整显示在画面内：优先在按钮下方，放不下就放上方，再不行就贴着画面边缘；太高则框内滚动
  let popAnchor = null, popRect = null;
  function anchorRect() {
    if (editing) { const td = cellOf(editing.ym, editing.k); if (td) return td.getBoundingClientRect(); }
    if (popAnchor && popAnchor.isConnected) { const r = popAnchor.getBoundingClientRect(); if (r.width || r.height) return r; }
    return popRect;
  }
  function placePop() {
    const p = $('#pop'); if (p.hidden) return;
    if (isNarrow()) {   // 手机：底部弹出；软键盘弹出时贴在键盘上方，不被遮住
      const vv = window.visualViewport;
      if (vv) { const kb = Math.max(0, window.innerHeight - vv.height - vv.offsetTop); p.style.bottom = kb + 'px'; p.style.maxHeight = Math.round(vv.height * 0.85) + 'px'; }
      else { p.style.bottom = ''; p.style.maxHeight = ''; }
      return;
    }
    p.style.bottom = '';
    const r = anchorRect(); if (!r) return;
    const vw = document.documentElement.clientWidth, vh = window.innerHeight, m = 8;
    p.style.maxHeight = (vh - 2 * m) + 'px'; p.style.overflowY = 'auto';
    const pw = p.offsetWidth, ph = p.offsetHeight;
    let left = r.left;
    if (left + pw > vw - m) left = r.right - pw;
    left = Math.max(m, Math.min(left, vw - pw - m));
    let top = r.bottom + 4;
    if (top + ph > vh - m) { const above = r.top - 4 - ph; top = above >= m ? above : vh - m - ph; }
    top = Math.max(m, Math.min(top, vh - m - ph));   // 格子滚出画面时，框也始终留在画面内
    p.style.left = left + window.scrollX + 'px';
    p.style.top = top + window.scrollY + 'px';
  }
  // 内容变化（展开删除框、新建分类等）或窗口变化时重新定位
  new ResizeObserver(() => placePop()).observe($('#pop'));
  ['toggle', 'change', 'input'].forEach((ev) => $('#pop').addEventListener(ev, () => setTimeout(placePop, 0), true));
  window.addEventListener('resize', placePop);
  if (window.visualViewport) { window.visualViewport.addEventListener('resize', placePop); window.visualViewport.addEventListener('scroll', placePop); }
  // 页面或表格内部滚动时都重新定位（capture 才能收到表格容器的 scroll）
  document.addEventListener('scroll', () => { if (!$('#pop').hidden) placePop(); }, { passive: true, capture: true });
  function showPop(anchor, html) {
    const p = $('#pop'); p.innerHTML = html; p.hidden = false; editing = null;
    popAnchor = anchor; popRect = anchor.getBoundingClientRect();
    placePop();
    const f = p.querySelector('input,select'); if (f) { f.focus({ preventScroll: true }); if (f.select) f.select(); }
    p.querySelectorAll('input').forEach((i) => i.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); const b = p.querySelector('.btn.primary'); if (b) b.click(); } }));
    return p;
  }

  // 自定义名称：优先 settings.labels，否则默认名
  const lbl = (key, def) => ((data.settings.labels || {})[key] || def);

  // ================================================================ 长期目标（按年度，从 Excel 粘贴）
  // settings.goals = { unit, at:'fy'|'cy', cols:[{name, link}], rows:[{y, v:[…]}] }
  const GOAL_LINKS = () => [['', '不对比（仅作参考）'], ['mizuhoBal', lbl('mizuhoBal', 'Mizuho貯金')], ['nisaP', lbl('nisaP', 'NISA元金')],
    ['nisaV', lbl('nisaV', 'NISA運用資産')], ['total', lbl('total', 'SUM（残り＋貯金＋NISA元金）')], ['totalValue', 'SUM（NISA 按評価額）'], ['remain', lbl('remain', '今月残り')]];
  const GOAL_UNITS = [[1, '円'], [1000, '千円'], [10000, '万円'], [1000000, '百万円']];
  const goalGuess = (name) => (/貯金|貯蓄|mizuho|储蓄|存款/i.test(name) ? 'mizuhoBal' : /元金|本金/.test(name) ? 'nisaP'
    : /JPY|運用|評価|评价|nisa/i.test(name) ? 'nisaV' : /^SUM|総資産|总资产/i.test(name) ? 'total' : /残/.test(name) ? 'remain' : '');
  function parseGoals(text) {
    const lines = text.replace(/\r/g, '').split('\n').filter((l) => l.trim());
    const split = (l) => (l.includes('\t') ? l.split('\t') : l.trim().split(/\s*,\s*|\s{2,}/));
    const num = (x) => { const t = String(x || '').replace(/[,，¥円\s]/g, ''); if (t === '') return null; const v = Number(t); return isFinite(v) ? v : null; };
    let head = null; const rows = [];
    lines.forEach((l) => {
      const c = split(l), y = parseInt(String(c[0]).trim(), 10);
      if (/^\s*\d{4}/.test(c[0]) && y > 1900 && y < 2200) rows.push({ y, v: c.slice(1).map(num) });
      else if (!rows.length) head = c;
    });
    if (!rows.length) return null;
    const n = Math.max(...rows.map((r) => r.v.length), head ? head.length - 1 : 0);
    rows.forEach((r) => { while (r.v.length < n) r.v.push(null); });
    // 去掉整列为空、且没有列名的列
    const cols = [];
    for (let i = 0; i < n; i++) {
      const name = head && head[i + 1] ? String(head[i + 1]).trim() : '';
      cols.push({ name: name || `列${i + 2}`, link: goalGuess(name), empty: !name && rows.every((r) => r.v[i] === null) });
    }
    const keep = cols.map((c, i) => (c.empty ? -1 : i)).filter((i) => i >= 0);
    const big = rows.some((r) => r.v.some((x) => x !== null && Math.abs(x) >= 100000));
    return { unit: big ? 1 : 10000, at: 'fy', yearName: head && head[0] ? String(head[0]).trim() : '年度',
      cols: keep.map((i) => ({ name: cols[i].name, link: cols[i].link })), rows: rows.map((r) => ({ y: r.y, v: keep.map((i) => r.v[i]) })) };
  }
  const goalYm = (g, y) => (g.at === 'cy' ? `${y}-12` : `${y + 1}-03`);
  const goalYearOf = (g, ym) => (g.at === 'cy' ? +ym.slice(0, 4) : E.fiscalYear(ym));
  // 某个项目在 ym 所属年度的目标金额（円），没有则 null
  function goalTarget(key, ym) {
    const g = data.settings.goals; if (!g || !g.rows) return null;
    const ci = g.cols.findIndex((c) => c.link === key); if (ci < 0) return null;
    const row = g.rows.find((r) => r.y === goalYearOf(g, ym));
    return row && row.v[ci] !== null ? row.v[ci] * g.unit : null;
  }
  function setLabel(key, name) {
    const S = S_(); S.labels = { ...(S.labels || {}) };
    if (name) S.labels[key] = name; else delete S.labels[key];
  }
  // ================================================================ 公式（显示与编辑）
  function rowNames() {
    const out = { '*methods': '全部支付方式的合计' };
    E.buildLayout(S_()).forEach((r) => {
      const k = r.i || r.c; if (!k) return;
      let nm = (r.l || '').replace(/^→ /, '');
      if (r.item) { const mm = methOf(r.method); nm = `${mm ? mm.name : ''} → ${nm}`; }
      if (r.remOf) { const mm = methOf(r.remOf); nm = `${mm ? mm.name : ''} → 未分配`; }
      out[k] = nm;
    });
    return out;
  }
  function termName(t, names) {
    const p = E.parseTerm(t);
    return (names[p.key] || '（已删除的行）') + (p.prev ? '（上月）' : '');
  }
  function formulaText(key, names) {
    names = names || rowNames();
    const F = E.formulasOf(S_())[key]; if (!F) return '';
    if (!F.length) return '= 0';
    return '= ' + F.map((t, i) => `${E.parseTerm(t).sign < 0 ? '− ' : i ? '+ ' : ''}${termName(t, names)}`).join(' ');
  }
  // 哪些计算行用到了 key（本月或上月）
  function usedBy(key) {
    const F = E.formulasOf(S_());
    return Object.keys(F).filter((fk) => F[fk].some((t) => E.parseTerm(t).key === key));
  }
  // 公式编辑器：html + bind()；改动先在面板里排好，点「应用」才写入
  function formulaEditor(key) {
    const names = rowNames();
    const L = E.buildLayout(S_());
    let opts = '<option value="">＋ 添加一行…</option>', grp = '';
    const addOpt = (k) => { opts += `<option value="${esc(k)}">${esc(names[k])}</option>`; };
    opts += '<optgroup label="合计">'; addOpt('*methods'); opts += '</optgroup>';
    L.forEach((r) => {
      if (r.h) { if (grp) opts += '</optgroup>'; grp = r.hl || r.h; opts += `<optgroup label="${esc(grp)}">`; return; }
      const k = r.i || r.c; if (k) addOpt(k);
    });
    if (grp) opts += '</optgroup>';
    const custom = !!(S_().formulas || {})[key];
    const html = `<div class="fx" id="fxList"></div>
      <div class="fxadd"><select id="fxAdd" class="in">${opts}</select>
        <label class="chk small"><input type="checkbox" id="fxPrev"> 用上个月的值</label></div>
      <div class="hint err" id="fxErr" hidden></div>
      <div class="row fxbtns"><button class="btn small" id="fxReset" ${custom ? '' : 'disabled'} title="恢复成最初的公式">恢复默认</button><span style="flex:1"></span>
        <button class="btn small" id="fxUndo" disabled>放弃修改</button><button class="btn small primary" id="fxApply" disabled>应用</button></div>
      <div class="hint">点 <b>+ / −</b> 切换加减，× 移除。改动对所有月份生效；手动填写过数值的格子仍以填写值为准。</div>`;
    const orig = [...E.formulasOf(S_())[key]];
    const st = { terms: [...orig] };
    const showErr = (msg) => { const e = $('#fxErr'); e.textContent = msg; e.hidden = false; };
    const draw = () => {
      const box = $('#fxList'); if (!box) return;
      box.innerHTML = st.terms.length ? st.terms.map((t, i) => {
        const p = E.parseTerm(t);
        return `<div class="fxrow"><button class="fxsign ${p.sign < 0 ? 'minus' : ''}" data-fxs="${i}" title="点击切换 加 / 减">${p.sign < 0 ? '−' : '+'}</button>
          <span class="fxname" title="${esc(termName(t, names))}">${esc(termName(t, names))}</span><button class="fxdel" data-fxd="${i}" title="移除">×</button></div>`;
      }).join('') : '<div class="muted small">（没有任何项，结果为 0）</div>';
      box.querySelectorAll('[data-fxs]').forEach((b) => b.onclick = () => { const i = +b.dataset.fxs; const t = st.terms[i]; st.terms[i] = (t[0] === '-' ? '+' : '-') + t.slice(1); draw(); });
      box.querySelectorAll('[data-fxd]').forEach((b) => b.onclick = () => { st.terms.splice(+b.dataset.fxd, 1); draw(); });
      $('#fxErr').hidden = true;
      const dirty = JSON.stringify(st.terms) !== JSON.stringify(orig);
      $('#fxApply').disabled = !dirty; $('#fxUndo').disabled = !dirty;
    };
    const bind = () => {
      draw();
      $('#fxAdd').onchange = (e) => {
        const k = e.target.value; e.target.value = ''; if (!k) return;
        const prev = $('#fxPrev').checked && k !== '*methods';
        if (k === key && !prev) { showErr('不能直接引用自己（可勾选「用上个月的值」）'); return; }
        st.terms.push('+' + (prev ? 'prev:' : '') + k); $('#fxPrev').checked = false; draw();
      };
      $('#fxUndo').onclick = () => { st.terms = [...orig]; draw(); };
      $('#fxReset').onclick = () => { st.terms = [...E.DEFAULT_FORMULAS[key]]; apply(); };
      $('#fxApply').onclick = apply;
    };
    const apply = () => {
      const cyc = E.formulaCycle(S_(), key, st.terms);
      if (cyc) { showErr('会形成循环计算：' + cyc.map((k) => names[k] || k).join(' → ')); return; }
      const S = S_(); S.formulas = { ...(S.formulas || {}) };
      if (JSON.stringify(st.terms) === JSON.stringify(E.DEFAULT_FORMULAS[key])) delete S.formulas[key]; else S.formulas[key] = [...st.terms];
      save('公式已更新', { undoable: true });
    };
    return { html, bind };
  }

  // ================================================================ 右侧属性栏（类似 PPT「设置格式」窗格）
  ui.propSec = ui.propSec || {};
  // 分类下的镜像格 → 跳到支付方式下的原始格并打开编辑
  function jumpToSource(td) {
    const src = td.dataset.src, ym = td.dataset.ym;
    const key = src.startsWith('rem:') ? 't:' + src.slice(4) : src;
    const t = cellOf(ym, key);
    if (!t) { toast('原始的行被折叠或隐藏了，请先展开「支払方法別」'); return; }
    ensureVisible(t);
    const p0 = posOf(t); sel = { a: p0, f: p0 }; paintSel();
    openEditor(t);
  }
  function openPropsSection(sec) {
    closePop();
    ui.props = true; ui.propSec[sec] = true; saveUi();
    if (view.tab !== 'table') { view.tab = 'table'; }
    render();
    const d = document.querySelector(`#props details[data-sec="${sec}"]`); if (d) d.scrollIntoView({ block: 'nearest' });
  }
  // 停靠 / 收起 / 浮动 / 宽度：作用在 <aside> 本身（重绘内容时保持）
  function propsFrame(box) {
    const fl = ui.props !== false && ui.propsFloat;
    box.classList.toggle('collapsed', ui.props === false);
    box.classList.toggle('floating', !!fl);
    box.closest('.tbl-area').classList.toggle('pfloat', !!fl);
    const w = Math.max(220, Math.min(620, ui.propsW || 300));
    box.style.width = ui.props === false ? '' : w + 'px';
    if (fl) {
      const x = Math.max(0, Math.min(fl.x, window.innerWidth - 120)), y = Math.max(0, Math.min(fl.y, window.innerHeight - 60));
      box.style.left = x + 'px'; box.style.top = y + 'px'; box.style.maxHeight = Math.max(240, window.innerHeight - y - 16) + 'px';
    } else { box.style.left = ''; box.style.top = ''; const wr = $('.tbl-wrap'); if (wr && wr.style.maxHeight) box.style.maxHeight = wr.style.maxHeight; }
  }
  function bindPropsFrame(box) {
    // 左边缘拖动 = 调整宽度
    const rz = box.querySelector('.presize');
    if (rz) rz.addEventListener('pointerdown', (e) => {
      e.preventDefault(); rz.setPointerCapture(e.pointerId);
      const x0 = e.clientX, w0 = box.getBoundingClientRect().width;
      const mv = (ev) => { ui.propsW = Math.round(Math.max(220, Math.min(620, w0 - (ev.clientX - x0)))); box.style.width = ui.propsW + 'px'; };
      const up = () => { rz.removeEventListener('pointermove', mv); rz.removeEventListener('pointerup', up); rz.removeEventListener('pointercancel', up); saveUi(); };
      rz.addEventListener('pointermove', mv); rz.addEventListener('pointerup', up); rz.addEventListener('pointercancel', up);
    });
    // 拖动标题栏 = 拖出成浮动窗口；拖回窗口右边缘 = 重新停靠
    const hd = box.querySelector('.phead');
    if (hd) hd.addEventListener('pointerdown', (e) => {
      if (e.target.closest('button')) return;
      e.preventDefault(); hd.setPointerCapture(e.pointerId);
      const r0 = box.getBoundingClientRect(), dx = e.clientX - r0.left, dy = e.clientY - r0.top;
      let moved = false;
      const mv = (ev) => {
        if (!moved && Math.abs(ev.clientX - e.clientX) + Math.abs(ev.clientY - e.clientY) < 6) return;
        moved = true;
        ui.propsFloat = { x: ev.clientX - dx, y: ev.clientY - dy }; propsFrame(box);
        box.classList.toggle('dockhint', ev.clientX > window.innerWidth - 48);
      };
      const up = (ev) => {
        hd.removeEventListener('pointermove', mv); hd.removeEventListener('pointerup', up); hd.removeEventListener('pointercancel', up);
        box.classList.remove('dockhint');
        if (moved && ev.clientX > window.innerWidth - 48) ui.propsFloat = null;
        if (moved) { saveUi(); propsFrame(box); renderProps(); }
      };
      hd.addEventListener('pointermove', mv); hd.addEventListener('pointerup', up); hd.addEventListener('pointercancel', up);
    });
  }
  // 手机：同样的属性内容以底部面板显示
  function openPropsSheet(td) {
    const p0 = posOf(td); sel = { a: p0, f: p0 };
    const p = $('#pop'); p.hidden = false; editing = null; popAnchor = td; popRect = td.getBoundingClientRect();
    p.innerHTML = '<div class="props sheetprops"></div>';
    renderProps(p.firstChild);
    placePop();
  }
  function renderProps(target) {
    const sheet = !!target;
    const box = target || $('#props'); if (!box) return;
    if (!sheet) {
      if (isNarrow()) return;
      propsFrame(box);
      if (ui.props === false) {
        box.innerHTML = '<button class="ptab" id="propsOpen" title="展开属性栏">‹ 属性</button>';
        $('#propsOpen').onclick = () => { ui.props = true; saveUi(); propsFrame(box); renderProps(); fitTable(); };
        return;
      }
    }
    const sec = (id, title, body) => `<details data-sec="${id}" ${ui.propSec[id] === false ? '' : 'open'}><summary>${title}</summary><div class="pbody">${body}</div></details>`;
    const head = sheet ? `<div class="phead"><b>属性</b><button class="btn icon small" id="propsClose" title="关闭">×</button></div>`
      : `<span class="presize" title="拖动调整宽度"></span><div class="phead" title="拖动标题栏可移出成浮动窗口；拖回右边缘重新停靠"><b>⠿ 属性</b><span>${ui.propsFloat ? '<button class="btn icon small" id="propsDock" title="停靠到右侧">⇥</button>' : ''}<button class="btn icon small" id="propsClose" title="收起属性栏">›</button></span></div>`;
    const closeIt = () => { if (sheet) { closePop(); return; } ui.props = false; saveUi(); propsFrame(box); renderProps(); };
    const bindHead = () => {
      $('#propsClose').onclick = closeIt;
      if ($('#propsDock')) $('#propsDock').onclick = () => { ui.propsFloat = null; saveUi(); propsFrame(box); renderProps(); };
      if (!sheet) bindPropsFrame(box);
    };
    const f = sel && cellAt(sel.f.rk, sel.f.ym);
    if (!f) {
      box.innerHTML = head + '<div class="pempty">选中表格中的一个格子，<br>在这里查看和修改它的数值、备注和计算公式。</div>';
      bindHead();
      return;
    }
    const ym = f.dataset.ym, k = f.dataset.k || '', m = data.months[ym], r = calc.res[ym];
    const row = E.buildLayout(S_()).find((x) => rowKeyOf(x) === sel.f.rk) || {};
    const calcKey = f.dataset.calc || row.c || '';
    const isCalc = !row.i;
    const isSet = k && typeof m.v[k] === 'number';
    const shown = parseFloat(f.dataset.raw);
    const names = rowNames();
    const nm = names[row.i || row.c] || row.l || '';
    const cells = selCells();
    let html = head + `<div class="ptitle">${esc(nm)}</div>
      <div class="psub">${ymLabel(ym)} · <span class="pill ${m.status === 'forecast' ? 'forecast' : 'actual'}">${m.status === 'forecast' ? '预测' : '实绩'}</span> · ${isCalc ? '<span class="tag calc">计算</span>' : '<span class="tag tin">输入</span>'}${isSet && isCalc ? ' <span class="tag ov">已手动覆盖</span>' : ''}</div>`;
    if (cells.length > 1) {
      const nums = cells.map((td) => parseFloat(td.dataset.raw)).filter((x) => isFinite(x));
      const sum = nums.reduce((a, b) => a + b, 0);
      html += `<div class="pmulti">已选 ${cells.length} 格 · 合计 <b>${plain(sum)}</b> · 平均 ${plain(Math.round(sum / (nums.length || 1)))}</div>`;
    }
    // 数值
    let val = '';
    if (k) {
      const ph = isFinite(shown) ? plain(shown) : '';
      val = `<label>${k.startsWith('ov_') ? '实际余额' : isCalc ? '数值（填写后覆盖公式）' : '金额（円）'}</label>
        <input type="text" inputmode="decimal" class="in big" id="prVal" value="${isSet ? m.v[k] : ''}" placeholder="${isCalc || row.auto ? '自动 ' + ph : '0'}" autocomplete="off">
        <div class="hint">${isCalc || row.auto ? `${isSet ? '当前为手动填写的值。' : `当前计算值 ${yen(isFinite(shown) ? shown : 0)}。`}留空 = 自动计算。` : '可输入算式，如 12000+3480。'}按 Enter 保存。</div>
        ${isSet && (isCalc || row.auto) ? '<button class="btn small" id="prAuto">恢复自动计算</button>' : ''}`;
    } else {
      val = row.mir ? `<div class="pval">${yen(isFinite(shown) ? shown : 0)}</div><div class="hint">这是「${esc(row.via)}」下的项目，金额在那里输入。</div><button class="btn small" id="prJump">跳到来源格并编辑</button>`
        : `<div class="pval">${yen(isFinite(shown) ? shown : 0)}</div><div class="hint">由合计减去各项目自动得出，请修改合计或项目。</div>`;
    }
    html += sec('val', '数值', val);
    // 计算公式 / 来源
    let fx = '', fxe = null;
    if (calcKey && E.DEFAULT_FORMULAS[calcKey]) { fxe = formulaEditor(calcKey); fx = `<div class="fxline">${esc(nm)} ${esc(formulaText(calcKey, names))}</div>` + fxe.html; }
    else if (calcKey.startsWith('c:')) {
      const id = calcKey.slice(2); const its = catItems(id);
      fx = `<div class="fxline">= 归入「${esc(catName(id))}」及其下级的项目之和</div>
        <div class="plist">${its.map(({ m: mm, it }) => `<div>${esc(mm.name)} → ${esc(it.name)}<span class="num">${plain(m.v[`a:${mm.id}:${it.id}`] || 0)}</span></div>`).join('') || '<div class="muted">（还没有项目）</div>'}</div>
        <div class="hint">各卡账单中未分配的余额也会计入它的「其余」分类。</div>
        <button class="btn small" data-prm="cat:${esc(id)}">修改分类 / 归类…</button>`;
    } else if (calcKey.startsWith('m:')) {
      fx = `<div class="fxline">= 这个支付方式下各项目之和</div><button class="btn small" data-prm="method:${esc(row.method)}">管理支付方式…</button>`;
    } else if (calcKey.startsWith('rem:')) {
      fx = `<div class="fxline">= 账单合计 − 各项目，计入「${esc(catName(row.cat))}」</div><button class="btn small" data-prm="method:${esc(row.remOf)}">修改其余归入的分类…</button>`;
    } else if (row.mir) {
      fx = `<div class="fxline">${esc(row.via)} → ${esc(row.l)}，计入「${esc(E.catPath(S_().cats, row.cat).map((x) => x.name).join(' › '))}」</div>
        ${row.lost ? '<div class="hint err">原来的分类已被删除，所以按规则计入这里。请重新选择分类。</div>' : ''}
        <button class="btn small" data-prm="${esc(row.item ? `item:${row.method}:${row.item}` : `method:${row.remOf}`)}">${row.item ? '修改项目 / 归类…' : '修改其余归入的分类…'}</button>`;
    } else {
      const ub = usedBy(row.i);
      fx = `<div class="fxline">输入值${row.auto ? `（留空时自动：${esc(row.hint || '')}）` : ''}</div>`;
      if (row.item) { const it = E.itemOf(S_(), row.method, row.item); fx += `<div class="hint">计入分类：<span class="catbadge">${esc(E.catPath(S_().cats, it ? it.cat : '').map((x) => x.name).join(' › ') || '—')}</span></div><button class="btn small" data-prm="item:${esc(row.method)}:${esc(row.item)}">修改项目 / 归类…</button>`; }
      if (ub.length) fx += `<div class="hint">被这些计算使用：${ub.map((x) => esc(names[x] || x)).join('、')}</div>`;
    }
    html += sec('fx', isCalc && (E.DEFAULT_FORMULAS[calcKey]) ? '计算公式' : '数据来源', fx);
    // 备注
    if (k) html += sec('note', '备注', `<textarea id="prNote" class="in" rows="3" placeholder="例：仙台现地调查4万">${esc(m.notes[k] || '')}</textarea><div class="hint">离开输入框时自动保存。</div>`);
    // 月份
    {
      const pg = monthProgress(m);
      const multiIn = cells.filter((td) => td.dataset.k && !td.dataset.k.startsWith('ov')).length;
      const stk = row.i || '';
      html += sec('month', '实绩 / 预测', `
        ${stk ? `<div class="cstrow">这一格：<span class="seg cst"><button type="button" data-cst="actual" class="${cellSt(m, stk) === 'actual' ? 'on' : ''}">实绩</button><button type="button" data-cst="forecast" class="${cellSt(m, stk) === 'forecast' ? 'on' : ''}">预测</button></span></div>` : '<div class="hint">计算格没有单独的实绩/预测，跟随它用到的输入格。</div>'}
        ${multiIn > 1 ? `<div class="cstrow">选中的 ${multiIn} 个输入格：<button class="btn small" data-cstm="actual">全部设为实绩</button> <button class="btn small" data-cstm="forecast">全部设为预测</button></div>` : ''}
        ${m.plan && stk && typeof m.plan[stk] === 'number' ? `<div class="hint">预测时的计划值：${yen(m.plan[stk])}</div>` : ''}
        <div class="cstmonth">${ymLabel(ym)} 整月：<b>${m.status === 'forecast' ? '预测' : '实绩'}</b>${m.status === 'forecast' && pg.all ? `（已确认 ${pg.done}/${pg.all} 项）` : ''}
          <button class="btn small" id="prStatus">${m.status === 'forecast' ? '整月转为实绩' : '整月改回预测'}</button></div>
        <div class="hint">所有有数值的输入格都设为实绩后，整月会自动转为实绩。</div>`);
    }
    // 行
    const spec = manageSpec(row);
    html += sec('row', '这一行', `<div>${esc(row.l || nm)}</div>${spec ? `<button class="btn small" data-prm="${esc(spec)}">改名 / 移动 / 删除…</button>` : ''}`);
    box.innerHTML = html;

    // 绑定
    bindHead();
    box.querySelectorAll('details[data-sec]').forEach((d) => d.addEventListener('toggle', () => { ui.propSec[d.dataset.sec] = d.open; saveUi(); }));
    const vi = $('#prVal');
    if (vi) {
      const commit = () => {
        const v = parseNum(vi.value);
        if (Number.isNaN(v)) { vi.style.borderColor = 'var(--neg)'; toast('无法识别的数字或算式'); return; }
        if (v === (isSet ? m.v[k] : null)) return;
        writeCells([{ ym, k, v }], v === null ? '已恢复自动' : '已保存');
      };
      vi.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); commit(); } if (e.key === 'Escape') { vi.value = isSet ? m.v[k] : ''; vi.blur(); } });
      vi.addEventListener('change', commit);
    }
    if ($('#prJump')) $('#prJump').onclick = () => jumpToSource(f);
    if ($('#prAuto')) $('#prAuto').onclick = () => writeCells([{ ym, k, v: null }], '已恢复自动');
    const ni = $('#prNote');
    if (ni) ni.addEventListener('change', () => {
      const t = ni.value.trim();
      if (t) m.notes[k] = t; else delete m.notes[k];
      save('备注已保存');
    });
    $('#prStatus').onclick = () => toggleStatus(ym);
    box.querySelectorAll('[data-cst]').forEach((b) => b.onclick = () => { const msg = setCellStatus(ym, [row.i], b.dataset.cst); if (msg) save(msg, { undoable: true }); });
    box.querySelectorAll('[data-cstm]').forEach((b) => b.onclick = () => {
      const by = {};
      cells.forEach((td) => { if (td.dataset.k && !td.dataset.k.startsWith('ov')) (by[td.dataset.ym] = by[td.dataset.ym] || []).push(td.dataset.k); });
      const msgs = Object.keys(by).map((y) => setCellStatus(y, by[y], b.dataset.cstm)).filter(Boolean);
      if (msgs.length) save(msgs.find((x) => x.includes('整月')) || msgs[0], { undoable: true });
    });
    box.querySelectorAll('[data-prm]').forEach((b) => b.onclick = (e) => { e.stopPropagation(); openManage(b, b.dataset.prm); });
    if (fxe) fxe.bind();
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
      $('#mCancel').onclick = closePop;
      $('#mDefault').onclick = () => { setLabel(key, ''); save('已恢复默认名称', { undoable: true }); };
      return;
    }
    if (type === 'cat') {
      const c = S.cats.find((x) => x.id === rest[0]); if (!c) return;
      const nd = E.catNode(S.cats, c.id), kids = nd.children.length;
      const its = catItems(c.id), defs = catDefs(c.id);
      const path = E.catPath(S.cats, c.id).slice(0, -1).map((x) => x.name).join(' › ');
      const listTxt = [...its.map(({ m, it }) => `${m.name} → ${it.name}`), ...defs.map((m) => `${m.name} 的其余`)];
      const only = S.cats.length <= catIdsUnder(c.id).length;
      showPop(anchor, `<h4>分类：${esc(c.name)}</h4>
        <div class="sub">${path ? esc(path) + ' › ' + esc(c.name) : '顶级分类'}${kids ? ` · ${kids} 个下级` : ''}</div>
        <label>名称</label><input type="text" id="mName" value="${esc(c.name)}" autocomplete="off">
        <label>放在</label>${parentSelect('mParent', c.parent || '', c.id)}
        <div class="incl"><b>计入这个分类的项目</b>${listTxt.length ? `<div>${esc(listTxt.slice(0, 12).join('、'))}${listTxt.length > 12 ? ` 等 ${listTxt.length} 个` : ''}</div>` : '<div class="muted">（还没有。在支付方式下的项目 ✎ 里选这个分类）</div>'}</div>
        <div class="row"><button class="btn small" id="mAddChild">＋ 下级分类</button>
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">保存</button></div>
        ${only ? '' : `<details class="delbox"><summary>删除这个分类${kids ? '（连同下级）' : ''}…</summary>
          ${listTxt.length ? `<label>里面的 ${listTxt.length} 个项目改为计入</label>${catSelect('mTo', catFallback(c.id), { exclude: catIdsUnder(c.id) })}` : ''}
          <div class="row"><span class="small muted" style="flex:1">金额不会丢失，只是换到别的分类汇总。可撤销。</span><button class="btn small danger" id="mDel">删除</button></div></details>`}`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        const np = $('#mParent').value || null;
        if (np !== (c.parent || null)) { c.parent = np; S.cats = [...S.cats.filter((x) => x.id !== c.id), c]; }   // 放到新上级的最后
        c.name = name;
        save('分类已更新', { undoable: true });
      };
      $('#mAddChild').onclick = () => openManage(anchor, 'newcat::' + c.id);
      if ($('#mDel')) $('#mDel').onclick = () => {
        const to = $('#mTo') ? $('#mTo').value : catFallback(c.id);
        const name = c.name;
        deleteCat(c.id, to);
        save(`已删除分类「${name}」${listTxt.length ? `，项目改为计入「${catName(to)}」` : ''}`, { undoable: true });
      };
    } else if (type === 'newcat') {
      // newcat 或 newcat::<parent>
      const forTop = spec === 'newcat', parent = rest[1] || '';
      showPop(anchor, `<h4>${forTop ? '新建顶级分类' : '新建分类'}</h4>
        <label>名称</label><input type="text" id="mName" placeholder="例：健身美容" autocomplete="off">
        <label>放在</label>${parentSelect('mParent', forTop ? '' : parent)}
        <div class="row"><span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">创建</button></div>
        <div class="hint">分类只用于汇总。建好后，在支付方式下的项目 ✎ 里选择它。</div>`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        addCat(name, $('#mParent').value || null);
        save(`已创建分类「${name}」`, { undoable: true });
      };
    } else if (type === 'item' || type === 'newitem') {
      const isNew = type === 'newitem';
      const mid = rest[0], m = methOf(mid);
      const it = isNew ? { id: '', name: '', cat: m.def } : itemOf(mid, rest[1]); if (!it) return;
      const key = `a:${mid}:${it.id}`;
      const used = isNew ? 0 : monthsUsing((k) => k === key);
      showPop(anchor, `<h4>${isNew ? '新建项目' : '项目'}<span class="muted" style="font-weight:400"> · ${esc(m.name)}</span></h4>
        ${isNew ? '' : `<div class="sub">${used ? `${used} 个月份有金额` : '尚无金额'}</div>`}
        <label>项目名称（只显示在「${esc(m.name)}」下）</label><input type="text" id="mName" value="${esc(it.name)}" placeholder="例：fit365" autocomplete="off">
        <label>计入的分类（支出汇总里只显示分类）</label>${catSelect('mCat', it.cat, { allowNew: true })}${newCatFields('nc')}
        <div class="row">${isNew ? '' : '<button class="btn small danger" id="mDel">删除</button>'}
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">${isNew ? '添加' : '保存'}</button></div>
        <div class="hint">改名称或分类不会改变任何金额。</div>`);
      const getCat = bindNewCat('mCat', 'nc', () => (S.cats.find((x) => x.id === it.cat) ? it.cat : ''));
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) { $('#mName').focus(); return; }
        const to = getCat(); if (!to) return;
        if (isNew) { addItem(mid, name, to); save(`已添加「${m.name} → ${name}」，计入「${catPathName(to)}」`, { undoable: true }); return; }
        if (name === it.name && to === it.cat) { closePop(); return; }
        it.name = name; it.cat = to;
        save(`「${name}」计入「${catPathName(to)}」`, { undoable: true });
      };
      if ($('#mDel')) $('#mDel').onclick = () => {
        if (used && !confirm(`删除「${m.name} → ${it.name}」？\n${used} 个月份的金额会${m.kind === 'total' ? `归入「${m.name}」的其余（${catName(m.def)}）` : '被删除'}。`)) return;
        deleteItem(mid, it.id);
        save('已删除项目', { undoable: true });
      };
    } else if (type === 'method' || type === 'newmethod') {
      const isNew = type === 'newmethod';
      const m = isNew ? { id: newId(), name: '', kind: 'total', def: S.methods[0] ? S.methods[0].def : (S.cats[0] || {}).id, items: [] } : methOf(rest[0]);
      const used = isNew ? 0 : monthsUsing((k) => k === 't:' + m.id || k.startsWith(`a:${m.id}:`));
      showPop(anchor, `<h4>${isNew ? '新建支付方式' : esc(m.name)}</h4>
        <label>名称</label><input type="text" id="mName" value="${esc(m.name)}" placeholder="例：楽天カード" autocomplete="off">
        <label>类型</label><select id="mKind" class="in"><option value="total" ${m.kind === 'total' ? 'selected' : ''}>输入账单总额（其余自动计入下面的分类）</option><option value="items" ${m.kind === 'items' ? 'selected' : ''}>合计 = 各项目之和</option></select>
        <label>其余计入</label>${catSelect('mDef', m.def)}
        <div class="row">${isNew ? '' : `<button class="btn small danger" id="mDel" ${used ? 'disabled title="有金额的支付方式不能删除"' : ''}>删除</button>`}
          <span style="flex:1"></span><button class="btn small" id="mCancel">取消</button><button class="btn small primary" id="mOk">${isNew ? '创建' : '保存'}</button></div>
        ${used ? `<div class="hint">${used} 个月份有金额，不能删除（可以改名）。</div>` : ''}`);
      $('#mCancel').onclick = closePop;
      $('#mOk').onclick = () => {
        const name = $('#mName').value.trim(); if (!name) return;
        Object.assign(m, { name, kind: $('#mKind').value, def: $('#mDef').value });
        if (isNew) S.methods.push(m);
        save(isNew ? `已创建支付方式「${name}」` : '支付方式已更新', { undoable: true });
      };
      if ($('#mDel')) $('#mDel').onclick = () => { if (!confirm(`删除支付方式「${m.name}」？`)) return; S.methods = S.methods.filter((x) => x.id !== m.id); save('已删除支付方式', { undoable: true }); };
    }
  }

  // ---------------------------------------------------------------- popover editor
  let editing = null;   // { ym, k }
  function closePop() { const p = $('#pop'); p.hidden = true; p.innerHTML = ''; editing = null; popAnchor = null; popRect = null; }
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closePop(); });
  document.addEventListener('mousedown', (e) => { const p = $('#pop'); if (!p.hidden && !p.contains(e.target) && !e.target.closest('td.v,button.mng,button[data-new],button[data-newitem]')) closePop(); });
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
    placePop();
  }
  function flash(ym, k) { const td = cellOf(ym, k); if (td) { td.classList.add('flash'); setTimeout(() => td.classList.remove('flash'), 900); } }

  function openEditor(td) {
    const ym = td.dataset.ym, k = td.dataset.k, calcKey = td.dataset.calc;
    const m = data.months[ym];
    const isOv = k.startsWith('ov_') || k.startsWith('ov:');
    const isBal = k.startsWith('ov_');
    const row = E.buildLayout(data.settings).find((r) => r.i === k || r.ov === k) || {};
    const label = row.l || E.INPUTS[k] || k;
    const cur = typeof m.v[k] === 'number' ? m.v[k] : '';
    const later = monthsList().filter((x) => x > ym && isFc(x));
    const prevM = data.months[E.ymAdd(ym, -1)];
    const prevV = prevM && typeof prevM.v[k] === 'number' ? prevM.v[k] : null;
    const p = $('#pop');
    const isSet = typeof m.v[k] === 'number';
    const autoInfo = isBal ? `${isSet ? '已手动填写' : `计算值：${yen(calc.res[ym][calcKey])}`}。填写实际余额后，以后各月从该值继续计算；留空 = 按公式计算。`
      : isOv ? `${isSet ? '已手动填写，覆盖了公式' : `当前计算值：${yen(calc.res[ym][calcKey])}`}。填写后用这个数代替公式（依赖它的合计也跟着变）；留空 = 恢复自动计算。`
      : row.auto ? `留空 = 自动（${row.hint}），当前 ${yen(calc.res[ym][row.auto])}` : '';
    // 计算行：显示公式（在右侧属性栏修改）
    let fxInfo = '';
    if (calcKey && E.DEFAULT_FORMULAS[calcKey]) fxInfo = `<div class="fxline">${esc(formulaText(calcKey))} <button class="link" id="pFx">修改公式</button></div>`;
    else if (calcKey && calcKey.startsWith('c:')) fxInfo = `<div class="fxline">= 归入这个分类的项目之和 <button class="link" id="pFx">查看</button></div>`;
    else if (isNarrow()) fxInfo = `<div class="fxline"><button class="link" id="pFx">数据来源 · 属性…</button></div>`;
    // 分配行：显示所属分类
    let catInfo = '';
    if (k.startsWith('a:')) {
      const [, mid, cid] = k.split(':');
      const it = E.itemOf(data.settings, mid, cid);
      const path = E.catPath(data.settings.cats, it ? it.cat : cid).map((x) => x.name).join(' › ') || cid;
      const mm = data.settings.methods.find((x) => x.id === mid);
      catInfo = `<div class="sub">${esc(mm ? mm.name : mid)} → <span class="catbadge">${esc(path)}</span></div>`;
    }
    p.innerHTML = `
      <h4>${esc(label.replace(/^→ /, ''))}</h4>
      <div class="sub">${ymLabel(ym)} · <span class="pill ${m.status === 'forecast' ? 'forecast' : 'actual'}">${m.status === 'forecast' ? '预测' : '实绩'}</span>
        ${m.plan && typeof m.plan[k] === 'number' ? ` · 计划 ${yen(m.plan[k])}` : ''}</div>
      ${catInfo}${fxInfo}
      ${!isOv ? `<div class="cstrow">这一格：<span class="seg cst"><button type="button" data-st="actual" class="${cellSt(m, k) === 'actual' ? 'on' : ''}">实绩</button><button type="button" data-st="forecast" class="${cellSt(m, k) === 'forecast' ? 'on' : ''}">预测</button></span></div>` : ''}
      <label>${isBal ? '实际余额' : isOv ? '金额（覆盖计算值）' : '金额（円）'}${prevV !== null ? ` <button class="link" id="pPrev" title="使用上个月的数值">上月 ${plain(prevV)} ↵</button>` : ''}</label>
      <input type="text" inputmode="decimal" class="big" id="pVal" value="${cur === '' ? '' : cur}" placeholder="${row.auto || isOv ? '自动' : '0'}" autocomplete="off">
      <div class="hint">可输入算式，如 <code>12000+3480</code>。${autoInfo}</div>
      <label>备注</label>
      <input type="text" id="pNote" value="${esc(m.notes[k] || '')}" placeholder="例：仙台现地调查4万">
      <div class="row">
        ${!isBal && later.length ? `<button class="btn small" id="pFill" title="把此数值写入之后所有预测月">向后填充到预测月（${later.length}）</button>` : ''}
        <span style="flex:1"></span>
        <button class="btn small" id="pCancel">取消</button>
        <button class="btn small primary" id="pSave">保存</button>
      </div>
      <div class="hint keys"><kbd>Enter</kbd> 保存↓ <kbd>Shift+Enter</kbd> ↑ <kbd>Tab</kbd> 下月 <kbd>Shift+Tab</kbd> 上月 <kbd>Esc</kbd> 关闭</div>`;
    p.hidden = false;
    editing = { ym, k };
    if (!isNarrow() && td.isConnected) {   // 先把格子滚到画面内，框再贴着它出现
      ensureVisible(td);
      const r = td.getBoundingClientRect();
      if (r.bottom > window.innerHeight - 8) window.scrollBy(0, r.bottom - window.innerHeight + 8);
      else if (r.top < 8) window.scrollBy(0, r.top - 8);
    }
    positionPop();
    if ($('#pFx')) $('#pFx').onclick = (e) => { e.preventDefault(); if (isNarrow()) { ui.propSec.fx = true; openPropsSheet(td); return; } const p0 = posOf(td); sel = { a: p0, f: p0 }; openPropsSection('fx'); };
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
    let chosenSt = cellSt(m, k);
    p.querySelectorAll('.cst [data-st]').forEach((b) => b.onclick = () => {
      chosenSt = b.dataset.st; p.querySelectorAll('.cst [data-st]').forEach((x) => x.classList.toggle('on', x === b));
    });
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
      let stMsg = '';
      if (!isOv && chosenSt !== cellSt(m, k)) stMsg = setCellStatus(ym, [k], chosenSt, { [k]: old }) || ' ';
      const changed = fill || old !== m.v[k] || oldNote !== note || stMsg;
      if (changed) save(fill ? `已填充到之后 ${later.length} 个预测月` : (stMsg.trim() || null)); else closePop();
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
    if (!sel) { if (info) info.textContent = ''; renderProps(); return; }
    const cells = selCells();
    cells.forEach((td) => td.classList.add('insel'));
    const f = cellAt(sel.f.rk, sel.f.ym); if (f) f.classList.add('sel');
    // 填充柄：选区右下角的小方块
    document.querySelectorAll('.sheet .fillh').forEach((h) => h.remove());
    const g0 = selRange();
    if (g0 && !isNarrow()) {
      const br = cellAt(g0.rows[g0.rows.length - 1], g0.cols[g0.cols.length - 1]);
      if (br) br.insertAdjacentHTML('beforeend', '<span class="fillh" title="拖动填充：复制数值、备注和实绩/预测（像 Excel 一样）"></span>');
    }
    if (info) {
      const nums = cells.map((td) => parseFloat(td.dataset.raw)).filter((x) => isFinite(x));
      info.innerHTML = cells.length > 1 ? `已选 ${cells.length} 格 · 合计 <b class="num">${plain(nums.reduce((a, b) => a + b, 0))}</b>` : '';
    }
    renderProps();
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
    if (!editableKey(td)) {
      if (td.dataset.src && td.dataset.src.startsWith('a:')) { jumpToSource(td); return; }
      toast('「未分配」= 合计 − 各项目，请修改合计或项目'); return;
    }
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
  // ================================================================ Excel 式填充柄
  // 拖动选区右下角的小方块，把选区的内容按顺序重复填到拖过的格子。
  // 模式：all = 数值+格式（备注、实绩/预测）；value = 仅数值；fmt = 仅格式；series = 等差序列
  let fillDrag = null, fillLast = null;
  const FILL_MODES = [['all', '数值和格式'], ['value', '仅数值'], ['fmt', '仅格式'], ['series', '等差序列']];
  function fillTargets(fd, td) {
    const p = posOf(td), r = fd.rows.indexOf(p.rk), c = fd.cols.indexOf(p.ym);
    if (r < 0 || c < 0) return fd.tgt;
    const dr = r > fd.r2 ? r - fd.r2 : r < fd.r1 ? r - fd.r1 : 0;
    const dc = c > fd.c2 ? c - fd.c2 : c < fd.c1 ? c - fd.c1 : 0;
    if (!dr && !dc) return null;
    if (Math.abs(dr) >= Math.abs(dc)) return { v: true, a: dr > 0 ? fd.r2 + 1 : r, b: dr > 0 ? r : fd.r1 - 1 };
    return { v: false, a: dc > 0 ? fd.c2 + 1 : c, b: dc > 0 ? c : fd.c1 - 1 };
  }
  function paintFill(fd) {
    document.querySelectorAll('.sheet td.fillprev').forEach((t) => t.classList.remove('fillprev'));
    if (!fd.tgt) return;
    fillCellsOf(fd).forEach(({ td }) => td && td.classList.add('fillprev'));
  }
  // 目标格子列表，附带对应的来源格（按图案循环）和它在序列中的位置
  function fillCellsOf(fd) {
    const out = [], t = fd.tgt;
    if (t.v) {
      const n = fd.r2 - fd.r1 + 1;
      for (let c = fd.c1; c <= fd.c2; c++) for (let r = t.a; r <= t.b; r++) {
        const si = (((r - fd.r1) % n) + n) % n;
        out.push({ td: cellAt(fd.rows[r], fd.cols[c]), src: cellAt(fd.rows[fd.r1 + si], fd.cols[c]), line: fd.rows.slice(fd.r1, fd.r2 + 1).map((rk) => cellAt(rk, fd.cols[c])), pos: r - fd.r1 });
      }
    } else {
      const n = fd.c2 - fd.c1 + 1;
      for (let r = fd.r1; r <= fd.r2; r++) for (let c = t.a; c <= t.b; c++) {
        const si = (((c - fd.c1) % n) + n) % n;
        out.push({ td: cellAt(fd.rows[r], fd.cols[c]), src: cellAt(fd.rows[r], fd.cols[fd.c1 + si]), line: fd.cols.slice(fd.c1, fd.c2 + 1).map((ym) => cellAt(fd.rows[r], ym)), pos: c - fd.c1 });
      }
    }
    return out;
  }
  const cellVal = (td) => { if (!td || !td.dataset.k) return null; const m = data.months[td.dataset.ym]; return m && typeof m.v[td.dataset.k] === 'number' ? m.v[td.dataset.k] : null; };
  function applyFill(plan, mode) {
    let nv = 0, nf = 0; const msgs = [];
    const stBy = {};   // ym → { st → [keys] }
    plan.forEach((x) => {
      if (!x.ym || !x.k) return;
      const m = data.months[x.ym]; if (!m) return;
      if (mode !== 'fmt') {
        let v = x.val;
        if (mode === 'series') {
          const pts = x.line.map((v2, i) => [i, v2]).filter((q) => q[1] !== null);
          if (pts.length >= 2) {   // 最小二乘直线，像 Excel 的等差填充
            const n = pts.length, sx = pts.reduce((a, q) => a + q[0], 0), sy = pts.reduce((a, q) => a + q[1], 0);
            const sxx = pts.reduce((a, q) => a + q[0] * q[0], 0), sxy = pts.reduce((a, q) => a + q[0] * q[1], 0);
            const k = (n * sxy - sx * sy) / (n * sxx - sx * sx || 1), b0 = (sy - k * sx) / n;
            v = Math.round((b0 + k * x.pos) * 100) / 100;
          }
        }
        const old = typeof m.v[x.k] === 'number' ? m.v[x.k] : null;
        if (v === null) { if (x.k in m.v) { delete m.v[x.k]; nv++; } } else if (old !== v) { m.v[x.k] = v; nv++; }
        x.old = old;
      }
      if (mode === 'all' || mode === 'fmt') {
        const note = x.note || '';
        if ((m.notes[x.k] || '') !== note) { if (note) m.notes[x.k] = note; else delete m.notes[x.k]; nf++; }
        if (x.st && !x.k.startsWith('ov')) {
          if (cellSt(m, x.k) !== x.st) nf++;
          ((stBy[x.ym] = stBy[x.ym] || {})[x.st] = stBy[x.ym][x.st] || []).push(x);
        }
      }
    });
    Object.entries(stBy).forEach(([ym, by]) => Object.entries(by).forEach(([st, xs]) => {
      const olds = {}; xs.forEach((x) => { if (x.old !== undefined && x.old !== null) olds[x.k] = x.old; });
      const msg = setCellStatus(ym, xs.map((x) => x.k), st, olds);
      if (msg && msg.includes('整月')) msgs.push(msg);
    }));
    return { nv, nf, msgs };
  }
  function runFill(mode, first) {
    const f = fillLast; if (!f) return;
    if (!first) data = normalize(JSON.parse(f.before));
    const r = applyFill(f.plan, mode);
    f.mode = mode;
    const name = FILL_MODES.find((q) => q[0] === mode)[1];
    const msg = r.msgs.length ? r.msgs[r.msgs.length - 1] : (r.nv || r.nf ? `已填充 ${f.plan.length} 格（${name}）` : '内容相同，没有变化');
    // 选区扩展到 来源 + 填充 的范围
    const fd = f.fd, t = fd.tgt;
    const rA = t.v ? Math.min(fd.r1, t.a) : fd.r1, rB = t.v ? Math.max(fd.r2, t.b) : fd.r2;
    const cA = t.v ? fd.c1 : Math.min(fd.c1, t.a), cB = t.v ? fd.c2 : Math.max(fd.c2, t.b);
    sel = { a: { rk: fd.rows[rA], ym: fd.cols[cA] }, f: { rk: fd.rows[rB], ym: fd.cols[cB] } };
    save(msg, first ? { undoable: true } : { noHistory: true });
    showFillOpts();
  }
  function showFillOpts() {
    document.querySelectorAll('.fillopts').forEach((x) => x.remove());
    const f = fillLast; if (!f || view.tab !== 'table') return;
    const g = selRange(); if (!g) return;
    const br = cellAt(g.rows[g.rows.length - 1], g.cols[g.cols.length - 1]); if (!br) return;
    const box = document.createElement('div');
    box.className = 'fillopts';
    box.innerHTML = `<span class="fo-ic" title="填充选项">⊞</span>${FILL_MODES.map(([k, n]) => `<button data-fm="${k}" class="${k === f.mode ? 'on' : ''}">${n}</button>`).join('')}`;
    document.body.appendChild(box);
    const rc = br.getBoundingClientRect();
    box.style.left = Math.min(innerWidth - box.offsetWidth - 8, rc.right + 2) + 'px';
    box.style.top = Math.min(innerHeight - box.offsetHeight - 8, rc.bottom + 2) + 'px';
    // 重绘后表格会恢复滚动位置（也触发 scroll），稍后再开始监听用户滚动
    setTimeout(() => { const w = $('.tbl-wrap'); if (w && box.isConnected) w.addEventListener('scroll', () => box.remove(), { once: true }); }, 250);
    box.querySelectorAll('[data-fm]').forEach((b) => b.onmousedown = (e) => { e.preventDefault(); e.stopPropagation(); runFill(b.dataset.fm, false); });
  }
  const hideFillOpts = () => { fillLast = null; document.querySelectorAll('.fillopts').forEach((x) => x.remove()); };
  document.addEventListener('mousedown', (e) => {
    if (e.target.closest('.fillopts')) return;
    const h = e.target.closest('.sheet .fillh');
    if (!h) { if (fillLast) hideFillOpts(); return; }
    e.preventDefault(); e.stopPropagation();
    if (inlineEd) commitInline();
    const g = selRange(); if (!g) return;
    const rows = gridRows().map((tr) => tr.dataset.rk), cols = gridCols();
    fillDrag = { rows, cols, r1: rows.indexOf(g.rows[0]), r2: rows.indexOf(g.rows[g.rows.length - 1]), c1: cols.indexOf(g.cols[0]), c2: cols.indexOf(g.cols[g.cols.length - 1]), tgt: null, x: e.clientX, y: e.clientY };
    document.body.classList.add('filling');
  }, true);
  document.addEventListener('mousemove', (e) => {
    if (!fillDrag) return;
    fillDrag.x = e.clientX; fillDrag.y = e.clientY;
    const el = document.elementFromPoint(e.clientX, e.clientY);
    const td = el && el.closest('.sheet td.v');
    if (td) { fillDrag.tgt = fillTargets(fillDrag, td); paintFill(fillDrag); }
  });
  // 拖到表格边缘时自动滚动
  setInterval(() => {
    if (!fillDrag) return;
    const w = $('.tbl-wrap'); if (!w) return;
    const r = w.getBoundingClientRect(), sp = 24;
    let dx = 0, dy = 0;
    if (fillDrag.x > r.right - 30) dx = sp; else if (fillDrag.x < r.left + 200) dx = fillDrag.x < r.left + 170 ? -sp : 0;
    if (fillDrag.y > r.bottom - 30) dy = sp; else if (fillDrag.y < r.top + 50) dy = -sp;
    if (dx || dy) {
      w.scrollBy(dx, dy);
      const el = document.elementFromPoint(fillDrag.x, fillDrag.y), td = el && el.closest('.sheet td.v');
      if (td) { fillDrag.tgt = fillTargets(fillDrag, td); paintFill(fillDrag); }
    }
  }, 60);
  document.addEventListener('mouseup', (e) => {
    if (!fillDrag) return;
    const fd = fillDrag; fillDrag = null;
    document.body.classList.remove('filling');
    document.querySelectorAll('.sheet td.fillprev').forEach((t) => t.classList.remove('fillprev'));
    if (!fd.tgt) return;
    const cells = fillCellsOf(fd);
    // 记录来源内容（重绘前读取）
    const plan = cells.filter((x) => x.td && x.td.dataset.k).map((x) => {
      const sm = x.src && data.months[x.src.dataset.ym], sk = x.src && x.src.dataset.k;
      return { ym: x.td.dataset.ym, k: x.td.dataset.k, val: cellVal(x.src), line: x.line.map(cellVal), pos: x.pos,
        note: sm && sk ? (sm.notes[sk] || '') : '', st: sm && sk ? cellSt(sm, sk) : null };
    });
    if (!plan.length) { toast('拖过的格子都不能直接填写（自动集计或镜像行）'); return; }
    // 跨月份横向填充时，默认不改变目标月的实绩/预测（避免把未来月份标成实绩）
    const mode = e.ctrlKey || e.metaKey ? 'series' : (fd.tgt.v ? 'all' : 'value');
    fillLast = { fd, plan, before: JSON.stringify(data), mode };
    runFill(mode, true);
  });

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
    if (!n) toast(bad ? '粘贴内容不是数字' : '没有可写入的格子');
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
    const rowKey = rowKeyOf;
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
        html += `<div class="msec"><div class="mh" data-tg="${esc(key)}">${triHtml(secCollapsed)}${esc(row.hl)}</div>`;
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
      if (row.mir) { val = row.mir.startsWith('rem:') ? (r[row.mir] || 0) : (typeof m.v[row.mir] === 'number' ? m.v[row.mir] : 0); if (row.mir.startsWith('a:')) k = row.mir; }
      else if (row.i) { k = row.i; val = typeof m.v[k] === 'number' ? m.v[k] : row.auto ? r[row.auto] : 0; }
      else { val = r[row.c]; if (row.ov) k = row.ov; }
      if (ui.hideEmpty && !val && !isParent && !row.ov && !/bal|total/.test(row.cls || '')) return;
      const label = esc((row.l || '').replace(/^→ /, '→ ')) + (row.mir ? ` <small class="via">${esc(row.via)}</small>` : '');
      const isCalc = !row.i, isOvd = isCalc && !row.mir && k && typeof m.v[k] === 'number';
      const cls = ['mrow', lv ? 'l' + Math.min(lv, 5) : '', k ? 'v' : '', isCalc ? 'calc' : '', isOvd ? 'ov' : '', !val ? 'zero' : '', /strong|total|sum/.test(row.cls || '') ? 'strong' : '', isParent ? 'tgr' : '', collapsed ? 'closed' : ''].join(' ');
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
    // 合计行既可折叠又可编辑：点名称 = 折叠/展开，点数字 = 编辑
    root.querySelectorAll('[data-tg]').forEach((el) => el.addEventListener('click', (e) => {
      if (el.dataset.mk && e.target.closest('.mv')) return;
      const k = el.dataset.tg; if (ui.collapsed[k]) delete ui.collapsed[k]; else ui.collapsed[k] = true; saveUi(); render();
    }));
    root.querySelectorAll('[data-mk]').forEach((el) => el.addEventListener('click', (e) => {
      if (el.dataset.tg && !e.target.closest('.mv')) return;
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
    const st = { ym: defYm, mid: (S.methods.find((x) => x.id === ui.qaMethod) || S.methods[0]).id, cid: ui.qaCat || '', addTotal: false };
    const md = $('#modal');
    // 项目列表随支付方式变化；最后一项 = 新建项目
    const itemOpts = (m) => `${m.items.map((it) => `<option value="${it.id}">${esc(it.name)}（${esc(catPathName(it.cat))}）</option>`).join('')}<option value="__new">＋ 新项目…</option>`;
    md.innerHTML = `<div class="box" role="dialog" aria-label="记一笔">
      <h3>＋ 记一笔支出</h3>
      <div class="two-col">
        <div><label>月份</label><select id="qYm">${months.map((x) => `<option value="${x}" ${x === st.ym ? 'selected' : ''}>${ymLabel(x)}${isFc(x) ? '（预测）' : ''}</option>`).join('')}</select></div>
        <div></div>
      </div>
      <label>支付方式</label>
      <div class="chips" id="qM">${S.methods.map((m) => `<button type="button" class="chip" data-id="${m.id}">${esc(m.name)}</button>`).join('')}</div>
      <label>项目</label><select id="qCat"></select>
      <div id="qNew" class="two-col" hidden><div><input type="text" id="qNewName" placeholder="新项目名称，例：fit365" autocomplete="off"></div>
        <div><select id="qNewCat">${catOptions('')}</select></div></div>
      <label>金额（円，可输入算式）</label>
      <input type="text" inputmode="decimal" class="big" id="qAmt" placeholder="0" autocomplete="off">
      <label>备注（可选）</label>
      <input type="text" id="qNote" placeholder="例：美容院" autocomplete="off">
      <label class="chk" id="qTotWrap" style="margin-top:10px"><input type="checkbox" id="qTot"> <span id="qTotLbl"></span></label>
      <div class="preview" id="qPrev"></div>
      <div class="row"><button class="btn" id="qCancel">取消</button><button class="btn primary" id="qOk">记录 <kbd style="background:transparent;color:#fff;border-color:rgba(255,255,255,.4)">Enter</kbd></button></div>
    </div>`;
    md.hidden = false;
    const amt = $('#qAmt');
    const fillItems = () => {
      const m = methOf(st.mid);
      $('#qCat').innerHTML = itemOpts(m);
      if (!m.items.some((x) => x.id === st.cid)) st.cid = m.items.length ? m.items[0].id : '__new';
      $('#qCat').value = st.cid;
      $('#qNewCat').value = m.def;
    };
    fillItems();
    const upd = () => {
      const m = S.methods.find((x) => x.id === st.mid);
      const isNewIt = st.cid === '__new';
      $('#qNew').hidden = !isNewIt;
      md.querySelectorAll('.chip').forEach((c) => c.classList.toggle('on', c.dataset.id === st.mid));
      const mo = data.months[st.ym], r = calc.res[st.ym];
      const v = parseNum(amt.value);
      const hasT = m.kind === 'total' && typeof mo.v['t:' + m.id] === 'number';
      $('#qTotWrap').style.display = hasT ? '' : 'none';
      $('#qTotLbl').textContent = `同时把账单总额加上这笔（当前 ${plain(mo.v['t:' + m.id] || 0)}）`;
      const ak = `a:${m.id}:${st.cid}`;
      const cur = isNewIt ? 0 : mo.v[ak] || 0;
      const it = itemOf(m.id, st.cid);
      const cn = isNewIt ? `${$('#qNewName').value.trim() || '新项目'}（${catPathName($('#qNewCat').value)}）` : `${it.name}（${catPathName(it.cat)}）`;
      let txt = `<b>${esc(m.name)} → ${esc(cn)}</b>：${plain(cur)} → <b>${v && !Number.isNaN(v) ? plain(cur + v) : '…'}</b>`;
      if (m.kind === 'total') {
        txt += hasT ? (st.addTotal ? `<br>账单总额 ${plain(mo.v['t:' + m.id])} → <b>${v ? plain(mo.v['t:' + m.id] + v) : '…'}</b>（支出增加）`
          : `<br>账单总额不变，其余（${esc(catName(m.def))}）减少这笔（只是重新分类，总支出不变）`)
          : '<br>账单总额 = 各项目合计（支出增加）';
      } else txt += '<br>支出增加';
      txt += `<br><span class="small">当前月支出合计 ${plain(r.spend)}</span>`;
      $('#qPrev').innerHTML = txt;
      amt.style.borderColor = Number.isNaN(v) ? 'var(--neg)' : '';
    };
    const close = () => { md.hidden = true; md.innerHTML = ''; };
    md.querySelectorAll('.chip').forEach((c) => c.addEventListener('click', () => { st.mid = c.dataset.id; fillItems(); upd(); amt.focus(); }));
    $('#qYm').onchange = (e) => { st.ym = e.target.value; upd(); };
    $('#qCat').onchange = (e) => { st.cid = e.target.value; upd(); if (st.cid === '__new') $('#qNewName').focus(); };
    $('#qNewName').addEventListener('input', upd); $('#qNewCat').onchange = upd;
    $('#qTot').onchange = (e) => { st.addTotal = e.target.checked; upd(); };
    amt.addEventListener('input', upd);
    $('#qCancel').onclick = close;
    md.onmousedown = (e) => { if (e.target === md) close(); };
    const submit = () => {
      const v = parseNum(amt.value);
      if (v === null || Number.isNaN(v) || !v) { amt.style.borderColor = 'var(--neg)'; amt.focus(); return; }
      const m = S.methods.find((x) => x.id === st.mid);
      if (st.cid === '__new') {
        const nm = $('#qNewName').value.trim();
        if (!nm) { $('#qNewName').focus(); return; }
        st.cid = addItem(m.id, nm, $('#qNewCat').value);
      }
      const mo = ensureMonth(st.ym);
      const ak = `a:${m.id}:${st.cid}`;
      mo.v[ak] = Math.round(((mo.v[ak] || 0) + v) * 100) / 100;
      if (st.addTotal && typeof mo.v['t:' + m.id] === 'number') mo.v['t:' + m.id] += v;
      const note = $('#qNote').value.trim();
      if (note) mo.notes[ak] = [mo.notes[ak], `${note} ${plain(v)}`].filter(Boolean).join('；');
      ui.qaMethod = m.id; ui.qaCat = st.cid; saveUi();
      close();
      save(`已记录：${ymLabel(st.ym)} ${m.name} → ${itemOf(m.id, st.cid).name} ${plain(v)}`, { undoable: true });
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
        <div class="card" id="goalSet" style="grid-column:1/-1"></div>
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
    renderGoalSet();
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
  // 比上一年增加了多少（按年份找上一年，不要求顺序）
  function goalIncText(g, ri, ci) {
    const r = g.rows[ri], t = r && r.v[ci]; if (t === null || t === undefined) return '';
    const p = g.rows.find((x) => x.y === r.y - 1); if (!p || p.v[ci] === null) return '<span class="muted">—</span>';
    const d = Math.round((t - p.v[ci]) * 100) / 100;
    return `<span class="${d > 0 ? 'up' : d < 0 ? 'down' : 'muted'}">${d > 0 ? '+' : d < 0 ? '−' : '±'}${plain(Math.abs(d))}</span>`;
  }
  // 长期目标：可直接编辑的表格（也可从 Excel 粘贴）
  let goalDraft = null;   // 编辑中的副本；null = 与已保存的一致
  function renderGoalSet() {
    const card = $('#goalSet'); if (!card) return;
    const saved = data.settings.goals;
    const g = goalDraft || saved;
    const dirty = !!goalDraft;
    const pasteBox = (open) => `<details class="gpaste" ${open ? 'open' : ''}><summary>${g ? '从 Excel 重新粘贴（替换整张表）' : '从 Excel 粘贴目标表'}</summary>
      <p class="small muted">在 Excel 里选中整张表（第一行是列名，第一列是年份），复制后粘贴到下面。</p>
      <textarea id="gIn" class="in" rows="6" placeholder="年度\t貯金\t元金\tJPY\n2026\t50\t150\t150\n2027\t100\t400\t415"></textarea>
      <div class="row" style="margin-top:8px"><button class="btn primary" id="gParse">读取表格</button></div></details>`;
    if (!g) {
      card.innerHTML = `<h2>长期目标</h2><p class="muted small">按年份设定目标金额（例如每年的貯金、NISA元金、運用資産），概览页会逐年对比实绩和预测。</p>
        <div class="row"><button class="btn" id="gNew">新建空白目标表</button></div>${pasteBox(true)}`;
      $('#gNew').onclick = () => {
        const y0 = E.fiscalYear(thisYm);
        goalDraft = { unit: 10000, at: 'fy', yearName: '年度', cols: [{ name: '貯金', link: 'mizuhoBal' }, { name: 'NISA元金', link: 'nisaP' }, { name: 'NISA運用資産', link: 'nisaV' }],
          rows: Array.from({ length: 5 }, (_, i) => ({ y: y0 + i, v: [null, null, null] })) };
        renderGoalSet();
      };
    } else {
      const linkSel = (c, i) => `<select class="in gl-link" data-glink="${i}" title="和哪个余额对比">${GOAL_LINKS().map(([k, n]) => `<option value="${k}" ${k === c.link ? 'selected' : ''}>${esc(k ? '↔ ' + n : n)}</option>`).join('')}</select>`;
      card.innerHTML = `<div class="cardhead"><h2 style="margin:0">长期目标 ${dirty ? '<span class="tag tin">有未保存的修改</span>' : ''}</h2>
          <div class="row"><button class="btn primary" id="gSave" ${dirty ? '' : 'disabled'}>保存</button><button class="btn" id="gCancel" ${dirty ? '' : 'disabled'}>放弃修改</button></div></div>
        <p class="muted small">直接点格子修改数字（可输入算式，如 150+250）；Enter 移到下一行。列名和「对比项目」在表头里改。「不对比」的列只作为参考显示（例如年龄、大额支出）。</p>
        <div class="form-grid" style="margin-bottom:10px">
          <div><label for="gUnit">金额单位</label><select id="gUnit" class="in">${GOAL_UNITS.map(([v, n]) => `<option value="${v}" ${v === g.unit ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
          <div><label for="gAt">年份对应的时点</label><select id="gAt" class="in"><option value="fy" ${g.at !== 'cy' ? 'selected' : ''}>年度末（次年 3 月）</option><option value="cy" ${g.at === 'cy' ? 'selected' : ''}>当年 12 月</option></select></div>
        </div>
        <div class="goalwrap geditwrap"><table class="list gedit"><thead>
          <tr><th class="gy"><input class="in" id="gYName" value="${esc(g.yearName || '年度')}" title="第一列的名称"></th>
            ${g.cols.map((c, i) => `<th><div class="gch"><input class="in" data-gname="${i}" value="${esc(c.name)}"><button class="btn icon small ghost" data-gdelc="${i}" title="删除这一列">✕</button></div>${linkSel(c, i)}</th>${c.link === 'nisaP' ? `<th class="gauto" title="比上一年增加了多少（自动计算，仅供参考，不保存）">比上年<small>自动计算</small></th>` : ''}`).join('')}
            <th class="gadd"><button class="btn small" id="gAddC" title="在右边加一列">＋ 列</button></th></tr></thead>
          <tbody>${g.rows.map((r, ri) => `<tr><td class="gy"><input class="in num" data-gy="${ri}" value="${r.y}" inputmode="numeric"></td>
            ${r.v.map((v, ci) => `<td><input class="in num" data-gr="${ri}" data-gc="${ci}" value="${v === null ? '' : v}" inputmode="decimal"></td>${g.cols[ci].link === 'nisaP' ? `<td class="gauto num" data-ginc="${ri}:${ci}">${goalIncText(g, ri, ci)}</td>` : ''}`).join('')}
            <td class="gadd"><button class="btn icon small ghost" data-gdelr="${ri}" title="删除这一年">✕</button></td></tr>`).join('')}
          </tbody></table></div>
        <div class="row" style="margin-top:8px"><button class="btn small" id="gAddR">＋ 添加下一年</button><span class="grow"></span><button class="btn danger small" id="gDel">删除整张目标表</button></div>
        ${pasteBox(false)}`;
      const w = () => (goalDraft = goalDraft || JSON.parse(JSON.stringify(saved)));
      const refreshInc = () => { const gg = goalDraft || saved; card.querySelectorAll('[data-ginc]').forEach((td) => { const [ri, ci] = td.dataset.ginc.split(':').map(Number); td.innerHTML = goalIncText(gg, ri, ci); }); };
      const mark = () => {   // 标记为已修改，但不重绘（保持输入焦点）
        refreshInc();
        if (card.querySelector('#gSave').disabled) {
          card.querySelector('#gSave').disabled = false; card.querySelector('#gCancel').disabled = false;
          card.querySelector('.cardhead h2').insertAdjacentHTML('beforeend', ' <span class="tag tin">有未保存的修改</span>');
        }
      };
      card.querySelectorAll('[data-gr]').forEach((inp) => {
        inp.addEventListener('change', () => {
          const v = parseNum(inp.value);
          if (Number.isNaN(v)) { inp.classList.add('bad'); toast('无法识别的数字或算式'); return; }
          inp.classList.remove('bad');
          w().rows[+inp.dataset.gr].v[+inp.dataset.gc] = v; if (v !== null) inp.value = v; mark();
        });
        inp.addEventListener('keydown', (e) => {
          if (e.key !== 'Enter' && e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
          e.preventDefault();
          const d = e.key === 'ArrowUp' || (e.key === 'Enter' && e.shiftKey) ? -1 : 1;
          const nx = card.querySelector(`[data-gr="${+inp.dataset.gr + d}"][data-gc="${inp.dataset.gc}"]`);
          if (nx) { nx.focus(); nx.select(); } else inp.blur();
        });
        inp.addEventListener('focus', () => inp.select());
      });
      card.querySelectorAll('[data-gy]').forEach((inp) => inp.addEventListener('change', () => {
        const y = parseInt(inp.value, 10);
        if (!(y > 1900 && y < 2200)) { inp.value = w().rows[+inp.dataset.gy].y; toast('请输入 4 位年份'); return; }
        w().rows[+inp.dataset.gy].y = y; mark();
      }));
      card.querySelectorAll('[data-gname]').forEach((inp) => inp.addEventListener('change', () => { w().cols[+inp.dataset.gname].name = inp.value.trim() || `列${+inp.dataset.gname + 2}`; mark(); }));
      card.querySelectorAll('[data-glink]').forEach((x) => x.addEventListener('change', () => { w().cols[+x.dataset.glink].link = x.value; renderGoalSet(); }));
      $('#gYName').addEventListener('change', (e) => { w().yearName = e.target.value.trim() || '年度'; mark(); });
      $('#gUnit').onchange = (e) => { w().unit = +e.target.value; mark(); };
      $('#gAt').onchange = (e) => { w().at = e.target.value; mark(); };
      card.querySelectorAll('[data-gdelr]').forEach((b) => b.onclick = () => { w().rows.splice(+b.dataset.gdelr, 1); renderGoalSet(); });
      card.querySelectorAll('[data-gdelc]').forEach((b) => b.onclick = () => {
        const i = +b.dataset.gdelc, gg = w();
        if (gg.rows.some((r) => r.v[i] !== null) && !confirm(`删除「${gg.cols[i].name}」这一列和它的全部数字？`)) return;
        gg.cols.splice(i, 1); gg.rows.forEach((r) => r.v.splice(i, 1)); renderGoalSet();
      });
      $('#gAddC').onclick = () => { const gg = w(); gg.cols.push({ name: `列${gg.cols.length + 2}`, link: '' }); gg.rows.forEach((r) => r.v.push(null)); renderGoalSet();
        const ins = card.querySelectorAll('[data-gname]'); const last = ins[ins.length - 1]; if (last) { last.focus(); last.select(); } };
      $('#gAddR').onclick = () => { const gg = w(); const y = gg.rows.length ? Math.max(...gg.rows.map((r) => r.y)) + 1 : E.fiscalYear(thisYm);
        gg.rows.push({ y, v: gg.cols.map(() => null) }); renderGoalSet();
        const c = card.querySelector(`[data-gr="${gg.rows.length - 1}"][data-gc="0"]`); if (c) { c.scrollIntoView({ block: 'nearest' }); c.focus(); } };
      $('#gSave').onclick = () => {
        const out = JSON.parse(JSON.stringify(w()));
        const ys = out.rows.map((r) => r.y); if (new Set(ys).size !== ys.length) { toast('有重复的年份，请先修改'); return; }
        out.rows.sort((a, b2) => a.y - b2.y);
        goalDraft = null; data.settings.goals = out; save('长期目标已保存', { undoable: true });
      };
      $('#gCancel').onclick = () => { goalDraft = null; renderGoalSet(); };
      $('#gDel').onclick = () => { if (!confirm('删除整张长期目标表？（可以用撤销恢复）')) return; goalDraft = null; delete data.settings.goals; save('已删除长期目标', { undoable: true }); };
    }
    $('#gParse').onclick = () => {
      const p = parseGoals($('#gIn').value);
      if (!p) { toast('没有读到以年份开头的行'); return; }
      goalDraft = p; renderGoalSet(); toast(`读到 ${p.rows.length} 年、${p.cols.length} 列，请确认后保存`);
    };
  }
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

  // 分类与项目：直接修改（可撤销），拖动 ⠿ 调整顺序 / 层级
  function renderCatCard(focusId) {
    const card = $('#catCard'); if (!card) return;
    const S = data.settings;
    const flat = E.catFlat(S.cats);
    const nItems = (id) => S.methods.reduce((a, m) => a + m.items.filter((it) => it.cat === id).length + (m.kind === 'total' && m.def === id ? 1 : 0), 0);
    card.innerHTML = `<h2>分类与项目</h2>
      <div class="explain">
        <div><b>项目</b>：记账的地方。每张卡 / 每个支付方式下有自己的项目（例：イオンVISA → fit365），金额都记在项目上。</div>
        <div><b>分类</b>：只用于汇总。每个项目选一个分类（任何一级都可以），支出汇总里只显示分类，上级 = 自己 + 所有下级。</div>
        <div class="muted">所以分类可以随意改名、移动、删除，金额永远不变。修改立即保存，<kbd>Ctrl+Z</kbd> 撤销。拖动 <b>⠿</b> 调整顺序；把分类拖到另一个分类<b>中间</b> = 放到它下面。</div>
      </div>
      <div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(min(380px,100%),1fr))">
        <div><h3>分类（汇总用）</h3><div class="cat-ed">
          ${flat.map((n) => { const k = nItems(n.id); return `<div class="catnode" data-drop="cat:${n.id}" style="padding-left:${n.depth * 22}px">
            <div class="row"><span class="grip" data-drag="cat:${n.id}" title="拖动">⠿</span>
              ${n.depth ? '<span class="muted">└</span>' : ''}
              <input data-cat="${n.id}" value="${esc(n.name)}" class="in catname${n.depth ? '' : ' strong'}">
              <span class="small muted cnt" title="直接计入这个分类的项目数">${k ? k + ' 项' : ''}</span>
              <button class="btn small" data-addchild="${n.id}" title="添加下级分类">＋ 下级</button>
              <button class="btn small danger" data-delcat="${n.id}" title="删除" ${S.cats.length <= catIdsUnder(n.id).length ? 'disabled' : ''}>×</button></div></div>`; }).join('')}
          <button class="btn small" id="addTop" style="margin-top:6px">＋ 顶级分类</button></div></div>
        <div><h3>支付方式和它们的项目</h3>
          <div class="meth-ed">
          ${S.methods.map((m) => `<div class="methnode" data-drop="method:${m.id}"><div class="row">
            <span class="grip" data-drag="method:${m.id}" title="拖动">⠿</span>
            <input data-mname="${m.id}" value="${esc(m.name)}" class="in strong">
            <select data-mkind="${m.id}" class="in" style="flex:0 1 130px"><option value="total" ${m.kind === 'total' ? 'selected' : ''}>输入账单总额</option><option value="items" ${m.kind === 'items' ? 'selected' : ''}>合计=各项目</option></select>
            <button class="btn small danger" data-delm="${m.id}" title="删除">×</button></div>
            <div class="items">
            ${m.items.map((it) => `<div class="row itemrow" data-drop="item:${m.id}:${it.id}"><span class="grip" data-drag="item:${m.id}:${it.id}" title="拖动">⠿</span>
              <input data-iname="${m.id}:${it.id}" value="${esc(it.name)}" class="in">
              <span class="muted">→</span><select data-icat="${m.id}:${it.id}" class="in">${catOptions(it.cat)}</select>
              <button class="btn small danger" data-deli="${m.id}:${it.id}" title="删除">×</button></div>`).join('')}
            ${m.kind === 'total' ? `<div class="row itemrow muted"><span class="grip" style="visibility:hidden">⠿</span><span class="in rem-lab" title="账单总额 − 各项目，自动计算">其余（自动）</span>
              <span>→</span><select data-mdef="${m.id}" class="in">${catOptions(m.def)}</select><span class="btn small" style="visibility:hidden">×</span></div>` : ''}
            <button class="link addbtn" data-additem="${m.id}">＋ 项目</button></div></div>`).join('')}
          </div>
          <button class="btn small" id="addM" style="margin-top:8px">＋ 支付方式</button></div>
      </div>`;
    const done = (msg) => save(msg, { undoable: true });
    const mi = (v) => { const [mid, id] = v.split(':'); return { m: methOf(mid), it: itemOf(mid, id) }; };
    card.querySelectorAll('input[data-cat]').forEach((i) => i.addEventListener('change', () => {
      const c = S.cats.find((x) => x.id === i.dataset.cat), v = i.value.trim();
      if (!v) { i.value = c.name; return; }
      if (v !== c.name) { c.name = v; done('分类已改名'); }
    }));
    card.querySelectorAll('[data-addchild]').forEach((b) => b.onclick = () => {
      const pid = b.dataset.addchild; const id = addCat('新分类', pid);
      done(`已在「${catName(pid)}」下添加分类`); renderCatCard(id);
    });
    $('#addTop').onclick = () => { const id = addCat('新分类', null); done('已添加顶级分类'); renderCatCard(id); };
    card.querySelectorAll('[data-delcat]').forEach((b) => b.onclick = () => {
      const id = b.dataset.delcat, ids = catIdsUnder(id), name = catName(id);
      const k = catItems(id).length + catDefs(id).length, to = catFallback(id);
      if (!confirm(`删除分类「${name}」${ids.length > 1 ? `及其 ${ids.length - 1} 个下级` : ''}？${k ? `\n里面的 ${k} 个项目改为计入「${catName(to)}」（金额不变，可撤销）。` : ''}`)) return;
      deleteCat(id, to);
      done(`已删除分类「${name}」`);
    });
    card.querySelectorAll('input[data-mname]').forEach((i) => i.addEventListener('change', () => {
      const m = methOf(i.dataset.mname), v = i.value.trim();
      if (!v) { i.value = m.name; return; }
      if (v !== m.name) { m.name = v; done('支付方式已改名'); }
    }));
    card.querySelectorAll('select[data-mkind]').forEach((i) => i.onchange = () => { methOf(i.dataset.mkind).kind = i.value; done('支付方式类型已更新'); });
    card.querySelectorAll('select[data-mdef]').forEach((i) => i.onchange = () => { methOf(i.dataset.mdef).def = i.value; done(`其余改为计入「${catName(i.value)}」`); });
    $('#addM').onclick = () => {
      const id = newId();
      S.methods.push({ id, name: '新支付方式', kind: 'total', def: (S.methods[0] || {}).def || (S.cats[0] || {}).id, items: [] });
      done('已添加支付方式');
      const i = $(`input[data-mname="${id}"]`); if (i) { i.focus(); i.select(); }
    };
    card.querySelectorAll('[data-delm]').forEach((b) => b.onclick = () => {
      const id = b.dataset.delm;
      const n = monthsUsing((k) => k === 't:' + id || k.startsWith(`a:${id}:`));
      if (n) { alert(`该支付方式在 ${n} 个月份中有金额，不能删除（可以改名）。`); return; }
      if (!confirm(`删除支付方式「${methOf(id).name}」？`)) return;
      S.methods = S.methods.filter((m) => m.id !== id); done('已删除支付方式');
    });
    card.querySelectorAll('input[data-iname]').forEach((i) => i.addEventListener('change', () => {
      const { it } = mi(i.dataset.iname), v = i.value.trim();
      if (!v) { i.value = it.name; return; }
      if (v !== it.name) { it.name = v; done('项目已改名'); }
    }));
    card.querySelectorAll('select[data-icat]').forEach((i) => i.onchange = () => { const { it } = mi(i.dataset.icat); it.cat = i.value; done(`「${it.name}」计入「${catPathName(i.value)}」`); });
    card.querySelectorAll('[data-deli]').forEach((b) => b.onclick = () => {
      const { m, it } = mi(b.dataset.deli);
      const n = monthsUsing((k) => k === `a:${m.id}:${it.id}`);
      if (!confirm(`删除「${m.name} → ${it.name}」？${n ? `\n${n} 个月份的金额会${m.kind === 'total' ? '归入其余' : '被删除'}（可撤销）。` : ''}`)) return;
      deleteItem(m.id, it.id); done('已删除项目');
    });
    card.querySelectorAll('[data-additem]').forEach((b) => b.onclick = (e) => { e.stopPropagation(); openManage(b, 'newitem:' + b.dataset.additem); });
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
    d.settings.methods.find((m) => m.id === 'aeon').items.push({ id: 'food', name: '食費', cat: 'food' }, { id: 'beauty', name: '美容費', cat: 'beauty' });
    d.settings.methods.find((m) => m.id === 'paypay').items.push({ id: 'daily', name: '日用品', cat: 'daily' });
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
  // ---- 左侧栏：收起成图标栏 / 拖动右边缘调整宽度（按设备记住）----
  function applySide() {
    const mini = ui.side === 'mini';
    document.body.classList.toggle('sidemini', mini);
    document.body.style.setProperty('--side-w', mini ? '64px' : (typeof ui.side === 'number' ? ui.side : 216) + 'px');
    const t = $('#sideTg'); if (t) { t.textContent = mini ? '»' : '«'; t.title = mini ? '展开侧栏' : '收起侧栏'; }
    if (view.tab === 'table') fitTable();
  }
  $('#sideTg').onclick = () => { ui.side = ui.side === 'mini' ? (ui.sideW || 216) : 'mini'; saveUi(); applySide(); };
  (() => {
    const rz = $('#sideRz');
    rz.addEventListener('dblclick', () => $('#sideTg').click());
    rz.addEventListener('pointerdown', (e) => {
      e.preventDefault(); rz.setPointerCapture(e.pointerId); document.body.classList.add('side-resizing');
      const mv = (ev) => {
        const w = Math.round(ev.clientX);
        if (w < 130) ui.side = 'mini'; else { ui.side = Math.min(360, w); ui.sideW = ui.side; }
        applySide();
      };
      const up = () => { rz.removeEventListener('pointermove', mv); rz.removeEventListener('pointerup', up); rz.removeEventListener('pointercancel', up); document.body.classList.remove('side-resizing'); saveUi(); };
      rz.addEventListener('pointermove', mv); rz.addEventListener('pointerup', up); rz.addEventListener('pointercancel', up);
    });
  })();
  applySide();
  render();
})();
