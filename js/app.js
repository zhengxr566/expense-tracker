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
  const view = { tab: 'dash', fy: null };

  function defaults() {
    return {
      app: 'expense-tracker', version: 1,
      settings: { startRemain: 0, startMizuho: 0, startNisaP: 0, startNisaV: 0, startHu: 0, monthlyReturn: 0.015,
        targets: { remain: 1000000, mizuho: 1000000, nisaV: 2800000 } },
      months: {},
    };
  }
  function load() {
    try { const d = JSON.parse(localStorage.getItem(KEY)); if (d && d.months) return normalize(d); } catch (e) { /* ignore */ }
    return defaults();
  }
  function normalize(d) {
    const base = defaults();
    d.settings = { ...base.settings, ...(d.settings || {}), targets: { ...base.settings.targets, ...((d.settings || {}).targets || {}) } };
    for (const ym in d.months) {
      const m = d.months[ym];
      m.v = m.v || {}; m.notes = m.notes || {};
      if (m.status !== 'actual' && m.status !== 'forecast') m.status = ym <= thisYm ? 'actual' : 'forecast';
    }
    return d;
  }
  function save(msg, opts = {}) {
    localStorage.setItem(KEY, JSON.stringify(data));
    calc = E.computeAll(data);
    render();
    if (msg) toast(msg);
    if (!opts.noSync && window.Sync) Sync.markDirty();
  }
  // 云端数据到达（来自其他设备）
  function setDataFromSync(d) {
    closePop();
    data = normalize(d); view.fy = null;
    save('已载入云端最新账本', { noSync: true });
  }
  function toast(msg) {
    const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg;
    document.body.appendChild(t); setTimeout(() => t.remove(), 2200);
  }
  const isFc = (ym) => (data.months[ym] || {}).status === 'forecast';
  const monthsList = () => calc.months;
  const lastActual = () => { const a = monthsList().filter((ym) => !isFc(ym)); return a[a.length - 1] || monthsList()[0]; };
  const ensureMonth = (ym) => (data.months[ym] = data.months[ym] || { status: ym <= thisYm ? 'actual' : 'forecast', v: {}, notes: {} });

  // ---------------------------------------------------------------- tabs
  document.querySelectorAll('.tabs button').forEach((b) => b.addEventListener('click', () => { view.tab = b.dataset.tab; render(); }));

  function render() {
    closePop();
    document.querySelectorAll('.tabs button').forEach((b) => b.classList.toggle('on', b.dataset.tab === view.tab));
    renderBanner();
    const app = $('#app');
    if (!monthsList().length && view.tab !== 'data') { app.innerHTML = emptyHtml(); bindEmpty(); return; }
    ({ dash: renderDash, table: renderTable, plan: renderPlan, data: renderData })[view.tab](app);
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
    return `<div class="card empty"><h2>还没有数据</h2>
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
      <h2>${ymLabel(cur)} 时点（最新实绩月）</h2>
      <div class="grid kpis">
        ${kpi('SUM（残り＋貯金＋NISA元金）', r.total, null, pr ? r.total - pr.total : null)}
        ${kpi('今月残り（ゆうちょ）', r.remain, t.remain, pr ? r.remain - pr.remain : null)}
        ${kpi('Mizuho貯金', r.mizuhoBal, t.mizuho, pr ? r.mizuhoBal - pr.mizuhoBal : null)}
        ${kpi('NISA運用資産', r.nisaV, t.nisaV, pr ? r.nisaV - pr.nisaV : null)}
      </div>
      <div class="grid two">
        <div class="card"><h3>资产推移 — 实线=实绩，虚线=预测</h3>
          <div class="chart-legend"><span><i class="sw" style="background:var(--series-1)"></i>SUM（元金ベース）</span><span><i class="sw" style="background:var(--series-2)"></i>NISA運用資産を含む評価額</span><span><i class="sw dash"></i>预测</span></div>
          <div id="chAssets"></div></div>
        <div class="card"><h3>每月 手取り vs 支出（含前后月份）</h3>
          <div class="chart-legend"><span><i class="sw box" style="background:var(--series-1)"></i>IBS 手取り</span><span><i class="sw box" style="background:var(--series-2)"></i>支出合計</span><span><i class="sw box" style="background:repeating-linear-gradient(45deg,var(--text-3) 0 2px,transparent 2px 5px)"></i>预测</span></div>
          <div id="chFlow"></div></div>
      </div>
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
        { name: 'IBS 手取り', color: css('--series-1'), values: bm.map((ym) => calc.res[ym].takehome) },
        { name: '支出合計', color: css('--series-2'), values: bm.map((ym) => calc.res[ym].spend) },
      ],
      extraTip: (i) => { const x = calc.res[bm[i]]; return `<div class="r"><span class="k">貯蓄・投資</span><span class="num">${yen(x.saving)}</span></div><div class="r"><span class="k">今月残り</span><span class="num">${yen(x.remain)}</span></div>`; },
    });
  }

  // ---------------------------------------------------------------- month table
  function renderTable(app) {
    const months = monthsList();
    const fys = [...new Set(months.map(E.fiscalYear))];
    if (view.fy == null || !fys.includes(view.fy)) view.fy = E.fiscalYear(lastActual());
    const fy = view.fy;
    const cols = E.ymRange(`${fy}-04`, `${fy + 1}-03`);
    const res = calc.res;

    const head = cols.map((ym) => {
      const m = data.months[ym];
      if (!m) return `<th class="colhead"><span class="m">${+ym.slice(5)}月</span><span class="pill" style="opacity:.4">—</span></th>`;
      const fc = m.status === 'forecast';
      return `<th class="colhead ${fc ? 'fc' : ''}" data-ym="${ym}" title="点击切换 实绩/预测"><span class="m">${+ym.slice(5)}月</span><span class="pill ${fc ? 'forecast' : 'actual'}">${fc ? '预测' : '实绩'}</span></th>`;
    }).join('');

    const sumable = (row) => !(row.cls || '').includes('bal') && !row.ov && row.i !== 'profit' && !(row.i || '').startsWith('ov_');
    const body = E.LAYOUT.map((row) => {
      if (row.h) return `<tr class="h"><td class="lab">${row.h}</td>${cols.map(() => '<td></td>').join('')}<td class="yr"></td></tr>`;
      const label = row.l || E.INPUTS[row.i];
      const cls = `${row.cls || ''}`;
      let yr = 0;
      const cells = cols.map((ym) => {
        const m = data.months[ym];
        const r = res[ym];
        if (!m || !r) return '<td></td>';
        const fc = m.status === 'forecast' ? 'fc' : '';
        let val, kls = 'v num ' + fc, attrs = '', note = '';
        if (row.i) {
          const has = typeof m.v[row.i] === 'number';
          val = has ? m.v[row.i] : row.auto ? r[row.auto] : 0;
          if (!has && row.auto) kls += ' auto';
          if (m.plan && has && m.plan[row.i] === m.v[row.i] && m.v[row.i] !== 0 && m.status === 'actual') kls += ' from-plan';
          note = m.notes[row.i];
          attrs = `data-ym="${ym}" data-k="${row.i}"`;
        } else {
          val = r[row.c];
          if (row.ov) {
            kls += ' ovable';
            attrs = `data-ym="${ym}" data-k="${row.ov}" data-calc="${row.c}"`;
            if (typeof m.v[row.ov] === 'number') kls += ' ov';
            note = m.notes[row.ov];
          } else kls += ' calc';
        }
        if (note) kls += ' has-note';
        if (val < 0) kls += ' neg';
        if (!val) kls += ' zero';
        yr += val;
        const title = [note, kls.includes(' ov') ? '余额实绩值（覆盖计算值）' : '', kls.includes('auto') ? row.hint : '', kls.includes('from-plan') ? '仍是预测时的计划值' : ''].filter(Boolean).join(' · ');
        return `<td class="${kls}" ${attrs} ${title ? `title="${esc(title)}"` : ''}>${val ? plain(val) : '–'}</td>`;
      }).join('');
      const yrCell = sumable(row) ? `<td class="num yr">${plain(yr)}</td>` : '<td class="yr"></td>';
      const lvl = row.lvl ? `lvl${Math.min(row.lvl, 3)}` : '';
      return `<tr class="${cls}"><td class="lab ${lvl} ${row.neg ? 'neg-lab' : ''}" title="${esc(label)}">${esc(label)}</td>${cells}${yrCell}</tr>`;
    }).join('');

    app.innerHTML = `
      <div class="toolbar">
        <button class="btn" id="fyPrev" ${fys.indexOf(fy) <= 0 ? 'disabled' : ''}>◀</button>
        <div class="fy">${fy}年度</div>
        <button class="btn" id="fyNext" ${fys.indexOf(fy) >= fys.length - 1 ? 'disabled' : ''}>▶</button>
        <select id="fySel" class="btn">${fys.map((y) => `<option value="${y}" ${y === fy ? 'selected' : ''}>${y}年度</option>`).join('')}</select>
        <span class="muted small" style="margin-left:8px">点击数字编辑 · 点击月份切换实绩/预测 · <span style="color:var(--ov)">●</span> 余额实绩值 · <i>斜体</i> 自动计算</span>
        <span style="margin-left:auto" class="row">
          <button class="btn" id="addFc">＋ 延长预测 12 个月</button>
        </span>
      </div>
      <div class="tbl-wrap"><table class="sheet">
        <thead><tr><th class="lab">项目</th>${head}<th class="yr">年度合计</th></tr></thead>
        <tbody>${body}</tbody></table></div>`;

    $('#fyPrev').onclick = () => { view.fy = fys[fys.indexOf(fy) - 1]; render(); };
    $('#fyNext').onclick = () => { view.fy = fys[fys.indexOf(fy) + 1]; render(); };
    $('#fySel').onchange = (e) => { view.fy = +e.target.value; render(); };
    $('#addFc').onclick = extendForecast;
    app.querySelectorAll('th.colhead[data-ym]').forEach((th) => th.addEventListener('click', () => toggleStatus(th.dataset.ym)));
    app.querySelectorAll('td.v[data-k]').forEach((td) => td.addEventListener('click', () => openEditor(td)));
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

  // ---------------------------------------------------------------- popover editor
  function closePop() { const p = $('#pop'); p.hidden = true; p.innerHTML = ''; }
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closePop(); });
  document.addEventListener('mousedown', (e) => { const p = $('#pop'); if (!p.hidden && !p.contains(e.target) && !e.target.closest('td.v')) closePop(); });

  function openEditor(td) {
    const ym = td.dataset.ym, k = td.dataset.k, calcKey = td.dataset.calc;
    const m = data.months[ym];
    const isOv = k.startsWith('ov_');
    const row = E.LAYOUT.find((r) => r.i === k || r.ov === k) || {};
    const label = isOv ? row.l : E.INPUTS[k];
    const cur = typeof m.v[k] === 'number' ? m.v[k] : '';
    const later = monthsList().filter((x) => x > ym && isFc(x));
    const p = $('#pop');
    const autoInfo = isOv ? `计算值：${yen(calc.res[ym][calcKey])}。填写实际余额后，以后各月从该值继续计算；留空 = 按公式计算。`
      : row.auto ? `留空 = 自动（${row.hint}），当前 ${yen(calc.res[ym][row.auto])}` : '';
    p.innerHTML = `
      <h4>${esc(label)}</h4>
      <div class="sub">${ymLabel(ym)} · <span class="pill ${m.status === 'forecast' ? 'forecast' : 'actual'}">${m.status === 'forecast' ? '预测' : '实绩'}</span>
        ${m.plan && typeof m.plan[k] === 'number' ? ` · 计划 ${yen(m.plan[k])}` : ''}</div>
      <label>${isOv ? '实际余额' : '金额（円）'}</label>
      <input type="text" inputmode="decimal" class="big" id="pVal" value="${cur === '' ? '' : cur}" placeholder="${row.auto || isOv ? '自动' : '0'}" autocomplete="off">
      <div class="hint">可输入算式，如 <code>12000+3480</code>。${autoInfo}</div>
      <label>备注</label>
      <input type="text" id="pNote" value="${esc(m.notes[k] || '')}" placeholder="例：仙台现地调查4万">
      <div class="row">
        ${!isOv && later.length ? `<button class="btn small" id="pFill" title="把此数值写入之后所有预测月">向后填充到预测月（${later.length}）</button>` : ''}
        <span style="flex:1"></span>
        <button class="btn small" id="pCancel">取消</button>
        <button class="btn small primary" id="pSave">保存</button>
      </div>`;
    p.hidden = false;
    const r = td.getBoundingClientRect();
    const pw = 300;
    let left = r.left + window.scrollX;
    if (left + pw > window.scrollX + document.documentElement.clientWidth - 10) left = r.right + window.scrollX - pw;
    p.style.left = Math.max(8, left) + 'px';
    p.style.top = r.bottom + window.scrollY + 4 + 'px';
    const inp = $('#pVal'); inp.focus(); inp.select();

    const parse = () => {
      const s = inp.value.replace(/[,，¥円\s]/g, '').replace(/[−ー]/g, '-');
      if (s === '') return null;
      if (!/^[-+*/().\d]+$/.test(s)) return NaN;
      try { const v = Function(`"use strict";return (${s})`)(); return isFinite(v) ? Math.round(v * 100) / 100 : NaN; } catch (e) { return NaN; }
    };
    const apply = (fill) => {
      const v = parse();
      if (Number.isNaN(v)) { inp.style.borderColor = 'var(--neg)'; inp.focus(); return; }
      const set = (mm) => { if (v === null) delete mm.v[k]; else mm.v[k] = v; };
      set(m);
      const note = $('#pNote').value.trim();
      if (note) m.notes[k] = note; else delete m.notes[k];
      if (fill) later.forEach((x) => set(data.months[x]));
      save(fill ? `已填充到之后 ${later.length} 个预测月` : null);
    };
    $('#pSave').onclick = () => apply(false);
    $('#pCancel').onclick = closePop;
    if ($('#pFill')) $('#pFill').onclick = () => apply(true);
    p.querySelectorAll('input').forEach((i) => i.addEventListener('keydown', (e) => { if (e.key === 'Enter') apply(false); }));
  }

  // ---------------------------------------------------------------- plan vs actual
  function renderPlan(app) {
    const ms = monthsList().filter((ym) => !isFc(ym) && data.months[ym].plan);
    const keys = [['takehome', 'IBS 手取り', 1], ['fixed', '固定費', -1], ['living', '生活費', -1], ['carTotal', '車', -1], ['other', 'その他', -1], ['saving', '貯蓄・投資', 0], ['remain', '今月残り（月末）', 1]];
    let html = `<h2>预实对比</h2><p class="muted">月份从「预测」转为「实绩」时，系统会把当时的预测值保存为「计划」。这里对比计划与实际录入值。差额：<span class="up">绿色</span> = 对资金有利，<span class="down">红色</span> = 不利。</p>`;
    if (!ms.length) {
      html += `<div class="card empty"><p>还没有带计划值的实绩月。<br>在「月度表」里点击某个<b>预测</b>月的表头把它转为实绩（或在月份到来时点击顶部提示），再录入实际金额即可在此对比。</p></div>`;
      app.innerHTML = html; return;
    }
    const rows = ms.slice().reverse().map((ym) => {
      const a = calc.res[ym], p = a.planRes, m = data.months[ym];
      const cells = keys.map(([k, , sign]) => {
        const av = k === 'other' ? n0(m.v.other) : a[k];
        const pv = k === 'other' ? n0(m.plan.other) : p[k];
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
    app.innerHTML = `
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

  function download(name, text, type) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([text], { type }));
    a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
  function exportJson() { download(`kakeibo-${new Date().toISOString().slice(0, 10)}.json`, JSON.stringify(data, null, 1), 'application/json'); }
  function exportCsv() {
    const months = monthsList();
    const lines = [['项目', ...months].join(','), ['区分', ...months.map((ym) => (isFc(ym) ? '预测' : '实绩'))].join(',')];
    E.LAYOUT.forEach((row) => {
      if (row.h) { lines.push(`【${row.h}】`); return; }
      const label = (row.l || E.INPUTS[row.i]).replace(/,/g, ' ');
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
    const d = defaults();
    d.settings.startRemain = 300000; d.settings.monthlyReturn = 0.005;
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
