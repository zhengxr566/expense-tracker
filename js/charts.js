/* 简易 SVG 图表：折线（实绩实线 / 预测虚线）与分组柱状（预测柱为浅色斜纹） */
(function (root) {
  'use strict';
  const NS = 'http://www.w3.org/2000/svg';
  const yen = (x) => '¥' + Math.round(x).toLocaleString('ja-JP');
  const man = (x) => {
    const a = Math.abs(x);
    if (a >= 1e8) return (x / 1e8).toFixed(a >= 1e9 ? 0 : 1) + '亿';
    if (a >= 1e4) return Math.round(x / 1e4).toLocaleString('ja-JP') + '万';
    return Math.round(x).toString();
  };
  function el(tag, attrs, parent) {
    const e = document.createElementNS(NS, tag);
    for (const k in attrs) e.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(e);
    return e;
  }
  function niceTicks(min, max, count) {
    if (min === max) { max = min + 1; }
    const span = max - min;
    const raw = span / count;
    const mag = Math.pow(10, Math.floor(Math.log10(raw)));
    const step = [1, 2, 2.5, 5, 10].map((f) => f * mag).find((s) => span / s <= count) || 10 * mag;
    const lo = Math.floor(min / step) * step, hi = Math.ceil(max / step) * step;
    const t = [];
    for (let v = lo; v <= hi + step / 2; v += step) t.push(v);
    return t;
  }
  function cssVar(name) { return getComputedStyle(document.documentElement).getPropertyValue(name).trim(); }

  function setup(container, height) {
    container.innerHTML = '';
    container.classList.add('chart');
    const W = Math.max(320, container.clientWidth || 600);
    const svg = el('svg', { viewBox: `0 0 ${W} ${height}`, role: 'img' }, container);
    const tip = document.createElement('div');
    tip.className = 'tip'; tip.hidden = true; container.appendChild(tip);
    return { svg, tip, W, H: height };
  }
  function showTip(tip, container, x, y, html) {
    tip.innerHTML = html; tip.hidden = false;
    const cw = container.clientWidth;
    const tw = tip.offsetWidth;
    let left = x + 14; if (left + tw > cw) left = x - tw - 14;
    tip.style.left = Math.max(0, left) + 'px';
    tip.style.top = Math.max(0, y - 10) + 'px';
  }

  function xLabels(months) {
    // 每个年度开头（4月）标注
    const out = [];
    months.forEach((ym, i) => { if (ym.endsWith('-04') || i === 0) out.push([i, ym.endsWith('-04') ? `${ym.slice(2, 4)}年度` : `${ym.slice(2, 4)}.${+ym.slice(5)}`]); });
    if (out.length > 1 && out[1][0] - out[0][0] < 4) out.shift();
    return out;
  }

  /* opts: { months, series:[{name, color, values}], isForecast(ym), nowYm, targets:[{value,label}], height } */
  function line(container, opts) {
    const { months, series } = opts;
    const { svg, tip, W, H } = setup(container, opts.height || 300);
    const m = { l: 56, r: 92, t: 14, b: 28 };
    const iw = W - m.l - m.r, ih = H - m.t - m.b;
    let all = series.flatMap((s) => s.values);
    (opts.targets || []).forEach((t) => all.push(t.value));
    const ticks = niceTicks(Math.min(0, ...all), Math.max(...all), 5);
    const y0 = ticks[0], y1 = ticks[ticks.length - 1];
    const X = (i) => m.l + (months.length <= 1 ? iw / 2 : (i / (months.length - 1)) * iw);
    const Y = (v) => m.t + ih - ((v - y0) / (y1 - y0)) * ih;

    // 预测区域
    const fi = months.findIndex((ym) => opts.isForecast(ym));
    if (fi >= 0) {
      const x = fi > 0 ? (X(fi - 1) + X(fi)) / 2 : m.l;
      el('rect', { x, y: m.t, width: m.l + iw - x, height: ih, class: 'fc-zone' }, svg);
      el('text', { x: x + 6, y: m.t + 12, class: 'fc-label' }, svg).textContent = '预测 →';
    }
    ticks.forEach((t) => {
      el('line', { x1: m.l, x2: m.l + iw, y1: Y(t), y2: Y(t), class: 'grid-line' }, svg);
      el('text', { x: m.l - 8, y: Y(t) + 4, 'text-anchor': 'end', class: 'axis-text' }, svg).textContent = man(t);
    });
    let lastX = -1e9;
    xLabels(months).forEach(([i, lab]) => {
      if (X(i) - lastX < 62) return;
      lastX = X(i);
      el('text', { x: X(i), y: H - 8, 'text-anchor': 'middle', class: 'axis-text' }, svg).textContent = lab;
    });
    (opts.targets || []).forEach((t) => {
      el('line', { x1: m.l, x2: m.l + iw, y1: Y(t.value), y2: Y(t.value), class: 'target-line' }, svg);
      el('text', { x: m.l + 4, y: Y(t.value) - 4, class: 'axis-text' }, svg).textContent = t.label;
    });
    const ni = months.indexOf(opts.nowYm);
    if (ni >= 0) el('line', { x1: X(ni), x2: X(ni), y1: m.t, y2: m.t + ih, class: 'now-line' }, svg);

    // 线：实绩段实线、预测段虚线（从最后一个实绩点接续）
    const endLabels = [];
    series.forEach((s) => {
      let dA = '', dF = '';
      s.values.forEach((v, i) => {
        const p = `${X(i).toFixed(1)},${Y(v).toFixed(1)}`;
        if (!opts.isForecast(months[i])) dA += (dA ? 'L' : 'M') + p;
        else {
          if (!dF) dF = i > 0 && !opts.isForecast(months[i - 1]) ? `M${X(i - 1).toFixed(1)},${Y(s.values[i - 1]).toFixed(1)}L${p}` : 'M' + p;
          else dF += 'L' + p;
        }
      });
      const base = { fill: 'none', stroke: s.color, 'stroke-width': 2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' };
      if (dA) el('path', { ...base, d: dA }, svg);
      if (dF) el('path', { ...base, d: dF, 'stroke-dasharray': '6 5' }, svg);
      const li = s.values.length - 1;
      endLabels.push({ y: Y(s.values[li]), name: s.name, color: s.color, x: X(li) });
    });
    // 末端直接标注（避免重叠）
    endLabels.sort((a, b) => a.y - b.y);
    for (let i = 1; i < endLabels.length; i++) if (endLabels[i].y - endLabels[i - 1].y < 14) endLabels[i].y = endLabels[i - 1].y + 14;
    endLabels.forEach((l) => {
      el('circle', { cx: l.x, cy: l.y, r: 3, fill: l.color }, svg);
      el('text', { x: l.x + 8, y: l.y + 4, class: 'axis-text', style: 'fill:var(--text-2)' }, svg).textContent = l.name;
    });

    // hover：十字线 + 提示
    const cross = el('line', { y1: m.t, y2: m.t + ih, class: 'cross', visibility: 'hidden' }, svg);
    const dots = series.map((s) => el('circle', { r: 5, fill: s.color, stroke: cssVar('--surface') || '#fff', 'stroke-width': 2, visibility: 'hidden' }, svg));
    const hit = el('rect', { x: m.l, y: m.t, width: iw, height: ih, fill: 'transparent' }, svg);
    const scale = () => container.querySelector('svg').getBoundingClientRect().width / W;
    hit.addEventListener('mousemove', (ev) => {
      const r = svg.getBoundingClientRect();
      const px = (ev.clientX - r.left) / scale();
      const i = Math.max(0, Math.min(months.length - 1, Math.round(((px - m.l) / iw) * (months.length - 1))));
      cross.setAttribute('x1', X(i)); cross.setAttribute('x2', X(i)); cross.setAttribute('visibility', 'visible');
      dots.forEach((d, k) => { d.setAttribute('cx', X(i)); d.setAttribute('cy', Y(series[k].values[i])); d.setAttribute('visibility', 'visible'); });
      const fc = opts.isForecast(months[i]);
      const html = `<div class="t">${months[i].replace('-', '年')}月 <span class="pill ${fc ? 'forecast' : 'actual'}">${fc ? '预测' : '实绩'}</span></div>` +
        series.map((s) => `<div class="r"><span class="k"><span class="sw" style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${s.color};margin-right:5px"></span>${s.name}</span><span class="num">${yen(s.values[i])}</span></div>`).join('');
      showTip(tip, container, X(i) * scale(), ev.clientY - r.top, html);
    });
    hit.addEventListener('mouseleave', () => { tip.hidden = true; cross.setAttribute('visibility', 'hidden'); dots.forEach((d) => d.setAttribute('visibility', 'hidden')); });
  }

  /* opts: { months, groups:[{name,color,values}], isForecast(ym), height, labelFn } */
  function bars(container, opts) {
    const { months, groups } = opts;
    const { svg, tip, W, H } = setup(container, opts.height || 260);
    const m = { l: 56, r: 12, t: 14, b: 28 };
    const iw = W - m.l - m.r, ih = H - m.t - m.b;
    const all = groups.flatMap((g) => g.values);
    const ticks = niceTicks(Math.min(0, ...all), Math.max(...all), 4);
    const y0 = ticks[0], y1 = ticks[ticks.length - 1];
    const Y = (v) => m.t + ih - ((v - y0) / (y1 - y0)) * ih;
    const slot = iw / months.length;
    const gap = 2, inner = Math.min(18, (slot * 0.72 - gap * (groups.length - 1)) / groups.length);
    const defs = el('defs', {}, svg);
    groups.forEach((g, k) => {
      const p = el('pattern', { id: `hatch${k}-${container.id}`, width: 6, height: 6, patternUnits: 'userSpaceOnUse', patternTransform: 'rotate(45)' }, defs);
      el('rect', { width: 6, height: 6, fill: g.color, 'fill-opacity': 0.28 }, p);
      el('line', { x1: 0, y1: 0, x2: 0, y2: 6, stroke: g.color, 'stroke-width': 2.5 }, p);
    });
    ticks.forEach((t) => {
      el('line', { x1: m.l, x2: m.l + iw, y1: Y(t), y2: Y(t), class: 'grid-line' }, svg);
      el('text', { x: m.l - 8, y: Y(t) + 4, 'text-anchor': 'end', class: 'axis-text' }, svg).textContent = man(t);
    });
    const step = months.length > 24 ? 6 : months.length > 12 ? 3 : 1;
    months.forEach((ym, i) => {
      const cx = m.l + slot * (i + 0.5);
      const fc = opts.isForecast(ym);
      if (fc) el('rect', { x: m.l + slot * i, y: m.t, width: slot, height: ih, class: 'fc-zone' }, svg);
      if (i % step === 0) el('text', { x: cx, y: H - 8, 'text-anchor': 'middle', class: 'axis-text' }, svg).textContent = (opts.labelFn || ((s) => +s.slice(5) + '月'))(ym);
      const totalW = inner * groups.length + gap * (groups.length - 1);
      groups.forEach((g, k) => {
        const v = g.values[i];
        const x = cx - totalW / 2 + k * (inner + gap);
        const yA = Y(Math.max(0, v)), yB = Y(Math.min(0, v));
        const h = Math.max(1, yB - yA);
        const r = Math.min(4, inner / 2, h);
        // 顶端圆角、底端贴基线
        const top = v >= 0;
        const d = top
          ? `M${x},${yB}V${yA + r}Q${x},${yA} ${x + r},${yA}H${x + inner - r}Q${x + inner},${yA} ${x + inner},${yA + r}V${yB}Z`
          : `M${x},${yA}V${yB - r}Q${x},${yB} ${x + r},${yB}H${x + inner - r}Q${x + inner},${yB} ${x + inner},${yB - r}V${yA}Z`;
        el('path', { d, fill: fc ? `url(#hatch${k}-${container.id})` : g.color }, svg);
      });
    });
    el('line', { x1: m.l, x2: m.l + iw, y1: Y(0), y2: Y(0), stroke: 'var(--text-3)', 'stroke-width': 1 }, svg);
    const scale = () => svg.getBoundingClientRect().width / W;
    months.forEach((ym, i) => {
      const hit = el('rect', { x: m.l + slot * i, y: m.t, width: slot, height: ih, fill: 'transparent' }, svg);
      hit.addEventListener('mousemove', (ev) => {
        const r = svg.getBoundingClientRect();
        const fc = opts.isForecast(ym);
        const html = `<div class="t">${ym.replace('-', '年')}月 <span class="pill ${fc ? 'forecast' : 'actual'}">${fc ? '预测' : '实绩'}</span></div>` +
          groups.map((g) => `<div class="r"><span class="k"><span style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${g.color};margin-right:5px"></span>${g.name}</span><span class="num">${yen(g.values[i])}</span></div>`).join('') +
          (opts.extraTip ? opts.extraTip(i) : '');
        showTip(tip, container, (m.l + slot * (i + 1)) * scale(), ev.clientY - r.top, html);
      });
      hit.addEventListener('mouseleave', () => { tip.hidden = true; });
    });
  }

  root.Charts = { line, bars, yen, man };
})(window);
