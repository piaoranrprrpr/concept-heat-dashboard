/* 股票概念热度看板 — 单文件应用逻辑
 * 数据格式：CSV/Excel 每行 = 日期, 概念1*热度, 概念2*热度, ...
 * 第一行可为标题，会被自动识别跳过。
 */

const NOISE_KEYS = ['公告', '其他'];

const state = {
  rawRows: [],          // [{date: 'YYYY-MM-DD', items: [{name, heat}]}]
  longRows: [],         // [{date, name, heat}]
  allConcepts: [],      // 概念全集（按累计热度排序）
  mode: 'range',        // 'range' | 'single'
  range: { start: null, end: null },
  singleDate: null,
  topN: 15,
  excludeNoise: true,
  trendShowAll: false,  // 趋势图是否显示全部概念
};

// ===== ECharts 实例缓存 =====
const charts = {};
function getChart(id) {
  if (!charts[id]) {
    const el = document.getElementById(id);
    charts[id] = echarts.init(el, 'dark');
    window.addEventListener('resize', () => charts[id].resize());
  }
  return charts[id];
}
function disposeChart(id) {
  if (charts[id]) { charts[id].dispose(); delete charts[id]; }
}

// ===== 文件解析 =====
// 读为 workbook（包含多 sheet 信息）
function loadWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buf = e.target.result;
        const isCSV = /\.csv$/i.test(file.name) || file.type === 'text/csv';
        if (isCSV) {
          const text = decodeText(new Uint8Array(buf));
          resolve(XLSX.read(text, { type: 'string' }));
        } else {
          resolve(XLSX.read(buf, { type: 'array', cellDates: false, raw: true }));
        }
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

// 从 workbook 的指定 sheet 提取 rows
function sheetToRows(wb, sheetName) {
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error('工作表不存在：' + sheetName);
  return XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false, defval: '' });
}

// 智能解码：优先 UTF-8，出现替换字符则回退 GB18030
function decodeText(bytes) {
  // 处理 UTF-8 BOM
  let offset = 0;
  if (bytes.length >= 3 && bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) offset = 3;
  const slice = offset ? bytes.subarray(offset) : bytes;
  try {
    const utf8 = new TextDecoder('utf-8', { fatal: false }).decode(slice);
    // 含替换字符 � 说明不是 UTF-8，试 GB18030
    if (utf8.indexOf('\uFFFD') === -1) return utf8;
  } catch (_) { /* ignore */ }
  try {
    return new TextDecoder('gb18030').decode(slice);
  } catch (_) {
    return new TextDecoder('utf-8').decode(slice);
  }
}

function normalizeDate(s) {
  if (s === null || s === undefined || s === '') return null;
  // Excel 序列号
  if (typeof s === 'number') {
    const epoch = new Date(Date.UTC(1899, 11, 30));
    const d = new Date(epoch.getTime() + s * 86400000);
    return d.toISOString().slice(0, 10);
  }
  const str = String(s).trim();
  // 匹配 2025/5/6 或 2025-05-06 或 2025.05.06 或 2025年5月6日
  const m = str.match(/^(\d{4})[\/\-\.年](\d{1,2})[\/\-\.月](\d{1,2})/);
  if (!m) return null;
  const y = m[1], mo = String(+m[2]).padStart(2, '0'), d = String(+m[3]).padStart(2, '0');
  return `${y}-${mo}-${d}`;
}

function parseCell(cell) {
  if (cell === null || cell === undefined || cell === '') return null;
  const s = String(cell).trim();
  if (!s) return null;
  // 支持 "概念*27" / "概念x27" / "概念×27" / "概念 27"
  const m = s.match(/^(.+?)\s*[\*xX×\s]\s*(\d+(?:\.\d+)?)$/);
  if (m) return { name: m[1].trim(), heat: parseFloat(m[2]) };
  // 仅有名字无数字 — 视为 1
  return { name: s, heat: 1 };
}

function parseRows(rows) {
  const out = [];
  for (const row of rows) {
    if (!row || row.length === 0) continue;
    const date = normalizeDate(row[0]);
    if (!date) continue;
    const items = [];
    for (let i = 1; i < row.length; i++) {
      const it = parseCell(row[i]);
      if (it && it.name) items.push(it);
    }
    if (items.length > 0) out.push({ date, items });
  }
  out.sort((a, b) => a.date.localeCompare(b.date));
  return out;
}

function toLong(rawRows) {
  const long = [];
  for (const r of rawRows) for (const it of r.items) long.push({ date: r.date, name: it.name, heat: it.heat });
  return long;
}

function computeAllConcepts(longRows) {
  const m = new Map();
  for (const r of longRows) m.set(r.name, (m.get(r.name) || 0) + r.heat);
  return [...m.entries()].map(([name, total]) => ({ name, total }))
    .sort((a, b) => b.total - a.total);
}

// ===== 主流程 =====
async function loadData(rawRows) {
  if (!rawRows || rawRows.length === 0) { alert('未解析到任何有效数据，请检查文件格式'); return; }
  state.rawRows = rawRows;
  state.longRows = toLong(rawRows);
  state.allConcepts = computeAllConcepts(state.longRows);

  // 初始化日期范围
  const dates = rawRows.map(r => r.date);
  state.range.start = dates[0];
  state.range.end = dates[dates.length - 1];
  state.singleDate = dates[dates.length - 1];

  document.getElementById('date-start').value = state.range.start;
  document.getElementById('date-end').value = state.range.end;
  document.getElementById('date-start').min = dates[0];
  document.getElementById('date-start').max = dates[dates.length - 1];
  document.getElementById('date-end').min = dates[0];
  document.getElementById('date-end').max = dates[dates.length - 1];

  // 单日选择器
  renderDatePicker(dates);
  // 元信息
  document.getElementById('data-meta').textContent =
    `已加载 ${rawRows.length} 个交易日 · ${state.allConcepts.length} 个概念`;

  renderAll();
}

// ===== 渲染：日期选择器 =====
function renderDatePicker(dates) {
  const sel = document.getElementById('date-pick');
  sel.innerHTML = '';
  for (let i = dates.length - 1; i >= 0; i--) {
    const o = document.createElement('option');
    o.value = dates[i]; o.textContent = dates[i];
    sel.appendChild(o);
  }
  sel.value = state.singleDate;
}

// ===== 过滤当前数据 =====
function inRange(date) { return date >= state.range.start && date <= state.range.end; }
function currentFilteredLong() {
  if (state.mode === 'single') {
    return state.longRows.filter(r => r.date === state.singleDate);
  }
  return state.longRows.filter(r => inRange(r.date));
}

// 当前区间/单日内出现的概念列表（按累计热度降序）
function currentConcepts() {
  const m = new Map();
  for (const r of currentFilteredLong()) {
    if (state.excludeNoise && NOISE_KEYS.some(k => r.name.includes(k))) continue;
    m.set(r.name, (m.get(r.name) || 0) + r.heat);
  }
  return [...m.entries()].sort((a, b) => b[1] - a[1]).map(([name, total]) => ({ name, total }));
}

// ===== 渲染：摘要卡片 =====
function renderCards() {
  const cards = document.getElementById('cards');
  cards.innerHTML = '';
  if (state.mode === 'range') {
    const long = currentFilteredLong();
    const exclLong = state.excludeNoise
      ? long.filter(r => !NOISE_KEYS.some(k => r.name.includes(k))) : long;
    const days = new Set(exclLong.map(r => r.date));
    const totalHeat = exclLong.reduce((s, r) => s + r.heat, 0);
    const concepts = new Set(exclLong.map(r => r.name));
    // TOP 概念
    const conceptSum = new Map();
    for (const r of exclLong) conceptSum.set(r.name, (conceptSum.get(r.name) || 0) + r.heat);
    const top = [...conceptSum.entries()].sort((a, b) => b[1] - a[1])[0];
    addCard(cards, '交易日数', days.size, `${state.range.start} 至 ${state.range.end}`);
    addCard(cards, '出现概念数', concepts.size, '区间内不重复概念');
    addCard(cards, '区间总热度', totalHeat.toFixed(0), state.excludeNoise ? '已排除"公告/其他"' : '含所有项');
    addCard(cards, '区间 No.1 概念', top ? top[0] : '-', top ? `累计热度 ${top[1]}` : '');
  } else {
    const long = state.longRows.filter(r => r.date === state.singleDate);
    const exclLong = state.excludeNoise
      ? long.filter(r => !NOISE_KEYS.some(k => r.name.includes(k))) : long;
    const totalHeat = exclLong.reduce((s, r) => s + r.heat, 0);
    const top = [...exclLong].sort((a, b) => b.heat - a.heat)[0];
    addCard(cards, '当日日期', state.singleDate, '');
    addCard(cards, '当日概念数', exclLong.length, state.excludeNoise ? '已排除"公告/其他"' : '');
    addCard(cards, '当日总热度', totalHeat.toFixed(0), '');
    addCard(cards, '当日 No.1', top ? top.name : '-', top ? `热度 ${top.heat}` : '');
  }
}
function addCard(parent, label, value, sub) {
  const d = document.createElement('div');
  d.className = 'card';
  d.innerHTML = `<div class="label">${escapeHtml(label)}</div>
    <div class="value">${escapeHtml(String(value))}</div>
    <div class="sub">${escapeHtml(sub || '')}</div>`;
  parent.appendChild(d);
}

// ===== 图表：趋势 =====
function renderTrend() {
  const chart = getChart('chart-trend');
  const concepts = currentConcepts();  // 区间内出现的概念（已排除噪声）
  // 默认取 TOP N；勾选“显示全部”则全部展示
  const sel = (state.trendShowAll ? concepts : concepts.slice(0, state.topN)).map(c => c.name);
  if (sel.length === 0) {
    chart.clear();
    chart.setOption({
      title: { text: '区间内暂无概念数据', left: 'center', top: 'center',
        textStyle: { color: '#9aa3b2', fontSize: 13, fontWeight: 'normal' } },
    });
    return;
  }
  const dates = state.rawRows.map(r => r.date).filter(d => inRange(d));
  // 调色板（用于线条 + tooltip 标签）
  const palette = ['#4f8cff','#2ecc71','#f5a623','#ff6b6b','#a78bfa','#22c1c3','#ffd166',
                   '#ff9ff3','#54a0ff','#5f27cd','#10ac84','#feca57','#ee5253','#48dbfb',
                   '#1dd1a1','#ff6348','#7bed9f','#70a1ff','#eccc68','#ff7f50'];
  const series = sel.map((name, i) => {
    const m = new Map();
    for (const r of state.rawRows) if (inRange(r.date)) {
      const it = r.items.find(x => x.name === name);
      m.set(r.date, it ? it.heat : 0);
    }
    return {
      name,
      type: 'line',
      smooth: true,
      showSymbol: false,
      symbol: 'circle',
      symbolSize: 6,
      lineStyle: { width: 1.6 },
      emphasis: {
        focus: 'series',          // 鼠标悬停时高亮该线，其他线变淡
        lineStyle: { width: 3 },
      },
      // 末尾标签：在线条最右端显示概念名，方便颜色↔概念对照
      endLabel: {
        show: true,
        formatter: '{a}',
        color: 'inherit',
        fontSize: 11,
        padding: [2, 4],
        backgroundColor: 'rgba(22,26,34,0.85)',
        borderRadius: 3,
        distance: 4,
      },
      labelLayout: { moveOverlap: 'shiftY' },
      data: dates.map(d => m.get(d) || 0),
    };
  });
  chart.setOption({
    color: palette,
    tooltip: {
      trigger: 'axis',
      axisPointer: { type: 'cross', label: { backgroundColor: '#1d222c' } },
      backgroundColor: 'rgba(22,26,34,0.95)',
      borderColor: '#2a303c',
      textStyle: { color: '#e6e8ee' },
      // 自定义内容：按数值降序排，悬停的那条加粗高亮，便于颜色 → 概念定位
      formatter: (params) => {
        if (!params || params.length === 0) return '';
        const date = params[0].axisValueLabel || params[0].axisValue;
        // 找到鼠标最贴近的那条线（ECharts 在 axis 触发时不带 hover 标识，
        // 但单线触发时只会有一项；多线时根据 value 最大或就近高亮也无法精准，
        // 因此这里采用：按数值降序排列 + 高亮 value 非零项）
        const sorted = [...params].sort((a, b) => (b.value || 0) - (a.value || 0));
        const rows = sorted.map(p => {
          const v = p.value == null ? '-' : p.value;
          return `<div style="display:flex;align-items:center;gap:8px;line-height:20px;">
            <span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${p.color}"></span>
            <span style="flex:1;color:#e6e8ee;">${p.seriesName}</span>
            <b style="color:${p.color};min-width:36px;text-align:right;">${v}</b>
          </div>`;
        }).join('');
        return `<div style="font-size:12px;color:#9aa3b2;margin-bottom:6px;">${date}</div>${rows}`;
      },
      // 限制 tooltip 高度，可滚动（series 很多时）
      extraCssText: 'max-height:60vh;overflow:auto;max-width:320px;',
    },
    legend: {
      type: 'scroll',
      top: 0,
      textStyle: { color: '#9aa3b2' },
      // 点击图例项：高亮该系列；再点恢复
      selectedMode: 'multiple',
    },
    grid: { left: 50, right: 110, top: 40, bottom: 50 }, // 右边留空给 endLabel
    xAxis: { type: 'category', data: dates, axisLabel: { color: '#9aa3b2' } },
    yAxis: { type: 'value', name: '热度', axisLabel: { color: '#9aa3b2' } },
    dataZoom: [{ type: 'inside' }, { type: 'slider', height: 18 }],
    series,
  }, true);

  // 监听鼠标悬停具体某条线 → 高亮该 series（让其他系列变淡）
  chart.off('mouseover');
  chart.off('mouseout');
  chart.on('mouseover', { seriesType: 'line' }, (e) => {
    chart.dispatchAction({ type: 'highlight', seriesIndex: e.seriesIndex });
  });
  chart.on('mouseout', { seriesType: 'line' }, (e) => {
    chart.dispatchAction({ type: 'downplay', seriesIndex: e.seriesIndex });
  });
}

// ===== 图表：累计热度排名（柱状） =====
function renderRank() {
  const chart = getChart('chart-rank');
  const long = currentFilteredLong();
  const m = new Map();
  for (const r of long) {
    if (state.excludeNoise && NOISE_KEYS.some(k => r.name.includes(k))) continue;
    m.set(r.name, (m.get(r.name) || 0) + r.heat);
  }
  const arr = [...m.entries()].sort((a, b) => b[1] - a[1]).slice(0, state.topN).reverse();
  chart.setOption({
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    grid: { left: 90, right: 20, top: 20, bottom: 30 },
    xAxis: { type: 'value', axisLabel: { color: '#9aa3b2' } },
    yAxis: { type: 'category', data: arr.map(x => x[0]), axisLabel: { color: '#9aa3b2' } },
    series: [{
      type: 'bar', data: arr.map(x => x[1]),
      itemStyle: { color: '#4f8cff', borderRadius: [0, 4, 4, 0] },
      label: { show: true, position: 'right', color: '#9aa3b2' },
    }],
  }, true);
}

// ===== 图表：词云 =====
function renderWordcloud() {
  const chart = getChart('chart-wordcloud');
  const long = currentFilteredLong();
  const m = new Map();
  for (const r of long) {
    if (state.excludeNoise && NOISE_KEYS.some(k => r.name.includes(k))) continue;
    m.set(r.name, (m.get(r.name) || 0) + r.heat);
  }
  const data = [...m.entries()].map(([name, value]) => ({ name, value })).slice(0, 100);
  chart.setOption({
    tooltip: { show: true },
    series: [{
      type: 'wordCloud',
      shape: 'circle', left: 'center', top: 'center',
      width: '90%', height: '90%',
      sizeRange: [12, 48], rotationRange: [-30, 30], gridSize: 8,
      drawOutOfBound: false,
      textStyle: {
        color: () => {
          const palette = ['#4f8cff', '#2ecc71', '#f5a623', '#ff6b6b', '#a78bfa', '#22c1c3', '#ffd166'];
          return palette[Math.floor(Math.random() * palette.length)];
        },
      },
      data,
    }],
  }, true);
}

// ===== 图表：单日柱状 / 环形 / 与前一日对比 =====
function renderSingleBar() {
  const chart = getChart('chart-single-bar');
  document.getElementById('single-date-title').textContent = `单日概念热度（${state.singleDate}）`;
  const long = state.longRows.filter(r => r.date === state.singleDate);
  const filtered = state.excludeNoise ? long.filter(r => !NOISE_KEYS.some(k => r.name.includes(k))) : long;
  const arr = [...filtered].sort((a, b) => b.heat - a.heat).slice(0, state.topN).reverse();
  chart.setOption({
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    grid: { left: 100, right: 30, top: 20, bottom: 30 },
    xAxis: { type: 'value', axisLabel: { color: '#9aa3b2' } },
    yAxis: { type: 'category', data: arr.map(x => x.name), axisLabel: { color: '#9aa3b2' } },
    series: [{
      type: 'bar', data: arr.map(x => x.heat),
      itemStyle: { color: '#4f8cff', borderRadius: [0, 4, 4, 0] },
      label: { show: true, position: 'right', color: '#9aa3b2' },
    }],
  }, true);
}
function renderSinglePie() {
  const chart = getChart('chart-single-pie');
  const long = state.longRows.filter(r => r.date === state.singleDate);
  const filtered = state.excludeNoise ? long.filter(r => !NOISE_KEYS.some(k => r.name.includes(k))) : long;
  const data = filtered.map(r => ({ name: r.name, value: r.heat })).sort((a, b) => b.value - a.value);
  chart.setOption({
    tooltip: { trigger: 'item', formatter: '{b}: {c} ({d}%)' },
    legend: { type: 'scroll', orient: 'vertical', right: 0, top: 'middle', textStyle: { color: '#9aa3b2' } },
    series: [{
      type: 'pie', radius: ['45%', '75%'], center: ['40%', '50%'],
      avoidLabelOverlap: true, itemStyle: { borderColor: '#161a22', borderWidth: 2 },
      label: { color: '#9aa3b2' },
      data,
    }],
  }, true);
}
function renderDiff() {
  const chart = getChart('chart-diff');
  const dates = state.rawRows.map(r => r.date);
  const idx = dates.indexOf(state.singleDate);
  const prev = idx > 0 ? dates[idx - 1] : null;
  if (!prev) { chart.clear(); chart.setOption({ title: { text: '已是首日，无前一日可对比', left: 'center', top: 'center', textStyle: { color: '#9aa3b2', fontSize: 13, fontWeight: 'normal' } } }); return; }
  const cur = new Map(state.longRows.filter(r => r.date === state.singleDate).map(r => [r.name, r.heat]));
  const pre = new Map(state.longRows.filter(r => r.date === prev).map(r => [r.name, r.heat]));
  const allNames = new Set([...cur.keys(), ...pre.keys()]);
  const diffs = [];
  for (const n of allNames) {
    if (state.excludeNoise && NOISE_KEYS.some(k => n.includes(k))) continue;
    const c = cur.get(n) || 0, p = pre.get(n) || 0, d = c - p;
    if (d === 0 && c === 0) continue;
    diffs.push({ name: n, cur: c, prev: p, delta: d });
  }
  diffs.sort((a, b) => Math.abs(b.delta) - Math.abs(a.delta));
  const top = diffs.slice(0, 20).reverse();
  chart.setOption({
    tooltip: {
      trigger: 'axis', axisPointer: { type: 'shadow' },
      formatter: p => {
        const it = top.find(x => x.name === p[0].axisValue);
        return `${it.name}<br/>前日 (${prev})：${it.prev}<br/>当日 (${state.singleDate})：${it.cur}<br/>变化：<b style="color:${it.delta>0?'#2ecc71':it.delta<0?'#ff5252':'#9aa3b2'}">${it.delta>0?'+':''}${it.delta}</b>`;
      },
    },
    legend: { top: 0, data: ['当日', '前日'], textStyle: { color: '#9aa3b2' } },
    grid: { left: 110, right: 30, top: 40, bottom: 30 },
    xAxis: { type: 'value', axisLabel: { color: '#9aa3b2' } },
    yAxis: { type: 'category', data: top.map(x => x.name), axisLabel: { color: '#9aa3b2' } },
    series: [
      { name: '前日', type: 'bar', data: top.map(x => x.prev), itemStyle: { color: '#3b4252' } },
      { name: '当日', type: 'bar',
        data: top.map(x => ({ value: x.cur, itemStyle: { color: x.delta > 0 ? '#2ecc71' : x.delta < 0 ? '#ff5252' : '#4f8cff' } })),
        label: {
          show: true, position: 'right', color: '#9aa3b2',
          formatter: (p) => { const it = top[p.dataIndex]; return (it.delta > 0 ? '↑+' : it.delta < 0 ? '↓' : '') + it.delta; },
        },
      },
    ],
  }, true);
}

// ===== 数据表 =====
function renderTable() {
  const tbody = document.querySelector('#data-table tbody');
  tbody.innerHTML = '';
  const long = currentFilteredLong().filter(r =>
    !state.excludeNoise || !NOISE_KEYS.some(k => r.name.includes(k)));
  const rows = [...long].sort((a, b) => a.date.localeCompare(b.date) || b.heat - a.heat).slice(0, 500);
  const frag = document.createDocumentFragment();
  for (const r of rows) {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td>${r.date}</td><td>${escapeHtml(r.name)}</td><td>${r.heat}</td>`;
    frag.appendChild(tr);
  }
  tbody.appendChild(frag);
}

// ===== 总渲染 =====
function renderAll() {
  if (state.rawRows.length === 0) return;
  renderCards();
  if (state.mode === 'range') {
    document.getElementById('range-views').hidden = false;
    document.getElementById('single-views').hidden = true;
    renderTrend(); renderRank(); renderWordcloud();
  } else {
    document.getElementById('range-views').hidden = true;
    document.getElementById('single-views').hidden = false;
    renderSingleBar(); renderSinglePie(); renderDiff();
  }
  renderTable();
}

// ===== 事件绑定 =====
function bindEvents() {
  // 模式切换
  document.querySelectorAll('.seg-btn').forEach(b => {
    b.addEventListener('click', () => {
      document.querySelectorAll('.seg-btn').forEach(x => x.classList.remove('active'));
      b.classList.add('active');
      state.mode = b.dataset.mode;
      document.getElementById('panel-range').hidden = state.mode !== 'range';
      document.getElementById('panel-single').hidden = state.mode !== 'single';
      renderAll();
    });
  });

  document.getElementById('date-start').addEventListener('change', e => {
    state.range.start = e.target.value; renderAll();
  });
  document.getElementById('date-end').addEventListener('change', e => {
    state.range.end = e.target.value; renderAll();
  });
  document.getElementById('date-pick').addEventListener('change', e => {
    state.singleDate = e.target.value; renderAll();
  });
  document.querySelectorAll('.quick-range button').forEach(b => {
    b.addEventListener('click', () => {
      const dates = state.rawRows.map(r => r.date);
      if (b.dataset.range === 'all') { state.range.start = dates[0]; state.range.end = dates.at(-1); }
      else {
        const n = parseInt(b.dataset.range, 10);
        state.range.end = dates.at(-1);
        state.range.start = dates[Math.max(0, dates.length - n)];
      }
      document.getElementById('date-start').value = state.range.start;
      document.getElementById('date-end').value = state.range.end;
      renderAll();
    });
  });

  document.getElementById('topn').addEventListener('input', e => {
    state.topN = Math.max(3, Math.min(100, parseInt(e.target.value, 10) || 15));
    renderAll();
  });
  document.getElementById('exclude-noise').addEventListener('change', e => {
    state.excludeNoise = e.target.checked;
    state.allConcepts = computeAllConcepts(state.longRows);
    renderAll();
  });
  document.getElementById('trend-show-all').addEventListener('change', e => {
    state.trendShowAll = e.target.checked;
    renderAll();
  });

  // 文件上传
  const fileInput = document.getElementById('file-input');
  fileInput.addEventListener('change', async e => {
    const f = e.target.files[0];
    if (!f) return;
    await handleFile(f);
    // 重置以便重复选同一个文件也能触发
    e.target.value = '';
  });

  // 拖拽上传——用 dragover 控制遮罩显示（比 dragenter/leave 计数器稳定得多）
  const overlay = document.getElementById('drop-overlay');
  let dragTimer = null;
  document.addEventListener('dragover', e => {
    if (!e.dataTransfer || !Array.from(e.dataTransfer.types || []).includes('Files')) return;
    e.preventDefault();
    overlay.hidden = false;
    clearTimeout(dragTimer);
    dragTimer = setTimeout(() => { overlay.hidden = true; }, 120);
  });
  document.addEventListener('drop', async e => {
    if (!e.dataTransfer || !e.dataTransfer.files || e.dataTransfer.files.length === 0) return;
    e.preventDefault();
    overlay.hidden = true;
    clearTimeout(dragTimer);
    const f = e.dataTransfer.files[0];
    await handleFile(f);
  });

  // 示例与导出
  document.getElementById('btn-sample').addEventListener('click', loadSample);
  document.getElementById('btn-export').addEventListener('click', exportLongCSV);
}

// 统一的文件处理入口（点选 / 拖拽 共用）
async function handleFile(file) {
  console.log('[上传]', file.name, file.size, 'bytes', file.type);
  toast('正在解析', file.name, 'info', 1500);
  try {
    const wb = await loadWorkbook(file);
    const sheets = wb.SheetNames || [];
    if (sheets.length === 0) {
      toast('未找到任何工作表', '', 'warning', 5000);
      return;
    }
    // 多 sheet → 弹窗选择；单 sheet 直接用
    let sheetName;
    if (sheets.length > 1) {
      sheetName = await pickSheet(wb, file.name);
      if (!sheetName) { toast('已取消', '', 'info', 1500); return; }
    } else {
      sheetName = sheets[0];
    }
    const rows = sheetToRows(wb, sheetName);
    const parsed = parseRows(rows);
    if (!parsed || parsed.length === 0) {
      toast('解析完成但没有有效数据',
        `工作表「${sheetName}」中未找到「日期, 概念*热度」格式的行`, 'warning', 6000);
      return;
    }
    await loadData(parsed);
    toast('上传成功',
      `${file.name} · ${sheetName} · ${parsed.length} 个交易日`, 'success', 3000);
  } catch (err) {
    console.error('[解析失败]', err);
    toast('解析失败', err.message || String(err), 'error', 8000);
  }
}

// Sheet 选择弹窗——返回 Promise<string|null>
function pickSheet(wb, fileName) {
  return new Promise((resolve) => {
    const modal = document.getElementById('sheet-modal');
    const list = document.getElementById('sheet-list');
    const nameEl = document.getElementById('sheet-file-name');
    const btnOk = document.getElementById('sheet-confirm');
    const btnCancel = document.getElementById('sheet-cancel');
    const btnCancel2 = document.getElementById('sheet-cancel-2');
    const mask = modal.querySelector('.modal-mask');

    nameEl.textContent = `文件：${fileName} · 共 ${wb.SheetNames.length} 个工作表`;
    list.innerHTML = '';
    let active = wb.SheetNames[0];

    wb.SheetNames.forEach((name) => {
      // 预览行数（仅供参考，不起决定作用）
      let rowCount = 0;
      try {
        const ws = wb.Sheets[name];
        const ref = ws && ws['!ref'];
        if (ref) {
          const range = XLSX.utils.decode_range(ref);
          rowCount = range.e.r - range.s.r + 1;
        }
      } catch (_) { /* ignore */ }
      const li = document.createElement('li');
      if (name === active) li.classList.add('active');
      li.innerHTML = `<span class="label">${escapeHtml(name)}</span><span class="meta">${rowCount} 行</span>`;
      li.addEventListener('click', () => {
        active = name;
        [...list.children].forEach(x => x.classList.remove('active'));
        li.classList.add('active');
      });
      li.addEventListener('dblclick', () => done(active));
      list.appendChild(li);
    });

    function cleanup() {
      modal.hidden = true;
      btnOk.removeEventListener('click', onOk);
      btnCancel.removeEventListener('click', onCancel);
      btnCancel2.removeEventListener('click', onCancel);
      mask.removeEventListener('click', onCancel);
      document.removeEventListener('keydown', onKey);
    }
    function done(val) { cleanup(); resolve(val); }
    function onOk() { done(active); }
    function onCancel() { done(null); }
    function onKey(e) {
      if (e.key === 'Escape') onCancel();
      else if (e.key === 'Enter') onOk();
    }

    btnOk.addEventListener('click', onOk);
    btnCancel.addEventListener('click', onCancel);
    btnCancel2.addEventListener('click', onCancel);
    mask.addEventListener('click', onCancel);
    document.addEventListener('keydown', onKey);

    modal.hidden = false;
  });
}

// Toast 工具
function toast(title, msg, type = 'info', duration = 3000) {
  const stack = document.getElementById('toast-stack');
  if (!stack) return;
  const div = document.createElement('div');
  div.className = `toast ${type}`;
  div.innerHTML = `<div class="t-title">${escapeHtml(title)}</div><div class="t-msg">${escapeHtml(msg || '')}</div>`;
  stack.appendChild(div);
  setTimeout(() => {
    div.style.transition = 'opacity 0.25s, transform 0.25s';
    div.style.opacity = '0';
    div.style.transform = 'translateX(20px)';
    setTimeout(() => div.remove(), 260);
  }, duration);
  // 点击关闭
  div.addEventListener('click', () => div.remove());
}

// ===== 示例数据 =====
async function loadSample() {
  try {
    const res = await fetch('sample.csv');
    if (!res.ok) throw new Error('未找到示例文件 sample.csv（HTTP ' + res.status + '）');
    const buf = await res.arrayBuffer();
    const text = decodeText(new Uint8Array(buf));
    const wb = XLSX.read(text, { type: 'string' });
    const rows = sheetToRows(wb, wb.SheetNames[0]);
    const parsed = parseRows(rows);
    if (parsed.length === 0) throw new Error('示例文件解析为空');
    await loadData(parsed);
    toast('示例已加载', `${parsed.length} 个交易日`, 'success', 2500);
  } catch (err) {
    console.warn('[示例加载失败]', err);
    if (typeof toast === 'function') toast('示例加载失败', (err.message || '') + '\n请点击左上「上传」按钮选择本地文件', 'warning', 6000);
  }
}

// ===== 导出长表 CSV =====
function exportLongCSV() {
  if (state.longRows.length === 0) { alert('暂无数据可导出'); return; }
  const header = '日期,概念,热度\n';
  const body = state.longRows.map(r => `${r.date},${csvEscape(r.name)},${r.heat}`).join('\n');
  const blob = new Blob(['\ufeff' + header + body], { type: 'text/csv;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = '概念热度_长表.csv';
  document.body.appendChild(a); a.click(); a.remove();
  URL.revokeObjectURL(url);
}
function csvEscape(s) {
  if (/[",\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
  return s;
}
function escapeHtml(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function escapeAttr(s) { return escapeHtml(s); }

// ===== 启动 =====
bindEvents();
// 自动尝试加载示例
loadSample();
