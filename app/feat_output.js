/* ==================================================================
   feat_output.js —— 输出协作模块（B1 / B2 / B3 / B4 / A9）
   仅以追加方式挂载，不改动 app.js；全部复用全局符号：
     DB, App, openModal, toast, persist, renderAll, esc(本地兜底),
     window.allTables(), window.findTable(id), DB.settings.webhook
   挂载点：
     - 包装 window.renderSidebar：侧栏追加「📤 导出/报告」导航项
     - 包装 window.renderAll：渲染后给图表卡片补「⬇ PNG」按钮、
       在向导类型下拉登记 A9 新图表类型
   ================================================================== */
(() => {
  'use strict';
  try {
    /* ---------- 全局兜底（这些符号在 app.js 均为全局，这里仅做防御） ---------- */
    const $ = id => document.getElementById(id);
    const esc = (typeof window.esc === 'function')
      ? window.esc
      : s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const num = v => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
    const NF = v => Number((Math.round(v * 10) / 10).toFixed(1));
    const byId = (arr, id) => (arr || []).find(x => x.id === id);
    const allTables = () => (typeof window.allTables === 'function') ? window.allTables() : (DB && DB.pool || []);
    const findTable = id => (typeof window.findTable === 'function') ? window.findTable(id) : byId(DB && DB.pool, id);
    const nowStr = ts => { const d = ts ? new Date(ts) : new Date(); return d.toLocaleString('zh-CN', { hour12: false }); };
    const fmtDate = () => new Date().toISOString().slice(0, 10);

    /* ---------- 导出兜底：优先全局 DL/_DW_EXT._download，否则自建 Blob ---------- */
    function dl(name, content, type) {
      try {
        if (window._DW_EXT && typeof window._DW_EXT._download === 'function') { window._DW_EXT._download(name, content, type); return; }
      } catch (e) { /* fall through */ }
      const blob = new Blob([content], { type: type || 'text/plain;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob); a.download = name;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    }

    function ensureSettings() {
      if (!DB.settings) DB.settings = {};
      if (!Array.isArray(DB.settings.cronJobs)) DB.settings.cronJobs = [];
    }

    /* ==================================================================
       A9：新图表类型登记 + 自带 SVG 渲染
       类型：stacked 堆叠柱 / combo 双轴组合(柱+线) / heatmap 热力图
             waterfall 瀑布图 / gantt 甘特图
       说明：现有卡片渲染走 app.js 内部 chartSVG（非全局），本模块无法
       直接改它；因此本模块在向导类型列表登记这些类型，并在卡片上
       用本模块自带的 SVG 渲染函数兜底渲染（替换卡片内既有 svg）。
       若取数失败则显示占位说明，不抛错。
       ================================================================== */
    const A9_TYPES = {
      stacked: '堆叠柱图',
      combo: '组合图(柱+线)',
      heatmap: '热力图',
      waterfall: '瀑布图',
      gantt: '甘特图'
    };
    const PALETTE = ['#6d8cff', '#ff6b8a', '#3ddc97', '#ffb84d', '#9b6dff', '#22d3ee', '#ec4899', '#94a3b8'];
    const AGGFN = {
      sum: a => a.reduce((x, y) => x + y, 0),
      avg: a => a.length ? a.reduce((x, y) => x + y, 0) / a.length : 0,
      count: a => a.length,
      max: a => a.length ? Math.max(...a) : 0,
      min: a => a.length ? Math.min(...a) : 0
    };

    /* 复刻配置聚合：返回 {labels, series:[{name,vals}], t, bad} */
    function a9SeriesData(c) {
      const t = findTable(c.tableId);
      if (!t || !t.fields.length) return { t: null, labels: [], series: [], bad: ['数据源表已删除或没有字段'] };
      const xf = c.xField && t.fields.find(f => f.id === c.xField) ? c.xField : null;
      const gf = c.groupBy && t.fields.find(f => f.id === c.groupBy) ? c.groupBy : null;
      let measures = (c.measures || []).filter(m => t.fields.find(f => f.id === m.fieldId));
      if (!measures.length && c.fieldId && t.fields.find(f => f.id === c.fieldId)) measures = [{ fieldId: c.fieldId, agg: 'sum' }];
      const bad = [];
      if (!xf) bad.push('X 轴字段已失效');
      if (!measures.length) bad.push('Y 指标字段已失效');
      if (bad.length) return { t, labels: [], series: [], bad };
      let recs = t.records.filter(r => (c.filters || []).every(fl => {
        if (!fl.fieldId || fl.op === 'all') return true;
        const v = r.cells[fl.fieldId], s = String(v == null ? '' : v), n = Number(v);
        if (fl.op === 'eq') return s === String(fl.val);
        if (fl.op === 'neq') return s !== String(fl.val);
        if (fl.op === 'contains') return s.includes(String(fl.val));
        if (fl.op === 'gt') return Number.isFinite(n) && n > num(fl.val);
        if (fl.op === 'lt') return Number.isFinite(n) && n < num(fl.val);
        if (fl.op === 'empty') return s.trim() === '';
        if (fl.op === 'notempty') return s.trim() !== '';
        return true;
      }));
      const uniq = a => [...new Set(a)];
      let labels, gkeys;
      if (gf) {
        labels = uniq(recs.map(r => String(r.cells[xf] ?? '(空)'))).slice(0, 12);
        gkeys = uniq(recs.map(r => String(r.cells[gf] ?? '(空)'))).slice(0, 8);
      } else {
        labels = uniq(recs.map(r => String(r.cells[xf] ?? '(空)'))).slice(0, 12); gkeys = [''];
      }
      const series = [];
      measures.forEach(m => {
        if (gf) {
          gkeys.forEach(g => {
            const vals = labels.map(x => {
              const cellset = recs.filter(r => String(r.cells[xf] ?? '(空)') === x && String(r.cells[gf] ?? '(空)') === g);
              if (m.agg === 'count') return cellset.length;
              const nums = cellset.map(r => Number(r.cells[m.fieldId])).filter(Number.isFinite);
              return AGGFN[m.agg] ? AGGFN[m.agg](nums) : 0;
            });
            series.push({ name: (t.fields.find(f => f.id === m.fieldId) || {}).name + ' · ' + g, vals });
          });
        } else {
          const vals = labels.map(x => {
            const cellset = recs.filter(r => String(r.cells[xf] ?? '(空)') === x);
            if (m.agg === 'count') return cellset.length;
            const nums = cellset.map(r => Number(r.cells[m.fieldId])).filter(Number.isFinite);
            return AGGFN[m.agg] ? AGGFN[m.agg](nums) : 0;
          });
          series.push({ name: (t.fields.find(f => f.id === m.fieldId) || {}).name, vals });
        }
      });
      return { t, labels, series, bad };
    }

    /* ---- 五种自带 SVG 渲染，返回 svg 字符串 ---- */
    function a9Render(c) {
      const d = a9SeriesData(c);
      const W = 620, H = 260, pad = 44;
      const type = c.type;
      if (d.bad && d.bad.length) return `<div class="hint">⚠ ${esc(d.bad.join('；'))}，请重新编辑图表。</div>`;
      const { labels, series } = d;
      if (!labels.length || !series.length) return `<div class="hint">没有可展示的数据，试试调整筛选或指标。</div>`;
      const all = series.flatMap(s => s.vals);
      const max = Math.max(1e-9, ...all.map(Math.abs));
      const min = Math.min(0, ...all);
      const color = i => PALETTE[i % PALETTE.length];
      const N = labels.length, S = series.length;
      let body = '';

      if (type === 'stacked') {
        const gw = (W - pad * 2) / Math.max(1, N), bw = gw * 0.56;
        body = `<line x1="${pad}" y1="${H - pad}" x2="${W - pad}" y2="${H - pad}" stroke="#d8dee9"/>`;
        labels.forEach((lb, i) => {
          let cum = 0;
          series.forEach((s, j) => {
            const v = s.vals[i] || 0, h = Math.abs(v) / (max - min) * (H - pad * 2);
            const y = H - pad - (cum / (max - min)) * (H - pad * 2) - h;
            body += `<rect x="${NF(pad + i * gw + (gw - bw) / 2)}" y="${NF(y)}" width="${NF(bw)}" height="${NF(Math.max(1, h))}" fill="${color(j)}" rx="2" opacity=".9"><title>${esc(s.name)} · ${esc(lb)}: ${NF(v)}</title></rect>`;
            cum += v;
          });
          body += `<text x="${NF(pad + i * gw + gw / 2)}" y="${H - pad + 15}" font-size="10" fill="#94a3b8" text-anchor="middle">${esc(lb.slice(0, 4))}</text>`;
        });
      } else if (type === 'combo') {
        // 第一系列画柱，后续系列画线（双轴：柱用左轴，线用右轴，按各自最大值归一）
        const gw = (W - pad * 2) / Math.max(1, N), bw = gw * 0.4;
        const barMax = Math.max(1e-9, ...series[0].vals.map(Math.abs));
        const lineMax = Math.max(1e-9, ...series.slice(1).flatMap(s => s.vals).map(Math.abs));
        body = `<line x1="${pad}" y1="${H - pad}" x2="${W - pad}" y2="${H - pad}" stroke="#d8dee9"/>`;
        series[0].vals.forEach((v, i) => {
          const h = Math.abs(v) / barMax * (H - pad * 2);
          body += `<rect x="${NF(pad + i * gw + (gw - bw) / 2)}" y="${NF(H - pad - h)}" width="${NF(bw)}" height="${NF(Math.max(1, h))}" fill="${color(0)}" rx="2" opacity=".85"><title>${esc(series[0].name)} · ${esc(labels[i])}: ${NF(v)}</title></rect>`;
        });
        series.slice(1).forEach((s, j) => {
          const step = (W - pad * 2) / Math.max(1, N - 1 || 1);
          const pts = s.vals.map((v, i) => `${NF(pad + i * step)},${NF(H - pad - Math.abs(v) / lineMax * (H - pad * 2))}`).join(' ');
          body += `<polyline points="${pts}" fill="none" stroke="${color(j + 1)}" stroke-width="2.4" stroke-linejoin="round"/>`;
          s.vals.forEach((v, i) => {
            const x = pad + i * step, y = H - pad - Math.abs(v) / lineMax * (H - pad * 2);
            body += `<circle cx="${NF(x)}" cy="${NF(y)}" r="3.2" fill="#fff" stroke="${color(j + 1)}" stroke-width="2"><title>${esc(s.name)} · ${esc(labels[i])}: ${NF(v)}</title></circle>`;
          });
        });
        labels.forEach((lb, i) => { body += `<text x="${NF(pad + i * gw + gw / 2)}" y="${H - pad + 15}" font-size="10" fill="#94a3b8" text-anchor="middle">${esc(lb.slice(0, 4))}</text>`; });
      } else if (type === 'heatmap') {
        const rows = labels, cols = series.map(s => s.name);
        const cw = (W - pad * 2) / Math.max(1, cols.length), rh = (H - pad * 2) / Math.max(1, rows.length);
        const vals = series.flatMap(s => s.vals);
        const hmax = Math.max(1e-9, ...vals.map(Math.abs));
        rows.forEach((lb, i) => {
          body += `<text x="${pad - 6}" y="${NF(pad + i * rh + rh / 2 + 3)}" font-size="10" fill="#94a3b8" text-anchor="end">${esc(lb.slice(0, 5))}</text>`;
          series.forEach((s, j) => {
            const v = s.vals[i] || 0, op = 0.18 + 0.72 * Math.abs(v) / hmax;
            body += `<rect x="${NF(pad + j * cw)}" y="${NF(pad + i * rh)}" width="${NF(cw - 3)}" height="${NF(rh - 3)}" fill="${color(j)}" opacity="${NF(op)}" rx="3"><title>${esc(lb)} · ${esc(s.name)}: ${NF(v)}</title></rect>`;
          });
        });
        cols.forEach((cn, j) => { body += `<text x="${NF(pad + j * cw + cw / 2)}" y="${H - pad + 15}" font-size="9" fill="#94a3b8" text-anchor="middle">${esc(cn.slice(0, 4))}</text>`; });
      } else if (type === 'waterfall') {
        // 以第一个系列逐根累计：上浮绿 / 下浮红，末根为合计
        const vals = series[0].vals;
        const gw = (W - pad * 2) / Math.max(1, N), bw = gw * 0.56;
        const cum = [0];
        vals.forEach((v, i) => cum.push(cum[i] + v));
        const total = cum[cum.length - 1];
        const lo = Math.min(0, ...cum), hi = Math.max(1e-9, ...cum);
        const scale = (H - pad * 2) / (hi - lo);
        const yOf = v => H - pad - (v - lo) * scale;
        body = `<line x1="${pad}" y1="${H - pad}" x2="${W - pad}" y2="${H - pad}" stroke="#d8dee9"/>`;
        vals.forEach((v, i) => {
          const start = cum[i], end = cum[i + 1];
          const top = Math.min(start, end), bot = Math.max(start, end);
          const col = v >= 0 ? '#3ddc97' : '#ff6b8a';
          body += `<rect x="${NF(pad + i * gw + (gw - bw) / 2)}" y="${NF(yOf(bot))}" width="${NF(bw)}" height="${NF(Math.max(1, (bot - start) * scale))}" fill="${col}" rx="2" opacity=".9"><title>${esc(labels[i])}: ${NF(v)}</title></rect>`;
          body += `<text x="${NF(pad + i * gw + gw / 2)}" y="${H - pad + 15}" font-size="10" fill="#94a3b8" text-anchor="middle">${esc(labels[i].slice(0, 4))}</text>`;
        });
        // 合计柱
        const tx = pad + N * gw + (gw - bw) / 2;
        body += `<rect x="${NF(tx)}" y="${NF(yOf(total))}" width="${NF(bw)}" height="${NF(Math.max(1, total * scale))}" fill="#6d8cff" rx="2" opacity=".9"><title>合计: ${NF(total)}</title></rect>`;
        body += `<text x="${NF(tx + bw / 2)}" y="${H - pad + 15}" font-size="10" fill="#94a3b8" text-anchor="middle">合计</text>`;
      } else if (type === 'gantt') {
        // 甘特：X 轴为分类标签（任务名），每条系列作为一条泳道；
        // 条形长度按该系列在该任务的值占最大值比例绘制（数据无起止日期时的尽力呈现）。
        const laneH = (H - pad * 2) / Math.max(1, S);
        body = `<line x1="${pad}" y1="${H - pad}" x2="${W - pad}" y2="${H - pad}" stroke="#d8dee9"/>`;
        series.forEach((s, j) => {
          body += `<text x="${pad - 6}" y="${NF(pad + j * laneH + laneH / 2 + 3)}" font-size="10" fill="#94a3b8" text-anchor="end">${esc(s.name.slice(0, 5))}</text>`;
          s.vals.forEach((v, i) => {
            const w = Math.abs(v) / max * (W - pad * 2 - 120);
            const y = pad + j * laneH + laneH * 0.22;
            body += `<rect x="${pad + 60}" y="${NF(y)}" width="${NF(Math.max(2, w))}" height="${NF(laneH * 0.56)}" fill="${color(j)}" rx="3" opacity=".85"><title>${esc(s.name)} · ${esc(labels[i])}: ${NF(v)}</title></rect>`;
          });
        });
        labels.forEach((lb, i) => { body += `<text x="${NF(pad + 60 + i * ((W - pad * 2 - 120) / Math.max(1, N)))}" y="${H - pad + 15}" font-size="9" fill="#94a3b8" text-anchor="middle">${esc(lb.slice(0, 4))}</text>`; });
      }

      const legend = `<div class="chart-legend">${series.slice(0, 8).map((s, i) => `<span><i style="background:${color(i)}"></i>${esc(s.name)}</span>`).join('')}</div>`;
      return `<svg viewBox="0 0 ${W} ${H}">${body}</svg>${legend}`;
    }

    /* 把卡片内属于 A9 类型的 svg 替换为本模块渲染结果 */
    function a9PatchCards() {
      try {
        if (!DB || !DB.charts) return;
        // 卡片标题里带图表名，按名称+类型匹配卡片容器
        document.querySelectorAll('.chart-card').forEach(card => {
          const h4 = card.querySelector('h4'); if (!h4) return;
          const name = h4.textContent.replace(/\s+/g, ' ').trim();
          const c = DB.charts.find(x => name.startsWith(x.name) && A9_TYPES[x.type]);
          if (!c) return;
          const oldSvg = card.querySelector('svg');
          const html = a9Render(c);
          if (oldSvg) {
            const wrap = document.createElement('div'); wrap.innerHTML = html;
            const newSvg = wrap.querySelector('svg');
            if (newSvg) { oldSvg.replaceWith(newSvg); return; }
            const hint = wrap.querySelector('.hint');
            if (hint) oldSvg.replaceWith(hint);
          } else {
            const foot = card.querySelector('.chart-foot');
            const wrap = document.createElement('div'); wrap.innerHTML = html;
            if (foot) card.insertBefore(wrap.firstChild, foot); else card.appendChild(wrap.firstChild);
          }
        });
      } catch (e) { console.warn('[feat_output] A9 patch failed:', e); }
    }

    /* ==================================================================
       B1a：图表导出 PNG —— 卡片内现有 SVG 序列化 → canvas → toDataURL
       ================================================================== */
    function exportChartPNG(chartId) {
      try {
        const c = byId(DB.charts, chartId);
        // 找到卡片：标题含图表名的 .chart-card
        let card = null;
        document.querySelectorAll('.chart-card').forEach(el => {
          const h4 = el.querySelector('h4');
          if (h4 && c && h4.textContent.startsWith(c.name)) card = el;
        });
        const svg = card ? card.querySelector('svg') : null;
        if (!svg) return toast('当前图表没有可导出的图形（可能是占位提示）', 'err');

        const clone = svg.cloneNode(true);
        const vb = svg.getAttribute('viewBox');
        let W = 620, H = 260;
        if (vb) { const p = vb.split(/\s+/); if (p.length === 4) { W = +p[2] || W; H = +p[3] || H; } }
        clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
        clone.setAttribute('width', W); clone.setAttribute('height', H);
        const xml = new XMLSerializer().serializeToString(clone);
        const blob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const img = new Image();
        img.onload = () => {
          const scale = 2; // 高清导出
          const cv = document.createElement('canvas');
          cv.width = W * scale; cv.height = H * scale;
          const ctx = cv.getContext('2d');
          ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, cv.width, cv.height);
          ctx.scale(scale, scale);
          ctx.drawImage(img, 0, 0, W, H);
          URL.revokeObjectURL(url);
          cv.toBlob(b => {
            if (!b) return toast('PNG 生成失败', 'err');
            const a = document.createElement('a');
            a.href = URL.createObjectURL(b);
            a.download = (c ? c.name : '图表').replace(/[\\/:*?"<>|]/g, '_') + '.png';
            document.body.appendChild(a); a.click(); document.body.removeChild(a);
            setTimeout(() => URL.revokeObjectURL(a.href), 1000);
            toast('PNG 已导出 ✓');
          }, 'image/png');
        };
        img.onerror = () => { URL.revokeObjectURL(url); toast('图形解析失败，无法导出 PNG', 'err'); };
        img.src = url;
      } catch (e) { toast('PNG 导出失败：' + (e.message || e), 'err'); }
    }

    /* ---------- 给图表卡片补「⬇ PNG」按钮 ---------- */
    function patchChartButtons() {
      try {
        if (!DB || !DB.charts) return;
        DB.charts.forEach(c => {
          let card = null;
          document.querySelectorAll('.chart-card').forEach(el => {
            const h4 = el.querySelector('h4');
            if (h4 && h4.textContent.startsWith(c.name)) card = el;
          });
          if (!card) return;
          const foot = card.querySelector('.chart-foot');
          if (!foot || foot.querySelector('[data-png-btn]')) return;
          const b = document.createElement('button');
          b.className = 'btn sm'; b.setAttribute('data-png-btn', '1');
          b.textContent = '⬇ PNG'; b.title = '导出当前图表为 PNG';
          b.onclick = () => exportChartPNG(c.id);
          foot.insertBefore(b, foot.firstChild);
        });
      } catch (e) { console.warn('[feat_output] PNG button patch failed:', e); }
    }

    /* ---------- A9：向导类型下拉登记新类型 ---------- */
    function patchWizardTypes() {
      try {
        const sel = $('wzType'); if (!sel) return;
        Object.entries(A9_TYPES).forEach(([v, n]) => {
          if (!Array.from(sel.options).some(o => o.value === v)) {
            const op = document.createElement('option'); op.value = v; op.textContent = n;
            sel.appendChild(op);
          }
        });
      } catch (e) { }
    }

    /* ==================================================================
       B1b：结果表 → 可打印 HTML / PDF（独立打印窗口）
       ================================================================== */
    function tableHTML(t) {
      const head = t.fields.map(f => f.name);
      const rows = t.records.map(r => t.fields.map(f => String(r.cells[f.id] == null ? '' : r.cells[f.id])));
      const th = head.map(h => `<th>${esc(h)}</th>`).join('');
      const trs = rows.map(r => `<tr>${r.map(x => `<td>${esc(x)}</td>`).join('')}</tr>`).join('');
      return `<table><thead><tr>${th}</tr></thead><tbody>${trs}</tbody></table>`;
    }

    function openPrintWindow(title, innerBody) {
      const win = window.open('', '_blank', 'width=960,height=720');
      if (!win) return toast('浏览器拦截了打印窗口，请允许弹出窗口', 'err');
      win.document.write(`<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8"><title>${esc(title)}</title>
        <style>
          body{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;color:#1f2937;margin:28px}
          h1{font-size:20px;margin:0 0 6px} .meta{color:#6b7280;font-size:12px;margin-bottom:18px}
          table{border-collapse:collapse;width:100%;font-size:12px}
          th,td{border:1px solid #d1d5db;padding:6px 10px;text-align:left;white-space:nowrap}
          th{background:#f3f4f6} tr:nth-child(even) td{background:#fafafa}
          .rep-block{margin-bottom:22px} .rep-kpis{display:flex;gap:16px;flex-wrap:wrap}
          .rep-kpi{border:1px solid #e5e7eb;border-radius:10px;padding:12px 18px;min-width:150px}
          .rep-kpi .v{font-size:22px;font-weight:700} .rep-kpi .d{font-size:12px;color:#6b7280;margin-top:4px}
          .rep-chart-placeholder{border:1px dashed #cbd5e1;border-radius:10px;padding:26px;text-align:center;color:#94a3b8}
          .rep-concl{line-height:1.8}
          @media print{body{margin:10mm}.noprint{display:none}th,td{white-space:normal}}
        </style></head><body>${innerBody}
        <div class="noprint" style="margin-top:24px">
          <button class="btn" onclick="window.print()" style="padding:8px 16px;border:1px solid #d1d5db;border-radius:8px;cursor:pointer">🖨 打印 / 另存为 PDF</button>
        </div>
        <script>window.onload=function(){/* 等待排版 */};<\/script></body></html>`);
      win.document.close();
      try { win.focus(); } catch (e) { }
    }

    function printTable(tableId) {
      const t = findTable(tableId);
      if (!t) return toast('找不到这张表', 'err');
      const body = `<h1>${esc(t.name)}</h1><div class="meta">共 ${t.records.length} 行 · ${t.fields.length} 列 · 导出于 ${nowStr()}</div>${tableHTML(t)}`;
      openPrintWindow(t.name, body);
      toast('已打开打印窗口，可在其中打印或另存 PDF');
    }

    /* ==================================================================
       B4：数据字典导出 CSV（字段名,类型,含义,来源,示例值；BOM 头）
       ================================================================== */
    function csvCell(v) {
      const s = String(v == null ? '' : v);
      return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }
    function exportDictCSV(tableId) {
      const t = findTable(tableId);
      if (!t) return toast('找不到这张表', 'err');
      const head = ['字段名', '类型', '含义', '来源', '示例值'];
      const lines = [head.map(csvCell).join(',')];
      t.fields.forEach(f => {
        // 首条非空示例值
        let sample = '';
        for (const r of t.records) { const v = r.cells[f.id]; if (v != null && String(v).trim() !== '') { sample = String(v); break; } }
        const typeName = f.type === 'number' ? '数字' : f.type === 'date' ? '日期' : '文本';
        const meaning = (t._meta && t._meta[f.id] && t._meta[f.id].desc) || '';
        lines.push([f.name, typeName, meaning, t.name + '（手动可填）', sample].map(csvCell).join(','));
      });
      dl('数据字典_' + t.name + '_' + fmtDate() + '.csv', '\ufeff' + lines.join('\n'), 'text/csv;charset=utf-8');
      toast('数据字典 CSV 已导出 ✓');
    }

    /* ---------- 表选择下拉 ---------- */
    function tableSelect(id, selId) {
      const ts = allTables();
      if (!ts.length) return '<div class="hint">数据池暂无表（含清洗结果表）</div>';
      return `<select id="${id}">${ts.map(t => `<option value="${t.id}" ${t.id === selId ? 'selected' : ''}>${esc(t.name)}（${t.records.length} 行）</option>`).join('')}</select>`;
    }

    /* ==================================================================
       B2：报告模板（可填骨架 → 可打印 HTML，不存后端）
       ================================================================== */
    function openReportTemplate() {
      const body = `
        <div class="field"><label>报告标题</label><input id="rpTitle" placeholder="如：11 月经营数据周报"></div>
        <div class="field"><label>KPI 指标（一行一个：指标名｜数值｜说明）</label>
          <div id="rpKpis">
            <div class="cfg-row" data-kind="k"><input class="k-name" placeholder="指标名，如销售额"><input class="k-val" placeholder="数值，如 128 万"><input class="k-desc" placeholder="说明，如环比 +12%"></div>
          </div>
          <button class="btn sm" style="margin-top:6px" onclick="App.rpAddKpi()">＋ 加 KPI</button>
        </div>
        <div class="field"><label>图表 / 数据占位（说明要贴哪张图、哪个表）</label>
          <textarea id="rpChart" rows="3" placeholder="如：附「各城市销售额」柱状图、漏斗转化表……"></textarea></div>
        <div class="field"><label>结论段</label>
          <textarea id="rpConcl" rows="4" placeholder="总结主要发现、风险与下一步建议……"></textarea></div>
        <div class="hint">报告只在本机浏览器里生成，不保存到后端；填好后可导出为可打印 HTML（打印 / 另存 PDF）。</div>`;
      openModal('📝 报告模板', body,
        `<button class="btn" onclick="App.closeModal()">取消</button>
         <button class="btn primary" onclick="App.rpExport()">🖨 导出可打印报告</button>`);
    }
    App.rpAddKpi = function () {
      const box = $('rpKpis');
      const row = document.createElement('div');
      row.className = 'cfg-row'; row.setAttribute('data-kind', 'k');
      row.innerHTML = `<input class="k-name" placeholder="指标名"><input class="k-val" placeholder="数值"><input class="k-desc" placeholder="说明"><span class="mini-ic del" onclick="this.parentNode.remove()">✕</span>`;
      box.appendChild(row);
    };
    App.rpExport = function () {
      const title = ($('rpTitle').value || '').trim() || '数据分析报告';
      const kpis = Array.from(document.querySelectorAll('#rpKpis .cfg-row')).map(r => ({
        name: r.querySelector('.k-name').value.trim(),
        val: r.querySelector('.k-val').value.trim(),
        desc: r.querySelector('.k-desc').value.trim()
      })).filter(k => k.name || k.val);
      const chart = ($('rpChart').value || '').trim();
      const concl = ($('rpConcl').value || '').trim();
      const kpiHtml = kpis.length
        ? `<div class="rep-kpis">${kpis.map(k => `<div class="rep-kpi"><div class="v">${esc(k.val || '—')}</div><div class="d">${esc(k.name)}${k.desc ? ' · ' + esc(k.desc) : ''}</div></div>`).join('')}</div>`
        : '';
      const chartHtml = chart ? `<div class="rep-block"><div class="rep-chart-placeholder">📊 图表 / 数据占位：${esc(chart)}</div></div>` : '';
      const conclHtml = concl ? `<div class="rep-block rep-concl"><h3>结论</h3><div>${esc(concl).replace(/\n/g, '<br>')}</div></div>` : '';
      const body = `<h1>${esc(title)}</h1><div class="meta">生成于 ${nowStr()} · 本机报告（未上传后端）</div>
        <div class="rep-block">${kpiHtml}</div>${chartHtml}${conclHtml}`;
      openPrintWindow(title, body);
      toast('报告已打开打印窗口');
    };

    /* ==================================================================
       B3：Webhook 定时任务
       存储：DB.settings.cronJobs = [{id, every:'m'|'h', n, tableId, msg, last}]
       调度：setInterval 每分钟检查；到点 fetch POST（钉钉机器人 JSON 风格），
       失败 toast 不中断。邮件无 SMTP，不做（在弹窗注明）。
       ================================================================== */
    function ensureCron() { ensureSettings(); if (!Array.isArray(DB.settings.cronJobs)) DB.settings.cronJobs = []; }

    function openCronJobs() {
      ensureCron();
      const jobs = DB.settings.cronJobs;
      const jobRows = jobs.map(j => {
        const t = findTable(j.tableId);
        const everyTxt = j.every === 'h' ? `每 ${j.n} 小时` : `每 ${j.n} 分钟`;
        return `<div class="cfg-row" data-job="${j.id}">
          <span style="flex:1">${esc(everyTxt)} · ${esc(t ? t.name : '表已删除')} · ${esc(j.msg || '表名+行数+更新时间')}</span>
          <span style="color:#94a3b8;font-size:11px">${j.last ? nowStr(j.last) : '未推送'}</span>
          <span class="mini-ic del" onclick="App.cronDel('${j.id}')">✕</span>
        </div>`;
      }).join('') || '<div class="hint">还没有定时任务。</div>';

      const body = `
        <div class="field"><label>推送间隔（cron 式：按分钟 m / 按小时 h）</label>
          <select id="cjEvery"><option value="m">每 N 分钟</option><option value="h">每 N 小时</option></select>
          <input id="cjN" type="number" min="1" step="1" value="30" style="max-width:110px">
          <div class="hint" style="margin-top:4px">示例：m:30 = 每 30 分钟；h:2 = 每 2 小时。浏览器页面需保持打开。</div></div>
        <div class="field"><label>要推送的数据表</label>${tableSelect('cjTable')}</div>
        <div class="field"><label>消息模板（可选，留空用默认：表名 + 行数 + 更新时间）</label>
          <input id="cjMsg" placeholder="如：【周报】{{表名}} 当前 {{行数}} 行，请关注。"></div>
        <div id="cjList" style="margin-top:14px">${jobRows}</div>
        <div class="hint">消息以 JSON POST 到「通知设置」里配置的 Webhook（钉钉机器人风格：{msgtype:'text',text:{content}}）。失败会提示但不影响其它任务。<br>邮件需要 SMTP 服务，本环境不提供，暂不支持邮件推送。</div>`;
      openModal('⏰ 定时任务', body,
        `<button class="btn" onclick="App.closeModal()">关闭</button>
         <button class="btn primary" onclick="App.cronAdd()">＋ 添加任务</button>`);
    }

    App.cronAdd = function () {
      ensureCron();
      const every = $('cjEvery').value;
      const n = Math.max(1, parseInt($('cjN').value, 10) || 1);
      const tableId = $('cjTable') ? $('cjTable').value : '';
      const msg = ($('cjMsg').value || '').trim();
      if (!tableId) return toast('请选择数据表', 'err');
      DB.settings.cronJobs.push({ id: 'cj_' + Math.random().toString(36).slice(2, 9), every, n, tableId, msg, last: 0 });
      persist(); closeModal(); openCronJobs(); toast('定时任务已添加 ✓');
    };
    App.cronDel = function (id) {
      ensureCron();
      DB.settings.cronJobs = DB.settings.cronJobs.filter(j => j.id !== id);
      persist(); openCronJobs(); toast('已删除任务');
    };

    function buildCronMessage(j) {
      const t = findTable(j.tableId);
      const name = t ? t.name : '（表已删除）';
      const rows = t ? t.records.length : 0;
      const upd = t && t._source && t._source.at ? new Date(t._source.at).toLocaleString('zh-CN', { hour12: false }) : nowStr();
      let msg = j.msg || '📊 {{表名}}：当前 {{行数}} 行，更新时间 {{时间}}';
      msg = msg.replace(/\{\{表名\}\}/g, name).replace(/\{\{行数\}\}/g, rows).replace(/\{\{时间\}\}/g, upd);
      return msg;
    }

    function cronCheck() {
      try {
        ensureCron();
        if (!DB.settings.webhook) return;
        const now = Date.now();
        DB.settings.cronJobs.forEach(j => {
          const interval = (j.every === 'h' ? 3600 : 60) * 1000 * (Number(j.n) || 1);
          if (j.last && now - j.last < interval) return;
          j.last = now;
          const content = buildCronMessage(j);
          fetch(DB.settings.webhook, {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ msgtype: 'text', text: { content } })
          }).then(r => { if (!r.ok) toast('定时推送返回异常：' + r.status, 'err'); }).catch(() => toast('定时推送失败（可能跨域限制）', 'err'));
        });
      } catch (e) { console.warn('[feat_output] cron check failed:', e); }
    }
    // 每分钟检查一次；初始延迟 30s，避免打开页面瞬间集中推送
    setInterval(cronCheck, 60 * 1000);
    setTimeout(cronCheck, 30 * 1000);

    /* ==================================================================
       导出/报告 主面板（侧栏导航项打开）
       ================================================================== */
    function openExportPanel() {
      const ts = allTables();
      const body = `
        <div class="side-title" style="margin-bottom:10px">📤 导出 / 报告 / 定时推送</div>
        <div class="field"><label>① 选择数据表</label>${tableSelect('exTable')}</div>
        <div style="display:flex;gap:10px;flex-wrap:wrap;margin:12px 0">
          <button class="btn sm primary" onclick="App.exPrintTable()">🖨 打印 / PDF（结果表 HTML）</button>
          <button class="btn sm" onclick="App.exDictCSV()">🧾 导出数据字典 CSV</button>
        </div>
        <div style="display:flex;gap:10px;flex-wrap:wrap;margin:12px 0">
          <button class="btn sm" onclick="App.openReportTemplate()">📝 新建报告模板</button>
          <button class="btn sm" onclick="App.setupWebhook()">🔔 通知设置（Webhook 网址）</button>
          <button class="btn sm" onclick="App.openCronJobs()">⏰ 定时任务推送</button>
        </div>
        <div class="hint">图表 PNG：进入「图表视图」，每张卡片底部有「⬇ PNG」按钮。<br>数据字典 CSV 含：字段名 / 类型 / 含义 / 来源 / 示例值，带 BOM 头可直接用 Excel 打开。<br>邮件推送需 SMTP，本环境不提供；定时任务依赖 Webhook。</div>`;
      openModal('导出 / 报告', body, `<button class="btn" onclick="App.closeModal()">关闭</button>`);
    }

    App.exPrintTable = function () { const t = $('exTable'); if (t) printTable(t.value); };
    App.exDictCSV = function () { const t = $('exTable'); if (t) exportDictCSV(t.value); };
    App.openReportTemplate = openReportTemplate;
    App.openCronJobs = openCronJobs;
    App.openExportPanel = openExportPanel;
    App.exportChartPNG = exportChartPNG;

    /* ==================================================================
       挂载：包装 renderSidebar 追加导航项；包装 renderAll 补按钮/类型/A9
       ================================================================== */
    // 1) 侧栏：在「通知设置」条目后插入导出/报告项（兜底插到末尾）
    const prevSide = window.renderSidebar;
    window.renderSidebar = function () {
      try { prevSide && prevSide(); } catch (e) { }
      try {
        const el = $('sidebar'); if (!el) return;
        if (el.querySelector('[data-feat-export]')) return;
        const item = document.createElement('div');
        item.className = 'nav-item'; item.setAttribute('data-feat-export', '1');
        item.innerHTML = '<span class="ic">📤</span>导出/报告';
        item.onclick = () => App.openExportPanel();
        const anchor = Array.from(el.querySelectorAll('.nav-item')).find(n => n.textContent.includes('通知设置'));
        if (anchor) anchor.insertAdjacentElement('afterend', item);
        else el.insertAdjacentElement('beforeend', item);
      } catch (e) { console.warn('[feat_output] sidebar patch failed:', e); }
    };

    // 2) 渲染后：补 PNG 按钮 + A9 卡片渲染 + 向导类型登记
    const prevAll = window.renderAll;
    window.renderAll = function () {
      let r; try { r = prevAll && prevAll.apply(this, arguments); } catch (e) { }
      try { patchChartButtons(); a9PatchCards(); patchWizardTypes(); } catch (e) { }
      return r;
    };

    // 3) 包装图表向导：打开后把 A9 新类型补进 wzType 下拉
    const prevWizard = App.chartWizard;
    App.chartWizard = function () {
      try { prevWizard && prevWizard.apply(this, arguments); } catch (e) { }
      try { patchWizardTypes(); } catch (e) { }
    };
    // 兜底：无论向导从哪个入口打开，监听 wzType 出现即补类型
    const _mo = new MutationObserver(() => { try { patchWizardTypes(); } catch (e) { } });
    _mo.observe(document.body, { childList: true, subtree: true });

    // 4) 通知设置弹窗旁加「定时任务」入口（包装 setupWebhook，打开后补按钮）
    const prevSetupWh = App.setupWebhook;
    App.setupWebhook = function () {
      try { prevSetupWh && prevSetupWh.apply(this, arguments); } catch (e) { }
      try {
        const foot = $('modalFoot'); if (!foot) return;
        if (foot.querySelector('[data-cron-entry]')) return;
        const b = document.createElement('button');
        b.className = 'btn sm'; b.setAttribute('data-cron-entry', '1');
        b.textContent = '⏰ 定时任务'; b.onclick = () => App.openCronJobs();
        foot.insertBefore(b, foot.firstChild);
      } catch (e) { }
    };

    // 4) 若向导在模块挂载前已打开，延迟补一次类型
    setTimeout(patchWizardTypes, 300);

    console.log('[feat_output] ready: B1 PNG/打印 · B2 报告模板 · B3 定时任务 · B4 字典CSV · A9 新图表');
  } catch (e) {
    console.error('[feat_output] 挂载失败:', e);
  }
})();
