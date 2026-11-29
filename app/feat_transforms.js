/* ==================================================================
   feat_transforms.js —— A10 时序加工 / A11 3σ 异常检测
   自包含模块：顶层 IIFE 包裹，仅依赖全局符号
   （DB / App / openModal / toast / persist / renderAll /
     window.allTables / window.findTable / document / window）。
   不修改 app.js，不引用其内部私有函数。
   ================================================================== */
(function () {
  'use strict';

  /* ---------- 本地工具（不依赖 app.js 私有函数） ---------- */
  const uid = (p) => p + '_' + Math.random().toString(36).slice(2, 9);

  const esc = (s) => String(s == null ? '' : s)
    .replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const num = (v) => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };

  const byId = (arr, id) => (arr || []).find((x) => x.id === id);

  /* 取当前全部可用表（数据池 + 清洗结果），与主程序 allTables 行为一致 */
  function allTables() {
    if (typeof window.allTables === 'function') return window.allTables() || [];
    return DB.pool || [];
  }
  function findTable(id) {
    if (typeof window.findTable === 'function') return window.findTable(id);
    return byId(DB.pool, id);
  }

  /* 审计日志（沿用主程序 DB.logs 结构；缺失则静默跳过） */
  function audit(action, detail) {
    try {
      if (!DB.logs) DB.logs = [];
      DB.logs.unshift({ id: uid('lg'), tm: Date.now(), action, detail: detail || '' });
      if (DB.logs.length > 500) DB.logs.length = 500;
    } catch (e) { /* 忽略 */ }
  }

  /* 数值列：type === 'number' */
  function numberFields(t) { return (t.fields || []).filter((f) => f.type === 'number'); }

  /* 表名下重名时自动加序号 */
  function uniqueName(base) {
    let nm = base, k = 2;
    while ((DB.pool || []).some((t) => t.name === nm)) nm = base + ' (' + (k++) + ')';
    return nm;
  }

  /* 把生成表推入数据池并跳转展示 */
  function pushResultTable(name, emoji, fields, records, lineage) {
    const t = {
      id: uid('t'),
      name: uniqueName(name),
      emoji: emoji || '⚙️',
      fields: fields,
      records: records,
      _lineage: lineage || { at: Date.now() }
    };
    DB.pool.push(t);
    DB.ui.view = 'pool';
    DB.ui.tableId = t.id;
    persist();
    renderAll();
    return t;
  }

  /* ==================================================================
     A10 时序加工
     操作：移动平均 / 累计值 / 累计占比 / 组内排名
     ================================================================== */

  /* 弹窗：选择功能入口（数据加工主菜单） */
  App.featTransforms = function () {
    const ts = allTables();
    const body = `
      <div class="desc" style="margin-bottom:14px">基于已有表做时序统计加工，结果生成一张新表进入数据池。<br>
        <span style="color:var(--txt3)">源表行序即记录数组顺序；结果列追加在保留列之后。</span></div>
      <div style="display:flex;flex-direction:column;gap:10px">
        <button class="btn sm primary" onclick="App.featTimeSeries()">📈 时序加工（移动平均 / 累计值 / 累计占比 / 组内排名）</button>
        <button class="btn sm primary" onclick="App.featOutlier()">🚨 3σ 异常检测（离群值筛查）</button>
      </div>
      ${ts.length ? '' : '<div class="hint" style="margin-top:12px;color:var(--err)">当前还没有可用的数据表，请先导入数据。</div>'}`;
    openModal('⚙️ 数据加工', body,
      `<button class="btn" onclick="App.closeModal()">关闭</button>`);
  };

  /* 时序加工配置弹窗 */
  App.featTimeSeries = function () {
    const ts = allTables();
    if (!ts.length) return toast('当前还没有可用的数据表，请先导入数据', 'err');

    const tableOpts = ts.map((t) =>
      `<option value="${t.id}">${t._clean ? '🧼清洗·' : ''}${t.emoji || '📋'} ${esc(t.name)}（${t.records.length} 行）</option>`).join('');

    const ops = [
      ['ma', '① 移动平均（滚动均值）'],
      ['cum', '② 累计值（按行序累加）'],
      ['cumpct', '③ 累计占比（累计值 / 合计 ×100）'],
      ['rank', '④ 组内排名（分组内按数值降序）']
    ];
    const opOpts = ops.map((o) => `<option value="${o[0]}">${o[1]}</option>`).join('');

    const body = `
      <div class="field"><label>源表</label>
        <select id="ftTable" onchange="App.ftRefreshFields()">${tableOpts}</select></div>
      <div class="field"><label>数值列</label>
        <select id="ftNumCol"></select></div>
      <div class="field"><label>操作类型</label>
        <select id="ftOp" onchange="App.ftOpToggle()">${opOpts}</select></div>
      <div class="field" id="ftWinWrap" style="display:none"><label>移动平均窗口 n（不足窗口取已有均值）</label>
        <input id="ftWindow" type="number" min="1" step="1" value="3"></div>
      <div class="field" id="ftGroupWrap" style="display:none"><label>分组列（组内排名）</label>
        <select id="ftGroupCol"></select></div>
      <div class="hint">保留原表全部键列与所选数值列，追加结果列；行顺序与源表一致。</div>`;

    openModal('📈 时序加工', body,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn primary" onclick="App.runFeatTimeSeries()">生成新表</button>`);

    App.ftRefreshFields();
  };

  /* 表切换 / 初始化：刷新数值列、分组列下拉，并按操作类型显隐附加项 */
  App.ftRefreshFields = function () {
    const t = findTable((document.getElementById('ftTable') || {}).value);
    if (!t) return;
    const numCols = numberFields(t);
    const numOpts = numCols.length
      ? numCols.map((f) => `<option value="${f.id}">${esc(f.name)}</option>`).join('')
      : '<option value="">（该表没有数字列）</option>';
    const numSel = document.getElementById('ftNumCol');
    if (numSel) numSel.innerHTML = numOpts;

    const groupSel = document.getElementById('ftGroupCol');
    if (groupSel) {
      const grpOpts = (t.fields || []).map((f) => `<option value="${f.id}">${esc(f.name)}</option>`).join('');
      groupSel.innerHTML = grpOpts;
    }
    App.ftOpToggle();
  };

  /* 按操作类型显隐：窗口输入 / 分组列选择 */
  App.ftOpToggle = function () {
    const op = (document.getElementById('ftOp') || {}).value;
    const winWrap = document.getElementById('ftWinWrap');
    const grpWrap = document.getElementById('ftGroupWrap');
    if (winWrap) winWrap.style.display = op === 'ma' ? '' : 'none';
    if (grpWrap) grpWrap.style.display = op === 'rank' ? '' : 'none';
  };

  /* 执行时序加工 */
  App.runFeatTimeSeries = function () {
    const t = findTable((document.getElementById('ftTable') || {}).value);
    if (!t) return toast('请选择源表', 'err');
    const numFid = (document.getElementById('ftNumCol') || {}).value;
    const numF = byId(t.fields, numFid);
    if (!numF) return toast('请选择有效的数值列', 'err');
    const op = (document.getElementById('ftOp') || {}).value;
    if (!op) return toast('请选择操作类型', 'err');

    /* 保留列：除所选数值列外的全部原列 + 所选数值列 */
    const keepFields = t.fields.slice();
    const values = t.records.map((r) => num(r.cells[numFid]));

    let resultName = '';
    let resultType = 'number';
    let compute; // (index, row, ctx) => 结果值

    if (op === 'ma') {
      let n = parseInt((document.getElementById('ftWindow') || {}).value, 10);
      if (!isFinite(n) || n < 1) n = 3;
      resultName = '移动平均(' + n + ')';
      compute = (i) => {
        const s = Math.max(0, i - n + 1);
        let sum = 0, cnt = 0;
        for (let k = s; k <= i; k++) { sum += values[k]; cnt++; }
        return cnt ? Math.round((sum / cnt) * 10000) / 10000 : '';
      };
    } else if (op === 'cum') {
      resultName = '累计值';
      let acc = 0;
      compute = (i) => { acc += values[i]; return Math.round(acc * 10000) / 10000; };
    } else if (op === 'cumpct') {
      resultName = '累计占比%';
      const total = values.reduce((a, b) => a + b, 0);
      let acc = 0;
      compute = (i) => {
        acc += values[i];
        if (!total) return '';
        return Math.round((acc / total) * 10000) / 100;
      };
    } else if (op === 'rank') {
      const grpFid = (document.getElementById('ftGroupCol') || {}).value;
      const grpF = byId(t.fields, grpFid);
      if (!grpF) return toast('请选择分组列', 'err');
      resultName = '组内排名';
      resultType = 'number';
      /* 组内按数值降序，并列同名次（标准竞赛排名 1224） */
      const groups = {};
      values.forEach((v, i) => {
        const g = String(t.records[i].cells[grpFid] == null ? '' : t.records[i].cells[grpFid]);
        (groups[g] = groups[g] || []).push(i);
      });
      const ranks = new Array(values.length).fill('');
      Object.keys(groups).forEach((g) => {
        const idx = groups[g].slice();
        idx.sort((a, b) => values[b] - values[a]);
        let prevVal = null, prevRank = 0;
        idx.forEach((gi, pos) => {
          if (prevVal === null || values[gi] !== prevVal) { prevRank = pos + 1; prevVal = values[gi]; }
          ranks[gi] = prevRank;
        });
      });
      compute = (i) => ranks[i];
    } else {
      return toast('未知操作类型', 'err');
    }

    /* 组装新表字段：保留原列 + 追加结果列 */
    const newFields = keepFields.map((f) => ({ id: f.id, name: f.name, type: f.type || 'text' }));
    const resFid = uid('f');
    newFields.push({ id: resFid, name: resultName, type: resultType });

    const records = t.records.map((r, i) => {
      const cells = {};
      keepFields.forEach((f) => { cells[f.id] = r.cells[f.id] != null ? r.cells[f.id] : ''; });
      cells[resFid] = compute(i, r, {});
      return { id: uid('r'), cells: cells };
    });

    const emoji = op === 'ma' ? '📈' : op === 'cum' ? '∑' : op === 'cumpct' ? '📊' : '🏅';
    const tbl = pushResultTable(
      t.name + '_' + resultName, emoji, newFields, records,
      { src: [t.name], at: Date.now(), how: 'A10 时序加工 · ' + resultName }
    );
    audit('时序加工', t.name + ' · ' + resultName + ' → ' + tbl.name + '（' + records.length + ' 行）');
    toast('已生成「' + resultName + '」新表，共 ' + records.length + ' 行');
    try { App.closeModal(); } catch (e) {}
  };

  /* ==================================================================
     A11 3σ 异常检测（样本标准差）
     产出：只含离群行的新表（含「离群差值」列）；弹窗内展示命中数量、μ、σ
     ================================================================== */

  App.featOutlier = function () {
    const ts = allTables();
    if (!ts.length) return toast('当前还没有可用的数据表，请先导入数据', 'err');

    const tableOpts = ts.map((t) =>
      `<option value="${t.id}">${t._clean ? '🧼清洗·' : ''}${t.emoji || '📋'} ${esc(t.name)}（${t.records.length} 行）</option>`).join('');

    const body = `
      <div class="field"><label>源表</label>
        <select id="olTable" onchange="App.olRefreshFields()">${tableOpts}</select></div>
      <div class="field"><label>数值列</label>
        <select id="olNumCol"></select></div>
      <div class="field"><label>判定规则</label>
        <div class="hint">样本标准差 σ；当 |x − μ| &gt; 3σ 判定为离群值。μ 为算术均值。</div></div>
      <div id="olStat" class="hint" style="margin-top:6px">选择表与列后，点「检测」查看均值 μ、标准差 σ 与命中数量。</div>`;

    openModal('🚨 3σ 异常检测', body,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn" onclick="App.runFeatOutlier('preview')">检测一次</button>
       <button class="btn primary" onclick="App.runFeatOutlier('save')">生成离群行新表</button>`);

    App.olRefreshFields();
  };

  App.olRefreshFields = function () {
    const t = findTable((document.getElementById('olTable') || {}).value);
    if (!t) return;
    const numCols = numberFields(t);
    const sel = document.getElementById('olNumCol');
    if (sel) sel.innerHTML = numCols.length
      ? numCols.map((f) => `<option value="${f.id}">${esc(f.name)}</option>`).join('')
      : '<option value="">（该表没有数字列）</option>';
  };

  /* 计算统计量并命中；mode: preview 只展示，save 生成新表 */
  App.runFeatOutlier = function (mode) {
    const t = findTable((document.getElementById('olTable') || {}).value);
    if (!t) return toast('请选择源表', 'err');
    const numFid = (document.getElementById('olNumCol') || {}).value;
    const numF = byId(t.fields, numFid);
    if (!numF) return toast('请选择有效的数值列', 'err');

    const values = t.records.map((r) => num(r.cells[numFid]));
    const n = values.length;
    if (!n) return toast('源表没有可检测的行', 'err');

    const mean = values.reduce((a, b) => a + b, 0) / n;
    /* 样本标准差（n-1）；n=1 时 σ=0 */
    let sigma = 0;
    if (n > 1) {
      const ss = values.reduce((a, b) => a + (b - mean) * (b - mean), 0);
      sigma = Math.sqrt(ss / (n - 1));
    }
    const thr = 3 * sigma;
    const idx = [];
    values.forEach((v, i) => { if (Math.abs(v - mean) > thr) idx.push(i); });

    const meanR = Math.round(mean * 10000) / 10000;
    const sigmaR = Math.round(sigma * 10000) / 10000;

    const statEl = document.getElementById('olStat');
    if (statEl) {
      statEl.innerHTML = `共 <b>${n}</b> 行 ｜ 均值 μ = <b>${meanR}</b> ｜ 标准差 σ = <b>${sigmaR}</b> ｜ ` +
        `3σ 阈值 = <b>±${Math.round(thr * 10000) / 10000}</b> ｜ 命中离群 <b style="color:var(--err)">${idx.length}</b> 行`;
    }

    if (mode !== 'save') {
      if (!idx.length) toast('未检测到离群值');
      return;
    }

    if (!idx.length) return toast('未检测到离群值，无需生成新表', 'err');

    /* 新表：保留原列 + 「离群差值」列（x − μ） */
    const keepFields = t.fields.slice();
    const newFields = keepFields.map((f) => ({ id: f.id, name: f.name, type: f.type || 'text' }));
    const diffFid = uid('f');
    newFields.push({ id: diffFid, name: '离群差值', type: 'number' });

    const records = idx.map((i) => {
      const r = t.records[i];
      const cells = {};
      keepFields.forEach((f) => { cells[f.id] = r.cells[f.id] != null ? r.cells[f.id] : ''; });
      cells[diffFid] = Math.round((values[i] - mean) * 10000) / 10000;
      return { id: uid('r'), cells: cells };
    });

    const tbl = pushResultTable(
      t.name + '_离群值', '🚨', newFields, records,
      { src: [t.name], at: Date.now(), how: 'A11 3σ 异常检测 · μ=' + meanR + ' σ=' + sigmaR }
    );
    audit('3σ异常检测', t.name + ' · ' + numF.name + ' · 命中 ' + idx.length + ' / ' + n + ' 行 → ' + tbl.name);
    toast('已生成离群值新表：' + idx.length + ' 行');
    try { App.closeModal(); } catch (e) {}
  };

  /* ==================================================================
     侧栏入口：包装现有 renderSidebar，追加「⚙️ 数据加工」导航项
     ================================================================== */
  const _prevSidebar = window.renderSidebar;
  window.renderSidebar = function () {
    try { if (typeof _prevSidebar === 'function') _prevSidebar.apply(this, arguments); } catch (e) {}
    try {
      const sb = document.getElementById('sidebar');
      if (!sb) return;
      /* 避免重复注入 */
      if (document.getElementById('navFeatTransforms')) return;

      const item = document.createElement('div');
      item.className = 'nav-item';
      item.id = 'navFeatTransforms';
      item.onclick = function () { App.featTransforms(); };
      item.innerHTML = '<span class="ic">⚙️</span><span class="nav-txt">数据加工</span>';

      /* 优先插到「清洗结果」之后；找不到则追加到最前 */
      const anchors = sb.querySelectorAll('.nav-item');
      let anchor = null;
      anchors.forEach((el) => {
        const txt = (el.textContent || '');
        if (txt.indexOf('清洗结果') >= 0) anchor = el;
      });
      if (anchor && anchor.parentNode) anchor.parentNode.insertBefore(item, anchor.nextSibling);
      else if (sb.firstChild) sb.insertBefore(item, sb.firstChild);
      else sb.appendChild(item);
    } catch (e) { /* 注入失败不影响主流程 */ }
  };

  /* 模块加载后，若侧栏已渲染过，补刷一次入口 */
  try { if (typeof renderAll === 'function') renderAll(); } catch (e) {}

})();
