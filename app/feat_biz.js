/* ==================================================================
   feat_biz.js —— E1 对账归因 / E2 计费试算 / E3 异常预警 / D2 分片分页 / D3 撤销栈
   自包含模块：顶层 IIFE 包裹，仅依赖全局符号
   （DB / App / openModal / closeModal / toast / persist / renderAll /
     window.allTables / window.findTable / document / window）。
   不修改 app.js，不引用其内部私有函数。

   实现说明（骨架与可用部分）：
   - E1 对账差异归因：可用。选应收/实收两张表 + 键列 + 金额列，按键比对，
     分类输出 缺单 / 重复计费 / 金额错 / 两边匹配（另附 实收多单 补充类），
     可生成一张差异结果表进入数据池。
   - E2 计费规则试算：可用骨架。城配 / FDC / 净菜 三场景，
     运费 = 起步价 + max(0, 重量 - 首重) × 续重单价；参数可存 DB.settings.priceRule。
     仅做单票快速试算，未做完整计价引擎（续重阶梯加价、回程、派送费等未纳入）。
   - E3 异常预警：可用骨架。选数值列 + 比较符 + 阈值，扫描所选表命中行，
     生成预警结果表与计数；Webhook 推送交 B3 通知模块，本模块不直接推送。
   - D2 大表分片：演示入口（App.featPage）。每页 200 行，prev/next 切片浏览；
     不重构现有数据表渲染，仅提供独立分页视图。
   - D3 撤销栈：只读展示。_undo/_redo 为 app.js 模块私有闭包变量，
     若全局拿不到则跳过实时条数，仅在弹窗写入上限说明。
   ================================================================== */
(function () {
  'use strict';

  /* ---------- 本地工具（不依赖 app.js 私有函数） ---------- */
  const uid = (p) => p + '_' + Math.random().toString(36).slice(2, 9);

  const esc = (s) => String(s == null ? '' : s)
    .replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const num = (v) => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };

  const byId = (arr, id) => (arr || []).find((x) => x.id === id);

  /* 金额/数值格式化：保留 2 位小数，去掉多余的 0 */
  const fmtN = (v) => {
    const n = num(v);
    const r = Math.round(n * 100) / 100;
    return String(r);
  };

  function allTables() {
    if (typeof window.allTables === 'function') return window.allTables() || [];
    return DB.pool || [];
  }
  function findTable(id) {
    if (typeof window.findTable === 'function') return window.findTable(id);
    return byId(DB.pool, id);
  }

  function audit(action, detail) {
    try {
      if (!DB.logs) DB.logs = [];
      DB.logs.unshift({ id: uid('lg'), tm: Date.now(), action, detail: detail || '' });
      if (DB.logs.length > 500) DB.logs.length = 500;
    } catch (e) { /* 忽略 */ }
  }

  function ensureSettings() {
    try { DB.settings = DB.settings || {}; } catch (e) { /* 忽略 */ }
  }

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
      emoji: emoji || '📋',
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

  function tableOptions(sel) {
    return allTables().map((t) =>
      `<option value="${t.id}" ${t.id === sel ? 'selected' : ''}>${esc(t.emoji || '📋')} ${esc(t.name)}（${(t.records || []).length} 行）</option>`
    ).join('');
  }
  function fieldOptions(t, fid, filterNum) {
    const fs = (t ? t.fields : []).filter((f) => !filterNum || f.type === 'number');
    return fs.map((f) =>
      `<option value="${f.id}" ${f.id === fid ? 'selected' : ''}>${esc(f.name)}${f.type === 'number' ? ' · 数字' : ''}</option>`
    ).join('');
  }

  /* ==================================================================
     业务工具主菜单（侧栏入口弹窗）
     ================================================================== */
  App.featBiz = function () {
    const body = `
      <div class="desc" style="margin-bottom:14px">对账、计费试算、异常预警等业务骨架工具。<br>
        <span style="color:var(--txt3)">结果表生成后进入数据池；规则参数保存在本机设置。</span></div>
      <div style="display:flex;flex-direction:column;gap:10px">
        <button class="btn sm primary" onclick="App.featReconcile()">🧾 对账差异归因（E1）</button>
        <button class="btn sm primary" onclick="App.featPriceCalc()">💰 计费规则试算（E2）</button>
        <button class="btn sm primary" onclick="App.featAlert()">🚨 异常预警（E3）</button>
        <button class="btn sm" onclick="App.featPage()">📄 大表分页演示（D2）</button>
        <button class="btn sm" onclick="App.featUndoInfo()">↶ 撤销栈状态（D3）</button>
      </div>`;
    openModal('🧮 业务工具', body, `<button class="btn" onclick="App.closeModal()">关闭</button>`);
  };

  /* ==================================================================
     E1 对账差异归因
     分类：缺单（应收有 / 实收无）、重复计费（实收键重复）、金额错（键同金额不等）、
           两边匹配；补充：实收多单（实收有 / 应收无）。
     ================================================================== */
  let _rc = null; // { arTid, arKey, arAmt, rcTid, rcKey, rcAmt, rows, counts }

  App.featReconcile = function () {
    const ts = allTables();
    if (ts.length < 2) return toast('至少需要两张表（应收 / 实收）','err');
    const body = `
      <div class="desc" style="margin-bottom:14px">选择「应收表」与「实收表」，各指定对账键列与金额列，按键比对并归类差异。</div>
      <div class="field"><label>应收表</label><select id="rcArTable" onchange="App.rcRefreshFields()">${tableOptions(ts[0].id)}</select></div>
      <div style="display:flex;gap:10px">
        <div class="field" style="flex:1"><label>应收 · 键列</label><select id="rcArKey"></select></div>
        <div class="field" style="flex:1"><label>应收 · 金额列</label><select id="rcArAmt"></select></div>
      </div>
      <div class="field"><label>实收表</label><select id="rcRcTable" onchange="App.rcRefreshFields()">${tableOptions(ts[1].id)}</select></div>
      <div style="display:flex;gap:10px">
        <div class="field" style="flex:1"><label>实收 · 键列</label><select id="rcRcKey"></select></div>
        <div class="field" style="flex:1"><label>实收 · 金额列</label><select id="rcRcAmt"></select></div>
      </div>`;
    openModal('🧾 对账差异归因', body,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn primary" onclick="App.rcRun()">开始比对</button>`);
    App.rcRefreshFields();
  };

  App.rcRefreshFields = function () {
    const arId = document.getElementById('rcArTable') && document.getElementById('rcArTable').value;
    const rcId = document.getElementById('rcRcTable') && document.getElementById('rcRcTable').value;
    const ar = findTable(arId), rc = findTable(rcId);
    const ak = document.getElementById('rcArKey'), aa = document.getElementById('rcArAmt');
    const rk = document.getElementById('rcRcKey'), ra = document.getElementById('rcRcAmt');
    if (ak) ak.innerHTML = fieldOptions(ar);
    if (aa) aa.innerHTML = fieldOptions(ar, undefined, true);
    if (rk) rk.innerHTML = fieldOptions(rc);
    if (ra) ra.innerHTML = fieldOptions(rc, undefined, true);
  };

  App.rcRun = function () {
    const arId = document.getElementById('rcArTable').value;
    const rcId = document.getElementById('rcRcTable').value;
    const arKey = document.getElementById('rcArKey').value;
    const arAmt = document.getElementById('rcArAmt').value;
    const rcKey = document.getElementById('rcRcKey').value;
    const rcAmt = document.getElementById('rcRcAmt').value;
    const ar = findTable(arId), rc = findTable(rcId);
    if (!ar || !rc) return toast('请先选择两张表','err');
    if (!arKey || !arAmt || !rcKey || !rcAmt) return toast('请选齐键列与金额列','err');

    /* 实收侧按键分组（含重复出现记录） */
    const rcMap = {};
    (rc.records || []).forEach((r, i) => {
      const k = String(r.cells[rcKey] == null ? '' : r.cells[rcKey]).trim();
      const amt = num(r.cells[rcAmt]);
      (rcMap[k] = rcMap[k] || { rows: [] }).rows.push({ i, amt });
    });

    const rows = [];
    const counts = { 缺单: 0, 重复计费: 0, 金额错: 0, 两边匹配: 0, 实收多单: 0 };

    /* 重复计费：实收同一键出现多次，除首条外其余记为重复 */
    Object.keys(rcMap).forEach((k) => {
      const g = rcMap[k];
      if (g.rows.length > 1) {
        g.rows.slice(1).forEach((x) => {
          rows.push({ key: k, arAmt: '', rcAmt: fmtN(x.amt), diff: '', cat: '重复计费' });
          counts.重复计费++;
        });
      }
    });

    /* 应收侧逐条匹配 */
    const arKeys = {};
    (ar.records || []).forEach((r) => {
      const k = String(r.cells[arKey] == null ? '' : r.cells[arKey]).trim();
      arKeys[k] = 1;
      const amt = num(r.cells[arAmt]);
      const g = rcMap[k];
      if (!g) {
        rows.push({ key: k, arAmt: fmtN(amt), rcAmt: '', diff: '', cat: '缺单' });
        counts.缺单++;
      } else {
        const rAmt = g.rows[0].amt;
        if (Math.abs(amt - rAmt) < 1e-9) {
          rows.push({ key: k, arAmt: fmtN(amt), rcAmt: fmtN(rAmt), diff: '0', cat: '两边匹配' });
          counts.两边匹配++;
        } else {
          rows.push({ key: k, arAmt: fmtN(amt), rcAmt: fmtN(rAmt), diff: fmtN(amt - rAmt), cat: '金额错' });
          counts.金额错++;
        }
      }
    });

    /* 实收多单：实收有、应收无（补充类） */
    Object.keys(rcMap).forEach((k) => {
      if (!arKeys[k]) {
        rows.push({ key: k, arAmt: '', rcAmt: fmtN(rcMap[k].rows[0].amt), diff: '', cat: '实收多单' });
        counts.实收多单++;
      }
    });

    _rc = { arTid: arId, arKey, arAmt, rcTid: rcId, rcKey, rcAmt, rows, counts };
    audit('对账归因', `${ar.name} × ${rc.name}：差异 ${counts.缺单 + counts.重复计费 + counts.金额错} 条`);
    App.rcRenderResult();
  };

  App.rcRenderResult = function () {
    if (!_rc) return;
    const c = _rc.counts;
    const chips = [
      ['缺单', c.缺单], ['重复计费', c.重复计费], ['金额错', c.金额错],
      ['两边匹配', c.两边匹配], ['实收多单', c.实收多单]
    ].map(([k, v]) => `<span class="badge" style="margin-right:8px">${esc(k)} ${v}</span>`).join('');

    const preview = _rc.rows.slice(0, 50).map((r) => `
      <tr>
        <td>${esc(r.key)}</td><td>${esc(r.arAmt)}</td><td>${esc(r.rcAmt)}</td>
        <td>${esc(r.diff)}</td><td>${esc(r.cat)}</td>
      </tr>`).join('');

    const body = `
      <div class="desc" style="margin-bottom:12px">比对完成，共 ${_rc.rows.length} 条记录：<br>${chips}</div>
      <div class="tbl-wrap" style="max-height:320px;overflow:auto">
        <table class="tbl"><thead><tr>
          <th>键</th><th>应收金额</th><th>实收金额</th><th>差额</th><th>分类</th>
        </tr></thead><tbody>${preview || '<tr><td colspan="5" style="color:var(--txt3)">无记录</td></tr>'}</tbody></table>
      </div>
      ${_rc.rows.length > 50 ? `<div class="desc" style="margin-top:8px">仅预览前 50 条，保存后可在数据池查看全量。</div>` : ''}`;

    openModal('🧾 对账差异结果', body,
      `<button class="btn" onclick="App.closeModal()">关闭</button>
       <button class="btn primary" onclick="App.rcSave()">保存差异结果表</button>`);
  };

  App.rcSave = function () {
    if (!_rc || !_rc.rows.length) return toast('没有可保存的差异记录','err');
    const fields = [
      { id: 'f_key', name: '键', type: 'text' },
      { id: 'f_ar', name: '应收金额', type: 'number' },
      { id: 'f_rc', name: '实收金额', type: 'number' },
      { id: 'f_diff', name: '差额', type: 'number' },
      { id: 'f_cat', name: '分类', type: 'text' }
    ];
    const records = _rc.rows.map((r) => ({
      id: uid('r'),
      cells: { f_key: r.key, f_ar: r.arAmt, f_rc: r.rcAmt, f_diff: r.diff, f_cat: r.cat }
    }));
    pushResultTable('对账差异结果', '🧾', fields, records, { kind: 'E1-reconcile', at: Date.now() });
    toast('差异结果表已生成');
  };

  /* ==================================================================
     E2 计费规则试算（骨架：单票快速试算）
     运费 = 起步价 + max(0, 重量 - 首重) × 续重单价
     参数存 DB.settings.priceRule[场景] = { start, first, unit }
     ================================================================== */
  const PRICE_SCENES = ['城配', 'FDC', '净菜'];
  const PRICE_DEFAULTS = {
    '城配': { start: 8, first: 1, unit: 3 },
    'FDC':  { start: 12, first: 2, unit: 2.5 },
    '净菜': { start: 6, first: 1, unit: 2 }
  };

  function pcGetRule(scene) {
    ensureSettings();
    DB.settings.priceRule = DB.settings.priceRule || {};
    const saved = DB.settings.priceRule[scene] || {};
    const d = PRICE_DEFAULTS[scene] || PRICE_DEFAULTS['城配'];
    return {
      start: saved.start != null ? num(saved.start) : d.start,
      first: saved.first != null ? num(saved.first) : d.first,
      unit:  saved.unit  != null ? num(saved.unit)  : d.unit
    };
  }

  App.featPriceCalc = function () {
    const sceneOpts = PRICE_SCENES.map((s) => `<option value="${esc(s)}">${esc(s)}</option>`).join('');
    const body = `
      <div class="desc" style="margin-bottom:14px">按场景配置起步价 / 首重 / 续重单价，输入重量快速试算运费。<br>
        <span style="color:var(--txt3)">公式：运费 = 起步价 + max(0, 重量 − 首重) × 续重单价。完整计价引擎（阶梯加价、派送费等）暂未纳入。</span></div>
      <div class="field"><label>业务场景</label><select id="pcScene" onchange="App.pcRefresh()">${sceneOpts}</select></div>
      <div style="display:flex;gap:10px">
        <div class="field" style="flex:1"><label>起步价（元）</label><input id="pcStart" type="number" step="0.1" min="0"></div>
        <div class="field" style="flex:1"><label>首重（kg）</label><input id="pcFirst" type="number" step="0.1" min="0"></div>
        <div class="field" style="flex:1"><label>续重单价（元/kg）</label><input id="pcUnit" type="number" step="0.1" min="0"></div>
      </div>
      <div class="field"><label>计费重量（kg）</label><input id="pcWeight" type="number" step="0.1" min="0" placeholder="如 5.5"></div>
      <div id="pcResult" class="desc" style="margin-top:6px">输入重量后点击「试算」。</div>`;
    openModal('💰 计费规则试算', body,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn" onclick="App.pcSave()">保存参数</button>
       <button class="btn primary" onclick="App.pcCalc()">试算运费</button>`);
    App.pcRefresh();
  };

  App.pcRefresh = function () {
    const scene = document.getElementById('pcScene').value;
    const rule = pcGetRule(scene);
    const s = document.getElementById('pcStart'), f = document.getElementById('pcFirst'), u = document.getElementById('pcUnit');
    if (s) s.value = rule.start;
    if (f) f.value = rule.first;
    if (u) u.value = rule.unit;
  };

  App.pcReadInputs = function () {
    const scene = document.getElementById('pcScene').value;
    return {
      scene,
      start: num(document.getElementById('pcStart').value),
      first: num(document.getElementById('pcFirst').value),
      unit: num(document.getElementById('pcUnit').value),
      weight: num(document.getElementById('pcWeight').value)
    };
  };

  App.pcCalc = function () {
    const p = App.pcReadInputs();
    if (p.weight <= 0) return toast('请输入有效的计费重量','err');
    const extra = Math.max(0, p.weight - p.first);
    const fee = p.start + extra * p.unit;
    const el = document.getElementById('pcResult');
    if (el) el.innerHTML = `场景【${esc(p.scene)}】 · ${fmtN(p.weight)} kg → 运费 <b style="font-size:16px">${fmtN(fee)} 元</b>` +
      `<br><span style="color:var(--txt3)">起步 ${fmtN(p.start)} 元 + 续重 ${fmtN(extra)} kg × ${fmtN(p.unit)} 元/kg</span>`;
  };

  App.pcSave = function () {
    const p = App.pcReadInputs();
    ensureSettings();
    DB.settings.priceRule = DB.settings.priceRule || {};
    DB.settings.priceRule[p.scene] = { start: p.start, first: p.first, unit: p.unit };
    persist();
    audit('保存计费规则', `${p.scene}：起步 ${p.start} / 首重 ${p.first} / 续重 ${p.unit}`);
    toast('计费参数已保存');
  };

  /* ==================================================================
     E3 异常预警（骨架）
     规则：选数值列 + 比较符（> / < / ≥ / ≤）+ 阈值；扫描所选表命中行。
     本模块只产出预警结果表与计数；Webhook 推送由 B3 通知模块处理。
     ================================================================== */
  let _al = null; // { tid, fieldId, fieldName, op, threshold, rows }

  function alCompare(v, op, th) {
    switch (op) {
      case '>':  return v > th;
      case '<':  return v < th;
      case '≥':  return v >= th;
      case '≤':  return v <= th;
      default: return false;
    }
  }

  App.featAlert = function () {
    const ts = allTables();
    if (!ts.length) return toast('数据池还没有表','err');
    const body = `
      <div class="desc" style="margin-bottom:14px">对所选表的数值列设置阈值规则，扫描命中行并生成预警结果表。<br>
        <span style="color:var(--txt3)">预警消息的 Webhook 推送由通知模块（B3）处理，本模块不直接推送。</span></div>
      <div class="field"><label>扫描数据表</label><select id="alTable" onchange="App.alRefreshFields()">${tableOptions(ts[0].id)}</select></div>
      <div style="display:flex;gap:10px">
        <div class="field" style="flex:1"><label>预警字段（数值列）</label><select id="alField"></select></div>
        <div class="field" style="flex:1"><label>比较符</label>
          <select id="alOp">
            <option value=">">&gt;</option><option value="<">&lt;</option>
            <option value="≥">≥</option><option value="≤">≤</option>
          </select>
        </div>
        <div class="field" style="flex:1"><label>阈值</label><input id="alThreshold" type="number" step="0.1" placeholder="如 100"></div>
      </div>`;
    openModal('🚨 异常预警', body,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn primary" onclick="App.alRun()">扫描预警</button>`);
    App.alRefreshFields();
  };

  App.alRefreshFields = function () {
    const tid = document.getElementById('alTable') && document.getElementById('alTable').value;
    const t = findTable(tid);
    const f = document.getElementById('alField');
    if (f) f.innerHTML = fieldOptions(t, null, true);
  };

  App.alRun = function () {
    const tid = document.getElementById('alTable').value;
    const fieldId = document.getElementById('alField').value;
    const op = document.getElementById('alOp').value;
    const th = num(document.getElementById('alThreshold').value);
    const t = findTable(tid);
    const f = t && byId(t.fields, fieldId);
    if (!t || !f) return toast('请选择数据表与预警字段','err');

    const rows = [];
    (t.records || []).forEach((r, i) => {
      const v = num(r.cells[fieldId]);
      if (alCompare(v, op, th)) {
        rows.push({
          table: t.name, row: i + 1, field: f.name,
          val: fmtN(v), threshold: fmtN(th),
          rule: `${f.name} ${op} ${fmtN(th)}`
        });
      }
    });

    _al = { tid, fieldId, fieldName: f.name, op, threshold: th, rows };
    audit('异常预警', `${t.name} · ${f.name} ${op} ${th}：命中 ${rows.length} 条`);
    App.alRenderResult();
  };

  App.alRenderResult = function () {
    if (!_al) return;
    const preview = _al.rows.slice(0, 50).map((r) => `
      <tr><td>${esc(r.table)}</td><td>${r.row}</td><td>${esc(r.field)}</td>
        <td>${esc(r.val)}</td><td>${esc(r.threshold)}</td><td>${esc(r.rule)}</td></tr>`).join('');

    const body = `
      <div class="desc" style="margin-bottom:12px">规则【${esc(_al.fieldName)} ${esc(_al.op)} ${esc(_al.threshold)}】共命中 <b>${_al.rows.length}</b> 行预警。</div>
      <div class="tbl-wrap" style="max-height:320px;overflow:auto">
        <table class="tbl"><thead><tr>
          <th>表名</th><th>行号</th><th>字段</th><th>值</th><th>阈值</th><th>规则</th>
        </tr></thead><tbody>${preview || '<tr><td colspan="6" style="color:var(--txt3)">未命中，状态正常</td></tr>'}</tbody></table>
      </div>
      ${_al.rows.length > 50 ? `<div class="desc" style="margin-top:8px">仅预览前 50 条，保存后可在数据池查看全量。</div>` : ''}`;

    openModal('🚨 预警结果', body,
      `<button class="btn" onclick="App.closeModal()">关闭</button>
       <button class="btn primary" onclick="App.alSave()">保存预警结果表</button>`);
  };

  App.alSave = function () {
    if (!_al || !_al.rows.length) return toast('没有命中的预警记录','err');
    const fields = [
      { id: 'f_tbl', name: '表名', type: 'text' },
      { id: 'f_row', name: '行号', type: 'number' },
      { id: 'f_fld', name: '字段', type: 'text' },
      { id: 'f_val', name: '值', type: 'number' },
      { id: 'f_th', name: '阈值', type: 'number' },
      { id: 'f_rule', name: '规则', type: 'text' }
    ];
    const records = _al.rows.map((r) => ({
      id: uid('r'),
      cells: { f_tbl: r.table, f_row: r.row, f_fld: r.field, f_val: r.val, f_th: r.threshold, f_rule: r.rule }
    }));
    pushResultTable('预警结果', '🚨', fields, records, { kind: 'E3-alert', at: Date.now() });
    toast('预警结果表已生成');
  };

  /* ==================================================================
     D2 大表分片（演示分页视图，不重构现有渲染）
     每页 200 行，prev / next 切片浏览；records > 1000 行时提示建议分页。
     ================================================================== */
  const PG_SIZE = 200;
  const _pg = { tid: null, page: 1 };

  App.featPage = function () {
    const ts = allTables();
    if (!ts.length) return toast('数据池还没有表','err');
    _pg.tid = ts[0].id;
    _pg.page = 1;
    const body = `
      <div class="desc" style="margin-bottom:14px">大表分片演示：每页 ${PG_SIZE} 行，可上一页 / 下一页切片浏览。<br>
        <span style="color:var(--txt3)">这是独立的演示分页视图，不影响数据池原有渲染；超过 1000 行的表建议按此方式分页加载。</span></div>
      <div class="field"><label>选择数据表</label><select id="pgTable" onchange="App.pgReset()">${tableOptions(ts[0].id)}</select></div>
      <div id="pgBody" style="margin-top:12px"></div>`;
    openModal('📄 大表分页演示', body,
      `<button class="btn" onclick="App.closeModal()">关闭</button>`);
    App.pgRender();
  };

  App.pgReset = function () {
    _pg.tid = document.getElementById('pgTable').value;
    _pg.page = 1;
    App.pgRender();
  };

  App.pgGo = function (delta) {
    _pg.page += delta;
    App.pgRender();
  };

  App.pgRender = function () {
    const t = findTable(_pg.tid);
    const box = document.getElementById('pgBody');
    if (!box) return;
    if (!t) { box.innerHTML = '<div class="desc">未找到表。</div>'; return; }

    const total = (t.records || []).length;
    const pages = Math.max(1, Math.ceil(total / PG_SIZE));
    if (_pg.page < 1) _pg.page = 1;
    if (_pg.page > pages) _pg.page = pages;
    const start = (_pg.page - 1) * PG_SIZE;
    const slice = (t.records || []).slice(start, start + PG_SIZE);

    const head = t.fields.map((f) => `<th>${esc(f.name)}</th>`).join('');
    const rowsHtml = slice.map((r) =>
      `<tr>${t.fields.map((f) => `<td>${esc(r.cells[f.id])}</td>`).join('')}</tr>`
    ).join('');

    box.innerHTML = `
      <div class="desc" style="margin-bottom:8px">${esc(t.name)} · 共 ${total} 行 · 第 ${_pg.page} / ${pages} 页` +
      (total > 1000 ? ' · <span style="color:#d97706">已超 1000 行，建议分页加载</span>' : '') + `</div>
      <div class="tbl-wrap" style="max-height:300px;overflow:auto">
        <table class="tbl"><thead><tr>${head}</tr></thead>
        <tbody>${rowsHtml || '<tr><td style="color:var(--txt3)">无记录</td></tr>'}</tbody></table>
      </div>
      <div style="display:flex;gap:10px;margin-top:10px;align-items:center">
        <button class="btn sm" ${_pg.page <= 1 ? 'disabled' : ''} onclick="App.pgGo(-1)">← 上一页</button>
        <span style="font-size:12px;color:var(--txt3)">${start + 1}–${Math.min(start + PG_SIZE, total)}</span>
        <button class="btn sm" ${_pg.page >= pages ? 'disabled' : ''} onclick="App.pgGo(1)">下一页 →</button>
      </div>`;
  };

  /* ==================================================================
     D3 撤销栈（只读展示）
     _undo / _redo 是 app.js 模块私有闭包变量；全局拿不到时跳过实时条数，
     仅写入上限说明。
     ================================================================== */
  App.featUndoInfo = function () {
    const u = Array.isArray(window._undo) ? window._undo.length : null;
    const r = Array.isArray(window._redo) ? window._redo.length : null;
    let body;
    if (u == null || r == null) {
      body = `
        <div class="desc">撤销 / 重做栈由主程序模块私有维护，本模块读取不到实时条数。</div>
        <div class="desc" style="margin-top:10px">栈上限说明：</div>
        <ul style="font-size:13px;line-height:1.9;color:var(--txt2)">
          <li>撤销栈最多保留 <b>60</b> 步历史，超出后最早的一条自动丢弃；</li>
          <li>执行一次新的写操作后，重做栈会被清空；</li>
          <li>撤销 / 重做入口仍在侧栏「撤销 / 重做」，本模块不改动现有栈逻辑。</li>
        </ul>`;
    } else {
      body = `
        <div class="desc">当前历史栈状态：</div>
        <div style="display:flex;gap:16px;margin:12px 0">
          <div class="stat-card" style="flex:1"><div class="t">↶ 撤销栈</div><div class="big">${u}</div></div>
          <div class="stat-card" style="flex:1"><div class="t">↷ 重做栈</div><div class="big">${r}</div></div>
        </div>
        <div class="desc">撤销栈上限 60 步；新写操作会清空重做栈。本模块只读展示，不改动现有栈逻辑。</div>`;
    }
    openModal('↶ 撤销栈状态', body, `<button class="btn" onclick="App.closeModal()">关闭</button>`);
  };

  /* ==================================================================
     侧栏入口：包装现有 renderSidebar，追加「🧮 业务工具」导航项
     ================================================================== */
  const _prevSidebar = window.renderSidebar;
  window.renderSidebar = function () {
    try { if (typeof _prevSidebar === 'function') _prevSidebar.apply(this, arguments); } catch (e) {}
    try {
      const sb = document.getElementById('sidebar');
      if (!sb) return;
      if (document.getElementById('navFeatBiz')) return;

      const item = document.createElement('div');
      item.className = 'nav-item';
      item.id = 'navFeatBiz';
      item.onclick = function () { App.featBiz(); };
      item.innerHTML = '<span class="ic">🧮</span><span class="nav-txt">业务工具</span>';

      /* 优先插到「清洗结果」之后；找不到则追加到最前 */
      let anchor = null;
      sb.querySelectorAll('.nav-item').forEach((el) => {
        if ((el.textContent || '').indexOf('清洗结果') >= 0) anchor = el;
      });
      if (anchor && anchor.parentNode) anchor.parentNode.insertBefore(item, anchor.nextSibling);
      else if (sb.firstChild) sb.insertBefore(item, sb.firstChild);
      else sb.appendChild(item);
    } catch (e) { /* 注入失败不影响主流程 */ }
  };

  /* 模块加载后，若侧栏已渲染过，补刷一次入口 */
  try { if (typeof renderAll === 'function') renderAll(); } catch (e) {}

})();
