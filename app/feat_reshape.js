/* ==================================================================
   feat_reshape.js
   A6 逆透视 + 分隔符拆多行（App.featUnpivot）
   A8 一步式左右内连接（App.featJoin）
   自包含模块：仅依赖全局符号 DB / App / openModal / toast / persist /
   renderAll / window.allTables / window.findTable；侧栏入口由包装
   window.renderSidebar 注入。不改 app.js。
   ================================================================== */
(() => {
'use strict';

/* ---------- 本地辅助（app.js 内的 uid/esc 不挂全局，这里自带一份） ---------- */
const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
}[c]));
const uid = (p = 'x') => p + '_' + Math.random().toString(36).slice(2, 9);

const allTables = () => (typeof window.allTables === 'function' ? window.allTables() : (DB.pool || []));
const findTable = id => (typeof window.findTable === 'function' ? window.findTable(id) : (DB.pool || []).find(t => t.id === id));

/* 分隔符预设：值 → 拆分正则 */
const SEPS = [
  { v: ',',  label: '逗号（,）',  re: /[,，]/ },
  { v: '、', label: '顿号（、）', re: /、/ },
  { v: ';',  label: '分号（;）', re: /[;；]/ },
  { v: ' ',  label: '空格',      re: /\s+/ },
  { v: '\n', label: '换行',      re: /\r?\n/ }
];
function sepRe(v) {
  const hit = SEPS.find(x => x.v === v);
  if (hit) return hit.re;
  const escRe = String(v).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(escRe || /\s+/, 'g');
}

/* 新表重名避让 */
function poolName(base) {
  let nm = base, k = 2;
  while ((DB.pool || []).some(t => t.name === nm)) nm = base + ' (' + (k++) + ')';
  return nm;
}

/* 连接时右表列名去重：首次冲突加 _R 后缀，再冲突加 _R2/_R3… */
function dedupeName(base, used) {
  if (!used.has(base)) { used.add(base); return base; }
  let n = base + '_R', k = 2;
  while (used.has(n)) { n = base + '_R' + (k++); }
  used.add(n); return n;
}

/* 生成结果表并落到数据池，跳转到新表 */
function pushResult(name, emoji, fields, records, source) {
  const t = {
    id: uid('t'),
    name: poolName(name),
    emoji: emoji || '📋',
    fields: fields,
    records: records,
    _source: Object.assign({ at: Date.now() }, source || {})
  };
  DB.pool.push(t);
  DB.ui.view = 'pool';
  DB.ui.tableId = t.id;
  persist();
  renderAll();
  return t;
}

/* 把字段列表渲染成 select options，保留已选值 */
function fieldOptions(fields, selId) {
  return (fields || []).map(f =>
    `<option value="${f.id}" ${f.id === selId ? 'selected' : ''}>${esc(f.name)}</option>`).join('');
}

/* ==================================================================
   入口弹窗：逆透视/拆行 与 表连接 两个按钮
   ================================================================== */
App.featReshapeEntry = function () {
  openModal('🔗 表连接 / 逆透视',
    `<div class="hint" style="line-height:1.9">
       选择一个数据加工动作（原表不动，结果另存为新表进入数据池）：
       <br>· <b>逆透视 / 拆多行</b>：宽表拆成长表（指标名 + 指标值），或按分隔符把一列拆成多行。
       <br>· <b>左右内连接</b>：按关联键把左表、右表合并成一张，键匹配不上的行丢弃。
     </div>`,
    `<button class="btn sm primary" onclick="App.featUnpivot()">🔀 逆透视 / 拆多行</button>
     <button class="btn sm primary" onclick="App.featJoin()">🔗 左右内连接</button>`);
};

/* ==================================================================
   A6 逆透视 + 分隔符拆多行
   ================================================================== */
App.featUnpivot = function () {
  const tables = allTables();
  if (!tables.length) { toast('数据池里还没有表，请先导入', 'err'); return; }

  const tableOpts = tables.map(t =>
    `<option value="${t.id}">${esc(t.name)}</option>`).join('');
  const sepOpts = SEPS.map(s =>
    `<option value="${s.v}" ${s.v === ',' ? 'selected' : ''}>${esc(s.label)}</option>`).join('');

  openModal('🔀 逆透视 / 分隔符拆多行',
    `<div class="field">
       <label>源表</label>
       <select id="rshTable" onchange="App.featRshTable()">${tableOpts}</select>
     </div>
     <div style="display:flex;gap:16px;margin:6px 0 10px">
       <label style="font-weight:400"><input type="radio" name="rshMode" value="unpivot" checked onchange="App.featRshMode()" style="width:auto"> 逆透视（宽转长）</label>
       <label style="font-weight:400"><input type="radio" name="rshMode" value="split" onchange="App.featRshMode()" style="width:auto"> 分隔符拆行</label>
     </div>

     <div id="rshUp">
       <div class="field"><label>保留列（照抄到长表，至少 1 个）</label></div>
       <div id="rshKeepBox" style="display:flex;flex-wrap:wrap;gap:6px 14px;margin-bottom:10px"></div>
       <div class="field"><label>指标列（每个指标生成一行，至少 1 个；空值跳过）</label></div>
       <div id="rshMetricBox" style="display:flex;flex-wrap:wrap;gap:6px 14px"></div>
     </div>

     <div id="rshSp" style="display:none">
       <div class="field">
         <label>要拆分的文本列</label>
         <select id="rshSpCol"></select>
       </div>
       <div class="field">
         <label>分隔符</label>
         <select id="rshSep">${sepOpts}</select>
       </div>
       <div class="hint">该列按分隔符切成多段，每段生成一行；其余列照抄；空段丢弃。</div>
     </div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button>
     <button class="btn primary" onclick="App.featUnpivotDo()">生成新表</button>`);

  App.featRshTable();
};

/* 切换逆透视 / 拆行 面板 */
App.featRshMode = function () {
  const m = document.querySelector('input[name="rshMode"]:checked');
  const v = m ? m.value : 'unpivot';
  const up = $('rshUp'), sp = $('rshSp');
  if (up) up.style.display = v === 'unpivot' ? '' : 'none';
  if (sp) sp.style.display = v === 'split' ? '' : 'none';
};

/* 源表变化后，重刷列勾选框 / 拆行列下拉 */
App.featRshTable = function () {
  const t = findTable($('rshTable').value);
  if (!t) return;
  const fields = t.fields || [];
  const chip = cls => fields.map(f =>
    `<label style="font-weight:400"><input type="checkbox" class="${cls}" value="${f.id}" style="width:auto;margin-right:4px">${esc(f.name)}</label>`).join('');
  const keepBox = $('rshKeepBox'), metricBox = $('rshMetricBox'), spCol = $('rshSpCol');
  if (keepBox) keepBox.innerHTML = chip('rshKeep');
  if (metricBox) metricBox.innerHTML = chip('rshMetric');
  if (spCol) spCol.innerHTML = fieldOptions(fields);
};

App.featUnpivotDo = function () {
  const t = findTable($('rshTable').value);
  if (!t) { toast('请选择源表', 'err'); return; }
  const modeEl = document.querySelector('input[name="rshMode"]:checked');
  const mode = modeEl ? modeEl.value : 'unpivot';
  const fields = t.fields || [];

  if (mode === 'unpivot') {
    const keepIds = Array.from(document.querySelectorAll('.rshKeep:checked')).map(c => c.value);
    const metIds  = Array.from(document.querySelectorAll('.rshMetric:checked')).map(c => c.value);
    if (!keepIds.length) { toast('至少勾选 1 个保留列', 'err'); return; }
    if (!metIds.length)  { toast('至少勾选 1 个指标列', 'err'); return; }
    const keepF = fields.filter(f => keepIds.includes(f.id));
    const metF  = fields.filter(f => metIds.includes(f.id));

    const outFields = keepF.map(f => ({ id: f.id, name: f.name, type: f.type || 'text' }));
    const nameFid = uid('f'), valFid = uid('f');
    outFields.push({ id: nameFid, name: '指标名', type: 'text' });
    outFields.push({ id: valFid,  name: '指标值', type: 'text' });

    const records = [];
    (t.records || []).forEach(r => {
      metF.forEach(mf => {
        const v = r.cells[mf.id];
        if (v == null || String(v).trim() === '') return;   /* 空值跳过 */
        const cells = {};
        keepF.forEach(kf => { cells[kf.id] = r.cells[kf.id] != null ? r.cells[kf.id] : ''; });
        cells[nameFid] = mf.name;
        cells[valFid]  = v;
        records.push({ id: uid('r'), cells: cells });
      });
    });
    if (!records.length) { toast('没有可拆出的非空数据', 'err'); return; }

    const nt = pushResult(t.name + '_逆透视', '📐', outFields, records,
      { file: t.name + ' 逆透视', mode: 'unpivot', keep: keepIds, metrics: metIds });
    App.closeModal();
    toast('已生成「' + nt.name + '」' + records.length + ' 行');
    return;
  }

  /* split：分隔符拆行 */
  const colId = $('rshSpCol').value, sepV = $('rshSep').value;
  const cf = fields.find(f => f.id === colId);
  if (!cf) { toast('请选择要拆分的列', 'err'); return; }
  const re = sepRe(sepV);

  const outFields = fields.map(f => ({ id: f.id, name: f.name, type: f.type || 'text' }));
  const records = [];
  (t.records || []).forEach(r => {
    const raw = String(r.cells[colId] == null ? '' : r.cells[colId]);
    const parts = raw.split(re).map(s => s.trim()).filter(s => s !== '');
    if (!parts.length) return;
    parts.forEach(p => {
      const cells = {};
      fields.forEach(f => {
        cells[f.id] = f.id === colId ? p : (r.cells[f.id] != null ? r.cells[f.id] : '');
      });
      records.push({ id: uid('r'), cells: cells });
    });
  });
  if (!records.length) { toast('该列没有可拆分的内容', 'err'); return; }

  const nt = pushResult(t.name + '_拆行', '✂️', outFields, records,
    { file: t.name + ' 分隔符拆行', mode: 'split', col: cf.name, sep: sepV });
  App.closeModal();
  toast('已生成「' + nt.name + '」' + records.length + ' 行');
};

/* ==================================================================
   A8 一步式左右内连接
   ================================================================== */
App.featJoin = function () {
  const tables = allTables();
  if (tables.length < 2) { toast('至少需要两张表才能连接', 'err'); return; }

  const opts = tables.map(t => `<option value="${t.id}">${esc(t.name)}</option>`).join('');
  openModal('🔗 左右内连接',
    `<div class="field">
       <label>左表</label>
       <select id="jL" onchange="App.featJoinRefresh()">${opts}</select>
     </div>
     <div class="field">
       <label>右表</label>
       <select id="jR" onchange="App.featJoinRefresh()">${opts}</select>
     </div>
     <div class="field">
       <label>左表关联键列</label>
       <select id="jLk"></select>
     </div>
     <div class="field">
       <label>右表关联键列</label>
       <select id="jRk"></select>
     </div>
     <div class="hint" id="jMatch" style="margin-top:8px"></div>
     <div class="hint" style="margin-top:4px">按键值（字符串化后严格相等）内连接；左表全部列 + 右表去掉键后的列合并，同名列加 <code>_R</code> 后缀；匹配不到的左表行丢弃。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button>
     <button class="btn primary" onclick="App.featJoinDo()">生成连接表</button>`);

  App.featJoinRefresh();
};

/* 刷新键列下拉，并实时计算 / 展示匹配行数 */
App.featJoinRefresh = function () {
  const L = findTable($('jL').value), R = findTable($('jR').value);
  const lkSel = $('jLk'), rkSel = $('jRk'), match = $('jMatch');
  if (!L || !R) { if (match) match.textContent = ''; return; }

  const lkOld = lkSel ? lkSel.value : '';
  const rkOld = rkSel ? rkSel.value : '';
  if (lkSel) lkSel.innerHTML = fieldOptions(L.fields || [], L.fields[0] ? L.fields[0].id : lkOld);
  if (rkSel) rkSel.innerHTML = fieldOptions(R.fields || [], R.fields[0] ? R.fields[0].id : rkOld);
  /* 旧值仍有效则保留 */
  if (lkSel && (L.fields || []).some(f => f.id === lkOld)) lkSel.value = lkOld;
  if (rkSel && (R.fields || []).some(f => f.id === rkOld)) rkSel.value = rkOld;

  const lk = lkSel ? lkSel.value : '', rk = rkSel ? rkSel.value : '';
  if (!match) return;
  if (!lk || !rk) { match.textContent = ''; return; }

  const idx = new Map();
  (R.records || []).forEach(r => {
    const k = String(r.cells[rk] == null ? '' : r.cells[rk]);
    if (!idx.has(k)) idx.set(k, []);
    idx.get(k).push(r);
  });
  let matched = 0, joined = 0;
  (L.records || []).forEach(lr => {
    const k = String(lr.cells[lk] == null ? '' : lr.cells[lk]);
    const rs = idx.get(k);
    if (rs && rs.length) { matched++; joined += rs.length; }
  });
  match.textContent = '匹配结果：左表 ' + matched + ' / ' + (L.records || []).length + ' 行命中，连接后共 ' + joined + ' 行。';
};

App.featJoinDo = function () {
  const L = findTable($('jL').value), R = findTable($('jR').value);
  const lk = $('jLk').value, rk = $('jRk').value;
  if (!L || !R) { toast('请选齐左右两张表', 'err'); return; }
  if (!lk || !rk) { toast('请选齐左右关联键列', 'err'); return; }

  /* 右表按键建索引（一key对多行，全部保留） */
  const idx = new Map();
  (R.records || []).forEach(r => {
    const k = String(r.cells[rk] == null ? '' : r.cells[rk]);
    if (!idx.has(k)) idx.set(k, []);
    idx.get(k).push(r);
  });

  const used = new Set();
  const outFields = (L.fields || []).map(f => { used.add(f.name); return { id: f.id, name: f.name, type: f.type || 'text' }; });
  const rightCols = (R.fields || []).filter(f => f.id !== rk);
  const rMap = {};
  rightCols.forEach(f => {
    const nm = dedupeName(f.name, used);
    const nf = { id: uid('f'), name: nm, type: f.type || 'text' };
    outFields.push(nf);
    rMap[f.id] = nf.id;
  });

  const records = [];
  let matched = 0;
  (L.records || []).forEach(lr => {
    const k = String(lr.cells[lk] == null ? '' : lr.cells[lk]);
    const rs = idx.get(k);
    if (!rs || !rs.length) return;                 /* 匹配不到的左表行丢弃 */
    matched++;
    rs.forEach(rr => {
      const cells = {};
      (L.fields || []).forEach(f => { cells[f.id] = lr.cells[f.id] != null ? lr.cells[f.id] : ''; });
      rightCols.forEach(f => { cells[rMap[f.id]] = rr.cells[f.id] != null ? rr.cells[f.id] : ''; });
      records.push({ id: uid('r'), cells: cells });
    });
  });
  if (!records.length) { toast('没有匹配上的行，未生成新表', 'err'); return; }

  const nt = pushResult(L.name + '_' + R.name + '_连接', '🔗', outFields, records,
    { file: L.name + ' ⋈ ' + R.name, mode: 'join', left: L.id, right: R.id, lk: lk, rk: rk });
  App.closeModal();
  toast('已生成「' + nt.name + '」' + records.length + ' 行（匹配左表 ' + matched + ' 行）');
};

/* ==================================================================
   侧栏入口：包装 renderSidebar 追加导航项
   ================================================================== */
const _prevSidebar = window.renderSidebar;
window.renderSidebar = function () {
  try { _prevSidebar && _prevSidebar.apply(this, arguments); } catch (e) { /* 旧渲染失败不阻塞注入 */ }
  const sb = $('sidebar');
  if (!sb || sb.querySelector('#navReshape')) return;
  const nav = document.createElement('div');
  nav.className = 'nav-item';
  nav.id = 'navReshape';
  nav.innerHTML = '<span class="ic">🔗</span>表连接/逆透视';
  nav.onclick = () => App.featReshapeEntry();
  sb.appendChild(nav);
};

/* 首次挂载后刷新一次侧栏 */
try { renderAll && renderAll(); } catch (e) { /* 渲染时机由主流程负责 */ }

})();
