/* ===== Excel 解析助手（SheetJS 内嵌，离线可用） ===== */
window._XL={
  isExcel:n=>/\.(xlsx|xls|xlsm|xlsb)$/i.test(n||''),
  toTables:(buf,base)=>{
    const out=[];
    try{
      if(!window.XLSX)return out;
      const wb=XLSX.read(buf,{type:'array',cellDates:true});
      const names=wb.SheetNames||[];
      names.forEach(sn=>{
        const ws=wb.Sheets[sn];if(!ws)return;
        let aoa=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:true});
        aoa=aoa.map(row=>Array.from(row||[]).map(v=>{
          if(v instanceof Date)return v.toISOString().slice(0,10);
          if(v&&typeof v==='object')return JSON.stringify(v);
          return v==null?'':v;
        })).filter(row=>row.some(c=>String(c).trim()!==''));
        if(!aoa.length)return;
        const head=aoa[0].map((h,i)=>String(h==null?'':h).trim()||('列'+(i+1)));
        out.push({sheet:sn,head,rows:aoa.slice(1)});
      });
    }catch(e){console.warn('Excel解析失败',e);}
    return out;
  }
};

/* ===== 多维表 / 记录型 JSON 解析器（飞书 bitable records、任意对象数组） ===== */
window._MT={
  /* 把多维表字段值展平成文本 */
  flat(v,d){
    d=d||0;
    if(v===null||v===undefined)return '';
    if(typeof v==='string')return v;
    if(typeof v==='number')return v;
    if(typeof v==='boolean')return v?'是':'否';
    if(d>2)return '';
    if(Array.isArray(v))return v.map(x=>window._MT.flat(x,d+1)).filter(x=>x!==''&&x!==null).join('、');
    if(typeof v==='object'){
      const ks=['text','full_address','address','link_text','name','display_name','full_name','formattedValue','enum_name','primary','title','value','link','email','number','file_name'];
      for(const k of ks){ if(v[k]!==undefined&&v[k]!==null&&v[k]!=='') return window._MT.flat(v[k],d+1); }
      if(Array.isArray(v.record_ids))return v.record_ids.join('、');
      if(Array.isArray(v.link_record_ids))return v.link_record_ids.join('、');
      if(Array.isArray(v.value))return v.value.map(x=>window._MT.flat(x,d+1)).filter(Boolean).join('、');
      return '';
    }
    return String(v);
  },
  /* 找记录数组：顶层数组 / {items} / {records} / {data:{items}} */
  _dig(o,dep){
    dep=dep||0; if(!o||dep>4)return null;
    if(Array.isArray(o))return o;
    if(Array.isArray(o.items))return o.items;
    if(Array.isArray(o.records))return o.records;
    for(const k of ['data','result','value','list','response']){
      const r=window._MT._dig(o[k],dep+1); if(r)return r;
    }
    return null;
  },
  parse(text){
    let j;try{j=JSON.parse(text);}catch(e){return {err:'不是合法 JSON — '+e.message};}
    const items=window._MT._dig(j);
    if(!items||!items.length)return {err:'没找到记录数组（需要 items / records / 顶层数组）'};
    const head=[],seen=new Set(),recs=[];
    items.forEach(it=>{
      const f=(it&&typeof it==='object'&&it.fields&&typeof it.fields==='object')?it.fields:(it&&typeof it==='object'?it:{});
      Object.keys(f).forEach(k=>{ if(k==='record_id'||k==='id')return; if(!seen.has(k)){seen.add(k);head.push(k);} });
      recs.push(f);
    });
    const rows=recs.map(f=>head.map(k=>{
      const v=f[k];
      if(typeof v==='number'&&v>1e12&&/日期|时间|date|time/i.test(k))return new Date(v).toISOString().slice(0,10);
      return window._MT.flat(v);
    }));
    return {head,rows,n:items.length};
  }
};
/* ==================================================================
   数据工作台 v1.0 —— 长期数据分析多维表
   架构：数据池 → 分析场景(大页) → Sheet → 节点计算 → 结果回表
   ================================================================== */

/* 全局：把各种常见日期写法归一为 YYYY-MM-DD，解析不了返回 null */
window._pad2 = n => String(n).padStart(2, '0');
window._dateNorm = function (v) {
  const s = String(v == null ? '' : v).trim();
  if (!s) return null;
  if (typeof v === 'number' && v > 1e12) { const d = new Date(v); return d.toISOString().slice(0, 10); }
  let m;
  /* 2024-03-05 / 2024/03/05 / 2024.03.05 / 2024年3月5日（可带时间、星期、后缀） */
  if ((m = s.match(/^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?/))) return `${m[1]}-${window._pad2(m[2])}-${window._pad2(m[3])}`;
  /* 两位年：24年3月5日（<70 归 20xx，否则 19xx） */
  if ((m = s.match(/^(\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?/))) { const y = +m[1]; const yy = y < 70 ? '20' + y : '19' + y; return `${yy}-${window._pad2(m[2])}-${window._pad2(m[3])}`; }
  /* 紧凑 20240305 */
  if ((m = s.match(/^(\d{4})(\d{2})(\d{2})$/))) return `${m[1]}-${m[2]}-${m[3]}`;
  /* 美式 03/05/2024 */
  if ((m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/))) return `${m[3]}-${window._pad2(m[1])}-${window._pad2(m[2])}`;
  /* 无年份：3月5日 / 3-5 / 3/5 / 03月05日 → 统一成 M-D，不硬补年 */
  if ((m = s.match(/^(\d{1,2})\s*月\s*(\d{1,2})\s*日?$/))) return `${+m[1]}-${+m[2]}`;
  if ((m = s.match(/^(\d{1,2})[-/](\d{1,2})$/))) return `${+m[1]}-${+m[2]}`;
  return null;
};

/* ---------- 工具 ---------- */
const uid=(p='x')=>p+'_'+Math.random().toString(36).slice(2,9);
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const byId=(arr,id)=>(arr||[]).find(x=>x.id===id);
const num=v=>{const n=parseFloat(v);return isNaN(n)?0:n};

/* ---------- 音效（Web Audio 合成，克制） ---------- */
let _audioCtx=null, soundOn=true;
function beep(type){
  if(!soundOn) return;
  try{
    _audioCtx=_audioCtx||new (window.AudioContext||window.webkitAudioContext)();
    const ctx=_audioCtx, o=ctx.createOscillator(), g=ctx.createGain();
    const cfg={click:[880,320,.05,.07],ok:[660,990,.1,.09],err:[300,180,.14,.1],del:[400,120,.12,.09]}[type]||[880,320,.05,.07];
    o.type='sine';
    o.frequency.setValueAtTime(cfg[0],ctx.currentTime);
    o.frequency.exponentialRampToValueAtTime(cfg[1],ctx.currentTime+cfg[2]);
    g.gain.setValueAtTime(cfg[3],ctx.currentTime);
    g.gain.exponentialRampToValueAtTime(.001,ctx.currentTime+cfg[2]+.02);
    o.connect(g);g.connect(ctx.destination);
    o.start();o.stop(ctx.currentTime+cfg[2]+.03);
  }catch(e){}
}
document.addEventListener('click',e=>{ if(e.target.closest('.btn')) beep('click'); },true);

/* ---------- 提示 ---------- */
let _toastTimer=null;
function toast(msg,type){
  const el=document.getElementById('toast');
  el.textContent=msg; el.classList.add('show');
  if(type==='err') beep('err'); else beep('ok');
  clearTimeout(_toastTimer);
  _toastTimer=setTimeout(()=>el.classList.remove('show'),1900);
}

/* ---------- 示例数据 ---------- */
function seedDB(){
  // 数据池表：城市价格表 + 数量表
  const priceTable={
    id:uid('t'),name:'各城市价格表',emoji:'💰',
    fields:[{id:'f_city',name:'城市',type:'text'},{id:'f_price',name:'价格',type:'number'}],
    records:[
      {id:uid('r'),cells:{f_city:'北京',f_price:5}},
      {id:uid('r'),cells:{f_city:'上海',f_price:6}},
      {id:uid('r'),cells:{f_city:'广州',f_price:4}},
      {id:uid('r'),cells:{f_city:'深圳',f_price:7}}
    ]
  };
  const qtyTable={
    id:uid('t'),name:'各城市数量表',emoji:'📦',
    fields:[{id:'f_city',name:'城市',type:'text'},{id:'f_qty',name:'数量',type:'number'}],
    records:[
      {id:uid('r'),cells:{f_city:'北京',f_qty:100}},
      {id:uid('r'),cells:{f_city:'上海',f_qty:200}},
      {id:uid('r'),cells:{f_city:'广州',f_qty:300}},
      {id:uid('r'),cells:{f_city:'深圳',f_qty:150}}
    ]
  };
  // 分析场景：成本分析
  const page={
    id:uid('pg'),name:'成本汇总',sourceTableId:priceTable.id,
    nodes:[],links:[],calcFields:[],
    extraFields:[],extraCells:{},extraRows:0
  };
  const scenario={
    id:uid('sc'),name:'成本分析',emoji:'📊',color:'#6d8cff',
    params:[{id:uid('p'),name:'折扣率',value:0.9,desc:'全场统一折扣'}],
    pages:[page]
  };
  return {
    meta:{version:1,name:'我的数据工作台',createdAt:Date.now()},
    pool:[priceTable,qtyTable],
    scenarios:[scenario],
    ui:{view:'scenario',scenarioId:scenario.id,pageId:page.id}
  };
}

/* ---------- 存储 ---------- */
const LS_KEY='data_workbench_v1';
let DB=null;
function persist(){
  document.getElementById('saveDot').textContent='● 保存中…';
  clearTimeout(_saveTimer);
  _saveTimer=setTimeout(()=>{
    try{localStorage.setItem(LS_KEY,JSON.stringify(DB));document.getElementById('saveDot').textContent='● 已保存 ✓';}
    catch(e){document.getElementById('saveDot').textContent='● 保存失败';toast('保存失败：存储空间不足','err');}
  },200);
}
let _saveTimer=null;
const _undo=[],_redo=[];
let _histLock=false;
function snapshot(){ if(_histLock)return; _undo.push(JSON.stringify(DB)); if(_undo.length>60)_undo.shift(); _redo.length=0; }
function undo(){
  if(!_undo.length)return toast('没有可撤销的操作');
  _redo.push(JSON.stringify(DB)); DB=JSON.parse(_undo.pop());
  _histLock=true;persist();renderAll();_histLock=false;toast('已撤销');
}
function redo(){
  if(!_redo.length)return toast('没有可重做的操作');
  _undo.push(JSON.stringify(DB)); DB=JSON.parse(_redo.pop());
  _histLock=true;persist();renderAll();_histLock=false;toast('已重做');
}
function loadDB(){
  try{const s=localStorage.getItem(LS_KEY);if(s){const d=JSON.parse(s);if(d&&d.pool&&d.scenarios)return d;}}catch(e){}
  return seedDB();
}

/* ---------- 当前上下文 ---------- */
function curScenario(){return byId(DB.scenarios,DB.ui.scenarioId)||DB.scenarios[0];}
function curPage(){const s=curScenario();return s?(byId(s.pages,DB.ui.pageId)||s.pages[0]):null;}
function curTable(){return byId(DB.pool,DB.ui.view==='pool'?DB.ui.tableId:null);}

/* ---------- Sheet单元格：统一读（源表基线 + 覆盖层 + 自定义列） ---------- */
function pageSource(p){return (typeof window.findTable==='function')?window.findTable(p&&p.sourceTableId):byId(DB.pool,p&&p.sourceTableId);}
function pageRowCount(p){const s=pageSource(p);return (s?s.records.length:0)+(p.extraRows||0);}
function pageCellValue(p,fid,i){
  if(p.extraCells&&p.extraCells[fid]&&p.extraCells[fid][i]!==undefined)return p.extraCells[fid][i];
  const s=pageSource(p);
  if(s&&s.records[i]&&s.records[i].cells[fid]!==undefined)return s.records[i].cells[fid];
  return '';
}

/* ==================================================================
   计算引擎：节点图求值（支持标量/数组广播）
   ================================================================== */
// 节点输出：标量 number 或 数组 number[]
// 节点类型：column / param / const / op
function evalNode(node,page,scenario,memo){
  if(memo[node.id]!==undefined) return memo[node.id];
  let out=0;
  if(node.type==='column'){
    if(node.tableId==='@'){
      // 本Sheet的列（源字段或自定义列），逐行取值
      const n=pageRowCount(page);out=[];
      for(let i=0;i<n;i++) out.push(num(pageCellValue(page,node.fieldId,i)));
    }else{
      const t=(typeof window.findTable==='function')?window.findTable(node.tableId):byId(DB.pool,node.tableId);
      if(t) out=t.records.map(r=>num(r.cells[node.fieldId]));
    }
  }else if(node.type==='param'){
    const p=byId(scenario.params,node.paramId);
    out=p?num(p.value):0;
  }else if(node.type==='const'){
    out=num(node.value);
  }else if(node.type==='op'){
    const ins=(page.links||[]).filter(l=>l.to===node.id).sort((a,b)=>a.port-b.port);
    const vals=ins.map(l=>{const src=byId(page.nodes,l.from);return src?evalNode(src,page,scenario,memo):0;});
    const op=node.op;
    if(op==='sum'){ out=Array.isArray(vals[0])?vals[0].reduce((a,b)=>a+b,0):num(vals[0]); }
    else if(op==='avg'){ const a=Array.isArray(vals[0])?vals[0]:[num(vals[0])]; out=a.length?a.reduce((x,y)=>x+y,0)/a.length:0; }
    else{
      const a=vals[0],b=vals[1];
      out=broadcast(a,b,op);
    }
  }
  memo[node.id]=out;
  return out;
}
// 广播：数×表、表×数、表×表、数×数
function broadcast(a,b,op){
  const f=(x,y)=>op==='add'?x+y:op==='sub'?x-y:op==='mul'?x*y:op==='div'?(y===0?0:x/y):0;
  const A=Array.isArray(a),B=Array.isArray(b);
  if(!A&&!B) return f(num(a),num(b));
  if(!A&&B) return b.map(y=>f(num(a),num(y)));
  if(A&&!B) return a.map(x=>f(num(x),num(b)));
  // 数组×数组：按位置，长度取较小
  const n=Math.min(a.length,b.length), r=[];
  for(let i=0;i<n;i++) r.push(f(num(a[i]),num(b[i])));
  return r;
}
function runNodes(page,scenario){
  const memo={};
  page.calcFields.forEach(cf=>{
    const n=byId(page.nodes,cf.nodeId);
    if(n) cf.result=evalNode(n,page,scenario,{});
  });
  // 顺便算所有节点用于显示
  page.nodes.forEach(n=>{ try{ n._val=evalNode(n,page,scenario,{}); }catch(e){ n._val='ERR'; } });
}

/* ==================================================================
   渲染
   ================================================================== */
function renderAll(){ renderTabs(); renderSidebar(); renderWS(); }
/* [历史版本 v1 —— 已被后面同名定义覆盖，改动不会生效，仅留作参考] */
function renderTabs(){
  const el=document.getElementById('scenarioTabs');
  el.innerHTML=DB.scenarios.map(s=>
    `<div class="scenario-tab ${s.id===DB.ui.scenarioId?'active':''}" onclick="App.switchScenario('${s.id}')">
      <span class="dot" style="background:${s.color}"></span>${esc(s.name)}
    </div>`).join('');
}
function renderSidebar(){
  const v=DB.ui.view,s=curScenario();
  let html=`<div class="side-title">工作台</div>
    <div class="nav-item ${v==='pool'?'active':''}" onclick="App.goPool()"><span class="ic">🗄️</span>数据池<span class="badge">${DB.pool.length}</span></div>
    <div class="nav-item ${v==='params'?'active':''}" onclick="App.goParams()"><span class="ic">⚙️</span>参数中心<span class="badge">${s?s.params.length:0}</span></div>
    <div class="side-sep"></div>
    <div class="side-title">当前场景 · ${esc(s?s.name:'')}</div>`;
  if(s){
    html+=s.pages.map(p=>
      `<div class="nav-item ${v==='scenario'&&p.id===DB.ui.pageId?'active':''}" onclick="App.switchPage('${p.id}')">
        <span class="ic">📄</span>${esc(p.name)}
      </div>`).join('');
    html+=`<div class="nav-item" onclick="App.newPage()"><span class="ic">＋</span>新建Sheet</div>`;
  }
  html+=`<div class="side-sep"></div>
    <div class="nav-item" onclick="App.undo()"><span class="ic">↶</span>撤销</div>
    <div class="nav-item" onclick="App.redo()"><span class="ic">↷</span>重做</div>
    <div class="nav-item" onclick="App.toggleSound()"><span class="ic">🔊</span>${soundOn?'音效：开':'音效：关'}</div>
    <div class="side-foot">数据存于本机 · 可随时导出备份<br>所有引用用 ID，改名不会错乱</div>`;
  document.getElementById('sidebar').innerHTML=html;
}
function renderWS(){
  const v=DB.ui.view;
  if(v==='pool') renderPool();
  else if(v==='params') renderParams();
  else renderScenario();
}

/* ---------- 数据池 ---------- */
function renderPool(){
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">🗄️</span>数据池</div>
    <div class="ws-actions">
      <button class="btn primary sm" onclick="App.openImport()">＋ 导入表格</button>
    </div>`;
  const el=document.getElementById('wsBody');
  if(!DB.pool.length){
    el.innerHTML=`<div class="card"><div class="empty"><div class="icon">🗄️</div><h3>数据池是空的</h3>
      <p>导入 CSV 或 Excel 文件，数据只存一次，多个分析场景共用。<br>点击右上角"导入表格"开始。</p>
      <button class="btn primary" style="margin-top:16px" onclick="App.openImport()">导入第一个表格</button></div></div>`;
    return;
  }
  el.innerHTML=`<div class="grid-cards">`+DB.pool.map(t=>`
    <div class="stat-card" onclick="App.viewTable('${t.id}')">
      <div class="t">${(window.IC&&window.IC.db)?`<span class="tb-ic">${window.IC.db}</span>`:t.emoji}${esc(t.name)}</div>
      <div class="m">${t.fields.length} 个字段 · ${t.records.length} 行</div>
      <div class="big">${t.records.length} <span style="font-size:12px;color:var(--txt3)">行</span></div>
    </div>`).join('')+`</div>`+
    (DB.ui.tableId?renderTableView(byId(DB.pool,DB.ui.tableId)):'');
}
function renderTableView(t){
  if(!t)return '';
  return `<div class="card" style="margin-top:18px">
    <h3>${t.emoji||'📋'} ${esc(t.name)} <span style="font-size:11px;color:var(--txt3);font-weight:400">预览 · 前 8 行</span></h3>
    <div class="tbl-wrap" style="margin-top:12px"><table class="tbl"><thead><tr>
      ${t.fields.map(f=>`<th>${esc(f.name)}<span class="ftype">${f.type==='number'?'数字':'文本'}</span></th>`).join('')}
    </tr></thead><tbody>
      ${t.records.slice(0,8).map(r=>`<tr>${t.fields.map(f=>`<td>${esc(r.cells[f.id])}</td>`).join('')}</tr>`).join('')}
    </tbody></table></div>
  </div>`;
}

/* ---------- 参数中心 ---------- */
function renderParams(){
  const s=curScenario();
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">⚙️</span>参数中心</div>
    <div class="ws-actions"><button class="btn primary sm" onclick="App.editParam()">＋ 新建参数</button></div>`;
  const el=document.getElementById('wsBody');
  el.innerHTML=`<div class="card">
    <h3>全局参数 · ${esc(s?s.name:'')}</h3>
    <div class="desc">参数是"全局开关"——节点引用参数后，在这里改一处，所有用到它的计算自动跟着变。</div>
    ${s&&s.params.length?`<div class="tbl-wrap"><table class="tbl"><thead><tr><th>参数名</th><th>值</th><th>说明</th><th style="width:90px">操作</th></tr></thead><tbody>
      ${s.params.map(p=>`<tr><td><b>${esc(p.name)}</b></td><td><span class="calc-cell">${esc(p.value)}</span></td><td>${esc(p.desc||'-')}</td>
        <td><div class="row-actions"><span class="mini-ic" onclick="App.editParam('${p.id}')" title="编辑">✎</span><span class="mini-ic del" onclick="App.delParam('${p.id}')" title="删除">✕</span></div></td></tr>`).join('')}
    </tbody></table></div>`:`<div class="empty" style="padding:30px"><div class="icon">⚙️</div><p>还没有参数。新建一个，比如"折扣率 0.9"。</p></div>`}
  </div>`;
}

/* ---------- 分析场景 ---------- */
function renderScenario(){
  const s=curScenario(),p=curPage();
  if(!s||!p){
    document.getElementById('wsHead').innerHTML=`<div class="ws-title">分析场景</div>`;
    document.getElementById('wsBody').innerHTML=`<div class="card"><div class="empty"><div class="icon">📊</div><h3>还没有分析场景</h3><p>新建一个场景来做分析。</p><button class="btn primary" style="margin-top:16px" onclick="App.newScenario()">新建场景</button></div></div>`;
    return;
  }
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">${s.emoji||'📊'}</span>${esc(s.name)}</div>
    <div class="ws-actions">
      <button class="btn sm" onclick="App.toggleMode()" id="modeBtn">${p._mode==='node'?'📄 看表格':'🧩 搭节点'}</button>
      <button class="btn sm" onclick="App.editPage('${p.id}')">✎ 重命名</button>
    </div>`;
  const mode=p._mode||'table';
  let html=`<div class="page-tabs">
    ${s.pages.map(pg=>`<div class="page-tab ${pg.id===p.id?'active':''}" onclick="App.switchPage('${pg.id}')">${esc(pg.name)}</div>`).join('')}
    <div class="page-tab" onclick="App.newPage()">＋ 数据表</div>
  </div>`;
  html+= mode==='node'?renderNodeEditor(p,s):renderDataTable(p,s);
  document.getElementById('wsBody').innerHTML=html;
  if(mode==='node') drawLinks(p);
}

/* ---------- Sheet表格 ---------- */
function renderDataTable(p,s){
  const src=pageSource(p);
  const calcCols=(p.calcFields||[]).filter(c=>!c.hidden);
  const extraFields=(p.extraFields||[]).filter(f=>!f.hidden);
  const rowCount=pageRowCount(p);
  const head=`<div class="ws-actions" style="margin-bottom:12px;flex-wrap:wrap">
      <button class="btn sm" onclick="App.bindSource()">📋 数据源</button>
      <button class="btn sm" onclick="App.addColumn()">＋ 新增列</button>
      <button class="btn sm" onclick="App.addRow()">＋ 新增行</button>
      <button class="btn sm primary" onclick="App.runCalc()">▶ 运行计算</button>
      <button class="btn sm" onclick="App.toggleMode()">🧩 搭节点</button>
    </div>`;
  if(!src&&!extraFields.length&&!calcCols.length) return `<div class="card">${head}<div class="empty"><div class="icon">📄</div><h3>还没有数据</h3><p>绑定数据池的一张表，或手动新增列开始录入。</p></div></div>`;
  const hidden=p.hiddenFields||[];
  const srcFields=src?src.fields.filter(f=>!f.hidden&&!hidden.includes(f.id)).map(f=>{const o=(p.fieldOverrides||{})[f.id];return o?{...f,name:o.name,type:o.type}:f;}):[];
  return `<div class="card">
    <h3>📄 ${esc(p.name)} <span style="font-size:11px;color:var(--txt3);font-weight:400">${src?'数据源：'+esc(src.name):'手动录入'}</span></h3>
    <div class="desc" style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:4px">
      <span>点单元格即可编辑。列头 ▾ 可重命名/隐藏/删除。蓝色列是节点计算结果。</span>
    </div>
    ${head}
    ${rowCount?`<div class="tbl-wrap"><table class="tbl"><thead><tr>
      ${srcFields.map(f=>`<th>${colMenu(f,'src')}</th>`).join('')}
      ${extraFields.map(f=>`<th>${colMenu(f,'extra')}</th>`).join('')}
      ${calcCols.map(c=>`<th><span class="calc-tag">${esc(c.name)}</span><span class="col-menu" onclick="App.colMenu('calc','${c.id}')">▾</span><span class="ftype">计算</span></th>`).join('')}
      <th style="width:40px"></th>
    </tr></thead><tbody>
      ${Array.from({length:rowCount},(_,i)=>`<tr>
        ${srcFields.map(f=>`<td onclick="App.editCell('${f.id}',${i})" title="点击编辑">${esc(pageCellValue(p,f.id,i))}</td>`).join('')}
        ${extraFields.map(f=>`<td onclick="App.editCell('${f.id}',${i})" title="点击编辑">${esc(pageCellValue(p,f.id,i))}</td>`).join('')}
        ${calcCols.map(c=>{const v=c.result;const arr=Array.isArray(v)?v:[];const cell=arr[i]!==undefined?arr[i]:(!Array.isArray(v)&&i===0?v:'');return `<td class="calc-cell">${cell!==''?(Math.round(num(cell)*100)/100):''}</td>`;}).join('')}
        <td><span class="mini-ic del" onclick="App.delRow(${i})" title="删除此行">✕</span></td>
      </tr>`).join('')}
    </tbody></table></div>`:`<div class="empty" style="padding:24px"><p>还没有行，点"＋ 新增行"开始。</p></div>`}
    <div class="hint" style="margin-top:10px">
      共 ${rowCount} 行 · ${srcFields.length} 个源字段 · ${extraFields.length} 个自定义列 · ${calcCols.length} 个计算列
      ${(p.hiddenCount||0)?` · <a href="javascript:void(0)" onclick="App.showHidden()">显示 ${p.hiddenCount} 个已隐藏列</a>`:''}
    </div>
  </div>`;
}
function colMenu(f,kind){
  return `<span onclick="App.editField('${f.id}','${kind}')" title="点击编辑字段">${esc(f.name)}</span><span class="col-menu" onclick="App.colMenu('${kind}','${f.id}')">▾</span><span class="ftype">${f.type==='number'?'数字':'文本'}</span>`;
}

/* ---------- 节点编辑器 ---------- */
function renderNodeEditor(p,s){
  const nodeColor={column:'#6d8cff',param:'#3ddc97',const:'#ffb84d',op:'#9b6dff'};
  const nodeName={column:'📊 列',param:'⚙️ 参数',const:'🔢 数值',op:'➗ 运算'};
  let nodesHtml=(p.nodes||[]).map(n=>{
    const c=nodeColor[n.type];
    let body='';
    if(n.type==='column'){
      const _srcTables=(typeof window.allTables==='function')?window.allTables():DB.pool;
      const opts=_srcTables.map(t=>`<optgroup label="${t._clean?'🧼清洗·':''}${esc(t.name)}">${t.fields.map(f=>`<option value="${t.id}|${f.id}" ${t.id===n.tableId&&f.id===n.fieldId?'selected':''}>${esc(f.name)}</option>`).join('')}</optgroup>`).join('');
      // 本Sheet的列（源字段 + 自定义列），用 @ 前缀
      const src=pageSource(p);
      const local=[];
      if(src)src.fields.forEach(f=>local.push(`<option value="@|${f.id}" ${n.tableId==='@'&&n.fieldId===f.id?'selected':''}>${esc((p.fieldOverrides||{})[f.id]?.name||f.name)}（本页）</option>`));
      (p.extraFields||[]).forEach(f=>local.push(`<option value="@|${f.id}" ${n.tableId==='@'&&n.fieldId===f.id?'selected':''}>${esc(f.name)}（本页）</option>`));
      body=`<select onchange="App.nodeColumn(this.value,'${n.id}')"><option value="">选择列…</option>${local.length?`<optgroup label="本Sheet">${local.join('')}</optgroup>`:''}${opts}</select>`;
    }else if(n.type==='param'){
      body=`<select onchange="App.nodeParam(this.value,'${n.id}')"><option value="">选择参数…</option>${s.params.map(x=>`<option value="${x.id}" ${x.id===n.paramId?'selected':''}>${esc(x.name)} = ${esc(x.value)}</option>`).join('')}</select>`;
    }else if(n.type==='const'){
      body=`<input type="number" step="any" value="${esc(n.value)}" onchange="App.nodeConst(this.value,'${n.id}')" placeholder="数值">`;
    }else if(n.type==='op'){
      const ops=[['add','＋ 加'],['sub','－ 减'],['mul','× 乘'],['div','÷ 除'],['sum','Σ 求和'],['avg','∅ 平均']];
      body=`<select onchange="App.nodeOp(this.value,'${n.id}')">${ops.map(o=>`<option value="${o[0]}" ${o[0]===n.op?'selected':''}>${o[1]}</option>`).join('')}</select>
        <div class="node-inputs-label">左侧两个端口接输入 ${['sum','avg'].includes(n.op)?'(1个)':'(2个)'}</div>`;
    }
    const hasIn=(n.type==='op');
    const val=n._val!==undefined?(Array.isArray(n._val)?'['+n._val.slice(0,4).map(x=>Math.round(x*100)/100).join(', ')+(n._val.length>4?'…':'')+']':(typeof n._val==='number'?Math.round(n._val*100)/100:n._val)):'—';
    return `<div class="node ${n._sel?'selected':''}" id="node_${n.id}" style="left:${n.x}px;top:${n.y}px" onmousedown="App.nodeDragStart(event,'${n.id}')">
      <div class="node-head" style="background:${c}22;color:${c}">${nodeName[n.type]}<span class="xh" onclick="event.stopPropagation();App.delNode('${n.id}')" title="删除">×</span></div>
      <div class="node-body">${body}<div class="node-val">= ${val}</div></div>
      ${hasIn?`<div class="port in top-in" data-node="${n.id}" data-port="0" title="输入1"></div><div class="port in" style="bottom:16px;top:auto" data-node="${n.id}" data-port="1" title="输入2"></div>`:''}
      <div class="port out" data-node="${n.id}" data-port="out" title="输出"></div>
    </div>`;
  }).join('');

  return `<div class="card" style="padding:14px">
    <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:12px">
      <span style="font-size:12px;color:var(--txt2);font-weight:600">添加节点：</span>
      <button class="btn sm" onclick="App.addNode('column')">📊 列</button>
      <button class="btn sm" onclick="App.addNode('param')">⚙️ 参数</button>
      <button class="btn sm" onclick="App.addNode('const')">🔢 数值</button>
      <button class="btn sm" onclick="App.addNode('op')">➗ 运算</button>
      <span style="flex:1"></span>
      <button class="btn primary sm" onclick="App.runCalc()">▶ 运行计算</button>
      <button class="btn sm" onclick="App.toggleMode()">📄 看结果表</button>
      <button class="btn sm" onclick="App.clearNodes()">清空</button>
    </div>
    <div class="hint" style="margin-bottom:10px">从节点右侧圆点拖到另一个节点左侧圆点连线。列/参数是数据源，运算节点做加减乘除。<b style="color:var(--ok)">点"运行计算"会自动把每个运算节点的结果变成表格里的列，并切回表格给你看。</b></div>
    <div class="node-canvas" id="nodeCanvas">
      <svg class="node-svg" id="nodeSvg"></svg>
      ${nodesHtml}
    </div>
    <div style="margin-top:12px;display:flex;gap:8px;align-items:center;flex-wrap:wrap">
      <span style="font-size:12px;color:var(--txt2)">输出列：</span>
      ${(p.calcFields||[]).map(c=>`<span class="tag">${esc(c.name)} ← 节点 ${c.nodeId.slice(-4)} <span style="cursor:pointer" onclick="App.removeCalc('${c.id}')">✕</span></span>`).join('')||'<span style="font-size:11px;color:var(--txt3)">暂无，选中一个节点后点"设为输出列"</span>'}
      <button class="btn sm" onclick="App.setOutput()" ${!(p.nodes||[]).some(n=>n._sel)?'disabled':''}>设为输出列</button>
    </div>
  </div>`;
}
function drawLinks(p){
  const svg=document.getElementById('nodeSvg');if(!svg)return;
  const canvas=document.getElementById('nodeCanvas');if(!canvas)return;
  let s='';
  (p.links||[]).forEach(l=>{
    const from=document.querySelector(`.port.out[data-node="${l.from}"]`);
    const to=document.querySelector(`.port.in[data-node="${l.to}"][data-port="${l.port}"]`);
    if(!from||!to)return;
    const r1=from.getBoundingClientRect(),r2=to.getBoundingClientRect(),rc=canvas.getBoundingClientRect();
    const x1=r1.left+r1.width/2-rc.left,y1=r1.top+r1.height/2-rc.top;
    const x2=r2.left+r2.width/2-rc.left,y2=r2.top+r2.height/2-rc.top;
    const mx=(x1+x2)/2;
    s+=`<path d="M${x1},${y1} C${mx},${y1} ${mx},${y2} ${x2},${y2}" fill="none" stroke="rgba(124,156,255,.7)" stroke-width="2.5"/>`;
    s+=`<circle cx="${x2}" cy="${y2}" r="3.5" fill="#6d8cff"/>`;
  });
  svg.innerHTML=s;
}

/* ==================================================================
   模态框
   ================================================================== */
function openModal(title,body,foot){
  document.getElementById('modalHead').innerHTML=`${title}<span class="x" onclick="App.closeModal()">×</span>`;
  document.getElementById('modalBody').innerHTML=body;
  document.getElementById('modalFoot').innerHTML=foot;
  document.getElementById('modalMask').classList.add('show');
  /* 弹窗打开后自动把光标放进第一个可输入控件：避免"弹窗出来了却打不进字" */
  setTimeout(()=>{
    const mb=document.getElementById('modalBody');
    if(!mb)return;
    const el=mb.querySelector('input:not([type=checkbox]):not([type=radio]):not([type=hidden]):not([disabled]):not([readonly]),textarea');
    if(!el)return;
    try{
      el.focus();
      if(el.tagName==='INPUT'&&(el.type==='text'||el.type==='number'||el.type==='date'||!el.type)&&el.select)el.select();
    }catch(_){}
  },30);
}
function closeModal(){document.getElementById('modalMask').classList.remove('show');}
document.getElementById('modalMask').addEventListener('click',e=>{if(e.target.id==='modalMask')closeModal();});
/* 单行输入框里按回车 = 点主按钮，省得用户不知道要点保存 */
document.getElementById('modalMask').addEventListener('keydown',e=>{
  if(e.key!=='Enter')return;
  const t=e.target;
  if(!t||t.tagName!=='INPUT')return;
  const b=document.querySelector('#modalFoot .btn.primary');
  if(b){e.preventDefault();b.click();}
});

/* ==================================================================
   CSV 解析
   ================================================================== */
function parseCSV(text){
  // 支持带引号字段
  const rows=[];let cur='',row=[],inQ=false;
  for(let i=0;i<text.length;i++){
    const c=text[i];
    if(c==='"'){ if(inQ&&text[i+1]==='"'){cur+='"';i++;}else inQ=!inQ; }
    else if(c===','&&!inQ){row.push(cur);cur='';}
    else if(c==='\n'&&!inQ){row.push(cur);rows.push(row);row=[];cur='';}
    else if(c==='\r'&&!inQ){}
    else cur+=c;
  }
  if(cur!==''||row.length){row.push(cur);rows.push(row);}
  return rows.filter(r=>r.some(c=>String(c).trim()!==''));
}

/* ==================================================================
   App 控制器
   ================================================================== */
const App={
  /* 导航 */
  goPool(){DB.ui.view='pool';persist();renderAll();},
  goParams(){DB.ui.view='params';persist();renderAll();},
  viewTable(id){DB.ui.tableId=id;renderAll();},
  switchScenario(id){DB.ui.scenarioId=id;const s=byId(DB.scenarios,id);DB.ui.pageId=s?s.pages[0]?.id:null;DB.ui.view='scenario';persist();renderAll();},
  switchPage(id){DB.ui.pageId=id;DB.ui.view='scenario';persist();renderAll();},
  toggleMode(){const p=curPage();if(!p)return;p._mode=p._mode==='node'?'table':'node';renderAll();},
  toggleSound(){soundOn=!soundOn;renderSidebar();toast(soundOn?'音效已开':'音效已关');},

  /* 场景 / Sheet */
  newScenario(){
    snapshot();
    const s={id:uid('sc'),name:'新项目',emoji:'📈',color:'#6d8cff',params:[],pages:[]};
    const p={id:uid('pg'),name:'Sheet 1',sourceTableId:DB.pool[0]?.id||null,nodes:[],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0};
    s.pages.push(p);DB.scenarios.push(s);
    DB.ui.scenarioId=s.id;DB.ui.pageId=p.id;DB.ui.view='scenario';
    persist();renderAll();toast('已新建项目');
  },
  newPage(){
    snapshot();
    const s=curScenario();if(!s)return;
    const p={id:uid('pg'),name:'Sheet '+(s.pages.length+1),sourceTableId:DB.pool[0]?.id||null,nodes:[],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0};
    s.pages.push(p);DB.ui.pageId=p.id;DB.ui.view='scenario';
    persist();renderAll();toast('已新建Sheet');
  },
  editPage(id){
    const s=curScenario(),p=byId(s.pages,id);if(!p)return;
    openModal('重命名Sheet',
      `<div class="field"><label>Sheet名称</label><input id="pgName" value="${esc(p.name)}"></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.savePageName('${id}')">保存</button>`);
  },
  savePageName(id){
    const p=byId(curScenario().pages,id);p.name=document.getElementById('pgName').value.trim()||p.name;
    snapshot();persist();closeModal();renderAll();toast('已保存');
  },
  bindSource(){
    const p=curPage();if(!p)return;
    const _ts=(typeof window.allTables==='function')?window.allTables():DB.pool;
    openModal('选择数据源',
      `<div class="field"><label>从数据池或清洗结果选择一张表（数据只导一次，多场景共用）</label>
        <select id="srcSel">${_ts.map(t=>`<option value="${t.id}" ${t.id===p.sourceTableId?'selected':''}>${t._clean?'🧼清洗·':''}${t.emoji||'📋'} ${esc(t.name)}（${t.records.length} 行）</option>`).join('')}</select></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveSource()">确定</button>`);
  },
  saveSource(){
    const p=curPage();p.sourceTableId=document.getElementById('srcSel').value;
    snapshot();persist();closeModal();renderAll();toast('数据源已绑定');
  },

  /* 参数 */
  editParam(id){
    const s=curScenario(),p=id?byId(s.params,id):null;
    openModal(p?'编辑参数':'新建参数',
      `<div class="field"><label>参数名</label><input id="pName" value="${esc(p?p.name:'')}" placeholder="如：折扣率"></div>
       <div class="field"><label>值（数字）</label><input id="pVal" type="number" step="any" value="${esc(p?p.value:'')}" placeholder="如：0.9"></div>
       <div class="field"><label>说明</label><input id="pDesc" value="${esc(p?p.desc:'')}" placeholder="这个参数干什么用的"></div>
       <div class="hint">参数改一处，所有引用它的节点自动跟着变。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveParam('${id||''}')">保存</button>`);
  },
  saveParam(id){
    const s=curScenario(),name=document.getElementById('pName').value.trim(),val=num(document.getElementById('pVal').value),desc=document.getElementById('pDesc').value.trim();
    if(!name)return toast('请输入参数名','err');
    snapshot();
    if(id){const p=byId(s.params,id);Object.assign(p,{name,value:val,desc});}
    else s.params.push({id:uid('p'),name,value:val,desc});
    persist();closeModal();renderAll();toast('参数已保存');
  },
  delParam(id){
    const s=curScenario();
    snapshot();
    s.params=s.params.filter(p=>p.id!==id);
    /* B5：清理各页 param 节点对该参数的引用，避免残留旧 id 断链 */
    (s.pages||[]).forEach(pg=>{
      (pg.nodes||[]).forEach(n=>{
        if(n.type==='param'&&n.paramId===id){n.paramId='';n._broken='参数已删除';}
      });
    });
    persist();renderAll();toast('参数已删除');
  },

  /* 导入 */
  openImport(){
    openModal('导入数据到数据池',
      `<div class="field"><label>表格名称（可留空，用文件名）</label><input id="impName" placeholder="如：2025年销售数据"></div>
       <div class="field"><label>选择 CSV 文件</label><button class="btn" onclick="document.getElementById('fileInput').click()">选择文件…</button></div>
       <div id="impPreview" class="hint">支持 CSV（UTF-8）。Excel 请先另存为 CSV。导入后可做字段映射。</div>
       <input type="hidden" id="impData" value="">`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.doImport()">导入</button>`);
  },
  handleFile(file){
    const reader=new FileReader();
    reader.onload=()=>{
      const text=reader.result;
      const rows=parseCSV(text);
      if(rows.length<1)return toast('文件是空的','err');
      const head=rows[0],data=rows.slice(1);
      document.getElementById('impData').value=JSON.stringify({head,data});
      document.getElementById('impName').placeholder=file.name.replace(/\.csv$/i,'');
      document.getElementById('impPreview').innerHTML=`<b style="color:var(--ok)">✓ 已读取 ${data.length} 行，${head.length} 列</b><br>表头：${head.map(esc).join(' | ')}`;
    };
    reader.readAsText(file,'UTF-8');
  },
  doImport(){
    const raw=document.getElementById('impData').value;
    if(!raw)return toast('请先选择文件','err');
    const {head,data}=JSON.parse(raw);
    const name=document.getElementById('impName').value.trim()||'导入的表格';
    // 字段映射：表头作为字段名（第一版）；ID 用固定映射
    snapshot();
    const fields=head.map((h,i)=>({id:'f'+i,name:h.trim()||('列'+(i+1)),type:'text'}));
    // 猜数字列
    data.forEach(row=>{});
    fields.forEach(f=>{
      const idx=head.indexOf(f.name);
      const vals=data.map(r=>num(r[idx]));
      const allNum=data.every(r=>r[idx]!==''&&!isNaN(Number(r[idx])));
      if(allNum&&data.length)f.type='number';
    });
    const records=data.map(row=>({id:uid('r'),cells:Object.fromEntries(fields.map((f,i)=>[f.id,row[i]!==undefined?row[i]:'']))}));
    const t={id:uid('t'),name,emoji:'📋',fields,records};
    DB.pool.push(t);
    DB.ui.view='pool';DB.ui.tableId=t.id;
    persist();closeModal();renderAll();toast(`已导入「${name}」${records.length} 行`);
  },

  /* 节点操作 */
  addNode(type){
    snapshot();
    const p=curPage();if(!p)return;
    if(!p.nodes)p.nodes=[];if(!p.links)p.links=[];
    const n={id:uid('n'),type,x:60+(p.nodes.length%4)*190,y:60+Math.floor(p.nodes.length/4)*150};
    if(type==='column'){n.tableId=DB.pool[0]?.id;n.fieldId=DB.pool[0]?.fields[0]?.id;}
    if(type==='param'){n.paramId=curScenario().params[0]?.id;}
    if(type==='const'){n.value=1;}
    if(type==='op'){n.op='mul';}
    p.nodes.push(n);persist();renderAll();toast('已添加节点');
  },
  delNode(id){
    snapshot();const p=curPage();
    p.nodes=p.nodes.filter(n=>n.id!==id);
    p.links=p.links.filter(l=>l.from!==id&&l.to!==id);
    p.calcFields=(p.calcFields||[]).filter(c=>c.nodeId!==id);
    persist();renderAll();
  },
  nodeColumn(val,id){const p=curPage(),n=byId(p.nodes,id);const [t,f]=val.split('|');n.tableId=t;n.fieldId=f;snapshot();renderAll();},
  nodeParam(val,id){const p=curPage(),n=byId(p.nodes,id);n.paramId=val;snapshot();renderAll();},
  nodeConst(val,id){const p=curPage(),n=byId(p.nodes,id);n.value=val;snapshot();renderAll();},
  nodeOp(val,id){const p=curPage(),n=byId(p.nodes,id);n.op=val;snapshot();renderAll();},
  nodeDragStart(e,id){
    if(e.target.classList.contains('port'))return;
    const p=curPage(),n=byId(p.nodes,id);
    p.nodes.forEach(x=>x._sel=false);n._sel=true;
    const startX=e.clientX,startY=e.clientY,ox=n.x,oy=n.y;
    const el=document.getElementById('node_'+id);
    document.querySelectorAll('.node').forEach(x=>x.classList.remove('selected'));
    el.classList.add('selected');
    const move=ev=>{n.x=Math.max(0,ox+ev.clientX-startX);n.y=Math.max(0,oy+ev.clientY-startY);el.style.left=n.x+'px';el.style.top=n.y+'px';drawLinks(p);};
    const up=()=>{document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);persist();};
    document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
  },
  /* 表格编辑：加列 / 加行 / 改单元格 / 字段菜单 */
  addColumn(){
    const p=curPage();if(!p)return;
    openModal('新增列',
      `<div class="field"><label>列名</label><input id="cfName" placeholder="如：备注 / 数量"></div>
       <div class="field"><label>类型</label><select id="cfType"><option value="text">文本</option><option value="number">数字</option></select></div>
       <div class="hint">新增的列可直接在表格里填值，也可以在"搭节点"里当作数据源参与计算。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveColumn()">添加</button>`);
  },
  saveColumn(){
    const p=curPage(),name=document.getElementById('cfName').value.trim(),type=document.getElementById('cfType').value;
    if(!name)return toast('请输入列名','err');
    snapshot();
    p.extraFields=p.extraFields||[];p.extraCells=p.extraCells||{};
    const f={id:uid('f'),name,type};p.extraFields.push(f);p.extraCells[f.id]={};
    // 若还没有行，自动补一行方便录入
    if(!pageRowCount(p))p.extraRows=1;
    persist();closeModal();renderAll();toast('列已添加');
  },
  addRow(){
    const p=curPage();if(!p)return;snapshot();
    p.extraRows=(p.extraRows||0)+1;
    persist();renderAll();toast('已新增一行');
  },
  delRow(i){
    const p=curPage(),src=pageSource(p);if(!p)return;
    const base=src?src.records.length:0;
    if(i<base)return toast('源表行不能删除，只能删新增行','err');
    snapshot();p.extraRows=Math.max(0,(p.extraRows||0)-1);
    // 清理各列的该行数据并把后面的行前移
    const allCells=[p.extraCells].concat((p.calcFields||[]).map(c=>({[c.id]:c.result})));
    Object.keys(p.extraCells||{}).forEach(fid=>{delete p.extraCells[fid][i];});
    persist();renderAll();toast('已删除行');
  },
  editCell(fid,i){
    const p=curPage();if(!p)return;
    const cur=pageCellValue(p,fid,i);
    openModal('编辑单元格',
      `<div class="field"><label>第 ${i+1} 行的值</label><input id="cellVal" value="${esc(cur)}"></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveCell('${fid}',${i})">保存</button>`);
  },
  saveCell(fid,i){
    const p=curPage(),v=document.getElementById('cellVal').value;
    snapshot();p.extraCells=p.extraCells||{};p.extraCells[fid]=p.extraCells[fid]||{};p.extraCells[fid][i]=v;
    persist();closeModal();renderAll();
    if((p.calcFields||[]).length){runNodes(p,curScenario());persist();renderAll();}
    toast('已保存');
  },
  editField(fid,kind){
    const p=curPage();if(!p)return;
    let f,list;
    if(kind==='src'){const src=pageSource(p);f=src&&byId(src.fields,fid);list=src&&src.fields;}
    else if(kind==='extra'){f=byId(p.extraFields||[],fid);list=p.extraFields;}
    if(!f)return toast('字段不存在','err');
    openModal('编辑字段',
      `<div class="field"><label>字段名</label><input id="fldName" value="${esc(f.name)}"></div>
       <div class="field"><label>类型</label><select id="fldType"><option value="text" ${f.type==='text'?'selected':''}>文本</option><option value="number" ${f.type==='number'?'selected':''}>数字</option></select></div>
       ${kind==='src'?'<div class="hint">源表字段：改名/改类型只影响这个Sheet的显示与计算，不改动数据池原始数据。</div>':''}`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveField('${fid}','${kind}')">保存</button>`);
  },
  saveField(fid,kind){
    const p=curPage(),name=document.getElementById('fldName').value.trim(),type=document.getElementById('fldType').value;
    if(!name)return toast('请输入字段名','err');
    snapshot();
    // Sheet级字段覆盖（不动原始数据）
    p.fieldOverrides=p.fieldOverrides||{};
    p.fieldOverrides[fid]={name,type};
    if(kind==='extra'){const f=byId(p.extraFields,fid);if(f){f.name=name;f.type=type;}}
    persist();closeModal();renderAll();toast('字段已保存');
  },
  colMenu(kind,id){
    const label=kind==='calc'?'结果列':'字段';
    openModal(label+'操作',
      `<div class="desc">选择对这个${label}做什么：</div>
       <div style="display:flex;flex-direction:column;gap:8px;margin-top:12px">
        ${kind!=='calc'?`<button class="btn" onclick="App.closeModal();App.editField('${id}','${kind}')">✎ 重命名 / 改类型</button>`:''}
        <button class="btn" onclick="App.hideCol('${kind}','${id}')">🙈 隐藏此列</button>
        <button class="btn danger" onclick="App.delCol('${kind}','${id}')">🗑 删除此列</button>
       </div>`,
      `<button class="btn" onclick="App.closeModal()">关闭</button>`);
  },
  hideCol(kind,id){
    const p=curPage();snapshot();
    if(kind==='calc'){const c=byId(p.calcFields,id);if(c)c.hidden=true;}
    else if(kind==='extra'){const f=byId(p.extraFields,id);if(f)f.hidden=true;}
    else{p.hiddenFields=p.hiddenFields||[];if(!p.hiddenFields.includes(id))p.hiddenFields.push(id);p.hiddenCount=(p.hiddenFields.length);}
    persist();closeModal();renderAll();toast('列已隐藏');
  },
  showHidden(){
    const p=curPage();snapshot();p.hiddenFields=[];p.hiddenCount=0;
    (p.extraFields||[]).forEach(f=>f.hidden=false);(p.calcFields||[]).forEach(c=>c.hidden=false);
    persist();renderAll();
  },
  delCol(kind,id){
    const p=curPage();snapshot();
    if(kind==='calc')p.calcFields=(p.calcFields||[]).filter(c=>c.id!==id);
    else if(kind==='extra'){p.extraFields=(p.extraFields||[]).filter(f=>f.id!==id);if(p.extraCells)delete p.extraCells[id];}
    else toast('源表字段不能从数据池删除，已在此隐藏','ok'),(p.hiddenFields=p.hiddenFields||[]).push(id),p.hiddenCount=p.hiddenFields.length;
    persist();closeModal();renderAll();
  },
  setOutput(){
    const p=curPage();const n=(p.nodes||[]).find(x=>x._sel);if(!n)return;
    if(!p.calcFields)p.calcFields=[];
    const name=n.type==='op'?({add:'加法结果',sub:'减法结果',mul:'乘积',div:'商',sum:'求和',avg:'平均'}[n.op]):'计算结果';
    p.calcFields.push({id:uid('cf'),name,nodeId:n.id});
    snapshot();runNodes(p,curScenario());persist();renderAll();toast('已设为输出列，点"运行计算"生成结果');
  },
  removeCalc(id){const p=curPage();p.calcFields=p.calcFields.filter(c=>c.id!==id);snapshot();persist();renderAll();},
  clearCalc(){const p=curPage();p.calcFields=[];snapshot();persist();renderAll();},
  clearNodes(){if(!confirm('清空所有节点和连线？'))return;snapshot();const p=curPage();p.nodes=[];p.links=[];p.calcFields=[];persist();renderAll();},
  runCalc(){
    const p=curPage(),s=curScenario();
    // 找出所有运算节点，自动把它们的结果设为输出列（省去手动"设为输出列"）
    const opNodes=(p.nodes||[]).filter(n=>n.type==='op');
    if(!opNodes.length)return toast('请先搭节点：加一个运算节点并连线','err');
    if(!p.calcFields)p.calcFields=[];
    let added=0;
    opNodes.forEach(n=>{
      if(!p.calcFields.some(c=>c.nodeId===n.id)){
        const nm={add:'结果·加',sub:'结果·减',mul:'结果·乘',div:'结果·除',sum:'结果·求和',avg:'结果·平均'}[n.op]||'计算结果';
        p.calcFields.push({id:uid('cf'),name:nm,nodeId:n.id});added++;
      }
    });
    runNodes(p,s);
    p._mode='table';  // 自动切回表格，直接看到结果列
    snapshot();persist();renderAll();
    toast(added?`已生成 ${added} 个结果列 ✓`:'已更新结果列 ✓');
  },

  /* 连线：端口拖动 */
  initPorts(){
    document.addEventListener('mousedown',e=>{
      const port=e.target.closest('.port');if(!port)return;
      if(port.classList.contains('out')){
        e.stopPropagation();
        const p=curPage(),fromId=port.dataset.node;
        const svg=document.getElementById('nodeSvg'),canvas=document.getElementById('nodeCanvas');
        const r0=port.getBoundingClientRect(),rc=canvas.getBoundingClientRect();
        const x0=r0.left+r0.width/2-rc.left,y0=r0.top+r0.height/2-rc.top;
        let tmp=document.createElementNS('http://www.w3.org/2000/svg','path');
        tmp.setAttribute('fill','none');tmp.setAttribute('stroke','rgba(124,156,255,.5)');tmp.setAttribute('stroke-width','2');
        svg.appendChild(tmp);
        const move=ev=>{
          const x=ev.clientX-rc.left,y=ev.clientY-rc.top,mx=(x0+x)/2;
          tmp.setAttribute('d',`M${x0},${y0} C${mx},${y0} ${mx},${y} ${x},${y}`);
        };
        const up=ev=>{
          document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);tmp.remove();
          const tgt=document.elementFromPoint(ev.clientX,ev.clientY);
          const inPort=tgt&&tgt.closest('.port.in');
          if(inPort){
            const toId=inPort.dataset.node,pt=parseInt(inPort.dataset.port);
            if(toId!==fromId&&!p.links.some(l=>l.from===fromId&&l.to===toId&&l.port===pt)){
              snapshot();p.links.push({id:uid('l'),from:fromId,to:toId,port:pt});persist();drawLinks(p);toast('已连线');
            }
          }
        };
        document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
      }
    },true);
  },

  /* 导入导出 */
  exportJSON(){
    const blob=new Blob([JSON.stringify(DB,null,2)],{type:'application/json'});
    const a=document.createElement('a');a.href=URL.createObjectURL(blob);
    a.download='数据工作台备份_'+new Date().toISOString().slice(0,10)+'.json';a.click();
    toast('备份已下载');
  },
  importJSON(){
    const inp=document.createElement('input');inp.type='file';inp.accept='.json';
    inp.onchange=()=>{
      const f=inp.files[0];if(!f)return;
      const r=new FileReader();
      r.onload=()=>{
        let d;
        try{d=JSON.parse(r.result);}
        catch(e){return toast('文件格式不对：无法解析 JSON','err');}
        if(!d||!d.pool||!d.scenarios)return toast('备份缺少 pool/scenarios 字段','err');
        /* B6：兜底 ui、重置 scenarioId/pageId、走 upgradeDB、清撤销栈 */
        snapshot();
        d.ui=Object.assign({view:'scenario'},d.ui);
        DB=d;
        DB=window._DW_EXT.upgradeDB(DB);
        DB.ui.view='scenario';
        DB.ui.scenarioId=d.scenarios[0]?.id;
        DB.ui.pageId='';
        _undo.length=0;_redo.length=0;
        persist();renderAll();toast('备份已恢复');
      };
      r.readAsText(f);
    };
    inp.click();
  },

  undo,redo,
  closeModal
};

/* ---------- 启动 ---------- */
document.getElementById('fileInput').addEventListener('change',e=>{
  if(e.target.files[0])App.handleFile(e.target.files[0]);
  e.target.value='';
});
window.addEventListener('resize',()=>{const p=curPage();if(p&&p._mode==='node')drawLinks(p);});
document.addEventListener('keydown',e=>{
  if((e.ctrlKey||e.metaKey)&&e.key==='z'){e.preventDefault();e.shiftKey?App.redo():App.undo();}
  if((e.ctrlKey||e.metaKey)&&e.key==='y'){e.preventDefault();App.redo();}
  if(e.key==='Escape')closeModal();
});
DB=loadDB();
if(!DB.ui)DB.ui={view:'scenario',scenarioId:DB.scenarios[0]?.id,pageId:DB.scenarios[0]?.pages[0]?.id};
App.initPorts();
renderAll();

/* ==================================================================
   完整规格扩展包 v2 —— 数据清洗 / 图表 / 搜索 / 备份 / 输出 / 增强
   以追加方式挂载，不改动已验证的核心逻辑
   ================================================================== */
(function(){ try{
'use strict';

/* ---------- CSS 注入 ---------- */
const _st=document.createElement('style');
_st.textContent=`
.view-tabs{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:14px}
.view-tabs .vt{padding:7px 14px;border-radius:8px;background:var(--card2);border:1px solid var(--line);color:var(--txt2);font-size:12px;cursor:pointer;white-space:nowrap;transition:.18s}
.view-tabs .vt:hover{border-color:var(--accent);color:var(--txt)}
.view-tabs .vt.active{background:linear-gradient(135deg,rgba(109,140,255,.22),rgba(155,109,255,.16));border-color:var(--accent);color:#fff}
.tag-chip{display:inline-flex;align-items:center;gap:4px;padding:3px 9px;border-radius:20px;background:rgba(109,140,255,.13);border:1px solid rgba(109,140,255,.3);color:#a9bcff;font-size:11px;white-space:nowrap}
.stat-mini{display:inline-flex;flex-direction:column;gap:2px;padding:10px 16px;border-radius:10px;background:var(--card2);border:1px solid var(--line);min-width:92px}
.stat-mini .n{font-size:20px;font-weight:700;color:var(--accent)}
.stat-mini .l{font-size:11px;color:var(--txt3)}
.chart-box{background:var(--card2);border:1px solid var(--line);border-radius:12px;padding:14px;margin-bottom:14px}
.chart-box h4{margin:0 0 10px;font-size:13px;color:var(--txt);display:flex;align-items:center;gap:8px}
.chart-box svg{width:100%;height:260px;display:block}
.search-box{display:flex;gap:8px;margin-bottom:14px}
.search-box input{flex:1;font-size:14px;padding:11px 14px}
.search-hit{padding:10px 12px;border-radius:9px;border:1px solid var(--line);background:var(--card2);margin-bottom:7px;cursor:pointer;transition:.15s}
.search-hit:hover{border-color:var(--accent);transform:translateX(3px)}
.search-hit .k{font-size:11px;color:var(--accent);font-weight:600}
.search-hit .c{font-size:12px;color:var(--txt2);margin-top:3px}
.snap-item{display:flex;align-items:center;gap:10px;padding:10px 12px;border-radius:9px;border:1px solid var(--line);background:var(--card2);margin-bottom:7px}
.snap-item .g{flex:1}
.snap-item .t{font-size:12px;color:var(--txt)}
.snap-item .d{font-size:11px;color:var(--txt3);margin-top:2px}
.log-item{padding:7px 10px;border-left:2px solid var(--accent);background:var(--card2);font-size:12px;color:var(--txt2);margin-bottom:5px;border-radius:0 6px 6px 0}
.log-item .tm{color:var(--txt3);font-size:11px;margin-right:8px}
.field-meta{font-size:11px;color:var(--txt3);margin-top:3px}
.warn-cell{background:rgba(255,90,90,.14)!important;color:#ff8a8a!important}
.filter-bar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px;padding:9px 12px;border-radius:9px;background:var(--card2);border:1px solid var(--line)}
.filter-bar select,.filter-bar input{padding:6px 9px;font-size:12px}
.hint-link{color:var(--accent);cursor:pointer;font-size:12px}
.plugin-item{display:flex;align-items:center;gap:10px;padding:10px 12px;border-radius:9px;border:1px solid var(--line);background:var(--card2);margin-bottom:7px}
.switch{width:38px;height:21px;border-radius:12px;background:var(--line);position:relative;cursor:pointer;transition:.2s;flex-shrink:0}
.switch.on{background:var(--accent)}
.switch::after{content:'';position:absolute;top:3px;left:3px;width:15px;height:15px;border-radius:50%;background:#fff;transition:.2s}
.switch.on::after{left:20px}
.map-row{display:grid;grid-template-columns:1fr 30px 1fr;gap:8px;align-items:center;margin-bottom:6px}
.map-arrow{text-align:center;color:var(--txt3)}
`;
document.head.appendChild(_st);

/* ---------- 数据模型升级 / 版本兼容 B6 ---------- */
function upgradeDB(d){
  d.meta=d.meta||{};
  d.meta.version=Math.max(d.meta.version||1,2);
  d.snapshots=d.snapshots||[];
  d.trash=d.trash||[];
  d.logs=d.logs||[];
  d.charts=d.charts||[];
  d.plugins=d.plugins||[
    {id:'csv',name:'CSV 导入/导出',on:true,desc:'内置'},
    {id:'chart',name:'图表视图',on:true,desc:'内置'},
    {id:'clean',name:'数据清洗',on:true,desc:'内置'},
    {id:'webhook',name:'条件通知',on:false,desc:'需配置网址'}
  ];
  d.settings=d.settings||{autoBackup:true,calcCache:true,backupMax:20,webhook:'',autoRecalc:0};
  d.mapTemplates=d.mapTemplates||[];
  (d.scenarios||[]).forEach(s=>{
    s.params=s.params||[];
    s.params.forEach(p=>{p.category=p.category||'业务参数';p.history=p.history||[];});
    (s.pages||[]).forEach(p=>{
      p.extraFields=p.extraFields||[];p.extraCells=p.extraCells||{};p.calcFields=p.calcFields||[];
      p.fieldMeta=p.fieldMeta||{};p.sort=p.sort||null;p.filter=p.filter||null;
    });
  });
  return d;
}
DB=upgradeDB(DB);

/* ---------- 通用工具 ---------- */
function _download(name,content,type){
  const blob=new Blob([content],{type:type||'text/plain;charset=utf-8'});
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;
  document.body.appendChild(a);a.click();document.body.removeChild(a);
  setTimeout(()=>URL.revokeObjectURL(a.href),1000);
}
function AUDIT(action,detail){
  DB.logs.unshift({id:uid('lg'),tm:Date.now(),action,detail:detail||''});
  if(DB.logs.length>500)DB.logs.length=500;
}
function _fmtTime(ts){const d=new Date(ts);return d.toLocaleString('zh-CN',{month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit'});}
function _num(v){const n=Number(v);return isNaN(n)?0:n;}
function _unique(arr){return [...new Set(arr)];}
function _deep(o){return JSON.parse(JSON.stringify(o));}

/* ---------- 自动备份 ---------- */
function autoBackupIfNeeded(){
  if(!DB.settings.autoBackup)return;
  const last=DB.snapshots[0];
  if(last&&Date.now()-last.tm<30*60*1000)return; // 30分钟一次
  DB.snapshots.unshift({id:uid('sn'),tm:Date.now(),data:_deep(DB),auto:true});
  if(DB.snapshots.length>(DB.settings.backupMax||20))DB.snapshots.length=DB.settings.backupMax||20;
}
autoBackupIfNeeded();

/* ---------- 新视图渲染函数 ---------- */
function renderClean(){
  const tables=DB.pool;
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">🧹</span>数据清洗</div>
    <div class="ws-actions"><button class="btn sm" onclick="App.healthReport()">📋 数据体检</button></div>`;
  let html=`<div class="card">
    <div class="desc">清洗在数据池的表上操作，清洗后所有引用这张表的分析同步更新。每次清洗会自动留一个恢复点。</div>
    <div class="field"><label>选择要清洗的表</label><select id="cleanTable" onchange="App.renderCleanFields()">
      <option value="">选择表…</option>${tables.map(t=>`<option value="${t.id}">${esc(t.name)}（${t.records.length} 行）</option>`).join('')}
    </select></div>
    <div id="cleanFields"></div>
  </div>`;
  document.getElementById('wsBody').innerHTML=html;
}
function renderCharts(){
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">📈</span>图表视图</div>
    <div class="ws-actions"><button class="btn primary sm" onclick="App.addChart()">＋ 新建图表</button><button class="btn sm" onclick="App.refreshCharts()">🔄 刷新</button></div>`;
  const el=document.getElementById('wsBody');
  if(!DB.charts.length){
    el.innerHTML=`<div class="card"><div class="empty"><div class="icon">📈</div><h3>还没有图表</h3>
      <p>新建图表，选一张表和数值列，自动生成柱状图/折线图/饼图，跟随数据更新。</p>
      <button class="btn primary" style="margin-top:16px" onclick="App.addChart()">新建第一个图表</button></div></div>`;
    return;
  }
  el.innerHTML=DB.charts.map(c=>chartHTML(c)).join('');
}
function renderSearch(){
  document.getElementById('wsHead').innerHTML=`<div class="ws-title"><span class="emoji">🔍</span>全局搜索</div>`;
  document.getElementById('wsBody').innerHTML=`<div class="card">
    <div class="search-box"><input id="searchQ" placeholder="搜表名、字段名、单元格的值、参数…" onkeydown="if(event.key==='Enter')App.doSearch()">
      <button class="btn primary" onclick="App.doSearch()">搜索</button></div>
    <div id="searchResult"><div class="hint">输入关键词后回车。搜索范围覆盖数据池、字段、记录值、参数、节点。</div></div>
  </div>`;
}
function renderBackup(){
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">🛡️</span>备份中心</div>
    <div class="ws-actions"><button class="btn primary sm" onclick="App.snapshotNow()">＋ 立即备份</button><button class="btn sm" onclick="App.exportJSON()">⬇ 导出全部</button><button class="btn sm" onclick="App.importJSON()">⬆ 导入恢复</button></div>`;
  const autoOn=DB.settings.autoBackup;
  document.getElementById('wsBody').innerHTML=`
    <div class="card">
      <h3>自动备份 <span class="switch ${autoOn?'on':''}" onclick="App.toggleAutoBackup()" title="开关"></span></h3>
      <div class="desc">每 30 分钟自动存一次快照，保留最近 ${DB.settings.backupMax} 份。快照存在本机浏览器里。</div>
      <div class="filter-bar">
        <span style="font-size:12px;color:var(--txt3)">保留份数</span>
        <select onchange="App.setBackupMax(this.value)">${[10,20,50,100].map(n=>`<option value="${n}" ${DB.settings.backupMax==n?'selected':''}>${n} 份</option>`).join('')}</select>
      </div>
    </div>
    <div class="card">
      <h3>历史快照 · ${DB.snapshots.length} 份</h3>
      ${DB.snapshots.length?DB.snapshots.map(s=>`<div class="snap-item">
        <span>${s.auto?'🕐':'💾'}</span><div class="g"><div class="t">${s.auto?'自动备份':'手动备份'}</div>
        <div class="d">${_fmtTime(s.tm)} · ${(s.data.pool||[]).length} 张表 · ${(s.data.scenarios||[]).length} 个场景</div></div>
        <button class="btn sm" onclick="App.restoreSnapshot('${s.id}')">恢复</button>
        <button class="btn sm danger" onclick="App.delSnapshot('${s.id}')">删除</button>
      </div>`).join(''):'<div class="empty" style="padding:20px"><p>还没有快照，点右上角"立即备份"。</p></div>'}
    </div>
    <div class="card">
      <h3>🗑 回收站 · ${DB.trash.length} 项</h3>
      <div class="desc">删除的表先进回收站，可恢复。清空后不可找回。</div>
      ${DB.trash.length?DB.trash.map(t=>`<div class="snap-item">
        <span>📦</span><div class="g"><div class="t">${esc(t.name)}</div><div class="d">${esc(t.kind)} · 删于 ${_fmtTime(t.tm)}</div></div>
        <button class="btn sm" onclick="App.restoreTrash('${t.id}')">恢复</button>
      </div>`).join(''):'<div class="hint">回收站是空的。</div>'}
      ${DB.trash.length?`<button class="btn sm danger" style="margin-top:10px" onclick="App.purgeTrash()">清空回收站</button>`:''}
    </div>`;
}
function renderLogs(){
  document.getElementById('wsHead').innerHTML=`
    <div class="ws-title"><span class="emoji">📜</span>操作日志</div>
    <div class="ws-actions"><button class="btn sm" onclick="App.clearLogs()">清空</button></div>`;
  document.getElementById('wsBody').innerHTML=`<div class="card">
    <div class="desc">记录关键操作，数据对不上时可以追溯是哪一步出的问题。</div>
    ${DB.logs.length?DB.logs.map(l=>`<div class="log-item"><span class="tm">${_fmtTime(l.tm)}</span>${esc(l.action)} ${l.detail?'<span style="color:var(--txt3)">· '+esc(l.detail)+'</span>':''}</div>`).join(''):'<div class="hint">还没有日志。</div>'}
  </div>`;
}
function renderPlugins(){
  document.getElementById('wsHead').innerHTML=`<div class="ws-title"><span class="emoji">🧩</span>插件管理</div>`;
  document.getElementById('wsBody').innerHTML=`<div class="card">
    <div class="desc">插件是可开关的功能模块。关闭后对应入口隐藏，核心数据不受影响。</div>
    ${DB.plugins.map(p=>`<div class="plugin-item">
      <span class="switch ${p.on?'on':''}" onclick="App.togglePlugin('${p.id}')"></span>
      <div style="flex:1"><div style="font-size:13px;color:var(--txt)">${esc(p.name)}</div><div style="font-size:11px;color:var(--txt3)">${esc(p.desc)}</div></div>
    </div>`).join('')}
    <div class="hint" style="margin-top:12px">架构已预留插件接口：新文件格式、新运算、新图表都按统一约定接入，不改核心代码。</div>
  </div>`;
}

/* ---------- 图表 SVG 绘制 ---------- */
function chartHTML(c){
  const t=DB.pool.find(x=>x.id===c.tableId);
  if(!t)return `<div class="chart-box"><h4>${esc(c.name)} <span style="color:var(--txt3);font-size:11px">数据源已删除</span></h4></div>`;
  const f=t.fields.find(x=>x.id===c.fieldId);
  const labels=t.records.slice(0,12).map((r,i)=>String(r.cells[t.fields[0].id]||('#'+(i+1))));
  const vals=t.records.slice(0,12).map(r=>_num(r.cells[c.fieldId]));
  let svg='';
  const W=600,H=240,pad=36;
  if(c.type==='bar'){
    const max=Math.max(1,...vals),bw=(W-pad*2)/Math.max(1,vals.length);
    svg=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>
      ${vals.map((v,i)=>{const h=(v/max)*(H-pad*2);const x=pad+i*bw+bw*0.15;return `<rect x="${x}" y="${H-pad-h}" width="${bw*0.7}" height="${h}" fill="url(#gb)" rx="3"><title>${esc(labels[i])}: ${v}</title></rect><text x="${x+bw*0.35}" y="${H-pad+14}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(labels[i].slice(0,4))}</text>`;}).join('')}`;
  }else if(c.type==='line'){
    const max=Math.max(1,...vals),step=(W-pad*2)/Math.max(1,vals.length-1||1);
    const pts=vals.map((v,i)=>`${pad+i*step},${H-pad-(v/max)*(H-pad*2)}`).join(' ');
    svg=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>
      <polyline points="${pts}" fill="none" stroke="var(--accent)" stroke-width="2.5" stroke-linejoin="round"/>
      ${vals.map((v,i)=>`<circle cx="${pad+i*step}" cy="${H-pad-(v/max)*(H-pad*2)}" r="3.5" fill="#fff" stroke="var(--accent)" stroke-width="2"><title>${esc(labels[i])}: ${v}</title></circle><text x="${pad+i*step}" y="${H-pad+14}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(labels[i].slice(0,4))}</text>`).join('')}`;
  }else{
    const total=vals.reduce((a,b)=>a+b,0)||1;let ang=-Math.PI/2;const cx=W/2,cy=H/2,R=90;
    const colors=['#6d8cff','#3ddc97','#ffb84d','#9b6dff','#ff6b9d','#4dd0e1'];
    svg=vals.map((v,i)=>{
      const sweep=(v/total)*Math.PI*2,end=ang+sweep;
      const x1=cx+R*Math.cos(ang),y1=cy+R*Math.sin(ang),x2=cx+R*Math.cos(end),y2=cy+R*Math.sin(end);
      const large=sweep>Math.PI?1:0;const d=`M${cx},${cy} L${x1},${y1} A${R},${R} 0 ${large},1 ${x2},${y2} Z`;
      ang=end;return `<path d="${d}" fill="${colors[i%colors.length]}" opacity=".88"><title>${esc(labels[i])}: ${v} (${Math.round(v/total*100)}%)</title></path>`;
    }).join('');
  }
  return `<div class="chart-box">
    <h4>${esc(c.name)} <span class="tag-chip">${c.type==='bar'?'柱状':c.type==='line'?'折线':'饼图'} · ${esc(f?f.name:'')}</span>
      <span style="flex:1"></span><button class="btn sm" onclick="App.delChart('${c.id}')">删除</button></h4>
    <svg viewBox="0 0 ${W} ${H}"><defs><linearGradient id="gb" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#6d8cff"/><stop offset="1" stop-color="#9b6dff"/></linearGradient></defs>${svg}</svg>
  </div>`;
}

window._DW_EXT={upgradeDB,AUDIT,_download,_fmtTime,_num,_deep,chartHTML,renderClean,renderCharts,renderSearch,renderBackup,renderLogs,renderPlugins,renderWS,renderSidebar,renderAll};
}catch(e){console.error("[Stage] 挂载失败:",e);} })();
/* ==================================================================
   扩展包 App 方法（一）：导航 / 清洗 / 图表 / 搜索 / 备份 / 输出
   ================================================================== */
(function(){ try{
'use strict';
const _D=window._DW_EXT;
const {AUDIT,_download,_fmtTime,_num,_deep,chartHTML}=_D;

Object.assign(App,{
  /* 新导航 */
  goClean(){DB.ui.view='clean';persist();renderAll();},
  goCharts(){DB.ui.view='charts';persist();renderAll();},
  goSearch(){DB.ui.view='search';persist();renderAll();},
  goBackup(){DB.ui.view='backup';persist();renderAll();},
  goLogs(){DB.ui.view='logs';persist();renderAll();},
  goPlugins(){DB.ui.view='plugins';persist();renderAll();},

  /* ===== 数据清洗 A2 ===== */
  renderCleanFields(){
    const t=byId(DB.pool,document.getElementById('cleanTable').value);
    const box=document.getElementById('cleanFields');if(!t)return box.innerHTML='';
    const numFields=t.fields.filter(f=>f.type==='number');
    box.innerHTML=`
      <div class="filter-bar">
        <span style="font-size:12px;color:var(--txt3)">清洗字段</span>
        <select id="cleanField">${t.fields.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('')}</select>
      </div>
      <div class="view-tabs">
        <span class="vt" onclick="App.cleanOp('dedup')">🔁 去重</span>
        <span class="vt" onclick="App.cleanOp('fill')">🩹 填空</span>
        <span class="vt" onclick="App.cleanOp('trim')">🧹 去空格</span>
        <span class="vt" onclick="App.cleanOp('unify')">🔗 格式统一</span>
        ${numFields.length?`<span class="vt" onclick="App.cleanOp('anomaly')">⚠️ 异常值</span>`:''}
      </div>
      <div id="cleanOpBox" class="hint">选一个操作。每次清洗前会自动留恢复点（在备份中心可回滚）。</div>`;
  },
  cleanOp(op){
    const t=byId(DB.pool,document.getElementById('cleanTable').value);
    const fid=document.getElementById('cleanField').value;
    const box=document.getElementById('cleanOpBox');
    if(!t||!fid)return toast('先选表和字段','err');
    if(op==='fill'){
      box.innerHTML=`<div class="field"><label>空值填充为</label><input id="fillVal" placeholder="如 0 或 缺失"></div>
        <button class="btn primary sm" onclick="App.doClean('fill')">执行</button>`;
    }else if(op==='unify'){
      box.innerHTML=`<div class="field"><label>把这些写法统一（用 / 分隔，第一个为标准）</label><input id="unifyVal" placeholder="如 北京/北京市/ beijing"></div>
        <button class="btn primary sm" onclick="App.doClean('unify')">执行</button>`;
    }else if(op==='anomaly'){
      box.innerHTML=`<div class="field"><label>数值下限（小于则该格标红）</label><input id="anLow" type="number" placeholder="如 0"></div>
        <div class="field"><label>数值上限（大于则该格标红，可留空）</label><input id="anHigh" type="number" placeholder="留空表示不限"></div>
        <button class="btn primary sm" onclick="App.doClean('anomaly')">标记</button>`;
    }else{
      const label={dedup:'按此字段去重，重复行只留第一条',trim:'去掉此字段值前后的空格'}[op];
      box.innerHTML=`<div class="desc">${label}</div><button class="btn primary sm" onclick="App.doClean('${op}')">执行</button>`;
    }
  },
  doClean(op){
    const t=byId(DB.pool,document.getElementById('cleanTable').value);
    const fid=document.getElementById('cleanField').value;
    if(!t||!fid)return toast('先选表和字段','err');
    // 留恢复点
    snapshot();
    t._cleanSnapshots=t._cleanSnapshots||[];
    t._cleanSnapshots.push(_deep(t.records));
    if(t._cleanSnapshots.length>10)t._cleanSnapshots.shift();
    let changed=0;
    if(op==='dedup'){
      const seen=new Set(),keep=[];
      t.records.forEach(r=>{const k=String(r.cells[fid]).trim();if(!seen.has(k)){seen.add(k);keep.push(r);}else changed++;});
      t.records=keep;
    }else if(op==='fill'){
      const v=document.getElementById('fillVal').value;
      t.records.forEach(r=>{if(r.cells[fid]===''||r.cells[fid]===null||r.cells[fid]===undefined){r.cells[fid]=v;changed++;}});
    }else if(op==='trim'){
      t.records.forEach(r=>{if(typeof r.cells[fid]==='string'){const n=r.cells[fid].trim();if(n!==r.cells[fid]){r.cells[fid]=n;changed++;}}});
    }else if(op==='unify'){
      const parts=(document.getElementById('unifyVal').value||'').split('/').map(x=>x.trim()).filter(Boolean);
      if(parts.length<2)return toast('请填至少两个写法，用 / 分隔','err');
      const std=parts[0];
      t.records.forEach(r=>{const v=String(r.cells[fid]).trim();if(parts.includes(v)&&v!==std){r.cells[fid]=std;changed++;}});
    }else if(op==='anomaly'){
      const lo=document.getElementById('anLow').value,hi=document.getElementById('anHigh').value;
      t._warns=t._warns||{};
      t.records.forEach(r=>{const v=_num(r.cells[fid]);let bad=false;
        if(lo!==''&&v<_num(lo))bad=true;if(hi!==''&&v>_num(hi))bad=true;
        if(bad){t._warns[fid+':'+r.id]=true;changed++;}});
    }
    AUDIT('数据清洗',`${t.name} · ${op} · 影响 ${changed} 处`);
    runAllCalcs();
    persist();renderAll();
    toast(`清洗完成，影响 ${changed} 处。可去备份中心回滚。`);
  },
  undoClean(){
    const t=byId(DB.pool,document.getElementById('cleanTable')?.value);
    if(!t||!t._cleanSnapshots||!t._cleanSnapshots.length)return toast('没有恢复点','err');
    snapshot();t.records=t._cleanSnapshots.pop();
    AUDIT('撤销清洗',t.name);persist();renderAll();toast('已恢复到清洗前');
  },

  /* ===== 数据体检 D9 ===== */
  healthReport(){
    const t=byId(DB.pool,document.getElementById('cleanTable')?.value)||DB.pool[0];
    if(!t)return toast('没有表','err');
    let empty=0,dup=0,anomaly=0;const seen=new Set();
    t.records.forEach(r=>{let allEmpty=true;
      const key=t.fields.map(f=>r.cells[f.id]).join('|');
      if(seen.has(key))dup++;else seen.add(key);
      t.fields.forEach(f=>{const v=r.cells[f.id];if(v!==''&&v!==null&&v!==undefined)allEmpty=false;
        if(f.type==='number'&&v!==''&&isNaN(Number(v)))anomaly++;});
      if(allEmpty)empty++;
    });
    openModal('数据体检报告 · '+t.name,
      `<div class="stat-mini" style="display:inline-flex"><span class="n">${t.records.length}</span><span class="l">总行数</span></div>
       <div class="stat-mini" style="display:inline-flex"><span class="n">${t.fields.length}</span><span class="l">字段数</span></div>
       <div class="stat-mini" style="display:inline-flex"><span class="n" style="color:#ffb84d">${empty}</span><span class="l">全空行</span></div>
       <div class="stat-mini" style="display:inline-flex"><span class="n" style="color:#ffb84d">${dup}</span><span class="l">重复行</span></div>
       <div class="stat-mini" style="display:inline-flex"><span class="n" style="color:#ff8a8a">${anomaly}</span><span class="l">格式异常</span></div>
       <div class="hint" style="margin-top:14px">${empty+dup+anomaly===0?'✅ 数据质量良好，没有发现明显问题。':'建议用上面的清洗功能处理异常数据。'}</div>`,
      `<button class="btn primary" onclick="App.closeModal()">知道了</button>`);
  },

  /* ===== 图表 A4.4 ===== */
  addChart(){
    if(!DB.pool.length)return toast('先在数据池导入一张表','err');
    openModal('新建图表',
      `<div class="field"><label>图表名称</label><input id="chName" placeholder="如：各城市价格"></div>
       <div class="field"><label>数据表</label><select id="chTable" onchange="App.chartFields()">${DB.pool.map(t=>`<option value="${t.id}">${esc(t.name)}</option>`).join('')}</select></div>
       <div class="field"><label>数值列</label><select id="chField"></select></div>
       <div class="field"><label>图表类型</label><select id="chType"><option value="bar">柱状图</option><option value="line">折线图</option><option value="pie">饼图</option></select></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveChart()">创建</button>`);
    this.chartFields();
  },
  chartFields(){
    const t=byId(DB.pool,document.getElementById('chTable')?.value);
    const sel=document.getElementById('chField');if(!t||!sel)return;
    const nums=t.fields.filter(f=>f.type==='number');
    sel.innerHTML=(nums.length?nums:t.fields).map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
  },
  saveChart(){
    const name=document.getElementById('chName').value.trim()||'未命名图表';
    const tableId=document.getElementById('chTable').value,fieldId=document.getElementById('chField').value,type=document.getElementById('chType').value;
    snapshot();DB.charts.push({id:uid('ch'),name,tableId,fieldId,type});
    AUDIT('新建图表',name);persist();closeModal();renderAll();toast('图表已创建');
  },
  delChart(id){snapshot();DB.charts=DB.charts.filter(c=>c.id!==id);AUDIT('删除图表');persist();renderAll();toast('已删除');},
  refreshCharts(){renderAll();toast('图表已刷新');},

  /* ===== 全局搜索 B3 ===== */
  doSearch(){
    const q=(document.getElementById('searchQ').value||'').trim().toLowerCase();
    const box=document.getElementById('searchResult');
    if(!q)return box.innerHTML='<div class="hint">请输入关键词。</div>';
    const hits=[];
    DB.pool.forEach(t=>{
      if(t.name.toLowerCase().includes(q))hits.push({k:'数据表',c:t.name,fn:`App.viewTable('${t.id}')`});
      t.fields.forEach(f=>{
        if(f.name.toLowerCase().includes(q))hits.push({k:`字段 · ${t.name}`,c:f.name,fn:`App.viewTable('${t.id}')`});
      });
      t.records.forEach((r,i)=>{
        t.fields.forEach(f=>{const v=String(r.cells[f.id]||'');if(v.toLowerCase().includes(q))hits.push({k:`值 · ${t.name} 第${i+1}行`,c:`${f.name}: ${v}`,fn:`App.viewTable('${t.id}')`});});
      });
    });
    DB.scenarios.forEach(s=>{
      if(s.name.toLowerCase().includes(q))hits.push({k:'分析场景',c:s.name,fn:`App.switchScenario('${s.id}')`});
      s.params.forEach(p=>{if(p.name.toLowerCase().includes(q))hits.push({k:`参数 · ${s.name}`,c:`${p.name} = ${p.value}`,fn:`App.goParams()`});});
      (s.pages||[]).forEach(p=>{
        if(p.name.toLowerCase().includes(q))hits.push({k:`Sheet · ${s.name}`,c:p.name,fn:`App.switchScenario('${s.id}');App.switchPage('${p.id}')`});
      });
    });
    const show=hits.slice(0,60);
    box.innerHTML=show.length?`<div class="hint" style="margin-bottom:8px">找到 ${hits.length} 条${hits.length>60?'，显示前 60':''}</div>`+
      show.map(h=>`<div class="search-hit" onclick="${h.fn}"><div class="k">${esc(h.k)}</div><div class="c">${esc(h.c)}</div></div>`).join('')
      :'<div class="hint">没有找到匹配内容。</div>';
  },

  /* ===== 备份中心 B1 / D5 ===== */
  snapshotNow(){snapshot();DB.snapshots.unshift({id:uid('sn'),tm:Date.now(),data:_deep(DB),auto:false});
    if(DB.snapshots.length>(DB.settings.backupMax||20))DB.snapshots.length=DB.settings.backupMax||20;
    AUDIT('手动备份');persist();renderAll();toast('备份已创建');},
  restoreSnapshot(id){
    const s=byId(DB.snapshots,id);if(!s)return;
    if(!confirm('恢复到此快照？当前未备份的改动会丢失（会先自动存一份当前状态）。'))return;
    DB.snapshots.unshift({id:uid('sn'),tm:Date.now(),data:_deep(DB),auto:false});
    const keepLogs=DB.logs;DB=_deep(s.data);DB.logs=keepLogs;DB.ui.view='scenario';
    DB=window._DW_EXT.upgradeDB(DB);
    /* B18：替换 DB 后清空撤销栈，避免回退到替换前旧数据集 */
    _undo.length=0;_redo.length=0;
    AUDIT('恢复快照',_fmtTime(s.tm));persist();renderAll();toast('已恢复到快照');
  },
  delSnapshot(id){snapshot();DB.snapshots=DB.snapshots.filter(s=>s.id!==id);persist();renderAll();toast('已删除');},
  toggleAutoBackup(){DB.settings.autoBackup=!DB.settings.autoBackup;AUDIT('切换自动备份',DB.settings.autoBackup?'开':'关');persist();renderAll();},
  setBackupMax(v){DB.settings.backupMax=Number(v);persist();renderAll();toast('已设置');},
  restoreTrash(id){
    const i=DB.trash.findIndex(t=>t.id===id);if(i<0)return;
    const item=DB.trash.splice(i,1)[0];snapshot();
    if(item.kind==='数据表'){DB.pool.push(item.data);DB.ui.view='pool';DB.ui.tableId=item.data.id;}
    AUDIT('恢复删除',item.name);persist();renderAll();toast('已恢复');
  },
  purgeTrash(){if(!confirm('清空回收站？不可找回。'))return;snapshot();DB.trash=[];persist();renderAll();toast('回收站已清空');},

  /* ===== 日志 B7 ===== */
  clearLogs(){if(!confirm('清空操作日志？'))return;DB.logs=[];persist();renderAll();toast('已清空');},

  /* ===== 插件 B5 ===== */
  togglePlugin(id){const p=byId(DB.plugins,id);if(!p)return;p.on=!p.on;AUDIT('切换插件',p.name+' '+(p.on?'启用':'停用'));persist();renderAll();},

  /* ===== 输出 A7 ===== */
  exportCSV(tableId){
    const t=byId(DB.pool,tableId)||curTable();if(!t)return toast('没有表','err');
    const esc2=v=>{const s=String(v==null?'':v);return /[",\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;};
    const csv='\ufeff'+[t.fields.map(f=>esc2(f.name)).join(','),...t.records.map(r=>t.fields.map(f=>esc2(r.cells[f.id])).join(','))].join('\r\n');
    _download(t.name+'.csv',csv,'text/csv;charset=utf-8');AUDIT('导出CSV',t.name);toast('CSV 已下载，可直接用 Excel 打开');
  },
  exportReport(){
    let md='# 数据分析报告\n\n生成时间：'+new Date().toLocaleString('zh-CN')+'\n\n';
    md+=`## 概览\n\n- 数据表：${DB.pool.length} 张\n- 分析场景：${DB.scenarios.length} 个\n- 图表：${DB.charts.length} 个\n\n`;
    DB.pool.forEach(t=>{
      md+=`## ${t.name}\n\n| ${t.fields.map(f=>f.name).join(' | ')} |\n| ${t.fields.map(()=>'---').join(' | ')} |\n`;
      t.records.slice(0,20).forEach(r=>{md+=`| ${t.fields.map(f=>String(r.cells[f.id]??'').replace(/\|/g,'\\|')).join(' | ')} |\n`;});
      md+=`\n共 ${t.records.length} 行${t.records.length>20?'（报告仅列前 20 行）':''}。\n\n`;
    });
    DB.scenarios.forEach(s=>{
      md+=`## 场景：${s.name}\n\n参数：${s.params.map(p=>p.name+'='+p.value).join('、')||'无'}\n\n`;
      (s.pages||[]).forEach(p=>{
        md+=`### Sheet ${p.name}\n\n`;
        (p.calcFields||[]).filter(c=>!c.hidden).forEach(c=>{
          const v=c.result;const preview=Array.isArray(v)?v.slice(0,6).map(x=>_num(x)).join(', '):String(v??'—');
          md+=`- **${c.name}**：${preview}${Array.isArray(v)&&v.length>6?' …':''}\n`;
        });
      });
      md+='\n';
    });
    _download('数据分析报告_'+new Date().toISOString().slice(0,10)+'.md',md,'text/markdown;charset=utf-8');
    AUDIT('生成报告');toast('分析报告已下载');
  },
  setupWebhook(){
    openModal('条件通知设置',
      `<div class="field"><label>Webhook 网址（收消息的地址，如钉钉机器人）</label><input id="whUrl" value="${esc(DB.settings.webhook||'')}" placeholder="https://oapi.dingtalk.com/robot/send?..."></div>
       <div class="field"><label>触发条件：某个结果列的值超过阈值</label>
         <select id="whMode"><option value="off">不启用</option><option value="sum">结果列求和 &gt; 阈值</option><option value="any">任一值 &gt; 阈值</option></select></div>
       <div class="field"><label>选择结果列</label><select id="whField"></select></div>
       <div class="field"><label>阈值</label><input id="whThreshold" type="number" placeholder="如 10000"></div>
       <div class="hint">满足条件时，用浏览器向该网址发一条消息。跨域受限时可能失败，会提示。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveWebhook()">保存</button>`);
    const fs=[];DB.scenarios.forEach(s=>(s.pages||[]).forEach(p=>(p.calcFields||[]).forEach(c=>fs.push(`<option value="${s.id}|${p.id}|${c.id}">${esc(s.name)}/${esc(p.name)}/${esc(c.name)}</option>`))));
    document.getElementById('whField').innerHTML=fs.join('')||'<option value="">暂无结果列</option>';
  },
  saveWebhook(){
    DB.settings.webhook=document.getElementById('whUrl').value.trim();
    DB.settings.webRule={mode:document.getElementById('whMode').value,target:document.getElementById('whField').value,threshold:_num(document.getElementById('whThreshold').value)};
    AUDIT('设置通知',DB.settings.webRule.mode);persist();closeModal();renderAll();toast('通知设置已保存');
  },
  testWebhook(){
    if(!DB.settings.webhook)return toast('先设置网址','err');
    toast('正在发送测试消息…');
    fetch(DB.settings.webhook,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({msgtype:'text',text:{content:'数据工作台测试通知：连接正常'}})})
      .then(r=>toast(r.ok?'测试消息已发送 ✓':'发送失败，检查网址','ok')).catch(()=>toast('发送失败：可能是跨域限制','err'));
  },
  checkWebhook(){
    const r=DB.settings.webRule;if(!r||r.mode==='off'||!DB.settings.webhook)return;
    const [sid,pid,cid]=(r.target||'').split('|');
    const s=byId(DB.scenarios,sid),p=s&&byId(s.pages,pid),c=p&&byId(p.calcFields,cid);
    if(!c||c.result===undefined)return;
    const vals=Array.isArray(c.result)?c.result:[c.result];
    const hit=r.mode==='sum'?(vals.reduce((a,b)=>a+_num(b),0)>r.threshold):vals.some(v=>_num(v)>r.threshold);
    if(hit){
      const msg=`⚠️ 数据工作台告警：结果列「${c.name}」${r.mode==='sum'?'总和':'存在值'}超过阈值 ${r.threshold}`;
      fetch(DB.settings.webhook,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({msgtype:'text',text:{content:msg}})}).catch(()=>{});
      AUDIT('触发通知',c.name);
    }
  },

  /* ===== 场景 A9.6 / 参数 A8 ===== */
  copyScenario(){
    const s=curScenario();if(!s)return;
    snapshot();const ns=_deep(s);ns.id=uid('sc');ns.name=s.name+'（副本）';
    (ns.pages||[]).forEach(p=>p.id=uid('pg'));
    DB.scenarios.push(ns);DB.ui.scenarioId=ns.id;DB.ui.pageId=ns.pages[0]?.id;
    AUDIT('复制场景',s.name);persist();renderAll();toast('场景已复制');
  },
  setParamCategory(id,val){const s=curScenario(),p=byId(s.params,id);if(!p)return;p.category=val;persist();renderAll();},
  paramHistory(id){
    const s=curScenario(),p=byId(s.params,id);if(!p)return;
    openModal('参数变更记录 · '+p.name,
      p.history.length?p.history.map(h=>`<div class="log-item"><span class="tm">${_fmtTime(h.tm)}</span>${esc(h.from)} → ${esc(h.to)}</div>`).join('')
      :'<div class="hint">还没有变更记录。</div>',
      `<button class="btn primary" onclick="App.closeModal()">关闭</button>`);
  },
  paramImpact(id){
    const s=curScenario();let n=0;const names=[];
    (s.pages||[]).forEach(p=>(p.nodes||[]).forEach(node=>{if(node.type==='param'&&node.paramId===id){n++;const out=(p.calcFields||[]).filter(c=>c.nodeId===node.id).map(c=>c.name);names.push(...out);}}));
    return {n,names:_unique(names)};
  }
});

window._DW_EXT2={runAllCalcs:null};
}catch(e){console.error("[Stage] 挂载失败:",e);} })();
/* ==================================================================
   扩展包（二）：节点增强 / 导入增强 / 字段元数据 / 排序筛选 / 路由覆盖
   ================================================================== */
(function(){ try{
'use strict';
const _D=window._DW_EXT;
const {AUDIT,_download,_fmtTime,_num,_deep}=_D;

/* ===== 覆盖计算引擎：加 max/min/count + 缓存 + 错误定位 ===== */
window.evalNode=function evalNode(node,page,scenario,memo){
  if(memo[node.id]!==undefined)return memo[node.id];
  let out=0;
  try{
    if(node.type==='groupby'){
      // 分组聚合：按分组列分桶，对数值列求和/均值/计数，二维结果存 node.groupRows
      const t=byId(DB.pool,node.tableId);
      const rows=[];
      if(t&&t.records&&t.records.length){
        const m=new Map();
        t.records.forEach(r=>{
          const key=String(r.cells[node.groupFieldId]??'').trim()||'(空)';
          const v=_num(r.cells[node.valueFieldId]);
          let e=m.get(key);if(!e){e={sum:0,count:0};m.set(key,e);}
          if(isFinite(v)){e.sum+=v;e.count++;}
        });
        m.forEach((e,key)=>rows.push({key,sum:Math.round(e.sum*1e4)/1e4,avg:e.count?Math.round(e.sum/e.count*1e4)/1e4:0,count:e.count}));
      }
      node.groupRows=rows;
      const agg=node.agg||'sum';
      out=agg==='avg'?(rows.length?rows.reduce((a,r)=>a+r.avg,0)/rows.length:0):agg==='count'?rows.reduce((a,r)=>a+r.count,0):rows.reduce((a,r)=>a+r.sum,0);
    }
    else if(node.type==='column'){
      if(node.tableId==='@'){
        const n=pageRowCount(page);out=[];
        for(let i=0;i<n;i++)out.push(_num(pageCellValue(page,node.fieldId,i)));
      }else{
        const t=(typeof window.findTable==='function')?window.findTable(node.tableId):byId(DB.pool,node.tableId);
        if(t)out=t.records.map(r=>_num(r.cells[node.fieldId]));
      }
    }else if(node.type==='param'){
      const p=byId(scenario.params,node.paramId);out=p?_num(p.value):0;
    }else if(node.type==='const'){
      out=_num(node.value);
    }else if(node.type==='op'){
      const ins=(page.links||[]).filter(l=>l.to===node.id).sort((a,b)=>a.port-b.port);
      const vals=ins.map(l=>{const src=byId(page.nodes,l.from);return src?evalNode(src,page,scenario,memo):0;});
      const op=node.op;
      if(['sum','avg','max','min','count'].includes(op)){
        // 聚合节点：收集所有输入端口的值，展平后计算
        const flat=[];vals.forEach(v=>{if(Array.isArray(v))v.forEach(x=>flat.push(_num(x)));else if(v!==undefined&&v!==null)flat.push(_num(v));});
        const total=flat.reduce((a,b)=>a+b,0);
        out=op==='sum'?total:op==='avg'?(flat.length?total/flat.length:0):op==='max'?(flat.length?Math.max(...flat):0):op==='min'?(flat.length?Math.min(...flat):0):flat.length;
      }
      else{out=broadcast(vals[0],vals[1],op);}
    }
    node._err=null;
  }catch(e){node._err=e.message;out=0;}
  memo[node.id]=out;return out;
};
window.runNodes=function runNodes(page,scenario){
  // 计算缓存：数据/节点没变就不重算（B4.3）
  if(DB.settings.calcCache){
    const key=JSON.stringify([page.nodes,page.links,(page.calcFields||[]).map(c=>c.nodeId),scenario.params,DB.pool.map(t=>t.records.length)]);
    if(page._cacheKey===key&&page._cached)return;
    page._cacheKey=key;page._cached=true;
  }
  (page.calcFields||[]).forEach(cf=>{const n=byId(page.nodes,cf.nodeId);if(n)cf.result=evalNode(n,page,scenario,{});});
  (page.nodes||[]).forEach(n=>{try{n._val=evalNode(n,page,scenario,{});}catch(e){n._val='ERR';n._err=e.message;}});
};
// 让所有页面的结果联动重算（清洗/编辑数据后调用）
window.runAllCalcs=function runAllCalcs(){
  DB.scenarios.forEach(s=>(s.pages||[]).forEach(p=>{p._cached=false;runNodes(p,s);}));
};

/* ===== 覆盖节点编辑器：加 max/min/count、本Sheet列、缩放、公式、折叠 ===== */
window.renderNodeEditor=function renderNodeEditor(p,s){
  const nodeColor={column:'#6d8cff',param:'#3ddc97',const:'#ffb84d',op:'#9b6dff'};
  const nodeName={column:'📊 列',param:'⚙️ 参数',const:'🔢 数值',op:'➗ 运算'};
  const ops=[['add','＋ 加'],['sub','－ 减'],['mul','× 乘'],['div','÷ 除'],['sum','Σ 求和'],['avg','∅ 平均'],['max','↑ 最大'],['min','↓ 最小'],['count','# 计数']];
  const scale=p._zoom||1;
  let nodesHtml=(p.nodes||[]).map(n=>{
    const c=nodeColor[n.type];let body='';
    if(n.type==='column'){
      const src=pageSource(p);const local=[];
      if(src)src.fields.forEach(f=>local.push(`<option value="@|${f.id}" ${n.tableId==='@'&&n.fieldId===f.id?'selected':''}>${esc((p.fieldOverrides||{})[f.id]?.name||f.name)}（本页）</option>`));
      (p.extraFields||[]).forEach(f=>local.push(`<option value="@|${f.id}" ${n.tableId==='@'&&n.fieldId===f.id?'selected':''}>${esc(f.name)}（本页）</option>`));
      const _srcTables=(typeof window.allTables==='function')?window.allTables():DB.pool;
      const opts=_srcTables.map(t=>`<optgroup label="${t._clean?'🧼清洗·':''}${esc(t.name)}">${t.fields.map(f=>`<option value="${t.id}|${f.id}" ${t.id===n.tableId&&f.id===n.fieldId?'selected':''}>${esc(f.name)}</option>`).join('')}</optgroup>`).join('');
      body=`<select onchange="App.nodeColumn(this.value,'${n.id}')"><option value="">选择列…</option>${local.length?`<optgroup label="本Sheet">${local.join('')}</optgroup>`:''}${opts}</select>`;
    }else if(n.type==='param'){
      body=`<select onchange="App.nodeParam(this.value,'${n.id}')"><option value="">选择参数…</option>${s.params.map(x=>`<option value="${x.id}" ${x.id===n.paramId?'selected':''}>${esc(x.name)} = ${esc(x.value)}</option>`).join('')}</select>`;
    }else if(n.type==='const'){
      body=`<input type="number" step="any" value="${esc(n.value)}" onchange="App.nodeConst(this.value,'${n.id}')" placeholder="数值">`;
    }else if(n.type==='op'){
      body=`<select onchange="App.nodeOp(this.value,'${n.id}')">${ops.map(o=>`<option value="${o[0]}" ${o[0]===n.op?'selected':''}>${o[1]}</option>`).join('')}</select>
        <div class="node-inputs-label">左侧两个端口接输入 ${['sum','avg','max','min','count'].includes(n.op)?'(1个)':'(2个)'}</div>`;
    }
    const hasIn=(n.type==='op');
    const val=n._val!==undefined?(Array.isArray(n._val)?'['+n._val.slice(0,4).map(x=>Math.round(_num(x)*100)/100).join(', ')+(n._val.length>4?'…':'')+']':(typeof n._val==='number'?Math.round(n._val*100)/100:n._val)):'—';
    const err=n._err?`<div style="color:#ff8a8a;font-size:10px;margin-top:3px">⚠ ${esc(n._err)}</div>`:'';
    return `<div class="node ${n._sel?'selected':''} ${n._err?'node-err':''}" id="node_${n.id}" style="left:${n.x}px;top:${n.y}px" onmousedown="App.nodeDragStart(event,'${n.id}')">
      <div class="node-head" style="background:${c}22;color:${c}">${nodeName[n.type]}<span class="xh" onclick="event.stopPropagation();App.delNode('${n.id}')" title="删除">×</span></div>
      <div class="node-body">${body}<div class="node-val">= ${val}</div>${err}</div>
      ${hasIn?`<div class="port in top-in" data-node="${n.id}" data-port="0" title="输入1"></div><div class="port in" style="bottom:16px;top:auto" data-node="${n.id}" data-port="1" title="输入2"></div>`:''}
      <div class="port out" data-node="${n.id}" data-port="out" title="输出"></div>
    </div>`;
  }).join('');
  const formula=App.buildFormula?App.buildFormula(p):'';
  return `<div class="card" style="padding:14px">
    <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:12px">
      <span style="font-size:12px;color:var(--txt2);font-weight:600">添加节点：</span>
      <button class="btn sm" onclick="App.addNode('column')">📊 列</button>
      <button class="btn sm" onclick="App.addNode('param')">⚙️ 参数</button>
      <button class="btn sm" onclick="App.addNode('const')">🔢 数值</button>
      <button class="btn sm" onclick="App.addNode('op')">➗ 运算</button>
      <span style="flex:1"></span>
      <button class="btn sm" onclick="App.zoomCanvas(-0.1)" title="缩小">−</button>
      <span style="font-size:11px;color:var(--txt3)">${Math.round(scale*100)}%</span>
      <button class="btn sm" onclick="App.zoomCanvas(0.1)" title="放大">＋</button>
      <button class="btn sm" onclick="App.autoArrange()">⌗ 排列</button>
      <button class="btn primary sm" onclick="App.runCalc()">▶ 运行计算</button>
      <button class="btn sm" onclick="App.toggleMode()">📄 看结果表</button>
      <button class="btn sm" onclick="App.clearNodes()">清空</button>
    </div>
    <div class="hint" style="margin-bottom:10px">从节点右侧圆点拖到另一个节点左侧圆点连线。<b style="color:var(--ok)">点"运行计算"会自动把每个运算节点的结果变成表格里的列，并切回表格。</b></div>
    <div class="node-canvas" id="nodeCanvas">
      <svg class="node-svg" id="nodeSvg"></svg>
      <div style="transform:scale(${scale});transform-origin:0 0;width:100%;height:100%">${nodesHtml}</div>
    </div>
    ${formula?`<div class="filter-bar" style="margin-top:10px"><span style="font-size:11px;color:var(--txt3)">自动生成公式：</span><code style="color:var(--accent);font-size:12px">${esc(formula)}</code><button class="btn sm" onclick="App.showLineage()">🔗 数据血缘</button><button class="btn sm" onclick="App.editFormula()">✎ 手改</button></div>`:''}
  </div>`;
};

Object.assign(App,{
  zoomCanvas(d){
    const p=curPage();if(!p)return;p._zoom=Math.max(0.5,Math.min(1.8,(p._zoom||1)+d));
    renderAll();toast('画布缩放 '+Math.round(p._zoom*100)+'%');
  },
  autoArrange(){
    const p=curPage();if(!p)return;snapshot();
    const cols={};p.nodes.forEach(n=>{const lv=n.type==='op'?1:0;cols[lv]=(cols[lv]||0);n.x=40+lv*280;n.y=40+cols[lv]*150;cols[lv]++;});
    persist();renderAll();toast('已自动排列');
  },
  buildFormula(p){
    const outs=(p.calcFields||[]).filter(c=>!c.hidden).map(c=>{
      const n=byId(p.nodes,c.nodeId);if(!n)return '';
      const ins=(p.links||[]).filter(l=>l.to===n.id).sort((a,b)=>a.port-b.port);
      const args=ins.map(l=>{const s=byId(p.nodes,l.from);return s?nodeLabel(s):'?';});
      const sym={add:'+',sub:'-',mul:'×',div:'÷',sum:'Σ',avg:'AVG',max:'MAX',min:'MIN',count:'COUNT'}[n.op]||n.op;
      return `${c.name} = ${args.length?(args[0]+' '+sym+' '+(args[1]||'')):sym}`;
    }).filter(Boolean);
    return outs.join('   |   ');
  },
  showLineage(){
    const p=curPage();if(!p)return;
    const lines=(p.calcFields||[]).filter(c=>!c.hidden).map(c=>{
      const n=byId(p.nodes,c.nodeId);if(!n)return '';
      const ins=(p.links||[]).filter(l=>l.to===n.id);
      const srcs=ins.map(l=>{const s=byId(p.nodes,l.from);return s?nodeLabel(s):'?';});
      return `<div class="log-item"><b>${esc(c.name)}</b> ← 运算 ${esc(n.op)} ← ${srcs.map(esc).join('、')||'无输入'}</div>`;
    }).filter(Boolean).join('');
    openModal('数据血缘 · '+(p.name||''),lines||'<div class="hint">还没有结果列。</div>',
      `<button class="btn primary" onclick="App.closeModal()">关闭</button>`);
  },
  editFormula(){
    const p=curPage();if(!p)return;
    openModal('查看/手改公式',
      `<div class="desc">公式由节点连线自动生成。这里可查看；要改计算逻辑，请直接改节点的连线或运算类型。</div>
       <div class="field"><label>当前公式</label><textarea id="fmlText" rows="4" style="width:100%">${esc(App.buildFormula(p))}</textarea></div>`,
      `<button class="btn" onclick="App.closeModal()">关闭</button><button class="btn primary" onclick="App.saveFormulaNote()">存为备注</button>`);
  },
  saveFormulaNote(){const p=curPage();p.formulaNote=document.getElementById('fmlText').value;AUDIT('手改公式备注',p.name);persist();closeModal();toast('已存为备注');},

  /* ===== 导入增强 A1 ===== */
  openImport(){
    openModal('导入数据到数据池',
      `<div class="field"><label>表格名称（可留空，用文件名）</label><input id="impName" placeholder="如：2025年销售数据"></div>
       <div class="field"><label>选择文件（可多选 Excel / CSV / JSON / TSV / TXT）</label>
         <input type="file" id="impFiles" multiple accept=".xlsx,.xls,.xlsm,.csv,.json,.tsv,.txt" style="padding:8px">
       </div>
       <div class="field"><label>编码</label><select id="impEnc"><option value="utf-8">UTF-8（默认）</option><option value="gbk">GBK（中文旧文件）</option></select></div>
       <div class="field"><label><input type="checkbox" id="impHeader" checked style="width:auto;margin-right:6px">第一行是表头</label></div>
       <div class="field"><label>重复数据策略（D2）</label><select id="impDup"><option value="append">追加全部</option><option value="skip">按主键跳过重复</option><option value="replace">同表覆盖</option></select></div>
       <div class="field"><label>当含多个工作表 / 多个文件时</label><select id="impMerge">
         <option value="split">分开，各成一张表（推荐，结构不同不串列）</option>
         <option value="merge">合并成一张（仅结构相同时用）</option>
       </select></div>
       <div style="border-top:1px solid var(--line);margin:14px 0 10px;padding-top:12px">
         <div class="field" style="margin-bottom:8px"><label>或者：粘贴多维表 / 记录数据（飞书多维表 items、records，或从页面直接复制的表格）</label>
           <textarea id="impMt" rows="4" style="width:100%;font-family:ui-monospace,Menlo,monospace;font-size:11px" placeholder='{"items":[{"fields":{"城市":"北京","价格":5,"负责人":[{"name":"吕大兴"}],"标签":["A","B"]}}]}'></textarea>
         </div>
         <button class="btn sm" onclick="App.mtPaste()">解析这段数据</button>
         <div class="hint" style="margin-top:6px">识别：飞书多维表 API 返回的 <b>{items:[{fields:{}}]}</b>、<b>{records:[{fields:{}}]}</b>、任意对象数组；也支持从多维表页面 Ctrl+A 复制后直接粘贴（制表符表格）。人员取姓名、多选取选项名、附件取文件名、日期转 YYYY-MM-DD、公式/按钮取显示值。</div>
       </div>
       <div id="impPreview" class="hint">支持 Excel / CSV / JSON / TSV / TXT，可一次选多个文件。Excel 每个工作表默认各生成一张表（表名带工作表名）；选「合并成一张」则用第一个工作表表头纵向拼接，结构不同会串列。编码对 Excel 无效（仅文本文件用）。</div>
       <input type="hidden" id="impData" value="">`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.doImport()">导入</button>`);
    document.getElementById('impFiles').addEventListener('change',e=>App.handleFiles(e.target.files));
  },
  /* 粘贴多维表 / 表格文本 → 生成待导入 block */
  mtPaste(){
    const G=id=>document.getElementById(id);
    const txt=(G('impMt').value||'').trim();
    if(!txt)return toast('先把 JSON 或表格内容粘进去','err');
    let r=null;
    if(/^[\[{]/.test(txt)){
      r=window._MT.parse(txt);
      if(r.err)r=null;
    }
    if(!r){
      // 退回：制表符 / 逗号分隔的表格块
      const lines=txt.replace(/\r/g,'').split('\n').filter(l=>l.trim()!=='');
      if(lines.length<2)return toast('内容里没有找到记录，或 JSON 结构不对','err');
      const sep=lines[0].indexOf('\t')>=0?'\t':',';
      const all=sep==='\t'?lines.map(l=>l.split('\t')):parseCSV(txt);
      const head=all[0].map((h,i)=>String(h||'').trim()||('列'+(i+1)));
      r={head,rows:all.slice(1),n:all.length-1};
    }
    if(!r.rows.length)return toast('没有解析出记录','err');
    const nm=(G('impName').value||'').trim()||'多维表导入';
    G('impData').value=JSON.stringify({blocks:[{name:nm,head:r.head,rows:r.rows}],merge:false,dup:G('impDup').value});
    G('impPreview').innerHTML=`<b style="color:var(--ok)">✓ 解析成功：${r.rows.length} 行 × ${r.head.length} 列</b>`+
      `<div style="margin-top:3px">列：${r.head.map(esc).join(' | ')}</div>`+
      `<div style="margin-top:3px;color:var(--txt3)">点下面「导入」才会真正进数据池。</div>`;
    toast('已解析 '+r.rows.length+' 行');
  },
  handleFiles(files){
    if(!files||!files.length)return;
    const G=id=>document.getElementById(id);
    const enc=G('impEnc').value;
    const hasHead=G('impHeader').checked;
    // 逐个读取文件内容，按工作表拆成 blocks
    const results=[];let i=0;
    const next=()=>{
      if(i>=files.length){
        const blocks=[];
        results.forEach(res=>{
          const stem=res.name.replace(/\.[^.]+$/,'');
          if(res.name.toLowerCase().endsWith('.json')){
            const r=window._MT.parse(res.text);
            if(!r.err&&r.rows.length)blocks.push({name:stem,head:r.head,rows:r.rows});
          }else if(window._XL&&window._XL.isExcel(res.name)){
            const tbs=window._XL.toTables(res.buf,stem);
            if(!tbs.length)return;
            if(tbs.length===1){blocks.push({name:stem,head:tbs[0].head,rows:tbs[0].rows});}
            else{tbs.forEach(tb=>blocks.push({name:stem+'_'+(tb.sheet||('表'+blocks.length)),head:tb.head,rows:tb.rows}));}
          }else{
            const all=parseCSV(decodeText(res.buf,enc));
            if(!all.length)return;
            const head=hasHead?all[0]:all[0].map((_,k)=>'列'+(k+1));
            blocks.push({name:stem,head:head,rows:hasHead?all.slice(1):all});
          }
        });
        blocks.forEach(b=>{b.rows=(b.rows||[]).filter(r=>r.some(c=>String(c).trim()!==''));});
        const kept=blocks.filter(b=>b.head&&b.head.length&&b.rows.length);
        G('impData').value=JSON.stringify({blocks:kept,merge:G('impMerge').value==='merge',dup:G('impDup').value});
        if(!G('impName').value)G('impName').placeholder=files[0].name.replace(/\.[^.]+$/,'')+(files.length>1?' 等'+files.length+'个文件':'');
        const total=kept.reduce((a,b)=>a+b.rows.length,0);
        G('impPreview').innerHTML=`<b style="color:var(--ok)">✓ 共读取 ${total} 行，将导入 ${kept.length} 张表</b>`+
          kept.map(b=>`<div style="margin-top:3px">· ${esc(b.name)}：${b.rows.length} 行 × ${b.head.length} 列 <span style="color:var(--txt3)">（表头 ${b.head.map(esc).join(' | ')}）</span></div>`).join('');
        return;
      }
      const f=files[i++];const r=new FileReader();
      if(f.name.toLowerCase().endsWith('.json')){
        r.onload=()=>{results.push({name:f.name,text:r.result});next();};r.readAsText(f,'utf-8');
      }else{
        r.onload=()=>{results.push({name:f.name,buf:r.result});next();};r.readAsArrayBuffer(f);
      }
    };
    next();
  },
  doImport(){
    const G=id=>document.getElementById(id);
    const raw=G('impData').value;
    if(!raw)return toast('请先选择文件','err');
    const {blocks,merge,dup}=JSON.parse(raw);
    if(!blocks||!blocks.length)return toast('没有读取到有效数据','err');
    const custom=(G('impName').value||'').trim();
    snapshot();
    // 由 head+rows 构造字段与记录
    const ENC=/编码|编号|代码|工号|电话|手机|卡号|身份证|邮编|批次|单号|code|no/i;
    const build=(head,data)=>{
      const fields=head.map((h,k)=>({id:'f'+k,name:String(h==null?'':h).trim()||('列'+(k+1)),type:'text'}));
      fields.forEach((f,k)=>{
        const sample=data.slice(0,300);
        /* B17：编码/电话/长数字/前导零列保持文本，不误判 number */
        const encName=ENC.test(f.name);
        const pureDigits=sample.filter(r=>/^\d+$/.test(String(r[k]??'').trim()));
        const longNum=pureDigits.length&&pureDigits.every(r=>String(r[k]).trim().length>6);
        const leadZero=sample.some(r=>/^0\d+$/.test(String(r[k]??'').trim()));
        if(encName||longNum||leadZero){f.type='text';return;}
        const allNum=data.length&&data.every(r=>String(r[k]??'').trim()!==''&&!isNaN(Number(r[k])));
        if(allNum){f.type='number';return;}
        /* 日期列：名字像日期 或 样本 85% 能被解析，统一洗成 YYYY-MM-DD（导入即兼容） */
        const nameHit=/日期|时间|date|time|年月|月日|档期/i.test(f.name);
        const hits=sample.filter(r=>window._dateNorm(r[k]??'')).length;
        if(nameHit||(sample.length&&hits/sample.length>=0.85)){
          f.type='date';
          data.forEach(r=>{const d=window._dateNorm(r[k]);if(d)r[k]=d;});
        }
      });
      let records=data.map(row=>({id:uid('r'),cells:Object.fromEntries(fields.map((f,k)=>[f.id,row[k]!==undefined?row[k]:'']))}));
      if(dup==='skip'){
        /* B16：空主键（首列为空）不参与去重，全部保留，避免静默丢行 */
        const seen=new Set();
        records=records.filter(r=>{const s=fields[0]?String(r.cells[fields[0].id]??'').trim():'';if(s==='')return true;if(seen.has(s))return false;seen.add(s);return true;});
      }
      return {fields,records};
    };
    const pushTable=(name,head,data)=>{
      let nm=name,k=2;const base=name;
      while(DB.pool.some(t=>t.name===nm))nm=base+' ('+(k++)+')';
      const {fields,records}=build(head,data);
      let t=null;
      if(dup==='replace'){
        t=DB.pool.find(x=>x.name===base||x.name===nm);
        if(t){t.fields=fields;t.records=records;t.name=nm;}
      }
      if(!t){t={id:uid('t'),name:nm,emoji:'📋',fields,records,_source:{file:base,at:Date.now()}};DB.pool.push(t);}
      return t;
    };
    let last=null,count=0,rows=0;
    if(merge){
      const head=blocks[0].head.slice();
      const data=[];
      blocks.forEach(b=>{
        b.rows.forEach(r=>{
          const nr=new Array(head.length).fill('');
          head.forEach((h,k)=>{
            const j=b.head.findIndex(x=>String(x==null?'':x).trim()===String(h==null?'':h).trim());
            if(j>=0)nr[k]=r[j]!==undefined?r[j]:'';
          });
          data.push(nr);
        });
      });
      if(!data.length)return toast('没有可导入的数据','err');
      last=pushTable(custom||blocks[0].name,head,data);count=1;rows=data.length;
    }else{
      blocks.forEach(b=>{
        const nm=(blocks.length===1&&custom)?custom:b.name;
        last=pushTable(nm,b.head,b.rows);count++;rows+=b.rows.length;
      });
    }
    DB.ui.view='pool';DB.ui.tableId=last?last.id:'';
    runAllCalcs();AUDIT('导入数据',count+'张 / '+rows+'行');
    persist();closeModal();renderAll();
    toast(count>1?('已导入 '+count+' 张表，共 '+rows+' 行'):('已导入「'+(last?last.name:'')+'」'+rows+' 行'));
    if(last) setTimeout(()=>App.askToClean(last.id),150);
  },
  /* 平移进清洗结果：不做改动，复制一份作为取数源 */
  confirmToClean(tid){
    if(!tid)return;
    DB.cleanResult=DB.cleanResult||{tables:[],folders:[]};
    const t=byId(DB.pool,tid);if(!t)return toast('先选一张表','err');
    snapshot();
    const copy={id:uid('cr'),name:t.name,_from:t.id,_clean:true,
      emoji:t.emoji||'📋',fields:JSON.parse(JSON.stringify(t.fields)),
      records:JSON.parse(JSON.stringify(t.records)),folderId:DB.ui.cleanResFolder||'',_at:Date.now()};
    DB.cleanResult.tables.push(copy);
    DB.ui.view='cleanResult';
    persist();renderAll();
    toast('已把「'+esc(t.name)+'」放入清洗结果');
  },
  /* 导入后询问：是否平移进清洗结果作为取数源 */
  askToClean(tid){
    const t=byId(DB.pool,tid);if(!t)return;
    openModal('放入清洗结果？',
      `<div class="hint" style="line-height:1.7">表「<b>${esc(t.name)}</b>」已进数据池。<br>作为取数源，建议平移一份到 <b>清洗结果</b>：不做改动，只是归档到取数区，以后画布/分析优先从这里取。<br><span style="color:var(--txt3)">原表仍留在数据池，不想留可在数据池删除。</span></div>`,
      `<button class="btn" onclick="App.closeModal()">暂不放入</button><button class="btn primary" onclick="App.confirmToClean('${tid}');App.closeModal()">✅ 放入清洗结果</button>`);
  },
  /* 清洗结果视图（自包含，不依赖外部模块） */
  goCleanResult(){DB.ui.view='cleanResult';persist();renderAll();},
  crViewTable(id){DB.ui.view='cleanResult';DB.ui.crTableId=id;persist();renderAll();},
  crDelTable(id){
    DB.cleanResult=DB.cleanResult||{tables:[],folders:[]};
    const t=byId(DB.cleanResult.tables,id);if(!t)return;
    if(!confirm('从清洗结果删除「'+esc(t.name)+'」？数据池原表不受影响。'))return;
    snapshot();DB.cleanResult.tables=DB.cleanResult.tables.filter(x=>x.id!==id);
    if(DB.ui.crTableId===id)DB.ui.crTableId='';
    persist();renderAll();toast('已删除');
  },
  renderCleanResultOwn(){
    DB.cleanResult=DB.cleanResult||{tables:[],folders:[]};
    const tables=DB.cleanResult.tables;
    const wh=document.getElementById('wsHead');if(wh)wh.innerHTML=`<div class="ws-title"><span class="emoji">🧼</span>清洗结果<span style="font-size:12px;color:var(--txt3);font-weight:400;margin-left:8px">统一取数源：导入表/成熟表平移到此，画布与分析从这里选表</span></div>`;
    const poolOpts=(DB.pool||[]).map(t=>`<option value="${t.id}">${esc(t.name)}（${t.records.length} 行）</option>`).join('')||'<option value="">（数据池暂无表）</option>';
    let html=`<div class="card"><div class="desc">清洗结果：导入表/成熟表平移到这里作为统一取数源。画布、图表、分析从这里选表；原始表仍留在数据池，可单独删除。</div>
      <div style="margin:10px 0;display:flex;gap:6px;align-items:center;flex-wrap:wrap">
        <span style="font-size:12px;color:var(--txt3)">把数据池的表确认进来：</span>
        <select id="crSrc" style="padding:5px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt)">${poolOpts}</select>
        <button class="btn sm primary" onclick="App.confirmToClean((document.getElementById('crSrc')||{}).value)">＋ 确认放入清洗结果</button>
      </div></div>`;
    if(!tables.length){
      html+=`<div class="card"><div class="empty"><div class="icon">🧼</div><h3>清洗结果还是空的</h3><p>导入表后选「放入清洗结果」，或用上面下拉把数据池的表确认进来。</p></div></div>`;
    }else{
      html+=`<div class="grid-cards">`+tables.map(t=>`<div class="stat-card" onclick="App.crViewTable('${t.id}')">
        <div class="t">${t.emoji||'🧼'}${esc(t.name)}</div>
        <div class="m">${t.fields.length} 个字段 · ${t.records.length} 行${t._from?' · 已核对':''}</div>
        <div class="big">${t.records.length} <span style="font-size:12px;color:var(--txt3)">行</span></div>
        <div class="row-actions" style="margin-top:8px" onclick="event.stopPropagation()">
          <span class="mini-ic del" onclick="App.crDelTable('${t.id}')">✕ 删除</span>
        </div></div>`).join('')+`</div>`;
      if(DB.ui.crTableId){
        const t=byId(tables,DB.ui.crTableId);
        if(t)html+=`<div class="card" style="margin-top:16px"><h3>👀 ${esc(t.name)} <span style="font-size:11px;color:var(--txt3)">预览 · 前 8 行</span></h3>
          <div class="tbl-wrap" style="margin-top:10px"><table class="tbl"><thead><tr>${t.fields.map(f=>`<th>${esc(f.name)}</th>`).join('')}</tr></thead><tbody>
          ${(t.records||[]).slice(0,8).map(r=>`<tr>${t.fields.map(f=>`<td>${esc(r.cells[f.id])}</td>`).join('')}</tr>`).join('')}
          </tbody></table></div></div>`;
      }
    }
    const el=document.getElementById('wsBody');if(el)el.innerHTML=html;
    return html;
  },

  /* ===== 字段元数据 D4 / 排序筛选分组 A4.6 ===== */
  fieldMeta(fid){
    const t=curTable()||byId(DB.pool,DB.ui.tableId);if(!t)return;
    const f=byId(t.fields,fid);if(!f)return;
    const m=t._meta=t._meta||{};const cur=m[fid]||{};
    openModal('字段信息 · '+f.name,
      `<div class="field"><label>单位</label><input id="fmUnit" value="${esc(cur.unit||'')}" placeholder="如：元 / 件 / %"></div>
       <div class="field"><label>含义说明</label><input id="fmDesc" value="${esc(cur.desc||'')}" placeholder="这个字段代表什么"></div>
       <div class="field"><label>数据来源</label><input id="fmSrc" value="${esc(cur.src||'')}" placeholder="如：2025销售表 / 手工录入"></div>
       <div class="hint">元数据随备份一起导出，半年后也能看懂字段含义。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveFieldMeta('${fid}')">保存</button>`);
  },
  saveFieldMeta(fid){
    const t=curTable()||byId(DB.pool,DB.ui.tableId);t._meta=t._meta||{};
    t._meta[fid]={unit:document.getElementById('fmUnit').value,desc:document.getElementById('fmDesc').value,src:document.getElementById('fmSrc').value};
    AUDIT('编辑字段元数据');persist();closeModal();renderAll();toast('已保存');
  },
  setSort(){
    const p=curPage();if(!p)return;
    const opts=allLocalFields(p).map(f=>`<option value="${f.id}" ${p.sort&&p.sort.fid===f.id?'selected':''}>${esc(f.name)}</option>`).join('');
    openModal('排序',
      `<div class="field"><label>按字段排序</label><select id="sortF"><option value="">不排序</option>${opts}</select></div>
       <div class="field"><label>方向</label><select id="sortDir"><option value="asc">升序 ↑</option><option value="desc">降序 ↓</option></select></div>`,
      `<button class="btn" onclick="App.clearSort()">清除</button><button class="btn primary" onclick="App.saveSort()">应用</button>`);
  },
  saveSort(){const p=curPage(),fid=document.getElementById('sortF').value;p.sort=fid?{fid,dir:document.getElementById('sortDir').value}:null;persist();closeModal();renderAll();toast('已排序');},
  clearSort(){const p=curPage();p.sort=null;persist();closeModal();renderAll();},
  setFilter(){
    const p=curPage();if(!p)return;
    const opts=allLocalFields(p).map(f=>`<option value="${f.id}" ${p.filter&&p.filter.fid===f.id?'selected':''}>${esc(f.name)}</option>`).join('');
    openModal('筛选',
      `<div class="field"><label>字段</label><select id="filterF"><option value="">不筛选</option>${opts}</select></div>
       <div class="field"><label>包含文字 / 数值 ≥</label><input id="filterV" value="${esc(p.filter?v:'')}" placeholder="输入关键词"></div>`,
      `<button class="btn" onclick="App.clearFilter()">清除</button><button class="btn primary" onclick="App.saveFilter()">应用</button>`);
  },
  saveFilter(){const p=curPage(),fid=document.getElementById('filterF').value,v=document.getElementById('filterV').value;p.filter=fid?{fid,v}:null;persist();closeModal();renderAll();toast('已筛选');},
  clearFilter(){const p=curPage();p.filter=null;persist();closeModal();renderAll();},
  setGroup(){
    const p=curPage();if(!p)return;
    const opts=allLocalFields(p).map(f=>`<option value="${f.id}" ${p.group===f.id?'selected':''}>${esc(f.name)}</option>`).join('');
    openModal('分组',
      `<div class="field"><label>按字段分组（相同值排在一起）</label><select id="groupF"><option value="">不分组</option>${opts}</select></div>`,
      `<button class="btn" onclick="App.clearGroup()">清除</button><button class="btn primary" onclick="App.saveGroup()">应用</button>`);
  },
  saveGroup(){const p=curPage();p.group=document.getElementById('groupF').value||null;persist();closeModal();renderAll();toast('已分组');},
  clearGroup(){const p=curPage();p.group=null;persist();closeModal();renderAll();}
});

/* 工具：本Sheet所有字段 */
function allLocalFields(p){
  const src=pageSource(p);const arr=[];
  if(src)src.fields.forEach(f=>arr.push({id:f.id,name:(p.fieldOverrides||{})[f.id]?.name||f.name,type:f.type}));
  (p.extraFields||[]).forEach(f=>arr.push(f));
  return arr;
}
function decodeText(buf,enc){
  try{return new TextDecoder(enc).decode(buf);}catch(e){return new TextDecoder('utf-8').decode(buf);}
}
function nodeLabel(n){
  if(n.type==='column'){
    if(n.tableId==='@')return '本页.'+((window._DW_EXT&&byId(DB.pool,n.tableId))?'列':n.fieldId.slice(-4));
    const t=byId(DB.pool,n.tableId),f=t&&byId(t.fields,n.fieldId);return (t?t.name:'?')+'.'+(f?f.name:'?');
  }
  if(n.type==='param'){const s=curScenario(),p=s&&byId(s.params,n.paramId);return '参数.'+(p?p.name:'?');}
  if(n.type==='const')return '值'+n.value;
  return n.op||'?';
}

/* ===== 覆盖渲染路由：接入所有新视图 ===== */
window.renderWS=function renderWS(){
  const v=DB.ui.view;
  if(v==='pool')renderPool();
  else if(v==='params')renderParams();
  else if(v==='clean')_D.renderClean();
  else if(v==='charts')_D.renderCharts();
  else if(v==='search')_D.renderSearch();
  else if(v==='backup')_D.renderBackup();
  else if(v==='logs')_D.renderLogs();
  else if(v==='plugins')_D.renderPlugins();
  else renderScenario();
};

/* ===== 覆盖导出JSON：带版本与日志 ===== */
App.exportJSON=function(){
  const out=_deep(DB);out.meta=out.meta||{};out.meta.exportedAt=new Date().toISOString();out.meta.app='数据工作台';
  _download('数据工作台备份_'+new Date().toISOString().slice(0,10)+'.json',JSON.stringify(out,null,2),'application/json');
  AUDIT('导出备份');toast('备份已下载');
};

/* ===== 初始化：重跑计算 + 渲染 ===== */
DB=window._DW_EXT.upgradeDB(DB);
runAllCalcs();
renderAll();
AUDIT('打开软件');
persist();
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   文件夹自动同步（Stage 3 扩展）：选一个本地文件夹，页面开着时定时扫描，
   变化的文件自动同步进数据池对应表。兼容 HTTPS(可持久化授权) 与 file://(降级)。
   数据映射：文件名(去扩展名) = 数据池表名；同名字段复用 ID，引用不断。
   ================================================================== */
(()=>{ try{
  /* ---------- 配置存 localStorage（独立于 DB，避免污染备份结构） ---------- */
  const SYNC_LS='dw_folder_sync_v1';
  const DEF={dirName:'',interval:20,enabled:false,maps:[],lastSync:0,log:[],mode:'',handleId:'',selectedFiles:null,filePaths:[],browseDir:''};
  let S;
  try{S=Object.assign({},DEF,JSON.parse(localStorage.getItem(SYNC_LS)||'{}'));}
  catch(e){S=Object.assign({},DEF);}
  let dirHandle=null;          // FileSystemDirectoryHandle（HTTPS 持久化用）
  let snapFiles=null;          // file:// 降级：一次选择的 FileList 快照
  let timer=null, scanning=false;

  const save=()=>{try{localStorage.setItem(SYNC_LS,JSON.stringify(S));}catch(e){}};
  const log=(a)=>{S.log.unshift({tm:Date.now(),a});if(S.log.length>60)S.log.length=60;};

  /* ---------- IndexedDB：持久化目录句柄（file:// 下不可用，优雅降级） ---------- */
  function idbOpen(){return new Promise((res,rej)=>{try{const r=indexedDB.open('dw_sync',1);r.onupgradeneeded=()=>{try{r.result.createObjectStore('h');}catch(e){}};r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error);}catch(e){rej(e);}});}
  async function idbPut(h){try{const d=await idbOpen();await new Promise((res,rej)=>{const t=d.transaction('h','readwrite');t.objectStore('h').put(h,'dir');t.oncomplete=res;t.onerror=()=>rej(t.error);});}catch(e){}}
  async function idbGet(){try{const d=await idbOpen();return await new Promise((res)=>{try{const q=d.transaction('h','readonly').objectStore('h').get('dir');q.onsuccess=()=>res(q.result);q.onerror=()=>res(null);}catch(e){res(null);}});}catch(e){return null;}}

  /* ---------- 解析文件内容 → [{name,head,rows}]（Excel 可含多工作表） ---------- */
  // 数据源只认 Excel：其它格式不识别、不展示、不允许加入
  const SUPPORTED_RE=/\.(xlsx|xls|xlsm|xlsb)$/i;
  const EXCEL_RE=/^(xlsx|xls|xlsm|xlsb)$/i;
  function parseAny(name,data){
    // data: {text} 或 {buf}
    if(data.buf&&window._XL&&window._XL.isExcel(name)){
      return window._XL.toTables(data.buf,name.replace(/\.[^.]+$/,''));
    }
    const text=data.text||'';
    if(/\.json$/i.test(name)){
      try{const j=JSON.parse(text);const arr=Array.isArray(j)?j:(j.data||[]);const head=Object.keys(arr[0]||{});return [{sheet:'',head,rows:arr.map(o=>head.map(k=>o[k]??''))}];}catch(e){return [];}
    }
    let t=text.replace(/^\uFEFF/,'');
    if(/\.(tsv|tab)$/i.test(name))t=t.split('\t').join(',');
    const all=parseCSV(t);
    return [{sheet:'',head:all[0]||[],rows:all.slice(1)}];
  }
  // 同步一张表：同名表→按列名复用字段ID 覆盖数据；否则新建
  function upsertTable(name,head,rows){
    const existing=DB.pool.find(t=>t.name===name);
    const types=head.map((_,i)=>rows.length&&rows.every(r=>String(r[i]??'').trim()!==''&&!isNaN(Number(r[i])))?'number':'text');
    const nl=head.map((h,i)=>(h||'').trim()||('列'+(i+1)));
    let t;
    if(existing){
      const oldFields=existing.fields.slice();
      existing.fields=nl.map((nm,i)=>{
        const hit=oldFields.find(f=>f.name===nm);
        return hit?Object.assign({},hit,{type:types[i]}):{id:'f'+uid('c').slice(2),name:nm,type:types[i]};
      });
      existing.records=rows.map(row=>({id:uid('r'),cells:Object.fromEntries(existing.fields.map((f,i)=>[f.id,row[i]!==undefined?row[i]:'']))}));
      existing.emoji=existing.emoji||'📁';
      t=existing;
    }else{
      const fields=nl.map((nm,i)=>({id:'f'+uid('c').slice(2),name:nm,type:types[i]}));
      const records=rows.map(row=>({id:uid('r'),cells:Object.fromEntries(fields.map((f,i)=>[f.id,row[i]!==undefined?row[i]:'']))}));
      t={id:uid('t'),name,emoji:'📁',fields,records};
      DB.pool.push(t);
    }
    return t;
  }

  /* ---------- 文件指纹：按 文件名+大小+修改时间 判断是否变化 ---------- */
  const fpOf=f=>`${f.name}|${f.size}|${f.lastModified}`;
  function readFiles(){
    if(S.mode==='picker'&&dirHandle){
      // 递归遍历所有层级子文件夹；rel = 相对根的路径
      return (async()=>{
        const out=[];
        const walk=async(h,prefix)=>{
          for await(const [name,ent] of h.entries()){
            const rel=prefix?prefix+'/'+name:name;
            if(ent.kind==='directory'){await walk(ent,rel);}
            else if(ent.kind==='file'&&SUPPORTED_RE.test(name)){out.push({name,rel,file:await ent.getFile()});}
          }
        };
        await walk(dirHandle,'');
        return out;
      })();
    }
    if(S.mode==='snapshot'&&snapFiles){
      const out=[];for(const f of snapFiles){
        if(!SUPPORTED_RE.test(f.name))continue;
        // webkitRelativePath 形如 "根文件夹/二级/三级/文件.csv"，去掉第一段根名
        let rel=f.name;
        const rp=f.webkitRelativePath||'';
        if(rp){const parts=rp.split('/');rel=parts.length>1?parts.slice(1).join('/'):f.name;}
        out.push({name:f.name,rel,file:f});
      }
      return Promise.resolve(out);
    }
    return Promise.resolve(null);
  }
  async function readData(f){
    if(window._XL&&window._XL.isExcel(f.name)){
      return {buf:await new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(r.result);r.onerror=()=>rej(r.error);r.readAsArrayBuffer(f);})};
    }
    const text=f.text?await f.text():await new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(r.result);r.onerror=()=>rej(r.error);r.readAsText(f,'utf-8');});
    return {text};
  }

  /* ---------- 扫描并同步 ---------- */
  async function scan(manual){
    if(scanning)return;scanning=true;
    try{
      const files=await readFiles();
      if(!files){if(manual)toast('请先连接文件夹','err');return;}
      // 刷新文件清单（供界面勾选用），保留已勾选状态
      S.filePaths=files.map(f=>f.rel).sort();
      if(S.selectedFiles===null)S.selectedFiles=S.filePaths.slice(); // 首次默认全选
      else S.selectedFiles=S.selectedFiles.filter(p=>S.filePaths.includes(p)); // 去掉已不存在的
      if(manual)save();
      const picked=files.filter(f=>S.selectedFiles.includes(f.rel));
      if(!picked.length){if(manual)toast('没有勾选任何文件，请先在下方文件列表里勾选','err');return;}
      let changed=0,added=0,failed=0,rowTotal=0;
      for(const {name,rel,file} of picked){
        const fp=fpOf(file);
        const recs=S.maps.filter(m=>m.file===rel);
        if(recs.length&&recs.every(m=>m.fp===fp))continue; // 未变化
        try{
          const data=await readData(file);
          const tables=parseAny(name,data);
          if(!tables.length||!tables[0].head.length)throw new Error('空表头');
          // 同一文件的旧映射（按相对路径 rel 匹配），逐工作表复用
          const oldRecs=S.maps.filter(m=>m.file===rel);
          tables.forEach((tb,idx)=>{
            const {head,rows}=tb;
            if(!head.length)return;
            // 表名用纯文件名（不带本地文件夹路径），同名文件自动加序号区分；多工作表追加工作表名
            let baseName=name.replace(/\.[^.]+$/,'');
            let wanted=tables.length>1?(baseName+'_'+(tb.sheet||('表'+(idx+1)))):baseName;
            // 已有映射复用原表名；否则若同名表已被别的文件占用则加序号
            const rec0=oldRecs[idx]||oldRecs.find(m=>m.table&&m.table.replace(/_\d+$/,'').startsWith(wanted));
            let tableName=wanted;
            if(rec0&&rec0.table)tableName=rec0.table;
            else{
              let k=2,stem=wanted;
              while(DB.pool.some(t=>t.name===tableName)&&!oldRecs.some(m=>m.table===tableName)){tableName=stem+' ('+(k++)+')';}
            }
            upsertTable(tableName,head,rows);
            rowTotal+=rows.length;
            const rec=oldRecs[idx]||oldRecs.find(m=>m.table===tableName);
            if(rec){rec.fp=fp;rec.tm=Date.now();rec.rows=rows.length;rec.table=tableName;changed++;}
            else{S.maps.push({file:rel,fp,tm:Date.now(),rows:rows.length,table:tableName});added++;}
          });
        }catch(e){failed++;}
      }
      if(changed||added){
        S.lastSync=Date.now();save();persist();
        try{window.runAllCalcs&&window.runAllCalcs();}catch(e){}
        renderAll();
        log(`同步：新增${added} 更新${changed} 共${rowTotal}行${failed?' 失败'+failed:''}`);
        try{window._DW_EXT.AUDIT('文件夹同步',`新增${added} 更新${changed}`);}catch(e){}
        toast(`已同步：新增 ${added} 张、更新 ${changed} 张，共 ${rowTotal} 行${failed?'，失败 '+failed:''}`);
      }else if(manual){toast('没有变化，已是最新');}
    }finally{scanning=false;}
  }

  /* ---------- 仅枚举文件清单（不写表），用于连接后先勾选 ---------- */
  async function discover(){
    if(scanning)return;
    const files=await readFiles();
    if(!files){toast('请先连接文件夹','err');return;}
    S.filePaths=files.map(f=>f.rel).sort();
    if(S.selectedFiles===null)S.selectedFiles=S.filePaths.slice();
    else S.selectedFiles=S.selectedFiles.filter(p=>S.filePaths.includes(p));
    save();renderAll();
    toast('已发现 '+S.filePaths.length+' 个文件，勾选后点「立即同步」');
  }

  /* ---------- 连接文件夹 ---------- */
  async function connect(){
    // 优先用 File System Access API（仅 HTTPS / localhost；file:// 下浏览器不允许，直接走降级）
    const secure=location.protocol==='https:'||location.protocol==='http:'&&/^(localhost|127\.0\.0\.1)$/.test(location.hostname);
    if(secure&&window.showDirectoryPicker){
      try{
        dirHandle=await window.showDirectoryPicker({mode:'read'});
        S.mode='picker';S.dirName=dirHandle.name;S.selectedFiles=null;S.browseDir='';
        await idbPut(dirHandle);save();
        toast('已连接文件夹：'+dirHandle.name);
        await discover();startTimer();return;
      }catch(e){if(e&&e.name==='AbortError'){toast('已取消');return;}/* 权限/不支持→降级 */}
    }
    // 降级：普通文件夹选择（file:// 也能用，但只能读一次快照）
    let inp=document.getElementById('syncDirInput');
    if(!inp){inp=document.createElement('input');inp.type='file';inp.id='syncDirInput';inp.multiple=true;
      inp.setAttribute('webkitdirectory','');inp.setAttribute('directory','');inp.style.display='none';
      inp.addEventListener('change',()=>{snapFiles=inp.files;S.mode='snapshot';S.dirName=(inp.files[0]&&inp.files[0].webkitRelativePath||'').split('/')[0]||'本地文件夹';S.selectedFiles=null;S.browseDir='';save();toast('已选择文件夹：'+S.dirName);discover();startTimer();});
      document.body.appendChild(inp);}
    inp.value='';inp.click();
  }
  async function restore(){
    if(S.mode==='picker'){
      const h=await idbGet();
      if(h){
        try{const p=await h.queryPermission({mode:'read'});if(p==='granted'){dirHandle=h;S.dirName=h.name;save();startTimer();}}
        catch(e){}
      }
    }
  }
  function startTimer(){
    clearInterval(timer);
    if(!S.enabled)return;
    timer=setInterval(()=>{if(S.mode==='picker'||S.mode==='snapshot')scan(false);},Math.max(5,Number(S.interval)||20)*1000);
  }
  function disconnect(){clearInterval(timer);timer=null;dirHandle=null;snapFiles=null;S.mode='';S.dirName='';S.enabled=false;S.browseDir='';S.selectedFiles=null;S.filePaths=[];idbGet().then(h=>{if(h)idbPut(null).catch(()=>{});});save();renderAll();toast('已断开文件夹连接');}

  /* ---------- 视图 ---------- */
  const FICON=`<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" style="width:15px;height:15px;vertical-align:-2px"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>`;
  const jstr=(x)=>String(x).replace(/\\/g,'\\\\').replace(/'/g,"\\'");
  function listing(){
    const cur=S.browseDir||'',prefix=cur?cur+'/':'',dirs=new Set(),files=[];
    (S.filePaths||[]).forEach(p=>{
      if(!p.startsWith(prefix))return;
      const rest=p.slice(prefix.length);if(!rest)return;
      const i=rest.indexOf('/');
      if(i>=0)dirs.add(rest.slice(0,i));else files.push({p,n:rest});
    });
    return {dirs:[...dirs].sort(),files};
  }
  function renderSync(){
    const head=document.getElementById('wsHead');
    if(head)head.innerHTML=`<div class="ws-title"><span class="emoji">${FICON}</span>数据源 · 文件夹浏览器</div>`;
    const body=document.getElementById('wsBody');if(!body)return;
    const canPersist=!!window.showDirectoryPicker;
    // 快照模式刷新后 snapFiles 丢失 → 连接实际失效，明确提示，避免"显示已连接却加不进去"
    const stale=!!(S.mode==='snapshot'&&!snapFiles&&(S.filePaths||[]).length);
    const conn=S.mode==='picker'&&dirHandle||S.mode==='snapshot'&&snapFiles;
    const stat=stale?`<span style="color:#ffb84d">⚠ 连接已失效（页面刷新过），请点「重新选择文件夹」后再加入</span>`:
      (conn?`<span style="color:var(--ok)">● 已连接：${esc(S.dirName||'文件夹')}</span>`:`<span style="color:var(--txt3)">○ 未连接</span>`);
    const modeTxt=S.mode==='picker'?'自动检测':S.mode==='snapshot'?'快照模式（重新选文件夹刷新）':'—';
    const fl=(t,on)=>`<span style="padding:4px 10px;border-radius:6px;background:${on?'var(--accent-soft)':'rgba(255,255,255,.04)'};color:${on?'var(--accent)':'var(--txt3)'};border:1px solid ${on?'var(--accent)':'var(--line)'}">${t}</span>`;
    const flow=[fl('① 关联文件夹',!!conn),fl('② 挑 Excel',!!(S.filePaths&&S.filePaths.length)),fl('③ 加入数据池',!!(S.maps&&S.maps.length)),fl('④ 数据清洗→清洗结果',false),fl('⑤ 画布取数分析',false)].join('<span style="color:var(--txt3)">›</span>');
    let html=`<div class="card">
      <div class="ws-title" style="font-size:15px"><span class="emoji">${FICON}</span>数据源 · 文件夹</div>
      <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin:12px 0 10px">${flow}</div>
      <p class="hint" style="margin:6px 0 12px;line-height:1.7">
        流程：关联文件夹 → 在下方浏览器点进含 Excel 的子文件夹勾选 → 点「加入数据池」→ 到左侧「🧹 数据清洗」页确认/加工 → 结果进「清洗结果」→ 画布取数分析。<br>
        连接状态：${stat} ｜ 检测方式：${modeTxt} ｜ 只识别 Excel（.xlsx/.xls/.xlsm/.xlsb），其它格式自动忽略；多工作表各生成一张表。加入后去左侧「数据池」查看。
      </p>
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center">
        <button class="btn primary sm" onclick="App.syncConnect()">${FICON} ${conn?'重新选择文件夹':'关联文件夹'}</button>
        <button class="btn sm" onclick="App.syncScan()">＋ 加入数据池</button>
        ${stale?'<span class="hint" style="color:#ffb84d">快照已失效，先点「重新选择文件夹」</span>':''}
        ${conn?`<button class="btn sm" onclick="App.syncEnable()">${S.enabled?'⏸ 暂停自动':'▶ 开启自动'}</button>
        <button class="btn sm ghost" onclick="App.syncDisconnect()">断开</button>`:''}
      </div>
      <div class="hint" style="margin-top:10px">上次同步：${S.lastSync?window._DW_EXT._fmtTime(S.lastSync):'尚未同步'} ｜ 自动检测：${S.enabled?'<span style="color:var(--ok)">开</span>':'<span style="color:var(--txt3)">关</span>'}${canPersist?'':' ｜ 本地文件为快照模式，文件改动需重新选文件夹'}</div>
    </div>`;
    // 文件夹浏览器（面包屑 + 子文件夹 + 当前目录文件）
    html+=`<div class="card" style="margin-top:16px"><h3>${FICON} 文件浏览器</h3>`;
    if(!conn||!S.filePaths||!S.filePaths.length){
      html+=`<div class="hint" style="padding:14px 0">关联文件夹后，这里会像文件管理器一样显示文件夹层级：点文件夹进入子目录，勾选里面的文件，再点上方「加入数据池」。</div>`;
    }else{
      const cur=S.browseDir||'';
      let crumb=`<span onclick="App.syncBrowse('')" style="cursor:pointer;color:${cur?'var(--accent)':'var(--txt2)'}">${esc(S.dirName||'根目录')}</span>`;
      const segs=cur?cur.split('/'):[];let acc='';
      segs.forEach((sg,i)=>{acc=(i?acc+'/':'')+sg;crumb+=` <span style="color:var(--txt3)">/</span> <span onclick="App.syncBrowse('${jstr(acc)}')" style="cursor:pointer;color:${i===segs.length-1?'var(--txt2)':'var(--accent)'}">${esc(sg)}</span>`;});
      html+=`<div style="margin:10px 0 12px;font-size:13px">${crumb}</div>`;
      const {dirs,files}=listing();const sel=S.selectedFiles||[];
      html+=`<div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
        <button class="btn sm" onclick="App.syncSelDir()">☑ 全选当前目录</button>
        <button class="btn sm ghost" onclick="App.syncSelNone()">☐ 清空选择</button>
        <span class="hint">本目录 ${dirs.length} 个子文件夹 · ${files.length} 个文件 ｜ 全局已勾选 ${sel.length} 个</span>
      </div>`;
      html+=`<div style="border:1px solid var(--line);border-radius:8px;overflow:hidden">`;
      dirs.forEach(d=>{
        const full=cur?cur+'/'+d:d;
        html+=`<div class="sync-dir" onclick="App.syncBrowse('${jstr(full)}')" style="display:flex;align-items:center;gap:9px;padding:10px 12px;cursor:pointer;border-bottom:1px solid var(--line)">
          <span style="color:var(--accent)">${FICON}</span><span style="flex:1">${esc(d)}</span><span style="color:var(--txt3);font-size:11px">文件夹 ›</span></div>`;
      });
      files.forEach(f=>{
        const on=sel.includes(f.p);const ext=f.n.split('.').pop().toUpperCase();
        html+=`<label class="sync-file" style="display:flex;align-items:center;gap:9px;padding:10px 12px;cursor:pointer;border-bottom:1px solid var(--line)">
          <input type="checkbox" ${on?'checked':''} onchange="App.syncToggleFile(${JSON.stringify(f.p)},this.checked)" style="width:auto">
          <span style="flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(f.n)}</span>
          <span style="color:var(--txt3);font-size:11px">${esc(ext)}</span></label>`;
      });
      if(!dirs.length&&!files.length)html+=`<div class="hint" style="padding:16px;text-align:center">这个文件夹里没有可识别的数据文件</div>`;
      html+=`</div>`;
    }
    html+=`</div>`;
    html+=`<div class="card" style="margin-top:16px"><h3>🧾 同步日志</h3><div class="hint" style="margin-top:8px;line-height:1.9">`+
      (S.log.length?S.log.map(l=>`<div>${window._DW_EXT._fmtTime(l.tm)} · ${esc(l.a)}</div>`).join(''):'暂无日志')+`</div></div>`;
    body.innerHTML=html;
  }

  /* ---------- 覆盖渲染路由：加入 sync 视图与侧栏入口 ---------- */
  const _prevWS=window.renderWS;
  window.renderWS=function(){if(DB.ui.view==='sync')return renderSync();return _prevWS&&_prevWS();};

  /* ---------- App 方法 ---------- */
  App.goSync=function(){DB.ui.view='sync';persist();renderAll();};
  App.syncConnect=connect;
  App.syncScan=function(){scan(true);};
  App.syncEnable=function(){S.enabled=!S.enabled;save();startTimer();renderAll();toast(S.enabled?'已开启自动检测':'已暂停自动检测');};
  App.syncDisconnect=disconnect;
  App.syncInterval=function(v){S.interval=Number(v)||20;save();startTimer();toast('检测间隔：'+S.interval+' 秒');};
  App.syncSelAll=function(){S.selectedFiles=(S.filePaths||[]).slice();save();renderAll();toast('已全选 '+S.selectedFiles.length+' 个文件');};
  App.syncSelNone=function(){S.selectedFiles=[];save();renderAll();toast('已取消全选');};
  App.syncToggleFile=function(p,on){S.selectedFiles=S.selectedFiles||[];const i=S.selectedFiles.indexOf(p);if(on&&i<0)S.selectedFiles.push(p);if(!on&&i>=0)S.selectedFiles.splice(i,1);save();renderAll();};
  App.syncBrowse=function(dir){S.browseDir=dir||'';save();renderAll();};
  App.syncSelDir=function(){
    const cur=S.browseDir||'',prefix=cur?cur+'/':'';
    S.selectedFiles=S.selectedFiles||[];
    (S.filePaths||[]).forEach(p=>{if(p.startsWith(prefix)&&!S.selectedFiles.includes(p))S.selectedFiles.push(p);});
    save();renderAll();toast('已全选当前目录及其子目录');
  };

  /* ---------- 初始化 ---------- */
  restore().then(()=>{renderAll();startTimer();});
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   Stage 4：字段能力增强（从老多维表移植 + 扩展）
   - 字段类型：文本/数字(整数·小数·百分比·分数·货币)/日期/人员/单选/多选/
     勾选/评分/进度/邮箱/电话/网址/公式/关联/引用/汇总/自动编号
   - 字段公式：{字段名} 引用同行字段，支持 + - * / 与函数
   - 条件关联：本页字段 = 目标表字段 → 引用/汇总目标字段（动态）
   - 条件格式：大于/小于/区间/异常值 → 颜色与标记
   - 字段拖拽移动、筛选、排序（视图级，不改原始数据）
   全部作用于"Sheet字段"层，不污染数据池原始数据。
   ================================================================== */
(()=>{ try{
  const XT=window._DW_EXT||{};
  const xlog=(a)=>{try{XT.AUDIT('字段增强',a);}catch(e){}};
  const TYPES={
    text:{ic:'Aa',nm:'文本'},number:{ic:'#',nm:'数字'},integer:{ic:'1',nm:'整数'},
    decimal:{ic:'0.0',nm:'小数'},percent:{ic:'%',nm:'百分比'},fraction:{ic:'½',nm:'分数'},
    currency:{ic:'¥',nm:'货币'},date:{ic:'📅',nm:'日期'},person:{ic:'👤',nm:'人员'},
    select:{ic:'◉',nm:'单选'},multi:{ic:'☑',nm:'多选'},checkbox:{ic:'✓',nm:'勾选'},
    rating:{ic:'★',nm:'评分'},progress:{ic:'▰',nm:'进度'},email:{ic:'✉',nm:'邮箱'},
    phone:{ic:'📞',nm:'电话'},url:{ic:'🔗',nm:'网址'},
    formula:{ic:'ƒ',nm:'公式'},link:{ic:'🔗',nm:'关联'},lookup:{ic:'↗',nm:'引用'},
    rollup:{ic:'Σ',nm:'汇总'},autoNumber:{ic:'№',nm:'自动编号'}
  };
  const NUMERIC=new Set(['number','integer','decimal','percent','fraction','currency','rating','progress','formula','rollup']);
  const PALETTE=['#6d8cff','#ff6b8a','#3ddc97','#ffb84d','#9b6dff','#22d3ee','#ec4899','#94a3b8'];
  const colorOf=s=>{let h=0,s0=String(s);for(let i=0;i<s0.length;i++)h=s0.charCodeAt(i)+((h<<5)-h);return PALETTE[Math.abs(h)%PALETTE.length];};
  const tname=t=>(TYPES[t]||TYPES.text).nm, tic=t=>(TYPES[t]||TYPES.text).ic;

  /* ---------- 字段元数据：Sheet覆盖层 extra字段 统一读取 ---------- */
  // 返回所有本页可见字段（源表字段带覆盖 + 自定义列），带 _kind:src|extra
  function localFields(p){
    const out=[],src=pageSource(p);
    if(src)(src.fields||[]).filter(f=>!f.hidden).forEach(f=>{
      const ov=(p.fieldOverrides||{})[f.id]||{};
      out.push(Object.assign({},f,ov,{id:f.id,name:ov.name||f.name,type:ov.type||f.type,_kind:'src'}));
    });
    (p.extraFields||[]).filter(f=>!f.hidden).forEach(f=>out.push(Object.assign({},f,{_kind:'extra'})));
    return out;
  }
  function findField(p,fid){
    const src=pageSource(p);
    if(src&&byId(src.fields,fid)){const f=byId(src.fields,fid),ov=(p.fieldOverrides||{})[fid]||{};return Object.assign({},f,ov,{id:fid,name:ov.name||f.name,type:ov.type||f.type,_kind:'src'});}
    const e=byId(p.extraFields||[],fid);if(e)return Object.assign({},e,{_kind:'extra'});
    return null;
  }
  // 写回字段元数据（Sheet覆盖层）
  function writeField(p,fid,obj){
    snapshot();
    const src=pageSource(p);
    if(src&&byId(src.fields,fid)){p.fieldOverrides=p.fieldOverrides||{};p.fieldOverrides[fid]=Object.assign({},p.fieldOverrides[fid]||{},obj);}
    else{const e=byId(p.extraFields||[],fid);if(e)Object.assign(e,obj);}
    persist();
  }

  /* ---------- 数字格式化 ---------- */
  function fracStr(x){
    if(!isFinite(x))return String(x);
    const sign=x<0?'-':'',a=Math.abs(x);
    const whole=Math.floor(a),frac=a-whole;
    if(frac<1e-9)return sign+whole;
    let bn=0,bd=1,be=1;
    for(let d=2;d<=100;d++){const n=Math.round(frac*d),e=Math.abs(frac-n/d);if(e<be){be=e;bn=n;bd=d;}}
    if(be>0.01)return sign+a.toFixed(3);
    const gcd=(x,y)=>y?gcd(y,x%y):x,g=gcd(bn,bd)||1;
    return sign+(whole?whole+' ':'')+(bn/g)+'/'+(bd/g);
  }
  function fmtNum(f,v){
    if(v===''||v==null||v==='公式错误')return v;
    const t=f.type;
    if(!NUMERIC.has(t))return v;
    const n=Number(v);if(isNaN(n))return v;
    const dec=f.decimals;
    if(t==='percent'){const m=f.percentMul===0?n:n*100;return m.toFixed(dec!=null?dec:1)+'%';}
    if(t==='currency')return '¥'+n.toLocaleString('zh-CN',{minimumFractionDigits:dec!=null?dec:2,maximumFractionDigits:dec!=null?dec:2});
    if(t==='integer')return String(Math.round(n));
    if(t==='fraction')return fracStr(n);
    if(t==='decimal'||t==='number'||t==='rollup')return dec!=null?n.toFixed(dec):String(Math.round(n*1e4)/1e4);
    return String(n);
  }

  /* ---------- 受限公式求值：数字/运算符/字符串/常用函数 ---------- */
  function evalExpr(expr,getVal){
    if(!expr)return '';
    let s=String(expr).replace(/\{([^}]+)\}/g,(_,nm)=>{
      const v=getVal(nm.trim());const n=Number(v);
      return (v!==''&&v!=null&&!isNaN(n))?String(n):JSON.stringify(String(v==null?'':v));
    });
    // 安全白名单：数字 运算 括号 引号字符串 逗号 比较符 中文 英文字母函数名 空格
    if(!/^[\d+\-*/().%,\s"'<>=!　-龥a-zA-Z]+$/.test(s))return '公式错误';
    const FN={
      ROUND:Math.round,FLOOR:Math.floor,CEIL:Math.ceil,ABS:Math.abs,
      MAX:(...a)=>Math.max(...a),MIN:(...a)=>Math.min(...a),
      SUM:(...a)=>a.reduce((x,y)=>x+num(y),0),
      AVG:(...a)=>a.length?a.reduce((x,y)=>x+num(y),0)/a.length:0,
      IF:(c,a,b)=>c?a:b, LEN:s=>String(s).length,
      CONCAT:(...a)=>a.join(''), INT:Math.trunc, SQRT:Math.sqrt, POW:Math.pow
    };
    try{
      const keys=Object.keys(FN);
      const fn=new Function(...keys,'"use strict";return ('+s+')');
      const r=fn(...keys.map(k=>FN[k]));
      if(typeof r==='number')return isFinite(r)?Math.round(r*1e4)/1e4:'错误';
      return r;
    }catch(e){return '公式错误';}
  }

  /* ---------- 核心取值：原始值 / 公式 / 关联 / 引用 / 汇总 ---------- */
  function cellVal(p,f,row,depth){
    depth=depth||0;if(depth>6)return '';
    const raw=pageCellValue(p,f.id,row);
    if(f.type==='formula'){
      return evalExpr(f.expr,(nm)=>{
        const target=localFields(p).find(x=>x.name===nm||x.id===nm);
        return target?cellVal(p,target,row,depth+1):0;
      });
    }
    if(f.type==='link'){
      // 条件关联：本页字段值 = 目标表字段值，返回匹配记录列表（主文本）
      const cfg=f.linkCfg||{};const tgt=byId(DB.pool,cfg.tableId);
      if(!tgt)return '';
      const self=findByIdOrName(p,cfg.localField);const lv=self?cellVal(p,self,row,depth+1):'';
      const tf=byId(tgt.fields,cfg.targetField);
      const hits=tgt.records.filter(r=>tf&&String(r.cells[tf.id])===String(lv));
      const prim=tgt.fields[0];
      return hits.map(r=>r.cells[prim?prim.id:'']||'').filter(Boolean).join('、');
    }
    if(f.type==='lookup'||f.type==='rollup'){
      // 基于某个 link 字段，引用/汇总目标表的字段
      const cfg=f.refCfg||{},lf=findByIdOrName(p,cfg.linkField);
      if(!lf)return '';
      const lcfg=lf.linkCfg||{},tgt=byId(DB.pool,lcfg.tableId);
      if(!tgt)return '';
      const tf=byId(tgt.fields,cfg.targetField);
      if(!tf)return '';
      const self=findByIdOrName(p,lcfg.localField);const lv=self?cellVal(p,self,row,depth+1):'';
      const mtf=byId(tgt.fields,lcfg.targetField);
      const hits=tgt.records.filter(r=>mtf&&String(r.cells[mtf.id])===String(lv));
      const vals=hits.map(r=>r.cells[tf.id]).filter(v=>v!==''&&v!=null);
      if(f.type==='lookup')return vals.join('、');
      const nums=vals.map(Number).filter(n=>!isNaN(n));const agg=cfg.agg||'sum';
      if(agg==='count')return vals.length;
      if(!nums.length)return 0;
      const sum=nums.reduce((a,b)=>a+b,0);
      if(agg==='avg')return Math.round(sum/nums.length*1e4)/1e4;
      if(agg==='max')return Math.max(...nums);if(agg==='min')return Math.min(...nums);
      return Math.round(sum*1e4)/1e4;
    }
    if(f.type==='autoNumber')return String(row+1).padStart(f.pad||3,'0');
    return raw;
  }
  function findByIdOrName(p,key){if(!key)return null;return findField(p,key)||localFields(p).find(f=>f.name===key)||null;}

  /* ---------- 条件格式判定 ---------- */
  function condHit(f,v,colVals){
    const rules=f.cond||[];if(!rules.length||v===''||v==null)return null;
    const nums=(colVals||[]).map(Number).filter(n=>!isNaN(n));
    const n=Number(v);
    const mean=nums.length?nums.reduce((a,b)=>a+b,0)/nums.length:0;
    const sd=nums.length>1?Math.sqrt(nums.reduce((a,b)=>a+(b-mean)*(b-mean),0)/nums.length):0;
    for(const r of rules){
      let hit=false;
      if(r.op==='gt')hit=!isNaN(n)&&n>num(r.val);
      else if(r.op==='lt')hit=!isNaN(n)&&n<num(r.val);
      else if(r.op==='eq')hit=String(v)===String(r.val);
      else if(r.op==='between')hit=!isNaN(n)&&n>=num(r.val)&&n<=num(r.val2);
      else if(r.op==='contains')hit=String(v).includes(String(r.val));
      else if(r.op==='high')hit=sd>0&&!isNaN(n)&&n>mean+num(r.val||2)*sd;
      else if(r.op==='low')hit=sd>0&&!isNaN(n)&&n<mean-num(r.val||2)*sd;
      if(hit)return r;
    }
    return null;
  }
  const CONDC={ok:'#3ddc97',warn:'#ffb84d',err:'#ff6b8a',info:'#6d8cff',purple:'#9b6dff'};

  /* ---------- 单元格渲染（按类型） ---------- */
  function cellHTML(p,f,row,colVals){
    const v=cellVal(p,f,row);
    const hit=condHit(f,v,colVals);
    const style=hit?`background:${CONDC[hit.color]||CONDC.err}22;color:${CONDC[hit.color]||CONDC.err};font-weight:600`:'';
    const mark=hit&&hit.mark?` <span style="font-size:10px">${esc(hit.mark||'⚠')}</span>`:'';
    const edit=`onclick="App.xEditCell('${f.id}',${row})" title="点击编辑"`;
    const computed=['formula','link','lookup','rollup','autoNumber'].includes(f.type);
    const pre=computed?`<span style="opacity:.6;font-size:10px;margin-right:3px">${tic(f.type)}</span>`:'';
    let inner='';
    const t=f.type;
    if(t==='checkbox')inner=`<span class="chk ${v?'on':''}" onclick="App.xToggleChk('${f.id}',${row})">${v?'✓':''}</span>`;
    else if(t==='rating')inner=`<span class="stars">`+[1,2,3,4,5].map(i=>`<span class="${i<=num(v)?'':'off'}" onclick="App.xRate('${f.id}',${row},${i})">★</span>`).join('')+`</span>`;
    else if(t==='progress'){const n=Math.max(0,Math.min(100,num(v)));inner=`<span class="prog"><i style="width:${n}%"></i><b>${n}%</b></span>`;}
    else if(t==='select'||t==='multi'){
      const arr=t==='multi'?(Array.isArray(v)?v:(v?String(v).split(/[,，、]/):[])):(v?[v]:[]);
      inner=arr.length?arr.map(x=>`<span class="chip" style="background:${colorOf(x)}22;color:${colorOf(x)}">${esc(x)}</span>`).join(''):'<span style="color:var(--txt3)">—</span>';
    }
    else if(t==='person')inner=v?`<span class="person"><i style="background:${colorOf(v)}">${esc(String(v).slice(0,1))}</i>${esc(v)}</span>`:'<span style="color:var(--txt3)">—</span>';
    else if(t==='date')inner=v?esc(v):'<span style="color:var(--txt3)">选日期</span>';
    else if(t==='url')inner=v?`<a href="${esc(/^https?:/i.test(v)?v:'https://'+v)}" target="_blank" rel="noopener" onclick="event.stopPropagation()" style="color:var(--accent)">${esc(v)} ↗</a>`:'<span style="color:var(--txt3)">—</span>';
    else if(t==='email'||t==='phone')inner=v?esc(v):'<span style="color:var(--txt3)">—</span>';
    else inner=esc(fmtNum(f,v));
    return `<td class="xcell ${computed?'computed':''} ${NUMERIC.has(t)?'numeric':''}" ${computed?'':edit} style="${style}">${pre}${inner}${mark}</td>`;
  }

  /* ---------- 覆盖 App 方法挂到全局供后续模块使用 ---------- */
  window._FLD={TYPES,NUMERIC,localFields,findField,writeField,fmtNum,evalExpr,cellVal,condHit,cellHTML,colorOf,tname,tic};
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ===== Stage 4b：覆盖表格渲染 + 交互 ===== */
(()=>{ try{
  const F=window._FLD;
  const isNum=t=>F.NUMERIC.has(t);
  const _fmtTime=(ts)=>{try{return window._DW_EXT._fmtTime(ts);}catch(e){return '';}};

  /* ---------- 列头（带拖拽移动 + 字段编辑菜单） ---------- */
  function headCell(f,kind){
    return `<th draggable="true" data-fid="${f.id}" data-kind="${kind}" ondragstart="App.xDragStart(event,'${f.id}','${kind}')" ondragover="App.xDragOver(event)" ondrop="App.xDrop(event,'${f.id}','${kind}')">
      <span class="xh" onclick="App.xFieldMenu('${f.id}','${kind}')">${F.tic(f.type)} ${esc(f.name)}</span>
      <span class="ftype">${F.tname(f.type)}</span>
      <span class="col-menu" onclick="App.xFieldMenu('${f.id}','${kind}')">▾</span>
    </th>`;
  }
  // 用自定义渲染替换Sheet原表格（保留工具栏）
  function enhancedDataTable(p,s){
    const src=pageSource(p);
    const fields=F.localFields(p);
    const calcCols=(p.calcFields||[]).filter(c=>!c.hidden);
    const rowCount=pageRowCount(p);
    // 计算每列的全部值（供异常判定）
    const colVals={};fields.forEach(f=>colVals[f.id]=Array.from({length:rowCount},(_,i)=>F.cellVal(p,f,i)));
    // 排序/筛选（视图级，行索引重排）
    let idx=Array.from({length:rowCount},(_,i)=>i);
    if(p.xFilter&&p.xFilter.fid){
      const f=F.findField(p,p.xFilter.fid);const {op,val}=p.xFilter;
      if(f)idx=idx.filter(i=>{const v=F.cellVal(p,f,i),s=String(v);
        if(op==='eq')return s===val;if(op==='neq')return s!==val;
        if(op==='contains')return s.toLowerCase().includes(String(val).toLowerCase());
        if(op==='gt')return num(v)>num(val);if(op==='lt')return num(v)<num(val);
        if(op==='empty')return s==='';
        if(op==='high'||op==='low'){const a=colVals[f.id].map(Number).filter(n=>!isNaN(n));if(!a.length)return false;const mean=a.reduce((x,y)=>x+y,0)/a.length,sd=Math.sqrt(a.reduce((x,y)=>x+(y-mean)*(y-mean),0)/a.length)||1;return op==='high'?num(v)>mean+2*sd:num(v)<mean-2*sd;}
        return true;});
    }
    if(p.xSort&&p.xSort.fid){
      const f=F.findField(p,p.xSort.fid);
      if(f)idx.sort((a,b)=>{const va=colVals[f.id][a],vb=colVals[f.id][b],na=num(va),nb=num(vb);
        const c=(!isNaN(na)&&!isNaN(nb)&&colVals[f.id].every(x=>!isNaN(Number(x))))?(na-nb):String(va).localeCompare(String(vb),'zh-CN');
        return p.xSort.dir==='desc'?-c:c;});
    }
    const allOpts=fields.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
    const head=`<div class="ws-actions" style="margin-bottom:12px;flex-wrap:wrap">
      <button class="btn sm" onclick="App.bindSource()">📋 数据源</button>
      <button class="btn sm" onclick="App.xAddField()">＋ 新增列</button>
      <button class="btn sm" onclick="App.addRow()">＋ 新增行</button>
      <button class="btn sm ${p.xFilter?'primary':''}" onclick="App.xFilter()">⛏ 筛选${p.xFilter?'•':''}</button>
      <button class="btn sm ${p.xSort?'primary':''}" onclick="App.xSort()">↕ 排序${p.xSort?'•':''}</button>
      <button class="btn sm primary" onclick="App.runCalc()">▶ 运行计算</button>
      <button class="btn sm" onclick="App.toggleMode()">🧩 搭节点</button>
    </div>`;
    if(!src&&!fields.length&&!calcCols.length)return `<div class="card">${head}<div class="empty"><div class="icon">📄</div><h3>还没有数据</h3><p>绑定数据池的一张表，或手动新增列开始录入。</p></div></div>`;
    let html=`<div class="card"><h3>📄 ${esc(p.name)} <span style="font-size:11px;color:var(--txt3);font-weight:400">${src?'数据源：'+esc(src.name):'手动录入'}</span></h3>
      <div class="desc" style="margin-bottom:4px">点单元格编辑 · 列头点击可改字段类型/公式/关联/条件格式 · 拖拽列头可移动</div>
      ${head}`;
    if(rowCount){
      html+=`<div class="tbl-wrap"><table class="tbl x-grid"><thead><tr>
        ${fields.map(f=>headCell(f,f._kind)).join('')}
        ${calcCols.map(c=>`<th><span class="calc-tag">${esc(c.name)}</span><span class="ftype">计算</span></th>`).join('')}
        <th style="width:40px"></th>
      </tr></thead><tbody>`;
      idx.forEach(i=>{
        html+=`<tr>`+fields.map(f=>F.cellHTML(p,f,i,colVals[f.id])).join('');
        calcCols.forEach(c=>{const v=c.result,arr=Array.isArray(v)?v:[];const cell=arr[i]!==undefined?arr[i]:(!Array.isArray(v)&&i===0?v:'');html+=`<td class="calc-cell">${cell!==''?(Math.round(num(cell)*100)/100):''}</td>`;});
        html+=`<td><span class="mini-ic del" onclick="App.delRow(${i})" title="删除此行">✕</span></td></tr>`;
      });
      html+=`</tbody></table></div>`;
    }else html+=`<div class="empty" style="padding:24px"><p>还没有行，点"＋ 新增行"开始。</p></div>`;
    html+=`<div class="hint" style="margin-top:10px">共 ${idx.length} 行 · ${fields.length} 列${p.xFilter?' · 已筛选':''}${p.xSort?' · 已排序':''}</div></div>`;
    return html;
  }
  window.renderDataTable=enhancedDataTable;

  /* ---------- 字段编辑器：全类型 + 公式/关联/条件格式 ---------- */
  function fieldEditorHTML(p,f,kind){
    const cur=f||{name:'',type:'text'};
    const typeOpts=Object.entries(F.TYPES).map(([k,v])=>`<span class="type-opt ${k===cur.type?'sel':''}" data-t="${k}" onclick="App.xPickType(this)"><b>${v.ic}</b>${v.nm}</span>`).join('');
    return `<div class="field"><label>字段名</label><input id="xfName" value="${esc(cur.name)}"></div>
      <div class="field"><label>类型</label><div class="type-grid" id="xfTypes">${typeOpts}</div></div>
      <div id="xfExtra"></div>`;
  }
  function extraHTML(f){
    const t=f&&f.type||'text';let h='';
    if(t==='select'||t==='multi'){
      const opts=(f.options||[]);
      h=`<div class="field"><label>选项（用逗号分隔）</label><input id="xfOpts" value="${esc(opts.join(','))}" placeholder="如：北京,上海,广州"></div>`;
    }
    else if(['number','integer','decimal','percent','fraction','currency'].includes(t)){
      h=`<div class="field"><label>小数位</label><select id="xfDec"><option value="">自动</option>${[0,1,2,3,4].map(n=>`<option value="${n}" ${f&&f.decimals===n?'selected':''}>${n} 位</option>`).join('')}</select></div>`;
      if(t==='percent')h+=`<div class="field"><label><input type="checkbox" id="xfMul" ${f&&f.percentMul===0?'':'checked'} style="width:auto;margin-right:6px">显示时 ×100（0.9 → 90%）</label></div>`;
    }
    else if(t==='formula'){
      h=`<div class="field"><label>公式（用 {字段名} 引用本页列）</label><input id="xfExpr" value="${esc(f&&f.expr||'')}" placeholder="如：{价格}*{数量} 或 ROUND({金额}*0.9,2)"></div>
         <div class="hint">可用函数：ROUND FLOOR CEIL ABS MAX MIN SUM AVG IF LEN CONCAT INT SQRT POW</div>`;
    }
    else if(t==='autoNumber'){
      h=`<div class="field"><label>编号位数</label><select id="xfPad">${[1,2,3,4,5].map(n=>`<option value="${n}" ${f&&f.pad===n?'selected':''}>${n} 位</option>`).join('')}</select></div>`;
    }
    else if(t==='link'){
      const tables=DB.pool.filter(x=>x.id!==(pageSource(curPage())||{}).id);
      h=`<div class="field"><label>关联到数据池的表</label><select id="xfLinkTable" onchange="App.xRefreshLinkFields()">${tables.map(x=>`<option value="${x.id}" ${f&&(f.linkCfg||{}).tableId===x.id?'selected':''}>${esc(x.name)}</option>`).join('')}</select></div>
         <div class="field"><label>本页用哪个字段匹配</label><select id="xfLinkLocal"></select></div>
         <div class="field"><label>目标表用哪个字段匹配</label><select id="xfLinkTarget"></select></div>`;
    }
    else if(t==='lookup'||t==='rollup'){
      const links=F.localFields(curPage()).filter(x=>x.type==='link');
      h=`<div class="field"><label>基于哪个关联字段</label><select id="xfRefLink">${links.map(x=>`<option value="${x.id}" ${f&&(f.refCfg||{}).linkField===x.id?'selected':''}>${esc(x.name)}</option>`).join('')}</select></div>
         <div class="field"><label>${t==='lookup'?'引用':'汇总'}目标表哪个字段</label><input id="xfRefTarget" value="${esc(f&&(f.refCfg||{}).targetField||'')}" placeholder="目标表的字段名"></div>`;
      if(t==='rollup')h+=`<div class="field"><label>汇总方式</label><select id="xfAgg">${[['sum','求和'],['count','计数'],['avg','平均'],['max','最大'],['min','最小']].map(([v,n])=>`<option value="${v}" ${f&&(f.refCfg||{}).agg===v?'selected':''}>${n}</option>`).join('')}</select></div>`;
      if(!links.length)h='<div class="hint" style="color:var(--warn)">请先在本页建一个「关联」字段。</div>';
    }
    // 条件格式（所有类型都可加）
    h+=`<div class="field" style="margin-top:14px;border-top:1px solid var(--line);padding-top:12px"><label>条件标记（异常识别）</label><div id="xfCond">${(f&&f.cond||[]).map((r,i)=>condRowHTML(r,i)).join('')}</div><button class="btn sm" onclick="App.xAddCond()">＋ 加规则</button></div>`;
    return h;
  }
  function condRowHTML(r,i){
    const ops=[['gt','大于'],['lt','小于'],['eq','等于'],['between','区间'],['contains','包含'],['high','偏高(>均值+2σ)'],['low','偏低(<均值-2σ)']];
    return `<div class="cond-row" data-i="${i}">
      <select class="c-op">${ops.map(([v,n])=>`<option value="${v}" ${r&&r.op===v?'selected':''}>${n}</option>`).join('')}</select>
      <input class="c-val" value="${esc(r&&r.val||'')}" placeholder="值" style="width:70px">
      <input class="c-val2" value="${esc(r&&r.val2||'')}" placeholder="到" style="width:60px;display:${r&&r.op==='between'?'':'none'}">
      <select class="c-color">${[['err','红'],['warn','黄'],['ok','绿'],['info','蓝'],['purple','紫']].map(([v,n])=>`<option value="${v}" ${r&&r.color===v?'selected':''}>${n}</option>`).join('')}</select>
      <input class="c-mark" value="${esc(r&&r.mark||'')}" placeholder="标记" style="width:50px">
      <span onclick="this.parentNode.remove()" style="cursor:pointer;color:var(--err)">✕</span></div>`;
  }
  function readCond(){
    return Array.from(document.querySelectorAll('#xfCond .cond-row')).map(row=>({
      op:row.querySelector('.c-op').value,val:row.querySelector('.c-val').value,
      val2:row.querySelector('.c-val2').value,color:row.querySelector('.c-color').value,
      mark:row.querySelector('.c-mark').value
    })).filter(r=>r.val!==''||r.op==='high'||r.op==='low');
  }

  /* ---------- 挂 App 方法 ---------- */
  const A=App;
  A.xPickType=function(el){
    document.querySelectorAll('#xfTypes .type-opt').forEach(x=>x.classList.remove('sel'));
    el.classList.add('sel');
    const t=el.dataset.t;
    document.getElementById('xfExtra').innerHTML=extraHTML({type:t});
    if(t==='link')A.xRefreshLinkFields();
  };
  A.xRefreshLinkFields=function(){
    const tid=document.getElementById('xfLinkTable')?.value;const tgt=byId(DB.pool,tid);
    const p=curPage(),fields=F.localFields(p);
    const ls=document.getElementById('xfLinkLocal'),ts=document.getElementById('xfLinkTarget');
    if(ls)ls.innerHTML=fields.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
    if(ts)ts.innerHTML=(tgt?tgt.fields:[]).map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
  };
  A.xAddCond=function(){document.getElementById('xfCond').insertAdjacentHTML('beforeend',condRowHTML({op:'gt',color:'err',mark:'⚠'}));};
  A.xFieldMenu=function(fid,kind){
    const f=F.findField(curPage(),fid);if(!f)return toast('字段不存在','err');
    openModal('字段设置 · '+f.name,
      `<div class="desc">设置类型、公式、关联、条件标记。改动只影响本Sheet，不动数据池原始数据。</div>
       <div style="display:flex;flex-direction:column;gap:8px;margin-top:12px">
        <button class="btn" onclick="App.xEditField('${fid}','${kind}')">✎ 名称 / 类型 / 公式 / 关联 / 标记</button>
        <button class="btn" onclick="App.xHideCol('${fid}','${kind}')">🙈 隐藏此列</button>
        <button class="btn danger" onclick="App.xDelCol('${fid}','${kind}')">🗑 删除此列</button>
       </div>`,`<button class="btn" onclick="App.closeModal()">关闭</button>`);
  };
  A.xEditField=function(fid,kind){
    const p=curPage(),f=F.findField(p,fid);if(!f)return;
    A._xfId=fid;A._xfKind=kind;
    openModal((kind==='extra'&&!byId(p.extraFields||[],fid)?'编辑字段':'编辑字段')+' · '+f.name,
      fieldEditorHTML(p,f,kind),
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.xSaveField()">保存</button>`);
    document.getElementById('xfExtra').innerHTML=extraHTML(f);
    if(f.type==='link'){
      const cfg=f.linkCfg||{},tb=document.getElementById('xfLinkTable');if(tb)tb.value=cfg.tableId||'';
      A.xRefreshLinkFields();
      setTimeout(()=>{const l=document.getElementById('xfLinkLocal'),t=document.getElementById('xfLinkTarget');if(l)l.value=cfg.localField||'';if(t)t.value=cfg.targetField||'';},0);
    }
  };
  A.xSaveField=function(){
    const p=curPage(),fid=A._xfId;if(!fid)return;
    const name=document.getElementById('xfName').value.trim();
    if(!name)return toast('请输入字段名','err');
    const sel=document.querySelector('#xfTypes .type-opt.sel');const type=sel?sel.dataset.t:'text';
    const obj={name,type};
    if(type==='select'||type==='multi')obj.options=(document.getElementById('xfOpts')?.value||'').split(/[,，]/).map(s=>s.trim()).filter(Boolean);
    if(['number','integer','decimal','percent','fraction','currency'].includes(type)){
      const d=document.getElementById('xfDec')?.value;if(d!=='')obj.decimals=Number(d);
      if(type==='percent')obj.percentMul=document.getElementById('xfMul')?.checked?1:0;
    }
    if(type==='formula')obj.expr=document.getElementById('xfExpr')?.value||'';
    if(type==='autoNumber')obj.pad=Number(document.getElementById('xfPad')?.value||3);
    if(type==='link')obj.linkCfg={tableId:document.getElementById('xfLinkTable')?.value,localField:document.getElementById('xfLinkLocal')?.value,targetField:document.getElementById('xfLinkTarget')?.value};
    if(type==='lookup'||type==='rollup')obj.refCfg={linkField:document.getElementById('xfRefLink')?.value,targetField:document.getElementById('xfRefTarget')?.value,agg:document.getElementById('xfAgg')?.value};
    obj.cond=readCond();
    F.writeField(p,fid,obj);
    try{window.runAllCalcs&&window.runAllCalcs();}catch(e){}
    persist();closeModal();renderAll();toast('字段已保存');
  };
  A.xAddField=function(){
    const p=curPage();A._xfId=null;
    openModal('新增列',
      `<div class="field"><label>列名</label><input id="xfName" placeholder="如：备注 / 数量"></div>
       <div class="field"><label>类型</label><div class="type-grid" id="xfTypes">${Object.entries(F.TYPES).map(([k,v])=>`<span class="type-opt ${k==='text'?'sel':''}" data-t="${k}" onclick="App.xPickType(this)"><b>${v.ic}</b>${v.nm}</span>`).join('')}</div></div>
       <div id="xfExtra"></div>
       <div class="hint">新增列可直接填值，也能在"搭节点"里参与计算。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.xSaveNewField()">添加</button>`);
    document.getElementById('xfExtra').innerHTML=extraHTML({type:'text'});
  };
  A.xSaveNewField=function(){
    const p=curPage(),name=document.getElementById('xfName').value.trim();
    if(!name)return toast('请输入列名','err');
    const sel=document.querySelector('#xfTypes .type-opt.sel'),type=sel?sel.dataset.t:'text';
    snapshot();p.extraFields=p.extraFields||[];p.extraCells=p.extraCells||{};
    const f=Object.assign({id:uid('f'),name,type},(function(){const o={};return o;})());
    // 读取配置
    if(type==='select'||type==='multi')f.options=(document.getElementById('xfOpts')?.value||'').split(/[,，]/).map(s=>s.trim()).filter(Boolean);
    if(type==='formula')f.expr=document.getElementById('xfExpr')?.value||'';
    if(type==='link')f.linkCfg={tableId:document.getElementById('xfLinkTable')?.value,localField:document.getElementById('xfLinkLocal')?.value,targetField:document.getElementById('xfLinkTarget')?.value};
    if(type==='lookup'||type==='rollup')f.refCfg={linkField:document.getElementById('xfRefLink')?.value,targetField:document.getElementById('xfRefTarget')?.value,agg:document.getElementById('xfAgg')?.value};
    if(['number','integer','decimal','percent','fraction','currency'].includes(type)){const d=document.getElementById('xfDec')?.value;if(d!=='')f.decimals=Number(d);}
    f.cond=readCond();
    p.extraFields.push(f);p.extraCells[f.id]={};if(!pageRowCount(p))p.extraRows=1;
    persist();closeModal();renderAll();toast('列已添加');
  };

  /* ---------- 单元格编辑（按类型） ---------- */
  A.xEditCell=function(fid,row){
    const p=curPage(),f=F.findField(p,fid);if(!f)return;
    if(['formula','link','lookup','rollup','autoNumber'].includes(f.type))return toast('这是自动计算列，不能手动改','err');
    const v=F.cellVal(p,f,row);
    if(f.type==='select'||f.type==='multi'){
      const opts=f.options||[],cur=String(v||'').split(/[,，、]/);
      openModal('选择 · '+f.name,
        `<div class="opt-pick">${opts.map(o=>`<label class="op ${cur.includes(o)?'on':''}" onclick="this.classList.toggle('on')"><input type="checkbox" ${cur.includes(o)?'checked':''} value="${esc(o)}">${esc(o)}</label>`).join('')}</div>`,
        `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.xSavePick('${fid}',${row},'${f.type}')">保存</button>`);
      return;
    }
    if(f.type==='checkbox')return A.xToggleChk(fid,row);
    if(f.type==='date'){
      openModal('日期 · '+f.name,`<div class="field"><label>日期</label><input type="date" id="xDate" value="${esc(v)}"></div>`,
        `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.xSaveCell('${fid}',${row})">保存</button>`);return;
    }
    openModal('编辑 · '+f.name,
      `<div class="field"><label>第 ${row+1} 行的值</label><input id="cellVal" value="${esc(v)}" ${isNum(f.type)?'type="number"':''}></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.xSaveCell('${fid}',${row})">保存</button>`);
  };
  A.xSaveCell=function(fid,row){
    const p=curPage();const el=document.getElementById('cellVal')||document.getElementById('xDate');const v=el?el.value:'';
    snapshot();p.extraCells=p.extraCells||{};p.extraCells[fid]=p.extraCells[fid]||{};p.extraCells[fid][row]=v;
    try{window.runAllCalcs&&window.runAllCalcs();}catch(e){}
    persist();closeModal();renderAll();toast('已保存');
  };
  A.xSavePick=function(fid,row,type){
    const p=curPage();const picks=Array.from(document.querySelectorAll('.opt-pick .op.on input')).map(x=>x.value);
    const v=type==='multi'?picks:(picks[0]||'');
    snapshot();p.extraCells=p.extraCells||{};p.extraCells[fid]=p.extraCells[fid]||{};p.extraCells[fid][row]=v;
    persist();closeModal();renderAll();toast('已保存');
  };
  A.xToggleChk=function(fid,row){
    const p=curPage(),v=F.cellVal(p,fid,row);
    snapshot();p.extraCells=p.extraCells||{};p.extraCells[fid]=p.extraCells[fid]||{};p.extraCells[fid][row]=v?'':true;
    persist();renderAll();
  };
  A.xRate=function(fid,row,n){
    const p=curPage();snapshot();p.extraCells=p.extraCells||{};p.extraCells[fid]=p.extraCells[fid]||{};p.extraCells[fid][row]=n;
    persist();renderAll();
  };

  /* ---------- 筛选 / 排序 ---------- */
  A.xFilter=function(){
    const p=curPage(),fields=F.localFields(p),opts=fields.map(f=>`<option value="${f.id}" ${p.xFilter&&p.xFilter.fid===f.id?'selected':''}>${esc(f.name)}</option>`).join('');
    openModal('筛选记录',
      `<div class="field"><label>字段</label><select id="xffF"><option value="">不筛选</option>${opts}</select></div>
       <div class="field"><label>条件</label><select id="xffOp">${[['contains','包含'],['eq','等于'],['neq','不等于'],['gt','大于'],['lt','小于'],['high','偏高异常'],['low','偏低异常'],['empty','为空']].map(([v,n])=>`<option value="${v}" ${p.xFilter&&p.xFilter.op===v?'selected':''}>${n}</option>`).join('')}</select></div>
       <div class="field"><label>值</label><input id="xffV" value="${esc(p.xFilter?v:'')}" placeholder="关键词或数值"></div>`,
      `<button class="btn" onclick="App.xClearFilter()">清除</button><button class="btn primary" onclick="App.xSaveFilter()">应用</button>`);
  };
  A.xSaveFilter=function(){const p=curPage(),fid=document.getElementById('xffF').value;p.xFilter=fid?{fid,op:document.getElementById('xffOp').value,val:document.getElementById('xffV').value}:null;persist();closeModal();renderAll();toast('已筛选');};
  A.xClearFilter=function(){const p=curPage();p.xFilter=null;persist();closeModal();renderAll();};
  A.xSort=function(){
    const p=curPage(),fields=F.localFields(p),opts=fields.map(f=>`<option value="${f.id}" ${p.xSort&&p.xSort.fid===f.id?'selected':''}>${esc(f.name)}</option>`).join('');
    openModal('排序',
      `<div class="field"><label>按字段</label><select id="xsF"><option value="">不排序</option>${opts}</select></div>
       <div class="field"><label>方向</label><select id="xsD"><option value="asc" ${p.xSort&&p.xSort.dir==='desc'?'':'selected'}>升序 ↑</option><option value="desc" ${p.xSort&&p.xSort.dir==='desc'?'selected':''}>降序 ↓</option></select></div>`,
      `<button class="btn" onclick="App.xClearSort()">清除</button><button class="btn primary" onclick="App.xSaveSort()">应用</button>`);
  };
  A.xSaveSort=function(){const p=curPage(),fid=document.getElementById('xsF').value;p.xSort=fid?{fid,dir:document.getElementById('xsD').value}:null;persist();closeModal();renderAll();toast('已排序');};
  A.xClearSort=function(){const p=curPage();p.xSort=null;persist();closeModal();renderAll();};

  /* ---------- 字段拖拽移动 ---------- */
  let _drag=null;
  A.xDragStart=function(e,fid,kind){_drag={fid,kind};e.dataTransfer.effectAllowed='move';};
  A.xDragOver=function(e){e.preventDefault();e.dataTransfer.dropEffect='move';};
  A.xDrop=function(e,tfid,tkind){
    e.preventDefault();if(!_drag||_drag.fid===tfid)return;
    const p=curPage();
    // 用 xOrder 记录显示顺序（fid 列表）
    const fields=F.localFields(p).map(f=>f.id);
    const order=(p.xOrder||fields).slice();
    const from=order.indexOf(_drag.fid),to=order.indexOf(tfid);
    if(from<0||to<0){p.xOrder=fields;persist();renderAll();return;}
    order.splice(from,1);order.splice(to,0,_drag.fid);p.xOrder=order;
    _drag=null;persist();renderAll();toast('已移动字段');
  };

  /* ---------- 隐藏 / 删除 ---------- */
  A.xHideCol=function(fid,kind){
    const p=curPage();snapshot();
    if(kind==='extra'){const f=byId(p.extraFields||[],fid);if(f)f.hidden=true;}
    else{p.hiddenFields=p.hiddenFields||[];if(!p.hiddenFields.includes(fid))p.hiddenFields.push(fid);p.hiddenCount=p.hiddenFields.length;}
    closeModal();persist();renderAll();toast('已隐藏');
  };
  A.xDelCol=function(fid,kind){
    const p=curPage();snapshot();
    if(kind==='extra'){p.extraFields=(p.extraFields||[]).filter(f=>f.id!==fid);if(p.extraCells)delete p.extraCells[fid];}
    else{p.hiddenFields=p.hiddenFields||[];if(!p.hiddenFields.includes(fid))p.hiddenFields.push(fid);p.hiddenCount=p.hiddenFields.length;toast('源表字段已隐藏（原始数据不删）');}
    if(p.xFilter&&p.xFilter.fid===fid)p.xFilter=null;if(p.xSort&&p.xSort.fid===fid)p.xSort=null;
    closeModal();persist();renderAll();
  };

  /* ---------- 让 localFields 支持 xOrder 排序 ---------- */
  const _origLocal=F.localFields;
  F.localFields=function(p){
    const arr=_origLocal(p);
    if(p.xOrder&&p.xOrder.length){
      arr.sort((a,b)=>{const ia=p.xOrder.indexOf(a.id),ib=p.xOrder.indexOf(b.id);return (ia<0?999:ia)-(ib<0?999:ib);});
    }
    return arr;
  };

  /* ---------- 注入样式 ---------- */
  const css=document.createElement('style');css.textContent=`
    .type-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:6px;max-height:230px;overflow:auto}
    .type-opt{display:flex;flex-direction:column;align-items:center;gap:2px;padding:8px 4px;border:1px solid var(--line);border-radius:7px;cursor:pointer;font-size:10px;color:var(--txt2);background:var(--panel2)}
    .type-opt b{font-size:14px;color:var(--txt)}.type-opt:hover{border-color:var(--line2)}
    .type-opt.sel{border-color:var(--accent);background:var(--accent-soft);color:var(--txt)}
    .cond-row{display:flex;gap:5px;align-items:center;margin-bottom:6px}
    .cond-row select,.cond-row input{padding:5px;border:1px solid var(--line);border-radius:6px;background:var(--panel2);color:var(--txt);font-size:11px}
    .cond-row select{max-width:130px}
    .opt-pick{display:flex;flex-wrap:wrap;gap:8px}
    .opt-pick .op{padding:7px 12px;border:1px solid var(--line);border-radius:7px;cursor:pointer}
    .opt-pick .op.on{border-color:var(--accent);background:var(--accent-soft)}
    .opt-pick .op input{display:none}
    .x-grid th{cursor:grab}.x-grid th:active{cursor:grabbing}
    .xh{cursor:pointer}
    .xcell .chip{display:inline-block;padding:1px 8px;border-radius:10px;font-size:10px;margin-right:3px}
    .xcell .person{display:inline-flex;align-items:center;gap:5px}
    .xcell .person i{width:18px;height:18px;border-radius:50%;display:inline-flex;align-items:center;justify-content:center;font-size:10px;color:#fff;font-style:normal}
    .xcell .chk{display:inline-flex;width:18px;height:18px;border:1px solid var(--line2);border-radius:4px;align-items:center;justify-content:center;cursor:pointer;color:var(--ok)}
    .xcell .chk.on{background:var(--accent-soft)}
    .xcell .stars{color:var(--warn);cursor:pointer;letter-spacing:1px}.xcell .stars .off{color:var(--line2)}
    .xcell .prog{position:relative;display:inline-flex;align-items:center;width:90px;height:14px;background:var(--panel2);border-radius:7px;overflow:hidden}
    .xcell .prog i{position:absolute;left:0;top:0;height:100%;background:var(--accent)}
    .xcell .prog b{position:relative;width:100%;text-align:center;font-size:9px;font-weight:500}
    .xcell.computed{color:var(--accent)}.xcell.numeric{text-align:right;font-variant-numeric:tabular-nums}
  `;document.head.appendChild(css);

  renderAll();
}catch(e){console.error("[Stage] 挂载失败:",e);} })();



/* ==================================================================
   Stage 6：数据池文件夹（分组归类）
   - 数据池自己可建文件夹（支持嵌套），把表归类到一类集中处理
   - 数据源仅负责"挑材料"进池，不再把本地文件夹层级带进来
   ================================================================== */
(()=>{ try{
  // 1) 升级 DB：加 folders 与表 folderId（兼容旧数据）
  DB.folders=DB.folders||[];
  DB.pool.forEach(t=>{if(t.folderId===undefined)t.folderId='';});
  if(DB.ui.poolFolder===undefined)DB.ui.poolFolder=''; // '' = 全部

  const FSVG=`<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" style="width:15px;height:15px;vertical-align:-2px"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>`;
  const byFid=id=>DB.folders.find(f=>f.id===id);
  const pathOf=id=>{const out=[];let cur=byFid(id),guard=0;while(cur&&guard++<20){out.unshift(cur.name);cur=byFid(cur.parentId);}return out;};
  const save=()=>{persist();};
  const A=(a)=>{try{window._DW_EXT.AUDIT('数据池文件夹',a);}catch(e){}};

  // 2) 覆盖 renderPool：文件夹导航 + 表卡片（按当前文件夹筛选）
  const _origPool=window.renderPool;
  window.renderPool=function(){
    document.getElementById('wsHead').innerHTML=`
      <div class="ws-title"><span class="emoji">🗄️</span>数据池</div>
      <div class="ws-actions">
        <button class="btn sm" onclick="App.poolNewFolder()">${FSVG} 新建文件夹</button>
        <button class="btn primary sm" onclick="App.openImport()">＋ 导入表格</button>
      </div>`;
    const el=document.getElementById('wsBody');
    const cur=DB.ui.poolFolder||'';
    // 文件夹导航条（树形，缩进显示层级）
    let fnav=`<div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin-bottom:14px">
      <span class="hint" style="margin-right:2px">归类：</span>
      <button class="btn sm ${cur===''?'primary':'ghost'}" onclick="App.poolGoFolder('')">全部 (${DB.pool.length})</button>`;
    const renderBranch=(parent,depth)=>{
      DB.folders.filter(f=>(f.parentId||'')===parent).forEach(f=>{
        const cnt=DB.pool.filter(t=>t.folderId===f.id).length;
        fnav+=`<button class="btn sm ${cur===f.id?'primary':'ghost'}" style="margin-left:${depth*14}px" onclick="App.poolGoFolder('${f.id}')">${FSVG} ${esc(f.name)} (${cnt})</button>`;
        renderBranch(f.id,depth+1);
      });
    };
    renderBranch('',1);
    fnav+=`</div>`;
    // 当前文件夹工具条（重命名/删除）
    if(cur){
      const f=byFid(cur);
      if(f)fnav+=`<div class="hint" style="margin:-6px 0 14px">当前文件夹：${pathOf(cur).map(esc).join(' / ')} ｜
        <span class="mini-ic" onclick="App.poolRenameFolder()" title="重命名">✎ 重命名</span>
        <span class="mini-ic" onclick="App.poolNewFolder('${cur}')" title="新建子文件夹">＋ 子文件夹</span>
        <span class="mini-ic del" onclick="App.poolDelFolder()" title="删除文件夹">✕ 删除文件夹</span></div>`;
    }
    const shown=cur?DB.pool.filter(t=>t.folderId===cur):DB.pool;
    if(!DB.pool.length){
      el.innerHTML=fnav+`<div class="card"><div class="empty"><div class="icon">🗄️</div><h3>数据池是空的</h3>
        <p>从「数据源」挑材料加入，或导入 CSV / Excel 文件。数据只存一次，多个分析场景共用。</p>
        <button class="btn primary" style="margin-top:16px" onclick="App.openImport()">导入第一个表格</button></div></div>`;
      return;
    }
    let html=fnav;
    if(!shown.length){
      html+=`<div class="card"><div class="empty"><div class="icon">${FSVG}</div><h3>这个文件夹还没有表</h3>
        <p>在「全部」里把表归类进来，或从数据源挑材料后归类。</p>
        <button class="btn sm" style="margin-top:12px" onclick="App.poolGoFolder('')">查看全部表</button></div></div>`;
      el.innerHTML=html;return;
    }
    html+=`<div class="grid-cards">`+shown.map(t=>{
      const fold=t.folderId?byFid(t.folderId):null;
      return `<div class="stat-card" onclick="App.viewTable('${t.id}')">
        <div class="t">${(window.IC&&window.IC.db)?`<span class="tb-ic">${window.IC.db}</span>`:t.emoji}${esc(t.name)}</div>
        <div class="m">${fold?FSVG+' '+esc(fold.name)+' · ':''}${t.fields.length} 个字段 · ${t.records.length} 行</div>
        <div class="big">${t.records.length} <span style="font-size:12px;color:var(--txt3)">行</span></div>
        <div class="row-actions" style="margin-top:8px" onclick="event.stopPropagation()">
          <span class="mini-ic" onclick="App.confirmToClean('${t.id}')" title="不做改动，平移一份到清洗结果作为取数源">✅ 入清洗结果</span>
          <span class="mini-ic" onclick="App.poolMoveTable('${t.id}')" title="归类到文件夹">${FSVG} 归类</span>
          <span class="mini-ic" onclick="App.renameTable('${t.id}')" title="重命名">✎ 改名</span>
        </div>
      </div>`;
    }).join('')+`</div>`;
    html+=(DB.ui.tableId?renderTableView(byId(DB.pool,DB.ui.tableId)):'');
    el.innerHTML=html;
  };

  // 3) App 方法
  App.poolGoFolder=function(id){DB.ui.poolFolder=id||'';DB.ui.tableId='';save();renderAll();};
  App.poolNewFolder=function(parent){
    parent=parent||'';
    const opts=DB.folders.map(f=>`<option value="${f.id}">${pathOf(f.id).map(x=>x).join(' / ')}</option>`).join('');
    openModal('新建文件夹',
      `<div class="field"><label>文件夹名称</label><input id="pfName" placeholder="如：2025销售数据"></div>
       <div class="field"><label>放在哪里</label><select id="pfParent"><option value="">数据池根目录</option>${opts}</select></div>
       <div class="hint">文件夹只是归类，不会改动表里的任何数据。可建子文件夹形成层级。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.poolSaveFolder()">创建</button>`);
    setTimeout(()=>{const sel=document.getElementById('pfParent');if(sel&&parent)sel.value=parent;const n=document.getElementById('pfName');n&&n.focus();},50);
  };
  App.poolSaveFolder=function(){
    const name=(document.getElementById('pfName').value||'').trim();
    if(!name)return toast('请输入文件夹名称','err');
    const parentId=document.getElementById('pfParent').value||'';
    const f={id:uid('fd'),name,parentId};DB.folders.push(f);
    DB.ui.poolFolder=f.id;A('新建文件夹 '+name);save();closeModal();renderAll();toast('已创建文件夹「'+name+'」');
  };
  App.poolRenameFolder=function(){
    const f=byFid(DB.ui.poolFolder);if(!f)return;
    openModal('重命名文件夹',
      `<div class="field"><label>新名称</label><input id="pfRename" value="${esc(f.name)}"></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.poolSaveRename()">保存</button>`);
    setTimeout(()=>{const n=document.getElementById('pfRename');n&&n.select();},50);
  };
  App.poolSaveRename=function(){
    const f=byFid(DB.ui.poolFolder);if(!f)return;
    const name=(document.getElementById('pfRename').value||'').trim();if(!name)return toast('名称不能为空','err');
    f.name=name;A('重命名文件夹 '+name);save();closeModal();renderAll();toast('已重命名');
  };
  App.poolDelFolder=function(){
    const id=DB.ui.poolFolder;const f=byFid(id);if(!f)return;
    const kids=DB.folders.filter(x=>x.parentId===id).length;
    const inFolder=DB.pool.filter(t=>t.folderId===id).length;
    openModal('删除文件夹',
      `<div class="desc">确定删除「${esc(f.name)}」${kids?'及其 '+kids+' 个子文件夹':''}？<br>
       文件夹里的 ${inFolder} 张表<b>不会被删除</b>，会回到「全部」。子文件夹也一并删除。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn danger" onclick="App.poolConfirmDel()">删除</button>`);
  };
  App.poolConfirmDel=function(){
    const id=DB.ui.poolFolder;if(!id)return;
    const kill=[id];let changed=true;
    while(changed){changed=false;DB.folders.forEach(f=>{if(kill.includes(f.parentId)&&!kill.includes(f.id)){kill.push(f.id);changed=true;}});}
    DB.folders=DB.folders.filter(f=>!kill.includes(f.id));
    DB.pool.forEach(t=>{if(kill.includes(t.folderId))t.folderId='';});
    DB.ui.poolFolder='';A('删除文件夹');save();closeModal();renderAll();toast('文件夹已删除，表已移回「全部」');
  };
  App.poolMoveTable=function(tid){
    const t=byId(DB.pool,tid);if(!t)return;
    const opts=DB.folders.map(f=>`<option value="${f.id}" ${t.folderId===f.id?'selected':''}>${pathOf(f.id).join(' / ')}</option>`).join('');
    openModal('归类 · '+t.name,
      `<div class="field"><label>移到文件夹</label><select id="pmFolder"><option value="">（不归类 · 全部）</option>${opts}</select></div>
       <div class="hint">归类只改变表的分组位置，不影响数据本身和任何分析引用。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.poolSaveMove('${tid}')">保存</button>`);
  };
  App.poolSaveMove=function(tid){
    const t=byId(DB.pool,tid);if(!t)return;
    t.folderId=document.getElementById('pmFolder').value||'';
    A('归类表 '+t.name);save();closeModal();renderAll();toast('已归类');
  };
  App.renameTable=function(tid){
    const t=byId(DB.pool,tid);if(!t)return;
    openModal('重命名表',
      `<div class="field"><label>表名</label><input id="ptName" value="${esc(t.name)}"></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.poolSaveTable('${tid}')">保存</button>`);
  };
  App.poolSaveTable=function(tid){
    const t=byId(DB.pool,tid);if(!t)return;
    const name=(document.getElementById('ptName').value||'').trim();if(!name)return toast('表名不能为空','err');
    t.name=name;A('重命名表 '+name);save();closeModal();renderAll();toast('已改名');
  };

  // 初次渲染兜底：若当前已在 pool 视图，重绘
  if(DB.ui.view==='pool'){try{renderAll();}catch(e){}}
  save();
}catch(e){console.error("[Stage] 挂载失败:",e);} })();



/* ==================================================================
   Stage 7：视图重排 + 清洗增强 + 图表扩充 + 数字分析页
   - 侧栏按「全局搜索→数据源→数据池→数据清洗→参数中心→图表视图→分析页→Sheet→辅助项」重排
   - 数据清洗：选中表后展示数据预览 + 清洗操作记录
   - 图表视图：扩充到 8 种图表类型（原生 SVG，离线可用）
   - 分析页：数字指标汇总（合计/均值/最大/最小/中位数/标准差/占比）
   ================================================================== */
(()=>{ try{
  const $=(id)=>document.getElementById(id);
  const A=(a,b)=>{try{window._DW_EXT.AUDIT(a,b);}catch(e){}};
  const DL=(name,content)=>{try{window._DW_EXT._download(name,content);}catch(e){}};

  // 注入样式
  (function(){
    const st=document.createElement('style');
    st.textContent=`
      .chart-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(560px,1fr));gap:16px}
      .chart-card svg{width:100%;height:auto;display:block}
      .chart-legend{display:flex;flex-wrap:wrap;gap:8px 14px;font-size:11px;color:var(--txt3);margin-top:8px}
      .chart-legend span{display:inline-flex;align-items:center;gap:5px}
      .chart-legend i{width:9px;height:9px;border-radius:2px;display:inline-block}
      .chart-foot{display:flex;align-items:center;gap:8px;margin-top:10px;flex-wrap:wrap}
      .ana-cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:12px;margin:14px 0}
      .ana-card{background:rgba(255,255,255,.03);border:1px solid var(--line);border-radius:9px;padding:12px 14px}
      .ana-card .k{font-size:11px;color:var(--txt3)}
      .ana-card .v{font-size:20px;font-weight:600;color:var(--accent);margin-top:5px;word-break:break-all}
      .minibar{height:4px;background:rgba(255,255,255,.08);border-radius:3px;margin-top:4px;overflow:hidden}
      .minibar i{display:block;height:100%;background:var(--accent);border-radius:3px}`;
    document.head.appendChild(st);
  })();

  /* ==================== 1) 数据清洗增强 ==================== */
  if(DB.ui.cleanTableId===undefined)DB.ui.cleanTableId='';
  const _origDoClean=App.doClean;
  const _OPN={dedup:'去重',fill:'填空',trim:'去空格',unify:'格式统一',anomaly:'异常值标记'};
  App.doClean=function(op){
    const t=byId(DB.pool,($('cleanTable')||{}).value||DB.ui.cleanTableId);
    const before=t?JSON.stringify(t.records):null;
    _origDoClean.call(App,op);
    if(t&&before){
      let changed=0;
      try{const a=JSON.parse(before);const n=Math.min(a.length,t.records.length);
        if(a.length!==t.records.length)changed=Math.abs(a.length-t.records.length);
        for(let i=0;i<n;i++)t.fields.forEach(f=>{if(JSON.stringify(a[i].cells[f.id])!==JSON.stringify(t.records[i].cells[f.id]))changed++;});
      }catch(e){}
      t._cleanLog=t._cleanLog||[];
      t._cleanLog.unshift({tm:Date.now(),op,opName:_OPN[op]||op,field:($('cleanField')||{}).value||'',changed});
      if(t._cleanLog.length>50)t._cleanLog.length=50;
      persist();
      try{renderClean2();}catch(e){}
    }
  };
  const _origUndo=App.undoClean;
  App.undoClean=function(){
    const t=byId(DB.pool,($('cleanTable')||{}).value||DB.ui.cleanTableId);
    _origUndo.call(App);
    if(t){t._cleanLog=t._cleanLog||[];t._cleanLog.unshift({tm:Date.now(),op:'undo',opName:'撤销到清洗前',field:'',changed:0});persist();try{renderClean2();}catch(e){}}
  };

  function renderClean2(){
    $('wsHead').innerHTML=`<div class="ws-title"><span class="emoji">🧹</span>数据清洗</div>
      <div class="ws-actions"><button class="btn sm" onclick="App.healthReport()">📋 数据体检</button></div>`;
    const tables=DB.pool;
    let html=`<div class="card">
      <div class="desc">清洗在数据池的表上操作，清洗后所有引用这张表的分析同步更新。选中表后下方会展示数据预览和清洗记录，方便核对。每次清洗自动留恢复点。</div>
      <div class="field"><label>选择要清洗的表</label><select id="cleanTable" onchange="App.renderCleanFields()">
        <option value="">选择表…</option>${tables.map(t=>`<option value="${t.id}" ${DB.ui.cleanTableId===t.id?'selected':''}>${esc(t.name)}（${t.records.length} 行）</option>`).join('')}
      </select></div>
      <div id="cleanFields"></div>
    </div>`;
    $('wsBody').innerHTML=html;
    if(DB.ui.cleanTableId&&byId(DB.pool,DB.ui.cleanTableId))App.renderCleanFields();
    else $('cleanFields').innerHTML='<div class="hint" style="padding:10px 0">先选一张表，就能看到它的字段和清洗操作。</div>';
  }
  const _origRCF=App.renderCleanFields;
  App.renderCleanFields=function(){
    const sel=$('cleanTable');if(sel)DB.ui.cleanTableId=sel.value;
    _origRCF.call(App);
    const box=$('cleanFields');if(!box)return;
    const t=byId(DB.pool,DB.ui.cleanTableId);if(!t)return;
    // 数据预览
    const prev=t.records.slice(0,10);
    let p=`<div class="card" style="margin-top:14px"><h3>👀 数据预览 · ${esc(t.name)} <span style="color:var(--txt3);font-size:11px">（前 ${Math.min(10,t.records.length)} / ${t.records.length} 行）</span></h3>`;
    if(!prev.length)p+=`<div class="hint">这张表还没有数据行。</div>`;
    else{
      p+=`<div class="tbl-wrap" style="margin-top:8px"><table class="tbl"><thead><tr><th>#</th>${t.fields.map(f=>`<th>${esc(f.name)}</th>`).join('')}</tr></thead><tbody>`;
      p+=prev.map((r,i)=>`<tr><td style="color:var(--txt3)">${i+1}</td>${t.fields.map(f=>{const w=(t._warns||{})[f.id+':'+r.id];return `<td class="${w?'':'numeric'}">${w?'⚠ ':''}${esc(r.cells[f.id]??'')}</td>`;}).join('')}</tr>`).join('');
      p+=`</tbody></table></div>`;
    }
    p+=`</div>`;
    // 清洗记录
    const logs=t._cleanLog||[];
    let lg=`<div class="card" style="margin-top:14px"><h3>🧾 清洗记录 <span style="color:var(--txt3);font-size:11px">（近 ${logs.length} 条）</span></h3>`;
    if(!logs.length)lg+=`<div class="hint">还没有清洗记录。执行一次清洗后，这里会记录做了什么、影响多少处。</div>`;
    else lg+=`<div style="margin-top:8px">`+logs.map(l=>`<div style="display:flex;align-items:center;gap:10px;padding:7px 0;border-bottom:1px solid var(--line);font-size:12px">
        <span style="color:var(--txt3);min-width:118px">${window._DW_EXT._fmtTime(l.tm)}</span>
        <span style="min-width:80px;color:${l.op==='undo'?'var(--txt3)':'var(--accent)'}">${esc(l.opName||l.op)}</span>
        <span style="color:var(--txt2)">${esc(l.field||'—')}</span>
        <span style="margin-left:auto;color:${l.changed?'#ffb84d':'var(--txt3)'}">${l.changed?('影响 '+l.changed+' 处'):'—'}</span></div>`).join('')+`</div>`;
    lg+=`</div>`;
    box.insertAdjacentHTML('beforeend',p+lg);
  };

  /* ==================== 2) 图表扩充（8 种类型） ==================== */
  const PALETTE=['#6d8cff','#3ddc97','#ffb84d','#9b6dff','#ff6b9d','#4dd0e1','#ff8a8a','#a3e635'];
  const TYPE_NAME={bar:'柱状图',hbar:'条形图',line:'折线图',area:'面积图',pie:'饼图',donut:'环形图',scatter:'散点图',radar:'雷达图'};
  const NF=(v)=>Number((Math.round(v*10)/10).toFixed(1));

  function chartSVG(c){
    const t=byId(DB.pool,c.tableId);
    if(!t)return '<div class="hint">数据源已删除</div>';
    const f=t.fields.find(x=>x.id===c.fieldId)||t.fields[0];
    if(!f)return '<div class="hint">没有可用字段</div>';
    const N=Math.min(12,t.records.length);
    const labels=t.records.slice(0,N).map((r,i)=>String(r.cells[t.fields[0].id]??('#'+(i+1))));
    const vals=t.records.slice(0,N).map(r=>{const n=Number(r.cells[f.id]);return Number.isFinite(n)?n:0;});
    const W=620,H=260,pad=42,cx=W/2,cy=H/2,R=92;
    const max=Math.max(1e-9,...vals.map(v=>Math.abs(v)));
    const typ=c.type||'bar';
    const gid='g_'+String(c.id||'x').replace(/[^a-zA-Z0-9]/g,'');
    const grad=`<linearGradient id="${gid}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#6d8cff"/><stop offset="1" stop-color="#9b6dff"/></linearGradient>`;
    let body='';
    if(typ==='bar'){
      const bw=(W-pad*2)/Math.max(1,N);
      body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>`+
        vals.map((v,i)=>{const h=Math.abs(v)/max*(H-pad*2);const x=pad+i*bw+bw*0.16;return `<rect x="${NF(x)}" y="${NF(H-pad-h)}" width="${NF(bw*0.68)}" height="${NF(h)}" fill="url(#${gid})" rx="3"><title>${esc(labels[i])}: ${NF(v)}</title></rect><text x="${NF(x+bw*0.34)}" y="${H-pad+15}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(labels[i].slice(0,4))}</text>`;}).join('');
    }else if(typ==='hbar'){
      const bh=(H-pad*2)/Math.max(1,N);
      body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>`+
        vals.map((v,i)=>{const w=Math.abs(v)/max*(W-pad*2-100);const y=pad+i*bh;return `<text x="${pad-6}" y="${NF(y+bh/2+3)}" font-size="10" fill="var(--txt3)" text-anchor="end">${esc(labels[i].slice(0,5))}</text><rect x="${pad}" y="${NF(y+bh*0.15)}" width="${NF(Math.max(1,w))}" height="${NF(bh*0.7)}" fill="${PALETTE[i%PALETTE.length]}" rx="3"><title>${esc(labels[i])}: ${NF(v)}</title></rect><text x="${NF(pad+Math.max(1,w)+5)}" y="${NF(y+bh/2+3)}" font-size="10" fill="var(--txt2)">${NF(v)}</text>`;}).join('');
    }else if(typ==='line'||typ==='area'){
      const step=(W-pad*2)/Math.max(1,N-1||1);
      const pts=vals.map((v,i)=>`${NF(pad+i*step)},${NF(H-pad-v/max*(H-pad*2))}`).join(' ');
      const area=typ==='area'?`<polygon points="${pad},${H-pad} ${pts} ${NF(pad+(N-1)*step)},${H-pad}" fill="url(#${gid})" opacity=".28"/>`:'';
      body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>`+area+
        `<polyline points="${pts}" fill="none" stroke="#6d8cff" stroke-width="2.5" stroke-linejoin="round"/>`+
        vals.map((v,i)=>`<circle cx="${NF(pad+i*step)}" cy="${NF(H-pad-v/max*(H-pad*2))}" r="3.5" fill="#fff" stroke="#6d8cff" stroke-width="2"><title>${esc(labels[i])}: ${NF(v)}</title></circle><text x="${NF(pad+i*step)}" y="${H-pad+15}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(labels[i].slice(0,4))}</text>`).join('');
    }else if(typ==='pie'||typ==='donut'){
      const total=vals.reduce((a,b)=>a+b,0)||1;let ang=-Math.PI/2;const r0=typ==='donut'?46:0;
      body=vals.map((v,i)=>{
        const sweep=(v/total)*Math.PI*2,end=ang+sweep,large=sweep>Math.PI?1:0;
        const x1=cx+R*Math.cos(ang),y1=cy+R*Math.sin(ang),x2=cx+R*Math.cos(end),y2=cy+R*Math.sin(end);
        let d;
        if(r0){const xi1=cx+r0*Math.cos(ang),yi1=cy+r0*Math.sin(ang),xi2=cx+r0*Math.cos(end),yi2=cy+r0*Math.sin(end);d=`M${NF(x1)},${NF(y1)} A${R},${R} 0 ${large},1 ${NF(x2)},${NF(y2)} L${NF(xi2)},${NF(yi2)} A${r0},${r0} 0 ${large},0 ${NF(xi1)},${NF(yi1)} Z`;}
        else d=`M${cx},${cy} L${NF(x1)},${NF(y1)} A${R},${R} 0 ${large},1 ${NF(x2)},${NF(y2)} Z`;
        ang=end;return `<path d="${d}" fill="${PALETTE[i%PALETTE.length]}" opacity=".9"><title>${esc(labels[i])}: ${NF(v)} (${Math.round(v/total*100)}%)</title></path>`;
      }).join('');
      if(typ==='donut')body+=`<text x="${cx}" y="${cy+5}" text-anchor="middle" font-size="16" fill="var(--txt2)" font-weight="600">${N}</text>`;
    }else if(typ==='scatter'){
      const step=(W-pad*2)/Math.max(1,N-1||1);
      body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/><line x1="${pad}" y1="${pad}" x2="${pad}" y2="${H-pad}" stroke="var(--line)"/>`+
        vals.map((v,i)=>{const x=pad+i*step,y=H-pad-v/max*(H-pad*2);return `<circle cx="${NF(x)}" cy="${NF(y)}" r="5" fill="${PALETTE[i%PALETTE.length]}" opacity=".85"><title>${esc(labels[i])}: ${NF(v)}</title></circle><text x="${NF(x)}" y="${H-pad+15}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(labels[i].slice(0,4))}</text>`;}).join('');
    }else if(typ==='radar'){
      const axes=Math.max(3,N);
      const pt=(k,r)=>[NF(cx+r*Math.cos(-Math.PI/2+k*2*Math.PI/axes)),NF(cy+r*Math.sin(-Math.PI/2+k*2*Math.PI/axes))];
      let rings='';[0.25,0.5,0.75,1].forEach(fr=>{rings+=`<polygon points="${Array.from({length:axes},(_,k)=>pt(k,R*fr).join(',')).join(' ')}" fill="none" stroke="var(--line)" stroke-width="1"/>`;});
      for(let k=0;k<axes;k++){const p=pt(k,R);rings+=`<line x1="${cx}" y1="${cy}" x2="${p[0]}" y2="${p[1]}" stroke="var(--line)"/>`;}
      const dataPts=Array.from({length:axes},(_,k)=>pt(k,R*(vals[k]||0)/max).join(',')).join(' ');
      body=rings+`<polygon points="${dataPts}" fill="#6d8cff" fill-opacity=".3" stroke="#6d8cff" stroke-width="2"/>`+
        vals.map((v,k)=>{const p=pt(k,R*v/max);return `<circle cx="${p[0]}" cy="${p[1]}" r="3" fill="#6d8cff"><title>${esc(labels[k]||'')}: ${NF(v)}</title></circle>`;}).join('')+
        Array.from({length:axes},(_,k)=>{const p=pt(k,R+16);return `<text x="${p[0]}" y="${p[1]}" font-size="9" fill="var(--txt3)" text-anchor="middle">${esc((labels[k]||'').slice(0,4))}</text>`;}).join('');
    }
    let legend='';
    if(['pie','donut','radar'].includes(typ))legend=`<div class="chart-legend">${labels.slice(0,8).map((l,i)=>`<span><i style="background:${PALETTE[i%PALETTE.length]}"></i>${esc(l.slice(0,6))}</span>`).join('')}</div>`;
    const tn=TYPE_NAME[typ]||typ;
    return `<svg viewBox="0 0 ${W} ${H}"><defs>${grad}</defs>${body}</svg>${legend}`;
  }

  function renderCharts2(){
    $('wsHead').innerHTML=`<div class="ws-title"><span class="emoji">📈</span>图表视图</div>
      <div class="ws-actions"><button class="btn primary sm" onclick="App.addChart()">＋ 新建图表</button><button class="btn sm" onclick="App.refreshCharts()">🔄 刷新</button></div>`;
    const el=$('wsBody');
    if(!DB.charts.length){el.innerHTML=`<div class="card"><div class="empty"><div class="icon">📈</div><h3>还没有图表</h3>
      <p>新建图表，选一张表和数值列，可生成柱状 / 条形 / 折线 / 面积 / 饼图 / 环形 / 散点 / 雷达图，跟随数据更新。</p>
      <button class="btn primary" style="margin-top:16px" onclick="App.addChart()">新建第一个图表</button></div></div>`;return;}
    el.innerHTML=`<div class="chart-grid">`+DB.charts.map(c=>{
      const t=byId(DB.pool,c.tableId);const f=t&&t.fields.find(x=>x.id===c.fieldId);
      return `<div class="card chart-card"><h4 style="margin-bottom:6px">${esc(c.name)} <span class="tag-chip">${TYPE_NAME[c.type]||c.type} · ${esc(f?f.name:'')}</span></h4>
        ${chartSVG(c)}
        <div class="chart-foot"><button class="btn sm" onclick="App.editChart('${c.id}')">✎ 编辑</button><button class="btn sm ghost" onclick="App.delChart('${c.id}')">删除</button></div></div>`;
    }).join('')+`</div>`;
  }
  App.addChart=function(){
    if(!DB.pool.length)return toast('先在数据池导入一张表','err');
    const opts=Object.entries(TYPE_NAME).map(([v,n])=>`<option value="${v}">${n}</option>`).join('');
    openModal('新建图表',
      `<div class="field"><label>图表名称</label><input id="chName" placeholder="如：各城市销售额"></div>
       <div class="field"><label>数据表</label><select id="chTable" onchange="App.chartFields()">${DB.pool.map(t=>`<option value="${t.id}">${esc(t.name)}</option>`).join('')}</select></div>
       <div class="field"><label>数值列</label><select id="chField"></select></div>
       <div class="field"><label>图表类型</label><select id="chType">${opts}</select></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveChart()">创建</button>`);
    App.chartFields();
  };
  App.editChart=function(id){
    const c=DB.charts.find(x=>x.id===id);if(!c)return;
    const opts=Object.entries(TYPE_NAME).map(([v,n])=>`<option value="${v}" ${c.type===v?'selected':''}>${n}</option>`).join('');
    openModal('编辑图表',
      `<div class="field"><label>图表名称</label><input id="chName" value="${esc(c.name)}"></div>
       <div class="field"><label>数据表</label><select id="chTable" onchange="App.chartFields()">${DB.pool.map(t=>`<option value="${t.id}" ${c.tableId===t.id?'selected':''}>${esc(t.name)}</option>`).join('')}</select></div>
       <div class="field"><label>数值列</label><select id="chField"></select></div>
       <div class="field"><label>图表类型</label><select id="chType">${opts}</select></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveChart('${id}')">保存</button>`);
    App.chartFields();setTimeout(()=>{const s=$('chField');if(s)s.value=c.fieldId;},60);
  };
  const _origSave=App.saveChart;
  App.saveChart=function(id){
    if(id){const c=DB.charts.find(x=>x.id===id);if(!c)return;
      c.name=$('chName').value.trim()||c.name;c.tableId=$('chTable').value;c.fieldId=$('chField').value;c.type=$('chType').value;
      A('编辑图表',c.name);persist();closeModal();renderAll();toast('图表已更新');return;}
    return _origSave.call(App);
  };

  /* ==================== 3) 数字分析页 ==================== */
  if(DB.ui.anaTableId===undefined)DB.ui.anaTableId='';
  if(DB.ui.anaFieldId===undefined)DB.ui.anaFieldId='';
  const fmtN=(v)=>{if(!Number.isFinite(v))return String(v);return Math.abs(v)>=1000?NF(v).toLocaleString():String(NF(v));};

  function anaStats(vals){
    const a=vals.filter(v=>Number.isFinite(v));
    if(!a.length)return null;
    const n=a.length,sum=a.reduce((x,y)=>x+y,0),avg=sum/n;
    const sorted=[...a].sort((x,y)=>x-y);
    const med=n%2?sorted[(n-1)/2]:(sorted[n/2-1]+sorted[n/2])/2;
    const sd=Math.sqrt(a.reduce((s,v)=>s+(v-avg)*(v-avg),0)/n);
    return {n,sum,avg,max:Math.max(...a),min:Math.min(...a),med,sd};
  }
  function renderAnaResult(){
    const box=$('anaResult');if(!box)return;
    /* B20：取数改用 findTable（含清洗结果表）；表找不到时重置残留 id */
    let t=(typeof window.findTable==='function')?window.findTable(DB.ui.anaTableId):byId(DB.pool,DB.ui.anaTableId);
    if(!t){DB.ui.anaTableId='';DB.ui.anaFieldId='';box.innerHTML='<div class="hint">原表已不存在，请重新选择数据表和数值列。</div>';return;}
    let f=t.fields.find(x=>x.id===DB.ui.anaFieldId);
    if(!f){DB.ui.anaFieldId='';box.innerHTML='<div class="hint">原字段已失效，请重新选择数值列。</div>';return;}
    const raw=t.records.map(r=>Number(r.cells[f.id])).filter(v=>v!==''&&Number.isFinite(v));
    const s=anaStats(raw);
    if(!s){box.innerHTML='<div class="hint">该列没有可计算的数值。</div>';return;}
    const cards=[['合计',fmtN(s.sum)],['均值',fmtN(s.avg)],['最大值',fmtN(s.max)],['最小值',fmtN(s.min)],['计数',String(s.n)],['中位数',fmtN(s.med)],['标准差',fmtN(s.sd)],['数值范围',fmtN(s.max-s.min)]];
    let html=`<div class="ana-cards">`+cards.map(([k,v])=>`<div class="ana-card"><div class="k">${k}</div><div class="v">${v}</div></div>`).join('')+`</div>`;
    html+=`<div class="card" style="margin-top:6px"><h3>📋 明细与占比 · ${esc(f.name)}</h3><div class="tbl-wrap" style="margin-top:8px"><table class="tbl"><thead><tr><th>#</th><th>${esc(t.fields[0].name)}</th><th>${esc(f.name)}</th><th>占比</th></tr></thead><tbody>`;
    html+=t.records.map((r,i)=>{const v=Number(r.cells[f.id]);const ok=Number.isFinite(v)&&v!=='';const pct=(ok&&s.sum)?(v/s.sum*100):0;
      return `<tr><td style="color:var(--txt3)">${i+1}</td><td>${esc(r.cells[t.fields[0].id]??'')}</td><td class="numeric">${ok?fmtN(v):'—'}</td><td>${ok?`${pct.toFixed(1)}%<div class="minibar"><i style="width:${Math.max(0,Math.min(100,pct))}%"></i></div>`:'—'}</td></tr>`;}).join('');
    html+=`</tbody></table></div></div>`;
    box.innerHTML=html;
  }
  function renderAnalysis(){
    $('wsHead').innerHTML=`<div class="ws-title"><span class="emoji">📊</span>数字分析</div>
      <div class="ws-actions"><button class="btn sm" onclick="App.exportAnalysis()">⬇ 导出指标</button></div>`;
    const tables=(typeof window.allTables==='function')?window.allTables():(DB.pool||[]);
    // 初次进入自动选第一张表和第一个数值字段
    if(!DB.ui.anaTableId&&tables.length){const t0=tables[0],nf=t0.fields.find(f=>f.type==='number')||t0.fields[0];DB.ui.anaTableId=t0.id;DB.ui.anaFieldId=nf?nf.id:'';}
    let html=`<div class="card">
      <div class="desc">对数据池里的表做数字指标汇总：合计、均值、最大/最小、中位数、标准差与逐行占比。选好表和数值列即自动计算，随数据更新。</div>
      <div class="filter-bar" style="flex-wrap:wrap;gap:10px">
        <span style="font-size:12px;color:var(--txt3)">数据表</span><select id="anaTable" onchange="App.anaTableChange()"><option value="">选择表…</option>${tables.map(t=>`<option value="${t.id}" ${DB.ui.anaTableId===t.id?'selected':''}>${esc(t.name)}</option>`).join('')}</select>
        <span style="font-size:12px;color:var(--txt3)">数值列</span><select id="anaField" onchange="App.anaFieldChange()"></select>
      </div>
      <div id="anaResult"></div>
    </div>`;
    $('wsBody').innerHTML=html;
    const t=(typeof window.findTable==='function')?window.findTable(DB.ui.anaTableId):byId(DB.pool,DB.ui.anaTableId);
    if(t){
      const nums=t.fields.filter(f=>f.type==='number');
      const flds=nums.length?nums:t.fields;
      $('anaField').innerHTML=flds.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
      if(!flds.find(f=>f.id===DB.ui.anaFieldId))DB.ui.anaFieldId=flds[0]?flds[0].id:'';
      $('anaField').value=DB.ui.anaFieldId;
    }else{DB.ui.anaTableId='';DB.ui.anaFieldId='';}
    renderAnaResult();
  }
  App.goAnalysis=function(){DB.ui.view='analysis';persist();renderAll();};
  App.anaTableChange=function(){
    DB.ui.anaTableId=$('anaTable').value;DB.ui.anaFieldId='';
    const t=(typeof window.findTable==='function')?window.findTable(DB.ui.anaTableId):byId(DB.pool,DB.ui.anaTableId);
    const flds=t?(t.fields.filter(f=>f.type==='number').length?t.fields.filter(f=>f.type==='number'):t.fields):[];
    $('anaField').innerHTML=flds.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
    if(flds[0])DB.ui.anaFieldId=flds[0].id;
    persist();renderAnaResult();
  };
  App.anaFieldChange=function(){DB.ui.anaFieldId=$('anaField').value;persist();renderAnaResult();};
  App.exportAnalysis=function(){
    const t=(typeof window.findTable==='function')?window.findTable(DB.ui.anaTableId):byId(DB.pool,DB.ui.anaTableId),f=t&&t.fields.find(x=>x.id===DB.ui.anaFieldId);
    if(!t||!f)return toast('先选表和数值列','err');
    const vals=t.records.map(r=>Number(r.cells[f.id])).filter(v=>Number.isFinite(v));
    const s=anaStats(vals);if(!s)return toast('没有可导出的数值','err');
    const csv='指标,值\n合计,'+s.sum+'\n均值,'+s.avg+'\n最大值,'+s.max+'\n最小值,'+s.min+'\n计数,'+s.n+'\n中位数,'+s.med+'\n标准差,'+s.sd+'\n';
    DL('分析_'+t.name+'_'+f.name+'.csv','\ufeff'+csv);toast('已导出指标 CSV');
  };

  /* ==================== 4) 视图路由拦截 ==================== */
  const _prevWS2=window.renderWS;
  window.renderWS=function(){
    const v=DB.ui.view;
    if(v==='cleanResult')return App.renderCleanResultOwn();
    if(v==='analysis')return renderAnalysis();
    if(v==='clean')return renderClean2();
    if(v==='charts')return renderCharts2();
    return _prevWS2&&_prevWS2();
  };

  /* 统一取数源：数据池原始表 + 清洗结果表（画布/图表/下拉都用这个），兜底挂载 */
  if(!DB.cleanResult)DB.cleanResult={tables:[],folders:[]};
  window.allTables=function(){
    const cr=(DB.cleanResult&&DB.cleanResult.tables)||[];
    const pool=(DB.pool||[]);
    const names=new Set(cr.map(t=>t.name));
    return cr.concat(pool.filter(t=>!names.has(t.name)));
  };
  window.findTable=function(id){return byId(DB.pool,id)||byId((DB.cleanResult&&DB.cleanResult.tables)||[],id);};


  persist();
  if(DB.ui.view==='clean'||DB.ui.view==='charts'||DB.ui.view==='analysis'){try{renderAll();}catch(e){}}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();




/* ==================================================================
   Stage 8：多维表式图表配置
   - 选数据表 → 选 X 轴(分类) → 加多个 Y 指标(带聚合) → 筛选 → 分组 → 图表类型
   - 多指标多条线/多组柱；分组字段拆多系列；筛选后再聚合
   - 兼容旧 {fieldId} 图表，自动迁移为单指标
   ================================================================== */
(()=>{ try{
  const $=(id)=>document.getElementById(id);
  const A=(a,b)=>{try{window._DW_EXT.AUDIT(a,b);}catch(e){}};
  const PALETTE=['#6d8cff','#3ddc97','#ffb84d','#9b6dff','#ff6b9d','#4dd0e1','#ff8a8a','#a3e635'];
  const TN={bar:'柱状图',hbar:'条形图',line:'折线图',area:'面积图',pie:'饼图',donut:'环形图',scatter:'散点图',radar:'雷达图'};
  const AGG={sum:'求和',avg:'平均值',count:'计数',max:'最大值',min:'最小值'};
  const AGGFN={sum:a=>a.reduce((x,y)=>x+y,0),avg:a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:0,count:a=>a.length,max:a=>a.length?Math.max(...a):0,min:a=>a.length?Math.min(...a):0};
  const NF=(v)=>Number((Math.round(v*10)/10).toFixed(1));

  // 迁移旧图表：fieldId → measures
  DB.charts.forEach(c=>{
    if(!c.measures){
      if(c.fieldId)c.measures=[{fieldId:c.fieldId,agg:'sum'}];
      else c.measures=[];
      c.xField=c.xField||(function(){const t=DB.pool.find(x=>x.id===c.tableId);return t&&t.fields[0]?t.fields[0].id:'';})();
      c.filters=c.filters||[];c.groupBy=c.groupBy||'';
    }
  });

  /* ---------- 数据聚合：按 X 轴(+分组) 产出 {labels, series:[{name,vals}]} ---------- */
  function seriesData(c){
    const t=(typeof window.findTable==='function')?window.findTable(c.tableId):byId(DB.pool,c.tableId);
    if(!t||!t.fields.length)return {t:null,labels:[],series:[],bad:['数据源表已删除或没有字段']};
    const xf=c.xField&&t.fields.find(f=>f.id===c.xField)?c.xField:null;
    const gf=c.groupBy&&t.fields.find(f=>f.id===c.groupBy)?c.groupBy:null;
    // 兼容旧格式：无 measures 时用 fieldId 兜底
    let measures=(c.measures||[]).filter(m=>t.fields.find(f=>f.id===m.fieldId));
    if(!measures.length&&c.fieldId&&t.fields.find(f=>f.id===c.fieldId))measures=[{fieldId:c.fieldId,agg:'sum'}];
    // B8：失效字段显式提示，不再静默回退首列
    const bad=[];
    if(!xf)bad.push('X 轴字段已失效');
    if(!measures.length)bad.push('Y 指标字段已失效');
    if(bad.length)return {t,labels:[],series:[],xf,gf,bad};
    // 筛选
    let recs=t.records.filter(r=>(c.filters||[]).every(fl=>{
      if(!fl.fieldId||fl.op==='all')return true;
      const v=r.cells[fl.fieldId],s=String(v==null?'':v),n=Number(v);
      if(fl.op==='eq')return s===String(fl.val);
      if(fl.op==='neq')return s!==String(fl.val);
      if(fl.op==='contains')return s.includes(String(fl.val));
      if(fl.op==='gt')return Number.isFinite(n)&&n>num(fl.val);
      if(fl.op==='lt')return Number.isFinite(n)&&n<num(fl.val);
      if(fl.op==='empty')return s.trim()==='';
      if(fl.op==='notempty')return s.trim()!=='';
      return true;
    }));
    const uniq=a=>[...new Set(a)];
    let labels,gkeys;
    if(gf){
      const xvals=uniq(recs.map(r=>String(r.cells[xf]??'(空)'))).slice(0,12);
      const gvals=uniq(recs.map(r=>String(r.cells[gf]??'(空)'))).slice(0,8);
      labels=xvals;gkeys=gvals;
    }else{
      labels=uniq(recs.map(r=>String(r.cells[xf]??'(空)'))).slice(0,12);gkeys=[''];
    }
    const series=[];
    measures.forEach(m=>{
      if(gf){
        gkeys.forEach(g=>{
          const vals=labels.map(x=>{
            const cellset=recs.filter(r=>String(r.cells[xf]??'(空)')===x&&String(r.cells[gf]??'(空)')===g);
            if(m.agg==='count')return cellset.length;
            const nums=cellset.map(r=>Number(r.cells[m.fieldId])).filter(Number.isFinite);
            return AGGFN[m.agg]?AGGFN[m.agg](nums):0;
          });
          series.push({name:(t.fields.find(f=>f.id===m.fieldId)||{}).name+' · '+g,vals});
        });
      }else{
        const vals=labels.map(x=>{
          const cellset=recs.filter(r=>String(r.cells[xf]??'(空)')===x);
          if(m.agg==='count')return cellset.length;
          const nums=cellset.map(r=>Number(r.cells[m.fieldId])).filter(Number.isFinite);
          return AGGFN[m.agg]?AGGFN[m.agg](nums):0;
        });
        series.push({name:(t.fields.find(f=>f.id===m.fieldId)||{}).name+(m.agg&&m.agg!=='sum'?'（'+AGG[m.agg]+'）':''),vals});
      }
    });
    return {t,labels,series,xf,gf};
  }

  /* ---------- 多系列 SVG 渲染 ---------- */
  function chartSVG(c){
    const d=seriesData(c);
    if(!d.t)return '<div class="hint">数据源已删除或没有字段</div>';
    if(d.bad&&d.bad.length)return '<div class="hint">⚠ '+esc(d.bad.join('；'))+'，请重新编辑图表。</div>';
    const {labels,series}=d;
    if(!labels.length||!series.length)return '<div class="hint">没有可展示的数据，试试调整筛选或指标。</div>';
    const W=620,H=260,pad=44,cx=W/2,cy=H/2,R=92;
    const all=series.flatMap(s=>s.vals);
    const max=Math.max(1e-9,...all.map(Math.abs));
    const typ=c.type||'bar';
    const gid='g_'+String(c.id||'x').replace(/[^a-zA-Z0-9]/g,'');
    const grad=`<linearGradient id="${gid}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#6d8cff"/><stop offset="1" stop-color="#9b6dff"/></linearGradient>`;
    const color=(i)=>PALETTE[i%PALETTE.length];
    const N=labels.length,S=series.length;
    let body='';

    if(typ==='bar'||typ==='hbar'){
      if(typ==='bar'){
        const gw=(W-pad*2)/Math.max(1,N),bw=gw*0.72/Math.max(1,S);
        body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>`;
        labels.forEach((lb,i)=>{
          series.forEach((s,j)=>{const v=s.vals[i]||0,h=Math.abs(v)/max*(H-pad*2);const x=pad+i*gw+gw*0.14+j*bw;
            body+=`<rect x="${NF(x)}" y="${NF(H-pad-h)}" width="${NF(bw*0.88)}" height="${NF(h)}" fill="${color(j)}" rx="2" opacity=".9"><title>${esc(s.name)} · ${esc(lb)}: ${NF(v)}</title></rect>`;});
          body+=`<text x="${NF(pad+i*gw+gw*0.5)}" y="${H-pad+15}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(lb.slice(0,4))}</text>`;
        });
      }else{
        const gh=(H-pad*2)/Math.max(1,N),bh=gh*0.72/Math.max(1,S);
        body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>`;
        labels.forEach((lb,i)=>{
          body+=`<text x="${pad-6}" y="${NF(pad+i*gh+gh*0.5+3)}" font-size="10" fill="var(--txt3)" text-anchor="end">${esc(lb.slice(0,5))}</text>`;
          series.forEach((s,j)=>{const v=s.vals[i]||0,w=Math.abs(v)/max*(W-pad*2-110),y=pad+i*gh+gh*0.14+j*bh;
            body+=`<rect x="${pad}" y="${NF(y)}" width="${NF(Math.max(1,w))}" height="${NF(bh*0.86)}" fill="${color(j)}" rx="2" opacity=".9"><title>${esc(s.name)} · ${esc(lb)}: ${NF(v)}</title></rect>`;});
        });
      }
    }else if(typ==='line'||typ==='area'||typ==='scatter'){
      const step=(W-pad*2)/Math.max(1,N-1||1);
      body=`<line x1="${pad}" y1="${H-pad}" x2="${W-pad}" y2="${H-pad}" stroke="var(--line)"/>`;
      series.forEach((s,j)=>{
        const pts=s.vals.map((v,i)=>`${NF(pad+i*step)},${NF(H-pad-v/max*(H-pad*2))}`).join(' ');
        if(typ==='area')body+=`<polygon points="${pad},${H-pad} ${pts} ${NF(pad+(N-1)*step)},${H-pad}" fill="${color(j)}" opacity=".16"/>`;
        if(typ==='line'||typ==='area')body+=`<polyline points="${pts}" fill="none" stroke="${color(j)}" stroke-width="2.4" stroke-linejoin="round"/>`;
        s.vals.forEach((v,i)=>{const x=pad+i*step,y=H-pad-v/max*(H-pad*2);
          body+=`<circle cx="${NF(x)}" cy="${NF(y)}" r="${typ==='scatter'?5:3.2}" fill="${typ==='scatter'?color(j):'#fff'}" stroke="${color(j)}" stroke-width="2"><title>${esc(s.name)} · ${esc(labels[i])}: ${NF(v)}</title></circle>`;});
      });
      labels.forEach((lb,i)=>{body+=`<text x="${NF(pad+i*step)}" y="${H-pad+15}" font-size="10" fill="var(--txt3)" text-anchor="middle">${esc(lb.slice(0,4))}</text>`;});
    }else if(typ==='pie'||typ==='donut'){
      const s=series[0];const vals=s.vals,total=vals.reduce((a,b)=>a+b,0)||1;let ang=-Math.PI/2;const r0=typ==='donut'?46:0;
      body=vals.map((v,i)=>{
        const sweep=(v/total)*Math.PI*2,end=ang+sweep,large=sweep>Math.PI?1:0;
        const x1=cx+R*Math.cos(ang),y1=cy+R*Math.sin(ang),x2=cx+R*Math.cos(end),y2=cy+R*Math.sin(end);
        let d;
        if(r0){const xi1=cx+r0*Math.cos(ang),yi1=cy+r0*Math.sin(ang),xi2=cx+r0*Math.cos(end),yi2=cy+r0*Math.sin(end);d=`M${NF(x1)},${NF(y1)} A${R},${R} 0 ${large},1 ${NF(x2)},${NF(y2)} L${NF(xi2)},${NF(yi2)} A${r0},${r0} 0 ${large},0 ${NF(xi1)},${NF(yi1)} Z`;}
        else d=`M${cx},${cy} L${NF(x1)},${NF(y1)} A${R},${R} 0 ${large},1 ${NF(x2)},${NF(y2)} Z`;
        ang=end;return `<path d="${d}" fill="${color(i)}" opacity=".9"><title>${esc(labels[i])}: ${NF(v)} (${Math.round(v/total*100)}%)</title></path>`;
      }).join('');
      if(typ==='donut')body+=`<text x="${cx}" y="${cy+5}" text-anchor="middle" font-size="15" fill="var(--txt2)" font-weight="600">${N} 项</text>`;
    }else if(typ==='radar'){
      const axes=Math.max(3,N);
      const pt=(k,r)=>[NF(cx+r*Math.cos(-Math.PI/2+k*2*Math.PI/axes)),NF(cy+r*Math.sin(-Math.PI/2+k*2*Math.PI/axes))];
      [0.25,0.5,0.75,1].forEach(fr=>{body+=`<polygon points="${Array.from({length:axes},(_,k)=>pt(k,R*fr).join(',')).join(' ')}" fill="none" stroke="var(--line)" stroke-width="1"/>`;});
      for(let k=0;k<axes;k++){const p=pt(k,R);body+=`<line x1="${cx}" y1="${cy}" x2="${p[0]}" y2="${p[1]}" stroke="var(--line)"/>`;}
      series.forEach((s,j)=>{
        const dp=Array.from({length:axes},(_,k)=>pt(k,R*(s.vals[k]||0)/max).join(',')).join(' ');
        body+=`<polygon points="${dp}" fill="${color(j)}" fill-opacity=".16" stroke="${color(j)}" stroke-width="2"><title>${esc(s.name)}</title></polygon>`;
        s.vals.forEach((v,k)=>{const p=pt(k,R*v/max);body+=`<circle cx="${p[0]}" cy="${p[1]}" r="2.6" fill="${color(j)}"><title>${esc(s.name)} · ${esc(labels[k]||'')}: ${NF(v)}</title></circle>`;});
      });
      labels.forEach((lb,k)=>{const p=pt(k,R+16);body+=`<text x="${p[0]}" y="${p[1]}" font-size="9" fill="var(--txt3)" text-anchor="middle">${esc(lb.slice(0,4))}</text>`;});
    }

    // 图例：饼/环显示分类；其余显示指标系列
    let legend='';
    if(typ==='pie'||typ==='donut')legend=`<div class="chart-legend">${labels.slice(0,8).map((l,i)=>`<span><i style="background:${color(i)}"></i>${esc(l.slice(0,6))}</span>`).join('')}</div>`;
    else if(S>1||d.gf)legend=`<div class="chart-legend">${series.slice(0,8).map((s,i)=>`<span><i style="background:${color(i)}"></i>${esc(s.name)}</span>`).join('')}</div>`;
    return `<svg viewBox="0 0 ${W} ${H}"><defs>${grad}</defs>${body}</svg>${legend}`;
  }

  /* ---------- 图表卡片（显示配置摘要） ---------- */
  function cfgSummary(c){
    const t=(typeof window.findTable==='function')?window.findTable(c.tableId):byId(DB.pool,c.tableId);
    const xf=t&&t.fields.find(f=>f.id===c.xField);
    const ms=(c.measures||[]).map(m=>{const f=t&&t.fields.find(x=>x.id===m.fieldId);return f?f.name+(m.agg&&m.agg!=='sum'?'·'+AGG[m.agg]:''):'';}).filter(Boolean);
    const fl=(c.filters||[]).filter(f=>f.fieldId&&f.op!=='all').length;
    let s=TN[c.type]||c.type;
    if(!t)s+='（数据源已删除）';
    else{
      if(xf)s+=' · X:'+esc(xf.name);
      else if(c.xField||c.groupBy)s+='（字段失效）';
      if(ms.length)s+=' · Y:'+esc(ms.join('+'));
      else if((c.measures||[]).length)s+='（指标失效）';
    }
    if(fl)s+=' · 筛选'+fl;
    if(c.groupBy&&t)s+=' · 分组';
    return s;
  }
  function renderCharts3(){
    $('wsHead').innerHTML=`<div class="ws-title"><span class="emoji">📈</span>图表视图</div>
      <div class="ws-actions"><button class="btn primary sm" onclick="App.chartWizard()">＋ 新建图表</button><button class="btn sm" onclick="App.refreshCharts()">🔄 刷新</button></div>`;
    const el=$('wsBody');
    if(!DB.charts.length){el.innerHTML=`<div class="card"><div class="empty"><div class="icon">📈</div><h3>还没有图表</h3>
      <p>像多维表一样配置：选数据表 → 选 X 轴分类 → 加 Y 指标（可多个）→ 设筛选 → 选图表类型。支持柱状/条形/折线/面积/饼图/环形/散点/雷达。</p>
      <button class="btn primary" style="margin-top:16px" onclick="App.chartWizard()">新建第一个图表</button></div></div>`;return;}
    el.innerHTML=`<div class="chart-grid">`+DB.charts.map(c=>{
      return `<div class="card chart-card"><h4 style="margin-bottom:6px">${esc(c.name)} <span class="tag-chip">${cfgSummary(c)}</span></h4>
        ${chartSVG(c)}
        <div class="chart-foot"><button class="btn sm" onclick="App.chartWizard('${c.id}')">✎ 编辑</button><button class="btn sm ghost" onclick="App.delChart('${c.id}')">删除</button></div></div>`;
    }).join('')+`</div>`;
  }

  /* ---------- 配置向导（弹窗内动态增删指标/筛选） ---------- */
  let _wiz=null; // 当前编辑的临时配置
  const fieldOpts=(t,sel)=>(t?t.fields:[]).map(f=>`<option value="${f.id}" ${sel===f.id?'selected':''}>${esc(f.name)}</option>`).join('');
  function measureRow(m){
    return `<div class="cfg-row" data-kind="m"><select class="m-field">${fieldOpts(_wizT(),m&&m.fieldId)}</select>
      <select class="m-agg">${Object.entries(AGG).map(([v,n])=>`<option value="${v}" ${(m&&m.agg||'sum')===v?'selected':''}>${n}</option>`).join('')}</select>
      <span class="mini-ic del" onclick="this.parentNode.remove()">✕</span></div>`;
  }
  function filterRow(fl){
    const ops=[['all','全部'],['eq','等于'],['neq','不等于'],['contains','包含'],['gt','大于'],['lt','小于'],['empty','为空'],['notempty','不为空']];
    return `<div class="cfg-row" data-kind="f"><select class="f-field" onchange="App.wizFilterField(this)"><option value="">字段…</option>${fieldOpts(_wizT(),fl&&fl.fieldId)}</select>
      <select class="f-op">${ops.map(([v,n])=>`<option value="${v}" ${(fl&&fl.op||'eq')===v?'selected':''}>${n}</option>`).join('')}</select>
      <input class="f-val" placeholder="值" value="${esc(fl&&fl.val||'')}">
      <span class="mini-ic del" onclick="this.parentNode.remove()">✕</span></div>`;
  }
  function _wizT(){return (typeof window.findTable==='function')?window.findTable(_wiz&&_wiz.tableId):byId(DB.pool,_wiz&&_wiz.tableId);}

  App.chartWizard=function(id){
    const all=(typeof window.allTables==='function')?window.allTables():(DB.pool||[]);
    if(!all.length)return toast('数据池暂无表（含清洗结果表）','err');
    const old=id?DB.charts.find(x=>x.id===id):null;
    const t0=old?((typeof window.findTable==='function')?window.findTable(old.tableId):byId(DB.pool,old.tableId)):all[0];
    if(!t0)return toast('找不到数据表','err');
    _wiz={id:old?old.id:null,name:old?old.name:'',type:old?old.type:'bar',tableId:t0.id,
      xField:old?old.xField:(t0.fields[0]?t0.fields[0].id:''),
      measures:old?JSON.parse(JSON.stringify(old.measures||[])):[{fieldId:(t0.fields.find(f=>f.type==='number')||t0.fields[0]||{}).id,agg:'sum'}],
      filters:old?JSON.parse(JSON.stringify(old.filters||[])):[],groupBy:old?old.groupBy:''};
    const t=t0;
    const typeOpts=Object.entries(TN).map(([v,n])=>`<option value="${v}" ${_wiz.type===v?'selected':''}>${n}</option>`).join('');
    const numFirst=(t.fields.find(f=>f.type==='number')||t.fields[0]||{}).id;
    const body=`
      <div class="field"><label>图表名称</label><input id="wzName" value="${esc(_wiz.name)}" placeholder="如：各城市销售额"></div>
      <div class="field"><label>① 数据表</label><select id="wzTable" onchange="App.wizTableChange()">${all.map(x=>`<option value="${x.id}" ${x.id===_wiz.tableId?'selected':''}>${esc(x.name)}（${x.records.length} 行）</option>`).join('')}</select></div>
      <div class="field"><label>② X 轴（横坐标 / 分类字段）</label><select id="wzX">${fieldOpts(t,_wiz.xField)}</select>
        <div class="hint" style="margin-top:4px">按这个字段的值分组，比如「城市」「月份」「产品」。相同值会合并统计。</div></div>
      <div class="field"><label>③ Y 轴指标（纵坐标，可加多个 → 多条线 / 多组柱）</label>
        <div id="wzMeasures">${_wiz.measures.map(measureRow).join('')}</div>
        <button class="btn sm" style="margin-top:6px" onclick="App.wizAddMeasure()">＋ 加指标</button></div>
      <div class="field"><label>④ 筛选条件（可选，先筛选再统计）</label>
        <div id="wzFilters">${_wiz.filters.map(filterRow).join('')}</div>
        <button class="btn sm" style="margin-top:6px" onclick="App.wizAddFilter()">＋ 加筛选</button></div>
      <div class="field"><label>⑤ 分组字段（可选，把一个指标按此字段拆成多条线）</label>
        <select id="wzGroup"><option value="">不分组</option>${fieldOpts(t,_wiz.groupBy)}</select></div>
      <div class="field"><label>⑥ 图表类型</label><select id="wzType">${typeOpts}</select></div>
      <div class="hint">提示：饼图 / 环形图只取第一个指标；其余类型支持多指标同时显示。</div>`;
    openModal(old?'编辑图表 · 多维表配置':'新建图表 · 多维表配置',body,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.wizSave()">${old?'保存':'创建'}</button>`);
    setTimeout(()=>{const n=$('wzName');if(n&&old)n.focus();},60);
  };
  App.wizTableChange=function(){
    const tid=$('wzTable').value,_t=(typeof window.findTable==='function')?window.findTable(tid):byId(DB.pool,tid);
    if(!_t)return toast('找不到该数据表','err');
    $('wzX').innerHTML=fieldOpts(_t,'');
    $('wzGroup').innerHTML=`<option value="">不分组</option>`+fieldOpts(_t,'');
    // 重建指标/筛选行的字段选项
    document.querySelectorAll('#wzMeasures .m-field').forEach(s=>s.innerHTML=fieldOpts(_t,''));
    document.querySelectorAll('#wzFilters .f-field').forEach(s=>s.innerHTML=`<option value="">字段…</option>`+fieldOpts(_t,''));
  };
  App.wizAddMeasure=function(){
    const _t=_wizT();const box=$('wzMeasures');
    const row=document.createElement('div');row.innerHTML=measureRow({fieldId:(_t.fields.find(f=>f.type==='number')||_t.fields[0]||{}).id,agg:'sum'});
    box.appendChild(row.firstChild);
  };
  App.wizAddFilter=function(){
    const box=$('wzFilters');const row=document.createElement('div');row.innerHTML=filterRow(null);
    box.appendChild(row.firstChild);
  };
  App.wizFilterField=function(sel){
    const row=sel.parentNode;const inp=row.querySelector('.f-val');
    const f=byId(((_wizT()||{}).fields||[]),sel.value);
    if(inp)inp.placeholder=f&&f.type==='number'?'数值':(f?'值（包含/等于）':'值');
  };
  App.wizSave=function(){
    const name=($('wzName').value||'').trim()||'未命名图表';
    const tableId=$('wzTable').value,xField=$('wzX').value,type=$('wzType').value,groupBy=$('wzGroup').value||'';
    const measures=Array.from(document.querySelectorAll('#wzMeasures .cfg-row')).map(r=>({fieldId:r.querySelector('.m-field').value,agg:r.querySelector('.m-agg').value})).filter(m=>m.fieldId);
    const filters=Array.from(document.querySelectorAll('#wzFilters .cfg-row')).map(r=>({fieldId:r.querySelector('.f-field').value,op:r.querySelector('.f-op').value,val:r.querySelector('.f-val').value})).filter(f=>f.fieldId);
    if(!measures.length)return toast('至少加一个 Y 指标','err');
    snapshot();
    if(_wiz.id){const c=DB.charts.find(x=>x.id===_wiz.id);Object.assign(c,{name,tableId,xField,type,groupBy,measures,filters});A('编辑图表',name);}
    else{DB.charts.push({id:uid('ch'),name,tableId,xField,type,groupBy,measures,filters});A('新建图表',name);}
    persist();closeModal();renderAll();toast(_wiz.id?'图表已更新':'图表已创建');
  };

  /* ---------- 保留旧接口兼容 ---------- */
  App.addChart=function(){App.chartWizard();};
  App.editChart=function(id){App.chartWizard(id);};
  App.saveChart=function(){/* 新版走 wizSave */};
  App.chartFields=function(){/* 新版向导内处理 */};

  /* ---------- 路由拦截 charts ---------- */
  const _prevWS3=window.renderWS;
  window.renderWS=function(){
    if(DB.ui.view==='charts')return renderCharts3();
    return _prevWS3&&_prevWS3();
  };

  // 注入样式
  (function(){
    const st=document.createElement('style');
    st.textContent=`.cfg-row{display:flex;gap:8px;align-items:center;margin-bottom:8px;padding:8px 10px;border-radius:8px;background:var(--card2);border:1px solid var(--line)}
      .cfg-row select,.cfg-row input{flex:1;min-width:0;padding:7px 9px;font-size:12px}
      .cfg-row .mini-ic del,.cfg-row .mini-ic.del{flex:0 0 auto;color:var(--err)}
      .cfg-row .mini-ic{flex:0 0 auto}`;
    document.head.appendChild(st);
  })();

  persist();
  if(DB.ui.view==='charts'){try{renderAll();}catch(e){}}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   Stage 9：花哨能力三件套
   1) 命令面板 Ctrl+K   2) 演示大屏   3) 异常解释气泡
   以追加方式挂载，不改动前面任何已验证逻辑
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);

/* ---------- 注入样式 ---------- */
const st=document.createElement('style');
st.textContent=`
/* 命令面板 */
.cmd-mask{position:fixed;inset:0;background:rgba(4,7,15,.7);backdrop-filter:blur(8px);z-index:300;display:none;align-items:flex-start;justify-content:center;padding-top:11vh}
.cmd-mask.show{display:flex}
.cmd-box{width:min(640px,92vw);background:linear-gradient(145deg,rgba(27,35,56,.98),rgba(15,21,38,.98));border:1px solid var(--line2);border-radius:14px;box-shadow:0 24px 80px rgba(0,0,0,.6),0 0 40px rgba(109,140,255,.12);overflow:hidden;animation:cmdIn .18s var(--ease)}
@keyframes cmdIn{from{opacity:0;transform:translateY(-12px) scale(.98)}to{opacity:1;transform:none}}
.cmd-input{width:100%;padding:16px 18px;border:0;border-bottom:1px solid var(--line);background:rgba(255,255,255,.03);color:var(--txt);font-size:16px;outline:0;font-family:inherit}
.cmd-input::placeholder{color:var(--txt3)}
.cmd-list{max-height:440px;overflow:auto;padding:8px}
.cmd-item{display:flex;align-items:center;gap:12px;padding:10px 12px;border-radius:9px;cursor:pointer;border:1px solid transparent;transition:.12s}
.cmd-item.active{background:var(--accent-soft);border-color:var(--line2)}
.cmd-item .ci{width:26px;height:26px;border-radius:7px;background:rgba(124,156,255,.14);display:grid;place-items:center;font-size:14px;flex:0 0 auto}
.cmd-item .ct{flex:1;min-width:0}
.cmd-item .ct b{display:block;font-size:13px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.cmd-item .ct small{display:block;font-size:10px;color:var(--txt3);margin-top:2px}
.cmd-item .kk{font-size:10px;color:var(--txt3);border:1px solid var(--line);padding:2px 6px;border-radius:5px;flex:0 0 auto}
.cmd-item em{font-style:normal;color:var(--accent);font-weight:700}
.cmd-empty{padding:28px;text-align:center;color:var(--txt3);font-size:12px}
.cmd-foot{padding:8px 14px;border-top:1px solid var(--line);font-size:10px;color:var(--txt3);display:flex;gap:14px}
/* 演示大屏 */
.present-mask{position:fixed;inset:0;z-index:400;background:radial-gradient(1200px 700px at 50% -10%,rgba(109,140,255,.18),transparent 60%),radial-gradient(900px 600px at 100% 100%,rgba(155,109,255,.14),transparent 55%),#05070f;display:none;flex-direction:column;overflow:hidden}
.present-mask.show{display:flex}
.present-mask:before{content:'';position:absolute;inset:0;background-image:linear-gradient(rgba(124,156,255,.05) 1px,transparent 1px),linear-gradient(90deg,rgba(124,156,255,.05) 1px,transparent 1px);background-size:44px 44px;-webkit-mask-image:radial-gradient(ellipse at center,#000 30%,transparent 75%);mask-image:radial-gradient(ellipse at center,#000 30%,transparent 75%);pointer-events:none}
.pres-top{position:relative;display:flex;align-items:center;gap:16px;padding:22px 36px;border-bottom:1px solid rgba(124,156,255,.12)}
.pres-top .pt{font-size:24px;font-weight:800;letter-spacing:1px;background:linear-gradient(90deg,#fff,#9fb0d9);-webkit-background-clip:text;background-clip:text;color:transparent}
.pres-top .pl{margin-left:auto;font-size:15px;color:var(--txt2);font-variant-numeric:tabular-nums}
.pres-kpi{position:relative;display:flex;gap:18px;padding:20px 36px 4px}
.kpi{flex:1;background:linear-gradient(145deg,rgba(27,35,56,.5),rgba(21,27,46,.35));border:1px solid var(--line);border-radius:12px;padding:14px 20px;backdrop-filter:blur(6px)}
.kpi b{display:block;font-size:30px;font-weight:800;color:var(--accent);font-variant-numeric:tabular-nums;text-shadow:0 0 20px rgba(109,140,255,.4)}
.kpi span{font-size:11px;color:var(--txt3);letter-spacing:1px}
.pres-stage{position:relative;flex:1;min-height:0;display:flex;align-items:center;justify-content:center;padding:10px 36px}
.pres-card{width:min(1000px,96%);height:100%;max-height:64vh;background:linear-gradient(145deg,rgba(27,35,56,.6),rgba(21,27,46,.4));border:1px solid var(--line2);border-radius:16px;box-shadow:0 20px 70px rgba(0,0,0,.5),0 0 50px rgba(109,140,255,.1);display:flex;flex-direction:column;padding:18px 26px;animation:presIn .5s var(--ease)}
@keyframes presIn{from{opacity:0;transform:scale(.96)}to{opacity:1;transform:none}}
.pres-card h3{font-size:20px;font-weight:700;margin-bottom:6px;color:#fff}
.pres-card .pwrap{flex:1;min-height:0}
.pres-card .pwrap svg{width:100%!important;height:100%!important;max-height:52vh}
.pres-bot{position:relative;display:flex;align-items:center;justify-content:center;gap:18px;padding:16px 36px 26px}
.pres-bot .arrow{cursor:pointer;width:40px;height:40px;border-radius:50%;border:1px solid var(--line2);background:rgba(124,156,255,.1);display:grid;place-items:center;font-size:18px;color:var(--txt);transition:.18s}
.pres-bot .arrow:hover{background:rgba(124,156,255,.25);transform:scale(1.08)}
.pres-dots{display:flex;gap:8px;align-items:center}
.pres-dots i{width:9px;height:9px;border-radius:50%;background:rgba(255,255,255,.2);cursor:pointer;transition:.2s;display:block}
.pres-dots i.on{background:var(--accent);box-shadow:0 0 12px var(--accent);width:24px;border-radius:5px}
.pres-hint{font-size:11px;color:var(--txt3);margin-left:8px}
.pres-close{position:relative;margin-left:auto;cursor:pointer;font-size:13px;color:var(--txt2);padding:8px 14px;border:1px solid var(--line);border-radius:8px}
.pres-close:hover{background:rgba(255,107,138,.15);color:var(--err)}
.pres-bar{position:absolute;bottom:0;left:0;height:3px;background:linear-gradient(90deg,var(--accent),var(--accent2));width:0;box-shadow:0 0 10px var(--accent)}
/* 异常解释气泡 */
.anom-tip{position:fixed;z-index:500;max-width:320px;background:linear-gradient(145deg,rgba(30,38,60,.98),rgba(18,24,42,.98));border:1px solid rgba(255,184,77,.35);border-left:3px solid var(--warn);border-radius:10px;padding:12px 14px;box-shadow:0 14px 40px rgba(0,0,0,.55);pointer-events:none;opacity:0;transform:translateY(6px);transition:opacity .15s,transform .15s;font-size:12px;line-height:1.6;color:var(--txt)}
.anom-tip.show{opacity:1;transform:none}
.anom-tip .at-t{font-weight:700;color:var(--warn);margin-bottom:4px}
.anom-tip .at-v{color:var(--txt2)}
.xcell[data-anom]{cursor:help}
`;
document.head.appendChild(st);

function hi(text,q){
  if(!q)return esc(text);
  const s=String(text),i=s.toLowerCase().indexOf(q.toLowerCase());
  if(i<0)return esc(s);
  return esc(s.slice(0,i))+'<em>'+esc(s.slice(i,i+q.length))+'</em>'+esc(s.slice(i+q.length));
}

/* ================= 1. 命令面板 ================= */
let CMD=[],cmdIdx=0,cmdOpen=false;
function collectCommands(){
  const L=[];
  const push=(ic,title,sub,run,kw)=>L.push({ic,title,sub,run,kw:(kw||'')+' '+title+' '+sub});
  push('🔍','全局搜索','跨表格查找内容',()=>App.goSearch(),'search sou');
  push('📁','数据源','连接/同步电脑文件夹',()=>App.goSync(),'sync folder');
  push('🗄️','数据池','管理所有数据表',()=>App.goPool(),'pool table');
  push('🧹','数据清洗','去重 填空 异常标记',()=>App.goClean(),'clean');
  push('⚙️','参数中心','行业参数与系数',()=>App.goParams(),'param');
  push('📈','图表视图','配置与查看图表',()=>App.goCharts(),'chart');
  push('📊','数字分析','合计 均值 方差等指标',()=>App.goAnalysis(),'analysis stat');
  push('🛡️','备份中心','导出与恢复备份',()=>App.goBackup(),'backup');
  push('📜','操作日志','查看历史操作',()=>App.goLogs(),'log');
  push('🧩','插件管理','插件与开关',()=>App.goPlugins(),'plugin');
  (DB.scenarios||[]).forEach(s=>{
    push(s.emoji||'📊','场景 · '+s.name,'切换到这个分析场景',()=>App.switchScenario(s.id),'scene');
    (s.pages||[]).forEach(p=>push('📄','Sheet · '+p.name,'场景：'+s.name,()=>{App.switchScenario(s.id);App.switchPage(p.id);},'page'));
  });
  (DB.pool||[]).forEach(t=>push('🗂️','表 · '+t.name,'共 '+((t.records||[]).length)+' 行',()=>{App.goPool();App.viewTable(t.id);},'table'));
  (DB.charts||[]).forEach(c=>push('📉','图表 · '+c.name,'打开图表视图',()=>App.goCharts(),'chart'));
  push('🖥️','演示大屏模式','全屏轮播展示所有图表',()=>startPresent(),'present demo screen');
  push('➕','新建分析场景','创建一个新场景',()=>App.newScenario(),'new');
  push('📄','新建Sheet','在当前场景加Sheet',()=>App.newPage(),'new');
  push('⬆','导入数据','导入 CSV / Excel',()=>App.openImport(),'import');
  push('⬇','导出备份','下载整库 JSON',()=>App.exportJSON(),'export');
  push('📄','生成报告','导出当前场景报告',()=>App.exportReport(),'report');
  push('↶','撤销','撤销上一步',()=>App.undo(),'undo');
  push('↷','重做','重做',()=>App.redo(),'redo');
  return L;
}
function ensureCmdDOM(){
  if($('cmdMask'))return;
  const d=document.createElement('div');d.className='cmd-mask';d.id='cmdMask';
  d.innerHTML='<div class="cmd-box"><input class="cmd-input" id="cmdInput" placeholder="搜索功能、场景、表格、图表…" autocomplete="off"><div class="cmd-list" id="cmdList"></div><div class="cmd-foot"><span>↑↓ 选择</span><span>Enter 执行</span><span>Esc 关闭</span></div></div>';
  document.body.appendChild(d);
  d.addEventListener('mousedown',e=>{if(e.target===d)closeCmd();});
  const inp=$('cmdInput');
  inp.addEventListener('input',()=>{cmdIdx=0;renderCmdList(inp.value.trim());});
  inp.addEventListener('keydown',e=>{
    if(e.key==='ArrowDown'){e.preventDefault();cmdIdx=Math.min(cmdIdx+1,CMD.length-1);renderCmdList(inp.value.trim());}
    else if(e.key==='ArrowUp'){e.preventDefault();cmdIdx=Math.max(cmdIdx-1,0);renderCmdList(inp.value.trim());}
    else if(e.key==='Enter'){e.preventDefault();const c=CMD[cmdIdx];if(c){closeCmd();setTimeout(c.run,30);}}
  });
}
function renderCmdList(q){
  const box=$('cmdList');if(!box)return;
  CMD=collectCommands().filter(c=>!q||q.toLowerCase().split(/\s+/).every(w=>c.kw.toLowerCase().includes(w.toLowerCase())));
  if(cmdIdx>=CMD.length)cmdIdx=0;
  if(!CMD.length){box.innerHTML='<div class="cmd-empty">没找到匹配项，换个词试试</div>';return;}
  box.innerHTML=CMD.map((c,i)=>'<div class="cmd-item '+(i===cmdIdx?'active':'')+'" data-i="'+i+'"><span class="ci">'+c.ic+'</span><span class="ct"><b>'+hi(c.title,q)+'</b><small>'+hi(c.sub,q)+'</small></span><span class="kk">↵</span></div>').join('');
  box.querySelectorAll('.cmd-item').forEach(el=>{
    el.addEventListener('mouseenter',()=>{cmdIdx=+el.dataset.i;box.querySelectorAll('.cmd-item').forEach(x=>x.classList.remove('active'));el.classList.add('active');});
    el.addEventListener('click',()=>{const c=CMD[+el.dataset.i];closeCmd();setTimeout(c.run,30);});
  });
  const act=box.querySelector('.cmd-item.active');if(act)act.scrollIntoView({block:'nearest'});
}
function openCmd(){ensureCmdDOM();cmdOpen=true;cmdIdx=0;const d=$('cmdMask');d.classList.add('show');const inp=$('cmdInput');inp.value='';renderCmdList('');setTimeout(()=>inp.focus(),40);}
function closeCmd(){cmdOpen=false;const d=$('cmdMask');if(d)d.classList.remove('show');}
App.openCommandPalette=openCmd;

/* ================= 2. 演示大屏 ================= */
let PRES=null;
function captureSlides(){
  const oldView=DB.ui.view;
  try{DB.ui.view='charts';renderAll();}catch(e){}
  const cards=Array.prototype.slice.call(document.querySelectorAll('#wsBody .chart-card'));
  const slides=cards.map(c=>{const h=c.querySelector('h4'),s=c.querySelector('svg');return {title:h?h.textContent.trim():'图表',svg:s?s.outerHTML:''};}).filter(x=>x.svg);
  try{DB.ui.view=oldView;renderAll();}catch(e){}
  return slides;
}
function ensurePresentDOM(){
  if($('presentMask'))return;
  const d=document.createElement('div');d.className='present-mask';d.id='presentMask';
  d.innerHTML='<div class="pres-top"><span class="pt">◈ 数据工作台 · 演示大屏</span><span class="pl" id="presClock"></span><span class="pres-close" onclick="App.exitPresent()">✕ 退出演示 (Esc)</span></div>'+
    '<div class="pres-kpi"><div class="kpi"><b id="kpiTables">0</b><span>数据表</span></div><div class="kpi"><b id="kpiCharts">0</b><span>图表</span></div><div class="kpi"><b id="kpiScenes">0</b><span>分析场景</span></div><div class="kpi"><b id="kpiRows">0</b><span>数据总行数</span></div></div>'+
    '<div class="pres-stage"><div class="pres-card" id="presCard"></div></div>'+
    '<div class="pres-bot"><span class="arrow" onclick="App.presPrev()">‹</span><div class="pres-dots" id="presDots"></div><span class="arrow" onclick="App.presNext()">›</span><span class="pres-hint">← → 切换 · 空格 暂停 · Esc 退出</span></div><div class="pres-bar" id="presBar"></div>';
  document.body.appendChild(d);
}
function countUp(el,target){if(!el)return;const start=performance.now(),dur=1000;(function step(now){const p=Math.min(1,(now-start)/dur),e=1-Math.pow(1-p,3);el.textContent=Math.round(target*e);if(p<1)requestAnimationFrame(step);})(start);}
function resetBar(){const b=$('presBar');if(!b)return;b.style.transition='none';b.style.width='0%';void b.offsetWidth;b.style.transition='width 6s linear';b.style.width='100%';}
function renderSlide(){
  if(!PRES)return;
  const s=PRES.slides[PRES.idx],card=$('presCard');if(!card||!s)return;
  card.innerHTML='<h3>'+esc(s.title)+'</h3><div class="pwrap">'+s.svg+'</div>';
  const dots=$('presDots');if(dots)dots.innerHTML=PRES.slides.map((_,i)=>'<i class="'+(i===PRES.idx?'on':'')+'" onclick="App.presGo('+i+')"></i>').join('');
  resetBar();
}
function updateClock(){const el=$('presClock');if(el)el.textContent=new Date().toLocaleString('zh-CN',{hour12:false});}
function schedule(){if(PRES){clearInterval(PRES.timer);if(!PRES.paused)PRES.timer=setInterval(()=>App.presNext(),6000);}}
function startPresent(){
  const slides=captureSlides();
  if(!slides.length)return toast('还没有图表，先去「图表视图」建一个','err');
  ensurePresentDOM();
  PRES={slides,idx:0,timer:null,clock:null,paused:false};
  $('presentMask').classList.add('show');
  countUp($('kpiTables'),(DB.pool||[]).length);
  countUp($('kpiCharts'),(DB.charts||[]).length);
  countUp($('kpiScenes'),(DB.scenarios||[]).length);
  countUp($('kpiRows'),(DB.pool||[]).reduce((a,t)=>a+((t.records||[]).length),0));
  updateClock();PRES.clock=setInterval(updateClock,1000);
  renderSlide();schedule();
}
App.presentMode=startPresent;
App.exitPresent=function(){if(!PRES)return;clearInterval(PRES.timer);clearInterval(PRES.clock);PRES=null;const d=$('presentMask');if(d)d.classList.remove('show');};
App.presGo=function(i){if(!PRES)return;PRES.idx=(i+PRES.slides.length)%PRES.slides.length;renderSlide();schedule();};
App.presNext=function(){if(PRES)App.presGo(PRES.idx+1);};
App.presPrev=function(){if(PRES)App.presGo(PRES.idx-1);};
App.presToggle=function(){if(!PRES)return;PRES.paused=!PRES.paused;schedule();toast(PRES.paused?'已暂停轮播':'继续轮播');};

/* ================= 3. 异常解释气泡 ================= */
function fmtVal(v){const n=Number(v);return isNaN(n)?String(v):(Math.round(n*100)/100);}
function explainAnom(f,v,hit,colVals){
  const arr=(colVals||[]).map(Number).filter(n=>!isNaN(n));
  const mean=arr.length?arr.reduce((a,b)=>a+b,0)/arr.length:0;
  const sd=arr.length>1?Math.sqrt(arr.reduce((a,b)=>a+(b-mean)*(b-mean),0)/arr.length):0;
  const name=f.name,val=fmtVal(v),thr=fmtVal(hit.val),thr2=fmtVal(hit.val2);
  const r2=x=>Math.round(x*100)/100;
  let reason='';
  if(hit.op==='high')reason='明显偏高：其它数据一般不超过 '+(r2(mean+2*sd))+'（均值 '+r2(mean)+'）。';
  else if(hit.op==='low')reason='明显偏低：其它数据一般不低于 '+(r2(mean-2*sd))+'（均值 '+r2(mean)+'）。';
  else if(hit.op==='gt')reason='超过了设定上限 '+thr+'。';
  else if(hit.op==='lt')reason='低于设定下限 '+thr+'。';
  else if(hit.op==='between')reason='不在设定区间 '+thr+' ~ '+thr2+' 内。';
  else if(hit.op==='eq')reason='命中了「等于 '+thr+'」规则。';
  else if(hit.op==='neq')reason='命中了「不等于 '+thr+'」规则。';
  else if(hit.op==='contains')reason='包含了「'+hit.val+'」。';
  else reason='命中了异常规则。';
  return '「'+name+'」当前值 '+val+'。'+reason+(hit.mark?(' 标记：'+hit.mark):'');
}
const _origCellHTML=window._FLD.cellHTML;
window._FLD.cellHTML=function(p,f,row,colVals){
  const html=_origCellHTML.apply(this,arguments);
  try{
    const v=window._FLD.cellVal(p,f,row);
    const hit=window._FLD.condHit(f,v,colVals);
    if(!hit)return html;
    return html.replace(/^<td/,'<td data-anom="'+esc(explainAnom(f,v,hit,colVals))+'"');
  }catch(e){return html;}
};
function ensureTip(){let d=$('anomTip');if(!d){d=document.createElement('div');d.className='anom-tip';d.id='anomTip';document.body.appendChild(d);}return d;}
document.addEventListener('mousemove',e=>{
  const tip=ensureTip();
  const td=(e.target&&e.target.closest)?e.target.closest('td[data-anom]'):null;
  if(!td){tip.classList.remove('show');return;}
  tip.innerHTML='<div class="at-t">⚠ 为什么被标为异常</div><div class="at-v">'+esc(td.getAttribute('data-anom'))+'</div>';
  tip.classList.add('show');
  let x=e.clientX+16,y=e.clientY+16;
  const w=tip.offsetWidth,h=tip.offsetHeight;
  if(x+w>window.innerWidth-12)x=e.clientX-w-16;
  if(y+h>window.innerHeight-12)y=e.clientY-h-16;
  tip.style.left=x+'px';tip.style.top=y+'px';
});

/* ================= 快捷键 ================= */
document.addEventListener('keydown',e=>{
  if((e.ctrlKey||e.metaKey)&&(e.key==='k'||e.key==='K')){e.preventDefault();cmdOpen?closeCmd():openCmd();return;}
  if(e.key==='Escape'){
    if(cmdOpen){e.preventDefault();closeCmd();return;}
    if(PRES){e.preventDefault();App.exitPresent();return;}
  }
  if(PRES){
    if(e.key==='ArrowRight'){e.preventDefault();App.presNext();}
    else if(e.key==='ArrowLeft'){e.preventDefault();App.presPrev();}
    else if(e.code==='Space'){e.preventDefault();App.presToggle();}
  }
});

/* ---------- 入口：顶栏加 ⌘K 按钮 + 图表页加演示按钮 ---------- */
(function addEntries(){
  const bar=document.querySelector('.topbar');
  if(bar&&!document.getElementById('cmdBtn')){
    const b=document.createElement('button');b.className='btn sm ghost';b.id='cmdBtn';b.title='命令面板 (Ctrl+K)';b.textContent='⌘K 命令';b.onclick=openCmd;
    const save=bar.querySelector('#saveDot');if(save)bar.insertBefore(b,save);else bar.appendChild(b);
  }
  const _prev=window.renderWS;
  window.renderWS=function(){
    const r=_prev&&_prev();
    if(DB.ui.view==='charts'){
      const acts=document.querySelector('#wsHead .ws-actions');
      if(acts&&!document.getElementById('btnPresent')){
        const b=document.createElement('button');b.className='btn sm';b.id='btnPresent';b.textContent='🖥️ 演示大屏';b.onclick=()=>startPresent();acts.appendChild(b);
      }
    }
    return r;
  };
})();

try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   Stage 10：节点编辑器升级
   - 节点/步骤可命名：每一步结果是一个带名字的"框"
   - 拓扑分层自动排列（从左到右按依赖分层）
   - 连线可单独删除（线中点小叉）
   - 正交折线连线 + 端口移到左右侧面
   - 结果列用节点名，且可单独改名
   追加覆盖，不改前面已验证逻辑
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const _num=v=>{const n=Number(v);return isNaN(n)?0:n;};
const st=document.createElement('style');
st.textContent=`
/* 端口移到左右侧面，垂直居中分布 */
.node .port.in{top:38%}
.node .port.in[data-port="1"]{top:68%}
.node .port.out{top:50%}
/* 连线删除按钮：在 svg 内重新启用点击 */
.node-svg .link-del{pointer-events:all;cursor:pointer}
.node-svg .link-del:hover circle{fill:rgba(255,107,138,.3)}
.node-svg .link-hit{pointer-events:none}
/* 步骤编号 */
.step-no{display:inline-grid;place-items:center;width:18px;height:18px;border-radius:50%;background:rgba(155,109,255,.32);font-size:11px;margin-right:5px;flex:0 0 auto}
.node-label{cursor:text;border-bottom:1px dashed transparent;padding-bottom:1px}
.node-label:hover{border-bottom-color:currentColor}
/* 结果列 tag 可点改名 */
.res-tag{cursor:pointer}
.res-tag:hover{color:var(--accent)}
/* 计算链路条 */
.chain-bar{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-top:10px;padding:10px 12px;border-radius:9px;background:rgba(124,156,255,.07);border:1px solid var(--line)}
.chain-bar .lbl{font-size:11px;color:var(--txt3);margin-right:2px}
.chain-item{display:inline-flex;align-items:center;gap:5px;padding:5px 9px;border-radius:7px;background:rgba(155,109,255,.14);border:1px solid rgba(155,109,255,.3);font-size:11px;color:var(--txt)}
.chain-item b{display:inline-grid;place-items:center;width:16px;height:16px;border-radius:50%;background:var(--accent2);color:#fff;font-size:10px}
.chain-arrow{color:var(--txt3);font-size:13px}
`;
document.head.appendChild(st);

const OPS={add:'加法',sub:'减法',mul:'乘法',div:'除法',sum:'求和',avg:'平均',max:'最大',min:'最小',count:'计数'};
const simpleLabel=n=>{
  if(n.label)return n.label;
  if(n.type==='op')return OPS[n.op]||'运算';
  if(n.type==='column')return '列';
  if(n.type==='param')return '参数';
  if(n.type==='const')return '数值'+n.value;
  return n.type;
};

/* ---------- 完整重写节点编辑器（保留旧功能 + 新能力） ---------- */
window.renderNodeEditor=function renderNodeEditor(p,s){
  const nodeColor={column:'#6d8cff',param:'#3ddc97',const:'#ffb84d',op:'#9b6dff'};
  const nodeName={column:'📊 列',param:'⚙️ 参数',const:'🔢 数值',op:'➗ 运算'};
  const ops=[['add','＋ 加'],['sub','－ 减'],['mul','× 乘'],['div','÷ 除'],['sum','Σ 求和'],['avg','∅ 平均'],['max','↑ 最大'],['min','↓ 最小'],['count','# 计数']];
  const scale=p._zoom||1;
  // 给运算节点编号（按数组顺序）
  const stepMap={};let sn=0;
  (p.nodes||[]).forEach(n=>{if(n.type==='op'){stepMap[n.id]=++sn;}});

  const nodesHtml=(p.nodes||[]).map(n=>{
    const c=nodeColor[n.type];let body='';
    if(n.type==='column'){
      const src=pageSource(p);const local=[];
      if(src)src.fields.forEach(f=>local.push(`<option value="@|${f.id}" ${n.tableId==='@'&&n.fieldId===f.id?'selected':''}>${esc((p.fieldOverrides||{})[f.id]?.name||f.name)}（本页）</option>`));
      (p.extraFields||[]).forEach(f=>local.push(`<option value="@|${f.id}" ${n.tableId==='@'&&n.fieldId===f.id?'selected':''}>${esc(f.name)}（本页）</option>`));
      const _srcTables=(typeof window.allTables==='function')?window.allTables():DB.pool;
      const opts=_srcTables.map(t=>`<optgroup label="${t._clean?'🧼清洗·':''}${esc(t.name)}">${t.fields.map(f=>`<option value="${t.id}|${f.id}" ${t.id===n.tableId&&f.id===n.fieldId?'selected':''}>${esc(f.name)}</option>`).join('')}</optgroup>`).join('');
      body=`<select onchange="App.nodeColumn(this.value,'${n.id}')"><option value="">选择列…</option>${local.length?`<optgroup label="本Sheet">${local.join('')}</optgroup>`:''}${opts}</select>`;
    }else if(n.type==='param'){
      body=`<select onchange="App.nodeParam(this.value,'${n.id}')"><option value="">选择参数…</option>${s.params.map(x=>`<option value="${x.id}" ${x.id===n.paramId?'selected':''}>${esc(x.name)} = ${esc(x.value)}</option>`).join('')}</select>`;
    }else if(n.type==='const'){
      body=`<input type="number" step="any" value="${esc(n.value)}" onchange="App.nodeConst(this.value,'${n.id}')" placeholder="数值">`;
    }else if(n.type==='op'){
      body=`<select onchange="App.nodeOp(this.value,'${n.id}')">${ops.map(o=>`<option value="${o[0]}" ${o[0]===n.op?'selected':''}>${o[1]}</option>`).join('')}</select>
        <div class="node-inputs-label">左侧两个端口接输入 ${['sum','avg','max','min','count'].includes(n.op)?'(1个)':'(2个)'}</div>`;
    }
    const hasIn=(n.type==='op');
    const val=n._val!==undefined?(Array.isArray(n._val)?'['+n._val.slice(0,4).map(x=>Math.round(_num(x)*100)/100).join(', ')+(n._val.length>4?'…':'')+']':(typeof n._val==='number'?Math.round(n._val*100)/100:n._val)):'—';
    const err=n._err?`<div style="color:#ff8a8a;font-size:10px;margin-top:3px">⚠ ${esc(n._err)}</div>`:'';
    const step=stepMap[n.id]?`<span class="step-no">${stepMap[n.id]}</span>`:'';
    const label=esc(n.label||nodeName[n.type]);
    const outCalc=(p.calcFields||[]).find(cf=>cf.nodeId===n.id);
    const outTag=outCalc?`<div style="font-size:9px;color:var(--ok);margin-top:3px">↳ 结果列：${esc(outCalc.name)}</div>`:'';
    return `<div class="node ${n._sel?'selected':''} ${n._err?'node-err':''}" id="node_${n.id}" style="left:${n.x}px;top:${n.y}px" onmousedown="App.nodeDragStart(event,'${n.id}')">
      <div class="node-head" style="background:${c}22;color:${c}">${step}<span class="node-label" onclick="event.stopPropagation();App.renameNode('${n.id}')" title="点击给这一步起名">${label}</span><span class="xh" onclick="event.stopPropagation();App.delNode('${n.id}')" title="删除">×</span></div>
      <div class="node-body">${body}<div class="node-val">= ${val}</div>${outTag}${err}</div>
      ${hasIn?`<div class="port in" data-node="${n.id}" data-port="0" title="输入1"></div><div class="port in" data-node="${n.id}" data-port="1" title="输入2"></div>`:''}
      <div class="port out" data-node="${n.id}" data-port="out" title="输出：拖到下一步的输入"></div>
    </div>`;
  }).join('');

  // 计算链路条：按顺序展示每个运算步骤 → 结果列
  const opNodes=(p.nodes||[]).filter(n=>n.type==='op');
  const chain=opNodes.length?`<div class="chain-bar"><span class="lbl">计算链路：</span>`+opNodes.map((n,i)=>{
    const outCalc=(p.calcFields||[]).find(cf=>cf.nodeId===n.id);
    const ins=(p.links||[]).filter(l=>l.to===n.id).map(l=>{const src=byId(p.nodes,l.from);return src?simpleLabel(src):'?';});
    const nm=n.label||OPS[n.op]||'运算';
    const tail=(outCalc&&outCalc.name&&outCalc.name!==nm)?`<span style="color:var(--ok)">·${esc(outCalc.name)}</span>`:'';
    return (i?`<span class="chain-arrow">→</span>`:'')+`<span class="chain-item" title="输入：${esc(ins.join('、')||'无')}"><b>${i+1}</b>${esc(nm)}${tail}</span>`;
  }).join('')+`</div>`:'';

  const formula=App.buildFormula?App.buildFormula(p):'';
  return `<div class="card" style="padding:14px">
    <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:12px">
      <span style="font-size:12px;color:var(--txt2);font-weight:600">添加节点：</span>
      <button class="btn sm" onclick="App.addNode('column')">📊 列</button>
      <button class="btn sm" onclick="App.addNode('param')">⚙️ 参数</button>
      <button class="btn sm" onclick="App.addNode('const')">🔢 数值</button>
      <button class="btn sm" onclick="App.addNode('op')">➗ 运算</button>
      <span style="flex:1"></span>
      <button class="btn sm" onclick="App.zoomCanvas(-0.1)" title="缩小">−</button>
      <span style="font-size:11px;color:var(--txt3)">${Math.round(scale*100)}%</span>
      <button class="btn sm" onclick="App.zoomCanvas(0.1)" title="放大">＋</button>
      <button class="btn sm" onclick="App.autoArrange()" title="按计算顺序自动分层排列">⌗ 整理排列</button>
      <button class="btn primary sm" onclick="App.runCalc()">▶ 运行计算</button>
      <button class="btn sm" onclick="App.toggleMode()">📄 看结果表</button>
      <button class="btn sm" onclick="App.clearNodes()">清空</button>
    </div>
    <div class="hint" style="margin-bottom:10px">点节点上的<b style="color:var(--accent2)">名字</b>可给每一步起名。把右侧圆点拖到下一个运算节点左侧，就把这一步的结果喂给下一步。想删某条线，<b style="color:var(--err)">点线中间的小叉</b>。</div>
    <div class="node-canvas" id="nodeCanvas">
      <svg class="node-svg" id="nodeSvg"></svg>
      <div style="transform:scale(${scale});transform-origin:0 0;width:100%;height:100%">${nodesHtml}</div>
    </div>
    ${chain}
    <div style="margin-top:10px;display:flex;gap:8px;align-items:center;flex-wrap:wrap">
      <span style="font-size:12px;color:var(--txt2)">结果列（点名字可改名）：</span>
      ${(p.calcFields||[]).map(c=>`<span class="tag res-tag" onclick="App.renameCalc('${c.id}')" title="点击改名">${esc(c.name)} ✎</span>`).join('')||'<span style="font-size:11px;color:var(--txt3)">暂无，运行计算后自动生成</span>'}
    </div>
    ${formula?`<div class="filter-bar" style="margin-top:10px"><span style="font-size:11px;color:var(--txt3)">公式：</span><code style="color:var(--accent);font-size:12px">${esc(formula)}</code><button class="btn sm" onclick="App.showLineage()">🔗 数据血缘</button><button class="btn sm" onclick="App.editFormula()">✎ 手改</button></div>`:''}
  </div>`;
};

/* ---------- 折线连线 + 线中点删除按钮 ---------- */
window.drawLinks=function drawLinks(p){
  const svg=document.getElementById('nodeSvg');if(!svg)return;
  const canvas=document.getElementById('nodeCanvas');if(!canvas)return;
  let s='';
  (p.links||[]).forEach(l=>{
    const from=document.querySelector(`.port.out[data-node="${l.from}"]`);
    const to=document.querySelector(`.port.in[data-node="${l.to}"][data-port="${l.port}"]`);
    if(!from||!to)return;
    const r1=from.getBoundingClientRect(),r2=to.getBoundingClientRect(),rc=canvas.getBoundingClientRect();
    const x1=r1.left+r1.width/2-rc.left,y1=r1.top+r1.height/2-rc.top;
    const x2=r2.left+r2.width/2-rc.left,y2=r2.top+r2.height/2-rc.top;
    const mx=(x1+x2)/2,r=8;
    // 正交折线：横 → 圆角竖 → 横；同高时画直线
    let d;
    if(Math.abs(y1-y2)<2){d=`M${x1},${y1} H${x2}`;}
    else{
      const sy=y1<y2?y1+r:y1-r, ey=y2>y1?y2-r:y2+r;
      d=`M${x1},${y1} H${mx-r} Q${mx},${y1} ${mx},${sy} V${ey} Q${mx},${y2} ${mx+r},${y2} H${x2}`;
    }
    s+=`<path class="link-hit" d="${d}" fill="none" stroke="rgba(124,156,255,.8)" stroke-width="2.5"/>`;
    // 中点删除按钮
    const dx=(x1+x2)/2,dy=(y1+y2)/2;
    s+=`<g class="link-del" onclick="App.delLink('${l.id}')" title="点击删除这条连线"><circle cx="${dx}" cy="${dy}" r="9" fill="#1b2338" stroke="rgba(255,107,138,.85)" stroke-width="1.5"/><text x="${dx}" y="${dy+4}" text-anchor="middle" font-size="12" fill="#ff6b8a" pointer-events="none">×</text></g>`;
    s+=`<circle cx="${x2}" cy="${y2}" r="3.5" fill="#6d8cff" class="link-hit"/>`;
  });
  svg.innerHTML=s;
};

/* ---------- 新增/覆盖 App 方法 ---------- */
App.renameNode=function(id){
  const p=curPage(),n=byId(p.nodes,id);if(!n)return;
  openModal('给这一步起名',
    `<div class="field"><label>步骤名称（讲解时会显示）</label><input id="ndLabel" value="${esc(n.label||'')}" placeholder="如：折后金额"></div>
     <div class="hint">起好名字后，这个框会用这个名字显示。如果它已设为输出列，结果列也会同步改名。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveNodeLabel('${id}')">保存</button>`);
  setTimeout(()=>{const el=$('ndLabel');if(el){el.focus();el.select();}},50);
};
App.saveNodeLabel=function(id){
  const p=curPage(),n=byId(p.nodes,id);if(!n)return;
  const label=($('ndLabel').value||'').trim();
  snapshot();n.label=label;
  (p.calcFields||[]).forEach(c=>{if(c.nodeId===id&&label)c.name=label;});
  persist();closeModal();renderAll();toast(label?'已命名为「'+label+'」':'已清除名称');
};
App.renameCalc=function(id){
  const p=curPage(),c=byId(p.calcFields,id);if(!c)return;
  openModal('结果列改名',
    `<div class="field"><label>列名</label><input id="cfRename" value="${esc(c.name)}" placeholder="如：本月总成本"></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveCalcName('${id}')">保存</button>`);
  setTimeout(()=>{const el=$('cfRename');if(el){el.focus();el.select();}},50);
};
App.saveCalcName=function(id){
  const p=curPage(),c=byId(p.calcFields,id);if(!c)return;
  const v=($('cfRename').value||'').trim();if(!v)return toast('请输入列名','err');
  snapshot();c.name=v;persist();closeModal();renderAll();toast('结果列已改名');
};
App.delLink=function(id){
  const p=curPage();if(!p)return;
  snapshot();p.links=(p.links||[]).filter(l=>l.id!==id);
  persist();renderAll();toast('连线已删除');
};
App.autoArrange=function(){
  const p=curPage();if(!p||!p.nodes||!p.nodes.length)return;
  snapshot();
  const nodes=p.nodes,links=p.links||[],depth={};
  const depthOf=(id,seen)=>{
    if(depth[id]!==undefined)return depth[id];
    if(seen[id])return 0;
    const ins=links.filter(l=>l.to===id);
    const d=ins.length?1+Math.max.apply(null,ins.map(l=>depthOf(l.from,Object.assign({},seen,{[id]:1})))):0;
    depth[id]=d;return d;
  };
  nodes.forEach(n=>depthOf(n.id,{}));
  const groups={};
  nodes.forEach(n=>{const d=depth[n.id];(groups[d]=groups[d]||[]).push(n);});
  Object.keys(groups).sort((a,b)=>a-b).forEach(d=>{
    groups[d].forEach((n,i)=>{n.x=40+(+d)*240;n.y=44+i*132;});
  });
  persist();renderAll();try{drawLinks(p);}catch(e){}
  toast('已按计算顺序分层排列');
};
// 覆盖：结果列默认用节点名
App.setOutput=function(){
  const p=curPage();const n=(p.nodes||[]).find(x=>x._sel);if(!n)return;
  if(!p.calcFields)p.calcFields=[];
  const def=n.type==='op'?({add:'加法结果',sub:'减法结果',mul:'乘积',div:'商',sum:'求和',avg:'平均',max:'最大值',min:'最小值',count:'计数'}[n.op]):'计算结果';
  p.calcFields.push({id:uid('cf'),name:n.label||def,nodeId:n.id});
  snapshot();window.runNodes(p,curScenario());persist();renderAll();toast('已设为输出列');
};
App.runCalc=function(){
  const p=curPage(),s=curScenario();
  const opNodes=(p.nodes||[]).filter(n=>n.type==='op');
  if(!opNodes.length)return toast('请先加一个运算节点并连线','err');
  if(!p.calcFields)p.calcFields=[];
  let added=0;
  opNodes.forEach(n=>{
    if(!p.calcFields.some(c=>c.nodeId===n.id)){
      const def={add:'结果·加',sub:'结果·减',mul:'结果·乘',div:'结果·除',sum:'结果·求和',avg:'结果·平均',max:'结果·最大',min:'结果·最小',count:'结果·计数'}[n.op]||'计算结果';
      p.calcFields.push({id:uid('cf'),name:n.label||def,nodeId:n.id});added++;
    }
  });
  window.runNodes(p,s);
  p._mode='table';
  snapshot();persist();renderAll();
  toast(added?`已生成 ${added} 个结果列 ✓（点列名可改名）`:'已更新结果列 ✓');
};

persist();
try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 11：逻辑画布（大节点 / 三类节点 / 广播 + 逻辑运算 / 跨Sheet引用）
   - 大节点(框)=一个分析项目/一个 sheet，可命名、复制、生成Sheet
   - 节点分三类：数据(原始/参数/引用/整表) · 运算(紧凑符号) · 结果
   - 运算：加减乘除 + 聚合 + 广播(逐格) + 逻辑(IF/AND/OR/比较)
   - 滚轮缩放 · 右键删线 · 双击节点看详细设置
   - 追加覆盖，不改前面已验证逻辑
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const N=v=>{const x=Number(v);return isNaN(x)?0:x;};

/* ---------- 样式 ---------- */
const st=document.createElement('style');
st.textContent=`
/* 大节点（框） */
.lc-group{position:absolute;z-index:1;border:1.5px dashed;border-radius:14px;background:rgba(124,156,255,.035);box-shadow:inset 0 0 40px rgba(124,156,255,.04)}
.lc-group-head{position:absolute;top:-1px;left:-1px;right:-1px;height:34px;border-radius:13px 13px 0 0;display:flex;align-items:center;gap:8px;padding:0 10px;font-size:12px;font-weight:700;cursor:grab;border-bottom:1px solid var(--line)}
.lc-group-head:active{cursor:grabbing}
.lc-gico{font-size:14px}
.lc-gname{cursor:text;border-bottom:1px dashed transparent}
.lc-gname:hover{border-bottom-color:currentColor}
.lc-gpages{font-size:10px;font-weight:400;opacity:.85;background:rgba(0,0,0,.22);padding:1px 6px;border-radius:8px}
.lc-gact{margin-left:2px;cursor:pointer;font-size:11px;font-weight:600;padding:2px 6px;border-radius:6px;background:rgba(255,255,255,.06)}
.lc-gact:hover{background:rgba(255,255,255,.16)}
.lc-group-tabs{position:absolute;left:8px;bottom:6px;display:flex;gap:5px;flex-wrap:wrap}
.lc-gtab{font-size:10px;padding:2px 7px;border-radius:6px;background:rgba(124,156,255,.14);color:var(--txt2);cursor:pointer;border:1px solid transparent}
.lc-gtab.on{border-color:var(--accent);color:var(--txt)}
/* 紧凑节点：数据类 */
.lc-node{position:absolute;z-index:2;cursor:grab;user-select:none;transition:box-shadow .18s,border-color .18s}
.lc-node:active{cursor:grabbing}
.lc-node.sel{border-color:var(--accent)!important;box-shadow:0 0 0 2px var(--accent-soft),0 8px 22px rgba(0,0,0,.45)}
.lc-data{width:132px;border-radius:10px;background:linear-gradient(145deg,rgba(30,39,64,.98),rgba(22,29,50,.98));border:1px solid var(--line2);box-shadow:0 6px 18px rgba(0,0,0,.38)}
.lc-data.result{background:linear-gradient(145deg,rgba(26,58,48,.98),rgba(18,40,34,.98));border-color:rgba(61,220,151,.45)}
.lc-n-head{display:flex;align-items:center;gap:6px;padding:7px 9px 4px;font-size:11px;font-weight:700}
.lc-n-dot{width:8px;height:8px;border-radius:50%;flex:0 0 auto}
.lc-n-name{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;cursor:text}
.lc-n-name:hover{text-decoration:underline dotted}
.lc-n-x{cursor:pointer;color:var(--txt3);font-size:12px}.lc-n-x:hover{color:var(--err)}
.lc-n-src{padding:0 9px 2px;font-size:9px;color:var(--txt3);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.lc-n-meta{padding:2px 9px 8px;font-size:10px;color:var(--ok);font-family:monospace}
/* 紧凑节点：运算类 */
.lc-op{width:62px;min-height:64px;border-radius:12px;background:linear-gradient(145deg,rgba(48,38,82,.98),rgba(32,26,58,.98));border:1px solid rgba(155,109,255,.5);box-shadow:0 6px 18px rgba(0,0,0,.4);display:flex;flex-direction:column;align-items:center;justify-content:center;padding:6px 4px;text-align:center}
.lc-op.sel{border-color:#c9a6ff!important}
.lc-op-sym{font-size:23px;font-weight:800;line-height:1;color:#c9a6ff}
.lc-op-name{max-width:56px;margin-top:4px;font-size:9px;color:var(--txt2);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;cursor:text}
.lc-op-note{max-width:56px;font-size:8px;color:var(--txt3);margin-top:1px}
.lc-res-flag{position:absolute;top:-8px;right:-6px;font-size:8px;background:var(--ok);color:#06231a;padding:1px 5px;border-radius:8px;font-weight:700}
/* 端口（覆盖：数据节点输出/运算节点多输入） */
.lc-node .port{width:12px;height:12px}
.lc-node .port.in{left:-7px}
.lc-node .port.out{right:-7px;top:50%}
/* 引用字段条 */
.ref-bar{margin-bottom:10px;padding:8px 10px;border-radius:8px;background:rgba(124,156,255,.06);border:1px solid var(--line);font-size:11px;color:var(--txt2)}
.ref-bar b{color:var(--accent)}
.ref-chip{display:inline-block;margin:3px 5px 0 0;padding:2px 7px;border-radius:6px;background:rgba(61,220,151,.1);border:1px solid rgba(61,220,151,.28);font-size:10px;color:var(--ok)}
`;
document.head.appendChild(st);

/* ---------- 运算元数据 ---------- */
const OPMETA={
  add:{sym:'+',nm:'加法',cat:'basic',ar:2},sub:{sym:'−',nm:'减法',cat:'basic',ar:2},
  mul:{sym:'×',nm:'乘法',cat:'basic',ar:2},div:{sym:'÷',nm:'除法',cat:'basic',ar:2},
  round2:{sym:'R2',nm:'四舍五入·2位',cat:'math',ar:1},
  round0:{sym:'R0',nm:'四舍五入·整数',cat:'math',ar:1},
  int:{sym:'TRUNC',nm:'截断取整',cat:'math',ar:1},
  ceil:{sym:'⌈⌉',nm:'向上取整',cat:'math',ar:1},
  floor:{sym:'⌊⌋',nm:'向下取整',cat:'math',ar:1},
  abs:{sym:'|x|',nm:'绝对值',cat:'math',ar:1},
  sqrt:{sym:'√',nm:'开平方',cat:'math',ar:1},
  neg:{sym:'−x',nm:'取负',cat:'math',ar:1},
  pow:{sym:'x^y',nm:'乘方',cat:'math',ar:2,note:'输入1底数·输入2指数'},
  mod:{sym:'MOD',nm:'取余',cat:'math',ar:2,note:'输入1被除数·输入2除数'},
  min2:{sym:'min2',nm:'取较小',cat:'math',ar:2},
  max2:{sym:'max2',nm:'取较大',cat:'math',ar:2},
  clamp:{sym:'[a,b]',nm:'限幅',cat:'math',ar:3,note:'输入1数值·输入2下限·输入3上限'},
  sum:{sym:'Σ',nm:'求和',cat:'agg',ar:1},avg:{sym:'x̄',nm:'平均',cat:'agg',ar:1},
  wavg:{sym:'x̄w',nm:'加权平均',cat:'agg',ar:2,note:'输入1数值·输入2权重,按位置配对 Σ(v×w)/Σw'},
  max:{sym:'↑',nm:'最大',cat:'agg',ar:1},min:{sym:'↓',nm:'最小',cat:'agg',ar:1},count:{sym:'#',nm:'计数',cat:'agg',ar:1},
  median:{sym:'MED',nm:'中位数',cat:'agg',ar:1},
  std:{sym:'σ',nm:'标准差',cat:'agg',ar:1},
  bmul:{sym:'⊗',nm:'逐格乘',cat:'bcast',ar:2,note:'数×表=每格乘数；行×表=按列；列×表=按行；表×表=对格'},
  badd:{sym:'⊕',nm:'逐格加',cat:'bcast',ar:2,note:'按位置对齐逐格相加，小的自动扩展'},
  bsub:{sym:'⊖',nm:'逐格减',cat:'bcast',ar:2,note:'按位置对齐逐格相减'},
  bdiv:{sym:'⊘',nm:'逐格除',cat:'bcast',ar:2,note:'按位置对齐逐格相除'},
  cumsum:{sym:'Σ累',nm:'累计求和',cat:'seq',ar:1,note:'从上到下逐行累加'},
  diff:{sym:'Δ',nm:'相邻差值',cat:'seq',ar:1,note:'本行−上一行'},
  pctchg:{sym:'Δ%',nm:'环比增长%',cat:'seq',ar:1,note:'(本行−上一行)/上一行×100'},
  share:{sym:'占比%',nm:'占总和%',cat:'seq',ar:1,note:'每个值占整列合计的百分比'},
  rank:{sym:'#排',nm:'排名(降序)',cat:'seq',ar:1,note:'数值越大名次越前，并列同名次'},
  norm:{sym:'0~1',nm:'归一化',cat:'seq',ar:1,note:'最小→0，最大→1'},
  if:{sym:'IF',nm:'条件',cat:'logic',ar:3,note:'条件非0取输入2，否则取输入3（逐格）'},
  and:{sym:'∧',nm:'并且',cat:'logic',ar:2},or:{sym:'∨',nm:'或者',cat:'logic',ar:2},not:{sym:'¬',nm:'非',cat:'logic',ar:1},
  gt:{sym:'>',nm:'大于',cat:'logic',ar:2},lt:{sym:'<',nm:'小于',cat:'logic',ar:2},
  gte:{sym:'≥',nm:'大于等于',cat:'logic',ar:2},lte:{sym:'≤',nm:'小于等于',cat:'logic',ar:2},
  eq:{sym:'=',nm:'等于',cat:'logic',ar:2},neq:{sym:'≠',nm:'不等于',cat:'logic',ar:2}
};
/* B1 修复：OPMETA 是兄弟 IIFE 的私有 const，跨 IIFE 直接引用会 ReferenceError；导出全局供后续 Stage 使用 */
window.OPMETA = OPMETA;
const CATNAME={basic:'基础运算',math:'数学函数',agg:'聚合',bcast:'广播运算',seq:'行间/序列',logic:'逻辑运算'};
const nodeColor={column:'#6d8cff',table:'#4dd0e1',param:'#3ddc97',const:'#ffb84d',ref:'#ff8fb1',op:'#9b6dff'};

/* ---------- 惰性数据升级（不动旧数据） ---------- */
function initModel(){
  (DB.scenarios||[]).forEach(s=>{
    if(!s.groups)s.groups=[];
    (s.pages||[]).forEach(p=>{
      if(p.groupId===undefined)p.groupId='';
      if(!p.nodes)p.nodes=[];
      p.nodes.forEach(n=>{
        if(n.shape===undefined)n.shape=(n.type==='column'||n.type==='table')?'table':'scalar';
        if(n.type==='column'&&n.shape===undefined)n.shape='col';
      });
    });
  });
}

/* ---------- 计算引擎：标量 / 向量 / 矩阵 ---------- */
function rank(v){return Array.isArray(v)?(Array.isArray(v[0])?2:1):0;}
function dim(v){const r=rank(v);return r===0?[]:r===1?[v.length]:[v.length,(v[0]||[]).length];}
function to2(v,rows,cols){
  const r=rank(v);
  if(r===0){const x=N(v);return Array.from({length:rows},()=>Array.from({length:cols},()=>x));}
  if(r===1){
    const L=v.length;if(!L)return Array.from({length:rows},()=>Array.from({length:cols},()=>0));
    if(rows===1)return [Array.from({length:cols},(_,j)=>N(j<L?v[j]:0))];
    if(L===cols)return Array.from({length:rows},()=>Array.from({length:cols},(_,j)=>N(v[j])));
    if(L===rows)return Array.from({length:rows},(_,i)=>Array.from({length:cols},()=>N(v[i])));
    /* B13：不齐向量截断，不做 i%L 隐式循环回绕 */
    return Array.from({length:rows},(_,i)=>Array.from({length:cols},()=>N(i<L?v[i]:0)));
  }
  return Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>{
    const cell=v[i]&&v[i][j]!==undefined?v[i][j]:0;return N(cell);
  }));
}
function elem(op,a,b){
  switch(op){
    case 'add':case 'badd':return a+b;
    case 'sub':case 'bsub':return a-b;
    case 'mul':case 'bmul':return a*b;
    case 'div':case 'bdiv':return b===0?0:a/b;
    case 'gt':return a>b?1:0;case 'lt':return a<b?1:0;
    case 'gte':return a>=b?1:0;case 'lte':return a<=b?1:0;
    case 'eq':return a===b?1:0;case 'neq':return a!==b?1:0;
    case 'and':return (a&&b)?1:0;case 'or':return (a||b)?1:0;
  }
  return 0;
}
function zipOp(op,a,b){
  const ra=rank(a),rb=rank(b),da=dim(a),db=dim(b);
  let rows=1,cols=1;
  if(ra===2){rows=da[0];cols=da[1];}
  else if(rb===2){rows=db[0];cols=db[1];}
  else{rows=1;cols=Math.max(ra?da[0]:1,rb?db[0]:1);}
  const A=to2(a,rows,cols),B=to2(b,rows,cols);
  const R=Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>elem(op,A[i][j],B[i][j])));
  return rows===1&&cols===1?R[0][0]:(rows===1?R[0]:R);
}
/* 数学函数：单输入按元素、双输入按位置 */
function mapAll(v,fn){
  const r=rank(v);
  if(r===2)return v.map(row=>row.map(x=>fn(N(x))));
  if(r===1)return v.map(x=>fn(N(x)));
  return fn(N(v));
}
function zipFn(a,b,fn){
  const ra=rank(a),rb=rank(b),da=dim(a),db=dim(b);
  let rows=1,cols=1;
  if(ra===2){rows=da[0];cols=da[1];}
  else if(rb===2){rows=db[0];cols=db[1];}
  else{rows=1;cols=Math.max(ra?da[0]:1,rb?db[0]:1);}
  const A=to2(a,rows,cols),B=to2(b,rows,cols);
  const R=Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>fn(A[i][j],B[i][j])));
  return rows===1&&cols===1?R[0][0]:(rows===1?R[0]:R);
}
const R4=x=>Math.round(x*1e4)/1e4;
const MATHFN={
  round2:x=>R4(Math.round(x*100)/100), round0:x=>Math.round(x),
  int:x=>Math.trunc(x), ceil:x=>Math.ceil(x), floor:x=>Math.floor(x),
  abs:x=>Math.abs(x), sqrt:x=>x<0?0:(Number.isFinite(Math.sqrt(x))?R4(Math.sqrt(x)):0), neg:x=>-x,
  /* B12：非有限结果（如 pow(-8,0.5)→NaN）出口归 0，不再被 num() 静默转 0 */
  pow:(a,b)=>{const r=Math.pow(a,b);return Number.isFinite(r)?R4(r):0;}, mod:(a,b)=>b===0?0:a%b,
  min2:(a,b)=>Math.min(a,b), max2:(a,b)=>Math.max(a,b)
};
const MATHAR2={pow:1,mod:1,min2:1,max2:1};
/* 序列类：对一列从上到下做整体变换 */
function seqOp(op,v){
  const one=a=>{
    const A=a.map(N),n=A.length;
    if(op==='cumsum'){let t=0;return A.map(x=>{t+=x;return R4(t);});}
    if(op==='diff')return A.map((x,i)=>i===0?0:R4(x-A[i-1]));
    if(op==='pctchg')return A.map((x,i)=>i===0?0:(A[i-1]===0?0:R4((x-A[i-1])/A[i-1]*100)));
    if(op==='share'){const tot=A.reduce((s,x)=>s+x,0);return A.map(x=>tot===0?0:R4(x/tot*100));}
    if(op==='rank'){const sx=A.map((x,i)=>[x,i]).sort((p,q)=>q[0]-p[0]);const out=[];let last=null,lastRank=0;sx.forEach((p,i)=>{if(p[0]!==last){last=p[0];lastRank=i+1;}out[p[1]]=lastRank;});return out;}
    if(op==='norm'){const mn=Math.min(...A),mx=Math.max(...A);return A.map(x=>mx===mn?0:R4((x-mn)/(mx-mn)));}
    return A;
  };
  const r=rank(v);
  if(r===2)return v.map(one);
  if(r===1)return one(v);
  return one([N(v)]);
}
function ifOp(c,t,f){
  const dc=dim(c),r=rank(c);
  const rows=r===2?dc[0]:1, cols=r===2?dc[1]:(r===1?dc[0]:1);
  const C=to2(c,rows,cols),T=to2(t,rows,cols),F=to2(f,rows,cols);
  const R=Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>N(C[i][j])?T[i][j]:F[i][j]));
  return rows===1&&cols===1?R[0][0]:(rows===1?R[0]:R);
}
let VISITING={};
window.evalNode=function evalNode(node,page,scenario,memo){
  if(node&&node.type==='__gout')return (window.groupOut?window.groupOut(node.gid,memo):0);
  if(!memo)memo={};
  if(memo[node.id]!==undefined)return memo[node.id];
  /* B9：同页环引用守卫，避免 A→B→A 无限递归爆栈被兜成 0 */
  if(VISITING[node.id]){node._err='循环引用';return 0;}
  VISITING[node.id]=1;
  let out=0;
  try{
    if(node.type==='column'||node.type==='table'){
      const t=node.tableId==='@'?null:((typeof window.findTable==='function')?window.findTable(node.tableId):byId(DB.pool,node.tableId));
      if((node.shape==='table'||node.type==='table')){
        const fs=(node.tableFields||[]).filter(fid=>t&&byId(t.fields,fid));
        out=t?t.records.map(r=>fs.map(fid=>N(r.cells[fid]))):[];
        if(!t)node._err='数据源表已删除';
        else if(fs.length!==(node.tableFields||[]).length)node._err='部分列已失效';
      }else if(node.tableId==='@'){
        const n=pageRowCount(page),arr=[];
        for(let i=0;i<n;i++)arr.push(N(pageCellValue(page,node.fieldId,i)));
        out=arr;
      }else if(t&&node.fieldId){out=t.records.map(r=>N(r.cells[node.fieldId]));}
      else{node._err='字段已失效';}
    }
    else if(node.type==='param'){
      const pr=byId((scenario&&scenario.params)||[],node.paramId);out=pr?N(pr.value):0;
      if(!pr)node._err='参数已删除';
    }
    else if(node.type==='const'){out=N(node.value);}
    else if(node.type==='ref'){
      if(node.refKind==='table'){
        const t=(typeof window.findTable==='function')?window.findTable(node.refTableId):byId(DB.pool,node.refTableId),f=t&&byId(t.fields,node.refFieldId);
        out=t&&f?t.records.map(r=>N(r.cells[f.id])):0;
        if(!t)node._err='引用表已删除';else if(!f)node._err='引用字段已失效';
      }else{
        const sp=(DB.scenarios||[]).find(s=>(s.pages||[]).some(pg=>pg.id===node.refPageId));
        const pg=sp&&byId(sp.pages,node.refPageId);
        if(pg&&!VISITING[pg.id]){
          const cf=byId(pg.calcFields||[],node.refCalcId);
          if(cf){VISITING[pg.id]=1;try{const n=byId(pg.nodes,cf.nodeId);out=n?evalNode(n,pg,sp,{}):(cf.result!==undefined?cf.result:0);}finally{delete VISITING[pg.id];}}
          else node._err='引用计算项已失效';
        }else if(!pg)node._err='引用页已删除';
      }
      if(!Array.isArray(out))out=[out];
    }
    else if(node.type==='op'){
      const ar=(OPMETA[node.op]||{}).ar||2;
      const vals=[];
      const lk=(page.links||[]).filter(x=>x.to===node.id);
      const usedL={};
      for(let i=0;i<ar;i++){
        let l=lk.find(x=>x.port===i);
        if(!l){ l=lk.find(x=>x.port===undefined&&!usedL[x.id]); if(l) usedL[l.id]=1; }   /* 兼容老连线：没有端口号就按顺序补 */
        if(l){const s=byId(page.nodes,l.from);vals[i]=s?evalNode(s,page,scenario,memo):0;}
        else{
          const k=(node.k||{})[i];
          vals[i]=(k!==undefined&&k!==null&&k!=='')?N(k):0;
        }
      }
      const op=node.op,meta=OPMETA[op]||OPMETA.add;
      if(meta.cat==='agg'){
        const flat=v=>{const a=[];if(rank(v)===2)v.forEach(row=>row.forEach(x=>a.push(N(x))));else if(Array.isArray(v))v.forEach(x=>a.push(N(x)));else a.push(N(v));return a;};
        if(op==='wavg'){
          /* 加权平均：输入1=数值序列，输入2=权重序列，按位置配对 Σ(v·w)/Σw */
          const A=flat(vals[0]||0),Wt=flat(vals[1]||0);
          let num=0,den=0;const L=Math.max(A.length,Wt.length);
          for(let i=0;i<L;i++){
            const a=A[i]!==undefined?A[i]:(A.length===1?A[0]:0);
            const w=Wt[i]!==undefined?Wt[i]:(Wt.length===1?Wt[0]:0);
            num+=a*w;den+=w;
          }
          out=den!==0?num/den:0;
        }else{
          const flatAll=[];vals.forEach(v=>flat(v).forEach(x=>flatAll.push(x)));
          const total=flatAll.reduce((a,b)=>a+b,0);
          if(op==='median'){
            const sv=[...flatAll].sort((a,b)=>a-b);const L=sv.length;
            out=R4(L?(L%2?sv[(L-1)/2]:(sv[L/2-1]+sv[L/2])/2):0);
          }else if(op==='std'){
            const mean=flatAll.length?total/flatAll.length:0;
            out=R4(Math.sqrt(flatAll.reduce((a,x)=>a+(x-mean)*(x-mean),0)/(flatAll.length||1)));
          }else{
            out=op==='sum'?total:op==='avg'?(flatAll.length?total/flatAll.length:0):op==='max'?(flatAll.length?Math.max(...flatAll):0):op==='min'?(flatAll.length?Math.min(...flatAll):0):flatAll.length;
          }
        }
      }
      else if(op==='if'){out=ifOp(vals[0]||0,vals[1]||0,vals[2]||0);}
      else if(op==='clamp'){
        const lo=N(vals[1]),hi=N(vals[2]);
        out=mapAll(vals[0]||0,x=>Math.min(Math.max(x,lo),hi));
      }
      else if(meta.cat==='seq'){out=seqOp(op,vals[0]||0);}
      else if(meta.cat==='math'){
        if(MATHAR2[op])out=zipFn(vals[0]||0,vals[1]||0,(a,b)=>MATHFN[op](a,b));
        else out=mapAll(vals[0]||0,x=>MATHFN[op](x));
      }
      else if(op==='not'){
        const v=vals[0]||0,r=rank(v);
        out=r===2?v.map(row=>row.map(x=>N(x)?0:1)):r===1?v.map(x=>N(x)?0:1):(N(v)?0:1);
      }
      else{out=zipOp(op,vals[0]||0,vals[1]||0);}
    }
    node._err=null;
  }catch(e){node._err=e.message;out=0;}
  memo[node.id]=out;return out;
};
window.runNodes=function runNodes(page,scenario){
  if(!page)return;
  VISITING={};
  (page.calcFields||[]).forEach(cf=>{const n=byId(page.nodes,cf.nodeId);if(n)cf.result=evalNode(n,page,scenario,{});});
  (page.nodes||[]).forEach(n=>{try{n._val=evalNode(n,page,scenario,{});}catch(e){n._val='ERR';n._err=e.message;}});
};
window.runAllCalcs=function(){
  (DB.scenarios||[]).forEach(s=>(s.pages||[]).forEach(p=>{p._cached=false;runNodes(p,s);}));
};

/* ---------- 辅助：来源标注 / 摘要 ---------- */
function srcText(n){
  if(n.type==='column'||n.type==='table'){
    if(n.tableId==='@')return '本Sheet · '+(n.fieldId||'').slice(-4);
    const t=byId(DB.pool,n.tableId);
    if(n.shape==='table'||n.type==='table'){
      const names=(n.tableFields||[]).map(fid=>{const f=t&&byId(t.fields,fid);return f?f.name:'?';});
      return (t?t.name:'?')+' · '+names.join(',');
    }
    const f=t&&byId(t.fields,n.fieldId);
    return (t?t.name:'?')+(f?'.'+f.name:'');
  }
  if(n.type==='param'){const s=curScenario(),pr=s&&byId(s.params,n.paramId);return '参数中心 · '+(pr?pr.name:'?');}
  if(n.type==='const')return '固定数值';
  if(n.type==='groupby'){const t=byId(DB.pool,n.tableId),gf=t&&byId(t.fields,n.groupFieldId),vf=t&&byId(t.fields,n.valueFieldId);const aggName={sum:'求和',avg:'均值',count:'计数'}[n.agg||'sum'];return '分组对比 · '+(t?t.name:'?')+'：按'+(gf?gf.name:'?')+'分，'+(vf?vf.name:'?')+aggName;}
  if(n.type==='ref'){
    if(n.refKind==='table'){const t=(typeof window.findTable==='function')?window.findTable(n.refTableId):byId(DB.pool,n.refTableId),f=t&&byId(t.fields,n.refFieldId);return '跨表引用 · '+(t?t.name:'?')+(f?'.'+f.name:'');}
    const sp=(DB.scenarios||[]).find(s=>(s.pages||[]).some(pg=>pg.id===n.refPageId)),pg=sp&&byId(sp.pages,n.refPageId),cf=pg&&byId(pg.calcFields||[],n.refCalcId);
    return '跨Sheet引用 · '+(pg?pg.name:'?')+(cf?'/'+cf.name:'');
  }
  if(n.type==='op')return CATNAME[(OPMETA[n.op]||{}).cat]||'运算';
  return '';
}
function summary(n){
  const v=n._val;
  if(v===undefined)return '—';
  if(rank(v)===2)return v.length+' 行 × '+(v[0]?v[0].length:0)+' 列';
  if(Array.isArray(v))return v.length+' 项';
  return '值 '+Math.round(N(v)*100)/100;
}
function outCalcOf(p,nid){return (p.calcFields||[]).find(c=>c.nodeId===nid);}

/* ---------- 覆盖节点编辑器 ---------- */
window.renderNodeEditor=function renderNodeEditor(p,s){
  const scale=p._zoom||1;
  initModel();
  const groups=(s.groups||[]).map(g=>{
    const pages=(s.pages||[]).filter(pg=>pg.groupId===g.id);
    return `<div class="lc-group" id="grp_${g.id}" style="left:${g.x}px;top:${g.y}px;width:${g.w}px;height:${g.h}px;border-color:${g.color}66">
      <div class="lc-group-head" style="background:${g.color}22;color:${g.color}" onmousedown="App.groupDragStart(event,'${g.id}')">
        <span class="lc-gico">▭</span>
        <span class="lc-gname" onclick="event.stopPropagation();App.renameGroup('${g.id}')" title="点击改名 = sheet 名">${esc(g.name)}</span>
        <span class="lc-gpages">${pages.length} 页</span>
        <span class="lc-gact" onclick="event.stopPropagation();App.groupGenPage('${g.id}')" title="在这个大节点下生成Sheet">＋页</span>
        <span class="lc-gact" onclick="event.stopPropagation();App.dupGroup('${g.id}')" title="复制整个大节点（含Sheet）">⧉</span>
        <span class="lc-gact" onclick="event.stopPropagation();App.delGroup('${g.id}')" title="删除大节点">×</span>
      </div>
      <div class="lc-group-tabs">${pages.map(pg=>`<span class="lc-gtab ${pg.id===p.id?'on':''}" onclick="event.stopPropagation();App.switchPage('${pg.id}')">${esc(pg.name)}</span>`).join('')}</div>
    </div>`;
  }).join('');

  const nodesHtml=(p.nodes||[]).map(n=>{
    const c=nodeColor[n.type]||'#9b6dff';
    const isOp=n.type==='op';
    const oc=outCalcOf(p,n.id);
    const nm=n.label||(isOp?((OPMETA[n.op]||{}).nm+'运算'):({column:'数据列',table:'整张表',param:'参数',const:'数值',ref:'引用',groupby:'分组对比'}[n.type]||'节点'));
    let ports='';
    if(isOp){
      const ar=(OPMETA[n.op]||{}).ar||2;
      for(let i=0;i<ar;i++){
        const top=ar===1?50:Math.round(20+i*(60/(ar-1)));
        ports+=`<div class="port in" data-node="${n.id}" data-port="${i}" style="top:${top}%" title="输入${i+1}"></div>`;
      }
    }
    ports+=`<div class="port out" data-node="${n.id}" data-port="out" title="输出：拖到下一步"></div>`;
    const drag=`onmousedown="App.nodeDragStart(event,'${n.id}')"`;
    const dbl=`ondblclick="App.editNodeDetail('${n.id}')"`;
    const title=esc((n.note||srcText(n))+' · 双击设置');
    if(isOp){
      const meta=OPMETA[n.op]||OPMETA.add;
      const kArr=[];
      for(let i=0;i<meta.ar;i++){const lk=(p.links||[]).find(x=>x.to===n.id&&x.port===i);if(!lk){const kv=(n.k||{})[i];if(kv!==undefined&&kv!==null&&kv!=='')kArr.push('输入'+(i+1)+'='+kv);}}
      const kTxt=kArr.length?kArr.join(' · '):'';
      return `<div class="lc-node lc-op ${n._sel?'sel':''}" id="node_${n.id}" style="left:${n.x}px;top:${n.y}px" ${drag} ${dbl} title="${title}">
        <div class="lc-op-sym">${meta.sym}</div>
        <div class="lc-op-name" onclick="event.stopPropagation();App.renameNode('${n.id}')">${esc(nm)}</div>
        ${kTxt?`<div class="lc-op-note" style="color:var(--warn,#ffb84d)">${esc(kTxt)}</div>`:(meta.note?`<div class="lc-op-note">${esc(meta.note.slice(0,7))}</div>`:'')}
        ${oc?`<div class="lc-res-flag">结果</div>`:''}
        ${ports}
      </div>`;
    }
    return `<div class="lc-node lc-data ${oc?'result':''} ${n._sel?'sel':''}" id="node_${n.id}" style="left:${n.x}px;top:${n.y}px" ${drag} ${dbl} title="${title}">
      <div class="lc-n-head"><span class="lc-n-dot" style="background:${c}"></span><span class="lc-n-name" onclick="event.stopPropagation();App.renameNode('${n.id}')">${esc(nm)}</span><span class="lc-n-x" onclick="event.stopPropagation();App.delNode('${n.id}')">×</span></div>
      <div class="lc-n-src">${esc(srcText(n))}</div>
      <div class="lc-n-meta">${summary(n)}</div>
      ${ports}
    </div>`;
  }).join('');

  const opNodes=(p.nodes||[]).filter(n=>n.type==='op');
  const chain=opNodes.length?`<div class="chain-bar"><span class="lbl">计算链路：</span>`+opNodes.map((n,i)=>{
    const oc=outCalcOf(p,n.id);
    const ins=(p.links||[]).filter(l=>l.to===n.id).map(l=>{const src=byId(p.nodes,l.from);return src?(src.label||src.type):'?';});
    const meta=OPMETA[n.op]||OPMETA.add;
    const nm=n.label||meta.nm;
    const tail=(oc&&oc.name&&oc.name!==nm)?`<span style="color:var(--ok)">·${esc(oc.name)}</span>`:'';
    return (i?`<span class="chain-arrow">→</span>`:'')+`<span class="chain-item" title="${esc(ins.join('、')||'无输入')}"><b>${i+1}</b>${meta.sym} ${esc(nm)}${tail}</span>`;
  }).join('')+`</div>`:'';

  const groupSel=(s.groups||[]).length?`<select id="grpSel" style="padding:5px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:11px">${s.groups.map(g=>`<option value="${g.id}" ${p.groupId===g.id?'selected':''}>${esc(g.name)}</option>`).join('')}</select>`:'<span style="font-size:11px;color:var(--txt3)">未建大节点</span>';

  return `<div class="card" style="padding:14px">
    <div style="display:flex;gap:7px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
      <span style="font-size:12px;color:var(--txt2);font-weight:600">添加：</span>
      <button class="btn sm" onclick="App.addNode('column')">📊 数据列</button>
      <button class="btn sm" onclick="App.addNode('table')">▦ 整表</button>
      <button class="btn sm" onclick="App.addNode('ref')">🔗 引用</button>
      <button class="btn sm" onclick="App.addNode('param')">⚙️ 参数</button>
      <button class="btn sm" onclick="App.addNode('const')">🔢 数值</button>
      <button class="btn sm" onclick="App.addNode('op')">➗ 运算</button>
      <button class="btn sm" onclick="App.addNodeOp('gt',{1:0})" title="比较两个数，输出 0/1">⚖ 比较 &gt;</button>
      <button class="btn sm" onclick="App.addNodeOp('if',{1:1,2:0})" title="条件成立取输入2，否则取输入3">❓ 条件 IF</button>
      <select class="btn sm" style="padding:5px 8px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px" onchange="App.addNodeOp(this.value);this.value=''">
        <option value="">∑ 数学/序列 ▾</option>
        ${Object.keys(OPMETA).filter(k=>['math','seq','agg'].includes(OPMETA[k].cat)).map(k=>`<option value="${k}">${OPMETA[k].sym} ${esc(OPMETA[k].nm)}</option>`).join('')}
      </select>
      <button class="btn sm" onclick="App.addGroup()">▭ 大节点</button>
      <select class="btn sm" style="padding:5px 8px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px" onchange="App.specialAnalysis(this.value);this.value=''">
        <option value="">🧪 特殊分析 ▾</option>
        <option value="group">分组对比</option>
      </select>
      <span style="flex:1"></span>
      <span style="font-size:11px;color:var(--txt3)">所属框</span>${groupSel}
      <button class="btn sm" onclick="App.applyGroupSel()">归入</button>
    </div>
    <div style="display:flex;gap:7px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
      <span style="font-size:11px;color:var(--txt3)">滚轮缩放画布</span>
      <button class="btn sm" onclick="App.zoomCanvas(-0.1)">−</button>
      <span id="zoomLabel" style="font-size:11px;color:var(--txt3);min-width:38px;text-align:center">${Math.round(scale*100)}%</span>
      <button class="btn sm" onclick="App.zoomCanvas(0.1)">＋</button>
      <button class="btn sm" onclick="App.autoArrange()" title="按计算顺序分层排列">⌗ 整理排列</button>
      <button class="btn primary sm" onclick="App.runCalc()">▶ 运行计算</button>
      <button class="btn sm" onclick="App.toggleMode()">📄 看结果表</button>
      <button class="btn sm" onclick="App.clearNodes()">清空</button>
    </div>
    <div class="hint" style="margin-bottom:10px">每个<b style="color:var(--accent2)">运算符号</b>就是一步；输出圆点拖到下一步输入即可串联。<b style="color:var(--err)">右键点线删除</b>，双击节点看详细设置，滚轮缩放画布。</div>
    <div class="node-canvas" id="nodeCanvas">
      <svg class="node-svg" id="nodeSvg"></svg>
      <div class="zoom-layer" style="transform:scale(${scale});transform-origin:0 0;width:100%;height:100%">${groups}${nodesHtml}</div>
    </div>
    ${chain}
    <div style="margin-top:10px;display:flex;gap:8px;align-items:center;flex-wrap:wrap">
      <span style="font-size:12px;color:var(--txt2)">结果列（点名字可改名）：</span>
      ${(p.calcFields||[]).map(c=>`<span class="tag res-tag" onclick="App.renameCalc('${c.id}')" title="点击改名">${esc(c.name)} ✎</span>`).join('')||'<span style="font-size:11px;color:var(--txt3)">暂无，运行计算后自动生成</span>'}
    </div>
  </div>`;
};

/* ---------- 覆盖连线绘制：去掉红叉，右键删除 ---------- */
window.drawLinks=function drawLinks(p){
  const svg=document.getElementById('nodeSvg'),canvas=document.getElementById('nodeCanvas');
  if(!svg||!canvas)return;
  let s='';
  (p.links||[]).forEach(l=>{
    const from=document.querySelector(`.port.out[data-node="${l.from}"]`);
    const to=document.querySelector(`.port.in[data-node="${l.to}"][data-port="${l.port}"]`);
    if(!from||!to)return;
    const r1=from.getBoundingClientRect(),r2=to.getBoundingClientRect(),rc=canvas.getBoundingClientRect();
    const x1=r1.left+r1.width/2-rc.left,y1=r1.top+r1.height/2-rc.top;
    const x2=r2.left+r2.width/2-rc.left,y2=r2.top+r2.height/2-rc.top;
    const mx=(x1+x2)/2,r=8;
    let d;
    if(Math.abs(y1-y2)<2){d=`M${x1},${y1} H${x2}`;}
    else{const sy=y1<y2?y1+r:y1-r,ey=y2>y1?y2-r:y2+r;d=`M${x1},${y1} H${mx-r} Q${mx},${y1} ${mx},${sy} V${ey} Q${mx},${y2} ${mx+r},${y2} H${x2}`;}
    s+=`<path class="link-wire" data-lid="${l.id}" d="${d}" fill="none" stroke="rgba(124,156,255,.85)" stroke-width="2.5" style="cursor:pointer"><title>右键删除这条连线</title></path>`;
    s+=`<circle cx="${x2}" cy="${y2}" r="3.5" fill="#6d8cff" pointer-events="none"/>`;
  });
  svg.innerHTML=s;
};

/* ---------- App 方法 ---------- */
App.addNode=function(type){
  snapshot();const p=curPage();if(!p)return;
  if(!p.nodes)p.nodes=[];if(!p.links)p.links=[];
  const n={id:uid('n'),type,x:60+(p.nodes.length%4)*150,y:70+Math.floor(p.nodes.length/4)*130};
  if(type==='column'){n.tableId=DB.pool[0]?.id;n.fieldId=DB.pool[0]?.fields.find(f=>f.type==='number')?.id||DB.pool[0]?.fields[0]?.id;n.shape='col';}
  else if(type==='table'){n.tableId=DB.pool[0]?.id;n.tableFields=(DB.pool[0]?.fields||[]).map(f=>f.id);n.shape='table';}
  else if(type==='param'){n.paramId=curScenario().params[0]?.id;n.shape='scalar';}
  else if(type==='const'){n.value=1;n.shape='scalar';}
  else if(type==='ref'){n.refKind='table';n.refTableId=DB.pool[0]?.id;n.refFieldId=DB.pool[0]?.fields[0]?.id;n.shape='col';}
  else if(type==='op'){n.op='add';n.shape='scalar';}
  p.nodes.push(n);renderAll();toast('已添加节点（双击可详细设置）');
};
App.addNodeOp=function(op,preset){
  if(!op)return;
  snapshot();const p=curPage();if(!p)return;
  if(!p.nodes)p.nodes=[];if(!p.links)p.links=[];
  const n={id:uid('n'),type:'op',op:op,shape:'scalar',x:60+(p.nodes.length%4)*150,y:70+Math.floor(p.nodes.length/4)*130};
  if(preset)n.k=preset;
  p.nodes.push(n);persist();renderAll();
  const meta=OPMETA[op]||{nm:'运算'};
  toast('已添加「'+meta.nm+'」，双击可设阈值/常数');
};
App.addGroup=function(){
  snapshot();const s=curScenario(),p=curPage();if(!s||!p)return;
  initModel();
  const i=s.groups.length+1;
  const g={id:uid('g'),name:'Sheet '+i,x:40,y:40,w:560,h:420,color:['#6d8cff','#3ddc97','#ffb84d','#ff8fb1','#4dd0e1'][(i-1)%5]};
  s.groups.push(g);p.groupId=g.id;renderAll();toast('已新建大节点「'+g.name+'」= Sheet '+i);
};
App.renameGroup=function(id){
  const s=curScenario(),g=byId(s.groups,id);if(!g)return;
  openModal('大节点改名（= Sheet 名）',
    `<div class="field"><label>Sheet 名称</label><input id="gName" value="${esc(g.name)}" placeholder="如：成本分析"></div>
     <div class="hint">这个名字就是导出 Excel 时对应的 sheet 名。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveGroupName('${id}')">保存</button>`);
  setTimeout(()=>{const e=$('gName');if(e){e.focus();e.select();}},50);
};
App.saveGroupName=function(id){
  const s=curScenario(),g=byId(s.groups,id);if(!g)return;
  const v=($('gName').value||'').trim();if(!v)return toast('请输入名字','err');
  snapshot();g.name=v;persist();closeModal();renderAll();toast('已改名');
};
App.groupGenPage=function(id){
  snapshot();const s=curScenario(),g=byId(s.groups,id);if(!s||!g)return;
  const pg={id:uid('pg'),name:'Sheet '+(s.pages.length+1),groupId:g.id,sourceTableId:curPage()?.sourceTableId||DB.pool[0]?.id,
    nodes:[],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0,_mode:'node'};
  s.pages.push(pg);DB.ui.pageId=pg.id;DB.ui.view='scenario';persist();renderAll();toast('已生成Sheet：'+pg.name);
};
App.dupGroup=function(id){
  snapshot();const s=curScenario(),g=byId(s.groups,id);if(!s||!g)return;
  const ng=JSON.parse(JSON.stringify(g));ng.id=uid('g');ng.name=g.name+' 副本';ng.x=g.x+30;ng.y=g.y+30;s.groups.push(ng);
  const pages=(s.pages||[]).filter(pg=>pg.groupId===id);
  pages.forEach(pg=>{
    const np=JSON.parse(JSON.stringify(pg));np.id=uid('pg');np.groupId=ng.id;np.name=pg.name+' 副本';
    (np.nodes||[]).forEach(n=>n.id=uid('n'));
    const map={};(pg.nodes||[]).forEach((n,i)=>{map[n.id]=np.nodes[i].id;});
    (np.links||[]).forEach(l=>{l.id=uid('l');l.from=map[l.from]||l.from;l.to=map[l.to]||l.to;});
    (np.calcFields||[]).forEach(c=>{c.id=uid('cf');c.nodeId=map[c.nodeId]||c.nodeId;});
    s.pages.push(np);
  });
  persist();renderAll();toast('已复制大节点及其 '+pages.length+' 个Sheet');
};
App.delGroup=function(id){
  const s=curScenario(),g=byId(s.groups,id);if(!g)return;
  const pages=(s.pages||[]).filter(pg=>pg.groupId===id);
  if(!confirm('删除大节点「'+g.name+'」？其下 '+pages.length+' 个Sheet也会一起删除。'))return;
  snapshot();s.groups=s.groups.filter(x=>x.id!==id);
  const ids=pages.map(pg=>pg.id);s.pages=s.pages.filter(pg=>!ids.includes(pg.id));
  if(ids.includes(DB.ui.pageId))DB.ui.pageId=s.pages[0]?.id;
  persist();renderAll();toast('已删除大节点');
};
App.applyGroupSel=function(){
  const p=curPage(),sel=$('grpSel');if(!p||!sel)return;
  snapshot();p.groupId=sel.value;persist();renderAll();toast('已归入大节点');
};
App.groupDragStart=function(e,id){
  if(e.target.closest('.lc-gact')||e.target.closest('.lc-gname')||e.target.closest('.lc-gtab'))return;
  const s=curScenario(),g=byId(s.groups,id);if(!g)return;
  const sx=e.clientX,sy=e.clientY,ox=g.x,oy=g.y,el=$('grp_'+id);
  const move=ev=>{g.x=Math.max(0,ox+ev.clientX-sx);g.y=Math.max(0,oy+ev.clientY-sy);if(el){el.style.left=g.x+'px';el.style.top=g.y+'px';}};
  const up=()=>{document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);persist();};
  document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
};
/* 节点拖入框自动归属 */
App.nodeDragStart=function(e,id){
  if(e.target.classList.contains('port')||e.target.closest('.lc-n-name')||e.target.closest('.lc-op-name')||e.target.closest('.lc-n-x'))return;
  const s=curScenario(),p=curPage(),n=byId(p.nodes,id);if(!n)return;
  p.nodes.forEach(x=>x._sel=false);n._sel=true;
  const sx=e.clientX,sy=e.clientY,ox=n.x,oy=n.y,el=$('node_'+id);
  document.querySelectorAll('.lc-node').forEach(x=>x.classList.remove('sel'));
  if(el)el.classList.add('sel');
  const move=ev=>{n.x=Math.max(0,ox+ev.clientX-sx);n.y=Math.max(0,oy+ev.clientY-sy);if(el){el.style.left=n.x+'px';el.style.top=n.y+'px';}drawLinks(p);};
  const up=()=>{
    document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);
    const cx=n.x+40,cy=n.y+20;let gid='';
    (s.groups||[]).forEach(g=>{if(cx>=g.x&&cx<=g.x+g.w&&cy>=g.y&&cy<=g.y+g.h)gid=g.id;});
    n.groupId=gid;persist();
  };
  document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
};
App.nodeOp=function(val,id){
  const p=curPage(),n=byId(p.nodes,id);if(!n)return;
  snapshot();n.op=val;renderAll();
};
App.nodeShape=function(val,id){
  const p=curPage(),n=byId(p.nodes,id);if(!n)return;
  snapshot();n.shape=val;renderAll();
};
/* 双击节点：详细设置 */
App.editNodeDetail=function(id){
  const p=curPage(),s=curScenario(),n=byId(p.nodes,id);if(!n)return;
  let body='';
  if(n.type==='op'){
    const groups=Object.keys(CATNAME).map(cat=>{
      const opts=Object.keys(OPMETA).filter(k=>OPMETA[k].cat===cat).map(k=>`<option value="${k}" ${k===n.op?'selected':''}>${OPMETA[k].sym} ${OPMETA[k].nm}</option>`).join('');
      return `<optgroup label="${CATNAME[cat]}">${opts}</optgroup>`;
    }).join('');
    const ar=(OPMETA[n.op]||{}).ar||2;
    const kRows=Array.from({length:ar},(_,i)=>{
      const kv=(n.k||{})[i];
      return `<div style="display:flex;gap:8px;align-items:center;padding:4px 0;font-size:12px">
        <span style="min-width:70px;color:var(--txt2)">输入 ${i+1}</span>
        <input id="dK${i}" value="${kv===undefined||kv===null?'':esc(kv)}" placeholder="常数" style="width:110px;padding:4px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px;text-align:right">
        <span style="color:var(--txt3);font-size:11px">留空=0；接上线后以线为准</span>
      </div>`;
    }).join('');
    body=`<div class="field"><label>运算类型</label><select id="dOp">${groups}</select></div>
      <div class="field"><label>这一步的名字（讲解用）</label><input id="dName" value="${esc(n.label||'')}" placeholder="如：折后金额"></div>
      <div class="field"><label>备注（悬停可见）</label><input id="dNote" value="${esc(n.note||'')}" placeholder="如：先打折再加运费"></div>
      <div class="field"><label>没接线的输入口用什么数（可直接写常数，如比较阈值 1000）</label>${kRows}</div>
      <div class="hint">当前运算需要 <b>${ar}</b> 个输入端口。输入 1 一般是主数据列，输入 2/3 常用来放阈值、真假分支值。</div>`;
  }else{
    let src='';
    if(n.type==='column'||n.type==='table'){
      const shapeOpts=`<option value="col" ${n.shape==='col'?'selected':''}>一列（每个值一行）</option><option value="row" ${n.shape==='row'?'selected':''}>一行</option><option value="table" ${n.shape==='table'||n.type==='table'?'selected':''}>整张表（多列）</option>`;
      const _ts=(typeof window.allTables==='function')?window.allTables():DB.pool;
      const tableOpts=_ts.map(t=>`<option value="${t.id}" ${t.id===n.tableId?'selected':''}>${t._clean?'🧼清洗·':''}${esc(t.name)}</option>`).join('');
      const fieldOpts=(()=>{const t=(typeof window.findTable==='function')?window.findTable(n.tableId):byId(DB.pool,n.tableId);return (t?t.fields:[]).map(f=>`<label style="display:inline-block;margin:3px 10px 3px 0;font-weight:400"><input type="checkbox" class="dField" value="${f.id}" ${(n.tableFields||[]).includes(f.id)||n.fieldId===f.id?'checked':''} style="width:auto"> ${esc(f.name)}</label>`).join('');})();
      src=`<div class="field"><label>来自哪张表</label><select id="dTable">${tableOpts}</select></div>
        <div class="field"><label>数据形态</label><select id="dShape">${shapeOpts}</select></div>
        <div class="field"><label>取哪些字段（整表时取多个）</label><div id="dFields">${fieldOpts}</div></div>`;
    }else if(n.type==='ref'){
      const mode=`<option value="table" ${n.refKind==='table'?'selected':''}>引用其它数据表的字段</option><option value="page" ${n.refKind==='page'?'selected':''}>引用其它Sheet的结果列</option>`;
      src=`<div class="field"><label>引用方式</label><select id="dRefKind">${mode}</select></div><div id="dRefBody"></div>`;
    }else if(n.type==='param'){
      const po=curScenario().params.map(x=>`<option value="${x.id}" ${x.id===n.paramId?'selected':''}>${esc(x.name)} = ${esc(x.value)}</option>`).join('');
      src=`<div class="field"><label>参数</label><select id="dParam">${po}</select></div>`;
    }else if(n.type==='const'){
      src=`<div class="field"><label>数值</label><input id="dConst" type="number" step="any" value="${esc(n.value)}"></div>`;
    }
    body=`<div class="field"><label>节点名字</label><input id="dName" value="${esc(n.label||'')}" placeholder="给这个数据起个名"></div>
      <div class="field"><label>备注</label><input id="dNote" value="${esc(n.note||'')}"></div>${src}
      <div class="hint">同一个数值可以拖多根输出线，同时参与多次运算。</div>`;
  }
  openModal('节点设置 · '+(n.type==='op'?'运算':'数据'),body,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveNodeDetail('${id}')">保存</button>`);
  if(n.type==='ref'){
    const render=()=>{
      const kind=$('dRefKind').value;
      if(kind==='table'){
        const _rts=(typeof window.allTables==='function')?window.allTables():DB.pool;
        const to=_rts.map(t=>`<option value="${t.id}" ${t.id===n.refTableId?'selected':''}>${t._clean?'🧼清洗·':''}${esc(t.name)}</option>`).join('');
        $('dRefBody').innerHTML=`<div class="field"><label>表</label><select id="dRefTable">${to}</select></div><div class="field"><label>字段</label><select id="dRefField"></select></div>`;
        const fill=()=>{const t=(typeof window.findTable==='function')?window.findTable($('dRefTable').value):byId(DB.pool,$('dRefTable').value);$('dRefField').innerHTML=(t?t.fields:[]).map(f=>`<option value="${f.id}" ${f.id===n.refFieldId?'selected':''}>${esc(f.name)}</option>`).join('');};
        fill();$('dRefTable').onchange=fill;
      }else{
        let opts='';
        (DB.scenarios||[]).forEach(sc=>(sc.pages||[]).forEach(pg=>{
          (pg.calcFields||[]).forEach(cf=>{opts+=`<option value="${sc.id}|${pg.id}|${cf.id}" ${pg.id===n.refPageId&&cf.id===n.refCalcId?'selected':''}>${esc(sc.name)}/${esc(pg.name)}/${esc(cf.name)}</option>`;});
        }));
        $('dRefBody').innerHTML=`<div class="field"><label>Sheet结果列</label><select id="dRefCalc"><option value="">选择…</option>${opts}</select></div>`;
      }
    };
    render();$('dRefKind').onchange=render;
  }
};
App.saveNodeDetail=function(id){
  const p=curPage(),s=curScenario(),n=byId(p.nodes,id);if(!n)return;
  snapshot();
  n.label=($('dName').value||'').trim();n.note=($('dNote').value||'').trim();
  if(n.type==='op'){
    n.op=$('dOp').value;
    const ar2=(OPMETA[n.op]||{}).ar||2;
    n.k=n.k||{};
    for(let i=0;i<Math.max(ar2,3);i++){
      const el=$('dK'+i);if(!el)continue;
      const v=el.value.trim();
      if(v==='')delete n.k[i];else n.k[i]=v;
    }
    (p.calcFields||[]).forEach(c=>{if(c.nodeId===id&&n.label)c.name=n.label;});
  }else{
    if(n.type==='column'||n.type==='table'){
      n.tableId=$('dTable').value;n.shape=$('dShape').value;
      const checked=Array.from(document.querySelectorAll('.dField:checked')).map(x=>x.value);
      n.tableFields=checked;n.fieldId=checked[0];
      if(n.shape==='table')n.type='table';
    }else if(n.type==='ref'){
      n.refKind=$('dRefKind').value;
      if(n.refKind==='table'){n.refTableId=$('dRefTable').value;n.refFieldId=$('dRefField').value;n.shape='col';}
      else{const v=$('dRefCalc').value;const a=v.split('|');n.refPageId=a[1];n.refCalcId=a[2];n.shape='col';}
    }else if(n.type==='param'){n.paramId=$('dParam').value;}
    else if(n.type==='const'){n.value=$('dConst').value;}
  }
  persist();closeModal();renderAll();toast('节点设置已保存');
};
App.renameNode=function(id){
  const p=curPage(),n=byId(p.nodes,id);if(!n)return;
  openModal('节点改名',
    `<div class="field"><label>名字</label><input id="ndLabel" value="${esc(n.label||'')}" placeholder="讲解时显示"></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveNodeLabel('${id}')">保存</button>`);
  setTimeout(()=>{const e=$('ndLabel');if(e){e.focus();e.select();}},50);
};
App.saveNodeLabel=function(id){
  const p=curPage(),n=byId(p.nodes,id);if(!n)return;
  const label=($('ndLabel').value||'').trim();
  snapshot();n.label=label;
  (p.calcFields||[]).forEach(c=>{if(c.nodeId===id&&label)c.name=label;});
  persist();closeModal();renderAll();toast(label?'已命名':'已清除名称');
};
App.renameCalc=function(id){
  const p=curPage(),c=byId(p.calcFields,id);if(!c)return;
  openModal('结果列改名',
    `<div class="field"><label>列名</label><input id="cfRename" value="${esc(c.name)}"></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.saveCalcName('${id}')">保存</button>`);
  setTimeout(()=>{const e=$('cfRename');if(e){e.focus();e.select();}},50);
};
App.saveCalcName=function(id){
  const p=curPage(),c=byId(p.calcFields,id);if(!c)return;
  const v=($('cfRename').value||'').trim();if(!v)return toast('请输入列名','err');
  snapshot();c.name=v;persist();closeModal();renderAll();toast('已改名');
};
App.delLink=function(id){
  const p=curPage();if(!p)return;
  snapshot();p.links=(p.links||[]).filter(l=>l.id!==id);persist();renderAll();toast('连线已删除');
};
App.autoArrange=function(){
  const p=curPage();if(!p||!p.nodes||!p.nodes.length)return;
  snapshot();
  const nodes=p.nodes,links=p.links||[],depth={};
  const depthOf=(id,seen)=>{
    if(depth[id]!==undefined)return depth[id];
    if(seen[id])return 0;
    const ins=links.filter(l=>l.to===id);
    const d=ins.length?1+Math.max.apply(null,ins.map(l=>depthOf(l.from,Object.assign({},seen,{[id]:1})))):0;
    depth[id]=d;return d;
  };
  nodes.forEach(n=>depthOf(n.id,{}));
  const groups={};
  nodes.forEach(n=>{const d=depth[n.id];(groups[d]=groups[d]||[]).push(n);});
  Object.keys(groups).sort((a,b)=>a-b).forEach(d=>{
    groups[d].forEach((n,i)=>{n.x=40+(+d)*160;n.y=70+i*130;});
  });
  persist();renderAll();try{drawLinks(p);}catch(e){}
  toast('已按计算顺序分层排列');
};
App.setOutput=function(){
  const p=curPage(),n=(p.nodes||[]).find(x=>x._sel);if(!n)return;
  if(!p.calcFields)p.calcFields=[];
  const meta=OPMETA[n.op]||{};
  p.calcFields.push({id:uid('cf'),name:n.label||meta.nm||'计算结果',nodeId:n.id});
  snapshot();runNodes(p,curScenario());persist();renderAll();toast('已设为输出列');
};
App.runCalc=function(){
  const p=curPage(),s=curScenario();
  const opNodes=(p.nodes||[]).filter(n=>n.type==='op');
  if(!opNodes.length)return toast('请先加一个运算节点并连线','err');
  if(!p.calcFields)p.calcFields=[];
  let added=0;
  opNodes.forEach(n=>{
    if(!p.calcFields.some(c=>c.nodeId===n.id)){
      p.calcFields.push({id:uid('cf'),name:n.label||((OPMETA[n.op]||{}).nm+'结果'),nodeId:n.id});added++;
    }
  });
  runNodes(p,s);
  p._mode='table';snapshot();persist();renderAll();
  toast(added?`已生成 ${added} 个结果列 ✓（点列名可改名）`:'已更新结果列 ✓');
};

/* ---------- 结果表：展示本页引用的所有字段 ---------- */
const oldRenderDT=window.renderDataTable;
window.renderDataTable=function(p,s){
  let base=oldRenderDT?oldRenderDT(p,s):'';
  const refs=[];
  (p.nodes||[]).forEach(n=>{
    if(n.type==='column'||n.type==='table')refs.push(srcText(n));
    else if(n.type==='ref')refs.push(srcText(n));
  });
  if(!refs.length)return base;
  const bar=`<div class="ref-bar"><b>本页参与运算的字段：</b>${refs.map(r=>`<span class="ref-chip">${esc(r)}</span>`).join('')}</div>`;
  return base.replace(/(<div class="card"[^>]*>)/,'$1'+bar);
};

/* ---------- 事件：右键删线 / 滚轮缩放 ---------- */
document.addEventListener('contextmenu',e=>{
  const wire=e.target&&e.target.closest&&e.target.closest('.link-wire');
  if(wire){e.preventDefault();App.delLink(wire.getAttribute('data-lid'));}
});
document.addEventListener('wheel',e=>{
  const cv=e.target&&e.target.closest&&e.target.closest('#nodeCanvas');
  if(!cv)return;
  e.preventDefault();
  const p=curPage();if(!p)return;
  p._zoom=Math.max(0.35,Math.min(2.4,(p._zoom||1)+(e.deltaY>0?-0.08:0.08)));
  const layer=cv.querySelector('.zoom-layer');if(layer)layer.style.transform='scale('+p._zoom+')';
  const zl=$('zoomLabel');if(zl)zl.textContent=Math.round(p._zoom*100)+'%';
  drawLinks(p);
},{passive:false});

/* ---------- 启动 ---------- */
initModel();
persist();
try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 12：Sheet删除 + 新建Sheet归入大节点
   - 每个Sheet标签加 × 删除（带确认、至少留一个、删后自动切换）
   - App.newPage 建出的页自动归入当前页所在的大节点
   - 框上"＋页"按钮文字更清楚（＋Sheet）
   追加覆盖，不改核心
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);

/* ---------- 样式：Sheet标签上的删除按钮 ---------- */
const st=document.createElement('style');
st.textContent=`
.page-tab{position:relative;padding-right:20px!important}
.pg-del{position:absolute;right:5px;top:50%;transform:translateY(-50%);width:15px;height:15px;line-height:15px;text-align:center;border-radius:4px;color:var(--txt3);font-size:12px;cursor:pointer;opacity:.55}
.page-tab:hover .pg-del{opacity:1}
.pg-del:hover{color:var(--err);background:rgba(255,107,138,.16)}
`;
document.head.appendChild(st);

/* ---------- 新增：删除Sheet ---------- */
App.delPage=function(id){
  const s=curScenario();if(!s)return;
  if(!s.pages||s.pages.length<=1)return toast('至少要保留一个Sheet','err');
  const pg=byId(s.pages,id);if(!pg)return;
  if(!confirm('确定删除Sheet「'+pg.name+'」？\n这个Sheet的节点、连线和结果列都会一起删除。'))return;
  snapshot();
  s.pages=s.pages.filter(x=>x.id!==id);
  if(DB.ui.pageId===id)DB.ui.pageId=s.pages[0].id;
  /* B11：清理其它页对被删页的 refKind==='page' 引用残留 */
  s.pages.forEach(pg2=>{
    (pg2.nodes||[]).forEach(n=>{
      if(n.type==='ref'&&n.refKind==='page'&&n.refPageId===id){n.refPageId='';n.refCalcId='';n._broken='引用页已删除';}
    });
  });
  persist();renderAll();toast('已删除Sheet「'+pg.name+'」');
};

/* ---------- 覆盖：新建Sheet自动归入当前大节点 ---------- */
App.newPage=function(){
  snapshot();
  const s=curScenario();if(!s)return;
  const cur=curPage();
  const pg={
    id:uid('pg'),name:'Sheet '+(s.pages.length+1),
    groupId:(cur&&cur.groupId)||'',
    sourceTableId:(cur&&cur.sourceTableId)||DB.pool[0]?.id||null,
    nodes:[],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0,_mode:'node'
  };
  s.pages.push(pg);DB.ui.pageId=pg.id;DB.ui.view='scenario';
  persist();renderAll();
  toast('已新建Sheet'+(pg.groupId?'（已归入当前大节点）':''));
};

/* ---------- 给Sheet标签注入删除按钮 + 框按钮文字更清楚 ---------- */
function injectPageUI(){
  const tabs=document.querySelectorAll('.page-tabs .page-tab');
  const s=curScenario();
  const canDelete=s&&s.pages&&s.pages.length>1; // 只剩一个Sheet时不显示删除
  tabs.forEach(tab=>{
    const m=(tab.getAttribute('onclick')||'').match(/switchPage\('([^']+)'\)/);
    if(!m)return; // 跳过"＋ Sheet"
    const id=m[1];
    let btn=tab.querySelector('.pg-del');
    if(!canDelete){if(btn)btn.remove();return;}
    if(btn)return;
    btn=document.createElement('span');
    btn.className='pg-del';btn.textContent='×';btn.title='删除这个Sheet';
    btn.addEventListener('click',ev=>{ev.stopPropagation();App.delPage(id);});
    tab.appendChild(btn);
  });
  document.querySelectorAll('.lc-gact[title*="生成Sheet"]').forEach(b=>{
    if((b.textContent||'').trim()==='＋页')b.textContent='＋Sheet';
  });
}

/* ---------- 监听 wsBody 变化，自动注入（renderAll 会重写 innerHTML） ---------- */
function hook(){
  const body=$('wsBody');if(!body)return;
  new MutationObserver(()=>{try{injectPageUI();}catch(e){}}).observe(body,{childList:true,subtree:true});
  injectPageUI();
}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',hook);
else hook();

try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 13：框=一页 / 跨框引用 / 结果汇报页 / 可变爪子 / 多表拼接去重
   - 追加覆盖，不改前面已验证的底层逻辑
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const NN=v=>{const n=Number(v);return isNaN(n)?0:n;};

/* ---------- 复制计算原语（Stage11 局部函数访问不到，这里自建） ---------- */
function rank(v){return Array.isArray(v)?(Array.isArray(v[0])?2:1):0;}
function dim(v){const r=rank(v);return r===0?[]:r===1?[v.length]:[v.length,(v[0]||[]).length];}
function to2(v,rows,cols){
  const r=rank(v);
  if(r===0){const x=NN(v);return Array.from({length:rows},()=>Array.from({length:cols},()=>x));}
  if(r===1){
    const L=v.length;if(!L)return Array.from({length:rows},()=>Array.from({length:cols},()=>0));
    if(rows===1)return [Array.from({length:cols},(_,j)=>NN(j<L?v[j]:0))];
    if(L===cols)return Array.from({length:rows},()=>Array.from({length:cols},(_,j)=>NN(v[j])));
    if(L===rows)return Array.from({length:rows},(_,i)=>Array.from({length:cols},()=>NN(v[i])));
    /* B13：不齐向量截断，不做 i%L 隐式循环回绕 */
    return Array.from({length:rows},(_,i)=>Array.from({length:cols},()=>NN(i<L?v[i]:0)));
  }
  return Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>NN(v[i]&&v[i][j]!==undefined?v[i][j]:0)));
}
function elem(op,a,b){
  switch(op){
    case 'add':case 'badd':return a+b;
    case 'sub':case 'bsub':return a-b;
    case 'mul':case 'bmul':return a*b;
    case 'div':case 'bdiv':return b===0?0:a/b;
    case 'gt':return a>b?1:0;case 'lt':return a<b?1:0;
    case 'gte':return a>=b?1:0;case 'lte':return a<=b?1:0;
    case 'eq':return a===b?1:0;case 'neq':return a!==b?1:0;
    case 'and':return (a&&b)?1:0;case 'or':return (a||b)?1:0;
  }
  return 0;
}
function zipOp(op,a,b){
  const ra=rank(a),rb=rank(b),da=dim(a),db=dim(b);
  let rows=1,cols=1;
  if(ra===2){rows=da[0];cols=da[1];}
  else if(rb===2){rows=db[0];cols=db[1];}
  else{rows=1;cols=Math.max(ra?da[0]:1,rb?db[0]:1);}
  const A=to2(a,rows,cols),B=to2(b,rows,cols);
  const R=Array.from({length:rows},(_,i)=>Array.from({length:cols},(_,j)=>elem(op,A[i][j],B[i][j])));
  return rows===1&&cols===1?R[0][0]:(rows===1?R[0]:R);
}

/* ---------- 端口默认值 / 可多变运算 ---------- */
const DEFAR={add:2,sub:2,mul:2,div:2,bmul:2,badd:2,bsub:2,bdiv:2,if:3,and:2,or:2,not:1,gt:2,lt:2,gte:2,lte:2,eq:2,neq:2,sum:1,avg:1,wavg:2,max:1,min:1,count:1};
const MULTI=new Set(['add','sub','mul','div','badd','bsub','bmul','bdiv']);
const DEFNM={add:'结果·加',sub:'结果·减',mul:'结果·乘',div:'结果·除',badd:'逐格加',bsub:'逐格减',bmul:'逐格乘',bdiv:'逐格除',sum:'求和',avg:'平均',wavg:'加权平均',max:'最大',min:'最小',count:'计数',if:'条件结果',gt:'大于',lt:'小于',gte:'大于等于',lte:'小于等于',eq:'等于',neq:'不等于',and:'并且',or:'或者',not:'非'};
/* 新运算的结果列名/端口数自动从 OPMETA 补齐 */
Object.keys(OPMETA).forEach(k=>{if(!DEFNM[k])DEFNM[k]=OPMETA[k].nm;if(!DEFAR[k])DEFAR[k]=OPMETA[k].ar;});
const effAr=n=>n.ar||DEFAR[n.op]||2;

/* ---------- 样式 ---------- */
const st=document.createElement('style');
st.textContent=`
.lc-op .claw{position:absolute;left:50%;transform:translateX(-50%);bottom:-9px;display:flex;align-items:center;gap:2px;background:#0d1224;border:1px solid rgba(124,156,255,.35);border-radius:9px;padding:0 3px;font-size:10px;color:var(--txt2);white-space:nowrap;z-index:6}
.lc-op .claw span{cursor:pointer;padding:0 3px;line-height:14px;color:var(--accent)}
.lc-op .claw span:hover{color:#fff}
.lc-op .claw b{min-width:12px;text-align:center;color:var(--txt)}
.refsrc-wrap{margin:0 0 12px;padding:9px 12px;border:1px solid var(--line2);border-radius:8px;background:rgba(109,140,255,.06);font-size:11px;color:var(--txt2)}
.refsrc-wrap>b{display:block;margin-bottom:6px;color:var(--accent2)}
.refsrc{display:flex;align-items:center;gap:9px;flex-wrap:wrap;padding:5px 0;border-top:1px solid var(--line);cursor:pointer}
.refsrc:hover{color:#fff}
.refsrc .rf-g{color:#6d8cff;font-weight:600}
.refsrc .rf-n{color:var(--txt)}
.refsrc .rf-v{color:var(--ok);font-variant-numeric:tabular-nums}
.refsrc .rf-c{color:var(--txt3);margin-left:auto}
.rep-card{margin:0 0 14px;padding:14px 16px;border:1px solid var(--line2);border-radius:10px;background:var(--panel)}
.rep-h{font-size:15px;font-weight:700;margin-bottom:8px}
.rep-h small{font-size:11px;color:var(--txt3);font-weight:400;margin-left:6px}
.rep-item{display:flex;align-items:center;gap:10px;padding:8px 10px;border:1px solid var(--line);border-radius:7px;margin-bottom:6px;cursor:pointer;background:rgba(255,255,255,.02)}
.rep-item:hover{border-color:var(--line2);background:rgba(109,140,255,.08)}
.rep-item .ri-name{font-weight:600;color:var(--txt)}
.rep-item .ri-val{color:var(--ok);font-variant-numeric:tabular-nums;font-size:14px}
.rep-item .ri-from{color:var(--txt3);margin-left:auto;font-size:11px}
`;
document.head.appendChild(st);

/* ==================================================================
   1) 计算引擎：包装 evalNode，支持 N 个爪子依次运算
   ================================================================== */
const _origEval=window.evalNode;
window.evalNode=function(node,page,scenario,memo){
  if(node&&node.type==='op'&&MULTI.has(node.op)&&effAr(node)>2){
    if(!memo)memo={};
    if(memo[node.id]!==undefined)return memo[node.id];
    try{
      const ins=(page.links||[]).filter(l=>l.to===node.id).sort((a,b)=>a.port-b.port);
      const vals=ins.map(l=>{const s=byId(page.nodes,l.from);return s?window.evalNode(s,page,scenario,memo):0;});
      if(vals.length>2){
        let acc=vals[0]||0;
        for(let i=1;i<vals.length;i++)acc=zipOp(node.op,acc,vals[i]);
        node._err=null;memo[node.id]=acc;return acc;
      }
    }catch(e){node._err=e.message;}
  }
  return _origEval.apply(this,arguments);
};
window.runNodes=function(page,scenario){
  if(!page)return;
  try{(page.calcFields||[]).forEach(cf=>{const n=byId(page.nodes,cf.nodeId);if(n)cf.result=window.evalNode(n,page,scenario,{});});}catch(e){}
  (page.nodes||[]).forEach(n=>{try{n._val=window.evalNode(n,page,scenario,{});}catch(e){n._val='ERR';n._err=e.message;}});
};
window.runAllCalcs=function(){
  (DB.scenarios||[]).forEach(s=>(s.pages||[]).forEach(p=>{p._cached=false;window.runNodes(p,s);}));
};

/* App.runCalc / setOutput 覆盖：走新引擎 + 框=页提示 */
App.runCalc=function(){
  const p=curPage(),s=curScenario();
  const opNodes=(p.nodes||[]).filter(n=>n.type==='op');
  if(!opNodes.length)return toast('请先加一个运算节点并连线','err');
  if(!p.calcFields)p.calcFields=[];
  let added=0;
  opNodes.forEach(n=>{
    if(!p.calcFields.some(c=>c.nodeId===n.id)){
      p.calcFields.push({id:uid('cf'),name:n.label||(DEFNM[n.op]||'结果'),nodeId:n.id});added++;
    }
  });
  window.runNodes(p,s);
  p._mode='table';snapshot();persist();renderAll();
  toast(added?`已生成 ${added} 个结果列 ✓（结果在这个框的表格里）`:'结果已更新 ✓');
};
App.setOutput=function(){
  const p=curPage(),n=(p.nodes||[]).find(x=>x._sel);if(!n)return;
  if(!p.calcFields)p.calcFields=[];
  p.calcFields.push({id:uid('cf'),name:n.label||(DEFNM[n.op]||'结果'),nodeId:n.id});
  snapshot();window.runNodes(p,curScenario());persist();renderAll();toast('已设为输出列');
};

/* ==================================================================
   2) 框=一页：建框时自动建一个绑定Sheet并切过去
   ================================================================== */
App.addGroup=function(){
  snapshot();const s=curScenario();if(!s)return;
  if(!s.groups)s.groups=[];
  const i=s.groups.length+1;
  const g={id:uid('g'),name:'Sheet '+i,x:40+((i-1)%3)*140,y:40+Math.floor((i-1)/3)*50,w:560,h:420,color:['#6d8cff','#3ddc97','#ffb84d','#ff8fb1','#4dd0e1'][(i-1)%5]};
  s.groups.push(g);
  const pg={id:uid('pg'),name:g.name,groupId:g.id,_mode:'node',sourceTableId:DB.pool[0]?.id||null,
    nodes:[],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0};
  s.pages.push(pg);
  DB.ui.pageId=pg.id;DB.ui.view='scenario';
  persist();renderAll();toast('已建「'+g.name+'」= 一页，直接在这里搭运算');
};

/* ==================================================================
   3) 可变爪子：包装 renderNodeEditor，端口按 n.ar 生成并加 ＋/− 控件
   ================================================================== */
const _origRNE=window.renderNodeEditor;
window.renderNodeEditor=function(p,s){
  let h=_origRNE(p,s)||'';
  (p.nodes||[]).filter(n=>n.type==='op').forEach(n=>{
    const ar=effAr(n);
    const re=new RegExp('<div class="port in" data-node="'+n.id+'"[^>]*></div>','g');
    let first=true;
    const np=Array.from({length:ar},(_,i)=>`<div class="port in" data-node="${n.id}" data-port="${i}" style="top:${ar===1?50:Math.round(20+i*(60/(ar-1)))}%" title="输入${i+1}"></div>`).join('');
    h=h.replace(re,()=>{if(first){first=false;return np;}return '';});
    const claw=`<div class="claw" onmousedown="event.stopPropagation()"><span onclick="event.stopPropagation();App.clawDelta('${n.id}',-1)" title="减少输入爪子">−</span><b>${ar}</b><span onclick="event.stopPropagation();App.clawDelta('${n.id}',1)" title="增加输入爪子">＋</span></div>`;
    h=h.replace(new RegExp('(<div class="lc-node lc-op[^>]*id="node_'+n.id+'"[^>]*>[\\s\\S]*?<div class="lc-op-sym">[^<]*</div>)'),'$1'+claw);
  });
  return h;
};
App.clawDelta=function(id,d){
  const p=curPage(),n=byId(p.nodes,id);if(!n||n.type!=='op')return;
  snapshot();
  const na=Math.max(1,Math.min(8,effAr(n)+d));
  n.ar=na;
  p.links=(p.links||[]).filter(l=>l.to!==id||l.port<na);
  persist();renderAll();
  try{drawLinks(p);}catch(e){}
  toast('输入爪子：'+na+' 个');
};

/* ==================================================================
   4) 跨框引用：结果表顶部带出被引用结果 + 来源标注（可跳转）
   ================================================================== */
// 分组聚合独立计算（不依赖 evalNode 各覆盖版本）：按分组列分桶，对数值列求和/均值/计数
function computeGroupRows(node){
  const t=byId(DB.pool,node.tableId);const rows=[];
  if(t&&t.records&&t.records.length){
    const m=new Map();
    t.records.forEach(r=>{
      const key=String(r.cells[node.groupFieldId]??'').trim()||'(空)';
      const raw=r.cells[node.valueFieldId];const n=Number(raw);const v=isNaN(n)?0:n;
      let e=m.get(key);if(!e){e={sum:0,count:0};m.set(key,e);}
      if(isFinite(v)){e.sum+=v;e.count++;}
    });
    m.forEach((e,key)=>rows.push({key,sum:Math.round(e.sum*1e4)/1e4,avg:e.count?Math.round(e.sum/e.count*1e4)/1e4:0,count:e.count}));
  }
  return rows;
}
const _origDT=window.renderDataTable;
window.renderDataTable=function(p,s){
  let h=_origDT(p,s)||'';
  // 分组对比：扫描页内 groupby 节点，渲染二维汇总表，前置在原表上方
  let gbBlock='';
  const gbNodes=(p.nodes||[]).filter(n=>n.type==='groupby');
  if(gbNodes.length){
    gbBlock=gbNodes.map(n=>{
      const t=byId(DB.pool,n.tableId);
      const gf=t&&byId(t.fields,n.groupFieldId),vf=t&&byId(t.fields,n.valueFieldId);
      const gName=gf?gf.name:'分组',vName=vf?vf.name:'数值';
      const aggName={sum:'求和',avg:'均值',count:'计数'}[n.agg||'sum'];
      const rows=computeGroupRows(n);n.groupRows=rows;
      let main=0;
      if(n.agg==='avg')main=rows.length?rows.reduce((a,r)=>a+r.avg,0)/rows.length:0;
      else if(n.agg==='count')main=rows.reduce((a,r)=>a+r.count,0);
      else main=rows.reduce((a,r)=>a+r.sum,0);
      n._val=Math.round(main*1e4)/1e4;
      const rowsHtml=rows.map(r=>`<tr><td>${esc(r.key)}</td><td class="numeric">${Math.round(r.sum*100)/100}</td><td class="numeric">${Math.round(r.avg*100)/100}</td><td class="numeric">${r.count}</td></tr>`).join('');
      return `<div class="card" style="margin-bottom:12px"><h3>📊 ${esc(n.label||'分组对比')} · 按${esc(gName)}分，${esc(vName)}${aggName}</h3>
        <div class="tbl-wrap"><table class="tbl"><thead><tr><th>${esc(gName)}</th><th>求和</th><th>均值</th><th>计数</th></tr></thead><tbody>${rowsHtml||'<tr><td colspan="4" style="color:var(--txt3)">暂无数据</td></tr>'}</tbody></table></div></div>`;
    }).join('');
  }
  const refs=(p.nodes||[]).filter(n=>n.type==='ref'&&n.refKind==='page');
  let block='';
  if(refs.length){
    const cards=refs.map(n=>{
      const sp=(DB.scenarios||[]).find(sc=>(sc.pages||[]).some(pg=>pg.id===n.refPageId));
      const pg=sp&&byId(sp.pages,n.refPageId);
      const cf=pg&&byId(pg.calcFields||[],n.refCalcId);
      const g=pg&&((sp.groups||[]).find(x=>x.id===pg.groupId));
      let val='—';
      try{const v=window.evalNode(n,p,s,{});val=Array.isArray(v)?v.slice(0,6).map(x=>Math.round(NN(x)*100)/100).join(', ')+(v.length>6?'…':''):Math.round(NN(v)*100)/100;}catch(e){}
      return `<div class="refsrc" onclick="App.jumpTo('${n.refPageId}')" title="点击跳转到来源框"><span class="rf-g">▭ ${esc(g?g.name:'?')}</span><span class="rf-n">${esc(n.label||'引用')}</span><span class="rf-v">= ${esc(String(val))}</span><span class="rf-c">来自 ${esc(pg?pg.name:'?')}/${esc(cf?cf.name:'?')} ↗</span></div>`;
    }).join('');
    block=`<div class="refsrc-wrap"><b>🔗 跨框引用（数据来自其它框，可追溯来源）</b>${cards}</div>`;
  }
  return gbBlock+block+h;
};
App.jumpTo=function(pid){
  const sp=(DB.scenarios||[]).find(sc=>(sc.pages||[]).some(pg=>pg.id===pid));
  if(!sp)return toast('来源不存在','err');
  DB.ui.scenarioId=sp.id;DB.ui.pageId=pid;DB.ui.view='scenario';
  const pg=byId(sp.pages,pid);if(pg)pg._mode='table';
  persist();renderAll();
};

/* ===== 特殊分析：分组对比（下拉一键自动布建到画布）===== */
App.specialAnalysis=function(kind){
  if(!kind)return;
  if(kind==='group')App.gcSetup();
};
App.gcSetup=function(){
  if(!DB.pool.length)return toast('先在数据池导入一张表','err');
  const t0=DB.pool[0];
  const tableOpts=DB.pool.map(t=>`<option value="${t.id}">${esc(t.name)}</option>`).join('');
  const firstFields=t0.fields.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
  openModal('🧪 特殊分析 · 分组对比',
    `<div class="field"><label>选择数据表</label><select id="gcTable" onchange="App.gcFillFields()">${tableOpts}</select></div>
     <div class="field"><label>分组列（按这列归类）</label><select id="gcGroup">${firstFields}</select></div>
     <div class="field"><label>数值列（对它聚合）</label><select id="gcValue">${firstFields}</select></div>
     <div class="field"><label>聚合方式</label><select id="gcAgg"><option value="sum">求和</option><option value="avg">均值</option><option value="count">计数</option></select></div>
     <div class="field"><label>结果名（可留空）</label><input id="gcLabel" placeholder="如：各城市价格汇总"></div>
     <div class="hint">生成后自动新建一个大节点（框）= Sheet，把分组对比逻辑布进画布，运行即出对比表。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.buildGroupCompare()">生成</button>`);
};
App.gcFillFields=function(){
  const tid=(document.getElementById('gcTable')||{}).value;const t=byId(DB.pool,tid);if(!t)return;
  const opts=t.fields.map(f=>`<option value="${f.id}">${esc(f.name)}</option>`).join('');
  const g=document.getElementById('gcGroup'),v=document.getElementById('gcValue');
  if(g)g.innerHTML=opts;if(v)v.innerHTML=opts;
};
App.buildGroupCompare=function(){
  const tid=(document.getElementById('gcTable')||{}).value,gid=(document.getElementById('gcGroup')||{}).value,vid=(document.getElementById('gcValue')||{}).value;
  const agg=(document.getElementById('gcAgg')||{}).value,label=((document.getElementById('gcLabel')||{}).value||'').trim();
  const t=byId(DB.pool,tid);if(!t)return toast('请选择数据表','err');
  if(!gid||!vid)return toast('请选分组列和数值列','err');
  snapshot();
  const s=curScenario();if(!s)return;
  const i=(s.groups||[]).length+1;
  const gname=label||('分组对比 '+i);
  const g={id:uid('g'),name:gname,x:40,y:40,w:560,h:420,color:['#6d8cff','#3ddc97','#ffb84d','#ff8fb1','#4dd0e1'][(i-1)%5]};
  const gn={id:uid('n'),type:'groupby',x:140,y:150,tableId:tid,groupFieldId:gid,valueFieldId:vid,agg,label:gname};
  const pg={id:uid('pg'),name:gname,groupId:g.id,sourceTableId:tid,nodes:[gn],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0,_mode:'table'};
  s.groups.push(g);s.pages.push(pg);
  try{window.runNodes(pg,s);}catch(e){}
  gn.groupRows=computeGroupRows(gn);
  let main=0;
  if(agg==='avg')main=gn.groupRows.length?gn.groupRows.reduce((a,r)=>a+r.avg,0)/gn.groupRows.length:0;
  else if(agg==='count')main=gn.groupRows.reduce((a,r)=>a+r.count,0);
  else main=gn.groupRows.reduce((a,r)=>a+r.sum,0);
  gn._val=Math.round(main*1e4)/1e4;
  DB.ui.scenarioId=s.id;DB.ui.pageId=pg.id;DB.ui.view='scenario';pg._mode='table';
  closeModal();
  persist();renderAll();toast('已生成分组对比：'+gname);
};

/* ==================================================================
   5) 结果汇报页：汇总各框最终结果，可跳转
   ================================================================== */
App.goReport=function(){DB.ui.view='report';persist();renderAll();};
window.renderReport=function(){
  const s=curScenario();
  $('wsHead').innerHTML='<div class="ws-title"><span class="emoji">📊</span>结果汇报</div><div class="ws-actions"><button class="btn sm" onclick="App.exportReportCSV()">⬇ 导出汇总 CSV</button></div>';
  let h=`<div style="padding:2px"><div class="desc" style="margin-bottom:14px">把每个框（=一页 Sheet）算出的最终结果汇总在这里，标明来自哪个框。点任意一行跳回该框查看细节。</div>`;
  if(!s||!(s.groups||[]).length){
    h+=`<div class="card"><div class="empty"><div class="icon">▭</div><h3>还没有框</h3><p>先去某个分析场景建一个大节点（框），搭好运算并点"运行计算"，结果就会出现在这里。</p></div></div>`;
  }else{
    (s.groups||[]).forEach(g=>{
      const pages=(s.pages||[]).filter(pg=>pg.groupId===g.id);
      const outs=[];
      pages.forEach(pg=>{
        (pg.calcFields||[]).filter(c=>!c.hidden).forEach(c=>outs.push({pg,c}));
        (pg.nodes||[]).filter(n=>n.type==='groupby').forEach(gn=>{
          const rows=computeGroupRows(gn);gn.groupRows=rows;
          let main=0;
          if(gn.agg==='avg')main=rows.length?rows.reduce((a,r)=>a+r.avg,0)/rows.length:0;
          else if(gn.agg==='count')main=rows.reduce((a,r)=>a+r.count,0);
          else main=rows.reduce((a,r)=>a+r.sum,0);
          gn._val=Math.round(main*1e4)/1e4;
          outs.push({pg,c:{name:gn.label||'分组对比',result:gn._val}});
        });
      });
      h+=`<div class="rep-card" style="border-color:${g.color}66"><div class="rep-h" style="color:${g.color}">▭ ${esc(g.name)} <small>${pages.length} 页 · ${outs.length} 个结果</small></div>`;
      if(!outs.length)h+=`<div class="hint">这个框还没有结果，进框里搭运算并点"运行计算"。</div>`;
      else outs.forEach(({pg,c})=>{
        let v=c.result;
        const disp=Array.isArray(v)?v.slice(0,5).map(x=>Math.round(NN(x)*100)/100).join(', ')+(v.length>5?'…':''):(typeof v==='number'?Math.round(v*100)/100:(v??''));
        h+=`<div class="rep-item" onclick="App.jumpTo('${pg.id}')"><span class="ri-name">${esc(c.name)}</span><span class="ri-val">${esc(String(disp))}</span><span class="ri-from">来自 ${esc(pg.name)} ↗</span></div>`;
      });
      h+=`</div>`;
    });
  }
  h+=`</div>`;
  $('wsBody').innerHTML=h;
  return '';
};
App.exportReportCSV=function(){
  const s=curScenario();if(!s)return toast('没有场景','err');
  let csv='框,Sheet,结果名,值\n';
  (s.groups||[]).forEach(g=>(s.pages||[]).filter(pg=>pg.groupId===g.id).forEach(pg=>(pg.calcFields||[]).filter(c=>!c.hidden).forEach(c=>{
    let v=c.result;const disp=Array.isArray(v)?v.slice(0,20).map(x=>Math.round(NN(x)*100)/100).join(' '):(typeof v==='number'?Math.round(v*100)/100:(v??''));
    csv+=[g.name,pg.name,c.name,disp].map(x=>'"'+String(x).replace(/"/g,'""')+'"').join(',')+'\n';
  })));
  if(typeof DL==='function')DL('结果汇报_'+new Date().toISOString().slice(0,10)+'.csv','\ufeff'+csv);
  else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['\ufeff'+csv],{type:'text/csv'}));a.download='结果汇报.csv';a.click();}
  toast('已导出汇总 CSV');
};

App.mergeWizard=function(){
  if((DB.pool||[]).length<2)return toast('数据池里至少需要两张表','err');
  const checks=DB.pool.map(t=>`<label style="display:block;padding:5px 0;font-weight:400"><input type="checkbox" class="mck" value="${t.id}" checked style="width:auto"> ${esc(t.name)} （${t.records.length} 行，${t.fields.length} 列）</label>`).join('');
  openModal('多表拼接去重',
    `<div class="desc">勾选要拼接的表（至少 2 张）。按<b>同名列</b>对齐，整行完全相同的只留第一条。</div>
     <div style="max-height:240px;overflow:auto;border:1px solid var(--line);border-radius:8px;padding:8px;margin-top:8px">${checks}</div>
     <div class="field" style="margin-top:10px"><label>新表名称</label><input id="mgName" value="拼接表_${new Date().toISOString().slice(0,10)}"></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.doMerge()">拼接并去重</button>`);
};
App.doMerge=function(){
  const ids=Array.from(document.querySelectorAll('.mck:checked')).map(x=>x.value);
  if(ids.length<2)return toast('至少勾选两张表','err');
  const tabs=ids.map(id=>byId(DB.pool,id)).filter(Boolean);
  const names=[],ftype={},conflicts=[];
  tabs.forEach(t=>t.fields.forEach(f=>{
    const cur=ftype[f.name];
    if(cur===undefined){ftype[f.name]=f.type||'text';names.push(f.name);}
    /* B15：同名列类型冲突（一张 number 一张 text）任一为 number 即 number，并记录标注 */
    else if(cur!==(f.type||'text')){ftype[f.name]='number';if(!conflicts.includes(f.name))conflicts.push(f.name);}
  }));
  const fields=names.map((nm,i)=>({id:'f'+i,name:nm,type:ftype[nm]||'text'}));
  const seen=new Set(),records=[];let dup=0;
  tabs.forEach(t=>{
    t.records.forEach(r=>{
      const cells={};
      names.forEach((nm,i)=>{const src=t.fields.find(f=>f.name===nm);cells[fields[i].id]=src?(r.cells[src.id]??''):'';});
      const key=JSON.stringify(fields.map(f=>String(cells[f.id]??'')));
      if(seen.has(key)){dup++;return;}
      seen.add(key);records.push({id:uid('r'),cells});
    });
  });
  snapshot();
  const nt={id:uid('t'),name:($('mgName').value||'拼接表').trim(),emoji:'🧩',fields,records,_merged:ids.length,_typeConflict:conflicts};
  DB.pool.push(nt);
  DB.ui.view='pool';DB.ui.tableId=nt.id;
  persist();closeModal();renderAll();
  toast('拼接完成：'+records.length+' 行（去重 '+dup+' 行）'+(conflicts.length?'；类型冲突列已按数值处理：'+conflicts.join('、'):''));
  try{window._DW_EXT.AUDIT('多表拼接','合成 '+records.length+' 行，去重复 '+dup+' 行');}catch(e){}
};

/* ==================================================================
   7) 视图路由 + 侧栏入口（追加最外层包装）
   ================================================================== */
const _prevWS13=window.renderWS;
window.renderWS=function(){
  if(DB.ui.view==='report')return window.renderReport();
  const r=_prevWS13&&_prevWS13();
  /* 拼接统一走「清洗方案」，旧的一次性拼接卡片已下线 */
  return r;
};

/* 命令面板加入口 */
try{
  if(typeof window.cmdRegister==='function'){
    window.cmdRegister('📊','结果汇报','汇总各框最终结果',()=>App.goReport(),'report');
  }
}catch(e){}

persist();
try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 14：加权平均（wavg）体验优化
   - 端口 title 标注「数值 / 权重」
   - 节点上给两个输入口标小字 v / w
   - wavg 固定两路，隐藏加减爪子控件
   ================================================================== */
(()=>{ try{
'use strict';
const _rne4=window.renderNodeEditor;
window.renderNodeEditor=function(p,s){
  let h=_rne4(p,s)||'';
  (p.nodes||[]).filter(n=>n.type==='op'&&n.op==='wavg').forEach(n=>{
    // 端口 title 改成数值/权重
    h=h.replace(new RegExp('(<div class="port in" data-node="'+n.id+'" data-port="0")[^>]*title="输入1"'),
      '$1 style="top:20%" title="数值序列 v"');
    h=h.replace(new RegExp('(<div class="port in" data-node="'+n.id+'" data-port="1")[^>]*title="输入2"'),
      '$1 style="top:80%" title="权重序列 w"');
    // 隐藏该节点的爪子加减控件（wavg 固定两路）
    const nodeRe=new RegExp('(<div class="lc-node lc-op[^>]*id="node_'+n.id+'"[^>]*>[\\s\\S]*?)(<div class="claw"[\\s\\S]*?</div>)');
    h=h.replace(nodeRe,'$1');
    // 在符号下方注入 v/w 提示小字（放在 lc-op-name 之前）
    const symRe=new RegExp('(id="node_'+n.id+'"[^>]*>[\\s\\S]*?<div class="lc-op-sym">[^<]*</div>)');
    h=h.replace(symRe,'$1<div class="wavg-pio"><span>v</span><span>w</span></div>');
  });
  return h;
};

// 样式
const st14=document.createElement('style');
st14.textContent=`
.lc-op .wavg-pio{position:absolute;left:-16px;top:14px;height:60%;display:flex;flex-direction:column;justify-content:space-between;font-size:9px;color:#7fe3c0;pointer-events:none}
.lc-op .wavg-pio span{line-height:1}
`;
document.head.appendChild(st14);
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 15：讲解模式 + 数据流动动画
   - 画布工具栏加「▶ 讲解」按钮
   - 按拓扑顺序逐步演示：高亮节点 + 连线光点流动 + 气泡显示中间结果
   - 自动播放 / 上一步 / 下一步 / 暂停 / 重播 / Esc 退出
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const EX=window._EXPLAIN={
  on:false, steps:[], idx:-1, timer:null, speed:1400,
  p:null
};

/* ---- 工具：按依赖深度给节点排序（复用 autoArrange 的思路，不改数据） ---- */
function topoSteps(p){
  const nodes=p.nodes||[],links=p.links||[],depth={};
  const dOf=(id,seen)=>{
    if(depth[id]!==undefined)return depth[id];
    if(seen[id])return 0;
    const ins=links.filter(l=>l.to===id);
    const d=ins.length?1+Math.max.apply(null,ins.map(l=>dOf(l.from,Object.assign({},seen,{[id]:1})))):0;
    depth[id]=d;return d;
  };
  nodes.forEach(n=>dOf(n.id,{}));
  return nodes.slice().sort((a,b)=>(depth[a.id]-depth[b.id])||(nodes.indexOf(a)-nodes.indexOf(b)))
    .map(n=>({node:n, depth:depth[n.id], ins:links.filter(l=>l.to===n.id)}));
}
function fmtVal(v){
  if(v===undefined||v===null)return '—';
  if(Array.isArray(v)){
    const s=v.slice(0,6).map(x=>Array.isArray(x)?'['+x.map(y=>Math.round(y*100)/100).join(',')+']':(Math.round(x*100)/100)).join(', ');
    return '['+s+(v.length>6?' …':'')+']';
  }
  return String(Math.round(v*100)/100);
}
function nodeName(n){
  if(n.label)return n.label;
  if(n.type==='op'){const m=(window.OPMETA||{})[n.op];return (m&&m.nm)||'运算'+n.op;}
  return {column:'数据列',table:'整表',param:'参数',const:'数值',ref:'引用'}[n.type]||'节点';
}

/* ---- 覆盖层 UI（浮在画布上，不进 DOM 树渲染流程） ---- */
function ensureOverlay(){
  let ov=$('explainOverlay');
  if(ov)return ov;
  ov=document.createElement('div');ov.id='explainOverlay';
  ov.style.cssText='position:fixed;inset:0;z-index:9999;pointer-events:none;display:none';
  ov.innerHTML=`
    <div id="exDim" style="position:absolute;inset:0;background:rgba(4,7,18,.55)"></div>
    <div id="exBubble" style="position:absolute;display:none;pointer-events:none;max-width:280px;padding:10px 13px;border-radius:10px;background:linear-gradient(135deg,#151d38,#0e1428);border:1px solid #5a7cff88;box-shadow:0 10px 34px #0009;color:#e8eeff;font-size:12px;line-height:1.5">
      <div id="exBTitle" style="font-weight:700;color:#8fa8ff;margin-bottom:4px"></div>
      <div id="exBDesc" style="color:#c7d2ee"></div>
      <div id="exBVal" style="margin-top:6px;color:#5ee0a8;font-weight:700;font-variant-numeric:tabular-nums"></div>
    </div>
    <div id="exBar" style="position:absolute;left:50%;bottom:34px;transform:translateX(-50%);pointer-events:auto;display:flex;align-items:center;gap:8px;padding:9px 12px;border-radius:14px;background:rgba(14,20,40,.96);border:1px solid #5a7cff66;box-shadow:0 12px 40px #000a">
      <span id="exStep" style="font-size:11px;color:#8fa8ff;min-width:52px;text-align:center"></span>
      <button class="btn sm" onclick="App.exPrev()" title="上一步">⏮</button>
      <button class="btn primary sm" id="exPlayBtn" onclick="App.exTogglePlay()" title="播放/暂停">⏸</button>
      <button class="btn sm" onclick="App.exNext()" title="下一步">⏭</button>
      <select id="exSpeed" onchange="App.exSpeed(this.value)" style="padding:4px 6px;border-radius:6px;background:#0d1224;border:1px solid #33406a;color:#c7d2ee;font-size:11px">
        <option value="2000">慢</option><option value="1400" selected>中</option><option value="700">快</option>
      </select>
      <button class="btn sm" onclick="App.exRestart()" title="从头重播">↻ 重播</button>
      <button class="btn sm" onclick="App.exStop()" title="退出讲解">✕ 退出</button>
    </div>`;
  document.body.appendChild(ov);
  return ov;
}

/* ---- 连线光点：沿 path 流动 ---- */
function flowLine(lid){
  const path=document.querySelector('#nodeSvg .link-wire[data-lid="'+lid+'"]');
  if(!path||!path.getTotalLength)return;
  try{
    const len=path.getTotalLength();
    const dot=document.createElementNS('http://www.w3.org/2000/svg','circle');
    dot.setAttribute('r','4.5');dot.setAttribute('fill','#6ef2b0');
    dot.setAttribute('filter','drop-shadow(0 0 5px #6ef2b0)');
    dot.setAttribute('pointer-events','none');
    document.getElementById('nodeSvg').appendChild(dot);
    const dur=Math.min(900,Math.max(350,len*1.2)),t0=performance.now();
    (function tick(now){
      const k=Math.min(1,(now-t0)/dur);
      const pt=path.getPointAtLength(len*k);
      dot.setAttribute('cx',pt.x);dot.setAttribute('cy',pt.y);
      dot.setAttribute('opacity',String(1-Math.max(0,(k-0.8)/0.2)));
      if(k<1)requestAnimationFrame(tick);else dot.remove();
    })(t0);
  }catch(e){}
}

/* ---- 高亮当前节点 + 连线，显示气泡 ---- */
function renderStep(){
  const ex=window._EXPLAIN;
  document.querySelectorAll('.lc-node.ex-hi').forEach(e=>e.classList.remove('ex-hi'));
  document.querySelectorAll('#nodeSvg .link-wire.ex-flow').forEach(e=>e.classList.remove('ex-flow'));
  if(ex.idx<0||ex.idx>=ex.steps.length)return;
  const st=ex.steps[ex.idx],n=st.node;
  const el=document.getElementById('node_'+n.id);
  if(el){
    el.classList.add('ex-hi');
    const r=el.getBoundingClientRect();
    const bub=$('exBubble');
    bub.style.display='block';
    bub.style.left=Math.min(window.innerWidth-300,Math.max(8,r.right+14))+'px';
    bub.style.top=Math.max(8,r.top)+'px';
    $('exBTitle').textContent=(ex.idx+1)+'/'+ex.steps.length+' · '+nodeName(n);
    $('exBDesc').textContent=descOf(n,st);
    $('exBVal').textContent='结果 = '+fmtVal(n._val);
  }
  $('exStep').textContent=(ex.idx+1)+' / '+ex.steps.length;
  // 流入连线流动
  st.ins.forEach(l=>flowLine(l.id));
  document.querySelectorAll('#nodeSvg .link-wire').forEach(path=>{
    if(st.ins.some(l=>l.id===path.getAttribute('data-lid')))path.classList.add('ex-flow');
  });
}
function descOf(n,st){
  const p=window._EXPLAIN.p;
  if(n.type==='op'){
    const m=(window.OPMETA||{})[n.op]||{};
    const srcs=st.ins.map(l=>{const s=(p.nodes||[]).find(x=>x.id===l.from);return s?nodeName(s):'?';});
    return (m.nm||'运算')+(srcs.length?'：把 '+srcs.join('、')+' 算进来':'');
  }
  if(n.type==='const')return '固定数值 '+n.value;
  if(n.type==='column'||n.type==='table')return '从数据表取出这一列/表的值';
  if(n.type==='param')return '从参数中心取值';
  if(n.type==='ref')return '引用其它页/表的结果';
  return '';
}

/* ---- 播放控制 ---- */
function schedule(){
  const ex=window._EXPLAIN;
  clearTimeout(ex.timer);
  if(!ex.on||ex.idx>=ex.steps.length-1)return;
  ex.timer=setTimeout(()=>{ex.idx++;renderStep();schedule();},ex.speed);
}
App.exStart=function(){
  const p=curPage();
  if(!p||!(p.nodes||[]).length)return toast('先搭了节点再讲解','err');
  // 先算一遍，拿到每一步中间结果
  try{window.runNodes(p,curScenario());}catch(e){}
  const ex=window._EXPLAIN;
  ex.on=true;ex.p=p;ex.steps=topoSteps(p);ex.idx=0;
  const ov=ensureOverlay();ov.style.display='block';
  $('exPlayBtn').textContent='⏸';
  renderStep();schedule();
};
App.exNext=function(){const ex=window._EXPLAIN;if(!ex.on)return;ex.idx=Math.min(ex.steps.length-1,ex.idx+1);renderStep();schedule();};
App.exPrev=function(){const ex=window._EXPLAIN;if(!ex.on)return;ex.idx=Math.max(0,ex.idx-1);renderStep();schedule();};
App.exTogglePlay=function(){
  const ex=window._EXPLAIN;if(!ex.on)return;
  if(ex.timer){clearTimeout(ex.timer);ex.timer=null;$('exPlayBtn').textContent='▶';}
  else{$('exPlayBtn').textContent='⏸';schedule();}
};
App.exRestart=function(){const ex=window._EXPLAIN;if(!ex.on)return;ex.idx=0;renderStep();schedule();};
App.exSpeed=function(v){const ex=window._EXPLAIN;ex.speed=Number(v)||1400;schedule();};
App.exStop=function(){
  const ex=window._EXPLAIN;clearTimeout(ex.timer);ex.on=false;ex.timer=null;
  const ov=$('explainOverlay');if(ov)ov.style.display='none';
  document.querySelectorAll('.lc-node.ex-hi').forEach(e=>e.classList.remove('ex-hi'));
  document.querySelectorAll('#nodeSvg .link-wire.ex-flow').forEach(e=>e.classList.remove('ex-flow'));
};
// Esc 退出
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&window._EXPLAIN&&window._EXPLAIN.on){App.exStop();}});

/* ---- 注入讲解按钮 + 样式 ---- */
const st15=document.createElement('style');
st15.textContent=`
.lc-node.ex-hi{outline:2px solid #6ef2b0!important;box-shadow:0 0 0 4px #6ef2b044,0 0 26px #6ef2b077!important;z-index:50!important;transform:scale(1.06);transition:transform .18s}
#nodeSvg .link-wire.ex-flow{stroke:#6ef2b0!important;stroke-width:3.5!important;filter:drop-shadow(0 0 4px #6ef2b0)}
`;
document.head.appendChild(st15);

const _rne5=window.renderNodeEditor;
window.renderNodeEditor=function(p,s){
  let h=_rne5(p,s)||'';
  const btn=`<button class="btn sm" style="background:linear-gradient(135deg,#2a7d5c,#1f5e8f);color:#eafff6;border-color:#3fae82" onclick="App.exStart()" title="逐步演示计算过程：高亮节点+数据流动+中间结果">▶ 讲解</button>`;
  // 插到「运行计算」按钮后
  h=h.replace(/(<button class="btn primary sm" onclick="App\.runCalc\(\)">▶ 运行计算<\/button>)/,'$1'+btn);
  return h;
};

/* 命令面板加入口 */
try{if(typeof window.cmdRegister==='function')window.cmdRegister('▶','讲解计算过程','逐步演示画布计算',()=>{if(curPage()&&curPage()._mode==='node')App.exStart();else toast('先切到画布视图','err');},'explain');}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 16：修复连线删不掉（真实鼠标右键命中）
   根因：svg 层 pointer-events:none，连线 path 继承 none，右键穿透到节点DIV
   修法：每条线加透明加粗命中层 .link-hit（pointer-events:stroke），承载右键
   ================================================================== */
(()=>{ try{
'use strict';

/* 覆盖 drawLinks：原样画线 + 追加透明命中层 */
const _drawOld=window.drawLinks;
window.drawLinks=function(p){
  try{_drawOld(p);}catch(e){}
  const svg=document.getElementById('nodeSvg');if(!svg)return;
  // 在 svg 内追加命中层（原 drawLinks 用 innerHTML 重建，这里在其后 append）
  let hit='';
  (p.links||[]).forEach(l=>{
    const from=document.querySelector(`.port.out[data-node="${l.from}"]`);
    const to=document.querySelector(`.port.in[data-node="${l.to}"][data-port="${l.port}"]`);
    if(!from||!to)return;
    const wire=svg.querySelector(`.link-wire[data-lid="${l.id}"]`);
    if(!wire)return;
    const d=wire.getAttribute('d');
    // 透明加粗命中线：stroke 透明但可点击，pointer-events:stroke
    hit+=`<path class="link-hit" data-lid="${l.id}" d="${d}" fill="none" stroke="transparent" stroke-width="14" style="pointer-events:stroke;cursor:pointer"><title>右键删除这条连线</title></path>`;
  });
  svg.insertAdjacentHTML('beforeend',hit);
};

/* 覆盖右键处理：识别命中层（capture 阶段，防止被其它监听拦截） */
const onCtx=function(e){
  const hit=e.target&&e.target.closest&&e.target.closest('.link-hit');
  if(hit){
    e.preventDefault();e.stopPropagation();
    try{App.delLink(hit.getAttribute('data-lid'));}catch(err){}
  }
};
document.addEventListener('contextmenu',onCtx,true);

/* 样式：命中层悬停时给原线一点反馈 */
const st=document.createElement('style');
st.textContent=`
#nodeSvg .link-hit:hover{stroke:rgba(110,242,176,.18)}
`;
document.head.appendChild(st);

/* 首次绘制后刷新一次命中层 */
setTimeout(()=>{try{const p=curPage();if(p&&p._mode==='node')window.drawLinks(p);}catch(e){}},50);
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 17：框↔页对应 / 小节点归属框 / 框输出触角（框结果连运算节点）
   - 纯追加覆盖，不改前面已验证的底层逻辑
   - 框输出：from="g_<gid>"，按下游公式需要返回（单列原值 / 多列数组）
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const _curS=()=> (typeof curScenario==='function'?curScenario():null);
const _curP=()=> (typeof curPage==='function'?curPage():null);
const GVISITING={};

/* ---- 1) 框的结果值：单列→原值，多列→数组（聚合会 flat，算术会 zip） ---- */
function groupOut(gid, memo){
  const ck='__go_'+gid;
  if(memo&&memo[ck]!==undefined)return memo[ck];
  if(GVISITING[gid])return 0;
  GVISITING[gid]=1;
  let out=0;
  try{
    const s=_curS();
    if(s){
      const pages=(s.pages||[]).filter(pg=>pg.groupId===gid);
      const vals=[];
      pages.forEach(pg=>{
        (pg.calcFields||[]).filter(c=>!c.hidden).forEach(c=>{
          const n=byId(pg.nodes||[],c.nodeId);
          let v;
          try{ v=n?window.evalNode(n,pg,s,memo):c.result; }catch(e){ v=c.result; }
          vals.push(v===undefined?0:v);
        });
      });
      if(vals.length===1)out=vals[0];
      else if(vals.length>1)out=vals.slice();
    }
    if(memo)memo[ck]=out;
  }catch(e){}
  finally{delete GVISITING[gid];}
  return out;
}
window.groupOut=groupOut;

/* ---- 2) 注入虚拟节点：让底层 byId(page.nodes,l.from) 能找到框输出 ---- */
function injectGroupNodes(p){
  if(!p||!p.links||!p.nodes)return;
  const needed={};
  (p.links||[]).forEach(l=>{if(typeof l.from==='string'&&l.from.indexOf('g_')===0)needed[l.from]=1;});
  let changed=false;
  for(let i=p.nodes.length-1;i>=0;i--){
    const n=p.nodes[i];
    if(n&&n._virtual&&!needed[n.id]){p.nodes.splice(i,1);changed=true;}
  }
  Object.keys(needed).forEach(id=>{
    if(!p.nodes.some(n=>n.id===id)){
      p.nodes.push({id:id,type:'__gout',gid:id.slice(2),_virtual:true,shape:'scalar'});
      changed=true;
    }
  });
  return changed;
}

/* ---- 3) evalNode 最外层包装：拦截框输出虚拟节点 ---- */
const _prevEval17=window.evalNode;
window.evalNode=function(node,page,scenario,memo){
  if(node&&node.type==='__gout')return groupOut(node.gid,memo);
  if(page)injectGroupNodes(page);
  return _prevEval17.apply(this,arguments);
};

/* ---- 4) renderNodeEditor 最外层包装：过滤虚拟节点 + 框视觉增强 ---- */
const _prevRNE17=window.renderNodeEditor;
window.renderNodeEditor=function(p,s){
  if(!p||!s)return _prevRNE17.apply(this,arguments);
  const saved=p.nodes?p.nodes.slice():[];
  try{
    if(p.nodes)for(let i=p.nodes.length-1;i>=0;i--)if(p.nodes[i]&&p.nodes[i]._virtual)p.nodes.splice(i,1);
    let h=_prevRNE17(p,s)||'';
    const curGid=p.groupId||'';
    (s.groups||[]).forEach(g=>{
      const isCur=(g.id===curGid);
      // 当前框高亮
      h=h.replace('<div class="lc-group" id="grp_'+g.id+'"',
                  '<div class="lc-group'+(isCur?' active':'')+'" id="grp_'+g.id+'"');
      // 当前页标记（插在页数标签前）
      if(isCur){
        const re=new RegExp('(<div class="lc-group active" id="grp_'+g.id+'"[\\s\\S]*?<span class="lc-gpages">)');
        h=h.replace(re,'$1<span class="lc-curtag">● 当前页</span>');
      }
      // 输出触角（放在 tabs 前，绝对定位到框右侧）
      const re2=new RegExp('(<div class="lc-group[^"]*" id="grp_'+g.id+'"[\\s\\S]*?)(<div class="lc-group-tabs">)');
      h=h.replace(re2,'$1<div class="port out gport" data-node="g_'+g.id+'" data-port="out" title="框「'+esc(g.name)+'」的输出：拖到运算节点。单列传值，多列传数组，下游公式按需取用"><span>出</span></div>$2');
    });
    // 节点归属角标（框色小标）
    (p.nodes||[]).forEach(n=>{
      if(n._virtual||!n.groupId)return;
      const g=byId(s.groups,n.groupId);
      if(!g)return;
      h=h.replace(new RegExp('(id="node_'+n.id+'"[^>]*>)'),
                  '$1<span class="ngtag" style="background:'+g.color+'" title="属于框：'+esc(g.name)+'">▭</span>');
    });
    return h;
  }finally{
    if(p.nodes){p.nodes.length=0;saved.forEach(n=>p.nodes.push(n));}
  }
};

/* ---- 5) 拖框：框内节点一起移动 ---- */
App.groupDragStart=function(e,id){
  if(e.target.closest('.lc-gact')||e.target.closest('.lc-gname')||e.target.closest('.lc-gtab')||e.target.closest('.gport'))return;
  const s=_curS(),p=_curP(),g=byId((s&&s.groups)||[],id);if(!g)return;
  const kids=((p&&p.nodes)||[]).filter(n=>n.groupId===id&&!n._virtual).map(n=>({n:n,x:n.x,y:n.y}));
  const sx=e.clientX,sy=e.clientY,ox=g.x,oy=g.y,el=$('grp_'+id);
  const move=ev=>{
    const dx=ev.clientX-sx,dy=ev.clientY-sy;
    g.x=Math.max(0,ox+dx);g.y=Math.max(0,oy+dy);
    if(el){el.style.left=g.x+'px';el.style.top=g.y+'px';}
    kids.forEach(k=>{
      k.n.x=Math.max(0,k.x+dx);k.n.y=Math.max(0,k.y+dy);
      const ne=$('node_'+k.n.id);
      if(ne){ne.style.left=k.n.x+'px';ne.style.top=k.n.y+'px';}
    });
    try{drawLinks(p);}catch(err){}
  };
  const up=()=>{document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);persist();};
  document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
};

/* ---- 6) 新建节点：归入当前框并落在框内 ---- */
const _prevAdd17=App.addNode;
App.addNode=function(type){
  _prevAdd17.apply(this,arguments);
  const p=_curP(),s=_curS();if(!p||!p.nodes||!s)return;
  const n=p.nodes[p.nodes.length-1];
  if(!n||n._virtual)return;
  const g=p.groupId?byId(s.groups,p.groupId):null;
  if(g){
    n.groupId=g.id;
    const inBox=(p.nodes||[]).filter(x=>x!==n&&!x._virtual&&x.groupId===g.id).length;
    n.x=g.x+30+(inBox%4)*140;
    n.y=g.y+52+Math.floor(inBox/4)*120;
  }else n.groupId='';
  persist();renderAll();
};

/* ---- 7) 拖节点：松手归入框 + 反馈；拖框内节点跟随 ---- */
App.nodeDragStart=function(e,id){
  if(e.target.closest('.port')||e.target.closest('.lc-n-name')||e.target.closest('.lc-op-name')||e.target.closest('.lc-n-x'))return;
  const s=_curS(),p=_curP(),n=byId((p&&p.nodes)||[],id);if(!n||n._virtual)return;
  p.nodes.forEach(x=>x._sel=false);n._sel=true;
  const sx=e.clientX,sy=e.clientY,ox=n.x,oy=n.y,el=$('node_'+id);
  document.querySelectorAll('.lc-node').forEach(x=>x.classList.remove('sel'));
  if(el)el.classList.add('sel');
  const move=ev=>{
    n.x=Math.max(0,ox+ev.clientX-sx);n.y=Math.max(0,oy+ev.clientY-sy);
    if(el){el.style.left=n.x+'px';el.style.top=n.y+'px';}
    try{drawLinks(p);}catch(err){}
  };
  const up=()=>{
    document.removeEventListener('mousemove',move);document.removeEventListener('mouseup',up);
    const cx=n.x+40,cy=n.y+20;let gid='';
    ((s&&s.groups)||[]).forEach(g=>{if(cx>=g.x&&cx<=g.x+g.w&&cy>=g.y&&cy<=g.y+g.h)gid=g.id;});
    n.groupId=gid;
    if(gid){const ge=$('grp_'+gid);if(ge){ge.classList.add('dropflash');setTimeout(()=>ge.classList.remove('dropflash'),600);}}
    persist();renderAll();
  };
  document.addEventListener('mousemove',move);document.addEventListener('mouseup',up);
};

/* ---- 8) 样式 ---- */
const st17=document.createElement('style');
st17.textContent=`
.lc-group.active{border-style:solid!important;border-width:2px!important;box-shadow:0 0 0 1px currentColor,inset 0 0 60px rgba(124,156,255,.10),0 0 30px rgba(124,156,255,.15)}
.lc-curtag{font-size:10px;color:#5ee0a8;font-weight:700;margin-left:4px}
.lc-group .gport{position:absolute!important;right:-11px!important;top:50%!important;transform:translateY(-50%);width:20px;height:20px;border-radius:50%;background:linear-gradient(135deg,#2a7d5c,#1f5e8f);border:2px solid #6ef2b0;box-shadow:0 0 12px rgba(110,242,176,.55);z-index:6;display:flex;align-items:center;justify-content:center;cursor:crosshair}
.lc-group .gport span{font-size:9px;color:#eafff6;font-weight:700;pointer-events:none}
.lc-group .gport:hover{box-shadow:0 0 18px rgba(110,242,176,.95);transform:translateY(-50%) scale(1.12)}
.ngtag{position:absolute;top:-6px;right:-6px;width:13px;height:13px;border-radius:4px;font-size:9px;line-height:13px;text-align:center;color:#fff;z-index:6;pointer-events:none;box-shadow:0 1px 4px #0008}
.lc-group.dropflash{animation:gdrop .6s ease}
@keyframes gdrop{0%,100%{box-shadow:inset 0 0 40px rgba(124,156,255,.04)}50%{box-shadow:inset 0 0 60px rgba(110,242,176,.5),0 0 30px rgba(110,242,176,.6)}}
`;
document.head.appendChild(st17);

/* ---- 9) 首次注入 + 绘制 ---- */
setTimeout(()=>{
  try{const p=curPage();if(p&&p._mode==='node'){injectGroupNodes(p);drawLinks(p);}}catch(e){}
},90);
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 18：逻辑画布独立成页 + Sheet回归纯表格
   - 侧栏"结果汇报"下新增"逻辑画布"入口（view=canvas，仅当前场景的框）
   - 画布：所有框一屏可见，点框头聚焦→只编辑聚焦框，其他框显示结果摘要
   - Sheet：强制纯表格，去掉"搭节点/看表格"来回切换
   - 框头"＋页"可重建被删的Sheet（保持画布视图）
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const NN=v=>{const n=Number(v);return isNaN(n)?0:n;};

/* ---- 1) renderWS 分叉：canvas 独立渲染；scenario 先强制纯表格再渲染 ---- */
const _prevWS18=window.renderWS;
window.renderWS=function(){
  if(DB.ui.view==='canvas')return window.renderCanvasPage();
  if(DB.ui.view==='scenario'){
    const p=(typeof curPage==='function')?curPage():null;
    if(p&&p._mode!=='table')p._mode='table';   // Sheet永远纯表格
  }
  const r=_prevWS18.apply(this,arguments);
  if(DB.ui.view==='scenario'){const mb=$('modeBtn');if(mb)mb.remove();}
  return r;
};

/* ---- 2) 进入画布 ---- */
App.goCanvas=function(){
  DB.ui.view='canvas';
  const p=(typeof curPage==='function')?curPage():null;if(p)p._mode='node';
  persist();renderAll();
};
try{if(typeof window.cmdRegister==='function')window.cmdRegister('🧩','逻辑画布','独立画布：多框多次计算',()=>App.goCanvas(),'canvas');}catch(e){}

/* ---- 3) 聚焦某框对应Sheet（保持 canvas 视图，不跳表格） ---- */
App.focusFrame=function(pid){
  const s=curScenario();if(!s)return;
  const pg=(s.pages||[]).find(x=>x.id===pid);if(!pg)return;
  DB.ui.pageId=pid;DB.ui.view='canvas';
  const p=curPage();if(p)p._mode='node';
  persist();renderAll();
};

/* ---- 4) 建大节点：canvas 下保持 canvas ---- */
const _prevAG18=App.addGroup;
App.addGroup=function(){
  _prevAG18.apply(this,arguments);
  if(DB.ui.view==='scenario'){DB.ui.view='canvas';const p=curPage();if(p)p._mode='node';persist();renderAll();}
};

/* ---- 5) 框头＋页：canvas 下保持 canvas，且新建页设 node ---- */
const _prevGG18=App.groupGenPage;
App.groupGenPage=function(){
  _prevGG18.apply(this,arguments);
  if(DB.ui.view==='scenario'){DB.ui.view='canvas';const p=curPage();if(p)p._mode='node';persist();renderAll();}
};

/* ---- 6) 运行当前场景全部计算 ---- */
App.runAllCanvas=function(){
  const s=curScenario();if(!s)return toast('没有场景','err');
  let n=0;
  (s.pages||[]).forEach(pg=>{
    if(!pg.calcFields)pg.calcFields=[];
    (pg.nodes||[]).filter(x=>x.type==='op').forEach(x=>{
      if(!pg.calcFields.some(c=>c.nodeId===x.id)){pg.calcFields.push({id:uid('cf'),name:x.label||'结果',nodeId:x.id});n++;}
    });
    try{window.runNodes(pg,s);}catch(e){}
  });
  persist();renderAll();toast('已运行当前场景全部计算'+(n?'，新增 '+n+' 个结果列':''));
};

/* ---- 7) 残留的切换按钮统一跳画布 ---- */
App.toggleMode=function(){App.goCanvas();};

/* ---- 8) 主渲染：全局（当前场景）逻辑画布 ---- */
window.renderCanvasPage=function(){
  const s=curScenario(),p=curPage();
  if(!s||!p){
    $('wsHead').innerHTML='<div class="ws-title"><span class="emoji">🧩</span>逻辑画布</div>';
    $('wsBody').innerHTML='<div class="card"><div class="empty"><div class="icon">🧩</div><h3>还没有场景</h3><p>先建一个分析场景，再回来搭逻辑画布。</p></div></div>';
    return '';
  }
  p._mode='node';
  const focusG=p.groupId?((s.groups||[]).find(g=>g.id===p.groupId)):null;
  $('wsHead').innerHTML=
    '<div class="ws-title"><span class="emoji">🧩</span>逻辑画布 <small style="font-size:11px;color:var(--txt3);font-weight:400">'+esc(s.name)+'</small></div>'+
    '<div class="ws-actions">'+
      '<button class="btn primary sm" onclick="App.addGroup()">▭ 新建大节点</button>'+
      '<button class="btn sm" onclick="App.runAllCanvas()">▶ 运行全部计算</button>'+
      '<span style="font-size:11px;color:var(--txt3);align-self:center">聚焦：'+(focusG?esc(focusG.name):'未归入框')+'</span>'+
    '</div>';

  let h='';try{h=window.renderNodeEditor(p,s)||'';}catch(e){h='<div class="card">画布渲染失败：'+esc(e.message)+'</div>';}

  // (a) 画布里不需要"看结果表"按钮（看表走侧栏Sheet）
  h=h.replace(/<button class="btn sm" onclick="App\.toggleMode\(\)">📄 看结果表<\/button>/g,'');
  // (b) 框 tabs 点Sheet = 聚焦该框（保持画布），不跳表格
  h=h.replace(/App\.switchPage\('([^']+)'\)/g,(m,id)=>'App.focusFrame(\''+id+'\')');
  // (c) 说明文案改成画布语义
  h=h.replace('每个<b style="color:var(--accent2)">运算符号</b>就是一步；',
    '每个<b style="color:var(--accent2)">框 = 一次计算 = 一个Sheet</b>；点框头聚焦它，只编辑当前聚焦框，其余框显示结果摘要。运行计算后点左侧Sheet看表。<br>运算符号是一步；');

  // (d) 非聚焦框注入结果摘要（让多次计算一屏可见）
  (s.groups||[]).forEach(g=>{
    if(g.id===p.groupId)return;
    const pages=(s.pages||[]).filter(pg=>pg.groupId===g.id);
    const outs=[];
    pages.forEach(pg=>(pg.calcFields||[]).filter(c=>!c.hidden).forEach(c=>outs.push(c)));
    let sum='';
    if(outs.length){
      sum='<div class="frame-summary"><div class="fs-t">结果 · '+pages.length+' 页</div>'+
        outs.slice(0,4).map(c=>{
          const v=c.result;
          const d=Array.isArray(v)?v.slice(0,4).map(x=>Math.round(NN(x)*100)/100).join(', ')+(v.length>4?'…':''):(typeof v==='number'?Math.round(v*100)/100:(v??'—'));
          return '<div class="fs-r"><span>'+esc(c.name)+'</span><b>'+esc(String(d))+'</b></div>';
        }).join('')+'</div>';
    }else{
      sum='<div class="frame-summary fs-empty">点框头聚焦 → 搭运算并运行</div>';
    }
    const re=new RegExp('(id="grp_'+g.id+'"[\\s\\S]*?)(<div class="lc-group-tabs">)');
    h=h.replace(re,'$1'+sum+'$2');
  });

  // (e) 画布高度自适应最高框，避免下方框被裁掉
  let maxBottom=560;
  (s.groups||[]).forEach(g=>{maxBottom=Math.max(maxBottom,(g.y||0)+(g.h||400)+40);});
  h=h.replace('class="node-canvas" id="nodeCanvas"','class="node-canvas" id="nodeCanvas" style="height:'+maxBottom+'px"');

  $('wsBody').innerHTML=h;
  try{drawLinks(p);}catch(e){}
  return '';
};


/* ---- 10) 样式 ---- */
const st18=document.createElement('style');
st18.textContent=`
.frame-summary{position:absolute;left:8px;right:8px;top:42px;bottom:34px;overflow:hidden;padding:8px 10px;border-radius:8px;background:rgba(10,14,26,.45);border:1px dashed var(--line2);font-size:11px;color:var(--txt2)}
.frame-summary .fs-t{font-size:10px;color:var(--txt3);margin-bottom:6px;letter-spacing:.3px}
.frame-summary .fs-r{display:flex;justify-content:space-between;gap:8px;padding:3px 0;border-bottom:1px solid rgba(255,255,255,.04)}
.frame-summary .fs-r b{color:var(--ok);font-family:monospace;max-width:60%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.frame-summary.fs-empty{display:flex;align-items:center;justify-content:center;color:var(--txt3);font-style:italic}
`;
document.head.appendChild(st18);

persist();
try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 19：场景删除 + 框页对齐（给没绑Sheet的框补页）
   - 场景标签加 × 删除：确认弹窗，至少留一个，删后自动切到别的场景
   - 框页对齐：扫描当前场景所有框，没绑 Sheet 的自动补一页
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);

/* ---- 1) 删除场景（二次数字校验，避免误碰 ×） ---- */
App.delScenario=function(id){
  if(!DB.scenarios||DB.scenarios.length<=1)return toast('至少要保留一个场景','err');
  const s=byId(DB.scenarios,id);if(!s)return;
  const np=(s.pages||[]).length;
  const code=String(Math.floor(1000+Math.random()*9000));
  window._delScCode=code;
  openModal('删除场景 · '+esc(s.name),
    `<div class="hint" style="color:#ff6b8a;line-height:1.8">删除后，该项目下的 ${np} 个 Sheet、节点和结果列会一并消失，<b>无法撤销</b>。</div>
     <div class="field" style="margin-top:6px"><label>请输入下面的 4 位数字，才能确认删除</label>
       <div style="font-size:22px;letter-spacing:7px;font-weight:700;color:var(--accent);margin:8px 0 10px">${code}</div>
       <input id="delScCode" inputmode="numeric" autocomplete="off" maxlength="4" placeholder="输入上面的 4 位数字">
     </div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button>
     <button class="btn danger" style="color:var(--err);border-color:rgba(255,107,138,.5)" onclick="App.doDelScenario('${id}')">确认删除</button>`);
  setTimeout(()=>{const el=document.getElementById('delScCode');if(el){el.focus();el.addEventListener('keydown',e=>{if(e.key==='Enter')App.doDelScenario(id);});}},60);
};
App.doDelScenario=function(id){
  const v=((document.getElementById('delScCode')||{}).value||'').trim();
  if(v!==window._delScCode)return toast('数字不正确，未删除','err');
  const s=byId(DB.scenarios,id);if(!s)return closeModal();
  snapshot();
  DB.scenarios=DB.scenarios.filter(x=>x.id!==id);
  if(DB.ui.scenarioId===id){
    const nx=DB.scenarios[0];
    DB.ui.scenarioId=nx.id;
    DB.ui.pageId=(nx.pages&&nx.pages[0])?nx.pages[0].id:null;
    DB.ui.view='scenario';
  }
  closeModal();persist();renderAll();
  toast('已删除场景「'+s.name+'」');
};

/* ---- 2) 给场景标签注入 × 删除按钮 ---- */
function injectScenarioDel(){
  const box=$('scenarioTabs');if(!box)return;
  box.querySelectorAll('.scenario-tab').forEach(tab=>{
    if(tab.querySelector('.sc-del'))return;
    const m=(tab.getAttribute('onclick')||'').match(/switchScenario\('([^']+)'\)/);
    if(!m)return; // 跳过"＋新建场景"
    const id=m[1];
    const btn=document.createElement('span');
    btn.className='sc-del';btn.textContent='×';btn.title='删除这个场景';
    btn.addEventListener('click',ev=>{ev.stopPropagation();App.delScenario(id);});
    tab.appendChild(btn);
  });
}
function hookScenario(){
  const box=$('scenarioTabs');if(!box)return;
  /* B19：删除按钮是 tab 直接子节点，无需 subtree 全量遍历 */
  new MutationObserver(()=>{try{injectScenarioDel();}catch(e){}}).observe(box,{childList:true,subtree:false});
  injectScenarioDel();
}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',hookScenario);
else hookScenario();

/* ---- 3) 框页对齐：给没绑Sheet的框补一页 ---- */
App.alignFrames=function(){
  const s=curScenario();if(!s)return toast('没有场景','err');
  snapshot();
  let added=0;
  (s.groups||[]).forEach(g=>{
    const has=(s.pages||[]).some(pg=>pg.groupId===g.id);
    if(!has){
      const pg={id:uid('pg'),name:g.name,groupId:g.id,_mode:'node',
        sourceTableId:DB.pool[0]?.id||null,nodes:[],links:[],calcFields:[],extraFields:[],extraCells:{},extraRows:0};
      s.pages.push(pg);added++;
    }
  });
  persist();renderAll();
  toast(added?('已为 '+added+' 个框补上对应Sheet ✓'):'所有框都已有对应Sheet，无需修复');
  return added;
};

/* ---- 4) 画布顶部加"对齐框页"按钮 ---- */
const _prevRCP19=window.renderCanvasPage;
window.renderCanvasPage=function(){
  let r='';try{r=_prevRCP19.apply(this,arguments)||'';}catch(e){r='<div class="card">画布渲染失败：'+esc(e.message)+'</div>';}
  return r;
};
/* 用 DOM 注入按钮，避免改动渲染字符串 */
function injectAlignBtn(){
  const head=$('wsHead');if(!head||DB.ui.view!=='canvas'||$('btnAlign'))return;
  const acts=head.querySelector('.ws-actions');if(!acts)return;
  const b=document.createElement('button');
  b.className='btn sm';b.id='btnAlign';b.textContent='⇄ 对齐框页';
  b.title='给没绑Sheet的框补一页，让每个框都有对应Sheet';
  b.onclick=()=>App.alignFrames();
  acts.appendChild(b);
}
const _prevWS19=window.renderWS;
window.renderWS=function(){const r=_prevWS19.apply(this,arguments);setTimeout(()=>{try{injectAlignBtn();}catch(e){}},0);return r;};

/* ---- 5) 样式 ---- */
const st19=document.createElement('style');
st19.textContent=`
.scenario-tab{position:relative;padding-right:22px!important}
.sc-del{position:absolute;right:5px;top:50%;transform:translateY(-50%);width:15px;height:15px;line-height:15px;text-align:center;border-radius:4px;color:var(--txt3);font-size:12px;cursor:pointer;opacity:.55}
.scenario-tab:hover .sc-del{opacity:1}
.sc-del:hover{color:var(--err);background:rgba(255,107,138,.16)}
`;
document.head.appendChild(st19);

persist();
try{renderAll();}catch(e){}
setTimeout(()=>{try{injectScenarioDel();injectAlignBtn();}catch(e){}},120);
}catch(e){console.error("[Stage] 挂载失败:",e);} })();


/* ==================================================================
   Stage 20：数据池可删 / 清洗能力显化 / 清洗结果页 / 画布从清洗结果取数
   ==================================================================
   数据分层： 数据源(挑Excel) → 数据池(原始表,可删)
             → 数据清洗(确认/加工) → 清洗结果(带文件夹) → 画布取数分析
   ================================================================== */
(()=>{ try{
'use strict';
const $=id=>document.getElementById(id);
const E=s=>String(s==null?'':s);

/* ---------- 0) 数据结构：清洗结果 ---------- */
if(!DB.cleanResult)DB.cleanResult={tables:[],folders:[]};
if(!DB.cleanResult.tables)DB.cleanResult.tables=[];
if(!DB.cleanResult.folders)DB.cleanResult.folders=[];
if(DB.ui.cleanResFolder===undefined)DB.ui.cleanResFolder=''; // '' = 全部

// 统一取数：数据池原始表 + 清洗结果表（画布/图表/下拉都用这个）
window.allTables=function(){return (DB.pool||[]).concat((DB.cleanResult&&DB.cleanResult.tables)||[]);};
window.findTable=function(id){return byId(DB.pool,id)||byId((DB.cleanResult&&DB.cleanResult.tables)||[],id);};

/* ---------- 1) 数据池：表可删除（可增可减） ---------- */
App.delPoolTable=function(tid){
  const t=byId(DB.pool,tid);if(!t)return;
  if(!confirm('确定从数据池删除表「'+E(t.name)+'」？\n此操作不可恢复。已基于此表的清洗结果不会被删除。'))return;
  snapshot();
  DB.pool=DB.pool.filter(x=>x.id!==tid);
  if(DB.ui.tableId===tid)DB.ui.tableId='';
  /* B8：同步清理引用该表的图表配置（tableId/xField/measures/groupBy/filters），避免失效字段静默回退首列 */
  (DB.charts||[]).forEach(c=>{
    if(c.tableId===tid){
      c.tableId='';c._broken='数据源表已删除';
      c.xField='';c.groupBy='';c.measures=[];c.filters=[];
    }
  });
  persist();renderAll();toast('已删除表「'+E(t.name)+'」');
};
// 给数据池卡片注入删除×（覆盖 renderPool，等底层渲染后插 DOM）
function injectPoolDel(){
  if(DB.ui.view!=='pool')return;
  document.querySelectorAll('#wsBody .stat-card').forEach(card=>{
    if(card.querySelector('.pool-del'))return;
    const m=(card.getAttribute('onclick')||'').match(/viewTable\('([^']+)'\)/);
    if(!m)return;
    const tid=m[1];
    // 找出卡片上的表名
    const title=(card.querySelector('.t')?card.querySelector('.t').textContent:'').trim();
    const acts=card.querySelector('.row-actions');
    const d=document.createElement('span');
    d.className='mini-ic del pool-del';d.title='从数据池删除这张表';d.textContent='✕ 删除';
    d.addEventListener('click',ev=>{ev.stopPropagation();App.delPoolTable(tid);});
    if(acts)acts.appendChild(d);else card.appendChild(d);
  });
}

/* ---------- 2) 清洗能力显化：进清洗页默认选第一张表 ---------- */
const _prevGoClean20=App.goClean;
App.goClean=function(){
  _prevGoClean20.apply(this,arguments);
  if(!DB.ui.cleanTableId||!byId(DB.pool,DB.ui.cleanTableId)){
    DB.ui.cleanTableId=(DB.pool[0]&&DB.pool[0].id)||'';
  }
  persist();renderAll();
};

/* ---------- 3) 清洗结果页 ---------- */
App.goCleanResult=function(){DB.ui.view='cleanResult';persist();renderAll();};

// 把一张数据池表"确认"进清洗结果（复制一份，不加工）
App.confirmToClean=function(tid){
  const t=byId(DB.pool,tid);if(!t)return toast('先选一张表','err');
  snapshot();
  const copy={id:uid('cr'),name:t.name,_from:t.id,_clean:true,
    emoji:t.emoji||'📋',fields:JSON.parse(JSON.stringify(t.fields)),
    records:JSON.parse(JSON.stringify(t.records)),folderId:DB.ui.cleanResFolder||'',
    _at:Date.now()};
  DB.cleanResult.tables.push(copy);
  persist();renderAll();
  toast('已把「'+E(t.name)+'」放入清洗结果');
};
// 把清洗动作的结果写入清洗结果（由 doClean/doMerge 包装调用）
App.pushCleanResult=function(t,name){
  if(!t)return;
  DB.cleanResult.tables.push({id:uid('cr'),name:name||t.name,_clean:true,
    emoji:t.emoji||'🧹',fields:JSON.parse(JSON.stringify(t.fields||[])),
    records:JSON.parse(JSON.stringify(t.records||[])),folderId:DB.ui.cleanResFolder||'',_at:Date.now()});
};

// 清洗结果文件夹
App.crNewFolder=function(){
  const opts=DB.cleanResult.folders.map(f=>`<option value="${f.id}">${E(f.name)}</option>`).join('');
  openModal('新建清洗结果文件夹',
    `<div class="field"><label>文件夹名称</label><input id="crfName" placeholder="如：已核对 / 拼接结果"></div>
     <div class="field"><label>放在哪里</label><select id="crfParent"><option value="">清洗结果根目录</option>${opts}</select></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.crSaveFolder()">创建</button>`);
  setTimeout(()=>{const n=$('crfName');n&&n.focus();},50);
};
App.crSaveFolder=function(){
  const name=(($('crfName')||{}).value||'').trim();if(!name)return toast('请输入名称','err');
  const f={id:uid('cf'),name,parentId:($('crfParent')||{}).value||''};
  DB.cleanResult.folders.push(f);DB.ui.cleanResFolder=f.id;
  persist();closeModal();renderAll();toast('已创建文件夹「'+E(name)+'」');
};
App.crGoFolder=function(id){DB.ui.cleanResFolder=id||'';DB.ui.crTableId='';persist();renderAll();};
App.crViewTable=function(id){DB.ui.crTableId=id;renderAll();};
App.crDelFolder=function(){
  const id=DB.ui.cleanResFolder;if(!id)return;
  const f=byId(DB.cleanResult.folders,id);if(!f)return;
  const cnt=DB.cleanResult.tables.filter(t=>t.folderId===id).length;
  if(!confirm('删除文件夹「'+E(f.name)+'」？\n里面的 '+cnt+' 张结果表会移回根目录，不会被删除。'))return;
  snapshot();
  const kill=[id];let chg=true;
  while(chg){chg=false;DB.cleanResult.folders.forEach(x=>{if(kill.indexOf(x.parentId)>=0&&kill.indexOf(x.id)<0){kill.push(x.id);chg=true;}});}
  DB.cleanResult.folders=DB.cleanResult.folders.filter(x=>kill.indexOf(x.id)<0);
  DB.cleanResult.tables.forEach(t=>{if(kill.indexOf(t.folderId)>=0)t.folderId='';});
  DB.ui.cleanResFolder='';persist();renderAll();toast('文件夹已删除，结果表已移回根目录');
};
App.crRenameFolder=function(){
  const f=byId(DB.cleanResult.folders,DB.ui.cleanResFolder);if(!f)return;
  openModal('重命名文件夹',`<div class="field"><label>新名称</label><input id="crfRename" value="${E(f.name)}"></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.crSaveRename()">保存</button>`);
  setTimeout(()=>{const n=$('crfRename');n&&n.select();},50);
};
App.crSaveRename=function(){
  const f=byId(DB.cleanResult.folders,DB.ui.cleanResFolder);if(!f)return;
  const name=(($('crfRename')||{}).value||'').trim();if(!name)return toast('名称不能为空','err');
  f.name=name;persist();closeModal();renderAll();toast('已重命名');
};
App.crMoveTable=function(tid){
  const t=byId(DB.cleanResult.tables,tid);if(!t)return;
  const opts=DB.cleanResult.folders.map(f=>`<option value="${f.id}" ${t.folderId===f.id?'selected':''}>${E(f.name)}</option>`).join('');
  openModal('归类结果表 · '+E(t.name),
    `<div class="field"><label>移到文件夹</label><select id="crmFolder"><option value="">（根目录）</option>${opts}</select></div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.crSaveMove('${tid}')">保存</button>`);
};
App.crSaveMove=function(tid){
  const t=byId(DB.cleanResult.tables,tid);if(!t)return;
  t.folderId=($('crmFolder')||{}).value||'';persist();closeModal();renderAll();toast('已归类');
};
App.crDelTable=function(tid){
  const t=byId(DB.cleanResult.tables,tid);if(!t)return;
  if(!confirm('删除清洗结果表「'+E(t.name)+'」？此操作不可恢复。'))return;
  snapshot();
  DB.cleanResult.tables=DB.cleanResult.tables.filter(x=>x.id!==tid);
  if(DB.ui.crTableId===tid)DB.ui.crTableId='';
  persist();renderAll();toast('已删除');
};

// 清洗结果页渲染
window.renderCleanResult=function(){
  const head=$('wsHead'),body=$('wsBody');if(!head||!body)return '';
  head.innerHTML=`<div class="ws-title"><span class="emoji">🧼</span>清洗结果</div>
    <div class="ws-actions"><button class="btn sm" onclick="App.crNewManual()">＋ 手工建表</button><button class="btn sm" onclick="App.crNewFolder()">📁 新建文件夹</button></div>`;
  const folders=DB.cleanResult.folders||[],tables=DB.cleanResult.tables||[];
  const cur=DB.ui.cleanResFolder||'';
  const FSVG=`<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" style="width:14px;height:14px;vertical-align:-2px"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>`;
  let html=`<div class="card"><div class="desc">数据池的表在这里"确认"或"清洗加工"后留下一份结果，可按文件夹归类。逻辑画布取数时从这里选表。原始表不受影响。</div>
    <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin:10px 0">
      <button class="btn sm ${cur===''?'primary':'ghost'}" onclick="App.crGoFolder('')">全部 (${tables.length})</button>`;
  const branch=(parent,depth)=>folders.filter(f=>(f.parentId||'')===parent).forEach(f=>{
    const cnt=tables.filter(t=>t.folderId===f.id).length;
    html+=`<button class="btn sm ${cur===f.id?'primary':'ghost'}" style="margin-left:${depth*12}px" onclick="App.crGoFolder('${f.id}')">${FSVG} ${E(f.name)} (${cnt})</button>`;
    branch(f.id,depth+1);
  });
  branch('',1);
  html+=`</div>`;
  if(cur){
    const f=byId(folders,cur);
    if(f)html+=`<div class="hint" style="margin:-2px 0 12px">当前文件夹：${E(f.name)} ｜ <span class="mini-ic" onclick="App.crRenameFolder()">✎ 重命名</span> <span class="mini-ic del" onclick="App.crDelFolder()">✕ 删除文件夹</span></div>`;
  }
  // 确认进清洗结果：选数据池表
  const poolOpts=(DB.pool||[]).map(t=>`<option value="${t.id}">${E(t.name)}（${t.records.length} 行）</option>`).join('');
  html+=`<div class="filter-bar" style="margin-top:6px">
      <span style="font-size:12px;color:var(--txt3)">把数据池的表确认进来：</span>
      <select id="crSrc">${poolOpts||'<option value="">（数据池暂无表）</option>'}</select>
      <button class="btn sm primary" onclick="App.confirmToClean((document.getElementById('crSrc')||{}).value)">＋ 确认放入清洗结果</button>
    </div></div>`;
  const shown=cur?tables.filter(t=>t.folderId===cur):tables;
  if(!tables.length){
    html+=`<div class="card"><div class="empty"><div class="icon">🧼</div><h3>清洗结果还是空的</h3>
      <p>从上面把数据池的表"确认"进来，或去「数据清洗」页做去重/拼接后生成结果。</p></div></div>`;
  }else if(!shown.length){
    html+=`<div class="card"><div class="empty"><div class="icon">${FSVG}</div><h3>这个文件夹还没有结果表</h3>
      <button class="btn sm" style="margin-top:10px" onclick="App.crGoFolder('')">查看全部</button></div></div>`;
  }else{
    html+=`<div class="grid-cards">`+shown.map(t=>{
      const fold=t.folderId?byId(folders,t.folderId):null;
      return `<div class="stat-card" onclick="App.crViewTable('${t.id}')">
        <div class="t">${(window.IC&&window.IC.flask)?`<span class="tb-ic">${window.IC.flask}</span>`:t.emoji}${E(t.name)}</div>
        <div class="m">${fold?FSVG+' '+E(fold.name)+' · ':''}${t.fields.length} 个字段 · ${t.records.length} 行${t._from?' · 已核对':''}</div>
        <div class="big">${t.records.length} <span style="font-size:12px;color:var(--txt3)">行</span></div>
        <div class="row-actions" style="margin-top:8px" onclick="event.stopPropagation()">
          ${t._planReport?`<span class="mini-ic" onclick="App.cpShowReport('${t.id}')">清洗明细</span>`:''}
          <span class="mini-ic" onclick="App.crMoveTable('${t.id}')">${FSVG} 归类</span>
          <span class="mini-ic del" onclick="App.crDelTable('${t.id}')">✕ 删除</span>
        </div></div>`;
    }).join('')+`</div>`;
  }
  // 预览选中的结果表
  if(DB.ui.crTableId){
    const t=byId(tables,DB.ui.crTableId);
    if(t){
      html+=`<div class="card" style="margin-top:16px"><h3>👀 ${E(t.name)} <span style="font-size:11px;color:var(--txt3)">预览 · 前 8 行</span></h3>
        <div class="tbl-wrap" style="margin-top:10px"><table class="tbl"><thead><tr>${t.fields.map(f=>`<th>${E(f.name)}</th>`).join('')}</tr></thead><tbody>
        ${(t.records||[]).slice(0,8).map(r=>`<tr>${t.fields.map(f=>`<td>${E(r.cells[f.id])}</td>`).join('')}</tr>`).join('')}
        </tbody></table></div></div>`;
    }
  }
  body.innerHTML=html;
  return '';
};


/* ---------- 5) 视图路由：cleanResult / pool 删除注入 ---------- */
const _prevWS20=window.renderWS;
window.renderWS=function(){
  if(DB.ui.view==='cleanResult')return window.renderCleanResult();
  const r=_prevWS20.apply(this,arguments);
  setTimeout(()=>{try{injectPoolDel();}catch(e){}},0);
  return r;
};

/* ---------- 6) 清洗动作产出也进清洗结果：包装 doClean / doMerge ---------- */
const _prevDoClean20=App.doClean;
App.doClean=function(op){
  const t=byId(DB.pool,($('cleanTable')||{}).value||DB.ui.cleanTableId);
  const before=t?JSON.stringify(t.records):null;
  _prevDoClean20.apply(this,arguments);
  if(t&&before&&before!==JSON.stringify(t.records)){
    try{App.pushCleanResult(t,t.name+' · '+op);}catch(e){}
  }
};
const _prevDoMerge20=App.doMerge;
App.doMerge=function(){
  _prevDoMerge20.apply(this,arguments);
  // doMerge 会把新表放进 pool 并设 tableId，这里复制一份到清洗结果
  const nt=byId(DB.pool,DB.ui.tableId);
  if(nt){try{App.pushCleanResult(nt,nt.name);}catch(e){}}
};

/* ---------- 7) 数据池 badge 排除清洗结果（清洗结果本就不在 pool，无需改） ---------- */

persist();
try{renderAll();}catch(e){}
setTimeout(()=>{try{injectPoolDel();}catch(e){}},150);
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   Stage 21 —— 作用域归位 + 侧栏分区
   参数中心 → 全场景通用（DB.params）
   图表视图 → 场景级（scenario.charts）
   侧栏拆「总览区 / 场景区」两组 + 顶部「🏠 总览」入口
   ================================================================== */
(()=>{ try{
'use strict';
const $$=id=>document.getElementById(id);
const _e=s=>String(s==null?'':s);

/* ---------- 1) 数据迁移：参数全局化、图表场景级化 ---------- */
function migrateScope(){
  // 参数：DB.params 为真源，从第一个有参数的场景迁移
  if(!DB.params || !Array.isArray(DB.params)){
    let src=[];
    for(const s of (DB.scenarios||[])){ if(Array.isArray(s.params)&&s.params.length){src=s.params;break;} }
    DB.params=src;
  }
  // 图表：每个场景一份 charts，从原全局 DB.charts 迁移到第一个场景
  if(!DB._chartsMigrated){
    const old=Array.isArray(DB.charts)?DB.charts:[];
    (DB.scenarios||[]).forEach((s,i)=>{ if(!Array.isArray(s.charts))s.charts=(i===0?old.slice():[]); });
    DB._chartsMigrated=true;
  }
}

/* ---------- 2) 代理：把旧访问路径指向新的真源 ---------- */
function ensureProxy(){
  migrateScope();
  // 场景.params 的 getter/setter → DB.params（业务代码零改动）
  (DB.scenarios||[]).forEach(s=>{
    const d=Object.getOwnPropertyDescriptor(s,'params');
    if(!d || !d.get){
      Object.defineProperty(s,'params',{
        get(){return DB.params;},
        set(v){DB.params=v;},
        enumerable:true, configurable:true
      });
    }
  });
  // DB.charts 的 getter/setter → curScenario().charts
  const dd=Object.getOwnPropertyDescriptor(DB,'charts');
  if(!dd || !dd.get){
    Object.defineProperty(DB,'charts',{
      get(){const s=curScenario();return s?(s.charts||(s.charts=[])):[];},
      set(v){const s=curScenario();if(s)s.charts=v;},
      enumerable:true, configurable:true
    });
  }
}

/* ---------- 3) 每次 renderAll 前确保代理（undo/redo 替换 DB 后重建） ---------- */
const _prevRA21=window.renderAll;
window.renderAll=function(){
  try{ensureProxy();}catch(e){}
  return _prevRA21.apply(this,arguments);
};

/* ---------- 4) 顶部「🏠 总览」标签 ---------- */
const _prevTabs21=window.renderTabs;
/* [历史版本 v10 —— 已被后面同名定义覆盖，改动不会生效，仅留作参考] */
window.renderTabs=function(){
  try{_prevTabs21.apply(this,arguments);}catch(e){}
  const box=$$('scenarioTabs');if(!box||$$('scHomeTab'))return;
  const home=document.createElement('div');
  home.className='scenario-tab sc-home'+(DB.ui.view==='overview'?' active':'');
  home.id='scHomeTab';
  home.innerHTML='<span class="dot" style="background:#ffb84d"></span>🏠 总览';
  home.onclick=()=>App.goOverview();
  box.insertBefore(home,box.firstChild);
};

/* ---------- 5) 总览页渲染 ---------- */
function renderOverview(){
  const chartsAll=(DB.scenarios||[]).reduce((n,s)=>n+(s.charts||[]).length,0);
  const cleanFolders=(DB.cleanResult&&DB.cleanResult.folders||[]).length;
  const tiles=[
    {k:'source',t:'数据源',d:'关联文件夹，只挑 Excel 材料送进数据池',fn:'App.goSync()',n:''},
    {k:'db',t:'数据池',d:'原始表：可增可减，所有项目共用',fn:'App.goPool()',n:DB.pool.length+' 张表'},
    {k:'clean',t:'数据清洗',d:'去重 / 填空 / 拼接等加工，产出进清洗结果',fn:'App.goClean()',n:''},
    {k:'flask',t:'清洗结果',d:'确认或加工后的表，按文件夹分类，供画布取数',fn:'App.goCleanResult()',n:(DB.cleanResult?.tables||[]).length+' 张 · '+cleanFolders+' 夹'},
    {k:'gear',t:'参数中心',d:'税率 / 价格等通用参数，所有项目共用',fn:'App.goParams()',n:DB.params.length+' 个'},
    {k:'bell',t:'通知设置',d:'Webhook 与条件通知',fn:'App.setupWebhook()',n:''},
    {k:'shield',t:'备份中心',d:'快照与恢复',fn:'App.goBackup()',n:(DB.snapshots||[]).length+' 份'},
    {k:'log',t:'操作日志',d:'查看历史操作记录',fn:'App.goLogs()',n:(DB.logs||[]).length+' 条'},
    {k:'plug',t:'插件管理',d:'内置插件开关',fn:'App.goPlugins()',n:''},
    {k:'db',t:'模块库',d:'把搭好的分析存成模块，跨项目复用（只存结构不存数据）',fn:'App.goModules()',n:((DB.lib&&DB.lib.mods)||[]).length+' 个'},
    {k:'canvas',t:'项目',d:'所有分析项目与它们的 Sheet，在左侧展开即可切换',fn:'App.goProjectHome()',n:(DB.scenarios||[]).length+' 个项目'}
  ];
  const head=$$('wsHead');if(head)head.innerHTML=`<div><h2 style="display:flex;align-items:center;gap:8px"><span class="ic" style="color:var(--accent);display:inline-flex">${(window.IC||{}).home||''}</span>总览 · 数据准备与项目</h2><div class="sub">上层模块全局通用；每个项目的 Sheet 都在左侧「项目」区展开</div></div>`;
  const body=$$('wsBody');if(!body)return;
  body.innerHTML=`<div class="ov-grid">`+tiles.map(t=>`<div class="ov-tile" onclick="${t.fn}">
    <div class="ov-ic">${(window.IC||{})[t.k]||''}</div>
    <div class="ov-t">${_e(t.t)}</div><div class="ov-d">${_e(t.d)}</div>
    ${t.n?`<div class="ov-n">${_e(t.n)}</div>`:''}
  </div>`).join('')+`</div>
  <div class="ov-tip">💡 左侧「项目」区：点项目名展开，下面是它的 图表视图 / 数字分析 / 结果汇报 / 逻辑画布 / 各 Sheet；画布里新建的大节点会自动变成该项目的 Sheet。</div>`;
}
App.goOverview=function(){DB.ui.view='overview';persist();renderAll();};

/* ---------- 6) 视图路由加入 overview ---------- */
const _prevWS21=window.renderWS;
window.renderWS=function(){
  if(DB.ui.view==='overview')return renderOverview();
  return _prevWS21.apply(this,arguments);
};


/* ---------- 8) 总览页样式 ---------- */
const st21=document.createElement('style');
st21.textContent=`
.ov-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:14px;padding:4px 2px}
.ov-tile{background:var(--card,#141a2e);border:1px solid var(--line,#2a3450);border-radius:12px;padding:18px;cursor:pointer;transition:.15s;position:relative}
.ov-tile:hover{border-color:var(--pri,#6d8cff);transform:translateY(-2px);box-shadow:0 6px 20px rgba(0,0,0,.25)}
.ov-ic{width:42px;height:42px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-size:22px;margin-bottom:12px}
.ov-t{font-weight:700;font-size:15px;margin-bottom:6px}
.ov-d{font-size:12px;color:var(--txt3,#8b95b0);line-height:1.6}
.ov-n{position:absolute;top:16px;right:16px;font-size:11px;color:var(--ok,#3ddc97);background:rgba(61,220,151,.1);padding:3px 8px;border-radius:10px}
.ov-tip{margin-top:20px;padding:12px 16px;background:rgba(109,140,255,.08);border:1px solid rgba(109,140,255,.25);border-radius:10px;font-size:12px;color:var(--txt2,#b8c0d8);line-height:1.7}
.sc-home .dot{box-shadow:0 0 0 2px rgba(255,184,77,.25)}
`;
document.head.appendChild(st21);

/* ---------- 9) 初始化 ---------- */
try{ensureProxy();}catch(e){}
persist();
try{renderAll();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   Stage 22：项目收进左侧导航 + 图标统一为单色线描风格
   - 顶部只留「总览」；所有项目在左侧按 项目 → Sheet 两级列出
   - 图标统一 15px 线描 SVG，颜色跟随文字（激活时主题蓝）
   - 不改数据结构、不改画布逻辑（画布建大节点仍会自动生成 Sheet）
   ================================================================== */
(()=>{ try{
  const S=d=>`<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
  const IC={
    search:S('<circle cx="10.5" cy="10.5" r="6"/><path d="M15 15l5 5"/>'),
    home:S('<path d="M4 10.5L12 4l8 6.5"/><path d="M6.5 9.8V19h11V9.8"/>'),
    source:S('<path d="M4 18V7.5A1.5 1.5 0 0 1 5.5 6h3.6l2 2h7.4A1.5 1.5 0 0 1 20 9.5V18"/><path d="M4 18a1.5 1.5 0 0 0 1.5 1.5h13A1.5 1.5 0 0 0 20 18"/>'),
    db:S('<ellipse cx="12" cy="7" rx="7" ry="3"/><path d="M5 7v10c0 1.7 3.1 3 7 3s7-1.3 7-3V7"/><path d="M5 12c0 1.7 3.1 3 7 3s7-1.3 7-3"/>'),
    clean:S('<path d="M14.5 4.5l5 5"/><path d="M4 20l4.5-1 6.5-6.5-4-4L4.5 15z"/>'),
    flask:S('<path d="M9 3.5h6"/><path d="M10 3.5v5L5.2 17a2 2 0 0 0 1.7 3h10.2a2 2 0 0 0 1.7-3L14 8.5v-5"/>'),
    gear:S('<circle cx="12" cy="12" r="3.2"/><path d="M12 3.6V6M12 18v2.4M3.6 12H6M18 12h2.4M6 6l1.7 1.7M16.3 16.3L18 18M18 6l-1.7 1.7M7.7 16.3L6 18"/>'),
    bell:S('<path d="M7 10a5 5 0 0 1 10 0c0 5 2 6 2 6H5s2-1 2-6"/><path d="M10 19a2 2 0 0 0 4 0"/>'),
    shield:S('<path d="M12 3.8l7 2.6v4.8c0 4.4-3 7-7 8.6-4-1.6-7-4.2-7-8.6V6.4z"/>'),
    log:S('<path d="M5 7h14M5 12h14M5 17h9"/>'),
    plug:S('<rect x="3.5" y="3.5" width="7" height="7" rx="1"/><rect x="13.5" y="3.5" width="7" height="7" rx="1"/><rect x="3.5" y="13.5" width="7" height="7" rx="1"/><rect x="13.5" y="13.5" width="7" height="7" rx="1"/>'),
    chart:S('<path d="M4 19.5h16"/><path d="M7 19V11M12 19V7M17 19v-5"/>'),
    analysis:S('<rect x="4" y="5" width="16" height="14" rx="1.5"/><path d="M7 14.5l3-3 2.5 2.5L17 9"/>'),
    report:S('<path d="M7 3.5h7l3 3V20.5H7z"/><path d="M14 3.5V7h3"/><path d="M9.5 11h6M9.5 14.5h5.5M9.5 18h3.5"/>'),
    canvas:S('<circle cx="6" cy="7.5" r="2.2"/><circle cx="18" cy="6" r="2.2"/><circle cx="17.5" cy="17.5" r="2.2"/><path d="M8.2 7.2h7.6M7.1 9.4l8.5 6.6"/>'),
    page:S('<path d="M7 3.5h7l3 3V20.5H7z"/><path d="M14 3.5V7h3"/><path d="M9.5 11h6M9.5 14.5h6"/>'),
    plus:S('<path d="M12 5v14M5 12h14"/>'),
    undo:S('<path d="M8.5 8H14a5 5 0 0 1 0 10H8.5"/><path d="M11 5L8 8l3 3"/>'),
    redo:S('<path d="M15.5 8H10a5 5 0 0 0 0 10h5.5"/><path d="M13 5l3 3-3 3"/>'),
    sound:S('<path d="M4 10v4h3l4 3.5V6.5L7 10z"/><path d="M15 9a4 4 0 0 1 0 6"/>'),
    chevD:S('<path d="M8.5 10l3.5 3.5 3.5-3.5"/>'),
    chevR:S('<path d="M10 8.5l3.5 3.5-3.5 3.5"/>')
  };
  window.IC=IC;

  /* ---------- 样式：图标尺寸统一、侧栏可滚动 ---------- */
  const st=document.createElement('style');
  st.textContent=`
  .sidebar{overflow-y:auto;overflow-x:hidden}
  .nav-item .ic{display:inline-flex;align-items:center;justify-content:center;width:16px;height:16px;flex-shrink:0;color:var(--txt3)}
  .nav-item .ic svg{display:block}
  .nav-item:hover .ic{color:var(--txt2)}
  .nav-item.active .ic{color:var(--accent)}
  .nav-item .nav-txt{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .nav-item.sub{padding-left:30px;font-size:12px;color:var(--txt2)}
  .nav-item.sub2{padding-left:48px;font-size:12px;color:var(--txt3)}
  .nav-item.sub2.active,.nav-item.sub2:hover{color:var(--txt)}
  .nav-item.sub2 .ic{width:13px;height:13px}
  .side-title.clickable{cursor:pointer;user-select:none;display:flex;align-items:center;gap:4px}
  .side-title.clickable .ic{width:13px;height:13px;color:var(--txt3)}
  .side-title.clickable:hover,.side-title.on{color:var(--txt2)}
  .nav-item.sub .ic{width:14px;height:14px}
  .nav-item.proj-head{color:var(--txt);font-weight:600}
  .nav-item.proj-head .ic{color:var(--txt2)}
  .nav-item.add{color:var(--ok)}
  .nav-item.add .ic{color:var(--ok)}
  .nav-item.add:hover{background:rgba(61,220,151,.1)}
  .ov-ic{background:rgba(124,156,255,.12)!important;color:var(--accent)!important}
  .scenario-tab .dot{display:none}
  .tb-ic{display:inline-flex;vertical-align:-3px;margin-right:5px;color:var(--accent);opacity:.85}
  .tb-ic svg{width:16px;height:16px}
  .proj-del{opacity:0;margin-left:4px;width:16px;height:16px;line-height:15px;text-align:center;border-radius:4px;color:var(--txt3);font-size:14px;transition:.15s}
  .nav-item.proj-head:hover .proj-del{opacity:.75}
  .proj-del:hover{color:var(--err);background:rgba(255,107,138,.16);opacity:1!important}
  `;
  document.head.appendChild(st);

  const item=(icon,label,fn,active,badge)=>`<div class="nav-item ${active?'active':''}" ${fn?`onclick="${fn}"`:''}>
      <span class="ic">${icon}</span><span class="nav-txt">${label}</span>${badge!==undefined&&badge!==null&&badge!==''?`<span class="badge">${badge}</span>`:''}
    </div>`;

  /* ---------- 顶部：只保留「总览」 ---------- */
/* ★ 当前生效：导航/侧栏的唯一定义（Stage22 定稿）。以后改顶部标签或左侧栏，改这里 */
  window.renderTabs=function(){
    const el=document.getElementById('scenarioTabs');if(!el)return;
    el.innerHTML=`<div class="scenario-tab ${DB.ui.view==='overview'?'active':''}" id="scHomeTab" onclick="App.goOverview()" style="display:inline-flex;align-items:center;gap:6px">${IC.home}总览</div>`;
  };

  /* ---------- 左侧：全局功能 + 项目树 ---------- */
/* ★ 当前生效：导航/侧栏的唯一定义（Stage22 定稿）。以后改顶部标签或左侧栏，改这里 */
  window.renderSidebar=function(){
    const sb=document.getElementById('sidebar');if(!sb)return;
    const v=DB.ui.view, curId=DB.ui.scenarioId;
    if(typeof DB.ui.openProj==='undefined'){
      DB.ui.openProj=curId||((DB.scenarios[0]||{}).id||'');
    }else if(DB.ui.openProj&&!DB.scenarios.some(s=>s.id===DB.ui.openProj)){
      DB.ui.openProj=curId||((DB.scenarios[0]||{}).id||'');
    }
    const open=DB.ui.openProj;
    const GV=['overview','sync','pool','clean','cleanResult','templates','modules','params','backup','logs','plugins','search'];
    const isGlobal=GV.indexOf(v)>=0;
    let h='<div class="side-title">工作台</div>';
    h+=item(IC.search,'全局搜索','App.goSearch()',v==='search');
    h+=item(IC.home,'总览','App.goOverview()',v==='overview');
    h+=item(IC.db,'模块库','App.goModules()',v==='modules',(DB.lib&&DB.lib.mods||[]).length);
    h+='<div class="side-sep"></div><div class="side-title">数据准备</div>';
    let syncBadge='';try{const ss=JSON.parse(localStorage.getItem('dw_folder_sync_v1')||'{}');if(ss.maps&&ss.maps.length)syncBadge=ss.maps.length;}catch(e){}
    h+=item(IC.source,'数据源','App.goSync()',v==='sync',syncBadge);
    h+=item(IC.db,'数据池','App.goPool()',v==='pool',DB.pool.length);
    h+=item(IC.clean,'数据清洗','App.goClean()',v==='clean');
    h+=item(IC.flask,'清洗结果','App.goCleanResult()',v==='cleanResult',(DB.cleanResult&&DB.cleanResult.tables||[]).length);

    h+='<div class="side-sep"></div><div class="side-title">项目</div>';
    DB.ui.openSheets=DB.ui.openSheets||{};
    (DB.scenarios||[]).forEach(s=>{
      const isOpen=s.id===open;
      const isCur=s.id===curId;
      h+=`<div class="nav-item proj-head" onclick="App.clickProj('${s.id}')">
        <span class="ic">${isOpen?IC.chevD:IC.chevR}</span>
        <span class="nav-txt">${esc(s.name)}</span>
        <span class="badge">${(s.pages||[]).length}</span>
        <span class="proj-del" title="删除这个项目" onclick="event.stopPropagation();App.delScenario('${s.id}')">×</span></div>`;
      if(isOpen){
        const subAct=(view)=>!isGlobal&&isCur&&v===view;
        // ① 逻辑画布
        h+=`<div class="nav-item sub ${subAct('canvas')?'active':''}" onclick="App.openView('${s.id}','canvas')">
          <span class="ic">${IC.canvas}</span><span class="nav-txt">逻辑画布</span></div>`;
        // ② 数据表入口（Sheet 都在页面顶部标签里切换）
        const onSheet=!isGlobal&&isCur&&v==='scenario';
        h+=`<div class="nav-item sub ${onSheet?'active':''}" onclick="App.openSheetArea('${s.id}')">
          <span class="ic">${IC.page}</span><span class="nav-txt">数据表</span><span class="badge">${(s.pages||[]).length}</span></div>`;
        // ③ 其余数据视图
        [['图表视图','charts',IC.chart,(s.charts||[]).length],['数字分析','analysis',IC.analysis,null],['透视表','pivot',IC.analysis,null],['指标看板','board',IC.chart,null],['结果汇报','report',IC.report,null]]
          .forEach(([t,vw,icon,bd])=>{
            h+=`<div class="nav-item sub ${subAct(vw)?'active':''}" onclick="App.openView('${s.id}','${vw}')">
              <span class="ic">${icon}</span><span class="nav-txt">${t}</span>${bd!==null&&bd!==undefined&&bd!==''?`<span class="badge">${bd}</span>`:''}</div>`;
          });
      }
    });
    h+=`<div class="nav-item add" onclick="App.newScenario()"><span class="ic">${IC.plus}</span><span class="nav-txt">新建项目</span></div>`;
    const genOpen=!!DB.ui.genOpen;
    const genActive=['params','backup','logs','plugins'].indexOf(v)>=0;
    h+='<div class="side-sep"></div>';
    h+=`<div class="side-title clickable ${genActive?'on':''}" onclick="App.toggleGen()">
        <span class="ic">${genOpen?IC.chevD:IC.chevR}</span>通用设置</div>`;
    if(genOpen){
      h+=item(IC.page,'模板中心','App.goTemplates()',v==='templates');
      h+=item(IC.gear,'参数中心','App.goParams()',v==='params',DB.params.length);
      h+=item(IC.bell,'通知设置','App.setupWebhook()');
      h+=item(IC.shield,'备份中心','App.goBackup()',v==='backup');
      h+=item(IC.log,'操作日志','App.goLogs()',v==='logs');
      h+=item(IC.plug,'插件管理','App.goPlugins()',v==='plugins');
    }


    h+='<div class="side-sep"></div>';
    h+=item(IC.undo,'撤销','App.undo()');
    h+=item(IC.redo,'重做','App.redo()');
    h+=item(IC.sound,(typeof soundOn!=='undefined'&&soundOn)?'音效：开':'音效：关','App.toggleSound()');
    h+='<div class="side-foot">参数 / 数据 全项目通用<br>图表 / 数据表 各项目独立</div>';
    sb.innerHTML=h;
  };

  /* ---------- 项目 / 视图 / Sheet 跳转 ---------- */
  App.clickProj=function(sid){
    const s=byId(DB.scenarios,sid);if(!s)return;
    const open=DB.ui.openProj;
    const isCur=sid===DB.ui.scenarioId;
    const isGlobal=['overview','sync','pool','clean','cleanResult','templates','params','backup','logs','plugins','search'].indexOf(DB.ui.view)>=0;
    if(open===sid&&isCur&&!isGlobal){ // 已展开且是当前项目 → 收起
      DB.ui.openProj='';persist();renderSidebar();return;
    }
    DB.ui.openProj=sid;
    if(!isCur){
      DB.ui.scenarioId=sid;
      DB.ui.pageId=s.pages[0]?s.pages[0].id:null;
      if(isGlobal)DB.ui.view='scenario';
    }
    persist();renderAll();
  };
  App.openView=function(sid,view){
    const s=byId(DB.scenarios,sid);if(!s)return;
    DB.ui.openProj=sid;DB.ui.scenarioId=sid;
    if(!DB.ui.pageId||!byId(s.pages,DB.ui.pageId))DB.ui.pageId=s.pages[0]?s.pages[0].id:null;
    DB.ui.view=view;persist();renderAll();
  };
  App.openPage=function(sid,pid){
    const s=byId(DB.scenarios,sid);if(!s)return;
    DB.ui.openProj=sid;DB.ui.scenarioId=sid;DB.ui.pageId=pid;DB.ui.view='scenario';
    DB.ui.openSheets=DB.ui.openSheets||{};DB.ui.openSheets[sid]=true;
    persist();renderAll();
  };
  App.newPageIn=function(sid){
    const s=byId(DB.scenarios,sid);
    if(s){DB.ui.scenarioId=sid;if(!DB.ui.pageId||!byId(s.pages,DB.ui.pageId))DB.ui.pageId=s.pages[0]?s.pages[0].id:null;}
    DB.ui.openProj=sid||DB.ui.openProj;
    App.newPage();
  };
  App.toggleGen=function(){ DB.ui.genOpen=!DB.ui.genOpen; persist(); renderSidebar(); };
  App.openSheetArea=function(sid){
    const s=byId(DB.scenarios,sid);if(!s)return;
    if(!(s.pages||[]).length){ DB.ui.scenarioId=sid; DB.ui.openProj=sid; return App.newPageIn(sid); }
    const keep=DB.ui.scenarioId===sid&&byId(s.pages,DB.ui.pageId)?DB.ui.pageId:null;
    App.openPage(sid, keep||s.pages[0].id);
  };
  App.goProjectHome=function(){
    const s=curScenario()||DB.scenarios[0];
    if(!s)return App.newScenario();
    const p=s.pages&&s.pages[0];
    DB.ui.openProj=s.id;DB.ui.scenarioId=s.id;
    DB.ui.pageId=p?p.id:null;DB.ui.view='scenario';
    persist();renderAll();
  };

  /* ---------- 文案：场景 → 项目 ---------- */
  const _new=App.newScenario;
  App.newScenario=function(){
    _new.apply(this,arguments);
    DB.ui.openProj=DB.ui.scenarioId;
    persist();renderSidebar();
  };

  /* ---------- 视图标题栏 emoji → 统一线描图标 ---------- */
  const TMAP={'全局搜索':'search','插件管理':'plug','数据清洗':'clean','图表视图':'chart','数字分析':'analysis','结果汇报':'report','逻辑画布':'canvas','数据源':'source','数据池':'db','清洗结果':'flask','参数中心':'gear','通知设置':'bell','备份中心':'shield','操作日志':'log','总览':'home','分析场景':'page','项目':'canvas'};
  function fixTitleEmoji(){
    document.querySelectorAll('.ws-title .emoji').forEach(sp=>{
      if(sp.getAttribute('data-ic'))return;
      const t=(sp.parentNode.textContent||sp.textContent||'').trim();
      let key=null;
      for(const k in TMAP){ if(t.indexOf(k)>=0){key=TMAP[k];break;} }
      if(!key)key='page';
      sp.setAttribute('data-ic','1');
      sp.innerHTML=IC[key]||'';
      sp.style.display='inline-flex';sp.style.alignItems='center';sp.style.verticalAlign='-2px';
    });
  }
  window.fixTitleEmoji=fixTitleEmoji;
  /* 渲染后钩子：每轮整体渲染后统一做视觉修正与局部挂载，
     取代原先的 setInterval 轮询兜底（轮询会在每次改动后重复触发、不可控） */
  try{
    const _ra=window.renderAll;
    if(typeof _ra==='function'){
      window.renderAll=function(){
        const r=_ra.apply(this,arguments);
        try{fixTitleEmoji();}catch(e){}
        try{if(window.ensurePlanCard)window.ensurePlanCard();}catch(e){}
        try{if(window._p0AfterRender)window._p0AfterRender();}catch(e){}
        return r;
      };
    }
  }catch(e){}
  try{renderAll();}catch(e){}
  try{fixTitleEmoji();}catch(e){}
}catch(e){console.error("[Stage] 挂载失败:",e);} })();
/* ==================================================================
   Stage 23：清洗结果里支持「手工建表 / 粘贴维护」
   —— 固定经验类数据（税率、单价、系数表等）不再必须经过数据池
   ================================================================== */
(()=> { try{
  const U = () => 'f_' + Math.random().toString(36).slice(2, 9);

  function parsePaste(raw) {
    const text = (raw || '').replace(/\r\n?/g, '\n').trim();
    if (!text) return null;
    let sep = '\t';
    if (text.indexOf('\t') < 0) {
      sep = text.indexOf(',') >= 0 ? ',' : (/\s{2,}/.test(text) ? /\s{2,}/ : null);
    }
    const lines = text.split('\n').filter(l => l.trim() !== '');
    const split = l => sep === null ? [l.trim()] : (sep instanceof RegExp ? l.split(sep) : l.split(sep));
    let rows = lines.map(split).map(r => r.map(c => String(c).trim()));
    const width = Math.max(...rows.map(r => r.length));
    rows = rows.map(r => { const a = r.slice(); while (a.length < width) a.push(''); return a; });
    if (rows.length === 0) return null;
    const head = rows[0];
    const names = head.map((h, i) => h || ('列' + (i + 1)));
    const fields = names.map(n => ({ id: U(), name: n }));
    const records = rows.slice(1).map(r => {
      const cells = {};
      fields.forEach((f, i) => cells[f.id] = r[i] !== undefined ? r[i] : '');
      return { cells };
    });
    return { fields, records };
  }

  App.crNewManual = function () {
    if (!DB.cleanResult) DB.cleanResult = { tables: [], folders: [] };
    const folders = DB.cleanResult.folders || [];
    const cur = DB.ui.cleanResFolder || '';
    const fOpts = `<option value="">（不归类）</option>` + folders.map(f => `<option value="${f.id}" ${f.id === cur ? 'selected' : ''}>${esc(f.name)}</option>`).join('');
    openModal('手工建表 · 粘贴数据',
      `<div class="field"><label>表名</label><input id="cmName" placeholder="如：税率表 / 车型系数表"></div>
       <div class="field"><label>归到文件夹</label><select id="cmFolder">${fOpts}</select></div>
       <div class="field"><label>粘贴数据（第一行是表头，Tab 或逗号分隔）</label>
         <textarea id="cmText" rows="9" style="width:100%;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:12px"
           placeholder="城市\t税率\n北京\t0.06\n上海\t0.06"></textarea></div>
       <div class="field"><label>写入方式</label><select id="cmMode">
         <option value="new">新建一张表</option>
         <option value="overwrite">覆盖同名表（整表替换）</option>
         <option value="append">追加到同名表（按列名对齐，接在末尾）</option>
       </select></div>
       <div class="hint">直接从 Excel 里框选复制粘贴即可，表头会变成字段名；纯数字也会按原样保存。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn primary" onclick="App.crManualSave()">生成</button>`);
  };

  App.crManualSave = function () {
    const name = ((document.getElementById('cmName') || {}).value || '').trim();
    const raw = (document.getElementById('cmText') || {}).value || '';
    const folderId = (document.getElementById('cmFolder') || {}).value || '';
    const mode = (document.getElementById('cmMode') || {}).value || 'new';
    if (!name) return toast('给这张表起个名字', 'err');
    const parsed = parsePaste(raw);
    if (!parsed || !parsed.fields.length) return toast('粘贴的内容解析不出来，检查一下表头和分隔符', 'err');
    if (!DB.cleanResult) DB.cleanResult = { tables: [], folders: [] };
    const tables = DB.cleanResult.tables;
    const same = tables.find(t => t.name === name);
    /* B14：显式记录目标表 id，不再取 tables 末位（覆盖/追加命中同名时末位可能是另一张表） */
    let target = null;
    /* B14：新建记录补 id:uid('r')，避免下游按 r.id 做键不稳 */
    parsed.records.forEach(r => { if (!r.id) r.id = uid('r'); });
    if (mode === 'overwrite') {
      if (!same) { // 没有同名就当新建
        target = { id: 'cr_' + Math.random().toString(36).slice(2, 9), name, _clean: true, _manual: true, folderId, fields: parsed.fields, records: parsed.records };
        tables.push(target);
        toast('没有同名表，已新建：' + name);
      } else {
        target = same;
        same.fields = parsed.fields; same.records = parsed.records; same._manual = true;
        if (!same.folderId && folderId) same.folderId = folderId;
        toast('已覆盖：' + name + '（' + parsed.records.length + ' 行）');
      }
    } else if (mode === 'append') {
      if (!same) {
        target = { id: 'cr_' + Math.random().toString(36).slice(2, 9), name, _clean: true, _manual: true, folderId, fields: parsed.fields, records: parsed.records };
        tables.push(target);
        toast('没有同名表，已新建：' + name);
      } else {
        target = same;
        const byName = {}; same.fields.forEach(f => byName[f.name] = f.id);
        let added = 0, newFields = 0;
        parsed.fields.forEach(pf => {
          if (!byName[pf.name]) {
            const nf = { id: pf.id, name: pf.name };
            same.fields.push(nf); byName[pf.name] = nf.id; newFields++;
          }
        });
        parsed.records.forEach(pr => {
          const cells = {};
          same.fields.forEach(f => cells[f.id] = '');
          Object.keys(pr.cells).forEach(k => {
            const pname = parsed.fields.find(x => x.id === k);
            if (pname && byName[pname.name]) cells[byName[pname.name]] = pr.cells[k];
          });
          same.records.push({ id: uid('r'), cells }); added++;
        });
        toast('已追加 ' + added + ' 行到 ' + name + (newFields ? '（新增 ' + newFields + ' 列）' : ''));
      }
    } else {
      let finalName = name, i = 2;
      while (tables.some(t => t.name === finalName)) finalName = name + ' (' + (i++) + ')';
      target = { id: 'cr_' + Math.random().toString(36).slice(2, 9), name: finalName, _clean: true, _manual: true, folderId, fields: parsed.fields, records: parsed.records };
      tables.push(target);
      toast('已新建表：' + finalName + '（' + parsed.records.length + ' 行 / ' + parsed.fields.length + ' 列）');
    }
    DB.ui.crTableId = target.id;
    DB.ui.view = 'cleanResult';
    App.closeModal();
    persist(); renderAll();
  };
}catch(e){console.error("[Stage] 挂载失败:",e);} })();
/* ==================================================================
   Stage 24：数据清洗「清洗方案」—— 规则流水线，可保存、可复用
   - 一个方案 = 一串步骤（拼接 / 左右关联 / 去重 / 去空 / 去空格 / 填充 / 统一写法）
   - 方案可绑定数据池文件夹；执行时一键勾全该文件夹的表，跑完直接进清洗结果
   ================================================================== */
(()=> { try{
  if (!DB.cleanPlans) DB.cleanPlans = [];

  const R = p => p + Math.random().toString(36).slice(2, 9);
  const E = x => esc(x == null ? '' : String(x));
  const mid = t => ({
    fields: t.fields.map(f => f.name),
    rows: t.records.map(r => { const o = {}; t.fields.forEach(f => o[f.name] = r.cells[f.id] ?? ''); return o; })
  });

  /* ---------------- 引擎 ---------------- */
  const CAP_REMOVED = 300, CAP_CHANGED = 400;
  const SRC_COL = '来源文件';   // 拼接时自动加的标记列，不参与去重/判空

  function recNew(op, label, inRows) {
    return { op, label, inRows, outRows: inRows, removed: [], changed: [], notes: [], removedTotal: 0, changedTotal: 0 };
  }
  function recDel(rec, idx, why, rowVals) {
    rec.removedTotal++;
    if (rec.removed.length < CAP_REMOVED) rec.removed.push({ idx, why, vals: rowVals });
  }
  function recChg(rec, idx, col, from, to) {
    rec.changedTotal++;
    if (rec.changed.length < CAP_CHANGED) rec.changed.push({ idx, col, from, to });
  }
  const rowVals = (fields, o) => fields.map(f => String(o[f] ?? ''));

  function stepUnion(srcTabs, step, pushLog, rec) {
    let fields = [];
    let rows = [];
    srcTabs.forEach(t => {
      const m = mid(t);
      m.fields.forEach(nm => { if (fields.indexOf(nm) < 0) fields.push(nm); });
    });
    if (step.addSource) fields = ['来源文件'].concat(fields);
    srcTabs.forEach(t => {
      const m = mid(t);
      rec.notes.push('「' + t.name + '」贡献 ' + m.rows.length + ' 行 · ' + m.fields.length + ' 列');
      m.rows.forEach(o => {
        const nr = {};
        fields.forEach(nm => nr[nm] = '');
        m.fields.forEach(nm => nr[nm] = o[nm]);
        if (step.addSource) nr['来源文件'] = t.name;
        rows.push(nr);
      });
    });
    rec.notes.push('列并集：' + fields.join(' / '));
    rec.outRows = rows.length;
    pushLog('纵向拼接 ' + srcTabs.length + ' 张表 → ' + rows.length + ' 行');
    return { fields, rows };
  }

  function stepJoin(cur, step, pushLog, rec) {
    const right = findTable(step.rightId);
    if (!right) { pushLog('⚠ 关联表已删除，跳过'); rec.notes.push('关联表不存在，本轮跳过'); return cur; }
    const rm = mid(right);
    const lk = step.leftKey, rk = step.rightKey || step.leftKey;
    if (cur.fields.indexOf(lk) < 0) rec.notes.push('⚠ 左表没有列「' + lk + '」，全部按未命中处理');
    const extra = [];
    rm.fields.forEach(nm => {
      if (nm === rk) {
        if (nm !== lk && cur.fields.indexOf(nm) < 0) extra.push([nm, nm]);
        return;
      }
      let target = nm;
      if (cur.fields.indexOf(target) >= 0 || extra.some(x => x[1] === target)) target = nm + '(右)';
      extra.push([nm, target]);
    });
    const idx = {};
    rm.rows.forEach(o => { const k = String(o[rk] ?? '').trim(); if (!(k in idx)) idx[k] = o; });
    const fields = cur.fields.concat(extra.map(x => x[1]));
    const rows = [];
    let hit = 0, miss = 0;
    cur.rows.forEach((o, i) => {
      const k = String(o[lk] ?? '').trim();
      const r = idx[k];
      if (r) hit++;
      else {
        miss++;
        if (rec.removed.length < CAP_REMOVED) rec.removed.push({ idx: i + 1, why: (step.how === 'inner' ? '键「' + k + '」右表无匹配 → 已删除' : '键「' + k + '」右表无匹配 → 右侧留空'), vals: rowVals(cur.fields, o) });
        if (step.how === 'inner') { rec.removedTotal++; }
      }
      if (!r && step.how === 'inner') return;
      const nr = {};
      fields.forEach(nm => nr[nm] = o[nm] !== undefined ? o[nm] : '');
      if (r) extra.forEach(([src, dst]) => nr[dst] = r[src]);
      rows.push(nr);
    });
    rec.notes.push('右表「' + right.name + '」' + rm.rows.length + ' 行，按「' + lk + '」匹配：命中 ' + hit + ' 行 / 未命中 ' + miss + ' 行');
    rec.notes.push('新增列：' + (extra.length ? extra.map(x => x[1]).join(' / ') : '无'));
    rec.outRows = rows.length;
    pushLog('左右关联「' + right.name + '」按 ' + lk + ' → 命中 ' + hit + ' 行');
    return { fields, rows };
  }

  function colList(cur, col) { return col && cur.fields.indexOf(col) >= 0 ? [col] : cur.fields; }

  function stepDedup(cur, step, pushLog, rec) {
    const by = step.by === 'all' || !step.by ? null : step.by;
    if (by && cur.fields.indexOf(by) < 0) rec.notes.push('⚠ 没有列「' + by + '」，本轮按整行去重');
    const keyCol = by && cur.fields.indexOf(by) >= 0 ? by : null;
    const seen = new Map(), keep = [];
    cur.rows.forEach((r, i) => {
      const cmp = keyCol ? [keyCol] : cur.fields.filter(f => f !== SRC_COL);
      const key = keyCol ? String(r[keyCol] ?? '').trim() : JSON.stringify(cmp.map(f => String(r[f] ?? '').trim()));
      if (seen.has(key)) {
        recDel(rec, i + 1, '与第 ' + seen.get(key) + ' 行重复' + (keyCol ? '（' + keyCol + '=' + key + '）' : ''), rowVals(cur.fields, r));
        return;
      }
      seen.set(key, i + 1); keep.push(r);
    });
    rec.outRows = keep.length;
    pushLog('去重（' + (keyCol ? '按 ' + keyCol : '整行') + '）删除 ' + (cur.rows.length - keep.length) + ' 行');
    return { fields: cur.fields, rows: keep };
  }

  function stepDropEmpty(cur, step, pushLog, rec) {
    const by = step.by && step.by !== 'all' ? step.by : null;
    if (by && cur.fields.indexOf(by) < 0) rec.notes.push('⚠ 没有列「' + by + '」，本轮按整行全空判断');
    const keyCol = by && cur.fields.indexOf(by) >= 0 ? by : null;
    const keep = [];
    cur.rows.forEach((r, i) => {
      const isEmpty = keyCol
        ? String(r[keyCol] ?? '').trim() === ''
        : cur.fields.filter(f => f !== SRC_COL).every(f => String(r[f] ?? '').trim() === '');
      if (isEmpty) { recDel(rec, i + 1, keyCol ? keyCol + ' 为空' : '整行全空', rowVals(cur.fields, r)); return; }
      keep.push(r);
    });
    rec.outRows = keep.length;
    pushLog('去空行（' + (keyCol ? keyCol + ' 为空' : '整行全空') + '）删除 ' + (cur.rows.length - keep.length) + ' 行');
    return { fields: cur.fields, rows: keep };
  }

  function stepTrim(cur, step, pushLog, rec) {
    let n = 0;
    if (step.col && cur.fields.indexOf(step.col) < 0) rec.notes.push('⚠ 没有列「' + step.col + '」，本轮改为所有列');
    cur.rows.forEach((r, i) => colList(cur, step.col).forEach(c => {
      if (typeof r[c] === 'string' && r[c] !== r[c].trim()) {
        recChg(rec, i + 1, c, r[c], r[c].trim());
        r[c] = r[c].trim(); n++;
      }
    }));
    pushLog('去空格 ' + (step.col || '所有列') + ' 修正 ' + n + ' 处');
    return cur;
  }

  function stepFill(cur, step, pushLog, rec) {
    let n = 0;
    if (step.col && cur.fields.indexOf(step.col) < 0) rec.notes.push('⚠ 没有列「' + step.col + '」，本轮改为所有列');
    cur.rows.forEach((r, i) => colList(cur, step.col).forEach(c => {
      if (r[c] === '' || r[c] == null) {
        recChg(rec, i + 1, c, '（空）', step.value ?? '');
        r[c] = step.value ?? ''; n++;
      }
    }));
    pushLog('空值填充 ' + (step.col || '所有列') + ' 共 ' + n + ' 处');
    return cur;
  }

  function stepUnify(cur, step, pushLog, rec) {
    const parts = (step.list || '').split('/').map(x => x.trim()).filter(Boolean);
    if (parts.length < 2) { pushLog('⚠ 统一写法缺少对照项，跳过'); rec.notes.push('候选写法不足两个，本轮跳过'); return cur; }
    if (cur.fields.indexOf(step.col) < 0) { rec.notes.push('⚠ 没有列「' + step.col + '」，本轮跳过'); return cur; }
    const std = parts[0]; let n = 0;
    cur.rows.forEach((r, i) => {
      const v = String(r[step.col] ?? '').trim();
      if (parts.indexOf(v) >= 0 && v !== std) { recChg(rec, i + 1, step.col, v, std); r[step.col] = std; n++; }
    });
    pushLog('统一写法 ' + step.col + ' → ' + std + ' 修正 ' + n + ' 处');
    return cur;
  }

  function stepKeep(cur, step, pushLog, rec) {
    const want = String(step.cols || '').split(/[,，、\/|]/).map(s => s.trim()).filter(Boolean);
    if (!want.length) { rec.notes.push('⚠ 没有填写要保留的列，本轮跳过'); return cur; }
    const keep = cur.fields.filter(f => want.indexOf(f) >= 0);
    const drop = cur.fields.filter(f => keep.indexOf(f) < 0);
    const missing = want.filter(w => cur.fields.indexOf(w) < 0);
    if (missing.length) rec.notes.push('⚠ 这些列不存在，已忽略：' + missing.join('、'));
    rec.notes.push('保留 ' + keep.length + ' 列：' + keep.join(' / '));
    if (drop.length) rec.notes.push('丢弃 ' + drop.length + ' 列：' + drop.join(' / '));
    const rows = cur.rows.map(r => { const o = {}; keep.forEach(k => o[k] = r[k] ?? ''); return o; });
    pushLog('只留 ' + keep.length + ' 列（丢弃 ' + drop.length + ' 列）');
    return { fields: keep, rows };
  }

  function parseConds(text) {
    return String(text || '').split('\n').map(l => l.trim()).filter(Boolean).map(l => {
      let m = l.match(/^(.+?)\s*(>=|<=|!=|<>|==|=|>|<)\s*(.*)$/);
      if (m) return { col: m[1].trim(), op: m[2], val: (m[3] || '').trim() };
      m = l.match(/^(.+?)\s*(不包含|包含|为空|非空|不含|为空值)\s*(.*)$/);
      if (m) {
        const opmap = { '不包含': '不包含', '不含': '不包含', '包含': '包含', '为空': '为空', '为空值': '为空', '非空': '非空' };
        return { col: m[1].trim(), op: opmap[m[2]], val: (m[3] || '').trim() };
      }
      return null;
    }).filter(Boolean);
  }

  function testCond(row, c) {
    const raw = row[c.col];
    const v = String(raw ?? '').trim();
    const num = x => { const n = Number(String(x).replace(/[,，\s]/g, '')); return Number.isFinite(n) ? n : null; };
    const a = num(v), b = num(c.val);
    switch (c.op) {
      case '=': case '==': return a !== null && b !== null ? a === b : v === c.val;
      case '!=': case '<>': return a !== null && b !== null ? a !== b : v !== c.val;
      case '>': return a !== null && b !== null ? a > b : v > c.val;
      case '>=': return a !== null && b !== null ? a >= b : v >= c.val;
      case '<': return a !== null && b !== null ? a < b : v < c.val;
      case '<=': return a !== null && b !== null ? a <= b : v <= c.val;
      case '包含': return v.indexOf(c.val) >= 0;
      case '不包含': return c.val === '' ? true : v.indexOf(c.val) < 0;
      case '为空': return v === '';
      case '非空': return v !== '';
    }
    return true;
  }

  function stepFilter(cur, step, pushLog, rec) {
    const conds = parseConds(step.conds);
    if (!conds.length) { rec.notes.push('⚠ 没有识别到筛选条件，本轮跳过'); return cur; }
    const bad = conds.filter(c => cur.fields.indexOf(c.col) < 0);
    if (bad.length) rec.notes.push('⚠ 这些列不存在，相关条件一律视为不满足：' + bad.map(c => c.col).join('、'));
    rec.notes.push('条件（' + (conds.length) + ' 条，全部满足才保留）：' + conds.map(c => c.col + ' ' + c.op + ' ' + (c.val || '')).join(' ｜ '));
    const keep = [];
    cur.rows.forEach((r, i) => {
      const fail = conds.find(c => cur.fields.indexOf(c.col) < 0 ? true : !testCond(r, c));
      if (fail) {
        recDel(rec, i + 1, '不满足：' + fail.col + ' ' + fail.op + ' ' + (fail.val || ''), rowVals(cur.fields, r));
        return;
      }
      keep.push(r);
    });
    rec.outRows = keep.length;
    pushLog('筛选后保留 ' + keep.length + ' 行（排除 ' + (cur.rows.length - keep.length) + ' 行）');
    return { fields: cur.fields, rows: keep };
  }

  /* ---------- 数据质量校验：只标不删，结果写进「_校验」列 ---------- */
  function parseRules(text) {
    const num = x => { const n = Number(String(x).replace(/[,，\s]/g, '')); return Number.isFinite(n) ? n : null; };
    return String(text || '').split('\n').map(l => l.trim()).filter(Boolean).map(l => {
      let m = l.match(/^(.+?)\s+(必填|非空|数值|唯一)$/);
      if (m) return { col: m[1].trim(), op: m[2] };
      m = l.match(/^(.+?)\s+(>=|<=|!=|<>|==|=|>|<)\s+(.+)$/);
      if (m) return { col: m[1].trim(), op: m[2], val: m[3].trim() };
      m = l.match(/^(.+?)\s+枚举\s*(.+)$/);
      if (m) return { col: m[1].trim(), op: '枚举', val: m[2].trim() };
      m = l.match(/^(.+?)\s+包含\s+(.+)$/);
      if (m) return { col: m[1].trim(), op: '包含', val: m[2].trim() };
      return null;
    }).filter(Boolean);
  }

  function stepValidate(cur, step, pushLog, rec) {
    const rules = parseRules(step.rules);
    if (!rules.length) { rec.notes.push('⚠ 没有识别到校验规则，本轮跳过'); return cur; }
    const missing = rules.filter(r => cur.fields.indexOf(r.col) < 0).map(r => r.col);
    if (missing.length) rec.notes.push('⚠ 这些列不存在，相关规则已忽略：' + missing.join('、'));
    const use = rules.filter(r => cur.fields.indexOf(r.col) >= 0);
    rec.notes.push('规则（' + use.length + ' 条）：' + use.map(r => r.col + ' ' + r.op + (r.val ? ' ' + r.val : '')).join(' ｜ '));
    const num = x => { const n = Number(String(x).replace(/[,，\s]/g, '')); return Number.isFinite(n) ? n : null; };
    const uniq = {};
    const problems = [];
    cur.rows.forEach((row, idx) => {
      const issues = [];
      use.forEach(r => {
        const v = String(row[r.col] ?? '').trim();
        const nv = num(v);
        if (r.op === '必填' || r.op === '非空') { if (!v) issues.push(r.col + ' 为空'); }
        else if (r.op === '数值') { if (v !== '' && nv === null) issues.push(r.col + ' 不是数字（' + v + '）'); }
        else if (r.op === '枚举') {
          const opts = r.val.split(/[\/、|]/).map(x => x.trim()).filter(Boolean);
          if (v && opts.indexOf(v) < 0) issues.push(r.col + ' 不在枚举（' + v + '）');
        }
        else if (r.op === '包含') { if (v && v.indexOf(r.val) < 0) issues.push(r.col + ' 不含「' + r.val + '」'); }
        else if (['>=', '<=', '>', '<', '='].indexOf(r.op) >= 0) {
          const b = num(r.val);
          if (v === '') issues.push(r.col + ' 为空');
          else if (nv === null || b === null) issues.push(r.col + ' 无法比较（' + v + '）');
          else if (r.op === '>=' && !(nv >= b)) issues.push(r.col + ' ' + nv + ' 小于 ' + b);
          else if (r.op === '<=' && !(nv <= b)) issues.push(r.col + ' ' + nv + ' 大于 ' + b);
          else if (r.op === '>' && !(nv > b)) issues.push(r.col + ' ' + nv + ' 未大于 ' + b);
          else if (r.op === '<' && !(nv < b)) issues.push(r.col + ' ' + nv + ' 未小于 ' + b);
          else if (r.op === '=' && nv !== b) issues.push(r.col + ' ' + nv + ' 不等于 ' + b);
        }
        else if (r.op === '唯一') {
          const key = r.col + '|' + v;
          if (v) { if (uniq[key] !== undefined) issues.push(r.col + ' 重复（首次出现在第 ' + (uniq[key] + 1) + ' 行）'); else uniq[key] = idx; }
        }
      });
      problems.push(issues);
    });
    const badRows = problems.filter(x => x.length).length;
    const fname = '_校验';
    const fields = cur.fields.indexOf(fname) >= 0 ? cur.fields : cur.fields.concat([fname]);
    const rows = cur.rows.map((r, idx) => { const o = Object.assign({}, r); o[fname] = problems[idx].length ? problems[idx].join('；') : ''; return o; });
    rec.notes.push('校验结果：' + badRows + ' 行有问题，已写进「' + fname + '」列（空 = 通过）');
    rec.violations = rec.violations || [];
    cur.rows.forEach((r, idx) => { if (problems[idx].length && rec.violations.length < CAP_REMOVED) rec.violations.push({ idx: idx + 1, why: problems[idx].join('；'), vals: rowVals(cur.fields, r) }); });
    rec.outRows = rows.length;
    rec.colsAfter = fields.length;
    pushLog('质量校验：' + badRows + ' 行不合规（详见「' + fname + '」列）');
    return { fields: fields, rows: rows };
  }

  function runPlan(plan, srcTabs) {
    const logs = [];
    const report = { planName: plan.name, at: Date.now(), src: srcTabs.map(t => ({ name: t.name, rows: t.records.length })), steps: [] };
    const pushLog = m => logs.push(m);
    if (!srcTabs.length) return { mid: null, logs: ['没有可用的源表'], report };
    let cur = null;
    (plan.steps || []).forEach(st => {
      const inRows = cur ? cur.rows.length : srcTabs.reduce((n, t) => n + t.records.length, 0);
      const rec = recNew(st.op, stepLabel(st), inRows);
      report.steps.push(rec);
      if (st.op === 'union') {
        cur = stepUnion(srcTabs, st, pushLog, rec);
        return;
      }
      if (!cur) cur = mid(srcTabs[0]);
      if (st.op === 'join') { cur = stepJoin(cur, st, pushLog, rec); rec.outRows = cur.rows.length; }
      else if (st.op === 'dedup') cur = stepDedup(cur, st, pushLog, rec);
      else if (st.op === 'dropEmpty') cur = stepDropEmpty(cur, st, pushLog, rec);
      else if (st.op === 'trim') { cur = stepTrim(cur, st, pushLog, rec); rec.outRows = cur.rows.length; }
      else if (st.op === 'fill') { cur = stepFill(cur, st, pushLog, rec); rec.outRows = cur.rows.length; }
      else if (st.op === 'unify') { cur = stepUnify(cur, st, pushLog, rec); rec.outRows = cur.rows.length; }
      else if (st.op === 'keep') { cur = stepKeep(cur, st, pushLog, rec); rec.outRows = cur.rows.length; rec.colsAfter = cur.fields.length; }
      else if (st.op === 'filter') cur = stepFilter(cur, st, pushLog, rec);
      else if (st.op === 'validate') { cur = stepValidate(cur, st, pushLog, rec); rec.outRows = cur.rows.length; rec.colsAfter = cur.fields.length; }
    });
    if (!cur) cur = mid(srcTabs[0]);
    report.outRows = cur.rows.length;
    report.outCols = cur.fields.length;
    return { mid: cur, logs, report };
  }

  window._DW_RUNPLAN = runPlan;   /* 供数据关联的自动清洗复用 */

  function saveAsTable(m, name, folderId) {
    const fields = m.fields.map(nm => ({ id: R('f'), name: nm, type: '' }));
    const records = m.rows.map(o => {
      const cells = {};
      fields.forEach(f => cells[f.id] = o[f.name] ?? '');
      return { id: R('r'), cells };
    });
    if (!DB.cleanResult) DB.cleanResult = { tables: [], folders: [] };
    let finalName = name, i = 2;
    while (DB.cleanResult.tables.some(t => t.name === finalName)) finalName = name + ' (' + (i++) + ')';
    const t = { id: 'cr_' + R(''), name: finalName, _clean: true, _plan: true, folderId: folderId || '', fields, records };
    DB.cleanResult.tables.push(t);
    return t;
  }

  /* ---------------- 方案卡片（插到数据清洗页） ---------------- */
  const OPL = { union: '纵向拼接', join: '左右关联', dedup: '去重', dropEmpty: '去空行', trim: '去空格', fill: '空值填充', unify: '统一写法', keep: '只保留指定列', filter: '按条件筛选行', validate: '数据质量校验（只标不删）' };

  function stepLabel(st) {
    if (st.op === 'union') return OPL.union + '（执行时选中的所有表）' + (st.addSource ? ' + 来源列' : '');
    if (st.op === 'join') { const t = findTable(st.rightId); return OPL.join + '「' + (t ? t.name : '表已删') + '」按 ' + st.leftKey + (st.how === 'inner' ? ' · 仅匹配' : ''); }
    if (st.op === 'dedup') return OPL.dedup + '（' + (st.by && st.by !== 'all' ? '按 ' + st.by : '整行') + '）';
    if (st.op === 'dropEmpty') return OPL.dropEmpty + '（' + (st.by && st.by !== 'all' ? st.by + ' 为空' : '整行全空') + '）';
    if (st.op === 'trim') return OPL.trim + '（' + (st.col || '所有列') + '）';
    if (st.op === 'fill') return OPL.fill + '（' + (st.col || '所有列') + ' → ' + (st.value || '空') + '）';
    if (st.op === 'unify') return OPL.unify + '（' + st.col + ' → ' + (st.list || '').split('/')[0] + '）';
    if (st.op === 'keep') return OPL.keep + '（' + String(st.cols || '').split(/[,，、\/|]/).filter(s => s.trim()).length + ' 列）';
    if (st.op === 'filter') return OPL.filter + '（' + parseConds(st.conds).length + ' 条条件）';
    if (st.op === 'validate') return OPL.validate + '（' + parseRules(st.rules).length + ' 条规则）';
    return st.op;
  }

  function planCardHTML() {
    const plans = DB.cleanPlans || [];
    const rows = plans.map(p => {
      const f = p.folderId ? (DB.folders || []).find(x => x.id === p.folderId) : null;
      return `<div style="display:flex;align-items:center;gap:10px;padding:9px 0;border-bottom:1px solid var(--line);flex-wrap:wrap">
        <div style="min-width:150px"><b style="font-size:13px">${E(p.name)}</b>
          <div style="font-size:11px;color:var(--txt3);margin-top:2px">${p.steps.length} 步${f ? ' · 文件夹：' + E(f.name) : ' · 不绑定文件夹'}</div></div>
        <div style="flex:1;min-width:200px;font-size:11.5px;color:var(--txt2)">${p.steps.map((s, i) => (i + 1) + '. ' + E(stepLabel(s))).join(' ｜ ')}</div>
        <div style="display:flex;gap:6px">
          <button class="btn sm primary" onclick="App.cpRun('${p.id}')">按此方案清洗</button>
          <button class="btn sm" onclick="App.cpEdit('${p.id}')">编辑</button>
          <button class="btn sm" onclick="App.cpDel('${p.id}')">删除</button>
        </div></div>`;
    }).join('');
    return `<div class="card" style="margin-bottom:14px">
      <div style="display:flex;align-items:center;justify-content:space-between">
        <h3 style="margin:0">清洗方案 <span style="color:var(--txt3);font-size:11px;font-weight:400">一次配好，之后同类数据一键跑</span></h3>
        <button class="btn sm primary" onclick="App.cpEdit()">＋ 新建方案</button></div>
      ${plans.length ? '<div style="margin-top:8px">' + rows + '</div>' :
        '<div class="hint" style="margin-top:8px">还没有方案。比如：拼接本月运单 → 整行去重 → 去空行 → 去空格，配好后每次选表点一下就出结果。</div>'}
    </div>`;
  }

  function ensurePlanCard() {
    if (DB.ui.view !== 'clean') return;
    const body = document.getElementById('wsBody');
    if (!body || body.querySelector('.plan-card')) return;
    const holder = document.createElement('div');
    holder.innerHTML = planCardHTML();
    const card = holder.firstElementChild;
    if (!card) return;
    card.className = card.className + ' plan-card';
    body.insertBefore(card, body.firstChild || null);
  }
  window.ensurePlanCard = ensurePlanCard;
  window._cpHTML = planCardHTML;
  try {
    const obs = new MutationObserver(() => { try { ensurePlanCard(); } catch (e) { window._cpErr = e.message; } });
    /* B19：收窄到 wsBody，避免常驻整棵 body 子树遍历 */
    const target=document.getElementById('wsBody')||document.body;
    document.addEventListener('DOMContentLoaded', () => { try { obs.observe(target, { childList: true, subtree: true }); } catch (e) { } });
    if (document.body) obs.observe(target, { childList: true, subtree: true });
  } catch (e) { window._cpErr = e.message; }
  /* 说明：原先这里还有一个 800ms 的 setInterval 轮询，现已移除。
     方案卡片改由「渲染后钩子（见 Stage 22 的 renderAll 包装）+ 上面的 MutationObserver」驱动。 */

  /* ---------------- 方案编辑 ---------------- */
  App.cpEdit = function (id) {
    const p = id ? (DB.cleanPlans || []).find(x => x.id === id) : null;
    window._cpDraft = p ? JSON.parse(JSON.stringify(p)) : { id: '', name: '', folderId: '', steps: [] };
    cpMain();
  };

  function cpMain() {
    const d = window._cpDraft;
    const folderOpts = `<option value="">（不绑定文件夹）</option>` + (DB.folders || []).map(f =>
      `<option value="${f.id}" ${d.folderId === f.id ? 'selected' : ''}>${E(f.name)}</option>`).join('');
    const stepRows = d.steps.length ? d.steps.map((s, i) => `
      <div style="display:flex;align-items:center;gap:8px;padding:7px 0;border-bottom:1px solid var(--line);font-size:12.5px">
        <span style="width:20px;color:var(--txt3)">${i + 1}</span>
        <span style="flex:1">${E(stepLabel(s))}</span>
        <span class="mini-ic" onclick="App.cpMove(${i},-1)">↑</span>
        <span class="mini-ic" onclick="App.cpMove(${i},1)">↓</span>
        <span class="mini-ic" onclick="App.cpDropStep(${i})">✕</span>
      </div>`).join('') : `<div class="hint">还没有步骤，点下面「＋ 添加步骤」。</div>`;

    openModal('清洗方案 · 配置',
      `<div class="field"><label>方案名称</label><input id="cpName" value="${E(d.name)}" placeholder="如：运单月表合并清洗"></div>
       <div class="field"><label>绑定文件夹（可选，执行时自动勾选里面的表）</label><select id="cpFolder">${folderOpts}</select></div>
       <div class="field"><label>步骤（从上往下依次执行）</label></div>
       <div style="border:1px solid var(--line);border-radius:8px;padding:4px 10px;max-height:200px;overflow:auto">${stepRows}</div>
       <button class="btn sm" style="margin-top:10px" onclick="App.cpAddStep()">＋ 添加步骤</button>
       <div class="hint" style="margin-top:10px">第一个步骤若选「纵向拼接」，会把你执行时选中的所有表合成一张；其它步骤都作用在合成的结果上。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.cpSave()">保存方案</button>`);
  }

  App._cpSync = function () {
    const n = document.getElementById('cpName'), f = document.getElementById('cpFolder');
    if (n) window._cpDraft.name = n.value.trim();
    if (f) window._cpDraft.folderId = f.value;
  };

  App.cpMove = function (i, dir) {
    App._cpSync();
    const a = window._cpDraft.steps;
    const j = i + dir;
    if (j < 0 || j >= a.length) return;
    const tmp = a[i]; a[i] = a[j]; a[j] = tmp;
    cpMain();
  };
  App.cpDropStep = function (i) { App._cpSync(); window._cpDraft.steps.splice(i, 1); cpMain(); };

  App.cpSave = function () {
    const d = window._cpDraft;
    const nm = ((document.getElementById('cpName') || {}).value || '').trim();
    const fid = (document.getElementById('cpFolder') || {}).value || '';
    if (!nm) return toast('给方案起个名字', 'err');
    if (!d.steps.length) return toast('至少加一个步骤', 'err');
    d.name = nm; d.folderId = fid;
    let hit = d.id ? DB.cleanPlans.find(x => x.id === d.id) : null;
    if (hit) { hit.name = nm; hit.folderId = fid; hit.steps = d.steps; }
    else { d.id = 'pl_' + R(''); DB.cleanPlans.push({ id: d.id, name: nm, folderId: fid, steps: d.steps, at: Date.now() }); }
    persist(); closeModal(); renderAll();
    toast('方案已保存：' + nm);
  };

  App.cpDel = function (id) {
    const p = DB.cleanPlans.find(x => x.id === id); if (!p) return;
    openModal('删除方案', `<div class="desc">确定删除「${E(p.name)}」？方案只是规则，不删任何数据表。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button>
       <button class="btn primary" onclick="App.cpDelDo('${id}')">删除</button>`);
  };
  App.cpDelDo = function (id) {
    DB.cleanPlans = DB.cleanPlans.filter(x => x.id !== id);
    persist(); closeModal(); renderAll(); toast('已删除方案');
  };

  /* ---------------- 步骤编辑 ---------------- */
  App.cpAddStep = function () { App._cpSync(); window._cpNew = { op: 'union', addSource: true, how: 'left' }; cpStepForm(); };

  function tableOpts(sel) {
    const list = allTables();
    return list.map(t => `<option value="${t.id}" ${t.id === sel ? 'selected' : ''}>${E(t.name)}（${t.records.length} 行）</option>`).join('');
  }
  function colInput(id, val, ph) {
    return `<input id="${id}" value="${E(val || '')}" placeholder="${ph || '列名，如：运单号'}">`;
  }

  function cpStepForm() {
    const n = window._cpNew;
    let params = '';
    if (n.op === 'union') {
      params = `<div class="field"><label><input type="checkbox" id="cpAddSrc" ${n.addSource ? 'checked' : ''} style="width:auto"> 追加一列「来源文件」，标明每行来自哪张表</label></div>`;
    } else if (n.op === 'join') {
      params = `<div class="field"><label>关联哪张表（右表）</label><select id="cpRight">${tableOpts(n.rightId)}</select></div>
        <div class="field"><label>左表关联列</label>${colInput('cpLK', n.leftKey, '如：运单号')}</div>
        <div class="field"><label>右表关联列（留空=与左列同名）</label>${colInput('cpRK', n.rightKey, '')}</div>
        <div class="field"><label>连接方式</label><select id="cpHow">
          <option value="left" ${n.how !== 'inner' ? 'selected' : ''}>左连接（保留左表全部行）</option>
          <option value="inner" ${n.how === 'inner' ? 'selected' : ''}>内连接（只保留匹配上的行）</option></select></div>`;
    } else if (n.op === 'dedup') {
      params = `<div class="field"><label>去重依据</label><select id="cpBy">
        <option value="all" ${!n.by || n.by === 'all' ? 'selected' : ''}>整行完全相同才算重复</option>
        <option value="col" ${n.by && n.by !== 'all' ? 'selected' : ''}>按某一列</option></select></div>
        <div class="field"><label>该列名（选"按某一列"时填）</label>${colInput('cpByCol', n.by && n.by !== 'all' ? n.by : '', '如：运单号')}</div>`;
    } else if (n.op === 'dropEmpty') {
      params = `<div class="field"><label>去空依据</label><select id="cpDropBy">
        <option value="all" ${!n.by || n.by === 'all' ? 'selected' : ''}>整行全空才删</option>
        <option value="col" ${n.by && n.by !== 'all' ? 'selected' : ''}>该列为空就删这行</option></select></div>
        <div class="field"><label>该列名（选"该列为空"时填）</label>${colInput('cpDropCol', n.by && n.by !== 'all' ? n.by : '', '如：运单号')}</div>`;
    } else if (n.op === 'trim') {
      params = `<div class="field"><label>去空格的列（留空=所有列）</label>${colInput('cpCol', n.col, '留空即可')}</div>`;
    } else if (n.op === 'fill') {
      params = `<div class="field"><label>要填充的列（留空=所有列）</label>${colInput('cpCol', n.col, '如：城市')}</div>
        <div class="field"><label>填成什么</label>${colInput('cpValue', n.value, '如：未知 / 0')}</div>`;
    } else if (n.op === 'unify') {
      params = `<div class="field"><label>要统一的列</label>${colInput('cpCol', n.col, '如：城市')}</div>
        <div class="field"><label>候选写法（用 / 分隔，第一个是标准写法）</label>${colInput('cpList', n.list, '北京/北京市/beijing')}</div>`;
    } else if (n.op === 'keep') {
      params = `<div class="field"><label>要保留的列名（用逗号分隔，没写的列会被丢掉）</label>
        <textarea id="cpCols" rows="3" style="width:100%;font-size:12.5px" placeholder="运单号, 城市, 日期, 重量">${E(n.cols || '')}</textarea></div>
        <div class="hint">列名要和数据里一致；不存在或写错的列会自动忽略，不会报错。</div>`;
    } else if (n.op === 'filter') {
      params = `<div class="field"><label>筛选条件（一行一条，多条必须全部满足）</label>
        <textarea id="cpConds" rows="5" style="width:100%;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:12px"
          placeholder="城市 包含 北京\n价格 >= 5\n运单号 非空">${E(n.conds || '')}</textarea></div>
        <div class="hint">可用运算符：= &nbsp;!= &nbsp;&gt; &nbsp;&gt;= &nbsp;&lt; &nbsp;&lt;= &nbsp;包含 &nbsp;不包含 &nbsp;为空 &nbsp;非空。数字会自动按数值比较。</div>`;
    } else if (n.op === 'validate') {
      params = `<div class="field"><label>校验规则（一行一条）</label>
        <textarea id="cpRules" rows="6" style="width:100%;font-family:ui-monospace,Menlo,Consolas,monospace;font-size:12px"
          placeholder="运单号 必填\n重量 >= 0\n城市 枚举 北京/上海/广州\n运单号 唯一\n单价 数值">${E(n.rules || '')}</textarea></div>
        <div class="hint">写法：<b>列名 必填</b> / <b>列名 数值</b> / <b>列名 唯一</b> / <b>列名 &gt;= 值</b> / <b>列名 枚举 A/B/C</b> / <b>列名 包含 xx</b>。<br>不删行，问题写到结果表的「_校验」列，之后筛那一列就能挑出问题行。建议放在最后一步。</div>`;
    }
    const opOpts = Object.keys(OPL).map(k => `<option value="${k}" ${n.op === k ? 'selected' : ''}>${OPL[k]}</option>`).join('');
    openModal('添加清洗步骤',
      `<div class="field"><label>这一步做什么</label><select id="cpOp" onchange="App.cpStepOpChange()">${opOpts}</select></div>
       <div id="cpParams">${params}</div>`,
      `<button class="btn" onclick="App.cpStepBack()">返回</button><button class="btn primary" onclick="App.cpStepConfirm()">确定</button>`);
  }

  App.cpStepOpChange = function () {
    const v = (document.getElementById('cpOp') || {}).value;
    window._cpNew = Object.assign({ addSource: true, how: 'left' }, { op: v });
    cpStepForm();
  };
  App.cpStepBack = function () { App._cpSync(); cpMain(); };

  App.cpStepConfirm = function () {
    const n = window._cpNew;
    const g = id => ((document.getElementById(id) || {}).value || '').trim();
    const st = { op: n.op };
    if (n.op === 'union') st.addSource = !!document.getElementById('cpAddSrc').checked;
    else if (n.op === 'join') {
      st.rightId = g('cpRight'); st.leftKey = g('cpLK'); st.rightKey = g('cpRK') || st.leftKey; st.how = g('cpHow') || 'left';
      if (!st.leftKey) return toast('填一下左表关联列', 'err');
    } else if (n.op === 'dedup') {
      st.by = g('cpBy') === 'col' ? g('cpByCol') : 'all';
      if (g('cpBy') === 'col' && !st.by) return toast('填一下按哪列去重', 'err');
    } else if (n.op === 'dropEmpty') {
      st.by = g('cpDropBy') === 'col' ? g('cpDropCol') : 'all';
      if (g('cpDropBy') === 'col' && !st.by) return toast('填一下按哪列为空来删', 'err');
    } else if (n.op === 'trim') st.col = g('cpCol');
    else if (n.op === 'fill') { st.col = g('cpCol'); st.value = g('cpValue'); }
    else if (n.op === 'unify') {
      st.col = g('cpCol'); st.list = g('cpList');
      if (!st.col) return toast('填一下要统一的列', 'err');
      if (st.list.split('/').filter(Boolean).length < 2) return toast('候选写法至少两个，用 / 分隔', 'err');
    }
    else if (n.op === 'keep') {
      st.cols = g('cpCols');
      if (!st.cols) return toast('填一下要保留哪些列', 'err');
    }
    else if (n.op === 'filter') {
      st.conds = g('cpConds');
      if (!parseConds(st.conds).length) return toast('没识别到条件，格式像：价格 >= 5', 'err');
    }
    else if (n.op === 'validate') {
      st.rules = g('cpRules');
      if (!parseRules(st.rules).length) return toast('没识别到规则，格式像：重量 >= 0', 'err');
    }
    App._cpSync();
    window._cpDraft.steps.push(st);
    cpMain();
  };

  /* ---------------- 执行 ---------------- */
  App.cpRun = function (id) {
    const p = DB.cleanPlans.find(x => x.id === id); if (!p) return;
    if (!DB.pool.length) return toast('数据池还没有表', 'err');
    const pre = p.folderId ? DB.pool.filter(t => t.folderId === p.folderId) : DB.pool;
    const preIds = pre.map(t => t.id);
    const checks = DB.pool.map(t => `<label style="display:block;padding:5px 0;font-weight:400"><input type="checkbox" class="cpck" value="${t.id}" ${preIds.indexOf(t.id) >= 0 ? 'checked' : ''} style="width:auto"> ${E(t.name)} （${t.records.length} 行，${t.fields.length} 列）</label>`).join('');
    const f = p.folderId ? (DB.folders || []).find(x => x.id === p.folderId) : null;
    openModal('按方案清洗 · ' + p.name,
      `<div class="desc">${p.steps.map((s, i) => (i + 1) + '. ' + E(stepLabel(s))).join('<br>')}</div>
       ${f ? `<div class="hint">已默认勾选文件夹「${E(f.name)}」里的表。</div>` : ''}
       <div class="field" style="margin-top:10px"><label>本次用哪些表（至少一张）</label></div>
       <div style="max-height:220px;overflow:auto;border:1px solid var(--line);border-radius:8px;padding:8px">${checks}</div>
       <div class="field" style="margin-top:10px"><label>结果表名称</label><input id="cpOutName" value="${E(p.name)}_${new Date().toISOString().slice(0, 10)}"></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.cpRunDo('${p.id}')">开始清洗</button>`);
  };

  App.cpRunDo = function (id) {
    const p = DB.cleanPlans.find(x => x.id === id); if (!p) return;
    const ids = Array.from(document.querySelectorAll('.cpck:checked')).map(x => x.value);
    if (!ids.length) return toast('至少勾一张表', 'err');
    const tabs = ids.map(i => byId(DB.pool, i)).filter(Boolean);
    const outName = ((document.getElementById('cpOutName') || {}).value || p.name).trim();
    snapshot();
    let res;
    try { res = runPlan(p, tabs); } catch (e) { return toast('清洗出错了：' + e.message, 'err'); }
    const t = saveAsTable(res.mid, outName, p.folderId || '');
    try {
      const rp = res.report || {};
      rp.outName = t.name; rp.inRows = tabs.reduce((n, x) => n + x.records.length, 0);
      rp.outRows = t.records.length; rp.outCols = t.fields.length;
      t._planReport = rp;
      const p2 = DB.cleanPlans.find(x => x.id === p.id);
      if (p2) { p2.lastRun = Date.now(); p2.lastTableId = t.id; }
    } catch (e) { }
    DB.ui.view = 'cleanResult'; DB.ui.crTableId = t.id;
    persist(); closeModal(); renderAll();
    try { window._DW_EXT.AUDIT('清洗方案', p.name + ' → ' + t.name + '（' + t.records.length + ' 行）'); } catch (e) { }
    const steps = (t._planReport && t._planReport.steps) || [];
    const lines = steps.map((s, i) => {
      const d = s.inRows - s.outRows, c = s.changedTotal || 0;
      return `<div style="display:flex;gap:8px;padding:6px 0;border-bottom:1px solid var(--line)">
        <span style="color:var(--txt3);min-width:18px">${i + 1}</span>
        <span style="flex:1">${E(s.label)}</span>
        <span style="color:var(--txt3);font-size:11.5px">${s.inRows}→${s.outRows}${d > 0 ? ' · 删 ' + d : ''}${c ? ' · 改 ' + c : ''}</span></div>`;
    }).join('');
    openModal('清洗完成 · ' + t.name,
      `<div class="desc">原表没动，结果已放进「清洗结果」。下面每一步都能点开看具体删了哪些行、改了什么。</div>
       <div style="font-size:12.5px;line-height:1.6;margin-top:8px">${lines || '<div class="hint">没有步骤明细</div>'}</div>
       <div style="margin-top:10px;font-size:12.5px;color:var(--txt)">输入 ${t._planReport ? t._planReport.inRows : '—'} 行 → 输出 ${t.records.length} 行 · ${t.fields.length} 列</div>`,
      `<button class="btn" onclick="App.closeModal()">关闭</button>
       <button class="btn primary" onclick="App.cpShowReport('${t.id}')">查看清洗明细</button>`);
  };

  /* ---------------- 清洗明细报告 ---------------- */
  const fmtVal = v => { v = String(v == null ? '' : v); return v === '' ? '（空）' : v; };

  App.cpShowReport = function (tid) {
    const t = byId((DB.cleanResult || {}).tables, tid);
    if (!t || !t._planReport) return toast('这张表没有清洗明细（可能是手工建的或从数据池确认的）', 'err');
    const rp = t._planReport;
    const srcLine = (rp.src || []).map(x => x.name + '（' + x.rows + ' 行）').join('、');
    const stepsHTML = (rp.steps || []).map((s, i) => {
      const d = s.inRows - s.outRows;
      let inner = '';
      if (s.notes && s.notes.length) inner += `<div style="color:var(--txt2);font-size:12px;line-height:1.8">${s.notes.map(n => '· ' + E(n)).join('<br>')}</div>`;
      if (s.removedTotal || (s.removed && s.removed.length)) {
        inner += `<div style="margin-top:8px;font-size:12px;color:var(--txt2)">删除/未匹配 ${s.removedTotal} 行${s.removedTotal > s.removed.length ? '（下面只列前 ' + s.removed.length + ' 条）' : ''}</div>
          <div class="tbl-wrap" style="margin-top:6px;max-height:220px;overflow:auto"><table class="tbl">
          <thead><tr><th style="width:52px">行号</th><th style="width:190px">原因</th><th>该行数据</th></tr></thead><tbody>
          ${s.removed.map(r => `<tr><td style="color:var(--txt3)">${r.idx}</td><td style="color:#ffb84d;font-size:11.5px">${E(r.why)}</td><td style="font-size:11.5px">${r.vals.map(v => E(fmtVal(v))).join(' ｜ ')}</td></tr>`).join('')}
          </tbody></table></div>`;
      }
      if (s.changedTotal || (s.changed && s.changed.length)) {
        inner += `<div style="margin-top:8px;font-size:12px;color:var(--txt2)">改动 ${s.changedTotal} 处${s.changedTotal > s.changed.length ? '（下面只列前 ' + s.changed.length + ' 条）' : ''}</div>
          <div class="tbl-wrap" style="margin-top:6px;max-height:220px;overflow:auto"><table class="tbl">
          <thead><tr><th style="width:52px">行号</th><th style="width:120px">列</th><th style="width:170px">原值</th><th>新值</th></tr></thead><tbody>
          ${s.changed.map(c => `<tr><td style="color:var(--txt3)">${c.idx}</td><td>${E(c.col)}</td><td style="color:var(--txt3)">${E(fmtVal(c.from))}</td><td style="color:var(--accent)">${E(fmtVal(c.to))}</td></tr>`).join('')}
          </tbody></table></div>`;
      }
      if (!inner) inner = '<div class="hint" style="font-size:12px">这一步没有删除或改动任何数据。</div>';
      return `<details ${i === 0 ? 'open' : ''} style="margin-bottom:8px;border:1px solid var(--line);border-radius:8px;padding:8px 10px">
        <summary style="cursor:pointer;font-size:13px"><b>${i + 1}. ${E(s.label)}</b>
          <span style="color:var(--txt3);font-weight:400;font-size:11.5px;margin-left:6px">${s.inRows} 行 → ${s.outRows} 行${d > 0 ? ' · 删 ' + d : ''}${s.changedTotal ? ' · 改 ' + s.changedTotal : ''}</span></summary>
        <div style="margin-top:8px">${inner}</div></details>`;
    }).join('');
    openModal('清洗明细 · ' + t.name,
      `<div style="font-size:12px;color:var(--txt3)">方案：${E(rp.planName || '—')} ｜ 时间：${new Date(rp.at || Date.now()).toLocaleString('zh-CN')}</div>
       <div style="font-size:12px;color:var(--txt2);margin-top:4px">源表：${E(srcLine || '—')}</div>
       <div style="font-size:12.5px;color:var(--txt);margin:8px 0 12px">合计：${rp.inRows} 行 → ${rp.outRows} 行 · ${rp.outCols} 列</div>
       ${stepsHTML || '<div class="hint">没有步骤明细</div>'}`,
      `<button class="btn primary" onclick="App.closeModal()">关闭</button>`);
  };

  window._cpPlans = () => DB.cleanPlans;
}catch(e){console.error("[Stage] 挂载失败:",e);} })();

/* ==================================================================
   P0 通用能力增强（2026-11-29）
   ------------------------------------------------------------------
   ① 拆列 / 合并列          ② 冻结表头 + 列宽记忆
   ③ 表内即时筛选           ④ 导出 xlsx
   ⑤ 同比 / 环比            ⑥ Top-N / 排名 / 分位数
   ⑦ 模板中心               ⑧ 单表版本与血缘
   （第 ⑨ 项「数据质量校验步骤」已并入清洗方案引擎，不在这里）
   入口统一挂在渲染后钩子 window._p0AfterRender（由 renderAll 调用）
   ================================================================== */
try{ (() => {
  const A = App;   /* 同一文件作用域，App 是全局 const */
  const $ = id => document.getElementById(id);
  const E = s => esc(s);
  const T = (m, t) => { try { toast(m, t || ''); } catch (e) { } };

  /* ---------------- 样式：冻结表头 / 筛选条 / 列宽把手 ---------------- */
  const CSS = `
  .tbl-wrap thead th{position:sticky;top:0;z-index:2;background:linear-gradient(180deg,#1e2740,#161d31);box-shadow:inset 0 -1px 0 var(--line)}
  .p0-qbar{display:flex;align-items:center;gap:8px;margin:10px 0 2px}
  .p0-qbar input{flex:1;min-width:120px;padding:7px 10px;border-radius:8px;border:1px solid var(--line);
    background:rgba(13,18,33,.7);color:var(--txt);font-size:12.5px;outline:none}
  .p0-qbar input:focus{border-color:var(--line2)}
  .p0-qbar .cnt{font-size:11.5px;color:var(--txt3);white-space:nowrap}
  .p0-tag{font-size:10.5px;padding:1px 6px;border-radius:6px;background:rgba(124,156,255,.16);color:var(--accent);margin-left:6px}
  .p0-num{font-variant-numeric:tabular-nums}
  .p0-box{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-bottom:8px}
  `;
  function injectCSS() {
    if ($('p0css')) return;
    const s = document.createElement('style'); s.id = 'p0css'; s.textContent = CSS;
    document.head.appendChild(s);
  }

  /* ---------------- 取当前页与读写单元格 ---------------- */
  function curP() { try { return curPage(); } catch (e) { return null; } }
  function getV(p, fid, i) {
    if (p.extraCells && p.extraCells[fid] && p.extraCells[fid][i] !== undefined) return p.extraCells[fid][i];
    const s = pageSource(p);
    if (s && s.records[i] && s.records[i].cells[fid] !== undefined) return s.records[i].cells[fid];
    return '';
  }
  function setV(p, fid, i, v) {
    if (p.extraCells && p.extraCells[fid] && p.extraCells[fid][i] !== undefined) { p.extraCells[fid][i] = v; return; }
    const s = pageSource(p);
    if (s && s.records[i]) { s.records[i].cells[fid] = v; return; }
    p.extraCells = p.extraCells || {}; p.extraCells[fid] = p.extraCells[fid] || {};
    p.extraCells[fid][i] = v;
  }
  function addCol(p, name, type) {
    p.extraFields = p.extraFields || [];
    let n = name, k = 2;
    while (p.extraFields.some(f => f.name === n) || (pageSource(p) && (pageSource(p).fields || []).some(f => f.name === n))) n = name + ' ' + (k++);
    const id = 'lf_' + Math.random().toString(36).slice(2, 9);
    p.extraFields.push({ id: id, name: n, type: type || 'text' });
    return id;
  }

  /* ==================== ① 拆列 ==================== */
  A.p0Split = function () {
    const p = curP(); if (!p) return T('先打开一张数据表', 'err');
    const fs = window._FLD.localFields(p);
    if (!fs.length) return T('这张表还没有列', 'err');
    openModal('拆列 · 按分隔符分成两列',
      `<div class="field"><label>要拆的列</label><select id="p0spCol">${fs.map(f => `<option value="${f.id}">${E(f.name)}</option>`).join('')}</select></div>
       <div class="field"><label>分隔符</label><input id="p0spSep" value="-" placeholder="如 - 或 空格 或 _"></div>
       <div class="field"><label>两列的名字（逗号分开）</label><input id="p0spNames" placeholder="如 省,市"></div>
       <div class="hint">只在第一个分隔符处切一次。没有分隔符的行，第二列为空。原列保留不动。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.p0SplitDo()">拆</button>`);
  };
  A.p0SplitDo = function () {
    const p = curP(); const col = $('p0spCol').value, sep = $('p0spSep').value, names = $('p0spNames').value;
    if (!sep) return T('填一个分隔符', 'err');
    const nm = names.split(/[,，]/).map(s => s.trim()).filter(Boolean);
    if (nm.length < 2) return T('两个列名都要填，用逗号分开', 'err');
    const n = pageRowCount(p), a = addCol(p, nm[0]), b = addCol(p, nm[1]);
    let hit = 0;
    for (let i = 0; i < n; i++) {
      const raw = String(getV(p, col, i) ?? '');
      const pos = raw.indexOf(sep);
      if (pos < 0) { setV(p, a, i, raw); setV(p, b, i, ''); continue; }
      hit++;
      setV(p, a, i, raw.slice(0, pos).trim());
      setV(p, b, i, raw.slice(pos + sep.length).trim());
    }
    snapshot(); persist(); renderAll();
    T('已拆成「' + nm[0] + '」「' + nm[1] + '」，其中 ' + hit + '/' + n + ' 行含分隔符');
  };

  /* ==================== ① 合并列 ==================== */
  A.p0Merge = function () {
    const p = curP(); if (!p) return T('先打开一张数据表', 'err');
    const fs = window._FLD.localFields(p);
    if (fs.length < 2) return T('至少要两列才能合并', 'err');
    const opt = fs.map(f => `<option value="${f.id}">${E(f.name)}</option>`).join('');
    openModal('合并列 · 两列拼成一列',
      `<div class="field"><label>第一列</label><select id="p0mgA">${opt}</select></div>
       <div class="field"><label>第二列</label><select id="p0mgB">${opt}</select></div>
       <div class="field"><label>连接符（可留空）</label><input id="p0mgSep" value="-" placeholder="如 - 或 空格"></div>
       <div class="field"><label>新列名</label><input id="p0mgName" placeholder="如 单号 或 省市区"></div>
       <div class="hint">新列追加在最右边，原两列保留。空值那一侧不参与拼接，不会出现"北京-"这种尾巴。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.p0MergeDo()">合并</button>`);
  };
  A.p0MergeDo = function () {
    const p = curP(); const a = $('p0mgA').value, b = $('p0mgB').value, sep = $('p0mgSep').value, nm = $('p0mgName').value.trim();
    if (a === b) return T('两列选成同一个了', 'err');
    if (!nm) return T('填一下新列名', 'err');
    const fid = addCol(p, nm), n = pageRowCount(p);
    for (let i = 0; i < n; i++) {
      const va = String(getV(p, a, i) ?? '').trim(), vb = String(getV(p, b, i) ?? '').trim();
      setV(p, fid, i, va && vb ? va + sep + vb : (va || vb));
    }
    snapshot(); persist(); renderAll();
    T('已合并成「' + nm + '」（' + n + ' 行）');
  };

  /* ==================== ④ 导出 xlsx ==================== */
  function sheetFromPage(p) {
    const fs = window._FLD.localFields(p), n = pageRowCount(p);
    const aoa = [fs.map(f => f.name)];
    for (let i = 0; i < n; i++) {
      aoa.push(fs.map(f => {
        const v = window._FLD.cellVal(p, f, i);
        const num = Number(String(v).replace(/,/g, ''));
        return (v !== '' && v !== null && v !== undefined && Number.isFinite(num)) ? num : v;
      }));
    }
    return XLSX.utils.aoa_to_sheet(aoa);
  }
  function saveWb(wb, name) {
    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (name || '数据') + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000);
  }
  A.p0ExportXlsx = function () {
    const p = curP(); if (!p) return T('先打开一张数据表', 'err');
    try {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, sheetFromPage(p), '数据');
      saveWb(wb, p.name || '数据');
      T('已导出 xlsx（' + pageRowCount(p) + ' 行）');
    } catch (e) { T('导出失败：' + e.message, 'err'); }
  };
  A.p0ExportTable = function (tid) {
    const t = findTable(tid); if (!t) return T('找不到这张表', 'err');
    try {
      const aoa = [t.fields.map(f => f.name)];
      t.records.forEach(r => aoa.push(t.fields.map(f => {
        const v = r.cells[f.id]; const num = Number(v);
        return (v !== '' && Number.isFinite(num) && String(v).trim() !== '') ? num : (v ?? '');
      })));
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), '数据');
      saveWb(wb, t.name || '表');
      T('已导出「' + t.name + '」');
    } catch (e) { T('导出失败：' + e.message, 'err'); }
  };

  /* ==================== ② 冻结表头 + 列宽记忆 ==================== */
  let _res = null;
  document.addEventListener('mousedown', e => {
    const th = e.target && e.target.closest ? e.target.closest('.tbl-wrap thead th') : null;
    if (!th) return;
    const r = th.getBoundingClientRect();
    if (e.clientX < r.right - 7) return;
    _res = { th: th, x: e.clientX, w: r.width };
    e.preventDefault();
    document.body.style.cursor = 'col-resize';
  });
  document.addEventListener('mousemove', e => {
    if (!_res) return;
    const w = Math.max(50, _res.w + (e.clientX - _res.x));
    _res.th.style.width = w + 'px';
    _res.th.style.minWidth = w + 'px';
  });
  document.addEventListener('mouseup', () => {
    if (!_res) return;
    const p = curP();
    const th = _res.th;
    _res = null;
    document.body.style.cursor = '';
    if (p && th) {
      DB.ui.colW = DB.ui.colW || {};
      const fid = th.getAttribute('data-fid') || '';
      if (fid) DB.ui.colW[p.id + '|' + fid] = parseInt(th.style.width, 10) || 0;
      persist();
    }
  });

  /* ==================== ③ 表内即时筛选 ==================== */
  function applyQuick(view) {
    const q = ($('p0q') || {}).value || '';
    const p = curP();
    const tbl = document.querySelector('#wsBody .tbl-wrap table');
    if (!tbl) return;
    const rows = Array.from(tbl.querySelectorAll('tbody tr'));
    const kw = q.trim().toLowerCase();
    let shown = 0;
    rows.forEach(tr => {
      const ok = !kw || (tr.textContent || '').toLowerCase().indexOf(kw) >= 0;
      tr.style.display = ok ? '' : 'none';
      if (ok) shown++;
    });
    const c = $('p0qcnt');
    if (c) c.textContent = kw ? ('筛出 ' + shown + '/' + rows.length + ' 行') : ('共 ' + rows.length + ' 行');
    if (p) { DB.ui.q = DB.ui.q || {}; DB.ui.q[p.id] = q; }
  }
  A.p0Quick = function () { applyQuick(); };

  /* ==================== ⑤⑥ 分析页：增长 / 进阶统计 ==================== */
  function poolTables() { return (DB.pool || []).filter(t => (t.fields || []).length); }
  function numFields(t) { const n = (t.fields || []).filter(f => f.type === 'number'); return n.length ? n : (t.fields || []); }

  function advHTML() {
    const ts = poolTables();
    if (!ts.length) return '';
    const cur = DB.ui.p0T && ts.some(t => t.id === DB.ui.p0T) ? DB.ui.p0T : ts[0].id;
    DB.ui.p0T = cur;
    const t = byId(ts, cur);
    const fs = numFields(t);
    const fid = fs.some(f => f.id === DB.ui.p0F) ? DB.ui.p0F : (fs[0] || {}).id;
    DB.ui.p0F = fid;
    const fo = fs.map(f => `<option value="${f.id}" ${f.id === fid ? 'selected' : ''}>${E(f.name)}</option>`).join('');
    const to = ts.map(x => `<option value="${x.id}" ${x.id === cur ? 'selected' : ''}>${E(x.name)}</option>`).join('');
    return `
    <div class="card" style="margin-top:14px" id="p0advCard">
      <h3>📈 增长与排名 <span style="font-size:11px;color:var(--txt3);font-weight:400">环比/同比、Top-N、分位数</span></h3>
      <div class="p0-box">
        <span style="font-size:12px;color:var(--txt3)">表</span>
        <select id="p0gT" onchange="App.p0Pick(this.value,'T')" style="max-width:230px">${to}</select>
        <span style="font-size:12px;color:var(--txt3)">数值列</span>
        <select id="p0gF" onchange="App.p0Pick(this.value,'F')" style="max-width:180px">${fo}</select>
        <span style="font-size:12px;color:var(--txt3)">对比周期</span>
        <select id="p0gP" style="width:120px">
          <option value="1" selected>1 期（环比）</option>
          <option value="4">4 期（季度）</option>
          <option value="12">12 期（同比）</option>
        </select>
        <button class="btn sm primary" onclick="App.p0GrowRun()">算增长</button>
        <button class="btn sm" onclick="App.p0RankRun()">Top-N / 分位</button>
        <button class="btn sm" onclick="App.p0SaveAdv()">存为结果表</button>
      </div>
      <div id="p0advOut"><div class="hint">选好表和数值列，点上面两个按钮之一。增长按行序算（行序要是时间顺序），排名按数值大小。</div></div>
    </div>`;
  }

  A.p0Pick = function (v, which) {
    if (which === 'T') {
      DB.ui.p0T = v; DB.ui.p0F = '';
      const t = findTable(v); const fs = t ? numFields(t) : [];
      const sel = $('p0gF'); if (sel) sel.innerHTML = fs.map(f => `<option value="${f.id}">${E(f.name)}</option>`).join('');
      if (sel && fs[0]) DB.ui.p0F = fs[0].id;
    } else DB.ui.p0F = v;
    persist();
  };
  function advVals() {
    const t = findTable(DB.ui.p0T); if (!t) return null;
    const f = (t.fields || []).find(x => x.id === DB.ui.p0F); if (!f) return null;
    const vals = t.records.map(r => { const n = Number(String(r.cells[f.id] ?? '').replace(/,/g, '')); return Number.isFinite(n) ? n : null; });
    const labelF = (t.fields || [])[0];
    const labels = t.records.map(r => String(r.cells[labelF.id] ?? ''));
    return { t: t, f: f, vals: vals, labels: labels, labelName: labelF.name };
  }
  window._p0adv = null;
  A.p0GrowRun = function () {
    const d = advVals(); if (!d) return T('先选表和数值列', 'err');
    const P = Math.max(1, Number(($('p0gP') || {}).value) || 1);
    const rows = [];
    let sum = 0, cnt = 0, maxG = null, minG = null;
    d.vals.forEach((v, i) => {
      const base = i >= P ? d.vals[i - P] : null;
      let g = null;
      if (base !== null && v !== null && base !== 0) { g = (v - base) / base; sum += g; cnt++; if (maxG === null || g > maxG.g) maxG = { g: g, i: i }; if (minG === null || g < minG.g) minG = { g: g, i: i }; }
      rows.push({ i: i, v: v, base: base, g: g });
    });
    window._p0adv = { type: 'grow', d: d, rows: rows, P: P, avg: cnt ? sum / cnt : null, maxG: maxG, minG: minG };
    const pct = x => x === null ? '<span style="color:var(--txt3)">—</span>' : `<span class="p0-num" style="color:${x >= 0 ? 'var(--ok)' : 'var(--err)'};font-weight:600">${(x * 100).toFixed(1)}%</span>`;
    let html = `<div class="hint">「${E(d.f.name)}」按行序每 ${P} 期为基期对比 ${cnt} 个有效点${window._p0adv.avg !== null ? ' · 平均增长 ' + (window._p0adv.avg * 100).toFixed(1) + '%' : ''}</div>
      <div class="tbl-wrap" style="margin-top:8px;max-height:420px"><table class="tbl"><thead><tr><th>#</th><th>${E(d.labelName)}</th><th>当期</th><th>基期</th><th>增长</th></tr></thead><tbody>`;
    rows.slice(0, 300).forEach(r => {
      html += `<tr><td>${r.i + 1}</td><td>${E(d.labels[r.i])}</td><td class="p0-num">${r.v === null ? '' : r.v}</td><td class="p0-num">${r.base === null ? '' : r.base}</td><td>${pct(r.g)}</td></tr>`;
    });
    html += '</tbody></table></div>' + (rows.length > 300 ? '<div class="hint">只显示前 300 行，存为结果表可拿全量。</div>' : '');
    $('p0advOut').innerHTML = html;
  };
  A.p0RankRun = function () {
    const d = advVals(); if (!d) return T('先选表和数值列', 'err');
    const ok0 = d.vals.map((v, i) => ({ v: v, i: i })).filter(x => x.v !== null);
    if (!ok0.length) return T('这列没有可用的数字', 'err');
    const asc = ok0.slice().sort((a, b) => a.v - b.v);     // 分位数在升序上算
    const ok = asc.slice().sort((a, b) => b.v - a.v);      // Top-N 用降序
    const q = p => { const k = (asc.length - 1) * p; const f = Math.floor(k), c = Math.ceil(k); const a = asc[f].v, b = asc[c].v; return a + (b - a) * (k - f); };
    const qs = { p50: q(0.5), p75: q(0.75), p90: q(0.9), p95: q(0.95) };
    const n = Math.min(10, ok.length);
    const top = ok.slice(0, n);
    window._p0adv = { type: 'rank', d: d, ok: ok, qs: qs, topN: n };
    const num = x => (Math.round(x * 100) / 100).toLocaleString('zh-CN');
    let html = `<div class="hint">共 ${ok.length} 个有效值 · 合计 ${num(ok.reduce((s, x) => s + x.v, 0))}</div>
      <div class="tbl-wrap" style="margin-top:8px"><table class="tbl"><thead><tr><th>分位</th><th>数值</th></tr></thead><tbody>
      <tr><td>P50（中位）</td><td class="p0-num">${num(qs.p50)}</td></tr>
      <tr><td>P75</td><td class="p0-num">${num(qs.p75)}</td></tr>
      <tr><td>P90</td><td class="p0-num">${num(qs.p90)}</td></tr>
      <tr><td>P95</td><td class="p0-num">${num(qs.p95)}</td></tr>
      </tbody></table></div>
      <div style="margin-top:10px;font-size:12.5px;color:var(--txt2)">Top ${n}（按「${E(d.f.name)}」从大到小）</div>
      <div class="tbl-wrap" style="margin-top:6px;max-height:300px"><table class="tbl"><thead><tr><th>名次</th><th>${E(d.labelName)}</th><th>${E(d.f.name)}</th><th>占比</th></tr></thead><tbody>`;
    const total = ok.reduce((s, x) => s + x.v, 0);
    top.forEach((x, k) => {
      html += `<tr><td>${k + 1}</td><td>${E(d.labels[x.i])}</td><td class="p0-num">${num(x.v)}</td><td>${total ? ((x.v / total) * 100).toFixed(1) + '%' : ''}</td></tr>`;
    });
    html += '</tbody></table></div>';
    $('p0advOut').innerHTML = html;
  };
  A.p0SaveAdv = function () {
    const a = window._p0adv; if (!a) return T('先点上面两个按钮算一次', 'err');
    const d = a.d;
    let name, fields, records;
    if (a.type === 'grow') {
      name = d.t.name + '_增长对比';
      fields = [{ id: 'f1', name: '行号', type: 'number' }, { id: 'f2', name: d.labelName, type: 'text' }, { id: 'f3', name: d.f.name, type: 'number' }, { id: 'f4', name: '基期值', type: 'number' }, { id: 'f5', name: '增长率', type: 'number' }];
      records = a.rows.map((r, k) => ({ id: 'r' + k, cells: { f1: r.i + 1, f2: d.labels[r.i], f3: r.v, f4: r.base, f5: r.g === null ? '' : Math.round(r.g * 10000) / 100 } }));
    } else {
      name = d.t.name + '_排名';
      fields = [{ id: 'f1', name: '名次', type: 'number' }, { id: 'f2', name: d.labelName, type: 'text' }, { id: 'f3', name: d.f.name, type: 'number' }];
      records = a.ok.map((x, k) => ({ id: 'r' + k, cells: { f1: k + 1, f2: d.labels[x.i], f3: x.v } }));
    }
    if (!DB.cleanResult) DB.cleanResult = { tables: [], folders: [] };
    let fn = name, i = 2;
    while (DB.cleanResult.tables.some(t => t.name === fn)) fn = name + ' (' + (i++) + ')';
    const t = { id: 'cr_' + Math.random().toString(36).slice(2, 9), name: fn, _clean: true, _adv: true, folderId: '', fields: fields, records: records, _lineage: { src: [d.t.name], at: Date.now(), how: a.type === 'grow' ? '增长对比（每 ' + a.P + ' 期）' : '排名 / 分位数' } };
    DB.cleanResult.tables.push(t);
    snapshot(); persist(); renderAll();
    T('已存进清洗结果：「' + fn + '」');
  };

  /* ==================== ⑦ 模板中心 ==================== */
  function ensureTpl() {
    DB.templates = DB.templates || {};
    DB.cleanPlans = DB.cleanPlans || [];
    DB.templates.plans = DB.cleanPlans;      // 同一个数组：清洗方案就是「方案模板」
    DB.templates.views = DB.templates.views || [];
    DB.templates.reports = DB.templates.reports || [];
    DB.templates.business = DB.templates.business || [];
    return DB.templates;
  }
  A.goTemplates = function () { DB.ui.view = 'templates'; persist(); renderAll(); };

  function renderTemplates() {
    const t = ensureTpl();
    $('wsHead').innerHTML = '<div class="ws-title"><span class="emoji">🧩</span>模板中心</div>' +
      '<div class="ws-actions"><button class="btn sm" onclick="App.goClean()">去配置清洗方案</button></div>';
    const card = (title, sub, n, body, accent) => `
      <div class="card" style="margin-bottom:14px">
        <h3>${title} <span style="font-size:11px;color:var(--txt3);font-weight:400">${sub}</span>
          <span class="p0-tag" style="margin-left:8px">${n}</span></h3>
        ${body}
      </div>`;
    const plans = (t.plans || []).map(p => `<div style="display:flex;gap:10px;align-items:center;padding:7px 0;border-bottom:1px solid var(--line)">
        <b style="font-size:12.5px">${E(p.name)}</b>
        <span style="font-size:11px;color:var(--txt3)">${p.steps.length} 步</span>
        <span style="flex:1"></span>
        <span class="mini-ic" onclick="App.cpRun('${p.id}')">按此清洗</span>
        <span class="mini-ic" onclick="App.cpEdit('${p.id}')">编辑</span></div>`).join('') || '<div class="hint">还没有方案模板，去「数据清洗」页新建一个。</div>';

    const biz = ['对账差异归因', '计费规则引擎', '异常预警推送'].map(x =>
      `<div style="display:flex;gap:10px;align-items:center;padding:7px 0;border-bottom:1px solid var(--line)">
        <b style="font-size:12.5px;color:var(--txt3)">${x}</b><span style="flex:1"></span>
        <span class="p0-tag" style="background:rgba(255,255,255,.06);color:var(--txt3)">预留 · 未启用</span></div>`).join('');

    $('wsBody').innerHTML =
      card('🧹 清洗方案模板', '配一次，之后同类数据一键跑', (t.plans || []).length, plans) +
      card('📊 分析视图模板', '一套预设指标 + 图表组合，新项目套用', (t.views || []).length,
        '<div class="hint">还没做。等「仪表盘」上线后，把一屏图表存成模板就能一键套到新项目。</div>') +
      card('📄 报告模板', '章节结构 + 图表占位，周报套着填', (t.reports || []).length,
        '<div class="hint">还没做。等「报告与导出补齐」时一起做。</div>') +
      card('🧾 业务模板（预留）', '你的本职业务放这里，与通用主流程隔离', (t.business || []).length, biz);
  }

  /* ==================== ⑧ 单表版本与血缘 ==================== */
  function snapOf(t) {
    if (!t) return null;
    if ((t.records || []).length > 3000) return { at: Date.now(), rows: t.records.length, cols: t.fields.length, big: true };
    return { at: Date.now(), rows: t.records.length, cols: t.fields.length, fields: JSON.parse(JSON.stringify(t.fields)), records: JSON.parse(JSON.stringify(t.records)) };
  }
  function tagNewTables(beforeIds, planId) {
    const plan = (DB.cleanPlans || []).find(x => x.id === planId);
    (DB.cleanResult.tables || []).forEach(t => {
      if (beforeIds.indexOf(t.id) >= 0) return;
      t._versions = t._versions || [];
      t._versions.push(snapOf(t));
      if (t._versions.length > 3) t._versions.shift();
      t._lineage = t._lineage || {
        planId: planId, planName: plan ? plan.name : '', at: Date.now(),
        steps: (plan ? plan.steps : []).map(s => s.op),
        src: ((t._planReport && t._planReport.src) || []).map(s => s.name + '（' + s.rows + ' 行）')
      };
    });
  }
  const _cpRunDo = A.cpRunDo;
  if (typeof _cpRunDo === 'function') {
    A.cpRunDo = function (id) {
      const before = ((DB.cleanResult && DB.cleanResult.tables) || []).map(t => t.id);
      const r = _cpRunDo.apply(this, arguments);
      setTimeout(() => { try { tagNewTables(before, id); persist(); } catch (e) { } }, 0);
      return r;
    };
  }

  A.p0CrInfo = function (tid) {
    const t = findTable(tid); if (!t) return T('找不到这张表', 'err');
    const lin = t._lineage;
    const vs = t._versions || [];
    const row = (k, v) => `<div style="display:flex;gap:10px;padding:5px 0;border-bottom:1px solid var(--line);font-size:12.5px"><span style="color:var(--txt3);min-width:76px">${k}</span><span style="flex:1">${v}</span></div>`;
    let h = '';
    if (lin) {
      h += row('来源', lin.src && lin.src.length ? lin.src.join('、') : (lin.how || '—'));
      if (lin.planName) h += row('方案', lin.planName + '（' + (lin.steps || []).length + ' 步）');
      if (lin.at) h += row('生成时间', new Date(lin.at).toLocaleString('zh-CN'));
    } else h += row('来源', t._manual ? '手工建表 / 粘贴录入' : '数据池确认');
    h += `<div style="margin-top:12px;font-size:12.5px;color:var(--txt2)">历史版本（最多留 3 版）</div>`;
    if (!vs.length) h += '<div class="hint">还没有历史版本，这条记录从第一次生成开始算。</div>';
    vs.forEach((v, i) => {
      h += `<div style="display:flex;gap:10px;align-items:center;padding:6px 0;border-bottom:1px solid var(--line);font-size:12px">
        <span style="color:var(--txt3)">v${i + 1}</span>
        <span>${new Date(v.at).toLocaleString('zh-CN')}</span>
        <span style="color:var(--txt3)">${v.rows} 行 · ${v.cols} 列</span>
        <span style="flex:1"></span>
        ${v.big ? '<span class="p0-tag" style="background:rgba(255,255,255,.06);color:var(--txt3)">行数过多未存快照</span>' :
          `<span class="mini-ic" onclick="App.p0CrRollback('${tid}',${i})">回滚到这版</span>`}
      </div>`;
    });
    h += `<div class="hint" style="margin-top:10px">当前：${t.records.length} 行 · ${t.fields.length} 列</div>`;
    openModal('版本与血缘 · ' + t.name, h,
      `<button class="btn primary" onclick="App.closeModal()">关闭</button>`);
  };
  A.p0CrRollback = function (tid, vi) {
    const t = findTable(tid); if (!t) return;
    const v = (t._versions || [])[vi]; if (!v || !v.fields) return T('这一版没有存快照', 'err');
    t._versions.push(snapOf(t)); if (t._versions.length > 3) t._versions.shift();
    t.fields = JSON.parse(JSON.stringify(v.fields));
    t.records = JSON.parse(JSON.stringify(v.records));
    snapshot(); persist(); renderAll(); closeModal();
    T('已回滚到 v' + (vi + 1) + '（' + v.rows + ' 行）');
  };

  /* ==================== 渲染后钩子 ==================== */
  window._p0AfterRender = function () {
    injectCSS();
    const v = DB.ui.view;
    const body = $('wsBody');
    if (!body) return;

    /* —— 数据表页：工具栏按钮 + 即时筛选条 —— */
    if (v === 'scenario') {
      const p = curP();
      const card = body.querySelector('.card');
      const acts = card && card.querySelector('.ws-actions');
      if (acts && p && !acts.querySelector('#p0btnX')) {
        const extra = document.createElement('span');
        extra.id = 'p0btnX';
        extra.innerHTML =
          `<button class="btn sm" onclick="App.p0Split()">⇥ 拆列</button>
           <button class="btn sm" onclick="App.p0Merge()">⇤ 合并列</button>
           <button class="btn sm" onclick="App.p0ExportXlsx()">⬇ 导出 xlsx</button>`;
        acts.appendChild(extra);
      }
      const wrap = card && card.querySelector('.tbl-wrap');
      if (wrap && p && !card.querySelector('.p0-qbar')) {
        const bar = document.createElement('div');
        bar.className = 'p0-qbar';
        const saved = (DB.ui.q && DB.ui.q[p.id]) || '';
        bar.innerHTML = `<input id="p0q" placeholder="🔎 在表里搜（不改数据，只看匹配行）" value="${E(saved)}" oninput="App.p0Quick()">
          <span class="cnt" id="p0qcnt"></span>`;
        wrap.parentNode.insertBefore(bar, wrap);
        if (saved) applyQuick();
      }
      // 列宽记忆
      if (p && DB.ui.colW) {
        body.querySelectorAll('.tbl-wrap thead th[data-fid]').forEach(th => {
          const w = DB.ui.colW[p.id + '|' + th.getAttribute('data-fid')];
          if (w) { th.style.width = w + 'px'; th.style.minWidth = w + 'px'; }
        });
      }
      return;
    }

    /* —— 数字分析页：增长与排名卡 —— */
    if (v === 'analysis') {
      if (!$('p0advCard')) {
        const ts = poolTables();
        if (ts.length) {
          const d = document.createElement('div');
          d.innerHTML = advHTML();
          body.appendChild(d.firstElementChild);
        }
      }
      return;
    }

    /* —— 清洗结果页：卡片上加「版本」「导出」 —— */
    if (v === 'cleanResult') {
      body.querySelectorAll('.row-actions').forEach(ra => {
        if (ra.querySelector('.p0-v')) return;
        const mv = ra.querySelector('[onclick*="App.crMoveTable("]') || ra.querySelector('[onclick*="App.crDelTable("]');
        if (!mv) return;
        const m = (mv.getAttribute('onclick') || '').match(/App\.cr\w+\('([^']+)'\)/);
        if (!m) return;
        const tid = m[1];
        const sp = document.createElement('span');
        sp.className = 'p0-v';
        sp.innerHTML = `<span class="mini-ic" onclick="App.p0CrInfo('${tid}')">版本</span>
                        <span class="mini-ic" onclick="App.p0ExportTable('${tid}')">⬇ xlsx</span>`;
        ra.appendChild(sp);
      });
      return;
    }
  };

  /* 模板视图接入路由（自己包一层 renderWS，仅新增一个分支） */
  const _ws0 = window.renderWS;
  window.renderWS = function () {
    if (DB.ui.view === 'templates') return renderTemplates();
    return _ws0.apply(this, arguments);
  };

  window._p0Ready = true;
})(); }catch(e){ console.error('P0 module failed:', e && e.message, String(e && e.stack).slice(0,400)); }

/* ==================== P1-A：透视表 + 字段类型识别 ==================== */
try { (function () {
  const A = App, $ = id => document.getElementById(id), E = esc, T = (m, k) => toast(m, k);

  /* ---------- 通用聚合 ---------- */
  const AGG = { sum: '求和', avg: '平均值', count: '计数', distinct: '去重计数', max: '最大值', min: '最小值', median: '中位数' };
  function aggVal(kind, vals) {
    const nn = vals.map(x => (typeof x === 'number' ? x : parseFloat(String(x).replace(/[￥¥,%\s]/g, '')))).filter(x => isFinite(x));
    switch (kind) {
      case 'avg': return nn.length ? nn.reduce((a, b) => a + b, 0) / nn.length : null;
      case 'count': return vals.filter(v => String(v == null ? '' : v).trim() !== '').length;
      case 'distinct': return new Set(vals.map(v => String(v == null ? '' : v).trim()).filter(v => v !== '')).size;
      case 'max': return nn.length ? Math.max.apply(null, nn) : null;
      case 'min': return nn.length ? Math.min.apply(null, nn) : null;
      case 'median': {
        if (!nn.length) return null;
        const s = nn.slice().sort((a, b) => a - b), m = Math.floor(s.length / 2);
        return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
      }
      default: return nn.reduce((a, b) => a + b, 0);
    }
  }
  const fmtN = n => (n == null || !isFinite(n)) ? '' : (Math.abs(n) >= 1000 && Number.isInteger(n) ? n.toLocaleString('zh-CN') : (Math.round(n * 100) / 100).toString());

  function pvCfg() {
    DB.ui.pv = DB.ui.pv || { tableId: '', rows: [], col: '', val: '', agg: 'sum', totRow: true, totCol: true, pct: false };
    return DB.ui.pv;
  }
  function ptTables() { return (DB.pool || []).filter(t => (t.fields || []).length && (t.records || []).length); }


  /* ---------- 透视计算 ---------- */
  function buildPivot() {
    const cfg = pvCfg();
    const ts = ptTables();
    const t = ts.find(x => x.id === cfg.tableId) || ts[0];
    if (!t) return { err: '数据池里还没有可用的表' };
    cfg.tableId = t.id;
    const rf = (cfg.rows || []).map(id => byId(t.fields, id)).filter(Boolean);
    const cf = byId(t.fields, cfg.col) || null;
    const vf = byId(t.fields, cfg.val) || null;
    const recs = t.records || [];
    const rowMap = new Map();
    const colKeys = [];
    const colSet = new Set();
    recs.forEach(r => {
      const rk = rf.length ? rf.map(f => String(r.cells[f.id] == null ? '' : r.cells[f.id]).trim()).join(' · ') : '合计';
      const ck = cf ? String(r.cells[cf.id] == null ? '' : r.cells[cf.id]).trim() : '值';
      if (!colSet.has(ck)) { colSet.add(ck); colKeys.push(ck); }
      if (!rowMap.has(rk)) rowMap.set(rk, { key: rk, cells: {}, all: [] });
      const cell = rowMap.get(rk);
      const v = vf ? r.cells[vf.id] : 1;
      (cell.cells[ck] = cell.cells[ck] || []).push(v);
      cell.all.push(v);
    });
    colKeys.sort((a, b) => {
      const na = parseFloat(a), nb = parseFloat(b);
      if (isFinite(na) && isFinite(nb)) return na - nb;
      return a.localeCompare(b, 'zh');
    });
    const rowKeys = Array.from(rowMap.keys()).sort((a, b) => {
      const na = parseFloat(a), nb = parseFloat(b);
      if (isFinite(na) && isFinite(nb)) return na - nb;
      return a.localeCompare(b, 'zh');
    });
    return { t, rf, cf, vf, colKeys, rowMap, rowKeys, cfg };
  }

  function pivotHTML(P) {
    if (P.err) return `<div class="hint">${E(P.err)}</div>`;
    const { cf, colKeys, rowMap, rowKeys, cfg } = P;
    const grand = rowKeys.map(k => rowMap.get(k).all);
    const allVals = [].concat.apply([], grand);
    const tot = aggVal(cfg.agg, allVals);
    const head = `<tr><th style="text-align:left">${P.rf.length ? E(P.rf.map(f => f.name).join(' / ')) : '全部'}</th>` +
      colKeys.map(c => `<th style="text-align:right">${E(c) || '(空)'}</th>`).join('') +
      (cfg.totCol ? '<th style="text-align:right;color:var(--accent2)">合计</th>' : '') + '</tr>';
    let body = '';
    rowKeys.forEach(rk => {
      const cell = rowMap.get(rk);
      const lineTot = aggVal(cfg.agg, cell.all);
      body += `<tr><td style="text-align:left;font-weight:600">${E(rk) || '(空)'}</td>` +
        colKeys.map(c => {
          const vals = cell.cells[c] || [];
          if (!vals.length) return '<td style="text-align:right;color:var(--txt3)">—</td>';
          const v = aggVal(cfg.agg, vals);
          if (cfg.pct && v != null && tot) {
            const pct = (cfg.agg === 'sum' || cfg.agg === 'count') ? (v / tot * 100) : null;
            return `<td style="text-align:right">${fmtN(v)}${pct != null ? `<span style="color:var(--txt3);font-size:10px"> ${pct.toFixed(1)}%</span>` : ''}</td>`;
          }
          return `<td style="text-align:right">${fmtN(v)}</td>`;
        }).join('') +
        (cfg.totCol ? `<td style="text-align:right;font-weight:600;color:var(--accent2)">${fmtN(lineTot)}</td>` : '') + '</tr>';
    });
    if (cfg.totRow) {
      body += `<tr style="background:rgba(120,140,255,.06)"><td style="text-align:left;font-weight:700">总计</td>` +
        colKeys.map(c => {
          const vals = rowKeys.map(k => (rowMap.get(k).cells[c] || [])).flat();
          return `<td style="text-align:right;font-weight:700">${fmtN(aggVal(cfg.agg, vals))}</td>`;
        }).join('') +
        (cfg.totCol ? `<td style="text-align:right;font-weight:700;color:var(--accent2)">${fmtN(tot)}</td>` : '') + '</tr>';
    }
    return `<div class="tbl-wrap pv-tbl"><table class="tbl"><thead>${head}</thead><tbody>${body}</tbody></table></div>
      <div class="hint" style="margin-top:8px">${rowKeys.length} 行 × ${colKeys.length} 列 · 聚合：${AGG[cfg.agg]} · 数据源 ${E(P.t.name)}（${P.t.records.length} 行）</div>`;
  }

  function renderPivot() {
    const P = buildPivot();
    const cfg = pvCfg();
    $('wsHead').innerHTML = '<div class="ws-title"><span class="emoji">📊</span>透视表</div>' +
      '<div class="ws-actions">' + (P.err ? '' : `<button class="btn sm" onclick="App.p1PvSave()">存为结果表</button><button class="btn sm" onclick="App.p1PvXlsx()">导出 xlsx</button>`) + '</div>';
    if (P.err) { $('wsBody').innerHTML = `<div class="card"><div class="hint">${E(P.err)}</div></div>`; return; }
    const t = P.t;
    const chip = f => {
      const on = (cfg.rows || []).indexOf(f.id) >= 0;
      return `<span class="p0-chip ${on ? 'on' : ''}" onclick="App.p1PvRow('${f.id}')">${E(f.name)}</span>`;
    };
    const sel = (id, val, opts) => `<select id="${id}" onchange="App.p1PvSet('${id}',this.value)" style="padding:5px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px">${opts.map(o => `<option value="${o.v}" ${o.v === val ? 'selected' : ''}>${E(o.k)}</option>`).join('')}</select>`;
    const conf = `<div class="card" style="margin-bottom:14px">
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
        <span style="font-size:12px;color:var(--txt2)">数据表</span>
        ${sel('p1pvT', t.id, ptTables().map(x => ({ v: x.id, k: x.name })))}
        <span style="font-size:12px;color:var(--txt2);margin-left:6px">聚合</span>
        ${sel('p1pvAgg', cfg.agg, Object.keys(AGG).map(k => ({ v: k, k: AGG[k] })))}
        <span style="flex:1"></span>
        <label style="font-size:11.5px;color:var(--txt2)"><input type="checkbox" ${cfg.totRow ? 'checked' : ''} onchange="App.p1PvFlag('totRow',this.checked)" style="width:auto;margin-right:4px">合计行</label>
        <label style="font-size:11.5px;color:var(--txt2)"><input type="checkbox" ${cfg.totCol ? 'checked' : ''} onchange="App.p1PvFlag('totCol',this.checked)" style="width:auto;margin-right:4px">合计列</label>
        <label style="font-size:11.5px;color:var(--txt2)"><input type="checkbox" ${cfg.pct ? 'checked' : ''} onchange="App.p1PvFlag('pct',this.checked)" style="width:auto;margin-right:4px">显示占比</label>
      </div>
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px">
        <span style="font-size:12px;color:var(--txt2)">行（可多选，点一下切换）</span>
        ${t.fields.map(chip).join('') || '<span class="hint">无字段</span>'}
      </div>
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
        <span style="font-size:12px;color:var(--txt2)">列</span>
        ${sel('p1pvCol', cfg.col, [{ v: '', k: '（不分组）' }].concat(t.fields.map(f => ({ v: f.id, k: f.name }))))}
        <span style="font-size:12px;color:var(--txt2);margin-left:6px">值</span>
        ${sel('p1pvVal', cfg.val, [{ v: '', k: '（按行计数）' }].concat(t.fields.map(f => ({ v: f.id, k: f.name }))))}
        <span class="hint" style="margin-left:6px">行=分类维度，列=交叉维度；两个都不选就是全表总计。</span>
      </div>
    </div>`;
    $('wsBody').innerHTML = conf + `<div class="card"><h3>📐 交叉结果 <span style="font-size:11px;color:var(--txt3)">${AGG[cfg.agg]}</span></h3>${pivotHTML(P)}</div>`;
  }

  A.goPivot = function () { DB.ui.view = 'pivot'; persist(); renderAll(); };
  A.p1PvRow = function (fid) {
    const c = pvCfg(); c.rows = c.rows || [];
    const i = c.rows.indexOf(fid); if (i >= 0) c.rows.splice(i, 1); else c.rows.push(fid);
    persist(); renderAll();
  };
  A.p1PvSet = function (key, val) {
    const c = pvCfg();
    if (key === 'p1pvT') { c.tableId = val; c.rows = []; c.col = ''; c.val = ''; }
    if (key === 'p1pvAgg') c.agg = val;
    if (key === 'p1pvCol') c.col = val;
    if (key === 'p1pvVal') c.val = val;
    persist(); renderAll();
  };
  A.p1PvFlag = function (k, v) { pvCfg()[k] = v; persist(); renderAll(); };

  /* 存为结果表 */
  function pivotToTable() {
    const P = buildPivot();
    if (P.err) return { err: P.err };
    const { cf, colKeys, rowMap, rowKeys, cfg } = P;
    const head = [P.rf.length ? P.rf.map(f => f.name).join('/') : '全部'].concat(colKeys).concat(cfg.totCol ? ['合计'] : []);
    const rows = rowKeys.map(rk => {
      const cell = rowMap.get(rk);
      return [rk].concat(colKeys.map(c => {
        const v = (cell.cells[c] || []); return v.length ? aggVal(cfg.agg, v) : '';
      })).concat(cfg.totCol ? [aggVal(cfg.agg, cell.all)] : []);
    });
    if (cfg.totRow) rows.push(['总计'].concat(colKeys.map(c => {
      const v = rowKeys.map(k => (rowMap.get(k).cells[c] || [])).flat(); return aggVal(cfg.agg, v);
    })).concat(cfg.totCol ? [aggVal(cfg.agg, [].concat.apply([], rowKeys.map(k => rowMap.get(k).all)))] : []));
    return { head, rows, name: P.t.name + '_透视_' + AGG[cfg.agg] };
  }
  A.p1PvSave = function () {
    const r = pivotToTable(); if (r.err) return T(r.err, 'err');
    snapshot();
    let nm = r.name, k = 2; const base = nm;
    while (DB.pool.some(t => t.name === nm)) nm = base + ' (' + (k++) + ')';
    const fields = r.head.map((h, i) => ({ id: 'f' + i, name: String(h), type: i === 0 ? 'text' : 'number' }));
    const records = r.rows.map(row => ({ id: uid('r'), cells: Object.fromEntries(fields.map((f, i) => [f.id, row[i] === undefined ? '' : row[i]]) ) }));
    DB.pool.push({ id: uid('t'), name: nm, emoji: '📊', fields, records, _source: { file: '透视表', at: Date.now() } });
    persist(); renderAll(); T('已存为「' + nm + '」，' + records.length + ' 行');
  };
  A.p1PvXlsx = function () {
    const r = pivotToTable(); if (r.err) return T(r.err, 'err');
    try {
      const aoa = [r.head].concat(r.rows);
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, '透视');
      XLSX.writeFile(wb, r.name + '_' + new Date().toISOString().slice(0, 10) + '.xlsx');
      T('已导出 xlsx');
    } catch (e) { T('导出失败：' + e.message, 'err'); }
  };

  /* ---------- 字段类型识别 ---------- */
  const pad2 = n => String(n).padStart(2, '0');
  function toNumX(v) {
    if (typeof v === 'number') return v;
    let s = String(v == null ? '' : v).trim();
    if (!s) return null;
    s = s.replace(/[￥¥$,，\s]/g, '');
    if (/^(-|\+)?\(.*\)$/.test(s)) { const inner = s.replace(/[()]/g, ''); return -parseFloat(inner); }
    s = s.replace(/(元|万元|万|%|％|件|票|单|台|条)$/g, '');
    if (!/^[-+]?\d+(\.\d+)?$/.test(s)) return null;
    return parseFloat(s);
  }
  function toDateX(v) { return window._dateNorm(v); }
  const BOOL = ['是', '否', 'true', 'false', 'yes', 'no', '有', '无'];

  function inferTable(t) {
    if (!t) return [];
    const out = [];
    (t.fields || []).forEach(f => {
      if (['formula', 'link', 'lookup', 'rollup', 'autoNumber'].indexOf(f.type) >= 0) return;
      const recs = (t.records || []).slice(0, 300);
      const vals = recs.map(r => r.cells[f.id]).filter(v => String(v == null ? '' : v).trim() !== '');
      if (!vals.length) { out.push({ fid: f.id, name: f.name, from: f.type, to: 'text', n: 0, note: '全空' }); return; }
      const numHit = vals.filter(v => toNumX(v) !== null).length;
      const dateHit = vals.filter(v => toDateX(v) !== null).length;
      const boolHit = vals.filter(v => BOOL.indexOf(String(v).trim().toLowerCase()) >= 0).length;
      const ratio = k => k / vals.length;
      let to = 'text', note = '';
      const leadZero = vals.some(v => /^0\d+$/.test(String(v).trim()));
      const idLike = /编码|编号|代码|工号|电话|手机|卡号|身份证|邮编|批次|单号|code|serial|no$/i.test(f.name);
      if (ratio(dateHit) >= 0.85) { to = 'date'; note = '日期'; }
      else if (leadZero || (idLike && ratio(numHit) >= 0.85)) { to = 'text'; note = (leadZero ? '前导零' : '编码类') + '，保持文本'; }
      else if (ratio(numHit) >= 0.85) { to = 'number'; note = vals.some(v => /%|％/.test(String(v))) ? '百分比/数量' : '数字'; }
      else if (ratio(boolHit) >= 0.9 && vals.length >= 3) { to = 'checkbox'; note = '是/否'; }
      else if (/^\d+$/.test(String(vals[0])) && String(vals[0]).length > 6) { to = 'text'; note = '长数字（可能是编码，保持文本）'; }
      else note = '文本';
      if (to === f.type) { out.push({ fid: f.id, name: f.name, from: f.type, to: to, n: vals.length, note: note + ' · 无需变更', same: true }); return; }
      out.push({ fid: f.id, name: f.name, from: f.type, to: to, n: vals.length, note });
    });
    return out;
  }

  A.p1InferOpen = function (tid) {
    let t = tid ? findTable(tid) : null;
    if (!t) {
      try { if (DB.ui.view === 'scenario') t = pageSource(curPage()); } catch (e) { }
    }
    if (!t && DB.ui.tableId) t = (DB.pool || []).find(x => x.id === DB.ui.tableId);
    if (!t) t = (DB.pool || [])[0];
    if (!t) return T('没有可识别的表', 'err');
    const rows = inferTable(t);
    const chg = rows.filter(r => !r.same && r.to !== r.from && r.to !== 'text' ? true : (!r.same && r.from !== 'text'));
    const TN = { text: '文本', number: '数字', date: '日期', checkbox: '勾选' };
    const line = r => `<div style="display:flex;gap:8px;align-items:center;padding:6px 0;border-bottom:1px solid var(--line);font-size:12.5px">
      <span style="min-width:110px">${E(r.name)}</span>
      <span style="color:var(--txt3)">${TN[r.from] || r.from}</span><span style="color:var(--txt3)">→</span>
      <span style="color:var(--accent2);font-weight:600">${TN[r.to] || r.to}</span>
      <span style="color:var(--txt3);font-size:11px">${E(r.note)}</span>
      <span style="flex:1"></span>
      <label style="font-size:11px;color:var(--txt3)"><input type="checkbox" class="p1inf" data-fid="${r.fid}" ${(!r.same && r.to !== r.from) ? 'checked' : ''} ${r.same ? 'disabled' : ''} style="width:auto;margin-right:4px">应用</label>
    </div>`;
    openModal('识别字段类型 · ' + t.name,
      `<div class="hint" style="margin-bottom:8px">按前 300 行的实际内容判断。勾上的列会被纠正类型，并把能清洗的值洗成标准写法（金额去千分位/货币符号、日期统一 YYYY-MM-DD、括号负数还原）。</div>
       ${rows.map(line).join('')}`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.p1InferApply('${t.id}')">应用勾选的列</button>`);
  };

  A.p1InferApply = function (tid) {
    const t = findTable(tid); if (!t) return;
    const picks = Array.from(document.querySelectorAll('.p1inf')).filter(c => c.checked && !c.disabled).map(c => c.getAttribute('data-fid'));
    if (!picks.length) return T('没有勾选需要改的列', 'err');
    snapshot();
    picks.forEach(fid => {
      const f = byId(t.fields, fid); if (!f) return;
      const plan = inferTable(t).find(r => r.fid === fid);
      if (!plan || plan.same) return;
      const to = plan.to; f.type = to;
      (t.records || []).forEach(r => {
        const v = r.cells[fid];
        if (String(v == null ? '' : v).trim() === '') return;
        if (to === 'number') { const n = toNumX(v); if (n !== null) r.cells[fid] = n; }
        else if (to === 'date') { const d = toDateX(v); if (d) r.cells[fid] = d; }
        else if (to === 'checkbox') { r.cells[fid] = BOOL.slice(0, 2).indexOf(String(v).trim().toLowerCase()) >= 0 || ['true', 'yes', '有'].indexOf(String(v).trim().toLowerCase()) >= 0 ? '是' : '否'; }
      });
    });
    try { if (typeof AUDIT === 'function') AUDIT('识别字段类型', t.name + ' · ' + picks.length + ' 列'); } catch (e0) { }
    persist(); closeModal(); renderAll(); T('已纠正 ' + picks.length + ' 列类型');
  };

  /* ---------- 视图路由 ---------- */
  const prevWS = window.renderWS;
  window.renderWS = function () {
    if (DB.ui.view === 'pivot') return renderPivot();
    return prevWS && prevWS();
  };
  /* 数据表页工具栏加「识别类型」 */
  window._p1AfterRender = function () {
    try {
      if (DB.ui.view !== 'scenario') return;
      const btn = $('p0btnSplit') || $('p0btnX');
      const bar = btn ? btn.parentNode : null;
      if (bar && !$('p1btnInfer')) {
        const b = document.createElement('button');
        b.className = 'btn sm'; b.id = 'p1btnInfer'; b.textContent = '🏷 识别类型';
        b.onclick = () => App.p1InferOpen('');
        bar.appendChild(b);
      }
    } catch (e) { }
  };
  const prevRender = window.renderAll;
  if (typeof prevRender === 'function') {
    window.renderAll = function () { const r = prevRender.apply(this, arguments); try { window._p1AfterRender(); } catch (e) { } return r; };
  }
  console.log('P1-A ready');
})(); } catch (e) { console.error('P1-A module failed:', e); }

/* ==================== P1-B：指标看板 + Top-N 存表 + 组合去重 ==================== */
try { (function () {
  const A = App, $ = id => document.getElementById(id), E = esc, T = (m, k) => toast(m, k);
  const AGGS2 = { sum: '求和', avg: '平均值', count: '计数', distinct: '去重计数', max: '最大值', min: '最小值' };
  const fmtN = n => (n == null || !isFinite(n)) ? '—' : (Math.abs(n) >= 1000 && Number.isInteger(n) ? n.toLocaleString('zh-CN') : (Math.round(n * 100) / 100).toString());
  function aggNum(kind, vals) {
    const nn = vals.map(Number).filter(x => isFinite(x));
    if (kind === 'count') return vals.filter(v => String(v == null ? '' : v).trim() !== '').length;
    if (kind === 'distinct') return new Set(vals.map(v => String(v == null ? '' : v).trim()).filter(v => v !== '')).size;
    if (kind === 'avg') return nn.length ? nn.reduce((a, b) => a + b, 0) / nn.length : null;
    if (kind === 'max') return nn.length ? Math.max.apply(null, nn) : null;
    if (kind === 'min') return nn.length ? Math.min.apply(null, nn) : null;
    return nn.reduce((a, b) => a + b, 0);
  }
  function board() {
    DB.board = DB.board || { name: '运营看板', cards: [] };
    DB.board.cards = DB.board.cards || [];
    return DB.board;
  }
  function tbls() { return (DB.pool || []).filter(t => (t.fields || []).length && (t.records || []).length); }
  /* 当前操作的目标表：数据表页取页面对应的表，其它页取数据池里选中的表 */
  function targetTable() {
    try {
      if (DB.ui.view === 'scenario') { const s = pageSource(curPage()); if (s && (s.fields || []).length) return s; }
    } catch (e) { }
    if (DB.ui.tableId) { const t = (DB.pool || []).find(x => x.id === DB.ui.tableId); if (t && (t.fields || []).length) return t; }
    return tbls()[0] || null;
  }

  function cardHTML(c, i) {
    const t = byId(DB.pool, c.tableId) || tbls()[0];
    if (!t) return `<div class="p0-kpi"><div class="hint">没有数据表</div></div>`;
    const f = byId(t.fields, c.fieldId) || (t.fields || [])[0];
    if (c.type === 'kpi') {
      const vals = (t.records || []).map(r => r.cells[f ? f.id : '']);
      const v = aggNum(c.agg || 'sum', vals);
      return `<div class="bd-card">
        <div class="bd-cap">${E(c.label || (f ? f.name : ''))}<span class="bd-sub">${E(t.name)} · ${AGGS2[c.agg] || '求和'}</span>
          <span class="bd-del" onclick="App.p1BoardDel(${i})">×</span></div>
        <div class="bd-big">${fmtN(v)}</div>
      </div>`;
    }
    /* 分组条形图 */
    const dim = byId(t.fields, c.dimId) || (t.fields || [])[0];
    const groups = {};
    (t.records || []).forEach(r => {
      const k = String(r.cells[dim.id] == null ? '' : r.cells[dim.id]).trim() || '(空)';
      (groups[k] = groups[k] || []).push(f ? r.cells[f.id] : 1);
    });
    let arr = Object.keys(groups).map(k => ({ k: k, v: aggNum(c.agg || 'sum', groups[k]) || 0 }));
    arr.sort((a, b) => b.v - a.v);
    if (arr.length > 8) {
      const rest = arr.slice(8);
      arr = arr.slice(0, 8);
      arr.push({ k: '其他(' + rest.length + ')', v: rest.reduce((s, x) => s + x.v, 0) });
    }
    const max = Math.max.apply(null, arr.map(x => Math.abs(x.v)).concat([1]));
    return `<div class="bd-card" style="grid-column:span 2">
      <div class="bd-cap">${E(c.label || ('按' + dim.name + '看' + (f ? f.name : '数量')))}<span class="bd-sub">${E(t.name)} · ${AGGS2[c.agg] || '求和'}</span>
        <span class="bd-del" onclick="App.p1BoardDel(${i})">×</span></div>
      <div style="margin-top:8px">${arr.map(x => `<div class="bd-row"><span class="bd-k">${E(x.k)}</span><span class="bd-bar"><i style="width:${Math.max(2, Math.abs(x.v) / max * 100)}%"></i></span><span class="bd-v">${fmtN(x.v)}</span></div>`).join('')}</div>
    </div>`;
  }

  function renderBoard() {
    const b = board();
    $('wsHead').innerHTML = '<div class="ws-title"><span class="emoji">📈</span>指标看板</div>' +
      '<div class="ws-actions"><button class="btn sm" onclick="App.p1BoardAdd(\'kpi\')">＋ 指标卡</button><button class="btn sm" onclick="App.p1BoardAdd(\'chart\')">＋ 图表卡</button></div>';
    $('wsBody').innerHTML = b.cards.length
      ? `<div class="bd-grid">${b.cards.map(cardHTML).join('')}</div>`
      : `<div class="card"><h3>📈 一屏看完 <span style="font-size:11px;color:var(--txt3)">KPI + 分组图</span></h3>
         <div class="hint">还没有卡片。点右上「＋ 指标卡」加一个总金额/总单量，或「＋ 图表卡」按服务商、月份摆一排条形。卡片跟数据实时联动。</div></div>`;
  }

  A.goBoard = function () { DB.ui.view = 'board'; persist(); renderAll(); };
  A.p1BoardAdd = function (type) {
    const ts = tbls(); if (!ts.length) return T('先去导入数据', 'err');
    const t0 = ts[0];
    const fopts = t => (t.fields || []).map(f => `<option value="${f.id}">${E(f.name)}（${f.type}）</option>`).join('');
    openModal(type === 'kpi' ? '新建指标卡' : '新建图表卡',
      `<div class="field"><label>数据表</label><select id="bdT">${ts.map(t => `<option value="${t.id}">${E(t.name)}</option>`).join('')}</select></div>
       <div class="field"><label>${type === 'kpi' ? '数值列' : '数值列（柱高）'}</label><select id="bdF">${fopts(t0)}</select></div>
       ${type === 'chart' ? `<div class="field"><label>分类列（横轴）</label><select id="bdD">${fopts(t0)}</select></div>` : ''}
       <div class="field"><label>聚合方式</label><select id="bdA">${Object.keys(AGGS2).map(k => `<option value="${k}">${AGGS2[k]}</option>`).join('')}</select></div>
       <div class="field"><label>卡片标题（可留空）</label><input id="bdL" placeholder="如：南区运费合计"></div>
       <div class="hint">图表卡按分类列聚合后取前 8 项，其余归入「其他」。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.p1BoardSave('${type}')">添加</button>`);
    $('bdT').onchange = function () {
      const t = byId(DB.pool, this.value) || t0;
      $('bdF').innerHTML = fopts(t);
      if ($('bdD')) $('bdD').innerHTML = fopts(t);
    };
  };
  A.p1BoardSave = function (type) {
    const t = byId(DB.pool, $('bdT').value); if (!t) return;
    const c = { type: type, tableId: t.id, fieldId: $('bdF').value, agg: $('bdA').value, label: $('bdL').value.trim() };
    if (type === 'chart') c.dimId = $('bdD').value;
    board().cards.push(c);
    persist(); closeModal(); renderAll(); T('已添加');
  };
  A.p1BoardDel = function (i) {
    if (!confirm('删掉这张卡？')) return;
    board().cards.splice(i, 1); persist(); renderAll();
  };

  /* ---------- Top-N 生成新表 ---------- */
  A.p1TopN = function () {
    const t = targetTable();
    if (!t) return T('没有可用表', 'err');
    const fopts = (t.fields || []).map(f => `<option value="${f.id}">${E(f.name)}</option>`).join('');
    openModal('取 Top-N 存成新表 · ' + t.name,
      `<div class="field"><label>按哪列排</label><select id="tnF">${fopts}</select></div>
       <div class="field"><label>方向</label><select id="tnD"><option value="desc">从大到小</option><option value="asc">从小到大</option></select></div>
       <div class="field"><label>取多少行</label><input id="tnN" value="20"></div>
       <div class="hint">原表不动，结果放进数据池，可继续拿去分析或导出。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.p1TopNDo('${t.id}')">生成</button>`);
  };
  A.p1TopNDo = function (tid) {
    const t = findTable(tid); if (!t) return;
    const fid = $('tnF').value, desc = $('tnD').value === 'desc', n = Math.max(1, parseInt($('tnN').value) || 20);
    const key = r => { const v = r.cells[fid]; const num = parseFloat(String(v).replace(/[￥¥,%\s]/g, '')); return isFinite(num) ? num : String(v == null ? '' : v); };
    const recs = (t.records || []).slice().sort((a, b) => {
      const x = key(a), y = key(b);
      if (typeof x === 'number' && typeof y === 'number') return desc ? y - x : x - y;
      return desc ? String(y).localeCompare(String(x), 'zh') : String(x).localeCompare(String(y), 'zh');
    }).slice(0, n);
    snapshot();
    const fname = (byId(t.fields, fid) || {}).name || '';
    let nm = t.name + '_Top' + n + '(' + fname + ')', k = 2; const base = nm;
    while (DB.pool.some(x => x.name === nm)) nm = base + ' (' + (k++) + ')';
    DB.pool.push({ id: uid('t'), name: nm, emoji: '🔝', fields: JSON.parse(JSON.stringify(t.fields)), records: JSON.parse(JSON.stringify(recs)), _source: { file: t.name + ' Top' + n, at: Date.now() } });
    persist(); closeModal(); renderAll(); T('已生成「' + nm + '」' + recs.length + ' 行');
  };

  /* ---------- 组合键去重 ---------- */
  A.p1Dedup = function () {
    const t = targetTable();
    if (!t) return T('没有可用表', 'err');
    const chips = (t.fields || []).map(f => `<label class="p1-ddchip"><input type="checkbox" class="p1dd" value="${f.id}" style="width:auto;margin-right:4px">${E(f.name)}</label>`).join('');
    openModal('按多列组合去重 · ' + t.name,
      `<div class="hint" style="margin-bottom:8px">勾选的列组合起来当主键，值完全相同的只留一条。不勾就用整行比对。</div>
       <div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px">${chips}</div>
       <div class="field"><label>保留哪一条</label><select id="ddK"><option value="first">第一条</option><option value="last">最后一条</option></select></div>
       <div class="hint">原表不动，去重结果存成新表（不覆盖原数据）。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.p1DedupDo('${t.id}')">生成去重表</button>`);
  };
  A.p1DedupDo = function (tid) {
    const t = findTable(tid); if (!t) return;
    const keys = Array.from(document.querySelectorAll('.p1dd')).filter(c => c.checked).map(c => c.value).filter(k => (t.fields || []).some(f => f.id === k));
    const keepLast = $('ddK').value === 'last';
    const mapKey = r => keys.length ? keys.map(k => String(r.cells[k] == null ? '' : r.cells[k]).trim()).join('\u0001') : (t.fields || []).map(f => String(r.cells[f.id] == null ? '' : r.cells[f.id]).trim()).join('\u0001');
    const seen = new Map(); let removed = 0;
    const keep = [];
    (t.records || []).forEach(r => {
      const k = mapKey(r);
      if (seen.has(k)) { removed++; if (keepLast) { keep[seen.get(k)] = r; } return; }
      seen.set(k, keep.length); keep.push(r);
    });
    snapshot();
    let nm = t.name + '_去重', k2 = 2; const base = nm;
    while (DB.pool.some(x => x.name === nm)) nm = base + ' (' + (k2++) + ')';
    DB.pool.push({ id: uid('t'), name: nm, emoji: '🧹', fields: JSON.parse(JSON.stringify(t.fields)), records: JSON.parse(JSON.stringify(keep)), _source: { file: t.name + ' 去重(' + (keys.length || '整行') + ')', at: Date.now() } });
    persist(); closeModal(); renderAll();
    T('去重完成：' + t.records.length + ' → ' + keep.length + ' 行（删掉 ' + removed + '）');
  };

  /* ---------- 视图路由 + 工具栏按钮 ---------- */
  const prevWS2 = window.renderWS;
  window.renderWS = function () {
    if (DB.ui.view === 'board') return renderBoard();
    return prevWS2 && prevWS2();
  };
  const prevAfter = window._p1AfterRender;
  window._p1AfterRender = function () {
    try {
      if (typeof prevAfter === 'function') prevAfter();
      if (DB.ui.view !== 'scenario') return;
      const bar = $('p1btnInfer') ? $('p1btnInfer').parentNode : null;
      if (!bar) return;
      if (!$('p1btnTop')) {
        const b = document.createElement('button');
        b.className = 'btn sm'; b.id = 'p1btnTop'; b.textContent = '🔝 Top-N';
        b.onclick = () => App.p1TopN();
        bar.appendChild(b);
      }
      if (!$('p1btnDd')) {
        const b = document.createElement('button');
        b.className = 'btn sm'; b.id = 'p1btnDd'; b.textContent = '🧹 组合去重';
        b.onclick = () => App.p1Dedup();
        bar.appendChild(b);
      }
    } catch (e) { }
  };
  console.log('P1-B ready');
})(); } catch (e) { console.error('P1-B module failed:', e); }

/* ==================== P2：模块库（跨项目复用大节点） ==================== */
try { (function () {
  const A = App, $ = id => document.getElementById(id), E = esc, T = (m, k) => toast(m, k);
  const COLORS = ['#6d8cff', '#3ddc97', '#ffb84d', '#ff8fb1', '#4dd0e1'];

  function lib() {
    DB.lib = DB.lib || {};
    if (!DB.lib.cats || !DB.lib.cats.length) DB.lib.cats = [
      { id: 'c_calc', name: '运算 / 计算' },
      { id: 'c_cost', name: '成本核算' },
      { id: 'c_clean', name: '清洗加工' },
      { id: 'c_other', name: '其它' }
    ];
    if (!DB.lib.mods) DB.lib.mods = [];
    return DB.lib;
  }

  /* ---------- 打包：大节点 → 模块（只留结构，不含数据） ---------- */
  function packGroup(gid) {
    const s = curScenario();
    const pages = (s.pages || []).filter(pg => pg.groupId === gid);
    if (!pages.length) return null;
    const sheets = pages.map(pg => {
      const idx = {};
      const nodes = (pg.nodes || []).map((n, i) => {
        idx[n.id] = i;
        const o = { type: n.type, label: n.label || '', x: n.x, y: n.y, shape: n.shape, op: n.op, value: n.value, color: n.color, agg: n.agg, groupFieldId: '', _t: '', _f: '', _gf: '', _vf: '', _fs: [], _rt: '', _rf: '', _pname: '', _pval: null };
        if (n.type === 'column' || n.type === 'groupby' || n.type === 'table') {
          const t = findTable(n.tableId);
          o._t = t ? t.name : '';
          if (n.type === 'column') { const f = t && byId(t.fields, n.fieldId); o._f = f ? f.name : ''; }
          if (n.type === 'groupby') {
            const gf = t && byId(t.fields, n.groupFieldId), vf = t && byId(t.fields, n.valueFieldId);
            o._gf = gf ? gf.name : ''; o._vf = vf ? vf.name : '';
          }
          if (n.type === 'table') o._fs = (t ? t.fields : []).filter(f => (n.tableFields || []).indexOf(f.id) >= 0).map(f => f.name);
        }
        if (n.type === 'ref') {
          const t = findTable(n.refTableId); o._rt = t ? t.name : '';
          const f = t && byId(t.fields, n.refFieldId); o._rf = f ? f.name : '';
        }
        if (n.type === 'param') {
          const pa = (s.params || []).find(x => x.id === n.paramId); o._pname = pa ? pa.name : ''; o._pval = pa ? pa.value : null;
        }
        return o;
      });
      const links = (pg.links || []).map(l => ({ from: idx[l.from], to: idx[l.to], port: l.port }))
        .filter(l => l.from !== undefined && l.to !== undefined);
      const calc = (pg.calcFields || []).map(c => ({ name: c.name, ni: idx[c.nodeId] })).filter(c => c.ni !== undefined);
      return { name: pg.name, nodes, links, calc };
    });
    return sheets;
  }

  /* ---------- 还原：模块 → 当前项目里的大节点 ---------- */
  function resolveTable(tname, map) {
    const pool = DB.pool || [];
    if (!pool.length) return null;
    if (map && typeof map === 'object') {
      if (Object.prototype.hasOwnProperty.call(map, tname)) {
        if (!map[tname]) return null;             /* 显式选了"留空" */
        const t = pool.find(x => x.id === map[tname]);
        if (t) return t;
      }
    }
    let t = pool.find(x => x.name === tname);
    if (!t) t = pool.find(x => tname && (x.name.indexOf(tname) === 0 || tname.indexOf(x.name) === 0));
    return t || pool[0];
  }
  /* 模块里用到的表名清单 */
  function modTables(m) {
    const out = [];
    (m.sheets || []).forEach(sh => (sh.nodes || []).forEach(n => {
      [n._t, n._rt].forEach(tn => { if (tn && out.indexOf(tn) < 0) out.push(tn); });
    }));
    return out;
  }
  function pickDefault(tname) {
    const pool = DB.pool || [];
    const exact = pool.find(x => x.name === tname);
    if (exact) return exact.id;
    const near = pool.find(x => tname && (x.name.indexOf(tname) === 0 || tname.indexOf(x.name) === 0));
    return near ? near.id : (pool[0] ? pool[0].id : '');
  }
  function resolveField(t, fname) {
    if (!t) return null;
    return (t.fields || []).find(f => f.name === fname) || (t.fields || [])[0] || null;
  }

  /* 模块里"每次可能不同"的输入：参数节点 + 固定数值节点（都列出来让用户当场填） */
  function modParams(m) {
    const out = [], seen = {};
    (m.sheets || []).forEach(sh => (sh.nodes || []).forEach((n, i) => {
      if (n.type === 'param') {
        const nm = n._pname || '参数';
        const key = 'p:' + nm;
        if (seen[key]) { if (n._pval != null) seen[key].value = n._pval; return; }
        seen[key] = { key, name: nm, value: (n._pval != null ? n._pval : 1), kind: 'param' }; out.push(seen[key]);
      } else if (n.type === 'const') {
        const key = 'c:' + sh.name + ':' + i;
        out.push({ key, name: (n.label && n.label.trim() ? n.label.trim() : '固定数值') + '（' + sh.name + '）', value: (n.value != null ? n.value : ''), kind: 'const' });
      }
    }));
    return out;
  }
  /* 参数名去重：同名时自动加 (2)(3) */
  function uniqPName(base, list) {
    const b = String(base || '参数').replace(/\(\d+\)$/, '');
    if (!list.some(x => x.name === b)) return b;
    let i = 2; while (list.some(x => x.name === b + '(' + i + ')')) i++;
    return b + '(' + i + ')';
  }

  A.libInsert = function (mid, map, pcfg) {
    const m = lib().mods.find(x => x.id === mid); if (!m) return T('模块不存在', 'err');
    /* 首次调用：若无同名表，或模块带参数（每次值可能不同），先让用户确认 */
    if (!map && !pcfg) {
      const pool = DB.pool || [];
      const need = modTables(m);
      const unmatched = need.filter(t => !pool.some(x => x.name === t));
      const ps = modParams(m);
      const needMap = !!(need.length && unmatched.length && pool.length);
      if (needMap || ps.length) {
        const mapRows = !needMap ? '' : ('<div style="font-weight:600;font-size:12px;margin:10px 0 2px">数据源对应</div>' +
          '<div class="hint" style="margin-bottom:6px">当前数据池里没有同名表，请指定用哪一张（列名按名字自动对）。</div>' +
          need.map(t => {
            const exact = pool.some(x => x.name === t);
            const opts = pool.map(x => `<option value="${x.id}" ${x.id === pickDefault(t) ? 'selected' : ''}>${E(x.name)}（${x.records.length} 行）</option>`).join('');
            return `<div style="display:flex;gap:8px;align-items:center;padding:7px 0;border-bottom:1px solid var(--line);font-size:12px">
              <span style="min-width:130px;color:${exact ? 'var(--ok)' : 'var(--warn,#ffb84d)'}">${E(t)}</span>
              <span style="color:var(--txt3)">→</span>
              <select class="libMap" data-tname="${E(t)}" style="flex:1;padding:5px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px">
                <option value="">（留空，插入后手动选表）</option>${opts}
              </select></div>`;
          }).join(''));
        const cur = (curScenario() || {}).params || [];
        const pRows = !ps.length ? '' : ('<div style="font-weight:600;font-size:12px;margin:12px 0 2px">本次参数值</div>' +
          '<div class="hint" style="margin-bottom:6px">每次插入各填各的值，互不影响（同项目插两次可给不同倍率）。计算列名沿用模块里定好的名字，插入后可点住改名。</div>' +
          ps.map((pa, k) => `<div style="display:flex;gap:8px;align-items:center;padding:7px 0;border-bottom:1px solid var(--line);font-size:12px">
            <span style="min-width:130px">${E(pa.name)}</span>
            <input class="libPv" data-pkey="${E(pa.key)}" value="${pa.value == null ? '' : E(String(pa.value))}" style="width:90px;padding:5px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px;text-align:right">
            ${pa.kind === 'param' ? `<select class="libPl" data-pkey="${E(pa.key)}" style="flex:1;padding:5px 8px;border-radius:6px;background:rgba(10,14,26,.8);border:1px solid var(--line);color:var(--txt);font-size:12px">
              <option value="">新建独立参数（推荐）</option>
              ${cur.filter(x => x.name !== pa.name).map(x => `<option value="${x.id}">关联已有：${E(x.name)}（现值 ${E(String(x.value))}）</option>`).join('')}
            </select>` : '<span style="flex:1;color:var(--txt3);font-size:11px">只在本次插入生效，改完不影响模块本身</span>'}
          </div>`).join(''));
        openModal('插入 · ' + m.name,
          `<div style="max-height:320px;overflow:auto">${mapRows}${pRows}</div>`,
          `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.libInsertGo('${mid}')">确认插入</button>`);
        return;
      }
    }
    let s = curScenario();
    if (!s) { if (typeof A.newScenario === 'function') { A.newScenario(); s = curScenario(); } }
    if (!s) return T('先建一个项目', 'err');
    snapshot();
    /* 同名大节点自动加序号，并在画布上垂直错开，避免叠在一起 */
    const gs = s.groups || [];
    let gname = m.name, gi = 2;
    while (gs.some(x => x.name === gname)) { gname = m.name + '(' + (gi++) + ')'; }
    let gy = 60; gs.forEach(o => { gy = Math.max(gy, (o.y || 0) + (o.h || 420) + 48); });
    const g = { id: uid('g'), name: gname, x: 60, y: gy, w: 560, h: 420, color: COLORS[(s.groups || []).length % COLORS.length] };
    s.groups = s.groups || []; s.groups.push(g);
    let firstPage = null, needBind = 0;
    const pmap = {};                       /* 本次插入内同名参数只建一个 */
    if (!s.params) s.params = [];
    (m.sheets || []).forEach(sh => {
      const pg = { id: uid('pg'), name: sh.name, groupId: g.id, sourceTableId: '', nodes: [], links: [], calcFields: [], extraFields: [], extraCells: {}, extraRows: 0, _mode: 'node' };
      const ids = [];
      sh.nodes.forEach((n, ni) => {
        const nn = JSON.parse(JSON.stringify(n));
        const nid = uid('n'); ids.push(nid);
        nn.id = nid; nn.x = (n.x || 20) + 60; nn.y = (n.y || 20) + 80; delete nn._t; delete nn._f; delete nn._gf; delete nn._vf; delete nn._fs; delete nn._rt; delete nn._rf; delete nn._pname; delete nn._pval;
        if (n.type === 'column' || n.type === 'groupby' || n.type === 'table') {
          const t = resolveTable(n._t, map); if (!t) { nn.tableId = ''; needBind++; }
          else { nn.tableId = t.id; if (!pg.sourceTableId) pg.sourceTableId = t.id; }
          if (n.type === 'column') { const f = resolveField(t, n._f); nn.fieldId = f ? f.id : ''; if (!f) needBind++; }
          if (n.type === 'groupby') {
            const gf = resolveField(t, n._gf), vf = resolveField(t, n._vf);
            nn.groupFieldId = gf ? gf.id : ''; nn.valueFieldId = vf ? vf.id : '';
          }
          if (n.type === 'table') {
            nn.tableFields = (t ? (t.fields || []) : []).filter(f => (n._fs || []).indexOf(f.name) >= 0).map(f => f.id);
          }
        }
        if (n.type === 'ref') {
          const t = resolveTable(n._rt, map); nn.refTableId = t ? t.id : '';
          const f = resolveField(t, n._rf); nn.refFieldId = f ? f.id : '';
        }
        if (n.type === 'param') {
          const key = n._pname || '参数';
          const pkey = 'p:' + key;
          const cfg = (pcfg && pcfg[pkey]) || null;
          if (cfg && cfg.linkId) {           /* 用户选择关联项目里已有的参数 */
            const pa = s.params.find(x => x.id === cfg.linkId);
            nn.paramId = pa ? pa.id : '';
            if (pa) pmap[pkey] = pa.id;
          } else if (pmap[pkey]) {
            nn.paramId = pmap[pkey];
          } else {
            let v = cfg && cfg.v !== '' && cfg.v != null ? cfg.v : (n._pval != null ? n._pval : 1);
            if (typeof v === 'string') { const num = parseFloat(v); if (v.trim() !== '' && !isNaN(num)) v = num; }
            const pa = { id: uid('p'), name: uniqPName(key, s.params), value: (v === undefined || v === '' || (typeof v === 'number' && isNaN(v))) ? 1 : v, desc: '' };
            s.params.push(pa); pmap[pkey] = pa.id; nn.paramId = pa.id;
          }
        }
        if (n.type === 'const' && pcfg) {     /* 固定数值节点：按本次填的值覆盖 */
          const ck = 'c:' + sh.name + ':' + ni;
          const cv = pcfg[ck] && pcfg[ck].v;
          if (cv !== undefined && cv !== '' && cv !== null) {
            let v = cv;
            if (typeof v === 'string') { const num = parseFloat(v); if (!isNaN(num) && String(num) === v.trim()) v = num; }
            nn.value = v;
          }
        }
        pg.nodes.push(nn);
      });
      (sh.links || []).forEach(l => {
        pg.links.push({ id: uid('l'), from: ids[l.from], to: ids[l.to], port: (l.port !== undefined ? l.port : 0) });
      });
      (sh.calc || []).forEach(c => {
        if (ids[c.ni]) pg.calcFields.push({ id: uid('cf'), name: c.name, nodeId: ids[c.ni] });
      });
      s.pages.push(pg);
      if (!firstPage) firstPage = pg;
    });
    m.uses = (m.uses || 0) + 1;
    DB.ui.openProj = s.id; DB.ui.scenarioId = s.id;
    DB.ui.openSheets = DB.ui.openSheets || {}; DB.ui.openSheets[s.id] = true;
    if (firstPage) DB.ui.pageId = firstPage.id;
    DB.ui.view = 'canvas';
    persist(); renderAll();
    T(needBind ? ('已插入「' + m.name + '」，' + needBind + ' 处引用未匹配到当前数据，请到大节点里手动选表/选列') : ('已插入「' + m.name + '」· ' + (m.sheets || []).length + ' 个 Sheet'));
  };

  A.libInsertGo = function (mid) {
    const map = {}, pcfg = {};
    document.querySelectorAll('.libMap').forEach(sel => { map[sel.getAttribute('data-tname')] = sel.value; });
    document.querySelectorAll('.libPv').forEach(inp => {
      const k = inp.getAttribute('data-pkey');
      pcfg[k] = pcfg[k] || {}; pcfg[k].v = inp.value.trim() === '' ? '' : inp.value.trim();
    });
    document.querySelectorAll('.libPl').forEach(sel => {
      const k = sel.getAttribute('data-pkey');
      pcfg[k] = pcfg[k] || {}; pcfg[k].linkId = sel.value || '';
    });
    closeModal();
    setTimeout(() => App.libInsert(mid, map, pcfg), 0);
  };
  A.libInsertWithMap = function (mid) { A.libInsertGo(mid); };

  /* ---------- 存为模块（从当前项目的大节点） ---------- */
  A.libSave = function (gid) {
    const s = curScenario();
    const g = gid ? byId(s.groups, gid) : null;
    if (!g) {
      const p = curPage();
      if (!p || !p.groupId) return T('当前 Sheet 还没归入大节点，先把它归到一个大节点里', 'err');
      return A.libSave(p.groupId);
    }
    const sheets = packGroup(g.id);
    if (!sheets) return T('这个大节点下没有 Sheet', 'err');
    const cats = lib().cats;
    const sel = cats.map(c => `<option value="${c.id}">${E(c.name)}</option>`).join('');
    const sum = sheets.map(sh => `<div style="font-size:11.5px;color:var(--txt3)">· ${E(sh.name)}：${sh.nodes.length} 节点 / ${sh.links.length} 连线</div>`).join('');
    openModal('存为模块 · ' + g.name,
      `<div class="field"><label>模块名称</label><input id="libName" value="${E(g.name)}"></div>
       <div class="field"><label>分类</label><select id="libCat">${sel}</select></div>
       <div class="field"><label>说明（可选）</label><textarea id="libDesc" rows="2" style="width:100%" placeholder="这套东西算的是什么、适合什么数据"></textarea></div>
       <div style="font-size:12px;color:var(--txt2);margin-bottom:6px">将收录以下结构（<b>不含数据</b>，只存节点与连线）：</div>
       ${sum}
       <div class="hint" style="margin-top:8px">插入到别的项目时，表名/列名会按名称自动对到那边的数据；找不到的会留给手动绑定。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.libSaveDo('${g.id}')">存进模块库</button>`);
  };
  A.libSaveDo = function (gid) {
    const s = curScenario(), g = byId(s.groups, gid); if (!g) return;
    const sheets = packGroup(gid);
    const L = lib();
    const name = ($('libName').value || '').trim() || g.name;
    const exist = L.mods.find(m => m.name === name);
    if (exist && !confirm('模块库里已有同名模块「' + name + '」，覆盖它？')) return;
    const data = {
      id: exist ? exist.id : uid('md'), name: name, catId: $('libCat').value, desc: ($('libDesc').value || '').trim(),
      sheets: sheets, uses: exist ? exist.uses : 0, at: Date.now(), from: s.name
    };
    if (exist) Object.assign(exist, data); else L.mods.push(data);
    persist(); closeModal(); renderAll();
    T('已存入模块库：' + name + '（' + sheets.length + ' 个 Sheet）');
  };

  /* ---------- 模块库页面 ---------- */
  function modLogic(m) {
    return (m.sheets || []).map(sh => {
      const kinds = {};
      sh.nodes.forEach(n => {
        const k = n.type === 'op' ? '运算' : n.type === 'groupby' ? '分组' : n.type === 'column' ? '取列' : n.type === 'table' ? '整表' : n.type === 'param' ? '参数' : n.type === 'const' ? '数值' : n.type === 'ref' ? '引用' : '节点';
        kinds[k] = (kinds[k] || 0) + 1;
      });
      const desc = Object.keys(kinds).map(k => k + '×' + kinds[k]).join(' · ');
      return `<div style="font-size:11px;color:var(--txt3);margin-top:3px">· ${E(sh.name)}：${desc || '空'}</div>`;
    }).join('');
  }

  function renderLib() {
    const L = lib();
    DB.ui.libCat = DB.ui.libCat || '';
    const cur = DB.ui.libCat;
    const list = L.mods.filter(m => !cur || m.catId === cur);
    $('wsHead').innerHTML = '<div class="ws-title"><span class="emoji">📚</span>模块库</div>' +
      '<div class="ws-actions"><button class="btn sm" onclick="App.libSave(null)">＋ 从当前大节点收录</button><button class="btn sm" onclick="App.libNewCat()">＋ 分类</button></div>';
    const chips = `<span class="p0-chip ${!cur ? 'on' : ''}" onclick="App.libSetCat('')">全部 ${L.mods.length}</span>` +
      L.cats.map(c => {
        const n = L.mods.filter(m => m.catId === c.id).length;
        return `<span class="p0-chip ${cur === c.id ? 'on' : ''}" onclick="App.libSetCat('${c.id}')">${E(c.name)} ${n}
          <span style="color:var(--txt3);font-size:10px" onclick="event.stopPropagation();App.libDelCat('${c.id}')">×</span></span>`;
      }).join('');
    const cards = list.map(m => `<div class="bd-card" style="min-height:auto">
        <div class="bd-cap">${E(m.name)}<span class="bd-sub">${E((L.cats.find(c => c.id === m.catId) || {}).name || '未分类')} · ${(m.sheets || []).length} 个 Sheet · 用过 ${m.uses || 0} 次</span>
          <span class="bd-del" onclick="App.libDel('${m.id}')" title="删除模块">×</span></div>
        ${m.desc ? `<div style="font-size:11.5px;color:var(--txt2);margin-top:6px">${E(m.desc)}</div>` : ''}
        <div style="margin-top:6px">${modLogic(m)}</div>
        <div style="display:flex;gap:8px;margin-top:10px;flex-wrap:wrap">
          <span class="p0-tag" style="cursor:pointer" onclick="App.libInsert('${m.id}')">插入到当前项目</span>
          <span class="mini-ic" onclick="App.libEdit('${m.id}')">改名/分类</span>
          <span class="mini-ic" onclick="App.libSave(null)">覆盖更新</span>
        </div>
      </div>`).join('');
    $('wsBody').innerHTML = `<div class="card" style="margin-bottom:14px"><div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center">${chips}</div></div>` +
      (list.length ? `<div class="bd-grid lib-grid">${cards}</div>` :
        `<div class="card"><h3>📚 这里放你搭好的东西</h3>
         <div class="hint">在任意项目里把一套运算/清洗/分组搭成「大节点」，然后在画布上点「📚 存为模块」，它就会出现在这里。<br>
         模块只记录<b>结构和逻辑</b>（节点、连线、参数、引用的是哪个字段名），不存数据；插到别的项目时按表名/列名自动对应。</div></div>`);
  }

  A.goModules = function () { DB.ui.view = 'modules'; persist(); renderAll(); };
  A.libSetCat = function (c) { DB.ui.libCat = c; persist(); renderAll(); };
  A.libNewCat = function () {
    openModal('新建分类',
      `<div class="field"><label>分类名称</label><input id="libCatName" placeholder="例如：运费 / 对账 / 清洗"></div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.libNewCatSave()">确定</button>`);
  };
  A.libNewCatSave = function () {
    const i = document.getElementById('libCatName');
    const v = (i ? i.value : '').trim();
    if (!v) return T('请输入分类名称', 'err');
    lib().cats.push({ id: uid('c'), name: v });
    closeModal(); persist(); renderAll(); T('已新增分类');
  };
  A.libDelCat = function (cid) {
    const L = lib();
    if (L.mods.some(m => m.catId === cid)) return T('这个分类下还有模块，先移走再删', 'err');
    if (!confirm('删除这个分类？')) return;
    L.cats = L.cats.filter(c => c.id !== cid); persist(); renderAll();
  };
  A.libDel = function (mid) {
    const L = lib(), m = L.mods.find(x => x.id === mid); if (!m) return;
    if (!confirm('删除模块「' + m.name + '」？已插到项目里的不受影响。')) return;
    L.mods = L.mods.filter(x => x.id !== mid); persist(); renderAll(); T('已删除');
  };
  A.libEdit = function (mid) {
    const L = lib(), m = L.mods.find(x => x.id === mid); if (!m) return;
    openModal('编辑模块 · ' + m.name,
      `<div class="field"><label>名称</label><input id="libName" value="${E(m.name)}"></div>
       <div class="field"><label>分类</label><select id="libCat">${L.cats.map(c => `<option value="${c.id}" ${c.id === m.catId ? 'selected' : ''}>${E(c.name)}</option>`).join('')}</select></div>
       <div class="field"><label>说明</label><textarea id="libDesc" rows="2" style="width:100%">${E(m.desc)}</textarea></div>
       <div class="hint">要改结构，请在项目里改好大节点，再点「覆盖更新」重新收录。</div>`,
      `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.libEditDo('${mid}')">保存</button>`);
  };
  A.libEditDo = function (mid) {
    const L = lib(), m = L.mods.find(x => x.id === mid); if (!m) return;
    m.name = ($('libName').value || '').trim() || m.name;
    m.catId = $('libCat').value;
    m.desc = ($('libDesc').value || '').trim();
    persist(); closeModal(); renderAll(); T('已保存');
  };

  /* ---------- 视图路由 + 画布「存为模块」按钮 + 总览入口 ---------- */
  const prevWS3 = window.renderWS;
  window.renderWS = function () {
    if (DB.ui.view === 'modules') return renderLib();
    return prevWS3 && prevWS3();
  };
  const prevAfter3 = window._p1AfterRender;
  window._p1AfterRender = function () {
    try {
      if (typeof prevAfter3 === 'function') prevAfter3();
      /* 画布工具条加按钮 */
      if (DB.ui.view === 'canvas') {
        const bar = document.querySelector('.node-canvas') ? document.querySelector('.node-canvas').previousElementSibling : null;
        const addBtn = document.querySelector('[onclick*="App.addGroup()"]');
        if (addBtn && !$('libSaveBtn')) {
          const b = document.createElement('button');
          b.className = 'btn sm'; b.id = 'libSaveBtn'; b.textContent = '📚 存为模块';
          b.title = '把当前大节点存进模块库，之后可在别的项目调用';
          b.onclick = () => App.libSave('');
          addBtn.parentNode.appendChild(b);
        }
      }
    } catch (e) { }
  };
  console.log('P2 lib ready');
})(); } catch (e) { console.error('P2 lib failed:', e); }

/* ==================================================================
   Stage 23：数据关联（本地文件夹 / 文件同步 + 自动清洗）+ 数据池批量删除
   - 关联文件夹：自动扫描现有文件，进数据池的同名文件夹；后续新增/变更自动同步
   - 关联文件：单个文件进数据池待清洗；文件变化时数据池同步更新
   - 首轮清洗后（给该文件夹的方案跑过一次），后续新文件自动按同方案清洗，结果进清洗结果
   - 数据池支持勾选批量删除
   ================================================================== */
(()=>{ try{
'use strict';
const DP=window.desktopAPI;
const E=s=>String(s==null?'':s);
const R=p=>p+'_'+Math.random().toString(36).slice(2,9);
const save=()=>{try{persist()}catch(e){}};
const T=(m,k)=>{try{toast(m,k)}catch(e){console.warn('[link]',m);}};

if(!DB.links)DB.links=[];
DB.links.forEach(l=>{ if(l.auto===undefined)l.auto=true; if(!l.planId)l.planId=''; });
if(!DB.ui.poolSel)DB.ui.poolSel=[];

/* ---------------- 路径 / 文件工具 ---------------- */
const basename=p=>String(p||'').replace(/^.*[\\/]/,'');
const stem=p=>basename(p).replace(/\.([^.]+)$/,'');
const ext=p=>{const m=String(p||'').match(/\.([A-Za-z0-9]+)$/);return m?m[1].toLowerCase():'';};
const isExcel=p=>['xlsx','xls','xlsm','xlsb'].indexOf(ext(p))>=0;
const b64ToBuf=b64=>{const bin=atob(String(b64||''));const n=bin.length;const u=new Uint8Array(n);for(let i=0;i<n;i++)u[i]=bin.charCodeAt(i);return u;};

function decodeBuf(buf){
  try{return new TextDecoder('utf-8').decode(buf);}catch(e){try{return new TextDecoder('gbk').decode(buf);}catch(_){return '';}}
}
function splitRows(text,sep){
  const rows=[];let cur='',row=[],inQ=false;
  for(let i=0;i<text.length;i++){
    const c=text[i];
    if(c==='"'){ if(inQ&&text[i+1]==='"'){cur+='"';i++;}else inQ=!inQ; }
    else if(c===sep&&!inQ){row.push(cur);cur='';}
    else if(c==='\n'&&!inQ){row.push(cur);rows.push(row);row=[];cur='';}
    else if(c==='\r'&&!inQ){}
    else cur+=c;
  }
  if(cur!==''||row.length){row.push(cur);rows.push(row);}
  return rows;
}
function readRows(text){
  const t=String(text||'').replace(/\uFEFF/g,'');
  if(!t.trim())return [];
  const first=t.split(/\r?\n/)[0]||'';
  const sep=first.indexOf('\t')>=0?'\t':',';
  return splitRows(t,sep).filter(r=>r.some(c=>String(c).trim()!==''));
}

function fileToBlocks(name,b64){
  const buf=b64ToBuf(b64);
  if(window._XL&&isExcel(name)){
    const tbs=window._XL.toTables(buf,stem(name))||[];
    return tbs.map(tb=>({name:tbs.length>1?(stem(name)+'_'+(tb.sheet||'')):stem(name),head:tb.head,rows:tb.rows}));
  }
  if(ext(name)==='json'){
    try{const r=window._MT&&window._MT.parse(decodeBuf(buf));
      if(r&&!r.err&&r.rows&&r.rows.length)return [{name:stem(name),head:r.head,rows:r.rows}];
    }catch(e){}
    return [];
  }
  const rows=readRows(decodeBuf(buf));
  if(!rows.length)return [];
  const head=rows[0].map((h,i)=>String(h==null?'':h).trim()||('列'+(i+1)));
  return [{name:stem(name),head:head,rows:rows.slice(1)}];
}

function buildLocalTable(name,head,rows,folderId,extra){
  const clean=(rows||[]).filter(r=>r&&r.some(c=>String(c==null?'':c).trim()!==''));
  if(!clean.length)return null;
  const fields=head.map((h,k)=>({id:R('f'),name:String(h==null?'':h).trim()||('列'+(k+1)),type:'text'}));
  const sample=clean.slice(0,300);
  fields.forEach((f,k)=>{
    if(/日期|时间|date|time|年月|月日|档期/i.test(f.name)&&window._dateNorm){
      f.type='date';
      clean.forEach(r=>{const d=window._dateNorm(r[k]);if(d)r[k]=d;});
      return;
    }
    const vals=sample.map(r=>String(r[k]==null?'':r[k]).trim()).filter(v=>v!=='');
    if(vals.length&&vals.every(v=>!isNaN(Number(v))))f.type='number';
  });
  const records=clean.map(r=>{
    const cells={};
    fields.forEach((f,k)=>{ cells[f.id]=(r[k]===undefined||r[k]===null)?'':r[k]; });
    return {id:R('r'),cells:cells};
  });
  let nm=name||'未命名表',i=2;const base=nm;
  while(DB.pool.some(t=>t.name===nm))nm=base+' ('+(i++)+')';
  return Object.assign({id:R('t'),name:nm,emoji:'📋',fields:fields,records:records,folderId:folderId||'',_source:{file:name,at:Date.now()}},extra||{});
}

function ensurePoolFolder(name){
  const ex=DB.folders.find(f=>!f.parentId&&f.name===name);
  if(ex)return ex.id;
  const f={id:R('fd'),name:name,parentId:''};
  DB.folders.push(f);return f.id;
}
function cleanFolderOf(link){
  const cr=(DB.cleanResult=DB.cleanResult||{tables:[],folders:[]});
  if(!cr.folders)cr.folders=[];
  const nm=(link.kind==='folder'?link.name:stem(link.path))+'_自动清洗';
  let f=cr.folders.find(x=>x.name===nm);
  if(!f){f={id:R('cf'),name:nm};cr.folders.push(f);}
  return f.id;
}

/* ---------------- 导入 + 自动清洗 ---------------- */
async function importOneFile(link,fileMeta){
  if(!DP)return [];
  const r=await DP.readFile(fileMeta.path);
  if(!r||!r.ok){link.lastError='读取失败：'+((r&&r.error)||'未知');return [];}
  const blocks=fileToBlocks(fileMeta.path,r.base64);
  const out=[];
  blocks.forEach((b,bi)=>{
    if(!b||!b.rows||!b.rows.length)return;
    const old=DB.pool.find(t=>t._srcPath===fileMeta.path&&(t._srcBlock||0)===bi);
    if(old){
      const nt=buildLocalTable(stem(fileMeta.path),b.head,b.rows,old.folderId,{_srcPath:fileMeta.path,_srcBlock:bi,_srcMtime:fileMeta.mtime,_linkId:link.id});
      if(nt){old.fields=nt.fields;old.records=nt.records;old._srcMtime=nt._srcMtime;old._linkId=link.id;out.push(old);}
    }else{
      const nm=blocks.length>1?(stem(fileMeta.path)+'_'+(b.name||(bi+1))):stem(fileMeta.path);
      const nt=buildLocalTable(nm,b.head,b.rows,link.folderId||'',{_srcPath:fileMeta.path,_srcBlock:bi,_srcMtime:fileMeta.mtime,_linkId:link.id});
      if(nt){DB.pool.push(nt);out.push(nt);}
    }
  });
  link.seen=link.seen||{};link.seen[fileMeta.path]=fileMeta.mtime;
  link.lastScan=Date.now();link.lastError='';
  return out;
}

function autoClean(link,tabs){
  if(!link.planId||!window._DW_RUNPLAN)return null;
  const plan=(DB.cleanPlans||[]).find(p=>p.id===link.planId);
  if(!plan)return null;
  let res=null;
  try{res=window._DW_RUNPLAN(plan,tabs);}catch(e){link.lastError='自动清洗失败：'+(e&&e.message||e);return null;}
  const mid=res&&res.mid;
  if(!mid||!mid.fields||!mid.fields.length)return null;
  const cr=(DB.cleanResult=DB.cleanResult||{tables:[],folders:[]});
  const fid=cleanFolderOf(link);
  let target=cr.tables.find(t=>t._autoKey===link.id);
  if(!target){
    target={id:R('cr'),name:((link.kind==='folder'?link.name:stem(link.path))+'_自动清洗'),_clean:true,folderId:fid,_autoKey:link.id,_planId:plan.id,
      fields:mid.fields.map(nm=>({id:R('f'),name:nm,type:'text'})),records:[]};
    cr.tables.push(target);
  }
  (mid.rows||[]).forEach(r=>{
    const cells={};
    target.fields.forEach(f=>{cells[f.id]=(r[f.name]===undefined||r[f.name]===null)?'':r[f.name];});
    target.records.push({id:R('r'),cells:cells});
  });
  target._planId=plan.id;target._at=Date.now();
  link.lastCleanAt=Date.now();link.lastCleanRows=target.records.length;
  return target;
}

/* ---------------- 监听事件 ---------------- */
const debounceMap=new Map();
let renderTimer=null;
/* 批量提示：一次导入多个文件时只弹一条汇总，避免刷屏 */
const syncBatch={n:0,rows:0,clean:0,err:0,timer:null};
function bumpSync(n,rows,cleaned,errMsg){
  syncBatch.n+=n||0;syncBatch.rows+=rows||0;
  if(cleaned)syncBatch.clean++;
  if(errMsg)syncBatch.err++;
  if(syncBatch.timer)return;
  syncBatch.timer=setTimeout(()=>{
    const b=Object.assign({},syncBatch);
    syncBatch.n=0;syncBatch.rows=0;syncBatch.clean=0;syncBatch.err=0;syncBatch.timer=null;
    if(b.n)T('已同步 '+b.n+' 个文件 · 共 '+b.rows+' 行'+(b.clean?(' · 自动清洗 '+b.clean+' 次'):''),'ok');
    else if(b.err)T('有 '+b.err+' 个文件没读出来（可能是空文件或格式不支持），已跳过','err');
  },1500);
}
function scheduleRender(){
  if(renderTimer)return;
  renderTimer=setTimeout(()=>{renderTimer=null;try{renderAll()}catch(e){}},700);
}
async function handleEvent(ev){
  const link=DB.links.find(l=>l.id===ev.linkId);
  if(!link||!link.auto)return;
  if(ev.evt==='unlink'){T('文件已移出：'+basename(ev.path));return;}
  const key=ev.linkId+'|'+ev.path;
  clearTimeout(debounceMap.get(key));
  debounceMap.set(key,setTimeout(async()=>{
    debounceMap.delete(key);
    try{
      const tabs=await importOneFile(link,ev);
      if(!tabs.length){bumpSync(0,0,false,'empty');return;}
      let cleaned=null;
      if(link.planId)cleaned=autoClean(link,tabs);
      link.log=(link.log||[]).concat([{at:Date.now(),file:basename(ev.path),evt:ev.evt,rows:tabs.reduce((n,t)=>n+t.records.length,0),clean:!!cleaned}]).slice(-30);
      save();
      bumpSync(tabs.length,tabs.reduce((n,t)=>n+t.records.length,0),!!cleaned);
      scheduleRender();
    }catch(e){bumpSync(0,0,false,(e&&e.message)||'同步失败');}
  },900));
}

if(DP){
  DP.onLinkEvent(handleEvent);
  DP.onLinkError(d=>{const l=DB.links.find(x=>x.id===d.linkId);if(l){l.lastError=d.msg;save();}});
}

/* 启动后恢复上次的关联，并补同步期间产生的新文件 */
setTimeout(async()=>{
  if(!DP||!DP.restoreLinks)return;
  try{
    const list=(await DP.restoreLinks())||[];
    for(const item of list){
      const link=DB.links.find(l=>l.id===item.linkId);
      if(!link)continue;
      for(const f of (item.files||[])){
        if(!f||!f.mtime)continue;
        const seen=(link.seen||{})[f.path];
        if(seen&&Math.abs(seen-f.mtime)<1000)continue;
        const tabs=await importOneFile(link,f);
        if(tabs.length){ if(link.planId)autoClean(link,tabs); bumpSync(tabs.length,tabs.reduce((n,t)=>n+t.records.length,0),!!link.planId); }
      }
    }
    if(list.length){save();renderAll();}
  }catch(e){}
},1600);

/* ---------------- 界面：数据关联面板 ---------------- */
function planName(id){const p=(DB.cleanPlans||[]).find(x=>x.id===id);return p?p.name:'—';}
function linkRowsHTML(){
  if(!DB.links.length)return `<div class="card"><div class="empty" style="padding:24px"><div class="icon">🔗</div><h3>还没有关联任何文件或文件夹</h3>
    <p>关联文件夹后，往里面丢新数据会自动进数据池；配好清洗方案后，新文件自动清洗进清洗结果。</p></div></div>`;
  return DB.links.map(l=>{
    const t=(l.lastScan&&new Date(l.lastScan).toLocaleString('zh-CN',{hour12:false}))||'—';
    const kind=l.kind==='folder'?'📁 文件夹':'📄 文件';
    const folderName=l.folderId?((DB.folders.find(f=>f.id===l.folderId)||{}).name||'—'):'—';
    return `<div class="card" style="margin-bottom:10px;padding:12px 14px">
      <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap">
        <b style="font-size:13.5px">${E(l.name)}</b>
        <span class="tag-chip">${kind}</span>
        <span class="tag-chip">${l.auto?'自动同步':'已暂停'}</span>
        <span class="tag-chip">数据池：${E(folderName)}</span>
        <span class="tag-chip">方案：${l.planId?E(planName(l.planId)):'未绑定'}</span>
        <span style="font-size:11.5px;color:var(--txt3)">最近扫描 ${t}</span>
      </div>
      <div style="font-size:11.5px;color:var(--txt3);margin-top:6px;word-break:break-all">${E(l.path)}</div>
      ${l.lastError?`<div style="font-size:11.5px;color:#ff7a7a;margin-top:4px">⚠ ${E(l.lastError)}</div>`:''}
      <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:10px">
        <button class="btn sm" onclick="App.linkRescan('${l.id}')">🔄 重新扫描</button>
        <button class="btn sm" onclick="App.linkSetPlan('${l.id}')">🧼 绑定清洗方案</button>
        <button class="btn sm" onclick="App.linkToggle('${l.id}')">${l.auto?'⏸ 暂停自动':'▶ 开启自动'}</button>
        <button class="btn sm danger" onclick="App.linkRemove('${l.id}')">取消关联</button>
      </div>
    </div>`;
  }).join('');
}

App.linkPanel=function(){
  if(!DP)return T('数据关联只在桌面版可用（网页版受浏览器限制）','err');
  openModal('🔗 数据关联',
    `<div class="desc" style="line-height:1.8">
      <b>同步文件夹</b>：把整个文件夹关进来，现有文件先全部进数据池（单独建一个同名文件夹），之后往里放新文件/改文件会自动同步。<br>
      <b>同步文件</b>：只盯单个文件，进数据池待清洗；源文件改了就同步更新数据池。<br>
      <span style="color:var(--txt3)">给文件夹绑定清洗方案后，跑过一次，之后新文件会自动清洗，结果进「清洗结果」。</span>
    </div>
    <div style="display:flex;gap:8px;margin:12px 0">
      <button class="btn primary" onclick="App.linkPickFolder()">📁 关联文件夹</button>
      <button class="btn" onclick="App.linkPickFile()">📄 关联文件</button>
    </div>`+linkRowsHTML(),
    `<button class="btn" onclick="App.closeModal()">关闭</button>`);
};

App.linkPickFolder=async function(){
  if(!DP)return;
  let folder=null;
  try{folder=await DP.pickFolder();}catch(e){return T('打开选择框失败','err');}
  if(!folder)return;
  window._linkDraft={kind:'folder',path:folder};
  const folderOpts=(DB.folders||[]).map(f=>`<option value="${f.id}">${E(f.name)}</option>`).join('');
  const planOpts=(DB.cleanPlans||[]).map(p=>`<option value="${p.id}">${E(p.name)}</option>`).join('');
  openModal('关联文件夹',
    `<div class="field"><label>文件夹</label><div class="hint" style="word-break:break-all">${E(folder)}</div></div>
     <div class="field"><label>显示名称</label><input id="lkName" value="${E(basename(folder))}"></div>
     <div class="field"><label>放到数据池的哪个文件夹</label>
       <select id="lkFolder"><option value="">自动新建同名文件夹</option>${folderOpts}</select></div>
     <div class="field"><label>首轮清洗方案（可先不选，之后在面板里绑定）</label>
       <select id="lkPlan"><option value="">暂不自动清洗</option>${planOpts}</select></div>
     <div class="hint">关联后会自动扫描该文件夹里现有的 Excel / CSV / TXT / JSON 文件并导入数据池；之后的新增和修改会自动同步。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.linkSaveFolder()">开始同步</button>`);
};

App.linkSaveFolder=async function(){
  const d=window._linkDraft;if(!d)return;
  const name=(document.getElementById('lkName').value||'').trim()||basename(d.path);
  const fid=document.getElementById('lkFolder').value||'';
  const planId=document.getElementById('lkPlan').value||'';
  const link={id:R('lk'),kind:'folder',path:d.path,name:name,planId:planId,auto:true,seen:{},folderId:fid||ensurePoolFolder(name),lastScan:0};
  DB.links.push(link);save();closeModal();
  T('正在扫描文件夹…');
  let files=[];
  try{const r=await DP.watchFolder(link.id,d.path);if(r&&r.error){link.lastError=r.error;T('监听失败：'+r.error,'err');save();return;}files=(r&&r.files)||[];}catch(e){T('监听失败：'+(e&&e.message||e),'err');return;}
  let tabs=[];
  for(const f of files){const got=await importOneFile(link,f);tabs=tabs.concat(got);}
  let cleaned=null;
  if(link.planId&&tabs.length)cleaned=autoClean(link,tabs);
  save();renderAll();
  openModal('关联完成 · '+E(name),
    `<div class="desc">文件夹已接管，后续有新文件会自动同步${link.planId?('，并按「'+E(planName(link.planId))+'」自动清洗'):''}。</div>
     <div style="margin-top:10px;font-size:12.5px;line-height:1.8">
     本次扫描到 ${files.length} 个数据文件，导入 ${tabs.length} 张表、共 ${tabs.reduce((n,t)=>n+t.records.length,0)} 行。
     ${cleaned?`<br>已自动清洗进「清洗结果」：${E(cleaned.name)}（${cleaned.records.length} 行）。`:''}</div>`,
    `<button class="btn primary" onclick="App.closeModal()">好</button>`);
};

App.linkPickFile=async function(){
  if(!DP)return;
  let files=null;
  try{files=await DP.pickFile();}catch(e){return T('打开选择框失败','err');}
  if(!files||!files.length)return;
  window._fileDraft=files;
  openModal('关联文件',
    `<div class="field"><label>选中的文件</label><div class="hint" style="word-break:break-all;max-height:150px;overflow:auto">${files.map(f=>E(basename(f))).join('<br>')}</div></div>
     <div class="field"><label>放法</label>
       <label style="display:block;font-weight:400;padding:3px 0"><input type="radio" name="lkFileMode" value="clean" checked style="width:auto"> 放进数据池，等你清洗</label>
       <label style="display:block;font-weight:400;padding:3px 0"><input type="radio" name="lkFileMode" value="watch" style="width:auto"> 放进数据池，并监听源文件变化（改了自动同步）</label>
     </div>
     <div class="hint">单个文件不会建文件夹，直接进数据池根目录，方便你手动清洗。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn primary" onclick="App.linkSaveFile()">导入并关联</button>`);
};

App.linkSaveFile=async function(){
  const files=window._fileDraft||[];
  const mode=(document.querySelector('input[name=lkFileMode]:checked')||{}).value||'clean';
  if(!files.length)return;
  closeModal();T('正在导入…');
  let n=0,rows=0;
  for(const p of files){
    const link={id:R('lk'),kind:'file',path:p,name:basename(p),planId:'',auto:mode==='watch',seen:{},folderId:'',lastScan:0};
    DB.links.push(link);
    const meta={path:p,name:basename(p),mtime:Date.now()};
    try{const tabs=await importOneFile(link,meta);n+=tabs.length;rows+=tabs.reduce((a,t)=>a+t.records.length,0);}catch(e){}
    if(mode==='watch'){try{await DP.watchFile(link.id,p);}catch(e){link.lastError='监听失败：'+(e&&e.message||e);}}
  }
  save();renderAll();
  openModal('关联完成',
    `<div class="desc">已导入 ${n} 张表、共 ${rows} 行，放在数据池${mode==='watch'?'，并开始监听源文件变化':'，等你清洗'}。</div>`,
    `<button class="btn primary" onclick="App.closeModal()">好</button>`);
};

App.linkRescan=async function(id){
  const l=DB.links.find(x=>x.id===id);if(!l)return T('关联不存在','err');
  if(l.kind==='folder'){
    let r=null;try{r=await DP.watchFolder(l.id,l.path);}catch(e){}
    if(!r||r.error){l.lastError=(r&&r.error)||'扫描失败';save();return T(l.lastError,'err');}
    let tabs=[];
    for(const f of (r.files||[])){const got=await importOneFile(l,f);tabs=tabs.concat(got);}
    if(l.planId&&tabs.length)autoClean(l,tabs);
    save();renderAll();
    T('已重新扫描：导入/更新 '+tabs.length+' 张表');
  }else{
    const tabs=await importOneFile(l,{path:l.path,name:basename(l.path),mtime:Date.now()});
    save();renderAll();T(tabs.length?'已重新读取文件':'文件没有可读数据',tabs.length?'ok':'err');
  }
  App.linkPanel();
};

App.linkToggle=function(id){
  const l=DB.links.find(x=>x.id===id);if(!l)return;
  l.auto=!l.auto;save();App.linkPanel();T(l.auto?'已开启自动同步':'已暂停（不再自动同步）');
};

App.linkSetPlan=function(id){
  const l=DB.links.find(x=>x.id===id);if(!l)return;
  const opts=(DB.cleanPlans||[]).map(p=>`<option value="${p.id}" ${l.planId===p.id?'selected':''}>${E(p.name)}（${p.steps.length} 步）</option>`).join('');
  openModal('绑定清洗方案 · '+E(l.name),
    `<div class="field"><label>用哪个方案</label>
      <select id="lkPlan2"><option value="">不自动清洗</option>${opts}</select></div>
     <div class="hint">绑定后，新文件同步进数据池的同时会按这个方案跑一遍，结果追加到「清洗结果」里的「${E(l.name)}_自动清洗」表。也可以先不绑，在「数据清洗」页手动跑一次该文件夹的方案，系统会自动接管。</div>`,
    `<button class="btn" onclick="App.linkPanel()">返回</button><button class="btn primary" onclick="App.linkSavePlan('${id}')">保存</button>`);
};

App.linkSavePlan=function(id){
  const l=DB.links.find(x=>x.id===id);if(!l)return;
  l.planId=(document.getElementById('lkPlan2')||{}).value||'';
  save();closeModal();T(l.planId?'已绑定，新文件会自动清洗':'已取消自动清洗');App.linkPanel();
};

App.linkRemove=function(id){
  const l=DB.links.find(x=>x.id===id);if(!l)return;
  openModal('取消关联',
    `<div class="desc">取消「${E(l.name)}」的同步？已同步到数据池的表和数据都保留，只是不再自动更新。</div>`,
    `<button class="btn" onclick="App.linkPanel()">再想想</button><button class="btn danger" onclick="App.linkRemoveDo('${id}')">取消关联</button>`);
};
App.linkRemoveDo=function(id){
  try{DP&&DP.unwatch(id);}catch(e){}
  DB.links=DB.links.filter(x=>x.id!==id);
  save();closeModal();renderAll();T('已取消关联（数据保留）');App.linkPanel();
};

/* 首轮清洗后自动接管：在数据清洗页跑过某文件夹的方案 -> 该文件夹关联自动绑定该方案 */
const _cpRunDo = App.cpRunDo;
App.cpRunDo = function(id){
  const ret = _cpRunDo && _cpRunDo.apply(this, arguments);
  setTimeout(()=>{
    try{
      const plan=(DB.cleanPlans||[]).find(p=>p.id===id);
      if(!plan||!plan.folderId)return;
      const hits=DB.links.filter(l=>l.kind==='folder'&&l.folderId===plan.folderId);
      if(!hits.length)return;
      hits.forEach(l=>{l.planId=plan.id;l.auto=true;});
      save();
      T('已接管：文件夹「'+hits.map(h=>h.name).join('、')+'」的新文件会自动按「'+plan.name+'」清洗','ok');
    }catch(e){}
  },60);
  return ret;
};

/* ---------------- 数据池：批量删除 + 关联入口 ---------------- */
function selIds(){return DB.ui.poolSel||[];}
function updateSelN(){
  const el=document.getElementById('poolSelN');
  if(el)el.textContent='已选 '+selIds().length+' 张';
}
App.poolSelToggle=function(tid,on){
  const s=DB.ui.poolSel=DB.ui.poolSel||[];
  const i=s.indexOf(tid);
  if(on&&i<0)s.push(tid);
  if(!on&&i>=0)s.splice(i,1);
  updateSelN();
};
App.poolSelAll=function(on){
  const ids=[];
  document.querySelectorAll('#wsBody .stat-card').forEach(c=>{
    const m=(c.getAttribute('onclick')||'').match(/viewTable\('([^']+)'\)/);
    if(m)ids.push(m[1]);
  });
  const s=DB.ui.poolSel=DB.ui.poolSel||[];
  if(on){ids.forEach(id=>{if(s.indexOf(id)<0)s.push(id);});}else{ids.forEach(id=>{const i=s.indexOf(id);if(i>=0)s.splice(i,1);});}
  document.querySelectorAll('#wsBody .pool-ck input').forEach(ck=>{ck.checked=on;});
  updateSelN();
};
App.poolBatchDel=function(){
  const ids=selIds().slice();
  if(!ids.length)return T('先在表卡片上勾选要删的表','err');
  const names=ids.map(id=>{const t=DB.pool.find(x=>x.id===id);return t?t.name:id;});
  openModal('批量删除',
    `<div class="desc">将从数据池删除 <b>${ids.length}</b> 张表，不可恢复（清洗结果里已归档的不受影响）：</div>
     <div style="max-height:180px;overflow:auto;margin-top:8px;font-size:12.5px;line-height:1.9">${names.map(n=>'· '+E(n)).join('<br>')}</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn danger" onclick="App.poolBatchDelDo()">删除这 ${ids.length} 张</button>`);
};
App.poolBatchDelDo=function(){
  const ids=selIds().slice();
  if(!ids.length)return;
  try{snapshot();}catch(e){}
  DB.pool=DB.pool.filter(t=>ids.indexOf(t.id)<0);
  (DB.charts||[]).forEach(c=>{
    if(ids.indexOf(c.tableId)>=0){c.tableId='';c._broken='数据源表已删除';c.xField='';c.groupBy='';c.measures=[];c.filters=[];}
  });
  if(ids.indexOf(DB.ui.tableId)>=0)DB.ui.tableId='';
  DB.ui.poolSel=[];
  save();closeModal();renderAll();T('已删除 '+ids.length+' 张表','ok');
};

function decoratePool(){
  if(DB.ui.view!=='pool')return;
  const body=document.getElementById('wsBody');if(!body)return;
  const head=document.querySelector('#wsHead .ws-actions');
  if(head&&DP&&!head.querySelector('#linkBtn')){
    const b=document.createElement('button');
    b.className='btn sm';b.id='linkBtn';b.textContent='🔗 数据关联';
    b.title='把本机文件夹/文件关进来，新数据自动同步进数据池';
    b.onclick=()=>App.linkPanel();
    head.appendChild(b);
  }
  const grid=body.querySelector('.grid-cards');
  if(!grid)return;
  if(!body.querySelector('#poolBatchBar')){
    const bar=document.createElement('div');
    bar.id='poolBatchBar';
    bar.style.cssText='display:flex;gap:10px;align-items:center;margin:0 0 12px;font-size:12px;color:var(--txt2)';
    bar.innerHTML='<label style="display:flex;align-items:center;gap:5px;font-weight:400;margin:0"><input type="checkbox" id="poolAll" style="width:auto;margin:0"> 全选</label>'+
      '<span id="poolSelN" style="color:var(--txt3)">已选 0 张</span>'+
      '<button class="btn sm danger" onclick="App.poolBatchDel()">🗑 删除选中</button>'+
      (DB.links&&DB.links.length?`<span style="color:var(--txt3)">· 已关联 ${DB.links.length} 个来源</span>`:'');
    grid.parentNode.insertBefore(bar,grid);
    bar.querySelector('#poolAll').addEventListener('change',e=>App.poolSelAll(e.target.checked));
  }
  grid.querySelectorAll('.stat-card').forEach(card=>{
    if(card.querySelector('.pool-ck'))return;
    const m=(card.getAttribute('onclick')||'').match(/viewTable\('([^']+)'\)/);
    if(!m)return;
    const tid=m[1];
    if(getComputedStyle(card).position==='static')card.style.position='relative';
    const wrap=document.createElement('label');
    wrap.className='pool-ck';
    wrap.style.cssText='position:absolute;top:8px;right:8px;z-index:6;display:flex;align-items:center;justify-content:center;cursor:pointer;padding:2px';
    const ck=document.createElement('input');
    ck.type='checkbox';ck.style.cssText='width:14px;height:14px;margin:0;cursor:pointer';
    ck.checked=selIds().indexOf(tid)>=0;
    ck.addEventListener('click',e=>{e.stopPropagation();});
    ck.addEventListener('change',e=>{e.stopPropagation();App.poolSelToggle(tid,ck.checked);});
    wrap.appendChild(ck);
    card.appendChild(wrap);
  });
  updateSelN();
}

const _renderPool = window.renderPool;
window.renderPool = function(){
  const r = _renderPool && _renderPool.apply(this, arguments);
  try{decoratePool();}catch(e){console.warn('[pool]',e);}
  return r;
};


/* ---------------- 数据源页：改为「实时同步」视图（接管旧的浏览器页） ---------------- */
function pendingFiles(){
  const out=[];
  DB.links.forEach(l=>{
    const seen=l.seen||{};
    Object.keys(seen).forEach(p=>{
      const t=DB.pool.find(x=>x._srcPath===p);
      out.push({link:l,path:p,mtime:seen[p],table:t||null});
    });
  });
  return out.sort((a,b)=>(b.mtime||0)-(a.mtime||0));
}
function fmtTime(ms){try{return new Date(ms).toLocaleString('zh-CN',{hour12:false});}catch(e){return '—';}}

function renderSourceLive(){
  const head=document.getElementById('wsHead');
  if(head)head.innerHTML=`<div class="ws-title"><span class="emoji">📁</span>数据源 · 文件夹同步
      <span style="font-size:12px;color:var(--txt3);font-weight:400;margin-left:8px">关联后新文件自动进数据池</span></div>
    <div class="ws-actions">
      <button class="btn primary sm" onclick="App.linkPickFolder()">📁 关联文件夹</button>
      <button class="btn sm" onclick="App.linkPickFile()">📄 关联文件</button>
      <button class="btn sm" onclick="App.syncReset()">清空历史索引</button>
    </div>`;
  const body=document.getElementById('wsBody');if(!body)return;
  if(!DP){
    body.innerHTML=`<div class="card"><div class="empty"><div class="icon">📁</div><h3>网页版无法读取本机文件夹</h3>
      <p>这条能力只在桌面版（物流数据工作台）里可用。</p></div></div>`;
    return;
  }
  const pf=pendingFiles();
  const pending=pf.filter(x=>!x.table);
  let html=`<div class="card" style="margin-bottom:14px">
    <div class="desc">流程：<b>关联文件夹</b> → 现有文件全部进「数据池」的同名文件夹 → 之后丢新文件/改文件<b>自动同步</b> → 给文件夹绑定清洗方案后，新文件自动清洗进「清洗结果」。</div>
    <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:10px;font-size:12px;color:var(--txt2)">
      <span>已关联来源：<b>${DB.links.length}</b> 个</span>
      <span>磁盘上的数据文件：<b>${pf.length}</b> 个</span>
      <span>已进数据池：<b>${pf.length-pending.length}</b> 个</span>
      <span style="color:${pending.length?'#ffb84d':'var(--ok)'}">待入池：<b>${pending.length}</b> 个</span>
    </div>
    <div class="hint" style="margin-top:8px">只认 Excel / CSV / TXT / TSV / JSON；临时文件（~$ 开头）自动忽略。</div>
  </div>`;

  if(!DB.links.length){
    html+=`<div class="card"><div class="empty"><div class="icon">📁</div><h3>还没有关联任何文件夹</h3>
      <p>点上面的「关联文件夹」，选一个你放运单/报表的目录，现有文件会一次性进池，之后自动跟着变。</p>
      <div style="display:flex;gap:8px;justify-content:center;margin-top:14px">
        <button class="btn primary" onclick="App.linkPickFolder()">关联文件夹</button>
        <button class="btn" onclick="App.linkPickFile()">关联单个文件</button></div></div></div>`;
    body.innerHTML=html;return;
  }

  html+=`<div class="card" style="margin-bottom:14px"><h3 style="margin:0 0 10px">已关联来源</h3>`;
  html+=DB.links.map(l=>{
    const files=Object.keys(l.seen||{}).length;
    const t=l.lastScan?fmtTime(l.lastScan):'—';
    return `<div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;padding:9px 0;border-bottom:1px solid var(--line)">
      <b style="font-size:13px">${E(l.name)}</b>
      <span class="tag-chip">${l.kind==='folder'?'文件夹':'单文件'}</span>
      <span class="tag-chip">${l.auto?'自动同步':'已暂停'}</span>
      <span class="tag-chip">${files} 个文件</span>
      <span class="tag-chip">方案：${l.planId?E(planName(l.planId)):'未绑定'}</span>
      <span style="font-size:11.5px;color:var(--txt3)">最近同步 ${t}</span>
      <span style="flex:1"></span>
      <button class="btn sm" onclick="App.linkRescan('${l.id}')">🔄 重扫</button>
      <button class="btn sm" onclick="App.linkSetPlan('${l.id}')">🧼 方案</button>
      <button class="btn sm" onclick="App.linkToggle('${l.id}')">${l.auto?'⏸ 暂停':'▶ 开启'}</button>
      <button class="btn sm danger" onclick="App.linkRemove('${l.id}')">取消关联</button>
    </div>`;
  }).join('');
  html+=`<div style="font-size:11.5px;color:var(--txt3);word-break:break-all;margin-top:8px">${DB.links.map(l=>E(l.path)).join('<br>')}</div></div>`;

  html+=`<div class="card" style="margin-bottom:14px"><h3 style="margin:0 0 10px">磁盘上的文件 <span style="font-size:11px;color:var(--txt3);font-weight:400">按修改时间排序</span></h3>`;
  if(!pf.length)html+=`<div class="hint">还没有扫描到文件。</div>`;
  else{
    html+=`<div class="tbl-wrap" style="max-height:420px;overflow:auto"><table class="tbl"><thead><tr>
      <th style="width:26%">文件</th><th style="width:14%">状态</th><th style="width:18%">数据池表</th><th style="width:16%">修改时间</th><th>操作</th></tr></thead><tbody>`;
    html+=pf.slice(0,200).map(f=>{
      const nm=basename(f.path);
      const rel=(f.link.path&&f.path.indexOf(f.link.path)===0)?f.path.slice(f.link.path.length).replace(/^[\\/]/,''):nm;
      return `<tr>
        <td style="font-size:12px">${E(rel)}</td>
        <td>${f.table?'<span style="color:var(--ok)">已入池</span>':'<span style="color:#ffb84d">待入池</span>'}</td>
        <td style="font-size:12px">${f.table?E(f.table.name)+'（'+f.table.records.length+' 行）':'—'}</td>
        <td style="font-size:11.5px;color:var(--txt3)">${fmtTime(f.mtime)}</td>
        <td>${f.table
          ?`<span class="mini-ic" onclick="App.viewTable('${f.table.id}')">查看</span>`
          :`<span class="mini-ic" onclick="App.syncImportOne('${f.link.id}','${E(f.path).replace(/'/g,"\\'")}')">立即入池</span>`}</td>
      </tr>`;
    }).join('');
    html+='</tbody></table></div>';
    if(pf.length>200)html+=`<div class="hint">只显示前 200 个文件，其余在同步时自动处理。</div>`;
  }
  html+='</div>';

  const logs=DB.links.flatMap(l=>(l.log||[]).map(x=>Object.assign({link:l.name},x))).sort((a,b)=>b.at-a.at).slice(0,12);
  html+=`<div class="card"><h3 style="margin:0 0 8px">同步日志</h3>`+
    (logs.length?logs.map(x=>`<div class="log-item"><span class="tm">${fmtTime(x.at)}</span>${E(x.link)} · ${E(x.file)} · ${x.evt==='change'?'改动':'新增'} ${x.rows} 行${x.clean?' · 已自动清洗':''}</div>`).join(''):'<div class="hint">还没有同步记录。</div>')+
    `</div>`;
  body.innerHTML=html;
}

App.syncImportOne=async function(linkId,filePath){
  const l=DB.links.find(x=>x.id===linkId);if(!l)return;
  const tabs=await importOneFile(l,{path:filePath,name:basename(filePath),mtime:Date.now()});
  if(l.planId&&tabs.length)autoClean(l,tabs);
  save();renderAll();T(tabs.length?'已入池':'这个文件没读出数据',tabs.length?'ok':'err');
};

App.syncReset=function(){
  openModal('清空历史索引',
    `<div class="desc">旧的「文件夹浏览器」索引（就是侧栏那个 154 的数字）会清掉，页面改成按磁盘实际文件重新统计。<br>
     已经关联的文件夹不会断开，数据池里的表也不会删。</div>`,
    `<button class="btn" onclick="App.closeModal()">取消</button><button class="btn danger" onclick="App.syncResetDo()">清空索引</button>`);
};
App.syncResetDo=function(){
  try{localStorage.removeItem('dw_folder_sync_v1');}catch(e){}
  closeModal();renderAll();T('历史索引已清空，计数按实际文件重算','ok');
};

/* 侧栏「数据源」徽标：改成按真实待入池数量显示 */
function fixSourceBadge(){
  try{
    const nav=[...document.querySelectorAll('.sidebar .nav-item, .side .nav-item, .nav-item')].find(n=>/数据源/.test((n.textContent||'').replace(/\s+/g,'')));
    if(!nav)return;
    if(nav.textContent.replace(/\s+/g,'').replace(/\d+$/,'')!=='数据源')return;
    if(!nav)return;
    let b=nav.querySelector('.badge');
    const n=DP?pendingFiles().filter(x=>!x.table).length:0;
    if(n>0){ if(!b){b=document.createElement('span');b.className='badge';nav.appendChild(b);} b.textContent=n; }
    else if(b){ b.remove(); }
  }catch(e){}
}

const _ws23=window.renderWS;
window.renderWS=function(){
  if(DB.ui.view==='sync'&&DP){ try{ renderSourceLive(); fixSourceBadge(); return; }catch(e){ console.error('[sync]',e); } }
  const r=_ws23&&_ws23.apply(this,arguments);
  try{fixSourceBadge();}catch(e){}
  return r;
};

/* 页面加载后把已关联但没进池的表补进来（比如清过缓存） */
console.log('Stage23 数据关联 ready');
}catch(e){ console.error('Stage23 失败:', e); } })();

