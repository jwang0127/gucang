'use strict';
(() => {
  const embedded = /*__DATA__*/null;
  const el = id => document.getElementById(id);
  const fmt = value => value.toLocaleString('zh-CN');
  const escape = value => String(value ?? '').replace(/[&<>"']/g, c =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const metrics = [
    {label:'期末在仓',title:'期末在仓',color:'#243f62',dim:'物理仓',rank:'期末库存仓库分布'},
    {label:'入库上架',title:'入库',op:'入库上架',color:'#7662b1',dim:'物理仓',rank:'入库仓库分布'},
    {label:'订单发货',title:'订单发货',op:'出库单签出',color:'#366ed6',dim:'平台',rank:'发货平台分布'},
    {label:'退货上架',title:'退货',op:'售后上架',color:'#a86229',dim:'分类',rank:'退货类型分布'}
  ];
  let data, active = location.hash === '#inbound' ? 1 : 2, detailsReady = false;
  const insights = createStockInsights();
  let chartRows = [], selectedSku = null, chartAvailable = true;
  const scope = rows => rows.filter(r => !el('warehouse').value || r.物理仓 === el('warehouse').value);
  const total = (rows, key) => rows.reduce((n,r) => n + (Number(r[key]) || 0), 0);
  const distinctOrders = rows => new Set(rows.map(r => r.单号).filter(Boolean)).size;
  const groupLabel = value => String(value ?? '').trim() || '未标注';
  function quantities(rows, field) {
    const groups = new Map();
    for (const row of rows) {
      const key = groupLabel(row[field]);
      groups.set(key, (groups.get(key) || 0) + Number(row.数量));
    }
    return [...groups].sort((a,b) => b[1]-a[1] || a[0].localeCompare(b[0],'zh-CN',{numeric:true}));
  }
  function barContent(label, count, max) {
    return '<span>'+escape(label)+'</span><div class="track" aria-hidden="true"><i style="width:'+
      Math.min(100,Math.abs(count)*100/max)+'%"></i></div><b>'+fmt(count)+' 件</b>';
  }
  function drawRank() {
    const kind = metrics[active];
    const rows = selectedSku === null ? chartRows : chartRows.filter(r => groupLabel(r.SKU) === selectedSku);
    el('rankTitle').textContent = kind.rank;
    el('rankSub').textContent = (selectedSku ?? '全部 SKU')+' · 按'+kind.dim+'汇总';
    el('resetSku').hidden = selectedSku === null;
    const groups = quantities(rows,kind.dim);
    const max = groups.reduce((n,[,v]) => Math.max(n,Math.abs(v)),1);
    el('rank').innerHTML = groups.map(([key,n]) => '<div class="rankrow">'+barContent(key,n,max)+'</div>').join('') ||
      (chartAvailable ? '所选范围无记录。' : '期末实存待核，暂无完整分布。');
  }
  function selectSku(sku) {
    selectedSku = sku;
    for (const button of el('skuPlot').querySelectorAll('button')) {
      button.setAttribute('aria-pressed',String(button.dataset.sku === sku));
    }
    drawRank();
    insights.selectSku(sku);
  }
  function drawSkus() {
    const kind = metrics[active];
    el('skuTitle').textContent = kind.title+' SKU 分布';
    const all = quantities(chartRows,'SKU');
    const query = el('skuSearch').value.trim().toUpperCase();
    const shown = all.filter(([key]) => key.toUpperCase().includes(query));
    if (selectedSku !== null && !shown.some(([key]) => key === selectedSku)) {
      selectedSku = null;
      insights.selectSku(null);
    }
    el('skuSummary').textContent = chartAvailable ?
      (query ? '匹配 '+shown.length+' / '+all.length+' 个 SKU' : all.length+' 个 SKU')+
      ' · '+fmt(shown.reduce((sum,[,n]) => sum+n,0))+' 件'+(shown.length ? ' · 点选 SKU 查看'+kind.dim+'分布' : '') : '缺少完整期末实存';
    const max = all.reduce((n,[,v]) => Math.max(n,Math.abs(v)),1);
    el('skuPlot').innerHTML = shown.map(([key,n]) => '<button type="button" class="rankrow sku-row" data-sku="'+
      escape(key)+'" aria-pressed="'+(key===selectedSku)+'">'+barContent(key,n,max)+'</button>').join('') ||
      (!chartAvailable ? '期末数量待补齐后可查看 SKU 分布。' : query ? '没有匹配的 SKU。' : '所选仓无此类记录。');
    drawRank();
  }

  function drawChecks(rows,balances) {
    const matched = rows.filter(r=>r.状态==='数量一致').length, pending = rows.length-matched;
    const share = rows.length ? 100*matched/rows.length : 0;
    el('checks').innerHTML = rows.length ? '<div class="check-wrap"><div class="ring" style="--share:'+share+
      '%"><div><b>'+Number(share.toFixed(1))+'%</b><small>数量一致</small></div></div><div class="legend"><p><i class="dot"></i>数量一致　<b>'+fmt(matched)+
      ' 组</b></p><p><i class="dot warn"></i>需要核对　<b>'+fmt(pending)+' 组</b></p></div></div>' : '所选仓没有可比对的单据。';
    const notes = [];
    if(data.快照提示?.期末)notes.push(['这份历史结果缺少期末数量','请重新导入当期物理仓库存和流水，按期末实存倒推期初。']);
    const diff=balances.filter(r=>r.状态==='余额差').length;
    if(diff)notes.push(['库存余额差异',fmt(diff)+' 个仓库与 SKU 组合的期初、期末和流水未对平。']);
    if(pending){
      const counts=new Map();
      for(const r of rows.filter(r=>r.状态!=='数量一致'))counts.set(r.状态,(counts.get(r.状态)||0)+1);
      notes.push(['单据差异 · '+fmt(pending)+' 组',[...counts].map(([key,n])=>key+' '+n+' 组').join('，')+'。']);
    }
    const warnings=data.提示.filter(r=>r.说明!==data.快照提示?.期末);
    for(const row of warnings.slice(0,2))notes.push([row.类别+' · 全月',row.说明]);
    el('issues').innerHTML=notes.map(([title,text])=>'<div class="notice"><strong>'+escape(title)+'</strong><small>'+escape(text)+'</small></div>').join('')+
      (warnings.length>2?'<small>另有 '+(warnings.length-2)+' 条导入提示，可在核对明细中查看。</small>':'') || '当前范围没有核对提示。';
  }

  function draw() {
    const biz=scope(data.业务), balances=scope(data.余额);
    const snapshot=balances.filter(r=>r.期末良品!=null && r.期末不良!=null);
    const complete=!data.快照提示?.期末 && snapshot.length>0 && snapshot.length===balances.length;
    const supplement=scope(data.发货流水补列||[]);
    const groups=metrics.map(kind=>kind.op ? biz.filter(r=>r.操作===kind.op) : []);
    groups[0]=complete ? snapshot.map(r=>({...r,数量:Number(r.期末良品)+Number(r.期末不良)})) : [];
    groups[2]=groups[2].filter(r=>Number(r.数量)).concat(supplement);
    const net=total(scope(data.流水),'变动量');
    const movement=(balances.some(r=>r.期初来源==='期末实存减当月流水净变动')?'倒推期初 '+fmt(total(balances,'期初良品')+total(balances,'期初不良'))+' 件 · ':'')+'流水净变动 '+(net>0?'+':'')+fmt(net)+' 件';
    for (const [i,button] of [...el('metrics').children].entries()) {
      const known=i!==0 || complete;
      const value=known ? fmt(total(groups[i],'数量'))+'<em>件</em>' : snapshot.length?'待核':'待补';
      const note=i===0 ? movement : fmt(distinctOrders(groups[i]))+' 单'+(i===2 && supplement.length?' · 含流水补列':'');
      button.innerHTML='<span>'+metrics[i].label+'</span><strong>'+value+'</strong><small>'+note+'</small>';
      button.setAttribute('aria-pressed',String(i===active));
    }
    chartAvailable=active!==0 || complete;
    chartRows=active===0 ? groups[0] : groups[active].filter(r=>Number(r.数量));
    el('dashboard').style.setProperty('--series',metrics[active].color);
    drawSkus();
    const checks=scope(data.单据);
    drawChecks(checks,balances);
    insights.update({groups,balances,checks,moves:scope(data.流水),pending:!!data.快照提示?.期末, warehouse:el('warehouse').value});
  }
  function openDetails() {
    if(!data || !el('drill').open)return;
    if(!detailsReady){renderReport(data);detailsReady=true;}
    el('wh').value=el('warehouse').value;
    el('wh').dispatchEvent(new Event('change'));
  }
  function start(payload) {
    if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(payload?.month) ||
      !['业务','余额','单据','流水'].every(k=>Array.isArray(payload[k]) && payload[k].every(r=>r && typeof r==='object')))throw Error('请选择库存核对生成的 data.json。');
    data={提示:[],退货历史:[],订单导入明细:[],文件:{},...payload};
    const warehouses=[...new Set([...data.业务,...data.余额,...data.单据,...data.流水,...data.退货历史].map(r=>r.物理仓).filter(Boolean))].sort();
    el('warehouse').replaceChildren(new Option('全部物理仓',''),...warehouses.map(w=>new Option(w,w)));
    el('monthLabel').textContent=data.month.replace('-',' 年 ')+' 月';
    el('empty').hidden=true;el('dashboard').hidden=false;el('warehouseLabel').hidden=false;
    detailsReady=false;draw();
    if(location.hash==='#inbound'){el('drill').open=true;openDetails();el('drill').scrollIntoView();}
  }
  function resetSelection() {
    selectedSku=null;
    el('skuSearch').value='';
    el('skuPlot').scrollTop=0;
  }
  metrics.forEach((kind,i)=>{
    const button=document.createElement('button');
    button.type='button';
    button.className='metric';
    button.style.setProperty('--accent',kind.color);
    button.setAttribute('aria-controls','skuPlot rank');
    button.onclick=()=>{if(active!==i){active=i;resetSelection();draw();}};
    el('metrics').append(button);
  });
  el('skuPlot').onclick=e=>{
    const button=e.target.closest('[data-sku]');
    if(button)selectSku(button.dataset.sku===selectedSku ? null : button.dataset.sku);
  };
  el('skuSearch').oninput=()=>{el('skuPlot').scrollTop=0;drawSkus();};
  el('resetSku').onclick=()=>{el('skuPlot').querySelector('[aria-pressed=true]')?.focus();selectSku(null);};
  el('warehouse').onchange=()=>{resetSelection();draw();openDetails();};
  el('drill').ontoggle=openDetails;
  el('import').onchange=async e=>{
    const f=e.target.files[0];if(!f)return;
    try{start(JSON.parse(await f.text()));}catch{el('emptyText').textContent='文件格式无法识别，请选择库存核对生成的 data.json。';}
    e.target.value='';
  };
  function restore() {
    try {
      const key=Object.keys(localStorage).filter(k=>/^last-stock-\d{4}-\d{2}$/.test(k)).sort().pop();
      if(!key)return;
      const path=localStorage.getItem(key),request=indexedDB.open('gucang-monthly-history',1);
      request.onupgradeneeded=()=>{if(!request.result.objectStoreNames.contains('files'))request.result.createObjectStore('files');};
      request.onsuccess=()=>{
        const db=request.result,read=db.transaction('files').objectStore('files').get(path);
        read.onsuccess=()=>{try{if(!data && read.result)start(JSON.parse(read.result));}catch{}};
        read.transaction.oncomplete=()=>db.close();
      };
    }catch{}
  }
  if(embedded)start(embedded);
  else {
    if(window.opener){
      const origin=location.origin;
      window.addEventListener('message',function receive(e){
        if(e.source!==window.opener || e.origin!==origin || e.data?.type!=='stock-data')return;
        window.removeEventListener('message',receive);
        try{start(e.data.payload);}catch{el('emptyText').textContent='无法读取这份库存核对结果，请重新生成或打开 data.json。';}
      });
      window.opener.postMessage({type:'stock-ready'},origin==='null'?'*':origin);
    }else restore();
  }
})();
