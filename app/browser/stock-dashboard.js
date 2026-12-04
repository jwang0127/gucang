'use strict';
(() => {
  const embedded = /*__DATA__*/null;
  const el = id => document.getElementById(id);
  const fmt = value => value.toLocaleString('zh-CN');
  const escape = value => String(value ?? '').replace(/[&<>"']/g, c =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const kinds = [
    {label:'发货',op:'出库单签出',color:'#366ed6',dim:'平台'},
    {label:'入库',op:'入库上架',color:'#7970c4',dim:'物理仓'},
    {label:'退货',op:'售后上架',color:'#ba7234',dim:'分类'}
  ];
  let data, series = location.hash === '#inbound' ? 1 : 0, detailsReady = false;
  const scope = rows => rows.filter(r => !el('warehouse').value || r.物理仓 === el('warehouse').value);
  const total = (rows, key) => rows.reduce((n,r) => n + (Number(r[key]) || 0), 0);
  const distinctOrders = rows => new Set(rows.map(r => r.单号).filter(Boolean)).size;
  const metric = (label,value,unit,note) => '<div class="metric"><span>'+label+'</span><strong>'+value+
    (unit ? '<em>'+unit+'</em>' : '')+'</strong><small>'+note+'</small></div>';

  function drawDays(rows, kind) {
    const [year,month] = data.month.split('-').map(Number);
    const days = Array(new Date(year,month,0).getDate()).fill(0);
    for (const r of rows) {
      const date = String(r.日期 || '');
      if (date.startsWith(data.month+'-')) {
        const day = Number(date.slice(8,10));
        if (day >= 1 && day <= days.length) days[day-1] += Number(r.数量) || 0;
      }
    }
    const peak = Math.max(0,...days);
    const step = Math.pow(10, Math.floor(Math.log10(Math.max(peak,1))));
    const top = Math.max(2, Math.ceil(peak/(step/2))*(step/2));
    const label = i => month+'月'+(i+1)+'日 · '+kind.label+' '+fmt(days[i])+' 件';
    const bars = days.map((n,i) => '<button type="button" aria-label="'+label(i)+'" title="'+label(i)+'"><i style="height:'+
      Math.max(0,n)*100/top+'%"></i></button>').join('');
    el('dailyPlot').innerHTML = '<div class="graph"><div class="axis"><span>'+fmt(top)+'</span><span>'+fmt(top/2)+
      '</span><span>0</span></div><div class="bars">'+bars+'</div></div><div class="xaxis"><span>1 日</span><span>'+Math.ceil(days.length/2)+' 日</span><span>'+days.length+' 日</span></div>';
    const buttons = [...el('dailyPlot').querySelectorAll('button')];
    function select(i) {
      buttons.forEach((b,j) => {b.tabIndex=j===i?0:-1;b.setAttribute('aria-pressed',String(i===j));});
      el('dayRead').textContent = label(i)+(days[i]===peak && peak>0?' · 本月峰值':'');
    }
    buttons.forEach((b,i) => {
      b.onfocus=b.onpointerenter=b.onclick=()=>select(i);
      b.onkeydown=e=>{
        if(!['ArrowLeft','ArrowRight','Home','End'].includes(e.key))return;
        e.preventDefault();
        const next=e.key==='Home'?0:e.key==='End'?days.length-1:i+(e.key==='ArrowRight'?1:-1);
        buttons[Math.max(0,Math.min(days.length-1,next))].focus();
      };
    });
    select(Math.max(0,days.indexOf(peak)));
  }

  function drawRank(rows,kind) {
    el('rankTitle').textContent = ['发货平台分布','入库仓库分布','退货类型分布'][series];
    el('rankSub').textContent = '按'+kind.dim+'汇总'+kind.label+'件数';
    const groups = new Map();
    for(const r of rows){
      const key=r[kind.dim] || '未标注';
      groups.set(key,(groups.get(key)||0)+(Number(r.数量)||0));
    }
    const all = [...groups].sort((a,b)=>b[1]-a[1]);
    const shown = all.slice(0,5);
    if(all.length>5)shown.push(['其余 '+(all.length-5)+' 项',all.slice(5).reduce((n,r)=>n+r[1],0)]);
    const max = Math.max(1,...shown.map(r=>r[1]));
    el('rank').innerHTML = shown.map(([k,n])=>'<div class="rankrow"><span>'+escape(k)+'</span><div class="track"><i style="width:'+Math.max(0,n)*100/max+'%"></i></div><b>'+fmt(n)+'</b></div>').join('') || '本月所选仓无此类业务。';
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
    const groups=kinds.map(k=>biz.filter(r=>r.操作===k.op));
    const supplement=scope(data.发货流水补列||[]);
    groups[0]=groups[0].filter(r=>r.数量!==0).concat(supplement);
    const snapshot=balances.filter(r=>r.期末良品!=null && r.期末不良!=null);
    const complete=!data.快照提示?.期末 && snapshot.length && snapshot.length===balances.length;
    const net=total(scope(data.流水),'变动量');
    const movement=(balances.some(r=>r.期初来源==='期末实存减当月流水净变动')?'倒推期初 '+fmt(total(balances,'期初良品')+total(balances,'期初不良'))+' 件 · ':'')+'流水净变动 '+(net>0?'+':'')+fmt(net)+' 件';
    el('metrics').innerHTML=metric('期末在仓',complete?fmt(total(snapshot,'期末良品')+total(snapshot,'期末不良')):snapshot.length?'待核':'待补',complete?'件':'',movement)+
      [1,0,2].map(i=>metric(['发货件数','入库上架','退货上架'][i],fmt(total(groups[i],'数量')),'件',fmt(distinctOrders(groups[i]))+(i===0?' 单'+(supplement.length?' · 含流水补列':''):' 张业务单'))).join('');
    const kind=kinds[series];
    el('dashboard').style.setProperty('--series',kind.color);
    [...el('series').children].forEach((b,i)=>b.setAttribute('aria-pressed',String(i===series)));
    drawDays(groups[series],kind);
    drawRank(groups[series],kind);
    drawChecks(scope(data.单据),balances);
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
  kinds.forEach((k,i)=>{const b=document.createElement('button');b.textContent=k.label;b.onclick=()=>{series=i;draw();};el('series').append(b);});
  el('warehouse').onchange=()=>{draw();openDetails();};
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
