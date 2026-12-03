'use strict';
const boardMonth=el('boardMonth'), formatMoney=new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
let records=new Map(), feeBoard, parts=[], editedRow, ledgerPage=0, loadToken=0;
const formatCents=n=>formatMoney.format(n/100);
function setBoardMonth(month){boardMonth.value=month;try{localStorage.setItem('cost-view-month',month);}catch{}}
try{boardMonth.value=localStorage.getItem('cost-view-month')||el('month').value;}catch{boardMonth.value=el('month').value;}
function stat(message){el('boardStatus').textContent=message;el('summaryStatus').textContent=el('analysis').hidden?message:'';}
function node(tag,content){const e=document.createElement(tag);if(content!==undefined)e.textContent=content;return e;}
function button(label,fn){const b=node('button',label);b.type='button';b.className='pivot-pick';b.onclick=fn;return b;}
function showTable(id,headers,rows){
  const table=node('table'),head=table.createTHead().insertRow(),body=table.createTBody();
  for(const h of headers)head.append(node('th',h));
  for(const row of rows){
    const tr=body.insertRow();if(row[0]==='合计'||row[0]==='账单小计'||row[1]==='大类小计')tr.className='sum';
    for(const val of row){
      const td=tr.insertCell();
      if(val instanceof Node)td.append(val);
      else if(typeof val==='number'){td.className='money';td.textContent=formatCents(val);}
      else td.textContent=val??'';
    }
  }
  const wrap=node('div');wrap.className='pivot-scroll';wrap.append(table);el(id).replaceChildren(wrap);
}
function choices(id,values){
  const select=el(id),old=select.value;select.replaceChildren(new Option('全部',''));
  for(const v of new Set(values))if(v)select.add(new Option(v,v));select.value=old;if(select.selectedIndex<0)select.selectedIndex=0;
}
let allocatedOnly=false;
function drill(group='',channel='',sku='',currency='',exact=false){
  allocatedOnly=exact;el('currencyFilter').value=currency;
  el('groupFilter').value=group;el('channelFilter').value=channel;el('skuFilter').value=sku;el('ledgerSearch').value='';
  ledgerPage=0;renderLedger();el('ledgerPanel').scrollIntoView({block:'start'});
}
function renderLedger(){
  if(!feeBoard)return;
  const group=el('groupFilter').value,channel=el('channelFilter').value,sku=el('skuFilter').value,search=el('ledgerSearch').value.trim().toUpperCase();
  const hits=[];
  feeBoard.rows.forEach((r,i)=>{
    if(el('currencyFilter').value&&el('currencyFilter').value!==r.currency)return;
    if(group&&r.group!==group||channel&&parts[i][0].channel!==channel||sku&&!parts[i].some(p=>p.sku===sku||!allocatedOnly&&p.products.some(([code])=>code===sku)))return;
    if(search&&![r.bill,r.doc,r.related,r.ref,r.file,String(r.line)].some(t=>t.toUpperCase().includes(search)))return;
    hits.push(i);
  });
  const size=20;ledgerPage=Math.max(0,Math.min(ledgerPage,Math.ceil(hits.length/size)-1));
  showTable('ledgerRows',['业务单号 / 原表行','收费项目','记账归属','原币','整行未税金额','关联 SKU 与件数','SKU 分摊金额与依据','操作'],
    hits.slice(ledgerPage*size,(ledgerPage+1)*size).map(i=>{const r=feeBoard.rows[i];
      return [r.doc+' · '+r.file+' / '+r.group+'!'+r.line,r.item,parts[i][0].channel,r.currency,r.cents,parts[i][0].productText||'待补商品依据',
        parts[i].map(p=>p.sku+' '+formatCents(p.amount)+' · '+p.basis).join('；'),button('补录',()=>openEdit(i))];}));
  el('ledgerPrev').disabled=ledgerPage===0;el('ledgerNext').disabled=(ledgerPage+1)*size>=hits.length;
  el('ledgerCount').textContent=hits.length+' 行 · 第 '+(ledgerPage+1)+' / '+Math.max(1,Math.ceil(hits.length/size))+' 页';
}
function displayPivot(id,headers,rows,action){
  const cur=feeBoard.currencies;
  const out=CostModel.allocations(rows).map(({keys,amounts})=>[...(action?[button(keys[0],()=>action(...keys)),...keys.slice(1)]:keys),...cur.map(c=>amounts.get(c)||0)]);
  const totals=cur.map(c=>rows.reduce((n,[,cc,v])=>n+(cc===c?v:0),0));
  showTable(id,[...headers,...cur],[...out,['合计',...headers.slice(1).map(()=>''),...totals]]);
}
function renderSummary(){
  const b=feeBoard;
  const groups=['Order Fees','Return Fees'];
  if(el('summaryScope').value==='all'){
    for(const r of b.rows)if(!groups.includes(r.group))groups.push(r.group);
  }
  const cols=groups.flatMap(group=>b.currencies.map(cur=>({group,cur,label:(b.names[group]||group)+' '+cur})));
  const summary=new Map(),totals=cols.map(()=>0);
  b.rows.forEach((r,i)=>{
    const j=cols.findIndex(c=>c.group===r.group&&c.cur===r.currency);
    if(j<0)return;
    for(const p of parts[i]){
      if(!summary.has(p.sku))summary.set(p.sku,cols.map(()=>0));
      summary.get(p.sku)[j]+=p.amount;totals[j]+=p.amount;
    }
  });
  const skus=[...summary.keys()].sort((a,b)=>Number(a===CostModel.pending)-Number(b===CostModel.pending)||a.localeCompare(b));
  const body=skus.map(sku=>[sku,...summary.get(sku).map((n,j)=>{
    if(!n)return n;
    const c=cols[j],pick=button(formatCents(n),()=>{
      if(location.hash!=='#analysis'){location.hash='analysis';showWarehouse();}
      drill(c.group,'',sku,c.cur,true);
    });
    pick.setAttribute('aria-label',sku+' '+c.label+' '+formatCents(n));return pick;
  })]);
  showTable('summaryPivot',['SKU',...cols.map(c=>c.label)],[...body,['合计',...totals]]);
}
el('summaryScope').onchange=()=>{if(feeBoard)renderSummary();};
el('summarySplit').onchange=async()=>{
  const month=boardMonth.value;
  await MonthBook.put('quantity',month,el('summarySplit').checked);
  await refreshBoard();
};
function renderCosts(){
  const b=feeBoard;
  choices('currencyFilter',b.currencies);choices('groupFilter',b.rows.map(r=>r.group));choices('channelFilter',parts.map(p=>p[0].channel));choices('skuFilter',parts.flat().flatMap(p=>[p.sku,...p.products.map(([s])=>s)]));
  displayPivot('groupPivot',['费用大类'],b.rows.map(r=>[[r.group],r.currency,r.cents]),group=>drill(group));
  displayPivot('channelPivot',['费用大类','原平台或商品','记账归属'],b.rows.map((r,i)=>[[r.group,r.label,parts[i][0].channel],r.currency,r.cents]),(g,l,c)=>drill(g,c));
  const children=b.services.filter(([group,item])=>group!==item);
  showTable('servicePivot',['费用大类','收费子项',...b.currencies],b.services.map(([g,i,...values])=>g==='Subtotal'?['账单小计','',...values]:[g,g===i&&children.some(([p])=>p===g)?'大类小计':i,...values]));
  displayPivot('skuPivot',['SKU','费用大类','记账归属','归属方式'],b.rows.flatMap((r,i)=>parts[i].map(p=>[[p.sku,r.group,p.channel,p.method],r.currency,p.amount])),(s,g,c)=>drill(g,c,s));
  const returns=b.rows.flatMap((r,i)=>r.group==='Return Fees'?parts[i].map(p=>[[p.sku,r.item,p.returnLevel],r.currency,p.amount]):[]);
  displayPivot('returnPivot',['SKU','退货收费项目','商品依据'],returns,sku=>drill('Return Fees','',sku));
  renderLedger();
}
function renderOrders(month,lookup){
  const result=[];
  for(const platform of ['amazon','tiktok']){
    const run=records.get(platform+'/'+month);if(!run)continue;
    for(const ref of run.orders||[]){
      const docs=lookup.refs.get(ref)||new Set();const rows=[...docs].flatMap(id=>lookup.docs.get(id)||[]).filter(r=>r['操作']==='出库单签出');
      if(!rows.length)result.push([platform,ref,[...docs].join(' / '),'待补出库商品明细','','']);
      else for(const r of rows)result.push([platform,ref,r['单号'],r.SKU,String(r['数量']),r['商品行']]);
    }
  }
  if(result.length)showTable('sharedOrders',['平台','结算订单号','谷仓单号','实发 SKU','件数','库存原表行'],result);
  else el('sharedOrders').textContent='本月还没有平台结算订单。生成 Amazon 或 TikTok 月结后会在这里关联库存出库记录。';
}
function resolveBoard(board,data,lookup=CostModel.index(data)){
  const byQuantity=data.get('quantity/'+board.month)!==false;
  return board.rows.map(r=>CostModel.resolve(r,lookup,board.channels,data.get('edit/'+CostModel.rowId(r)),byQuantity));
}
function paint(){
  const month=boardMonth.value,stock=records.get('stock/'+month),lookup=CostModel.index(records);
  feeBoard=records.get('fee/'+month);
  el('summarySplit').checked=records.get('quantity/'+month)!==false;
  parts=feeBoard?resolveBoard(feeBoard,records,lookup):[];
  const invoices=feeBoard?.invoice||[],labels=[
    ['账票核对',!feeBoard?'待导入费用':invoices.length&&invoices.every(v=>v==='相符')?'各账期原币差额为 0':'待复核发票'],
    ['费用归属',feeBoard?parts.filter(p=>p[0].channel==='待确认').length+' 行待归属 · '+parts.filter(p=>p.some(x=>x.sku===CostModel.pending)).length+' 行 SKU 待分摊':'待导入费用'],
    ['商品关联',feeBoard?parts.filter(p=>p[0].products.length).length+' / '+parts.length+' 行找到商品':'待导入费用'],
    ['出库核对',stock?CostModel.shipment(stock):'待导入库存'],
    ['期末库存',stock?(stock['快照提示']?.['期末']?'期末快照待补':(stock['余额']||[]).some(r=>r['良品差']||r['不良差'])?'余额有差异':'已导入期末快照'):'待导入快照'],
    ...['amazon','tiktok'].map(k=>[k==='amazon'?'Amazon 月结':'TikTok 月结',records.get(k+'/'+month)?.description||'待生成'])
  ];
  el('monthCards').replaceChildren(...labels.map(([k,v])=>{const div=node('div');div.append(node('strong',k),node('small',v));return div;}));
  el('boardContent').hidden=!feeBoard;el('pivotExport').disabled=!feeBoard;
  el('skuSummary').hidden=!feeBoard||location.hash==='#stock';
  if(feeBoard){renderSummary();renderCosts();if(feeBoard.partial)stat('当前资料仅覆盖部分账期。');}
  renderOrders(month,lookup);
}
async function refreshBoard(clear=true){
  const token=++loadToken,items=await MonthBook.all();if(token!==loadToken)return;
  records=items;paint();if(clear)resultLinks('pivotLinks',[]);
}
async function saveFeeBoard(board){
  const ok=await MonthBook.put('fee',board.month,board);setBoardMonth(board.month);await refreshBoard();
  stat(ok?'费用底表已保存到本浏览器。':'本次结果仅在当前页面可用，请导出透视表。');return ok;
}
function splitRow(sku='',amount='',basis=''){
  const row=node('div');row.className='split-row';
  for(const [label,val] of [['SKU',sku],['分摊金额',amount],['分摊依据或凭证',basis]]){
    const input=node('input');input.placeholder=label;input.setAttribute('aria-label',label);input.value=val;input.required=true;row.append(input);
  }
  row.append(button('移除',()=>row.remove()));el('splitInputs').append(row);
}
function openEdit(i){
  editedRow=feeBoard.rows[i];el('editSource').textContent=editedRow.file+' / '+editedRow.group+'!'+editedRow.line+' · '+editedRow.doc+' · '+editedRow.currency+' '+formatCents(editedRow.cents);
  const linked=parts[i][0];
  el('editProducts').textContent=(linked.productText||'尚未关联商品')+' · '+linked.evidence;
  el('splitByQty').hidden=linked.conflict||linked.products.length<2||linked.products.some(([,n])=>!n);
  el('splitByQty').onclick=()=>{
    el('splitInputs').replaceChildren();
    for(const p of CostModel.splitQuantity(linked.products,editedRow.cents)){
      if(p.amount)splitRow(p.sku,(p.amount/100).toFixed(2),'按关联件数 '+p.ratio+' 分摊 · '+linked.evidence);
    }
  };
  const current=records.get('edit/'+CostModel.rowId(editedRow));el('splitInputs').replaceChildren();
  if(current?.length)for(const p of current)splitRow(p.sku,(p.amount/100).toFixed(2),p.basis);
  else splitRow(parts[i][0].sku===CostModel.pending?'':parts[i][0].sku,(editedRow.cents/100).toFixed(2),'');
  el('editError').textContent='';el('skuDialog').showModal();
}
async function saveEdit(value){
  const ok=await MonthBook.put('edit',CostModel.rowId(editedRow),value);
  el('skuDialog').close();await refreshBoard();stat(ok?'已更新 SKU 分摊。请重新导出透视表。':'未能持久保存，请立即导出透视表。');
}
el('skuForm').onsubmit=async e=>{
  e.preventDefault();const list=[];let sum=0;
  try{
    for(const row of el('splitInputs').children){
      const [sku,money,basis]=[...row.querySelectorAll('input')].map(i=>i.value.trim());
      if(!sku||sku===CostModel.pending||!basis||! /^-?\d+(\.\d{1,2})?$/.test(money))throw Error('请填写 SKU、原币金额（最多两位小数）和分摊依据。');
      const amount=Math.round(Number(money)*100);
      if(!Number.isSafeInteger(amount)||Math.sign(amount)!==Math.sign(editedRow.cents))throw Error('分摊金额的正负方向需与原行一致。');
      if(list.some(p=>p.sku===sku))throw Error('同一 SKU 请合并为一行。');
      sum+=amount;list.push({sku,amount,basis});
    }
    if(!list.length||Math.abs(sum)>Math.abs(editedRow.cents))throw Error('请至少填写一行，分摊金额合计不能超过原行。');
    await saveEdit(list);
  }catch(error){el('editError').textContent=error.message;}
};
el('addSplit').onclick=()=>splitRow();el('closeSplit').onclick=()=>el('skuDialog').close();el('restoreSplit').onclick=()=>saveEdit([]);
for(const id of ['groupFilter','channelFilter','skuFilter','currencyFilter','ledgerSearch'])el(id).addEventListener('input',()=>{ledgerPage=0;renderLedger();});
el('clearFilter').onclick=()=>drill();el('ledgerPrev').onclick=()=>{ledgerPage--;renderLedger();};el('ledgerNext').onclick=()=>{ledgerPage++;renderLedger();};
async function boardJob(fn){
  document.querySelector('main').inert=true;document.querySelector('.month-shell nav').inert=true;
  try{await fn();}catch(e){stat('无法完成：'+e.message);}
  finally{document.querySelector('main').inert=false;document.querySelector('.month-shell nav').inert=false;}
}
el('boardFile').onchange=e=>{const file=e.target.files[0];e.target.value='';if(!file)return;boardJob(async()=>{
  stat('正在读取费用工作簿…');await engine(stat);const out=await request({cmd:{mode:'read-board'},boardFile:file});await saveFeeBoard(out.board);
});};
el('boardStock').onchange=e=>{const files=[...e.target.files];e.target.value='';boardJob(async()=>{
  for(const file of files){
    if(/\.xlsx$/i.test(file.name)){
      stat('正在读取 '+file.name);await engine(stat);
      const out=await request({cmd:{mode:'read-orders',filename:file.name},boardFile:file});
      if(!await MonthBook.put('orders',file.name,out.orders))throw Error('订单明细仅在当前页面保留，请导出结果。');
      continue;
    }
    const data=JSON.parse(await file.text());if(!/^\d{4}-\d\d$/.test(data.month)||!['业务','单据','流水','余额'].every(k=>Array.isArray(data[k])))throw Error('请选择库存核对生成的 data.json。');
    const ok=await MonthBook.put('stock',data.month,data);if(!ok)stat('库存资料仅在当前页面可用。');
    if(!feeBoard)setBoardMonth(data.month);
  }await refreshBoard();stat('已用导入库存更新订单与 SKU 依据。');
});};
el('pivotExport').onclick=()=>boardJob(async()=>{
  stat('正在生成原生数据透视表及其源数据…');await engine(stat);
  const out=await request({cmd:{mode:'pivot-board',board:feeBoard,parts}});resultLinks('pivotLinks',out.files);
  stat('已生成原生费用、SKU、单件发货费及退货透视表。双击 Excel 透视金额可查看底表行。');
});
boardMonth.onchange=()=>{if(!boardMonth.value)return;setBoardMonth(boardMonth.value);stat('');ledgerPage=0;refreshBoard();};
window.addEventListener('focus',()=>{if(!el('skuDialog').open&&!document.querySelector('main').inert)refreshBoard(false);});
window.addEventListener('hashchange',()=>refreshBoard());
(async()=>{
  const old=await saved(),known=await MonthBook.all(),latest=new Map();
  for(const [k,v] of Object.entries(old))if(k.endsWith('/data.json')){
    const month=k.split('/')[0];let preferred='';try{preferred=localStorage.getItem('last-stock-'+month);}catch{}
    if(!latest.has(month)||preferred===k||(!preferred&&k>latest.get(month)[0]))latest.set(month,[k,v]);
  }
  for(const [month,[,v]] of latest)if(!known.has('stock/'+month))await MonthBook.put('stock',month,JSON.parse(v));
  await refreshBoard();
})();
