'use strict';
const boardMonth=el('boardMonth'), formatMoney=new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
let loadToken=0;
const formatCents=n=>formatMoney.format(n/100);
function setBoardMonth(month){boardMonth.value=month;try{localStorage.setItem('cost-view-month',month);}catch{}}
try{boardMonth.value=localStorage.getItem('cost-view-month')||el('month').value;}catch{boardMonth.value=el('month').value;}
function node(tag,content){const e=document.createElement(tag);if(content!==undefined)e.textContent=content;return e;}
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
function resolveBoard(board,records){
  const lookup=CostModel.index(records);
  return board.rows.map(row=>CostModel.resolve(row,lookup,board.channels,records.get('edit/'+CostModel.rowId(row)),true));
}
function renderOrders(month,records,lookup){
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
function renderResult(month,report){
  el('feeReport').hidden=!report;
  const area=el('feeReportTables');area.replaceChildren();
  if(!report)return;
  el('feeReportTitle').textContent=month+' 费用汇总';
  for(const [i,block] of report.blocks.entries()){
    const section=node('section'),container=node('div');container.id='fee-block-'+i;
    section.append(node('h3',block.title),container);area.append(section);
    const n=block.fields.length,totals=report.currencies.map(()=>0);
    for(const row of block.rows)totals.forEach((_,j)=>totals[j]+=row[n+j]);
    showTable(container.id,[...block.fields,...report.currencies],[...block.rows,['合计',...Array(n-1).fill(''),...totals]]);
  }
}
async function refreshBoard(){
  const version=++loadToken,records=await MonthBook.all();
  if(version!==loadToken)return;
  const month=boardMonth.value,stock=records.get('stock/'+month),summary=records.get('fee/'+month);
  const report=records.get('fee-report/'+month);
  const cards=[
    ['账票核对',!summary?'待导入费用':summary.invoice.length&&summary.invoice.every(v=>v==='相符')?'各账期原币差额为 0':'待复核发票'],
    ['费用底表',report?'已生成按单据汇总':summary?'重新生成可查看新版汇总':'待生成'],
    ['出库核对',stock?CostModel.shipment(stock):'待导入库存'],
    ['期末库存',stock?(stock['快照提示']?.['期末']?'期末快照待补':(stock['余额']||[]).some(r=>r['良品差']||r['不良差'])?'余额有差异':'已导入期末快照'):'待导入快照'],
    ...['amazon','tiktok'].map(k=>[k==='amazon'?'Amazon 月结':'TikTok 月结',records.get(k+'/'+month)?.description||'待生成'])
  ];
  el('monthCards').replaceChildren(...cards.map(([k,v])=>{const div=node('div');div.append(node('strong',k),node('small',v));return div;}));
  renderResult(month,report);
  if(location.hash==="#stock")renderOrders(month,records,CostModel.index(records));
}
async function saveFeeBoard(board,blocks){
  await MonthBook.put('fee',board.month,board);
  await MonthBook.put('fee-report',board.month,{blocks,currencies:board.currencies});
  setBoardMonth(board.month);await refreshBoard();
}
el('savedFeeReport').onchange=async e=>{
  const file=e.target.files[0];e.target.value='';
  if(!file||document.querySelector('main').inert)return;
  const main=document.querySelector('main'),status=el('savedFeeStatus');
  main.inert=true;
  try{
    status.textContent='正在读取费用底表…';
    await engine(message=>{status.textContent=message;});
    const report=await request({cmd:{mode:'read-report'},boardFile:file});
    await MonthBook.put('fee-report',report.month,report);
    setBoardMonth(report.month);await refreshBoard();status.textContent='已读取 '+file.name;
  }catch(err){status.textContent='无法读取：'+err.message;}finally{main.inert=false;}
};
boardMonth.onchange=()=>{if(boardMonth.value){setBoardMonth(boardMonth.value);refreshBoard();}};
window.addEventListener('focus',refreshBoard);
window.addEventListener('hashchange',refreshBoard);
(async()=>{
  const old=await saved(),known=await MonthBook.all(),latest=new Map();
  for(const [k,v] of Object.entries(old))if(k.endsWith('/data.json')){
    const month=k.split('/')[0];let preferred='';try{preferred=localStorage.getItem('last-stock-'+month);}catch{}
    if(!latest.has(month)||preferred===k||(!preferred&&k>latest.get(month)[0]))latest.set(month,[k,v]);
  }
  for(const [month,[,v]] of latest)if(!known.has('stock/'+month))await MonthBook.put('stock',month,JSON.parse(v));
  await refreshBoard();
})();
