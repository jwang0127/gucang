'use strict';
function amazonLayout(d) {
  const commands=[];
  function range(sheet,ref){
    const change=(kind,data)=>commands.push([kind,sheet,ref,data]);
    const format={
      font:{set color(v){change('color',v)},set bold(v){change('bold',v)}},
      set fill(v){change('fill',v)},set rowHeight(v){change('height',v)},set columnWidth(v){change('width',v)}
    };
    return {format,set formulas(v){change('formulas',v)},setNumberFormat(v){change('format',v)}};
  }
  const book={worksheets:{add(name){
    commands.push(['sheet',name]);
    return {name,getRange(ref){return range(name,ref)},freezePanes:{freezeRows(n){commands.push(['freeze',name,n])}}};
  }}};
  function write(sheet,r,c,rows){if(rows.length)commands.push(['write',sheet.name,r,c,rows]);}
  function band(sheet,ref){commands.push(['band',sheet.name,ref]);}
  function widths(sheet,w){commands.push(['widths',sheet.name,w]);}
  function formula(sheet,ref,value){range(sheet.name,ref).formulas=[[value]];}
const year = d.month.slice(0, 4);
const month = Number(d.month.slice(5, 7));
const monthName = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ')[month-1];
const period = d.month.slice(0, 7).replace('-', '.');
const rawName = year + monthName + 'CustomUnifiedTransaction';
const [raw, detail, maps, sales, vine, summary, notes] =
  [rawName,'二次整理','匹配表',period+'销售订单','vine计划','汇总','处理说明'].map(name => book.worksheets.add(name));
const money = '#,##0.00;[Red](#,##0.00);0.00';
const header = d.pre.length+1;
const first = header+1;
const end = header+d.detail.length;
function col(i) {
  let result = '';
  for (; i>0; i=Math.floor((i-1)/26)) result=String.fromCharCode(65+(i-1)%26)+result;
  return result;
}
function detailRange(c) { return "'二次整理'!$"+c+'$'+first+':$'+c+'$'+end; }
const rawRows=d.rawRows;
const rawEnd=header+rawRows.length;
const header2=[...d.fields.slice(0,5),'商品简称','费用明细',...d.fields.slice(5),'源行号','原SKU','原数量','归属 SKU','归属依据','组合比例','组件单价 USD','每套件数','原订单号','发货类型','订单数（同号计一次）'];
function detailValues({raw:r,model,cat,qty,line,originalSku,originalQty,assigned,basis,ratio,price,units,originalOrder,shipment,orderCount}) {
  return [...r.slice(0,5),model,cat,r[5],qty,...r.slice(7),line,originalSku,originalQty,assigned,basis,ratio,price,units,originalOrder,shipment,orderCount];
}
write(raw,1,1,d.pre);
write(raw,header,1,[d.fields,...rawRows]);
write(detail,1,1,d.pre);
write(detail,header,1,[header2,...d.detail.map(detailValues)]);
if (d.held.length) {
  const held=auditSheet('组合金额待分摊',header2,d.held.map(detailValues),[]);
  held.getRange('Q2:AF'+(d.held.length+1)).setNumberFormat(money);
}
function sumDetail(column, criteria) {
  function term(range) {
    return 'SUMIFS('+[range(column), ...criteria.flatMap(([key,val])=>[range(key),val])].join(',')+')';
  }
  const terms=[term(detailRange)];
  if(d.held.length) terms.push(term(c=>"'组合金额待分摊'!$"+c+'$2:$'+c+'$'+(d.held.length+1)));
  return '='+terms.join('+');
}
for (const [ws,hs,start,finish] of [[raw,d.fields,'O','AD'],[detail,header2,'Q','AF']]) {
  band(ws,'A'+header+':'+col(hs.length)+header);
  widths(ws,hs.map(h=>({'date/time':33,'settlement id':19,'order id':24,sku:27,'description':52,'商品简称':18,'费用明细':32,'type':25,'Transaction Release Date':32})[h] ?? Math.max(14,h.length+3)));
  ws.getRange(start+first+':'+finish+end).setNumberFormat(money);
  ws.freezePanes.freezeRows(header);
}
write(maps,1,1,[['type','description','typedescription','费用明细','备注',null,null,'SKU','商品简称']]);
write(maps,2,1,d.maps.map(([t,desc,cat])=>[t,desc,null,cat,'本期分类']));
write(maps,2,8,Object.entries(d.sku));
const mapEnd=d.maps.length+1, skuEnd=Object.keys(d.sku).length+1;
maps.getRange('C2:C'+mapEnd).formulas=d.maps.map((v,i)=>['=A'+(i+2)+'&B'+(i+2)]);
band(maps,'A1:I1');
widths(maps,[24,64,32,32,18,3,3,29,19]);
detail.getRange('F'+first+':G'+end).formulas=d.detail.map((item,i)=>{
  const n=first+i;
  const label='IFERROR(VLOOKUP(AL'+n+",'匹配表'!$H$2:$I$"+skuEnd+',2,FALSE),"未匹配")';
  return ['='+(item.vine?'"Vine计划-"&':'')+'IF(AL'+n+'="","'+(item.cat==='订单'?'未匹配':'')+'",'+label+')',
    '=IFERROR(VLOOKUP(C'+n+'&H'+n+",'匹配表'!$C$2:$D$"+mapEnd+',2,FALSE),"待确认")'];
});

// Keep native Excel dates for the timezone-free timestamps from an XLSX report.
// Keep timezone-bearing Amazon text intact, so an import cannot shift the day.
const dateCols=['purchase-date','last-updated-date','购买时间（美国太平洋时间）'].map(h=>d.salesFields.indexOf(h)).filter(i=>i>=0);
const salesRows=d.sales.map(row=>{
  const copy=[...row];
  for (const i of dateCols) {
    if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}(\.\d+)?$/.test(copy[i])) {
      copy[i]=Date.parse(copy[i].replace(' ','T')+'Z')/86400000+25569;
    }
  }
  return copy;
});
write(sales,1,1,[d.salesFields,...salesRows]);
if (salesRows.length) for (const i of dateCols) {
  sales.getRange(col(i+1)+'2:'+col(i+1)+(salesRows.length+1)).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}
band(sales,'A1:'+col(d.salesFields.length)+'1');
widths(sales,d.salesFields.map(h=>Math.max(h.length+3, ['sku','amazon-order-id','merchant-order-id'].includes(h)?25:h==='product-name'?54:18)));
if (!d.hasSales) write(sales,2,1,[['待补当月销售订单报告，Vine 订单尚未识别。']]);
sales.freezePanes.freezeRows(1);
write(vine,1,1,[[month+'月Vine计划（按订单状态、SKU、订单号汇总）']]);
write(vine,3,1,[['订单状态','SKU','amazon-order-id','quantity','item-price','item-tax','shipping-price','shipping-tax','gift-wrap-price','gift-wrap-tax','promotion-ids',month+'月结算匹配','currency','识别依据'],...d.vine]);
band(vine,'A3:N3');
widths(vine,[18,28,25,12,16,16,17,16,18,17,44,19,12,80]);
if (!d.hasSales) write(vine,4,1,[['待补销售订单报告']]);
else if (!d.vine.length) write(vine,4,1,[['当月未识别到符合规则的 Vine 订单']]);
else {
  const total=d.vine.length+4;
  write(vine,total,1,[['总计']]);
  formula(vine,'D'+total,'=SUM(D4:D'+(total-1)+')');
  if (new Set(d.vine.map(r=>r[12])).size===1) {
    for (const c of 'EFGHIJ') formula(vine,c+total,'=SUM('+c+'4:'+c+(total-1)+')');
    write(vine,total,13,[[d.vine[0][12]]]);
  } else write(vine,total,11,[['金额按原币列示，多币种不合计']]);
}

const catTotal=d.categories.length+3;
const modelHeader=catTotal+4;
const modelStart=modelHeader+1;
const modelTotal=modelStart+d.models.length;
const ledgerHeader=modelTotal+3;
const ledgerStart=ledgerHeader+1;
const entryLabels=[...d.entries];
const ledgerTotal=ledgerStart+entryLabels.length;
const catCell=c=>'D'+(3+d.categories.indexOf(c));
write(summary,2,1,[['费用明细','求和项:other transaction fees','求和项:other','求和项:total',null,'核对项目','差额']]);
write(summary,3,1,d.categories.map(s=>[s]));
write(summary,3,6,[['分类汇总与原始结算总额'],['入账合计与结算（扣除打款）'],['税费净额']]);
for (let i=0;i<d.categories.length;i++) {
  const r=i+3;
  ['AD','AE','AF'].forEach((c,j)=>formula(summary,col(j+2)+r,sumDetail(c,[['G','A'+r]])));
}
write(summary,catTotal,1,[['总计']]);
for (const c of 'BCD') formula(summary,c+catTotal,'=SUM('+c+'3:'+c+(catTotal-1)+')');
write(summary,modelHeader,1,[['商品简称','求和项:quantity','求和项:扣减促销后收入',...d.fields.slice(14,30).map(h=>'求和项:'+h)]]);
write(summary,modelStart,1,d.models.map(s=>[s]));
d.models.forEach((m,i)=>{
  const n=modelStart+i;
  for (let j=2;j<=19;j++) {
    const f=j===3?'=D'+n+'+L'+n:sumDetail(j===2?'I':col(j+13),[['F','A'+n],['G','"订单"']]);
    formula(summary,col(j)+n,f);
  }
});
write(summary,modelTotal,1,[['总计']]);
for (let j=2;j<=19;j++) {
  const c=col(j);
  formula(summary,c+modelTotal,'=SUM('+c+modelStart+':'+c+(modelTotal-1)+')');
}
write(summary,ledgerHeader,6,[['入账项目（USD）','金额'],...entryLabels.map(s=>[s]),['入账合计（不含平台打款）']]);
const product=c=>c+modelTotal;
const sumProduct=chars=>[...chars].map(product).join('+');
const transferCell=catCell('平台结算打款');
const ledger=[sumProduct('CFH'),sumProduct('EGIMK'),product('J'),product('N'),product('O'),
  product('P')+'+'+catCell('FBA配送处理费'),catCell('FBA仓储费')+'+'+catCell('FBA长期仓储费'),
  catCell('FBA移除单-弃置费')+'+'+catCell('FBA入仓配置服务费'),d.categories.filter(c=>c.startsWith('FBA费用调整-')).map(catCell).join('+'),
  catCell('退货运费-FBM客户退回预付标签')+'+'+catCell('退货运费-FBM标签费调整'),catCell('广告费'),
  catCell('Vine计划推广费'),catCell('月度订阅费'),catCell('基于优惠券绩效的费用')+'+'+catCell('优惠券参与费用'),
  catCell('促销变动费')+'+'+catCell('促销参与费'),product('Q'),catCell('清算费用')];
ledger.forEach((v,i)=>formula(summary,'G'+(ledgerStart+i),'='+(v||'0')));
formula(summary,'G'+ledgerTotal,'=SUM(G'+ledgerStart+':G'+(ledgerTotal-1)+')');
formula(summary,'G3',"=ROUND(D"+catTotal+"-SUM('"+rawName+"'!AD"+first+':AD'+rawEnd+'),2)');
formula(summary,'G4','=ROUND(G'+ledgerTotal+'+'+transferCell+(d.categories.includes('信用卡扣款')?'+'+catCell('信用卡扣款'):'')+'-D'+catTotal+',2)');
formula(summary,'G5','=ROUND(SUM(G'+(ledgerStart+1)+':G'+(ledgerStart+3)+'),2)');
write(summary,12,6,[['本月结算销售订单数（按原单号）']]);
formula(summary,'G12','=SUM('+detailRange(col(header2.length))+')');
if (d.hasSales) {
  write(summary,8,6,[['销量口径','净件数'],['普通销售'],['Vine'],['合计']]);
  const vineQuantityCells=d.models.flatMap((model,i)=>model.startsWith('Vine计划-')?['B'+(modelStart+i)]:[]);
  formula(summary,'G10',vineQuantityCells.length?'=SUM('+vineQuantityCells.join(',')+')':'=0');
  formula(summary,'G9','=B'+modelTotal+'-G10');
  formula(summary,'G11','=SUM(G9:G10)');
  band(summary,'F8:G8');
}
if (!d.hasSales) write(summary,1,1,[['待补销售订单报告，商品数量及收入暂按 SKU 归集，含未拆分的 Vine。']]);
if (d.notes.some(r=>r[0]==='待核对')) write(summary,1,6,[['有待核对事项，详见处理说明。']]);
widths(summary,[33,29,28,18,22,35,22,...Array(12).fill(26)]);
for (const a of ['A2:D2','F2:G2','A'+modelHeader+':S'+modelHeader,'F'+ledgerHeader+':G'+ledgerHeader]) band(summary,a);
summary.getRange('B3:D'+catTotal).setNumberFormat(money);
summary.getRange('C'+modelStart+':S'+modelTotal).setNumberFormat(money);
summary.getRange('G'+ledgerStart+':G'+ledgerTotal).setNumberFormat(money);
for (const a of ['A'+catTotal+':D'+catTotal,'A'+modelTotal+':S'+modelTotal,'F'+ledgerTotal+':G'+ledgerTotal]) {
  summary.getRange(a).format.fill='#D6E9E7';
  summary.getRange(a).format.font.bold=true;
}
write(notes,1,1,[[period+' 月结处理说明'],['交易文件',d.csvName],['汇总文件',d.pdfName],['销售订单来源',d.salesName ?? '待补；Vine 未拆分'],['结算记录数',rawRows.length],
  ['PDF 核对（USD）','PDF 金额','CSV 金额','差额（CSV 减 PDF）']]);
const pdfData=d.pdf ?? [null,null,null,null];
write(notes,7,1,[['Income 收入',pdfData[0],d.totals[3]],['Expenses 费用',pdfData[1],d.totals[4]],['Tax 税费',pdfData[2],d.totals[1]],['Transfers 转账',pdfData[3],d.totals[2]],['结算净额',null,d.totals[0]],['不含转账净额',null,d.totals[0]-d.totals[2]]]);
if (d.pdf) {
  formula(notes,'B11','=SUM(B7:B10)');
  formula(notes,'B12','=SUM(B7:B9)');
  for(let i=d.totals[3]===null?9:7;i<=12;i++) formula(notes,'D'+i,'=ROUND(C'+i+'-B'+i+',2)');
}
notes.getRange('B7:D12').setNumberFormat(money);
write(notes,14,1,[['事项','结算表行号','订单号 / 字段','处理内容'],...d.notes]);
band(notes,'A1:D1');
band(notes,'A6:D6');
band(notes,'A14:D14');
widths(notes,[30,46,48,90]);
write(notes,1,6,[['US / USD','SOP V1.0 · 月结助手 2.9'],['账期',period],['核对范围','posted date 全量；Released / Deferred 分列；银行到账需另核'],
  ['PDF范围','一级控制额见左表，二级明细和未通过项见「PDF逐项核对」。'],
  ['底稿用途','供财务复核；新增分析页为生成时快照，调整输入后重新生成。'],
  ['批次标识',d.runId],['输入文件','SHA-256'],...Object.entries(d.hashes)]);
notes.getRange('F1').format.columnWidth=48;notes.getRange('G1').format.columnWidth=80;
function auditSheet(name,headers,rows,sizes) {
  const ws=book.worksheets.add(name);
  write(ws,1,1,[headers]);
  for(let i=0;i<rows.length;i+=800)write(ws,i+2,1,rows.slice(i,i+800));
  band(ws,'A1:'+col(headers.length)+'1');
  widths(ws,headers.map((h,i)=>sizes[i]??Math.max(18,h.length*2+2)));
  ws.freezePanes.freezeRows(1);
  return ws;
}
const audit=d.audit;
if(d.comparison) auditSheet('历史流水核对',['核对结果','月报源行','历史源行','入账时间','交易类型','订单号 / 参考号','SKU','结算净额 USD','月报状态','历史状态','月报结算编号','历史结算编号','月报释放日期','历史释放日期'],d.comparison,[32,16,16,32,24,30,29,20,18,18,22,22,26,26]);
auditSheet('售后月度核对',['原订单号','卖家 SKU','原销售渠道','本月货款状态','FBM申请件','平台送达件','FBA实收件','谷仓实收件','商品退款笔数','仅费用退款笔数','买家口径重算 USD','退款卖家净扣 USD','保障索赔净变动 USD','库存赔付净变动 USD','其他月份的实物或申请记录','关联补发凭据（跨期参考）','历史订单页退款 USD（整单）','历史复核说明（跨期参考）'],d.after.summary,[31,28,19,38,17,17,17,17,18,18,23,23,23,23,48,50,29,90]);
auditSheet('售后实物与申请',['事件日期','原订单号','卖家 SKU','事件','件数','申请表列示退款 USD','RMA / LPN / 谷仓单 / 运单','证据来源','原因、仓况或核对依据'],d.after.events,[19,31,28,18,15,26,34,32,80]);
auditSheet('退款与索赔逐笔',['结算CSV源行','入账时间','原订单号','卖家 SKU','结算编号','状态','款项性质','商品额（带符号）','优惠前含税含运费冲减','含税促销回冲','买家口径重算 USD','退款卖家净扣 USD','原始余额变动 USD'],d.after.money,[16,30,31,28,22,18,22,24,28,21,24,24,24]);
if(d.after.replacements.length) auditSheet('补发追溯（跨期）',['原订单号','卖家 SKU','原销售渠道','补发出库单及件数','历史业务说明','历史待补凭据'],d.after.replacements,[31,28,19,40,78,70]);
if(d.matchAudit.length) auditSheet('订单号与发货匹配',['来源','来源行号','原始单号 / 参考号','来源 SKU / 商品编码','归并订单号','发货类型','匹配的销售 SKU','匹配结果','来源数量','谷仓是否退货','拆出组件','组件实发件数'],d.matchAudit,[24,15,36,30,32,22,30,24,16,18,20,20]);
if(d.splitSales.length) auditSheet('销售订单拆件',['销售来源行','原订单号','归并订单号','发货类型','商品状态','原 SKU','原行购买数量（套/包）','组件 SKU','每套件数','组件实物数量','来源月份'],d.splitSales,[16,30,30,20,20,26,26,20,16,20,18]);
auditSheet('PDF逐项核对',['项目组','平台项目','PDF 借项','PDF 贷项','PDF 净额 / 控制额','CSV / 识别合计','差额','核对状态'],
  d.pdfLines.length?d.pdfLines:[['PDF','二级明细未读取，请核对原文件',null,null,null,null,null,'待核对']],[18,66,20,20,24,24,18,26]);
write(summary,2,9,[['费用分类（USD）','全量',...audit.states],...audit.status]);
band(summary,'I2:'+col(10+audit.states.length)+'2');
summary.getRange('I1').format.columnWidth=32;
summary.getRange('J3:'+col(10+audit.states.length)+(audit.status.length+2)).setNumberFormat(money);
const incomeHead=['归属 SKU','商品简称','交易范围','已判定净数量','数量待核行数','折前商品金额','促销及转回','净商品金额',
 '运费收取','运费退回','净运费','礼品包装收取','礼品包装退回','净礼品包装','不含税展示收入',
 ...d.fields.slice(14,29).filter(k=>!['product sales','promotional rebates','shipping credits','gift wrap credits'].includes(k)),
 '原单分量计算额','分摊后结算额','差额'];
const bridge=auditSheet('收入确认底稿',incomeHead,audit.income,[28,19,15,18,18]);
if(audit.income.length)bridge.getRange('F2:'+col(incomeHead.length)+(audit.income.length+1)).setNumberFormat(money);
auditSheet('费用及收支明细',['源行号','订单号','交易状态','归属 SKU','商品简称','明细科目','交易类型','原始说明','金额字段','业务子项','金额 USD','归属依据'],
 audit.components,[12,25,18,27,20,34,24,54,27,38,18,24]);
auditSheet('费用按SKU汇总',['明细科目','业务子项','平台类型','原字段','归属 SKU','商品简称','交易状态','金额 USD','类别','价值链细分节点','成本属性','标准费用大类'],audit.fees,[32,37,25,25,28,20,18,18,22,24,24,25]);
auditSheet('运输费汇总',['运输项目','归属 SKU','交易状态','金额 USD'],audit.freight,[34,30,20,18]);
if(d.allocation.length)auditSheet('分摊核对',['源行号','组合 SKU','金额字段','原金额','分摊后合计','差额','价格依据'],d.allocation,[15,26,28,18,18,18,68]);

return commands;
}
