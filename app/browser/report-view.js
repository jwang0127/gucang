function renderReport(payload){


const D=payload;
const $=id=>document.getElementById(id), esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt=n=>n==null?'—':Number(n).toLocaleString('zh-CN');
const sum=(rows,col)=>rows.reduce((n,r)=>n+(r[col]??0),0);
const by=(rows,field,col)=>{const m=new Map;for(const r of rows)m.set(r[field],(m.get(r[field])||0)+(col?r[col]:1));return [...m].sort((a,b)=>b[1]-a[1])};
const tabs=['月结差异','平台发货与收入','退货与KOL','调拨与来源','其他库存变动','入库汇总'];
function grouped(rows,fields,measure){
  const m=new Map();
  for(const r of rows){const keys=fields.map(f=>r[f]??'');const id=JSON.stringify(keys);if(!m.has(id))m.set(id,Object.fromEntries(fields.map((f,i)=>[f,keys[i]])));const g=m.get(id);g[measure]=(g[measure]??0)+r[measure]}
  return [...m.values()].sort((a,b)=>fields.reduce((order,k)=>order||String(a[k]).localeCompare(String(b[k]),'zh-CN',{numeric:true}),0));
}
function skuTable(rows,fields,measure){return '<article><h2>按 SKU 汇总</h2>'+table(grouped(search(rows),fields,measure),[...fields,measure])+'</article>'}
let tab=location.hash==='#inbound'?tabs[5]:tabs[0],only=true,view=[],cols=[],page=0,months=new Set([D.month]),account={};
const mem='谷仓月结账面数量-'+D.month;
try{account=JSON.parse(localStorage.getItem(mem)||'{}')??{}}catch{}
function stat(title,n){return '<div class="card"><small>'+esc(title)+'</small><b>'+fmt(n)+'</b></div>'}
function bars(title,data){const max=Math.max(1,...data.map(x=>Math.abs(x[1])));return '<article><h2>'+esc(title)+'</h2>'+ (data.length?data.map(([k,n])=>'<div class="bar"><span>'+esc(k)+'</span><div class="track"><i style="width:'+Math.abs(n)*100/max+'%"></i></div><strong>'+fmt(n)+'</strong></div>').join(''):'所选范围无记录')+'</article>'}
function table(rows,fields){return '<div class="scroll"><table><thead><tr>'+fields.map(k=>'<th>'+esc(k)+'</th>').join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr>'+fields.map(k=>'<td class="'+(/来源|说明|单头|商品行/.test(k)?'long':'')+'">'+esc(r[k]??'—')+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>'}
function listing(title,rows,fields){view=rows;cols=fields;const pages=Math.max(1,Math.ceil(rows.length/100));page=Math.max(0,Math.min(page,pages-1));return '<article><h2>'+esc(title)+'</h2><p>'+rows.length+' 行 · 第 '+(page+1)+' / '+pages+' 页 <button id="prev">上一页</button> <button id="next">下一页</button></p>'+table(rows.slice(page*100,page*100+100),fields)+'</article>'}
function scope(rows){return rows.filter(r=>!$('wh').value||r.物理仓===$('wh').value)}
function search(rows){const q=$('find').value.trim().toUpperCase();return q?rows.filter(r=>Object.values(r).some(v=>String(v??'').toUpperCase().includes(q))):rows}
function download(name,blob){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1200)}
const detailExport=createJobProgress({read:'整理明细',export:'生成 CSV'});
const accountExport=createJobProgress({read:'整理录入值',export:'生成 JSON'});
async function csv(){
  const button=$('csv'),rows=view,fields=cols,name=D.month+'_'+tab+'.csv';
  button.disabled=true;
  detailExport.start(button.parentElement,'正在整理 '+rows.length+' 行明细…');
  const quote=v=>{let s=String(v??'');if(typeof v==='string'&&/^[\s]*[=+@-]/.test(s))s="'"+s;return '"'+s.replaceAll('"','""')+'"'};
  try{
    const lines=[fields.map(quote).join(',')];
    for(let i=0;i<rows.length;i+=1000){
      await new Promise(resolve=>setTimeout(resolve,0));
      for(const row of rows.slice(i,i+1000))lines.push(fields.map(k=>quote(row[k])).join(','));
      detailExport.update('read','已整理 '+Math.min(i+1000,rows.length)+' / '+rows.length+' 行。');
    }
    detailExport.update('export','正在生成 '+name);
    download(name,new Blob(['\ufeff'+lines.join('\r\n')],{type:'text/csv;charset=utf-8'}));
    detailExport.done(name+' 已生成。');
  }catch(error){detailExport.fail(error.message);}finally{button.disabled=false;}
}
function exportAccount(){
  const button=$('saveAcct'),name='账面件数_'+D.month+'.json';
  accountExport.start(button,'正在整理本月录入值…');
  try{
    const values=JSON.stringify({month:D.month,account});
    accountExport.update('export','正在写入账面件数…');
    download(name,new Blob([values],{type:'application/json'}));
    accountExport.done(name+' 已生成。');
  }catch(error){accountExport.fail(error.message);}
}

const revenueKey=(w,p)=>JSON.stringify([w,p]);
function render(){
  $('nav').innerHTML=[tabs[0],tabs[5],tabs[1],tabs[2],tabs[3],tabs[4]].map(x=>'<button aria-current="'+(x===tab)+'">'+esc(x)+'</button>').join('');
  for(const b of $('nav').children)b.onclick=()=>{tab=b.textContent;page=0;$('find').value='';render()};
  const bal=scope(D.余额),ck=scope(D.单据),biz=scope(D.业务),mv=scope(D.流水);
  const otherMoves=mv.filter(r=>!['入库上架','出库单签出','售后上架'].includes(r.操作));
  let html='',after=()=>{};
  if(tab===tabs[0]){
    const gaps=ck.filter(r=>r.状态!=='数量一致'),missing=bal.filter(r=>r.状态.includes('缺')),diff=bal.filter(r=>r.状态==='余额差');
    const pending=D.快照提示?.期末;
    html=pending?'<article><h2>期末实存待补</h2>'+esc(pending)+'</article>':'';
    html+='<div class="cards">'+stat('期末快照在仓 · 件',bal.some(r=>r.期末良品!=null)?sum(bal,'期末良品')+sum(bal,'期末不良'):null)+(pending?stat('本月库存动态净变动 · 件',sum(mv,'变动量')):stat('有余额差 · 仓 × SKU',diff.length))+stat('缺快照 · 仓 × SKU',missing.length)+stat('单据待核 · 单 × 仓 × SKU',gaps.length)+'</div>';
    html+='<div class="split">'+bars('业务单与动态 · 核对组数',by(ck,'状态'))+(pending?bars('各物理仓 · 本月净变动',by(mv,'物理仓','变动量')):bars('期末库存 · 各物理仓件数',by(bal.filter(r=>r.期末良品!=null).map(r=>({...r,在仓:r.期末良品+r.期末不良})),'物理仓','在仓')))+'</div>';
    html+='<article><h2>仓库与 SKU 余额</h2><p class="note">期初按期末实存减当月净变动倒推；如有上期快照，差额为倒推期初减上期快照实存。</p>'+table(search(bal),['物理仓','SKU','期初良品','良品净变动','期末良品','良品差','期初不良','不良净变动','期末不良','不良差','状态'])+'</article>';
    html+='<label><input id="only" type="checkbox" '+(only?'checked':'')+'> 单据明细只看差异</label>'+listing('业务单与动态 · 逐单对照',search(only?gaps:ck),['状态','查证进度','样机申请统计','全平台退货管理','操作','单号','SKU','物理仓','业务带符号量','动态带符号量','业务减动态','同单另一侧SKU','其他发生月','业务来源','动态来源']);
    if(D.提示.length)html+='<article><h2>导入提示 · 全文件</h2>'+table(D.提示,['类别','说明','来源'])+'</article>';
    after=()=>{$('only').onchange=e=>{only=e.target.checked;page=0;render()}};
  }else if(tab===tabs[1]){
    const sent=biz.filter(r=>r.操作==='出库单签出');const groups=new Map;
    for(const r of sent){const key=revenueKey(r.物理仓,r.平台);if(!groups.has(key))groups.set(key,{仓:r.物理仓,平台:r.平台,实发:0,销售:0,待核:0});const g=groups.get(key);g.实发+=r.数量;if(r.分类==='销售候选')g.销售+=r.数量;else if(r.分类.includes('待核'))g.待核+=r.数量}
    const summary=by(D.订单导入明细,'出库归属').map(([m,n])=>({出库归属:m,订单数:n,商品行数:sum(D.订单导入明细.filter(r=>r.出库归属===m),'商品行数')}));
    html='<article><h2>订单文件覆盖情况 · 全文件</h2><p>'+esc(D.订单范围说明)+'</p>'+table(summary,['出库归属','订单数','商品行数'])+'<details><summary>查看原表订单、创建日期和出库日期</summary>'+table(search(scope(D.订单导入明细)),['单号','创建日期','出库日期','订单状态','物理仓','商品行数','来源'])+'</details></article>'+bars('本月订单表已覆盖的实发件数 · 分平台',by(sent,'平台','数量'))+'<article><h2>账面数量二次核对</h2><p class="note">待确认数量 = 销售候选实发 − 已确认数量。按仓、平台填入本月件数；空白表示未填。用途待核单独列示。换电脑或重新生成报告前可导出录入值。</p><button id="saveAcct">导出账面录入</button> <label>恢复录入 <input type="file" id="loadAcct" accept=".json"></label><div class="scroll"><table><thead><tr>'+['物理仓','平台','实发','销售候选','用途待核','账面已确认','待确认数量'].map(v=>'<th>'+v+'</th>').join('')+'</tr></thead><tbody>'+[...groups].map(([k,g])=>'<tr>'+[g.仓,g.平台,g.实发,g.销售,g.待核].map(v=>'<td>'+esc(v)+'</td>').join('')+'<td><input class="amt" type="number" min="0" step="1" data-k="'+esc(k)+'" data-n="'+g.销售+'" value="'+esc(account[k]??'')+'"></td><td>'+fmt(account[k]==null?null:g.销售-account[k])+'</td></tr>').join('')+'</tbody></table></div></article>'+listing('订单表逐笔发货',search(sent),['单号','日期','物理仓','平台','SKU','数量','分类','仓库依据','商品行']);
    after=()=>{const save=()=>{try{localStorage.setItem(mem,JSON.stringify(account))}catch{}};for(const input of document.querySelectorAll('.amt'))input.onchange=()=>{if(!input.validity.valid){input.reportValidity();return}const k=input.dataset.k;if(input.value==='')delete account[k];else account[k]=Number(input.value);input.parentElement.nextElementSibling.textContent=fmt(account[k]==null?null:Number(input.dataset.n)-account[k]);save()};$('saveAcct').onclick=exportAccount;$('loadAcct').onchange=async e=>{try{const a=JSON.parse(await e.target.files[0].text());if(a.month!==D.month||!a.account||typeof a.account!=='object'||Object.values(a.account).some(n=>!Number.isInteger(n)||n<0))throw Error();account=a.account;save();render()}catch{alert('请选择本月从本页导出的账面录入文件。')}}};
  }else if(tab===tabs[2]){
    const available=[...new Set([D.month,...D.退货历史.map(r=>r.月份)])].sort();
    const returns=scope(D.退货历史).filter(r=>months.has(r.月份));
    html='<article><h2>退货月份</h2><div class="months">'+available.map(m=>'<label><input type="checkbox" data-month="'+esc(m)+'" '+(months.has(m)?'checked':'')+'> '+esc(m)+'</label>').join('')+'</div></article>'+bars('所选月份 · 实际上架件数',by(returns,'分类','数量'));
    const kol=biz.filter(r=>r.分类==='KOL发货'),pairs=new Map;
    for(const r of kol){const key=JSON.stringify([r.单号,r.SKU,r.物理仓]);if(!pairs.has(key))pairs.set(key,{原单:r.单号,SKU:r.SKU,发货仓:r.物理仓,本月实发:0,所选月关联退回:0});pairs.get(key).本月实发+=r.数量}
    // A return may enter another warehouse; match the origin by order and SKU.
    const allK= D.业务.filter(r=>r.分类==='KOL发货');
    for(const pair of pairs.values()){const ws=new Set(allK.filter(r=>r.单号===pair.原单&&r.SKU===pair.SKU).map(r=>r.物理仓));pair.所选月关联退回=ws.size===1?sum(D.退货历史.filter(r=>months.has(r.月份)&&r.原出库单===pair.原单&&r.SKU===pair.SKU),'数量'):null}
    html+='<article><h2>本月 KOL 发货与关联退回</h2><p class="note">按原出库单号和 SKU 对应。发货按本月与所选发货仓取数，关联退回覆盖所勾月份及全部收货仓；多发货仓同单同 SKU 留待拆分。</p>'+table(search([...pairs.values()]),['原单','SKU','发货仓','本月实发','所选月关联退回'])+'</article>'+listing('独立退货清单 · 按收货仓',search(returns),['月份','日期','分类','单号','原出库单','物理仓','平台','SKU','数量','仓库依据','商品行']);
    after=()=>{for(const b of document.querySelectorAll('[data-month]'))b.onchange=()=>{if(b.checked)months.add(b.dataset.month);else months.delete(b.dataset.month);page=0;render()}};
  }else if(tab===tabs[3]){
    const rows=biz.filter(r=>r.操作==='入库上架'||['FBA补货','调拨用途待核','用途待核'].includes(r.分类));
    html=bars('分仓实际上架 · 件',by(rows.filter(r=>r.操作==='入库上架'),'物理仓','数量'))+'<p>「常规入库」只说明仓库操作。美转加调拨请用已完成询价单的订单号核对出库单，再核对目的仓入库单与 SKU。跨仓路线和 FOB 来源需另有对应记录。</p>'+listing('入库来源与发货用途',search(rows),['操作','日期','单号','物理仓','SKU','数量','分类','商品行','单头']);
  }else if(tab===tabs[5]){
    const rows=search(biz.filter(r=>r.操作==='入库上架'&&r.数量));
    const fields=['SKU','上架时间','海柜号','物理仓'];
    html='<div class="cards">'+stat('入库单上架 · 件',sum(rows,'数量'))+stat('入库单数',new Set(rows.map(r=>r.单号)).size)+stat('SKU 数',new Set(rows.map(r=>r.SKU)).size)+'</div><article><h2>按 SKU、上架时间和海柜号汇总</h2>'+table(grouped(rows,fields,'数量'),[...fields,'数量'])+'</article>'+listing('入库单与 FOB 柜号依据',rows,['SKU','上架时间','海柜号','物理仓','数量','单号','原跟踪号','柜号依据','商品行']);
  }else{
    html=bars('其他变动净额 · 件',by(otherMoves,'操作','变动量'))+listing('品质转换、调整及其他流水',search(otherMoves),['日期','物理仓','SKU','操作','单号','品质','变动量','备注','来源']);
  }
  if(tab===tabs[1]){
    const supplement=scope(D.发货流水补列||[]);
    if(supplement.length)html+='<article><h2>缺订单明细 · 按签出流水补列</h2>'+table(search(supplement),['日期','单号','SKU','物理仓','数量','平台','库存动态来源'])+'</article>';
  }
  if(tab===tabs[1])html+=skuTable(biz.filter(r=>r.操作==='出库单签出'),['SKU','平台','物理仓'],'数量');
  if(tab===tabs[2])html+=skuTable(scope(D.退货历史).filter(r=>months.has(r.月份)),['SKU','分类','物理仓'],'数量');
  if(tab===tabs[3])html+=skuTable(biz.filter(r=>r.操作==='入库上架'||['FBA补货','调拨用途待核','用途待核'].includes(r.分类)),['SKU','操作','分类','物理仓'],'数量');
  if(tab===tabs[4])html+=skuTable(otherMoves,['SKU','物理仓','操作'],'变动量');
  $('body').innerHTML=html;after();$('prev').onclick=()=>{page--;render()};$('next').onclick=()=>{page++;render()};
}
$('period').textContent=D.month+' 月结　 /　数量单位为件，整机与配件可按 SKU 追查';
const warehouses=[...new Set([...D.余额,...D.业务,...D.退货历史].map(r=>r.物理仓))].sort();
$('wh').innerHTML='<option value="">全部物理仓</option>'+warehouses.map(w=>'<option>'+esc(w)+'</option>').join('');
$('wh').onchange=()=>{page=0;render()};$('find').oninput=()=>{page=0;render()};$('csv').onclick=csv;
$('sources').innerHTML=Object.entries(D.文件).map(([k,v])=>'<p>'+({closing:'期末快照',opening:'期初快照',flow:'库存动态',orders:'订单列表',returns:'退货列表',inbound:'入库单列表',fob:'莫若 FOB',orders_extra:'跨月订单补充',inbound_extra:'跨月入库补充',returns_extra:'跨月退货补充',samples:'样机申请统计',cases:'全平台退货管理'}[k])+' · '+esc(v)+'</p>').join('')+'<p>库存取良品可售与预占、不良品可售与预占。品质转换仅按实际有记录的一侧计算。入库和退货数量按业务单上架件数统计；库存动态按单号、仓库和 SKU 交叉核对，单边记录和数量差见「月结差异」。退货以上架或完成日期归月，跨月线索见单据对照。</p>';render();
}