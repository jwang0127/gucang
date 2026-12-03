'use strict';
const CostModel=(()=>{
  const pending='待分摊',operation={'Inbound Fees':'入库上架','Order Fees':'出库单签出','Return Fees':'售后上架'};
  function productList(raw){
    const result=new Map();
    if(!raw)return result;
    for(const token of raw.split(/[,，;]/)){
      const m=/^([^*,，;]+)\*(\d+)$/.exec(token.trim());
      if(!m||!Number(m[2]))return new Map();
      const sku=m[1].trim();result.set(sku,(result.get(sku)||0)+Number(m[2]));
    }
    return result;
  }
  const describe=items=>[...items].sort(([a],[b])=>a.localeCompare(b)).map(([sku,n])=>sku+'×'+n).join('，');
  function index(records){
    const docs=new Map(),refs=new Map(),billed=new Map(),returnDocs=new Map(),returnConflicts=new Set(),conflicts=new Set();
    function addRef(ref,doc){if(!ref||!doc)return;if(!refs.has(ref))refs.set(ref,new Set());refs.get(ref).add(doc);}
    for(const [k,value] of records){
      if(k.startsWith('fee/'))for(const r of value.rows)if(r.group==='Order Fees'){
        addRef(r.ref,r.doc);
        const items=productList(r.rawSku);
        if(items.size){const prior=billed.get(r.doc);if(prior&&describe(prior.items)!==describe(items))conflicts.add(r.doc);
          billed.set(r.doc,{items,source:r.file+' / '+r.group+'!'+r.line,platform:r.label});}
      }
      const documented=k.startsWith('stock/')?(value['退货商品依据']||[]):k.startsWith('orders/')?value.filter(r=>Object.hasOwn(r,'申报')):[];
      const returnsHere=new Map();
      for(const r of documented){if(!r['单号']||!r.SKU)continue;
        if(!returnsHere.has(r['单号']))returnsHere.set(r['单号'],[]);returnsHere.get(r['单号']).push(r);}
      for(const [doc,lines] of returnsHere){
        const existing=returnDocs.get(doc);
        const stamp=lines[0]['更新']||'',oldStamp=existing?.[0]['更新']||'';
        if(existing&&stamp===oldStamp){
          const signature=rr=>JSON.stringify(rr.map(v=>[v.SKU,v['实物SKU'],v['申报'],v['实收'],v['上架']]).sort());
          if(signature(existing)!==signature(lines))returnConflicts.add(doc);
        }
        if(!existing||stamp>=oldStamp){returnDocs.set(doc,lines);if(stamp>oldStamp)returnConflicts.delete(doc);}
      }
      let rows=k.startsWith('stock/')?value['业务']:k.startsWith('orders/')?value:null;
      if(k.startsWith('stock/')){
        const seen=new Set(rows.filter(r=>r['数量']>0).map(r=>r['单号']+'|'+r.SKU));
        const inbound=(value['流水']||[]).filter(r=>r['操作']==='入库上架'&&r['变动量']>0&&!seen.has(r['单号']+'|'+r.SKU));
        rows=[...rows,...inbound.map(r=>({...r,'数量':r['变动量'],'商品行':'库存动态 · '+r['来源']}))];
      }
      if(!rows)continue;
      const grouped=new Map();
      for(const r of rows){
        if(!r['数量'])continue;
        const id=r['单号'];if(!grouped.has(id))grouped.set(id,[]);grouped.get(id).push(r);
        if(r['操作']==='出库单签出'){addRef(r['平台单号'],id);addRef(r['参考号'],id);}
      }
      for(const [id,list] of grouped){
        if(docs.has(id)&&describe(quantities(docs.get(id)))!==describe(quantities(list)))conflicts.add(id);
        docs.set(id,list);
      }
    }
    return {docs,refs,billed,conflicts,returnDocs,returnConflicts};
  }
  function quantities(rows){
    const result=new Map();for(const r of rows)result.set(r.SKU,(result.get(r.SKU)||0)+Number(r['数量']));return result;
  }
  function rowId(r){return JSON.stringify([r.bill,r.group,r.line,r.doc,r.item,r.currency,r.cents,r.rawSku]);}
  function splitQuantity(products,cents){
    const units=products.reduce((n,[,qty])=>n+qty,0), total=Math.abs(cents);
    const shares=products.map(([sku,qty],i)=>({sku,qty,i,amount:Math.floor(total*qty/units),remainder:total*qty%units}));
    const rest=total-shares.reduce((n,p)=>n+p.amount,0);
    [...shares].sort((a,b)=>b.remainder-a.remainder||a.i-b.i).slice(0,rest).forEach(p=>p.amount++);
    return shares.map(p=>({sku:p.sku,amount:Math.sign(cents)*p.amount,ratio:p.qty+'/'+units}));
  }
  function resolve(r,lookup,channels,edit,byQuantity=false){
    let id=r.doc,evidence=(lookup.docs.get(id)||[]).filter(x=>x['操作']===operation[r.group]);
    if(!evidence.length&&r.related){id=r.related;evidence=(lookup.docs.get(id)||[]).filter(x=>x['操作']==='出库单签出');}
    if(!evidence.length&&r.ref&&lookup.refs.get(r.ref)?.size===1){
      id=[...lookup.refs.get(r.ref)][0];evidence=lookup.docs.get(id)||[];
    }
    const other=lookup.billed.get(r.related);
    const platforms=[...new Set(evidence.map(x=>x['平台']).filter(x=>x&&x!=='未列平台'))];
    const inferred=platforms.length===1?platforms[0]:!platforms.length?other?.platform:'';
    let channel=r.channel;if(channel==='待确认'&&channels[inferred])channel=channels[inferred];
    const raw=productList(r.rawSku),warehouse=quantities(evidence);
    let items=raw.size?raw:warehouse.size?warehouse:other?.items||new Map();
    let basis=raw.size?'账单 SKU · '+r.file+' / '+r.group+'!'+r.line:warehouse.size?'库存 '+id+' · '+evidence.map(x=>x['商品行']).join('、'):other?'关联原单 '+r.related+' · '+other.source:'缺少单品费用依据';
    let conflict=lookup.conflicts.has(id)||(raw.size&&warehouse.size&&describe(raw)!==describe(warehouse));
    if(conflict)basis+='；单据间商品或件数有差异'+(warehouse.size?'，库存 '+describe(warehouse):'');
    if(!items.size&&r.group==='Inbound Fees'&&r.label&&r.label!=='待确认'){
      // A verified inbound label identifies the item, but provides no unit count.
      items=new Map([[r.label,null]]);basis='已核入库商品 · '+r.file+' / '+r.group+'!'+r.line;
    }
    const ret=r.group==='Return Fees', claims=ret?lookup.returnDocs.get(r.doc)||[]:[];
    let returnLevel='';
    if(ret){
      if(claims.length){
        const getQty=(v,k)=>v[k]==null?'未提供':v[k];
        items=new Map();
        for(const v of claims){
          const code=v.SKU,n=v['申报'];
          items.set(code,n===null||n===undefined||items.get(code)===null?null:(items.get(code)||0)+n);
        }
        const hasReceipt=claims.some(v=>v['实收']>0||v['上架']>0);
        returnLevel=hasReceipt?'退货单有实收或上架':'退货单申报';
        basis='退货单 '+r.doc+' · '+claims.map(v=>v.SKU+' 申报 '+getQty(v,'申报')+' / 实收 '+getQty(v,'实收')+' / 上架 '+getQty(v,'上架')+' · '+v['商品行']).join('；');
        conflict=lookup.returnConflicts.has(r.doc)||claims.some(v=>v['实物SKU']&&v['实物SKU']!==v.SKU);
        if(conflict)basis+='；退货编码或同版导出有差异，待复核';
        const pl=[...new Set(claims.map(v=>v['平台']).filter(Boolean))];if(channel==='待确认'&&pl.length===1&&channels[pl[0]])channel=channels[pl[0]];
      }else{
        returnLevel=evidence.length&&id===r.doc?'退货上架流水':items.size?'仅原发货单':'待补退货单';
        basis=returnLevel+' · '+basis;
      }
    }
    const products=[...items],productText=products.map(([s,n])=>n===null?s:s+'×'+n).join('，');
    const sku=items.size===1&&!conflict?products[0][0]:pending;
    if(items.size>1)basis+='；多 SKU 整票计费';
    const context={platform:(ret&&claims.find(v=>v["平台"])?.["平台"])||inferred||r.label,channel,claims,returnLevel,products,productText,conflict:Boolean(conflict),evidence:basis};
    if(byQuantity&&!edit?.length&&!conflict&&products.length>1&&products.every(([,n])=>Number.isSafeInteger(n)&&n>0)
       &&(r.group==='Inbound Fees'||r.group==='Order Fees'||(ret&&returnLevel!=='仅原发货单'))){
      return splitQuantity(products,r.cents).map(p=>({...context,sku:p.sku,amount:p.amount,method:'按件数分摊',
        basis:'按关联件数 '+p.ratio+' 分摊 · '+basis}));
    }
    if(!edit?.length)return [{...context,sku,basis,method:sku===pending?'待分摊':raw.size?'账单直接归属':'单据关联归属',amount:r.cents}];
    const parts=edit.map(p=>({...context,...p,method:p.basis.startsWith('按关联件数 ')?'按件数分摊':'人工凭据分摊'})),rest=r.cents-parts.reduce((n,p)=>n+p.amount,0);
    if(rest)parts.push({...context,sku:pending,method:'待分摊',amount:rest,basis:'尚未分摊的余额'});
    return parts;
  }
  function allocations(rows){
    const result=new Map();
    for(const [keys,cur,amt] of rows){
      const key=JSON.stringify(keys);
      if(!result.has(key))result.set(key,{keys,amounts:new Map()});
      const values=result.get(key).amounts;values.set(cur,(values.get(cur)||0)+amt);
    }
    return [...result.values()];
  }
  function shipment(stock){
    const flow=(stock['流水']||[]).filter(r=>r['操作']==='出库单签出');
    const docs=new Set(flow.map(r=>r['单号']));
    const sent=(stock['业务']||[]).filter(r=>r['操作']==='出库单签出'&&r['数量']>0);
    const issues=(stock['单据']||[]).filter(r=>r['操作']==='出库单签出'&&r['状态']!=='数量一致');
    const available=new Set(sent.map(r=>r['单号']));
    for(const row of issues)available.delete(row['单号']);
    return [...docs].filter(id=>available.has(id)).length+' / '+docs.size+' 单 · '+(-flow.reduce((a,r)=>a+r['变动量'],0))+' 件签出';
  }
  return {index,rowId,resolve,splitQuantity,allocations,shipment,pending};
})();
