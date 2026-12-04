'use strict';
function renderTikTokView(host, data) {
  const node=(tag, value, cls)=>{
    const el=document.createElement(tag);
    if(value!=null)el.textContent=value;
    if(cls)el.className=cls;
    return el;
  };
  function table(headers, rows, select, total) {
    const wrap=node('div',null,'tk-scroll'), grid=node('table'), head=grid.createTHead().insertRow();
    for(const h of headers)head.append(node('th',h));
    const body=grid.createTBody();
    function line(row, callback, group) {
      const tr=group.insertRow();
      row.forEach((v,i)=>{
        const td=tr.insertCell();
        if(i===0 && callback){
          const b=node('button',v??'空白','tk-key');b.type='button';b.onclick=callback;td.append(b);
        }else td.textContent=v??'—';
      });
      if(callback)tr.ondblclick=callback;
    }
    rows.forEach((r,i)=>line(r,select && (()=>select(i)),body));
    if(total)line(total,select && (()=>select(-1)),grid.createTFoot());
    wrap.append(grid);return wrap;
  }
  const titles={'订单明细透视底表':'订单明细','结算单透视底表':'结算单','平台付款透视底表':'平台付款','付款核对':'付款差额','售后核对':'已匹配本期结算的售后'};
  const title=v=>titles[v.source]||v.source.replace(/透视底表$|查询底表$|底表$/,'');
  const choices=(label,items,initial,change)=>{
    const wrap=node('label',label),sel=node('select');sel.setAttribute('aria-label',label);
    for(const [val,txt] of items){const opt=node('option',txt);opt.value=val;sel.append(opt);}
    sel.value=initial;sel.onchange=()=>change(sel.value);
    wrap.append(sel);return wrap;
  };
  function rowsView(parent,headers,rows){
    let page=0;
    function draw(){
      parent.replaceChildren();const count=Math.max(1,Math.ceil(rows.length/60));
      const bar=node('div',null,'tk-tools');bar.append(node('small',rows.length+' 行 · '+(page+1)+' / '+count+' 页'));
      if(count>1)for(const [label,step] of [['上一页',-1],['下一页',1]]){
        const b=node('button',label);b.disabled=page+step<0||page+step>=count;b.onclick=()=>{page+=step;draw();};bar.append(b);
      }
      parent.append(bar,table(headers,rows.slice(page*60,page*60+60)));
    }
    draw();
  }
  function section(v){
    const card=node('article',null,'tk-card'),bar=node('div',null,'tk-tools');
    const output=node('div'),detail=node('div',null,'tk-drill'), selected=new Map();
    card.append(node('h3',title(v)),bar,output,detail);
    const dims=v.dims.map(k=>v.headers.indexOf(k)), vals=v.measures.map(k=>v.headers.indexOf(k));
    for(const k of new Set([...Object.keys(v.filters),...v.dims])){
      const i=v.headers.indexOf(k), options=[...new Set(v.rows.map(r=>String(r[i]??'')))].sort();
      // Prefix option keys so an empty field value can be filtered independently.
      const preset=v.filters[k]==null?'':'='+v.filters[k];
      selected.set(i,preset);
      bar.append(choices(k,[['','全部'],...options.map(x=>['='+x,x||'空白'])],preset,value=>{selected.set(i,value);draw();}));
    }
    const search=node('input');search.type='search';search.placeholder='搜索单号、SKU 或源行';search.setAttribute('aria-label',search.placeholder);search.oninput=draw;bar.append(search);
    function draw(){
      output.replaceChildren();detail.replaceChildren();
      const query=search.value.trim().toLowerCase();
      const groups=new Map(),totals=vals.map(()=>0),matches=[];
      for(const r of v.rows){
        if([...selected].some(([i,val])=>val && '='+String(r[i]??'')!==val))continue;
        if(query && !r.some(x=>String(x??'').toLowerCase().includes(query)))continue;
        matches.push(r);
        const label=dims.map(i=>r[i]), key=JSON.stringify(label);
        if(!groups.has(key))groups.set(key,{label,sums:vals.map(()=>0),rows:[]});
        const g=groups.get(key);g.rows.push(r);
        vals.forEach((i,j)=>{const cents=Math.round(Number(r[i]??0)*100);g.sums[j]+=cents;totals[j]+=cents;});
      }
      function pretty(sums){return sums.map((x,i)=>(x/100).toLocaleString('zh-CN',{minimumFractionDigits:v.integers.includes(v.measures[i])?0:2,maximumFractionDigits:2}));}
      const list=[...groups.values()].sort((a,b)=>String(a.label).localeCompare(String(b.label),'zh-CN',{numeric:true}));
      if(!list.length){output.append(node('p',v.rows.length?'当前筛选没有匹配记录。':'本期底表没有记录。'));return;}
      output.append(table([...v.dims,...v.measures],list.map(g=>[...g.label,...pretty(g.sums)]),i=>{
        detail.replaceChildren();const close=node('button','收起明细'),body=node('div');
        close.onclick=()=>detail.replaceChildren();detail.append(node('h4',v.source+' · '+(i<0?'全部匹配记录':list[i].label.join(' / '))),close,body);
        rowsView(body,v.headers,i<0?matches:list[i].rows);
      },v.grand?['总计',...v.dims.slice(1).map(()=>''),...pretty(totals)]:null));
    }
    draw();return card;
  }
  host.replaceChildren();
  const nav=node('div',null,'tk-tabs'),panel=node('div');host.append(node('p',data.month+' · '+data.currency+' · '+data.views.length+' 张透视表'),nav,panel);
  const tabs=['透视汇总','全部底表','操作步骤','待解决问题','已核实项目'];
  function show(tab){
    panel.replaceChildren();
    for(const b of nav.children)b.setAttribute('aria-pressed',String(b.textContent===tab));
    if(tab===tabs[0]){for(const v of data.views.filter(v=>v.main))panel.append(section(v));return;}
    if(tab===tabs[1]){
      const area=node('div');const draw=i=>area.replaceChildren(section(data.views[i]));
      panel.append(choices('查询底表',data.views.map((v,i)=>[String(i),title(v)+' · '+v.rows.length+' 行']),'0',draw),area);draw(0);return;
    }
    for(const [name,source] of (tab===tabs[2]?[['操作步骤',data.steps],['取数和计算',data.logic]]:[tab===tabs[4]?['已核实项目',data.verified]:['待解决问题',data.issues]])){
      const card=node('article',null,'tk-card'),body=node('div');
      card.append(node('h3',name),body);rowsView(body,source[0],source.slice(1));panel.append(card);
    }
  }
  for(const name of tabs){const b=node('button',name);b.onclick=()=>show(name);nav.append(b);}show(tabs[0]);
}
