'use strict';
function createStockInsights() {
  const el = id => document.getElementById(id);
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const fmt = n => n.toLocaleString('zh-CN', {maximumFractionDigits:2});
  const name = v => String(v ?? '').trim() || '未标注';
  const sum = (rows, field) => rows.reduce((n,r) => n + (Number(r[field]) || 0), 0);
  const cmp = (a,b) => a.localeCompare(b,'zh-CN',{numeric:true});
  const colors = ['#243f62','#7662b1','#366ed6','#a86229'];
  const labels = ['期末在仓','入库','订单发货','退货'];
  const themes = ['业务对比','库存结构','订单与退货','核对差异'];
  const empty = '<p class="chart-empty">所选范围无记录。</p>';
  let model, theme=0, heatMetric=2;

  function buckets(rows, field) {
    const map = new Map();
    for (const row of rows) {
      const key = name(row[field]);
      if (!map.has(key)) map.set(key,[]);
      map.get(key).push(row);
    }
    return map;
  }
  function grouped(rows, key, field) {
    return [...buckets(rows,key)].map(([label,items]) => [label,sum(items,field)])
      .sort((a,b) => Math.abs(b[1])-Math.abs(a[1]) || cmp(a[0],b[0]));
  }
  function panel(title,note,body,wide=false) {
    return '<section class="analysis-panel'+(wide?' wide':'')+'"><h3>'+title+'</h3><p class="caption">'+
      note+'</p>'+body+'</section>';
  }
  function table(head,rows,klass='') {
    if (!rows.length) return empty;
    return '<div class="chart-scroll" tabindex="0"><table class="chart-table '+klass+'"><thead><tr>'+
      head.map(k=>'<th scope="col">'+esc(k)+'</th>').join('')+'</tr></thead><tbody>'+
      rows.map(([label,...cells])=>'<tr><th scope="row">'+esc(label)+'</th>'+cells.map(cell=>'<td>'+cell+'</td>').join('')+'</tr>').join('')+
      '</tbody></table></div>';
  }
  function bar(value, max, color, suffix='') {
    return '<div class="cell-bar"><i aria-hidden="true" style="width:'+100*Math.abs(value)/max+'%;background:'+color+
      '"></i><b>'+fmt(value)+suffix+'</b></div>';
  }
  function ranking(rows,key,field,unit,color) {
    const items=grouped(rows,key,field);
    const max=Math.max(1,Math.abs(items[0]?.[1] || 0));
    return table([key,unit],items.map(([label,n])=>[label,bar(n,max,color)]));
  }
  function compare(groups) {
    const totals=new Map();
    groups.slice(1).forEach((rows,i)=>{
      for (const [sku,n] of grouped(rows,'SKU','数量')) {
        if (!totals.has(sku)) totals.set(sku,[0,0,0]);
        totals.get(sku)[i]=n;
      }
    });
    const items=[...totals].sort((a,b)=>b[1][1]-a[1][1] || cmp(a[0],b[0]));
    const max=items.reduce((m,[,v])=>Math.max(m,...v.map(Math.abs)),1);
    return table(['SKU',...labels.slice(1)],items.map(([sku,v])=>[sku,...v.map((n,i)=>bar(n,max,colors[i+1]))]));
  }
  function heatmap(rows) {
    const warehouses=[...buckets(rows,'物理仓').keys()].sort(cmp);
    const items=[...buckets(rows,'SKU')].map(([sku,items])=>[sku,new Map(grouped(items,'物理仓','数量')),sum(items,'数量')])
      .sort((a,b)=>b[2]-a[2] || cmp(a[0],b[0]));
    let max=1;
    for (const [,cells] of items) for (const n of cells.values()) max=Math.max(max,Math.abs(n));
    return table(['SKU',...warehouses],items.map(([sku,cells])=>[sku,...warehouses.map(w=>{
      if (!cells.has(w)) return '<span class="no-cell">—</span>';
      const n=cells.get(w);
      return '<span class="heat-cell" style="background:rgba(54,110,214,'+(.045+.38*Math.abs(n)/max)+')">'+fmt(n)+'</span>';
    })]),'matrix');
  }
  function stockQuality(balances) {
    const items=[...buckets(balances,'SKU')].map(([sku,rows])=>[sku,sum(rows,'期末良品'),sum(rows,'期末不良')])
      .sort((a,b)=>b[1]+b[2]-a[1]-a[2] || cmp(a[0],b[0]));
    return table(['SKU','良品','不良品','不良占比'],items.map(([sku,good,bad])=>[sku,fmt(good),fmt(bad),
      good>=0 && bad>=0 && good+bad>0 ? bar(100*bad/(good+bad),100,colors[3],'%') : '—']));
  }
  function qualityShare(balances) {
    const good=sum(balances,'期末良品'), bad=sum(balances,'期末不良'), all=good+bad;
    if (!all || good<0 || bad<0) return '<p class="chart-empty">没有可计算占比的期末库存。</p>';
    const share=100*good/all;
    return '<div class="quality-share"><div class="quality-ring" style="--good:'+share+'%"><div><b>'+fmt(all)+
      '</b><small>期末件数</small></div></div><div><p><i class="dot"></i>良品　'+fmt(good)+' 件 · '+fmt(share)+
      '%</p><p><i class="dot warn"></i>不良品　'+fmt(bad)+' 件 · '+fmt(100*bad/all)+'%</p></div></div>';
  }
  function concentration(rows) {
    const items=grouped(rows,'SKU','数量').filter(([,n])=>n>0);
    if(!items.length) return empty;
    const total=items.reduce((n,item)=>n+item[1],0);
    let cumulative=0;
    const shares=items.map(([sku,qty])=>[sku,100*(cumulative+=qty)/total]);
    const threshold=shares.findIndex(([,share])=>share>=80)+1;
    const x=i=>46+500*(i+1)/shares.length;
    const y=share=>124-share;
    const line='46,124 '+shares.map(([,share],i)=>x(i)+','+y(share)).join(' ');
    const summary='前 '+threshold+' 个 SKU 占发货量的 '+fmt(shares[threshold-1][1])+'%';
    return '<p class="curve-summary">'+summary+'</p><svg class="curve" viewBox="0 0 580 154" role="img" aria-label="'+summary+'">'+
      [0,50,100].map(n=>'<line x1="46" x2="546" y1="'+y(n)+'" y2="'+y(n)+'"/><text x="38" y="'+(y(n)+4)+'" text-anchor="end">'+n+'%</text>').join('')+
      '<polygon points="'+line+' 546,124" fill="#dbe7fb"/><polyline points="'+line+'" fill="none" stroke="#366ed6" stroke-width="3"/>'+
      shares.map(([sku,share],i)=>'<circle cx="'+x(i)+'" cy="'+y(share)+'" r="3" fill="#366ed6"><title>'+esc(sku)+' · 累计 '+fmt(share)+'%</title></circle>').join('')+
      '<text x="46" y="148">0</text><text x="546" y="148" text-anchor="end">'+items.length+' 个 SKU</text></svg>'+
      '<details><summary>查看累计占比明细</summary>'+table(['SKU','发货件数','累计占比'],shares.map(([sku,share],i)=>[sku,fmt(items[i][1]),fmt(share)+'%']))+'</details>';
  }
  function movements(moves) {
    const items=grouped(moves,'操作','变动量');
    const max=Math.max(1,Math.abs(items[0]?.[1] || 0));
    return table(['操作','净变动（件）'],items.map(([key,n])=>[key,
      '<div class="signed"><i style="'+(n<0?'right':'left')+':50%;width:'+50*Math.abs(n)/max+'%;background:'+
      (n<0?colors[3]:colors[2])+'"></i><b>'+(n>0?'+':'')+fmt(n)+'</b></div>']));
  }
  function orderSize(rows) {
    const orders=new Map();
    for (const row of rows) {
      if (!row.单号) continue;
      orders.set(row.单号,(orders.get(row.单号)||0)+Number(row.数量));
    }
    const bands=[0,0,0,0];
    for (const n of orders.values()) if(n>0) bands[n===1?0:n===2?1:n<=5?2:3]++;
    if (!orders.size) return empty;
    const max=Math.max(1,...bands);
    return table(['每单件数','订单数'],['1 件','2 件','3–5 件','6 件及以上'].map((s,i)=>[s,bar(bands[i],max,colors[2])]));
  }
  function exceptions(checks) {
    const items=[...buckets(checks.filter(r=>r.状态!=='数量一致'),'SKU')].map(([sku,rows])=>
      [sku,rows.length,rows.reduce((n,r)=>n+Math.abs(Number(r.业务减动态)||0),0)])
      .sort((a,b)=>b[2]-a[2] || b[1]-a[1] || cmp(a[0],b[0]));
    if(!items.length && checks.length) return '<p class="chart-empty">所选范围内的单据数量均一致。</p>';
    return table(['SKU','待核组数','绝对差异（件）'],items.map(([s,count,n])=>[s,fmt(count),bar(n,Math.max(1,items[0][2]),colors[3])]));
  }
  const countStatus=(rows,field)=>[...buckets(rows,field)].map(([key,v])=>({[field]:key,组数:v.length}));
  function draw() {
    if (!model) return;
    const sku=el('analysisSku').value;
    const filter=rows=>sku ? rows.filter(r=>name(r.SKU)===sku) : rows;
    const groups=model.groups.map(filter);
    const balance=filter(model.balances),moves=filter(model.moves),checks=filter(model.checks);
    const complete=!model.pending && balance.length>0 && balance.every(r=>r.期末良品!=null && r.期末不良!=null);
    const missing=balance.length || model.pending ? '<p class="chart-empty">期末实存待补，无法计算所选范围的库存结构。</p>' : empty;
    let html='';
    if(theme===0) {
      html+=panel('同一 SKU 的三类业务量','按件比较，三列使用相同比例尺。',compare(groups),true);
      const selector='<div class="chart-switch" role="group" aria-label="热力图指标">'+labels.map((s,i)=>
        '<button type="button" data-heat="'+i+'" aria-pressed="'+(heatMetric===i)+'">'+s+'</button>').join('')+'</div>';
      const stockRows=complete ? balance.map(r=>({...r,数量:Number(r.期末良品)+Number(r.期末不良)})) : [];
      html+=panel('SKU × 物理仓热力图','颜色越深，件数绝对值越大。横线表示无记录。',selector+
        (heatMetric===0 && !complete ? missing : heatmap(heatMetric===0 ? stockRows : groups[heatMetric])),true);
      html+=panel('各海柜入库件数','按入库单实际上架数量汇总。',ranking(groups[1],'海柜号','数量','上架件数',colors[1]));
      html+=panel('发货用途','按订单分类展示销售、KOL、调拨及其他用途。',ranking(groups[2],'分类','数量','发货件数',colors[2]));
    } else if(theme===1) {
      html+=panel('期末库存品质占比','汇总所选仓库与 SKU 的期末实存。',complete?qualityShare(balance):missing,true);
      html+=panel('期末良品与不良品','不良占比按该 SKU 的期末总件数计算。',complete?stockQuality(balance):missing);
      html+=panel('库存流水净变动','以零线为界，右侧为净增加，左侧为净减少。',movements(moves));
      const knownOpening=balance.length && balance.every(r=>r.期初良品!=null && r.期初不良!=null);
      const period=[['期初',knownOpening?sum(balance,'期初良品')+sum(balance,'期初不良'):null],
        ['本月净变动',moves.length || balance.length?sum(moves,'变动量'):null],
        ['期末',complete?sum(balance,'期末良品')+sum(balance,'期末不良'):null]];
      const max=Math.max(1,...period.map(([,n])=>Math.abs(n||0)));
      html+=panel('期初、变动与期末','期初来源含倒推时，以期末实存减当月流水计算。',table(['阶段','件数'],period.map(([s,n],i)=>
        [s,n===null?'待补':bar(n,max,colors[i])])));
      html+=panel('仓库库存变动','每个仓分别显示流水增加量、减少量和净额。',table(['物理仓','增加','减少','净额'],
        [...buckets(moves,'物理仓')].sort((a,b)=>cmp(a[0],b[0])).map(([w,rows])=>{
          let plus=0,minus=0;
          for(const row of rows){const n=Number(row.变动量)||0;if(n>0)plus+=n;else minus+=n;}
          return [w,'+'+fmt(plus),fmt(minus),fmt(plus+minus)];
        })));
    } else if(theme===2) {
      html+=panel('SKU 发货集中度','按发货件数从高到低排列，曲线显示累计占比。',concentration(groups[2]),true);
      html+=panel('各平台发货','按平台统计实发件数、去重订单数及平均每单件数。',table(['平台','发货件数','订单数','件 / 单'],
        [...buckets(groups[2],'平台')].map(([p,rows])=>[p,sum(rows,'数量'),new Set(rows.map(r=>r.单号).filter(Boolean)).size])
          .sort((a,b)=>b[1]-a[1]).map(([p,n,c])=>[p,fmt(n),fmt(c),c?fmt(n/c):'—'])));
      html+=panel('订单件数分布','同一单号合并计数，件数随当前仓库与 SKU 筛选。',orderSize(groups[2]));
      html+=panel('退货上架类型','按本月实际上架件数汇总客户退货、KOL 退货等类型。',ranking(groups[3],'分类','数量','上架件数',colors[3]));
      html+=panel('退货收货仓','按实际收货的物理仓统计上架件数。',ranking(groups[3],'物理仓','数量','上架件数',colors[3]));
    } else {
      html+=panel('单据核对状态','每组由操作、单号、仓库和 SKU 确定。',ranking(countStatus(checks,'状态'),'状态','组数','组数',colors[2]));
      html+=panel('待核 SKU 排名','逐核对组取数量差绝对值后相加，避免正负抵消。',exceptions(checks));
      html+=panel('各仓待核组数','统计数量差、单边记录等需要复核的组。',ranking(countStatus(checks.filter(r=>r.状态!=='数量一致'),'物理仓'),'物理仓','组数','待核组数',colors[3]));
      html+=panel('仓库与 SKU 余额核对','按余额底表的核对状态统计仓库与 SKU 组合数。',ranking(countStatus(balance,'状态'),'状态','组数','组合数',colors[1]));
    }
    el('analysisCharts').innerHTML=html;
    for(const btn of el('analysisNav').children)btn.setAttribute('aria-pressed',String(Number(btn.dataset.theme)===theme));
  }
  el('analysisNav').innerHTML=themes.map((t,i)=>'<button type="button" data-theme="'+i+'">'+t+'</button>').join('');
  el('analysisNav').onclick=e=>{const b=e.target.closest('[data-theme]');if(b){theme=Number(b.dataset.theme);draw();}};
  el('analysisCharts').onclick=e=>{
    const b=e.target.closest('[data-heat]');
    if(b){heatMetric=Number(b.dataset.heat);draw();el('analysisCharts').querySelector('[data-heat][aria-pressed=true]').focus();}
  };
  el('analysisSku').onchange=draw;
  return {
    update(next) {
      model=next;
      const keys=new Set();
      for(const rows of [...model.groups,model.balances,model.moves,model.checks])for(const row of rows)keys.add(name(row.SKU));
      el('analysisSku').replaceChildren(new Option('全部 SKU',''),...[...keys].sort(cmp).map(s=>new Option(s,s)));
      el('analysisSku').value='';
      draw();
    },
    selectSku(sku) {el('analysisSku').value=sku??'';draw();}
  };
}
