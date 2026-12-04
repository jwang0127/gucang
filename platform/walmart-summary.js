'use strict';

function renderWalmartSummary(item) {
  const root = document.getElementById('wmSummary');
  root.replaceChildren();
  const report = item.report;
  const money = new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
  const elem = (tag,text) => {
    const node = document.createElement(tag);
    if(text !== undefined) node.textContent = text;
    return node;
  };
  const head = elem('header');
  const title = elem('div');
  title.append(elem('h1','汇总'),elem('p',item.description));
  const actions = elem('div');
  const back = elem('button','返回导入资料');
  back.type='button';
  back.onclick=()=>{item.open=false;showResult();document.getElementById('run').focus();};
  const download = elem('button','下载 Excel');
  download.type='button';download.className='primary';
  download.onclick=async()=>{
    if(busy)return;
    if(item.filters.some((v,i)=>v!==report.selected[i])){
      await buildMonthly(null,item.filters.slice());
    }else document.getElementById('download').click();
  };
  actions.append(back,download);head.append(title,actions);root.append(head);
  for(const [index,table] of report.tables.entries()){
    const box=elem('section'),label=elem('label','Transaction Type '),select=elem('select');
    label.className='wm-filter';select.setAttribute('aria-label',(index?'调整说明':'SKU 汇总')+'交易类型');
    for(const type of report.options)select.add(new Option(type,type));
    select.value=item.filters[index];label.append(select);box.append(label);
    const grid=elem('div');grid.className='wm-grid';
    const sheet=elem('table');sheet.setAttribute('aria-label',index?'按 SKU 和调整说明汇总':'按 SKU 汇总');
    const thead=sheet.createTHead();
    if(!index){
      const tr=thead.insertRow();tr.className='wm-captions';
      for(const caption of report.captions)tr.append(elem('td',caption));
    }
    const tr=thead.insertRow();
    for(const [col,name] of table.headers.entries()){
      const th=elem('th',name);th.scope='col';
      if(col===(index?6:5))th.className='wm-green';tr.append(th);
    }
    const body=sheet.createTBody(),foot=sheet.createTFoot(),dims=index?2:1;
    function draw(){
      item.filters[index]=select.value;
      const view=table.views[select.value];body.replaceChildren();foot.replaceChildren();
      function line(target,row){
        const tr=target.insertRow();
        for(const [i,v] of row.entries()){
          const num=i>=dims;
          const text=v==null?'':!num?String(v):i===dims?String(v):v===0?'–':money.format(v);
          const cell=elem('td',text);
          if(num)cell.className='wm-num';
          if(target===foot&&i===(index?6:5))cell.classList.add('wm-green');
          tr.append(cell);
        }
      }
      for(const row of view.rows)line(body,row);
      line(foot,view.total);
    }
    draw();select.onchange=draw;
    grid.append(sheet);box.append(grid);root.append(box);
  }
  if(report.note)root.append(elem('p',report.note));
  const status=elem('p');status.id='wmExportStatus';status.setAttribute('role','status');root.append(status);
}

