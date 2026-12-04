'use strict';
const $=id=>document.getElementById(id);
const platforms={
  walmart:{title:'Walmart',hint:'每次处理一个付款日。选择同日的结算明细 CSV 和结算单 PDF，支持标准版及 v1；有上期退货运费结转时，补充上期 CSV。',required:[
    ['csv','本期结算明细 CSV（标准版 / v1）','.csv'],['pdf','本期结算单 PDF','.pdf']],optional:[
    ['prior','形成期初负余额的上期调整 CSV','.csv']]},
  amazon:{title:'Amazon',hint:'按交易 CSV 的入账日期确定月份，并核对 PDF 账期。',required:[
    ['csv','交易明细 CSV','.csv'],['pdf','汇总报告 PDF','.pdf']],optional:[
    ['sales','销售订单（用于核对 Vine）','.csv,.txt,.tsv,.xlsx'],['evidence','售后核对工作簿','.xlsx'],
    ['archive','跨月交易历史','.csv'],['rules','本地商品映射与核实规则','.json']]},
  tiktok:{title:'TikTok',hint:'按收入账单中的报告期间和结算日期确定月份。',required:[
    ['income','收入账单 income','.xlsx']],optional:[
    ['orders','全部订单','.csv,.xlsx,.tsv'],['returns','退货退款订单','.xlsx'],
    ['bank','网关或银行实收流水','.csv,.tsv,.xlsx'],['rules','本地商品映射与核实规则','.json']]}
};
const contents={
  walmart:[['按 SKU 汇总','按商品统计销量、含税收入、不含税净销售额、佣金、税额和平台打款。'],['调整与付款','保留退货运费的原始订单，核对备用金、跨期余额与结算单付款。']],
  amazon:[['结算与费用','按商品、SKU 和费用类别汇总交易。'],['Vine 与售后','添加销售订单后，可核对 Vine、退款、补发及组合拆件。']],
  tiktok:[['结算与 SKU 费用','按商品汇总核算件数、收入、费用和结算净额。'],['付款与实收','按付款 ID 核对平台打款。添加实收流水后可查看到账差额。']]
};
const results=new Map();
let mode='amazon',busy=false;
function showResult(){
  PivotEditor.clear($('result'));
  const item=results.get(mode);
  const visible=mode==='walmart'&&Boolean(item?.open);
  $('wmSummary').hidden=!visible;
  document.querySelector('.layout').hidden=visible;
  document.querySelector('.intro').hidden=visible;
  $('wmOpen').hidden=mode!=='walmart'||!item;
  if(visible)renderWalmartSummary(item);
  $('result').hidden=!item;$('guide').hidden=Boolean(item);
  if(item){
    $('resultText').textContent=item.description;
    PivotEditor.mount($('result'),item.blob,item.name);
    $('download').href=item.url;$('download').download=item.name;
  }else $('download').removeAttribute('href');
}
function resetResult(){
  const old=results.get(mode);
  if(old)URL.revokeObjectURL(old.url);
  results.delete(mode);showResult();
  $('status').textContent='';delete $('status').dataset.kind;
}
function updateReadiness(){
  const list=platforms[mode].required;
  const count=list.filter(([name])=>$(mode+'-'+name).files.length).length;
  $('fileCount').textContent='必选文件 '+count+' / '+list.length;
  $('run').disabled=busy||count<list.length;
}
function showPlatform(next){
  mode=next;const cfg=platforms[mode];
  for(const key of Object.keys(platforms)){
    const link=$(key+'Tab');
    if(key===mode)link.setAttribute('aria-current','page');
    else link.removeAttribute('aria-current');
  }
  for(const box of document.querySelectorAll('[data-platform]')){
    box.hidden=box.dataset.platform!==mode;
    for(const input of box.querySelectorAll('input'))input.disabled=box.hidden;
  }
  document.title='月结 · '+cfg.title+' 美国站';
  $('formTitle').textContent=cfg.title+' 月结';$('periodHint').textContent=cfg.hint;
  $('contents').replaceChildren();
  for(const [title,detail] of contents[mode]){
    const dt=document.createElement('dt'),dd=document.createElement('dd');
    dt.textContent=title;dd.textContent=detail;$('contents').append(dt,dd);
  }
  $('status').textContent='';delete $('status').dataset.kind;
  showResult();updateReadiness();
}
for(const [key,cfg] of Object.entries(platforms)){
  const box=document.createElement('div');box.dataset.platform=key;
  const more=document.createElement('details'),summary=document.createElement('summary');
  summary.textContent='补充核对资料（可选）';more.append(summary);
  for(const [i,list] of [cfg.required,cfg.optional].entries())for(const [name,label,accept] of list){
    const row=document.createElement('label'),input=document.createElement('input'),info=document.createElement('span');
    const caption=document.createElement('strong'),file=document.createElement('small'),action=document.createElement('span');
    row.className='file-choice';row.htmlFor=input.id=key+'-'+name;input.type='file';input.dataset.role=name;
    caption.textContent=label;caption.id=input.id+'-label';file.id=input.id+'-name';
    input.setAttribute('aria-labelledby',caption.id);input.setAttribute('aria-describedby',file.id);
    input.required=i===0;input.accept=accept;
    const formats=accept.split(',').map(v=>v.slice(1).toUpperCase()).join(' / ');
    file.textContent=formats;action.className='choose';action.textContent='选择文件';action.setAttribute('aria-hidden','true');
    input.onchange=()=>{
      const selected=input.files[0];row.classList.toggle('selected',Boolean(selected));file.textContent=selected?.name||formats;
      action.textContent=selected?'更换文件':'选择文件';resetResult();updateReadiness();
    };
    info.append(caption,file);row.append(info,action,input);(i?more:box).append(row);
  }
  if(key==='walmart'){
    const manual=document.createElement('details'),title=document.createElement('summary');
    title.textContent='手工填写 PDF 金额（自动识别失败时使用）';manual.append(title);
    for(const [id,label] of [['opening','期初余额'],['reserve','备用金'],['paid','结算单付款金额']]){
      const row=document.createElement('label'),input=document.createElement('input');
      row.className='statement-value';input.type='number';input.step='0.01';input.id='wm-'+id;
      input.oninput=resetResult;row.append(label+'（USD）',input);manual.append(row);
    }
    more.append(manual);
  }
  box.append(more);$('files').append(box);
}
const platformFromHash=()=>Object.hasOwn(platforms,location.hash.slice(1))?location.hash.slice(1):'amazon';
$('wmOpen').onclick=()=>{results.get('walmart').open=true;showResult();};
showPlatform(platformFromHash());
const scripts=new Map();
function loadScript(path){
  if(!scripts.has(path)){
    const ready=new Promise((resolve,reject)=>{
      const tag=document.createElement('script');tag.src=path;tag.onload=resolve;
      tag.onerror=()=>{tag.remove();reject(Error('计算组件加载失败，请检查网页文件或网络后重试。'));};
      document.head.append(tag);
    }).catch(error=>{scripts.delete(path);throw error;});
    scripts.set(path,ready);
  }
  return scripts.get(path);
}
async function workerMain(){
  const unpack=s=>typeof s==='string'?Uint8Array.from(atob(s),c=>c.charCodeAt(0)):s;
  self.onmessage=async({data})=>{
    try{
      const {assets,files,mode,ocr,manual}=data;
      self.fetch=async resource=>{
        const name=(typeof resource==='string'?resource:resource.url||resource.href).split('/').pop();
        if(!Object.hasOwn(assets,name))throw Error('计算组件缺失：'+name);
        return new Response(unpack(assets[name]),{headers:{'Content-Type':name.endsWith('.wasm')?'application/wasm':name.endsWith('.json')?'application/json':'application/octet-stream'}});
      };
      const py=await loadPyodide({indexURL:'https://local.invalid/engine/',fullStdLib:false});
      py.unpackArchive(unpack(assets['app.zip']),'zip',{extractDir:'/'});
      py.unpackArchive(unpack(assets.platform),'zip',{extractDir:'/platform'});
      const paths={};
      for(const [role,file] of Object.entries(files)){
        if(/[\\/:\x00]/.test(file.name)||file.name==='.'||file.name==='..')throw Error('请检查文件名');
        const dir='/job/input/'+role;py.FS.mkdirTree(dir);paths[role]=dir+'/'+file.name;
        py.FS.writeFile(paths[role],new Uint8Array(await file.arrayBuffer()));
      }
      postMessage({status:'正在核对结算明细并生成 Excel…'});
      py.globals.set('mode',mode);py.globals.set('files_json',JSON.stringify(paths));
      let pdfAmounts;
      if(mode==='walmart'){
        await py.runPythonAsync("import sys,json\nsys.path[:0]=['/platform','/app','/lib']\nfrom pathlib import Path\nfrom walmart import statement_image,generate\npaths={k:Path(v) for k,v in json.loads(files_json).items() }");
        let controls=manual;
        if(!controls){
          try{
            py.runPython("Path('/job/page.jpg').write_bytes(statement_image(paths['pdf']))");
            const jpeg=py.FS.readFile('/job/page.jpg');
            controls=await walmartAmounts(jpeg,ocr);
          }catch(e){console.warn(String(e));throw Error('未能识别结算单。请在补充核对资料中按 PDF 填写期初余额、备用金和付款金额，再生成。');}
        }
        pdfAmounts=controls;
        py.globals.set('controls_json',JSON.stringify({...controls,filters:data.filters}));
        await py.runPythonAsync("result=generate(paths,json.loads(controls_json),Path('/job'))");
      }else await py.runPythonAsync("import sys,json\nsys.path[:0]=['/platform','/app','/lib']\nfrom pathlib import Path\nfrom web_jobs import prepare_job,write_amazon,json_value\nresult=prepare_job(mode,json.loads(files_json))");
      let meta;
      if(mode==='amazon'){
        const data=JSON.parse(py.runPython("json.dumps(result,default=json_value,ensure_ascii=False)"));
        py.globals.set('layout_json',JSON.stringify(amazonLayout(data)));
        await py.runPythonAsync("dest=Path('/job')/('Amazon_US_'+result['month'][:7].replace('-','')+'_整理.xlsx')\nwrite_amazon(json.loads(layout_json),result,dest)");
        meta={month:data.month.slice(0,7),orderIds:[...new Set(data.rawRows.map(r=>r[data.fields.indexOf('order id')]).filter(Boolean).map(String))],file:py.runPython('str(dest)'),summary:data.month.slice(0,7)+' · '+data.rawRows.length+' 条结算明细',total:Number(data.totals[0]).toFixed(2),review:data.notes.filter(r=>['待核对','待补资料'].includes(r[0])).length};
      }else meta=JSON.parse(py.runPython("json.dumps(result,ensure_ascii=False)"));
      const bytes=py.FS.readFile(meta.file);postMessage({report:meta.report,pdfAmounts,month:meta.month,orderIds:meta.orderIds,name:meta.file.split('/').pop(),summary:meta.summary,total:meta.total,review:meta.review,bytes},[bytes.buffer]);
    }catch(e){const lines=String(e.message||e).trim().split('\n');postMessage({error:lines.at(-1)||'生成失败'});}
  };
}
async function buildMonthly(event,filters=null){
  event?.preventDefault();if(busy||!$('monthly').reportValidity())return;
  const previous=results.get(mode);
  busy=true;
  if(!filters)resetResult();
  else $('wmExportStatus').textContent='正在导出当前筛选…';
  $('monthly').setAttribute('aria-busy','true');document.querySelector('.month-shell nav').inert=true;
  const files=Object.fromEntries([...document.querySelectorAll('[data-platform="'+mode+'"] input[type=file]')].filter(i=>i.files.length).map(i=>[i.dataset.role,i.files[0]]));
  const controls=[...document.querySelectorAll('input:not(:disabled), button, #wmSummary select')];controls.forEach(e=>e.disabled=true);
  $('status').textContent='正在启动本地计算组件…';
  let worker,url;
  try{
    let manual=filters?previous.pdfAmounts:null,ocr=null;
    if(mode==='walmart'&&!manual){
      const entries=['opening','reserve','paid'].map(k=>[k,$('wm-'+k).value]);
      if(entries.some(([,v])=>v!=='')){
        if(entries.some(([,v])=>v===''))throw Error('手工核对时请填齐三个金额，零金额请填 0。');
        manual=Object.fromEntries(entries);
      }else ocr=await walmartOcrAssets();
    }
    const dependencies=['app-data.js?v=walmart-summary-1'];
    if(mode==='amazon')dependencies.push('amazon-layout.js');
    const engine=globalThis.gcAssets?Promise.resolve():canLoadParts()?prepareParts():loadScript('../app/browser/engine-data.js?v=wps-cache-1');
    progressListener=message=>{$('status').textContent=message;};
    if(partsMessage)progressListener(partsMessage);
    try{await Promise.all([engine,...dependencies.map(loadScript)]);}finally{progressListener=null;}
    $('status').textContent='计算组件已加载，正在启动本地计算…';
    const assets={...globalThis.gcAssets,platform:globalThis.platformArchive};
    const decode=k=>new TextDecoder().decode(typeof assets[k]==='string'?Uint8Array.from(atob(assets[k]),c=>c.charCodeAt(0)):assets[k]);
    const code=[ocr?ocr.source:'', '\n',mode==='walmart'?walmartAmounts.toString():'','\n',decode('pyodide.asm.js'),decode('pyodide.js'),mode==='amazon'?amazonLayout.toString():'','('+workerMain.toString()+')();'];
    delete assets['pyodide.asm.js'];delete assets['pyodide.js'];
    url=URL.createObjectURL(new Blob(code,{type:'text/javascript'}));worker=new Worker(url);
    const res=await new Promise((resolve,reject)=>{
      worker.onerror=e=>reject(Error(e.message||'计算组件无法启动'));
      worker.onmessage=({data})=>{if(data.status)$('status').textContent=data.status;else if(data.error)reject(Error(data.error));else resolve(data);};
      worker.postMessage({assets,files,mode,manual,filters,ocr:ocr?{wasm:ocr.wasm,english:ocr.english}:null});
    });
    const blob=new Blob([res.bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    const downloadURL=URL.createObjectURL(blob);
    if(filters)URL.revokeObjectURL(previous.url);
    results.set(mode,{report:res.report,pdfAmounts:res.pdfAmounts,filters:res.report?.selected.slice(),open:mode==='walmart',blob,url:downloadURL,name:res.name,description:res.summary+' · 结算净额 '+res.total+' · 核对记录 '+res.review+' 条'});
    showResult();
    if(mode==='walmart'){$('status').textContent='生成完成，可下载 Excel 查看透视表与打款核对。';if(filters)$('download').click();else $('wmSummary').scrollIntoView({block:'start'});return;}
    const stored=await MonthBook.put(mode,res.month,{description:res.summary+' · 净额 '+res.total,orders:res.orderIds});
    $('status').textContent=stored?'生成完成。本月订单可在「库存核对」查看谷仓出库依据。':'生成完成。浏览器未能保存本次月结记录，请下载 Excel。';
  }catch(e){if(filters)$('wmExportStatus').textContent='导出失败：'+e.message;$('status').dataset.kind='error';$('status').textContent='无法生成：'+e.message;}
  finally{
    if(worker)worker.terminate();if(url)URL.revokeObjectURL(url);
    busy=false;$('monthly').removeAttribute('aria-busy');document.querySelector('.month-shell nav').inert=false;
    controls.forEach(e=>e.disabled=false);updateReadiness();
    if(platformFromHash()!==mode)showPlatform(platformFromHash());
  }
}
$('monthly').onsubmit=buildMonthly;
addEventListener('hashchange',()=>{if(!busy&&platformFromHash()!==mode)showPlatform(platformFromHash());});
