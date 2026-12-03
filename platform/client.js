'use strict';
const $=id=>document.getElementById(id);
const platforms={
  amazon:{title:'Amazon',hint:'按交易 CSV 的入账日期确定月份，并核对 PDF 账期。',required:[
    ['csv','交易明细 CSV','.csv'],['pdf','汇总报告 PDF','.pdf']],optional:[
    ['sales','销售订单（用于核对 Vine）','.csv,.txt,.tsv,.xlsx'],['evidence','售后核对工作簿','.xlsx'],
    ['archive','跨月交易历史','.csv'],['rules','本地商品映射与核实规则','.json']]},
  tiktok:{title:'TikTok',hint:'按收入账单中的报告期间和结算日期确定月份。',required:[
    ['income','收入账单 income','.xlsx']],optional:[
    ['orders','全部订单','.csv,.xlsx,.tsv'],['returns','退货退款订单','.xlsx'],
    ['bank','网关或银行实收流水','.csv,.tsv,.xlsx'],['rules','本地商品映射与核实规则','.json']]}
};
let mode='amazon',downloadURL;
function showPlatform(next){
  mode=next;const cfg=platforms[mode];
  for(const key of Object.keys(platforms)) $(key+'Tab').setAttribute('aria-pressed',String(key===mode));
  for(const box of document.querySelectorAll('[data-platform]')){
    box.hidden=box.dataset.platform!==mode;
    for(const input of box.querySelectorAll('input'))input.disabled=box.hidden;
  }
  $('formTitle').textContent=cfg.title+' 结算资料';$('periodHint').textContent=cfg.hint;
  clearResult();
}
function clearResult(){
  if(downloadURL)URL.revokeObjectURL(downloadURL);downloadURL=null;
  $('result').hidden=true;$('download').removeAttribute('href');$('status').textContent='';$('status').className='';
}
for(const [key,cfg] of Object.entries(platforms)){
  const box=document.createElement('div');box.dataset.platform=key;
  const more=document.createElement('details'),summary=document.createElement('summary');
  summary.textContent='补充核对资料（可选）';more.append(summary);
  for(const [i,list] of [cfg.required,cfg.optional].entries())for(const [name,label,accept] of list){
    const row=document.createElement('div'),input=document.createElement('input'),caption=document.createElement('label');
    row.className='field';input.type='file';input.id=key+'-'+name;input.dataset.role=name;input.required=i===0;
    input.accept=accept;input.onchange=clearResult;caption.htmlFor=input.id;caption.textContent=label;
    row.append(caption,input);(i?more:box).append(row);
  }
  box.append(more);$('files').append(box);$(key+'Tab').onclick=()=>{location.hash=key;showPlatform(key);};
}
showPlatform(location.hash==='#tiktok'?'tiktok':'amazon');
async function workerMain(){
  const unpack=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
  self.onmessage=async({data})=>{
    try{
      const {assets,files,mode}=data;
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
      await py.runPythonAsync("import sys,json\nsys.path[:0]=['/platform','/lib']\nfrom pathlib import Path\nfrom web_jobs import prepare_job,write_amazon,json_value\nresult=prepare_job(mode,json.loads(files_json))");
      let meta;
      if(mode==='amazon'){
        const data=JSON.parse(py.runPython("json.dumps(result,default=json_value,ensure_ascii=False)"));
        py.globals.set('layout_json',JSON.stringify(amazonLayout(data)));
        await py.runPythonAsync("dest=Path('/job')/('Amazon_US_'+result['month'][:7].replace('-','')+'_整理.xlsx')\nwrite_amazon(json.loads(layout_json),result,dest)");
        meta={file:py.runPython('str(dest)'),summary:data.month.slice(0,7)+' · '+data.rawRows.length+' 条结算明细',total:Number(data.totals[0]).toFixed(2),review:data.notes.filter(r=>['待核对','待补资料'].includes(r[0])).length};
      }else meta=JSON.parse(py.runPython("json.dumps(result,ensure_ascii=False)"));
      const bytes=py.FS.readFile(meta.file);postMessage({name:meta.file.split('/').pop(),summary:meta.summary,total:meta.total,review:meta.review,bytes},[bytes.buffer]);
    }catch(e){const lines=String(e.message||e).trim().split('\n');postMessage({error:lines.at(-1)||'生成失败'});}
  };
}
$('monthly').onsubmit=async event=>{
  event.preventDefault();clearResult();
  const files=Object.fromEntries([...document.querySelectorAll('[data-platform="'+mode+'"] input')].filter(i=>i.files.length).map(i=>[i.dataset.role,i.files[0]]));
  const controls=[...document.querySelectorAll('input:not(:disabled), button')];controls.forEach(e=>e.disabled=true);
  $('status').textContent='正在启动本地计算组件…';
  let worker,url;
  try{
    const assets={...globalThis.gcAssets,platform:globalThis.platformArchive};
    const decode=k=>new TextDecoder().decode(Uint8Array.from(atob(assets[k]),c=>c.charCodeAt(0)));
    const code=[decode('pyodide.asm.js'),decode('pyodide.js'),amazonLayout.toString(),'('+workerMain.toString()+')();'];
    delete assets['pyodide.asm.js'];delete assets['pyodide.js'];
    url=URL.createObjectURL(new Blob(code,{type:'text/javascript'}));worker=new Worker(url);
    const res=await new Promise((resolve,reject)=>{
      worker.onerror=e=>reject(Error(e.message||'计算组件无法启动'));
      worker.onmessage=({data})=>{if(data.status)$('status').textContent=data.status;else if(data.error)reject(Error(data.error));else resolve(data);};
      worker.postMessage({assets,files,mode});
    });
    downloadURL=URL.createObjectURL(new Blob([res.bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    $('download').href=downloadURL;$('download').download=res.name;
    $('resultText').textContent=res.summary+' · 结算净额 '+res.total+' · 核对记录 '+res.review+' 条';
    $('result').hidden=false;$('status').textContent='';
  }catch(e){$('status').className='error';$('status').textContent='无法生成：'+e.message;}
  finally{if(worker)worker.terminate();if(url)URL.revokeObjectURL(url);controls.forEach(e=>e.disabled=false);}
};


addEventListener('hashchange',()=>{const next=location.hash==='#tiktok'?'tiktok':'amazon';if(next!==mode&&!$('run').disabled)showPlatform(next);});
