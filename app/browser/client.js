'use strict';
const el=id=>document.getElementById(id);
const fields={closing:'本月末物理仓库存',flow:'库存动态列表',orders:'订单列表',returns:'退货列表',inbound:'入库单列表',opening:'上月末库存快照',fob:'莫若 FOB / 报关明细',orders_extra:'跨月订单补充',inbound_extra:'跨月入库补充',returns_extra:'跨月退货补充'};
const required=['closing','flow','orders','returns','inbound'];
for(const [key,name] of Object.entries(fields)){
  const wrap=document.createElement('div'),label=document.createElement('label'),input=document.createElement('input');
  label.htmlFor=input.id=key;label.textContent=name;input.type='file';input.accept='.xlsx';wrap.append(label,input);el(required.includes(key)?'stockInputs':'stockOptional').append(wrap);
}
const today=new Date(),prev=new Date(today.getFullYear(),today.getMonth()-1,1);
el('month').value=prev.getFullYear()+'-'+String(prev.getMonth()+1).padStart(2,'0');
function showWarehouse(){
  if(location.hash==='#analysis')history.replaceState(null,'','#fee');
  const mode=location.hash==='#stock'?'stock':'fee';
  for(const key of ['fee','stock']){
    el(key).hidden=key!==mode;
    const link=el(key+'Tab');
    if(key===mode)link.setAttribute('aria-current','page');
    else link.removeAttribute('aria-current');
  }
  document.title='月结 · '+({fee:'谷仓费用合并',stock:'谷仓库存核对'}[mode]);
  el('status').textContent='';
}
showWarehouse();
addEventListener('hashchange',showWarehouse);
const utf8=new TextDecoder();
const decode=v=>typeof v==='string'?Uint8Array.from(atob(v),c=>c.charCodeAt(0)):v;
function browserWorker(){
  let py,starting;
  const bytes=v=>typeof v==='string'?Uint8Array.from(atob(v),c=>c.charCodeAt(0)):v;
  async function start(assets){
    self.fetch=async function(resource,options){
      const url=typeof resource==='string'?resource:resource.url || resource.href;
      const name=(url||'').split('/').pop();
      if(!(name in assets))throw Error('缺少本地计算组件：'+name);
      return new Response(bytes(assets[name]),{headers:{'Content-Type':name.endsWith('.wasm')?'application/wasm':name.endsWith('.json')?'application/json':'application/octet-stream'}});
    };
    py=await loadPyodide({indexURL:'https://local.invalid/engine/',fullStdLib:false});
    py.unpackArchive(bytes(assets['app.zip']),'zip',{extractDir:'/'});
    await py.runPythonAsync("import sys,json,shutil\nsys.path[:0]=['/app','/lib']\nimport browser_jobs as jobs\nfrom pathlib import Path\n_original_reference=jobs.fees.KNOWN");
  }
  function safePath(p){
    if(typeof p!=='string'||p.split('/').some(s=>!s||s==='.'||s==='..'||/[\\:\u0000]/.test(s)))throw Error('文件路径不正确');
    return p;
  }
  async function readLocal(file,asText=false){
    try{return asText?await file.text():await file.arrayBuffer();}
    catch(error){
      if(['NotFoundError','NotReadableError'].includes(error.name))
        throw Error('无法读取「'+file.name+'」，请从文件当前位置重新选择后再生成。');
      throw error;
    }
  }
  function put(path,data){
    py.FS.mkdirTree(path.slice(0,path.lastIndexOf('/')));
    py.FS.writeFile(path,data);
  }
  self.onmessage=async({data:req})=>{
    try{
      if(req.assets){starting=start(req.assets);await starting;postMessage({ready:true});return;}
      await starting;
      if(req.evidence){
        await py.runPythonAsync("shutil.rmtree('/evidence',ignore_errors=True)");
        for(const [i,f] of req.evidence.entries())put('/evidence/'+i+'/'+safePath(f.name),new Uint8Array(await readLocal(f)));
      }
      if(req.boardFile)put('/tmp/fee-board.xlsx',new Uint8Array(await readLocal(req.boardFile)));
      if(req.files){
        await py.runPythonAsync("shutil.rmtree('/job',ignore_errors=True)\nPath('/job/input').mkdir(parents=True)\njobs.fees.KNOWN=_original_reference");
        for(const [path,file] of req.files)put('/job/input/'+safePath(path),new Uint8Array(await readLocal(file)));
      }
      for(const [path,txt] of Object.entries(req.history||{}))put('/history/'+safePath(path),txt);
      if(req.imports){
        let i=0;
        for(const file of req.imports){
          const s=await readLocal(file,true),d=JSON.parse(s);
          if(d.labels && d.invoices){
            py.globals.set('_reference',s);
            await py.runPythonAsync("jobs.fees.KNOWN=json.loads(_reference)");
            continue;
          }
          if(!/^\d{4}-\d\d$/.test(d.month)||!Array.isArray(d['业务']))throw Error('请选择库存核对程序生成的 data.json');
          put('/history/'+d.month+'/手动导入'+(++i)+'/data.json',s);
        }
      }
      if(req.localInvoices){
        py.globals.set('_local_invoices',JSON.stringify(req.localInvoices));
        await py.runPythonAsync("local_ref=json.loads(_local_invoices)\njobs.fees.KNOWN={**jobs.fees.KNOWN, **{key:{**local_ref.get(key,{}), **jobs.fees.KNOWN.get(key,{})} for key in ('invoices','billIds')}}");
      }
      py.globals.set('_request',JSON.stringify(req.cmd));
      py.globals.set('_progress',(step,message)=>postMessage({step,message}));
      const result=JSON.parse(await py.runPythonAsync("json.dumps(jobs.handle(json.loads(_request),_progress),ensure_ascii=False,default=str)"));
      if(result.invoices){
        for(const rec of result.invoices)if(rec.scanImage){
          rec.image=new Blob([py.FS.readFile(rec.scanImage)],{type:'image/jpeg'});
          delete rec.scanImage;
        }
        const original=new Set(req.files.map(([path])=>'/job/input/'+path));
        result.previews=result.invoices.filter(r=>!original.has(r.file)).map(r=>
          [r.file.slice('/job/input/'.length),new Blob([py.FS.readFile(r.file)],{type:'application/pdf'})]);
      }
      if(result.files)result.files=result.files.map(([path,name])=>[name,py.FS.readFile(path)]);
      postMessage({result});
    }catch(e){
      const message=String(e.message||e).trim();
      const last=message.split('\n').at(-1);
      postMessage({error:message.startsWith('Traceback ') ? last.replace(/^ValueError:\s*/, '') : message});
    }
  };
}
let worker,ready,pending;
function request(payload,onProgress){return new Promise((resolve,reject)=>{pending={resolve,reject,onProgress};worker.postMessage(payload);});}
async function engine(msg){
  if(ready)return ready;
  if(!globalThis.gcAssets){
    const src=document.documentElement.dataset.engine||'app/browser/engine-data.js';
    if(canLoadParts()){
      const loading=prepareParts();
      progressListener=msg;msg(partsMessage);
      try{await loading;}finally{progressListener=null;}
    }else await new Promise((resolve,reject)=>{
      msg('正在读取计算组件…');
      const tag=document.createElement('script');
      tag.src=src;
      tag.onload=resolve;tag.onerror=()=>{tag.remove();reject(Error('计算组件下载失败，请检查网络后再次点击。'));};
      document.head.append(tag);
    });
  }
  msg('计算组件已加载，正在启动本地计算…');
  const assets=globalThis.gcAssets;
  if(!assets)throw Error('缺少本地计算组件，请将网页与旁边的 app 文件夹放在一起。');
  const code=[utf8.decode(decode(assets['pyodide.asm.js'])),utf8.decode(decode(assets['pyodide.js']))];
  code.push('('+browserWorker.toString()+')()');
  const url=URL.createObjectURL(new Blob(code,{type:'text/javascript'}));
  worker=new Worker(url);
  worker.onmessage=({data})=>{
    if(data.step){pending?.onProgress?.(data.step,data.message);return;}
    const current=pending;pending=null;
    if(!current)return;
    if(data.error)current.reject(Error(data.error));else current.resolve(data.result??true);
  };
  worker.onerror=e=>{if(pending){pending.reject(Error(e.message||'浏览器计算组件启动失败'));pending=null;}};
  const pack={...assets};delete pack['pyodide.asm.js'];delete pack['pyodide.js'];
  ready=request({assets:pack}).catch(e=>{worker.terminate();ready=null;throw e;}).finally(()=>URL.revokeObjectURL(url));
  return ready;
}
function historyStore(mode,fn){return new Promise((resolve,reject)=>{
  const req=indexedDB.open('gucang-monthly-history',1);
  req.onupgradeneeded=()=>req.result.createObjectStore('files');
  req.onerror=()=>reject(req.error);
  req.onsuccess=()=>{
    const db=req.result,tx=db.transaction('files',mode),store=tx.objectStore('files'),values={};
    tx.oncomplete=()=>{db.close();resolve(values);};
    tx.onerror=()=>{db.close();reject(tx.error);};
    fn(store,values);
  };
});}
let transient={};
async function saved(){try{return {...await historyStore('readonly',(s,out)=>{const c=s.openCursor();c.onsuccess=()=>{if(c.result){out[c.result.key]=c.result.value;c.result.continue();}};}),...transient};}catch{return transient;}}
async function retain(h){Object.assign(transient,h);try{await historyStore('readwrite',s=>{for(const [k,v] of Object.entries(h))s.put(v,k);});return true;}catch{return false;}}
const urls=new Map();
function reportLink(payload,title,hash){
      const view=document.createElement('a');view.href='app/browser/report-view.html'+hash;view.textContent=title;
      view.onclick=event=>{
        event.preventDefault();const popup=window.open(view.href,'_blank');
        if(!popup){el('status').textContent='请下载月结对照.html，双击即可查看报告。';return;}
        const origin=window.location.origin;
        const send=e=>{if(e.source===popup&&e.origin===origin&&e.data?.type==='stock-ready'){
          window.removeEventListener('message',send);popup.postMessage({type:'stock-data',payload},origin==='null'?'*':origin);
        }};
        window.addEventListener('message',send);
      };
      return view;
}
function resultLinks(id,files){
  const div=el(id);PivotEditor.clear(div);div.replaceChildren();
  for(const url of urls.get(id)||[])URL.revokeObjectURL(url);
  const fresh=[];
  for(const [name,bytes] of files){
    const html=name.endsWith('.html'),blob=new Blob([bytes],{type:html?'text/html;charset=utf-8':name.endsWith('.json')?'application/json':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),url=URL.createObjectURL(blob);
    fresh.push(url);const a=document.createElement('a');a.href=url;a.download=name;a.textContent='下载 '+name;div.append(a);
    if(name.endsWith('.xlsx'))PivotEditor.mount(div,blob,name);
    if(html){
      const payload=JSON.parse(utf8.decode(files.find(([key])=>key==='data.json')[1]));
      div.prepend(reportLink(payload,'打开库存月结看板',''),reportLink(payload,'查看入库与柜号','#inbound'));
    }
  }
  urls.set(id,fresh);
}
let review=null,invoiceUrls=[];
function resetScan(){review=null;el('reviewBox').hidden=true;el('review').replaceChildren();for(const u of invoiceUrls)URL.revokeObjectURL(u);invoiceUrls=[];el('feeRun').textContent='生成费用工作簿';}
const billFiles=new Map();
const isExcel=path=>/\.xlsx$/i.test(path);
const isArchive=path=>/\.zip$/i.test(path);
let localReference;
function localInvoices(){
  if(location.protocol!=='file:')return;
  if(!localReference)localReference=new Promise(resolve=>{
    const tag=document.createElement('script');
    tag.src='app/browser/invoice-reference.local.js';
    tag.onload=()=>resolve(globalThis.gcLocalInvoices);
    tag.onerror=()=>resolve(undefined);
    document.head.append(tag);
  });
  return localReference;
}
const canScan=()=>[...billFiles.keys()].some(path=>isExcel(path)||isArchive(path));
const steps=[...el('feeProgress').querySelectorAll('[data-step]')];
let feeStep='engine',lastCheckpoint='',checkpointAt=0,feeStarted=0;
const progressKey='gucang-fee-progress-v1';
function checkpoint(step,state){
  const now=Date.now(),key=step+'/'+state;
  if(lastCheckpoint===key && now-checkpointAt<3000)return;
  lastCheckpoint=key;checkpointAt=now;
  try{localStorage.setItem(progressKey,JSON.stringify({step,state,at:now,started:feeStarted}));}catch{}
}
function restoreFeeProgress(){
  let last;
  try{last=JSON.parse(localStorage.getItem(progressKey));}catch{}
  if(!last||!steps.some(s=>s.dataset.step===last.step))return;
  const date=new Date(last.at).toLocaleString('zh-CN',{month:'numeric',day:'numeric',hour:'2-digit',minute:'2-digit'});
  const done=last.state==='done',title=steps.find(s=>s.dataset.step===last.step).textContent;
  updateProgress(last.step,done?'上次费用工作簿已生成。可查看页面下方的费用汇总，或选择文件开始新一期。':'上次停在「'+title+'」。重新选择账单和业务单据后即可再试，已缓存的工具会自动复用。',done?'done':'paused',false);
  el('feeProgressTitle').textContent='上次处理 · '+date;
}
function storeLastOutput(mode,callback){
  return new Promise((resolve,reject)=>{
    const open=indexedDB.open('gucang-last-fee-output',1);
    open.onupgradeneeded=()=>open.result.createObjectStore('result');
    open.onerror=()=>reject(open.error);
    open.onsuccess=()=>{
      const db=open.result,tx=db.transaction('result',mode);
      const req=callback(tx.objectStore('result'));
      tx.oncomplete=()=>{db.close();resolve(req.result);};
      tx.onerror=tx.onabort=()=>{db.close();reject(tx.error);};
    };
  });
}
async function restoreLastOutput(){
  try{
    const item=await storeLastOutput('readonly',s=>s.get('last'));
    if(item){
      resultLinks('lastFeeLinks',[[item.name,item.bytes]]);
      el('lastFeeLinks').firstElementChild.textContent='下载上次生成的 '+item.name;
    }
  }catch{}
}

function updateProgress(step,message,state='running',remember=true){
  const index=steps.findIndex(item=>item.dataset.step===step);
  if(index<0)return;
  feeStep=step;
  const panel=el('feeProgress');
  panel.hidden=false;panel.dataset.state=state;
  el('feeProgressTitle').textContent='本次处理进度';
  const downloaded=state==='running'&&step==='engine'&&message.match(/([0-9.]+)\s*\/\s*([0-9.]+) MB/);
  const meter=el('feeBytes');meter.hidden=!downloaded;
  if(downloaded){meter.max=Number(downloaded[2]);meter.value=Number(downloaded[1]);}
  el('retryFee').hidden=state!=='error' || !canScan();
  if(remember)checkpoint(step,state);

  el('feeElapsed').hidden=state!=='running';
  steps.forEach((item,i)=>{
    item.dataset.state=state==='done'||i<index?'done':i===index?state:'pending';
    if(i===index&&state!=='done')item.setAttribute('aria-current','step');
    else item.removeAttribute('aria-current');
  });
  const labels={running:'进行中',waiting:'等你确认',error:'需处理',done:'全部完成',paused:'已暂停'};
  const phase=state==='done'?labels.done:(index+1)+' / '+steps.length+' · '+steps[index].textContent+' · '+labels[state];
  if(el('feePhase').textContent!==phase)el('feePhase').textContent=phase;
  el('feeDetail').textContent=message;
}
function refreshBills(skipped=0){
  el('feeProgress').hidden=true;
  resetScan();resultLinks('feeLinks',[]);el('status').textContent='';
  const paths=[...billFiles.keys()],excel=paths.filter(isExcel).length,archives=paths.filter(isArchive).length;
  let count=paths.length?excel+' 份 Excel · '+(paths.length-excel-archives)+' 份 PDF'+(archives?' · '+archives+' 个 ZIP':''):'请选择谷仓账单 Excel 或原始账单压缩包。';
  if(paths.length&&!canScan())count+=' · 还需添加账单';
  if(skipped)count+=' · 已忽略 '+skipped+' 个临时或不支持的文件';
  el('folderCount').textContent=count;
  el('selection').hidden=!paths.length;
  el('billList').replaceChildren();
  for(const path of paths){
    const li=document.createElement('li'),name=document.createElement('span'),remove=document.createElement('button');
    name.textContent=path;remove.type='button';remove.textContent='移除';remove.setAttribute('aria-label','移除 '+path);
    remove.onclick=()=>{billFiles.delete(path);refreshBills();};li.append(name,remove);el('billList').append(li);
  }
  el('fee').classList.toggle('has-files',canScan());
  el('feeRun').disabled=!canScan();el('fee').classList.remove('reviewing');
}
function addBills(files){
  let skipped=0;
  for(const file of files){
    if(file.name.startsWith('~$')||!(/\.(xlsx|pdf|zip)$/i.test(file.name))){skipped++;continue;}
    const original=file.webkitRelativePath||file.name;
    let path=original,version=1;
    while(billFiles.has(path)){
      const existing=billFiles.get(path);
      if(existing.size===file.size&&existing.lastModified===file.lastModified)break;
      path='同名文件 '+(++version)+'/'+original;
    }
    billFiles.set(path,file);
  }
  refreshBills(skipped);
}
el('folder').onchange=el('feeFiles').onchange=e=>{addBills(e.target.files);e.target.value='';};
function warmEngine(){
  if(canLoadParts()&&!globalThis.gcAssets)prepareParts().catch(()=>{});
}
for(const id of ['folder','feeFiles','stockBatch','stockFolder']){
  el(id).addEventListener('click',warmEngine);
  el(id).addEventListener('change',warmEngine);
}
el('clearBills').onclick=()=>{billFiles.clear();refreshBills();};
el('importData').onchange=()=>refreshBills();
const stockCopies=new Map();
function refreshStock(){
  for(const key of Object.keys(fields)){
    const file=el(key).files[0];
    if(!file){stockCopies.delete(key);continue;}
    if(stockCopies.get(key)?.file===file)continue;
    const entry={file,copy:null,error:''};
    stockCopies.set(key,entry);
    // Read the selected version immediately, before preparing the computation engine.
    file.arrayBuffer().then(buffer=>{
      entry.copy=new File([buffer],file.name,{type:file.type,lastModified:file.lastModified});
    }).catch(()=>{
      entry.error='无法读取「'+file.name+'」（'+fields[key]+'），请从文件当前位置重新选择。';
    }).finally(()=>{if(stockCopies.get(key)===entry)refreshStock();});
  }
  const missing=required.filter(k=>!el(k).files.length);
  const entries=[...stockCopies.values()],failure=entries.find(e=>e.error);
  const pending=entries.filter(e=>!e.copy&&!e.error).length;
  el('stockCount').textContent=failure?failure.error:pending?'正在读取 '+pending+' 份所选文件…':
    missing.length?'还缺 '+missing.map(k=>fields[k]).join('、'):'五类文件已读入';
  el('stockRun').disabled=!!(missing.length||failure||pending||el('selection').inert);
}
function setStockFile(key,file,fromFolder=false){
  const dt=new DataTransfer();dt.items.add(file);el(key).files=dt.files;
  el(key).dataset.fromFolder=String(fromFolder);
}
function role(name){
  const explicit=/^(closing|flow|orders|returns|inbound|opening|fob|orders_extra|inbound_extra|returns_extra)__/.exec(name);
  if(explicit)return explicit[1];
  if(/FOB|报关单.*出口/i.test(name))return 'fob';
  if(/物理仓库存/.test(name)){
    const stamp=name.match(/(20\d{6})(?!\d)/)?.[1];
    const start=new Date(el('month').value+'-01T12:00:00');start.setDate(0);
    const previous=start.getFullYear()+String(start.getMonth()+1).padStart(2,'0')+String(start.getDate()).padStart(2,'0');
    return stamp===previous?'opening':'closing';
  }
  if(/库存动态/.test(name))return 'flow';
  if(/退货列表|谷仓退货汇总/.test(name))return 'returns';
  if(/海外仓储入库信息|入库单列表/.test(name))return 'inbound';
  if(/订单列表/.test(name)&&!/平台订单/.test(name))return 'orders';
}
function acceptStock(files,fromFolder=false){
  if(fromFolder)for(const key of Object.keys(fields)){
    if(el(key).dataset.fromFolder==='true'){el(key).value='';delete el(key).dataset.fromFolder;}
  }
  const groups=new Map(),unknown=[];
  for(const f of files){if(!/\.xlsx$/i.test(f.name)||f.name.startsWith('~$'))continue;
    const k=role(f.name);if(!k){unknown.push(f.name);continue}
    if(!groups.has(k))groups.set(k,[]);groups.get(k).push(f)}
  const choices=el('stockChoices');choices.replaceChildren();
  for(const [k,group] of groups){
    if(group.length===1){setStockFile(k,group[0],fromFolder);continue}
    if(k==='orders'&&group.length===2&&!groups.has('orders_extra')){
      setStockFile('orders',group[0],fromFolder);setStockFile('orders_extra',group[1],fromFolder);
      const note=document.createElement('p');note.textContent='两份订单列表已选入，将按出库日期合并，并按单号去重。';
      choices.append(note);continue;
    }
    el(k).value='';
    const label=document.createElement('label'),select=document.createElement('select');
    const supplement=group.length===2&&['orders','inbound','returns'].includes(k)&&!groups.has(k+'_extra')?k+'_extra':null;
    label.textContent=fields[k]+'有多份，请指定主文件'+(supplement?'（另一份用于补跨月记录）':'')+' ';select.add(new Option('请选择',''));
    for(const [i,f] of group.entries())select.add(new Option(f.webkitRelativePath||f.name,String(i)));
    select.onchange=()=>{
      if(select.value===''){el(k).value='';if(supplement)el(supplement).value=''}
      else{const i=Number(select.value);setStockFile(k,group[i],fromFolder);if(supplement){setStockFile(supplement,group[1-i],fromFolder);el('extraRoles').open=true}}
      refreshStock();
    };
    label.append(select);choices.append(label);
  }
  if(unknown.length){const p=document.createElement('p');p.textContent='未识别，可在下方手动指定：'+unknown.join('、');choices.append(p)}
  if(groups.size)el('stockRoles').open=required.some(k=>!el(k).files.length);
  if(Object.keys(fields).some(k=>!required.includes(k)&&el(k).files.length))el('extraRoles').open=true;
  refreshStock();
}
for(const id of ['stockBatch','stockFolder'])el(id).onchange=e=>{if(e.target.files.length)acceptStock(e.target.files,id==='stockFolder');e.target.value=''};
for(const mode of ['fee','stock']){
  const zone=el(mode).querySelector('.bill-picker');
  zone.addEventListener('dragover',e=>{if(e.dataTransfer.types.includes('Files')){e.preventDefault();zone.classList.add('drag-over');}});
  zone.addEventListener('dragleave',e=>{if(!zone.contains(e.relatedTarget))zone.classList.remove('drag-over');});
  zone.addEventListener('drop',e=>{
    e.preventDefault();zone.classList.remove('drag-over');
    if(el(mode==='fee'?'feeFiles':'stockBatch').disabled)return;
    const files=e.dataTransfer.files;
    if(!files.length)return;
    if(mode==='stock'){acceptStock(files);warmEngine();}
    else{addBills(files);if(canScan())run('fee');}
  });
}
for(const k of Object.keys(fields))el(k).onchange=()=>{delete el(k).dataset.fromFolder;refreshStock();};
refreshStock();
function showReview(records,files,bills){
  const urlsByPath=new Map(files);
  for(const rec of records){
    const tr=document.createElement('tr'),td=document.createElement('td'),a=document.createElement('a');
    const path=rec.file.slice('/job/input/'.length),file=urlsByPath.get(path);
    a.textContent=path.split('/').pop();
    if(file){a.href=URL.createObjectURL(file);invoiceUrls.push(a.href);a.target='_blank';a.rel='noopener';}
    td.append(a);tr.append(td);
    const owner=document.createElement('td'),select=document.createElement('select');
    select.setAttribute('aria-label',a.textContent+' 对应账单');
    select.add(new Option('待确认',''));
    for(const bill of bills)select.add(new Option(bill.id,bill.id));
    const related=bills.filter(b=>rec.file.startsWith(b.directory+'/'));
    rec.billId=rec.verifiedBill?(bills.some(b=>b.id===rec.verifiedBill)?rec.verifiedBill:'')
      :related.length===1?related[0].id:bills.length===1?bills[0].id:'';
    select.value=rec.billId;select.onchange=()=>{rec.billId=select.value;};
    owner.append(select);tr.append(owner);
    for(const k of ['number','currency','amount']){
      const cell=document.createElement('td'),i=document.createElement('input');i.value=rec[k];i.setAttribute('aria-label',a.textContent+' '+k);
      i.oninput=()=>{rec[k]=i.value.trim();};cell.append(i);tr.append(cell);
    }
    el('review').append(tr);
  }
  el('reviewBox').hidden=!records.length;el('feeRun').textContent='生成费用工作簿';
  el('fee').classList.toggle('reviewing',records.length>0);
}
async function run(mode){
  const started=Date.now();
  let clock;
  if(mode==='fee'){
    feeStarted=started;
    const tick=()=>{
      const seconds=Math.floor((Date.now()-started)/1000);
      let label='已用时 '+(seconds>=60?Math.floor(seconds/60)+' 分 '+seconds%60+' 秒':seconds+' 秒');
      if(seconds>=20&&feeStep==='engine'&&!globalThis.gcAssets&&location.protocol!=='file:'){
        label+=' · 首次打开需要下载，已完成的组件会保存在这个浏览器。';
      }
      el('feeElapsed').textContent=label;
    };
    tick();clock=setInterval(tick,1000);
  }
  const ids=['feeRun','stockRun','feeTab','stockTab','folder','feeFiles','clearBills','savedFeeReport','clearEvidence','feeEvidence','importData','month','stockBatch','stockFolder',...Object.keys(fields)];
  el('selection').inert=true;el('reviewBox').inert=true;
  document.querySelector('.month-shell nav').inert=true;
  ids.forEach(i=>el(i).disabled=true);
  const msg=s=>{const target=el('status');el(mode+'Run').parentElement.after(target);target.dataset.kind=s.startsWith('无法完成')?'error':'info';target.textContent=s;};
  try{
    if(mode==='fee'&&!canScan())throw Error('请先添加谷仓账单 Excel 或 ZIP。');
    const config={};
    if(mode==='stock'){
      if(!el('month').value)throw Error('请选择核对月份。');
      for(const key of Object.keys(fields)){const f=el(key).files[0];if(f)config[key]=f.name;else if(required.includes(key))throw Error('请选择'+fields[key]+'。');}
    }
    if(mode==='fee'){
      if(review===null)updateProgress('engine','正在准备计算组件…');
      const panel=el('feeProgress'),bounds=panel.getBoundingClientRect();
      if(bounds.top<0||bounds.bottom>window.innerHeight)panel.scrollIntoView({block:'center'});
    }
    await engine(mode==='fee'?s=>updateProgress('engine',s):msg);
    if(mode==='fee'){
      if(review===null){
        const files=[...billFiles];
        updateProgress('scan','正在打开 '+files.length+' 份文件…');
        const scanned=await request({cmd:{mode:'scan'},files,imports:[...el('importData').files],localInvoices:await localInvoices()},updateProgress);
        await readScannedInvoices(scanned.invoices,message=>updateProgress('scan',message));
        matchSplitInvoices(scanned.invoices,scanned.bills);
        review=scanned.invoices;
        showReview(review,[...files,...scanned.previews],scanned.bills);
        updateProgress('review','已读取 '+scanned.bills.length+' 份账单、'+review.length+' 张发票，正在生成工作簿…');
      }
      resultLinks('feeLinks',[]);
      for(const r of review){r.currency=r.currency.toUpperCase();r.amount=r.amount.replaceAll(',','');if((r.currency&&!/^[A-Z]{3}$/.test(r.currency))||(r.amount&&!/^-?\d+(\.\d{1,2})?$/.test(r.amount)))throw Error('已填写的币种须为三位字母，金额保留至多两位小数。未知项可留空。');}
      updateProgress('merge','正在读取库存关联资料…');
      const prepared=await request({cmd:{mode:'prepare-fee',review},history:await saved(),imports:[...el('importData').files],localInvoices:await localInvoices()},updateProgress);
      for(const file of el('importData').files){
        const data=JSON.parse(await file.text());if(data.month&&Array.isArray(data['业务']))await MonthBook.put('stock',data.month,data);
      }
      const split=resolveBoard(prepared.board,await MonthBook.all());
      const out=await request({cmd:{mode:'finish-fee',parts:split},evidence:[...evidenceFiles.values()]},updateProgress);
      el('feeRun').textContent='重新生成费用工作簿';
      resultLinks('feeLinks',out.files);
      try{const [name,bytes]=out.files[0];await storeLastOutput('readwrite',s=>s.put({name,bytes},'last'));resultLinks('lastFeeLinks',[]);}catch{}

      await saveFeeBoard(prepared.board,out.blocks);
      updateProgress('export',out.totals+'。待确认 '+out.issues+' 项。下载后可在「待确认」查看单号、原因和涉及金额。','done');
    }else{
      resetScan();
      el('feeProgress').hidden=true;
      msg('正在核对库存单据并生成看板…');
      const files=Object.entries(config).map(([k,name])=>[k+'/'+name,stockCopies.get(k).copy]);
      const out=await request({cmd:{mode:'stock',month:el('month').value,inputs:config},files,history:await saved()});
      const stored=await retain(out.history);
      const latest=Object.keys(out.history).find(k=>k.endsWith('/data.json'));
      if(latest){await MonthBook.put('stock',out.month,JSON.parse(out.history[latest]));setBoardMonth(out.month);await refreshBoard();try{localStorage.setItem('last-stock-'+out.month,latest)}catch{}}
      el('lastStock').replaceChildren();resultLinks('stockLinks',out.files);
      const notes=latest?JSON.parse(out.history[latest])['提示']||[]:[];
      const categories=[...new Set(notes.map(n=>n['类别']).filter(Boolean))];
      const notice=notes.length?'有 '+notes.length+' 条导入提示（'+categories.join('、')+'），详见 Excel 的「导入提示」。':'';
      msg(out.month+' 库存核对完成。'+notice+(stored?'本月库存结果已可用于费用匹配。':'浏览器未保存历史，请下载 data.json 供下次导入。'));
    }
  }catch(e){if(mode==='fee')updateProgress(feeStep,e.message,'error');else msg('无法完成：'+e.message);}
  finally{clearInterval(clock);el('selection').inert=false;el('reviewBox').inert=false;document.querySelector('.month-shell nav').inert=false;ids.forEach(i=>el(i).disabled=false);el('feeRun').disabled=!canScan();refreshStock();}
}
el('review').addEventListener('input',()=>{
  resultLinks('feeLinks',[]);
  updateProgress('review','发票字段已修改，请重新生成费用工作簿。','waiting');
});
el('feeRun').onclick=()=>run('fee');el('stockRun').onclick=()=>run('stock');
const evidenceFiles=new Map();
function updateEvidenceSelection(){
  el('evidenceList').hidden=!evidenceFiles.size;
  el('evidenceCount').textContent='已选 '+evidenceFiles.size+' 份业务单据';
  el('evidenceNames').replaceChildren(...[...evidenceFiles.values()].map(f=>{const li=document.createElement('li');li.textContent=f.name;return li;}));
  resultLinks('feeLinks',[]);
  el('feeDetail').textContent='业务单据已更换，生成工作簿后更新拆分结果。';
}
el('feeEvidence').onchange=e=>{
  for(const file of e.target.files)evidenceFiles.set(JSON.stringify([file.name,file.size,file.lastModified]),file);
  e.target.value='';updateEvidenceSelection();
};
el('clearEvidence').onclick=()=>{evidenceFiles.clear();updateEvidenceSelection();};
el('retryFee').onclick=()=>run('fee');
refreshBills();restoreFeeProgress();restoreLastOutput();
async function showSavedStock(){
  const month=el('month').value;el('lastStock').replaceChildren();
  let key;try{key=localStorage.getItem('last-stock-'+month)}catch{}
  if(!key)return;
  try{const data=JSON.parse((await saved())[key]);if(el('month').value===month)el('lastStock').append(reportLink(data,'打开本月库存看板',''))}catch{}
}
el('month').addEventListener('change',()=>{resultLinks('stockLinks',[]);showSavedStock()});
showSavedStock();
