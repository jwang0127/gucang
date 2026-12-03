'use strict';

// This worker receives only the single scanned page from the local PDF reader.
function invoiceOcrWorker(){
  let core,api;
  async function readLine(canvas,box,whitelist='',scale=1,mode=7){
    const [x,y,w,h]=box;
    const width=Math.round(w*canvas.width),height=Math.round(h*canvas.height);
    const region=new OffscreenCanvas(width*scale,height*scale);
    const ctx=region.getContext('2d');
    ctx.drawImage(canvas,Math.round(x*canvas.width),Math.round(y*canvas.height),width,height,0,0,region.width,region.height);
    const png=await region.convertToBlob({type:'image/png'});
    core.FS.writeFile('/input',new Uint8Array(await png.arrayBuffer()));
    if(api.SetImageFile(1,0)!==0)throw Error('无法读取扫描图像');
    api.SetPageSegMode(mode);
    api.SetVariable('tessedit_char_whitelist',whitelist);
    api.SetSourceResolution(200);
    const text=api.GetUTF8Text().trim();
    return {text,confidence:api.MeanTextConf()};
  }
  async function recognize(blob,rotation){
    const image=await createImageBitmap(blob);
    const sideways=rotation%180!==0;
    const canvas=new OffscreenCanvas(sideways?image.height:image.width,sideways?image.width:image.height);
    const ctx=canvas.getContext('2d');
    ctx.translate(canvas.width/2,canvas.height/2);ctx.rotate(rotation*Math.PI/180);
    ctx.drawImage(image,-image.width/2,-image.height/2);image.close();
    // The warehouse invoice has labelled cells on the right. Read labels
    // independently so a different form cannot turn unrelated digits into a total.
    const invoiceLabel=await readLine(canvas,[.558,.133,.105,.025]);
    const totalLabel=await readLine(canvas,[.59,.54,.163,.025]);
    const fields={};
    if(/INVOICE/i.test(invoiceLabel.text)){
      for(const [scale,mode] of [[1,7],[2,7],[2,13],[3,8]]){
        const number=await readLine(canvas,[.675,.131,.249,.03],'YGHKF0123456789',scale,mode);
        const match=number.text.replace(/\s/g,'').match(/^YGHK\d{6}F\d{4,}$/);
        if(match){fields.number=match[0];break;}
      }
    }
    const currency=totalLabel.text.match(/TOTAL\s*[:：]?\s*\(?(USD|CAD|EUR|GBP|AUD|HKD|JPY|CNY)\b/i);
    if(currency){
      const total=await readLine(canvas,[.765,.539,.17,.026]);
      const match=total.text.replace(/\s/g,'').replace(/^\|+|\|+$/g,'').match(/^(?:[A-Z]{0,3}\$)?(-?(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2})$/i);
      if(match){
        fields.currency=currency[1].toUpperCase();fields.amount=match[1].replaceAll(',','');
      }
    }
    return fields;
  }
  self.onmessage=async({data})=>{
    try{
      if(data.wasm){
        core=await TesseractCore({wasmBinary:data.wasm});
        core.FS.writeFile('eng.traineddata',new Uint8Array(data.english));
        api=new core.TessBaseAPI();
        if(api.Init(null,'eng',1)!==0)throw Error('发票识别模型初始化失败');
        postMessage({ready:true});
      }else postMessage({fields:await recognize(data.image,data.rotation)});
    }catch(error){postMessage({error:String(error.message||error)});}
  };
}

async function readScannedInvoices(records,progress){
  const scans=records.filter(rec=>rec.image);
  if(!scans.length)return;
  let worker,url;
  try{
    progress('正在加载本机发票图像识别组件…');
    if(!globalThis.gcOcrAssets&&location.protocol!=='file:'){
      const skip=document.getElementById('skipOcr'),controller=new AbortController();
      skip.hidden=false;skip.onclick=()=>controller.abort();
      try{
        const url='app/browser/ocr/assets.js?v=ocr-v1';
        let cache,blob;
        try{cache=await caches.open('gucang-invoice-ocr-v1');const hit=await cache.match(url);if(hit)blob=await hit.blob();}catch{}
        const cached=Boolean(blob);
        if(!blob)blob=await fetchPart(url,bytes=>progress('正在下载扫描票识别工具 · 已接收 '+(bytes/1000000).toFixed(1)+' MB'),controller.signal);
        if(cached)progress('正在使用已保存的扫描票识别工具…');
        const bundle=(await blob.text()).trimEnd(),marker='globalThis.gcOcrAssets=';
        const start=bundle.indexOf(marker);
        if(start<0||!bundle.endsWith(';'))throw Error('识别组件不完整');
        globalThis.gcOcrAssets=JSON.parse(bundle.slice(start+marker.length,-1));
        if(!cached)try{await cache?.put(url,new Response(blob));}catch{}
      }finally{skip.hidden=true;skip.onclick=null;}
    }
    if(!globalThis.gcOcrAssets)await new Promise((resolve,reject)=>{
      const script=document.createElement('script');
      script.src='app/browser/ocr/assets.js';
      const failed=()=>{clearTimeout(timer);script.remove();reject(Error('无法读取识别组件'));};
      const timer=setTimeout(failed,30000);
      script.onload=()=>{clearTimeout(timer);resolve();};script.onerror=failed;
      document.head.append(script);
    });
    const unpack=async value=>{
      const gzip=Uint8Array.from(atob(value),c=>c.charCodeAt(0));
      return new Response(new Blob([gzip]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
    };
    const assets=globalThis.gcOcrAssets;
    const [code,wasm,english]=await Promise.all([assets.code,assets.wasm,assets.english].map(unpack));
    url=URL.createObjectURL(new Blob([code,'\n('+invoiceOcrWorker.toString()+')()'],{type:'text/javascript'}));
    worker=new Worker(url);
    const request=(payload,transfer=[])=>new Promise((resolve,reject)=>{
      worker.onerror=e=>reject(Error(e.message));
      worker.onmessage=({data})=>data.error?reject(Error(data.error)):resolve(data);
      worker.postMessage(payload,transfer);
    });
    await request({wasm,english},[wasm,english]);
    for(const [i,rec] of scans.entries()){
      progress('正在识别扫描发票 '+(i+1)+' / '+scans.length+' · '+rec.file.split('/').pop());
      try{
        const {fields}=await request({image:rec.image,rotation:rec.rotation});
        for(const key of ['number','currency','amount'])if(!rec[key]&&fields[key])rec[key]=fields[key];
        if(Object.keys(fields).length)rec.ocrFields={number:rec.number,currency:rec.currency,amount:rec.amount};
      }catch{rec.basis='扫描图像无法识别，待核';}
    }
  }catch{for(const rec of scans)rec.basis='识别组件不可用，待核';}
  finally{
    worker?.terminate();if(url)URL.revokeObjectURL(url);
    for(const rec of scans)delete rec.image;
  }
}

function matchSplitInvoices(records,bills){
  const groups=new Map();
  for(const rec of records){
    const key=rec.file.split('/').pop().match(/^(FPG\d+)(?:_\d+)?\.pdf$/i)?.[1];
    if(!key)continue;
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key).push(rec);
  }
  const candidates=new Map();
  for(const group of groups.values()){
    if(group.some(r=>r.verifiedBill||!r.currency||r.amount===''))continue;
    const sums={};
    for(const r of group)sums[r.currency]=(sums[r.currency]||0)+Math.round(Number(r.amount)*100);
    const matches=bills.filter(b=>Object.keys(sums).every(c=>c in b.gross)&&
      Object.entries(b.gross).every(([c,v])=>Math.round(Number(v)*100)===(sums[c]||0)));
    if(matches.length!==1)continue;
    const id=matches[0].id;
    candidates.set(id,candidates.has(id)?null:group);
  }
  for(const [id,group] of candidates)if(group)for(const r of group)r.verifiedBill=id;
}
