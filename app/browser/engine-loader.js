'use strict';
const enginePartsBase=new URL('engine/',document.currentScript.src);
function fetchPart(url,onBytes,signal){
  return new Promise((resolve,reject)=>{
    const xhr=new XMLHttpRequest();
    xhr.open('GET',url);
    xhr.responseType='blob';
    let timer,lastBytes=0;
    const watch=()=>{
      clearTimeout(timer);
      timer=setTimeout(()=>xhr.abort(),30000);
    };
    xhr.onprogress=e=>{
      if(e.loaded>lastBytes){lastBytes=e.loaded;watch();}
      onBytes(e.loaded);
    };
    const fail=()=>reject(Error('计算组件下载中断，请再次点击重试。'));
    xhr.onerror=fail;
    xhr.onabort=()=>reject(Error('连续 30 秒未收到组件数据。可再次点击重试，已缓存的组件会复用；已保存本机版时，也可直接打开本机版。'));
    const abort=()=>xhr.abort();
    signal?.addEventListener('abort',abort,{once:true});
    xhr.onloadend=()=>{clearTimeout(timer);signal?.removeEventListener('abort',abort);};
    xhr.onload=()=>xhr.status===200?resolve(xhr.response):fail();
    xhr.send();watch();
  });
}
const canLoadParts=()=>location.protocol!=='file:'&&globalThis.gcEngineParts&&typeof DecompressionStream==='function';
let partsPromise,partsMessage='',progressListener;
async function loadEngineParts(){
  const parts=Object.entries(globalThis.gcEngineParts);
  const total=parts.reduce((sum,[,part])=>sum+part.size,0);
  const received=new Map();
  let reused=0;
  const mb=n=>(n/1000000).toFixed(1);
  let cache;
  try{cache=await caches.open('gucang-engine-parts-v1');}catch{}
  function progress(name,size){
    received.set(name,size);
    const available=[...received.values()].reduce((sum,n)=>sum+n,0);
    partsMessage='正在准备计算组件 · '+mb(available)+' / '+mb(total)+' MB'+(reused?'（已复用 '+mb(reused)+' MB）':'');
    progressListener?.(partsMessage);
  }
  const unpack=blob=>new Response(blob.stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
  const results=await Promise.allSettled(parts.map(async([name,part])=>{
    const url=new URL(part.file,enginePartsBase).href;
    try{
      const hit=await cache?.match(url);
      if(hit){
        const blob=await hit.blob();
        if(blob.size===part.size){
          const data=await unpack(blob);
          reused+=part.size;progress(name,part.size);
          return [name,new Uint8Array(data)];
        }
      }
    }catch{}
    let blob;
    try{blob=await fetchPart(url,n=>progress(name,Math.min(n,part.size)));}
    catch{
      progressListener?.('下载暂时中断，正在重新连接。已完成的组件会保留。');
      blob=await fetchPart(url,n=>progress(name,Math.min(n,part.size)));
    }
    if(blob.size!==part.size)throw Error('计算组件下载不完整，请重试。');
    const data=await unpack(blob);
    progress(name,part.size);
    try{await cache?.put(url,new Response(blob));}catch{}
    return [name,new Uint8Array(data)];
  }));
  const failure=results.find(item=>item.status==='rejected');
  if(failure)throw failure.reason;
  globalThis.gcAssets=Object.fromEntries(results.map(item=>item.value));
}
function prepareParts(){
  if(!partsPromise){
    partsMessage='正在检查本机已有的计算组件…';
    partsPromise=loadEngineParts().catch(error=>{partsPromise=null;throw error;});
  }
  return partsPromise;
}

async function loadOcrBundle(path,progress,signal){
  if(globalThis.gcOcrAssets)return;
  const url=new URL(path,document.baseURI).href;
  let cache;
  try{cache=await caches.open('gucang-invoice-ocr-v1');}catch{}
  function parse(bundle){
    const text=bundle.trimEnd(),marker='globalThis.gcOcrAssets=';
    const start=text.indexOf(marker);
    if(start<0||!text.endsWith(';'))throw Error('识别组件不完整，请重试。');
    const assets=JSON.parse(text.slice(start+marker.length,-1));
    if(!assets.code||!assets.wasm||!assets.english)throw Error('识别组件缺少模型，请重试。');
    return assets;
  }
  try{
    const hit=await cache?.match(url);
    if(hit){
      globalThis.gcOcrAssets=parse(await hit.text());
      progress('正在使用已保存的扫描识别组件…');
      return;
    }
  }catch{}
  if(signal?.aborted)throw Error('已取消下载。');
  const blob=await fetchPart(url,bytes=>progress('正在下载扫描识别组件 · 已接收 '+(bytes/1000000).toFixed(1)+' MB'),signal);
  globalThis.gcOcrAssets=parse(await blob.text());
  try{await cache?.put(url,new Response(blob));}catch{}
}
