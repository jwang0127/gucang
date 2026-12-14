'use strict';
const enginePartsBase=new URL('engine/',document.currentScript.src||
  new URL(document.documentElement.dataset.browser,document.baseURI));
function warmWhenVisible(start){
  const connection=navigator.connection;
  if(connection?.saveData||['slow-2g','2g'].includes(connection?.effectiveType))return;
  function schedule(){
    if(document.hidden){
      document.addEventListener('visibilitychange',schedule,{once:true});return;
    }
    setTimeout(()=>{if(!document.hidden)start();},450);
  }
  schedule();
}
function fetchPart(url,onBytes,signal){
  return new Promise((resolve,reject)=>{
    const xhr=new XMLHttpRequest();
    xhr.open('GET',url);
    xhr.responseType='blob';
    let timer,lastBytes=0;
    const watch=()=>{
      clearTimeout(timer);
      timer=setTimeout(()=>xhr.abort(),lastBytes?30000:15000);
    };
    xhr.onprogress=e=>{
      if(e.loaded>lastBytes){lastBytes=e.loaded;watch();}
      onBytes(e.loaded);
    };
    const fail=()=>reject(Error('计算组件下载中断，请再次点击重试。'));
    xhr.onerror=fail;
    xhr.onabort=()=>reject(Error('等待组件数据超时。可再次点击重试，已缓存的组件会复用；已保存本机版时，也可直接打开本机版。'));
    const abort=()=>xhr.abort();
    signal?.addEventListener('abort',abort,{once:true});
    xhr.onloadend=()=>{clearTimeout(timer);signal?.removeEventListener('abort',abort);};
    xhr.onload=()=>xhr.status===200?resolve(xhr.response):fail();
    xhr.send();watch();
  });
}
// Resume interrupted binary downloads at the last received byte. A server
// without Range support can return a fresh 200; never concatenate two copies.
async function downloadBinary(url,size,report){
  const chunks=[];
  let offset=0,failures=0;
  while(offset<size){
    const start=offset;
    const controller=new AbortController();
    let timer;
    const watch=ms=>{
      clearTimeout(timer);
      timer=setTimeout(()=>controller.abort(),ms);
    };
    try{
      watch(20000);
      const headers=start?{Range:'bytes='+start+'-'}:{};
      const src=failures?url+(url.includes('?')?'&':'?')+'retry='+failures:url;
      const response=await fetch(src,{headers,signal:controller.signal});
      if(response.status===206){
        const range=response.headers.get('Content-Range')||'';
        if(!range.startsWith('bytes '+start+'-')||!range.endsWith('/'+size))throw Error('下载位置不符');
      }else if(response.status===200){
        chunks.length=0;offset=0;
      }else throw Error('HTTP '+response.status);
      const reader=response.body.getReader();
      for(;;){
        watch(18000);
        const {done,value}=await reader.read();
        if(done)break;
        if(offset+value.length>size)throw Error('组件大小不符');
        chunks.push(value);offset+=value.length;report(offset);
      }
      if(offset!==size)throw Error('下载未完成');
    }catch(error){
      controller.abort();
      if(offset===size)break;
      if(offset>start)failures=0;
      if(++failures>3)throw Error('网络中断，计算组件未能下载完成。请重试或打开离线版。');
      progressListener?.('正在重新连接，保留已下载的计算组件…');
      await new Promise(resolve=>setTimeout(resolve,300*failures));
    }finally{clearTimeout(timer);}
  }
  return new Blob(chunks);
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
    const blob=await downloadBinary(url,part.size,n=>progress(name,n));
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
