'use strict';

// Regions are expressed in units of page width. Walmart varies the page height.
async function walmartAmounts(jpeg, assets) {
  const core = await TesseractCore({wasmBinary: assets.wasm});
  core.FS.writeFile('eng.traineddata', new Uint8Array(assets.english));
  const api = new core.TessBaseAPI();
  const image = await createImageBitmap(new Blob([jpeg], {type: 'image/jpeg'}));
  const scale = image.width / 850;
  try {
    if (api.Init(null, 'eng', 1) !== 0) throw Error('识别组件无法初始化');
    const output = {};
    for (const [key,x,y,w,h] of [['paid',289,34,150,31],['opening',404,96,130,25],['reserve',404,124,130,25]]) {
      const canvas = new OffscreenCanvas(Math.round(w*scale),Math.round(h*scale));
      canvas.getContext('2d').drawImage(image,-Math.round(x*scale),-Math.round(y*scale));
      const png = await canvas.convertToBlob();
      core.FS.writeFile('/input',new Uint8Array(await png.arrayBuffer()));
      if (api.SetImageFile(1,0) !== 0) throw Error('无法读取金额区域');
      api.SetPageSegMode(7);
      api.SetVariable('tessedit_char_whitelist','−–-$0123456789,.');
      const text = api.GetUTF8Text().trim().replace(/\s/g,'').replace(/[−–]/g,'-');
      if (!/^-?\$[\d,]+\.\d{2}$/.test(text)) throw Error('未能读取结算金额 '+key+' '+text);
      output[key] = text.replace(/[$,]/g,'');
    }
    return output;
  } finally {
    image.close();
    api.End();

  }
}

let walmartModel;
function walmartOcrAssets(progress){
  if(!walmartModel)walmartModel=unpackWalmartOcr(progress).catch(error=>{
    walmartModel=null;throw error;
  });
  return walmartModel;
}
async function unpackWalmartOcr(progress){
  if(location.protocol==='file:')await loadScript('../app/browser/ocr/assets.js');
  else await loadOcrBundle('../app/browser/ocr/assets.js?v=ocr-v1',progress);
  const unpack = async value => {
    const bytes=typeof Uint8Array.fromBase64==='function'?Uint8Array.fromBase64(value):Uint8Array.from(atob(value),c=>c.charCodeAt(0));
    return new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
  };
  const {code,wasm,english}=globalThis.gcOcrAssets;
  const [source,binary,model]=await Promise.all([code,wasm,english].map(unpack));
  return {source:new TextDecoder().decode(source),wasm:binary,english:model};
}
