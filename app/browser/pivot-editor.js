'use strict';
const PivotEditor = (() => {
  const directory = new URL('.',document.currentScript.src||new URL(document.documentElement.dataset.browser,document.baseURI));
  let fallback;
  async function getAssets(){
    if(globalThis.gcAssets)return globalThis.gcAssets;
    if(canLoadParts())await prepareParts();
    else{
      if(!fallback)fallback=new Promise((resolve,reject)=>{
        const tag=document.createElement('script');
        tag.src=new URL('engine-data.js?v=job-progress-1&trace=1',directory);
        tag.onload=resolve;tag.onerror=()=>{tag.remove();reject(Error('计算组件读取失败'));};
        document.head.append(tag);
      }).catch(e=>{fallback=null;throw e;});
      await fallback;
    }
    return globalThis.gcAssets;
  }

  function workerMain(){
    const bytes=v=>typeof v==='string'?Uint8Array.from(atob(v),c=>c.charCodeAt(0)):v;
    let py;
    self.onmessage=async({data})=>{
      try{
        if(data.assets){
          const assets=data.assets;
          self.fetch=async r=>{
            const key=(typeof r==='string'?r:r.url||r.href).split('/').pop();
            if(!(key in assets))throw Error('缺少计算组件');
            return new Response(bytes(assets[key]),{headers:{'Content-Type':key.endsWith('.wasm')?'application/wasm':'application/octet-stream'}});
          };
          py=await loadPyodide({indexURL:'https://local.invalid/engine/',fullStdLib:false});
          py.unpackArchive(bytes(assets['app.zip']),'zip',{extractDir:'/'});
          py.FS.writeFile('/result.xlsx',new Uint8Array(await data.blob.arrayBuffer()));
          const options=JSON.parse(await py.runPythonAsync("import sys,json\nsys.path[:0]=['/app','/lib']\nimport pivot_editor\njson.dumps(pivot_editor.source_options('/result.xlsx'),ensure_ascii=False)"));
          postMessage({options});
        }else{
          py.globals.set('_progress',(step,message)=>postMessage({step,message}));
          py.globals.set('selection',JSON.stringify(data.selection));
          await py.runPythonAsync("pivot_editor.export('/result.xlsx',json.loads(selection),'/custom.xlsx',progress=_progress)");
          const bin=py.FS.readFile('/custom.xlsx');
          postMessage({bin},[bin.buffer]);
        }
      }catch(e){postMessage({error:String(e.message||e).split('\n').filter(Boolean).at(-1)});}
    };
  }

  function mount(parent,blob,name){
    const box=document.createElement('details');
    box.className='pivot-edit';
    box.innerHTML='<summary>自定义数据透视表</summary><p>选择底表、分组和数值。导出的 Excel 保留明细行，可双击汇总数查看依据。</p><div class="pivot-fields" hidden></div><p class="pivot-note" role="status"></p>';
    parent.append(box);
    const fields=box.querySelector('.pivot-fields'),note=box.querySelector('.pivot-note');
    function control(title){
      const label=document.createElement('label'),select=document.createElement('select');
      label.append(title,select);fields.append(label);return select;
    }
    const source=control('数据来源'),group=control('行分组'),value=control('汇总数值'),format=control('数字格式');
    for(const [label,id] of [['1,234.56','4'],['1,235','3'],['1234.56','2'],['1235','1']])format.add(new Option(label,id));
    const run=document.createElement('button');run.type='button';run.textContent='导出自定义透视 Excel';fields.append(run);
    let worker,url,fileUrl,options=[],version=0;
    const progress=createJobProgress({read:'读取底表',group:'按字段汇总',export:'生成 Excel'});
    function stop(){
      progress.hide();
      version++;worker?.terminate();worker=null;
      if(url)URL.revokeObjectURL(url);if(fileUrl)URL.revokeObjectURL(fileUrl);
      url=null;fileUrl=null;fields.hidden=true;
    }
    function fill(select,items){select.replaceChildren(...items.map(x=>new Option(x,x)));}
    function chooseGroup(){
      const opt=options[source.selectedIndex],old=group.value;
      fill(group,opt.fields.filter(f=>f!==value.value && !opt.measures.includes(f)));
      const preferred=[old,'SKU','商品简称','明细科目','物理仓','费用类别','Partner Item ID','归属 SKU'];
      const next=preferred.find(f=>[...group.options].some(o=>o.value===f));if(next)group.value=next;
      run.disabled=!group.value;
    }
    function chooseSource(){
      fill(value,options[source.selectedIndex].measures);chooseGroup();
    }
    source.onchange=chooseSource;value.onchange=chooseGroup;
    box.ontoggle=async()=>{
      stop();if(!box.open)return;
      const token=version;note.textContent='正在读取工作簿中的透视表来源…';
      try{
        const assets=await getAssets();
        if(version!==token||!box.isConnected)return;
        const code=['pyodide.asm.js','pyodide.js'].map(k=>typeof assets[k]==='string'?atob(assets[k]):assets[k]);
        url=URL.createObjectURL(new Blob([...code,'\n('+workerMain.toString()+')()'],{type:'text/javascript'}));
        worker=new Worker(url);
        worker.onerror=e=>{progress.fail(e.message||'生成失败');note.textContent=e.message||'读取失败，请合起后重试。';run.disabled=false;};
        worker.onmessage=({data})=>{
          if(data.step){progress.update(data.step,data.message);return;}
          if(data.error){progress.fail(data.error);note.textContent=data.error;run.disabled=false;return;}
          if(data.options){
            options=data.options;note.textContent=options.length?'':'本期工作簿没有可调整的透视数据。';
            if(!options.length)return;
            source.replaceChildren(...options.map((o,i)=>new Option(o.name,String(i))));
            chooseSource();fields.hidden=false;
          }else if(data.bin){
            if(fileUrl)URL.revokeObjectURL(fileUrl);
            fileUrl=URL.createObjectURL(new Blob([data.bin],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
            const a=document.createElement('a');a.href=fileUrl;a.download=name.replace(/\.xlsx$/i,'')+'_自定义透视.xlsx';
            a.textContent='下载自定义透视 Excel';note.replaceChildren(a);a.click();progress.done('自定义透视 Excel 已生成。');run.disabled=false;
          }
        };
        const pack={...assets};delete pack['pyodide.asm.js'];delete pack['pyodide.js'];
        worker.postMessage({assets:pack,blob});
      }catch(e){note.textContent=e.message;}
    };
    run.onclick=()=>{
      if(run.disabled)return;
      progress.start(fields,'正在读取所选工作表的明细…');
      const opt=options[source.selectedIndex];run.disabled=true;note.textContent='';
      worker.postMessage({selection:{file:name,source:opt.name,ref:opt.ref,group:group.value,value:value.value,format:format.value}});
    };
    box.dispose=stop;
  }
  function clear(parent){for(const box of parent.querySelectorAll('.pivot-edit')){box.dispose();box.remove();}}
  return {mount,clear};
})();
