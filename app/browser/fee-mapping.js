'use strict';
const FeeMapping=(()=>{
  const chooser=document.getElementById('feeMappingFile');
  const choose=document.getElementById('feeMappingChoose');
  const clear=document.getElementById('feeMappingClear');
  const status=document.getElementById('feeMappingStatus');
  const ready=MonthBook.get('settings','sales-fee-accounts');
  let saving;
  let file;
  function display(saved=true){
    status.textContent=file
      ? (saved?'自定义底表（各入口共用）':'临时底表（仅本页）')+' '+file.name
      : (saved?'已启用内置映射，各月结入口共用。':'本页已恢复内置映射，浏览器未保存设置。');
    status.dataset.source=file?'custom':'builtin';
    clear.hidden=!file;
  }
  ready.then(saved=>{if(file===undefined){file=saved||null;display();}});
  async function select(value){
    file=value;display();
    saving=MonthBook.put('settings','sales-fee-accounts',value);
    const saved=await saving;
    if(file===value)display(saved);
  }
  choose.addEventListener('click',()=>chooser.click());
  chooser.addEventListener('change',()=>{
    const selected=chooser.files[0];
    chooser.value='';
    if(selected)select(selected);
  });
  clear.addEventListener('click',()=>{select(null);choose.focus();});
  async function selected(){
    await ready;
    await saving;
    file=await MonthBook.get('settings','sales-fee-accounts');
    display((await saving)!==false);
    return file;
  }
  window.addEventListener('pageshow',event=>{if(event.persisted)selected();});
  window.addEventListener('focus',()=>selected());
  return {selected};
})();
