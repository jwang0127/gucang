'use strict';
const FeeMapping=(()=>{
  const chooser=document.getElementById('feeMappingFile');
  const clear=document.getElementById('feeMappingClear');
  const status=document.getElementById('feeMappingStatus');
  const ready=MonthBook.get('settings','sales-fee-accounts');
  let saving;
  let file;
  function display(saved=true){
    status.textContent=file
      ? (saved?'当前浏览器共用 · ':'本页临时使用 · ')+file.name
      : '选择《销售费用科目映射.xlsx》后，各月结入口共用。';
    clear.hidden=!file;
  }
  ready.then(saved=>{if(file===undefined){file=saved||null;display();}});
  async function select(value){
    file=value;display();
    saving=MonthBook.put('settings','sales-fee-accounts',value);
    const saved=await saving;
    if(file===value)display(saved);
  }
  chooser.addEventListener('change',()=>{
    const selected=chooser.files[0];
    chooser.value='';
    if(selected)select(selected);
  });
  clear.addEventListener('click',()=>select(null));
  async function selected(){
    await ready;
    await saving;
    file=await MonthBook.get('settings','sales-fee-accounts');
    display((await saving)!==false);
    return file;
  }
  window.addEventListener('pageshow',event=>{if(event.persisted)selected();});
  return {selected};
})();
