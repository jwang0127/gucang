'use strict';
// Preserve saved links, including hashes changed while the home page is open.
function followWarehouseLink(){
  if(['#stock','#fee','#analysis'].includes(location.hash)){
    location.replace('warehouse.html'+(location.hash==='#stock'?'#stock':'#fee'));
  }
}
followWarehouseLink();
addEventListener('hashchange',followWarehouseLink);
document.addEventListener('DOMContentLoaded',()=>{
  const menu=document.querySelector('.resource-menu');
  document.addEventListener('click',event=>{if(!menu.contains(event.target))menu.open=false;});
  document.addEventListener('keydown',event=>{
    if(event.key==='Escape'&&menu.open){menu.open=false;menu.querySelector('summary').focus();}
  });
});
