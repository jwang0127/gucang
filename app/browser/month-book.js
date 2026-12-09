'use strict';
const MonthBook=(()=>{
  const memory=new Map();
  let opening;
  function open(){
    if(!opening)opening=new Promise((resolve,reject)=>{
      const req=indexedDB.open('gucang-month-book',1);
      req.onupgradeneeded=()=>req.result.createObjectStore('records');
      req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error);
    });
    return opening;
  }
  async function put(kind,id,data){
    const key=kind+'/'+id;
    try{
      const db=await open();await new Promise((resolve,reject)=>{
        const tx=db.transaction('records','readwrite');tx.objectStore('records').put(data,key);
        tx.oncomplete=resolve;tx.onabort=tx.onerror=()=>reject(tx.error);
      });memory.delete(key);return true;
    }catch{memory.set(key,data);return false;}
  }
  async function all(){
    const entries=new Map();
    try{
      const db=await open();await new Promise((resolve,reject)=>{
        const req=db.transaction('records').objectStore('records').openCursor();
        req.onsuccess=()=>{const c=req.result;if(c){entries.set(c.key,c.value);c.continue();}else resolve();};
        req.onerror=()=>reject(req.error);
      });
    }catch{}
    return new Map([...entries,...memory]);
  }
  async function get(kind,id){
    const key=kind+'/'+id;
    if(memory.has(key))return memory.get(key);
    try{
      const db=await open();
      return await new Promise((resolve,reject)=>{
        const req=db.transaction('records').objectStore('records').get(key);
        req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error);
      });
    }catch{return null;}
  }
  return {put,all,get};
})();
