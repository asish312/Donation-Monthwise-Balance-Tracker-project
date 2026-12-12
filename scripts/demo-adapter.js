/* Read-only public demo. No connection to Apps Script or real ledgers. */
(function(root){
  'use strict';
  function runner(read,ok=()=>{},fail=()=>{}){
    return new Proxy(Object.create(null),{get(_,key){
      if(key==='withSuccessHandler')return fn=>runner(read,fn,fail);
      if(key==='withFailureHandler')return fn=>runner(read,ok,fn);
      return ()=>Promise.resolve().then(()=>{
        if(key!=='getAppData')throw Error('Public demo: saving, deletion and server PDF export require your own private installation.');
        return read();
      }).then(data=>ok(JSON.parse(JSON.stringify(data))),fail);
    }});
  }
  if(typeof module==='object'&&module.exports)module.exports={runner};
  else{
    const values=new Map();
    root.DONATION_DEMO_STORAGE={getItem:k=>values.has(k)?values.get(k):null,setItem:(k,v)=>values.set(k,String(v)),removeItem:k=>values.delete(k)};
    root.google={script:{run:runner(async()=>{
      const res=await fetch('./data.json',{cache:'no-cache',credentials:'omit'});
      if(!res.ok)throw Error('Fictional demo data is unavailable.');
      return res.json();
    })}};
  }
})(typeof window==='undefined'?null:window);
