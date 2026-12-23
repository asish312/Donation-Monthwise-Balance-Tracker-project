import {readFile} from 'node:fs/promises';
import vm from 'node:vm';

// Intentionally fictional data. Never read a workbook, secrets, or real donor names.
export const donorTypes=['Individual','Organization / Business','Hundi','Anonymous'];
export function makeEntries(now=new Date()){
  const entries=[];
  for(let offset=5;offset>=0;offset--){
    const month=new Date(Date.UTC(now.getUTCFullYear(),now.getUTCMonth()-offset,1));
    const key=month.toISOString().slice(0,7);
    const lastDay=offset===0?now.getUTCDate():new Date(Date.UTC(month.getUTCFullYear(),month.getUTCMonth()+1,0)).getUTCDate();
    for(let j=0;j<8;j++){
      const day=Math.min(lastDay,1+j*3),idx=entries.length+1;
      const donorType=donorTypes[(j+offset)%donorTypes.length];
      const cash=j%3===0?500+((idx*250)%2000):0;
      const bank=j%3!==0?1000+((idx*750)%6000):0;
      entries.push({rowNumber:idx+3,slNo:idx,date:key+'-'+String(day).padStart(2,'0'),donorName:'Sample donor '+String(idx).padStart(2,'0'),cash,bank,total:cash+bank,remarks:['Fictional community contribution','Fictional general fund','Fictional event contribution'][j%3],donorType});
    }
  }
  return entries;
}
export async function makeSnapshot(now=new Date()){
  const source=await readFile(new URL('../src/Code.gs',import.meta.url),'utf8');
  const ctx=vm.createContext({entries:makeEntries(now),donorTypes:[...donorTypes]});
  vm.runInContext(source,ctx,{timeout:1000,filename:'Code.gs'});
  // Execute only the existing pure aggregation function, with no Google services injected.
  return JSON.parse(JSON.stringify(vm.runInContext('buildAnalyticsPayload_(entries, donorTypes)',ctx,{timeout:1000})));
}
