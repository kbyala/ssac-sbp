import vm from 'node:vm';
import fs from 'node:fs';
import crypto from 'node:crypto';
export function createBackend(){
 const data=[];const cache=new Map();
 const sheet={deleteRow(row){data.splice(row-1,1)},getLastRow:()=>data.length,setFrozenRows(){},getRange(row,col,height,width){return {setFontWeight(){return this},setBackground(){return this},setFontColor(){return this},setNumberFormat(){return this},setValues(values){values.forEach((r,i)=>{data[row-1+i]??=[];r.forEach((v,j)=>data[row-1+i][col-1+j]=String(v).startsWith("'")?String(v).slice(1):v)});return this},getValues(){return Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>data[row-1+i]?.[col-1+j]??''))},getDisplayValues(){return this.getValues()}}}};
 const context=vm.createContext({console,ContentService:{MimeType:{JSON:'application/json'},createTextOutput(text){return {text,setMimeType(){return this}}}},SpreadsheetApp:{openById:()=>({getSheetByName:()=>sheet,insertSheet:()=>sheet}),flush(){}},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},CacheService:{getScriptCache:()=>({get(k){const v=cache.get(k);return v&&v.exp>Date.now()?v.value:null},put(k,value,ttl){cache.set(k,{value,exp:Date.now()+ttl*1000})},remove(k){cache.delete(k)}})},PropertiesService:{getScriptProperties:()=>({getProperty:()=>null})},Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},computeDigest:(_,value)=>[...crypto.createHash('sha256').update(value).digest()],getUuid:()=>crypto.randomUUID()}});
 vm.runInContext(fs.readFileSync(new URL('../Code.gs',import.meta.url),'utf8'),context);
 return {context,data,call(name,args=[]){return context[name](...args)}};
}
export const valid={type:'สามัญ',prefix:'นาย',firstName:'ทดสอบ',lastName:'ระบบ',birthDate:'1980-01-01',address:'ที่อยู่ทดสอบ',phone:'0812345678',email:'test@example.com',lineId:'',position:'ผู้อำนวยการสถานศึกษา',affiliation:'สพม.ยะลา',school:'โรงเรียนทดสอบ',workAddress:'ที่อยู่โรงเรียน',workPhone:'',province:'ยะลา',consent:true};
