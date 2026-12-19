/* Separate from payment-file storage; update both snapshots in one transaction. */
(()=>{'use strict';
function run(current,replacement,previous){return new Promise((resolve,reject)=>{
 const request=indexedDB.open('gylsjqx-fulfillment-history',1);
 request.onupgradeneeded=()=>request.result.createObjectStore('snapshots');
 request.onerror=()=>reject(request.error);
 request.onblocked=()=>reject(Error('履约历史缓存被其他窗口占用，请关闭其他窗口后重试'));
 request.onsuccess=()=>{
  const db=request.result,tx=db.transaction('snapshots',current||replacement||previous?'readwrite':'readonly'),store=tx.objectStore('snapshots');
  let value,error;
  const read=store.get('history');
  read.onsuccess=()=>{try{const history=read.result?{...read.result,current:{...read.result.current,result:FulfillmentCore.currentScope(read.result.current.result)},previous:read.result.previous?{...read.result.previous,result:FulfillmentCore.currentScope(read.result.previous.result)}:null}:null;value=replacement||(previous?FulfillmentCore.replacePrevious(history,previous):current?FulfillmentCore.advance(history,current):history);if(current||replacement||previous)store.put(value,'history');}catch(e){error=e;tx.abort();}};
  tx.oncomplete=()=>{db.close();resolve(value);};
  tx.onabort=tx.onerror=()=>{db.close();reject(error||tx.error||Error('历史保存失败，请检查浏览器存储空间'));};
 };
});}
function referenceFile(key,action,value){return new Promise((resolve,reject)=>{
 const request=indexedDB.open('gylsjqx-fulfillment-history',1);
 request.onupgradeneeded=()=>request.result.createObjectStore('snapshots');
 request.onerror=()=>reject(request.error);
 request.onblocked=()=>reject(Error('参考文件缓存被其他窗口占用，请关闭其他窗口后重试'));
 request.onsuccess=()=>{
  const db=request.result;db.onversionchange=()=>db.close();
  try{
   const tx=db.transaction('snapshots',action==='get'?'readonly':'readwrite'),store=tx.objectStore('snapshots');
   // Keep the uploaded file separate from the fixed fulfillment comparison baseline.
   const operation=action==='get'?store.get(key):action==='put'?store.put(value,key):store.delete(key);
   let result;operation.onsuccess=()=>{result=operation.result;};
   tx.oncomplete=()=>{db.close();resolve(result);};
   tx.onerror=tx.onabort=()=>{db.close();reject(tx.error||Error('参考文件缓存失败，请检查浏览器存储空间'));};
  }catch(e){db.close();reject(e);}
 };
});}
window.FulfillmentCache={get:()=>run(),save:current=>run(current),replace:history=>run(null,history),replacePrevious:previous=>run(null,null,previous),
 getSupplierDivision:()=>referenceFile('supplier-division','get'),saveSupplierDivision:file=>referenceFile('supplier-division','put',file),removeSupplierDivision:()=>referenceFile('supplier-division','delete'),
 getSupplierDirectory:()=>referenceFile('supplier-directory','get'),saveSupplierDirectory:file=>referenceFile('supplier-directory','put',file),removeSupplierDirectory:()=>referenceFile('supplier-directory','delete'),
 getCheckSource:kind=>referenceFile('check-source-'+kind,'get'),saveCheckSource:(kind,file)=>referenceFile('check-source-'+kind,'put',file),removeCheckSource:kind=>referenceFile('check-source-'+kind,'delete'),
 getDimension:kind=>referenceFile('dimension-'+kind,'get'),saveDimension:(kind,file)=>referenceFile('dimension-'+kind,'put',file),removeDimension:kind=>referenceFile('dimension-'+kind,'delete')};
})();
