'use strict';
importScripts('vendor/jszip.min.js','supplier-balances-core.js','supplier-balances-read.js');
self.onmessage=async({data})=>{
  try{
    const source=await SupplierBalancesRead.read(await data.file.arrayBuffer(),data.role,data.file.name,message=>self.postMessage({progress:message}));
    self.postMessage({source});
  }catch(error){self.postMessage({error:error.message||'文件读取失败，请重新上传。'});}
};
