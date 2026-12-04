(() => {
  'use strict';
  const $ = id => document.getElementById(id), C = window.KingdeePurchaseCore;
  const requiredKinds = ['division','orders','receipts','warehouses'], kinds = [...requiredKinds,'products'], tables = ['orders','receipts','deliveries'];
  const cachedKinds = new Set(['division','warehouses','products']);
  const labels = {division:'采购分工明细',orders:'金蝶采购订单',receipts:'金蝶采购入库单',warehouses:'仓库列表',products:'商品维度表'};
  const slots = Object.fromEntries(kinds.map(kind => [kind,{version:0,state:'empty',parsed:null,reference:'尚未上传',error:'',notice:''}]));
  const pages = {orders:0,receipts:0,deliveries:0,issues:0}, pageSize = 100;
  const esc = v => String(v ?? '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const display = v => typeof v === 'number' ? v.toFixed(2) : String(v ?? '');
  let result = null, exporting = false, issues = [], cacheQueue = Promise.resolve();
  const defaultSelections={order:['已审核'],creatorGroup:['采购履约'],supplierGroup:['内部交易供应商'],receipt:['已审核']};
  const filters = {
    month:{field:'reportMonth',key:'months',selection:[],values:[]},
    order:{field:'orderStatus',key:'orderStatuses',selection:null,values:[]},
    creatorGroup:{field:'orderCreatorGroup',key:'orderCreatorGroups',selection:null,values:[]},
    creator:{field:'orderCreator',key:'orderCreators',selection:null,values:[]},
    supplierGroup:{field:'supplierGroup',key:'supplierGroups',selection:null,values:[]},
    productGroup:{field:'productGroup',key:'productGroups',selection:null,values:[]},
    receipt:{field:'receiptStatus',key:'receiptStatuses',selection:null,values:[]},
    warehouse:{field:'warehouseType',key:'warehouseTypes',selection:null,values:[]}
  };
  for(const [name,selection] of Object.entries(defaultSelections))filters[name].selection=[...selection];
  if (!C || !window.KingdeePurchaseExport || !window.XLSX || !window.JSZip) {
    $('status').textContent='工具加载失败，请刷新页面后重试。'; return;
  }
  const rosterKey='gylsjqx-kingdee-purchase-fulfillment-creators';
  let fulfillmentCreators=[...C.DEFAULT_FULFILLMENT_CREATORS];
  try{
    const saved=window.localStorage.getItem(rosterKey);
    if(saved!==null){
      const names=JSON.parse(saved);
      if(!Array.isArray(names) || !names.length || names.some(name=>typeof name!=='string' || !name.trim()))throw Error('名单格式无效');
      fulfillmentCreators=[...new Set(names.map(name=>name.trim()))];
    }
  }catch(_error){$('fulfillmentRosterStatus').textContent='人员名单无法恢复，已使用默认名单；请核实后重新保存。';}
  function showRoster(){
    $('fulfillmentNames').value=fulfillmentCreators.join('\n');
    $('fulfillmentRosterSummary').textContent='维护采购履约人员（'+fulfillmentCreators.length+' 人）';
  }
  showRoster();
  const supplierRosterKey='gylsjqx-kingdee-purchase-internal-suppliers';
  const uniqueSuppliers=names=>[...new Map(names.map(name=>[name.normalize('NFKC').replace(/\s+/g,'').toUpperCase(),name.trim()])).values()];
  let internalSuppliers=[...C.DEFAULT_INTERNAL_SUPPLIERS];
  try{
    const saved=window.localStorage.getItem(supplierRosterKey);
    if(saved!==null){
      const names=JSON.parse(saved);
      if(!Array.isArray(names) || names.some(name=>typeof name!=='string' || !name.trim()))throw Error('名单格式无效');
      internalSuppliers=uniqueSuppliers(names);
    }
  }catch(_error){$('supplierRosterStatus').textContent='供应商名单无法恢复，已使用默认名单；请核实后重新保存。';}
  function showSupplierRoster(){
    $('internalSupplierNames').value=internalSuppliers.join('\n');
    $('supplierRosterSummary').textContent='维护内部交易供应商（'+internalSuppliers.length+' 家）';
  }
  showSupplierRoster();
  filters.month.selection=[C.previousMonth()];
  const selectedMonths = () => filters.month.selection ?? filters.month.values;
  const validMonth = () => selectedMonths().length>0 && selectedMonths().every(month=>/^[1-9]\d{3}-(0[1-9]|1[0-2])$/.test(month));
  const sourcesReady = () => requiredKinds.every(kind=>slots[kind].state==='ready') && ['empty','ready'].includes(slots.products.state);
  const canDownload = () => !!result && !result.errors.length && validMonth() && sourcesReady();

  function cache(kind, operation, record, valid = () => true) {
    // Only reference tables may enter persistent storage.
    if (!cachedKinds.has(kind)) return Promise.reject(Error('该文件不允许缓存'));
    const task=cacheQueue.then(()=>{
      if (!valid()) return undefined;
      return new Promise((resolve,reject)=>{
        if (!window.indexedDB) { reject(Error('当前浏览器无法保存文件缓存')); return; }
        const request=window.indexedDB.open('gylsjqx-kingdee-purchase-reference-files',1);
        request.onupgradeneeded=()=>request.result.createObjectStore('files');
        request.onerror=()=>reject(request.error || Error('无法打开文件缓存'));
        request.onblocked=()=>reject(Error('文件缓存被其他窗口占用，请关闭相关页面后重试'));
        request.onsuccess=()=>{
          const db=request.result;
          if (!valid()) { db.close(); resolve(); return; }
          let value;
          try {
            const tx=db.transaction('files',operation==='get'?'readonly':'readwrite'),store=tx.objectStore('files');
            const req=operation==='get'?store.get(kind):operation==='put'?store.put(record,kind):store.delete(kind);
            req.onsuccess=()=>{value=req.result;};
            tx.oncomplete=()=>{db.close();resolve(value);};
            tx.onerror=tx.onabort=()=>{db.close();reject(tx.error || Error('文件缓存操作失败'));};
          } catch(error) {db.close();reject(error);}
        };
      });
    });
    cacheQueue=task.catch(()=>{});return task;
  }
  const invalidationKey = kind => 'gylsjqx-kingdee-purchase-cache-invalid-'+kind;
  function invalidate(kind) {
    const marker={id:Date.now()+':'+Math.random(),persisted:false};
    try {
      if(!window.localStorage)throw Error('浏览器未提供本地存储');
      window.localStorage.setItem(invalidationKey(kind),marker.id);marker.persisted=true;
    } catch(error) { marker.error=error.message; }
    return marker;
  }
  function clearInvalidation(kind,marker,current) {
    if(!marker?.persisted || !current())return;
    // A completed old request must not clear a newer upload's invalidation marker.
    if(window.localStorage.getItem(invalidationKey(kind))===marker.id)window.localStorage.removeItem(invalidationKey(kind));
  }
  function cacheFailure(error,marker) {
    return error.message+(marker?.persisted?'；已停用旧缓存，请重新上传或重试清除。':'；无法保存缓存失效标记，旧缓存可能仍存在。请恢复浏览器存储后重新上传或清除缓存。');
  }
  function controls() {
    for(const kind of kinds){
      $(kind+'File').disabled=exporting;
      $('clear-'+kind).hidden=slots[kind].state==='empty';
      $('clear-'+kind).disabled=exporting;
    }
    for(const id of ['fulfillmentNames','saveFulfillmentNames','internalSupplierNames','saveInternalSuppliers',...Object.values(filters).map(filter=>filter.field)]) $(id).disabled=exporting;
    $('productGroup').disabled=exporting || slots.products.state!=='ready';
    if(slots.products.state!=='ready')$('productGroupSummary').textContent='上传商品维度后筛选';
    $('download').disabled=exporting || !canDownload();
  }
  function preview(kind) {
    const rows=result?.[kind]?.rows || [], count=Math.max(1,Math.ceil(rows.length/pageSize));
    pages[kind]=Math.min(pages[kind],count-1);
    const slice=rows.slice(pages[kind]*pageSize,(pages[kind]+1)*pageSize);
    $(kind+'Count').textContent=`（${rows.length} 条）`;
    $(kind+'Preview').innerHTML='<table><thead><tr>'+C.HEADERS[kind].map(h=>'<th scope="col">'+esc(h)+'</th>').join('')+'</tr></thead><tbody>'+slice.map(row=>'<tr>'+row.map((v,c)=>'<td'+(kind==='deliveries' && ['采购日期','约定交货日期'].includes(C.HEADERS[kind][c])?' class="date-list"':'')+'>'+esc(display(v))+'</td>').join('')+'</tr>').join('')+'</tbody></table>'+(rows.length?'':'<p class="muted">暂无记录，下载仍保留表头。</p>');
    $(kind+'Page').textContent=`第 ${pages[kind]+1} / ${count} 页`;
    $(kind+'Prev').disabled=pages[kind]===0;$(kind+'Next').disabled=pages[kind]+1>=count;
  }
  function renderIssues() {
    const count=Math.max(1,Math.ceil(issues.length/pageSize));pages.issues=Math.min(pages.issues,count-1);
    $('issues').replaceChildren();
    for(const item of issues.slice(pages.issues*pageSize,(pages.issues+1)*pageSize)){
      const li=document.createElement('li');li.textContent=item.text;if(item.error)li.className='error';$('issues').append(li);
    }
    $('issueCount').textContent=String(issues.length);$('issuePanel').hidden=!issues.length;
    if(issues.some(item=>item.error))$('issuePanel').open=true;
    $('issuesPage').textContent=`第 ${pages.issues+1} / ${count} 页`;
    $('issuesPrev').disabled=pages.issues===0;$('issuesNext').disabled=pages.issues+1>=count;
  }
  function filterOptions(name, values=[]) {
    const filter=filters[name],previous=filter.selection;
    if(defaultSelections[name])values=[...new Set([...values,...(filter.selection || [])])];
    filter.values=values;
    if(filter.selection!==null){
      filter.selection=filter.selection.filter(value=>values.includes(value));
      // 分类或人员名单改变后，已选人员全部失效时恢复全部；主动清空仍保留。
      if(name==='creator' && previous.length && !filter.selection.length)filter.selection=null;
    }
    const selected=new Set(filter.selection ?? values);
    $(name+'Summary').textContent=filter.selection===null || (values.length && selected.size===values.length)?'全部':selected.size?'已选 '+selected.size+' 项':'未选'+(name==='warehouse'?'仓库':name==='creator'?'创建人':name.endsWith('Group')?'分类':'状态');
    if(defaultSelections[name] && filter.selection!==null && selected.size===1)$(name+'Summary').textContent=[...selected][0];
    if(name==='month')$(name+'Summary').textContent=filter.selection===null?'全部':selected.size===1?[...selected][0].replace('-','年')+'月':selected.size?'已选 '+selected.size+' 个月':'未选月份';
    $(name+'Choices').replaceChildren();
    for(const value of values){
      const label=document.createElement('label'),input=document.createElement('input'),text=document.createElement('span');
      input.type='checkbox';input.value=value;input.checked=selected.has(value);text.textContent=name==='month'?value.replace('-','年')+'月':value;
      label.append(input,text);$(name+'Choices').append(label);
    }
    return JSON.stringify(previous)!==JSON.stringify(filter.selection);
  }
  function settings(){return {fulfillmentCreators,internalSuppliers,...Object.fromEntries(Object.values(filters).map(filter=>[filter.key,filter.key==='months'?selectedMonths():filter.selection]))};}
  function refresh(resetPages=false) {
    if(resetPages)for(const key of Object.keys(pages))pages[key]=0;
    result=null;issues=[];
    const monthValues=[...new Set([C.previousMonth(),...(filters.month.selection || []),...['orders','receipts'].flatMap(kind=>(slots[kind].parsed?.rows || []).map(row=>row.date?.slice(0,7)).filter(month=>/^[1-9]\d{3}-(0[1-9]|1[0-2])$/.test(month || '')))])].sort();
    filterOptions('month',monthValues);
    for(const kind of kinds){
      const slot=slots[kind];$(kind+'Reference').textContent=slot.reference;
      if(slot.error)issues.push({error:true,text:labels[kind]+'：'+slot.error});
      if(slot.notice)issues.push({error:false,text:labels[kind]+'：'+slot.notice});
    }
    const reading=kinds.some(kind=>slots[kind].state==='reading');
    if(sourcesReady() && validMonth()){
      try {
        const sources=Object.fromEntries(kinds.filter(kind=>slots[kind].state==='ready').map(kind=>[kind,slots[kind].parsed]));
        result=C.build(sources,settings());
        let changed=false;
        for(const [name,filter] of Object.entries(filters))if(name!=='month')changed=filterOptions(name,result.filters?.[filter.key]) || changed;
        if(changed)result=C.build(sources,settings());
        issues.push(...result.errors.map(text=>({error:true,text})),...result.warnings.map(text=>({error:false,text})));
      } catch(error) { result=null;issues.push({error:true,text:'整理失败：'+error.message}); }
    }
    if(!result)for(const kind of kinds){
      const parsed=slots[kind].parsed;
      if(parsed)issues.push(...parsed.errors.map(text=>({error:true,text})),...parsed.warnings.map(text=>({error:false,text})));
    }
    for(const kind of tables)preview(kind);
    renderIssues();$('result').hidden=!result;
    const stats=result?.stats;
    $('ordersStats').textContent=stats?`来源订单 ${stats.orderCount} 条；采购数量 ${display(stats.purchaseQty)}；交付数量 ${display(stats.deliveredQty)}；未交付数量 ${display(stats.remainingQty)}`:'';
    $('receiptsStats').textContent=stats?`来源入库 ${stats.receiptCount} 条；采购入库 ${display(stats.purchaseReceiptQty)}；内部交易入库 ${display(stats.internalReceiptQty)}；入库合计 ${display(stats.receiptQty)}`:'';
    if(reading)$('status').textContent='正在读取文件，请稍候…';
    else if(issues.some(item=>item.error))$('status').textContent='存在读取或数量错误，当前不能下载。请查看核对提示并重新上传修正后的文件。';
    else if(!validMonth())$('status').textContent='请至少选择一个有效的汇总月份。';
    else if(!result)$('status').textContent='请上传四份必需文件；采购分工明细、仓库列表和商品维度表可自动恢复，订单和入库单每次重新上传。商品维度表可选，用于成品／配件筛选。';
    else $('status').textContent=`整理完成：${stats.orderCount} 条采购订单明细、${stats.receiptCount} 条入库明细。${issues.length?'请查看核对提示；可以下载。':'可以下载。'}`;
    controls();
  }
  function resetFilter(kind){
    const names={orders:['order','creatorGroup','creator','supplierGroup','productGroup'],receipts:['receipt','warehouse','supplierGroup','productGroup'],warehouses:['warehouse'],products:['productGroup']}[kind] || [];
    for(const name of names){filters[name].selection=defaultSelections[name]?[...defaultSelections[name]]:null;filterOptions(name);$(name+'Filter').open=false;}
  }
  async function parseFile(kind,bytes,filename) {
    let book;
    try{book=await C.readBook(bytes);}catch(_){throw Error('文件无法读取，请用 WPS/Excel 重新另存为 .xlsx 后上传。');}
    return C.readSource(book,kind,filename);
  }
  for(const kind of kinds){
    const slot=slots[kind];
    $(kind+'File').addEventListener('change',async()=>{
      const file=$(kind+'File').files?.[0];if(!file || exporting)return;
      const version=++slot.version,current=()=>version===slot.version;
      const marker=cachedKinds.has(kind)?invalidate(kind):null;
      const referenceTime=new Date().toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false});
      Object.assign(slot,{state:'reading',parsed:null,error:'',notice:'',reference:file.name+'\n引用时间：'+referenceTime});
      resetFilter(kind);refresh(true);
      const removing=cachedKinds.has(kind)?cache(kind,'delete',null,current).then(()=>clearInvalidation(kind,marker,current)).catch(error=>{if(current())slot.notice='旧缓存清除失败：'+cacheFailure(error,marker);}):Promise.resolve();
      try{
        if(file.size>60*1024*1024)throw Error('文件超过60 MB，请缩小后重新上传');
        const bytes=await file.arrayBuffer();if(!current())return;
        const parsed=await parseFile(kind,bytes,file.name);if(!current())return;
        slot.parsed=parsed;slot.state='ready';
        await removing;if(!current())return;
        if(cachedKinds.has(kind) && !parsed.errors.length){
          try{await cache(kind,'put',{filename:file.name,bytes,referenceTime},current);clearInvalidation(kind,marker,current);if(current())slot.notice='';}
          catch(error){if(current())slot.notice='本次文件可用，但未保存缓存：'+cacheFailure(error,marker);}
        }
      }catch(error){if(!current())return;slot.state='error';slot.parsed=null;slot.error=file.name+'：'+error.message;await removing;}
      if(!current())return;$(kind+'File').value='';refresh(true);
    });
    $('clear-'+kind).addEventListener('click',async()=>{
      if(exporting)return;
      const version=++slot.version,current=()=>version===slot.version;
      const marker=cachedKinds.has(kind)?invalidate(kind):null;
      Object.assign(slot,{state:'empty',parsed:null,error:'',notice:'',reference:'尚未上传'});$(kind+'File').value='';resetFilter(kind);refresh(true);
      if(cachedKinds.has(kind)){
        try{await cache(kind,'delete',null,current);clearInvalidation(kind,marker,current);}catch(error){if(current()){slot.notice='缓存未能清除：'+cacheFailure(error,marker);slot.state='error';}}
        if(current())refresh();
      }
    });
  }
  $('saveFulfillmentNames').addEventListener('click',()=>{
    if(exporting)return;
    const names=[...new Set($('fulfillmentNames').value.split(/[\r\n,，、;；]+/).map(name=>name.trim()).filter(Boolean))];
    if(!names.length){$('fulfillmentRosterStatus').textContent='请至少保留一位人员；当前生效名单未更改。';return;}
    fulfillmentCreators=names;showRoster();
    try{
      window.localStorage.setItem(rosterKey,JSON.stringify(names));
      $('fulfillmentRosterStatus').textContent='已保存 '+names.length+' 位人员，本次结果已按新名单分类；下次打开自动恢复。';
    }catch(_error){$('fulfillmentRosterStatus').textContent='本次名单已生效，但浏览器未能保存；下次打开需重新填写。';}
    refresh(true);
  });
  $('saveInternalSuppliers').addEventListener('click',()=>{
    if(exporting)return;
    // Company names may contain commas; use one complete supplier name per line.
    internalSuppliers=uniqueSuppliers($('internalSupplierNames').value.split(/[\r\n]+/).map(name=>name.trim()).filter(Boolean));
    showSupplierRoster();
    try{
      window.localStorage.setItem(supplierRosterKey,JSON.stringify(internalSuppliers));
      $('supplierRosterStatus').textContent='已保存 '+internalSuppliers.length+' 家内部交易供应商，三张结果表已重新分类；下次打开自动恢复。';
    }catch(_error){$('supplierRosterStatus').textContent='本次名单已生效，但浏览器未能保存；下次打开需重新填写。';}
    refresh(true);
  });
  for(const [name,filter] of Object.entries(filters)){
    $(filter.field).addEventListener('change',event=>{
      const input=event.target;if(input.type!=='checkbox' || exporting)return;
      const selected=new Set(filter.selection ?? filter.values);
      if(input.checked)selected.add(input.value);else selected.delete(input.value);
      filter.selection=[...selected];refresh(true);
    });
    for(const [suffix,selection] of [['All',null],['None',[]]])$(name+suffix).addEventListener('click',()=>{
      if(exporting)return;
      filter.selection=selection;filterOptions(name,filter.values);refresh(true);
    });
  }
  function closeOutsideFilters(event){
    for(const name of Object.keys(filters)){
      const panel=$(name+'Filter');if(!panel.contains(event.target))panel.open=false;
    }
  }
  document.addEventListener('click',closeOutsideFilters,true);
  // 首页同源内嵌时，点击侧栏等父页面区域也收起选项。
  try{if(window.parent?.document && window.parent.document!==document)window.parent.document.addEventListener('click',closeOutsideFilters,true);}catch(_error){}
  for(const kind of [...tables,'issues'])for(const [suffix,delta] of [['Prev',-1],['Next',1]])$(kind+suffix).addEventListener('click',()=>{
    pages[kind]=Math.max(0,pages[kind]+delta);if(kind==='issues')renderIssues();else preview(kind);
  });
  $('download').addEventListener('click',async()=>{
    if(exporting || !canDownload())return;
    exporting=true;controls();$('status').textContent='正在生成 Excel…';let url;
    try{
      const filename=C.filename(selectedMonths()),bytes=await window.KingdeePurchaseExport(result);
      url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
      // 同源首页内嵌时由主文档触发下载，兼容不接收子框架下载的浏览器。
      let downloadDocument=document;
      try{if(window.parent?.document?.body)downloadDocument=window.parent.document;}catch(_error){}
      const link=downloadDocument.createElement('a');link.href=url;link.download=filename;downloadDocument.body.append(link);link.click();link.remove();$('status').textContent='已生成：'+filename;
    }catch(error){$('status').textContent='导出失败：'+error.message+'。可以重新下载。';}
    finally{if(url)setTimeout(()=>URL.revokeObjectURL(url),1000);exporting=false;controls();}
  });
  for(const name of Object.keys(defaultSelections))filterOptions(name);
  refresh();
  for(const kind of cachedKinds){
    const slot=slots[kind],version=slot.version,current=()=>version===slot.version;
    slot.state='reading';slot.reference='正在恢复已保存的文件…';refresh();
    (async()=>{
      let marker;
      try{
        if(!window.localStorage)throw Error('无法检查缓存失效标记');
        const invalid=window.localStorage.getItem(invalidationKey(kind));
        if(invalid){marker={id:invalid,persisted:true};throw Error('上次替换或清除未完成，旧缓存已停用');}
        const saved=await cache(kind,'get',null,current);if(!current())return;
        if(!saved){slot.state='empty';slot.reference='尚未上传';return;}
        if(!saved.filename || !saved.bytes || !saved.referenceTime)throw Error('已保存文件信息不完整');
        slot.reference=saved.filename+'\n引用时间：'+saved.referenceTime+'\n已从浏览器恢复';
        const parsed=await parseFile(kind,saved.bytes,saved.filename);if(!current())return;
        if(parsed.errors.length)throw Error(parsed.errors.join('；'));
        slot.parsed=parsed;slot.state='ready';
      }catch(error){
        if(!current())return;slot.state='error';slot.parsed=null;slot.error='缓存恢复失败，请重新上传：'+error.message;slot.reference='缓存不可用，请重新上传';
        marker ||= invalidate(kind);
        try{await cache(kind,'delete',null,current);clearInvalidation(kind,marker,current);}
        catch(removalError){if(current())slot.notice='旧缓存清除失败：'+cacheFailure(removalError,marker);}
      }finally{if(current())refresh(true);}
    })();
  }
})();
