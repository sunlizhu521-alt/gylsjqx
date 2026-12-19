(() => {
'use strict';
const $=id=>document.getElementById(id),C=window.FulfillmentCheckCore,D=window.FulfillmentDimensions,Cache=window.FulfillmentCache;
const sources={purchase:null,fulfillment:null};
const refMeta={
 directory:{label:'供应商名录',load:()=>Cache?.getSupplierDirectory(),save:f=>Cache?.saveSupplierDirectory(f),remove:()=>Cache?.removeSupplierDirectory(),parse:(book,name)=>{const parsed=C.supplierDirectory({book,filename:name});return {book,filename:name,count:parsed.full.size};}},
 product:{label:'商品维度表',load:()=>Cache?.getDimension('product'),save:f=>Cache?.saveDimension('product',f),remove:()=>Cache?.removeDimension('product'),parse:(book,name)=>{const parsed=D.parse(book,'product',name);return {...parsed,count:parsed.records.length};}},
 roster:{label:'花名册',load:()=>Cache?.getDimension('roster'),save:f=>Cache?.saveDimension('roster',f),remove:()=>Cache?.removeDimension('roster'),parse:(book,name)=>{const parsed=D.parse(book,'roster',name);return {...parsed,count:parsed.records.length};}},
 channels:{label:'销售分渠道维度表',load:()=>Cache?.getDimension('channels'),save:f=>Cache?.saveDimension('channels',f),remove:()=>Cache?.removeDimension('channels'),parse:(book,name)=>{const parsed=D.parse(book,'channels',name);return {...parsed,count:parsed.records.length};}}
};
const refs=Object.fromEntries(Object.keys(refMeta).map(k=>[k,{file:null,data:null,cached:false,busy:true}]));
const failures={},versionKey='fulfillment-check-export-versions',memoryVersions={};
let result=null,busy=false,decisions={},page=0;
const formatTime=iso=>new Date(iso).toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false});
const anyBusy=()=>busy||Object.values(refs).some(slot=>slot.busy);
function controls(){
 const loading=anyBusy();
 for(const kind of Object.keys(sources)){$(kind+'File').disabled=loading;$(kind+'Clear').disabled=loading;}
 for(const kind of Object.keys(refs)){$(kind+'File').disabled=loading;$(kind+'Clear').disabled=loading;}
 for(const select of $('choices').querySelectorAll('select'))select.disabled=loading;
 $('download').disabled=loading||!result?.canExport;
}
function clearResult(){
 result=null;decisions={};page=0;
 $('preview').replaceChildren();$('choices').replaceChildren();$('directoryWarnings').replaceChildren();$('dimensionWarnings').replaceChildren();
 $('result').hidden=$('choicePanel').hidden=$('directoryWarningPanel').hidden=$('dimensionWarningPanel').hidden=true;
 controls();
}
function table(){
 const view=$('view').value;
 const config={
  summary:{rows:result.summary,headers:C.SUMMARY,wrap:new Set(['金蝶四态分布','采购单据编号','履约采购订单号','建议金蝶更新动作'])},
  detail:{rows:result.detail,headers:C.DETAIL,wrap:new Set(['采购单据编号','履约采购订单号','金蝶采购订单组成','金蝶四态分布','采购来源','履约来源','匹配及维度依据','需要处理'])},
  orderDetail:{rows:result.orderDetail,headers:C.ORDER_DETAIL,wrap:new Set(['四态口径与更新建议','采购来源'])}
 }[view]||{rows:result.summary,headers:C.SUMMARY,wrap:new Set()};
 const {rows,headers,wrap}=config;
 const pages=Math.max(1,Math.ceil(rows.length/100));page=Math.max(0,Math.min(page,pages-1));
 const table=document.createElement('table'),head=table.createTHead().insertRow(),body=table.createTBody();
 for(const label of headers){const th=document.createElement('th');th.scope='col';th.textContent=label;head.append(th);}
 for(const values of rows.slice(page*100,(page+1)*100)){
  const row=body.insertRow();
  values.forEach((v,c)=>{const td=row.insertCell();td.textContent=v??'';if(wrap.has(headers[c]))td.className='note';});
 }
 $('preview').replaceChildren(table);$('pageInfo').textContent=`第 ${page+1} / ${pages} 页，共 ${rows.length} 条`;$('previous').disabled=page===0;$('next').disabled=page===pages-1;
}
function choices(){
 $('choices').replaceChildren();$('choicePanel').hidden=!result.choices.length;$('choiceTitle').textContent=`供应商对应待确认（${result.choices.length} 项，可保留待核对下载）`;
 for(const item of result.choices){
  const card=document.createElement('div'),label=document.createElement('label'),select=document.createElement('select'),p=document.createElement('p');label.textContent=item.label+'：'+item.reason;
  select.append(new Option('保留待核对',''));for(const candidate of item.candidates)select.append(new Option(candidate.label,candidate.value));
  select.setAttribute('aria-label',item.label+'对应采购供应商');label.append(select);card.append(label);
  p.textContent='履约来源：'+item.sources.slice(0,8).join('；')+(item.sources.length>8?` 等 ${item.sources.length} 行`:'')+'\n'+item.candidates.map(c=>c.label+'：'+(c.sources.join('；')||'名称唯一包含候选')).join('\n');card.append(p);
  select.addEventListener('change',()=>{if(select.value)decisions[item.supplier]=select.value;else delete decisions[item.supplier];calculate();});$('choices').append(card);
 }
 if(Object.keys(decisions).length){const reset=document.createElement('button'),confirmed=document.createElement('p');confirmed.textContent='本次已确认：'+Object.entries(decisions).map(([from,to])=>from+' → '+to).join('；');reset.className='secondary';reset.textContent='清除本次供应商确认';reset.onclick=()=>{decisions={};calculate();};$('choices').prepend(confirmed,reset);$('choicePanel').hidden=false;}
}
function calculate(){
 if(Object.values(failures).some(Boolean)){clearResult();$('status').textContent='读取失败：'+Object.values(failures).filter(Boolean).join('；')+'。请重新上传或移除失败文件。';return;}
 if(!sources.purchase||!sources.fulfillment){$('status').textContent=anyBusy()?'正在恢复参考维度表缓存…':'请上传采购订单和订单履约表。';controls();return;}
 try{
  result=C.build({
   purchase:sources.purchase,
   fulfillment:sources.fulfillment,
   directory:refs.directory.data,
   product:refs.product.data,
   roster:refs.roster.data,
   channels:refs.channels.data,
   decisions
  });
  page=0;
  $('directoryWarnings').replaceChildren();
  for(const text of result.directoryWarnings){const li=document.createElement('li');li.textContent=text;$('directoryWarnings').append(li);}
  $('directoryWarningPanel').hidden=!result.directoryWarnings.length;
  $('dimensionWarnings').replaceChildren();
  for(const text of result.dimensionWarnings){const li=document.createElement('li');li.textContent=text;$('dimensionWarnings').append(li);}
  $('dimensionWarningPanel').hidden=!result.dimensionWarnings.length;
  const s=result.stats,sc=s.stateCounts||{};
  const stateSummary=`四态：未关闭+正常 ${sc['未关闭+正常']||0}，未关闭+业务关闭 ${sc['未关闭+业务关闭']||0}，已关闭+正常 ${sc['已关闭+正常']||0}，已关闭+业务关闭 ${sc['已关闭+业务关闭']||0}`;
  $('counts').textContent=`采购 ${s.purchase} 条（未关闭 ${s.open}，已关闭 ${s.closed}；${stateSummary}）；履约 ${s.fulfillment} 条；核心维度共 ${s.totalGroups} 组（一致 ${s.matched}，差异或待核对 ${result.detail.length}，涉及金蝶订单明细 ${s.orderDetailCount} 条）。`;
  $('result').hidden=false;choices();table();$('status').textContent='核对完成，可下载。待核对数量及单边记录未按零处理。';
 }catch(e){clearResult();$('status').textContent='核对失败：'+e.message;}
 controls();
}
function showRef(kind,note=''){
 const slot=refs[kind],input=$(kind+'File'),ref=$(kind+'Reference'),clear=$(kind+'Clear');
 input.value='';
 if(slot.file&&slot.data){
  try{const dt=new DataTransfer();dt.items.add(new File([slot.file.bytes],slot.file.name,{lastModified:slot.file.lastModified}));input.files=dt.files;}catch(_){}
  ref.textContent=`当前引用：${slot.file.name}\n已读取 ${slot.data.count} 条记录。\n缓存时间：${formatTime(slot.file.savedAt)}\n${note||'已自动缓存到浏览器，刷新后恢复。'}`;
 }else{
  ref.textContent=note||'尚未引用文件（可选）';
 }
 clear.hidden=!slot.cached&&!failures[kind];
}
function checkRefFile(file){
 if(!/\.(xlsx|xls)$/i.test(file?.name||''))throw Error('请选择 .xlsx 或 .xls 文件');
 if(!(file.bytes instanceof ArrayBuffer)||!file.bytes.byteLength)throw Error('文件为空或缓存内容无效');
 if(file.bytes.byteLength>60*1024*1024)throw Error('文件超过 60 MB，请缩小后重试');
 const book=XLSX.read(file.bytes,{type:'array',cellNF:true,cellFormula:true,sheetStubs:true});
 if(!book.SheetNames?.length)throw Error('文件中没有工作表');
 return book;
}
for(const kind of Object.keys(sources)){
 $(kind+'File').addEventListener('change',async()=>{
  clearResult();sources[kind]=null;delete failures[kind];const file=$(kind+'File').files[0];$(kind+'Clear').hidden=!file;
  if(!file){$(kind+'Reference').textContent='尚未引用文件';calculate();return;}
  busy=true;controls();$(kind+'Reference').textContent=file.name+'\n引用时间：'+formatTime(new Date().toISOString());$('status').textContent='正在读取并核对…';
  try{
   if(!/\.xlsx$/i.test(file.name))throw Error('请上传 .xlsx 原文件，以保留原工作表');if(file.size>60*1024*1024)throw Error('文件超过 60 MB，请缩小后上传');
   const bytes=await file.arrayBuffer(),zip=await JSZip.loadAsync(bytes);if(!zip.file('xl/workbook.xml'))throw Error('不是有效的 Excel 工作簿');
   const book=XLSX.read(bytes,{type:'array',cellNF:true,cellFormula:true,sheetStubs:true});
   sources[kind]={bytes,book,filename:file.name};calculate();
  }catch(e){failures[kind]=file.name+'：'+e.message;clearResult();$('status').textContent='读取失败：'+failures[kind];}finally{busy=false;controls();}
 });
 $(kind+'Clear').onclick=()=>{clearResult();sources[kind]=null;delete failures[kind];$(kind+'File').value='';$(kind+'Reference').textContent='尚未引用文件';$(kind+'Clear').hidden=true;calculate();};
}
for(const kind of Object.keys(refs)){
 const meta=refMeta[kind],slot=refs[kind];
 $(kind+'File').addEventListener('change',async()=>{
  const file=$(kind+'File').files[0];if(!file)return;
  clearResult();delete failures[kind];slot.busy=true;controls();$(kind+'Reference').textContent='正在读取并缓存：'+file.name;$('status').textContent='正在读取'+meta.label+'…';
  try{
   if(file.size>60*1024*1024)throw Error('文件超过 60 MB，请缩小后上传');
   const next={name:file.name,bytes:await file.arrayBuffer(),lastModified:file.lastModified,savedAt:new Date().toISOString()};
   const book=checkRefFile(next);
   const data=meta.parse(book,next.name);
   if(Cache)await meta.save(next);
   slot.file=next;slot.data=data;slot.cached=true;
   showRef(kind);
  }catch(e){
   failures[kind]=file.name+'：'+e.message;
   showRef(kind,'新文件未保存：'+file.name+'；'+e.message+(slot.file?'。原缓存仍保留，点击清除或重新上传有效文件。':''));
  }finally{slot.busy=false;calculate();}
 });
 $(kind+'Clear').onclick=async()=>{
  clearResult();delete failures[kind];slot.busy=true;controls();
  try{
   if(Cache)await meta.remove();
   slot.file=null;slot.data=null;slot.cached=false;
   showRef(kind,'已移除'+meta.label+'并清除浏览器缓存。');
  }catch(e){
   showRef(kind,'缓存清除失败：'+e.message+'。请重试。');
  }finally{slot.busy=false;calculate();}
 };
 if(Cache){
  meta.load().then(file=>{
   if(file){slot.cached=true;const book=checkRefFile(file);slot.data=meta.parse(book,file.name);slot.file=file;}
   showRef(kind,file?'已从浏览器缓存恢复，刷新后自动保留。':'');
  }).catch(e=>{
   slot.file=null;slot.data=null;showRef(kind,'缓存恢复失败：'+e.message+'。请重新上传或清除缓存。');
  }).finally(()=>{slot.busy=false;calculate();});
 }else{
  slot.busy=false;showRef(kind);
 }
}
$('view').onchange=()=>{page=0;if(result)table();};$('previous').onclick=()=>{page--;table();};$('next').onclick=()=>{page++;table();};
$('download').onclick=async()=>{
 if(anyBusy()||!result)return;busy=true;controls();$('status').textContent='正在保留原表并生成核对文件…';let url;
 try{
  const bytes=await window.FulfillmentCheckExport(sources.purchase.bytes,sources.fulfillment.bytes,result);
  const date=new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());let versions={};
  try{const saved=JSON.parse(localStorage.getItem(versionKey)||'{}');if(saved&&typeof saved==='object'&&!Array.isArray(saved))versions=saved;}catch(_){}
  const old=Number(versions[date]),version=Math.max(Number.isSafeInteger(old)&&old>=0?old:0,memoryVersions[date]||0)+1;if(!Number.isSafeInteger(version))throw Error('版本号无效，请核实浏览器保存的版本');
  const name=`金蝶与订单履约比对-${date}-V${version}.xlsx`;url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));const a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();memoryVersions[date]=version;
  let saved=true;try{localStorage.setItem(versionKey,JSON.stringify({...versions,[date]:version}));}catch(_){saved=false;}
  $('status').textContent='已生成：'+name+(saved?'':'。版本号仅在本页保存。');
 }catch(e){$('status').textContent='导出失败：'+e.message;}finally{if(url)setTimeout(()=>URL.revokeObjectURL(url),1000);busy=false;controls();}
};
if(!C||!D||!window.FulfillmentCheckExport||!window.JSZip){$('status').textContent='工具加载失败，请刷新重试。';return;}
controls();
})();
