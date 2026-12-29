(() => {
'use strict';
const $=id=>document.getElementById(id),C=window.FulfillmentCheckCore,D=window.FulfillmentDimensions,Cache=window.FulfillmentCache;
const sourceMeta={
 purchase:{label:'采购订单（金蝶）',load:()=>Cache?.getCheckSource('purchase'),save:f=>Cache?.saveCheckSource('purchase',f),remove:()=>Cache?.removeCheckSource('purchase')},
 fulfillment:{label:'订单履约表',load:()=>Cache?.getCheckSource('fulfillment'),save:f=>Cache?.saveCheckSource('fulfillment',f),remove:()=>Cache?.removeCheckSource('fulfillment')}
};
const sources=Object.fromEntries(Object.keys(sourceMeta).map(k=>[k,{file:null,data:null,cached:false,busy:true}]));
const refMeta={
 directory:{label:'供应商名录',load:()=>Cache?.getSupplierDirectory(),save:f=>Cache?.saveSupplierDirectory(f),remove:()=>Cache?.removeSupplierDirectory(),parse:(book,name)=>{const parsed=C.supplierDirectory({book,filename:name});return {book,filename:name,count:parsed.full.size};}},
 product:{label:'商品维度表',load:()=>Cache?.getDimension('product'),save:f=>Cache?.saveDimension('product',f),remove:()=>Cache?.removeDimension('product'),parse:(book,name)=>{const parsed=D.parse(book,'product',name);return {...parsed,count:parsed.records.length};}},
 roster:{label:'花名册',load:()=>Cache?.getDimension('roster'),save:f=>Cache?.saveDimension('roster',f),remove:()=>Cache?.removeDimension('roster'),parse:(book,name)=>{const parsed=D.parse(book,'roster',name);return {...parsed,count:parsed.records.length};}},
 channels:{label:'销售分渠道维度表',load:()=>Cache?.getDimension('channels'),save:f=>Cache?.saveDimension('channels',f),remove:()=>Cache?.removeDimension('channels'),parse:(book,name)=>{const parsed=D.parse(book,'channels',name);return {...parsed,count:parsed.records.length};}}
};
const refs=Object.fromEntries(Object.keys(refMeta).map(k=>[k,{file:null,data:null,cached:false,busy:true}]));
const failures={},versionKey='fulfillment-check-export-versions',adjustedStorageKey='fulfillment-check-adjusted-rows',memoryVersions={};
const EMPTY_TOKEN='__EMPTY__';
const FILTER_KEYS=[
 {key:'status',id:'filterStatus',label:'全部核对结果',title:'核对结果（可多选）'},
 {key:'merchandiser',id:'filterMerchandiser',label:'全部跟单员',title:'跟单员（履约Sheet）'},
 {key:'creator',id:'filterCreator',label:'全部金蝶创建人',title:'金蝶创建人（可多选）'},
 {key:'matchMode',id:'filterMatchMode',label:'全部匹配基准',wrap:'filterMatchModeWrap'},
 {key:'poCal',id:'filterPoCal',label:'全部单据入库状态',wrap:'filterPoCalWrap'},
 {key:'division',id:'filterDivision',label:'全部事业部'},
 {key:'channel',id:'filterChannel',label:'全部销售分渠道'},
 {key:'supplier',id:'filterSupplier',label:'全部供应商'},
 {key:'productLine',id:'filterProductLine',label:'全部销售产品线'},
 {key:'series',id:'filterSeries',label:'全部销售系列'},
 {key:'state',id:'filterState',label:'全部金蝶状态',wrap:'filterStateWrap'},
 {key:'owner',id:'filterOwner',label:'全部运营',wrap:'filterOwnerWrap'}
];
let result=null,busy=false,decisions={},channelDecisions={},channelDrafts={},page=0;
let adjustedKeys=new Set(),adjustedSignature='';
let filters=emptyFilters();
const currentSourceSignature=()=>{
 const p=sources.purchase.file,f=sources.fulfillment.file;
 if(!p||!f)return '';
 return `${p.name}|${p.lastModified}|${p.bytes?.byteLength||0}|${p.savedAt||''}||${f.name}|${f.lastModified}|${f.bytes?.byteLength||0}|${f.savedAt||''}`;
};
function clearAdjustedState(persist=true){
 adjustedKeys=new Set();
 adjustedSignature='';
 if(persist){try{localStorage.removeItem(adjustedStorageKey);}catch(_){}}
}
function saveAdjustedState(){
 const sig=currentSourceSignature();
 if(!sig)return;
 adjustedSignature=sig;
 try{localStorage.setItem(adjustedStorageKey,JSON.stringify({signature:sig,keys:[...adjustedKeys]}));}catch(_){}
}
function syncAdjustedStateWithSources(){
 const sig=currentSourceSignature();
 if(!sig){clearAdjustedState(false);return;}
 if(adjustedSignature===sig)return;
 adjustedSignature=sig;
 adjustedKeys=new Set();
 try{
  const raw=JSON.parse(localStorage.getItem(adjustedStorageKey)||'null');
  if(raw&&raw.signature===sig&&Array.isArray(raw.keys))adjustedKeys=new Set(raw.keys.map(String));
  else localStorage.removeItem(adjustedStorageKey);
 }catch(_){}
}
function buildRowKeys(view,cfg){
 const keyCols=(view==='detail'
  ?['匹配基准','事业部','销售分渠道','金蝶OA备货号','履约OA备货号','金蝶订单号','供应商','物料编码','来源位置']
  :view==='orderDetail'
   ?['单据编号','物料编码','关闭状态','业务关闭','业务终止','来源位置']
   :['事业部','销售分渠道','OA备货流程号','金蝶订单号','供应商','物料编码','来源位置']
 ).map(n=>colIndex(cfg.headers,n)).filter(i=>i!==undefined);
 const seen=new Map();
 return cfg.rows.map(row=>{
  const base=`${view}|${keyCols.map(c=>String(row[c]??'').trim()).join('\x1f')}`;
  const seq=(seen.get(base)||0)+1;
  seen.set(base,seq);
  return seq===1?base:`${base}#${seq}`;
 });
}
const formatTime=iso=>new Date(iso).toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false});
const anyBusy=()=>busy||Object.values(sources).some(slot=>slot.busy)||Object.values(refs).some(slot=>slot.busy);
const sumNums=values=>{let n=0,c=0;for(const v of values){const y=v-c,t=n+y;c=(t-n)-y;n=t;}return Number(n.toPrecision(15));};
const fmtNum=v=>v===null||v===undefined||Number.isNaN(v)?'-':String(Math.round(v)===v?v:Number(v.toFixed(4)));
const ACTION_HEADERS=new Set(['建议金蝶更新动作','调整金蝶建议','建议履约表动作']);
const OA_CODE_HEADERS=new Set(['OA备货流程号','金蝶OA备货号','履约OA备货号']);
const PO_CODE_HEADERS=new Set(['金蝶订单号']);
const ORDER_INFO_HEADERS=new Set(['金蝶创建人','采购日期']);
const COMPACT_NOTE_HEADERS=new Set(['来源位置','采购来源','履约来源','单据入库状态']);
const colIndex=(headers,name)=>{const i=headers.indexOf(name);return i>=0?i:undefined;};
function viewConfig(view){
 if(view==='detail'){
  const h=C.DETAIL;
  return {
   rows:result.detail,searchExtras:result.detailSearch||[],headers:h,
   wrap:new Set(['金蝶订单号','金蝶OA备货号','履约OA备货号','金蝶采购订单组成','采购来源','履约来源','匹配及维度依据','调整金蝶建议','建议履约表动作','来源位置']),
   cols:{
    status:colIndex(h,'核对结果'),merchandiser:colIndex(h,'跟单员'),creator:colIndex(h,'金蝶创建人'),matchMode:colIndex(h,'匹配基准'),
    division:colIndex(h,'事业部'),channel:colIndex(h,'销售分渠道'),owner:colIndex(h,'运营'),supplier:colIndex(h,'供应商'),productLine:colIndex(h,'销售产品线'),
    series:colIndex(h,'销售系列'),pqty:colIndex(h,'金蝶剩余入库数量'),fqty:colIndex(h,'履约未交付数量'),diff:colIndex(h,'差额'),action:colIndex(h,'调整金蝶建议'),fAction:colIndex(h,'建议履约表动作')
   },
   searchCols:['核对结果','匹配基准','跟单员','金蝶创建人','采购日期','事业部','销售分渠道','运营','金蝶OA备货号','履约OA备货号','金蝶订单号','供应商','履约供应商','销售产品线','销售系列','物料编码','SKU','物料名称','金蝶采购订单组成','调整金蝶建议','建议履约表动作','来源位置'].map(n=>colIndex(h,n)).filter(i=>i!==undefined)
  };
 }
 if(view==='orderDetail'){
  const h=C.ORDER_DETAIL;
  return {
   rows:result.orderDetail,searchExtras:result.orderDetailSearch||[],headers:h,
   wrap:new Set(['单据入库状态','金蝶OA备货号','履约OA备货号','调整金蝶建议','建议履约表动作','来源位置']),
   cols:{
    status:colIndex(h,'基准核对结果'),merchandiser:colIndex(h,'跟单员'),creator:colIndex(h,'金蝶创建人'),matchMode:colIndex(h,'匹配基准'),poCal:colIndex(h,'单据入库状态'),
    division:colIndex(h,'事业部'),channel:colIndex(h,'销售分渠道'),owner:colIndex(h,'运营'),supplier:colIndex(h,'供应商'),
    productLine:colIndex(h,'销售产品线'),series:colIndex(h,'销售系列'),state:colIndex(h,'金蝶状态'),pqty:colIndex(h,'有效未交付数量'),fqty:colIndex(h,'基准履约未交付'),diff:colIndex(h,'需调整差额'),action:colIndex(h,'调整金蝶建议'),fAction:colIndex(h,'建议履约表动作')
   },
   searchCols:['基准核对结果','匹配基准','跟单员','金蝶创建人','采购日期','单据编号','单据入库状态','金蝶OA备货号','履约OA备货号','关闭状态','业务关闭','业务终止','金蝶状态','事业部','销售分渠道','运营','供应商','销售产品线','销售系列','物料编码','SKU','物料名称','调整金蝶建议','建议履约表动作','来源位置'].map(n=>colIndex(h,n)).filter(i=>i!==undefined)
  };
 }
 const h=C.SUMMARY;
 return {
  rows:result.summary,searchExtras:result.summarySearch||[],headers:h,layout:result.summaryLayout,
  wrap:new Set(['金蝶订单号','OA备货流程号','建议金蝶更新动作','建议履约表动作','来源位置']),
  cols:{
   status:colIndex(h,'核对结果'),merchandiser:colIndex(h,'跟单员'),creator:colIndex(h,'金蝶创建人'),
   division:colIndex(h,'事业部'),channel:colIndex(h,'销售分渠道'),owner:colIndex(h,'运营'),supplier:colIndex(h,'供应商'),productLine:colIndex(h,'销售产品线'),
   series:colIndex(h,'销售系列'),pqty:colIndex(h,'金蝶剩余入库数量'),fqty:colIndex(h,'履约未交付数量'),diff:colIndex(h,'差额'),action:colIndex(h,'建议金蝶更新动作'),fAction:colIndex(h,'建议履约表动作')
  },
  searchCols:['核对结果','跟单员','金蝶创建人','采购日期','事业部','销售分渠道','运营','OA备货流程号','金蝶订单号','供应商','销售产品线','销售系列','物料编码','SKU','物料名称','建议金蝶更新动作','建议履约表动作','来源位置'].map(n=>colIndex(h,n)).filter(i=>i!==undefined)
 };
}
function classifyPoCal(raw){
 if(!raw)return [EMPTY_TOKEN];
 if(raw.includes('未关闭待关单'))return ['已入库完毕（未关闭待关单）'];
 if(raw.includes('业务终止'))return ['已终止（业务终止）'];
 if(raw.includes('已关闭'))return ['已入库完毕（已关闭）'];
 if(raw.includes('剩余入库空'))return ['剩余入库空（不处理）'];
 if(raw.includes('在途'))return ['在途未完'];
 return ['单号状态异常'];
}
function rowValuesForKey(row,cfg,key){
 const col=cfg.cols[key];
 if(col===undefined)return [];
 const raw=String(row[col]??'').trim();
 if(key==='poCal')return classifyPoCal(raw);
 if(key==='merchandiser'||key==='creator'||key==='owner'){
  if(!raw)return [EMPTY_TOKEN];
  const parts=raw.split(/[\n、+＋]+/).map(s=>s.trim()).filter(Boolean);
  return parts.length?parts:[EMPTY_TOKEN];
 }
 return [raw||EMPTY_TOKEN];
}
function rowNeedsAttention(row,cfg){
 const status=result.originalStatusByRow.get(row)??row[cfg.cols.status];
 if(status!=='一致')return true;
 if(cfg.cols.action!==undefined&&String(row[cfg.cols.action]??'').trim()!=='')return true;
 if(cfg.cols.fAction!==undefined&&String(row[cfg.cols.fAction]??'').trim()!=='')return true;
 return false;
}
function matchRow(row,cfg,skipKey='',rowKey='',rowIdx=-1){
 if(!filters.showAdjusted&&rowKey&&adjustedKeys.has(rowKey))return false;
 if(filters.nonZeroPo){
  const pq=row[cfg.cols.pqty];
  if(typeof pq!=='number'||!Number.isFinite(pq)||pq===0)return false;
 }
 // 按本行原有内容筛选，避免整单提示中的其他物料使本行也命中搜索。
 const layout=cfg.layout?.[rowIdx];
 if(filters.onlyDiff&&!layout&&!rowNeedsAttention(row,cfg))return false;
 for(const {key} of FILTER_KEYS){
  if(key===skipKey)continue;
  const selected=filters[key];
  if(!selected.length||cfg.cols[key]===undefined)continue;
  if(!rowValuesForKey(row,cfg,key).some(value=>selected.includes(value)))return false;
 }
 const q=filters.query.trim().toLowerCase();
 if(q){
  const terms=q.split(/\s+/).filter(Boolean);
  const extra=rowIdx>=0&&cfg.searchExtras?.[rowIdx]?String(cfg.searchExtras[rowIdx]):'';
  const hay=(cfg.searchCols.map(c=>layout&&c===cfg.cols.action?layout.search:String(row[c]??'')).join(' ')+' '+extra).toLowerCase();
  if(!terms.every(t=>hay.includes(t)))return false;
 }
 return true;
}
const filterText=value=>value===EMPTY_TOKEN?'（空白）':value;
function syncMenuOptions(id,items,values,allLabel){
 const options=$(id+'Options'),summary=$(id+'Summary'),selected=values.map(filterText);
 summary.firstElementChild.textContent=selected.length>1?`已选 ${selected.length} 项`:selected[0]||allLabel;
 summary.title=selected.join('、')||allLabel;
 summary.classList.toggle('selected',!!selected.length);
 $(id+'All').setAttribute('aria-pressed',String(!selected.length));
 // 复用勾选框，连续多选时保留焦点和菜单滚动位置。
 while(options.children.length>items.length)options.lastElementChild.remove();
 items.forEach(([value,count],index)=>{
  let label=options.children[index];
  if(!label){
   label=document.createElement('label');
   const input=document.createElement('input');
   input.type='checkbox';
   label.append(input,document.createTextNode(''),document.createElement('span'));
   options.append(label);
  }
  const input=label.firstElementChild;
  input.value=value;
  input.checked=values.includes(value);
  input.nextSibling.textContent=filterText(value);
  label.lastElementChild.textContent=count;
 });
}
function syncFilterOptions(cfg,rowKeys){
 const statusOrder=C.STATUS_ORDER;
 const modeOrder={'按采购订单号':0,'按OA备货号':1,'按核心维度':2,'仅采购':3,'仅履约':4,'策备订单':5,'信息异常':6};
 for(const {key,id,label,wrap} of FILTER_KEYS){
  const available=cfg.cols[key]!==undefined;
  if(wrap)$(wrap).hidden=!available;
  if(!available){$(id).open=false;$(id+'Options').replaceChildren();continue;}
  const counts=new Map();
  for(let i=0;i<cfg.rows.length;i++){
   const row=cfg.rows[i];
   if(!matchRow(row,cfg,key,rowKeys[i],i))continue;
   for(const v of new Set(rowValuesForKey(row,cfg,key)))counts.set(v,(counts.get(v)||0)+1);
  }
  const current=filters[key];
  for(const v of current)if(!counts.has(v))counts.set(v,0);
  const items=[...counts.entries()].sort((a,b)=>{
   if(a[0]===EMPTY_TOKEN)return 1;if(b[0]===EMPTY_TOKEN)return -1;
   if(key==='status')return (statusOrder[a[0]]??9)-(statusOrder[b[0]]??9);
   if(key==='matchMode')return (modeOrder[a[0]]??9)-(modeOrder[b[0]]??9);
   return a[0].localeCompare(b[0],'zh-CN');
  });
  syncMenuOptions(id,items,current,label);
 }
 $('filterQuery').value=filters.query;
 $('filterOnlyDiff').checked=filters.onlyDiff;
 $('filterNonZeroPo').checked=filters.nonZeroPo;
 if($('filterShowAdjusted'))$('filterShowAdjusted').checked=filters.showAdjusted;
}
function emptyFilters(){
 return {...Object.fromEntries(FILTER_KEYS.map(({key})=>[key,[]])),query:'',onlyDiff:false,nonZeroPo:false,showAdjusted:false};
}
function resetFilters(){
 filters=emptyFilters();
 for(const menu of $('filterPanel').querySelectorAll('details[open]'))menu.open=false;
}
function hasActiveFilter(cfg){
 return filters.onlyDiff||filters.nonZeroPo||filters.showAdjusted||Boolean(filters.query.trim())||FILTER_KEYS.some(({key})=>cfg.cols[key]!==undefined&&filters[key].length);
}
function updateUploadSummary(){
 const section=$('uploadSection'),panel=$('uploadPanel'),summary=$('uploadPanelSummary'),toggle=$('toggleUpload');
 const loadedSources=Object.values(sources).filter(s=>s.data).length;
 const loadedRefs=Object.values(refs).filter(s=>s.data).length;
 if(summary)summary.textContent=`必传来源文件与参考维度表（必传 ${loadedSources}/2，参考 ${loadedRefs}/4，自动缓存到浏览器，手动更新）`;
 const isExpanded=Boolean(panel&&panel.open&&(!section||!section.hidden));
 if(toggle)toggle.textContent=isExpanded?'收起上传区，专注比对':'展开上传区（更新文件）';
}
function controls(){
 const loading=anyBusy();
 for(const kind of Object.keys(sources)){$(kind+'File').disabled=loading;$(kind+'Clear').disabled=loading;}
 for(const kind of Object.keys(refs)){$(kind+'File').disabled=loading;$(kind+'Clear').disabled=loading;}
 for(const select of $('choices').querySelectorAll('select'))select.disabled=loading;
 $('editChannels').disabled=loading;
 $('download').disabled=loading||!result?.canExport;
 updateUploadSummary();
}
function clearResult(){
 result=null;decisions={};channelDecisions={};channelDrafts={};page=0;resetFilters();
 $('channelChoices').replaceChildren();$('subjectHints').replaceChildren();
 $('channelPanel').hidden=$('editChannels').hidden=$('subjectPanel').hidden=true;
 $('preview').replaceChildren();$('choices').replaceChildren();$('directoryWarnings').replaceChildren();$('dimensionWarnings').replaceChildren();
 $('result').hidden=$('choicePanel').hidden=$('directoryWarningPanel').hidden=$('dimensionWarningPanel').hidden=true;
 if($('uploadSection'))$('uploadSection').hidden=false;
 if($('uploadPanel'))$('uploadPanel').open=true;
 controls();
}
function table(){
 const view=$('view').value,cfg=viewConfig(view);
 const rowKeys=buildRowKeys(view,cfg);
 const viewAdjustedCount=rowKeys.filter(k=>adjustedKeys.has(k)).length;
 if($('filterShowAdjustedLabel'))$('filterShowAdjustedLabel').textContent=`显示已调整（${viewAdjustedCount}）`;
 syncFilterOptions(cfg,rowKeys);
 const filteredItems=[],shownOrders=new Set();
 for(let i=0;i<cfg.rows.length;i++){
  if(!matchRow(cfg.rows[i],cfg,'',rowKeys[i],i))continue;
  let row=cfg.rows[i];
  const layout=cfg.layout?.[i];
  if(layout){
   row=row.slice();
   row[cfg.cols.action]=C.summaryAction(layout.parts,shownOrders);
  }
  filteredItems.push({row,key:rowKeys[i]});
 }
 const filtered=filteredItems.map(item=>item.row);
 const active=hasActiveFilter(cfg);
 $('filterReset').disabled=!active;
 const pVals=filtered.map(r=>r[cfg.cols.pqty]).filter(v=>typeof v==='number'&&Number.isFinite(v));
 const fVals=filtered.map(r=>r[cfg.cols.fqty]).filter(v=>typeof v==='number'&&Number.isFinite(v));
 const dVals=filtered.map(r=>r[cfg.cols.diff]).filter(v=>typeof v==='number'&&Number.isFinite(v));
 const hiddenAdjustedNote=!filters.showAdjusted&&viewAdjustedCount?`｜已调整隐藏 ${viewAdjustedCount} 条`:'';
 if(view==='orderDetail'){
  $('filterSummary').textContent=`当前显示 ${filtered.length} / ${cfg.rows.length} 条金蝶订单${hiddenAdjustedNote}｜有效未交付合计：${pVals.length?fmtNum(sumNums(pVals)):'-'}`;
 }else{
  $('filterSummary').textContent=`当前显示 ${filtered.length} / ${cfg.rows.length} 条${hiddenAdjustedNote}｜金蝶剩余入库合计：${pVals.length?fmtNum(sumNums(pVals)):'-'}｜履约未交付合计：${fVals.length?fmtNum(sumNums(fVals)):'-'}｜差额合计：${dVals.length?fmtNum(sumNums(dVals)):'-'}`;
 }
 const {headers,wrap}=cfg;
 const pages=Math.max(1,Math.ceil(filteredItems.length/100));page=Math.max(0,Math.min(page,pages-1));
 const tableEl=document.createElement('table'),head=tableEl.createTHead().insertRow(),body=tableEl.createTBody();
 const adjTh=document.createElement('th');adjTh.scope='col';adjTh.textContent='是否调整';adjTh.className='adjusted-col';
 head.append(adjTh);
 for(const label of headers){
  const th=document.createElement('th');th.scope='col';th.textContent=label;
  if(OA_CODE_HEADERS.has(label))th.className='oa-col';
  else if(PO_CODE_HEADERS.has(label))th.className='po-col';
  head.append(th);
 }
 if(!filteredItems.length){
  const row=body.insertRow(),td=row.insertCell();td.colSpan=headers.length+1;td.className='muted';
  const activeReasons=[];
  if(filters.query.trim())activeReasons.push(`关键词="${filters.query.trim()}"`);
  for(const {key,label} of FILTER_KEYS)if(cfg.cols[key]!==undefined&&filters[key].length){
   activeReasons.push(`${label.replace(/^全部/,'')}=${filters[key].map(filterText).join('、')}`);
  }
  if(filters.nonZeroPo)activeReasons.push('只要金蝶剩余入库非0且非空');
  if(filters.onlyDiff)activeReasons.push('只看需处理');
  if(!filters.showAdjusted&&viewAdjustedCount)activeReasons.push(`已调整隐藏 ${viewAdjustedCount} 条`);
  td.textContent=!filters.showAdjusted&&viewAdjustedCount&&!active
   ?`本视图已调整隐藏 ${viewAdjustedCount} 条，可勾选“显示已调整”查看，或重新上传采购订单与订单履约表重新校验。`
   :active?`当前筛选条件（${activeReasons.join('、')}）下无匹配记录，可调整条件或点击“清空筛选”查看全部 ${cfg.rows.length} 条。`:'暂无记录。';
 }else{
  for(const {row:values,key:rowKey} of filteredItems.slice(page*100,(page+1)*100)){
   const row=body.insertRow();
   const isAdjusted=adjustedKeys.has(rowKey);
   if(isAdjusted)row.className='row-adjusted';
   const adjTd=row.insertCell();adjTd.className='adjusted-col';
   const cb=document.createElement('input');cb.type='checkbox';cb.className='adjusted-check';cb.checked=isAdjusted;
   cb.setAttribute('aria-label',isAdjusted?'取消已调整标记':'标记为已调整');
   cb.addEventListener('change',()=>{
    if(cb.checked)adjustedKeys.add(rowKey);else adjustedKeys.delete(rowKey);
    saveAdjustedState();
    table();
   });
   adjTd.append(cb);
   values.forEach((v,c)=>{
    const td=row.insertCell(),header=headers[c];
    td.textContent=v??'';
    if(ACTION_HEADERS.has(header))td.className='action-col';
    else if(OA_CODE_HEADERS.has(header))td.className='oa-col';
    else if(PO_CODE_HEADERS.has(header))td.className='po-col';
    else if(header==='运营')td.className='owner-col';
    else if(ORDER_INFO_HEADERS.has(header))td.className='creation-col';
    else if(COMPACT_NOTE_HEADERS.has(header))td.className='compact-note';
    else if(wrap.has(header))td.className='note';
   });
  }
 }
 $('preview').replaceChildren(tableEl);
 $('pageInfo').textContent=`第 ${page+1} / ${pages} 页，共 ${filteredItems.length} 条`+(active||viewAdjustedCount?`（总计 ${cfg.rows.length} 条）`:'');
 $('previous').disabled=page===0;$('next').disabled=page===pages-1;
}
function choices(){
 $('choices').replaceChildren();$('choicePanel').hidden=!result.choices.length;$('choiceTitle').textContent=`供应商对应待确认（${result.choices.length} 项，未确认将按数量差异处理）`;
 for(const item of result.choices){
  const card=document.createElement('div'),label=document.createElement('label'),select=document.createElement('select'),p=document.createElement('p');label.textContent=item.label+'：'+item.reason;
  select.append(new Option('暂不对应（按数量差异）',''));for(const candidate of item.candidates)select.append(new Option(candidate.label,candidate.value));
  select.setAttribute('aria-label',item.label+'对应采购供应商');label.append(select);card.append(label);
  p.textContent='履约来源：'+item.sources.slice(0,8).join('；')+(item.sources.length>8?` 等 ${item.sources.length} 行`:'')+'\n'+item.candidates.map(c=>c.label+'：'+(c.sources.join('；')||'名称唯一包含候选')).join('\n');card.append(p);
  select.addEventListener('change',()=>{if(select.value)decisions[item.supplier]=select.value;else delete decisions[item.supplier];calculate();});$('choices').append(card);
 }
 if(Object.keys(decisions).length){const reset=document.createElement('button'),confirmed=document.createElement('p');confirmed.textContent='本次已确认：'+Object.entries(decisions).map(([from,to])=>from+' → '+to).join('；');reset.className='secondary';reset.textContent='清除本次供应商确认';reset.onclick=()=>{decisions={};calculate();};$('choices').prepend(confirmed,reset);$('choicePanel').hidden=false;}
}
function renderChannelChoices(items=[]){
 const body=$('channelChoices');
 body.replaceChildren();
 $('channelPanel').hidden=!items.length;
 $('editChannels').hidden=!!items.length||!Object.keys(channelDecisions).length;
 if(!items.length)return;
 const progress=()=>{
  const pending=items.filter(item=>!channelDrafts[item.id]?.trim()).length;
  $('channelProgress').textContent=pending?`还有 ${pending} 行需要补齐`:'请确认已填渠道，再重新核对。';
 };
 const lists=new Map();
 for(const item of items){
  const row=body.insertRow(),source=item.sheet+'第'+item.row+'行';
  for(const value of [source,item.owner,item.date,item.division])row.insertCell().textContent=value||'—';
  const cell=row.insertCell(),input=document.createElement('input');
  input.required=true;
  input.autocomplete='off';
  input.setAttribute('aria-label',source+'销售分渠道');
  input.placeholder=item.division?'选择或输入二级部门':'输入事业部或事业部*二级部门';
  input.dataset.id=item.id;
  input.dataset.division=item.division||'';
  input.value=channelDrafts[item.id]||'';
  cell.append(input);
  if(item.options?.length){
   const key=JSON.stringify(item.options);
   if(!lists.has(key)){
    const list=document.createElement('datalist');
    list.id='channelOptions'+lists.size;
    for(const name of item.options)list.append(new Option(name,name));
    lists.set(key,list.id);cell.append(list);
   }
   input.setAttribute('list',lists.get(key));
  }
  input.oninput=()=>{
   input.setCustomValidity('');
   channelDrafts[item.id]=input.value;
   progress();
  };
  for(const value of [item.rawOrder,item.rawSupplier,item.code,item.qty])row.insertCell().textContent=value??'';
 }
 progress();
}
$('channelForm').onsubmit=event=>{
 event.preventDefault();
 if(anyBusy())return;
 const next={...channelDecisions};
 for(const input of $('channelChoices').querySelectorAll('input')){
  const {id,division}=input.dataset;
  const value=input.value.normalize('NFKC').replace(/\s/g,'');
  const parts=value.split('*'),parent=window.FulfillmentCore?.divisionName(parts[0]);
  if(parts.some(s=>['','/','-','无','待确认','待核对','待核实','未匹配','NA','大合同'].includes(s))||
     (!division&&!parent)||(division&&parts.length>1&&parts[0]!==division)||
     (parts.length===1&&parent&&(parent==='海外事业一部'||division&&parent!==division))){
   input.setCustomValidity(division?'请填写本事业部的销售分渠道，例如「美洲部」。':'请填写完整归属，例如「海外事业一部*美洲部」。');
   input.reportValidity();return;
  }
  channelDrafts[id]=value;
  next[id]=division&&parts.length===1&&division!==value?division+'*'+value:value;
 }
 channelDecisions=next;
 calculate();
};
$('editChannels').onclick=()=>{channelDecisions={};calculate();};
function renderSubjectHints(hints=[]){
 const host=$('subjectHints');
 host.replaceChildren();
 $('subjectPanel').hidden=!hints.length;
 for(const {division,orders,total,rows} of hints){
  const details=document.createElement('details'),summary=document.createElement('summary');
  const majority=orders[0]?.count>total/2;
  const labels=(majority?orders.slice(0,1):orders).map(({org,count})=>
   `${org} ${count}/${total} 张（${(100*count/total).toFixed(2)}%）`);
  const history=total?(majority?'':'无过半主体，')+labels.join('、'):'无有效历史采购记录';
  summary.textContent=`${division||'事业部未填写'} · ${rows.length} 行履约明细 ｜ ${history}`;
  const grid=document.createElement('div'),table=document.createElement('table');
  grid.className='review-grid';
  const head=table.createTHead().insertRow(),body=table.createTBody();
  for(const text of ['来源行','供应商','物料编码','未交付数量']){
   const th=document.createElement('th');th.scope='col';th.textContent=text;head.append(th);
  }
  for(const item of rows){
   const row=body.insertRow();
   for(const value of [item.sheet+'第'+item.row+'行',item.rawSupplier,item.code,item.qty])row.insertCell().textContent=value??'';
  }
  grid.append(table);details.append(summary,grid);host.append(details);
 }
}
function calculate(){
 if(Object.values(failures).some(Boolean)){clearResult();$('status').textContent='读取失败：'+Object.values(failures).filter(Boolean).join('；')+'。请重新上传或移除失败文件。';return;}
 if(anyBusy()){$('status').textContent='正在恢复浏览器缓存…';controls();return;}
 if(!sources.purchase.data||!sources.fulfillment.data){$('status').textContent='请上传采购订单和订单履约表。';controls();return;}
 try{
  result=C.build({
   purchase:sources.purchase.data,
   fulfillment:sources.fulfillment.data,
   directory:refs.directory.data,
   product:refs.product.data,
   roster:refs.roster.data,
   channels:refs.channels.data,
   decisions,channelDecisions
  });
  page=0;
  renderChannelChoices(result.channelChoices);
  if(result.channelChoices?.length){
   $('status').textContent=`请先补齐 ${result.channelChoices.length} 行销售分渠道，确认后重新核对。`;
   if(result.choices)choices();
   result=null;
   $('result').hidden=true;
   $('preview').replaceChildren();
   $('uploadSection').hidden=false;
   $('uploadPanel').open=true;
   controls();
   return;
  }
  renderSubjectHints(result.subjectHints);
  syncAdjustedStateWithSources();
  $('directoryWarnings').replaceChildren();
  for(const text of result.directoryWarnings){const li=document.createElement('li');li.textContent=text;$('directoryWarnings').append(li);}
  $('directoryWarningPanel').hidden=!result.directoryWarnings.length;
  $('dimensionWarnings').replaceChildren();
  for(const text of result.dimensionWarnings){const li=document.createElement('li');li.textContent=text;$('dimensionWarnings').append(li);}
  $('dimensionWarningPanel').hidden=!result.dimensionWarnings.length;
  const s=result.stats,sc=s.stateCounts||{},mc=s.matchCounts||{};
  const stateSummary=`状态：未关闭+正常 ${sc['未关闭+正常']||0}，未关闭+业务关闭 ${sc['未关闭+业务关闭']||0}，已关闭+正常 ${sc['已关闭+正常']||0}，已关闭+业务关闭 ${sc['已关闭+业务关闭']||0}，业务终止 ${sc['业务终止']||0}`;
  const matchSummary=`匹配基准：按采购订单号 ${mc['按采购订单号']||0}，按OA备货号 ${mc['按OA备货号']||0}，按核心维度 ${mc['按核心维度']||0}；单号待校准 ${s.poCalibrationCount||0}，OA待校准 ${s.oaCalibrationCount||0}`;
  $('counts').textContent=`采购 ${s.purchase} 条（在途未关闭 ${s.open}，已关闭/终止 ${s.closed}；${stateSummary}）；履约 ${s.fulfillment} 条；${matchSummary}；共 ${s.totalGroups} 组（一致 ${s.matched}，数量差异 ${s.diffCount}，单号有误 ${s.wrongPoCount||0}，OA号不一致 ${s.oaMismatchCount||0}，委外订单 ${s.outsourceOrderCount||0}，策备订单 ${s.reserveOrderCount||0}，电控生产部配件 ${s.electricPartsCount}，信息异常 ${s.errorCount||0}，涉及未关闭未终止金蝶订单明细 ${s.orderDetailCount} 条）。`;
  $('result').hidden=false;choices();table();$('status').textContent='核对完成，可筛选查看金蝶和履约表的调整建议，或下载全部核对结果。';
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
function showSource(kind,note=''){
 const slot=sources[kind],input=$(kind+'File'),ref=$(kind+'Reference'),clear=$(kind+'Clear');
 input.value='';
 if(slot.file&&slot.data){
  try{const dt=new DataTransfer();dt.items.add(new File([slot.file.bytes],slot.file.name,{lastModified:slot.file.lastModified}));input.files=dt.files;}catch(_){}
  ref.textContent=`当前引用：${slot.file.name}\n缓存时间：${formatTime(slot.file.savedAt)}\n${note||'已自动缓存到浏览器，刷新后恢复；需要更新时请重新选择文件。'}`;
 }else{
  ref.textContent=note||'尚未引用文件';
 }
 clear.hidden=!slot.cached&&!failures[kind];
}
async function parseSourceFile(file){
 if(!/\.xlsx$/i.test(file?.name||''))throw Error('请上传 .xlsx 原文件，以保留原工作表');
 if(!(file.bytes instanceof ArrayBuffer)||!file.bytes.byteLength)throw Error('文件为空或缓存内容无效');
 if(file.bytes.byteLength>60*1024*1024)throw Error('文件超过 60 MB，请缩小后上传');
 const zip=await JSZip.loadAsync(file.bytes);if(!zip.file('xl/workbook.xml'))throw Error('不是有效的 Excel 工作簿');
 const book=XLSX.read(file.bytes,{type:'array',cellNF:true,cellFormula:true,sheetStubs:true});
 return {bytes:file.bytes,book,filename:file.name};
}
for(const kind of Object.keys(sources)){
 const meta=sourceMeta[kind],slot=sources[kind];
 $(kind+'File').addEventListener('change',async()=>{
  const file=$(kind+'File').files[0];if(!file)return;
  clearResult();delete failures[kind];slot.busy=true;controls();$(kind+'Reference').textContent='正在读取并缓存：'+file.name;$('status').textContent='正在读取并核对…';
  try{
   if(file.size>60*1024*1024)throw Error('文件超过 60 MB，请缩小后上传');
   const next={name:file.name,bytes:await file.arrayBuffer(),lastModified:file.lastModified,savedAt:new Date().toISOString()};
   const data=await parseSourceFile(next);
   if(Cache)await meta.save(next);
   slot.file=next;slot.data=data;slot.cached=true;
   clearAdjustedState(true);
   showSource(kind);
  }catch(e){
   failures[kind]=file.name+'：'+e.message;
   showSource(kind,'新文件未保存：'+file.name+'；'+e.message+(slot.file?'。原缓存仍保留，请重新上传有效文件或清除缓存。':''));
  }finally{slot.busy=false;calculate();}
 });
 $(kind+'Clear').onclick=async()=>{
  clearResult();delete failures[kind];slot.busy=true;controls();
  try{
   if(Cache)await meta.remove();
   slot.file=null;slot.data=null;slot.cached=false;
   clearAdjustedState(true);
   showSource(kind,'已移除'+meta.label+'并清除浏览器缓存。');
  }catch(e){
   showSource(kind,'缓存清除失败：'+e.message+'。请重试。');
  }finally{slot.busy=false;calculate();}
 };
 if(Cache){
  meta.load().then(async file=>{
   if(file){slot.cached=true;const data=await parseSourceFile(file);slot.file=file;slot.data=data;}
   showSource(kind,file?'已从浏览器缓存恢复，刷新后自动保留；需要更新时请重新选择文件。':'');
  }).catch(e=>{
   slot.file=null;slot.data=null;showSource(kind,'缓存恢复失败：'+e.message+'。请重新上传或清除缓存。');
  }).finally(()=>{slot.busy=false;calculate();});
 }else{
  slot.busy=false;showSource(kind);
 }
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
for(const {key,id,label,title,wrap} of FILTER_KEYS){
 const field=$('filterTemplate').content.firstElementChild.cloneNode(true);
 if(wrap){field.id=wrap;field.hidden=true;}
 const heading=field.querySelector('.filter-title'),menu=field.querySelector('details');
 const summary=menu.querySelector('summary'),all=menu.querySelector('button'),options=menu.querySelector('[role=group]');
 heading.id=id+'Label';heading.textContent=title||label.replace(/^全部/,'');
 menu.id=id;summary.id=id+'Summary';all.id=id+'All';options.id=id+'Options';
 summary.setAttribute('aria-labelledby',heading.id+' '+summary.id);
 options.setAttribute('aria-labelledby',heading.id);
 all.textContent=label;
 $('filterPanel').append(field);
 const update=values=>{
  filters[key]=values;
  page=0;if(result)table();
 };
 options.addEventListener('change',()=>update([...options.querySelectorAll('input:checked')].map(input=>input.value)));
 all.onclick=()=>update([]);
 menu.addEventListener('keydown',e=>{
  if(e.key==='Escape'&&menu.open){menu.open=false;summary.focus();}
 });
}
for(const event of ['click','focusin'])document.addEventListener(event,e=>{
 for(const menu of $('filterPanel').querySelectorAll('details[open]'))if(!menu.contains(e.target))menu.open=false;
});
$('filterQuery').addEventListener('input',()=>{filters.query=$('filterQuery').value;page=0;if(result)table();});
$('filterOnlyDiff').addEventListener('change',()=>{filters.onlyDiff=$('filterOnlyDiff').checked;page=0;if(result)table();});
$('filterNonZeroPo').addEventListener('change',()=>{filters.nonZeroPo=$('filterNonZeroPo').checked;page=0;if(result)table();});
if($('filterShowAdjusted'))$('filterShowAdjusted').addEventListener('change',()=>{filters.showAdjusted=$('filterShowAdjusted').checked;page=0;if(result)table();});
$('filterReset').addEventListener('click',()=>{resetFilters();page=0;if(result)table();});
if($('toggleUpload')&&$('uploadPanel')){
 $('toggleUpload').addEventListener('click',()=>{
  const section=$('uploadSection'),panel=$('uploadPanel');
  const isExpanded=panel.open&&(!section||!section.hidden);
  if(isExpanded){
   panel.open=false;
   if(section&&result)section.hidden=true;
  }else{
   if(section)section.hidden=false;
   panel.open=true;
  }
  updateUploadSummary();
 });
 $('uploadPanel').addEventListener('toggle',()=>{
  const section=$('uploadSection'),panel=$('uploadPanel');
  if(!panel.open&&section&&result)section.hidden=true;
  else if(panel.open&&section)section.hidden=false;
  updateUploadSummary();
 });
}
$('view').onchange=()=>{page=0;if(result)table();};$('previous').onclick=()=>{page--;table();};$('next').onclick=()=>{page++;table();};
$('download').onclick=async()=>{
 if(anyBusy()||!result?.canExport)return;busy=true;controls();$('status').textContent='正在保留原表并生成核对文件…';let url;
 try{
  const bytes=await window.FulfillmentCheckExport(sources.purchase.data.bytes,sources.fulfillment.data.bytes,result);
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
