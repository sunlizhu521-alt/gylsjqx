(()=>{'use strict';const C=FulfillmentCore,V=FulfillmentValidation,$=id=>document.getElementById(id);let result=null,filename='',sourceBytes=null,validation=null,formulaInfo=null,busy=false;
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const divisionButtons=[...document.querySelectorAll('[data-download-division]')];
const divisionChoices={current:new Map(),previous:new Map()},channelChoices={current:new Map(),previous:new Map()};
let divisionChecks=[],missingAssignments=0;
function updateDivisionStatus(){
 missingAssignments=divisionChecks.filter(item=>!item.division||!item.channel).length;
 $('division-status').textContent=missingAssignments
  ?'还有 '+missingAssignments+' 行待确认。请补全事业部和销售分渠道，全部确认后才能下载。'
  :'已确认 '+divisionChecks.length+' 行。可重新选择，原工作表保持不变。';
}
function showDivisionChecks(){
 divisionChecks=[...result.divisionReview,...(seriesPrevious?.divisionReview||[])];
 $('division-confirmation').hidden=!divisionChecks.length;
 updateDivisionStatus();
 const headers=['版本','来源位置','当前事业部','运营','物料编码','物料名称','采购订单号','下单时间','确认事业部','确认销售分渠道'];
 $('division-items').innerHTML=divisionChecks.length?'<table><thead><tr>'+headers.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+
  divisionChecks.map((item,i)=>{
   const period=i<result.divisionReview.length?'本期':'上期';
   const cells=[period,item.location,item.original||'（空白）',item.operator,item.code,item.product,item.order,item.time];
   const select=(field,label,values)=>'<select data-review="'+i+'" data-field="'+field+'" aria-label="'+esc(period+' '+item.location+' 确认'+label)+'"><option value="">请选择'+label+'</option>'+
    values.map(name=>'<option'+(item[field]===name?' selected':'')+'>'+esc(name)+'</option>').join('')+'</select>';
   const division=item.needsDivision?select('division','事业部',C.DIVISIONS):esc(item.division);
   const channel=item.needsChannel?select('channel','销售分渠道',item.candidates):esc(item.channel||'请先选择事业部');
   return '<tr>'+cells.map(value=>'<td>'+esc(value)+'</td>').join('')+'<td>'+division+'</td><td>'+channel+'</td></tr>';
  }).join('')+'</tbody></table>':'';
}
$('division-items').onchange=({target})=>{
 const i=Number(target.dataset.review),item=divisionChecks[i];
 if(!item||busy||$('file').disabled)return;
 const period=i<result.divisionReview.length?'current':'previous';
 if(target.dataset.field==='channel'){
  item.channel=item.candidates.includes(target.value)?target.value:'';
  channelChoices[period].set(item.index,item.channel);
  updateDivisionStatus();
  if(missingAssignments){updateDownloads();return;}
 }else{
  divisionChoices[period].set(item.index,target.value);
  channelChoices[period].delete(item.index);
 }
 render();
};
function showFileReference(name,message,savedAt){
 $('file-reference').textContent=(name?'当前文件：'+name+'\n':'')+message+(savedAt?'\n处理时间：'+new Date(savedAt).toLocaleString('sv-SE',{timeZone:'Asia/Shanghai',hour12:false}):'');
}
$('choose-file').onclick=()=>{if(!$('file').disabled&&!busy)$('file').click();};
let seriesBase=[],seriesPrevious=null,rawCurrent=null,rawPrevious=null;
const periodSources=[['purchase','采购订单','采购'],['receipt','采购入库单','入库'],['notice','收料通知单','收料通知']].map(([kind,name,detail])=>{
 const input=$(kind+'-file'),reference=$(kind+'-reference'),clear=$(kind+'-clear');
 const slot={kind,input,clear,data:null,busy:false};
 input.onchange=async()=>{
  const file=input.files[0];if(!file)return;
  slot.busy=true;updateDownloads();clear.hidden=true;reference.textContent='正在读取'+name+'：'+file.name;
  try{
   if(!/\.(xlsx|xls)$/i.test(file.name))throw Error('请选择 .xlsx 或 .xls 文件');
   if(!file.size)throw Error('文件为空');
   if(file.size>60*1024*1024)throw Error('文件超过60MB，请缩小后重试');
   const book=XLSX.read(await file.arrayBuffer(),{type:'array',cellNF:true,cellFormula:true});
   if(!book.SheetNames?.length)throw Error('文件中没有工作表');
   slot.data=FulfillmentPurchase.parse({filename:file.name,book},kind);
   reference.textContent=file.name+'\n引用时间：'+new Date().toLocaleString('sv-SE',{timeZone:'Asia/Shanghai',hour12:false})+'\n已读取 '+slot.data.records.length+' 条'+detail+'明细。';
  }catch(e){slot.data={filename:file.name,error:e.message,records:[]};input.value='';reference.textContent=name+'读取失败：'+file.name+'；'+e.message;}
  finally{slot.busy=false;clear.hidden=false;if(result)render();updateDownloads();}
 };
 clear.onclick=()=>{slot.data=null;input.value='';reference.textContent='尚未选择'+name;clear.hidden=true;if(result)render();};
 return slot;
});
const divisionInput=$('supplier-division-file'),divisionReference=$('supplier-division-reference'),divisionClear=$('supplier-division-clear');
let supplierDivision=null,divisionCachePresent=false,divisionBusy=true;
function checkDivisionFile(file){
 if(!/\.(xlsx|xls)$/i.test(file?.name||''))throw Error('请选择 .xlsx 或 .xls 文件');
 if(!(file.bytes instanceof ArrayBuffer)||!file.bytes.byteLength)throw Error('文件为空或缓存内容无效');
 if(file.bytes.byteLength>60*1024*1024)throw Error('文件超过60MB，请缩小后重试');
 if(!XLSX.read(file.bytes,{type:'array',bookSheets:true}).SheetNames?.length)throw Error('文件中没有工作表');
}
function showDivisionFile(note=''){
 divisionInput.value='';
 if(supplierDivision){
  // The filename alone is insufficient: restore the original bytes for the selected file.
  try{const transfer=new DataTransfer();transfer.items.add(new File([supplierDivision.bytes],supplierDivision.name,{lastModified:supplierDivision.lastModified}));divisionInput.files=transfer.files;}catch(_){}
  divisionReference.textContent='当前引用：'+supplierDivision.name+'\n引用时间：'+new Date(supplierDivision.savedAt).toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false})+'\n'+(note||'已自动缓存，刷新后恢复。');
 }else divisionReference.textContent=note||'尚未选择供应商分工明细';
 divisionClear.hidden=!divisionCachePresent;
}
divisionInput.onchange=async()=>{
 const file=divisionInput.files[0];if(!file)return;
 divisionBusy=true;updateDownloads();divisionReference.textContent='正在读取并缓存：'+file.name;
 try{
  if(file.size>60*1024*1024)throw Error('文件超过60MB，请缩小后重试');
  const next={name:file.name,bytes:await file.arrayBuffer(),lastModified:file.lastModified,savedAt:new Date().toISOString()};
  checkDivisionFile(next);await FulfillmentCache.saveSupplierDivision(next);supplierDivision=next;divisionCachePresent=true;showDivisionFile();
 }catch(e){showDivisionFile('新文件未保存：'+file.name+'；'+e.message+(supplierDivision?'。继续保留上次成功上传的文件。':''));}
 finally{divisionBusy=false;if(result)render();updateDownloads();}
};
divisionClear.onclick=async()=>{
 divisionBusy=true;updateDownloads();
 try{await FulfillmentCache.removeSupplierDivision();supplierDivision=null;divisionCachePresent=false;showDivisionFile('已移除供应商分工明细并清除缓存');}
 catch(e){showDivisionFile('缓存清除失败：'+e.message+'。原文件仍保留，请重试。');}
 finally{divisionBusy=false;if(result)render();updateDownloads();}
};
divisionReference.textContent='正在恢复供应商分工明细缓存…';
FulfillmentCache.getSupplierDivision().then(file=>{
 if(file){divisionCachePresent=true;checkDivisionFile(file);supplierDivision=file;}showDivisionFile(file?'已从浏览器缓存恢复。':'');
}).catch(e=>{
 divisionInput.value='';divisionReference.textContent='分工明细缓存恢复失败：'+e.message+'。请重新上传或清除缓存。';divisionClear.hidden=!divisionCachePresent;supplierDivision=null;
}).finally(()=>{divisionBusy=false;if(result)render();updateDownloads();});
const dimensionSlots=['roster','channels','product'].map(kind=>({kind,input:$(kind+'-file'),reference:$(kind+'-reference'),clear:$(kind+'-clear'),file:null,data:null,cached:false,busy:true}));
function parseDimension(file,kind){
 checkDivisionFile(file);
 return FulfillmentDimensions.parse(XLSX.read(file.bytes,{type:'array',cellFormula:true}),kind,file.name);
}
function showDimension(slot,note=''){
 slot.input.value='';
 if(slot.file){
  try{const transfer=new DataTransfer();transfer.items.add(new File([slot.file.bytes],slot.file.name,{lastModified:slot.file.lastModified}));slot.input.files=transfer.files;}catch(_){}
  slot.reference.textContent='当前引用：'+slot.file.name+'\n已读取 '+slot.data.records.length+' 条对应关系。\n引用时间：'+new Date(slot.file.savedAt).toLocaleString('sv-SE',{timeZone:'Asia/Shanghai',hour12:false})+'\n'+(note||'已自动缓存，刷新后恢复。');
 }else slot.reference.textContent=note||'尚未选择文件；当前保留履约表原值。';
 slot.clear.hidden=!slot.cached;
}
for(const slot of dimensionSlots){
 slot.input.onchange=async()=>{
  const file=slot.input.files[0];if(!file)return;
  slot.busy=true;updateDownloads();slot.reference.textContent='正在读取并缓存：'+file.name;
  try{
   if(file.size>60*1024*1024)throw Error('文件超过60MB，请缩小后重试');
   const next={name:file.name,bytes:await file.arrayBuffer(),lastModified:file.lastModified,savedAt:new Date().toISOString()},data=parseDimension(next,slot.kind);
   await FulfillmentCache.saveDimension(slot.kind,next);slot.file=next;slot.data=data;slot.cached=true;showDimension(slot);
   clearDimensionChoices(slot.kind);
  }catch(e){showDimension(slot,'新文件未保存：'+file.name+'；'+e.message+(slot.file?'。继续保留上次成功上传的文件。':''));}
  finally{slot.busy=false;if(result)render();updateDownloads();}
 };
 slot.clear.onclick=async()=>{
  slot.busy=true;updateDownloads();
  try{await FulfillmentCache.removeDimension(slot.kind);slot.file=null;slot.data=null;slot.cached=false;clearDimensionChoices(slot.kind);showDimension(slot,'已移除文件并清除缓存，按其余已上传文件重新计算。');}
  catch(e){showDimension(slot,'缓存清除失败：'+e.message+'。原文件仍保留，请重试。');}
  finally{slot.busy=false;if(result)render();updateDownloads();}
 };
 slot.reference.textContent='正在恢复缓存…';
 FulfillmentCache.getDimension(slot.kind).then(file=>{
  if(file){slot.cached=true;const data=parseDimension(file,slot.kind);slot.file=file;slot.data=data;}showDimension(slot,file?'已从浏览器缓存恢复。':'');
 }).catch(e=>showDimension(slot,'缓存恢复失败：'+e.message+'。请重新上传或清除缓存。')).finally(()=>{slot.busy=false;if(result)render();updateDownloads();});
}
const versionKey='gylsjqx-fulfillment-export-versions',memoryVersions=Object.create(null);
function savedVersions(){
 const raw=localStorage.getItem(versionKey);
 try{const value=JSON.parse(raw||'{}');return value&&typeof value==='object'&&!Array.isArray(value)?value:{};}catch(_){return {};}
}
function nextDownload(base){
 const valid=value=>Number.isSafeInteger(value)&&value>=0?value:0;
 let versions={};try{versions=savedVersions();}catch(_){}
 const source=/^(.*)[_-]V(\d+)\.xlsx?$/i.exec(filename.trim());
 const inherited=source&&source[1]+'.xlsx'===base?valid(Number(source[2])):0;
 const previous=Math.max(valid(versions[base]),memoryVersions[base]||0,inherited);
 if(previous===Number.MAX_SAFE_INTEGER)throw Error('版本号已达到安全上限，请更换文件名');
 const version=previous+1;return {base,version,name:base.replace(/\.xlsx$/i,`_V${version}.xlsx`)};
}
function rememberDownload({base,version}){
 memoryVersions[base]=version;
 try{localStorage.setItem(versionKey,JSON.stringify({...savedVersions(),[base]:version}));return true;}catch(_){return false;}
}
const divisionResult=division=>{const rows=[],sources=[];for(const [i,row]of(result?.rows||[]).entries())if(String(row[C.COLUMNS.indexOf('事业部')]?.v??'').trim()===division){rows.push(row);sources.push(result.sources?.[i]);}return {rows,sources};};
function updateDownloads(){
 const loading=busy||$('file').disabled||periodSources.some(slot=>slot.busy)||divisionBusy||dimensionSlots.some(slot=>slot.busy),blocked=loading||!validation?.passed;
 $('choose-file').disabled=loading;
 for(const slot of periodSources){slot.input.disabled=loading;slot.clear.disabled=loading;}
 divisionInput.disabled=loading;divisionClear.disabled=loading;
 for(const slot of dimensionSlots){slot.input.disabled=loading;slot.clear.disabled=loading;}
 $('division-confirmation').disabled=loading;
 $('download').disabled=blocked||missingAssignments>0||!result||!sourceBytes;
 $('replace-previous').disabled=blocked||!result||!sourceBytes;
 $('previous-file').disabled=$('replace-previous').disabled;
 for(const button of divisionButtons){const hasRows=divisionResult(button.dataset.downloadDivision).rows.length>0;button.disabled=blocked||missingAssignments>0||!hasRows;button.title=missingAssignments?'请先确认事业部和销售分渠道':hasRows?'仅下载该事业部的汇总表':'暂无该事业部数据';}
}
const conversionInfo=p=>({formulaCount:p.formulaCount,correctedCount:p.correctedCount,preservedAuxiliaryCount:p.preservedAuxiliaryCount||0,imageCount:p.imageCount,converted:p.converted,clearedFilterCount:p.clearedFilterCount||0,normalizedSheetCount:p.normalizedSheetCount||0,failed:p.issues.length>0});
function checkPrepared(prepared,merged){const check=V.validate(prepared.book,merged,C);if(prepared.issues.length){check.passed=false;check.issues.unshift(...prepared.issues);}return check;}
function clearDimensionChoices(kind){
 if(kind==='roster')clearDivisionChoices();
 if(kind==='channels'){channelChoices.current.clear();channelChoices.previous.clear();}
}
function clearDivisionChoices(){
 channelChoices.current.clear();channelChoices.previous.clear();
 divisionChoices.current.clear();divisionChoices.previous.clear();
 divisionChecks=[];missingAssignments=0;$('division-confirmation').hidden=true;$('division-items').innerHTML='';
}
function resetCurrent(){clearDivisionChoices();result=null;rawCurrent=null;rawPrevious=null;sourceBytes=null;validation=null;formulaInfo=null;seriesBase=[];seriesPrevious=null;$('seriesComparisonSection').hidden=true;$('result').hidden=true;$('quantityValidation').hidden=true;$('mergeReview').hidden=true;$('warnings').textContent='';updateDownloads();}
function render(){
 const dimensions=Object.fromEntries(dimensionSlots.map(slot=>[slot.kind,slot.data]));
 // Reclassify both comparison views consistently without changing either stored source snapshot.
 const classify=(raw,period)=>C.classifyDivisions(FulfillmentDimensions.apply(raw,dimensions),divisionChoices[period],{channels:dimensions.channels,channelChoices:channelChoices[period]});
 result=classify(rawCurrent,'current');
 seriesPrevious=classify(rawPrevious,'previous');
 showDivisionChecks();
 const series=validation?.passed?C.seriesSources(seriesPrevious,result):null;
 seriesBase=series?C.seriesComparison(series.previous,series.current,true,periodSources.every(slot=>slot.data&&!slot.data.error)):[];
 result.differences=validation?.passed?C.difference(seriesPrevious,result):[];
 result.seriesComparison=seriesBase;
 result.review=C.reviewRows(result,validation);
 const hasPeriodSource=periodSources.some(slot=>slot.data);
 const directory=supplierDivision&&hasPeriodSource?{filename:supplierDivision.name,book:XLSX.read(supplierDivision.bytes,{type:'array',cellNF:true,cellFormula:true})}:null;
 const comparisons=series?periodSources.map(slot=>FulfillmentPurchase.enrich({filename,comparison:seriesBase,...series,purchase:slot.data,directory,byMaterial:true,seriesByCode:dimensions.product?.seriesByCode,kind:slot.kind,showPeriodColumns:hasPeriodSource})):[];
 const [purchase,receipt,notice]=comparisons;
 const purchaseReview=purchase?.reviewIssues||[],receiptReview=receipt?.reviewIssues||[],noticeReview=notice?.reviewIssues||[];
 if(purchase){
  const base=C.MATERIAL_SERIES_COLUMNS,quantityAt=base.indexOf('备注'),afterCode=base.indexOf('物料编码')+1;
  const hasColumns=purchase.columns.length>base.length;
  const headings=hasColumns?[...comparisons.map(source=>source.columns[quantityAt]),'单据差异数量']:[];
  result.seriesColumns=[...base.slice(0,afterCode),'SKU','名称',...base.slice(afterCode,quantityAt),...headings,...base.slice(quantityAt)];
  result.seriesComparison=seriesBase.flatMap((row,i)=>{
   const quantities=hasColumns?comparisons.map(source=>source.rows[i][quantityAt]):[];
   const docDiff=hasColumns?FulfillmentPurchase.documentDifference(...quantities):null;
   const delta=row[base.indexOf('差异数量')];
   if(FulfillmentPurchase.explainedDifference(delta,...quantities))return [];
   if(delta.v===0&&!(docDiff?.t==='n'&&docDiff.v!==0))return [];
   const item=dimensions.product?.detailsByCode.get(row[afterCode-1].v);
   const details=[item?.sku,item?.name].map(value=>({t:'s',v:value||'',z:'@'}));
   if(docDiff)quantities.push(docDiff);
   return [[...row.slice(0,afterCode),...details,...row.slice(afterCode,quantityAt),...quantities,row[quantityAt],receipt.rows[i].at(-1)]];
  });
  result.review.push(...purchaseReview.map(issue=>C.REVIEW_COLUMNS.map(column=>({t:'s',v:({'核对类型':'新增采购数量','来源工作表':'采购订单','来源位置':issue.source,'物料编码':issue.code,'核对字段':'采购日期／采购数量／系列归属','原值':[issue.supplier,issue.order,issue.qty==null?'':'采购数量 '+issue.qty].filter(Boolean).join('；'),'结果':'待核对','需要处理':issue.reason})[column]||'',z:'@'}))));
  result.review.push(...receiptReview.map(issue=>C.REVIEW_COLUMNS.map(column=>({t:'s',v:({'核对类型':'采购入库数量','来源工作表':'采购入库单','来源位置':issue.source,'物料编码':issue.code,'核对字段':'入库日期／实收数量／系列归属','原值':[issue.supplier,issue.document,issue.order,issue.qty==null?'':'实收数量 '+issue.qty].filter(Boolean).join('；'),'结果':'待核对','需要处理':issue.reason})[column]||'',z:'@'}))));
  result.review.push(...noticeReview.map(issue=>C.REVIEW_COLUMNS.map(column=>({t:'s',v:({'核对类型':'收料通知数量','来源工作表':'收料通知单','来源位置':issue.source,'物料编码':issue.code,'核对字段':'收料日期／通知数量／系列归属','原值':[issue.supplier,issue.document,issue.order,issue.qty==null?'':'通知数量 '+issue.qty].filter(Boolean).join('；'),'结果':'待核对','需要处理':issue.reason})[column]||'',z:'@'}))));
 }
 const number=value=>value==null?'待核验':C.formatCell({t:'n',v:Number(value),z:'0'});
 const groupedIssues=new Map();
 for(const issue of validation?.issues||[]){const key=[issue.sheet,issue.cell,issue.field].join('\0');if(!groupedIssues.has(key))groupedIssues.set(key,{...issue,messages:[]});const group=groupedIssues.get(key);if(!group.messages.includes(issue.message))group.messages.push(issue.message);}
 $('quantityValidation').hidden=false;
 $('quantityStatus').textContent=validation?(validation.passed?'六个数量字段校验通过。':`数量校验未通过：${groupedIssues.size} 处，请修正源表后重新上传。汇总下载已暂停，请查看下方核对明细。`):'缺少原文件，无法校验数量，请重新上传。汇总下载已暂停，请查看下方核对明细。';
 $('formulaStatus').textContent=formulaInfo?.failed?'存在无法完成的公式或单元格转换，具体位置见下方提示。':formulaInfo?.formulaCount?`已处理 ${formulaInfo.formulaCount} 个公式，修正 ${formulaInfo.correctedCount} 处保存结果${formulaInfo.imageCount?`；${formulaInfo.imageCount} 张公式图片已转为普通图片`:''}。下载的所有工作表均不含单元格公式。`:'下载的所有工作表均只保留数值和原有内容，不含单元格公式。';
 if(formulaInfo?.clearedFilterCount)$('formulaStatus').textContent=`已自动清除 ${formulaInfo.clearedFilterCount} 个工作表的筛选条件。`+$('formulaStatus').textContent;
 if(formulaInfo?.normalizedSheetCount&&!formulaInfo.failed)$('formulaStatus').textContent+=`已统一 ${formulaInfo.normalizedSheetCount} 个工作表的日期、数量和文本格式。`;
 if(formulaInfo?.preservedAuxiliaryCount&&!formulaInfo.failed)$('formulaStatus').textContent+=`${formulaInfo.preservedAuxiliaryCount} 个不参与汇总的辅助列公式已移除，保留原显示结果。`;
 $('quantityChecks').innerHTML='<table><thead><tr>'+['来源工作表','数量字段','原表核算合计','汇总合计','差额（汇总－原表）','结果'].map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+(validation?.checks||[]).map(c=>'<tr>'+[c.sheet,c.field,number(c.sourceTotal),number(c.summaryTotal),number(c.difference),c.status].map(v=>'<td>'+esc(v)+'</td>').join('')+'</tr>').join('')+'</tbody></table>';
 $('quantityIssues').innerHTML=[...groupedIssues.values()].map(i=>'<li><strong>'+esc(i.sheet+(i.cell?'!'+i.cell:'')+' · '+i.field)+'</strong><br>'+i.messages.map(esc).join('<br>')+'</li>').join('');
 $('warnings').textContent=result.warnings.join('\n');
 $('count').textContent=`共 ${result.rows.length} 条，预览前 ${Math.min(100,result.rows.length)} 条；下载文件包含汇总表、系列对比和保留的原工作表，所有单元格公式均转为值。合并核对请在页面查看。`;
 const table=(columns,rows)=>'<table><thead><tr>'+columns.map(v=>'<th>'+esc(v)+'</th>').join('')+'</tr></thead><tbody>'+rows.slice(0,100).map(row=>'<tr>'+row.map(c=>'<td>'+esc(C.formatCell(c))+'</td>').join('')+'</tr>').join('')+'</tbody></table>';
 $('seriesComparisonSection').hidden=!purchase;
 if(purchase){
  $('series-filter-status').textContent=`已隐藏 ${seriesBase.length-result.seriesComparison.length} 条无差异或已抵消的记录，显示 ${result.seriesComparison.length} 条。数量按原始精确值比较，整数格式仅用于显示。`;
  $('series-preview').innerHTML=table(result.seriesColumns,result.seriesComparison);
  $('purchase-status').textContent=(purchase.range?`采购日期范围：${purchase.range.start} 至 ${purchase.range.end}（含首尾）。`:'履约文件名需要包含日期区间，例如2026.11.13-11.19。')+(periodSources[0].data?`已对应 ${purchase.stats.matchedRows||0} 条采购明细；${purchaseReview.length} 项待核对，来源见下方。`:'请上传采购订单后统计新增采购数量；刷新后需重新选择采购订单。');
  $('purchase-issues').innerHTML=table(['来源','单据编号','物料编码','供应商','采购数量','需要处理'],purchaseReview.map(i=>[i.source,i.order,i.code,i.supplier,i.qty,i.reason].map(v=>typeof v==='number'?{t:'n',v,z:'0'}:{v:v??''})));
  $('purchase-issues-details').hidden=!purchaseReview.length;
  $('receipt-status').textContent=(receipt.range?`入库日期范围：${receipt.range.start} 至 ${receipt.range.end}（含首尾）。`:'履约文件名需要包含日期区间，例如2026.11.13-11.19。')+(periodSources[1].data?`已对应 ${receipt.stats.matchedRows||0} 条入库明细；${receiptReview.length} 项待核对，来源见下方。`:'请上传采购入库单后统计本期实收数量；刷新后需重新选择采购入库单。');
  $('receipt-issues').innerHTML=table(['来源','入库单号','采购订单号','物料编码','供应商','实收数量','需要处理'],receiptReview.map(i=>[i.source,i.document,i.order,i.code,i.supplier,i.qty,i.reason].map(v=>typeof v==='number'?{t:'n',v,z:'0'}:{v:v??''})));
  $('receipt-issues-details').hidden=!receiptReview.length;
  $('notice-status').textContent=periodSources[2].data?'收料通知单已对应 '+(notice.stats.matchedRows||0)+' 条明细，'+noticeReview.length+' 项待核对。':'尚未上传收料通知单。';
  $('notice-issues').innerHTML=table(['来源','收料通知单号','采购订单号','物料编码','供应商','通知数量','需要处理'],noticeReview.map(i=>[i.source,i.document,i.order,i.code,i.supplier,i.qty,i.reason].map(v=>typeof v==='number'?{t:'n',v,z:'0'}:{v:v??''})));
  $('notice-issues-details').hidden=!noticeReview.length;
 }
 $('preview').innerHTML=table(C.SUMMARY_COLUMNS,C.summaryRows(result.rows,result.sources));$('diff-preview').innerHTML=validation?.passed?table(C.DIFF_COLUMNS,result.differences):'<p>本次数量未通过校验，未更新历史和差异。</p>';
 $('mergeReview').hidden=false;$('reviewStatus').textContent=`事业部、渠道及日期范围需核对 ${result.review.filter(row=>['事业部／渠道','日期范围'].includes(row[0].v)&&row[12].v==='需核对').length} 项；${result.dimensionReview?'已结合运营规则和上传维度表整理归属。':'已按运营规则和履约表整理归属。'}${result.productReview?'商品系列需核对 '+result.productReview.length+' 项。':''}下方显示前 100 条核对明细。`;$('review-preview').innerHTML=table(C.REVIEW_COLUMNS,result.review);
 $('result').hidden=false;updateDownloads();
}
async function show(history,restored=false){
 if(!history){showFileReference('','尚未上传订单履约表');$('status').textContent='等待首次上传';$('history').textContent='尚无历史数据。可先上传上周版本，再上传本次文件；建立上一版后将固定不变。';return;}
 filename=history.current.filename;sourceBytes=history.current.sourceBytes||null;formulaInfo=history.current.formulaInfo||null;
 if(sourceBytes){
  const prepared=await FulfillmentValues.prepare(sourceBytes),converted=prepared.formulaCount||prepared.clearedFilterCount||prepared.normalizedSheetCount,rebuilt=converted||history.current.result.sources?.length!==history.current.result.rows.length||history.current.result.sources?.some(source=>!source?.sheet||!Number.isInteger(source.row)),merged=rebuilt?C.merge(prepared.book,filename):C.refreshQuantities(C.includeSavedBuyer(history.current,prepared.book),prepared.book),quantityChanged=JSON.stringify(merged.rows)!==JSON.stringify(history.current.result.rows);
  validation=checkPrepared(prepared,merged);sourceBytes=prepared.bytes;
  if(converted||prepared.converted)formulaInfo=conversionInfo(prepared);
  if(rebuilt||prepared.converted||quantityChanged){
   history={...history,current:{...history.current,result:merged,sourceBytes,formulaInfo}};
   // Migrate only the current snapshot; the previous summary remains the recorded historical baseline.
   if(validation.passed)await FulfillmentCache.replace(history);
  }
 }else validation=null;
 rawPrevious=C.includeSavedBuyer(history.previous)||null;rawCurrent=history.current.result;
 if(!rawCurrent.rows.length){
  resetCurrent();
  $('status').textContent='跳过空白行后没有可汇总的明细，请重新上传履约表。';
  showFileReference(filename,$('status').textContent);
  return;
 }
 result={...rawCurrent,differences:validation?.passed?C.difference(rawPrevious,rawCurrent):[]};
 const describe=s=>`${s.filename}（${new Date(s.savedAt).toLocaleString('zh-CN')}）`;
 $('history').textContent=`本次：${describe(history.current)}\n上次：${history.previous?describe(history.previous)+'【已固定】':'尚无，可点击“替换上一版”选择上周文件；或继续上传本次文件，将当前版本设为固定基准'}\n${validation?.passed?`差异：${result.differences.length} 个物料；数量为本次减上次。`:'缓存数据需通过数量校验后才能继续使用。'}`;
 $('status').textContent=result.counts.map(x=>`${x.sheet}：${x.count} 条`).join('　');
 showFileReference(filename,(restored?'已从浏览器缓存恢复。\n':'')+(validation?.passed?`处理完成：共 ${result.rows.length} 条，数量校验通过。`:validation?'数量校验未通过，请查看下方核对明细。':'缓存缺少原文件，请重新上传后校验。'),history.current.savedAt);
 render();
}
$('file').disabled=true;$('status').textContent='正在读取历史数据…';
showFileReference('','正在恢复订单履约表缓存…');
const ready=FulfillmentCache.get().then(history=>show(history,true)).catch(e=>{resetCurrent();$('status').textContent='历史读取失败：'+e.message;showFileReference('','缓存恢复失败：'+e.message+'。请重新上传。');}).finally(()=>{$('file').disabled=false;updateDownloads();});
$('file').onchange=async()=>{
 await ready;const file=$('file').files[0];if(!file)return;
 resetCurrent();filename=file.name;
 if(file.size>60*1024*1024){$('status').textContent='文件超过60MB，请缩小后重试';showFileReference(filename,'处理失败：'+$('status').textContent+'。已保存的历史保持不变。');$('file').value='';return;}
 $('status').textContent='正在计算公式、校验数量并保存历史…';$('file').disabled=true;updateDownloads();
 showFileReference(filename,'正在处理：计算公式、校验数量并保存历史…');
 try{
  const prepared=await FulfillmentValues.prepare(await file.arrayBuffer()),merged=C.merge(prepared.book,file.name);
  formulaInfo=conversionInfo(prepared);
  if(!merged.rows.length)throw Error('没有可合并的数据，未更新历史');
  validation=checkPrepared(prepared,merged);
  if(!validation.passed){sourceBytes=prepared.bytes;rawCurrent=merged;result={...merged,differences:[]};$('status').textContent='数量校验未通过，请查看下方差异。';showFileReference(filename,'数量校验未通过，暂不能下载。请查看下方核对明细；已保存的历史保持不变。');$('history').textContent='本次文件未保存为历史基准，上次和本次已保存的历史保持不变。';render();return;}
  const range=FulfillmentPurchase.dateRange(file.name),comparisonPeriod=range?{start:range.start,end:range.end}:null;
  const history=await FulfillmentCache.save({filename:file.name,savedAt:new Date().toISOString(),result:merged,sourceBytes:prepared.bytes,formulaInfo,comparisonPeriod});
  await show(history);
 }catch(e){resetCurrent();$('status').textContent='处理失败：'+e.message+'。保留原有历史，请重新上传。';showFileReference(filename,$('status').textContent);}
 finally{$('file').disabled=false;$('file').value='';updateDownloads();}
};
$('replace-previous').onclick=()=>{if(!$('replace-previous').disabled)$('previous-file').click();};
$('previous-file').onchange=async()=>{
 await ready;const input=$('previous-file'),file=input.files[0];if(!file)return;
 if(busy||$('replace-previous').disabled){input.value='';return;}
 if(file.size>60*1024*1024){$('status').textContent='上一版文件超过60MB，请缩小后重试。原上一版和本次保持不变。';input.value='';return;}
 busy=true;$('file').disabled=true;updateDownloads();$('status').textContent='正在校验要替换的上一版…';let saved=false;
 try{
  const prepared=await FulfillmentValues.prepare(await file.arrayBuffer()),merged=C.merge(prepared.book,file.name);
  if(!merged.rows.length)throw Error('没有可合并的数据');
  const check=checkPrepared(prepared,merged);
  if(!check.passed){const issue=check.issues[0];throw Error('数量或公式校验未通过'+(issue?`：${issue.sheet||''}${issue.cell?'!'+issue.cell:''} ${issue.message}`:'，请核对源文件数量'));}
  const history=await FulfillmentCache.replacePrevious({filename:file.name,savedAt:new Date().toISOString(),result:merged,sourceBytes:prepared.bytes,formulaInfo:conversionInfo(prepared)});
  saved=true;divisionChoices.previous.clear();channelChoices.previous.clear();await show(history);$('status').textContent='已替换上一版：'+file.name+'。之后普通上传只更新本次，上次保持固定。';
 }catch(e){$('status').textContent=saved?'上一版已替换，但页面恢复失败：'+e.message+'。请刷新重试。':'上一版替换失败：'+e.message+'。原上一版和本次保持不变。';}
 finally{busy=false;$('file').disabled=false;input.value='';updateDownloads();}
};
async function styledBytes(result){const book=C.workbook(result);const zip=await JSZip.loadAsync(XLSX.write(book,{type:'array',bookType:'xlsx'}));const parser=new DOMParser(),serializer=new XMLSerializer(),ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';const styles=parser.parseFromString(await zip.file('xl/styles.xml').async('string'),'application/xml');const el=(name,attrs)=>{const e=styles.createElementNS(ns,name);for(const [k,v] of Object.entries(attrs||{}))e.setAttribute(k,v);return e;};const borders=styles.getElementsByTagName('borders')[0],borderId=borders.children.length;
 const border=el('border');
 for(const side of ['left','right','top','bottom']){
  const edge=el(side,{style:'thin'});edge.append(el('color',{rgb:'FF404040'}));border.append(edge);
 }
 borders.append(border);borders.setAttribute('count',borders.children.length);
 const xfs=styles.getElementsByTagName('cellXfs')[0],existing=[...xfs.children],offset=existing.length;for(const old of existing){const xf=old.cloneNode(true);xf.setAttribute('borderId',borderId);xf.setAttribute('applyBorder','1');xf.setAttribute('applyAlignment','1');xf.setAttribute('fillId','0');for(const a of [...xf.getElementsByTagName('alignment')])a.remove();xf.append(el('alignment',{horizontal:'center',vertical:'center',wrapText:'0',shrinkToFit:'0'}));xfs.append(xf);}const fills=styles.getElementsByTagName('fills')[0],fillId=fills.children.length,fill=el('fill'),pattern=el('patternFill',{patternType:'solid'});pattern.append(el('fgColor',{rgb:'FF315B9D'}),el('bgColor',{indexed:'64'}));fill.append(pattern);fills.append(fill);fills.setAttribute('count',fills.children.length);const fonts=styles.getElementsByTagName('fonts')[0];for(const f of fonts.children){let size=f.getElementsByTagName('sz')[0];if(!size){size=el('sz');f.append(size);}size.setAttribute('val','11');}const fontId=fonts.children.length,font=fonts.children[0].cloneNode(true);for(const c of [...font.getElementsByTagName('color')])c.remove();font.append(el('b'),el('color',{rgb:'FFFFFFFF'}));fonts.append(font);fonts.setAttribute('count',fonts.children.length);const headerStyle=xfs.children.length,header=xfs.children[offset].cloneNode(true);header.setAttribute('fillId',fillId);header.setAttribute('fontId',fontId);header.setAttribute('applyFill','1');header.setAttribute('applyFont','1');xfs.append(header);xfs.setAttribute('count',xfs.children.length);zip.file('xl/styles.xml',serializer.serializeToString(styles));
 for(let index=0;index<book.SheetNames.length;index++){
  const path='xl/worksheets/sheet'+(index+1)+'.xml',sheet=parser.parseFromString(await zip.file(path).async('string'),'application/xml');
  // Use static lists so updating a style doesn't invalidate a live collection on every cell.
  for(const c of sheet.querySelectorAll('c')){
   const address=c.getAttribute('r'),point=/^([A-Z]+)(\d+)$/.exec(address);
   c.setAttribute('s',point[2]==='1'?headerStyle:offset+Number(c.getAttribute('s')||0));
  }
  for(const r of sheet.querySelectorAll('row')){
   r.setAttribute('ht',r.getAttribute('r')==='1'?'22':'18');r.setAttribute('customHeight','1');
  }
  zip.file(path,serializer.serializeToString(sheet));
 }
 return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});}
async function download(division=''){
 if(!result||busy||$('file').disabled)return;
 if(missingAssignments||!validation?.passed||(!division&&!sourceBytes))return;
 const subset=division?divisionResult(division):null;if(division&&!subset.rows.length)return;
 busy=true;$('file').disabled=true;updateDownloads();
 try{
  const blob=division?await styledBytes(subset):await FulfillmentExport(await styledBytes(result),sourceBytes);
  const base=division?C.exportFilename(filename).replace(/\.xlsx$/, '-'+division+'.xlsx'):C.exportFilename(filename);
  const next=nextDownload(base),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=next.name;
  try{a.click();}finally{setTimeout(()=>URL.revokeObjectURL(url),1000);}
  const saved=rememberDownload(next);
  $('status').textContent='已生成：'+next.name+(saved?'':'。浏览器无法保存版本记录，版本号仅在本页递增，刷新后可能重新计数。');
 }catch(e){$('status').textContent='导出失败：'+e.message;}
 finally{busy=false;$('file').disabled=false;updateDownloads();}
}
$('download').onclick=()=>download();
for(const button of divisionButtons)button.onclick=()=>download(button.dataset.downloadDivision);
window.FulfillmentToolReady=true;
})();
