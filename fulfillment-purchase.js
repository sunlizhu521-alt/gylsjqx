(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/xlsx.full.min.js'),require('./fulfillment-core.js'),require('./fulfillment-validation.js'),require('./fulfillment-check-core.js'));else root.FulfillmentPurchase=factory(root.XLSX,root.FulfillmentCore,root.FulfillmentValidation,root.FulfillmentCheckCore);})(typeof globalThis!=='undefined'?globalThis:this,function(X,C,V,Check){
'use strict';
const norm=Check.norm,text=v=>String(v??'').trim(),cell=v=>({t:'s',v,z:'@'}),key=values=>JSON.stringify(values.map(text));
const supplierKey=value=>norm(C.supplierName(value));
function dateRange(filename){
 const matches=[...String(filename).matchAll(/((?:19|20)\d{2})[./年-](\d{1,2})[./月-](\d{1,2})日?\s*[-—–~至]\s*(?:((?:19|20)\d{2})[./年-])?(\d{1,2})[./月-](\d{1,2})日?/g)];
 if(matches.length!==1)return null;
 const [,ys,ms,ds,ye,me,de]=matches[0],startYear=Number(ys),endYear=ye?Number(ye):startYear+(Number(me)<Number(ms)?1:0);
 const iso=(y,m,d)=>`${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`,start=iso(startYear,ms,ds),end=iso(endYear,me,de),a=C.dateCell({v:start}),b=C.dateCell({v:end});
 if(a.t!=='n'||b.t!=='n'||b.v<a.v)return null;
 const label=(startYear!==endYear?startYear+'.':'')+Number(ms)+'.'+Number(ds)+'-'+(startYear!==endYear?endYear+'.':'')+Number(me)+'.'+Number(de)+'新增采购订单';
 return {start,end,startSerial:a.v,endSerial:b.v,label};
}
const fields={date:['采购日期','下单日期'],order:['单据编号','采购订单号'],supplier:['供应商','供应商全称','供应商名称'],code:['物料编码'],qty:['采购数量'],department:['事业部'],buyer:['采购下单人'],channel:['销售分渠道','销售分渠道部'],short:['供应商简称'],series:['系列','销售系列']};
const receiptFields={...fields,date:['入库日期'],order:['订单单号','采购订单号'],document:['单据编号','入库单号'],qty:['实收数量','入库数量']};
const noticeFields={...fields,date:['收料日期','业务日期','单据日期','日期'],order:['订单单号','采购订单号','订单号','源单单号','源单编号'],document:['收料通知单号','收料通知单编号','单据编号'],qty:['通知数量','收料数量','交货数量']};
const sources={
 purchase:{fields,date:'采购日期',quantity:'采购数量',name:'采购订单',column:'新增采购订单'},
 receipt:{fields:receiptFields,date:'入库日期',quantity:'实收数量',name:'采购入库单',column:'采购入库单数量'},
 notice:{fields:noticeFields,date:'收料日期',quantity:'通知数量',name:'收料通知单',column:'新增收料通知单数量'}
};
function tables(input,aliases,required,preferAlias=false){
 const found=[];
 for(const name of input.book.SheetNames){
  const sheet=input.book.Sheets[name],rows=new Map();
  for(const [address,c]of Object.entries(sheet))if(/^[A-Z]+[1-9]\d*$/.test(address)&&(c.v!=null&&c.v!==''||c.f)){const p=X.utils.decode_cell(address);if(!rows.has(p.r))rows.set(p.r,[]);rows.get(p.r).push([p.c,c]);}
  for(const r of [...rows.keys()].filter(r=>r<30).sort((a,b)=>a-b)){
   const map={};for(const [field,names]of Object.entries(aliases)){const columns=rows.get(r).filter(([,c])=>names.includes(norm(c.v)));if(!columns.length)continue;
    const preferred=preferAlias&&names.find(name=>columns.some(([,c])=>norm(c.v)===name));
    map[field]=columns.filter(([,c])=>!preferred||norm(c.v)===preferred).map(([col])=>col);
   }
   if(!required.every(f=>map[f]))continue;
   for(const [field,columns]of Object.entries(map))if(columns.length>1)throw Error(`${input.filename} / ${name}：${aliases[field].join('／')}表头重复`);
   found.push({name,sheet,header:r,map:Object.fromEntries(Object.entries(map).map(([k,v])=>[k,v[0]])),rows:[...rows.keys()].filter(n=>n>r).sort((a,b)=>a-b)});break;
  }
 }
 return found;
}
function reader(input){
 const read=V.createReader(input.book);
 return (table,r,field)=>{
  const col=table.map[field];if(col==null)return '';
  let point={r,c:col};const merge=(table.sheet['!merges']||[]).find(m=>m.s.r<=r&&r<=m.e.r&&m.s.c<=col&&col<=m.e.c);
  if(merge){if(field==='qty'&&r>merge.s.r)return 0;point=merge.s;}
  const address=X.utils.encode_cell(point),c=table.sheet[address];if(!c)return '';
  if(c.t==='e'||c.f&&(c.t==='z'||c.v==null||c.v===''))throw Error(`${table.name}!${address}：错误值或公式结果缺失`);
  if(c.f)return read(table.name,address);
  return ['code','order','document'].includes(field)&&typeof c.v==='number'&&c.z&&c.z!=='General'?X.utils.format_cell(c):c.v??'';
 };
}
function parse(input,kind='purchase'){
 const {fields:aliases,date:dateLabel,quantity,name}=sources[kind];
 const required=['date','order','supplier','code','qty'];
 const selected=tables(input,aliases,required,kind==='notice');
 if(!selected.length)throw Error(name+'缺少必要表头：'+required.map(f=>aliases[f].join('／')).join('、'));
 const records=[],read=reader(input),date1904=!!input.book.Workbook?.WBProps?.date1904;
 for(const table of selected)for(const r of table.rows){
  const values={},issues=[];
  for(const field of Object.keys(aliases))try{values[field]=read(table,r,field);}catch(e){values[field]='';issues.push(e.message);}
  if(!Object.values(values).some(v=>norm(v))&&!issues.length)continue;
  if(!norm(values.code)&&!norm(values.order)&&[values.supplier,values.date,values.buyer,kind==='notice'&&values.document].some(v=>/^(合计|总计|小计)$/.test(norm(v))))continue;
  const source=input.filename+' / '+table.name+'!'+X.utils.encode_cell({r,c:table.map.qty});
  const date=C.dateCell({v:values.date},date1904);
  let day=date.t==='n'?Math.floor(date.v):null;
  if(kind==='notice'&&(date.z!==C.DATE_FORMAT||/陆续交货/.test(String(values.date))))day=null;
  if(day===null||!norm(values.date))issues.push(dateLabel+'为空或无效，请核实具体日期');
  let qty=null;try{
   qty=Check.number(values.qty);if(qty<0)throw Error(quantity+'为负数');
   if(typeof values.qty==='string'){
    const a=decimal(values.qty.normalize('NFKC').trim().replace(/(?<=\d),(?=\d{3}(?:\D|$))/g,'')),b=decimal(qty),scale=Math.max(a.scale,b.scale);
    if(a.units*10n**BigInt(scale-a.scale)!==b.units*10n**BigInt(scale-b.scale))throw Error(quantity+'超出精确计算范围');
   }
  }catch(e){issues.push(quantity+'：'+e.message);qty=null;}
  if(!norm(values.code))issues.push('物料编码为空');if(!norm(values.supplier))issues.push('供应商为空');
  records.push({...Object.fromEntries(Object.entries(values).map(([k,v])=>[k,text(v)])),qty,date:day,source,issues});
 }
 return {filename:input.filename,records};
}
function enrich({filename,comparison=[],current,previous,purchase,directory,seriesByCode,byMaterial=false,kind='purchase',showPeriodColumns=false}){
 const receipt=kind==='receipt',linkedDocument=kind!=='purchase',range=dateRange(filename),source=sources[kind];
 const label=source.column;
 if(range)range.label=range.label.replace(/新增采购订单$/,label);
 const base=byMaterial?C.MATERIAL_SERIES_COLUMNS:C.SERIES_COLUMNS;
 const quantityAt=base.indexOf('备注'),groupSize=base.indexOf('上期未交付数据');
 if(!range&&!purchase&&!showPeriodColumns)return {columns:base,rows:comparison,issues:[],reviewIssues:[],stats:{},range};
 const columns=[...base.slice(0,quantityAt),range?.label||label+'（日期待确认）',...base.slice(quantityAt)];
 const issues=[],stats={periodRows:0,matchedRows:0,unmatchedRows:0,uncertainRows:0},totals=new Map(),uncertain=new Set(),receiptIssues=new Map();
 const currentLinkedIssues=new Set();let includeReview=()=>true;
 const recordIssue=(issue,candidates,currentMatch=false)=>{
  issues.push(issue);
  if(currentMatch)currentLinkedIssues.add(issue);
  for(const k of candidates){uncertain.add(k);if(receipt){if(!receiptIssues.has(k))receiptIssues.set(k,[]);receiptIssues.get(k).push(issue);}}
 };
 const receiptJudgment=k=>{
  const pending=receiptIssues.get(k);if(!pending?.length)return '';
  const amounts=new Map(),unknown=pending.filter(issue=>issue.qty==null).length;
  let quantity='实收数量无法确定';
  if(unknown<pending.length){
   for(const issue of pending)if(issue.qty!=null)add(amounts,k,issue.qty);
   try{quantity=String(numeric(amounts.get(k)).v);}catch(e){quantity=e.message;}
  }
  const summary=`入库核对：已确认入库数量：${numeric(totals.get(k)).v}；待核对候选数量：${quantity}${unknown?`（${unknown}条实收数量无法确定）`:''}。候选数量归属或数据尚未确认，不能计作本组入库。`;
  return summary+'\n'+pending.map(issue=>[issue.source,issue.document?'入库单号：'+issue.document:'',issue.order?'采购订单号：'+issue.order:'',issue.qty==null?'实收数量无法确定':'实收数量：'+issue.qty,issue.reason].filter(Boolean).join('；')).join('\n');
 };
 const finish=placeholder=>({columns,rows:comparison.map(row=>{
  const k=key(row.slice(0,groupSize).map(c=>c.v)),tail=row.slice(quantityAt);
  const note=receipt?(placeholder&&/待核对|日期待确认/.test(placeholder)?'入库核对：实收数量无法确定；'+issues.map(issue=>[issue.source,issue.reason].filter(Boolean).join('：')).join('；'):receiptJudgment(k)):'';
  if(note)tail[1]=cell([String(tail[1]?.v??''),note].filter(Boolean).join('\n'));
  return [...row.slice(0,quantityAt),placeholder?cell(placeholder):uncertain.has(k)?cell('待核对'):numeric(totals.get(k)),...tail];
 }),issues,reviewIssues:issues.filter(includeReview),stats,range});
 if(!range){issues.push({source:filename,reason:'文件名中没有唯一有效日期区间，请使用例如2026.11.13-11.19'});return finish('日期待确认');}
 if(!purchase)return finish('未上传'+source.name);
 if(purchase.error){issues.push({source:purchase.filename,reason:purchase.error});return finish(kind==='notice'?'收料通知单待核对':receipt?'入库文件待核对':'采购文件待核对');}
 let catalog,owners=new Map();
 try{
  catalog=Check.supplierDirectory(directory,supplierKey);
  if(directory){
   const aliases={supplier:fields.supplier,code:['正确物料编码','物料编码'],buyer:fields.buyer},read=reader(directory);
   for(const table of tables(directory,aliases,['supplier','code','buyer']))for(const r of table.rows){
    const supplier=supplierKey(read(table,r,'supplier')),code=norm(read(table,r,'code')),buyer=text(read(table,r,'buyer'));if(!supplier||!code||!buyer)continue;
    const k=key([supplier,code]);if(!owners.has(k))owners.set(k,new Set());owners.get(k).add(buyer);
   }
  }
 }catch(e){issues.push({source:directory?.filename||'供应商分工明细',reason:e.message});return finish('供应商分工待核对');}
 const identity=v=>catalog.identity(v)||supplierKey(v),sameSupplier=(a,b)=>identity(a)===identity(b);
 const collect=snapshot=>(snapshot?.rows||[]).map((row,i)=>{
  const source=snapshot.sources?.[i],order=Check.orders(row[22]?.v);
  return {labels:C.seriesLabels(row,byMaterial,source),sourceDivision:row[1]?.sourceDivision,sourceChannel:row[2]?.sourceChannel,code:norm(row[7]?.v),orders:kind==='notice'&&order.error?[]:order.ids,source};
 });
 const now=collect(current),before=collect(previous),all=[...now,...before];
 const currentNames=new Set(now.map(row=>norm(row.labels[3])).filter(Boolean)),reviewNames=new Set(currentNames);
 // Expand only names present in the current workbook; shared aliases do not merge company identities.
 for(const [full,entry]of catalog.full)if(currentNames.has(full)||[...entry.shorts.keys()].some(name=>currentNames.has(name))){reviewNames.add(full);for(const name of entry.shorts.keys())reviewNames.add(name);}
 includeReview=issue=>!norm(issue.supplier)||reviewNames.has(supplierKey(issue.supplier))||currentLinkedIssues.has(issue);
 const matchesChannel=(value,{labels,sourceChannel})=>norm(value)===norm(labels[2])||sourceChannel&&norm(value)===norm(sourceChannel);
 const department=(value,entry)=>{
  const {labels,sourceDivision}=entry;
  const v=norm(value),division=norm(labels[1]),channel=norm(labels[2]);
  // Documents may use the original department or sales channel before reclassification.
  return v&&v!=='NA'&&(v===division||matchesChannel(v,entry)||v===norm(sourceDivision)||
   (division&&C.divisionName(value)===labels[1])||(channel===division&&v.startsWith(division+'*')));
 };
 for(const record of purchase.records){
  if(record.date!==null&&(record.date<range.startSerial||record.date>range.endSerial))continue;
  stats.periodRows++;
  const supplierOwners=owners.get(key([identity(record.supplier),norm(record.code)]));
  const series=seriesByCode?.get(text(record.code))??record.series;
  const consistent=e=>sameSupplier(record.supplier,e.labels[3])&&(!record.buyer||norm(record.buyer)===norm(e.labels[0]))&&(!supplierOwners||supplierOwners.has(e.labels[0]))&&(!series||norm(series)===norm(e.labels[4]))&&(!record.channel||matchesChannel(record.channel,e));
  const {ids,error}=Check.orders(record.order),code=norm(record.code);
  const canMatch=ids.length===1&&(kind!=='notice'||(code&&!error));
  const exact=scope=>canMatch?scope.filter(e=>e.code===code&&e.orders.includes(ids[0])):[];
  const currentMatches=exact(now);let matches=currentMatches.length?currentMatches:exact(before);
  let reason='';
  if(matches.length){
   if(matches.some(e=>!consistent(e)||record.department&&norm(record.department)!=='NA'&&!department(record.department,e))){reason='同单号和物料的供应商、采购下单人、事业部／渠道或系列信息冲突或对应关系未确认，请核实分工明细';}
  }else if(kind==='notice'){
   const problem=error||(ids.length!==1?'收料单对应多个订单号':'人员明细未找到相同采购订单号和物料编码');
   reason=problem+'，未计入收料数量';
  }else{
   const complete=record.buyer&&record.channel&&record.series;
   matches=all.filter(e=>(!byMaterial&&!linkedDocument&&complete||e.code===norm(record.code))&&consistent(e)&&(linkedDocument&&!record.department||department(record.department,e)));
   if(supplierOwners?.size>1)reason='供应商分工明细对应多个采购下单人，归属待核对';
  }
  const candidates=[...new Set(matches.map(e=>key(e.labels)))];
  if(candidates.length!==1||record.issues.length||reason){
   if(candidates.length)stats.uncertainRows++;else stats.unmatchedRows++;
   if(!reason&&!candidates.length)reason='未找到供应商、物料和事业部／渠道一致的系列分组';
   if(!reason&&candidates.length>1)reason='对应多个系列分组，未分配数量';
   recordIssue({source:record.source,order:record.order,...(linkedDocument?{document:record.document}:{}),code:record.code,supplier:C.supplierName(record.supplier),qty:record.qty,reason:[...record.issues,reason].filter(Boolean).join('；')},candidates,currentMatches.length>0);continue;
  }
  const k=candidates[0],beforeTotal=totals.get(k);
  try{add(totals,k,record.qty);numeric(totals.get(k));stats.matchedRows++;}catch(e){if(beforeTotal)totals.set(k,beforeTotal);else totals.delete(k);stats.uncertainRows++;recordIssue({source:record.source,...(linkedDocument?{document:record.document,order:record.order,supplier:C.supplierName(record.supplier),qty:record.qty}:{}),code:record.code,reason:e.message},[k],currentMatches.length>0);}
 }
 return finish();
}
function decimal(value){
 const text=typeof value==='number'?value.toLocaleString('en-US',{useGrouping:false,maximumSignificantDigits:21}):value,parts=text.split('.');
 return {scale:(parts[1]||'').length,units:BigInt(parts.join(''))};
}
function add(totals,key,value){
 const {scale,units}=decimal(value);
 const old=totals.get(key)||{units:0n,scale:0},next=Math.max(scale,old.scale);
 totals.set(key,{units:old.units*10n**BigInt(next-old.scale)+units*10n**BigInt(next-scale),scale:next});
}
function numeric(value){
 let {units=0n,scale=0}=value||{};while(scale&&units%10n===0n){units/=10n;scale--;}
 if(units>BigInt(Number.MAX_SAFE_INTEGER)||units< -BigInt(Number.MAX_SAFE_INTEGER))throw Error('数量合计超出精确计算范围');
 return {t:'n',v:Number(units.toString()+'e-'+scale),z:'0'};
}
function documentDifference(purchase,receipt,notice){
 const cells=[purchase,receipt,notice];
 const missing=cells.filter(c=>c.t!=='n');
 if(missing.length){
  if(missing.every(c=>c.v.startsWith('未上传')))return cell([...new Set(missing.map(c=>c.v))].join('、'));
  return cell('待核对');
 }
 const totals=new Map();
 try{
  add(totals,'difference',purchase.v);
  add(totals,'difference',-receipt.v);
  add(totals,'difference',-notice.v);
  return numeric(totals.get('difference'));
 }catch(e){return cell(e.message);}
}
function explainedDifference(difference,purchase,receipt,notice){
 const numeric=cell=>cell?.t==='n'&&typeof cell.v==='number'&&Number.isFinite(cell.v);
 if(!numeric(difference)||difference.v===0)return false;
 if(difference.v>0)return numeric(purchase)&&purchase.v===difference.v;
 const decrease=-difference.v;
 if([receipt,notice].some(q=>numeric(q)&&q.v===decrease))return true;
 return numeric(receipt)&&receipt.v>0&&numeric(notice)&&notice.v>0&&
  documentDifference({t:'n',v:decrease},receipt,notice).v===0;
}
return {dateRange,parse,enrich,documentDifference,explainedDifference};
});
