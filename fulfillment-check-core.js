(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/xlsx.full.min.js'),require('./fulfillment-validation.js'),require('./fulfillment-dimensions.js'));else root.FulfillmentCheckCore=factory(root.XLSX,root.FulfillmentValidation,root.FulfillmentDimensions);})(typeof globalThis!=='undefined'?globalThis:this,function(X,V,D){
'use strict';
const PEOPLE=['徐英','操思敏','邢芳芳','李奇'];
const SUMMARY=['核对结果','事业部','销售分渠道','供应商','销售产品线','销售系列','物料编码','SKU','物料名称','金蝶采购数量','金蝶累计入库数量','金蝶剩余入库数量','履约未交付数量','差额','金蝶四态分布','采购单据编号','履约采购订单号','建议金蝶更新动作'];
const DETAIL=['核对结果','事业部','销售分渠道','供应商','履约供应商','销售产品线','销售系列','物料编码','SKU','物料名称','采购单据编号','履约采购订单号','金蝶采购订单组成','金蝶剩余入库数量','履约未交付数量','差额','金蝶四态分布','采购来源','履约来源','匹配及维度依据','需要处理'];
const ORDER_DETAIL=['维度核对结果','单据编号','关闭状态','业务关闭','金蝶四态','事业部','销售分渠道','运营','供应商','销售产品线','销售系列','物料编码','SKU','物料名称','采购数量','累计入库数量','剩余入库数量','有效未交付数量','所属维度履约未交付','所属维度差额','四态口径与更新建议','采购来源'];
const STATUS_ORDER={'待核对':0,'已关闭异常':1,'数量差异':2,'仅采购':3,'仅履约':4,'一致':5};
const STATE_RULES={
 '未关闭+正常':'采购数量=订单数量，累计入库数量=交付数量，剩余入库数量=未交付数量',
 '未关闭+业务关闭':'采购数量=订单数量，累计入库数量=交付数量，剩余入库数量=未交付数量',
 '已关闭+正常':'采购数量≠订单数量，累计入库数量=订单数量=交付数量，未交付数量=0',
 '已关闭+业务关闭':'采购数量=订单数量，累计入库数量=交付数量，未交付数量=0'
};
const norm=value=>String(value??'').normalize('NFKC').replace(/\s/g,'').trim();
const cleanCode=value=>{const s=norm(value);return ['/','-','无'].includes(s)?'':s;};
const key=(...parts)=>JSON.stringify(parts);
const unique=values=>[...new Set(values.filter(v=>v!==''&&v!=null))];
function sum(values){let n=0,c=0;for(const v of values){const y=v-c,t=n+y;c=(t-n)-y;n=t;}return Number(n.toPrecision(15));}
function orders(value){
 const s=norm(value).toUpperCase();if(!s||['/','无','未下单','未提交','-'].includes(s))return {ids:[],error:'采购订单号为空或未填写有效编号'};
 const ids=s.match(/CGDD\d+/g);
 if(ids){const rest=s.replace(/CGDD\d+/g,'').replace(/[+、,;；/|&\-()]/g,'');return {ids:unique(ids).sort(),error:rest?'订单号中含无法识别的内容：'+rest:''};}
 const parts=s.split(/[+、,;；/|&]/);if(parts.every(p=>/^[A-Z0-9][A-Z0-9_-]*$/.test(p)))return {ids:unique(parts).sort(),error:''};
 return {ids:[],error:'采购订单号无法识别：'+value};
}
function number(value){
 if(value==null||String(value).trim()==='')throw Error('数量为空，未按零处理');
 if(typeof value==='number'){if(Number.isFinite(value)&&Math.abs(value)<=Number.MAX_SAFE_INTEGER)return value;throw Error('数量超出有效范围');}
 const s=String(value).normalize('NFKC').trim().replace(/(?<=\d),(?=\d{3}(?:\D|$))/g,'');
 if(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(s))return number(Number(s));
 throw Error('数量不是明确数值：'+value);
}
function optionalNumber(value){
 if(value==null||String(value).trim()==='')return null;
 try{return number(value);}catch(_){return null;}
}
function poStateInfo(closed,bizClosed){
 if(closed==='未关闭'&&bizClosed==='正常')return {label:'未关闭+正常',isClosed:false,rule:STATE_RULES['未关闭+正常']};
 if(closed==='未关闭'&&bizClosed==='业务关闭')return {label:'未关闭+业务关闭',isClosed:false,rule:STATE_RULES['未关闭+业务关闭']};
 if(closed==='已关闭'&&bizClosed==='正常')return {label:'已关闭+正常',isClosed:true,rule:STATE_RULES['已关闭+正常']};
 if(closed==='已关闭'&&bizClosed==='业务关闭')return {label:'已关闭+业务关闭',isClosed:true,rule:STATE_RULES['已关闭+业务关闭']};
 if(closed==='未关闭')return {label:'未关闭',isClosed:false,rule:STATE_RULES['未关闭+正常']};
 if(closed==='已关闭')return {label:'已关闭',isClosed:true,rule:STATE_RULES['已关闭+业务关闭']};
 return {label:closed||bizClosed||'未知状态',isClosed:false,rule:''};
}
const aliases={
 supplier:['供应商','供应商名称','供应商简称'],
 code:['物料编码'],
 order:['采购订单号','单据编号'],
 qty:['剩余入库数量','未交付数量'],
 closed:['关闭状态'],
 bizClosed:['业务关闭'],
 orderQty:['采购数量'],
 receivedQty:['累计入库数量'],
 shippedQty:['已发货数量'],
 division:['事业部'],
 channel:['销售分渠道'],
 owner:['运营'],
 productLine:['销售产品线','产品线'],
 series:['销售系列','系列'],
 sku:['SKU'],
 name:['物料名称']
};
function parse(input,kind){
 if(!input?.book)throw Error('请上传'+(kind==='po'?'采购订单':'订单履约表'));
 const book=input.book,read=V.createReader(book),rows=[],problems=[];
 let selected=book.SheetNames;
 if(kind==='fulfillment')selected=PEOPLE.map(person=>{
  const matches=book.SheetNames.filter(n=>new RegExp('^'+person+'(?:[0-9]{4}|[0-9]{8})?$').test(norm(n)));
  if(matches.length!==1)throw Error(input.filename+'：'+person+(matches.length?'匹配到多张人员表，请保留唯一来源':'工作表缺失'));
  return matches[0];
 });
 let found=0;
 for(const name of selected){
  const sheet=book.Sheets[name],cells=Object.entries(sheet).filter(([a])=>/^[A-Z]+[1-9]\d*$/.test(a));
  const contents=new Map();for(const [a,c] of cells){const r=X.utils.decode_cell(a).r;if(!contents.has(r))contents.set(r,[]);contents.get(r).push(norm(c.v));}
  const headerRows=new Map();for(const [a,c] of cells){const p=X.utils.decode_cell(a);if(p.r>29||c.v==null)continue;if(!headerRows.has(p.r))headerRows.set(p.r,new Map());headerRows.get(p.r).set(p.c,norm(c.v));}
  let header,fields;
  for(const [r,columns] of [...headerRows].sort((a,b)=>a[0]-b[0])){
   const f={};for(const [field,names] of Object.entries(aliases)){
    const allowed=field==='qty'?[kind==='po'?'剩余入库数量':'未交付数量']:names;
    let matches=[...columns].filter(([,v])=>allowed.includes(v));
    if(matches.length>1&&['productLine','series'].includes(field)){
     const exact=matches.filter(([,v])=>v===names[0]);
     if(exact.length===1)matches=exact;
    }
    if(matches.length===1)f[field]=matches[0][0];else if(matches.length>1)f[field]=-1;
   }
   if(f.code!==undefined&&f.qty!==undefined){header=r;fields=f;break;}
  }
  if(header===undefined){if(kind==='fulfillment')throw Error(input.filename+' / '+name+'：找不到物料编码、未交付数量表头');continue;}
  found++;
  for(const field of ['supplier','code','qty',...(kind==='po'?['order','closed']:[])])if(fields[field]==null||fields[field]<0)throw Error(input.filename+' / '+name+'：'+aliases[field].join('／')+'表头缺失或重复');
  const hasBizClosed=kind==='po'&&fields.bizClosed>=0;
  const rowNumbers=unique(cells.filter(([,c])=>c.v!=null&&c.v!==''||c.f).map(([a])=>X.utils.decode_cell(a).r)).filter(r=>r>header).sort((a,b)=>a-b);
  for(const r of rowNumbers){
   const issues=[],address=f=>fields[f]>=0?X.utils.encode_cell({r,c:fields[f]}):'',get=(f,strict=true)=>{
    const a=address(f);if(!a)return '';
    let cell=sheet[a];const merge=(sheet['!merges']||[]).find(m=>m.s.c<=fields[f]&&fields[f]<=m.e.c&&m.s.r<=r&&r<=m.e.r);
    if(merge){if(['qty','orderQty','receivedQty','shippedQty'].includes(f)&&r>merge.s.r)return 0;cell=sheet[X.utils.encode_cell(merge.s)];}
    if(!cell)return '';
    try{if(cell.f||cell.F||cell.D)return read(name,merge?X.utils.encode_cell(merge.s):a);if(cell.t==='e')throw Error('错误值 '+(cell.w||cell.v));return ['code','order','sku'].includes(f)&&typeof cell.v==='number'&&cell.z&&cell.z!=='General'?X.utils.format_cell(cell):cell.v??'';}
    catch(e){if(strict)issues.push(a+'：'+e.message);return '';}
   };
   const rawSupplier=String(get('supplier')).trim(),rawCode=String(get('code')).trim(),code=cleanCode(rawCode),rawOrder=String(get('order',kind==='po')).trim(),rawQty=get('qty');
   const line=contents.get(r)||[];
   if(!code&&!rawOrder&&(!rawSupplier||/^(合计|总计|小计)$/.test(rawSupplier))&&line.some(s=>/^(合计|总计|小计)$/.test(s)))continue;
   if(!rawSupplier&&!code&&!rawOrder&&(rawQty===''||rawQty==null))continue;
   if(!rawSupplier)issues.push('供应商为空');if(!code)issues.push('物料编码为空');
   const parsed=orders(rawOrder);
   if(kind==='po'){
    if(parsed.error)issues.push(parsed.error);
    if(parsed.ids.length!==1)issues.push('采购来源单据编号不是一个明确编号');
   }
   const closed=kind==='po'?norm(get('closed')):'';
   const bizClosed=hasBizClosed?norm(get('bizClosed')):'';
   if(kind==='po'&&!['未关闭','已关闭'].includes(closed))issues.push('关闭状态为空或不是未关闭／已关闭');
   if(hasBizClosed&&!['正常','业务关闭'].includes(bizClosed))issues.push('业务关闭为空或不是正常／业务关闭');
   let qty=null;
   if(kind==='po'&&closed==='已关闭'){
    qty=optionalNumber(rawQty);
   }else{
    try{qty=number(rawQty);if(qty<0)issues.push('数量为负数，请核实源记录');}catch(e){issues.push((address('qty')||'数量列')+'：'+e.message);}
   }
   const orderQty=kind==='po'?optionalNumber(get('orderQty',false)):null;
   const receivedQty=kind==='po'?optionalNumber(get('receivedQty',false)):null;
   const shippedQty=kind==='fulfillment'?optionalNumber(get('shippedQty',false)):null;
   const state=kind==='po'?poStateInfo(closed,bizClosed):null;
   const effectiveQty=kind==='po'?(closed==='已关闭'?0:qty):qty;
   rows.push({
    id:kind+':'+name+':'+(r+1),kind,sheet:name,row:r+1,
    rawSupplier,supplier:norm(rawSupplier),code,rawCode,rawOrder,ids:parsed.ids,
    qty,effectiveQty,orderQty,receivedQty,shippedQty,
    closed,bizClosed,stateLabel:state?.label||'',stateRule:state?.rule||'',
    rawDivision:String(get('division',false)).trim(),rawChannel:String(get('channel',false)).trim(),owner:String(get('owner',false)).trim(),
    division:'',channel:'',
    rawProductLine:String(get('productLine',false)).trim(),rawSeries:String(get('series',false)).trim(),
    productLine:'',series:'',
    sku:String(get('sku',false)).trim(),name:String(get('name',false)).trim(),
    dimBasis:[],dimNotes:[],issues,
    source:input.filename+' / '+name+' 第 '+(r+1)+' 行（'+address('qty')+'）'
   });
  }
 }
 if(!found)throw Error(input.filename+'：未找到含物料编码、剩余入库数量的采购明细表');
 return {rows,problems};
}
function supplierDirectory(input){
 const full=new Map(),short=new Map(),warnings=[];let found=false;
 if(input){
  const read=V.createReader(input.book);
  for(const name of input.book.SheetNames){
   const sheet=input.book.Sheets[name],cells=Object.entries(sheet).filter(([a])=>/^[A-Z]+[1-9]\d*$/.test(a)),headerRows=new Map();
   for(const [a,cell] of cells){const {r,c}=X.utils.decode_cell(a);if(r>29)continue;if(!headerRows.has(r))headerRows.set(r,[]);headerRows.get(r).push([c,norm(cell.v)]);}
   let header,fc,sc;
   for(const [r,columns] of [...headerRows].sort((a,b)=>a[0]-b[0])){
    const names=columns.filter(([,v])=>['供应商名称','供应商全称','供应商'].includes(v)),shorts=columns.filter(([,v])=>v==='供应商简称');
    if(!names.length||!shorts.length)continue;
    if(names.length!==1||shorts.length!==1)throw Error(input.filename+' / '+name+'：供应商名称或供应商简称表头重复，请保留唯一列');
    header=r;fc=names[0][0];sc=shorts[0][0];break;
   }
   if(header===undefined)continue;found=true;
   const rows=unique(cells.map(([a])=>X.utils.decode_cell(a).r)).filter(r=>r>header).sort((a,b)=>a-b);
   for(const r of rows){
    const at=c=>X.utils.encode_cell({r,c}),source=input.filename+' / '+name+' 第 '+(r+1)+' 行';
    const value=c=>{const cell=sheet[at(c)];if(!cell)return '';if(cell.t==='e')throw Error(source+'（'+at(c)+'）：名称为错误值');try{return String(cell.f||cell.F||cell.D?read(name,at(c)):cell.v??'').trim();}catch(e){throw Error(source+'（'+at(c)+'）：'+e.message);}};
    const nameValue=value(fc),shortValue=value(sc),n=norm(nameValue),s=norm(shortValue);
    if(!n&&!s)continue;
    if(!n){warnings.push(source+'：供应商名称为空，未使用此简称');continue;}
    if(!full.has(n))full.set(n,{name:nameValue,shorts:new Map(),sources:[]});
    const entry=full.get(n);entry.sources.push(source);if(s&&s!=='/')entry.shorts.set(s,shortValue);
   }
  }
  if(!found)throw Error(input.filename+'：找不到“供应商名称／供应商全称／供应商”和“供应商简称”两列表头');
 }
 for(const [n,entry] of full){
  if(entry.shorts.size>1)warnings.push(entry.name+'：名录有多个简称，保留全称。'+entry.sources.join('；'));
  for(const s of entry.shorts.keys()){if(!short.has(s))short.set(s,new Set());short.get(s).add(n);}
 }
 for(const [s,names] of short)if(names.size>1)warnings.push('简称“'+s+'”对应多家供应商，按全称分别核对，不按简称合并。'+[...names].map(n=>full.get(n).name+'（'+full.get(n).sources.join('；')+'）').join('；'));
 const identity=value=>{const n=norm(value);if(full.has(n))return n;const candidates=short.get(n);return candidates?.size===1?[...candidates][0]:'';};
 const display=(value,fallback)=>{const n=identity(value),entry=full.get(n);return entry?(entry.shorts.size===1?[...entry.shorts.values()][0]:entry.name):fallback;};
 return {identity,display,full,warnings};
}
function ensureDimension(input,kind){
 if(!input)return null;
 if(input.byName&&input.kind===kind)return input;
 if(input.book)return D.parse(input.book,kind,input.filename||'');
 throw Error('维度表格式无效：'+kind);
}
function stateDistribution(rows){
 if(!rows.length)return '';
 const counts=new Map();
 for(const r of rows){const label=r.stateLabel||'未知';counts.set(label,(counts.get(label)||0)+1);}
 return [...counts.entries()].map(([label,count])=>`${label}(${count})`).join('；');
}
function sumOptional(rows,field){
 const values=rows.map(r=>r[field]).filter(v=>v!==null&&v!==undefined);
 return values.length?sum(values):null;
}
function buildAction({status,fqty,pqty,diff,purchase,issues}){
 if(status==='待核对')return unique(issues).join('；');
 if(status==='一致')return '';
 const hasOpenBizClosed=purchase.some(r=>r.closed==='未关闭'&&r.bizClosed==='业务关闭');
 const openBizNote=hasOpenBizClosed?'（含“未关闭+业务关闭”行，需一并核对整单关闭状态）':'';
 if(status==='已关闭异常'){
  const states=stateDistribution(purchase);
  return `金蝶订单已关闭（${states}，有效未交付=0），但履约仍有未交付 ${fqty}；请核实金蝶是否需反关闭／补下订单，或核销履约未交付`;
 }
 if(status==='数量差异'){
  if(fqty===0&&pqty>0)return `履约未交付为 0，金蝶未关闭剩余入库 ${pqty}；建议核实入库后在金蝶执行关闭／业务关闭或核减采购数量${openBizNote}`;
  if(diff>0)return `履约未交付比金蝶多 ${diff}；建议核查金蝶是否漏下采购单、多计入库或需调增采购数量${openBizNote}`;
  return `金蝶剩余入库比履约多 ${Math.abs(diff)}；建议核查金蝶是否漏做入库、需调减采购数量或执行关闭${openBizNote}`;
 }
 if(status==='仅采购'){
  if(pqty===0)return `金蝶存在未关闭订单但剩余入库为 0，履约未匹配到该事业部／渠道记录；建议确认后在金蝶执行关闭${openBizNote}`;
  return `金蝶存在未关闭订单（剩余入库 ${pqty}），履约对应事业部／渠道下未找到记录；请核实履约是否遗漏、渠道归属是否一致，或金蝶订单应关闭${openBizNote}`;
 }
 if(status==='仅履约'){
  if(fqty===0)return '履约未交付为 0，金蝶未找到对应事业部／渠道／供应商／物料订单；可核实是否历史已结案或归属差异';
  return `履约未交付 ${fqty}，金蝶未找到对应事业部／渠道／供应商／物料订单；请核实是否漏下金蝶单、供应商对应或事业部／渠道归属差异`;
 }
 return '';
}
function build({purchase,fulfillment,directory=null,product=null,roster=null,channels=null,decisions={}}){
 const p=parse(purchase,'po').rows,f=parse(fulfillment,'fulfillment').rows;
 const catalog=supplierDirectory(directory);
 const productDim=ensureDimension(product,'product');
 const rosterDim=ensureDimension(roster,'roster');
 const channelsDim=ensureDimension(channels,'channels');
 // Keep the full company identity as the key: shared short names must not merge companies.
 for(const row of [...p,...f]){const name=catalog.identity(row.supplier);if(name){row.supplier=name;row.directoryMatched=true;}}
 const suppliers=new Map();for(const row of p)if(row.supplier&&!suppliers.has(row.supplier))suppliers.set(row.supplier,row.rawSupplier);
 const display=(supplier,fallback)=>catalog.display(supplier,fallback||'（供应商为空）');
 const byOrderCode=new Map();for(const row of p)for(const id of row.ids){const k=key(id,row.code);if(!byOrderCode.has(k))byOrderCode.set(k,[]);byOrderCode.get(k).push(row);}
 const aliasesMap=new Map(),choices=[];
 for(const supplier of unique(f.map(r=>r.supplier))){
  if(!supplier)continue;
  const source=f.filter(r=>r.supplier===supplier),evidence=unique(source.flatMap(r=>r.ids.flatMap(id=>(byOrderCode.get(key(id,r.code))||[]).map(p=>p.supplier))));
  const contains=[...suppliers.keys()].filter(n=>n.includes(supplier));
  const candidates=unique([...evidence,...contains]);let canonical='',basis='';
  if(decisions[supplier]&&suppliers.has(decisions[supplier])){canonical=decisions[supplier];basis='人工确认供应商';}
  else if(source.some(r=>r.directoryMatched)){canonical=supplier;basis='供应商名录：全称与简称对应';}
  else if(suppliers.has(supplier)){canonical=supplier;basis='供应商名称一致';}
  else if(evidence.length===1){canonical=evidence[0];basis='单据编号＋物料编码唯一对应供应商';}
  else if(!evidence.length&&contains.length===1){canonical=contains[0];basis='简称唯一包含于采购供应商全称';}
  if(!canonical)choices.push({supplier,label:source[0].rawSupplier,candidates:candidates.map(n=>({value:n,label:suppliers.get(n),sources:unique(p.filter(r=>r.supplier===n&&source.some(s=>s.code===r.code&&s.ids.some(id=>r.ids.includes(id)))).map(r=>r.source))})),sources:source.map(r=>r.source),reason:evidence.length>1?'同编号与物料对应多个供应商':'没有唯一供应商对应关系'});
  aliasesMap.set(supplier,{canonical,basis});
 }
 for(const r of f){const a=aliasesMap.get(r.supplier);r.canonical=a?.canonical||r.supplier;r.basis=a?.basis||'';if(!a?.canonical&&r.supplier)r.issues.push('供应商对应关系待确认');}
 for(const r of p){r.canonical=r.supplier;r.basis=r.directoryMatched?'供应商名录：全称与简称对应':'';}

 const dimNoteCounts=new Map();
 const noteDim=(category,text)=>{if(!text)return;const k=category+'：'+text;dimNoteCounts.set(k,(dimNoteCounts.get(k)||0)+1);};
 for(const row of [...p,...f]){
  const ownerRes=D.resolveOwner({
   owner:row.owner,division:row.rawDivision,channel:row.rawChannel,
   roster:rosterDim,channels:channelsDim,fallbackChannelToDivision:row.kind==='po'
  });
  row.division=ownerRes.division;row.channel=ownerRes.channel;
  if(ownerRes.basis)row.dimBasis.push(ownerRes.basis);
  if(ownerRes.note){row.dimNotes.push(ownerRes.note);noteDim(row.kind==='po'?'采购归属':'履约归属',ownerRes.note);}
  const prodRes=D.resolveProduct(row.code,{productLine:row.rawProductLine,series:row.rawSeries,product:productDim});
  row.productLine=prodRes.productLine;row.series=prodRes.series;
  if(!row.sku&&prodRes.sku)row.sku=prodRes.sku;
  if(!row.name&&prodRes.itemName)row.name=prodRes.itemName;
  if(prodRes.basis)row.dimBasis.push(prodRes.basis);
  if(prodRes.note){row.dimNotes.push(prodRes.note);noteDim('商品维度',prodRes.note);}
 }

 const groups=new Map();
 const addToGroup=(k,bucket,row)=>{if(!groups.has(k))groups.set(k,{purchase:[],fulfillment:[]});groups.get(k)[bucket].push(row);};
 for(const r of f){
  const validKey=r.canonical&&r.code&&!r.issues.length;
  addToGroup(validKey?key(r.division,r.channel,r.canonical,r.code):r.id,'fulfillment',r);
 }
 for(const r of p){
  const validKey=r.canonical&&r.code&&!r.issues.length;
  addToGroup(validKey?key(r.division,r.channel,r.canonical,r.code):r.id,'purchase',r);
 }

 const records=[];
 const aggregate=(rows,field='effectiveQty')=>rows.length&&rows.every(r=>r[field]!==null)?sum(rows.map(r=>r[field])):null;
 for(const g of groups.values()){
  const prs=g.purchase,frs=g.fulfillment;
  const openPrs=prs.filter(r=>r.closed==='未关闭'),closedPrs=prs.filter(r=>r.closed==='已关闭');
  // Pure historical closed PO lines with no corresponding fulfillment rows are skipped.
  if(!frs.length&&!openPrs.length&&prs.every(r=>r.closed==='已关闭'&&!r.issues.length))continue;
  const first=frs[0]||prs[0];
  const supplier=first.canonical||first.supplier||'';
  const supplierName=display(supplier,suppliers.get(supplier)||first.rawSupplier);
  const issues=unique([...frs.flatMap(r=>r.issues),...prs.filter(r=>r.closed!=='已关闭'||r.issues.some(m=>/关闭状态|业务关闭|单据编号|供应商|物料编码/.test(m))).flatMap(r=>r.issues)]);
  const fq=frs.length?aggregate(frs,'qty'):null;
  const pq=!prs.length?null:openPrs.length?aggregate(openPrs,'effectiveQty'):(closedPrs.length?0:null);
  const qtySourceRows=openPrs.length?openPrs:prs;
  const orderQtySum=sumOptional(qtySourceRows,'orderQty');
  const receivedQtySum=sumOptional(qtySourceRows,'receivedQty');
  let status,difference=null;
  if(issues.length){status='待核对';}
  else if(!prs.length){status='仅履约';}
  else if(!frs.length){status='仅采购';}
  else if(!openPrs.length&&closedPrs.length){
   difference=fq===0?0:fq;
   status=fq===0?'一致':'已关闭异常';
  }else{
   difference=sum([fq,-pq]);
   status=difference===0?'一致':'数量差异';
  }
  const action=buildAction({status,fqty:fq,pqty:pq,diff:difference,purchase:prs,issues});
  const all=[...frs,...prs];
  const division=unique(all.map(x=>x.division)).join('、');
  const channel=unique(all.map(x=>x.channel)).join('、');
  const productLine=unique(all.map(x=>x.productLine)).join('、');
  const series=unique(all.map(x=>x.series)).join('、');
  const code=unique(all.map(x=>x.code)).join('、');
  const sku=unique(all.map(x=>x.sku)).join('、');
  const name=unique(all.map(x=>x.name)).join('、');
  const basis=unique([...all.map(x=>x.basis),...all.flatMap(x=>x.dimBasis),...all.flatMap(x=>x.dimNotes)]).join('；');
  records.push({
   status,division,channel,supplier,supplierName,productLine,series,code,sku,name,
   purchase:prs,fulfillment:frs,
   orderQtySum,receivedQtySum,pqty:pq,fqty:fq,difference,
   stateDist:stateDistribution(prs),
   basis,action
  });
 }

 records.sort((a,b)=>{
  const s=(STATUS_ORDER[a.status]??9)-(STATUS_ORDER[b.status]??9);
  if(s!==0)return s;
  return (a.division.localeCompare(b.division,'zh-CN')||a.channel.localeCompare(b.channel,'zh-CN')||a.supplierName.localeCompare(b.supplierName,'zh-CN')||a.code.localeCompare(b.code));
 });

 const summary=records.map(r=>[
  r.status,r.division,r.channel,r.supplierName,r.productLine,r.series,r.code,r.sku,r.name,
  r.orderQtySum,r.receivedQtySum,r.pqty,r.fqty,r.difference,
  r.stateDist,unique(r.purchase.flatMap(x=>x.ids)).join('＋'),unique(r.fulfillment.map(x=>x.rawOrder)).join('；'),r.action
 ]);
 const detail=records.filter(r=>r.status!=='一致').map(r=>[
  r.status,r.division,r.channel,r.supplierName,
  unique(r.fulfillment.map(x=>directory?display(x.canonical,suppliers.get(x.canonical)||x.rawSupplier):x.rawSupplier)).join('、'),
  r.productLine,r.series,r.code,r.sku,r.name,
  unique(r.purchase.flatMap(x=>x.ids)).join('＋'),
  unique(r.fulfillment.map(x=>x.rawOrder)).join('；'),
  r.purchase.map(x=>`${x.rawOrder}（${x.stateLabel}｜采购:${x.orderQty??'-'}｜入库:${x.receivedQty??'-'}｜剩余:${x.qty??'空'}｜有效未交付:${x.effectiveQty??'空'}；${x.sheet}!${x.row}）`).join('\n'),
  r.pqty,r.fqty,r.difference,r.stateDist,
  r.purchase.map(x=>x.source).join('\n'),
  r.fulfillment.map(x=>x.source).join('\n'),
  r.basis,r.action
 ]);
 const orderDetail=[];
 for(const r of records){
  for(const x of r.purchase){
   const rowAction=x.stateRule+(r.action?'；'+r.action:'');
   orderDetail.push([
    r.status,x.rawOrder,x.closed,x.bizClosed,x.stateLabel,
    x.division,x.channel,x.owner,r.supplierName,
    x.productLine,x.series,x.code,x.sku,x.name,
    x.orderQty,x.receivedQty,x.qty,x.effectiveQty,
    r.fqty,r.difference,rowAction,x.source
   ]);
  }
 }

 const stateCounts={'未关闭+正常':0,'未关闭+业务关闭':0,'已关闭+正常':0,'已关闭+业务关闭':0};
 for(const x of p)if(x.stateLabel in stateCounts)stateCounts[x.stateLabel]++;
 const dimensionWarnings=[...dimNoteCounts.entries()].map(([msg,count])=>`${msg}（共 ${count} 行）`);
 const statusCounts=Object.fromEntries(Object.keys(STATUS_ORDER).map(s=>[s,0]));
 for(const r of records)statusCounts[r.status]=(statusCounts[r.status]||0)+1;
 return {
  summary,detail,orderDetail,records,choices,
  directoryWarnings:catalog.warnings,dimensionWarnings,
  purchaseRows:p,fulfillmentRows:f,
  stats:{
   purchase:p.length,
   open:p.filter(r=>r.closed==='未关闭').length,
   closed:p.filter(r=>r.closed==='已关闭').length,
   stateCounts,
   fulfillment:f.length,
   totalGroups:records.length,
   matched:statusCounts['一致'],
   diffCount:statusCounts['数量差异'],
   closedAnomalyCount:statusCounts['已关闭异常'],
   onlyPurchaseCount:statusCounts['仅采购'],
   onlyFulfillmentCount:statusCounts['仅履约'],
   pendingCount:statusCounts['待核对'],
   orderDetailCount:orderDetail.length
  },
  canExport:true
 };
}
return {build,parse,supplierDirectory,poStateInfo,orders,number,norm,SUMMARY,DETAIL,ORDER_DETAIL,STATE_RULES};
});
