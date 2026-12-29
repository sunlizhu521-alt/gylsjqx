(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/xlsx.full.min.js'),require('./fulfillment-validation.js'),require('./fulfillment-dimensions.js'),require('./fulfillment-core.js'),require('./fulfillment-check-routes.js'));else root.FulfillmentCheckCore=factory(root.XLSX,root.FulfillmentValidation,root.FulfillmentDimensions,root.FulfillmentCore,root.FulfillmentCheckRoutes);})(typeof globalThis!=='undefined'?globalThis:this,function(X,V,D,F,Routes){
'use strict';
const PEOPLE=['徐英','操思敏','邢芳芳','李奇'];
const SUMMARY=['核对结果','跟单员','金蝶创建人','采购日期','事业部','销售分渠道','运营','OA备货流程号','金蝶订单号','供应商','销售产品线','销售系列','物料编码','SKU','物料名称','金蝶剩余入库数量','履约未交付数量','差额','建议金蝶更新动作','建议履约表动作','来源位置'];
const DETAIL=['核对结果','匹配基准','跟单员','金蝶创建人','采购日期','事业部','销售分渠道','运营','金蝶OA备货号','履约OA备货号','金蝶订单号','供应商','履约供应商','销售产品线','销售系列','物料编码','SKU','物料名称','金蝶采购订单组成','金蝶剩余入库数量','履约未交付数量','差额','采购来源','履约来源','匹配及维度依据','调整金蝶建议','建议履约表动作','来源位置'];
const ORDER_DETAIL=['基准核对结果','匹配基准','跟单员','金蝶创建人','采购日期','单据编号','单据入库状态','金蝶OA备货号','履约OA备货号','关闭状态','业务关闭','业务终止','金蝶状态','事业部','销售分渠道','运营','供应商','销售产品线','销售系列','物料编码','SKU','物料名称','采购数量','累计入库数量','剩余入库数量','有效未交付数量','基准履约未交付','需调整差额','调整金蝶建议','建议履约表动作','来源位置'];
const STATUS_ORDER={'信息异常':0,'数量差异':1,'单号有误':2,'OA号不一致':3,'委外订单':4,'策备订单':5,'电控生产部配件':6,'一致':7};
const STATE_RULES={
 '未关闭+正常':'采购数量=订单数量，累计入库数量=交付数量，剩余入库数量=未交付数量（业务终止=正常）',
 '未关闭+业务关闭':'采购数量=订单数量，累计入库数量=交付数量，剩余入库数量=未交付数量（业务终止=正常）',
 '已关闭+正常':'采购数量≠订单数量，累计入库数量=订单数量=交付数量，未交付数量=0',
 '已关闭+业务关闭':'采购数量=订单数量，累计入库数量=交付数量，未交付数量=0',
 '业务终止':'业务终止=业务终止（无论关闭状态／业务关闭），未交付数量=0，视同已完结不参与在途调单'
};
const isTerminatedRow=r=>r?.bizTerminated==='业务终止';
const isClosedRow=r=>r?.closed==='已关闭'||isTerminatedRow(r);
const isOpenRow=r=>r?.closed==='未关闭'&&!isTerminatedRow(r);
const MISSING_ITEM_NOTE='无此物料，无需终止，未找到可反终止行，请核实原单';
const NEW_PO_HINT='请回填新建的采购订单号';
const KINGDEE_SUPPLEMENT='金蝶补充信息：';
const OVERLAP_NOTE='关联金蝶订单与其他履约记录重叠，请明确数量归属，未分摊采购数量';
const fullyReceived=r=>r.orderQty>0&&r.receivedQty>=r.orderQty&&(r.blankQty||r.qty===0);
const norm=value=>String(value??'').normalize('NFKC').replace(/\s/g,'').trim();
const cleanCode=value=>{const s=norm(value);return ['/','-','无'].includes(s)?'':s;};
const key=(...parts)=>JSON.stringify(parts);
const unique=values=>[...new Set(values.filter(v=>v!==''&&v!=null))];
const SUPPLIER_ALIAS_GROUPS=[['广州足步','足步'],['永康市冰岚科技有限公司','冰岚'],['耐心（千喜）','耐心','浙江耐心医疗器械有限公司']];
const supplierBaseName=v=>norm(String(v??'').replace(/[（(][^）)]*[）)]/g,''));
const supplierBracketTokens=v=>unique([...String(v??'').matchAll(/[（(]([^）)]+)[）)]/g)].map(m=>norm(m[1])).filter(Boolean));
const GLOBAL_INVEST_DIV='全球招商事业部';
const GLOBAL_INVEST_OWNERS=new Set(['陈晓霞','回晓玲','汪雨琪','王慕翔']);
const isDmeBu=v=>{const s=norm(v).toUpperCase();return s==='DMEBU'||s==='DMEBU事业部';};
// 另找订单时用原表归属，不能用运营现在所在的部门替代下单时的事业部。
function sourceDivision(row){
 const raw=norm(row.rawDivision);
 return F.divisionName(raw)||F.divisionName(raw.split('*')[0])||(isDmeBu(raw)?GLOBAL_INVEST_DIV:'');
}
function sharedDivision(rows){
 const departments=new Set(rows.map(sourceDivision));
 return departments.size===1?[...departments][0]:'';
}
function differentDivision(row,division){
 const department=sourceDivision(row);
 return Boolean(division&&department&&department!==division);
}
function useDemandDivision(r){
 const rows=r.fulfillment.filter(f=>f.qty>0);
 const division=sharedDivision(rows);
 if(division&&division!==r.division){
  r.division=division;
  r.channel=unique(rows.map(f=>sourceChannel(f,division))).join('、');
  r.basis+='；另找采购订单按履约原表事业部：'+division;
 }
 return division;
}
function sourceChannel(row,division){
 if(division===row.division&&row.channel)return row.channel;
 const raw=D.resolveOwner({division:row.rawDivision,channel:row.rawChannel,fallbackChannelToDivision:row.kind==='po'});
 return raw.channel===raw.division?division:raw.channel;
}
const isGlobalInvestOwner=owner=>{
 const names=String(owner??'').split(/[\s+＋、,，;；/\\\-—–\r\n]+/).map(s=>norm(s)).filter(Boolean);
 return names.length>0&&names.every(n=>GLOBAL_INVEST_OWNERS.has(n));
};
const isOutsourceSupplier=(...values)=>values.some(v=>norm(v).includes('康之源'));
const formatOwners=values=>unique(values.flatMap(v=>String(v??'').split(/[+＋、,，;；/\r\n]+/).map(s=>s.trim()).filter(Boolean))).join('\n');
const formatMerchandiser=(frs,fqty,pqty)=>{
 const hasKingdeeQty=typeof pqty==='number'&&Number.isFinite(pqty)&&pqty>0;
 const isFulfillmentEmptyOrZero=fqty===null||fqty===undefined||fqty===0;
 if(isFulfillmentEmptyOrZero&&hasKingdeeQty)return '仅金蝶有';
 return unique(frs.map(x=>x.sheet)).join('、');
};
// 履约未交付须明确为零。异常导致的空值仍需核对，原始记录继续参与匹配和整单计算。
const isSettledZero=(r,pqty=r.pqty)=>r.fqty===0&&(pqty===0||
 (pqty===null&&r.status!=='信息异常'&&r.status!=='策备订单'));
function stripActionNumbers(text){
 if(!text)return '';
 return String(text).split('\n').map(line=>line.replace(/^\d+\.\s+/,'')).join('\n');
}
function numberActionItems(text){
 if(!text)return '';
 let supplements=[];
 const actions=[];
 const isStop=line=>line.includes('行终止')||line.includes('】建议整单关闭');
 for(const line of stripActionNumbers(text).split('\n')){
  if(!line.trim())continue;
  if(line.startsWith(KINGDEE_SUPPLEMENT))supplements.push(line);
  else if(/^\s+·\s*/.test(line)&&actions.length){
   const group=actions[actions.length-1];
   (isStop(line)?group.stops:group.items).push(line);
  }else actions.push({title:line,stops:[],items:[]});
 }
 // 整单方案连同物料一起排序，避免行终止挂到另一张采购单下。
 const hasStop=group=>group.stops.length>0||isStop(group.title);
 actions.sort((a,b)=>Number(hasStop(b))-Number(hasStop(a)));
 if(supplements.length>1&&actions.some(hasStop)){
  const notes=unique(supplements.map(line=>line.slice(KINGDEE_SUPPLEMENT.length)));
  supplements=[KINGDEE_SUPPLEMENT+notes.join('；')];
 }
 let idx=0;
 // 每张单先终止再变更，两组分别按各自的行号排列。无变更行号的说明保留在后面。
 const stopLine=line=>Number(line.match(/采购订单内第(\d+)行/)?.[1]||0);
 const changeLine=line=>Number(line.match(/变更单第(\d+)行/)?.[1]??Number.MAX_SAFE_INTEGER);
 const lines=actions.flatMap(group=>[group.title,
  ...group.stops.sort((a,b)=>stopLine(a)-stopLine(b)),
  ...group.items.sort((a,b)=>changeLine(a)-changeLine(b))]);
 return [...supplements,...lines].map(line=>{
  if(/^\s+·\s*/.test(line))return '   · '+line.replace(/^\s+·\s*/,'');
  return `${++idx}. ${line}`;
 }).join('\n');
}
function formatLocations(fulfillmentRows=[],purchaseRows=[]){
 const lines=[];
 const emit=(tableLabel,rows)=>{
  const bySheet=new Map();
  for(const r of rows){
   if(!r||!r.sheet||!r.row)continue;
   if(!bySheet.has(r.sheet))bySheet.set(r.sheet,new Set());
   bySheet.get(r.sheet).add(r.row);
  }
  for(const [sheet,rowSet] of bySheet){
   const nums=[...rowSet].sort((a,b)=>a-b).join('、');
   lines.push(`${tableLabel}｜${sheet}｜第${nums}行`);
  }
 };
 emit('订单履约表',fulfillmentRows);
 emit('采购订单表',purchaseRows);
 return lines.join('\n');
}
function sum(values){let n=0,c=0;for(const v of values){const y=v-c,t=n+y;c=(t-n)-y;n=t;}const r=Number(n.toPrecision(15));return Math.abs(r)<1e-9?0:r;}
function orders(value){
 const raw=String(value??'').normalize('NFKC').trim().toUpperCase();
 const s=raw.replace(/\s+/g,'');if(!s||['/','无','未下单','未提交','-'].includes(s))return {ids:[],error:'采购订单号为空或未填写有效编号'};
 const ids=s.match(/CGDD\d+/g);
 if(ids){const rest=s.replace(/CGDD\d+/g,'').replace(/[+、,;；/|&\-()]/g,'');return {ids:unique(ids).sort(),error:rest?'订单号中含无法识别的内容：'+rest:''};}
 const parts=raw.split(/[\s+、,;；/|&]+/).filter(Boolean);if(parts.length&&parts.every(p=>/^[A-Z0-9][A-Z0-9_-]*$/.test(p)))return {ids:unique(parts).sort(),error:''};
 return {ids:[],error:'采购订单号无法识别：'+value};
}
function oaNumbers(value){
 const raw=String(value??'').normalize('NFKC').trim().toUpperCase();
 const compact=raw.replace(/\s+/g,'');
 if(!compact||['/','无','未下单','未提交','-'].includes(compact))return {ids:[],note:''};
 const mdst=raw.match(/MDST-(?:(?!MDST-)[A-Z0-9])+/g);
 if(mdst){
  const rest=raw.replace(/MDST-(?:(?!MDST-)[A-Z0-9])+/g,'').replace(/[\s+、,;；/|&\-()]/g,'');
  return {ids:unique(mdst).sort(),note:rest?'OA备货流程号含附加说明：'+rest:''};
 }
 const parts=raw.split(/[\s+、,;；/|&]+/).filter(Boolean);
 if(parts.length&&parts.every(p=>/^[A-Z0-9][A-Z0-9_-]{3,}$/.test(p)&&/\d/.test(p)))return {ids:unique(parts).sort(),note:''};
 return {ids:[],note:'OA备货流程号无标准编号：'+String(value).trim()};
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
function poStateInfo(closed,bizClosed='',bizTerminated=''){
 const terminated=bizTerminated==='业务终止';
 let baseLabel='',baseRule='',baseClosed=false;
 if(closed==='未关闭'&&bizClosed==='正常'){baseLabel='未关闭+正常';baseRule=STATE_RULES['未关闭+正常'];}
 else if(closed==='未关闭'&&bizClosed==='业务关闭'){baseLabel='未关闭+业务关闭';baseRule=STATE_RULES['未关闭+业务关闭'];}
 else if(closed==='已关闭'&&bizClosed==='正常'){baseLabel='已关闭+正常';baseClosed=true;baseRule=STATE_RULES['已关闭+正常'];}
 else if(closed==='已关闭'&&bizClosed==='业务关闭'){baseLabel='已关闭+业务关闭';baseClosed=true;baseRule=STATE_RULES['已关闭+业务关闭'];}
 else if(closed==='未关闭'){baseLabel='未关闭';baseRule=STATE_RULES['未关闭+正常'];}
 else if(closed==='已关闭'){baseLabel='已关闭';baseClosed=true;baseRule=STATE_RULES['已关闭+业务关闭'];}
 else{baseLabel=closed||bizClosed||'未知状态';}
 if(terminated){
  return {label:baseLabel&&baseLabel!=='未知状态'?`${baseLabel}+业务终止`:'业务终止',isClosed:true,isTerminated:true,rule:STATE_RULES['业务终止']};
 }
 return {label:baseLabel,isClosed:baseClosed,isTerminated:false,rule:baseRule};
}
// 按同一采购单、同一物料核实实际入库，不能用关闭后统一归零的 effectiveQty。
function closedReceiptState(rows){
 const remaining=[];
 for(const {orderQty,receivedQty,qty} of rows){
  if(orderQty<0||receivedQty<0)return '入库待核实';
  if(Number.isFinite(orderQty)&&Number.isFinite(receivedQty))remaining.push(orderQty-receivedQty);
  else if(Number.isFinite(qty)&&qty>=0)remaining.push(qty);
  else return '入库待核实';
 }
 return sum(remaining)>0?'未全部入库':'已全部入库';
}
function singleOrderReceiptStatus(row){
 if(isTerminatedRow(row))return '已终止（业务终止）';
 if(row.closed==='已关闭'){
  const receipt=closedReceiptState([row]);
  return (receipt==='已全部入库'?'已入库完毕':receipt)+'（已关闭）';
 }
 if(row.closed==='未关闭'){
  if(fullyReceived(row))return '已入库完毕（未关闭待关单）';
  if(row.blankQty)return '剩余入库空（不处理）';
  if(row.qty===null)return '信息异常（剩余入库异常）';
  if(row.qty===0)return '已入库完毕（未关闭待关单）';
  return '在途未完（剩'+row.qty+'）';
 }
 return '信息异常（状态异常）';
}
function calibratePoOrders(prs,frs){
 if(!prs.length)return {category:'无金蝶单据',text:'',needsCheck:false};
 // Group by distinct purchase order number so repeated rows of the same PO are evaluated together.
 const byPo=new Map();
 for(const r of prs){
  const id=r.ids[0]||r.rawOrder||'（无单号）';
  if(!byPo.has(id))byPo.set(id,[]);
  byPo.get(id).push(r);
 }
 const doneClosed=[],partialClosed=[],unknownClosed=[],doneTerminated=[],doneOpen=[],inTransit=[],blankOnly=[],uncertain=[];
 for(const [id,rows] of byPo){
  const openRows=rows.filter(isOpenRow);
  const numericOpen=openRows.filter(r=>!r.blankQty);
  if(rows.every(isClosedRow)){
   if(rows.every(isTerminatedRow))doneTerminated.push(id);
   else{
    const receipt=closedReceiptState(rows.filter(r=>!isTerminatedRow(r)));
    if(receipt==='未全部入库')partialClosed.push(id);
    else if(receipt==='入库待核实')unknownClosed.push(id);
    else doneClosed.push(id);
   }
  }
  else if(rows.some(r=>!isOpenRow(r)&&!isClosedRow(r))||numericOpen.some(r=>r.qty===null))uncertain.push(id);
  else if(openRows.length&&!numericOpen.length)blankOnly.push(id);
  else{
   const openQty=sum(numericOpen.map(r=>r.qty));
   if(openQty===0)doneOpen.push(id);
   else inTransit.push(`${id}(剩${openQty})`);
  }
 }
 const doneFinished=[...doneClosed,...doneTerminated];
 const isMulti=byPo.size>1||frs.some(r=>r.ids.length>1);
 const parts=[];
 if(doneClosed.length)parts.push(`已入库完毕(已关闭)${doneClosed.length}单[${doneClosed.join('、')}]`);
 if(partialClosed.length)parts.push(`未全部入库(已关闭)${partialClosed.length}单[${partialClosed.join('、')}]`);
 if(unknownClosed.length)parts.push(`入库待核实(已关闭)${unknownClosed.length}单[${unknownClosed.join('、')}]`);
 if(doneTerminated.length)parts.push(`已业务终止${doneTerminated.length}单[${doneTerminated.join('、')}]`);
 if(doneOpen.length)parts.push(`已入库完毕(未关闭待关单)${doneOpen.length}单[${doneOpen.join('、')}]`);
 if(inTransit.length)parts.push(`在途${inTransit.length}单[${inTransit.join('、')}]`);
 if(blankOnly.length)parts.push(`剩余入库空${blankOnly.length}单[${blankOnly.join('、')}]`);
 if(uncertain.length)parts.push(`异常${uncertain.length}单[${uncertain.join('、')}]`);
 const prefix=isMulti?`合并${byPo.size}单：`:'';
 let category='全部在途';
 let needsCheck=false;
 if(uncertain.length){category='单号状态异常';needsCheck=true;}
 else if(doneOpen.length){category='含未关闭待关单';needsCheck=true;}
 else if(unknownClosed.length||partialClosed.length){category=unknownClosed.length?'已关闭入库待核实':'已关闭未全部入库';needsCheck=isMulti;}
 else if(isMulti&&doneFinished.length&&inTransit.length){category='多单含已入库完毕';needsCheck=true;}
 else if(doneFinished.length&&!inTransit.length){category='已全部入库完毕';needsCheck=isMulti;}
 else if(blankOnly.length&&!inTransit.length&&!doneFinished.length&&!doneOpen.length){category='剩余入库空';needsCheck=false;}
 const hint=doneOpen.length?'；剩余为0的未关闭单建议金蝶关单':(isMulti&&doneClosed.length&&inTransit.length?'；已入库完毕单号建议从履约表核销移除':'');
 return {category,text:prefix+parts.join('；')+hint,needsCheck,doneClosed,partialClosed,unknownClosed,doneTerminated,doneOpen,inTransit,blankOnly};
}
function missingOaText(ids,oaIds,multiOrder=ids.length>1){
 if(!oaIds.length)return `金蝶缺OA号（采购订单号：${ids.join('、')||'待核实'}，请先核实履约表的备货OA号，再补填金蝶）`;
 const hint=oaIds.length>1?(multiOrder?'请逐单核实对应关系后补填':'请核实对应的备货OA号后补填'):'建议金蝶补填';
 return `金蝶缺OA号（采购订单号：${ids.join('、')||'待核实'}，履约运营OA：${oaIds.join('＋')}，${hint}）`;
}
function oaComparison(row,fOa){
 const order=row.ids.join('、')||row.rawOrder||'待核实';
 return `采购订单号：${order}，金蝶OA号：${row.oaIds.join('、')}，履约表OA号：${fOa.join('、')}，物料编码：${row.code}`;
}
const fulfillmentOaCorrection=(code,comparison)=>`${code||'无编码'}-校准OA号（${comparison}）`;
function calibrateOa(prs,frs,allowSharedOa=false,matchedOrderTotal=false){
 const pOa=unique(prs.flatMap(r=>r.oaIds)).sort();
 const fOa=unique(frs.flatMap(r=>r.oaIds)).sort();
 if(!prs.length||!frs.length){
  if(!pOa.length&&!fOa.length)return {category:'双方均无OA号',text:'双方均无OA号',needsCheck:false,pOa,fOa};
  if(!prs.length)return {category:'仅履约有OA号',text:'仅履约有OA号（金蝶未匹配）',needsCheck:false,pOa,fOa};
  return {category:'仅金蝶有OA号',text:'仅金蝶有OA号（履约未匹配）',needsCheck:false,pOa,fOa};
 }
 const missingOrders=unique(prs.filter(r=>!r.oaIds.length).flatMap(r=>r.ids)).sort();
 const missing=()=>({category:'金蝶缺OA号',text:missingOaText(missingOrders,fOa),needsCheck:true,pOa,fOa,missingOrders});
 if(!pOa.length&&fOa.length)return missing();
 if(!pOa.length)return {category:'双方均无OA号',text:'双方均无OA号',needsCheck:false,pOa,fOa};
 if(pOa.length&&!fOa.length)return {category:'履约缺OA号',text:`履约缺OA号（金蝶OA：${pOa.join('＋')}，请核对运营备货OA）`,needsCheck:true,pOa,fOa};
 // 同单合计已确认唯一归属，订单明细仍展示每条金蝶记录的原始 OA。
 if(matchedOrderTotal)return missingOrders.length?missing():{category:'OA号一致',text:'OA号一致',needsCheck:false,pOa,fOa};
 // 金蝶会把整张采购订单的多个 OA 写在每个物料上。只在每一行均包含该履约 OA 时按单号和物料归属。
 if(allowSharedOa&&fOa.length===1&&pOa.length>1&&prs.every(p=>p.oaIds.includes(fOa[0]))){
  return {category:'OA号一致',text:'OA号一致',needsCheck:false,pOa:fOa,fOa,sharedOa:true};
 }
 // 多个履约 OA 命中任一即可。保留每条采购明细的单号与 OA 对应关系，避免多单汇总后串号。
 const fSet=new Set(fOa);
 let mismatched=prs.filter(r=>r.oaIds.length&&!r.oaIds.some(id=>fSet.has(id)));
 // 单个履约 OA 与金蝶多号有交集，但不能按共享 OA 认定时，仍需核实多号行。
 if(!mismatched.length&&fOa.length===1&&pOa.length>1)mismatched=prs.filter(r=>r.oaIds.length>1);
 const conflicts=unique(mismatched.map(r=>oaComparison(r,fOa)));
 if(!conflicts.length)return missingOrders.length?missing():{category:'OA号一致',text:'OA号一致',needsCheck:false,pOa,fOa};
 return {category:'OA号不一致',text:conflicts.join('；'),needsCheck:true,pOa,fOa,conflicts};
}
const orderOas=(record,row)=>record.oaCal.sharedOa?record.poOaIds:row.oaIds;
const STAGE_FIELDS=['已下单未备料未生产','已备料未生产','生产中产品','完工未发产品'];
// 进度字段只检查数据能否读取。金蝶比对和调单均以履约表的未交付数量为准。
function stageReadWarning(sheet,name,r,fields,read){
 const invalid=[];
 for(const field of STAGE_FIELDS){
  const c=fields[field],a=X.utils.encode_cell({r,c}),source=sheet[a];
  const cell=F.quantityCell(sheet,r,c),formula=source?.f||source?.F||source?.D;
  if(cell.invalid||(!formula&&cell.t==='e')){invalid.push(a+'（'+field+'）');continue;}
  try{
   const value=formula?read(name,a):cell.v;
   if(norm(value)!=='')number(value);
  }catch{invalid.push(a+'（'+field+'）');}
 }
 return invalid.length?`${name}第${r+1}行的${invalid.join('、')}无法核对，请检查数量或公式。`:'';
}
const aliases={
 ...Object.fromEntries(STAGE_FIELDS.map(field=>[field,[field]])),
 supplier:['供应商','供应商名称','供应商全称','供应商简称'],
 code:['物料编码'],
 order:['采购订单号','单据编号'],
 documentStatus:['单据状态'],
 purchaseOrg:['采购组织','采购主体'],
 purchaseDate:['采购日期'],
 orderDate:['下单日期','订单日期'],orderMonth:['下单月份','下单月'],
 creator:['创建人','金蝶创建人'],
 oa:['OA备货流程号','QA备货流程号','OA备货号'],
 qty:['剩余入库数量','未交付数量'],
 closed:['关闭状态'],
 bizClosed:['业务关闭'],
 bizTerminated:['业务终止'],
 orderQty:['采购数量'],
 receivedQty:['累计入库数量'],
 shippedQty:['已发货数量'],
 division:['事业部'],
 channel:['销售分渠道','销售分渠道部','销售渠道'],
 owner:['运营'],
 productLine:['销售产品线','产品线'],
 series:['销售系列','系列'],
 sku:['SKU'],
 name:['物料名称']
};
// 选单和显示共用采购日期，按源表日期系统读取并换算为 1900 日期序号，忽略时分秒。
function purchaseDay(value,date1904){
 if(value instanceof Date)value=`${value.getFullYear()}/${value.getMonth()+1}/${value.getDate()}`;
 if(typeof value!=='number'&&!/^\d{4}[年/.-]\d{1,2}[月/.-]\d{1,2}/.test(String(value).trim()))return null;
 const day=F.dateCell({v:value},!!date1904,0);
 return day.t==='n'?day.v:null;
}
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
    if(matches.length>1&&['productLine','series','oa','channel','purchaseOrg','creator'].includes(field)){
     for(const candidate of names){
      const exact=matches.filter(([,v])=>v===candidate);
      if(exact.length===1){matches=exact;break;}
     }
    }
    if(matches.length===1)f[field]=matches[0][0];else if(matches.length>1)f[field]=-1;
   }
   if(f.code!==undefined&&f.qty!==undefined){header=r;fields=f;break;}
  }
  if(header===undefined){if(kind==='fulfillment')throw Error(input.filename+' / '+name+'：找不到物料编码、未交付数量表头');continue;}
  found++;
  for(const field of ['supplier','code','qty',...(kind==='po'?['order','closed']:[])])if(fields[field]==null||fields[field]<0)throw Error(input.filename+' / '+name+'：'+aliases[field].join('／')+'表头缺失或重复');
  const hasBizClosed=kind==='po'&&fields.bizClosed>=0;
  const hasBizTerminated=kind==='po'&&fields.bizTerminated>=0;
  const missingStages=STAGE_FIELDS.filter(field=>!(fields[field]>=0));
  if(kind==='fulfillment'&&missingStages.length)problems.push(`${name}的${missingStages.join('、')}表头缺失或重复，未检查该表的生产进度字段。`);
  const rowNumbers=unique(cells.filter(([,c])=>c.v!=null&&c.v!==''||c.f||(c.w!=null&&c.w!=='')).map(([a])=>X.utils.decode_cell(a).r)).filter(r=>r>header).sort((a,b)=>a-b);
  for(const r of rowNumbers){
   const issues=[],softNotes=[],address=f=>fields[f]>=0?X.utils.encode_cell({r,c:fields[f]}):'',get=(f,strict=true)=>{
    const a=address(f);if(!a)return '';
    let cell=sheet[a];const merge=(sheet['!merges']||[]).find(m=>m.s.c<=fields[f]&&fields[f]<=m.e.c&&m.s.r<=r&&r<=m.e.r);
    if(merge){if(['qty','orderQty','receivedQty','shippedQty'].includes(f)&&r>merge.s.r)return 0;cell=sheet[X.utils.encode_cell(merge.s)];}
    if(!cell)return '';
    try{if(cell.f||cell.F||cell.D)return read(name,merge?X.utils.encode_cell(merge.s):a);if(cell.t==='e')throw Error('错误值 '+(cell.w||cell.v));return ['code','order','oa','sku'].includes(f)&&typeof cell.v==='number'&&cell.z&&cell.z!=='General'?X.utils.format_cell(cell):cell.v??'';}
    catch(e){if(strict)issues.push((kind==='po'?'金蝶':'履约')+'公式读取失败：'+e.message);return f==='receivedQty'?NaN:'';}
   };
   const isTotalLabel=v=>/^(?:合计|总计|小计)(?:[:：].*|\(.*\)|（.*）)?$/.test(norm(v));
   const rawOrder=String(get('order',kind==='po')).trim();
   // 编号读取失败时也会返回空串，不能当成未编号的暂存单跳过。
   if(kind==='po'&&!rawOrder&&!issues.length&&norm(get('documentStatus',false))==='暂存')continue;
   const rawSupplier=String(get('supplier')).trim(),rawCode=String(get('code')).trim(),code=cleanCode(rawCode);
   const rawOa=String(get('oa',false)).trim();
   const parsedOrder=orders(rawOrder),parsedOa=oaNumbers(rawOa);
   const orderAdjustment=kind==='fulfillment'&&(
    (norm(rawOrder)==='订单调整'&&norm(rawOa)==='订单调整')||
    (norm(rawOrder)==='差异,需要新增采购订单'&&!parsedOa.ids.length&&!parsedOa.note)
   );
   const line=contents.get(r)||[];
   const firstCell=sheet[X.utils.encode_cell({r,c:0})]?.v??'';
   if((isTotalLabel(firstCell)||line.some(isTotalLabel))&&!parsedOrder.ids.length&&!parsedOa.ids.length&&(!code||isTotalLabel(code))&&(!rawOrder||isTotalLabel(rawOrder))&&(!rawSupplier||isTotalLabel(rawSupplier)))continue;
   const rawQty=get('qty');
   if(!rawSupplier&&!code&&!rawOrder&&!rawOa&&(rawQty===''||rawQty==null))continue;
   if(!rawSupplier)issues.push('供应商为空');if(!code)issues.push('物料编码为空');
   if(kind==='po'){
    if(parsedOrder.error)issues.push(parsedOrder.error);
    if(parsedOrder.ids.length!==1)issues.push('采购来源单据编号不是一个明确编号');
   }else if(!orderAdjustment){
    if(parsedOrder.ids.length&&parsedOrder.error)softNotes.push(parsedOrder.error);
    if(!parsedOrder.ids.length&&!parsedOa.ids.length){
     if(rawOrder&&!['/','无','未下单','未提交','-'].includes(norm(rawOrder)))issues.push(parsedOrder.error);
     else softNotes.push(parsedOa.note||'采购订单号与OA备货流程号均为空或无有效编号');
    }
   }
   const closed=kind==='po'?norm(get('closed')):'';
   const bizClosed=hasBizClosed?norm(get('bizClosed')):'';
   const bizTerminated=hasBizTerminated?norm(get('bizTerminated')):'';
   if(kind==='po'&&!['未关闭','已关闭'].includes(closed))issues.push('关闭状态为空或不是未关闭／已关闭');
   if(hasBizClosed&&!['正常','业务关闭'].includes(bizClosed))issues.push('业务关闭为空或不是正常／业务关闭');
   if(hasBizTerminated&&!['正常','业务终止'].includes(bizTerminated))issues.push('业务终止为空或不是正常／业务终止');
   const rowClosed=kind==='po'&&isClosedRow({closed,bizTerminated});
   let qty=null,blankQty=false;
   if(rowClosed){
    qty=optionalNumber(rawQty);
   }else if(kind==='po'&&(rawQty===''||rawQty==null)){
    blankQty=true;qty=null;
   }else{
    try{qty=number(rawQty);if(qty<0)issues.push((kind==='po'?(rawOrder||'无单号'):'履约')+'-'+(code||'无编码')+'-数量为负数，请核实源记录');}
    catch(e){issues.push((kind==='po'?(rawOrder||'无单号')+'-'+(code||'无编码')+'-剩余入库异常':'履约-'+(code||'无编码')+'-未交付空')+'-'+e.message);}
   }
   const orderQty=kind==='po'?optionalNumber(get('orderQty',false)):null;
   const rawReceived=kind==='po'?get('receivedQty',false):null;
   const receivedQty=optionalNumber(rawReceived);
   // 金蝶未入库行的累计入库可为空。仅在原列存在、确实为空且采购量等于剩余量时能确定已入库为零。
   const zeroReceipt=kind==='po'&&fields.receivedQty>=0&&String(rawReceived).trim()===''&&orderQty===qty;
   const shippedQty=kind==='fulfillment'?optionalNumber(get('shippedQty',false)):null;
   const state=kind==='po'?poStateInfo(closed,bizClosed,bizTerminated):null;
   const effectiveQty=kind==='po'?(rowClosed?0:(blankQty?0:qty)):qty;
   const day=kind==='po'?purchaseDay(get('purchaseDate',false),book.Workbook?.WBProps?.date1904):null;
   const receiptStatus=kind==='po'?singleOrderReceiptStatus({closed,bizTerminated,qty,blankQty,orderQty,receivedQty}):'';
   rows.push({
    id:kind+':'+name+':'+(r+1),kind,sheet:name,row:r+1,
    rawSupplier,supplier:norm(rawSupplier),code,rawCode,
    purchaseOrg:kind==='po'?String(get('purchaseOrg',false)??'').trim():'',
    documentStatus:kind==='po'?norm(get('documentStatus',false)):'',
    orderDate:get('orderDate',false),orderMonth:get('orderMonth',false),date1904:!!book.Workbook?.WBProps?.date1904,
    dateFormat:sheet[address('orderDate')]?.z||'',monthFormat:sheet[address('orderMonth')]?.z||'',
    purchaseDay:day,
    purchaseDate:day===null?'':X.SSF.format('yyyy-mm-dd',day),
    creator:kind==='po'?String(get('creator',false)??'').trim():'',
    rawOrder,ids:parsedOrder.ids,rawOa,oaIds:parsedOa.ids,oaNote:parsedOa.note,orderAdjustment,
    qty,blankQty,effectiveQty,orderQty,receivedQty,zeroReceipt,shippedQty,
    stageWarning:kind==='fulfillment'&&!missingStages.length&&qty!==null?stageReadWarning(sheet,name,r,fields,read):'',
    closed,bizClosed,bizTerminated,stateLabel:state?.label||'',stateRule:state?.rule||'',receiptStatus,
    rawDivision:String(get('division',false)).trim(),rawChannel:String(get('channel',false)).trim(),owner:String(get('owner',false)).trim(),
    division:'',channel:'',
    rawProductLine:String(get('productLine',false)).trim(),rawSeries:String(get('series',false)).trim(),
    productLine:'',series:'',
    sku:String(get('sku',false)).trim(),name:String(get('name',false)).trim(),
    dimBasis:[],dimNotes:[],issues,softNotes,
    source:input.filename+' / '+name+' 第 '+(r+1)+' 行'
   });
  }
 }
 if(!found)throw Error(input.filename+'：未找到含物料编码、剩余入库数量的采购明细表');
 return {rows,problems};
}
function supplierDirectory(input,supplierKey=norm){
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
    const nameValue=value(fc),shortValue=value(sc),n=supplierKey(nameValue),s=supplierKey(shortValue);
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
 const identity=value=>{const n=supplierKey(value);if(full.has(n))return n;const candidates=short.get(n);return candidates?.size===1?[...candidates][0]:'';};
 const display=(value,fallback)=>{
  const n=identity(value),entry=full.get(n);
  if(!entry)return fallback;
  if(entry.shorts.size===1){
   const [shortKey,shortLabel]=[...entry.shorts.entries()][0];
   if((short.get(shortKey)?.size||0)===1)return shortLabel;
  }
  return entry.name;
 };
 return {identity,display,full,short,warnings};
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
// 合并单号中的旧单有 OA，不代表实际还有余额的单也填了 OA。只看同一笔履约直接关联的单据。
function checkSlashOa(oaCal,prs,qty){
 const codes=unique([...oaCal.pOa,...oaCal.fOa]);
 if(codes.length!==1||prs.some(x=>x.oaNote))return;
 const active=prs.filter(x=>isOpenRow(x)&&x.effectiveQty>0);
 const ids=unique(active.flatMap(x=>x.ids));
 if(ids.length!==1||!active.every(x=>norm(x.rawOa)==='/'))return;
 if(!oaCal.fOa.length&&!prs.some(x=>x.oaIds.includes(codes[0])&&fullyReceived(x)))return;
 oaCal.slashOrder=ids[0];
 oaCal.needsCheck=true;
 oaCal.slashText=`${ids[0]}，物料编码${active[0].code}，未交付数量${qty}，请将OA备货流程号“/”改为“${codes[0]}”。`;
 if(oaCal.category==='OA号一致'){
  oaCal.category='金蝶缺OA号';
  oaCal.text=oaCal.slashText;
 }
}
function formatPoOaLine(oaCal,row){
 if(oaCal?.slashOrder){
  if(!row||(row.ids[0]===oaCal.slashOrder&&norm(row.rawOa)==='/'&&row.effectiveQty>0))return KINGDEE_SUPPLEMENT+oaCal.slashText;
  // 金蝶整组都缺号时，其余行仍沿用原补号提示。
  if(oaCal.pOa.length)return '';
 }
 if(oaCal?.category==='金蝶缺OA号'){
  if(row&&row.oaIds.length)return '';
  if(row&&oaCal.missingOrders?.length>1)return KINGDEE_SUPPLEMENT+missingOaText(row.ids,oaCal.fOa,true);
  return KINGDEE_SUPPLEMENT+oaCal.text;
 }
 if(oaCal?.category==='OA号不一致'){
  if(!row)return 'OA校准：'+oaCal.text;
  const comparison=oaComparison(row,oaCal.fOa);
  return oaCal.conflicts.includes(comparison)?'OA校准：'+comparison:'';
 }
 return '';
}
function shortenMissingOaReminders(r,action,firstCodes){
 const lines=stripActionNumbers(action).split('\n'),merged=new Set();
 let changed=false;
 const revised=lines.map(line=>{
  if(!line.startsWith(KINGDEE_SUPPLEMENT))return line;
  const notes=line.slice(KINGDEE_SUPPLEMENT.length).split('；').map(note=>{
   const match=note.match(/^金蝶缺OA号（采购订单号：([^，]+)，履约运营OA：[^，]+，[^）]+）$/);
   if(!match||match[1]==='待核实')return note;
   // 完整提示包含缺号采购单、履约 OA 和处理方式，三者相同才可引用。
   const group=key(r.supplier,note),first=firstCodes.get(group);
   if(!first){firstCodes.set(group,r.code);return note;}
   changed=true;
   if(first===r.code)return '';
   const ref=`与物料编码${first}同时调整`;
   const merge=`【${match[1]}】与物料${first}合并调整`;
   if(!lines.includes(merge))return ref;
   merged.add(merge);
   return `【${match[1]}】${ref}（含补填OA号）`;
  }).filter(Boolean);
  return notes.length?KINGDEE_SUPPLEMENT+notes.join('；'):'';
 });
 return changed?numberActionItems(revised.filter(line=>!merged.has(line)).join('\n')):action;
}
// 仅调整结果展示顺序。按单号首次出现的顺序分组，保留组内原顺序；多单按完整组合，空号逐条保留。
function groupByOrder(rows,idsOf=r=>r.displayPoIds){
 const groups=new Map();
 for(const row of rows){
  const ids=idsOf(row);
  const id=ids.length?[...ids].sort().join('\n'):row;
  if(!groups.has(id))groups.set(id,[]);
  groups.get(id).push(row);
 }
 return [...groups.values()].flat();
}
// 仅缺号补填可引用同单首个物料。编号不一致时每次都列出双方 OA。
function createOaReminderFormatter(){
 const firstMissingCodes=new Map();
 return (r,action=r.action)=>r.supplier&&r.code&&action.includes('金蝶缺OA号（采购订单号：')
  ?shortenMissingOaReminders(r,action,firstMissingCodes):action;
}
function changePosition(row,stop=false){
 if(stop)return `采购订单内第${row.orderLine}行`+(row.bizClosed==='业务关闭'?'（请先取消业务关闭）':'');
 if(row.changeLine)return `变更单第${row.changeLine}行`;
 return row.bizClosed==='业务关闭'?'业务关闭行（请先取消业务关闭再核对行号）':`采购订单内第${row.orderLine}行（拟终止）`;
}
// 金蝶导出可以只有事业部。优先核对在途行本身对应的履约渠道，未认领时再用金蝶及维度表。
function transitChannel(row){
 const dest=demandChannel(row);
 if(!dest||(dest.division==='海外事业一部'&&dest.channel===dest.division))return '';
 return key(dest.division,dest.channel);
}
function demandRoute(rows){
 const routes=new Set(rows.filter(f=>f.qty>0).map(transitChannel));
 return routes.size===1?[...routes][0]:'';
}
function differentRoute(row,route){
 const actual=transitChannel(row);
 return Boolean(route&&actual&&actual!==route);
}
function collectInTransitAdditions(records,byOrderCode){
 const additions=new Map(),assigned=new Map();
 for(const r of records){
  if(!(r.fqty>0))continue;
  // 换供应商的需求不能追加到原供应商的在途行，也不能让待终止的行承接其他追加。
  const routes=r.fulfillment.filter(f=>f.qty>0&&!f.supplierWarning).map(transitChannel);
  for(const row of r.quantityPrs){
   if(!(row.effectiveQty>0))continue;
   if(!assigned.has(row))assigned.set(row,new Set());
   for(const route of routes)assigned.get(row).add(route);
  }
 }
 const routeOf=row=>{
  const claims=assigned.get(row);
  const source=transitChannel(row);
  if(!claims)return source;
  if(claims.size!==1||(source&&!claims.has(source)))return '';
  return [...claims][0];
 };
 for(const r of records){
  if(r.reviewOrder||r.matchMode!=='按采购订单号'||!(r.fqty>0))continue;
  if(r.planKind!=='已入库补单'&&!(r.planKind==='已关闭补单'&&r.purchase.every(fullyReceived)))continue;
  const ids=r.fulfillment[0].ids;
  if(ids.length!==1)continue;
  const id=ids[0],lines=byOrderCode.get(key(id,r.code))||[];
  const open=lines.filter(x=>x.canonical===r.supplier&&isOpenRow(x)&&x.effectiveQty>0);
  if(!open.length)continue;
  // 已入完行只提供需求来源，不承担任何调增数量。
  r.transitSource=true;
  const demand=r.fulfillment.filter(f=>f.qty>0),route=demandRoute(demand);
  const target=route&&open.findLast(x=>routeOf(x)===route);
  if(!target){
   if(!route||open.some(x=>!routeOf(x))||r.oaCal.needsCheck||!r.fOaIds.length){
    holdForOrderReview(r,`【${id}】物料${r.code}请先核实销售分渠道及备货OA，暂不追加。`,'');
   }else{
    const {channel}=demandChannel(demand[0]);
    holdForOrderReview(r,`【${id}】物料${r.code}原行已入库，其他在途行销售分渠道不同，按${channel}新建采购订单${r.fqty}件。`,`${NEW_PO_HINT}（原单：${id}）`);
    r.channelNew=true;
   }
   continue;
  }
  // 先暂停新建，待整单终止行确定后再填写调增或核实提示中的行号。
  holdForOrderReview(r,'','');
  r.inTransitTarget=target;
  r.poCal=calibratePoOrders(lines.filter(x=>x.canonical===r.supplier),r.fulfillment);
  if(target.issues.length||target.ids.length!==1||target.oaNote||r.oaCal.needsCheck||!r.fOaIds.length)continue;
  if(!additions.has(target))additions.set(target,[]);
  additions.get(target).push(r);
 }
 return additions;
}
function planPurchaseRows(rows,delta,additions){
 const changes=new Map();
 const candidates=[...rows].reverse();
 const unreceived=row=>row.zeroReceipt||row.receivedQty===0;
 if(delta<0)candidates.sort((a,b)=>Number(unreceived(b))-Number(unreceived(a)));
 let left=delta;
 for(const row of candidates){
  const {orderQty,qty}=row,received=row.zeroReceipt?0:row.receivedQty;
  if(qty<=0)continue;
  const ownChange=Math.max(-qty,left),needs=additions.get(row);
  const change=needs?sum([ownChange,...needs.map(r=>r.fqty)]):ownChange;
  const remaining=sum([qty,change]),next=sum([received,remaining]);
  // 余量全部取消走行终止；仍需下推变更单时，采购量必须严格大于已入库量。
  const stop=change<0&&remaining===0;
  if(orderQty===null||received===null||received<0||sum([received,qty])!==sum([orderQty])||
   remaining<0||next<received||(!stop&&next===received)||sum([orderQty,-next,-qty])>0||!Number.isFinite(next)||next>Number.MAX_SAFE_INTEGER){
   return {warningRow:row,warning:`源表${row.sheet} 第${row.row}行请核实采购数量（${orderQty??'不明'}）、累计入库（${received??'不明'}）和剩余入库（${qty}），本物料暂不调整`};
  }
  if(change!==0||needs){
   // 叠加其他 OA 的需求后再判断。全部余量取消时，只终止该行，不变更已入库部分。
   const entry={row,received,next,remaining,delta:change,stop};
   if(needs){
    const original=row.oaIds.join('＋')||'原行OA待补填';
    const base=sum([qty,ownChange]);
    entry.oaNote=[original+'（'+base+'件）',...needs.map(r=>r.fOaIds.join('＋')+'（'+r.fqty+'件）')].join('、');
   }
   changes.set(row,entry);
  }
  left=sum([left,-ownChange]);
 }
 if(left!==0)return {warning:'没有足够的可调整明细，请核实剩余入库数量，暂不调整'};
 return {changes};
}
function demandDimensions(row){
 return {division:row.division,channel:norm(row.channel)};
}
function demandChannel(row){
 const {division,channel}=demandDimensions(row);
 if(!division||!channel||channel==='大合同'||(channel.includes('*')&&channel.split('*')[0]!==division))return null;
 return {division,channel};
}
// 新单来源只取本次实际下单的履约行。多 OA 共用一行时，数量只列一次。
function newOrderSource(rows){
 const demand=rows.filter(f=>f.qty>0);
 const ids=unique(demand.flatMap(f=>f.oaIds)).sort();
 const oa=ids.join('＋')||(demand.some(f=>f.oaNote&&!f.orderAdjustment)?'待核实':'未填写');
 const detail='履约表：'+demand.map(f=>{
  const {division,channel}=demandDimensions(f);
  const salesChannel=isDmeBu(channel)?GLOBAL_INVEST_DIV:channel;
  const owner=cleanCode(f.owner)?f.owner.replace(/[\r\n]+/g,'、'):'待核实';
  return `${f.sheet}第${f.row}行未交付${f.sourceQty??f.qty}件${f.sourceQty?'，本次补'+f.qty+'件':''}（事业部：${division||'待核实'}｜销售分渠道：${salesChannel||'待核实'}｜运营：${owner}）`;
 }).join('、');
 return {detail,text:`OA备货流程号：${oa}｜${detail}`};
}
// 只拆分能逐项对应到一张原单的需求。一个履约物料及 OA 组合即使对应多条采购行，也只新建一次。
function planChannelSplits(records,plansByRecord,additions,purchaseSubject){
 const orders=new Map(),splits=new Map();
 for(const r of records){
  if(!r.fulfillment.length||r.fqty===0||r.planKind==='供应商变更')continue;
  if(r.allocated&&r.purchase.some(p=>p.purchaseOrg&&transitChannel(p)))continue;
  // 允许追加的需求随承接行一起比较，不再独立计入第二次。
  if(r.allocated&&!r.fulfillment.every(f=>f.ids.length===1&&f.ids[0]===r.poIds[0])||r.inTransitTarget&&additions.get(r.inTransitTarget)?.includes(r))continue;
  for(const poId of unique([...r.poIds,...r.fulfillment.flatMap(f=>f.ids)])){
   const id=key(r.supplier,poId);
   if(!orders.has(id))orders.set(id,{poId,supplier:r.supplier,groups:new Map(),blocked:false,unresolved:[]});
   const order=orders.get(id),item=plansByRecord.get(r)?.get(poId)?.byCode.get(r.code);
   const demand=r.fulfillment.filter(f=>f.qty>0);
   const destinations=demand.map(demandChannel),dest=destinations[0];
   if(destinations.includes(null)){
    order.unresolved.push(...demand.filter((f,i)=>!destinations[i]));
    order.review??=r;
   }
   const attached=additions.get(item?.target)||[];
   const matched=item&&item.recs.length===1&&!item.warning&&item.rem>0&&
    item.newQty===sum([r.fqty,...attached.map(x=>x.fqty)])&&['一致','数量差异'].includes(r.planKind);
   if(!dest||destinations.some(d=>d?.channel!==dest.channel||d.division!==dest.division)||
      r.matchMode!=='按采购订单号'||demand.some(f=>f.ids.length!==1||f.ids[0]!==poId)||
      (!r.channelNew&&(!matched||r.poIds.length!==1||r.oaCal.needsCheck||r.poCal.needsCheck))){
    order.blocked=true;
    continue;
   }
   const groupKey=key(dest.division,dest.channel);
   if(!order.groups.has(groupKey))order.groups.set(groupKey,{...dest,items:[],fresh:[],saved:0,current:false});
   const group=order.groups.get(groupKey);
   if(r.channelNew){
    group.fresh.push(r);
    continue;
   }
   item.activeRows=[...item.rows].filter(row=>row.effectiveQty>0);
   group.items.push(item);
   group.saved+=1+attached.length;
   group.current||=[...item.rows].some(row=>norm(row.rawChannel||row.rawDivision)===dest.channel);
  }
 }
 for(const [id,{poId,supplier,groups,blocked,unresolved,review}] of orders){
  if(groups.size<2)continue;
  if(blocked){
   if(review)review.channelReview=`${poId} 暂不拆单，${formatLocations(unresolved).replaceAll('\n','、')}的销售分渠道未确定。请补齐履约原表或上传销售分渠道维度表后重新核对。`;
   continue;
  }
  // 已入完且不能同渠道追加的需求无论保留哪边都要新建，不能算作保留原单节省的行数。
  const [keep,...others]=[...groups.values()].sort((a,b)=>b.saved-a.saved||Number(b.current)-Number(a.current));
  if(!keep.saved)continue;
  const moves=[],totals=[],fresh=[];
  for(const group of [...others,keep]){
   const items=group===keep?[]:group.items.sort((a,b)=>a.activeRows[0].orderLine-b.activeRows[0].orderLine);
   for(const [index,item] of items.entries()){
    // 移出渠道时原行只终止自己的余量，原拟追加的需求另列，避免终止时反而调增。
    group.fresh.push(...(additions.get(item.target)||[]));
    const {changes,warning}=planPurchaseRows(item.activeRows,-item.rem,new Map());
    if(warning)item.recs[0].channelReview=poId+' 暂不拆单，'+warning;
    else moves.push({item,changes,first:item.activeRows[0],channel:group.channel,line:index+1});
   }
   const count=items.length+group.fresh.length;
   if(!count)continue;
   const qty=sum([...items.map(i=>i.recs[0].fqty),...group.fresh.map(r=>r.fqty)]);
   totals.push(`按${group.channel}新建采购订单（${count}行，共${qty}件）`);
   for(const [i,r] of group.fresh.entries()){
    fresh.push({r,channel:group.channel,line:items.length+i+1});
   }
  }
  // 任一原行数量有矛盾时不能给出部分拆单建议。
  if(moves.length!==others.reduce((n,g)=>n+g.items.length,0))continue;
  const retain=`原单事业部设为${keep.division}，销售分渠道设为${keep.channel}`;
  const subject='采购主体：'+purchaseSubject([poId]);
  const split={poId,supplier,retain,notice:[retain,...totals,subject].join('。'),fresh};
  splits.set(id,split);
  for(const group of groups.values())for(const item of group.items){
   const r=item.recs[0];
   const before=r.action;
   r.action=before.split('\n').filter(line=>!/^(事业部|销售分渠道)不一致（/.test(line)).join('\n');
   if(before!==r.action&&group===keep)r.channelReview=`【${poId}】${retain}`;
  }
  for(const {item,changes,first,channel,line} of moves){
   const r=item.recs[0],source=newOrderSource(r.fulfillment);
   if(item.target){
    additions.delete(item.target);
    delete item.target;
   }
   for(const change of changes.values()){
    change.transferSubject=subject;
    change.transfer=change.row===first?`${channel}新单第${line}行 ${r.fqty}件｜${source.text}`:`并入${channel}新单第${line}行，不重复下单`;
   }
   Object.assign(item,{changes,transferRow:first,newQty:0,separate:true,reduced:true});
   r.orderTargets.set(poId,0);
   const hint=`${channel}未交付${r.fqty}件，${NEW_PO_HINT}（原单：${poId}）`;
   r.fulfillmentAction=[r.fulfillmentAction,hint].filter(Boolean).join('\n');
   r.perOrderFulfillment.set(poId,[...(r.perOrderFulfillment.get(poId)||[]),hint]);
   item.transferHint=hint;
  }
  for(const entry of fresh){
   const {r,channel,line}=entry;
   delete r.inTransitTarget;
   r.reversal='';
   entry.note=`${r.code}｜${r.owner.replaceAll('\n','、')}｜原行不跨渠道追加，${channel}新单第${line}行 ${r.fqty}件｜${newOrderSource(r.fulfillment).text}`;
   const action=`【${poId}】${entry.note}｜${subject}`;
   entry.action=action;
   const hint=`${channel}未交付${r.fqty}件，${NEW_PO_HINT}（原单：${poId}）`;
   holdForOrderReview(r,action,hint);
   r.perOrder.set(poId,[action]);
   r.perOrderFulfillment.set(poId,[hint]);
  }
 }
 return splits;
}
function purchasePlanTitle(changes,normal='下推金蝶变更单'){
 const count=changes.filter(c=>c.stop).length;
 if(!count)return normal;
 return count===changes.length?'行终止':`${count}条行终止，另${changes.length-count}条下推金蝶变更单`;
}
const stopAction=row=>`行终止（剩余${row.qty}→0）`;
const reductionCheck=(row,next,stop)=>!stop&&next<row.orderQty?`先核实关联数量≤${next}`:'';
function describePurchaseChange({row,received,next,remaining,oaNote,stop,transfer,transferSubject},onlyPurchase,showReceipt){
 const location=changePosition(row,stop)+(showReceipt||stop?`（累计入库${received}）`:'')+'，';
 const check=reductionCheck(row,next,stop);
 const prefix=check?location+check+'，再将':location;
 if(stop)return location+`原采购数量${row.orderQty}，${stopAction(row)}`+(onlyPurchase?'（履约无对应数量）':'')+(transfer?'，'+transfer+'｜'+transferSubject:'');
 if(oaNote){
  const qtyText=next===row.orderQty?`原采购数量${next}不变`:`原采购数量由${row.orderQty}调整到${next}`;
  return prefix+`${qtyText}，剩余入库数量为${remaining}。在途数量备注：${oaNote}`;
 }
 if(next>row.orderQty)return location+`剩余入库${row.qty} → 原采购订单变更（原采购订单数量由${row.orderQty}调整到${next}）`;
 return prefix+`原采购数量${row.orderQty}改为${next}，剩余入库数量为${remaining}`+(onlyPurchase?'（履约无对应数量）':'');
}
// 反终止仅提示核实，不把已终止的数量计入在途，也不借用其他单的行号。
function reversalHint(r,claims){
 if(!['已关闭补单','已入库补单'].includes(r.planKind)||r.matchMode!=='按采购订单号'||(r.reviewOrder&&!r.channelNew))return '';
 const rows=r.fulfillment.filter(f=>f.qty>0);
 const first=rows[0];
 if(!first||first.ids.length!==1||!first.oaIds.length||rows.some(f=>f.oaNote))return '';
 const id=first.ids[0],division=sharedDivision(rows);
 if(!division)return '';
 const lines=r.purchase.filter(p=>{
  if(!isTerminatedRow(p)||p.closed!=='未关闭'||p.ids[0]!==id||p.code!==r.code||p.canonical!==r.supplier)return false;
  if(p.issues.length||claims.get(p.id)!==1||p.oaNote||!p.oaIds.some(oa=>first.oaIds.includes(oa)))return false;
  const received=p.zeroReceipt?0:p.receivedQty;
  if(!(p.qty>0)||received===null||received<0||sum([p.qty,received])!==p.orderQty)return false;
  const channel=transitChannel(p);
  return !differentDivision(p,division)&&rows.every(f=>
   (!cleanCode(p.owner)||!cleanCode(f.owner)||norm(p.owner)===norm(f.owner))&&(!channel||channel===transitChannel(f)));
 });
 if(!lines.length||sum(lines.map(p=>p.qty))!==r.fqty)return '';
 const positions=lines.map(p=>`第${p.orderLine}行（${p.qty}件）`).join('、');
 return id+' 采购订单内'+positions+'，对上述行执行反终止，恢复在途'+r.fqty+'件。';
}
// 新单按履约一侧的供应商和完整 OA 集合归集。原单动作仍按各自采购订单显示。
function groupNewOrderNotices(records){
 const groups=new Map();
 const notices=records.map(r=>{
  if(!r.newOrders.length)return null;
  const refs=new Map();
  for(const o of r.newOrders){
   const oa=o.oa;
   const id=key('新建',oa,o.supplier,o.org,o.channel||r.channel);
   if(!groups.has(id))groups.set(id,{id,oa,name:o.name,items:[]});
   const group=groups.get(id);
   group.items.push({...o,code:r.code,channel:o.channel||r.channel||r.division});
   refs.set(o.text,group);
  }
  return refs;
 });
 for(const group of groups.values()){
  const {id,name,oa,items}=group;
  if(items.length<2)continue;
  const channels=unique(items.map(o=>o.channel));
  const orgs=unique(items.map(o=>o.org));
  const subject=orgs.length===1?'采购主体：'+orgs[0]:'按采购主体分别下单，见各明细';
  const hasReversal=items.some(o=>o.reversal);
  const check=hasReversal?'先核实反终止和可用余量，仅按缺口':items.some(o=>o.check)?'先核实标注的单号及余量，确认后':'';
  const title=`【OA备货流程号：${oa}】${check}向${name}${channels.length>1?'按渠道分别':''}新建采购订单（${items.length}条明细，${hasReversal?'未交付':''}共${sum(items.map(o=>o.qty))}件）｜${subject}`;
  const byCode=new Map();
  const lines=items.map(o=>{
   const line=[o.code,o.qty+'件',o.channel,orgs.length>1?'采购主体：'+o.org:'',o.reason,o.source].filter(Boolean).join('｜');
   if(!byCode.has(o.code))byCode.set(o.code,[]);
   byCode.get(o.code).push(line);
   return line;
  });
  group.notice={id,text:[title,...lines.map(line=>'  · '+line)].join('\n')};
  group.search=code=>[title,...byCode.get(code)].join(' ');
 }
 return notices;
}
// 只在汇总展示层集中同一采购单的变更。来源行是变更的唯一标识，不能按物料、OA 或金额去重。
function summaryOrderLayout(records,plans,additions,rowsByOrder,splits){
 const orders=new Map(),headers=new Map();
 for(const [id,split] of splits){
  const {poId,retain,fresh}=split;
  const order={poId,split,changes:new Map(),positions:new Set(),hasLineDetails:true};
  orders.set(id,order);
  headers.set(key(split.supplier,`【${poId}】${retain}`),order);
  for(const {action} of fresh)headers.set(key(split.supplier,action),order);
 }
 for(const {poId,byCode} of plans.values())for(const item of byCode.values()){
  if(!item.changes)continue;
  for(const [row,change] of item.changes){
   const id=key(row.canonical,poId);
   if(!orders.has(id))orders.set(id,{poId,changes:new Map(),positions:new Set()});
   const order=orders.get(id);
   // 同一物料的多条采购明细可能只占一条汇总记录，仍须按原行分别说明。
   order.hasLineDetails||=item.separate||item.rows.size>1;
   if(item.reviewNotes)order.reviewNotes=item.reviewNotes;
   order.changes.set(row,{...change,onlyPurchase:item.onlyPurchase});
   // 仅替换调单程序实际生成的标题，保留补 OA、核实数量等独立提示。
   for(const r of item.recs){
    const title=r.perOrder.get(poId)?.[0];
    if(title?.startsWith(`【${poId}】`))headers.set(key(r.supplier,title),order);
   }
   for(const r of additions.get(row)||[]){
    const title=r.inTransitNotice;
    if(!title)continue;
    headers.set(key(r.supplier,title),order);
   }
  }
 }
 const newOrders=groupNewOrderNotices(records);
 const blocks=records.map((r,index)=>stripActionNumbers(r.action).split(/\n(?!\s*·)/).map(text=>{
  const fresh=newOrders[index]?.get(text);
  if(fresh?.notice)return {text,order:fresh};
  const order=headers.get(key(r.supplier,text.split('\n')[0]));
  if(order)order.positions.add(index);
  return {text,order};
 }));
 for(const [id,order] of orders){
  // 核对整单所有物料，部分入库行只计本次拟终止的剩余量。
  const open=rowsByOrder.get(order.poId).filter(r=>!isClosedRow(r));
  const balance=orderBalance(open);
  const stops=open.filter(r=>order.changes.get(r)?.stop);
  const stopQty=sum(stops.map(r=>r.effectiveQty));
  if(balance>0&&balance===stopQty&&open.every(r=>r.effectiveQty===0||order.changes.get(r)?.stop)){
   const text=`【${order.poId}】建议整单关闭（整单剩余入库${balance}件，${stops.length}行拟终止合计${stopQty}件）`;
   order.notice={id,text};
   order.search=()=>text;
   continue;
  }
  if(order.positions.size<2&&!order.hasLineDetails)continue;
  const changes=[...order.changes.values()];
  // 长单只精简字段，行终止和变更均在同一格内逐条换行。
  const compact=changes.length>22;
  const lines=[],byMaterial=new Map();
  for(const {row,received,next,remaining,oaNote,onlyPurchase,stop,transfer} of changes){
   const oa=row.oaIds.join('＋')||(row.oaNote?'OA待核实':'OA未填');
   const owner=formatOwners([row.owner]).replaceAll('\n','、')||'运营未填';
   const ref=`${changePosition(row,stop)}｜${row.code}｜`+(compact?'':`${oa}｜${owner}｜`);
   const qty=stop?stopAction(row):next===row.orderQty?'采购量不变':`${row.orderQty}→${next}`;
   const check=compact?'':reductionCheck(row,next,stop);
   const amounts=compact?`${row.orderQty}｜${received}｜${row.qty}｜${qty}`
    :`采购${row.orderQty}｜已入库${received}｜剩余入库${row.qty}｜`+(stop?qty:`${next===row.orderQty?'':'调整'}${qty}，剩余${remaining}`);
   const note=ref+amounts+(check?'（'+check+'）':'')+(oaNote?'，在途数量备注：'+oaNote:onlyPurchase&&!compact?'（履约无对应数量）':'')+(transfer?'｜'+transfer:'');
   if(!byMaterial.has(row.code))byMaterial.set(row.code,[]);
   byMaterial.get(row.code).push(compact?`${note} ${oa} ${owner}`:note);
   lines.push('  · '+note);
  }
  for(const {r,note} of order.split?.fresh||[]){
   if(!byMaterial.has(r.code))byMaterial.set(r.code,[]);
   byMaterial.get(r.code).push(note);
   lines.push('  · '+note);
  }
  if(order.positions.size===1&&order.reviewNotes)lines.push(...order.reviewNotes);
  const plan=purchasePlanTitle(changes,changes.every(c=>c.delta>0&&!c.oaNote)?'在原单上调增采购数量':'下推金蝶变更单');
  const title=`【${order.poId}】整单方案：`+(changes.length?`${plan}（${changes.length}条明细）`:'原单数量不变')+
   (order.split?'。'+order.split.notice+'。':'')+
   (compact&&changes.some(c=>!c.stop&&c.delta<0)?' 调减前先核实关联数量≤新采购量。':'')+
   (compact?'  操作行号｜物料编码｜采购数量｜已入库数量｜剩余入库数量｜操作':'');
  order.notice={id,text:[title,...lines].join('\n')};
  order.search=code=>[title,...(byMaterial.get(code)||[])].join(' ');
 }
 return blocks.map((parts,i)=>parts.some(p=>p.order?.notice)?{
  search:parts.map(p=>p.order?.notice?p.order.search(records[i].code):p.text).join(' '),
  parts:parts.map(p=>p.order?.notice||{text:p.text})
 }:null);
}
// 筛选或隐藏已调整行时，整单提示跟随第一条仍可见的相关记录，不修改全量下载结果。
function summaryAction(parts,shown){
 return numberActionItems(parts.filter(({id})=>{
  if(!id)return true;
  if(shown.has(id))return false;
  shown.add(id);
  return true;
 }).map(p=>p.text).join('\n'));
}
// 只认同一供应商下唯一的双向互换。单向笔误、重复认领和数量差异仍走原核对规则。
function findCrossedOrders(work,claims){
 const bySource=new Map(),pairs=new Map(),unassigned=new Set(work.filter(g=>g.allocated&&!g.candidates.length).map(g=>dimensionKey(g.first)));
 for(const g of work){
  if(g.wrongFulfillmentPoIds.length!==1)continue;
  const id=key(g.first.canonical,g.first.ids[0]);
  bySource.set(id,bySource.has(id)?null:g);
 }
 for(const g of bySource.values()){
  if(!g||unassigned.has(dimensionKey(g.first))||g.issues.length||g.first.oaIds.length!==1||g.candidates.length!==1||g.rows.some(r=>r.supplierWarning))continue;
  const p=g.candidates[0];
  if(p.ids.length!==1||p.oaIds.length!==1||p.issues.length||!isOpenRow(p)||claims.get(p.id)!==1)continue;
  if(!(p.effectiveQty>0)||sum(g.rows.map(r=>r.qty))!==sum([p.effectiveQty]))continue;
  const other=bySource.get(key(g.first.canonical,p.ids[0]));
  if(other&&other!==g)pairs.set(g,other);
 }
 for(const [g,other] of pairs)if(pairs.get(other)!==g)pairs.delete(g);
 return pairs;
}
// 核实期间暂停调单，避免整单方案和订单明细仍提示调减。原单号和数量不变。
function holdForOrderReview(r,action,fulfillmentAction){
 r.reviewOrder=true;
 r.action=action;
 r.fulfillmentAction=fulfillmentAction;
 r.perOrder.clear();
 r.perOrderFulfillment.clear();
 r.orderTargets.clear();
 r.targetRemaining=null;
}
// 已关闭或已入完的旧单先查在途余量。仅采购记录已按订单、物料和 OA 分组。
function reviewAlternateOrders(records,differentSubject){
 const balances=new Map(),checks=[],uses=new Map();
 // 另找订单只对比有效需求与候选余量的归属，已关闭原单不决定新订单的事业部。
 const group=(r,rows)=>{
  if(!rows.length||[...r.purchase,...r.fulfillment].some(x=>x.issues.length||x.oaNote||x.supplierWarning))return '';
  const division=sourceDivision(rows[0])||rows[0].division;
  const channel=sourceChannel(rows[0],division);
  if(!division||!channel||rows.some(x=>(sourceDivision(x)||x.division)!==division||sourceChannel(x,division)!==channel))return '';
  return key(r.supplier,r.code,division,channel);
 };
 for(const r of records){
  if(!(r.pqty>0)||r.poIds.length!==1)continue;
  if(r.planKind!=='仅采购'&&!(r.planKind==='数量差异'&&r.fqty===0))continue;
  if(!r.purchase.every(x=>isOpenRow(x)&&!x.blankQty))continue;
  const k=group(r,r.purchase.filter(p=>p.effectiveQty>0));
  if(!k)continue;
  if(!balances.has(k))balances.set(k,[]);
  balances.get(k).push(r);
 }
 for(const r of records){
  const closed=r.planKind==='已关闭补单';
  if(!closed&&(r.planKind!=='已入库补单'||r.oaIds.length!==1))continue;
  if(r.matchMode!=='按采购订单号'||r.rawFulfillmentOrders.length!==1||r.fulfillment[0].ids.length!==1||
   !r.fOaIds.length||!r.poOaIds.every(oa=>r.fOaIds.includes(oa)))continue;
  const old=r.fulfillment[0].ids[0],byOrder=new Map();
  const demand=group(r,r.fulfillment.filter(f=>f.qty>0));
  for(const b of balances.get(demand)||[]){
   const id=b.poIds[0];
   if(id===old||differentSubject([old],b.poIds)||!b.oaIds.every(oa=>r.fOaIds.includes(oa)))continue;
   // 缺 OA 仅沿用单一 OA、等量的核实规则，不与有号余量拼单。
   if(!b.poOaIds.length&&(r.fOaIds.length!==1||b.pqty!==r.fqty))continue;
   if(!byOrder.has(id))byOrder.set(id,[]);
   byOrder.get(id).push(b);
  }
  if(!byOrder.size)continue;
  useDemandDivision(r);
  const matches=[];
  for(const rows of byOrder.values()){
   const exact=rows.filter(b=>b.pqty===r.fqty);
   if(exact.length)matches.push(...exact.map(b=>[b]));
   else if(rows.length>1&&rows.every(b=>b.poOaIds.length===1)&&sum(rows.map(b=>b.pqty))===r.fqty)matches.push(rows);
  }
  // 同一余量可能同时命中单个 OA 和多个 OA 的合计，先检查双向唯一性。
  for(const b of matches.flat())uses.set(b,(uses.get(b)||0)+1);
  checks.push({need:r,old,closed,byOrder,matches});
 }
 const extra=new Map(),unresolved=[];
 for(const check of checks){
  const {need,old,closed,byOrder,matches}=check;
  if(matches.length!==1||matches[0].some(b=>uses.get(b)!==1)){
   if(closed)unresolved.push(check);
   continue;
  }
  const rows=matches[0],id=rows[0].poIds[0];
  const lines=[];
  if(!rows[0].poOaIds.length)lines.push(`${KINGDEE_SUPPLEMENT}核实对应关系后，请在${id}的物料${need.code}上补填备货OA号${need.fOaIds[0]}。`);
  const parts=rows.length>1?rows.map(b=>b.pqty).sort((a,b)=>a-b).join('＋')+'＝':'';
  lines.push(`请核实金蝶采购单号${id}，物料编码${need.code}，对应剩余入库数量${parts}${need.fqty}件，与履约表${old}的未交付数量一致。`);
  if(need.fOaIds.length>1)lines.push('对应备货OA：'+rows.map(b=>b.poOaIds.join('＋')+'（'+b.pqty+'件）').join('、')+'。');
  const location=need.fulfillment.map(x=>x.sheet+'第'+x.row+'行').join('、');
  const hint=`${location}原单${old}${closed?'已关闭':'已全部入库'}，请核实履约表采购订单号是否应改为${id}。`;
  for(const r of [need,...rows])holdForOrderReview(r,lines.join('\n'),hint);
  if(closed)for(const b of byOrder.get(id)){
   if(uses.has(b))continue;
   const k=key(b.supplier,id,b.poOaIds,b.division,b.channel);
   if(!extra.has(k))extra.set(k,new Set());
   extra.get(k).add(b);
  }
 }
 // 数量不同或候选不唯一时只列出依据，不指定换单、不把几张订单拼成一笔。
 for(const {need,old,byOrder} of unresolved){
  const notes=[];
  for(const [id,rows] of byOrder){
   const total=sum(rows.map(b=>b.pqty)),diff=sum([total,-need.fqty]);
   const delta=diff?`，金蝶${diff>0?'多':'少'}${Math.abs(diff)}件`:'，归属不唯一';
   const note=`${id} 物料${need.code}剩余入库${total}件，履约表${old}未交付${need.fqty}件${delta}，请核实对应关系。`;
   notes.push(note);
   for(const b of rows)if(!b.reviewOrder)holdForOrderReview(b,note,'请核实该物料对应的采购订单号和数量。');
  }
  holdForOrderReview(need,notes.join('\n'),'请核实原单关闭后对应的采购订单号和未交付数量。');
 }
 for(const group of extra.values()){
  const rows=[...group].filter(b=>!b.reviewOrder),total=sum(rows.map(b=>b.pqty));
  for(const b of rows){
   const note=`单独核对：${b.poIds[0]} 物料${b.code}剩余${b.pqty}件，未计入换单数量。同单同OA待核对${rows.length}笔，合计${total}件（含本笔）。`;
   holdForOrderReview(b,note,'请核实该批余量是否漏记或另有对应的履约记录。');
  }
 }
}
function orderBalance(lines){
 if(lines.some(p=>p.issues.length||(p.blankQty&&!fullyReceived(p))))return null;
 return sum(lines.map(p=>p.effectiveQty));
}
// 原单没有该物料时，不终止其他物料。仅把同部、尚未分配完的候选留给履约表核实。
function reviewMissingMaterials(records,purchase,claims,rowsByOrder,pending,differentSubject){
 const needs=records.filter(r=>!r.allocated&&r.missingItemIds.length&&r.planKind==='仅履约');
 if(!needs.length&&!pending.size)return;
 // claims 也包含重叠、数量差异和异常记录，不能仅凭被引用判定余量已经用完。
 const allocated=new Set(),matchedOaGroups=new Set();
 const demandKey=r=>key(r.division,r.channel,r.fOaIds,r.supplier,r.code);
 if(needs.length)for(const r of records){
  if(r.reviewOrder||!['一致','数量差异','采购订单号交叉'].includes(r.planKind)||!(r.pqty>0)||!(r.fqty>=r.pqty))continue;
  // 按原订单唯一匹配且数量已用完时，OA 仍需校准，但不能把同一批余量再给另一笔需求。
  const oaConflict=r.status==='OA号不一致'&&r.matchMode==='按采购订单号';
  for(const row of r.quantityPrs){
   if(claims.get(row.id)!==1||!(row.effectiveQty>0))continue;
   allocated.add(row.id);
   if(oaConflict&&r.fOaIds.length)matchedOaGroups.add(demandKey(r));
  }
 }
 const byItem=new Map(needs.map(r=>[key(r.supplier,r.code),new Map()]));
 for(const p of purchase){
  const orders=byItem.get(key(p.canonical,p.code));
  if(!orders)continue;
  const id=p.ids.length===1?p.ids[0]:p.rawOrder||'单号待核实';
  if(!orders.has(id))orders.set(id,[]);
  orders.get(id).push(p);
 }
 for(const r of needs){
  const other=[],original=r.fulfillment[0].ids;
  const division=useDemandDivision(r),route=demandRoute(r.fulfillment);
  for(const [id,rows] of byItem.get(key(r.supplier,r.code))){
   if(original.includes(id)||differentSubject(original,[id]))continue;
   const lines=rows.filter(p=>!isClosedRow(p)&&!differentDivision(p,division)&&!allocated.has(p.id)&&!differentRoute(p,route));
   if(!lines.length)continue;
   const qty=orderBalance(lines);
   if(qty===0)continue;
   const uncertain=lines.some(p=>claims.has(p.id)&&p.effectiveQty>0);
   other.push(uncertain?`${id} 余量归属待核实`:`${id} 剩余入库数量${qty??'待核实'}`);
   for(const p of lines){
    if(!(p.effectiveQty>0)||claims.has(p.id))continue;
    if(!pending.has(p))pending.set(p,new Set());
    for(const f of r.fulfillment)pending.get(p).add(f.sheet+'第'+f.row+'行');
   }
  }
  const uncertainSupplier=r.fulfillment.some(f=>f.supplierUnresolved||f.supplierWarning);
  const create=!other.length&&!uncertainSupplier;
  const label=r.missingItemIds.join('、');
  const missing=r.missingItemIds.some(id=>!rowsByOrder.has(id));
  const stop=missing?`原单${label}未查全，暂不终止`:`原单${label}${create?MISSING_ITEM_NOTE:'无此物料，无需终止'}`;
  const check=uncertainSupplier?'请先核实供应商对应关系':other.some(s=>s.includes('数量待核实'))?'请核实候选单剩余入库数量':
   '请核实采购主体、销售分渠道及可用余量';
  const action=create?`${stop}，${missing?'核实后':''}按${division||'履约需求'}新建采购订单数量${r.fqty}件。`:`${stop}，${check}。`;
  const review=[`请核实采购订单号和物料编码${create?'，再回填新建的采购订单号':''}（原单：${label}，物料：${r.code}）`];
  if(uncertainSupplier)review.push('请先核实供应商对应关系');
  if(other.length)review.push('请核实'+other.join('；'));
  if(create){
   r.displayPoIds=[];
   r.missingItemGap=true;
   // 补单明细留空待回填，汇总仍与已占用的同组需求一起显示实际差额。
   r.supplementMatchedDemand=matchedOaGroups.has(demandKey(r));
  }
  holdForOrderReview(r,action,review.join('。')+'。');
 }
 // 候选单在核实前不能同时建议终止。已匹配其他有效需求的行按原规则核对。
 for(const r of records){
  if(r.allocated||r.reviewOrder||r.poIds.length!==1||!(r.pqty>0)||
    !(r.planKind==='仅采购'||(r.planKind==='数量差异'&&r.fqty===0)))continue;
  const refs=unique(r.quantityPrs.flatMap(p=>[...(pending.get(p)||[])]));
  if(!refs.length)continue;
  holdForOrderReview(r,`${r.poIds[0]} 物料${r.code}剩余入库数量${r.pqty}，请先核实是否对应履约表${refs.join('、')}，暂不调减。`,'');
 }
}
function buildPerOrderPlan({planKind,matchMode,code,fqty,pqty,diff,purchase,fulfillment=[],issues=[],bizNotes=[],missingPoIds=[],missingItemIds=[],wrongFulfillmentPoIds=[],verifyOrder,crossedWith,extraHint='',oaHits=[],poCal,oaCal}){
 const lines=[],fulfillmentLines=[],perOrder=new Map(),perOrderFulfillment=new Map(),orderTargets=new Map();
 const itemCode=code||'无编码';
 const addOrderLine=(poId,line,target=null)=>{
  if(line){
   lines.push(line);
   if(poId){if(!perOrder.has(poId))perOrder.set(poId,[]);perOrder.get(poId).push(line);}
  }
  if(poId&&target!==null)orderTargets.set(poId,target);
 };
 // 显式保留空建议，避免多单明细回退到其他订单的调整动作。数量分摊仍使用原余额。
 const keepOrder=({poId,rem})=>{
  perOrder.set(poId,[]);
  if(rem!==null)orderTargets.set(poId,rem);
 };
 const addFulfillmentLine=(poId,line)=>{
  if(!line)return;
  fulfillmentLines.push(line);
  if(poId){if(!perOrderFulfillment.has(poId))perOrderFulfillment.set(poId,[]);perOrderFulfillment.get(poId).push(line);}
 };
 const poOaLine=formatPoOaLine(oaCal);
 // Aggregate PO rows by distinct purchase order number so multi-PO merged cells get exact per-PO instructions.
 const byPo=new Map();
 for(const r of purchase){
  const poId=r.ids[0]||r.rawOrder||'无单号';
  if(!byPo.has(poId))byPo.set(poId,{poId,openRows:[],closedRows:[]});
  const entry=byPo.get(poId);
  if(isOpenRow(r))entry.openRows.push(r);else entry.closedRows.push(r);
 }
 const poEntries=[...byPo.values()].sort((a,b)=>a.poId.localeCompare(b.poId));
 for(const e of poEntries){
  const numericOpen=e.openRows.filter(r=>!r.blankQty&&r.qty!==null);
  const badOpen=e.openRows.filter(r=>!r.blankQty&&r.qty===null);
  e.isBlankOnly=e.openRows.length>0&&e.openRows.every(r=>r.blankQty);
  e.rem=e.isBlankOnly?null:(numericOpen.length&&!badOpen.length?sum(numericOpen.map(r=>r.qty)):(e.closedRows.length&&!e.openRows.length?0:null));
  e.isClosedOnly=e.openRows.length===0&&e.closedRows.length>0;
  e.hasTerminated=e.closedRows.some(isTerminatedRow);
  e.isTerminatedOnly=e.isClosedOnly&&e.closedRows.every(isTerminatedRow);
 }
 const poLabel=poEntries.filter(e=>!e.isClosedOnly).map(e=>e.poId).join('＋')||poEntries.map(e=>e.poId).join('＋')||'履约';
 const addSharedFulfillmentOaAndMatch=(newOrder=false)=>{
  const id=poEntries.length===1?poEntries[0].poId:'';
  if(newOrder)addFulfillmentLine(id,`${NEW_PO_HINT}（原单：${poLabel}）`);
  else for(const missing of missingPoIds)addFulfillmentLine(missing,`${missing}-${itemCode}-删除`);
  if(oaCal?.category==='履约缺OA号')addFulfillmentLine(oaCal.slashOrder||id,`${oaCal.slashOrder||poLabel}-${itemCode}-补充OA号：${oaCal.pOa.join('＋')}`);
  else if(oaCal?.category==='OA号不一致'){
   for(const comparison of oaCal.conflicts)addFulfillmentLine(id,fulfillmentOaCorrection(itemCode,comparison));
  }
  if(newOrder)return;
  if(crossedWith){
   addFulfillmentLine(poLabel,`采购订单号交叉（与${crossedWith.map(r=>r.sheet+'第'+r.row+'行').join('、')}）：本行履约表为 ${wrongFulfillmentPoIds[0]}，金蝶为 ${poLabel}，请核对履约表。`);
  }else if(wrongFulfillmentPoIds.length&&poEntries.length&&fulfillment.length){
   const actualIds=poEntries.filter(e=>!e.isClosedOnly).map(e=>e.poId);
   const targetIds=actualIds.length?actualIds:poEntries.map(e=>e.poId);
   const matchedOas=oaCal.fOa.filter(id=>oaCal.pOa.includes(id));
   const oaDesc=matchedOas.length?`（按同OA号 ${matchedOas.join('＋')} 校验）`:'';
   const correction=verifyOrder
    ?`请核实履约表采购订单号是否要从${wrongFulfillmentPoIds[0]}改为${targetIds[0]}（备货OA ${matchedOas.join('＋')}，物料${itemCode}，未交付与剩余入库均为${fqty}件）。`
    :`履约采购订单号填写有误：请将 ${wrongFulfillmentPoIds.join('、')} 修正为 ${targetIds.join('、')}${oaDesc}`;
   for(const target of targetIds)addFulfillmentLine(target,correction);
  }else if(missingItemIds.length&&poEntries.length){
   // 多单号部分命中时，只核实缺物料的单号，不改动已匹配的部分。
   const review=`${missingItemIds.join('、')}中未找到物料编码${itemCode}，请核实采购订单号和物料编码。`;
   for(const e of poEntries)addFulfillmentLine(e.poId,review);
  }else if(matchMode==='按OA备货号'&&poEntries.length&&fulfillment.length){
   for(const e of poEntries)if(!e.isClosedOnly)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-补充采购订单号`);
  }
 };
 const appendExtraNotes=()=>{
  for(const msg of bizNotes)if(msg)lines.push(msg);
  if(extraHint)lines.push(extraHint);
  if(poOaLine)lines.push(poOaLine);
 };
 const blankOnlyEntries=poEntries.filter(e=>e.isBlankOnly);
 const emitBlankOrders=(removeFromFulfillment=true)=>{
  for(const e of blankOnlyEntries){
   keepOrder(e);
   if(removeFromFulfillment&&fulfillment.length)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
  }
 };

 if(planKind==='双零免调'){
  return {action:'',fulfillmentAction:'',perOrder,perOrderFulfillment,orderTargets,targetRemaining:0};
 }

 if(planKind==='策备订单'){
  emitBlankOrders();
  const filteredIssues=issues.filter(m=>m!=='物料编码为空');
  const note=code?'策备订单（销售分渠道为大合同）':'策备订单（销售分渠道为大合同，无具体物料编码）';
  const allNotes=unique([note,...lines,...filteredIssues,...bizNotes,extraHint,poOaLine]);
  addSharedFulfillmentOaAndMatch();
  return {action:allNotes.join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:null};
 }

 if(planKind==='信息异常'){
  const unknownQty=fulfillment.length>0&&fqty===null;
  emitBlankOrders(!unknownQty);
  const allIssues=unique([...lines,...issues,...bizNotes,extraHint,poOaLine]);
  for(const r of fulfillment){
   if(!r.code)addFulfillmentLine('',`履约-补充物料编码`);
   if(r.qty===null)addFulfillmentLine('',`履约-${itemCode}-补充未交付数量`);
   else if(r.qty<0)addFulfillmentLine('',`履约-${itemCode}-核实未交付数量`);
  }
  if(!unknownQty)addSharedFulfillmentOaAndMatch();
  return {action:allIssues.join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:null};
 }

 const activeOpen=poEntries.filter(e=>!e.isClosedOnly&&!e.isBlankOnly&&e.rem!==null&&e.rem>0);
 const zeroOpen=poEntries.filter(e=>!e.isClosedOnly&&!e.isBlankOnly&&e.rem===0);
 const closedOnly=poEntries.filter(e=>e.isClosedOnly);
 const isMultiPo=poEntries.length>1||fulfillment.some(r=>r.ids.length>1);

 if(planKind==='供应商变更'){
  // 该物料没有留给原供应商的需求。已入库、已关闭的数量均不转入新单。
  for(const e of activeOpen)orderTargets.set(e.poId,0);
  return {action:'',fulfillmentAction:'',perOrder,perOrderFulfillment,orderTargets,targetRemaining:0};
 }

 if(planKind==='重叠'||planKind==='零需求引用'){
  emitBlankOrders();
  if(fulfillment.length&&isMultiPo){
   for(const e of closedOnly)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
   for(const e of zeroOpen)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
  }
  appendExtraNotes();
  addSharedFulfillmentOaAndMatch();
  return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:null};
 }

 if(planKind==='剩余入库空'){
  emitBlankOrders(false);
  if(fqty>0)for(const e of blankOnlyEntries){
   addFulfillmentLine(e.poId,e.poId+' 物料'+itemCode+'的剩余入库数量为空。请从金蝶采购订单重新导出该列并核对未交付'+fqty+'件，取得有效余量前不调单。');
  }
  for(const e of closedOnly)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
  for(const msg of issues)if(msg)lines.push(msg);
  appendExtraNotes();
  addSharedFulfillmentOaAndMatch();
  return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:null};
 }

 if(planKind==='一致'||planKind==='采购订单号交叉'){
  emitBlankOrders();
  if(isMultiPo){
   for(const e of closedOnly){
    keepOrder(e);
    addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
   }
  }
  for(const e of zeroOpen){
   addOrderLine(e.poId,`${e.poId}-${itemCode}-剩余入库0，采购数量不调减（建议金蝶关闭）`,0);
   if(isMultiPo)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
  }
  for(const e of activeOpen){
   if(blankOnlyEntries.length&&oaCal.slashOrder!==e.poId)keepOrder(e);
   else orderTargets.set(e.poId,e.rem);
  }
  appendExtraNotes();
  addSharedFulfillmentOaAndMatch();
  return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:fqty};
 }

 if(planKind==='仅履约'){
  const original=unique(fulfillment.flatMap(f=>f.ids)).join('、');
  const reason=original?'原单'+original+(missingItemIds.length?'无此物料，无需终止，':'无可用余量，'):'';
  lines.push(reason+'物料'+itemCode+'新建采购订单数量'+fqty+'件。');
  for(const row of fulfillment)if(row.qty>0)addFulfillmentLine('',row.sheet+'第'+row.row+'行，物料'+itemCode+'，'+NEW_PO_HINT+'（'+row.qty+'件）。');
  for(const r of fulfillment){
   if(!r.ids.length&&!r.oaIds.length)addFulfillmentLine('',`履约-${itemCode}-补充采购订单号或OA备货流程号`);
  }
  appendExtraNotes();
  return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:fqty};
 }

 if(planKind==='仅采购'){
  for(const e of poEntries){
   if(e.rem===null)continue;
   if(purchase[0].retireReason)orderTargets.set(e.poId,0);
   else addFulfillmentLine(e.poId,'查漏：按采购订单号'+e.poId+'、物料'+itemCode+'查询采购跟单原始记录（金蝶剩余入库'+e.rem+'件），如有漏记请补录未交付明细并重新核对。');
  }
  return {action:'',fulfillmentAction:fulfillmentLines.join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:orderTargets.size?0:null};
 }

 if(planKind==='已关闭补单'||planKind==='已入库补单'){
  const hasTerminated=poEntries.some(e=>e.hasTerminated);
  const ids=poEntries.map(e=>e.poId).join('、');
  const create=`建议按履约新建采购订单数量${fqty}`;
  const needsNew=planKind==='已入库补单'||hasTerminated||(!poCal.unknownClosed.length&&!poCal.partialClosed.length);
  let advice;
  if(planKind==='已入库补单'){
   advice=`原单${ids}的物料${itemCode}已全部入库，${create}`;
  }else if(hasTerminated){
   const state=poEntries.every(e=>e.isTerminatedOnly)?'已业务终止':'已关闭／已业务终止';
   advice=`原单${ids}${state}，${create}`;
  }else if(poCal.unknownClosed.length){
   advice=`原单${poCal.unknownClosed.join('、')}已关闭，请核实采购数量、累计入库数量和剩余入库数量`;
  }else if(poCal.partialClosed.length){
   advice=`原单${poCal.partialClosed.join('、')}已关闭，建议订单重启`;
  }else advice=`原单${ids}已关闭且已全部入库，${create}`;
  lines.push(planKind==='已入库补单'?advice:`无未关闭金蝶单-${itemCode}-添加${fqty}（${advice}）`);
  addSharedFulfillmentOaAndMatch(needsNew);
  appendExtraNotes();
  return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:fqty};
 }

 if(planKind==='数量差异'){
  emitBlankOrders();
  if(isMultiPo){
   for(const e of closedOnly){
    keepOrder(e);
    addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
   }
  }
  const addTargetIfZero=diff>0&&!activeOpen.length&&zeroOpen.length?zeroOpen[zeroOpen.length-1]:null;
  for(const e of zeroOpen){
   if(diff<0||activeOpen.length)addOrderLine(e.poId,`${e.poId}-${itemCode}-剩余入库0，采购数量不调减（建议金蝶关闭）`,0);
   if(isMultiPo&&e!==addTargetIfZero)addFulfillmentLine(e.poId,`${e.poId}-${itemCode}-删除`);
  }
  if(diff>0){
   // Principle 1: fulfillment > Kingdee remaining => change PO order quantity by adding delta on the purchase order (latest open PO when multiple).
   const targetEntry=activeOpen.length?activeOpen[activeOpen.length-1]:(zeroOpen.length?zeroOpen[zeroOpen.length-1]:poEntries[poEntries.length-1]);
   for(const e of activeOpen){
    if(e===targetEntry){
     orderTargets.set(e.poId,sum([e.rem,diff]));
    }else{
     keepOrder(e);
    }
   }
   if(!activeOpen.length&&targetEntry){
    orderTargets.set(targetEntry.poId,sum([targetEntry.rem||0,diff]));
   }
  }else if(diff<0){
   // Principles 2 & 3: fulfillment < Kingdee remaining => push Kingdee PO change order to adjust order quantity down; deduct from earliest PO first.
   let toReduce=Math.abs(diff);
   for(const e of activeOpen){
    const cut=Math.min(e.rem,toReduce);
    const next=sum([e.rem,-cut]);
    toReduce=sum([toReduce,-cut]);
    if(cut>0){
     orderTargets.set(e.poId,next);
    }else{
     keepOrder(e);
    }
   }
  }
  appendExtraNotes();
  addSharedFulfillmentOaAndMatch();
  return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:fqty};
 }
 appendExtraNotes();
 addSharedFulfillmentOaAndMatch();
 return {action:unique(lines).join('\n'),fulfillmentAction:unique(fulfillmentLines).join('\n'),perOrder,perOrderFulfillment,orderTargets,targetRemaining:fqty};
}
// 同单同物料可能分散在几个 OA 下。须等按单号和按 OA 匹配都完成后，才知道是否只有一组需求。
function matchOrderTotals(demandGroups,byOrderCode){
 const demands=new Map();
 for(const g of demandGroups){
  for(const id of unique([...g.first.ids,...g.candidates.flatMap(p=>p.ids)])){
   const k=key(g.first.canonical,id,g.first.code);
   demands.set(k,demands.has(k)?null:g);
  }
 }
 for(const g of demands.values()){
  if(!g||g.matchMode!=='按采购订单号'||g.first.ids.length!==1||g.issues.length)continue;
  const {canonical,ids,code,oaIds}=g.first;
  if(!oaIds.length||!g.candidates.some(p=>isOpenRow(p)&&p.oaIds.some(oa=>oaIds.includes(oa))))continue;
  const lines=byOrderCode.get(key(ids[0],code)).filter(p=>p.canonical===canonical&&isOpenRow(p));
  if(!lines.some(p=>p.effectiveQty>0&&!g.candidates.includes(p)))continue;
  if(lines.some(p=>p.ids.length!==1||p.issues.length||(p.blankQty&&!fullyReceived(p))))continue;
  if(sum(lines.map(p=>p.effectiveQty))!==sum(g.rows.map(f=>f.qty)))continue;
  g.candidates=unique([...g.candidates,...lines]);
  g.matchedOrderTotal=true;
 }
}
// 原单有同物料却未命中履约 OA。先收集所有等量候选，再核对两边是否唯一，避免先到先占。
function matchOtherOrderBalances(demandGroups,byOaCode){
 const claimed=new Set(demandGroups.flatMap(g=>g.candidates));
 const checks=new Map(),uses=new Map(),pending=new Map();
 for(const g of demandGroups){
  const {first,rows,candidates}=g;
  if(g.matchMode!=='按采购订单号'||first.ids.length!==1||!first.oaIds.length||!candidates.length||
     g.issues.length||rows.some(f=>f.supplierWarning||f.oaNote||f.qty===null||f.qty<0)||
     candidates.some(p=>p.issues.length||p.oaNote||p.oaIds.some(oa=>first.oaIds.includes(oa))))continue;
  const demand=rows.filter(f=>f.qty>0),qty=sum(demand.map(f=>f.qty));
  const byOrder=new Map();
  for(const p of unique(first.oaIds.flatMap(oa=>byOaCode.get(key(oa,first.code))||[]))){
   if(!isOpenRow(p)||p.canonical!==first.canonical||p.ids.length!==1||p.ids[0]===first.ids[0])continue;
   const id=p.ids[0];
   if(!byOrder.has(id))byOrder.set(id,[]);
   byOrder.get(id).push(p);
  }
  const matches=[];
  for(const lines of byOrder.values()){
   if(orderBalance(lines)!==qty)continue;
   const active=lines.filter(p=>p.effectiveQty>0);
   if(!active.length||active.some(p=>claimed.has(p)||p.oaNote||demand.some(f=>differentDivision(p,sourceDivision(f)))))continue;
   matches.push(active);
   for(const p of active)uses.set(p,(uses.get(p)||0)+1);
  }
  if(matches.length)checks.set(g,matches);
 }
 for(const [g,matches] of checks){
  const uniqueMatch=matches.length===1&&matches[0].every(p=>uses.get(p)===1);
  // 待核实的候选或换号后无人认领的旧单，不能因此自动终止。旧单的其他有效需求仍单独核对。
  for(const p of uniqueMatch?g.candidates:matches.flat()){
   if(!pending.has(p))pending.set(p,new Set());
   for(const f of g.rows)if(f.qty>0)pending.get(p).add(f.sheet+'第'+f.row+'行');
  }
  if(!uniqueMatch)continue;
  g.verifyOrder=true;
  g.wrongFulfillmentPoIds=g.first.ids;
  g.matchMode='按OA备货号';
  g.candidates=matches[0];
 }
 return pending;
}
// 每个采购行只归属一个核对组。先锁定原单需求，再从净余量中分配原单缺料的需求。
// 先按四项分别汇总。存在多个采购主体时，每个主体独立分配，不把 OA 当作数量边界。
const dimensionKey=(r,supplier=r.canonical)=>key(r.division,r.channel,supplier,r.code);
function allocateBalances(work,purchase,byOrderCode,purchaseSubject){
 const pools=new Map(),used=new Set(),output=[],reserved=new Set(),retire=new Map();
 const poolFor=(r,supplier,subject)=>{
  const id=key(dimensionKey(r,supplier),subject);
  if(!pools.has(id))pools.set(id,{orders:new Map(),needs:[]});
  return pools.get(id);
 };
 const subjectKey=ids=>{
  const subject=purchaseSubject(ids);
  // 缺主体时至多合并同一原单的不同 OA，不凭历史比例跨单。
  return subject!=='待核实'?subject:ids.length===1?key('原单',ids[0]):'';
 };
 const eligible=p=>isOpenRow(p)&&p.effectiveQty>0&&!p.issues.length&&p.ids.length===1;
 const excluded=new Set(),available=new Map(),directDemand=new Set();
 for(const {rows} of work)for(const row of rows){
  if(row.qty>0&&!row.supplierWarning)for(const id of row.ids)directDemand.add(key(id,dimensionKey(row)));
 }
 for(const p of purchase)if(eligible(p)){
  const k=dimensionKey(p);
  if(!available.has(k))available.set(k,new Set());
  available.get(k).add(p.ids[0]);
 }
 for(const g of work){
  if(g.zeroDemand)continue;
  const f=g.first,supplier=f.supplierWarning?f.supplier:f.canonical;
  const possible=available.get(dimensionKey(f,supplier));
  // 无原单号时，只有唯一同组在途单可作为数量线索，不授权在该单上调增。
  const sole=possible?.size===1?[...possible][0]:'';
  const soleReference=sole&&f.ids.length>1&&f.ids.includes(sole)&&f.ids.every(id=>id===sole||!byOrderCode.has(key(id,f.code)));
  const ids=sole&&(!f.ids.length||soleReference)?[sole]:f.ids;
  const subject=subjectKey(ids);
  const direct=ids.flatMap(id=>byOrderCode.get(key(id,f.code))||[]);
  const original=direct.filter(p=>p.canonical===supplier);
  const isolated=purchaseSubject(ids)==='待核实';
  const historical=!f.ids.length&&(g.candidates.some(p=>!eligible(p))||!f.oaIds.length&&g.candidates.length);
  const uncertainOrder=isolated&&!f.supplierWarning&&(!original.some(eligible)||g.verifyOrder||g.wrongFulfillmentPoIds.length);
  const blocked=!subject||historical||uncertainOrder||(!transitChannel(f)&&f.channel!=='大合同')||
   f.orderAdjustment||f.supplierUnresolved||g.issues.length||
   g.rows.some(x=>x.qty===null||x.qty<0)||original.some(p=>p.issues.length||isOpenRow(p)&&p.blankQty&&!fullyReceived(p));
  if(blocked){
   for(const p of g.candidates)reserved.add(p);
   continue;
  }
  const same=original.filter(p=>eligible(p)&&dimensionKey(p)===dimensionKey(f,supplier));
  // 同一单的其他渠道不能混入本渠道；只有直接对应的不同归属时，保留原单供校准。
  const active=original.filter(eligible);
  const hasOwnDemand=active.some(p=>directDemand.has(key(p.ids[0],dimensionKey(p))));
  const closedMatch=original.some(p=>!eligible(p)&&p.oaIds.some(oa=>f.oaIds.includes(oa)));
  if(!same.length&&active.length&&(active.some(p=>!transitChannel(p))||!hasOwnDemand&&!closedMatch)){
   for(const p of g.candidates)reserved.add(p);
   continue;
  }
  const pool=poolFor(f,supplier,subject);
  if(f.supplierWarning)for(const p of direct.filter(eligible))retire.set(p,'供应商变更');
  for(const p of original.filter(eligible))if(same.length&&!same.includes(p))retire.set(p,'销售分渠道调整');
  pool.needs.push(g);
  excluded.add(g);
 }
 for(const p of purchase){
  if(!eligible(p)||reserved.has(p)||!transitChannel(p)&&p.channel!=='大合同')continue;
  const id=key(dimensionKey(p),subjectKey(p.ids)),pool=pools.get(id);
  if(!pool)continue;
  const po=p.ids[0];
  if(!pool.orders.has(po))pool.orders.set(po,{po,lines:[],left:0,rows:[],notes:[]});
  const b=pool.orders.get(po);
  b.lines.push(p);
  b.left=sum([b.left,p.effectiveQty]);
 }
 for(const pool of pools.values()){
  const balances=[...pool.orders.values()];
  const needs=[];
  for(const g of pool.needs){
   const own=g.first.ids.map(id=>pool.orders.get(id)).filter(Boolean);
   const qty=sum(g.rows.map(r=>r.qty));
   needs.push({g,own,qty,parts:new Map()});
  }
  const take=(n,b)=>{
   const qty=Math.min(n.qty,b.left);
   if(qty<=0)return;
   n.parts.set(b,sum([n.parts.get(b)||0,qty]));
   b.left=sum([b.left,-qty]);
   n.qty=sum([n.qty,-qty]);
  };
  // 一张原单的需求先于可由多张原单承接的需求。原单覆盖后才看其他订单的净余量。
  const sameOa=(n,b)=>b.lines.some(p=>p.oaIds.some(id=>n.g.first.oaIds.includes(id)));
  needs.sort((a,b)=>a.own.length-b.own.length);
  for(const n of needs)for(const b of [...n.own].sort((a,b)=>sameOa(n,b)-sameOa(n,a)))take(n,b);
  const pairs=[];
  for(const n of needs)if(n.qty>0)for(const b of balances){
   if(!b.left||b.lines.some(p=>p.bizClosed==='业务关闭'))continue;
   pairs.push({n,b,oa:sameOa(n,b),exact:b.left===n.qty,owner:b.lines.some(p=>p.owner&&p.owner===n.g.first.owner)});
  }
  pairs.sort((a,b)=>b.oa-a.oa||b.exact-a.exact||b.owner-a.owner);
  for(const {n,b} of pairs)take(n,b);
  for(const n of needs){
   const {g,own,parts}=n,first=g.first;
   // 缺口只允许加在原单；未使用的原单和已入完的行不是可调增行。
   if(n.qty&&own.length){
    const b=own.at(-1);
    parts.set(b,sum([parts.get(b)||0,n.qty]));
    n.qty=0;
   }
   // 不拆分本来就由同一组原单完整承接的多订单履约行。
   if(own.length>1&&parts.size===own.length&&own.every(b=>!b.left&&parts.get(b)===sum(b.lines.map(p=>p.qty)))&&
    !n.qty&&parts.size&&own.every(b=>parts.has(b))){
    output.push({...g,candidates:own.flatMap(b=>b.lines),allocated:true});
    for(const b of own)b.lines.forEach(p=>used.add(p));
    continue;
   }
   let rest=g.rows;
   for(const [b,amount] of parts){
    const next=[],direct=first.ids.includes(b.po);
    let left=amount;
    for(const row of rest){
     const qty=Math.min(row.qty,left);
     if(qty>0){
      const part=qty===row.qty?row:{...row,sourceQty:row.sourceQty??row.qty,qty};
      b.rows.push(row.supplierWarning?{...part,canonical:row.supplier,supplierWarning:''}:part);
      if(!direct)b.notes.push(row.sheet+'第'+row.row+'行，物料'+row.code+'，'+(row.ids.length?'保留原单'+row.rawOrder+'，追加':'补填')+'采购订单号 '+b.po+'（抵扣'+qty+'件）。');
      left=sum([left,-qty]);
     }
     if(row.qty>qty)next.push(qty?{...row,sourceQty:row.sourceQty??row.qty,qty:sum([row.qty,-qty])}:row);
     else if(row.qty===0)b.rows.push(row);
    }
    rest=next;
   }
   if(n.qty>0){
    // 已终止、入完或换供应商仍保留原行证据。跨单抵扣后的剩余需求不再参与二次选单。
    const original=first.ids.flatMap(id=>byOrderCode.get(key(id,first.code))||[]).filter(p=>p.canonical===first.canonical);
    if(first.supplierWarning){
     // 原供应商按尚未被使用的行终止，新供应商仅承担自身净缺口。
     const rows=rest.map(row=>({...row,canonical:row.supplier,previousSupplier:row.canonical,supplierWarning:''}));
     output.push({...g,first:rows[0],rows,candidates:[],allocated:true,wrongFulfillmentPoIds:[],matchMode:'仅履约'});
     continue;
    }
    const candidates=original.filter(p=>!eligible(p)&&(!transitChannel(p)||transitChannel(p)===transitChannel(first)));
    const refs=candidates.filter(p=>p.oaIds.some(id=>first.oaIds.includes(id)));
    if(refs.length&&!first.supplierWarning)candidates.splice(0,candidates.length,...refs);
    for(const p of candidates)used.add(p);
    output.push({...g,first:rest[0],rows:rest,candidates,allocated:true,wrongFulfillmentPoIds:[],matchMode:'按采购订单号'});
   }
  }
  for(const b of balances){
   if(!b.rows.length)continue;
   b.lines.forEach(p=>used.add(p));
   const rows=b.rows,first=rows[0],direct=rows.some(f=>f.ids.includes(b.po));
   const oaMatched=rows.every(f=>b.lines.some(p=>p.oaIds.some(id=>f.oaIds.includes(id))));
   const evidence=byOrderCode.get(key(b.po,first.code))||[];
   const refs=evidence.filter(p=>p.canonical===first.canonical&&!eligible(p)&&!p.issues.length&&
    p.oaIds.some(id=>rows.some(f=>f.oaIds.includes(id)))&&transitChannel(p)===transitChannel(first));
   output.push({first,rows,allocated:true,matchMode:direct?'按采购订单号':oaMatched?'按OA备货号':'按核心维度',candidates:[...b.lines,...refs],
    wrongFulfillmentPoIds:[],issues:[],softNotes:unique(rows.flatMap(f=>f.softNotes)),balanceNotes:b.notes.length?b.notes:undefined});
  }
 }
 // 同单异渠道、换供应商有明确取消依据；其余无履约来源的采购单只查漏。
 for(const [p,reason] of retire)if(!used.has(p)&&!reserved.has(p))p.retireReason=reason;
 return [...work.filter(g=>!excluded.has(g)),...output];
}
function build({purchase,fulfillment,directory=null,product=null,roster=null,channels=null,decisions={},channelDecisions={}}){
 const p=parse(purchase,'po').rows,{rows:f,problems}=parse(fulfillment,'fulfillment');
 const catalog=supplierDirectory(directory);
 const productDim=ensureDimension(product,'product');
 const rosterDim=ensureDimension(roster,'roster');
 const channelsDim=ensureDimension(channels,'channels');
 // Keep the full company identity as the key: shared short names must not merge companies, except explicit business-equivalent alias groups (e.g. 广州足步 ↔ 足步).
 const aliasGroupMembers=SUPPLIER_ALIAS_GROUPS.map(group=>{
  const shorts=new Set(group.map(norm));
  const members=new Set(shorts);
  for(const s of shorts){
   const dirSet=catalog.short.get(s);
   if(dirSet)for(const fullName of dirSet)members.add(fullName);
  }
  for(const row of [...p,...f]){
   const rawN=norm(row.rawSupplier),curN=norm(row.supplier);
   if(shorts.has(rawN)||shorts.has(curN)||[...shorts].some(s=>rawN.includes(s)||curN.includes(s))){
    const id=catalog.identity(row.supplier)||curN;
    if(id)members.add(id);
    if(rawN)members.add(rawN);
   }
  }
  return {shorts,members};
 });
 const findAliasGroup=(...values)=>{
  const normed=values.map(v=>norm(v)).filter(Boolean);
  return aliasGroupMembers.find(g=>normed.some(v=>g.members.has(v)))||null;
 };
 for(const row of [...p,...f]){
  let name=catalog.identity(row.supplier);
  if(!name){
   const base=supplierBaseName(row.rawSupplier);
   if(base&&base!==row.supplier)name=catalog.identity(base);
  }
  if(!name){
   const g=findAliasGroup(row.supplier,row.rawSupplier);
   if(g){
    const dirMatches=unique([...g.shorts].flatMap(s=>[...(catalog.short.get(s)||[])]));
    if(dirMatches.length===1)name=dirMatches[0];
   }
  }
  if(name){row.supplier=name;row.directoryMatched=true;}
 }
 for(const g of aliasGroupMembers){
  for(const row of [...p,...f]){
   if(g.members.has(norm(row.rawSupplier))||g.members.has(norm(row.supplier))){
    if(row.supplier)g.members.add(row.supplier);
   }
  }
 }
 const suppliers=new Map();for(const row of p)if(row.supplier&&!suppliers.has(row.supplier))suppliers.set(row.supplier,row.rawSupplier);
 const display=(supplier,fallback)=>catalog.display(supplier,fallback||'（供应商为空）');
 const byOrderCode=new Map(),byOaCode=new Map(),rowsByOrder=new Map();
 for(const row of p){
  for(const id of row.ids){
   if(!rowsByOrder.has(id))rowsByOrder.set(id,[]);
   row.orderLine=rowsByOrder.get(id).push(row);
   const k=key(id,row.code);if(!byOrderCode.has(k))byOrderCode.set(k,[]);byOrderCode.get(k).push(row);
  }
  for(const oa of row.oaIds){const k=key(oa,row.code);if(!byOaCode.has(k))byOaCode.set(k,[]);byOaCode.get(k).push(row);}
 }
 // 按结果实际展示的单号顺序分行。去重仅限同一张单，空项占位，避免把下一张单的订单信息提前。
 const infoByOrder=new Map(),orgByOrder=new Map();
 for(const [id,rows] of rowsByOrder){
  const lines=rows.filter(row=>row.ids.length===1);
  const orgs=unique(lines.map(x=>x.purchaseOrg).filter(cleanCode));
  if(orgs.length===1)orgByOrder.set(id,orgs[0]);
  infoByOrder.set(id,{
   creator:unique(lines.map(x=>x.creator)).join('、'),
   purchaseDate:unique(lines.map(x=>x.purchaseDate)).join('、')
  });
 }
 // 只引用原单所属的采购组织。多单中任一单缺失或主体不一致时不推断。
 const purchaseSubject=ids=>{
  const org=orgByOrder.get(ids[0]);
  return org&&ids.every(id=>orgByOrder.get(id)===org)?org:'待核实';
 };
 // 核实旧单号时，其他主体的余量不能替代原单或阻止原主体补单。
 const differentSubject=(original,other)=>{
  const org=purchaseSubject(original);
  return org!=='待核实'&&purchaseSubject(other)!==org;
 };
 const orderInfoColumns=ids=>['creator','purchaseDate'].map(field=>{
  const values=ids.map(id=>infoByOrder.get(id)?.[field]||'');
  return values.some(Boolean)?values.join('\n'):'';
 });
 const aliasesMap=new Map(),choices=[];
 for(const supplier of unique(f.map(r=>r.supplier))){
  if(!supplier)continue;
  const source=f.filter(r=>r.supplier===supplier);
  const orderEvidence=unique(source.flatMap(r=>r.ids.flatMap(id=>(byOrderCode.get(key(id,r.code))||[]).map(x=>x.supplier))));
  const oaEvidence=unique(source.flatMap(r=>r.oaIds.flatMap(oa=>(byOaCode.get(key(oa,r.code))||[]).map(x=>x.supplier))));
  const evidence=orderEvidence.length?orderEvidence:oaEvidence;
  const contains=[...suppliers.keys()].filter(n=>n.includes(supplier));
  const candidates=unique([...evidence,...contains]);let canonical='',basis='';
  if(decisions[supplier]&&suppliers.has(decisions[supplier])){canonical=decisions[supplier];basis='人工确认供应商';}
  else if(source.some(r=>r.directoryMatched)){canonical=supplier;basis='供应商名录：全称与简称对应';}
  else if(suppliers.has(supplier)){canonical=supplier;basis='供应商名称一致';}
  else if(orderEvidence.length===1){canonical=orderEvidence[0];basis='单据编号＋物料编码唯一对应供应商';}
  else if(!orderEvidence.length&&oaEvidence.length===1){canonical=oaEvidence[0];basis='OA备货流程号＋物料编码唯一对应供应商';}
  else if(!evidence.length&&contains.length===1){canonical=contains[0];basis='简称唯一包含于采购供应商全称';}
  else if(!candidates.length){canonical=supplier;basis='以订单履约表供应商为基准（金蝶暂无该供应商）';}
  aliasesMap.set(supplier,{canonical,basis,candidates,evidence});
 }
 const isSupplierRelated=(row,poSup,aliasGroup)=>{
  if(!poSup)return false;
  if(aliasGroup&&aliasGroup.members.has(poSup))return true;
  const rawN=norm(row.rawSupplier),base=supplierBaseName(row.rawSupplier),brackets=supplierBracketTokens(row.rawSupplier);
  const dirSet=catalog.short.get(row.supplier)||catalog.short.get(rawN)||catalog.short.get(base);
  if(dirSet?.has(poSup))return true;
  if(rawN&&(poSup.includes(rawN)||rawN.includes(poSup)))return true;
  if(base&&base.length>=2&&(poSup.includes(base)||base.includes(poSup)))return true;
  if(brackets.some(t=>t.length>=2&&poSup.includes(t)))return true;
  return false;
 };
 const unresolvedBySupplier=new Map();
 for(const r of f){
  const a=aliasesMap.get(r.supplier);
  let canonical=a?.canonical||'',basis=a?.basis||'';
  const aliasGroup=findAliasGroup(r.supplier,r.rawSupplier);
  // If row belongs to an explicit alias group (e.g. 广州足步 ↔ 足步, 耐心（千喜） ↔ 浙江耐心医疗器械有限公司), align per row to the exact Kingdee supplier on that PO/OA even when directory mapped to a sibling entity.
  if(aliasGroup&&r.code){
   const rowOrderSups=unique(r.ids.flatMap(id=>(byOrderCode.get(key(id,r.code))||[]).map(x=>x.supplier))).filter(s=>aliasGroup.members.has(s));
   const rowOaSups=!rowOrderSups.length?unique(r.oaIds.flatMap(oa=>(byOaCode.get(key(oa,r.code))||[]).map(x=>x.supplier))).filter(s=>aliasGroup.members.has(s)):[];
   if(rowOrderSups.length===1){canonical=rowOrderSups[0];basis='同供应商别名按单据编号精确对应金蝶供应商';}
   else if(rowOaSups.length===1){canonical=rowOaSups[0];basis='同供应商别名按OA备货流程号精确对应金蝶供应商';}
   else if(!canonical){
    const groupPoSups=[...suppliers.keys()].filter(s=>aliasGroup.members.has(s));
    if(groupPoSups.length===1){canonical=groupPoSups[0];basis='同供应商别名对应唯一金蝶供应商';}
   }
  }
  // When one short name maps to multiple full supplier names (e.g. two legal entities sharing one short name), resolve accurately per row by its own PO/OA + material code.
  if(!canonical&&r.supplier&&r.code){
   const dirCandidates=catalog.short.get(r.supplier)||catalog.short.get(supplierBaseName(r.rawSupplier));
   const filterAllowed=list=>dirCandidates?.size?list.filter(s=>dirCandidates.has(s)):list;
   const rowOrderSups=filterAllowed(unique(r.ids.flatMap(id=>(byOrderCode.get(key(id,r.code))||[]).map(x=>x.supplier))));
   const rowOaSups=!rowOrderSups.length?filterAllowed(unique(r.oaIds.flatMap(oa=>(byOaCode.get(key(oa,r.code))||[]).map(x=>x.supplier)))):[];
   if(rowOrderSups.length===1){canonical=rowOrderSups[0];basis='单据编号＋物料编码逐行精确对应供应商全称';}
   else if(rowOaSups.length===1){canonical=rowOaSups[0];basis='OA备货流程号＋物料编码逐行精确对应供应商全称';}
  }
  // Universal PO-anchored fallback: when fulfillment specifies an exact PO + material code that uniquely exists in Kingdee under a single supplier, match it so Kingdee data is never lost due to short-name / bracket / directory discrepancies.
  if(r.ids.length&&r.code){
   const directPoRows=r.ids.flatMap(id=>byOrderCode.get(key(id,r.code))||[]);
   const hasCanonicalHit=canonical&&directPoRows.some(x=>x.supplier===canonical);
   if(!hasCanonicalHit&&directPoRows.length){
    const directSups=unique(directPoRows.map(x=>x.supplier));
    if(directSups.length===1){
     const targetSup=directSups[0];
     const related=isSupplierRelated(r,targetSup,aliasGroup);
     canonical=targetSup;
     basis=related?'采购订单号＋物料编码精确对应金蝶供应商':'按采购订单号＋物料编码匹配金蝶单据（已保留金蝶供应商全称）';
    }
   }
  }
  // A unique PO or OA can identify the order without proving the two names are aliases.
  if(canonical&&r.rawSupplier&&canonical!==r.supplier&&canonical!==decisions[r.supplier]&&!isSupplierRelated(r,canonical,aliasGroup)){
   r.supplierWarning=`供应商名称差异（金蝶：${suppliers.get(canonical)||canonical}；履约：${r.rawSupplier}，请核对）`;
  }
  r.canonical=canonical||r.supplier;
  r.basis=basis;
  r.supplierUnresolved=Boolean(!canonical&&r.supplier);
  if(r.supplierUnresolved&&(r.qty!==0||r.issues.length)){
   r.softNotes.push('供应商对应关系待确认');
   if(!unresolvedBySupplier.has(r.supplier))unresolvedBySupplier.set(r.supplier,[]);
   unresolvedBySupplier.get(r.supplier).push(r);
  }
 }
 for(const [supplier,unresolvedRows] of unresolvedBySupplier){
  const a=aliasesMap.get(supplier);
  const candidates=a?.candidates||[];
  const evidence=a?.evidence||[];
  choices.push({supplier,label:unresolvedRows[0].rawSupplier,candidates:candidates.map(n=>({value:n,label:suppliers.get(n),sources:unique(p.filter(r=>r.supplier===n&&unresolvedRows.some(s=>s.code===r.code&&(s.ids.some(id=>r.ids.includes(id))||s.oaIds.some(oa=>r.oaIds.includes(oa))))).map(r=>r.source))})),sources:unresolvedRows.map(r=>r.source),reason:evidence.length>1?'同单号／OA号与物料对应多个供应商':'没有唯一供应商对应关系'});
 }
 for(const r of p){r.canonical=r.supplier;r.basis=r.directoryMatched?'供应商名录：全称与简称对应':'';}

 const dimNoteCounts=new Map();
 const noteDim=(category,text)=>{if(!text)return;const k=category+'：'+text;dimNoteCounts.set(k,(dimNoteCounts.get(k)||0)+1);};
 for(const row of [...p,...f]){
  if(isGlobalInvestOwner(row.owner)){
   row.division=GLOBAL_INVEST_DIV;
   row.channel=GLOBAL_INVEST_DIV;
   row.ownerBasis='全球招商事业部运营→'+GLOBAL_INVEST_DIV;
  }else{
   const ownerRes=D.resolveOwner({
    owner:row.owner,division:row.rawDivision,channel:row.rawChannel,
    roster:rosterDim,channels:channelsDim,fallbackChannelToDivision:row.kind==='po'
   });
   row.division=isDmeBu(ownerRes.division)?GLOBAL_INVEST_DIV:ownerRes.division;
   row.channel=isDmeBu(ownerRes.channel)?GLOBAL_INVEST_DIV:ownerRes.channel;
   if(row.division===GLOBAL_INVEST_DIV&&!row.channel)row.channel=GLOBAL_INVEST_DIV;
   row.ownerBasis=ownerRes.basis;
   row.ownerNote=ownerRes.note;
  }
  const prodRes=D.resolveProduct(row.code,{productLine:row.rawProductLine,series:row.rawSeries,product:productDim});
  row.productLine=prodRes.productLine;row.series=prodRes.series;
  if(!row.sku&&prodRes.sku)row.sku=prodRes.sku;
  if(!row.name&&prodRes.itemName)row.name=prodRes.itemName;
  if(prodRes.basis)row.dimBasis.push(prodRes.basis);
  if(prodRes.note){row.dimNotes.push(prodRes.note);noteDim('商品维度',prodRes.note);}
 }

 const {channelChoices,subjectHints}=Routes.prepare({p,f,rosterDim,channelsDim,channelDecisions,rowsByOrder});
 for(const row of [...p,...f]){
  if(row.ownerBasis)row.dimBasis.push(row.ownerBasis);
  if(row.ownerNote){row.dimNotes.push(row.ownerNote);noteDim(row.kind==='po'?'采购归属':'履约归属',row.ownerNote);}
 }
 if(channelChoices.length)return {canExport:false,channelChoices,subjectHints,choices,purchaseRows:p,fulfillmentRows:f,summary:[],detail:[],orderDetail:[],records:[],summaryRecords:[],directoryWarnings:catalog.warnings,dimensionWarnings:problems};
 const isBigContractChannel=row=>norm(row?.channel)==='大合同'||norm(row?.rawChannel)==='大合同';
 const invalidFulfillmentQty=row=>row.qty===null||row.qty<0;
 // Group fulfillment rows by primary key: 采购订单号 first, then OA备货流程号.
 const fGroups=new Map();
 for(const r of f){
  let matchMode=r.issues.length?(isBigContractChannel(r)?'策备订单':'信息异常'):'仅履约',gk=r.id;
  // Keep invalid quantities attached to their order so that it cannot become a false 仅采购.
  if(r.canonical&&r.code&&(!r.issues.length||invalidFulfillmentQty(r))&&!r.supplierUnresolved){
   if(r.ids.length){
    matchMode='按采购订单号';
    const missing=r.ids.every(id=>!byOrderCode.has(key(id,r.code)));
    gk=key('po',r.canonical,r.code,r.ids,r.oaIds,missing?sourceDivision(r):'');
   }
   else if(r.oaIds.length){matchMode='按OA备货号';gk=key('oa',r.canonical,r.code,r.oaIds);}
   else{matchMode='仅履约';gk=key(r.orderAdjustment?'订单调整':'no-id-oa',r.division,r.channel,r.canonical,r.code);}
  }
  gk=key(gk,r.division,r.channel,r.supplierWarning?r.supplier:'',r.qty===0);
  if(!fGroups.has(gk))fGroups.set(gk,{matchMode,rows:[]});
  fGroups.get(gk).rows.push(r);
 }
 let work=[...fGroups.values()].map(({matchMode,rows})=>{
  const first=rows[0];
  let candidates=[];
  if(matchMode==='按采购订单号')candidates=unique(first.ids.flatMap(id=>{
   const lines=(byOrderCode.get(key(id,first.code))||[]).filter(x=>x.canonical===first.canonical);
   const byOa=lines.filter(x=>first.oaIds.length?x.oaIds.some(oa=>first.oaIds.includes(oa)):!x.oaIds.length);
   if(first.oaIds.length===1){
    const exact=byOa.filter(x=>x.oaIds.length===1);
    if(exact.length)return exact;
   }
   // A single mismatched/missing OA still needs the original PO for OA calibration.
   return byOa.length?byOa:lines;
  }));
  else if(matchMode==='按OA备货号')candidates=unique(first.oaIds.flatMap(oa=>(byOaCode.get(key(oa,first.code))||[]).filter(x=>x.canonical===first.canonical)));
  return {matchMode,rows,first,candidates,zeroDemand:rows.every(r=>r.qty===0),wrongFulfillmentPoIds:[],issues:unique(rows.flatMap(r=>r.issues)),softNotes:unique(rows.flatMap(r=>r.softNotes||[]))};
 });
 // 只排除明确为零的需求。空白、异常数量仍需保护关联采购行，不能据此调单。
 const demandGroups=work.filter(g=>!g.zeroDemand);
 // Fallback by OA + supplier + material when fulfillment PO number has a typo/mismatch (e.g. CGDD014999 vs CGDD014998) and the same-OA Kingdee PO is unclaimed.
 const directPoClaimedIds=new Set(demandGroups.filter(g=>g.matchMode==='按采购订单号').flatMap(g=>g.candidates.map(r=>r.id)));
 for(const g of work){
  if(g.matchMode!=='按采购订单号'||g.candidates.length||!g.first.oaIds.length)continue;
  const division=sourceDivision(g.first),route=demandRoute(g.rows);
  const sameItem=unique(g.first.oaIds.flatMap(oa=>(byOaCode.get(key(oa,g.first.code))||[]).filter(x=>x.canonical===g.first.canonical)));
  const compatible=sameItem.filter(x=>!differentSubject(g.first.ids,x.ids)&&!differentDivision(x,division)&&!differentRoute(x,route));
  g.foreignCandidate=compatible.length!==sameItem.length;
  g.oaHits=unique(compatible.flatMap(x=>x.ids));
  const oaFallback=compatible.filter(x=>!directPoClaimedIds.has(x.id));
  if(oaFallback.length){
   // 纠正单号不能绕过调增所需的同主体、同渠道校验。
   if(g.first.ids.some(id=>rowsByOrder.has(id))&&g.rows.every(f=>!invalidFulfillmentQty(f))){
    const balance=orderBalance(oaFallback.filter(isOpenRow));
    if(balance>0&&balance<sum(g.rows.map(f=>f.qty))&&
       (purchaseSubject(g.first.ids)==='待核实'||!route||oaFallback.some(p=>p.effectiveQty>0&&transitChannel(p)!==route)))continue;
   }
   g.wrongFulfillmentPoIds=[...g.first.ids];
   g.candidates=oaFallback;
   g.matchMode='按OA备货号';
  }
 }
 // Fallback by core dimension (事业部 + 销售分渠道 + 供应商 + 物料编码) for historical rows that have neither PO nor standard OA on both sides (e.g. 邢芳芳 历史订单 1007010382 / 1007010384).
 const claimedBeforeDim=new Set(demandGroups.flatMap(g=>g.candidates.map(r=>r.id)));
 const byNoOaDim=new Map();
 for(const row of p){
  if(claimedBeforeDim.has(row.id)||!isOpenRow(row)||row.oaIds.length||row.issues.length||!row.canonical||!row.code)continue;
  const dk=key(row.division,row.channel,row.canonical,row.code);
  if(!byNoOaDim.has(dk))byNoOaDim.set(dk,[]);
  byNoOaDim.get(dk).push(row);
 }
 for(const g of work){
  if(g.matchMode!=='仅履约'||g.candidates.length)continue;
  const f0=g.first;
  // “订单调整”是独立的新增需求，不能用同维度的无 OA 旧单抵消。
  if(f0.orderAdjustment||!f0.canonical||!f0.code||f0.supplierUnresolved||f0.ids.length||f0.oaIds.length)continue;
  const dimHits=byNoOaDim.get(key(f0.division,f0.channel,f0.canonical,f0.code))||[];
  if(dimHits.length){
   g.candidates=dimHits;
   g.matchMode='按核心维度';
   g.softNotes=g.softNotes.filter(n=>!/采购订单号与OA备货流程号均为空|OA备货流程号无标准编号/.test(n));
  }
 }
 matchOrderTotals(demandGroups,byOrderCode);
 const pendingOrders=matchOtherOrderBalances(demandGroups,byOaCode);
 work=allocateBalances(work,p,byOrderCode,purchaseSubject);
 const claims=new Map(),zeroRefs=new Map();
 for(const g of work)for(const r of g.candidates){
  const index=g.zeroDemand?zeroRefs:claims;
  index.set(r.id,(index.get(r.id)||0)+1);
 }
 // 同一金蝶行被多条零需求引用时，只有一组计入余量。其余仅保留原表。
 const zeroOwner=new Map();
 for(const g of work)if(g.zeroDemand)for(const r of g.candidates)if(!zeroOwner.has(r))zeroOwner.set(r,g);
 // OA 用于提示，不分割同一维度的实物量。来源有误时不按等量免检。
 const totals=new Map();
 for(const row of [...p,...f]){
  if(!row.canonical||!row.code||row.supplierUnresolved||row.orderAdjustment||row.qty===0&&row.kind==='fulfillment')continue;
  const k=dimensionKey(row,row.supplierWarning?row.supplier:row.canonical);
  if(!totals.has(k))totals.set(k,{po:[],fulfillment:[],poOa:new Set(),fulfillmentOa:new Set()});
  const t=totals.get(k);
  if(row.issues.length)t.invalid=true;
  if(row.kind==='po'&&!isOpenRow(row))continue;
  t[row.kind].push(row.effectiveQty||0);
  if(row.effectiveQty>0)for(const oa of row.oaIds)t[row.kind+'Oa'].add(oa);
 }
 for(const t of totals.values())t.pass=!t.invalid&&sum(t.fulfillment)>0&&sum(t.po)===sum(t.fulfillment)&&[...t.poOa].some(id=>t.fulfillmentOa.has(id));
 const crossedOrders=findCrossedOrders(work.filter(g=>!g.zeroDemand),claims);

 const records=[],settledIds=[];
 const aggregate=(rows,field='effectiveQty')=>rows.length&&rows.every(r=>r[field]!==null)?sum(rows.map(r=>r[field])):null;
 const pushRecord=({status,planKind,matchMode,prs,quantityPrs=prs,frs,pqty,fqty,difference,orderQtySum,receivedQtySum,targetRemaining,perOrder,perOrderFulfillment,orderTargets,poCal,oaCal,action,fulfillmentAction,extraBasis='',missingItemIds=[]})=>{
  const first=frs[0]||prs[0],all=[...frs,...prs];
  const supplier=first.canonical||first.supplier||'';
  const supplierName=display(supplier,suppliers.get(supplier)||first.rawSupplier);
  const finalStatus=status==='数量差异'&&!first.orderAdjustment&&isOutsourceSupplier(supplier,supplierName,...all.map(x=>x.rawSupplier),...all.map(x=>x.supplier))?'委外订单':status;
  const merchandiser=formatMerchandiser(frs,fqty,pqty);
  const division=unique((frs.length?frs:prs).map(x=>x.division)).join('、')||unique(all.map(x=>x.division)).join('、');
  const channel=unique((frs.length?frs:prs).map(x=>x.channel)).join('、')||unique(all.map(x=>x.channel)).join('、');
  const owner=formatOwners((frs.length?frs:prs).map(x=>x.owner))||formatOwners(all.map(x=>x.owner));
  const productLine=unique(all.map(x=>x.productLine)).join('、');
  const series=unique(all.map(x=>x.series)).join('、');
  const code=unique(all.map(x=>x.code)).join('、');
  const sku=unique(all.map(x=>x.sku)).join('、');
  const name=unique(all.map(x=>x.name)).join('、');
  const adjustmentNotes=frs.filter(x=>x.orderAdjustment).map(x=>norm(x.rawOrder)==='订单调整'?'采购订单号和OA备货流程号均为订单调整':'采购订单号注明「差异，需要新增采购订单」');
  const basis=unique([matchMode,...adjustmentNotes,extraBasis,...all.map(x=>x.basis),...all.flatMap(x=>x.dimBasis),...all.flatMap(x=>x.dimNotes)]).join('；');
  // 先回显履约单号。原单无此物料且确认需要新建时，仅清空结果列。
  const openPoIds=unique(prs.filter(x=>!isClosedRow(x)).flatMap(x=>x.ids));
  const fulfillmentPoIds=unique(frs.flatMap(x=>x.ids));
  const displayPoIds=openPoIds.length?openPoIds:fulfillmentPoIds;
  records.push({
   status:finalStatus,planKind,matchMode,merchandiser,division,channel,owner,supplier,supplierName,productLine,series,code,sku,name,
   purchase:prs,quantityPrs,fulfillment:frs,
   orderQtySum,receivedQtySum,pqty,fqty,difference,targetRemaining,perOrder,perOrderFulfillment,orderTargets,
   stateDist:stateDistribution(prs),
   poIds:openPoIds,
   displayPoIds,missingItemIds,
   poOaIds:oaCal.pOa,
   fOaIds:oaCal.fOa,
   oaIds:unique([...oaCal.pOa,...oaCal.fOa]),
   poCal,oaCal,
   needsCalibration:planKind==='双零免调'?false:Boolean(poCal.needsCheck||oaCal.needsCheck||fulfillmentAction),
   rawFulfillmentOrders:unique(frs.map(x=>x.rawOrder)),
   basis,action,fulfillmentAction
  });
 };

 const isEffectiveOverlapRow=r=>isOpenRow(r)&&!r.blankQty&&r.effectiveQty>0;
 for(const g of work){
  const {matchMode,rows,first,candidates}=g,dataIssues=[...g.issues],bizNotes=[...g.softNotes];
  // 所有匹配方式均未找到金蝶明细且整组明确为零，按已结案处理，原表仍计入覆盖数。
  if(!candidates.length&&g.zeroDemand&&!dataIssues.length){
   for(const row of rows)settledIds.push(row.id);
   continue;
  }
  // 零需求可引用单号、核对 OA，但不能占用共用采购行。独立订单仍与零需求比较余量。
  const quantityPrs=g.zeroDemand?candidates.filter(r=>!isEffectiveOverlapRow(r)||(!claims.has(r.id)&&zeroOwner.get(r)===g)):candidates;
  const referenceOnly=quantityPrs.length<candidates.length&&!quantityPrs.some(isEffectiveOverlapRow);
  const overlap=!g.zeroDemand&&candidates.some(r=>isEffectiveOverlapRow(r)&&claims.get(r.id)>1);
  const fq=g.zeroDemand?0:rows.some(invalidFulfillmentQty)?null:aggregate(rows,'qty');
  if(overlap)bizNotes.push(OVERLAP_NOTE);
  const missingItemIds=fq>0&&!g.balanceNotes&&!crossedOrders.has(g)?first.ids.filter(id=>(rowsByOrder.has(id)||g.foreignCandidate&&!candidates.length)&&!byOrderCode.has(key(id,first.code))):[];
  const missingPoIds=matchMode==='按采购订单号'&&candidates.length?first.ids.filter(id=>!rowsByOrder.has(id)):[];
  if(missingPoIds.length)bizNotes.push('金蝶未查到采购订单号：'+missingPoIds.join('、'));
  let extraHint='',oaHits=[];
  if(!g.allocated&&!candidates.length&&matchMode==='按采购订单号'){
   if(first.ids.some(id=>(byOrderCode.get(key(id,first.code))||[]).length))bizNotes.push('同采购订单号、物料的供应商不一致，请核实双方供应商');
   else{
    oaHits=g.oaHits||[];
    if(oaHits.length)extraHint='同OA备货流程号在金蝶查到单据：'+oaHits.join('、')+'（请核对履约采购订单号是否填写有误）';
   }
  }
  if(!candidates.length&&matchMode==='按OA备货号'&&first.oaIds.some(oa=>(byOaCode.get(key(oa,first.code))||[]).length))bizNotes.push('同OA备货流程号、物料的供应商不一致，请核实双方供应商');
  for(const r of candidates)if(!isClosedRow(r)||r.issues.some(m=>/关闭状态|业务关闭|业务终止|单据编号|供应商|物料编码/.test(m)))dataIssues.push(...r.issues);
  const openPrs=quantityPrs.filter(isOpenRow),closedPrs=quantityPrs.filter(isClosedRow);
  const numericOpenPrs=openPrs.filter(r=>!r.blankQty),blankOpenPrs=openPrs.filter(r=>r.blankQty);
  const allBlankOpen=openPrs.length>0&&numericOpenPrs.length===0;
  const pq=overlap||referenceOnly||allBlankOpen?null:numericOpenPrs.length?aggregate(numericOpenPrs,'effectiveQty'):(closedPrs.length?0:null);
  const qtySource=openPrs.length?openPrs:quantityPrs;
  const orderQtySum=overlap||referenceOnly?null:sumOptional(qtySource,'orderQty');
  const receivedQtySum=overlap||referenceOnly?null:sumOptional(qtySource,'receivedQty');
  const allowSharedOa=(matchMode==='按采购订单号'||g.verifyOrder)&&!overlap&&!missingPoIds.length;
  const poCal=calibratePoOrders(candidates,rows),oaCal=calibrateOa(candidates,rows,allowSharedOa,g.matchedOrderTotal);

  const groupPass=totals.get(dimensionKey(first))?.pass;
  if(fq>0&&!dataIssues.length&&(groupPass||fq===pq&&oaCal.pOa.some(id=>oaCal.fOa.includes(id)))){
   Object.assign(oaCal,{category:'OA号一致',text:'OA号一致',needsCheck:false,conflicts:[],missingOrders:null,passed:true});
  }
  const dimPrs=openPrs.length?openPrs:candidates;
  // 仅归属核对排除明确零未交付的履约行，保留原始来源、OA 核对及数量异常。
  const dimFrs=rows.filter(x=>x.qty!==0);
  const poDivs=unique(dimPrs.map(x=>x.division)).sort(),fuDivs=unique(dimFrs.map(x=>x.division)).sort();
  const poChs=unique(dimPrs.map(x=>x.channel)).sort(),fuChs=unique(dimFrs.map(x=>x.channel)).sort();
  const divMismatch=dimPrs.length>0&&poDivs.length>0&&fuDivs.length>0&&poDivs.join('、')!==fuDivs.join('、');
  const chMismatch=dimPrs.length>0&&poChs.length>0&&fuChs.length>0&&poChs.join('、')!==fuChs.join('、');
  if(!oaCal.passed&&allowSharedOa&&fq>0&&fq===pq&&!dataIssues.length&&!divMismatch&&!chMismatch&&!rows.some(x=>x.supplierWarning||x.oaNote)){
   checkSlashOa(oaCal,candidates,fq);
  }
  if(divMismatch)bizNotes.push(`事业部不一致（金蝶：${poDivs.join('、')}；履约：${fuDivs.join('、')}）`);
  if(chMismatch)bizNotes.push('销售分渠道不一致（金蝶：'+poChs.join('、')+'；履约：'+fuChs.join('、')+'），将'+unique(dimPrs.flatMap(x=>x.ids)).join('、')+'的物料'+first.code+'按履约调整至'+fuChs.join('、')+'（'+fq+'件）');

  const crossedWith=crossedOrders.get(g)?.rows;
  const hasWrongPo=g.wrongFulfillmentPoIds.length>0&&!crossedWith;
  const zeroDiffStatus=hasWrongPo?'单号有误':(oaCal.needsCheck?'OA号不一致':'一致');
  const bothZero=!dataIssues.length&&!overlap&&candidates.length>0&&pq===0&&fq===0&&!hasWrongPo;
  const isReserveOrder=[...rows,...candidates].some(isBigContractChannel);
  let planKind,status,difference=null;
  if(dataIssues.length){
   planKind=isReserveOrder?'策备订单':'信息异常';
   status=planKind;
  }else if(bothZero){
   // Both Kingdee remaining qty and fulfillment undelivered qty are 0 => no adjustment needed on either side.
   planKind='双零免调';status='一致';difference=0;
  }else if(referenceOnly){
   planKind='零需求引用';status='一致';
  }else if(overlap){
   planKind='重叠';status='数量差异';
  }else if(!candidates.length){
   planKind='仅履约';status='数量差异';difference=fq;
  }else if(fq>0&&openPrs.length&&openPrs.every(fullyReceived)){
   // 未关闭的已入库物料也不能再与其他物料合并调单。保留原数量及差额口径。
   planKind='已入库补单';status='数量差异';difference=fq;
  }else if(allBlankOpen){
   if(fq===0){planKind='一致';difference=0;status=zeroDiffStatus;}
   else{planKind='剩余入库空';status='数量差异';difference=null;}
  }else if(!openPrs.length&&closedPrs.length){
   difference=fq===0?0:fq;
   if(fq===0){planKind='一致';status=zeroDiffStatus;}
   else{planKind='已关闭补单';status='数量差异';}
  }else{
   difference=sum([fq,-pq]);
   if(difference===0){planKind=crossedWith?'采购订单号交叉':'一致';status=zeroDiffStatus;}
   else{planKind='数量差异';status='数量差异';}
  }
  const effectiveMatchMode=planKind==='仅履约'?'仅履约':(planKind==='策备订单'?'策备订单':(planKind==='信息异常'&&matchMode==='信息异常'?'信息异常':matchMode));
  // 同单同物料可能同时有新旧供应商的履约行。原单只承接原供应商需求，报表仍保留双方原数及差额。
  const moveSupplier=candidates.length&&!overlap&&!dataIssues.length&&fq>0&&rows.some(x=>x.supplierWarning&&x.qty>0);
  const retained=moveSupplier?rows.filter(x=>!x.supplierWarning):rows;
  const retainedQty=moveSupplier?sum(retained.map(x=>x.qty)):fq;
  const retainedDiff=moveSupplier&&pq!==null?sum([retainedQty,-pq]):difference;
  let kind=planKind;
  if(moveSupplier){
   if(!retainedQty)kind='供应商变更';
   else if(pq>0)kind=retainedDiff===0?'一致':'数量差异';
   planKind='供应商变更';
  }
  const plan=buildPerOrderPlan({planKind:kind,matchMode:effectiveMatchMode,code:first.code,fqty:retainedQty,pqty:pq,diff:retainedDiff,purchase:referenceOnly?candidates:quantityPrs,fulfillment:retained,issues:dataIssues,bizNotes,missingPoIds,missingItemIds,wrongFulfillmentPoIds:g.wrongFulfillmentPoIds,verifyOrder:g.verifyOrder,crossedWith,extraHint,oaHits,poCal,oaCal});
  if(first.previousSupplier){
   plan.action='供应商名称差异（金蝶：'+(suppliers.get(first.previousSupplier)||first.previousSupplier)+'；履约：'+first.rawSupplier+'），向'+first.rawSupplier+'新建采购订单，'+first.channel+'，物料'+first.code+'按履约未交付数量'+fq+'件。';
  }
  if(g.allocated&&planKind==='仅履约'&&missingItemIds.length){
   plan.fulfillmentAction='原单'+missingItemIds.join('、')+'中未找到物料编码'+first.code+'，请核实采购订单号和物料编码。\n'+plan.fulfillmentAction;
  }
  if(g.balanceNotes){
   // 一个需求拆至多张单时，以实际分配的行号和件数替代旧的整笔单号建议。
   plan.fulfillmentAction=unique(g.balanceNotes).join('\n');
   plan.perOrderFulfillment.clear();
  }
  const hasBlankOrder=blankOpenPrs.length>0;
  pushRecord({status,planKind,matchMode:effectiveMatchMode,prs:candidates,quantityPrs,frs:rows,pqty:pq,fqty:fq,difference,orderQtySum,receivedQtySum,targetRemaining:plan.targetRemaining,perOrder:plan.perOrder,perOrderFulfillment:plan.perOrderFulfillment,orderTargets:plan.orderTargets,poCal,oaCal,action:plan.action,fulfillmentAction:plan.fulfillmentAction,missingItemIds,extraBasis:hasBlankOrder?'含剩余入库空单据（不处理）':''});
  records.at(-1).allocated=g.allocated;
  if(g.allocated&&planKind==='仅履约'&&(first.previousSupplier||missingItemIds.length))records.at(-1).displayPoIds=[];
 }

 const remaining=new Map();
 for(const r of p){
  if(claims.has(r.id)||zeroRefs.has(r.id)||(isClosedRow(r)&&!r.issues.length))continue;
  const k=r.ids.length===1&&r.canonical&&r.code&&!r.issues.length?key('po-only',dimensionKey(r),r.ids,r.oaIds,r.retireReason):r.id;
  if(!remaining.has(k))remaining.set(k,[]);
  remaining.get(k).push(r);
 }
 for(const prs of remaining.values()){
  const dataIssues=unique(prs.flatMap(r=>r.issues));
  const openPrs=prs.filter(isOpenRow);
  const numericOpenPrs=openPrs.filter(r=>!r.blankQty);
  const allBlankOpen=openPrs.length>0&&numericOpenPrs.length===0;
  const pq=allBlankOpen?null:(numericOpenPrs.length?aggregate(numericOpenPrs,'effectiveQty'):null);
  const orderQtySum=sumOptional(openPrs.length?openPrs:prs,'orderQty');
  const receivedQtySum=sumOptional(openPrs.length?openPrs:prs,'receivedQty');
  const isReserveOrder=prs.some(isBigContractChannel);
  const planKind=dataIssues.length?(isReserveOrder?'策备订单':'信息异常'):(allBlankOpen?'剩余入库空':'仅采购');
  const bothBlankConsistent=!dataIssues.length&&allBlankOpen;
  const status=dataIssues.length?(isReserveOrder?'策备订单':'信息异常'):(bothBlankConsistent?'一致':'数量差异');
  const poCal=calibratePoOrders(prs,[]),oaCal=calibrateOa(prs,[]);
  const plan=buildPerOrderPlan({planKind,matchMode:planKind==='策备订单'?'策备订单':'仅采购',code:prs[0]?.code||'',fqty:bothBlankConsistent?0:null,pqty:bothBlankConsistent?0:pq,diff:bothBlankConsistent?0:null,purchase:prs,fulfillment:[],issues:dataIssues,poCal,oaCal});
  pushRecord({status,planKind,matchMode:planKind==='策备订单'?'策备订单':'仅采购',prs,frs:[],pqty:bothBlankConsistent?0:pq,fqty:bothBlankConsistent?0:null,difference:bothBlankConsistent?0:null,orderQtySum,receivedQtySum,targetRemaining:bothBlankConsistent?0:plan.targetRemaining,perOrder:plan.perOrder,perOrderFulfillment:plan.perOrderFulfillment,orderTargets:plan.orderTargets,poCal,oaCal,action:plan.action,fulfillmentAction:plan.fulfillmentAction});
  if(planKind==='仅采购'&&prs[0].retireReason){
   const rec=records.at(-1);
   rec.basis+='；'+prs[0].retireReason;
   rec.planKind=prs[0].retireReason+'原行';
   rec.difference=-pq;
  }
 }

 reviewAlternateOrders(records.filter(r=>!r.allocated),differentSubject);
 reviewMissingMaterials(records,p,claims,rowsByOrder,pendingOrders,differentSubject);
 // “订单调整”不是采购单号。无主体的需求如已有同组在途线索，先按来源查明归属，避免重复开单。
 const unlinked=new Map();
 for(const rec of records){
  if(rec.planKind!=='仅采购'||!(rec.pqty>0)||rec.reviewOrder)continue;
  const k=dimensionKey(rec.purchase[0]);
  if(!unlinked.has(k))unlinked.set(k,[]);
  unlinked.get(k).push(rec);
 }
 for(const rec of records){
  if(rec.planKind!=='仅履约'||!rec.fulfillment.every(f=>f.orderAdjustment&&norm(f.rawOrder)==='订单调整'))continue;
  const candidates=unlinked.get(dimensionKey(rec.fulfillment[0]));
  if(!candidates)continue;
  const orders=candidates.map(r=>r.poIds.join('、')+'（剩余'+r.pqty+'件）').join('、');
  const notes=rec.fulfillment.map(f=>f.sheet+'第'+f.row+'行，物料'+f.code+'未交付'+f.qty+'件。在采购跟单原始记录中查明“订单调整”对应的采购主体及订单号，逐单对照金蝶 '+orders+'。补齐实际单号后重新核对，确认归属前不重复下单。');
  holdForOrderReview(rec,'',notes.join('\n'));
 }
 const inTransitAdditions=collectInTransitAdditions(records,byOrderCode);
 for(const r of records){
  if(r.reviewOrder||!(r.fqty>0))continue;
  if(r.missingItemIds.length)useDemandDivision(r);
  if(!['已关闭补单','已入库补单'].includes(r.planKind)||r.fulfillment[0].ids.length!==1)continue;
  const old=r.fulfillment[0].ids[0],department=sharedDivision(r.purchase);
  const division=sharedDivision(r.fulfillment.filter(f=>f.qty>0));
  if(!division||!department||department===division||r.purchase.some(p=>!p.ids.includes(old)))continue;
  useDemandDivision(r);
  holdForOrderReview(r,`原单${old}无需终止，按${division}新建采购订单数量${r.fqty}件。`,
   `${NEW_PO_HINT}（原单：${old}）。`);
  r.displayPoIds=[];
 }
 // 采购单号相同也必须区分 OA。两边分别入键，防止一边缺号或两边编号冲突时串单。
 const poPlans=new Map(),plansByRecord=new Map();
 for(const r of records){
  if(r.reviewOrder||r.planKind==='仅采购'||!r.poIds.length||!r.code||r.planKind==='已入库补单'||r.planKind==='零需求引用')continue;
  const plans=new Map();
  plansByRecord.set(r,plans);
  for(const poId of r.poIds){
   const rows=r.quantityPrs.filter(x=>isOpenRow(x)&&x.ids[0]===poId&&x.code===r.code);
   if(!rows.length)continue;
   const oa=unique(rows.flatMap(x=>orderOas(r,x))).sort();
   const scope=key(poId,r.division,r.channel,oa,r.fOaIds.length?r.fOaIds:oa);
   if(!poPlans.has(scope))poPlans.set(scope,{poId,byCode:new Map()});
   const plan=poPlans.get(scope);
   plans.set(poId,plan);
   if(!plan.byCode.has(r.code))plan.byCode.set(r.code,{code:r.code,rows:new Set(),recs:[]});
   const item=plan.byCode.get(r.code);
   for(const row of rows)item.rows.add(row);
   item.recs.push(r);
  }
 }
 // 先计算所有 OA 和物料的最终方案。校验失败的整组不移除任何行。
 for(const plan of poPlans.values()){
  const {poId,byCode}=plan;
  for(const item of byCode.values()){
   const recs=item.recs,openRows=[...item.rows],numericOpen=openRows.filter(r=>!r.blankQty);
   item.isBlankOnly=!numericOpen.length;
   item.rem=aggregate(numericOpen,'qty');
   item.blocked=recs.some(r=>r.planKind==='信息异常'||r.planKind==='重叠'||r.fulfillment.some(invalidFulfillmentQty));
   const targets=recs.map(r=>r.orderTargets.get(poId)).filter(n=>n!=null);
   item.newQty=item.blocked?null:targets.length?sum(targets):item.rem;
   item.onlyPurchase=recs.length>0&&recs.every(r=>r.planKind==='仅采购');
   const target=numericOpen.find(row=>inTransitAdditions.has(row));
   const needs=target&&!item.blocked?inTransitAdditions.get(target):null;
   // 目标行的 OA 没有履约记录时先保留原余量，不能一边建议终止该行一边又要求调增。
   if(needs&&item.onlyPurchase)item.newQty=item.rem;
   const delta=item.rem!==null&&item.newQty!==null?sum([item.newQty,-item.rem]):0;
   item.baseDelta=delta;
   if(delta!==0||needs){
    const {changes,warning,warningRow}=planPurchaseRows(numericOpen,delta,inTransitAdditions);
    item.changes=changes;
    item.warning=warning;
    item.warningRow=warningRow;
    if(needs)item.target=target;
    item.separate=numericOpen.length>1||Boolean(warning||needs);
    if(warning){
     item.newQty=null;
     for(const r of recs){r.orderTargets.delete(poId);r.targetRemaining=null;}
    }else if(needs)item.newQty=sum([item.newQty,...needs.map(r=>r.fqty)]);
   }
   item.reduced=!item.onlyPurchase&&item.rem!==null&&item.newQty!==null&&item.newQty<item.rem;
  }
 }
 // 原单保留完整行序。先执行本次行终止，再下推变更单，未调整的在途行也占位。
 for(const r of records)r.reversal=reversalHint(r,claims);
 const channelSplits=planChannelSplits(records,plansByRecord,inTransitAdditions,purchaseSubject);
 const stoppedRows=new Set();
 for(const plan of poPlans.values())for(const item of plan.byCode.values()){
  if(item.changes)for(const change of item.changes.values())if(change.stop)stoppedRows.add(change.row);
 }
 for(const rows of rowsByOrder.values()){
  let line=0;
  for(const row of rows){
   if(isOpenRow(row)&&row.bizClosed!=='业务关闭'&&row.effectiveQty>0&&!stoppedRows.has(row))row.changeLine=++line;
  }
 }
 for(const r of records)if(r.inTransitTarget){
  r.action=`【${r.fulfillment[0].ids[0]}】物料${r.code}同单仍有在途数量，请核实${changePosition(r.inTransitTarget)}的数量及备货OA后变更原单。`;
 }
 for(const plan of poPlans.values()){
  const {poId,byCode}=plan;
  for(const item of byCode.values()){
   const {target,changes,warningRow}=item;
   if(warningRow)item.warning=changePosition(warningRow)+'，'+item.warning;
   if(target){
    const note=`【${poId}】物料${item.code} `+(item.warning||'下推金蝶变更单，'+describePurchaseChange(changes.get(target),false,true));
    for(const r of inTransitAdditions.get(target)){
     r.inTransitNotice=note;
     r.action=note;
     if(!item.warning)r.perOrder.set(poId,[`调单见${changePosition(target)}。`]);
    }
   }else if(changes&&!item.separate){
    item.changeText=describePurchaseChange(changes.values().next().value,item.onlyPurchase,item.rows.size>1);
   }
  }
  // 多行变更在对应物料上逐条展示，不再挂到其他物料的整单合计或合并提示中。
  const items=[...byCode.values()].filter(item=>!item.separate).sort((a,b)=>a.code.localeCompare(b.code));
  const reducedKeep=items.filter(i=>i.reduced&&i.newQty!==null&&i.newQty>0);
  const reducedZero=items.filter(i=>i.reduced&&i.newQty===0);
  const addedItems=items.filter(i=>!i.reduced&&!i.onlyPurchase&&!i.isBlankOnly&&i.rem!==null&&i.newQty!==null&&i.newQty>i.rem);
  const consistentKeep=items.filter(i=>!i.reduced&&!i.onlyPurchase&&!i.isBlankOnly&&i.rem!==null&&i.rem>0&&i.newQty===i.rem);
  const noFulfillOpen=items.filter(i=>i.onlyPurchase&&i.rem!==null&&i.rem>0);
  const hasReduced=reducedKeep.length>0||reducedZero.length>0;
  let planText='';
  if(hasReduced){
   planText='下推金蝶变更单';
  }else if(addedItems.length){
   planText=`无需关闭，在原单${poId}添加对应物料差异数量`;
  }else if(noFulfillOpen.length&&!consistentKeep.length){
   planText='下推金蝶变更单';
  }
  if(planText)planText=purchasePlanTitle(items.flatMap(i=>i.changes?[...i.changes.values()]:[]),planText);
  Object.assign(plan,{items,hasReduced,planText});
 }
 const formatPoLine=(item,isSelf)=>{
  const tag=isSelf?'（本行）':'（同单）';
  if(item.blocked)return `  · ${item.code}${tag}：数量或归属待核实，暂不调整`;
  return item.changeText?`  · ${item.code}${tag}：${item.changeText}`:'';
 };
 // 每个采购单和 OA 组合只选一个主行。
 const shouldShowStructured=(r,info,item,sortedPoIds)=>{
  if(!item.changeText||item.blocked||item.separate)return false;
  const hasRelevantOthers=info.items.some(o=>o.code!==item.code&&(o.isBlankOnly||(o.rem!==null&&o.rem>0)||(o.newQty!==null&&o.newQty>0)));
  const showStructured=Boolean(info.planText&&(info.hasReduced||hasRelevantOthers||sortedPoIds.length>1||r.status!=='一致'));
  return showStructured&&!(r.status==='一致'&&!info.hasReduced&&!r.needsCalibration&&!item.isBlankOnly&&sortedPoIds.length===1);
 };
 const poPrimaryRank=(r,item)=>{
  const actionRank=item.reduced?0
   :(!item.onlyPurchase&&!item.isBlankOnly&&item.rem!==null&&item.newQty!==null&&item.newQty>item.rem)?1
   :(item.onlyPurchase&&item.rem!==null&&item.rem>0)?2
   :3;
  const fulfillRank=r.status==='一致'?2:r.fulfillment.length?0:1;
  return [actionRank,fulfillRank,item.code+'|'+r.oaIds.join('+')];
 };
 // 交叉行保留原数量目标，但不承接同单其他物料的金蝶调整建议。
 const adjustableRecords=records.filter(r=>plansByRecord.has(r)&&r.planKind!=='双零免调'&&r.planKind!=='采购订单号交叉');
 for(const r of adjustableRecords){
  const sortedPoIds=[...r.poIds].sort();
  for(const poId of sortedPoIds){
   const info=plansByRecord.get(r).get(poId),item=info?.byCode.get(r.code);
   if(!info||!item)continue;
   if(!shouldShowStructured(r,info,item,sortedPoIds))continue;
   const rank=poPrimaryRank(r,item);
   const prev=info.primary;
   if(!prev||rank[0]<prev.rank[0]||(rank[0]===prev.rank[0]&&(rank[1]<prev.rank[1]||(rank[1]===prev.rank[1]&&rank[2].localeCompare(prev.rank[2])<0)))){
    info.primary={rec:r,code:item.code,rank};
   }
  }
 }
 for(const r of adjustableRecords){
  const oaLine=r.planKind==='供应商变更'?'':formatPoOaLine(r.oaCal);
  const groupedLines=[];
  const fLines=r.fulfillmentAction?r.fulfillmentAction.split('\n'):[];
  const sortedPoIds=[...r.poIds].sort();
  let updatedAny=false;
  for(const poId of sortedPoIds){
   const info=plansByRecord.get(r).get(poId),item=info?.byCode.get(r.code);
   if(!info||!item){
    groupedLines.push(...(r.perOrder?.get(poId)||[]));
    continue;
   }
   const ownLines=[...(r.perOrder?.get(poId)||[])];
   const ownFLines=[...(r.perOrderFulfillment?.get(poId)||[])];
   const primaryInfo=info.primary;
   const primary=primaryInfo?.rec;
   const structured=shouldShowStructured(r,info,item,sortedPoIds);
   if(item.separate){
    if(!item.warning&&!item.transferRow&&r.planKind==='一致'){
     groupedLines.push(...ownLines);
     continue;
    }
    const prefix=`【${poId}】${item.code}`;
    const block=item.warning?[`${prefix} ${item.warning}`]:[prefix+' '+purchasePlanTitle([...item.changes.values()])];
    for(const row of item.rows){
     const change=item.changes?.get(row);
     if(change)block.push('  · '+describePurchaseChange(change,item.onlyPurchase,true));
    }
    r.perOrder.set(poId,block);
    groupedLines.push(...block);
    updatedAny=true;
   }else if(item.blocked){
    const note=`【${poId}】${item.code}数量或归属待核实，暂不调整`;
    if(r.planKind==='信息异常'||r.planKind==='重叠')continue;
    r.perOrder.set(poId,[note]);
    groupedLines.push(note);
    updatedAny=true;
   }else if(primary&&primary!==r&&item.changeText){
    // 汇总只展示一次整单方案，两张明细中的关联物料也要能直接定位本行。
    const primaryCode=primaryInfo.code;
    const mergeHint=primaryCode&&primaryCode!==(item.code||r.code)?`【${poId}】与物料${primaryCode}合并调整`:`【${poId}】已在同单其他行合并调整`;
    const note=mergeHint+'，'+item.changeText;
    r.perOrder.set(poId,[note]);
    groupedLines.push(note);
    updatedAny=true;
   }else if(structured){
    const block=[`【${poId}】整单方案：${info.planText}`,formatPoLine(item,true)];
    // 汇总替换为逐行调整方案时，仍保留待核实的异常。
    item.reviewNotes=[];
    for(const other of info.items){
     if(other.code===item.code)continue;
     const line=formatPoLine(other,false);
     if(!line)continue;
     block.push(line);
     if(other.blocked)item.reviewNotes.push(line);
    }
    r.perOrder.set(poId,unique(block));
    groupedLines.push(...unique(block));
    updatedAny=true;
   }else if(item.changeText){
    const note=`【${poId}】${item.code} ${item.changeText}`;
    r.perOrder.set(poId,[note]);
    groupedLines.push(note);
    updatedAny=true;
   }else{
    groupedLines.push(...ownLines);
   }
   if(!item.transferRow&&r.planKind!=='供应商变更'&&r.fulfillment.length&&item.reduced&&item.newQty===0){
    const fl=`${poId}-${item.code}-删除`;
    fLines.push(fl);
    r.perOrderFulfillment.set(poId,unique([...ownFLines,fl]));
   }
  }
  if(updatedAny){
   const extraNonPo=unique((r.action?r.action.split('\n'):[]).filter(l=>!sortedPoIds.some(id=>l.startsWith(id+'-')||l.startsWith(`【${id}】`)||l.startsWith('  · '))&&l!==oaLine));
   r.action=[...groupedLines,...extraNonPo,...(oaLine?[oaLine]:[])].filter(Boolean).join('\n');
   r.fulfillmentAction=unique(fLines).join('\n');
  }
 }

 // Rewrite fulfillment PO-level actions into concise "删除采购订单号 / 保留采购订单号 / 更新为新增采购订单号" instructions.
 for(const r of records){
  if(!r.fulfillment.length)continue;
  const rawLines=r.fulfillmentAction?r.fulfillmentAction.split('\n').filter(Boolean):[];
  if(!rawLines.length)continue;
  const allOrderIds=unique(r.allocated?r.poIds:[...r.fulfillment.flatMap(x=>x.ids),...r.poIds]).sort();
  const deleteSet=new Set(),rebuildSet=new Set(),otherLines=[];
  const delSuffix=`-${r.code}-删除`;
  const rebSuffix=`-${r.code}-更新为新增采购订单号`;
  for(const line of rawLines){
   if(r.code&&line.endsWith(delSuffix)){
    const poId=line.slice(0,-delSuffix.length);
    if(poId)deleteSet.add(poId);
   }else if(r.code&&line.endsWith(rebSuffix)){
    const poId=line.slice(0,-rebSuffix.length);
    if(poId)rebuildSet.add(poId);
   }else{
    otherLines.push(line);
   }
  }
  for(const id of rebuildSet)deleteSet.delete(id);
  const deleteIds=allOrderIds.filter(id=>deleteSet.has(id)).concat([...deleteSet].filter(id=>!allOrderIds.includes(id)));
  const rebuildIds=allOrderIds.filter(id=>rebuildSet.has(id)).concat([...rebuildSet].filter(id=>!allOrderIds.includes(id)));
  const keepIds=allOrderIds.filter(id=>!deleteSet.has(id)&&!rebuildSet.has(id));
  if(deleteIds.length||rebuildIds.length){
   const canDelete=deleteIds.length>0&&(keepIds.length>0||rebuildIds.length>0);
   const parts=[];
   if(canDelete)parts.push(`删除采购订单号：${deleteIds.join('、')}`);
   if((canDelete||rebuildIds.length)&&keepIds.length)parts.push(`保留采购订单号：${keepIds.join('、')}`);
   if(rebuildIds.length)parts.push(`更新为新增采购订单号：${rebuildIds.join('、')}`);
   r.fulfillmentAction=unique([...parts,...otherLines]).join('\n');
   for(const poId of r.poIds){
    const perOther=(r.perOrderFulfillment?.get(poId)||[]).filter(l=>!(r.code&&(l.endsWith(delSuffix)||l.endsWith(rebSuffix))));
    const own=[];
    if(canDelete&&deleteSet.has(poId)){
     own.push(`删除采购订单号：${poId}`);
     if(keepIds.length)own.push(`保留采购订单号：${keepIds.join('、')}`);
    }else if(rebuildSet.has(poId)){
     own.push(`更新为新增采购订单号：${poId}`);
     if(keepIds.length)own.push(`保留采购订单号：${keepIds.join('、')}`);
    }else if((canDelete||rebuildIds.length)&&keepIds.includes(poId)){
     own.push(`保留采购订单号：${poId}`);
    }
    r.perOrderFulfillment.set(poId,unique([...own,...perOther]));
   }
  }
 }
 // 无名录时，同一履约简称只有在其他有效行唯一对应到金蝶全称时才共用新单提示。
 const supplierNames=new Map();
 for(const row of f){
  if(!row.supplier||row.issues.length||row.supplierWarning||row.supplierUnresolved||!suppliers.has(row.canonical))continue;
  if(!supplierNames.has(row.supplier))supplierNames.set(row.supplier,new Set());
  supplierNames.get(row.supplier).add(row.canonical);
 }
 for(const r of records){
  if(r.channelReview){
   const id=r.poIds[0];
   r.action=[r.action,r.channelReview].filter(Boolean).join('\n');
   r.perOrder.set(id,[...(r.perOrder.get(id)||[]),r.channelReview]);
  }
  r.supplierWarnings=unique(r.fulfillment.map(x=>x.supplierWarning));
  r.newOrders=[];
  let originalQty=r.fqty;
  if(r.planKind==='供应商变更'){
   const moved=new Map();
   for(const row of r.fulfillment){
    if(!row.supplierWarning||!(row.qty>0))continue;
    const names=supplierNames.get(row.supplier);
    const supplier=names?.size===1?[...names][0]:row.supplier;
    const channel=demandChannel(row)?.channel||row.channel||row.division;
    const id=key(supplier,channel);
    if(!moved.has(id))moved.set(id,{supplier,channel,rows:[]});
    moved.get(id).rows.push(row);
   }
   for(const {supplier,channel,rows} of moved.values()){
    const name=display(supplier,rows[0].rawSupplier),qty=sum(rows.map(x=>x.qty));
    const ids=unique(rows.flatMap(x=>x.ids));
    const org=purchaseSubject(ids.length?ids:r.purchase.flatMap(x=>x.ids));
    const source=newOrderSource(rows);
    const text=`供应商名称差异（金蝶：${suppliers.get(r.supplier)||r.supplierName}；履约：${rows[0].rawSupplier}），向${name}新建采购订单，${channel?channel+'，':''}物料${r.code}按履约未交付数量${qty}件。采购主体：${org}｜${source.text}`;
    r.newOrders.push({supplier,name,qty,text,channel,org,source:source.detail,reason:`供应商名称差异（原供应商${r.supplierName}${ids.length?'，'+ids.join('、'):''}）`});
   }
   r.supplierWarnings=r.newOrders.map(o=>o.text);
   originalQty=sum(r.fulfillment.filter(x=>!x.supplierWarning).map(x=>x.qty));
   const hints=r.newOrders.map(o=>`${o.name} ${o.channel} ${o.qty}件，${NEW_PO_HINT}`);
   if(originalQty>0&&r.action.includes('新建采购订单')){
    r.action=`原供应商${r.supplierName}：${r.action}`;
    r.fulfillmentAction=`${r.supplierName} ${originalQty}件，${r.fulfillmentAction}`;
   }
   r.fulfillmentAction=[r.fulfillmentAction,...hints].filter(Boolean).join('\n');
   r.perOrderFulfillment.clear();
  }
  const proposal=originalQty>0&&r.action.split('\n').find(line=>/新建采购订单|建议补下金蝶采购单/.test(line));
  if(proposal){
   const rows=r.fulfillment.filter(row=>row.qty>0&&!row.supplierWarning);
   const ids=unique(rows.flatMap(x=>x.ids));
   const source=newOrderSource(rows);
   const org=purchaseSubject(ids.length?ids:r.purchase.flatMap(x=>x.ids));
   const reversal=r.reversal;
   if(!reversal&&r.fulfillmentAction.includes(NEW_PO_HINT)&&!/第\d+行/.test(r.fulfillmentAction)){
    const refill=rows.map(f=>f.sheet+'第'+f.row+'行，物料'+f.code+'，下单后'+NEW_PO_HINT+'（'+f.qty+'件）').join('、');
    r.fulfillmentAction=r.fulfillmentAction.replace(NEW_PO_HINT,()=>refill);
   }
   if(reversal){
    r.fulfillmentAction=rows.map(row=>row.sheet+'第'+row.row+'行，反终止后保留原采购订单号'+row.ids.join('、')+'（'+row.qty+'件）').join('\n');
    r.perOrderFulfillment.clear();
   }
   const advice=reversal||proposal;
   const text=advice+(advice.endsWith('。')?'':'｜')+'采购主体：'+org+'｜'+source.text;
   r.action=r.action.replace(proposal,()=>text);
   if(!reversal&&(r.status==='数量差异'||r.planKind==='供应商变更')&&r.fOaIds.length){
    const check=/核实后|建议补下金蝶采购单/.test(text);
    const reason=check?'待核实单号及余量':r.planKind==='仅履约'&&r.missingItemIds.length?MISSING_ITEM_NOTE:text.includes('销售分渠道不同')?'销售分渠道不同':text.includes('已业务终止')?'已业务终止':'已全部入库';
    const names=supplierNames.get(r.supplier);
    const supplier=names?.size===1?[...names][0]:r.supplier;
    r.newOrders.push({supplier,name:display(supplier,suppliers.get(supplier)||r.supplierName),qty:originalQty,text,check,reversal,org,source:source.detail,reason:reversal||[...unique(r.fulfillment.flatMap(x=>x.ids)),reason].join(' ')});
   }
  }
  // 同组另有编号冲突时，仍只给有履约来源的缺号采购单提示。
  if(r.planKind!=='供应商变更'&&r.fOaIds.length&&r.fulfillment.length&&!r.reviewOrder&&!isSettledZero(r)&&!r.oaCal.passed&&r.oaCal.category!=='金蝶缺OA号'){
   const ids=unique(r.purchase.filter(x=>!x.oaIds.length).flatMap(x=>x.ids)).sort();
   if(ids.length)r.extraOaNote=KINGDEE_SUPPLEMENT+missingOaText(ids,r.fOaIds);
  }
  r.action=numberActionItems([r.action,r.extraOaNote,...r.supplierWarnings].filter(Boolean).join('\n'));
  r.needsCalibration=r.planKind==='双零免调'?false:Boolean(r.poCal.needsCheck||r.oaCal.needsCheck||r.extraOaNote||r.fulfillmentAction);
 }

 records.sort((a,b)=>{
  const s=(STATUS_ORDER[a.status]??9)-(STATUS_ORDER[b.status]??9);
  if(s!==0)return s;
  if(a.needsCalibration!==b.needsCalibration)return a.needsCalibration?-1:1;
  return (a.division.localeCompare(b.division,'zh-CN')||a.channel.localeCompare(b.channel,'zh-CN')||a.supplierName.localeCompare(b.supplierName,'zh-CN')||a.code.localeCompare(b.code)||a.poIds.join('+').localeCompare(b.poIds.join('+')));
 });

 // 汇总保留双方原渠道的量。单号直接对应、只需更正渠道的，校准动作只在来源渠道出现一次。
 const dimGroups=new Map();
 const appendGroup=r=>{
  const dk=r.supplier&&r.code?key(r.division,r.channel,r.supplier,r.code):'rec:'+dimGroups.size;
  if(!dimGroups.has(dk))dimGroups.set(dk,{division:r.division,channel:r.channel,supplier:r.supplier,supplierName:r.supplierName,code:r.code,recs:[]});
  dimGroups.get(dk).recs.push(r);
 };
 for(const r of records){
  r.stageWarnings=unique(r.fulfillment.map(row=>row.stageWarning));
  r.fulfillmentAction=numberActionItems([r.fulfillmentAction,...r.stageWarnings].filter(Boolean).join('\n'));
  if(r.stageWarnings.length)r.needsCalibration=true;
  // 已结案的空余额和已由有效需求认领的零需求引用，不向汇总带入旧单号或补 OA 提示。
  if(isSettledZero(r)&&(r.purchase.every(pr=>pr.blankQty)||
   (r.planKind==='零需求引用'&&r.purchase.every(pr=>claims.has(pr.id)))))continue;

  const active=r.quantityPrs.filter(p=>p.effectiveQty>0),from=active[0];
  if(r.planKind==='一致'&&r.pqty>0&&from&&transitChannel(from)&&r.channel&&
     (from.division!==r.division||from.channel!==r.channel)&&active.every(p=>dimensionKey(p)===dimensionKey(from))){
   appendGroup({...r,division:from.division,channel:from.channel,status:'数量差异',fqty:null,difference:-r.pqty,fulfillmentAction:''});
   appendGroup({...r,status:'数量差异',pqty:null,quantityPrs:[],difference:r.fqty,action:''});
  }else appendGroup(r);
 }
 const sortedSummary=[...dimGroups.values()].map(g=>{
  const recs=g.recs;
  const allPrs=unique(recs.flatMap(r=>r.purchase));
  // 同一汇总组内仅被多条零需求引用的采购余额，只在汇总时核对一次。
  const unclaimed=allPrs.filter(pr=>isEffectiveOverlapRow(pr)&&!claims.has(pr.id)&&zeroRefs.get(pr.id)>1
   &&zeroRefs.get(pr.id)===recs.filter(r=>r.purchase.includes(pr)).length);
  const quantityPrs=unique([...recs.flatMap(r=>r.quantityPrs),...unclaimed]);
  const openPrs=quantityPrs.filter(isOpenRow);
  const allFrs=unique(recs.flatMap(r=>r.fulfillment));
  g.oaKey=unique(recs.flatMap(r=>r.fOaIds.length?r.fOaIds:r.poOaIds)).sort().join('＋');
  const qtySource=openPrs.length?openPrs:quantityPrs;
  const orderQtySum=sumOptional(qtySource,'orderQty');
  const receivedQtySum=sumOptional(qtySource,'receivedQty');
  const pVals=recs.map(r=>r.pqty).filter(v=>v!==null),fVals=recs.map(r=>r.fqty).filter(v=>v!==null),dVals=recs.map(r=>r.difference).filter(v=>v!==null);
  const hasOverlapRec=recs.some(r=>r.planKind==='重叠');
  const externalOverlap=hasOverlapRec&&quantityPrs.some(pr=>isEffectiveOverlapRow(pr)&&claims.get(pr.id)>1
   &&claims.get(pr.id)>recs.filter(r=>r.quantityPrs.includes(pr)).length);
  const numericOpenAll=openPrs.filter(r=>!r.blankQty&&r.effectiveQty!==null);
  const closedAll=quantityPrs.filter(isClosedRow);
  let pqty=pVals.length?sum(pVals):null;
  let fqty=fVals.length?sum(fVals):null;
  if(hasOverlapRec&&externalOverlap){
   pqty=null;
  }else if(hasOverlapRec||unclaimed.length){
   pqty=numericOpenAll.length?sum(numericOpenAll.map(r=>r.effectiveQty)):(closedAll.length&&!openPrs.length?0:null);
  }
  let worstStatus=recs.reduce((best,r)=>(STATUS_ORDER[r.status]??9)<(STATUS_ORDER[best]??9)?r.status:best,'一致');
  if(pqty===null&&fqty===null&&!hasOverlapRec&&worstStatus!=='信息异常'&&worstStatus!=='策备订单'){
   pqty=0;
   fqty=0;
  }
  const hasValidBothQty=pqty!==null&&fqty!==null&&(!hasOverlapRec||!externalOverlap);
  const allRecsHaveDiff=recs.length>0&&dVals.length===recs.length&&(!hasOverlapRec||!externalOverlap);
  const difference=hasValidBothQty
   ?sum([fqty,-pqty])
   :(allRecsHaveDiff?sum(dVals):null);
  const unclaimedDiff=unclaimed.length&&hasValidBothQty&&difference!==0;
  if(unclaimedDiff&&worstStatus!=='信息异常'){
   worstStatus=isOutsourceSupplier(g.supplier,g.supplierName)?'委外订单':'数量差异';
  }
  const resolvedZeroDiff=difference===0&&!recs.some(r=>r.fulfillment.some(f=>f.orderAdjustment)&&!r.reviewOrder||r.planKind==='供应商变更')&&(worstStatus==='数量差异'||worstStatus==='委外订单');
  if(resolvedZeroDiff){
   const anyWrongPo=recs.some(r=>r.status==='单号有误');
   const anyOaMismatch=recs.some(r=>r.oaCal?.needsCheck||r.status==='OA号不一致');
   worstStatus=anyWrongPo?'单号有误':(anyOaMismatch?'OA号不一致':'一致');
  }
  const finalDifference=(worstStatus==='信息异常'||worstStatus==='策备订单')?null:difference;
  const targetRemaining=(worstStatus==='信息异常'||worstStatus==='策备订单')?null:fqty;
  const poCalCategories=unique(recs.map(r=>r.poCal.category).filter(c=>c&&c!=='无金蝶单据'));
  const poCalTexts=unique(recs.filter(r=>r.poCal.needsCheck).map(r=>r.poCal.text));
  const oaCalTexts=unique(recs.filter(r=>r.oaCal.needsCheck).map(r=>r.oaCal.text));
  const oaCalCategories=unique(recs.map(r=>r.oaCal.category));
  const actions=unique(recs.map(r=>stripActionNumbers(String(r.action||'').trim())).filter(Boolean));
  if(unclaimedDiff)actions.unshift(`请核对金蝶订单${unique(unclaimed.flatMap(x=>x.ids)).join('、')}的剩余入库数量，关联履约记录未交付数量均为0`);
  // 补号建议只合并相同履约 OA 组合，不把不同履约行的编号互相套用。
  const missing=recs.filter(r=>r.oaCal.missingOrders&&!r.oaCal.slashOrder&&r.action.includes(formatPoOaLine(r.oaCal)));
  // 同一 OA 的原需求和追加需求会各自校准，汇总只保留一次相同提醒。
  let actionLines=unique(actions.flatMap(text=>text.split(/\n(?!\s*·)/))).join('\n');
  if(missing.length>1&&unique(missing.map(r=>r.oaCal.fOa.join('＋'))).length===1){
   const notes=new Set(missing.map(r=>formatPoOaLine(r.oaCal)));
   const ids=unique(missing.flatMap(r=>r.oaCal.missingOrders)).sort();
   const merged=KINGDEE_SUPPLEMENT+missingOaText(ids,missing[0].oaCal.fOa);
   actionLines=[merged,...actionLines.split('\n').filter(line=>!notes.has(line))].join('\n');
  }
  const rawFulfillmentLines=unique(recs.flatMap(r=>stripActionNumbers(r.fulfillmentAction).split('\n')))
   .filter(Boolean);
  // Calibrate multi-PO summary groups by Kingdee remaining receipt qty: any PO with 0 remaining qty should be removed from fulfillment sheet.
  const groupOrderIds=unique(recs.filter(r=>r.displayPoIds.length).flatMap(r=>[...r.fulfillment.flatMap(x=>x.ids),...r.poIds])).sort();
  let finalFulfillmentLines=rawFulfillmentLines;
  if(allFrs.length&&!recs.some(r=>r.allocated||r.planKind==='供应商变更')&&!allFrs.some(invalidFulfillmentQty)&&!(pqty===0&&fqty===0)&&groupOrderIds.length>1){
   const poRemMap=new Map();
   for(const x of allPrs){
    const id=x.ids[0];
    if(!id)continue;
    if(!poRemMap.has(id))poRemMap.set(id,{open:[],closed:[]});
    if(isOpenRow(x))poRemMap.get(id).open.push(x);else poRemMap.get(id).closed.push(x);
   }
   const delSet=new Set(),otherLines=[];
   for(const line of rawFulfillmentLines){
    if(line.startsWith('删除采购订单号：')){
     for(const id of line.replace(/^删除采购订单号：/,'').replace(/（[^）]*）$/,'').split('、').map(s=>s.trim()).filter(Boolean))delSet.add(id);
    }else if(line.startsWith('保留采购订单号：')){
     continue;
    }else{
     otherLines.push(line);
    }
   }
   for(const [id,bucket] of poRemMap){
    const numOpen=bucket.open.filter(r=>!r.blankQty&&r.qty!==null);
    const isZero=(bucket.open.length===0&&bucket.closed.length>0)||(bucket.open.length>0&&numOpen.length===bucket.open.length&&sum(numOpen.map(r=>r.qty))===0);
    const isAddTarget=recs.some(r=>r.orderTargets?.get(id)>0);
    if(isZero&&!isAddTarget&&!recs.some(r=>r.reviewOrder&&r.displayPoIds.includes(id)))delSet.add(id);
   }
   if(delSet.size){
    const delIds=groupOrderIds.filter(id=>delSet.has(id)).concat([...delSet].filter(id=>!groupOrderIds.includes(id)));
    const keepIds=groupOrderIds.filter(id=>!delSet.has(id));
    if(keepIds.length){
     const parts=[`删除采购订单号：${delIds.join('、')}`,`保留采购订单号：${keepIds.join('、')}`];
     finalFulfillmentLines=unique([...parts,...otherLines]);
    }else{
     finalFulfillmentLines=unique(otherLines);
    }
   }
  }
  const fulfillmentAction=numberActionItems(finalFulfillmentLines.join('\n'));
  const action=numberActionItems(actionLines);
  const visiblePrs=allPrs.filter(x=>!isClosedRow(x)||x.issues?.length);
  const locationText=formatLocations(allFrs,visiblePrs);
  const ownerText=formatOwners((allFrs.length?allFrs:allPrs).map(x=>x.owner))||formatOwners([...allFrs,...allPrs].map(x=>x.owner));
  return {
   status:worstStatus,merchandiser:formatMerchandiser(allFrs,fqty,pqty),division:g.division,channel:g.channel,owner:ownerText,oaKey:g.oaKey,supplier:g.supplier,supplierName:g.supplierName,
   productLine:unique(recs.map(r=>r.productLine)).join('、'),series:unique(recs.map(r=>r.series)).join('、'),
   code:g.code,sku:unique(recs.map(r=>r.sku)).join('、'),name:unique(recs.map(r=>r.name)).join('、'),
   orderQtySum,receivedQtySum,pqty,fqty,difference:finalDifference,targetRemaining,
   stateDist:stateDistribution(allPrs),
   poIds:unique(recs.flatMap(r=>r.poIds)),
   displayPoIds:(()=>{const openIds=unique(recs.filter(r=>r.displayPoIds.length).flatMap(r=>r.poIds));return openIds.length?openIds:unique(recs.flatMap(r=>r.displayPoIds));})(),
   poCalSummary:poCalTexts.length?poCalTexts.join('｜'):poCalCategories.join('；'),
   oaIds:unique(recs.flatMap(r=>r.oaIds)),
   oaCalSummary:oaCalTexts.length?oaCalTexts.join('｜'):oaCalCategories.join('；'),
   rawFulfillmentOrders:unique(allFrs.map(x=>x.rawOrder)),
   searchExtra:unique([g.supplier,g.supplierName,...allPrs.map(x=>x.rawSupplier),...allPrs.map(x=>x.supplier),...allFrs.map(x=>x.rawSupplier),...allFrs.map(x=>x.supplier),...allPrs.flatMap(x=>x.ids),...allFrs.flatMap(x=>x.ids),...recs.flatMap(r=>r.oaIds)]).join(' '),
   newOrders:recs.filter(r=>r.fOaIds.length).flatMap(r=>r.newOrders.map(o=>({...o,oa:r.fOaIds.join('＋')}))),
   action,fulfillmentAction,location:locationText
  };
 }).filter(r=>!isSettledZero(r)).sort((a,b)=>{
  const s=(STATUS_ORDER[a.status]??9)-(STATUS_ORDER[b.status]??9);
  if(s!==0)return s;
  return (a.division.localeCompare(b.division,'zh-CN')||a.channel.localeCompare(b.channel,'zh-CN')||a.oaKey.localeCompare(b.oaKey)||a.supplierName.localeCompare(b.supplierName,'zh-CN')||a.code.localeCompare(b.code));
 });

 const summaryRecords=groupByOrder(sortedSummary);
 const summaryReminder=createOaReminderFormatter();
 for(const r of summaryRecords)r.action=summaryReminder(r);
 const summaryLayout=summaryOrderLayout(summaryRecords,poPlans,inTransitAdditions,rowsByOrder,channelSplits),shownOrders=new Set();
 summaryLayout.forEach((layout,i)=>{if(layout)summaryRecords[i].action=summaryAction(layout.parts,shownOrders);});
 const summary=summaryRecords.map(r=>[
  r.status,r.merchandiser,...orderInfoColumns(r.displayPoIds),r.division,r.channel,r.owner,(r.oaKey?r.oaKey.split('＋'):r.oaIds).join('\n'),r.displayPoIds.join('\n'),r.supplierName,r.productLine,r.series,r.code,r.sku,r.name,
  r.pqty,r.fqty,r.difference,r.action,r.fulfillmentAction,r.location
 ]);
 const summarySearch=summaryRecords.map(r=>r.searchExtra||'');
 // Include non-consistent items AND consistent items that require PO receipt status, OA, or dimension calibration.
 const visibleRecords=records.filter(r=>!isSettledZero(r));
 const detailRecords=groupByOrder(visibleRecords.filter(r=>r.status!=='一致'||r.needsCalibration||Boolean(r.action)||Boolean(r.fulfillmentAction)));
 const detailReminder=createOaReminderFormatter();
 const detail=detailRecords.map(r=>{
  const visiblePrs=r.purchase.filter(x=>!isClosedRow(x)||x.issues?.length);
  return [
   r.status,r.matchMode,r.merchandiser,...orderInfoColumns(r.displayPoIds),r.division,r.channel,r.owner,r.poOaIds.join('\n'),r.fOaIds.join('\n'),r.displayPoIds.join('\n'),r.supplierName,
   unique(r.fulfillment.map(x=>x.supplierWarning?display(x.supplier,x.rawSupplier):directory?display(x.canonical,suppliers.get(x.canonical)||x.rawSupplier):x.rawSupplier)).join('、'),
   r.productLine,r.series,r.code,r.sku,r.name,
   r.purchase.map(x=>`${x.rawOrder}${x.oaIds.length?'['+orderOas(r,x).join('+')+']':''}（${x.receiptStatus}｜${x.stateLabel}｜采购:${x.orderQty??'-'}｜入库:${x.receivedQty??'-'}｜剩余:${x.qty??'空'}；${x.sheet} 第${x.row}行）`).join('\n'),
   r.pqty,r.fqty,r.difference,
   formatLocations([],visiblePrs),
   formatLocations(r.fulfillment,[]),
   r.basis,detailReminder(r),r.fulfillmentAction,
   formatLocations(r.fulfillment,visiblePrs)
  ];
 });
 const detailSearch=detailRecords.map(r=>unique([r.supplier,r.supplierName,...r.purchase.map(x=>x.rawSupplier),...r.fulfillment.map(x=>x.rawSupplier),...r.purchase.flatMap(x=>x.ids),...r.fulfillment.flatMap(x=>x.ids)]).join(' '));
 const orderDetail=[],orderDetailSearch=[];
 const orderReminder=createOaReminderFormatter();
 // 多单记录先展开，再按各条采购明细的单据编号排列。
 const orderRows=visibleRecords.flatMap(r=>r.purchase.filter(x=>!isClosedRow(x)&&!isSettledZero(r,x.qty)).map(x=>({r,x})));
 const orderedRows=groupByOrder(orderRows,entry=>entry.x.ids);
 for(const {r,x} of orderedRows){
   const poId=x.ids[0]||x.rawOrder||'无单号';
   const hasExplicitOwn=Boolean(r.perOrder?.has(poId)||r.oaCal.slashOrder);
   const ownLines=r.perOrder?.get(poId)||[];
   const oaLine=r.reviewOrder||r.planKind==='双零免调'||r.planKind==='供应商变更'?'':formatPoOaLine(r.oaCal,x);
   const referenceOnly=!r.quantityPrs.includes(x);
   let baseActionLines=referenceOnly&&r.planKind!=='零需求引用'?[]:hasExplicitOwn?ownLines:stripActionNumbers(r.action).split('\n');
   const item=plansByRecord.get(r)?.get(poId)?.byCode.get(x.code);
   const change=item?.changes?.get(x);
   const splitChange=item?.changes&&(item.rows.size>1||change?.oaNote||item.transferRow);
   // 调减只认已校验的本行变更，不把整组负差额写给待核实或无可减余量的行。
   const useRowDelta=r.planKind==='供应商变更'||r.difference<0||splitChange||(item&&r.planKind==='数量差异'&&r.orderTargets.has(poId));
   const rowDifference=referenceOnly||item?.warning||r.transitSource?null:useRowDelta?change?.delta||null:r.difference;
   if(!referenceOnly&&(splitChange||change?.stop)){
    baseActionLines=change?[`【${poId}】${item.code} ${purchasePlanTitle([change])}`,'  · '+describePurchaseChange(change,item.onlyPurchase,true)]:[];
   }
   // 总建议可能列出多张单，逐单明细只带本行的补号提示。
   const groupOaLine=formatPoOaLine(r.oaCal);
   const extraOaNote=r.extraOaNote&&!x.oaIds.length?KINGDEE_SUPPLEMENT+missingOaText(x.ids,r.fOaIds):'';
   const rowAction=numberActionItems(unique([...baseActionLines.filter(line=>line!==groupOaLine&&line!==r.extraOaNote),oaLine,extraOaNote,...(change?.reminders||[]),...r.supplierWarnings]).join('\n'));
   const ownFulfillment=r.perOrderFulfillment?.get(poId)||[];
   const rowFulfillmentLines=ownFulfillment.length?[...ownFulfillment,...r.stageWarnings]:stripActionNumbers(r.fulfillmentAction).split('\n');
   const ownCorrection=oaLine&&r.oaCal.category==='OA号不一致'?fulfillmentOaCorrection(r.code,oaComparison(x,r.oaCal.fOa)):'';
   const rowFulfillmentAction=numberActionItems(unique(rowFulfillmentLines.filter(line=>
    (!line.includes('-校准OA号')||line===ownCorrection)&&(item?.transferRow===x||line!==item?.transferHint))).join('\n'));
   orderDetail.push([
    r.status,r.matchMode,r.merchandiser,x.creator,x.purchaseDate,x.rawOrder,x.receiptStatus,
    orderOas(r,x).join('\n')||x.rawOa,r.fOaIds.join('\n'),
    x.closed,x.bizClosed,x.bizTerminated,x.stateLabel,
    x.division,x.channel,formatOwners([x.owner]),r.supplierName,
    x.productLine,x.series,x.code,x.sku,x.name,
    x.orderQty,x.receivedQty,x.qty,referenceOnly?null:x.effectiveQty,
    r.fqty,rowDifference,orderReminder(r,rowAction),rowFulfillmentAction,
    formatLocations(r.fulfillment,[x])
   ]);
   orderDetailSearch.push(unique([r.supplier,r.supplierName,x.rawSupplier,...r.fulfillment.map(fr=>fr.rawSupplier)]).join(' '));
 }

 const stateCounts={'未关闭+正常':0,'未关闭+业务关闭':0,'已关闭+正常':0,'已关闭+业务关闭':0,'业务终止':0};
 for(const x of p){
  if(isTerminatedRow(x))stateCounts['业务终止']++;
  else if(x.stateLabel in stateCounts)stateCounts[x.stateLabel]++;
 }
 const matchCounts={'按采购订单号':0,'按OA备货号':0,'按核心维度':0,'仅采购':0,'仅履约':0,'策备订单':0,'信息异常':0};
 for(const r of visibleRecords)if(r.matchMode in matchCounts)matchCounts[r.matchMode]++;
 const dimensionWarnings=problems.concat([...dimNoteCounts.entries()].map(([msg,count])=>`${msg}（共 ${count} 行）`));
 // 结案、差额、调整动作和明细范围均按原核对状态计算。供应商分类只改变结果展示和统计。
 for(const r of [...records,...summaryRecords]){
  if(norm(r.supplierName)==='电控生产部')r.status='电控生产部配件';
 }
 const originalStatusByRow=new Map();
 const applyStatus=(row,record)=>{
  if(row[0]===record.status)return;
  originalStatusByRow.set(row,row[0]);
  row[0]=record.status;
 };
 summary.forEach((row,i)=>applyStatus(row,summaryRecords[i]));
 detail.forEach((row,i)=>applyStatus(row,detailRecords[i]));
 orderDetail.forEach((row,i)=>applyStatus(row,orderedRows[i].r));
 const statusCounts=Object.fromEntries(Object.keys(STATUS_ORDER).map(s=>[s,0]));
 for(const r of visibleRecords)statusCounts[r.status]=(statusCounts[r.status]||0)+1;
 const coveredFulfillmentIds=new Set([...settledIds,...records.flatMap(r=>r.fulfillment.map(x=>x.id))]);
 const coveredOpenPurchaseIds=new Set(records.flatMap(r=>r.purchase.filter(isOpenRow).map(x=>x.id)));
 return {
  summary,detail,orderDetail,originalStatusByRow,summarySearch,detailSearch,orderDetailSearch,records,summaryRecords,summaryLayout,choices,
  directoryWarnings:catalog.warnings,dimensionWarnings,
  purchaseRows:p,fulfillmentRows:f,
  stats:{
   purchase:p.length,
   open:p.filter(isOpenRow).length,
   closed:p.filter(isClosedRow).length,
   terminated:p.filter(isTerminatedRow).length,
   coveredFulfillmentRows:coveredFulfillmentIds.size,
   coveredOpenPurchaseRows:coveredOpenPurchaseIds.size,
   stateCounts,matchCounts,
   fulfillment:f.length,
   totalGroups:visibleRecords.length,
   summaryGroups:summaryRecords.length,
   matched:statusCounts['一致'],
   calibrationNeededCount:visibleRecords.filter(r=>r.needsCalibration).length,
   poCalibrationCount:visibleRecords.filter(r=>r.poCal.needsCheck).length,
   oaCalibrationCount:visibleRecords.filter(r=>r.oaCal.needsCheck||r.extraOaNote).length,
   diffCount:statusCounts['数量差异'],
   wrongPoCount:statusCounts['单号有误'],
   oaMismatchCount:statusCounts['OA号不一致'],
   outsourceOrderCount:statusCounts['委外订单'],
   reserveOrderCount:statusCounts['策备订单'],
   electricPartsCount:statusCounts['电控生产部配件'],
   errorCount:statusCounts['信息异常'],
   closedAnomalyCount:0,
   onlyPurchaseCount:records.filter(r=>r.planKind==='仅采购').length,
   onlyFulfillmentCount:records.filter(r=>r.planKind==='仅履约').length,
   blankQtyCount:records.filter(r=>r.planKind==='剩余入库空').length,
   pendingCount:0,
   orderDetailCount:orderDetail.length
  },
  channelChoices,subjectHints,canExport:true
 };
}
return {build,parse,supplierDirectory,poStateInfo,singleOrderReceiptStatus,calibratePoOrders,calibrateOa,orders,oaNumbers,number,norm,summaryAction,SUMMARY,DETAIL,ORDER_DETAIL,STATE_RULES,STATUS_ORDER};
});
