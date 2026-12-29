(function(root,factory){
 if(typeof module==='object'&&module.exports)module.exports=factory(require('./fulfillment-core.js'));
 else root.FulfillmentCheckRoutes=factory(root.FulfillmentCore);
})(typeof globalThis!=='undefined'?globalThis:this,function(F){
'use strict';
const FIRST='海外事业一部',GLOBAL='全球招商事业部';
const norm=v=>String(v??'').normalize('NFKC').replace(/\s/g,'');
const placeholders=new Set(['','/','-','无','待确认','待核对','待核实','未匹配','NA']);
const clean=v=>placeholders.has(norm(v))?'':norm(v);
const unique=values=>[...new Set(values.filter(Boolean))];
function sourceDivision(row){
 const raw=norm(row.rawDivision);
 return F.divisionName(raw)||F.divisionName(raw.split('*')[0])||(/^DMEBU(事业部)?$/i.test(raw)?GLOBAL:'');
}

// 原始字段留给来源追踪。比对只使用一级事业部及其直属的二级部门。
function channelAtLevelTwo(value,division){
 const raw=clean(value);
 if(!raw||/[、+,;/\n]/.test(raw))return '';
 if(raw==='大合同')return raw;
 const [parent,child]=raw.split('*');
 const canonical=sourceDivision({rawDivision:raw});
 if(canonical&&canonical!==division)return '';
 if(canonical&&(!child||F.divisionName(raw)))return division===FIRST?'':division;
 if(child)return (canonical||parent)===division&&clean(child)?division+'*'+child:'';
 if(raw===division)return division===FIRST?'':division;
 return division===FIRST?division+'*'+raw:raw;
}

// 同一运营的多个三级组若同属欧洲部，二级渠道仍然唯一。
function channelDirectory(dim){
 if(!dim)return null;
 const byName=new Map();
 for(const [name,items] of dim.byName){
  byName.set(name,items.map(item=>({values:unique(item.values.map(v=>channelAtLevelTwo(v,FIRST)))})));
 }
 return {byName};
}
function orderTime(row){
 const date=row.kind==='po'?row.purchaseDate:row.orderDate;
 const month=row.orderMonth;
 const raw=clean(date)?date:month;
 const format=clean(date)?row.dateFormat:row.monthFormat;
 let value=raw;
 if(value instanceof Date)value=value.getFullYear()+'-'+(value.getMonth()+1)+'-'+value.getDate();
 const cell=F.dateCell({v:value},row.date1904,0);
 if(cell.t!=='n')return {label:clean(raw),cell:null};
 // 月份列中的数字常以 1 日占位，只有日格式明确时才能用于月中调岗的判断。
 const day=cell.z===F.DATE_FORMAT&&(typeof value!=='number'||(/[ym]/i.test(format)?/d/i.test(format):!!clean(date)));
 if(!day)cell.z='yyyy"年"m"月"';
 return {label:F.formatCell(cell),cell,day};
}
function operatorChannel(row,channels){
 const cells=[];
 const put=(field,cell)=>{cells[F.COLUMNS.indexOf(field)]=cell;};
 put('事业部',{v:FIRST});
 put('运营',{v:row.owner});
 put('物料名称',{v:row.name});
 if(norm(row.owner)==='李佳艳'){
  const {cell,day}=orderTime(row);
  if(cell)put(day?'下单日期':'下单月份',cell);
 }
 const result=F.classifyDivisions({rows:[cells]},new Map(),{channels});
 const derived=result.rows[0][F.COLUMNS.indexOf('销售分渠道')]?.v;
 const options=unique((result.divisionReview[0]?.candidates||[]).map(v=>channelAtLevelTwo(v,FIRST)));
 return {channel:channelAtLevelTwo(derived,FIRST),options};
}

function subjectHistory(rowsByOrder){
 const counts=new Map(),subjects=new Map();
 for(const [id,lines] of rowsByOrder){
  if(!clean(id)||lines.some(r=>r.ids.length!==1))continue;
  const orgs=unique(lines.map(r=>clean(r.purchaseOrg)?r.purchaseOrg.trim():''));
  if(orgs.length!==1)continue;
  subjects.set(id,orgs[0]);
  const division=sourceDivision(lines[0]);
  if(!division||lines.some(r=>r.documentStatus!=='已审核'||!clean(r.purchaseOrg)||sourceDivision(r)!==division))continue;
  if(!counts.has(division))counts.set(division,new Map());
  const byOrg=counts.get(division);
  byOrg.set(orgs[0],(byOrg.get(orgs[0])||0)+1);
 }
 return {counts,subjects};
}
function historyHints(f,rowsByOrder){
 const {counts,subjects}=subjectHistory(rowsByOrder),groups=new Map();
 for(const {sheet,row,code,rawSupplier,qty,division,ids} of f){
  if(!(qty>0)||!code||ids.length&&subjects.has(ids[0])&&ids.every(id=>subjects.get(id)===subjects.get(ids[0])))continue;
  if(!groups.has(division)){
   const orders=Array.from(counts.get(division)||[],([org,count])=>({org,count})).sort((a,b)=>b.count-a.count||a.org.localeCompare(b.org,'zh-CN'));
   groups.set(division,{division,orders,total:orders.reduce((n,x)=>n+x.count,0),rows:[]});
  }
  groups.get(division).rows.push({sheet,row,code,rawSupplier,qty});
 }
 return [...groups.values()];
}
function prepare({p,f,channelsDim,channelDecisions={},rowsByOrder}){
 const channels=channelDirectory(channelsDim),channelChoices=[];
 for(const r of [...p,...f]){
  const source=sourceDivision(r),embedded=clean(r.rawDivision).includes('*')?r.rawDivision:'';
  const explicit=sourceDivision({rawDivision:r.rawChannel});
  let division=source||explicit||clean(r.division);
  const validOriginal=source||explicit||!clean(r.rawDivision)||clean(r.rawDivision)===division;
  let channel=validOriginal?channelAtLevelTwo(r.rawChannel,division)||channelAtLevelTwo(embedded,division):'';
  if(source||explicit){
   r.ownerBasis=channel?'原表归属→'+channel:'原表事业部→'+division;
   if(channel||division!==FIRST)r.ownerNote='';
  }
  let options=[];
  if(!channel&&division===FIRST){
   ({channel,options}=operatorChannel(r,channels));
   if(channel){
    r.ownerBasis=(norm(r.owner)==='李佳艳'?'运营及订单日期':'运营分配')+'→'+channel;
    r.ownerNote='';
   }
  }else if(!channel){
   channel=division===clean(r.division)?channelAtLevelTwo(r.channel,division)||division:division;
  }
  if(r.kind==='fulfillment'&&r.qty>0&&r.code&&(!division||!channel)){
   const decision=clean(channelDecisions[r.id]);
   const selectedDivision=division||sourceDivision({rawDivision:decision});
   const selected=selectedDivision&&channelAtLevelTwo(decision,selectedDivision);
   if(selected&&selected!=='大合同'){
    division=selectedDivision;
    channel=selected;
    r.ownerBasis='人工确认销售分渠道→'+channel;
    r.ownerNote='';
   }else{
    if(!division)options=F.DIVISIONS.filter(d=>d!==FIRST).concat(operatorChannel(r,channels).options);
    const {id,sheet,row,owner,rawOrder,rawSupplier,code,qty}=r;
    channelChoices.push({id,sheet,row,division,owner,date:orderTime(r).label,rawOrder,rawSupplier,code,qty,options});
   }
  }
  r.division=division;
  r.channel=channel;
 }
 return {channelChoices,subjectHints:historyHints(f,rowsByOrder)};
}
return {prepare,sourceDivision};
});
