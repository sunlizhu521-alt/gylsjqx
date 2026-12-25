(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./fulfillment-core.js'));else root.FulfillmentDimensions=factory(root.FulfillmentCore);})(typeof globalThis!=='undefined'?globalThis:this,function(C){
'use strict';
const text=value=>String(value??'').trim();
const valid=value=>!['','/','-','无','待确认','待核对','未匹配'].includes(text(value));
const overseas='海外事业一部';
function parse(book,kind,filename=''){
 const layouts={roster:['姓名','一级部门'],channels:['运营','销售分渠道','事业部'],product:['物料编码','销售系列']};
 const required=layouts[kind];
 if(!required)throw Error('未知的归属表类型');
 const [nameField,valueField]=required;
 const records=[],byName=new Map();let found=false;
 for(const sheet of book.SheetNames||[]){
  const {rows,range}=C.sheetContent(book.Sheets[sheet]);let header=-1,columns;
  for(const [r,cells] of rows){
   if(r>range.s.r+29)break;
   const headings=new Map();
   for(const [c,cell] of cells){
    const key=text(cell.v).replace(/\s/g,'');
    if(!headings.has(key))headings.set(key,[]);
    headings.get(key).push(c);
   }
   const aliases=kind==='product'?{'销售系列':['销售系列','系列'],'销售产品线':['销售产品线','产品线'],'名称':['金蝶名称','物料名称','名称']}:{};
   const keys=kind==='product'?[...required,'销售产品线','SKU','名称']:required;
   const names=keys.map(key=>(aliases[key]||[key]).find(candidate=>headings.has(candidate)));
   if(!required.every((key,i)=>names[i]))continue;
   columns=new Map();
   keys.forEach((key,i)=>{
    if(!names[i])return;
    const indices=headings.get(names[i]);
    if(indices.length>1)throw Error(sheet+'：重复列“'+names[i]+'”');
    columns.set(key,indices[0]);
   });
   header=r;break;
  }
  if(header<0)continue;found=true;
  for(const [r,cells] of rows){
   if(r<=header)continue;
   const source=filename+' / '+sheet+' 第 '+(r+1)+' 行';
   const read=key=>{const cell=cells.get(columns.get(key));if(cell?.t==='e'||cell?.f&&cell.v==null)throw Error(source+'：“'+key+'”公式结果不可用，请重算后上传');return text(['物料编码','SKU'].includes(key)?(cell?.w??cell?.v):cell?.v);};
   const name=read(nameField),value=read(valueField);if(!valid(name))continue;
   if(kind==='channels'&&read('事业部')!==overseas)continue;
   const values=kind==='roster'?value.split(/[/／、;；\n]+/).map(text).filter(valid):(valid(value)?[value]:[]);
   const record={name,values,source};
   if(kind==='product'){record.productLine=valid(read('销售产品线'))?read('销售产品线'):'';record.sku=read('SKU');record.itemName=read('名称');}
   records.push(record);
   if(!byName.has(name))byName.set(name,[]);byName.get(name).push(record);
  }
 }
 if(!found)throw Error('找不到表头：'+required.join('、'));
 if(!records.length)throw Error('没有有效的'+({roster:'姓名',channels:'海外事业一部运营',product:'物料编码'}[kind])+'记录');
 const data={filename,kind,records,byName};
 if(kind==='product'){
  data.seriesByCode=new Map();data.productLineByCode=new Map();data.detailsByCode=new Map();
  for(const [code,entries] of byName){
   const values=new Set(entries.map(entry=>entry.values[0]));
   const lines=new Set(entries.map(entry=>entry.productLine));
   const unique=key=>entries.every(entry=>entry[key]===entries[0][key])?entries[0][key]:'';
   data.detailsByCode.set(code,{code,sku:unique('sku'),name:unique('itemName')});
   if(values.size===1&&entries[0].values.length)data.seriesByCode.set(code,entries[0].values[0]);
   if(lines.size===1&&entries[0].productLine)data.productLineByCode.set(code,entries[0].productLine);
  }
 }
 return data;
}
function applyProduct(result,product){
 const seriesCol=C.COLUMNS.indexOf('系列'),codeCol=C.COLUMNS.indexOf('物料编码'),productReview=[];
 const rows=result.rows.map((row,i)=>{
  const code=text(row[codeCol]?.v),series=product.seriesByCode.get(code);
  if(series!==undefined){
   if(series===text(row[seriesCol]?.v))return row;
   const mapped=row.slice();mapped[seriesCol]={t:'s',v:series,z:'@'};return mapped;
  }
  const entries=product.byName.get(code)||[],candidates=[...new Set(entries.flatMap(entry=>entry.values))];
  const reason=!code?'履约明细物料编码为空':!entries.length?'商品维度表未找到该物料编码':candidates.length>1?'同一物料编码对应多个销售系列':'商品维度表的销售系列存在空白';
  const source=result.sources?.[i],positions=entries.map(entry=>entry.source).join('；')||product.filename;
  productReview.push({'核对类型':'商品系列','来源工作表':source?.sheet||'汇总表','来源位置':'第 '+(source?.row??i+2)+' 行','物料编码':code,'核对字段':'系列','原值':text(row[seriesCol]?.v),'建议值':candidates.join('；'),'结果':'需核对','需要处理':reason+'，已保留履约原系列。请核对物料编码及销售系列。依据：'+positions});
  return row;
 });
 return {...result,rows,productReview};
}
function apply(result,{roster=null,channels=null,product=null}={}){
 if(result&&product)result=applyProduct(result,product);
 if(!result||!roster&&!channels)return result;
 const review=[],col=key=>C.COLUMNS.indexOf(key);
 const rows=result.rows.map((original,index)=>{
  // These assignments depend on the order itself, not the operator's current roster entry.
  if(C.operatorAssignment(original))return original;
  const row=original.slice(),name=text(original[col('运营')]?.v),source=result.sources?.[index]||{};
  const note=(fields,candidates,reason,status='需核对')=>review.push({
   '核对类型':'事业部／渠道','来源工作表':source.sheet||'汇总表','来源位置':source.row?'第 '+source.row+' 行':'汇总第 '+(index+2)+' 行',
   '物料编码':text(original[col('物料编码')]?.v),'运营':name,'核对字段':fields.join('／'),
   '原值':fields.map(key=>key+'：'+text(original[col(key)]?.v)).join('；'),'建议值':candidates.join('；'),'结果':status,'需要处理':reason
  });
  const lookup=(data)=>{const matches=data?.byName.get(name)||[];return {values:[...new Set(matches.flatMap(r=>r.values))],sources:matches.map(r=>r.source).join('；'),incomplete:matches.some(r=>!r.values.length)};};
  const set=(field,value,sources)=>{if(text(original[col(field)]?.v)!==value){row[col(field)]={t:'s',v:value,z:'@'};note([field],[value],'已按上传维度表更新汇总归属；依据：'+sources,'已更新');}};
  if(!valid(name)){note(['事业部','销售分渠道'],[],'运营为空或占位，无法关联姓名；保留原值，请核对原表。');return row;}
  let department=text(original[col('事业部')]?.v);
  if(roster){
   const match=lookup(roster);
   if(!match.values.length){note(['事业部','销售分渠道'],[],'花名册未找到该人员的一级部门，按已离职人员处理；保留原值。依据：'+(match.sources||roster.filename),'保留原值（已离职）');return row;}
   if(match.values.length!==1||match.incomplete){note(['事业部','销售分渠道'],match.values,'花名册有多个部门或部分记录缺少部门，归属无法唯一确定；保留原值。依据：'+match.sources);return row;}
   department=match.values[0];set('事业部',department,match.sources);
   if(department!==overseas){set('销售分渠道',department,match.sources);return row;}
  }
  if(department!==overseas){if(!valid(department))note(['事业部','销售分渠道'],[],'未上传花名册且原事业部为空，无法确定归属；保留原值，请上传花名册。');return row;}
  if(!channels){note(['销售分渠道'],[],'请上传海外事业一部销售分渠道表；当前保留原销售分渠道。');return row;}
  const match=lookup(channels);
  if(match.values.length!==1||match.incomplete){note(['销售分渠道'],match.values,(match.values.length?'对应多个渠道或部分记录缺少渠道':'渠道表未找到该运营的销售分渠道')+'，无法唯一确定；保留原值。依据：'+(match.sources||channels.filename));return row;}
  set('销售分渠道',match.values[0],match.sources);return row;
 });
 return {...result,rows,dimensionReview:review};
}
function resolveOwner({owner='',division='',channel='',roster=null,channels=null,fallbackChannelToDivision=false}={}){
 const name=text(owner);
 let nextDivision=valid(division)?text(division):'';
 let nextChannel=valid(channel)?text(channel):'';
 if(!nextChannel&&nextDivision.includes('*')){
  nextChannel=nextDivision;
  nextDivision=text(nextDivision.split('*')[0]);
 }
 const notes=[],bases=[];
 const lookup=data=>{
  const matches=data?.byName.get(name)||[];
  return {values:[...new Set(matches.flatMap(r=>r.values))],sources:matches.map(r=>r.source).join('；'),incomplete:matches.some(r=>!r.values.length)};
 };
 if(roster||channels){
  if(!valid(name)){
   notes.push('运营为空或占位，保留原事业部／分渠道');
  }else{
   let rosterResolved=false;
   if(roster){
    const match=lookup(roster);
    if(!match.values.length){
     notes.push('花名册未找到运营“'+name+'”，按离职／未收录保留原归属');
    }else if(match.values.length!==1||match.incomplete){
     notes.push('花名册中“'+name+'”部门不唯一（'+match.values.join('／')+'），保留原归属');
    }else{
     nextDivision=match.values[0];bases.push('花名册→'+nextDivision);rosterResolved=true;
     if(nextDivision!==overseas){
      nextChannel=nextDivision;
      return {division:nextDivision,channel:nextChannel,basis:bases.join('；'),note:notes.join('；')};
     }
    }
   }
   if(nextDivision===overseas){
    if(channels){
     const match=lookup(channels);
     if(match.values.length===1&&!match.incomplete){
      nextChannel=match.values[0];bases.push('分渠道表→'+nextChannel);
     }else{
      notes.push('分渠道表未唯一命中海外事业一部运营“'+name+'”，保留原分渠道');
     }
    }else if(rosterResolved||!nextChannel){
     notes.push('未上传海外事业一部销售分渠道表，保留原分渠道');
    }
   }
  }
 }
 if(!nextChannel&&nextDivision&&(fallbackChannelToDivision||nextDivision!==overseas))nextChannel=nextDivision;
 return {division:nextDivision,channel:nextChannel,basis:bases.join('；'),note:notes.join('；')};
}
function resolveProduct(code='',{productLine='',series='',product=null}={}){
 const key=text(code),origLine=valid(productLine)?text(productLine):'',origSeries=valid(series)?text(series):'';
 if(!product)return {productLine:origLine,series:origSeries,sku:'',itemName:'',basis:'',note:''};
 if(!key)return {productLine:origLine,series:origSeries,sku:'',itemName:'',basis:'',note:'物料编码为空，未匹配商品维度表'};
 const entries=product.byName.get(key)||[];
 if(!entries.length)return {productLine:origLine,series:origSeries,sku:'',itemName:'',basis:'',note:'商品维度表未找到物料编码 '+key};
 const seriesValue=product.seriesByCode.get(key),lineValue=product.productLineByCode?.get(key),details=product.detailsByCode?.get(key)||{};
 const notes=[],bases=[];
 let nextSeries=origSeries,nextLine=origLine;
 if(seriesValue!==undefined){nextSeries=seriesValue;bases.push('商品维度→系列');}
 else{
  const candidates=[...new Set(entries.flatMap(e=>e.values))];
  notes.push(candidates.length>1?'商品维度表销售系列不唯一':'商品维度表销售系列为空');
 }
 if(lineValue!==undefined){nextLine=lineValue;bases.push('商品维度→产品线');}
 else if(entries.some(e=>e.productLine!=='')){
  const candidates=[...new Set(entries.map(e=>e.productLine).filter(Boolean))];
  if(candidates.length>1)notes.push('商品维度表销售产品线不唯一');
  else notes.push('商品维度表部分行销售产品线为空');
 }
 return {productLine:nextLine,series:nextSeries,sku:details.sku||'',itemName:details.name||'',basis:bases.join('；'),note:notes.join('；')};
}
return {parse,apply,resolveOwner,resolveProduct};
});
