(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./fulfillment-core.js'));else root.FulfillmentDimensions=factory(root.FulfillmentCore);})(typeof globalThis!=='undefined'?globalThis:this,function(C){
'use strict';
const text=value=>String(value??'').trim();
const valid=value=>!['','/','-','无','待确认','待核对','未匹配'].includes(text(value));
const overseas='海外事业一部';
function parse(book,kind,filename=''){
 if(!['roster','channels'].includes(kind))throw Error('未知的归属表类型');
 const nameField=kind==='roster'?'姓名':'运营',valueField=kind==='roster'?'一级部门':'销售分渠道';
 const required=kind==='roster'?[nameField,valueField]:[nameField,valueField,'事业部'];
 const records=[],byName=new Map();let found=false;
 for(const sheet of book.SheetNames||[]){
  const {rows,range}=C.sheetContent(book.Sheets[sheet]);let header=-1,columns;
  for(const [r,cells] of rows){
   if(r>range.s.r+29)break;
   const map=new Map();for(const [c,cell] of cells){const key=text(cell.v).replace(/\s/g,'');if(required.includes(key)){if(map.has(key))throw Error(sheet+'：重复列“'+key+'”');map.set(key,c);}}
   if(required.every(key=>map.has(key))){header=r;columns=map;break;}
  }
  if(header<0)continue;found=true;
  for(const [r,cells] of rows){
   if(r<=header)continue;
   const source=filename+' / '+sheet+' 第 '+(r+1)+' 行';
   const read=key=>{const cell=cells.get(columns.get(key));if(cell?.t==='e'||cell?.f&&cell.v==null)throw Error(source+'：“'+key+'”公式结果不可用，请重算后上传');return text(cell?.v);};
   const name=read(nameField),value=read(valueField);if(!valid(name))continue;
   if(kind==='channels'&&read('事业部')!==overseas)continue;
   const values=kind==='roster'?value.split(/[/／、;；\n]+/).map(text).filter(valid):(valid(value)?[value]:[]);
   const record={name,values,source};records.push(record);
   if(!byName.has(name))byName.set(name,[]);byName.get(name).push(record);
  }
 }
 if(!found)throw Error('找不到表头：'+required.join('、'));
 if(!records.length)throw Error('没有有效的'+(kind==='roster'?'姓名':'海外事业一部运营')+'记录');
 return {filename,kind,records,byName};
}
function apply(result,{roster=null,channels=null}={}){
 if(!result||!roster&&!channels)return result;
 const review=[],col=key=>C.COLUMNS.indexOf(key);
 const rows=result.rows.map((original,index)=>{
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
return {parse,apply};
});
