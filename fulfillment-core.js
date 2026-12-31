(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/xlsx.full.min.js'));else root.FulfillmentCore=factory(root.XLSX);})(typeof globalThis!=='undefined'?globalThis:this,function(X){
'use strict';
const SHEETS=['徐英','操思敏','邢芳芳','李奇'];
const OPTIONAL_BUYER='孙立柱',BUYERS=[...SHEETS,OPTIONAL_BUYER];
const COLUMNS=['采购下单人','事业部','销售分渠道','运营','供应商简称','产品线','系列','物料编码','SKU','物料名称','未交付数量','已下单未备料未生产','已备料未生产','生产中产品','完工未发产品','已发货数量','合同约定交期','生产中交付时间','未生产预计交付时间','是否正常履约','下单月份','OA备货单号','采购订单号','下单日期'];
const QUANTITY_FIELDS=COLUMNS.slice(10,16);
const SUMMARY_COLUMNS=['采购跟单员','事业部','销售分渠道','运营','下单月份','采购订单号','OA流程号','供应商简称','产品线','系列','物料编码','SKU','物料名称','未交付数量','已下单未备料未生产','已备料未生产','生产中产品','完工未发产品','已发货数量','合同约定交期','生产中交付时间','为生产预计交付时间','是否正常履约'];
const DATE_FORMAT='yyyy"年"m"月"d"日"';
const MONTH_FORMAT='yyyy"年"m"月"';
const quantityText=value=>value.toLocaleString('en-US',{useGrouping:false,maximumSignificantDigits:21});
function formatCell(cell){
 if(cell?.t==='n'&&cell.z==='0'){const display=cell.v.toLocaleString('en-US',{useGrouping:false,maximumFractionDigits:0});return display==='-0'?'0':display;}
 // The bundled formatter misrenders tiny decimals such as 1e-7 with fixed decimal formats.
 if(cell?.t==='n'&&/^0(?:\.0+)?$/.test(cell.z||''))return quantityText(cell.v);
 return cell?.z?X.SSF.format(cell.z,cell.v):String(cell?.v??'');
}
const norm=v=>String(v??'').replace(/\s/g,'');
// Normalize only the supplier field in generated views, leaving both source snapshots intact.
const supplierName=value=>norm(value).normalize('NFKC')==='迈德斯特(二楼)'?'电控生产部':value;
function summaryRows(rows,sources=[]){return rows.map((row,index)=>SUMMARY_COLUMNS.map(key=>{
 if(key==='采购跟单员'){
  const sheet=sources[index]?.sheet||'';
  const owner=norm(sheet).endsWith('已更新')&&sheetBuyer(sheet);
  return {t:'s',v:owner||sheet,z:'@'};
 }
 const sourceKey=key==='OA流程号'?'OA备货单号':key==='为生产预计交付时间'?'未生产预计交付时间':key;
 const cell=defaultCell(sourceKey,row[COLUMNS.indexOf(sourceKey)]);
 if(sourceKey==='下单月份'){const date=dateCell(cell);return {t:'s',v:date.invalid?formatCell(cell):date.t==='n'?X.SSF.format(MONTH_FORMAT,date.v):String(date.v??''),z:'@'};}
 if(QUANTITY_FIELDS.includes(sourceKey)&&cell.t==='n'&&Number.isFinite(cell.v)){
  return {t:'n',v:cell.v,z:'0'};
 }
 const text=formatCell(cell);
 return {t:'s',v:key==='供应商简称'?supplierName(text):text,z:'@'};
}));}
const DIVISIONS=['供应链管理中心','国内事业部','海外事业二部','海外事业一部','品牌市场部','全球招商事业部','销售部-工厂'];
function divisionName(value){
 const key=norm(value);
 if(['DMEBU','DME事业部*DME美国','全球招商部','全球招商二部'].includes(key))return '全球招商事业部';
 if(key==='供应链管理中心-海外事业二部')return '供应链管理中心';
 return DIVISIONS.includes(key)?key:'';
}
const OVERSEAS='海外事业一部',MULTI=OVERSEAS+'*多渠道部',AMERICAS=OVERSEAS+'*美洲部';
const CHANNEL_CHANGE=dateCell({v:'2026-09-07'}).v;
const channelValue=value=>['','/','／','-','无','待确认','待核对','未匹配'].includes(norm(value))?'':String(value).trim();
function operatorAssignment(row){
 const operator=norm(row[COLUMNS.indexOf('运营')]?.v);
 if(operator==='王志豪'||operator==='殷亚星'){
  return norm(row[COLUMNS.indexOf('物料名称')]?.v).includes('夕阳岁月')
   ?{division:'国内事业部',channel:'国内事业部'}:{division:OVERSEAS,channel:MULTI};
 }
 if(operator!=='李佳艳')return null;
 const date=row[COLUMNS.indexOf('下单日期')],month=defaultCell('下单月份',row[COLUMNS.indexOf('下单月份')]);
 const day=dateCell(date),hasDay=day.t==='n'&&day.z===DATE_FORMAT&&date.z!==MONTH_FORMAT;
 const time=day.t==='n'?day:dateCell(month);
 // A month-only value is stored as day 1. It cannot resolve the September transition.
 const parts=time.t==='n'?X.SSF.parse_date_code(time.v):null;
 const uncertain=!parts||(!hasDay&&parts.y===2026&&parts.m===9);
 const channel=uncertain?'':time.v<CHANNEL_CHANGE?AMERICAS:MULTI;
 return {division:OVERSEAS,channel,candidates:[AMERICAS,MULTI]};
}
// Apply after dimension lookups, separately to the two snapshots. Never edit cached source rows.
function classifyDivisions(result,choices=new Map(),{channels,channelChoices=new Map()}={}){
 if(!result)return result;
 const col=COLUMNS.indexOf('事业部'),channelCol=COLUMNS.indexOf('销售分渠道'),review=[];
 const rows=result.rows.map((row,index)=>{
  const value=field=>String(row[COLUMNS.indexOf(field)]?.v??'').trim();
  const original=value('事业部'),operator=value('运营'),product=value('物料名称'),rule=operatorAssignment(row);
  const known=rule?.division||divisionName(original),choice=choices.get(index);
  const division=known||(DIVISIONS.includes(choice)?choice:'');
  const previous=channelValue(value('销售分渠道'));
  let channel=rule?.channel||previous,candidates=rule?.candidates||[];
  if(!known&&channel===original)channel='';
  if(division===OVERSEAS){
   if(rule&&!rule.channel&&!candidates.includes(channel))channel='';
   if(!rule&&(!channel||channel===OVERSEAS)){
    const matches=channels?.byName.get(operator)||[];
    const values=new Set(matches.flatMap(m=>m.values).filter(v=>channelValue(v)&&v!==OVERSEAS));
    channel=values.size===1&&matches.every(m=>m.values.length)?[...values][0]:'';
    if(!matches.length&&Object.hasOwn(OPERATOR_CHANNELS,norm(operator)))channel=OPERATOR_CHANNELS[norm(operator)];
    candidates=[...new Set([...values,...OVERSEAS_CHANNELS])];
   }
  }else if(!channel)channel=division;
  const needsChannel=!!division&&!channel;
  if(needsChannel&&candidates.includes(channelChoices.get(index)))channel=channelChoices.get(index);
  if(!known||needsChannel){
   const source=result.sources?.[index];
   review.push({index,location:(source?.sheet||'汇总表')+' 第 '+(source?.row??index+2)+' 行',original,operator,product,code:value('物料编码'),order:value('采购订单号'),
    time:formatCell(row[COLUMNS.indexOf('下单日期')])||formatCell(row[COLUMNS.indexOf('下单月份')]),division,channel,needsDivision:!known,needsChannel,candidates});
  }
  if(row[col]?.v===division&&row[channelCol]?.v===channel)return row;
  const copy=row.slice();
  if(row[col]?.v!==division)copy[col]={t:'s',v:division,z:'@',sourceDivision:original};
  if(row[channelCol]?.v!==channel)copy[channelCol]={t:'s',v:channel,z:'@',sourceChannel:previous};
  return copy;
 });
 return {...result,rows,divisionReview:review};
}
function sheetContent(sheet){
 const rows=new Map();let minRow=1048575,maxRow=0,minCol=16383,maxCol=0,count=0;
 for(const address of Object.keys(sheet||{})){
  const cell=sheet[address];if(!/^[A-Z]+[1-9]\d*$/.test(address)||!cell||!(cell.f!=null||cell.t==='e'||cell.v!=null&&String(cell.v).trim()!==''))continue;
  const {r,c}=X.utils.decode_cell(address);if(r>1048575||c>16383||++count>2000000)throw Error('工作表数据超出安全处理范围');
  if(!rows.has(r))rows.set(r,new Map());rows.get(r).set(c,cell);minRow=Math.min(minRow,r);maxRow=Math.max(maxRow,r);minCol=Math.min(minCol,c);maxCol=Math.max(maxCol,c);
 }
 return {rows:new Map([...rows].sort((a,b)=>a[0]-b[0])),range:rows.size?{s:{r:minRow,c:minCol},e:{r:maxRow,c:maxCol}}:{s:{r:0,c:0},e:{r:0,c:0}}};
}
function currentYear(){return Number(new Intl.DateTimeFormat('en-US',{timeZone:'Asia/Shanghai',year:'numeric'}).format(new Date()));}
function quantityCell(sheet,r,c){
 const source=sheet[X.utils.encode_cell({r,c})],cell={t:source?.t||'s',v:source?.v??''},merged=(sheet['!merges']||[]).find(m=>r>=m.s.r&&r<=m.e.r&&c>=m.s.c&&c<=m.e.c);
 if(merged&&merged.s.c!==merged.e.c)return {...cell,invalid:'数量单元格跨列合并，无法确定数量所属字段'};
 if(merged&&r>merged.s.r)return {t:'n',v:0};
 if(source?.f||cell.t!=='s'||String(cell.v).trim()==='')return cell;
 const matches=String(cell.v).match(/[+-]?(?:\d{1,3}(?:[,，]\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?/g)||[];
 if(matches.length!==1)return {...cell,invalid:matches.length?'数量文本包含多个数字，无法确定取值':'数量文本中没有可提取的数字'};
 const value=Number(matches[0].replace(/[,，]/g,''));
 if(!Number.isFinite(value)||Math.abs(value)>Number.MAX_SAFE_INTEGER)return {...cell,invalid:'数量超出可精确核验范围'};
 return {t:'n',v:value};
}
function refreshQuantities(result,book){
 const maps=new Map();
 for(const source of result.sources||[]){if(maps.has(source.sheet))continue;const sheet=book.Sheets[source.sheet];if(!sheet)continue;const {rows,range}=sheetContent(sheet);
  for(const [r,cells] of rows){if(r>range.s.r+29)break;const map={};for(const [c,cell] of cells){const key=norm(cell.v);if(key)(map[key]??=[]).push(c);}if(map['事业部']&&map['物料编码']){maps.set(source.sheet,map);break;}}
 }
 return {...result,rows:result.rows.map((row,i)=>{const source=result.sources?.[i],sheet=book.Sheets[source?.sheet],map=maps.get(source?.sheet);if(!sheet||!map)return row;
  return row.map((cell,col)=>{const field=COLUMNS[col];if(!QUANTITY_FIELDS.includes(field)||map[field]?.length!==1)return cell;const r=source.row-1,c=map[field][0],original=sheet[X.utils.encode_cell({r,c})];
   // Upgrade only the unchanged source value in an old cache; altered quantities must still fail validation.
   if(original?.f||cell?.v!==(original?.v??'')||cell?.t!==(typeof original?.v==='number'?'n':'s'))return cell;const normalized=quantityCell(sheet,r,c);return normalized.invalid?cell:normalized;
  });
 })};
}
function defaultCell(key,cell={t:'s',v:''}){
 if(key==='OA备货单号'&&['','/'].includes(norm(cell.v)))return {t:'s',v:'无'};
 if(key==='下单月份'&&norm(cell.v)==='/')return {...dateCell({v:'2026-04-01'}),z:'yyyy"年"m"月"'};
 if(['下单日期','下单月份','合同约定交期','生产中交付时间','未生产预计交付时间'].includes(key)&&(norm(cell.v)==='历史订单'||/^\d{4}[年/.-]\d{1,2}月?$/.test(norm(cell.v)))){const date=dateCell(cell);if(!date.invalid)return date;}
 return cell;
}
function detailField(value){
 const key=norm(value);
 if(['OA备货流程号','QA备货流程号','OA流程号'].includes(key))return 'OA备货单号';
 if(key==='为生产预计交付时间')return '未生产预计交付时间';
 if(key==='销售分渠道部')return '销售分渠道';
 return key;
}
// Source cells and old snapshots must agree even after an empty OA number becomes “无”.
function hasDetail(cells,headers){
 for(const [col,cell] of cells.entries()){
  const field=headers?detailField(headers.get(col)?.v):COLUMNS[col];
  if(!COLUMNS.includes(field)||field==='采购下单人')continue;
  if(cell?.t==='e'||cell?.f)return true;
  const value=norm(cell?.v);
  if(value!==''&&!(field==='OA备货单号'&&['无','/'].includes(value)))return true;
 }
 return false;
}
function dateCell(cell,date1904,defaultYear=currentYear()){
 const v=cell?.v;if(v==null||v==='')return {t:'s',v:''};if(String(v).trim()==='/')return {t:'s',v:'/'};
 if(norm(v)==='历史订单')return {t:'n',v:(Date.UTC(2025,0,1)-Date.UTC(1899,11,30))/86400000,z:'yyyy"年"m"月"'};
 let y,m,d,monthOnly=false;
 if(typeof v==='number'){const p=X.SSF.parse_date_code(v,{date1904});if(p){y=p.y;m=p.m;d=p.d;}}
 else {const match=String(v).trim().match(/^(\d{4})[年/.-](\d{1,2})[月/.-](\d{1,2})日?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$/);if(match)[,y,m,d]=match.map(Number);
 else {const month=norm(v).match(/^(\d{4})[年/.-](\d{1,2})月?$/);if(month){y=Number(month[1]);m=Number(month[2]);d=1;monthOnly=true;}
 else {const monthly=norm(v).match(/^(?:(\d{4})年)?(\d{1,2})月陆续交货$/);if(monthly){y=monthly[1]?Number(monthly[1]):defaultYear;m=Number(monthly[2]);if(m>=1&&m<=12)d=new Date(Date.UTC(y,m,0)).getUTCDate();}}}
 }
 const utc=Date.UTC(y,m-1,d),check=new Date(utc);
 if(!y||y<1900||y>9999||check.getUTCFullYear()!==y||check.getUTCMonth()!==m-1||check.getUTCDate()!==d)return {t:'s',v:String(v),invalid:true};
 let serial=(utc-Date.UTC(1899,11,30))/86400000;if(serial<61)serial--;
 return {t:'n',v:serial,z:monthOnly?'yyyy"年"m"月"':DATE_FORMAT};
}
// Keep the exact tab name for cell references, and use only its owner for matching.
function sheetBuyer(sheet){
 const title=norm(sheet).replace(/[\u200B-\u200F\u2060]/g,'');
 if(/策备物料|备份|副本|旧版|历史|汇总|模板|举例|示例/.test(title))return;
 const owners=BUYERS.filter(person=>title.includes(person));
 if(owners.length===1)return owners[0];
}
// Older workbooks used 孙立柱 for a Kingdee order list or notes instead of fulfillment rows.
function sourceSheets(book){
 const groups=new Map(SHEETS.map(person=>[person,[]]));
 for(const [name,sheet] of Object.entries(book.Sheets||{})){
  const person=sheetBuyer(name);if(!person)continue;
  if(person===OPTIONAL_BUYER){
   const {rows,range}=sheetContent(sheet);
   const detail=[...rows].some(([r,cells])=>r<=range.s.r+29&&[...cells.values()].some(cell=>QUANTITY_FIELDS.includes(norm(cell.v))));
   if(!detail)continue;
   if(!groups.has(person))groups.set(person,[]);
  }
  groups.get(person).push(name);
 }
 return groups;
}
function requireSingleSheet(person,matches){
 if(!matches.length)throw Error('缺少工作表：'+person);
 if(matches.length>1)throw Error(person+'：匹配到多个工作表（'+matches.join('、')+'），请仅保留本次需要合并的版本');
 return matches[0];
}
function merge(book,filename=''){
 const selected=Array.from(sourceSheets(book),([person,matches])=>requireSingleSheet(person,matches));
 return mergeSelected(book,filename,selected);
}
function mergeSelected(book,filename,selected){
 const yearMatch=String(filename).match(/(?:^|[^0-9])((?:19|20)\d{2})(?=[年./-])/),defaultYear=yearMatch?Number(yearMatch[1]):currentYear();
 const rows=[],sources=[],counts=[],warnings=[];
 for(const name of selected){const sheet=book.Sheets[name],{rows:contentRows,range}=sheetContent(sheet);let hr=-1,map;
 for(const [r,cells] of contentRows){if(r>range.s.r+29)break;const h={};for(const [c,cell] of cells){const key=detailField(cell.v);if(key)(h[key]??=[]).push(c);}if(h['物料编码']&&h['事业部']){hr=r;map=h;break;}}
 if(hr<0)throw Error(name+'：找不到明细表头');
 for(const key of COLUMNS){if(!map[key]){if(key==='系列'){warnings.push(name+'：缺少列“系列”，可上传商品维度表按物料编码匹配。');continue;}if(COLUMNS.indexOf(key)>=20){if(key!=='下单日期')warnings.push(name+'：缺少列“'+key+'”，'+(key==='OA备货单号'?'已填“无”':'已留空'));continue;}throw Error(name+'：缺少列“'+key+'”');}if(map[key].length!==1)throw Error(name+'：重复列“'+key+'”');}
 let count=0;
 for(const [r,cells] of contentRows){if(r<=hr||!hasDetail(cells,contentRows.get(hr)))continue;
 const record=COLUMNS.map((key,i)=>{if(!map[key])return defaultCell(key);const address=X.utils.encode_cell({r,c:map[key][0]}),cell=sheet[address];let output;
 if(QUANTITY_FIELDS.includes(key))output=quantityCell(sheet,r,map[key][0]);
 else if(['下单日期','合同约定交期','生产中交付时间','未生产预计交付时间'].includes(key)){output=dateCell(cell,!!book.Workbook?.WBProps?.date1904,defaultYear);if(output.invalid)warnings.push(`${name}!${address}：日期“${cell.v}”无法识别，保留原文`);}
 else if(cell?.t==='e'||(cell?.f&&cell.v==null)){warnings.push(`${name}!${address}：公式结果不可用，请在 Excel 中重算后上传`);output={t:'s',v:cell.w||'#公式结果缺失'};}
 else if(key==='下单月份'){output=dateCell(cell,!!book.Workbook?.WBProps?.date1904,defaultYear);if(output.z)output.z=MONTH_FORMAT;if(output.invalid)warnings.push(`${name}!${address}：日期“${cell?.v}”无法识别，保留原文`);}
 else if(['物料编码','SKU','OA备货单号','采购订单号'].includes(key))output={t:'s',v:cell?String(cell.w??cell.v??''):''};
 else output={t:typeof cell?.v==='number'?'n':'s',v:cell?.v??''};
 delete output.invalid;return defaultCell(key,output);});rows.push(record);sources.push({sheet:name,row:r+1});count++;}
 counts.push({sheet:name,count});}
 return {rows,sources,counts,warnings};
}

// Read only the missing buyer from the saved values-only workbook. Keep the fixed baseline intact.
function includeSavedBuyer(snapshot,book){
 const result=snapshot?.result;
 if(!result||result.counts?.some(x=>sheetBuyer(x.sheet)===OPTIONAL_BUYER)||result.sources?.some(x=>sheetBuyer(x.sheet)===OPTIONAL_BUYER))return result;
 if(!book){
  if(!snapshot.sourceBytes)return result;
  const titles=X.read(snapshot.sourceBytes,{type:'array',bookSheets:true}).SheetNames.filter(name=>sheetBuyer(name)===OPTIONAL_BUYER);
  if(!titles.length)return result;
  book=X.read(snapshot.sourceBytes,{type:'array',sheets:titles,cellNF:true});
 }
 const matches=sourceSheets(book).get(OPTIONAL_BUYER);
 if(!matches)return result;
 const extra=mergeSelected(book,snapshot.filename,[requireSingleSheet(OPTIONAL_BUYER,matches)]);
 const combined={...result};
 for(const key of ['rows','sources','counts','warnings'])combined[key]=[...(result[key]||[]),...extra[key]];
 return combined;
}
function currentScope(result){
 if(!result)return result;
 const skipped=new Map();
 const keep=result.rows.map((row,i)=>{
  const sheet=result.sources?.[i]?.sheet;
  if(hasDetail(row))return true;
  skipped.set(sheet,(skipped.get(sheet)||0)+1);
  return false;
 });
 const counts=(result.counts||[]).map(x=>({...x,count:x.count-(skipped.get(x.sheet)||0)}));
 const rows=result.rows.filter((_,i)=>keep[i]).map(row=>COLUMNS.map((key,col)=>defaultCell(key,row[col])));
 return {...result,rows,sources:(result.sources||[]).filter((_,i)=>keep[i]),counts,warnings:(result.warnings||[]).filter(w=>{const value=w.match(/：日期“(.+)”无法识别，保留原文$/s)?.[1];return value==null||dateCell({v:value}).invalid;})};
}
const DIFF_COLUMNS=['采购下单人','供应商','物料编码','SKU','物料名称','未交付数量'];
const SERIES_COLUMNS=['采购下单人','事业部','销售分渠道','供应商简称','系列','上期未交付数据','本期未交付数据','差异数量','备注','判断'];
const MATERIAL_SERIES_COLUMNS=[...SERIES_COLUMNS.slice(0,5),'物料编码',...SERIES_COLUMNS.slice(5)];
// Resolve missing suppliers only in the comparison views, never in the saved snapshots.
function seriesSources(previous,current){
 const byCode=new Map(),id=value=>{
  const key=norm(value);
  return ['','/','-','无','未下单','未提交','待核对'].includes(key)?'':key;
 };
 const supplier=row=>supplierName(String(row[4]?.v??'').trim());
 for(const snapshot of [previous,current])for(const [i,row] of (snapshot?.rows||[]).entries()){
  const sheet=snapshot.sources?.[i]?.sheet,code=id(row[7]?.v),name=supplier(row);
  if(!code||!id(name)||sheet&&!sheetBuyer(sheet))continue;
  if(!byCode.has(code))byCode.set(code,[]);
  byCode.get(code).push({name,order:id(row[22]?.v),oa:id(row[21]?.v)});
 }
 const fill=snapshot=>snapshot&&({...snapshot,rows:snapshot.rows.map(row=>{
  if(supplier(row))return row;
  const order=id(row[22]?.v),oa=id(row[21]?.v),names=new Set();
  for(const other of byCode.get(id(row[7]?.v))||[]){
   if(order&&other.order?order===other.order:oa&&oa===other.oa)names.add(other.name);
  }
  const copy=row.slice();copy[4]={t:'s',v:names.size===1?[...names][0]:'待核对'};return copy;
 })});
 return {previous:fill(previous),current:fill(current)};
}
function seriesLabels(row,byMaterial,source){
 const labels=(byMaterial?[0,1,2,4,6,7]:[0,1,2,4,6]).map(c=>String(row[c]?.v??'').trim());
 labels[3]=supplierName(labels[3]);
 if(!labels[0])labels[0]=sheetBuyer(source?.sheet)||'待核对';
 return labels;
}
function seriesComparison(previous,current,byMaterial=false,includeUnchanged=false){
 const year=currentYear();
 const orderMonth=row=>{
  const cell=defaultCell('下单月份',row[20]);
  if(cell.t==='e'||cell.f&&cell.v==null)return null;
  const date=dateCell(cell,false,year),parts=date.t==='n'?X.SSF.parse_date_code(date.v):null;
  return parts?parts.y*100+parts.m:null;
 };
 const identity=row=>{
  const value=col=>{const text=String(row[col]?.v??'').trim();return ['','无','/','-'].includes(text)?'':text;};
  const order=value(22),oa=value(21),material=[value(7),value(8)];
  return (order||oa)&&material.some(Boolean)?JSON.stringify([order?'采购订单':'OA',order||oa,...material]):null;
 };
 const references=entries=>{
  const sheets=new Map();
  for(const entry of entries){
   const located=entry.source?.sheet&&Number.isInteger(entry.source.row)&&entry.source.row>0;
   const sheet=located?entry.source.sheet:'汇总表',row=located?entry.source.row:entry.index+2;
   if(!sheets.has(sheet))sheets.set(sheet,new Set());sheets.get(sheet).add(row);
  }
  return [...sheets].map(([sheet,rows])=>{
   const sorted=[...rows].sort((a,b)=>a-b),ranges=[];
   for(let i=0;i<sorted.length;i++){const start=sorted[i];let end=start;while(sorted[i+1]===end+1)end=sorted[++i];ranges.push(start===end?String(start):start+'-'+end);}
   return sheet+'第'+ranges.join('、')+'行';
  }).join('；');
 };
 const latestJudgment=(before,after)=>{
  const latest=(after?.entries||[]).reduce((month,entry)=>Math.max(month,entry.month||0),0);
  if(!latest)return '';
  const old=(before?.entries||[]).filter(entry=>entry.month===latest),now=after.entries.filter(entry=>entry.month===latest),increase=now.length-old.length;
  if(increase<=0)return '';
  const oldKeys=old.map(entry=>identity(entry.row)),newKeys=now.map(entry=>identity(entry.row)),oldSet=new Set(oldKeys);
  const added=now.filter((entry,i)=>!oldSet.has(newKeys[i]));
  const allOldKeys=new Set((before?.entries||[]).map(entry=>identity(entry.row)));
  const located=oldKeys.every(Boolean)&&newKeys.every(Boolean)&&oldSet.size===old.length&&new Set(newKeys).size===now.length&&added.length===increase&&added.every(entry=>!allOldKeys.has(identity(entry.row)));
  return `${Math.floor(latest/100)}年${latest%100}月净增${increase}行（上期${old.length}行，本期${now.length}行）；`+
   (located?'涉及行：'+references(added):'本期相关行（新增行待确认）：'+references(now));
 };
 const quantity=(units,scale)=>{
  const sign=units<0n?'-':'',digits=(units<0n?-units:units).toString().padStart(scale+1,'0');
  return sign+(scale?(digits.slice(0,-scale)+'.'+digits.slice(-scale)).replace(/0+$/,'').replace(/\.$/,''):digits);
 };
 const monthLabel=month=>month?`${Math.floor(month/100)}年${month%100}月`:'下单月份缺失或无效';
 const judgment=(before,after,scale,delta)=>{
  const latest=latestJudgment(before,after);if(latest)return latest;
  const old=before?.entries||[],now=after?.entries||[],oldKeys=old.map(e=>identity(e.row)),newKeys=now.map(e=>identity(e.row));
  const value=entry=>entry.units*10n**BigInt(scale-entry.scale),sum=entries=>entries.reduce((total,e)=>total+value(e),0n);
  const signed=units=>(units>0n?'+':'')+quantity(units,scale),parts=[];
  if(oldKeys.every(Boolean)&&newKeys.every(Boolean)&&new Set(oldKeys).size===old.length&&new Set(newKeys).size===now.length){
   const oldByKey=new Map(oldKeys.map((key,i)=>[key,old[i]])),newSet=new Set(newKeys),changes=new Map();
   const add=(kind,entry,impact,period)=>{
    if(impact===0n)return;const key=JSON.stringify([entry.month,kind]);
    if(!changes.has(key))changes.set(key,{kind,month:entry.month,entries:[],impact:0n,period});
    const change=changes.get(key);change.entries.push(entry);change.impact+=impact;
   };
   now.forEach((entry,i)=>{const prior=oldByKey.get(newKeys[i]);
    if(!prior)add('本组新增/移入',entry,value(entry),'本期');
    else {const impact=value(entry)-value(prior);add(impact>0n?'原有明细数量调增':'原有明细数量调减',entry,impact,'本期');}
   });
   old.forEach((entry,i)=>{if(!newSet.has(oldKeys[i]))add('本期未见上期明细',entry,-value(entry),'上期');});
   for(const change of changes.values())if(change.impact!==0n)parts.push(`${monthLabel(change.month)}${change.kind}${change.entries.length}行，数量影响${signed(change.impact)}；${change.period}涉及行：${references(change.entries)}`);
  }else{
   const months=[...new Set([...now,...old].map(e=>e.month))].sort((a,b)=>(b||0)-(a||0));
   for(const month of months){
    const a=old.filter(e=>e.month===month),b=now.filter(e=>e.month===month),was=sum(a),current=sum(b),impact=current-was;
    if(impact===0n)continue;
    parts.push(`${monthLabel(month)}未交付数量${quantity(was,scale)}→${quantity(current,scale)}（差异${signed(impact)}），明细行数${a.length}→${b.length}；`+(b.length?'本期相关行：'+references(b):'上期相关行：'+references(a)));
   }
   parts.push('订单标识缺失或重复，具体原因待核对');
  }
  return `未交付数量净增${quantity(delta,scale)}；`+(parts.join('；')||'明细变化原因待核对');
 };
 const collect=result=>{
  const groups=new Map();
  for(const [i,row] of (result?.rows||[]).entries()){
   const source=result.sources?.[i];
   if(source?.sheet&&!sheetBuyer(source.sheet))continue;
   const labels=seriesLabels(row,byMaterial,source),key=JSON.stringify(labels),cell=row[10];
   const where=source?`${source.sheet}第 ${source.row} 行`:`第 ${i+1} 条`;
   const raw=typeof cell?.v==='number'?quantityText(cell.v):String(cell?.v??'').trim(),value=raw||'0';
   if(cell?.t==='e'||cell?.f&&(cell.v==null||raw==='')||!/^[+-]?\d+(?:\.\d+)?$/.test(value))throw Error(`${where}：系列对比的未交付数量“${raw}”不是有效数字，未更新历史数据`);
   const parts=value.replace(/^[+-]/,'').split('.'),scale=(parts[1]||'').length,units=BigInt(parts.join(''))*(value.startsWith('-')?-1n:1n);
   if(!groups.has(key))groups.set(key,{labels,units:0n,scale:0,entries:[]});
   const group=groups.get(key),nextScale=Math.max(group.scale,scale);
   group.units=group.units*10n**BigInt(nextScale-group.scale)+units*10n**BigInt(nextScale-scale);group.scale=nextScale;
   group.entries.push({row,source,index:i,month:orderMonth(row),units,scale});
  }
  return groups;
 };
 const numeric=group=>{
  let units=group?.units||0n,scale=group?.scale||0;
  while(scale&&units%10n===0n){units/=10n;scale--;}
  if(units>BigInt(Number.MAX_SAFE_INTEGER)||units< -BigInt(Number.MAX_SAFE_INTEGER))throw Error('系列对比数量超出精确计算范围，未更新历史数据');
  return {t:'n',v:Number(units.toString()+'e-'+scale),z:'0'};
 };
 const before=collect(previous),after=collect(current);
 const comparisons=[...new Set([...after.keys(),...before.keys()])].flatMap(key=>{
  const a=before.get(key),b=after.get(key),scale=Math.max(a?.scale||0,b?.scale||0);
  const units=(b?b.units*10n**BigInt(scale-b.scale):0n)-(a?a.units*10n**BigInt(scale-a.scale):0n);
  const previousQuantity=previous?numeric(a):{t:'s',v:'',z:'@'},currentQuantity=numeric(b),difference=previous?numeric({units,scale}):{t:'s',v:'',z:'@'};
  if(previous&&!includeUnchanged&&units===0n)return [];
  return [{units,scale,row:[...(b||a).labels.map(v=>({t:'s',v,z:'@'})),previousQuantity,currentQuantity,difference,
   {t:'s',v:'',z:'@'},{t:'s',v:previous&&units>0n?judgment(a,b,scale,units):'',z:'@'}]}];
 });
 const owners=[...new Set([...after.values(),...before.values()].map(group=>group.labels[0]))];
 const ownerOrder=new Map(owners.map((owner,index)=>[owner,index]));
 comparisons.sort((a,b)=>{
  const order=ownerOrder.get(a.row[0].v)-ownerOrder.get(b.row[0].v);
  if(order||!previous)return order;
  const scale=Math.max(a.scale,b.scale),left=a.units*10n**BigInt(scale-a.scale),right=b.units*10n**BigInt(scale-b.scale);return left>right?-1:left<right?1:0;
 });
 return comparisons.map(item=>item.row);
}
function aggregate(result){
 const groups=new Map();
 for(const [i,row] of result.rows.entries()){
  const code=String(row[7].v??'').trim(),raw=String(row[10].v??'').trim();
  const at=result.sources?.[i],where=at?`${at.sheet}第 ${at.row} 行`:`第 ${i+1} 条`;
  const value=raw===''?'0':raw;
  if(!/^[+-]?\d+(?:\.\d+)?$/.test(value))throw Error(`${where}：未交付数量“${raw}”不是有效数字，未更新历史数据`);
  const parts=value.replace(/^[+-]/,'').split('.'),scale=(parts[1]||'').length;
  const units=BigInt(parts.join(''))*(value.startsWith('-')?-1n:1n);
  if(!code){if(units!==0n)throw Error(`${where}：物料编码为空，无法对比，未更新历史数据`);continue;}
  if(!groups.has(code))groups.set(code,{units:0n,scale:0,values:[new Set(),new Set(),new Set(),new Set(),new Set()]});
  const g=groups.get(code),nextScale=Math.max(g.scale,scale);
  g.units=g.units*10n**BigInt(nextScale-g.scale)+units*10n**BigInt(nextScale-scale);g.scale=nextScale;
  [0,4,7,8,9].forEach((col,j)=>{const v=String(row[col].v??'').trim();if(v)g.values[j].add(col===4?supplierName(v):v);});
 }
 return groups;
}
function difference(previous,current){
 const before=previous?aggregate(previous):new Map(),after=aggregate(current),rows=[];
 if(!previous)return rows;
 for(const code of new Set([...after.keys(),...before.keys()])){
  const a=before.get(code),b=after.get(code),scale=Math.max(a?.scale||0,b?.scale||0);
  const delta=(b?b.units*10n**BigInt(scale-b.scale):0n)-(a?a.units*10n**BigInt(scale-a.scale):0n);
  if(delta===0n)continue;
  const number=Number(delta)/10**scale;
  if(!Number.isFinite(number)||Math.abs(Number(delta))>Number.MAX_SAFE_INTEGER)throw Error(`物料 ${code}：数量超出精确计算范围，未更新历史数据`);
  const values=(b||a).values.map(v=>({t:'s',v:[...v].join(' / ')}));
  rows.push([...values,{t:'n',v:number,z:'0'}]);
 }
 return rows;
}
function advance(history,current){
 aggregate(current.result);
 if(history&&JSON.stringify(history.current.result.rows)===JSON.stringify(current.result.rows)){
  if(current.comparisonPeriod&&JSON.stringify(current.comparisonPeriod)!==JSON.stringify(history.current.comparisonPeriod))return {...history,current};
  const old=history.current.sourceBytes,next=current.sourceBytes,oldView=old?new Uint8Array(old):null;
  if(next&&(!old||old.byteLength!==next.byteLength||new Uint8Array(next).some((v,i)=>v!==oldView[i])))return {...history,current};
  return history;
 }
 const previous=history?.previous||history?.current||null;
 difference(previous?.result,current.result);
 seriesComparison(previous?.result,current.result);
 return {version:1,previous,current};
}
function replacePrevious(history,previous){
 if(!history?.current)throw Error('请先上传本次文件，再替换上一版');
 if(!previous?.result?.rows?.length)throw Error('上一版没有可合并的数据');
 difference(previous.result,history.current.result);
 seriesComparison(previous.result,history.current.result);
 return {...history,previous};
}

const REVIEW_COLUMNS=['核对类型','来源工作表','来源位置','物料编码','运营','下单时间','核对字段','原值','建议值','原表合计','汇总合计','差额','结果','需要处理'];
const OPERATOR_CHANNELS=Object.fromEntries([
 ['倪芷涵 王程','海外事业一部*欧洲部*亚马逊英国组'],
 ['雷维明 王青萍 胡鑫敏 富晓霞 范俊 赵雅杰 张梦露','海外事业一部*欧洲部*亚马逊欧盟组'],
 ['金何强 王鑫',MULTI],
 ['薛文乐 赵恬幸',AMERICAS]
].flatMap(([names,channel])=>names.split(' ').map(name=>[name,channel])));
const OVERSEAS_CHANNELS=new Set(Object.values(OPERATOR_CHANNELS).filter(channel=>channel.startsWith('海外事业一部*')));
function reviewRows(result,validation){
 const records=[...(result.dimensionReview||[]),...(result.productReview||[])],contexts=new Map(),cutoff=dateCell({v:'2026-10-01'}).v;
 const text=(row,key)=>formatCell(row[COLUMNS.indexOf(key)]);
 for(const [index,row] of result.rows.entries()){
  const source=result.sources?.[index]||{},date=row[COLUMNS.indexOf('下单日期')],month=defaultCell('下单月份',row[COLUMNS.indexOf('下单月份')]);
  const placeholderMonth=norm(month?.v)==='-';
  const hasDate=norm(date?.v)!=='',hasMonth=!placeholderMonth&&norm(month?.v)!=='',parsedDate=hasDate?dateCell(date):null,parsedMonth=hasMonth?dateCell(month):null;
  const time=[hasDate?'下单日期：'+formatCell(date):'',hasMonth?'下单月份：'+formatCell(month):''].filter(Boolean).join('；');
  const context={'来源工作表':source.sheet||'汇总表','来源位置':source.row?'第 '+source.row+' 行':'汇总第 '+(index+2)+' 行','物料编码':text(row,'物料编码'),'运营':text(row,'运营'),'下单时间':time};
  contexts.set(source.sheet+'\0'+source.row,{context,row});
  const dateProblems=[];
  if(!hasDate&&!hasMonth&&!placeholderMonth)dateProblems.push('下单日期和下单月份均为空');
  if(hasDate&&parsedDate?.t!=='n')dateProblems.push('下单日期无法识别');
  if(hasMonth&&parsedMonth?.t!=='n')dateProblems.push('下单月份无法识别');
  if(parsedDate?.t==='n'&&parsedMonth?.t==='n'&&(parsedDate.v>=cutoff)!==(parsedMonth.v>=cutoff))dateProblems.push('下单日期和下单月份对2026年10月起的范围判断不一致');
  if(dateProblems.length)records.push({...context,'核对类型':'日期范围','核对字段':'下单日期／下单月份','原值':time,'结果':'需核对','需要处理':dateProblems.join('；')+'。请核实并填写正确的下单时间，再重新上传；本行暂不判断运营归属。'});
  const eligible=!dateProblems.length&&(hasDate?parsedDate:parsedMonth)?.v>=cutoff;
  const operator=norm(text(row,'运营')),rule=operatorAssignment(row);
  const channel=rule?.channel||(eligible&&Object.hasOwn(OPERATOR_CHANNELS,operator)?OPERATOR_CHANNELS[operator]:null);
  for(const field of result.dimensionReview?[]:['事业部','销售分渠道']){
   const value=text(row,field),suggestion=field==='事业部'?(rule?.division??channel?.split('*')[0]??''):(channel||''),problems=[];
   if(!norm(value))problems.push(field+'为空');
   if(suggestion&&norm(value)!==suggestion)problems.push('与运营对应关系不一致');
   if(eligible&&field==='销售分渠道'&&norm(text(row,'事业部'))==='海外事业一部'&&!OVERSEAS_CHANNELS.has(norm(value)))problems.push('海外事业一部须填写四种指定渠道之一');
   if(problems.length)records.push({...context,'核对类型':'事业部／渠道','核对字段':field,'原值':value,'建议值':suggestion,'结果':'需核对','需要处理':problems.join('；')+'。'+(suggestion?'请核实是否应改为“'+suggestion+'”，确认后修改源表并重新上传。':'请核实该行所属'+field+'并补正源表，再重新上传；未推断建议值。')});
  }
 }
 for(const check of validation?.checks||[])records.push({'核对类型':'数量合计','来源工作表':check.sheet,'核对字段':check.field,'原表合计':check.sourceTotal,'汇总合计':check.summaryTotal,'差额':check.difference,'结果':check.status,'需要处理':check.status==='通过'?'无需处理':'请查看对应工作表、数量字段的异常位置，核实源值及公式后重新上传；通过前不能下载汇总。'});
 const grouped=new Map();
 for(const issue of validation?.issues||[]){
  const key=[issue.sheet,issue.cell,issue.field].join('\0');if(!grouped.has(key))grouped.set(key,{...issue,messages:new Set()});grouped.get(key).messages.add(issue.message);
 }
 for(const issue of grouped.values()){
  const rowNumber=String(issue.cell||'').match(/(?:^|[A-Z])([1-9]\d*)$/)?.[1],item=contexts.get(issue.sheet+'\0'+rowNumber);
  records.push({...item?.context,'核对类型':'数量／转换异常','来源工作表':issue.sheet,'来源位置':issue.cell||'工作表','核对字段':issue.field||'公式／来源映射','原值':item&&COLUMNS.includes(issue.field)?text(item.row,issue.field):'','结果':'待核验','需要处理':[...issue.messages].join('；')+'。请核实此处源值、公式及引用，修正后重新上传；通过前不能下载汇总。'});
 }
 if(!validation)records.push({'核对类型':'数量／转换异常','来源工作表':'汇总表','核对字段':'来源文件','结果':'待核验','需要处理':'缺少原文件，无法核验数量；请重新上传原始履约文件。'});
 return records.map(record=>REVIEW_COLUMNS.map(key=>{
  const value=record[key]??'';if(typeof value==='number'&&Number.isFinite(value)){return {t:'n',v:value,z:'0'};}
  return {t:'s',v:String(value),z:'@'};
 }));
}
function columnWidth(key){return key==='物料名称'?42:['下单日期','合同约定交期','生产中交付时间','未生产预计交付时间'].includes(key)?23:key==='SKU'?26:20;}
function exportFilename(input){const base=String(input??'').trim().replace(/\.xlsx?$/i,'').trim().replace(/[_-]V\d+$/i,'')||'订单履约表';return (/更新版$/.test(base)?base.replace(/更新版$/,'汇总版'):/汇总版$/.test(base)?base:base+'汇总版')+'.xlsx';}
function workbook(result){const rows=summaryRows(result.rows,result.sources);const s=X.utils.aoa_to_sheet([SUMMARY_COLUMNS]);rows.forEach((row,r)=>row.forEach((cell,c)=>s[X.utils.encode_cell({r:r+1,c})]={...cell}));s['!ref']=`A1:${X.utils.encode_col(SUMMARY_COLUMNS.length-1)}${rows.length+1}`;s['!autofilter']={ref:s['!ref']};s['!cols']=SUMMARY_COLUMNS.map((key,col)=>({wch:[key,...rows.map(row=>formatCell(row[col]))].reduce((max,text)=>Math.max(max,[...text].reduce((width,ch)=>width+(ch.charCodeAt(0)>255?2:1),0)+4),columnWidth(key))}));const w=X.utils.book_new();X.utils.book_append_sheet(w,s,'汇总表');
 if(result.seriesComparison){
  const columns=result.seriesColumns||SERIES_COLUMNS,series=X.utils.aoa_to_sheet([columns]);
  result.seriesComparison.forEach((row,r)=>row.forEach((cell,c)=>series[X.utils.encode_cell({r:r+1,c})]={...cell}));
  series['!ref']=`A1:${X.utils.encode_col(columns.length-1)}${result.seriesComparison.length+1}`;series['!autofilter']={ref:series['!ref']};
  series['!cols']=columns.map((key,col)=>({wch:[key,...result.seriesComparison.map(row=>formatCell(row[col]))].reduce((width,text)=>Math.max(width,[...text].reduce((n,ch)=>n+(ch.charCodeAt(0)>255?2:1),4)),20)}));
  X.utils.book_append_sheet(w,series,'系列对比');
 }
 return w;
}
return {DIVISIONS,supplierName,divisionName,operatorAssignment,classifyDivisions,sheetContent,sheetBuyer,sourceSheets,includeSavedBuyer,hasDetail,REVIEW_COLUMNS,reviewRows,SUMMARY_COLUMNS,summaryRows,formatCell,currentScope,DIFF_COLUMNS,aggregate,difference,SERIES_COLUMNS,MATERIAL_SERIES_COLUMNS,seriesSources,seriesLabels,seriesComparison,advance,replacePrevious,SHEETS,COLUMNS,QUANTITY_FIELDS,quantityCell,refreshQuantities,DATE_FORMAT,columnWidth,dateCell,merge,workbook,exportFilename};
});
